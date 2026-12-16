//! Two-document structural diff and Word-compatible redline comparison (`<w:ins>` / `<w:del>`).
//!
//! Both work on the accepted state of the two documents. Blocks of a body or cell are aligned by
//! a longest common subsequence; what is left between the matches is paired into modified
//! paragraphs or reported as inserted and deleted.
//!
//! The redline is the revised document with revisions spliced into its main part. Nothing but
//! visible text is taken from the original: deleted text is written as fresh `<w:delText>` runs.
//! A paragraph that exists on one side only carries a tracked paragraph mark, so resolving the
//! revisions joins it away. The last paragraph of a body or cell, or the one before a table, has
//! nothing to join: there the marks move one paragraph back.

use crate::edit::{check_chars, now_utc, splice};
use crate::fill::same_file;
use crate::reader::{attr, decode_ref, is_opaque, next, xml_reader, Mark, Ns, Tracker};
use crate::types::{
    BodyBlock, CompareOutcome, DiffEntry, DiffKind, DocDiff, DocEdit, DocxError, EditOptions,
    TableCellData, TableData,
};
use crate::DocxDocument;
use bitefoundry_opc::{strip_utf8_bom, xml_escape_text, OpcPackage, PackagePatch};
use quick_xml::escape::escape;
use quick_xml::events::Event;
use std::collections::HashMap;
use std::ops::Range;
use std::path::Path;

// ---- alignment ----

enum Op {
    /// paragraphs with the same text, or tables with the same shape
    Same(usize, usize),
    /// a modified paragraph, or a table whose shape changed
    Changed(usize, usize),
    Del(usize),
    Ins(usize),
}

/// Most cells of the `u32` table [`lcs`] fills (16,000,000 bytes).
const MAX_LCS_CELLS: usize = 4_000_000;

/// Most paragraph pairs one [`align`] compares with [`similar`].
const MAX_SIMILAR_PAIRS: usize = 4_096;

/// Matched `(a, b)` index pairs of a longest common subsequence. When what lies between the
/// common prefix and suffix needs a table over [`MAX_LCS_CELLS`], only those two are matched.
fn lcs<T>(a: &[T], b: &[T], eq: impl Fn(&T, &T) -> bool) -> Vec<(usize, usize)> {
    let pre = a.iter().zip(b).take_while(|(x, y)| eq(x, y)).count();
    let tails = a[pre..].iter().rev().zip(b[pre..].iter().rev());
    let suf = tails.take_while(|(x, y)| eq(x, y)).count();
    let (x, y) = (&a[pre..a.len() - suf], &b[pre..b.len() - suf]);
    let w = y.len() + 1;
    let ends = (0..suf).map(|k| (a.len() - suf + k, b.len() - suf + k));
    if !(x.len() + 1)
        .checked_mul(w)
        .is_some_and(|n| n <= MAX_LCS_CELLS)
    {
        return (0..pre).map(|k| (k, k)).chain(ends).collect();
    }
    let mut best = vec![0u32; (x.len() + 1) * w];
    for i in (0..x.len()).rev() {
        for j in (0..y.len()).rev() {
            best[i * w + j] = if eq(&x[i], &y[j]) {
                best[(i + 1) * w + j + 1] + 1
            } else {
                best[(i + 1) * w + j].max(best[i * w + j + 1])
            };
        }
    }
    let mut pairs: Vec<(usize, usize)> = (0..pre).map(|k| (k, k)).collect();
    let (mut i, mut j) = (0, 0);
    while i < x.len() && j < y.len() {
        // skipping one of each when that loses nothing keeps the matches near each other
        if eq(&x[i], &y[j]) || best[(i + 1) * w + j + 1] == best[i * w + j] {
            pairs.extend(eq(&x[i], &y[j]).then_some((pre + i, pre + j)));
            (i, j) = (i + 1, j + 1);
        } else if best[(i + 1) * w + j] >= best[i * w + j + 1] {
            i += 1;
        } else {
            j += 1;
        }
    }
    pairs.extend(ends);
    pairs
}

/// Words, whitespace runs, and single punctuation, Hangul and CJK characters.
fn tokens(s: &str) -> Vec<&str> {
    let cjk = |c: char| {
        matches!(
            c as u32,
            0x1100..=0x11FF | 0x2E80..=0x9FFF | 0xAC00..=0xD7AF | 0xF900..=0xFAFF | 0xFF00..=0xFFEF
        )
    };
    let class = |c: char| match c {
        _ if c.is_whitespace() => 1,
        _ if c.is_alphanumeric() && !cjk(c) => 2,
        _ => 0,
    };
    let (mut out, mut start, mut prev) = (Vec::new(), 0, 0);
    for (i, c) in s.char_indices() {
        let k = class(c);
        if i > start && (k == 0 || k != prev) {
            out.push(&s[start..i]);
            start = i;
        }
        prev = k;
    }
    if start < s.len() {
        out.push(&s[start..]);
    }
    out
}

/// The non-blank tokens of a paragraph, or nothing for a table.
fn para_tokens(block: &BodyBlock) -> Vec<&str> {
    let BodyBlock::Paragraph(p) = block else {
        return Vec::new();
    };
    let all = tokens(&p.text).into_iter();
    all.filter(|t| !t.trim().is_empty()).collect()
}

/// Whether two paragraphs' [`para_tokens`] share at least half of their tokens.
fn similar(a: &[&str], b: &[&str]) -> bool {
    // the common tokens are at most the shorter side
    if 4 * a.len().min(b.len()) < a.len() + b.len() {
        return false;
    }
    let common = lcs(a, b, |x, y| x == y).len();
    common > 0 && 4 * common >= a.len() + b.len()
}

fn shape(t: &TableData) -> Vec<usize> {
    t.rows.iter().map(|r| r.cells.len()).collect()
}

fn cells(t: &TableData) -> impl Iterator<Item = &TableCellData> {
    t.rows.iter().flat_map(|r| &r.cells)
}

fn align(old: &[BodyBlock], new: &[BodyBlock]) -> Vec<Op> {
    let same = |a: &BodyBlock, b: &BodyBlock| match (a, b) {
        (BodyBlock::Paragraph(a), BodyBlock::Paragraph(b)) => a.text == b.text,
        (BodyBlock::Table(a), BodyBlock::Table(b)) => shape(a) == shape(b),
        _ => false,
    };
    let is_para = |b: &&BodyBlock| matches!(b, BodyBlock::Paragraph(_));
    let (mut ops, mut i, mut j) = (Vec::new(), 0, 0);
    let mut budget = MAX_SIMILAR_PAIRS;
    for (ai, aj) in lcs(old, new, same)
        .into_iter()
        .chain([(old.len(), new.len())])
    {
        // a lone deleted and a lone inserted paragraph are one modified paragraph
        let lone = old[i..ai].iter().filter(is_para).count() == 1
            && new[j..aj].iter().filter(is_para).count() == 1;
        let gap = j;
        let new_words: Vec<Vec<&str>> = new[j..aj].iter().map(para_tokens).collect();
        for (i, block) in old.iter().enumerate().take(ai).skip(i) {
            let old_words = para_tokens(block);
            let pairs = |n: &usize| match (block, &new[*n]) {
                (BodyBlock::Paragraph(_), BodyBlock::Paragraph(_)) if lone => true,
                (BodyBlock::Paragraph(_), BodyBlock::Paragraph(_)) if budget > 0 => {
                    budget -= 1;
                    similar(&old_words, &new_words[*n - gap])
                }
                (BodyBlock::Table(_), BodyBlock::Table(_)) => true,
                _ => false,
            };
            match (j..aj).find(pairs) {
                Some(n) => {
                    ops.extend((j..n).map(Op::Ins));
                    // a table the alignment above could not match keeps its cell-level diff
                    ops.push(match (block, &new[n]) {
                        (BodyBlock::Table(a), BodyBlock::Table(b)) if shape(a) == shape(b) => {
                            Op::Same(i, n)
                        }
                        _ => Op::Changed(i, n),
                    });
                    j = n + 1;
                }
                None => ops.push(Op::Del(i)),
            }
        }
        ops.extend((j..aj).map(Op::Ins));
        if ai < old.len() {
            ops.push(Op::Same(ai, aj));
        }
        (i, j) = (ai + 1, aj + 1);
    }
    ops
}

/// The document with its tracked changes accepted; `None` when it has none.
fn accepted(doc: &DocxDocument, opts: &EditOptions) -> Result<Option<DocxDocument>, DocxError> {
    if doc.revisions().is_empty() {
        return Ok(None);
    }
    let bytes = crate::edit::apply_edits_unprotected(doc, &[DocEdit::AcceptAllRevisions], opts)?;
    DocxDocument::from_bytes(bytes, doc.package.config()).map(Some)
}

// ---- structural diff ----

/// Visible text: paragraphs and table rows on their own lines, cells separated by ` | `.
fn text(blocks: &[BodyBlock]) -> String {
    let row = |cells: &[TableCellData]| {
        let cells: Vec<String> = cells.iter().map(|c| text(&c.blocks)).collect();
        cells.join(" | ")
    };
    let block = |b: &BodyBlock| match b {
        BodyBlock::Paragraph(p) => p.text.clone(),
        BodyBlock::Table(t) => {
            let rows: Vec<String> = t.rows.iter().map(|r| row(&r.cells)).collect();
            rows.join("\n")
        }
    };
    blocks.iter().map(block).collect::<Vec<_>>().join("\n")
}

fn path(block: &BodyBlock) -> &String {
    match block {
        BodyBlock::Paragraph(p) => &p.path,
        BodyBlock::Table(t) => &t.path,
    }
}

fn diff_blocks(old: &[BodyBlock], new: &[BodyBlock], out: &mut Vec<DiffEntry>) {
    let whole = |b: &BodyBlock| (path(b).clone(), text(std::slice::from_ref(b)));
    let mut push = |kind, a: Option<(String, String)>, b: Option<(String, String)>| {
        let ((old_path, old_text), (new_path, new_text)) = (a.unzip(), b.unzip());
        out.push(DiffEntry {
            kind,
            old_path,
            new_path,
            old_text,
            new_text,
        });
    };
    for op in align(old, new) {
        match op {
            Op::Same(i, j) => {
                let (BodyBlock::Table(a), BodyBlock::Table(b)) = (&old[i], &new[j]) else {
                    continue;
                };
                for (a, b) in cells(a).zip(cells(b)) {
                    let (a, b) = (
                        (a.path.clone(), text(&a.blocks)),
                        (b.path.clone(), text(&b.blocks)),
                    );
                    if a.1 != b.1 {
                        push(DiffKind::Modified, Some(a), Some(b));
                    }
                }
            }
            Op::Changed(i, j) => push(
                DiffKind::Modified,
                Some(whole(&old[i])),
                Some(whole(&new[j])),
            ),
            Op::Del(i) => push(DiffKind::Deleted, Some(whole(&old[i])), None),
            Op::Ins(j) => push(DiffKind::Inserted, None, Some(whole(&new[j]))),
        }
    }
}

/// Computes structural paragraph and same-shape table-cell differences between `old` and `new`.
/// Only changed paragraphs, cells and tables are listed.
pub fn diff_documents(old: &DocxDocument, new: &DocxDocument) -> DocDiff {
    let opts = EditOptions::default();
    let (a, b) = (accepted(old, &opts), accepted(new, &opts));
    let (a, b) = (a.ok().flatten(), b.ok().flatten());
    let mut entries = Vec::new();
    let (old, new) = (a.as_ref().unwrap_or(old), b.as_ref().unwrap_or(new));
    diff_blocks(old.blocks(), new.blocks(), &mut entries);
    DocDiff { entries }
}

// ---- redline ----

/// A text run of the revised document.
struct Run {
    span: Range<usize>,
    open: Range<usize>,
    /// the `<w:rPr>`; empty when there is none
    rpr: Range<usize>,
    /// direct children after the `<w:rPr>`, with the visible text of those that have any
    pieces: Vec<(Range<usize>, Option<String>)>,
}

/// A paragraph of the revised document.
#[derive(Default)]
struct Para {
    open: Range<usize>,
    /// the end tag; empty right after `open` for `<w:p/>`
    close: Range<usize>,
    /// the `<w:pPr>`; empty right after `open` when there is none
    ppr: Range<usize>,
    /// start tag of the paragraph mark's `<w:rPr>`
    mark: Option<Range<usize>>,
    /// where a new `<w:rPr>` goes in the `<w:pPr>`
    tail: usize,
    runs: Vec<Run>,
}

#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Keep,
    Edit,
    Ins,
    Del,
}

#[derive(Default)]
struct Redline<'a> {
    xml: &'a str,
    paras: HashMap<String, Para>,
    /// start of each table, and end of the content of the body and of each cell, by path
    at: HashMap<String, usize>,
    /// author and date attributes of every revision
    by: String,
    next_id: u64,
    outcome: CompareOutcome,
    edits: Vec<(Range<usize>, String)>,
}

fn scan<'a>(xml: &'a str, part: &str) -> Result<Redline<'a>, DocxError> {
    let mut reader = xml_reader(xml);
    let (mut tracker, mut names, mut cells) =
        (Tracker::default(), Vec::<String>::new(), Vec::new());
    let (mut paras, mut at, mut max_id) = (HashMap::new(), HashMap::new(), 0u64);
    let mut cur: Option<(String, usize, Para)> = None;
    // depths of the open opaque container and run; whether the run's `<w:rPr>` or `<w:t>` is open
    let (mut opaque, mut run, mut in_rpr, mut in_text) = (None, None, false, false);
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let span = start..reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let local: &str = local.as_ref();
                let mark = tracker.open(ns, local);
                let depth = tracker.depth;
                let id = attr(e, "id").and_then(|v| v.parse().ok());
                max_id = max_id.max(id.unwrap_or(0));
                let name = (ns == Ns::W && opaque.is_none()).then_some(local);
                let name = name.unwrap_or("");
                let parent = names.last().map_or("", String::as_str);
                match (mark, cur.as_mut()) {
                    (Mark::Para(path), _) => {
                        let end = span.end..span.end;
                        let para = Para {
                            open: span.clone(),
                            close: end.clone(),
                            ppr: end,
                            ..Para::default()
                        };
                        cur = Some((path, depth, para));
                    }
                    (Mark::Table(path), _) => {
                        at.insert(path, span.start);
                    }
                    (Mark::Cell(path), _) => cells.push(path),
                    (_, None) if (name, parent) == ("sectPr", "body") => {
                        at.insert("/body".to_string(), span.start);
                    }
                    (_, Some((_, top, p))) => match (name, parent, run) {
                        ("pPr", ..) if depth == *top + 1 => p.ppr = span.clone(),
                        ("rPr", "pPr", _) if depth == *top + 2 => p.mark = Some(span.clone()),
                        ("sectPr" | "pPrChange", "pPr", _) if depth == *top + 2 && p.tail == 0 => {
                            p.tail = span.start
                        }
                        ("r", _, None) => {
                            run = Some(depth);
                            p.runs.push(Run {
                                span: span.clone(),
                                open: span.clone(),
                                rpr: span.end..span.end,
                                pieces: Vec::new(),
                            });
                        }
                        (_, _, Some(d)) if depth == d + 1 => {
                            let r = p.runs.last_mut().expect("the open run");
                            let page = attr(e, "type").as_deref() == Some("page");
                            let text = match name {
                                "t" => Some(String::new()),
                                "tab" => Some("\t".to_string()),
                                "br" if !page => Some("\n".to_string()),
                                "cr" => Some("\n".to_string()),
                                _ => None,
                            };
                            (in_rpr, in_text) = (name == "rPr", name == "t");
                            if in_rpr {
                                r.rpr = span.clone();
                            } else {
                                r.pieces.push((span.clone(), text));
                            }
                        }
                        _ => {}
                    },
                    _ => {}
                }
                if cur.is_some() && opaque.is_none() && is_opaque(ns, local) {
                    opaque = Some(depth);
                }
                names.push(name.to_string());
            }
            Event::Text(t) => push_text(&mut cur, in_text, &t.xml10_content()),
            Event::CData(t) => push_text(&mut cur, in_text, &t.xml10_content()),
            Event::GeneralRef(r) => push_text(
                &mut cur,
                in_text,
                decode_ref(r, part)?.encode_utf8(&mut [0; 4]),
            ),
            Event::Eof => break,
            _ => {}
        }
        let ended = matches!(event, Event::End(_));
        if !ended && !matches!(event, Event::Empty(_)) {
            continue;
        }
        let (depth, name) = (tracker.depth, names.pop().unwrap_or_default());
        opaque.take_if(|d| *d == depth);
        if let Some((_, top, p)) = cur.as_mut() {
            if run == Some(depth) {
                p.runs.last_mut().expect("the open run").span.end = span.end;
                run = None;
            } else if run.is_some_and(|d| d + 1 == depth) {
                let r = p.runs.last_mut().expect("the open run");
                match r.pieces.last_mut() {
                    _ if in_rpr => r.rpr.end = span.end,
                    Some(piece) => piece.0.end = span.end,
                    None => {}
                }
                (in_rpr, in_text) = (false, false);
            } else if name == "pPr" && depth == *top + 1 {
                p.ppr.end = span.end;
                if p.tail == 0 {
                    p.tail = span.start;
                }
            }
        }
        match tracker.close() {
            Mark::ParaEnd => {
                let (path, _, mut p) = cur.take().expect("the open paragraph");
                if ended {
                    p.close = span;
                }
                paras.insert(path, p);
            }
            Mark::CellEnd => {
                at.insert(cells.pop().expect("the open cell"), span.start);
            }
            _ if name == "body" => {
                at.entry("/body".to_string()).or_insert(span.start);
            }
            _ => {}
        }
    }
    Ok(Redline {
        xml,
        paras,
        at,
        next_id: max_id + 1,
        ..Redline::default()
    })
}

fn push_text(cur: &mut Option<(String, usize, Para)>, in_text: bool, text: &str) {
    let piece = cur
        .as_mut()
        .and_then(|c| c.2.runs.last_mut()?.pieces.last_mut());
    if let (true, Some((_, Some(buf)))) = (in_text, piece) {
        buf.push_str(text);
    }
}

/// Run content for `text`, with `\n` as `<w:br/>` and `\t` as `<w:tab/>`.
fn text_xml(text: &str, tag: &str) -> String {
    let mut out = String::new();
    for part in text.split_inclusive(['\n', '\t']) {
        let plain = part.trim_end_matches(['\n', '\t']);
        if !plain.is_empty() {
            let plain = xml_escape_text(plain);
            out += &format!(r#"<w:{tag} xml:space="preserve">{plain}</w:{tag}>"#);
        }
        match part.chars().next_back() {
            Some('\n') => out += "<w:br/>",
            Some('\t') => out += "<w:tab/>",
            _ => {}
        }
    }
    out
}

/// Which characters of `new` are inserted, and the deleted text in front of a character of `new`.
fn word_diff(old: &str, new: &str) -> (Vec<bool>, Vec<(usize, String)>) {
    let (a, b) = (tokens(old), tokens(new));
    let (mut ins, mut dels) = (Vec::new(), Vec::new());
    let (mut i, mut j) = (0, 0);
    for (ai, bj) in lcs(&a, &b, |x, y| x == y)
        .into_iter()
        .chain([(a.len(), b.len())])
    {
        if i < ai {
            dels.push((ins.len(), a[i..ai].concat()));
        }
        let added: usize = b[j..bj].iter().map(|t| t.chars().count()).sum();
        ins.resize(ins.len() + added, true);
        let kept = b.get(bj).map_or(0, |t| t.chars().count());
        ins.resize(ins.len() + kept, false);
        (i, j) = (ai + 1, bj + 1);
    }
    (ins, dels)
}

impl Redline<'_> {
    /// A fresh `<w:ins` / `<w:del` start tag that ends with `end` (`>` or `/>`).
    fn tag(&mut self, name: &str, end: &str) -> String {
        let id = self.next_id;
        self.next_id += 1;
        match name {
            "ins" => self.outcome.insertions += 1,
            _ => self.outcome.deletions += 1,
        }
        format!(r#"<w:{name} w:id="{id}"{}{end}"#, self.by)
    }

    fn deleted(&mut self, rpr: &str, text: &str) -> String {
        let body = text_xml(text, "delText");
        self.tag("del", ">") + &format!("<w:r>{rpr}{body}</w:r></w:del>")
    }

    /// The `<w:pPr>` of `p` with a tracked paragraph mark.
    fn ppr(&mut self, p: &Para, mark: &str) -> String {
        let (xml, raw) = (self.xml, &self.xml[p.ppr.clone()]);
        let mark = self.tag(mark, "/>");
        let rpr = format!("<w:rPr>{mark}</w:rPr>");
        let at = |k: usize| raw.split_at(k - p.ppr.start);
        match &p.mark {
            Some(tag) if xml[tag.clone()].ends_with("/>") => {
                format!("{}{rpr}{}", at(tag.start).0, at(tag.end).1)
            }
            Some(tag) => format!("{}{mark}{}", at(tag.end).0, at(tag.end).1),
            None if raw.is_empty() || raw.ends_with("/>") => format!("<w:pPr>{rpr}</w:pPr>"),
            None => format!("{}{rpr}{}", at(p.tail).0, at(p.tail).1),
        }
    }

    /// Paragraph `p` with `old` as its former text (`Kind::Edit`) or as an insertion, and with a
    /// tracked paragraph mark `mark`.
    fn render(&mut self, p: &Para, kind: Kind, old: &str, mark: Option<&str>) -> String {
        let xml = self.xml;
        let texts = p
            .runs
            .iter()
            .flat_map(|r| &r.pieces)
            .filter_map(|x| x.1.as_deref());
        let new: String = texts.collect();
        let all = kind == Kind::Ins;
        let (ins, dels) = match kind {
            Kind::Edit => word_diff(old, &new),
            _ => (vec![all; new.chars().count()], Vec::new()),
        };
        let open = &xml[p.open.clone()];
        let mut out = match open.strip_suffix("/>") {
            Some(open) => format!("{open}>"),
            None => open.to_string(),
        };
        out += &match mark {
            Some(mark) => self.ppr(p, mark),
            None => xml[p.ppr.clone()].to_string(),
        };
        let (mut at, mut k, mut rpr) = (p.ppr.end, 0, "");
        for r in &p.runs {
            out += &xml[at..r.span.start];
            (at, rpr) = (r.span.end, &xml[r.rpr.clone()]);
            let n: usize = r
                .pieces
                .iter()
                .flat_map(|x| &x.1)
                .map(|t| t.chars().count())
                .sum();
            let cut = |d: &(usize, String)| (k..k + n).contains(&d.0);
            if !all && !ins[k..k + n].contains(&true) && !dels.iter().any(cut) {
                out += &xml[r.span.clone()];
                k += n;
                continue;
            }
            // consecutive pieces of one state form one run: (inserted, content)
            let mut group: Option<(bool, String)> = None;
            let mut put = |red: &mut Self, out: &mut String, state: Option<bool>, piece: &str| {
                if let Some((inserted, body)) = group.take_if(|g| state != Some(g.0)) {
                    let run = format!("{}{rpr}{body}</w:r>", &xml[r.open.clone()]);
                    *out += &match inserted {
                        true => red.tag("ins", ">") + &run + "</w:ins>",
                        false => run,
                    };
                }
                if let Some(state) = state {
                    group.get_or_insert((state, String::new())).1 += piece;
                }
            };
            for (raw, text) in &r.pieces {
                let raw = &xml[raw.clone()];
                let Some(text) = text else {
                    put(self, &mut out, Some(all), raw);
                    continue;
                };
                let is_text = raw.starts_with("<w:t>") || raw.starts_with("<w:t ");
                let mut rest = text.as_str();
                while !rest.is_empty() {
                    if let Some((_, gone)) = dels.iter().find(|d| d.0 == k) {
                        put(self, &mut out, None, "");
                        out += &self.deleted(rpr, gone);
                    }
                    // the chunk ends where the state changes or a deletion sits
                    let edge =
                        |m: &usize| ins[k + m] != ins[k] || dels.iter().any(|d| d.0 == k + m);
                    let left = rest.chars().count();
                    let n = (1..left).find(edge).unwrap_or(left);
                    let (chunk, tail) =
                        rest.split_at(rest.char_indices().nth(n).map_or(rest.len(), |x| x.0));
                    let piece = if is_text {
                        text_xml(chunk, "t")
                    } else {
                        raw.to_string()
                    };
                    put(self, &mut out, Some(ins[k]), &piece);
                    (rest, k) = (tail, k + n);
                }
            }
            put(self, &mut out, None, "");
        }
        out += &xml[at..p.close.start];
        if let Some((_, gone)) = dels.iter().find(|d| d.0 == k) {
            out += &self.deleted(rpr, gone);
        }
        out + "</w:p>"
    }

    /// Writes one run of paragraphs that no table interrupts; `end` is where it ends.
    fn segment(
        &mut self,
        mut seg: Vec<(Kind, usize, usize)>,
        old: &[BodyBlock],
        new: &[BodyBlock],
        end: usize,
    ) {
        let words = |b: &BodyBlock| text(std::slice::from_ref(b));
        let kept = |x: &(Kind, usize, usize)| matches!(x.0, Kind::Keep | Kind::Edit);
        // the last paragraph stays whatever is resolved, so it has to hold the end of both sides
        let tail = seg.iter().rposition(kept).map_or(0, |k| k + 1);
        let last = |kind| seg[tail..].iter().rposition(|x| x.0 == kind);
        if let (Some(d), Some(n)) = (last(Kind::Del), last(Kind::Ins)) {
            let pair = (Kind::Edit, seg[tail + d].1, seg[tail + n].2);
            seg.remove(tail + d.max(n));
            seg.remove(tail + d.min(n));
            seg.push(pair);
        }
        let tail = seg.iter().rposition(kept).map_or(0, |k| k + 1);
        let name = |kind| match kind {
            Kind::Ins => Some("ins"),
            Kind::Del => Some("del"),
            _ => None,
        };
        let mut pending = String::new();
        for (k, &(kind, i, j)) in seg.iter().enumerate() {
            // the trailing insertions or deletions borrow the mark of the paragraph before them
            let mark = match k + 1 {
                n if n == seg.len() => None,
                n if n == tail => name(seg[tail].0),
                _ => name(kind),
            };
            if kind == Kind::Del {
                let ppr =
                    mark.map(|m| format!("<w:pPr><w:rPr>{}</w:rPr></w:pPr>", self.tag(m, "/>")));
                let text = words(&old[i]);
                let gone = match text.is_empty() {
                    true => String::new(),
                    false => self.deleted("", &text),
                };
                pending += &format!("<w:p>{}{gone}</w:p>", ppr.unwrap_or_default());
                continue;
            }
            let Some(p) = self.paras.remove(path(&new[j])) else {
                continue;
            };
            let span = p.open.start..p.close.end;
            self.outcome.modified_paragraphs += usize::from(kind == Kind::Edit);
            let before = std::mem::take(&mut pending);
            if kind != Kind::Keep || mark.is_some() {
                let old = (kind == Kind::Edit).then(|| words(&old[i]));
                let old = old.unwrap_or_default();
                let xml = self.render(&p, kind, &old, mark);
                self.edits.push((span, before + &xml));
            } else if !before.is_empty() {
                self.edits.push((span.start..span.start, before));
            }
        }
        if !pending.is_empty() {
            self.edits.push((end..end, pending));
        }
    }

    /// Redlines the blocks of the body or of a cell at `path`.
    fn container<'b>(&mut self, old: &'b [BodyBlock], new: &'b [BodyBlock], path: &str) {
        let mut seg = Vec::new();
        for op in align(old, new) {
            let (kind, i, j) = match op {
                Op::Same(i, j) => (Kind::Keep, i, j),
                Op::Changed(i, j) => (Kind::Edit, i, j),
                Op::Del(i) => (Kind::Del, i, 0),
                Op::Ins(j) => (Kind::Ins, 0, j),
            };
            let table = |blocks: &'b [BodyBlock], k: usize, on: bool| match &blocks[k] {
                BodyBlock::Table(t) if on => Some(t),
                _ => None,
            };
            let (a, b) = (
                table(old, i, kind != Kind::Ins),
                table(new, j, kind != Kind::Del),
            );
            match (a, b) {
                (None, None) => {
                    seg.push((kind, i, j));
                    continue;
                }
                (Some(a), Some(b)) if kind == Kind::Keep => {
                    for (a, b) in cells(a).zip(cells(b)) {
                        self.container(&a.blocks, &b.blocks, &b.path);
                    }
                }
                // an added, removed or reshaped table stays as the revised document has it
                _ => self
                    .outcome
                    .skipped_table_paths
                    .extend(b.or(a).map(|t| t.path.clone())),
            }
            if let Some(b) = b {
                let end = self.at[&b.path];
                self.segment(std::mem::take(&mut seg), old, new, end);
            }
        }
        let end = self.at[path];
        self.segment(seg, old, new, end);
    }
}

/// Compares `orig` and `revised` (comparing their accepted states) and returns redline `.docx`
/// bytes based on `revised`'s package. Accepting every revision of the result gives the accepted
/// `revised`, rejecting them gives the paragraphs of the accepted `orig`.
///
/// A table that was added, removed or changed its rows or cells is not redlined: the result has
/// `revised`'s tables, and the path of each such table is in
/// [`CompareOutcome::skipped_table_paths`]. Revisions are dated only when
/// [`EditOptions::timestamp_utc`] is set.
pub fn compare_bytes(
    orig: &DocxDocument,
    revised: &DocxDocument,
    opts: &EditOptions,
) -> Result<(Vec<u8>, CompareOutcome), DocxError> {
    let owned_date;
    let date = match opts.timestamp_utc.as_deref() {
        Some(d) => d,
        None => {
            owned_date = now_utc();
            &owned_date
        }
    };
    check_chars(&opts.author)?;
    check_chars(date)?;
    crate::protection::check_rewrite_allowed(revised.protection(), opts, "compare")?;
    let (a, b) = (accepted(orig, opts)?, accepted(revised, opts)?);
    let (orig, revised) = (a.as_ref().unwrap_or(orig), b.as_ref().unwrap_or(revised));
    let part = revised.main_part.as_str();
    let source = revised.package.read_part_xml_utf8(part)?;
    let (_, bom) = strip_utf8_bom(source.as_bytes());
    let mut red = scan(&source[bom..], part)?;
    red.by = format!(
        r#" w:author="{}" w:date="{}""#,
        escape(opts.author.as_str()),
        escape(date)
    );
    red.container(orig.blocks(), revised.blocks(), "/body");
    let xml = splice(red.xml, red.edits);
    let mut patch = PackagePatch::default();
    patch.replace(part, [&source.as_bytes()[..bom], xml.as_bytes()].concat());
    if opts.strip_signatures && revised.outline.digitally_signed {
        patch.strip_signatures();
    }
    crate::protection::strip_if_forced(revised, opts, &mut patch)?;
    Ok((revised.package.save_patched_to_bytes(&patch)?, red.outcome))
}

/// Compares `orig` and `revised` and atomically writes the redline `.docx` to `dst`, refusing to
/// overwrite either source file in place.
pub fn compare_save(
    orig: &DocxDocument,
    revised: &DocxDocument,
    dst: &Path,
    opts: &EditOptions,
) -> Result<CompareOutcome, DocxError> {
    let sources = [&orig.source_path, &revised.source_path];
    if sources.into_iter().flatten().any(|src| same_file(src, dst)) {
        return Err(DocxError::SameSourceAndOutput(dst.to_path_buf()));
    }
    let (bytes, outcome) = compare_bytes(orig, revised, opts)?;
    OpcPackage::from_bytes(bytes, revised.package.config())?
        .save_patched(dst, &PackagePatch::default())?;
    Ok(outcome)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The blocks of `body` as the reader gives them.
    fn blocks(body: &str) -> Vec<BodyBlock> {
        let ns = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
        let mut patch = PackagePatch::default();
        let xml = format!("<w:document {ns}><w:body>{body}</w:body></w:document>");
        patch.replace("word/document.xml", xml);
        let blank = DocxDocument::create_blank().unwrap();
        let package = blank.package.apply_patch_in_memory(&patch).unwrap();
        crate::reader::load_document(package, None).unwrap().blocks
    }

    /// `n` copies of paragraph `p`, the `i`th reading `text(i)`.
    fn paras(p: &BodyBlock, n: usize, text: impl Fn(usize) -> String) -> Vec<BodyBlock> {
        let mut out = vec![p.clone(); n];
        for (i, block) in out.iter_mut().enumerate() {
            if let BodyBlock::Paragraph(d) = block {
                d.text = text(i);
            }
        }
        out
    }

    #[test]
    fn lcs_past_the_cell_cap_matches_only_the_common_ends() {
        let a: Vec<u32> = [7].into_iter().chain(0..3000).chain([8]).collect();
        let b: Vec<u32> = [7].into_iter().chain(5000..8000).chain([8]).collect();
        assert_eq!(lcs(&a, &b, |x, y| x == y), [(0, 0), (3001, 3001)]);
        let huge = vec![(); usize::MAX / 2];
        assert!(lcs(&huge, &[(), ()], |_, _| false).is_empty());
    }

    #[test]
    fn a_gap_past_the_cap_still_pairs_tables_by_shape() {
        let tbl = |cells| {
            format!(
                "<w:tbl><w:tr>{}</w:tr></w:tbl>",
                "<w:tc><w:p/></w:tc>".repeat(cells)
            )
        };
        let base = blocks(&format!("<w:p/>{}<w:p/>{}<w:p/>", tbl(2), tbl(1)));
        let (p, two, one) = (&base[0], &base[1], &base[3]);
        // 2,101 blocks a side, no paragraph alike: one gap of over MAX_LCS_CELLS
        let side = |tag: &str, table: &BodyBlock| {
            let mut out = paras(p, 1000, |i| format!("{tag}{i}"));
            out.push(table.clone());
            out.extend(paras(p, 1100, |i| format!("{tag}{}", 1000 + i)));
            out
        };
        let old = side("o", two);
        for (table, same) in [(two, true), (one, false)] {
            let pair = |op: &Op| match op {
                Op::Same(1000, 1000) => Some(true),
                Op::Changed(1000, 1000) => Some(false),
                _ => None,
            };
            assert_eq!(
                align(&old, &side("n", table)).iter().find_map(pair),
                Some(same)
            );
        }
    }

    #[test]
    fn one_alignment_compares_at_most_max_similar_pairs_paragraphs() {
        let p = &blocks("<w:p/>")[0];
        let old = paras(p, 5000, |i| format!("alpha beta gamma {i}"));
        let new = paras(p, 5000, |i| format!("alpha beta gamma x{i}"));
        let ops = align(&old, &new);
        let changed = ops
            .iter()
            .filter(|op| matches!(op, Op::Changed(..)))
            .count();
        assert_eq!(changed, MAX_SIMILAR_PAIRS);
    }
}
