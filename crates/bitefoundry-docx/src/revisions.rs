//! Surgical Track Changes accept/reject splicing over raw WordprocessingML XML.
//!
//! Each pass scans the part, picks revisions whose byte spans do not overlap and splices them;
//! passes repeat until none is left. Run-level `<w:ins>` / `<w:del>` go innermost first, then the
//! paragraph marks. A resolved paragraph mark joins its paragraph with the next paragraph of the
//! same container, or is just dropped when the next block is not a paragraph.
//!
//! `<w:moveFrom>` / `<w:moveTo>` resolve like a deletion / an insertion. The wrappers inside
//! move ranges of one `w:name` resolve together, and the range markers go with them. A rejected
//! `<w:rPrChange>` / `<w:pPrChange>` puts the properties it recorded back.
//!
//! Structural revisions go last, on the element that owns them: `<w:ins>` / `<w:del>` in a
//! `<w:trPr>` keep or remove the whole row (and the table with its last row), and a rejected table,
//! row, cell, section or paragraph-mark property change puts the recorded properties back.
//!
//! `<w:ins>` / `<w:del>` directly in a run's `<w:rPr>` or in `<w:numPr>`, cell revisions
//! (`<w:cellIns>`, `<w:cellDel>`, `<w:cellMerge>`) and `<w:numberingChange>` are left as they are
//! and counted as unsupported.

use crate::edit::{close_tag, missing_ns, splice, with_ns, Batch};
use crate::reader::{attr, is_opaque, next, xml_err, xml_reader, Ns};
use crate::table_ops::promote_vmerge;
use crate::types::DocxError;
use quick_xml::events::Event;
use std::cmp::Reverse;
use std::ops::Range;

/// A byte span and what replaces it.
type Edit = (Range<usize>, String);

/// A property change resolved on the container that owns it: its name, the container it is in and
/// records, the children of the container it does not record, and whether those go first.
type Rule = (&'static str, &'static str, &'static [&'static str], bool);

const RULES: [Rule; 7] = [
    ("tblPrChange", "tblPr", &[], false),
    ("tblGridChange", "tblGrid", &[], false),
    ("tblPrExChange", "tblPrEx", &[], false),
    ("trPrChange", "trPr", &["ins", "del"], false),
    (
        "tcPrChange",
        "tcPr",
        &["cellIns", "cellDel", "cellMerge"],
        false,
    ),
    (
        "sectPrChange",
        "sectPr",
        &["headerReference", "footerReference"],
        true,
    ),
    // of a paragraph mark
    (
        "rPrChange",
        "rPr",
        &["ins", "del", "moveFrom", "moveTo"],
        true,
    ),
];

#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Run,
    /// paragraph mark of `paras[i]`
    Mark(usize),
    /// `<w:rPrChange>` of a run
    RunProps,
    /// `<w:pPrChange>`
    ParaProps,
    /// `<w:ins>` / `<w:del>` in the `<w:trPr>` of a row of `tables[i]`
    Row(usize),
    /// the property change of `RULES[i]`
    Props(usize),
    Other,
}

struct Rev {
    id: String,
    /// `<w:del>` or `<w:moveFrom>`
    del: bool,
    /// `<w:moveFrom>` or `<w:moveTo>`
    moved: bool,
    kind: Kind,
    open: Range<usize>,
    /// the end tag; empty right after `open` for `<w:ins/>`
    close: Range<usize>,
    /// the properties element a property change is in; the `<w:tr>` of a tracked row
    host: Range<usize>,
}

/// `<w:moveFromRangeStart>` / `<w:moveToRangeStart>` and the end marker with the same `w:id`.
struct MoveRange {
    from: bool,
    id: String,
    name: String,
    start: Range<usize>,
    end: Option<Range<usize>>,
}

impl Rev {
    fn full(&self) -> Range<usize> {
        self.open.start..self.close.end
    }
}

struct Para {
    open: Range<usize>,
    /// the end tag; empty right after `open` for `<w:p/>`
    close: Range<usize>,
    ppr: Option<Range<usize>>,
    /// where a `<w:sectPr>` goes in the `<w:pPr>`: before `<w:pPrChange>` or the end tag
    tail: usize,
    sect: Option<Range<usize>>,
    /// the paragraph that follows in the same container with only range markers in between
    next: Option<usize>,
}

/// What an open element is to the scan.
#[derive(Clone, Copy)]
enum Open {
    Plain,
    Rev(usize),
    Para(usize),
    Ppr(usize),
    Sect(usize),
    Table(usize),
    /// a row of `tables[i]`
    Row(usize),
}

struct Frame<'a> {
    /// WML local name; empty for other namespaces and inside opaque content
    name: &'a str,
    open: Open,
    start: usize,
    /// the revisions this element is the host of
    hosted: Vec<usize>,
    /// the last child paragraph, while no other block followed it
    last_p: Option<usize>,
}

#[derive(Default)]
struct Scan {
    revs: Vec<Rev>,
    paras: Vec<Para>,
    /// span and row count of each `<w:tbl>`, and whether `<w:body>` is its parent
    tables: Vec<(Range<usize>, usize, bool)>,
    /// paragraphs that are children of `<w:body>`
    body_paras: usize,
    ranges: Vec<MoveRange>,
    /// local-name spans of `delText` / `delInstrText` tags, the name they get when restored and
    /// the innermost `<w:del>` / `<w:moveFrom>` around them
    renames: Vec<(Range<usize>, &'static str, Option<usize>)>,
    /// revision elements this module does not resolve
    skipped: usize,
}

/// Revision elements that are counted and left as they are.
fn unsupported(name: &str) -> bool {
    name.ends_with("Change") || matches!(name, "cellIns" | "cellDel" | "cellMerge")
}

fn restored(name: &str) -> &'static str {
    if name == "delText" {
        "t"
    } else {
        "instrText"
    }
}

fn owner(frames: &[Frame], revs: &[Rev]) -> Option<usize> {
    frames.iter().rev().find_map(|f| match f.open {
        Open::Rev(k) if revs[k].del => Some(k),
        _ => None,
    })
}

/// Local names and spans of the child elements of the element `xml` is.
fn children<'a>(xml: &'a str, part: &str) -> Result<Vec<(&'a str, Range<usize>)>, DocxError> {
    let mut reader = xml_reader(xml);
    let (mut out, mut depth, mut from) = (Vec::new(), 0, 0);
    loop {
        let start = reader.buffer_position() as usize;
        let event = next(&mut reader, part)?.1;
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(_) | Event::Empty(_) if depth == 1 => from = start,
            Event::Eof => return Ok(out),
            _ => {}
        }
        depth -= usize::from(matches!(event, Event::End(_)));
        if depth == 1 && matches!(event, Event::Empty(_) | Event::End(_)) {
            let tag = xml[from + 1..]
                .split(|c: char| c.is_whitespace() || matches!(c, '>' | '/'))
                .next()
                .unwrap_or("");
            out.push((tag.rsplit(':').next().unwrap_or(tag), from..end));
        }
        depth += usize::from(matches!(event, Event::Start(_)));
    }
}

/// The `<w:rPr>` / `<w:pPr>` (`tag`) a property change recorded, or nothing.
fn recorded<'a>(change: &'a str, tag: &str, part: &str) -> Result<&'a str, DocxError> {
    let old = children(change, part)?.into_iter().find(|c| c.0 == tag);
    Ok(old.map_or("", |c| &change[c.1]))
}

/// The `<w:rPr>` the `<w:rPrChange>` at `at` in `xml` recorded, with the namespaces that one
/// declares, or nothing when it holds no properties.
pub(crate) fn recorded_rpr(xml: &str, at: Range<usize>, part: &str) -> Result<String, DocxError> {
    let old = recorded(&xml[at.clone()], "rPr", part)?;
    let old = old.repeat(usize::from(!children(old, part)?.is_empty()));
    Ok(with_ns(&old, xml, at))
}

/// The container `host` with the properties `change` recorded in place of its own. What the
/// change does not record (row and paragraph-mark revisions, header and footer references) stays.
fn restore(
    host: &str,
    change: &str,
    (_, tag, keep, first): Rule,
    part: &str,
) -> Result<String, DocxError> {
    let (kids, old) = (children(host, part)?, recorded(change, tag, part)?);
    let own = kids.iter().filter(|c| keep.contains(&c.0));
    let own: String = own.map(|c| &host[c.1.clone()]).collect();
    let back = children(old, part)?;
    let back = back.iter().filter(|c| !keep.contains(&c.0));
    let back: String = back.map(|c| &old[c.1.clone()]).collect();
    let (head, tail) = (
        &host[..kids[0].1.start],
        &host[kids[kids.len() - 1].1.end..],
    );
    let (a, b) = if first { (own, back) } else { (back, own) };
    Ok(format!("{head}{a}{b}{tail}"))
}

fn scan(xml: &str, part: &str) -> Result<Scan, DocxError> {
    let mut reader = xml_reader(xml);
    let (mut s, mut frames, mut opaque) = (Scan::default(), Vec::<Frame>::new(), None);
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let span = start..reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                let (qname, local) = (e.name(), e.local_name());
                let (qname, local): (&str, &str) = (qname.as_ref(), local.as_ref());
                let hide = opaque.is_some() || is_opaque(ns, local);
                let at = span.start + 1 + qname.len();
                let name = if ns == Ns::W && !hide {
                    &xml[at - local.len()..at]
                } else {
                    ""
                };
                let at = s.paras.len();
                if let Some(parent) = frames.last_mut() {
                    if name == "p" {
                        if let Some(prev) = parent.last_p.replace(at) {
                            s.paras[prev].next = Some(at);
                        }
                    } else if !(name.starts_with("bookmark") || name.starts_with("commentRange")) {
                        parent.last_p = None;
                    }
                }
                let above = |k: usize| frames.len().checked_sub(k).map(|i| &frames[i]);
                let up = |k: usize| above(k).map_or("", |f| f.name);
                let parent = above(1).map_or(Open::Plain, |f| f.open);
                let (mut open, mut rev) = (Open::Plain, None);
                match (name, parent) {
                    ("p", _) => {
                        s.body_paras += usize::from(up(1) == "body");
                        s.paras.push(Para {
                            open: span.clone(),
                            close: span.end..span.end,
                            ppr: None,
                            tail: 0,
                            sect: None,
                            next: None,
                        });
                        open = Open::Para(at);
                    }
                    ("pPr", Open::Para(i)) => {
                        s.paras[i].ppr = Some(span.clone());
                        open = Open::Ppr(i);
                    }
                    ("sectPr", Open::Ppr(i)) => {
                        s.paras[i].sect = Some(span.clone());
                        open = Open::Sect(i);
                    }
                    ("tbl", _) => {
                        open = Open::Table(s.tables.len());
                        s.tables.push((span.clone(), 0, up(1) == "body"));
                    }
                    ("tr", _) => {
                        let table = frames.iter().rev().find_map(|f| match f.open {
                            Open::Table(t) => Some(t),
                            _ => None,
                        });
                        if let Some(t) = table {
                            s.tables[t].1 += 1;
                            open = Open::Row(t);
                        }
                    }
                    ("ins" | "del" | "moveFrom" | "moveTo", _) => {
                        let grand = above(2).map_or(Open::Plain, |f| f.open);
                        rev = Some(match (up(1), grand) {
                            ("rPr", Open::Ppr(i)) => Kind::Mark(i),
                            ("trPr", Open::Row(t)) if !name.starts_with("move") => Kind::Row(t),
                            ("rPr" | "numPr" | "trPr", _) => Kind::Other,
                            _ => Kind::Run,
                        });
                    }
                    ("delText" | "delInstrText", _) => {
                        let at = span.start + 1 + qname.len();
                        let by = owner(&frames, &s.revs);
                        s.renames.push((at - name.len()..at, restored(name), by));
                    }
                    ("pPrChange", Open::Ppr(i)) => {
                        s.paras[i].tail = span.start;
                        rev = Some(Kind::ParaProps);
                    }
                    ("rPrChange", _) if (up(1), up(2)) == ("rPr", "r") => {
                        rev = Some(Kind::RunProps)
                    }
                    ("moveFromRangeStart" | "moveToRangeStart", _) => s.ranges.push(MoveRange {
                        from: name == "moveFromRangeStart",
                        id: attr(e, "id").unwrap_or_default(),
                        name: attr(e, "name").unwrap_or_default(),
                        start: span.clone(),
                        end: None,
                    }),
                    ("moveFromRangeEnd" | "moveToRangeEnd", _) => {
                        let (from, id) = (name == "moveFromRangeEnd", attr(e, "id"));
                        let pending = |m: &&mut MoveRange| {
                            m.from == from && m.end.is_none() && Some(&m.id) == id.as_ref()
                        };
                        if let Some(m) = s.ranges.iter_mut().find(pending) {
                            m.end = Some(span.clone());
                        }
                    }
                    _ => {
                        let mark = name != "rPrChange" || up(2) == "pPr";
                        let rule = |r: &Rule| r.0 == name && r.1 == up(1) && mark;
                        match RULES.iter().position(rule) {
                            Some(i) => rev = Some(Kind::Props(i)),
                            None => s.skipped += usize::from(unsupported(name)),
                        }
                    }
                }
                if let Some(kind) = rev {
                    s.skipped += usize::from(kind == Kind::Other);
                    open = Open::Rev(s.revs.len());
                    let host = match kind {
                        Kind::RunProps | Kind::ParaProps | Kind::Props(_) => 1,
                        Kind::Row(_) => 2,
                        _ => usize::MAX,
                    };
                    if let Some(at) = frames.len().checked_sub(host) {
                        frames[at].hosted.push(s.revs.len());
                    }
                    s.revs.push(Rev {
                        id: attr(e, "id").unwrap_or_default(),
                        del: matches!(name, "del" | "moveFrom"),
                        moved: name.starts_with("move"),
                        kind,
                        open: span.clone(),
                        close: span.end..span.end,
                        host: 0..0,
                    });
                }
                if !empty {
                    // what a property change recorded is history, not a revision of its own
                    if opaque.is_none() && (hide || name.ends_with("Change")) {
                        opaque = Some(frames.len());
                    }
                    frames.push(Frame {
                        name,
                        open,
                        start: span.start,
                        hosted: Vec::new(),
                        last_p: None,
                    });
                }
            }
            Event::End(e) => {
                let Some(frame) = frames.pop() else { continue };
                opaque.take_if(|depth| *depth == frames.len());
                for k in frame.hosted {
                    s.revs[k].host = frame.start..span.end;
                }
                match frame.open {
                    Open::Table(t) => s.tables[t].0.end = span.end,
                    Open::Row(_) => {}
                    Open::Rev(k) => s.revs[k].close = span,
                    Open::Para(i) => s.paras[i].close = span,
                    Open::Sect(i) => {
                        s.paras[i].sect = s.paras[i].sect.take().map(|r| r.start..span.end)
                    }
                    Open::Ppr(i) => {
                        let p = &mut s.paras[i];
                        p.ppr = p.ppr.take().map(|r| r.start..span.end);
                        if p.tail == 0 {
                            p.tail = span.start;
                        }
                    }
                    Open::Plain if matches!(frame.name, "delText" | "delInstrText") => {
                        let qname = e.name();
                        let qname: &str = qname.as_ref();
                        let at = span.start + 2 + qname.len();
                        let by = owner(&frames, &s.revs);
                        s.renames
                            .push((at - frame.name.len()..at, restored(frame.name), by));
                    }
                    Open::Plain => {}
                }
            }
            Event::Eof => return Ok(s),
            _ => {}
        }
    }
}

impl Scan {
    /// The `w:name` of the move range a move wrapper is in.
    fn group(&self, r: &Rev) -> Option<&str> {
        let around = |m: &&MoveRange| {
            let end = m.end.as_ref().is_some_and(|e| r.close.end <= e.start);
            m.from == r.del && m.start.end <= r.open.start && end
        };
        let found = self.ranges.iter().find(around);
        found
            .filter(|_| r.moved && r.kind == Kind::Run)
            .map(|m| &*m.name)
    }

    /// The splices of one pass and how many revisions they resolve. `only` limits the pass to the
    /// revisions with that `w:id`, and to the whole named move one of them or a range marker with
    /// that `w:id` belongs to.
    fn plan(
        &self,
        xml: &str,
        part: &str,
        accept: bool,
        only: Option<&str>,
    ) -> Result<(Vec<Edit>, usize), DocxError> {
        let by_id = |id: &str| {
            let revs = self.revs.iter().filter(move |r| r.id == id);
            let ranges = self.ranges.iter().filter(move |m| m.id == id);
            revs.filter_map(|r| self.group(r))
                .chain(ranges.map(|m| &*m.name))
                .collect()
        };
        let all = || self.ranges.iter().map(|m| &*m.name).collect();
        let mut moves: Vec<&str> = only.map_or_else(all, by_id);
        moves.sort_unstable();
        moves.dedup();
        let wanted = |r: &Rev| {
            let hit = |id| r.id == id || self.group(r).is_some_and(|g| moves.contains(&g));
            r.kind != Kind::Other && only.is_none_or(hit)
        };
        let picked: Vec<usize> = (0..self.revs.len())
            .filter(|k| wanted(&self.revs[*k]))
            .collect();
        let (mut edits, mut count, mut gone) = (Vec::new(), 0, Vec::new());
        for (n, &k) in picked.iter().enumerate() {
            let r = &self.revs[k];
            let innermost = picked
                .get(n + 1)
                .is_none_or(|inner| self.revs[*inner].open.start >= r.close.end);
            if matches!(r.kind, Kind::Mark(_) | Kind::Row(_) | Kind::Props(_)) {
                continue;
            }
            if !innermost {
                // the move waits for the pass that resolves this wrapper
                moves.retain(|g| Some(*g) != self.group(r));
                continue;
            }
            count += 1;
            let change = &xml[r.full()];
            match r.kind {
                Kind::RunProps | Kind::ParaProps if accept => edits.push((r.full(), String::new())),
                Kind::RunProps => {
                    let old = recorded_rpr(xml, r.full(), part)?;
                    edits.push((r.host.clone(), with_ns(&old, xml, r.host.clone())));
                }
                Kind::ParaProps => {
                    let (host, old) = (&xml[r.host.clone()], recorded(change, "pPr", part)?);
                    let kids = children(host, part)?;
                    // the paragraph mark's `<w:rPr>` and the `<w:sectPr>` are not recorded
                    let own = kids.iter().filter(|c| matches!(c.0, "rPr" | "sectPr"));
                    let mut inner: String = children(old, part)?
                        .iter()
                        .map(|c| &old[c.1.clone()])
                        .collect();
                    inner.extend(own.map(|c| &host[c.1.clone()]));
                    if !inner.is_empty() {
                        let (head, tail) = (
                            &host[..kids[0].1.start],
                            &host[kids[kids.len() - 1].1.end..],
                        );
                        inner = format!("{head}{inner}{tail}");
                    }
                    edits.push((r.host.clone(), inner));
                }
                // an accepted deletion and a rejected insertion go away with their content
                _ if accept == r.del => {
                    gone.push(r.full());
                    edits.push((r.full(), String::new()));
                }
                _ => {
                    edits.push((r.open.clone(), String::new()));
                    // what stays takes along the namespaces the wrapper declares
                    for (_, kid) in children(change, part)? {
                        let (at, kid) = (r.open.start + kid.start, &change[kid]);
                        let declared = missing_ns(kid, xml, r.full());
                        edits.extend(declared.map(|(r, new)| (at + r.start..at + r.end, new)));
                    }
                    if !r.close.is_empty() {
                        edits.push((r.close.clone(), String::new()));
                    }
                    let names = self.renames.iter().filter(|n| r.del && n.2 == Some(k));
                    edits.extend(names.map(|n| (n.0.clone(), n.1.to_string())));
                }
            }
        }
        for m in self.ranges.iter().filter(|m| moves.contains(&&*m.name)) {
            let kept = |span: &&Range<usize>| {
                !gone
                    .iter()
                    .any(|g| g.start <= span.start && span.end <= g.end)
            };
            let markers = [Some(&m.start), m.end.as_ref()]
                .into_iter()
                .flatten()
                .filter(kept);
            for span in markers {
                edits.retain(|e| !(span.start < e.0.start && e.0.end <= span.end));
                edits.push((span.clone(), String::new()));
            }
            count += 1;
        }
        if count > 0 {
            return Ok((edits, count));
        }
        let mut done = 0;
        for r in picked.iter().map(|k| &self.revs[*k]) {
            let Kind::Mark(i) = r.kind else { continue };
            let a = &self.paras[i];
            // an accepted deletion and a rejected insertion of the mark join the next paragraph
            let next = a.next.filter(|_| accept == r.del);
            let span = next.map_or(r.full(), |j| a.open.start..self.paras[j].close.end);
            if span.start < done {
                continue;
            }
            (done, count) = (span.end, count + 1);
            let Some(j) = next else {
                edits.push((r.full(), String::new()));
                continue;
            };
            let b = &self.paras[j];
            // the next paragraph's own mark revisions stay pending on the joined paragraph
            let marks = self.revs.iter().filter(|m| m.kind == Kind::Mark(j));
            // of a paragraph that goes whole, not even its `w14:paraId` stays on the next one
            let from = a.ppr.as_ref().map_or(a.open.end, |ppr| ppr.end);
            let left = &xml[from..a.close.start];
            let keeps = r.del && (left.contains(":r>") || left.contains(":r "));
            let b_open = &xml[b.open.clone()];
            // what moves from the next paragraph takes along the namespaces declared around it
            let at = b.ppr.as_ref().map_or(0, |ppr| ppr.start);
            let ppr = b.ppr.clone().map_or("", |ppr| &xml[ppr]);
            let kids = children(ppr, part)?;
            let moved = |span: Range<usize>| {
                let around = kids.iter().map(|k| k.1.clone());
                let around = around.filter(|k| at + k.start < span.start && span.end < at + k.end);
                let around = around.map(|k| at + k.start..at + k.end);
                let around = around.chain(b.ppr.clone()).chain([b.open.clone()]);
                let own = xml[span.clone()].to_string();
                around.fold(own, |out, tag| with_ns(&out, xml, tag))
            };
            edits.push((r.full(), marks.map(|m| moved(m.full())).collect()));
            if let (None, Some(sect)) = (&a.sect, &b.sect) {
                edits.push((a.tail..a.tail, moved(sect.clone())));
            }
            let (to, close) = match &b.ppr {
                _ if b.close.is_empty() && keeps => (b.open.end, close_tag(&xml[a.open.clone()])),
                _ if b.close.is_empty() => (b.open.end, close_tag(b_open)),
                Some(ppr) => (ppr.end, String::new()),
                None => (b.open.end, String::new()),
            };
            let gone = if keeps { b } else { a };
            let from = gone.open.start;
            for (_, kid) in children(&xml[from..gone.close.end], part)? {
                let (start, kid) = (from + kid.start, &xml[from + kid.start..from + kid.end]);
                // the properties of the next paragraph are gone
                let declared = missing_ns(kid, xml, gone.open.clone());
                let declared = declared.filter(|_| !keeps || start >= to);
                edits.extend(declared.map(|(r, new)| (start + r.start..start + r.end, new)));
            }
            if !keeps {
                let open = b_open.strip_suffix("/>").map(|tag| format!("{tag}>"));
                edits.push((a.open.clone(), open.unwrap_or_else(|| b_open.to_string())));
            } else if !b.close.is_empty() {
                edits.push((b.close.clone(), close_tag(&xml[a.open.clone()])));
            }
            let between = &xml[a.close.end..b.open.start];
            edits.push((a.close.start..to, format!("{between}{close}")));
        }
        if count > 0 {
            return Ok((edits, count));
        }
        // structural revisions: whole rows, then what is left of the property changes
        // `rows[t]`: where the rows that leave `tables[t]` start
        let (mut found, mut rows) = (Vec::<Edit>::new(), vec![Vec::new(); self.tables.len()]);
        for r in picked.iter().map(|k| &self.revs[*k]) {
            match r.kind {
                // an accepted deletion and a rejected insertion remove the row
                Kind::Row(t) if accept == r.del => {
                    if !found.iter().any(|f| f.0 == r.host) {
                        rows[t].push(r.host.start);
                        found.push((r.host.clone(), String::new()));
                    }
                }
                Kind::Row(_) => found.push((r.full(), String::new())),
                Kind::Props(_) if accept => found.push((r.full(), String::new())),
                Kind::Props(i) => {
                    let (host, change) = (&xml[r.host.clone()], &xml[r.full()]);
                    found.push((r.host.clone(), restore(host, change, RULES[i], part)?));
                }
                _ => {}
            }
        }
        let mut heirs = Vec::new();
        for (t, gone) in self.tables.iter().zip(&rows) {
            if gone.is_empty() {
                continue;
            }
            if gone.len() < t.1 {
                // a vertical merge that started in a removed row starts in the next one left
                heirs.extend(promote_vmerge(xml, part, t.0.start, gone)?);
            } else {
                // a table goes with its last row; a body it leaves without a paragraph gets one
                let filler = if t.2 && self.body_paras == 0 {
                    "<w:p/>"
                } else {
                    ""
                };
                found.push((t.0.clone(), filler.to_string()));
            }
        }
        // what lies inside an earlier splice waits for the next pass, or is gone with it
        found.sort_by_key(|f| (f.0.start, Reverse(f.0.end)));
        let mut done = 0;
        for f in found {
            if f.0.start >= done {
                (done, count) = (f.0.end, count + 1);
                edits.push(f);
            }
        }
        let inside = |h: &Edit| {
            edits
                .iter()
                .any(|e| e.0.start <= h.0.start && h.0.end <= e.0.end)
        };
        heirs.retain(|h| !inside(h));
        edits.extend(heirs);
        Ok((edits, count))
    }
}

/// The resolved XML, how many revisions were resolved and how many unsupported ones remain.
fn resolve(
    xml: &str,
    part: &str,
    accept: bool,
    only: Option<&str>,
) -> Result<(String, usize, usize), DocxError> {
    let (mut xml, mut resolved) = (xml.to_string(), 0);
    loop {
        let found = scan(&xml, part)?;
        let (edits, count) = found.plan(&xml, part, accept, only)?;
        if count == 0 {
            return Ok((xml, resolved, found.skipped));
        }
        resolved += count;
        xml = splice(&xml, edits);
    }
}

fn one(xml: &str, part: &str, accept: bool, id: &str) -> Result<String, DocxError> {
    match resolve(xml, part, accept, Some(id))? {
        (_, 0, _) => Err(DocxError::TargetNotFound(format!("revision {id}"))),
        (out, ..) => Ok(out),
    }
}

/// The part `xml` with every supported revision accepted or rejected, how many were resolved and
/// how many unsupported ones are left in it. A leading byte order mark is kept.
#[allow(dead_code)] // for `sanitize`: headers, footers, footnotes and endnotes
pub(crate) fn resolve_xml_part(
    xml: &[u8],
    part: &str,
    accept: bool,
) -> Result<(Vec<u8>, usize, usize), DocxError> {
    let (body, bom) = bitefoundry_opc::strip_utf8_bom(xml);
    let text = std::str::from_utf8(body).map_err(|e| xml_err(part, e))?;
    let (out, resolved, skipped) = resolve(text, part, accept, None)?;
    Ok(([&xml[..bom], out.as_bytes()].concat(), resolved, skipped))
}

/// `xml` with every supported revision accepted, and the number of unsupported revisions left in
/// it.
pub(crate) fn accept_all_in_xml(xml: &str, part: &str) -> Result<(String, usize), DocxError> {
    let (out, _, skipped) = resolve(xml, part, true, None)?;
    Ok((out, skipped))
}

pub(crate) fn apply_accept_revision(
    batch: &mut Batch<'_>,
    xml: &str,
    id: &str,
) -> Result<String, DocxError> {
    one(xml, batch.main, true, id)
}

pub(crate) fn apply_reject_revision(
    batch: &mut Batch<'_>,
    xml: &str,
    id: &str,
) -> Result<String, DocxError> {
    one(xml, batch.main, false, id)
}

pub(crate) fn apply_accept_all_revisions(
    batch: &mut Batch<'_>,
    xml: &str,
) -> Result<String, DocxError> {
    let (out, skipped) = accept_all_in_xml(xml, batch.main)?;
    batch.outcome.skipped_revisions += skipped;
    Ok(out)
}

pub(crate) fn apply_reject_all_revisions(
    batch: &mut Batch<'_>,
    xml: &str,
) -> Result<String, DocxError> {
    let (out, _, skipped) = resolve(xml, batch.main, false, None)?;
    batch.outcome.skipped_revisions += skipped;
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::resolve_xml_part;

    #[test]
    fn a_header_part_resolves_with_its_byte_order_mark() {
        let ns = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
        let part = |row: &str, text: &str| {
            format!(
                "\u{feff}<w:hdr {ns}><w:tbl><w:tblPr/>{row}</w:tbl><w:p>{text}</w:p><w:p><w:pPr><w:numPr><w:ins w:id=\"3\"/></w:numPr></w:pPr></w:p></w:hdr>"
            )
        };
        let row = |trpr: &str| format!("<w:tr>{trpr}<w:tc><w:p/></w:tc></w:tr>");
        let source = part(
            &format!(
                "{}{}",
                row(""),
                row(r#"<w:trPr><w:del w:id="1"/></w:trPr>"#)
            ),
            r#"<w:ins w:id="2"><w:r><w:t>갑</w:t></w:r></w:ins>"#,
        );
        let run = "<w:r><w:t>갑</w:t></w:r>";

        let (out, resolved, skipped) = resolve_xml_part(source.as_bytes(), "h.xml", true).unwrap();
        assert_eq!(String::from_utf8(out).unwrap(), part(&row(""), run));
        assert_eq!((resolved, skipped), (2, 1));
        let (out, resolved, skipped) = resolve_xml_part(source.as_bytes(), "h.xml", false).unwrap();
        let kept = format!("{}{}", row(""), row("<w:trPr></w:trPr>"));
        assert_eq!(String::from_utf8(out).unwrap(), part(&kept, ""));
        assert_eq!((resolved, skipped), (2, 1));
        assert!(resolve_xml_part(b"\xff", "h.xml", true).is_err());
    }
}
