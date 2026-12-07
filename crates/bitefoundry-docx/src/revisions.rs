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
//! `<w:ins>` / `<w:del>` directly in a run's `<w:rPr>`, in `<w:numPr>` or in `<w:trPr>` (tracked
//! rows) are left as they are and counted with the other unsupported revisions.

use crate::edit::{splice, Batch};
use crate::reader::{attr, is_opaque, next, xml_reader, Ns};
use crate::types::DocxError;
use quick_xml::events::Event;
use std::ops::Range;

/// A byte span and what replaces it.
type Edit = (Range<usize>, String);

#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Run,
    /// paragraph mark of `paras[i]`
    Mark(usize),
    /// `<w:rPrChange>` of a run
    RunProps,
    /// `<w:pPrChange>`
    ParaProps,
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
    /// the `<w:rPr>` / `<w:pPr>` a property change is in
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
}

struct Frame<'a> {
    /// WML local name; empty for other namespaces and inside opaque content
    name: &'a str,
    open: Open,
    start: usize,
    /// the property change among the children
    change: Option<usize>,
    /// the last child paragraph, while no other block followed it
    last_p: Option<usize>,
}

#[derive(Default)]
struct Scan {
    revs: Vec<Rev>,
    paras: Vec<Para>,
    ranges: Vec<MoveRange>,
    /// local-name spans of `delText` / `delInstrText` tags, the name they get when restored and
    /// the innermost `<w:del>` / `<w:moveFrom>` around them
    renames: Vec<(Range<usize>, &'static str, Option<usize>)>,
    /// revision elements this module does not resolve
    skipped: usize,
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
            let tag = xml[from + 1..].split(['>', '/', ' ']).next().unwrap_or("");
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
                    ("ins" | "del" | "moveFrom" | "moveTo", _) => {
                        let grand = above(2).map_or(Open::Plain, |f| f.open);
                        rev = Some(match (up(1), grand) {
                            ("rPr", Open::Ppr(i)) => Kind::Mark(i),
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
                    (
                        "rPrChange" | "pPrChange" | "tblPrChange" | "trPrChange" | "tcPrChange"
                        | "sectPrChange",
                        _,
                    ) => s.skipped += 1,
                    _ => {}
                }
                if let Some(kind) = rev {
                    s.skipped += usize::from(kind == Kind::Other);
                    open = Open::Rev(s.revs.len());
                    if let (Kind::RunProps | Kind::ParaProps, Some(f)) = (kind, frames.last_mut()) {
                        f.change = Some(s.revs.len());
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
                    if opaque.is_none() && hide {
                        opaque = Some(frames.len());
                    }
                    frames.push(Frame {
                        name,
                        open,
                        start: span.start,
                        change: None,
                        last_p: None,
                    });
                }
            }
            Event::End(e) => {
                let Some(frame) = frames.pop() else { continue };
                opaque.take_if(|depth| *depth == frames.len());
                if let Some(k) = frame.change {
                    s.revs[k].host = frame.start..span.end;
                }
                match frame.open {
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
            if matches!(r.kind, Kind::Mark(_)) {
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
                    let old = recorded(change, "rPr", part)?;
                    let old = old.repeat(usize::from(!children(old, part)?.is_empty()));
                    edits.push((r.host.clone(), old));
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
            edits.extend(markers.map(|span| (span.clone(), String::new())));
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
            edits.push((r.full(), marks.map(|m| &xml[m.full()]).collect()));
            if let (None, Some(sect)) = (&a.sect, &b.sect) {
                edits.push((a.tail..a.tail, xml[sect.clone()].to_string()));
            }
            let between = &xml[a.close.end..b.open.start];
            let (to, close) = match &b.ppr {
                _ if b.close.is_empty() => (b.open.end, &xml[a.close.clone()]),
                Some(ppr) => (ppr.end, ""),
                None => (b.open.end, ""),
            };
            edits.push((a.close.start..to, format!("{between}{close}")));
        }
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

/// `xml` with every insertion, deletion, move and run or paragraph property change accepted, and
/// the number of unsupported revisions (table and section property changes, tracked rows) left
/// in it.
pub(crate) fn accept_all_in_xml(xml: &str, part: &str) -> Result<(String, usize), DocxError> {
    let (out, _, skipped) = resolve(xml, part, true, None)?;
    Ok((out, skipped))
}

pub(crate) fn apply_accept_revision(
    batch: &mut Batch<'_>,
    xml: &str,
    id: &str,
) -> Result<String, DocxError> {
    one(xml, batch.part, true, id)
}

pub(crate) fn apply_reject_revision(
    batch: &mut Batch<'_>,
    xml: &str,
    id: &str,
) -> Result<String, DocxError> {
    one(xml, batch.part, false, id)
}

pub(crate) fn apply_accept_all_revisions(
    batch: &mut Batch<'_>,
    xml: &str,
) -> Result<String, DocxError> {
    let (out, skipped) = accept_all_in_xml(xml, batch.part)?;
    batch.outcome.skipped_revisions += skipped;
    Ok(out)
}

pub(crate) fn apply_reject_all_revisions(
    batch: &mut Batch<'_>,
    xml: &str,
) -> Result<String, DocxError> {
    let (out, _, skipped) = resolve(xml, batch.part, false, None)?;
    batch.outcome.skipped_revisions += skipped;
    Ok(out)
}
