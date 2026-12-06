//! Surgical Track Changes accept/reject splicing over raw WordprocessingML XML.
//!
//! Each pass scans the part, picks revisions whose byte spans do not overlap and splices them;
//! passes repeat until none is left. Run-level `<w:ins>` / `<w:del>` go innermost first, then the
//! paragraph marks. A resolved paragraph mark joins its paragraph with the next paragraph of the
//! same container, or is just dropped when the next block is not a paragraph.
//!
//! `<w:ins>` / `<w:del>` directly in a run's `<w:rPr>`, in `<w:numPr>` or in `<w:trPr>` (tracked
//! rows) are left as they are and counted with the other unsupported revisions.

use crate::edit::{splice, Batch};
use crate::reader::{attr, is_opaque, next, xml_reader, Ns};
use crate::types::DocxError;
use quick_xml::events::Event;
use std::ops::Range;

#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Run,
    /// paragraph mark of `paras[i]`
    Mark(usize),
    Other,
}

struct Rev {
    id: String,
    del: bool,
    kind: Kind,
    open: Range<usize>,
    /// the end tag; empty right after `open` for `<w:ins/>`
    close: Range<usize>,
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
    /// the last child paragraph, while no other block followed it
    last_p: Option<usize>,
}

#[derive(Default)]
struct Scan {
    revs: Vec<Rev>,
    paras: Vec<Para>,
    /// local-name spans of `delText` / `delInstrText` tags, with the name they get when restored
    renames: Vec<(Range<usize>, &'static str)>,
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
                let parent = above(1).map_or(Open::Plain, |f| f.open);
                let mut open = Open::Plain;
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
                    ("ins" | "del", _) => {
                        let grand = above(2).map_or(Open::Plain, |f| f.open);
                        let kind = match (above(1).map_or("", |f| f.name), grand) {
                            ("rPr", Open::Ppr(i)) => Kind::Mark(i),
                            ("rPr" | "numPr" | "trPr", _) => Kind::Other,
                            _ => Kind::Run,
                        };
                        s.skipped += usize::from(kind == Kind::Other);
                        open = Open::Rev(s.revs.len());
                        s.revs.push(Rev {
                            id: attr(e, "id").unwrap_or_default(),
                            del: name == "del",
                            kind,
                            open: span.clone(),
                            close: span.end..span.end,
                        });
                    }
                    ("delText" | "delInstrText", _) => {
                        let at = span.start + 1 + qname.len();
                        s.renames.push((at - name.len()..at, restored(name)));
                    }
                    ("pPrChange", Open::Ppr(i)) => {
                        s.paras[i].tail = span.start;
                        s.skipped += 1;
                    }
                    (
                        "moveFrom" | "moveTo" | "rPrChange" | "pPrChange" | "tblPrChange"
                        | "trPrChange" | "tcPrChange" | "sectPrChange",
                        _,
                    ) => s.skipped += 1,
                    _ => {}
                }
                if !empty {
                    if opaque.is_none() && hide {
                        opaque = Some(frames.len());
                    }
                    frames.push(Frame {
                        name,
                        open,
                        last_p: None,
                    });
                }
            }
            Event::End(e) => {
                let Some(frame) = frames.pop() else { continue };
                opaque.take_if(|depth| *depth == frames.len());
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
                        s.renames
                            .push((at - frame.name.len()..at, restored(frame.name)));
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
    /// The splices of one pass and how many revisions they resolve. `only` limits the pass to the
    /// revisions with that `w:id`.
    fn plan(
        &self,
        xml: &str,
        accept: bool,
        only: Option<&str>,
    ) -> (Vec<(Range<usize>, String)>, usize) {
        let wanted = |r: &&Rev| r.kind != Kind::Other && only.is_none_or(|id| r.id == id);
        let picked: Vec<&Rev> = self.revs.iter().filter(wanted).collect();
        let (mut edits, mut count) = (Vec::new(), 0);
        for (k, r) in picked.iter().enumerate() {
            let innermost = picked
                .get(k + 1)
                .is_none_or(|inner| inner.open.start >= r.close.end);
            if r.kind != Kind::Run || !innermost {
                continue;
            }
            count += 1;
            // an accepted deletion and a rejected insertion go away with their content
            if accept == r.del {
                edits.push((r.full(), String::new()));
                continue;
            }
            edits.push((r.open.clone(), String::new()));
            if !r.close.is_empty() {
                edits.push((r.close.clone(), String::new()));
            }
            if r.del {
                let inside =
                    |n: &&(Range<usize>, &str)| r.open.end <= n.0.start && n.0.end <= r.close.start;
                let names = self.renames.iter().filter(inside);
                edits.extend(names.map(|n| (n.0.clone(), n.1.to_string())));
            }
        }
        if count > 0 {
            return (edits, count);
        }
        let mut done = 0;
        for r in &picked {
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
        (edits, count)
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
        let (edits, count) = found.plan(&xml, accept, only);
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

/// `xml` with every insertion and deletion accepted, and the number of unsupported revisions
/// (moves, property changes) left in it.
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
