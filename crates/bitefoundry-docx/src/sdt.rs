//! Content controls (`<w:sdt>`) of the main part: reading them and setting their value.
//!
//! A control is never counted as a paragraph or table. A block-level control of the body or of a
//! cell is transparent to `/body/p[N]` and `/body/tbl[T]`: the paragraphs and tables it holds
//! count as the body's (or the cell's) own. Each control also gets a path of its own under the
//! nearest addressable ancestor: `/body/sdt[1]` (block level), `/body/p[2]/sdt[1]` (inside a
//! paragraph), `/body/tbl[1]/tr[1]/tc[1]/sdt[1]` (inside a cell), `/body/tbl[1]/sdt[1]` (around
//! rows), `/body/tbl[1]/tr[1]/sdt[1]` (around cells) and `/body/sdt[1]/sdt[1]` (nested). What a
//! control around rows or cells holds has no paragraph or table path.
//!
//! Setting a value rewrites the control's state in `<w:sdtPr>` and the text of its first text
//! run; the run's `<w:rPr>`, the paragraph and everything outside the control stay as written.

use crate::edit::{check_chars, invalid, replace_xml_attr, splice, Batch, Block, EditRoot};
use crate::fields::{esc_attr, evaluate_date, run_xml};
use crate::page_setup::{children, on, Kid};
use crate::reader::{attr, decode_ref, is_opaque, next, xml_err, xml_reader, Mark, Ns, Tracker};
use crate::types::{DocxError, SdtControl, SdtInsertKind, SdtKind, SdtLock, SdtOption, SdtValue};
use bitefoundry_opc::{
    parse_relationships, rels_path_for, resolve_rel_target, strip_utf8_bom, xml_escape_text,
};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use std::ops::Range;

/// What a control's `<w:sdtContent>` may hold, from where the control stands.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Level {
    /// among paragraphs and tables
    Block,
    /// among the runs of a paragraph
    Inline,
    /// around table rows or cells
    Other,
}

/// A run inside a control's content.
#[derive(Clone)]
struct Run {
    range: Range<usize>,
    /// end of the run's start tag
    open_end: usize,
    rpr: Option<Range<usize>>,
    has_text: bool,
}

/// One `<w:sdt>` with the source ranges an edit needs.
pub(crate) struct RawSdt {
    pub(crate) control: SdtControl,
    range: Range<usize>,
    pr: Option<Range<usize>>,
    content: Option<Range<usize>>,
    runs: Vec<Run>,
    level: Level,
    /// a `<w:comboBox>`, which also takes text that is not on its list
    combo: bool,
}

/// An addressable ancestor: the body, a paragraph, table, row, cell or control.
struct Frame {
    path: String,
    depth: usize,
    sdts: usize,
    rows: usize,
}

struct Open {
    raw: RawSdt,
    depth: usize,
    /// how many opaque containers were open around the control
    opaque: usize,
    in_content: bool,
    seen_para: bool,
}

impl Open {
    /// Whether content at opaque level opaque is this control's own visible content.
    fn takes(&self, opaque: usize) -> bool {
        self.in_content && self.opaque == opaque
    }
}

/// The element whose end tag finishes something.
#[derive(Clone, Copy)]
enum What {
    Sdt,
    Pr,
    Content,
    Run,
    Rpr,
    Text,
    Opaque,
}

#[derive(Default)]
struct Walk {
    root: EditRoot,
    tracker: Tracker,
    names: Vec<String>,
    frames: Vec<Frame>,
    open: Vec<Open>,
    done: Vec<RawSdt>,
    marks: Vec<(usize, What)>,
    /// the open run of a control: its depth and opaque level
    run: Option<(usize, usize, Run)>,
    opaque: usize,
    section: usize,
    section_break: bool,
    /// depth of the open `/body/p[N]` paragraph
    body_para: Option<usize>,
}

impl Walk {
    fn frame(&mut self, path: String) {
        let depth = self.tracker.depth;
        self.frames.push(Frame {
            path,
            depth,
            sdts: 0,
            rows: 0,
        });
    }

    fn push_str(&mut self, text: &str) {
        let opaque = self.opaque;
        for o in self.open.iter_mut().filter(|o| o.takes(opaque)) {
            o.raw.control.text.push_str(text);
        }
    }

    fn start(&mut self, ns: Ns, name: &str, span: Range<usize>, empty: bool) {
        let local = if ns == Ns::W { name } else { "" };
        match self.tracker.open(ns, local) {
            Mark::Para(path) => {
                if path.starts_with("/body/p[") {
                    self.body_para = Some(self.tracker.depth);
                }
                self.frame(path);
            }
            Mark::Table(path) | Mark::Cell(path) => self.frame(path),
            Mark::Row => {
                let path = self.frames.last_mut().map_or(String::new(), |t| {
                    t.rows += 1;
                    format!("{}/tr[{}]", t.path, t.rows)
                });
                self.frame(path);
            }
            _ if local == self.root.container() && self.frames.is_empty() => {
                self.frame(self.root.prefix().into())
            }
            _ => {}
        }
        let depth = self.tracker.depth;
        let in_sdt = self.open.last().is_some_and(|o| o.depth + 1 == depth);
        let in_run = self.run.as_ref().is_some_and(|r| r.0 + 1 == depth);
        let what = match local {
            _ if is_opaque(ns, name) => {
                self.opaque += 1;
                Some(What::Opaque)
            }
            "sdt" if !self.frames.is_empty() => {
                self.open_sdt(span.clone());
                Some(What::Sdt)
            }
            "sdtPr" if in_sdt => {
                if let Some(o) = self.open.last_mut() {
                    o.raw.pr = Some(span.clone());
                }
                Some(What::Pr)
            }
            "sdtContent" if in_sdt => {
                if let Some(o) = self.open.last_mut() {
                    o.raw.content = Some(span.clone());
                    o.in_content = true;
                }
                Some(What::Content)
            }
            "r" if self.run.is_none() && !self.open.is_empty() => {
                let run = Run {
                    range: span.clone(),
                    open_end: span.end,
                    rpr: None,
                    has_text: false,
                };
                self.run = Some((depth, self.opaque, run));
                Some(What::Run)
            }
            "rPr" if in_run => {
                if let Some((_, _, run)) = self.run.as_mut() {
                    run.rpr = Some(span.clone());
                }
                Some(What::Rpr)
            }
            "t" if in_run => {
                if let Some((_, _, run)) = self.run.as_mut() {
                    run.has_text = true;
                }
                Some(What::Text)
            }
            "tab" if in_run => {
                self.push_str("\t");
                None
            }
            "br" | "cr" if in_run => {
                self.push_str("\n");
                None
            }
            "p" => {
                let opaque = self.opaque;
                for o in self.open.iter_mut().filter(|o| o.takes(opaque)) {
                    if std::mem::replace(&mut o.seen_para, true) {
                        o.raw.control.text.push('\n');
                    }
                }
                None
            }
            "sectPr"
                if self.body_para.is_some_and(|d| d + 2 == depth)
                    && self.names.last().is_some_and(|n| n == "pPr") =>
            {
                self.section_break = true;
                None
            }
            _ => None,
        };
        self.marks.extend(what.map(|w| (depth, w)));
        self.names.push(local.to_string());
        if empty {
            self.end(span.end);
        }
    }

    fn open_sdt(&mut self, span: Range<usize>) {
        let Some(parent) = self.frames.last_mut() else {
            return;
        };
        parent.sdts += 1;
        let target = format!("{}/sdt[{}]", parent.path, parent.sdts);
        let holders = ["p", self.root.container(), "tc", "tr", "tbl", "txbxContent"];
        let holder = self.names.iter().rev().map(String::as_str);
        let level = match holder.clone().find(|n| holders.contains(n)) {
            Some("p") => Level::Inline,
            Some("tr" | "tbl") => Level::Other,
            _ => Level::Block,
        };
        self.frame(target.clone());
        self.open.push(Open {
            raw: RawSdt {
                control: SdtControl {
                    target,
                    id: None,
                    tag: None,
                    alias: None,
                    kind: SdtKind::RichText,
                    text: String::new(),
                    lock: SdtLock::Unlocked,
                    showing_placeholder: false,
                    data_bound: false,
                    section_index: self.section,
                },
                range: span,
                pr: None,
                content: None,
                runs: Vec::new(),
                level,
                combo: false,
            },
            depth: self.tracker.depth,
            opaque: self.opaque,
            in_content: false,
            seen_para: false,
        });
    }

    fn end(&mut self, end: usize) {
        let depth = self.tracker.depth;
        if let Some((_, what)) = self.marks.pop_if(|m| m.0 == depth) {
            let top = self.open.last_mut();
            match what {
                What::Sdt => {
                    if let Some(mut o) = self.open.pop() {
                        o.raw.range.end = end;
                        self.done.push(o.raw);
                    }
                }
                What::Pr => {
                    if let Some(r) = top.and_then(|o| o.raw.pr.as_mut()) {
                        r.end = end;
                    }
                }
                What::Content => {
                    if let Some(o) = top {
                        o.in_content = false;
                        if let Some(r) = o.raw.content.as_mut() {
                            r.end = end;
                        }
                    }
                }
                What::Run => {
                    if let Some((_, opaque, mut run)) = self.run.take() {
                        run.range.end = end;
                        for o in self.open.iter_mut().filter(|o| o.takes(opaque)) {
                            o.raw.runs.push(run.clone());
                        }
                    }
                }
                What::Rpr => {
                    if let Some(r) = self.run.as_mut().and_then(|r| r.2.rpr.as_mut()) {
                        r.end = end;
                    }
                }
                What::Text => {}
                What::Opaque => self.opaque -= 1,
            }
        }
        self.frames.pop_if(|f| f.depth == depth);
        // a section ends with the paragraph that carries its <w:sectPr>
        if self.body_para.take_if(|d| *d == depth).is_some()
            && std::mem::take(&mut self.section_break)
        {
            self.section += 1;
        }
        self.names.pop();
        self.tracker.close();
    }
}

/// Every content control of the main part xml, in document order.
fn scan(xml: &str, part: &str, root: EditRoot) -> Result<Vec<RawSdt>, DocxError> {
    let mut reader = xml_reader(xml);
    let mut walk = Walk {
        root,
        tracker: root.tracker(),
        ..Walk::default()
    };
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        let in_text = matches!(walk.marks.last(), Some((_, What::Text)));
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                walk.start(ns, e.local_name().as_ref(), start..end, empty);
            }
            Event::End(_) => walk.end(end),
            Event::Text(t) if in_text => walk.push_str(&t.xml10_content()),
            Event::CData(t) if in_text => walk.push_str(&t.xml10_content()),
            Event::GeneralRef(r) if in_text => {
                walk.push_str(decode_ref(r, part)?.encode_utf8(&mut [0; 4]));
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let mut found = walk.done;
    found.sort_by_key(|s| s.range.start);
    for raw in &mut found {
        describe(xml, part, raw)?;
    }
    Ok(found)
}

/// The content controls of the main part, as [crate::DocxDocument::sdts] reports them.
pub(crate) fn controls(xml: &str, part: &str) -> Result<Vec<SdtControl>, DocxError> {
    Ok(scan(xml, part, EditRoot::Body)?
        .into_iter()
        .map(|s| s.control)
        .collect())
}

fn unescaped(raw: &str) -> String {
    match quick_xml::escape::unescape(raw) {
        Ok(text) => text.into_owned(),
        Err(_) => raw.to_string(),
    }
}

/// The direct children of the element at range, with ranges in xml.
fn kids_at(xml: &str, part: &str, range: Range<usize>) -> Result<Vec<Kid>, DocxError> {
    let mut kids = children(&xml[range.clone()], part)?;
    for kid in &mut kids {
        kid.range = kid.range.start + range.start..kid.range.end + range.start;
    }
    Ok(kids)
}

/// The character a `<w14:checkedState w14:val>` hex code point stands for.
fn state_char(kids: &[Kid], name: &str, default: char) -> String {
    let code = kids.iter().find(|k| k.name == name);
    let code = code.and_then(|k| u32::from_str_radix(k.attr("val")?, 16).ok());
    code.and_then(char::from_u32).unwrap_or(default).to_string()
}

/// Fills in what `<w:sdtPr>` says about the control.
fn describe(xml: &str, part: &str, raw: &mut RawSdt) -> Result<(), DocxError> {
    let Some(pr) = raw.pr.clone() else {
        return Ok(());
    };
    for k in kids_at(xml, part, pr)? {
        let val = || k.attr("val").map(unescaped);
        let c = &mut raw.control;
        match k.name.as_str() {
            "id" => c.id = val(),
            "tag" => c.tag = val(),
            "alias" => c.alias = val(),
            "lock" => {
                c.lock = match k.attr("val") {
                    Some("sdtLocked") => SdtLock::SdtLocked,
                    Some("contentLocked") => SdtLock::ContentLocked,
                    Some("sdtContentLocked") => SdtLock::SdtContentLocked,
                    _ => SdtLock::Unlocked,
                }
            }
            "showingPlcHdr" => c.showing_placeholder = on(k.attr("val")),
            "dataBinding" => c.data_bound = true,
            "checkbox" => {
                let inner = kids_at(xml, part, k.range.clone())?;
                let checked = inner.iter().find(|i| i.name == "checked");
                c.kind = SdtKind::Checkbox {
                    checked: checked
                        .is_some_and(|i| matches!(i.attr("val"), Some("1" | "true" | "on"))),
                    checked_char: state_char(&inner, "checkedState", '\u{2611}'),
                    unchecked_char: state_char(&inner, "uncheckedState", '\u{2610}'),
                };
            }
            "dropDownList" | "comboBox" => {
                raw.combo = k.name == "comboBox";
                let items = kids_at(xml, part, k.range.clone())?;
                let items = items.iter().filter(|i| i.name == "listItem");
                let options: Vec<SdtOption> = items
                    .map(|i| {
                        let value = i.attr("value").map(unescaped).unwrap_or_default();
                        SdtOption {
                            display_text: i.attr("displayText").map_or(value.clone(), unescaped),
                            value,
                        }
                    })
                    .collect();
                let last = k.attr("lastValue").map(unescaped);
                let shown = options.iter().find(|o| o.display_text == c.text);
                c.kind = SdtKind::Dropdown {
                    selected_value: last
                        .filter(|v| !v.is_empty())
                        .or(shown.map(|o| o.value.clone())),
                    options,
                };
            }
            "date" => {
                let inner = kids_at(xml, part, k.range.clone())?;
                let format = inner.iter().find(|i| i.name == "dateFormat");
                c.kind = SdtKind::Date {
                    full_date: k.attr("fullDate").map(unescaped),
                    format: format.and_then(|f| f.attr("val")).map(unescaped),
                };
            }
            "text" => c.kind = SdtKind::PlainText,
            "picture"
            | "docPartObj"
            | "docPartList"
            | "group"
            | "citation"
            | "bibliography"
            | "equation"
            | "repeatingSection"
            | "repeatingSectionItem" => {
                c.kind = SdtKind::Other(k.name.clone());
            }
            _ => {}
        }
    }
    Ok(())
}

/// Checks a paragraph-level edit of the block at span (path) against the block controls around
/// it: refused when one is data-bound, locked against content changes or showing its placeholder.
/// Otherwise tells whether the block is the only one the innermost control holds.
pub(crate) fn guard_block_edit(
    xml: &str,
    part: &str,
    root: EditRoot,
    path: &str,
    span: &Range<usize>,
) -> Result<bool, DocxError> {
    let sdts = scan(xml, part, root)?;
    let Some(content) = editable_around(&sdts, path, span)? else {
        return Ok(false);
    };
    let kids = kids_at(xml, part, content)?;
    Ok(matches!(kids.as_slice(), [only] if only.range == *span))
}

/// [`guard_block_edit`] for many blocks at once.
pub(crate) fn guard_block_edits<'b>(
    xml: &str,
    part: &str,
    root: EditRoot,
    mut blocks: impl Iterator<Item = &'b Block>,
) -> Result<(), DocxError> {
    let sdts = scan(xml, part, root)?;
    blocks.try_for_each(|b| editable_around(&sdts, &b.path, &b.span).map(|_| ()))
}

/// The content of the innermost block control around `span`, once none around it refuses edits.
fn editable_around(
    sdts: &[RawSdt],
    path: &str,
    span: &Range<usize>,
) -> Result<Option<Range<usize>>, DocxError> {
    let around = sdts.iter().filter(|s| {
        let content = s.content.as_ref();
        s.level == Level::Block
            && content.is_some_and(|c| c.start <= span.start && span.end <= c.end)
    });
    let mut innermost = None;
    for s in around {
        let c = &s.control;
        let why = if c.data_bound {
            "is bound to custom XML data"
        } else if matches!(c.lock, SdtLock::ContentLocked | SdtLock::SdtContentLocked) {
            "is locked against content changes (w:lock)"
        } else if c.showing_placeholder {
            "is showing its placeholder"
        } else {
            innermost = s.content.clone();
            continue;
        };
        return invalid(format!(
            "{path} is inside content control {}, which {why}; change the control with sdt set \
             instead of editing its paragraphs",
            c.target
        ));
    }
    Ok(innermost)
}

fn content_locked(lock: SdtLock) -> bool {
    matches!(lock, SdtLock::ContentLocked | SdtLock::SdtContentLocked)
}

/// Byte range in `xml` (a whole story part, with or without a BOM) of every `<w:sdtContent>`
/// locked against content changes, block and inline controls alike, sorted by start.
pub(crate) fn locked_content_ranges(
    xml: &str,
    part: &str,
    root: EditRoot,
) -> Result<Vec<Range<usize>>, DocxError> {
    // contentLocked and sdtContentLocked
    if !xml.contains("ontentLocked") {
        return Ok(Vec::new());
    }
    let bom = strip_utf8_bom(xml.as_bytes()).1;
    let sdts = scan(&xml[bom..], part, root)?.into_iter();
    let locked = sdts.filter(|s| content_locked(s.control.lock));
    Ok(locked
        .filter_map(|s| s.content)
        .map(|r| r.start + bom..r.end + bom)
        .collect())
}

/// Whether changing `span` changes what a locked control holds; an empty span is an insertion
/// point, which may touch the edge of the content.
pub(crate) fn range_hits_locked_sdt(locked: &[Range<usize>], span: Range<usize>) -> bool {
    locked
        .iter()
        .any(|r| r.start < span.end && span.start < r.end)
}

/// [`range_hits_locked_sdt`] for an insertion at `offset`.
pub(crate) fn point_in_locked_sdt(locked: &[Range<usize>], offset: usize) -> bool {
    range_hits_locked_sdt(locked, offset..offset)
}

/// A `<w:id>` no control of xml has.
pub(crate) fn next_id(xml: &str, part: &str) -> Result<i64, DocxError> {
    let sdts = scan(xml, part, EditRoot::Body)?;
    let ids = sdts
        .iter()
        .filter_map(|s| s.control.id.as_ref()?.parse().ok());
    Ok(ids.max().unwrap_or(0) + 1)
}

pub(crate) fn lock_xml(lock: SdtLock) -> String {
    let val = match lock {
        SdtLock::Unlocked => return String::new(),
        SdtLock::ContentLocked => "contentLocked",
        SdtLock::SdtLocked => "sdtLocked",
        SdtLock::SdtContentLocked => "sdtContentLocked",
    };
    format!(r#"<w:lock w:val="{val}"/>"#)
}

pub(crate) fn checkbox_xml(ns: &str, checked: bool, mark: char, font: &str) -> String {
    let state = u8::from(checked);
    let code = mark as u32;
    format!(
        r#"<w14:checkbox{ns}><w14:checked w14:val="{state}"/><w14:checkedState w14:val="{code:04X}" w14:font="{font}"/><w14:uncheckedState w14:val="2610" w14:font="{font}"/></w14:checkbox>"#
    )
}

/// The source of a new control to go among the runs of a paragraph. With prompt it shows
/// placeholder as its prompt text; a checkbox shows its unchecked box either way.
pub(crate) fn control_xml(
    id: i64,
    kind: &SdtInsertKind,
    alias: Option<&str>,
    tag: Option<&str>,
    placeholder: Option<&str>,
    lock: SdtLock,
    prompt: bool,
) -> String {
    let mut pr = String::new();
    for (name, val) in [("alias", alias), ("tag", tag)] {
        if let Some(val) = val {
            pr.push_str(&format!(r#"<w:{name} w:val="{}"/>"#, esc_attr(val)));
        }
    }
    pr.push_str(&format!(r#"<w:id w:val="{id}"/>{}"#, lock_xml(lock)));
    let checkbox = *kind == SdtInsertKind::Checkbox;
    if prompt && placeholder.is_some() && !checkbox {
        pr.push_str("<w:showingPlcHdr/>");
    }
    let mut run = run_xml("", placeholder.unwrap_or(""));
    match kind {
        SdtInsertKind::Checkbox => {
            // the namespace is declared here, as InsertImage does for wp and a
            let ns = format!(r#" xmlns:w14="{}""#, crate::reader::W14_NS);
            pr.push_str(&checkbox_xml(&ns, false, '☑', "Segoe UI Symbol"));
            let font = r#"<w:rPr><w:rFonts w:ascii="Segoe UI Symbol" w:hAnsi="Segoe UI Symbol" w:eastAsia="Segoe UI Symbol"/></w:rPr>"#;
            run = format!("<w:r>{font}<w:t>\u{2610}</w:t></w:r>");
        }
        SdtInsertKind::Dropdown { options, combo_box } => {
            let list = if *combo_box {
                "comboBox"
            } else {
                "dropDownList"
            };
            pr.push_str(&format!("<w:{list}>"));
            for o in options {
                let (text, value) = (esc_attr(&o.display_text), esc_attr(&o.value));
                pr.push_str(&format!(
                    r#"<w:listItem w:displayText="{text}" w:value="{value}"/>"#
                ));
            }
            pr.push_str(&format!("</w:{list}>"));
        }
        SdtInsertKind::Date { format } => {
            let picture = esc_attr(format.as_deref().unwrap_or("yyyy-MM-dd"));
            pr.push_str(&format!(
                r#"<w:date><w:dateFormat w:val="{picture}"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>"#
            ));
        }
        SdtInsertKind::PlainText => pr.push_str("<w:text/>"),
        SdtInsertKind::RichText => pr.push_str("<w:richText/>"),
    }
    format!("<w:sdt><w:sdtPr>{pr}</w:sdtPr><w:sdtContent>{run}</w:sdtContent></w:sdt>")
}

/// The control selector names: a control path, id:`<w:id>` or tag:`<w:tag>`.
fn find<'s>(sdts: &'s [RawSdt], selector: &str) -> Result<&'s RawSdt, DocxError> {
    let sel = selector.trim();
    let hit = |s: &&RawSdt| {
        let c = &s.control;
        match (sel.strip_prefix("id:"), sel.strip_prefix("tag:")) {
            (Some(id), _) => c.id.as_deref() == Some(id),
            (_, Some(tag)) => c.tag.as_deref() == Some(tag),
            _ => c.target == sel,
        }
    };
    let hits: Vec<&RawSdt> = sdts.iter().filter(hit).collect();
    match hits.as_slice() {
        [one] => Ok(one),
        [] => Err(DocxError::TargetNotFound(format!("content control {sel}"))),
        many => {
            let paths: Vec<&str> = many.iter().map(|s| s.control.target.as_str()).collect();
            invalid(format!(
                "{sel} matches {} content controls ({}); address one by its path",
                many.len(),
                paths.join(", ")
            ))
        }
    }
}

/// Length of the start tag that source begins with.
fn tag_end(source: &str) -> usize {
    let mut quote = None;
    for (i, b) in source.bytes().enumerate() {
        match (quote, b) {
            (None, b'"' | b'\'') => quote = Some(b),
            (Some(q), _) if q == b => quote = None,
            (None, b'>') => return i + 1,
            _ => {}
        }
    }
    source.len()
}

/// Sets attribute w:{local} on the start tag of kid.
fn attr_edit(xml: &str, kid: &Kid, local: &str, value: &str) -> (Range<usize>, String) {
    let tag = kid.range.start..kid.range.start + tag_end(&xml[kid.range.clone()]);
    let name = match kid.attr(local) {
        Some(_) => local.to_string(),
        None => format!("w:{local}"),
    };
    let patched = replace_xml_attr(&xml[tag.clone()], &name, &esc_attr(value));
    (tag, patched)
}

/// Writes the checked state into the `<w14:checkbox>` element kid.
fn checkbox_edit(
    xml: &str,
    part: &str,
    kid: &Kid,
    checked: bool,
) -> Result<(Range<usize>, String), DocxError> {
    let raw = &xml[kid.range.clone()];
    let open = tag_end(raw);
    // the new element takes the prefix the control's own markup uses for the Word 2010 namespace
    let name_end = raw.find([' ', '>', '/']).unwrap_or(raw.len());
    let prefix = raw[1..name_end].split_once(':').map_or("", |p| p.0);
    let q = |name: &str| match prefix {
        "" => name.to_string(),
        p => format!("{p}:{name}"),
    };
    let state = format!(
        r#"<{} {}="{}"/>"#,
        q("checked"),
        q("val"),
        u8::from(checked)
    );
    if open == raw.len() && raw.ends_with("/>") {
        let whole = format!("{}>{state}</{}>", &raw[..open - 2], q("checkbox"));
        return Ok((kid.range.clone(), whole));
    }
    let inner = kids_at(xml, part, kid.range.clone())?;
    Ok(match inner.iter().find(|i| i.name == "checked") {
        Some(old) => (old.range.clone(), state),
        None => {
            let at = kid.range.start + open;
            (at..at, state)
        }
    })
}

/// rpr without the placeholder character style Word puts on prompt text.
fn drop_placeholder_style(rpr: &str, part: &str) -> Result<String, DocxError> {
    let kids = children(rpr, part)?;
    let prompt = |k: &Kid| k.name == "rStyle" && k.attr("val") == Some("PlaceholderText");
    let cuts = kids.into_iter().filter(prompt);
    Ok(splice(
        rpr,
        cuts.map(|k| (k.range, String::new())).collect(),
    ))
}

/// Makes text the visible content of s: its first text run shows it with the `<w:rPr>` it
/// has, the other text runs go, and every other element of the content stays.
fn content_edits(
    xml: &str,
    part: &str,
    s: &RawSdt,
    text: &str,
    real: bool,
) -> Result<Vec<(Range<usize>, String)>, DocxError> {
    let mut text_runs = s.runs.iter().filter(|r| r.has_text);
    if let Some(first) = text_runs.next() {
        let mut rpr = first.rpr.clone().map_or("", |r| &xml[r]).to_string();
        if real && s.control.showing_placeholder {
            rpr = drop_placeholder_style(&rpr, part)?;
        }
        let open = &xml[first.range.start..first.open_end];
        let open = match open.strip_suffix("/>") {
            Some(bare) => format!("{bare}>"),
            None => open.to_string(),
        };
        let run = format!("{open}{}", &run_xml(&rpr, text)["<w:r>".len()..]);
        let mut edits = vec![(first.range.clone(), run)];
        edits.extend(text_runs.map(|r| (r.range.clone(), String::new())));
        return Ok(edits);
    }
    let run = run_xml("", text);
    let no_place = || {
        invalid(format!(
            "{}: the content control has no text run to put a value in",
            s.control.target
        ))
    };
    let fresh = match s.level {
        Level::Inline => run.clone(),
        Level::Block => format!("<w:p>{run}</w:p>"),
        Level::Other => return no_place(),
    };
    let Some(content) = s.content.clone() else {
        let at = s.range.start + xml[s.range.clone()].rfind("</").unwrap_or(0);
        let whole = format!("<w:sdtContent>{fresh}</w:sdtContent>");
        return Ok(vec![(at..at, whole)]);
    };
    let raw = &xml[content.clone()];
    if tag_end(raw) == raw.len() {
        let whole = format!("<w:sdtContent>{fresh}</w:sdtContent>");
        return Ok(vec![(content, whole)]);
    }
    let kids = kids_at(xml, part, content.clone())?;
    Ok(vec![match kids.first() {
        None => {
            let at = content.start + raw.rfind("</").unwrap_or(raw.len());
            (at..at, fresh)
        }
        Some(p) if p.name == "p" => {
            let para = &xml[p.range.clone()];
            match para.rfind("</") {
                Some(close) if !para.ends_with("/>") => {
                    let at = p.range.start + close;
                    (at..at, run)
                }
                _ => (p.range.clone(), format!("<w:p>{run}</w:p>")),
            }
        }
        Some(_) => return no_place(),
    }])
}

/// Sets the value of the control selector names, on the main part as xml has it. A control
/// bound to custom XML also gets the value written into the bound element of its store, staged
/// on `batch` with the main part.
pub(crate) fn apply_set_sdt_value(
    batch: &mut Batch<'_>,
    xml: &str,
    selector: &str,
    value: &SdtValue,
) -> Result<String, DocxError> {
    let part = batch.main;
    let sdts = scan(xml, part, EditRoot::Body)?;
    let s = find(&sdts, selector)?;
    let c = &s.control;
    let bound = match c.data_bound {
        true => Some(bound_node(batch, xml, s)?),
        false => None,
    };
    if matches!(c.lock, SdtLock::ContentLocked | SdtLock::SdtContentLocked) {
        return invalid(format!(
            "{}: the content control is locked against content changes (w:lock)",
            c.target
        ));
    }
    let pr_kids = match s.pr.clone() {
        Some(pr) => kids_at(xml, part, pr)?,
        None => Vec::new(),
    };
    let kid = |names: &[&str]| {
        let found = pr_kids.iter().find(|k| names.contains(&k.name.as_str()));
        found.ok_or_else(|| xml_err(part, format!("{}: no <w:{}>", c.target, names[0])))
    };
    let mut edits = Vec::new();
    // what the custom XML store holds for the value
    let mut stored_value = None;
    let text = match (&c.kind, value) {
        (
            SdtKind::Checkbox {
                checked_char,
                unchecked_char,
                ..
            },
            SdtValue::Checkbox(checked),
        ) => {
            edits.push(checkbox_edit(xml, part, kid(&["checkbox"])?, *checked)?);
            stored_value = Some(checked.to_string());
            match checked {
                true => checked_char.clone(),
                false => unchecked_char.clone(),
            }
        }
        (SdtKind::Dropdown { options, .. }, SdtValue::Dropdown(wanted)) => {
            let hit = options
                .iter()
                .find(|o| o.value == *wanted || o.display_text == *wanted);
            let (shown, stored) = match hit {
                Some(o) => (o.display_text.clone(), o.value.clone()),
                None if s.combo => (wanted.clone(), wanted.clone()),
                None => {
                    let list: Vec<&str> = options.iter().map(|o| o.value.as_str()).collect();
                    return invalid(format!(
                        "{}: {wanted:?} is not an item of the drop-down list ({})",
                        c.target,
                        list.join(", ")
                    ));
                }
            };
            check_chars(&stored)?;
            let list = kid(&["dropDownList", "comboBox"])?;
            edits.push(attr_edit(xml, list, "lastValue", &stored));
            stored_value = Some(stored);
            shown
        }
        (
            SdtKind::Date { format, .. },
            SdtValue::Date {
                full_date,
                display_text,
            },
        ) => {
            let full = match full_date.trim() {
                day if day.len() == 10 => format!("{day}T00:00:00Z"),
                stamp => stamp.to_string(),
            };
            let formatted = evaluate_date(format.as_deref(), &full)?;
            edits.push(attr_edit(xml, kid(&["date"])?, "fullDate", &full));
            stored_value = Some(full);
            display_text.clone().unwrap_or(formatted)
        }
        (SdtKind::PlainText | SdtKind::RichText, SdtValue::Text(text)) => text.clone(),
        (kind, value) => {
            return invalid(format!(
                "{}: a {kind:?} content control cannot take {value:?}",
                c.target
            ));
        }
    };
    check_chars(&text)?;
    let real = !text.is_empty();
    if let Some(prompt) = pr_kids.iter().find(|k| k.name == "showingPlcHdr" && real) {
        edits.push((prompt.range.clone(), String::new()));
    }
    edits.extend(content_edits(xml, part, s, &text, real)?);
    if let Some(node) = bound {
        node.write(batch, stored_value.as_deref().unwrap_or(&text))?;
    }
    Ok(splice(xml, edits))
}

/// Deletes the control selector names, on the main part as xml has it: what its
/// `<w:sdtContent>` holds stays in its place with `keep_content`, otherwise it goes too.
pub(crate) fn apply_delete_sdt(
    batch: &mut Batch<'_>,
    xml: &str,
    selector: &str,
    keep_content: bool,
) -> Result<String, DocxError> {
    let sdts = scan(xml, batch.main, EditRoot::Body)?;
    let s = find(&sdts, selector)?;
    let target = &s.control.target;
    let deletable = |lock| !matches!(lock, SdtLock::SdtLocked | SdtLock::SdtContentLocked);
    if !deletable(s.control.lock) {
        return invalid(format!(
            "{target}: the content control is locked against deletion (w:lock)"
        ));
    }
    if content_locked(s.control.lock) && !keep_content {
        return invalid(format!(
            "{target}: the content control is locked against content changes (w:lock); delete it with keep_content to keep what it holds"
        ));
    }
    let holds = |outer: &Range<usize>, inner: &Range<usize>| {
        outer.start <= inner.start && inner.end <= outer.end
    };
    for o in sdts.iter().filter(|o| o.range != s.range) {
        let other = &o.control.target;
        if holds(&o.range, &s.range) && content_locked(o.control.lock) {
            return invalid(format!(
                "{target} is inside content control {other}, which is locked against content changes (w:lock)"
            ));
        }
        if !keep_content && holds(&s.range, &o.range) && !deletable(o.control.lock) {
            return invalid(format!(
                "{target} holds content control {other}, which is locked against deletion (w:lock); delete it with keep_content to keep what it holds"
            ));
        }
    }
    let whole = &xml[s.range.clone()];
    if !keep_content && s.level == Level::Other {
        return invalid(format!(
            "{target}: a content control around table rows or cells is only deleted with keep_content; delete the rows or cells themselves"
        ));
    }
    if !keep_content && whole.contains("<w:sectPr") {
        return invalid(format!(
            "{target} holds a section break; delete it with keep_content to keep the section"
        ));
    }
    let kept = match (keep_content, s.content.clone()) {
        (true, Some(c)) => {
            let raw = &xml[c];
            let open = tag_end(raw);
            match open == raw.len() {
                true => "",
                false => &raw[open..raw.rfind("</").unwrap_or(raw.len())],
            }
        }
        _ => "",
    };
    // a table cell (and the body, and a block control) has to end with a paragraph
    let ends = ["</w:tc>", "</w:sdtContent>", "</w:body>", "<w:sectPr"];
    let last = ends
        .iter()
        .any(|e| xml[s.range.end..].trim_start().starts_with(e));
    let before = xml[..s.range.start].trim_end();
    let after_para = before.ends_with("</w:p>") || before.ends_with("<w:p/>");
    let filler = s.level == Level::Block && kept.trim().is_empty() && last && !after_para;
    if !keep_content {
        crate::orphan_gc::record_span(batch, xml, &s.range)?;
    }
    let new = if filler { "<w:p/>" } else { kept };
    Ok(splice(xml, vec![(s.range.clone(), new.to_string())]))
}

// ---- custom XML data binding ----

const NO_STORE: &str =
    "custom XML data-bound content control cannot be edited without updating its customXml store";

/// The element of a custom XML part a control's `<w:dataBinding>` names, as the batch has it.
struct BoundNode {
    part: String,
    bom: usize,
    xml: String,
    /// what holds the element's text; the whole element when it is written empty (`<a/>`)
    span: Range<usize>,
    empty: bool,
}

impl BoundNode {
    fn write(self, batch: &mut Batch<'_>, value: &str) -> Result<(), DocxError> {
        check_chars(value)?;
        let text = xml_escape_text(value);
        let new = match self.empty {
            true => {
                let tag = &self.xml[self.span.clone()];
                let open = tag.trim_end_matches("/>").trim_end();
                let name = open[1..]
                    .split([' ', '\t', '\r', '\n'])
                    .next()
                    .unwrap_or_default();
                format!("{open}>{text}</{name}>")
            }
            false => text.into_owned(),
        };
        let mut bytes = "\u{feff}".as_bytes()[..self.bom].to_vec();
        bytes.extend(splice(&self.xml, vec![(self.span, new)]).into_bytes());
        batch.stage_part(self.part, bytes);
        Ok(())
    }
}

/// Finds the element the `<w:dataBinding>` of `s` names: the store is the custom XML part
/// related from the main part whose `customXmlProps` part carries the binding's
/// `w:storeItemID`, and the XPath has to be a plain path of elements, each step at most `[1]`,
/// that names exactly one element holding only text.
fn bound_node(batch: &Batch<'_>, xml: &str, s: &RawSdt) -> Result<BoundNode, DocxError> {
    let (main, target) = (batch.main, s.control.target.as_str());
    let pr = s.pr.clone().map(|pr| kids_at(xml, main, pr)).transpose()?;
    let binding = pr.iter().flatten().find(|k| k.name == "dataBinding");
    let get = |local: &str| binding.and_then(|b| b.attr(local)).map(unescaped);
    let Some(store) = get("storeItemID") else {
        return Err(DocxError::Unsupported(NO_STORE.to_string()));
    };
    let xpath = get("xpath").unwrap_or_default();
    let steps = xpath_steps(&xpath, &get("prefixMappings").unwrap_or_default())
        .ok_or_else(|| {
            DocxError::InvalidEdit(format!(
                "{target}: the data binding XPath {xpath:?} is not a path of elements with at most a [1] index each; nothing written"
            ))
        })?;
    let item_id = |s: &str| s.trim().trim_matches(['{', '}']).to_ascii_lowercase();
    let mut stores = Vec::new();
    for rel in batch.main_rels()? {
        if !rel.rel_type.ends_with("/customXml") {
            continue;
        }
        let item = resolve_rel_target(main, &rel.target)?;
        let item_rels = rels_path_for(&item);
        let Some(rels) = batch.read_part_pending(&item_rels)? else {
            continue;
        };
        for p in parse_relationships(&item_rels, &rels)? {
            if p.is_external() || !p.rel_type.ends_with("/customXmlProps") {
                continue;
            }
            let props = resolve_rel_target(&item, &p.target)?;
            let Some(bytes) = batch.read_part_pending(&props)? else {
                continue;
            };
            let id = root_attr(&utf8(&props, &bytes)?.1, &props, "itemID")?;
            if id.is_some_and(|id| item_id(&id) == item_id(&store)) && !stores.contains(&item) {
                stores.push(item.clone());
            }
        }
    }
    let part = match stores.as_slice() {
        [one] => one.clone(),
        [] => return Err(DocxError::Unsupported(NO_STORE.to_string())),
        many => {
            return invalid(format!(
                "{target}: custom XML store {store} is carried by {} parts ({}); nothing written",
                many.len(),
                many.join(", ")
            ))
        }
    };
    let bytes = batch.read_part_pending(&part)?.unwrap_or_default();
    let (bom, item_xml) = utf8(&part, &bytes)?;
    let (span, empty) = find_node(&item_xml, &part, &steps)?.ok_or_else(|| {
        DocxError::InvalidEdit(format!(
            "{target}: the data binding XPath {xpath:?} does not name exactly one element holding only text in {part}; nothing written"
        ))
    })?;
    Ok(BoundNode {
        part,
        bom,
        xml: item_xml,
        span,
        empty,
    })
}

/// A part's bytes as text after its UTF-8 BOM, with the BOM's length.
fn utf8(part: &str, bytes: &[u8]) -> Result<(usize, String), DocxError> {
    let (body, bom) = strip_utf8_bom(bytes);
    let text = String::from_utf8(body.to_vec()).map_err(|e| xml_err(part, e))?;
    Ok((bom, text))
}

/// The attribute with local name `local` of the root element of `xml`.
fn root_attr(xml: &str, part: &str, local: &str) -> Result<Option<String>, DocxError> {
    let mut reader = xml_reader(xml);
    loop {
        match next(&mut reader, part)?.1 {
            Event::Start(e) | Event::Empty(e) => return Ok(attr(&e, local)),
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// One step of a binding XPath: namespace (`None`: no namespace), local name, and whether it
/// picks the first of its siblings by that name (`[1]`).
type Step = (Option<String>, String, bool);

/// The steps of `xpath`, with the prefixes `mappings` (`xmlns:ns0='uri' ...`) declares;
/// `None` for anything but `/a[1]/b[1]...` (predicates, functions, axes, wildcards).
fn xpath_steps(xpath: &str, mappings: &str) -> Option<Vec<Step>> {
    let mut prefixes = Vec::new();
    for decl in mappings.split("xmlns:").skip(1) {
        let (prefix, rest) = decl.split_once('=')?;
        let rest = rest.trim_start();
        let quote = rest.chars().next().filter(|q| matches!(q, '\'' | '"'))?;
        let uri = rest[1..].split(quote).next()?;
        prefixes.push((prefix.trim(), uri));
    }
    let name_char = |c: char| c.is_alphanumeric() || matches!(c, '_' | '-' | '.' | ':');
    let mut steps = Vec::new();
    for step in xpath.trim().strip_prefix('/')?.split('/') {
        let (name, first) = match step.strip_suffix("[1]") {
            Some(name) => (name, true),
            None => (step, false),
        };
        if name.is_empty() || !name.chars().all(name_char) {
            return None;
        }
        let (ns, local) = match name.split_once(':') {
            Some((prefix, local)) => {
                let uri = prefixes.iter().find(|p| p.0 == prefix)?.1;
                (Some(uri.to_string()), local)
            }
            None => (None, name),
        };
        if local.is_empty() || local.contains(':') {
            return None;
        }
        steps.push((ns, local.to_string(), first));
    }
    Some(steps)
}

/// The span of the text the element `steps` names holds (the whole element when it is empty,
/// with `true`). `None` when no element, or more than one, matches, or the one that does
/// holds an element.
fn find_node(
    xml: &str,
    part: &str,
    steps: &[Step],
) -> Result<Option<(Range<usize>, bool)>, DocxError> {
    let mut reader = xml_reader(xml);
    // open elements; the first `on` of them are the path so far
    let (mut depth, mut on) = (0usize, 0usize);
    let mut seen = vec![0usize; steps.len()];
    let (mut inside, mut found) = (None, None);
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = reader.read_resolved_event().map_err(|e| xml_err(part, e))?;
        // `Some(None)` for no namespace, `None` for an undeclared prefix
        let ns = match ns {
            ResolveResult::Bound(Namespace(n)) => Some(Some(n.to_owned())),
            ResolveResult::Unbound => Some(None),
            ResolveResult::Unknown(_) => None,
        };
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                depth += 1;
                let empty = matches!(event, Event::Empty(_));
                if inside.is_some() {
                    // the element holds an element, not only text
                    return Ok(None);
                }
                if depth == on + 1 && depth <= steps.len() {
                    let (want_ns, local, first) = &steps[depth - 1];
                    if ns.as_ref() == Some(want_ns) && e.local_name().as_ref() == local {
                        seen[depth - 1] += 1;
                        match seen[depth - 1] {
                            1 if depth == steps.len() && empty => found = Some((start..end, true)),
                            1 if depth == steps.len() => inside = Some(end),
                            1 => {}
                            _ if *first => {}
                            _ => return Ok(None),
                        }
                        if seen[depth - 1] == 1 && !empty {
                            on = depth;
                        }
                    }
                }
                depth -= usize::from(empty);
            }
            Event::End(_) => {
                if depth == on && on > 0 {
                    if let Some(open) = inside.take() {
                        found = Some((open..start, false));
                    }
                    on -= 1;
                }
                depth -= 1;
            }
            Event::Eof => return Ok(found),
            _ => {}
        }
    }
}
