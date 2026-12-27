//! Word fields across every story (the main part and each header and footer part a section
//! refers to): simple (<w:fldSimple>) and complex (<w:fldChar> begin, separate, end) fields,
//! nested and spanning paragraphs, with pure-std evaluators for dates, bookmark references and
//! page-number formats. The scan here also carries the byte spans mail merge and the TOC updater
//! patch.

use crate::reader::{decode_ref, is_opaque, next, xml_reader, Mark, Ns, Tracker, WML_NS};
use crate::types::{DocxError, HeaderFooterKind, SectionSetup};
use crate::{comments, edit, BookmarkItem, DocxDocument, EditOptions};
use bitefoundry_opc::{xml_escape_text, OpcPackage, PackagePatch};
use quick_xml::events::attributes::Attribute;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver, ResolveResult};
use quick_xml::XmlVersion;
use std::borrow::Cow;
use std::ops::Range;

/// What a field instruction asks for.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum FieldKind {
    Page,
    NumPages,
    SectionPages,
    /// DATE with its \@ picture, when it has one.
    Date {
        format: Option<String>,
    },
    /// REF to a bookmark; hyperlink is the \h switch.
    Ref {
        bookmark: String,
        hyperlink: bool,
    },
    /// PAGEREF to a bookmark; hyperlink is the \h switch.
    PageRef {
        bookmark: String,
        hyperlink: bool,
    },
    /// TOC with everything after the keyword as written.
    Toc {
        switches: String,
    },
    /// MERGEFIELD with its (unquoted) name and everything after the name as written.
    MergeField {
        name: String,
        switches: String,
    },
    /// Any other field, by its upper-cased keyword.
    Other(String),
}

/// One field of a story.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct FieldItem {
    /// OPC part the field is in, e.g. word/document.xml or word/header1.xml.
    pub story: String,
    /// Path of the paragraph the field starts in, e.g. /body/p[2] or /hdr/p[1]. A paragraph
    /// with no path of its own (in a text box or a block content control) gives the enclosing
    /// paragraph's path, or the story root.
    pub start_path: String,
    /// Path of the paragraph the field ends in; differs from start_path for a field that spans
    /// paragraphs, such as a TOC.
    pub end_path: String,
    pub kind: FieldKind,
    pub raw_instr: String,
    /// The visible result stored in the document, paragraphs separated by a line feed.
    pub cached_result: String,
    /// Whether the field is a <w:fldSimple>.
    pub is_simple: bool,
    /// Whether the field is locked against updates (w:fldLock).
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "std::ops::Not::not")
    )]
    pub locked: bool,
    /// Whether the stored result is marked out of date (w:dirty).
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "std::ops::Not::not")
    )]
    pub dirty: bool,
    /// Whether the field is nested in a TOC field.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "std::ops::Not::not")
    )]
    pub in_toc: bool,
}

// ---- instructions ----

pub(crate) struct Tok {
    pub(crate) text: String,
    pub(crate) quoted: bool,
    /// byte offset just past the token in the instruction
    pub(crate) end: usize,
}

/// Splits an instruction at whitespace; a "quoted argument" is one token without its quotes.
pub(crate) fn tokenize(instr: &str) -> Vec<Tok> {
    let mut toks = Vec::new();
    let mut chars = instr.char_indices().peekable();
    while let Some(&(_, c)) = chars.peek() {
        if c.is_whitespace() {
            chars.next();
            continue;
        }
        let (quoted, mut text, mut end) = (c == '"', String::new(), instr.len());
        if quoted {
            chars.next();
            while let Some((at, ch)) = chars.next() {
                match ch {
                    '"' => {
                        end = at + 1;
                        break;
                    }
                    '\\' if matches!(chars.peek(), Some((_, '"' | '\\'))) => {
                        text.extend(chars.next().map(|x| x.1));
                    }
                    _ => text.push(ch),
                }
            }
        } else {
            while let Some(&(at, ch)) = chars.peek() {
                if ch.is_whitespace() || ch == '"' {
                    end = at;
                    break;
                }
                text.push(ch);
                chars.next();
            }
        }
        toks.push(Tok { text, quoted, end });
    }
    toks
}

fn is_switch(tok: &Tok, switch: &str) -> bool {
    !tok.quoted && tok.text.eq_ignore_ascii_case(switch)
}

pub(crate) fn has_switch(toks: &[Tok], switch: &str) -> bool {
    toks.iter().any(|t| is_switch(t, switch))
}

/// The token that follows switch.
pub(crate) fn switch_arg<'t>(toks: &'t [Tok], switch: &str) -> Option<&'t str> {
    let at = toks.iter().position(|t| is_switch(t, switch))?;
    toks.get(at + 1).map(|t| t.text.as_str())
}

pub(crate) fn parse_kind(instr: &str) -> FieldKind {
    let toks = tokenize(instr);
    let Some(first) = toks.first() else {
        return FieldKind::Other(String::new());
    };
    let plain = |t: &&Tok| t.quoted || !t.text.starts_with('\\');
    let bookmark = || {
        let arg = toks[1..].iter().find(plain);
        arg.map(|t| t.text.clone()).unwrap_or_default()
    };
    let hyperlink = has_switch(&toks, "\\h");
    match first.text.to_ascii_uppercase().as_str() {
        "PAGE" => FieldKind::Page,
        "NUMPAGES" => FieldKind::NumPages,
        "SECTIONPAGES" => FieldKind::SectionPages,
        "DATE" => FieldKind::Date {
            format: switch_arg(&toks, "\\@").map(str::to_string),
        },
        "REF" => FieldKind::Ref {
            bookmark: bookmark(),
            hyperlink,
        },
        "PAGEREF" => FieldKind::PageRef {
            bookmark: bookmark(),
            hyperlink,
        },
        "TOC" => FieldKind::Toc {
            switches: instr[first.end..].trim().to_string(),
        },
        "MERGEFIELD" => {
            let name = toks.get(1).filter(plain);
            FieldKind::MergeField {
                name: name.map(|t| t.text.clone()).unwrap_or_default(),
                switches: instr[name.map_or(first.end, |t| t.end)..]
                    .trim()
                    .to_string(),
            }
        }
        other => FieldKind::Other(other.to_string()),
    }
}

// ---- story scan ----

pub(crate) struct RunSpan {
    pub(crate) span: Range<usize>,
    pub(crate) rpr: Option<Range<usize>>,
    /// id of the element the run is a child of
    pub(crate) parent: usize,
    /// innermost paragraph the run is in
    pub(crate) para: Option<usize>,
}

/// One character of a <w:t> that is plain text or a character reference.
pub(crate) struct TChar {
    /// byte offset in the paragraph text
    pub(crate) at: usize,
    pub(crate) raw: Range<usize>,
    /// index into the paragraph's nodes
    pub(crate) node: usize,
}

pub(crate) struct ParaScan {
    pub(crate) id: usize,
    pub(crate) parent: usize,
    pub(crate) span: Range<usize>,
    pub(crate) open_end: usize,
    pub(crate) ppr: Option<Range<usize>>,
    /// written as <w:p/>
    pub(crate) empty: bool,
    pub(crate) path: String,
    /// whether path is the paragraph's own
    pub(crate) tracked: bool,
    pub(crate) in_sdt: bool,
    /// whether it is in content the story does not show
    hidden: bool,
    pub(crate) text: String,
    pub(crate) chars: Vec<TChar>,
    /// open tag of every non-empty <w:t>
    pub(crate) nodes: Vec<Range<usize>>,
    /// text offsets a placeholder must not span, with the element there
    pub(crate) marks: Vec<(usize, String)>,
    /// visible characters so far, inline page breaks apart
    shown: usize,
    /// inline page breaks so far
    page_breaks: usize,
}

impl ParaScan {
    /// Where content starts: after the paragraph properties.
    pub(crate) fn head_end(&self) -> usize {
        self.ppr.as_ref().map_or(self.open_end, |r| r.end)
    }
}

pub(crate) struct SimpleSpan {
    pub(crate) open: Range<usize>,
    pub(crate) close_start: usize,
    pub(crate) end: usize,
    /// written as <w:fldSimple .../>
    pub(crate) empty: bool,
}

pub(crate) struct RawField {
    pub(crate) locked: bool,
    /// the w:dirty attribute, whatever it says
    pub(crate) dirty: Option<Range<usize>>,
    pub(crate) is_dirty: bool,
    /// Replacing a whole result is safe only for plain runs.
    pub(crate) plain_result: bool,
    /// byte offset the field starts at
    pub(crate) at: usize,
    pub(crate) kind: FieldKind,
    pub(crate) instr: String,
    pub(crate) result: String,
    pub(crate) simple: Option<SimpleSpan>,
    /// runs holding the begin, separate and end marks of a complex field
    pub(crate) begin: usize,
    pub(crate) sep: Option<usize>,
    pub(crate) end: usize,
    pub(crate) instr_run: Option<usize>,
    /// first run of the result
    pub(crate) result_run: Option<usize>,
    pub(crate) start_para: Option<usize>,
    pub(crate) end_para: Option<usize>,
    /// paragraphs that hold result text
    pub(crate) result_paras: usize,
    /// nested in a TOC field
    in_toc: bool,
}

impl RawField {
    pub(crate) fn is_contained(&self, scan: &StoryScan, patched: &[Range<usize>]) -> bool {
        let span = self.span(scan);
        patched
            .iter()
            .any(|p| p.start <= span.start && span.end <= p.end)
    }

    pub(crate) fn span(&self, scan: &StoryScan) -> Range<usize> {
        match &self.simple {
            Some(s) => s.open.start..s.end,
            None => scan.runs[self.begin].span.start..scan.runs[self.end].span.end,
        }
    }
}

/// How a part writes WordprocessingML names: the prefix, colon included, of its elements and of
/// their attributes. Generated markup uses the same, as no other prefix need be declared.
pub(crate) struct Wml {
    pub(crate) tag: String,
    pub(crate) attr: String,
}

impl Default for Wml {
    fn default() -> Self {
        let w = || "w:".to_string();
        Wml {
            tag: w(),
            attr: w(),
        }
    }
}

impl Wml {
    /// What `root`, a WordprocessingML element, uses.
    fn of(root: &BytesStart) -> Self {
        let name = root.name();
        if let Some(prefix) = name.prefix() {
            let w = format!("{}:", prefix.as_ref());
            return Wml {
                tag: w.clone(),
                attr: w,
            };
        }
        // a default namespace does not cover attributes
        let declared = root.attributes().flatten().find_map(|a| {
            let prefix = a.key.as_ref().strip_prefix("xmlns:")?;
            (*a.value == *WML_NS).then(|| format!("{prefix}:"))
        });
        Wml {
            tag: String::new(),
            attr: declared.unwrap_or_default(),
        }
    }

    /// What the root element of `xml` uses.
    pub(crate) fn of_part(xml: &str, part: &str) -> Result<Self, DocxError> {
        let mut reader = xml_reader(xml);
        loop {
            match next(&mut reader, part)? {
                (Ns::W, Event::Start(e) | Event::Empty(e)) => return Ok(Self::of(&e)),
                (_, Event::Eof) => return Ok(Self::default()),
                _ => {}
            }
        }
    }

    pub(crate) fn separate(&self) -> String {
        let (w, a) = (&self.tag, &self.attr);
        format!(r#"<{w}r><{w}fldChar {a}fldCharType="separate"/></{w}r>"#)
    }

    /// [`run_xml`] with these names.
    pub(crate) fn run(&self, rpr: &str, text: &str) -> String {
        run_with(&self.tag, rpr, text)
    }
}

#[derive(Default)]
pub(crate) struct StoryScan {
    pub(crate) wml: Wml,
    pub(crate) runs: Vec<RunSpan>,
    pub(crate) paras: Vec<ParaScan>,
    /// in document order, an outer field before the fields nested in it
    pub(crate) fields: Vec<RawField>,
    pub(crate) bookmarks: Vec<BookmarkItem>,
}

#[derive(Clone, Copy)]
enum Kind {
    Other,
    /// inside paragraph or run properties
    Skip,
    /// a <w:pPr> or <w:rPr>, with its start offset
    Props(usize),
    Para(usize),
    Run(usize),
    Text,
    Instr,
    Simple,
    SdtContent,
    /// a container that ends with a mark
    Marked,
}

struct OpenField {
    raw: RawField,
    complex: bool,
    in_result: bool,
    last_para: Option<usize>,
    last_text_run: Option<usize>,
}

struct Walk<'x> {
    xml: &'x str,
    part: &'x str,
    prefix: &'x str,
    scan: StoryScan,
    elems: Vec<(usize, Kind)>,
    next_id: usize,
    skip: usize,
    sdt: usize,
    paras: Vec<usize>,
    runs: Vec<usize>,
    open: Vec<OpenField>,
    bookmarks: Vec<usize>,
    /// the open elements whose content the story does not show (deleted or moved away, or in a
    /// drawing, text box or alternate content), each with the number of fields open around it:
    /// marks inside one never touch those, and fields it leaves open end with it
    hidden: Vec<(usize, usize)>,
    /// the dirty mark of the element being opened
    dirty: Option<(Range<usize>, bool)>,
}

/// A start tag with the namespaces its attributes resolve in.
struct Tag<'a> {
    e: &'a BytesStart<'a>,
    names: &'a NamespaceResolver,
}

impl<'a> Tag<'a> {
    /// The WordprocessingML attribute `local`, whatever its prefix, else the one without a
    /// prefix; never one of another namespace.
    fn find(&self, local: &str) -> Option<Attribute<'a>> {
        let mut plain = None;
        for a in self.e.attributes().flatten() {
            match self.names.resolve_attribute(a.key) {
                (_, name) if name.as_ref() != local => {}
                (ResolveResult::Bound(Namespace(WML_NS)), _) => return Some(a),
                (ResolveResult::Unbound, _) => plain = Some(a),
                _ => {}
            }
        }
        plain
    }

    /// Unescaped value of that attribute.
    fn attr(&self, local: &str) -> Option<String> {
        let value = self.find(local)?;
        let value = value.normalized_value(XmlVersion::Implicit1_0).ok()?;
        Some(value.into_owned())
    }
}

/// The w:dirty attribute of `tag` with the space before it, and whether it is on.
fn dirty_mark(xml: &str, tag: &Tag) -> Option<(Range<usize>, bool)> {
    let mark = tag.find("dirty")?;
    // The slice reader borrows both key and raw value from the original XML.
    let start = xml.substr_range(mark.key.as_ref())?.start;
    let end = xml.substr_range(&mark.value)?.end + 1;
    let on = matches!(&*mark.value, "1" | "true" | "on");
    Some((xml[..start].trim_end().len()..end, on))
}

/// Scans one story part. root is the local name of the element that holds its blocks (body,
/// hdr, ftr) and prefix the path of that element. Offsets are into xml as given.
pub(crate) fn scan_story(
    part: &str,
    xml: &str,
    root: &'static str,
    prefix: &'static str,
) -> Result<StoryScan, DocxError> {
    // quick-xml drops a leading UTF-8 BOM silently: parse after it and add it back to positions.
    let bom = if xml.starts_with('\u{feff}') { 3 } else { 0 };
    let mut reader = xml_reader(&xml[bom..]);
    let mut tracker = Tracker::for_root(root, prefix);
    let mut walk = Walk {
        xml,
        part,
        prefix,
        scan: StoryScan::default(),
        elems: Vec::new(),
        next_id: 0,
        skip: 0,
        sdt: 0,
        paras: Vec::new(),
        runs: Vec::new(),
        open: Vec::new(),
        bookmarks: Vec::new(),
        hidden: Vec::new(),
        dirty: None,
    };
    let mut wml = None;
    loop {
        let start = reader.buffer_position() as usize + bom;
        let (ns, event) = next(&mut reader, part)?;
        let span = start..reader.buffer_position() as usize + bom;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let local: &str = local.as_ref();
                let path = match tracker.open(ns, local) {
                    Mark::Para(path) => Some(path),
                    _ => None,
                };
                let empty = matches!(event, Event::Empty(_));
                let names = reader.resolver();
                let tag = Tag { e, names };
                if ns == Ns::W {
                    wml.get_or_insert_with(|| Wml::of(e));
                    if matches!(local, "fldChar" | "fldSimple") {
                        walk.dirty = dirty_mark(xml, &tag);
                    }
                }
                walk.start(ns, local, &tag, span.clone(), empty, path);
                if empty {
                    walk.end(span);
                    tracker.close();
                }
            }
            Event::End(_) => {
                walk.end(span);
                tracker.close();
            }
            Event::Eof => break,
            _ => walk.content(&event, span)?,
        }
    }
    let mut scan = walk.scan;
    scan.wml = wml.unwrap_or_default();
    for item in &mut scan.bookmarks {
        item.text.truncate(item.text.trim_end_matches('\n').len());
    }
    scan.fields.sort_by_key(|f| f.at);
    Ok(scan)
}

/// The characters of `xml[span]` with their source ranges, line ends read as XML does: CR LF and
/// a lone CR are one line feed.
fn source_chars(xml: &str, span: Range<usize>) -> impl Iterator<Item = (char, Range<usize>)> + '_ {
    let text = &xml[span.clone()];
    text.char_indices().filter_map(move |(i, c)| {
        let (c, len) = match c {
            '\n' if text[..i].ends_with('\r') => return None,
            '\r' if text[i..].starts_with("\r\n") => ('\n', 2),
            '\r' => ('\n', 1),
            c => (c, c.len_utf8()),
        };
        let at = span.start + i;
        Some((c, at..at + len))
    })
}

impl Walk<'_> {
    /// The innermost open field a mark here belongs to.
    fn top(&mut self) -> Option<&mut OpenField> {
        let around = self.hidden.last().map_or(0, |h| h.1);
        self.open[around..].last_mut()
    }

    /// The innermost and outermost open paragraph, unless the story shows neither.
    fn shown_para(&self) -> Option<(&ParaScan, &ParaScan)> {
        let (&last, &first) = (self.paras.last()?, self.paras.first()?);
        let (last, first) = (&self.scan.paras[last], &self.scan.paras[first]);
        (!first.hidden).then_some((last, first))
    }

    fn start(
        &mut self,
        ns: Ns,
        local: &str,
        tag: &Tag,
        span: Range<usize>,
        empty: bool,
        path: Option<String>,
    ) {
        self.next_id += 1;
        let id = self.next_id;
        let (parent, parent_kind) = self.elems.last().copied().unwrap_or((0, Kind::Other));
        let in_run = matches!(parent_kind, Kind::Run(_));
        let para = self.paras.last().copied();
        // each branch of alternate content repeats the others, so its fields are its own
        if matches!(
            (ns, local),
            (Ns::W, "del" | "moveFrom") | (Ns::Mc, "Choice" | "Fallback")
        ) || is_opaque(ns, local)
        {
            self.hidden.push((id, self.open.len()));
        }
        // Check before opening a nested field, while its parent is still on top.
        // Run properties are copied verbatim by result_edit.
        if let Some(f) = self
            .open
            .last_mut()
            .filter(|f| f.in_result && self.skip == 0)
        {
            match (ns, local) {
                (Ns::W, "r" | "rPr") => {}
                (Ns::W, "t" | "tab" | "br" | "cr") if in_run => {
                    f.last_text_run = self.runs.last().copied();
                    if f.raw.sep == f.last_text_run {
                        f.raw.plain_result = false;
                    }
                }
                (Ns::W, "fldChar")
                    if f.complex && tag.attr("fldCharType").as_deref() == Some("end") => {}
                _ => f.raw.plain_result = false,
            }
        }
        let kind = if self.skip > 0 {
            self.skip += 1;
            Kind::Skip
        } else if ns != Ns::W {
            self.mark(format!("<{local}>"), empty, in_run)
        } else {
            match local {
                "p" => {
                    let tracked = path.is_some();
                    let inherited = para.map(|i| self.scan.paras[i].path.clone());
                    let path = path.or(inherited);
                    self.scan.paras.push(ParaScan {
                        id,
                        parent,
                        span: span.clone(),
                        open_end: span.end,
                        ppr: None,
                        empty,
                        path: path.unwrap_or_else(|| self.prefix.to_string()),
                        tracked,
                        in_sdt: self.sdt > 0,
                        hidden: !self.hidden.is_empty(),
                        text: String::new(),
                        chars: Vec::new(),
                        nodes: Vec::new(),
                        marks: Vec::new(),
                        shown: 0,
                        page_breaks: 0,
                    });
                    self.paras.push(self.scan.paras.len() - 1);
                    Kind::Para(self.scan.paras.len() - 1)
                }
                "pPr" | "rPr" => {
                    self.skip = 1;
                    Kind::Props(span.start)
                }
                "r" => {
                    let run = self.scan.runs.len();
                    self.scan.runs.push(RunSpan {
                        span: span.clone(),
                        rpr: None,
                        parent,
                        para,
                    });
                    if let Some(f) = self.open.last_mut() {
                        if (f.in_result || !f.complex) && f.raw.result_run.is_none() {
                            f.raw.result_run = Some(run);
                        }
                    }
                    self.runs.push(run);
                    Kind::Run(run)
                }
                "t" if !empty => {
                    if let Some(p) = para {
                        self.scan.paras[p].nodes.push(span.clone());
                    }
                    Kind::Text
                }
                "instrText" if !empty => {
                    let run = self.runs.last().copied();
                    if let (Some(f), Some(run)) = (self.top(), run) {
                        if f.complex && !f.in_result && f.raw.instr_run.is_none() {
                            f.raw.instr_run = Some(run);
                        }
                    }
                    Kind::Instr
                }
                "fldChar" => {
                    self.fld_char(tag);
                    self.mark("<w:fldChar>".to_string(), empty, in_run)
                }
                "fldSimple" => {
                    let mut raw = RawField::new(tag, self.dirty.take(), span.start, para);
                    raw.instr = tag.attr("instr").unwrap_or_default();
                    raw.simple = Some(SimpleSpan {
                        open: span.clone(),
                        close_start: span.end,
                        end: span.end,
                        empty,
                    });
                    self.open.push(OpenField {
                        raw,
                        complex: false,
                        in_result: true,
                        last_para: None,
                        last_text_run: None,
                    });
                    self.mark("<w:fldSimple>".to_string(), false, in_run);
                    Kind::Simple
                }
                "sdtContent" => {
                    self.sdt += 1;
                    Kind::SdtContent
                }
                "bookmarkStart" => {
                    self.bookmarks.push(self.scan.bookmarks.len());
                    // a paragraph in a text box has the path of the one around it
                    let start = self.shown_para();
                    let item = BookmarkItem {
                        story: self.part.to_string(),
                        note_kind: None,
                        note_id: None,
                        start_path: start.map(|p| p.0.path.clone()),
                        end_path: None,
                        name: tag.attr("name").unwrap_or_default(),
                        id: tag.attr("id").unwrap_or_default(),
                        text: String::new(),
                        start_char: start.map(|p| p.1.shown),
                        page_breaks_before: start.map_or(0, |p| p.1.page_breaks),
                    };
                    self.scan.bookmarks.push(item);
                    Kind::Other
                }
                "bookmarkEnd" => {
                    let id = tag.attr("id").unwrap_or_default();
                    if let Some(i) = self
                        .bookmarks
                        .iter()
                        .position(|&b| self.scan.bookmarks[b].id == id)
                    {
                        let b = self.bookmarks.remove(i);
                        let path = self.shown_para().map(|p| p.0.path.clone());
                        self.scan.bookmarks[b].end_path = path;
                    }
                    Kind::Other
                }
                "tab" | "br" | "cr" if in_run => {
                    self.visible(if local == "tab" { '\t' } else { '\n' }, None);
                    self.count(local == "br" && tag.attr("type").as_deref() == Some("page"));
                    self.mark(format!("<w:{local}>"), empty, in_run)
                }
                "sym" if in_run => {
                    let (font, code) = (tag.attr("font"), tag.attr("char"));
                    let (font, code) = (font.unwrap_or_default(), code.unwrap_or_default());
                    if crate::symbols::map_sym(&font, &code).is_some() {
                        self.count(false);
                    }
                    self.mark("<w:sym>".to_string(), empty, in_run)
                }
                _ => self.mark(format!("<w:{local}>"), empty, in_run),
            }
        };
        self.elems.push((id, kind));
    }

    /// Records that a placeholder may not span the element starting here: any container, and
    /// any child of a run other than its text and properties.
    fn mark(&mut self, name: String, empty: bool, in_run: bool) -> Kind {
        let Some(&p) = self.paras.last() else {
            return Kind::Other;
        };
        if (empty && !in_run) || name == "<w:lastRenderedPageBreak>" {
            return Kind::Other;
        }
        let para = &mut self.scan.paras[p];
        para.marks.push((para.text.len(), name));
        if empty {
            Kind::Other
        } else {
            Kind::Marked
        }
    }

    fn end_mark(&mut self, name: &str) {
        if let Some(&p) = self.paras.last() {
            let para = &mut self.scan.paras[p];
            para.marks.push((para.text.len(), name.to_string()));
        }
    }

    fn end(&mut self, span: Range<usize>) {
        let Some((id, kind)) = self.elems.pop() else {
            return;
        };
        if let Some((_, around)) = self.hidden.pop_if(|h| h.0 == id) {
            self.open.truncate(around);
        }
        match kind {
            Kind::Skip => self.skip -= 1,
            Kind::Props(start) => {
                self.skip = 0;
                match self.elems.last().map(|e| e.1) {
                    Some(Kind::Para(p)) => self.scan.paras[p].ppr = Some(start..span.end),
                    Some(Kind::Run(r)) => self.scan.runs[r].rpr = Some(start..span.end),
                    _ => {}
                }
            }
            Kind::Para(p) => {
                self.scan.paras[p].span.end = span.end;
                self.paras.pop();
                for &b in &self.bookmarks {
                    self.scan.bookmarks[b].text.push('\n');
                }
                for f in self.open.iter_mut().filter(|f| f.in_result) {
                    f.raw.result.push('\n');
                }
            }
            Kind::Run(r) => {
                self.scan.runs[r].span.end = span.end;
                self.runs.pop();
            }
            Kind::Simple => {
                self.end_mark("</w:fldSimple>");
                // a complex field left open inside the simple one is dropped with it
                while let Some(f) = self.open.pop() {
                    if !f.complex {
                        let mut raw = f.raw;
                        if let Some(s) = raw.simple.as_mut() {
                            (s.close_start, s.end) = (span.start, span.end);
                        }
                        raw.end_para = self.paras.last().copied();
                        self.finish(raw);
                        break;
                    }
                }
            }
            Kind::SdtContent => self.sdt -= 1,
            Kind::Marked => self.end_mark("a closing tag"),
            Kind::Text | Kind::Instr | Kind::Other => {}
        }
    }

    fn fld_char(&mut self, tag: &Tag) {
        let Some(&run) = self.runs.last() else {
            return;
        };
        let para = self.paras.last().copied();
        match tag.attr("fldCharType").as_deref() {
            Some("begin") => {
                let at = self.scan.runs[run].span.start;
                let mut raw = RawField::new(tag, self.dirty.take(), at, para);
                (raw.begin, raw.end) = (run, run);
                self.open.push(OpenField {
                    raw,
                    complex: true,
                    in_result: false,
                    last_para: None,
                    last_text_run: None,
                });
            }
            Some("separate") => {
                if let Some(f) = self.top().filter(|f| f.complex && !f.in_result) {
                    f.in_result = true;
                    f.raw.sep = Some(run);
                }
            }
            Some("end") => {
                let ours = self.top().is_some_and(|f| f.complex);
                if let Some(f) = self.open.pop_if(|_| ours) {
                    let mut raw = f.raw;
                    if f.last_text_run == Some(run) {
                        raw.plain_result = false;
                    }
                    (raw.end, raw.end_para) = (run, para);
                    if raw.result_run == Some(run) {
                        raw.result_run = None;
                    }
                    self.finish(raw);
                }
            }
            _ => {}
        }
    }

    fn finish(&mut self, mut raw: RawField) {
        raw.kind = parse_kind(&raw.instr);
        raw.result.truncate(raw.result.trim_end_matches('\n').len());
        let toc = |f: &OpenField| matches!(parse_kind(&f.raw.instr), FieldKind::Toc { .. });
        raw.in_toc = self.open.iter().any(toc);
        self.scan.fields.push(raw);
    }

    /// Counts one character or inline page break the paragraph shows, for the bookmarks after it.
    fn count(&mut self, page_break: bool) {
        let Some(&p) = self.paras.first() else {
            return;
        };
        if self.hidden.is_empty() && self.open.iter().all(|f| f.in_result) {
            let para = &mut self.scan.paras[p];
            para.shown += usize::from(!page_break);
            para.page_breaks += usize::from(page_break);
        }
    }

    /// One visible character; raw is its source range when a placeholder may replace it.
    fn visible(&mut self, c: char, raw: Option<Range<usize>>) {
        let para = self.paras.last().copied();
        if let (Some(raw), Some(p)) = (raw, para) {
            let para = &mut self.scan.paras[p];
            para.chars.push(TChar {
                at: para.text.len(),
                raw,
                node: para.nodes.len().saturating_sub(1),
            });
            para.text.push(c);
        }
        for f in self.open.iter_mut().filter(|f| f.in_result) {
            f.raw.result.push(c);
            if !c.is_whitespace() && f.last_para != para {
                f.raw.result_paras += 1;
                f.last_para = para;
            }
        }
        for &b in &self.bookmarks {
            self.scan.bookmarks[b].text.push(c);
        }
    }

    fn content(&mut self, event: &Event, span: Range<usize>) -> Result<(), DocxError> {
        let text = match self.elems.last() {
            Some((_, Kind::Text)) => true,
            Some((_, Kind::Instr)) => false,
            _ => return Ok(()),
        };
        let xml = self.xml;
        let mut chars: Vec<(char, Option<Range<usize>>)> = Vec::new();
        match event {
            Event::GeneralRef(r) => chars.push((decode_ref(r, self.part)?, Some(span))),
            Event::Text(_) => chars.extend(source_chars(xml, span).map(|(c, raw)| (c, Some(raw)))),
            Event::CData(_) => {
                // CDATA text is read but never replaced
                if text {
                    self.end_mark("<![CDATA[");
                }
                let inner = span.start + 9..span.end - 3;
                chars.extend(source_chars(xml, inner).map(|(c, _)| (c, None)));
            }
            _ => {}
        }
        for (c, raw) in chars {
            if text {
                self.visible(c, raw);
                self.count(false);
            } else if let Some(f) = self.top().filter(|f| !f.in_result) {
                f.raw.instr.push(c);
            }
        }
        if text && matches!(event, Event::CData(_)) {
            self.end_mark("<![CDATA[");
        }
        Ok(())
    }
}

impl RawField {
    fn new(
        tag: &Tag,
        dirty: Option<(Range<usize>, bool)>,
        at: usize,
        start_para: Option<usize>,
    ) -> Self {
        let on = |name| matches!(tag.attr(name).as_deref(), Some("1" | "true" | "on"));
        RawField {
            locked: on("fldLock"),
            is_dirty: dirty.as_ref().is_some_and(|d| d.1),
            dirty: dirty.map(|d| d.0),
            plain_result: true,
            at,
            kind: FieldKind::Other(String::new()),
            instr: String::new(),
            result: String::new(),
            simple: None,
            begin: 0,
            sep: None,
            end: 0,
            instr_run: None,
            result_run: None,
            start_para,
            end_para: start_para,
            result_paras: 0,
            in_toc: false,
        }
    }
}

/// The main part, then every distinct header and footer part the sections refer to that the
/// package has, each with the local name and path of the element holding its blocks.
pub(crate) fn stories(
    package: &OpcPackage,
    main_part: &str,
    sections: &[SectionSetup],
) -> Vec<(String, &'static str, &'static str)> {
    let mut out = vec![(main_part.to_string(), "body", "/body")];
    for section in sections {
        for hf in section.header_refs.iter().chain(&section.footer_refs) {
            let part = &hf.part_path;
            if part.is_empty() || !package.has_part(part) || out.iter().any(|o| o.0 == *part) {
                continue;
            }
            out.push(match hf.kind {
                HeaderFooterKind::Header => (part.clone(), "hdr", "/hdr"),
                HeaderFooterKind::Footer => (part.clone(), "ftr", "/ftr"),
            });
        }
    }
    out
}

/// Fields and bookmarks in the main part and each distinct header and footer.
pub(crate) fn parse_document_fields(
    package: &OpcPackage,
    main_part: &str,
    main_xml: &str,
    sections: &[SectionSetup],
) -> Result<(Vec<FieldItem>, Vec<BookmarkItem>), DocxError> {
    let mut items = Vec::new();
    let mut bookmarks = Vec::new();
    for (part, root, prefix) in stories(package, main_part, sections) {
        let (fields, marks) = if part == main_part {
            story_fields(&part, main_xml, root, prefix)?
        } else {
            story_fields(&part, &package.read_part_xml_utf8(&part)?, root, prefix)?
        };
        items.extend(fields);
        bookmarks.extend(marks);
    }
    Ok((items, bookmarks))
}

/// [`parse_document_fields`] once only the stories `changed` picks were rewritten: the other
/// stories, and the notes after them, keep the fields and bookmarks `doc` has.
pub(crate) fn reparse_stories(
    doc: &DocxDocument,
    changed: impl Fn(&str) -> bool,
) -> Result<(Vec<FieldItem>, Vec<BookmarkItem>), DocxError> {
    let mut items = Vec::new();
    let mut bookmarks = Vec::new();
    for (part, root, prefix) in stories(&doc.package, &doc.main_part, &doc.sections) {
        if changed(&part) {
            let xml = doc.package.read_part_xml_utf8(&part)?;
            let (fields, marks) = story_fields(&part, &xml, root, prefix)?;
            items.extend(fields);
            bookmarks.extend(marks);
        } else {
            items.extend(doc.fields.iter().filter(|f| f.story == part).cloned());
            let marks = doc.bookmarks.iter();
            bookmarks.extend(
                marks
                    .filter(|b| b.story == part && b.note_kind.is_none())
                    .cloned(),
            );
        }
    }
    let notes = doc.bookmarks.iter().filter(|b| b.note_kind.is_some());
    bookmarks.extend(notes.cloned());
    Ok((items, bookmarks))
}

/// The fields and bookmarks of one story; one without field or bookmark markup is not scanned.
fn story_fields(
    part: &str,
    xml: &str,
    root: &'static str,
    prefix: &'static str,
) -> Result<(Vec<FieldItem>, Vec<BookmarkItem>), DocxError> {
    let tags = ["fldSimple", "fldChar", "bookmarkStart", "bookmarkEnd"];
    if !tags.iter().any(|t| xml.contains(t)) {
        return Ok((Vec::new(), Vec::new()));
    }
    let scan = scan_story(part, xml, root, prefix)?;
    let path = |p: Option<usize>| p.map_or(prefix.to_string(), |i| scan.paras[i].path.clone());
    let items = scan.fields.iter().map(|f| FieldItem {
        story: part.to_string(),
        start_path: path(f.start_para),
        end_path: path(f.end_para),
        kind: f.kind.clone(),
        raw_instr: f.instr.clone(),
        cached_result: f.result.clone(),
        is_simple: f.simple.is_some(),
        locked: f.locked,
        dirty: f.is_dirty,
        in_toc: f.in_toc,
    });
    Ok((items.collect(), scan.bookmarks))
}

pub(crate) type Edit = (Range<usize>, String);

pub(crate) const SEPARATE: &str = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;

/// Replace only the cached result, preserving the first result run's `rPr`
/// (the instruction run's when there is no result run).
pub(crate) fn result_edit(
    xml: &str,
    scan: &StoryScan,
    field: &RawField,
    value: &str,
) -> Result<Edit, DocxError> {
    let rpr = |run: Option<usize>| {
        let range = run.and_then(|r| scan.runs[r].rpr.clone());
        range.map_or("", |r| &xml[r])
    };
    if let Some(simple) = &field.simple {
        let run = scan.wml.run(rpr(field.result_run), value);
        if !simple.empty {
            return Ok((simple.open.end..simple.close_start, run));
        }
        let open = xml[simple.open.clone()].trim_end_matches("/>").trim_end();
        let name = open[1..].split_whitespace().next().unwrap_or("w:fldSimple");
        return Ok((simple.open.clone(), format!("{open}>{run}</{name}>")));
    }
    let (begin, end) = (&scan.runs[field.begin], &scan.runs[field.end]);
    let run = scan
        .wml
        .run(rpr(field.result_run.or(field.instr_run)), value);
    let unsupported = || {
        let path = field.start_para.map(|p| scan.paras[p].path.as_str());
        DocxError::InvalidEdit(format!(
            "{}: the field {:?} does not keep its begin, separate and end marks in separate sibling runs; nothing written",
            path.unwrap_or_default(),
            field.instr.trim()
        ))
    };
    match field.sep.map(|s| &scan.runs[s]) {
        Some(sep) if sep.parent == end.parent && sep.span.end <= end.span.start => {
            Ok((sep.span.end..end.span.start, run))
        }
        None if begin.span.end <= end.span.start => {
            let at = end.span.start;
            Ok((at..at, scan.wml.separate() + &run))
        }
        _ => Err(unsupported()),
    }
}

// ---- cached results ----

pub(crate) fn update_patch(
    doc: &DocxDocument,
    opts: &EditOptions,
) -> Result<(PackagePatch, usize), DocxError> {
    crate::protection::check_rewrite_allowed(doc.protection(), opts, "field update")?;
    let now = opts.timestamp_utc.clone().unwrap_or_else(edit::now_utc);
    let mut patch = PackagePatch::default();
    let mut count = 0;
    let mut bookmarks = Vec::new();
    for (part, root, prefix) in stories(&doc.package, &doc.main_part, &doc.sections) {
        let original = doc.package.read_part_xml_utf8(&part)?;
        let mut xml = Cow::Borrowed(original.as_str());
        let mut scan = scan_story(&part, &xml, root, prefix)?;
        let main = part == doc.main_part;
        if main {
            let (edits, n) = refresh(&xml, &scan, Some(&now), None)?;
            if n > 0 {
                count += n;
                xml = Cow::Owned(edit::splice(&xml, edits));
                scan = scan_story(&part, &xml, root, prefix)?;
            }
            bookmarks = std::mem::take(&mut scan.bookmarks);
        }
        let (edits, n) = refresh(
            &xml,
            &scan,
            (!main).then_some(now.as_str()),
            Some(&bookmarks),
        )?;
        count += n;
        if n > 0 {
            xml = Cow::Owned(edit::splice(&xml, edits));
        }
        if xml != original {
            patch.replace(&part, xml.into_owned().into_bytes());
        }
    }
    if opts.strip_signatures && doc.outline.digitally_signed {
        patch.strip_signatures();
    }
    crate::protection::strip_if_forced(doc, opts, &mut patch)?;
    Ok((patch, count))
}

fn refresh(
    xml: &str,
    scan: &StoryScan,
    now: Option<&str>,
    bookmarks: Option<&[BookmarkItem]>,
) -> Result<(Vec<Edit>, usize), DocxError> {
    let mut edits = Vec::new();
    let mut patched = Vec::new();
    let mut locked_until = 0;
    for field in &scan.fields {
        if field.locked {
            locked_until = locked_until.max(field.span(scan).end);
        }
        if field.at < locked_until || !field.plain_result || field.is_contained(scan, &patched) {
            continue;
        }
        let value = match (&field.kind, now, bookmarks) {
            (FieldKind::Date { format }, Some(now), _) => evaluate_date(format.as_deref(), now)?,
            (FieldKind::Ref { bookmark, .. }, _, Some(items)) => {
                match ref_text(field, bookmark, items) {
                    Some(text) => text.to_string(),
                    None => continue,
                }
            }
            _ => continue,
        };
        if push_result(xml, scan, field, &value, &mut edits) {
            patched.push(field.span(scan));
        }
    }
    Ok((edits, patched.len()))
}

/// The bookmarked text a REF field shows; `None` when there is no such bookmark or a switch asks
/// for its paragraph number or position instead.
pub(crate) fn ref_text<'b>(
    field: &RawField,
    bookmark: &str,
    items: &'b [BookmarkItem],
) -> Option<&'b str> {
    let tokens = tokenize(&field.instr);
    let numbered = [r"\p", r"\n", r"\r", r"\w", r"\t"];
    if numbered.iter().any(|s| has_switch(&tokens, s)) {
        return None;
    }
    let item = items.iter().find(|b| b.name == bookmark)?;
    Some(&item.text)
}

/// Queues `value` as the stored result of `field` and takes its w:dirty mark off. Shared delimiter
/// runs and cross-paragraph results have no single safe splice: `false`, nothing queued.
pub(crate) fn push_result(
    xml: &str,
    scan: &StoryScan,
    field: &RawField,
    value: &str,
    edits: &mut Vec<Edit>,
) -> bool {
    let Ok((span, mut result)) = result_edit(xml, scan, field, value) else {
        return false;
    };
    if let Some(dirty) = &field.dirty {
        if span.contains(&dirty.start) {
            // A self-closing fldSimple is expanded by the result splice itself.
            result.replace_range(dirty.start - span.start..dirty.end - span.start, "");
        } else {
            edits.push((dirty.clone(), String::new()));
        }
    }
    edits.push((span, result));
    true
}

// ---- story edits ----

/// Find the named start and its matching end, including explicitly closed markers.
/// A lone start still reserves its name.
fn bookmark_markers(xml: &str, part: &str, name: &str) -> Result<Vec<Range<usize>>, DocxError> {
    let mut reader = xml_reader(xml);
    let mut markers = Vec::new();
    let mut id = None;
    loop {
        let at = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        match &event {
            Event::Start(e) | Event::Empty(e) if ns == Ns::W => {
                let names = reader.resolver();
                let tag = Tag { e, names };
                match e.local_name().as_ref() {
                    "bookmarkStart"
                        if markers.is_empty() && tag.attr("name").as_deref() == Some(name) =>
                    {
                        id = tag.attr("id");
                    }
                    "bookmarkEnd" if id.is_some() && tag.attr("id") == id => {}
                    _ => continue,
                }
                if matches!(event, Event::Start(_)) {
                    reader
                        .read_to_end(e.name())
                        .map_err(|err| crate::reader::xml_err(part, err))?;
                }
                markers.push(at..reader.buffer_position() as usize);
                if markers.len() == 2 {
                    break;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(markers)
}

pub(crate) fn paragraph<'s>(
    batch: &edit::Batch,
    xml: &str,
    scan: &'s edit::Scan,
    path: &str,
) -> Result<&'s edit::Block, DocxError> {
    let block = &scan.blocks[scan.index(&edit::canonical(path)?)?];
    if !block.para {
        return edit::invalid(format!("{path} is not a paragraph"));
    }
    crate::sdt::guard_block_edit(xml, &batch.part, batch.root, path, &block.span)?;
    Ok(block)
}

pub(crate) fn add_bookmark(
    batch: &mut edit::Batch,
    xml: &str,
    name: &str,
    start_path: &str,
    start_char: Option<usize>,
    end_path: Option<&str>,
    end_char: Option<usize>,
) -> Result<String, DocxError> {
    if !bookmark_markers(xml, &batch.part, name)?.is_empty() {
        return edit::invalid(format!("bookmark {name} already exists in this story"));
    }
    let scan = edit::scan(xml, &batch.part, batch.root, None)?;
    let start = paragraph(batch, xml, &scan, start_path)?;
    let end = match end_path {
        Some(path) => paragraph(batch, xml, &scan, path)?,
        None => start,
    };
    let id = batch.take_id()?;
    let from = format!(
        r#"<w:bookmarkStart w:id="{id}" w:name="{}"/>"#,
        esc_attr(name)
    );
    let to = format!(r#"<w:bookmarkEnd w:id="{id}"/>"#);
    let edits = comments::splice_range_outside_fields(
        xml,
        &batch.part,
        &start.path,
        &start.span,
        start.fld.0,
        &end.path,
        &end.span,
        end.fld.0,
        start_char,
        end_char,
        &from,
        &to,
        batch.byte_offset(0),
    )?;
    Ok(edit::splice(xml, edits))
}

pub(crate) fn delete_bookmark(
    batch: &edit::Batch,
    xml: &str,
    name: &str,
) -> Result<String, DocxError> {
    let markers = bookmark_markers(xml, &batch.part, name)?;
    if markers.len() != 2 {
        return Err(DocxError::TargetNotFound(name.into()));
    }
    let mut edits = Vec::new();
    for span in markers {
        crate::sdt::guard_block_edit(xml, &batch.part, batch.root, name, &span)?;
        edits.push((span, String::new()));
    }
    Ok(edit::splice(xml, edits))
}

pub(crate) fn insert_field(
    batch: &edit::Batch,
    xml: &str,
    path: &str,
    at_char: Option<usize>,
    instruction: &str,
    cached_result: Option<&str>,
) -> Result<String, DocxError> {
    let scan = edit::scan(xml, &batch.part, batch.root, None)?;
    let para = paragraph(batch, xml, &scan, path)?;
    let (dirty, result) = match cached_result {
        Some(value) => ("", run_xml("", value)),
        None => (r#" w:dirty="true""#, String::new()),
    };
    let field = format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"{dirty}/></w:r><w:r><w:instrText xml:space="preserve">{}</w:instrText></w:r>{SEPARATE}{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
        xml_escape_text(instruction)
    );
    let edits = comments::splice_at_char_outside_fields(
        xml,
        &batch.part,
        &para.path,
        &para.span,
        para.fld.0,
        at_char,
        &field,
        batch.byte_offset(0),
    )?;
    Ok(edit::splice(xml, edits))
}

// ---- generated markup ----

/// Text escaped for an attribute value in double quotes.
pub(crate) fn esc_attr(s: &str) -> String {
    xml_escape_text(s).replace('"', "&quot;")
}

/// A run showing text with the given <w:rPr> source (or none); each line feed becomes a
/// <w:br/> and each tab a <w:tab/>.
pub(crate) fn run_xml(rpr: &str, text: &str) -> String {
    run_with("w:", rpr, text)
}

fn run_with(w: &str, rpr: &str, text: &str) -> String {
    let text = text.replace("\r\n", "\n");
    let mut out = format!("<{w}r>{rpr}");
    let mut rest = text.as_str();
    loop {
        let cut = rest.find(['\n', '\t']);
        let piece = &rest[..cut.unwrap_or(rest.len())];
        if !piece.is_empty() || text.is_empty() {
            let piece = xml_escape_text(piece);
            out.push_str(&format!(r#"<{w}t xml:space="preserve">{piece}</{w}t>"#));
        }
        let Some(at) = cut else {
            break;
        };
        let mark = if rest[at..].starts_with('\n') {
            "br"
        } else {
            "tab"
        };
        out.push_str(&format!("<{w}{mark}/>"));
        rest = &rest[at + 1..];
    }
    out + &format!("</{w}r>")
}

// ---- evaluators ----

const MONTHS: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];
const DAYS: [&str; 7] = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
];

/// Formats a timestamp (YYYY-MM-DD, or YYYY-MM-DDTHH:MM:SS with optional fractional seconds and
/// Z or a numeric offset; the clock time is used as written) with a Word \@ date picture: yyyy,
/// yy, MMMM, MMM, MM, M, dddd, ddd, dd, d, HH, H, hh, h, mm, m, ss, s, am/pm, AM/PM, text in
/// 'single quotes' and any other character as it is. Month and day names are English. No
/// picture gives YYYY-MM-DD.
pub fn evaluate_date(format: Option<&str>, rfc3339_utc: &str) -> Result<String, DocxError> {
    let s = rfc3339_utc.trim();
    let bad = || {
        let expected = "expected YYYY-MM-DD or YYYY-MM-DDTHH:MM:SSZ";
        DocxError::InvalidEdit(format!("invalid date {rfc3339_utc:?}: {expected}"))
    };
    let num = |r: Range<usize>| -> Option<u32> {
        let digits = s.get(r).filter(|t| t.bytes().all(|b| b.is_ascii_digit()))?;
        digits.parse().ok()
    };
    let is = |at: usize, c: u8| s.as_bytes().get(at) == Some(&c);
    let (Some(year), Some(month), Some(day)) = (num(0..4), num(5..7), num(8..10)) else {
        return Err(bad());
    };
    let (mut hour, mut minute, mut second) = (0, 0, 0);
    if s.len() > 10 {
        let (Some(h), Some(m), Some(sec)) = (num(11..13), num(14..16), num(17..19)) else {
            return Err(bad());
        };
        (hour, minute, second) = (h, m, sec);
        let tail = &s[19..];
        let tail = match tail.strip_prefix('.') {
            Some(frac) => frac.trim_start_matches(|c: char| c.is_ascii_digit()),
            None => tail,
        };
        let offset = match tail.as_bytes() {
            [] | [b'Z' | b'z'] => true,
            [b'+' | b'-', a, b, b':', c, d] => [a, b, c, d].iter().all(|x| x.is_ascii_digit()),
            _ => false,
        };
        let clock = matches!(s.as_bytes()[10], b'T' | b't' | b' ') && is(13, b':') && is(16, b':');
        if !offset || !clock {
            return Err(bad());
        }
    }
    let leap = (year % 4 == 0 && year % 100 != 0) || year % 400 == 0;
    let month_days = match month {
        2 => 28 + u32::from(leap),
        4 | 6 | 9 | 11 => 30,
        _ => 31,
    };
    let in_range = (1..=12).contains(&month) && (1..=month_days).contains(&day);
    if !is(4, b'-') || !is(7, b'-') || !in_range || hour > 23 || minute > 59 || second > 60 {
        return Err(bad());
    }
    // Sakamoto's day-of-week, 0 = Sunday
    let offsets = [0, 3, 2, 5, 0, 3, 5, 1, 4, 6, 2, 4];
    let y = year - u32::from(month < 3);
    let weekday =
        ((y + y / 4 - y / 100 + y / 400 + offsets[month as usize - 1] + day) % 7) as usize;
    let month_name = MONTHS[month as usize - 1];
    let hour12 = match hour % 12 {
        0 => 12,
        h => h,
    };

    let picture: Vec<char> = format.unwrap_or("yyyy-MM-dd").chars().collect();
    let (mut out, mut i) = (String::new(), 0);
    while i < picture.len() {
        let c = picture[i];
        if c == '\'' {
            let len = picture[i + 1..].iter().take_while(|x| **x != '\'').count();
            out.extend(&picture[i + 1..i + 1 + len]);
            i += len + 2;
            continue;
        }
        let ahead: String = picture[i..].iter().take(5).collect();
        if ahead.eq_ignore_ascii_case("am/pm") {
            out.push_str(match (hour >= 12, c == 'A') {
                (false, true) => "AM",
                (true, true) => "PM",
                (false, false) => "am",
                (true, false) => "pm",
            });
            i += 5;
            continue;
        }
        let n = picture[i..].iter().take_while(|x| **x == c).count();
        let padded = |v: u32| {
            if n == 1 {
                v.to_string()
            } else {
                format!("{v:02}")
            }
        };
        let piece = match c {
            'y' | 'Y' if n <= 2 => format!("{:02}", year % 100),
            'y' | 'Y' => format!("{year:04}"),
            'M' if n == 3 => month_name[..3].to_string(),
            'M' if n > 3 => month_name.to_string(),
            'M' => padded(month),
            'd' | 'D' if n == 3 => DAYS[weekday][..3].to_string(),
            'd' | 'D' if n > 3 => DAYS[weekday].to_string(),
            'd' | 'D' => padded(day),
            'H' => padded(hour),
            'h' => padded(hour12),
            'm' => padded(minute),
            's' | 'S' => padded(second),
            _ => {
                out.push(c);
                i += 1;
                continue;
            }
        };
        out.push_str(&piece);
        i += n;
    }
    Ok(out)
}

/// The visible text between <w:bookmarkStart w:name="bookmark"> and its <w:bookmarkEnd> in
/// the main part, paragraphs separated by a line feed; None when there is no such bookmark.
pub fn evaluate_ref(doc: &DocxDocument, bookmark: &str) -> Option<String> {
    let xml = doc.package.read_part_xml_utf8(&doc.main_part).ok()?;
    let scan = scan_story(&doc.main_part, &xml, "body", "/body").ok()?;
    let found = scan.bookmarks.into_iter().find(|b| b.name == bookmark)?;
    Some(found.text.trim_end_matches('\n').to_string())
}

/// A page number in a <w:pgNumType w:fmt> format: decimal (also for None and any other
/// format), lowerRoman, upperRoman, lowerLetter, upperLetter. Letters repeat past z as Word
/// does (27 is aa, 28 is bb); zero, and a Roman number above 32767, stay decimal.
pub fn format_page_number(page: u32, fmt: Option<&str>) -> String {
    let text = match fmt {
        Some("lowerRoman" | "upperRoman") if (1..=32767).contains(&page) => {
            const ROMAN: [(u32, &str); 13] = [
                (1000, "m"),
                (900, "cm"),
                (500, "d"),
                (400, "cd"),
                (100, "c"),
                (90, "xc"),
                (50, "l"),
                (40, "xl"),
                (10, "x"),
                (9, "ix"),
                (5, "v"),
                (4, "iv"),
                (1, "i"),
            ];
            let (mut left, mut out) = (page, String::new());
            for (value, digits) in ROMAN {
                while left >= value {
                    out.push_str(digits);
                    left -= value;
                }
            }
            out
        }
        Some("lowerLetter" | "upperLetter") if page > 0 => {
            let letter = char::from(b'a' + ((page - 1) % 26) as u8);
            letter.to_string().repeat(((page - 1) / 26 + 1) as usize)
        }
        _ => return page.to_string(),
    };
    if fmt.is_some_and(|f| f.starts_with("upper")) {
        text.to_uppercase()
    } else {
        text
    }
}
