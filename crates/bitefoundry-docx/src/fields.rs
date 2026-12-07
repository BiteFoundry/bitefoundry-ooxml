//! Word fields across every story (the main part and each header and footer part a section
//! refers to): simple (<w:fldSimple>) and complex (<w:fldChar> begin, separate, end) fields,
//! nested and spanning paragraphs, with pure-std evaluators for dates, bookmark references and
//! page-number formats. The scan here also carries the byte spans mail merge and the TOC updater
//! patch.

use crate::reader::{attr, decode_ref, next, xml_reader, Mark, Ns, Tracker};
use crate::types::{DocxError, HeaderFooterKind, SectionSetup};
use crate::DocxDocument;
use bitefoundry_opc::{xml_escape_text, OpcPackage};
use quick_xml::events::{BytesStart, Event};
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
    pub(crate) text: String,
    pub(crate) chars: Vec<TChar>,
    /// open tag of every non-empty <w:t>
    pub(crate) nodes: Vec<Range<usize>>,
    /// text offsets a placeholder must not span, with the element there
    pub(crate) marks: Vec<(usize, String)>,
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
}

impl RawField {
    pub(crate) fn span(&self, scan: &StoryScan) -> Range<usize> {
        match &self.simple {
            Some(s) => s.open.start..s.end,
            None => scan.runs[self.begin].span.start..scan.runs[self.end].span.end,
        }
    }
}

pub(crate) struct Bookmark {
    pub(crate) name: String,
    pub(crate) id: String,
    pub(crate) text: String,
}

#[derive(Default)]
pub(crate) struct StoryScan {
    pub(crate) runs: Vec<RunSpan>,
    pub(crate) paras: Vec<ParaScan>,
    /// in document order, an outer field before the fields nested in it
    pub(crate) fields: Vec<RawField>,
    pub(crate) bookmarks: Vec<Bookmark>,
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
    };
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
                walk.start(ns, local, e, span.clone(), empty, path);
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
    scan.fields.sort_by_key(|f| f.at);
    Ok(scan)
}

impl Walk<'_> {
    fn start(
        &mut self,
        ns: Ns,
        local: &str,
        e: &BytesStart,
        span: Range<usize>,
        empty: bool,
        path: Option<String>,
    ) {
        self.next_id += 1;
        let id = self.next_id;
        let (parent, parent_kind) = self.elems.last().copied().unwrap_or((0, Kind::Other));
        let in_run = matches!(parent_kind, Kind::Run(_));
        let para = self.paras.last().copied();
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
                        text: String::new(),
                        chars: Vec::new(),
                        nodes: Vec::new(),
                        marks: Vec::new(),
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
                    if let (Some(f), Some(&run)) = (self.open.last_mut(), self.runs.last()) {
                        if f.complex && !f.in_result && f.raw.instr_run.is_none() {
                            f.raw.instr_run = Some(run);
                        }
                    }
                    Kind::Instr
                }
                "fldChar" => {
                    self.fld_char(e);
                    self.mark("<w:fldChar>".to_string(), empty, in_run)
                }
                "fldSimple" => {
                    let mut raw = RawField::new(span.start, para);
                    raw.instr = attr(e, "instr").unwrap_or_default();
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
                    self.scan.bookmarks.push(Bookmark {
                        name: attr(e, "name").unwrap_or_default(),
                        id: attr(e, "id").unwrap_or_default(),
                        text: String::new(),
                    });
                    Kind::Other
                }
                "bookmarkEnd" => {
                    let id = attr(e, "id").unwrap_or_default();
                    let all = &self.scan.bookmarks;
                    self.bookmarks.retain(|&b| all[b].id != id);
                    Kind::Other
                }
                "tab" | "br" | "cr" if in_run => {
                    self.visible(if local == "tab" { '\t' } else { '\n' }, None);
                    self.mark(format!("<w:{local}>"), empty, in_run)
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
        let Some((_, kind)) = self.elems.pop() else {
            return;
        };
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

    fn fld_char(&mut self, e: &BytesStart) {
        let Some(&run) = self.runs.last() else {
            return;
        };
        let para = self.paras.last().copied();
        match attr(e, "fldCharType").as_deref() {
            Some("begin") => {
                let mut raw = RawField::new(self.scan.runs[run].span.start, para);
                (raw.begin, raw.end) = (run, run);
                self.open.push(OpenField {
                    raw,
                    complex: true,
                    in_result: false,
                    last_para: None,
                });
            }
            Some("separate") => {
                let top = self.open.last_mut();
                if let Some(f) = top.filter(|f| f.complex && !f.in_result) {
                    f.in_result = true;
                    f.raw.sep = Some(run);
                }
            }
            Some("end") => {
                if let Some(f) = self.open.pop_if(|f| f.complex) {
                    let mut raw = f.raw;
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
        self.scan.fields.push(raw);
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
            Event::Text(_) => chars.extend(xml[span.clone()].char_indices().map(|(i, c)| {
                let at = span.start + i;
                (c, Some(at..at + c.len_utf8()))
            })),
            Event::CData(_) => {
                // CDATA text is read but never replaced
                if text {
                    self.end_mark("<![CDATA[");
                }
                chars.extend(xml[span.start + 9..span.end - 3].chars().map(|c| (c, None)));
            }
            _ => {}
        }
        for (c, raw) in chars {
            if text {
                self.visible(c, raw);
            } else if let Some(f) = self.open.last_mut().filter(|f| !f.in_result) {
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
    fn new(at: usize, start_para: Option<usize>) -> Self {
        RawField {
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

/// Every field of the main part and of each header and footer part, story by story.
pub(crate) fn parse_document_fields(
    package: &OpcPackage,
    main_part: &str,
    main_xml: &str,
    sections: &[SectionSetup],
) -> Result<Vec<FieldItem>, DocxError> {
    let mut items = Vec::new();
    for (part, root, prefix) in stories(package, main_part, sections) {
        let scan = if part == main_part {
            scan_story(&part, main_xml, root, prefix)?
        } else {
            scan_story(&part, &package.read_part_xml_utf8(&part)?, root, prefix)?
        };
        let path = |p: Option<usize>| p.map_or(prefix.to_string(), |i| scan.paras[i].path.clone());
        items.extend(scan.fields.iter().map(|f| FieldItem {
            story: part.clone(),
            start_path: path(f.start_para),
            end_path: path(f.end_para),
            kind: f.kind.clone(),
            raw_instr: f.instr.clone(),
            cached_result: f.result.clone(),
            is_simple: f.simple.is_some(),
        }));
    }
    Ok(items)
}

// ---- generated markup ----

/// Text escaped for an attribute value in double quotes.
pub(crate) fn esc_attr(s: &str) -> String {
    xml_escape_text(s).replace('"', "&quot;")
}

/// A run showing text with the given <w:rPr> source (or none); each line feed becomes a
/// <w:br/> and each tab a <w:tab/>.
pub(crate) fn run_xml(rpr: &str, text: &str) -> String {
    let text = text.replace("\r\n", "\n");
    let mut out = format!("<w:r>{rpr}");
    let mut rest = text.as_str();
    loop {
        let cut = rest.find(['\n', '\t']);
        let piece = &rest[..cut.unwrap_or(rest.len())];
        if !piece.is_empty() || text.is_empty() {
            out.push_str("<w:t xml:space=\"preserve\">");
            out.push_str(&xml_escape_text(piece));
            out.push_str("</w:t>");
        }
        let Some(at) = cut else {
            break;
        };
        out.push_str(if rest[at..].starts_with('\n') {
            "<w:br/>"
        } else {
            "<w:tab/>"
        });
        rest = &rest[at + 1..];
    }
    out + "</w:r>"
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
