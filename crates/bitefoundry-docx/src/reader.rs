//! WordprocessingML reader: resolves the main part through `_rels/.rels`, then reads styles, the
//! `<w:body>` tree (paragraphs, tables, revisions, bookmarks, comment anchors) and comments.

use crate::page_setup::children;
use crate::para_box::{ParaBox, Shd};
use crate::theme::Theme;
use crate::types::{
    BodyBlock, BorderSpec, CellBorders, CellVAlign, ChartSummary, CoreProperties, DocDefaults,
    DocOutline, DocStats, DocTarget, DocxError, GetContent, HeadingItem, InlineSegment, NoteKind,
    PageFieldKind, ParagraphAlign, ParagraphData, ParagraphIndent, ParagraphSpacing, RawImage,
    RevisionItem, RevisionKind, SectionSetup, StyleLink, StyleSummary, SymbolItem, TableCellData,
    TableData, TableRowData, TableWidth, VMerge, VertAlign,
};
use crate::DocxDocument;
use bitefoundry_opc::{parse_relationships, rels_path_for, resolve_rel_target, OpcPackage};
use quick_xml::events::attributes::Attribute;
use quick_xml::events::{BytesRef, BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver, ResolveResult};
use quick_xml::reader::NsReader;
use quick_xml::XmlVersion;
use std::collections::{HashMap, HashSet};
use std::fmt::Display;
use std::path::PathBuf;
use std::sync::{Arc, OnceLock};

pub(crate) const WML_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
pub(crate) const W14_NS: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
pub(crate) const MC_NS: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

pub(crate) fn load_document(
    package: OpcPackage,
    source_path: Option<PathBuf>,
) -> Result<DocxDocument, DocxError> {
    let main_part = related_part(&package, "", "/officeDocument")?.ok_or_else(|| {
        xml_err(
            &rels_path_for(""),
            "no internal officeDocument relationship",
        )
    })?;
    let styles = Arc::new(load_styles(&package, &main_part)?);
    let main_xml = package.read_part_xml_utf8(&main_part)?;
    let mut body = parse_body(
        &main_part,
        &main_xml,
        &styles,
        internal_targets(&package, &main_part)?,
        external_targets(&package, &main_part)?,
    )?;
    let comments = crate::comments::parse_comments_full(
        &package,
        &main_part,
        &main_xml,
        &body.range_start,
        &body.range_end,
        &body.ref_anchor,
    )?;

    let mut blocks = body.stack.pop().map(|b| b.1).unwrap_or_default();
    let num_table = crate::numbering::parse_numbering(&package, &main_part)?;
    crate::numbering::compute_list_markers(&mut blocks, &num_table, &body.raw_num_prs);
    crate::table_styles::resolve_table_styles(
        &package,
        &main_part,
        &main_xml,
        &mut blocks,
        &styles.theme,
    )?;
    let mut sections = crate::page_setup::parse_sections(&main_xml, &main_part)?;
    if sections.is_empty() {
        sections.push(SectionSetup::default());
    }
    let even_and_odd_headers = crate::page_setup::parse_even_and_odd_headers(&package, &main_part)?;
    crate::headers_footers::load_headers_footers(&package, &main_part, &styles, &mut sections)?;
    let (fields, mut bookmarks) =
        crate::fields::parse_document_fields(&package, &main_part, &main_xml, &sections)?;
    let notes =
        crate::notes::load_notes(&package, &main_part, &styles, &mut blocks, &mut bookmarks)?;
    let default_tab_stop = crate::para_box::default_tab_stop(&package, &main_part)?;
    // quick-xml drops a leading BOM silently; controls are read from the text after it
    let body_xml = &main_xml[bitefoundry_opc::strip_utf8_bom(main_xml.as_bytes()).1..];
    let sdts = crate::sdt::controls(body_xml, &main_part)?;
    let leading_checkboxes = sdts
        .iter()
        .enumerate()
        .filter_map(|(i, sdt)| {
            let path = sdt.target.strip_suffix("/sdt[1]")?;
            Some((body.leading_checkboxes.take(path)?, i))
        })
        .collect();
    let watermark = crate::watermark::first(&sections);
    let no_column_balance = crate::page_setup::parse_compat(&package, &main_part, &mut sections)?;
    let (floating_anchors, textboxes) =
        crate::floating::parse_floating_and_textboxes(&package, &main_part, &main_xml)?;
    let equations = crate::math::equations(body_xml, &main_part)?;
    let charts = body.charts.into_iter();
    let charts = charts.map(|(c, part)| crate::charts::summary(&package, part.as_deref(), c));
    let charts = charts.collect();
    let (mut headings, mut paragraph_count) = (Vec::new(), 0);
    visit(&blocks, &mut |p| {
        paragraph_count += 1;
        if let Some(level) = p.heading_level {
            let (path, style, text) = (p.path.clone(), p.style.clone(), p.text.clone());
            headings.push(HeadingItem {
                path,
                level,
                style,
                text,
            });
        }
    });
    let count = |table: bool| {
        let is_table = |b: &BodyBlock| matches!(b, BodyBlock::Table(_));
        blocks.iter().filter(|b| is_table(b) == table).count()
    };
    let outline = DocOutline {
        headings,
        paragraph_count,
        body_paragraph_count: count(false),
        table_count: count(true),
        revision_count: body.revisions.len(),
        comment_count: comments.len(),
        digitally_signed: package.is_digitally_signed()?.is_some(),
        protection: crate::protection::parse_protection(&package, &main_part)?,
    };
    Ok(DocxDocument {
        package,
        source_path,
        main_part,
        outline,
        blocks,
        revisions: body.revisions,
        comments,
        page_background: body.page_background,
        sections,
        even_and_odd_headers,
        default_tab_stop,
        notes,
        styles: styles.summaries(),
        char_styles: styles.char_summaries(),
        doc_defaults: styles.doc_defaults(),
        fields,
        bookmarks,
        sdts,
        leading_checkboxes,
        watermark,
        no_column_balance,
        column_breaks: body.column_breaks,
        floating_anchors,
        textboxes,
        equations,
        symbols: body.symbols,
        charts,
        parsed_styles: styles,
        base_max_ids: OnceLock::new(),
    })
}

/// Reads the headers and footers of `doc` again once only the header and footer parts `changed`
/// picks were rewritten: their blocks and table formats, the watermark, and the fields and
/// bookmarks of those parts. Everything else stays as `doc` has it.
pub(crate) fn reload_headers_footers(
    doc: &mut DocxDocument,
    changed: impl Fn(&str) -> bool,
) -> Result<(), DocxError> {
    for section in &mut doc.sections {
        for hf in section
            .header_refs
            .iter_mut()
            .chain(&mut section.footer_refs)
        {
            hf.blocks.clear();
            hf.table_formats.clear();
            hf.watermark = None;
        }
    }
    let (package, main_part) = (&doc.package, doc.main_part.as_str());
    crate::headers_footers::load_headers_footers(
        package,
        main_part,
        &doc.parsed_styles,
        &mut doc.sections,
    )?;
    doc.watermark = crate::watermark::first(&doc.sections);
    (doc.fields, doc.bookmarks) = crate::fields::reparse_stories(doc, changed)?;
    Ok(())
}

/// The styles part related to `main_part` (no styles when there is none), read against the
/// document's theme.
pub(crate) fn load_styles(package: &OpcPackage, main_part: &str) -> Result<Styles, DocxError> {
    let theme = crate::theme::load(package, main_part)?;
    match related_part(package, main_part, "/styles")? {
        Some(part) => parse_styles(&part, &package.read_part_xml_utf8(&part)?, theme),
        None => Ok(Styles {
            theme,
            ..Styles::default()
        }),
    }
}

pub(crate) fn get_target(
    blocks: &[BodyBlock],
    target: &DocTarget,
) -> Result<GetContent, DocxError> {
    if *target == DocTarget::Body {
        let blocks = blocks.to_vec();
        return Ok(GetContent::Body { blocks });
    }
    let path = target.to_path_string();
    find(blocks, &path).ok_or(DocxError::TargetNotFound(path))
}

fn find(blocks: &[BodyBlock], path: &str) -> Option<GetContent> {
    for block in blocks {
        match block {
            BodyBlock::Paragraph(p) if p.path == path => {
                return Some(GetContent::Paragraph(p.clone()))
            }
            BodyBlock::Table(t) if t.path == path => return Some(GetContent::Table(t.clone())),
            BodyBlock::Table(t) if path.starts_with(&format!("{}/", t.path)) => {
                for cell in t.rows.iter().flat_map(|r| &r.cells) {
                    if cell.path == path {
                        return Some(GetContent::Cell(cell.clone()));
                    }
                    if let Some(found) = find(&cell.blocks, path) {
                        return Some(found);
                    }
                }
            }
            _ => {}
        }
    }
    None
}

pub(crate) fn compute_stats(blocks: &[BodyBlock]) -> DocStats {
    let mut stats = DocStats::default();
    fn walk(blocks: &[BodyBlock], stats: &mut DocStats) {
        for block in blocks {
            match block {
                BodyBlock::Paragraph(p) => {
                    stats.paragraphs += 1;
                    stats.words += p.text.split_whitespace().count();
                    for ch in p.text.chars() {
                        stats.chars_with_spaces += 1;
                        if !ch.is_whitespace() {
                            stats.chars_without_spaces += 1;
                        }
                        if matches!(ch as u32, 0xAC00..=0xD7A3 | 0x3131..=0x318E | 0x1100..=0x11FF)
                        {
                            stats.hangul_chars += 1;
                        }
                    }
                }
                BodyBlock::Table(t) => {
                    stats.tables += 1;
                    for row in &t.rows {
                        for cell in &row.cells {
                            walk(&cell.blocks, stats);
                        }
                    }
                }
            }
        }
    }
    walk(blocks, &mut stats);
    stats
}

pub(crate) fn visit(blocks: &[BodyBlock], f: &mut impl FnMut(&ParagraphData)) {
    for block in blocks {
        match block {
            BodyBlock::Paragraph(p) => f(p),
            BodyBlock::Table(t) => t
                .rows
                .iter()
                .flat_map(|r| &r.cells)
                .for_each(|c| visit(&c.blocks, f)),
        }
    }
}

/// The internal relationship of `source` whose type ends with `type_suffix`, resolved to a part.
pub(crate) fn related_part(
    package: &OpcPackage,
    source: &str,
    type_suffix: &str,
) -> Result<Option<String>, DocxError> {
    // part names compare case-insensitively: a package may store `_RELS/.RELS`
    let Some(rels_part) = package.find_part_ci(&rels_path_for(source)) else {
        return Ok(None);
    };
    let rels = parse_relationships(rels_part, &package.read_part(rels_part)?)?;
    let external = |mode: &Option<String>| {
        mode.as_deref()
            .is_some_and(|m| m.eq_ignore_ascii_case("External"))
    };
    let rel = rels
        .iter()
        .find(|r| r.rel_type.ends_with(type_suffix) && !external(&r.target_mode));
    Ok(rel
        .map(|r| resolve_rel_target(source, &r.target))
        .transpose()?)
}

/// The core properties part the package root relates to; the default when it relates to none.
pub(crate) fn core_properties(package: &OpcPackage) -> Result<CoreProperties, DocxError> {
    let mut props = CoreProperties::default();
    let Some(part) = related_part(package, "", "/metadata/core-properties")? else {
        return Ok(props);
    };
    let xml = package.read_part_xml_utf8(&part)?;
    let mut reader = xml_reader(&xml[bitefoundry_opc::strip_utf8_bom(xml.as_bytes()).1..]);
    let mut text = String::new();
    loop {
        match next(&mut reader, &part)?.1 {
            Event::Start(_) => text.clear(),
            Event::Text(t) => text.push_str(&t.xml10_content()),
            Event::CData(t) => text.push_str(&t.xml10_content()),
            Event::GeneralRef(r) => text.push(decode_ref(&r, &part)?),
            Event::End(e) => {
                let value = Some(text.trim().to_string()).filter(|v| !v.is_empty());
                match e.local_name().as_ref() {
                    "title" => props.title = value,
                    "creator" => props.creator = value,
                    "subject" => props.subject = value,
                    "description" => props.description = value,
                    "keywords" => props.keywords = value,
                    "lastModifiedBy" => props.last_modified_by = value,
                    "category" => props.category = value,
                    "contentStatus" => props.content_status = value,
                    "created" => props.created = value,
                    "modified" => props.modified = value,
                    "revision" => props.revision = value,
                    _ => {}
                }
                text.clear();
            }
            Event::Eof => return Ok(props),
            _ => {}
        }
    }
}

/// Relationship id to part for every internal relationship of `source`.
pub(crate) fn internal_targets(
    package: &OpcPackage,
    source: &str,
) -> Result<HashMap<String, String>, DocxError> {
    let rels_part = rels_path_for(source);
    if !package.has_part(&rels_part) {
        return Ok(HashMap::new());
    }
    let rels = parse_relationships(&rels_part, &package.read_part(&rels_part)?)?;
    let internal = rels.into_iter().filter(|r| {
        !r.target_mode
            .as_deref()
            .is_some_and(|m| m.eq_ignore_ascii_case("External"))
    });
    Ok(internal
        .filter_map(|r| Some((r.id, resolve_rel_target(source, &r.target).ok()?)))
        .collect())
}

/// Relationship id to raw target URL/path for every external relationship of `source`.
fn external_targets(
    package: &OpcPackage,
    source: &str,
) -> Result<HashMap<String, String>, DocxError> {
    let rels_part = rels_path_for(source);
    if !package.has_part(&rels_part) {
        return Ok(HashMap::new());
    }
    let rels = parse_relationships(&rels_part, &package.read_part(&rels_part)?)?;
    Ok(rels
        .into_iter()
        .filter(|r| {
            r.target_mode
                .as_deref()
                .is_some_and(|m| m.eq_ignore_ascii_case("External"))
        })
        .map(|r| (r.id, r.target))
        .collect())
}

// ---- shared XML helpers (also used by `fill`) ----

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Ns {
    W,
    W14,
    Mc,
    Other,
}

pub(crate) fn xml_reader(xml: &str) -> NsReader<&[u8]> {
    let mut reader = NsReader::from_str(xml);
    reader.config_mut().trim_text(false);
    reader.config_mut().expand_empty_elements = false;
    reader
}

/// Next event with its element namespace reduced to [`Ns`].
pub(crate) fn next<'i>(
    reader: &mut NsReader<&'i [u8]>,
    part: &str,
) -> Result<(Ns, Event<'i>), DocxError> {
    let (ns, event) = reader.read_resolved_event().map_err(|e| xml_err(part, e))?;
    let ns = match ns {
        ResolveResult::Bound(Namespace(WML_NS)) => Ns::W,
        ResolveResult::Bound(Namespace(W14_NS)) => Ns::W14,
        ResolveResult::Bound(Namespace(MC_NS)) => Ns::Mc,
        _ => Ns::Other,
    };
    Ok((ns, event))
}

/// Unescaped value of the attribute with local name `local`.
pub(crate) fn attr(e: &BytesStart, local: &str) -> Option<String> {
    let found = e
        .attributes()
        .flatten()
        .find(|a| a.key.local_name().as_ref() == local)?;
    Some(
        found
            .normalized_value(XmlVersion::Implicit1_0)
            .ok()?
            .into_owned(),
    )
}

/// The `id` of `e` that `names` puts in the WordprocessingML namespace.
pub(crate) fn wml_id<'a>(names: &NamespaceResolver, e: &'a BytesStart) -> Option<Attribute<'a>> {
    e.attributes().flatten().find(|a| {
        let (ns, name) = names.resolve_attribute(a.key);
        ns == ResolveResult::Bound(Namespace(WML_NS)) && name.as_ref() == "id"
    })
}

/// The character an `&...;` reference stands for (OOXML forbids DTDs, so only the predefined ones).
pub(crate) fn decode_ref(r: &BytesRef, part: &str) -> Result<char, DocxError> {
    let named = match &**r {
        "amp" => Some('&'),
        "lt" => Some('<'),
        "gt" => Some('>'),
        "quot" => Some('"'),
        "apos" => Some('\''),
        _ => r.resolve_char_ref().ok().flatten(),
    };
    named.ok_or_else(|| xml_err(part, format!("unknown entity reference &{};", &**r)))
}

pub(crate) fn xml_err(part: &str, message: impl Display) -> DocxError {
    let (part, message) = (part.to_string(), message.to_string());
    DocxError::Xml { part, message }
}

/// Structural change reported by [`Tracker`].
pub(crate) enum Mark {
    None,
    Para(String),
    ParaEnd,
    Table(String),
    TableEnd,
    Row,
    Cell(String),
    CellEnd,
}

/// Follows `root_container -> p | tbl -> tr -> tc -> p | tbl`, counting only direct same-kind
/// children, so paragraphs nested in text boxes, `mc:AlternateContent` or drawings never count.
/// A block-level `<w:sdt>` of the root container or of a cell is transparent: the blocks of its
/// `<w:sdtContent>` count as the container's own. Controls around rows or cells stay opaque.
pub(crate) struct Tracker {
    pub(crate) depth: usize,
    frames: Vec<Frame>,
    para: Option<usize>,
    root_container: &'static str,
    root_prefix: &'static str,
}

impl Default for Tracker {
    fn default() -> Self {
        Self::for_root("body", "/body")
    }
}

struct Frame {
    kind: &'static str,
    depth: usize,
    path: String,
    counts: [usize; 4],
    /// open block-level `<w:sdt>` of a body or cell: its depth and that of its open content
    sdts: Vec<(usize, Option<usize>)>,
}

impl Tracker {
    pub(crate) fn for_root(root_container: &'static str, root_prefix: &'static str) -> Self {
        Self {
            depth: 0,
            frames: Vec::new(),
            para: None,
            root_container,
            root_prefix,
        }
    }

    /// Call for every start (and empty) element.
    pub(crate) fn open(&mut self, ns: Ns, local: &str) -> Mark {
        self.depth += 1;
        let depth = self.depth;
        if ns != Ns::W {
            return Mark::None;
        }
        let Some(top) = self.frames.last_mut() else {
            if local == self.root_container {
                self.push("body", depth, self.root_prefix.into());
            }
            return Mark::None;
        };
        if let Some(sdt) = top.sdts.last_mut().filter(|s| s.0 + 1 == depth) {
            if local == "sdtContent" {
                sdt.1 = Some(depth);
            }
            return Mark::None;
        }
        // the element whose children are the container's blocks
        let host = top.sdts.last().map_or(Some(top.depth), |s| s.1);
        let slot = match (top.kind, local) {
            _ if host.is_none_or(|d| d + 1 != depth) => return Mark::None,
            ("body" | "tc", "sdt") if self.para.is_none() => {
                top.sdts.push((depth, None));
                return Mark::None;
            }
            ("body" | "tc", "p") => 0,
            ("body" | "tc", "tbl") => 1,
            ("tbl", "tr") => 2,
            ("tr", "tc") => 3,
            _ => return Mark::None,
        };
        top.counts[slot] += 1;
        let path = format!("{}/{local}[{}]", top.path, top.counts[slot]);
        match slot {
            0 => {
                self.para = Some(depth);
                Mark::Para(path)
            }
            1 => {
                self.push("tbl", depth, path.clone());
                Mark::Table(path)
            }
            2 => {
                self.push("tr", depth, path);
                Mark::Row
            }
            _ => {
                self.push("tc", depth, path.clone());
                Mark::Cell(path)
            }
        }
    }

    /// Call for every end element, and right after `open` for an empty element.
    pub(crate) fn close(&mut self) -> Mark {
        let depth = self.depth;
        self.depth -= 1;
        if self.para == Some(depth) {
            self.para = None;
            return Mark::ParaEnd;
        }
        if let Some(top) = self.frames.last_mut() {
            if top.sdts.pop_if(|s| s.0 == depth).is_some() {
                return Mark::None;
            }
            if let Some(sdt) = top.sdts.last_mut().filter(|s| s.1 == Some(depth)) {
                sdt.1 = None;
            }
        }
        match self.frames.pop_if(|f| f.depth == depth).map(|f| f.kind) {
            Some("tbl") => Mark::TableEnd,
            Some("tc") => Mark::CellEnd,
            _ => Mark::None,
        }
    }

    /// Path of the innermost open container, table, row or cell when it was opened at `depth`.
    fn path_at(&self, depth: usize) -> Option<&str> {
        let top = self.frames.last().filter(|f| f.depth == depth);
        top.map(|f| f.path.as_str())
    }

    /// Whether the innermost open table, row or cell is a `kind` opened at `depth`.
    fn top_is(&self, kind: &str, depth: usize) -> bool {
        self.frames
            .last()
            .is_some_and(|f| f.kind == kind && f.depth == depth)
    }

    fn push(&mut self, kind: &'static str, depth: usize, path: String) {
        let (counts, sdts) = ([0; 4], Vec::new());
        self.frames.push(Frame {
            kind,
            depth,
            path,
            counts,
            sdts,
        });
    }
}

// ---- styles ----

/// Run formatting as written in one `<w:rPr>`; `None` means "inherit".
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct RunProps {
    /// `w:ascii` / `w:hAnsi`, then `w:eastAsia`
    pub(crate) fonts: [Option<String>; 2],
    hangul_font: Option<String>,
    /// `w:ascii` and `w:hAnsi`, each on its own and without their themes
    faces: [Option<String>; 2],
    pub(crate) size: Option<u16>,
    /// `<w:szCs>`
    size_cs: Option<u16>,
    /// 6-digit uppercase hex; `""` is an explicit `auto`
    color: Option<String>,
    /// bold, italic, underline, strike, caps, small caps ([`FLAGS`])
    flags: [Option<bool>; 6],
    /// an `ST_HighlightColor` name; `""` is an explicit `none`
    highlight: Option<String>,
    pub(crate) vert_align: Option<VertAlign>,
    /// `<w:rStyle>`: the character style of a run
    pub(crate) char_style: Option<String>,
    /// `<w:dstrike>`, which is not the strike of `flags`
    pub(crate) dstrike: Option<bool>,
    /// `w:val` of `<w:u>` (`single` when it has none)
    pub(crate) underline: Option<String>,
    /// `<w:spacing w:val>`: character spacing in twips
    pub(crate) spacing: Option<i32>,
    /// `w:asciiTheme` / `w:hAnsiTheme`, then `w:eastAsiaTheme`, until [`RunProps::themed`]
    theme_fonts: [Option<String>; 2],
    /// `w:themeColor` with its `w:themeTint` and `w:themeShade`, until [`RunProps::themed`]
    theme_color: Option<(String, Option<u8>, Option<u8>)>,
    /// `<w:shd>`: the background fill of a run, its theme fill looked up by [`RunProps::themed`]
    shd: Option<Shd>,
}

/// The on/off elements of `RunProps::flags`, in its order.
const FLAGS: [&str; 6] = ["b", "i", "u", "strike", "caps", "smallCaps"];

/// Bold, italic, strike, caps and small caps in `RunProps::flags`: the toggle properties
/// (underline is not one).
const TOGGLES: [usize; 5] = [0, 1, 3, 4, 5];

/// The `ST_HighlightColor` values other than `none`.
pub(crate) const HIGHLIGHTS: [&str; 16] = [
    "yellow",
    "green",
    "cyan",
    "magenta",
    "blue",
    "red",
    "darkBlue",
    "darkCyan",
    "darkGreen",
    "darkMagenta",
    "darkRed",
    "darkYellow",
    "darkGray",
    "lightGray",
    "black",
    "white",
];

/// `RRGGBB` (uppercase) from `rrggbb` or `#rrggbb`.
pub(crate) fn hex_color(v: &str) -> Option<String> {
    let v = v.strip_prefix('#').unwrap_or(v);
    (v.len() == 6 && v.bytes().all(|b| b.is_ascii_hexdigit())).then(|| v.to_ascii_uppercase())
}

fn is_cjk(c: char) -> bool {
    matches!(
        c as u32,
        0x1100..=0x11FF | 0x2E80..=0x9FFF | 0xAC00..=0xD7AF | 0xF900..=0xFAFF | 0xFF00..=0xFFEF
    )
}

impl RunProps {
    /// Reads the direct children of an `<w:rPr>` but those named in `foreign`, which are of
    /// another namespace.
    pub(crate) fn read(rpr: &str, foreign: &[String]) -> Result<RunProps, DocxError> {
        let (mut reader, mut props, mut depth) = (xml_reader(rpr), RunProps::default(), 0usize);
        loop {
            let event = next(&mut reader, "")?.1;
            depth -= usize::from(matches!(event, Event::End(_)));
            match &event {
                Event::Start(e) | Event::Empty(e)
                    if depth == 1 && !foreign.iter().any(|name| name == e.name().as_ref()) =>
                {
                    props.apply(e.local_name().as_ref(), e)
                }
                Event::Eof => return Ok(props),
                _ => {}
            }
            depth += usize::from(matches!(event, Event::Start(_)));
        }
    }

    /// Reads one direct child of `<w:rPr>`.
    pub(crate) fn apply(&mut self, local: &str, e: &BytesStart) {
        match local {
            "rFonts" => {
                let latin = attr(e, "ascii").or_else(|| attr(e, "hAnsi"));
                for (slot, font) in self.fonts.iter_mut().zip([latin, attr(e, "eastAsia")]) {
                    *slot = font.or(slot.take());
                }
                let latin = attr(e, "asciiTheme").or_else(|| attr(e, "hAnsiTheme"));
                let themed = [latin, attr(e, "eastAsiaTheme")];
                for (slot, font) in self.theme_fonts.iter_mut().zip(themed) {
                    *slot = font.or(slot.take());
                }
                for (slot, name) in self.faces.iter_mut().zip(["ascii", "hAnsi"]) {
                    *slot = attr(e, name).or(slot.take());
                }
            }
            "rStyle" => self.char_style = attr(e, "val"),
            "sz" => self.size = attr(e, "val").and_then(|v| v.parse().ok()).or(self.size),
            "szCs" => self.size_cs = attr(e, "val").and_then(|v| v.parse().ok()).or(self.size_cs),
            "color" => {
                self.color = attr(e, "val").map(|v| hex_color(&v).unwrap_or_default());
                let byte = |a: &str| attr(e, a).and_then(|v| u8::from_str_radix(&v, 16).ok());
                let themed = attr(e, "themeColor");
                self.theme_color = themed.map(|c| (c, byte("themeTint"), byte("themeShade")));
            }
            "b" | "i" | "u" | "strike" | "dstrike" | "caps" | "smallCaps" => {
                let off = |v: &String| matches!(v.as_str(), "0" | "false" | "off" | "none");
                let val = attr(e, "val");
                let on = Some(val.as_ref().is_none_or(|v| !off(v)));
                match FLAGS.iter().position(|n| *n == local) {
                    Some(slot) => self.flags[slot] = on,
                    None => self.dstrike = on,
                }
                if local == "u" {
                    self.underline = val.or_else(|| Some("single".to_string()));
                }
            }
            "spacing" => self.spacing = attr(e, "val").and_then(|v| v.parse().ok()),
            "highlight" => match attr(e, "val") {
                Some(v) if v == "none" => self.highlight = Some(String::new()),
                Some(v) if HIGHLIGHTS.contains(&v.as_str()) => self.highlight = Some(v),
                _ => {}
            },
            "vertAlign" => match attr(e, "val").as_deref() {
                Some("superscript") => self.vert_align = Some(VertAlign::Superscript),
                Some("subscript") => self.vert_align = Some(VertAlign::Subscript),
                Some("baseline") => self.vert_align = Some(VertAlign::Baseline),
                _ => {}
            },
            "shd" => self.shd = Some(Shd::read(e)),
            _ => {}
        }
    }

    /// `self` with its theme fonts and theme colour looked up in `theme`. A theme font wins over
    /// the plain one written next to it; a theme colour that cannot be resolved leaves the
    /// cached hex value in place.
    fn themed(mut self, theme: &Theme) -> RunProps {
        if self.fonts[1].is_none() {
            self.hangul_font = self.theme_fonts[1]
                .as_deref()
                .and_then(|n| theme.hangul_font(n));
        }
        for (slot, name) in self.fonts.iter_mut().zip(&mut self.theme_fonts) {
            *slot = name.take().and_then(|n| theme.font(&n)).or(slot.take());
        }
        if let Some((name, tint, shade)) = self.theme_color.take() {
            self.color = theme.color(&name, tint, shade).or(self.color);
        }
        if let Some(shd) = self.shd.as_mut() {
            shd.resolve(theme);
        }
        self
    }

    /// `self` with everything it leaves unset taken from `base`.
    pub(crate) fn or(mut self, base: &RunProps) -> RunProps {
        if self.fonts[1].is_none() && self.hangul_font.is_none() {
            self.hangul_font.clone_from(&base.hangul_font);
        }
        for (slot, font) in self.fonts.iter_mut().zip(&base.fonts) {
            *slot = slot.take().or_else(|| font.clone());
        }
        for (slot, face) in self.faces.iter_mut().zip(&base.faces) {
            *slot = slot.take().or_else(|| face.clone());
        }
        self.size = self.size.or(base.size);
        self.size_cs = self.size_cs.or(base.size_cs);
        self.color = self.color.or_else(|| base.color.clone());
        for (flag, inherited) in self.flags.iter_mut().zip(base.flags) {
            *flag = flag.or(inherited);
        }
        self.highlight = self.highlight.or_else(|| base.highlight.clone());
        self.dstrike = self.dstrike.or(base.dstrike);
        self.underline = self.underline.or_else(|| base.underline.clone());
        self.spacing = self.spacing.or(base.spacing);
        self.vert_align = self.vert_align.or(base.vert_align);
        self.shd = self.shd.or_else(|| base.shd.clone());
        self
    }

    /// bold (0), italic (1), underline (2), strike (3), caps (4), small caps (5)
    pub(crate) fn flag(&self, i: usize) -> bool {
        self.flags[i] == Some(true)
    }

    pub(crate) fn color(&self) -> Option<&str> {
        self.color.as_deref().filter(|c| !c.is_empty())
    }

    pub(crate) fn highlight(&self) -> Option<&str> {
        self.highlight.as_deref().filter(|h| !h.is_empty())
    }

    /// The run's background fill, `RRGGBB`.
    pub(crate) fn shading(&self) -> Option<&str> {
        self.shd.as_ref().and_then(Shd::fill)
    }

    /// Keep both faces for mixed text and the East Asian display name for pure CJK.
    fn font_for(&self, text: &str) -> (Option<String>, Option<String>) {
        let [latin, east] = &self.fonts;
        let hangul =
            |c: char| matches!(c as u32, 0x1100..=0x11FF | 0x3130..=0x318F | 0xAC00..=0xD7AF);
        let east = self
            .hangul_font
            .as_ref()
            .filter(|_| text.chars().any(hangul))
            .or(east.as_ref());
        let pure_east =
            text.chars().any(is_cjk) && !text.chars().any(|c| !is_cjk(c) && c.is_alphanumeric());
        if pure_east {
            return (east.or(latin.as_ref()).cloned(), None);
        }
        let font = latin.as_ref().or(east);
        (font.cloned(), east.filter(|e| Some(*e) != font).cloned())
    }
}

/// Paragraph spacing and indentation as written in one `<w:pPr>`; a `None` field inherits.
#[derive(Default)]
struct ParaFmt {
    before_lines: Option<i32>,
    after_lines: Option<i32>,
    contextual_spacing: Option<bool>,
    snap_to_grid: Option<bool>,
    spacing: ParagraphSpacing,
    indent: ParagraphIndent,
    align: Option<ParagraphAlign>,
    page_break: Option<bool>,
    keep_next: Option<bool>,
    keep_lines: Option<bool>,
    widow_control: Option<bool>,
    /// tab stops, borders and shading
    boxes: ParaBox,
}

impl ParaFmt {
    /// Reads one direct child of `<w:pPr>`.
    fn apply(&mut self, local: &str, e: &BytesStart) {
        fn num<T: std::str::FromStr>(e: &BytesStart, name: &str) -> Option<T> {
            attr(e, name)?.parse().ok()
        }
        match local {
            "spacing" => {
                self.before_lines = num(e, "beforeLines");
                self.after_lines = num(e, "afterLines");
                self.spacing = ParagraphSpacing {
                    before_twips: num(e, "before"),
                    after_twips: num(e, "after"),
                    line: num(e, "line"),
                    line_rule: attr(e, "lineRule"),
                }
            }
            "ind" => {
                self.indent = ParagraphIndent {
                    left_twips: num(e, "left").or_else(|| num(e, "start")),
                    right_twips: num(e, "right").or_else(|| num(e, "end")),
                    first_line_twips: num(e, "firstLine"),
                    hanging_twips: num(e, "hanging"),
                }
            }
            "jc" => {
                self.align = Some(match attr(e, "val").as_deref() {
                    Some("center") => ParagraphAlign::Center,
                    Some("right" | "end") => ParagraphAlign::Right,
                    Some("both" | "distribute") => ParagraphAlign::Justify,
                    _ => ParagraphAlign::Left,
                })
            }
            "pageBreakBefore" | "keepNext" | "keepLines" | "widowControl" | "contextualSpacing"
            | "snapToGrid" => {
                let off = |v: String| matches!(v.as_str(), "0" | "false" | "off");
                let on = Some(attr(e, "val").is_none_or(|v| !off(v)));
                match local {
                    "contextualSpacing" => self.contextual_spacing = on,
                    "snapToGrid" => self.snap_to_grid = on,
                    "keepNext" => self.keep_next = on,
                    "keepLines" => self.keep_lines = on,
                    "widowControl" => self.widow_control = on,
                    _ => self.page_break = on,
                }
            }
            _ => {}
        }
    }

    /// `self` with everything it leaves unset taken from `base`.
    fn or(mut self, base: &ParaFmt) -> ParaFmt {
        let (s, b) = (&mut self.spacing, &base.spacing);
        s.before_twips = s.before_twips.or(b.before_twips);
        s.after_twips = s.after_twips.or(b.after_twips);
        if s.line.is_none() {
            (s.line, s.line_rule) = (b.line, b.line_rule.clone());
        }
        self.before_lines = self.before_lines.or(base.before_lines);
        self.after_lines = self.after_lines.or(base.after_lines);
        self.contextual_spacing = self.contextual_spacing.or(base.contextual_spacing);
        self.snap_to_grid = self.snap_to_grid.or(base.snap_to_grid);
        let (i, b) = (&mut self.indent, &base.indent);
        i.left_twips = i.left_twips.or(b.left_twips);
        i.right_twips = i.right_twips.or(b.right_twips);
        // a first-line indent and a hanging indent replace each other
        if i.first_line_twips.is_none() && i.hanging_twips.is_none() {
            (i.first_line_twips, i.hanging_twips) = (b.first_line_twips, b.hanging_twips);
        }
        self.align = self.align.or(base.align);
        self.page_break = self.page_break.or(base.page_break);
        self.keep_next = self.keep_next.or(base.keep_next);
        self.keep_lines = self.keep_lines.or(base.keep_lines);
        self.widow_control = self.widow_control.or(base.widow_control);
        self.boxes = self.boxes.or(&base.boxes);
        self
    }
}

#[derive(Default)]
struct StyleDef {
    name: Option<String>,
    based_on: Option<String>,
    outline: Option<u8>,
    num_id: Option<i32>,
    ilvl: Option<u8>,
    rpr: RunProps,
    ppr: ParaFmt,
}

/// Every `<w:style>` of the styles part as it is written, in order.
pub(crate) fn style_links(
    package: &OpcPackage,
    main_part: &str,
) -> Result<Vec<StyleLink>, DocxError> {
    let found = related_part(package, main_part, "/styles")?;
    let Some(part) = found.filter(|p| package.has_part(p)) else {
        return Ok(Vec::new());
    };
    let whole = package.read_part_xml_utf8(&part)?;
    let xml = whole.trim_start_matches('\u{feff}');
    let mut out = Vec::new();
    for k in children(xml, &part)?.iter().filter(|k| k.name == "style") {
        let inner = children(&xml[k.range.clone()], &part)?;
        let val = |name: &str| {
            let kid = inner.iter().find(|k| k.name == name)?;
            kid.attr("val").map(str::to_string)
        };
        out.push(StyleLink {
            style_id: k.attr("styleId").unwrap_or_default().to_string(),
            name: val("name"),
            based_on: val("basedOn"),
            kind: k.attr("type").unwrap_or("paragraph").to_string(),
        });
    }
    Ok(out)
}

/// Paragraph and character styles by id, the `<w:docDefaults>` formatting, the default paragraph
/// style and the document's theme.
#[derive(Default)]
pub(crate) struct Styles {
    map: HashMap<String, StyleDef>,
    /// character styles by id
    chars: HashMap<String, StyleDef>,
    /// paragraph style ids, then character style ids, in the order the styles part defines them
    order: Vec<String>,
    char_order: Vec<String>,
    defaults: RunProps,
    para_defaults: ParaFmt,
    default_para: Option<String>,
    default_char: Option<String>,
    pub(crate) theme: Theme,
}

impl Styles {
    /// What the `basedOn` chain starting at `id` in `map` sets, the nearest style winning.
    fn chain_props(map: &HashMap<String, StyleDef>, id: Option<&str>) -> RunProps {
        let (mut seen, mut props, mut cur) = (HashSet::new(), RunProps::default(), id);
        while let Some(def) = cur.filter(|s| seen.insert(*s)).and_then(|s| map.get(s)) {
            props = props.or(&def.rpr);
            cur = def.based_on.as_deref();
        }
        props
    }

    /// Run formatting a paragraph of style `id` starts from: its `basedOn` chain, then
    /// `<w:docDefaults>`. A toggle property the document defaults turn on stays on.
    pub(crate) fn para_props(&self, id: Option<&str>) -> RunProps {
        let chain = Self::chain_props(&self.map, id.or(self.default_para.as_deref()));
        let mut props = chain.or(&self.defaults);
        for i in TOGGLES {
            if self.defaults.flag(i) {
                props.flags[i] = Some(true);
            }
        }
        props
    }

    /// The look of a run with direct formatting `direct` in a paragraph that starts from `base`
    /// ([`Self::para_props`]): direct formatting, then the run's character style chain, then
    /// `base`. Bold, italic and strike are toggle properties (ISO/IEC 29500-1 §17.7.3): a
    /// character style that sets one flips what the paragraph style gives, while direct
    /// formatting sets it outright.
    pub(crate) fn run_props(&self, direct: &RunProps, base: &RunProps) -> RunProps {
        let direct = direct.clone().themed(&self.theme);
        if direct.char_style.is_none() {
            return direct.or(base);
        }
        let chain = Self::chain_props(&self.chars, direct.char_style.as_deref());
        let mut props = direct.clone().or(&chain).or(base);
        for i in TOGGLES {
            if let (None, Some(set)) = (direct.flags[i], chain.flags[i]) {
                props.flags[i] = Some(self.defaults.flag(i) || base.flag(i) != set);
            }
        }
        props
    }

    /// Whether a run looks the same with the direct formatting `a` and `b`. `base` is `None` when
    /// more than the paragraph style may give it its look: then only what they write counts.
    pub(crate) fn same_look(&self, a: &RunProps, b: &RunProps, base: Option<&RunProps>) -> bool {
        let look = |direct: &RunProps| {
            let Some(base) = base else {
                return direct.clone().themed(&self.theme);
            };
            let mut now = self.run_props(direct, base);
            now.flags = now.flags.map(|on| on.or(Some(false)));
            now.underline.take_if(|line| line == "none");
            now.highlight.take_if(|mark| mark.is_empty());
            now
        };
        look(a) == look(b)
    }

    /// The look a run with direct formatting `direct` would have without it: its character style
    /// chain over `base` ([`Self::para_props`]), which is what direct formatting is written against.
    pub(crate) fn char_base(&self, direct: &RunProps, base: &RunProps) -> RunProps {
        let styled = RunProps {
            char_style: direct.char_style.clone(),
            ..RunProps::default()
        };
        self.run_props(&styled, base)
    }

    /// Whether the document has a character style of this id.
    pub(crate) fn has_char(&self, id: &str) -> bool {
        self.chars.contains_key(id)
    }

    /// What the style `id` itself writes in its `<w:rPr>`.
    pub(crate) fn own_rpr(&self, id: &str, character: bool) -> RunProps {
        let map = if character { &self.chars } else { &self.map };
        map.get(id).map(|d| d.rpr.clone()).unwrap_or_default()
    }

    /// Every character style in the order the styles part defines them, with the look of a run
    /// of that style in a paragraph of the default style.
    pub(crate) fn char_summaries(&self) -> Vec<StyleSummary> {
        let base = self.para_props(None);
        let summary = |id: &String| {
            let styled = RunProps {
                char_style: Some(id.clone()),
                ..RunProps::default()
            };
            let props = self.run_props(&styled, &base);
            let [latin, east] = &props.fonts;
            let name = self.chars.get(id).and_then(|d| d.name.clone());
            StyleSummary {
                id: id.clone(),
                name: name.unwrap_or_else(|| id.clone()),
                heading_level: None,
                font: latin.clone().or_else(|| east.clone()),
                font_size_half_pt: props.size,
                color: props.color().map(str::to_string),
                bold: props.flag(0),
                italic: props.flag(1),
                align: None,
                is_default: self.default_char.as_deref() == Some(id),
            }
        };
        self.char_order.iter().map(summary).collect()
    }

    /// What `<w:docDefaults>` sets.
    pub(crate) fn doc_defaults(&self) -> DocDefaults {
        let [latin, east] = self.defaults.fonts.clone();
        let spacing = self.para_defaults.spacing.clone();
        DocDefaults {
            font: latin,
            east_asia_font: east,
            font_size_half_pt: self.defaults.size,
            color: self.defaults.color().map(str::to_string),
            spacing: Some(spacing).filter(|s| *s != ParagraphSpacing::default()),
            align: self.para_defaults.align,
        }
    }

    /// Whether any style, of whatever type, has this id.
    pub(crate) fn has_id(&self, id: &str) -> bool {
        self.map.contains_key(id) || self.chars.contains_key(id)
    }

    /// The default paragraph style, when the styles part marks one.
    pub(crate) fn default_para(&self) -> Option<&str> {
        self.default_para.as_deref()
    }

    /// The id of the paragraph style called `wanted`: an exact `w:styleId`, else a style whose
    /// id or name is `wanted` apart from case and spaces (`Heading 1` finds a localized style
    /// named `heading 1`).
    pub(crate) fn para_style_id(&self, wanted: &str) -> Option<&str> {
        let fold = |s: &str| s.to_lowercase().replace(' ', "");
        let named = |id: &&String| {
            let name = self.map.get(*id).and_then(|d| d.name.as_deref());
            fold(id) == fold(wanted) || name.is_some_and(|n| fold(n) == fold(wanted))
        };
        let exact = self.order.iter().find(|id| *id == wanted);
        exact
            .or_else(|| self.order.iter().find(named))
            .map(String::as_str)
    }

    /// Every paragraph style in the order the styles part defines them, with what a paragraph
    /// of that style looks like.
    pub(crate) fn summaries(&self) -> Vec<StyleSummary> {
        let summary = |id: &String| {
            let props = self.para_props(Some(id));
            let [latin, east] = &props.fonts;
            StyleSummary {
                id: id.clone(),
                name: self
                    .map
                    .get(id)
                    .and_then(|d| d.name.clone())
                    .unwrap_or_else(|| id.clone()),
                heading_level: style_level(self, id),
                font: latin.clone().or_else(|| east.clone()),
                font_size_half_pt: props.size,
                color: props.color().map(str::to_string),
                bold: props.flag(0),
                italic: props.flag(1),
                align: self.para_fmt(ParaFmt::default(), Some(id)).align,
                is_default: self.default_para.as_deref() == Some(id),
            }
        };
        self.order.iter().map(summary).collect()
    }

    /// Spacing and indentation of a paragraph with direct formatting `fmt` and style `id`.
    fn para_fmt(&self, mut fmt: ParaFmt, id: Option<&str>) -> ParaFmt {
        let mut seen = HashSet::new();
        let mut cur = id.or(self.default_para.as_deref());
        while let Some(def) = cur
            .filter(|s| seen.insert(*s))
            .and_then(|s| self.map.get(s))
        {
            fmt = fmt.or(&def.ppr);
            cur = def.based_on.as_deref();
        }
        fmt = fmt.or(&self.para_defaults);
        let spacing = &mut fmt.spacing;
        spacing.line_rule = spacing
            .line
            .map(|_| spacing.line_rule.take().unwrap_or_else(|| "auto".into()));
        fmt
    }

    /// Numbering `(num_id, ilvl)` inherited from the paragraph style's `basedOn` chain.
    pub(crate) fn para_num_pr(&self, id: Option<&str>) -> Option<(i32, u8)> {
        let mut seen = HashSet::new();
        let mut cur = id.or(self.default_para.as_deref());
        let (mut num_id, mut ilvl) = (None, None);
        while let Some(def) = cur
            .filter(|s| seen.insert(*s))
            .and_then(|s| self.map.get(s))
        {
            num_id = num_id.or(def.num_id);
            ilvl = ilvl.or(def.ilvl);
            if num_id.is_some() {
                break;
            }
            cur = def.based_on.as_deref();
        }
        num_id
            .filter(|&id| id != 0)
            .map(|id| (id, ilvl.unwrap_or(0)))
    }
}

pub(crate) fn parse_styles(part: &str, xml: &str, theme: Theme) -> Result<Styles, DocxError> {
    let mut reader = xml_reader(xml);
    let mut styles = Styles {
        theme,
        ..Styles::default()
    };
    let mut current: Option<(String, StyleDef)> = None;
    let (mut in_defaults, mut in_rpr, mut in_ppr, mut in_num_pr) = (false, false, false, false);
    // the open style is a character style
    let mut in_char = false;
    // the open child of <w:pPr> whose own children are read: <w:tabs>, <w:pBdr>, else "pPr"
    let mut group = "pPr";
    loop {
        let (ns, event) = next(&mut reader, part)?;
        let start = matches!(event, Event::Start(_));
        match (ns, event) {
            (Ns::W, Event::Start(e) | Event::Empty(e)) => {
                let local = e.local_name();
                let local = local.as_ref();
                match local {
                    "docDefaults" => in_defaults = start,
                    "rPr" => in_rpr = start,
                    "pPr" => in_ppr = start,
                    "numPr" if in_ppr => in_num_pr = start,
                    "tabs" if in_ppr && start => group = "tabs",
                    "pBdr" if in_ppr && start => group = "pBdr",
                    "style" => {
                        let kind = attr(&e, "type");
                        let character = kind.as_deref() == Some("character");
                        let id = attr(&e, "styleId").unwrap_or_default();
                        in_char = character;
                        let default = attr(&e, "default").is_some_and(|v| v == "1" || v == "true");
                        if character {
                            if default {
                                styles.default_char = Some(id.clone());
                            }
                            current = Some((id, StyleDef::default()));
                        } else if kind.as_deref() == Some("paragraph") {
                            if default {
                                styles.default_para = Some(id.clone());
                            }
                            current = Some((id, StyleDef::default()));
                        }
                    }
                    _ => {}
                }
                let def = current.as_mut().map(|c| &mut c.1);
                if in_rpr {
                    let props = match def {
                        Some(def) => Some(&mut def.rpr),
                        None => in_defaults.then_some(&mut styles.defaults),
                    };
                    if let Some(props) = props {
                        props.apply(local, &e);
                    }
                } else if let Some(def) = def {
                    match local {
                        "name" => def.name = attr(&e, "val"),
                        "basedOn" => def.based_on = attr(&e, "val"),
                        "outlineLvl" => def.outline = attr(&e, "val").and_then(|v| v.parse().ok()),
                        "numId" if in_num_pr => {
                            def.num_id = attr(&e, "val").and_then(|v| v.parse().ok());
                        }
                        "ilvl" if in_num_pr => {
                            def.ilvl = attr(&e, "val").and_then(|v| v.parse().ok());
                        }
                        _ if in_ppr => {
                            def.ppr.apply(local, &e);
                            def.ppr.boxes.apply(group, local, &e, &styles.theme);
                        }
                        _ => {}
                    }
                } else if in_defaults && in_ppr {
                    styles.para_defaults.apply(local, &e);
                    let boxes = &mut styles.para_defaults.boxes;
                    boxes.apply(group, local, &e, &styles.theme);
                }
            }
            (Ns::W, Event::End(e)) => match e.local_name().as_ref() {
                "style" => {
                    if let Some((id, mut def)) = current.take() {
                        def.rpr = def.rpr.themed(&styles.theme);
                        if in_char {
                            if !styles.chars.contains_key(&id) {
                                styles.char_order.push(id.clone());
                            }
                            styles.chars.insert(id, def);
                        } else {
                            if !styles.map.contains_key(&id) {
                                styles.order.push(id.clone());
                            }
                            styles.map.insert(id, def);
                        }
                    }
                }
                "docDefaults" => in_defaults = false,
                "rPr" => in_rpr = false,
                "pPr" => {
                    in_ppr = false;
                    in_num_pr = false;
                }
                "numPr" => in_num_pr = false,
                "tabs" | "pBdr" => group = "pPr",
                _ => {}
            },
            (_, Event::Eof) => {
                styles.defaults = std::mem::take(&mut styles.defaults).themed(&styles.theme);
                return Ok(styles);
            }
            _ => {}
        }
    }
}

/// `outlineLvl` 0..=8 is heading level 1..=9; 9 (or anything else) is body text.
fn outline_level(n: u8) -> Option<u8> {
    (n <= 8).then_some(n + 1)
}

/// Outline level from the `basedOn` chain, else a `Heading1`..`Heading9` / `heading 1` id or name.
fn style_level(styles: &Styles, id: &str) -> Option<u8> {
    let (mut seen, mut cur) = (HashSet::new(), Some(id));
    while let Some(def) = cur
        .filter(|s| seen.insert(*s))
        .and_then(|s| styles.map.get(s))
    {
        if let Some(n) = def.outline {
            return outline_level(n);
        }
        cur = def.based_on.as_deref();
    }
    let name = styles.map.get(id).and_then(|d| d.name.as_deref());
    [Some(id), name].into_iter().flatten().find_map(|s| {
        let n: u8 = s
            .to_ascii_lowercase()
            .replace(' ', "")
            .strip_prefix("heading")?
            .parse()
            .ok()?;
        (1..=9).contains(&n).then_some(n)
    })
}

// ---- body ----

/// An open `<w:ins>` / `<w:del>` / `<w:moveFrom>` / `<w:moveTo>` inside a paragraph.
struct Wrap {
    depth: usize,
    deleted: bool,
    id: String,
    author: Option<String>,
    date: Option<String>,
    rev: Option<usize>,
}

impl Wrap {
    fn new(e: &BytesStart, depth: usize, deleted: bool) -> Self {
        let (id, author, date) = (
            attr(e, "id").unwrap_or_default(),
            attr(e, "author"),
            attr(e, "date"),
        );
        Wrap {
            depth,
            deleted,
            id,
            author,
            date,
            rev: None,
        }
    }

    fn item(&self, kind: RevisionKind, path: &str, text: &str) -> RevisionItem {
        let (id, author, date) = (self.id.clone(), self.author.clone(), self.date.clone());
        let (path, text) = (path.to_string(), text.to_string());
        RevisionItem {
            id,
            kind,
            author,
            date,
            path,
            text,
        }
    }
}

#[derive(Default)]
struct ComplexField {
    instr: String,
    in_result: bool,
    page_field: Option<PageFieldKind>,
}

struct Para {
    data: ParagraphData,
    outline: Option<u8>,
    /// direct spacing and indentation
    fmt: ParaFmt,
    /// direct `<w:pPr><w:numPr>` values
    direct_num_id: Option<i32>,
    direct_ilvl: Option<u8>,
    /// active `<w:hyperlink>` (depth, resolved URL or `#anchor`)
    hyperlink: Option<(usize, String)>,
    mark: Option<RunProps>,
    /// direct formatting of the current run
    run: RunProps,
    /// formatting inherited from the paragraph style, resolved at the first text run
    base: Option<RunProps>,
    wraps: Vec<Wrap>,
    /// open `<w:t>` / `<w:delText>`: depth, is `delText`, decoded text so far
    buf: Option<(usize, bool, String)>,
    /// `<w:drawing>` elements seen so far
    drawings: usize,
    /// depth of an active `<w:fldSimple>` that was recognized as a dynamic page field
    simple_page_field_depth: Option<usize>,
    /// open complex fields (`<w:fldChar begin>`..`separate`..`end`)
    fields: Vec<ComplexField>,
    /// depth of an active `<w:instrText>`
    in_instr_text: Option<usize>,
}

impl Para {
    fn new(path: String) -> Self {
        let data = ParagraphData {
            path,
            para_id: None,
            style: None,
            heading_level: None,
            align: ParagraphAlign::Left,
            para_mark_style: None,
            before_lines: None,
            after_lines: None,
            contextual_spacing: None,
            snap_to_grid: None,
            spacing: None,
            indent: None,
            list: None,
            tabs: Vec::new(),
            borders: None,
            shading: None,
            page_break_before: false,
            keep_next: false,
            keep_lines: false,
            widow_control: true,
            has_revisions: false,
            text: String::new(),
            segments: Vec::new(),
            bookmark_names: Vec::new(),
            comment_ids: Vec::new(),
        };
        Para {
            data,
            outline: None,
            fmt: ParaFmt::default(),
            direct_num_id: None,
            direct_ilvl: None,
            hyperlink: None,
            mark: None,
            run: RunProps::default(),
            base: None,
            wraps: Vec::new(),
            buf: None,
            drawings: 0,
            simple_page_field_depth: None,
            fields: Vec::new(),
            in_instr_text: None,
        }
    }

    fn deleted(&self) -> bool {
        self.wraps.iter().any(|w| w.deleted)
    }

    fn suppress_field_result(&self) -> bool {
        self.simple_page_field_depth.is_some()
            || self
                .fields
                .iter()
                .any(|f| f.in_result && f.page_field.is_some())
    }

    fn inline(&mut self, segment: InlineSegment, ch: char) {
        if !self.deleted() && !self.suppress_field_result() {
            self.data.text.push(ch);
            self.data.segments.push(segment);
        }
    }

    fn flush(&mut self, revisions: &mut [RevisionItem], styles: &Styles) {
        let Some((_, del_text, text)) = self.buf.take().filter(|b| !b.2.is_empty()) else {
            return;
        };
        if self.suppress_field_result() {
            return;
        }
        let deleted = del_text || self.deleted();
        let mut formatted = || {
            let style = self.data.style.as_deref();
            let base = self.base.get_or_insert_with(|| styles.para_props(style));
            let run = styles.run_props(&self.run, base);
            let (font, east_asia_font) = run.font_for(&text);
            (run, font, east_asia_font)
        };
        let segment = match self.wraps.last() {
            Some(w) => {
                if let Some(i) = w.rev {
                    revisions[i].text.push_str(&text);
                }
                let (id, author, date, text) =
                    (w.id.clone(), w.author.clone(), w.date.clone(), text.clone());
                if deleted {
                    InlineSegment::Deleted {
                        id,
                        author,
                        date,
                        text,
                    }
                } else {
                    let (run, font, east_asia_font) = formatted();
                    InlineSegment::Inserted {
                        font,
                        east_asia_font,
                        font_size_half_pt: run.size,
                        bold: run.flag(0),
                        italic: run.flag(1),
                        id,
                        author,
                        date,
                        text,
                    }
                }
            }
            None if deleted => return,
            None => {
                let (run, font, east_asia_font) = formatted();
                InlineSegment::Text {
                    text: text.clone(),
                    bold: run.flag(0),
                    italic: run.flag(1),
                    underline: run.flag(2),
                    strike: run.flag(3),
                    font,
                    font_size_half_pt: run.size,
                    color: run.color().map(str::to_string),
                    highlight: run.highlight().map(str::to_string),
                    vert_align: run.vert_align.filter(|v| *v != VertAlign::Baseline),
                    hyperlink: self.hyperlink.as_ref().map(|(_, u)| u.clone()),
                    shading: run.shading().map(str::to_string),
                    caps: run.flag(4),
                    small_caps: run.flag(5),
                    char_style: self.run.char_style.clone(),
                    underline_style: run
                        .underline
                        .clone()
                        .filter(|u| run.flag(2) && u != "single"),
                    double_strike: run.dstrike.filter(|on| *on),
                    letter_spacing_twips: run.spacing.filter(|s| *s != 0),
                    east_asia_font,
                }
            }
        };
        if !deleted {
            self.data.text.push_str(&text);
        }
        self.data.segments.push(segment);
    }
}

#[derive(Default)]
struct CellMeta {
    grid_span: u16,
    v_merge: Option<VMerge>,
    shading: Option<String>,
    v_align: Option<CellVAlign>,
    borders: Option<CellBorders>,
}

pub(crate) fn parse_border(e: &BytesStart) -> Option<BorderSpec> {
    let style = attr(e, "val")?;
    let size_eighths_pt = attr(e, "sz").and_then(|v| v.parse().ok());
    let color = attr(e, "color").and_then(|c| {
        if c.eq_ignore_ascii_case("auto") {
            Some("auto".to_string())
        } else {
            hex_color(&c)
        }
    });
    Some(BorderSpec {
        style,
        size_eighths_pt,
        color,
    })
}

fn apply_border_edge(borders: &mut Option<CellBorders>, local: &str, e: &BytesStart) {
    let Some(spec) = parse_border(e) else {
        return;
    };
    let b = borders.get_or_insert_with(CellBorders::default);
    match local {
        "top" => b.top = Some(spec),
        "bottom" => b.bottom = Some(spec),
        "left" | "start" => b.left = Some(spec),
        "right" | "end" => b.right = Some(spec),
        "insideH" => b.inside_h = Some(spec),
        "insideV" => b.inside_v = Some(spec),
        _ => {}
    }
}

#[derive(Default)]
pub(crate) struct BodyWalk {
    leading_checkboxes: HashSet<String>,
    page_background: Option<String>,
    tracker: Tracker,
    /// WML local names of open elements (`""` for other namespaces)
    names: Vec<String>,
    /// open block containers: `/body`, then each open `<w:tc>`
    stack: Vec<(String, Vec<BodyBlock>)>,
    tables: Vec<TableData>,
    /// properties of each open `<w:tc>`
    cells: Vec<CellMeta>,
    /// relationship id to part, for images & internal links
    rels: HashMap<String, String>,
    /// relationship id to external URL, for external hyperlinks
    external_rels: HashMap<String, String>,
    /// resolved `(num_id, ilvl)` per paragraph path
    raw_num_prs: HashMap<String, (i32, u8)>,
    para: Option<Para>,
    revisions: Vec<RevisionItem>,
    /// by comment id, where its range starts and ends: paragraph path and character offset
    range_start: HashMap<String, (String, usize)>,
    range_end: HashMap<String, (String, usize)>,
    ref_anchor: HashMap<String, String>,
    /// each `<w:br w:type="column"/>`: paragraph path and the character offset of its line feed
    column_breaks: Vec<(String, usize)>,
    /// every `<w:sym>` of a run
    symbols: Vec<SymbolItem>,
    /// every chart drawing, with its chart part when its relationship resolves
    charts: Vec<(ChartSummary, Option<String>)>,
    /// the ChartEx charts of `<mc:AlternateContent>`, which `charts` does not count
    pub(crate) chart_ex: Vec<AlternateChart>,
    /// every picture; `story` is left to the caller
    pub(crate) images: Vec<RawImage>,
}

/// A ChartEx chart in the `<mc:Choice>` of an `<mc:AlternateContent>`.
pub(crate) struct AlternateChart {
    pub(crate) para_path: String,
    pub(crate) part: Option<String>,
    pub(crate) extent: Option<(u64, u64)>,
    /// how many addressable charts come before it
    pub(crate) after: usize,
}

/// Reads one story as [`crate::fields::stories`] lists them, for what only audits ask for.
pub(crate) fn walk_story(
    package: &OpcPackage,
    part: &str,
    root: &'static str,
    prefix: &'static str,
    styles: &Styles,
) -> Result<BodyWalk, DocxError> {
    let xml_root = if root == "body" { "document" } else { root };
    parse_root(
        part,
        &package.read_part_xml_utf8(part)?,
        styles,
        internal_targets(package, part)?,
        external_targets(package, part)?,
        xml_root,
        root,
        prefix,
    )
}

/// Parses block-level content (`<w:p>`, `<w:tbl>`) from a header (`"hdr"`), footer (`"ftr"`),
/// footnote (`"footnote"`), or endnote (`"endnote"`) XML part/fragment, resolving hyperlinks and
/// images against `part`'s own `.rels`.
pub(crate) fn parse_story_blocks(
    package: &OpcPackage,
    part: &str,
    xml: &str,
    styles: &Styles,
    root_local: &'static str,
) -> Result<Vec<BodyBlock>, DocxError> {
    let prefix: &'static str = match root_local {
        "hdr" => "/hdr",
        "ftr" => "/ftr",
        "footnote" => "/footnote",
        "endnote" => "/endnote",
        _ => "/body",
    };
    let mut walk = parse_root(
        part,
        xml,
        styles,
        internal_targets(package, part)?,
        external_targets(package, part)?,
        root_local,
        root_local,
        prefix,
    )?;
    Ok(walk.stack.pop().map(|b| b.1).unwrap_or_default())
}

fn parse_body(
    part: &str,
    xml: &str,
    styles: &Styles,
    rels: HashMap<String, String>,
    external_rels: HashMap<String, String>,
) -> Result<BodyWalk, DocxError> {
    parse_root(
        part,
        xml,
        styles,
        rels,
        external_rels,
        "document",
        "body",
        "/body",
    )
}

#[allow(clippy::too_many_arguments)]
fn parse_root(
    part: &str,
    xml: &str,
    styles: &Styles,
    rels: HashMap<String, String>,
    external_rels: HashMap<String, String>,
    xml_root: &'static str,
    container: &'static str,
    prefix: &'static str,
) -> Result<BodyWalk, DocxError> {
    // positions count from after the BOM
    let xml = xml.trim_start_matches('\u{feff}');
    let mut reader = xml_reader(xml);
    let mut walk = BodyWalk {
        tracker: Tracker::for_root(container, prefix),
        stack: vec![(prefix.into(), Vec::new())],
        rels,
        external_rels,
        ..BodyWalk::default()
    };
    let mut root = false;
    loop {
        let (ns, event) = next(&mut reader, part)?;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let local = local.as_ref();
                if !std::mem::replace(&mut root, true) && (ns, local) != (Ns::W, xml_root) {
                    return Err(xml_err(
                        part,
                        format!("root element is not a WordprocessingML <w:{xml_root}>"),
                    ));
                }
                if xml_root == "document"
                    && walk.tracker.depth == 1
                    && (ns, local) == (Ns::W, "background")
                {
                    walk.page_background = e
                        .attributes()
                        .flatten()
                        .find(|a| {
                            let (ns, name) = reader.resolver().resolve_attribute(a.key);
                            ns == ResolveResult::Bound(Namespace(WML_NS))
                                && name.as_ref() == "color"
                        })
                        .and_then(|a| {
                            a.normalized_value(XmlVersion::Implicit1_0)
                                .ok()
                                .map(|v| v.into_owned())
                        })
                        .filter(|c| !c.eq_ignore_ascii_case("auto"));
                }
                let mark = walk.tracker.open(ns, local);
                let opens_para = matches!(mark, Mark::Para(_));
                walk.mark(mark, styles);
                if let Some(p) = walk.para.as_mut().filter(|_| opens_para) {
                    p.data.para_id = crate::para_id::of(&reader, e);
                }
                if walk.para.is_some() && (ns, local) == (Ns::W, "drawing") {
                    let drawing = match event {
                        Event::Start(_) => read_drawing(&mut reader, part)?,
                        _ => Drawing::default(),
                    };
                    walk.drawing(drawing);
                    walk.tracker.close();
                    continue;
                }
                if walk.para.is_some() && is_opaque(ns, local) {
                    if matches!(event, Event::Start(_)) {
                        let inner = reader
                            .read_to_end(e.name())
                            .map_err(|err| xml_err(part, err))?;
                        if ns == Ns::Mc {
                            walk.alternate(&xml[inner.start as usize..inner.end as usize], part)?;
                        }
                    }
                    walk.tracker.close();
                    continue;
                }
                walk.table_start(ns, local, e);
                walk.structural_revision(ns, local, e);
                walk.para_start(ns, local, e, &styles.theme);
                walk.names.push(if ns == Ns::W {
                    local.to_string()
                } else {
                    String::new()
                });
                if matches!(event, Event::Empty(_)) {
                    walk.end(styles);
                }
            }
            Event::End(_) => walk.end(styles),
            Event::Text(t) => walk.text(&t.xml10_content()),
            Event::CData(t) => walk.text(&t.xml10_content()),
            Event::GeneralRef(r) => walk.text(decode_ref(r, part)?.encode_utf8(&mut [0; 4])),
            Event::Eof if root => return Ok(walk),
            Event::Eof => return Err(xml_err(part, "no root element")),
            _ => {}
        }
    }
}

/// What an inline picture needs from a `<w:drawing>`.
#[derive(Default)]
struct Drawing {
    rel_id: Option<String>,
    name: Option<String>,
    extent: Option<(u64, u64)>,
    /// `<a:ext>` of the picture's own transform
    ext: Option<(u64, u64)>,
    /// `r:id` of its `<c:chart>`
    chart: Option<String>,
    /// `descr` of its first `<wp:docPr>` as written
    descr: Option<String>,
    inline: bool,
    /// whether it holds a picture, embedded or linked
    picture: bool,
}

/// Reads to the end of the `<w:drawing>` whose start tag was just read. Text boxes inside it are
/// passed over like the rest of its content.
fn read_drawing(reader: &mut NsReader<&[u8]>, part: &str) -> Result<Drawing, DocxError> {
    let (mut drawing, mut depth) = (Drawing::default(), 1usize);
    let mut described = false;
    while depth > 0 {
        let event = next(reader, part)?.1;
        let e = match &event {
            Event::Start(e) => {
                depth += 1;
                e
            }
            Event::Empty(e) => e,
            Event::End(_) => {
                depth -= 1;
                continue;
            }
            Event::Eof => return Err(xml_err(part, "<w:drawing> is not closed")),
            _ => continue,
        };
        let size = || {
            let side = |name: &str| attr(e, name).and_then(|v| v.parse::<u64>().ok());
            side("cx").zip(side("cy"))
        };
        let filled = |v: &String| !v.is_empty();
        let local = e.local_name();
        if local.as_ref() == "docPr" && !std::mem::replace(&mut described, true) {
            drawing.descr = attr(e, "descr");
        }
        match local.as_ref() {
            "inline" => drawing.inline = true,
            "extent" => drawing.extent = drawing.extent.or_else(size),
            "ext" => drawing.ext = drawing.ext.or_else(size),
            "docPr" if drawing.name.is_none() => {
                drawing.name = attr(e, "descr")
                    .filter(filled)
                    .or_else(|| attr(e, "name").filter(filled));
            }
            "blip" => {
                drawing.picture = true;
                drawing.rel_id = drawing.rel_id.take().or_else(|| attr(e, "embed"));
            }
            "chart" => drawing.chart = drawing.chart.take().or_else(|| attr(e, "id")),
            _ => {}
        }
    }
    Ok(drawing)
}

/// Containers whose inner paragraphs and text are not part of the enclosing paragraph.
pub(crate) fn is_opaque(ns: Ns, local: &str) -> bool {
    matches!(
        (ns, local),
        (Ns::W, "txbxContent" | "drawing" | "pict") | (Ns::Mc, "AlternateContent")
    )
}

impl BodyWalk {
    fn mark(&mut self, mark: Mark, styles: &Styles) {
        match mark {
            Mark::Para(path) => self.para = Some(Para::new(path)),
            Mark::ParaEnd => {
                if let Some(mut p) = self.para.take() {
                    p.data.heading_level = match p.outline {
                        Some(n) => outline_level(n),
                        None => p.data.style.as_deref().and_then(|s| style_level(styles, s)),
                    };
                    let fmt = styles.para_fmt(p.fmt, p.data.style.as_deref());
                    p.data.before_lines = fmt.before_lines;
                    p.data.after_lines = fmt.after_lines;
                    p.data.contextual_spacing = fmt.contextual_spacing;
                    p.data.snap_to_grid = fmt.snap_to_grid;
                    if p.data.text.is_empty() || p.mark.is_some() {
                        let base = p
                            .base
                            .unwrap_or_else(|| styles.para_props(p.data.style.as_deref()));
                        let mark = styles.run_props(&p.mark.unwrap_or_default(), &base);
                        let style = crate::ParagraphMarkStyle {
                            font: mark.fonts[0].clone(),
                            east_asia_font: mark.fonts[1].clone(),
                            size_half_pt: mark.size,
                            bold: mark.flag(0),
                            italic: mark.flag(1),
                            color: mark.color().map(str::to_owned),
                        };
                        if style != crate::ParagraphMarkStyle::default() {
                            p.data.para_mark_style = Some(Box::new(style));
                        }
                    }
                    p.data.align = fmt.align.unwrap_or_default();
                    p.data.page_break_before = fmt.page_break.unwrap_or(false);
                    p.data.keep_next = fmt.keep_next.unwrap_or(false);
                    p.data.keep_lines = fmt.keep_lines.unwrap_or(false);
                    p.data.widow_control = fmt.widow_control.unwrap_or(true);
                    p.data.spacing =
                        Some(fmt.spacing).filter(|s| *s != ParagraphSpacing::default());
                    let of_para = |i: &&mut RawImage| i.para_path == p.data.path;
                    for image in self.images.iter_mut().rev().take_while(of_para) {
                        let spacing = p.data.spacing.as_ref();
                        image.line_rule = spacing.and_then(|s| s.line_rule.clone());
                        image.line = spacing.and_then(|s| s.line);
                    }
                    p.data.indent = Some(fmt.indent).filter(|i| *i != ParagraphIndent::default());
                    (p.data.tabs, p.data.borders, p.data.shading) = fmt.boxes.resolve();
                    let resolved_num = match p.direct_num_id {
                        Some(0) => None,
                        Some(id) => Some((id, p.direct_ilvl.unwrap_or(0))),
                        None => styles.para_num_pr(p.data.style.as_deref()),
                    };
                    if let Some((num_id, ilvl)) = resolved_num {
                        self.raw_num_prs.insert(p.data.path.clone(), (num_id, ilvl));
                    }
                    self.push(BodyBlock::Paragraph(p.data));
                }
            }
            Mark::Table(path) => self.tables.push(TableData {
                path,
                rows: Vec::new(),
                grid_cols_dxa: Vec::new(),
                width: None,
                style: None,
                borders: None,
            }),
            Mark::Row => {
                if let Some(t) = self.tables.last_mut() {
                    t.rows.push(TableRowData {
                        cells: Vec::new(),
                        grid_before: 0,
                        tbl_header: false,
                        cant_split: false,
                        deleted: false,
                    });
                }
            }
            Mark::Cell(path) => {
                self.stack.push((path, Vec::new()));
                self.cells.push(CellMeta {
                    grid_span: 1,
                    ..CellMeta::default()
                });
            }
            Mark::CellEnd => {
                let row = self.tables.last_mut().and_then(|t| t.rows.last_mut());
                let meta = self.cells.pop().unwrap_or(CellMeta {
                    grid_span: 1,
                    ..CellMeta::default()
                });
                if let (Some((path, blocks)), Some(row)) = (self.stack.pop(), row) {
                    row.cells.push(TableCellData {
                        path,
                        blocks,
                        grid_span: meta.grid_span,
                        v_merge: meta.v_merge,
                        shading: meta.shading,
                        v_align: meta.v_align,
                        borders: meta.borders,
                        resolved_style: None,
                    });
                }
            }
            Mark::TableEnd => {
                if let Some(t) = self.tables.pop() {
                    self.push(BodyBlock::Table(t));
                }
            }
            Mark::None => {}
        }
    }

    fn push(&mut self, block: BodyBlock) {
        if let Some((_, blocks)) = self.stack.last_mut() {
            blocks.push(block);
        }
    }

    /// Grid columns of the innermost open table and merge settings of the innermost open cell,
    /// read only from their own `<w:tblGrid>` / `<w:tcPr>`.
    fn table_start(&mut self, ns: Ns, local: &str, e: &BytesStart) {
        let (n, depth) = (self.names.len(), self.tracker.depth);
        if ns != Ns::W || n < 2 || depth < 2 {
            return;
        }
        let owned_by = |kind: &str| self.tracker.top_is(kind, depth - 2);
        let owned_by_3 = |kind: &str| depth >= 3 && self.tracker.top_is(kind, depth - 3);
        let grand = if n >= 3 {
            self.names[n - 3].as_str()
        } else {
            ""
        };
        match (
            grand,
            self.names[n - 2].as_str(),
            self.names[n - 1].as_str(),
            local,
        ) {
            (_, "tbl", "tblGrid", "gridCol") if owned_by("tbl") => {
                let width = attr(e, "w").and_then(|w| w.parse().ok()).unwrap_or(0);
                if let Some(table) = self.tables.last_mut() {
                    table.grid_cols_dxa.push(width);
                }
            }
            (_, "tbl", "tblPr", "tblW") if owned_by("tbl") => {
                let w = attr(e, "w").and_then(|w| w.parse().ok());
                if let Some(table) = self.tables.last_mut() {
                    table.width = match attr(e, "type").as_deref() {
                        Some("auto" | "nil") => None,
                        Some("pct") => w.map(TableWidth::Pct),
                        _ => w.map(TableWidth::Dxa),
                    };
                }
            }
            (_, "tbl", "tblPr", "tblStyle") if owned_by("tbl") => {
                if let Some(table) = self.tables.last_mut() {
                    table.style = attr(e, "val");
                }
            }
            ("tbl", "tblPr", "tblBorders", edge) if owned_by_3("tbl") => {
                if let Some(table) = self.tables.last_mut() {
                    apply_border_edge(&mut table.borders, edge, e);
                }
            }
            (_, "tr", "trPr", "gridBefore") if owned_by("tr") => {
                let n = attr(e, "val")
                    .and_then(|v| v.parse::<u16>().ok())
                    .unwrap_or(0);
                if let Some(row) = self.tables.last_mut().and_then(|t| t.rows.last_mut()) {
                    row.grid_before = n;
                }
            }
            (_, "tr", "trPr", "del") if owned_by("tr") => {
                if let Some(row) = self.tables.last_mut().and_then(|t| t.rows.last_mut()) {
                    row.deleted = true;
                }
            }
            (_, "tr", "trPr", "tblHeader" | "cantSplit") if owned_by("tr") => {
                let on =
                    attr(e, "val").is_none_or(|v| !matches!(v.as_str(), "0" | "false" | "off"));
                if let Some(row) = self.tables.last_mut().and_then(|t| t.rows.last_mut()) {
                    match local {
                        "cantSplit" => row.cant_split = on,
                        _ => row.tbl_header = on,
                    }
                }
            }
            (_, "tc", "tcPr", "gridSpan") if owned_by("tc") => {
                let span = attr(e, "val").and_then(|v| v.parse::<u16>().ok());
                if let Some(cell) = self.cells.last_mut() {
                    cell.grid_span = span.unwrap_or(1).max(1);
                }
            }
            (_, "tc", "tcPr", "vMerge") if owned_by("tc") => {
                let merge = match attr(e, "val").as_deref() {
                    Some("restart") => VMerge::Restart,
                    _ => VMerge::Continue,
                };
                if let Some(cell) = self.cells.last_mut() {
                    cell.v_merge = Some(merge);
                }
            }
            (_, "tc", "tcPr", "shd") if owned_by("tc") => {
                if let Some(fill) = attr(e, "fill").and_then(|f| hex_color(&f)) {
                    if let Some(cell) = self.cells.last_mut() {
                        cell.shading = Some(fill);
                    }
                }
            }
            (_, "tc", "tcPr", "vAlign") if owned_by("tc") => {
                let v_align = match attr(e, "val").as_deref() {
                    Some("top") => Some(CellVAlign::Top),
                    Some("center") => Some(CellVAlign::Center),
                    Some("bottom") => Some(CellVAlign::Bottom),
                    _ => None,
                };
                if let (Some(va), Some(cell)) = (v_align, self.cells.last_mut()) {
                    cell.v_align = Some(va);
                }
            }
            ("tc", "tcPr", "tcBorders", edge) if owned_by_3("tc") => {
                if let Some(cell) = self.cells.last_mut() {
                    apply_border_edge(&mut cell.borders, edge, e);
                }
            }
            _ => {}
        }
    }

    /// Records a tracked row, or a table, row, cell or section property change, at the path of the
    /// element that owns it.
    fn structural_revision(&mut self, ns: Ns, local: &str, e: &BytesStart) {
        let (n, depth) = (self.names.len(), self.tracker.depth);
        let up = |k: usize| n.checked_sub(k).map_or("", |i| self.names[i].as_str());
        let kind = match (up(2), up(1), local) {
            _ if ns != Ns::W => return,
            ("tr", "trPr", "ins") => RevisionKind::TableRowInsert,
            ("tr", "trPr", "del") => RevisionKind::TableRowDelete,
            ("tbl", "tblPr", "tblPrChange") => RevisionKind::TablePropsChange,
            ("tbl", "tblGrid", "tblGridChange") => RevisionKind::TableGridChange,
            ("tr", "tblPrEx", "tblPrExChange") => RevisionKind::TablePropsExChange,
            ("tr", "trPr", "trPrChange") => RevisionKind::TableRowPropsChange,
            ("tc", "tcPr", "tcPrChange") => RevisionKind::TableCellPropsChange,
            ("body" | "pPr", "sectPr", "sectPrChange") => RevisionKind::SectionPropsChange,
            _ => return,
        };
        let para = self
            .para
            .as_ref()
            .filter(|_| (up(2), up(3)) == ("pPr", "p"));
        let owner = depth.checked_sub(2).and_then(|d| self.tracker.path_at(d));
        let Some(path) = para.map(|p| p.data.path.as_str()).or(owner) else {
            return;
        };
        let item = Wrap::new(e, depth, false).item(kind, path, "");
        self.revisions.push(item);
    }

    /// Records the ChartEx chart the choice of an `<mc:AlternateContent>` (its content is `inner`)
    /// shows. It gets no path and no index: edits count only what is outside.
    fn alternate(&mut self, inner: &str, part: &str) -> Result<(), DocxError> {
        let Some(p) = self.para.as_ref().filter(|p| !p.deleted()) else {
            return Ok(());
        };
        if !inner.contains("/chartex") {
            return Ok(());
        }
        let (mut reader, mut extent, mut chart_ex) = (xml_reader(inner), None, false);
        loop {
            let event = next(&mut reader, part)?.1;
            let (Event::Start(e) | Event::Empty(e)) = &event else {
                match event {
                    Event::Eof => return Ok(()),
                    _ => continue,
                }
            };
            let side = |name: &str| attr(e, name).and_then(|v| v.parse::<u64>().ok());
            match e.local_name().as_ref() {
                "Fallback" => return Ok(()),
                "extent" => extent = side("cx").zip(side("cy")),
                "graphicData" => {
                    chart_ex = attr(e, "uri").is_some_and(|uri| uri.ends_with("/chartex"));
                }
                "chart" if chart_ex => {
                    self.chart_ex.push(AlternateChart {
                        para_path: p.data.path.clone(),
                        part: attr(e, "id").and_then(|id| self.rels.get(&id).cloned()),
                        extent,
                        after: self.charts.len(),
                    });
                    return Ok(());
                }
                _ => {}
            }
        }
    }

    /// Counts a `<w:drawing>` of the open paragraph and records it when it shows a picture or a
    /// chart.
    fn drawing(&mut self, drawing: Drawing) {
        let Some(p) = self.para.as_mut() else { return };
        let drawing_index = p.drawings;
        p.drawings += 1;
        if let (Some(rel_id), false) = (&drawing.chart, p.deleted()) {
            let path = &p.data.path;
            let n = self
                .charts
                .iter()
                .filter(|c| c.0.para_path == *path)
                .count()
                + 1;
            let side = |pick: fn((u64, u64)) -> u64| drawing.extent.map(pick);
            let chart = ChartSummary {
                target: format!("{path}/chart[{n}]"),
                para_path: path.clone(),
                width_emu: side(|e| e.0).and_then(|v| v.try_into().ok()),
                height_emu: side(|e| e.1).and_then(|v| v.try_into().ok()),
                ..ChartSummary::default()
            };
            self.charts.push((chart, self.rels.get(rel_id).cloned()));
        }
        let (width_emu, height_emu) = drawing.extent.or(drawing.ext).unwrap_or((0, 0));
        if drawing.picture && !p.deleted() {
            let target = drawing.rel_id.as_ref().and_then(|id| self.rels.get(id));
            self.images.push(RawImage {
                para_path: p.data.path.clone(),
                drawing_index,
                target_path: target.cloned(),
                descr: drawing.descr,
                is_inline: drawing.inline,
                width_emu,
                height_emu,
                ..RawImage::default()
            });
        }
        let (Some(rel_id), false) = (drawing.rel_id, p.deleted()) else {
            return;
        };
        p.data.segments.push(InlineSegment::Image {
            part_path: self.rels.get(&rel_id).cloned(),
            rel_id,
            drawing_index,
            name: drawing.name,
            width_emu,
            height_emu,
        });
    }

    fn para_start(&mut self, ns: Ns, local: &str, e: &BytesStart, theme: &Theme) {
        let Some(p) = self.para.as_mut() else {
            return;
        };
        let up = |k: usize| {
            self.names
                .len()
                .checked_sub(k)
                .map_or("", |i| self.names[i].as_str())
        };
        let (parent, grand, depth) = (up(1), up(2), self.tracker.depth);
        // A paragraph's first SDT can still come after ordinary runs, even identical glyphs.
        if ns != Ns::W {
            if (ns, local, parent, grand, up(3)) == (Ns::W14, "checkbox", "sdtPr", "sdt", "p")
                && p.data.segments.is_empty()
            {
                self.leading_checkboxes.insert(p.data.path.clone());
            }
            return;
        }
        if matches!(local, "ins" | "del" | "moveFrom" | "moveTo") {
            p.data.has_revisions = true;
        }
        match local {
            // a tab stop, a border side or the shading of the paragraph itself
            _ if matches!((parent, grand, up(3)), ("tabs" | "pBdr", "pPr", "p"))
                || (local, parent, grand) == ("shd", "pPr", "p") =>
            {
                p.fmt.boxes.apply(parent, local, e, theme)
            }
            "pStyle" if (parent, grand) == ("pPr", "p") => p.data.style = attr(e, "val"),
            "outlineLvl" if (parent, grand) == ("pPr", "p") => {
                p.outline = attr(e, "val").and_then(|v| v.parse().ok());
            }
            "spacing" | "ind" | "jc" | "pageBreakBefore" | "keepNext" | "keepLines"
            | "widowControl" | "contextualSpacing" | "snapToGrid"
                if (parent, grand) == ("pPr", "p") =>
            {
                p.fmt.apply(local, e)
            }
            "numId" if (parent, grand) == ("numPr", "pPr") && up(3) == "p" => {
                p.direct_num_id = attr(e, "val").and_then(|v| v.parse().ok());
            }
            "ilvl" if (parent, grand) == ("numPr", "pPr") && up(3) == "p" => {
                p.direct_ilvl = attr(e, "val").and_then(|v| v.parse().ok());
            }
            "pPrChange" if (parent, grand) == ("pPr", "p") => {
                p.data.has_revisions = true;
                self.revisions.push(Wrap::new(e, depth, false).item(
                    RevisionKind::ParagraphPropsChange,
                    &p.data.path,
                    "",
                ));
            }
            "del" if (parent, grand) == ("rPr", "pPr") => {
                let kind = RevisionKind::ParagraphMarkDelete;
                self.revisions
                    .push(Wrap::new(e, depth, true).item(kind, &p.data.path, "¶"));
            }
            "ins" if (parent, grand) == ("rPr", "pPr") => {
                let kind = RevisionKind::ParagraphMarkInsert;
                self.revisions
                    .push(Wrap::new(e, depth, false).item(kind, &p.data.path, "¶"));
            }
            "hyperlink" => {
                let target = attr(e, "id")
                    .and_then(|id| {
                        self.external_rels
                            .get(&id)
                            .or_else(|| self.rels.get(&id))
                            .cloned()
                    })
                    .or_else(|| attr(e, "anchor").map(|a| format!("#{a}")));
                if let Some(url) = target {
                    p.hyperlink = Some((depth, url));
                }
            }
            "fldSimple" => {
                if let Some(field) = attr(e, "instr")
                    .as_deref()
                    .and_then(crate::headers_footers::parse_page_field_instr)
                {
                    if !p.deleted() {
                        p.data.segments.push(InlineSegment::PageField { field });
                    }
                    p.simple_page_field_depth = Some(depth);
                }
            }
            "fldChar" if parent == "r" => match attr(e, "fldCharType").as_deref() {
                Some("begin") => p.fields.push(ComplexField::default()),
                Some("separate") => {
                    if let Some(f) = p.fields.last_mut() {
                        f.in_result = true;
                        f.page_field = crate::headers_footers::parse_page_field_instr(&f.instr);
                        if let Some(field) = f.page_field {
                            if !p.deleted() {
                                p.data.segments.push(InlineSegment::PageField { field });
                            }
                        }
                    }
                }
                Some("end") => {
                    if let Some(f) = p.fields.pop() {
                        if !f.in_result {
                            if let Some(field) =
                                crate::headers_footers::parse_page_field_instr(&f.instr)
                            {
                                if !p.deleted() {
                                    p.data.segments.push(InlineSegment::PageField { field });
                                }
                            }
                        }
                    }
                }
                _ => {}
            },
            "instrText" if parent == "r" => {
                if p.fields.last().is_some_and(|f| !f.in_result) {
                    p.in_instr_text = Some(depth);
                }
            }
            "r" => p.run = RunProps::default(),
            "rStyle" | "rFonts" | "sz" | "color" | "b" | "i" | "u" | "strike" | "dstrike"
            | "highlight" | "vertAlign" | "caps" | "smallCaps" | "shd" | "spacing"
                if (parent, grand) == ("rPr", "r") =>
            {
                p.run.apply(local, e)
            }
            // of a run, or of the paragraph mark
            "rPrChange"
                if (parent, grand) == ("rPr", "r")
                    || (parent, grand, up(3)) == ("rPr", "pPr", "p") =>
            {
                p.data.has_revisions = true;
                self.revisions.push(Wrap::new(e, depth, false).item(
                    RevisionKind::RunPropsChange,
                    &p.data.path,
                    "",
                ));
            }
            _ if (parent, grand, up(3)) == ("rPr", "pPr", "p") => {
                p.mark.get_or_insert_default().apply(local, e)
            }
            "ins" | "del" | "moveFrom" | "moveTo" if !matches!(parent, "rPr" | "numPr") => {
                let mut wrap = Wrap::new(e, depth, matches!(local, "del" | "moveFrom"));
                let kind = match local {
                    "ins" => RevisionKind::Insert,
                    "del" => RevisionKind::Delete,
                    "moveFrom" => RevisionKind::MoveFrom,
                    _ => RevisionKind::MoveTo,
                };
                self.revisions.push(wrap.item(kind, &p.data.path, ""));
                wrap.rev = Some(self.revisions.len() - 1);
                p.wraps.push(wrap);
            }
            "t" | "delText" if parent == "r" => {
                p.buf = Some((depth, local == "delText", String::new()))
            }
            // a symbol-font character the tables know reads as text, in the formatting of its run
            "sym" if parent == "r" => {
                let font = attr(e, "font").unwrap_or_default();
                let char_hex = attr(e, "char").unwrap_or_default();
                let unicode = crate::symbols::map_sym(&font, &char_hex);
                if let Some(c) = unicode {
                    p.buf = Some((depth, false, c.to_string()));
                }
                self.symbols.push(SymbolItem {
                    para_path: p.data.path.clone(),
                    font,
                    char_hex,
                    unicode,
                });
            }
            "tab" if parent == "r" => p.inline(InlineSegment::Tab, '\t'),
            "br" if parent == "r" && attr(e, "type").as_deref() == Some("page") => {
                if !p.deleted() && !p.suppress_field_result() {
                    p.data.segments.push(InlineSegment::PageBreak);
                }
            }
            "br" | "cr" if parent == "r" => {
                let column = local == "br" && attr(e, "type").as_deref() == Some("column");
                if column && !p.deleted() && !p.suppress_field_result() {
                    let at = p.data.text.chars().count();
                    self.column_breaks.push((p.data.path.clone(), at));
                }
                p.inline(InlineSegment::LineBreak, '\n')
            }
            "footnoteReference" | "endnoteReference" if parent == "r" => {
                if !p.deleted() {
                    if let Some(id) = attr(e, "id").and_then(|v| v.parse::<i32>().ok()) {
                        let note_kind = if local == "footnoteReference" {
                            NoteKind::Footnote
                        } else {
                            NoteKind::Endnote
                        };
                        p.data.segments.push(InlineSegment::NoteRef {
                            note_kind,
                            id,
                            display_mark: id.to_string(),
                        });
                    }
                }
            }
            "bookmarkStart" => p.data.bookmark_names.extend(attr(e, "name")),
            "commentRangeStart" | "commentRangeEnd" | "commentReference" => {
                let Some(id) = attr(e, "id") else { return };
                let at = (p.data.path.clone(), p.data.text.chars().count());
                match local {
                    "commentRangeStart" => {
                        self.range_start.entry(id.clone()).or_insert(at);
                    }
                    "commentRangeEnd" => {
                        self.range_end.entry(id.clone()).or_insert(at);
                    }
                    _ => {
                        self.ref_anchor.entry(id.clone()).or_insert(at.0);
                    }
                }
                if local != "commentRangeEnd" && !p.data.comment_ids.contains(&id) {
                    p.data.comment_ids.push(id);
                }
            }
            _ => {}
        }
    }

    fn end(&mut self, styles: &Styles) {
        let depth = self.tracker.depth;
        self.names.pop();
        if let Some(p) = self.para.as_mut() {
            if p.buf.as_ref().is_some_and(|b| b.0 == depth) {
                p.flush(&mut self.revisions, styles);
            }
            p.in_instr_text.take_if(|d| *d == depth);
            p.simple_page_field_depth.take_if(|d| *d == depth);
            p.wraps.pop_if(|w| w.depth == depth);
            p.hyperlink.take_if(|(d, _)| *d == depth);
        }
        let mark = self.tracker.close();
        self.mark(mark, styles);
    }

    fn text(&mut self, s: &str) {
        if let Some(p) = self.para.as_mut() {
            if p.in_instr_text.is_some() {
                if let Some(f) = p.fields.last_mut().filter(|f| !f.in_result) {
                    f.instr.push_str(s);
                }
                return;
            }
            if let Some((_, _, buf)) = p.buf.as_mut() {
                buf.push_str(s);
            }
        }
    }
}
