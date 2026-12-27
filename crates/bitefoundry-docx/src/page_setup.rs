//! Section break, page setup (`<w:sectPr>`), and `word/settings.xml` `evenAndOddHeaders` reader
//! and surgical writer.

use crate::edit::{canonical, invalid, scan, splice, splice_ppr, splice_props_container, Batch};
use crate::headers_footers::{self, SETTINGS_ORDER};
use crate::reader::{
    hex_color, next, parse_border, related_part, xml_err, xml_reader, Mark, Ns, Tracker,
};
use crate::types::{
    BorderSpec, ColumnSpec, DocGrid, DocTarget, DocxError, HeaderFooterKind, HeaderFooterRef,
    HeaderFooterSlot, LineNumberRestart, LineNumbering, PageBorderDisplay, PageBorderOffset,
    PageBorderZOrder, PageBorders, PageMargins, PageVerticalAlign, PropChange, SectionBreakType,
    SectionColumns, SectionSetup,
};
use bitefoundry_opc::{strip_utf8_bom, OpcPackage};
use quick_xml::escape::escape;
use quick_xml::events::Event;
use std::ops::Range;
use std::str::FromStr;

/// ECMA-376 Transitional `CT_SectPr` child order.
///
/// Invariant of every order table ([`crate::edit::PPR_ORDER`], [`crate::edit::RPR_ORDER`],
/// `SECT_ORDER`, [`crate::headers_footers::SETTINGS_ORDER`], the table ones): it lists the schema
/// sequence without a gap up to the last element the crate writes. [`splice_props_container`]
/// ranks a child the table does not name after every named one, so a missing or misspelt name
/// puts new children before that child (`pgBorders`, once listed here as `borders`).
pub(crate) const SECT_ORDER: &[&str] = &[
    "headerReference",
    "footerReference",
    "footnotePr",
    "endnotePr",
    "type",
    "pgSz",
    "pgMar",
    "paperSrc",
    "pgBorders",
    "lnNumType",
    "pgNumType",
    "cols",
    "formProt",
    "vAlign",
    "noEndnote",
    "titlePg",
    "textDirection",
    "bidi",
    "rtlGutter",
    "docGrid",
    "printerSettings",
    "sectPrChange",
];

/// Borrowed arguments for [`apply_set_page_setup`] (kept as a struct to stay clean and readable).
pub(crate) struct SetPageSetupArgs<'a> {
    pub(crate) section_index: Option<usize>,
    pub(crate) width_twips: Option<u32>,
    pub(crate) height_twips: Option<u32>,
    pub(crate) landscape: Option<bool>,
    pub(crate) margin_top_twips: Option<i32>,
    pub(crate) margin_bottom_twips: Option<i32>,
    pub(crate) margin_left_twips: Option<u32>,
    pub(crate) margin_right_twips: Option<u32>,
    pub(crate) margin_header_twips: Option<u32>,
    pub(crate) margin_footer_twips: Option<u32>,
    pub(crate) margin_gutter_twips: Option<u32>,
    pub(crate) different_first_page: Option<bool>,
    pub(crate) page_num_start: &'a PropChange<u32>,
    pub(crate) page_num_fmt: &'a PropChange<String>,
}

/// One section of the main part: where its `<w:sectPr>` is, or where the final one would go.
pub(crate) struct SectionSpan {
    pub sect_pr: Option<Range<usize>>,
    end_para_path: Option<String>,
    pub body_close: usize,
    pub index: usize,
}

impl SectionSpan {
    /// The existing `<w:sectPr>` source, if the section has one.
    pub(crate) fn raw<'x>(&self, xml: &'x str) -> Option<&'x str> {
        self.sect_pr.clone().map(|r| &xml[r])
    }

    /// The range a rewritten `<w:sectPr>` replaces (an insertion before `</w:body>` when absent).
    pub(crate) fn range(&self) -> Range<usize> {
        (self.sect_pr.clone()).unwrap_or(self.body_close..self.body_close)
    }
}

/// A direct child element of some root: local name, byte range, and `(qualified name, raw value)`
/// attributes in source order.
pub(crate) struct Kid {
    ns: Ns,
    pub(crate) name: String,
    pub(crate) range: Range<usize>,
    pub(crate) attrs: Vec<(String, String)>,
}

impl Kid {
    pub(crate) fn attr(&self, local: &str) -> Option<&str> {
        let hit = |a: &&(String, String)| a.0.rsplit(':').next() == Some(local);
        self.attrs.iter().find(hit).map(|a| a.1.as_str())
    }
}

/// OOXML on/off value: on unless it says `0`, `false` or `off`.
pub(crate) fn on(val: Option<&str>) -> bool {
    !matches!(val, Some("0" | "false" | "off"))
}

fn num<T: FromStr>(kid: &Kid, local: &str) -> Option<T> {
    kid.attr(local)?.parse().ok()
}

/// Direct children of the root element of `xml` (a whole part, or one element's source).
pub(crate) fn children(xml: &str, part: &str) -> Result<Vec<Kid>, DocxError> {
    let mut reader = xml_reader(xml);
    let (mut depth, mut kids) = (0usize, Vec::<Kid>::new());
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        match event {
            Event::Start(e) | Event::Empty(e) if depth == 1 => {
                let attrs = e.attributes().flatten();
                kids.push(Kid {
                    ns,
                    name: e.local_name().as_ref().to_string(),
                    range: start..end,
                    attrs: attrs
                        .map(|a| (a.key.as_ref().to_string(), a.value.to_string()))
                        .collect(),
                });
                // an empty element opens no level; `xml[start..end]` tells the two apart
                depth += usize::from(!xml[start..end].ends_with("/>"));
            }
            Event::Start(_) => depth += 1,
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if let Some(kid) = kids.last_mut().filter(|_| depth == 1) {
                    kid.range.end = end;
                }
            }
            Event::Eof => return Ok(kids),
            _ => {}
        }
    }
}

/// Every section-defining `<w:sectPr>` in document order with the path of the `/body/p[N]`
/// paragraph carrying it, block content controls looked through (`None` for the final one), plus
/// the offset of `</w:body>`.
type SectPrs = (Vec<(Range<usize>, Option<String>)>, Option<usize>);

fn scan_sect_prs(xml: &str, part: &str) -> Result<SectPrs, DocxError> {
    let mut reader = xml_reader(xml);
    let mut tracker = Tracker::default();
    let mut stack: Vec<String> = Vec::new();
    let (mut found, mut open, mut para, mut body_close) = (Vec::new(), None, None, None);
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let name = e.local_name();
                let local = if ns == Ns::W { name.as_ref() } else { "" }.to_string();
                if let Mark::Para(path) = tracker.open(ns, &local) {
                    para = Some((path, stack.len()));
                }
                let at: Vec<&str> = stack.iter().map(String::as_str).collect();
                // the <w:pPr> of an open body paragraph, never the one in a <w:pPrChange>
                let body_para = para.as_ref().filter(|(path, len)| {
                    path.starts_with("/body/p[") && at.len() == len + 2 && at[len + 1] == "pPr"
                });
                let owner = match at.as_slice() {
                    [_, "body"] => Some(None),
                    _ => body_para.map(|p| Some(p.0.clone())),
                };
                let empty = matches!(event, Event::Empty(_));
                match owner.filter(|_| local == "sectPr") {
                    Some(owner) if empty => found.push((start..end, owner)),
                    Some(owner) => open = Some((stack.len(), start, owner)),
                    None => {}
                }
                if empty {
                    tracker.close();
                } else {
                    stack.push(local);
                }
            }
            Event::End(_) => {
                if matches!(tracker.close(), Mark::ParaEnd) {
                    para = None;
                }
                let closed = stack.pop();
                if let Some((_, from, owner)) = open.take_if(|o| o.0 == stack.len()) {
                    found.push((from..end, owner));
                }
                if stack.len() == 1 && closed.as_deref() == Some("body") {
                    body_close = Some(start);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok((found, body_close))
}

/// The document's sections: one per paragraph-level `<w:sectPr>`, then the final section, whose
/// `<w:body><w:sectPr>` may be absent.
pub(crate) fn find_section_spans(xml: &str, part: &str) -> Result<Vec<SectionSpan>, DocxError> {
    let (found, body_close) = scan_sect_prs(xml, part)?;
    let body_close = body_close.ok_or_else(|| xml_err(part, "no <w:body> element"))?;
    let last = found.iter().rfind(|f| f.1.is_none()).map(|f| f.0.clone());
    let breaks = found
        .into_iter()
        .filter(|f| f.1.is_some())
        .map(|(r, path)| (Some(r), path));
    Ok(breaks
        .chain([(last, None)])
        .enumerate()
        .map(|(index, (sect_pr, end_para_path))| SectionSpan {
            sect_pr,
            end_para_path,
            body_close,
            index,
        })
        .collect())
}

/// Section `section_index`, or the final section for `None`.
pub(crate) fn resolve_target_section(
    spans: &[SectionSpan],
    section_index: Option<usize>,
) -> Result<&SectionSpan, DocxError> {
    let index = section_index.unwrap_or(spans.len().saturating_sub(1));
    match spans.get(index) {
        Some(span) => Ok(span),
        None => invalid(format!(
            "section {index} does not exist (the document has {})",
            spans.len()
        )),
    }
}

pub(crate) fn parse_sections(
    main_xml: &str,
    main_part: &str,
) -> Result<Vec<SectionSetup>, DocxError> {
    // quick-xml drops a leading BOM silently, so offsets are relative to the text after it
    let main_xml = &main_xml[strip_utf8_bom(main_xml.as_bytes()).1..];
    let (found, _) = scan_sect_prs(main_xml, main_part)?;
    let mut sections = Vec::new();
    let mut last = SectionSetup::default();
    for (range, end_para_path) in found {
        let section = parse_sect_pr(&main_xml[range], main_part, end_para_path)?;
        if section.end_para_path.is_some() {
            sections.push(section);
        } else {
            last = section;
        }
    }
    sections.push(last);
    Ok(sections)
}

fn parse_sect_pr(
    raw: &str,
    part: &str,
    end_para_path: Option<String>,
) -> Result<SectionSetup, DocxError> {
    let mut s = SectionSetup {
        end_para_path,
        ..SectionSetup::default()
    };
    for k in children(raw, part)? {
        match k.name.as_str() {
            "type" => {
                s.break_type = match k.attr("val") {
                    Some("continuous") => SectionBreakType::Continuous,
                    Some("oddPage") => SectionBreakType::OddPage,
                    Some("evenPage") => SectionBreakType::EvenPage,
                    Some("nextColumn") => SectionBreakType::NextColumn,
                    _ => SectionBreakType::NextPage,
                }
            }
            "docGrid" => {
                s.doc_grid = Some(DocGrid {
                    grid_type: k.attr("type").map(str::to_string),
                    line_pitch: num(&k, "linePitch"),
                });
            }
            "pgSz" => {
                s.width_twips = num(&k, "w").unwrap_or(s.width_twips);
                s.height_twips = num(&k, "h").unwrap_or(s.height_twips);
                s.landscape = k.attr("orient") == Some("landscape");
                s.paper_code = num(&k, "code");
            }
            "pgMar" => {
                let m = &mut s.margins;
                m.top_twips = num(&k, "top").unwrap_or(m.top_twips);
                m.bottom_twips = num(&k, "bottom").unwrap_or(m.bottom_twips);
                m.left_twips = num(&k, "left").unwrap_or(m.left_twips);
                m.right_twips = num(&k, "right").unwrap_or(m.right_twips);
                m.header_twips = num(&k, "header").unwrap_or(m.header_twips);
                m.footer_twips = num(&k, "footer").unwrap_or(m.footer_twips);
                m.gutter_twips = num(&k, "gutter").unwrap_or(m.gutter_twips);
            }
            "pgBorders" => s.page_borders = Some(parse_page_borders(&k, raw, part)?),
            "vAlign" => {
                s.vertical_align = match k.attr("val") {
                    Some("top") => Some(PageVerticalAlign::Top),
                    Some("center") => Some(PageVerticalAlign::Center),
                    Some("both") => Some(PageVerticalAlign::Both),
                    Some("bottom") => Some(PageVerticalAlign::Bottom),
                    _ => None,
                }
            }
            "lnNumType" => {
                s.line_numbering = Some(LineNumbering {
                    count_by: num(&k, "countBy"),
                    start: num::<u16>(&k, "start").and_then(|v| v.checked_add(1)),
                    distance_twips: num(&k, "distance"),
                    restart: match k.attr("restart") {
                        Some("newPage") => Some(LineNumberRestart::NewPage),
                        Some("newSection") => Some(LineNumberRestart::NewSection),
                        Some("continuous") => Some(LineNumberRestart::Continuous),
                        _ => None,
                    },
                })
            }
            "titlePg" => s.different_first_page = on(k.attr("val")),
            "cols" => {
                let cols = children(&raw[k.range.clone()], part)?;
                let cols = cols.iter().filter(|c| c.name == "col").map(|c| ColumnSpec {
                    width_twips: num(c, "w").unwrap_or(0),
                    space_twips: num(c, "space").unwrap_or(0),
                });
                let cols: Vec<ColumnSpec> = cols.collect();
                // columns of equal width unless it says otherwise; w:num is then what counts
                let equal_width = on(k.attr("equalWidth"));
                let listed = u16::try_from(cols.len()).unwrap_or(u16::MAX).max(1);
                s.columns = SectionColumns {
                    num: num(&k, "num").unwrap_or(if equal_width { 1 } else { listed }),
                    equal_width,
                    space_twips: num(&k, "space").unwrap_or(720),
                    sep: k.attr("sep").is_some_and(|v| on(Some(v))),
                    cols,
                };
            }
            "pgNumType" => {
                s.page_num_start = num(&k, "start");
                s.page_num_fmt = k.attr("fmt").map(str::to_string);
            }
            "headerReference" | "footerReference" => {
                let (kind, refs) = if k.name == "headerReference" {
                    (HeaderFooterKind::Header, &mut s.header_refs)
                } else {
                    (HeaderFooterKind::Footer, &mut s.footer_refs)
                };
                refs.push(HeaderFooterRef {
                    kind,
                    slot: match k.attr("type") {
                        Some("first") => HeaderFooterSlot::First,
                        Some("even") => HeaderFooterSlot::Even,
                        _ => HeaderFooterSlot::Default,
                    },
                    rel_id: k.attr("id").unwrap_or_default().to_string(),
                    part_path: String::new(),
                    blocks: Vec::new(),
                    table_formats: Default::default(),
                    watermark: None,
                });
            }
            _ => {}
        }
    }
    Ok(s)
}

pub(crate) fn parse_even_and_odd_headers(
    package: &OpcPackage,
    main_part: &str,
) -> Result<bool, DocxError> {
    let Some(part) = related_part(package, main_part, "/settings")? else {
        return Ok(false);
    };
    if !package.has_part(&part) {
        return Ok(false);
    }
    let kids = children(&package.read_part_xml_utf8(&part)?, &part)?;
    let even = kids.iter().find(|k| k.name == "evenAndOddHeaders");
    Ok(even.is_some_and(|k| on(k.attr("val"))))
}

/// Apply document-wide pagination settings to each section and return `w:noColumnBalance`.
pub(crate) fn parse_compat(
    package: &OpcPackage,
    main_part: &str,
    sections: &mut [SectionSetup],
) -> Result<bool, DocxError> {
    let Some(part) = related_part(package, main_part, "/settings")? else {
        return Ok(false);
    };
    if !package.has_part(&part) {
        return Ok(false);
    }
    let xml = package.read_part_xml_utf8(&part)?;
    let xml = &xml[strip_utf8_bom(xml.as_bytes()).1..];
    let kids = children(xml, &part)?;
    let Some(compat) = kids.iter().find(|k| k.name == "compat") else {
        return Ok(false);
    };
    let flags = children(&xml[compat.range.clone()], &part)?;
    let enabled = |name: &str| {
        flags
            .iter()
            .find(|k| k.name == name)
            .is_some_and(|k| on(k.attr("val")))
    };
    let split = enabled("splitPgBreakAndParaMark");
    let adjust = enabled("adjustLineHeightInTable");
    for section in sections {
        section.split_pg_break_and_para_mark = split;
        section.adjust_line_height_in_table = adjust;
    }
    Ok(enabled("noColumnBalance"))
}

/// `<w:{name} .../>` carrying `old`'s attributes with `changes` applied (`None` removes one);
/// empty when no attribute is left.
pub(crate) fn with_attrs(
    name: &str,
    old: Option<&Kid>,
    changes: Vec<(&str, Option<String>)>,
) -> String {
    let mut attrs = old.map(|k| k.attrs.clone()).unwrap_or_default();
    for (local, value) in changes {
        let at = attrs
            .iter()
            .position(|a| a.0.rsplit(':').next() == Some(local));
        match (at, value) {
            (Some(i), Some(v)) => attrs[i].1 = v,
            (Some(i), None) => drop(attrs.remove(i)),
            (None, Some(v)) => attrs.push((format!("w:{local}"), v)),
            (None, None) => {}
        }
    }
    if attrs.is_empty() {
        return String::new();
    }
    let attrs: String = attrs
        .iter()
        .map(|(k, v)| format!(r#" {k}="{v}""#))
        .collect();
    format!("<w:{name}{attrs}/>")
}

pub(crate) fn apply_set_page_setup(
    batch: &mut Batch<'_>,
    xml: &str,
    args: SetPageSetupArgs<'_>,
) -> Result<String, DocxError> {
    let spans = find_section_spans(xml, batch.main)?;
    let span = resolve_target_section(&spans, args.section_index)?;
    let raw = span.raw(xml);
    let kids = match raw {
        Some(raw) => children(raw, batch.main)?,
        None => Vec::new(),
    };
    let old = |name: &str| kids.iter().find(|k| k.name == name);
    let mut sets: Vec<(&str, String)> = Vec::new();

    let sized = args.width_twips.is_some() || args.height_twips.is_some();
    if sized || args.landscape.is_some() {
        let page = SectionSetup::default();
        let current =
            |a: &str, default: u32| old("pgSz").and_then(|k| num(k, a)).unwrap_or(default);
        let mut w = args.width_twips.unwrap_or(current("w", page.width_twips));
        let mut h = args.height_twips.unwrap_or(current("h", page.height_twips));
        if !sized && args.landscape == Some(w < h) {
            std::mem::swap(&mut w, &mut h);
        }
        let mut changes = vec![("w", Some(w.to_string())), ("h", Some(h.to_string()))];
        if let Some(landscape) = args.landscape {
            changes.push(("orient", landscape.then(|| "landscape".to_string())));
        }
        sets.push(("pgSz", with_attrs("pgSz", old("pgSz"), changes)));
    }

    let d = PageMargins::default();
    let text = |v: Option<u32>| v.map(|v| v.to_string());
    let signed = |v: Option<i32>| v.map(|v| v.to_string());
    let margins = [
        ("top", signed(args.margin_top_twips), i64::from(d.top_twips)),
        ("right", text(args.margin_right_twips), d.right_twips.into()),
        (
            "bottom",
            signed(args.margin_bottom_twips),
            d.bottom_twips.into(),
        ),
        ("left", text(args.margin_left_twips), d.left_twips.into()),
        (
            "header",
            text(args.margin_header_twips),
            d.header_twips.into(),
        ),
        (
            "footer",
            text(args.margin_footer_twips),
            d.footer_twips.into(),
        ),
        (
            "gutter",
            text(args.margin_gutter_twips),
            d.gutter_twips.into(),
        ),
    ];
    if margins.iter().any(|m| m.1.is_some()) {
        // a fresh <w:pgMar> needs all seven attributes; an existing one only gets the given ones
        let fresh = old("pgMar").is_none();
        let change = |(k, given, default): (&'static str, Option<String>, i64)| {
            let value = given.or_else(|| fresh.then(|| default.to_string()))?;
            Some((k, Some(value)))
        };
        let changes = margins.into_iter().filter_map(change).collect();
        sets.push(("pgMar", with_attrs("pgMar", old("pgMar"), changes)));
    }

    let mut numbering = Vec::new();
    match args.page_num_start {
        PropChange::Keep => {}
        PropChange::Set(start) => numbering.push(("start", Some(start.to_string()))),
        PropChange::Clear => numbering.push(("start", None)),
    }
    match args.page_num_fmt {
        PropChange::Keep => {}
        PropChange::Set(fmt) => numbering.push(("fmt", Some(escape(fmt.as_str()).into_owned()))),
        PropChange::Clear => numbering.push(("fmt", None)),
    }
    if !numbering.is_empty() {
        let patched = with_attrs("pgNumType", old("pgNumType"), numbering);
        sets.push(("pgNumType", patched));
    }

    if let Some(first) = args.different_first_page {
        let title = if first { "<w:titlePg/>" } else { "" };
        sets.push(("titlePg", title.to_string()));
    }

    if sets.is_empty() {
        return Ok(xml.to_string());
    }
    let sect_pr = splice_props_container(raw, "w:sectPr", SECT_ORDER, &sets);
    Ok(crate::edit::splice(xml, vec![(span.range(), sect_pr)]))
}

/// Writes columns as the <w:cols> of a section, in its place among the children of <w:sectPr>;
/// attributes of an existing <w:cols> that columns does not cover stay.
pub(crate) fn apply_set_section_columns(
    batch: &Batch<'_>,
    xml: &str,
    section_index: Option<usize>,
    columns: &SectionColumns,
) -> Result<String, DocxError> {
    let spans = find_section_spans(xml, batch.main)?;
    let span = resolve_target_section(&spans, section_index)?;
    let raw = span.raw(xml);
    let kids = match raw {
        Some(raw) => children(raw, batch.main)?,
        None => Vec::new(),
    };
    let changes = vec![
        ("num", Some(columns.num.to_string())),
        ("space", Some(columns.space_twips.to_string())),
        ("sep", columns.sep.then(|| "1".to_string())),
        (
            "equalWidth",
            (!columns.equal_width).then(|| "0".to_string()),
        ),
    ];
    let mut cols = with_attrs("cols", kids.iter().find(|k| k.name == "cols"), changes);
    if !columns.equal_width {
        let col = |c: &ColumnSpec| {
            let (w, space) = (c.width_twips, c.space_twips);
            format!(r#"<w:col w:w="{w}" w:space="{space}"/>"#)
        };
        let each: String = columns.cols.iter().map(col).collect();
        cols = format!("{}>{each}</w:cols>", cols.trim_end_matches("/>"));
    }
    let sect_pr = splice_props_container(raw, "w:sectPr", SECT_ORDER, &[("cols", cols)]);
    Ok(crate::edit::splice(xml, vec![(span.range(), sect_pr)]))
}

/// Refuses a path that is not a top-level paragraph.
pub(crate) fn check_break_target(path: &str) -> Result<(), DocxError> {
    match DocTarget::parse(path)? {
        DocTarget::Paragraph(_) => Ok(()),
        _ => invalid("a section break needs a top-level /body/p[N]".into()),
    }
}

pub(crate) fn insert_break(
    batch: &Batch<'_>,
    xml: &str,
    after_path: &str,
    break_type: SectionBreakType,
) -> Result<String, DocxError> {
    let part = batch.main;
    check_break_target(after_path)?;
    let path = canonical(after_path)?;
    let found = scan(xml, part, batch.root, Some(&path))?;
    let block = &found.blocks[found.index(&path)?];
    let para = found
        .para
        .ok_or_else(|| DocxError::TargetNotFound(path.clone()))?;
    crate::sdt::guard_block_edit(xml, part, batch.root, &path, &block.span)?;
    let spans = find_section_spans(xml, part)?;
    let span = spans
        .iter()
        .find(|s| s.range().start >= block.span.start)
        .ok_or_else(|| xml_err(part, "no section covers the paragraph"))?;
    if span.range().start < block.span.end {
        return invalid(format!("{path} already ends a section"));
    }

    let raw = span.raw(xml);
    let original = raw.unwrap_or("<w:sectPr/>");
    let kids = children(original, part)?;
    let copy = splice(
        original,
        kids.iter()
            .filter(|k| {
                k.name == "sectPrChange"
                    && (k.ns == Ns::W || original[k.range.clone()].starts_with("<w:"))
            })
            .map(|k| (k.range.clone(), String::new()))
            .collect(),
    );
    let val = match break_type {
        SectionBreakType::NextPage => "nextPage",
        SectionBreakType::Continuous => "continuous",
        SectionBreakType::OddPage => "oddPage",
        SectionBreakType::EvenPage => "evenPage",
        SectionBreakType::NextColumn => "nextColumn",
    };
    let old = kids
        .iter()
        .find(|k| k.name == "type")
        .map(|k| &original[k.range.clone()]);
    let typ = patch_element(old, "type", &[("val", Some(val.into()))])?;
    let following = splice_props_container(raw, "w:sectPr", SECT_ORDER, &[("type", typ)]);
    // Patch the later span first so the paragraph's original byte offsets still apply.
    let xml = splice(xml, vec![(span.range(), following)]);
    Ok(splice_ppr(
        &xml,
        &para,
        block.span.clone(),
        &[("sectPr", copy)],
    ))
}

pub(crate) fn delete_break(
    batch: &mut Batch<'_>,
    xml: &str,
    i: usize,
) -> Result<String, DocxError> {
    let part = batch.main;
    let spans = find_section_spans(xml, part)?;
    let a = resolve_target_section(&spans, Some(i))?;
    let Some(path) = &a.end_para_path else {
        return invalid("cannot delete the final section".into());
    };
    crate::sdt::guard_block_edit(xml, part, batch.root, path, &a.range())?;
    let sects = headers_footers::sections(xml, part)?;
    let mut out = xml.to_string();
    // Only A's own slots can change B's inheritance, including inactive first/even slots.
    for (kind, slot, id) in &sects[i].refs {
        let earlier = sects[..i].iter().rev().find_map(|s| s.own(*kind, slot));
        if sects[i + 1].own(*kind, slot).is_none() && earlier != Some(id.as_str()) {
            out = headers_footers::set_story_reference(&out, part, i + 1, *kind, slot, id)?;
        }
        batch.detached.push(crate::orphan_gc::DetachedCandidate {
            source_part: part.to_string(),
            rel_id: id.clone(),
        });
    }
    // set_story_reference may also have added a namespace to the document root.
    let found = scan(&out, part, batch.root, Some(path))?;
    let para = found
        .para
        .ok_or_else(|| DocxError::TargetNotFound(path.clone()))?;
    let ppr = para
        .ppr
        .ok_or_else(|| xml_err(part, "missing paragraph properties"))?;
    let sect = para
        .kids
        .iter()
        .find(|k| k.0 == "sectPr")
        .ok_or_else(|| xml_err(part, "missing section properties"))?
        .1
        .clone();
    let before = out[ppr.start..sect.start].trim_end();
    let after = out[sect.end..ppr.end].trim_start();
    let bare = before
        .strip_suffix('>')
        .is_some_and(|s| s.trim_end() == "<w:pPr")
        && after == "</w:pPr>";
    out.replace_range(if bare { ppr } else { sect }, "");
    Ok(out)
}

/// Patch only the named WML attributes, retaining children (notably background VML).
fn patch_element(
    raw: Option<&str>,
    name: &str,
    changes: &[(&str, Option<String>)],
) -> Result<String, DocxError> {
    let mut out = String::new();
    let mut tail = "/>";
    if let Some(raw) = raw {
        let mut reader = xml_reader(raw);
        if let Event::Start(e) | Event::Empty(e) = next(&mut reader, name)?.1 {
            out.push('<');
            out.push_str(e.name().as_ref());
            for a in e.attributes().flatten() {
                let key = a.key.as_ref();
                if !changes
                    .iter()
                    .any(|(local, _)| key.strip_prefix("w:") == Some(*local))
                {
                    let value = a.value.replace('"', "&quot;");
                    out.push_str(&format!(r#" {key}="{value}""#));
                }
            }
            let end = reader.buffer_position() as usize;
            tail = &raw[end - 1 - usize::from(raw.ends_with("/>"))..];
        }
    } else {
        out = format!("<w:{name}");
    }
    for (key, value) in changes {
        if let Some(v) = value {
            out.push_str(&format!(r#" w:{key}="{v}""#));
        }
    }
    out.push_str(tail);
    Ok(out)
}

fn parse_page_borders(k: &Kid, raw: &str, part: &str) -> Result<PageBorders, DocxError> {
    let mut borders = PageBorders {
        offset_from: match k.attr("offsetFrom") {
            Some("page") => PageBorderOffset::Page,
            _ => PageBorderOffset::Text,
        },
        display: match k.attr("display") {
            Some("firstPage") => PageBorderDisplay::FirstPage,
            Some("notFirstPage") => PageBorderDisplay::NotFirstPage,
            _ => PageBorderDisplay::AllPages,
        },
        z_order: match k.attr("zOrder") {
            Some("back") => PageBorderZOrder::Back,
            _ => PageBorderZOrder::Front,
        },
        ..Default::default()
    };
    let raw = &raw[k.range.clone()];
    let mut spaces = Vec::new();
    for side in children(raw, part)? {
        let edge = match side.name.as_str() {
            "top" => &mut borders.top,
            "left" => &mut borders.left,
            "bottom" => &mut borders.bottom,
            "right" => &mut borders.right,
            _ => continue,
        };
        spaces.push(num::<u8>(&side, "space"));
        let mut reader = xml_reader(&raw[side.range]);
        if let Event::Start(e) | Event::Empty(e) = next(&mut reader, part)?.1 {
            *edge = parse_border(&e);
        }
    }
    if let Some(first) = spaces.first().filter(|v| spaces.iter().all(|s| s == *v)) {
        borders.space_pt = *first;
    }
    Ok(borders)
}

impl PageBorders {
    fn sides(&self) -> [(&'static str, Option<&BorderSpec>); 4] {
        [
            ("top", self.top.as_ref()),
            ("left", self.left.as_ref()),
            ("bottom", self.bottom.as_ref()),
            ("right", self.right.as_ref()),
        ]
    }
}

fn border_color(s: &str) -> Option<String> {
    if s.eq_ignore_ascii_case("auto") {
        Some("auto".into())
    } else {
        hex_color(s)
    }
}

pub(crate) fn validate_decorations(
    borders: &PropChange<PageBorders>,
    background: &PropChange<String>,
    numbering: &PropChange<LineNumbering>,
) -> Result<(), DocxError> {
    if let PropChange::Set(b) = borders {
        if b.space_pt.is_some_and(|v| v > 31) {
            return invalid("page border spacing must be 0..=31 points".into());
        }
        for (name, edge) in b.sides() {
            if let Some(edge) = edge {
                crate::para_box::validate_border_style(name, &edge.style)?;
                if edge
                    .color
                    .as_ref()
                    .is_some_and(|c| border_color(c).is_none())
                {
                    return invalid(format!("{name} border color must be 6 hex digits or auto"));
                }
            }
        }
    }
    if let PropChange::Set(color) = background {
        if hex_color(color).is_none() {
            return invalid("page background must be 6 hex digits".into());
        }
    }
    if let PropChange::Set(n) = numbering {
        if n.count_by.is_some_and(|v| !(1..=100).contains(&v)) {
            return invalid("line count_by must be 1..=100".into());
        }
        if n.start.is_some_and(|v| !(1..=32768).contains(&v)) {
            return invalid("line start must be 1..=32768".into());
        }
    }
    Ok(())
}

fn border_xml(raw: Option<&str>, b: &PageBorders, part: &str) -> Result<String, DocxError> {
    let offset = match b.offset_from {
        PageBorderOffset::Page => "page",
        PageBorderOffset::Text => "text",
    };
    let display = match b.display {
        PageBorderDisplay::AllPages => "allPages",
        PageBorderDisplay::FirstPage => "firstPage",
        PageBorderDisplay::NotFirstPage => "notFirstPage",
    };
    let z = match b.z_order {
        PageBorderZOrder::Front => "front",
        PageBorderZOrder::Back => "back",
    };
    let borders = patch_element(
        raw,
        "pgBorders",
        &[
            ("offsetFrom", Some(offset.into())),
            ("display", Some(display.into())),
            ("zOrder", Some(z.into())),
        ],
    )?;
    let kids = children(&borders, part)?;
    let mut sets = Vec::new();
    let attributes_only = b.sides().iter().all(|(_, side)| side.is_none());
    for (name, side) in b.sides() {
        let old = kids
            .iter()
            .find(|k| k.name == name)
            .map(|k| &borders[k.range.clone()]);
        let mut changes = Vec::new();
        if let Some(spec) = side {
            changes.push(("val", Some(spec.style.clone())));
            changes.push(("sz", spec.size_eighths_pt.map(|s| s.to_string())));
            changes.push(("color", spec.color.as_deref().and_then(border_color)));
        } else if !attributes_only || old.is_none() {
            sets.push((name, String::new()));
            continue;
        }
        if let Some(space) = b.space_pt {
            changes.push(("space", Some(space.to_string())));
        }
        sets.push((name, patch_element(old, name, &changes)?));
    }
    Ok(splice_props_container(
        Some(&borders),
        "w:pgBorders",
        &["top", "left", "bottom", "right"],
        &sets,
    ))
}

pub(crate) fn set_decorations(
    batch: &mut Batch<'_>,
    xml: &str,
    section_index: Option<usize>,
    borders: &PropChange<PageBorders>,
    background: &PropChange<String>,
    align: &PropChange<PageVerticalAlign>,
    numbering: &PropChange<LineNumbering>,
) -> Result<String, DocxError> {
    let part = batch.main;
    let mut edits = Vec::new();
    let root = children(xml, part)?;
    let body = root
        .iter()
        .find(|k| k.ns == Ns::W && k.name == "body")
        .ok_or_else(|| xml_err(part, "missing body"))?;
    if section_index.is_some() || !borders.is_keep() || !align.is_keep() || !numbering.is_keep() {
        let empty = xml[body.range.clone()].ends_with("/>");
        let (range, raw) = if empty {
            if section_index.unwrap_or(0) != 0 {
                return invalid("an empty body has only section 0".into());
            }
            (body.range.end - 2..body.range.end, None)
        } else {
            let spans = find_section_spans(xml, part)?;
            let span = resolve_target_section(&spans, section_index)?;
            (span.range(), span.raw(xml))
        };
        let source = raw.unwrap_or("<w:sectPr/>");
        let kids = children(source, part)?;
        let old = |name: &str| {
            kids.iter()
                .find(|k| k.name == name)
                .map(|k| &source[k.range.clone()])
        };
        let mut sets = Vec::new();
        match borders {
            PropChange::Set(b) => sets.push(("pgBorders", border_xml(old("pgBorders"), b, part)?)),
            PropChange::Clear => sets.push(("pgBorders", String::new())),
            PropChange::Keep => {}
        }
        match align {
            PropChange::Set(v) => {
                let val = match v {
                    PageVerticalAlign::Top => "top",
                    PageVerticalAlign::Center => "center",
                    PageVerticalAlign::Both => "both",
                    PageVerticalAlign::Bottom => "bottom",
                };
                sets.push((
                    "vAlign",
                    patch_element(old("vAlign"), "vAlign", &[("val", Some(val.into()))])?,
                ));
            }
            PropChange::Clear => sets.push(("vAlign", String::new())),
            PropChange::Keep => {}
        }
        match numbering {
            PropChange::Set(n) => {
                let restart = n.restart.map(|r| match r {
                    LineNumberRestart::NewPage => "newPage",
                    LineNumberRestart::NewSection => "newSection",
                    LineNumberRestart::Continuous => "continuous",
                });
                let changes = [
                    ("countBy", n.count_by.map(|v| v.to_string())),
                    ("start", n.start.map(|v| (v - 1).to_string())),
                    ("distance", n.distance_twips.map(|v| v.to_string())),
                    ("restart", restart.map(str::to_string)),
                ];
                sets.push((
                    "lnNumType",
                    patch_element(old("lnNumType"), "lnNumType", &changes)?,
                ));
            }
            PropChange::Clear => sets.push(("lnNumType", String::new())),
            PropChange::Keep => {}
        }
        sets.retain(|(name, change)| !change.is_empty() || old(name).is_some());
        if !sets.is_empty() {
            let sect = splice_props_container(raw, "w:sectPr", SECT_ORDER, &sets);
            let sect = if empty {
                format!(">{sect}</w:body>")
            } else {
                sect
            };
            edits.push((range, sect));
        }
    }
    if !background.is_keep() {
        let bg = root
            .iter()
            .find(|k| k.ns == Ns::W && k.name == "background");
        if let PropChange::Set(color) = background {
            let at = body.range.start;
            let range = bg.map_or(at..at, |k| k.range.clone());
            let new = patch_element(
                bg.map(|k| &xml[k.range.clone()]),
                "background",
                &[
                    ("color", hex_color(color)),
                    ("themeColor", None),
                    ("themeTint", None),
                    ("themeShade", None),
                ],
            )?;
            edits.push((range, new));
            display_background(batch, true)?;
        } else {
            if let Some(k) = bg {
                crate::orphan_gc::record_span(batch, xml, &k.range)?;
                edits.push((k.range.clone(), String::new()));
            }
            display_background(batch, false)?;
        }
    }
    Ok(splice(xml, edits))
}

fn display_background(batch: &mut Batch<'_>, enable: bool) -> Result<(), DocxError> {
    let mut settings = if enable {
        batch.ensure_settings_part()?
    } else {
        let rels = batch.main_rels()?;
        let part = match rels.iter().find(|r| r.rel_type.ends_with("/settings")) {
            Some(rel) => bitefoundry_opc::resolve_rel_target(batch.main, &rel.target)?,
            None => format!("{}settings.xml", batch.main_dir()),
        };
        if !batch.has_part_pending(&part) {
            return Ok(());
        }
        headers_footers::read_staged_xml(batch, &part)?
    };
    let tag = "displayBackgroundShape";
    let kids = children(&settings.xml, &settings.part)?;
    let old = kids.iter().find(|k| k.name == tag);
    if let Some(k) = old {
        if enable && on(k.attr("val")) {
            return Ok(());
        }
    } else if !enable {
        return Ok(());
    }
    let new = if enable {
        patch_element(
            old.map(|k| &settings.xml[k.range.clone()]),
            tag,
            &[("val", None)],
        )?
    } else {
        String::new()
    };
    if let Some(at) = settings.xml.trim_end().strip_suffix("/>").map(str::len) {
        settings
            .xml
            .replace_range(at..at + 2, &format!(">{new}</w:settings>"));
    } else {
        settings.xml = splice_props_container(
            Some(&settings.xml),
            "w:settings",
            SETTINGS_ORDER,
            &[(tag, new)],
        );
    }
    settings.save(batch);
    Ok(())
}
