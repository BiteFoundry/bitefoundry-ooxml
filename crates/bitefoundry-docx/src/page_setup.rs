//! Section break, page setup (`<w:sectPr>`), and `word/settings.xml` `evenAndOddHeaders` reader
//! and surgical writer.

use crate::edit::{invalid, splice_props_container, Batch};
use crate::reader::{next, related_part, xml_err, xml_reader, Mark, Ns, Tracker};
use crate::types::{
    ColumnSpec, DocxError, HeaderFooterKind, HeaderFooterRef, HeaderFooterSlot, PageMargins,
    PropChange, SectionBreakType, SectionColumns, SectionSetup,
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
    pub(crate) name: String,
    pub(crate) range: Range<usize>,
    attrs: Vec<(String, String)>,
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
        let (_, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        match event {
            Event::Start(e) | Event::Empty(e) if depth == 1 => {
                let attrs = e.attributes().flatten();
                kids.push(Kid {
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
        .map(|f| Some(f.0));
    let span = |(index, sect_pr)| SectionSpan {
        sect_pr,
        body_close,
        index,
    };
    Ok(breaks.chain([last]).enumerate().map(span).collect())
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

/// Whether `<w:compat><w:noColumnBalance/>` of the settings part is on: the columns of a
/// continuous section are then filled one after the other instead of being evened out.
pub(crate) fn parse_no_column_balance(
    package: &OpcPackage,
    main_part: &str,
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
    let flag = flags.iter().find(|k| k.name == "noColumnBalance");
    Ok(flag.is_some_and(|k| on(k.attr("val"))))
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
