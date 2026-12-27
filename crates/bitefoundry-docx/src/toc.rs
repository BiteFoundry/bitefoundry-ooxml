//! Updating an existing table of contents: the cached entries between the TOC field's separate
//! and end marks are replaced by fresh TOC paragraphs. The field's begin, instruction (switches
//! as written), separate and end runs, a <w:sdt> wrapper around it and everything outside the
//! field stay byte for byte.

use crate::edit::EditRoot;
use crate::fields::{esc_attr, has_switch, scan_story, switch_arg, tokenize};
use crate::fields::{FieldKind, ParaScan, RawField, StoryScan, Tok, Wml, SEPARATE};
use crate::fill::illegal_xml_char;
use crate::page_setup::children;
use crate::reader::{next, related_part, xml_reader, Ns};
use crate::sdt::{locked_content_ranges, point_in_locked_sdt};
use crate::types::{DocxError, EditOptions};
use crate::DocxDocument;
use bitefoundry_opc::PackagePatch;
use quick_xml::events::{BytesStart, Event};
use std::collections::BTreeSet;
use std::ops::Range;
use std::path::Path;

/// The first TOC field of the main part.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TocInfo {
    /// The instruction after TOC as written, e.g. \o "1-3" \h \z \u.
    pub switches: String,
    /// Heading levels of \o "min-max": 1 to 3 without the switch, 1 to 9 for a bare \o.
    pub min_level: u8,
    pub max_level: u8,
    /// Whether entries link to their headings (\h).
    pub use_hyperlinks: bool,
    /// Whether the field is inside a <w:sdt> content control.
    pub sdt_wrapped: bool,
    /// Paragraphs of the cached result that show text.
    pub existing_entries: usize,
}

/// One entry to write into the table of contents.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TocEntryInput {
    /// 1 to 9; the paragraph gets the style toc N.
    pub level: u8,
    pub text: String,
    /// Bookmark on the heading. Under \h the entry links to it and its page number is a
    /// PAGEREF field to it.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub bookmark: Option<String>,
    /// The page number as shown, e.g. 1, ii, 10.
    pub page_label: String,
    /// Path of the heading paragraph (e.g. /body/p[4]). When the main part has no bookmark
    /// named bookmark yet, one is put around this paragraph's content.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub heading_path: Option<String>,
}

fn invalid(message: impl Into<String>) -> DocxError {
    DocxError::InvalidEdit(message.into())
}

pub(crate) fn locate(scan: &StoryScan) -> Option<&RawField> {
    let is_toc = |f: &&RawField| f.simple.is_none() && matches!(f.kind, FieldKind::Toc { .. });
    scan.fields.iter().find(is_toc)
}

/// A paragraph holding an empty TOC field for heading levels min to max, for the main part
/// xml. [locate] only ever finds the first TOC field, so a second one is refused.
pub(crate) fn field_paragraph(
    part: &str,
    xml: &str,
    (min, max): (u8, u8),
    hyperlinks: bool,
) -> Result<String, DocxError> {
    if locate(&scan_story(part, xml, "body", "/body")?).is_some() {
        return Err(invalid(
            "document already has a TOC field; use toc update instead",
        ));
    }
    let h = if hyperlinks { " \\h" } else { "" };
    Ok(format!(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \o "{min}-{max}"{h} \z \u </w:instrText></w:r>{SEPARATE}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#
    ))
}

pub(crate) fn info(scan: &StoryScan, field: &RawField) -> TocInfo {
    let switches = match &field.kind {
        FieldKind::Toc { switches } => switches.clone(),
        _ => String::new(),
    };
    let toks = tokenize(&switches);
    let (mut min_level, mut max_level) = (1, 3);
    if has_switch(&toks, "\\o") {
        let range = switch_arg(&toks, "\\o").and_then(|r| r.split_once('-'));
        let parsed =
            range.and_then(|(a, b)| Some((a.trim().parse().ok()?, b.trim().parse().ok()?)));
        (min_level, max_level) = parsed.unwrap_or((1, 9));
    }
    TocInfo {
        min_level,
        max_level,
        use_hyperlinks: has_switch(&toks, "\\h"),
        sdt_wrapped: field.start_para.is_some_and(|p| scan.paras[p].in_sdt),
        existing_entries: field.result_paras,
        switches,
    }
}

pub(crate) fn inspect(doc: &DocxDocument) -> Option<TocInfo> {
    let xml = doc.package.read_part_xml_utf8(&doc.main_part).ok()?;
    let scan = scan_story(&doc.main_part, &xml, "body", "/body").ok()?;
    locate(&scan).map(|field| info(&scan, field))
}

pub(crate) fn update_bytes(
    doc: &DocxDocument,
    entries: &[TocEntryInput],
    opts: &EditOptions,
) -> Result<(Vec<u8>, usize), DocxError> {
    let patch = build_patch(doc, entries, opts)?;
    Ok((doc.package.save_patched_to_bytes(&patch)?, entries.len()))
}

pub(crate) fn update_save(
    doc: &DocxDocument,
    dst: &Path,
    entries: &[TocEntryInput],
    opts: &EditOptions,
) -> Result<usize, DocxError> {
    let patch = build_patch(doc, entries, opts)?;
    doc.package.save_patched(dst, &patch)?;
    Ok(entries.len())
}

/// What a new result replaces: from the end of the separate run to the start of the end run.
pub(crate) struct Bounds {
    from: usize,
    /// whether the field has no separate run, so that one must be written
    lead: bool,
    /// paragraphs the replaced part starts and ends in
    open: usize,
    close: usize,
}

/// `None` when the marks are not in runs directly inside sibling paragraphs: replacing what is
/// between them would not leave well-formed XML.
pub(crate) fn bounds(scan: &StoryScan, field: &RawField) -> Option<Bounds> {
    let end = &scan.runs[field.end];
    let (from, lead, opener) = match field.sep {
        Some(sep) => (scan.runs[sep].span.end, false, &scan.runs[sep]),
        None => (end.span.start, true, end),
    };
    let (open_at, close_at) = (opener.para?, end.para?);
    let (open, close) = (&scan.paras[open_at], &scan.paras[close_at]);
    let nested = opener.parent != open.id || end.parent != close.id || open.parent != close.parent;
    let one_run = field.sep.is_none() && field.begin == field.end;
    (!nested && !one_run && from <= end.span.start).then_some(Bounds {
        from,
        lead,
        open: open_at,
        close: close_at,
    })
}

/// Whether the entries of `field` hold anything a rewrite would lose: a content control, a
/// drawing, a note or comment mark, or a field that is locked or not one generated there. Those
/// are, under \h only, PAGEREF bookmark \h and HYPERLINK \l "bookmark", quoted just so, with no
/// other switch than a final \* MERGEFORMAT, to a heading's bookmark: one Word made (_Toc...) or
/// one of `entries`.
pub(crate) fn holds_protected(
    xml: &str,
    scan: &StoryScan,
    field: &RawField,
    entries: &[TocEntryInput],
) -> bool {
    const HELD: [&str; 8] = [
        "sdt>",
        "drawing>",
        "pict>",
        "object>",
        "AlternateContent>",
        "footnoteReference ",
        "endnoteReference ",
        "commentReference ",
    ];
    let (span, inner) = (field.span(scan), &xml[field.span(scan)]);
    let held = |tag: &&str| {
        let mut found = inner.match_indices(*tag);
        found.any(|(at, _)| inner[..at].ends_with([':', '<', '/']))
    };
    let links = info(scan, field).use_hyperlinks;
    let heading = |name: &str| {
        let mut known = entries.iter().filter_map(|e| e.bookmark.as_deref());
        name.starts_with("_Toc") || known.any(|b| b == name)
    };
    let is = |tok: &Tok, word: &str| !tok.quoted && tok.text.eq_ignore_ascii_case(word);
    let generated = |f: &RawField| {
        let toks = tokenize(&f.instr);
        let args = match toks.get(1..).unwrap_or_default() {
            [args @ .., star, format] if is(star, "\\*") && is(format, "MERGEFORMAT") => args,
            args => args,
        };
        // any other switch or argument asks for something the new entries do not show
        let target = match (&f.kind, args) {
            (FieldKind::PageRef { .. }, [name, h]) if !name.quoted && is(h, "\\h") => name,
            (FieldKind::Other(k), [l, name]) if k == "HYPERLINK" && is(l, "\\l") && name.quoted => {
                name
            }
            _ => return false,
        };
        links && heading(&target.text)
    };
    let mut nested = scan
        .fields
        .iter()
        .filter(|f| f.at > span.start && f.at < span.end);
    HELD.iter().any(held) || nested.any(|f| f.locked || !generated(f))
}

/// The insertion points of a bookmark around the content of `heading`.
fn bookmark_points(xml: &str, heading: &ParaScan) -> (usize, usize) {
    let close_tag = xml[heading.span.clone()].rfind("</");
    let stop = heading.span.start + close_tag.unwrap_or(heading.span.len());
    (heading.head_end(), stop)
}

fn heading<'s>(scan: &'s StoryScan, path: &str) -> Option<&'s ParaScan> {
    scan.paras.iter().find(|p| p.tracked && p.path == path)
}

/// The first heading whose new bookmark would start or end inside a locked content control.
pub(crate) fn locked_heading<'e>(
    xml: &str,
    scan: &StoryScan,
    entries: &'e [TocEntryInput],
    locked: &[Range<usize>],
) -> Option<&'e str> {
    entries.iter().find_map(|entry| {
        let (name, path) = (entry.bookmark.as_ref()?, entry.heading_path.as_deref()?);
        if scan.bookmarks.iter().any(|b| b.name == *name) {
            return None;
        }
        let (start, stop) = bookmark_points(xml, heading(scan, path)?);
        let hit = point_in_locked_sdt(locked, start) || point_in_locked_sdt(locked, stop);
        hit.then_some(path)
    })
}

pub(crate) fn build_patch(
    doc: &DocxDocument,
    entries: &[TocEntryInput],
    opts: &EditOptions,
) -> Result<PackagePatch, DocxError> {
    crate::protection::check_rewrite_allowed(doc.protection(), opts, "toc update")?;
    let part = doc.main_part.as_str();
    let xml = doc.package.read_part_xml_utf8(part)?;
    let scan = scan_story(part, &xml, "body", "/body")?;
    let field =
        locate(&scan).ok_or_else(|| invalid("document has no existing TOC field to update"))?;
    let locked = locked_content_ranges(&xml, part, EditRoot::Body)?;
    if let Some(path) = locked_heading(&xml, &scan, entries, &locked) {
        return Err(invalid(format!(
            "{path}: the heading's bookmark would go inside a content control locked against content changes (w:lock)"
        )));
    }
    let mut patch = PackagePatch::default();
    let xml = rewrite(doc, &xml, &scan, field, entries, false, &mut patch)?;
    patch.replace(part, xml.into_bytes());
    if opts.strip_signatures && doc.outline.digitally_signed {
        patch.strip_signatures();
    }
    crate::protection::strip_if_forced(doc, opts, &mut patch)?;
    Ok(patch)
}

/// The namespace declarations of the start tag `tag`, each as written after a space.
fn declarations(tag: &str) -> String {
    let inner = tag.trim_start_matches('<').trim_end_matches('>');
    let name = inner.split([' ', '\t', '\r', '\n']).next();
    let start = BytesStart::from_content(inner, name.map_or(0, str::len));
    let mut out = String::new();
    for a in start.attributes().flatten() {
        let key = a.key.as_ref();
        if key != "xmlns" && !key.starts_with("xmlns:") {
            continue;
        }
        let quote = if a.value.contains('"') { '\'' } else { '"' };
        out.push_str(&format!(" {key}={quote}{}{quote}", a.value));
    }
    out
}

/// Whether `range` of the part `xml` holds a section's properties, whatever their prefix.
fn holds_section(xml: &str, part: &str, range: &Range<usize>) -> Result<bool, DocxError> {
    // the reader skips a leading BOM without counting it
    let bom = if xml.starts_with('\u{feff}') { 3 } else { 0 };
    let mut reader = xml_reader(&xml[bom..]);
    loop {
        let at = reader.buffer_position() as usize + bom;
        if at >= range.end {
            return Ok(false);
        }
        match next(&mut reader, part)? {
            (Ns::W, Event::Start(e) | Event::Empty(e))
                if at >= range.start && e.local_name().as_ref() == "sectPr" =>
            {
                return Ok(true)
            }
            (_, Event::Eof) => return Ok(false),
            _ => {}
        }
    }
}

/// The main part `xml` with `entries` as the result of its TOC `field` and a bookmark around each
/// heading that needs one; missing TOC styles go into `patch`. `clear_dirty` takes the field's
/// w:dirty mark off.
pub(crate) fn rewrite(
    doc: &DocxDocument,
    xml: &str,
    scan: &StoryScan,
    field: &RawField,
    entries: &[TocEntryInput],
    clear_dirty: bool,
    patch: &mut PackagePatch,
) -> Result<String, DocxError> {
    for (i, entry) in entries.iter().enumerate() {
        let texts = [
            Some(&entry.text),
            Some(&entry.page_label),
            entry.bookmark.as_ref(),
        ];
        let illegal = |t: &String| t.chars().any(|c| illegal_xml_char(&c));
        if !(1..=9).contains(&entry.level) || texts.into_iter().flatten().any(illegal) {
            return Err(invalid(format!(
                "TOC entry {} needs a level from 1 to 9 and text XML 1.0 can carry",
                i + 1
            )));
        }
    }
    let toc = info(scan, field);

    let bounds = bounds(scan, field).ok_or_else(|| {
        invalid("the TOC field's separate and end marks are not in runs directly inside sibling paragraphs; nothing written")
    })?;
    let (from, end) = (bounds.from, &scan.runs[field.end]);
    let (open, close) = (&scan.paras[bounds.open], &scan.paras[bounds.close]);
    let (w, a) = (&scan.wml.tag, &scan.wml.attr);
    // the tags written here pair with those of the opening paragraph
    let p = xml[open.span.start + 1..].split([' ', '\t', '\r', '\n', '>']);
    let p = p.into_iter().next().unwrap_or("w:p");
    // what follows in a reopened paragraph may use the prefixes the opening one declares
    let declared = declarations(&xml[open.span.start..open.open_end]);
    let reopen = format!("</{p}><{p}{declared}>");

    let style_ids = toc_styles(doc, entries, patch)?;
    let section = &doc.sections[0];
    let margins = section.margins.left_twips + section.margins.right_twips;
    let tab = match section.width_twips.saturating_sub(margins) {
        0 => 9026,
        width => width,
    };
    let style = |level: u8| {
        format!(
            r#"<{w}pStyle {a}val="{}"/>"#,
            style_ids[usize::from(level) - 1]
        )
    };
    let ppr = |level: u8| {
        format!(
            r#"<{w}pPr>{}<{w}tabs><{w}tab {a}val="right" {a}leader="dot" {a}pos="{tab}"/></{w}tabs></{w}pPr>"#,
            style(level)
        )
    };

    // The opening paragraph keeps begin, instruction and separate and shows the first entry;
    // every later entry is a paragraph of its own; the closing paragraph holds the end run.
    let mut result = match bounds.lead {
        true => scan.wml.separate(),
        false => String::new(),
    };
    for (i, entry) in entries.iter().enumerate() {
        if i > 0 {
            result.push_str(&reopen);
            result.push_str(&ppr(entry.level));
        }
        result.push_str(&entry_xml(entry, toc.use_hyperlinks, &scan.wml));
    }
    if bounds.open != bounds.close {
        result.push_str(&format!("</{p}>"));
        result.push_str(&xml[close.span.start..close.head_end()]);
    } else if !entries.is_empty() {
        result.push_str(&reopen);
    }
    let mut edits = vec![(from..end.span.start, result)];
    let dirty = field.dirty.clone().filter(|_| clear_dirty);
    edits.extend(dirty.map(|range| (range, String::new())));
    if let Some(first) = entries.first() {
        let range = open.ppr.clone().unwrap_or(open.open_end..open.open_end);
        let styled = xml[range.clone()].contains(&style(first.level));
        if !styled && !holds_section(xml, &doc.main_part, &range)? {
            edits.push((range, ppr(first.level)));
        }
    }

    let mut names: BTreeSet<&str> = scan.bookmarks.iter().map(|b| b.name.as_str()).collect();
    let ids = scan
        .bookmarks
        .iter()
        .filter_map(|b| b.id.parse::<u64>().ok());
    let mut next_id = ids.max().map_or(0, |id| id + 1);
    for entry in entries {
        let (Some(name), Some(path)) = (&entry.bookmark, &entry.heading_path) else {
            continue;
        };
        if !names.insert(name) {
            continue;
        }
        let heading = heading(scan, path).ok_or_else(|| DocxError::TargetNotFound(path.clone()))?;
        let in_toc = heading.span.start < end.span.start && from < heading.span.end;
        if heading.empty || in_toc {
            return Err(invalid(format!(
                "{path}: a heading to bookmark must have content and lie outside the TOC"
            )));
        }
        let (start, stop) = bookmark_points(xml, heading);
        let name = esc_attr(name);
        let opening = format!(r#"<{w}bookmarkStart {a}id="{next_id}" {a}name="{name}"/>"#);
        let closing = format!(r#"<{w}bookmarkEnd {a}id="{next_id}"/>"#);
        if start == stop {
            edits.push((start..stop, opening + &closing));
        } else {
            edits.extend([(start..start, opening), (stop..stop, closing)]);
        }
        next_id += 1;
    }

    Ok(crate::edit::splice(xml, edits))
}

/// The runs of one entry: its text, a tab and the page number. Under \h an entry with a
/// bookmark is a link to it whose page number is a PAGEREF field.
fn entry_xml(entry: &TocEntryInput, hyperlinks: bool, wml: &Wml) -> String {
    let (w, a) = (&wml.tag, &wml.attr);
    let text = wml.run("", &entry.text) + &format!("<{w}r><{w}tab/></{w}r>");
    let page = wml.run("", &entry.page_label);
    match entry.bookmark.as_deref().filter(|_| hyperlinks) {
        Some(bookmark) => {
            let (name, separate) = (esc_attr(bookmark), wml.separate());
            format!(
                r#"<{w}hyperlink {a}anchor="{name}" {a}history="1">{text}<{w}r><{w}fldChar {a}fldCharType="begin"/></{w}r><{w}r><{w}instrText xml:space="preserve"> PAGEREF {name} \h </{w}instrText></{w}r>{separate}{page}<{w}r><{w}fldChar {a}fldCharType="end"/></{w}r></{w}hyperlink>"#
            )
        }
        None => text + &page,
    }
}

/// The style id to use for each TOC level. A level the entries use that the styles part has
/// neither by name (toc N) nor by id (TOCN) gets a style appended there; a document with no
/// styles part is left without one.
fn toc_styles(
    doc: &DocxDocument,
    entries: &[TocEntryInput],
    patch: &mut PackagePatch,
) -> Result<[String; 9], DocxError> {
    let mut ids: [String; 9] = std::array::from_fn(|i| format!("TOC{}", i + 1));
    let found = related_part(&doc.package, &doc.main_part, "/styles")?;
    let Some(part) = found.filter(|p| doc.package.has_part(p)) else {
        return Ok(ids);
    };
    let whole = doc.package.read_part_xml_utf8(&part)?;
    let xml = whole.trim_start_matches('\u{feff}');
    let kids = children(xml, &part)?;
    let wml = Wml::of_part(xml, &part)?;
    let (w, a) = (&wml.tag, &wml.attr);
    let styles = kids.iter().filter(|k| k.name == "style");
    let styles: Vec<(&str, String)> = styles
        .map(|k| {
            let source = xml[k.range.clone()].to_ascii_lowercase();
            (k.attr("styleId").unwrap_or_default(), source)
        })
        .collect();
    let based_on = match styles.iter().any(|s| s.0 == "Normal") {
        true => format!(r#"<{w}basedOn {a}val="Normal"/><{w}next {a}val="Normal"/>"#),
        false => String::new(),
    };
    let mut added = String::new();
    for level in 1..=9u8 {
        if !entries.iter().any(|e| e.level == level) {
            continue;
        }
        let id = &mut ids[usize::from(level) - 1];
        let name = format!("<{w}name {a}val=\"toc {level}\"").to_ascii_lowercase();
        let by_name = styles.iter().find(|s| s.1.contains(&name));
        if let Some(style) = by_name.or_else(|| styles.iter().find(|s| s.0 == id.as_str())) {
            *id = style.0.to_string();
            continue;
        }
        let indent = 220 * (u32::from(level) - 1);
        added.push_str(&format!(
            r#"<{w}style {a}type="paragraph" {a}styleId="{id}"><{w}name {a}val="toc {level}"/>{based_on}<{w}uiPriority {a}val="39"/><{w}unhideWhenUsed/><{w}pPr><{w}spacing {a}after="100"/><{w}ind {a}left="{indent}"/></{w}pPr></{w}style>"#
        ));
    }
    if let (false, Some(at)) = (added.is_empty(), xml.rfind("</")) {
        let at = at + (whole.len() - xml.len());
        let mut whole = whole.clone();
        whole.insert_str(at, &added);
        patch.replace(part, whole.into_bytes());
    }
    Ok(ids)
}
