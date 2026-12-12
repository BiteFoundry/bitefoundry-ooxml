//! Header/footer story loader, surgical slot writer (`Set` / `Clear` / `Inherit`), and dynamic
//! page field (`PAGE`, `NUMPAGES`, `SECTIONPAGES`) instruction parser.

use crate::edit::{gen_rpr, jc, run_xml, splice, splice_props_container, Batch, REL};
use crate::orphan_gc::DetachedCandidate;
use crate::page_setup::{children, find_section_spans, on, resolve_target_section, SECT_ORDER};
use crate::reader::{internal_targets, next, parse_story_blocks, xml_err, xml_reader};
use crate::reader::{RunProps, Styles};
use crate::types::{
    DocxError, HeaderFooterAction, HeaderFooterKind, HeaderFooterSlot, PageFieldKind,
    PageNumberStyle, ParagraphAlign, SectionSetup,
};
use bitefoundry_opc::OpcPackage;
use quick_xml::events::Event;

const WML: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";

/// ECMA-376 Transitional `CT_Settings` child order, up to the last child that comes before
/// `<w:evenAndOddHeaders>`.
pub(crate) const SETTINGS_ORDER: &[&str] = &[
    "writeProtection",
    "view",
    "zoom",
    "removePersonalInformation",
    "removeDateAndTime",
    "doNotDisplayPageBoundaries",
    "displayBackgroundShape",
    "printPostScriptOverText",
    "printFractionalCharacterWidth",
    "printFormsData",
    "embedTrueTypeFonts",
    "embedSystemFonts",
    "saveSubsetFonts",
    "saveFormsData",
    "mirrorMargins",
    "alignBordersAndEdges",
    "bordersDoNotSurroundHeader",
    "bordersDoNotSurroundFooter",
    "gutterAtTop",
    "hideSpellingErrors",
    "hideGrammaticalErrors",
    "activeWritingStyle",
    "proofState",
    "formsDesign",
    "attachedTemplate",
    "linkStyles",
    "stylePaneFormatFilter",
    "stylePaneSortMethod",
    "documentType",
    "mailMerge",
    "revisionView",
    "trackRevisions",
    "doNotTrackMoves",
    "doNotTrackFormatting",
    "documentProtection",
    "autoFormatOverride",
    "styleLockTheme",
    "styleLockQFSet",
    "defaultTabStop",
    "autoHyphenation",
    "consecutiveHyphenLimit",
    "hyphenationZone",
    "doNotHyphenateCaps",
    "showEnvelope",
    "summaryLength",
    "clickAndTypeStyle",
    "defaultTableStyle",
];

/// Parses a Word field instruction (`PAGE`, `NUMPAGES`, `SECTIONPAGES`, ignoring leading/trailing
/// whitespace and switches such as `\* MERGEFORMAT`).
pub(crate) fn parse_page_field_instr(instr: &str) -> Option<PageFieldKind> {
    let keyword = instr.split_whitespace().next()?;
    if keyword.eq_ignore_ascii_case("PAGE") {
        Some(PageFieldKind::Page)
    } else if keyword.eq_ignore_ascii_case("NUMPAGES") {
        Some(PageFieldKind::NumPages)
    } else if keyword.eq_ignore_ascii_case("SECTIONPAGES") {
        Some(PageFieldKind::SectionPages)
    } else {
        None
    }
}

pub(crate) fn load_headers_footers(
    package: &OpcPackage,
    main_part: &str,
    styles: &Styles,
    sections: &mut [SectionSetup],
) -> Result<(), DocxError> {
    let targets = internal_targets(package, main_part)?;
    for section in sections {
        let refs = section.header_refs.iter_mut();
        for hf in refs.chain(section.footer_refs.iter_mut()) {
            let Some(part) = targets.get(&hf.rel_id) else {
                continue;
            };
            hf.part_path = part.clone();
            if package.has_part(part) {
                let root = match hf.kind {
                    HeaderFooterKind::Header => "hdr",
                    HeaderFooterKind::Footer => "ftr",
                };
                let xml = package.read_part_xml_utf8(part)?;
                hf.blocks = parse_story_blocks(package, part, &xml, styles, root)?;
            }
        }
    }
    Ok(())
}

/// A complex field whose cached result is `1`; Word recomputes it on open.
fn field(instr: &str) -> String {
    format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    )
}

/// The single paragraph of a header or footer written by [`HeaderFooterAction::Set`].
fn story_paragraph(action: &HeaderFooterAction) -> Option<String> {
    let HeaderFooterAction::Set {
        text_runs,
        align,
        page_numbers,
    } = action
    else {
        return None;
    };
    let centered = *page_numbers == Some(PageNumberStyle::PlainCenter);
    let align = align.or(centered.then_some(ParagraphAlign::Center));
    let mut inner = align.map_or(String::new(), |a| format!("<w:pPr>{}</w:pPr>", jc(a)));
    for run in text_runs {
        inner += &run_xml(&gen_rpr(run, &RunProps::default()), &run.text, "t");
    }
    match page_numbers {
        Some(PageNumberStyle::PlainCenter) => inner += &field("PAGE"),
        Some(PageNumberStyle::PageOfTotal) => {
            let glued = |t: &str| !t.is_empty() && !t.ends_with(char::is_whitespace);
            let lead = if text_runs.last().is_some_and(|r| glued(&r.text)) {
                " Page "
            } else {
                "Page "
            };
            inner += &run_xml("", lead, "t");
            inner += &field("PAGE");
            inner += &run_xml("", " of ", "t");
            inner += &field("NUMPAGES");
        }
        None => {}
    }
    Some(if inner.is_empty() {
        "<w:p/>".to_string()
    } else {
        format!("<w:p>{inner}</w:p>")
    })
}

/// Replaces, inserts or (for an empty `new`) removes the `<w:{tag} w:type="{slot}">` reference of
/// one `<w:sectPr>`. A new reference goes after the existing ones of its kind, headers first.
fn patch_reference(
    raw: Option<&str>,
    part: &str,
    tag: &str,
    slot: &str,
    new: &str,
) -> Result<String, DocxError> {
    let Some(raw) = raw.filter(|r| !r.ends_with("/>")) else {
        let open = raw.map_or("<w:sectPr", |r| r.trim_end_matches("/>"));
        return Ok(match new {
            "" => raw.unwrap_or_default().to_string(),
            _ => format!("{open}>{new}</w:sectPr>"),
        });
    };
    let kids = children(raw, part)?;
    let rank = |name: &str| SECT_ORDER.iter().position(|n| *n == name);
    let same = kids
        .iter()
        .find(|k| k.name == tag && k.attr("type").unwrap_or("default") == slot);
    let range = match same {
        Some(kid) => kid.range.clone(),
        None if new.is_empty() => return Ok(raw.to_string()),
        None => {
            let later = kids.iter().find(|k| rank(&k.name) > rank(tag));
            let at = later.map_or(raw.rfind("</").unwrap_or(raw.len()), |k| k.range.start);
            at..at
        }
    };
    Ok(splice(raw, vec![(range, new.to_string())]))
}

/// Turns `<w:evenAndOddHeaders/>` on in `word/settings.xml`, creating the part when needed.
fn enable_even_and_odd(batch: &mut Batch<'_>) -> Result<(), DocxError> {
    let mut settings = batch.ensure_settings_part()?;
    let kids = children(&settings.xml, &settings.part)?;
    let range = match kids.iter().find(|k| k.name == "evenAndOddHeaders") {
        Some(kid) if on(kid.attr("val")) => return Ok(()),
        Some(kid) => kid.range.clone(),
        None => {
            let later = |k: &&crate::page_setup::Kid| !SETTINGS_ORDER.contains(&k.name.as_str());
            let at = match kids.iter().find(later) {
                Some(kid) => kid.range.start,
                None => (settings.xml.rfind("</"))
                    .ok_or_else(|| xml_err(&settings.part, "no </w:settings> end tag"))?,
            };
            at..at
        }
    };
    settings.xml = splice(
        &settings.xml,
        vec![(range, "<w:evenAndOddHeaders/>".to_string())],
    );
    settings.save(batch);
    Ok(())
}

pub(crate) fn apply_set_header_footer(
    batch: &mut Batch<'_>,
    xml: &str,
    section_index: Option<usize>,
    kind: HeaderFooterKind,
    slot: HeaderFooterSlot,
    action: &HeaderFooterAction,
) -> Result<String, DocxError> {
    let spans = find_section_spans(xml, batch.part)?;
    let span = resolve_target_section(&spans, section_index)?;
    let (tag, root, stem) = match kind {
        HeaderFooterKind::Header => ("headerReference", "hdr", "header"),
        HeaderFooterKind::Footer => ("footerReference", "ftr", "footer"),
    };
    let slot_name = match slot {
        HeaderFooterSlot::Default => "default",
        HeaderFooterSlot::First => "first",
        HeaderFooterSlot::Even => "even",
    };
    // What the slot's own part holds afterwards; `None` leaves the slot without a reference. A
    // later section that is cleared gets a blank part, or it would show the previous section's.
    let body = match action {
        HeaderFooterAction::Clear if span.index > 0 => Some("<w:p/>".to_string()),
        _ => story_paragraph(action),
    };
    let mut edits = Vec::new();
    let mut reference = String::new();
    if let Some(body) = body {
        // Always a new part: the one referenced now may be shared with other sections.
        let dir = batch.part_dir();
        let free = |n: &usize| !batch.has_part_pending(&format!("{dir}{stem}{n}.xml"));
        let file = format!("{stem}{}.xml", (1..).find(free).unwrap_or_default());
        let story = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:{root} xmlns:w="{WML}" xmlns:r="{REL}">{body}</w:{root}>"#
        );
        batch.stage_part(format!("{dir}{file}"), story.into_bytes());
        let rel_id = batch.add_rel(&format!("{REL}/{stem}"), &file, false)?;
        batch.ensure_override(&format!("/{dir}{file}"), &format!("{CT}.{stem}+xml"))?;
        reference = format!(r#"<w:{tag} w:type="{slot_name}" r:id="{rel_id}"/>"#);
        if let Some(at) = unbound_r_prefix(xml, batch.part)? {
            edits.push((at..at, format!(r#" xmlns:r="{REL}""#)));
        }
    }
    // The reference this slot loses, if it has one: its part may be left without any user.
    let old = match span.raw(xml).filter(|r| !r.ends_with("/>")) {
        Some(raw) => children(raw, batch.part)?,
        None => Vec::new(),
    };
    let same = |k: &&crate::page_setup::Kid| {
        k.name == tag && k.attr("type").unwrap_or("default") == slot_name
    };
    if let Some(rel_id) = old.iter().find(same).and_then(|k| k.attr("id")) {
        batch.detached.push(DetachedCandidate {
            source_part: batch.part.to_string(),
            rel_id: rel_id.to_string(),
        });
    }
    let mut sect_pr = patch_reference(span.raw(xml), batch.part, tag, slot_name, &reference)?;
    if matches!(action, HeaderFooterAction::Set { .. }) {
        match slot {
            HeaderFooterSlot::First => {
                let title = [("titlePg", "<w:titlePg/>".to_string())];
                sect_pr = splice_props_container(Some(&sect_pr), "w:sectPr", SECT_ORDER, &title);
            }
            HeaderFooterSlot::Even => enable_even_and_odd(batch)?,
            HeaderFooterSlot::Default => {}
        }
    }
    edits.push((span.range(), sect_pr));
    Ok(splice(xml, edits))
}

/// Where to declare `xmlns:r` in the root start tag, when the root does not declare it.
fn unbound_r_prefix(xml: &str, part: &str) -> Result<Option<usize>, DocxError> {
    let mut reader = xml_reader(xml);
    loop {
        match next(&mut reader, part)?.1 {
            Event::Start(e) => {
                let bound = e
                    .attributes()
                    .flatten()
                    .any(|a| a.key.as_ref() == "xmlns:r");
                return Ok((!bound).then(|| reader.buffer_position() as usize - 1));
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}
