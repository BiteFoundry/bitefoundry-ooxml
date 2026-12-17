//! Header/footer story loader, surgical slot writer (`Set` / `Clear` / `Inherit`), and dynamic
//! page field (`PAGE`, `NUMPAGES`, `SECTIONPAGES`) instruction parser.

use crate::edit::EditRoot;
use crate::edit::{gen_rpr, jc, run_xml, splice, splice_props_container, Batch, StagedXml, REL};
use crate::orphan_gc::DetachedCandidate;
use crate::page_setup::{children, find_section_spans, on, resolve_target_section, SECT_ORDER};
use crate::reader::{internal_targets, next, parse_story_blocks, xml_err, xml_reader};
use crate::reader::{RunProps, Styles};
use crate::table_styles::{load_table_styles, resolve_part};
use crate::types::{
    DocxError, HeaderFooterAction, HeaderFooterKind, HeaderFooterSlot, PageFieldKind,
    PageNumberStyle, ParagraphAlign, SectionSetup,
};
use bitefoundry_opc::{rels_path_for, resolve_rel_target, strip_utf8_bom, OpcPackage};
use quick_xml::events::Event;
use std::collections::HashMap;
use HeaderFooterKind::{Footer, Header};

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
    let mut tables = None;
    let theme = &styles.theme;
    for section in sections {
        let refs = section.header_refs.iter_mut();
        for hf in refs.chain(section.footer_refs.iter_mut()) {
            let Some(part) = targets.get(&hf.rel_id) else {
                continue;
            };
            hf.part_path = part.clone();
            if package.has_part(part) {
                let root = match hf.kind {
                    Header => EditRoot::Header,
                    Footer => EditRoot::Footer,
                };
                let xml = package.read_part_xml_utf8(part)?;
                hf.watermark = crate::watermark::read_part(&xml, part)?;
                hf.blocks = parse_story_blocks(package, part, &xml, styles, root.container())?;
                if hf
                    .blocks
                    .iter()
                    .any(|b| matches!(b, crate::BodyBlock::Table(_)))
                {
                    let defs = match &tables {
                        Some(defs) => defs,
                        None => tables.insert(load_table_styles(package, main_part, theme)?),
                    };
                    hf.table_formats = resolve_part(part, &xml, root, &mut hf.blocks, theme, defs)?;
                }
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
    if let Some(at) = settings.xml.trim_end().strip_suffix("/>").map(str::len) {
        settings
            .xml
            .replace_range(at..at + 2, "><w:evenAndOddHeaders/></w:settings>");
        settings.save(batch);
        return Ok(());
    }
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
    let spans = find_section_spans(xml, batch.main)?;
    let span = resolve_target_section(&spans, section_index)?;
    let (tag, root, _) = names(kind);
    let slot_name = slot_name(slot);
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
        let story = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:{root} xmlns:w="{WML}" xmlns:r="{REL}">{body}</w:{root}>"#
        );
        let (rel_id, _) = new_story_part(batch, kind, None, &[], &story)?;
        reference = format!(r#"<w:{tag} w:type="{slot_name}" r:id="{rel_id}"/>"#);
        if let Some(at) = unbound_r_prefix(xml, batch.main)? {
            edits.push((at..at, format!(r#" xmlns:r="{REL}""#)));
        }
    }
    // The reference this slot loses, if it has one: its part may be left without any user.
    let old = match span.raw(xml).filter(|r| !r.ends_with("/>")) {
        Some(raw) => children(raw, batch.main)?,
        None => Vec::new(),
    };
    let same = |k: &&crate::page_setup::Kid| {
        k.name == tag && k.attr("type").unwrap_or("default") == slot_name
    };
    if let Some(rel_id) = old.iter().find(same).and_then(|k| k.attr("id")) {
        batch.detached.push(DetachedCandidate {
            source_part: batch.main.to_string(),
            rel_id: rel_id.to_string(),
        });
    }
    let mut sect_pr = patch_reference(span.raw(xml), batch.main, tag, slot_name, &reference)?;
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

fn names(kind: HeaderFooterKind) -> (&'static str, &'static str, &'static str) {
    match kind {
        Header => ("headerReference", "hdr", "header"),
        Footer => ("footerReference", "ftr", "footer"),
    }
}
fn slot_name(slot: HeaderFooterSlot) -> &'static str {
    match slot {
        HeaderFooterSlot::Default => "default",
        HeaderFooterSlot::First => "first",
        HeaderFooterSlot::Even => "even",
    }
}

/// The header/footer references and first-page switch of one section's `<w:sectPr>`.
#[derive(Default)]
pub(crate) struct Sect {
    pub(crate) refs: Vec<(HeaderFooterKind, String, String)>,
    title_pg: bool,
}

impl Sect {
    pub(crate) fn own(&self, kind: HeaderFooterKind, slot: &str) -> Option<&str> {
        self.refs
            .iter()
            .find(|r| r.0 == kind && r.1 == slot)
            .map(|r| r.2.as_str())
    }
    /// The header slots that show on this section's pages.
    pub(crate) fn slots(&self, even: bool) -> Vec<&'static str> {
        let more = [(self.title_pg, "first"), (even, "even")];
        let more = more.into_iter().filter(|m| m.0).map(|m| m.1);
        ["default"].into_iter().chain(more).collect()
    }
}

pub(crate) fn sections(xml: &str, part: &str) -> Result<Vec<Sect>, DocxError> {
    let mut sects = Vec::new();
    for span in find_section_spans(xml, part)? {
        let mut sect = Sect::default();
        let kids = match span.raw(xml) {
            Some(raw) => children(raw, part)?,
            None => Vec::new(),
        };
        for k in kids {
            match k.name.as_str() {
                "headerReference" | "footerReference" => {
                    let kind = if k.name == "headerReference" {
                        Header
                    } else {
                        Footer
                    };
                    let slot = k.attr("type").unwrap_or("default").to_string();
                    sect.refs
                        .push((kind, slot, k.attr("id").unwrap_or_default().to_string()));
                }
                "titlePg" => sect.title_pg = on(k.attr("val")),
                _ => {}
            }
        }
        sects.push(sect);
    }
    Ok(sects)
}

/// The relationship id of the story section i shows in slot: its own, or the one of the
/// nearest earlier section that has one.
pub(crate) fn effective<'s>(
    sects: &'s [Sect],
    i: usize,
    kind: HeaderFooterKind,
    slot: &str,
) -> Option<&'s str> {
    sects[..=i].iter().rev().find_map(|s| s.own(kind, slot))
}

pub(crate) fn resolved_main_rels(batch: &Batch<'_>) -> Result<HashMap<String, String>, DocxError> {
    Ok(batch
        .main_rels()?
        .into_iter()
        .filter_map(|r| Some((r.id, resolve_rel_target(batch.main, &r.target).ok()?)))
        .collect())
}

/// A part as the batch has it: its BOM and its text.
pub(crate) fn read_staged_xml(batch: &Batch<'_>, part: &str) -> Result<StagedXml, DocxError> {
    let bytes = batch
        .read_part_pending(part)?
        .ok_or_else(|| DocxError::TargetNotFound(part.to_string()))?;
    let (body, bom) = strip_utf8_bom(&bytes);
    let xml = String::from_utf8(body.to_vec()).map_err(|e| xml_err(part, e))?;
    Ok(StagedXml {
        part: part.into(),
        bom: bytes[..bom].to_vec(),
        xml,
    })
}

/// Whether the settings part turns `<w:evenAndOddHeaders>` on.
pub(crate) fn even_and_odd(batch: &Batch<'_>) -> Result<bool, DocxError> {
    let rels = batch.main_rels()?;
    let Some(rel) = rels.iter().find(|r| r.rel_type.ends_with("/settings")) else {
        return Ok(false);
    };
    let part = resolve_rel_target(batch.main, &rel.target)?;
    if !batch.has_part_pending(&part) {
        return Ok(false);
    }
    let kids = children(&read_staged_xml(batch, &part)?.xml, &part)?;
    let even = kids.iter().find(|k| k.name == "evenAndOddHeaders");
    Ok(even.is_some_and(|k| on(k.attr("val"))))
}

/// Adds a story part holding xml next to like (which it then shares the relationships of)
/// or next to the main part, and returns its relationship id and path.
pub(crate) fn new_story_part(
    batch: &mut Batch<'_>,
    kind: HeaderFooterKind,
    like: Option<&str>,
    bom: &[u8],
    xml: &str,
) -> Result<(String, String), DocxError> {
    let stem = names(kind).2;
    let dir = match like.map(|p| p.rsplit_once('/')) {
        Some(Some((dir, _))) => format!("{dir}/"),
        Some(None) => String::new(),
        None => batch.main_dir(),
    };
    let free = |n: &usize| !batch.has_part_pending(&format!("{dir}{stem}{n}.xml"));
    let file = format!("{stem}{}.xml", (1..).find(free).unwrap_or_default());
    let path = format!("{dir}{file}");
    if let Some(rels) = like.map(rels_path_for) {
        if let Some(bytes) = batch.read_part_pending(&rels)? {
            batch.stage_part(rels_path_for(&path), bytes);
        }
    }
    batch.stage_part(path.clone(), [bom, xml.as_bytes()].concat());
    let target = match dir == batch.main_dir() {
        true => file,
        false => format!("/{path}"),
    };
    let rel_id = batch.add_main_rel(&format!("{REL}/{stem}"), &target, false)?;
    batch.ensure_override(&format!("/{path}"), &format!("{CT}.{stem}+xml"))?;
    Ok((rel_id, path))
}

pub(crate) fn set_story_reference(
    xml: &str,
    part: &str,
    i: usize,
    kind: HeaderFooterKind,
    slot: &str,
    id: &str,
) -> Result<String, DocxError> {
    let spans = find_section_spans(xml, part)?;
    let span = resolve_target_section(&spans, Some(i))?;
    let tag = names(kind).0;
    let new = format!(r#"<w:{tag} w:type="{slot}" r:id="{id}"/>"#);
    let sect = patch_reference(span.raw(xml), part, tag, slot, &new)?;
    let mut edits = vec![(span.range(), sect)];
    if let Some(at) = unbound_r_prefix(xml, part)? {
        edits.push((at..at, format!(r#" xmlns:r="{REL}""#)));
    }
    Ok(splice(xml, edits))
}

fn blank(batch: &mut Batch<'_>, kind: HeaderFooterKind) -> Result<(String, String), DocxError> {
    let root = names(kind).1;
    let xml = format!(r#"<w:{root} xmlns:w="{WML}" xmlns:r="{REL}"><w:p/></w:{root}>"#);
    new_story_part(batch, kind, None, &[], &xml)
}

/// Resolve ownership against the pre-edit section references, including inactive explicit slots.
pub(crate) fn ensure_exclusive_story_part(
    batch: &mut Batch<'_>,
    xml: &str,
    section_index: Option<usize>,
    kind: HeaderFooterKind,
    slot: HeaderFooterSlot,
) -> Result<(String, StagedXml), DocxError> {
    let part = batch.main;
    let sects = sections(xml, part)?;
    let i = section_index.unwrap_or(sects.len() - 1);
    let section = sects
        .get(i)
        .ok_or_else(|| DocxError::InvalidEdit(format!("section {i} does not exist")))?;
    let even = even_and_odd(batch)?;
    let slot = slot_name(slot);
    let parts = resolved_main_rels(batch)?;
    let before = effective(&sects, i, kind, slot);
    let own = section.own(kind, slot);
    let source = before.and_then(|id| {
        parts
            .get(id)
            .filter(|p| batch.has_part_pending(p))
            .map(|p| (id, p))
    });
    let shared = source.is_some_and(|(_, path)| {
        sects.iter().enumerate().any(|(k, s)| {
            let same = |(other, name, id): (HeaderFooterKind, &str, &str)| {
                (k, other, name) != (i, kind, slot) && parts.get(id) == Some(path)
            };
            s.refs
                .iter()
                .any(|(other, name, id)| same((*other, name, id)))
                || [Header, Footer].into_iter().any(|other| {
                    s.slots(even).into_iter().any(|name| {
                        effective(&sects, k, other, name).is_some_and(|id| same((other, name, id)))
                    })
                })
        })
    });
    let first_on = slot == "first" && !section.title_pg;
    let even_on = slot == "even" && !even;
    if batch.protection == Some(crate::ProtectionKind::TrackedChanges) {
        let Some((_, path)) = source.filter(|_| own.is_some() && !shared && !first_on && !even_on)
        else {
            return Err(crate::protection::blocked(
                crate::ProtectionKind::TrackedChanges,
                "EditHeaderFooter needs an active, exclusive section reference".into(),
            ));
        };
        return Ok((xml.into(), read_staged_xml(batch, path)?));
    }

    let mut out = xml.to_string();
    let (id, path) = match source {
        Some((_, src)) if shared => {
            let old = read_staged_xml(batch, src)?;
            new_story_part(batch, kind, Some(src), &old.bom, &old.xml)?
        }
        Some((id, src)) => (id.into(), src.clone()),
        None => blank(batch, kind)?,
    };
    if own != Some(&id) {
        if let Some(old) = own {
            batch.detached.push(DetachedCandidate {
                source_part: part.into(),
                rel_id: old.into(),
            });
        }
        out = set_story_reference(&out, part, i, kind, slot, &id)?;
    }
    if sects
        .get(i + 1)
        .is_some_and(|s| s.own(kind, slot).is_none())
    {
        // Activation below pins the existing default directly when it supplies this even slot.
        let default_pin =
            even_on && before.is_none() && effective(&sects, i + 1, kind, "default").is_some();
        if !default_pin {
            let keep = match before {
                Some(id) => id.to_string(),
                None => blank(batch, kind)?.0,
            };
            out = set_story_reference(&out, part, i + 1, kind, slot, &keep)?;
        }
    }
    if first_on || even_on {
        // Activating a slot also changes the opposite story and, for even pages, every section.
        for k in 0..sects.len() {
            for other in [Header, Footer] {
                if (k, other) == (i, kind)
                    || (first_on && k != i)
                    || effective(&sects, k, other, slot).is_some()
                {
                    continue;
                }
                if let Some(id) = effective(&sects, k, other, "default") {
                    out = set_story_reference(&out, part, k, other, slot, id)?;
                }
            }
        }
        if first_on {
            let spans = find_section_spans(&out, part)?;
            let span = &spans[i];
            let sect = splice_props_container(
                span.raw(&out),
                "w:sectPr",
                SECT_ORDER,
                &[("titlePg", "<w:titlePg/>".into())],
            );
            out = splice(&out, vec![(span.range(), sect)]);
        } else {
            enable_even_and_odd(batch)?;
        }
    }
    Ok((out, read_staged_xml(batch, &path)?))
}
