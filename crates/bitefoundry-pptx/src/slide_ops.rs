//! Presentation edits against the staged relationship graph.
use crate::{types::*, xml_util::*, WorkingParts};
use bitefoundry_opc::{rels_path_for, rels_source, resolve_rel_target};
use std::{
    collections::{BTreeMap, BTreeSet, VecDeque},
    ops::Range,
};

pub(crate) const TREE: &str =
    r#"<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"#;
pub(crate) type Change = (Range<usize>, String);
pub(crate) fn nodes(root: &Element) -> impl Iterator<Item = &Element> {
    let mut todo = vec![root];
    std::iter::from_fn(move || {
        let n = todo.pop()?;
        todo.extend(n.children.iter().rev());
        Some(n)
    })
}
pub(crate) fn insert(
    xml: &str,
    parent: &Element,
    before: Option<&Element>,
    value: String,
) -> Change {
    if let Some(tag) = parent.open(xml).strip_suffix("/>") {
        let name = tag[1..].split_ascii_whitespace().next().unwrap();
        return (parent.range(), format!("{tag}>{value}</{name}>"));
    }
    let pos = before.map_or(parent.close, |n| n.span.start);
    (pos..pos, value)
}
pub(crate) fn append(xml: &str, parent: &Element, value: String) -> Change {
    insert(
        xml,
        parent,
        parent.children.iter().find(|c| c.name == "extLst"),
        value,
    )
}
pub(crate) fn extension(xml: &str, root: &Element, uri: &str, content: String) -> Change {
    let ext = format!(r#"<p:ext xmlns:p="{NS_PML}" uri="{uri}">{content}</p:ext>"#);
    match root.p("extLst") {
        Some(list) => append(xml, list, ext),
        None => append(
            xml,
            root,
            format!(r#"<p:extLst xmlns:p="{NS_PML}">{ext}</p:extLst>"#),
        ),
    }
}
pub(crate) fn related(w: &WorkingParts<'_>, src: &str, kind: &str) -> Result<Option<String>> {
    Ok(w.read_rels(src)?
        .iter()
        .find(|r| !r.is_external() && r.rel_type == kind)
        .map(|r| resolve_rel_target(src, &r.target))
        .transpose()?)
}
pub(crate) fn link(
    w: &mut WorkingParts<'_>,
    src: &str,
    kind: &str,
    target: &str,
) -> Result<String> {
    w.ensure_rel(src, kind, &format!("/{target}"), false)
}
pub(crate) fn slides(w: &WorkingParts<'_>, main: &str) -> Result<Vec<(u32, String, String)>> {
    let rels = w.read_rels(main)?;
    parse(&w.read_utf8(main)?)?
        .p("sldIdLst")
        .into_iter()
        .flat_map(|lst| &lst.children)
        .filter(|e| e.is(NS_PML, "sldId"))
        .map(|e| {
            let rid = e.attr_ns(NS_REL, "id").unwrap_or_default();
            let rel = rels
                .iter()
                .find(|r| !r.is_external() && r.id == rid && r.rel_type == REL_SLIDE)
                .ok_or_else(|| PptxError::NotFound(rid.into()))?;
            Ok((
                e.num("id")
                    .ok_or_else(|| PptxError::InvalidPptx("missing slide ID".into()))?,
                rid.to_owned(),
                resolve_rel_target(main, &rel.target)?,
            ))
        })
        .collect()
}
// Mirror a presentation insertion in the adjacent section. Moving an unsectioned
// slide keeps it unsectioned in decks with only partial section membership.
fn section_edits(
    xml: &str,
    root: &Element,
    id: u32,
    neighbor: Option<u32>,
    before: bool,
    moving: bool,
) -> Vec<Change> {
    let mut edits = vec![];
    for sections in nodes(root).filter(|n| n.is(NS_P14, "sectionLst")) {
        let lists: Vec<_> = sections
            .children
            .iter()
            .filter(|s| s.is(NS_P14, "section"))
            .filter_map(|s| s.child(NS_P14, "sldIdLst"))
            .collect();
        let find = |id: u32| {
            lists
                .iter()
                .flat_map(|l| &l.children)
                .find(|n| n.is(NS_P14, "sldId") && n.num("id") == Some(id))
        };
        let value = if moving {
            let Some(old) = find(id) else { continue };
            edits.push((old.range(), String::new()));
            xml[old.range()].to_owned()
        } else {
            format!(r#"<p14:sldId xmlns:p14="{NS_P14}" id="{id}"/>"#)
        };
        if let Some(anchor) = neighbor.and_then(find) {
            let pos = if before {
                anchor.span.start
            } else {
                anchor.span.end
            };
            edits.push((pos..pos, value));
        } else if let Some(list) = lists.first() {
            edits.push(append(xml, list, value));
        } else if let Some(section) = sections.child(NS_P14, "section") {
            edits.push(append(
                xml,
                section,
                format!(r#"<p14:sldIdLst xmlns:p14="{NS_P14}">{value}</p14:sldIdLst>"#),
            ));
        }
    }
    edits
}
/// One past the highest slide ID, as PowerPoint allocates, so a new slide never takes a
/// deleted slide's ID; the lowest free ID once that would pass ST_SlideId's 2147483647.
pub(crate) fn next_slide_id(used: &BTreeSet<u32>) -> Result<u32> {
    const MAX: u32 = 2_147_483_647;
    match used
        .last()
        .map_or(256, |&max| max.max(255).saturating_add(1))
    {
        next if next <= MAX => Ok(next),
        _ => (256..=MAX)
            .find(|n| !used.contains(n))
            .ok_or_else(|| PptxError::InvalidPptx("no free slide ID".into())),
    }
}
fn register(w: &mut WorkingParts<'_>, main: &str, index: usize, part: &str) -> Result<u32> {
    let xml = w.read_utf8(main)?;
    let root = parse(&xml)?;
    let list = root.p("sldIdLst");
    let items: Vec<_> = list
        .into_iter()
        .flat_map(|l| &l.children)
        .filter(|n| n.is(NS_PML, "sldId"))
        .collect();
    if index > items.len() {
        return Err(PptxError::NotFound(format!("slide index {index}")));
    }
    let ids: BTreeSet<u32> = items.iter().filter_map(|n| n.num("id")).collect();
    let id = next_slide_id(&ids)?;
    let rel = link(w, main, REL_SLIDE, part)?;
    let item =
        format!(r#"<p:sldId xmlns:p="{NS_PML}" xmlns:r="{NS_REL}" id="{id}" r:id="{rel}"/>"#);
    let change = match list {
        Some(lst) => insert(&xml, lst, items.get(index).copied(), item),
        None => insert(
            &xml,
            &root,
            root.children.iter().find(|c| {
                !matches!(
                    c.name.as_str(),
                    "sldMasterIdLst" | "notesMasterIdLst" | "handoutMasterIdLst"
                )
            }),
            format!(r#"<p:sldIdLst xmlns:p="{NS_PML}">{item}</p:sldIdLst>"#),
        ),
    };
    let neighbor = items.get(index.saturating_sub(1)).and_then(|n| n.num("id"));
    let mut edits = section_edits(&xml, &root, id, neighbor, index == 0, false);
    edits.push(change);
    w.stage(main, splice(&xml, edits)?);
    w.ensure_ct_override(
        part,
        "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
    )?;
    Ok(id)
}
pub fn add_slide(
    w: &mut WorkingParts<'_>,
    main: &str,
    index: usize,
    layout_part: &str,
) -> Result<u32> {
    if !w.has_part(layout_part) {
        return Err(PptxError::NotFound(layout_part.into()));
    }
    let part = w.next_part_path("ppt/slides/slide", "xml");
    let id = register(w, main, index, &part)?;
    w.stage(&part,format!(r#"<p:sld xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><p:cSld><p:spTree>{TREE}</p:spTree></p:cSld></p:sld>"#));
    link(w, &part, REL_SLIDE_LAYOUT, layout_part)?;
    refresh_slide_number_fields(w, main)?;
    Ok(id)
}

pub(crate) fn copy_rels(
    w: &mut WorkingParts<'_>,
    src: &str,
    dest: &str,
    targets: &BTreeMap<String, String>,
) -> Result<()> {
    let path = rels_path_for(src);
    if !w.has_part(&path) {
        return Ok(());
    }
    let xml = w.read_utf8(&path)?;
    let mut edits = vec![];
    for r in &parse(&xml)?.children {
        if r.name != "Relationship"
            || r.attr("TargetMode")
                .is_some_and(|m| m.eq_ignore_ascii_case("External"))
        {
            continue;
        }
        if let Some(target) = r.attr("Target") {
            let resolved = resolve_rel_target(src, target)?;
            let new = targets
                .get(&resolved.to_ascii_lowercase())
                .or_else(|| targets.get(&resolved))
                .unwrap_or(&resolved);
            let from = src.rsplit_once('/').map_or("", |x| x.0);
            let to = dest.rsplit_once('/').map_or("", |x| x.0);
            if !from.eq_ignore_ascii_case(to) || new != &resolved {
                edits.push((
                    r.span.start..r.body,
                    patch_attr(r.open(&xml), "Target", Some(&format!("/{new}")))?,
                ));
            }
        }
    }
    w.stage(&rels_path_for(dest), splice(&xml, edits)?);
    Ok(())
}

pub(crate) const BOOK: &str = "ppt/embeddings/Microsoft_Excel_Worksheet";
pub(crate) const CHART: &str = "ppt/charts/chart";
pub(crate) const NOTES: &str = "ppt/notesSlides/notesSlide";
pub(crate) const COMMENTS: &str = "ppt/comments/comment";
pub(crate) const XLSX_CT: &str =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
pub(crate) const CHART_CT: &str =
    "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
pub(crate) const NOTES_CT: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
pub(crate) const MODERN_CT: &str = "application/vnd.ms-powerpoint.comments+xml";
pub(crate) const LEGACY_CT: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.comments+xml";

fn private<'a>(kind: &str, path: &'a str) -> Option<(&'a str, &'a str, Option<&'static str>)> {
    if matches!(
        kind.rsplit('/').next()?,
        "chartStyle"
            | "chartColorStyle"
            | "diagramData"
            | "diagramLayout"
            | "diagramQuickStyle"
            | "diagramColors"
            | "diagramDrawing"
            | "oleObject"
            | "vmlDrawing"
    ) {
        // Retain the original directory, extension and content type (including OLE formats).
        let (stem, ext) = path.rsplit_once('.')?;
        return Some((
            stem.trim_end_matches(|c: char| c.is_ascii_digit()),
            ext,
            None,
        ));
    }
    let (prefix, ext, ct) = match kind {
        REL_CHART => (CHART, "xml", CHART_CT),
        REL_NOTES_SLIDE => (NOTES, "xml", NOTES_CT),
        REL_COMMENTS_MODERN => (COMMENTS, "xml", MODERN_CT),
        REL_COMMENTS_LEGACY => (COMMENTS, "xml", LEGACY_CT),
        _ if kind.ends_with("/package") && path.to_ascii_lowercase().ends_with(".xlsx") => {
            (BOOK, "xlsx", XLSX_CT)
        }
        _ => return None,
    };
    Some((prefix, ext, Some(ct)))
}
pub fn duplicate_slide(
    w: &mut WorkingParts<'_>,
    main: &str,
    slide_id: u32,
    index: usize,
) -> Result<u32> {
    let (_, _, source) = slides(w, main)?
        .into_iter()
        .find(|s| s.0 == slide_id)
        .ok_or_else(|| PptxError::NotFound(slide_id.to_string()))?;
    let dest = w.next_part_path("ppt/slides/slide", "xml");
    let id = register(w, main, index, &dest)?;
    w.stage(&dest, w.read(&source)?);
    let mut copies = BTreeMap::from([(source.to_ascii_lowercase(), dest)]);
    let mut stack = vec![source];
    while let Some(src) = stack.pop() {
        for rel in w.read_rels(&src)?.into_iter().filter(|r| !r.is_external()) {
            let part = resolve_rel_target(&src, &rel.target)?;
            let Some((prefix, ext, ct)) = private(&rel.rel_type, &part) else {
                continue;
            };
            let key = part.to_ascii_lowercase();
            if copies.contains_key(&key) {
                continue;
            }
            let new = w.next_part_path(prefix, ext);
            if prefix == COMMENTS {
                crate::notes_comments::clone_comments(w, main, &part, &new, id)?;
            } else {
                w.stage(&new, w.read(&part)?);
            }
            if let Some(ct) = ct {
                w.ensure_ct_override(&new, ct)?;
            } else if let Some(ct) = crate::template::presentation_content_type(w, &part)? {
                w.ensure_ct_override(&new, &ct)?;
            }
            stack.push(part);
            copies.insert(key, new);
        }
    }
    for (src, dst) in &copies {
        copy_rels(w, src, dst, &copies)?
    }
    refresh_slide_number_fields(w, main)?;
    Ok(id)
}

pub(crate) fn inbound(w: &WorkingParts<'_>, part: &str) -> Result<usize> {
    let mut count = 0;
    for source in w.part_names().iter().filter_map(|p| rels_source(p)) {
        for r in w.read_rels(&source)?.iter().filter(|r| !r.is_external()) {
            if resolve_rel_target(&source, &r.target)?.eq_ignore_ascii_case(part) {
                count += 1
            }
        }
    }
    Ok(count)
}
pub(crate) fn drop_part(w: &mut WorkingParts<'_>, part: &str) -> Result<()> {
    w.remove(part);
    w.remove(&rels_path_for(part));
    w.remove_ct_override(part)
}
// Only traverse ownership edges for candidates. In particular a hyperlink
// never makes its destination a child of the slide being removed.
pub(crate) fn collect(w: &mut WorkingParts<'_>, main: &str, part: &str) -> Result<()> {
    let mut candidates = BTreeMap::new();
    let mut stack = vec![part.to_owned()];
    while let Some(src) = stack.pop() {
        if candidates
            .insert(src.to_ascii_lowercase(), src.clone())
            .is_some()
        {
            continue;
        }
        for r in w.read_rels(&src)?.iter().filter(|r| !r.is_external()) {
            let dst = resolve_rel_target(&src, &r.target)?;
            if private(&r.rel_type, &dst).is_some()
                || matches!(
                    r.rel_type.rsplit('/').next(),
                    Some("image" | "video" | "audio" | "media")
                )
            {
                stack.push(dst);
            }
        }
    }
    let mut seen = BTreeSet::new();
    stack.extend([String::new(), main.to_owned()]);
    stack.extend(w.part_names().into_iter().filter(|p| {
        let p = p.to_ascii_lowercase();
        [
            "ppt/slidemasters/",
            "ppt/slidelayouts/",
            "ppt/notesmasters/",
            "ppt/theme/",
        ]
        .iter()
        .any(|d| p.starts_with(d))
            && p.ends_with(".xml")
    }));
    while let Some(src) = stack.pop() {
        if !seen.insert(src.to_ascii_lowercase()) {
            continue;
        }
        // All internal edges count, even implicit ones and those on opaque UTF-16 parts.
        for r in w.read_rels(&src)?.iter().filter(|r| !r.is_external()) {
            stack.push(resolve_rel_target(&src, &r.target)?);
        }
    }
    for (key, path) in candidates {
        if !seen.contains(&key) {
            drop_part(w, &path)?
        }
    }
    Ok(())
}
fn remove_jumps(w: &mut WorkingParts<'_>, src: &str, deleted: &str) -> Result<()> {
    let mut ids = BTreeSet::new();
    for r in w
        .read_rels(src)?
        .into_iter()
        .filter(|r| !r.is_external() && matches!(r.rel_type.as_str(), REL_SLIDE | REL_HYPERLINK))
    {
        if resolve_rel_target(src, &r.target)?.eq_ignore_ascii_case(deleted) {
            ids.insert(r.id);
        }
    }
    if ids.is_empty() {
        return Ok(());
    }
    let xml = w.read_utf8(src)?;
    let root = scan(&xml, None)?;
    let changes = nodes(&root)
        .filter(|n| {
            (n.is(NS_DML, "hlinkClick")
                || n.is(NS_DML, "hlinkMouseOver")
                || n.is(NS_DML, "hlinkHover"))
                && n.attr_ns(NS_REL, "id").is_some_and(|id| ids.contains(id))
        })
        .map(|n| (n.range(), String::new()))
        .collect();
    w.stage(src, splice(&xml, changes)?);
    for id in ids {
        w.remove_rel(src, &id)?
    }
    Ok(())
}
pub fn delete_slide(w: &mut WorkingParts<'_>, main: &str, slide_id: u32) -> Result<()> {
    let all = slides(w, main)?;
    let (_, rid, part) = all
        .iter()
        .find(|s| s.0 == slide_id)
        .ok_or_else(|| PptxError::NotFound(slide_id.to_string()))?;
    for (id, _, src) in &all {
        if *id != slide_id {
            remove_jumps(w, src, part)?;
            // Only visit other slides' notes. The deleted slide's own notes
            // have an implicit structural REL_SLIDE back to their parent.
            if let Some(notes) = related(w, src, REL_NOTES_SLIDE)? {
                remove_jumps(w, &notes, part)?;
            }
        }
    }
    for src in w.part_names() {
        let path = src.to_ascii_lowercase();
        if path.ends_with(".xml")
            && (path.starts_with("ppt/slidelayouts/") || path.starts_with("ppt/slidemasters/"))
        {
            remove_jumps(w, &src, part)?;
        }
    }
    let xml = w.read_utf8(main)?;
    let root = scan(&xml, None)?;
    let mut changes = vec![];
    for list in nodes(&root) {
        for el in &list.children {
            if (list.name == "sldIdLst"
                && matches!(list.uri.as_str(), NS_PML | NS_P14)
                && el.is(&list.uri, "sldId")
                && el.num("id") == Some(slide_id))
                || (list.is(NS_PML, "sldLst")
                    && el.is(NS_PML, "sld")
                    && el.attr_ns(NS_REL, "id") == Some(rid))
            {
                changes.push((el.range(), String::new()));
            }
        }
    }
    w.stage(main, splice(&xml, changes)?);
    w.remove_rel(main, rid)?;
    collect(w, main, part)?;
    refresh_slide_number_fields(w, main)
}

pub fn reorder_slide(w: &mut WorkingParts<'_>, main: &str, id: u32, index: usize) -> Result<()> {
    let xml = w.read_utf8(main)?;
    let root = parse(&xml)?;
    let mut items: Vec<_> = root
        .p("sldIdLst")
        .into_iter()
        .flat_map(|l| &l.children)
        .filter(|n| n.is(NS_PML, "sldId"))
        .collect();
    let old = items
        .iter()
        .position(|n| n.num("id") == Some(id))
        .ok_or_else(|| PptxError::NotFound(id.to_string()))?;
    if index >= items.len() {
        return Err(PptxError::NotFound(format!("slide index {index}")));
    }
    if old == index {
        return Ok(());
    }
    let mut edits = section_edits(&xml, &root, id, items[index].num("id"), index < old, true);
    let ranges = items.iter().map(|n| n.range()).collect::<Vec<_>>();
    let item = items.remove(old);
    items.insert(index, item);
    edits.extend(
        ranges
            .into_iter()
            .zip(items.iter().map(|n| xml[n.range()].into())),
    );
    w.stage(main, splice(&xml, edits)?);
    refresh_slide_number_fields(w, main)
}
pub fn set_slide_hidden(w: &mut WorkingParts<'_>, slide: &str, hidden: bool) -> Result<()> {
    let mut xml = w.read_utf8(slide)?;
    let root = parse(&xml)?;
    let tag = patch_attr(root.open(&xml), "show", hidden.then_some("0"))?;
    xml.replace_range(root.span.start..root.body, &tag);
    w.stage(slide, xml);
    Ok(())
}
pub fn set_slide_layout(w: &mut WorkingParts<'_>, slide: &str, layout: &str) -> Result<()> {
    if !w.has_part(layout) {
        return Err(PptxError::NotFound(layout.into()));
    }
    for r in w
        .read_rels(slide)?
        .iter()
        .filter(|r| r.rel_type == REL_SLIDE_LAYOUT)
    {
        w.remove_rel(slide, &r.id)?;
    }
    link(w, slide, REL_SLIDE_LAYOUT, layout)?;
    Ok(())
}
/// ECMA-376 effects written straight into `p:transition`.
const P_TRANSITIONS: [&str; 21] = [
    "fade",
    "push",
    "wipe",
    "split",
    "cut",
    "cover",
    "pull",
    "strips",
    "wheel",
    "wedge",
    "zoom",
    "blinds",
    "checker",
    "circle",
    "comb",
    "diamond",
    "dissolve",
    "newsflash",
    "plus",
    "random",
    "randomBar",
];
/// PowerPoint 2010 effects, `Requires="p14"`.
const P14_TRANSITIONS: [&str; 19] = [
    "vortex",
    "switch",
    "flip",
    "ripple",
    "honeycomb",
    "prism",
    "doors",
    "window",
    "ferris",
    "gallery",
    "conveyor",
    "pan",
    "glitter",
    "warp",
    "flythrough",
    "flash",
    "shred",
    "reveal",
    "wheelReverse",
];
/// PowerPoint 2013 `p15:prstTrans@prst` values, `Requires="p15"`.
const P15_PRESETS: [&str; 12] = [
    "fallOver",
    "drape",
    "curtains",
    "wind",
    "prestige",
    "fracture",
    "crush",
    "peelOff",
    "pageCurlDouble",
    "pageCurlSingle",
    "airplane",
    "origami",
];
/// PowerPoint's names for `p14:prism` by (`isContent`, `isInverted`).
const PRISMS: [(&str, bool, bool); 4] = [
    ("cube", false, false),
    ("box", false, true),
    ("rotate", true, false),
    ("orbit", true, true),
];
const MORPH_OPTIONS: [&str; 3] = ["byObject", "byWord", "byChar"];

/// The effect element and the extension namespace its `mc:Choice` requires.
fn transition_effect(t: &TransitionSpec) -> Result<(Option<(&'static str, &'static str)>, String)> {
    let kind = t.kind.as_str();
    let dir = |tag: String| patch_attr(&tag, "dir", t.direction.as_deref());
    let p14 = Some(("p14", NS_P14));
    Ok(if kind == "none" {
        (None, String::new())
    } else if P_TRANSITIONS.contains(&kind) {
        (None, dir(format!("<p:{kind}/>"))?)
    } else if let Some((_, content, inverted)) = PRISMS.iter().find(|p| p.0 == kind) {
        let mut tag = dir("<p14:prism/>".into())?;
        for (key, on) in [("isContent", content), ("isInverted", inverted)] {
            tag = patch_attr(&tag, key, on.then_some("1"))?;
        }
        (p14, tag)
    } else if P14_TRANSITIONS.contains(&kind) {
        (p14, dir(format!("<p14:{kind}/>"))?)
    } else if P15_PRESETS.contains(&kind) {
        (
            Some(("p15", NS_P15)),
            format!(r#"<p15:prstTrans prst="{kind}"/>"#),
        )
    } else if kind == "morph" {
        let option = t.morph_option.as_deref().unwrap_or("byObject");
        if !MORPH_OPTIONS.contains(&option) {
            return Err(PptxError::InvalidPptx(format!("morph option {option}")));
        }
        (
            Some(("p159", NS_P159)),
            format!(r#"<p159:morph option="{option}"/>"#),
        )
    } else {
        return Err(PptxError::InvalidPptx(format!("transition {kind}")));
    })
}
/// Extension effects and `p14:dur` go in an `mc:Choice` whose fallback is a fade.
fn transition_xml(w: &mut WorkingParts<'_>, slide: &str, t: &TransitionSpec) -> Result<String> {
    let (ext, effect) = transition_effect(t)?;
    let mut tag = format!(r#"<p:transition xmlns:p="{NS_PML}">"#);
    for (key, v) in [
        ("spd", t.speed.clone()),
        ("advTm", t.advance_ms.map(|n| n.to_string())),
        (
            "advClick",
            t.advance_on_click.map(|n| u8::from(n).to_string()),
        ),
    ] {
        tag = patch_attr(&tag, key, v.as_deref())?;
    }
    let sound = match &t.sound_part {
        Some(part) => {
            if !w.has_part(part) {
                return Err(PptxError::NotFound(part.clone()));
            }
            let rel = link(w, slide, REL_AUDIO, part)?;
            let name = part.rsplit('/').next().unwrap_or(part);
            format!(
                r#"<p:sndAc><p:stSnd><p:snd xmlns:r="{NS_REL}" r:embed="{rel}" name="{}"/></p:stSnd></p:sndAc>"#,
                xml_escape_attr(name)
            )
        }
        None => String::new(),
    };
    let plain = format!("{tag}{effect}{sound}</p:transition>");
    let Some((prefix, uri)) = ext.or(t.duration_ms.map(|_| ("p14", NS_P14))) else {
        return Ok(plain);
    };
    let mut ns = format!(r#" xmlns:mc="{NS_MC}" xmlns:{prefix}="{uri}""#);
    let choice = match t.duration_ms {
        Some(ms) => {
            if prefix != "p14" {
                ns += &format!(r#" xmlns:p14="{NS_P14}""#);
            }
            patch_attr(&tag, "p14:dur", Some(&ms.to_string()))?
        }
        None => tag.clone(),
    };
    let fallback = match ext {
        Some(_) => format!("{tag}<p:fade/>{sound}</p:transition>"),
        None => plain,
    };
    Ok(format!(
        r#"<mc:AlternateContent{ns}><mc:Choice Requires="{prefix}">{choice}{effect}{sound}</p:transition></mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#
    ))
}
/// The element's own span, or its `mc:AlternateContent` when it came from one.
fn outer(n: &Element) -> Range<usize> {
    n.alt_wrapper
        .as_ref()
        .map_or_else(|| n.range(), |w| w.span.start..w.span.end)
}
pub fn set_transition(
    w: &mut WorkingParts<'_>,
    slide: &str,
    spec: Option<&TransitionSpec>,
) -> Result<()> {
    let xml = w.read_utf8(slide)?;
    let root = parse(&xml)?;
    let value = match spec {
        Some(t) => transition_xml(w, slide, t)?,
        None => String::new(),
    };
    let mut edits = vec![];
    match root.p("transition") {
        Some(n) => match &n.alt_wrapper {
            Some(wrapper) if wrapper.single_child => edits.push((outer(n), value)),
            // The wrapper holds more than the transition: take the transition
            // out of every branch and put the new one in front of the wrapper.
            Some(wrapper) => {
                let raw = scan(&xml, None)?;
                let start = wrapper.span.start;
                for branch in nodes(&raw)
                    .filter(|e| e.span.start == start && e.is(NS_MC, "AlternateContent"))
                    .flat_map(|e| &e.children)
                {
                    for t in branch
                        .children
                        .iter()
                        .filter(|c| c.is(NS_PML, "transition"))
                    {
                        edits.push((t.range(), String::new()));
                    }
                }
                edits.push((start..start, value));
            }
            None => edits.push((n.range(), value)),
        },
        None if value.is_empty() => return Ok(()),
        None => {
            let at = root
                .p("timing")
                .or_else(|| root.p("extLst"))
                .map_or(root.close, |n| outer(n).start);
            edits.push((at..at, value));
        }
    }
    w.stage(slide, splice(&xml, edits)?);
    Ok(())
}
pub fn upsert_section(w: &mut WorkingParts<'_>, main: &str, section: &SectionInfo) -> Result<()> {
    let xml = w.read_utf8(main)?;
    let root = parse(&xml)?;
    let mut ids = String::new();
    for id in &section.slide_ids {
        ids += &format!(r#"<p14:sldId id="{id}"/>"#)
    }
    let value = format!(
        r#"<p14:section xmlns:p14="{NS_P14}" name="{}" id="{}"><p14:sldIdLst>{ids}</p14:sldIdLst></p14:section>"#,
        xml_escape_attr(&section.name),
        xml_escape_attr(&section.id)
    );
    validate_xml10_str(&value)?;
    let change = if let Some(lst) = nodes(&root).find(|n| n.is(NS_P14, "sectionLst")) {
        match lst
            .children
            .iter()
            .find(|n| n.is(NS_P14, "section") && n.attr("id") == Some(&section.id))
        {
            Some(n) => (n.range(), value),
            None => append(&xml, lst, value),
        }
    } else {
        extension(
            &xml,
            &root,
            "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}",
            format!(r#"<p14:sectionLst xmlns:p14="{NS_P14}">{value}</p14:sectionLst>"#),
        )
    };
    w.stage(main, splice(&xml, vec![change])?);
    Ok(())
}
pub fn delete_section(w: &mut WorkingParts<'_>, main: &str, id: &str) -> Result<()> {
    let mut xml = w.read_utf8(main)?;
    let root = parse(&xml)?;
    let section = nodes(&root)
        .find(|n| n.is(NS_P14, "section") && n.attr("id") == Some(id))
        .ok_or_else(|| PptxError::NotFound(id.into()))?;
    xml.replace_range(section.range(), "");
    w.stage(main, xml);
    Ok(())
}
pub fn apply_theme(w: &mut WorkingParts<'_>, master: &str, xml: &str) -> Result<()> {
    validate_xml10_str(xml)?;
    let root = parse(xml)?;
    if !root.is(NS_DML, "theme") || root.a("themeElements").is_none() {
        return Err(PptxError::InvalidPptx(
            "expected a theme with themeElements".into(),
        ));
    }
    let part = related(w, master, REL_THEME)?.ok_or_else(|| PptxError::NotFound("theme".into()))?;
    w.stage(&part, xml);
    Ok(())
}
pub fn prune_timing_for_shapes(w: &mut WorkingParts<'_>, slide: &str, ids: &[u32]) -> Result<()> {
    fn prune(n: &Element, ids: &[u32], edits: &mut Vec<Change>) -> bool {
        let start = edits.len();
        let mut hit = n.uri == NS_PML && n.num("spid").is_some_and(|id| ids.contains(&id));
        let mut empty = true;
        for c in &n.children {
            hit |= prune(c, ids, edits);
            empty &= edits.last().is_some_and(|(range, _)| *range == c.range());
        }
        if n.uri != NS_PML {
            return hit;
        }
        let empty_list =
            empty && matches!(n.name.as_str(), "stCondLst" | "endCondLst" | "childTnLst");
        let effect = hit
            && matches!(
                n.name.as_str(),
                "anim"
                    | "animClr"
                    | "animEffect"
                    | "animMotion"
                    | "animRot"
                    | "animScale"
                    | "set"
                    | "cmd"
                    | "audio"
                    | "video"
                    | "cond"
                    | "bldP"
                    | "bldDgm"
                    | "bldOleChart"
                    | "bldGraphic"
            );
        if empty_list || effect || (hit && matches!(n.name.as_str(), "spTgt" | "tgtEl")) {
            edits.truncate(start);
            edits.push((n.range(), String::new()));
        }
        hit && !effect
    }
    let xml = w.read_utf8(slide)?;
    let root = scan(&xml, None)?;
    let mut changes = vec![];
    for n in nodes(&root).filter(|n| n.is(NS_PML, "timing")) {
        prune(n, ids, &mut changes);
    }
    if !changes.is_empty() {
        w.stage(slide, splice(&xml, changes)?)
    }
    Ok(())
}

/// Custom shows with slide IDs. Entries for slides no longer in the deck are left out.
pub fn read_custom_shows(
    w: &WorkingParts<'_>,
    main: &str,
    shows: &[CustomShowInfo],
) -> Result<Vec<CustomShowSpec>> {
    let slides = slides(w, main)?;
    Ok(shows
        .iter()
        .map(|s| CustomShowSpec {
            id: s.id,
            name: s.name.clone(),
            slide_ids: s
                .slide_rel_ids
                .iter()
                .filter_map(|rid| slides.iter().find(|x| &x.1 == rid).map(|x| x.0))
                .collect(),
        })
        .collect())
}

/// The transition PowerPoint plays: the first supported `mc:Choice`, else the fallback.
/// `p14:prism` reads back under its PowerPoint name (cube, box, rotate, orbit);
/// a transition without an effect reads as "none".
pub fn read_transition(w: &WorkingParts<'_>, slide: &str) -> Result<Option<TransitionSpec>> {
    let root = parse(&w.read_utf8(slide)?)?;
    let Some(t) = root.p("transition") else {
        return Ok(None);
    };
    let effect = t
        .children
        .iter()
        .find(|c| !(c.uri == NS_PML && matches!(c.name.as_str(), "sndAc" | "extLst")));
    let (kind, morph_option) = match effect {
        None => ("none".to_owned(), None),
        Some(e) if e.is(NS_P15, "prstTrans") => (e.attr("prst").unwrap_or("fallOver").into(), None),
        Some(e) if e.is(NS_P159, "morph") => ("morph".into(), e.attr("option").map(Into::into)),
        Some(e) if e.is(NS_P14, "prism") => {
            let flags = (
                e.flag("isContent").unwrap_or(false),
                e.flag("isInverted").unwrap_or(false),
            );
            let name = PRISMS
                .iter()
                .find(|p| (p.1, p.2) == flags)
                .map_or("cube", |p| p.0);
            (name.into(), None)
        }
        Some(e) => (e.name.clone(), None),
    };
    let sound = t
        .p("sndAc")
        .and_then(|s| s.p("stSnd"))
        .and_then(|s| s.p("snd"))
        .and_then(|s| s.attr_ns(NS_REL, "embed"));
    let sound_part = match sound {
        Some(id) => w
            .read_rels(slide)?
            .iter()
            .find(|r| !r.is_external() && r.id == id)
            .map(|r| resolve_rel_target(slide, &r.target))
            .transpose()?,
        None => None,
    };
    Ok(Some(TransitionSpec {
        kind,
        direction: effect.and_then(|e| e.attr("dir")).map(Into::into),
        speed: t.attr("spd").map(Into::into),
        duration_ms: t.attr_ns(NS_P14, "dur").and_then(|s| s.parse().ok()),
        advance_ms: t.num("advTm"),
        advance_on_click: t.flag("advClick"),
        sound_part,
        morph_option,
    }))
}

/// One child of a main-sequence step, kept as written. Modeled effects carry a
/// node; others (media calls, unknown classes) ride along unchanged.
struct Effect<'a> {
    /// The element and the list it sits in.
    src: Option<(&'a Element, &'a Element)>,
    xml: String,
    trigger: AnimationTrigger,
    /// Delay plus the longest behavior, for the next after-previous step.
    end: u64,
    node: Option<AnimationNode>,
}
struct MainSeq<'a> {
    timing: Option<&'a Element>,
    ctn: Option<&'a Element>,
    list: Option<&'a Element>,
    effects: Vec<Effect<'a>>,
    /// Click group and step ids in document order, for reuse.
    groups: Vec<u32>,
    max_id: u32,
}
struct Ids {
    next: u32,
    groups: VecDeque<u32>,
}
impl Ids {
    fn fresh(&mut self) -> u32 {
        self.next += 1;
        self.next
    }
    fn group(&mut self) -> u32 {
        self.groups.pop_front().unwrap_or_else(|| self.fresh())
    }
}
/// The `p:cTn` of a click group or step. Any other layout would be rebuilt
/// away, so it stops the edit instead.
fn group(n: &Element) -> Result<&Element> {
    n.p("cTn")
        .filter(|_| n.is(NS_PML, "par"))
        .ok_or_else(|| PptxError::Unsupported(format!("main sequence {}", n.name)))
}
fn start_delay(c: &Element) -> Option<u32> {
    c.p("stCondLst")?.p("cond")?.num("delay")
}
fn node_type(trigger: AnimationTrigger) -> &'static str {
    match trigger {
        AnimationTrigger::OnClick => "clickEffect",
        AnimationTrigger::WithPrev => "withEffect",
        AnimationTrigger::AfterPrev => "afterEffect",
    }
}
/// The element's text with `changes` applied, declaring what it inherited
/// between `parent` and `ctx` so it can move directly under `ctx`.
fn detach(
    xml: &str,
    e: &Element,
    parent: &Element,
    ctx: &Element,
    changes: Vec<Change>,
) -> Result<String> {
    let base = e.span.start;
    let local = changes
        .into_iter()
        .map(|(r, s)| (r.start - base..r.end - base, s))
        .collect();
    let mut out = splice(&xml[e.range()], local)?;
    let open = e.open(xml);
    let mut decl = String::new();
    for (prefix, uri) in parent.namespaces.iter() {
        let attr = match prefix.as_str() {
            "" => "xmlns".to_owned(),
            p => format!("xmlns:{p}"),
        };
        if ctx.namespaces.get(prefix) != Some(uri) && !open.contains(&format!("{attr}=")) {
            decl += &format!(r#" {attr}="{}""#, xml_escape_attr(uri));
        }
    }
    let at = open
        .find(|c: char| c.is_ascii_whitespace() || c == '>' || c == '/')
        .unwrap_or(open.len());
    out.insert_str(at, &decl);
    Ok(out)
}
/// The main sequence: click groups of steps that play one after another, each
/// step a list of effects that start together.
fn main_sequence<'a>(xml: &str, root: &'a Element) -> Result<MainSeq<'a>> {
    use AnimationTrigger::*;
    let timing = nodes(root).find(|n| n.is(NS_PML, "timing"));
    let ctns = || {
        timing
            .into_iter()
            .flat_map(nodes)
            .filter(|n| n.is(NS_PML, "cTn"))
    };
    let ctn = ctns().find(|n| n.attr("nodeType") == Some("mainSeq"));
    let list = ctn.and_then(|c| c.p("childTnLst"));
    let mut seq = MainSeq {
        timing,
        ctn,
        list,
        effects: vec![],
        groups: vec![],
        max_id: ctns().filter_map(|n| n.num("id")).max().unwrap_or(0),
    };
    let Some(list) = list else {
        return Ok(seq);
    };
    for click in &list.children {
        let click = group(click)?;
        seq.groups.extend(click.num::<u32>("id"));
        let steps = click.p("childTnLst").into_iter().flat_map(|l| &l.children);
        for (i, step) in steps.enumerate() {
            let step = group(step)?;
            seq.groups.extend(step.num::<u32>("id"));
            let Some(parent) = step.p("childTnLst") else {
                continue;
            };
            for (j, e) in parent.children.iter().enumerate() {
                let c = e.p("cTn").filter(|_| e.is(NS_PML, "par"));
                let trigger = match c.and_then(|c| c.attr("nodeType")) {
                    Some("clickEffect") => OnClick,
                    Some("withEffect") => WithPrev,
                    Some("afterEffect") => AfterPrev,
                    _ if j > 0 => WithPrev,
                    _ if i > 0 => AfterPrev,
                    _ => OnClick,
                };
                let delay = c.and_then(start_delay).unwrap_or(0);
                let duration = nodes(e)
                    .filter(|n| n.is(NS_PML, "cTn") && !c.is_some_and(|c| std::ptr::eq(*n, c)))
                    .filter_map(|n| n.num::<u32>("dur"))
                    .max()
                    .unwrap_or(0);
                let node = c.and_then(|c| {
                    Some(AnimationNode {
                        ctn_id: c.num("id")?,
                        parent_ctn_id: step.num("id"),
                        order: 0,
                        target_shape_id: nodes(e)
                            .find(|n| n.is(NS_PML, "spTgt"))
                            .and_then(|n| n.num("spid"))
                            .unwrap_or(0),
                        class: match c.attr("presetClass")? {
                            "entr" => AnimationClass::Entrance,
                            "emph" => AnimationClass::Emphasis,
                            "exit" => AnimationClass::Exit,
                            "path" => AnimationClass::MotionPath,
                            _ => return None,
                        },
                        preset_id: c.num("presetID").unwrap_or(0),
                        preset_subtype: c.num("presetSubtype").unwrap_or(0),
                        trigger,
                        duration_ms: duration,
                        delay_ms: delay,
                        motion_path: nodes(e)
                            .find(|n| n.is(NS_PML, "animMotion"))
                            .and_then(|n| n.attr("path"))
                            .map(Into::into),
                    })
                });
                seq.effects.push(Effect {
                    src: Some((e, parent)),
                    xml: detach(xml, e, parent, list, vec![])?,
                    trigger,
                    end: u64::from(delay) + u64::from(duration),
                    node,
                });
            }
        }
    }
    let modeled = seq.effects.iter_mut().filter_map(|e| e.node.as_mut());
    for (order, node) in modeled.enumerate() {
        node.order = order;
    }
    Ok(seq)
}
/// Click groups and steps around the effects, rebuilt from their triggers.
fn sequence_xml(effects: &[Effect<'_>], seq_id: u32, ids: &mut Ids, pd: &str) -> String {
    use AnimationTrigger::*;
    let mut clicks: Vec<Vec<Vec<&Effect<'_>>>> = vec![];
    for e in effects {
        match clicks.last_mut() {
            Some(steps) if e.trigger == AfterPrev => steps.push(vec![e]),
            Some(steps) if e.trigger == WithPrev => steps.last_mut().unwrap().push(e),
            _ => clicks.push(vec![vec![e]]),
        }
    }
    let mut out = String::new();
    for (k, steps) in clicks.iter().enumerate() {
        let id = ids.group();
        // A sequence opening with a with- or after-previous effect plays by itself.
        let auto = match k == 0 && steps[0][0].trigger != OnClick {
            true => format!(r#"<p:cond evt="onBegin" delay="0"><p:tn val="{seq_id}"/></p:cond>"#),
            false => String::new(),
        };
        let mut body = String::new();
        let mut at = 0;
        for step in steps {
            let effects: String = step.iter().map(|e| e.xml.as_str()).collect();
            body += &format!(
                r#"<p:par><p:cTn id="{}" fill="hold"><p:stCondLst><p:cond delay="{at}"/></p:stCondLst><p:childTnLst>{effects}</p:childTnLst></p:cTn></p:par>"#,
                ids.group()
            );
            at += step.iter().map(|e| e.end).max().unwrap_or(0);
        }
        out += &format!(
            r#"<p:par{pd}><p:cTn id="{id}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>{auto}</p:stCondLst><p:childTnLst>{body}</p:childTnLst></p:cTn></p:par>"#
        );
    }
    out
}
/// A fade for entrance and exit, a pulse for emphasis, or the motion path;
/// the preset id and subtype are recorded as given.
fn effect_xml(a: &AnimationNode, id: u32, ids: &mut Ids, grp: Option<u32>) -> String {
    let tgt = format!(
        r#"<p:tgtEl><p:spTgt spid="{}"/></p:tgtEl>"#,
        a.target_shape_id
    );
    let d = a.duration_ms;
    let set = |id: u32, delay: u32, to: &str| {
        format!(
            r#"<p:set><p:cBhvr><p:cTn id="{id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst></p:cTn>{tgt}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="{to}"/></p:to></p:set>"#
        )
    };
    let fade = |id: u32, dir: &str| {
        format!(
            r#"<p:animEffect transition="{dir}" filter="fade"><p:cBhvr><p:cTn id="{id}" dur="{d}"/>{tgt}</p:cBhvr></p:animEffect>"#
        )
    };
    let (class, body) = match a.class {
        AnimationClass::Entrance => {
            let shown = set(ids.fresh(), 0, "visible");
            ("entr", shown + &fade(ids.fresh(), "in"))
        }
        AnimationClass::Exit => {
            let faded = fade(ids.fresh(), "out");
            (
                "exit",
                faded + &set(ids.fresh(), d.saturating_sub(1), "hidden"),
            )
        }
        AnimationClass::Emphasis => (
            "emph",
            format!(
                r#"<p:animScale><p:cBhvr><p:cTn id="{}" dur="{d}" autoRev="1" fill="hold"/>{tgt}</p:cBhvr><p:by x="105000" y="105000"/></p:animScale>"#,
                ids.fresh()
            ),
        ),
        AnimationClass::MotionPath => (
            "path",
            format!(
                r#"<p:animMotion origin="layout" path="{}" pathEditMode="relative"><p:cBhvr><p:cTn id="{}" dur="{d}" fill="hold"/>{tgt}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>"#,
                xml_escape_attr(a.motion_path.as_deref().unwrap_or("M 0 0 L 0.25 0 E")),
                ids.fresh()
            ),
        ),
    };
    let grp = grp.map(|g| format!(r#" grpId="{g}""#)).unwrap_or_default();
    format!(
        r#"<p:par><p:cTn id="{id}" presetID="{}" presetClass="{class}" presetSubtype="{}" fill="hold"{grp} nodeType="{}"><p:stCondLst><p:cond delay="{}"/></p:stCondLst><p:childTnLst>{body}</p:childTnLst></p:cTn></p:par>"#,
        a.preset_id,
        a.preset_subtype,
        node_type(a.trigger),
        a.delay_ms
    )
}
/// Trigger and delay patched on an effect that is otherwise kept as written.
fn retime(xml: &str, e: &Element, a: &AnimationNode) -> Result<Vec<Change>> {
    let Some(c) = e.p("cTn") else {
        return Ok(vec![]);
    };
    let tag = patch_attr(c.open(xml), "nodeType", Some(node_type(a.trigger)))?;
    let mut changes = vec![(c.span.start..c.body, tag)];
    let cond = format!(r#"<p:cond delay="{}"/>"#, a.delay_ms);
    changes.push(match c.p("stCondLst") {
        Some(s) => match s.p("cond") {
            Some(n) => (
                n.span.start..n.body,
                patch_attr(n.open(xml), "delay", Some(&a.delay_ms.to_string()))?,
            ),
            None => insert(xml, s, None, cond),
        },
        None => (c.body..c.body, format!("<p:stCondLst>{cond}</p:stCondLst>")),
    });
    Ok(changes)
}
/// Where the effect at `order` among the modeled effects goes.
fn slot(effects: &[Effect<'_>], order: usize) -> Result<usize> {
    let mut modeled = effects
        .iter()
        .enumerate()
        .filter(|(_, e)| e.node.is_some())
        .map(|(i, _)| i);
    let count = effects.iter().filter(|e| e.node.is_some()).count();
    match modeled.nth(order) {
        Some(i) => Ok(i),
        None if order == count => Ok(effects.len()),
        None => Err(PptxError::NotFound(format!("animation order {order}"))),
    }
}
fn replace_body(xml: &str, el: &Element, content: String) -> Change {
    if el.open(xml).ends_with("/>") {
        insert(xml, el, None, content)
    } else {
        (el.body..el.close, content)
    }
}
/// The `grpId` of an effect on shape `spid`: the one effect `ctn_id` already has,
/// else the lowest no other effect on the shape holds. PowerPoint drops the later
/// effects of a shape whose effects share one group.
fn build_group(timing: Option<&Element>, spid: u32, ctn_id: u32) -> u32 {
    let mut used = BTreeSet::new();
    let effects = timing
        .into_iter()
        .flat_map(nodes)
        .filter(|n| n.is(NS_PML, "cTn") && n.attr("presetClass").is_some());
    for c in effects {
        if !nodes(c).any(|n| n.is(NS_PML, "spTgt") && n.num("spid") == Some(spid)) {
            continue;
        }
        let g = c.num("grpId").unwrap_or(0);
        if ctn_id != 0 && c.num("id") == Some(ctn_id) {
            return g;
        }
        used.insert(g);
    }
    (0..).find(|g| !used.contains(g)).unwrap_or(0)
}
/// Give a newly animated text shape its `p:bldP`, drop those of shapes no longer
/// animated, and drop the timing itself once nothing is left in it.
fn sync_builds(xml: String, build: Option<(u32, u32)>, gone: &[u32], pd: &str) -> Result<String> {
    let root = scan(&xml, None)?;
    let Some(t) = nodes(&root).find(|n| n.is(NS_PML, "timing")) else {
        return Ok(xml);
    };
    let used: BTreeSet<u32> = t
        .p("tnLst")
        .into_iter()
        .flat_map(nodes)
        .filter(|n| n.is(NS_PML, "spTgt"))
        .filter_map(|n| n.num("spid"))
        .collect();
    let list = t.p("bldLst");
    let builds: Vec<&Element> = list.into_iter().flat_map(|l| &l.children).collect();
    let mut edits = vec![];
    let mut left = 0;
    for b in &builds {
        match b.num::<u32>("spid") {
            Some(s) if gone.contains(&s) && !used.contains(&s) => {
                edits.push((b.range(), String::new()))
            }
            _ => left += 1,
        }
    }
    let add = build
        .filter(|&(s, g)| {
            !builds
                .iter()
                .any(|b| b.num("spid") == Some(s) && b.num("grpId").unwrap_or(0) == g)
        })
        .map(|(s, g)| format!(r#"<p:bldP spid="{s}" grpId="{g}"/>"#));
    let kept = add.is_some() || left > 0;
    match (list, add) {
        (Some(l), Some(b)) => edits.push(append(&xml, l, b)),
        (None, Some(b)) => edits.push(insert(
            &xml,
            t,
            t.p("extLst"),
            format!("<p:bldLst{pd}>{b}</p:bldLst>"),
        )),
        (Some(l), None) if left == 0 => edits = vec![(l.range(), String::new())],
        _ => {}
    }
    if !kept && t.children.iter().all(|c| c.is(NS_PML, "bldLst")) {
        edits = vec![(t.range(), String::new())];
    }
    if edits.is_empty() {
        return Ok(xml);
    }
    splice(&xml, edits)
}
enum AnimationEdit<'n> {
    Upsert(&'n AnimationNode),
    Delete(u32),
    Reorder(u32, usize),
}
/// Rebuilds only the click groups of the main sequence. Effects keep their XML
/// unless an upsert changes what they do; other sequences, the rest of the
/// timing tree and its ids stay as they are.
fn edit_animations(w: &mut WorkingParts<'_>, slide: &str, edit: AnimationEdit<'_>) -> Result<()> {
    let xml = w.read_utf8(slide)?;
    let root = scan(&xml, None)?;
    let MainSeq {
        timing,
        ctn,
        list,
        mut effects,
        groups,
        max_id,
    } = main_sequence(&xml, &root)?;
    let tm_root = timing
        .and_then(|t| t.p("tnLst"))
        .and_then(|l| l.p("par"))
        .and_then(|p| p.p("cTn"));
    let mut ids = Ids {
        next: max_id,
        groups: groups.into(),
    };
    let tm_id = match (ctn, tm_root) {
        (None, None) => ids.fresh(),
        _ => 0,
    };
    let seq_id = match ctn.and_then(|c| c.num("id")) {
        Some(id) => id,
        None => ids.fresh(),
    };
    let find = |effects: &[Effect<'_>], id: u32| {
        effects
            .iter()
            .position(|e| e.node.as_ref().is_some_and(|n| n.ctn_id == id))
            .ok_or_else(|| PptxError::NotFound(format!("animation {id}")))
    };
    let mut build = None;
    let mut gone = vec![];
    match edit {
        AnimationEdit::Delete(id) => {
            let old = effects.remove(find(&effects, id)?);
            gone.extend(old.node.map(|n| n.target_shape_id));
        }
        AnimationEdit::Reorder(id, order) => {
            let moved = effects.remove(find(&effects, id)?);
            effects.insert(slot(&effects, order)?, moved);
        }
        AnimationEdit::Upsert(a) => {
            let spid = a.target_shape_id;
            if !nodes(&root).any(|n| n.is(NS_PML, "cNvPr") && n.num("id") == Some(spid)) {
                return Err(PptxError::NotFound(format!("shape {spid}")));
            }
            if let Some(path) = &a.motion_path {
                validate_xml10_str(path)?;
            }
            let text = nodes(&root).filter(|n| n.is(NS_PML, "sp")).any(|sp| {
                sp.p("nvSpPr")
                    .and_then(|n| n.p("cNvPr"))
                    .and_then(|c| c.num("id"))
                    == Some(spid)
            });
            let grp = text.then(|| build_group(timing, spid, a.ctn_id));
            let (id, xml) = match a.ctn_id {
                0 => {
                    let id = ids.fresh();
                    (id, effect_xml(a, id, &mut ids, grp))
                }
                id => {
                    let old = effects.remove(find(&effects, id)?);
                    let cur = old.node.as_ref().unwrap();
                    if cur.target_shape_id != spid {
                        gone.push(cur.target_shape_id);
                    }
                    let same = (
                        cur.class,
                        cur.preset_id,
                        cur.preset_subtype,
                        cur.duration_ms,
                    ) == (a.class, a.preset_id, a.preset_subtype, a.duration_ms)
                        && cur.target_shape_id == spid
                        && cur.motion_path == a.motion_path;
                    match (old.src, list) {
                        (Some((e, parent)), Some(ctx)) if same => {
                            (id, detach(&xml, e, parent, ctx, retime(&xml, e, a)?)?)
                        }
                        _ => (id, effect_xml(a, id, &mut ids, grp)),
                    }
                }
            };
            build = grp.map(|g| (spid, g));
            let effect = Effect {
                src: None,
                xml,
                trigger: a.trigger,
                end: u64::from(a.delay_ms) + u64::from(a.duration_ms),
                node: Some(AnimationNode {
                    ctn_id: id,
                    ..a.clone()
                }),
            };
            effects.insert(slot(&effects, a.order)?, effect);
        }
    }
    let decl = format!(r#" xmlns:p="{NS_PML}""#);
    let pd = match root.namespaces.get("p").map(String::as_str) {
        Some(NS_PML) => "",
        _ => decl.as_str(),
    };
    let content = sequence_xml(&effects, seq_id, &mut ids, pd);
    let change = match (timing, ctn) {
        // No effects left: drop the main sequence, or the whole time tree when
        // it held nothing else.
        (Some(t), Some(c)) if content.is_empty() => {
            let holds = |n: &Element| n.p("cTn").is_some_and(|x| std::ptr::eq(x, c));
            let host = nodes(t).find(|n| n.children.iter().any(holds));
            let seq = host.and_then(|h| h.children.iter().find(|n| holds(n)));
            let alone = tm_root
                .and_then(|r| r.p("childTnLst"))
                .is_some_and(|l| host.is_some_and(|h| std::ptr::eq(l, h)) && l.children.len() == 1);
            match (t.p("tnLst"), seq) {
                (Some(l), _) if alone => (l.range(), String::new()),
                (_, Some(s)) => (s.range(), String::new()),
                _ => (c.range(), String::new()),
            }
        }
        (Some(_), Some(c)) => match c.p("childTnLst") {
            Some(l) => replace_body(&xml, l, content),
            None => insert(
                &xml,
                c,
                c.p("subTnLst"),
                format!("<p:childTnLst{pd}>{content}</p:childTnLst>"),
            ),
        },
        _ => {
            let seq = format!(
                r#"<p:seq{pd} concurrent="1" nextAc="seek"><p:cTn id="{seq_id}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{content}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>"#
            );
            let tn = format!(
                r#"<p:tnLst{pd}><p:par><p:cTn id="{tm_id}" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>{seq}</p:childTnLst></p:cTn></p:par></p:tnLst>"#
            );
            match (timing, tm_root) {
                (_, Some(r)) => match r.p("childTnLst") {
                    Some(l) => insert(&xml, l, l.children.first(), seq),
                    None => insert(
                        &xml,
                        r,
                        r.p("subTnLst"),
                        format!("<p:childTnLst{pd}>{seq}</p:childTnLst>"),
                    ),
                },
                (Some(t), None) => match t.p("tnLst") {
                    Some(l) if l.children.is_empty() => (l.range(), tn),
                    Some(_) => {
                        return Err(PptxError::Unsupported("time tree without a root".into()))
                    }
                    None => insert(&xml, t, t.children.first(), tn),
                },
                (None, None) => {
                    let at = root.p("extLst").map_or(root.close, |e| e.span.start);
                    (at..at, format!("<p:timing{pd}>{tn}</p:timing>"))
                }
            }
        }
    };
    let out = splice(&xml, vec![change])?;
    w.stage(slide, sync_builds(out, build, &gone, pd)?);
    Ok(())
}

/// The modeled effects of the main sequence in playback order. Duration is the
/// longest behavior; delay is the effect's own start delay.
pub fn read_animations(w: &WorkingParts<'_>, slide: &str) -> Result<Vec<AnimationNode>> {
    let xml = w.read_utf8(slide)?;
    let root = scan(&xml, None)?;
    Ok(main_sequence(&xml, &root)?
        .effects
        .into_iter()
        .filter_map(|e| e.node)
        .collect())
}

/// Add an effect (`ctn_id` 0) at `order`, or change the effect with that id and
/// move it to `order`. A change of class, preset, target, duration or path
/// rewrites the effect's behaviors; trigger and delay alone are patched in place.
pub fn upsert_animation(
    w: &mut WorkingParts<'_>,
    slide: &str,
    animation: &AnimationNode,
) -> Result<()> {
    edit_animations(w, slide, AnimationEdit::Upsert(animation))
}

pub fn delete_animation(w: &mut WorkingParts<'_>, slide: &str, ctn_id: u32) -> Result<()> {
    edit_animations(w, slide, AnimationEdit::Delete(ctn_id))
}

pub fn reorder_animation(
    w: &mut WorkingParts<'_>,
    slide: &str,
    ctn_id: u32,
    order: usize,
) -> Result<()> {
    edit_animations(w, slide, AnimationEdit::Reorder(ctn_id, order))
}

/// Children of `p:presentation` that follow `p:custShowLst`.
const AFTER_CUSTOM_SHOWS: [&str; 6] = [
    "photoAlbum",
    "custDataLst",
    "kinsoku",
    "defaultTextStyle",
    "modifyVerifier",
    "extLst",
];
/// Replace the custom show with this id, or add it.
pub fn upsert_custom_show(
    w: &mut WorkingParts<'_>,
    main: &str,
    show: &CustomShowSpec,
) -> Result<()> {
    let all = slides(w, main)?;
    let mut sld = String::new();
    for id in &show.slide_ids {
        let (_, rid, _) = all
            .iter()
            .find(|s| s.0 == *id)
            .ok_or_else(|| PptxError::NotFound(format!("slide {id}")))?;
        sld += &format!(r#"<p:sld r:id="{rid}"/>"#);
    }
    let value = format!(
        r#"<p:custShow xmlns:p="{NS_PML}" xmlns:r="{NS_REL}" name="{}" id="{}"><p:sldLst>{sld}</p:sldLst></p:custShow>"#,
        xml_escape_attr(&show.name),
        show.id
    );
    validate_xml10_str(&value)?;
    let xml = w.read_utf8(main)?;
    let root = parse(&xml)?;
    let change = match root.p("custShowLst") {
        Some(lst) => match lst
            .children
            .iter()
            .find(|s| s.is(NS_PML, "custShow") && s.num("id") == Some(show.id))
        {
            Some(s) => (s.range(), value),
            None => append(&xml, lst, value),
        },
        None => insert(
            &xml,
            &root,
            root.children
                .iter()
                .find(|c| AFTER_CUSTOM_SHOWS.contains(&c.name.as_str())),
            format!(r#"<p:custShowLst xmlns:p="{NS_PML}">{value}</p:custShowLst>"#),
        ),
    };
    w.stage(main, splice(&xml, vec![change])?);
    Ok(())
}

/// Remove a custom show, and the list with its last show.
pub fn delete_custom_show(w: &mut WorkingParts<'_>, main: &str, id: u32) -> Result<()> {
    let xml = w.read_utf8(main)?;
    let root = parse(&xml)?;
    let list = root.p("custShowLst");
    let shows: Vec<&Element> = list
        .into_iter()
        .flat_map(|l| &l.children)
        .filter(|s| s.is(NS_PML, "custShow"))
        .collect();
    let show = shows
        .iter()
        .find(|s| s.num("id") == Some(id))
        .ok_or_else(|| PptxError::NotFound(format!("custom show {id}")))?;
    let range = match list {
        Some(l) if shows.len() == 1 => l.range(),
        _ => show.range(),
    };
    w.stage(main, splice(&xml, vec![(range, String::new())])?);
    Ok(())
}

/// Set the cached text of every `a:fld type="slidenum"` on the slides and their
/// notes to the slide's number in the current order, counting from
/// `p:presentation/@firstSlideNum`.
pub fn refresh_slide_number_fields(w: &mut WorkingParts<'_>, main: &str) -> Result<()> {
    let first = parse(&w.read_utf8(main)?)?
        .num::<usize>("firstSlideNum")
        .unwrap_or(1);
    for (i, (_, _, slide)) in slides(w, main)?.into_iter().enumerate() {
        let number = (first + i).to_string();
        let notes = related(w, &slide, REL_NOTES_SLIDE)?;
        for part in std::iter::once(slide).chain(notes) {
            let xml = w.read_utf8(&part)?;
            let root = scan(&xml, None)?;
            let edits: Vec<Change> = nodes(&root)
                .filter(|n| n.is(NS_DML, "fld") && n.attr("type") == Some("slidenum"))
                .filter_map(|f| f.a("t"))
                .filter(|t| t.text != number)
                .map(|t| replace_body(&xml, t, number.clone()))
                .collect();
            if !edits.is_empty() {
                w.stage(&part, splice(&xml, edits)?);
            }
        }
    }
    Ok(())
}
