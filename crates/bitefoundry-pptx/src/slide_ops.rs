//! Presentation edits against the staged relationship graph.
use crate::{types::*, xml_util::*, WorkingParts};
use bitefoundry_opc::{rels_path_for, rels_source, resolve_rel_target};
use std::{
    collections::{BTreeMap, BTreeSet},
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
    let id = (256..=2_147_483_647)
        .find(|n| !ids.contains(n))
        .ok_or_else(|| PptxError::InvalidPptx("no free slide ID".into()))?;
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
    collect(w, main, part)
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
    Ok(())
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
pub fn set_transition(
    w: &mut WorkingParts<'_>,
    slide: &str,
    spec: Option<&TransitionSpec>,
) -> Result<()> {
    let xml = w.read_utf8(slide)?;
    let root = parse(&xml)?;
    let mut value = String::new();
    if let Some(t) = spec {
        if t.kind.is_empty()
            || !t.kind.bytes().all(|c| c.is_ascii_alphanumeric())
            || !t.kind.as_bytes()[0].is_ascii_alphabetic()
        {
            return Err(PptxError::InvalidPptx("transition name".into()));
        }
        let extended = [
            "vortex",
            "cube",
            "gallery",
            "doors",
            "ferris",
            "morph",
            "prism",
            "ripple",
            "shred",
            "switch",
            "flip",
            "glitter",
            "honeycomb",
            "pan",
            "window",
            "orbit",
            "flythrough",
            "conveyor",
            "rotate",
            "flash",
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
        ]
        .contains(&t.kind.as_str());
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
        let prefix = if extended { "p14" } else { "p" };
        let effect = patch_attr(
            &format!("<{prefix}:{}/>", t.kind),
            "dir",
            t.direction.as_deref(),
        )?;
        let fallback = if extended { "<p:fade/>" } else { &effect };
        value = format!("{tag}{fallback}</p:transition>");
        if extended || t.duration_ms.is_some() {
            let duration = t.duration_ms.map(|n| n.to_string());
            let choice = patch_attr(&tag, "p14:dur", duration.as_deref())?;
            value = format!(
                r#"<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p14="{NS_P14}"><mc:Choice Requires="p14">{choice}{effect}</p:transition></mc:Choice><mc:Fallback>{value}</mc:Fallback></mc:AlternateContent>"#
            );
        }
    }
    let change = match root.p("transition") {
        Some(n) => {
            let range = n
                .alt_wrapper
                .as_ref()
                .filter(|wrapper| wrapper.single_child)
                .map_or_else(|| n.range(), |wrapper| wrapper.span.start..wrapper.span.end);
            (range, value)
        }
        None => insert(
            &xml,
            &root,
            root.p("timing").or_else(|| root.p("extLst")),
            value,
        ),
    };
    w.stage(slide, splice(&xml, vec![change])?);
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

pub fn read_transition(_w: &WorkingParts<'_>, _slide: &str) -> Result<Option<TransitionSpec>> {
    Err(PptxError::Unsupported("transition read".into()))
}

/// The main sequence in playback order.
pub fn read_animations(_w: &WorkingParts<'_>, _slide: &str) -> Result<Vec<AnimationNode>> {
    Err(PptxError::Unsupported("animation read".into()))
}

pub fn upsert_animation(
    _w: &mut WorkingParts<'_>,
    _slide: &str,
    _animation: &AnimationNode,
) -> Result<()> {
    Err(PptxError::Unsupported("animation edit".into()))
}

pub fn delete_animation(_w: &mut WorkingParts<'_>, _slide: &str, _ctn_id: u32) -> Result<()> {
    Err(PptxError::Unsupported("animation edit".into()))
}

pub fn reorder_animation(
    _w: &mut WorkingParts<'_>,
    _slide: &str,
    _ctn_id: u32,
    _order: usize,
) -> Result<()> {
    Err(PptxError::Unsupported("animation edit".into()))
}

pub fn upsert_custom_show(
    _w: &mut WorkingParts<'_>,
    _main: &str,
    _show: &CustomShowSpec,
) -> Result<()> {
    Err(PptxError::Unsupported("custom show edit".into()))
}

pub fn delete_custom_show(_w: &mut WorkingParts<'_>, _main: &str, _id: u32) -> Result<()> {
    Err(PptxError::Unsupported("custom show edit".into()))
}
