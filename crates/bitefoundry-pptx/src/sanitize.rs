//! Selective metadata and slide cleanup.
use crate::{overlay::CONTENT_TYPES, slide_ops::*, xml_util::*, Result, WorkingParts};
use bitefoundry_opc::{resolve_rel_target, OpcPackage};

fn remove_properties(w: &mut WorkingParts<'_>) -> Result<()> {
    let parts = [
        "docProps/core.xml",
        "docProps/app.xml",
        "docProps/custom.xml",
    ];
    for r in w.read_rels("")? {
        let property = r.rel_type == REL_CORE
            || r.rel_type.ends_with("/extended-properties")
            || r.rel_type.ends_with("/custom-properties");
        let target = (!r.is_external())
            .then(|| resolve_rel_target("", &r.target))
            .transpose()?;
        let standard = target
            .as_ref()
            .is_some_and(|t| parts.iter().any(|p| p.eq_ignore_ascii_case(t)));
        if !property && !standard {
            continue;
        }
        w.remove_rel("", &r.id)?;
        if let Some(path) = target.filter(|_| !standard) {
            // Preserve business data even if mislabeled as a property.
            let lower = path.to_ascii_lowercase();
            let protected = [
                "customxml/",
                "printersettings/",
                "ppt/printersettings/",
                "ppt/tags/",
            ]
            .iter()
            .any(|dir| lower.starts_with(dir));
            if !protected && inbound(w, &path)? == 0 {
                drop_part(w, &path)?;
            }
        }
    }
    for part in parts {
        drop_part(w, part)?;
    }
    Ok(())
}

fn clean_workbooks(w: &mut WorkingParts<'_>) -> Result<()> {
    let types = parse(&w.read_utf8(CONTENT_TYPES)?)?;
    let mut defaults = std::collections::BTreeSet::new();
    let mut overrides = std::collections::BTreeMap::new();
    for t in types.children {
        let xlsx = t
            .attr("ContentType")
            .is_some_and(|v| v.eq_ignore_ascii_case(XLSX_CT));
        if let Some(path) = t.attr("PartName") {
            overrides.insert(path.trim_start_matches('/').to_ascii_lowercase(), xlsx);
        } else if let Some(ext) = t.attr("Extension").filter(|_| xlsx) {
            defaults.insert(ext.to_ascii_lowercase());
        }
    }
    for part in w.part_names() {
        let path = part.to_ascii_lowercase();
        let workbook = overrides.get(&path).copied().unwrap_or_else(|| {
            path.rsplit_once('.')
                .is_some_and(|(_, ext)| defaults.contains(ext))
        });
        if workbook || (path.starts_with("ppt/embeddings/") && path.ends_with(".xlsx")) {
            let pkg = OpcPackage::from_bytes(w.read(&part)?, Default::default())?;
            let mut book = WorkingParts::new(&pkg);
            remove_properties(&mut book)?;
            let (patch, replay) = book.into_patch_and_replay(false)?;
            if !replay.deltas.is_empty() {
                w.stage(&part, pkg.save_patched_to_bytes(&patch)?);
            }
        }
    }
    Ok(())
}

pub fn sanitize(
    w: &mut WorkingParts<'_>,
    main: &str,
    doc_props: bool,
    thumbnail: bool,
    comments: bool,
    notes: bool,
    hidden_slides: bool,
) -> Result<()> {
    if doc_props {
        remove_properties(w)?;
        clean_workbooks(w)?;
    }
    if thumbnail {
        for r in w
            .read_rels("")?
            .iter()
            .filter(|r| r.rel_type.ends_with("/thumbnail"))
        {
            w.remove_rel("", &r.id)?;
            if !r.is_external() {
                let part = resolve_rel_target("", &r.target)?;
                if inbound(w, &part)? == 0 {
                    drop_part(w, &part)?
                }
            }
        }
    }
    for (id, _, slide) in slides(w, main)? {
        if hidden_slides && parse(&w.read_utf8(&slide)?)?.flag("show") == Some(false) {
            delete_slide(w, main, id)?;
            continue;
        }
        for r in w.read_rels(&slide)? {
            if (comments
                && matches!(
                    r.rel_type.as_str(),
                    REL_COMMENTS_MODERN | REL_COMMENTS_LEGACY
                ))
                || (notes && r.rel_type == REL_NOTES_SLIDE)
            {
                if r.rel_type == REL_COMMENTS_MODERN {
                    let xml = w.read_utf8(&slide)?;
                    let root = scan(&xml, None)?;
                    let mut edits = vec![];
                    for parent in nodes(&root) {
                        for n in parent.children.iter().filter(|n| {
                            n.is(NS_P188, "commentRel") && n.attr_ns(NS_REL, "id") == Some(&r.id)
                        }) {
                            let remove = if parent.is(NS_PML, "ext") && parent.children.len() == 1 {
                                parent
                            } else {
                                n
                            };
                            edits.push((remove.range(), String::new()));
                        }
                    }
                    w.stage(&slide, splice(&xml, edits)?);
                }
                w.remove_rel(&slide, &r.id)?;
                if !r.is_external() {
                    collect(w, main, &resolve_rel_target(&slide, &r.target)?)?
                }
            }
        }
    }
    if comments {
        for r in w.read_rels(main)?.iter().filter(|r| {
            matches!(
                r.rel_type.as_str(),
                REL_AUTHORS_MODERN | REL_COMMENT_AUTHORS_LEGACY
            )
        }) {
            w.remove_rel(main, &r.id)?;
            if !r.is_external() {
                drop_part(w, &resolve_rel_target(main, &r.target)?)?
            }
        }
    }
    Ok(())
}
