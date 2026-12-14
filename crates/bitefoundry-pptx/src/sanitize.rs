//! Selective metadata and slide cleanup.
use crate::{slide_ops::*, xml_util::*, Result, WorkingParts};
use bitefoundry_opc::resolve_rel_target;
pub fn sanitize(
    w: &mut WorkingParts<'_>,
    main: &str,
    doc_props: bool,
    thumbnail: bool,
    comments: bool,
    notes: bool,
    hidden_slides: bool,
) -> Result<()> {
    for r in w.read_rels("")? {
        if (doc_props
            && (r.rel_type == REL_CORE
                || r.rel_type.ends_with("/extended-properties")
                || r.rel_type.ends_with("/custom-properties")))
            || (thumbnail && r.rel_type.ends_with("/thumbnail"))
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
