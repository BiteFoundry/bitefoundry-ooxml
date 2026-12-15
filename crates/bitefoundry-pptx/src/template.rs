//! Presentation, template and slide-show content types and VBA ownership.
use crate::{
    blank::{PPTM_CT, PPTX_CT},
    overlay::{WorkingParts, CONTENT_TYPES},
    xml_util::*,
    Result,
};
use bitefoundry_opc::{rels_path_for, remove_content_type_default, resolve_rel_target, OpcPackage};

pub fn has_vba_macros(pkg: &OpcPackage, main: &str) -> Result<bool> {
    has_project(&WorkingParts::new(pkg), main)
}

pub(crate) fn has_project(w: &WorkingParts<'_>, main: &str) -> Result<bool> {
    for r in w.read_rels(main)? {
        if !r.is_external()
            && r.rel_type.ends_with("/vbaProject")
            && w.has_part(&resolve_rel_target(main, &r.target)?)
        {
            return Ok(true);
        }
    }
    Ok(false)
}

pub fn strip_vba_macros(w: &mut WorkingParts<'_>, main: &str) -> Result<()> {
    let mut sources = vec![main.to_owned()];
    let mut parts = std::collections::BTreeSet::new();
    while let Some(source) = sources.pop() {
        for rel in w.read_rels(&source)? {
            let name = rel.rel_type.rsplit('/').next().unwrap_or_default();
            if !rel.is_external()
                && (matches!(name, "vbaProject" | "pptVbaData")
                    || name.starts_with("vbaProjectSignature"))
            {
                let path = resolve_rel_target(&source, &rel.target)?;
                if source == main {
                    w.remove_rel(main, &rel.id)?;
                }
                if parts.insert(path.clone()) {
                    sources.push(path);
                }
            }
        }
    }
    if parts.is_empty() {
        return Ok(());
    }
    for part in parts {
        w.remove(&part);
        w.remove(&rels_path_for(&part));
        w.remove_ct_override(&part)?;
    }
    if !w
        .part_names()
        .iter()
        .any(|s| s.to_ascii_lowercase().ends_with(".bin"))
    {
        if let Some(ct) = remove_content_type_default(&w.read(CONTENT_TYPES)?, "bin")? {
            w.stage(CONTENT_TYPES, ct);
        }
    }
    Ok(())
}

pub fn presentation_content_type(w: &WorkingParts<'_>, main: &str) -> Result<Option<String>> {
    let types = parse(&w.read_utf8(CONTENT_TYPES)?)?;
    Ok(types
        .children
        .iter()
        .find(|n| {
            n.name == "Override"
                && n.attr("PartName")
                    .is_some_and(|p| p.trim_start_matches('/').eq_ignore_ascii_case(main))
        })
        .and_then(|n| n.attr("ContentType"))
        .map(Into::into))
}

/// [instantiate], skipped for a .pptx without macros whose content types and main
/// relationships this batch leaves alone. `base_ct` and `base_has_vba` describe the package.
pub(crate) fn instantiate_fast(
    w: &mut WorkingParts<'_>,
    main: &str,
    strip_macros: bool,
    base_ct: Option<&str>,
    base_has_vba: bool,
) -> Result<()> {
    if !strip_macros
        && !base_has_vba
        && base_ct == Some(PPTX_CT)
        && w.stamp(CONTENT_TYPES) == 0
        && w.stamp(&rels_path_for(main)) == 0
    {
        return Ok(());
    }
    instantiate(w, main, strip_macros)
}

/// Instantiate .potx/.potm/.ppsx/.ppsm as a presentation.
pub fn instantiate(w: &mut WorkingParts<'_>, main: &str, strip_macros: bool) -> Result<()> {
    let ct = presentation_content_type(w, main)?.unwrap_or_default();
    let enabled = has_project(w, main)?;
    if strip_macros {
        strip_vba_macros(w, main)?;
    }
    let mime = if enabled && !strip_macros {
        PPTM_CT
    } else {
        PPTX_CT
    };
    if ct != mime
        && (ct.contains(".template.") || ct.contains(".slideshow.") || ct == PPTM_CT || enabled)
    {
        w.ensure_ct_override(main, mime)?;
    }
    Ok(())
}
