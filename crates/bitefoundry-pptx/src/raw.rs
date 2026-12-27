//! Raw XML edits and added parts in an edit batch, and the structural check of presentation bytes.

use crate::overlay::WorkingParts;
use crate::{PptxError, Result};
use bitefoundry_opc::{
    has_root, rel_target, rels_path_for, resolve_rel_target, validate_package_with, xml_attributes,
    AddPart, RawSet, ValidationReport,
};
use std::collections::{BTreeSet, HashSet};

const SLIDES: &str = "/p:presentation/p:sldIdLst/p:sldId";

/// Applies `op`, edit `index` of its batch, to a deck with the main part `main`.
pub(crate) fn raw_set(
    w: &mut WorkingParts<'_>,
    main: &str,
    index: usize,
    op: &RawSet,
    strip_macros: bool,
) -> Result<()> {
    let change = w.added.raw_set(&*w, w.part_names(), index, op)?;
    if change.drops_macros && !strip_macros {
        return Err(PptxError::MacroLossRequiresConsent);
    }
    let lists_slides = [main, &rels_path_for(main)]
        .iter()
        .any(|p| p.eq_ignore_ascii_case(&change.part));
    let before = lists_slides.then(|| listed(w, main)).transpose()?;
    w.stage(&change.part, change.bytes);
    if let Some(before) = before {
        let after = listed(w, main)?;
        if let Some(lost) = before.difference(&after).next() {
            return Err(PptxError::Unsupported(format!(
                "raw_set would detach slide {lost}; use DeleteSlide"
            )));
        }
    }
    Ok(())
}

/// Every id of the slide list and every part it leads to. An entry may lead nowhere until a later
/// edit gives it the relationship of an added part.
fn listed(w: &WorkingParts<'_>, main: &str) -> Result<BTreeSet<String>> {
    let rels = w.read_rels(main)?;
    let slides = xml_attributes(main, &w.read(main)?, SLIDES, &["id", "r:id"])?;
    let mut found = BTreeSet::new();
    for slide in slides {
        let rel = rels.iter().find(|r| Some(&r.id) == slide[1].as_ref());
        found.extend(rel.and_then(|r| resolve_rel_target(main, &r.target).ok()));
        found.extend(slide.into_iter().next().flatten());
    }
    Ok(found)
}

/// Stages the part `op` adds as edit `index` of its batch.
pub(crate) fn add_part(w: &mut WorkingParts<'_>, index: usize, op: &AddPart) -> Result<()> {
    let (patch, added) = bitefoundry_opc::add_part(&*w, op)?;
    for (part, bytes) in patch.modified.into_iter().chain(patch.added) {
        w.stage(&part, bytes);
    }
    w.added.record(index, added);
    Ok(())
}

/// Checks presentation bytes without loading the deck: the package as
/// [`bitefoundry_opc::validate_package`] does, its main part, and that every entry of the slide
/// list has an id of its own and leads to a slide.
pub fn validate(bytes: &[u8]) -> ValidationReport {
    validate_package_with(bytes, "/p:presentation", |package, main, report| {
        let xml = package.read_part(main).unwrap_or_default();
        // a part that cannot be read is reported already
        let slides = xml_attributes(main, &xml, SLIDES, &["id", "r:id"]).unwrap_or_default();
        let mut seen = HashSet::new();
        for (i, slide) in slides.iter().enumerate() {
            let id = slide[0].as_deref().and_then(|id| id.parse::<u32>().ok());
            match id.filter(|id| (256..1 << 31).contains(id)) {
                Some(id) if !seen.insert(id) => {
                    let why = format!("slide id {id} is listed more than once");
                    report.push(main, "duplicate_slide_id", why);
                }
                Some(_) => {}
                None => {
                    let why = format!("slide {} has no valid id: {:?}", i + 1, slide[0]);
                    report.push(main, "invalid_slide_id", why);
                }
            }
            let rel = slide[1].as_deref().unwrap_or_default();
            let leads = |(kind, part): (String, String)| {
                kind == "slide" && has_root(package, &part, "/p:sld")
            };
            if !rel_target(package, main, rel).is_some_and(leads) {
                let why = format!("slide {}: r:id {rel:?} leads to no slide part", i + 1);
                report.push(main, "missing_slide_part", why);
            }
        }
    })
}
