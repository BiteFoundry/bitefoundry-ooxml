//! Raw XML edits and added parts in an edit batch, and the structural check of document bytes.

use crate::edit::Batch;
use crate::orphan_gc::staged_names;
use crate::reader::{parse_styles, related_part};
use crate::sdt::range_hits_locked_sdt;
use crate::types::DocxError;
use bitefoundry_opc::{
    raw_xml, resolve_rel_target, strip_utf8_bom, validate_package_with, xml_attributes, AddPart,
    AddedPart, OpcError, PartView, RawSet, ValidationReport,
};
use std::collections::HashSet;
use std::ops::Range;
use std::sync::Arc;

/// The batch's parts, with the main part as the edits before this one left it.
struct Staged<'a, 'b> {
    batch: &'a Batch<'b>,
    main_xml: &'a str,
}

impl PartView for Staged<'_, '_> {
    fn stored_name(&self, name: &str) -> Option<String> {
        let mut names = staged_names(self.batch).into_iter();
        names.find(|n| n.eq_ignore_ascii_case(name))
    }

    fn part_bytes(&self, name: &str) -> Result<Vec<u8>, OpcError> {
        if name == self.batch.main {
            let bom = &"\u{feff}".as_bytes()[..self.batch.bom];
            return Ok([bom, self.main_xml.as_bytes()].concat());
        }
        match self.batch.read_part_pending(name) {
            Ok(bytes) => bytes.ok_or_else(|| OpcError::PartNotFound(name.into())),
            Err(DocxError::Opc(e)) => Err(e),
            Err(e) => Err(OpcError::Raw {
                part: name.into(),
                message: e.to_string(),
            }),
        }
    }
}

/// Refuses a change of the bytes `at` of `part` that touches a locked content control (`w:lock`),
/// its lock included. One locked against deletion only still takes changes of what it holds.
fn check_locks(view: &Staged<'_, '_>, part: &str, at: &Range<usize>) -> Result<(), DocxError> {
    const LOCK: &str = "//w:sdt/w:sdtPr/w:lock";
    let xml = view.part_bytes(part)?;
    // the name of an element, unlike a value, cannot be spelled with character references
    if !xml.windows(4).any(|w| w == b"lock") {
        return Ok(());
    }
    let spans = |xpath| raw_xml(view, part, Some(xpath), None, None).map(|r| r.spans);
    let (sdts, contents) = (spans("//w:sdt")?, spans("//w:sdt/w:sdtContent")?);
    let holds = |outer: &Range<usize>, inner: &Range<usize>| {
        outer.start <= inner.start && inner.end <= outer.end
    };
    let kinds = xml_attributes(part, &xml, LOCK, &["w:val"])?;
    for (lock, kind) in spans(LOCK)?.iter().zip(kinds) {
        let why = match kind[0].as_deref() {
            Some("sdtLocked") => "deletion",
            Some("contentLocked" | "sdtContentLocked") => "content changes",
            _ => continue,
        };
        // in document order the last control around the lock is its own, and the first content in
        // that control is the control's
        let Some(sdt) = sdts.iter().rfind(|s| holds(s, lock)) else {
            continue;
        };
        let content = contents.iter().find(|c| holds(sdt, c));
        let inside =
            content.is_some_and(|c| c.start < at.start && at.start < c.end && at.end <= c.end);
        if range_hits_locked_sdt(std::slice::from_ref(sdt), at.clone())
            && !(inside && why == "deletion")
        {
            return crate::edit::invalid(format!(
                "raw_set would change a content control of {part} that is locked against {why} \
                 (w:lock)"
            ));
        }
    }
    Ok(())
}

/// Applies `op` and returns the main part's XML.
pub(crate) fn raw_set(
    batch: &mut Batch<'_>,
    main_xml: &str,
    op: &RawSet,
) -> Result<String, DocxError> {
    let view = Staged { batch, main_xml };
    let change =
        batch
            .added_parts
            .raw_set(&view, staged_names(batch), batch.outcome.applied, op)?;
    if change.drops_macros {
        let why = "raw_set cannot take the document's macros away";
        return Err(DocxError::Unsupported(why.into()));
    }
    check_locks(&view, &change.part, &change.at)?;
    let old = view.part_bytes(&change.part)?;
    let (body, bom) = strip_utf8_bom(&change.bytes);
    let is_main = change.part == batch.main;
    if is_main && bom != batch.bom {
        return crate::edit::invalid("raw_set cannot change the byte order mark".into());
    }
    let text = std::str::from_utf8(body).map(str::to_owned);
    batch.forget_ids(&change.part);
    for bytes in [&old[..], &change.bytes] {
        if let Ok(xml) = std::str::from_utf8(&bytes[strip_utf8_bom(bytes).1..]) {
            batch.reserve_para_ids(&change.part, xml)?;
        }
    }
    if is_main {
        let xml = text.map_err(|e| crate::reader::xml_err(&change.part, e))?;
        batch.sync_ids(&xml, &change.part)?;
        return Ok(xml);
    }
    batch.stage_part(change.part, change.bytes);
    reload_styles(batch)?;
    Ok(main_xml.to_owned())
}

/// Stages the part `op` adds.
pub(crate) fn add_part(
    batch: &mut Batch<'_>,
    main_xml: &str,
    op: &AddPart,
) -> Result<(), DocxError> {
    let (patch, added) = bitefoundry_opc::add_part(&Staged { batch, main_xml }, op)?;
    for (part, bytes) in patch.modified.into_iter().chain(patch.added) {
        batch.stage_part(part, bytes);
    }
    batch.added_parts.record(batch.outcome.applied, added);
    reload_styles(batch)
}

/// What the batch's added parts are in the end.
pub(crate) fn added_parts(batch: &Batch<'_>, main_xml: &str) -> Result<Vec<AddedPart>, DocxError> {
    Ok(batch.added_parts.live(&Staged { batch, main_xml })?)
}

/// Has the edits after this one see the styles part as it is staged now.
fn reload_styles(batch: &mut Batch<'_>) -> Result<(), DocxError> {
    let rels = batch.main_rels()?;
    let Some(rel) = rels.iter().find(|r| r.rel_type.ends_with("/styles")) else {
        return Ok(());
    };
    let part = resolve_rel_target(batch.main, &rel.target)?;
    if let Some(bytes) = batch.read_part_pending(&part)? {
        let xml = std::str::from_utf8(&bytes).map_err(|e| crate::reader::xml_err(&part, e))?;
        batch.styles = Arc::new(parse_styles(&part, xml, batch.styles.theme.clone())?);
    }
    Ok(())
}

/// Checks document bytes without loading the document: the package as
/// [`bitefoundry_opc::validate_package`] does, its main part, and that style ids are unique.
pub fn validate(bytes: &[u8]) -> ValidationReport {
    validate_package_with(bytes, "/w:document", |package, main, report| {
        // a part that cannot be read is reported already
        let Ok(Some(part)) = related_part(package, main, "/styles") else {
            return;
        };
        let xml = package.read_part(&part).unwrap_or_default();
        let styles = xml_attributes(&part, &xml, "/w:styles/w:style", &["w:styleId"]);
        let mut seen = HashSet::new();
        for id in styles.unwrap_or_default().into_iter().flatten().flatten() {
            if !seen.insert(id.clone()) {
                let why = format!("style id {id:?} is defined more than once");
                report.push(&part, "duplicate_style_id", why);
            }
        }
    })
}
