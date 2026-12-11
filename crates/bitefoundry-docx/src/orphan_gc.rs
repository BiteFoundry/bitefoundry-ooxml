//! Edit-local orphan part reclamation. An edit that takes a relationship id out of the XML
//! (`DeleteImage`, `SetHeaderFooter`, a deleted table row or column, a resolved revision) records the
//! `(source_part, rel_id)` it detached; once the batch is done, each recorded id that nothing in
//! its source part mentions any more loses its relationship, and the part it pointed to goes too
//! when no relationship in the staged package still resolves to it. Only `word/media/*`,
//! `word/header*.xml` and `word/footer*.xml` are ever dropped, and nothing but the recorded
//! candidates (and the media of a header or footer dropped here) is looked at: parts that were
//! unreferenced before the edit stay where they are.

use crate::edit::{Batch, CONTENT_TYPES, REL};
use crate::reader::{next, xml_err, xml_reader};
use crate::types::DocxError;
use bitefoundry_opc::{
    parse_relationships, rels_path_for, remove_content_type_override, remove_relationship_by_id,
    resolve_rel_target, Relationship,
};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::XmlVersion;
use std::collections::HashSet;
use std::ops::Range;

/// A relationship id an edit of this batch took out of `source_part`'s XML.
pub(crate) struct DetachedCandidate {
    pub(crate) source_part: String,
    pub(crate) rel_id: String,
}

/// Records every relationship-namespace attribute value (`r:embed`, `r:id`, `r:link`, ...) of
/// the elements that start inside `span` of the main part's `xml`, which the caller is cutting.
pub(crate) fn record_span(
    batch: &mut Batch<'_>,
    xml: &str,
    span: &Range<usize>,
) -> Result<(), DocxError> {
    record_spans(batch, xml, std::slice::from_ref(span))
}

/// [`record_span`] for several cuts in one scan; `spans` are sorted and do not overlap.
pub(crate) fn record_spans(
    batch: &mut Batch<'_>,
    xml: &str,
    spans: &[Range<usize>],
) -> Result<(), DocxError> {
    let mut reader = xml_reader(xml);
    let mut spans = spans.iter().peekable();
    loop {
        let start = reader.buffer_position() as usize;
        while spans.next_if(|s| s.end <= start).is_some() {}
        let Some(from) = spans.peek().map(|s| s.start) else {
            return Ok(());
        };
        match next(&mut reader, batch.part)?.1 {
            Event::Start(e) | Event::Empty(e) if start >= from => {
                for a in e.attributes().flatten() {
                    let ns = reader.resolver().resolve_attribute(a.key).0;
                    if ns != ResolveResult::Bound(Namespace(REL)) {
                        continue;
                    }
                    if let Ok(rel_id) = a.normalized_value(XmlVersion::Implicit1_0) {
                        batch.detached.push(DetachedCandidate {
                            source_part: batch.part.to_string(),
                            rel_id: rel_id.into_owned(),
                        });
                    }
                }
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// Every relationship-namespace attribute value (`r:embed`, `r:id`, `r:link`, ...) in `xml`.
pub(crate) fn collect_rel_ids(xml: &str, part: &str) -> Result<HashSet<String>, DocxError> {
    let (mut reader, mut ids) = (xml_reader(xml), HashSet::new());
    loop {
        match next(&mut reader, part)?.1 {
            Event::Start(e) | Event::Empty(e) => {
                for a in e.attributes().flatten() {
                    let ns = reader.resolver().resolve_attribute(a.key).0;
                    if ns != ResolveResult::Bound(Namespace(REL)) {
                        continue;
                    }
                    if let Ok(rel_id) = a.normalized_value(XmlVersion::Implicit1_0) {
                        ids.insert(rel_id.into_owned());
                    }
                }
            }
            Event::Eof => return Ok(ids),
            _ => {}
        }
    }
}

/// Runs the two-stage check for every candidate of the batch against the staged package;
/// `main_xml` is the main part as the edits left it.
pub(crate) fn reclaim_detached(batch: &mut Batch<'_>, main_xml: &str) -> Result<(), DocxError> {
    let mut targets = Vec::new();
    for DetachedCandidate {
        source_part,
        rel_id,
    } in std::mem::take(&mut batch.detached)
    {
        // Stage 1: the id must be gone from the whole source part.
        let staged;
        let xml = if source_part == batch.part {
            main_xml
        } else {
            let Some(bytes) = batch.read_part_pending(&source_part)? else {
                continue;
            };
            staged = String::from_utf8(bytes).map_err(|e| xml_err(&source_part, e))?;
            &staged
        };
        if mentions(xml, &source_part, &rel_id)? {
            continue;
        }
        let rels_part = rels_path_for(&source_part);
        let Some(rels) = batch.read_part_pending(&rels_part)? else {
            continue;
        };
        let parsed = parse_relationships(&rels_part, &rels)?;
        let Some(rel) = parsed.iter().find(|r| r.id == rel_id && !is_external(r)) else {
            continue;
        };
        let Ok(target) = resolve_rel_target(&source_part, &rel.target) else {
            continue;
        };
        // A relationship to anything else stays, so its part never becomes unreachable.
        if !is_media(&target) && !is_header_footer(&target) {
            continue;
        }
        if let Some(updated) = remove_relationship_by_id(&rels, &rel_id)? {
            batch.stage_part(rels_part, updated);
            targets.push(target);
        }
    }
    // Stage 2: a target goes once no relationship of the staged package resolves to it.
    while let Some(target) = targets.pop() {
        let Some(part) = staged_names(batch)
            .into_iter()
            .find(|n| n.eq_ignore_ascii_case(&target))
        else {
            continue;
        };
        if still_referenced(batch, &part) {
            continue;
        }
        if is_header_footer(&part) {
            let rels_part = rels_path_for(&part);
            let own_rels = staged_names(batch)
                .into_iter()
                .find(|n| n.eq_ignore_ascii_case(&rels_part));
            if let Some(rels_part) = own_rels {
                // The media of this story are candidates once its relationships are gone.
                let own = internal_targets(batch, &rels_part).unwrap_or_default();
                targets.extend(own.into_iter().filter(|t| is_media(t)));
                drop_part(batch, &rels_part);
            }
        }
        drop_part(batch, &part);
        if let Some(types) = batch.read_part_pending(CONTENT_TYPES)? {
            if let Some(updated) = remove_content_type_override(&types, &part)? {
                batch.stage_part(CONTENT_TYPES.to_string(), updated);
            }
        }
    }
    Ok(())
}

/// Whether any attribute of `xml` has exactly the value `rel_id`, in any element and any
/// `mc:AlternateContent` branch. An attribute that cannot be read counts as a mention.
fn mentions(xml: &str, part: &str, rel_id: &str) -> Result<bool, DocxError> {
    let mut reader = xml_reader(xml);
    loop {
        match next(&mut reader, part)?.1 {
            Event::Start(e) | Event::Empty(e) => {
                for a in e.attributes() {
                    let value = a.ok().and_then(|a| {
                        let value = a.normalized_value(XmlVersion::Implicit1_0).ok()?;
                        Some(value.into_owned())
                    });
                    if value.is_none_or(|v| v == rel_id) {
                        return Ok(true);
                    }
                }
            }
            Event::Eof => return Ok(false),
            _ => {}
        }
    }
}

fn is_external(rel: &Relationship) -> bool {
    let mode = rel.target_mode.as_deref();
    mode.is_some_and(|m| m.eq_ignore_ascii_case("External"))
}

/// `word/media/<file>`.
fn is_media(part: &str) -> bool {
    let lower = part.to_ascii_lowercase();
    let file = lower.strip_prefix("word/media/");
    file.is_some_and(|f| !f.is_empty() && !f.contains('/'))
}

/// `word/header*.xml` or `word/footer*.xml`.
fn is_header_footer(part: &str) -> bool {
    let lower = part.to_ascii_lowercase();
    let file = lower.strip_prefix("word/").unwrap_or_default();
    (file.starts_with("header") || file.starts_with("footer"))
        && file.ends_with(".xml")
        && !file.contains('/')
}

/// Every part name of the package as staged: the source's, less the removed, plus the added.
fn staged_names(batch: &Batch<'_>) -> Vec<String> {
    let source = batch.package.entry_names().iter();
    let names = source.chain(batch.patch.added.keys());
    names
        .filter(|n| !batch.patch.removed.contains(*n))
        .cloned()
        .collect()
}

/// The part a `.rels` part belongs to (`""` for the package relationships).
fn rels_source(rels_part: &str) -> Option<String> {
    let (dir, file) = rels_part.rsplit_once('/')?;
    let file = &file[..file.len().checked_sub(".rels".len())?];
    let dir = match dir.rsplit_once('/') {
        Some((parent, rels)) if rels.eq_ignore_ascii_case("_rels") => format!("{parent}/"),
        None if dir.eq_ignore_ascii_case("_rels") => String::new(),
        _ => return None,
    };
    Some(format!("{dir}{file}"))
}

/// The parts the internal relationships of the staged `rels_part` resolve to; `None` when the
/// part cannot be read as relationships.
fn internal_targets(batch: &Batch<'_>, rels_part: &str) -> Option<Vec<String>> {
    let source = rels_source(rels_part)?;
    let bytes = batch.read_part_pending(rels_part).ok()??;
    let rels = parse_relationships(rels_part, &bytes).ok()?;
    let internal = rels.iter().filter(|r| !is_external(r));
    Some(
        internal
            .filter_map(|r| resolve_rel_target(&source, &r.target).ok())
            .collect(),
    )
}

/// Whether an internal relationship of any surviving `.rels` part resolves to `part`. A
/// relationships part that cannot be read counts as a reference.
fn still_referenced(batch: &Batch<'_>, part: &str) -> bool {
    let names = staged_names(batch);
    let mut rels_parts = names
        .iter()
        .filter(|n| n.to_ascii_lowercase().ends_with(".rels"));
    rels_parts.any(|rels_part| match internal_targets(batch, rels_part) {
        Some(targets) => targets.iter().any(|t| t.eq_ignore_ascii_case(part)),
        None => true,
    })
}

/// Takes `part` out of the staged package, whether it came with the source or with this batch.
fn drop_part(batch: &mut Batch<'_>, part: &str) {
    batch.patch.added.remove(part);
    if batch.package.has_part(part) {
        batch.patch.remove(part);
    }
}
