//! Document protection (`<w:documentProtection>` in the settings part): reading it, deciding
//! whether a whole batch of edits may run under it, writing it, and cutting it out on explicit
//! request; with it the `<w:trackRevisions>` switch of the same part.
//! Every write entry (`apply_edits_*`, `fill_*`, `compare_*`) asks here before it changes anything.

use crate::edit::{splice, Batch};
use crate::headers_footers::SETTINGS_ORDER;
use crate::page_setup::{children, on};
use crate::reader::{related_part, xml_err};
use crate::types::{DocEdit, DocumentProtection, DocxError, EditOptions, ProtectionKind};
use crate::DocxDocument;
use bitefoundry_opc::{strip_utf8_bom, OpcPackage, PackagePatch};

const ELEMENT: &str = "documentProtection";
const TRACK: &str = "trackRevisions";

/// The settings part the main part points to through its internal `/settings` relationship.
fn settings_part(package: &OpcPackage, main_part: &str) -> Result<Option<String>, DocxError> {
    Ok(related_part(package, main_part, "/settings")?.filter(|p| package.has_part(p)))
}

/// `None` when the settings part has no `<w:documentProtection>`. A present element with no
/// `w:enforcement` is enforced, as Word does (MS-OI29500 §2.1.402).
pub(crate) fn parse_protection(
    package: &OpcPackage,
    main_part: &str,
) -> Result<Option<DocumentProtection>, DocxError> {
    let Some(part) = settings_part(package, main_part)? else {
        return Ok(None);
    };
    let kids = children(&package.read_part_xml_utf8(&part)?, &part)?;
    let found = kids.iter().find(|k| k.name == ELEMENT);
    Ok(found.map(|k| DocumentProtection {
        kind: match k.attr("edit") {
            Some("readOnly") => ProtectionKind::ReadOnly,
            Some("comments") => ProtectionKind::Comments,
            Some("trackedChanges") => ProtectionKind::TrackedChanges,
            Some("forms") => ProtectionKind::Forms,
            _ => ProtectionKind::None,
        },
        enforced: on(k.attr("enforcement")),
        formatting: matches!(k.attr("formatting"), Some("1" | "true" | "on")),
    }))
}

/// Whether the settings part turns `<w:trackRevisions>` on.
pub(crate) fn parse_track_revisions(
    package: &OpcPackage,
    main_part: &str,
) -> Result<bool, DocxError> {
    let Some(part) = settings_part(package, main_part)? else {
        return Ok(false);
    };
    let kids = children(&package.read_part_xml_utf8(&part)?, &part)?;
    let track = kids.iter().find(|k| k.name == TRACK);
    Ok(track.is_some_and(|k| on(k.attr("val"))))
}

/// Makes `new` the only `<w:{name}>` child of the settings part, at its place in
/// [`SETTINGS_ORDER`]; an empty `new` removes the element. A document without a settings part
/// gets one.
fn set_setting(batch: &mut Batch<'_>, name: &str, new: String) -> Result<(), DocxError> {
    let mut settings = batch.ensure_settings_part()?;
    let kids = children(&settings.xml, &settings.part)?;
    let rank = |n: &str| SETTINGS_ORDER.iter().position(|o| *o == n);
    let rank = |n: &str| rank(n).unwrap_or(usize::MAX);
    let mut same = kids.iter().filter(|k| k.name == name);
    let at = match same.next() {
        Some(kid) => kid.range.clone(),
        None => {
            let at = match kids.iter().find(|k| rank(&k.name) > rank(name)) {
                Some(later) => later.range.start,
                None if new.is_empty() => 0,
                None => (settings.xml.rfind("</"))
                    .ok_or_else(|| xml_err(&settings.part, "no </w:settings> end tag"))?,
            };
            at..at
        }
    };
    let mut edits = vec![(at, new)];
    edits.extend(same.map(|k| (k.range.clone(), String::new())));
    settings.xml = splice(&settings.xml, edits);
    settings.save(batch);
    Ok(())
}

pub(crate) fn apply_set_track_revisions(
    batch: &mut Batch<'_>,
    enabled: bool,
) -> Result<(), DocxError> {
    let new = if enabled { "<w:trackRevisions/>" } else { "" };
    set_setting(batch, TRACK, new.to_string())
}

/// Writes `protection` without a password hash in place of the document's own; `None` removes it.
pub(crate) fn apply_set_protection(
    batch: &mut Batch<'_>,
    protection: Option<&DocumentProtection>,
) -> Result<(), DocxError> {
    let new = protection.map_or(String::new(), |p| {
        let edit = match p.kind {
            ProtectionKind::ReadOnly => "readOnly",
            ProtectionKind::Comments => "comments",
            ProtectionKind::TrackedChanges => "trackedChanges",
            ProtectionKind::Forms => "forms",
            ProtectionKind::None => "none",
        };
        let formatting = if p.formatting {
            r#" w:formatting="1""#
        } else {
            ""
        };
        let enforcement = u8::from(p.enforced);
        format!(
            r#"<w:documentProtection w:edit="{edit}"{formatting} w:enforcement="{enforcement}"/>"#
        )
    });
    set_setting(batch, ELEMENT, new)
}

pub(crate) fn active<'a>(
    protection: Option<&'a DocumentProtection>,
    opts: &EditOptions,
) -> Option<&'a DocumentProtection> {
    protection.filter(|p| p.enforced && !opts.force_unprotect)
}

pub(crate) fn blocked(kind: ProtectionKind, detail: String) -> DocxError {
    DocxError::ProtectedDocument { kind, detail }
}

/// The variant name of an edit, e.g. `SetParagraph`.
fn op_name(edit: &DocEdit) -> String {
    let debug = format!("{edit:?}");
    let name = debug.split(|c: char| !c.is_alphanumeric()).next();
    name.unwrap_or_default().to_string()
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Access {
    Comment,
    Tracked,
    Other,
}

/// Editing restriction and whether direct formatting is affected.
fn classify(edit: &DocEdit) -> (Access, bool) {
    use Access::{Comment, Other, Tracked};
    let styled = |runs: &[crate::types::StyledRunInput]| {
        runs.iter().any(|r| {
            r.bold
                || r.italic
                || r.underline
                || r.strike
                || r.font.is_some()
                || r.font_size_half_pt.is_some()
                || r.color.is_some()
                || r.highlight.is_some()
                || r.shading.is_some()
                || r.vert_align.is_some()
                || r.caps
                || r.small_caps
                || r.char_style.is_some()
                || r.underline_style.is_some()
                || r.double_strike.is_some()
                || r.letter_spacing_twips.is_some()
                || r.east_asia_font.is_some()
        })
    };
    match edit {
        DocEdit::EditHeaderFooter { edits, .. } | DocEdit::EditNoteStory { edits, .. } => {
            let mut tracked = !edits.is_empty();
            let mut formats = false;
            for nested in edits {
                let (access, format) = classify(nested);
                tracked &= access == Tracked;
                formats |= format;
            }
            (if tracked { Tracked } else { Other }, formats)
        }
        DocEdit::SetParagraphProps { .. }
        | DocEdit::SetParagraphStyle { .. }
        | DocEdit::FormatSpan { .. }
        | DocEdit::SetParagraphList { .. } => (Tracked, true),
        DocEdit::TableStyleCell { .. }
        | DocEdit::SetTableLayout { .. }
        | DocEdit::SetTableRowProps { .. }
        | DocEdit::SetTableProps { .. }
        | DocEdit::SetPageDecorations { .. }
        | DocEdit::SetPageSetup { .. }
        | DocEdit::SetSectionColumns { .. }
        | DocEdit::UpsertStyle { .. }
        | DocEdit::PatchStyleRun { .. }
        | DocEdit::SetDocDefaults { .. }
        | DocEdit::RawSet(..)
        | DocEdit::AddPart(..) => (Other, true),
        DocEdit::SetParagraph {
            runs,
            align,
            spacing,
            indent,
            page_break_before,
            ..
        } => (
            Tracked,
            styled(runs)
                || align.is_some()
                || spacing.is_some()
                || indent.is_some()
                || page_break_before.is_some(),
        ),
        DocEdit::InsertParagraphAfter {
            runs,
            align,
            style_id,
            list,
            ..
        } => (
            Tracked,
            styled(runs) || align.is_some() || style_id.is_some() || list.is_some(),
        ),
        DocEdit::ReplaceText { .. }
        | DocEdit::DeleteParagraph { .. }
        | DocEdit::DeleteTable { .. }
        | DocEdit::TableAddRow { .. }
        | DocEdit::TableDeleteRow { .. } => (Tracked, false),
        DocEdit::AddBookmark { .. }
        | DocEdit::DeleteBookmark { .. }
        | DocEdit::InsertField { .. }
        | DocEdit::InsertSectionBreak { .. }
        | DocEdit::DeleteSectionBreak { .. }
        | DocEdit::InsertTable { .. }
        | DocEdit::TableAddCol { .. }
        | DocEdit::TableDeleteCol { .. }
        | DocEdit::InsertImage { .. }
        | DocEdit::InsertInlineImage { .. }
        | DocEdit::ReplaceImage { .. }
        | DocEdit::InsertTextbox { .. }
        | DocEdit::DeleteTextbox { .. }
        | DocEdit::DeleteEquation { .. }
        | DocEdit::DeleteImage { .. }
        | DocEdit::TableMergeCells { .. }
        | DocEdit::TableSplitCell { .. }
        | DocEdit::AcceptRevision { .. }
        | DocEdit::RejectRevision { .. }
        | DocEdit::AcceptAllRevisions
        | DocEdit::RejectAllRevisions => (Other, false),
        DocEdit::AddComment { .. }
        | DocEdit::ReplyComment { .. }
        | DocEdit::ResolveComment { .. }
        | DocEdit::DeleteComment { .. }
        | DocEdit::EditComment { .. } => (Comment, false),
        DocEdit::SetCoreProperties(..)
        | DocEdit::SetTrackRevisions { .. }
        | DocEdit::SetDocumentProtection { .. }
        | DocEdit::ResizeImage { .. }
        | DocEdit::SetHeaderFooter { .. }
        | DocEdit::AddNote { .. }
        | DocEdit::EditNote { .. }
        | DocEdit::DeleteNote { .. }
        | DocEdit::SetSdtValue { .. }
        | DocEdit::DeleteSdt { .. }
        | DocEdit::SetWatermark { .. }
        | DocEdit::SetTextboxText { .. }
        | DocEdit::InsertChart { .. }
        | DocEdit::UpdateChart { .. }
        | DocEdit::DeleteChart { .. }
        | DocEdit::InsertEquation { .. }
        | DocEdit::SetEquation { .. }
        | DocEdit::InsertToc { .. }
        | DocEdit::InsertSdt { .. } => (Other, false),
    }
}

/// Decides, before anything is changed, whether the whole `edits` batch may run on a document
/// with `protection`. Returns whether paragraph edits must be recorded as tracked changes:
/// `opts.track_all_changes`, or `true` under enforced `trackedChanges` protection.
///
/// One disallowed edit refuses the whole batch with [`DocxError::ProtectedDocument`].
/// `opts.force_unprotect` and unenforced protection allow everything. Enforced protection of any
/// kind refuses the edits that would lift it: `SetDocumentProtection` and `SetTrackRevisions`.
pub fn check_edits_allowed(
    protection: Option<&DocumentProtection>,
    edits: &[DocEdit],
    opts: &EditOptions,
) -> Result<bool, DocxError> {
    let Some(p) = active(protection, opts) else {
        return Ok(opts.track_all_changes);
    };
    let lifts = |e: &&DocEdit| {
        matches!(
            e,
            DocEdit::SetDocumentProtection { .. } | DocEdit::SetTrackRevisions { .. }
        )
    };
    if let Some(edit) = edits.iter().find(lifts) {
        let why = "changing protection or change tracking needs force_unprotect";
        return Err(blocked(p.kind, format!("{}: {why}", op_name(edit))));
    }
    let (offender, why) = match p.kind {
        ProtectionKind::ReadOnly => (edits.first(), "the document is read-only"),
        // Filling in a content control is what this restriction is for, in a section that
        // `<w:formProt>` protects and in one it leaves open alike.
        ProtectionKind::Forms => (
            edits
                .iter()
                .find(|e| !matches!(e, DocEdit::SetSdtValue { .. })),
            "only form fields may be filled in, which this edit does not do",
        ),
        ProtectionKind::Comments => (
            edits.iter().find(|e| classify(e).0 != Access::Comment),
            "only comment edits are allowed",
        ),
        ProtectionKind::TrackedChanges => {
            match edits.iter().find(|e| classify(e).0 == Access::Other) {
                Some(edit) => (Some(edit), "it cannot be recorded as a tracked change"),
                None => (
                    edits.iter().find(|e| p.formatting && classify(e).1),
                    "formatting changes are restricted",
                ),
            }
        }
        ProtectionKind::None if p.formatting => (
            edits.iter().find(|e| classify(e).1),
            "formatting changes are restricted",
        ),
        ProtectionKind::None => (None, ""),
    };
    match offender {
        Some(edit) => Err(blocked(p.kind, format!("{}: {why}", op_name(edit)))),
        None => Ok(opts.track_all_changes || p.kind == ProtectionKind::TrackedChanges),
    }
}

/// Refuses `action` (`fill`, `compare`) on a document under any enforced editing restriction:
/// both rewrite document text without recording it as tracked changes.
pub(crate) fn check_rewrite_allowed(
    protection: Option<&DocumentProtection>,
    opts: &EditOptions,
    action: &str,
) -> Result<(), DocxError> {
    match active(protection, opts) {
        Some(p) if p.kind != ProtectionKind::None => Err(blocked(
            p.kind,
            format!("{action} rewrites document text outside this restriction"),
        )),
        _ => Ok(()),
    }
}

/// With `opts.force_unprotect` on a protected `doc`, cuts `<w:documentProtection>` out of the
/// settings part as `patch` would write it; every other byte of the part stays as it is.
pub(crate) fn strip_if_forced(
    doc: &DocxDocument,
    opts: &EditOptions,
    patch: &mut PackagePatch,
) -> Result<(), DocxError> {
    if !opts.force_unprotect || doc.protection().is_none() {
        return Ok(());
    }
    let Some(part) = settings_part(&doc.package, &doc.main_part)? else {
        return Ok(());
    };
    let bytes = match patch.modified.get(&part) {
        Some(staged) => staged.clone(),
        None => doc.package.read_part(&part)?,
    };
    let (body, bom) = strip_utf8_bom(&bytes);
    let xml = std::str::from_utf8(body).map_err(|e| xml_err(&part, e))?;
    let kids = children(xml, &part)?;
    let cuts = kids.into_iter().filter(|k| k.name == ELEMENT);
    let xml = crate::edit::splice(xml, cuts.map(|k| (k.range, String::new())).collect());
    patch.replace(part, [&bytes[..bom], xml.as_bytes()].concat());
    Ok(())
}
