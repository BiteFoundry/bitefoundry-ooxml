//! Surgical paragraph edits on the main part and individual stories. Each edit re-scans the part as the previous edit
//! left it, so paths always mean "the document right before this edit". A paragraph is rebuilt
//! from its units in place: anchors, deletions, fields and other containers are copied raw where
//! they stand, and only the text runs the edit touches are rewritten. A paragraph that already
//! holds tracked changes gets its edit recorded as `<w:ins>` / `<w:del>`.
//!
//! Table edits work on the direct rows and cells of the addressed table only. Images go in as
//! inline pictures: the media part, its relationship and its content type join the same patch.

use crate::comments::name_end;
use crate::fill::{illegal_xml_char, track_fld};
use crate::notes::Decls;
use crate::reader::{
    attr, decode_ref, hex_color, is_opaque, next, wml_id, xml_err, xml_reader, Mark, Ns, RunProps,
    Styles, Tracker, HIGHLIGHTS, MC_NS,
};
use crate::types::{
    DocEdit, DocTarget, DocxError, EditOptions, EditOutcome, HeaderFooterAction, ListSpec,
    ParagraphAlign, ParagraphIndent, ParagraphSpacing, PropChange, SdtInsertKind, SdtLock,
    StyleRunPatch, StyledRunInput, VertAlign,
};
use crate::DocxDocument;
use bitefoundry_opc::{
    add_external_relationship, add_relationship, ensure_content_type_default,
    ensure_content_type_override, parse_relationships, rels_path_for, resolve_rel_target,
    strip_utf8_bom, xml_escape_text, ContentTypeUpdate, OpcPackage, PackagePatch, Relationship,
};
use quick_xml::escape::escape;
use quick_xml::events::attributes::Attribute;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver, QName, ResolveResult};
use quick_xml::XmlVersion;
use std::collections::{BTreeSet, HashMap, HashSet};
use std::ops::Range;
use std::path::Path;
use std::sync::Arc;
use std::time::{SystemTime, UNIX_EPOCH};

mod spans;

pub(crate) fn apply_edits_bytes(
    doc: &DocxDocument,
    edits: &[DocEdit],
    opts: &EditOptions,
) -> Result<(Vec<u8>, EditOutcome), DocxError> {
    let (patch, outcome) = build_patch(doc, edits, opts, true)?;
    Ok((doc.package.save_patched_to_bytes(&patch)?, outcome))
}

/// `apply_edits_bytes` without the document protection policy, for in-memory views of a document
/// (the accepted state `compare` and `diff` read) that are never the caller's output as such.
pub(crate) fn apply_edits_unprotected(
    doc: &DocxDocument,
    edits: &[DocEdit],
    opts: &EditOptions,
) -> Result<Vec<u8>, DocxError> {
    let (patch, _) = build_patch(doc, edits, opts, false)?;
    Ok(doc.package.save_patched_to_bytes(&patch)?)
}

/// `save_patched` builds the whole package in memory before it creates anything next to `dst`.
pub(crate) fn apply_edits_save(
    doc: &DocxDocument,
    dst: &Path,
    edits: &[DocEdit],
    opts: &EditOptions,
) -> Result<EditOutcome, DocxError> {
    let (patch, outcome) = build_patch(doc, edits, opts, true)?;
    doc.package.save_patched(dst, &patch)?;
    Ok(outcome)
}

pub(super) fn build_patch(
    doc: &DocxDocument,
    edits: &[DocEdit],
    opts: &EditOptions,
    protected: bool,
) -> Result<(PackagePatch, EditOutcome), DocxError> {
    let track_all = match protected {
        true => crate::protection::check_edits_allowed(doc.protection(), edits, opts)?,
        false => opts.track_all_changes,
    };
    edits.iter().try_for_each(validate)?;
    check_chars(&opts.author)?;
    let part = doc.main_part.as_str();
    let source = doc.package.read_part_xml_utf8(part)?;
    // quick-xml drops a leading BOM silently: edit the text after it and put it back at the end.
    let (_, bom) = strip_utf8_bom(source.as_bytes());
    let has_bom = bom > 0;
    let mut xml = if has_bom {
        source[bom..].to_string()
    } else {
        source
    };
    let ids = match doc.base_max_ids.get() {
        Some(ids) => *ids,
        None => max_ids(&xml, part)?,
    };
    let (last_id, max_docpr) = *doc.base_max_ids.get_or_init(|| ids);
    let mut batch = Batch {
        main: part,
        part: part.to_owned(),
        root: EditRoot::Body,
        base_offset: 0,
        protection: crate::protection::active(doc.protection(), opts)
            .filter(|_| protected)
            .map(|p| p.kind),
        bom,
        styles: Arc::clone(&doc.parsed_styles),
        author: opts.author.clone(),
        date: opts.timestamp_utc.clone().unwrap_or_else(now_utc),
        stamped: opts.timestamp_utc.is_some(),
        track_all,
        last_id,
        synced: HashSet::new(),
        outcome: EditOutcome::default(),
        package: &doc.package,
        patch: PackagePatch::default(),
        main_dirty: false,
        next_docpr: max_docpr.saturating_add(1),
        list_groups: HashMap::new(),
        detached: Vec::new(),
        added_parts: Default::default(),
        para_ids: HashMap::new(),
        gave_para_id: None,
    };
    for edit in edits {
        let next_xml = batch.apply(&xml, edit)?;
        if next_xml != xml {
            xml = next_xml;
            batch.main_dirty = true;
        }
        batch.outcome.applied += 1;
    }
    crate::orphan_gc::reclaim_detached(&mut batch, &xml)?;
    batch.outcome.added_parts = crate::raw::added_parts(&batch, &xml)?;
    let (mut patch, mut outcome) = (batch.patch, batch.outcome);
    if batch.main_dirty {
        let xml = if has_bom {
            format!("\u{feff}{xml}")
        } else {
            xml
        };
        patch.replace(part, xml);
    }
    if opts.strip_signatures && doc.outline.digitally_signed {
        patch.strip_signatures();
        outcome.signature_stripped = true;
    }
    // a protection this batch wrote is the output's: stripping would take it out again
    let sets_protection = |e: &DocEdit| matches!(e, DocEdit::SetDocumentProtection { .. });
    if protected && !edits.iter().any(sets_protection) {
        crate::protection::strip_if_forced(doc, opts, &mut patch)?;
    }
    Ok((patch, outcome))
}

pub(crate) fn invalid<T>(message: String) -> Result<T, DocxError> {
    Err(DocxError::InvalidEdit(message))
}

pub(crate) fn check_chars(text: &str) -> Result<(), DocxError> {
    match text.chars().find(illegal_xml_char) {
        Some(c) => invalid(format!(
            "character U+{:04X} is not allowed in XML 1.0",
            c as u32
        )),
        None => Ok(()),
    }
}

fn is_story_edit_allowed(edit: &DocEdit) -> bool {
    match edit {
        DocEdit::SetParagraph { .. }
        | DocEdit::SetParagraphProps { .. }
        | DocEdit::SetParagraphStyle { .. }
        | DocEdit::SetParagraphList { .. }
        | DocEdit::InsertParagraphAfter { .. }
        | DocEdit::DeleteParagraph { .. }
        | DocEdit::ReplaceText { .. }
        | DocEdit::FormatSpan { .. }
        | DocEdit::InsertTable { .. }
        | DocEdit::DeleteTable { .. }
        | DocEdit::TableAddRow { .. }
        | DocEdit::TableDeleteRow { .. }
        | DocEdit::TableAddCol { .. }
        | DocEdit::TableDeleteCol { .. }
        | DocEdit::TableStyleCell { .. }
        | DocEdit::TableMergeCells { .. }
        | DocEdit::TableSplitCell { .. }
        | DocEdit::SetTableLayout { .. }
        | DocEdit::SetTableRowProps { .. }
        | DocEdit::SetTableProps { .. }
        | DocEdit::InsertImage { .. }
        | DocEdit::InsertInlineImage { .. }
        | DocEdit::ReplaceImage { .. }
        | DocEdit::DeleteImage { .. }
        | DocEdit::ResizeImage { .. }
        | DocEdit::AddBookmark { .. }
        | DocEdit::DeleteBookmark { .. }
        | DocEdit::InsertField { .. } => true,
        DocEdit::EditHeaderFooter { .. }
        | DocEdit::EditNoteStory { .. }
        | DocEdit::AcceptRevision { .. }
        | DocEdit::RejectRevision { .. }
        | DocEdit::AcceptAllRevisions
        | DocEdit::RejectAllRevisions
        | DocEdit::AddComment { .. }
        | DocEdit::ReplyComment { .. }
        | DocEdit::ResolveComment { .. }
        | DocEdit::DeleteComment { .. }
        | DocEdit::EditComment { .. }
        | DocEdit::SetCoreProperties(..)
        | DocEdit::SetTrackRevisions { .. }
        | DocEdit::SetDocumentProtection { .. }
        | DocEdit::InsertSectionBreak { .. }
        | DocEdit::DeleteSectionBreak { .. }
        | DocEdit::SetPageDecorations { .. }
        | DocEdit::SetPageSetup { .. }
        | DocEdit::SetHeaderFooter { .. }
        | DocEdit::AddNote { .. }
        | DocEdit::EditNote { .. }
        | DocEdit::DeleteNote { .. }
        | DocEdit::SetSdtValue { .. }
        | DocEdit::DeleteSdt { .. }
        | DocEdit::SetWatermark { .. }
        | DocEdit::SetSectionColumns { .. }
        | DocEdit::SetTextboxText { .. }
        | DocEdit::InsertTextbox { .. }
        | DocEdit::DeleteTextbox { .. }
        | DocEdit::InsertChart { .. }
        | DocEdit::UpdateChart { .. }
        | DocEdit::DeleteChart { .. }
        | DocEdit::InsertEquation { .. }
        | DocEdit::SetEquation { .. }
        | DocEdit::DeleteEquation { .. }
        | DocEdit::InsertToc { .. }
        | DocEdit::InsertSdt { .. }
        | DocEdit::UpsertStyle { .. }
        | DocEdit::PatchStyleRun { .. }
        | DocEdit::SetDocDefaults { .. }
        | DocEdit::RawSet(..)
        | DocEdit::AddPart(..) => false,
    }
}

fn validate(edit: &DocEdit) -> Result<(), DocxError> {
    let (runs, level) = match edit {
        DocEdit::EditHeaderFooter { edits, .. } | DocEdit::EditNoteStory { edits, .. } => {
            return edits.iter().try_for_each(|nested| {
                if !is_story_edit_allowed(nested) {
                    return invalid("this edit is not supported inside a story".into());
                }
                validate(nested)
            });
        }
        DocEdit::SetParagraph { runs, spacing, .. } => {
            check_line_rule(spacing.as_ref())?;
            (runs, None)
        }
        DocEdit::SetParagraphProps {
            spacing,
            tabs,
            borders,
            shading,
            ..
        } => {
            check_line_rule(spacing.as_ref())?;
            return crate::para_box::ppr_sets(None, tabs, borders, shading).map(|_| ());
        }
        DocEdit::SetParagraphStyle { style_id, .. } => {
            if style_id.trim().is_empty() {
                return invalid("paragraph style id is empty".into());
            }
            return check_chars(style_id);
        }
        DocEdit::SetParagraphList { list, .. } => {
            return list.as_ref().map_or(Ok(()), check_list);
        }
        DocEdit::InsertParagraphAfter {
            runs,
            heading_level,
            style_id,
            list,
            ..
        } => {
            if let Some(id) = style_id {
                if id.trim().is_empty() {
                    return invalid("paragraph style id is empty".into());
                }
                check_chars(id)?;
            }
            list.as_ref().map_or(Ok(()), check_list)?;
            (runs, *heading_level)
        }
        DocEdit::DeleteTable { path } => {
            return crate::table_ops::table_target(path).map(|_| ());
        }
        DocEdit::InsertToc {
            min_level,
            max_level,
            ..
        } => {
            if *min_level < 1 || min_level > max_level || *max_level > 9 {
                return invalid(format!(
                    "TOC levels {min_level}-{max_level} are not within 1..=9"
                ));
            }
            return Ok(());
        }
        DocEdit::InsertSdt {
            after_path,
            in_paragraph,
            at_char,
            kind,
            alias,
            tag,
            placeholder,
            ..
        } => {
            if after_path.is_some() && in_paragraph.is_some() {
                return invalid("pass after_path or in_paragraph, not both".into());
            }
            if at_char.is_some() && in_paragraph.is_none() {
                return invalid("at_char needs in_paragraph".into());
            }
            let mut texts: Vec<&String> = [alias, tag, placeholder].into_iter().flatten().collect();
            match kind {
                SdtInsertKind::Dropdown { options, .. } => {
                    texts.extend(options.iter().flat_map(|o| [&o.display_text, &o.value]));
                }
                SdtInsertKind::Date { format } => texts.extend(format),
                _ => {}
            }
            return texts.into_iter().try_for_each(|t| check_chars(t));
        }
        DocEdit::InsertTable { rows, cols, .. } if *rows == 0 || *cols == 0 => {
            return invalid(format!(
                "a table needs rows and columns, not {rows} x {cols}"
            ));
        }
        DocEdit::TableAddRow { cells, .. } => return cells.iter().try_for_each(|c| check_chars(c)),
        DocEdit::SetTableProps {
            tbl_style,
            shading,
            align,
            ..
        } => {
            if let Some(PropChange::Set(id)) = tbl_style {
                if id.trim().is_empty() {
                    return invalid("table style id is empty".into());
                }
                check_chars(id)?;
            }
            if let Some(PropChange::Set(c)) = shading {
                if hex_color(c).is_none() {
                    return invalid(format!("shading {c:?} is not 6 hex digits"));
                }
            }
            if matches!(align, Some(PropChange::Set(ParagraphAlign::Justify))) {
                return invalid("a table aligns left, center or right; it is not justified".into());
            }
            return Ok(());
        }
        DocEdit::InsertImage { alt_name, .. }
        | DocEdit::InsertInlineImage { alt_name, .. }
        | DocEdit::ReplaceImage { alt_name, .. } => {
            return check_chars(alt_name.as_deref().unwrap_or(""));
        }
        DocEdit::AddBookmark { name, .. } => {
            check_chars(name)?;
            if name.is_empty()
                || name.chars().count() > 40
                || name.contains(char::is_whitespace)
                || name.as_bytes()[0].is_ascii_digit()
            {
                return invalid(
                    "a bookmark name needs 1 to 40 characters, no whitespace and no leading ASCII digit".into(),
                );
            }
            return Ok(());
        }
        DocEdit::DeleteBookmark { .. } => return Ok(()),
        DocEdit::InsertField {
            instruction,
            cached_result,
            ..
        } => {
            if instruction.trim().is_empty() {
                return invalid("a field needs a non-empty instruction".into());
            }
            check_chars(instruction)?;
            return cached_result.iter().try_for_each(|s| check_chars(s));
        }
        DocEdit::AddComment { text, .. }
        | DocEdit::ReplyComment { text, .. }
        | DocEdit::AddNote { text, .. }
        | DocEdit::EditNote { text, .. } => {
            return check_chars(text);
        }
        DocEdit::EditComment { id, text } => {
            if id.trim().is_empty() {
                return invalid("comment id is empty".into());
            }
            return check_chars(text);
        }
        DocEdit::SetCoreProperties(props) => return crate::core_props::validate(props),
        DocEdit::ResizeImage {
            width_emu,
            height_emu,
            ..
        } => {
            if *width_emu == 0
                || *height_emu == 0
                || *width_emu > i64::MAX as u64
                || *height_emu > i64::MAX as u64
            {
                return invalid(format!(
                    "image dimensions ({width_emu} x {height_emu} EMU) must be positive and representable"
                ));
            }
            return Ok(());
        }
        // where a `p[@paraId=...]` is shows when the edit runs
        DocEdit::InsertSectionBreak { after_path, .. } if after_path.contains("/p[@") => {
            return Ok(());
        }
        DocEdit::InsertSectionBreak { after_path, .. } => {
            return crate::page_setup::check_break_target(after_path);
        }
        DocEdit::DeleteSectionBreak { .. } => return Ok(()),
        DocEdit::SetPageDecorations {
            page_borders,
            page_background,
            line_numbering,
            ..
        } => {
            return crate::page_setup::validate_decorations(
                page_borders,
                page_background,
                line_numbering,
            );
        }
        DocEdit::SetPageSetup {
            width_twips,
            height_twips,
            page_num_fmt,
            ..
        } => {
            if *width_twips == Some(0) || *height_twips == Some(0) {
                return invalid("page width and height must be > 0 twips".into());
            }
            if let PropChange::Set(fmt) = page_num_fmt {
                check_chars(fmt)?;
            }
            return Ok(());
        }
        DocEdit::SetSectionColumns { columns, .. } => {
            if !(1..=12).contains(&columns.num) {
                return invalid(format!("{} columns is not 1..=12", columns.num));
            }
            let listed = columns.cols.len() == usize::from(columns.num);
            if !columns.equal_width && !(listed && columns.cols.iter().all(|c| c.width_twips > 0)) {
                return invalid(format!(
                    "columns of unequal width need {} cols, each wider than 0 twips",
                    columns.num
                ));
            }
            return Ok(());
        }
        DocEdit::InsertTextbox {
            width_emu,
            height_emu,
            x_emu,
            y_emu,
            paragraphs,
            wrap,
            fill_color,
            border_color,
            ..
        } => {
            if ![width_emu, height_emu]
                .into_iter()
                .all(|n| (1..=27_273_042_316_900).contains(n))
            {
                return invalid("text box dimensions must be 1..=27273042316900 EMU".into());
            }
            if i32::try_from(*x_emu).is_err() || i32::try_from(*y_emu).is_err() {
                return invalid("text box offsets must fit a signed 32-bit EMU value".into());
            }
            if let crate::FloatingWrap::Other(name) = wrap {
                return invalid(format!("unsupported text box wrap {name:?}"));
            }
            for color in [fill_color, border_color].into_iter().flatten() {
                if hex_color(color).is_none() {
                    return invalid(format!("text box color {color:?} is not 6 hex digits"));
                }
            }
            return paragraphs.iter().try_for_each(|p| check_chars(p));
        }
        DocEdit::SetTextboxText { paragraphs, .. } => {
            return paragraphs.iter().try_for_each(|p| check_chars(p));
        }
        DocEdit::UpdateChart {
            title,
            categories,
            series,
            ..
        } => {
            let data = series
                .iter()
                .flatten()
                .flat_map(|s| s.name.iter().chain(&s.values));
            return title
                .iter()
                .chain(categories.iter().flatten())
                .chain(data)
                .try_for_each(|v| check_chars(v));
        }
        DocEdit::InsertChart { spec, .. } => return crate::chart_insert::validate(spec),
        DocEdit::DeleteChart { .. } => return Ok(()),
        DocEdit::InsertEquation { latex, .. } | DocEdit::SetEquation { latex, .. } => {
            check_chars(latex)?;
            return crate::math::parse_latex(latex).map(|_| ());
        }
        DocEdit::SetHeaderFooter { action, .. } => match action {
            HeaderFooterAction::Set { text_runs, .. } => (text_runs, None),
            HeaderFooterAction::Clear | HeaderFooterAction::Inherit => return Ok(()),
        },
        DocEdit::UpsertStyle {
            style_id,
            name,
            is_character,
            based_on,
            next,
            para_props,
            run_props,
            ..
        } => {
            if style_id.trim().is_empty() {
                return invalid("style id is empty".into());
            }
            let texts = [
                Some(style_id),
                name.as_ref(),
                based_on.as_ref(),
                next.as_ref(),
            ];
            texts
                .into_iter()
                .flatten()
                .try_for_each(|t| check_chars(t))?;
            if *is_character && (para_props.is_some() || next.is_some()) {
                return invalid(
                    "a character style has no paragraph properties or next style".into(),
                );
            }
            if let Some(p) = para_props {
                check_line_rule(p.spacing.as_ref())?;
                if let Some(n) = p.heading_level.filter(|n| !(1..=9).contains(n)) {
                    return invalid(format!("heading level {n} is not 1..=9"));
                }
            }
            if run_props.as_ref().is_some_and(|r| r.char_style.is_some()) {
                return invalid("the run properties of a style name no character style".into());
            }
            return run_props.as_ref().map_or(Ok(()), |r| check_run(r));
        }
        DocEdit::ReplaceText {
            find,
            replace,
            regex,
            case_sensitive,
            match_index,
            ..
        } => {
            spans::Find {
                text: find,
                regex: *regex,
                case_sensitive: *case_sensitive,
                match_index: *match_index,
            }
            .compile()?;
            return check_chars(replace);
        }
        DocEdit::FormatSpan { style, .. } if *style == Default::default() => {
            return invalid("format_span has no style to set".into());
        }
        DocEdit::FormatSpan { style, .. } => {
            if let Some(spans::Span::Found(find)) = format_target(edit)? {
                find.compile()?;
            }
            return check_patch(style);
        }
        DocEdit::PatchStyleRun { props, .. } => return check_patch(props),
        DocEdit::SetDocDefaults {
            font,
            east_asia_font,
            font_size_half_pt,
            color,
            spacing,
            ..
        } => {
            check_line_rule(spacing.as_ref())?;
            return check_run(&StyledRunInput {
                font: font.clone(),
                east_asia_font: east_asia_font.clone(),
                font_size_half_pt: *font_size_half_pt,
                color: color.clone(),
                ..StyledRunInput::default()
            });
        }
        // nothing to check before the edit runs; a new variant has to be placed here or above
        DocEdit::DeleteParagraph { .. }
        | DocEdit::InsertTable { .. }
        | DocEdit::TableDeleteRow { .. }
        | DocEdit::TableAddCol { .. }
        | DocEdit::TableDeleteCol { .. }
        | DocEdit::DeleteImage { .. }
        | DocEdit::DeleteTextbox { .. }
        | DocEdit::DeleteEquation { .. }
        | DocEdit::TableStyleCell { .. }
        | DocEdit::TableMergeCells { .. }
        | DocEdit::TableSplitCell { .. }
        | DocEdit::SetTableLayout { .. }
        | DocEdit::SetTableRowProps { .. }
        | DocEdit::AcceptRevision { .. }
        | DocEdit::RejectRevision { .. }
        | DocEdit::AcceptAllRevisions
        | DocEdit::RejectAllRevisions
        | DocEdit::ResolveComment { .. }
        | DocEdit::DeleteComment { .. }
        | DocEdit::DeleteNote { .. }
        | DocEdit::SetSdtValue { .. }
        | DocEdit::DeleteSdt { .. }
        | DocEdit::SetWatermark { .. }
        | DocEdit::SetTrackRevisions { .. }
        | DocEdit::SetDocumentProtection { .. }
        | DocEdit::RawSet(..)
        | DocEdit::AddPart(..) => return Ok(()),
    };
    if let Some(n) = level.filter(|n| !(1..=9).contains(n)) {
        return invalid(format!("heading level {n} is not 1..=9"));
    }
    runs.iter().try_for_each(check_run)
}

/// What a [`DocEdit::FormatSpan`] formats; `None` for any other edit.
fn format_target(edit: &DocEdit) -> Result<Option<spans::Span<'_>>, DocxError> {
    let DocEdit::FormatSpan {
        find,
        regex,
        case_sensitive,
        match_index,
        start_char,
        end_char,
        ..
    } = edit
    else {
        return Ok(None);
    };
    if find.is_none() && (*regex || !*case_sensitive || match_index.is_some()) {
        return invalid("regex, case_sensitive and match_index need find".into());
    }
    let find = find.as_deref().map(|text| spans::Find {
        text,
        regex: *regex,
        case_sensitive: *case_sensitive,
        match_index: *match_index,
    });
    spans::Span::new(find, *start_char, *end_char).map(Some)
}

/// The `ST_Underline` values.
const UNDERLINES: [&str; 18] = [
    "single",
    "words",
    "double",
    "thick",
    "dotted",
    "dottedHeavy",
    "dash",
    "dashedHeavy",
    "dashLong",
    "dashLongHeavy",
    "dotDash",
    "dashDotHeavy",
    "dotDotDash",
    "dashDotDotHeavy",
    "wave",
    "wavyHeavy",
    "wavyDouble",
    "none",
];

fn check_run(run: &StyledRunInput) -> Result<(), DocxError> {
    let texts = [
        Some(&run.text),
        run.font.as_ref(),
        run.hyperlink.as_ref(),
        run.char_style.as_ref(),
        run.east_asia_font.as_ref(),
    ];
    texts
        .into_iter()
        .flatten()
        .try_for_each(|t| check_chars(t))?;
    if let Some(c) = run.color.as_deref().filter(|c| hex_color(c).is_none()) {
        return invalid(format!("color {c:?} is not 6 hex digits"));
    }
    if let Some(c) = run.shading.as_deref().filter(|c| hex_color(c).is_none()) {
        return invalid(format!("shading {c:?} is not 6 hex digits"));
    }
    let known = |h: &&str| *h == "none" || HIGHLIGHTS.contains(h);
    if let Some(h) = run.highlight.as_deref().filter(|h| !known(h)) {
        return invalid(format!("highlight {h:?} is not an OOXML highlight color"));
    }
    if let Some(s) = run.font_size_half_pt.filter(|s| !(2..=3200).contains(s)) {
        return invalid(format!("font size {s} half-points is not 2..=3200"));
    }
    let underline = run.underline_style.as_deref();
    if let Some(u) = underline.filter(|u| !UNDERLINES.contains(u)) {
        return invalid(format!("underline style {u:?} is not an OOXML underline"));
    }
    Ok(())
}

fn check_patch(props: &StyleRunPatch) -> Result<(), DocxError> {
    check_run(&StyledRunInput {
        font: props.font.clone(),
        east_asia_font: props.east_asia_font.clone(),
        font_size_half_pt: props.font_size_half_pt,
        color: props.color.clone(),
        highlight: props.highlight.clone(),
        ..StyledRunInput::default()
    })
}

fn check_line_rule(spacing: Option<&ParagraphSpacing>) -> Result<(), DocxError> {
    let rule = spacing.and_then(|s| s.line_rule.as_deref());
    match rule.filter(|r| !matches!(*r, "auto" | "exact" | "atLeast")) {
        Some(r) => invalid(format!("line rule {r:?} is not auto, exact or atLeast")),
        None => Ok(()),
    }
}

fn check_list(spec: &ListSpec) -> Result<(), DocxError> {
    if spec.level > 8 {
        return invalid(format!("list level {} is not 0..=8", spec.level));
    }
    match spec.start_override.filter(|n| *n < 0) {
        Some(n) => invalid(format!("list start {n} is below 0")),
        None => Ok(()),
    }
}

/// Whether `run` is to be underlined, and the `<w:u>` value it names for that.
fn underline_of(run: &StyledRunInput) -> (bool, Option<&str>) {
    let style = run.underline_style.as_deref();
    let on = run.underline && style != Some("none");
    (on, style.filter(|_| on))
}

fn val_xml(name: &str, val: &str) -> String {
    format!(r#"<w:{name} w:val="{}"/>"#, escape(val))
}

/// `YYYY-MM-DDTHH:MM:SSZ` for the current time.
pub(crate) fn now_utc() -> String {
    let now = SystemTime::now().duration_since(UNIX_EPOCH);
    let secs = now.map_or(0, |d| d.as_secs());
    // days since 1970-01-01 to a civil date (Howard Hinnant's `civil_from_days`)
    let (z, rem) = (secs / 86_400 + 719_468, secs % 86_400);
    let (era, doe) = (z / 146_097, z % 146_097);
    let yoe = (doe - doe / 1_460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let (day, month) = (doy - (153 * mp + 2) / 5 + 1, (mp + 2) % 12 + 1);
    let year = yoe + era * 400 + u64::from(month <= 2);
    let (h, m, s) = (rem / 3_600, rem % 3_600 / 60, rem % 60);
    format!("{year:04}-{month:02}-{day:02}T{h:02}:{m:02}:{s:02}Z")
}

/// Largest numeric `w:id` on revision and bookmark elements (they share one id space in Word),
/// and largest `id` of any `<wp:docPr>` in the part, in or outside the body.
pub(crate) fn max_ids(xml: &str, part: &str) -> Result<(u64, u64), DocxError> {
    const OWNERS: [&str; 21] = [
        "ins",
        "del",
        "moveFrom",
        "moveTo",
        "rPrChange",
        "pPrChange",
        "tblPrChange",
        "trPrChange",
        "tcPrChange",
        "sectPrChange",
        "tblGridChange",
        "tblPrExChange",
        "cellIns",
        "cellDel",
        "cellMerge",
        "moveFromRangeStart",
        "moveFromRangeEnd",
        "moveToRangeStart",
        "moveToRangeEnd",
        "bookmarkStart",
        "bookmarkEnd",
    ];
    let value = |a: Attribute| {
        a.normalized_value(XmlVersion::Implicit1_0)
            .ok()?
            .parse()
            .ok()
    };
    let id = |a: Option<Attribute>| a.and_then(value).unwrap_or(0);
    let (mut reader, mut max) = (xml_reader(xml), (0, 0));
    loop {
        match next(&mut reader, part)? {
            (Ns::W, Event::Start(e) | Event::Empty(e))
                if OWNERS.contains(&e.local_name().as_ref()) =>
            {
                max.0 = max.0.max(id(wml_id(reader.resolver(), &e)));
            }
            (_, Event::Start(e) | Event::Empty(e)) if e.local_name().as_ref() == "docPr" => {
                max.1 = max.1.max(id(e.try_get_attribute("id").ok().flatten()));
            }
            (_, Event::Eof) => return Ok(max),
            _ => {}
        }
    }
}

// ---- scanning ----

#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub(crate) enum EditRoot {
    #[default]
    Body,
    Header,
    Footer,
    Footnote,
    Endnote,
}

impl EditRoot {
    fn names(self) -> (&'static str, &'static str, &'static str) {
        match self {
            Self::Body => ("body", "/body", "document"),
            Self::Header => ("hdr", "/hdr", "hdr"),
            Self::Footer => ("ftr", "/ftr", "ftr"),
            Self::Footnote => ("footnote", "/footnote", "footnotes"),
            Self::Endnote => ("endnote", "/endnote", "endnotes"),
        }
    }
    pub(crate) fn container(self) -> &'static str {
        self.names().0
    }
    pub(crate) fn prefix(self) -> &'static str {
        self.names().1
    }
    pub(crate) fn tracker(self) -> Tracker {
        Tracker::for_root(self.container(), self.prefix())
    }
    pub(crate) fn validate(self, ns: Ns, e: &BytesStart, part: &str) -> Result<(), DocxError> {
        let expected = self.names().2;
        let bound = e
            .attributes()
            .flatten()
            .any(|a| a.key.as_ref() == "xmlns:w" && a.value.as_ref() == crate::reader::WML_NS);
        if ns != Ns::W || e.local_name().as_ref() != expected || !bound {
            return Err(xml_err(
                part,
                format!(
                    "edits need a <w:{expected}> root element with w bound to WordprocessingML"
                ),
            ));
        }
        Ok(())
    }
}

struct Insertion {
    span: Range<usize>,
    wrap_open: String,
    wrap_close: String,
    created_path: String,
    ends_cell: bool,
}

impl Insertion {
    fn splice(self, xml: &str, block: String) -> String {
        splice(
            xml,
            vec![(self.span, self.wrap_open + &block + &self.wrap_close)],
        )
    }
}

/// A paragraph or table that has a semantic path.
pub(crate) struct Block {
    pub(crate) path: String,
    pub(crate) para: bool,
    pub(crate) span: Range<usize>,
    /// complex-field depth before and after the block
    pub(crate) fld: (usize, usize),
}

impl Block {
    /// Append to a paragraph, expanding an empty tag when needed.
    pub(crate) fn append(&self, xml: &str, content: String) -> (Range<usize>, String) {
        let raw = &xml[self.span.clone()];
        match raw.rfind("</") {
            Some(close) => {
                let at = self.span.start + close;
                (at..at, content)
            }
            // <w:p/>
            None => {
                let open = raw.trim_end_matches("/>").trim_end();
                let name = open[1..].split_whitespace().next().unwrap_or("w:p");
                (self.span.clone(), format!("{open}>{content}</{name}>"))
            }
        }
    }

    pub(crate) fn parent(&self) -> &str {
        self.path.rsplit_once('/').map_or("", |(parent, _)| parent)
    }
}

pub(crate) struct Scan {
    pub(crate) blocks: Vec<Block>,
    /// End of the container start tag, and its qualified name if self-closing.
    container: Option<(usize, Option<String>)>,
    pub(crate) para: Option<Para>,
}

impl Scan {
    pub(crate) fn index(&self, path: &str) -> Result<usize, DocxError> {
        let found = self.blocks.iter().position(|b| b.path == path);
        found.ok_or_else(|| DocxError::TargetNotFound(path.to_string()))
    }

    /// The nearest paragraphs before and after block `i` in the same body or cell.
    pub(crate) fn siblings(&self, i: usize) -> (Option<&Block>, Option<&Block>) {
        let parent = self.blocks[i].parent();
        let sibling = |b: &&Block| b.para && b.parent() == parent;
        (
            self.blocks[..i].iter().rfind(sibling),
            self.blocks[i + 1..].iter().find(sibling),
        )
    }
}

/// One child of a paragraph (or of a `<w:ins>` / `<w:hyperlink>` in it), in document order.
struct Unit {
    raw: Range<usize>,
    /// index into `Para::wraps` when the unit sits in a `<w:ins>`
    ins: Option<usize>,
    /// index into `Para::links` when the unit sits in an editable `<w:hyperlink>`
    link: Option<usize>,
    /// the visible characters (indices into `Para::old`) it holds
    chars: Range<usize>,
    /// a plain text run that may be rewritten; `None` is copied raw and its text is locked
    run: Option<Run>,
    /// the boundary reported when an edit would cut into a locked unit
    why: String,
}

#[derive(Default)]
struct Run {
    /// its start tag
    open: Range<usize>,
    rpr: Range<usize>,
    props: RunProps,
    /// qualified names of the children of its `<w:rPr>` that are of another namespace
    foreign: Vec<String>,
    /// qualified name of the `w:id` of its `<w:rPrChange>`
    id: Option<String>,
    pieces: Vec<Piece>,
}

enum Piece {
    /// visible character `Para::old[k]`; the span is its element when that must be kept as is
    Ch(usize, Range<usize>),
    /// a run child without text (`<w:commentReference>`, `<w:footnoteReference>`, ...)
    Raw(Range<usize>),
}

/// The target paragraph, split into units.
#[derive(Default)]
pub(crate) struct Para {
    pub(crate) depth: usize,
    pub(crate) open: Range<usize>,
    pub(crate) close: Range<usize>,
    pub(crate) empty: bool,
    pub(crate) ppr: Option<Range<usize>>,
    in_ppr: bool,
    note_mark: Option<(String, Range<usize>)>,
    /// direct children of `<w:pPr>`: WML local name and span
    pub(crate) kids: Vec<(String, Range<usize>)>,
    pub(crate) style: Option<String>,
    pub(crate) revised: bool,
    /// `<w:ins>` start tags with author and date
    wraps: Vec<(Range<usize>, Option<String>, Option<String>)>,
    wrap: Option<usize>,
    wrap_depth: Option<usize>,
    /// when `true`, `<w:hyperlink>` is descended into as an editable link wrapper
    edit_hyperlinks: bool,
    /// `rId -> target` map for resolving existing `<w:hyperlink r:id="...">`
    link_rels: HashMap<String, String>,
    /// `<w:hyperlink>` start tags with resolved target URL or `#anchor`
    links: Vec<(Range<usize>, Option<String>)>,
    active_link: Option<usize>,
    link_depth: Option<usize>,
    units: Vec<Unit>,
    /// depth of the open unit, and what its open direct child is (1 `<w:rPr>`, 2 raw piece, 3 the
    /// kept element of a character)
    cur: Option<usize>,
    child: u8,
    pub(crate) old: Vec<char>,
    unit_of: Vec<usize>,
    /// range markers: element name, id, span
    pub(crate) markers: Vec<(String, String, Range<usize>)>,
    names: Vec<String>,
    hidden: Vec<usize>,
    opaque: Option<usize>,
    text: Option<usize>,
    /// open complex fields: the instruction so far, and whether the result of a page field shows
    fields: Vec<(String, bool)>,
    /// depth of the open `<w:instrText>`, and of the open `<w:fldSimple>` page field
    instr: Option<usize>,
    page_field: Option<usize>,
    /// the characters of `old` a page field shows, which the reader's paragraph text leaves out
    page_chars: Vec<usize>,
    /// `<w:drawing>` elements as the reader counts them: not those inside an opaque container
    drawings: Vec<Range<usize>>,
}

/// Full ECMA-376 Transitional `CT_PPr` child order.
pub(crate) const PPR_ORDER: &[&str] = &[
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange",
];

/// Full ECMA-376 Transitional `CT_RPr` (`EG_RPrBase`) child order.
pub(crate) const RPR_ORDER: &[&str] = &[
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath",
    "rPrChange",
];

impl Para {
    fn start(
        &mut self,
        (ns, e, names): (Ns, &BytesStart, &NamespaceResolver),
        empty: bool,
        depth: usize,
        span: Range<usize>,
        fld: usize,
    ) {
        let local = e.local_name();
        let local = if ns == Ns::W { local.as_ref() } else { "" };
        let parent = self.names.last().map_or("", String::as_str).to_string();
        if matches!(local, "pPrChange" | "rPrChange") {
            self.revised = true;
        }
        if matches!(local, "ins" | "del" | "moveFrom" | "moveTo") {
            self.revised = true;
            if matches!(local, "del" | "moveFrom") && !matches!(parent.as_str(), "rPr" | "numPr") {
                self.hidden.push(depth);
            }
        }
        if self.opaque.is_none() && is_opaque(ns, e.local_name().as_ref()) {
            self.opaque = Some(depth);
            if local == "drawing" {
                self.drawings.push(span.clone());
            }
        }
        let marker =
            matches!(local, "bookmarkStart" | "bookmarkEnd") || local.starts_with("commentRange");
        if marker {
            let id = attr(e, "id").unwrap_or_default();
            self.markers.push((local.to_string(), id, span.clone()));
        }
        self.page_field_start(local, e, empty, depth, &parent);
        let rel = depth - self.depth;
        if let (Some(unit_depth), Some(unit)) = (self.cur, self.units.last_mut()) {
            if local == "fldChar" {
                (unit.run, unit.why) = (None, "<w:fldChar>".into());
            }
            let visible = parent == "r" && self.hidden.is_empty() && self.opaque.is_none();
            let page_br = local == "br" && attr(e, "type").as_deref() == Some("page");
            let ch = match local {
                "tab" if visible => Some('\t'),
                "br" if visible && !page_br => Some('\n'),
                "cr" if visible => Some('\n'),
                // the character the reader shows for it; its element is kept as written
                "sym" if visible => {
                    let (font, code) = (attr(e, "font"), attr(e, "char"));
                    let (font, code) = (font.unwrap_or_default(), code.unwrap_or_default());
                    crate::symbols::map_sym(&font, &code)
                }
                _ => None,
            };
            if local == "t" && visible && !empty {
                self.text = Some(depth);
            }
            let keep = ch.is_some() && e.attributes().next().is_some();
            if let Some(run) = unit.run.as_mut() {
                if parent == "r" && matches!(local, "footnoteRef" | "endnoteRef") {
                    self.note_mark = Some((local.into(), run.rpr.clone()));
                }
                match (depth - unit_depth, local) {
                    (1, "rPr") => (run.rpr, self.child) = (span.clone(), 1),
                    (1, "t" | "lastRenderedPageBreak") => self.child = 0,
                    (1, _) if ch.is_none() => {
                        run.pieces.push(Piece::Raw(span.clone()));
                        self.child = 2;
                    }
                    (1, _) => self.child = if keep { 3 } else { 0 },
                    (2, "") if parent == "rPr" => run.foreign.push(e.name().as_ref().to_string()),
                    (2, "rPrChange") if parent == "rPr" => {
                        run.id = wml_id(names, e).map(|a| a.key.as_ref().to_string());
                    }
                    (2, _) if parent == "rPr" => run.props.apply(local, e),
                    _ => {}
                }
            }
            if let Some(c) = ch {
                self.ch(c, if keep { span } else { 0..0 }, depth);
            }
        } else if (rel, local) == (1, "pPr") {
            (self.ppr, self.in_ppr) = (Some(span), true);
        } else if self.edit_hyperlinks && (rel, local, empty) == (1, "hyperlink", false) {
            let target = attr(e, "id")
                .and_then(|id| self.link_rels.get(&id).cloned())
                .or_else(|| attr(e, "anchor").map(|a| format!("#{a}")));
            let idx = self.links.len();
            self.links.push((span, target));
            self.active_link = Some(idx);
            self.link_depth = Some(depth);
        } else if (rel, local, empty) == (1, "ins", false)
            || (rel == 2 && self.active_link.is_some() && local == "ins" && !empty)
        {
            self.wrap = Some(self.wraps.len());
            self.wrap_depth = Some(depth);
            self.wraps.push((span, attr(e, "author"), attr(e, "date")));
        } else if rel == 1
            || (rel == 2 && (self.wrap.is_some() || self.active_link.is_some()))
            || (rel == 3 && self.active_link.is_some() && self.wrap.is_some())
        {
            let run = (local == "r" && fld == 0).then(|| Run {
                open: span.clone(),
                ..Run::default()
            });
            let why = if fld > 0 {
                "<w:fldChar>".to_string()
            } else {
                format!("<{}>", e.name().as_ref())
            };
            let at = self.old.len();
            self.units.push(Unit {
                raw: span,
                ins: self.wrap,
                link: self.active_link,
                chars: at..at,
                run,
                why,
            });
            self.cur = Some(depth);
        } else if rel == 2 && parent == "pPr" {
            if local == "pStyle" {
                self.style = attr(e, "val");
            }
            self.kids.push((local.to_string(), span));
        }
        self.names.push(local.to_string());
    }

    /// Follows the page number fields as the reader does.
    fn page_field_start(
        &mut self,
        local: &str,
        e: &BytesStart,
        empty: bool,
        depth: usize,
        parent: &str,
    ) {
        let page = |instr: &str| crate::headers_footers::parse_page_field_instr(instr).is_some();
        match local {
            "fldSimple" if !empty && attr(e, "instr").is_some_and(|i| page(&i)) => {
                self.page_field = Some(depth);
            }
            "instrText" if !empty => self.instr = Some(depth),
            "fldChar" if parent == "r" => match attr(e, "fldCharType").as_deref() {
                Some("begin") => self.fields.push((String::new(), false)),
                Some("separate") => {
                    if let Some(field) = self.fields.last_mut() {
                        field.1 = page(&field.0);
                    }
                }
                Some("end") => {
                    self.fields.pop();
                }
                _ => {}
            },
            _ => {}
        }
    }

    /// Adds one visible character to the open unit; `at` is the depth of the element it came from.
    fn ch(&mut self, c: char, raw: Range<usize>, at: usize) {
        let (k, direct) = (self.old.len(), self.cur.is_some_and(|d| d + 1 == at));
        let index = self.units.len().wrapping_sub(1);
        let Some(unit) = self.units.last_mut() else {
            return;
        };
        if self.page_field.is_some() || self.fields.iter().any(|f| f.1) {
            self.page_chars.push(k);
        }
        self.old.push(c);
        self.unit_of.push(index);
        unit.chars.end = k + 1;
        match unit.run.as_mut() {
            Some(run) if direct => run.pieces.push(Piece::Ch(k, raw)),
            // text nested deeper in a run (ruby and the like) cannot be rebuilt
            _ => unit.run = None,
        }
    }

    fn chars(&mut self, text: &str) {
        if let (Some(_), Some(field)) = (self.instr, self.fields.last_mut()) {
            field.0.push_str(text);
        }
        if let Some(depth) = self.text {
            text.chars().for_each(|c| self.ch(c, 0..0, depth));
        }
    }

    fn end(&mut self, depth: usize, span: Range<usize>) {
        let name = self.names.pop();
        // a range marker holds no other one, so the last is the one that closes
        if let Some(m) = self
            .markers
            .last_mut()
            .filter(|m| name.as_ref() == Some(&m.0))
        {
            m.2.end = span.end;
        }
        self.hidden.pop_if(|d| *d == depth);
        if self.opaque.take_if(|d| *d == depth).is_some() && name.as_deref() == Some("drawing") {
            if let Some(drawing) = self.drawings.last_mut() {
                drawing.end = span.end;
            }
        }
        self.text.take_if(|d| *d == depth);
        self.instr.take_if(|d| *d == depth);
        self.page_field.take_if(|d| *d == depth);
        if let (Some(unit_depth), Some(unit)) = (self.cur, self.units.last_mut()) {
            if depth == unit_depth {
                (unit.raw.end, self.cur) = (span.end, None);
            } else if let (true, Some(run)) = (depth == unit_depth + 1, unit.run.as_mut()) {
                match (self.child, run.pieces.last_mut()) {
                    (1, _) => run.rpr.end = span.end,
                    (2, Some(Piece::Raw(raw))) | (3, Some(Piece::Ch(_, raw))) => raw.end = span.end,
                    _ => {}
                }
                self.child = 0;
            }
        } else if depth == self.depth {
            self.close = span;
        } else if self.wrap_depth == Some(depth) {
            self.wrap = None;
            self.wrap_depth = None;
        } else if self.link_depth == Some(depth) {
            self.active_link = None;
            self.link_depth = None;
        } else if depth == self.depth + 1 {
            match (self.in_ppr, self.ppr.as_mut()) {
                (true, Some(ppr)) => (ppr.end, self.in_ppr) = (span.end, false),
                _ => {
                    self.wrap = None;
                    self.wrap_depth = None;
                }
            }
        } else if let (true, Some(kid)) =
            (self.in_ppr && depth == self.depth + 2, self.kids.last_mut())
        {
            kid.1.end = span.end;
        }
    }

    /// The `<w:pPr>` with each `(name, xml)` of `sets` placed in schema order (sorted by
    /// [`PPR_ORDER`]), preserving container attributes and all untouched sibling children.
    pub(crate) fn ppr_xml(&self, xml: &str, sets: &[(&str, String)]) -> String {
        let rank = |name: &str| PPR_ORDER.iter().position(|n| *n == name);
        let mut ordered: Vec<(&str, &str)> = sets.iter().map(|(k, v)| (*k, v.as_str())).collect();
        ordered.sort_by_key(|(k, _)| rank(k).unwrap_or(usize::MAX));
        let fresh = |open_attrs: &str| {
            let inner: String = ordered.iter().map(|(_, v)| *v).collect();
            if inner.is_empty() && open_attrs.is_empty() {
                String::new()
            } else {
                format!("<w:pPr{open_attrs}>{inner}</w:pPr>")
            }
        };
        let Some(ppr) = &self.ppr else {
            return fresh("");
        };
        let raw = &xml[ppr.clone()];
        if ordered.is_empty() {
            return raw.to_string();
        }
        if raw.ends_with("/>") {
            let attrs = raw
                .strip_prefix("<w:pPr")
                .and_then(|s| s.strip_suffix("/>"))
                .unwrap_or("");
            return fresh(attrs);
        }
        let close = ppr.start + raw.rfind("</").unwrap_or(raw.len());
        let mut edits: Vec<(Range<usize>, String)> = Vec::new();
        for (name, new) in ordered {
            let cut = match self.kids.iter().find(|k| k.0 == name) {
                Some(old) => old.1.clone(),
                None => {
                    if new.is_empty() {
                        continue;
                    }
                    let later = self.kids.iter().find(|k| {
                        rank(&k.0).unwrap_or(usize::MAX) > rank(name).unwrap_or(usize::MAX)
                    });
                    let at = later.map_or(close, |k| k.1.start);
                    at..at
                }
            };
            let cut = cut.start - ppr.start..cut.end - ppr.start;
            // a new child that lands right before a replaced one joins its splice
            match edits.iter_mut().find(|e| e.0.start == cut.start) {
                Some(e) => {
                    e.0.end = e.0.end.max(cut.end);
                    e.1.push_str(new);
                }
                None => edits.push((cut, new.to_string())),
            }
        }
        splice(raw, edits)
    }

    /// Raw `(end, start)` range markers whose partner is not in this paragraph.
    fn unmatched(&self, xml: &str) -> (String, String) {
        let pick = |start: bool| -> String {
            let lone = |(name, id, _): &&(String, String, Range<usize>)| {
                let family = name.trim_end_matches("Start").trim_end_matches("End");
                let paired = |(other, other_id, _): &(String, String, Range<usize>)| {
                    other != name && other.starts_with(family) && other_id == id
                };
                name.ends_with("Start") == start && !self.markers.iter().any(paired)
            };
            let raw = self.markers.iter().filter(lone);
            raw.map(|m| &xml[m.2.clone()]).collect()
        };
        (pick(false), pick(true))
    }

    /// The start tag, one that is no empty element, and the end tag.
    fn tags(&self, xml: &str) -> (String, String) {
        let open = &xml[self.open.clone()];
        let start = match self.empty {
            true => format!("{}>", open.trim_end_matches("/>")),
            false => open.to_string(),
        };
        (start, close_tag(open))
    }

    /// Where `markers` go to sit at the start (after `<w:pPr>`) or end of this paragraph.
    fn inject(&self, xml: &str, at_start: bool, markers: &str) -> (Range<usize>, String) {
        if self.empty {
            let (open, close) = self.tags(xml);
            return (self.open.clone(), format!("{open}{markers}{close}"));
        }
        let at = match (at_start, &self.ppr) {
            (true, Some(ppr)) => ppr.end,
            (true, None) => self.open.end,
            (false, _) => self.close.start,
        };
        (at..at, markers.to_string())
    }
}

/// Indexes every paragraph and table of `xml`, and splits the paragraph at `target` into units.
pub(crate) fn scan(
    xml: &str,
    part: &str,
    root: EditRoot,
    target: Option<&str>,
) -> Result<Scan, DocxError> {
    scan_with_links(xml, part, root, target, false, HashMap::new())
}

fn scan_with_links(
    xml: &str,
    part: &str,
    root: EditRoot,
    target: Option<&str>,
    edit_hyperlinks: bool,
    link_rels: HashMap<String, String>,
) -> Result<Scan, DocxError> {
    let pick = |path: &str| target == Some(path);
    let (mut found, mut paras) = scan_picked(xml, part, root, edit_hyperlinks, link_rels, pick)?;
    found.para = paras.pop().map(|p| p.1);
    Ok(found)
}

/// [`scan`] that splits every paragraph whose path `pick` takes, each with its block's index.
fn scan_picked(
    xml: &str,
    part: &str,
    root: EditRoot,
    edit_hyperlinks: bool,
    link_rels: HashMap<String, String>,
    pick: impl Fn(&str) -> bool,
) -> Result<(Scan, Vec<(usize, Para)>), DocxError> {
    let mut reader = xml_reader(xml);
    let (mut tracker, mut fld, mut open) = (root.tracker(), 0usize, Vec::new());
    let (mut blocks, mut body, mut para) = (Vec::<Block>::new(), None, None);
    let mut paras = Vec::new();
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let span = start..reader.buffer_position() as usize;
        let closes = match &event {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                let local = e.local_name();
                let local = local.as_ref();
                if tracker.depth == 0 {
                    root.validate(ns, e, part)?;
                }
                track_fld(ns, local, e, &mut fld);
                let mark = tracker.open(ns, local);
                if ns == Ns::W && local == root.container() && body.is_none() {
                    body = Some((span.end, empty.then(|| e.name().as_ref().to_string())));
                }
                let is_para = matches!(mark, Mark::Para(_));
                if let Mark::Para(path) | Mark::Table(path) = mark {
                    if is_para && pick(&path) {
                        para = Some(Para {
                            depth: tracker.depth,
                            open: span.clone(),
                            empty,
                            edit_hyperlinks,
                            link_rels: link_rels.clone(),
                            ..Para::default()
                        });
                    }
                    open.push(blocks.len());
                    blocks.push(Block {
                        path,
                        para: is_para,
                        span: span.clone(),
                        fld: (fld, fld),
                    });
                } else if let Some(p) = para.as_mut() {
                    let tag = (ns, e, reader.resolver());
                    p.start(tag, empty, tracker.depth, span.clone(), fld);
                }
                empty
            }
            Event::End(_) => true,
            Event::Text(t) => {
                if let Some(p) = para.as_mut() {
                    p.chars(&t.xml10_content());
                }
                false
            }
            Event::CData(t) => {
                if let Some(p) = para.as_mut() {
                    p.chars(&t.xml10_content());
                }
                false
            }
            Event::GeneralRef(r) => {
                if let Some(p) = para.as_mut() {
                    p.chars(decode_ref(r, part)?.encode_utf8(&mut [0; 4]));
                }
                false
            }
            Event::Eof => break,
            _ => false,
        };
        if closes {
            let is_block = matches!(tracker.close(), Mark::ParaEnd | Mark::TableEnd);
            if let Some(p) = para.as_mut() {
                p.end(tracker.depth + 1, span.clone());
            }
            if let Some(i) = open.pop_if(|_| is_block) {
                (blocks[i].span.end, blocks[i].fld.1) = (span.end, fld);
                if blocks[i].para {
                    paras.extend(para.take().map(|p| (i, p)));
                }
            }
        }
    }
    let found = Scan {
        blocks,
        container: body,
        para: None,
    };
    Ok((found, paras))
}

// ---- applying ----

pub(crate) struct Batch<'a> {
    pub(crate) main: &'a str,
    pub(crate) part: String,
    pub(crate) root: EditRoot,
    /// Wrapping byte displacement of the note window, excluding the active part BOM.
    pub(crate) base_offset: usize,
    pub(crate) protection: Option<crate::ProtectionKind>,
    pub(crate) bom: usize,
    pub(crate) styles: Arc<Styles>,
    pub(crate) author: String,
    pub(crate) date: String,
    /// `date` is the caller's [`EditOptions::timestamp_utc`], not the clock
    pub(crate) stamped: bool,
    /// record every paragraph edit as a tracked change
    pub(crate) track_all: bool,
    /// largest revision and bookmark `w:id` in use: in the main part, the synced stories, and
    /// what [`Batch::take_id`] gave out
    last_id: u64,
    /// story parts [`Batch::sync_ids`] has scanned
    synced: HashSet<String>,
    pub(crate) outcome: EditOutcome,
    pub(crate) package: &'a OpcPackage,
    /// single staging authority for all non-main parts (rels, content types, media, comments, numbering)
    pub(crate) patch: PackagePatch,
    pub(crate) main_dirty: bool,
    next_docpr: u64,
    /// Batch-local mapping from negative synthetic group IDs (`ListSpec.num_id < 0`) to freshly allocated `w:numId`.
    pub(crate) list_groups: HashMap<i32, i32>,
    /// Relationship ids this batch took out of the XML; `orphan_gc` reclaims them at the end.
    pub(crate) detached: Vec<crate::orphan_gc::DetachedCandidate>,
    /// What the batch's [`DocEdit::AddPart`]s created and no edit deleted since.
    pub(crate) added_parts: bitefoundry_opc::AddedParts,
    /// by story part, every `w14:paraId` it had in the opened document or the batch has seen in it:
    /// one it deleted stays taken
    pub(crate) para_ids: HashMap<String, BTreeSet<u32>>,
    /// the id [`Batch::new_para_id`] gave the running edit
    gave_para_id: Option<String>,
}

pub(crate) fn canonical(path: &str) -> Result<String, DocxError> {
    Ok(DocTarget::parse(path)?.to_path_string())
}

/// Applies `(range, replacement)` splices, none of which overlap.
pub(crate) fn splice(xml: &str, mut edits: Vec<(Range<usize>, String)>) -> String {
    let mut out = xml.to_string();
    edits.sort_by_key(|e| std::cmp::Reverse(e.0.start));
    for (range, text) in edits {
        out.replace_range(range, &text);
    }
    out
}

/// Splices direct child elements into any WordprocessingML property container (`w:tcPr`,
/// `w:tcBorders`, `w:tblPr`, etc.) in strict `order`, preserving container attributes and unknown
/// siblings. Empty replacement strings delete the named child.
pub(crate) fn splice_props_container(
    raw: Option<&str>,
    tag: &str,
    order: &[&str],
    sets: &[(&str, String)],
) -> String {
    let rank = |name: &str| {
        let canon = match name {
            "start" => "left",
            "end" => "right",
            other => other,
        };
        order.iter().position(|n| *n == canon).unwrap_or(usize::MAX)
    };
    let mut ordered: Vec<(&str, &str)> = sets.iter().map(|(k, v)| (*k, v.as_str())).collect();
    ordered.sort_by_key(|(k, _)| rank(k));
    let fresh = |open_attrs: &str| {
        let inner: String = ordered.iter().map(|(_, v)| *v).collect();
        if inner.is_empty() && open_attrs.is_empty() {
            String::new()
        } else {
            format!("<{tag}{open_attrs}>{inner}</{tag}>")
        }
    };
    let Some(raw) = raw else {
        return fresh("");
    };
    if ordered.is_empty() {
        return raw.to_string();
    }
    if raw.ends_with("/>") {
        let attrs = raw
            .strip_prefix(&format!("<{tag}"))
            .and_then(|s| s.strip_suffix("/>"))
            .unwrap_or("");
        return fresh(attrs);
    }
    let mut reader = xml_reader(raw);
    let mut depth = 0usize;
    let mut kids: Vec<(String, Range<usize>)> = Vec::new();
    let mut open_kid: Option<(String, usize)> = None;
    loop {
        let start = reader.buffer_position() as usize;
        let Ok((_, event)) = next(&mut reader, tag) else {
            break;
        };
        let end = reader.buffer_position() as usize;
        match event {
            Event::Start(e) => {
                depth += 1;
                if depth == 2 {
                    open_kid = Some((e.local_name().as_ref().to_string(), start));
                }
            }
            Event::Empty(e) => {
                if depth == 1 {
                    kids.push((e.local_name().as_ref().to_string(), start..end));
                }
            }
            Event::End(_) => {
                if depth == 2 {
                    if let Some((name, s)) = open_kid.take() {
                        kids.push((name, s..end));
                    }
                }
                depth = depth.saturating_sub(1);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let close = raw.rfind("</").unwrap_or(raw.len());
    let mut edits: Vec<(Range<usize>, String)> = Vec::new();
    for (name, new) in ordered {
        let cut = match kids.iter().find(|k| k.0 == name) {
            Some(old) => old.1.clone(),
            None => {
                if new.is_empty() {
                    continue;
                }
                let later = kids.iter().find(|k| rank(&k.0) > rank(name));
                let at = later.map_or(close, |k| k.1.start);
                at..at
            }
        };
        match edits.iter_mut().find(|e| e.0.start == cut.start) {
            Some(e) => {
                e.0.end = e.0.end.max(cut.end);
                e.1.push_str(new);
            }
            None => edits.push((cut, new.to_string())),
        }
    }
    splice(raw, edits)
}

/// `xml` with the `<w:pPr>` of `para`, whose whole span is `span`, rebuilt with `sets`; nothing
/// else of the paragraph changes.
pub(crate) fn splice_ppr(
    xml: &str,
    para: &Para,
    span: Range<usize>,
    sets: &[(&str, String)],
) -> String {
    put_ppr(xml, para, span, para.ppr_xml(xml, sets))
}

/// [`splice_ppr`] that records the change in a `<w:pPrChange>` when the batch tracks every edit.
pub(crate) fn splice_ppr_tracked(
    batch: &mut Batch<'_>,
    xml: &str,
    para: &Para,
    span: Range<usize>,
    sets: &[(&str, String)],
) -> Result<String, DocxError> {
    Ok(put_ppr(
        xml,
        para,
        span,
        batch.ppr_tracked(xml, para, sets)?,
    ))
}

fn put_ppr(xml: &str, para: &Para, span: Range<usize>, ppr: String) -> String {
    if para.empty {
        let (open, close) = para.tags(xml);
        return splice(xml, vec![(span, format!("{open}{ppr}{close}"))]);
    }
    let edit_span = match &para.ppr {
        Some(r) => r.clone(),
        None => para.open.end..para.open.end,
    };
    splice(xml, vec![(edit_span, ppr)])
}

pub(crate) fn build_ppr_sets(
    align: Option<&ParagraphAlign>,
    spacing: Option<&ParagraphSpacing>,
    indent: Option<&ParagraphIndent>,
    page_break_before: Option<bool>,
    // keepNext, keepLines, widowControl
    flow: [Option<bool>; 3],
) -> Vec<(&'static str, String)> {
    let text = |v: Option<u32>| v.map(|v| v.to_string());
    let signed = |v: Option<i32>| v.map(|v| v.to_string());
    let mut sets = Vec::new();
    for (name, on) in ["keepNext", "keepLines", "widowControl"]
        .into_iter()
        .zip(flow)
    {
        sets.extend(on.map(|on| on_off(name, on)));
    }
    if let Some(pb) = page_break_before {
        sets.push((
            "pageBreakBefore",
            if pb {
                "<w:pageBreakBefore/>".to_string()
            } else {
                String::new()
            },
        ));
    }
    if let Some(s) = spacing {
        let attrs = [
            ("before", text(s.before_twips)),
            ("after", text(s.after_twips)),
            ("line", text(s.line)),
            ("lineRule", s.line_rule.clone()),
        ];
        sets.push(("spacing", ppr_child("spacing", attrs)));
    }
    if let Some(i) = indent {
        let attrs = [
            ("left", signed(i.left_twips)),
            ("right", signed(i.right_twips)),
            ("firstLine", text(i.first_line_twips)),
            ("hanging", text(i.hanging_twips)),
        ];
        sets.push(("ind", ppr_child("ind", attrs)));
    }
    if let Some(a) = align {
        sets.push(("jc", jc(*a)));
    }
    sets
}

/// An on/off property as a `(name, XML)` set: `<w:name/>` when on, `<w:name w:val="0"/>` when off.
pub(crate) fn on_off(name: &'static str, on: bool) -> (&'static str, String) {
    let val = if on { "" } else { r#" w:val="0""# };
    (name, format!("<w:{name}{val}/>"))
}

pub(crate) fn jc(align: ParagraphAlign) -> String {
    let val = match align {
        ParagraphAlign::Left => "left",
        ParagraphAlign::Center => "center",
        ParagraphAlign::Right => "right",
        ParagraphAlign::Justify => "both",
    };
    format!(r#"<w:jc w:val="{val}"/>"#)
}

/// `<w:{name} .../>` with the attributes that are set; nothing when none is.
fn ppr_child<const N: usize>(name: &str, attrs: [(&str, Option<String>); N]) -> String {
    let set = |(k, v): (&str, Option<String>)| Some(format!(r#" w:{k}="{}""#, v?));
    let attrs: String = attrs.into_iter().filter_map(set).collect();
    if attrs.is_empty() {
        attrs
    } else {
        format!("<w:{name}{attrs}/>")
    }
}

/// `<w:r>` holding `text` in `<w:t>` / `<w:delText>` pieces, with `\n` as `<w:br/>` and `\t` as
/// `<w:tab/>`.
pub(crate) fn run_xml(rpr: &str, text: &str, tag: &str) -> String {
    whole_run("<w:r>", &(rpr.to_string() + &text_xml(text, tag)))
}

/// The end tag of the start tag `open`.
pub(crate) fn close_tag(open: &str) -> String {
    format!("</{}>", &open[1..name_end(open)])
}

/// The run with the start tag `open` that holds `inner`.
fn whole_run(open: &str, inner: &str) -> String {
    format!("{open}{inner}{}", close_tag(open))
}

/// The namespace declarations of the start tag `tag` begins with, the name and the value of its
/// `Ignorable` attributes of any namespace, and its length.
fn scope(tag: &str) -> (Decls, Decls, usize) {
    let mut reader = xml_reader(tag);
    let Ok((_, Event::Start(e) | Event::Empty(e))) = next(&mut reader, "") else {
        return Default::default();
    };
    let listed = e.attributes().flatten();
    let listed = listed.filter(|a| a.key.as_ref().ends_with(":Ignorable"));
    let listed = listed.map(|a| (a.key.as_ref().to_string(), a.value.to_string()));
    let end = reader.buffer_position() as usize;
    (crate::notes::declarations(&e), listed.collect(), end)
}

/// Whether `name`, a qualified attribute name, is in the namespace `uri` on a tag that has the
/// declarations `decls`, the nearest first, around it and then what is in scope at `at` in `xml`.
fn in_ns(name: &str, uri: &str, decls: &[&Decls], xml: &str, at: usize) -> bool {
    let key = name.split(':').next().map(|p| format!("xmlns:{p}"));
    let mut decls = decls.iter().copied().flatten();
    if let Some(d) = decls.find(|d| Some(&d.0) == key.as_ref()) {
        return d.1 == uri;
    }
    let mut reader = xml_reader(&xml[..at]);
    while next(&mut reader, "").is_ok_and(|n| n.1 != Event::Eof) {}
    reader.resolver().resolve_attribute(QName(name)).0 == ResolveResult::Bound(Namespace(uri))
}

/// The splice that gives the start tag `tag` begins with the namespace declarations and the
/// `mc:Ignorable` prefixes that it lacks of the start tag at `from` in `xml`, the one around it.
pub(crate) fn missing_ns(
    tag: &str,
    xml: &str,
    from: Range<usize>,
) -> Option<(Range<usize>, String)> {
    let (outer, from) = (from.start, &xml[from]);
    if tag.is_empty() || !(from.contains("xmlns") || from.contains(":Ignorable")) {
        return None;
    }
    let ((own, listed, end), (mut all, ignorable, _)) = (scope(tag), scope(from));
    let mc = |name: &str, decls: &[&Decls]| in_ns(name, MC_NS, decls, xml, outer);
    let ignorable = ignorable.into_iter().find(|l| mc(&l.0, &[&all]));
    let (mut name, more) = ignorable.unwrap_or_default();
    let own_mc = |l: &(String, String)| !more.is_empty() && mc(&l.0, &[&own, &all]);
    let listed = listed.into_iter().find(own_mc);
    let mut more: Vec<&str> = more.split_whitespace().collect();
    // but no prefix `tag` has already or binds to another namespace
    let has: Vec<&str> = (listed.iter())
        .flat_map(|l| l.1.split_whitespace())
        .collect();
    let other =
        |o: &(String, String), p: &str| !in_ns(&format!("{p}:x"), &o.1, &[&all], xml, outer);
    let rebound =
        |p: &str| (own.iter()).any(|o| o.0.strip_prefix("xmlns:") == Some(p) && other(o, p));
    more.retain(|p| !has.contains(p) && !rebound(p));
    all.retain(|d| own.iter().all(|o| o.0 != d.0));
    let mut new: String = all.iter().map(|(k, v)| format!(r#" {k}="{v}""#)).collect();
    // `tag` gives the prefix of the attribute to another namespace: it takes an unused one
    if listed.is_none() && !more.is_empty() && !mc(&name, &[&own, &all]) {
        let mut unused = (1..).map(|n| format!("mc{n}"));
        let prefix = unused.find(|p| !xml.contains(p.as_str()))?;
        new += &format!(r#" xmlns:{prefix}="{MC_NS}""#);
        name = prefix + ":Ignorable";
    }
    let (at, more) = (name_end(tag), more.join(" "));
    match listed {
        _ if more.is_empty() => (!new.is_empty()).then_some((at..at, new)),
        None => Some((at..at, format!(r#"{new} {name}="{more}""#))),
        Some((name, has)) => {
            let open = replace_xml_attr(&tag[at..end], &name, &format!("{has} {more}"));
            Some((at..end, new + &open))
        }
    }
}

/// The element `tag` with what [`missing_ns`] finds, for a place outside `from`.
pub(crate) fn with_ns(tag: &str, xml: &str, from: Range<usize>) -> String {
    splice(tag, missing_ns(tag, xml, from).into_iter().collect())
}

fn text_xml(text: &str, tag: &str) -> String {
    let mut out = String::new();
    for piece in text.split_inclusive(['\n', '\t']) {
        let plain = piece.trim_end_matches(['\n', '\t']);
        if !plain.is_empty() {
            let plain = xml_escape_text(plain);
            out.push_str(&format!(
                r#"<w:{tag} xml:space="preserve">{plain}</w:{tag}>"#
            ));
        }
        match piece.chars().next_back() {
            Some('\n') => out.push_str("<w:br/>"),
            Some('\t') => out.push_str("<w:tab/>"),
            _ => {}
        }
    }
    out
}

/// [`gen_rpr`] for a new run, whose direct formatting is written against the character style it
/// names.
fn new_rpr(styles: &crate::reader::Styles, run: &StyledRunInput, base: &RunProps) -> String {
    let mut styled = RunProps::default();
    styled.char_style.clone_from(&run.char_style);
    match run.char_style {
        Some(_) => gen_rpr(run, &styles.char_base(&styled, base)),
        None => gen_rpr(run, base),
    }
}

/// The `<w:rPr>` that makes a run look like `run` in a paragraph whose style gives `base`: only
/// what differs from `base` is written, in schema order.
pub(crate) fn gen_rpr(run: &StyledRunInput, base: &RunProps) -> String {
    let mut out = String::new();
    let toggle = |out: &mut String, i: usize, on: bool, name: &str, yes: &str, no: &str| {
        if on != base.flag(i) {
            out.push_str(&format!("<w:{name}{}/>", if on { yes } else { no }));
        }
    };
    out.extend(run.char_style.as_deref().map(|s| val_xml("rStyle", s)));
    let east = run.east_asia_font.as_deref().or(run.font.as_deref());
    let wanted = [run.font.as_deref(), east];
    let inherited = (0..2).all(|i| wanted[i].is_none_or(|f| base.fonts[i].as_deref() == Some(f)));
    if !inherited {
        let latin = run.font.as_deref().map(|f| escape(f).to_string());
        let latin = latin.map(|f| format!(r#" w:ascii="{f}" w:hAnsi="{f}""#));
        let east = east.map(|f| format!(r#" w:eastAsia="{}""#, escape(f)));
        out.push_str(&format!(
            "<w:rFonts{}{}/>",
            latin.unwrap_or_default(),
            east.unwrap_or_default()
        ));
    }
    toggle(&mut out, 0, run.bold, "b", "", r#" w:val="0""#);
    toggle(&mut out, 1, run.italic, "i", "", r#" w:val="0""#);
    toggle(&mut out, 4, run.caps, "caps", "", r#" w:val="0""#);
    toggle(
        &mut out,
        5,
        run.small_caps,
        "smallCaps",
        "",
        r#" w:val="0""#,
    );
    toggle(&mut out, 3, run.strike, "strike", "", r#" w:val="0""#);
    let double = run
        .double_strike
        .filter(|on| *on != (base.dstrike == Some(true)));
    out.extend(double.map(|on| on_off("dstrike", on).1));
    let color = run.color.as_deref().and_then(hex_color);
    if let Some(color) = color.filter(|c| base.color() != Some(c.as_str())) {
        out.push_str(&format!(r#"<w:color w:val="{color}"/>"#));
    }
    let wide = |n: &i32| base.spacing.unwrap_or(0) != *n;
    let wide = run.letter_spacing_twips.filter(wide);
    out.extend(wide.map(|n| val_xml("spacing", &n.to_string())));
    if let Some(size) = run.font_size_half_pt.filter(|s| base.size != Some(*s)) {
        out.push_str(&format!(
            r#"<w:sz w:val="{size}"/><w:szCs w:val="{size}"/>"#
        ));
    }
    // `none` is written whatever `base` says: it is what takes an inherited highlight away
    let highlight = run.highlight.as_deref();
    if let Some(h) = highlight.filter(|h| base.highlight() != Some(h)) {
        out.push_str(&format!(r#"<w:highlight w:val="{h}"/>"#));
    }
    let (on, line) = underline_of(run);
    let inherited = base.underline.as_deref().unwrap_or("single");
    if on != base.flag(2) || line.is_some_and(|l| l != inherited) {
        let line = if on { line.unwrap_or("single") } else { "none" };
        out.push_str(&val_xml("u", line));
    }
    let shading = run.shading.as_deref().and_then(hex_color);
    if let Some(fill) = shading.filter(|f| base.shading() != Some(f.as_str())) {
        out.push_str(&crate::para_box::shd_xml(&fill));
    }
    let inherited = base.vert_align.unwrap_or_default();
    if let Some(v) = run.vert_align.filter(|v| *v != inherited) {
        let val = match v {
            VertAlign::Baseline => "baseline",
            VertAlign::Superscript => "superscript",
            VertAlign::Subscript => "subscript",
        };
        out.push_str(&format!(r#"<w:vertAlign w:val="{val}"/>"#));
    }
    if out.is_empty() {
        out
    } else {
        format!("<w:rPr>{out}</w:rPr>")
    }
}

/// What to do with a property `run` gives as `want`, on a run that shows `now` and would show
/// `base` without direct formatting: `None` leaves it as written, `Some(None)` takes the direct
/// formatting away, `Some(Some(v))` writes `v`. An unset one is left alone, or taken away when the
/// run is to look `exact`ly as asked.
fn change<T: PartialEq>(
    want: Option<T>,
    now: Option<T>,
    base: Option<T>,
    exact: bool,
) -> Option<Option<T>> {
    match want {
        Some(w) if now.as_ref() != Some(&w) => Some(Some(w).filter(|w| base.as_ref() != Some(w))),
        None if exact => Some(None),
        _ => None,
    }
}

/// `live`, a run's `<w:rPr>` without its `<w:rPrChange>`, made to look like `run`. The run shows
/// `now` and would show `base` without direct formatting ([`Styles::char_base`]). Only the
/// properties whose look changes are written, removed where `base` already gives the look, in
/// [`RPR_ORDER`]; every other child (`<w:rStyle>`, `<w:lang>`, `<w:bCs>`, `<w14:ligatures>`, ...)
/// and every other `<w:rFonts>` attribute stays as it is. With `exact`, a font, size, color,
/// highlight, shading or vertical alignment `run` leaves unset goes back to `base`; a character
/// style, underline style, double strike, character spacing or East Asian font it leaves unset
/// stays as written.
pub(crate) fn restyle_rpr(
    live: &str,
    run: &StyledRunInput,
    now: &RunProps,
    base: &RunProps,
    exact: bool,
) -> String {
    let kids = crate::page_setup::children(live, "").unwrap_or_default();
    let mut sets: Vec<(&str, String)> = Vec::new();
    let styled = kids.iter().find(|k| k.name == "rStyle");
    let styled = styled.and_then(|k| k.attr("val"));
    let style = run.char_style.as_deref().map(|s| escape(s).to_string());
    if let Some(style) = style.filter(|s| styled != Some(s.as_str())) {
        sets.push(("rStyle", format!(r#"<w:rStyle w:val="{style}"/>"#)));
    }
    let double = |p: &RunProps| p.dstrike == Some(true);
    if let Some(on) = run.double_strike.filter(|on| *on != double(now)) {
        let (_, set) = on_off("dstrike", on);
        let inherited = on == double(base);
        sets.push(("dstrike", if inherited { String::new() } else { set }));
    }
    let wide = |p: &RunProps| p.spacing.unwrap_or(0);
    if let Some(n) = run.letter_spacing_twips.filter(|n| *n != wide(now)) {
        let set = val_xml("spacing", &n.to_string());
        let inherited = n == wide(base);
        sets.push(("spacing", if inherited { String::new() } else { set }));
    }
    let flags = [
        (0, run.bold, "b"),
        (1, run.italic, "i"),
        (3, run.strike, "strike"),
        (4, run.caps, "caps"),
        (5, run.small_caps, "smallCaps"),
    ];
    for (i, want, name) in flags.into_iter().filter(|f| f.1 != now.flag(f.0)) {
        let (_, set) = on_off(name, want);
        sets.push((
            name,
            if want == base.flag(i) {
                String::new()
            } else {
                set
            },
        ));
    }
    let text = |s: &str| Some(s.to_string());
    let font = run.font.as_deref();
    let fonts = |p: &RunProps| Some(p.fonts.clone());
    let east = run.east_asia_font.as_deref();
    // a font named alone is the one the run shows already when its Latin font is that
    let shows = |f: &str| now.fonts[0].as_deref() == Some(f);
    let named = font.filter(|f| !shows(f) || east.is_some_and(|e| now.fonts[1] != text(e)));
    let all = |f: &str| [text(f), text(f)];
    let asked = change(named.map(all), None, fonts(base), exact && font.is_none());
    let old = kids.iter().find(|k| k.name == "rFonts");
    let themed = ["asciiTheme", "hAnsiTheme", "eastAsiaTheme"];
    let plain = ["ascii", "hAnsi", "eastAsia"];
    let written =
        |k: &crate::page_setup::Kid| plain.iter().chain(&themed).any(|a| k.attr(a).is_some());
    let mut changes: Vec<(&str, Option<String>)> = Vec::new();
    if asked
        .as_ref()
        .is_some_and(|f| f.is_some() || old.is_some_and(written))
    {
        let value = asked.flatten().and(font).map(|f| escape(f).to_string());
        // an East Asian font of its own outlives the Latin font going back to `base`
        let attr = |a: &str| old.and_then(|k| k.attr(a));
        let own = value.is_none() && attr("eastAsia").is_some_and(|e| attr("ascii") != Some(e));
        let kept = |a: &&&str| !(own && a.starts_with("eastAsia"));
        changes.extend(plain.iter().filter(kept).map(|a| (*a, value.clone())));
        changes.extend(themed.iter().filter(kept).map(|a| (*a, None)));
    }
    // the East Asian font alone: the other fonts and their theme fonts stay
    let shown = |e: &&str| now.fonts[1].as_deref() != Some(*e);
    if let Some(e) = east.filter(|e| !changes.is_empty() || shown(e)) {
        let inherited = base.fonts[1].as_deref() == Some(e) && named.is_none();
        let value = (!inherited).then(|| escape(e).to_string());
        changes.extend([("eastAsia", value), ("eastAsiaTheme", None)]);
    }
    if !changes.is_empty() {
        let fonts = crate::page_setup::with_attrs("rFonts", old, changes);
        sets.push(("rFonts", fonts));
    }
    if let Some(size) = change(run.font_size_half_pt, now.size, base.size, exact) {
        let val = |name: &str| size.map(|s| format!(r#"<w:{name} w:val="{s}"/>"#));
        sets.push(("sz", val("sz").unwrap_or_default()));
        sets.push(("szCs", val("szCs").unwrap_or_default()));
    }
    let color = run.color.as_deref().and_then(hex_color);
    let (was, plain_color) = (now.color().and_then(text), base.color().and_then(text));
    if let Some(color) = change(color, was, plain_color, exact) {
        let xml = color.map(|c| format!(r#"<w:color w:val="{c}"/>"#));
        sets.push(("color", xml.unwrap_or_default()));
    }
    let (was, plain_mark) = (
        now.highlight().and_then(text),
        base.highlight().and_then(text),
    );
    if run.highlight.as_deref() == Some("none") {
        // an explicit `none` only where the style would show a highlight
        if now.highlight().is_some() {
            let none = val_xml("highlight", "none");
            let plain = base.highlight().is_none();
            sets.push(("highlight", if plain { String::new() } else { none }));
        }
    } else if let Some(mark) = change(run.highlight.clone(), was, plain_mark, exact) {
        let xml = mark.map(|h| format!(r#"<w:highlight w:val="{h}"/>"#));
        sets.push(("highlight", xml.unwrap_or_default()));
    }
    let (on, line) = underline_of(run);
    let drawn = |p: &RunProps| p.underline.clone().unwrap_or_else(|| "single".to_string());
    if on != now.flag(2) || line.is_some_and(|l| l != drawn(now)) {
        let line = if on { line.unwrap_or("single") } else { "none" };
        let inherited = on == base.flag(2) && (!on || line == drawn(base));
        let xml = val_xml("u", line);
        sets.push(("u", if inherited { String::new() } else { xml }));
    }
    let shading = run.shading.as_deref().and_then(hex_color);
    let (was, plain_fill) = (now.shading().and_then(text), base.shading().and_then(text));
    if let Some(fill) = change(shading, was, plain_fill, exact) {
        let xml = fill.map(|f| crate::para_box::shd_xml(&f));
        sets.push(("shd", xml.unwrap_or_default()));
    }
    let raised = |p: &RunProps| Some(p.vert_align.unwrap_or_default());
    if let Some(v) = change(run.vert_align, raised(now), raised(base), exact) {
        let val = v.map(|v| match v {
            VertAlign::Baseline => "baseline",
            VertAlign::Superscript => "superscript",
            VertAlign::Subscript => "subscript",
        });
        let xml = val.map(|v| format!(r#"<w:vertAlign w:val="{v}"/>"#));
        sets.push(("vertAlign", xml.unwrap_or_default()));
    }
    let raw = Some(live).filter(|l| !l.is_empty());
    let rpr = splice_props_container(raw, "w:rPr", RPR_ORDER, &sets);
    if rpr == "<w:rPr></w:rPr>" {
        String::new()
    } else {
        rpr
    }
}

/// Whether `run` asks for a look other than `now`; an unset font, size, color, highlight,
/// shading or vertical alignment asks for nothing.
fn differs(now: &RunProps, run: &StyledRunInput) -> bool {
    let (caps, small) = (run.caps, run.small_caps);
    let (underline, line) = underline_of(run);
    let flags = [run.bold, run.italic, underline, run.strike, caps, small];
    let mark = run.highlight.as_deref();
    let color = run.color.as_deref().and_then(hex_color);
    let shading = run.shading.as_deref().and_then(hex_color);
    (0..flags.len()).any(|i| flags[i] != now.flag(i))
        || shading.is_some_and(|s| now.shading() != Some(s.as_str()))
        || run
            .font
            .as_ref()
            .is_some_and(|f| !now.fonts.contains(&Some(f.clone())))
        || run.font_size_half_pt.is_some_and(|s| now.size != Some(s))
        || color.is_some_and(|c| now.color() != Some(c.as_str()))
        || mark.is_some_and(|h| now.highlight() != Some(h).filter(|h| *h != "none"))
        || run
            .vert_align
            .is_some_and(|v| now.vert_align.unwrap_or_default() != v)
        || run.char_style.is_some() && now.char_style != run.char_style
        || line.is_some_and(|l| now.underline.as_deref().unwrap_or("single") != l)
        || run
            .double_strike
            .is_some_and(|on| on != (now.dstrike == Some(true)))
        || run
            .letter_spacing_twips
            .is_some_and(|n| n != now.spacing.unwrap_or(0))
        || run.east_asia_font.is_some() && now.fonts[1] != run.east_asia_font
}

/// Matched `(old, new)` character pairs of a longest common subsequence after trimming the common
/// prefix and suffix. A locked character outweighs every editable one, so text that cannot be
/// rewritten stays matched whenever the new text still contains it.
fn diff(
    old: &[char],
    new: &[(char, usize)],
    locked: impl Fn(usize) -> bool,
) -> Vec<(usize, usize)> {
    let same = |(a, b): &(&char, &(char, usize))| **a == b.0;
    let pre = old.iter().zip(new).take_while(same).count();
    let tails = old[pre..].iter().rev().zip(new[pre..].iter().rev());
    let suf = tails.take_while(same).count();
    let (a, b) = (&old[pre..old.len() - suf], &new[pre..new.len() - suf]);
    let (w, heavy) = (b.len() + 1, (a.len().min(b.len()) + 1) as u32);
    let weight = |i: usize| if locked(pre + i) { heavy } else { 1 };
    let mut best = vec![0u32; (a.len() + 1) * w];
    for i in (0..a.len()).rev() {
        for j in (0..b.len()).rev() {
            let skip = best[(i + 1) * w + j].max(best[i * w + j + 1]);
            let hit = (a[i] == b[j].0).then(|| best[(i + 1) * w + j + 1] + weight(i));
            best[i * w + j] = skip.max(hit.unwrap_or(0));
        }
    }
    let mut pairs: Vec<(usize, usize)> = (0..pre).map(|k| (k, k)).collect();
    let (mut i, mut j) = (0, 0);
    while i < a.len() && j < b.len() {
        if a[i] == b[j].0 && best[i * w + j] == best[(i + 1) * w + j + 1] + weight(i) {
            pairs.push((pre + i, pre + j));
            (i, j) = (i + 1, j + 1);
        } else if best[(i + 1) * w + j] >= best[i * w + j + 1] {
            i += 1;
        } else {
            j += 1;
        }
    }
    pairs.extend((0..suf).map(|k| (old.len() - suf + k, new.len() - suf + k)));
    pairs
}

#[derive(Clone, Copy, PartialEq)]
enum Mode {
    Text,
    Ins,
    Del,
}

#[derive(Clone, PartialEq, Eq)]
enum LinkOut {
    Orig(usize),
    New(String),
}

/// How a restyled run looked before, for its `<w:rPrChange>`.
#[derive(PartialEq)]
enum PrevRpr {
    /// where the pending `<w:rPrChange>` is that it already carries
    Record(Range<usize>),
    /// the `<w:rPr>` it had, nothing when it had none
    Fresh(String),
}

/// The run's `<w:rPr>` at `at` in `xml` without its `<w:rPrChange>` (nothing when that leaves it
/// empty and it has no attribute, such as a namespace the record may use), and where in `xml` that
/// `<w:rPrChange>` is, if any.
fn split_change(xml: &str, at: Range<usize>) -> (String, Option<Range<usize>>) {
    let (start, rpr) = (at.start, &xml[at]);
    if !rpr.contains("rPrChange") {
        return (rpr.to_string(), None);
    }
    let kids = crate::page_setup::children(rpr, "").unwrap_or_default();
    let Some(change) = kids.iter().find(|k| k.name == "rPrChange") else {
        return (rpr.to_string(), None);
    };
    let range = change.range.clone();
    let live = match kids.len() {
        1 if !rpr[..range.start].contains('=') => String::new(),
        _ => splice(rpr, vec![(range.clone(), String::new())]),
    };
    (live, Some(start + range.start..start + range.end))
}

struct PendingRun {
    mode: Mode,
    link: Option<LinkOut>,
    wrap: Option<usize>,
    /// start tag
    open: String,
    rpr: String,
    prev: Option<PrevRpr>,
    text: String,
}

/// Writes a paragraph's units, opening and closing `<w:hyperlink>` (outer) and `<w:ins>` (inner)
/// wrappers in ECMA-376 Transitional order.
struct Emit<'a, 'b> {
    batch: &'a mut Batch<'b>,
    xml: &'a str,
    para: &'a Para,
    out: String,
    /// the open wrappers, and the end tag of each
    open_link: Option<LinkOut>,
    open: Option<usize>,
    close_link: String,
    close: String,
    used: Vec<bool>,
    pending: Option<PendingRun>,
    /// ids of the `<w:rPrChange>` records written so far
    seen: HashSet<String>,
    /// [`Run::id`] of the last run that has one
    id: String,
}

impl<'a, 'b> Emit<'a, 'b> {
    /// Writes after `out`, the start of the paragraph.
    fn new(batch: &'a mut Batch<'b>, xml: &'a str, para: &'a Para, out: String) -> Self {
        Self {
            batch,
            xml,
            para,
            out,
            open_link: None,
            open: None,
            close_link: String::new(),
            close: String::new(),
            used: vec![false; para.wraps.len()],
            pending: None,
            seen: HashSet::new(),
            id: String::new(),
        }
    }

    /// The whole paragraph.
    fn finish(mut self) -> Result<String, DocxError> {
        self.flush()?;
        self.wrapper(None)?;
        self.link_wrapper(None)?;
        Ok(self.out + &self.para.tags(self.xml).1)
    }

    /// Begins the pieces of `run`: its start tag, and the one for new text that joins it outside
    /// its `<w:ins>` `wrap`.
    fn run_tags(&mut self, run: &Run, wrap: Option<usize>) -> Result<(&'a str, String), DocxError> {
        if let Some(id) = run.id.as_ref().filter(|id| **id != self.id) {
            self.flush()?;
            self.id.clone_from(id);
        }
        let open = &self.xml[run.open.clone()];
        let wrap = wrap.map(|k| self.para.wraps[k].0.clone());
        let joined = wrap.map(|wrap| with_ns(open, self.xml, wrap));
        Ok((open, joined.unwrap_or_else(|| open.to_string())))
    }

    /// `rpr` as one more run may carry it: a `<w:rPrChange>` id an earlier piece of the split run
    /// already has is replaced by a new one, with the author, date and recorded properties kept.
    fn unique(&mut self, rpr: &str) -> Result<String, DocxError> {
        let kids = crate::page_setup::children(rpr, "").unwrap_or_default();
        let record = kids.iter().find(|k| k.name == "rPrChange");
        let id = |k: &crate::page_setup::Kid| k.attrs.iter().find(|a| a.0 == self.id).cloned();
        match record.and_then(|k| Some((k.range.clone(), id(k)?))) {
            Some((range, (name, mut id))) if !self.seen.insert(id.clone()) => {
                while !self.seen.insert(id.clone()) {
                    id = self.batch.take_id()?.to_string();
                }
                self.batch.outcome.tracked_revisions_added += 1;
                let change = replace_xml_attr(&rpr[range.clone()], &name, &id);
                Ok(splice(rpr, vec![(range, change)]))
            }
            _ => Ok(rpr.to_string()),
        }
    }

    /// A fresh `<w:ins>` / `<w:del>` start tag; `by` is `(author, date)` when it is not ours.
    fn revision(
        &mut self,
        name: &str,
        by: Option<(Option<&str>, Option<&str>)>,
    ) -> Result<String, DocxError> {
        self.batch.revision(name, by)
    }

    fn link_wrapper(&mut self, want: Option<LinkOut>) -> Result<(), DocxError> {
        if self.open_link == want {
            return Ok(());
        }
        // Always close inner `<w:ins>` before closing `<w:hyperlink>`.
        self.wrapper(None)?;
        if self.open_link.is_some() {
            self.out.push_str(&self.close_link);
        }
        if let Some(link) = &want {
            let tag = match link {
                LinkOut::Orig(k) => self.xml[self.para.links[*k].0.clone()].to_string(),
                LinkOut::New(target) => self.batch.hyperlink_open_tag(target)?,
            };
            self.close_link = close_tag(&tag);
            self.out.push_str(&tag);
        }
        self.open_link = want;
        Ok(())
    }

    /// Makes wrapper `want` the open one. A wrapper that was interrupted by a new insertion
    /// continues as a sibling with its own id and the original author and date.
    fn wrapper(&mut self, want: Option<usize>) -> Result<(), DocxError> {
        if self.open == want {
            return Ok(());
        }
        if self.open.is_some() {
            self.out.push_str(&self.close);
        }
        if let Some(k) = want {
            let para = self.para;
            let (at, author, date) = &para.wraps[k];
            let mut tag = self.xml[at.clone()].to_string();
            if std::mem::replace(&mut self.used[k], true) {
                let by = Some((author.as_deref(), date.as_deref()));
                tag = with_ns(&self.revision("ins", by)?, self.xml, at.clone());
            }
            self.close = close_tag(&tag);
            self.out.push_str(&tag);
        }
        self.open = want;
        Ok(())
    }

    fn raw(
        &mut self,
        link: Option<LinkOut>,
        wrap: Option<usize>,
        text: &str,
    ) -> Result<(), DocxError> {
        self.flush()?;
        self.link_wrapper(link)?;
        self.wrapper(wrap)?;
        self.out.push_str(text);
        Ok(())
    }

    /// One character of a run with the start tag `open` and the properties `rpr`.
    fn put(
        &mut self,
        mode: Mode,
        link: Option<LinkOut>,
        wrap: Option<usize>,
        (open, rpr): (&str, &str),
        prev: Option<PrevRpr>,
        c: char,
    ) -> Result<(), DocxError> {
        let same = |p: &PendingRun| {
            (p.mode == mode && p.link == link && p.wrap == wrap)
                && (p.open == open && p.rpr == rpr && p.prev == prev)
        };
        if !self.pending.as_ref().is_some_and(same) {
            self.flush()?;
        }
        let fresh = || PendingRun {
            mode,
            link,
            wrap,
            open: open.to_string(),
            rpr: rpr.to_string(),
            prev,
            text: String::new(),
        };
        self.pending.get_or_insert_with(fresh).text.push(c);
        Ok(())
    }

    /// `rpr` with the `<w:rPrChange>` that records `prev`, and ids no other run has.
    fn recorded(&mut self, mut rpr: String, prev: Option<PrevRpr>) -> Result<String, DocxError> {
        // a pending record goes when the run looks as recorded again
        let bare = crate::page_setup::children(&rpr, "")?.is_empty();
        let back = |old: &str| old == rpr || (old.is_empty() && bare);
        let change = match prev {
            Some(PrevRpr::Record(at)) => {
                let old = crate::revisions::recorded_rpr(self.xml, at.clone(), "")?;
                (!back(&old)).then(|| self.xml[at].to_string())
            }
            Some(PrevRpr::Fresh(old)) if back(&old) => None,
            Some(PrevRpr::Fresh(old)) => {
                let old = if old.is_empty() { "<w:rPr/>" } else { &old };
                let open = self.revision("rPrChange", None)?;
                Some(format!("{open}{old}</w:rPrChange>"))
            }
            None => None,
        };
        if let Some(change) = change {
            rpr = match rpr.rfind("</") {
                Some(at) => format!("{}{change}{}", &rpr[..at], &rpr[at..]),
                None => format!("<w:rPr>{change}</w:rPr>"),
            };
        }
        self.unique(&rpr)
    }

    fn flush(&mut self) -> Result<(), DocxError> {
        let Some(p) = self.pending.take() else {
            return Ok(());
        };
        self.link_wrapper(p.link)?;
        self.wrapper(p.wrap)?;
        let rpr = self.recorded(p.rpr, p.prev)?;
        let run = |tag| whole_run(&p.open, &(rpr + &text_xml(&p.text, tag)));
        let run = match p.mode {
            Mode::Text => run("t"),
            Mode::Ins => self.revision("ins", None)? + &run("t") + "</w:ins>",
            Mode::Del => self.revision("del", None)? + &run("delText") + "</w:del>",
        };
        self.out.push_str(&run);
        Ok(())
    }

    /// [`Emit::put`] for a run child that is kept as written: a run of its own around `raw`.
    fn element(
        &mut self,
        mode: Mode,
        link: Option<LinkOut>,
        wrap: Option<usize>,
        (open, rpr): (&str, String),
        prev: Option<PrevRpr>,
        raw: &str,
    ) -> Result<(), DocxError> {
        self.flush()?;
        let run = whole_run(open, &(self.recorded(rpr, prev)? + raw));
        let run = match mode {
            Mode::Del => self.revision("del", None)? + &run + "</w:del>",
            _ => run,
        };
        self.raw(link, wrap, &run)
    }
}

impl Batch<'_> {
    /// Directory prefix of the main part (e.g. `"word/"`).
    pub(crate) fn main_dir(&self) -> String {
        match self.main.rsplit_once('/') {
            Some((dir, _)) => format!("{dir}/"),
            None => String::new(),
        }
    }

    pub(crate) fn has_part_pending(&self, part: &str) -> bool {
        if self.patch.removed.contains(part) {
            return false;
        }
        self.patch.added.contains_key(part)
            || self.patch.modified.contains_key(part)
            || self.package.has_part(part)
    }

    pub(crate) fn read_part_pending(&self, part: &str) -> Result<Option<Vec<u8>>, DocxError> {
        if self.patch.removed.contains(part) {
            return Ok(None);
        }
        if let Some(b) = self.patch.added.get(part) {
            return Ok(Some(b.clone()));
        }
        if let Some(b) = self.patch.modified.get(part) {
            return Ok(Some(b.clone()));
        }
        if self.package.has_part(part) {
            return Ok(Some(self.package.read_part(part)?));
        }
        Ok(None)
    }

    pub(crate) fn stage_part(&mut self, part: String, bytes: Vec<u8>) {
        self.patch.removed.remove(&part);
        if self.package.has_part(&part) {
            self.patch.modified.insert(part, bytes);
        } else {
            self.patch.added.insert(part, bytes);
        }
    }

    /// Internal main-part relationships, including additions by preceding edits.
    pub(crate) fn main_rels(&self) -> Result<Vec<Relationship>, DocxError> {
        let name = rels_path_for(self.main);
        let Some(bytes) = self.read_part_pending(&name)? else {
            return Ok(Vec::new());
        };
        let mut rels = parse_relationships(&name, &bytes)?;
        rels.retain(|r| {
            !r.target_mode
                .as_deref()
                .is_some_and(|m| m.eq_ignore_ascii_case("External"))
        });
        Ok(rels)
    }

    /// Loads (or creates and wires up) the document's `word/settings.xml` part through the batch's
    /// single staging authority, preserving any existing UTF-8 BOM.
    pub(crate) fn ensure_settings_part(&mut self) -> Result<StagedXml, DocxError> {
        const SETTINGS_REL: &str =
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
        const SETTINGS_CT: &str =
            "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
        const EMPTY_SETTINGS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:settings>"#;

        let rels = self.main_rels()?;
        let existing_rel = rels.iter().find(|r| r.rel_type.ends_with("/settings"));
        let (part, target) = match existing_rel {
            Some(r) => (resolve_rel_target(self.main, &r.target)?, r.target.clone()),
            None => (
                format!("{}settings.xml", self.main_dir()),
                "settings.xml".to_string(),
            ),
        };
        let (bom, xml) = match self.read_part_pending(&part)? {
            Some(raw) => {
                let (body, bom_len) = strip_utf8_bom(&raw);
                let xml = String::from_utf8(body.to_vec()).map_err(|e| xml_err(&part, e))?;
                (raw[..bom_len].to_vec(), xml)
            }
            None => (Vec::new(), EMPTY_SETTINGS.to_string()),
        };
        self.ensure_main_rel(SETTINGS_REL, &target, false)?;
        let part_name = format!("/{}", part.trim_start_matches('/'));
        self.ensure_override(&part_name, SETTINGS_CT)?;
        Ok(StagedXml { part, bom, xml })
    }

    /// Allocates a fresh `rIdN` on the main part's `.rels` for `(rel_type, target, external)`.
    pub(crate) fn add_main_rel(
        &mut self,
        rel_type: &str,
        target: &str,
        external: bool,
    ) -> Result<String, DocxError> {
        self.add_rel_on(self.main, rel_type, target, external)
    }
    pub(crate) fn add_rel(
        &mut self,
        rel_type: &str,
        target: &str,
        external: bool,
    ) -> Result<String, DocxError> {
        self.add_rel_on(&self.part.clone(), rel_type, target, external)
    }
    pub(crate) fn add_rel_on(
        &mut self,
        source: &str,
        rel_type: &str,
        target: &str,
        external: bool,
    ) -> Result<String, DocxError> {
        let rels_part = rels_path_for(source);
        let (rels, fresh) = match self.read_part_pending(&rels_part)? {
            Some(b) => (b, false),
            None => (EMPTY_RELS.as_bytes().to_vec(), true),
        };
        let used = parse_relationships(&rels_part, &rels)?;
        let free = |m: &usize| !used.iter().any(|r| r.id == format!("rId{m}"));
        let rel_id = format!("rId{}", (1..).find(free).unwrap_or_default());
        let updated = if external {
            add_external_relationship(&rels, &rel_id, rel_type, target)?
        } else {
            add_relationship(&rels, &rel_id, rel_type, target)?
        };
        self.stage_part(rels_part, updated);
        if fresh {
            self.ensure_default_ct("rels", RELS_TYPE, None)?;
        }
        Ok(rel_id)
    }

    /// Ensures a relationship on the main part's `.rels` exists (reusing an equivalent existing
    /// relationship of the same type/target/mode), allocating the next free `rIdN` otherwise.
    pub(crate) fn ensure_main_rel(
        &mut self,
        rel_type: &str,
        target: &str,
        external: bool,
    ) -> Result<String, DocxError> {
        self.ensure_rel_on(self.main, rel_type, target, external)
    }
    pub(crate) fn ensure_rel(
        &mut self,
        rel_type: &str,
        target: &str,
        external: bool,
    ) -> Result<String, DocxError> {
        self.ensure_rel_on(&self.part.clone(), rel_type, target, external)
    }
    fn ensure_rel_on(
        &mut self,
        source: &str,
        rel_type: &str,
        target: &str,
        external: bool,
    ) -> Result<String, DocxError> {
        let rels_part = rels_path_for(source);
        if let Some(rels) = self.read_part_pending(&rels_part)? {
            let used = parse_relationships(&rels_part, &rels)?;
            if let Some(existing) = used.iter().find(|r| {
                let is_ext = r
                    .target_mode
                    .as_deref()
                    .is_some_and(|m| m.eq_ignore_ascii_case("External"));
                r.rel_type == rel_type && r.target == target && is_ext == external
            }) {
                return Ok(existing.id.clone());
            }
        }
        self.add_rel_on(source, rel_type, target, external)
    }

    pub(crate) fn ensure_override(
        &mut self,
        part_name: &str,
        content_type: &str,
    ) -> Result<(), DocxError> {
        let types = self
            .read_part_pending(CONTENT_TYPES)?
            .ok_or_else(|| DocxError::TargetNotFound(CONTENT_TYPES.to_string()))?;
        if let Some(updated) = ensure_content_type_override(&types, part_name, content_type)? {
            self.stage_part(CONTENT_TYPES.to_string(), updated);
        }
        Ok(())
    }

    pub(crate) fn ensure_default_ct(
        &mut self,
        ext: &str,
        mime: &str,
        fallback_part: Option<&str>,
    ) -> Result<(), DocxError> {
        let types = self
            .read_part_pending(CONTENT_TYPES)?
            .ok_or_else(|| DocxError::TargetNotFound(CONTENT_TYPES.to_string()))?;
        match ensure_content_type_default(&types, ext, mime)? {
            ContentTypeUpdate::Unchanged => {}
            ContentTypeUpdate::Updated(updated) => {
                self.stage_part(CONTENT_TYPES.to_string(), updated);
            }
            ContentTypeUpdate::Conflict { .. } => {
                if let Some(part) = fallback_part {
                    let part_name = format!("/{}", part.trim_start_matches('/'));
                    if let Some(updated) = ensure_content_type_override(&types, &part_name, mime)? {
                        self.stage_part(CONTENT_TYPES.to_string(), updated);
                    }
                }
            }
        }
        Ok(())
    }

    fn hyperlink_open_tag(&mut self, target: &str) -> Result<String, DocxError> {
        if let Some(anchor) = target.strip_prefix('#') {
            Ok(format!(
                r#"<w:hyperlink w:anchor="{}" w:history="1">"#,
                escape(anchor)
            ))
        } else {
            let rid = self.ensure_rel(&format!("{REL}/hyperlink"), target, true)?;
            Ok(format!(
                r#"<w:hyperlink xmlns:r="{REL}" r:id="{rid}" w:history="1">"#
            ))
        }
    }

    fn pending_link_rels(&self) -> Result<HashMap<String, String>, DocxError> {
        let rels_part = rels_path_for(&self.part);
        let Some(bytes) = self.read_part_pending(&rels_part)? else {
            return Ok(HashMap::new());
        };
        let rels = parse_relationships(&rels_part, &bytes)?;
        Ok(rels.into_iter().map(|r| (r.id, r.target)).collect())
    }

    /// A fresh `<w:ins>` / `<w:del>` start tag; `by` is `(author, date)` when it is not ours.
    pub(crate) fn revision(
        &mut self,
        name: &str,
        by: Option<(Option<&str>, Option<&str>)>,
    ) -> Result<String, DocxError> {
        let id = self.take_id()?;
        let (author, date) = by.unwrap_or((Some(&self.author), Some(&self.date)));
        let field = |name: &str, v: Option<&str>| {
            v.map_or(String::new(), |v| format!(r#" w:{name}="{}""#, escape(v)))
        };
        let tag = format!(
            r#"<w:{name} w:id="{id}"{}{}>"#,
            field("author", author),
            field("date", date)
        );
        self.outcome.tracked_revisions_added += 1;
        Ok(tag)
    }

    /// A fresh revision or bookmark `w:id`; refused once the ids run out.
    pub(crate) fn take_id(&mut self) -> Result<u64, DocxError> {
        let Some(id) = self.last_id.checked_add(1) else {
            return invalid(format!("{}: no w:id is left", self.part));
        };
        self.last_id = id;
        Ok(id)
    }

    /// [`Para::ppr_xml`] that, when the batch tracks every edit, records how the properties were
    /// in a `<w:pPrChange>`. A paragraph whose mark is a pending insertion records nothing; a
    /// pending record stays as it is, and goes when the properties are back to what it holds.
    fn ppr_tracked(
        &mut self,
        xml: &str,
        p: &Para,
        sets: &[(&str, String)],
    ) -> Result<String, DocxError> {
        let new = p.ppr_xml(xml, sets);
        let kid = |name: &str| {
            let old = p.kids.iter().find(|k| k.0 == name);
            old.map_or("", |k| &xml[k.1.clone()])
        };
        if !self.track_all || kid("rPr").contains("<w:ins ") {
            return Ok(new);
        }
        // what a record holds: every child but the mark's `<w:rPr>`, `<w:sectPr>`, `<w:pPrChange>`
        let base = |ppr: &str, now: bool| {
            let inner = ppr.strip_suffix("</w:pPr>");
            let mut inner = inner
                .map_or("", |s| &s[s.find('>').map_or(0, |i| i + 1)..])
                .to_string();
            for name in ["rPr", "sectPr", "pPrChange"] {
                let set = sets.iter().find(|s| now && s.0 == name);
                inner = inner.replacen(set.map_or(kid(name), |s| &s.1), "", 1);
            }
            inner
        };
        let old = base(p.ppr.as_ref().map_or("", |r| &xml[r.clone()]), false);
        let now = base(&new, true);
        let (change, open) = (kid("pPrChange"), new.strip_suffix("</w:pPr>"));
        Ok(match (change, open) {
            _ if old == now => new,
            ("", Some(open)) => {
                let old = match old.as_str() {
                    "" => "<w:pPr/>".to_string(),
                    old => format!("<w:pPr>{old}</w:pPr>"),
                };
                let tag = self.revision("pPrChange", None)?;
                format!("{open}{tag}{old}</w:pPrChange></w:pPr>")
            }
            _ => {
                let held = change.strip_suffix("</w:pPr></w:pPrChange>");
                let held = held
                    .and_then(|s| s.split_once("<w:pPr>"))
                    .map_or("", |s| s.1);
                if held == now {
                    new.replacen(change, "", 1)
                } else {
                    new
                }
            }
        })
    }

    /// A fresh `<w:ins/>` / `<w:del/>` for a paragraph mark or a table row.
    pub(crate) fn mark(&mut self, name: &str) -> Result<String, DocxError> {
        let tag = self.revision(name, None)?;
        Ok(format!("{}/>", tag.trim_end_matches('>')))
    }

    pub(crate) fn byte_offset(&self, at: usize) -> usize {
        (at + self.bom).wrapping_add(self.base_offset)
    }

    fn crossing(&self, path: &str, token: String, at: usize, boundary: &str) -> DocxError {
        DocxError::TokenCrossesBoundary {
            token,
            path: path.to_string(),
            byte_offset: self.byte_offset(at),
            boundary: boundary.to_string(),
        }
    }

    pub(crate) fn alloc_docpr_id(&mut self) -> Result<u64, DocxError> {
        let id = self.next_docpr;
        if id > 2_147_483_646 {
            return invalid("no wp:docPr id is left in this document".into());
        }
        self.next_docpr += 1;
        Ok(id)
    }

    /// Scan the complete part, including sibling notes outside the editing window, the first time
    /// the batch meets it: what it writes there later takes its ids from the batch.
    pub(crate) fn sync_ids(&mut self, xml: &str, part: &str) -> Result<(), DocxError> {
        if self.synced.insert(part.to_string()) {
            let (id, docpr) = max_ids(xml, part)?;
            self.last_id = self.last_id.max(id);
            self.next_docpr = self.next_docpr.max(docpr.saturating_add(1));
        }
        Ok(())
    }

    /// Has [`Batch::sync_ids`] scan `part` again: something else than an edit of its text wrote it.
    pub(crate) fn forget_ids(&mut self, part: &str) {
        self.synced.remove(part);
    }

    pub(crate) fn apply_story(
        &mut self,
        part: &str,
        root: EditRoot,
        bom: usize,
        base_offset: usize,
        xml: String,
        edits: &[DocEdit],
    ) -> Result<String, DocxError> {
        let old = (
            std::mem::replace(&mut self.part, part.to_string()),
            self.root,
            self.bom,
            self.base_offset,
        );
        (self.root, self.bom, self.base_offset) = (root, bom, base_offset);
        let result = edits
            .iter()
            .try_fold(xml, |xml, edit| self.apply(&xml, edit));
        (self.part, self.root, self.bom, self.base_offset) = old;
        result
    }

    /// Keeps the ids `xml`, the text of `part`, has from being given out in this batch, and those
    /// `part` had when the document was opened.
    pub(crate) fn reserve_para_ids(&mut self, part: &str, xml: &str) -> Result<(), DocxError> {
        let mut ids = crate::para_id::used(xml, part)?;
        if !self.para_ids.contains_key(part) {
            // a part the batch adds had none
            let first = self.package.read_part_xml_utf8(part).ok();
            let first = first.and_then(|xml| crate::para_id::used(&xml, part).ok());
            ids.extend(first.unwrap_or_default());
        }
        self.para_ids.entry(part.into()).or_default().extend(ids);
        Ok(())
    }

    /// The attribute that gives the paragraph this edit inserts into `xml` an id the part has not
    /// used, which the outcome's `created_para_id_paths` reports.
    fn new_para_id(&mut self, xml: &str) -> Result<String, DocxError> {
        self.reserve_para_ids(&self.part.clone(), xml)?;
        let used = self.para_ids.entry(self.part.clone()).or_default();
        let id = crate::para_id::fresh(used);
        used.insert(id);
        let id = format!("{id:08X}");
        let path = format!("{}/p[@paraId={id}]", self.root.prefix());
        self.outcome.created_para_id_paths.push(path);
        let attr = format!(r#" w14:paraId="{id}""#);
        self.gave_para_id = Some(id);
        Ok(attr)
    }

    /// Runs `edit` with every `p[@paraId=...]` it names resolved against `xml`.
    fn apply(&mut self, xml: &str, edit: &DocEdit) -> Result<String, DocxError> {
        let outer = self.gave_para_id.take();
        let mut own;
        let edit = match edit {
            DocEdit::RawSet(..)
            | DocEdit::AddPart(..)
            | DocEdit::EditHeaderFooter { .. }
            | DocEdit::EditNoteStory { .. } => edit,
            _ => {
                own = edit.clone();
                for target in crate::para_id::targets_mut(&mut own) {
                    let ids = || crate::para_id::paragraphs(xml, &self.part, self.root);
                    *target = crate::para_id::resolve(target, self.root.prefix(), ids)?;
                }
                &own
            }
        };
        let mut out = self.apply_resolved(xml, edit)?;
        if let Some(id) = std::mem::replace(&mut self.gave_para_id, outer) {
            crate::para_id::bind_w14(&mut out, &self.part, self.root.names().2)?;
            crate::para_id::unshadow(&mut out, &self.part, &id)?;
        }
        Ok(out)
    }

    fn apply_resolved(&mut self, xml: &str, edit: &DocEdit) -> Result<String, DocxError> {
        match edit {
            DocEdit::ReplaceText {
                scope_path,
                find,
                replace,
                regex,
                case_sensitive,
                match_index,
            } => {
                let find = spans::Find {
                    text: find,
                    regex: *regex,
                    case_sensitive: *case_sensitive,
                    match_index: *match_index,
                };
                self.replace_text(xml, scope_path.as_deref(), &find, replace)
            }
            DocEdit::FormatSpan { target, style, .. } => match format_target(edit)? {
                Some(span) => self.format_span(xml, target, &span, style),
                None => Ok(xml.to_string()),
            },
            DocEdit::RawSet(op) => crate::raw::raw_set(self, xml, op),
            DocEdit::AddPart(op) => {
                crate::raw::add_part(self, xml, op)?;
                Ok(xml.to_string())
            }
            DocEdit::EditHeaderFooter { edits, .. } | DocEdit::EditNoteStory { edits, .. }
                if edits.is_empty() =>
            {
                Ok(xml.to_string())
            }
            DocEdit::EditHeaderFooter {
                section_index,
                kind,
                slot,
                edits,
            } => {
                let (main, mut story) = crate::headers_footers::ensure_exclusive_story_part(
                    self,
                    xml,
                    *section_index,
                    *kind,
                    *slot,
                )?;
                let root = match kind {
                    crate::HeaderFooterKind::Header => EditRoot::Header,
                    crate::HeaderFooterKind::Footer => EditRoot::Footer,
                };
                self.sync_ids(&story.xml, &story.part)?;
                self.reserve_para_ids(&story.part, &story.xml)?;
                story.xml =
                    self.apply_story(&story.part, root, story.bom.len(), 0, story.xml, edits)?;
                story.save(self);
                Ok(main)
            }
            DocEdit::EditNoteStory { kind, id, edits } => {
                crate::notes::apply_edit_story(self, xml, *kind, *id, edits)
            }
            DocEdit::SetParagraph {
                path,
                runs,
                align,
                spacing,
                indent,
                page_break_before,
                edit_hyperlinks,
                preserve_base_style,
            } => {
                let path = canonical(path)?;
                let link_rels = if *edit_hyperlinks {
                    self.pending_link_rels()?
                } else {
                    HashMap::new()
                };
                let found = scan_with_links(
                    xml,
                    &self.part,
                    self.root,
                    Some(&path),
                    *edit_hyperlinks,
                    link_rels,
                )?;
                let span = found.blocks[found.index(&path)?].span.clone();
                crate::sdt::guard_block_edit(xml, &self.part, self.root, &path, &span)?;
                let para = found.para.ok_or(DocxError::TargetNotFound(path.clone()))?;
                let sets = build_ppr_sets(
                    align.as_ref(),
                    spacing.as_ref(),
                    indent.as_ref(),
                    *page_break_before,
                    [None; 3],
                );
                let new =
                    self.set_paragraph(xml, &path, &para, runs, &sets, *preserve_base_style)?;
                Ok(splice(xml, vec![(span, new)]))
            }
            DocEdit::SetParagraphProps {
                path,
                align,
                spacing,
                indent,
                page_break_before,
                keep_next,
                keep_lines,
                widow_control,
                tabs,
                borders,
                shading,
            } => {
                let path = canonical(path)?;
                let found = scan(xml, &self.part, self.root, Some(&path))?;
                let span = found.blocks[found.index(&path)?].span.clone();
                crate::sdt::guard_block_edit(xml, &self.part, self.root, &path, &span)?;
                let para = found.para.ok_or(DocxError::TargetNotFound(path.clone()))?;
                let mut sets = build_ppr_sets(
                    align.as_ref(),
                    spacing.as_ref(),
                    indent.as_ref(),
                    *page_break_before,
                    [*keep_next, *keep_lines, *widow_control],
                );
                let pbdr = para.kids.iter().find(|k| k.0 == "pBdr");
                let pbdr = pbdr.map(|k| &xml[k.1.clone()]);
                sets.extend(crate::para_box::ppr_sets(pbdr, tabs, borders, shading)?);
                if sets.is_empty() {
                    return Ok(xml.to_string());
                }
                splice_ppr_tracked(self, xml, &para, span, &sets)
            }
            DocEdit::SetParagraphStyle { path, style_id } => {
                crate::styles_edit::set_paragraph_style(self, xml, path, style_id)
            }
            DocEdit::UpsertStyle { .. } => {
                crate::styles_edit::upsert_style(self, edit)?;
                Ok(xml.to_string())
            }
            DocEdit::PatchStyleRun {
                style_id,
                is_character,
                props,
            } => {
                crate::styles_edit::patch_style_run(self, style_id, *is_character, props)?;
                Ok(xml.to_string())
            }
            DocEdit::SetDocDefaults { .. } => {
                crate::styles_edit::set_doc_defaults(self, edit)?;
                Ok(xml.to_string())
            }
            DocEdit::SetParagraphList { path, list } => {
                crate::numbering::apply_set_list(self, xml, path, list.as_ref())
            }
            DocEdit::InsertParagraphAfter {
                after_path,
                runs,
                heading_level,
                align,
                style_id,
                list,
            } => {
                self.check_char_styles(runs)?;
                let found = scan(xml, &self.part, self.root, None)?;
                let insert = self.insertion(xml, &found, after_path, true)?;
                let mut ppr = String::new();
                if let Some(n) = heading_level {
                    ppr.push_str(&format!(r#"<w:pStyle w:val="Heading{n}"/>"#));
                }
                ppr.extend(align.map(jc));
                if let Some(n) = heading_level {
                    ppr.push_str(&format!(r#"<w:outlineLvl w:val="{}"/>"#, n - 1));
                }
                if self.track_all {
                    ppr.push_str(&format!("<w:rPr>{}</w:rPr>", self.mark("ins")?));
                }
                if !ppr.is_empty() {
                    ppr = format!("<w:pPr>{ppr}</w:pPr>");
                }
                let plain = RunProps::default();
                let mut body = String::new();
                for r in runs {
                    let text = r.text.replace("\r\n", "\n");
                    if text.is_empty() {
                        continue;
                    }
                    let mut piece = run_xml(&new_rpr(&self.styles, r, &plain), &text, "t");
                    if self.track_all {
                        piece = format!("{}{piece}</w:ins>", self.revision("ins", None)?);
                    }
                    if let Some(url) = r.hyperlink.as_deref() {
                        let open = self.hyperlink_open_tag(url)?;
                        body.push_str(&format!("{open}{piece}</w:hyperlink>"));
                    } else {
                        body.push_str(&piece);
                    }
                }
                let created = insert.created_path.clone();
                self.outcome.created_paths.push(created.clone());
                let id = self.new_para_id(xml)?;
                let mut out = insert.splice(xml, format!("<w:p{id}>{ppr}{body}</w:p>"));
                if let Some(id) = style_id {
                    out = crate::styles_edit::set_paragraph_style(self, &out, &created, id)?;
                }
                if list.is_some() {
                    out = crate::numbering::apply_set_list(self, &out, &created, list.as_ref())?;
                }
                Ok(out)
            }
            DocEdit::DeleteParagraph { path } => {
                let path = canonical(path)?;
                let found = scan(xml, &self.part, self.root, Some(&path))?;
                let i = found.index(&path)?;
                let (block, missing) = (&found.blocks[i], DocxError::TargetNotFound(path.clone()));
                let para = found.para.as_ref().ok_or(missing)?;
                // a block control left without a block would no longer show or take text
                let sole =
                    crate::sdt::guard_block_edit(xml, &self.part, self.root, &path, &block.span)?;
                if self.track_all {
                    // The paragraph stays: its mark and its editable text become deletions, and
                    // text that cannot be rewritten (hyperlinks, fields) is kept as it is.
                    let locked = |k: &usize| para.units[para.unit_of[*k]].run.is_none();
                    let kept = (0..para.old.len()).filter(locked).map(|k| para.old[k]);
                    let runs = [StyledRunInput {
                        text: kept.collect(),
                        ..StyledRunInput::default()
                    }];
                    let rpr = para.kids.iter().find(|k| k.0 == "rPr");
                    let rpr = rpr.map_or("", |k| &xml[k.1.clone()]);
                    let mut sets = Vec::new();
                    if !rpr.contains("<w:del ") {
                        let del = self.mark("del")?;
                        let inner = match rpr.strip_suffix("</w:rPr>") {
                            Some(open) => &open[open.find('>').map_or(0, |i| i + 1)..],
                            None => "",
                        };
                        // the schema puts a paragraph mark's `<w:ins>` before its `<w:del>`
                        let ins = match inner.starts_with("<w:ins ") {
                            true => inner.find('>').map_or(0, |i| i + 1),
                            false => 0,
                        };
                        let (ins, rest) = inner.split_at(ins);
                        sets.push(("rPr", format!("<w:rPr>{ins}{del}{rest}</w:rPr>")));
                    }
                    let new = self.set_paragraph(xml, &path, para, &runs, &sets, true)?;
                    return Ok(splice(xml, vec![(block.span.clone(), new)]));
                }
                if block.fld.0 > 0 || block.fld.1 != block.fld.0 {
                    let token = para.old.iter().collect();
                    return Err(self.crossing(&path, token, block.span.start, "<w:fldChar>"));
                }
                // range markers whose partner lives elsewhere move to a neighbouring paragraph
                let (ends, starts) = para.unmatched(xml);
                let (prev, next) = found.siblings(i);
                // the block right before it and whether it is the last one, tables included
                let parent = block.parent();
                let same = |b: &&Block| b.parent() == parent;
                let before = found.blocks[..i].iter().rfind(same);
                let last = !found.blocks[i + 1..].iter().any(|b| b.parent() == parent);
                // a section break goes to the paragraph right before it: on any other block it
                // would move a table into the next section
                let sect = para.kids.iter().find(|k| k.0 == "sectPr");
                let sect = sect.map(|k| xml[k.1.clone()].to_string());
                let host = match (&sect, before) {
                    (None, _) => None,
                    (Some(_), Some(b)) if b.para => Some(b.path.clone()),
                    _ => {
                        return invalid(format!(
                            "{path} holds the section break of the section it ends and no \
                             paragraph comes right before it; empty it with set --text \"\" instead"
                        ));
                    }
                };
                // a cell has to end with a paragraph, also when a table comes right before
                let cell_tail =
                    parent != self.root.prefix() && last && before.is_some_and(|b| !b.para);
                let filler = (prev.is_none() && next.is_none()) || cell_tail || sole;
                // Move only the note mark and its formatting, even in a mixed text run.
                let mut mark = String::new();
                if let Some((name, rpr)) = &para.note_mark {
                    if name.strip_suffix("Ref") == Some(self.root.container()) {
                        mark = format!("<w:r>{}<w:{name}/></w:r>", &xml[rpr.clone()]);
                    }
                }
                let mut edits = vec![(block.span.clone(), String::new())];
                if filler {
                    edits[0].1 = match ends.len() + starts.len() + mark.len() {
                        0 => "<w:p/>".to_string(),
                        _ => format!("<w:p>{mark}{ends}{starts}</w:p>"),
                    };
                }
                let only = |cond: bool, s: &str| if cond { s.to_string() } else { String::new() };
                let to_prev = format!("{ends}{}", only(next.is_none(), &starts));
                let to_next = format!("{mark}{}{starts}", only(prev.is_none(), &ends));
                for (target, at_start, markers) in [(prev, false, to_prev), (next, true, to_next)] {
                    if let Some(target) = target.filter(|_| {
                        !filler && (!markers.is_empty() || (next.is_none() && !mark.is_empty()))
                    }) {
                        let host = scan(xml, &self.part, self.root, Some(&target.path))?.para;
                        if let Some(h) = host {
                            if !at_start && next.is_none() && !mark.is_empty() {
                                if h.empty {
                                    edits.push(h.inject(xml, true, &format!("{mark}{markers}")));
                                    continue;
                                }
                                edits.push(h.inject(xml, true, &mark));
                            }
                            if !markers.is_empty() {
                                edits.push(h.inject(xml, at_start, &markers));
                            }
                        }
                    }
                }
                crate::orphan_gc::record_span(self, xml, &block.span)?;
                let out = splice(xml, edits);
                // the break is added once the paragraph is gone, so no two edits overlap
                let (Some(host), Some(sect)) = (host, sect) else {
                    return Ok(out);
                };
                let found = scan(&out, &self.part, self.root, Some(&host))?;
                let span = found.blocks[found.index(&host)?].span.clone();
                let p = found.para.ok_or(DocxError::TargetNotFound(host))?;
                if p.kids.iter().any(|k| k.0 == "sectPr") {
                    return invalid(format!(
                        "{path} holds a section break and the paragraph before it ends a \
                         section too; empty it with set --text \"\" instead"
                    ));
                }
                Ok(splice_ppr(&out, &p, span, &[("sectPr", sect)]))
            }
            DocEdit::DeleteTable { path } if self.track_all => {
                crate::table_ops::apply_delete_rows_tracked(self, xml, path, None)
            }
            DocEdit::DeleteTable { path } => {
                let path = canonical(path)?;
                self.remove_table(xml, &path)
            }
            DocEdit::InsertTable {
                after_path,
                rows,
                cols,
            } => {
                let found = scan(xml, &self.part, self.root, None)?;
                let insert = self.insertion(xml, &found, after_path, false)?;
                let widths = widths(PAGE_DXA, *cols);
                let cell = |w: &u32| cell_xml(&format!("<w:tcPr>{}</w:tcPr>", tcw(*w)), "", None);
                let cells: String = widths.iter().map(cell).collect();
                let rows = format!("<w:tr>{cells}</w:tr>").repeat(*rows);
                let edge = |side: &str| {
                    format!(r#"<w:{side} w:val="single" w:sz="4" w:space="0" w:color="94A3B8"/>"#)
                };
                let borders: String = ["top", "left", "bottom", "right", "insideH", "insideV"]
                    .into_iter()
                    .map(edge)
                    .collect();
                // a cell has to end with a paragraph
                let tail = if insert.ends_cell { "<w:p/>" } else { "" };
                let table = format!(
                    r#"<w:tbl><w:tblPr><w:tblW w:w="{PAGE_DXA}" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders></w:tblPr>{}{rows}</w:tbl>{tail}"#,
                    grid_xml(&widths)
                );
                self.outcome.created_paths.push(insert.created_path.clone());
                Ok(insert.splice(xml, table))
            }
            DocEdit::TableAddRow {
                table_path,
                at_row,
                cells,
            } => {
                let path = canonical(table_path)?;
                let table = scan_table(xml, &self.part, self.root, &path)?;
                let count = table.rows.len();
                let at_row = at_row.unwrap_or(count + 1);
                if count == 0 || !(1..=count + 1).contains(&at_row) {
                    return invalid(format!("{path}: row {at_row} is not 1..={}", count + 1));
                }
                let template = &table.rows[at_row.saturating_sub(2)];
                if cells.len() > template.cells.len() {
                    return invalid(format!(
                        "{path}: {} cell texts for a row of {} cells",
                        cells.len(),
                        template.cells.len()
                    ));
                }
                // grid columns in which the row right below continues a vertical merge: the new
                // row sits inside that merge and continues it too
                let below = table.rows.get(at_row - 1);
                let merged = below.map_or(Vec::new(), Row::continued);
                let mut trpr: String = template.skips.iter().map(|s| &xml[s.clone()]).collect();
                if self.track_all {
                    trpr.push_str(&self.mark("ins")?);
                }
                let mut row = String::from("<w:tr>");
                if !trpr.is_empty() {
                    row.push_str(&format!("<w:trPr>{trpr}</w:trPr>"));
                }
                let mut col = template.grid_before;
                for (i, cell) in template.cells.iter().enumerate() {
                    let text = cells.get(i).map_or("", String::as_str);
                    let mut tcpr = cell.props_xml(xml);
                    if merged.contains(&col) {
                        let old = Some(tcpr.as_str()).filter(|t| !t.is_empty());
                        let merge = [("vMerge", "<w:vMerge/>".to_string())];
                        let order = crate::table_ops::TCPR_ORDER;
                        tcpr = splice_props_container(old, "w:tcPr", order, &merge);
                    }
                    col += cell.grid_span;
                    let ins = (self.track_all && !text.is_empty())
                        .then(|| self.revision("ins", None))
                        .transpose()?;
                    row.push_str(&cell_xml(&tcpr, text, ins.as_deref()));
                }
                let at = match table.rows.get(at_row - 1) {
                    Some(next) => next.span.start,
                    None => table.rows[count - 1].span.end,
                };
                Ok(splice(xml, vec![(at..at, row + "</w:tr>")]))
            }
            DocEdit::TableDeleteRow { table_path, row } if self.track_all => {
                crate::table_ops::apply_delete_rows_tracked(self, xml, table_path, Some(*row))
            }
            DocEdit::TableDeleteRow { table_path, row } => {
                let path = canonical(table_path)?;
                let table = scan_table(xml, &self.part, self.root, &path)?;
                let count = table.rows.len();
                if !(1..=count).contains(row) {
                    return invalid(format!("{path}: row {row} is not 1..={count}"));
                }
                if count == 1 {
                    return self.remove_table(xml, &path);
                }
                let gone = &table.rows[row - 1];
                crate::orphan_gc::record_span(self, xml, &gone.span)?;
                let mut edits = vec![(gone.span.clone(), String::new())];
                // a vertical merge that started in this row now starts in the next one
                let rows = [gone.span.start];
                let heirs = crate::table_ops::promote_vmerge(xml, &self.part, table.start, &rows)?;
                edits.extend(heirs);
                Ok(splice(xml, edits))
            }
            DocEdit::TableAddCol { table_path, at_col } => {
                crate::table_ops::apply_add_col(self, xml, table_path, *at_col)
            }
            DocEdit::TableDeleteCol { table_path, col } => {
                crate::table_ops::apply_delete_col(self, xml, table_path, *col)
            }
            DocEdit::InsertImage {
                after_path,
                image_bytes,
                extension,
                width_emu,
                height_emu,
                alt_name,
            } => {
                let found = scan(xml, &self.part, self.root, None)?;
                let insert = self.insertion(xml, &found, after_path, true)?;
                let run = self.image_run(
                    image_bytes,
                    extension,
                    *width_emu,
                    *height_emu,
                    alt_name.as_deref(),
                )?;
                self.outcome.created_paths.push(insert.created_path.clone());
                let id = self.new_para_id(xml)?;
                Ok(insert.splice(xml, format!("<w:p{id}>{run}</w:p>")))
            }
            DocEdit::InsertInlineImage {
                path,
                at_char,
                image_bytes,
                extension,
                width_emu,
                height_emu,
                alt_name,
            } => {
                let found = scan(xml, &self.part, self.root, None)?;
                let block = &found.blocks[found.index(&canonical(path)?)?];
                if !block.para {
                    return invalid(format!("{path} is not a paragraph"));
                }
                crate::sdt::guard_block_edit(xml, &self.part, self.root, &block.path, &block.span)?;
                let run = self.image_run(
                    image_bytes,
                    extension,
                    *width_emu,
                    *height_emu,
                    alt_name.as_deref(),
                )?;
                let edits = crate::comments::splice_at_char_outside_fields(
                    xml,
                    &self.part,
                    &block.path,
                    &block.span,
                    block.fld.0,
                    *at_char,
                    &run,
                    self.byte_offset(0),
                )?;
                Ok(splice(xml, edits))
            }
            DocEdit::ReplaceImage {
                path,
                drawing_index,
                image_bytes,
                extension,
                alt_name,
            } => {
                let path = canonical(path)?;
                let found = scan(xml, &self.part, self.root, Some(&path))?;
                let block = &found.blocks[found.index(&path)?];
                crate::sdt::guard_block_edit(xml, &self.part, self.root, &path, &block.span)?;
                let para = found.para.ok_or(DocxError::TargetNotFound(path.clone()))?;
                let Some(drawing) = para.drawings.get(*drawing_index) else {
                    return invalid(format!(
                        "{path}: drawing {drawing_index} of {} does not exist",
                        para.drawings.len()
                    ));
                };
                self.replace_image(xml, drawing, image_bytes, extension, alt_name.as_deref())
            }
            DocEdit::DeleteImage {
                path,
                drawing_index,
            } => {
                let path = canonical(path)?;
                let found = scan(xml, &self.part, self.root, Some(&path))?;
                let block = &found.blocks[found.index(&path)?];
                crate::sdt::guard_block_edit(xml, &self.part, self.root, &path, &block.span)?;
                let para = found.para.ok_or(DocxError::TargetNotFound(path.clone()))?;
                match para.drawings.get(*drawing_index) {
                    Some(drawing) => {
                        crate::orphan_gc::record_span(self, xml, drawing)?;
                        Ok(splice(xml, vec![(drawing.clone(), String::new())]))
                    }
                    None => invalid(format!(
                        "{path}: drawing {drawing_index} of {} does not exist",
                        para.drawings.len()
                    )),
                }
            }
            DocEdit::TableStyleCell { .. } => crate::table_ops::apply_style_cell(self, xml, edit),
            DocEdit::SetTableProps { .. } => crate::table_ops::apply_table_props(self, xml, edit),
            DocEdit::TableMergeCells {
                table_path,
                start_row,
                start_col,
                end_row,
                end_col,
            } => crate::table_ops::apply_merge_cells(
                self, xml, table_path, *start_row, *start_col, *end_row, *end_col,
            ),
            DocEdit::TableSplitCell {
                table_path,
                row,
                col,
            } => crate::table_ops::apply_split_cell(self, xml, table_path, *row, *col),
            DocEdit::SetTableLayout {
                table_path,
                width,
                col_widths_dxa,
            } => crate::table_ops::apply_table_layout(
                self,
                xml,
                table_path,
                *width,
                col_widths_dxa.as_deref(),
            ),
            DocEdit::SetTableRowProps {
                table_path,
                row,
                cant_split,
                tbl_header,
                height,
            } => crate::table_ops::apply_row_props(
                self,
                xml,
                table_path,
                *row,
                *cant_split,
                *tbl_header,
                height.as_ref(),
            ),
            DocEdit::AcceptRevision { .. }
            | DocEdit::RejectRevision { .. }
            | DocEdit::AcceptAllRevisions
            | DocEdit::RejectAllRevisions => {
                let out = match edit {
                    DocEdit::AcceptRevision { id } => {
                        crate::revisions::apply_accept_revision(self, xml, id)
                    }
                    DocEdit::RejectRevision { id } => {
                        crate::revisions::apply_reject_revision(self, xml, id)
                    }
                    DocEdit::AcceptAllRevisions => {
                        crate::revisions::apply_accept_all_revisions(self, xml)
                    }
                    _ => crate::revisions::apply_reject_all_revisions(self, xml),
                }?;
                // content that went with a resolved revision may have been an image's last use
                let after = crate::orphan_gc::collect_rel_ids(&out, self.main)?;
                let before = crate::orphan_gc::collect_rel_ids(xml, self.main)?;
                for rel_id in before.difference(&after) {
                    self.detached.push(crate::orphan_gc::DetachedCandidate {
                        source_part: self.main.to_string(),
                        rel_id: rel_id.clone(),
                    });
                }
                Ok(out)
            }
            DocEdit::AddBookmark {
                name,
                start_path,
                start_char,
                end_path,
                end_char,
            } => crate::fields::add_bookmark(
                self,
                xml,
                name,
                start_path,
                *start_char,
                end_path.as_deref(),
                *end_char,
            ),
            DocEdit::DeleteBookmark { name } => crate::fields::delete_bookmark(self, xml, name),
            DocEdit::InsertField {
                path,
                at_char,
                instruction,
                cached_result,
            } => crate::fields::insert_field(
                self,
                xml,
                path,
                *at_char,
                instruction,
                cached_result.as_deref(),
            ),
            DocEdit::AddComment {
                start_path,
                start_char,
                end_path,
                end_char,
                text,
            } => crate::comments::apply_add_comment(
                self,
                xml,
                start_path,
                *start_char,
                end_path.as_deref(),
                *end_char,
                text,
            ),
            DocEdit::ReplyComment { parent_id, text } => {
                crate::comments::apply_reply_comment(self, xml, parent_id, text)
            }
            DocEdit::ResolveComment { id, resolved } => {
                crate::comments::apply_resolve_comment(self, xml, id, *resolved)
            }
            DocEdit::DeleteComment { id } => crate::comments::apply_delete_comment(self, xml, id),
            DocEdit::EditComment { id, text } => {
                crate::comments::apply_edit_comment(self, id, text)?;
                Ok(xml.to_string())
            }
            DocEdit::SetCoreProperties(props) => {
                crate::core_props::apply_set_core_properties(self, props)?;
                Ok(xml.to_string())
            }
            DocEdit::SetTrackRevisions { enabled } => {
                crate::protection::apply_set_track_revisions(self, *enabled)?;
                Ok(xml.to_string())
            }
            DocEdit::SetDocumentProtection { protection } => {
                crate::protection::apply_set_protection(self, protection.as_ref())?;
                Ok(xml.to_string())
            }
            DocEdit::ResizeImage {
                path,
                drawing_index,
                width_emu,
                height_emu,
            } => {
                let path = canonical(path)?;
                let found = scan(xml, &self.part, self.root, Some(&path))?;
                let block = &found.blocks[found.index(&path)?];
                crate::sdt::guard_block_edit(xml, &self.part, self.root, &path, &block.span)?;
                let para = found.para.ok_or(DocxError::TargetNotFound(path.clone()))?;
                let Some(drawing) = para.drawings.get(*drawing_index) else {
                    return invalid(format!(
                        "{path}: drawing {drawing_index} of {} does not exist",
                        para.drawings.len()
                    ));
                };
                let patched =
                    resize_drawing_xml(&xml[drawing.clone()], &self.part, *width_emu, *height_emu)?;
                Ok(splice(xml, vec![(drawing.clone(), patched)]))
            }
            DocEdit::InsertSectionBreak {
                after_path,
                break_type,
            } => crate::page_setup::insert_break(self, xml, after_path, *break_type),
            DocEdit::DeleteSectionBreak { section_index } => {
                crate::page_setup::delete_break(self, xml, *section_index)
            }
            DocEdit::SetPageDecorations {
                section_index,
                page_borders,
                page_background,
                vertical_align,
                line_numbering,
            } => crate::page_setup::set_decorations(
                self,
                xml,
                *section_index,
                page_borders,
                page_background,
                vertical_align,
                line_numbering,
            ),
            DocEdit::SetPageSetup {
                section_index,
                width_twips,
                height_twips,
                landscape,
                margin_top_twips,
                margin_bottom_twips,
                margin_left_twips,
                margin_right_twips,
                margin_header_twips,
                margin_footer_twips,
                margin_gutter_twips,
                different_first_page,
                page_num_start,
                page_num_fmt,
            } => crate::page_setup::apply_set_page_setup(
                self,
                xml,
                crate::page_setup::SetPageSetupArgs {
                    section_index: *section_index,
                    width_twips: *width_twips,
                    height_twips: *height_twips,
                    landscape: *landscape,
                    margin_top_twips: *margin_top_twips,
                    margin_bottom_twips: *margin_bottom_twips,
                    margin_left_twips: *margin_left_twips,
                    margin_right_twips: *margin_right_twips,
                    margin_header_twips: *margin_header_twips,
                    margin_footer_twips: *margin_footer_twips,
                    margin_gutter_twips: *margin_gutter_twips,
                    different_first_page: *different_first_page,
                    page_num_start,
                    page_num_fmt,
                },
            ),
            DocEdit::SetHeaderFooter {
                section_index,
                kind,
                slot,
                action,
            } => crate::headers_footers::apply_set_header_footer(
                self,
                xml,
                *section_index,
                *kind,
                *slot,
                action,
            ),
            DocEdit::AddNote {
                kind,
                path,
                at_char,
                text,
            } => crate::notes::apply_add_note(self, xml, *kind, path, *at_char, text),
            DocEdit::EditNote { kind, id, text } => {
                crate::notes::apply_edit_note(self, xml, *kind, *id, text)
            }
            DocEdit::DeleteNote { kind, id } => {
                crate::notes::apply_delete_note(self, xml, *kind, *id)
            }
            DocEdit::SetSdtValue { selector, value } => {
                crate::sdt::apply_set_sdt_value(self, xml, selector, value)
            }
            DocEdit::DeleteSdt {
                selector,
                keep_content,
            } => crate::sdt::apply_delete_sdt(self, xml, selector, *keep_content),
            DocEdit::SetWatermark {
                section_index,
                action,
            } => crate::watermark::apply_set_watermark(self, xml, *section_index, action),
            DocEdit::SetSectionColumns {
                section_index,
                columns,
            } => crate::page_setup::apply_set_section_columns(self, xml, *section_index, columns),
            DocEdit::InsertTextbox { .. } => crate::floating::apply_insert_textbox(self, xml, edit),
            DocEdit::DeleteTextbox { target } => {
                crate::floating::apply_delete_textbox(self, xml, target)
            }
            DocEdit::DeleteEquation { target } => {
                crate::math::apply_delete_equation(self, xml, target)
            }
            DocEdit::SetTextboxText { target, paragraphs } => {
                crate::floating::apply_set_textbox_text(self, xml, target, paragraphs)
            }
            DocEdit::UpdateChart {
                target,
                title,
                categories,
                series,
                embedded_xlsx_bytes,
            } => crate::charts::apply_update_chart(
                self,
                xml,
                target,
                title.as_deref(),
                categories.as_deref(),
                series.as_deref(),
                embedded_xlsx_bytes.as_deref(),
            ),
            DocEdit::InsertChart {
                target,
                position,
                spec,
            } => crate::chart_insert::apply(self, xml, target, *position, spec),
            DocEdit::DeleteChart { target } => crate::charts::apply_delete_chart(self, xml, target),
            DocEdit::InsertEquation {
                path,
                latex,
                display,
            } => crate::math::apply_insert_equation(self, xml, path, latex, *display),
            DocEdit::SetEquation { target, latex } => {
                crate::math::apply_set_equation(self, xml, target, latex)
            }
            DocEdit::InsertToc {
                after_path,
                min_level,
                max_level,
                use_hyperlinks,
            } => {
                let levels = (*min_level, *max_level);
                let field = crate::toc::field_paragraph(self.main, xml, levels, *use_hyperlinks)?;
                let found = scan(xml, &self.part, self.root, None)?;
                let insert = self.insertion(xml, &found, after_path, true)?;
                self.outcome.created_paths.push(insert.created_path.clone());
                let open = format!("<w:p{}>", self.new_para_id(xml)?);
                Ok(insert.splice(xml, field.replacen("<w:p>", &open, 1)))
            }
            DocEdit::InsertSdt {
                after_path,
                in_paragraph,
                at_char,
                kind,
                alias,
                tag,
                placeholder,
                lock,
                value,
            } => {
                let id = crate::sdt::next_id(xml, self.main)?;
                // SetSdtValue refuses a content-locked control: the lock goes in after the value
                let early = match value {
                    Some(_) => SdtLock::Unlocked,
                    None => *lock,
                };
                let (alias, tag, prompt) =
                    (alias.as_deref(), tag.as_deref(), placeholder.as_deref());
                let sdt =
                    crate::sdt::control_xml(id, kind, alias, tag, prompt, early, value.is_none());
                let found = scan(xml, &self.part, self.root, None)?;
                let edits = match in_paragraph {
                    Some(path) => {
                        let block = &found.blocks[found.index(&canonical(path)?)?];
                        if !block.para {
                            return invalid(format!("{path} is not a paragraph"));
                        }
                        crate::comments::splice_at_char_outside_fields(
                            xml,
                            self.main,
                            &block.path,
                            &block.span,
                            block.fld.0,
                            *at_char,
                            &sdt,
                            self.byte_offset(0),
                        )?
                    }
                    None => {
                        let insert = self.insertion(xml, &found, after_path, true)?;
                        let para = format!("<w:p{}>{sdt}</w:p>", self.new_para_id(xml)?);
                        vec![(
                            insert.span,
                            format!("{}{para}{}", insert.wrap_open, insert.wrap_close),
                        )]
                    }
                };
                let mut out = splice(xml, edits);
                if let Some(value) = value {
                    out = crate::sdt::apply_set_sdt_value(self, &out, &format!("id:{id}"), value)?;
                    let id_tag = format!(r#"<w:id w:val="{id}"/>"#);
                    let locked = format!("{id_tag}{}", crate::sdt::lock_xml(*lock));
                    out = out.replacen(&id_tag, &locked, 1);
                }
                let controls = crate::sdt::controls(&out, self.main)?;
                let made = controls.into_iter().find(|c| c.id == Some(id.to_string()));
                self.outcome.created_paths.extend(made.map(|c| c.target));
                Ok(out)
            }
        }
    }

    /// Where a new block goes (`None`: the start of the body, else right after `after_path`), the
    /// path it gets, and whether it becomes the last block of a table cell.
    fn insertion(
        &self,
        xml: &str,
        found: &Scan,
        after_path: &Option<String>,
        para: bool,
    ) -> Result<Insertion, DocxError> {
        let kind = if para { "p" } else { "tbl" };
        let Some(path) = after_path else {
            let root = self.root.prefix();
            let (at, tag) = found
                .container
                .as_ref()
                .ok_or_else(|| DocxError::TargetNotFound(root.into()))?;
            let (span, wrap_open, wrap_close) = match tag {
                Some(tag) => (at - 2..*at, ">".into(), format!("</{tag}>")),
                None => (*at..*at, String::new(), String::new()),
            };
            return Ok(Insertion {
                span,
                wrap_open,
                wrap_close,
                created_path: format!("{root}/{kind}[1]"),
                ends_cell: false,
            });
        };
        let i = found.index(&canonical(path)?)?;
        let after = &found.blocks[i];
        crate::sdt::guard_block_edit(xml, &self.part, self.root, &after.path, &after.span)?;
        if after.fld.1 > 0 {
            let at = after.span.end;
            return Err(self.crossing(&after.path, String::new(), at, "<w:fldChar>"));
        }
        let parent = after.parent();
        let sibling = |b: &&Block| b.para == para && b.parent() == parent;
        let earlier = found.blocks[..=i].iter().filter(sibling).count();
        let follows = |b: &Block| b.parent() == parent && b.span.start >= after.span.end;
        let last = !found.blocks[i + 1..].iter().any(follows);
        Ok(Insertion {
            span: after.span.end..after.span.end,
            wrap_open: String::new(),
            wrap_close: String::new(),
            created_path: format!("{parent}/{kind}[{}]", earlier + 1),
            ends_cell: last && parent != self.root.prefix(),
        })
    }

    /// Cuts the table at `path` out; a body or cell it leaves without a paragraph gets an empty one.
    pub(crate) fn remove_table(&mut self, xml: &str, path: &str) -> Result<String, DocxError> {
        let found = scan(xml, &self.part, self.root, None)?;
        let i = found.index(path)?;
        let block = &found.blocks[i];
        let sole = crate::sdt::guard_block_edit(xml, &self.part, self.root, path, &block.span)?;
        let filler = match found.siblings(i) {
            _ if sole => "<w:p/>",
            (None, None) => "<w:p/>",
            _ => "",
        };
        let span = found.blocks[i].span.clone();
        crate::orphan_gc::record_span(self, xml, &span)?;
        Ok(splice(xml, vec![(span, filler.to_string())]))
    }

    fn image_run(
        &mut self,
        bytes: &[u8],
        extension: &str,
        width: Option<u64>,
        height: Option<u64>,
        alt_name: Option<&str>,
    ) -> Result<String, DocxError> {
        let ext = extension.trim_start_matches('.').to_ascii_lowercase();
        let (w, h, mime) = image_size(bytes, &ext)?;
        let (cx, cy) = image_extent(w, h, width, height)?;
        let id = self.alloc_docpr_id()?;
        let (n, rel_id) = self.add_media(bytes, &ext, mime)?;
        let default = format!("image{n}");
        let drawing = inline_drawing_xml(id, &rel_id, cx, cy, alt_name.unwrap_or(&default));
        Ok(format!("<w:r>{drawing}</w:r>"))
    }

    fn replace_image(
        &mut self,
        xml: &str,
        drawing: &Range<usize>,
        bytes: &[u8],
        extension: &str,
        alt_name: Option<&str>,
    ) -> Result<String, DocxError> {
        use quick_xml::name::{Namespace, ResolveResult::Bound};

        // Read from the story root to inherit all namespace bindings at the drawing.
        // Raw attribute values from this slice reader borrow their exact bytes from xml.
        let mut reader = xml_reader(xml);
        let mut edits = Vec::new();
        let mut alt = alt_name.map(escape);
        while (reader.buffer_position() as usize) < drawing.end {
            let start = reader.buffer_position() as usize;
            let (ns, event) = reader
                .read_resolved_event()
                .map_err(|e| xml_err(&self.part, e))?;
            let (Event::Start(e) | Event::Empty(e)) = event else {
                continue;
            };
            if start < drawing.start {
                continue;
            }
            let local = e.local_name();
            let Bound(Namespace(uri)) = ns else { continue };
            if uri == WP && local.as_ref() == "docPr" {
                if let Some(name) = alt.take() {
                    let mut missing = String::new();
                    for key in ["name", "descr"] {
                        if let Some(a) = e.attributes().flatten().find(|a| a.key.as_ref() == key) {
                            edits.push((
                                xml.substr_range(&a.value).unwrap().into(),
                                name.to_string(),
                            ));
                        } else {
                            missing.push_str(&format!(r#" {key}="{name}""#));
                        }
                    }
                    if !missing.is_empty() {
                        let at = start + 1 + e.name().as_ref().len();
                        edits.push((at..at, missing));
                    }
                }
            } else if uri == DRAWING_MAIN && local.as_ref() == "blip" {
                for a in e.attributes().flatten() {
                    let (ns, key) = reader.resolver().resolve_attribute(a.key);
                    if ns != Bound(Namespace(REL)) || key.as_ref() != "embed" {
                        continue;
                    }
                    let old = a
                        .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                        .map_err(|e| xml_err(&self.part, e))?;
                    let ext = extension.trim_start_matches('.').to_ascii_lowercase();
                    let (_, _, mime) = image_size(bytes, &ext)?;
                    self.detached.push(crate::orphan_gc::DetachedCandidate {
                        source_part: self.part.clone(),
                        rel_id: old.into_owned(),
                    });
                    let (_, rel_id) = self.add_media(bytes, &ext, mime)?;
                    edits.push((xml.substr_range(&a.value).unwrap().into(), rel_id));
                    return Ok(splice(xml, edits));
                }
            }
        }
        invalid("drawing contains no embedded image".into())
    }

    /// Queues the image part with its relationship and content type; returns the `N` of
    /// `media/imageN.ext` and the relationship id.
    fn add_media(
        &mut self,
        bytes: &[u8],
        ext: &str,
        mime: &str,
    ) -> Result<(usize, String), DocxError> {
        let dir = self.main_dir();
        let media = |n: usize| format!("{dir}media/image{n}.{ext}");
        let n = (1..)
            .find(|n| !self.has_part_pending(&media(*n)))
            .unwrap_or_default();
        let part = media(n);
        let target =
            if self.part.rsplit_once('/').map(|x| x.0) == self.main.rsplit_once('/').map(|x| x.0) {
                format!("media/image{n}.{ext}")
            } else {
                format!("/{part}")
            };
        let rel_id = self.add_rel(&format!("{REL}/image"), &target, false)?;
        self.ensure_default_ct(ext, mime, Some(&part))?;
        self.stage_part(part, bytes.to_vec());
        Ok((n, rel_id))
    }

    /// Refuses a run that names a character style the document, as the batch left it, lacks.
    fn check_char_styles(&self, runs: &[StyledRunInput]) -> Result<(), DocxError> {
        let named = runs.iter().filter_map(|r| r.char_style.as_deref());
        match named.into_iter().find(|id| !self.styles.has_char(id)) {
            Some(id) => invalid(format!("character style {id:?} is not in this document")),
            None => Ok(()),
        }
    }

    fn set_paragraph(
        &mut self,
        xml: &str,
        path: &str,
        p: &Para,
        runs: &[StyledRunInput],
        ppr: &[(&str, String)],
        preserve: bool,
    ) -> Result<String, DocxError> {
        self.check_char_styles(runs)?;
        let base = self.styles.para_props(p.style.as_deref());
        let mut new: Vec<(char, usize)> = Vec::new();
        for (r, run) in runs.iter().enumerate() {
            new.extend(run.text.replace("\r\n", "\n").chars().map(|c| (c, r)));
        }
        let (old, n) = (&p.old, p.old.len());
        let editable = |k: usize| k < n && p.units[p.unit_of[k]].run.is_some();
        let crossing = |k: usize| {
            let unit = &p.units[p.unit_of[k]];
            let token = old[unit.chars.clone()].iter().collect();
            self.crossing(path, token, unit.raw.start, &unit.why)
        };

        // What happens to every old character, and where each stretch of new text goes: before
        // an old character (a replacement lands where the replaced text was) or after one.
        let mut keep = vec![None; n];
        let (mut before, mut after) = (vec![0..0; n + 1], vec![0..0; n]);
        let (mut i0, mut j0) = (0, 0);
        let pairs = diff(old, &new, |k| !editable(k));
        for (i, j) in pairs.into_iter().chain([(n, new.len())]) {
            if let Some(k) = (i0..i).find(|k| !editable(*k)) {
                return Err(crossing(k));
            }
            if j0 < j {
                if i0 < i || i0 == 0 || (!editable(i0 - 1) && editable(i0)) {
                    before[i0] = j0..j;
                } else if !editable(i0 - 1) && i0 < n && p.unit_of[i0] == p.unit_of[i0 - 1] {
                    return Err(crossing(i0));
                } else {
                    after[i0 - 1] = j0..j;
                }
            }
            if i < n {
                keep[i] = Some(j);
            }
            (i0, j0) = (i + 1, j + 1);
        }

        let (mut head, _) = p.tags(xml);
        head.push_str(&self.ppr_tracked(xml, p, ppr)?);

        let tracked = p.revised || self.track_all;
        // how each run looks now: direct formatting, its character style, then the paragraph
        let look = |u: &Unit| Some(self.styles.run_props(&u.run.as_ref()?.props, &base));
        let looks: Vec<Option<RunProps>> = p.units.iter().map(look).collect();
        let mut emit = Emit::new(self, xml, p, head);
        let link_for = |orig: Option<usize>, target: Option<&str>| -> Option<LinkOut> {
            let url = target?;
            if let Some(k) = orig {
                if p.links[k].1.as_deref() == Some(url) {
                    return Some(LinkOut::Orig(k));
                }
            }
            Some(LinkOut::New(url.to_string()))
        };
        // New text takes the `<w:rPr>` of the run it lands in when it asks for that run's look.
        type Host<'h> = Option<(&'h dyn Fn(usize) -> Option<String>, Option<usize>, &'h str)>;
        let insert = |emit: &mut Emit, range: &Range<usize>, host: Host| -> Result<(), DocxError> {
            for &(c, r) in &new[range.clone()] {
                let hosted = host.and_then(|h| Some((h.0(r)?, h.2)));
                let (rpr, open) = hosted
                    .unwrap_or_else(|| (new_rpr(&emit.batch.styles, &runs[r], &base), "<w:r>"));
                let orig_link = host.and_then(|h| h.1);
                let link = if p.edit_hyperlinks {
                    link_for(orig_link, runs[r].hyperlink.as_deref())
                } else {
                    None
                };
                emit.put(
                    if tracked { Mode::Ins } else { Mode::Text },
                    link,
                    None,
                    (open, &rpr),
                    None,
                    c,
                )?;
            }
            Ok(())
        };
        for (unit, now) in p.units.iter().zip(looks) {
            let orig_link = unit.link.map(LinkOut::Orig);
            let orig_url = unit.link.and_then(|k| p.links[k].1.as_deref());
            let (first, last) = (unit.chars.start, unit.chars.end.wrapping_sub(1));
            let (Some(run), Some(now)) = (&unit.run, now) else {
                if !unit.chars.is_empty() {
                    insert(&mut emit, &before[first], None)?;
                }
                emit.raw(orig_link, unit.ins, &xml[unit.raw.clone()])?;
                if !unit.chars.is_empty() {
                    insert(&mut emit, &after[last], None)?;
                }
                continue;
            };
            let raw_rpr = &xml[run.rpr.clone()];
            // Text inside an existing `<w:ins>` is read without its formatting, so with
            // `preserve` its look is never taken to have changed (unless its hyperlink target changed).
            let same_link =
                |r: usize| !p.edit_hyperlinks || orig_url == runs[r].hyperlink.as_deref();
            let same_look = |r: usize| {
                preserve && same_link(r) && (unit.ins.is_some() || !differs(&now, &runs[r]))
            };
            let restyled = |j: usize| !same_look(new[j].1);
            let untouched = |k: usize| {
                keep[k].is_some_and(|j| !restyled(j)) && before[k].is_empty() && after[k].is_empty()
            };
            if unit.chars.clone().all(untouched) {
                emit.raw(orig_link, unit.ins, &xml[unit.raw.clone()])?;
                continue;
            }
            let (live_rpr, _) = split_change(xml, run.rpr.clone());
            // what the run's direct formatting is written against: its character style, if any
            let char_base = emit.batch.styles.char_base(&run.props, &base);
            // the same two for an input run that gives this run another character style
            let restyled_look = |r: &StyledRunInput| {
                let other = |id: &&String| run.props.char_style.as_ref() != Some(*id);
                let mut direct = run.props.clone();
                direct.char_style = Some(r.char_style.as_ref().filter(other)?.clone());
                let styles = &emit.batch.styles;
                Some((
                    styles.run_props(&direct, &base),
                    styles.char_base(&direct, &base),
                ))
            };
            let restyled_look: Vec<_> = runs.iter().map(restyled_look).collect();
            let restyle = |live: &str, r: usize, exact: bool| match &restyled_look[r] {
                Some((now, char_base)) => restyle_rpr(live, &runs[r], now, char_base, exact),
                None => restyle_rpr(live, &runs[r], &now, &char_base, exact),
            };
            // the run's own properties for new text that asks for its look: as written with
            // `preserve`, else as the text it keeps gets them
            let hosted = |r: usize| {
                if same_look(r) {
                    return Some(live_rpr.clone());
                }
                let fits = !preserve && same_link(r) && !differs(&now, &runs[r]);
                fits.then(|| restyle(&live_rpr, r, true))
            };
            let (open, joined) = emit.run_tags(run, unit.ins)?;
            let host: Host = Some((&hosted, unit.link, &joined));
            for piece in &run.pieces {
                let (k, raw) = match piece {
                    Piece::Raw(raw) => {
                        let rpr = emit.unique(raw_rpr)?;
                        let raw = whole_run(open, &(rpr + &xml[raw.clone()]));
                        emit.raw(orig_link.clone(), unit.ins, &raw)?;
                        continue;
                    }
                    Piece::Ch(k, raw) => (*k, raw),
                };
                insert(&mut emit, &before[k], host)?;
                match keep[k] {
                    Some(j) if restyled(j) => {
                        let r_idx = new[j].1;
                        let (live, change) = split_change(xml, run.rpr.clone());
                        let rpr = restyle(&live, r_idx, !preserve);
                        let link = if p.edit_hyperlinks {
                            link_for(unit.link, runs[r_idx].hyperlink.as_deref())
                        } else {
                            orig_link.clone()
                        };
                        // a tracked restyle of text that was already there records its old look
                        let prev = match change {
                            _ if !tracked || unit.ins.is_some() => None,
                            None if live == rpr => None,
                            None => Some(PrevRpr::Fresh(live)),
                            Some(change) => Some(PrevRpr::Record(change)),
                        };
                        emit.put(Mode::Text, link, unit.ins, (open, &rpr), prev, old[k])?;
                    }
                    Some(_) if !raw.is_empty() => {
                        let rpr = emit.unique(raw_rpr)?;
                        let raw = whole_run(open, &(rpr + &xml[raw.clone()]));
                        emit.raw(orig_link.clone(), unit.ins, &raw)?;
                    }
                    Some(_) => {
                        let link = orig_link.clone();
                        emit.put(Mode::Text, link, unit.ins, (open, raw_rpr), None, old[k])?
                    }
                    None if tracked => {
                        let link = orig_link.clone();
                        emit.put(Mode::Del, link, unit.ins, (open, raw_rpr), None, old[k])?
                    }
                    None => {}
                }
                insert(&mut emit, &after[k], host)?;
            }
        }
        if n == 0 {
            insert(&mut emit, &before[0], None)?;
        }
        emit.finish()
    }
}

// ---- tables ----

/// Width of the text area of an A4 page with 2.54 cm margins.
pub(crate) const PAGE_DXA: u32 = 9026;

/// `<w:tcPr>` children that belong to one cell's position or history, not to its look.
pub(crate) const NOT_CLONED: [&str; 7] = [
    "cnfStyle",
    "vMerge",
    "hMerge",
    "cellIns",
    "cellDel",
    "cellMerge",
    "tcPrChange",
];

#[derive(Default)]
struct Cell {
    span: Range<usize>,
    /// direct children of `<w:tcPr>`
    props: Vec<(String, Range<usize>)>,
    grid_span: usize,
    /// `Some(true)` starts a vertical merge, `Some(false)` continues one
    v_merge: Option<bool>,
}

impl Cell {
    /// A `<w:tcPr>` with this cell's look (width, span, borders, shading, ...) for a new cell.
    fn props_xml(&self, xml: &str) -> String {
        let kept = self.props.iter().filter(|p| !NOT_CLONED.contains(&&*p.0));
        let kept: String = kept.map(|p| &xml[p.1.clone()]).collect();
        if kept.is_empty() {
            return String::new();
        }
        format!("<w:tcPr>{kept}</w:tcPr>")
    }
}

#[derive(Default)]
struct Row {
    span: Range<usize>,
    grid_before: usize,
    /// raw `<w:gridBefore>`, `<w:gridAfter>`, `<w:wBefore>` and `<w:wAfter>`
    skips: Vec<Range<usize>>,
    cells: Vec<Cell>,
}

impl Row {
    /// The grid columns in which a cell of this row continues a vertical merge.
    fn continued(&self) -> Vec<usize> {
        let (mut col, mut found) = (self.grid_before, Vec::new());
        for cell in &self.cells {
            if cell.v_merge == Some(false) {
                found.push(col);
            }
            col += cell.grid_span;
        }
        found
    }
}

/// The direct rows and cells of one table, for the row edits; [`crate::table_ops`] scans the
/// grid for everything else.
#[derive(Default)]
struct Table {
    /// start of the `<w:tbl>` start tag
    start: usize,
    rows: Vec<Row>,
}

impl Table {
    /// Takes an element that starts inside the table; `at` names its ancestors below the table.
    fn start(&mut self, at: &[&str], name: &str, e: &BytesStart, span: Range<usize>) {
        let number = || attr(e, "val").and_then(|v| v.parse::<usize>().ok());
        if let ([], "tr") = (at, name) {
            self.rows.push(Row {
                span: span.clone(),
                ..Row::default()
            });
        }
        let Some(row) = self.rows.last_mut() else {
            return;
        };
        match (at, name) {
            (["tr"], "tc") => row.cells.push(Cell {
                span: span.clone(),
                grid_span: 1,
                ..Cell::default()
            }),
            (["tr", "trPr"], "gridBefore") => row.grid_before = number().unwrap_or(0),
            _ => {}
        }
        if let (["tr", "trPr"], "gridBefore" | "gridAfter" | "wBefore" | "wAfter") = (at, name) {
            row.skips.push(span.clone());
        }
        let Some(cell) = row.cells.last_mut() else {
            return;
        };
        if let (["tr", "tc", "tcPr"], _) = (at, name) {
            match name {
                "gridSpan" => cell.grid_span = number().unwrap_or(1).max(1),
                "vMerge" => cell.v_merge = Some(attr(e, "val").as_deref() == Some("restart")),
                _ => {}
            }
            cell.props.push((name.to_string(), span));
        }
    }

    /// Takes the end of an element [`Table::start`] saw.
    fn end(&mut self, at: &[&str], name: &str, end: usize) {
        let Some(row) = self.rows.last_mut() else {
            return;
        };
        if (at, name) == (&[][..], "tr") {
            row.span.end = end;
        }
        let Some(cell) = row.cells.last_mut() else {
            return;
        };
        match (at, name) {
            (["tr"], "tc") => cell.span.end = end,
            (["tr", "tc", "tcPr"], _) => {
                if let Some(prop) = cell.props.last_mut() {
                    prop.1.end = end;
                }
            }
            _ => {}
        }
    }
}

/// Reads the table at `path`: its own rows, cells and their properties, never a nested table's.
fn scan_table(xml: &str, part: &str, root: EditRoot, path: &str) -> Result<Table, DocxError> {
    let (mut reader, mut tracker) = (xml_reader(xml), root.tracker());
    let (mut table, mut done) = (None::<(Table, usize)>, None);
    let mut names: Vec<String> = Vec::new();
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let span = start..reader.buffer_position() as usize;
        let closes = match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let name = if ns == Ns::W { local.as_ref() } else { "" };
                if tracker.depth == 0 {
                    root.validate(ns, e, part)?;
                }
                let mark = tracker.open(ns, local.as_ref());
                if let Some((table, _)) = table.as_mut() {
                    let at: Vec<&str> = names.iter().map(String::as_str).collect();
                    table.start(&at, name, e, span.clone());
                    names.push(name.to_string());
                } else if matches!(mark, Mark::Table(found) if found == path) {
                    if root != EditRoot::Body {
                        crate::sdt::guard_block_edit(xml, part, root, path, &span)?;
                    }
                    table = Some((
                        Table {
                            start: span.start,
                            ..Table::default()
                        },
                        tracker.depth,
                    ));
                }
                matches!(event, Event::Empty(_))
            }
            Event::End(_) => true,
            Event::Eof => break,
            _ => false,
        };
        if closes {
            if table.as_ref().is_some_and(|t| t.1 == tracker.depth) {
                done = table.take().map(|t| t.0);
            } else if let (Some((table, _)), Some(name)) = (table.as_mut(), names.pop()) {
                let at: Vec<&str> = names.iter().map(String::as_str).collect();
                table.end(&at, &name, span.end);
            }
            tracker.close();
        }
    }
    done.ok_or_else(|| DocxError::TargetNotFound(path.to_string()))
}

/// `n` column widths that add up to `total`; the last column takes the remainder.
pub(crate) fn widths(total: u32, n: usize) -> Vec<u32> {
    let count = u32::try_from(n).unwrap_or(u32::MAX).max(1);
    let each = (total / count).max(1);
    let mut widths = vec![each; n];
    if let Some(last) = widths.last_mut() {
        *last = total.saturating_sub(each.saturating_mul(count - 1)).max(1);
    }
    widths
}

pub(crate) fn grid_xml(widths: &[u32]) -> String {
    let col = |w: &u32| format!(r#"<w:gridCol w:w="{w}"/>"#);
    let cols: String = widths.iter().map(col).collect();
    format!("<w:tblGrid>{cols}</w:tblGrid>")
}

fn tcw(width: u32) -> String {
    format!(r#"<w:tcW w:w="{width}" w:type="dxa"/>"#)
}

/// `<w:tc>` holding one paragraph with `text` (`\t` as `<w:tab/>`, `\n` as `<w:br/>`), inside the
/// `<w:ins>` start tag `ins` when the text is a tracked insertion.
fn cell_xml(tcpr: &str, text: &str, ins: Option<&str>) -> String {
    let text = text.replace("\r\n", "\n");
    if text.is_empty() {
        return format!("<w:tc>{tcpr}<w:p/></w:tc>");
    }
    let run = run_xml("", &text, "t");
    let run = match ins {
        Some(open) => format!("{open}{run}</w:ins>"),
        None => run,
    };
    format!("<w:tc>{tcpr}<w:p>{run}</w:p></w:tc>")
}

// ---- images ----

pub(crate) const CONTENT_TYPES: &str = "[Content_Types].xml";
const RELS_TYPE: &str = "application/vnd.openxmlformats-package.relationships+xml";
const EMPTY_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>"#;
pub(crate) const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub(crate) const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";
pub(crate) const WP: &str =
    "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
pub(crate) const DRAWING_MAIN: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

pub(crate) fn inline_drawing_xml(id: u64, rel_id: &str, cx: u64, cy: u64, name: &str) -> String {
    let name = escape(name);
    format!(
        r#"<w:drawing><wp:inline xmlns:wp="{WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{id}" name="{name}" descr="{name}"/><a:graphic xmlns:a="{DRAWING_MAIN}"><a:graphicData uri="{DML}/picture"><pic:pic xmlns:pic="{DML}/picture"><pic:nvPicPr><pic:cNvPr id="0" name="{name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="{REL}" r:embed="{rel_id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#
    )
}

/// A BOM-preserving staged XML part (e.g. `word/settings.xml`) edited through [`Batch`].
pub(crate) struct StagedXml {
    pub(crate) part: String,
    pub(crate) bom: Vec<u8>,
    pub(crate) xml: String,
}

impl StagedXml {
    pub(crate) fn save(self, batch: &mut Batch<'_>) {
        let mut bytes = self.bom;
        bytes.extend_from_slice(self.xml.as_bytes());
        batch.stage_part(self.part, bytes);
    }
}

/// Surgically updates `<wp:extent>` (under `inline`/`anchor`) and `<pic:spPr><a:xfrm><a:ext>`
/// inside a single `<w:drawing>` slice without touching unrelated `<a:ext>` elements.
fn resize_drawing_xml(raw: &str, part: &str, cx: u64, cy: u64) -> Result<String, DocxError> {
    let mut reader = xml_reader(raw);
    let mut stack: Vec<String> = Vec::new();
    let mut edits: Vec<(Range<usize>, String)> = Vec::new();
    loop {
        let start = reader.buffer_position() as usize;
        let (_, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                let local = e.local_name().as_ref().to_string();
                let parent = stack.last().map(String::as_str);
                let grand = stack.len().checked_sub(2).map(|i| stack[i].as_str());
                let is_wp_extent = local == "extent" && matches!(parent, Some("inline" | "anchor"));
                let is_pic_ext = local == "ext" && parent == Some("xfrm") && grand == Some("spPr");
                if is_wp_extent || is_pic_ext {
                    edits.push((start..end, patch_cx_cy(&raw[start..end], cx, cy)));
                }
                if !empty {
                    stack.push(local);
                }
            }
            Event::End(_) => {
                stack.pop();
            }
            Event::Eof => break,
            _ => {}
        }
    }
    if edits.is_empty() {
        return invalid("drawing contains no resizable extent element".into());
    }
    Ok(splice(raw, edits))
}

/// Replaces `cx` and `cy` attribute values on an XML start/empty tag while preserving its prefix
/// and any other attributes.
fn patch_cx_cy(tag: &str, cx: u64, cy: u64) -> String {
    let mut out = replace_xml_attr(tag, "cx", &cx.to_string());
    out = replace_xml_attr(&out, "cy", &cy.to_string());
    out
}

/// `tag` with the value `val` for the attribute `name`: a qualified name, or a local name for the
/// first attribute that has it with any prefix.
pub(crate) fn replace_xml_attr(tag: &str, name: &str, val: &str) -> String {
    let bytes = tag.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        // Advance to whitespace preceding an attribute name
        if bytes[i].is_ascii_whitespace() {
            while i < bytes.len() && bytes[i].is_ascii_whitespace() {
                i += 1;
            }
            let name_start = i;
            while i < bytes.len()
                && !bytes[i].is_ascii_whitespace()
                && bytes[i] != b'='
                && bytes[i] != b'>'
                && bytes[i] != b'/'
            {
                i += 1;
            }
            let attr_name = &tag[name_start..i];
            let local = attr_name.rsplit_once(':').map_or(attr_name, |(_, l)| l);
            let mut j = i;
            while j < bytes.len() && bytes[j].is_ascii_whitespace() {
                j += 1;
            }
            if j < bytes.len() && bytes[j] == b'=' {
                j += 1;
                while j < bytes.len() && bytes[j].is_ascii_whitespace() {
                    j += 1;
                }
                if j < bytes.len() && (bytes[j] == b'"' || bytes[j] == b'\'') {
                    let quote = bytes[j];
                    let val_start = j + 1;
                    let mut val_end = val_start;
                    while val_end < bytes.len() && bytes[val_end] != quote {
                        val_end += 1;
                    }
                    if val_end < bytes.len() {
                        if local == name || attr_name == name {
                            let mut patched = String::with_capacity(tag.len() + val.len());
                            patched.push_str(&tag[..val_start]);
                            patched.push_str(val);
                            patched.push_str(&tag[val_end..]);
                            return patched;
                        }
                        i = val_end + 1;
                        continue;
                    }
                }
            }
        }
        i += 1;
    }
    let close = if tag.ends_with("/>") {
        tag.len() - 2
    } else {
        tag.len().saturating_sub(1)
    };
    format!(r#"{} {name}="{val}"{}"#, &tag[..close], &tag[close..])
}
const EMU_PER_PX: u64 = 9525;
/// Widest picture placed at its natural size (6.25 in).
const MAX_NATURAL_EMU: u64 = 5_715_000;

/// The size in EMU a picture of `w_px` x `h_px` is shown at: as asked, with a missing side
/// following the aspect ratio, or the 96 dpi natural size scaled down to fit the page width.
pub(crate) fn image_extent(
    w_px: u32,
    h_px: u32,
    width: Option<u64>,
    height: Option<u64>,
) -> Result<(u64, u64), DocxError> {
    if width == Some(0) || height == Some(0) {
        return invalid("an image width or height of 0 EMU".into());
    }
    let scale = |side: u64, num: u32, den: u32| {
        let scaled = u128::from(side) * u128::from(num) / u128::from(den);
        u64::try_from(scaled.max(1)).unwrap_or(u64::MAX)
    };
    let natural = (u64::from(w_px) * EMU_PER_PX, u64::from(h_px) * EMU_PER_PX);
    Ok(match (width, height) {
        (Some(w), Some(h)) => (w, h),
        (Some(w), None) => (w, scale(w, h_px, w_px)),
        (None, Some(h)) => (scale(h, w_px, h_px), h),
        (None, None) if natural.0 > MAX_NATURAL_EMU => {
            (MAX_NATURAL_EMU, scale(MAX_NATURAL_EMU, h_px, w_px))
        }
        (None, None) => natural,
    })
}

/// Pixel size and MIME type of an image, read from its header; `ext` (lowercase, no dot) has to
/// name the format the bytes are in.
pub(crate) fn image_size(bytes: &[u8], ext: &str) -> Result<(u32, u32, &'static str), DocxError> {
    let bad = |what: &str| DocxError::InvalidImage(format!(".{ext}: {what}"));
    let at = |range: Range<usize>| bytes.get(range).ok_or_else(|| bad("the header is cut off"));
    let be16 = |i: usize| at(i..i + 2).map(|b| u32::from(u16::from_be_bytes([b[0], b[1]])));
    let le16 = |i: usize| at(i..i + 2).map(|b| u32::from(u16::from_le_bytes([b[0], b[1]])));
    let le24 = |i: usize| at(i..i + 3).map(|b| u32::from_le_bytes([b[0], b[1], b[2], 0]));
    let be32 = |i: usize| at(i..i + 4).map(|b| u32::from_be_bytes([b[0], b[1], b[2], b[3]]));
    let le32 = |i: usize| at(i..i + 4).map(|b| i32::from_le_bytes([b[0], b[1], b[2], b[3]]));
    let wrong = || bad("the bytes are not in this format");
    let (width, height, mime) = match ext {
        "gif" => {
            if !matches!(at(0..6)?, b"GIF87a" | b"GIF89a") {
                return Err(wrong());
            }
            (le16(6)?, le16(8)?, "image/gif")
        }
        "png" => {
            if !bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
                return Err(wrong());
            }
            if at(12..16)? != b"IHDR" {
                return Err(bad("no IHDR chunk"));
            }
            (be32(16)?, be32(20)?, "image/png")
        }
        "jpg" | "jpeg" => {
            if !bytes.starts_with(b"\xFF\xD8") {
                return Err(wrong());
            }
            let mut pos = 2;
            loop {
                if at(pos..pos + 1)?[0] != 0xFF {
                    return Err(bad("no frame header before the image data"));
                }
                let marker = at(pos + 1..pos + 2)?[0];
                match marker {
                    // padding
                    0xFF => pos += 1,
                    // TEM, RSTn and SOI carry no length
                    0x01 | 0xD0..=0xD8 => pos += 2,
                    // SOFn, but not DHT, JPG or DAC: length, precision, height, width
                    0xC0..=0xCF if !matches!(marker, 0xC4 | 0xC8 | 0xCC) => {
                        break (be16(pos + 7)?, be16(pos + 5)?, "image/jpeg");
                    }
                    0xD9 | 0xDA => return Err(bad("no frame header before the image data")),
                    _ => {
                        let length = be16(pos + 2)? as usize;
                        if length < 2 {
                            return Err(bad("a segment length below 2"));
                        }
                        pos += 2 + length;
                    }
                }
            }
        }
        "bmp" => {
            if !bytes.starts_with(b"BM") {
                return Err(wrong());
            }
            match le32(14)? {
                12 => (le16(18)?, le16(20)?, "image/bmp"),
                // a negative height is a top-down bitmap; a negative width is nothing
                40.. => {
                    let width = u32::try_from(le32(18)?).unwrap_or(0);
                    (width, le32(22)?.unsigned_abs(), "image/bmp")
                }
                size => return Err(bad(&format!("unknown DIB header size {size}"))),
            }
        }
        "webp" => {
            if !bytes.starts_with(b"RIFF") || at(8..12)? != b"WEBP" {
                return Err(wrong());
            }
            let (width, height) = match at(12..16)? {
                b"VP8 " => {
                    if at(20..21)?[0] & 1 != 0 || at(23..26)? != b"\x9D\x01\x2A" {
                        return Err(bad("the VP8 data does not start with a key frame"));
                    }
                    (le16(26)? & 0x3FFF, le16(28)? & 0x3FFF)
                }
                b"VP8L" => {
                    if at(20..21)?[0] != 0x2F {
                        return Err(bad("no VP8L signature"));
                    }
                    let bits = le32(21)? as u32;
                    ((bits & 0x3FFF) + 1, ((bits >> 14) & 0x3FFF) + 1)
                }
                b"VP8X" => (le24(24)? + 1, le24(27)? + 1),
                _ => return Err(bad("unknown WebP chunk")),
            };
            (width, height, "image/webp")
        }
        _ => {
            return Err(DocxError::InvalidImage(format!(
                "extension {ext:?} is not png, jpg, jpeg, gif, bmp or webp"
            )))
        }
    };
    if width == 0 || height == 0 {
        return Err(bad(&format!("the image is {width} x {height} pixels")));
    }
    Ok((width, height, mime))
}
