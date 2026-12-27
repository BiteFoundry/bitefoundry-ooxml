//! Batch editing of existing SpreadsheetML parts using original byte offsets.
use crate::coords::{scan, Token};
use crate::reader::{self, ParsedSheet, RawCell, MAIN, REL, STRICT, STRICT_REL, XDA};
use crate::sort_filter::HiddenRowReasons;
use crate::types::*;
use crate::xml_util::{
    attr, attribute, elements, escape_xstring, prefix, splice, validate_xml10_str, xml_escape_text,
    Element,
};
use crate::{
    charts, deps, page_setup, review, rules, sort_filter,
    struct_edit::{rel_uri, strict, WorkingParts},
    styles, tables, XlsxWorkbook,
};
use bitefoundry_opc::{
    add_relationship, ensure_content_type_override, parse_relationships, rels_path_for,
    remove_content_type_override, remove_relationship_by_id, resolve_rel_target, OpcError,
    PackagePatch,
};
use quick_xml::events::Event;
use quick_xml::Reader;
use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;
use std::path::Path;

const CONTENT_TYPES: &str = "[Content_Types].xml";
/// Replay cell edits with their cache diff, or restore complete changed parts.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum BatchReplay {
    Edits {
        inverse_edits: Vec<XlsxEdit>,
        inverse_calc_diff: CalcDiff,
    },
    PartDelta {
        before: BTreeMap<String, Option<Vec<u8>>>,
        after: BTreeMap<String, Option<Vec<u8>>>,
        stripped_signatures: bool,
    },
    /// A large `PartDelta` with each part raw-deflated. Restore it with
    /// [`XlsxWorkbook::apply_compressed_part_delta`].
    CompressedPartDelta {
        before: BTreeMap<String, Option<Vec<u8>>>,
        after: BTreeMap<String, Option<Vec<u8>>>,
        stripped_signatures: bool,
    },
}

/// Raw replay bytes above which a part delta is kept deflated.
const COMPRESS_DELTA_BYTES: usize = 64 * 1024;

fn deflate_parts(
    parts: &BTreeMap<String, Option<Vec<u8>>>,
) -> Result<BTreeMap<String, Option<Vec<u8>>>, XlsxError> {
    use std::io::Write;
    let deflate = |bytes: &[u8]| {
        let mut e = flate2::write::DeflateEncoder::new(Vec::new(), flate2::Compression::fast());
        e.write_all(bytes)?;
        e.finish()
    };
    let packed = parts.iter().map(|(name, bytes)| {
        let packed = bytes.as_deref().map(deflate).transpose();
        Ok((name.clone(), packed.map_err(OpcError::from)?))
    });
    packed.collect()
}

#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[derive(Debug, Clone, PartialEq)]
pub struct AppliedBatch {
    pub outcome: EditOutcome,
    pub replay: BatchReplay,
}

/// The patch, the batch without its part delta, and the diff that was applied.
type Executed<'d> = (PackagePatch, AppliedBatch, Cow<'d, CalcDiff>);

struct CellBatch {
    outcome: EditOutcome,
    inverse_edits: Vec<XlsxEdit>,
    inverse_calc_diff: CalcDiff,
}

#[derive(Default)]
struct Write {
    edit: Option<usize>,
    clear_style: bool,
    /// A cleared style writes `s="0"` because the cell would otherwise inherit one.
    zero: bool,
    replace: bool,
    formula: Option<String>,
    value: Option<CellValue>,
    array: Option<CellRange>,
    dynamic: bool,
    restore: Option<Attributes>,
}

impl Write {
    /// Whether the cell gets a new formula or value rather than being emptied.
    fn fills(&self) -> bool {
        let value = self.value.as_ref().is_some_and(|v| *v != CellValue::Empty);
        self.replace && (self.formula.is_some() || value)
    }
}

type Writes = BTreeMap<CellCoord, Write>;
type Plan = BTreeMap<u32, Writes>;

/// The most blank cells one format or clear may write.
pub(crate) const MAX_FORMAT_CELLS: u64 = 100_000;

/// How an edit changes row or column styles.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Axis {
    Keep,
    /// Restyles only the rows or columns that already have a style.
    Existing,
    All,
    Remove,
}

impl Axis {
    fn cleared(full: bool) -> Self {
        if full {
            Self::Remove
        } else {
            Self::Keep
        }
    }

    fn apply(
        self,
        base: Option<u32>,
        target: &mut dyn FnMut(Option<u32>) -> Result<u32, XlsxError>,
    ) -> Result<Option<u32>, XlsxError> {
        Ok(match self {
            Self::Keep => base,
            Self::Existing => base.map(|b| target(Some(b))).transpose()?,
            Self::All => Some(target(base)?),
            Self::Remove => None,
        })
    }
}

/// Whether `range` spans whole rows and whole columns.
fn axes(range: CellRange) -> (bool, bool) {
    (
        range.start.col == 1 && range.end.col == CellCoord::MAX_COL,
        range.start.row == 1 && range.end.row == CellCoord::MAX_ROW,
    )
}

/// The style a blank at `at` inherits once a clear has removed the given axes.
fn inherited(d: &ParsedSheet, at: CellCoord, rows: Axis, cols: Axis) -> Option<u32> {
    let row = d
        .row_styles
        .get(&at.row)
        .copied()
        .filter(|_| rows != Axis::Remove);
    row.or_else(|| d.col_style(at.col).filter(|_| cols != Axis::Remove))
}

fn check_format_cells(count: u64) -> Result<(), XlsxError> {
    if count > MAX_FORMAT_CELLS {
        return Err(XlsxError::UnsupportedStructuralOp(format!(
            "the edit would write {count} cells; the limit is {MAX_FORMAT_CELLS}"
        )));
    }
    Ok(())
}

/// Columns `lo..=hi` that share one inherited style.
type Span = (u32, u32, Option<u32>);

/// Blank cells of `area` that must store `target(inherited style)` because the row and column
/// styles, after the given axis edits, would show something else. Counts before allocating.
fn blanks(
    d: &ParsedSheet,
    area: CellRange,
    rows: Axis,
    cols: Axis,
    target: &mut dyn FnMut(Option<u32>) -> Result<u32, XlsxError>,
) -> Result<Vec<(CellCoord, u32)>, XlsxError> {
    let (top, bottom, left, right) = (area.start.row, area.end.row, area.start.col, area.end.col);
    let mut segs = Vec::new();
    let mut next = left;
    for &(lo, hi, s) in &d.col_styles {
        let (lo, hi) = (lo.max(left), hi.min(right));
        if lo > hi {
            continue;
        }
        if next < lo {
            segs.push((next, lo - 1, None));
        }
        segs.push((lo, hi, Some(s)));
        next = hi + 1;
    }
    if next <= right {
        segs.push((next, right, None));
    }
    let mut memo = std::collections::HashMap::new();
    let mut hit = |row: Option<u32>, col: Option<u32>| -> Result<Option<u32>, XlsxError> {
        if let Some(&v) = memo.get(&(row, col)) {
            return Ok(v);
        }
        let want = target(row.or(col))?;
        let after = rows.apply(row, target)?.or(cols.apply(col, target)?);
        let v = (after.unwrap_or(0) != want).then_some(want);
        memo.insert((row, col), v);
        Ok(v)
    };
    let width = |s: &(u32, u32, Option<u32>)| u64::from(s.1 - s.0 + 1);
    let styled: Vec<_> = d
        .row_styles
        .range(top..=bottom)
        .map(|(&r, &s)| (r, s))
        .collect();
    let plain = u64::from(bottom - top + 1) - styled.len() as u64;
    let mut count = 0u64;
    let mut plain_segs = Vec::new();
    for s in &segs {
        if let Some(xf) = hit(None, s.2)? {
            count += plain * width(s);
            plain_segs.push((*s, xf));
        }
    }
    let mut styled_segs = Vec::new();
    for &(r, rs) in &styled {
        let mut v = Vec::new();
        for s in &segs {
            if let Some(xf) = hit(Some(rs), s.2)? {
                count += width(s);
                v.push((*s, xf));
            }
        }
        if !v.is_empty() {
            styled_segs.push((r, v));
        }
    }
    for c in d.cells_in(area) {
        let i = segs.partition_point(|s| s.1 < c.coord.col);
        if hit(d.row_styles.get(&c.coord.row).copied(), segs[i].2)?.is_some() {
            count -= 1;
        }
    }
    if rows == Axis::All {
        count += u64::from(bottom - top + 1) - d.rows.range(top..=bottom).count() as u64;
    }
    check_format_cells(count)?;
    let mut out = Vec::new();
    let mut push = |row: u32, v: &[(Span, u32)]| {
        for &((lo, hi, _), xf) in v {
            for col in lo..=hi {
                let at = CellCoord { row, col };
                if d.cell(at).is_none() {
                    out.push((at, xf));
                }
            }
        }
    };
    for (r, v) in &styled_segs {
        push(*r, v);
    }
    if !plain_segs.is_empty() {
        for r in (top..=bottom).filter(|r| !d.row_styles.contains_key(r)) {
            push(r, &plain_segs);
        }
    }
    out.sort_unstable_by_key(|(at, _)| *at);
    Ok(out)
}

/// Whether `writes` puts new content of an edit into the spill below or right of `anchor`.
fn overwritten(writes: &Writes, anchor: CellCoord, range: CellRange) -> bool {
    let mut inside = writes.range(range.start..=range.end);
    inside.any(|(&c, w)| c != anchor && contains(range, c) && w.edit.is_some() && w.fills())
}

/// Empties the stored followers of `anchor` that no edit writes.
fn empty_followers(writes: &mut Writes, data: &ParsedSheet, anchor: CellCoord, range: CellRange) {
    for cell in data.cells_in(range).filter(|c| c.coord != anchor) {
        let w = writes.entry(cell.coord).or_default();
        if !w.replace {
            w.replace = true;
            w.value = Some(CellValue::Empty);
        }
    }
}

fn address(r: CellRange) -> String {
    if r.is_single() {
        r.start.to_a1()
    } else {
        format!("{}:{}", r.start, r.end)
    }
}

fn contains(r: CellRange, c: CellCoord) -> bool {
    (r.start.row..=r.end.row).contains(&c.row) && (r.start.col..=r.end.col).contains(&c.col)
}

/// A spill as `(sheet_id, anchor, range)`.
type Spill = (u32, CellCoord, CellRange);

/// The spill of each anchor an engine diff writes.
fn spill_ranges(diff: &CalcDiff) -> Vec<Spill> {
    (diff.updates.iter())
        .filter(|u| u.owner_anchor.is_none())
        .filter_map(|u| Some((u.sheet_id, u.coord, u.array_range?)))
        .collect()
}

/// `r` without its top-left `anchor`, as at most two rectangles.
pub(crate) fn beside(r: CellRange, anchor: CellCoord) -> Vec<CellRange> {
    if r.start != anchor {
        return vec![r];
    }
    let mut parts = Vec::new();
    if r.end.col > r.start.col {
        parts.push(CellRange {
            start: CellCoord {
                col: r.start.col + 1,
                ..r.start
            },
            end: CellCoord {
                row: r.start.row,
                ..r.end
            },
        });
    }
    if r.end.row > r.start.row {
        parts.push(CellRange {
            start: CellCoord {
                row: r.start.row + 1,
                ..r.start
            },
            end: r.end,
        });
    }
    parts
}

/// Splits each [`XlsxEdit::SetRange`] into the cell edits and the format it stands for, with the
/// 1-based index of the edit every result comes from. `None` when there is nothing to split.
pub(crate) fn lower(edits: &[XlsxEdit]) -> Option<(Vec<XlsxEdit>, Vec<usize>)> {
    if !(edits.iter()).any(|e| matches!(e, XlsxEdit::SetRange { .. })) {
        return None;
    }
    let mut out = vec![];
    let mut origin = vec![];
    for (i, e) in edits.iter().enumerate() {
        let XlsxEdit::SetRange {
            sheet_id,
            start,
            rows,
            parse_formulas,
            style_patch,
        } = e
        else {
            out.push(e.clone());
            origin.push(i + 1);
            continue;
        };
        let at = |row: usize, col: usize| CellCoord {
            row: start.row.saturating_add(row as u32),
            col: start.col.saturating_add(col as u32),
        };
        for (r, row) in rows.iter().enumerate() {
            for (c, value) in row.iter().enumerate() {
                let value = match value {
                    InputValue::Null => EditValue::Empty,
                    InputValue::Bool(b) => EditValue::Bool(*b),
                    InputValue::Number(n) => EditValue::Number(*n),
                    InputValue::Text(s) if *parse_formulas && s.len() > 1 && s.starts_with('=') => {
                        EditValue::Formula(s[1..].to_owned())
                    }
                    InputValue::Text(s) => EditValue::Text(s.clone()),
                };
                out.push(XlsxEdit::Set {
                    sheet_id: *sheet_id,
                    coord: at(r, c),
                    value,
                });
            }
        }
        let width = rows.iter().map(Vec::len).max().unwrap_or(0);
        if let Some(patch) = style_patch.as_ref().filter(|_| width > 0) {
            out.push(XlsxEdit::Format {
                sheet_id: *sheet_id,
                range: CellRange {
                    start: *start,
                    end: at(rows.len() - 1, width - 1),
                },
                patch: patch.clone(),
            });
        }
        origin.resize(out.len(), i + 1);
    }
    Some((out, origin))
}

/// Points the trace and the error of a [`lower`]ed batch back at the caller's edits.
pub(crate) fn restore_indices<T>(
    w: &mut WorkingParts,
    result: Result<T, Keyed>,
    origin: &[usize],
) -> Result<T, Keyed> {
    for event in w.trace.iter_mut().flat_map(|t| &mut t.events) {
        let (TraceEvent::Sorted { index, .. } | TraceEvent::ValidationsRemoved { index, .. }) =
            event;
        *index = origin[*index - 1];
    }
    result.map_err(|mut e| {
        if let XlsxError::BatchError { index, .. }
        | XlsxError::ValidationFailed { index, .. }
        | XlsxError::MergeDataLoss { index, .. } = &mut *e.error
        {
            *index = origin[*index - 1];
        }
        e
    })
}

fn cells_only(edits: &[XlsxEdit]) -> bool {
    (edits.iter()).all(|e| matches!(e, XlsxEdit::Set { .. } | XlsxEdit::Clear { .. }))
}

fn target(edit: &XlsxEdit) -> Result<(u32, CellRange), XlsxError> {
    Ok(match edit {
        XlsxEdit::Set {
            sheet_id, coord, ..
        } => (*sheet_id, CellRange::single(*coord)),
        XlsxEdit::Clear {
            sheet_id, range, ..
        } => (*sheet_id, *range),
        _ => return Err(crate::struct_edit::unsupported()),
    })
}

fn changes_contents(edit: &XlsxEdit) -> bool {
    !matches!(
        edit,
        XlsxEdit::Clear {
            kind: ClearKind::Formats,
            ..
        }
    )
}

fn formula(s: &str) -> String {
    s.strip_prefix('=').unwrap_or(s).to_owned()
}

fn validate(value: &CellValue, coord: CellCoord) -> Result<(), XlsxError> {
    match value {
        CellValue::Number(n) if !n.is_finite() => Err(XlsxError::NonFiniteNumber {
            address: coord.to_a1(),
        }),
        CellValue::Text(s) | CellValue::Error(s) => validate_xml10_str(&coord.to_a1(), s),
        _ => Ok(()),
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum CalcPolicy {
    None,
    VisibilityOnly,
    Full,
}

/// Whether `f` calls a function whose result depends on which rows are hidden.
pub(crate) fn visibility_formula(f: &str) -> bool {
    let f = f.to_ascii_uppercase();
    let mut found = false;
    if f.contains("SUBTOTAL") || f.contains("AGGREGATE") {
        scan(&f, "", |token| {
            if let Token::Call(name) = token {
                let name = name.trim_start_matches("_XLFN.");
                found |= matches!(name, "SUBTOTAL" | "AGGREGATE");
            }
            None
        });
    }
    found
}

/// Whether `e` leaves every value and formula, and its address, as it is.
fn keeps_values(e: &XlsxEdit, wb: &XlsxWorkbook) -> bool {
    use XlsxEdit::*;
    match e {
        Format { .. }
        | Clear {
            kind: ClearKind::Formats,
            ..
        }
        | ConditionalFormat(_)
        | Validation(_)
        | Comment(_)
        | Hyperlink(_)
        | Chart(_)
        | Sparkline(_)
        | PageSetup(_)
        | Protection(_)
        | Freeze(_)
        | AddPart(_)
        | Sheet(SheetEdit::SetTabColor { .. } | SheetEdit::SetVisibility { .. })
        | Rows(AxisEdit::Resize { .. } | AxisEdit::SetOutline { .. })
        | Columns(AxisEdit::Resize { .. } | AxisEdit::SetOutline { .. }) => true,
        RawSet(op) => !crate::raw::affects_values(wb, &op.part_path),
        _ => false,
    }
}

pub(crate) fn batch_calc_policy(edits: &[XlsxEdit], wb: &XlsxWorkbook) -> CalcPolicy {
    use XlsxEdit::*;
    let mut visibility = false;
    for e in edits {
        match e {
            Filter(_)
            | Rows(AxisEdit::SetHidden { .. } | AxisEdit::SetCollapsed { .. })
            | Columns(AxisEdit::SetHidden { .. } | AxisEdit::SetCollapsed { .. }) => {
                visibility = true
            }
            _ if keeps_values(e, wb) => {}
            _ => return CalcPolicy::Full,
        }
    }
    if visibility
        && (wb.parsed.values().any(|d| {
            d.view.auto_filters.iter().any(|f| f.totals_row_count > 0)
                || d.cells
                    .iter()
                    .any(|c| c.formula.as_deref().is_some_and(visibility_formula))
        }) || !deps::uncached_totals(wb, edits).is_empty())
    {
        CalcPolicy::VisibilityOnly
    } else {
        CalcPolicy::None
    }
}

fn clear_links(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    e: &XlsxEdit,
    force_unprotect: bool,
) -> Result<(), XlsxError> {
    let XlsxEdit::Clear {
        sheet_id,
        range: r,
        kind,
    } = *e
    else {
        return Ok(());
    };
    if kind == ClearKind::Contents || !r.is_valid() {
        return Ok(());
    }
    let Ok(info) = wb.sheet(sheet_id) else {
        return Ok(());
    };
    let path = &info.part_path;
    let d = &wb.parsed[path];
    let all = kind == ClearKind::All;
    let p = d.protection;
    // Each removal kind follows the sheet protection flag that guards it.
    let check = |restricted: bool| {
        if restricted && p.protected && !force_unprotect {
            return Err(XlsxError::ProtectedSheet {
                sheet: info.name.clone(),
                coord: Some(address(r)),
            });
        }
        Ok(())
    };
    if d.has_cf || all && d.has_dv {
        let x = w.xml(path)?;
        let (cf, _) = styles::subtract_range_from_conditional_formatting(&x, r, false)?;
        let (y, removed) = if all && d.has_dv {
            styles::subtract_range_from_conditional_formatting(&x, r, true)?
        } else {
            (cf.clone(), vec![])
        };
        if cf != x {
            check(p.format_cells)?;
        }
        if y != cf {
            check(true)?;
        }
        if y != x {
            w.put(path, y);
        }
        w.record_removed_validations(sheet_id, removed);
    }
    if all && d.has_hyperlinks {
        let x = w.xml(path)?;
        review::subtract_range_from_hyperlinks(w, path, r)?;
        if w.xml(path)? != x {
            check(true)?;
        }
    }
    if all && !d.comment_paths.is_empty() && crate::struct_edit::clear_notes(w, path, r)? {
        check(p.objects)?;
    }
    Ok(())
}

/// The source and the copy of a `Duplicate` edit that gave `new`.
pub(crate) fn duplicated(edit: &XlsxEdit, new: &XlsxWorkbook) -> Option<(u32, u32)> {
    let XlsxEdit::Sheet(SheetEdit::Duplicate {
        source_sheet_id,
        new_name,
        ..
    }) = edit
    else {
        return None;
    };
    let copy = new.info.sheets.iter().find(|s| s.name == *new_name)?;
    Some((*source_sheet_id, copy.sheet_id))
}

// Keep input indices separate from recalculated caches. A formula is checked
// at its final address and value, never at its pre-evaluation placeholder.
#[derive(Default)]
pub(crate) struct Targets {
    inputs: BTreeMap<(u32, CellCoord), usize>,
    /// The formulas that `Set` edits wrote, where they are now.
    formulas: BTreeSet<(u32, CellCoord)>,
    touched: BTreeSet<(String, CellCoord)>,
    affected: BTreeSet<String>,
}

impl Targets {
    /// Moves what is known of each cell to where `to` puts it.
    fn relocate(&mut self, to: impl Fn((u32, CellCoord)) -> Option<(u32, CellCoord)>) {
        self.inputs = (std::mem::take(&mut self.inputs).into_iter())
            .filter_map(|(k, i)| Some((to(k)?, i)))
            .collect();
        self.formulas = self.formulas.iter().filter_map(|&k| to(k)).collect();
    }

    fn cells(&mut self, plan: &Plan, offset: usize) {
        for (&id, writes) in plan {
            for (&c, w) in writes {
                if let Some(i) = w.edit.filter(|_| w.replace) {
                    self.inputs.insert((id, c), offset + i + 1);
                    match w.formula {
                        Some(_) => self.formulas.insert((id, c)),
                        None => self.formulas.remove(&(id, c)),
                    };
                }
            }
        }
    }

    fn structural(
        &mut self,
        old: &XlsxWorkbook,
        new: &XlsxWorkbook,
        edit: &XlsxEdit,
        index: usize,
        sorted: Option<&(CellRange, BTreeMap<u32, u32>)>,
    ) -> Result<(), XlsxError> {
        use XlsxEdit::*;
        if let (Sort(s), Some((range, rows))) = (edit, sorted) {
            // An input keeps its edit when the sort moves its cell.
            self.relocate(|(id, mut c)| {
                if id == s.sheet_id && contains(*range, c) {
                    c.row = rows.get(&c.row).copied().unwrap_or(c.row);
                }
                Some((id, c))
            });
        }
        if let MoveRange {
            src_sheet_id,
            src_range: src,
            dst_sheet_id,
            dst_origin: to,
        } = edit
        {
            let moved = |id, c| id == *src_sheet_id && contains(*src, c);
            self.inputs.retain(|&(id, c), _| !moved(id, c));
            let mut end = *to;
            end.row += src.end.row - src.start.row;
            end.col += src.end.col - src.start.col;
            let dst = CellRange::new(*to, end);
            self.formulas = (self.formulas.iter())
                .filter(|&&(id, c)| moved(id, c) || id != *dst_sheet_id || !contains(dst, c))
                .map(|&(id, mut c)| {
                    if !moved(id, c) {
                        return (id, c);
                    }
                    c.row = c.row - src.start.row + to.row;
                    c.col = c.col - src.start.col + to.col;
                    (*dst_sheet_id, c)
                })
                .collect();
        }
        let mut region = |id, r, validate| -> Result<(), XlsxError> {
            let s = new.sheet(id)?;
            self.affected.insert(s.name.clone());
            for wb in [old, new] {
                for cell in &wb.parsed[&s.part_path].cells {
                    if contains(r, cell.coord) {
                        self.touched.insert((s.name.clone(), cell.coord));
                        if validate && sorted.is_some() {
                            self.inputs.entry((id, cell.coord)).or_insert(index);
                        } else if validate {
                            self.inputs.insert((id, cell.coord), index);
                        }
                    }
                }
            }
            Ok(())
        };
        match edit {
            Rows(a) | Columns(a) => {
                if let AxisEdit::Insert {
                    sheet_id,
                    at,
                    count,
                }
                | AxisEdit::Delete {
                    sheet_id,
                    at,
                    count,
                } = *a
                {
                    let row = matches!(edit, Rows(_));
                    let insert = matches!(a, AxisEdit::Insert { .. });
                    self.affected.insert(new.sheet(sheet_id)?.name.clone());
                    self.relocate(|(id, mut c)| {
                        if id == sheet_id {
                            let v = if row { &mut c.row } else { &mut c.col };
                            *v = crate::coords::bounds(*v, *v, at, count, insert)?.0;
                        }
                        Some((id, c))
                    });
                }
            }
            MoveRange {
                src_sheet_id,
                src_range,
                dst_sheet_id,
                dst_origin,
            } => {
                let mut end = *dst_origin;
                end.row += src_range.end.row - src_range.start.row;
                end.col += src_range.end.col - src_range.start.col;
                region(*src_sheet_id, *src_range, false)?;
                region(*dst_sheet_id, CellRange::new(*dst_origin, end), true)?;
            }
            ShiftCells {
                sheet_id,
                address,
                direction,
            } => {
                let name = new.sheet(*sheet_id)?.name.clone();
                let k = crate::coords::TransformKind::ShiftBlock {
                    target_sheet: name.clone(),
                    range: *address,
                    direction: *direction,
                };
                self.relocate(|(id, mut c)| {
                    if id == *sheet_id {
                        c = crate::coords::transform_range(CellRange::single(c), &k, &name)?.start;
                    }
                    Some((id, c))
                });
                self.affected.insert(name);
            }
            Sort(s) => region(s.sheet_id, s.range, true)?,
            Merge(MergeEdit::Merge {
                sheet_id, range, ..
            }) => region(*sheet_id, *range, false)?,
            Sheet(SheetEdit::Delete { sheet_id }) => {
                self.relocate(|k| (k.0 != *sheet_id).then_some(k));
                self.affected.insert(old.sheet(*sheet_id)?.name.clone());
            }
            Sheet(SheetEdit::Duplicate { new_name, .. } | SheetEdit::Rename { new_name, .. }) => {
                self.affected.insert(new_name.clone());
                if let Some((source, copy)) = duplicated(edit, new) {
                    let own = self.formulas.iter().filter(|k| k.0 == source);
                    let copies: Vec<_> = own.map(|k| (copy, k.1)).collect();
                    self.formulas.extend(copies);
                }
            }
            Chart(ChartEdit::Add { sheet_id, .. } | ChartEdit::Update { sheet_id, .. }) => {
                self.affected.insert(new.sheet(*sheet_id)?.name.clone());
            }
            RawSet(_) => {
                for (id, name, c) in crate::raw::changed_cells(old, new) {
                    self.inputs.insert((id, c), index);
                    self.formulas.remove(&(id, c));
                    self.affected.insert(name.clone());
                    self.touched.insert((name, c));
                }
            }
            _ => {}
        }
        Ok(())
    }

    /// `live` is the staged workbook; only its sheets with validations need a reread.
    /// Stop fails the batch; Warning and Information alerts are returned.
    fn validate(
        &self,
        w: &WorkingParts,
        wb: &XlsxWorkbook,
        live: &XlsxWorkbook,
    ) -> Result<Vec<ValidationNotice>, Keyed> {
        let rules = |id| {
            live.sheet(id)
                .map_or(true, |s| live.parsed[&s.part_path].has_dv)
        };
        if !self.inputs.keys().any(|&(id, _)| rules(id)) {
            return Ok(vec![]);
        }
        let changes: Vec<_> = self
            .inputs
            .iter()
            .map(|(&(id, c), &i)| (i, id, c))
            .collect();
        let live = reader::read_working(&wb.package, w)?;
        rules::validate_batch(w, &live, &changes)
    }

    fn finish(
        mut self,
        w: &mut WorkingParts,
        wb: &XlsxWorkbook,
        live: &XlsxWorkbook,
        out: &mut EditOutcome,
    ) -> Result<bool, Keyed> {
        out.validation_alerts = self.validate(w, wb, live)?;
        self.touched.extend(
            out.edited
                .iter()
                .filter(|c| c.before != c.after)
                .chain(&out.recalculated)
                .map(|c| (c.sheet.clone(), c.coord)),
        );
        self.affected
            .extend(self.touched.iter().map(|(s, _)| s.clone()));
        let changed = charts::sync_affected_chart_caches(w, wb, &self.affected, &self.touched)?;
        Ok(changed)
    }
}

impl XlsxWorkbook {
    /// Runs `f` on a new overlay that records into `trace`, which is replaced on failure too.
    pub(crate) fn traced<T>(
        &self,
        trace: &mut EditTrace,
        f: impl FnOnce(&mut WorkingParts) -> Result<T, Keyed>,
    ) -> Result<T, XlsxError> {
        let mut w = WorkingParts::new(&self.package);
        w.trace = Some(EditTrace::default());
        let result = f(&mut w);
        *trace = w.trace.unwrap_or_default();
        result.map_err(|e| {
            trace.failure = e.key.map(|key| *key);
            *e.error
        })
    }

    #[cfg(feature = "calc")]
    pub(crate) fn validate_calculated(
        &self,
        w: &mut WorkingParts,
        staged: Option<Targets>,
        edits: &[XlsxEdit],
        diff: &CalcDiff,
        opts: EditOptions,
    ) -> Result<(), Keyed> {
        let plan_staged = staged.is_some();
        let (targets, plan) = if let Some(targets) = staged {
            (targets, Plan::new())
        } else {
            let plan = self.plan(edits, opts, true, false)?;
            let mut targets = Targets::default();
            targets.cells(&plan, 0);
            (targets, plan)
        };
        self.write_plan(w, plan, diff, opts, false, false, Some(&spill_ranges(diff)))?;
        if !plan_staged {
            let traced = w.trace.is_some();
            for (i, e) in edits.iter().enumerate() {
                w.edit = i + 1;
                clear_links(w, self, e, opts.force_unprotect)
                    .map_err(|err| self.cell_edit_error(traced, i, e, err))?;
            }
        }
        targets.validate(w, self, self).map(drop)
    }

    /// Without a `supplied` diff, `defer` clears dependent caches instead of evaluating.
    /// `clear_defer` completes an explicit full recalculation, so open no longer needs one unless
    /// `supplied` leaves results for Excel to compute.
    /// Also returns the diff that was applied.
    fn execute<'d>(
        &self,
        edits: &[XlsxEdit],
        supplied: Option<&'d CalcDiff>,
        defer: bool,
        clear_defer: bool,
        opts: EditOptions,
        inverse: bool,
    ) -> Result<Executed<'d>, XlsxError> {
        let mut w = WorkingParts::new(&self.package);
        Ok(self.execute_in(&mut w, edits, supplied, defer, clear_defer, opts, inverse)?)
    }

    /// Whether the batch is staged edit by edit and evaluated once on the final grid. Pass
    /// [`Self::apply_in_memory`] an empty diff for such a batch. Otherwise it only writes cells,
    /// and a [`calc::CalcSession`](crate::calc) may evaluate it first.
    pub fn requires_sequential_stage(
        &self,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<bool, XlsxError> {
        let mut w = WorkingParts::new(&self.package);
        if let Some((lowered, origin)) = lower(edits) {
            let result = self.sequential(&mut w, &lowered, opts);
            return Ok(restore_indices(&mut w, result, &origin)?);
        }
        Ok(self.sequential(&mut w, edits, opts)?)
    }

    /// Structural edits, and clears that remove links, notes or rules, change other parts too.
    fn sequential(
        &self,
        w: &mut WorkingParts,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<bool, Keyed> {
        if !cells_only(edits) {
            return Ok(true);
        }
        let traced = w.trace.is_some();
        for (i, e) in edits.iter().enumerate() {
            clear_links(w, self, e, opts.force_unprotect)
                .map_err(|err| self.cell_edit_error(traced, i, e, err))?;
            if !w.parts.is_empty() {
                break;
            }
        }
        let sequential = !w.parts.is_empty();
        w.parts.clear();
        w.dirty.clear();
        // Staging applies and records these clears again.
        if let Some(trace) = &mut w.trace {
            trace.events.clear();
        }
        Ok(sequential)
    }

    /// The workbook as `edits` leave it, for planning later edits of the same batch. Values are
    /// not checked against data validation, since a later sort can still move them, and results
    /// are only evaluated where a sort or filter needs them. Locks and object limits apply.
    pub fn staged_view(
        &self,
        edits: &[XlsxEdit],
        defer: bool,
        opts: EditOptions,
    ) -> Result<Self, XlsxError> {
        let mut w = WorkingParts::new(&self.package);
        w.keys.defer = defer;
        let (lowered, origin) =
            lower(edits).unwrap_or_else(|| (edits.to_vec(), (1..=edits.len()).collect()));
        w.origin.clone_from(&origin);
        if !lowered.is_empty() {
            self.check_signature(opts)?;
            let staged = self.stage(&mut w, &lowered, opts, true);
            restore_indices(&mut w, staged.map_err(Keyed::from), &origin)?;
        }
        let mut patch = self.part_patch(&w.parts)?;
        if opts.strip_signatures && self.info.digitally_signed {
            patch.strip_signatures();
        }
        self.reload(&patch)
    }

    /// [`Self::execute`] on a new overlay `w`, which may trace.
    #[allow(clippy::too_many_arguments)]
    fn execute_in<'d>(
        &self,
        w: &mut WorkingParts,
        edits: &[XlsxEdit],
        supplied: Option<&'d CalcDiff>,
        defer: bool,
        clear_defer: bool,
        opts: EditOptions,
        inverse: bool,
    ) -> Result<Executed<'d>, Keyed> {
        if let Some((lowered, origin)) = lower(edits) {
            let supplied = supplied.filter(|d| !inverse || **d != CalcDiff::default());
            w.origin.clone_from(&origin);
            let result = self.execute_in(w, &lowered, supplied, defer, clear_defer, opts, inverse);
            let mut executed = restore_indices(w, result, &origin)?;
            for alert in &mut executed.1.outcome.validation_alerts {
                alert.index = origin[alert.index - 1];
            }
            return Ok(executed);
        }
        if !edits.is_empty() || (clear_defer && self.full_calc_on_load) {
            self.check_signature(opts)?;
        }
        let sequential = self.sequential(w, edits, opts)?;
        // An empty diff stands for no diff, unless a session evaluated these cells before.
        let evaluated = !inverse || !sequential && cfg!(feature = "calc");
        let supplied = supplied.filter(|d| evaluated || **d != CalcDiff::default());
        let deferred = supplied.map_or(defer || cfg!(not(feature = "calc")), unevaluated);
        let mut targets;
        let mut axis_cleared = false;
        let mut staged_live = None;
        let (mut batch, diff) = if sequential {
            w.keys.defer = deferred || cfg!(not(feature = "calc"));
            let (live, staged, changes) = self.stage(w, edits, opts, inverse || edits.len() > 1)?;
            targets = changes;
            let live = &*staged_live.insert(live);
            let policy = batch_calc_policy(edits, live);
            let in_place =
                |e: &XlsxEdit| cells_only(std::slice::from_ref(e)) || keeps_values(e, live);
            let (diff, trusted) = match supplied {
                Some(d) if edits.iter().all(in_place) => {
                    // The caller evaluated against `self`, before staging split any spill.
                    let verified = self.verified_spills(self, live, w, edits, d, opts, true)?;
                    let mut trusted = verified.unwrap_or_default();
                    for s in &self.info.sheets {
                        let stored = self.array_ranges(s.sheet_id).into_iter();
                        trusted.extend(stored.filter(|a| a.2).map(|a| (s.sheet_id, a.0, a.1)));
                    }
                    (self.rejoin(live, d)?, Some(trusted))
                }
                Some(d) => (
                    Cow::Borrowed(d),
                    self.verified_spills(live, live, w, edits, d, opts, true)?,
                ),
                None => {
                    #[cfg(feature = "calc")]
                    let d = if defer {
                        self.deferred(live, w, edits, policy)?
                    } else {
                        crate::calc::evaluate_working(self, live, w, edits, policy, false)?.0
                    };
                    #[cfg(not(feature = "calc"))]
                    let d = self.deferred(live, w, edits, policy)?;
                    let trusted = Some(spill_ranges(&d));
                    (Cow::Owned(d), trusted)
                }
            };
            let mut batch = live.write_plan(
                w,
                Plan::new(),
                &diff,
                opts,
                false,
                policy != CalcPolicy::None,
                trusted.as_deref(),
            )?;
            batch.outcome.edited = staged.edited;
            batch.outcome.objects = staged.objects;
            batch.outcome.recalculated.extend(staged.recalculated);
            (batch.outcome.recalculated).append(&mut w.keys.recalculated);
            batch.outcome.calc_chain_removed |=
                staged.calc_chain_removed || w.keys.calc_chain_removed;
            // A full evaluation has refilled every result that a sort or filter key made stale.
            let mut stale = std::mem::take(&mut w.keys.cleared);
            if policy == CalcPolicy::Full && supplied.is_none() {
                stale.clear();
            }
            if policy == CalcPolicy::VisibilityOnly {
                // Totals still without a result, and results cleared because they read one.
                stale.extend(deps::uncached_totals(live, edits));
                let cleared = diff.updates.iter().filter(|u| u.value.is_none());
                stale.extend(cleared.map(|u| (u.sheet_id, u.coord)));
            }
            for u in diff.updates.iter().filter(|u| u.value.is_some()) {
                stale.remove(&(u.sheet_id, u.coord));
            }
            // What an edit wrote over a stale result is current, unless it is a new formula.
            stale.retain(|k| {
                let missing = |s: &SheetInfo| {
                    (live.parsed[&s.part_path].cell(k.1)).is_some_and(deps::uncached)
                };
                !targets.inputs.contains_key(k) || live.sheet(k.0).is_ok_and(missing)
            });
            if !stale.is_empty() {
                self.request_recalc(w)?;
                batch.outcome.deferred_recalc = true;
            }
            (batch, diff)
        } else {
            let plan = self.plan(edits, opts, inverse, deferred)?;
            targets = Targets::default();
            targets.cells(&plan, 0);
            let (diff, trusted) = match supplied {
                Some(d) => (
                    Cow::Borrowed(d),
                    self.verified_spills(self, self, w, edits, d, opts, false)?,
                ),
                None => {
                    let d = self.calculate(edits, &plan, defer, w.trace.is_some(), opts)?;
                    let trusted = Some(spill_ranges(&d));
                    (Cow::Owned(d), trusted)
                }
            };
            let batch =
                self.write_plan(w, plan, &diff, opts, inverse, false, trusted.as_deref())?;
            // Row and column styles have no cell-edit inverse, so replay restores the parts.
            axis_cleared = self.clear_axes(w, edits)?;
            (batch, diff)
        };
        if clear_defer && !diff.deferred {
            let xml = w.xml(&self.workbook_part)?;
            let updated = calc_on_load(&xml, false)?;
            if xml != updated {
                w.put(&self.workbook_part, updated);
            }
        }
        // Cell edits write the workbook part only to set or clear `fullCalcOnLoad`.
        let calc_pr_changed = w.parts.contains_key(&self.workbook_part);
        // A data table's formula has no cell-edit inverse.
        let data_table = edits.iter().any(|e| {
            let (id, range) = match e {
                XlsxEdit::Set {
                    sheet_id, coord, ..
                } => (*sheet_id, CellRange::single(*coord)),
                XlsxEdit::Clear {
                    sheet_id, range, ..
                } => (*sheet_id, *range),
                _ => return false,
            };
            let s = self.info.sheets.iter().find(|s| s.sheet_id == id);
            s.is_some_and(|s| {
                (self.parsed[&s.part_path].cells_in(range))
                    .any(|c| matches!(c.formula_kind, Some(FormulaKind::DataTable { .. })))
            })
        });
        let live = staged_live.as_ref().unwrap_or(self);
        let charts_changed = targets.finish(w, self, live, &mut batch.outcome)?;
        batch.outcome.added_parts = w.added.live(&*w).map_err(XlsxError::from)?;
        let mut patch = self.part_patch(&w.parts)?;
        if opts.strip_signatures && self.info.digitally_signed {
            patch.strip_signatures();
        }
        if sequential
            || axis_cleared
            || charts_changed
            || calc_pr_changed
            || data_table
            || patch.strip_signatures
        {
            batch.replay = BatchReplay::PartDelta {
                before: BTreeMap::new(),
                after: BTreeMap::new(),
                stripped_signatures: patch.strip_signatures,
            };
        }
        Ok((patch, batch, diff))
    }

    /// Makes Excel recalculate the workbook when it opens it.
    fn request_recalc(&self, w: &mut WorkingParts) -> Result<(), XlsxError> {
        let xml = w.xml(&self.workbook_part)?;
        let updated = calc_on_load(&xml, true)?;
        if xml != updated {
            w.put(&self.workbook_part, updated);
        }
        Ok(())
    }

    /// Writes key results into the overlay and keeps what they changed for the outcome.
    #[cfg(feature = "calc")]
    pub(crate) fn write_results(
        &self,
        w: &mut WorkingParts,
        diff: &CalcDiff,
        opts: EditOptions,
    ) -> Result<(), XlsxError> {
        let spills = spill_ranges(diff);
        let out = self
            .write_plan(w, Plan::new(), diff, opts, false, true, Some(&spills))?
            .outcome;
        w.keys.recalculated.extend(out.recalculated);
        w.keys.calc_chain_removed |= out.calc_chain_removed;
        Ok(())
    }

    /// The same staged workbook again, sharing its parsed sheets.
    #[cfg(feature = "calc")]
    pub(crate) fn share(&self, w: &WorkingParts) -> Result<Self, XlsxError> {
        reader::reload_working(self, w, &BTreeSet::new(), false)
    }

    /// Staging ends a spill as soon as an edit writes into it, but a diff evaluated against
    /// `self` leaves out what stays the same. Adds that back: the followers inside the final
    /// range of each anchor, and the anchor itself when no written value is left in its spill.
    fn rejoin<'d>(&self, live: &Self, diff: &'d CalcDiff) -> Result<Cow<'d, CalcDiff>, XlsxError> {
        if unevaluated(diff) {
            return Ok(Cow::Borrowed(diff));
        }
        let mut out = diff.clone();
        for s in &self.info.sheets {
            let id = s.sheet_id;
            let was = &self.parsed[&s.part_path];
            let now = &live.parsed[&live.sheet(id)?.part_path];
            let written = |c| now.cell(c).is_some_and(deps::filled);
            let given: BTreeSet<_> = (diff.updates.iter().map(|u| (u.sheet_id, u.coord)))
                .chain(diff.cleared_spills.iter().copied())
                .collect();
            for (anchor, old, dynamic) in self.array_ranges(id) {
                let kind = |d: &ParsedSheet| d.cell(anchor).and_then(|c| c.formula_kind);
                if !dynamic || old.is_single() || kind(was) == kind(now) {
                    continue;
                }
                // Staging already emptied these; clearing one again would need its lock.
                out.cleared_spills
                    .retain(|&(i, c)| i != id || !contains(old, c) || written(c));
                let followers = || was.cells_in(old).filter(|c| c.coord != anchor);
                let own = |u: &&CalcCellUpdate| (u.sheet_id, u.coord) == (id, anchor);
                let mut restore = |c: &RawCell| -> Result<(), XlsxError> {
                    let is_anchor = c.coord == anchor;
                    let value = reader::cell_value(self, &s.part_path, c)?;
                    out.updates.push(CalcCellUpdate {
                        owner_anchor: (!is_anchor).then_some(anchor),
                        array_range: is_anchor.then_some(old),
                        dynamic_array: true,
                        ..cache(id, c.coord, Some(value))
                    });
                    Ok(())
                };
                let range = match diff.updates.iter().find(own) {
                    Some(u) => u.array_range.filter(|_| u.dynamic_array),
                    None => {
                        let kept = matches!(kind(now), Some(FormulaKind::DynamicArray { .. }))
                            && !given.contains(&(id, anchor))
                            && !followers().any(|c| written(c.coord));
                        if let Some(c) = was.cell(anchor).filter(|_| kept) {
                            restore(c)?;
                        }
                        kept.then_some(old)
                    }
                };
                for c in followers().filter(|c| deps::filled(c)) {
                    let inside = range.is_some_and(|r| contains(r, c.coord));
                    if inside && !written(c.coord) && !given.contains(&(id, c.coord)) {
                        restore(c)?;
                    }
                }
            }
        }
        Ok(Cow::Owned(out))
    }

    /// Spill ranges a supplied diff may use to claim locked cells, from an independent
    /// evaluation; `None` when it claims nothing beyond the arrays `stored` has.
    #[allow(clippy::too_many_arguments)]
    fn verified_spills(
        &self,
        stored: &Self,
        live: &Self,
        w: &WorkingParts,
        edits: &[XlsxEdit],
        diff: &CalcDiff,
        opts: EditOptions,
        sequential: bool,
    ) -> Result<Option<Vec<Spill>>, Keyed> {
        if opts.force_unprotect || !stored.claims_spill(diff) {
            return Ok(None);
        }
        #[cfg(feature = "calc")]
        let engine = if edits.is_empty() {
            // `batch_calc_policy([])` is `None`; an empty batch with a diff commits an F9 result.
            crate::calc::CalcSession::open(live)?.recalculate_all(live)?
        } else if sequential {
            let policy = batch_calc_policy(edits, live);
            crate::calc::evaluate_working(self, live, w, edits, policy, false)?.0
        } else {
            crate::calc::evaluate_cells(self, edits, w.trace.is_some())?
        };
        #[cfg(not(feature = "calc"))]
        let engine = {
            let _ = (live, w, edits, sequential);
            CalcDiff::default()
        };
        Ok(Some(spill_ranges(&engine)))
    }

    /// Whether `diff` grows an anchor or writes a follower outside the stored arrays of a
    /// protected sheet.
    fn claims_spill(&self, diff: &CalcDiff) -> bool {
        let mut arrays = BTreeMap::new();
        diff.updates.iter().any(|u| {
            let Ok(s) = self.sheet(u.sheet_id) else {
                return false;
            };
            if !self.parsed[&s.part_path].protection.protected {
                return false;
            }
            let stored: &Vec<_> = arrays
                .entry(u.sheet_id)
                .or_insert_with(|| self.array_ranges(u.sheet_id));
            match u.owner_anchor.filter(|a| *a != u.coord) {
                Some(owner) => {
                    !(stored.iter()).any(|(a, r, _)| *a == owner && contains(*r, u.coord))
                }
                None => u.array_range.is_some_and(|r| {
                    !stored.iter().any(|(a, e, _)| {
                        *a == u.coord && contains(*e, r.start) && contains(*e, r.end)
                    })
                }),
            }
        })
    }

    // Keep the ZIP immutable. Only the overlay and its parsed offsets advance between edits.
    pub(crate) fn stage(
        &self,
        w: &mut WorkingParts,
        edits: &[XlsxEdit],
        opts: EditOptions,
        indexed: bool,
    ) -> Result<(Self, EditOutcome, Targets), XlsxError> {
        use XlsxEdit::*;
        let mut reasons = BTreeMap::<u32, HiddenRowReasons>::new();
        let mut current = None;
        let mut outcome = EditOutcome {
            edited: vec![],
            recalculated: vec![],
            objects: vec![],
            calc_chain_removed: false,
            deferred_recalc: false,
            validation_alerts: vec![],
            added_parts: vec![],
        };
        let mut targets = Targets::default();
        let reads_keys =
            |e: &XlsxEdit| matches!(e, Filter(_) | Sort(_) | Table(_) | ShiftCells { .. });
        let filters = edits.iter().any(reads_keys);
        if filters {
            w.keys.base = Some(reader::reload_working(self, w, &BTreeSet::new(), false)?);
        }
        let mut i = 0;
        while i < edits.len() {
            // Raw edits name an added part by the caller's index of its edit.
            let op_index = w.origin.get(i).map_or(i, |o| o - 1);
            let live = current.as_ref().unwrap_or(self);
            let e = &edits[i];
            // Independent cell edits share one plan and one reload.
            let run = live.cell_run(&edits[i..]);
            let mut failed = i;
            let step = (|| {
                w.dirty.clear();
                w.edit = i + 1;
                if filters {
                    // Rows are hidden by the values from before the batch changes them.
                    let ids = edits[i..i + run].iter().flat_map(|e| match e {
                        MoveRange {
                            src_sheet_id,
                            dst_sheet_id,
                            ..
                        } => vec![*src_sheet_id, *dst_sheet_id],
                        ShiftCells { sheet_id, .. }
                        | Rows(
                            AxisEdit::Insert { sheet_id, .. }
                            | AxisEdit::Delete { sheet_id, .. }
                            | AxisEdit::Resize { sheet_id, .. }
                            | AxisEdit::SetHidden { sheet_id, .. }
                            | AxisEdit::SetOutline { sheet_id, .. }
                            | AxisEdit::SetCollapsed { sheet_id, .. },
                        ) => vec![*sheet_id],
                        _ => target(e).map(|t| t.0).into_iter().collect(),
                    });
                    for id in ids {
                        let filtered = live
                            .sheet(id)
                            .is_ok_and(|s| !live.parsed[&s.part_path].view.auto_filters.is_empty());
                        if filtered {
                            sort_filter::snapshot(w, live, id, &mut reasons)?;
                        }
                    }
                }
                if run > 1 {
                    let batch = &edits[i..i + run];
                    let plan = live.plan(batch, opts, indexed, true).map_err(|mut err| {
                        if let XlsxError::BatchError { index, .. } = &mut err {
                            *index += i;
                        }
                        err
                    })?;
                    targets.cells(&plan, i);
                    let out = live
                        .write_plan(w, plan, &CalcDiff::default(), opts, false, false, None)?
                        .outcome;
                    outcome.calc_chain_removed |= out.calc_chain_removed;
                    outcome.edited.extend(out.edited);
                    outcome.recalculated.extend(out.recalculated);
                    live.clear_axes(w, batch)?;
                    for (k, e) in batch.iter().enumerate() {
                        failed = i + k;
                        w.edit = failed + 1;
                        clear_links(w, live, e, opts.force_unprotect)?;
                    }
                    let mut next = reader::reload_working(live, w, &w.dirty, w.sst_items_changed)?;
                    next.manual_rows.clone_from(&live.manual_rows);
                    return Ok(next);
                }
                live.check_objects(w, e, opts)?;
                if reads_keys(e) {
                    w.keys.written.clone_from(&targets.formulas);
                }
                let mut sorted = None;
                match e {
                    Set { .. } | Clear { .. } => {
                        let plan = live.plan(std::slice::from_ref(e), opts, false, true)?;
                        targets.cells(&plan, i);
                        let out = live
                            .write_plan(w, plan, &CalcDiff::default(), opts, false, false, None)?
                            .outcome;
                        outcome.calc_chain_removed |= out.calc_chain_removed;
                        outcome.edited.extend(out.edited);
                        outcome.recalculated.extend(out.recalculated);
                        live.clear_axes(w, std::slice::from_ref(e))?;
                        clear_links(w, live, e, opts.force_unprotect)?;
                    }
                    ConditionalFormat(x) => {
                        outcome.objects.extend(rules::apply_rule_edit(w, live, x)?)
                    }
                    Validation(x) => outcome
                        .objects
                        .extend(rules::apply_validation_edit(w, live, x)?),
                    Comment(x) => outcome
                        .objects
                        .extend(review::apply_comment_edit(w, live, x)?),
                    Hyperlink(x) => outcome.objects.extend(review::apply_link_edit(w, live, x)?),
                    Chart(x) => outcome
                        .objects
                        .extend(charts::apply_chart_edit(w, live, x)?),
                    Sparkline(x) => outcome
                        .objects
                        .extend(charts::apply_sparkline_edit(w, live, x)?),
                    PageSetup(x) => outcome.objects.extend(page_setup::apply_page_edit(
                        w,
                        live,
                        x,
                        opts.force_unprotect,
                    )?),
                    Protection(x) => outcome.objects.extend(review::apply_protection_edit(
                        w,
                        live,
                        x,
                        opts.force_unprotect,
                    )?),
                    Format {
                        sheet_id,
                        range,
                        patch,
                    } => live.format_range(w, *sheet_id, *range, patch, opts)?,
                    Filter(_) | Sort(_) => {
                        let id = match e {
                            Filter(
                                FilterEdit::Toggle { sheet_id, .. }
                                | FilterEdit::SetColumn { sheet_id, .. }
                                | FilterEdit::ClearAllColumns { sheet_id, .. }
                                | FilterEdit::Reapply { sheet_id, .. },
                            ) => *sheet_id,
                            Sort(s) => s.sheet_id,
                            _ => unreachable!(),
                        };
                        let r = sort_filter::snapshot(w, live, id, &mut reasons)?;
                        match e {
                            Filter(f) => sort_filter::apply_filter_edit(w, live, f, r, opts)?,
                            Sort(s) => {
                                let (range, row_map) =
                                    sort_filter::apply_sort_edit(w, live, s, r, opts)?;
                                w.record(|index| TraceEvent::Sorted {
                                    index,
                                    sheet_id: id,
                                    range,
                                    row_map: row_map.clone(),
                                });
                                sorted = Some((range, row_map));
                            }
                            _ => unreachable!(),
                        }
                    }
                    Table(t) => {
                        let staged = tables::release_filter(w, live, t, &mut reasons, opts)?;
                        let live = staged.as_ref().unwrap_or(live);
                        let (cells, change) = tables::apply_table_edit(w, live, t, opts)?;
                        outcome.objects.push(change);
                        let next = reader::reload_working(live, w, &w.dirty, w.sst_items_changed)?;
                        let plan = next.plan(&cells, opts, false, false)?;
                        for (&id, writes) in &plan {
                            let writes = writes.iter().filter(|(_, w)| w.replace);
                            let cells: Vec<_> = writes.map(|(&c, _)| (id, c)).collect();
                            // The formulas of a table are its own.
                            targets.formulas.retain(|k| !cells.contains(k));
                            (targets.inputs).extend(cells.into_iter().map(|k| (k, i + 1)));
                        }
                        let out = next
                            .write_plan(w, plan, &CalcDiff::default(), opts, false, false, None)?
                            .outcome;
                        outcome.calc_chain_removed |= out.calc_chain_removed;
                        outcome.edited.extend(out.edited);
                        if let TableEdit::Resize { name, range } = t {
                            // The other filters decide on the rows as the resize leaves them.
                            let next =
                                reader::reload_working(&next, w, &w.dirty, w.sst_items_changed)?;
                            let old = tables::find(live, name)?;
                            let r = sort_filter::snapshot(w, live, old.sheet_id, &mut reasons)?;
                            sort_filter::show_released(w, &next, old, *range, r, opts)?;
                        }
                    }
                    RawSet(op) => {
                        crate::raw::raw_set(w, live, op_index, op, opts)?;
                    }
                    AddPart(op) => crate::raw::add_part(w, live, op_index, op, opts)?,
                    _ => {
                        if let Name(NameEdit::Set { name, .. }) = e {
                            tables::check_unused(w, live, name, None)?;
                        }
                        if let ShiftCells {
                            sheet_id,
                            address,
                            direction,
                        } = e
                        {
                            if !direction.inserts() {
                                let (id, r) = (*sheet_id, *address);
                                sort_filter::release_filters(w, live, id, r, &mut reasons, opts)?;
                            }
                        }
                        w.apply(e, i + 1, opts)?;
                    }
                }
                let mut next = reader::reload_working(live, w, &w.dirty, w.sst_items_changed)?;
                next.manual_rows.clone_from(&live.manual_rows);
                sort_filter::carry_reasons(w, live, &next, e, &mut reasons)?;
                targets.structural(live, &next, e, i + 1, sorted.as_ref())?;
                Ok::<_, XlsxError>(next)
            })();
            let (at, failed) = (failed, &edits[failed]);
            current = Some(step.map_err(|err| {
                if !indexed
                    || matches!(
                        err,
                        XlsxError::MergeDataLoss { .. }
                            | XlsxError::ValidationFailed { .. }
                            | XlsxError::BatchError { .. }
                    )
                {
                    return err;
                }
                if let Ok((id, r)) = target(failed) {
                    return live.edit_error(true, at, id, r, err);
                }
                XlsxError::BatchError {
                    index: at + 1,
                    sheet: String::new(),
                    coord: String::new(),
                    message: err.to_string(),
                }
            })?);
            w.dirty.clear();
            w.sst_items_changed = false;
            i += run;
        }
        w.keys.written.clone_from(&targets.formulas);
        Ok((current.unwrap(), outcome, targets))
    }

    /// How many leading edits are `Set` or `Clear` on disjoint ranges that touch no array
    /// formula, so that one plan gives the same result as applying them in turn.
    fn cell_run(&self, edits: &[XlsxEdit]) -> usize {
        let mut count = 0;
        let mut cells: BTreeSet<(u32, CellCoord)> = BTreeSet::new();
        let mut areas: Vec<(u32, CellRange)> = vec![];
        let mut arrays = BTreeMap::<u32, Vec<CellRange>>::new();
        let overlap = |a: CellRange, b: CellRange| {
            a.start.row <= b.end.row
                && b.start.row <= a.end.row
                && a.start.col <= b.end.col
                && b.start.col <= a.end.col
        };
        for e in edits {
            if !matches!(e, XlsxEdit::Set { .. } | XlsxEdit::Clear { .. }) {
                break;
            }
            let Ok((id, r)) = target(e) else { break };
            let arrays = arrays
                .entry(id)
                .or_insert_with(|| self.array_ranges(id).into_iter().map(|a| a.1).collect());
            if self.sheet(id).is_err()
                || !r.is_valid()
                || arrays.iter().any(|&a| overlap(a, r))
                || areas.iter().any(|&(s, a)| s == id && overlap(a, r))
                || (cells.range((id, r.start)..=(id, r.end))).any(|&(_, c)| contains(r, c))
            {
                break;
            }
            if r.is_single() {
                cells.insert((id, r.start));
            } else {
                areas.push((id, r));
            }
            count += 1;
        }
        count.max(1)
    }

    fn check_objects(
        &self,
        w: &mut WorkingParts,
        edit: &XlsxEdit,
        opts: EditOptions,
    ) -> Result<(), XlsxError> {
        use CommentEdit::*;
        use XlsxEdit::*;
        // Which sheet protection flag restricts each object kind.
        let (id, restricted): (u32, fn(&SheetProtection) -> bool) = match edit {
            Comment(
                SetNote { sheet_id, .. }
                | DeleteNote { sheet_id, .. }
                | StartThread { sheet_id, .. }
                | ReplyThread { sheet_id, .. }
                | EditThread { sheet_id, .. }
                | SetThreadResolved { sheet_id, .. }
                | DeleteThread { sheet_id, .. },
            )
            | Chart(
                ChartEdit::Add { sheet_id, .. }
                | ChartEdit::Update { sheet_id, .. }
                | ChartEdit::Move { sheet_id, .. }
                | ChartEdit::Delete { sheet_id, .. },
            )
            | Sparkline(
                SparklineEdit::Upsert { sheet_id, .. } | SparklineEdit::Delete { sheet_id, .. },
            )
            | Table(TableEdit::Add { sheet_id, .. }) => (*sheet_id, |p| p.objects),
            Table(
                TableEdit::Update { name, .. }
                | TableEdit::Resize { name, .. }
                | TableEdit::Delete { name },
            ) => (tables::find(self, name)?.sheet_id, |p| p.objects),
            ConditionalFormat(
                RuleEdit::Upsert { sheet_id, .. }
                | RuleEdit::Delete { sheet_id, .. }
                | RuleEdit::Reorder { sheet_id, .. },
            ) => (*sheet_id, |p| p.format_cells),
            Validation(
                ValidationEdit::Upsert { sheet_id, .. } | ValidationEdit::Delete { sheet_id, .. },
            )
            | Hyperlink(LinkEdit::Upsert { sheet_id, .. } | LinkEdit::Delete { sheet_id, .. })
            | PageSetup(PageEdit::Set { sheet_id, .. } | PageEdit::Clear { sheet_id, .. }) => {
                (*sheet_id, |_| true)
            }
            _ => return Ok(()),
        };
        let s = self.sheet(id)?;
        let p = &self.parsed[&s.part_path].protection;
        if opts.force_unprotect && self.parsed[&s.part_path].protection_span.is_some() {
            review::apply_protection_edit(
                w,
                self,
                &ProtectionEdit::ClearSheet { sheet_id: id },
                true,
            )?;
        } else if p.protected && restricted(p) {
            return Err(XlsxError::ProtectedSheet {
                sheet: s.name.clone(),
                coord: None,
            });
        }
        Ok(())
    }

    fn format_range(
        &self,
        w: &mut WorkingParts,
        id: u32,
        range: CellRange,
        patch: &StylePatch,
        opts: EditOptions,
    ) -> Result<(), XlsxError> {
        let data = self.check_target(id, range, opts, ClearKind::Formats)?;
        let path = &self.sheet(id)?.part_path;
        let x = w.xml(path)?;
        let relpath = rels_path_for(&self.workbook_part);
        let rels = w.rels(&self.workbook_part)?;
        let style = rels.iter().find(|r| reader::rel_kind(r) == Some("styles"));
        let part = if let Some(rel) = style {
            resolve_rel_target(&self.workbook_part, &rel.target)?
        } else {
            let links = w.xml(&relpath)?;
            let id = w.next_rel_id(&self.workbook_part)?;
            let ns = rel_uri(strict(&x));
            w.put(
                &relpath,
                add_relationship(
                    links.as_bytes(),
                    &id,
                    &format!("{ns}/styles"),
                    "/xl/styles.xml",
                )?,
            );
            reader::STYLES.to_owned()
        };
        let source = w.has(&part).then(|| w.xml(&part)).transpose()?;
        if source.is_none() || style.is_none() {
            if let Some(types) = ensure_content_type_override(
                w.xml(CONTENT_TYPES)?.as_bytes(),
                &part,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
            )? {
                w.put(CONTENT_TYPES, types);
            }
        }
        let mut p = styles::StylePatcher::new(source.as_deref(), &self.styles, patch)?;
        let (full_rows, full_cols) = axes(range);
        // Without edge borders every cell takes the same mask, so whole rows and columns can
        // carry the format instead of their blank cells.
        let uniform = matches!(patch.border_outline, PatchField::Keep)
            && matches!(patch.border_inner, PatchField::Keep);
        let (rows, cols) = match (uniform, full_rows, full_cols) {
            (true, true, true) => (Axis::Existing, Axis::All),
            (true, true, false) => (Axis::All, Axis::Keep),
            (true, false, true) => (Axis::Keep, Axis::All),
            _ => (Axis::Keep, Axis::Keep),
        };
        let edge = |at: CellCoord| {
            [
                at.col == range.start.col,
                at.col == range.end.col,
                at.row == range.start.row,
                at.row == range.end.row,
            ]
        };
        let mut writes = BTreeMap::new();
        let pre = data
            .sheet_data_span
            .as_ref()
            .map_or("", |s| prefix(&x[s.clone()]));
        if (rows, cols) == (Axis::Keep, Axis::Keep) {
            let stored = data.cells_in(range).count() as u64;
            check_format_cells(range.cell_count() - stored)?;
            for row in range.start.row..=range.end.row {
                for col in range.start.col..=range.end.col {
                    let at = CellCoord { row, col };
                    if data.cell(at).is_none() {
                        let base = data.effective_style(at, None).unwrap_or(0);
                        let xf = p.xf(base, p.mask(edge(at)))?;
                        writes.insert(at, format!(r#"<{pre}c r="{at}" s="{xf}"/>"#));
                    }
                }
            }
        } else {
            for (at, xf) in blanks(data, range, rows, cols, &mut |b| {
                p.xf(b.unwrap_or(0), [0; 4])
            })? {
                writes.insert(at, format!(r#"<{pre}c r="{at}" s="{xf}"/>"#));
            }
        }
        for c in data.cells_in(range) {
            let base = data.effective_style(c.coord, c.s).unwrap_or(0);
            let xf = p.xf(base, p.mask(edge(c.coord)))?;
            let mut body = x[c.tag_end..c.span.end].to_string();
            if let Some(r) = &c.is_span {
                body.replace_range(
                    r.start - c.tag_end..r.end - c.tag_end,
                    &styles::patch_inline_rich_runs(&x[r.clone()], patch),
                );
            }
            let new = attribute(&x[c.span.start..c.tag_end], "s", Some(&xf.to_string())) + &body;
            writes.insert(c.coord, new);
        }
        let mut row_styles = BTreeMap::new();
        match rows {
            Axis::All => {
                for r in range.start.row..=range.end.row {
                    let base = data.row_styles.get(&r).copied().unwrap_or(0);
                    row_styles.insert(r, Some(p.xf(base, [0; 4])?));
                }
            }
            Axis::Existing => {
                for (&r, &s) in &data.row_styles {
                    row_styles.insert(r, Some(p.xf(s, [0; 4])?));
                }
            }
            _ => {}
        }
        let mut out = write_rows(&x, data, writes, &row_styles, opts.force_unprotect)?;
        if cols == Axis::All {
            out = crate::struct_edit::edit_cols(&out, range.start.col, range.end.col, |tag| {
                let base = attr(tag, "style").and_then(|s| s.parse().ok());
                let xf = p.xf(base.unwrap_or(0), [0; 4])?;
                Ok(attribute(tag, "style", Some(&xf.to_string())))
            })?;
        }
        w.put(&part, p.finish());
        w.put(path, out);
        Ok(())
    }

    /// Removes the row and column styles that a full-axis format clear covers.
    fn clear_axes(&self, w: &mut WorkingParts, edits: &[XlsxEdit]) -> Result<bool, XlsxError> {
        let mut changed = false;
        for e in edits {
            let XlsxEdit::Clear {
                sheet_id,
                range,
                kind,
            } = e
            else {
                continue;
            };
            if *kind == ClearKind::Contents {
                continue;
            }
            let (rows, cols) = axes(*range);
            let path = &self.sheet(*sheet_id)?.part_path;
            let d = &self.parsed[path];
            let (top, bottom) = (range.start.row, range.end.row);
            let (left, right) = (range.start.col, range.end.col);
            let styled_rows = d.row_styles.range(top..=bottom).next().is_some();
            let styled_cols = d.col_styles.iter().any(|r| r.0 <= right && r.1 >= left);
            // Blanks under row or column styles store `s="0"`, which no cell edit undoes.
            changed |= styled_rows || styled_cols;
            if !(rows || cols) {
                continue;
            }
            let x = w.xml(path)?;
            let mut out = x.clone();
            if rows && styled_rows {
                out = crate::struct_edit::edit_rows(&out, top, bottom, false, |tag| {
                    attribute(&attribute(tag, "s", None), "customFormat", None)
                })?;
            }
            if cols && styled_cols {
                out = crate::struct_edit::edit_cols(&out, left, right, |tag| {
                    Ok(attribute(tag, "style", None))
                })?;
            }
            if out != x {
                w.put(path, out);
            }
        }
        Ok(changed)
    }

    fn sheet(&self, id: u32) -> Result<&SheetInfo, XlsxError> {
        self.info
            .sheets
            .iter()
            .find(|s| s.sheet_id == id)
            .ok_or_else(|| XlsxError::SheetNotFound(id.to_string()))
    }

    pub(crate) fn check_target(
        &self,
        id: u32,
        range: CellRange,
        opts: EditOptions,
        kind: ClearKind,
    ) -> Result<&ParsedSheet, XlsxError> {
        let sheet = self.sheet(id)?;
        if !range.is_valid() {
            return Err(XlsxError::InvalidAddress(address(range)));
        }
        let data = &self.parsed[&sheet.part_path];
        if data.protection.protected && !opts.force_unprotect {
            let locked = if kind != ClearKind::Contents && data.protection.format_cells {
                true
            } else if kind == ClearKind::Formats {
                false
            } else if range.is_single() {
                self.is_cell_locked(&sheet.name, range.start)?
            } else {
                data.any_style_in_range(range, |s| self.styles.locked(s))
            };
            if locked {
                return Err(XlsxError::ProtectedSheet {
                    sheet: sheet.name.clone(),
                    coord: Some(address(range)),
                });
            }
        }
        Ok(data)
    }

    fn plan(
        &self,
        edits: &[XlsxEdit],
        opts: EditOptions,
        indexed: bool,
        detach: bool,
    ) -> Result<Plan, XlsxError> {
        if !edits.is_empty() {
            self.check_signature(opts)?;
        }
        let mut plan = Plan::new();
        for (i, edit) in edits.iter().enumerate() {
            let (id, range) = target(edit)?;
            let result = (|| {
                let kind = if let XlsxEdit::Clear { kind, .. } = edit {
                    *kind
                } else {
                    ClearKind::Contents
                };
                let data = self.check_target(id, range, opts, kind)?;
                let writes = plan.entry(id).or_default();
                match edit {
                    XlsxEdit::Set { coord, value, .. } => {
                        let w = writes.entry(*coord).or_default();
                        w.edit = Some(i);
                        w.replace = true;
                        w.formula = None;
                        let v = match value {
                            EditValue::Number(n) => CellValue::Number(*n),
                            EditValue::Text(s) => CellValue::Text(s.clone()),
                            EditValue::Bool(b) => CellValue::Bool(*b),
                            EditValue::Error(s) => {
                                CellValue::Error(crate::xml_util::error_literal(s, *coord)?.into())
                            }
                            EditValue::Empty => CellValue::Empty,
                            EditValue::Formula(s) => {
                                validate_xml10_str(&coord.to_a1(), s)?;
                                w.formula = Some(formula(s));
                                CellValue::Empty
                            }
                        };
                        validate(&v, *coord)?;
                        w.value = Some(v);
                    }
                    XlsxEdit::Clear { kind, .. } => {
                        // A clear visits stored and pending cells only, even for a whole sheet.
                        if range.is_single() && *kind == ClearKind::Formats {
                            writes.entry(range.start).or_default();
                        }
                        for c in data.cells_in(range) {
                            writes.entry(c.coord).or_default();
                        }
                        // Blanks that would still inherit a row or column style get `s="0"`.
                        let (rows, cols) = match axes(range) {
                            _ if *kind == ClearKind::Contents => (Axis::Keep, Axis::Keep),
                            (r, c) => (Axis::cleared(r), Axis::cleared(c)),
                        };
                        if *kind != ClearKind::Contents {
                            for (at, _) in blanks(data, range, rows, cols, &mut |_| Ok(0))? {
                                writes.entry(at).or_default();
                            }
                        }
                        for (coord, w) in writes.range_mut(range.start..=range.end) {
                            if !contains(range, *coord) {
                                continue;
                            }
                            if changes_contents(edit) || !w.replace {
                                w.edit = Some(i);
                            }
                            if *kind != ClearKind::Contents {
                                w.clear_style = true;
                                w.zero =
                                    inherited(data, *coord, rows, cols).is_some_and(|s| s != 0);
                            }
                            if changes_contents(edit) {
                                w.replace = true;
                                w.formula = None;
                                w.value = Some(CellValue::Empty);
                            }
                        }
                    }
                    _ => return Err(crate::struct_edit::unsupported()),
                }
                Ok::<_, XlsxError>(())
            })();
            result.map_err(|err| self.edit_error(indexed, i, id, range, err))?;
        }
        for (&id, writes) in &mut plan {
            let data = &self.parsed[&self.sheet(id)?.part_path];
            for (anchor, range, dynamic) in self.array_ranges(id) {
                if dynamic && writes.get(&anchor).is_some_and(|a| a.replace) {
                    empty_followers(writes, data, anchor, range);
                } else if dynamic && detach && overwritten(writes, anchor, range) {
                    // The spill ends here, or reopening the file would take the new content for
                    // one of its results. The formula stays and spills again when evaluated.
                    empty_followers(writes, data, anchor, range);
                    let w = writes.entry(anchor).or_default();
                    w.array = Some(CellRange::single(anchor));
                    w.dynamic = true;
                    w.value = Some(CellValue::Empty);
                }
            }
            let sheet = self.sheet(id)?;
            for c in &self.parsed[&sheet.part_path].cells {
                if let Some(FormulaKind::ArrayCse { ref_range: Some(r) }) = c.formula_kind {
                    if let Some(i) = partial_array(edits, id, r) {
                        let range = target(&edits[i])?.1;
                        let err = XlsxError::ArrayFormulaOverlap {
                            sheet: sheet.name.clone(),
                            coord: address(range),
                            range: address(r),
                        };
                        return Err(self.edit_error(indexed, i, id, range, err));
                    }
                }
            }
        }
        Ok(plan)
    }

    fn check_signature(&self, opts: EditOptions) -> Result<(), XlsxError> {
        if self.info.digitally_signed && !opts.strip_signatures {
            if let Some(reason) = self.package.is_digitally_signed()? {
                return Err(OpcError::DigitallySigned(reason).into());
            }
        }
        Ok(())
    }

    fn edit_error(
        &self,
        indexed: bool,
        i: usize,
        id: u32,
        r: CellRange,
        err: XlsxError,
    ) -> XlsxError {
        if !indexed || matches!(err, XlsxError::ValidationFailed { .. }) {
            return err;
        }
        XlsxError::BatchError {
            index: i + 1,
            sheet: self
                .sheet(id)
                .map_or_else(|_| id.to_string(), |s| s.name.clone()),
            coord: address(r),
            message: err.to_string(),
        }
    }

    /// [`Self::edit_error`] at the range of a `Set` or `Clear`.
    pub(crate) fn cell_edit_error(
        &self,
        indexed: bool,
        i: usize,
        edit: &XlsxEdit,
        err: XlsxError,
    ) -> XlsxError {
        match target(edit) {
            Ok((id, r)) => self.edit_error(indexed, i, id, r, err),
            Err(_) => err,
        }
    }

    fn merge_diff(
        &self,
        plan: &mut Plan,
        diff: &CalcDiff,
        opts: EditOptions,
        trusted: Option<&[Spill]>,
    ) -> Result<bool, Keyed> {
        let mut at = None;
        self.merge_updates(plan, diff, opts, trusted, &mut at)
            .map_err(|error| match at {
                Some((sheet_id, coord)) => Keyed::new(error, FailureKey::Cell { sheet_id, coord }),
                None => error.into(),
            })
    }

    /// `at` is the formula cell of the update being merged. Returns whether a spill lost its
    /// result without the diff giving a new one.
    fn merge_updates(
        &self,
        plan: &mut Plan,
        diff: &CalcDiff,
        opts: EditOptions,
        trusted: Option<&[Spill]>,
        at: &mut Option<(u32, CellCoord)>,
    ) -> Result<bool, XlsxError> {
        let trusted = trusted.unwrap_or_default();
        // The stored arrays of each protected sheet the diff writes.
        let protected: BTreeSet<u32> = (diff.updates.iter().map(|u| u.sheet_id))
            .chain(diff.cleared_spills.iter().map(|c| c.0))
            .filter(|&id| {
                !opts.force_unprotect
                    && (self.sheet(id))
                        .is_ok_and(|s| self.parsed[&s.part_path].protection.protected)
            })
            .collect();
        let arrays: BTreeMap<_, _> = (protected.into_iter())
            .map(|id| (id, self.array_ranges(id)))
            .collect();
        let check = |id, at: CellCoord, cache: bool, owner: Option<CellCoord>| {
            let data = &self.parsed[&self.sheet(id)?.part_path];
            if !at.is_valid() {
                return Err(XlsxError::InvalidAddress(at.to_a1()));
            }
            if let Some(stored) = arrays.get(&id) {
                let formula = data.cell(at).is_some_and(|c| c.formula.is_some());
                let member = (stored.iter())
                    .any(|(a, r, _)| *a != at && contains(*r, at) && owner.is_none_or(|o| o == *a));
                let allowed = match owner {
                    // A follower write drops the formula, so it may only claim a stored
                    // member of the same array or a verified spill.
                    Some(a) => {
                        !formula
                            && (member
                                || (trusted.iter())
                                    .any(|&(i, b, r)| i == id && b == a && contains(r, at)))
                    }
                    None => (cache && formula) || member,
                };
                if !allowed {
                    self.check_target(id, CellRange::single(at), opts, ClearKind::Contents)?;
                }
            }
            Ok(())
        };
        for &(id, c) in &diff.cleared_spills {
            *at = Some((id, c));
            check(id, c, false, None)?;
            let w = plan.entry(id).or_default().entry(c).or_default();
            if !w.replace {
                w.replace = true;
                w.value = Some(CellValue::Empty);
            }
        }
        for u in &diff.updates {
            *at = Some((u.sheet_id, u.owner_anchor.unwrap_or(u.coord)));
            let owner = u.owner_anchor.filter(|a| *a != u.coord);
            check(
                u.sheet_id,
                u.coord,
                matches!(u.formula_write, FormulaWriteMode::PreserveExisting),
                owner,
            )?;
            if let Some(anchor) = u.owner_anchor {
                if !anchor.is_valid() {
                    return Err(XlsxError::InvalidAddress(anchor.to_a1()));
                }
            }
            if let Some(r) = u.array_range {
                if !r.is_valid() {
                    return Err(XlsxError::InvalidAddress(address(r)));
                }
                // A grown anchor claims its whole range for later follower writes.
                let grown = arrays.get(&u.sheet_id).is_some_and(|s| {
                    !s.iter().any(|(a, e, _)| {
                        *a == u.coord && contains(*e, r.start) && contains(*e, r.end)
                    })
                });
                let known = (trusted.iter()).any(|&(id, a, t)| {
                    (id, a) == (u.sheet_id, u.coord) && contains(t, r.start) && contains(t, r.end)
                });
                if owner.is_none() && grown && !known {
                    for part in beside(r, u.coord) {
                        self.check_target(u.sheet_id, part, opts, ClearKind::Contents)?;
                    }
                }
            }
            if let Some(v) = &u.value {
                validate(v, u.coord)?;
            }
            let w = plan
                .entry(u.sheet_id)
                .or_default()
                .entry(u.coord)
                .or_default();
            let follower = owner.is_some();
            if let FormulaWriteMode::WriteNormalized(s) = &u.formula_write {
                validate_xml10_str(&u.coord.to_a1(), s)?;
                if w.edit.is_some() && s.starts_with("<inverse ") {
                    w.restore = Some(Attributes::parse(s)?);
                    if w.clear_style && !w.replace && u.value.is_none() {
                        continue;
                    }
                } else if !follower {
                    w.formula = Some(formula(s));
                    w.replace = true;
                }
            }
            if follower {
                w.replace = true;
                w.formula = None;
            } else if u.dynamic_array || u.array_range.is_some() {
                w.array = Some(u.array_range.unwrap_or(CellRange::single(u.coord)));
                w.dynamic = u.dynamic_array;
            }
            w.value = Some(u.value.clone().unwrap_or(CellValue::Empty));
        }
        *at = None;
        let mut detached = false;
        let given: BTreeSet<_> = (diff.updates.iter().map(|u| (u.sheet_id, u.coord)))
            .chain(diff.cleared_spills.iter().copied())
            .collect();
        for (&id, writes) in plan.iter_mut() {
            let data = &self.parsed[&self.sheet(id)?.part_path];
            for (anchor, old, dynamic) in self.array_ranges(id) {
                let own = writes.get(&anchor);
                if !dynamic || old.is_single() || own.is_some_and(|w| w.restore.is_some()) {
                    continue;
                }
                let range = match own {
                    Some(w) if w.replace || w.array.is_some() => w.array,
                    _ if overwritten(writes, anchor, old) => {
                        empty_followers(writes, data, anchor, old);
                        let w = writes.entry(anchor).or_default();
                        w.array = Some(CellRange::single(anchor));
                        w.dynamic = true;
                        detached |= w.value.is_none();
                        w.value.get_or_insert(CellValue::Empty);
                        continue;
                    }
                    // Without results, what an edit empties stays empty.
                    _ if unevaluated(diff) => continue,
                    _ => Some(old),
                };
                // A follower that keeps its value is not in the diff: it must stay in the file.
                let Some(range) = range else { continue };
                for (&c, w) in writes.range_mut(old.start..=old.end) {
                    if c != anchor
                        && contains(old, c)
                        && contains(range, c)
                        && !given.contains(&(id, c))
                        && w.replace
                        && !w.fills()
                    {
                        w.replace = false;
                        w.value = None;
                    }
                }
            }
        }
        for (&id, writes) in plan.iter_mut() {
            let cells = &self.parsed[&self.sheet(id)?.part_path].cells;
            // The reader has already validated each master and translated its followers.
            let split: BTreeSet<_> = cells
                .iter()
                .filter(|c| writes.get(&c.coord).is_some_and(|w| w.replace))
                .filter_map(shared_id)
                .collect();
            if !split.is_empty() {
                for c in cells
                    .iter()
                    .filter(|c| shared_id(c).is_some_and(|si| split.contains(&si)))
                {
                    let w = writes.entry(c.coord).or_default();
                    if !w.replace {
                        w.formula = c.formula.clone();
                        w.replace = true;
                    }
                }
            }
        }
        Ok(detached)
    }

    fn calculate(
        &self,
        edits: &[XlsxEdit],
        plan: &Plan,
        defer: bool,
        indexed: bool,
        opts: EditOptions,
    ) -> Result<CalcDiff, Keyed> {
        if !edits.iter().any(changes_contents) {
            return Ok(CalcDiff::default());
        }
        #[cfg(feature = "calc")]
        if !defer {
            return crate::calc::evaluate_cells(self, edits, indexed);
        }
        let _ = (defer, indexed);
        // What depends on the edit is decided on the cells as the edit leaves them.
        let (live, w) = self.stage_cells(edits, opts)?;
        let mut diff = self.deferred(&live, &w, edits, batch_calc_policy(edits, self))?;
        diff.updates.retain(|u| {
            // A cell the edit rewrites keeps its new content; an empty cache must not replace it.
            let write = (plan.get(&u.sheet_id)).and_then(|m| m.get(&u.coord));
            u.formula_write != FormulaWriteMode::PreserveExisting
                || !write.is_some_and(|w| w.replace)
        });
        Ok(diff)
    }

    /// The workbook with `Set` and `Clear` edits written but nothing evaluated.
    fn stage_cells(
        &self,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<(Self, WorkingParts<'_>), Keyed> {
        let mut w = WorkingParts::new(&self.package);
        let plan = self.plan(edits, opts, false, true)?;
        for (&id, writes) in &plan {
            let formulas = writes.iter().filter(|(_, w)| w.formula.is_some());
            w.keys.written.extend(formulas.map(|(&c, _)| (id, c)));
        }
        let none = CalcDiff::default();
        self.write_plan(&mut w, plan, &none, opts, false, false, None)?;
        let live = reader::reload_working(self, &w, &w.dirty, w.sst_items_changed)?;
        Ok((live, w))
    }

    /// [`Self::stage_cells`] for a session, whose caller checks locks and signatures.
    #[cfg(feature = "calc")]
    pub(crate) fn staged_cells(&self, edits: &[XlsxEdit]) -> Result<Self, Keyed> {
        let opts = EditOptions {
            strip_signatures: true,
            force_unprotect: true,
        };
        Ok(self.stage_cells(edits, opts)?.0)
    }

    /// Clears every result the batch may change instead of evaluating it. With the engine, the
    /// formulas it wrote are still brought into the form Excel stores.
    fn deferred(
        &self,
        live: &Self,
        w: &WorkingParts,
        edits: &[XlsxEdit],
        policy: CalcPolicy,
    ) -> Result<CalcDiff, XlsxError> {
        if policy == CalcPolicy::None {
            return Ok(CalcDiff::default());
        }
        let graph = deps::Graph::new(live);
        let mut dirty = graph.changes(self);
        let hides = |e: &XlsxEdit| {
            matches!(
                e,
                XlsxEdit::Filter(_)
                    | XlsxEdit::Rows(AxisEdit::SetHidden { .. } | AxisEdit::SetCollapsed { .. })
            )
        };
        if edits.iter().any(hides) {
            dirty.extend(graph.visibility());
        }
        if !dirty.is_empty() {
            // Any change may be what a computed reference reads.
            dirty.extend(&graph.computed);
        }
        graph.spread(&mut dirty, &graph.freed(self), &BTreeSet::new());
        let stale = graph.caches(&dirty).into_iter();
        let updates: Vec<_> = stale.map(|(id, c)| cache(id, c, None)).collect();
        #[cfg(feature = "calc")]
        let updates = {
            let mut updates = updates;
            let written = crate::calc::written_formulas(live, w);
            let written = crate::calc::normalized(live, w, &written)?;
            let given: BTreeSet<_> = written.iter().map(|u| (u.sheet_id, u.coord)).collect();
            updates.retain(|u| !given.contains(&(u.sheet_id, u.coord)));
            updates.extend(written);
            updates
        };
        #[cfg(not(feature = "calc"))]
        let _ = w;
        Ok(CalcDiff {
            deferred: true,
            updates,
            ..Default::default()
        })
    }

    #[cfg(feature = "calc")]
    fn scalar_diff(
        &self,
        sheet: &str,
        coord: CellCoord,
        value: &EditValue,
    ) -> Result<CalcDiff, XlsxError> {
        let edit = XlsxEdit::Set {
            sheet_id: reader::sheet_cells(self, sheet)?.0.sheet_id,
            coord,
            value: value.clone(),
        };
        let diff = crate::calc::evaluate_batch(self, &[edit])?;
        let formulas = diff
            .updates
            .into_iter()
            .filter(|u| u.owner_anchor.is_none());
        Ok(CalcDiff {
            deferred: diff.deferred,
            updates: formulas
                .map(|u| cache(u.sheet_id, u.coord, u.value))
                .collect(),
            ..Default::default()
        })
    }

    /// Applies an externally evaluated (or explicitly deferred) batch without invoking an engine.
    pub fn apply_edits_with_diff(
        &self,
        edits: &[XlsxEdit],
        diff: &CalcDiff,
        opts: EditOptions,
    ) -> Result<(Vec<u8>, EditOutcome), XlsxError> {
        let (patch, batch, _) = self.execute(edits, Some(diff), false, false, opts, false)?;
        Ok((self.bytes(&patch)?, batch.outcome))
    }

    /// Applies edits without evaluating: dependent formula caches, including stored
    /// array followers, are cleared and the workbook recalculates on open.
    pub fn apply_edits_deferred_bytes(
        &self,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<(Vec<u8>, EditOutcome), XlsxError> {
        let (patch, batch, _) = self.execute(edits, None, true, false, opts, false)?;
        Ok((self.bytes(&patch)?, batch.outcome))
    }

    /// Applies edits to a copy, requesting recalculation on open when evaluation is deferred.
    pub fn apply_edits_bytes(
        &self,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<(Vec<u8>, EditOutcome), XlsxError> {
        let (patch, outcome) = self.evaluated_patch(edits, opts)?;
        Ok((self.bytes(&patch)?, outcome))
    }

    fn bytes(&self, patch: &PackagePatch) -> Result<Vec<u8>, XlsxError> {
        if patch == &PackagePatch::default() {
            return self.to_zip_bytes();
        }
        Ok(self.package.save_patched_to_bytes(patch)?)
    }

    fn evaluated_patch(
        &self,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<(PackagePatch, EditOutcome), XlsxError> {
        let (patch, batch, _) = self.execute(edits, None, false, false, opts, false)?;
        Ok((patch, batch.outcome))
    }

    /// Atomically saves the same patch used by apply_edits_bytes.
    pub fn apply_edits_save(
        &self,
        dst: impl AsRef<Path>,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<EditOutcome, XlsxError> {
        let (patch, outcome) = self.evaluated_patch(edits, opts)?;
        self.package.save_patched(dst, &patch)?;
        Ok(outcome)
    }

    /// Validate and reload before committing the working copy. A failed edit leaves it intact.
    /// For structural batches an empty diff requests evaluation on the final grid.
    /// Pass a deferred diff to commit without evaluation.
    pub fn apply_in_memory(
        &mut self,
        edits: &[XlsxEdit],
        diff: &CalcDiff,
        opts: EditOptions,
    ) -> Result<AppliedBatch, XlsxError> {
        let (patch, batch, _) = self.execute(edits, Some(diff), false, false, opts, true)?;
        self.commit(patch, batch)
    }

    /// [`Self::apply_in_memory`] without evaluation: dependent caches are cleared and the
    /// workbook recalculates on open. Returns the applied diff for the caller's own model.
    pub fn apply_in_memory_deferred(
        &mut self,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<(AppliedBatch, CalcDiff), XlsxError> {
        let (patch, batch, diff) = self.execute(edits, None, true, false, opts, true)?;
        let diff = diff.into_owned();
        Ok((self.commit(patch, batch)?, diff))
    }

    /// [`Self::apply_in_memory`] for a caller that maps errors back to its edits: `trace` is
    /// replaced, also on failure. A custom validation formula giving an error value is
    /// `UncomputableFormula` with its rule as the key, not `ValidationFailed` for the input.
    pub fn apply_in_memory_traced(
        &mut self,
        edits: &[XlsxEdit],
        diff: &CalcDiff,
        opts: EditOptions,
        trace: &mut EditTrace,
    ) -> Result<AppliedBatch, XlsxError> {
        let (patch, batch, _) = self.traced(trace, |w| {
            self.execute_in(w, edits, Some(diff), false, false, opts, true)
        })?;
        self.commit(patch, batch)
    }

    /// [`Self::apply_in_memory_deferred`] with the trace of [`Self::apply_in_memory_traced`].
    pub fn apply_in_memory_deferred_traced(
        &mut self,
        edits: &[XlsxEdit],
        opts: EditOptions,
        trace: &mut EditTrace,
    ) -> Result<(AppliedBatch, CalcDiff), XlsxError> {
        let (patch, batch, diff) = self.traced(trace, |w| {
            self.execute_in(w, edits, None, true, false, opts, true)
        })?;
        let diff = diff.into_owned();
        Ok((self.commit(patch, batch)?, diff))
    }

    /// Commits an explicit full recalculation such as F9 and clears `fullCalcOnLoad`, which stays
    /// while Excel still has a result to compute.
    pub fn apply_in_memory_recalc(
        &mut self,
        diff: &CalcDiff,
        opts: EditOptions,
    ) -> Result<AppliedBatch, XlsxError> {
        let (patch, batch, _) = self.execute(&[], Some(diff), false, true, opts, true)?;
        self.commit(patch, batch)
    }

    /// Whether the workbook asks to be recalculated when opened.
    pub fn full_calc_on_load(&self) -> bool {
        self.full_calc_on_load
    }

    /// Whether committing a full recalculation that produced `diff` would change nothing.
    pub fn is_calc_noop(&self, diff: &CalcDiff) -> bool {
        diff.updates.is_empty()
            && diff.cleared_spills.is_empty()
            && (!self.full_calc_on_load || diff.deferred)
    }

    fn commit(
        &mut self,
        patch: PackagePatch,
        mut batch: AppliedBatch,
    ) -> Result<AppliedBatch, XlsxError> {
        if patch != PackagePatch::default() {
            let fresh = self.reload(&patch)?;
            if let BatchReplay::PartDelta {
                before,
                after,
                stripped_signatures,
            } = &mut batch.replay
            {
                let mut names: BTreeSet<_> = patch
                    .modified
                    .keys()
                    .chain(&patch.removed)
                    .chain(patch.added.keys())
                    .collect();
                if *stripped_signatures {
                    // Stripping rewrites content types and any relationship part, whatever
                    // case the package stores their names in.
                    names.extend(self.package.entry_names().iter().filter(|n| {
                        !fresh.package.has_part(n)
                            || n.eq_ignore_ascii_case(CONTENT_TYPES)
                            || n.to_ascii_lowercase().ends_with(".rels")
                    }));
                }
                for name in names {
                    let get = |wb: &Self| {
                        wb.package
                            .has_part(name)
                            .then(|| wb.package.read_part(name))
                            .transpose()
                    };
                    let (old, new) = (get(self)?, get(&fresh)?);
                    if old != new {
                        before.insert(name.clone(), old);
                        after.insert(name.clone(), new);
                    }
                }
                let raw: usize = (before.values().chain(after.values()))
                    .flatten()
                    .map(Vec::len)
                    .sum();
                if raw > COMPRESS_DELTA_BYTES {
                    batch.replay = BatchReplay::CompressedPartDelta {
                        before: deflate_parts(before)?,
                        after: deflate_parts(after)?,
                        stripped_signatures: *stripped_signatures,
                    };
                }
            }
            *self = fresh;
        }
        Ok(batch)
    }

    /// Restore a history snapshot against the current package, reloading atomically.
    pub fn apply_part_delta(
        &mut self,
        parts: &BTreeMap<String, Option<Vec<u8>>>,
        strip_signatures: bool,
    ) -> Result<(), XlsxError> {
        self.apply_part_map(parts, strip_signatures)
    }

    /// [`Self::apply_part_delta`] for a [`BatchReplay::CompressedPartDelta`]. Every part
    /// inflates within one shared unpacked budget before any is applied.
    pub fn apply_compressed_part_delta(
        &mut self,
        parts: &BTreeMap<String, Option<Vec<u8>>>,
        strip_signatures: bool,
    ) -> Result<(), XlsxError> {
        use std::io::Read;
        let limit = self.package.config().max_unpacked_bytes;
        let mut rem = limit;
        let mut raw = BTreeMap::new();
        for (name, packed) in parts {
            let mut bytes = None;
            if let Some(packed) = packed {
                let mut out = Vec::new();
                let mut inflate = flate2::read::DeflateDecoder::new(packed.as_slice());
                (inflate.by_ref().take(rem.saturating_add(1)))
                    .read_to_end(&mut out)
                    .map_err(|source| OpcError::Io {
                        path: Some(name.into()),
                        source,
                    })?;
                rem = rem.checked_sub(out.len() as u64).ok_or_else(|| {
                    OpcError::UnpackedBudgetExceeded {
                        entry: name.clone(),
                        limit,
                    }
                })?;
                bytes = Some(out);
            }
            raw.insert(name.clone(), bytes);
        }
        self.apply_part_map(&raw, strip_signatures)
    }

    fn apply_part_map(
        &mut self,
        parts: &BTreeMap<String, Option<Vec<u8>>>,
        strip_signatures: bool,
    ) -> Result<(), XlsxError> {
        let mut patch = self.part_patch(parts)?;
        if strip_signatures && self.info.digitally_signed {
            patch.strip_signatures();
        }
        if patch != PackagePatch::default() {
            *self = self.reload(&patch)?;
        }
        Ok(())
    }

    fn reload(&self, patch: &PackagePatch) -> Result<Self, XlsxError> {
        let mut fresh = reader::load_workbook(self.package.apply_patch_in_memory(patch)?)?;
        // XML stores the union only. Carry manual rows through overlapping filter changes.
        for s in &fresh.info.sheets {
            let view = &fresh.parsed[&s.part_path].view;
            if !view.hidden_rows.is_empty()
                && !view.auto_filters.is_empty()
                && self.sheet(s.sheet_id).is_ok()
            {
                let old = &self.parsed[&self.sheet(s.sheet_id)?.part_path]
                    .view
                    .hidden_rows;
                let mut manual = match self.manual_rows.get(&s.sheet_id) {
                    Some(m) => m.intersection(old).copied().collect(),
                    None => sort_filter::infer_hidden_reasons(self, s.sheet_id)?.manual,
                };
                manual.retain(|r| view.hidden_rows.contains(r));
                if !view.hidden_rows.is_subset(old) {
                    let added = sort_filter::infer_hidden_reasons(&fresh, s.sheet_id)?.manual;
                    manual.extend(added.difference(old));
                }
                fresh.manual_rows.insert(s.sheet_id, manual);
            }
        }
        Ok(fresh)
    }

    /// Serializes the current package without changing the working copy.
    pub fn serialize_working_copy(&self, opts: EditOptions) -> Result<Vec<u8>, XlsxError> {
        Ok(self.apply_edits_bytes(&[], opts)?.0)
    }

    fn part_patch(
        &self,
        parts: &BTreeMap<String, Option<Vec<u8>>>,
    ) -> Result<PackagePatch, XlsxError> {
        let mut patch = PackagePatch::default();
        for (name, bytes) in parts {
            match (self.package.has_part(name), bytes) {
                (true, None) => patch.remove(name),
                (false, Some(data)) => patch.add(name, data.clone()),
                (true, Some(data)) if self.package.read_part(name)? != *data => {
                    patch.replace(name, data.clone())
                }
                _ => continue,
            };
        }
        Ok(patch)
    }

    /// `trusted` lists the engine spills the diff's followers may claim on protected sheets.
    #[allow(clippy::too_many_arguments)]
    fn write_plan(
        &self,
        w: &mut WorkingParts,
        mut plan: Plan,
        diff: &CalcDiff,
        opts: EditOptions,
        inverse: bool,
        structural: bool,
        trusted: Option<&[Spill]>,
    ) -> Result<AppliedBatch, Keyed> {
        if plan.is_empty() && (!diff.updates.is_empty() || !diff.cleared_spills.is_empty()) {
            self.check_signature(opts)?;
        }
        // Recalculation may also touch protected sheets that the user didn't select.
        let targets: BTreeSet<_> = plan.keys().copied().collect();
        let detached = self.merge_diff(&mut plan, diff, opts, trusted)?;
        let changed = structural
            || plan
                .values()
                .flatten()
                .any(|(_, w)| w.replace || w.value.is_some());
        let dynamic = plan.values().flatten().any(|(_, w)| w.dynamic);
        let (chain, cm, strings) = if changed {
            self.related_parts(w, dynamic)?
        } else {
            (false, 0, None)
        };
        let mut batch = CellBatch {
            outcome: EditOutcome {
                objects: Vec::new(),
                edited: Vec::new(),
                recalculated: Vec::new(),
                calc_chain_removed: chain,
                deferred_recalc: changed && (diff.deferred || detached),
                validation_alerts: Vec::new(),
                added_parts: Vec::new(),
            },
            inverse_edits: Vec::new(),
            inverse_calc_diff: CalcDiff::default(),
        };
        if batch.outcome.deferred_recalc {
            self.request_recalc(w)?;
        }
        let mut edited = Vec::new();
        let mut string_delta = 0;
        for (id, writes) in plan {
            let info = self.sheet(id)?;
            let part = &info.part_path;
            let data = &self.parsed[part];
            let xml = w.xml(part)?;
            let cells: BTreeMap<_, _> = data.cells.iter().map(|c| (c.coord, c)).collect();
            if inverse {
                // A newly written CSE must also be undone as a whole, even when its
                // followers had no stored cells. Restore pre-existing followers afterwards.
                for range in writes
                    .values()
                    .filter(|w| !w.dynamic && w.restore.as_ref().is_none_or(|a| a.master.is_none()))
                    .filter_map(|w| w.array)
                {
                    batch.inverse_edits.push(XlsxEdit::Clear {
                        sheet_id: id,
                        range,
                        kind: ClearKind::Contents,
                    });
                    for c in data
                        .cells
                        .iter()
                        .filter(|c| contains(range, c.coord) && !writes.contains_key(&c.coord))
                    {
                        let value = reader::cell_value(self, part, c)?;
                        batch.capture(
                            &xml,
                            id,
                            c.coord,
                            Some(c),
                            &value,
                            &Write {
                                replace: true,
                                ..Default::default()
                            },
                        );
                    }
                }
            }
            let mut replacements = BTreeMap::new();
            let prefix = data
                .sheet_data_span
                .as_ref()
                .map(|span| prefix(&xml[span.clone()]))
                .unwrap_or_default();
            for (coord, w) in writes {
                let old = cells.get(&coord).copied();
                let before = old
                    .map(|c| reader::cell_value(self, part, c))
                    .transpose()?
                    .unwrap_or(CellValue::Empty);
                if inverse {
                    batch.capture(&xml, id, coord, old, &before, &w);
                }
                let change = CellChange {
                    sheet: info.name.clone(),
                    coord,
                    after: w.value.clone().unwrap_or_else(|| before.clone()),
                    before,
                };
                if let Some(i) = w.edit {
                    edited.push((i, change));
                } else if w.value.is_some() {
                    batch.outcome.recalculated.push(change);
                }
                if w.value.is_some() {
                    string_delta +=
                        i64::from(w.restore.as_ref().is_some_and(|a| a.string.is_some()))
                            - i64::from(old.is_some_and(|c| c.t.as_deref() == Some("s")));
                }
                let p = data
                    .rows
                    .get(&coord.row)
                    .map_or(prefix, |r| self::prefix(&xml[r.clone()]));
                let new = write_cell(&xml, p, coord, old, &w, cm)?;
                if old.map_or("", |c| &xml[c.span.clone()]) != new {
                    replacements.insert(coord, new);
                }
            }
            let unprotect = opts.force_unprotect && targets.contains(&id);
            let updated = write_sheet(&xml, data, replacements, unprotect)?;
            if xml != updated {
                w.put(part, updated);
            }
        }
        edited.sort_by_key(|(i, _)| *i);
        batch.outcome.edited = edited.into_iter().map(|(_, c)| c).collect();
        if let Some(part) = strings.filter(|_| string_delta != 0) {
            let xml = w.xml(&part)?;
            let nodes = elements(&xml)?;
            if let Some(root) = nodes.first() {
                if let Some(count) =
                    attr(root.open(&xml), "count").and_then(|v| v.parse::<u32>().ok())
                {
                    let mut out = xml.clone();
                    out.replace_range(
                        root.start..root.body,
                        attribute(
                            root.open(&xml),
                            "count",
                            Some(&(i64::from(count) + string_delta).max(0).to_string()),
                        )
                        .as_str(),
                    );
                    w.put(&part, out);
                }
            }
        }
        let replay = BatchReplay::Edits {
            inverse_edits: batch.inverse_edits,
            inverse_calc_diff: batch.inverse_calc_diff,
        };
        let outcome = batch.outcome;
        Ok(AppliedBatch { outcome, replay })
    }

    fn related_parts(
        &self,
        w: &mut WorkingParts,
        dynamic: bool,
    ) -> Result<(bool, u32, Option<String>), XlsxError> {
        let path = rels_path_for(&self.workbook_part);
        let original_links = w.xml(&path)?.into_bytes();
        let rels = parse_relationships(&path, bitefoundry_opc::strip_utf8_bom(&original_links).0)?;
        let find = |kind: &str| {
            rels.iter().find(|r| {
                !r.target_mode
                    .as_deref()
                    .is_some_and(|m| m.eq_ignore_ascii_case("external"))
                    && r.rel_type
                        .rsplit_once('/')
                        .is_some_and(|(ns, k)| k == kind && matches!(ns, REL | STRICT_REL))
            })
        };
        let resolve = |kind: &str| {
            find(kind)
                .map(|r| resolve_rel_target(&self.workbook_part, &r.target))
                .transpose()
        };
        let chain = find("calcChain");
        let strings = resolve("sharedStrings")?;
        if chain.is_none() && !dynamic {
            return Ok((false, 0, strings));
        }
        let original_types = w.xml(CONTENT_TYPES)?.into_bytes();
        let mut types = original_types.clone();
        let mut links = original_links.clone();
        if let Some(rel) = chain {
            let part = resolve_rel_target(&self.workbook_part, &rel.target)?;
            if w.has(&part) {
                w.remove(&part);
            }
            if let Some(new) = remove_relationship_by_id(&links, &rel.id)? {
                links = new;
            }
            if let Some(new) = remove_content_type_override(&types, &part)? {
                types = new;
            }
        }
        let mut cm = 0;
        if dynamic {
            let ns = find("worksheet")
                .unwrap()
                .rel_type
                .rsplit_once('/')
                .unwrap()
                .0;
            let part = if let Some(p) = resolve("sheetMetadata")? {
                p
            } else {
                let id = (1..)
                    .map(|i| format!("rId{i}"))
                    .find(|id| rels.iter().all(|r| r.id != *id))
                    .unwrap();
                links = add_relationship(
                    &links,
                    &id,
                    &format!("{ns}/sheetMetadata"),
                    "/xl/metadata.xml",
                )?;
                "xl/metadata.xml".to_owned()
            };
            let exists = w.has(&part);
            let xml = if exists {
                w.xml(&part)?
            } else {
                let ns = if ns == STRICT_REL { STRICT } else { MAIN };
                format!(r#"<metadata xmlns="{ns}"></metadata>"#)
            };
            let (updated, index) = metadata(&xml)?;
            cm = index;
            if !exists || updated != xml {
                w.put(&part, updated);
            }
            if let Some(new) = ensure_content_type_override(
                &types,
                &part,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
            )? {
                types = new;
            }
        }
        if links != original_links {
            w.put(&path, links);
        }
        if types != original_types {
            w.put(CONTENT_TYPES, types);
        }
        Ok((chain.is_some(), cm, strings))
    }

    fn legacy(
        &self,
        sheet: &str,
        coord: CellCoord,
        value: EditValue,
    ) -> Result<(PackagePatch, SetCellOutcome), XlsxError> {
        let (info, _) = reader::sheet_cells(self, sheet)?;
        let edit = XlsxEdit::Set {
            sheet_id: info.sheet_id,
            coord,
            value: value.clone(),
        };
        let opts = EditOptions::default();
        let plan = self.plan(&[edit], opts, false, false)?;
        if matches!(value, EditValue::Formula(_)) {
            return Err(XlsxError::UncomputableFormula {
                sheet: sheet.into(),
                coord: coord.to_a1(),
                detail: "set_cell accepts scalar values only".into(),
            });
        }
        #[cfg(feature = "calc")]
        let diff = self.scalar_diff(sheet, coord, &value)?;
        // Legacy no-calc saves leave all other cells and workbook.xml untouched.
        #[cfg(not(feature = "calc"))]
        let diff = CalcDiff::default();
        let mut w = WorkingParts::new(&self.package);
        let mut targets = Targets::default();
        targets.cells(&plan, 0);
        let mut batch = self.write_plan(&mut w, plan, &diff, opts, false, false, None)?;
        targets.finish(&mut w, self, self, &mut batch.outcome)?;
        let patch = self.part_patch(&w.parts)?;
        let EditOutcome {
            mut edited,
            recalculated,
            calc_chain_removed,
            validation_alerts,
            ..
        } = batch.outcome;
        Ok((
            patch,
            SetCellOutcome {
                edited: edited.remove(0),
                recalculated,
                calc_chain_removed,
                validation_alerts,
            },
        ))
    }
}

pub(crate) fn set_cell_bytes(
    wb: &XlsxWorkbook,
    sheet: &str,
    coord: CellCoord,
    value: EditValue,
) -> Result<(Vec<u8>, SetCellOutcome), XlsxError> {
    let (patch, outcome) = wb.legacy(sheet, coord, value)?;
    Ok((wb.bytes(&patch)?, outcome))
}

pub(crate) fn set_cell_save(
    wb: &XlsxWorkbook,
    dst: impl AsRef<Path>,
    sheet: &str,
    coord: CellCoord,
    value: EditValue,
) -> Result<SetCellOutcome, XlsxError> {
    let (patch, outcome) = wb.legacy(sheet, coord, value)?;
    wb.package.save_patched(dst, &patch)?;
    Ok(outcome)
}

// Subtract edit rectangles from the array without enumerating absent cells.
fn partial_array(edits: &[XlsxEdit], id: u32, array: CellRange) -> Option<usize> {
    let mut uncovered = vec![array];
    let mut first = None;
    for (i, e) in edits.iter().enumerate() {
        let (sheet, r) = target(e).ok()?;
        if sheet != id || !changes_contents(e) {
            continue;
        }
        let mut remaining = Vec::new();
        for a in uncovered {
            let top = a.start.row.max(r.start.row);
            let left = a.start.col.max(r.start.col);
            let bottom = a.end.row.min(r.end.row);
            let right = a.end.col.min(r.end.col);
            if top > bottom || left > right {
                remaining.push(a);
                continue;
            }
            first.get_or_insert(i);
            let mut keep = |row, col, last, end| {
                if row <= last && col <= end {
                    remaining.push(CellRange {
                        start: CellCoord { row, col },
                        end: CellCoord {
                            row: last,
                            col: end,
                        },
                    });
                }
            };
            keep(a.start.row, a.start.col, top - 1, a.end.col);
            keep(bottom + 1, a.start.col, a.end.row, a.end.col);
            keep(top, a.start.col, bottom, left - 1);
            keep(top, right + 1, bottom, a.end.col);
        }
        if remaining.is_empty() {
            return None;
        }
        uncovered = remaining;
    }
    first
}

fn shared_id(cell: &RawCell) -> Option<u32> {
    match cell.formula_kind {
        Some(FormulaKind::SharedMaster { si, .. } | FormulaKind::SharedFollower { si }) => Some(si),
        _ => None,
    }
}

/// Whether `diff` only clears results. A deferred one can also hold those the engine did compute.
fn unevaluated(diff: &CalcDiff) -> bool {
    diff.deferred && diff.updates.iter().all(|u| u.value.is_none())
}

pub(crate) fn cache(sheet_id: u32, coord: CellCoord, value: Option<CellValue>) -> CalcCellUpdate {
    CalcCellUpdate {
        sheet_id,
        coord,
        value,
        owner_anchor: None,
        array_range: None,
        dynamic_array: false,
        formula_write: FormulaWriteMode::PreserveExisting,
    }
}

// The scalar edit carries the original formula. For attributes with no scalar representation
// the paired inverse update carries a numeric descriptor followed by an optional inline string.
#[derive(Default)]
struct Attributes {
    style: Option<u32>,
    cm: Option<u32>,
    string: Option<u32>,
    master: Option<u32>,
    follower: Option<u32>,
    inline: Option<String>,
}

impl Attributes {
    fn encode(&self) -> String {
        let mut s = String::from("<inverse ");
        for (key, value) in [
            ("s", self.style),
            ("cm", self.cm),
            ("string", self.string),
            ("master", self.master),
            ("follower", self.follower),
        ] {
            if let Some(n) = value {
                s.push_str(&format!(r#"{key}="{n}" "#));
            }
        }
        s.push_str("/>");
        if let Some(inline) = &self.inline {
            s.push_str(inline);
        }
        s
    }

    fn parse(s: &str) -> Result<Self, XlsxError> {
        // A caller can construct a diff. Only replay one complete <is> element.
        let inline = match s.split_once("/>") {
            Some((_, xml)) if !xml.is_empty() => {
                let mut rd = Reader::from_str(xml);
                rd.config_mut().expand_empty_elements = true;
                let valid = matches!(rd.read_event(), Ok(Event::Start(e))
                    if e.local_name().as_ref() == "is"
                    && rd.read_to_end(e.name()).is_ok()
                    && rd.buffer_position() == xml.len() as u64);
                if !valid {
                    return Err(reader::xml_err("inverse", "invalid inline string"));
                }
                Some(xml.to_owned())
            }
            _ => None,
        };
        let number = |key| {
            attr(s, key)
                .map(str::parse)
                .transpose()
                .map_err(|e| reader::xml_err("inverse", e))
        };
        let attrs = Self {
            style: number("s")?,
            cm: number("cm")?,
            string: number("string")?,
            master: number("master")?,
            follower: number("follower")?,
            inline,
        };
        if attrs.encode() != s {
            return Err(reader::xml_err("inverse", "invalid cell attributes"));
        }
        Ok(attrs)
    }
}

impl CellBatch {
    fn capture(
        &mut self,
        xml: &str,
        sheet_id: u32,
        coord: CellCoord,
        old: Option<&RawCell>,
        before: &CellValue,
        w: &Write,
    ) {
        let mut update = cache(sheet_id, coord, Some(before.clone()));
        if !w.replace && !w.clear_style && w.array.is_none() {
            self.inverse_calc_diff.updates.push(update);
            return;
        }
        let mut attrs = Attributes::default();
        let mut descriptor = w.clear_style || w.restore.is_some() || w.dynamic;
        if !w.replace && w.clear_style && w.value.is_none() {
            attrs.style = old.and_then(|c| c.s);
            attrs.cm = old.and_then(|c| c.cm);
            update.value = None;
            update.formula_write = FormulaWriteMode::WriteNormalized(attrs.encode());
            self.inverse_edits.push(XlsxEdit::Clear {
                sheet_id,
                range: CellRange::single(coord),
                kind: ClearKind::Formats,
            });
            self.inverse_calc_diff.updates.push(update);
            return;
        }
        if let Some(c) = old {
            attrs.style = c.s;
            attrs.cm = c.cm;
            if c.t.as_deref() == Some("s") {
                attrs.string = c.v.as_deref().and_then(|v| v.trim().parse().ok());
                descriptor = true;
            } else if c.t.as_deref() == Some("inlineStr") {
                attrs.inline = c.is_span.clone().map(|span| xml[span].to_owned());
                descriptor |= attrs.inline.is_some();
            }
            match c.formula_kind {
                Some(FormulaKind::SharedMaster { si, ref_range }) => {
                    attrs.master = Some(si);
                    update.array_range = ref_range;
                    descriptor = true;
                }
                Some(FormulaKind::SharedFollower { si }) => {
                    attrs.follower = Some(si);
                    descriptor = true;
                }
                Some(FormulaKind::ArrayCse { ref_range }) => {
                    update.array_range = ref_range.or(Some(CellRange::single(coord)))
                }
                Some(FormulaKind::DynamicArray { ref_range, .. }) => {
                    update.array_range = ref_range;
                    update.dynamic_array = true;
                    descriptor = true;
                }
                _ => {}
            }
        }
        if descriptor {
            update.formula_write = FormulaWriteMode::WriteNormalized(attrs.encode());
        }
        let value = if let Some(f) = old.and_then(|c| c.formula.clone()) {
            EditValue::Formula(f)
        } else {
            match before {
                CellValue::Empty => EditValue::Empty,
                CellValue::Error(s) => EditValue::Error(s.clone()),
                CellValue::Text(s) => EditValue::Text(s.clone()),
                CellValue::Bool(b) => EditValue::Bool(*b),
                CellValue::Number(n) => EditValue::Number(*n),
            }
        };
        self.inverse_edits.push(XlsxEdit::Set {
            sheet_id,
            coord,
            value,
        });
        self.inverse_calc_diff.updates.push(update);
    }
}

fn write_cell(
    xml: &str,
    parent: &str,
    coord: CellCoord,
    old: Option<&RawCell>,
    w: &Write,
    cm: u32,
) -> Result<String, XlsxError> {
    let mut tag = old.map_or_else(
        || format!(r#"<{parent}c r="{coord}"/>"#),
        |c| xml[c.span.start..c.tag_end].to_owned(),
    );
    let p = prefix(&tag).to_string();
    let original = old.and_then(|c| c.formula.as_deref());
    let f = if w.replace {
        w.formula.as_deref()
    } else {
        original
    };
    if w.clear_style {
        tag = attribute(&tag, "s", w.zero.then_some("0"));
    }
    if let Some(a) = &w.restore {
        tag = attribute(&tag, "s", a.style.map(|n| n.to_string()).as_deref());
        tag = attribute(&tag, "cm", a.cm.map(|n| n.to_string()).as_deref());
    } else if w.dynamic {
        tag = attribute(&tag, "cm", Some(&cm.to_string()));
    } else if w.replace
        && old.is_some_and(|c| matches!(c.formula_kind, Some(FormulaKind::DynamicArray { .. })))
    {
        tag = attribute(&tag, "cm", None);
    }
    if !w.replace && w.value.is_none() && w.array.is_none() {
        if let Some(c) = old {
            if c.tag_end < c.span.end {
                return Ok(tag + &xml[c.tag_end..c.span.end]);
            }
        }
    }
    let mut body = String::new();
    if let Some(f) = f {
        let text = xml_escape_text(f);
        if !w.replace && w.array.is_none() {
            body.push_str(&xml[old.unwrap().f_span.clone().unwrap()]);
        } else if let Some(si) = w.restore.as_ref().and_then(|a| a.follower) {
            body = format!(r#"<{p}f t="shared" si="{si}"/>"#);
        } else if let Some(si) = w.restore.as_ref().and_then(|a| a.master) {
            let reference = w
                .array
                .map_or_else(String::new, |r| format!(r#" ref="{}""#, address(r)));
            body = format!(r#"<{p}f t="shared" si="{si}"{reference}>{text}</{p}f>"#);
        } else if let Some(r) = w.array {
            body = format!(r#"<{p}f t="array" ref="{}">{text}</{p}f>"#, address(r));
        } else {
            body = format!("<{p}f>{text}</{p}f>");
        }
    } else if w.array.is_some() {
        return Err(reader::xml_err(
            &coord.to_a1(),
            "array anchor has no formula",
        ));
    }
    if let Some(v) = &w.value {
        let (t, value) = if let Some(i) = w.restore.as_ref().and_then(|a| a.string) {
            (Some("s"), i.to_string())
        } else {
            match v {
                CellValue::Number(n) => (None, n.to_string()),
                CellValue::Bool(b) => (Some("b"), u8::from(*b).to_string()),
                CellValue::Error(e) => (Some("e"), xml_escape_text(e).into_owned()),
                CellValue::Text(s) if f.is_some() => (Some("str"), xml_escape_text(s).into_owned()),
                CellValue::Text(s) => {
                    if let Some(inline) = w.restore.as_ref().and_then(|a| a.inline.as_deref()) {
                        body.push_str(inline);
                    } else {
                        body.push_str(&format!(
                            r#"<{p}is><{p}t xml:space="preserve">{}</{p}t></{p}is>"#,
                            xml_escape_text(&escape_xstring(s))
                        ));
                    }
                    (Some("inlineStr"), String::new())
                }
                CellValue::Empty => (None, String::new()),
            }
        };
        tag = attribute(&tag, "t", t);
        if !value.is_empty() || t == Some("str") {
            body.push_str(&format!("<{p}v>{value}</{p}v>"));
        }
    }
    if let Some(c) = old {
        let mut pos = c.tag_end;
        if pos < c.span.end {
            let end = pos + xml[pos..c.span.end].rfind("</").unwrap();
            let spans = [&c.f_span, &c.v_span, &c.is_span];
            for span in spans.into_iter().flatten() {
                if pos <= span.start {
                    body.push_str(&xml[pos..span.start]);
                    if w.value.is_none() && Some(span) != c.f_span.as_ref() {
                        body.push_str(&xml[span.clone()]);
                    }
                    pos = span.end;
                }
            }
            body.push_str(&xml[pos..end]);
        }
    }
    if body.trim().is_empty() {
        if attribute(&tag, "r", None).trim_end_matches(['>', '/', ' ']) == format!("<{p}c") {
            return Ok(String::new());
        }
        if tag.ends_with("/>") {
            return Ok(tag);
        }
    }
    if tag.ends_with("/>") {
        tag.remove(tag.len() - 2);
    }
    Ok(format!("{tag}{body}</{p}c>"))
}

// Rows and sheetData use the same merge. Insertions are keyed numerically, never by A1 text.
fn merge_children(
    xml: &str,
    name: &str,
    index: Option<u32>,
    existing: &BTreeMap<u32, Range<usize>>,
    pending: BTreeMap<u32, String>,
) -> Result<String, XlsxError> {
    let mut rd = Reader::from_str(xml);
    rd.read_event().map_err(|e| reader::xml_err(name, e))?;
    let start = rd.buffer_position() as usize;
    let mut tag = xml[..start].to_owned();
    let structural = pending
        .iter()
        .any(|(k, v)| !existing.contains_key(k) || v.is_empty());
    if structural && attr(&tag, "r").is_none() {
        if let Some(r) = index {
            tag = attribute(&tag, "r", Some(&r.to_string()));
        }
    }
    let p = prefix(&tag).to_owned();
    let mut changes = Vec::new();
    let mut neighbors = BTreeSet::new();
    for (k, s) in &pending {
        if let Some(span) = existing.get(k) {
            changes.push((span.clone(), s.clone()));
            if !s.is_empty() {
                continue;
            }
        } else {
            let at = existing.range(*k..).next().map_or_else(
                || existing.last_key_value().map_or(start, |(_, r)| r.end),
                |(_, r)| r.start,
            );
            changes.push((at..at, s.clone()));
        }
        neighbors.extend(existing.range(..*k).next_back().map(|(&k, _)| k));
        neighbors.extend(existing.range(k + 1..).next().map(|(&k, _)| k));
    }
    for k in neighbors {
        let span = existing[&k].clone();
        let replacement = pending.get(&k);
        let raw = replacement.map_or(&xml[span.clone()], String::as_str);
        if raw.is_empty() || attr(raw, "r").is_some() {
            continue;
        }
        let r = index.map_or_else(|| k.to_string(), |row| CellCoord { row, col: k }.to_a1());
        let mut rd = Reader::from_str(raw);
        rd.read_event().map_err(|e| reader::xml_err(name, e))?;
        let end = rd.buffer_position() as usize;
        let explicit = attribute(&raw[..end], "r", Some(&r)) + &raw[end..];
        if replacement.is_some() {
            changes.retain(|(r, _)| *r != span);
        }
        changes.push((span, explicit));
    }
    let close = if tag.ends_with("/>") {
        tag.remove(tag.len() - 2);
        format!("</{p}{name}>")
    } else {
        let end = xml.rfind("</").unwrap();
        changes.push((end..xml.len(), String::new()));
        xml[end..].to_owned()
    };
    changes.push((0..start, String::new()));
    let body = splice(xml, changes);
    if index.is_some()
        && body.trim().is_empty()
        && attribute(&tag, "r", None).trim_end_matches(['>', ' ']) == format!("<{p}row")
    {
        return Ok(String::new());
    }
    Ok(tag + &body + &close)
}

fn bounds(coords: impl Iterator<Item = CellCoord>) -> Option<CellRange> {
    coords.map(CellRange::single).reduce(|a, b| CellRange {
        start: CellRange::new(a.start, b.start).start,
        end: CellRange::new(a.end, b.end).end,
    })
}

fn write_sheet(
    xml: &str,
    data: &ParsedSheet,
    cells: BTreeMap<CellCoord, String>,
    unprotect: bool,
) -> Result<String, XlsxError> {
    write_rows(xml, data, cells, &BTreeMap::new(), unprotect)
}

/// Also sets (`Some`) or removes (`None`) the row styles in `styles`.
fn write_rows(
    xml: &str,
    data: &ParsedSheet,
    cells: BTreeMap<CellCoord, String>,
    styles: &BTreeMap<u32, Option<u32>>,
    unprotect: bool,
) -> Result<String, XlsxError> {
    let mut changes = Vec::new();
    if let Some(r) = data.protection_span.clone().filter(|_| unprotect) {
        changes.push((r, String::new()));
    }
    if cells.is_empty() && styles.is_empty() {
        return Ok(splice(xml, changes));
    }
    let span = data
        .sheet_data_span
        .clone()
        .ok_or_else(|| reader::xml_err("worksheet", "missing sheetData"))?;
    let p = prefix(&xml[span.clone()]);
    if let Some(d) = &data.dimension_span {
        let old = bounds(data.cells.iter().map(|c| c.coord));
        let new = bounds(
            data.cells
                .iter()
                .filter(|c| !cells.contains_key(&c.coord))
                .map(|c| c.coord)
                .chain(cells.iter().filter(|(_, s)| !s.is_empty()).map(|(&c, _)| c)),
        );
        if old != new {
            let reference = new.map_or_else(|| "A1".to_owned(), address);
            let raw = &xml[d.clone()];
            if attr(raw, "ref") != Some(&reference) {
                changes.push((d.clone(), attribute(raw, "ref", Some(&reference))));
            }
        }
    }
    let mut by_row: BTreeMap<u32, BTreeMap<u32, String>> = BTreeMap::new();
    for (coord, s) in cells {
        by_row.entry(coord.row).or_default().insert(coord.col, s);
    }
    for &r in styles.keys() {
        by_row.entry(r).or_default();
    }
    let mut stored: BTreeMap<u32, BTreeMap<u32, Range<usize>>> = BTreeMap::new();
    for c in &data.cells {
        if by_row.contains_key(&c.coord.row) {
            let base = data.rows[&c.coord.row].start;
            stored
                .entry(c.coord.row)
                .or_default()
                .insert(c.coord.col, c.span.start - base..c.span.end - base);
        }
    }
    let mut rows = BTreeMap::new();
    for (r, pending) in by_row {
        let style = styles.get(&r);
        let mut row = if let Some(range) = data.rows.get(&r) {
            if pending.is_empty() {
                xml[range.clone()].to_owned()
            } else {
                merge_children(
                    &xml[range.clone()],
                    "row",
                    Some(r),
                    &stored.remove(&r).unwrap_or_default(),
                    pending,
                )?
            }
        } else if pending.is_empty() && style.is_none_or(Option::is_none) {
            continue;
        } else {
            let body: String = pending.into_values().collect();
            format!(r#"<{p}row r="{r}">{body}</{p}row>"#)
        };
        if let Some(s) = style {
            if row.is_empty() {
                row = format!(r#"<{p}row r="{r}"/>"#);
            }
            let mut rd = Reader::from_str(&row);
            rd.read_event().map_err(|e| reader::xml_err("row", e))?;
            let end = rd.buffer_position() as usize;
            let mut tag = row[..end].to_owned();
            if attr(&tag, "r").is_none() {
                tag = attribute(&tag, "r", Some(&r.to_string()));
            }
            let s = s.map(|s| s.to_string());
            tag = attribute(&tag, "s", s.as_deref());
            tag = attribute(&tag, "customFormat", s.as_ref().map(|_| "1"));
            row.replace_range(..end, &tag);
        }
        rows.insert(r, row);
    }
    let existing = data
        .rows
        .iter()
        .map(|(&i, r)| (i, r.start - span.start..r.end - span.start))
        .collect();
    let sheet = merge_children(&xml[span.clone()], "sheetData", None, &existing, rows)?;
    changes.push((span, sheet));
    Ok(splice(xml, changes))
}

/// Sets or clears `calcPr@fullCalcOnLoad`.
fn calc_on_load(xml: &str, on: bool) -> Result<String, XlsxError> {
    let nodes = elements(xml)?;
    let root = &nodes[0];
    let mut result = xml.to_owned();
    if let Some(n) = root.children(&nodes, "calcPr").next() {
        result.replace_range(
            n.start..n.body,
            &attribute(n.open(xml), "fullCalcOnLoad", on.then_some("1")),
        );
    } else if on {
        let at = nodes
            .iter()
            .find(|n| {
                n.depth == 1
                    && matches!(
                        n.name.as_str(),
                        "oleSize"
                            | "customWorkbookViews"
                            | "pivotCaches"
                            | "smartTagPr"
                            | "smartTagTypes"
                            | "webPublishing"
                            | "fileRecoveryPr"
                            | "webPublishObjects"
                            | "extLst"
                    )
            })
            .map_or(root.close, |n| n.start);
        result.insert_str(
            at,
            &format!(r#"<{}calcPr fullCalcOnLoad="1"/>"#, prefix(root.open(xml))),
        );
    }
    Ok(result)
}

fn metadata(xml: &str) -> Result<(String, u32), XlsxError> {
    let nodes = elements(xml)?;
    let root = nodes
        .first()
        .ok_or_else(|| reader::xml_err("metadata", "missing root"))?;
    let p = prefix(root.open(xml));
    if root.open(xml).ends_with("/>") {
        return metadata(&format!(
            "{}></{p}metadata>{}",
            &xml[..root.body - 2],
            &xml[root.end..]
        ));
    }
    let mut changes = Vec::new();
    let mut append =
        |name: &str, node: Option<&Element>, count: usize, body: String, following: &[&str]| {
            if let Some(n) = node {
                let mut tag = attribute(n.open(xml), "count", Some(&count.to_string()));
                if tag.ends_with("/>") {
                    tag.remove(tag.len() - 2);
                    changes.push((
                        n.start..n.end,
                        format!("{tag}{body}</{}{name}>", prefix(&tag)),
                    ));
                } else {
                    changes.push((n.start..n.body, tag));
                    changes.push((n.close..n.close, body));
                }
            } else {
                let at = nodes
                    .iter()
                    .find(|n| n.depth == 1 && following.contains(&n.name.as_str()))
                    .map_or(root.close, |n| n.start);
                let extra = if name == "futureMetadata" {
                    r#" name="XLDAPR""#
                } else {
                    ""
                };
                changes.push((
                    at..at,
                    format!(r#"<{p}{name}{extra} count="{count}">{body}</{p}{name}>"#),
                ));
            }
        };
    let types = root.children(&nodes, "metadataTypes").next();
    let list: Vec<_> = types
        .into_iter()
        .flat_map(|n| n.children(&nodes, "metadataType"))
        .collect();
    let kind = if let Some(i) = list
        .iter()
        .position(|n| attr(n.open(xml), "name") == Some("XLDAPR"))
    {
        i + 1
    } else {
        append(
            "metadataTypes",
            types,
            list.len() + 1,
            format!(
                r#"<{p}metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>"#
            ),
            &[
                "metadataStrings",
                "mdxMetadata",
                "futureMetadata",
                "cellMetadata",
                "valueMetadata",
                "extLst",
            ],
        );
        list.len() + 1
    };
    let future = root
        .children(&nodes, "futureMetadata")
        .find(|n| attr(n.open(xml), "name") == Some("XLDAPR"));
    let blocks: Vec<_> = future
        .into_iter()
        .flat_map(|n| n.children(&nodes, "bk"))
        .collect();
    let index = if let Some(i) = blocks.iter().position(|b| {
        nodes.iter().any(|n| {
            n.start >= b.body
                && n.end <= b.close
                && n.name == "dynamicArrayProperties"
                && !matches!(attr(n.open(xml), "fDynamic"), Some("0" | "false"))
        })
    }) {
        i
    } else {
        append(
            "futureMetadata",
            future,
            blocks.len() + 1,
            format!(
                r#"<{p}bk><{p}extLst><{p}ext uri="{{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}}"><xda:dynamicArrayProperties xmlns:xda="{XDA}" fDynamic="1" fCollapsed="0"/></{p}ext></{p}extLst></{p}bk>"#
            ),
            &["cellMetadata", "valueMetadata", "extLst"],
        );
        blocks.len()
    };
    let cells = root.children(&nodes, "cellMetadata").next();
    let records: Vec<_> = cells
        .into_iter()
        .flat_map(|n| n.children(&nodes, "bk"))
        .collect();
    let cm = if let Some(i) = records.iter().position(|b| {
        b.children(&nodes, "rc").any(|n| {
            attr(n.open(xml), "t") == Some(&kind.to_string())
                && attr(n.open(xml), "v").unwrap_or("0") == index.to_string()
        })
    }) {
        i + 1
    } else {
        append(
            "cellMetadata",
            cells,
            records.len() + 1,
            format!(r#"<{p}bk><{p}rc t="{kind}" v="{index}"/></{p}bk>"#),
            &["valueMetadata", "extLst"],
        );
        records.len() + 1
    };
    Ok((splice(xml, changes), cm as u32))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn metadata_edits_only_require_calculation_when_mixed_with_values() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let coord = CellCoord::new(1, 1).unwrap();
        let mut edits = vec![
            XlsxEdit::ConditionalFormat(RuleEdit::Delete {
                sheet_id: 1,
                id: "r".into(),
            }),
            XlsxEdit::Validation(ValidationEdit::Delete {
                sheet_id: 1,
                id: "v".into(),
            }),
            XlsxEdit::Comment(CommentEdit::DeleteNote { sheet_id: 1, coord }),
            XlsxEdit::Hyperlink(LinkEdit::Delete {
                sheet_id: 1,
                range: CellRange::single(coord),
            }),
            XlsxEdit::Chart(ChartEdit::Delete {
                sheet_id: 1,
                id: "c".into(),
            }),
            XlsxEdit::Sparkline(SparklineEdit::Delete { sheet_id: 1, coord }),
            XlsxEdit::PageSetup(PageEdit::Clear { sheet_id: 1 }),
            XlsxEdit::Protection(ProtectionEdit::ClearWorkbook),
        ];
        assert!(batch_calc_policy(&edits, &wb) == CalcPolicy::None);
        edits.push(XlsxEdit::Set {
            sheet_id: 1,
            coord,
            value: EditValue::Number(3.0),
        });
        assert!(batch_calc_policy(&edits, &wb) == CalcPolicy::Full);
    }

    #[test]
    fn validation_errors_retain_their_original_index_and_address() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let err = XlsxError::ValidationFailed {
            index: 4,
            sheet: "Sheet1".into(),
            coord: "C5".into(),
            style: ValidationAlert::Stop,
            title: Some("Limit".into()),
            message: "Too high".into(),
        };
        let err = wb.edit_error(true, 0, 1, CellRange::parse("A1").unwrap(), err);
        assert!(matches!(err, XlsxError::ValidationFailed { index: 4, .. }));
        assert_eq!(
            err.to_string(),
            "edit 4 (Sheet1!C5): validation Stop: Limit: Too high"
        );
    }

    #[test]
    fn restored_signed_overlay_reads_every_original_part() {
        let blank = XlsxWorkbook::create_blank().unwrap();
        let sig = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature";
        let rels = add_relationship(
            &blank.package.read_part("_rels/.rels").unwrap(),
            "rIdSig",
            &format!("{sig}/origin"),
            "_xmlsignatures/origin.sigs",
        )
        .unwrap();
        let types = blank.package.read_part_xml_utf8(CONTENT_TYPES).unwrap();
        let types = types.replace(
            "</Types>",
            r#"<Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/><Override PartName="/_xmlsignatures/sig1.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/></Types>"#,
        );
        let mut patch = PackagePatch::default();
        patch
            .replace("_rels/.rels", rels)
            .replace(CONTENT_TYPES, types)
            .add("_xmlsignatures/origin.sigs", Vec::new())
            .add("_xmlsignatures/sig1.xml", b"<Signature/>".to_vec());
        let signed = blank.package.save_patched_to_bytes(&patch).unwrap();
        let mut wb = XlsxWorkbook::from_bytes(signed, Default::default()).unwrap();
        let original = std::sync::Arc::clone(&wb.package);
        let strip = EditOptions {
            strip_signatures: true,
            ..Default::default()
        };
        let freeze = XlsxEdit::Freeze(PaneEdit::Freeze {
            sheet_id: 1,
            rows: 1,
            cols: 0,
        });
        let batch = wb
            .apply_in_memory(&[freeze], &CalcDiff::default(), strip)
            .unwrap();
        assert!(!wb.info().digitally_signed);
        let BatchReplay::PartDelta { before, .. } = batch.replay else {
            panic!("expected part delta")
        };
        wb.apply_part_delta(&before, false).unwrap();
        assert!(wb.has_overlay() && wb.info().digitally_signed);
        assert!(matches!(
            wb.to_zip_bytes(),
            Err(XlsxError::Opc(OpcError::DigitallySigned(_)))
        ));
        let names = |p: &bitefoundry_opc::OpcPackage| {
            p.entry_names().iter().cloned().collect::<BTreeSet<_>>()
        };
        assert_eq!(names(&wb.package), names(&original));
        for name in original.entry_names() {
            let (restored, signed) = (wb.package.read_part(name), original.read_part(name));
            assert_eq!(restored.unwrap(), signed.unwrap(), "{name}");
        }
    }

    fn sheet_book(content: &str) -> XlsxWorkbook {
        let package = crate::reader::create_blank_package().unwrap();
        let mut patch = PackagePatch::default();
        let main = crate::reader::MAIN;
        let sheet = format!(r#"<worksheet xmlns="{main}">{content}</worksheet>"#);
        patch.replace("xl/worksheets/sheet1.xml", sheet);
        let bytes = package.save_patched_to_bytes(&patch).unwrap();
        XlsxWorkbook::from_bytes(bytes, Default::default()).unwrap()
    }

    fn protected_book(rows: &str) -> XlsxWorkbook {
        sheet_book(&format!(
            r#"<sheetData>{rows}</sheetData><sheetProtection sheet="1"/>"#
        ))
    }

    fn at(s: &str) -> CellCoord {
        CellCoord::from_a1(s).unwrap()
    }

    fn update(s: &str, owner: Option<&str>, range: Option<&str>) -> CalcCellUpdate {
        CalcCellUpdate {
            sheet_id: 1,
            coord: at(s),
            value: Some(CellValue::Number(1.0)),
            owner_anchor: owner.map(at),
            array_range: range.map(|r| CellRange::parse(r).unwrap()),
            dynamic_array: false,
            formula_write: FormulaWriteMode::PreserveExisting,
        }
    }

    #[test]
    fn supplied_spills_claim_only_stored_or_verified_locked_cells() {
        let wb = protected_book(
            r#"<row r="1"><c r="A1"><f t="array" ref="A1:A2">ROW(A1:A2)</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="4"><c r="A4"><f>1+1</f><v>2</v></c></row>"#,
        );
        let run = |updates: Vec<CalcCellUpdate>, cleared: Vec<(u32, CellCoord)>| {
            let diff = CalcDiff {
                updates,
                cleared_spills: cleared,
                deferred: false,
            };
            wb.apply_edits_with_diff(&[], &diff, EditOptions::default())
        };
        let locked = |r: Result<_, XlsxError>| matches!(r, Err(XlsxError::ProtectedSheet { .. }));
        run(
            vec![
                update("A1", None, Some("A1:A2")),
                update("A2", Some("A1"), None),
            ],
            vec![],
        )
        .unwrap();
        run(vec![], vec![(1, at("A2"))]).unwrap();
        // Growing the anchor alone would let a later diff claim A3.
        assert!(locked(run(vec![update("A1", None, Some("A1:A3"))], vec![])));
        assert!(locked(run(vec![update("A5", Some("A1"), None)], vec![])));
        // A follower write never replaces a stored formula.
        assert!(locked(run(vec![update("A4", Some("A1"), None)], vec![])));
        let force = EditOptions {
            force_unprotect: true,
            ..Default::default()
        };
        let diff = CalcDiff {
            updates: vec![update("A5", Some("A1"), None)],
            ..Default::default()
        };
        wb.apply_edits_with_diff(&[], &diff, force).unwrap();
    }

    #[cfg(feature = "calc")]
    #[test]
    fn engine_spills_verify_a_supplied_full_recalculation() {
        let blank = XlsxWorkbook::create_blank().unwrap();
        let edit = XlsxEdit::Set {
            sheet_id: 1,
            coord: at("A1"),
            value: EditValue::Formula("=SEQUENCE(2)".into()),
        };
        let (bytes, _) = blank
            .apply_edits_bytes(&[edit], EditOptions::default())
            .unwrap();
        let stored = XlsxWorkbook::from_bytes(bytes, Default::default()).unwrap();
        let path = "xl/worksheets/sheet1.xml";
        let xml = stored.package.read_part_xml_utf8(path).unwrap();
        assert!(xml.contains("SEQUENCE(2)"));
        let xml = (xml.replace("SEQUENCE(2)", "SEQUENCE(3)")).replace(
            "</sheetData>",
            r#"</sheetData><sheetProtection sheet="1"/>"#,
        );
        let mut patch = PackagePatch::default();
        patch.replace(path, xml);
        let bytes = stored.package.save_patched_to_bytes(&patch).unwrap();
        let wb = XlsxWorkbook::from_bytes(bytes, Default::default()).unwrap();
        let diff = crate::calc::CalcSession::open(&wb)
            .unwrap()
            .recalculate_all(&wb)
            .unwrap();
        assert!(diff.updates.iter().any(|u| u.coord == at("A3")));
        wb.apply_edits_with_diff(&[], &diff, EditOptions::default())
            .unwrap();
        let mut forged = diff.clone();
        for u in &mut forged.updates {
            if u.coord == at("A1") {
                u.array_range = CellRange::parse("A1:A4");
            }
        }
        forged.updates.push(update("A4", Some("A1"), None));
        assert!(matches!(
            wb.apply_edits_with_diff(&[], &forged, EditOptions::default()),
            Err(XlsxError::ProtectedSheet { .. })
        ));
    }

    #[test]
    fn deferred_commits_request_and_explicit_recalc_clears_full_calc_on_load() {
        let mut wb = protected_book(r#"<row r="1"><c r="B1"><f>A1*2</f><v>4</v></c></row>"#);
        let opts = EditOptions {
            force_unprotect: true,
            ..Default::default()
        };
        let book = |wb: &XlsxWorkbook| wb.package.read_part_xml_utf8(&wb.workbook_part).unwrap();
        assert!(!wb.full_calc_on_load() && wb.is_calc_noop(&CalcDiff::default()));
        let set = XlsxEdit::Set {
            sheet_id: 1,
            coord: at("A1"),
            value: EditValue::Number(3.0),
        };
        let (batch, diff) = wb.apply_in_memory_deferred(&[set], opts).unwrap();
        assert!(diff
            .updates
            .iter()
            .any(|u| u.coord == at("B1") && u.value.is_none()));
        assert!(wb.full_calc_on_load() && book(&wb).contains(r#"fullCalcOnLoad="1""#));
        assert!(!wb.is_calc_noop(&CalcDiff::default()));
        let BatchReplay::PartDelta { before, after, .. } = batch.replay else {
            panic!("expected part delta")
        };
        // An ordinary empty batch keeps the request.
        let (bytes, _) = wb.apply_edits_bytes(&[], opts).unwrap();
        assert!(XlsxWorkbook::from_bytes(bytes, Default::default())
            .unwrap()
            .full_calc_on_load());
        wb.apply_part_delta(&before, false).unwrap();
        assert!(!wb.full_calc_on_load());
        wb.apply_part_delta(&after, false).unwrap();
        assert!(wb.full_calc_on_load());
        let batch = wb
            .apply_in_memory_recalc(&CalcDiff::default(), opts)
            .unwrap();
        assert!(matches!(batch.replay, BatchReplay::PartDelta { .. }));
        assert!(!wb.full_calc_on_load() && !book(&wb).contains("fullCalcOnLoad"));
        assert!(wb.is_calc_noop(&CalcDiff::default()));
    }

    #[test]
    fn uppercase_root_relationships_open_and_undo() {
        let package = crate::reader::create_blank_package().unwrap();
        let rels = package.read_part("_rels/.rels").unwrap();
        let mut patch = PackagePatch::default();
        patch.remove("_rels/.rels").add("_RELS/.RELS", rels);
        let bytes = package.save_patched_to_bytes(&patch).unwrap();
        let mut wb = XlsxWorkbook::from_bytes(bytes, Default::default()).unwrap();
        assert_eq!(wb.info().sheets.len(), 1);
        let original = std::sync::Arc::clone(&wb.package);
        let freeze = XlsxEdit::Freeze(PaneEdit::Freeze {
            sheet_id: 1,
            rows: 1,
            cols: 0,
        });
        let batch = wb
            .apply_in_memory(&[freeze], &CalcDiff::default(), EditOptions::default())
            .unwrap();
        let BatchReplay::PartDelta { before, .. } = batch.replay else {
            panic!("expected part delta")
        };
        assert!(wb.package.has_part("_RELS/.RELS"));
        wb.apply_part_delta(&before, false).unwrap();
        for name in original.entry_names() {
            let (restored, old) = (wb.package.read_part(name), original.read_part(name));
            assert_eq!(restored.unwrap(), old.unwrap(), "{name}");
        }
    }

    #[test]
    fn signed_uppercase_root_rels_refuse_strip_reopen_and_undo() {
        const SIG_ORIGIN: &str =
            "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
        let package = crate::reader::create_blank_package().unwrap();
        let rels = package.read_part("_rels/.rels").unwrap();
        let signed_rels =
            bitefoundry_opc::add_relationship(&rels, "rIdSig", SIG_ORIGIN, "custom/origin.sigs")
                .unwrap();
        let mut patch = PackagePatch::default();
        patch
            .remove("_rels/.rels")
            .add("_RELS/.RELS", signed_rels)
            .add("custom/origin.sigs", b"<origin/>".to_vec());
        let bytes = package.save_patched_to_bytes(&patch).unwrap();
        let mut wb = XlsxWorkbook::from_bytes(bytes, Default::default()).unwrap();
        let original = std::sync::Arc::clone(&wb.package);
        let freeze = [XlsxEdit::Freeze(PaneEdit::Freeze {
            sheet_id: 1,
            rows: 1,
            cols: 0,
        })];
        let err = wb.apply_in_memory(&freeze, &CalcDiff::default(), EditOptions::default());
        assert!(
            matches!(
                err,
                Err(XlsxError::Opc(bitefoundry_opc::OpcError::DigitallySigned(
                    _
                )))
            ),
            "{err:?}"
        );
        let strip = EditOptions {
            strip_signatures: true,
            ..EditOptions::default()
        };
        let batch = wb
            .apply_in_memory(&freeze, &CalcDiff::default(), strip)
            .unwrap();
        assert!(!wb.package.has_part("custom/origin.sigs"));
        let stripped_rels =
            String::from_utf8(wb.package.read_part("_RELS/.RELS").unwrap()).unwrap();
        assert!(!stripped_rels.contains("origin.sigs"));
        let saved = wb.to_zip_bytes().unwrap();
        let reopened = XlsxWorkbook::from_bytes(saved, Default::default()).unwrap();
        assert!(!reopened.package.has_part("custom/origin.sigs"));
        let BatchReplay::PartDelta { before, .. } = batch.replay else {
            panic!("expected part delta")
        };
        wb.apply_part_delta(&before, false).unwrap();
        for name in original.entry_names() {
            let (restored, old) = (wb.package.read_part(name), original.read_part(name));
            assert_eq!(restored.unwrap(), old.unwrap(), "{name}");
        }
    }

    #[test]
    fn data_tables_keep_formula_and_cache_through_edits_and_undo() {
        let table =
            r#"<c r="B1"><f t="dataTable" ref="B1:B2" dt2D="0" dtr="0" r1="A1"/><v>5</v></c>"#;
        let mut wb = sheet_book(&format!(
            r#"<sheetData><row r="1"><c r="A1"><v>2</v></c>{table}</row><row r="2"><c r="B2"><f>A1*3</f><v>6</v></c></row></sheetData>"#
        ));
        let sheet = |wb: &XlsxWorkbook| {
            (wb.package.read_part_xml_utf8("xl/worksheets/sheet1.xml")).unwrap()
        };
        let set = |a, n| XlsxEdit::Set {
            sheet_id: 1,
            coord: at(a),
            value: EditValue::Number(n),
        };
        #[cfg(feature = "calc")]
        {
            let session = crate::calc::CalcSession::open(&wb).unwrap();
            assert!(session.spill_owners().is_empty());
        }
        let (bytes, _) = wb
            .apply_edits_bytes(&[set("A1", 4.0)], Default::default())
            .unwrap();
        let edited = XlsxWorkbook::from_bytes(bytes, Default::default()).unwrap();
        assert!(sheet(&edited).contains(table), "{}", sheet(&edited));
        let opts = EditOptions::default();
        let batch = (wb.apply_in_memory(&[set("B1", 9.0)], &CalcDiff::default(), opts)).unwrap();
        assert!(!sheet(&wb).contains("dataTable"));
        let BatchReplay::PartDelta { before, .. } = batch.replay else {
            panic!("expected part delta")
        };
        wb.apply_part_delta(&before, false).unwrap();
        assert!(sheet(&wb).contains(table));
    }
}
