//! Batch editing of existing SpreadsheetML parts using original byte offsets.
use crate::reader::{self, ParsedSheet, RawCell};
use crate::types::*;
use crate::xml_util::{escape_xstring, validate_xml10_str, xml_escape_text};
use crate::XlsxWorkbook;
use bitefoundry_opc::{
    add_relationship, ensure_content_type_override, parse_relationships, rels_path_for,
    remove_content_type_override, remove_relationship_by_id, resolve_rel_target, OpcConfig,
    OpcError, PackagePatch,
};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::{NsReader, Reader};
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;
use std::path::Path;

const CONTENT_TYPES: &str = "[Content_Types].xml";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const XDA: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";

/// Replay both inverse fields together with apply_in_memory to undo (or redo).
#[derive(Debug, Clone, PartialEq)]
pub struct AppliedBatch {
    pub outcome: EditOutcome,
    pub inverse_edits: Vec<XlsxEdit>,
    pub inverse_calc_diff: CalcDiff,
}

#[derive(Default)]
struct Write {
    edit: Option<usize>,
    clear_style: bool,
    replace: bool,
    formula: Option<String>,
    value: Option<CellValue>,
    array: Option<CellRange>,
    dynamic: bool,
    restore: Option<Attributes>,
}

type Writes = BTreeMap<CellCoord, Write>;
type Plan = BTreeMap<u32, Writes>;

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

fn target(edit: &XlsxEdit) -> (u32, CellRange) {
    match edit {
        XlsxEdit::Set {
            sheet_id, coord, ..
        } => (*sheet_id, CellRange::single(*coord)),
        XlsxEdit::Clear {
            sheet_id, range, ..
        } => (*sheet_id, *range),
    }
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

impl XlsxWorkbook {
    fn sheet(&self, id: u32) -> Result<&SheetInfo, XlsxError> {
        self.info
            .sheets
            .iter()
            .find(|s| s.sheet_id == id)
            .ok_or_else(|| XlsxError::SheetNotFound(id.to_string()))
    }

    fn check_target(
        &self,
        id: u32,
        range: CellRange,
        opts: EditOptions,
    ) -> Result<&ParsedSheet, XlsxError> {
        let sheet = self.sheet(id)?;
        if !range.is_valid() {
            return Err(XlsxError::InvalidAddress(address(range)));
        }
        let data = &self.parsed[&sheet.part_path];
        if data.protection.protected && !opts.force_unprotect {
            let locked = if range.is_single() {
                self.is_cell_locked(&sheet.name, range.start)?
            } else {
                let mut count = 0;
                let locked = data
                    .cells
                    .iter()
                    .filter(|c| contains(range, c.coord))
                    .any(|c| {
                        count += 1;
                        self.styles.locked(c.s)
                    });
                locked || (count < range.cell_count() && self.styles.locked(None))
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
    ) -> Result<Plan, XlsxError> {
        if !edits.is_empty() {
            self.check_signature(opts)?;
        }
        let mut plan = Plan::new();
        for (i, edit) in edits.iter().enumerate() {
            let (id, range) = target(edit);
            let result = (|| {
                let data = self.check_target(id, range, opts)?;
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
                        for c in data.cells.iter().filter(|c| contains(range, c.coord)) {
                            writes.entry(c.coord).or_default();
                        }
                        for (coord, w) in writes.range_mut(range.start..=range.end) {
                            if !contains(range, *coord) {
                                continue;
                            }
                            w.edit = Some(i);
                            w.clear_style |= *kind != ClearKind::Contents;
                            if changes_contents(edit) {
                                w.replace = true;
                                w.formula = None;
                                w.value = Some(CellValue::Empty);
                            }
                        }
                    }
                }
                Ok::<_, XlsxError>(())
            })();
            result.map_err(|err| self.edit_error(indexed, i, id, range, err))?;
        }
        for &id in plan.keys() {
            let sheet = self.sheet(id)?;
            for c in &self.parsed[&sheet.part_path].cells {
                if let Some(FormulaKind::ArrayCse { ref_range: Some(r) }) = c.formula_kind {
                    if let Some(i) = partial_array(edits, id, r) {
                        let range = target(&edits[i]).1;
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
        if !indexed {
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

    fn merge_diff(
        &self,
        plan: &mut Plan,
        diff: &CalcDiff,
        opts: EditOptions,
    ) -> Result<(), XlsxError> {
        for &(id, c) in &diff.cleared_spills {
            self.check_target(id, CellRange::single(c), opts)?;
            let w = plan.entry(id).or_default().entry(c).or_default();
            if !w.replace {
                w.replace = true;
                w.value = Some(CellValue::Empty);
            }
        }
        for u in &diff.updates {
            self.check_target(u.sheet_id, CellRange::single(u.coord), opts)?;
            if let Some(anchor) = u.owner_anchor {
                if !anchor.is_valid() {
                    return Err(XlsxError::InvalidAddress(anchor.to_a1()));
                }
            }
            if let Some(r) = u.array_range {
                if !r.is_valid() {
                    return Err(XlsxError::InvalidAddress(address(r)));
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
            let follower = u.owner_anchor.is_some_and(|a| a != u.coord);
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
        Ok(())
    }

    fn calculate(&self, edits: &[XlsxEdit], plan: &Plan) -> Result<CalcDiff, XlsxError> {
        if !edits.iter().any(changes_contents) {
            return Ok(CalcDiff::default());
        }
        #[cfg(feature = "calc")]
        {
            let _ = plan;
            crate::calc::evaluate_batch(self, edits)
        }
        #[cfg(not(feature = "calc"))]
        {
            let mut diff = CalcDiff {
                deferred: true,
                ..Default::default()
            };
            // Without a dependency graph every surviving formula may depend on these edits.
            for sheet in &self.info.sheets {
                for c in &self.parsed[&sheet.part_path].cells {
                    if c.formula.is_some()
                        && !plan
                            .get(&sheet.sheet_id)
                            .and_then(|m| m.get(&c.coord))
                            .is_some_and(|w| w.replace)
                    {
                        diff.updates.push(cache(sheet.sheet_id, c.coord, None));
                    }
                }
            }
            Ok(diff)
        }
    }

    #[cfg(feature = "calc")]
    fn scalar_diff(
        &self,
        sheet: &str,
        coord: CellCoord,
        value: &EditValue,
    ) -> Result<CalcDiff, XlsxError> {
        let mut diff = CalcDiff::default();
        for ((part, c), v) in crate::calc::recalculate_after_edit(self, sheet, coord, value)? {
            let info = self
                .info
                .sheets
                .iter()
                .find(|s| s.part_path == part)
                .unwrap();
            diff.updates.push(cache(info.sheet_id, c, Some(v)));
        }
        Ok(diff)
    }

    /// Applies an externally evaluated (or explicitly deferred) batch without invoking an engine.
    pub fn apply_edits_with_diff(
        &self,
        edits: &[XlsxEdit],
        diff: &CalcDiff,
        opts: EditOptions,
    ) -> Result<(Vec<u8>, EditOutcome), XlsxError> {
        let plan = self.plan(edits, opts, false)?;
        let (patch, batch) = self.build(plan, diff, opts, false)?;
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
            return Ok(self.source_bytes().to_vec());
        }
        Ok(self.package.save_patched_to_bytes(patch)?)
    }

    fn evaluated_patch(
        &self,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<(PackagePatch, EditOutcome), XlsxError> {
        let plan = self.plan(edits, opts, false)?;
        let diff = self.calculate(edits, &plan)?;
        let (patch, batch) = self.build(plan, &diff, opts, false)?;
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
    pub fn apply_in_memory(
        &mut self,
        edits: &[XlsxEdit],
        diff: &CalcDiff,
        opts: EditOptions,
    ) -> Result<AppliedBatch, XlsxError> {
        let plan = self.plan(edits, opts, true)?;
        let (patch, batch) = self.build(plan, diff, opts, true)?;
        if patch != PackagePatch::default() {
            *self = Self::from_bytes(self.bytes(&patch)?, OpcConfig::default())?;
        }
        Ok(batch)
    }

    /// Serializes the current package without changing the working copy.
    pub fn serialize_working_copy(&self, opts: EditOptions) -> Result<Vec<u8>, XlsxError> {
        if opts.strip_signatures && self.info.digitally_signed {
            return self.bytes(PackagePatch::default().strip_signatures());
        }
        Ok(self.source_bytes().to_vec())
    }

    fn build(
        &self,
        mut plan: Plan,
        diff: &CalcDiff,
        opts: EditOptions,
        inverse: bool,
    ) -> Result<(PackagePatch, AppliedBatch), XlsxError> {
        if plan.is_empty() && (!diff.updates.is_empty() || !diff.cleared_spills.is_empty()) {
            self.check_signature(opts)?;
        }
        // Recalculation may also touch protected sheets that the user didn't select.
        let targets: BTreeSet<_> = plan.keys().copied().collect();
        self.merge_diff(&mut plan, diff, opts)?;
        let mut patch = PackagePatch::default();
        if opts.strip_signatures {
            patch.strip_signatures();
        }
        let changed = plan
            .values()
            .flatten()
            .any(|(_, w)| w.replace || w.value.is_some());
        let dynamic = plan.values().flatten().any(|(_, w)| w.dynamic);
        let (chain, cm, strings) = if changed {
            self.related_parts(&mut patch, dynamic)?
        } else {
            (false, 0, None)
        };
        let mut batch = AppliedBatch {
            outcome: EditOutcome {
                edited: Vec::new(),
                recalculated: Vec::new(),
                calc_chain_removed: chain,
                deferred_recalc: changed && diff.deferred,
            },
            inverse_edits: Vec::new(),
            inverse_calc_diff: CalcDiff::default(),
        };
        if batch.outcome.deferred_recalc {
            let xml = self.package.read_part_xml_utf8(&self.workbook_part)?;
            let updated = defer(&xml)?;
            if xml != updated {
                patch.replace(&self.workbook_part, updated);
            }
        }
        let mut edited = Vec::new();
        let mut string_delta = 0;
        for (id, writes) in plan {
            let info = self.sheet(id)?;
            let part = &info.part_path;
            let data = &self.parsed[part];
            let xml = self.package.read_part_xml_utf8(part)?;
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
            let unprotect = opts.force_unprotect && (targets.is_empty() || targets.contains(&id));
            let updated = write_sheet(&xml, data, replacements, unprotect)?;
            if xml != updated {
                patch.replace(part, updated);
            }
        }
        edited.sort_by_key(|(i, _)| *i);
        batch.outcome.edited = edited.into_iter().map(|(_, c)| c).collect();
        if let Some(part) = strings.filter(|_| string_delta != 0) {
            let xml = self.package.read_part_xml_utf8(&part)?;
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
                    patch.replace(part, out);
                }
            }
        }
        Ok((patch, batch))
    }

    fn related_parts(
        &self,
        patch: &mut PackagePatch,
        dynamic: bool,
    ) -> Result<(bool, u32, Option<String>), XlsxError> {
        let path = rels_path_for(&self.workbook_part);
        let original_links = self.package.read_part(&path)?;
        let rels = parse_relationships(&path, &original_links)?;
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
        let original_types = self.package.read_part(CONTENT_TYPES)?;
        let mut types = original_types.clone();
        let mut links = original_links.clone();
        if let Some(rel) = chain {
            let part = resolve_rel_target(&self.workbook_part, &rel.target)?;
            if self.package.has_part(&part) {
                patch.remove(&part);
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
            let exists = self.package.has_part(&part);
            let xml = if exists {
                self.package.read_part_xml_utf8(&part)?
            } else {
                let ns = if ns == STRICT_REL { STRICT } else { MAIN };
                format!(r#"<metadata xmlns="{ns}"></metadata>"#)
            };
            let (updated, index) = metadata(&xml)?;
            cm = index;
            if !exists {
                patch.add(&part, updated);
            } else if updated != xml {
                patch.replace(&part, updated);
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
            patch.replace(path, links);
        }
        if types != original_types {
            patch.replace(CONTENT_TYPES, types);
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
        let plan = self.plan(&[edit], opts, false)?;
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
        let (patch, batch) = self.build(plan, &diff, opts, false)?;
        let EditOutcome {
            mut edited,
            recalculated,
            calc_chain_removed,
            ..
        } = batch.outcome;
        Ok((
            patch,
            SetCellOutcome {
                edited: edited.remove(0),
                recalculated,
                calc_chain_removed,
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
        let (sheet, r) = target(e);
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

fn cache(sheet_id: u32, coord: CellCoord, value: Option<CellValue>) -> CalcCellUpdate {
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

impl AppliedBatch {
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
                CellValue::Empty | CellValue::Error(_) => EditValue::Empty,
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

// Use the parser's borrowed slices to change only the attribute value, retaining original
// quoting, namespace declarations and whitespace on all other attributes.
fn attr_span(tag: &str, key: &str) -> Option<(usize, Range<usize>)> {
    let mut rd = Reader::from_str(tag);
    let (Event::Start(e) | Event::Empty(e)) = rd.read_event().ok()? else {
        return None;
    };
    let a = e.try_get_attribute(key).ok()??;
    let start = a.key.0.as_ptr() as usize - e.as_ptr() as usize + 1;
    let value = a.value.as_ptr() as usize - e.as_ptr() as usize + 1;
    Some((start, value..value + a.value.len()))
}

fn attr<'a>(tag: &'a str, key: &str) -> Option<&'a str> {
    attr_span(tag, key).map(|(_, r)| &tag[r])
}

fn attribute(tag: &str, key: &str, value: Option<&str>) -> String {
    let mut out = tag.to_owned();
    match (attr_span(tag, key), value) {
        (Some((_, r)), Some(s)) => out.replace_range(r, s),
        (Some((k, r)), None) => out.replace_range(tag[..k].trim_end().len()..r.end + 1, ""),
        (None, Some(s)) => {
            let i = tag.len() - if tag.ends_with("/>") { 2 } else { 1 };
            out.insert_str(i, &format!(r#" {key}="{s}""#));
        }
        _ => {}
    }
    out
}

fn prefix(xml: &str) -> &str {
    let name = xml[1..]
        .split([' ', '\t', '\r', '\n', '/', '>'])
        .next()
        .unwrap();
    &name[..name.find(':').map_or(0, |i| i + 1)]
}

type Splices = Vec<(Range<usize>, String)>;

fn splice(xml: &str, mut changes: Splices) -> String {
    changes.sort_by_key(|(span, _)| (span.start, span.end));
    let mut out = String::with_capacity(xml.len());
    let mut pos = 0;
    for (span, s) in changes {
        out.push_str(&xml[pos..span.start]);
        out.push_str(&s);
        pos = span.end;
    }
    out.push_str(&xml[pos..]);
    out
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
        tag = attribute(&tag, "s", None);
    }
    if let Some(a) = &w.restore {
        tag = attribute(&tag, "s", a.style.map(|n| n.to_string()).as_deref());
        tag = attribute(&tag, "cm", a.cm.map(|n| n.to_string()).as_deref());
    } else if w.dynamic {
        tag = attribute(&tag, "cm", Some(&cm.to_string()));
    } else if w.replace
        && f.is_some()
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
    let mut changes = Vec::new();
    if let Some(r) = data.protection_span.clone().filter(|_| unprotect) {
        changes.push((r, String::new()));
    }
    if cells.is_empty() {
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
        let row = if let Some(range) = data.rows.get(&r) {
            merge_children(
                &xml[range.clone()],
                "row",
                Some(r),
                &stored.remove(&r).unwrap_or_default(),
                pending,
            )?
        } else {
            let body: String = pending.into_values().collect();
            format!(r#"<{p}row r="{r}">{body}</{p}row>"#)
        };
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

// Only small auxiliary XML parts need a fresh namespace-aware scan.
struct Element {
    name: String,
    depth: usize,
    start: usize,
    body: usize,
    close: usize,
    end: usize,
}

impl Element {
    fn open<'a>(&self, xml: &'a str) -> &'a str {
        &xml[self.start..self.body]
    }
    fn children<'a>(&'a self, nodes: &'a [Self], name: &'a str) -> impl Iterator<Item = &'a Self> {
        nodes.iter().filter(move |n| {
            n.depth == self.depth + 1
                && n.start >= self.body
                && n.end <= self.close
                && n.name == name
        })
    }
}

fn elements(xml: &str) -> Result<Vec<Element>, XlsxError> {
    let (_, offset) = bitefoundry_opc::strip_utf8_bom(xml.as_bytes());
    let mut rd = NsReader::from_str(&xml[offset..]);
    rd.config_mut().expand_empty_elements = true;
    let mut nodes = Vec::new();
    let mut stack = Vec::new();
    loop {
        let start = offset + rd.buffer_position() as usize;
        let event = rd
            .read_event()
            .map_err(|e| reader::xml_err("spreadsheet", e))?;
        let end = offset + rd.buffer_position() as usize;
        match event {
            Event::Start(e) => {
                let (ns, local) = rd.resolver().resolve_element(e.name());
                let name = match ns {
                    ResolveResult::Bound(Namespace(MAIN | STRICT | XDA)) => local.as_ref(),
                    _ => "?",
                };
                nodes.push(Element {
                    name: name.to_owned(),
                    depth: stack.len(),
                    start,
                    body: end,
                    close: end,
                    end,
                });
                // A shared string edit touches only the root count, regardless of table size.
                if stack.is_empty() && name == "sst" {
                    return Ok(nodes);
                }
                stack.push(nodes.len() - 1);
            }
            Event::End(_) => {
                let i = stack.pop().unwrap();
                nodes[i].close = start;
                nodes[i].end = end;
            }
            Event::Eof => return Ok(nodes),
            _ => {}
        }
    }
}

fn defer(xml: &str) -> Result<String, XlsxError> {
    let nodes = elements(xml)?;
    let root = &nodes[0];
    let mut result = xml.to_owned();
    if let Some(n) = root.children(&nodes, "calcPr").next() {
        result.replace_range(
            n.start..n.body,
            &attribute(n.open(xml), "fullCalcOnLoad", Some("1")),
        );
    } else {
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
