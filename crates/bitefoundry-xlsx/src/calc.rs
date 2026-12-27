use crate::coords::{scan, Token};
use crate::deps::{spans_sheets, Graph};
use crate::patch::{batch_calc_policy, cache, CalcPolicy};
use crate::reader;
use crate::struct_edit::WorkingParts;
use crate::types::FilterOwner;
use crate::types::{
    CalcCellUpdate, CalcDiff, CellCoord, CellRange, CellValue, ClearKind, EditOptions, EditTrace,
    EditValue, FailureKey, FormulaKind, FormulaWriteMode, Keyed, XlsxEdit, XlsxError,
};
use crate::XlsxWorkbook;
pub use ironcalc_base::expressions::parser::{CompletionContext, ExpectedTokens};
use ironcalc_base::expressions::{
    parser::{
        new_parser_english,
        static_analysis::{add_implicit_intersection, StaticResult},
        stringify::{to_excel_array_formula_string, to_excel_string, to_rc_format},
        ArrayNode, Node, Parser,
    },
    token::{get_error_by_english_name, Error as CalcError},
    types::{Area, CellReferenceRC},
};
use ironcalc_base::language::get_default_language;
use ironcalc_base::types::{ArrayKind, Cell, FormulaValue, SpillValue, Worksheet};
use ironcalc_base::types::{DefinedName, MergedCell, Table, TableColumn};
use ironcalc_base::Model;
use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::sync::Arc;

type Key = (u32, CellCoord);

#[cfg(test)]
thread_local! {
    pub(crate) static EVALUATIONS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// The formulas one evaluation may report, and every formula they read.
pub(crate) struct Scope {
    pub(crate) targets: BTreeSet<Key>,
    pub(crate) read: BTreeSet<Key>,
}

/// Formulas whose engine result is not used: those with a reference across sheets, and what reads
/// one without a stored result, with a function the engine lacks or without a change in what it
/// reads. All of them keep what is stored until a change reaches them.
struct Held<'a> {
    graph: &'a Graph<'a>,
    formulas: BTreeSet<Key>,
    /// Those the edits only moved, with their text and result.
    moved: BTreeSet<Key>,
    /// Those the edits wrote, in Excel's form.
    written: Vec<CalcCellUpdate>,
    changed: BTreeSet<Key>,
    freed: Vec<(u32, CellRange)>,
}

/// A live calculation model. Pass the original workbook and successive edit batches.
pub struct CalcSession {
    model: Model<'static>,
    sheet_id_to_index: BTreeMap<u32, u32>,
    index_to_sheet_id: Vec<u32>,
    spills: BTreeMap<Key, CellRange>,
    // Compare with XML on the first pass and the last successful evaluation thereafter.
    cached: BTreeMap<Key, (CellValue, Option<CellCoord>)>,
    // Formulas with table references as written, which the model turns into cells.
    written: BTreeMap<Key, String>,
    // The stored results of formulas with a reference across sheets, which stand in for them.
    spans: BTreeMap<Key, Node>,
}

impl CalcSession {
    fn evaluate(&mut self) {
        #[cfg(test)]
        EVALUATIONS.set(EVALUATIONS.get() + 1);
        for ((sheet, _), (at, old)) in evaluate(self) {
            let ws = &mut self.model.workbook.worksheets[sheet];
            point(ws, at, old);
            self.model.parsed_formulas[sheet].truncate(ws.shared_formulas.len());
        }
    }

    pub fn open(wb: &XlsxWorkbook) -> Result<Self, XlsxError> {
        if wb.info().date1904 {
            return Err(XlsxError::Date1904RecalcUnsupported);
        }
        // Build from the parsed workbook directly: ironcalc's ZIP importer prints diagnostics to
        // stdout (corrupting stdio MCP streams) and re-parses bytes we already loaded.
        let model = from_reader(wb, &WorkingParts::new(&wb.package), true)?;
        Self::from_model(wb, model)
    }

    fn from_model(wb: &XlsxWorkbook, model: Model<'static>) -> Result<Self, XlsxError> {
        let mut session = Self {
            model,
            sheet_id_to_index: BTreeMap::new(),
            index_to_sheet_id: Vec::new(),
            spills: BTreeMap::new(),
            cached: BTreeMap::new(),
            written: BTreeMap::new(),
            spans: BTreeMap::new(),
        };
        for (idx, info) in wb.info().sheets.iter().enumerate() {
            let id = info.sheet_id;
            if session.sheet_id_to_index.insert(id, idx as u32).is_some() {
                return Err(reader::xml_err(
                    &wb.workbook_part,
                    format!("duplicate sheetId {id}"),
                ));
            }
            session.index_to_sheet_id.push(id);
        }
        session.load_cache(wb)?;
        Ok(session)
    }

    /// Dynamic spill ranges keyed by sheet ID and formula anchor.
    pub fn spill_owners(&self) -> &BTreeMap<(u32, CellCoord), CellRange> {
        &self.spills
    }

    /// Evaluate the live model and compare it with the supplied working copy.
    pub fn recalculate_all(&mut self, wb: &XlsxWorkbook) -> Result<CalcDiff, XlsxError> {
        if wb.info().date1904 {
            return Err(XlsxError::Date1904RecalcUnsupported);
        }
        self.load_cache(wb)?;
        let graph = has_spans(wb).then(|| Graph::new(wb));
        let w = WorkingParts::new(&wb.package);
        let held = self.evaluate_held(graph.as_ref(), None, &w, &BTreeSet::new())?;
        let mut diff = self.diff(wb, &BTreeSet::new(), None, held.as_ref())?;
        // Only Excel can fill in what is still missing.
        diff.deferred |= held.is_some_and(|h| h.formulas.iter().any(|k| !self.known(k)));
        Ok(diff)
    }

    // A previous evaluation may have resized a spill before its diff was applied.
    // Use the saved ranges and visit only materialized followers.
    fn load_cache(&mut self, wb: &XlsxWorkbook) -> Result<(), XlsxError> {
        if self.model.workbook.get_worksheet_names() != wb.sheet_names()
            || self
                .index_to_sheet_id
                .iter()
                .copied()
                .ne(wb.info.sheets.iter().map(|s| s.sheet_id))
        {
            return Err(reader::xml_err(
                &wb.workbook_part,
                "IronCalc worksheet order mismatch",
            ));
        }
        for (s, ws) in wb.info.sheets.iter().zip(&self.model.workbook.worksheets) {
            let actual: BTreeSet<_> = ws
                .sheet_data
                .cells()
                .filter_map(|(r, c, v)| v.has_formula().then_some(from_position((r, c))))
                .collect();
            let expected = wb.parsed[&s.part_path]
                .cells
                .iter()
                .filter(|v| v.calc_formula().is_some())
                .map(|v| v.coord)
                .collect();
            if actual != expected {
                return Err(reader::xml_err(
                    &s.part_path,
                    "IronCalc formula coordinates or sheet order mismatch",
                ));
            }
        }
        self.cached.clear();
        self.spills.clear();
        self.written.clear();
        for info in &wb.info().sheets {
            let id = info.sheet_id;
            let cells = &wb.parsed[&info.part_path].cells;
            for raw in cells.iter().filter(|c| c.calc_formula().is_some()) {
                let value = reader::cell_value(wb, &info.part_path, raw)?;
                self.cached.insert((id, raw.coord), (value, None));
                if let Some(f) = raw.calc_formula().filter(|f| f.contains('[')) {
                    // Excel shows its newer functions without their prefix.
                    let text = f.replace("_xlfn.", "").replace("_xlws.", "");
                    let text = text.replace("_xlpm.", "").trim_start_matches('=').into();
                    self.written.insert((id, raw.coord), text);
                }
            }
            let arrays = wb.array_ranges(id);
            if arrays.is_empty() {
                continue;
            }
            let stored: BTreeMap<_, _> = cells.iter().map(|c| (c.coord, c)).collect();
            for (anchor, range, dynamic) in arrays {
                if dynamic {
                    self.spills.insert((id, anchor), range);
                }
                for (&at, raw) in stored.range(range.start..=range.end) {
                    if at != anchor && contains(range, at) {
                        let value = reader::cell_value(wb, &info.part_path, raw)?;
                        self.cached.insert((id, at), (value, Some(anchor)));
                    }
                }
            }
        }
        self.spans.clear();
        if has_spans(wb) {
            self.set_spans(&Graph::new(wb));
        }
        Ok(())
    }

    /// Whether the cell has a result, stored or from the last evaluation.
    fn known(&self, key: &Key) -> bool {
        (self.cached.get(key)).is_some_and(|c| c.0 != CellValue::Empty)
    }

    fn set_spans(&mut self, graph: &Graph) {
        let error = |e: &str| get_error_by_english_name(e).unwrap_or(CalcError::ERROR);
        let value = |k: &Key| self.cached.get(k).map(|c| &c.0);
        let node = |&key: &Key| match graph.arrays.iter().find(|a| a.0 == key) {
            Some(&(_, r, _)) => {
                let cell = |row, col| match value(&(key.0, CellCoord { row, col })) {
                    None | Some(CellValue::Empty) => ArrayNode::Empty,
                    Some(CellValue::Bool(b)) => ArrayNode::Boolean(*b),
                    Some(CellValue::Number(n)) => ArrayNode::Number(*n),
                    Some(CellValue::Text(s)) => ArrayNode::String(s.clone()),
                    Some(CellValue::Error(e)) => ArrayNode::Error(error(e)),
                };
                let row = |r1| (r.start.col..=r.end.col).map(|c| cell(r1, c)).collect();
                Node::ArrayKind((r.start.row..=r.end.row).map(row).collect())
            }
            None => match value(&key) {
                None | Some(CellValue::Empty) => Node::ErrorKind(CalcError::NIMPL),
                Some(CellValue::Bool(b)) => Node::BooleanKind(*b),
                Some(CellValue::Number(n)) => Node::NumberKind(*n),
                Some(CellValue::Text(s)) => Node::StringKind(s.clone()),
                Some(CellValue::Error(e)) => Node::ErrorKind(error(e)),
            },
        };
        self.spans = graph.spans.keys().map(|k| (*k, node(k))).collect();
    }

    /// Evaluates the model and finds the formulas to keep out of its results. `graph` is of the
    /// workbook as the edits leave it, `old` the one before them, `formulas` what they wrote.
    fn evaluate_held<'a>(
        &mut self,
        graph: Option<&'a Graph<'a>>,
        old: Option<&XlsxWorkbook>,
        w: &WorkingParts,
        formulas: &BTreeSet<Key>,
    ) -> Result<Option<Held<'a>>, XlsxError> {
        let Some(graph) = graph.filter(|g| !g.spans.is_empty()) else {
            self.spans.clear();
            self.evaluate();
            return Ok(None);
        };
        self.set_spans(graph);
        self.evaluate();
        let none = BTreeSet::new();
        let spans = graph.spans.keys().copied();
        let mut held: BTreeSet<Key> = spans.clone().filter(|k| !self.known(k)).collect();
        graph.spread(&mut held, &[], &none);
        held.extend(spans.clone());
        let mut readers = spans.collect();
        graph.spread(&mut readers, &[], &none);
        let mut out = Held {
            graph,
            moved: BTreeSet::new(),
            written: vec![],
            formulas: held,
            changed: old.map(|o| graph.changes(o)).unwrap_or_default(),
            freed: old.map(|o| graph.freed(o)).unwrap_or_default(),
        };
        let (mut failed, mut hit) = (BTreeSet::new(), out.changed.clone());
        for (&id, ws) in (self.index_to_sheet_id.iter()).zip(&self.model.workbook.worksheets) {
            for (row, col, cell) in ws.sheet_data.cells() {
                let at = from_position((row, col));
                let (owner, value) = match &*cell {
                    Cell::CellFormula { v, .. } | Cell::ArrayFormula { v, .. } => {
                        (at, excel_value(graph.wb, v))
                    }
                    Cell::SpillCell { a, v, .. } => (from_position(*a), spill_value(v)),
                    _ => continue,
                };
                let key = (id, owner);
                // The graph does not show what a computed reference reads, only its result does.
                let known = readers.contains(&key) && !graph.computed.contains(&key);
                match value {
                    Err(_) if readers.contains(&key) => drop(failed.insert(key)),
                    Ok(v) if !known && self.cached.get(&(id, at)).map(|c| &c.0) != Some(&v) => {
                        hit.insert((id, at));
                    }
                    _ => {}
                }
            }
        }
        graph.spread(&mut failed, &[], &none);
        out.formulas.extend(failed);
        if old.is_some() {
            graph.spread(&mut hit, &out.freed, &none);
            let kept = |k: &Key| !hit.contains(k) && !graph.computed.contains(k) && self.known(k);
            out.formulas.extend(readers.into_iter().filter(kept));
        }
        (out.formulas).retain(|k| graph.formulas.contains_key(k));
        out.written = normalized(graph.wb, w, &(formulas & &out.formulas))?;
        if let Some(old) = old {
            let redefined = graph.redefined(old);
            for &k in (&out.formulas & &out.changed).difference(&redefined) {
                let info = wb_sheet(graph.wb, k.0);
                let before = info.and_then(|s| old.parsed.get(&s.part_path));
                let (Some(c), Some(before)) = (graph.cell(k), before) else {
                    continue;
                };
                let same =
                    |o: &reader::RawCell| (&o.formula, &o.v, &o.t) == (&c.formula, &c.v, &c.t);
                if c.v.is_some() && before.cells.iter().any(same) {
                    out.moved.insert(k);
                }
            }
            // Any edit may be what a computed reference reads.
            let computed = &out.formulas & &graph.computed;
            out.moved.retain(|k| !computed.contains(k));
            out.changed.extend(computed);
        }
        Ok(Some(out))
    }

    fn index(&self, id: u32) -> Result<u32, XlsxError> {
        self.sheet_id_to_index
            .get(&id)
            .copied()
            .ok_or_else(|| XlsxError::SheetNotFound(id.to_string()))
    }

    /// Evaluate once, committing the new model only on success.
    pub fn apply_edits_and_evaluate(
        &mut self,
        wb: &XlsxWorkbook,
        edits: &[XlsxEdit],
    ) -> Result<CalcDiff, XlsxError> {
        self.apply_edits_and_evaluate_with_options(wb, edits, EditOptions::default())
    }

    /// [`Self::apply_edits_and_evaluate`] with the options the batch will be applied with.
    pub fn apply_edits_and_evaluate_with_options(
        &mut self,
        wb: &XlsxWorkbook,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<CalcDiff, XlsxError> {
        Ok(self.evaluate_edits(&mut WorkingParts::new(&wb.package), wb, edits, opts)?)
    }

    /// [`Self::apply_edits_and_evaluate_with_options`] for a caller that maps errors back to its
    /// edits: `trace` is replaced, also on failure, an edit the model rejects is a `BatchError`,
    /// and a custom validation formula giving an error value is `UncomputableFormula` with its
    /// rule as the key, not `ValidationFailed` for the input.
    pub fn apply_edits_and_evaluate_traced(
        &mut self,
        wb: &XlsxWorkbook,
        edits: &[XlsxEdit],
        opts: EditOptions,
        trace: &mut EditTrace,
    ) -> Result<CalcDiff, XlsxError> {
        wb.traced(trace, |w| self.evaluate_edits(w, wb, edits, opts))
    }

    fn evaluate_edits(
        &mut self,
        w: &mut WorkingParts,
        wb: &XlsxWorkbook,
        edits: &[XlsxEdit],
        opts: EditOptions,
    ) -> Result<CalcDiff, Keyed> {
        if let Some((lowered, origin)) = crate::patch::lower(edits) {
            w.origin.clone_from(&origin);
            let result = self.evaluate_edits(w, wb, &lowered, opts);
            return crate::patch::restore_indices(w, result, &origin);
        }
        if edits
            .iter()
            .any(|e| !matches!(e, XlsxEdit::Set { .. } | XlsxEdit::Clear { .. }))
        {
            let (live, _, targets) = wb.stage(w, edits, opts, true)?;
            let policy = batch_calc_policy(edits, &live);
            let (diff, next) = evaluate_working(wb, &live, w, edits, policy, true)?;
            if let Some(next) = next {
                live.validate_calculated(w, Some(targets), edits, &diff, opts)?;
                *self = next;
            }
            return Ok(diff);
        }
        let policy = batch_calc_policy(edits, wb);
        if policy == CalcPolicy::None {
            return Ok(CalcDiff::default());
        }
        let original = self.model.workbook.clone();
        let written = self.written.clone();
        let ids: BTreeSet<_> = edits
            .iter()
            .filter_map(|edit| match edit {
                XlsxEdit::Set { sheet_id, .. } | XlsxEdit::Clear { sheet_id, .. } => {
                    Some(*sheet_id)
                }
                _ => None,
            })
            .collect();
        let validated = wb
            .info
            .sheets
            .iter()
            .any(|s| ids.contains(&s.sheet_id) && wb.parsed[&s.part_path].has_dv);
        let saved = validated.then(|| (self.spills.clone(), self.cached.clone()));
        let indexed = w.trace.is_some();
        let result = self.apply_cells(wb, edits, indexed).and_then(|diff| {
            if validated {
                wb.validate_calculated(w, None, edits, &diff, opts)?;
            }
            Ok(diff)
        });
        if result.is_err() {
            if let Some(state) = saved {
                (self.spills, self.cached) = state;
            }
            self.written = written;
            self.model = Model::from_workbook(original, "en").map_err(engine_error)?;
        }
        result
    }

    /// `indexed` reports a rejected edit as a `BatchError`.
    fn apply_cells(
        &mut self,
        wb: &XlsxWorkbook,
        edits: &[XlsxEdit],
        indexed: bool,
    ) -> Result<CalcDiff, Keyed> {
        let mut formulas = BTreeSet::new();
        let mut changed = false;
        for (i, edit) in edits.iter().enumerate() {
            let applied = match edit {
                XlsxEdit::Clear {
                    kind: ClearKind::Formats,
                    ..
                } => continue,
                XlsxEdit::Clear {
                    sheet_id, range, ..
                } => self.index(*sheet_id).and_then(|index| {
                    let ws = &mut self.model.workbook.worksheets[index as usize];
                    clear_sparse(wb, ws, *range)
                }),
                XlsxEdit::Set {
                    sheet_id,
                    coord,
                    value,
                } => {
                    if matches!(value, EditValue::Formula(_)) {
                        formulas.insert((*sheet_id, *coord));
                    }
                    self.set_candidate(*sheet_id, *coord, value)
                }
                _ => return Err(crate::struct_edit::unsupported().into()),
            };
            applied.map_err(|e| wb.cell_edit_error(indexed, i, edit, e))?;
            changed = true;
        }
        if !changed {
            return Ok(CalcDiff::default());
        }
        let spans = |e: &XlsxEdit| matches!(e, XlsxEdit::Set { value: EditValue::Formula(f), .. } if spans_sheets(f));
        let live = match has_spans(wb) || edits.iter().any(spans) {
            true => Some(wb.staged_cells(edits)?),
            false => None,
        };
        let graph = live.as_ref().map(Graph::new);
        let w = WorkingParts::new(&wb.package);
        let held = self.evaluate_held(graph.as_ref(), Some(wb), &w, &formulas)?;
        self.diff(wb, &formulas, None, held.as_ref())
    }

    fn set_candidate(
        &mut self,
        sheet_id: u32,
        coord: CellCoord,
        value: &EditValue,
    ) -> Result<(), XlsxError> {
        let index = self.index(sheet_id)?;
        validate(coord)?;
        if matches!(value, EditValue::Number(n) if !n.is_finite()) {
            return Err(XlsxError::NonFiniteNumber {
                address: coord.to_a1(),
            });
        }
        let (row, col) = position(coord);
        release_array(&mut self.model.workbook.worksheets[index as usize], coord)?;
        // A new formula is saved as the model has it.
        self.written.remove(&(sheet_id, coord));
        match value {
            EditValue::Error(s) => {
                let error = get_error_by_english_name(crate::xml_util::error_literal(s, coord)?)
                    .unwrap_or(CalcError::ERROR);
                let ws = &mut self.model.workbook.worksheets[index as usize];
                ws.set_cell_with_error(row, col, error, ws.get_style(row, col))
            }
            EditValue::Number(n) => self.model.update_cell_with_number(index, row, col, *n),
            EditValue::Text(s) => self.model.update_cell_with_text(index, row, col, s),
            EditValue::Bool(b) => self.model.update_cell_with_bool(index, row, col, *b),
            EditValue::Formula(f) => {
                self.model
                    .update_cell_with_formula(index, row, col, with_equals(f))
            }
            EditValue::Empty => self.model.range_clear_contents(&Area {
                sheet: index,
                row,
                column: col,
                width: 1,
                height: 1,
            }),
        }
        .map_err(engine_error)?;
        Ok(())
    }

    /// With a `scope`, reports only its targets and what they spill, and fails only for them
    /// and the formulas they read. Every other cell keeps its last known value.
    fn diff(
        &mut self,
        wb: &XlsxWorkbook,
        formulas: &BTreeSet<Key>,
        scope: Option<&Scope>,
        held: Option<&Held>,
    ) -> Result<CalcDiff, Keyed> {
        // Model indices follow `info.sheets`. Only worksheet AutoFilters hide rows by filtering.
        let filtered: HashSet<u32> = (wb.info.sheets.iter().enumerate())
            .filter(|(_, s)| {
                wb.parsed[&s.part_path]
                    .view
                    .auto_filters
                    .iter()
                    .any(|f| f.owner == FilterOwner::Worksheet && !f.columns.is_empty())
            })
            .map(|(i, _)| i as u32)
            .collect();
        let mut diff = CalcDiff::default();
        let mut spills = BTreeMap::new();
        let mut cached = BTreeMap::new();
        for (idx, ws) in self.model.workbook.worksheets.iter().enumerate() {
            let sheet_id = self.index_to_sheet_id[idx];
            for (row, column, cell) in ws.sheet_data.cells() {
                let coord = from_position((row, column));
                let key = (sheet_id, coord);
                let owner = match &*cell {
                    Cell::SpillCell { a, .. } => from_position(*a),
                    _ => coord,
                };
                let fail = |detail| {
                    let error = XlsxError::UncomputableFormula {
                        sheet: ws.name.clone(),
                        coord: coord.to_a1(),
                        detail,
                    };
                    let coord = owner;
                    Keyed::new(error, FailureKey::Cell { sheet_id, coord })
                };
                if held.is_some_and(|h| h.formulas.contains(&(sheet_id, owner))) {
                    continue;
                }
                let outside = scope.is_some_and(|s| !s.targets.contains(&(sheet_id, owner)));
                if outside && scope.is_some_and(|s| !s.read.contains(&(sheet_id, owner))) {
                    continue;
                }
                let (value, owner_anchor, array_range, dynamic_array) = match &*cell {
                    Cell::CellFormula { v, .. } => {
                        (excel_value(wb, v).map_err(fail)?, None, None, false)
                    }
                    Cell::ArrayFormula { r, v, kind, .. } => {
                        let range = rectangle(coord, *r);
                        let dynamic = *kind == ArrayKind::Dynamic;
                        if dynamic {
                            spills.insert(key, range);
                        }
                        (
                            excel_value(wb, v).map_err(fail)?,
                            None,
                            Some(range),
                            dynamic,
                        )
                    }
                    Cell::SpillCell { a, v, .. } => {
                        let anchor = from_position(*a);
                        let dynamic = spills.contains_key(&(sheet_id, anchor));
                        (spill_value(v).map_err(fail)?, Some(anchor), None, dynamic)
                    }
                    _ => continue,
                };
                if outside {
                    continue;
                }
                if let Some(i) = cell.get_formula().filter(|_| !filtered.is_empty()) {
                    let node = &self.model.parsed_formulas[idx][i as usize].0;
                    if counts_filtered_rows(node, &self.model.workbook, &filtered) {
                        return Err(fail("worksheet AutoFilter cannot distinguish filtered and manually hidden rows".into()));
                    }
                }
                let write = formulas.contains(&key) && owner_anchor.is_none();
                let resized = owner_anchor.is_none() && self.spills.get(&key) != spills.get(&key);
                let entry = (value, owner_anchor);
                if write || resized || self.cached.get(&key) != Some(&entry) {
                    let formula_write = if write {
                        let f = cell.get_formula().expect("formula anchor");
                        let node = &self.model.parsed_formulas[idx][f as usize].0;
                        FormulaWriteMode::WriteNormalized(serialize(
                            node,
                            ws,
                            coord,
                            array_range.is_some(),
                        ))
                    } else {
                        FormulaWriteMode::PreserveExisting
                    };
                    diff.updates.push(CalcCellUpdate {
                        sheet_id,
                        coord,
                        value: Some(entry.0.clone()),
                        owner_anchor,
                        array_range,
                        dynamic_array,
                        formula_write,
                    });
                }
                cached.insert(key, entry);
            }
        }
        if let Some(scope) = scope {
            spills.retain(|k, _| scope.targets.contains(k));
            for (&key, &range) in self
                .spills
                .iter()
                .filter(|(k, _)| !scope.targets.contains(k))
            {
                spills.insert(key, range);
            }
            for (&key, entry) in &self.cached {
                if !scope.targets.contains(&(key.0, entry.1.unwrap_or(key.1))) {
                    cached.entry(key).or_insert_with(|| entry.clone());
                }
            }
        }
        if let Some(held) = held {
            for (&key, entry) in &self.cached {
                if held.formulas.contains(&(key.0, entry.1.unwrap_or(key.1))) {
                    cached.entry(key).or_insert_with(|| entry.clone());
                }
            }
            let kept = self
                .spills
                .iter()
                .filter(|(k, _)| held.formulas.contains(k));
            spills.extend(kept.map(|(k, r)| (*k, *r)));
        }
        // Only visit materialized followers. An edit may have replaced one with an obstacle.
        for (&key @ (id, at), (_, owner)) in &self.cached {
            let Some(anchor) = owner else { continue };
            if scope.is_some_and(|s| !s.targets.contains(&(id, *anchor))) {
                continue;
            }
            if spills.get(&(id, *anchor)).is_some_and(|r| contains(*r, at)) {
                continue;
            }
            let ws = &self.model.workbook.worksheets[self.sheet_id_to_index[&id] as usize];
            let (row, col) = position(at);
            if matches!(
                ws.cell(row, col).as_deref(),
                None | Some(Cell::EmptyCell { .. })
            ) {
                diff.cleared_spills.push(key);
            }
        }
        if let Some(held) = held {
            self.clear_reached(held, &mut diff, &mut spills, &mut cached);
        }
        self.spills = spills;
        self.cached = cached;
        Ok(diff)
    }

    /// Clears the held results that `diff` or an edit reaches, and every result that reads one of
    /// them, for Excel to compute.
    fn clear_reached(
        &self,
        held: &Held,
        diff: &mut CalcDiff,
        spills: &mut BTreeMap<Key, CellRange>,
        cached: &mut BTreeMap<Key, (CellValue, Option<CellCoord>)>,
    ) {
        let graph = held.graph;
        let mut hit = held.changed.clone();
        hit.extend(diff.updates.iter().map(|u| (u.sheet_id, u.coord)));
        hit.extend(&diff.cleared_spills);
        // A precedent counts even when its own result stays the same, as in a deferred save.
        graph.spread(&mut hit, &held.freed, &BTreeSet::new());
        let mut stale = &held.formulas & &hit;
        stale.retain(|k| !held.moved.contains(k) || graph.touched(*k, &hit));
        graph.spread(&mut stale, &[], &BTreeSet::new());
        let owned = |id, owner: Option<CellCoord>| owner.is_some_and(|a| stale.contains(&(id, a)));
        diff.deferred = !stale.is_empty();
        diff.updates.extend(held.written.iter().cloned());
        diff.updates.retain(|u| {
            let kept = matches!(u.formula_write, FormulaWriteMode::PreserveExisting);
            !owned(u.sheet_id, u.owner_anchor.or(kept.then_some(u.coord)))
        });
        (diff.cleared_spills).retain(|k| !owned(k.0, self.cached.get(k).and_then(|c| c.1)));
        let mut written = BTreeSet::new();
        for u in &mut diff.updates {
            if stale.contains(&(u.sheet_id, u.coord)) {
                u.value = None;
                u.array_range = u.array_range.map(|_| CellRange::single(u.coord));
                written.insert((u.sheet_id, u.coord));
            }
        }
        // The file keeps the size a cleared array was stored with, unless an edit ended it.
        let size = |key: Key| {
            let stored = graph.arrays.iter().find(|a| a.0 == key);
            stored.map_or(CellRange::single(key.1), |a| a.1)
        };
        cached.retain(|k, c| !owned(k.0, c.1) || contains(size((k.0, c.1.unwrap())), k.1));
        for key in &stale {
            match self.spills.contains_key(key) {
                true => spills.insert(*key, size(*key)),
                false => spills.remove(key),
            };
        }
        for key in graph.caches(&stale) {
            let stored = |c: &reader::RawCell| c.v.is_some() || c.inline.is_some();
            if !written.contains(&key) && graph.cell(key).is_some_and(stored) {
                diff.updates.push(cache(key.0, key.1, None));
            }
            let owner = self.cached.get(&key).and_then(|c| c.1);
            cached.insert(key, (CellValue::Empty, owner));
        }
    }

    fn scoped(
        &mut self,
        wb: &XlsxWorkbook,
        written: &BTreeSet<Key>,
        graph: &Graph,
        targets: BTreeSet<Key>,
        held: Option<&Held>,
    ) -> Result<CalcDiff, Keyed> {
        let areas = targets.iter().map(|k| (k.0, CellRange::single(k.1)));
        let read = graph.reads(areas.collect(), &targets).formulas;
        // A formula evaluated before is already in Excel's form.
        let fresh = |k: &&Key| {
            let s = wb.info.sheets.iter().find(|s| s.sheet_id == k.0);
            s.and_then(|s| wb.parsed[&s.part_path].cell(k.1))
                .is_some_and(|c| c.v.is_none() && c.calc_formula().is_some())
        };
        let normalize = written
            .intersection(&targets)
            .filter(fresh)
            .copied()
            .collect();
        self.diff(wb, &normalize, Some(&Scope { targets, read }), held)
    }

    pub fn formula_completion(
        &mut self,
        sheet_id: u32,
        row: u32,
        col: u32,
        draft: &str,
        cursor_chars: usize,
    ) -> Result<CompletionContext, XlsxError> {
        let index = self.index(sheet_id)?;
        validate(CellCoord { row, col })?;
        let body = draft.strip_prefix('=').unwrap_or(draft);
        let offset = draft.len() - body.len();
        let mut context = self
            .model
            .formula_completion(
                index,
                row as i32,
                col as i32,
                body,
                cursor_chars.saturating_sub(offset),
            )
            .map_err(engine_error)?;
        context.replace_from += offset;
        Ok(context)
    }

    pub fn cycle_reference(
        &self,
        draft: &str,
        start_chars: usize,
        end_chars: usize,
    ) -> Result<(String, usize, usize), XlsxError> {
        let (value, start, end) = self
            .model
            .cycle_reference(draft, start_chars, end_chars)
            .map_err(engine_error)?;
        if value == draft || start < 0 || end < 0 {
            return Ok((draft.into(), start_chars, end_chars));
        }
        Ok((value, start as usize, end as usize))
    }

    pub fn extend_to(
        &self,
        sheet_id: u32,
        from: CellCoord,
        to: CellCoord,
    ) -> Result<String, XlsxError> {
        validate(from)?;
        validate(to)?;
        self.model
            .extend_to(
                self.index(sheet_id)?,
                from.row as i32,
                from.col as i32,
                to.row as i32,
                to.col as i32,
            )
            .map_err(engine_error)
    }

    pub fn canonicalize_formula(
        &mut self,
        sheet_id: u32,
        coord: CellCoord,
        formula: &str,
        is_array: bool,
    ) -> Result<String, XlsxError> {
        validate(coord)?;
        let book = &self.model.workbook;
        let ws = &book.worksheets[self.index(sheet_id)? as usize];
        let mut parser = new_parser_english(
            book.get_worksheet_names(),
            book.get_defined_names_with_scope(),
            book.tables.clone(),
        );
        let node = parser.parse(
            formula.strip_prefix('=').unwrap_or(formula),
            &context(ws, coord),
        );
        if let Node::ParseErrorKind {
            message, formula, ..
        } = node
        {
            if formula == "#GETTING_DATA" {
                return Ok(formula);
            }
            return Err(XlsxError::UncomputableFormula {
                sheet: ws.name.clone(),
                coord: coord.to_a1(),
                detail: message,
            });
        }
        Ok(serialize(&node, ws, coord, is_array))
    }
}

/// Evaluate boolean predicates in their target cells. Keys use the zero-based
/// predicate index and one-based cell coordinate. IronCalc treats errors as false.
pub fn eval_boolean_formulas_isolated(
    wb: &XlsxWorkbook,
    sheet_id: u32,
    overrides: &[(u32, CellCoord, EditValue)],
    formulas: &[(CellRange, String)],
) -> Result<BTreeMap<(usize, CellCoord), bool>, XlsxError> {
    let mut cells = 0;
    for (range, _) in formulas {
        if !range.is_valid() {
            return Err(XlsxError::InvalidAddress(crate::coords::range_text(*range)));
        }
        cells += range.cell_count();
    }
    crate::rules::check_cf_cells(cells)?;
    let w = WorkingParts::new(&wb.package);
    eval_boolean_formulas_working(wb, &w, sheet_id, overrides, formulas, &mut None)
}

/// Predicates over the uncommitted parts in `w`, which `wb` was parsed from. `rejected` is the
/// index of the formula an error comes from, if it is one the engine does not accept.
pub(crate) fn eval_boolean_formulas_working(
    wb: &XlsxWorkbook,
    w: &WorkingParts,
    sheet_id: u32,
    overrides: &[(u32, CellCoord, EditValue)],
    formulas: &[(CellRange, String)],
    rejected: &mut Option<usize>,
) -> Result<BTreeMap<(usize, CellCoord), bool>, XlsxError> {
    use ironcalc_base::{
        cf_types::CfRuleInput,
        types::{Dxf, NumFmt},
    };

    if wb.info.date1904 {
        return Err(XlsxError::Date1904RecalcUnsupported);
    }
    // The reader rebuilds the current working cells, names and tables without
    // importing saved conditional formats or stale styles from the original ZIP.
    let model = from_reader(wb, w, false)?;
    let mut session = CalcSession::from_model(wb, model)?;
    let sheet = session.index(sheet_id)?;
    for (id, at, value) in overrides {
        session.set_candidate(*id, *at, value)?;
    }
    let model = &mut session.model;
    let base = model.workbook.styles.dxfs.len();
    for (i, (range, formula)) in formulas.iter().enumerate() {
        let address = crate::coords::range_text(*range);
        if !range.is_valid() {
            return Err(XlsxError::InvalidAddress(address));
        }
        let format = Dxf {
            num_fmt: Some(NumFmt {
                format_code: format!("\0predicate{i}"),
                ..Default::default()
            }),
            ..Default::default()
        };
        model
            .add_conditional_formatting(
                sheet,
                &address,
                CfRuleInput::Formula {
                    formula: formula.clone(),
                    format,
                    stop_if_true: false,
                },
            )
            .map_err(|e| {
                *rejected = Some(i);
                engine_error(e)
            })?;
    }
    evaluate(&mut session);
    place(&mut session, true);
    // Again, as `FORMULATEXT` in a predicate has read the formulas in use until now.
    let model = &mut session.model;
    model.evaluate_conditional_formatting();

    // The CF cache stores dxf indices. Expose one marker at a time so a
    // higher-priority rule cannot hide another match on the same cell.
    let markers = model.workbook.styles.dxfs.split_off(base);
    model
        .workbook
        .styles
        .dxfs
        .resize(base + markers.len(), Dxf::default());
    let mut result = BTreeMap::new();
    for (i, (marker, (range, _))) in markers.into_iter().zip(formulas).enumerate() {
        model.workbook.styles.dxfs[base + i] = marker;
        let code = &model.workbook.styles.dxfs[base + i]
            .num_fmt
            .as_ref()
            .unwrap()
            .format_code;
        for row in range.start.row..=range.end.row {
            for col in range.start.col..=range.end.col {
                let style = model
                    .get_extended_style_for_cell(sheet, row as i32, col as i32)
                    .map_err(engine_error)?;
                result.insert((i, CellCoord { row, col }), style.style.num_fmt == *code);
            }
        }
        model.workbook.styles.dxfs[base + i] = Dxf::default();
    }
    Ok(result)
}

/// Values of each formula entered past the sheet's used columns of the uncommitted parts in
/// `w`, with `overrides`: one for a scalar, row-major for a spill. A formula IronCalc cannot
/// really compute is `UncomputableFormula`. `rejected` is the index of the formula an error
/// for the whole pass comes from, if it is one the engine does not accept.
pub(crate) fn eval_formula_values_working(
    wb: &XlsxWorkbook,
    w: &WorkingParts,
    sheet_id: u32,
    overrides: &[(u32, CellCoord, EditValue)],
    formulas: &[String],
    rejected: &mut Option<usize>,
) -> Result<Vec<Result<Vec<CellValue>, XlsxError>>, XlsxError> {
    if wb.info.date1904 {
        return Err(XlsxError::Date1904RecalcUnsupported);
    }
    let mut session = CalcSession::from_model(wb, from_reader(wb, w, false)?)?;
    let index = session.index(sheet_id)?;
    for (id, at, value) in overrides {
        session.set_candidate(*id, *at, value)?;
    }
    let ws = &session.model.workbook.worksheets[index as usize];
    let first = ws.sheet_data.cells().map(|(_, c, _)| c).max().unwrap_or(0) as u32 + 1;
    // Diagonal anchors keep row and column spills apart.
    let anchors = (0..formulas.len() as u32)
        .map(|i| CellCoord::new(i + 1, first + i))
        .collect::<Option<Vec<_>>>()
        .ok_or(XlsxError::CalcUnavailable)?;
    for (i, (&at, f)) in anchors.iter().zip(formulas).enumerate() {
        let (row, col) = position(at);
        (session.model)
            .update_cell_with_formula(index, row, col, with_equals(f))
            .map_err(|e| {
                *rejected = Some(i);
                engine_error(e)
            })?;
    }
    evaluate(&mut session);
    let ws = &session.model.workbook.worksheets[index as usize];
    let value = |at: CellCoord| -> Result<CellValue, String> {
        let (row, col) = position(at);
        match ws.cell(row, col).as_deref() {
            Some(Cell::CellFormula { v, .. } | Cell::ArrayFormula { v, .. }) => excel_value(wb, v),
            Some(Cell::SpillCell { v, .. }) => spill_value(v),
            _ => Ok(CellValue::Empty),
        }
    };
    let result = |at: CellCoord| {
        let (row, col) = position(at);
        let range = match ws.cell(row, col).as_deref() {
            Some(Cell::ArrayFormula { r, .. }) => rectangle(at, *r),
            _ => CellRange::single(at),
        };
        (range.start.row..=range.end.row)
            .flat_map(|row| {
                (range.start.col..=range.end.col).map(move |col| CellCoord { row, col })
            })
            .map(value)
            .collect::<Result<Vec<_>, String>>()
    };
    Ok(anchors
        .iter()
        .zip(formulas)
        .map(|(&at, f)| {
            result(at).map_err(|detail| XlsxError::UncomputableFormula {
                sheet: ws.name.clone(),
                coord: at.to_a1(),
                detail: format!("{f}: {detail}"),
            })
        })
        .collect())
}

fn context(ws: &Worksheet, coord: CellCoord) -> CellReferenceRC {
    CellReferenceRC {
        sheet: ws.name.clone(),
        row: coord.row as i32,
        column: coord.col as i32,
    }
}

fn serialize(node: &Node, ws: &Worksheet, coord: CellCoord, array: bool) -> String {
    let origin = context(ws, coord);
    if array {
        to_excel_array_formula_string(node, &origin)
    } else {
        to_excel_string(node, &origin)
    }
}

/// Direct children of a formula node. Array literals hold no references.
fn children(node: &mut Node) -> Vec<&mut Node> {
    match node {
        Node::OpRangeKind { left, right }
        | Node::OpConcatenateKind { left, right }
        | Node::OpSumKind { left, right, .. }
        | Node::OpProductKind { left, right, .. }
        | Node::OpPowerKind { left, right }
        | Node::CompareKind { left, right, .. } => vec![left, right],
        Node::FunctionKind { args, .. } | Node::NamedFunctionKind { args, .. } => {
            args.iter_mut().collect()
        }
        Node::LambdaCallKind { lambda, args } => [&mut **lambda].into_iter().chain(args).collect(),
        Node::LambdaDefKind { body: child, .. }
        | Node::ImplicitIntersection { child, .. }
        | Node::SpillRangeOperator { child }
        | Node::UnaryKind { right: child, .. } => vec![child],
        _ => vec![],
    }
}

fn any_node(node: &mut Node, hit: &mut dyn FnMut(&Node) -> bool) -> bool {
    hit(node) || children(node).into_iter().any(|c| any_node(c, hit))
}

fn parser(book: &ironcalc_base::types::Workbook) -> Parser<'static> {
    let names = book.get_defined_names_with_scope();
    new_parser_english(book.get_worksheet_names(), names, book.tables.clone())
}

/// Puts the formula of each name in its place, as IronCalc evaluates only names that are one
/// A1 reference or a `LAMBDA`. `open` holds the names being replaced, which can lead back.
fn inline_names(node: &mut Node, parser: &mut Parser, ws: &Worksheet, open: &mut Vec<String>) {
    let Node::DefinedNameKind((name, _, formula)) = node else {
        let children = children(node).into_iter();
        return children.for_each(|c| inline_names(c, parser, ws, open));
    };
    let (name, body) = (name.to_lowercase(), formula.trim_start_matches('='));
    let mut new = parser.parse(body, &context(ws, CellCoord { row: 1, col: 1 }));
    let plain = matches!(new, Node::ReferenceKind { .. } | Node::RangeKind { .. });
    // A name has no row of its own for `#This Row`.
    if plain && !body.contains('[') || body.contains("[#This Row]") || open.contains(&name) {
        return;
    }
    open.push(name);
    inline_names(&mut new, parser, ws, open);
    open.pop();
    *node = new;
}

/// Replaces what `with` has a node for, inner nodes first.
fn replace(node: &mut Node, with: &dyn Fn(&Node) -> Option<Node>) {
    children(node).into_iter().for_each(|c| replace(c, with));
    if let Some(new) = with(node) {
        *node = new;
    }
}

/// Makes the formula of the cell at `at` the one with index `to`. Returns the index it had.
fn point(ws: &mut Worksheet, at: CellCoord, to: i32) -> Option<i32> {
    let (row, col) = position(at);
    let mut cell = ws.cell(row, col)?.into_owned();
    let old = cell.get_formula()?;
    if let Cell::CellFormula { f, .. } | Cell::ArrayFormula { f, .. } = &mut cell {
        *f = to;
    }
    ws.sheet_data.set_cell(row, col, cell);
    Some(old)
}

/// Cells by the sheet and index of a formula added for them, with the index they had.
type Placed = BTreeMap<(usize, usize), (CellCoord, i32)>;

/// Points each cell in `spans`, and with `texts` each in `written`, at a formula of its own. Those
/// in `written` are only their text.
fn place(session: &mut CalcSession, texts: bool) -> Placed {
    let mut placed = Placed::new();
    let written = session.written.iter().filter(|_| texts);
    let written: BTreeMap<&Key, &String> = written.collect();
    let cells: BTreeSet<&Key> = written
        .keys()
        .copied()
        .chain(session.spans.keys())
        .collect();
    for key @ &(id, at) in cells {
        let sheet = session.sheet_id_to_index[&id] as usize;
        let formulas = &mut session.model.parsed_formulas[sheet];
        let ws = &mut session.model.workbook.worksheets[sheet];
        if let Some(old) = point(ws, at, formulas.len() as i32) {
            placed.insert((sheet, formulas.len()), (at, old));
            let mut own = Arc::clone(&formulas[old as usize].0);
            let Some(text) = written.get(key) else {
                formulas.push((own, StaticResult::Unknown));
                continue;
            };
            let verbatim = |name: &str| Node::NamedVariableKind {
                name: name.into(),
                id: None,
            };
            // A total has to stay one, for the totals over it to leave it out.
            let total = (text.strip_prefix("SUBTOTAL(")).and_then(|t| t.strip_suffix(')'));
            match (Arc::make_mut(&mut own), total) {
                (Node::FunctionKind { args, .. }, Some(t)) => *args = vec![verbatim(t)],
                (node, _) => *node = verbatim(text),
            }
            formulas.push((own, StaticResult::Unknown));
        }
    }
    placed
}

/// Evaluates with names inlined, then restores the formulas, which are what gets saved.
/// Until then a changed formula is `SWITCH(0,mark,own,mark,0,new)`: it evaluates `new`, and
/// `FORMULATEXT` cuts `own` out of its text, whichever cell its argument leads to.
/// Cells stay on the texts returned, which cannot be evaluated.
fn evaluate(session: &mut CalcSession) -> Placed {
    let book = &session.model.workbook;
    let shows = (book.worksheets.iter().flat_map(|ws| &ws.shared_formulas))
        .chain(book.defined_names.iter().map(|n| &n.formula))
        .any(|f| f.to_ascii_uppercase().contains("FORMULATEXT"));
    let placed = place(session, shows);
    let model = &mut session.model;
    let (book, mut own) = (&model.workbook, vec![]);
    if !book.defined_names.is_empty() || !placed.is_empty() {
        let functions = &get_default_language().functions;
        let [show, total] = ["FORMULATEXT", "SUBTOTAL"].map(|f| functions.lookup(f));
        let call = |name, args| Node::FunctionKind {
            kind: functions.lookup(name).expect("known function"),
            args,
        };
        // No XML holds this character.
        let [mark, start, end] =
            ["\u{1}", "\u{1}\",", ",\"\u{1}"].map(|s| Node::StringKind(s.into()));
        let cut = |n: &Node| {
            matches!(n, Node::FunctionKind { kind, .. } if Some(kind) == show.as_ref()).then(|| {
                let text = call("TEXTAFTER", vec![n.clone(), start.clone()]);
                let text = Node::OpConcatenateKind {
                    left: Node::StringKind("=".into()).into(),
                    right: call("TEXTBEFORE", vec![text, end.clone()]).into(),
                };
                call("IFERROR", vec![text, n.clone()])
            })
        };
        let mut parser = parser(book);
        for (sheet, ws) in book.worksheets.iter().enumerate() {
            let formulas = &mut model.parsed_formulas[sheet];
            let first = own.len();
            own.extend(formulas.iter().map(|(node, _)| node.clone()));
            for (i, (node, _)) in formulas.iter_mut().enumerate() {
                let old = &own[first + i];
                if let Some(&(at, source)) = placed.get(&(sheet, i)) {
                    match session.spans.get(&(session.index_to_sheet_id[sheet], at)) {
                        Some(value) => *Arc::make_mut(node) = value.clone(),
                        None => node.clone_from(&own[first + source as usize]),
                    }
                }
                let new = Arc::make_mut(node);
                inline_names(new, &mut parser, ws, &mut vec![]);
                replace(new, &cut);
                if *new != **old {
                    // A total leaves out the cells whose formula is itself a `SUBTOTAL`.
                    let nested = matches!(new, Node::FunctionKind { kind, .. } if Some(&*kind) == total.as_ref());
                    let new = if nested {
                        children(new).swap_remove(0)
                    } else {
                        new
                    };
                    let (zero, mark, own) = (Node::NumberKind(0.), mark.clone(), (**old).clone());
                    let args = [zero.clone(), mark.clone(), own, mark, zero, new.clone()];
                    *new = call("SWITCH", args.into());
                }
            }
        }
    }
    model.evaluate();
    let formulas = model.parsed_formulas.iter_mut().flatten();
    formulas.zip(own).for_each(|(f, own)| f.0 = own);
    placed
}

/// Whether `node` reads a filtered sheet, following defined names and table names.
fn reads_filtered(
    node: &Node,
    book: &ironcalc_base::types::Workbook,
    filtered: &HashSet<u32>,
    seen: &mut HashSet<(Option<u32>, String)>,
) -> bool {
    any_node(&mut node.clone(), &mut |n| match n {
        Node::ReferenceKind { sheet_index, .. } | Node::RangeKind { sheet_index, .. } => {
            filtered.contains(sheet_index)
        }
        Node::DefinedNameKind((name, scope, formula)) => {
            if !seen.insert((*scope, name.to_lowercase())) {
                return false;
            }
            let Some(ws) = scope
                .and_then(|i| book.worksheets.get(i as usize))
                .or(book.worksheets.first())
            else {
                return false;
            };
            let body = formula.strip_prefix('=').unwrap_or(formula);
            let parsed = parser(book).parse(body, &context(ws, CellCoord { row: 1, col: 1 }));
            reads_filtered(&parsed, book, filtered, seen)
        }
        Node::TableNameKind(name) => (book.tables.iter())
            .find(|(k, _)| k.to_lowercase() == name.to_lowercase())
            .and_then(|(_, t)| book.worksheets.iter().position(|w| w.name == t.sheet_name))
            .is_some_and(|i| filtered.contains(&(i as u32))),
        _ => false,
    })
}

/// Whether `node` aggregates a filtered sheet with a SUBTOTAL or AGGREGATE code that
/// also counts manually hidden rows, which the filter cannot tell apart.
fn counts_filtered_rows(
    node: &Node,
    book: &ironcalc_base::types::Workbook,
    filtered: &HashSet<u32>,
) -> bool {
    let subtotal = get_default_language().functions.lookup("SUBTOTAL");
    let literal = |n: Option<&Node>, ok: &dyn Fn(f64) -> bool| matches!(n, Some(Node::NumberKind(v)) if v.fract() == 0.0 && ok(*v));
    let reads = |args: &[Node]| {
        let mut seen = HashSet::new();
        (args.iter()).any(|a| reads_filtered(a, book, filtered, &mut seen))
    };
    let mut node = node.clone();
    inline_names(
        &mut node,
        &mut parser(book),
        &book.worksheets[0],
        &mut vec![],
    );
    any_node(&mut node, &mut |n| match n {
        Node::FunctionKind { kind, args } if subtotal.as_ref() == Some(kind) => {
            !literal(args.first(), &|v| (101.0..=111.0).contains(&v))
                && reads(args.get(1..).unwrap_or_default())
        }
        Node::NamedFunctionKind {
            id: None,
            name,
            args,
        } => {
            let lower = name.to_ascii_lowercase();
            let bare = (lower.strip_prefix("_xlfn._xlws."))
                .or(lower.strip_prefix("_xlfn."))
                .unwrap_or(&lower);
            bare == "aggregate"
                && !literal(args.get(1), &|v| [1.0, 3.0, 5.0, 7.0].contains(&v))
                && reads(args.get(2..).unwrap_or_default())
        }
        _ => false,
    })
}

pub fn lookup_builtin_function(name: &str) -> Option<String> {
    let language = get_default_language();
    language
        .functions
        .lookup(&name.to_ascii_uppercase())
        .map(|f| f.to_localized_name(language))
}

fn engine_error(message: String) -> XlsxError {
    reader::xml_err("IronCalc", message)
}

fn validate(at: CellCoord) -> Result<(), XlsxError> {
    if !at.is_valid() {
        return Err(XlsxError::InvalidAddress(at.to_a1()));
    }
    Ok(())
}

fn position(at: CellCoord) -> (i32, i32) {
    (at.row as i32, at.col as i32)
}

fn from_position((row, col): (i32, i32)) -> CellCoord {
    CellCoord {
        row: row as u32,
        col: col as u32,
    }
}

fn rectangle(start: CellCoord, (w, h): (i32, i32)) -> CellRange {
    CellRange::new(
        start,
        CellCoord {
            row: start.row + h as u32 - 1,
            col: start.col + w as u32 - 1,
        },
    )
}

fn contains(range: CellRange, at: CellCoord) -> bool {
    (range.start.row..=range.end.row).contains(&at.row)
        && (range.start.col..=range.end.col).contains(&at.col)
}

fn with_equals(f: &str) -> String {
    format!("={}", f.strip_prefix('=').unwrap_or(f))
}

fn overlap(ws: &Worksheet, at: CellCoord, array: CellRange) -> XlsxError {
    XlsxError::ArrayFormulaOverlap {
        sheet: ws.name.clone(),
        coord: at.to_a1(),
        range: format!("{}:{}", array.start, array.end),
    }
}

fn release_array(ws: &mut Worksheet, at: CellCoord) -> Result<(), XlsxError> {
    let (row, col) = position(at);
    match ws.cell(row, col).as_deref() {
        Some(Cell::SpillCell { a, .. }) => {
            if let Some(Cell::ArrayFormula {
                kind: ArrayKind::Cse,
                r,
                ..
            }) = ws.cell(a.0, a.1).as_deref()
            {
                return Err(overlap(ws, at, rectangle(from_position(*a), *r)));
            }
        }
        Some(Cell::ArrayFormula { r, .. }) if *r != (1, 1) => {
            // A previous edit in this batch may already have replaced a follower.
            let owned: Vec<_> = ws
                .sheet_data
                .cells()
                .filter_map(|(r, c, cell)| {
                    matches!(&*cell, Cell::SpillCell { a, .. } if *a == (row, col))
                        .then_some((r, c))
                })
                .collect();
            for (r, c) in owned {
                ws.cell_clear_contents(r, c).map_err(engine_error)?;
            }
            ws.cell_clear_contents(row, col).map_err(engine_error)?;
        }
        _ => {}
    }
    Ok(())
}

fn clear_sparse(wb: &XlsxWorkbook, ws: &mut Worksheet, range: CellRange) -> Result<(), XlsxError> {
    if !range.is_valid() {
        return Err(XlsxError::InvalidAddress(format!(
            "{}:{}",
            range.start, range.end
        )));
    }
    let (info, _) = reader::sheet_cells(wb, &ws.name)?;
    let mut targets: BTreeSet<_> = (wb.parsed[&info.part_path].cells_in(range))
        .map(|c| c.coord)
        .collect();
    for (row, column, cell) in ws.sheet_data.cells() {
        let at = from_position((row, column));
        match &*cell {
            Cell::ArrayFormula {
                kind: ArrayKind::Cse,
                r,
                ..
            } => {
                let array = rectangle(at, *r);
                let first = CellCoord {
                    row: range.start.row.max(at.row),
                    col: range.start.col.max(at.col),
                };
                if contains(range, first)
                    && contains(array, first)
                    && !(contains(range, at) && contains(range, array.end))
                {
                    return Err(overlap(ws, first, array));
                }
            }
            Cell::SpillCell { a, .. } if contains(range, from_position(*a)) => {
                targets.insert(at);
            }
            Cell::EmptyCell { .. } => continue,
            _ => {}
        }
        if contains(range, at) {
            targets.insert(at);
        }
    }
    for at in targets {
        let (row, col) = position(at);
        ws.cell_clear_contents(row, col).map_err(engine_error)?;
    }
    Ok(())
}

/// The sheets, names and tables of a workbook, without its cells.
fn skeleton(wb: &XlsxWorkbook, w: &WorkingParts) -> Result<Model<'static>, XlsxError> {
    let mut model = Model::new_empty("workbook", "en", "UTC", "en").map_err(engine_error)?;
    // Create every tab before parsing any cross-sheet references.
    for (index, sheet) in wb.info().sheets.iter().enumerate() {
        if index == 0 {
            model.rename_sheet_by_index(0, &sheet.name)
        } else {
            model.add_sheet(&sheet.name)
        }
        .map_err(engine_error)?;
    }
    for name in &wb.defined_names {
        let sheet_id =
            if let Some(local) = name.local_sheet_id {
                let Some(i) = wb.info.sheets.iter().position(|s| {
                    wb.parsed[&s.part_path].view.workbook_tab_index == local as usize
                }) else {
                    continue;
                };
                Some(model.workbook.worksheets[i].sheet_id)
            } else {
                None
            };
        model.workbook.defined_names.push(DefinedName {
            name: name.name.clone(),
            formula: name.formula.clone(),
            sheet_id,
        });
    }
    for (index, sheet) in wb.info.sheets.iter().enumerate() {
        for &row in &wb.parsed[&sheet.part_path].view.hidden_rows {
            model.workbook.worksheets[index]
                .set_row_hidden(row as i32, true)
                .map_err(engine_error)?;
        }
        for rel in w
            .rels(&sheet.part_path)?
            .iter()
            .filter(|r| reader::rel_kind(r) == Some("table"))
        {
            let part = bitefoundry_opc::resolve_rel_target(&sheet.part_path, &rel.target)?;
            let mut table = None;
            reader::walk(&part, &w.xml(&part)?, |path, n| {
                let Some(e) = n.tag else { return Ok(()) };
                let attr = |key| reader::attr(&part, e, key);
                match (path, &mut table) {
                    ("/table", _) => {
                        let name = attr("name")?.or(attr("displayName")?).unwrap_or_default();
                        table = Some(Table {
                            name: name.clone(),
                            display_name: attr("displayName")?.unwrap_or(name),
                            sheet_name: sheet.name.clone(),
                            reference: attr("ref")?.unwrap_or_default(),
                            totals_row_count: reader::number(&part, e, "totalsRowCount")?
                                .unwrap_or(0),
                            header_row_count: reader::number(&part, e, "headerRowCount")?
                                .unwrap_or(1),
                            header_row_dxf_id: None,
                            data_dxf_id: None,
                            totals_row_dxf_id: None,
                            columns: vec![],
                            style_info: Default::default(),
                            has_filters: false,
                        });
                    }
                    ("/table/autoFilter/filterColumn", Some(t)) => t.has_filters = true,
                    ("/table/tableColumns/tableColumn", Some(t)) => t.columns.push(TableColumn {
                        id: reader::number(&part, e, "id")?.unwrap_or(t.columns.len() as u32 + 1),
                        name: attr("name")?.unwrap_or_default(),
                        totals_row_function: attr("totalsRowFunction")?,
                        totals_row_label: attr("totalsRowLabel")?,
                        ..Default::default()
                    }),
                    _ => {}
                }
                Ok(())
            })?;
            if let Some(table) = table {
                model.workbook.tables.insert(table.name.clone(), table);
            }
        }
    }
    Model::from_workbook(model.workbook, "en").map_err(engine_error)
}

fn from_reader(
    wb: &XlsxWorkbook,
    w: &WorkingParts,
    scalar_plain: bool,
) -> Result<Model<'static>, XlsxError> {
    let mut model = skeleton(wb, w)?;
    let mut p = scalar_plain.then(|| parser(&model.workbook));
    for (index, sheet) in wb.info().sheets.iter().enumerate() {
        let idx = index as u32;
        let d = &wb.parsed[&sheet.part_path];
        for c in &d.cells {
            let (row, col) = position(c.coord);
            if c.calc_formula().is_some() {
                continue;
            }
            match &reader::cell_value(wb, &sheet.part_path, c)? {
                CellValue::Empty => continue,
                CellValue::Bool(b) => model.update_cell_with_bool(idx, row, col, *b),
                CellValue::Number(n) => model.update_cell_with_number(idx, row, col, *n),
                CellValue::Text(s) => model.update_cell_with_text(idx, row, col, s),
                CellValue::Error(e) => model.workbook.worksheets[index].set_cell_with_error(
                    row,
                    col,
                    get_error_by_english_name(e).unwrap_or(CalcError::ERROR),
                    0,
                ),
            }
            .map_err(engine_error)?;
        }
        let mut plain = Vec::new();
        for raw in &d.cells {
            let at = raw.coord;
            let Some(f) = raw.calc_formula() else {
                continue;
            };
            let (row, col) = position(at);
            let range = match raw.formula_kind {
                Some(
                    FormulaKind::ArrayCse { ref_range }
                    | FormulaKind::DynamicArray { ref_range, .. },
                ) => ref_range.unwrap_or(CellRange::single(at)),
                _ => CellRange::single(at),
            };
            if range.start != at {
                return Err(reader::xml_err(
                    &sheet.part_path,
                    format!("{at}: array starts at {}", range.start),
                ));
            }
            let (width, height) = dimensions(range);
            if matches!(raw.formula_kind, Some(FormulaKind::ArrayCse { .. })) {
                let formula = with_equals(f);
                model
                    .set_user_array_formula(idx, row, col, width, height, &formula)
                    .map_err(engine_error)?;
                continue;
            }
            if scalar_plain && !matches!(raw.formula_kind, Some(FormulaKind::DynamicArray { .. })) {
                plain.push((at, row, col, f));
                continue;
            }
            let formula = with_equals(f);
            model
                .update_cell_with_formula(idx, row, col, formula)
                .map_err(engine_error)?;
            if matches!(raw.formula_kind, Some(FormulaKind::DynamicArray { .. })) {
                let ws = &mut model.workbook.worksheets[index];
                let f = ws
                    .cell(row, col)
                    .and_then(|c| c.get_formula())
                    .expect("just set formula");
                ws.set_cell_with_dynamic_formula(row, col, f, 0, width, height)
                    .map_err(engine_error)?;
                // Cached followers belong to this anchor. Treating them as constants blocks the spill.
                for c in d.cells_in(range) {
                    if c.coord != at {
                        let (r, c) = position(c.coord);
                        ws.sheet_data.set_cell(
                            r,
                            c,
                            Cell::SpillCell {
                                s: 0,
                                a: (row, col),
                                v: SpillValue::Number(0.0),
                            },
                        );
                    }
                }
            }
        }
        if let Some(p) = p.as_mut() {
            // Load plain XML formulas with implicit intersection, matching ironcalc's importer.
            let ws = &mut model.workbook.worksheets[index];
            for (at, row, col, f) in plain {
                let mut node = p.parse(f.strip_prefix('=').unwrap_or(f), &context(ws, at));
                add_implicit_intersection(&mut node, true);
                let fi = ws.shared_formulas.len() as i32;
                ws.shared_formulas.push(to_rc_format(&node));
                ws.set_cell_with_formula(row, col, fi, 0)
                    .map_err(engine_error)?;
            }
        }
        // A blank merge blocks a spill too.
        model.workbook.worksheets[index].merged_cells = (d.view.merges.iter())
            .map(|&m| {
                let ((row, column), (width, height)) = (position(m.start), dimensions(m));
                MergedCell {
                    row,
                    column,
                    width,
                    height,
                }
            })
            .collect();
    }
    if scalar_plain {
        Model::from_workbook(model.workbook, "en").map_err(engine_error)
    } else {
        Ok(model)
    }
}

fn dimensions(range: CellRange) -> (i32, i32) {
    (
        (range.end.col - range.start.col + 1) as i32,
        (range.end.row - range.start.row + 1) as i32,
    )
}

pub(crate) fn evaluate_working(
    original: &XlsxWorkbook,
    wb: &XlsxWorkbook,
    w: &WorkingParts,
    edits: &[XlsxEdit],
    policy: CalcPolicy,
    need_session: bool,
) -> Result<(CalcDiff, Option<CalcSession>), Keyed> {
    if policy == CalcPolicy::None {
        return Ok((CalcDiff::default(), None));
    }
    let formulas = wb.info.sheets.iter().any(|s| s.formula_count != 0);
    if !formulas && !need_session {
        return Ok((CalcDiff::default(), None));
    }
    if formulas && wb.info.date1904 {
        // Totals without a result can wait for Excel; results that hidden rows change cannot.
        if policy == CalcPolicy::VisibilityOnly && Graph::new(wb).visibility().is_empty() {
            return Ok((CalcDiff::default(), None));
        }
        return Err(XlsxError::Date1904RecalcUnsupported.into());
    }
    let mut session = CalcSession::from_model(wb, from_reader(wb, w, false)?)?;
    if policy == CalcPolicy::VisibilityOnly {
        let graph = Graph::new(wb);
        let none = BTreeSet::new();
        let held = session.evaluate_held(Some(&graph), Some(original), w, &none)?;
        let held = held.as_ref();
        let mut required = graph.visibility();
        graph.spread(&mut required, &[], &none);
        let mut missing = graph.missing_totals(edits);
        missing.retain(|k| !required.contains(k));
        let (mut diff, targets) = loop {
            let targets: BTreeSet<Key> = required.union(&missing).copied().collect();
            let result = session.scoped(wb, &w.keys.written, &graph, targets.clone(), held);
            let error = match result {
                Ok(diff) => break (diff, targets),
                Err(error) if missing.is_empty() => return Err(error),
                Err(error) => error,
            };
            // A total only Excel can compute stays without a result, and so does what reads it;
            // the filter needs neither.
            let mut failed = BTreeSet::new();
            if let Some(&FailureKey::Cell { sheet_id, coord }) = error.key.as_deref() {
                failed.insert((sheet_id, coord));
            }
            graph.spread(&mut failed, &[], &none);
            let before = missing.len();
            missing.retain(|k| !failed.contains(k));
            if missing.len() == before {
                missing.clear();
            }
        };
        let updated = (diff.updates.iter().map(|u| (u.sheet_id, u.coord)))
            .chain(diff.cleared_spills.iter().copied())
            .collect();
        for (id, c) in graph.outdated(none, &[], &targets, &updated) {
            session.cached.remove(&(id, c));
            diff.updates.push(cache(id, c, None));
        }
        return Ok((diff, Some(session)));
    }
    let normalize = written_formulas(wb, w);
    session.written.retain(|k, _| !normalize.contains(k));
    let graph = has_spans(wb).then(|| Graph::new(wb));
    let held = session.evaluate_held(graph.as_ref(), Some(original), w, &normalize)?;
    let diff = session.diff(wb, &normalize, None, held.as_ref())?;
    Ok((diff, Some(session)))
}

/// The formulas that `Set` edits wrote and nothing evaluated yet, in the staged workbook `wb`.
pub(crate) fn written_formulas(wb: &XlsxWorkbook, w: &WorkingParts) -> BTreeSet<Key> {
    let fresh = |k: &&Key| {
        let cell = wb_sheet(wb, k.0).and_then(|s| wb.parsed[&s.part_path].cell(k.1));
        cell.is_some_and(|c| c.calc_formula().is_some() && crate::deps::uncached(c))
    };
    w.keys.written.iter().filter(fresh).copied().collect()
}

fn wb_sheet(wb: &XlsxWorkbook, id: u32) -> Option<&crate::types::SheetInfo> {
    wb.info.sheets.iter().find(|s| s.sheet_id == id)
}

/// Whether a cell or a name has a reference across sheets.
fn has_spans(wb: &XlsxWorkbook) -> bool {
    let cells = wb.parsed.values().flat_map(|d| &d.cells);
    let names = wb.defined_names.iter().map(|n| &n.formula);
    (cells.filter_map(|c| c.formula.as_ref()).chain(names)).any(|f| spans_sheets(f))
}

/// The formulas of the cells `keys` in the form Excel stores, without evaluating them: a dynamic
/// array has no size yet. One the engine cannot read stays as it was written.
pub(crate) fn normalized(
    wb: &XlsxWorkbook,
    w: &WorkingParts,
    keys: &BTreeSet<Key>,
) -> Result<Vec<CalcCellUpdate>, XlsxError> {
    let mut out = vec![];
    if keys.is_empty() {
        return Ok(out);
    }
    let mut model = skeleton(wb, w)?;
    for &(id, at) in keys {
        let sheet = wb.info.sheets.iter().position(|s| s.sheet_id == id);
        let sheet = sheet.expect("sheet of a written cell");
        let info = &wb.info.sheets[sheet];
        let cell = wb.parsed[&info.part_path].cell(at);
        let Some(f) = cell.and_then(|c| c.calc_formula()) else {
            continue;
        };
        // A name stands for what the engine cannot read or would rewrite: references across sheets
        // and to tables.
        let mut kept = vec![];
        let lower = f.to_lowercase();
        let mut mark = "_kept".to_owned();
        while lower.contains(&mark) {
            mark.push('_');
        }
        let name = |i: usize| format!("{mark}{i}_");
        let mut hide = |f: &str, tables: bool| {
            scan(f, &info.name, |token| {
                kept.push(match token {
                    Token::Area { sheet, text, .. } if sheet.contains(':') => text.to_owned(),
                    Token::Table { name, spec } if tables => format!("{name}{spec}"),
                    _ => return None,
                });
                Some(name(kept.len() - 1))
            })
        };
        let (row, col) = position(at);
        let mut parse = |f: &str| {
            let set = model.update_cell_with_formula(sheet as u32, row, col, with_equals(f));
            let cell = set
                .ok()
                .and(model.workbook.worksheets[sheet].cell(row, col))?;
            let node = &model.parsed_formulas[sheet][cell.get_formula()? as usize].0;
            let mut node = Node::clone(node);
            let failed = any_node(&mut node, &mut |n| matches!(n, Node::ParseErrorKind { .. }));
            (!failed).then_some((node, matches!(&*cell, Cell::ArrayFormula { .. })))
        };
        let shape = hide(f, false);
        let Some((mut node, array)) = parse(&shape) else {
            continue;
        };
        let text = hide(&shape, true);
        if text != shape {
            let Some(own) = parse(&text) else { continue };
            node = own.0;
        }
        let mut text = serialize(&node, &model.workbook.worksheets[sheet], at, array);
        for (i, own) in kept.iter().enumerate() {
            text = text.replace(&name(i), own);
        }
        out.push(CalcCellUpdate {
            array_range: array.then_some(CellRange::single(at)),
            dynamic_array: array,
            formula_write: FormulaWriteMode::WriteNormalized(text),
            ..cache(id, at, None)
        });
    }
    Ok(out)
}

/// Evaluates the staged workbook and reports only `targets`.
pub(crate) fn evaluate_scoped(
    wb: &XlsxWorkbook,
    w: &WorkingParts,
    graph: &Graph,
    targets: BTreeSet<Key>,
) -> Result<CalcDiff, Keyed> {
    if wb.info.date1904 {
        return Err(XlsxError::Date1904RecalcUnsupported.into());
    }
    let mut session = CalcSession::from_model(wb, from_reader(wb, w, false)?)?;
    // As in `scoped`, a new formula is saved as the model has it.
    let new = |k: &Key| w.keys.written.contains(k) && targets.contains(k);
    (session.written).retain(|k, _| session.cached[k].0 != CellValue::Empty || !new(k));
    session.evaluate();
    session.scoped(wb, &w.keys.written, graph, targets, None)
}

fn writes_formula(edit: &XlsxEdit) -> bool {
    matches!(
        edit,
        XlsxEdit::Set {
            value: EditValue::Formula(_),
            ..
        }
    )
}

pub(crate) fn evaluate_batch(wb: &XlsxWorkbook, edits: &[XlsxEdit]) -> Result<CalcDiff, XlsxError> {
    Ok(evaluate_cells(wb, edits, false)?)
}

/// Evaluates `Set` and `Clear` edits. `indexed` reports a rejected edit as a `BatchError`.
pub(crate) fn evaluate_cells(
    wb: &XlsxWorkbook,
    edits: &[XlsxEdit],
    indexed: bool,
) -> Result<CalcDiff, Keyed> {
    if batch_calc_policy(edits, wb) == CalcPolicy::None
        || (wb.info().sheets.iter().all(|s| s.formula_count == 0)
            && !edits.iter().any(writes_formula))
    {
        return Ok(CalcDiff::default());
    }
    // The caller validates the final overlay, and this session is disposable.
    CalcSession::open(wb)?.apply_cells(wb, edits, indexed)
}

fn spill_value(v: &SpillValue) -> Result<CellValue, String> {
    Ok(match v {
        SpillValue::Number(n) if !n.is_finite() => return Err(format!("non-finite result {n}")),
        SpillValue::Number(n) => CellValue::Number(*n),
        SpillValue::Text(s) => CellValue::Text(s.clone()),
        SpillValue::Boolean(b) => CellValue::Bool(*b),
        SpillValue::Error(e @ (CalcError::NIMPL | CalcError::ERROR | CalcError::CIRC)) => {
            return Err(e.to_string())
        }
        SpillValue::Error(e) => CellValue::Error(e.to_string()),
    })
}

// 0.9.1 has no GETTING_DATA token. Its generic error includes the origin address.
fn getting_data_source(wb: &XlsxWorkbook, origin: &str) -> bool {
    let Some((sheet, address)) = origin.rsplit_once('!') else {
        return false;
    };
    let Some(at) = CellCoord::from_a1(address) else {
        return false;
    };
    reader::read_cell(wb, sheet, at).is_ok_and(|c| {
        c.formula.is_none() && matches!(c.value, CellValue::Error(e) if e == "#GETTING_DATA")
    })
}

/// How the messages of functions, names and tables that IronCalc cannot evaluate start.
const LACKS: [&str; 3] = ["Invalid function", "Defined name ", "table name "];

/// The Excel value of a formula result, or why IronCalc could not really compute it.
fn excel_value(wb: &XlsxWorkbook, v: &FormulaValue) -> Result<CellValue, String> {
    Ok(match v {
        FormulaValue::Number(n) if !n.is_finite() => return Err(format!("non-finite result {n}")),
        FormulaValue::Number(n) => CellValue::Number(*n),
        FormulaValue::Boolean(b) => CellValue::Bool(*b),
        FormulaValue::Text(s) => CellValue::Text(s.clone()),
        FormulaValue::Error {
            ei: CalcError::ERROR,
            d,
        } if d.m.starts_with("Error parsing #GETTING_DATA:")
            || (d.m == "#ERROR!" && getting_data_source(wb, &d.o)) =>
        {
            CellValue::Error("#GETTING_DATA".into())
        }
        // IronCalc-only codes: not Excel error values, so no cached value can be written.
        FormulaValue::Error {
            ei: ei @ (CalcError::NIMPL | CalcError::ERROR | CalcError::CIRC),
            d,
        } => return Err(format!("{ei}: {}", d.m)),
        // A function IronCalc lacks (UDF, add-in, newer Excel) is #NAME? with this message.
        FormulaValue::Error { ei, d } if LACKS.iter().any(|s| d.m.starts_with(s)) => {
            return Err(format!("{ei}: {}", d.m))
        }
        FormulaValue::Error { ei, .. } => CellValue::Error(ei.to_string()),
        FormulaValue::Unevaluated => return Err("not evaluated".into()),
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use bitefoundry_opc::{OpcConfig, PackagePatch};
    use ironcalc_base::expressions::parser::ExpectedTokens;

    fn workbook(rows: &str) -> XlsxWorkbook {
        let package = reader::create_blank_package().unwrap();
        let mut patch = PackagePatch::default();
        let sheet = "xl/worksheets/sheet1.xml";
        let xml = package
            .read_part_xml_utf8(sheet)
            .unwrap()
            .replace("<sheetData/>", &format!("<sheetData>{rows}</sheetData>"));
        patch.replace(sheet, xml);
        XlsxWorkbook::from_bytes(
            package.save_patched_to_bytes(&patch).unwrap(),
            OpcConfig::default(),
        )
        .unwrap()
    }

    fn at(address: &str) -> CellCoord {
        CellCoord::from_a1(address).unwrap()
    }

    fn set(address: &str, value: EditValue) -> XlsxEdit {
        XlsxEdit::Set {
            sheet_id: 1,
            coord: at(address),
            value,
        }
    }

    fn formula(address: &str, f: &str) -> XlsxEdit {
        set(address, EditValue::Formula(f.into()))
    }

    fn clear(range: &str, kind: ClearKind) -> XlsxEdit {
        XlsxEdit::Clear {
            sheet_id: 1,
            range: CellRange::parse(range).unwrap(),
            kind,
        }
    }

    fn update<'a>(diff: &'a CalcDiff, address: &str) -> &'a CalcCellUpdate {
        diff.updates
            .iter()
            .find(|c| c.coord == at(address))
            .unwrap()
    }

    #[test]
    fn isolated_relative_predicates_share_cells_without_masking_each_other() {
        let wb = workbook(
            r#"<row r="5"><c r="B5"><v>20</v></c><c r="C5"><v>12</v></c></row>
            <row r="6"><c r="B6"><v>20</v></c><c r="C6"><v>12</v></c></row>"#,
        );
        let range = CellRange::parse("C5:C6").unwrap();
        let rules = [
            (range, "=AND(C5>0, C5<$B5, ROW()=5)".into()),
            (range, "=AND(COLUMN()=3,C5=12)".into()),
            (range, "=C5=25".into()),
        ];
        let hits = eval_boolean_formulas_isolated(&wb, 1, &[], &rules).unwrap();
        assert!(hits[&(0, at("C5"))]);
        assert!(!hits[&(0, at("C6"))]);
        assert!(hits[&(1, at("C5"))] && hits[&(1, at("C6"))]);
        assert!(!hits[&(2, at("C5"))]);
        let hits = eval_boolean_formulas_isolated(
            &wb,
            1,
            &[(1, at("C5"), EditValue::Number(25.0))],
            &rules,
        )
        .unwrap();
        assert!(!hits[&(0, at("C5"))] && !hits[&(1, at("C5"))]);
        assert!(hits[&(1, at("C6"))] && hits[&(2, at("C5"))]);
    }

    #[test]
    fn isolated_custom_validation_preserves_live_spills() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let (bytes, _) = wb
            .apply_edits_bytes(
                &[
                    set("A1", EditValue::Number(3.0)),
                    formula("B1", "=SEQUENCE(A1)"),
                ],
                Default::default(),
            )
            .unwrap();
        let wb = XlsxWorkbook::from_bytes(bytes, OpcConfig::default()).unwrap();
        let mut live = CalcSession::open(&wb).unwrap();
        live.recalculate_all(&wb).unwrap();
        let before = (live.spills.clone(), live.cached.clone());
        assert_eq!(before.0[&(1, at("B1"))], CellRange::parse("B1:B3").unwrap());
        let rules = [(
            CellRange::single(at("A1")),
            "=AND(A1=2,B2=2,ISBLANK(B3))".into(),
        )];
        let hits = eval_boolean_formulas_isolated(
            &wb,
            1,
            &[(1, at("A1"), EditValue::Formula("=1+1".into()))],
            &rules,
        )
        .unwrap();
        assert!(hits[&(0, at("A1"))]);
        assert_eq!(before, (live.spills.clone(), live.cached.clone()));
        assert_eq!(live.recalculate_all(&wb).unwrap(), CalcDiff::default());
    }

    #[test]
    fn recalculate_all_compares_with_the_working_copy() {
        let mut wb = workbook(concat!(
            r#"<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>A1*2</f><v>4</v></c>"#,
            r#"<c r="C1"><f t="array" ref="C1:C2">A1+1</f><v>4</v></c></row>"#,
            r#"<row r="2"><c r="C2"><v>0</v></c></row>"#,
        ));
        let mut session = CalcSession::open(&wb).unwrap();
        let diff = session.recalculate_all(&wb).unwrap();
        assert_eq!(diff.updates.len(), 2);
        assert_eq!(update(&diff, "B1").value, Some(CellValue::Number(6.0)));
        assert_eq!(update(&diff, "C2").value, Some(CellValue::Number(4.0)));
        assert_eq!(update(&diff, "C2").owner_anchor, Some(at("C1")));
        assert!(session.spill_owners().is_empty());
        assert_eq!(session.recalculate_all(&wb).unwrap(), diff);
        wb.apply_in_memory(&[], &diff, Default::default()).unwrap();
        assert_eq!(session.recalculate_all(&wb).unwrap(), CalcDiff::default());
        wb.info.date1904 = true;
        assert!(matches!(
            session.recalculate_all(&wb),
            Err(XlsxError::Date1904RecalcUnsupported)
        ));
    }

    #[test]
    fn recalculate_all_tracks_spill_resize_and_no_op() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let (bytes, _) = wb
            .apply_edits_bytes(
                &[
                    set("A1", EditValue::Number(3.0)),
                    formula("B1", "=SEQUENCE(A1)"),
                ],
                Default::default(),
            )
            .unwrap();
        let mut wb = XlsxWorkbook::from_bytes(bytes, OpcConfig::default()).unwrap();
        let key = (1, at("B1"));
        let mut session = CalcSession::open(&wb).unwrap();
        assert_eq!(
            session.spill_owners()[&key],
            CellRange::parse("B1:B3").unwrap()
        );
        assert_eq!(session.recalculate_all(&wb).unwrap(), CalcDiff::default());
        wb.apply_in_memory(
            &[set("A1", EditValue::Number(2.0))],
            &CalcDiff::default(),
            Default::default(),
        )
        .unwrap();
        let mut session = CalcSession::open(&wb).unwrap();
        let diff = session.recalculate_all(&wb).unwrap();
        assert_eq!(diff.cleared_spills, [(1, at("B3"))]);
        assert_eq!(
            session.spill_owners()[&key],
            CellRange::parse("B1:B2").unwrap()
        );
        assert_eq!(session.recalculate_all(&wb).unwrap(), diff);
        wb.apply_in_memory(&[], &diff, Default::default()).unwrap();
        assert_eq!(session.recalculate_all(&wb).unwrap(), CalcDiff::default());
    }

    #[test]
    fn metadata_does_not_evaluate_and_mixed_batch_evaluates_once() {
        let wb =
            workbook(r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row>"#);
        let mut edits = vec![XlsxEdit::PageSetup(crate::PageEdit::Clear { sheet_id: 1 })];
        EVALUATIONS.set(0);
        wb.apply_edits_bytes(&edits, Default::default()).unwrap();
        assert_eq!(EVALUATIONS.get(), 0);
        edits.push(set("A1", EditValue::Number(3.)));
        edits.push(set("A1", EditValue::Number(4.)));
        let (_, out) = wb.apply_edits_bytes(&edits, Default::default()).unwrap();
        assert_eq!(EVALUATIONS.get(), 1);
        assert_eq!(out.recalculated[0].after, CellValue::Number(8.));
    }

    #[test]
    fn warm_batches_compare_against_the_last_evaluation() {
        let wb =
            workbook(r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row>"#);
        let mut session = CalcSession::open(&wb).unwrap();
        let diff = session
            .apply_edits_and_evaluate(
                &wb,
                &[formula("C1", "B1+1"), set("A1", EditValue::Number(3.0))],
            )
            .unwrap();
        assert_eq!(update(&diff, "B1").value, Some(CellValue::Number(6.0)));
        assert_eq!(
            update(&diff, "B1").formula_write,
            FormulaWriteMode::PreserveExisting
        );
        assert_eq!(update(&diff, "C1").value, Some(CellValue::Number(7.0)));
        let diff = session
            .apply_edits_and_evaluate(&wb, &[set("A1", EditValue::Number(1.0))])
            .unwrap();
        assert_eq!(update(&diff, "B1").value, Some(CellValue::Number(2.0)));
        assert_eq!(update(&diff, "C1").value, Some(CellValue::Number(3.0)));
        let diff = session
            .apply_edits_and_evaluate(&wb, &[set("D1", EditValue::Bool(true))])
            .unwrap();
        assert_eq!(diff, CalcDiff::default());
    }

    #[test]
    fn full_sheet_clear_visits_populated_cells_only() {
        let wb = workbook(
            r#"<row r="1"><c r="A1"><v>2</v></c></row><row r="1048576"><c r="XFD1048576"><f>A1*3</f><v>6</v></c></row>"#,
        );
        let mut session = CalcSession::open(&wb).unwrap();
        let all = |kind| XlsxEdit::Clear {
            sheet_id: 1,
            range: CellRange::new(at("A1"), at("XFD1048576")),
            kind,
        };
        session
            .apply_edits_and_evaluate(&wb, &[set("C4", EditValue::Text("new".into()))])
            .unwrap();
        assert_eq!(
            session
                .apply_edits_and_evaluate(&wb, &[all(ClearKind::Formats)])
                .unwrap(),
            CalcDiff::default()
        );
        assert_eq!(
            session
                .model
                .get_formatted_cell_value(0, 1048576, 16384)
                .unwrap(),
            "6"
        );
        session
            .apply_edits_and_evaluate(&wb, &[all(ClearKind::Contents)])
            .unwrap();
        for address in ["A1", "C4", "XFD1048576"] {
            let (r, c) = position(at(address));
            assert!(session.model.is_empty_cell(0, r, c).unwrap());
        }
    }

    #[test]
    fn importer_error_uses_reader_for_an_array_without_ref() {
        let wb = workbook(r#"<row r="1"><c r="A1"><f t="array">1+2</f></c></row>"#);
        assert!(!wb.has_importer_incompatible_layout());
        assert!(
            ironcalc::import::load_from_xlsx_bytes(wb.source_bytes(), "workbook", "en", "UTC")
                .is_err()
        );
        let diff = evaluate_batch(&wb, &[set("D1", EditValue::Bool(true))]).unwrap();
        assert_eq!(update(&diff, "A1").value, Some(CellValue::Number(3.0)));
    }

    #[test]
    fn omitted_coordinates_and_legacy_arrays() {
        let wb = workbook(
            r#"<row><c><v>5</v></c><c><f>A1+2</f></c><c><f t="array" ref="C1:C2">A1*2</f></c></row>"#,
        );
        assert!(wb.has_importer_incompatible_layout());
        let mut session = CalcSession::open(&wb).unwrap();
        let diff = session
            .apply_edits_and_evaluate(&wb, &[set("D1", EditValue::Bool(true))])
            .unwrap();
        assert_eq!(update(&diff, "B1").value, Some(CellValue::Number(7.0)));
        assert_eq!(update(&diff, "C2").value, Some(CellValue::Number(10.0)));
        assert_eq!(update(&diff, "C2").owner_anchor, Some(at("C1")));
        assert!(!update(&diff, "C1").dynamic_array);
        for partial in ["C1", "B2:D2"] {
            assert!(matches!(
                session.apply_edits_and_evaluate(&wb, &[clear(partial, ClearKind::All)]),
                Err(XlsxError::ArrayFormulaOverlap { .. })
            ));
        }
        session
            .apply_edits_and_evaluate(&wb, &[clear("B1:D2", ClearKind::All)])
            .unwrap();
        assert!(session.model.is_empty_cell(0, 2, 3).unwrap());
    }

    #[test]
    fn spill_shrink_obstacle_and_anchor_removal() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let mut session = CalcSession::open(&wb).unwrap();
        let diff = session
            .apply_edits_and_evaluate(&wb, &[formula("B2", "=SEQUENCE(3,2)")])
            .unwrap();
        assert_eq!(diff.updates.len(), 6);
        let anchor = update(&diff, "B2");
        assert_eq!(anchor.array_range, CellRange::parse("B2:C4"));
        assert!(anchor.dynamic_array);
        assert_eq!(
            anchor.formula_write,
            FormulaWriteMode::WriteNormalized("_xlfn.SEQUENCE(3,2)".into())
        );
        assert_eq!(update(&diff, "C4").owner_anchor, Some(at("B2")));
        assert_eq!(update(&diff, "C4").value, Some(CellValue::Number(6.0)));
        let diff = session
            .apply_edits_and_evaluate(&wb, &[formula("B2", "=SEQUENCE(2,1)")])
            .unwrap();
        assert_eq!(
            diff.cleared_spills,
            ["C2", "C3", "B4", "C4"].map(|s| (1, at(s)))
        );
        assert_eq!(update(&diff, "B2").array_range, CellRange::parse("B2:B3"));
        assert_eq!(update(&diff, "B3").value, Some(CellValue::Number(2.0)));
        let diff = session
            .apply_edits_and_evaluate(&wb, &[set("B3", EditValue::Number(9.0))])
            .unwrap();
        assert_eq!(
            update(&diff, "B2").value,
            Some(CellValue::Error("#SPILL!".into()))
        );
        assert!(diff.cleared_spills.is_empty());
        let diff = session
            .apply_edits_and_evaluate(&wb, &[set("B3", EditValue::Empty)])
            .unwrap();
        assert_eq!(update(&diff, "B3").value, Some(CellValue::Number(2.0)));
        let diff = session
            .apply_edits_and_evaluate(&wb, &[clear("B2", ClearKind::Contents)])
            .unwrap();
        assert_eq!(diff.cleared_spills, [(1, at("B3"))]);
    }

    #[test]
    fn authoring_uses_character_offsets_and_xml_formulas() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let mut session = CalcSession::open(&wb).unwrap();
        let completion = session.formula_completion(1, 1, 1, "=SU", 3).unwrap();
        assert_eq!(completion.replace_from, 1);
        assert_eq!(
            completion.expecting,
            [ExpectedTokens::FunctionName("SU".into())]
        );
        let mut draft = "='서울'!A1".to_string();
        for reference in ["$A$1", "A$1", "$A1", "A1"] {
            let pos = draft.chars().count();
            let (next, start, end) = session.cycle_reference(&draft, pos, pos).unwrap();
            assert_eq!(next, format!("='서울'!{reference}"));
            assert_eq!((start, end), (next.chars().count(), next.chars().count()));
            draft = next;
        }
        assert_eq!(
            session.cycle_reference("=123", 2, 2).unwrap(),
            ("=123".into(), 2, 2)
        );
        session
            .apply_edits_and_evaluate(&wb, &[formula("B1", "=A1+$C$3")])
            .unwrap();
        assert_eq!(
            session.extend_to(1, at("B1"), at("B2")).unwrap(),
            "=A2+$C$3"
        );
        assert_eq!(
            session
                .canonicalize_formula(1, at("B1"), "=sum(A1:A5)", false)
                .unwrap(),
            "SUM(A1:A5)"
        );
        assert_eq!(
            session
                .canonicalize_formula(1, at("B1"), "SEQUENCE(2)", true)
                .unwrap(),
            "_xlfn.SEQUENCE(2)"
        );
        for name in ["SUM", "TRUE", "FALSE"] {
            assert_eq!(
                lookup_builtin_function(&name.to_lowercase()).as_deref(),
                Some(name)
            );
        }
        assert_eq!(lookup_builtin_function("NO_SUCH_BUILTIN"), None);
    }

    #[test]
    fn date1904_only_blocks_calculation() {
        let mut wb = XlsxWorkbook::create_blank().unwrap();
        wb.info.date1904 = true;
        let scalar = set("A1", EditValue::Number(2.0));
        assert_eq!(
            evaluate_batch(&wb, std::slice::from_ref(&scalar)).unwrap(),
            CalcDiff::default()
        );
        assert!(matches!(
            evaluate_batch(&wb, &[formula("B1", "A1")]),
            Err(XlsxError::Date1904RecalcUnsupported)
        ));
        let mut wb = workbook(r#"<row r="1"><c r="B1"><f>A1</f></c></row>"#);
        wb.info.date1904 = true;
        assert!(matches!(
            evaluate_batch(&wb, &[scalar]),
            Err(XlsxError::Date1904RecalcUnsupported)
        ));
        assert_eq!(
            evaluate_batch(&wb, &[clear("A1:C2", ClearKind::Formats)]).unwrap(),
            CalcDiff::default()
        );
    }

    #[test]
    fn fallback_restores_cached_dynamic_followers_before_first_edit() {
        let wb = workbook(concat!(
            r#"<row><c><v>3</v></c><c cm="2"><f t="array" ref="B1:B3">_xlfn.SEQUENCE(A1)</f><v>1</v></c></row>"#,
            r#"<row><c r="B2"><v>2</v></c></row><row><c r="B3"><v>3</v></c></row>"#,
        ));
        let mut patch = PackagePatch::default();
        let path = "xl/_rels/workbook.xml.rels";
        patch.replace(path, wb.package.read_part_xml_utf8(path).unwrap().replace("</Relationships>",
            r#"<Relationship Id="m" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/></Relationships>"#));
        patch.add("xl/metadata.xml",r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
            <metadataTypes><metadataType name="OTHER"/><metadataType name="XLDAPR"/></metadataTypes>
            <futureMetadata name="XLDAPR"><bk><extLst><ext><xda:dynamicArrayProperties fDynamic="1"/></ext></extLst></bk></futureMetadata>
            <cellMetadata><bk><rc t="1" v="0"/></bk><bk><rc t="2" v="0"/></bk></cellMetadata></metadata>"#);
        let wb = XlsxWorkbook::from_bytes(
            wb.package.save_patched_to_bytes(&patch).unwrap(),
            OpcConfig::default(),
        )
        .unwrap();
        assert!(wb.has_importer_incompatible_layout());
        let diff = evaluate_batch(&wb, &[set("A1", EditValue::Number(2.0))]).unwrap();
        assert_eq!(diff.cleared_spills, [(1, at("B3"))]);
        assert_eq!(update(&diff, "B1").array_range, CellRange::parse("B1:B2"));
        assert_eq!(diff.updates.len(), 1);
    }

    #[test]
    fn fallback_resolves_forward_references_by_tab_and_edits_by_sheet_id() {
        let wb = workbook(r#"<row><c><f>'서울'!A1*2</f></c></row>"#);
        let mut patch = PackagePatch::default();
        let book = "xl/workbook.xml";
        patch.replace(
            book,
            wb.package
                .read_part_xml_utf8(book)
                .unwrap()
                .replace("Sheet1", "Summary")
                .replace(
                    "</sheets>",
                    r#"<sheet name="서울" sheetId="42" r:id="second"/></sheets>"#,
                ),
        );
        let path = "xl/_rels/workbook.xml.rels";
        patch.replace(path, wb.package.read_part_xml_utf8(path).unwrap().replace("</Relationships>",
            r#"<Relationship Id="second" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="data/input.xml"/></Relationships>"#));
        patch.add("xl/data/input.xml", r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#);
        let wb = XlsxWorkbook::from_bytes(
            wb.package.save_patched_to_bytes(&patch).unwrap(),
            OpcConfig::default(),
        )
        .unwrap();
        let mut session = CalcSession::open(&wb).unwrap();
        let edit = XlsxEdit::Set {
            sheet_id: 42,
            coord: at("A1"),
            value: EditValue::Number(7.0),
        };
        let diff = session.apply_edits_and_evaluate(&wb, &[edit]).unwrap();
        assert_eq!(update(&diff, "A1").sheet_id, 1);
        assert_eq!(update(&diff, "A1").value, Some(CellValue::Number(14.0)));
        assert!(matches!(
            session.extend_to(2, at("A1"), at("A2")),
            Err(XlsxError::SheetNotFound(_))
        ));
    }

    #[test]
    fn invalid_input_is_rejected_before_replacing_a_spill() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let mut session = CalcSession::open(&wb).unwrap();
        session
            .apply_edits_and_evaluate(&wb, &[formula("A1", "SEQUENCE(2)")])
            .unwrap();
        for bad in [f64::NAN, f64::INFINITY] {
            let edit = set("A1", EditValue::Number(bad));
            assert!(matches!(
                session.apply_edits_and_evaluate(&wb, &[edit]),
                Err(XlsxError::NonFiniteNumber { .. })
            ));
        }
        let invalid = XlsxEdit::Set {
            sheet_id: 1,
            coord: CellCoord { row: 0, col: 1 },
            value: EditValue::Empty,
        };
        assert!(matches!(
            session.apply_edits_and_evaluate(&wb, &[invalid]),
            Err(XlsxError::InvalidAddress(_))
        ));
        assert_eq!(
            session.model.get_formatted_cell_value(0, 2, 1).unwrap(),
            "2"
        );
    }

    #[test]
    fn getting_data_is_an_excel_error() {
        let wb = workbook(r#"<row><c t="e"><v>#GETTING_DATA</v></c></row>"#);
        let diff =
            evaluate_batch(&wb, &[formula("B1", "A1"), formula("C1", "=#GETTING_DATA")]).unwrap();
        for address in ["B1", "C1"] {
            assert_eq!(
                update(&diff, address).value,
                Some(CellValue::Error("#GETTING_DATA".into()))
            );
        }
    }

    #[test]
    fn engine_failures_and_excel_errors_are_distinct() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        for f in ["SHEETS(B2)", "UNKNOWN_CUSTOM_FUNC(B2)", "A1+1"] {
            assert!(matches!(evaluate_batch(&wb, &[formula("A1", f)]),
                    Err(XlsxError::UncomputableFormula { sheet, coord, .. }) if sheet == "Sheet1" && coord == "A1"));
        }
        for (f, expected) in [
            ("1/0", "#DIV/0!"),
            ("#REF!", "#REF!"),
            ("NA()", "#N/A"),
            ("#VALUE!", "#VALUE!"),
            ("#NAME?", "#NAME?"),
            ("#NUM!", "#NUM!"),
            ("#NULL!", "#NULL!"),
            ("#SPILL!", "#SPILL!"),
            ("#CALC!", "#CALC!"),
        ] {
            let diff = evaluate_batch(&wb, &[formula("A1", f)]).unwrap();
            assert_eq!(
                update(&diff, "A1").value,
                Some(CellValue::Error(expected.into()))
            );
        }
    }

    #[test]
    fn overlay_reader_matches_the_importer() {
        let rows = concat!(
            r#"<row r="1"><c r="A1"><v>45306.25</v></c><c r="D1"><f t="array" ref="D1:D2">A1:A2*2</f><v>90612.5</v></c></row>"#,
            r#"<row r="2"><c r="A2"><v>2</v></c><c r="D2"><v>4</v></c></row>"#,
        );
        let formulas = [
            formula("B1", r#"=TEXT(A1,"yyyy-mm-dd hh:mm")"#),
            formula("C1", "=DATE(2024,1,15)+A2"),
            formula("E1", "=SEQUENCE(A2)"),
        ];
        let (bytes, _) = workbook(rows)
            .apply_edits_bytes(&formulas, Default::default())
            .unwrap();
        let mut overlay = XlsxWorkbook::from_bytes(bytes, OpcConfig::default()).unwrap();
        let note = set("Z9", EditValue::Text("x".into()));
        (overlay.apply_in_memory(&[note], &CalcDiff::default(), Default::default())).unwrap();
        let saved = XlsxWorkbook::from_bytes(overlay.to_zip_bytes().unwrap(), OpcConfig::default())
            .unwrap();
        assert!(overlay.has_overlay() && !saved.has_overlay());
        let edits = [
            set("A1", EditValue::Number(45307.5)),
            set("A2", EditValue::Number(3.0)),
        ];
        let [imported, read] = [&saved, &overlay].map(|wb| {
            let mut session = CalcSession::open(wb).unwrap();
            session.apply_edits_and_evaluate(wb, &edits).unwrap()
        });
        assert_eq!(imported, read);
        let text = CellValue::Text("2024-01-16 12:00".into());
        assert_eq!(update(&read, "B1").value, Some(text));
        assert_eq!(update(&read, "C1").value, Some(CellValue::Number(45309.0)));
        assert_eq!(update(&read, "D2").value, Some(CellValue::Number(6.0)));
        assert_eq!(update(&read, "E3").value, Some(CellValue::Number(3.0)));
    }

    #[test]
    fn calc_decodes_cdata_comments_and_crlf_in_xml_character_data() {
        let cases = [
            (
                r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f><![CDATA[IF(A1<3,1,0)]]></f><v>1</v></c></row>"#,
                0.0,
            ),
            (
                r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1+LEN(C1)</f><v>5</v></c><c r="C1" t="inlineStr"><is><t><![CDATA[a<b]]></t></is></c></row>"#,
                7.0,
            ),
            (
                r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1+LEN(C1)</f><v>5</v></c><c r="C1" t="inlineStr"><is><t>a<!--ignored-->bc</t></is></c></row>"#,
                7.0,
            ),
            (
                "<row r=\"1\"><c r=\"A1\"><v>2</v></c><c r=\"B1\"><f>A1+LEN(C1)</f><v>5</v></c><c r=\"C1\" t=\"inlineStr\"><is><t>a\r\nb</t></is></c></row>",
                7.0,
            ),
            (
                "<row r=\"1\"><c r=\"A1\"><v>2</v></c><c r=\"B1\"><f>A1+LEN(C1)</f><v>6</v></c><c r=\"C1\" t=\"inlineStr\"><is><t>\u{FEFF}a\rb</t></is></c></row>",
                8.0,
            ),
            (
                "<row r=\"1\"><c r=\"A1\"><v>2</v></c><c r=\"B1\"><f>A1+LEN(C1)</f><v>19</v></c><c r=\"C1\" t=\"inlineStr\"><is><t>\u{FEFF}\u{FEFF}Sales &amp; Costs\r\nQ1</t></is></c></row>",
                22.0,
            ),
        ];
        for (rows, want) in cases {
            let (bytes, _) = workbook(rows)
                .apply_edits_bytes(&[set("A1", EditValue::Number(4.0))], Default::default())
                .unwrap();
            let reopened = XlsxWorkbook::from_bytes(bytes, OpcConfig::default()).unwrap();
            let sheet = reopened.read_sheet("Sheet1").unwrap();
            assert_eq!(
                sheet.cells[&(1, 2)].value,
                CellValue::Number(want),
                "{rows}"
            );
        }
        let bom_label = "<row r=\"1\"><c r=\"C1\" t=\"inlineStr\"><is><t>\u{FEFF}Sales &amp; Costs\r\nQ1</t></is></c></row>";
        let wb = workbook(bom_label);
        let sheet = wb.read_sheet("Sheet1").unwrap();
        assert_eq!(
            sheet.cells[&(1, 3)].value,
            CellValue::Text("\u{FEFF}Sales & Costs\nQ1".into())
        );
    }
}
