use crate::coords::{contains, range_text, transform_formula_at, TransformKind};
use crate::deps::refresh_keys;
use crate::reader::{self, attr, flag, number, rel_kind, walk, ParsedSheet, RawCell};
use crate::struct_edit::{insert_worksheet_child_ordered, WorkingParts};
use crate::styles::StylesTable;
use crate::xml_util::{
    self as xml, attribute, elements, prefix, splice, xml_escape_attr, xml_escape_text, Element,
};
use crate::{patch::MAX_FORMAT_CELLS, types::*, XlsxWorkbook};
use bitefoundry_opc::{rels_path_for, resolve_rel_target};
use quick_xml::events::BytesStart;
use std::cmp::Ordering;
use std::collections::{BTreeMap, BTreeSet};

type Result<T = (), E = XlsxError> = std::result::Result<T, E>;

fn sheet(wb: &XlsxWorkbook, id: u32) -> Result<&SheetInfo> {
    wb.info
        .sheets
        .iter()
        .find(|s| s.sheet_id == id)
        .ok_or_else(|| XlsxError::SheetNotFound(id.to_string()))
}

fn check_range(r: CellRange) -> Result {
    if !r.is_valid() {
        return Err(XlsxError::InvalidAddress(range_text(r)));
    }
    Ok(())
}

// Match on character boundaries so case conversion never changes replacement offsets.
fn matches(text: &str, query: &FindQuery) -> Vec<std::ops::Range<usize>> {
    let mut hits = Vec::new();
    if query.text.is_empty() {
        return hits;
    }
    let mut start = 0;

    for (i, _) in text.char_indices() {
        if i < start {
            continue;
        }
        if query.whole_cell && i != 0 {
            break;
        }
        let mut chars = text[i..].chars();
        let equal = query.text.chars().all(|b| {
            chars.next().is_some_and(|a| {
                a == b || (!query.case_sensitive && a.to_lowercase().eq(b.to_lowercase()))
            })
        });
        let end = text.len() - chars.as_str().len();
        if equal && (!query.whole_cell || end == text.len()) {
            hits.push(i..end);
            start = end;
        }
    }
    hits
}

/// The first hit of [`matches`] without collecting the rest.
fn first_match(text: &str, query: &FindQuery) -> Option<std::ops::Range<usize>> {
    let q = query.text.as_str();
    if q.is_empty() {
        return None;
    }
    if query.case_sensitive || text.is_ascii() && q.is_ascii() {
        let same = |a: &[u8]| {
            if query.case_sensitive {
                a == q.as_bytes()
            } else {
                a.eq_ignore_ascii_case(q.as_bytes())
            }
        };
        if query.whole_cell {
            return same(text.as_bytes()).then_some(0..text.len());
        }
        let at = if query.case_sensitive {
            text.find(q)
        } else {
            text.as_bytes().windows(q.len()).position(same)
        };
        return at.map(|i| i..i + q.len());
    }
    for (i, _) in text.char_indices() {
        if query.whole_cell && i != 0 {
            break;
        }
        let mut chars = text[i..].chars();
        let equal = q.chars().all(|b| {
            chars
                .next()
                .is_some_and(|a| a == b || a.to_lowercase().eq(b.to_lowercase()))
        });
        let end = text.len() - chars.as_str().len();
        if equal && (!query.whole_cell || end == text.len()) {
            return Some(i..end);
        }
    }
    None
}

/// Additional metadata for the compact FindMatch wire type.
pub struct FindHit<'a> {
    pub matched: FindMatch,
    pub sheet_name: &'a str,
    pub sheet_visibility: SheetVisibility,
    pub is_formula: bool,
    locked: bool,
}

impl XlsxWorkbook {
    /// The AutoFilter owner for `range`: the table it lies in with the table's range, even
    /// a table without a filter, else the worksheet with `range`.
    pub fn filter_owner(
        &self,
        sheet_id: u32,
        range: CellRange,
    ) -> Result<(FilterOwner, CellRange)> {
        check_range(range)?;
        Target::load(&WorkingParts::new(&self.package), self, sheet_id)?.owner(range)
    }

    pub fn find_cells(&self, query: &FindQuery) -> Result<Vec<FindMatch>> {
        Ok(self
            .find_hits(query)?
            .into_iter()
            .map(|h| h.matched)
            .collect())
    }

    pub fn find_hits(&self, query: &FindQuery) -> Result<Vec<FindHit<'_>>> {
        let id = match query.scope {
            FindScope::Workbook => None,
            FindScope::Sheet { sheet_id } => Some(sheet_id),
            FindScope::Range { sheet_id, range } => {
                check_range(range)?;
                Some(sheet_id)
            }
        };
        if let Some(id) = id {
            sheet(self, id)?;
        }
        let mut hits = vec![];
        for s in self
            .info
            .sheets
            .iter()
            .filter(|s| id.is_none_or(|i| i == s.sheet_id))
        {
            let d = &self.parsed[&s.part_path];
            let start = hits.len();
            let cells: Box<dyn Iterator<Item = &RawCell>> = match query.scope {
                FindScope::Range { range, .. } => Box::new(d.cells_in(range)),
                _ => Box::new(d.cells.iter()),
            };
            for c in cells {
                let style = d.effective_style(c.coord, c.s);
                let text = match query.mode {
                    FindMode::Values => match reader::cell_value(self, &s.part_path, c)? {
                        CellValue::Empty => continue,
                        CellValue::Text(t)
                            if self
                                .styles
                                .num_fmt(style)
                                .is_none_or(|f| f == "General" || f == "@") =>
                        {
                            t
                        }
                        v => display(self, &self.styles, d, c, &v),
                    },
                    FindMode::Formulas => {
                        let Some(f) = &c.formula else { continue };
                        if d.protection.protected && self.styles.hidden(style) {
                            continue;
                        }
                        format!("={f}")
                    }
                };
                if let Some(span) = first_match(&text, query) {
                    hits.push(FindHit {
                        matched: FindMatch {
                            sheet_id: s.sheet_id,
                            coord: c.coord,
                            match_start: span.start,
                            match_end: span.end,
                            text,
                        },
                        sheet_name: &s.name,
                        sheet_visibility: d.view.visibility,
                        is_formula: c.formula.is_some(),
                        locked: d.protection.protected && self.styles.locked(style),
                    })
                }
            }
            hits[start..].sort_unstable_by_key(|h| h.matched.coord);
        }
        Ok(hits)
    }

    pub fn plan_replace(&self, query: &FindQuery, replacement: &str) -> Result<ReplacePlan> {
        let mut plan = ReplacePlan::default();
        #[cfg(feature = "calc")]
        let mut calc = None;
        for hit in self.find_hits(query)? {
            let FindMatch {
                sheet_id,
                coord,
                ref text,
                ..
            } = hit.matched;
            if query.mode == FindMode::Values && hit.is_formula {
                plan.skipped_formulas += 1;
                plan.skipped_coords.push((hit.sheet_name.into(), coord));
            } else {
                if hit.locked {
                    return Err(XlsxError::ProtectedSheet {
                        sheet: hit.sheet_name.into(),
                        coord: Some(coord.to_a1()),
                    });
                }
                let after = splice(
                    text,
                    matches(text, query)
                        .into_iter()
                        .map(|r| (r, replacement.into()))
                        .collect(),
                );
                let value = match query.mode {
                    FindMode::Values => EditValue::parse_user_input(&after),
                    #[cfg(not(feature = "calc"))]
                    FindMode::Formulas => return Err(XlsxError::CalcUnavailable),
                    #[cfg(feature = "calc")]
                    FindMode::Formulas => {
                        xml::validate_xml10_str(&coord.to_a1(), &after)?;
                        if calc.is_none() {
                            calc = Some(crate::calc::CalcSession::open(self)?);
                        }
                        calc.as_mut()
                            .unwrap()
                            .canonicalize_formula(sheet_id, coord, &after, false)?;
                        EditValue::Formula(after)
                    }
                };
                plan.edits.push(XlsxEdit::Set {
                    sheet_id,
                    coord,
                    value,
                });
            }
            plan.matches.push(hit.matched);
        }
        Ok(plan)
    }
}

impl ReplacePlan {
    /// Resolve sheet names against the workbook used for planning. Skipped hits have no edit.
    pub fn preview(&self, wb: &XlsxWorkbook) -> Result<Vec<(String, CellCoord, String, String)>> {
        let mut edits = self.edits.iter().peekable();
        let mut rows = vec![];
        for m in &self.matches {
            let Some(XlsxEdit::Set {
                sheet_id,
                coord,
                value,
            }) = edits.peek()
            else {
                break;
            };
            if *sheet_id != m.sheet_id || *coord != m.coord {
                continue;
            }
            let after = match value {
                EditValue::Bool(b) => b.to_string().to_uppercase(),
                EditValue::Number(n) => n.to_string(),
                EditValue::Text(s) | EditValue::Error(s) | EditValue::Formula(s) => s.clone(),
                EditValue::Empty => String::new(),
            };
            rows.push((
                sheet(wb, *sheet_id)?.name.clone(),
                *coord,
                m.text.clone(),
                after,
            ));
            edits.next();
        }
        Ok(rows)
    }
}

#[derive(Default)]
pub(crate) struct FilterReader {
    range: Option<CellRange>,
    columns: Vec<FilterColumnMeta>,
    sort: Option<SortStateMeta>,
    headers: Option<u32>,
    totals: Option<u32>,
}

impl FilterReader {
    pub(crate) fn read(&mut self, part: &str, path: &str, e: &BytesStart) -> Result<(), XlsxError> {
        let path = path
            .strip_prefix("/worksheet")
            .or_else(|| path.strip_prefix("/table"))
            .unwrap_or(path);
        let range =
            || Ok::<_, XlsxError>(attr(part, e, "ref")?.as_deref().and_then(CellRange::parse));
        let rule = self.columns.last_mut().map(|c| &mut c.rule);
        match path {
            "" => {
                self.headers = number(part, e, "headerRowCount")?;
                self.totals = number(part, e, "totalsRowCount")?;
            }
            "/autoFilter" => self.range = range()?,
            "/autoFilter/filterColumn" => self.columns.push(FilterColumnMeta {
                col_offset: number(part, e, "colId")?.unwrap_or(0),
                rule: FilterColumnRule::Clear,
            }),
            "/autoFilter/filterColumn/filters" => {
                *rule.unwrap() = FilterColumnRule::Values {
                    include_blank: flag(part, e, "blank", false)?,
                    values: Vec::new(),
                };
            }
            "/autoFilter/filterColumn/filters/filter" => {
                if let Some(FilterColumnRule::Values { values, .. }) = rule {
                    values.extend(attr(part, e, "val")?);
                }
            }
            "/autoFilter/filterColumn/customFilters" => {
                *rule.unwrap() = FilterColumnRule::Custom {
                    and: flag(part, e, "and", false)?,
                    predicates: Vec::new(),
                };
            }
            "/autoFilter/filterColumn/customFilters/customFilter" => {
                let op = match attr(part, e, "operator")?.as_deref() {
                    Some("lessThan") => FilterOp::LessThan,
                    Some("lessThanOrEqual") => FilterOp::LessThanOrEqual,
                    Some("greaterThan") => FilterOp::GreaterThan,
                    Some("greaterThanOrEqual") => FilterOp::GreaterThanOrEqual,
                    Some("notEqual") => FilterOp::NotEqual,
                    _ => FilterOp::Equal,
                };
                if let Some(FilterColumnRule::Custom { predicates, .. }) = rule {
                    predicates.push((op, attr(part, e, "val")?.unwrap_or_default()));
                }
            }
            "/autoFilter/filterColumn/top10"
            | "/autoFilter/filterColumn/dynamicFilter"
            | "/autoFilter/filterColumn/colorFilter"
            | "/autoFilter/filterColumn/iconFilter"
            | "/autoFilter/filterColumn/filters/dateGroupItem" => {
                let kind = path.rsplit('/').next().unwrap_or_default().into();
                *rule.unwrap() = FilterColumnRule::Unsupported { kind };
            }
            "/autoFilter/sortState" | "/sortState" => {
                if let Some(range) = range()? {
                    self.sort = Some(SortStateMeta {
                        range,
                        case_sensitive: flag(part, e, "caseSensitive", false)?,
                        keys: Vec::new(),
                    });
                }
            }
            "/autoFilter/sortState/sortCondition" | "/sortState/sortCondition" => {
                if let (Some(sort), Some(key)) = (&mut self.sort, range()?) {
                    sort.keys.push(SortKey {
                        col_offset: key.start.col.saturating_sub(sort.range.start.col),
                        descending: flag(part, e, "descending", false)?,
                    });
                }
            }
            _ => {}
        }
        Ok(())
    }

    pub(crate) fn finish(self, view: &mut SheetViewMeta, owner: FilterOwner) {
        if let Some(range) = self.range {
            view.auto_filters.push(AutoFilterMeta {
                owner,
                range,
                columns: self.columns,
                sort_state: self.sort,
                header_row_count: self.headers.unwrap_or(1),
                totals_row_count: self.totals.unwrap_or(0),
            });
        } else if owner == FilterOwner::Worksheet {
            view.sort_state = self.sort;
        }
    }
}

/// Reads table filters and records the related parts a reload must watch.
pub(crate) fn read_tables(
    package: &WorkingParts,
    sheet: &str,
    data: &mut ParsedSheet,
) -> Result<(), XlsxError> {
    if package.has(&rels_path_for(sheet)) {
        for rel in package.rels(sheet)? {
            match rel_kind(&rel) {
                Some("table") => {}
                Some("comments" | "threadedComment" | "vmlDrawing") => {
                    data.comment_paths
                        .push(resolve_rel_target(sheet, &rel.target)?);
                    continue;
                }
                _ => continue,
            }
            let part = resolve_rel_target(sheet, &rel.target)?;
            let mut filter = FilterReader::default();
            let mut table = None;
            walk(&part, &package.xml(&part)?, |path, node| {
                if let Some(e) = node.tag {
                    crate::tables::read(&part, path, e, &mut table)?;
                    filter.read(&part, path, e)?;
                }
                Ok(())
            })?;
            data.tables.extend(table.map(|t| TableInfo {
                sheet_id: data.view.sheet_id,
                sheet: data.view.name.clone(),
                rel_id: rel.id.clone(),
                ..t
            }));
            filter.finish(&mut data.view, FilterOwner::Table { rel_id: rel.id });
            data.table_paths.push(part);
        }
    }
    Ok(())
}

#[derive(Default, Debug, Clone, PartialEq, Eq)]
pub struct HiddenRowReasons {
    pub manual: BTreeSet<u32>,
    pub outline: BTreeSet<u32>,
    pub filter: BTreeSet<u32>,
}

impl HiddenRowReasons {
    pub fn union(&self) -> BTreeSet<u32> {
        self.manual
            .iter()
            .chain(&self.outline)
            .chain(&self.filter)
            .copied()
            .collect()
    }
}

type Values = BTreeMap<CellCoord, (CellValue, String)>;

fn display(
    wb: &XlsxWorkbook,
    styles: &StylesTable,
    d: &ParsedSheet,
    c: &RawCell,
    v: &CellValue,
) -> String {
    let style = d.effective_style(c.coord, c.s);
    crate::format::format_cell_display(v, styles.num_fmt(style).as_deref(), wb.info.date1904)
}

/// Values of sort keys, and display text of filtered columns when `need_display`.
fn values(
    wb: &XlsxWorkbook,
    styles: &StylesTable,
    part: &str,
    d: &ParsedSheet,
    keys: Option<&SortEdit>,
    need_display: bool,
) -> Result<Values> {
    let mut cells = Values::new();
    let active = need_display && d.view.auto_filters.iter().any(|f| !f.columns.is_empty());
    if !active && keys.is_none() {
        return Ok(cells);
    }
    for c in &d.cells {
        let filtered = active
            && d.view.auto_filters.iter().any(|f| {
                contains(f.range, c.coord)
                    && f.columns
                        .iter()
                        .any(|k| k.col_offset == c.coord.col - f.range.start.col)
            });
        if filtered
            || keys.is_some_and(|e| {
                contains(e.range, c.coord)
                    && e.keys
                        .iter()
                        .any(|k| k.col_offset == c.coord.col - e.range.start.col)
            })
        {
            let v = reader::cell_value(wb, part, c)?;
            let text = if filtered {
                display(wb, styles, d, c, &v)
            } else {
                String::new()
            };
            cells.insert(c.coord, (v, text));
        }
    }
    Ok(cells)
}

/// Excel custom filters encode contains, begins/ends with and their negations
/// as equal/notEqual with * and ?. A tilde quotes the next wildcard.
fn wildcard(text: &str, pattern: &str) -> bool {
    let mut p = pattern.chars().peekable();
    let mut matched = vec![true];
    matched.resize(text.chars().count() + 1, false);
    while let Some(ch) = p.next() {
        if ch == '*' {
            for i in 1..matched.len() {
                matched[i] |= matched[i - 1];
            }
        } else {
            let literal = if ch == '~' && matches!(p.peek(), Some('?' | '*' | '~')) {
                p.next().unwrap()
            } else {
                ch
            };
            let mut prev = std::mem::take(&mut matched[0]);
            for (hit, c) in matched[1..].iter_mut().zip(text.chars()) {
                prev = std::mem::replace(hit, prev && (ch == '?' || literal == c));
            }
        }
    }
    *matched.last().unwrap()
}

#[cfg(test)]
fn accepts(rule: &FilterColumnRule, cell: Option<&(CellValue, String)>) -> bool {
    CompiledRule::new(rule).accepts(cell)
}

/// A filter rule with its arguments lowercased and parsed once per column.
enum CompiledRule {
    Clear,
    Unsupported,
    Values {
        values: std::collections::HashSet<String>,
        include_blank: bool,
    },
    Custom {
        and: bool,
        predicates: Vec<(FilterOp, String, Option<f64>)>,
    },
}

impl CompiledRule {
    fn new(rule: &FilterColumnRule) -> Self {
        match rule {
            FilterColumnRule::Clear => Self::Clear,
            FilterColumnRule::Unsupported { .. } => Self::Unsupported,
            FilterColumnRule::Values {
                values,
                include_blank,
            } => Self::Values {
                values: values.iter().map(|s| s.to_lowercase()).collect(),
                include_blank: *include_blank,
            },
            FilterColumnRule::Custom { and, predicates } => Self::Custom {
                and: *and,
                predicates: predicates
                    .iter()
                    .map(|(op, arg)| (*op, arg.to_lowercase(), arg.parse().ok()))
                    .collect(),
            },
        }
    }

    fn accepts(&self, cell: Option<&(CellValue, String)>) -> bool {
        match self {
            Self::Clear | Self::Unsupported => true,
            Self::Values {
                values,
                include_blank,
            } => match cell.map_or(("", true), |(v, s)| (s.as_str(), blank(v))) {
                (_, true) => *include_blank,
                (text, false) => values.contains(&text.to_lowercase()),
            },
            Self::Custom { and, predicates } => {
                let (v, text) = cell.map_or((&CellValue::Empty, ""), |(v, s)| (v, s.as_str()));
                let text = text.to_lowercase();
                let mut test = predicates
                    .iter()
                    .map(|(op, arg, n)| custom(v, &text, *op, arg, *n));
                if *and {
                    test.all(|t| t)
                } else {
                    test.any(|t| t)
                }
            }
        }
    }
}

fn blank(v: &CellValue) -> bool {
    matches!(v, CellValue::Empty) || matches!(v, CellValue::Text(t) if t.is_empty())
}

fn custom(v: &CellValue, text: &str, op: FilterOp, arg: &str, number: Option<f64>) -> bool {
    use FilterOp::*;
    let blank = blank(v);
    let numeric = match v {
        CellValue::Number(n) => number.and_then(|a| n.partial_cmp(&a)),
        _ => None,
    };
    if matches!(op, Equal | NotEqual) {
        let equal = if arg.is_empty() {
            blank
        } else {
            numeric.map_or_else(|| !blank && wildcard(text, arg), |o| o.is_eq())
        };
        return equal == (op == Equal);
    }
    if blank {
        return false;
    }
    let cmp = numeric.unwrap_or_else(|| text.cmp(arg));
    match op {
        LessThan => cmp.is_lt(),
        LessThanOrEqual => cmp.is_le(),
        GreaterThan => cmp.is_gt(),
        GreaterThanOrEqual => cmp.is_ge(),
        _ => unreachable!(),
    }
}

/// Rows the filters hide. Inference (`stored: None`) tests only rows already `hidden`; a save
/// tests every row and stops before hiding more than `MAX_FORMAT_CELLS` rows it must create.
/// An unsupported rule cannot be re-evaluated, so the rows of its filter keep their state.
pub(crate) fn evaluate_filter_hidden_rows(
    filters: &[AutoFilterMeta],
    cells: &Values,
    hidden: &BTreeSet<u32>,
    stored: Option<&BTreeMap<u32, std::ops::Range<usize>>>,
) -> Result<BTreeSet<u32>> {
    let mut out = BTreeSet::new();
    let mut created = 0;
    for f in filters {
        let first = f.range.start.row.saturating_add(f.header_row_count);
        let last = f.range.end.row.saturating_sub(f.totals_row_count);
        if f.columns.is_empty() || first > last {
            continue;
        }
        let rules: Vec<_> = f
            .columns
            .iter()
            .map(|k| {
                (
                    f.range.start.col.saturating_add(k.col_offset),
                    CompiledRule::new(&k.rule),
                )
            })
            .filter(|(col, _)| *col <= f.range.end.col)
            .collect();
        if rules
            .iter()
            .any(|(_, r)| matches!(r, CompiledRule::Unsupported))
        {
            out.extend(hidden.range(first..=last));
            continue;
        }
        let rejects = |row| {
            (rules.iter()).any(|(col, r)| !r.accepts(cells.get(&CellCoord { row, col: *col })))
        };
        let Some(stored) = stored else {
            out.extend(hidden.range(first..=last).filter(|&&row| rejects(row)));
            continue;
        };
        for row in first..=last {
            if rejects(row) && !out.contains(&row) {
                if !stored.contains_key(&row) {
                    created += 1;
                    if created > MAX_FORMAT_CELLS {
                        return Err(unsupported(format!(
                            "the filter would hide more than {MAX_FORMAT_CELLS} empty rows"
                        )));
                    }
                }
                out.insert(row);
            }
        }
    }
    Ok(out)
}

/// Infer only on first open. Keep the result across subsequent edits, since
/// a single hidden bit cannot distinguish manual and filter overlap.
pub fn infer_hidden_reasons(wb: &XlsxWorkbook, sheet_id: u32) -> Result<HiddenRowReasons> {
    infer_working(&WorkingParts::new(&wb.package), wb, sheet_id)
}
/// Why the rows of a sheet are hidden, found once before the batch first changes them.
pub(crate) fn snapshot<'r>(
    w: &WorkingParts,
    wb: &XlsxWorkbook,
    id: u32,
    reasons: &'r mut BTreeMap<u32, HiddenRowReasons>,
) -> Result<&'r mut HiddenRowReasons> {
    use std::collections::btree_map::Entry;
    Ok(match reasons.entry(id) {
        Entry::Vacant(v) => v.insert(infer_working(w, wb, id)?),
        Entry::Occupied(o) => o.into_mut(),
    })
}
fn infer_working(w: &WorkingParts, wb: &XlsxWorkbook, sheet_id: u32) -> Result<HiddenRowReasons> {
    let part = &sheet(wb, sheet_id)?.part_path;
    let d = &wb.parsed[part];
    let view = &d.view;
    if view.hidden_rows.is_empty() {
        return Ok(HiddenRowReasons::default());
    }
    let filter = if view.auto_filters.iter().all(|f| f.columns.is_empty()) {
        BTreeSet::new()
    } else if view.auto_filters.iter().any(|f| f.totals_row_count != 0) {
        Target::load(w, wb, sheet_id)?.filtered(wb, d, None)?
    } else {
        let cells = values(wb, &wb.styles, part, d, None, true)?;
        evaluate_filter_hidden_rows(&view.auto_filters, &cells, &view.hidden_rows, None)?
    };
    let mut reasons = HiddenRowReasons {
        filter,
        ..Default::default()
    };
    if !view.row_outline.is_empty() {
        for (&summary, &(level, collapsed)) in &view.row_outline {
            if !collapsed {
                continue;
            }
            let mut r = summary;
            loop {
                let next = if d.summary_below {
                    r.checked_sub(1)
                } else {
                    r.checked_add(1).filter(|&n| n <= CellCoord::MAX_ROW)
                };
                let Some(next) = next else { break };
                r = next;
                if !view.row_outline.get(&r).is_some_and(|o| o.0 > level) {
                    break;
                }
                if view.hidden_rows.contains(&r) {
                    reasons.outline.insert(r);
                }
            }
        }
    }
    reasons.manual = view
        .hidden_rows
        .difference(&reasons.union())
        .copied()
        .collect();
    if let Some(manual) = wb.manual_rows.get(&sheet_id) {
        // A value edit can make a previously filtered row match. The old
        // hidden bit still belongs to the filter until Reapply runs.
        reasons.manual = manual.intersection(&view.hidden_rows).copied().collect();
        reasons
            .filter
            .extend(view.hidden_rows.difference(&reasons.union()));
    }
    Ok(reasons)
}

fn unsupported(msg: impl Into<String>) -> XlsxError {
    XlsxError::UnsupportedStructuralOp(msg.into())
}

fn wrap(tag: &str, content: &str) -> String {
    let name = tag[1..]
        .split([' ', '\n', '\t', '\r', '/', '>'])
        .next()
        .unwrap();
    format!(
        "{}>{content}</{name}>",
        tag.trim_end_matches('>').trim_end_matches('/')
    )
}

fn insert(x: &str, parent: &Element, pos: usize, body: String) -> String {
    if parent.open(x).ends_with("/>") {
        splice(
            x,
            vec![(parent.start..parent.end, wrap(parent.open(x), &body))],
        )
    } else {
        splice(x, vec![(pos..pos, body)])
    }
}

fn rule_xml(p: &str, rule: &FilterColumnRule) -> Result<String> {
    let mut body = String::new();
    let val = |s: &str| -> Result<String> {
        xml::validate_xml10_str("filterColumn", s)?;
        Ok(xml_escape_attr(s))
    };
    match rule {
        FilterColumnRule::Clear => return Ok(body),
        FilterColumnRule::Unsupported { kind } => {
            return Err(unsupported(format!("{kind} filters are read-only")))
        }
        FilterColumnRule::Values {
            values,
            include_blank,
        } => {
            body += &format!("<{p}filters blank=\"{}\">", u8::from(*include_blank));
            for s in values {
                body += &format!("<{p}filter val=\"{}\"/>", val(s)?)
            }
            body += &format!("</{p}filters>");
        }
        FilterColumnRule::Custom { and, predicates } => {
            if !(1..=2).contains(&predicates.len()) {
                return Err(unsupported("customFilters requires one or two predicates"));
            }
            body += &format!("<{p}customFilters and=\"{}\">", u8::from(*and));
            for (op, s) in predicates {
                let op = match op {
                    FilterOp::Equal => "equal",
                    FilterOp::NotEqual => "notEqual",
                    FilterOp::LessThan => "lessThan",
                    FilterOp::LessThanOrEqual => "lessThanOrEqual",
                    FilterOp::GreaterThan => "greaterThan",
                    FilterOp::GreaterThanOrEqual => "greaterThanOrEqual",
                };
                body += &format!("<{p}customFilter operator=\"{op}\" val=\"{}\"/>", val(s)?)
            }
            body += &format!("</{p}customFilters>");
        }
    }
    Ok(body)
}

fn ref_range(n: &Element, x: &str) -> Option<CellRange> {
    CellRange::parse(xml::attr(n.open(x), "ref")?)
}

fn filter_xml(x: &str, edit: &FilterEdit) -> Result<String> {
    let ns = elements(x)?;
    let root = &ns[0];
    let p = prefix(root.open(x));
    let filter = root.children(&ns, "autoFilter").next();
    if let FilterEdit::Toggle { range, .. } = edit {
        if let Some(f) = filter {
            return Ok(splice(x, vec![(f.start..f.end, String::new())]));
        }
        let mut range = ref_range(root, x).unwrap_or(*range);
        if root.name == "table" {
            let totals = xml::attr(root.open(x), "totalsRowCount")
                .and_then(|s| s.parse().ok())
                .unwrap_or(0);
            range.end.row = range.end.row.saturating_sub(totals);
            check_range(range)?;
        }
        let snippet = format!("<{p}autoFilter ref=\"{}\"/>", range_text(range));
        return if root.name == "worksheet" {
            insert_worksheet_child_ordered(x, "autoFilter", &snippet)
        } else {
            Ok(insert(x, root, root.body, snippet))
        };
    }
    let f = filter.ok_or_else(|| unsupported("enable AutoFilter first"))?;
    if matches!(edit, FilterEdit::Reapply { .. }) {
        return Ok(x.to_owned());
    }
    let columns = f.children(&ns, "filterColumn");
    let FilterEdit::SetColumn {
        col_offset, rule, ..
    } = edit
    else {
        return Ok(splice(
            x,
            columns.map(|n| (n.start..n.end, String::new())).collect(),
        ));
    };
    if !ref_range(f, x).is_some_and(|r| *col_offset <= r.end.col - r.start.col) {
        return Err(unsupported(format!(
            "filter column {col_offset} outside AutoFilter"
        )));
    }
    let p = prefix(f.open(x));
    let body = rule_xml(p, rule)?;
    let mut pos = f.body;
    for n in columns {
        if xml::attr(n.open(x), "colId").and_then(|s| s.parse().ok()) == Some(*col_offset) {
            if body.is_empty() {
                return Ok(splice(x, vec![(n.start..n.end, body)]));
            }
            // Preserve button flags, extension lists and unknown siblings on the column.
            let old = ns.iter().find(|a| {
                a.depth == n.depth + 1
                    && a.start >= n.body
                    && a.end <= n.close
                    && matches!(
                        a.name.as_str(),
                        "filters"
                            | "customFilters"
                            | "top10"
                            | "dynamicFilter"
                            | "colorFilter"
                            | "iconFilter"
                    )
            });
            return Ok(if let Some(old) = old {
                splice(x, vec![(old.start..old.end, body)])
            } else {
                insert(x, n, n.body, body)
            });
        }
        pos = n.end;
    }
    if body.is_empty() {
        return Ok(x.into());
    }
    Ok(insert(
        x,
        f,
        pos,
        format!("<{p}filterColumn colId=\"{col_offset}\">{body}</{p}filterColumn>"),
    ))
}

struct Table {
    owner: FilterOwner,
    path: String,
    xml: String,
    range: CellRange,
    header: u32,
    totals: u32,
}

// Read through the batch overlay, including edits that have not been saved yet.
struct Target<'a> {
    info: &'a SheetInfo,
    xml: String,
    tables: Vec<Table>,
    linked: Vec<(String, String)>,
    styles: Option<StylesTable>,
    dynamic: std::collections::HashSet<u32>,
}

impl<'a> Target<'a> {
    fn load(w: &WorkingParts, wb: &'a XlsxWorkbook, id: u32) -> Result<Self> {
        let info = sheet(wb, id)?;
        let path = &info.part_path;
        let mut tables = vec![];
        let mut linked = vec![];
        let rp = rels_path_for(path);
        if w.has(&rp) {
            for rel in bitefoundry_opc::parse_relationships(&rp, w.xml(&rp)?.as_bytes())? {
                if rel
                    .target_mode
                    .as_deref()
                    .is_some_and(|s| s.eq_ignore_ascii_case("external"))
                {
                    continue;
                }
                let kind = rel.rel_type.rsplit('/').next().unwrap();
                match kind {
                    "table" if rel_kind(&rel) == Some("table") => {
                        let path = resolve_rel_target(path, &rel.target)?;
                        let xml = w.xml(&path)?;
                        let ns = elements(&xml)?;
                        let range = ref_range(&ns[0], &xml)
                            .ok_or_else(|| unsupported(format!("missing table ref in {path}")))?;
                        let count =
                            |key| xml::attr(ns[0].open(&xml), key).and_then(|s| s.parse().ok());
                        let header = count("headerRowCount").unwrap_or(1);
                        let totals = count("totalsRowCount").unwrap_or(0);
                        tables.push(Table {
                            path,
                            xml,
                            range,
                            header,
                            totals,
                            owner: FilterOwner::Table { rel_id: rel.id },
                        })
                    }
                    "comments" | "threadedComment" | "threadedComments" | "vmlDrawing" => {
                        linked.push((kind.into(), resolve_rel_target(path, &rel.target)?))
                    }
                    _ => {}
                }
            }
        }
        let styles_path = wb.styles_part.as_deref().unwrap_or(reader::STYLES);
        let styles = if w.parts.contains_key(styles_path) {
            Some(crate::styles::parse_styles(
                styles_path,
                &w.xml(styles_path)?,
            )?)
        } else {
            None
        };
        let dynamic = w.dynamic()?;
        Ok(Self {
            info,
            xml: w.xml(path)?,
            tables,
            linked,
            styles,
            dynamic,
        })
    }

    fn parse(&self) -> Result<ParsedSheet> {
        reader::parse_sheet(
            &self.info.part_path,
            &self.xml,
            &self.info.name,
            &self.dynamic,
        )
    }

    /// The worksheet with the AutoFilters of its tables.
    fn view(&self) -> Result<ParsedSheet> {
        let mut d = self.parse()?;
        for t in &self.tables {
            let mut f = FilterReader::default();
            walk(&t.path, &t.xml, |path, n| {
                if let Some(e) = n.tag {
                    f.read(&t.path, path, e)?
                }
                Ok(())
            })?;
            f.finish(&mut d.view, t.owner.clone());
        }
        Ok(d)
    }

    /// The table that `range` lies in, with its range, else the worksheet.
    fn owner(&self, range: CellRange) -> Result<(FilterOwner, CellRange)> {
        match self.tables.iter().find(|t| intersects(range, t.range)) {
            None => Ok((FilterOwner::Worksheet, range)),
            Some(t) if contains(t.range, range.start) && contains(t.range, range.end) => {
                Ok((t.owner.clone(), t.range))
            }
            Some(t) => Err(unsupported(format!(
                "overlaps table {}",
                range_text(t.range)
            ))),
        }
    }

    fn edit_owner(
        &mut self,
        owner: &FilterOwner,
        edit: impl FnOnce(&str) -> Result<String>,
    ) -> Result {
        let part = match owner {
            FilterOwner::Worksheet => &mut self.xml,
            _ => {
                &mut self
                    .tables
                    .iter_mut()
                    .find(|t| t.owner == *owner)
                    .ok_or_else(|| unsupported(format!("missing table {owner:?}")))?
                    .xml
            }
        };
        *part = edit(part)?;
        Ok(())
    }

    /// The AutoFilters of `d`, whose range may or may not include the totals of its table.
    fn filters(&self, d: &ParsedSheet) -> Vec<AutoFilterMeta> {
        let mut filters = d.view.auto_filters.clone();
        // Some producers already omit the totals band from autoFilter@ref.
        for f in &mut filters {
            if let Some(t) = self.tables.iter().find(|t| t.owner == f.owner) {
                let end = t.range.end.row.saturating_sub(t.totals);
                f.totals_row_count = f.range.end.row.saturating_sub(end);
            }
        }
        filters
    }

    fn filtered(
        &self,
        wb: &XlsxWorkbook,
        d: &ParsedSheet,
        stored: Option<&BTreeMap<u32, std::ops::Range<usize>>>,
    ) -> Result<BTreeSet<u32>> {
        let cells = values(
            wb,
            self.styles.as_ref().unwrap_or(&wb.styles),
            &self.info.part_path,
            d,
            None,
            true,
        )?;
        evaluate_filter_hidden_rows(&self.filters(d), &cells, &d.view.hidden_rows, stored)
    }

    fn flush(&self, w: &mut WorkingParts) -> Result {
        for t in &self.tables {
            if w.xml(&t.path)? != t.xml {
                w.put(&t.path, t.xml.as_str());
            }
        }
        if w.xml(&self.info.part_path)? != self.xml {
            w.put(&self.info.part_path, self.xml.as_str());
        }
        Ok(())
    }

    /// [`Self::save`] once every result the filters read is current.
    fn save_current(
        self,
        w: &mut WorkingParts,
        wb: &XlsxWorkbook,
        reasons: &mut HiddenRowReasons,
        opts: EditOptions,
    ) -> Result {
        let id = self.info.sheet_id;
        let keys = self.keys(&self.filters(&self.view()?));
        if keys.is_empty() || wb.info.sheets.iter().all(|s| s.formula_count == 0) {
            return self.save(w, wb, reasons, opts);
        }
        self.flush(w)?;
        let staged = reader::reload_working(wb, w, &w.dirty, w.sst_items_changed)?;
        match refresh_keys(w, &staged, keys, opts)? {
            Some(wb) => Target::load(w, &wb, id)?.save(w, &wb, reasons, opts),
            None => self.save(w, wb, reasons, opts),
        }
    }

    /// The cells that decide which rows `filters` hide.
    fn keys(&self, filters: &[AutoFilterMeta]) -> Vec<(u32, CellRange)> {
        let mut keys = vec![];
        for f in filters {
            let range = CellRange {
                start: CellCoord {
                    row: f.range.start.row.saturating_add(f.header_row_count),
                    ..f.range.start
                },
                end: CellCoord {
                    row: f.range.end.row.saturating_sub(f.totals_row_count),
                    ..f.range.end
                },
            };
            let kept =
                |c: &FilterColumnMeta| matches!(c.rule, FilterColumnRule::Unsupported { .. });
            // Rows a stored rule hides stay as they are when it cannot be evaluated.
            if range.start.row <= range.end.row && !f.columns.iter().any(kept) {
                keys.extend(key_columns(
                    self.info.sheet_id,
                    range,
                    f.columns.iter().map(|c| c.col_offset),
                ));
            }
        }
        keys
    }

    fn save(
        mut self,
        w: &mut WorkingParts,
        wb: &XlsxWorkbook,
        reasons: &mut HiddenRowReasons,
        opts: EditOptions,
    ) -> Result {
        let d = self.view()?;
        let filter = self.filtered(wb, &d, Some(&d.rows))?;
        let mut hidden = filter.clone();
        hidden.extend(&reasons.manual);
        hidden.extend(&reasons.outline);
        let mut changes = vec![];
        if let Some(span) = d.protection_span.filter(|_| opts.force_unprotect) {
            changes.push((span, String::new()))
        }
        let mut missing = BTreeMap::new();
        for &r in d.view.hidden_rows.symmetric_difference(&hidden) {
            if let Some(span) = d.rows.get(&r) {
                let tag = open(&self.xml[span.clone()]);
                changes.push((
                    span.start..span.start + tag.len(),
                    attribute(tag, "hidden", hidden.contains(&r).then_some("1")),
                ))
            } else {
                missing.insert(r, String::new());
            }
        }
        if !changes.is_empty() || !missing.is_empty() {
            self.xml = add_rows(&self.xml, &d.rows, d.sheet_data_span, missing, changes)?;
        }
        self.flush(w)?;
        reasons.filter = filter;
        Ok(())
    }
}

/// The cells of the given columns of `range`.
fn key_columns(
    id: u32,
    range: CellRange,
    offsets: impl Iterator<Item = u32>,
) -> impl Iterator<Item = (u32, CellRange)> {
    offsets.filter_map(move |offset| {
        let col = range.start.col.saturating_add(offset);
        let mut r = range;
        (r.start.col, r.end.col) = (col, col);
        (col <= range.end.col).then_some((id, r))
    })
}

fn open(x: &str) -> &str {
    let mut rd = quick_xml::Reader::from_str(x);
    rd.read_event().expect("parsed XML element");
    &x[..rd.buffer_position() as usize]
}

type Changes = Vec<(std::ops::Range<usize>, String)>;

// Empty payloads here are sparse rows created solely to carry hidden="1".
fn add_rows(
    x: &str,
    rows: &BTreeMap<u32, std::ops::Range<usize>>,
    data: Option<std::ops::Range<usize>>,
    missing: BTreeMap<u32, String>,
    mut changes: Changes,
) -> Result<String> {
    if !missing.is_empty() {
        let span = data.ok_or_else(|| unsupported("missing sheetData"))?;
        let tag = open(&x[span.clone()]);
        let p = prefix(tag);
        let mut body = String::new();
        for (r, cells) in missing {
            let row = if cells.is_empty() {
                format!("<{p}row r=\"{r}\" hidden=\"1\"/>")
            } else {
                format!("<{p}row r=\"{r}\">{cells}</{p}row>")
            };
            if tag.ends_with("/>") {
                body += &row
            } else {
                let pos = rows
                    .range(r..)
                    .next()
                    .map_or_else(|| x[..span.end].rfind("</").unwrap(), |(_, s)| s.start);
                changes.push((pos..pos, row))
            }
        }
        if !body.is_empty() {
            changes.push((span, wrap(tag, &body)))
        }
    }
    Ok(splice(x, changes))
}

pub(crate) fn apply_filter_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &FilterEdit,
    reasons: &mut HiddenRowReasons,
    opts: EditOptions,
) -> Result {
    let (id, owner) = match edit {
        FilterEdit::Toggle {
            sheet_id,
            owner,
            range,
        } => {
            check_range(*range)?;
            (*sheet_id, owner)
        }
        FilterEdit::SetColumn {
            sheet_id, owner, ..
        }
        | FilterEdit::Reapply { sheet_id, owner }
        | FilterEdit::ClearAllColumns { sheet_id, owner } => (*sheet_id, owner),
    };
    let mut t = Target::load(w, wb, id)?;
    let d = t.view()?;
    let p = d.protection;
    if !opts.force_unprotect && p.protected && p.auto_filter {
        return Err(XlsxError::ProtectedSheet {
            sheet: t.info.name.clone(),
            coord: None,
        });
    }
    let selected = match edit {
        FilterEdit::Toggle {
            owner: FilterOwner::Worksheet,
            range,
            ..
        } => t.owner(*range)?.0,
        _ => owner.clone(),
    };
    // Re-evaluating needs every rule, so an unsupported one can only be replaced or cleared.
    let replaced = match edit {
        FilterEdit::SetColumn { col_offset, .. } => Some(Some(*col_offset)),
        FilterEdit::Reapply { .. } => Some(None),
        _ => None,
    };
    if let Some(replaced) = replaced {
        let columns = (d.view.auto_filters.iter())
            .filter(|f| f.owner == selected)
            .flat_map(|f| &f.columns);
        for c in columns.filter(|c| Some(c.col_offset) != replaced) {
            if let FilterColumnRule::Unsupported { kind } = &c.rule {
                return Err(unsupported(format!("clear the {kind} filter first")));
            }
        }
    }
    t.edit_owner(&selected, |x| filter_xml(x, edit))?;
    t.save_current(w, wb, reasons, opts)
}

/// Keeps the reasons true to the rows of `new`, which `e` made of `old`. What hid a row before
/// the batch cannot be found again once cells have changed.
pub(crate) fn carry_reasons(
    w: &WorkingParts,
    old: &XlsxWorkbook,
    new: &XlsxWorkbook,
    e: &XlsxEdit,
    reasons: &mut BTreeMap<u32, HiddenRowReasons>,
) -> Result {
    fn view(wb: &XlsxWorkbook, id: u32) -> Option<&SheetViewMeta> {
        Some(&wb.parsed[&sheet(wb, id).ok()?.part_path].view)
    }
    if let Some((source, copy)) = crate::patch::duplicated(e, new) {
        if let Some(own) = reasons.get(&source).cloned() {
            reasons.insert(copy, own);
        }
    }
    // A raw edit can hide or show rows for any reason.
    reasons.retain(|&id, _| match (view(old, id), view(new, id)) {
        (Some(a), Some(b)) if matches!(e, XlsxEdit::RawSet(_)) => {
            let of = |v: &SheetViewMeta| (v.hidden_rows.clone(), v.row_outline.clone());
            of(a) == of(b) && a.auto_filters == b.auto_filters
        }
        (_, b) => b.is_some(),
    });
    let XlsxEdit::Rows(edit) = e else {
        return Ok(());
    };
    let (AxisEdit::Insert { sheet_id: id, .. }
    | AxisEdit::Delete { sheet_id: id, .. }
    | AxisEdit::Resize { sheet_id: id, .. }
    | AxisEdit::SetHidden { sheet_id: id, .. }
    | AxisEdit::SetOutline { sheet_id: id, .. }
    | AxisEdit::SetCollapsed { sheet_id: id, .. }) = *edit;
    let (Some(r), Some(now)) = (reasons.get_mut(&id), view(new, id)) else {
        return Ok(());
    };
    if let AxisEdit::Insert { at, count, .. } | AxisEdit::Delete { at, count, .. } = *edit {
        let insert = matches!(edit, AxisEdit::Insert { .. });
        for rows in [&mut r.manual, &mut r.filter] {
            let moved = |&n: &u32| Some(crate::coords::bounds(n, n, at, count, insert)?.0);
            *rows = rows.iter().filter_map(moved).collect();
        }
    }
    let hidden = &now.hidden_rows;
    if let AxisEdit::SetHidden { start, end, .. } = *edit {
        (r.manual).extend(hidden.iter().filter(|n| (start..=end).contains(n)));
    }
    r.outline = infer_working(w, new, id)?.outline;
    r.manual.retain(|n| hidden.contains(n));
    r.filter.retain(|n| hidden.contains(n));
    let rest: Vec<u32> = hidden.difference(&r.union()).copied().collect();
    r.manual.extend(rest);
    Ok(())
}

/// Clears the filters inside `r`, which is about to be deleted, to show the rows only they hid.
pub(crate) fn release_filters(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    id: u32,
    r: CellRange,
    reasons: &mut BTreeMap<u32, HiddenRowReasons>,
    opts: EditOptions,
) -> Result {
    let filters = &wb.parsed[&sheet(wb, id)?.part_path].view.auto_filters;
    let inside = |f: &&AutoFilterMeta| {
        !f.columns.is_empty() && contains(r, f.range.start) && contains(r, f.range.end)
    };
    let mut next = None;
    for f in filters.iter().filter(inside) {
        let live = next.as_ref().unwrap_or(wb);
        let clear = FilterEdit::ClearAllColumns {
            sheet_id: id,
            owner: f.owner.clone(),
        };
        let reasons = snapshot(w, live, id, reasons)?;
        apply_filter_edit(w, live, &clear, reasons, opts)?;
        next = Some(reader::reload_working(
            live,
            w,
            &w.dirty,
            w.sst_items_changed,
        )?);
    }
    Ok(())
}

/// Shows the rows that only the filter of `table` hid and that resizing it to `range` took out
/// of its data. `table` is as before the resize, `wb` as after it.
pub(crate) fn show_released(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    table: &TableInfo,
    range: CellRange,
    reasons: &mut HiddenRowReasons,
    opts: EditOptions,
) -> Result {
    let mut t = Target::load(w, wb, table.sheet_id)?;
    let mut d = t.view()?;
    let rows = |r: CellRange| {
        r.start.row.saturating_add(table.header_rows)..=r.end.row.saturating_sub(table.totals_rows)
    };
    let (old, new) = (rows(table.range), rows(range));
    let own = |f: &AutoFilterMeta| matches!(&f.owner, FilterOwner::Table { rel_id } if *rel_id == table.rel_id);
    let (own, others): (Vec<_>, Vec<_>) = t.filters(&d).into_iter().partition(own);
    if own.iter().all(|f| f.columns.is_empty()) {
        return Ok(());
    }
    let left: BTreeSet<u32> = (reasons.filter.iter().copied())
        .filter(|r| old.contains(r) && !new.contains(r))
        .filter(|r| !reasons.manual.contains(r) && !reasons.outline.contains(r))
        .collect();
    if left.is_empty() {
        return Ok(());
    }
    // The other filters decide on these rows and no others, so what they read there has to be
    // current.
    let mut runs: Vec<(u32, u32)> = vec![];
    for &row in &left {
        match runs.last_mut() {
            Some((_, end)) if *end + 1 == row => *end = row,
            _ => runs.push((row, row)),
        }
    }
    let mut keys = vec![];
    for (id, key) in t.keys(&others) {
        for &(first, last) in &runs {
            let mut r = key;
            (r.start.row, r.end.row) = (key.start.row.max(first), key.end.row.min(last));
            if r.start.row <= r.end.row {
                keys.push((id, r));
            }
        }
    }
    let current = refresh_keys(w, wb, keys, opts)?;
    let wb = current.as_ref().unwrap_or(wb);
    if current.is_some() {
        t = Target::load(w, wb, table.sheet_id)?;
        d = t.view()?;
    }
    let styles = t.styles.as_ref().unwrap_or(&wb.styles);
    let cells = values(wb, styles, &t.info.part_path, &d, None, true)?;
    let kept = evaluate_filter_hidden_rows(&others, &cells, &d.view.hidden_rows, None)?;
    let shown: BTreeSet<u32> = left.difference(&kept).copied().collect();
    if shown.is_empty() {
        return Ok(());
    }
    if !opts.force_unprotect && d.protection.protected && d.protection.auto_filter {
        return Err(XlsxError::ProtectedSheet {
            sheet: t.info.name.clone(),
            coord: None,
        });
    }
    let spans = shown.iter().filter_map(|r| d.rows.get(r));
    let changes = spans.map(|span| {
        let tag = open(&t.xml[span.clone()]);
        let end = span.start + tag.len();
        (span.start..end, attribute(tag, "hidden", None))
    });
    t.xml = splice(&t.xml, changes.collect());
    t.flush(w)?;
    reasons.filter.retain(|r| !shown.contains(r));
    Ok(())
}

pub(crate) fn intersects(a: CellRange, b: CellRange) -> bool {
    a.start.col <= b.end.col
        && b.start.col <= a.end.col
        && a.start.row <= b.end.row
        && b.start.row <= a.end.row
}

fn compare(a: &CellValue, b: &CellValue, descending: bool) -> Ordering {
    use CellValue::*;
    let rank = |v: &CellValue| match v {
        Number(_) => 0,
        Text(_) => 1,
        Bool(_) => 2,
        Error(_) => 3,
        Empty => 4,
    };
    let cmp = match (a, b) {
        (Number(a), Number(b)) => a.partial_cmp(b).unwrap_or(Ordering::Equal),
        (Text(a), Text(b)) | (Error(a), Error(b)) => a.cmp(b),
        (Bool(a), Bool(b)) => a.cmp(b),
        (Empty, _) | (_, Empty) => return rank(a).cmp(&rank(b)),
        _ => rank(a).cmp(&rank(b)),
    };
    if descending {
        cmp.reverse()
    } else {
        cmp
    }
}

fn validate_sort(t: &Target, d: &ParsedSheet, r: CellRange, force: bool) -> Result {
    let protected = |coord| XlsxError::ProtectedSheet {
        sheet: t.info.name.clone(),
        coord,
    };
    if d.protection.protected && !force && d.protection.sort {
        return Err(protected(None));
    }
    let mut groups = BTreeMap::new();
    for &m in d.view.merges.iter().filter(|&&m| intersects(r, m)) {
        groups
            .entry((m.start.col, m.end.col))
            .or_insert((m, 0u32))
            .1 += 1;
        if m.start.row != m.end.row || !contains(r, m.start) || !contains(r, m.end) {
            return Err(unsupported(format!(
                "unmerge {} before sorting",
                range_text(m)
            )));
        }
    }
    for (_, (m, n)) in groups {
        if n != r.end.row - r.start.row + 1 {
            return Err(unsupported(format!(
                "unmerge {} before sorting",
                range_text(m)
            )));
        }
    }
    for c in &d.cells {
        if let Some(
            FormulaKind::ArrayCse { ref_range: Some(a) }
            | FormulaKind::DynamicArray {
                ref_range: Some(a), ..
            },
        ) = c.formula_kind
        {
            if intersects(a, r) && (!contains(r, a.start) || !contains(r, a.end)) {
                return Err(XlsxError::ArrayFormulaOverlap {
                    sheet: t.info.name.clone(),
                    coord: c.coord.to_a1(),
                    range: range_text(a),
                });
            }
        }
    }
    Ok(())
}

fn sort_state(x: &str, e: &SortEdit, r: CellRange) -> Result<String> {
    let ns = elements(x)?;
    let root = &ns[0];
    let parent = root
        .children(&ns, "autoFilter")
        .find(|f| ref_range(f, x).is_some_and(|a| contains(a, r.start) && contains(a, r.end)))
        .unwrap_or(root);
    let p = prefix(parent.open(x));
    let mut conditions = String::new();
    for k in &e.keys {
        let mut key = r;
        key.start.col += k.col_offset;
        key.end.col = key.start.col;
        conditions += &format!(
            "<{p}sortCondition ref=\"{}\" descending=\"{}\"/>",
            range_text(key),
            u8::from(k.descending)
        );
    }
    let sibling = root.children(&ns, "sortState").next();
    let existing = parent.children(&ns, "sortState").next();
    let old = existing.or(sibling);
    let mut tag = old.map_or_else(|| format!("<{p}sortState>"), |n| n.open(x).to_owned());
    tag = attribute(&tag, "ref", Some(&range_text(r)));
    tag = attribute(
        &tag,
        "caseSensitive",
        Some(if e.case_sensitive { "1" } else { "0" }),
    );
    if let Some(n) = old {
        let removed = n
            .children(&ns, "sortCondition")
            .map(|c| (c.start - n.body..c.end - n.body, String::new()))
            .collect();
        conditions += &splice(&x[n.body..n.close], removed);
    }
    let s = wrap(&tag, &conditions);
    if parent.name == "worksheet" {
        return insert_worksheet_child_ordered(x, "sortState", &s);
    }
    // Older producers store sortState beside an AutoFilter. Avoid a stale second state.
    let base = if let Some(n) = sibling.filter(|_| parent.name == "autoFilter") {
        splice(x, vec![(n.start..n.end, String::new())])
    } else {
        x.into()
    };
    if let Some(n) = existing {
        return Ok(splice(&base, vec![(n.start..n.end, s)]));
    }
    let pos = if parent.name == "table" {
        parent.body
    } else {
        parent
            .children(&ns, "filterColumn")
            .last()
            .map_or(parent.body, |n| n.end)
    };
    Ok(insert(&base, parent, pos, s))
}

fn moved_cells(x: &str, d: &ParsedSheet, kind: &TransformKind) -> Result<String> {
    let TransformKind::SortRows {
        target_sheet,
        range,
        row_map,
        ..
    } = kind
    else {
        unreachable!()
    };
    // A complete array can move only if all of its rows stay together.
    for c in &d.cells {
        if let Some(
            FormulaKind::ArrayCse { ref_range: Some(a) }
            | FormulaKind::DynamicArray {
                ref_range: Some(a), ..
            },
        ) = c.formula_kind
        {
            let dest = |row| row_map.get(&row).copied().unwrap_or(row);
            if contains(*range, a.start)
                && (a.start.row..=a.end.row)
                    .any(|row| dest(row) != dest(a.start.row) + (row - a.start.row))
            {
                return Err(XlsxError::ArrayFormulaOverlap {
                    sheet: target_sheet.clone(),
                    coord: c.coord.to_a1(),
                    range: range_text(a),
                });
            }
        }
    }
    let mut changes = vec![];
    let mut incoming: BTreeMap<u32, String> = BTreeMap::new();
    let mut positions = BTreeMap::new();
    let mut cells: Vec<_> = d.cells.iter().collect();
    cells.sort_unstable_by_key(|c| c.coord);
    let shared = |c: &RawCell| match c.formula_kind {
        Some(FormulaKind::SharedMaster { si, .. } | FormulaKind::SharedFollower { si }) => Some(si),
        _ => None,
    };
    let groups: BTreeSet<_> = cells
        .iter()
        .filter(|c| contains(*range, c.coord))
        .filter_map(|c| shared(c))
        .collect();
    for c in cells {
        let at = c.coord;
        let inside = contains(*range, at);
        let expand = shared(c).is_some_and(|id| groups.contains(&id));
        let tag = &x[c.span.start..c.tag_end];
        if row_map.contains_key(&at.row) && at.col < range.start.col {
            positions.insert(at.row, c.span.end);
        }
        let row = if inside {
            row_map.get(&at.row).copied().unwrap_or(at.row)
        } else {
            at.row
        };
        if row == at.row && !expand {
            if row_map.contains_key(&at.row) && xml::attr(tag, "r").is_none() {
                changes.push((
                    c.span.start..c.tag_end,
                    attribute(tag, "r", Some(&at.to_a1())),
                ))
            }
            continue;
        }
        let mut cell = x[c.span.clone()].to_string();
        if let (Some(f), Some(span)) = (&c.formula, &c.f_span) {
            let shifted = transform_formula_at(f, target_sheet, at, &[], kind);
            let text = xml_escape_text(&shifted);
            let mut tag = open(&x[span.clone()]).to_string();
            if expand {
                for key in ["t", "si", "ref"] {
                    tag = attribute(&tag, key, None)
                }
            } else if let Some(mut a) = xml::attr(&tag, "ref").and_then(CellRange::parse) {
                a.end.row = row + (a.end.row - a.start.row);
                a.start.row = row;
                tag = attribute(&tag, "ref", Some(&range_text(a)));
            }
            cell.replace_range(
                span.start - c.span.start..span.end - c.span.start,
                &wrap(&tag, &text),
            );
        }
        if row == at.row {
            changes.push((c.span.clone(), cell));
            continue;
        }
        let dest = CellCoord { row, ..at };
        cell.replace_range(..tag.len(), &attribute(tag, "r", Some(&dest.to_a1())));
        incoming.entry(row).or_default().push_str(&cell);
        changes.push((c.span.clone(), String::new()));
    }
    let mut missing = BTreeMap::new();
    for (row, cells) in incoming {
        if let Some(span) = d.rows.get(&row) {
            let tag = open(&x[span.clone()]);
            if tag.ends_with("/>") {
                changes.push((span.clone(), wrap(tag, &cells)))
            } else {
                let pos = positions
                    .get(&row)
                    .copied()
                    .unwrap_or(span.start + tag.len());
                changes.push((pos..pos, cells))
            }
        } else {
            missing.insert(row, cells);
        }
    }
    add_rows(x, &d.rows, d.sheet_data_span.clone(), missing, changes)
}

fn local<'a>(n: &Element, x: &'a str) -> &'a str {
    let tag = n.open(x);
    tag[1 + prefix(tag).len()..]
        .split([' ', '\n', '\t', '\r', '/', '>'])
        .next()
        .unwrap()
}

pub(crate) fn clear_notes(x: &str, kind: &str, r: CellRange) -> Result<String> {
    edit_refs(x, kind, r, None)
}

fn moved_refs(x: &str, kind: &str, r: CellRange, map: &BTreeMap<u32, u32>) -> Result<String> {
    edit_refs(x, kind, r, Some(map))
}
fn edit_refs(
    x: &str,
    kind: &str,
    r: CellRange,
    map: Option<&BTreeMap<u32, u32>>,
) -> Result<String> {
    // Only the worksheet is large; skip its scan when nothing in it can move.
    let moves = ["hyperlink", "mergeCell", "dataValidation"];
    if kind == "worksheet" && !moves.iter().any(|s| x.contains(s)) {
        return Ok(x.to_owned());
    }
    let ns = xml::namespaced_elements(x)?;
    let mut changes = vec![];
    for (i, n) in ns.iter().enumerate() {
        let name = local(n, x);
        if kind == "vmlDrawing" {
            if (name != "ClientData" && n.depth != 0 && name != "shape")
                || (name == "shape"
                    && (n.uri != xml::VML || n.children(&ns, "ClientData").next().is_some()))
                || (name == "ClientData"
                    && (n.uri != xml::EXCEL || xml::attr(n.open(x), "ObjectType") != Some("Note")))
            {
                continue;
            }
            let child = |key: &str| {
                ns[i + 1..]
                    .iter()
                    .take_while(|a| a.start < n.close)
                    .find(|a| a.depth == n.depth + 1 && a.uri == xml::EXCEL && local(a, x) == key)
            };
            let index = |a: &Element| {
                x[a.body..a.close]
                    .trim()
                    .parse::<u32>()
                    .ok()?
                    .checked_add(1)
            };
            let (Some(row_tag), Some(col)) = (child("Row"), child("Column").and_then(index)) else {
                continue;
            };
            let Some(row) = index(row_tag) else { continue };
            let Some(map) = map else {
                if contains(r, CellCoord { row, col }) {
                    let shape = ns[..i]
                        .iter()
                        .rev()
                        .find(|p| p.end >= n.end && local(p, x) == "shape")
                        .unwrap_or(n);
                    changes.push((shape.start..shape.end, String::new()));
                }
                continue;
            };
            let Some(&new) = map
                .get(&row)
                .filter(|_| contains(r, CellCoord { row, col }))
            else {
                continue;
            };
            changes.push((row_tag.body..row_tag.close, (new - 1).to_string()));
            if let Some(a) = child("Anchor") {
                let mut fields: Vec<_> = x[a.body..a.close]
                    .split(',')
                    .map(|s| s.trim().to_string())
                    .collect();
                for j in [2, 6] {
                    if let Some(v) = fields.get_mut(j) {
                        if let Ok(old) = v.parse::<i64>() {
                            *v = (old + i64::from(new) - i64::from(row)).max(0).to_string()
                        }
                    }
                }
                changes.push((a.body..a.close, fields.join(", ")));
            }
            continue;
        }
        // Extensions can hold elements of any other vocabulary under the same names.
        let own = n.depth == 2
            && matches!(n.uri.as_ref(), reader::MAIN | reader::STRICT)
            && (ns[..i].iter().rfind(|p| p.depth == 1))
                .is_some_and(|p| p.name == "dataValidations" && p.uri == n.uri);
        let rule = n.name == "dataValidation" && (own || n.uri == xml::X14);
        if let Some(map) = map.filter(|_| kind == "worksheet" && rule) {
            let inner = || ns[i + 1..].iter().take_while(|a| a.start < n.close);
            // The `x14` form holds its range in a child.
            let child = inner().find(|a| !own && a.uri == xml::XM && a.name == "sqref");
            let raw = child.map_or(xml::attr(n.open(x), "sqref"), |a| Some(&x[a.body..a.close]));
            let cells: Option<Vec<_>> = raw
                .map(str::split_whitespace)
                .and_then(|s| s.map(CellRange::parse).collect());
            let Some(old) = cells.filter(|c| !c.is_empty()) else {
                continue;
            };
            // A range covers its rows whatever they hold; a single cell goes with its row.
            let mut new = old.clone();
            for a in new
                .iter_mut()
                .filter(|a| a.is_single() && contains(r, a.start))
            {
                let row = map.get(&a.start.row).copied().unwrap_or(a.start.row);
                *a = CellRange::single(CellCoord { row, ..a.start });
            }
            if new == old {
                continue;
            }
            let text = new
                .iter()
                .copied()
                .map(range_text)
                .collect::<Vec<_>>()
                .join(" ");
            changes.push(match child {
                Some(a) => (a.body..a.close, text),
                None => (n.start..n.body, attribute(n.open(x), "sqref", Some(&text))),
            });
            let (from, to) = (crate::rules::origin(&old), crate::rules::origin(&new));
            let formula = |a: &&Element| match own {
                true => a.uri == n.uri && matches!(a.name.as_str(), "formula1" | "formula2"),
                false => a.uri == xml::XM && a.name == "f",
            };
            for a in inner().filter(formula) {
                let body = &x[a.body..a.close];
                if !body.contains('<') {
                    let f = quick_xml::escape::unescape(body)
                        .map_err(|e| unsupported(e.to_string()))?;
                    let f = crate::coords::shift_formula(&f, from, to);
                    changes.push((a.body..a.close, xml::xml_escape_text(&f).into_owned()));
                }
            }
            continue;
        }
        if !matches!(
            n.uri.as_ref(),
            reader::MAIN | reader::STRICT | xml::THREADED
        ) {
            continue;
        }
        if kind == "worksheet"
            && (!matches!(n.name.as_str(), "hyperlink" | "mergeCell") || n.depth != 2)
        {
            continue;
        }
        if !matches!(
            (kind, name),
            ("worksheet", "hyperlink" | "mergeCell")
                | ("comments", "comment")
                | (
                    "threadedComment" | "threadedComments",
                    "ThreadedComment" | "threadedComment"
                )
        ) {
            continue;
        }
        let Some(map) = map else {
            if ref_range(n, x).is_some_and(|a| intersects(a, r)) {
                changes.push((n.start..n.end, String::new()))
            }
            continue;
        };
        let Some(a) = ref_range(n, x)
            .filter(|a| intersects(*a, r) && map.range(a.start.row..=a.end.row).next().is_some())
        else {
            continue;
        };
        // A multi-cell link can split into disjoint rectangles after sorting.
        let mut body = String::new();
        let mut emit = |l, u, b, e| {
            if l <= u {
                let range = CellRange {
                    start: CellCoord { col: l, row: b },
                    end: CellCoord { col: u, row: e },
                };
                body += &attribute(n.open(x), "ref", Some(&range_text(range)));
                body += &x[n.body..n.end];
            }
        };
        let (l, u) = (a.start.col.max(r.start.col), a.end.col.min(r.end.col));
        let (b, e) = (a.start.row, a.end.row);
        emit(a.start.col, l - 1, b, e);
        emit(u + 1, a.end.col, b, e);
        let mut rows: Vec<_> = (b..=e).map(|i| map.get(&i).copied().unwrap_or(i)).collect();
        rows.sort_unstable();
        for run in rows.chunk_by(|a, b| *a + 1 == *b) {
            emit(l, u, run[0], *run.last().unwrap())
        }
        changes.push((n.start..n.end, body))
    }
    Ok(splice(x, changes))
}

/// Returns the range sorted, without header and totals rows, and the new row of each old row
/// that moved.
pub(crate) fn apply_sort_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    e: &SortEdit,
    reasons: &mut HiddenRowReasons,
    opts: EditOptions,
) -> Result<(CellRange, BTreeMap<u32, u32>)> {
    let mut r = e.range;
    check_range(r)?;
    if e.keys.is_empty()
        || e.keys
            .iter()
            .any(|k| k.col_offset > r.end.col - r.start.col)
    {
        return Err(unsupported(format!(
            "select sort keys within {}",
            range_text(r)
        )));
    }
    let mut t = Target::load(w, wb, e.sheet_id)?;
    let owner = t.owner(r)?.0;
    if e.owner != FilterOwner::Worksheet && e.owner != owner {
        return Err(unsupported("sort outside table"));
    }
    let mut header = u32::from(e.has_header);
    if let Some(table) = t.tables.iter().find(|a| a.owner == owner) {
        r.end.row = r
            .end
            .row
            .min(table.range.end.row.saturating_sub(table.totals));
        let first = table.range.start.row.saturating_add(table.header);
        if r.start.row < first {
            (r.start.row, header) = (first, 0);
        }
    }
    r.start.row += header;
    check_range(r)?;
    let mut d = t.parse()?;
    validate_sort(&t, &d, r, opts.force_unprotect)?;
    let styles = t.styles.as_ref().unwrap_or(&wb.styles);
    if !opts.force_unprotect && d.protection.protected {
        let locked = |c: CellCoord| XlsxError::ProtectedSheet {
            sheet: t.info.name.clone(),
            coord: Some(c.to_a1()),
        };
        for c in d.cells_in(r) {
            if styles.locked(d.effective_style(c.coord, c.s)) {
                return Err(locked(c.coord));
            }
        }
        // Stored cells passed above, so a match here is a locked blank.
        if d.any_style_in_range(r, |s| styles.locked(s)) {
            return Err(locked(r.start));
        }
    }
    let keys = key_columns(e.sheet_id, r, e.keys.iter().map(|k| k.col_offset));
    let current = refresh_keys(w, wb, keys.collect(), opts)?;
    let wb = current.as_ref().unwrap_or(wb);
    if current.is_some() {
        t = Target::load(w, wb, e.sheet_id)?;
        d = t.parse()?;
    }
    let styles = t.styles.as_ref().unwrap_or(&wb.styles);
    let mut cells = values(wb, styles, &t.info.part_path, &d, Some(e), false)?;
    if !e.case_sensitive {
        for (v, _) in cells.values_mut() {
            if let CellValue::Text(s) = v {
                *s = s.to_lowercase()
            }
        }
    }
    let mut rows: Vec<_> = (r.start.row..=r.end.row).collect();
    rows.sort_by(|&a, &b| {
        for key in &e.keys {
            let col = r.start.col + key.col_offset;
            let get = |row| {
                cells
                    .get(&CellCoord { row, col })
                    .map_or(&CellValue::Empty, |v| &v.0)
            };
            let order = compare(get(a), get(b), key.descending);
            if !order.is_eq() {
                return order;
            }
        }
        Ordering::Equal
    });
    let row_map = rows
        .into_iter()
        .zip(r.start.row..)
        .filter(|(a, b)| a != b)
        .collect();
    let kind = TransformKind::SortRows {
        target_sheet: t.info.name.clone(),
        range: r,
        row_map,
        is_inside_sort_range: true,
    };
    let TransformKind::SortRows { row_map, .. } = &kind else {
        unreachable!()
    };
    if !row_map.is_empty() {
        if current.is_some() {
            // An array can have grown into the range when its result was computed.
            validate_sort(&t, &d, r, opts.force_unprotect)?;
        }
        t.xml = moved_cells(&t.xml, &d, &kind)?;
        t.xml = moved_refs(&t.xml, "worksheet", r, row_map)?;
        for (kind, path) in &t.linked {
            let x = w.xml(path)?;
            let updated = moved_refs(&x, kind, r, row_map)?;
            if updated != x {
                w.put(path, updated)
            }
        }
        w.keys.written = (std::mem::take(&mut w.keys.written).into_iter())
            .map(|(id, mut c)| {
                if id == e.sheet_id && contains(r, c) {
                    c.row = row_map.get(&c.row).copied().unwrap_or(c.row);
                }
                (id, c)
            })
            .collect();
    }
    t.edit_owner(&owner, |x| sort_state(x, e, r))?;
    t.save_current(w, wb, reasons, opts)?;
    let TransformKind::SortRows { row_map, .. } = kind else {
        unreachable!()
    };
    Ok((r, row_map))
}

#[cfg(test)]
mod tests {
    use super::*;
    use reader::MAIN;
    use FilterOp::*;
    use FilterOwner::Worksheet;

    const S: &str = "xl/worksheets/sheet1.xml";
    const T1: &str = "xl/tables/one.xml";
    const T2: &str = "xl/tables/two.xml";
    fn range(s: &str) -> CellRange {
        CellRange::parse(s).unwrap()
    }
    fn coord(s: &str) -> CellCoord {
        CellCoord::from_a1(s).unwrap()
    }
    fn reopen(w: &WorkingParts) -> XlsxWorkbook {
        let mut patch = bitefoundry_opc::PackagePatch::default();
        for (path, bytes) in &w.parts {
            let bytes = bytes.as_ref().unwrap().clone();
            if w.package.has_part(path) {
                patch.replace(path, bytes);
            } else {
                patch.add(path, bytes);
            }
        }
        XlsxWorkbook::from_bytes(
            w.package.save_patched_to_bytes(&patch).unwrap(),
            Default::default(),
        )
        .unwrap()
    }
    fn workbook(body: &str, extra: impl FnOnce(&mut WorkingParts)) -> XlsxWorkbook {
        let base = XlsxWorkbook::create_blank().unwrap();
        let mut w = WorkingParts::new(&base.package);
        w.put(S,format!(r#"<worksheet xmlns="{MAIN}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{body}</worksheet>"#));
        extra(&mut w);
        reopen(&w)
    }
    fn rels(w: &mut WorkingParts, items: &[(&str, &str)]) {
        let mut s = String::from(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        );
        for (i, (kind, path)) in items.iter().enumerate() {
            s += &format!(
                r#"<Relationship Id="r{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="../{path}"/>"#
            )
        }
        w.put(&rels_path_for(S), s + "</Relationships>");
    }
    fn sort(s: &str) -> SortEdit {
        SortEdit {
            sheet_id: 1,
            owner: Worksheet,
            range: range(s),
            has_header: true,
            case_sensitive: false,
            keys: vec![SortKey {
                col_offset: 0,
                descending: false,
            }],
        }
    }
    fn set(owner: FilterOwner, col_offset: u32, rule: FilterColumnRule) -> FilterEdit {
        FilterEdit::SetColumn {
            sheet_id: 1,
            owner,
            col_offset,
            rule,
        }
    }
    fn custom(op: FilterOp, s: &str) -> FilterColumnRule {
        FilterColumnRule::Custom {
            and: false,
            predicates: vec![(op, s.into())],
        }
    }
    fn hidden(w: &WorkingParts) -> BTreeSet<u32> {
        reopen(w).view_meta().sheets.remove(0).hidden_rows
    }
    fn query(mode: FindMode, text: &str) -> FindQuery {
        FindQuery {
            scope: FindScope::Workbook,
            mode,
            text: text.into(),
            case_sensitive: false,
            whole_cell: false,
        }
    }

    #[test]
    fn hidden_reasons_survive_overlap_clear_and_toggle() {
        let wb = workbook(
            r#"<sheetData>
        <row r="1"><c r="A1" t="str"><v>Header</v></c></row>
        <row r="2" hidden="1"><c r="A2"><v>1</v></c></row>
        <row r="3" hidden="1" ht="21"><c r="A3"><v>10</v></c></row>
        <row r="4" hidden="1" outlineLevel="1"><c r="A4"><v>7</v></c></row>
        <row r="5" collapsed="1"><c r="A5"><v>9</v></c></row>
        </sheetData><autoFilter ref="A1:B6"><filterColumn colId="0"><customFilters><customFilter operator="greaterThan" val="5"/></customFilters></filterColumn><sortState ref="A2:B6"/><extLst/></autoFilter><mergeCells/>"#,
            |_| {},
        );
        let mut h = infer_hidden_reasons(&wb, 1).unwrap();
        assert_eq!(h.manual, BTreeSet::from([3]));
        assert_eq!(h.outline, BTreeSet::from([4]));
        assert_eq!(h.filter, BTreeSet::from([2]));
        let mut w = WorkingParts::new(&wb.package);
        let apply = |w: &mut WorkingParts, h: &mut HiddenRowReasons, e| {
            apply_filter_edit(w, &wb, &e, h, EditOptions::default()).unwrap()
        };
        apply(
            &mut w,
            &mut h,
            set(
                Worksheet,
                0,
                FilterColumnRule::Custom {
                    and: true,
                    predicates: vec![(GreaterThanOrEqual, "7".into()), (LessThan, "10".into())],
                },
            ),
        );
        assert_eq!(h.filter, BTreeSet::from([2, 3, 6]));
        assert_eq!(hidden(&w), BTreeSet::from([2, 3, 4, 6]));
        apply(
            &mut w,
            &mut h,
            set(
                Worksheet,
                1,
                FilterColumnRule::Values {
                    values: vec!["x<&".into()],
                    include_blank: false,
                },
            ),
        );
        assert_eq!(h.filter, BTreeSet::from([2, 3, 4, 5, 6]));
        let x = w.xml(S).unwrap();
        assert!(x.contains("x&lt;&amp;"));
        assert!(x.contains("</filterColumn><sortState"));
        apply(&mut w, &mut h, set(Worksheet, 1, FilterColumnRule::Clear));
        assert_eq!(h.filter, BTreeSet::from([2, 3, 6]));
        apply(
            &mut w,
            &mut h,
            FilterEdit::ClearAllColumns {
                sheet_id: 1,
                owner: Worksheet,
            },
        );
        assert_eq!(hidden(&w), BTreeSet::from([3, 4]));
        assert!(w
            .xml(S)
            .unwrap()
            .contains(r#"<sortState ref="A2:B6"/><extLst/>"#));
        let toggle = FilterEdit::Toggle {
            sheet_id: 1,
            owner: Worksheet,
            range: range("A1:B6"),
        };
        apply(&mut w, &mut h, toggle.clone());
        assert!(!w.xml(S).unwrap().contains("autoFilter"));
        apply(&mut w, &mut h, toggle.clone());
        assert!(w
            .xml(S)
            .unwrap()
            .contains(r#"<autoFilter ref="A1:B6"/><mergeCells"#));
        apply(
            &mut w,
            &mut h,
            set(Worksheet, 0, custom(LessThanOrEqual, "1")),
        );
        apply(&mut w, &mut h, toggle);
        assert_eq!(hidden(&w), BTreeSet::from([3, 4]));
        assert!(w.xml(S).unwrap().contains("ht=\"21\""));
    }

    #[test]
    fn tables_have_independent_offsets_and_totals() {
        let wb = workbook(
            r#"<sheetData>
        <row r="2"><c r="B2"><v>3</v></c><c r="F2" t="str"><v>A</v></c></row>
        <row r="3"><c r="B3"><v>1</v></c><c r="F3" t="str"><v>B</v></c></row>
        <row r="4"><c r="B4"><v>2</v></c><c r="F4" t="str"><v>C</v></c></row>
        <row r="5"><c r="B5"><v>0</v></c></row>
        </sheetData><tableParts count="2"><tablePart r:id="r0"/><tablePart r:id="r1"/></tableParts>"#,
            |w| {
                rels(
                    w,
                    &[("table", "tables/one.xml"), ("table", "tables/two.xml")],
                );
                w.put(T1,format!(r#"<table xmlns="{MAIN}" ref="B1:C5" totalsRowCount="1"><autoFilter ref="B1:C5"/><tableColumns/></table>"#));
                w.put(T2,format!(r#"<table xmlns="{MAIN}" ref="F1:G5" totalsRowCount="1"><autoFilter ref="F1:G4"><extLst/></autoFilter></table>"#));
            },
        );
        let a = FilterOwner::Table {
            rel_id: "r0".into(),
        };
        let b = FilterOwner::Table {
            rel_id: "r1".into(),
        };
        let mut h = HiddenRowReasons::default();
        let mut w = WorkingParts::new(&wb.package);
        let apply = |w: &mut WorkingParts, h: &mut HiddenRowReasons, e| {
            apply_filter_edit(w, &wb, &e, h, EditOptions::default()).unwrap()
        };
        apply(&mut w, &mut h, set(a.clone(), 0, custom(GreaterThan, "1")));
        assert!(!w.parts.contains_key(T2));
        assert_eq!(hidden(&w), BTreeSet::from([3]));
        let first = w.xml(T1).unwrap();
        apply(
            &mut w,
            &mut h,
            set(
                b.clone(),
                0,
                FilterColumnRule::Values {
                    values: vec!["a".into(), "B".into()],
                    include_blank: true,
                },
            ),
        );
        assert_eq!(first, w.xml(T1).unwrap());
        assert_eq!(hidden(&w), BTreeSet::from([3, 4]));
        assert_eq!(
            infer_hidden_reasons(&reopen(&w), 1).unwrap().filter,
            h.filter
        );
        assert!(w.xml(T2).unwrap().contains("</filterColumn><extLst/>"));
        apply(
            &mut w,
            &mut h,
            FilterEdit::ClearAllColumns {
                sheet_id: 1,
                owner: b,
            },
        );
        let mut e = sort("B1:C5");
        e.owner = a;
        apply_sort_edit(&mut w, &wb, &e, &mut h, EditOptions::default()).unwrap();
        assert_eq!(hidden(&w), BTreeSet::from([2]));
        assert!(w.xml(T1).unwrap().contains(r#"<sortState ref="B2:C4""#));
        assert!(w.xml(S).unwrap().contains(r#"<c r="B5"><v>0</v>"#));
        let toggle = FilterEdit::Toggle {
            sheet_id: 1,
            owner: Worksheet,
            range: e.range,
        };
        apply(&mut w, &mut h, toggle.clone());
        assert!(hidden(&w).is_empty());
        assert!(!w.xml(T1).unwrap().contains("autoFilter"));
        apply(&mut w, &mut h, toggle);
        assert!(w
            .xml(T1)
            .unwrap()
            .contains(r#"<autoFilter ref="B1:C4"/><tableColumns"#));
        assert!(!w.xml(S).unwrap().contains("autoFilter"));
    }

    #[test]
    fn wildcard_and_blank_predicates() {
        let v = (CellValue::Text("a*bCd".into()), "a*bCd".to_string());
        for s in ["*bC*", "a~**", "*b?d", "a?bcd"] {
            assert!(accepts(&custom(Equal, s), Some(&v)))
        }
        assert!(accepts(&custom(NotEqual, "*z*"), Some(&v)));
        assert!(accepts(&custom(Equal, ""), None));
        assert!(!accepts(&custom(NotEqual, ""), None));
        let date = (CellValue::Number(45000.), "2023-03-15".to_string());
        assert!(accepts(
            &FilterColumnRule::Custom {
                and: false,
                predicates: vec![(LessThan, "1".into()), (GreaterThan, "44999".into())]
            },
            Some(&date)
        ));
        assert!(accepts(
            &FilterColumnRule::Values {
                values: vec![date.1.clone()],
                include_blank: false
            },
            Some(&date)
        ));
        assert!(accepts(
            &FilterColumnRule::Values {
                values: vec![],
                include_blank: true
            },
            None
        ));
    }

    #[test]
    fn stable_sort_moves_complete_records_and_refilters() {
        let wb = workbook(
            r#"<sheetData>
        <row r="1"><c r="A1" t="str"><v>header</v></c><c r="D1"><f>A2</f><v>1</v></c></row>
        <row r="2" hidden="1"><c r="A2"><v>1</v></c><c r="B2" t="str"><v>Z</v></c><c r="C2" s="0"><f>A2+$A$2+D2</f><v>5</v><extLst/></c><c r="D2"><v>42</v></c></row>
        <row r="3"><c r="A3"><v>3</v></c><c r="B3" t="str"><v>b</v></c><c r="C3"><v>33</v></c></row>
        <row r="4"><c r="A4"><v>3</v></c><c r="B4" t="str"><v>B</v></c><c r="C4"><v>44</v></c></row>
        <row r="5" hidden="1"><c r="C5"><v>55</v></c></row>
        <row r="6"><c r="A6"><v>3</v></c><c r="B6" t="str"><v>a</v></c><c r="C6"><v>66</v></c></row>
        </sheetData><autoFilter ref="A1:C6"><filterColumn colId="0"><filters><filter val="3"/></filters></filterColumn><extLst/></autoFilter>
        <hyperlinks><hyperlink ref="A2" r:id="foo"/><hyperlink ref="D2" location="A2"/></hyperlinks>"#,
            |w| {
                rels(
                    w,
                    &[
                        ("comments", "comments.xml"),
                        ("vmlDrawing", "note.vml"),
                        ("threadedComment", "threads.xml"),
                    ],
                );
                w.put("xl/comments.xml",format!(r#"<comments xmlns="{MAIN}"><commentList><comment ref="B2" authorId="0"/></commentList></comments>"#));
                w.put("xl/note.vml",r#"<xml xmlns:x="urn:schemas-microsoft-com:office:excel"><x:ClientData ObjectType="Note"><x:Anchor>1,0,0,0,5,0,4,0</x:Anchor><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData><x:ClientData><x:Row>1</x:Row><x:Column>3</x:Column></x:ClientData></xml>"#);
                w.put("xl/threads.xml",r#"<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><ThreadedComment ref="C6" parentId="p"/></ThreadedComments>"#);
            },
        );
        let mut e = sort("A1:C6");
        e.keys[0].descending = true;
        e.keys.push(SortKey {
            col_offset: 1,
            descending: false,
        });
        for (case, order) in [(false, [66, 33, 44, 5, 55]), (true, [44, 66, 33, 5, 55])] {
            e.case_sensitive = case;
            let mut w = WorkingParts::new(&wb.package);
            let mut h = infer_hidden_reasons(&wb, 1).unwrap();
            apply_sort_edit(&mut w, &wb, &e, &mut h, EditOptions::default()).unwrap();
            let out = reopen(&w);
            for (row, v) in (2..).zip(order) {
                assert_eq!(
                    out.get_cell("Sheet1", CellCoord { row, col: 3 })
                        .unwrap()
                        .value,
                    CellValue::Number(v as f64)
                );
            }
            let x = w.xml(S).unwrap();
            assert!(x.contains(r#"<c r="C5" s="0"><f>A5+$A$2+D5</f><v>5</v><extLst/>"#));
            assert!(x.contains(r#"<c r="D1"><f>A2</f>"#));
            assert!(x.contains(r#"<c r="D2"><v>42</v>"#));
            assert!(x.contains(
                r#"<hyperlink ref="A5" r:id="foo"/><hyperlink ref="D2" location="A2"/>"#
            ));
            assert!(w.xml("xl/comments.xml").unwrap().contains(r#"ref="B5""#));
            let v = w.xml("xl/note.vml").unwrap();
            assert!(v.contains("<x:Anchor>1, 0, 3, 0, 5, 0, 7, 0</x:Anchor><x:Row>4</x:Row>"));
            assert!(v.contains("<x:Row>1</x:Row><x:Column>3"));
            assert!(w.xml("xl/threads.xml").unwrap().contains(if case {
                "ref=\"C3\""
            } else {
                "ref=\"C2\""
            }));
            assert_eq!(h.filter, BTreeSet::from([5, 6]));
            assert_eq!(hidden(&w), h.filter);
            let state = out.view_meta().sheets[0].auto_filters[0]
                .sort_state
                .clone()
                .unwrap();
            assert_eq!(state.keys, e.keys);
            assert_eq!(state.case_sensitive, case);
            assert!(x.contains("</sortState><extLst/>"));
        }
    }

    #[test]
    fn sort_validates_merge_shape_arrays_keys_and_locks_before_writing() {
        let e = sort("A1:C3");
        for (tail, err) in [
            (
                r#"<mergeCells><mergeCell ref="B2:C2"/></mergeCells>"#,
                "B2:C2",
            ),
            (r#"<sheetProtection sheet="1" sort="0"/>"#, "A2"),
            (r#"<sheetProtection sheet="1"/>"#, "Sheet1"),
        ] {
            let wb = workbook(
                &format!(r#"<sheetData><row r="2"><c r="A2"><v>1</v></c></row></sheetData>{tail}"#),
                |_| {},
            );
            let mut w = WorkingParts::new(&wb.package);
            let mut h = HiddenRowReasons::default();
            let ex = apply_sort_edit(&mut w, &wb, &e, &mut h, EditOptions::default()).unwrap_err();
            assert!(ex.to_string().contains(err), "{ex}");
            assert!(w.parts.is_empty());
            if tail.contains("Protection") {
                let toggle = FilterEdit::Toggle {
                    sheet_id: 1,
                    owner: Worksheet,
                    range: e.range,
                };
                assert!(matches!(
                    apply_filter_edit(&mut w, &wb, &toggle, &mut h, EditOptions::default()),
                    Err(XlsxError::ProtectedSheet { .. })
                ));
                apply_filter_edit(
                    &mut w,
                    &wb,
                    &toggle,
                    &mut h,
                    EditOptions {
                        force_unprotect: true,
                        ..Default::default()
                    },
                )
                .unwrap();
                assert!(!w.xml(S).unwrap().contains("sheetProtection"));
            }
        }
        let wb = workbook(
            r#"<sheetData><row r="2"><c r="B2"><f t="array" ref="B2:D2">A2</f></c></row></sheetData>"#,
            |_| {},
        );
        let mut w = WorkingParts::new(&wb.package);
        let mut h = HiddenRowReasons::default();
        assert!(
            matches!(apply_sort_edit(&mut w,&wb,&e,&mut h,Default::default()),Err(XlsxError::ArrayFormulaOverlap{range,..}) if range=="B2:D2")
        );
        let mut invalid = e.clone();
        invalid.keys[0].col_offset = 3;
        assert!(apply_sort_edit(&mut w, &wb, &invalid, &mut h, Default::default()).is_err());
        assert!(w.parts.is_empty());
    }

    #[test]
    fn implicit_cells_shared_formulas_and_equal_merges() {
        let wb = workbook(
            r#"<sheetData><row/><row><c><v>3</v></c><c><f t="shared" ref="B2:B3" si="1">A2</f></c></row><row><c><v>1</v></c><c><f t="shared" si="1"/></c></row></sheetData><mergeCells><mergeCell ref="B2:C2"/><mergeCell ref="B3:C3"/></mergeCells>"#,
            |_| {},
        );
        let mut w = WorkingParts::new(&wb.package);
        apply_sort_edit(
            &mut w,
            &wb,
            &sort("A1:C3"),
            &mut HiddenRowReasons::default(),
            Default::default(),
        )
        .unwrap();
        let x = w.xml(S).unwrap();
        assert!(
            x.contains(r#"<c r="A2"><v>1</v></c><c r="B2"><f>A2</f>"#),
            "{x}"
        );
        assert!(x.contains("</sheetData><sortState"));
        assert_eq!(reopen(&w).view_meta().sheets[0].merges.len(), 2);
    }

    #[test]
    fn values_find_hidden_formulas_but_replace_only_unlocked_constants() {
        let wb = workbook(
            r#"<sheetData>
        <row r="1"><c r="B1" s="1"><f>SECRET(1)</f><v>10</v></c><c r="A1" s="1"><v>10</v></c><c r="C1"><f>5+5</f><v>10</v></c></row>
        <row r="2"><c r="C2"><v>100</v></c><c r="D2" s="2"><v>0.25</v></c></row>
        </sheetData><sheetProtection sheet="1"/>"#,
            |w| {
                let styles=crate::styles::blank_styles().replace(r#"cellXfs count="1""#,r#"cellXfs count="3""#)
                .replace("</cellXfs>",r#"<xf xfId="0" applyProtection="1"><protection locked="0" hidden="1"/></xf><xf xfId="0" numFmtId="9" applyNumberFormat="1"/></cellXfs>"#);
                w.put(reader::STYLES, styles);
            },
        );
        assert!(!wb.is_cell_locked("Sheet1", coord("B1")).unwrap());
        assert!(wb.get_cell("Sheet1", coord("B1")).unwrap().formula_hidden);
        let mut q = query(FindMode::Values, "10");
        assert!(
            matches!(wb.plan_replace(&q,"11"),Err(XlsxError::ProtectedSheet{coord:Some(s),..}) if s=="C2")
        );
        q.whole_cell = true;
        let hits = wb.find_hits(&q).unwrap();
        assert_eq!(hits.len(), 3);
        assert_eq!(hits[0].matched.coord, coord("A1"));
        assert!(hits[1].is_formula && hits[2].is_formula);
        let plan = wb.plan_replace(&q, "42").unwrap();
        assert_eq!(plan.matches, wb.find_cells(&q).unwrap());
        assert_eq!(plan.skipped_formulas, 2);
        assert_eq!(
            plan.skipped_coords,
            [
                ("Sheet1".into(), coord("B1")),
                ("Sheet1".into(), coord("C1"))
            ]
        );
        assert_eq!(
            plan.edits,
            [XlsxEdit::Set {
                sheet_id: 1,
                coord: coord("A1"),
                value: EditValue::Number(42.)
            }]
        );
        assert_eq!(
            plan.preview(&wb).unwrap(),
            [("Sheet1".into(), coord("A1"), "10".into(), "42".into())]
        );
        assert!(matches!(
            wb.plan_replace(&q, "true").unwrap().edits[0],
            XlsxEdit::Set {
                value: EditValue::Bool(true),
                ..
            }
        ));
        let secret = query(FindMode::Formulas, "secret");
        assert!(wb.find_cells(&secret).unwrap().is_empty());
        assert!(wb
            .plan_replace(&secret, "exposed")
            .unwrap()
            .edits
            .is_empty());
        assert_eq!(
            wb.find_cells(&query(FindMode::Values, "25%")).unwrap()[0].coord,
            coord("D2")
        );
    }

    #[test]
    fn sparse_find_uses_tab_order_visibility_ranges_and_unicode_offsets() {
        let wb = workbook(
            r#"<sheetData><row r="7"><c r="C7" t="str"><v>한Kk끝</v></c></row></sheetData>"#,
            |w| {
                for (i, visibility) in [
                    (7, SheetVisibility::Hidden),
                    (3, SheetVisibility::VeryHidden),
                ] {
                    for e in [
                        SheetEdit::Add {
                            name: format!("Tab{i}"),
                            after_sheet_id: None,
                            sheet_id: Some(i),
                        },
                        SheetEdit::SetVisibility {
                            sheet_id: i,
                            visibility,
                        },
                    ] {
                        w.apply(&XlsxEdit::Sheet(e), 0, Default::default()).unwrap();
                    }
                    w.put(if i==7{"xl/worksheets/sheet2.xml"}else{"xl/worksheets/sheet3.xml"},
                    format!(r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1048576"><c r="XFD1048576" t="str"><v>K</v></c></row></sheetData></worksheet>"#));
                }
            },
        );
        let mut q = query(FindMode::Values, "k");
        let hits = wb.find_hits(&q).unwrap();
        assert_eq!(
            hits.iter().map(|h| h.matched.sheet_id).collect::<Vec<_>>(),
            [1, 7, 3]
        );
        let hit = &hits[0].matched;
        assert_eq!(&hit.text[hit.match_start..hit.match_end], "\u{212A}");
        assert_eq!(hits[1].sheet_name, "Tab7");
        assert_eq!(hits[1].sheet_visibility, SheetVisibility::Hidden);
        assert_eq!(hits[2].sheet_visibility, SheetVisibility::VeryHidden);
        q.scope = FindScope::Range {
            sheet_id: 1,
            range: range("A1:C6"),
        };
        assert!(wb.find_cells(&q).unwrap().is_empty());
        q.scope = FindScope::Sheet { sheet_id: 1 };
        assert_eq!(
            wb.plan_replace(&q, "x").unwrap().preview(&wb).unwrap()[0].3,
            "한xx끝"
        );
        q.case_sensitive = true;
        assert_eq!(
            wb.plan_replace(&q, "x").unwrap().preview(&wb).unwrap()[0].3,
            "한Kx끝"
        );
    }

    #[test]
    fn prefixed_columns_and_sibling_sort_state_preserve_extensions() {
        let x = format!(
            r#"<s:worksheet xmlns:s="{MAIN}" xmlns:v="urn:vendor">
        <s:sheetData/><s:autoFilter ref="A1:B6"><s:filterColumn colId="0" showButton="0"><s:filters blank="1"/><s:extLst><v:source/></s:extLst></s:filterColumn><s:filterColumn colId="1"><s:filters blank="1"/></s:filterColumn><s:extLst/></s:autoFilter>
        <s:sortState ref="A2:B6" v:keep="yes"><s:sortCondition ref="B2:B6"/><s:extLst><v:sort/></s:extLst></s:sortState></s:worksheet>"#
        );
        assert_eq!(
            filter_xml(
                &x,
                &FilterEdit::Reapply {
                    sheet_id: 1,
                    owner: Worksheet
                }
            )
            .unwrap(),
            x
        );
        let x = filter_xml(&x, &set(Worksheet, 0, custom(NotEqual, "*skip*"))).unwrap();
        assert!(x.contains(r#"showButton="0"><s:customFilters"#));
        assert!(x.contains(r#"</s:customFilters><s:extLst><v:source/></s:extLst>"#));
        assert!(x.contains(r#"<s:filterColumn colId="1"><s:filters blank="1"/>"#));
        let x = sort_state(&x, &sort("A1:B6"), range("A2:B6")).unwrap();
        assert_eq!(x.matches("<s:sortState ").count(), 1);
        assert!(x.contains(r#"v:keep="yes" caseSensitive="0"><s:sortCondition ref="A2:A6""#));
        assert!(x.contains("<v:sort/></s:extLst></s:sortState><s:extLst/></s:autoFilter>"));
        reader::parse_sheet(S, &x, "Sheet1", &Default::default()).unwrap();
    }

    #[test]
    fn mixed_types_and_sparse_blank_rows() {
        use CellValue::*;
        let ordered = [
            Number(1.),
            Text("2".into()),
            Bool(false),
            Bool(true),
            Error("#N/A".into()),
            Empty,
        ];
        for pair in ordered.windows(2) {
            assert!(compare(&pair[0], &pair[1], false).is_lt());
            assert!(compare(&pair[0], &Empty, true).is_lt());
        }
        let wb = workbook(
            r#"<sheetData><row r="2"><c r="A2"><v>9</v></c></row><row r="4"><c r="A4"><v>8</v></c><c r="B4"><v>2</v></c></row><row r="5"><c r="B5"><v>1</v></c></row></sheetData><hyperlinks><hyperlink ref="A4:B5" location="C1"/></hyperlinks>"#,
            |_| {},
        );
        let mut w = WorkingParts::new(&wb.package);
        apply_sort_edit(
            &mut w,
            &wb,
            &sort("B1:B5"),
            &mut HiddenRowReasons::default(),
            Default::default(),
        )
        .unwrap();
        let x = w.xml(S).unwrap();
        assert!(x.contains(r#"<row r="2"><c r="A2"><v>9</v></c><c r="B2"><v>1</v></c></row><row r="3"><c r="B3"><v>2</v></c>"#),"{x}");
        assert!(x.contains(
            r#"<hyperlink ref="A4:A5" location="C1"/><hyperlink ref="B2:B3" location="C1"/>"#
        ));
        assert_eq!(reopen(&w).info.sheets[0].cell_count, 4);
    }

    #[test]
    fn formula_replacement_requires_a_full_parse() {
        let wb = workbook(
            r#"<sheetData><row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>A1+1</f><v>4</v></c></row></sheetData>"#,
            |_| {},
        );
        let q = query(FindMode::Formulas, "+1");
        assert_eq!(wb.find_cells(&q).unwrap()[0].text, "=A1+1");
        #[cfg(feature = "calc")]
        {
            let plan = wb.plan_replace(&q, "*2").unwrap();
            assert_eq!(
                plan.edits,
                [XlsxEdit::Set {
                    sheet_id: 1,
                    coord: coord("B1"),
                    value: EditValue::Formula("=A1*2".into())
                }]
            );
            assert!(
                matches!(wb.plan_replace(&q,"+("),Err(XlsxError::UncomputableFormula{coord,..}) if coord=="B1")
            );
        }
        #[cfg(not(feature = "calc"))]
        assert!(matches!(
            wb.plan_replace(&q, "*2"),
            Err(XlsxError::CalcUnavailable)
        ));
    }

    #[test]
    fn unsupported_rules_keep_their_rows_until_replaced_or_cleared() {
        let wb = workbook(
            r#"<sheetData>
        <row r="1"><c r="A1" t="str"><v>H</v></c></row>
        <row r="2" hidden="1"><c r="A2"><v>1</v></c><c r="B2"><v>1</v></c></row>
        <row r="3"><c r="A3"><v>9</v></c><c r="B3"><v>2</v></c></row>
        <row r="8" hidden="1"/>
        </sheetData><autoFilter ref="A1:B4"><filterColumn colId="0"><top10 val="1"/></filterColumn></autoFilter>"#,
            |_| {},
        );
        let rule = &wb.view_meta().sheets[0].auto_filters[0].columns[0].rule;
        assert_eq!(
            rule,
            &FilterColumnRule::Unsupported {
                kind: "top10".into()
            }
        );
        let h = infer_hidden_reasons(&wb, 1).unwrap();
        assert_eq!(
            (h.filter, h.manual),
            (BTreeSet::from([2]), BTreeSet::from([8]))
        );
        let run = |e: FilterEdit| {
            let mut w = WorkingParts::new(&wb.package);
            let mut h = infer_hidden_reasons(&wb, 1).unwrap();
            apply_filter_edit(&mut w, &wb, &e, &mut h, EditOptions::default()).map(|()| hidden(&w))
        };
        let reapply = FilterEdit::Reapply {
            sheet_id: 1,
            owner: Worksheet,
        };
        assert!(run(reapply).is_err());
        assert!(run(set(Worksheet, 1, custom(GreaterThan, "1"))).is_err());
        let replaced = run(set(Worksheet, 0, custom(GreaterThan, "5"))).unwrap();
        assert_eq!(replaced, BTreeSet::from([2, 4, 8]));
        let clear = FilterEdit::ClearAllColumns {
            sheet_id: 1,
            owner: Worksheet,
        };
        assert_eq!(run(clear).unwrap(), BTreeSet::from([8]));
        let toggle = FilterEdit::Toggle {
            sheet_id: 1,
            owner: Worksheet,
            range: range("A1:B4"),
        };
        assert_eq!(run(toggle).unwrap(), BTreeSet::from([8]));
    }

    #[test]
    fn hidden_row_budget_applies_to_new_rows_only() {
        let rows: String = (2..=100_002)
            .map(|r| format!(r#"<row r="{r}" hidden="1"/>"#))
            .collect();
        let filter = r#"<filterColumn colId="0"><customFilters><customFilter operator="greaterThan" val="5"/></customFilters></filterColumn>"#;
        let wb = workbook(
            &format!(
                r#"<sheetData>{rows}</sheetData><autoFilter ref="A1:A100002">{filter}</autoFilter>"#
            ),
            |_| {},
        );
        assert_eq!(infer_hidden_reasons(&wb, 1).unwrap().filter.len(), 100_001);
        let header_only = workbook(
            &format!(
                r#"<sheetData><row r="5" hidden="1"/></sheetData><autoFilter ref="A1:B1">{filter}</autoFilter>"#
            ),
            |_| {},
        );
        assert_eq!(
            infer_hidden_reasons(&header_only, 1).unwrap().manual,
            BTreeSet::from([5])
        );
        let empty = workbook(r#"<sheetData/><autoFilter ref="A1:A100003"/>"#, |_| {});
        let mut w = WorkingParts::new(&empty.package);
        let mut h = HiddenRowReasons::default();
        let e = set(Worksheet, 0, custom(GreaterThan, "5"));
        let err = apply_filter_edit(&mut w, &empty, &e, &mut h, EditOptions::default());
        assert!(err.unwrap_err().to_string().contains("100000"));
    }

    #[test]
    fn owner_resolves_filterless_tables_for_filters_and_sort() {
        let wb = workbook(
            r#"<sheetData>
        <row r="2"><c r="B2"><v>3</v></c></row>
        <row r="3"><c r="B3"><v>1</v></c></row>
        <row r="4"><c r="B4"><v>2</v></c></row>
        <row r="5"><c r="B5"><v>0</v></c></row>
        </sheetData><tableParts count="1"><tablePart r:id="r0"/></tableParts>"#,
            |w| {
                rels(w, &[("table", "tables/one.xml")]);
                w.put(T1,format!(r#"<table xmlns="{MAIN}" ref="B1:C5" totalsRowCount="1"><tableColumns/></table>"#));
            },
        );
        let table = FilterOwner::Table {
            rel_id: "r0".into(),
        };
        let owner = |s| wb.filter_owner(1, range(s));
        assert_eq!(owner("B2:C3").unwrap(), (table, range("B1:C5")));
        assert_eq!(owner("E1:E3").unwrap(), (Worksheet, range("E1:E3")));
        assert!(owner("A1:B2").is_err());
        let mut w = WorkingParts::new(&wb.package);
        let mut h = HiddenRowReasons::default();
        apply_sort_edit(&mut w, &wb, &sort("B1:C5"), &mut h, EditOptions::default()).unwrap();
        assert!(w.xml(T1).unwrap().contains(r#"<sortState ref="B2:C4""#));
        assert!(w.xml(S).unwrap().contains(r#"<c r="B5"><v>0</v>"#));
    }
}
