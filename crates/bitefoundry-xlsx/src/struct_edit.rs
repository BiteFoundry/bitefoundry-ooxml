use crate::{charts, review, XlsxError, XlsxWorkbook};

impl XlsxWorkbook {
    /// Return an unused sheet ID, accounting for non-worksheet tabs.
    pub fn next_sheet_id(&self) -> u32 {
        let max = self.tab_ids.iter().copied().max().unwrap_or(0);
        max.checked_add(1)
            .unwrap_or_else(|| (1..).find(|i| !self.tab_ids.contains(i)).unwrap())
    }
}

pub(crate) fn unsupported() -> XlsxError {
    XlsxError::UnsupportedStructuralOp("only Set and Clear are supported in cell batches".into())
}

use crate::coords::*;
use crate::reader::{self, ParsedSheet, MAIN, REL, STRICT, STRICT_REL};
use crate::types::*;
use crate::xml_util::*;
use bitefoundry_opc::{self as opc, rels_path_for, resolve_rel_target, OpcPackage, Relationship};
use std::collections::{BTreeMap, BTreeSet, HashSet};
use TransformKind::*;

type Result<T = ()> = std::result::Result<T, XlsxError>;
const BOOK: &str = "xl/workbook.xml";
const CT: &str = "[Content_Types].xml";
const ORDER:&str="sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing legacyDrawingHF picture oleObjects controls webPublishItems tableParts extLst";

fn error(s: impl Into<String>) -> XlsxError {
    XlsxError::UnsupportedStructuralOp(s.into())
}
fn decode(s: &str) -> String {
    quick_xml::escape::unescape(s).map_or_else(|_| s.into(), |v| v.into_owned())
}
fn number(tag: &str, key: &str) -> Option<u32> {
    attr(tag, key)?.parse().ok()
}
fn set(tag: &str, key: &str, val: impl ToString) -> String {
    attribute(tag, key, Some(&xml_escape_attr(&val.to_string())))
}
fn find<'a>(ns: &'a [Element], name: &str) -> Option<&'a Element> {
    ns.iter().find(|n| n.name == name)
}
fn wrap(tag: &str, body: &str) -> String {
    let name = tag[1..]
        .split([' ', '\n', '\r', '\t', '/', '>'])
        .next()
        .unwrap();
    format!(
        "{}>{body}</{name}>",
        tag.trim_end_matches('>').trim_end_matches('/')
    )
}

fn upsert(
    x: &str,
    ns: &[Element],
    parent: &str,
    child: &str,
    snippet: &str,
    order: &str,
) -> Result<String> {
    let root = find(ns, parent).ok_or_else(|| error(format!("missing {parent}")))?;
    let rank = |s: &str| order.split_whitespace().position(|v| v == s);
    let mut pos = root.close;
    for n in ns
        .iter()
        .filter(|n| n.depth == root.depth + 1 && n.start >= root.body && n.end <= root.close)
    {
        if n.name == child {
            return Ok(splice(x, vec![(n.start..n.end, snippet.into())]));
        }
        if rank(&n.name) > rank(child) {
            pos = n.start;
            break;
        }
    }
    let change = if root.open(x).ends_with("/>") {
        (root.start..root.end, wrap(root.open(x), snippet))
    } else {
        (pos..pos, snippet.into())
    };
    Ok(splice(x, vec![change]))
}

pub(crate) fn insert_worksheet_child_ordered(
    xml: &str,
    tag_name: &str,
    snippet: &str,
) -> Result<String> {
    upsert(xml, &elements(xml)?, "worksheet", tag_name, snippet, ORDER)
}

#[allow(dead_code)] // Repeating worksheet rules.
pub(crate) fn append_worksheet_child_ordered(
    xml: &str,
    tag_name: &str,
    snippet: &str,
) -> Result<String> {
    let ns = elements(xml)?;
    let root = ns
        .first()
        .filter(|n| n.name == "worksheet")
        .ok_or_else(|| error("missing worksheet"))?;
    if let Some(last) = root.children(&ns, tag_name).last() {
        return Ok(splice(xml, vec![(last.end..last.end, snippet.into())]));
    }
    upsert(xml, &ns, "worksheet", tag_name, snippet, ORDER)
}

/// Append a child without touching the existing container's attributes or children.
pub(crate) fn splice_container_child(
    xml: &str,
    container_tag: &str,
    open_tag: &str,
    child_snippet: &str,
) -> Result<String> {
    let ns = elements(xml)?;
    let root = ns
        .first()
        .filter(|n| n.name == "worksheet")
        .ok_or_else(|| error("missing worksheet"))?;
    let Some(n) = root.children(&ns, container_tag).next() else {
        return upsert(
            xml,
            &ns,
            "worksheet",
            container_tag,
            &wrap(open_tag, child_snippet),
            ORDER,
        );
    };
    let change = if n.open(xml).ends_with("/>") {
        (n.start..n.end, wrap(n.open(xml), child_snippet))
    } else {
        (n.close..n.close, child_snippet.into())
    };
    Ok(splice(xml, vec![change]))
}

pub(crate) fn strict(xml: &str) -> bool {
    root_element(xml).is_ok_and(|n| n.uri == STRICT)
}

pub(crate) fn rel_uri(strict: bool) -> &'static str {
    if strict {
        STRICT_REL
    } else {
        REL
    }
}

pub(crate) fn ensure_worksheet_rel_ns(xml: &str, strict: bool) -> String {
    if let Ok(n) = root_element(xml) {
        let tag = n.open(xml);
        if n.name == "worksheet"
            && matches!(n.uri.as_ref(), MAIN | STRICT)
            && attr(tag, "xmlns:r").is_none()
        {
            return splice(
                xml,
                vec![(
                    n.start..n.body,
                    attribute(tag, "xmlns:r", Some(rel_uri(strict))),
                )],
            );
        }
    }
    xml.to_owned()
}

#[derive(Clone)]
struct Tab {
    id: u32,
    name: String,
    rid: String,
    path: String,
    xml: String,
    dynamic: std::sync::Arc<HashSet<u32>>,
}
impl Tab {
    fn visible(&self) -> bool {
        !matches!(attr(&self.xml, "state"), Some("hidden" | "veryHidden"))
    }
    fn parse(&self, x: &str) -> Result<ParsedSheet> {
        reader::parse_sheet(&self.path, x, &self.name, &self.dynamic)
    }
}

fn index(tabs: &[Tab], id: u32) -> Result<usize> {
    tabs.iter()
        .position(|t| t.id == id)
        .ok_or_else(|| XlsxError::SheetNotFound(id.to_string()))
}
fn names(tabs: &[Tab]) -> Vec<String> {
    tabs.iter().map(|t| t.name.clone()).collect()
}

/// One overlay per batch. Discard the overlay on failure.
pub(crate) struct WorkingParts<'a> {
    pub(crate) refresh_charts: BTreeSet<String>,
    pub(crate) shifted_refs: BTreeMap<String, BTreeSet<String>>,
    pub package: &'a OpcPackage,
    pub parts: BTreeMap<String, Option<Vec<u8>>>,
    /// Parts written since the caller last cleared it, so a reload can reparse only those.
    pub(crate) dirty: BTreeSet<String>,
    /// Whether shared string items, not just their counts, changed since the last reload.
    pub(crate) sst_items_changed: bool,
    /// Set for the `_traced` methods only.
    pub(crate) trace: Option<EditTrace>,
    /// 1-based index of the edit being applied, for `trace`.
    pub(crate) edit: usize,
    /// 1-based index in the caller's batch of each staged edit; empty when they are the same.
    pub(crate) origin: Vec<usize>,
    /// What the batch's [`XlsxEdit::AddPart`]s created and no edit deleted since.
    pub(crate) added: opc::AddedParts,
    pub(crate) keys: KeyState,
}

/// What a sort or filter needs to know about the batch before it reads formula results.
#[derive(Default)]
pub(crate) struct KeyState {
    /// Nothing may be evaluated, so a key without a current value fails the edit.
    pub(crate) defer: bool,
    /// The staged workbook when every stored result last matched its formula.
    pub(crate) base: Option<XlsxWorkbook>,
    /// Formulas the batch wrote. Evaluating one stores it in the form Excel expects.
    pub(crate) written: BTreeSet<(u32, CellCoord)>,
    /// Results a key evaluation made stale and removed.
    pub(crate) cleared: BTreeSet<(u32, CellCoord)>,
    /// What key evaluations changed, for the outcome.
    pub(crate) recalculated: Vec<CellChange>,
    pub(crate) calc_chain_removed: bool,
}

impl<'a> WorkingParts<'a> {
    pub(crate) fn new(package: &'a OpcPackage) -> Self {
        Self {
            package,
            refresh_charts: BTreeSet::new(),
            shifted_refs: BTreeMap::new(),
            parts: BTreeMap::new(),
            dirty: BTreeSet::new(),
            sst_items_changed: false,
            trace: None,
            edit: 0,
            origin: vec![],
            added: Default::default(),
            keys: KeyState::default(),
        }
    }
    pub(crate) fn record(&mut self, event: impl FnOnce(usize) -> TraceEvent) {
        if let Some(trace) = &mut self.trace {
            trace.events.push(event(self.edit))
        }
    }
    pub(crate) fn record_removed_validations(&mut self, sheet_id: u32, rules: Vec<usize>) {
        if !rules.is_empty() {
            self.record(|index| TraceEvent::ValidationsRemoved {
                index,
                sheet_id,
                rules,
            })
        }
    }
    pub(crate) fn has(&self, path: &str) -> bool {
        self.parts
            .get(path)
            .map_or_else(|| self.package.has_part(path), Option::is_some)
    }
    pub(crate) fn xml(&self, path: &str) -> Result<String> {
        match self.parts.get(path) {
            Some(Some(bytes)) => {
                String::from_utf8(bytes.clone()).map_err(|e| reader::xml_err(path, e))
            }
            Some(None) => Err(opc::OpcError::PartNotFound(path.into()).into()),
            None => Ok(self.package.read_part_xml_utf8(path)?),
        }
    }
    pub(crate) fn put(&mut self, path: &str, x: impl Into<Vec<u8>>) {
        self.dirty.insert(path.into());
        self.parts.insert(path.into(), Some(x.into()));
    }
    pub(crate) fn remove(&mut self, path: &str) {
        self.added.part_removed(path);
        self.dirty.insert(path.into());
        if self.package.has_part(path) {
            self.parts.insert(path.into(), None);
        } else {
            self.parts.remove(path);
        }
    }
    pub(crate) fn all_rels(&self, path: &str) -> Result<Vec<Relationship>> {
        let rp = rels_path_for(path);
        if !self.has(&rp) {
            return Ok(vec![]);
        }
        let xml = self.xml(&rp)?;
        Ok(opc::parse_relationships(
            &rp,
            opc::strip_utf8_bom(xml.as_bytes()).0,
        )?)
    }
    pub(crate) fn next_rel_id(&self, part: &str) -> Result<String> {
        let used: BTreeSet<_> = self.all_rels(part)?.into_iter().map(|r| r.id).collect();
        Ok((1..)
            .map(|i| format!("rId{i}"))
            .find(|id| !used.contains(id))
            .unwrap())
    }
    pub(crate) fn rels(&self, path: &str) -> Result<Vec<Relationship>> {
        let mut rels = self.all_rels(path)?;
        rels.retain(|r| !r.target_mode.as_ref().is_some_and(|m| same(m, "External")));
        Ok(rels)
    }
    /// A part the staged workbook relationships name as `kind`.
    fn book_part(&self, kind: &str) -> Result<Option<String>> {
        let rel = (self.rels(BOOK)?.into_iter()).find(|r| reader::rel_kind(r) == Some(kind));
        let path = rel
            .map(|r| resolve_rel_target(BOOK, &r.target))
            .transpose()?;
        Ok(path.filter(|p| self.has(p)))
    }
    /// Dynamic-array cell metadata indices of the staged `sheetMetadata` part.
    pub(crate) fn dynamic(&self) -> Result<HashSet<u32>> {
        reader::dynamic_for(self, self.book_part("sheetMetadata")?.as_deref())
    }
    pub(crate) fn styles(&self) -> Result<crate::styles::StylesTable> {
        match self.book_part("styles")? {
            Some(p) => crate::styles::parse_styles(&p, &self.xml(&p)?),
            None => Ok(Default::default()),
        }
    }
    fn tabs(&self) -> Result<Vec<Tab>> {
        let book = self.xml(BOOK)?;
        let rels = self.rels(BOOK)?;
        let dynamic = std::sync::Arc::new(self.dynamic()?);
        let mut tabs = Vec::<Tab>::new();
        reader::walk(BOOK, &book, |path, n| {
            if path == "/workbook/sheets/sheet" {
                if let Some(e) = n.tag {
                    let rid = reader::relationship_id(BOOK, e, n.resolver)?;
                    let rel = rels
                        .iter()
                        .find(|r| r.id == rid)
                        .ok_or_else(|| error(&rid))?;
                    tabs.push(Tab {
                        id: reader::number(BOOK, e, "sheetId")?.unwrap_or(0),
                        name: reader::attr(BOOK, e, "name")?.unwrap_or_default(),
                        rid,
                        path: resolve_rel_target(BOOK, &rel.target)?,
                        xml: String::new(),
                        dynamic: dynamic.clone(),
                    });
                } else {
                    tabs.last_mut().unwrap().xml = book[n.span].into()
                }
            }
            Ok(())
        })?;
        Ok(tabs)
    }

    pub(crate) fn apply(&mut self, edit: &XlsxEdit, i: usize, opts: EditOptions) -> Result {
        let force = opts.force_unprotect;
        match edit {
            XlsxEdit::Rows(e) | XlsxEdit::Columns(e) => {
                apply_axis_edit(self, e, matches!(edit, XlsxEdit::Rows(_)), force)
            }
            XlsxEdit::Merge(e) => apply_merge_edit(self, e, i, force),
            XlsxEdit::Freeze(e) => apply_pane_edit(self, e),
            XlsxEdit::Sheet(e) => apply_sheet_edit(self, e, force),
            XlsxEdit::Name(e) => apply_name_edit(self, e, BOOK, force),
            XlsxEdit::MoveRange {
                src_sheet_id,
                src_range,
                dst_sheet_id,
                dst_origin,
            } => apply_move_range(
                self,
                *src_sheet_id,
                *src_range,
                *dst_sheet_id,
                *dst_origin,
                force,
            ),
            XlsxEdit::ShiftCells {
                sheet_id,
                address,
                direction,
            } => apply_shift_cells(self, *sheet_id, *address, *direction, force),
            _ => Err(unsupported()),
        }
    }
}

fn intersects(a: CellRange, b: CellRange) -> bool {
    a.start.row <= b.end.row
        && a.end.row >= b.start.row
        && a.start.col <= b.end.col
        && a.end.col >= b.start.col
}
fn check_arrays(t: &Tab, d: &ParsedSheet, r: CellRange, insert: bool) -> Result {
    for c in &d.cells {
        if let Some(
            FormulaKind::ArrayCse { ref_range: Some(a) }
            | FormulaKind::DynamicArray {
                ref_range: Some(a), ..
            },
        ) = c.formula_kind
        {
            if intersects(a, r)
                && (if insert {
                    !contains(r, a.start)
                } else {
                    !contains(r, a.start) || !contains(r, a.end)
                })
            {
                return Err(XlsxError::ArrayFormulaOverlap {
                    sheet: t.name.clone(),
                    coord: CellCoord {
                        row: a.start.row.max(r.start.row),
                        col: a.start.col.max(r.start.col),
                    }
                    .to_a1(),
                    range: range_text(a),
                });
            }
        }
    }
    Ok(())
}

fn check_locks(w: &WorkingParts, t: &Tab, d: &ParsedSheet, area: CellRange, force: bool) -> Result {
    if !force && d.protection.protected {
        let styles = w.styles()?;
        for cell in d.cells_in(area) {
            let s = d.effective_style(cell.coord, cell.s);
            if styles.locked(s) || styles.hidden(s) && cell.formula.is_some() {
                return Err(XlsxError::ProtectedSheet {
                    sheet: t.name.clone(),
                    coord: Some(cell.coord.to_a1()),
                });
            }
        }
        // Stored cells passed above, so a match here is a locked blank.
        if d.any_style_in_range(area, |s| styles.locked(s)) {
            return Err(XlsxError::ProtectedSheet {
                sheet: t.name.clone(),
                coord: Some(area.start.to_a1()),
            });
        }
    }
    Ok(())
}

fn unlock(x: &str, d: &ParsedSheet, t: &Tab, force: bool, restricted: bool) -> Result<String> {
    if force {
        if let Some(span) = &d.protection_span {
            return Ok(splice(x, vec![(span.clone(), String::new())]));
        }
    } else if restricted && d.protection.protected {
        return Err(XlsxError::ProtectedSheet {
            sheet: t.name.clone(),
            coord: None,
        });
    }
    Ok(x.into())
}

// Materialize implicit positions and shared followers before changing the grid.
pub(crate) fn explicit(
    x: &str,
    d: &ParsedSheet,
    positions: bool,
    expand: impl Fn(&reader::RawCell) -> bool,
) -> String {
    let groups: BTreeSet<_> = d
        .cells
        .iter()
        .filter_map(|c| match c.formula_kind {
            Some(FormulaKind::SharedMaster { si, .. } | FormulaKind::SharedFollower { si })
                if expand(c) =>
            {
                Some(si)
            }
            _ => None,
        })
        .collect();
    let mut changes = vec![];
    for (row, span) in &d.rows {
        let tag = &x[span.start..span.start + x[span.clone()].find('>').unwrap() + 1];
        if positions && attr(tag, "r").is_none() {
            changes.push((span.start..span.start + tag.len(), set(tag, "r", row)))
        }
    }
    for c in &d.cells {
        let tag = &x[c.span.start..c.tag_end];
        if positions && attr(tag, "r").is_none() {
            changes.push((c.span.start..c.tag_end, set(tag, "r", c.coord)))
        }
        if matches!(
            c.formula_kind,
            Some(FormulaKind::SharedMaster { si,.. } | FormulaKind::SharedFollower { si }) if groups.contains(&si)
        ) {
            let span = c.f_span.clone().unwrap();
            let p = prefix(&x[span.clone()]);
            let f = xml_escape_text(c.formula.as_deref().unwrap());
            changes.push((span, format!("<{p}f>{f}</{p}f>")))
        }
    }
    splice(x, changes)
}

pub(crate) fn apply_axis_edit(
    w: &mut WorkingParts,
    e: &AxisEdit,
    row: bool,
    force: bool,
) -> Result {
    use AxisEdit::*;
    let (id, lo, hi) = match *e {
        Insert {
            sheet_id,
            at,
            count,
        }
        | Delete {
            sheet_id,
            at,
            count,
        } => (sheet_id, at, at.saturating_add(count).saturating_sub(1)),
        Resize {
            sheet_id,
            start,
            end,
            ..
        }
        | SetHidden {
            sheet_id,
            start,
            end,
            ..
        }
        | SetOutline {
            sheet_id,
            start,
            end,
            ..
        } => (sheet_id, start, end),
        SetCollapsed {
            sheet_id, index, ..
        } => (sheet_id, index, index),
    };
    let limit = if row {
        CellCoord::MAX_ROW
    } else {
        CellCoord::MAX_COL
    };
    if lo == 0 || hi < lo || hi > limit {
        return Err(XlsxError::InvalidAddress(format!("{lo}:{hi}")));
    }
    let tabs = w.tabs()?;
    let t = &tabs[index(&tabs, id)?];
    let x = w.xml(&t.path)?;
    let d = t.parse(&x)?;
    let p = d.protection;
    let restricted = match (e, row) {
        (Insert { .. }, true) => p.insert_rows,
        (Insert { .. }, false) => p.insert_columns,
        (Delete { .. }, true) => p.delete_rows,
        (Delete { .. }, false) => p.delete_columns,
        (_, true) => p.format_rows,
        (_, false) => p.format_columns,
    };
    let mut x = unlock(&x, &d, t, force, restricted)?;
    let mut attrs = vec![];
    match *e {
        Insert { count, .. } | Delete { count, .. } => {
            let insert = matches!(e, Insert { .. });
            let target_sheet = t.name.clone();
            let k = if insert {
                AxisInsert {
                    target_sheet,
                    is_row: row,
                    index: lo,
                    count,
                }
            } else {
                AxisDelete {
                    target_sheet,
                    is_row: row,
                    index: lo,
                    count,
                }
            };
            let point = |a, b| {
                if row {
                    CellCoord { row: a, col: b }
                } else {
                    CellCoord { row: b, col: a }
                }
            };
            let last = if row {
                CellCoord::MAX_COL
            } else {
                CellCoord::MAX_ROW
            };
            let affected = CellRange::new(point(lo, 1), point(if insert { lo } else { hi }, last));
            if insert {
                for c in d
                    .cells
                    .iter()
                    .map(|c| c.coord)
                    .chain(d.view.merges.iter().map(|m| m.end))
                {
                    if transform_range(CellRange::single(c), &k, &t.name).is_none() {
                        return Err(XlsxError::InvalidAddress(c.to_a1()));
                    }
                }
            }
            check_arrays(t, &d, affected, insert)?;
            w.put(&t.path, x);
            if !insert {
                clear_notes(w, &t.path, affected)?;
                for link in review::read_links(&t.path, &w.xml(&t.path)?)? {
                    let r = link.info.range;
                    if contains(affected, r.start) && contains(affected, r.end) {
                        review::subtract_range_from_hyperlinks(w, &t.path, r)?;
                    }
                }
            }
            return shift_parts(w, &tabs, &k);
        }
        Resize { size, .. } => {
            if size < 0. || !size.is_finite() {
                return Err(error("invalid axis size"));
            }
            if row {
                x = explicit(&x, &t.parse(&x)?, true, |_| false);
                w.put(&t.path, resize_rows(&x, lo, hi, Some(size))?);
                return Ok(());
            }
            attrs.push(("width", Some(size.to_string())));
            attrs.push(("customWidth", Some("1".into())));
        }
        SetHidden { hidden, .. } => attrs.push(("hidden", hidden.then(|| "1".into()))),
        SetOutline { level, .. } => attrs.push((
            "outlineLevel",
            (level > 0).then(|| level.min(7).to_string()),
        )),
        SetCollapsed { collapsed, .. } => attrs.push(("collapsed", collapsed.then(|| "1".into()))),
    }
    let edit = |tag: &str| {
        attrs.iter().fold(tag.to_owned(), |v, (key, value)| {
            attribute(&v, key, value.as_deref())
        })
    };
    if row {
        x = explicit(&x, &t.parse(&x)?, true, |_| false);
        x = edit_rows(&x, lo, hi, attrs[0].1.is_some(), edit)?;
    } else {
        x = edit_cols(&x, lo, hi, |tag| Ok(edit(tag)))?;
    }
    w.put(&t.path, x);
    Ok(())
}

/// Rows have explicit positions here. Resetting the height never materializes blanks.
pub(crate) fn resize_rows(x: &str, lo: u32, hi: u32, size: Option<f64>) -> Result<String> {
    edit_rows(x, lo, hi, size.is_some(), |tag| {
        let tag = attribute(tag, "ht", size.map(|s| s.to_string()).as_deref());
        attribute(&tag, "customHeight", size.map(|_| "1"))
    })
}
/// Edits the direct rows of `sheetData`; a row without `r` follows its predecessor.
pub(crate) fn edit_rows(
    x: &str,
    lo: u32,
    hi: u32,
    create: bool,
    mut edit: impl FnMut(&str) -> String,
) -> Result<String> {
    let ns = elements(x)?;
    let mut changes = vec![];
    let mut missing = BTreeMap::new();
    let mut rows = BTreeMap::new();
    if let Some(data) = ns[0].children(&ns, "sheetData").next() {
        let mut next = 1;
        for n in data.children(&ns, "row") {
            let r = number(n.open(x), "r").unwrap_or(next);
            next = r.saturating_add(1);
            rows.insert(r, n);
        }
    }
    for n in rows.range(lo..=hi).map(|(_, n)| n) {
        changes.push((n.start..n.body, edit(n.open(x))))
    }
    if create {
        for i in (lo..=hi).filter(|i| !rows.contains_key(i)) {
            missing.insert(
                i,
                edit(&format!("<{}row r=\"{i}\"/>", prefix(ns[0].open(x)))),
            );
        }
    }
    add_rows(&splice(x, changes), missing)
}

/// Edits columns `lo..=hi` across every direct `cols` block, splitting spans that straddle
/// the bounds and merging equal neighbours. Missing columns are inserted in order; untouched
/// blocks keep their bytes. A block is removed only when the edit left it with no children.
pub(crate) fn edit_cols(
    x: &str,
    lo: u32,
    hi: u32,
    mut edit: impl FnMut(&str) -> Result<String>,
) -> Result<String> {
    type Item = (Option<(u32, u32, String)>, String);
    let ns = elements(x)?;
    let root = ns
        .first()
        .filter(|n| n.name == "worksheet")
        .ok_or_else(|| error("missing worksheet"))?;
    let p = prefix(root.open(x));
    let empty = format!("<{p}col/>");
    let span = |a: u32, z: u32, t: String| -> Item {
        let raw = set(&set(&t, "min", a), "max", z);
        (Some((a, z, t)), raw)
    };
    let mut blocks: Vec<(&Element, Vec<Item>, bool)> = vec![];
    let mut covered = vec![];
    for b in root.children(&ns, "cols") {
        let (mut items, mut touched, mut at) = (vec![], false, b.body);
        for n in ns
            .iter()
            .filter(|n| n.depth == b.depth + 1 && n.start >= b.body && n.end <= b.close)
        {
            // Comments, processing instructions and whitespace between columns stay in place.
            if n.start > at {
                items.push((None, x[at..n.start].to_owned()));
            }
            at = n.end;
            let tag = n.open(x);
            let (min, max) = (
                number(tag, "min").unwrap_or(1).max(1),
                number(tag, "max").unwrap_or(0).min(CellCoord::MAX_COL),
            );
            if n.name != "col" || min > max {
                items.push((None, x[n.start..n.end].to_owned()));
                continue;
            }
            let mut base = attribute(&attribute(tag, "min", None), "max", None);
            if !base.ends_with("/>") {
                base.replace_range(base.len() - 1.., "/>")
            }
            if max < lo || min > hi {
                items.push((Some((min, max, base)), x[n.start..n.end].to_owned()));
                continue;
            }
            touched = true;
            let (a, z) = (min.max(lo), max.min(hi));
            covered.push((a, z));
            let edited = edit(&base)?;
            for (a, z, t) in [
                (min, lo - 1, base.clone()),
                (a, z, edited),
                (hi + 1, max, base),
            ] {
                if a <= z && t != empty {
                    items.push(span(a, z, t));
                }
            }
        }
        if b.close > at {
            items.push((None, x[at..b.close].to_owned()));
        }
        blocks.push((b, items, touched));
    }
    covered.sort_unstable();
    let mut gaps = vec![];
    let mut next = lo;
    for (a, z) in covered {
        if a > next {
            gaps.push((next, a - 1));
        }
        next = next.max(z + 1);
    }
    if next <= hi {
        gaps.push((next, hi));
    }
    let mut fresh = vec![];
    for (a, z) in gaps {
        let t = edit(&empty)?;
        if t == empty {
            continue;
        }
        let at = blocks.iter().enumerate().find_map(|(bi, (_, items, _))| {
            let i = items
                .iter()
                .position(|(c, _)| c.as_ref().is_some_and(|c| c.0 > a))?;
            Some((bi, i))
        });
        match (at, blocks.last_mut()) {
            (Some((bi, i)), _) => {
                blocks[bi].1.insert(i, span(a, z, t));
                blocks[bi].2 = true;
            }
            (None, Some(last)) => {
                last.1.push(span(a, z, t));
                last.2 = true;
            }
            (None, None) => fresh.push(span(a, z, t)),
        }
    }
    let mut changes = vec![];
    for (b, items, touched) in blocks {
        if !touched {
            continue;
        }
        let mut merged: Vec<Item> = vec![];
        for item in items {
            if let (Some(Some(prev)), Some(cur)) =
                (merged.last().map(|m| m.0.as_ref()), item.0.as_ref())
            {
                if prev.1 + 1 == cur.0 && prev.2 == cur.2 {
                    let (a, z, t) = (prev.0, cur.1, cur.2.clone());
                    *merged.last_mut().unwrap() = span(a, z, t);
                    continue;
                }
            }
            merged.push(item);
        }
        let body: String = merged.into_iter().map(|(_, raw)| raw).collect();
        changes.push(if body.trim().is_empty() {
            (b.start..b.end, String::new())
        } else if b.open(x).ends_with("/>") {
            (b.start..b.end, wrap(b.open(x), &body))
        } else {
            (b.body..b.close, body)
        });
    }
    let out = splice(x, changes);
    if fresh.is_empty() {
        return Ok(out);
    }
    let body: String = fresh.into_iter().map(|(_, raw)| raw).collect();
    insert_worksheet_child_ordered(&out, "cols", &wrap(&format!("<{p}cols>"), &body))
}

fn add_rows(x: &str, rows: BTreeMap<u32, String>) -> Result<String> {
    if rows.is_empty() {
        return Ok(x.into());
    }
    let ns = elements(x)?;
    let data = find(&ns, "sheetData").ok_or_else(|| error("missing sheetData"))?;
    if data.open(x).ends_with("/>") {
        return insert_worksheet_child_ordered(
            x,
            "sheetData",
            &wrap(data.open(x), &rows.into_values().collect::<String>()),
        );
    }
    let mut changes = vec![];
    let mut existing = data.children(&ns, "row").peekable();
    for (r, s) in rows {
        while existing
            .next_if(|n| number(n.open(x), "r") < Some(r))
            .is_some()
        {}
        let pos = existing.peek().map_or(data.close, |n| n.start);
        changes.push((pos..pos, s));
    }
    Ok(splice(x, changes))
}

fn merges(x: &str, ranges: &[CellRange]) -> Result<String> {
    let ns = elements(x)?;
    let p = prefix(ns[0].open(x));
    let mut body = String::new();
    if !ranges.is_empty() {
        let tag = find(&ns, "mergeCells").map_or(format!("<{p}mergeCells>"), |n| n.open(x).into());
        let existing: BTreeMap<_, _> = ns
            .iter()
            .filter(|n| n.name == "mergeCell")
            .filter_map(|n| Some((attr(n.open(x), "ref")?, &x[n.start..n.end])))
            .collect();
        for &r in ranges {
            let key = range_text(r);
            if let Some(s) = existing.get(key.as_str()) {
                body += s
            } else {
                body += &format!("<{p}mergeCell ref=\"{key}\"/>")
            }
        }
        body = wrap(&set(&tag, "count", ranges.len()), &body);
    }
    insert_worksheet_child_ordered(x, "mergeCells", &body)
}

pub(crate) fn apply_merge_edit(
    w: &mut WorkingParts,
    e: &MergeEdit,
    i: usize,
    force: bool,
) -> Result {
    let (id, r) = match *e {
        MergeEdit::Merge {
            sheet_id, range, ..
        }
        | MergeEdit::Unmerge { sheet_id, range } => (sheet_id, range),
    };
    if !r.is_valid() {
        return Err(XlsxError::InvalidAddress(range_text(r)));
    }
    let tabs = w.tabs()?;
    let t = &tabs[index(&tabs, id)?];
    let x = w.xml(&t.path)?;
    let d = t.parse(&x)?;
    let mut x = unlock(&x, &d, t, force, d.protection.format_cells)?;
    let mut ranges = d.view.merges.clone();
    if let MergeEdit::Merge {
        allow_data_loss, ..
    } = e
    {
        if r.is_single() || ranges.iter().any(|&m| intersects(m, r)) {
            return Err(error(format!("invalid merge {}", range_text(r))));
        }
        check_arrays(t, &d, r, false)?;
        check_locks(w, t, &d, r, force)?;
        let losing_coords: Vec<_> = d
            .cells
            .iter()
            .filter(|c| {
                contains(r, c.coord)
                    && c.coord != r.start
                    && (c.formula.is_some() || c.v.is_some() || c.inline.is_some())
            })
            .map(|c| c.coord)
            .collect();
        if !allow_data_loss && !losing_coords.is_empty() {
            return Err(XlsxError::MergeDataLoss {
                index: i,
                sheet: t.name.clone(),
                range: range_text(r),
                losing_coords,
            });
        }
        x = explicit(&x, &t.parse(&x)?, false, |c| contains(r, c.coord));
        let mut changes = vec![];
        for c in t.parse(&x)?.cells {
            if contains(r, c.coord) && c.coord != r.start {
                let mut tag = x[c.span.start..c.tag_end].to_string();
                for key in ["t", "cm", "vm"] {
                    tag = attribute(&tag, key, None)
                }
                changes.push((c.span.start..c.tag_end, tag));
                for span in [c.f_span, c.v_span, c.is_span].into_iter().flatten() {
                    changes.push((span, String::new()))
                }
            }
        }
        x = splice(&x, changes);
        ranges.push(r);
    } else {
        ranges.retain(|&m| !intersects(m, r))
    }
    w.put(&t.path, merges(&x, &ranges)?);
    Ok(())
}

pub(crate) fn apply_pane_edit(w: &mut WorkingParts, e: &PaneEdit) -> Result {
    let PaneEdit::Freeze {
        sheet_id,
        rows,
        cols,
    } = *e;
    let tabs = w.tabs()?;
    let t = &tabs[index(&tabs, sheet_id)?];
    let x = w.xml(&t.path)?;
    let ns = elements(&x)?;
    let p = prefix(ns[0].open(&x));
    let mut body = String::new();
    let c = CellCoord::new(rows.saturating_add(1), cols.saturating_add(1))
        .ok_or_else(|| error("pane outside grid"))?;
    let mut pane = String::new();
    if rows + cols > 0 {
        let active = match (rows, cols) {
            (0, _) => "topRight",
            (_, 0) => "bottomLeft",
            _ => "bottomRight",
        };
        let mut tag =
            format!("<{p}pane topLeftCell=\"{c}\" activePane=\"{active}\" state=\"frozen\"/>");
        if cols > 0 {
            tag = set(&tag, "xSplit", cols)
        }
        if rows > 0 {
            tag = set(&tag, "ySplit", rows)
        }
        body += &tag;
        if rows > 0 && cols > 0 {
            body += &format!("<{p}selection pane=\"topRight\"/><{p}selection pane=\"bottomLeft\"/>")
        }
        pane = format!(" pane=\"{active}\"");
    }
    body += &format!("<{p}selection{pane} activeCell=\"{c}\" sqref=\"{c}\"/>");
    let view = if let Some(n) = find(&ns, "sheetView") {
        let drops = ns
            .iter()
            .filter(|v| {
                v.start >= n.body
                    && v.end <= n.close
                    && v.depth == n.depth + 1
                    && matches!(v.name.as_str(), "pane" | "selection")
            })
            .map(|v| (v.start - n.body..v.end - n.body, String::new()))
            .collect();
        body += &splice(&x[n.body..n.close], drops);
        wrap(n.open(&x), &body)
    } else {
        format!("<{p}sheetView workbookViewId=\"0\">{body}</{p}sheetView>")
    };
    let updated = if find(&ns, "sheetViews").is_some() {
        upsert(
            &x,
            &ns,
            "sheetViews",
            "sheetView",
            &view,
            "sheetView extLst",
        )?
    } else {
        insert_worksheet_child_ordered(
            &x,
            "sheetViews",
            &format!("<{p}sheetViews>{view}</{p}sheetViews>"),
        )?
    };
    w.put(&t.path, updated);
    Ok(())
}

// Traverse only worksheet-owned objects. Media and other shared targets keep their links.
pub(crate) fn graph(w: &WorkingParts, path: &str, seen: &mut BTreeSet<String>) -> Result {
    if seen.insert(path.into()) {
        for r in w.rels(path)? {
            if matches!(
                reader::rel_kind(&r),
                Some(
                    "drawing"
                        | "chart"
                        | "table"
                        | "comments"
                        | "threadedComment"
                        | "vmlDrawing"
                        | "chartStyle"
                        | "chartColorStyle"
                        // The cache of a pivot table belongs to the workbook, and owns its records.
                        | "pivotTable"
                        | "pivotCacheRecords"
                )
            ) {
                graph(w, &resolve_rel_target(path, &r.target)?, seen)?;
            }
        }
    }
    Ok(())
}

fn shift_parts(w: &mut WorkingParts, tabs: &[Tab], k: &TransformKind) -> Result {
    let all = names(tabs);
    let mut seen = BTreeSet::new();
    let mut parts = vec![(BOOK.into(), String::new())];
    let dynamic = w.dynamic()?;
    for t in tabs {
        let mut paths = BTreeSet::new();
        graph(w, &t.path, &mut paths)?;
        for path in paths {
            if seen.insert(path.clone()) {
                parts.push((path, t.name.clone()))
            }
        }
    }
    if matches!(k, AxisInsert { .. } | AxisDelete { .. } | ShiftBlock { .. }) {
        parts.extend(pivot_sources(w, tabs)?);
    }
    for (path, sheet) in parts {
        // A cache goes with its last pivot table.
        if !w.has(&path) {
            continue;
        }
        let x = w.xml(&path)?;
        let mut y = x.clone();
        if matches!(
            k,
            AxisInsert { .. } | AxisDelete { .. } | ShiftBlock { .. } | MoveRange { .. }
        ) && x.contains("sheetData")
        {
            let d = reader::parse_sheet(&path, &x, &sheet, &dynamic)?;
            let target = match k {
                AxisInsert { target_sheet, .. }
                | AxisDelete { target_sheet, .. }
                | ShiftBlock { target_sheet, .. } => target_sheet == &sheet,
                MoveRange {
                    src_sheet,
                    dst_sheet,
                    ..
                } => src_sheet == &sheet || dst_sheet == &sheet,
                _ => false,
            };
            y = explicit(&x, &d, target, |c| {
                let f = c.formula.as_deref().unwrap_or_default();
                (target
                    && (matches!(k, MoveRange { .. })
                        || transform_range(CellRange::single(c.coord), k, &sheet)
                            != Some(CellRange::single(c.coord))))
                    || transform_formula(f, &sheet, &all, k) != f
            });
        }
        let mut refs = BTreeSet::new();
        let mut removed = vec![];
        y = rewrite_tracking(
            &y,
            &sheet,
            &all,
            k,
            &BTreeMap::new(),
            &mut refs,
            &mut removed,
        )?;
        if let Some(t) = tabs.iter().find(|t| t.path == path) {
            w.record_removed_validations(t.id, removed);
        }
        if !refs.is_empty() {
            w.shifted_refs.entry(path.clone()).or_default().extend(refs);
        }
        if y.is_empty() && !x.is_empty() {
            let t = tabs
                .iter()
                .find(|t| t.name == sheet)
                .ok_or_else(|| error(&path))?;
            let rel = w
                .rels(&t.path)?
                .into_iter()
                .find(|r| resolve_rel_target(&t.path, &r.target).is_ok_and(|p| p == path))
                .ok_or_else(|| error(&path))?;
            remove_table_part(w, &t.path, &path, &rel.id)?;
        } else if y != x {
            w.put(&path, y)
        }
    }
    Ok(())
}

/// Every pivot cache that reads a range of this workbook, once, with the sheet of that range.
fn pivot_sources(w: &WorkingParts, tabs: &[Tab]) -> Result<Vec<(String, String)>> {
    let mut parts = vec![];
    let mut caches = BTreeSet::new();
    let targets = |w: &WorkingParts, owner: &str, kind: &str| -> Result<Vec<String>> {
        let rels = w.rels(owner)?.into_iter();
        rels.filter(|r| reader::rel_kind(r) == Some(kind))
            .map(|r| Ok(resolve_rel_target(owner, &r.target)?))
            .collect()
    };
    for t in tabs {
        for path in targets(w, &t.path, "pivotTable")? {
            caches.extend(targets(w, &path, "pivotCacheDefinition")?);
        }
    }
    caches.extend(targets(w, BOOK, "pivotCacheDefinition")?);
    for path in caches {
        let x = w.xml(&path)?;
        let ns = elements(&x)?;
        let source = find(&ns, "worksheetSource").map(|n| n.open(&x));
        // A source with a relationship is in another workbook.
        let own = source.filter(|s| !s.contains(":id=") && attr(s, "ref").is_some());
        if let Some(sheet) = own.and_then(|s| attr(s, "sheet")) {
            parts.push((path, decode(sheet)));
        }
    }
    Ok(parts)
}

/// Removes a table part, its relationship and its `tablePart`.
pub(crate) fn remove_table_part(
    w: &mut WorkingParts,
    owner: &str,
    path: &str,
    rid: &str,
) -> Result {
    let xml = w.xml(owner)?;
    let nodes = elements(&xml)?;
    let mut listed = None;
    reader::walk(owner, &xml, |path, n| {
        if let Some(e) = n.tag.filter(|_| path == "/worksheet/tableParts/tablePart") {
            if reader::relationship_id(owner, e, n.resolver).is_ok_and(|id| id == rid) {
                listed = Some(n.span.start);
            }
        }
        Ok(())
    })?;
    if let Some(parent) = find(&nodes, "tableParts") {
        let items: Vec<_> = parent.children(&nodes, "tablePart").collect();
        let mut changes = vec![];
        for n in &items {
            if listed == Some(n.start) {
                changes.push((n.start..n.end, String::new()))
            }
        }
        if items.len() == changes.len() {
            changes = vec![(parent.start..parent.end, String::new())]
        } else {
            changes.push((
                parent.start..parent.body,
                set(parent.open(&xml), "count", items.len() - changes.len()),
            ))
        }
        w.put(owner, splice(&xml, changes));
    }
    remove_tree(w, owner, path, rid)
}

fn local(n: &Element) -> &str {
    match (n.uri.as_ref(), n.name.as_str()) {
        (MAIN | STRICT | reader::XDA, name) => name,
        (
            CHART | "http://purl.oclc.org/ooxml/drawingml/chart",
            "f" | "numCache" | "strCache" | "multiLvlStrCache",
        )
        | (
            XDR | "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing",
            "twoCellAnchor" | "oneCellAnchor" | "from" | "to" | "row" | "col",
        )
        | (VML, "shape")
        | (EXCEL, "Row" | "Column" | "Anchor")
        | (THREADED, "ThreadedComment" | "threadedComment")
        | (X14, "sparkline" | "conditionalFormatting" | "dataValidation")
        | (XM, "f" | "sqref") => &n.name,
        _ => "",
    }
}

fn rewrite(
    x: &str,
    sheet: &str,
    all: &[String],
    k: &TransformKind,
    tables: &BTreeMap<String, String>,
) -> Result<String> {
    rewrite_tracking(x, sheet, all, k, tables, &mut BTreeSet::new(), &mut vec![])
}

/// `removed` receives the 1-based position of each `dataValidation` left without a range.
fn rewrite_tracking(
    x: &str,
    sheet: &str,
    all: &[String],
    k: &TransformKind,
    tables: &BTreeMap<String, String>,
    shifted: &mut BTreeSet<String>,
    removed: &mut Vec<usize>,
) -> Result<String> {
    let ns = namespaced_elements(x)?;
    let axis = match k {
        AxisInsert {
            target_sheet,
            is_row,
            index,
            count,
        }
        | AxisDelete {
            target_sheet,
            is_row,
            index,
            count,
        } if same(sheet, target_sheet) => {
            Some((*is_row, *index, *count, matches!(k, AxisInsert { .. })))
        }
        _ => None,
    };
    let block = matches!(k, ShiftBlock { target_sheet, .. } if same(sheet, target_sheet));
    let inserts = match k {
        ShiftBlock { direction, .. } => direction.inserts(),
        _ => matches!(k, AxisInsert { .. }),
    };
    // How far the note of the current shape moves.
    let mut shift = (0, 0);
    let mut changes = vec![];
    let mut skip = 0;
    let mut cell = None;
    let mut filter = 0;
    let mut table = 0;
    let mut table_col = 0;
    let mut row_break = false;
    let mut collapsed = None;
    let mut selected = false;
    let mut anchor = "";
    let mut from = true;
    let mut movement = 0i64;
    let mut validations = 0;
    let chart = if ns.first().is_some_and(|n| n.name == "chartSpace") {
        charts::Node::root(x, &ns)?
            .child("chart")
            .and_then(|n| n.child("plotArea"))
    } else {
        None
    };
    let external: BTreeSet<_> = chart
        .into_iter()
        .flat_map(charts::Node::children)
        .flat_map(charts::Node::children)
        .filter(|s| s.e.name == "ser" && charts::external(*s).is_some())
        .map(|s| s.e.start)
        .collect();
    let mut cache = false;
    let mut internal = k.clone();
    if let MoveRange {
        same_sheet_internal_shift,
        ..
    } = &mut internal
    {
        *same_sheet_internal_shift = true
    }
    for n in &ns {
        if n.start < skip {
            continue;
        }
        let name = local(n);
        let sheet_node = matches!(n.uri.as_ref(), MAIN | STRICT);
        let open = n.open(x);
        let mut tag = open.to_string();
        let text = &x[n.body..n.close];
        let mut drop = false;
        if external.contains(&n.start) {
            skip = n.end;
            continue;
        }
        if name == "shape" {
            // Controls share Row, Column and Anchor with notes. Legacy minimal
            // shapes consist entirely of those direct Excel children.
            let inside = &ns[ns.partition_point(|m| m.start < n.body)
                ..ns.partition_point(|m| m.start < n.close)];
            let note = n
                .children(inside, "ClientData")
                .any(|d| d.uri == EXCEL && attr(d.open(x), "ObjectType") == Some("Note"));
            let minimal = inside.iter().all(|m| {
                m.depth == n.depth + 1
                    && m.uri == EXCEL
                    && matches!(m.name.as_str(), "Row" | "Column" | "Anchor" | "Visible")
            });
            if !note && !minimal {
                skip = n.end;
                continue;
            }
            if block {
                let index = |key: &str| {
                    let m = inside.iter().find(|m| m.uri == EXCEL && m.name == key)?;
                    x[m.body..m.close]
                        .trim()
                        .parse::<u32>()
                        .ok()?
                        .checked_add(1)
                };
                shift = (0, 0);
                if let (Some(row), Some(col)) = (index("Row"), index("Column")) {
                    let to = transform_range(CellRange::single(CellCoord { row, col }), k, sheet);
                    if let Some(CellRange { start: to, .. }) = to {
                        shift = (
                            i64::from(to.row) - i64::from(row),
                            i64::from(to.col) - i64::from(col),
                        );
                    }
                }
            }
        }
        if name == "c" {
            cell = attr(open, "r").and_then(CellCoord::from_a1)
        }
        let validation = name == "dataValidation" && sheet_node;
        validations += usize::from(validation);
        let origin = number(open, "localSheetId")
            .and_then(|i| all.get(i as usize))
            .map_or(sheet, String::as_str);
        let inside = matches!(k,MoveRange{src_sheet,src_range,..} if sheet==src_sheet&&cell.is_some_and(|c|contains(*src_range,c))&&name=="f"&&sheet_node);
        let formula = |s: &str| {
            formula_with_tables(s, origin, all, if inside { &internal } else { k }, tables)
        };
        match name {
            "f"
            | "formula"
            | "formula1"
            | "formula2"
            | "definedName"
            | "calculatedColumnFormula"
            | "totalsRowFormula"
                if !text.is_empty() && !text.contains('<') =>
            {
                let old = decode(text);
                let new = formula(&old);
                if let Some(area) = chart.filter(|_| new != old && !sheet_node) {
                    if charts::unsupported(area).is_some() {
                        return Err(error(
                            "cannot shift a reference in an unsupported or mixed chart",
                        ));
                    }
                    shifted.insert(new.clone());
                }
                // Preserve formatCode, extensions and point metadata for final sync.
                cache = new != old && !sheet_node && (chart.is_none() || new.contains("#REF!"));
                if new != old {
                    changes.push((n.body..n.close, xml_escape_text(&new).into_owned()))
                }
                if inside {
                    if let Some(r) = attr(open, "ref")
                        .and_then(CellRange::parse)
                        .and_then(|r| transform_range(r, k, sheet))
                    {
                        tag = set(open, "ref", range_text(r))
                    }
                }
            }
            "numCache" | "strCache" | "multiLvlStrCache" if cache => {
                drop = true;
                cache = false
            }
            "hyperlink" => {
                if let Some(loc) = attr(open, "location") {
                    let old = decode(loc);
                    let new = formula(&old);
                    if old != new {
                        tag = set(open, "location", new)
                    }
                }
            }
            _ => {}
        }
        let sq = |v: &str| transform_sqref(v, k, sheet);
        let mut keys: &[&str] = &[];
        if block {
            let moved =
                |s: &str, by: i64| s.trim().parse().map(|n: i64| (n + by).max(0).to_string());
            match name {
                "row" if sheet_node => tag = attribute(open, "spans", None),
                "f" | "table" | "autoFilter" | "sortState" | "sortCondition" | "mergeCell"
                | "hyperlink" | "comment" | "ThreadedComment" | "threadedComment" | "location"
                | "worksheetSource" => keys = &["ref"],
                "conditionalFormatting" | "dataValidation" if sheet_node => keys = &["sqref"],
                "sparkline" | "conditionalFormatting" | "dataValidation" => {
                    drop = (ns.iter())
                        .filter(|m| m.start >= n.body && m.end <= n.close && local(m) == "sqref")
                        .any(|m| sq(&x[m.body..m.close]).is_empty())
                }
                "sqref" => changes.push((n.body..n.close, sq(text))),
                "Row" | "Column" => {
                    let by = if name == "Row" { shift.0 } else { shift.1 };
                    if let Ok(v) = moved(text, by) {
                        changes.push((n.body..n.close, v))
                    }
                }
                "Anchor" => {
                    let mut fields: Vec<_> = text.split(',').map(|f| f.trim().to_owned()).collect();
                    for (j, by) in [(0, shift.1), (2, shift.0), (4, shift.1), (6, shift.0)] {
                        if let Some(v) = fields.get_mut(j) {
                            *v = moved(v, by).unwrap_or(v.clone())
                        }
                    }
                    changes.push((n.body..n.close, fields.join(", ")));
                }
                _ => {}
            }
        }
        if let Some((row, i, count, insert)) = axis {
            let span = |a, b| bounds(a, b, i, count, insert);
            let one = |a| span(a, a).map(|v| v.0);
            let zero = |a: u32| one(a.saturating_add(1)).unwrap_or(i) - 1;
            match name {
                "row" if sheet_node => {
                    if !row {
                        if let Some(raw) = attr(open, "spans") {
                            let ranges = raw
                                .split_whitespace()
                                .filter_map(|s| {
                                    let (a, b) = s.split_once(':')?;
                                    let (a, b) = span(a.parse().ok()?, b.parse().ok()?)?;
                                    Some(format!("{a}:{b}"))
                                })
                                .collect::<Vec<_>>()
                                .join(" ");
                            tag = attribute(open, "spans", (!ranges.is_empty()).then_some(&ranges));
                        }
                    }
                    if row {
                        if let Some(r) = number(open, "r").and_then(one) {
                            tag = set(&tag, "r", r)
                        } else {
                            drop = true
                        }
                    }
                }
                "col" if !row && sheet_node => {
                    if let Some((a, b)) = span(
                        number(open, "min").unwrap_or(1),
                        number(open, "max").unwrap_or(1),
                    )
                    .filter(|v| v.0 <= CellCoord::MAX_COL)
                    {
                        tag = set(&set(open, "min", a), "max", b.min(CellCoord::MAX_COL))
                    } else {
                        drop = true
                    }
                }
                "shape" | "sparkline" => {
                    let marker = if name == "sparkline" {
                        "sqref"
                    } else if row {
                        "Row"
                    } else {
                        "Column"
                    };
                    drop = ns
                        .iter()
                        .skip_while(|m| m.start < n.body)
                        .take_while(|m| m.end <= n.close)
                        .any(|m| {
                            if local(m) != marker {
                                return false;
                            }
                            let s = x[m.body..m.close].trim();
                            if marker == "sqref" {
                                sq(s).is_empty()
                            } else {
                                s.parse::<u32>()
                                    .is_ok_and(|a| one(a.saturating_add(1)).is_none())
                            }
                        });
                }
                "table" => {
                    table = attr(open, "ref")
                        .and_then(CellRange::parse)
                        .map_or(1, |r| r.start.col);
                    table_col = table;
                    keys = &["ref"];
                }
                "tableColumns" if !row => {
                    let cols: Vec<_> = n
                        .children(&ns, "tableColumn")
                        .filter(|m| m.uri == n.uri)
                        .collect();
                    let total = cols.len() as u32;
                    if let Some((lo, hi)) = span(table, table + total.saturating_sub(1)) {
                        tag = set(open, "count", hi - lo + 1);
                        if insert && i > table && i < table + total {
                            let pos = cols[(i - table) as usize].start;
                            let mut id = cols
                                .iter()
                                .filter_map(|v| number(v.open(x), "id"))
                                .max()
                                .unwrap_or(0);
                            let mut items = String::new();
                            for _ in 0..count {
                                loop {
                                    id = id.wrapping_add(1);
                                    let name = format!("Column{id}");
                                    if !cols.iter().any(|v| {
                                        attr(v.open(x), "name").is_some_and(|s| same(s, &name))
                                    }) {
                                        items += &format!(
                                            "<{}tableColumn id=\"{id}\" name=\"{name}\"/>",
                                            prefix(open)
                                        );
                                        break;
                                    }
                                }
                            }
                            changes.push((pos..pos, items));
                        }
                    }
                }
                "tableColumn" if !row => {
                    drop = one(table_col).is_none();
                    table_col += 1;
                }
                "autoFilter" => {
                    filter = attr(open, "ref")
                        .and_then(CellRange::parse)
                        .map_or(1, |r| r.start.col);
                    keys = &["ref"];
                }
                "filterColumn" if !row => {
                    let col = filter.saturating_add(number(open, "colId").unwrap_or(0));
                    if let Some(v) = one(col) {
                        tag = set(open, "colId", v - one(filter).unwrap_or(i))
                    } else {
                        drop = true
                    }
                }
                "c" => keys = &["r"],
                "f" | "dimension" | "sortState" | "sortCondition" | "mergeCell" | "hyperlink"
                | "comment" | "ThreadedComment" | "threadedComment" | "location"
                | "worksheetSource" => keys = &["ref"],
                "conditionalFormatting" | "dataValidation" => keys = &["sqref"],
                "selection" => {
                    if let Some(pane) = collapsed {
                        drop = selected;
                        selected = true;
                        tag = attribute(open, "pane", pane);
                    }
                    keys = &["activeCell", "sqref"];
                }
                // The splits of any other pane are distances, not rows and columns.
                "pane" if !matches!(attr(open, "state"), Some("frozen" | "frozenSplit")) => {
                    collapsed = None;
                    selected = false;
                }
                "sheetView" | "pane" => {
                    collapsed = None;
                    selected = false;
                    keys = &["topLeftCell"];
                    let key = if row { "ySplit" } else { "xSplit" };
                    let split = |tag: &str, key| {
                        let n = attr(tag, key).and_then(|s| s.parse::<f64>().ok());
                        n.map_or(0, |n| n as u32)
                    };
                    let s = split(open, key);
                    let v = zero(s);
                    if s > 0 && v != s {
                        tag = attribute(open, key, (v > 0).then(|| v.to_string()).as_deref());
                        let a = split(&tag, "xSplit");
                        let b = split(&tag, "ySplit");
                        if v == 0 {
                            collapsed = Some(match (a, b) {
                                (0, 0) => None,
                                (0, _) => Some("bottomLeft"),
                                _ => Some("topRight"),
                            })
                        }
                        if a == 0 && b == 0 {
                            drop = true
                        } else {
                            tag = set(
                                &tag,
                                "activePane",
                                match (a, b) {
                                    (0, _) => "bottomLeft",
                                    (_, 0) => "topRight",
                                    _ => "bottomRight",
                                },
                            )
                        }
                    }
                }
                "rowBreaks" | "colBreaks" => row_break = name == "rowBreaks",
                "brk" if row == row_break => {
                    if let Some(v) = number(open, "id").and_then(one) {
                        tag = set(open, "id", v)
                    } else {
                        drop = true
                    }
                }
                "brk" => {
                    let limit = if row {
                        CellCoord::MAX_ROW
                    } else {
                        CellCoord::MAX_COL
                    };
                    let lo = number(open, "min").unwrap_or(0);
                    let hi = number(open, "max").unwrap_or(limit - 1);
                    if (lo, hi) != (0, limit - 1) {
                        if let Some((a, b)) = span(lo.saturating_add(1), hi.saturating_add(1))
                            .filter(|v| v.0 <= limit)
                        {
                            tag = set(&set(open, "min", a - 1), "max", b.min(limit) - 1);
                        } else {
                            drop = true
                        }
                    }
                }
                "twoCellAnchor" | "oneCellAnchor" => {
                    anchor = attr(open, "editAs").unwrap_or("twoCell")
                }
                "from" | "to" => from = name == "from",
                "Row" | "Column" | "row" | "col" if !sheet_node => {
                    if row == matches!(name, "Row" | "row") && anchor != "absolute" {
                        if let Ok(a) = text.trim().parse() {
                            let mut v = i64::from(zero(a));
                            if from {
                                movement = v - i64::from(a)
                            } else if anchor == "oneCell" {
                                v = i64::from(a) + movement
                            }
                            changes.push((n.body..n.close, v.to_string()))
                        }
                    }
                }
                "Anchor" => {
                    let mut fields: Vec<_> = text.split(',').map(|f| f.trim().to_owned()).collect();
                    for j in if row { [2, 6] } else { [0, 4] } {
                        if let Some(v) = fields.get_mut(j) {
                            if let Ok(a) = v.parse() {
                                *v = zero(a).to_string()
                            }
                        }
                    }
                    changes.push((n.body..n.close, fields.join(", ")));
                }
                "sqref" => changes.push((n.body..n.close, sq(text))),
                _ => {}
            }
        }
        for key in keys {
            if let Some(raw) = attr(open, key) {
                let mut new = sq(raw);
                if new.is_empty()
                    && matches!(name, "selection" | "sheetView" | "pane" | "dimension")
                {
                    new = "A1".into()
                }
                if matches!(name, "table" | "location") && new.is_empty() {
                    if inserts {
                        return Err(XlsxError::InvalidAddress(raw.into()));
                    }
                    return Ok(String::new());
                }
                if new.is_empty() && name == "worksheetSource" {
                    continue;
                }
                if new.is_empty() || name == "mergeCell" && !new.contains(':') {
                    drop = true
                } else if raw != new {
                    tag = set(&tag, key, new)
                }
            }
        }
        if drop {
            if validation {
                removed.push(validations)
            }
            // What changed inside goes too.
            while changes.last().is_some_and(|(r, _)| r.start >= n.start) {
                changes.pop();
            }
            changes.push((n.start..n.end, String::new()));
            skip = n.end
        } else if tag != open {
            changes.push((n.start..n.body, tag))
        }
    }
    let y = splice(x, changes);
    if axis.is_none() && !block {
        return Ok(y);
    }
    let nodes = elements(&y)?;
    let mut changes = vec![];
    for n in &nodes {
        let child = match n.name.as_str() {
            "mergeCells" => "mergeCell",
            "rowBreaks" | "colBreaks" => "brk",
            "dataValidations" => "dataValidation",
            "hyperlinks" => "hyperlink",
            "cols" => "col",
            _ => continue,
        };
        let count = n.children(&nodes, child).count();
        if count == 0 {
            changes.push((n.start..n.end, String::new()))
        } else if !matches!(child, "hyperlink" | "col") {
            let mut tag = set(n.open(&y), "count", count);
            if child == "brk" {
                let manual = n
                    .children(&nodes, child)
                    .filter(|b| matches!(attr(b.open(&y), "man"), Some("1" | "true")))
                    .count();
                tag = set(&tag, "manualBreakCount", manual)
            }
            changes.push((n.start..n.body, tag))
        }
    }
    Ok(splice(&y, changes))
}

/// Forced edits drop `workbookProtection` and report it; otherwise a locked structure fails.
pub(crate) fn check_workbook_protection(
    w: &mut WorkingParts,
    book: &str,
    force: bool,
) -> Result<bool> {
    let x = w.xml(book)?;
    let ns = elements(&x)?;
    let Some(n) = find(&ns, "workbookProtection") else {
        return Ok(false);
    };
    if force {
        w.put(book, splice(&x, vec![(n.start..n.end, String::new())]));
        return Ok(true);
    }
    if matches!(attr(n.open(&x), "lockStructure"), Some("1" | "true" | "on")) {
        return Err(XlsxError::ProtectedWorkbook);
    }
    Ok(false)
}

pub(crate) fn apply_name_edit(
    w: &mut WorkingParts,
    e: &NameEdit,
    book: &str,
    force: bool,
) -> Result {
    let x = w.xml(book)?;
    let ns = elements(&x)?;
    let p = prefix(ns[0].open(&x));
    let (name, id) = match e {
        NameEdit::Set {
            name,
            local_sheet_id,
            ..
        }
        | NameEdit::Delete {
            name,
            local_sheet_id,
        } => (name, *local_sheet_id),
    };
    if id.is_some_and(|i| i as usize >= ns.iter().filter(|n| n.name == "sheet").count()) {
        return Err(error("invalid localSheetId"));
    }
    let old = ns.iter().find(|n| {
        n.name == "definedName"
            && number(n.open(&x), "localSheetId") == id
            && attr(n.open(&x), "name").is_some_and(|v| same(&decode(v), name))
    });
    let mut item = String::new();
    if let NameEdit::Set {
        formula, hidden, ..
    } = e
    {
        validate_xml10_str("definedName", name)?;
        validate_xml10_str(name, formula)?;
        let mut tag = old.map_or_else(|| format!("<{p}definedName>"), |n| n.open(&x).into());
        tag = set(&tag, "name", name);
        if let Some(i) = id {
            tag = set(&tag, "localSheetId", i)
        }
        tag = attribute(&tag, "hidden", hidden.then_some("1"));
        item = wrap(&tag, &xml_escape_text(formula));
    }
    if old.map_or(item.is_empty(), |n| x[n.start..n.end] == item) {
        return Ok(());
    }
    if check_workbook_protection(w, book, force)? {
        return apply_name_edit(w, e, book, false);
    }
    let y = if let Some(n) = old {
        splice(&x, vec![(n.start..n.end, item)])
    } else if let Some(n) = find(&ns, "definedNames") {
        let body = format!("{}{item}", &x[n.body..n.close]);
        splice(&x, vec![(n.start..n.end, wrap(n.open(&x), &body))])
    } else {
        upsert(&x,&ns,"workbook","definedNames",&format!("<{p}definedNames>{item}</{p}definedNames>"),"sheets functionGroups externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches smartTagPr smartTagTypes webPublishing fileRecoveryPr webPublishObjects extLst")?
    };
    w.put(book, y);
    Ok(())
}

pub(crate) fn override_type(w: &mut WorkingParts, path: &str, kind: &str) -> Result {
    if let Some(bytes) = opc::ensure_content_type_override(w.xml(CT)?.as_bytes(), path, kind)? {
        w.put(CT, bytes)
    }
    Ok(())
}

fn copy_tree(w: &mut WorkingParts, t: &Tab, new: &Tab) -> Result {
    let mut paths = BTreeSet::new();
    graph(w, &t.path, &mut paths)?;
    let mut mapping = BTreeMap::new();
    for path in paths {
        let mut dest = new.path.clone();
        if path != t.path {
            let (stem, ext) = path.rsplit_once('.').ok_or_else(|| error(&path))?;
            dest = (new.id..)
                .map(|i| format!("{stem}_copy{i}.{ext}"))
                .find(|s| !w.has(s))
                .unwrap();
        }
        mapping.insert(path, dest);
    }
    let ct = w.xml(CT)?;
    let overrides = elements(&ct)?;
    let rename = RenameSheet {
        old_name: t.name.clone(),
        new_name: new.name.clone(),
    };
    let mut used = BTreeSet::new();
    let mut taken = BTreeSet::new();
    let mut copies = BTreeMap::new();
    let mut tables = BTreeMap::new();
    for path in w
        .package
        .entry_names()
        .iter()
        .chain(w.parts.keys())
        .filter(|p| p.contains("/tables/") && p.ends_with(".xml") && w.has(p))
    {
        let table = w.xml(path)?;
        if let Some(n) = find(&elements(&table)?, "table") {
            let tag = n.open(&table);
            used.insert(number(tag, "id").unwrap_or(0));
            let name = decode(attr(tag, "displayName").unwrap_or_default()).to_lowercase();
            taken.insert(name.clone());
            if mapping.contains_key(path) {
                copies.insert(path.clone(), name);
            }
        }
    }
    let mut ids = BTreeMap::new();
    for (src, old) in copies {
        let id = (1..)
            .find(|i| !taken.contains(&format!("table{i}")) && used.insert(*i))
            .unwrap();
        ids.insert(src, id);
        tables.insert(old, format!("Table{id}"));
    }
    for (src, dst) in &mapping {
        let mut x = rewrite(&w.xml(src)?, &t.name, &[], &rename, &tables)?;
        if let (Some(n), Some(id)) = (find(&elements(&x)?, "table"), ids.get(src)) {
            let mut tag = set(n.open(&x), "id", id);
            for key in ["name", "displayName"] {
                tag = set(&tag, key, format!("Table{id}"))
            }
            x.replace_range(n.start..n.body, &tag);
        }
        if root_element(&x)?.name == "chartSpace" {
            w.refresh_charts.insert(dst.clone());
        }
        w.put(dst, x);
        for n in &overrides {
            let tag = n.open(&ct);
            if attr(tag, "PartName").is_some_and(|v| v.trim_start_matches('/') == src) {
                override_type(w, dst, attr(tag, "ContentType").unwrap_or_default())?;
            }
        }
        let rp = rels_path_for(src);
        if w.has(&rp) {
            let links = w.xml(&rp)?;
            let mut changes = vec![];
            for n in elements(&links)? {
                let tag = n.open(&links);
                if let Some(target) =
                    attr(tag, "Target").filter(|_| attr(tag, "TargetMode") != Some("External"))
                {
                    if let Some(path) = mapping.get(&resolve_rel_target(src, &decode(target))?) {
                        changes.push((n.start..n.body, set(tag, "Target", format!("/{path}"))))
                    }
                }
            }
            w.put(&rels_path_for(dst), splice(&links, changes))
        }
    }
    if let Some(thread) = review::related(w, &new.path, "threadedComment")? {
        let notes = review::related(w, &new.path, "comments")?;
        let xml = notes.as_ref().map(|p| w.xml(p)).transpose()?;
        let (threads, compat) =
            review::remap_duplicated_threaded_comments(&w.xml(&thread)?, xml.as_deref())?;
        w.put(&thread, threads);
        if let (Some(p), Some(x)) = (notes, compat) {
            w.put(&p, x);
        }
    }
    Ok(())
}

pub(crate) fn remove_tree(w: &mut WorkingParts, owner: &str, path: &str, rid: &str) -> Result {
    let mut owned = BTreeSet::new();
    graph(w, path, &mut owned)?;
    let rp = rels_path_for(owner);
    if let Some(bytes) = opc::remove_relationship_by_id(w.xml(&rp)?.as_bytes(), rid)? {
        w.put(&rp, bytes)
    }
    // Keep targets referenced by any other owner, including their dependants.
    let mut keep = BTreeSet::new();
    for source in rel_sources(w) {
        if !owned.contains(&source) {
            for r in w.rels(&source)? {
                let target = resolve_rel_target(&source, &r.target)?;
                if owned.contains(&target) {
                    graph(w, &target, &mut keep)?
                }
            }
        }
    }
    let mut caches = BTreeSet::new();
    for path in owned.difference(&keep) {
        for r in w.rels(path)? {
            if reader::rel_kind(&r) == Some("pivotCacheDefinition") {
                caches.insert(resolve_rel_target(path, &r.target)?);
            }
        }
        if let Some(ct) = opc::remove_content_type_override(w.xml(CT)?.as_bytes(), path)? {
            w.put(CT, ct)
        }
        let rp = rels_path_for(path);
        if w.has(&rp) {
            w.remove(&rp);
        }
        w.remove(path);
    }
    for path in caches {
        remove_unread_cache(w, &path)?;
    }
    Ok(())
}

/// The parts that have relationships.
fn rel_sources(w: &WorkingParts) -> BTreeSet<String> {
    let parts = w.package.entry_names().iter().chain(w.parts.keys());
    parts
        .filter(|p| p.ends_with(".rels") && w.has(p))
        .map(|p| {
            let source = p.trim_end_matches(".rels").replace("/_rels/", "/");
            source.trim_start_matches("_rels/").to_owned()
        })
        .collect()
}

/// Removes a pivot cache and its records from the workbook once no pivot table reads it.
fn remove_unread_cache(w: &mut WorkingParts, path: &str) -> Result {
    let mut rid = None;
    for source in rel_sources(w) {
        for r in w.rels(&source)? {
            // Slicers and timelines name their cache by its ID.
            if r.rel_type.ends_with("/slicerCache") || r.rel_type.ends_with("/timelineCache") {
                return Ok(());
            }
            if resolve_rel_target(&source, &r.target)? == path {
                if source != BOOK {
                    return Ok(());
                }
                rid = Some(r.id);
            }
        }
    }
    let Some(rid) = rid else { return Ok(()) };
    let x = w.xml(BOOK)?;
    let mut listed = None;
    reader::walk(BOOK, &x, |path, n| {
        if let Some(e) = n.tag.filter(|_| path == "/workbook/pivotCaches/pivotCache") {
            if reader::relationship_id(BOOK, e, n.resolver).is_ok_and(|id| id == rid) {
                listed = Some(n.span.start);
            }
        }
        Ok(())
    })?;
    let ns = elements(&x)?;
    if let Some(parent) = find(&ns, "pivotCaches") {
        let items: Vec<_> = parent.children(&ns, "pivotCache").collect();
        if let Some(own) = items.iter().find(|n| listed == Some(n.start)) {
            let n = if items.len() == 1 { parent } else { own };
            w.put(BOOK, splice(&x, vec![(n.start..n.end, String::new())]));
        }
    }
    remove_tree(w, BOOK, path, &rid)
}

fn tab_color(w: &mut WorkingParts, t: &Tab, color: &Option<StyleColor>) -> Result {
    let x = w.xml(&t.path)?;
    let ns = elements(&x)?;
    let p = prefix(ns[0].open(&x));
    let item = if let Some(c) = color {
        let v = match c {
            StyleColor::Auto => "auto=\"1\"".into(),
            StyleColor::Rgb(s) => format!("rgb=\"{}\"", xml_escape_attr(s)),
            StyleColor::Indexed(i) => format!("indexed=\"{i}\""),
            StyleColor::Theme { theme, tint } => format!(
                "theme=\"{theme}\"{}",
                tint.map_or(String::new(), |t| format!(" tint=\"{t}\""))
            ),
        };
        format!("<{p}tabColor {v}/>")
    } else {
        String::new()
    };
    let y = if find(&ns, "sheetPr").is_some() {
        upsert(
            &x,
            &ns,
            "sheetPr",
            "tabColor",
            &item,
            "tabColor outlinePr pageSetUpPr",
        )?
    } else {
        insert_worksheet_child_ordered(&x, "sheetPr", &format!("<{p}sheetPr>{item}</{p}sheetPr>"))?
    };
    w.put(&t.path, y);
    Ok(())
}

pub(crate) fn apply_sheet_edit(w: &mut WorkingParts, e: &SheetEdit, force: bool) -> Result {
    use SheetEdit::*;
    check_workbook_protection(w, BOOK, force)?;
    let old = w.tabs()?;
    let mut tabs = old.clone();
    let all = names(&tabs);
    let book = w.xml(BOOK)?;
    let ns = elements(&book)?;
    let p = prefix(ns[0].open(&book));
    let mut duplicate = None;
    match e {
        Add { name, sheet_id, .. }
        | Duplicate {
            new_name: name,
            sheet_id,
            ..
        } => {
            let id = sheet_id.unwrap_or_else(|| {
                tabs.iter()
                    .map(|t| t.id)
                    .max()
                    .unwrap_or(0)
                    .checked_add(1)
                    .unwrap_or_else(|| (1..).find(|i| !tabs.iter().any(|t| t.id == *i)).unwrap())
            });
            if id == 0 || tabs.iter().any(|t| t.id == id) {
                return Err(error("invalid or duplicate sheetId"));
            }
            let name = if name.is_empty() {
                (1..)
                    .map(|i| format!("Sheet{i}"))
                    .find(|s| !all.iter().any(|v| same(v, s)))
                    .unwrap()
            } else {
                name.clone()
            };
            validate_sheet_name(&name, &all, None)?;
            let rp = rels_path_for(BOOK);
            let links = w.xml(&rp)?;
            let rid = w.next_rel_id(BOOK)?;
            let strict = strict(&book);
            let rel = rel_uri(strict);
            let main = if strict { STRICT } else { MAIN };
            let path = (1..)
                .map(|i| format!("xl/worksheets/sheet{i}.xml"))
                .find(|s| !w.has(s))
                .unwrap();
            let xml = format!(
                "<{p}sheet name=\"{}\" sheetId=\"{id}\" xmlns:r=\"{rel}\" r:id=\"{rid}\"/>",
                xml_escape_attr(&name)
            );
            let tab = Tab {
                id,
                name,
                rid,
                path,
                xml,
                dynamic: old.first().map(|t| t.dynamic.clone()).unwrap_or_default(),
            };
            let pos = match *e {
                Duplicate {
                    source_sheet_id, ..
                } => {
                    let j = index(&old, source_sheet_id)?;
                    copy_tree(w, &old[j], &tab)?;
                    duplicate = Some((j, j + 1));
                    j + 1
                }
                _ => {
                    w.put(
                        &tab.path,
                        format!("<worksheet xmlns=\"{main}\"><sheetData/></worksheet>"),
                    );
                    override_type(
                        w,
                        &tab.path,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
                    )?;
                    if let Add {
                        after_sheet_id: Some(id),
                        ..
                    } = *e
                    {
                        index(&old, id)? + 1
                    } else {
                        tabs.len()
                    }
                }
            };
            let rel_target = match BOOK.rsplit_once('/') {
                Some((dir, _)) => tab
                    .path
                    .strip_prefix(&format!("{dir}/"))
                    .map_or_else(|| format!("/{}", tab.path), str::to_owned),
                None => tab.path.clone(),
            };
            w.put(
                &rp,
                opc::add_relationship(
                    links.as_bytes(),
                    &tab.rid,
                    &format!("{rel}/worksheet"),
                    &rel_target,
                )?,
            );
            tabs.insert(pos, tab);
        }
        _ => {
            let id = match *e {
                Rename { sheet_id, .. }
                | Reorder { sheet_id, .. }
                | SetTabColor { sheet_id, .. }
                | SetVisibility { sheet_id, .. }
                | Delete { sheet_id } => sheet_id,
                _ => unreachable!(),
            };
            let i = index(&tabs, id)?;
            let t = &old[i];
            match e {
                Rename { new_name, .. } => {
                    validate_sheet_name(new_name, &all, Some(&t.name))?;
                    shift_parts(
                        w,
                        &old,
                        &RenameSheet {
                            old_name: t.name.clone(),
                            new_name: new_name.clone(),
                        },
                    )?;
                    tabs[i].xml = set(&t.xml, "name", new_name);
                }
                Delete { .. } => {
                    tabs.remove(i);
                    if tabs.iter().any(Tab::visible) {
                        shift_parts(
                            w,
                            &old,
                            &DeleteSheet {
                                sheet_name: t.name.clone(),
                            },
                        )?;
                        remove_tree(w, BOOK, &t.path, &t.rid)?;
                    }
                }
                Reorder { to_index, .. } => {
                    if *to_index >= tabs.len() {
                        return Err(error("invalid tab index"));
                    }
                    let t = tabs.remove(i);
                    tabs.insert(*to_index, t)
                }
                SetVisibility { visibility, .. } => {
                    tabs[i].xml = attribute(
                        &t.xml,
                        "state",
                        match visibility {
                            SheetVisibility::Hidden => Some("hidden"),
                            SheetVisibility::VeryHidden => Some("veryHidden"),
                            _ => None,
                        },
                    )
                }
                SetTabColor { color, .. } => return tab_color(w, t, color),
                _ => unreachable!(),
            }
        }
    }
    let visible = tabs
        .iter()
        .position(Tab::visible)
        .ok_or_else(|| error("last visible sheet"))?;
    let remap = |i: usize| index(&tabs, old.get(i)?.id).ok();
    let x = w.xml(BOOK)?;
    let ns = elements(&x)?;
    let mut changes = vec![];
    let mut next = tabs.iter();
    let last = ns.iter().rfind(|v| v.name == "sheet").unwrap().start;
    for n in &ns {
        let tag = n.open(&x);
        match n.name.as_str() {
            "sheet" => {
                let mut item = next.next().map_or(String::new(), |t| t.xml.clone());
                if n.start == last {
                    for t in &mut next {
                        item += &t.xml
                    }
                }
                changes.push((n.start..n.end, item))
            }
            "workbookView" => {
                let mut v = tag.to_owned();
                for key in ["activeTab", "firstSheet"] {
                    let i = number(tag, key).unwrap_or(0) as usize;
                    v = set(
                        &v,
                        key,
                        remap(i).filter(|&j| tabs[j].visible()).unwrap_or(visible),
                    );
                }
                changes.push((n.start..n.body, v))
            }
            "definedName" => {
                if let Some(i) = number(tag, "localSheetId").map(|i| i as usize) {
                    let Some(j) = remap(i) else {
                        changes.push((n.start..n.end, String::new()));
                        continue;
                    };
                    changes.push((n.start..n.body, set(tag, "localSheetId", j)));
                    if let Some((_, dest)) = duplicate.filter(|(source, _)| *source == i) {
                        let k = RenameSheet {
                            old_name: old[i].name.clone(),
                            new_name: tabs[dest].name.clone(),
                        };
                        let f =
                            transform_formula(&decode(&x[n.body..n.close]), &old[i].name, &all, &k);
                        changes.push((
                            n.end..n.end,
                            wrap(&set(tag, "localSheetId", dest), &xml_escape_text(&f)),
                        ));
                    }
                }
            }
            _ => {}
        }
    }
    w.put(BOOK, splice(&x, changes));
    Ok(())
}

const REVIEW_PARTS: [&str; 3] = ["comments", "threadedComment", "vmlDrawing"];

/// Whether any note was removed.
pub(crate) fn clear_notes(w: &mut WorkingParts, owner: &str, r: CellRange) -> Result<bool> {
    let mut changed = false;
    for kind in REVIEW_PARTS {
        let Some(path) = review::related(w, owner, kind)? else {
            continue;
        };
        let x = w.xml(&path)?;
        let y = crate::sort_filter::clear_notes(&x, kind, r)?;
        if y == x {
            continue;
        }
        changed = true;
        let nodes = namespaced_elements(&y)?;
        let empty = !nodes.iter().any(|e| match kind {
            "comments" => e.name == "comment",
            "threadedComment" => matches!(e.name.as_str(), "threadedComment" | "ThreadedComment"),
            _ => {
                e.name == "shape"
                    || e.uri == VML
                        && e.depth == 1
                        && !matches!(e.name.as_str(), "shapetype" | "stroke" | "path")
            }
        });
        // Only collect declared comment parts. Some producers link generic
        // XML without a content type override, whose container must survive.
        if !empty
            || kind == "comments"
                && opc::remove_content_type_override(w.xml(CT)?.as_bytes(), &path)?.is_none()
        {
            w.put(&path, y);
            continue;
        }
        let rel = w
            .rels(owner)?
            .into_iter()
            .find(|r| resolve_rel_target(owner, &r.target).is_ok_and(|p| p == path))
            .ok_or_else(|| error(&path))?;
        remove_tree(w, owner, &path, &rel.id)?;
        if kind == "vmlDrawing" {
            let sheet = w.xml(owner)?;
            if let Some(n) = find(&elements(&sheet)?, "legacyDrawing") {
                w.put(owner, splice(&sheet, vec![(n.start..n.end, String::new())]));
            }
        }
    }
    Ok(changed)
}

// Carry inherited namespaces with transplanted subtrees, including extension
// prefixes used only by rich text, mentions or compatibility attributes.
fn inherited(x: &str, ns: &[Element], start: usize, mut tag: String) -> Result<String> {
    for parent in ns
        .iter()
        .rev()
        .filter(|n| n.start < start && start < n.close)
    {
        let mut rd = quick_xml::Reader::from_str(parent.open(x));
        if let quick_xml::events::Event::Start(e) =
            rd.read_event().map_err(|e| error(e.to_string()))?
        {
            for a in e.attributes().flatten() {
                let key = a.key.as_ref();
                if (key == "xmlns" || key.starts_with("xmlns:")) && attr(&tag, key).is_none() {
                    tag = attribute(&tag, key, Some(&a.value));
                }
            }
        }
    }
    Ok(tag)
}

fn move_shape(
    x: &str,
    ns: &[Element],
    n: &Element,
    coord: CellCoord,
    c: CellCoord,
    mut y: String,
) -> Result<(String, String, String)> {
    let mut tag = inherited(x, ns, n.start, n.open(x).into())?;
    let mut body = x[n.body..n.end].to_string();
    if n.depth == 0 {
        tag = inherited(
            x,
            ns,
            n.body,
            format!(r#"<v:shape xmlns:v="{VML}" xmlns:x="{EXCEL}">"#),
        )?;
        body = x[n.body..n.close].to_string();
    }
    if attr(&tag, "id").is_none_or(|id| y.contains(id)) {
        let id = (1025..)
            .map(|i| format!("_x0000_s{i}"))
            .find(|v| !y.contains(v))
            .unwrap();
        tag = set(&tag, "id", id);
    }
    let mut changes = vec![];
    for e in ns
        .iter()
        .filter(|e| e.start >= n.body && e.end <= n.close && e.uri == EXCEL)
    {
        let v = match local(e) {
            "Row" => (c.row - 1).to_string(),
            "Column" => (c.col - 1).to_string(),
            "Anchor" => x[e.body..e.close]
                .split(',')
                .enumerate()
                .map(|(i, v)| {
                    let delta = match i {
                        0 | 4 => i64::from(c.col) - i64::from(coord.col),
                        2 | 6 => i64::from(c.row) - i64::from(coord.row),
                        _ => return v.trim().into(),
                    };
                    (v.trim().parse::<i64>().unwrap_or_default() + delta)
                        .max(0)
                        .to_string()
                })
                .collect::<Vec<_>>()
                .join(", "),
            _ => continue,
        };
        changes.push((e.body - n.body..e.close - n.body, v));
    }
    body = splice(&body, changes);
    if n.depth == 0 {
        body = format!(r#"<x:ClientData ObjectType="Note">{body}</x:ClientData></v:shape>"#);
    }
    for ty in ns.iter().filter(|t| t.uri == VML && t.name == "shapetype") {
        if attr(ty.open(x), "id").is_some_and(|id| !y.contains(id)) {
            let def = inherited(x, ns, ty.start, ty.open(x).into())? + &x[ty.body..ty.end];
            y = splice(&y, vec![review::append(&y, &root_element(&y)?, def)]);
        }
    }

    Ok((y, tag, body))
}

fn move_author(
    x: &str,
    ns: &[Element],
    mut y: String,
    mut tag: String,
) -> Result<(String, String)> {
    let author = ns
        .iter()
        .filter(|e| local(e) == "author")
        .nth(number(&tag, "authorId").unwrap_or(0) as usize)
        .ok_or_else(|| error("missing note author"))?;
    let dst = elements(&y)?;
    let authors = find(&dst, "authors").ok_or_else(|| error("missing authors"))?;
    let existing: Vec<_> = authors.children(&dst, "author").collect();
    let id = existing
        .iter()
        .position(|e| y[e.body..e.close] == x[author.body..author.close])
        .unwrap_or(existing.len());
    if id == existing.len() {
        let item =
            inherited(x, ns, author.start, author.open(x).into())? + &x[author.body..author.end];
        y = splice(&y, vec![review::append(&y, authors, item)]);
    }
    tag = set(&tag, "authorId", id);

    Ok((y, tag))
}

fn move_review(
    w: &mut WorkingParts,
    a: &Tab,
    b: &Tab,
    r: CellRange,
    dest: CellRange,
    k: &TransformKind,
) -> Result {
    // Snapshot before clearing either end, since a cut can overlap its paste.
    let sheet = w.xml(&a.path)?;
    let links = review::read_links(&a.path, &sheet)?;
    let external = review::external_links(w, &a.path)?;
    let mut parts = vec![];
    for kind in REVIEW_PARTS {
        if let Some(path) = review::related(w, &a.path, kind)? {
            parts.push((kind, w.xml(&path)?));
        }
    }
    for (t, area) in [(a, r), (b, dest)] {
        clear_notes(w, &t.path, area)?;
        review::subtract_range_from_hyperlinks(w, &t.path, area)?;
    }
    let moved =
        |range| transform_range(range, k, &a.name).ok_or_else(|| error("invalid cut range"));
    let sns = elements(&sheet)?;
    for l in links.into_iter().filter(|l| intersects(l.info.range, r)) {
        let mut clip = l.info.range;
        clip.start.row = clip.start.row.max(r.start.row);
        clip.start.col = clip.start.col.max(r.start.col);
        clip.end.row = clip.end.row.min(r.end.row);
        clip.end.col = clip.end.col.min(r.end.col);
        let mut tag = set(
            &sheet[l.span.start..l.body],
            "ref",
            range_text(moved(clip)?),
        );
        if let Some(id) = l.info.rel_id {
            let url = external
                .get(&id)
                .ok_or_else(|| error("missing external link target"))?;
            let rid = review::add_rel(w, &b.path, "hyperlink", url)?;
            let mut rd = quick_xml::Reader::from_str(&tag);
            if let quick_xml::events::Event::Start(e) | quick_xml::events::Event::Empty(e) =
                rd.read_event().map_err(|e| error(e.to_string()))?
            {
                if let Some(key) = e
                    .attributes()
                    .flatten()
                    .find(|v| v.key.0.ends_with(":id") && v.value == id)
                    .map(|v| v.key.0.to_string())
                {
                    tag = set(&tag, &key, rid);
                }
            }
        }
        let raw = inherited(&sheet, &sns, l.span.start, tag)? + &sheet[l.body..l.span.end];
        let y = w.xml(&b.path)?;
        let p = prefix(root_element(&y)?.open(&y));
        w.put(
            &b.path,
            splice_container_child(&y, "hyperlinks", &format!("<{p}hyperlinks>"), &raw)?,
        );
    }
    for (kind, x) in parts {
        let ns = namespaced_elements(&x)?;
        let entries: Vec<_> = if kind == "vmlDrawing" {
            review::note_shapes(&x, &ns)
                .map(|v| (v.shape, v.coord))
                .collect()
        } else {
            ns.iter()
                .filter(|n| matches!(local(n), "comment" | "threadedComment" | "ThreadedComment"))
                .filter_map(|n| Some((n, CellCoord::from_a1(attr(n.open(&x), "ref")?)?)))
                .collect()
        };
        let mut path = review::related(w, &b.path, kind)?;
        for (n, coord) in entries.into_iter().filter(|(_, c)| contains(r, *c)) {
            let c = moved(CellRange::single(coord))?.start;
            if path.is_none() {
                path = Some(review::create_part(w, &b.path, kind)?);
            }
            let path = path.as_ref().unwrap();
            let mut y = w.xml(path)?;
            let (mut tag, body);
            let mut parent = None;
            if kind == "vmlDrawing" {
                (y, tag, body) = move_shape(&x, &ns, n, coord, c, y)?;
            } else {
                tag = inherited(&x, &ns, n.start, set(n.open(&x), "ref", c))?;
                body = x[n.body..n.end].to_string();
                if kind == "comments" {
                    parent = Some("commentList");
                    (y, tag) = move_author(&x, &ns, y, tag)?;
                }
            }
            let dst = namespaced_elements(&y)?;
            let container = match parent {
                Some(key) => find(&dst, key).ok_or_else(|| error(key))?,
                None => &dst[0],
            };
            w.put(
                path,
                splice(&y, vec![review::append(&y, container, tag + &body)]),
            );
        }
    }
    Ok(())
}

// Cut from a snapshot. A missing cell in the snapshot also clears its destination.
pub(crate) fn apply_move_range(
    w: &mut WorkingParts,
    src: u32,
    r: CellRange,
    dst: u32,
    to: CellCoord,
    force: bool,
) -> Result {
    let tabs = w.tabs()?;
    let a = &tabs[index(&tabs, src)?];
    let b = &tabs[index(&tabs, dst)?];
    let k = MoveRange {
        src_sheet: a.name.clone(),
        src_range: r,
        dst_sheet: b.name.clone(),
        dst_origin: to,
        same_sheet_internal_shift: false,
    };
    if !r.is_valid() || !to.is_valid() {
        return Err(error("invalid move bounds"));
    }
    let dest =
        transform_range(r, &k, &a.name).ok_or_else(|| XlsxError::InvalidAddress(to.to_a1()))?;
    let mut moved_merges = vec![];
    if src == dst && dest == r {
        return Ok(());
    }
    for (t, area) in [(a, r), (b, dest)] {
        let x = w.xml(&t.path)?;
        let d = t.parse(&x)?;
        check_arrays(t, &d, area, false)?;
        check_locks(w, t, &d, area, force)?;
        for &m in &d.view.merges {
            if t.id == src && contains(r, m.start) && contains(r, m.end) {
                if area == r {
                    moved_merges.push(transform_range(m, &k, &a.name).unwrap())
                }
            } else if intersects(m, area) {
                return Err(error(format!("move intersects merge {}", range_text(m))));
            }
        }
    }
    shift_parts(w, &tabs, &k)?;
    move_review(w, a, b, r, dest, &k)?;
    let source = w.xml(&a.path)?;
    let cells = moved_cells(&source, a, r, &k)?;
    for t in tabs.iter().filter(|t| t.id == src || t.id == dst) {
        let x = w.xml(&t.path)?;
        let d = t.parse(&x)?;
        let mut new_ranges = d.view.merges.clone();
        if t.id == src {
            new_ranges.retain(|m| !contains(r, m.start))
        }
        let none = BTreeMap::new();
        let mut placed = &none;
        if t.id == dst {
            new_ranges.extend_from_slice(&moved_merges);
            placed = &cells;
        }
        let cut = |c| t.id == src && contains(r, c) || t.id == dst && contains(dest, c);
        let mut y = place_cells(&x, &d, cut, placed, force)?;
        if !moved_merges.is_empty() {
            y = merges(&y, &new_ranges)?
        }
        w.put(&t.path, set_dimension(t, y, new_ranges)?);
    }
    Ok(())
}

/// The raw cells of `r` where `k` puts them, without those it deletes.
fn moved_cells(
    x: &str,
    t: &Tab,
    r: CellRange,
    k: &TransformKind,
) -> Result<BTreeMap<CellCoord, String>> {
    let mut cells = BTreeMap::new();
    for c in t.parse(x)?.cells {
        let to = transform_range(CellRange::single(c.coord), k, &t.name);
        if let Some(to) = to.filter(|_| contains(r, c.coord)) {
            let mut s = set(&x[c.span.start..c.tag_end], "r", to.start);
            s += &x[c.tag_end..c.span.end];
            cells.insert(to.start, s);
        }
    }
    Ok(cells)
}

/// Takes the cells out that `cut` selects and puts `cells` in. `force` drops the protection.
fn place_cells(
    x: &str,
    d: &ParsedSheet,
    cut: impl Fn(CellCoord) -> bool,
    cells: &BTreeMap<CellCoord, String>,
    force: bool,
) -> Result<String> {
    let ns = elements(x)?;
    let p = prefix(ns[0].open(x));
    let mut changes = vec![];
    let mut by_row = BTreeMap::<u32, BTreeMap<u32, usize>>::new();
    // Where the cells of a row end; an `extLst` can follow.
    let mut ends = BTreeMap::new();
    for c in &d.cells {
        ends.insert(c.coord.row, c.span.end);
        if cut(c.coord) {
            changes.push((c.span.clone(), String::new()))
        } else {
            by_row
                .entry(c.coord.row)
                .or_default()
                .insert(c.coord.col, c.span.start);
        }
    }
    let mut missing = BTreeMap::<u32, String>::new();
    let rows: BTreeMap<_, _> = ns
        .iter()
        .filter(|n| n.name == "row")
        .filter_map(|n| Some((number(n.open(x), "r")?, n)))
        .collect();
    for (c, s) in cells {
        if let Some(n) = rows.get(&c.row).filter(|n| !n.open(x).ends_with("/>")) {
            let pos = by_row
                .get(&c.row)
                .and_then(|v| v.range(c.col..).next())
                .map_or(ends.get(&c.row).copied().unwrap_or(n.body), |(_, p)| *p);
            changes.push((pos..pos, s.clone()))
        } else {
            *missing.entry(c.row).or_default() += s
        }
    }
    missing.retain(|i, s| {
        if let Some(n) = rows.get(i) {
            changes.push((n.start..n.end, wrap(n.open(x), s)));
            false
        } else {
            *s = format!("<{p}row r=\"{i}\">{s}</{p}row>");
            true
        }
    });
    if force {
        if let Some(span) = d.protection_span.clone() {
            changes.push((span, String::new()))
        }
    }
    add_rows(&splice(x, changes), missing)
}

/// Sets `dimension` to the cells and `merges` the sheet has now.
fn set_dimension(t: &Tab, mut y: String, merges: Vec<CellRange>) -> Result<String> {
    if let Some(n) = find(&elements(&y)?, "dimension") {
        let bounds = t
            .parse(&y)?
            .cells
            .iter()
            .map(|c| CellRange::single(c.coord))
            .chain(merges)
            .reduce(|a, b| {
                let mut r = CellRange::new(a.start, b.start);
                r.end = CellRange::new(a.end, b.end).end;
                r
            });
        y.replace_range(
            n.start..n.body,
            &set(n.open(&y), "ref", bounds.map_or("A1".into(), range_text)),
        );
    }
    Ok(y)
}

/// Every check runs before the first cell moves.
fn apply_shift_cells(
    w: &mut WorkingParts,
    id: u32,
    r: CellRange,
    direction: ShiftDirection,
    force: bool,
) -> Result {
    if !r.is_valid() {
        return Err(XlsxError::InvalidAddress(range_text(r)));
    }
    let tabs = w.tabs()?;
    let t = &tabs[index(&tabs, id)?];
    let x = w.xml(&t.path)?;
    let d = t.parse(&x)?;
    let insert = direction.inserts();
    // What a delete removes, and the cells from there to the edge of the sheet, which move.
    let mut band = r;
    let mut rest = r;
    let inner = if direction.vertical() {
        (band.end.row, rest.end.row) = (CellCoord::MAX_ROW, CellCoord::MAX_ROW);
        rest.start.row = r.end.row + 1;
        r.end.row < CellCoord::MAX_ROW
    } else {
        (band.end.col, rest.end.col) = (CellCoord::MAX_COL, CellCoord::MAX_COL);
        rest.start.col = r.end.col + 1;
        r.end.col < CellCoord::MAX_COL
    };
    let areas = match (insert, inner) {
        (true, _) => vec![band],
        (false, true) => vec![r, rest],
        (false, false) => vec![r],
    };
    let k = ShiftBlock {
        target_sheet: t.name.clone(),
        range: r,
        direction,
    };
    let leaves = |c| transform_range(CellRange::single(c), &k, &t.name).is_none();
    check_locks(w, t, &d, band, force)?;
    for c in d.cells_in(band) {
        if insert && crate::deps::filled(c) && leaves(c.coord) {
            return Err(XlsxError::InvalidAddress(c.coord.to_a1()));
        }
    }
    for &area in &areas {
        check_arrays(t, &d, area, false)?;
    }
    if insert {
        // What lies on cells that need not be stored.
        let links = review::read_links(&t.path, &x)?.into_iter();
        let mut laid: Vec<_> = links.map(|l| l.info.range).collect();
        laid.extend(d.cells.iter().filter_map(|c| match c.formula_kind {
            Some(
                FormulaKind::ArrayCse { ref_range }
                | FormulaKind::DynamicArray { ref_range, .. }
                | FormulaKind::DataTable { ref_range },
            ) => ref_range,
            _ => None,
        }));
        for kind in ["comments", "threadedComment"] {
            if let Some(path) = review::related(w, &t.path, kind)? {
                let y = w.xml(&path)?;
                let ns = namespaced_elements(&y)?;
                let notes = ns.iter().filter(|n| {
                    matches!(local(n), "comment" | "threadedComment" | "ThreadedComment")
                });
                laid.extend(notes.filter_map(|n| CellRange::parse(attr(n.open(&y), "ref")?)));
            }
        }
        for m in laid.into_iter().filter(|m| contains(band, m.end)) {
            if leaves(m.end) && transform_range(m, &k, &t.name) != Some(m) {
                return Err(XlsxError::InvalidAddress(m.end.to_a1()));
            }
        }
    }
    let mut whole: Vec<_> = d
        .view
        .merges
        .iter()
        .map(|&m| (m, "a merge", false))
        .collect();
    for f in &d.view.auto_filters {
        if !f.columns.is_empty() {
            whole.push((f.range, "an active filter", true))
        }
    }
    for rel in w.rels(&t.path)? {
        let kind = match reader::rel_kind(&rel) {
            Some("table") => "table",
            Some("pivotTable") => "location",
            _ => continue,
        };
        let y = w.xml(&resolve_rel_target(&t.path, &rel.target)?)?;
        let ns = elements(&y)?;
        let tag = find(&ns, kind).and_then(|n| attr(n.open(&y), "ref"));
        if let Some(range) = tag.and_then(CellRange::parse) {
            match kind {
                "table" => whole.push((range, "a table", find(&ns, "filterColumn").is_some())),
                _ => whole.push((range, "a pivot table", false)),
            }
        }
    }
    for (m, what, filtered) in whole {
        let inside = |a: &CellRange| contains(*a, m.start) && contains(*a, m.end);
        // The rows a filter hides do not move with its cells.
        let hides = filtered && direction.vertical() && !(!insert && inside(&r));
        if intersects(m, band) && (hides || !areas.iter().any(inside)) {
            return Err(error(format!(
                "cannot shift cells of {what} at {}",
                range_text(m)
            )));
        }
        if insert && contains(band, m.end) && leaves(m.end) {
            return Err(XlsxError::InvalidAddress(m.end.to_a1()));
        }
    }
    w.put(&t.path, unlock(&x, &d, t, force, false)?);
    if !insert {
        clear_notes(w, &t.path, r)?;
        review::subtract_range_from_hyperlinks(w, &t.path, r)?;
    }
    shift_parts(w, &tabs, &k)?;
    let x = w.xml(&t.path)?;
    let cells = moved_cells(&x, t, band, &k)?;
    let y = place_cells(&x, &t.parse(&x)?, |c| contains(band, c), &cells, false)?;
    let merges = t.parse(&y)?.view.merges;
    w.put(&t.path, set_dimension(t, y, merges)?);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use SheetEdit::*;
    const S: &str = "xl/worksheets/sheet1.xml";
    const S2: &str = "xl/worksheets/sheet2.xml";
    fn sheet(body: &str) -> String {
        format!("<worksheet xmlns=\"{MAIN}\">{body}</worksheet>")
    }
    fn range(s: &str) -> CellRange {
        CellRange::parse(s).unwrap()
    }
    fn apply(w: &mut WorkingParts, e: XlsxEdit) {
        w.apply(&e, 3, EditOptions::default()).unwrap()
    }
    fn tab(w: &mut WorkingParts, e: SheetEdit) {
        apply(w, XlsxEdit::Sheet(e))
    }
    fn add(w: &mut WorkingParts) {
        tab(
            w,
            Add {
                name: "".into(),
                after_sheet_id: None,
                sheet_id: Some(7),
            },
        );
        assert_eq!(names(&w.tabs().unwrap()), ["Sheet1", "Sheet2"]);
    }
    fn links(w: &mut WorkingParts, src: &str, items: &[(&str, &str)]) {
        let mut x=String::from("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
        for (i, (kind, target)) in items.iter().enumerate() {
            x += &format!(r#"<Relationship Id="rId{i}" Type="{REL}/{kind}" Target="{target}"/>"#)
        }
        w.put(&rels_path_for(src), x + "</Relationships>")
    }
    fn reopen(w: &WorkingParts) -> XlsxWorkbook {
        let mut patch = opc::PackagePatch::default();
        for (p, v) in &w.parts {
            match v {
                Some(b) if w.package.has_part(p) => patch.replace(p, b.clone()),
                Some(b) => patch.add(p, b.clone()),
                None => patch.remove(p),
            };
        }
        let bytes = w.package.save_patched_to_bytes(&patch).unwrap();
        reader::load_workbook(OpcPackage::from_bytes(bytes, Default::default()).unwrap()).unwrap()
    }

    #[test]
    fn worksheet_splices_preserve_siblings_and_namespace_scopes() {
        let before = sheet(
            r#"<sheetPr flag='1'/><sheetData/><conditionalFormatting sqref='A1'/><conditionalFormatting sqref='B2'/><printOptions/><extLst><ext uri='vendor'><conditionalFormatting sqref='C3'/></ext></extLst>"#,
        );
        let after = append_worksheet_child_ordered(
            &before,
            "conditionalFormatting",
            "<conditionalFormatting sqref='D4'/>",
        )
        .unwrap();
        assert_eq!(
            after,
            before.replace(
                "<printOptions",
                "<conditionalFormatting sqref='D4'/><printOptions"
            )
        );
        let after =
            splice_container_child(&before, "sheetPr", "<sheetPr>", "<pageSetUpPr/>").unwrap();
        assert_eq!(
            after,
            before.replace("flag='1'/>", "flag='1'><pageSetUpPr/></sheetPr>")
        );
        let after =
            splice_container_child(&before, "extLst", "<extLst>", "<ext uri='new'/>").unwrap();
        assert_eq!(
            after,
            before.replace("</extLst>", "<ext uri='new'/></extLst>")
        );
        let after = splice_container_child(
            &before,
            "hyperlinks",
            "<hyperlinks>",
            "<hyperlink ref='B5'/>",
        )
        .unwrap();
        assert_eq!(
            after,
            before.replace(
                "<printOptions",
                "<hyperlinks><hyperlink ref='B5'/></hyperlinks><printOptions"
            )
        );
        let before =
            sheet("<sheetData/><v:conditionalFormatting xmlns:v='urn:vendor'/><dataValidations/>");
        let after = append_worksheet_child_ordered(
            &before,
            "conditionalFormatting",
            "<conditionalFormatting/>",
        )
        .unwrap();
        assert_eq!(
            after,
            before.replace(
                "<dataValidations",
                "<conditionalFormatting/><dataValidations"
            )
        );
    }

    #[test]
    fn strict_and_transitional_relationships_use_the_root_namespace() {
        for (uri, rel) in [(MAIN, REL), (STRICT, STRICT_REL)] {
            let xml = format!(
                "\u{feff}<?xml version='1.0'?><s:worksheet xmlns:s='{uri}' xmlns:z='{STRICT}'/>"
            );
            let out = ensure_worksheet_rel_ns(&xml, strict(&xml));
            assert_eq!(out, xml.replace("/>", &format!(" xmlns:r=\"{rel}\"/>")));
            assert_eq!(out, ensure_worksheet_rel_ns(&out, strict(&out)));
        }
    }

    #[test]
    fn all_relationship_ids_are_reserved_but_only_internal_targets_are_traversed() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        let ms = "http://schemas.microsoft.com/office/2017/10/relationships";
        let links = format!(
            r#"<Relationships>
        <Relationship Id="rId1" Type="{REL}/comments" Target="../comments.xml"/>
        <Relationship Id="rId2" Type="{REL}/hyperlink" TargetMode="External" Target="https://example.org/?a=1&amp;b=2"/>
        <Relationship Id="rId3" Type="{ms}/threadedComment" Target="/xl/thread.xml"/>
        <Relationship Id="rId4" Type="{ms}/person" Target="../persons/person.xml"/>
        <Relationship Id="rId5" Type="urn:vendor/chart" Target="unrelated.xml"/>
        </Relationships>"#
        );
        w.put(&rels_path_for(S), format!("\u{feff}{links}"));
        let rels = w.all_rels(S).unwrap();
        assert_eq!(rels.len(), 5);
        assert_eq!(rels[1].target, "https://example.org/?a=1&b=2");
        assert_eq!(reader::rel_kind(&rels[2]), Some("threadedComment"));
        assert_eq!(reader::rel_kind(&rels[3]), Some("person"));
        assert_eq!(w.next_rel_id(S).unwrap(), "rId6");
        assert_eq!(w.rels(S).unwrap().len(), 4);
        let mut seen = BTreeSet::new();
        graph(&w, S, &mut seen).unwrap();
        assert_eq!(
            seen,
            BTreeSet::from([S.into(), "xl/comments.xml".into(), "xl/thread.xml".into()])
        );
    }

    #[test]
    fn chart_formulas_follow_uris_instead_of_prefixes() {
        let x = format!(
            r#"<plot xmlns:g="{CHART}" xmlns:c="urn:vendor"><g:f>A3</g:f><c:f>A3</c:f></plot>"#
        );
        let edit = AxisInsert {
            target_sheet: "S".into(),
            is_row: true,
            index: 2,
            count: 1,
        };
        assert_eq!(
            rewrite(&x, "S", &[], &edit, &BTreeMap::new()).unwrap(),
            x.replace("<g:f>A3", "<g:f>A4")
        );
    }

    #[test]
    fn insert_updates_all_linked_parts_and_preserves_unknown_siblings() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        add(&mut w);
        w.put(S,sheet(r#"<dimension ref="A1:C5"/><sheetData><row r="4"><c r="B4"><f>SUM($B$2:$B$5)</f></c></row></sheetData>
        <autoFilter ref="A1:C5"/><conditionalFormatting sqref="B2:B5"><cfRule><formula>B4&gt;0</formula></cfRule></conditionalFormatting>
        <dataValidations count="1"><dataValidation sqref="B4"><formula1>C4</formula1></dataValidation></dataValidations>
        <hyperlinks><hyperlink ref="C4" location="Sheet1!A5"/></hyperlinks><rowBreaks><brk id="4"/></rowBreaks>
        <extLst><ext><z:foo xmlns:z="urn:custom" ref="A4"/><x14:sparkline xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><xm:f>Sheet1!A4:A5</xm:f><xm:sqref>B4</xm:sqref></x14:sparkline></ext></extLst>"#));
        w.put(S2,sheet(r#"<sheetData><row><c><f>Sheet1!C4+A4</f></c></row></sheetData><sheetProtection sheet="1"/>"#));
        links(
            &mut w,
            S,
            &[
                ("comments", "../comments1.xml"),
                ("vmlDrawing", "../drawings/v.vml"),
                ("drawing", "../drawings/d.xml"),
            ],
        );
        links(&mut w, "xl/drawings/d.xml", &[("chart", "../charts/c.xml")]);
        w.put("xl/comments1.xml",format!(r#"<comments xmlns="{MAIN}"><commentList><comment ref="C4"/></commentList></comments>"#));
        w.put("xl/drawings/v.vml",r#"<xml xmlns:x="urn:schemas-microsoft-com:office:excel"><x:Row>3</x:Row><x:Column>2</x:Column><x:Anchor>2,0,3,0,5,0,7,0</x:Anchor></xml>"#);
        w.put("xl/drawings/d.xml",r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:row>2</xdr:row></xdr:from><xdr:to><xdr:row>6</xdr:row></xdr:to></xdr:twoCellAnchor></xdr:wsDr>"#);
        w.put(
            "xl/charts/c.xml",
            r#"<c:numRef xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:f>Sheet1!A2:A5</c:f><c:numCache/></c:numRef>"#,
        );
        apply(
            &mut w,
            XlsxEdit::Rows(AxisEdit::Insert {
                sheet_id: 1,
                at: 4,
                count: 2,
            }),
        );
        let x = w.xml(S).unwrap();
        for part in [
            "SUM($B$2:$B$7)",
            "A1:C7",
            "B2:B7",
            "B6&gt;0",
            "ref=\"C6\"",
            "Sheet1!A7",
            "<formula1>C6",
            "id=\"6\"",
            "<xm:sqref>B6",
            "Sheet1!A6:A7",
            "urn:custom\" ref=\"A4\"",
        ] {
            assert!(x.contains(part), "{part} in {x}")
        }
        assert!(w.xml(S2).unwrap().contains("Sheet1!C6+A4"));
        assert!(w.xml("xl/comments1.xml").unwrap().contains("C6"));
        assert!(w
            .xml("xl/drawings/v.vml")
            .unwrap()
            .contains("<x:Row>5</x:Row><x:Column>2</x:Column><x:Anchor>2, 0, 5, 0, 5, 0, 9, 0"));
        assert!(w.xml("xl/drawings/d.xml").unwrap().contains("<xdr:row>6"));
        let chart = w.xml("xl/charts/c.xml").unwrap();
        assert!(chart.contains("Sheet1!A2:A7") && !chart.contains("numCache"));
        assert!(reopen(&w).sheet_protection("Sheet2").unwrap().protected)
    }

    #[test]
    fn shared_master_deleted_and_merged_anchor_never_resurrected() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        w.put(S,sheet(r#"<sheetData><row r="2"><c r="A2"><f t="shared" si="2" ref="A2:A3">C2+$D$2</f></c><c r="B2"><v>99</v></c></row><row r="3"><c r="A3"><f t="shared" si="2"/></c></row></sheetData><mergeCells count="1"><mergeCell ref="B2:B3"/></mergeCells>"#));
        apply(
            &mut w,
            XlsxEdit::Rows(AxisEdit::Delete {
                sheet_id: 1,
                at: 2,
                count: 1,
            }),
        );
        let x = w.xml(S).unwrap();
        assert!(!x.contains("99") && !x.contains("mergeCell") && !x.contains("shared"));
        let wb = reopen(&w);
        let c = &wb.parsed[S].cells[0];
        assert_eq!(c.coord.to_a1(), "A2");
        assert_eq!(c.formula.as_deref(), Some("C2+#REF!"))
    }

    #[test]
    fn overflow_array_and_protection_checks_precede_writes() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        let insert = XlsxEdit::Columns(AxisEdit::Insert {
            sheet_id: 1,
            at: 2,
            count: 1,
        });
        for body in [
            r#"<sheetData><row><c r="XFD1"><v>1</v></c></row></sheetData>"#,
            r#"<sheetData/><mergeCells><mergeCell ref="XFC1:XFD1"/></mergeCells>"#,
            r#"<sheetData><row><c><f t="array" ref="A1:C1">B1:C1</f></c></row></sheetData>"#,
            r#"<sheetData/><sheetProtection sheet="1"/>"#,
        ] {
            w.put(S, sheet(body));
            let before = w.parts.clone();
            assert!(w.apply(&insert, 0, Default::default()).is_err());
            assert_eq!(before, w.parts)
        }
        w.apply(
            &insert,
            0,
            EditOptions {
                force_unprotect: true,
                ..Default::default()
            },
        )
        .unwrap();
        assert!(!w.xml(S).unwrap().contains("sheetProtection"));
    }

    #[test]
    fn resize_splits_and_coalesces_columns_and_creates_sparse_rows() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        let resize = |start, end, size| {
            XlsxEdit::Columns(AxisEdit::Resize {
                sheet_id: 1,
                start,
                end,
                size,
            })
        };
        apply(&mut w, resize(1, 5, 12.));
        apply(&mut w, resize(2, 3, 15.));
        let x = w.xml(S).unwrap();
        assert_eq!(x.matches("<col ").count(), 3);
        assert!(x.find("<cols>").unwrap() < x.find("<sheetData").unwrap());
        assert!(x.contains("customWidth=\"1\""));
        apply(&mut w, resize(2, 3, 12.));
        assert_eq!(w.xml(S).unwrap().matches("<col ").count(), 1);
        apply(
            &mut w,
            XlsxEdit::Rows(AxisEdit::Resize {
                sheet_id: 1,
                start: 8,
                end: 9,
                size: 20.,
            }),
        );
        apply(
            &mut w,
            XlsxEdit::Rows(AxisEdit::SetOutline {
                sheet_id: 1,
                start: 8,
                end: 8,
                level: 9,
            }),
        );
        let wb = reopen(&w);
        assert_eq!(wb.parsed[S].rows.len(), 2);
        assert_eq!(wb.parsed[S].view.row_outline[&8].0, 7);
        assert_eq!(wb.parsed[S].view.row_heights[&9], 20.)
    }

    #[test]
    fn empty_anchor_still_needs_consent() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        w.put(S,sheet(r#"<sheetData><row r="1"><c r="B1" s="1"><v>8</v></c><c r="C1"><f>1+1</f></c></row></sheetData>"#));
        let r = range("A1:B1");
        let merge = |allow_data_loss| {
            XlsxEdit::Merge(MergeEdit::Merge {
                sheet_id: 1,
                range: r,
                allow_data_loss,
            })
        };
        assert!(
            matches!(w.apply(&merge(false),9,Default::default()),Err(XlsxError::MergeDataLoss{index:9,losing_coords,..}) if losing_coords==[r.end])
        );
        apply(&mut w, merge(true));
        let x = w.xml(S).unwrap();
        assert!(x.contains("s=\"1\"") && !x.contains("<v>8") && x.contains("<f>1+1"));
        assert_eq!(reopen(&w).parsed[S].view.merges, [r]);
        assert!(w.apply(&merge(true), 0, Default::default()).is_err());
        apply(
            &mut w,
            XlsxEdit::Merge(MergeEdit::Unmerge {
                sheet_id: 1,
                range: range("B1:C2"),
            }),
        );
        assert!(!w.xml(S).unwrap().contains("mergeCells"))
    }

    #[test]
    fn linked_table_columns_and_filter_offsets_follow_grid() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        links(&mut w, S, &[("table", "../tables/t.xml")]);
        let path = "xl/tables/t.xml";
        w.put(path,format!(r#"<table xmlns="{MAIN}" id="1" displayName="Sales" ref="B1:D6"><autoFilter ref="B1:D6"><filterColumn colId="1"/></autoFilter><tableColumns count="3"><tableColumn id="1" name="A"/><tableColumn id="2" name="B"/><tableColumn id="3" name="C"/></tableColumns></table>"#));
        w.put(S,sheet(&format!(r#"<sheetData/><tableParts count="1" xmlns:r="{REL}"><tablePart r:id="rId0"/></tableParts>"#)));
        apply(
            &mut w,
            XlsxEdit::Columns(AxisEdit::Insert {
                sheet_id: 1,
                at: 3,
                count: 2,
            }),
        );
        let x = w.xml(path).unwrap();
        for part in [
            "B1:F6",
            "colId=\"3\"",
            "count=\"5\"",
            "name=\"Column4\"",
            "name=\"Column5\"",
        ] {
            assert!(x.contains(part), "{part} missing from {x}")
        }
        apply(
            &mut w,
            XlsxEdit::Columns(AxisEdit::Delete {
                sheet_id: 1,
                at: 5,
                count: 2,
            }),
        );
        let x = w.xml(path).unwrap();
        assert!(!x.contains("filterColumn"));
        assert!(x.contains("B1:D6") && x.contains("count=\"3\""));
        apply(
            &mut w,
            XlsxEdit::Columns(AxisEdit::Delete {
                sheet_id: 1,
                at: 2,
                count: 3,
            }),
        );
        assert!(!w.has(path));
        assert!(!w.xml(S).unwrap().contains("tableParts"));
        assert!(w.rels(S).unwrap().is_empty());
        reopen(&w);
    }

    #[test]
    fn delete_removes_note_shape_and_sparkline_and_height_reset_stays_sparse() {
        let x = sheet(
            r#"<sheetData><row r="3" ht="20" customHeight="1"/></sheetData><extLst><ext><x14:sparkline xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><xm:f>A3</xm:f><xm:sqref>B3</xm:sqref></x14:sparkline></ext></extLst>"#,
        );
        let y = resize_rows(&x, 1, 5, None).unwrap();
        assert_eq!(y.matches("<row ").count(), 1);
        assert!(!y.contains("ht=") && !y.contains("customHeight"));
        let del = AxisDelete {
            target_sheet: "S".into(),
            is_row: true,
            index: 3,
            count: 1,
        };
        let run = |xml: &str| rewrite(xml, "S", &[], &del, &BTreeMap::new()).unwrap();
        assert!(!run(&y).contains("sparkline"));
        let vml = r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape><x:Row>2</x:Row></v:shape><v:shape><x:Row>3</x:Row></v:shape></xml>"#;
        let v = run(vml);
        assert_eq!(v.matches("<v:shape>").count(), 1);
        assert!(v.contains("<x:Row>2</x:Row>"));
    }

    #[test]
    fn removing_last_split_drops_stale_selection_panes() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        apply(
            &mut w,
            XlsxEdit::Freeze(PaneEdit::Freeze {
                sheet_id: 1,
                rows: 2,
                cols: 2,
            }),
        );
        let del = AxisEdit::Delete {
            sheet_id: 1,
            at: 1,
            count: 2,
        };
        apply(&mut w, XlsxEdit::Columns(del.clone()));
        let x = w.xml(S).unwrap();
        assert_eq!(x.matches("<selection ").count(), 1);
        assert!(x.contains("pane=\"bottomLeft\""));
        apply(&mut w, XlsxEdit::Rows(del));
        assert!(!w.xml(S).unwrap().contains("pane"));
    }

    #[test]
    fn normalized_panes() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        for (rows, cols, corner, pane, n) in [
            (1, 0, "A2", "bottomLeft", 1),
            (0, 2, "C1", "topRight", 1),
            (2, 2, "C3", "bottomRight", 3),
            (0, 0, "A1", "", 1),
        ] {
            apply(
                &mut w,
                XlsxEdit::Freeze(PaneEdit::Freeze {
                    sheet_id: 1,
                    rows,
                    cols,
                }),
            );
            let x = w.xml(S).unwrap();
            assert_eq!(x.matches("<selection").count(), n);
            if pane.is_empty() {
                assert!(!x.contains("pane"))
            } else {
                assert!(x.contains(&format!("activePane=\"{pane}\"")));
                assert!(x.contains(&format!("topLeftCell=\"{corner}\"")));
                let f = reopen(&w).parsed[S].view.freeze.unwrap();
                assert_eq!((f.rows, f.cols), (rows, cols));
            }
        }
    }

    #[test]
    fn workbook_names_and_chart_indices_follow_real_tabs() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        let book = w
            .xml(BOOK)
            .unwrap()
            .replace(
                "<sheets>",
                r#"<sheets><sheet sheetId="9" name="Chart" r:id="rId3"/>"#,
            )
            .replace("activeTab=\"0\"", "activeTab=\"1\" firstSheet=\"1\"");
        w.put(BOOK, book);
        let rp = rels_path_for(BOOK);
        w.put(
            &rp,
            opc::add_relationship(
                w.xml(&rp).unwrap().as_bytes(),
                "rId3",
                &format!("{REL}/chartsheet"),
                "chartsheets/a.xml",
            )
            .unwrap(),
        );
        w.put(
            "xl/chartsheets/a.xml",
            format!(r#"<chartsheet xmlns="{MAIN}"/>"#),
        );
        let name = |id| {
            XlsxEdit::Name(NameEdit::Set {
                name: "Local".into(),
                formula: "Sheet1!$A$4".into(),
                local_sheet_id: Some(id),
                hidden: true,
            })
        };
        apply(&mut w, name(1));
        tab(
            &mut w,
            Reorder {
                sheet_id: 1,
                to_index: 0,
            },
        );
        let wb = reopen(&w);
        assert_eq!(wb.active_tab, 0);
        assert!(w.xml(BOOK).unwrap().contains("firstSheet=\"0\""));
        assert_eq!(wb.defined_names[0].local_sheet_id, Some(0));
        assert!(wb.defined_names[0].hidden);
        tab(
            &mut w,
            Duplicate {
                source_sheet_id: 1,
                new_name: "Sales".into(),
                sheet_id: None,
            },
        );
        let wb = reopen(&w);
        assert_eq!(wb.defined_names[1].formula, "Sales!$A$4");
        assert_eq!(wb.defined_names[1].local_sheet_id, Some(1));
        apply(
            &mut w,
            XlsxEdit::Name(NameEdit::Delete {
                name: "Local".into(),
                local_sheet_id: Some(0),
            }),
        );
        assert_eq!(reopen(&w).defined_names.len(), 1);
        tab(&mut w, Delete { sheet_id: 10 });
        assert!(reopen(&w).defined_names.is_empty())
    }

    #[test]
    fn sheet_crud_tracks_hidden_references_and_protection() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        let del = |sheet_id| XlsxEdit::Sheet(Delete { sheet_id });
        assert!(w.apply(&del(1), 0, Default::default()).is_err());
        add(&mut w);
        tab(
            &mut w,
            SetVisibility {
                sheet_id: 7,
                visibility: SheetVisibility::VeryHidden,
            },
        );
        assert!(w.apply(&del(1), 0, Default::default()).is_err());
        w.put(
            S2,
            sheet(r#"<sheetData><row><c><f>Sheet1!A1+[1]Sheet1!A1</f></c></row></sheetData>"#),
        );
        tab(
            &mut w,
            Rename {
                sheet_id: 1,
                new_name: "O'Brien".into(),
            },
        );
        assert!(w.xml(S2).unwrap().contains("'O''Brien'!A1+[1]Sheet1!A1"));
        tab(
            &mut w,
            SetVisibility {
                sheet_id: 7,
                visibility: SheetVisibility::Visible,
            },
        );
        tab(
            &mut w,
            SetTabColor {
                sheet_id: 7,
                color: Some(StyleColor::Rgb("FF0000FF".into())),
            },
        );
        apply(&mut w, del(1));
        assert!(!w.has(S));
        assert!(!w.xml(CT).unwrap().contains(S));
        let wb = reopen(&w);
        assert_eq!(
            wb.parsed[S2].cells[0].formula.as_deref(),
            Some("#REF!+[1]Sheet1!A1")
        );
        assert!(wb.parsed[S2].view.tab_color.is_some());
        w.put(
            BOOK,
            w.xml(BOOK).unwrap().replace(
                "<bookViews>",
                "<workbookProtection lockStructure=\"1\"/><bookViews>",
            ),
        );
        assert!(matches!(
            w.apply(&del(7), 0, Default::default()),
            Err(XlsxError::ProtectedWorkbook)
        ));
    }

    #[test]
    fn duplicate_owns_private_parts_and_media_stays_shared() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        links(
            &mut w,
            S,
            &[
                ("table", "../tables/t.xml"),
                ("drawing", "../drawings/d.xml"),
                ("comments", "../comments1.xml"),
            ],
        );
        links(
            &mut w,
            "xl/drawings/d.xml",
            &[("image", "../media/image.png")],
        );
        w.put(
            "xl/tables/t.xml",
            format!(
                r#"<table xmlns="{MAIN}" id="1" name="Sales" displayName="Sales" ref="A1:C6"/>"#
            ),
        );
        override_type(
            &mut w,
            "xl/tables/t.xml",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
        )
        .unwrap();
        w.put("xl/drawings/d.xml", "<drawing/>");
        w.put("xl/comments1.xml", "<comments/>");
        w.put("xl/media/image.png", vec![1, 2, 3]);
        w.put(
            S,
            sheet(r#"<sheetData><row><c><f>SUM(Sales[Q1])+"Sales[Q1]"</f></c></row></sheetData>"#),
        );
        tab(
            &mut w,
            Duplicate {
                source_sheet_id: 1,
                new_name: "Copy".into(),
                sheet_id: Some(2),
            },
        );
        assert!(w
            .xml(S2)
            .unwrap()
            .contains(r#"SUM(Table2[Q1])+"Sales[Q1]""#));
        let rels = w.rels(S2).unwrap();
        assert_eq!(rels.len(), 3);
        let table = resolve_rel_target(S2, &rels[0].target).unwrap();
        assert_ne!(table, "xl/tables/t.xml");
        assert!(w.xml(&table).unwrap().contains("displayName=\"Table2\""));
        assert!(w.xml(CT).unwrap().contains(&table));
        let drawing = resolve_rel_target(S2, &rels[1].target).unwrap();
        assert_eq!(w.rels(&drawing).unwrap()[0].target, "../media/image.png");
        tab(&mut w, Delete { sheet_id: 1 });
        assert!(w.has("xl/media/image.png") && w.has(&drawing) && w.has(&table));
        assert!(
            !w.has("xl/comments1.xml") && !w.has("xl/tables/t.xml") && !w.has(&rels_path_for(S))
        );
        assert_eq!(reopen(&w).total_tabs, 1)
    }

    #[test]
    fn cut_and_merge_check_locked_cells_before_data_loss() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        add(&mut w);
        w.put(S,sheet(r#"<sheetData><row><c r="B1"><v>1</v></c></row></sheetData><sheetProtection sheet="1" formatCells="0"/>"#));
        let before = w.parts.clone();
        for edit in [
            XlsxEdit::Merge(MergeEdit::Merge {
                sheet_id: 1,
                range: range("A1:B1"),
                allow_data_loss: true,
            }),
            XlsxEdit::MoveRange {
                src_sheet_id: 7,
                src_range: range("A1"),
                dst_sheet_id: 1,
                dst_origin: range("B1").start,
            },
            XlsxEdit::MoveRange {
                src_sheet_id: 1,
                src_range: range("B1"),
                dst_sheet_id: 7,
                dst_origin: range("A1").start,
            },
        ] {
            assert!(matches!(
                w.apply(&edit, 0, Default::default()),
                Err(XlsxError::ProtectedSheet { .. })
            ));
            assert_eq!(before, w.parts);
        }
    }

    #[test]
    fn overlapping_cut_and_cross_sheet_cut_update_dependents() {
        let pkg = reader::create_blank_package().unwrap();
        let mut w = WorkingParts::new(&pkg);
        add(&mut w);
        tab(
            &mut w,
            SetVisibility {
                sheet_id: 7,
                visibility: SheetVisibility::Hidden,
            },
        );
        w.put(S,sheet(r#"<dimension ref="A1:D1"/><sheetData><row r="1"><c r="A1" s="0"><v>10</v></c><c r="B1"><f>$A$1+D1</f></c><c r="C1"><v>22</v></c><c r="D1"><f>A1</f></c></row></sheetData>"#));
        w.put(
            S2,
            sheet(r#"<sheetData><row><c><f>Sheet1!A1:B1</f></c></row></sheetData>"#),
        );
        let cut = |s, dst_sheet_id, d: &str| XlsxEdit::MoveRange {
            src_sheet_id: 1,
            src_range: range(s),
            dst_sheet_id,
            dst_origin: range(d).start,
        };
        apply(&mut w, cut("A1:B1", 1, "B1"));
        let wb = reopen(&w);
        let cells = &wb.parsed[S].cells;
        assert_eq!(cells.len(), 3);
        assert_eq!(cells[0].coord.to_a1(), "B1");
        assert_eq!(cells[0].s, Some(0));
        assert_eq!(cells[0].v.as_deref(), Some("10"));
        assert_eq!(cells[1].formula.as_deref(), Some("$B$1+D1"));
        assert_eq!(cells[2].formula.as_deref(), Some("B1"));
        assert_eq!(
            wb.parsed[S2].cells[0].formula.as_deref(),
            Some("Sheet1!B1:C1")
        );
        apply(&mut w, cut("B1:C1", 7, "A3"));
        let wb = reopen(&w);
        assert_eq!(wb.parsed[S].cells[0].formula.as_deref(), Some("Sheet2!A3"));
        assert_eq!(
            wb.parsed[S2].cells[2].formula.as_deref(),
            Some("$A$3+Sheet1!D1")
        );
    }
}
