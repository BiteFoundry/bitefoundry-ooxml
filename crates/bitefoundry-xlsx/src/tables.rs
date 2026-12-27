//! Worksheet tables: listing them, and adding, changing, resizing and deleting them together
//! with their cells and every formula that names them.
use crate::coords::{contains, format_sheet_prefix, range_text, same, scan, Token};
use crate::deps::{filled, Spec};
use crate::reader::{self, attr, number, ParsedSheet, MAIN, STRICT};
use crate::sort_filter::{self, intersects, HiddenRowReasons};
use crate::struct_edit::{self, WorkingParts};
use crate::types::*;
use crate::xml_util::{
    self as xml, attribute, elements, escape_xstring, namespaced_elements, prefix, splice,
    unescape_xstring, validate_xml10_str, xml_escape_attr, xml_escape_text,
};
use crate::{review, XlsxWorkbook};
use bitefoundry_opc::resolve_rel_target;
use quick_xml::events::BytesStart;
use std::collections::{BTreeMap, BTreeSet};

type Result<T = (), E = XlsxError> = std::result::Result<T, E>;
const TABLE_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

fn error(s: impl Into<String>) -> XlsxError {
    XlsxError::UnsupportedStructuralOp(s.into())
}

impl XlsxWorkbook {
    /// Every table in the workbook, in tab order.
    pub fn tables(&self) -> Vec<TableInfo> {
        let sheets = self.info.sheets.iter();
        let tables = sheets.flat_map(|s| &self.parsed[&s.part_path].tables);
        tables.cloned().collect()
    }
}

/// Reads one element of a table part into `table`. The caller adds the sheet.
pub(crate) fn read(
    part: &str,
    path: &str,
    e: &BytesStart,
    table: &mut Option<TableInfo>,
) -> Result {
    match (path, table) {
        ("/table", table) => {
            let range = attr(part, e, "ref")?.as_deref().and_then(CellRange::parse);
            let name = attr(part, e, "displayName")?.or(attr(part, e, "name")?);
            if let Some(range) = range {
                *table = Some(TableInfo {
                    sheet_id: 0,
                    sheet: String::new(),
                    rel_id: String::new(),
                    id: number(part, e, "id")?.unwrap_or(0),
                    name: name.unwrap_or_default(),
                    range,
                    columns: vec![],
                    header_rows: number(part, e, "headerRowCount")?.unwrap_or(1),
                    totals_rows: number(part, e, "totalsRowCount")?.unwrap_or(0),
                    auto_filter: false,
                    style: None,
                });
            }
        }
        ("/table/autoFilter", Some(t)) => t.auto_filter = true,
        ("/table/tableStyleInfo", Some(t)) => t.style = attr(part, e, "name")?,
        ("/table/tableColumns/tableColumn", Some(t)) => t.columns.push(TableColumnInfo {
            id: number(part, e, "id")?.unwrap_or(t.columns.len() as u32 + 1),
            name: unescape_xstring(&attr(part, e, "name")?.unwrap_or_default()),
            totals_function: attr(part, e, "totalsRowFunction")?,
        }),
        _ => {}
    }
    Ok(())
}

pub(crate) fn find<'a>(wb: &'a XlsxWorkbook, name: &str) -> Result<&'a TableInfo> {
    let mut tables = wb.parsed.values().flat_map(|d| &d.tables);
    tables
        .find(|t| same(&t.name, name))
        .ok_or_else(|| error(format!("table {name:?} not found")))
}

fn sheet(wb: &XlsxWorkbook, id: u32) -> Result<(&SheetInfo, &ParsedSheet)> {
    let s = wb.info.sheets.iter().find(|s| s.sheet_id == id);
    let s = s.ok_or_else(|| XlsxError::SheetNotFound(id.to_string()))?;
    Ok((s, &wb.parsed[&s.part_path]))
}

/// Clears the filter of a table that is about to lose it, which shows its rows again. A table
/// that shrinks only shows the rows it leaves behind.
pub(crate) fn release_filter(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &TableEdit,
    reasons: &mut BTreeMap<u32, HiddenRowReasons>,
    opts: EditOptions,
) -> Result<Option<XlsxWorkbook>> {
    let name = match edit {
        TableEdit::Update {
            name,
            has_header,
            auto_filter,
            ..
        } if *has_header == Some(false) || *auto_filter == Some(false) => name,
        TableEdit::Delete { name } => name,
        TableEdit::Resize { name, range } => {
            let t = find(wb, name)?;
            let reasons = sort_filter::snapshot(w, wb, t.sheet_id, reasons)?;
            if !sort_filter::show_released(w, wb, t, *range, reasons, opts)? {
                return Ok(None);
            }
            return reader::reload_working(wb, w, &w.dirty, w.sst_items_changed).map(Some);
        }
        _ => return Ok(None),
    };
    let t = find(wb, name)?;
    let owner = FilterOwner::Table {
        rel_id: t.rel_id.clone(),
    };
    let filters = &sheet(wb, t.sheet_id)?.1.view.auto_filters;
    if !(filters.iter()).any(|f| f.owner == owner && !f.columns.is_empty()) {
        return Ok(None);
    }
    let clear = FilterEdit::ClearAllColumns {
        sheet_id: t.sheet_id,
        owner,
    };
    let reasons = sort_filter::snapshot(w, wb, t.sheet_id, reasons)?;
    sort_filter::apply_filter_edit(w, wb, &clear, reasons, opts)?;
    reader::reload_working(wb, w, &w.dirty, w.sst_items_changed).map(Some)
}

/// `totalsRowFunction` and the `SUBTOTAL` code Excel writes for it.
fn function(f: TotalsFunction) -> (&'static str, u32) {
    match f {
        TotalsFunction::Sum => ("sum", 109),
        TotalsFunction::Average => ("average", 101),
        TotalsFunction::Count => ("count", 103),
        TotalsFunction::Min => ("min", 105),
        TotalsFunction::Max => ("max", 104),
    }
}

/// A `tableColumn`, keeping what this module does not change.
#[derive(Clone, Default)]
struct Column {
    name: String,
    /// The opening tag.
    tag: String,
    calculated: String,
    totals: String,
    rest: String,
}

impl Column {
    fn new(p: &str, id: u32, name: String) -> Self {
        Self {
            name,
            tag: format!(r#"<{p}tableColumn id="{id}" name=""/>"#),
            ..Self::default()
        }
    }

    fn function(&self) -> Option<&str> {
        xml::attr(&self.tag, "totalsRowFunction")
    }

    /// Whether `formula` is what the totals function of this column puts in its cell.
    fn generates(&self, table: &str, formula: &str) -> bool {
        let code = match self.function() {
            Some("average") => 101,
            Some("countNums") => 102,
            Some("count") => 103,
            Some("max") => 104,
            Some("min") => 105,
            Some("stdDev") => 107,
            Some("sum") => 109,
            Some("var") => 110,
            Some("custom") => {
                let text = self.totals.split_once('>').map_or("", |(_, s)| s);
                let text = text.rsplit_once("</").map_or("", |(s, _)| s);
                let text = quick_xml::escape::unescape(text).unwrap_or_default();
                return !text.is_empty() && same_formula(&text, formula);
            }
            _ => return false,
        };
        same_formula(&totals_formula(table, &self.name, code), formula)
    }

    /// Stores what the totals cell shows: a function, a custom formula, or a label.
    fn set_totals(&mut self, function: Option<&str>, formula: Option<&str>, label: Option<&str>) {
        let p = prefix(&self.tag).to_owned();
        self.tag = attribute(&self.tag, "totalsRowFunction", function);
        let label = label.map(attr_text);
        self.tag = attribute(&self.tag, "totalsRowLabel", label.as_deref());
        self.totals = formula.map_or_else(String::new, |f| {
            format!(
                "<{p}totalsRowFormula>{}</{p}totalsRowFormula>",
                xml_escape_text(f)
            )
        });
    }

    fn xml(&self) -> String {
        let tag = attribute(&self.tag, "name", Some(&attr_text(&self.name)));
        let body = format!("{}{}{}", self.calculated, self.totals, self.rest);
        if body.is_empty() && tag.ends_with("/>") {
            return tag;
        }
        let p = prefix(&tag).to_owned();
        let tag = tag.trim_end_matches('>').trim_end_matches('/');
        format!("{tag}>{body}</{p}tableColumn>")
    }
}

fn attr_text(s: &str) -> String {
    xml_escape_attr(&escape_xstring(s).replace('\n', "_x000a_"))
}

struct Table {
    name: String,
    range: CellRange,
    header: bool,
    totals: bool,
    auto_filter: bool,
    style: Option<String>,
    columns: Vec<Column>,
}

impl Table {
    fn check(&self, wb: &XlsxWorkbook, id: u32, own: Option<&str>) -> Result {
        let (s, d) = sheet(wb, id)?;
        let r = self.range;
        if !r.is_valid() {
            return Err(XlsxError::InvalidAddress(range_text(r)));
        }
        if r.end.row - r.start.row < u32::from(self.header) + u32::from(self.totals) {
            return Err(error(format!(
                "table range {} has no data row",
                range_text(r)
            )));
        }
        for t in &d.tables {
            if intersects(t.range, r) && !own.is_some_and(|n| same(n, &t.name)) {
                let at = range_text(t.range);
                return Err(error(format!(
                    "the range overlaps table {} at {at}",
                    t.name
                )));
            }
        }
        if let Some(&m) = d.view.merges.iter().find(|&&m| intersects(m, r)) {
            return Err(error(format!("unmerge {} first", range_text(m))));
        }
        let sheet_filter = |f: &&AutoFilterMeta| f.owner == FilterOwner::Worksheet;
        if let Some(f) =
            (d.view.auto_filters.iter()).find(|f| sheet_filter(f) && intersects(f.range, r))
        {
            return Err(error(format!(
                "turn off the AutoFilter of sheet {} at {} first",
                s.name,
                range_text(f.range)
            )));
        }
        Ok(())
    }

    /// Writes the state into the part, keeping its other attributes and elements.
    /// `moved` is how many columns the first one moved to the right.
    fn write(&self, x: &str, moved: i64) -> Result<String> {
        let ns = elements(x)?;
        let root = ns.first().filter(|n| n.name == "table");
        let root = root.ok_or_else(|| error("invalid table part"))?;
        let p = prefix(root.open(x));
        let mut tag = root.open(x).to_owned();
        for key in ["name", "displayName"] {
            tag = attribute(&tag, key, Some(&self.name));
        }
        tag = attribute(&tag, "ref", Some(&range_text(self.range)));
        tag = attribute(&tag, "headerRowCount", (!self.header).then_some("0"));
        tag = attribute(&tag, "totalsRowCount", self.totals.then_some("1"));
        tag = attribute(&tag, "totalsRowShown", (!self.totals).then_some("0"));
        let mut changes = vec![(root.start..root.body, tag)];
        let mut filter = self.range;
        filter.end.row -= u32::from(self.totals);
        match root.children(&ns, "autoFilter").next() {
            Some(n) if !self.auto_filter => changes.push((n.start..n.end, String::new())),
            Some(n) => {
                let tag = attribute(n.open(x), "ref", Some(&range_text(filter)));
                changes.push((n.start..n.body, tag));
                for c in n.children(&ns, "filterColumn").filter(|_| moved != 0) {
                    let id = xml::attr(c.open(x), "colId").and_then(|s| s.parse::<i64>().ok());
                    let id = id.map(|i| (i - moved).to_string());
                    changes.push((
                        c.start..c.body,
                        attribute(c.open(x), "colId", id.as_deref()),
                    ));
                }
            }
            None if self.auto_filter => {
                let s = format!(r#"<{p}autoFilter ref="{}"/>"#, range_text(filter));
                changes.push((root.body..root.body, s));
            }
            None => {}
        }
        // A sorted range that no longer lies in the table is invalid.
        for n in ns.iter().filter(|n| n.name == "sortState") {
            let sorted = xml::attr(n.open(x), "ref").and_then(CellRange::parse);
            let kept = sorted.is_some_and(|r| contains(filter, r.start) && contains(filter, r.end));
            let removed = changes
                .iter()
                .any(|(r, _)| r.start < n.start && n.end <= r.end);
            if !kept && !removed {
                changes.push((n.start..n.end, String::new()));
            }
        }
        let list = root.children(&ns, "tableColumns").next();
        let list = list.ok_or_else(|| error("table without columns"))?;
        let body: String = self.columns.iter().map(Column::xml).collect();
        let count = self.columns.len().to_string();
        let tag = attribute(list.open(x), "count", Some(&count));
        let p = prefix(&tag).to_owned();
        let tag = tag.trim_end_matches('>').trim_end_matches('/');
        let s = format!("{tag}>{body}</{p}tableColumns>");
        changes.push((list.start..list.end, s));
        if let Some(style) = &self.style {
            validate_xml10_str("tableStyleInfo", style)?;
            let style = xml_escape_attr(style);
            match root.children(&ns, "tableStyleInfo").next() {
                Some(n) => {
                    changes.push((n.start..n.body, attribute(n.open(x), "name", Some(&style))))
                }
                None => changes.push((
                    list.end..list.end,
                    format!(
                        r#"<{p}tableStyleInfo name="{style}" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>"#
                    ),
                )),
            }
        }
        Ok(splice(x, changes))
    }
}

/// The columns of a table part as stored.
fn stored_columns(x: &str, t: &TableInfo) -> Result<Vec<Column>> {
    let ns = elements(x)?;
    let list = ns.iter().find(|n| n.name == "tableColumns");
    let list = list.ok_or_else(|| error(format!("table {} has no columns", t.name)))?;
    let columns = list
        .children(&ns, "tableColumn")
        .zip(&t.columns)
        .map(|(n, c)| {
            let child = |name| n.children(&ns, name).next();
            let text =
                |name| child(name).map_or_else(String::new, |c| x[c.start..c.end].to_owned());
            let known = ["calculatedColumnFormula", "totalsRowFormula"];
            let removed = (known.iter().filter_map(|k| child(k)))
                .map(|c| (c.start - n.body..c.end - n.body, String::new()))
                .collect();
            Column {
                name: c.name.clone(),
                tag: n.open(x).to_owned(),
                calculated: text(known[0]),
                totals: text(known[1]),
                rest: splice(&x[n.body..n.close], removed),
            }
        });
    let columns: Vec<_> = columns.collect();
    if columns.len() as u32 != t.range.end.col - t.range.start.col + 1 {
        return Err(error(format!("table {} has a damaged column list", t.name)));
    }
    Ok(columns)
}

/// Cell writes of one table edit. Nothing the table does not own may be overwritten.
struct Cells<'a> {
    wb: &'a XlsxWorkbook,
    id: u32,
    out: Vec<XlsxEdit>,
}

impl<'a> Cells<'a> {
    fn new(wb: &'a XlsxWorkbook, id: u32) -> Self {
        let out = vec![];
        Self { wb, id, out }
    }

    /// Names a new column after its header cell, or by its number `n`. A name that is taken
    /// already gets a number too, as in Excel.
    fn name_column(
        &mut self,
        head: Option<CellCoord>,
        n: usize,
        used: &mut BTreeSet<String>,
    ) -> Result<String> {
        let shown = match head {
            Some(c) => self.stored(c)?.0.display,
            None => String::new(),
        };
        let base = match shown.as_str() {
            "" => format!("Column{n}"),
            s => s.to_owned(),
        };
        let mut name = base.clone();
        for i in 2.. {
            if used.insert(name.to_lowercase()) {
                break;
            }
            name = format!("{base}{i}");
        }
        if let Some(c) = head {
            self.header(c, &name, Some(&shown))?;
        }
        Ok(name)
    }

    fn stored(&self, coord: CellCoord) -> Result<(CellData, bool)> {
        let (s, d) = sheet(self.wb, self.id)?;
        let cell = reader::read_cell(self.wb, &s.name, coord)?;
        Ok((cell, d.cell(coord).is_some_and(filled)))
    }

    fn set(&mut self, coord: CellCoord, value: EditValue) -> Result {
        let (s, _) = sheet(self.wb, self.id)?;
        for (_, r, _) in self.wb.array_ranges(self.id) {
            if !r.is_single() && contains(r, coord) {
                return Err(XlsxError::ArrayFormulaOverlap {
                    sheet: s.name.clone(),
                    coord: coord.to_a1(),
                    range: range_text(r),
                });
            }
        }
        self.out.push(XlsxEdit::Set {
            sheet_id: self.id,
            coord,
            value,
        });
        Ok(())
    }

    fn loss(&self, coord: CellCoord) -> XlsxError {
        let name = sheet(self.wb, self.id).map_or("", |s| s.0.name.as_str());
        error(format!(
            "the table would overwrite the content of {name}!{coord}"
        ))
    }

    fn expect_blank(&self, coord: CellCoord) -> Result {
        match self.stored(coord)?.1 {
            true => Err(self.loss(coord)),
            false => Ok(()),
        }
    }

    /// Writes a column name. `old` is the name the cell showed before a rename.
    fn header(&mut self, coord: CellCoord, name: &str, old: Option<&str>) -> Result {
        let (cell, used) = self.stored(coord)?;
        if cell.formula.is_some() {
            return Err(self.loss(coord));
        }
        match &cell.value {
            CellValue::Text(s) if s == name => return Ok(()),
            CellValue::Text(s) if !s.is_empty() && old != Some(s) => return Err(self.loss(coord)),
            CellValue::Text(_) => {}
            // A header is text, so a number or date becomes what it shows.
            _ if used && cell.display != name => return Err(self.loss(coord)),
            _ => {}
        }
        self.set(coord, EditValue::Text(name.to_owned()))
    }

    /// Fills the totals cell of `c`, or records what the cell already shows.
    fn totals(
        &mut self,
        coord: CellCoord,
        table: &str,
        c: &mut Column,
        new: Option<TotalsFunction>,
    ) -> Result {
        let (cell, used) = self.stored(coord)?;
        let Some(f) = new else {
            match &cell.formula {
                Some(f) if c.function().is_none() => c.set_totals(Some("custom"), Some(f), None),
                None if used => c.set_totals(None, None, Some(&cell.display)),
                _ => {}
            }
            return Ok(());
        };
        let formula = totals_formula(table, &c.name, function(f).1);
        let same_formula = cell.formula.as_ref().is_some_and(|f| *f == formula);
        // Only a formula the table itself put there may be replaced.
        if used && !same_formula && !(cell.formula.is_some() && c.function().is_some()) {
            return Err(self.loss(coord));
        }
        c.set_totals(Some(function(f).0), None, None);
        if same_formula {
            return Ok(());
        }
        self.set(coord, EditValue::Formula(formula))
    }

    /// Empties a cell and returns what it had.
    fn take(&mut self, coord: CellCoord) -> Result<Option<EditValue>> {
        let (cell, used) = self.stored(coord)?;
        if !used {
            return Ok(None);
        }
        self.set(coord, EditValue::Empty)?;
        Ok(Some(match (cell.formula, cell.value) {
            (Some(f), _) => EditValue::Formula(f),
            (_, CellValue::Number(n)) => EditValue::Number(n),
            (_, CellValue::Bool(b)) => EditValue::Bool(b),
            _ => EditValue::Text(cell.display),
        }))
    }
}

/// Whether two formulas differ at most in the case of names, not in that of their strings.
fn same_formula(a: &str, b: &str) -> bool {
    let strings = |f: &str| {
        let mut out = vec![];
        scan(f, "", |token| {
            if let Token::Text(t) = token {
                out.extend(t.split('"').skip(1).step_by(2).map(str::to_owned));
            }
            None
        });
        out
    };
    same(a, b) && strings(a) == strings(b)
}

fn totals_formula(table: &str, column: &str, code: u32) -> String {
    let spec = Spec {
        items: vec![],
        columns: Some((column.to_owned(), column.to_owned())),
    };
    format!("SUBTOTAL({code},{table}{})", spec.render())
}

/// A table name must be free in the whole workbook, among tables and defined names alike.
fn check_name(w: &WorkingParts, wb: &XlsxWorkbook, name: &str, own: Option<&TableInfo>) -> Result {
    let start = |c: char| c.is_alphabetic() || matches!(c, '_' | '\\');
    let rest = |c: char| c.is_alphanumeric() || matches!(c, '_' | '\\' | '.');
    let upper = name.to_uppercase();
    let r1c1 = {
        let digits = |s: &str| s.chars().all(|c| c.is_ascii_digit());
        let row = upper.strip_prefix('R');
        row.is_some_and(|s| {
            s.split_once('C')
                .map_or(digits(s), |(a, b)| digits(a) && digits(b))
        }) || upper.strip_prefix('C').is_some_and(digits)
    };
    if !name.starts_with(start)
        || !name.chars().all(rest)
        || name.chars().count() > 255
        || r1c1
        || CellCoord::from_a1(name).is_some()
    {
        return Err(error(format!("invalid table name {name:?}")));
    }
    if wb.defined_names.iter().any(|n| same(&n.name, name)) {
        return Err(error(format!("{name:?} is already a defined name")));
    }
    check_unused(w, wb, name, own)
}

/// Refuses a name that a table other than `own` has.
pub(crate) fn check_unused(
    w: &WorkingParts,
    wb: &XlsxWorkbook,
    name: &str,
    own: Option<&TableInfo>,
) -> Result {
    for t in wb.parsed.values().flat_map(|d| &d.tables) {
        if own.is_some_and(|o| (o.sheet_id, &o.rel_id) == (t.sheet_id, &t.rel_id)) {
            continue;
        }
        // The two stored names of a table can differ.
        let x = w.xml(&part_path(w, wb, t)?)?;
        let ns = elements(&x)?;
        let tag = ns.first().map_or("", |n| n.open(&x));
        let mut names = ["name", "displayName"]
            .iter()
            .filter_map(|k| xml::attr(tag, k));
        if names.any(|n| same(n, name)) {
            return Err(error(format!("table {name:?} already exists")));
        }
    }
    Ok(())
}

fn part_path(w: &WorkingParts, wb: &XlsxWorkbook, t: &TableInfo) -> Result<String> {
    let owner = &sheet(wb, t.sheet_id)?.0.part_path;
    let rel = w.rels(owner)?.into_iter().find(|r| r.id == t.rel_id);
    let rel = rel.ok_or_else(|| error(format!("table {} has no part", t.name)))?;
    Ok(resolve_rel_target(owner, &rel.target)?)
}

fn check_columns(names: &[String], width: usize) -> Result {
    if names.len() != width {
        return Err(error(format!(
            "{} column names for {width} columns",
            names.len()
        )));
    }
    let mut seen = BTreeSet::new();
    for n in names {
        validate_xml10_str("tableColumn", n)?;
        if n.is_empty() || !seen.insert(n.to_lowercase()) {
            return Err(error(format!("empty or duplicate column name {n:?}")));
        }
    }
    Ok(())
}

fn check_functions(functions: &BTreeMap<String, TotalsFunction>, t: &Table) -> Result {
    if !functions.is_empty() && !t.totals {
        return Err(error("totals functions need a totals row"));
    }
    for name in functions.keys() {
        if !t.columns.iter().any(|c| same(&c.name, name)) {
            return Err(error(format!("no table column {name:?}")));
        }
    }
    Ok(())
}

fn pick(functions: &BTreeMap<String, TotalsFunction>, column: &str) -> Option<TotalsFunction> {
    functions
        .iter()
        .find(|(k, _)| same(k, column))
        .map(|(_, &f)| f)
}

/// Replaces a structured reference: `Ok(None)` keeps it, `Err` means it has no equivalent.
type Convert<'a> = &'a dyn Fn(&Spec, Option<u32>) -> Result<Option<String>, ()>;

/// Applies `convert` to every reference to `t` in cells, names, rules, charts and other tables.
/// `skip` lists cells of the table's sheet that the edit rewrites anyway. With `locks`, a
/// formula that changes needs an unlocked cell; one that only follows a new name does not.
fn rewrite_references(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    t: &TableInfo,
    skip: &BTreeSet<CellCoord>,
    locks: Option<EditOptions>,
    convert: Convert,
) -> Result {
    let formula = |f: &str, s: &str, at: Option<(u32, CellCoord)>| -> Result<String, ()> {
        let own = at.filter(|(id, _)| *id == t.sheet_id).map(|(_, c)| c);
        let mut failed = false;
        let out = scan(f, s, |token| {
            let spec = match token {
                Token::Table { name, spec } if same(name, &t.name) => spec,
                Token::Table { name: "", spec } if own.is_some_and(|c| contains(t.range, c)) => {
                    spec
                }
                Token::Name { name, .. } if same(name, &t.name) => "",
                _ => return None,
            };
            let new = match Spec::parse(spec) {
                Some(spec) => convert(&spec, own.map(|c| c.row)),
                None => Err(()),
            };
            failed |= new.is_err();
            new.ok().flatten()
        });
        if failed {
            Err(())
        } else {
            Ok(out)
        }
    };
    let refused = |place: String| {
        error(format!(
            "{place}: its formula refers to table {} in a way that cannot be converted",
            t.name
        ))
    };
    let name = t.name.to_lowercase();
    let mut parts = BTreeMap::new();
    let own_part = part_path(w, wb, t)?;
    for s in &wb.info.sheets {
        let d = &wb.parsed[&s.part_path];
        let mut changed = BTreeMap::new();
        for c in &d.cells {
            let Some(f) = &c.formula else { continue };
            let own = s.sheet_id == t.sheet_id;
            let inside = own && contains(t.range, c.coord) && f.contains('[');
            if own && skip.contains(&c.coord) || !(inside || f.to_lowercase().contains(&name)) {
                continue;
            }
            let new = formula(f, &s.name, Some((s.sheet_id, c.coord)))
                .map_err(|()| refused(format!("{}!{}", s.name, c.coord)))?;
            if new != *f {
                if let Some(opts) = locks {
                    let cell = CellRange::single(c.coord);
                    wb.check_target(s.sheet_id, cell, opts, ClearKind::Contents)?;
                }
                changed.insert(c.coord, new);
            }
        }
        if !changed.is_empty() {
            let x = w.xml(&s.part_path)?;
            // Followers of a shared formula can stand for different rows of the table.
            let x = struct_edit::explicit(&x, d, false, |c| changed.contains_key(&c.coord));
            let d = reader::parse_sheet(&s.part_path, &x, &s.name, &w.dynamic()?)?;
            let mut changes = vec![];
            for c in &d.cells {
                if let (Some(new), Some(span)) = (changed.get(&c.coord), &c.f_span) {
                    let f = &x[span.clone()];
                    let open = &f[..f.find('>').map_or(f.len(), |i| i + 1)];
                    let p = prefix(open);
                    changes.push((
                        span.clone(),
                        format!("{open}{}</{p}f>", xml_escape_text(new)),
                    ));
                }
            }
            w.put(&s.part_path, splice(&x, changes));
        }
        let mut paths = BTreeSet::new();
        struct_edit::graph(w, &s.part_path, &mut paths)?;
        parts.extend(paths.into_iter().map(|p| (p, s.name.clone())));
    }
    parts.insert(wb.workbook_part.clone(), String::new());
    for (path, s) in parts {
        let x = w.xml(&path)?;
        if !x.to_lowercase().contains(&name) {
            continue;
        }
        let mut changes = vec![];
        for n in namespaced_elements(&x)? {
            let main = matches!(n.uri.as_ref(), MAIN | STRICT);
            let holds = match n.name.as_str() {
                "f" => !main,
                "formula" | "formula1" | "formula2" | "definedName" => true,
                "calculatedColumnFormula" | "totalsRowFormula" => true,
                _ => false,
            };
            let text = &x[n.body..n.close];
            if !holds || text.is_empty() || text.contains('<') {
                continue;
            }
            let old = quick_xml::escape::unescape(text).map_err(|e| reader::xml_err(&path, e))?;
            match formula(&old, &s, None) {
                Ok(new) if new != old => {
                    changes.push((n.body..n.close, xml_escape_text(&new).into_owned()))
                }
                // The part goes away with the table.
                Err(()) if path != own_part => {
                    let label = xml::attr(n.open(&x), "name");
                    let place = label.map_or_else(|| path.clone(), |l| format!("name {l}"));
                    return Err(refused(place));
                }
                _ => {}
            }
        }
        if !changes.is_empty() {
            w.put(&path, splice(&x, changes));
        }
    }
    Ok(())
}

/// Writes the parts of `edit` into the overlay and returns the cells it still has to write.
pub(crate) fn apply_table_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &TableEdit,
    opts: EditOptions,
) -> Result<(Vec<XlsxEdit>, ObjectChange)> {
    let (action, id, name, range, cells) = match edit {
        TableEdit::Add {
            sheet_id,
            name,
            range,
            ..
        } => ("add", *sheet_id, name.clone(), *range, add(w, wb, edit)?),
        TableEdit::Update { name, .. } => {
            let t = find(wb, name)?;
            let (cells, name, range) = update(w, wb, t, edit)?;
            ("update", t.sheet_id, name, range, cells)
        }
        TableEdit::Resize { name, range } => {
            let t = find(wb, name)?;
            let cells = resize(w, wb, t, *range)?;
            ("resize", t.sheet_id, t.name.clone(), *range, cells)
        }
        TableEdit::Delete { name } => {
            let t = find(wb, name)?;
            let sheet = format_sheet_prefix(&t.sheet);
            rewrite_references(w, wb, t, &BTreeSet::new(), Some(opts), &|spec, row| {
                let range = spec.range(t, row).ok_or(())?;
                Ok(Some(format!("{sheet}{}", range_text(range))))
            })?;
            let path = part_path(w, wb, t)?;
            let owner = &self::sheet(wb, t.sheet_id)?.0.part_path;
            struct_edit::remove_table_part(w, owner, &path, &t.rel_id)?;
            ("delete", t.sheet_id, t.name.clone(), t.range, vec![])
        }
    };
    let change = ObjectChange {
        kind: "table".into(),
        id: name,
        action: action.into(),
        sheet: Some(sheet(wb, id)?.0.name.clone()),
        address: Some(range_text(range)),
    };
    Ok((cells, change))
}

fn add(w: &mut WorkingParts, wb: &XlsxWorkbook, edit: &TableEdit) -> Result<Vec<XlsxEdit>> {
    let TableEdit::Add {
        sheet_id,
        name,
        range,
        columns,
        has_header,
        auto_filter,
        totals_row,
        totals_functions,
        style,
    } = edit
    else {
        unreachable!()
    };
    let (s, _) = sheet(wb, *sheet_id)?;
    let mut t = Table {
        name: name.clone(),
        range: *range,
        header: *has_header,
        totals: *totals_row,
        // Only a header can carry the filter buttons.
        auto_filter: *auto_filter && *has_header,
        style: Some(style.clone().unwrap_or_else(|| "TableStyleMedium2".into())),
        columns: vec![],
    };
    t.check(wb, *sheet_id, None)?;
    check_name(w, wb, name, None)?;
    let mut cells = Cells::new(wb, *sheet_id);
    let width = (range.end.col - range.start.col + 1) as usize;
    let at = |row, i: usize| CellCoord {
        row,
        col: range.start.col + i as u32,
    };
    if let Some(names) = columns {
        check_columns(names, width)?;
    }
    let mut used = BTreeSet::new();
    for i in 0..width {
        let head = has_header.then(|| at(range.start.row, i));
        let name = match columns {
            Some(names) => {
                if let Some(c) = head {
                    cells.header(c, &names[i], None)?;
                }
                names[i].clone()
            }
            None => cells.name_column(head, i + 1, &mut used)?,
        };
        t.columns.push(Column::new("", i as u32 + 1, name));
    }
    check_functions(totals_functions, &t)?;
    if t.totals {
        for (i, c) in t.columns.iter_mut().enumerate() {
            let f = pick(totals_functions, &c.name);
            cells.totals(at(range.end.row, i), name, c, f)?;
        }
    }
    let tables = wb.parsed.values().flat_map(|d| &d.tables);
    let id = tables.map(|t| t.id).max().unwrap_or(0) + 1;
    let path = (1..)
        .map(|i| format!("xl/tables/table{i}.xml"))
        .find(|p| !w.has(p))
        .expect("a free part name");
    let x = w.xml(&s.part_path)?;
    let strict = struct_edit::strict(&x);
    let ns = if strict { STRICT } else { MAIN };
    let part = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="{ns}" id="{id}" name="" displayName="" ref=""><tableColumns/></table>"#
    );
    w.put(&path, t.write(&part, 0)?);
    struct_edit::override_type(w, &path, TABLE_TYPE)?;
    let rid = review::add_rel(w, &s.part_path, "table", &path)?;
    let x = struct_edit::ensure_worksheet_rel_ns(&x, strict);
    let p = prefix(xml::root_element(&x)?.open(&x)).to_owned();
    let child = format!(r#"<{p}tablePart r:id="{rid}"/>"#);
    let open = format!("<{p}tableParts>");
    let x = struct_edit::splice_container_child(&x, "tableParts", &open, &child)?;
    let nodes = elements(&x)?;
    let list = nodes
        .iter()
        .find(|n| n.name == "tableParts")
        .expect("just added");
    let count = list.children(&nodes, "tablePart").count().to_string();
    let tag = attribute(list.open(&x), "count", Some(&count));
    w.put(&s.part_path, splice(&x, vec![(list.start..list.body, tag)]));
    Ok(cells.out)
}

fn update(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    old: &TableInfo,
    edit: &TableEdit,
) -> Result<(Vec<XlsxEdit>, String, CellRange)> {
    let TableEdit::Update {
        new_name,
        columns,
        has_header,
        auto_filter,
        totals_row,
        totals_functions,
        style,
        ..
    } = edit
    else {
        unreachable!()
    };
    let path = part_path(w, wb, old)?;
    let mut t = Table {
        name: new_name.clone().unwrap_or_else(|| old.name.clone()),
        range: old.range,
        header: has_header.unwrap_or(old.header_rows > 0),
        totals: totals_row.unwrap_or(old.totals_rows > 0),
        auto_filter: false,
        style: style.clone(),
        columns: vec![],
    };
    t.auto_filter = auto_filter.unwrap_or(old.auto_filter) && t.header;
    if *auto_filter == Some(true) && !t.header {
        return Err(error("a table without a header row has no AutoFilter"));
    }
    if new_name.is_some() {
        check_name(w, wb, &t.name, Some(old))?;
    }
    if let Some(names) = columns {
        check_columns(names, old.columns.len())?;
    }
    let renamed: BTreeMap<String, String> = (columns.iter().flatten().zip(&old.columns))
        .filter(|(new, old)| **new != old.name)
        .map(|(new, old)| (old.name.to_lowercase(), new.clone()))
        .collect();
    // A reference to a row that goes away has no equivalent.
    let gone = |i: &String| !t.header && same(i, "Headers") || !t.totals && same(i, "Totals");
    if t.name != old.name || !renamed.is_empty() || !t.header || !t.totals {
        rewrite_references(w, wb, old, &BTreeSet::new(), None, &|spec, _| {
            if spec.items.iter().any(gone) {
                return Err(());
            }
            let new = |s: &String| renamed.get(&s.to_lowercase()).unwrap_or(s).clone();
            let columns = spec.columns.as_ref().map(|(a, b)| (new(a), new(b)));
            if t.name == old.name && columns == spec.columns {
                return Ok(None);
            }
            let items = spec.items.clone();
            Ok(Some(format!(
                "{}{}",
                t.name,
                Spec { items, columns }.render()
            )))
        })?;
    }
    let x = w.xml(&path)?;
    t.columns = stored_columns(&x, old)?;
    let mut cells = Cells::new(wb, old.sheet_id);
    let (had_header, had_totals) = (old.header_rows > 0, old.totals_rows > 0);
    match (had_header, t.header) {
        (false, true) if old.range.start.row == 1 => {
            return Err(error("there is no row above the table for a header"))
        }
        (false, true) => t.range.start.row -= 1,
        (true, false) => t.range.start.row += 1,
        _ => {}
    }
    match (had_totals, t.totals) {
        (false, true) => t.range.end.row += 1,
        (true, false) => t.range.end.row -= 1,
        _ => {}
    }
    t.check(wb, old.sheet_id, Some(&old.name))?;
    let at = |row, i: usize| CellCoord {
        row,
        col: old.range.start.col + i as u32,
    };
    let names = columns.iter().flatten().cloned();
    for (i, name) in names.enumerate() {
        t.columns[i].name = name;
    }
    check_functions(totals_functions, &t)?;
    let table = t.name.clone();
    for (i, c) in t.columns.iter_mut().enumerate() {
        let head = at(t.range.start.row, i);
        match (had_header, t.header) {
            (true, true) => {
                if c.name != old.columns[i].name {
                    cells.header(head, &c.name, Some(&old.columns[i].name))?;
                }
            }
            (false, true) => {
                cells.expect_blank(head)?;
                cells.header(head, &c.name, None)?;
            }
            (true, false) => cells.set(at(old.range.start.row, i), EditValue::Empty)?,
            _ => {}
        }
        let foot = at(t.range.end.row, i);
        let f = pick(totals_functions, &c.name);
        match (had_totals, t.totals) {
            (true, true) if f.is_some() => cells.totals(foot, &table, c, f)?,
            (false, true) => {
                cells.expect_blank(foot)?;
                cells.totals(foot, &table, c, f)?;
            }
            (true, false) => {
                c.set_totals(None, None, None);
                cells.take(at(old.range.end.row, i))?;
            }
            _ => {}
        }
    }
    w.put(&path, t.write(&x, 0)?);
    Ok((cells.out, t.name, t.range))
}

fn resize(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    old: &TableInfo,
    range: CellRange,
) -> Result<Vec<XlsxEdit>> {
    let path = part_path(w, wb, old)?;
    let x = w.xml(&path)?;
    let stored = stored_columns(&x, old)?;
    let mut t = Table {
        name: old.name.clone(),
        range,
        header: old.header_rows > 0,
        totals: old.totals_rows > 0,
        auto_filter: old.auto_filter,
        style: None,
        columns: vec![],
    };
    t.check(wb, old.sheet_id, Some(&old.name))?;
    if t.header && range.start.row != old.range.start.row || !intersects(range, old.range) {
        return Err(error(format!(
            "table {} must keep its header row and overlap {}",
            old.name,
            range_text(old.range)
        )));
    }
    let mut cells = Cells::new(wb, old.sheet_id);
    let kept = |col: u32| (range.start.col..=range.end.col).contains(&col);
    let removed: BTreeSet<String> = (old.columns.iter().zip(old.range.start.col..))
        .filter(|(_, col)| !kept(*col))
        .map(|(c, _)| c.name.to_lowercase())
        .collect();
    let owner = FilterOwner::Table {
        rel_id: old.rel_id.clone(),
    };
    let filters = &sheet(wb, old.sheet_id)?.1.view.auto_filters;
    for c in (filters.iter().filter(|f| f.owner == owner)).flat_map(|f| &f.columns) {
        if !kept(old.range.start.col + c.col_offset) {
            return Err(error("clear the filter of the removed columns first"));
        }
    }
    let mut used: BTreeSet<String> = (old.columns.iter())
        .map(|c| c.name.to_lowercase())
        .filter(|c| !removed.contains(c))
        .collect();
    let mut id = old.columns.iter().map(|c| c.id).max().unwrap_or(0);
    let list = elements(&x)?;
    let p = list.first().map_or("", |n| prefix(n.open(&x)));
    for col in range.start.col..=range.end.col {
        if let Some(c) = col
            .checked_sub(old.range.start.col)
            .and_then(|i| stored.get(i as usize))
        {
            t.columns.push(c.clone());
            continue;
        }
        let row = range.start.row;
        let head = t.header.then_some(CellCoord { row, col });
        let name = cells.name_column(head, t.columns.len() + 1, &mut used)?;
        id += 1;
        t.columns.push(Column::new(p, id, name));
    }
    // The totals row moves to the new last row, which must be free.
    let mut rewritten = BTreeSet::new();
    if t.totals {
        let (from, row) = (old.range.end.row, range.end.row);
        let old_cols = old.range.start.col..=old.range.end.col;
        for col in range.start.col..=range.end.col {
            if from != row || !old_cols.contains(&col) {
                cells.expect_blank(CellCoord { row, col })?;
            }
        }
        for (c, col) in stored.iter().zip(old_cols) {
            let last = CellCoord { row: from, col };
            if !kept(col) {
                // Only the formula the table put there goes; other content is the user's.
                let formula = cells.stored(last)?.0.formula;
                if !formula.is_some_and(|f| c.generates(&old.name, &f)) {
                    continue;
                }
                rewritten.insert(last);
                cells.take(last)?;
            } else if from != row {
                if let Some(value) = cells.take(last)? {
                    cells.set(CellCoord { row, col }, value)?;
                }
            }
        }
    }
    rewrite_references(w, wb, old, &rewritten, None, &|spec, _| {
        let gone = |s: &String| removed.contains(&s.to_lowercase());
        match &spec.columns {
            Some((a, b)) if gone(a) || gone(b) => Err(()),
            _ => Ok(None),
        }
    })?;
    let moved = i64::from(range.start.col) - i64::from(old.range.start.col);
    w.put(&path, t.write(&x, moved)?);
    Ok(cells.out)
}
