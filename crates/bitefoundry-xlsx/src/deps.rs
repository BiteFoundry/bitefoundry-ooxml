//! Formula dependencies: the caches an edit invalidates, the cells a formula reads, and the
//! cells a dynamic array can spill into, all without a calculation engine.
use crate::coords::{contains, same, scan, shift_formula, Token};
use crate::patch::{beside, visibility_formula};
use crate::reader::{ParsedSheet, RawCell};
use crate::sort_filter::intersects;
use crate::struct_edit::WorkingParts;
use crate::types::*;
use crate::XlsxWorkbook;
use std::collections::{BTreeMap, BTreeSet};

pub(crate) type Key = (u32, CellCoord);
pub(crate) type Area = (u32, CellRange);

/// Whether the cell stores a formula, a value or text.
pub(crate) fn filled(c: &RawCell) -> bool {
    c.formula.is_some() || c.v.is_some() || c.inline.is_some()
}

/// A formula whose result was never stored. An `inlineStr` result counts as stored.
pub(crate) fn uncached(c: &RawCell) -> bool {
    c.formula.is_some() && c.v.is_none() && c.inline.is_none()
}

/// Rows of a table without its header and totals.
fn body(t: &TableInfo) -> Option<(u32, u32)> {
    let rows = (
        t.range.start.row + t.header_rows,
        t.range.end.row.checked_sub(t.totals_rows)?,
    );
    (rows.0 <= rows.1).then_some(rows)
}

/// The parsed brackets of a structured reference.
#[derive(Default)]
pub(crate) struct Spec {
    /// `#All`, `#Data`, `#Headers`, `#Totals` and `#This Row`, without `#`.
    pub(crate) items: Vec<String>,
    /// First and last column names, equal for one column.
    pub(crate) columns: Option<(String, String)>,
}

impl Spec {
    pub(crate) fn parse(spec: &str) -> Option<Self> {
        let mut out = Self::default();
        let Some(inner) = spec.strip_prefix('[').and_then(|s| s.strip_suffix(']')) else {
            return spec.is_empty().then_some(out);
        };
        let mut inner = inner.trim();
        if let Some(rest) = inner.strip_prefix('@') {
            out.items.push("This Row".into());
            inner = rest.trim();
        }
        if inner.is_empty() {
            return Some(out);
        }
        if !inner.starts_with('[') {
            match inner.strip_prefix('#') {
                Some(item) => out.items.push(item.to_owned()),
                None => {
                    let name = unescape(inner);
                    out.columns = Some((name.clone(), name));
                }
            }
            return Some(out);
        }
        // `[#Data],[A]:[B]`
        let mut span = false;
        while let Some(rest) = inner.strip_prefix('[') {
            let mut end = None;
            let mut chars = rest.char_indices();
            while let Some((i, c)) = chars.next() {
                match c {
                    '\'' => drop(chars.next()),
                    ']' => {
                        end = Some(i);
                        break;
                    }
                    _ => {}
                }
            }
            let end = end?;
            let part = &rest[..end];
            match (part.strip_prefix('#'), &mut out.columns) {
                (Some(item), _) => out.items.push(item.to_owned()),
                (None, None) => out.columns = Some((unescape(part), unescape(part))),
                (None, Some(c)) if span => c.1 = unescape(part),
                _ => return None,
            }
            inner = rest[end + 1..].trim_start();
            span = inner.starts_with(':');
            inner = inner.trim_start_matches([',', ':', ' ']);
        }
        inner.is_empty().then_some(out)
    }

    pub(crate) fn render(&self) -> String {
        let one = |s: &str| {
            let mut out = String::from("[");
            for c in s.chars() {
                if matches!(c, '[' | ']' | '#' | '\'' | '@') {
                    out.push('\'');
                }
                out.push(c);
            }
            out + "]"
        };
        let mut parts: Vec<_> = self.items.iter().map(|i| format!("[#{i}]")).collect();
        if let Some((a, b)) = &self.columns {
            parts.push(match a == b {
                true => one(a),
                false => format!("{}:{}", one(a), one(b)),
            });
        }
        match parts.as_slice() {
            [] => String::new(),
            [p] if !p.contains(':') => p.clone(),
            p => format!("[{}]", p.join(",")),
        }
    }

    /// The cells it names. `row` is the row of the formula, for `#This Row`.
    pub(crate) fn range(&self, t: &TableInfo, row: Option<u32>) -> Option<CellRange> {
        let mut r = t.range;
        if let Some((a, b)) = &self.columns {
            let at = |name: &str| t.columns.iter().position(|c| same(&c.name, name));
            let (a, b) = (at(a)? as u32, at(b)? as u32);
            r.end.col = r.start.col + a.max(b);
            r.start.col += a.min(b);
        }
        let mut rows: Option<(u32, u32)> = None;
        let default = ["Data".to_owned()];
        let items: &[String] = match self.items.is_empty() {
            true => &default,
            false => &self.items,
        };
        for item in items {
            let (top, bottom) = (t.range.start.row, t.range.end.row);
            let next = match item.to_lowercase().as_str() {
                "all" => (top, bottom),
                "data" => body(t)?,
                "headers" if t.header_rows > 0 => (top, top + t.header_rows - 1),
                "totals" if t.totals_rows > 0 => (bottom + 1 - t.totals_rows, bottom),
                "this row" => {
                    let (a, b) = body(t)?;
                    row.filter(|r| (a..=b).contains(r)).map(|r| (r, r))?
                }
                _ => return None,
            };
            rows = Some(rows.map_or(next, |r| (r.0.min(next.0), r.1.max(next.1))));
        }
        (r.start.row, r.end.row) = rows?;
        Some(r)
    }
}

fn unescape(s: &str) -> String {
    let mut out = String::new();
    let mut chars = s.chars();
    while let Some(c) = chars.next() {
        out.extend(if c == '\'' { chars.next() } else { Some(c) });
    }
    out
}

/// Functions that give an array.
const ARRAYS: &str = "SEQUENCE FILTER SORT SORTBY UNIQUE RANDARRAY TRANSPOSE MMULT MINVERSE MUNIT \
    FREQUENCY LINEST LOGEST TREND GROWTH TEXTSPLIT VSTACK HSTACK TOROW TOCOL WRAPROWS WRAPCOLS \
    TAKE DROP CHOOSEROWS CHOOSECOLS EXPAND MAP SCAN MAKEARRAY BYROW BYCOL GROUPBY PIVOTBY \
    TRIMRANGE MODE.MULT";

/// Whether argument `arg` of `name` is reduced to one value, so an array there does not spill.
fn reduces(name: &str, arg: usize, area: Option<CellRange>) -> bool {
    match name {
        "SUM" | "PRODUCT" | "AVERAGE" | "AVERAGEA" | "COUNT" | "COUNTA" | "COUNTBLANK" | "MIN"
        | "MAX" | "MINA" | "MAXA" | "STDEV" | "STDEV.S" | "STDEV.P" | "STDEVA" | "STDEVP"
        | "STDEVPA" | "VAR" | "VAR.S" | "VAR.P" | "VARA" | "VARP" | "VARPA" | "MEDIAN" | "MODE"
        | "MODE.SNGL" | "SUMPRODUCT" | "SUMSQ" | "SUMX2MY2" | "SUMX2PY2" | "SUMXMY2" | "AND"
        | "OR" | "XOR" | "NPV" | "IRR" | "MIRR" | "XNPV" | "XIRR" | "CORREL" | "COVAR"
        | "COVARIANCE.P" | "COVARIANCE.S" | "SLOPE" | "INTERCEPT" | "RSQ" | "PEARSON" | "STEYX"
        | "SUBTOTAL" | "AGGREGATE" | "ROWS" | "COLUMNS" | "AREAS" | "CONCAT" | "TEXTJOIN"
        | "GEOMEAN" | "HARMEAN" | "DEVSQ" | "AVEDEV" | "SKEW" | "SKEW.P" | "KURT" | "TRIMMEAN"
        | "GCD" | "LCM" | "MULTINOMIAL" | "ISREF" | "ARRAYTOTEXT" | "SHEET" | "SHEETS"
        | "REDUCE" | "DSUM" | "DCOUNT" | "DCOUNTA" | "DAVERAGE" | "DMAX" | "DMIN" | "DGET"
        | "DPRODUCT" | "DSTDEV" | "DSTDEVP" | "DVAR" | "DVARP" | "FORMULATEXT" | "ISFORMULA"
        | "SINGLE" | "MDETERM" | "CHISQ.TEST" | "T.TEST" | "F.TEST" | "Z.TEST" => true,
        "COUNTIF" | "LARGE" | "SMALL" | "PERCENTILE" | "PERCENTILE.INC" | "PERCENTILE.EXC"
        | "QUARTILE" | "QUARTILE.INC" | "QUARTILE.EXC" | "PERCENTRANK" | "PERCENTRANK.INC"
        | "PERCENTRANK.EXC" | "INDEX" => arg == 0,
        "SUMIF" | "AVERAGEIF" => arg != 1,
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => arg == 0 || arg % 2 == 1,
        "COUNTIFS" => arg.is_multiple_of(2),
        "VLOOKUP" | "HLOOKUP" | "MATCH" | "XMATCH" | "RANK" | "RANK.EQ" | "RANK.AVG" => arg == 1,
        "FORECAST" | "FORECAST.LINEAR" | "LOOKUP" => arg != 0,
        "NETWORKDAYS" | "WORKDAY" => arg == 2,
        "NETWORKDAYS.INTL" | "WORKDAY.INTL" => arg == 3,
        "XLOOKUP" => {
            let line = |r: CellRange| r.start.row == r.end.row || r.start.col == r.end.col;
            arg == 1 || arg == 2 && area.is_none_or(line)
        }
        _ => false,
    }
}

/// A name in lowercase and the sheet it is used on, which decides what it stands for.
type NameUse = (u32, String);

struct Anchor {
    at: Key,
    /// What it spilled to when last saved.
    stored: CellRange,
}

/// Whether `f` has a reference across sheets, such as `First:Last!A1`.
#[cfg(feature = "calc")]
pub(crate) fn spans_sheets(f: &str) -> bool {
    let mut found = false;
    if f.contains(':') && f.contains('!') {
        scan(f, "", |token| {
            found |= matches!(token, Token::Area { sheet, .. } if sheet.contains(':'));
            None
        });
    }
    found
}

/// What a formula refers to.
#[derive(Default)]
struct Refs {
    areas: Vec<Area>,
    /// The first and last sheet of each reference across sheets.
    spans: Vec<(u32, u32)>,
    /// Whether it calls `INDIRECT` or `OFFSET` with arguments that are not literal, so that its
    /// cells show only once it is evaluated.
    computed: bool,
    /// The sheets `INDIRECT` names in text, in lowercase. `None` when evaluation decides.
    titles: BTreeSet<Option<String>>,
}

/// The text of an argument that is one string literal.
fn literal_text(arg: &str) -> Option<String> {
    let text = arg.strip_prefix('"')?.strip_suffix('"')?;
    // A quote that is not doubled ends the literal, as in `"A"&"1"`.
    let single = text.matches('"').count() == 2 * text.matches("\"\"").count();
    single.then(|| text.replace("\"\"", "\""))
}

/// The sheets `INDIRECT` finds in its first argument, as in [`Refs::titles`].
fn titles(arg: &str) -> BTreeSet<Option<String>> {
    let Some(text) = literal_text(arg) else {
        return BTreeSet::from([None]);
    };
    let mut out = BTreeSet::new();
    scan(&text, "", |token| {
        if let Token::Area { sheet, .. }
        | Token::Name {
            sheet: Some(sheet), ..
        } = token
        {
            out.insert(Some(sheet.to_lowercase()));
        }
        None
    });
    out
}

/// A call or parenthesis whose end [`Graph::collect`] has not reached.
struct Call {
    name: String,
    /// How many areas came before it.
    areas: usize,
    /// The literal text of each argument, where `&` is a reference and `?` anything else, and
    /// the area of the last reference.
    args: Vec<(String, Option<Area>)>,
}

/// References, arrays and tables of a workbook as staged.
pub(crate) struct Graph<'a> {
    pub(crate) wb: &'a XlsxWorkbook,
    names: BTreeMap<(Option<u32>, String), &'a DefinedNameInfo>,
    tables: BTreeMap<String, &'a TableInfo>,
    pub(crate) formulas: BTreeMap<Key, Vec<Area>>,
    /// Formulas that can spill.
    anchors: Vec<Anchor>,
    /// Formulas with a reference across sheets, which the engine cannot compute, and the first
    /// and last sheet of each such reference.
    pub(crate) spans: BTreeMap<Key, Vec<(u32, u32)>>,
    /// Formulas with [`Refs::computed`] references. Any of them may read a result across sheets.
    pub(crate) computed: BTreeSet<Key>,
    /// The [`Refs::titles`] of each formula that has some.
    titles: BTreeMap<Key, BTreeSet<Option<String>>>,
    /// Stored multi-cell arrays; `true` for dynamic ones.
    pub(crate) arrays: Vec<(Key, CellRange, bool)>,
}

/// What a set of cells reads.
#[derive(Default)]
pub(crate) struct Reads {
    /// Every formula read directly or through other formulas.
    pub(crate) formulas: BTreeSet<Key>,
    /// Formulas read that have no current value.
    pub(crate) unresolved: BTreeSet<Key>,
}

impl<'a> Graph<'a> {
    pub(crate) fn new(wb: &'a XlsxWorkbook) -> Self {
        let mut graph = Self {
            wb,
            names: BTreeMap::new(),
            tables: BTreeMap::new(),
            formulas: BTreeMap::new(),
            anchors: vec![],
            spans: BTreeMap::new(),
            computed: BTreeSet::new(),
            titles: BTreeMap::new(),
            arrays: vec![],
        };
        for n in &wb.defined_names {
            let tab = n.local_sheet_id.map(|t| t as usize);
            let owner = tab.map(|t| wb.parsed.values().find(|d| d.view.workbook_tab_index == t));
            // A name of a tab that is no worksheet cannot be used by cells.
            let Some(scope) = owner.map_or(Some(None), |d| Some(Some(d?.view.sheet_id))) else {
                continue;
            };
            graph.names.insert((scope, n.name.to_lowercase()), n);
        }
        for t in wb.parsed.values().flat_map(|d| &d.tables) {
            graph.tables.insert(t.name.to_lowercase(), t);
        }
        for s in &wb.info.sheets {
            for c in &wb.parsed[&s.part_path].cells {
                let Some(f) = &c.formula else { continue };
                let key = (s.sheet_id, c.coord);
                let mut refs = Refs::default();
                graph.collect(f, s, c.coord, &mut BTreeSet::new(), &mut refs);
                if !refs.spans.is_empty() {
                    graph.spans.insert(key, refs.spans);
                }
                if refs.computed {
                    graph.computed.insert(key);
                }
                if !refs.titles.is_empty() {
                    graph.titles.insert(key, refs.titles);
                }
                graph.formulas.insert(key, refs.areas);
                let (stored, dynamic) = match c.formula_kind {
                    Some(FormulaKind::DynamicArray { ref_range, .. }) => (ref_range, true),
                    Some(FormulaKind::ArrayCse { ref_range }) => {
                        graph.arrays.extend(ref_range.map(|r| (key, r, false)));
                        continue;
                    }
                    Some(FormulaKind::DataTable { .. }) => continue,
                    _ => (None, false),
                };
                if dynamic || graph.spills(f, s, c.coord, &mut BTreeMap::new()) {
                    let stored = stored.unwrap_or(CellRange::single(c.coord));
                    if !stored.is_single() {
                        graph.arrays.push((key, stored, true));
                    }
                    graph.anchors.push(Anchor { at: key, stored });
                }
            }
        }
        graph
    }

    fn sheet(&self, id: u32) -> Option<&'a ParsedSheet> {
        let s = self.wb.info.sheets.iter().find(|s| s.sheet_id == id)?;
        Some(&self.wb.parsed[&s.part_path])
    }

    pub(crate) fn cell(&self, (id, at): Key) -> Option<&'a RawCell> {
        self.sheet(id)?.cell(at)
    }

    /// The sheets of a reference, which names a `First:Last` span when it is 3D.
    fn span(&self, name: &str) -> &'a [SheetInfo] {
        let all = &self.wb.info.sheets;
        let at = |n: &str| all.iter().position(|s| same(&s.name, n));
        let found = at(name).map(|i| (i, i)).or_else(|| {
            let (a, b) = name.split_once(':')?;
            Some((at(a)?, at(b)?))
        });
        found.map_or(&[], |(a, b)| &all[a.min(b)..=a.max(b)])
    }

    /// The definition `name` has when used on `s`, its own first and then the workbook's, with the
    /// sheet its references start from.
    fn name<'s>(
        &self,
        s: &'s SheetInfo,
        sheet: Option<&str>,
        name: &str,
    ) -> Option<(&'s SheetInfo, &'a DefinedNameInfo)>
    where
        'a: 's,
    {
        let s = sheet.and_then(|n| self.span(n).first()).unwrap_or(s);
        let keys = [Some(s.sheet_id), None].map(|id| (id, name.to_lowercase()));
        let key = keys.into_iter().find(|k| self.names.contains_key(k))?;
        Some((s, self.names[&key]))
    }

    /// The table a structured reference names; an empty name is the table around `at`.
    fn table(&self, sheet: u32, at: CellCoord, name: &str) -> Option<&'a TableInfo> {
        if name.is_empty() {
            let mut tables = self.sheet(sheet)?.tables.iter();
            return tables.find(|t| contains(t.range, at));
        }
        self.tables.get(&name.to_lowercase()).copied()
    }

    fn structured(&self, t: &TableInfo, spec: &str, sheet: u32, at: CellCoord) -> CellRange {
        let row = (sheet == t.sheet_id).then_some(at.row);
        let range = Spec::parse(spec).and_then(|s| s.range(t, row));
        range.unwrap_or(t.range)
    }

    /// Adds every area `f` reads, following names once, and the ends of those across sheets.
    fn collect(
        &self,
        f: &str,
        s: &SheetInfo,
        at: CellCoord,
        seen: &mut BTreeSet<NameUse>,
        out: &mut Refs,
    ) {
        // `seen` keeps the names already left behind, so it only tells at the start.
        let named = !seen.is_empty();
        let mut calls: Vec<Call> = vec![];
        let (mut ranged, mut resolved) = (false, false);
        scan(f, &s.name, |token| {
            let mut before = out.areas.len();
            let mut text = "?";
            match token {
                Token::Area {
                    sheet,
                    range,
                    text: own,
                } => {
                    // A spill has no fixed size, and a name moves relative references.
                    let [a, b] = [1, 2].map(|n| CellCoord { row: n, col: n });
                    if !own.ends_with('#') && (!named || shift_formula(own, a, b) == own) {
                        text = "&";
                    }
                    let sheets = self.span(&sheet);
                    if sheet.contains(':') {
                        let end = |s: Option<&SheetInfo>| s.map_or(0, |s| s.sheet_id);
                        (out.spans).push((end(sheets.first()), end(sheets.last())));
                    }
                    (out.areas).extend(sheets.iter().map(|s| (s.sheet_id, range)))
                }
                Token::Table { name, spec } => {
                    text = "&";
                    if let Some(t) = self.table(s.sheet_id, at, name) {
                        let r = self.structured(t, spec, s.sheet_id, at);
                        out.areas.push((t.sheet_id, r));
                    }
                }
                Token::Name { sheet, name } => {
                    if name.eq_ignore_ascii_case("TRUE") {
                        text = "1";
                    }
                    if let Some((s, n)) = self.name(s, sheet.as_deref(), name) {
                        if seen.insert((s.sheet_id, name.to_lowercase())) {
                            self.collect(&n.formula, s, at, seen, out);
                        }
                    } else if let Some(t) = self.tables.get(&name.to_lowercase()) {
                        let r = self.structured(t, "", s.sheet_id, at);
                        out.areas.push((t.sheet_id, r));
                    }
                }
                Token::Call(name) | Token::Text(name @ "(") => {
                    calls.push(Call {
                        name: name.to_ascii_uppercase(),
                        areas: before,
                        args: vec![Default::default()],
                    });
                    return None;
                }
                Token::Text(")") => {
                    let call = calls.pop();
                    let call = call.filter(|c| matches!(&*c.name, "INDIRECT" | "OFFSET"));
                    if let Some(call) = call {
                        if call.name == "INDIRECT" {
                            out.titles.extend(titles(&call.args[0].0));
                        }
                        if let Some(area) = self.literal(&call, s) {
                            // `OFFSET` does not read the cells it starts from.
                            before = call.areas;
                            out.areas.truncate(before);
                            out.areas.extend(area);
                            (text, resolved) = ("&", true);
                        } else {
                            out.computed = true;
                        }
                    }
                }
                Token::Text(",") => {
                    if let Some(c) = calls.last_mut() {
                        c.args.push(Default::default());
                    }
                    return None;
                }
                Token::Text(t) => {
                    ranged |= t == ":";
                    text = t.trim();
                }
            }
            // Spaces around a reference change nothing.
            let call = calls.last_mut().filter(|_| !text.is_empty());
            if let Some((arg, area)) = call.and_then(|c| c.args.last_mut()) {
                *arg += text;
                *area = match out.areas[before..] {
                    [one] => Some(one),
                    _ => None,
                };
            }
            None
        });
        // `A1:OFFSET(…)` reads the cells in between too.
        out.computed |= ranged && resolved;
    }

    /// The cells of `INDIRECT` with a literal A1 address, or of `OFFSET` with literal distances
    /// and sizes. `None` when only evaluating the call shows them, and no cells when the sheet
    /// does not exist.
    fn literal(&self, call: &Call, s: &SheetInfo) -> Option<Option<Area>> {
        let arg = |i: usize| call.args.get(i).map(|a| a.0.as_str());
        if call.name == "INDIRECT" {
            let text = literal_text(arg(0)?)?;
            let mut found = None;
            scan(&text, &s.name, |token| {
                if let Token::Area {
                    sheet,
                    range,
                    text: t,
                } = token
                {
                    let whole = t.len() == text.len() && !t.ends_with('#');
                    found = whole.then_some((sheet, range));
                }
                None
            });
            let (sheet, range) = found.filter(|_| matches!(arg(1), None | Some("1")))?;
            let sheet = match self.span(&sheet) {
                _ if sheet.contains(':') => return None,
                sheets => sheets.first(),
            };
            return Some(sheet.map(|s| (s.sheet_id, range)));
        }
        let (id, base) = call.args[0].1.filter(|_| arg(0) == Some("&"))?;
        let line = |start: u32, end: u32, by: usize, max: u32| {
            let number = |i: usize, default: i64| match arg(i).unwrap_or_default() {
                "" => Some(default),
                n => (n.parse::<f64>().ok())
                    .filter(|n| n.fract() == 0. && n.abs() <= f64::from(max))
                    .map(|n| n as i64),
            };
            let size = number(by + 2, i64::from(end - start) + 1)?;
            let first = i64::from(start) + number(by, 0)?;
            let last = first + size - size.signum();
            let (a, b) = (first.min(last), first.max(last));
            (size != 0 && a >= 1 && b <= i64::from(max)).then_some((a as u32, b as u32))
        };
        let rows = line(base.start.row, base.end.row, 1, CellCoord::MAX_ROW)?;
        let cols = line(base.start.col, base.end.col, 2, CellCoord::MAX_COL)?;
        let at = |row, col| CellCoord { row, col };
        let range = CellRange::new(at(rows.0, cols.0), at(rows.1, cols.1));
        Some(Some((id, range)))
    }

    /// Whether `f` can give more than one cell: a dynamic array function, a multi-cell range,
    /// an array constant or a spill reference that no enclosing function reduces. `names` keeps
    /// the answer for each name; one that is still being followed leads back to itself.
    fn spills(
        &self,
        f: &str,
        s: &SheetInfo,
        at: CellCoord,
        names: &mut BTreeMap<NameUse, bool>,
    ) -> bool {
        let mut calls: Vec<(String, usize)> = vec![];
        let mut single = false;
        let mut found = false;
        scan(f, &s.name, |token| {
            let mut area = None;
            let mut many = false;
            let mut call = None;
            match token {
                Token::Area { range, text, .. } => {
                    area = Some(range);
                    many = text.ends_with('#') || !range.is_single();
                }
                Token::Table { name, spec } => {
                    if let Some(t) = self.table(s.sheet_id, at, name) {
                        let r = self.structured(t, spec, s.sheet_id, at);
                        area = Some(r);
                        many = !r.is_single();
                    }
                }
                Token::Name { sheet, name } => {
                    many = match self.name(s, sheet.as_deref(), name) {
                        Some((s, n)) => {
                            let key = (s.sheet_id, name.to_lowercase());
                            names.get(&key).copied().unwrap_or_else(|| {
                                names.insert(key.clone(), false);
                                let many = self.spills(&n.formula, s, at, names);
                                names.insert(key, many);
                                many
                            })
                        }
                        None => self.tables.contains_key(&name.to_lowercase()),
                    }
                }
                Token::Call(name) => {
                    let name = name.to_ascii_uppercase();
                    let name = name
                        .trim_start_matches("_XLFN.")
                        .trim_start_matches("_XLWS.");
                    many = ARRAYS.split(' ').any(|a| a == name);
                    call = Some(name.to_owned());
                }
                Token::Text(t) => match t.chars().next() {
                    Some('(') => call = Some(String::new()),
                    Some(')') => drop(calls.pop()),
                    Some(',') => {
                        if let Some(c) = calls.last_mut() {
                            c.1 += 1;
                        }
                    }
                    Some('{') => many = t.contains([',', ';']),
                    // An error literal is longer.
                    Some('#') => many = t.len() == 1,
                    Some('@') => {
                        single = true;
                        return None;
                    }
                    _ => {}
                },
            }
            if many && !single && !calls.iter().any(|(n, arg)| reduces(n, *arg, area)) {
                found = true;
            }
            single = false;
            calls.extend(call.map(|c| (c, 0)));
            None
        });
        found
    }

    fn unresolved(&self, key: Key, dirty: &BTreeSet<Key>) -> bool {
        dirty.contains(&key) || self.cell(key).is_some_and(uncached)
    }

    /// Whether a new evaluation of `a` can write `q`: its own cell, a stored follower, or a
    /// blank cell with neither content nor a merge between them. The followers of other
    /// unresolved dynamic arrays do not block.
    fn is_spill_target(&self, a: &Anchor, q: CellCoord, dirty: &BTreeSet<Key>) -> bool {
        let (id, at) = a.at;
        if q == at || contains(a.stored, q) {
            return true;
        }
        let Some(d) = self
            .sheet(id)
            .filter(|_| q.row >= at.row && q.col >= at.col)
        else {
            return false;
        };
        let path = CellRange { start: at, end: q };
        let rest = beside(path, at);
        let merged = |m: &CellRange| rest.iter().any(|&r| intersects(*m, r));
        if d.view.merges.iter().any(merged) {
            return false;
        }
        !d.cells_in(path).any(|c| {
            filled(c)
                && c.coord != at
                && !contains(a.stored, c.coord)
                && !(c.formula.is_none()
                    && self.arrays.iter().any(|&(k, r, dynamic)| {
                        dynamic && k.0 == id && contains(r, c.coord) && self.unresolved(k, dirty)
                    }))
        })
    }

    /// Whether `a` can spill into `area`. A path to any blank cell crosses the nearest one.
    fn reaches(&self, a: &Anchor, area: CellRange, dirty: &BTreeSet<Key>) -> bool {
        let at = a.at.1;
        if intersects(a.stored, area) {
            return true;
        }
        let near = CellCoord {
            row: at.row.max(area.start.row),
            col: at.col.max(area.start.col),
        };
        contains(area, near) && self.is_spill_target(a, near, dirty)
    }

    /// Cells whose content differs from `old`, and the formulas that are [`Self::redefined`].
    pub(crate) fn changes(&self, old: &XlsxWorkbook) -> BTreeSet<Key> {
        let changed = crate::raw::changed_cells(old, self.wb).into_iter();
        let mut dirty: BTreeSet<Key> = changed.map(|(id, _, c)| (id, c)).collect();
        for s in &self.wb.info.sheets {
            if !old.parsed.contains_key(&s.part_path) {
                let cells = self.wb.parsed[&s.part_path].cells.iter();
                dirty.extend(cells.map(|c| (s.sheet_id, c.coord)));
            }
        }
        dirty.extend(self.redefined(old));
        dirty
    }

    /// Formulas whose names, tables, hidden rows or sheets between two others changed.
    pub(crate) fn redefined(&self, old: &XlsxWorkbook) -> BTreeSet<Key> {
        let within = |wb: &XlsxWorkbook, (a, b): (u32, u32)| -> Vec<u32> {
            let ids: Vec<u32> = wb.info.sheets.iter().map(|s| s.sheet_id).collect();
            let at = |id| ids.iter().position(|&i| i == id);
            let (Some(a), Some(b)) = (at(a), at(b)) else {
                return vec![];
            };
            ids[a.min(b)..=a.max(b)].to_vec()
        };
        let mut dirty: BTreeSet<Key> = (self.spans.iter())
            .filter(|(_, ends)| ends.iter().any(|&e| within(old, e) != within(self.wb, e)))
            .map(|(k, _)| *k)
            .collect();
        let mut renamed: BTreeSet<String> = BTreeSet::new();
        let (new, old_names) = (&self.wb.defined_names, &old.defined_names);
        for (a, b) in [(new, old_names), (old_names, new)] {
            let changed = a.iter().filter(|n| !b.contains(n));
            renamed.extend(changed.map(|n| n.name.to_lowercase()));
        }
        let shape = |t: &TableInfo| {
            let columns: Vec<_> = t.columns.iter().map(|c| c.name.clone()).collect();
            let rows = (t.header_rows, t.totals_rows);
            (t.name.to_lowercase(), t.sheet_id, t.range, rows, columns)
        };
        let tables = |wb: &XlsxWorkbook| -> Vec<_> {
            wb.parsed
                .values()
                .flat_map(|d| &d.tables)
                .map(shape)
                .collect()
        };
        let before = tables(old);
        let changed = tables(self.wb).into_iter().filter(|t| !before.contains(t));
        let resized: BTreeSet<String> = changed.map(|t| t.0).collect();
        if !resized.is_empty() {
            // A formula can also reach a table through a name, or without naming it.
            let old = Graph::new(old);
            let moved = (self.formulas.iter()).filter(|(k, r)| old.formulas.get(k) != Some(r));
            dirty.extend(moved.map(|(k, _)| *k));
        }
        let hidden = self.wb.info.sheets.iter().any(|s| {
            old.parsed.get(&s.part_path).is_some_and(|o| {
                o.view.hidden_rows != self.wb.parsed[&s.part_path].view.hidden_rows
            })
        });
        // `INDIRECT` names a sheet in text, which no edit rewrites.
        let sheets = |wb: &XlsxWorkbook| -> BTreeSet<(Option<String>, String)> {
            let sheets = wb.info.sheets.iter();
            (sheets.map(|s| (Some(s.name.to_lowercase()), s.part_path.clone()))).collect()
        };
        let moved = &sheets(old) ^ &sheets(self.wb);
        let mut titled: BTreeSet<Option<String>> = moved.into_iter().map(|s| s.0).collect();
        if !titled.is_empty() {
            titled.insert(None);
        }
        let named = self.titles.iter().filter(|(_, t)| !t.is_disjoint(&titled));
        dirty.extend(named.map(|(k, _)| *k));
        if !renamed.is_empty() || !resized.is_empty() || hidden {
            for &key in self.formulas.keys() {
                let f = self
                    .cell(key)
                    .and_then(|c| c.formula.as_deref())
                    .unwrap_or_default();
                let lower = f.to_lowercase();
                let holds = |names: &BTreeSet<String>| names.iter().any(|n| lower.contains(n));
                // The areas of a formula leave out what `INDIRECT` reads.
                if hidden && visibility_formula(f)
                    || holds(&renamed)
                    || lower.contains("indirect(") && holds(&resized)
                {
                    dirty.insert(key);
                }
            }
        }
        dirty
    }

    /// Cells and merges of `old` that no longer block a spill.
    pub(crate) fn freed(&self, old: &XlsxWorkbook) -> Vec<Area> {
        let mut out = vec![];
        for a in self.anchors.iter().map(|a| a.at.0).collect::<BTreeSet<_>>() {
            let Some(d) = self.sheet(a) else { continue };
            let Some(o) = old.info.sheets.iter().find(|s| s.sheet_id == a) else {
                continue;
            };
            let o = &old.parsed[&o.part_path];
            let blank = |c: &&RawCell| filled(c) && !d.cell(c.coord).is_some_and(filled);
            out.extend((o.cells.iter().filter(blank)).map(|c| (a, CellRange::single(c.coord))));
            let gone = o.view.merges.iter().filter(|m| !d.view.merges.contains(m));
            out.extend(gone.map(|&m| (a, m)));
        }
        out
    }

    /// Extends `dirty` to everything that depends on it. `resolved` formulas already have
    /// their new value and pass nothing on unless they are in `dirty` themselves.
    pub(crate) fn spread(
        &self,
        dirty: &mut BTreeSet<Key>,
        freed: &[Area],
        resolved: &BTreeSet<Key>,
    ) {
        loop {
            let before = dirty.len();
            let mut opened = freed.to_vec();
            for (key, r, dynamic) in &self.arrays {
                if dirty.contains(key) && !resolved.contains(key) {
                    let cells = self.sheet(key.0).into_iter().flat_map(|d| d.cells_in(*r));
                    dirty.extend(
                        cells
                            .filter(|c| c.formula.is_none())
                            .map(|c| (key.0, c.coord)),
                    );
                    if *dynamic {
                        opened.push((key.0, *r));
                    }
                }
            }
            // A blocked or never evaluated anchor spills once its path is clear.
            for a in &self.anchors {
                let waiting = self.cell(a.at).is_some_and(|c| {
                    uncached(c) || c.t.as_deref() == Some("e") && c.v.as_deref() == Some("#SPILL!")
                });
                if waiting && !dirty.contains(&a.at) && !resolved.contains(&a.at) {
                    let open = opened.iter().any(|&(id, r)| {
                        id == a.at.0
                            && (beside(r, a.at.1).into_iter()).any(|r| self.reaches(a, r, dirty))
                    });
                    if open {
                        dirty.insert(a.at);
                    }
                }
            }
            let live: Vec<_> = (self.anchors.iter())
                .filter(|a| dirty.contains(&a.at) && !resolved.contains(&a.at))
                .collect();
            let spanned = (self.spans.keys()).any(|k| dirty.contains(k) && !resolved.contains(k));
            for (key, refs) in &self.formulas {
                if dirty.contains(key) || resolved.contains(key) {
                    continue;
                }
                let hit = spanned && self.computed.contains(key)
                    || refs.iter().any(|&(id, r)| {
                        (dirty.range((id, r.start)..=(id, r.end))).any(|&(_, c)| contains(r, c))
                            || (live.iter()).any(|a| a.at.0 == id && self.reaches(a, r, dirty))
                    });
                if hit {
                    dirty.insert(*key);
                }
            }
            if dirty.len() == before {
                return;
            }
        }
    }

    /// Whether `key` itself reads a cell of `dirty`.
    #[cfg(feature = "calc")]
    pub(crate) fn touched(&self, key: Key, dirty: &BTreeSet<Key>) -> bool {
        self.formulas[&key].iter().any(|&(id, r)| {
            (dirty.range((id, r.start)..=(id, r.end))).any(|&(_, c)| contains(r, c))
        })
    }

    /// Everything `areas` read, following every reference.
    pub(crate) fn reads(&self, areas: Vec<Area>, dirty: &BTreeSet<Key>) -> Reads {
        let mut out = Reads::default();
        let mut seen = BTreeSet::new();
        let mut stack = areas;
        while let Some((id, r)) = stack.pop() {
            if !seen.insert((id, r.start, r.end)) {
                continue;
            }
            let Some(d) = self.sheet(id) else { continue };
            let mut found: Vec<Key> = (d.cells_in(r))
                .filter(|c| c.formula.is_some())
                .map(|c| (id, c.coord))
                .collect();
            for &(key, stored, _) in self.arrays.iter().filter(|a| a.0 .0 == id) {
                if !intersects(stored, r) {
                    continue;
                }
                found.push(key);
                // A follower that was removed has no value to read either.
                let shared =
                    |a: (u32, u32), b: (u32, u32)| (a.1.min(b.1) - a.0.max(b.0) + 1) as usize;
                let rows = shared((stored.start.row, stored.end.row), (r.start.row, r.end.row));
                let cols = shared((stored.start.col, stored.end.col), (r.start.col, r.end.col));
                let kept = d
                    .cells_in(stored)
                    .filter(|c| filled(c) && contains(r, c.coord));
                if kept.count() < rows * cols {
                    out.unresolved.insert(key);
                }
            }
            for a in self.anchors.iter().filter(|a| a.at.0 == id) {
                if self.unresolved(a.at, dirty) && self.reaches(a, r, dirty) {
                    found.push(a.at);
                }
            }
            for key in found {
                if out.formulas.insert(key) {
                    if self.unresolved(key, dirty) {
                        out.unresolved.insert(key);
                    }
                    stack.extend(&self.formulas[&key]);
                }
            }
        }
        out
    }

    /// Stored results to clear for `dirty`: formulas and the followers of their arrays.
    pub(crate) fn caches(&self, dirty: &BTreeSet<Key>) -> BTreeSet<Key> {
        let mut out: BTreeSet<_> = (dirty.iter().copied())
            .filter(|k| self.formulas.contains_key(k))
            .collect();
        for &(key, r, _) in self.arrays.iter().filter(|a| dirty.contains(&a.0)) {
            let cells = self.sheet(key.0).into_iter().flat_map(|d| d.cells_in(r));
            out.extend(cells.filter(|c| c.coord != key.1).map(|c| (key.0, c.coord)));
        }
        out
    }

    /// Formulas whose value depends on which rows are hidden.
    pub(crate) fn visibility(&self) -> BTreeSet<Key> {
        let reads = |k: &&Key| {
            self.cell(**k)
                .and_then(|c| c.formula.as_deref())
                .is_some_and(visibility_formula)
        };
        self.formulas.keys().filter(reads).copied().collect()
    }

    /// The [`uncached_totals`] and what depends on them, except for references across sheets.
    #[cfg(feature = "calc")]
    pub(crate) fn missing_totals(&self, edits: &[XlsxEdit]) -> BTreeSet<Key> {
        let mut out = uncached_totals(self.wb, edits);
        self.spread(&mut out, &[], &BTreeSet::new());
        out.retain(|k| self.span_read_by(&BTreeSet::from([*k])).is_none());
        out
    }

    /// Stored results outside `targets` that are out of date because of `changed`, once
    /// `targets` have new results and `updated` cells are written.
    #[cfg(feature = "calc")]
    pub(crate) fn outdated(
        &self,
        mut changed: BTreeSet<Key>,
        freed: &[Area],
        targets: &BTreeSet<Key>,
        updated: &BTreeSet<Key>,
    ) -> Vec<Key> {
        changed.extend(updated);
        self.spread(&mut changed, freed, targets);
        changed.retain(|k| !targets.contains(k));
        (self.caches(&changed).into_iter())
            .filter(|k| !updated.contains(k))
            .filter(|&k| (self.cell(k)).is_some_and(|c| c.v.is_some() || c.inline.is_some()))
            .collect()
    }

    /// A formula with a reference across sheets that evaluating `targets` would evaluate too.
    fn span_read_by(&self, targets: &BTreeSet<Key>) -> Option<Key> {
        if self.spans.is_empty() {
            return None;
        }
        let areas = targets.iter().map(|k| (k.0, CellRange::single(k.1)));
        let read = self.reads(areas.collect(), targets).formulas;
        read.into_iter().find(|k| self.spans.contains_key(k))
    }
}

/// Formulas without a result in the totals rows of the tables on the sheets where `edits` hide
/// or show rows.
pub(crate) fn uncached_totals(wb: &XlsxWorkbook, edits: &[XlsxEdit]) -> BTreeSet<Key> {
    let mut out = BTreeSet::new();
    for e in edits {
        let (XlsxEdit::Filter(
            FilterEdit::Toggle { sheet_id: id, .. }
            | FilterEdit::SetColumn { sheet_id: id, .. }
            | FilterEdit::ClearAllColumns { sheet_id: id, .. }
            | FilterEdit::Reapply { sheet_id: id, .. },
        )
        | XlsxEdit::Rows(
            AxisEdit::SetHidden { sheet_id: id, .. } | AxisEdit::SetCollapsed { sheet_id: id, .. },
        )) = e
        else {
            continue;
        };
        let Some(s) = wb.info.sheets.iter().find(|s| s.sheet_id == *id) else {
            continue;
        };
        let d = &wb.parsed[&s.part_path];
        for t in d.tables.iter().filter(|t| t.totals_rows > 0) {
            let first = (t.range.end.row + 1).saturating_sub(t.totals_rows);
            let cells = d.cells_in(t.range).filter(|c| c.coord.row >= first);
            out.extend(cells.filter(|c| uncached(c)).map(|c| (*id, c.coord)));
        }
    }
    out
}

/// Brings the results a sort or filter is about to read from `keys` up to date. Returns the
/// workbook with the new results, or `None` when all of them are current. Without an engine, or
/// in a deferred batch, a result that is not current is an error: guessing it, or how far an
/// array spills, would move or hide the wrong rows.
pub(crate) fn refresh_keys(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    keys: Vec<Area>,
    opts: EditOptions,
) -> Result<Option<XlsxWorkbook>, XlsxError> {
    if keys.is_empty() || wb.info.sheets.iter().all(|s| s.formula_count == 0) {
        return Ok(None);
    }
    let graph = Graph::new(wb);
    let none = BTreeSet::new();
    let (roots, freed) = match &w.keys.base {
        Some(base) => (graph.changes(base), graph.freed(base)),
        None => Default::default(),
    };
    let mut dirty = roots.clone();
    if !dirty.is_empty() {
        // Any change may be what a computed reference reads.
        dirty.extend(&graph.computed);
    }
    graph.spread(&mut dirty, &freed, &none);
    let reads = graph.reads(keys, &dirty);
    if reads.unresolved.is_empty() {
        return Ok(None);
    }
    // Results derived from a missing one are out of date as well.
    dirty.extend(&reads.unresolved);
    graph.spread(&mut dirty, &freed, &none);
    let targets: BTreeSet<_> = reads.formulas.intersection(&dirty).copied().collect();
    let (blocked, detail) = if w.keys.defer || cfg!(not(feature = "calc")) {
        let detail = "the sort or filter reads it before it is recalculated; \
                      recalculate the workbook or run the edit without deferring";
        (reads.unresolved.first().copied(), detail)
    } else {
        let detail =
            "the sort or filter reads a reference across sheets, which only Excel computes";
        let span = graph.spans.keys().find(|k| dirty.contains(k));
        let span = span.filter(|_| !reads.formulas.is_disjoint(&graph.computed));
        (graph.span_read_by(&targets).or(span.copied()), detail)
    };
    if let Some((id, at)) = blocked {
        let s = wb.info.sheets.iter().find(|s| s.sheet_id == id);
        return Err(XlsxError::UncomputableFormula {
            sheet: s.map_or_else(|| id.to_string(), |s| s.name.clone()),
            coord: at.to_a1(),
            detail: detail.into(),
        });
    }
    #[cfg(not(feature = "calc"))]
    {
        let _ = (roots, opts);
        Ok(None)
    }
    #[cfg(feature = "calc")]
    {
        let mut diff = crate::calc::evaluate_scoped(wb, w, &graph, targets.clone())?;
        let updated: BTreeSet<Key> = (diff.updates.iter().map(|u| (u.sheet_id, u.coord)))
            .chain(diff.cleared_spills.iter().copied())
            .collect();
        let stale = graph.outdated(roots, &freed, &targets, &updated);
        w.keys.cleared.retain(|k| !updated.contains(k));
        w.keys.cleared.extend(&stale);
        w.keys.written.retain(|k| !targets.contains(k));
        let updates = stale
            .into_iter()
            .map(|(id, c)| crate::patch::cache(id, c, None));
        diff.updates.extend(updates);
        wb.write_results(w, &diff, opts)?;
        let next = crate::reader::reload_working(wb, w, &w.dirty, w.sst_items_changed)?;
        w.keys.base = Some(next.share(w)?);
        Ok(Some(next))
    }
}
