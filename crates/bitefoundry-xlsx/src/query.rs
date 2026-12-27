//! Searches a workbook by row conditions such as `Sheet1!row[Salary > 5000 and Dept = "Eng"]`
//! or cell conditions such as `cell[has=formula and value>0]`. It reads only what
//! [`XlsxWorkbook::read_sheet`] and [`XlsxWorkbook::style_at`] show, so hidden formulas stay
//! hidden.
use crate::coords::{range_text, same};
use crate::{types::*, XlsxWorkbook};
use std::cmp::Ordering;
use std::collections::{BTreeMap, BTreeSet};

type Result<T, E = XlsxError> = std::result::Result<T, E>;

#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct QueryRequest {
    /// `row[...]` or `cell[...]`, optionally after `Sheet1!`.
    pub query: String,
    /// The sheet to search when `query` names none. All sheets otherwise.
    #[cfg_attr(feature = "serde", serde(default))]
    pub sheet: Option<String>,
    /// The row with the column names of a `row` query. By default they come from each table with
    /// these columns, or else from the first row that is not empty.
    #[cfg_attr(feature = "serde", serde(default))]
    pub header_row: Option<u32>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub limit: Option<usize>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub offset: usize,
}

/// A row, with its cells that are not empty, or a single cell.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct QueryMatch {
    pub sheet: String,
    pub address: String,
    pub cells: Vec<CellData>,
}

/// One page of matches in tab, row and column order.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct QueryResult {
    pub matches: Vec<QueryMatch>,
    pub total: usize,
    pub offset: usize,
    pub limit: Option<usize>,
    /// The offset of the next page, if there is one.
    pub next_offset: Option<usize>,
}

fn error<T>(detail: impl Into<String>) -> Result<T> {
    Err(XlsxError::InvalidQuery(detail.into()))
}

#[derive(Debug, Clone, PartialEq)]
enum Token {
    /// Unquoted text: a name, a number, `and` or `or`.
    Word(String),
    Quoted(String),
    Op(Op),
    Open,
    Close,
}

#[derive(Debug, Clone, Copy, PartialEq)]
enum Op {
    Eq,
    Ne,
    Gt,
    Ge,
    Lt,
    Le,
    Like,
}

fn tokens(s: &str) -> Result<Vec<Token>> {
    let mut out = vec![];
    let mut rest = s.trim_start();
    while let Some(c) = rest.chars().next() {
        let ops = [
            ("!=", Op::Ne),
            (">=", Op::Ge),
            ("<=", Op::Le),
            ("~=", Op::Like),
            ("=", Op::Eq),
            (">", Op::Gt),
            ("<", Op::Lt),
        ];
        if let Some((text, op)) = ops.iter().find(|(text, _)| rest.starts_with(text)) {
            out.push(Token::Op(*op));
            rest = &rest[text.len()..];
        } else if c == '(' || c == ')' {
            out.push(if c == '(' { Token::Open } else { Token::Close });
            rest = &rest[1..];
        } else if c == '"' {
            // A doubled quote stands for one, as in a formula.
            let mut text = String::new();
            let mut chars = rest[1..].char_indices().peekable();
            let end = loop {
                match chars.next() {
                    Some((_, '"')) if chars.peek().is_some_and(|c| c.1 == '"') => {
                        chars.next();
                        text.push('"');
                    }
                    Some((i, '"')) => break i + 2,
                    Some((_, c)) => text.push(c),
                    None => return error("a quoted text has no closing quote"),
                }
            };
            out.push(Token::Quoted(text));
            rest = &rest[end..];
        } else {
            let stop = |c: char| c.is_whitespace() || "=!<>~()\"".contains(c);
            let end = rest.find(stop).unwrap_or(rest.len());
            if end == 0 {
                return error(format!("unexpected {c:?}"));
            }
            out.push(Token::Word(rest[..end].to_owned()));
            rest = &rest[end..];
        }
        rest = rest.trim_start();
    }
    Ok(out)
}

/// A condition in postfix order, so that nesting costs no stack.
#[derive(Debug)]
enum Step {
    Test(Test),
    And,
    Or,
}

#[derive(Debug)]
struct Test {
    field: String,
    op: Op,
    value: CellValue,
}

fn parse(s: &str) -> Result<Vec<Step>> {
    let mut out = vec![];
    // `None` is an open parenthesis.
    let mut pending: Vec<Option<Step>> = vec![];
    let mut tokens = tokens(s)?.into_iter();
    loop {
        let field = match tokens.next() {
            Some(Token::Open) => {
                pending.push(None);
                continue;
            }
            Some(Token::Word(s) | Token::Quoted(s)) => s,
            _ => return error("expected a condition such as Name = \"text\""),
        };
        let Some(Token::Op(op)) = tokens.next() else {
            return error(format!(
                "expected an operator after {field:?}; put a name with spaces in quotes"
            ));
        };
        let value = match tokens.next() {
            Some(Token::Quoted(s)) => CellValue::Text(s),
            Some(Token::Word(s)) => match s.parse::<f64>() {
                Ok(n) if n.is_finite() => CellValue::Number(n),
                _ if s.eq_ignore_ascii_case("true") => CellValue::Bool(true),
                _ if s.eq_ignore_ascii_case("false") => CellValue::Bool(false),
                _ => CellValue::Text(s),
            },
            _ => return error(format!("expected a value to compare {field:?} with")),
        };
        out.push(Step::Test(Test { field, op, value }));
        // After a condition come closing parentheses, then `and`, `or` or the end.
        let joined = loop {
            match tokens.next() {
                Some(Token::Close) => loop {
                    match pending.pop() {
                        Some(Some(step)) => out.push(step),
                        Some(None) => break,
                        None => return error("unexpected )"),
                    }
                },
                Some(Token::Word(s)) if s.eq_ignore_ascii_case("and") => break Some(Step::And),
                Some(Token::Word(s)) if s.eq_ignore_ascii_case("or") => break Some(Step::Or),
                None => break None,
                _ => return error("expected and, or, or the end after a condition"),
            }
        };
        // `and` binds tighter than `or`.
        let is_or = !matches!(joined, Some(Step::And));
        while pending.last().is_some_and(|p| match p {
            Some(Step::Or) => is_or,
            Some(_) => true,
            None => false,
        }) {
            out.extend(pending.pop().flatten());
        }
        match joined {
            Some(step) => pending.push(Some(step)),
            None if pending.is_empty() => return Ok(out),
            None => return error("a parenthesis is not closed"),
        }
    }
}

fn holds(steps: &[Step], test: impl Fn(&Test) -> bool) -> bool {
    let mut stack = vec![];
    for step in steps {
        let value = match step {
            Step::Test(t) => test(t),
            Step::And | Step::Or => {
                let (b, a) = (stack.pop() == Some(true), stack.pop() == Some(true));
                if matches!(step, Step::And) {
                    a && b
                } else {
                    a || b
                }
            }
        };
        stack.push(value);
    }
    stack.pop() == Some(true)
}

/// Compares by type: text is never equal to a number that looks the same.
fn compare(cell: &CellValue, op: Op, value: &CellValue) -> bool {
    fn text(v: &CellValue) -> String {
        match v {
            CellValue::Empty => String::new(),
            CellValue::Number(n) => n.to_string(),
            CellValue::Text(s) | CellValue::Error(s) => s.clone(),
            CellValue::Bool(b) => b.to_string().to_uppercase(),
        }
    }
    if op == Op::Like {
        return (text(cell).to_lowercase()).contains(&text(value).to_lowercase());
    }
    let order = match (cell, value) {
        (CellValue::Number(a), CellValue::Number(b)) => a.partial_cmp(b),
        (CellValue::Bool(a), CellValue::Bool(b)) => Some(a.cmp(b)),
        (CellValue::Text(a) | CellValue::Error(a), CellValue::Text(b)) => Some(a.cmp(b)),
        (CellValue::Empty, CellValue::Text(b)) if b.is_empty() => Some(Ordering::Equal),
        _ => None,
    };
    match op {
        Op::Eq => order == Some(Ordering::Equal),
        Op::Ne => order != Some(Ordering::Equal),
        Op::Gt => order == Some(Ordering::Greater),
        Op::Ge => order.is_some_and(Ordering::is_ge),
        Op::Lt => order == Some(Ordering::Less),
        Op::Le => order.is_some_and(Ordering::is_le),
        Op::Like => unreachable!(),
    }
}

/// Splits `Sheet1!row[condition]` into the sheet, `row` or `cell`, and the condition.
fn split(query: &str) -> Result<(Option<String>, bool, &str)> {
    let query = query.trim();
    let (sheet, rest) = if let Some(quoted) = query.strip_prefix('\'') {
        let end = quoted.find("'!");
        let end = end.map_or_else(|| error("a quoted sheet name ends with '!"), Ok)?;
        (Some(quoted[..end].replace("''", "'")), &quoted[end + 2..])
    } else {
        // A `!` after the bracket belongs to the condition.
        match query.split_once('!').filter(|(s, _)| !s.contains('[')) {
            Some((sheet, rest)) => (Some(sheet.trim().to_owned()), rest),
            None => (None, query),
        }
    };
    let rest = rest.trim();
    let body = rest
        .split_once('[')
        .and_then(|(kind, s)| Some((kind.trim(), s.strip_suffix(']')?)));
    match body {
        Some((kind, s)) if kind.eq_ignore_ascii_case("row") => Ok((sheet, true, s)),
        Some((kind, s)) if kind.eq_ignore_ascii_case("cell") => Ok((sheet, false, s)),
        _ => error("expected row[...] or cell[...]"),
    }
}

/// Tests a cell with this value, visible formula and weight. `None` when `t` names no property of
/// a cell or compares it with something it cannot be.
fn cell_test(value: &CellValue, formula: Option<&str>, bold: bool, t: &Test) -> Option<bool> {
    let equal = |same: bool| match t.op {
        Op::Eq => Some(same),
        Op::Ne => Some(!same),
        _ => None,
    };
    // A formula may be given with its equals sign.
    let word = match &t.value {
        CellValue::Text(s) => s.strip_prefix('=').unwrap_or(s).to_owned(),
        CellValue::Number(n) => n.to_string(),
        CellValue::Bool(b) => b.to_string(),
        _ => String::new(),
    };
    match t.field.to_lowercase().as_str() {
        "value" => Some(compare(value, t.op, &t.value)),
        "has" if same(&word, "formula") => equal(formula.is_some()),
        "bold" => matches!(t.value, CellValue::Bool(_))
            .then(|| equal(t.value == CellValue::Bool(bold)))?,
        "formula" => Some(match formula {
            Some(f) => compare(&CellValue::Text(f.into()), t.op, &CellValue::Text(word)),
            None => t.op == Op::Ne,
        }),
        "type" => {
            let kinds = ["empty", "number", "text", "bool", "error"];
            let kind = match value {
                CellValue::Empty => 0,
                CellValue::Number(_) => 1,
                CellValue::Text(_) => 2,
                CellValue::Bool(_) => 3,
                CellValue::Error(_) => 4,
            };
            let wanted = kinds.iter().position(|k| same(k, &word))?;
            equal(wanted == kind)
        }
        _ => None,
    }
}

fn shows(c: &CellData) -> bool {
    c.value != CellValue::Empty || c.formula.is_some()
}

/// Column names in order, and the rows below them.
struct Block {
    columns: Vec<(String, u32)>,
    rows: CellRange,
}

impl Block {
    fn column(&self, name: &str) -> Option<u32> {
        let found = self
            .columns
            .iter()
            .find(|(n, _)| same(n.trim(), name.trim()));
        found.map(|c| c.1)
    }
}

/// Where a `row` query looks on one sheet: nowhere if a column is missing.
fn blocks(
    tables: &[TableInfo],
    grid: &SheetGridData,
    header_row: Option<u32>,
    fields: &BTreeSet<&str>,
) -> Vec<Block> {
    let complete = |b: &Block| fields.iter().all(|f| b.column(f).is_some());
    if header_row.is_none() {
        let tables = tables.iter().filter(|t| same(&t.sheet, &grid.name));
        let tables = tables.map(|t| {
            let mut rows = t.range;
            rows.start.row += t.header_rows;
            rows.end.row = rows.end.row.saturating_sub(t.totals_rows);
            let names = t.columns.iter().map(|c| c.name.clone());
            Block {
                columns: names.zip(rows.start.col..).collect(),
                rows,
            }
        });
        let found: Vec<_> = tables.filter(complete).collect();
        if !found.is_empty() {
            return found;
        }
    }
    let first = || grid.cells.values().find(|c| shows(c)).map(|c| c.coord.row);
    let Some(header) = header_row.or_else(first) else {
        return vec![];
    };
    let cells = grid.cells.range((header, 0)..=(header, u32::MAX));
    let names = cells.filter(|(_, c)| !c.display.is_empty());
    let block = Block {
        columns: names.map(|(k, c)| (c.display.clone(), k.1)).collect(),
        rows: CellRange {
            start: CellCoord {
                row: header.saturating_add(1),
                col: 1,
            },
            end: CellCoord {
                row: grid.max_row,
                col: grid.max_col,
            },
        },
    };
    Some(block).filter(complete).into_iter().collect()
}

impl XlsxWorkbook {
    /// Finds the rows or cells that meet the condition in `request`.
    pub fn query_workbook(&self, request: &QueryRequest) -> Result<QueryResult> {
        let (prefix, by_row, condition) = split(&request.query)?;
        let steps = parse(condition)?;
        let tests = || {
            steps.iter().filter_map(|s| match s {
                Step::Test(t) => Some(t),
                _ => None,
            })
        };
        if !by_row {
            for t in tests() {
                if cell_test(&CellValue::Empty, None, false, t).is_none() {
                    return error(format!("a cell has no {:?} to compare like this", t.field));
                }
            }
        }
        let fields: BTreeSet<&str> = tests().map(|t| t.field.as_str()).collect();
        let sheet = prefix.as_ref().or(request.sheet.as_ref());
        let names = self.info().sheets.iter().map(|s| &s.name);
        let names: Vec<_> = names.filter(|n| sheet.is_none_or(|s| same(s, n))).collect();
        if let Some(sheet) = sheet.filter(|_| names.is_empty()) {
            return Err(XlsxError::SheetNotFound(sheet.clone()));
        }
        let tables = self.tables();
        let end = request.limit.map(|l| request.offset.saturating_add(l));
        let mut matches = vec![];
        let mut total = 0;
        let mut add = |found: QueryMatch| {
            if total >= request.offset && end.is_none_or(|end| total < end) {
                matches.push(found);
            }
            total += 1;
        };
        let mut searched = false;
        for name in names {
            let grid = self.read_sheet(name)?;
            if !by_row {
                for c in grid.cells.values().filter(|c| shows(c)) {
                    let bold = self.style_at(c.style_index).font.bold;
                    let test = |t: &Test| cell_test(&c.value, c.formula.as_deref(), bold, t);
                    if holds(&steps, |t| test(t) == Some(true)) {
                        add(QueryMatch {
                            sheet: name.clone(),
                            address: c.coord.to_a1(),
                            cells: vec![c.clone()],
                        });
                    }
                }
                continue;
            }
            let mut rows = BTreeMap::new();
            for block in blocks(&tables, &grid, request.header_row, &fields) {
                searched = true;
                let r = block.rows;
                for row in r.start.row..=r.end.row {
                    let cells = grid.cells.range((row, r.start.col)..=(row, r.end.col));
                    let cells: Vec<_> = cells.map(|(_, c)| c).filter(|c| shows(c)).collect();
                    let value = |t: &Test| {
                        let col = block.column(&t.field).expect("checked with the header");
                        let cell = grid.cells.get(&(row, col));
                        compare(cell.map_or(&CellValue::Empty, |c| &c.value), t.op, &t.value)
                    };
                    if !cells.is_empty() && holds(&steps, value) {
                        let mut at = r;
                        (at.start.row, at.end.row) = (row, row);
                        rows.insert((row, r.start.col), (at, cells));
                    }
                }
            }
            for (at, cells) in rows.into_values() {
                add(QueryMatch {
                    sheet: name.clone(),
                    address: range_text(at),
                    cells: cells.into_iter().cloned().collect(),
                });
            }
        }
        if by_row && !searched {
            let fields: Vec<_> = fields.into_iter().collect();
            return error(format!("no header has the columns {}", fields.join(", ")));
        }
        let next = request.offset.saturating_add(matches.len());
        Ok(QueryResult {
            // An empty page leads nowhere: its next offset would be its own.
            next_offset: (next < total && !matches.is_empty()).then_some(next),
            matches,
            total,
            offset: request.offset,
            limit: request.limit,
        })
    }
}
