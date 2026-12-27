//! Reference transformations shared by structural edits and shared-formula expansion.
use crate::types::*;
use std::collections::BTreeMap;

#[derive(Debug, Clone)]
pub enum TransformKind {
    AxisInsert {
        target_sheet: String,
        is_row: bool,
        index: u32,
        count: u32,
    },
    AxisDelete {
        target_sheet: String,
        is_row: bool,
        index: u32,
        count: u32,
    },
    CopyOffset {
        row_delta: i64,
        col_delta: i64,
    },
    MoveRange {
        src_sheet: String,
        src_range: CellRange,
        dst_sheet: String,
        dst_origin: CellCoord,
        same_sheet_internal_shift: bool,
    },
    ShiftBlock {
        target_sheet: String,
        /// The cells inserted or deleted. Only what lies within their rows or columns moves.
        range: CellRange,
        direction: ShiftDirection,
    },
    SortRows {
        target_sheet: String,
        range: CellRange,
        row_map: BTreeMap<u32, u32>,
        is_inside_sort_range: bool,
    },
    RenameSheet {
        old_name: String,
        new_name: String,
    },
    DeleteSheet {
        sheet_name: String,
    },
}
use TransformKind::*;

pub(crate) fn same(a: &str, b: &str) -> bool {
    a.eq_ignore_ascii_case(b) || a.to_lowercase() == b.to_lowercase()
}

pub(crate) fn validate_sheet_name(
    name: &str,
    existing: &[String],
    ignore_name: Option<&str>,
) -> Result<(), XlsxError> {
    crate::xml_util::validate_xml10_str("sheet", name)?;
    if !(1..=31).contains(&name.chars().count())
        || name.contains([':', '\\', '/', '?', '*', '[', ']'])
        || name.starts_with('\'')
        || name.ends_with('\'')
        || existing
            .iter()
            .any(|s| same(s, name) && !ignore_name.is_some_and(|i| same(i, s)))
    {
        return Err(XlsxError::UnsupportedStructuralOp(format!(
            "invalid or duplicate sheet name {name:?}"
        )));
    }
    Ok(())
}

pub(crate) fn format_sheet_prefix(sheet: &str) -> String {
    let plain = sheet.split(':').all(|s| {
        s.starts_with(|c: char| c.is_alphabetic() || c == '_')
            && s.chars()
                .all(|c| c.is_alphanumeric() || matches!(c, '_' | '.'))
            && CellCoord::from_a1(s).is_none()
            && !matches!(s, "R" | "C" | "r" | "c")
            && !s.to_ascii_uppercase().strip_prefix('R').is_some_and(|r| {
                r.split_once('C')
                    .is_some_and(|(a, b)| a.parse::<u32>().is_ok() && b.parse::<u32>().is_ok())
            })
    });
    if plain {
        format!("{sheet}!")
    } else {
        format!("'{}'!", sheet.replace('\'', "''"))
    }
}

pub(crate) fn contains(r: CellRange, c: CellCoord) -> bool {
    (r.start.row..=r.end.row).contains(&c.row) && (r.start.col..=r.end.col).contains(&c.col)
}

pub(crate) fn bounds(a: u32, b: u32, index: u32, count: u32, insert: bool) -> Option<(u32, u32)> {
    if insert {
        let shift = |n: u32| {
            if n >= index {
                n.saturating_add(count)
            } else {
                n
            }
        };
        return Some((shift(a), shift(b)));
    }
    let end = index.saturating_add(count);
    if a >= index && b < end {
        return None;
    }
    let lo = if a < index { a } else { a.max(end) - count };
    let hi = if b < index {
        b
    } else if b < end {
        index - 1
    } else {
        b - count
    };
    Some((lo, hi))
}

/// `r` once `block` is inserted or deleted, or `None` when it is deleted or leaves the grid.
fn shift_block(mut r: CellRange, block: CellRange, direction: ShiftDirection) -> Option<CellRange> {
    let CellRange { start, end } = block;
    let insert = direction.inserts();
    let (within, a, b, index, last, limit) = if direction.vertical() {
        (
            start.col <= r.start.col && r.end.col <= end.col,
            &mut r.start.row,
            &mut r.end.row,
            start.row,
            end.row,
            CellCoord::MAX_ROW,
        )
    } else {
        (
            start.row <= r.start.row && r.end.row <= end.row,
            &mut r.start.col,
            &mut r.end.col,
            start.col,
            end.col,
            CellCoord::MAX_COL,
        )
    };
    if within {
        (*a, *b) = bounds(*a, *b, index, last - index + 1, insert)?;
        if *a > limit {
            return None;
        }
        *b = (*b).min(limit);
    }
    Some(r)
}

fn offset(n: u32, delta: i64) -> Option<u32> {
    u32::try_from(i64::from(n).checked_add(delta)?).ok()
}

pub(crate) fn range_text(r: CellRange) -> String {
    if r.is_single() {
        r.start.to_a1()
    } else {
        format!("{}:{}", r.start, r.end)
    }
}

pub fn transform_range(
    mut r: CellRange,
    kind: &TransformKind,
    sheet_name: &str,
) -> Option<CellRange> {
    match kind {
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
        } if same(target_sheet, sheet_name) => {
            let (a, b) = if *is_row {
                (&mut r.start.row, &mut r.end.row)
            } else {
                (&mut r.start.col, &mut r.end.col)
            };
            (*a, *b) = bounds(*a, *b, *index, *count, matches!(kind, AxisInsert { .. }))?;
        }
        MoveRange {
            src_sheet,
            src_range,
            dst_origin,
            ..
        } if same(src_sheet, sheet_name)
            && contains(*src_range, r.start)
            && contains(*src_range, r.end) =>
        {
            return transform_range(r, &delta(src_range.start, *dst_origin), sheet_name)
        }
        ShiftBlock {
            target_sheet,
            range,
            direction,
        } if same(target_sheet, sheet_name) => return shift_block(r, *range, *direction),
        CopyOffset {
            row_delta,
            col_delta,
        } => {
            for c in [&mut r.start, &mut r.end] {
                c.row = offset(c.row, *row_delta)?;
                c.col = offset(c.col, *col_delta)?;
            }
        }
        SortRows {
            target_sheet,
            range,
            row_map,
            is_inside_sort_range: true,
        } if same(target_sheet, sheet_name)
            && contains(*range, r.start)
            && contains(*range, r.end)
            && r.start.row == r.end.row =>
        {
            r.start.row = *row_map.get(&r.start.row).unwrap_or(&r.start.row);
            r.end.row = r.start.row;
        }
        DeleteSheet {
            sheet_name: deleted,
        } if same(sheet_name, deleted) => return None,
        _ => {}
    }
    r.is_valid().then_some(r)
}

pub fn transform_sqref(sqref: &str, kind: &TransformKind, sheet_name: &str) -> String {
    sqref
        .split_whitespace()
        .filter_map(|s| match CellRange::parse(s) {
            Some(r) => transform_range(r, kind, sheet_name).map(range_text),
            None => Some(s.into()),
        })
        .collect::<Vec<_>>()
        .join(" ")
}

fn delta(from: CellCoord, to: CellCoord) -> TransformKind {
    CopyOffset {
        row_delta: to.row as i64 - from.row as i64,
        col_delta: to.col as i64 - from.col as i64,
    }
}

pub(crate) fn shift_formula(s: &str, from: CellCoord, to: CellCoord) -> String {
    transform_formula(s, "", &[], &delta(from, to))
}

// A missing axis denotes a whole-column or whole-row endpoint.
#[derive(Clone, Copy)]
struct Endpoint<'a> {
    raw: &'a str,
    row: u32,
    col: u32,
}
impl<'a> Endpoint<'a> {
    fn parse(raw: &'a str) -> Option<Self> {
        let bare = raw.strip_prefix('$').unwrap_or(raw);
        let (row, col) = if let Some(c) = CellCoord::from_a1(raw) {
            (c.row, c.col)
        } else if let Some(col) = letters_to_col(bare) {
            (0, col)
        } else {
            (bare.parse().ok()?, 0)
        };
        (row <= CellCoord::MAX_ROW && col <= CellCoord::MAX_COL && row + col > 0).then_some(Self {
            raw,
            row,
            col,
        })
    }
    fn render(self, mut row: u32, mut col: u32, k: &TransformKind) -> Option<String> {
        let ac = self.col != 0 && self.raw.starts_with('$');
        let ar = self.raw[usize::from(ac)..].contains('$');
        if let CopyOffset {
            row_delta,
            col_delta,
        } = k
        {
            if !ac && col != 0 {
                col = offset(col, *col_delta)?;
            }
            if !ar && row != 0 {
                row = offset(row, *row_delta)?;
            }
        }
        if (row == 0) != (self.row == 0)
            || (col == 0) != (self.col == 0)
            || row > CellCoord::MAX_ROW
            || col > CellCoord::MAX_COL
        {
            return None;
        }
        if (row, col) == (self.row, self.col) {
            return Some(self.raw.into());
        }
        let mut s = String::new();
        if ac {
            s.push('$')
        }
        s.push_str(&col_to_letters(col));
        if ar {
            s.push('$')
        }
        if row != 0 {
            s.push_str(&row.to_string())
        }
        Some(s)
    }
}

fn sheet_change(sheet: &str, sheets: &[String], k: &TransformKind) -> Option<String> {
    let mut ends: Vec<_> = sheet.split(':').collect();
    for i in 0..ends.len() {
        match k {
            RenameSheet { old_name, new_name } if same(ends[i], old_name) => ends[i] = new_name,
            DeleteSheet { sheet_name } if same(ends[i], sheet_name) => {
                if ends.len() != 2 {
                    return None;
                }
                let pos = |name: &str| sheets.iter().position(|s| same(name, s));
                let (a, b) = (pos(ends[i])?, pos(ends[1 - i])?);
                if a == b {
                    return None;
                }
                ends[i] = &sheets[if a < b { a + 1 } else { a - 1 }];
            }
            _ => {}
        }
    }
    ends.dedup();
    Some(ends.join(":"))
}

fn word(s: &str) -> &str {
    &s[..s
        .find(|c: char| !c.is_alphanumeric() && !matches!(c, '_' | '$' | '.' | '\\'))
        .unwrap_or(s.len())]
}

// Consume a balanced structured reference or an escaped string/name as a unit.
fn quoted(s: &str, open: char) -> &str {
    let mut depth = 1;
    let mut iter = s.char_indices().skip(1).peekable();
    while let Some((i, c)) = iter.next() {
        if open == '[' {
            match c {
                '\'' => {
                    iter.next();
                }
                '[' => depth += 1,
                ']' => depth -= 1,
                _ => {}
            }
        } else if c == open && iter.next_if(|&(_, n)| n == open).is_none() {
            depth = 0
        }
        if depth == 0 {
            return &s[..i + 1];
        }
    }
    s
}

fn qualifier(s: &str) -> Option<(&str, &str)> {
    let first = if s.starts_with('\'') {
        quoted(s, '\'')
    } else {
        word(s)
    };
    let mut rest = &s[first.len()..];
    if let Some(span) = rest.strip_prefix(':') {
        rest = &span[word(span).len()..];
    }
    Some((&s[..s.len() - rest.len()], rest.strip_prefix('!')?))
}

fn reference(
    s: &str,
    origin: &str,
    sheets: &[String],
    k: &TransformKind,
    visit: &mut impl FnMut(&str, CellRange),
) -> Option<(usize, String)> {
    let (prefix, body) = qualifier(s).unwrap_or(("", s));
    let raw = word(body);
    let mut rest = &body[raw.len()..];
    if rest.starts_with(['(', '[', '!']) {
        return None;
    }
    let second = rest.strip_prefix(':').map(word).filter(|v| !v.is_empty());
    if let Some(v) = second {
        if !rest[1 + v.len()..].starts_with('!') {
            rest = &rest[1 + v.len()..];
        }
    }
    let pair = rest.len() != body.len() - raw.len();
    let spill = rest.starts_with('#');
    let len = s.len() - rest.len() + usize::from(spill);
    let sheet = if prefix.is_empty() {
        origin.to_owned()
    } else {
        prefix.trim_matches('\'').replace("''", "'")
    };
    let mut pre = s[..s.len() - body.len()].to_owned();
    let original = || Some((len, s[..len].to_owned()));
    let invalid = || Some((len, "#REF!".into()));
    if sheet.contains('[') {
        return original();
    }
    if !prefix.is_empty() && matches!(k, RenameSheet { .. } | DeleteSheet { .. }) {
        let Some(new) = sheet_change(&sheet, sheets, k) else {
            return invalid();
        };
        if new != sheet {
            return Some((
                len,
                format!(
                    "{}{}",
                    format_sheet_prefix(&new),
                    &s[s.len() - body.len()..len]
                ),
            ));
        }
    }
    if sheet.contains(':') && !matches!(k, CopyOffset { .. }) {
        return original();
    }
    let a = Endpoint::parse(raw)?;
    let b = if pair { Endpoint::parse(second?)? } else { a };
    if (a.row == 0) != (b.row == 0)
        || (a.col == 0) != (b.col == 0)
        || (!pair && (a.row == 0 || a.col == 0))
    {
        return None;
    }
    let (mut x, mut y, mut u, mut v) = (a.row, b.row, a.col, b.col);
    let area = CellRange {
        start: CellCoord {
            row: x.min(y).max(1),
            col: u.min(v).max(1),
        },
        end: CellCoord {
            row: if x == 0 { CellCoord::MAX_ROW } else { x.max(y) },
            col: if u == 0 { CellCoord::MAX_COL } else { u.max(v) },
        },
    };
    visit(&sheet, area);
    match k {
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
        } if same(&sheet, target_sheet) => {
            let (m, n) = if *is_row {
                (&mut x, &mut y)
            } else {
                (&mut u, &mut v)
            };
            let Some((lo, hi)) = bounds(
                (*m).min(*n),
                (*m).max(*n),
                *index,
                *count,
                matches!(k, AxisInsert { .. }),
            ) else {
                return invalid();
            };
            (*m, *n) = if *m > *n { (hi, lo) } else { (lo, hi) };
        }
        MoveRange {
            src_sheet,
            src_range,
            dst_sheet,
            dst_origin,
            same_sheet_internal_shift,
        } if same(&sheet, src_sheet) => {
            let internal = *same_sheet_internal_shift && same(origin, src_sheet);
            if [a, b].iter().all(|e| {
                contains(
                    *src_range,
                    CellCoord {
                        row: e.row,
                        col: e.col,
                    },
                )
            }) {
                let shift = |n, start, to| offset(n, i64::from(to) - i64::from(start)).unwrap_or(0);
                x = shift(x, src_range.start.row, dst_origin.row);
                y = shift(y, src_range.start.row, dst_origin.row);
                u = shift(u, src_range.start.col, dst_origin.col);
                v = shift(v, src_range.start.col, dst_origin.col);
                if !same(src_sheet, dst_sheet)
                    && (!prefix.is_empty() || (!internal && !same(origin, dst_sheet)))
                {
                    pre = format_sheet_prefix(dst_sheet)
                }
            } else if internal && prefix.is_empty() && !same(src_sheet, dst_sheet) {
                pre = format_sheet_prefix(src_sheet)
            }
        }
        ShiftBlock {
            target_sheet,
            range,
            direction,
        } if same(&sheet, target_sheet) => {
            let row = direction.vertical();
            // A whole column stays whole when cells move within it.
            if (if row { x } else { u }) == 0 {
                return original();
            }
            let Some(r) = shift_block(area, *range, *direction) else {
                return invalid();
            };
            let (m, n, lo, hi) = if row {
                (&mut x, &mut y, r.start.row, r.end.row)
            } else {
                (&mut u, &mut v, r.start.col, r.end.col)
            };
            (*m, *n) = if *m > *n { (hi, lo) } else { (lo, hi) };
        }
        CopyOffset { .. } => {}
        _ => return original(),
    }
    let (Some(left), Some(right)) = (a.render(x, u, k), b.render(y, v, k)) else {
        return invalid();
    };
    pre += &left;
    if pair {
        pre.push(':');
        pre += &right
    }
    if spill {
        pre.push('#')
    }
    Some((len, pre))
}

/// For multi-row sorts, use transform_formula_at to supply the formula's original row.
pub fn transform_formula(
    formula: &str,
    origin_sheet: &str,
    all_sheets: &[String],
    kind: &TransformKind,
) -> String {
    let origin = match kind {
        SortRows { range, .. } => range.start,
        _ => CellCoord { row: 1, col: 1 },
    };
    transform_formula_at(formula, origin_sheet, origin, all_sheets, kind)
}

pub fn transform_formula_at(
    s: &str,
    origin_sheet: &str,
    origin: CellCoord,
    all_sheets: &[String],
    kind: &TransformKind,
) -> String {
    if let SortRows {
        target_sheet,
        range,
        row_map,
        is_inside_sort_range,
        ..
    } = kind
    {
        if *is_inside_sort_range && same(target_sheet, origin_sheet) && contains(*range, origin) {
            if let Some(&row) = row_map.get(&origin.row) {
                return shift_formula(s, origin, CellCoord { row, ..origin });
            }
        }
        return s.into();
    }
    formula_with_tables(s, origin_sheet, all_sheets, kind, &BTreeMap::new())
}

pub(crate) fn formula_with_tables(
    s: &str,
    origin_sheet: &str,
    all_sheets: &[String],
    kind: &TransformKind,
    tables: &BTreeMap<String, String>,
) -> String {
    walk_formula(s, origin_sheet, all_sheets, kind, tables, |_, _| {})
}

#[cfg_attr(feature = "calc", allow(dead_code))] // Shared with chart cache synchronization.
pub(crate) fn references(s: &str, sheet: &str, visit: impl FnMut(&str, CellRange)) {
    let identity = CopyOffset {
        row_delta: 0,
        col_delta: 0,
    };
    walk_formula(s, sheet, &[], &identity, &BTreeMap::new(), visit);
}

fn walk_formula(
    mut s: &str,
    origin_sheet: &str,
    all_sheets: &[String],
    kind: &TransformKind,
    tables: &BTreeMap<String, String>,
    mut visit: impl FnMut(&str, CellRange),
) -> String {
    let mut out = String::with_capacity(s.len());
    while let Some(c) = s.chars().next() {
        let token = match c {
            '"' => quoted(s, c),
            '[' => {
                let block = quoted(s, c);
                let after = &s[block.len()..];
                if let Some((_, body)) = qualifier(after) {
                    let tail = &body[word(body).len()..];
                    let rest = tail.strip_prefix(':').map_or(tail, |r| &r[word(r).len()..]);
                    &s[..s.len() - rest.len()]
                } else {
                    block
                }
            }
            _ if c == '\'' || !word(s).is_empty() => {
                let table = word(s);
                if s[table.len()..].starts_with('[') {
                    if let Some(new) = tables.get(&table.to_lowercase()) {
                        out += new;
                        s = &s[table.len()..];
                        continue;
                    }
                }
                if let Some((n, t)) = reference(s, origin_sheet, all_sheets, kind, &mut visit) {
                    out += &t;
                    s = &s[n..];
                    continue;
                }
                if c == '\'' {
                    quoted(s, c)
                } else {
                    word(s)
                }
            }
            _ => &s[..c.len_utf8()],
        };
        out += token;
        s = &s[token.len()..];
    }
    out
}

/// One part of a formula, as [`scan`] splits it.
pub(crate) enum Token<'a> {
    /// A cell, range or `#` spill reference. `sheet` is `First:Last` for a 3D reference.
    Area {
        sheet: String,
        range: CellRange,
        text: &'a str,
    },
    /// A structured reference: `spec` keeps its brackets; `name` is empty inside the table.
    Table { name: &'a str, spec: &'a str },
    /// A defined name or a bare table name, with its sheet when qualified.
    Name {
        sheet: Option<String>,
        name: &'a str,
    },
    /// A function name with its opening parenthesis.
    Call(&'a str),
    /// A literal, an operator, an array constant or an external reference.
    Text(&'a str),
}

/// Visits every token of a formula and returns it with the tokens `visit` replaced.
pub(crate) fn scan(
    mut s: &str,
    origin: &str,
    mut visit: impl FnMut(Token) -> Option<String>,
) -> String {
    let identity = CopyOffset {
        row_delta: 0,
        col_delta: 0,
    };
    let mut out = String::with_capacity(s.len());
    while let Some(c) = s.chars().next() {
        let w = word(s);
        let (len, token) = if c == '"' {
            let t = quoted(s, c);
            (t.len(), Token::Text(t))
        } else if c == '{' {
            let mut end = s.len();
            let mut at = 1;
            while let Some(n) = s[at..].chars().next() {
                if n == '"' {
                    at += quoted(&s[at..], n).len();
                    continue;
                }
                at += n.len_utf8();
                if n == '}' {
                    end = at;
                    break;
                }
            }
            (end, Token::Text(&s[..end]))
        } else if c == '#' {
            let tail = s[1..]
                .find(|c: char| !c.is_ascii_alphanumeric() && !matches!(c, '/' | '_'))
                .map_or(s.len(), |i| i + 1);
            // `#` alone is the spill operator after a name.
            let end = match s[tail..].starts_with(['!', '?']) && tail > 1 {
                true => tail + 1,
                false if s[1..tail].eq_ignore_ascii_case("N/A") => tail,
                false if s[1..tail].eq_ignore_ascii_case("GETTING_DATA") => tail,
                false => 1,
            };
            (end, Token::Text(&s[..end]))
        } else if c == '[' {
            let block = quoted(s, c);
            match qualifier(&s[block.len()..]) {
                Some((_, body)) => {
                    let tail = &body[word(body).len()..];
                    let rest = tail.strip_prefix(':').map_or(tail, |r| &r[word(r).len()..]);
                    let len = s.len() - rest.len();
                    (len, Token::Text(&s[..len]))
                }
                None => (
                    block.len(),
                    Token::Table {
                        name: "",
                        spec: block,
                    },
                ),
            }
        } else if !w.is_empty() && s[w.len()..].starts_with('[') {
            let spec = quoted(&s[w.len()..], '[');
            (w.len() + spec.len(), Token::Table { name: w, spec })
        } else if c == '\'' || !w.is_empty() {
            let mut area = None;
            let found = reference(s, origin, &[], &identity, &mut |sheet: &str, r| {
                area = Some((sheet.to_owned(), r))
            });
            match (found, area) {
                (Some((n, _)), Some((sheet, range))) => (
                    n,
                    Token::Area {
                        sheet,
                        range,
                        text: &s[..n],
                    },
                ),
                (Some((n, _)), None) => (n, Token::Text(&s[..n])),
                _ => match qualifier(s) {
                    Some((sheet, body)) if !word(body).is_empty() => {
                        let name = word(body);
                        let len = s.len() - body.len() + name.len();
                        let sheet = sheet.trim_matches('\'').replace("''", "'");
                        if sheet.contains('[') {
                            (len, Token::Text(&s[..len]))
                        } else {
                            let sheet = Some(sheet);
                            (len, Token::Name { sheet, name })
                        }
                    }
                    _ if c == '\'' => {
                        let t = quoted(s, c);
                        (t.len(), Token::Text(t))
                    }
                    _ if s[w.len()..].starts_with('(') => (w.len() + 1, Token::Call(w)),
                    _ if c.is_ascii_digit() || c == '.' => (w.len(), Token::Text(w)),
                    _ => (
                        w.len(),
                        Token::Name {
                            sheet: None,
                            name: w,
                        },
                    ),
                },
            }
        } else {
            (c.len_utf8(), Token::Text(&s[..c.len_utf8()]))
        };
        match visit(token) {
            Some(new) => out += &new,
            None => out += &s[..len],
        }
        s = &s[len..];
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    fn c(s: &str) -> CellCoord {
        CellCoord::from_a1(s).unwrap()
    }

    #[test]
    fn whole_tokens_survive_copy() {
        let source = r#"LOG10(A1#)+"A1""B1"+[1]Sheet1!A1:B2+'[1]Q1'!A1+Table1[[#Data],[A1]]+'O''Brien'!$B2+'Q1!Plan'!A$2+Sheet1:Sheet3!A1+SUM(A:C,1:5)"#;
        let expected = r#"LOG10(C2#)+"A1""B1"+[1]Sheet1!A1:B2+'[1]Q1'!A1+Table1[[#Data],[A1]]+'O''Brien'!$B3+'Q1!Plan'!C$2+Sheet1:Sheet3!C2+SUM(C:E,2:6)"#;
        assert_eq!(shift_formula(source, c("A1"), c("C2")), expected);
        assert_eq!(
            shift_formula("A1+$A$1+XFD2", c("B2"), c("C1")),
            "#REF!+$A$1+#REF!"
        );
    }

    #[test]
    fn axis_bounds_and_sheet_qualification() {
        let sheets = ["Sheet1".into(), "Sheet2".into(), "Sheet3".into()];
        let apply = |s: &str, k| transform_formula(s, "Sheet2", &sheets, &k);
        let insert = AxisInsert {
            target_sheet: "sheet2".into(),
            is_row: true,
            index: 4,
            count: 2,
        };
        assert_eq!(
            apply(
                "=SUM($B$2:$B$5)+Sheet1:Sheet3!A4+Sheet2!A4#+4:7+Sheet1!A4",
                insert
            ),
            "=SUM($B$2:$B$7)+Sheet1:Sheet3!A4+Sheet2!A6#+6:9+Sheet1!A4"
        );
        let del = AxisDelete {
            target_sheet: "Sheet2".into(),
            is_row: true,
            index: 4,
            count: 2,
        };
        assert_eq!(
            transform_sqref("B4 B2:B5 A4:A9 C6", &del, "Sheet2"),
            "B2:B3 A4:A7 C4"
        );
        assert_eq!(
            apply("A4+$C$4:C5+A5:A8+$1:$4+B8:B2+A:C", del),
            "#REF!+#REF!+A4:A6+$1:$3+B6:B2+A:C"
        );
        assert_eq!(
            apply(
                "Sheet1:Sheet3!A4+Sheet1!$C$5+[1]Sheet1!A4",
                DeleteSheet {
                    sheet_name: "Sheet1".into()
                }
            ),
            "Sheet2:Sheet3!A4+#REF!+[1]Sheet1!A4"
        );
        assert_eq!(
            apply(
                "'Jan:Mar'!A1+Jan!B3",
                RenameSheet {
                    old_name: "JAN".into(),
                    new_name: "O'Brien".into()
                }
            ),
            "'O''Brien:Mar'!A1+'O''Brien'!B3"
        );
        assert_eq!(format_sheet_prefix("Q1!Plan"), "'Q1!Plan'!");
        for s in [
            "",
            "/",
            "'abc",
            "ABC'",
            "a[b",
            "sheet3",
            "12345678901234567890123456789012",
        ] {
            assert!(validate_sheet_name(s, &sheets, None).is_err())
        }
    }

    #[test]
    fn sort_uses_formula_row_and_anchors_external_formulas() {
        let k = SortRows {
            target_sheet: "Data".into(),
            range: CellRange::parse("A2:C4").unwrap(),
            row_map: BTreeMap::from([(2, 4), (4, 2)]),
            is_inside_sort_range: true,
        };
        let f = "A3+$B4+B$4+Other!A4";
        assert_eq!(
            transform_formula_at(f, "Data", c("C4"), &[], &k),
            "A1+$B2+B$4+Other!A2"
        );
        assert_eq!(transform_formula_at(f, "Data", c("D4"), &[], &k), f);
        assert_eq!(transform_formula(f, "Other", &[], &k), f);
    }
}
