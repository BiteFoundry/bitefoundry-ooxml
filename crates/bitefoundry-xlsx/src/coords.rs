use crate::types::*;

/// Whole-column and whole-row ranges only have one axis per endpoint.
fn shift_axis(token: &str, from: CellCoord, to: CellCoord) -> Option<String> {
    let (n, start, end, limit, column) = if let Some(col) = letters_to_col(token) {
        (col, from.col, to.col, CellCoord::MAX_COL, true)
    } else {
        (
            token.parse::<u32>().ok()?,
            from.row,
            to.row,
            CellCoord::MAX_ROW,
            false,
        )
    };
    if !(1..=limit).contains(&n) {
        return None;
    }
    let shifted = (n + end).saturating_sub(start);
    Some(if !(1..=limit).contains(&shifted) {
        "#REF!".into()
    } else if column {
        col_to_letters(shifted)
    } else {
        shifted.to_string()
    })
}

/// Shift complete A1 tokens while leaving strings, sheet names, structured references
/// and function names such as LOG10 intact. Doubled quotes start another quoted run.
pub(crate) fn shift_formula(mut s: &str, from: CellCoord, to: CellCoord) -> String {
    let mut out = String::with_capacity(s.len());
    let word = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '$' | '\\');
    while let Some(ch) = s.chars().next() {
        if matches!(ch, '"' | '\'' | '[') {
            let close = if ch == '[' { ']' } else { ch };
            let len = s[1..].find(close).map_or(s.len(), |i| i + 2);
            out.push_str(&s[..len]);
            s = &s[len..];
        } else if word(ch) {
            let (token, rest) = s.split_at(s.find(|c| !word(c)).unwrap_or(s.len()));
            s = rest;
            if let Some(coord) =
                CellCoord::from_a1(token).filter(|_| !rest.starts_with(['!', '(', '[']))
            {
                let abs_col = token.starts_with('$');
                let abs_row = token[1..].contains('$');
                let col = if abs_col {
                    coord.col
                } else {
                    (coord.col + to.col).saturating_sub(from.col)
                };
                let row = if abs_row {
                    coord.row
                } else {
                    (coord.row + to.row).saturating_sub(from.row)
                };
                if let Some(new) = CellCoord::new(row, col) {
                    if abs_col {
                        out.push('$');
                    }
                    out.push_str(&col_to_letters(new.col));
                    if abs_row {
                        out.push('$');
                    }
                    out.push_str(&new.row.to_string());
                } else {
                    out.push_str("#REF!");
                }
            } else if (rest.starts_with(':') || out.ends_with(':')) && !rest.starts_with('!') {
                out.push_str(&shift_axis(token, from, to).unwrap_or_else(|| token.into()));
            } else {
                out.push_str(token);
            }
        } else {
            out.push(ch);
            s = &s[ch.len_utf8()..];
        }
    }
    out
}
