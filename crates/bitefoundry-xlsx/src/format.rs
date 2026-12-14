use crate::types::{CellValue, FormattedCell};

pub fn format_cell_styled(
    value: &CellValue,
    num_fmt: Option<&str>,
    date1904: bool,
) -> FormattedCell {
    FormattedCell {
        text: format_cell_display(value, num_fmt, date1904),
        color: None,
        accounting_split: None,
    }
}

/// Day numbers (days since 1970-01-01) of the two date-system origins.
const DAY_1899_12_30: i64 = -25_569;
const DAY_1904_01_01: i64 = -24_107;

/// Formats an Excel serial date under 1900 (with serial-60 leap-year compat) or 1904 epoch.
///
/// `None` for negative serials and dates after 9999-12-31, which Excel shows as `#####`.
pub fn format_excel_date(serial: f64, date1904: bool) -> Option<String> {
    if !(0.0..1e7).contains(&serial) {
        return None;
    }
    let n = serial.floor() as i64;
    let day = match (date1904, n) {
        (true, _) => DAY_1904_01_01 + n,
        (false, 0) => return Some("1900-01-00".into()),
        // Excel keeps Lotus 1-2-3's fictitious 1900-02-29, so serials 1..=59 start a day later.
        (false, 60) => return Some("1900-02-29".into()),
        (false, 1..=59) => DAY_1899_12_30 + 1 + n,
        (false, _) => DAY_1899_12_30 + n,
    };
    let (y, m, d) = civil_from_days(day);
    (y <= 9999).then(|| format!("{y:04}-{m:02}-{d:02}"))
}

/// Formats a cell value for display using optional `numFmt` code and workbook `date1904` flag.
pub fn format_cell_display(value: &CellValue, num_fmt: Option<&str>, date1904: bool) -> String {
    match value {
        CellValue::Empty => String::new(),
        CellValue::Text(s) => {
            if let Some(code) = num_fmt.filter(|f| f.contains(';')) {
                if let Some(section) = tokenize(code, 0.0).get(3) {
                    return section.literal(s);
                }
            }
            s.clone()
        }
        CellValue::Error(s) => s.clone(),
        CellValue::Bool(b) => if *b { "TRUE" } else { "FALSE" }.into(),
        CellValue::Number(n) => format_number(*n, num_fmt.unwrap_or("General"), date1904),
    }
}

/// A format-code character outside quotes, escapes and brackets (`Bare`), or literal text.
enum Tok {
    Lit(String),
    Bare(char),
}

#[derive(Default)]
struct Section {
    tokens: Vec<Tok>,
    condition: Option<bool>,
    elapsed_hours: bool,
}

impl Section {
    fn literal(&self, text: &str) -> String {
        let mut out = String::new();
        for t in &self.tokens {
            match t {
                Tok::Lit(lit) => out.push_str(lit),
                Tok::Bare('@') => out.push_str(text),
                Tok::Bare(c) => out.push(*c),
            }
        }
        out
    }
}

fn format_number(n: f64, code: &str, date1904: bool) -> String {
    if code.eq_ignore_ascii_case("General") {
        return general(n);
    }
    let sections = tokenize(code, n);
    let numeric = &sections[..sections.len().min(3)];
    let conditional = numeric.iter().any(|s| s.condition.is_some());
    let index = if conditional {
        let Some(i) = numeric
            .iter()
            .position(|s| s.condition == Some(true))
            .or_else(|| numeric.iter().position(|s| s.condition.is_none()))
        else {
            return general(n);
        };
        i
    } else if n == 0.0 && numeric.len() == 3 {
        2
    } else if n < 0.0 && numeric.len() > 1 {
        1
    } else {
        0
    };
    let section = &numeric[index];
    let toks = &section.tokens;
    let minus = n < 0.0
        && index == 0
        && !(conditional && toks.iter().any(|t| matches!(t, Tok::Bare('(' | '-'))));
    let has = |set: &str| {
        let lower = |c: &char| set.contains(c.to_ascii_lowercase());
        toks.iter().any(|t| matches!(t, Tok::Bare(c) if lower(c)))
    };
    let first = toks.iter().find_map(|t| match t {
        Tok::Bare(c) if "0#?ymdhs".contains(c.to_ascii_lowercase()) => Some(c.to_ascii_lowercase()),
        _ => None,
    });
    if section.elapsed_hours || first.is_some_and(|c| "ymdhs".contains(c)) {
        let time = section.elapsed_hours || has("hs");
        let date = has("yd") || has("m") && !time;
        return date_time(n, date, time, has("s"), date1904, section.elapsed_hours)
            .unwrap_or_else(|| general(n));
    }
    if !has("0#?") {
        let literal = section.literal(&general(n));
        if literal.eq_ignore_ascii_case("General") {
            return general(n);
        }
        return literal;
    }
    if has("/")
        || toks
            .windows(2)
            .any(|pair| matches!(pair, [Tok::Bare('E' | 'e'), Tok::Bare('+' | '-')]))
    {
        return general(n);
    }
    let x = if has("%") { n.abs() * 100.0 } else { n.abs() };
    let (mut decimals, mut dot) = (0, false);
    for t in toks {
        match t {
            Tok::Bare('.') => dot = true,
            Tok::Bare('0' | '#' | '?') if dot => {
                if decimals == 30 {
                    return general(n);
                }
                decimals += 1;
            }
            _ => {}
        }
    }
    // Excel rounds halves away from zero; `format!` alone would round them to even.
    let scale = 10f64.powi(decimals);
    let scaled = x * scale;
    if !scaled.is_finite() {
        return general(n);
    }
    // Dividing an already integral product can introduce a one-ulp error at high precision.
    let rounded = if scaled.fract() == 0.0 {
        x
    } else {
        scaled.round() / scale
    };
    let mut digits = format!("{:.*}", decimals as usize, rounded);
    if has(",") {
        digits = group_thousands(&digits);
    }
    let (mut out, mut placed) = (String::new(), false);
    for t in toks {
        match t {
            Tok::Lit(s) => out.push_str(s),
            Tok::Bare('0' | '#' | '?' | ',' | '.') if !placed => {
                out.push_str(&digits);
                placed = true;
            }
            Tok::Bare('0' | '#' | '?' | ',' | '.') => {}
            Tok::Bare(c) => out.push(*c),
        }
    }
    format!("{}{}", if minus { "-" } else { "" }, out.trim())
}

fn comparison(s: &str, n: f64) -> Option<bool> {
    for op in ["<=", ">=", "<>", "=", "<", ">"] {
        if let Some(rhs) = s.strip_prefix(op) {
            let x = rhs.parse::<f64>().ok()?;
            return Some(match op {
                "<=" => n <= x,
                ">=" => n >= x,
                "<>" => n != x,
                "=" => n == x,
                "<" => n < x,
                _ => n > x,
            });
        }
    }
    None
}

fn tokenize(code: &str, n: f64) -> Vec<Section> {
    let mut sections = vec![Section::default()];
    let mut chars = code.chars();
    while let Some(c) = chars.next() {
        let last = sections.len() == 4;
        let section = sections.last_mut().unwrap();
        let toks = &mut section.tokens;
        match c {
            ';' if last => break,
            ';' => sections.push(Section::default()),
            '"' => toks.push(Tok::Lit(chars.by_ref().take_while(|&c| c != '"').collect())),
            '\\' => toks.extend(chars.next().map(|c| Tok::Lit(c.into()))),
            '_' => {
                chars.next();
                toks.push(Tok::Lit(" ".into()));
            }
            '*' => {
                chars.next();
            }
            // `[$₩-412]` is a currency symbol; color directives have no text.
            '[' => {
                let inner: String = chars.by_ref().take_while(|&c| c != ']').collect();
                if let Some(currency) = inner.strip_prefix('$') {
                    toks.push(Tok::Lit(currency.split('-').next().unwrap_or("").into()));
                } else if inner.eq_ignore_ascii_case("h") || inner.eq_ignore_ascii_case("hh") {
                    section.elapsed_hours = true;
                } else if let Some(matched) = comparison(&inner, n) {
                    section.condition = Some(matched);
                }
            }
            c => toks.push(Tok::Bare(c)),
        }
    }
    sections
}

/// `yyyy-mm-dd`, `hh:mm[:ss]`, or both, for a serial date-time.
fn date_time(
    n: f64,
    date: bool,
    time: bool,
    seconds: bool,
    date1904: bool,
    elapsed: bool,
) -> Option<String> {
    let total = (n * 86_400.0).round();
    if !total.is_finite() || n < 0.0 {
        return None;
    }
    let day = (total / 86_400.0).floor();
    let secs = (total - day * 86_400.0) as u32;
    let (h, m, s) = (secs / 3600, secs / 60 % 60, secs % 60);
    let h = if elapsed {
        (total / 3600.0).floor() as u64
    } else {
        u64::from(h)
    };
    let clock = match seconds {
        true => format!("{h:02}:{m:02}:{s:02}"),
        false => format!("{h:02}:{m:02}"),
    };
    match (date, time) {
        (true, true) => format_excel_date(day, date1904).map(|d| format!("{d} {clock}")),
        (true, false) => format_excel_date(day, date1904),
        _ => Some(clock),
    }
}

/// Excel's "General": up to 10 decimals, no trailing zeros (`1200`, not `1200.0`).
fn general(n: f64) -> String {
    if n != 0.0 && n.is_finite() && !(1e-9..1e11).contains(&n.abs()) {
        let sci = format!("{n:E}");
        let (mantissa, exponent) = sci.split_once('E').unwrap();
        let sign = if exponent.starts_with('-') { "" } else { "+" };
        return format!("{mantissa}E{sign}{exponent}");
    }
    let s = format!("{n:.10}");
    match s.trim_end_matches('0').trim_end_matches('.') {
        "-0" => "0".into(),
        s => s.into(),
    }
}

fn group_thousands(digits: &str) -> String {
    let (int, frac) = digits
        .split_once('.')
        .map_or((digits, None), |(i, f)| (i, Some(f)));
    let mut out = String::new();
    for (i, c) in int.chars().enumerate() {
        if i > 0 && (int.len() - i) % 3 == 0 {
            out.push(',');
        }
        out.push(c);
    }
    if let Some(frac) = frac {
        out.push('.');
        out.push_str(frac);
    }
    out
}

/// (year, month, day) of a day number counted from 1970-01-01 (proleptic Gregorian).
fn civil_from_days(z: i64) -> (i64, i64, i64) {
    let z = z + 719_468;
    let (era, doe) = (z.div_euclid(146_097), z.rem_euclid(146_097));
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    (yoe + era * 400 + i64::from(m <= 2), m, d)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn e4_sections_units_and_conditions() {
        let code = r##"#,##0;[Red](#,##0);"-";"text;"@"##;
        for (n, fmt, expected) in [
            (12.5, "0.00 USD", "12.50 USD"),
            (12.5, "0.0 ms", "12.5 ms"),
            (1234.5, code, "1,235"),
            (-1234.0, code, "(1,234)"),
            (0.0, code, "-"),
            (-2.0, r#"[Red][<0](0.0);[>9]0\;;"a;b""#, "(2.0)"),
            (10.0, r#"[Red][<0](0.0);[>9]0\;;"a;b""#, "10;"),
            (5.0, r#"[Red][<0](0.0);[>9]0\;;"a;b""#, "a;b"),
            (2.0, "[$;-409]0;0", ";2"),
            (0.0, "0;0;;@", ""),
        ] {
            assert_eq!(format_number(n, fmt, false), expected, "{fmt}, {n}");
        }
        assert_eq!(
            format_cell_display(&CellValue::Text("ok".into()), Some(code), false),
            "text;ok"
        );
    }

    #[test]
    fn e4_bounded_scaling_and_general() {
        for (n, expected) in [(1e-12, "1E-12"), (1e308, "1E+308"), (-1e308, "-1E+308")] {
            assert_eq!(format_number(n, "General", false), expected);
        }
        assert_eq!(format_number(1e308, "0.00", false), "1E+308");
        assert_eq!(format_number(1e308, "0%", false), "1E+308");
        let fmt = format!("0.{}", "0".repeat(30));
        assert_eq!(
            format_number(1.5, &fmt, false),
            format!("1.5{}", "0".repeat(29))
        );
        assert_eq!(format_number(1.5, &format!("{fmt}0"), false), "1.5");
        assert_eq!(
            format_number(1.5, &format!("{fmt}{}", "#".repeat(5000)), false),
            "1.5"
        );
    }

    #[test]
    fn e4_clocks_rollover_and_epochs() {
        for (n, fmt, epoch, expected) in [
            (1.5, "[h]:mm", false, "36:00"),
            (1.5, "hh:mm", false, "12:00"),
            (0.5, "hh:mm", true, "12:00"),
            (
                59.0 + 86399.75 / 86400.0,
                "yyyy-mm-dd hh:mm:ss",
                false,
                "1900-02-29 00:00:00",
            ),
            (0.0, "yyyy-mm-dd", false, "1900-01-00"),
            (60.0, "yyyy-mm-dd", false, "1900-02-29"),
            (0.0, "yyyy-mm-dd", true, "1904-01-01"),
            (1.0, "yyyy-mm-dd", true, "1904-01-02"),
        ] {
            assert_eq!(format_number(n, fmt, epoch), expected, "{n} {fmt}");
        }
    }
}
