use crate::types::CellValue;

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
        CellValue::Text(s) | CellValue::Error(s) => s.clone(),
        CellValue::Bool(b) => if *b { "TRUE" } else { "FALSE" }.into(),
        CellValue::Number(n) => format_number(*n, num_fmt.unwrap_or("General"), date1904),
    }
}

/// A format-code character outside quotes, escapes and brackets (`Bare`), or literal text.
enum Tok {
    Lit(String),
    Bare(char),
}

fn format_number(n: f64, code: &str, date1904: bool) -> String {
    let sections: Vec<&str> = code.split(';').collect();
    // A negative section carries its own sign or parentheses.
    let (section, x, minus) = match sections.get(1) {
        Some(negative) if n < 0.0 => (*negative, -n, false),
        _ => (sections[0], n.abs(), n < 0.0),
    };
    let toks = tokenize(section);
    let has = |set: &str| {
        let lower = |c: &char| set.contains(c.to_ascii_lowercase());
        toks.iter().any(|t| matches!(t, Tok::Bare(c) if lower(c)))
    };
    let (date, time) = (has("yd") || has("m") && !has("hs"), has("hs"));
    if date || time {
        return date_time(n, date, time, has("s"), date1904).unwrap_or_else(|| general(n));
    }
    // "General", text (`@`), scientific and fraction codes show the plain number.
    if has("e/") || !has("0#?") {
        return general(n);
    }
    let x = if has("%") { x * 100.0 } else { x };
    let (mut decimals, mut dot) = (0, false);
    for t in &toks {
        match t {
            Tok::Bare('.') => dot = true,
            Tok::Bare('0' | '#' | '?') if dot => decimals += 1,
            _ => {}
        }
    }
    // Excel rounds halves away from zero; `format!` alone would round them to even.
    let scale = 10f64.powi(decimals);
    let mut digits = format!("{:.*}", decimals as usize, (x * scale).round() / scale);
    if has(",") {
        digits = group_thousands(&digits);
    }
    let (mut out, mut placed) = (String::new(), false);
    for t in &toks {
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

fn tokenize(section: &str) -> Vec<Tok> {
    let (mut toks, mut chars) = (Vec::new(), section.chars());
    while let Some(c) = chars.next() {
        match c {
            '"' => toks.push(Tok::Lit(chars.by_ref().take_while(|&c| c != '"').collect())),
            '\\' => toks.extend(chars.next().map(|c| Tok::Lit(c.into()))),
            '_' => {
                chars.next();
                toks.push(Tok::Lit(" ".into()));
            }
            '*' => {
                chars.next();
            }
            // `[$₩-412]` is a currency symbol; colors, conditions and `[h]` show nothing.
            '[' => {
                let inner: String = chars.by_ref().take_while(|&c| c != ']').collect();
                if let Some(currency) = inner.strip_prefix('$') {
                    toks.push(Tok::Lit(currency.split('-').next().unwrap_or("").into()));
                }
            }
            c => toks.push(Tok::Bare(c)),
        }
    }
    toks
}

/// `yyyy-mm-dd`, `hh:mm[:ss]`, or both, for a serial date-time.
fn date_time(n: f64, date: bool, time: bool, seconds: bool, date1904: bool) -> Option<String> {
    let total = (n * 86_400.0).round();
    let day = (total / 86_400.0).floor();
    let secs = (total - day * 86_400.0) as u32;
    let (h, m, s) = (secs / 3600, secs / 60 % 60, secs % 60);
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
