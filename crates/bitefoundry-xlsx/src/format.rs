use crate::types::{CellValue, FormattedCell, StyleColor};

pub fn format_cell_styled(
    value: &CellValue,
    num_fmt: Option<&str>,
    date1904: bool,
) -> FormattedCell {
    let plain = |text| FormattedCell {
        text,
        color: None,
        accounting_split: None,
    };
    let code = num_fmt.unwrap_or("General");
    let (n, text) = match value {
        CellValue::Empty => return plain(String::new()),
        CellValue::Error(s) => return plain(s.clone()),
        CellValue::Bool(b) => return plain(if *b { "TRUE" } else { "FALSE" }.into()),
        CellValue::Text(s) if code.eq_ignore_ascii_case("General") || code == "@" => {
            return plain(s.clone())
        }
        CellValue::Text(s) => (0.0, Some(s)),
        CellValue::Number(n) if code.eq_ignore_ascii_case("General") => return plain(general(*n)),
        CellValue::Number(n) => (*n, None),
    };
    let mut sections = tokenize(code, n);
    if let Some(s) = text {
        // Text uses the fourth section, or the only section with `@`.
        let at = |x: &Section| x.tokens.iter().any(|t| matches!(t, Tok::Bare('@')));
        let only = (sections.iter().filter(|x| at(x)).count() == 1)
            .then(|| sections.iter().position(at))
            .flatten();
        let index = if sections.len() > 3 { Some(3) } else { only };
        return match index.map(|i| &mut sections[i]) {
            Some(section) => FormattedCell {
                text: section.literal(s),
                color: section.color.take(),
                accounting_split: None,
            },
            None => plain(s.clone()),
        };
    }
    sections.truncate(3);
    let numeric = &sections;
    let conditional = numeric.iter().any(|s| s.condition.is_some());
    let index = if conditional {
        let Some(i) = numeric
            .iter()
            .position(|s| s.condition == Some(true))
            .or_else(|| numeric.iter().position(|s| s.condition.is_none()))
        else {
            return plain(general(n));
        };
        i
    } else if n == 0.0 && numeric.len() == 3 {
        2
    } else if n < 0.0 && numeric.len() > 1 {
        1
    } else {
        0
    };
    let section = &mut sections[index];
    let left = section.fill.map(|at| {
        let right = section.tokens.split_off(at);
        let symbol = section.literal("");
        section.tokens = right;
        symbol.trim().to_owned()
    });
    let value = render_number(n, section, index == 0, conditional, date1904);
    let mut cell = plain(value);
    cell.color = section.color.take();
    if let Some(symbol) = left {
        let right = cell.text.trim().to_owned();
        cell.text = format!("{symbol}{right}");
        cell.accounting_split = Some((symbol, right));
    }
    cell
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
    format_cell_styled(value, num_fmt, date1904).text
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
    color: Option<StyleColor>,
    fill: Option<usize>,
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

fn render_number(
    n: f64,
    section: &Section,
    first_section: bool,
    conditional: bool,
    date1904: bool,
) -> String {
    let toks = &section.tokens;
    let minus = n < 0.0
        && first_section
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
        // Excel fills a cell with `#` for a negative or out-of-range date.
        return date_time(n, date, time, has("s"), date1904, section.elapsed_hours)
            .unwrap_or_else(|| "#####".into());
    }
    if !has("0#?") {
        let literal = section.literal(&general(n));
        if literal.eq_ignore_ascii_case("General") {
            return general(n);
        }
        return literal;
    }
    if let Some(slash) = toks.iter().position(|t| matches!(t, Tok::Bare('/'))) {
        return fraction(n.abs(), toks, slash, minus).unwrap_or_else(|| general(n));
    }
    let exp_at = toks.windows(3).position(|w| {
        matches!(
            w,
            [
                Tok::Bare('E' | 'e'),
                Tok::Bare('+' | '-'),
                Tok::Bare('0' | '#')
            ]
        )
    });
    let mantissa = &toks[..exp_at.unwrap_or(toks.len())];
    let (mut decimals, mut dot, mut places) = (0, false, 0);
    let (mut min_int, mut min_frac) = (0, 0);
    for t in mantissa {
        match t {
            Tok::Bare('.') => dot = true,
            Tok::Bare(c @ ('0' | '#' | '?')) if !dot => {
                places += 1;
                min_int += usize::from(*c == '0');
            }
            Tok::Bare(c @ ('0' | '#' | '?')) if dot => {
                if decimals == 30 {
                    return general(n);
                }
                decimals += 1;
                min_frac += usize::from(*c == '0');
            }
            _ => {}
        }
    }
    // A comma between digit placeholders groups thousands; one after them divides by 1000.
    let digit = |t: &Tok| matches!(t, Tok::Bare('0' | '#' | '?'));
    let (mut grouped, mut trailing, mut i) = (false, 0usize, 0);
    while i < mantissa.len() {
        let start = i;
        while matches!(mantissa.get(i), Some(Tok::Bare(','))) {
            i += 1;
        }
        if i == start {
            i += 1;
            continue;
        }
        if start > 0 && digit(&mantissa[start - 1]) {
            if mantissa.get(i).is_some_and(digit) {
                grouped = true;
            } else {
                trailing += i - start;
            }
        }
    }
    let pct = toks.iter().filter(|t| matches!(t, Tok::Bare('%'))).count();
    let mut x = n.abs() * 100f64.powi(pct.min(108) as i32) / 1000f64.powi(trailing.min(108) as i32);
    // Split the shortest decimal representation so subnormals never require 10^-324.
    let mut exponent = 0;
    if exp_at.is_some() && x.is_finite() {
        let sci = format!("{x:E}");
        let (m, e) = sci.split_once('E').unwrap();
        let e: i32 = e.parse().unwrap();
        let shift = e.rem_euclid(places.max(1));
        exponent = e - shift;
        x = m.parse::<f64>().unwrap() * 10f64.powi(shift);
    }
    // Excel rounds halves away from zero; `format!` alone would round them to even.
    let scale = 10f64.powi(decimals);
    let scaled = x * scale;
    if !scaled.is_finite() {
        return general(n);
    }
    // Dividing an already integral product can introduce a one-ulp error at high precision.
    let mut rounded = if scaled.fract() == 0.0 {
        x
    } else {
        scaled.round() / scale
    };
    let mut suffix = &toks[toks.len()..];
    let mut exp = String::new();
    if let Some(i) = exp_at {
        if rounded >= 10f64.powi(places.max(1)) {
            rounded = 1.0;
            exponent += places.max(1);
        }
        let width = toks[i + 2..]
            .iter()
            .take_while(|t| matches!(t, Tok::Bare('0' | '#')))
            .count();
        suffix = &toks[i + 2 + width..];
        let sign = if exponent < 0 {
            "-"
        } else if matches!(toks[i + 1], Tok::Bare('+')) {
            "+"
        } else {
            ""
        };
        exp = format!("E{sign}{:0width$}", exponent.abs());
    }
    let fixed = format!("{:.*}", decimals as usize, rounded);
    let (int, frac) = fixed.split_once('.').unwrap_or((&fixed, ""));
    let mut digits = format!("{int:0>min_int$}");
    if min_int == 0 && digits == "0" {
        digits.clear();
    }
    if grouped {
        digits = group_thousands(&digits);
    }
    if dot {
        let keep = frac.trim_end_matches('0').len().max(min_frac);
        digits.push('.');
        digits.push_str(&frac[..keep]);
    }
    if section.fill.is_some() && n == 0.0 && !has("0") {
        digits.clear(); // The ?? in an accounting dash section reserve space only.
    }
    digits.push_str(&exp);
    let (mut out, mut placed) = (String::new(), false);
    for t in mantissa.iter().chain(suffix) {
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

fn section_color(name: &str) -> Option<StyleColor> {
    let lower = name.to_ascii_lowercase();
    let rgb = match lower.as_str() {
        "red" => "FF0000",
        "blue" => "0000FF",
        "green" => "00FF00",
        "cyan" => "00FFFF",
        "magenta" => "FF00FF",
        "yellow" => "FFFF00",
        "black" => "000000",
        "white" => "FFFFFF",
        _ => {
            // Excel Color1..56 map to the customizable part of the indexed palette.
            let n: u32 = lower.strip_prefix("color")?.trim().parse().ok()?;
            return (1..=56).contains(&n).then(|| StyleColor::Indexed(n + 7));
        }
    };
    Some(StyleColor::Rgb(format!("FF{rgb}")))
}

fn text(toks: &[Tok]) -> String {
    toks.iter()
        .map(|t| match t {
            Tok::Lit(s) => s.clone(),
            Tok::Bare(c) => c.to_string(),
        })
        .collect()
}

/// `# ?/?`, `# ??/??`, `?/?` or a fixed denominator such as `# ?/8`, between literals.
fn fraction(x: f64, toks: &[Tok], slash: usize, minus: bool) -> Option<String> {
    let place = |t: &Tok| matches!(t, Tok::Bare('0' | '#' | '?'));
    let run = |end: usize| {
        toks[..end]
            .iter()
            .rposition(|t| !place(t))
            .map_or(0, |i| i + 1)
    };
    let num = run(slash);
    let den_end = slash
        + 1
        + toks[slash + 1..]
            .iter()
            .take_while(|t| matches!(t, Tok::Bare(c) if c.is_ascii_digit() || "#?".contains(*c)))
            .count();
    let den = text(&toks[slash + 1..den_end]);
    // The integer part is the last placeholder run before the numerator.
    let int = toks[..num]
        .iter()
        .rposition(place)
        .map(|i| run(i + 1)..i + 1);
    let head = int.as_ref().map_or(num, |r| r.start);
    let fixed = den.parse::<u64>().ok().filter(|_| !den.starts_with('0'));
    if num == slash
        || den.is_empty()
        || (fixed.is_none() && !den.chars().all(|c| "0#?".contains(c)))
        || toks[..head].iter().chain(&toks[den_end..]).any(place)
    {
        return None;
    }
    let (mut whole, part) = match int {
        Some(_) => (x.trunc(), x.fract()),
        None => (0.0, x),
    };
    let (mut p, q) = match fixed {
        Some(q) => ((part * q as f64).round() as u64, q),
        None => closest(part, 10u64.saturating_pow(den.len() as u32) - 1),
    };
    if int.is_some() && p == q {
        whole += 1.0;
        p = 0;
    }
    let mut core = String::new();
    if let Some(r) = int.clone() {
        let digits = if whole == 0.0 {
            String::new()
        } else {
            format!("{whole:.0}")
        };
        core += &pad(&digits, &text(&toks[r.clone()]), true);
        if p != 0 {
            core += &text(&toks[r.end..num]);
        }
    }
    // A whole number blanks the fraction, as Excel does.
    if p != 0 || int.is_none() {
        core += &pad(&p.to_string(), &text(&toks[num..slash]), true);
        core.push('/');
        core += &fixed.map_or_else(|| pad(&q.to_string(), &den, false), |_| den.clone());
    }
    let core = match core.trim() {
        "" => "0",
        s => s,
    };
    let sign = if minus { "-" } else { "" };
    Some(format!(
        "{sign}{}{core}{}",
        text(&toks[..head]),
        text(&toks[den_end..])
    ))
}

/// Pads `digits` to the width of placeholder `marks`: `?` adds a space, `0` a zero, `#` nothing.
fn pad(digits: &str, marks: &str, left: bool) -> String {
    let extra = marks.len().saturating_sub(digits.len());
    let marks = if left {
        &marks[..extra]
    } else {
        &marks[marks.len() - extra..]
    };
    let fill: String = marks
        .chars()
        .filter_map(|c| match c {
            '?' => Some(' '),
            '0' => Some('0'),
            _ => None,
        })
        .collect();
    if left {
        fill + digits
    } else {
        format!("{digits}{fill}")
    }
}

/// The closest `p/q` to `x` with `q <= max`: continued-fraction convergents, then the better of
/// the last one and the best semiconvergent (a Stern-Brocot descent taken a run at a time).
fn closest(x: f64, max: u64) -> (u64, u64) {
    let (mut p0, mut q0, mut p1, mut q1) = (0u64, 1u64, 1u64, 0u64);
    let mut r = x;
    for _ in 0..128 {
        let a = r.floor() as u64;
        let q2 = a.saturating_mul(q1).saturating_add(q0);
        if q2 > max {
            let k = (max - q0) / q1;
            let (p, q) = (k.saturating_mul(p1).saturating_add(p0), k * q1 + q0);
            let off = |p: u64, q: u64| (x - p as f64 / q as f64).abs();
            return if off(p, q) < off(p1, q1) {
                (p, q)
            } else {
                (p1, q1)
            };
        }
        (p0, q0, p1, q1) = (p1, q1, a.saturating_mul(p1).saturating_add(p0), q2);
        let f = r - a as f64;
        if f < 1e-9 {
            break;
        }
        r = 1.0 / f;
    }
    (p1, q1)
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
                if chars.next() == Some(' ')
                    && !toks.iter().any(|t| matches!(t, Tok::Bare('0' | '#' | '?')))
                {
                    section.fill = Some(toks.len());
                }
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
                } else if let Some(color) = section_color(&inner) {
                    section.color = Some(color);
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
    if !time {
        return format_excel_date(n, date1904);
    }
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

/// The serial of an ISO 8601 `t="d"` value, `YYYY-MM-DD` with an optional `THH:MM[:SS]`.
pub(crate) fn iso_serial(s: &str, date1904: bool) -> Option<f64> {
    let (date, time) = s.trim().split_once('T').unwrap_or((s.trim(), ""));
    let mut ymd = date.splitn(3, '-').map(str::parse::<i64>);
    let (y, m, d) = (ymd.next()?.ok()?, ymd.next()?.ok()?, ymd.next()?.ok()?);
    let (yy, mm) = if m <= 2 { (y - 1, m + 9) } else { (y, m - 3) };
    let (era, yoe) = (yy.div_euclid(400), yy.rem_euclid(400));
    let day = era * 146_097 + yoe * 365 + yoe / 4 - yoe / 100 + (153 * mm + 2) / 5 + d - 719_469;
    if civil_from_days(day) != (y, m, d) {
        return None;
    }
    let mut fraction = 0.0;
    if !time.is_empty() {
        let parts = time.trim_end_matches('Z').split(':');
        for (part, per_day) in parts.zip([24.0, 1440.0, 86_400.0]) {
            fraction += part.parse::<f64>().ok()? / per_day;
        }
    }
    let serial = match date1904 {
        true => day - DAY_1904_01_01,
        // Serials before 1900-03-01 skip Excel's fictitious 1900-02-29.
        false => day - DAY_1899_12_30 - i64::from(day - DAY_1899_12_30 < 61),
    };
    Some(serial as f64 + fraction)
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

    fn format_number(n: f64, code: &str, date1904: bool) -> String {
        format_cell_display(&CellValue::Number(n), Some(code), date1904)
    }

    #[test]
    fn scientific_and_engineering() {
        for (n, code, expected) in [
            (1250., "0.00E+00", "1.25E+03"),
            (1234.5, "0.00E+00", "1.23E+03"),
            (0.00125, "0.00E+00", "1.25E-03"),
            (-1234.5, "0.00E+00", "-1.23E+03"),
            (9.999, "0.00E+00", "1.00E+01"),
            (0., "0.00E+00", "0.00E+00"),
            (1e308, "0.00E+00", "1.00E+308"),
            (12500., "##0.0E+0", "12.5E+3"),
            (0.000125, "##0.0E+0", "125.0E-6"),
            (999.99, "##0.0E+0", "1.0E+3"),
            (1250., "0.00E-00 ms", "1.25E03 ms"),
        ] {
            assert_eq!(format_number(n, code, false), expected, "{n} {code}");
        }
    }

    #[test]
    fn fractions() {
        let pi = std::f64::consts::PI;
        for (n, code, expected) in [
            (1.5, "# ?/?", "1 1/2"),
            (0.75, "# ?/?", "3/4"),
            (0.3, "# ?/?", "2/7"),
            (pi, "# ??/??", "3 14/99"),
            (pi, "# ???/???", "3  16/113"),
            (0.5, "# ?/8", "4/8"),
            (1.25, "# ?/8", "1 2/8"),
            (0.3, "# ??/16", "5/16"),
            (-1.5, "# ?/?", "-1 1/2"),
            (2.0, "# ?/?", "2"),
            (0.0, "# ?/?", "0"),
            (0.999, "# ?/?", "1"),
            (1.5, "?/?", "3/2"),
            (1.5, "# ??/??", "1  1/2"),
            (1.5, r##""$"# ?/? "in""##, "$1 1/2 in"),
            (1.5, "0/0/0", "1.5"),
        ] {
            assert_eq!(format_number(n, code, false), expected, "{n} {code}");
        }
    }

    #[test]
    fn selected_section_color_and_accounting() {
        let code = r#"_("$"* #,##0.00_);[Red]_("$"* (#,##0.00);[Color4]_("$"* "-"??_);[Blue]@"#;
        let styled = |v| format_cell_styled(&v, Some(code), false);
        let neg = styled(CellValue::Number(-1234.5));
        assert_eq!(neg.color, Some(StyleColor::Rgb("FFFF0000".into())));
        assert_eq!(
            neg.accounting_split,
            Some(("$".into(), "(1,234.50)".into()))
        );
        assert_eq!(neg.text, "$(1,234.50)");
        assert_eq!(format_number(42., "0* ", false), "42");
        let zero = styled(CellValue::Number(0.));
        assert_eq!(zero.accounting_split, Some(("$".into(), "-".into())));
        assert_eq!(zero.color, Some(StyleColor::Indexed(11)));
        assert_eq!(styled(CellValue::Number(2.)).text, "$2.00");
        assert_eq!(
            styled(CellValue::Text("ok".into())).color,
            section_color("blue")
        );
        assert_eq!(
            format_cell_styled(&CellValue::Number(2.), Some("[Green][>0]0;[Red]0"), false).color,
            section_color("Green")
        );
    }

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

    #[test]
    fn e6_placeholders_scaling_and_text_sections() {
        for (n, fmt, expected) in [
            (5.0, "0.", "5."),
            (0.5, "#.00", ".50"),
            (1.5, "0.0#", "1.5"),
            (1.25, "0.0#", "1.25"),
            (1234567.0, "0,", "1235"),
            (1234567.0, "#,##0,,", "1"),
            (5.0, "0,000", "0,005"),
            (1234567.0, "0,000", "1,234,567"),
            (0.5, "0%%", "5000%%"),
            (-0.5, "hh:mm", "#####"),
            (45678.9999999, "yyyy-mm-dd", "2025-01-21"),
        ] {
            assert_eq!(format_number(n, fmt, false), expected, "{fmt}, {n}");
        }
        for n in [f64::NAN, -1.0, 1e7] {
            assert_eq!(format_number(n, "yyyy-mm-dd", false), "#####", "{n}");
        }
        let text = |code| format_cell_styled(&CellValue::Text("x".into()), Some(code), false);
        assert_eq!(text(r#""a;b"@"#).text, "a;bx");
        assert_eq!(text("[Blue]@").color, section_color("blue"));
        assert_eq!(text("@").text, "x");
        assert_eq!(text("0.00").text, "x");
        let red = format_cell_styled(&CellValue::Number(3.0), Some("[Red][DBNum1]0"), false);
        assert_eq!((red.text.as_str(), red.color), ("3", section_color("red")));
    }

    #[test]
    fn iso_dates_map_to_serials() {
        assert_eq!(iso_serial("2024-01-15", false), Some(45306.0));
        assert_eq!(iso_serial("2024-01-15T12:00:00Z", false), Some(45306.5));
        assert_eq!(iso_serial("2024-01-15", true), Some(43844.0));
        assert_eq!(iso_serial("1900-02-28", false), Some(59.0));
        assert_eq!(iso_serial("1900-03-01", false), Some(61.0));
        assert_eq!(iso_serial("2024-02-30", false), None);
        assert_eq!(iso_serial("15/01/2024", false), None);
    }
}
