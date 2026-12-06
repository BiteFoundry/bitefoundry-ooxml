use bitefoundry_opc::OpcError;
use std::collections::BTreeMap;
use std::fmt;

/// 1-based worksheet cell coordinate (`row >= 1`, `col >= 1`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CellCoord {
    pub row: u32,
    pub col: u32,
}

impl CellCoord {
    /// Creates a coordinate, returning `None` if `row == 0` or `col == 0`.
    pub fn new(row: u32, col: u32) -> Option<Self> {
        if row == 0 || col == 0 {
            return None;
        }
        Some(Self { row, col })
    }

    /// Parses an A1-style reference such as `"B2"` or `"$AA$15"`.
    pub fn from_a1(s: &str) -> Option<Self> {
        let s = s.trim();
        let mut letters = String::new();
        let mut digits = String::new();
        let mut in_digits = false;
        for ch in s.chars() {
            if ch == '$' {
                continue;
            }
            if !in_digits && ch.is_ascii_alphabetic() {
                letters.push(ch.to_ascii_uppercase());
            } else if ch.is_ascii_digit() {
                in_digits = true;
                digits.push(ch);
            } else {
                return None;
            }
        }
        if letters.is_empty() || digits.is_empty() {
            return None;
        }
        let col = letters_to_col(&letters)?;
        let row: u32 = digits.parse().ok()?;
        Self::new(row, col)
    }

    /// Formats as A1 notation (e.g. `"B2"`).
    pub fn to_a1(self) -> String {
        format!("{}{}", col_to_letters(self.col), self.row)
    }
}

impl fmt::Display for CellCoord {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.to_a1())
    }
}

/// Converts a 1-based column index (`1 -> "A"`, `27 -> "AA"`).
pub fn col_to_letters(mut col: u32) -> String {
    let mut out = Vec::new();
    while col > 0 {
        let rem = (col - 1) % 26;
        out.push((b'A' + rem as u8) as char);
        col = (col - 1) / 26;
    }
    out.reverse();
    out.into_iter().collect()
}

/// Converts ASCII column letters (`"A" -> 1`, `"AA" -> 27`).
pub fn letters_to_col(letters: &str) -> Option<u32> {
    if letters.is_empty() {
        return None;
    }
    let mut col: u32 = 0;
    for b in letters.bytes() {
        if !b.is_ascii_alphabetic() {
            return None;
        }
        let v = (b.to_ascii_uppercase() - b'A') as u32 + 1;
        col = col.checked_mul(26)?.checked_add(v)?;
    }
    (col > 0).then_some(col)
}

/// Inclusive rectangular cell range (`start <= end` on both axes).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CellRange {
    pub start: CellCoord,
    pub end: CellCoord,
}

impl CellRange {
    pub fn new(a: CellCoord, b: CellCoord) -> Self {
        Self {
            start: CellCoord {
                row: a.row.min(b.row),
                col: a.col.min(b.col),
            },
            end: CellCoord {
                row: a.row.max(b.row),
                col: a.col.max(b.col),
            },
        }
    }

    pub fn single(c: CellCoord) -> Self {
        Self { start: c, end: c }
    }

    /// Parses `"B2"` or `"A1:F30"`.
    pub fn parse(s: &str) -> Option<Self> {
        let s = s.trim();
        if let Some((a, b)) = s.split_once(':') {
            Some(Self::new(CellCoord::from_a1(a)?, CellCoord::from_a1(b)?))
        } else {
            Some(Self::single(CellCoord::from_a1(s)?))
        }
    }

    pub fn is_single(self) -> bool {
        self.start == self.end
    }
}

/// Parsed semantic address targeting a sheet and cell/range.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SheetTarget {
    pub sheet: String,
    pub range: CellRange,
}

impl SheetTarget {
    /// Parses `"/예산/A1:F30"`, `"/Sheet1/B2"`, `"예산!B2"`, `"'My Sheet'!A1:C5"`, or `"A1:B5"` (using `default_sheet`).
    pub fn parse(input: &str, default_sheet: Option<&str>) -> Result<Self, XlsxError> {
        let raw = input.trim();
        if raw.is_empty() {
            return Err(XlsxError::InvalidAddress(input.to_string()));
        }
        if let Some(rest) = raw.strip_prefix('/') {
            let (sheet, addr) = rest
                .split_once('/')
                .ok_or_else(|| XlsxError::InvalidAddress(input.to_string()))?;
            let range = CellRange::parse(addr)
                .ok_or_else(|| XlsxError::InvalidAddress(input.to_string()))?;
            if sheet.is_empty() {
                return Err(XlsxError::InvalidAddress(input.to_string()));
            }
            return Ok(Self {
                sheet: sheet.to_string(),
                range,
            });
        }
        if let Some((sheet_raw, addr)) = raw.split_once('!') {
            let sheet = sheet_raw
                .trim()
                .strip_prefix('\'')
                .and_then(|s| s.strip_suffix('\''))
                .map(|s| s.replace("''", "'"))
                .unwrap_or_else(|| sheet_raw.trim().to_string());
            let range = CellRange::parse(addr)
                .ok_or_else(|| XlsxError::InvalidAddress(input.to_string()))?;
            if sheet.is_empty() {
                return Err(XlsxError::InvalidAddress(input.to_string()));
            }
            return Ok(Self { sheet, range });
        }
        let sheet = default_sheet
            .filter(|s| !s.is_empty())
            .ok_or_else(|| XlsxError::InvalidAddress(input.to_string()))?;
        let range =
            CellRange::parse(raw).ok_or_else(|| XlsxError::InvalidAddress(input.to_string()))?;
        Ok(Self {
            sheet: sheet.to_string(),
            range,
        })
    }
}

/// Typed cell value.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "type", content = "value"))]
pub enum CellValue {
    Empty,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(String),
}

/// Full cell snapshot returned by readers and rendered in TUI.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CellData {
    pub coord: CellCoord,
    pub value: CellValue,
    pub display: String,
    pub formula: Option<String>,
    pub style_index: Option<u32>,
    pub num_fmt: Option<String>,
}

/// Metadata for one worksheet in the workbook.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SheetInfo {
    pub name: String,
    pub sheet_id: u32,
    pub part_path: String,
    pub max_row: u32,
    pub max_col: u32,
    pub cell_count: usize,
    pub formula_count: usize,
}

/// Top-level workbook summary.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct WorkbookInfo {
    pub date1904: bool,
    pub sheets: Vec<SheetInfo>,
    pub shared_string_count: usize,
    pub digitally_signed: bool,
}

/// Sparse sheet cell map for viewport rendering and lookup.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SheetGridData {
    pub name: String,
    pub max_row: u32,
    pub max_col: u32,
    pub cells: BTreeMap<(u32, u32), CellData>,
}

/// New scalar value written to an existing cell in `v0.1.0`.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum EditValue {
    Number(f64),
    Text(String),
    Bool(bool),
}

impl EditValue {
    /// Parses CLI / TUI scalar text: finite number -> `Number`, `TRUE`/`FALSE` -> `Bool`, else `Text`.
    pub fn parse_user_input(raw: &str) -> Self {
        let trimmed = raw.trim();
        if trimmed.eq_ignore_ascii_case("TRUE") {
            return Self::Bool(true);
        }
        if trimmed.eq_ignore_ascii_case("FALSE") {
            return Self::Bool(false);
        }
        if let Ok(n) = trimmed.parse::<f64>() {
            if n.is_finite() {
                return Self::Number(n);
            }
        }
        Self::Text(raw.to_string())
    }
}

/// One cell whose stored value changed during a `set_cell` operation.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CellChange {
    pub sheet: String,
    pub coord: CellCoord,
    pub before: CellValue,
    pub after: CellValue,
}

/// Result returned by `XlsxWorkbook::set_cell_bytes` / `set_cell_save`.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SetCellOutcome {
    pub edited: CellChange,
    pub recalculated: Vec<CellChange>,
    pub calc_chain_removed: bool,
}

/// Errors produced by `bitefoundry-xlsx`.
#[derive(Debug)]
pub enum XlsxError {
    Opc(OpcError),
    SheetNotFound(String),
    InvalidAddress(String),
    CellNotFound {
        sheet: String,
        coord: String,
    },
    Date1904RecalcUnsupported,
    UncomputableFormula {
        sheet: String,
        coord: String,
        detail: String,
    },
    Xml {
        part: String,
        message: String,
    },
    CalcUnavailable,
}

impl fmt::Display for XlsxError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Opc(e) => write!(f, "{e}"),
            Self::SheetNotFound(s) => write!(f, "sheet {s:?} not found in workbook"),
            Self::InvalidAddress(a) => write!(f, "invalid cell or range address: {a:?}"),
            Self::CellNotFound { sheet, coord } => {
                write!(f, "{sheet}!{coord}: cell not present in worksheet XML")
            }
            Self::Date1904RecalcUnsupported => write!(
                f,
                "date1904 workbook: IronCalc only supports the 1900 date system, so recalculated date values would be inaccurate"
            ),
            Self::UncomputableFormula {
                sheet,
                coord,
                detail,
            } => write!(f, "{sheet}!{coord}: uncomputable formula ({detail})"),
            Self::Xml { part, message } => write!(f, "{part}: {message}"),
            Self::CalcUnavailable => {
                write!(f, "formula recalculation requires the `calc` feature")
            }
        }
    }
}

impl std::error::Error for XlsxError {}

impl From<OpcError> for XlsxError {
    fn from(e: OpcError) -> Self {
        Self::Opc(e)
    }
}
