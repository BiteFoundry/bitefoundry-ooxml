use bitefoundry_opc::OpcError;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt;

/// 1-based worksheet cell coordinate (`row >= 1`, `col >= 1`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CellCoord {
    pub row: u32,
    pub col: u32,
}

impl CellCoord {
    pub const MAX_ROW: u32 = 1_048_576;
    pub const MAX_COL: u32 = 16_384;

    pub fn new(row: u32, col: u32) -> Option<Self> {
        let coord = Self { row, col };
        coord.is_valid().then_some(coord)
    }

    pub fn is_valid(self) -> bool {
        (1..=Self::MAX_ROW).contains(&self.row) && (1..=Self::MAX_COL).contains(&self.col)
    }

    /// Parses A1 syntax with optional absolute column and row markers.
    pub fn from_a1(s: &str) -> Option<Self> {
        let s = s.trim();
        let s = s.strip_prefix('$').unwrap_or(s);
        let (letters, row) = s.split_at(s.find(|c: char| !c.is_ascii_alphabetic())?);
        let row = row.strip_prefix('$').unwrap_or(row);
        if !row.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        Self::new(row.parse().ok()?, letters_to_col(letters)?)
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

    pub fn is_valid(self) -> bool {
        self.start.is_valid()
            && self.end.is_valid()
            && self.start.row <= self.end.row
            && self.start.col <= self.end.col
    }

    /// Invalid ranges have no cells, including reversed deserialized bounds.
    pub fn cell_count(self) -> u64 {
        if !self.is_valid() {
            return 0;
        }
        let rows = u64::from(self.end.row - self.start.row + 1);
        let cols = u64::from(self.end.col - self.start.col + 1);
        rows.checked_mul(cols).expect("Excel grid fits u64")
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
        if let Some((sheet_raw, addr)) = raw.rsplit_once('!') {
            let invalid = || XlsxError::InvalidAddress(input.to_string());
            let name = sheet_raw.trim();
            let sheet = if let Some(quoted) = name.strip_prefix('\'') {
                let inner = quoted.strip_suffix('\'').ok_or_else(invalid)?;
                if inner.replace("''", "").contains('\'') {
                    return Err(invalid());
                }
                inner.replace("''", "'")
            } else {
                if name.contains(['\'', '!']) {
                    return Err(invalid());
                }
                name.to_string()
            };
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
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "std::ops::Not::not")
    )]
    pub formula_hidden: bool,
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

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "camelCase"))]
pub enum SheetVisibility {
    #[default]
    Visible,
    Hidden,
    VeryHidden,
}

/// First saved sheet view, with one-based row and column indices.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SheetViewMeta {
    pub sheet_id: u32,
    pub name: String,
    pub visibility: SheetVisibility,
    pub active_cell: Option<CellCoord>,
    /// First range of the first selection.
    pub selection: Option<CellRange>,
    pub top_left: Option<CellCoord>,
    pub hidden_rows: BTreeSet<u32>,
    pub hidden_cols: BTreeSet<u32>,
}

/// Saved worksheet views in tab order.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct WorkbookViewMeta {
    /// Zero-based tab index in the first workbook view.
    pub active_tab: usize,
    pub sheets: Vec<SheetViewMeta>,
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

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "lowercase"))]
pub enum ClearKind {
    Contents,
    Formats,
    All,
}

#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum XlsxEdit {
    Set {
        sheet_id: u32,
        coord: CellCoord,
        value: EditValue,
    },
    Clear {
        sheet_id: u32,
        range: CellRange,
        kind: ClearKind,
    },
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct EditOptions {
    pub strip_signatures: bool,
    pub force_unprotect: bool,
}

#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct EditOutcome {
    pub edited: Vec<CellChange>,
    pub recalculated: Vec<CellChange>,
    pub calc_chain_removed: bool,
    pub deferred_recalc: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum FormulaWriteMode {
    PreserveExisting,
    WriteNormalized(String),
}

#[derive(Debug, Clone, PartialEq)]
pub struct CalcCellUpdate {
    pub sheet_id: u32,
    pub coord: CellCoord,
    /// `None` = strip stale `<v>` cache (deferred/uncalculated); `Some(CellValue::Empty)` = empty value.
    pub value: Option<CellValue>,
    pub owner_anchor: Option<CellCoord>,
    pub array_range: Option<CellRange>,
    pub dynamic_array: bool,
    pub formula_write: FormulaWriteMode,
}

#[derive(Debug, Clone, Default, PartialEq)]
pub struct CalcDiff {
    pub updates: Vec<CalcCellUpdate>,
    pub cleared_spills: Vec<(u32, CellCoord)>,
    pub deferred: bool,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormulaKind {
    Normal,
    SharedMaster {
        si: u32,
        ref_range: Option<CellRange>,
    },
    SharedFollower {
        si: u32,
    },
    ArrayCse {
        ref_range: Option<CellRange>,
    },
    DynamicArray {
        ref_range: Option<CellRange>,
        cm: Option<u32>,
    },
}

/// Raw sheetProtection flags (true means the operation is restricted).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct SheetProtection {
    pub protected: bool,
    pub select_locked_cells: bool,
    pub select_unlocked_cells: bool,
    pub format_cells: bool,
    pub insert_rows: bool,
    pub delete_rows: bool,
    pub sort: bool,
    pub auto_filter: bool,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct WorkbookProtection {
    pub lock_structure: bool,
    pub lock_windows: bool,
}

#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "type", content = "value"))]
pub enum EditValue {
    Number(f64),
    Text(String),
    Bool(bool),
    Formula(String),
    Empty,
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
    InvalidXmlChar {
        address: String,
        code_point: u32,
    },
    NonFiniteNumber {
        address: String,
    },
    ProtectedSheet {
        sheet: String,
        coord: Option<String>,
    },
    ProtectedWorkbook,
    SharedFormulaError {
        sheet: String,
        si: u32,
        coord: String,
        detail: String,
    },
    ArrayFormulaOverlap {
        sheet: String,
        coord: String,
        range: String,
    },
    BatchError {
        index: usize,
        sheet: String,
        coord: String,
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
            Self::InvalidXmlChar { address, code_point } => write!(f, "{address}: invalid XML 1.0 character U+{code_point:04X}"),
            Self::NonFiniteNumber { address } => write!(f, "{address}: number must be finite"),
            Self::ProtectedSheet { sheet, coord: Some(c) } => write!(f, "{sheet}!{c}: cell is protected"),
            Self::ProtectedSheet { sheet, coord: None } => write!(f, "sheet {sheet:?} is protected"),
            Self::ProtectedWorkbook => write!(f, "workbook structure is protected"),
            Self::SharedFormulaError { sheet, si, coord, detail } => write!(f, "{sheet}!{coord}: shared formula {si}: {detail}"),
            Self::ArrayFormulaOverlap { sheet, coord, range } => write!(f, "{sheet}!{coord}: overlaps array formula {range}"),
            Self::BatchError { index, sheet, coord, message } => write!(f, "edit {index} ({sheet}!{coord}): {message}"),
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn e2_addresses_and_grid_bounds() {
        for bad in [
            "A0", "XFE1", "A1048577", "A$B1", "$$A1", "A1$", "A$1$", "A+1",
        ] {
            assert!(CellCoord::from_a1(bad).is_none(), "{bad}");
        }
        let mut r = CellRange::parse("$A$1:XFD1048576").unwrap();
        assert_eq!(r.cell_count(), 17_179_869_184);
        r.start.row = u32::MAX;
        assert!(!r.is_valid());
        assert_eq!(r.cell_count(), 0);
        for (input, sheet) in [
            ("'Q1!Plan'!A1", "Q1!Plan"),
            ("'O''Brien'!C4", "O'Brien"),
            ("/Sheet/A1:B2", "Sheet"),
        ] {
            assert_eq!(SheetTarget::parse(input, None).unwrap().sheet, sheet);
        }
        for bad in ["'Q1!A1", "Q1'!A1", "'O'Brien'!A1", "'Q1'junk!A1", "A!B!A1"] {
            assert!(SheetTarget::parse(bad, None).is_err(), "{bad}");
        }
        assert_eq!(
            EditValue::parse_user_input("=1+1"),
            EditValue::Text("=1+1".into())
        );
        assert_eq!(
            EditValue::parse_user_input("inf"),
            EditValue::Text("inf".into())
        );
    }
}
