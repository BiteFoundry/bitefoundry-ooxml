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

// These public data types share the same optional wire representation.
macro_rules! xlsx_types {
    ($($item:item)*) => {$(
        #[derive(Debug, Clone, PartialEq)]
        #[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
        $item
    )*};
}

/// Normalizes `RRGGBB` or `AARRGGBB`, optionally `#`-prefixed, to uppercase `AARRGGBB`.
pub fn normalize_argb(s: &str) -> Result<String, XlsxError> {
    let hex = s.strip_prefix('#').unwrap_or(s).to_ascii_uppercase();
    match hex.len() {
        _ if !hex.bytes().all(|b| b.is_ascii_hexdigit()) => {}
        6 => return Ok(format!("FF{hex}")),
        8 => return Ok(hex),
        _ => {}
    }
    Err(XlsxError::Xml {
        part: "color".into(),
        message: format!("expected RRGGBB or AARRGGBB, got {s:?}"),
    })
}

xlsx_types! {
    #[derive(Default)]
    pub enum PatchField<T> {
        #[default]
        Keep,
        Clear,
        Set(T),
    }
    pub enum StyleColor {
        Auto,
        Rgb(String),
        Theme { theme: u32, tint: Option<f64> },
        Indexed(u32),
    }
    #[derive(Copy, Default)]
    pub enum BorderLineStyle {
        #[default]
        None,
        Thin, Medium, Dashed, Dotted, Thick, Double, Hair, MediumDashed,
        DashDot, MediumDashDot, DashDotDot, MediumDashDotDot, SlantDashDot,
    }
    #[derive(Default)]
    pub struct BorderEdge {
        pub style: BorderLineStyle,
        pub color: Option<StyleColor>,
    }
    #[derive(Copy, Default)]
    pub enum HorizontalAlign {
        #[default]
        General,
        Left, Center, Right, Fill, Justify, CenterContinuous, Distributed,
    }
    #[derive(Copy, Default)]
    pub enum VerticalAlign {
        Top, Center,
        #[default]
        Bottom,
        Justify, Distributed,
    }
    #[derive(Default)]
    pub struct FontStyle {
        pub name: String,
        pub size_pt: f64,
        pub bold: bool,
        pub italic: bool,
        pub underline: bool,
        pub strike: bool,
        pub color: Option<StyleColor>,
    }
    #[derive(Default)]
    pub struct FillStyle {
        pub pattern: Option<String>,
        pub fg_color: Option<StyleColor>,
        pub bg_color: Option<StyleColor>,
    }
    #[derive(Default)]
    pub struct BorderStyle {
        pub left: BorderEdge,
        pub right: BorderEdge,
        pub top: BorderEdge,
        pub bottom: BorderEdge,
    }
    #[derive(Default)]
    pub struct AlignmentStyle {
        pub horizontal: HorizontalAlign,
        pub vertical: VerticalAlign,
        pub wrap_text: bool,
        pub indent: u32,
        pub text_rotation: u32,
    }
    pub struct ProtectionStyle {
        pub locked: bool,
        pub hidden: bool,
    }
    #[derive(Default)]
    pub struct ResolvedStyle {
        pub num_fmt: Option<String>,
        pub font: FontStyle,
        pub fill: FillStyle,
        pub border: BorderStyle,
        pub alignment: AlignmentStyle,
        pub protection: ProtectionStyle,
    }
    pub struct NormalFontSpec {
        pub family: String,
        pub size_pt: f64,
    }
    pub struct FormattedCell {
        pub text: String,
        pub color: Option<StyleColor>,
        pub accounting_split: Option<(String, String)>,
    }
    #[derive(Default)]
    #[cfg_attr(feature = "serde", serde(default))]
    pub struct StylePatch {
        pub num_fmt: PatchField<String>,
        pub font_name: PatchField<String>,
        pub font_size_pt: PatchField<f64>,
        pub bold: PatchField<bool>,
        pub italic: PatchField<bool>,
        pub underline: PatchField<bool>,
        pub strike: PatchField<bool>,
        pub font_color: PatchField<StyleColor>,
        pub fill_color: PatchField<StyleColor>,
        pub border_left: PatchField<BorderEdge>,
        pub border_right: PatchField<BorderEdge>,
        pub border_top: PatchField<BorderEdge>,
        pub border_bottom: PatchField<BorderEdge>,
        pub border_outline: PatchField<BorderEdge>,
        pub border_inner: PatchField<BorderEdge>,
        pub horizontal: PatchField<HorizontalAlign>,
        pub vertical: PatchField<VerticalAlign>,
        pub wrap_text: PatchField<bool>,
        pub indent: PatchField<u32>,
        pub text_rotation: PatchField<u32>,
        pub locked: PatchField<bool>,
        pub hidden: PatchField<bool>,
    }
}

impl Default for ProtectionStyle {
    fn default() -> Self {
        Self {
            locked: true,
            hidden: false,
        }
    }
}

xlsx_types! {
    #[derive(Copy, Default)]
    pub struct FreezePane {
        pub rows: u32,
        pub cols: u32,
        pub top_left: Option<CellCoord>,
    }
    /// One-based axes. Resize uses column width units or row height in points.
    pub enum AxisEdit {
        Insert { sheet_id: u32, at: u32, count: u32 },
        Delete { sheet_id: u32, at: u32, count: u32 },
        Resize { sheet_id: u32, start: u32, end: u32, size: f64 },
        SetHidden { sheet_id: u32, start: u32, end: u32, hidden: bool },
        SetOutline { sheet_id: u32, start: u32, end: u32, level: u8 },
        SetCollapsed { sheet_id: u32, index: u32, collapsed: bool },
    }
    pub enum MergeEdit {
        Merge { sheet_id: u32, range: CellRange, allow_data_loss: bool },
        Unmerge { sheet_id: u32, range: CellRange },
    }
    pub enum PaneEdit {
        /// Zero rows and zero columns unfreeze the pane.
        Freeze { sheet_id: u32, rows: u32, cols: u32 },
    }
    pub enum SheetEdit {
        Add { name: String, after_sheet_id: Option<u32>, sheet_id: Option<u32> },
        Duplicate { source_sheet_id: u32, new_name: String, sheet_id: Option<u32> },
        Rename { sheet_id: u32, new_name: String },
        Delete { sheet_id: u32 },
        Reorder { sheet_id: u32, to_index: usize },
        SetVisibility { sheet_id: u32, visibility: SheetVisibility },
        SetTabColor { sheet_id: u32, color: Option<StyleColor> },
    }
    /// local_sheet_id is the zero-based workbook tab index, including chartsheets.
    pub struct DefinedNameInfo {
        pub name: String,
        pub formula: String,
        pub local_sheet_id: Option<u32>,
        pub hidden: bool,
    }
    pub enum NameEdit {
        Set { name: String, formula: String, local_sheet_id: Option<u32>, hidden: bool },
        Delete { name: String, local_sheet_id: Option<u32> },
    }
}

xlsx_types! {
    #[derive(Eq, Ord, PartialOrd, Hash)]
    pub enum FilterOwner { Worksheet, Table { rel_id: String } }
    #[derive(Copy)]
    pub enum FilterOp {
        Equal, NotEqual, LessThan, LessThanOrEqual, GreaterThan, GreaterThanOrEqual,
    }
    pub enum FilterColumnRule {
        Clear,
        Values { values: Vec<String>, include_blank: bool },
        Custom { and: bool, predicates: Vec<(FilterOp, String)> },
        /// A stored rule the engine cannot evaluate, such as `top10`; it can only be replaced or cleared.
        Unsupported { kind: String },
    }
    pub enum FilterEdit {
        Toggle { sheet_id: u32, owner: FilterOwner, range: CellRange },
        SetColumn { sheet_id: u32, owner: FilterOwner, col_offset: u32, rule: FilterColumnRule },
        Reapply { sheet_id: u32, owner: FilterOwner },
        ClearAllColumns { sheet_id: u32, owner: FilterOwner },
    }
    pub struct FilterColumnMeta {
        pub col_offset: u32,
        pub rule: FilterColumnRule,
    }
    #[derive(Copy)]
    pub struct SortKey {
        pub col_offset: u32,
        pub descending: bool,
    }
    pub struct SortStateMeta {
        pub range: CellRange,
        pub case_sensitive: bool,
        pub keys: Vec<SortKey>,
    }
    pub struct AutoFilterMeta {
        pub owner: FilterOwner,
        pub range: CellRange,
        pub columns: Vec<FilterColumnMeta>,
        pub sort_state: Option<SortStateMeta>,
        pub header_row_count: u32,
        pub totals_row_count: u32,
    }
    pub struct SortEdit {
        pub sheet_id: u32,
        pub owner: FilterOwner,
        pub range: CellRange,
        /// Whether `range` starts with a header row. The header and totals rows of a table never
        /// move, so this may be left out for one.
        #[cfg_attr(feature = "serde", serde(default))]
        pub has_header: bool,
        pub case_sensitive: bool,
        pub keys: Vec<SortKey>,
    }
    #[derive(Copy)]
    pub enum FindScope {
        Workbook,
        Sheet { sheet_id: u32 },
        Range { sheet_id: u32, range: CellRange },
    }
    #[derive(Copy)]
    pub enum FindMode { Values, Formulas }
    pub struct FindQuery {
        pub scope: FindScope,
        pub mode: FindMode,
        pub text: String,
        pub case_sensitive: bool,
        pub whole_cell: bool,
    }
    pub struct FindMatch {
        pub sheet_id: u32,
        pub coord: CellCoord,
        pub text: String,
        /// Half-open UTF-8 byte span of the first match within text.
        #[cfg_attr(feature = "serde", serde(default))]
        pub match_start: usize,
        #[cfg_attr(feature = "serde", serde(default))]
        pub match_end: usize,
    }
    #[derive(Default)]
    pub struct ReplacePlan {
        pub matches: Vec<FindMatch>,
        pub edits: Vec<XlsxEdit>,
        pub skipped_formulas: usize,
        #[cfg_attr(feature = "serde", serde(default))]
        pub skipped_coords: Vec<(String, CellCoord)>,
    }
}

xlsx_types! {
    #[derive(Copy, Eq)]
    #[cfg_attr(feature = "serde", serde(rename_all = "lowercase"))]
    pub enum TotalsFunction { Sum, Average, Count, Min, Max }
    pub struct TableColumnInfo {
        pub id: u32,
        pub name: String,
        /// The stored `totalsRowFunction`, such as `sum` or `custom`.
        pub totals_function: Option<String>,
    }
    /// A table as stored. Its name is unique in the workbook; `rel_id` only on its sheet.
    pub struct TableInfo {
        pub sheet_id: u32,
        pub sheet: String,
        pub rel_id: String,
        pub id: u32,
        pub name: String,
        /// With the header and totals rows.
        pub range: CellRange,
        pub columns: Vec<TableColumnInfo>,
        pub header_rows: u32,
        pub totals_rows: u32,
        pub auto_filter: bool,
        pub style: Option<String>,
    }
    /// Tables are found by name, ignoring case. A `range` includes the header and totals rows
    /// the table has.
    pub enum TableEdit {
        Add {
            sheet_id: u32,
            name: String,
            range: CellRange,
            /// Taken from the header cells when left out.
            #[cfg_attr(feature = "serde", serde(default))]
            columns: Option<Vec<String>>,
            #[cfg_attr(feature = "serde", serde(default = "default_true"))]
            has_header: bool,
            #[cfg_attr(feature = "serde", serde(default = "default_true"))]
            auto_filter: bool,
            #[cfg_attr(feature = "serde", serde(default))]
            totals_row: bool,
            /// By column name.
            #[cfg_attr(feature = "serde", serde(default))]
            totals_functions: BTreeMap<String, TotalsFunction>,
            #[cfg_attr(feature = "serde", serde(default))]
            style: Option<String>,
        },
        /// Fields left out keep what the table has. A header or totals row is added above or
        /// below the current range.
        Update {
            name: String,
            #[cfg_attr(feature = "serde", serde(default))]
            new_name: Option<String>,
            #[cfg_attr(feature = "serde", serde(default))]
            columns: Option<Vec<String>>,
            #[cfg_attr(feature = "serde", serde(default))]
            has_header: Option<bool>,
            #[cfg_attr(feature = "serde", serde(default))]
            auto_filter: Option<bool>,
            #[cfg_attr(feature = "serde", serde(default))]
            totals_row: Option<bool>,
            #[cfg_attr(feature = "serde", serde(default))]
            totals_functions: BTreeMap<String, TotalsFunction>,
            #[cfg_attr(feature = "serde", serde(default))]
            style: Option<String>,
        },
        Resize { name: String, range: CellRange },
        /// Keeps the cells and turns references to the table into cell ranges.
        Delete { name: String },
    }
}

xlsx_types! {
    pub struct ObjectChange {
        pub kind: String,
        pub id: String,
        pub action: String,
        pub sheet: Option<String>,
        pub address: Option<String>,
    }
    #[derive(Copy)]
    pub enum CfRuleKind { CellIs, Expression, DuplicateValues, UniqueValues, ColorScale, DataBar }
    #[derive(Copy)]
    pub enum CfOperator {
        Between, NotBetween, Equal, NotEqual, LessThan, LessThanOrEqual, GreaterThan, GreaterThanOrEqual,
    }
    #[derive(Copy)]
    pub enum CfValueType { Min, Max, Num, Percent, Percentile, Formula }
    pub struct CfValueObject {
        pub kind: CfValueType,
        pub value: Option<String>,
    }
    /// An absent font property inherits the base style, including for boolean flags.
    #[derive(Default)]
    pub struct DxfFont {
        pub name: Option<String>,
        pub size_pt: Option<f64>,
        pub bold: Option<bool>,
        pub italic: Option<bool>,
        pub underline: Option<bool>,
        pub strike: Option<bool>,
        pub color: Option<StyleColor>,
    }
    #[derive(Default)]
    pub struct DxfStyle {
        pub font: Option<DxfFont>,
        pub fill: Option<FillStyle>,
        pub border: Option<BorderStyle>,
        pub num_fmt: Option<String>,
    }
    /// IDs identify rules within a sheet. New rules may supply an empty ID.
    pub struct ConditionalFormatRule {
        pub id: String,
        pub ranges: Vec<CellRange>,
        pub priority: u32,
        pub stop_if_true: bool,
        pub kind: CfRuleKind,
        pub operator: Option<CfOperator>,
        pub formulas: Vec<String>,
        pub dxf_id: Option<u32>,
        pub dxf: Option<Box<DxfStyle>>,
        pub thresholds: Vec<CfValueObject>,
        pub colors: Vec<StyleColor>,
        pub show_value: bool,
    }
    pub enum RuleEdit {
        Upsert { sheet_id: u32, rule: ConditionalFormatRule },
        Delete { sheet_id: u32, id: String },
        Reorder { sheet_id: u32, ids: Vec<String> },
    }
    #[derive(Copy)]
    pub enum ValidationKind { Any, Whole, Decimal, List, Date, Time, TextLength, Custom }
    #[derive(Copy)]
    pub enum ValidationOp {
        Between, NotBetween, Equal, NotEqual, LessThan, LessThanOrEqual, GreaterThan, GreaterThanOrEqual,
    }
    #[derive(Copy)]
    pub enum ValidationAlert { Stop, Warning, Information }
    pub struct DataValidationRule {
        pub id: String,
        pub ranges: Vec<CellRange>,
        pub kind: ValidationKind,
        pub operator: Option<ValidationOp>,
        pub formula1: Option<String>,
        pub formula2: Option<String>,
        pub allow_blank: bool,
        pub show_dropdown: bool,
        pub show_input_message: bool,
        pub prompt_title: Option<String>,
        pub prompt: Option<String>,
        pub show_error_message: bool,
        pub error_style: ValidationAlert,
        pub error_title: Option<String>,
        pub error: Option<String>,
    }
    pub enum ValidationResult {
        Valid,
        Info { title: Option<String>, message: String },
        Warning { title: Option<String>, message: String },
        Stop { title: Option<String>, message: String },
    }
    /// A Warning or Information alert a committed cell edit raised, by 1-based edit index.
    pub struct ValidationNotice {
        pub index: usize,
        pub sheet: String,
        pub coord: CellCoord,
        pub result: ValidationResult,
    }
    pub enum ValidationEdit {
        Upsert { sheet_id: u32, rule: DataValidationRule },
        Delete { sheet_id: u32, id: String },
    }
}

xlsx_types! {
    pub struct LegacyComment {
        pub coord: CellCoord,
        pub author: String,
        pub text: String,
        pub visible: bool,
    }
    pub struct ThreadedComment {
        pub coord: CellCoord,
        pub id: String,
        pub parent_id: Option<String>,
        pub person_id: String,
        pub date_time: String,
        pub text: String,
        pub done: bool,
    }
    pub struct PersonEntry {
        pub id: String,
        pub display_name: String,
        pub user_id: Option<String>,
        pub provider_id: Option<String>,
    }
    pub enum CommentEdit {
        SetNote { sheet_id: u32, note: LegacyComment },
        DeleteNote { sheet_id: u32, coord: CellCoord },
        StartThread { sheet_id: u32, coord: CellCoord, person: PersonEntry, text: String, date_time: String },
        ReplyThread { sheet_id: u32, parent_id: String, person: PersonEntry, text: String, date_time: String },
        EditThread { sheet_id: u32, id: String, text: String },
        SetThreadResolved { sheet_id: u32, id: String, resolved: bool },
        DeleteThread { sheet_id: u32, id: String },
    }
    pub struct HyperlinkInfo {
        pub range: CellRange,
        pub rel_id: Option<String>,
        pub target: Option<String>,
        pub location: Option<String>,
        pub display: Option<String>,
        pub tooltip: Option<String>,
    }
    pub enum LinkEdit {
        Upsert { sheet_id: u32, link: HyperlinkInfo },
        Delete { sheet_id: u32, range: CellRange },
    }
    pub enum ProtectionEdit {
        SetSheet { sheet_id: u32, protection: SheetProtection },
        ClearSheet { sheet_id: u32 },
        SetWorkbook { protection: WorkbookProtection },
        ClearWorkbook,
    }
}

xlsx_types! {
    #[derive(Copy)]
    pub enum ChartKind { Col, Bar, Line, Area, Pie, Doughnut, Scatter }
    #[derive(Copy)]
    pub enum ChartGrouping { Clustered, Stacked, PercentStacked, Standard }
    #[derive(Copy)]
    pub enum LegendPos { Left, Right, Top, Bottom, TopRight }
    #[derive(Copy)]
    pub enum EmptyCellsMode { Gap, Zero, Span }
    /// Zero-based drawing coordinates with offsets in EMUs.
    #[derive(Copy, Default)]
    pub struct TwoCellAnchor {
        pub from_col: u32, pub from_row: u32,
        pub from_col_off: i64, pub from_row_off: i64,
        pub to_col: u32, pub to_row: u32,
        pub to_col_off: i64, pub to_row_off: i64,
    }
    /// Scatter series use categories for X and values for Y.
    #[derive(Default)]
    pub struct ChartSeries {
        pub name: Option<String>,
        pub name_formula: Option<String>,
        pub categories_formula: Option<String>,
        pub values_formula: String,
        pub categories: Vec<CellValue>,
        pub values: Vec<CellValue>,
        pub color: Option<StyleColor>,
    }
    pub struct ChartInfo {
        pub id: String,
        pub part_path: String,
        pub anchor: TwoCellAnchor,
        pub kind: ChartKind,
        pub grouping: ChartGrouping,
        pub title: Option<String>,
        pub legend: Option<LegendPos>,
        pub category_axis_title: Option<String>,
        pub value_axis_title: Option<String>,
        pub empty_cells: EmptyCellsMode,
        pub series: Vec<ChartSeries>,
        pub is_3d_unsupported: bool,
        pub unsupported_plot: Option<String>,
        pub external_source: Option<String>,
    }
    /// Top-level drawing objects that are not charts.
    #[derive(Copy, Default)]
    pub struct DrawingObjectCounts {
        pub pictures: usize,
        pub shapes: usize,
        pub connectors: usize,
        pub groups: usize,
    }
    pub enum ChartEdit {
        Add { sheet_id: u32, chart: ChartInfo },
        Update { sheet_id: u32, chart: ChartInfo },
        Move { sheet_id: u32, id: String, anchor: TwoCellAnchor },
        Delete { sheet_id: u32, id: String },
    }
    #[derive(Copy)]
    pub enum SparklineKind { Line, Column, Stacked }
    pub struct SparklineItem {
        pub coord: CellCoord,
        pub formula: String,
    }
    #[derive(Default)]
    pub struct SparklineColors {
        pub series: Option<StyleColor>,
        pub negative: Option<StyleColor>,
        pub axis: Option<StyleColor>,
        pub markers: Option<StyleColor>,
        pub first: Option<StyleColor>,
        pub last: Option<StyleColor>,
        pub high: Option<StyleColor>,
        pub low: Option<StyleColor>,
    }
    pub struct SparklineGroupInfo {
        pub id: String,
        pub kind: SparklineKind,
        pub items: Vec<SparklineItem>,
        pub colors: SparklineColors,
        pub line_weight: f64,
        pub empty_cells: EmptyCellsMode,
        pub markers: bool, pub high: bool, pub low: bool,
        pub first: bool, pub last: bool, pub negative: bool,
        pub display_axis: bool, pub display_hidden: bool, pub right_to_left: bool,
    }
    pub enum SparklineEdit {
        Upsert { sheet_id: u32, group: Box<SparklineGroupInfo> },
        Delete { sheet_id: u32, coord: CellCoord },
    }
}

xlsx_types! {
    #[derive(Copy, Default)]
    pub enum PageOrientation { #[default] Default, Portrait, Landscape }
    #[derive(Copy, Default)]
    pub enum PageOrder { #[default] DownThenOver, OverThenDown }
    /// All distances in inches.
    #[derive(Copy, Default)]
    pub struct PageMargins {
        pub left: f64, pub right: f64, pub top: f64, pub bottom: f64,
        pub header: f64, pub footer: f64,
    }
    #[derive(Default)]
    pub struct HeaderFooter {
        pub odd_header: Option<String>, pub odd_footer: Option<String>,
        pub even_header: Option<String>, pub even_footer: Option<String>,
        pub first_header: Option<String>, pub first_footer: Option<String>,
        pub different_first: bool, pub different_odd_even: bool,
    }
    #[derive(Copy)]
    pub struct ManualBreak {
        pub id: u32,
        pub min: u32,
        pub max: u32,
    }
    #[derive(Default)]
    pub struct PageSetupInfo {
        pub orientation: PageOrientation,
        pub paper_size: Option<u32>,
        pub scale: Option<u32>,
        pub fit_to_page: bool,
        pub fit_to_width: Option<u32>,
        pub fit_to_height: Option<u32>,
        pub page_order: PageOrder,
        pub horizontal_centered: bool,
        pub vertical_centered: bool,
        pub grid_lines: bool,
        pub headings: bool,
        pub margins: Option<PageMargins>,
        pub header_footer: HeaderFooter,
        pub row_breaks: Vec<ManualBreak>,
        pub col_breaks: Vec<ManualBreak>,
        pub print_area: Vec<CellRange>,
        pub repeat_rows: Option<(u32, u32)>,
        pub repeat_cols: Option<(u32, u32)>,
    }
    pub enum PageEdit {
        Set { sheet_id: u32, setup: Box<PageSetupInfo> },
        Clear { sheet_id: u32 },
    }
}

/// First saved sheet view, with one-based row and column indices.
/// Outline entries store (level, collapsed). Tab indices are zero-based.
#[derive(Debug, Clone, Default, PartialEq)]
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
    #[cfg_attr(feature = "serde", serde(default))]
    pub freeze: Option<FreezePane>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub merges: Vec<CellRange>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub col_widths: BTreeMap<u32, f64>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub row_heights: BTreeMap<u32, f64>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub row_outline: BTreeMap<u32, (u8, bool)>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub col_outline: BTreeMap<u32, (u8, bool)>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub auto_filters: Vec<AutoFilterMeta>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub sort_state: Option<SortStateMeta>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub tab_color: Option<StyleColor>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub workbook_tab_index: usize,
    /// `sheetFormatPr` defaults: row height in points, column width in characters.
    #[cfg_attr(feature = "serde", serde(default))]
    pub default_row_height: Option<f64>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub default_col_width: Option<f64>,
    /// `showGridLines` of the first sheet view; parsed sheets start from `true`.
    #[cfg_attr(feature = "serde", serde(default = "default_true"))]
    pub show_grid_lines: bool,
}

#[cfg(feature = "serde")]
fn default_true() -> bool {
    true
}

/// Saved worksheet views in tab order.
#[derive(Debug, Clone, Default, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct WorkbookViewMeta {
    /// Zero-based tab index in the first workbook view.
    pub active_tab: usize,
    pub sheets: Vec<SheetViewMeta>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub defined_names: Vec<DefinedNameInfo>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub total_tabs: usize,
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

/// Where cells go when others are inserted (`Right`, `Down`) or deleted (`Left`, `Up`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "lowercase"))]
pub enum ShiftDirection {
    Left,
    Up,
    Right,
    Down,
}

impl ShiftDirection {
    pub(crate) fn inserts(self) -> bool {
        matches!(self, Self::Right | Self::Down)
    }

    pub(crate) fn vertical(self) -> bool {
        matches!(self, Self::Up | Self::Down)
    }
}

#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[allow(clippy::large_enum_variant)] // Keep the public Format patch inline.
pub enum XlsxEdit {
    /// Change one element of any part's XML. Taking a sheet out needs [`SheetEdit::Delete`].
    RawSet(bitefoundry_opc::RawSet),
    /// Add a part and its relationship, whose id later [`XlsxEdit::RawSet`]s can write.
    AddPart(bitefoundry_opc::AddPart),
    Set {
        sheet_id: u32,
        coord: CellCoord,
        value: EditValue,
    },
    /// Writes `rows` from `start` down and right, as one edit in error and trace indices.
    SetRange {
        sheet_id: u32,
        start: CellCoord,
        rows: Vec<Vec<InputValue>>,
        /// Turns text that starts with `=` into a formula. Other text is never converted.
        #[cfg_attr(feature = "serde", serde(default))]
        parse_formulas: bool,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        style_patch: Option<StylePatch>,
    },
    Clear {
        sheet_id: u32,
        range: CellRange,
        kind: ClearKind,
    },
    Format {
        sheet_id: u32,
        range: CellRange,
        patch: StylePatch,
    },
    Rows(AxisEdit),
    Columns(AxisEdit),
    Merge(MergeEdit),
    Freeze(PaneEdit),
    Sheet(SheetEdit),
    Name(NameEdit),
    MoveRange {
        src_sheet_id: u32,
        src_range: CellRange,
        dst_sheet_id: u32,
        dst_origin: CellCoord,
    },
    /// Inserts blank cells at `address` and moves those there right or down, or deletes the cells
    /// of `address` and moves the ones after them left or up. References follow the cells.
    ShiftCells {
        sheet_id: u32,
        address: CellRange,
        direction: ShiftDirection,
    },
    Sort(SortEdit),
    Filter(FilterEdit),
    Table(TableEdit),
    ConditionalFormat(RuleEdit),
    Validation(ValidationEdit),
    Comment(CommentEdit),
    Hyperlink(LinkEdit),
    Chart(ChartEdit),
    Sparkline(SparklineEdit),
    PageSetup(PageEdit),
    Protection(ProtectionEdit),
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
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Vec::is_empty")
    )]
    pub objects: Vec<ObjectChange>,
    pub recalculated: Vec<CellChange>,
    pub calc_chain_removed: bool,
    pub deferred_recalc: bool,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Vec::is_empty")
    )]
    pub validation_alerts: Vec<ValidationNotice>,
    /// What each [`XlsxEdit::AddPart`] created, in the order of the edits, as long as no later edit
    /// deleted it again.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Vec::is_empty")
    )]
    pub added_parts: Vec<bitefoundry_opc::AddedPart>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum FormulaWriteMode {
    PreserveExisting,
    WriteNormalized(String),
}

#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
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
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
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
    /// `t="dataTable"`: a what-if table whose cached results the engine keeps.
    DataTable {
        ref_range: Option<CellRange>,
    },
}

/// Raw sheetProtection flags (true means the operation is restricted).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SheetProtection {
    pub protected: bool,
    pub select_locked_cells: bool,
    pub select_unlocked_cells: bool,
    pub format_cells: bool,
    pub format_columns: bool,
    pub format_rows: bool,
    pub insert_columns: bool,
    pub delete_columns: bool,
    pub objects: bool,
    pub scenarios: bool,
    pub insert_rows: bool,
    pub delete_rows: bool,
    pub sort: bool,
    pub auto_filter: bool,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct WorkbookProtection {
    pub lock_structure: bool,
    pub lock_windows: bool,
}

/// A cell of [`XlsxEdit::SetRange`]: a plain JSON scalar, kept as its own type.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(untagged))]
pub enum InputValue {
    /// Empties the cell.
    Null,
    Bool(bool),
    Number(f64),
    Text(String),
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
    Error(String),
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
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Vec::is_empty")
    )]
    pub validation_alerts: Vec<ValidationNotice>,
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
    ValidationFailed {
        index: usize,
        sheet: String,
        coord: String,
        style: ValidationAlert,
        title: Option<String>,
        message: String,
    },
    BatchError {
        index: usize,
        sheet: String,
        coord: String,
        message: String,
    },
    MergeDataLoss {
        index: usize,
        sheet: String,
        range: String,
        losing_coords: Vec<CellCoord>,
    },
    UnsupportedStructuralOp(String),
    InvalidQuery(String),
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
            Self::ValidationFailed { index, sheet, coord, style, title, message } => {
                write!(f, "edit {index} ({sheet}!{coord}): validation {style:?}: ")?;
                if let Some(title) = title {
                    write!(f, "{title}: ")?;
                }
                f.write_str(message)
            }
            Self::BatchError { index, sheet, coord, message } => write!(f, "edit {index} ({sheet}!{coord}): {message}"),
            Self::MergeDataLoss { index, sheet, range, losing_coords } => write!(f, "edit {index} ({sheet}!{range}): merge would discard {} cells", losing_coords.len()),
            Self::UnsupportedStructuralOp(op) => write!(f, "unsupported structural operation: {op}"),
            Self::InvalidQuery(detail) => write!(f, "invalid query: {detail}"),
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

/// What the `_traced` edit methods report beside their result, so that a caller can tell which
/// of its edits wrote the formula or rule an error comes from. It is filled on failure too.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct EditTrace {
    /// Rows and rules that moved, in edit order.
    pub events: Vec<TraceEvent>,
    /// The source of the returned error, when it is one formula cell or validation rule.
    /// `BatchError`, `ValidationFailed` and `MergeDataLoss` carry their edit index instead.
    pub failure: Option<FailureKey>,
}

/// A change to the positions of formulas or rules. `index` is the 1-based index of the edit in
/// its batch, as in [`XlsxError::BatchError`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum TraceEvent {
    /// `range` is the range actually sorted, without header and totals rows, and `row_map` gives
    /// the new row of each old row that moved.
    Sorted {
        index: usize,
        sheet_id: u32,
        range: CellRange,
        row_map: std::collections::BTreeMap<u32, u32>,
    },
    /// Validation rules that lost their whole range to a clear or a row or column deletion:
    /// ascending `N` of each `dv:N` as numbered just before the edit. Later rules move up.
    ValidationsRemoved {
        index: usize,
        sheet_id: u32,
        rules: Vec<usize>,
    },
}

/// What an [`XlsxError`] comes from.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum FailureKey {
    /// The cell holding the formula: for a spilled value, the anchor and not the cell shown in
    /// the error.
    Cell { sheet_id: u32, coord: CellCoord },
    /// A [`DataValidationRule::id`], `dv:N` or `dvx:N`, as numbered when the error occurred.
    Validation { sheet_id: u32, id: String },
}

/// An error on its way to [`EditTrace::failure`]. Untraced callers drop the key with `?`.
#[derive(Debug)]
pub(crate) struct Keyed {
    pub(crate) error: Box<XlsxError>,
    pub(crate) key: Option<Box<FailureKey>>,
}

impl Keyed {
    pub(crate) fn new(error: XlsxError, key: FailureKey) -> Self {
        Self {
            error: Box::new(error),
            key: Some(Box::new(key)),
        }
    }
}

impl From<XlsxError> for Keyed {
    fn from(error: XlsxError) -> Self {
        Self {
            error: Box::new(error),
            key: None,
        }
    }
}

impl From<Keyed> for XlsxError {
    fn from(e: Keyed) -> Self {
        *e.error
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn argb_colors_normalize() {
        assert_eq!(normalize_argb("#ff0000").unwrap(), "FFFF0000");
        assert_eq!(normalize_argb("80a0B0c0").unwrap(), "80A0B0C0");
        for bad in ["", "FFF", "GG0000", "#FF00000", "FF0000FF00", "#"] {
            assert!(normalize_argb(bad).is_err(), "{bad}");
        }
    }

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
