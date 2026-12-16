//! Lossless pure-Rust ISO/IEC 29500 (`.xlsx` / `.xlsm`) reader, surgical cell editor,
//! optional `ironcalc` recalculation (`calc`), and `ratatui` virtualized grid widget (`tui`).

pub mod charts;
pub mod coords;
pub mod format;
pub mod page_setup;
pub mod patch;
pub mod reader;
pub mod review;
pub mod rules;
pub mod sort_filter;
pub mod struct_edit;
pub mod styles;
pub mod types;
pub mod xml_util;

#[cfg(feature = "calc")]
pub mod calc;

#[cfg(feature = "tui")]
pub mod tui;

pub use format::format_excel_date;
pub use patch::{AppliedBatch, BatchReplay};
use std::collections::BTreeMap;
pub use types::*;

use bitefoundry_opc::{OpcConfig, OpcPackage};
use std::path::Path;

/// An opened `.xlsx` / `.xlsm` workbook backed by a lossless [`OpcPackage`].
pub struct XlsxWorkbook {
    pub(crate) package: std::sync::Arc<OpcPackage>,
    pub(crate) info: WorkbookInfo,
    pub(crate) manual_rows: BTreeMap<u32, std::collections::BTreeSet<u32>>,
    pub(crate) active_tab: usize,
    pub(crate) shared_strings: Vec<String>,
    pub(crate) workbook_part: String,
    pub(crate) parsed: BTreeMap<String, reader::ParsedSheet>,
    pub(crate) protection: WorkbookProtection,
    pub(crate) has_importer_incompatible_layout: bool,
    pub(crate) styles: styles::StylesTable,
    pub(crate) styles_part: Option<String>,
    pub(crate) defined_names: Vec<DefinedNameInfo>,
    pub(crate) total_tabs: usize,
    pub(crate) tab_ids: std::collections::HashSet<u32>,
}

impl XlsxWorkbook {
    /// Creates an empty workbook containing Sheet1.
    pub fn create_blank() -> Result<Self, XlsxError> {
        reader::load_workbook(reader::create_blank_package()?)
    }

    /// Original ZIP bytes, including any protected content, unchanged by
    /// [`Self::apply_in_memory`] and [`Self::apply_part_delta`]; use [`Self::to_zip_bytes`] for
    /// the edited working copy.
    pub fn source_bytes(&self) -> &[u8] {
        self.package.source_bytes()
    }

    /// Whether edits were applied in memory since the package was opened.
    pub fn has_overlay(&self) -> bool {
        self.package.has_overlay()
    }

    /// The working copy as package bytes: [`Self::source_bytes`] when nothing was applied in
    /// memory, otherwise the edited package, which is refused while it is digitally signed.
    pub fn to_zip_bytes(&self) -> Result<Vec<u8>, XlsxError> {
        Ok(self.package.to_zip_bytes()?)
    }

    /// An independent working copy of the same package view, keeping manually hidden rows.
    pub fn duplicate(&self) -> Result<Self, XlsxError> {
        let mut copy = reader::load_workbook(self.package.as_ref().clone())?;
        copy.manual_rows.clone_from(&self.manual_rows);
        Ok(copy)
    }

    /// The workbook `saved_bytes` (this working copy as written) opens to, with this workbook's
    /// OPC limits and manually hidden rows. Prepare it before writing so the swap after a
    /// successful write cannot fail.
    pub fn reopen_saved(&self, saved_bytes: Vec<u8>) -> Result<Self, XlsxError> {
        let mut fresh = Self::from_bytes(saved_bytes, self.package.config())?;
        fresh.manual_rows.clone_from(&self.manual_rows);
        Ok(fresh)
    }

    pub fn conditional_formats(
        &self,
        sheet_id: u32,
    ) -> Result<Vec<ConditionalFormatRule>, XlsxError> {
        rules::conditional_formats(self, sheet_id)
    }

    pub fn data_validations(&self, sheet_id: u32) -> Result<Vec<DataValidationRule>, XlsxError> {
        rules::data_validations(self, sheet_id)
    }

    pub fn evaluate_conditional_formats(
        &self,
        sheet_id: u32,
    ) -> Result<BTreeMap<CellCoord, rules::EvaluatedCf>, XlsxError> {
        rules::evaluate_conditional_formats(self, sheet_id)
    }

    pub fn validate_cell_value(
        &self,
        sheet_id: u32,
        coord: CellCoord,
        candidate: &CellValue,
        overrides: &[(u32, CellCoord, EditValue)],
    ) -> Result<ValidationResult, XlsxError> {
        rules::validate_cell_value(self, sheet_id, coord, candidate, overrides)
    }

    pub fn resolve_list_options(
        &self,
        sheet_id: u32,
        rule: &DataValidationRule,
    ) -> Result<Vec<String>, XlsxError> {
        rules::resolve_list_options(self, sheet_id, rule)
    }

    pub fn chart_display(
        &self,
        sheet_id: u32,
        id: &str,
    ) -> Result<charts::ChartDisplay, XlsxError> {
        charts::chart_display(self, sheet_id, id)
    }

    pub fn sparkline_axes(
        &self,
        sheet_id: u32,
        id: &str,
    ) -> Result<charts::SparklineAxes, XlsxError> {
        charts::sparkline_axes(self, sheet_id, id)
    }

    pub fn comments(&self, sheet_id: u32) -> Result<Vec<LegacyComment>, XlsxError> {
        review::comments(self, sheet_id)
    }

    pub fn threaded_comments(&self, sheet_id: u32) -> Result<Vec<ThreadedComment>, XlsxError> {
        review::threaded_comments(self, sheet_id)
    }

    pub fn persons(&self) -> Result<Vec<PersonEntry>, XlsxError> {
        review::persons(self)
    }

    pub fn hyperlinks(&self, sheet_id: u32) -> Result<Vec<HyperlinkInfo>, XlsxError> {
        review::hyperlinks(self, sheet_id)
    }

    pub fn charts(&self, sheet_id: u32) -> Result<Vec<ChartInfo>, XlsxError> {
        charts::charts(self, sheet_id)
    }

    pub fn sparklines(&self, sheet_id: u32) -> Result<Vec<SparklineGroupInfo>, XlsxError> {
        charts::sparklines(self, sheet_id)
    }

    pub fn page_setup(&self, sheet_id: u32) -> Result<PageSetupInfo, XlsxError> {
        page_setup::page_setup(self, sheet_id)
    }

    pub fn workbook_protection(&self) -> WorkbookProtection {
        self.protection
    }

    pub fn sheet_protection(&self, sheet: &str) -> Result<SheetProtection, XlsxError> {
        let (info, _) = reader::sheet_cells(self, sheet)?;
        Ok(self.parsed[&info.part_path].protection)
    }

    /// Whether sheet protection currently restricts edits at this address.
    pub fn is_cell_locked(&self, sheet: &str, coord: CellCoord) -> Result<bool, XlsxError> {
        let cell = self.get_cell(sheet, coord)?;
        Ok(self.sheet_protection(sheet)?.protected && self.styles.locked(cell.style_index))
    }

    pub fn has_importer_incompatible_layout(&self) -> bool {
        self.has_importer_incompatible_layout || self.styles_part.as_deref() != Some(reader::STYLES)
    }

    pub(crate) fn read_sheet_internal(&self, sheet: &str) -> Result<SheetGridData, XlsxError> {
        reader::read_sheet_internal(self, sheet)
    }

    /// Opens a workbook at `path` with [`OpcConfig::default`].
    pub fn open(path: impl AsRef<Path>) -> Result<Self, XlsxError> {
        Self::open_with_config(path, OpcConfig::default())
    }

    /// Opens a workbook at `path` with explicit OPC limits.
    pub fn open_with_config(path: impl AsRef<Path>, cfg: OpcConfig) -> Result<Self, XlsxError> {
        let package = OpcPackage::open_with_config(path, cfg)?;
        reader::load_workbook(package)
    }

    /// Opens a workbook from in-memory bytes.
    pub fn from_bytes(bytes: Vec<u8>, cfg: OpcConfig) -> Result<Self, XlsxError> {
        let package = OpcPackage::from_bytes(bytes, cfg)?;
        reader::load_workbook(package)
    }

    /// Returns workbook metadata (sheets, date1904 flag, signature flag, shared string count).
    pub fn info(&self) -> &WorkbookInfo {
        &self.info
    }

    /// Returns a snapshot of the saved view and visibility settings.
    pub fn view_meta(&self) -> WorkbookViewMeta {
        WorkbookViewMeta {
            active_tab: self.active_tab,
            defined_names: self.defined_names.clone(),
            total_tabs: self.total_tabs,
            sheets: self
                .info
                .sheets
                .iter()
                .map(|s| self.parsed[&s.part_path].view.clone())
                .collect(),
        }
    }

    /// Returns (anchor, saved range, is dynamic) for each array formula.
    /// An omitted reference covers only the anchor.
    pub fn array_ranges(&self, sheet_id: u32) -> Vec<(CellCoord, CellRange, bool)> {
        let Some(sheet) = self.info.sheets.iter().find(|s| s.sheet_id == sheet_id) else {
            return Vec::new();
        };
        self.parsed[&sheet.part_path]
            .cells
            .iter()
            .filter_map(|c| {
                let (range, dynamic) = match c.formula_kind? {
                    FormulaKind::ArrayCse { ref_range } => (ref_range, false),
                    FormulaKind::DynamicArray { ref_range, .. } => (ref_range, true),
                    _ => return None,
                };
                Some((
                    c.coord,
                    range.unwrap_or(CellRange::single(c.coord)),
                    dynamic,
                ))
            })
            .collect()
    }

    /// Returns worksheet names in workbook tab order.
    pub fn sheet_names(&self) -> Vec<&str> {
        self.info.sheets.iter().map(|s| s.name.as_str()).collect()
    }

    /// Reads all populated cells of `sheet` as a sparse grid for TUI or inspection.
    pub fn read_sheet(&self, sheet: &str) -> Result<SheetGridData, XlsxError> {
        let mut grid = self.read_sheet_internal(sheet)?;
        grid.cells.values_mut().for_each(mask_formula);
        Ok(grid)
    }

    /// Reads all cells inside `target` in row-major order (empty cells omitted unless populated).
    pub fn get_range(&self, target: &SheetTarget) -> Result<Vec<CellData>, XlsxError> {
        let mut cells = reader::read_range(self, target)?;
        cells.iter_mut().for_each(mask_formula);
        Ok(cells)
    }

    /// Reads one cell (`CellValue::Empty` if not present in sheet XML).
    pub fn get_cell(&self, sheet: &str, coord: CellCoord) -> Result<CellData, XlsxError> {
        let mut cell = reader::read_cell(self, sheet, coord)?;
        mask_formula(&mut cell);
        Ok(cell)
    }

    /// Edits or inserts a cell and returns patched `.xlsx` bytes + change summary.
    ///
    /// When the `calc` feature is enabled, recalculates dependent formulas via `ironcalc`
    /// and updates downstream cached values + removes stale `calcChain.xml` surgically.
    pub fn set_cell_bytes(
        &self,
        sheet: &str,
        coord: CellCoord,
        value: EditValue,
    ) -> Result<(Vec<u8>, SetCellOutcome), XlsxError> {
        patch::set_cell_bytes(self, sheet, coord, value)
    }

    /// Edits or inserts a cell and atomically saves the patched workbook to `dst`.
    pub fn set_cell_save(
        &self,
        dst: impl AsRef<Path>,
        sheet: &str,
        coord: CellCoord,
        value: EditValue,
    ) -> Result<SetCellOutcome, XlsxError> {
        patch::set_cell_save(self, dst, sheet, coord, value)
    }
}

fn mask_formula(cell: &mut CellData) {
    if cell.formula_hidden {
        cell.formula = None;
    }
}
