//! Lossless pure-Rust ISO/IEC 29500 (`.xlsx` / `.xlsm`) reader, surgical cell editor,
//! optional `ironcalc` recalculation (`calc`), and `ratatui` virtualized grid widget (`tui`).

pub mod format;
pub mod patch;
pub mod reader;
pub mod types;

#[cfg(feature = "calc")]
pub mod calc;

#[cfg(feature = "tui")]
pub mod tui;

pub use format::format_excel_date;
pub use types::{
    col_to_letters, letters_to_col, CellChange, CellCoord, CellData, CellRange, CellValue,
    EditValue, SetCellOutcome, SheetGridData, SheetInfo, SheetTarget, WorkbookInfo, XlsxError,
};

use bitefoundry_opc::{OpcConfig, OpcPackage};
use std::path::Path;

/// An opened `.xlsx` / `.xlsm` workbook backed by a lossless [`OpcPackage`].
pub struct XlsxWorkbook {
    pub(crate) package: OpcPackage,
    pub(crate) info: WorkbookInfo,
    pub(crate) shared_strings: Vec<String>,
    pub(crate) styles: reader::StylesTable,
}

impl XlsxWorkbook {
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

    /// Returns worksheet names in workbook tab order.
    pub fn sheet_names(&self) -> Vec<&str> {
        self.info.sheets.iter().map(|s| s.name.as_str()).collect()
    }

    /// Reads all populated cells of `sheet` as a sparse grid for TUI or inspection.
    pub fn read_sheet(&self, sheet: &str) -> Result<SheetGridData, XlsxError> {
        reader::read_sheet_grid(self, sheet)
    }

    /// Reads all cells inside `target` in row-major order (empty cells omitted unless populated).
    pub fn get_range(&self, target: &SheetTarget) -> Result<Vec<CellData>, XlsxError> {
        reader::read_range(self, target)
    }

    /// Reads one cell (`CellValue::Empty` if not present in sheet XML).
    pub fn get_cell(&self, sheet: &str, coord: CellCoord) -> Result<CellData, XlsxError> {
        reader::read_cell(self, sheet, coord)
    }

    /// Edits one existing cell and returns patched `.xlsx` bytes + change summary.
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

    /// Edits one existing cell and atomically saves the patched workbook to `dst`.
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
