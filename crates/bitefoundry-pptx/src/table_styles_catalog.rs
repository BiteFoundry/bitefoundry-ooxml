//! Office's built-in table styles, by style GUID.
use crate::tables::CellStyle;
use std::collections::BTreeMap;

/// Style parts (wholeTbl, firstRow, band1H, ...) as in [crate::tables::TableStyleSet::styles].
pub type TableStyleDef = BTreeMap<String, CellStyle>;

/// None for a style the catalog does not have.
pub fn builtin_table_style(_id: &str) -> Option<TableStyleDef> {
    None
}
