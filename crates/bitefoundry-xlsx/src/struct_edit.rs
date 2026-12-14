use crate::{XlsxError, XlsxWorkbook};

impl XlsxWorkbook {
    /// Return an unused sheet ID, accounting for non-worksheet tabs.
    pub fn next_sheet_id(&self) -> u32 {
        let max = self.tab_ids.iter().copied().max().unwrap_or(0);
        max.checked_add(1)
            .unwrap_or_else(|| (1..).find(|i| !self.tab_ids.contains(i)).unwrap())
    }
}

pub(crate) fn unsupported() -> XlsxError {
    XlsxError::UnsupportedStructuralOp("only Set and Clear are supported in cell batches".into())
}
