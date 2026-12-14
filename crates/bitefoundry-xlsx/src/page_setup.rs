use crate::{PageSetupInfo, XlsxError, XlsxWorkbook};

pub fn page_setup(_wb: &XlsxWorkbook, _sheet_id: u32) -> Result<PageSetupInfo, XlsxError> {
    Err(crate::struct_edit::unsupported())
}
