use crate::{ConditionalFormatRule, DataValidationRule, XlsxError, XlsxWorkbook};

pub fn conditional_formats(
    _wb: &XlsxWorkbook,
    _sheet_id: u32,
) -> Result<Vec<ConditionalFormatRule>, XlsxError> {
    Ok(vec![])
}

pub fn data_validations(
    _wb: &XlsxWorkbook,
    _sheet_id: u32,
) -> Result<Vec<DataValidationRule>, XlsxError> {
    Ok(vec![])
}
