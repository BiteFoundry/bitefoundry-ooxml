use crate::{ChartInfo, SparklineGroupInfo, XlsxError, XlsxWorkbook};

pub fn charts(_wb: &XlsxWorkbook, _sheet_id: u32) -> Result<Vec<ChartInfo>, XlsxError> {
    Ok(vec![])
}

pub fn sparklines(
    _wb: &XlsxWorkbook,
    _sheet_id: u32,
) -> Result<Vec<SparklineGroupInfo>, XlsxError> {
    Ok(vec![])
}
