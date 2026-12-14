use crate::{HyperlinkInfo, LegacyComment, PersonEntry, ThreadedComment, XlsxError, XlsxWorkbook};

pub fn comments(_wb: &XlsxWorkbook, _sheet_id: u32) -> Result<Vec<LegacyComment>, XlsxError> {
    Ok(vec![])
}

pub fn threaded_comments(
    _wb: &XlsxWorkbook,
    _sheet_id: u32,
) -> Result<Vec<ThreadedComment>, XlsxError> {
    Ok(vec![])
}

pub fn persons(_wb: &XlsxWorkbook) -> Result<Vec<PersonEntry>, XlsxError> {
    Ok(vec![])
}

pub fn hyperlinks(_wb: &XlsxWorkbook, _sheet_id: u32) -> Result<Vec<HyperlinkInfo>, XlsxError> {
    Ok(vec![])
}
