use crate::reader;
use crate::types::{CellCoord, CellValue, EditValue, XlsxError};
use crate::XlsxWorkbook;
use ironcalc_base::expressions::token::Error as CalcError;
use ironcalc_base::types::{Cell, FormulaValue};
use ironcalc_base::Model;
use std::collections::BTreeMap;

/// Recalculated formula cell values keyed by `(sheet_part_path, coord)`.
pub(crate) type RecalcMap = BTreeMap<(String, CellCoord), CellValue>;

/// Applies the edit in IronCalc, evaluates, and returns every formula cell whose result differs
/// from the value cached in the sheet XML.
pub(crate) fn recalculate_after_edit(
    wb: &XlsxWorkbook,
    sheet: &str,
    coord: CellCoord,
    value: &EditValue,
) -> Result<RecalcMap, XlsxError> {
    // IronCalc only knows the 1900 date system: date results would be 1462 days off.
    if wb.info.date1904 {
        return Err(XlsxError::Date1904RecalcUnsupported);
    }
    let engine_err = |e: String| reader::xml_err(&wb.workbook_part, format!("IronCalc: {e}"));
    let src = wb.package.source_bytes();
    let workbook = ironcalc::import::load_from_xlsx_bytes(src, "workbook", "en", "UTC")
        .map_err(|e| engine_err(e.to_string()))?;
    let mut model = Model::from_workbook(workbook, "en").map_err(engine_err)?;
    let worksheets = &model.workbook.worksheets;
    let index = worksheets.iter().position(|w| w.name == sheet);
    let index = index.ok_or_else(|| XlsxError::SheetNotFound(sheet.to_string()))? as u32;
    let (row, col) = (coord.row as i32, coord.col as i32);
    match value {
        EditValue::Number(n) => model.update_cell_with_number(index, row, col, *n),
        EditValue::Text(s) => model.update_cell_with_text(index, row, col, s),
        EditValue::Bool(b) => model.update_cell_with_bool(index, row, col, *b),
        EditValue::Empty => model.workbook.worksheets[index as usize].cell_clear_contents(row, col),
        EditValue::Formula(_) => {
            return Err(XlsxError::UncomputableFormula {
                sheet: sheet.into(),
                coord: coord.to_a1(),
                detail: "set_cell accepts scalar values only".into(),
            })
        }
    }
    .map_err(engine_err)?;
    model.evaluate();

    let mut changed = RecalcMap::new();
    for info in &wb.info.sheets {
        let ws = model
            .workbook
            .worksheets
            .iter()
            .find(|w| w.name == info.name);
        let ws = ws.ok_or_else(|| XlsxError::SheetNotFound(info.name.clone()))?;
        let cells = &wb.parsed[&info.part_path].cells;
        for c in cells.iter().filter(|c| c.formula.is_some()) {
            // The internal cell, not `get_cell_value`, which turns errors into text.
            let Some(cell) = ws.cell(c.coord.row as i32, c.coord.col as i32) else {
                continue;
            };
            let (Cell::CellFormula { v, .. } | Cell::ArrayFormula { v, .. }) = &*cell else {
                continue; // the edited cell, whose formula the new value replaced
            };
            let new = excel_value(v).map_err(|detail| XlsxError::UncomputableFormula {
                sheet: info.name.clone(),
                coord: c.coord.to_a1(),
                detail,
            })?;
            if reader::cell_value(wb, &info.part_path, c)? != new {
                changed.insert((info.part_path.clone(), c.coord), new);
            }
        }
    }
    Ok(changed)
}

/// The Excel value of a formula result, or why IronCalc could not really compute it.
fn excel_value(v: &FormulaValue) -> Result<CellValue, String> {
    Ok(match v {
        FormulaValue::Number(n) => CellValue::Number(*n),
        FormulaValue::Boolean(b) => CellValue::Bool(*b),
        FormulaValue::Text(s) => CellValue::Text(s.clone()),
        // IronCalc-only codes: not Excel error values, so no cached value can be written.
        FormulaValue::Error {
            ei: ei @ (CalcError::NIMPL | CalcError::ERROR | CalcError::CIRC),
            d,
        } => return Err(format!("{ei}: {}", d.m)),
        // A function IronCalc lacks (UDF, add-in, newer Excel) is #NAME? with this message.
        FormulaValue::Error { ei, d } if d.m.starts_with("Invalid function") => {
            return Err(format!("{ei}: {}", d.m))
        }
        FormulaValue::Error { ei, .. } => CellValue::Error(ei.to_string()),
        FormulaValue::Unevaluated => return Err("not evaluated".into()),
    })
}
