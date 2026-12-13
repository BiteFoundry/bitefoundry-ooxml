use crate::reader::{self, RawCell};
use crate::types::{CellChange, CellCoord, CellValue, EditValue, SetCellOutcome, XlsxError};
use crate::XlsxWorkbook;
use bitefoundry_opc::{
    parse_relationships, rels_path_for, remove_content_type_override,
    remove_relationship_by_target, xml_escape_text, PackagePatch,
};
use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader;
use std::collections::BTreeMap;
use std::path::Path;

const CALC_CHAIN: &str = "xl/calcChain.xml";
const CONTENT_TYPES: &str = "[Content_Types].xml";

pub(crate) fn set_cell_bytes(
    wb: &XlsxWorkbook,
    sheet: &str,
    coord: CellCoord,
    value: EditValue,
) -> Result<(Vec<u8>, SetCellOutcome), XlsxError> {
    let (patch, outcome) = build_patch(wb, sheet, coord, value)?;
    Ok((wb.package.save_patched_to_bytes(&patch)?, outcome))
}

pub(crate) fn set_cell_save(
    wb: &XlsxWorkbook,
    dst: impl AsRef<Path>,
    sheet: &str,
    coord: CellCoord,
    value: EditValue,
) -> Result<SetCellOutcome, XlsxError> {
    let (patch, outcome) = build_patch(wb, sheet, coord, value)?;
    wb.package.save_patched(dst, &patch)?;
    Ok(outcome)
}

/// Rewrites only the edited `<c>` and the formula cells whose result changed; drops the stale
/// `calcChain.xml`. Every other part, and every byte outside those `<c>` spans, is kept.
fn build_patch(
    wb: &XlsxWorkbook,
    sheet: &str,
    coord: CellCoord,
    value: EditValue,
) -> Result<(PackagePatch, SetCellOutcome), XlsxError> {
    let (info, cells) = reader::sheet_cells(wb, sheet)?;
    let target = cells.iter().find(|c| c.coord == coord);
    let target = target.ok_or_else(|| XlsxError::CellNotFound {
        sheet: sheet.to_string(),
        coord: coord.to_a1(),
    })?;
    let before = reader::cell_value(wb, &info.part_path, target)?;
    #[cfg(feature = "calc")]
    let recalc = crate::calc::recalculate_after_edit(wb, sheet, coord, &value)?;
    #[cfg(not(feature = "calc"))]
    let recalc = BTreeMap::<(String, CellCoord), CellValue>::new();
    let after = match value {
        EditValue::Number(n) => CellValue::Number(n),
        EditValue::Text(s) => CellValue::Text(s),
        EditValue::Bool(b) => CellValue::Bool(b),
        EditValue::Empty => CellValue::Empty,
        EditValue::Formula(_) => {
            return Err(XlsxError::UncomputableFormula {
                sheet: sheet.into(),
                coord: coord.to_a1(),
                detail: "set_cell accepts scalar values only".into(),
            })
        }
    };

    // part -> coord -> (new value, is the edited cell)
    let mut writes: BTreeMap<&str, BTreeMap<CellCoord, (&CellValue, bool)>> = BTreeMap::new();
    let edited_part = info.part_path.as_str();
    writes
        .entry(edited_part)
        .or_default()
        .insert(coord, (&after, true));
    for ((part, c), v) in &recalc {
        writes
            .entry(part.as_str())
            .or_default()
            .insert(*c, (v, false));
    }
    let mut patch = PackagePatch::default();
    let mut recalculated = Vec::new();
    for (part, edits) in writes {
        let name = wb
            .info
            .sheets
            .iter()
            .find(|s| s.part_path == part)
            .map(|s| &s.name);
        let xml = wb.package.read_part_xml_utf8(part)?;
        let (mut out, mut copied) = (String::with_capacity(xml.len() + 64), 0);
        for c in &wb.parsed[part].cells {
            let Some(&(value, edited)) = edits.get(&c.coord) else {
                continue;
            };
            out.push_str(&xml[copied..c.span.start]);
            out.push_str(&rewrite_cell(part, &xml, c, value, !edited)?);
            copied = c.span.end;
            if !edited {
                recalculated.push(CellChange {
                    sheet: name.cloned().unwrap_or_default(),
                    coord: c.coord,
                    before: reader::cell_value(wb, part, c)?,
                    after: value.clone(),
                });
            }
        }
        out.push_str(&xml[copied..]);
        patch.replace(part, out);
    }

    // calcChain lists formula cells; once values or formulas change Excel rebuilds it.
    let calc_chain_removed =
        wb.package.has_part(CALC_CHAIN) && wb.info.sheets.iter().any(|s| s.formula_count > 0);
    if calc_chain_removed {
        patch.remove(CALC_CHAIN);
        let rels_part = rels_path_for(&wb.workbook_part);
        let rels_xml = wb.package.read_part(&rels_part)?;
        let rels = parse_relationships(&rels_part, &rels_xml)?;
        if let Some(rel) = rels.iter().find(|r| r.rel_type.ends_with("/calcChain")) {
            if let Some(new) = remove_relationship_by_target(&rels_xml, &rel.target)? {
                patch.replace(rels_part, new);
            }
        }
        let content_types = wb.package.read_part(CONTENT_TYPES)?;
        if let Some(new) = remove_content_type_override(&content_types, CALC_CHAIN)? {
            patch.replace(CONTENT_TYPES, new);
        }
    }
    let edited = CellChange {
        sheet: info.name.clone(),
        coord,
        before,
        after,
    };
    let outcome = SetCellOutcome {
        edited,
        recalculated,
        calc_chain_removed,
    };
    Ok((patch, outcome))
}

/// The `<c>` rebuilt with its original attributes (`r`, `s`, unknown ones) and the `t` that
/// matches `value`. `keep_formula` keeps the original `<f>` bytes; otherwise the value
/// replaces the formula, as typing into Excel does.
fn rewrite_cell(
    part: &str,
    xml: &str,
    c: &RawCell,
    value: &CellValue,
    keep_formula: bool,
) -> Result<String, XlsxError> {
    let f = match (&c.f_span, keep_formula) {
        (Some(span), true) => &xml[span.clone()],
        _ => "",
    };
    let (t, body) = match value {
        CellValue::Number(n) => (None, format!("<v>{n}</v>")),
        // Inline text leaves the shared string (and every cell sharing it) untouched.
        CellValue::Text(s) if f.is_empty() => (
            Some("inlineStr"),
            format!(
                "<is><t xml:space=\"preserve\">{}</t></is>",
                xml_escape_text(&crate::xml_util::escape_xstring(s))
            ),
        ),
        CellValue::Text(s) => (Some("str"), format!("<v>{}</v>", xml_escape_text(s))),
        CellValue::Bool(b) => (Some("b"), format!("<v>{}</v>", u8::from(*b))),
        CellValue::Error(e) => (Some("e"), format!("<v>{}</v>", xml_escape_text(e))),
        CellValue::Empty => (None, String::new()),
    };
    let tag = match Reader::from_str(&xml[c.span.start..c.tag_end]).read_event() {
        Ok(Event::Start(e) | Event::Empty(e)) => e,
        other => return Err(reader::xml_err(part, format!("{}: {other:?}", c.coord))),
    };
    let name = tag.name();
    let mut new = BytesStart::new(name.as_ref());
    new.extend_attributes(
        tag.attributes()
            .filter_map(Result::ok)
            .filter(|a| a.key.as_ref() != "t"),
    );
    if let Some(t) = t {
        new.push_attribute(("t", t));
    }
    Ok(format!("<{}>{f}{body}</{}>", &*new, name.as_ref()))
}
