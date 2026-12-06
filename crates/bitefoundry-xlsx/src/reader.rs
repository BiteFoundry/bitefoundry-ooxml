use crate::format::format_cell_display;
use crate::types::{
    CellCoord, CellData, CellValue, SheetGridData, SheetInfo, SheetTarget, WorkbookInfo, XlsxError,
};
use crate::XlsxWorkbook;
use bitefoundry_opc::{parse_relationships, rels_path_for, resolve_rel_target, OpcPackage};
use quick_xml::escape::unescape;
use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, XmlVersion};
use std::collections::BTreeMap;
use std::ops::Range;

pub(crate) const WORKBOOK: &str = "xl/workbook.xml";
const SHARED_STRINGS: &str = "xl/sharedStrings.xml";
const STYLES: &str = "xl/styles.xml";

#[derive(Debug, Default, Clone)]
pub(crate) struct StylesTable {
    pub(crate) custom_num_fmts: BTreeMap<u32, String>,
    pub(crate) cell_xf_num_fmt_ids: Vec<u32>,
}

impl StylesTable {
    /// Number format code of cell style `s` (a `<c>` without `s` uses style 0).
    fn num_fmt(&self, s: Option<u32>) -> Option<String> {
        let id = *self.cell_xf_num_fmt_ids.get(s.unwrap_or(0) as usize)?;
        let custom = self.custom_num_fmts.get(&id).cloned();
        custom.or_else(|| builtin_num_fmt(id).map(str::to_string))
    }
}

/// One `<c>` element of a worksheet, with byte offsets into the part's XML.
pub(crate) struct RawCell {
    pub(crate) coord: CellCoord,
    pub(crate) t: Option<String>,
    pub(crate) s: Option<u32>,
    pub(crate) formula: Option<String>,
    pub(crate) v: Option<String>,
    pub(crate) inline: Option<String>,
    /// The whole element; `tag_end` ends its start tag; `f_span` is its `<f>` element.
    pub(crate) span: Range<usize>,
    pub(crate) tag_end: usize,
    pub(crate) f_span: Option<Range<usize>>,
}

pub(crate) fn load_workbook(package: OpcPackage) -> Result<XlsxWorkbook, XlsxError> {
    let rels_part = rels_path_for(WORKBOOK);
    let rels = parse_relationships(&rels_part, &package.read_part(&rels_part)?)?;
    let xml = package.read_part_xml_utf8(WORKBOOK)?;
    let mut rd = Reader::from_str(&xml);
    let (mut date1904, mut sheets) = (false, Vec::new());
    loop {
        let e = match rd.read_event().map_err(|e| xml_err(WORKBOOK, e))? {
            Event::Start(e) | Event::Empty(e) => e,
            Event::Eof => break,
            _ => continue,
        };
        match e.local_name().as_ref() {
            // `x15:workbookPr` in `<extLst>` has the same local name but no `date1904`.
            "workbookPr" => {
                if let Some(v) = attr(WORKBOOK, &e, "date1904")? {
                    date1904 = v == "1" || v == "true";
                }
            }
            "sheet" => {
                let id = attr(WORKBOOK, &e, "id")?.unwrap_or_default();
                let rel = rels.iter().find(|r| r.id == id).ok_or_else(|| {
                    xml_err(WORKBOOK, format!("<sheet> relationship {id:?} not found"))
                })?;
                // IronCalc loads worksheets only (chartsheets are skipped), and so do we.
                if !rel.rel_type.ends_with("/worksheet") {
                    continue;
                }
                let part_path = resolve_rel_target(WORKBOOK, &rel.target)?;
                let cells = parse_cells(&part_path, &package.read_part_xml_utf8(&part_path)?)?;
                sheets.push(SheetInfo {
                    name: attr(WORKBOOK, &e, "name")?.unwrap_or_default(),
                    sheet_id: attr(WORKBOOK, &e, "sheetId")?.map_or(0, |s| s.parse().unwrap_or(0)),
                    part_path,
                    max_row: cells.iter().map(|c| c.coord.row).max().unwrap_or(0),
                    max_col: cells.iter().map(|c| c.coord.col).max().unwrap_or(0),
                    cell_count: cells.len(),
                    formula_count: cells.iter().filter(|c| c.formula.is_some()).count(),
                });
            }
            _ => {}
        }
    }
    let shared_strings = match package.has_part(SHARED_STRINGS) {
        true => parse_shared_strings(&package.read_part_xml_utf8(SHARED_STRINGS)?)?,
        false => Vec::new(),
    };
    let styles = match package.has_part(STYLES) {
        true => parse_styles(&package.read_part_xml_utf8(STYLES)?)?,
        false => StylesTable::default(),
    };
    let info = WorkbookInfo {
        date1904,
        sheets,
        shared_string_count: shared_strings.len(),
        digitally_signed: package.is_digitally_signed()?.is_some(),
    };
    Ok(XlsxWorkbook {
        package,
        info,
        shared_strings,
        styles,
    })
}

pub(crate) fn read_sheet_grid(wb: &XlsxWorkbook, sheet: &str) -> Result<SheetGridData, XlsxError> {
    let (info, cells) = sheet_cells(wb, sheet)?;
    let cells = cells
        .iter()
        .map(|c| {
            Ok((
                (c.coord.row, c.coord.col),
                cell_data(wb, &info.part_path, c)?,
            ))
        })
        .collect::<Result<_, XlsxError>>()?;
    Ok(SheetGridData {
        name: info.name.clone(),
        max_row: info.max_row,
        max_col: info.max_col,
        cells,
    })
}

pub(crate) fn read_range(
    wb: &XlsxWorkbook,
    target: &SheetTarget,
) -> Result<Vec<CellData>, XlsxError> {
    let (info, cells) = sheet_cells(wb, &target.sheet)?;
    let (a, b) = (target.range.start, target.range.end);
    cells
        .iter()
        .filter(|c| {
            (a.row..=b.row).contains(&c.coord.row) && (a.col..=b.col).contains(&c.coord.col)
        })
        .map(|c| cell_data(wb, &info.part_path, c))
        .collect()
}

pub(crate) fn read_cell(
    wb: &XlsxWorkbook,
    sheet: &str,
    coord: CellCoord,
) -> Result<CellData, XlsxError> {
    let (info, cells) = sheet_cells(wb, sheet)?;
    match cells.iter().find(|c| c.coord == coord) {
        Some(c) => cell_data(wb, &info.part_path, c),
        None => Ok(CellData {
            coord,
            value: CellValue::Empty,
            display: String::new(),
            formula: None,
            style_index: None,
            num_fmt: None,
        }),
    }
}

/// The sheet's info and its parsed `<c>` elements.
pub(crate) fn sheet_cells<'a>(
    wb: &'a XlsxWorkbook,
    sheet: &str,
) -> Result<(&'a SheetInfo, Vec<RawCell>), XlsxError> {
    let info = wb.info.sheets.iter().find(|s| s.name == sheet);
    let info = info.ok_or_else(|| XlsxError::SheetNotFound(sheet.to_string()))?;
    let xml = wb.package.read_part_xml_utf8(&info.part_path)?;
    Ok((info, parse_cells(&info.part_path, &xml)?))
}

/// The value a `<c>` stores, resolving `t="s"` through the shared string table.
pub(crate) fn cell_value(
    wb: &XlsxWorkbook,
    part: &str,
    c: &RawCell,
) -> Result<CellValue, XlsxError> {
    Ok(match (c.t.as_deref(), c.v.clone()) {
        (Some("inlineStr"), _) => CellValue::Text(c.inline.clone().unwrap_or_default()),
        (_, None) => CellValue::Empty,
        (Some("s"), Some(v)) => {
            let s = v
                .trim()
                .parse::<usize>()
                .ok()
                .and_then(|i| wb.shared_strings.get(i));
            let missing = || xml_err(part, format!("{}: no shared string {v:?}", c.coord));
            CellValue::Text(s.ok_or_else(missing)?.clone())
        }
        (Some("str"), Some(v)) => CellValue::Text(v),
        (Some("b"), Some(v)) => CellValue::Bool(v == "1" || v.eq_ignore_ascii_case("true")),
        (Some("e"), Some(v)) => CellValue::Error(v),
        (_, Some(v)) => v
            .trim()
            .parse()
            .map_or(CellValue::Text(v), CellValue::Number),
    })
}

fn cell_data(wb: &XlsxWorkbook, part: &str, c: &RawCell) -> Result<CellData, XlsxError> {
    let value = cell_value(wb, part, c)?;
    let num_fmt = wb.styles.num_fmt(c.s);
    Ok(CellData {
        coord: c.coord,
        display: format_cell_display(&value, num_fmt.as_deref(), wb.info.date1904),
        value,
        formula: c.formula.clone(),
        style_index: c.s,
        num_fmt,
    })
}

/// Every `<c>` of a worksheet part, in document order.
pub(crate) fn parse_cells(part: &str, xml: &str) -> Result<Vec<RawCell>, XlsxError> {
    let err = |e: quick_xml::Error| xml_err(part, e);
    let mut rd = Reader::from_str(xml);
    let mut cells = Vec::new();
    loop {
        let start = rd.buffer_position() as usize;
        let (tag, empty) = match rd.read_event().map_err(err)? {
            Event::Start(e) if e.local_name().as_ref() == "c" => (e, false),
            Event::Empty(e) if e.local_name().as_ref() == "c" => (e, true),
            Event::Eof => return Ok(cells),
            _ => continue,
        };
        let r = attr(part, &tag, "r")?.unwrap_or_default();
        let coord = CellCoord::from_a1(&r)
            .ok_or_else(|| xml_err(part, format!("<c> with bad reference {r:?}")))?;
        let tag_end = rd.buffer_position() as usize;
        let mut cell = RawCell {
            coord,
            t: attr(part, &tag, "t")?,
            s: attr(part, &tag, "s")?.and_then(|s| s.parse().ok()),
            formula: None,
            v: None,
            inline: None,
            span: start..tag_end,
            tag_end,
            f_span: None,
        };
        if !empty {
            loop {
                let p = rd.buffer_position() as usize;
                match rd.read_event().map_err(err)? {
                    Event::Start(e) if e.local_name().as_ref() == "f" => {
                        let span = rd.read_to_end(e.name()).map_err(err)?;
                        cell.formula = Some(text(part, xml, span)?);
                        cell.f_span = Some(p..rd.buffer_position() as usize);
                    }
                    Event::Empty(e) if e.local_name().as_ref() == "f" => {
                        cell.formula = Some(String::new());
                        cell.f_span = Some(p..rd.buffer_position() as usize);
                    }
                    Event::Start(e) if e.local_name().as_ref() == "v" => {
                        let span = rd.read_to_end(e.name()).map_err(err)?;
                        cell.v = Some(text(part, xml, span)?);
                    }
                    Event::Start(e) if e.local_name().as_ref() == "is" => {
                        cell.inline = Some(rich_text(part, xml, &mut rd)?);
                    }
                    Event::End(e) if e.local_name().as_ref() == "c" => break,
                    Event::Eof => return Err(xml_err(part, format!("{coord}: unterminated <c>"))),
                    _ => {}
                }
            }
            cell.span.end = rd.buffer_position() as usize;
        }
        cells.push(cell);
    }
}

/// Text of an `<si>` / `<is>` whose start tag was just read: `<t>` plus every rich-text
/// run's `<r><t>`, without phonetic `<rPh>` runs.
fn rich_text(part: &str, xml: &str, rd: &mut Reader<&[u8]>) -> Result<String, XlsxError> {
    let err = |e: quick_xml::Error| xml_err(part, e);
    let mut out = String::new();
    loop {
        match rd.read_event().map_err(err)? {
            Event::Start(e) if e.local_name().as_ref() == "t" => {
                out.push_str(&text(part, xml, rd.read_to_end(e.name()).map_err(err)?)?);
            }
            Event::Start(e) if e.local_name().as_ref() == "rPh" => {
                rd.read_to_end(e.name()).map_err(err)?;
            }
            Event::End(e) if matches!(e.local_name().as_ref(), "si" | "is") => return Ok(out),
            Event::Eof => return Err(xml_err(part, "unterminated rich text")),
            _ => {}
        }
    }
}

fn parse_shared_strings(xml: &str) -> Result<Vec<String>, XlsxError> {
    let mut rd = Reader::from_str(xml);
    let mut out = Vec::new();
    loop {
        match rd.read_event().map_err(|e| xml_err(SHARED_STRINGS, e))? {
            Event::Start(e) if e.local_name().as_ref() == "si" => {
                out.push(rich_text(SHARED_STRINGS, xml, &mut rd)?);
            }
            Event::Empty(e) if e.local_name().as_ref() == "si" => out.push(String::new()),
            Event::Eof => return Ok(out),
            _ => {}
        }
    }
}

/// `<numFmts>` custom codes and the `numFmtId` of every `<cellXfs>` entry.
fn parse_styles(xml: &str) -> Result<StylesTable, XlsxError> {
    let mut rd = Reader::from_str(xml);
    let (mut table, mut section) = (StylesTable::default(), "");
    loop {
        let (e, is_start) = match rd.read_event().map_err(|e| xml_err(STYLES, e))? {
            Event::Start(e) => (e, true),
            Event::Empty(e) => (e, false),
            Event::End(e) if matches!(e.local_name().as_ref(), "numFmts" | "cellXfs") => {
                section = "";
                continue;
            }
            Event::Eof => return Ok(table),
            _ => continue,
        };
        let num_fmt_id = || -> Result<Option<u32>, XlsxError> {
            Ok(attr(STYLES, &e, "numFmtId")?.and_then(|id| id.parse().ok()))
        };
        match (section, e.local_name().as_ref()) {
            (_, "numFmts") if is_start => section = "numFmts",
            (_, "cellXfs") if is_start => section = "cellXfs",
            ("numFmts", "numFmt") => {
                if let (Some(id), Some(code)) = (num_fmt_id()?, attr(STYLES, &e, "formatCode")?) {
                    table.custom_num_fmts.insert(id, code);
                }
            }
            ("cellXfs", "xf") => table.cell_xf_num_fmt_ids.push(num_fmt_id()?.unwrap_or(0)),
            _ => {}
        }
    }
}

/// ECMA-376 Part 1 §18.8.30 built-in formats. Locale-specific ids: 27–36 are East Asian
/// dates/times; the currency ids 5–8 and 41–44 are given without a currency symbol.
fn builtin_num_fmt(id: u32) -> Option<&'static str> {
    Some(match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 | 5 | 6 | 41 | 42 => "#,##0",
        4 | 7 | 8 | 43 | 44 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 | 32 => "h:mm",
        21 | 33 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        27..=31 | 34..=36 => "yyyy-mm-dd",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}

/// Unescaped text of the element content at `span`.
fn text(part: &str, xml: &str, span: quick_xml::reader::Span) -> Result<String, XlsxError> {
    let raw = &xml[span.start as usize..span.end as usize];
    Ok(unescape(raw).map_err(|e| xml_err(part, e))?.into_owned())
}

/// Value of the attribute whose local name is `local` (so `r:id` matches `"id"`).
fn attr(part: &str, e: &BytesStart, local: &str) -> Result<Option<String>, XlsxError> {
    for a in e.attributes() {
        let a = a.map_err(|err| xml_err(part, err))?;
        if a.key.local_name().as_ref() == local {
            let value = a.normalized_value(XmlVersion::Implicit1_0);
            return Ok(Some(value.map_err(|err| xml_err(part, err))?.into_owned()));
        }
    }
    Ok(None)
}

pub(crate) fn xml_err(part: &str, message: impl std::fmt::Display) -> XlsxError {
    XlsxError::Xml {
        part: part.to_string(),
        message: message.to_string(),
    }
}
