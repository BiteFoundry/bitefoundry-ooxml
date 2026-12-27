//! Whole-batch behaviour of `set_range`, tables, queries, and the results that sorts and filters
//! read, on the engine, in deferred batches and in builds without an engine.
use crate::*;
use bitefoundry_opc::{OpcConfig, OpcPackage};
use std::fmt::Write as _;

const CALC: bool = cfg!(feature = "calc");

mod keys;
mod shifts;
mod spans;
mod spills;
mod tables;

/// One worksheet. A cell is `(address[@style], content)` with these contents: `5`, `'text`,
/// `=FORMULA|cached value`, or `{A2:B3}=FORMULA|cached value` for a dynamic array. A cached
/// value is a number, `#ERROR!`, `'text`, or `~text` for an inline string.
#[derive(Default)]
struct Sheet<'a> {
    cells: &'a [(&'a str, &'a str)],
    /// Elements after `sheetData`.
    tail: &'a str,
    hidden: &'a [u32],
    tables: &'a [&'a str],
    links: &'a str,
}

fn at(a1: &str) -> CellCoord {
    CellCoord::from_a1(a1).unwrap()
}

fn area(a1: &str) -> CellRange {
    CellRange::parse(a1).unwrap()
}

fn cell_xml(address: &str, content: &str) -> String {
    let (a1, style) = address.split_once('@').unwrap_or((address, "0"));
    let (range, content) = match content.strip_prefix('{') {
        Some(s) if s.contains("}=") => s.split_once('}').unwrap(),
        _ => ("", content),
    };
    let escape = |s: &str| {
        s.replace('&', "&amp;")
            .replace('<', "&lt;")
            .replace('>', "&gt;")
    };
    let (formula, value) = match content.strip_prefix('=') {
        Some(s) => s.rsplit_once('|').unwrap_or((s, "")),
        None => ("", content),
    };
    let mut open = format!(r#"<c r="{a1}" s="{style}""#);
    let mut f = String::new();
    if !range.is_empty() {
        open += r#" cm="1""#;
        f = format!(r#"<f t="array" ref="{range}">{}</f>"#, escape(formula));
    } else if !formula.is_empty() {
        f = format!("<f>{}</f>", escape(formula));
    }
    let (kind, text) = value.split_at(value.chars().next().map_or(0, char::len_utf8));
    match kind {
        "" => format!("{open}>{f}</c>"),
        "'" if formula.is_empty() => {
            format!(
                r#"{open} t="inlineStr"><is><t>{}</t></is></c>"#,
                escape(text)
            )
        }
        "~" => format!(
            r#"{open} t="inlineStr">{f}<is><t>{}</t></is></c>"#,
            escape(text)
        ),
        "'" => format!(r#"{open} t="str">{f}<v>{}</v></c>"#, escape(text)),
        "#" => format!(r#"{open} t="e">{f}<v>{value}</v></c>"#),
        _ => format!("{open}>{f}<v>{value}</v></c>"),
    }
}

/// A workbook with `Sheet1`, `Sheet2`... Style 1 is unlocked, 2 is bold and 3 hides formulas.
fn book(sheets: &[Sheet], names: &str) -> Vec<u8> {
    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PKG: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    const TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
    let mut parts = vec![];
    let mut types = String::new();
    let (mut tabs, mut book_rels) = (String::new(), String::new());
    let mut table = 0;
    for (i, s) in sheets.iter().enumerate() {
        let n = i + 1;
        let mut rows = std::collections::BTreeMap::<u32, Vec<(u32, String)>>::new();
        for (address, content) in s.cells {
            let c = at(address.split('@').next().unwrap());
            rows.entry(c.row)
                .or_default()
                .push((c.col, cell_xml(address, content)));
        }
        for row in s.hidden {
            rows.entry(*row).or_default();
        }
        let mut data = String::new();
        for (row, mut cells) in rows {
            cells.sort();
            let hidden = if s.hidden.contains(&row) {
                r#" hidden="1""#
            } else {
                ""
            };
            let cells: String = cells.into_iter().map(|c| c.1).collect();
            write!(data, r#"<row r="{row}"{hidden}>{cells}</row>"#).unwrap();
        }
        let mut rels = String::new();
        let mut list = String::new();
        for (k, xml) in s.tables.iter().enumerate() {
            table += 1;
            let k = k + 1;
            write!(rels, r#"<Relationship Id="rId{k}" Type="{REL}/table" Target="../tables/table{table}.xml"/>"#).unwrap();
            write!(list, r#"<tablePart r:id="rId{k}"/>"#).unwrap();
            write!(types, r#"<Override PartName="/xl/tables/table{table}.xml" ContentType="{TYPE}.table+xml"/>"#).unwrap();
            let xml = xml.replacen(
                "<table ",
                &format!(r#"<table xmlns="{MAIN}" id="{table}" "#),
                1,
            );
            parts.push((format!("xl/tables/table{table}.xml"), xml));
        }
        if !list.is_empty() {
            list = format!(
                r#"<tableParts count="{}">{list}</tableParts>"#,
                s.tables.len()
            );
            let rels = format!(r#"<Relationships xmlns="{PKG}">{rels}</Relationships>"#);
            parts.push((format!("xl/worksheets/_rels/sheet{n}.xml.rels"), rels));
        }
        let xml = format!(
            r#"<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetData>{data}</sheetData>{}{}{list}</worksheet>"#,
            s.tail, s.links
        );
        parts.push((format!("xl/worksheets/sheet{n}.xml"), xml));
        write!(
            tabs,
            r#"<sheet name="Sheet{n}" sheetId="{n}" r:id="rId{n}"/>"#
        )
        .unwrap();
        write!(
            book_rels,
            r#"<Relationship Id="rId{n}" Type="{REL}/worksheet" Target="worksheets/sheet{n}.xml"/>"#
        )
        .unwrap();
        write!(types, r#"<Override PartName="/xl/worksheets/sheet{n}.xml" ContentType="{TYPE}.worksheet+xml"/>"#).unwrap();
    }
    let names = match names {
        "" => String::new(),
        names => format!("<definedNames>{names}</definedNames>"),
    };
    parts.extend([
        ("xl/workbook.xml".into(), format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>{tabs}</sheets>{names}</workbook>"#)),
        ("xl/_rels/workbook.xml.rels".into(), format!(r#"<Relationships xmlns="{PKG}">{book_rels}<Relationship Id="rId90" Type="{REL}/styles" Target="styles.xml"/><Relationship Id="rId91" Type="{REL}/sheetMetadata" Target="metadata.xml"/></Relationships>"#)),
        ("_rels/.rels".into(), format!(r#"<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
        ("xl/metadata.xml".into(), format!(r#"<metadata xmlns="{MAIN}" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>"#)),
        ("xl/styles.xml".into(), format!(r#"<styleSheet xmlns="{MAIN}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection hidden="1"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="1"><dxf><font><b/></font></dxf></dxfs></styleSheet>"#)),
        ("[Content_Types].xml".into(), format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{TYPE}.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="{TYPE}.styles+xml"/><Override PartName="/xl/metadata.xml" ContentType="{TYPE}.sheetMetadata+xml"/>{types}</Types>"#)),
    ]);
    let mut zip = zip::ZipWriter::new(std::io::Cursor::new(vec![]));
    for (name, xml) in parts {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut zip, xml.as_bytes()).unwrap();
    }
    let bytes = zip.finish().unwrap().into_inner();
    assert_valid(&bytes);
    bytes
}

fn assert_valid(bytes: &[u8]) {
    let report = validate(bytes);
    assert!(report.valid, "{:?}", report.errors);
}

fn open(bytes: &[u8]) -> XlsxWorkbook {
    XlsxWorkbook::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap()
}

fn part(bytes: &[u8], name: &str) -> String {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package.read_part_xml_utf8(name).unwrap()
}

/// Saves `edits`; without an engine every save is a deferred one.
fn save(bytes: &[u8], edits: &[XlsxEdit], defer: bool) -> Vec<u8> {
    let (wb, opts) = (open(bytes), EditOptions::default());
    let out = match defer {
        true => wb.apply_edits_deferred_bytes(edits, opts),
        false => wb.apply_edits_bytes(edits, opts),
    };
    let out = out.unwrap().0;
    assert_valid(&out);
    out
}

/// The edit index, counted from zero, the cell and the message of a refused batch.
fn refused(bytes: &[u8], edits: &[XlsxEdit], defer: bool) -> (usize, String, String) {
    let (mut wb, opts) = (open(bytes), EditOptions::default());
    let result = match defer {
        true => wb.apply_in_memory_deferred(edits, opts).map(drop),
        false => wb
            .apply_in_memory(edits, &CalcDiff::default(), opts)
            .map(drop),
    };
    assert!(result.is_err(), "the batch was not refused");
    assert!(wb.to_zip_bytes().unwrap() == bytes);
    let plain = match defer {
        true => open(bytes).apply_edits_deferred_bytes(edits, opts),
        false => open(bytes).apply_edits_bytes(edits, opts),
    };
    assert!(plain.is_err());
    match result.unwrap_err() {
        XlsxError::BatchError {
            index,
            coord,
            message,
            ..
        }
        | XlsxError::ValidationFailed {
            index,
            coord,
            message,
            ..
        } => (index - 1, coord, message),
        e => panic!("{e:?}"),
    }
}

/// What a cell shows, such as `Sheet2!B2`; Sheet1 when no sheet is given.
fn shown(wb: &XlsxWorkbook, address: &str) -> String {
    let (sheet, a1) = address.split_once('!').unwrap_or(("Sheet1", address));
    match wb.get_cell(sheet, at(a1)).unwrap().value {
        CellValue::Empty => String::new(),
        CellValue::Number(n) => n.to_string(),
        CellValue::Text(s) | CellValue::Error(s) => s,
        CellValue::Bool(b) => b.to_string().to_uppercase(),
    }
}

fn all_shown(wb: &XlsxWorkbook, addresses: &str) -> String {
    let cells: Vec<_> = addresses.split(' ').map(|a| shown(wb, a)).collect();
    cells.join(" ")
}

fn formula(wb: &XlsxWorkbook, address: &str) -> String {
    let (sheet, a1) = address.split_once('!').unwrap_or(("Sheet1", address));
    wb.get_cell(sheet, at(a1))
        .unwrap()
        .formula
        .unwrap_or_default()
}

fn hidden(wb: &XlsxWorkbook, sheet: usize) -> Vec<u32> {
    let rows = &wb.view_meta().sheets[sheet - 1].hidden_rows;
    rows.iter().copied().collect()
}

fn arrays(wb: &XlsxWorkbook) -> Vec<String> {
    let ranges = wb.array_ranges(1).into_iter();
    ranges.map(|a| crate::coords::range_text(a.1)).collect()
}

fn set_on(sheet_id: u32, a1: &str, value: EditValue) -> XlsxEdit {
    let coord = at(a1);
    XlsxEdit::Set {
        sheet_id,
        coord,
        value,
    }
}

fn num(a1: &str, n: f64) -> XlsxEdit {
    set_on(1, a1, EditValue::Number(n))
}

fn fx(a1: &str, f: &str) -> XlsxEdit {
    set_on(1, a1, EditValue::Formula(f.into()))
}

fn clear(a1: &str, kind: ClearKind) -> XlsxEdit {
    XlsxEdit::Clear {
        sheet_id: 1,
        range: area(a1),
        kind,
    }
}

/// `rows` as `1,-1;2` with numbers, or text otherwise.
fn range(start: &str, rows: &str, parse_formulas: bool) -> XlsxEdit {
    let value = |s: &str| match s.parse() {
        Ok(n) => InputValue::Number(n),
        _ if s.is_empty() => InputValue::Null,
        _ => InputValue::Text(s.into()),
    };
    XlsxEdit::SetRange {
        sheet_id: 1,
        start: at(start),
        rows: rows
            .split(';')
            .map(|r| r.split('|').map(value).collect())
            .collect(),
        parse_formulas,
        style_patch: None,
    }
}

fn sort_on(
    sheet_id: u32,
    r: &str,
    col_offset: u32,
    descending: bool,
    has_header: bool,
) -> XlsxEdit {
    XlsxEdit::Sort(SortEdit {
        sheet_id,
        owner: FilterOwner::Worksheet,
        range: area(r),
        has_header,
        case_sensitive: false,
        keys: vec![SortKey {
            col_offset,
            descending,
        }],
    })
}

fn table_owner(rel_id: &str) -> FilterOwner {
    FilterOwner::Table {
        rel_id: rel_id.into(),
    }
}

fn filter_by(sheet_id: u32, owner: FilterOwner, col_offset: u32, value: &str) -> XlsxEdit {
    XlsxEdit::Filter(FilterEdit::SetColumn {
        sheet_id,
        owner,
        col_offset,
        rule: FilterColumnRule::Values {
            values: vec![value.into()],
            include_blank: false,
        },
    })
}

fn filter(sheet_id: u32, col_offset: u32, value: &str) -> XlsxEdit {
    filter_by(sheet_id, FilterOwner::Worksheet, col_offset, value)
}

/// Both ways to save where an engine is built in, otherwise the only one.
fn modes() -> Vec<bool> {
    if CALC {
        vec![false, true]
    } else {
        vec![true]
    }
}
