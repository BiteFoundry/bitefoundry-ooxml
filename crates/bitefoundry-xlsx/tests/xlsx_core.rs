//! `bitefoundry-xlsx` v0.1.0 core: reading, display formats, surgical edits, and (with `calc`)
//! IronCalc recalculation. Fixtures are shared with `bitefoundry-opc` and only read.

use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use bitefoundry_xlsx::format::format_cell_display;
use bitefoundry_xlsx::{
    format_excel_date, AppliedBatch, BatchReplay, CalcCellUpdate, CalcDiff, CellChange, CellCoord,
    CellRange, CellValue, ClearKind, EditOptions, EditValue, FormulaWriteMode, SheetTarget,
    XlsxEdit, XlsxError, XlsxWorkbook,
};
use std::fs;
use std::io::{Cursor, Read};
use std::path::{Path, PathBuf};
use zip::ZipArchive;

const SHEET1: &str = "xl/worksheets/sheet1.xml";
const SHEET2: &str = "xl/worksheets/sheet2.xml";
const KR_CHART: &str = "xl/drawings/charts/chart1.xml";

fn assert_chart_point(before: &[u8], after: &[u8], path: &str, old: &str, new: &str) {
    let original = part(before, path);
    let point = |v: &str| format!(r#"<c:pt idx="0"><c:v>{v}</c:v></c:pt>"#);
    let expected = original.replacen(&point(old), &point(new), 1);
    assert_ne!(original, expected);
    assert_eq!(part(after, path), expected);
}

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../bitefoundry-opc/tests/fixtures")
        .join(name)
}

fn scratch(test: &str) -> PathBuf {
    let dir = Path::new(env!("CARGO_TARGET_TMPDIR"))
        .join("xlsx_core")
        .join(test);
    let _ = fs::remove_dir_all(&dir);
    fs::create_dir_all(&dir).unwrap();
    dir
}

fn open(name: &str) -> XlsxWorkbook {
    XlsxWorkbook::open(fixture(name)).unwrap()
}

fn reopen(bytes: &[u8]) -> XlsxWorkbook {
    XlsxWorkbook::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap()
}

fn c(a1: &str) -> CellCoord {
    CellCoord::from_a1(a1).unwrap()
}

fn num(n: f64) -> CellValue {
    CellValue::Number(n)
}

fn text(s: &str) -> CellValue {
    CellValue::Text(s.into())
}

fn part(package: &[u8], name: &str) -> String {
    let package = OpcPackage::from_bytes(package.to_vec(), OpcConfig::default()).unwrap();
    package.read_part_xml_utf8(name).unwrap()
}

/// A fixture with `(part, from, to)` text replacements applied (each `from` must occur).
fn synth(file: &str, edits: &[(&str, &str, &str)]) -> Vec<u8> {
    let package = OpcPackage::open(fixture(file)).unwrap();
    let mut patch = PackagePatch::default();
    for (name, from, to) in edits {
        let xml = match patch.modified.get(*name) {
            Some(bytes) => String::from_utf8(bytes.clone()).unwrap(),
            None => package.read_part_xml_utf8(name).unwrap(),
        };
        assert!(xml.contains(from), "{name}: {from}");
        patch.replace(*name, xml.replacen(from, to, 1));
    }
    package.save_patched_to_bytes(&patch).unwrap()
}

/// One ZIP entry as stored: name, CRC32 and the still-compressed bytes.
#[derive(Debug, PartialEq)]
struct RawEntry {
    name: String,
    crc32: u32,
    raw: Vec<u8>,
}

fn raw_entries(zip_bytes: &[u8]) -> Vec<RawEntry> {
    let mut zip = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut entry = zip.by_index_raw(i).unwrap();
            let mut raw = Vec::new();
            entry.read_to_end(&mut raw).unwrap();
            let (name, crc32) = (entry.name().unwrap().into_owned(), entry.crc32());
            RawEntry { name, crc32, raw }
        })
        .collect()
}

/// Every entry of `after` not named in `changed` is raw-identical to `before`; returns their names.
fn assert_raw_copied(before: &[u8], after: &[u8], changed: &[&str]) -> Vec<String> {
    let before = raw_entries(before);
    let mut copied = Vec::new();
    for entry in raw_entries(after) {
        if changed.contains(&entry.name.as_str()) {
            continue;
        }
        let original = before.iter().find(|b| b.name == entry.name);
        assert_eq!(Some(&entry), original, "{} was not raw-copied", entry.name);
        copied.push(entry.name);
    }
    copied
}

#[test]
fn reads_korean_workbooks() {
    for file in ["budget_kr.xlsx", "budget_excel_chart.xlsx"] {
        let wb = open(file);
        assert_eq!(wb.sheet_names(), ["예산", "요약"], "{file}");
        let info = wb.info();
        assert!(!info.date1904 && !info.digitally_signed, "{file}");
        let budget = &info.sheets[0];
        assert_eq!(
            (
                budget.part_path.as_str(),
                budget.max_row,
                budget.formula_count
            ),
            (SHEET1, 11, 1),
            "{file}"
        );
        for a in ["A2", "A3"] {
            assert_eq!(
                wb.get_cell("예산", c(a)).unwrap().value,
                text("서버비"),
                "{file} {a}"
            );
        }
        let b11 = wb.get_cell("예산", c("B11")).unwrap();
        assert_eq!(b11.formula.as_deref(), Some("SUM(B2:B10)"));
        assert_eq!((b11.value, b11.display.as_str()), (num(4000.0), "4000"));
        let total = wb.get_cell("요약", c("B2")).unwrap();
        assert_eq!(total.formula.as_deref(), Some("예산!B11*1.1"));
        assert_eq!(total.value, num(4400.0));

        let target = SheetTarget::parse("예산!A1:B2", None).unwrap();
        let range: Vec<String> = wb
            .get_range(&target)
            .unwrap()
            .iter()
            .map(|c| c.coord.to_a1())
            .collect();
        assert_eq!(range, ["A1", "B1", "A2", "B2"], "{file}");
        let grid = wb.read_sheet("예산").unwrap();
        assert_eq!((grid.cells.len(), grid.max_row), (budget.cell_count, 11));
        assert_eq!(grid.cells[&(1, 2)].value, text("금액"));
        assert_eq!(
            wb.get_cell("예산", c("Z9")).unwrap().value,
            CellValue::Empty
        );
        assert!(
            matches!(wb.get_cell("없음", c("A1")), Err(XlsxError::SheetNotFound(s)) if s == "없음")
        );
    }

    let wb = open("budget_kr.xlsx");
    let c2 = wb.get_cell("예산", c("C2")).unwrap();
    assert_eq!(c2.value, num(45678.0));
    assert_eq!(
        (c2.style_index, c2.num_fmt.as_deref()),
        (Some(1), Some("yyyy-mm-dd"))
    );
    assert_eq!(c2.display, "2025-01-21");
    assert_eq!(wb.get_cell("예산", c("C3")).unwrap().display, "1900-02-29");
    assert_eq!(
        wb.get_cell("예산", c("B2")).unwrap().num_fmt.as_deref(),
        Some("General")
    );
}

#[test]
fn reads_date1904_workbook() {
    let wb = open("budget_date1904.xlsx");
    assert!(wb.info().date1904);
    let c2 = wb.get_cell("예산", c("C2")).unwrap();
    assert_eq!(
        (c2.value, c2.display.as_str()),
        (num(44216.0), "2025-01-21")
    );
}

#[test]
fn reads_rich_text_inline_strings_and_every_cell_type() {
    let rich_sst = r#"<si><r><rPr><b/></rPr><t>서버</t></r><r><t xml:space="preserve">비 </t></r><rPh sb="0" eb="1"><t>ソ</t></rPh></si>"#;
    let row4 = concat!(
        r#"<row r="4"><c r="A4" s="1"/><c r="B4"><v>500</v></c>"#,
        r#"<c r="C4" t="inlineStr"><is><r><t>인라인</t></r><r><t xml:space="preserve"> 텍스트 </t></r></is></c>"#,
        r#"<c r="D4" t="b"><v>1</v></c><c r="E4" t="e"><v>#N/A</v></c>"#,
        r#"<c r="F4" t="str"><f>"a"&amp;"b"</f><v>a&amp;b</v></c></row>"#,
    );
    let wb = reopen(&synth(
        "budget_kr.xlsx",
        &[
            ("xl/sharedStrings.xml", "<si><t>서버비</t></si>", rich_sst),
            (SHEET1, r#"<row r="4"><c r="B4"><v>500</v></c></row>"#, row4),
        ],
    ));
    let cell = |a1: &str| wb.get_cell("예산", c(a1)).unwrap();
    assert_eq!(cell("A2").value, text("서버비 "));
    let a4 = cell("A4");
    assert_eq!((a4.value, a4.style_index), (CellValue::Empty, Some(1)));
    assert_eq!(
        cell("B4").value,
        num(500.0),
        "self-closing <c/> does not swallow B4"
    );
    assert_eq!(cell("C4").value, text("인라인 텍스트 "));
    assert_eq!(
        (cell("D4").value, cell("D4").display),
        (CellValue::Bool(true), "TRUE".into())
    );
    assert_eq!(cell("E4").value, CellValue::Error("#N/A".into()));
    let f4 = cell("F4");
    assert_eq!(
        (f4.value, f4.formula.as_deref()),
        (text("a&b"), Some(r#""a"&"b""#))
    );
    assert_eq!(wb.info().sheets[0].formula_count, 2);
}

#[test]
fn display_formats() {
    for (serial, date1904, want) in [
        (1.0, false, Some("1900-01-01")),
        (59.0, false, Some("1900-02-28")),
        (60.0, false, Some("1900-02-29")),
        (60.75, false, Some("1900-02-29")),
        (61.0, false, Some("1900-03-01")),
        (45678.0, false, Some("2025-01-21")),
        (2_958_465.0, false, Some("9999-12-31")),
        (2_958_466.0, false, None),
        (0.0, true, Some("1904-01-01")),
        (44216.0, true, Some("2025-01-21")),
        (-1.0, false, None),
    ] {
        assert_eq!(
            format_excel_date(serial, date1904).as_deref(),
            want,
            "{serial} {date1904}"
        );
    }
    let show = |n: f64, code: Option<&str>| format_cell_display(&num(n), code, false);
    assert_eq!(show(1200.0, None), "1200");
    assert_eq!(show(0.1 + 0.2, Some("General")), "0.3");
    assert_eq!(show(-2.5, None), "-2.5");
    assert_eq!(show(0.125, Some("0.00%")), "12.50%");
    assert_eq!(show(0.5, Some("0%")), "50%");
    assert_eq!(show(1234567.891, Some("#,##0.00")), "1,234,567.89");
    assert_eq!(show(1234567.5, Some("#,##0")), "1,234,568");
    assert_eq!(show(1000.0, Some("[$₩-412]#,##0")), "₩1,000");
    assert_eq!(show(-1500.0, Some(r##""$"#,##0.00"##)), "-$1,500.00");
    assert_eq!(show(99.5, Some("€#,##0.0")), "€99.5");
    assert_eq!(show(500.0, Some(r#"\¥#,##0"#)), "¥500");
    assert_eq!(show(1000.0, Some(r#"#,##0"원""#)), "1,000원");
    assert_eq!(show(-1000.0, Some("#,##0 ;(#,##0)")), "(1,000)");
    assert_eq!(show(45678.0, Some("mm-dd-yy")), "2025-01-21");
    assert_eq!(show(45678.5, Some("m/d/yy h:mm")), "2025-01-21 12:00");
    assert_eq!(show(0.75, Some("h:mm:ss")), "18:00:00");
    assert_eq!(show(1234.5, Some("0.00E+00")), "1.23E+03");
    assert_eq!(show(7.0, Some("@")), "7");
    assert_eq!(
        format_cell_display(&CellValue::Bool(false), None, false),
        "FALSE"
    );
    let div0 = CellValue::Error("#DIV/0!".into());
    assert_eq!(format_cell_display(&div0, Some("0.00"), false), "#DIV/0!");
    assert_eq!(
        format_cell_display(&text("서버비"), Some("0.00"), false),
        "서버비"
    );
    assert_eq!(
        format_cell_display(&num(44216.0), Some("yyyy-mm-dd"), true),
        "2025-01-21"
    );
}

#[cfg(feature = "calc")]
#[test]
fn edit_recalculates_dependents_and_patches_surgically() {
    for file in ["budget_kr.xlsx", "budget_excel_chart.xlsx"] {
        let original = fs::read(fixture(file)).unwrap();
        let wb = open(file);
        let (bytes, outcome) = wb
            .set_cell_bytes("예산", c("B2"), EditValue::Number(1200.0))
            .unwrap();
        let edited = CellChange {
            sheet: "예산".into(),
            coord: c("B2"),
            before: num(1000.0),
            after: num(1200.0),
        };
        assert_eq!(outcome.edited, edited, "{file}");
        let recalculated: Vec<_> = outcome
            .recalculated
            .iter()
            .map(|r| {
                (
                    r.sheet.as_str(),
                    r.coord.to_a1(),
                    r.before.clone(),
                    r.after.clone(),
                )
            })
            .collect();
        assert_eq!(
            recalculated,
            [
                ("예산", "B11".into(), num(4000.0), num(4200.0)),
                ("요약", "B2".into(), num(4400.0), num(4620.0)),
            ],
            "{file}"
        );
        assert!(outcome.calc_chain_removed, "{file}");

        let saved = reopen(&bytes);
        assert_eq!(saved.get_cell("예산", c("B11")).unwrap().value, num(4200.0));
        assert_eq!(saved.get_cell("요약", c("B2")).unwrap().display, "4620");

        // Only the three <c> elements differ; every other byte of both sheets is kept.
        let sheet1 = part(&original, SHEET1)
            .replace(
                r#"<c r="B2"><v>1000</v></c>"#,
                r#"<c r="B2"><v>1200</v></c>"#,
            )
            .replace(
                "<f>SUM(B2:B10)</f><v>4000</v>",
                "<f>SUM(B2:B10)</f><v>4200</v>",
            );
        assert_eq!(part(&bytes, SHEET1), sheet1, "{file}");
        let sheet2 = part(&original, SHEET2).replace("<v>4400</v>", "<v>4620</v>");
        assert_eq!(part(&bytes, SHEET2), sheet2, "{file}");
        if file == "budget_kr.xlsx" {
            assert!(
                sheet1.contains(r#"<bf:marker keep="yes">preserve-me</bf:marker></ext></extLst>"#)
            );
        }
        assert!(!part(&bytes, "[Content_Types].xml").contains("calcChain"));
        assert!(!part(&bytes, "xl/_rels/workbook.xml.rels").contains("calcChain"));

        let chart = if file == "budget_kr.xlsx" {
            KR_CHART
        } else {
            "xl/charts/chart1.xml"
        };
        assert_chart_point(&original, &bytes, chart, "1000", "1200");
        let changed = [
            chart,
            SHEET1,
            SHEET2,
            "[Content_Types].xml",
            "xl/_rels/workbook.xml.rels",
        ];
        let copied = assert_raw_copied(&original, &bytes, &changed);
        let expected: Vec<String> = raw_entries(&original)
            .into_iter()
            .map(|e| e.name)
            .filter(|n| n != "xl/calcChain.xml" && !changed.contains(&n.as_str()))
            .collect();
        assert_eq!(copied, expected, "{file}: same order, calcChain gone");
        for kept in [
            "xl/drawings/drawing1.xml",
            "xl/styles.xml",
            "xl/sharedStrings.xml",
        ] {
            assert!(copied.iter().any(|n| n == kept), "{file}: {kept}");
        }
        assert_eq!(
            raw_entries(&bytes)
                .into_iter()
                .map(|e| e.name)
                .collect::<Vec<_>>(),
            raw_entries(&original)
                .into_iter()
                .map(|e| e.name)
                .filter(|n| n != "xl/calcChain.xml")
                .collect::<Vec<_>>()
        );
    }
}

#[test]
fn text_edit_keeps_shared_string_siblings_and_styles() {
    let original = fs::read(fixture("budget_kr.xlsx")).unwrap();
    let wb = open("budget_kr.xlsx");
    let (bytes, outcome) = wb
        .set_cell_bytes("예산", c("A2"), EditValue::Text("클라우드비".into()))
        .unwrap();
    let edited = CellChange {
        sheet: "예산".into(),
        coord: c("A2"),
        before: text("서버비"),
        after: text("클라우드비"),
    };
    assert_eq!(outcome.edited, edited);
    assert!(outcome.recalculated.is_empty());

    let saved = reopen(&bytes);
    assert_eq!(
        saved.get_cell("예산", c("A2")).unwrap().value,
        text("클라우드비")
    );
    assert_eq!(
        saved.get_cell("예산", c("A3")).unwrap().value,
        text("서버비")
    );
    let xml = part(&bytes, SHEET1);
    assert!(xml.contains(
        r#"<c r="A2" t="inlineStr"><is><t xml:space="preserve">클라우드비</t></is></c>"#
    ));
    assert!(xml.contains(r#"<c r="A3" t="s"><v>0</v></c>"#));
    assert!(xml.contains(r#"<c r="C2" s="1"><v>45678</v></c>"#));
    assert!(xml.contains(r#"<c r="C3" s="1"><v>60</v></c>"#));
    let sst = "xl/sharedStrings.xml";
    let original_sst = part(&original, sst);
    assert!(original_sst.contains(r#"count="5""#));
    assert_eq!(
        part(&bytes, sst),
        original_sst.replacen(r#"count="5""#, r#"count="4""#, 1)
    );
    assert_eq!(
        wb.get_cell("예산", c("A3")).unwrap(),
        saved.get_cell("예산", c("A3")).unwrap()
    );
    assert_chart_point(&original, &bytes, KR_CHART, "서버비", "클라우드비");
    assert_raw_copied(
        &original,
        &bytes,
        &[
            SHEET1,
            KR_CHART,
            sst,
            "[Content_Types].xml",
            "xl/_rels/workbook.xml.rels",
        ],
    );

    // Editing a styled cell keeps its `s`, so the date format still applies.
    let (bytes, _) = wb
        .set_cell_bytes("예산", c("C2"), EditValue::Number(45679.0))
        .unwrap();
    assert!(part(&bytes, SHEET1).contains(r#"<c r="C2" s="1"><v>45679</v></c>"#));
    assert_eq!(
        reopen(&bytes).get_cell("예산", c("C2")).unwrap().display,
        "2025-01-22"
    );
    let (bytes, _) = wb
        .set_cell_bytes("예산", c("B4"), EditValue::Bool(true))
        .unwrap();
    assert!(part(&bytes, SHEET1).contains(r#"<c r="B4" t="b"><v>1</v></c>"#));
}

#[cfg(feature = "calc")]
#[test]
fn date1904_recalc_is_refused_and_nothing_is_written() {
    let dst = scratch("date1904").join("out.xlsx");
    let wb = open("budget_date1904.xlsx");
    let err = wb
        .set_cell_save(&dst, "예산", c("B2"), EditValue::Number(1200.0))
        .unwrap_err();
    assert!(matches!(err, XlsxError::Date1904RecalcUnsupported), "{err}");
    assert!(!dst.exists());
}

#[cfg(feature = "calc")]
#[test]
fn uncomputable_formulas_fail_and_real_errors_are_written() {
    let b11 = "<f>SUM(B2:B10)</f><v>4000</v></c>";
    for formula in ["UNKNOWN_CUSTOM_FUNC(B2)", "SHEETS(B2)"] {
        let extra = format!(r#"{b11}<c r="C11"><f>{formula}</f><v>999</v></c>"#);
        let wb = reopen(&synth("budget_kr.xlsx", &[(SHEET1, b11, &extra)]));
        let err = wb
            .set_cell_bytes("예산", c("B2"), EditValue::Number(1200.0))
            .unwrap_err();
        assert!(
            matches!(&err, XlsxError::UncomputableFormula { sheet, coord, .. } if sheet == "예산" && coord == "C11"),
            "{formula}: {err}"
        );
    }

    let extra = concat!(
        "<f>SUM(B2:B10)</f><v>4000</v></c>",
        r#"<c r="C11"><f>1/0</f><v>0</v></c>"#,
        r#"<c r="D11" t="str"><f>"총"&amp;B11</f><v>총4000</v></c>"#,
        r#"<c r="E11" t="b"><f>B11&gt;4100</f><v>0</v></c>"#,
    );
    let wb = reopen(&synth("budget_kr.xlsx", &[(SHEET1, b11, extra)]));
    let (bytes, outcome) = wb
        .set_cell_bytes("예산", c("B2"), EditValue::Number(1200.0))
        .unwrap();
    assert_eq!(outcome.recalculated.len(), 5);
    let xml = part(&bytes, SHEET1);
    assert!(
        xml.contains(r#"<c r="C11" t="e"><f>1/0</f><v>#DIV/0!</v></c>"#),
        "{xml}"
    );
    assert!(xml.contains(r#"<c r="D11" t="str"><f>"총"&amp;B11</f><v>총4200</v></c>"#));
    assert!(xml.contains(r#"<c r="E11" t="b"><f>B11&gt;4100</f><v>1</v></c>"#));
    let saved = reopen(&bytes);
    let cell = |a1: &str| saved.get_cell("예산", c(a1)).unwrap().value;
    assert_eq!(cell("C11"), CellValue::Error("#DIV/0!".into()));
    assert_eq!(
        (cell("D11"), cell("E11")),
        (text("총4200"), CellValue::Bool(true))
    );
}

#[test]
fn missing_cell_is_inserted_and_macros_are_raw_copied() {
    let wb = open("budget_kr.xlsx");
    let (bytes, out) = wb
        .set_cell_bytes("예산", c("D99"), EditValue::Number(1.0))
        .unwrap();
    assert_eq!(out.edited.before, CellValue::Empty);
    assert_eq!(
        reopen(&bytes).get_cell("예산", c("D99")).unwrap().value,
        num(1.0)
    );
    let err = wb
        .set_cell_bytes("없음", c("A1"), EditValue::Number(1.0))
        .unwrap_err();
    assert!(matches!(err, XlsxError::SheetNotFound(_)), "{err}");

    let original = fs::read(fixture("budget_macro.xlsm")).unwrap();
    let dst = scratch("macro").join("budget_macro.xlsm");
    let outcome = open("budget_macro.xlsm")
        .set_cell_save(&dst, "예산", c("B2"), EditValue::Number(1200.0))
        .unwrap();
    assert_eq!(outcome.edited.after, num(1200.0));
    let saved = fs::read(&dst).unwrap();
    assert_chart_point(&original, &saved, KR_CHART, "1000", "1200");
    let copied = assert_raw_copied(
        &original,
        &saved,
        &[
            KR_CHART,
            SHEET1,
            SHEET2,
            "[Content_Types].xml",
            "xl/_rels/workbook.xml.rels",
        ],
    );
    assert!(copied.contains(&"xl/vbaProject.bin".to_string()));
    assert!(part(&saved, "xl/_rels/workbook.xml.rels").contains("vbaProject.bin"));
    assert_eq!(
        reopen(&saved).get_cell("예산", c("B2")).unwrap().value,
        num(1200.0)
    );
}

#[cfg(not(feature = "calc"))]
#[test]
fn without_calc_only_the_edited_cell_changes() {
    for file in ["budget_kr.xlsx", "budget_date1904.xlsx"] {
        let original = fs::read(fixture(file)).unwrap();
        let (bytes, outcome) = open(file)
            .set_cell_bytes("예산", c("B2"), EditValue::Number(1200.0))
            .unwrap();
        assert!(
            outcome.recalculated.is_empty() && outcome.calc_chain_removed,
            "{file}"
        );
        let sheet1 = part(&original, SHEET1).replace(
            r#"<c r="B2"><v>1000</v></c>"#,
            r#"<c r="B2"><v>1200</v></c>"#,
        );
        assert_eq!(part(&bytes, SHEET1), sheet1, "{file}");
        assert_chart_point(&original, &bytes, KR_CHART, "1000", "1200");
        let changed = [
            SHEET1,
            KR_CHART,
            "[Content_Types].xml",
            "xl/_rels/workbook.xml.rels",
        ];
        assert!(assert_raw_copied(&original, &bytes, &changed).contains(&SHEET2.to_string()));
    }
}

const RELS: &str = "xl/_rels/workbook.xml.rels";
const BOOK: &str = "xl/workbook.xml";
const TYPES: &str = "[Content_Types].xml";

/// Undoes `batch`, returning the batch that redoes it.
fn replay(wb: &mut XlsxWorkbook, batch: AppliedBatch, opts: EditOptions) -> AppliedBatch {
    match batch.replay {
        BatchReplay::Edits {
            inverse_edits,
            inverse_calc_diff,
        } => wb
            .apply_in_memory(&inverse_edits, &inverse_calc_diff, opts)
            .unwrap(),
        // Without an engine, the edit that first requests recalculation on open replays parts.
        BatchReplay::PartDelta {
            before,
            after,
            stripped_signatures,
        } if cfg!(not(feature = "calc")) => {
            wb.apply_part_delta(&before, stripped_signatures).unwrap();
            AppliedBatch {
                outcome: batch.outcome,
                replay: BatchReplay::PartDelta {
                    before: after,
                    after: before,
                    stripped_signatures,
                },
            }
        }
        _ => panic!("expected cell edits"),
    }
}

fn set(a: &str, value: EditValue) -> XlsxEdit {
    XlsxEdit::Set {
        sheet_id: 1,
        coord: c(a),
        value,
    }
}
fn clear(a: &str, kind: ClearKind) -> XlsxEdit {
    XlsxEdit::Clear {
        sheet_id: 1,
        range: CellRange::parse(a).unwrap(),
        kind,
    }
}
fn update(a: &str, value: Option<CellValue>) -> CalcCellUpdate {
    CalcCellUpdate {
        sheet_id: 1,
        coord: c(a),
        value,
        owner_anchor: None,
        array_range: None,
        dynamic_array: false,
        formula_write: FormulaWriteMode::PreserveExisting,
    }
}
fn apply(wb: &XlsxWorkbook, edits: &[XlsxEdit], updates: Vec<CalcCellUpdate>) -> Vec<u8> {
    wb.apply_edits_with_diff(
        edits,
        &CalcDiff {
            updates,
            ..Default::default()
        },
        EditOptions::default(),
    )
    .unwrap()
    .0
}
fn sheet_xml(xml: &str) -> XlsxWorkbook {
    let wb = XlsxWorkbook::create_blank().unwrap();
    let pkg = OpcPackage::from_bytes(wb.source_bytes().to_vec(), Default::default()).unwrap();
    reopen(
        &pkg.save_patched_to_bytes(PackagePatch::default().replace(SHEET1, xml))
            .unwrap(),
    )
}

#[test]
fn e1_sparse_insert_is_sorted_and_only_materializes_edited_cells() {
    let wb = XlsxWorkbook::create_blank().unwrap();
    let edits: Vec<_> = ["D99", "AA3", "Z3", "A1", "XFD1048576"]
        .into_iter()
        .map(|a| set(a, EditValue::Number(1.0)))
        .collect();
    let (bytes, result) = wb.apply_edits_bytes(&edits, Default::default()).unwrap();
    assert_eq!(result.edited.len(), 5);
    assert_eq!(result.edited[0].coord, c("D99"));
    let xml = part(&bytes, SHEET1);
    assert_eq!(xml.matches("<row ").count(), 4);
    assert!(xml.contains(r#"<row r="3"><c r="Z3"><v>1</v></c><c r="AA3"><v>1</v></c></row>"#));
    let cells = reopen(&bytes)
        .get_range(&SheetTarget::parse("Sheet1!A1:XFD1048576", None).unwrap())
        .unwrap();
    assert_eq!(
        cells.iter().map(|x| x.coord.to_a1()).collect::<Vec<_>>(),
        ["A1", "Z3", "AA3", "D99", "XFD1048576"]
    );
    assert_eq!(wb.info().sheets[0].cell_count, 0);
    let bytes = apply(
        &reopen(&bytes),
        &[clear("A1:XFD1048576", ClearKind::All)],
        vec![],
    );
    assert_eq!(reopen(&bytes).info().sheets[0].cell_count, 0);
}

#[test]
fn e1_strict_prefix_implicit_neighbors_bom_and_unknown_xml() {
    let xml = concat!(
        "\u{feff}",
        r#"<x:worksheet xmlns:x="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:z="urn:other"><x:dimension ref="A1:C5"/><x:sheetData z:k="yes"><x:row><x:c><x:v>1</x:v></x:c><x:c><x:v>2</x:v></x:c></x:row><x:row><x:c r="C2" s="1" vm="3" cm="8" z:u='&quot;'><x:v>3</x:v><x:extLst><z:c/></x:extLst></x:c></x:row><x:row r="5" ht="9"/></x:sheetData></x:worksheet>"#
    );
    let wb = sheet_xml(xml);
    let edits = [
        clear("A1", ClearKind::All),
        set("C2", EditValue::Formula("=B1+1".into())),
        set("A5", EditValue::Text(" _x000A_ <&\r".into())),
        set("AA4", EditValue::Bool(true)),
    ];
    let bytes = apply(&wb, &edits, vec![update("C2", Some(num(3.0)))]);
    let raw = part(&bytes, SHEET1);
    assert!(raw.starts_with("\u{feff}<x:worksheet"));
    assert!(raw.contains(r#"<x:dimension ref="A1:AA5"/>"#));
    assert!(raw.contains(r#"<x:row r="1"><x:c r="B1"><x:v>2</x:v>"#));
    assert!(raw.contains(
        r#"vm="3" cm="8" z:u='&quot;'><x:f>B1+1</x:f><x:v>3</x:v><x:extLst><z:c/></x:extLst>"#
    ));
    assert!(raw.contains(r#"<x:row r="4"><x:c r="AA4" t="b"><x:v>1</x:v>"#));
    assert!(raw.contains(r#"<x:row r="5" ht="9"><x:c r="A5" t="inlineStr"><x:is><x:t "#));
    let saved = reopen(&bytes);
    assert_eq!(
        saved.get_cell("Sheet1", c("A5")).unwrap().value,
        text(" _x000A_ <&\r")
    );
    assert_eq!(saved.get_cell("Sheet1", c("B1")).unwrap().value, num(2.0));
}

#[test]
fn e3_shared_group_splits_on_master_middle_or_end_and_cache_only_keeps_group() {
    let group = r#"<row r="21"><c r="A21"><f t="shared" si="5" ref="A21:C21">$D21+A1</f><v>7</v></c><c r="B21"><f t="shared" si="5"/><v>8</v></c><c r="C21"><f t="shared" si="5"/><v>9</v></c></row></sheetData>"#;
    let src = synth(
        "budget_kr.xlsx",
        &[
            (SHEET1, "</sheetData>", group),
            (SHEET2, "</sheetData>", group),
        ],
    );
    let wb = reopen(&src);
    let cached = apply(&wb, &[], vec![update("B21", Some(num(22.0)))]);
    assert_eq!(
        part(&cached, SHEET1),
        part(&src, SHEET1).replace("<v>8</v>", "<v>22</v>")
    );
    for a in ["A21", "B21", "C21"] {
        let bytes = apply(&wb, &[set(a, EditValue::Number(42.0))], vec![]);
        let saved = reopen(&bytes);
        assert!(!part(&bytes, SHEET1).contains(r#"t="shared""#));
        assert_eq!(part(&bytes, SHEET2), part(&src, SHEET2));
        for cell in ["A21", "B21", "C21"] {
            let old = wb.get_cell("예산", c(cell)).unwrap();
            let new = saved.get_cell("예산", c(cell)).unwrap();
            if cell == a {
                assert_eq!(new.value, num(42.0));
                assert_eq!(new.formula, None);
            } else {
                assert_eq!(old, new);
            }
        }
    }
    let mut working = reopen(&src);
    let b = working
        .apply_in_memory(
            &[clear("B21", ClearKind::Contents)],
            &Default::default(),
            Default::default(),
        )
        .unwrap();
    replay(&mut working, b, Default::default());
    assert!(part(&working.to_zip_bytes().unwrap(), SHEET1).contains(group));
}

#[test]
fn e3_cse_rejects_partial_changes_and_accepts_complete_batch() {
    let wb = sheet_xml(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="1"><f t="array" ref="A1:A2">B1:B2</f><v>3</v></c></row></sheetData></worksheet>"#,
    );
    for edit in [
        clear("A1", ClearKind::All),
        set("A2", EditValue::Bool(false)),
    ] {
        assert!(matches!(
            wb.apply_edits_bytes(&[edit], Default::default()),
            Err(XlsxError::ArrayFormulaOverlap { .. })
        ));
    }
    let bytes = apply(
        &wb,
        &[
            clear("A1", ClearKind::Contents),
            set("A2", EditValue::Number(1.0)),
        ],
        vec![],
    );
    assert!(!part(&bytes, SHEET1).contains("<f "));
    assert_eq!(
        reopen(&bytes)
            .get_cell("Sheet1", c("A1"))
            .unwrap()
            .style_index,
        Some(1)
    );
}

#[test]
fn e3_dynamic_metadata_spill_cleanup_and_reuse() {
    let wb = open("budget_kr.xlsx");
    let mut anchor = update("D1", Some(num(1.0)));
    anchor.dynamic_array = true;
    anchor.array_range = CellRange::parse("D1:D2");
    anchor.formula_write = FormulaWriteMode::WriteNormalized("_xlfn.SEQUENCE(2)".into());
    let mut spill = update("D2", Some(num(2.0)));
    spill.owner_anchor = Some(c("D1"));
    let diff = CalcDiff {
        updates: vec![anchor.clone(), spill],
        cleared_spills: vec![(1, c("C2"))],
        deferred: false,
    };
    let (bytes, result) = wb
        .apply_edits_with_diff(&[], &diff, Default::default())
        .unwrap();
    assert!(result.calc_chain_removed);
    let meta = part(&bytes, "xl/metadata.xml");
    assert!(meta.contains("XLDAPR") && meta.contains("xda:dynamicArrayProperties"));
    assert!(part(&bytes, RELS).contains("/sheetMetadata"));
    assert!(part(&bytes, TYPES).contains("/xl/metadata.xml"));
    assert!(!part(&bytes, TYPES).contains("calcChain"));
    assert!(part(&bytes, SHEET1)
        .contains(r#"<c r="D1" cm="1"><f t="array" ref="D1:D2">_xlfn.SEQUENCE(2)</f><v>1</v>"#));
    let saved = reopen(&bytes);
    let clear = saved.get_cell("예산", c("C2")).unwrap();
    assert_eq!(
        (clear.value, clear.style_index),
        (CellValue::Empty, Some(1))
    );
    assert_eq!(saved.get_cell("예산", c("D2")).unwrap().value, num(2.0));
    anchor.array_range = CellRange::parse("D1");
    let bytes = apply(&saved, &[], vec![anchor]);
    assert_eq!(part(&bytes, "xl/metadata.xml"), meta);
    assert_eq!(part(&bytes, RELS).matches("/sheetMetadata").count(), 1);
}

#[test]
fn e5_sheet_protection_and_signature_opts_are_scoped() {
    let xml = r#"</sheetData><sheetProtection sheet="1" password="AA00"/>"#;
    let src = synth(
        "budget_macro.xlsm",
        &[(SHEET1, "</sheetData>", xml), (SHEET2, "</sheetData>", xml)],
    );
    let wb = reopen(&src);
    let edit = [set("B2", EditValue::Number(1.0))];
    assert!(matches!(
        wb.apply_edits_with_diff(&edit, &Default::default(), Default::default()),
        Err(XlsxError::ProtectedSheet { .. })
    ));
    let opts = EditOptions {
        force_unprotect: true,
        ..Default::default()
    };
    let (bytes, _) = wb
        .apply_edits_with_diff(&edit, &Default::default(), opts)
        .unwrap();
    assert!(!part(&bytes, SHEET1).contains("sheetProtection"));
    assert_eq!(part(&bytes, SHEET2), part(&src, SHEET2));
    assert_chart_point(&src, &bytes, KR_CHART, "1000", "1");
    assert_raw_copied(&src, &bytes, &[SHEET1, KR_CHART, RELS, TYPES]);
    let pkg = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let mut patch = PackagePatch::default();
    patch
        .add("_xmlsignatures/sig1.xml", "<Signature/>")
        .add("xl/vbaProjectSignature.bin", b"preserve".to_vec());
    let signed = pkg.save_patched_to_bytes(&patch).unwrap();
    let wb = reopen(&signed);
    assert!(wb.info().digitally_signed);
    assert!(matches!(
        wb.set_cell_bytes("예산", c("B2"), EditValue::Empty),
        Err(XlsxError::Opc(bitefoundry_opc::OpcError::DigitallySigned(
            _
        )))
    ));
    let opts = EditOptions {
        strip_signatures: true,
        ..Default::default()
    };
    let stripped = wb.serialize_working_copy(opts).unwrap();
    assert!(!reopen(&stripped).info().digitally_signed);
    assert_eq!(wb.source_bytes(), signed);
    let (bytes, _) = wb
        .apply_edits_with_diff(&edit, &Default::default(), opts)
        .unwrap();
    assert!(!reopen(&bytes).info().digitally_signed);
    let copied = assert_raw_copied(&signed, &bytes, &[SHEET1]);
    for part in [KR_CHART, "xl/vbaProject.bin", "xl/vbaProjectSignature.bin"] {
        assert!(copied.iter().any(|n| n == part));
    }
}

#[test]
fn chain_is_relationship_driven_and_only_deferred_calculation_changes_workbook() {
    let src = synth(
        "budget_kr.xlsx",
        &[
            (
                BOOK,
                r#"<calcPr calcId="191029"/>"#,
                r#"<calcPr calcId="191029" fullCalcOnLoad="0" calcMode="manual"/>"#,
            ),
            (RELS, "calcChain.xml", "old/chain.xml"),
            (TYPES, "calcChain.xml", "old/chain.xml"),
        ],
    );
    let pkg = OpcPackage::from_bytes(src, Default::default()).unwrap();
    let chain = "xl/old/chain.xml";
    let mut patch = PackagePatch::default();
    patch
        .add(chain, pkg.read_part("xl/calcChain.xml").unwrap())
        .remove("xl/calcChain.xml");
    let original = pkg.save_patched_to_bytes(&patch).unwrap();
    let wb = reopen(&original);
    let opts = EditOptions::default();
    let (bytes, out) = wb
        .apply_edits_bytes(&[clear("C2", ClearKind::Formats)], opts)
        .unwrap();
    assert!(!out.calc_chain_removed && !out.deferred_recalc);
    assert_raw_copied(&original, &bytes, &[SHEET1]);
    assert_eq!(
        part(&bytes, SHEET1),
        part(&original, SHEET1).replace(r#"<c r="C2" s="1">"#, r#"<c r="C2">"#)
    );
    let diff = CalcDiff {
        deferred: true,
        updates: vec![update("B11", None)],
        ..Default::default()
    };
    let (bytes, out) = wb
        .apply_edits_with_diff(&[set("B2", EditValue::Number(3.0))], &diff, opts)
        .unwrap();
    assert!(out.calc_chain_removed && out.deferred_recalc);
    assert!(!raw_entries(&bytes).iter().any(|e| e.name == chain));
    assert!(!part(&bytes, RELS).contains("old/chain"));
    assert!(!part(&bytes, TYPES).contains("old/chain"));
    assert_eq!(
        part(&bytes, BOOK),
        part(&original, BOOK).replace(r#"fullCalcOnLoad="0""#, r#"fullCalcOnLoad="1""#)
    );
    assert!(part(&bytes, SHEET1).contains("<f>SUM(B2:B10)</f></c>"));
    let (same, result) = wb
        .apply_edits_with_diff(
            &[],
            &CalcDiff {
                deferred: true,
                ..Default::default()
            },
            opts,
        )
        .unwrap();
    assert_eq!(same, original);
    assert!(
        !result.deferred_recalc
            && !result.calc_chain_removed
            && result.edited.is_empty()
            && result.recalculated.is_empty()
    );
}

#[test]
fn working_copy_validation_is_atomic_and_inverse_restores_formula_style_and_cache() {
    let mut wb = open("budget_kr.xlsx");
    let original = wb.source_bytes().to_owned();
    let opts = EditOptions::default();
    let edits = [
        set("B11", EditValue::Formula("=2000+2000".into())),
        clear("C2", ClearKind::All),
        set("A2", EditValue::Text("changed".into())),
        set("Z9", EditValue::Bool(true)),
    ];
    let diff = CalcDiff {
        updates: vec![
            update("B11", Some(num(4000.0))),
            CalcCellUpdate {
                sheet_id: 2,
                ..update("B2", Some(CellValue::Bool(false)))
            },
        ],
        ..Default::default()
    };
    for bad in [
        set("D2", EditValue::Number(f64::INFINITY)),
        set("D2", EditValue::Text("bad\0".into())),
        set("D2", EditValue::Formula("a\u{ffff}".into())),
        XlsxEdit::Set {
            sheet_id: 1,
            coord: CellCoord { row: 0, col: 1 },
            value: EditValue::Empty,
        },
        XlsxEdit::Clear {
            sheet_id: 1,
            range: CellRange {
                start: c("C3"),
                end: c("A1"),
            },
            kind: ClearKind::All,
        },
    ] {
        let err = wb
            .apply_in_memory(&[edits[0].clone(), bad], &diff, opts)
            .unwrap_err();
        assert!(
            matches!(err, XlsxError::BatchError { index: 2, .. }),
            "{err}"
        );
        assert!(!wb.has_overlay());
        assert_eq!(wb.source_bytes(), original);
    }
    let undo = wb.apply_in_memory(&edits, &diff, opts).unwrap();
    let edited = wb.serialize_working_copy(opts).unwrap();
    assert_eq!(
        wb.get_cell("예산", c("B11")).unwrap().formula.as_deref(),
        Some("2000+2000")
    );
    assert_eq!(wb.get_cell("예산", c("C2")).unwrap().style_index, None);
    assert_eq!(wb.info().sheets[0].max_col, 26);
    assert_chart_point(&original, &edited, KR_CHART, "서버비", "changed");
    let BatchReplay::PartDelta {
        before,
        after,
        stripped_signatures,
    } = undo.replay
    else {
        panic!("expected chart part delta")
    };
    wb.apply_part_delta(&before, false).unwrap();
    let restored = wb.to_zip_bytes().unwrap();
    for p in [SHEET1, SHEET2, "xl/sharedStrings.xml", KR_CHART] {
        assert_eq!(part(&restored, p), part(&original, p), "{p}");
    }
    wb.apply_part_delta(&after, stripped_signatures).unwrap();
    let redone = wb.to_zip_bytes().unwrap();
    for p in [SHEET1, SHEET2, "xl/sharedStrings.xml", KR_CHART] {
        assert_eq!(part(&redone, p), part(&edited, p), "{p}");
    }
}

#[test]
fn deferred_save_and_typed_formula_caches() {
    let wb = open("budget_kr.xlsx");
    let dst = scratch("batch").join("deferred.xlsx");
    let edits = [
        set("B2", EditValue::Number(5.0)),
        set("C3", EditValue::Formula("=B2+1".into())),
    ];
    let out = wb
        .apply_edits_save(&dst, &edits, Default::default())
        .unwrap();
    assert_eq!(out.deferred_recalc, !cfg!(feature = "calc"));
    let saved = XlsxWorkbook::open(&dst).unwrap();
    for (sheet, a, calculated) in [
        ("예산", "C3", 6.0),
        ("예산", "B11", 3005.0),
        ("요약", "B2", 3005.0 * 1.1),
    ] {
        let cell = saved.get_cell(sheet, c(a)).unwrap();
        assert!(cell.formula.is_some());
        if cfg!(feature = "calc") {
            assert_eq!(cell.value, num(calculated));
        } else {
            assert_eq!(cell.value, CellValue::Empty);
        }
    }
    for v in [
        text("x<&"),
        CellValue::Bool(true),
        CellValue::Error("#N/A".into()),
        text(""),
    ] {
        let b = apply(
            &wb,
            &[set("A4", EditValue::Formula("=B2".into()))],
            vec![update("A4", Some(v.clone()))],
        );
        let cell = reopen(&b).get_cell("예산", c("A4")).unwrap();
        assert_eq!(cell.formula.as_deref(), Some("B2"));
        assert_eq!(cell.value, v);
    }
}

#[test]
fn dynamic_array_appends_to_existing_metadata_without_renumbering() {
    let wb = XlsxWorkbook::create_blank().unwrap();
    let pkg = OpcPackage::from_bytes(wb.source_bytes().to_vec(), Default::default()).unwrap();
    let mut patch = PackagePatch::default();
    let original = r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><metadataTypes count="1"><metadataType name="OTHER"/></metadataTypes><cellMetadata count="1"><bk><rc t="1" v="9"/></bk></cellMetadata><extLst/></metadata>"#;
    patch.add("xl/other.xml", original);
    patch.replace(
        RELS,
        bitefoundry_opc::add_relationship(
            &pkg.read_part(RELS).unwrap(),
            "rId3",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata",
            "other.xml",
        )
        .unwrap(),
    );
    let mut wb = reopen(&pkg.save_patched_to_bytes(&patch).unwrap());
    let mut u = update("D2", Some(num(1.0)));
    u.dynamic_array = true;
    u.array_range = CellRange::parse("D2:D3");
    let diff = CalcDiff {
        updates: vec![u],
        ..Default::default()
    };
    let opts = EditOptions::default();
    let undo = wb
        .apply_in_memory(
            &[set("D2", EditValue::Formula("=SEQUENCE(2)".into()))],
            &diff,
            opts,
        )
        .unwrap();
    let edited = wb.to_zip_bytes().unwrap();
    let meta = part(&edited, "xl/other.xml");
    assert!(meta.contains(r#"<metadataTypes count="2"><metadataType name="OTHER"/>"#));
    assert!(meta.contains(r#"<cellMetadata count="2"><bk><rc t="1" v="9"/></bk><bk><rc t="2" v="0"/></bk></cellMetadata><extLst/>"#));
    assert!(part(&edited, SHEET1).contains(r#"cm="2""#));
    let redo = replay(&mut wb, undo, opts);
    assert_eq!(wb.info().sheets[0].cell_count, 0);
    replay(&mut wb, redo, opts);
    let redone = wb.to_zip_bytes().unwrap();
    assert_eq!(meta, part(&redone, "xl/other.xml"));
    assert!(part(&redone, SHEET1).contains(r#"cm="2""#));
}

#[test]
fn signed_noop_and_force_unprotect_only_remove_explicit_targets() {
    let protect = r#"</sheetData><sheetProtection sheet="1" password="1234"/>"#;
    let pkg = OpcPackage::from_bytes(
        synth(
            "budget_macro.xlsm",
            &[
                (SHEET1, "</sheetData>", protect),
                (SHEET2, "</sheetData>", protect),
            ],
        ),
        Default::default(),
    )
    .unwrap();
    let signed = pkg
        .save_patched_to_bytes(
            PackagePatch::default().add("_xmlsignatures/sig.xml", "<Signature/>"),
        )
        .unwrap();
    let wb = reopen(&signed);
    assert_eq!(
        wb.apply_edits_with_diff(&[], &Default::default(), Default::default())
            .unwrap()
            .0,
        signed
    );
    let opts = EditOptions {
        force_unprotect: true,
        strip_signatures: true,
    };
    let diff = CalcDiff {
        updates: vec![CalcCellUpdate {
            sheet_id: 2,
            ..update("B2", Some(num(8.0)))
        }],
        ..Default::default()
    };
    let (bytes, _) = wb
        .apply_edits_with_diff(&[set("B2", EditValue::Number(4.0))], &diff, opts)
        .unwrap();
    assert_eq!(
        part(&bytes, SHEET2),
        part(&signed, SHEET2).replace("<v>4400</v>", "<v>8</v>")
    );
    let saved = reopen(&bytes);
    assert!(saved.sheet_protection("요약").unwrap().protected);
    assert!(!saved.sheet_protection("예산").unwrap().protected);
    assert!(!saved.info().digitally_signed);
}

#[test]
fn view_meta_keeps_tab_order_visibility_and_active_tab() {
    use bitefoundry_xlsx::SheetVisibility;

    assert_eq!(open("budget_kr.xlsx").view_meta().active_tab, 0);
    for (state, visibility) in [
        ("hidden", SheetVisibility::Hidden),
        ("veryHidden", SheetVisibility::VeryHidden),
    ] {
        let bytes = synth(
            "budget_kr.xlsx",
            &[
                (
                    BOOK,
                    "<sheets>",
                    r#"<bookViews><workbookView activeTab="1"/><workbookView activeTab="0"/></bookViews><sheets>"#,
                ),
                (
                    BOOK,
                    r#"sheetId="1""#,
                    &format!(r#"sheetId="7" state="{state}""#),
                ),
            ],
        );
        let view = reopen(&bytes).view_meta();
        assert_eq!(view.active_tab, 1);
        assert_eq!(view.sheets[0].name, "예산");
        assert_eq!(view.sheets[0].sheet_id, 7);
        assert_eq!(view.sheets[0].visibility, visibility);
        assert_eq!(view.sheets[1].visibility, SheetVisibility::Visible);
    }
}

#[test]
fn inline_runs_survive_overwrite_clear_undo_redo_and_save() {
    let inline = "<is><r><rPr><b/></rPr><t>Bold</t></r><r><t> plain</t></r></is>";
    for edit in [
        set("A1", EditValue::Number(42.0)),
        clear("A1", ClearKind::All),
    ] {
        let mut wb = sheet_xml(&format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr">{inline}</c></row></sheetData></worksheet>"#
        ));
        let opts = EditOptions::default();
        let undo = wb
            .apply_in_memory(&[edit], &CalcDiff::default(), opts)
            .unwrap();
        let after = wb.get_cell("Sheet1", c("A1")).unwrap().value;
        assert!(!part(&wb.to_zip_bytes().unwrap(), SHEET1).contains(inline));
        let redo = replay(&mut wb, undo, opts);
        assert!(part(&wb.to_zip_bytes().unwrap(), SHEET1).contains(inline));
        let undo = replay(&mut wb, redo, opts);
        assert_eq!(wb.get_cell("Sheet1", c("A1")).unwrap().value, after);
        replay(&mut wb, undo, opts);
        wb.apply_in_memory(
            &[set("B1", EditValue::Bool(true))],
            &CalcDiff::default(),
            opts,
        )
        .unwrap();
        let bytes = wb.serialize_working_copy(opts).unwrap();
        assert!(part(&bytes, SHEET1).contains(inline));
        assert_eq!(
            reopen(&bytes).get_cell("Sheet1", c("A1")).unwrap().value,
            text("Bold plain")
        );
    }
}

#[test]
fn inline_inverse_cannot_replace_sibling_cells() {
    let mut wb = XlsxWorkbook::create_blank().unwrap();
    let mut u = update("A1", Some(text("x")));
    u.formula_write = FormulaWriteMode::WriteNormalized(
        r#"<inverse /><is><t>x</t></is></c><c r="B1"><is/>"#.into(),
    );
    let diff = CalcDiff {
        updates: vec![u],
        ..Default::default()
    };
    assert!(matches!(
        wb.apply_in_memory(
            &[set("A1", EditValue::Text("x".into()))],
            &diff,
            Default::default()
        ),
        Err(XlsxError::Xml { .. })
    ));
}

#[test]
fn format_only_undo_preserves_inline_runs_and_chain() {
    let src = synth(
        "budget_kr.xlsx",
        &[(
            SHEET1,
            r#"<c r="C2" s="1"><v>45678</v></c>"#,
            r#"<c r="C2" t="inlineStr" s="1"><is><r><rPr><b/></rPr><t>bold</t></r></is></c>"#,
        )],
    );
    let mut wb = reopen(&src);
    let undo = wb
        .apply_in_memory(
            &[clear("C2", ClearKind::Formats)],
            &Default::default(),
            Default::default(),
        )
        .unwrap();
    assert!(!undo.outcome.calc_chain_removed);
    assert!(part(&wb.to_zip_bytes().unwrap(), SHEET1).contains("<b/>"));
    let redo = replay(&mut wb, undo, Default::default());
    assert!(!redo.outcome.calc_chain_removed);
    let restored = wb.to_zip_bytes().unwrap();
    assert_eq!(part(&restored, SHEET1), part(&src, SHEET1));
    assert_raw_copied(&src, &restored, &[SHEET1]);
}

#[test]
fn blank_single_set_and_deferred_formula_use_public_entry_points() {
    let wb = XlsxWorkbook::create_blank().unwrap();
    let (bytes, _) = wb
        .apply_edits_bytes(&[set("D99", EditValue::Number(42.0))], Default::default())
        .unwrap();
    assert_eq!(
        reopen(&bytes).get_cell("Sheet1", c("D99")).unwrap().value,
        num(42.0)
    );
    let deferred = CalcDiff {
        deferred: true,
        ..Default::default()
    };
    let (bytes, outcome) = wb
        .apply_edits_with_diff(
            &[set("D99", EditValue::Formula("=1+1".into()))],
            &deferred,
            Default::default(),
        )
        .unwrap();
    assert!(outcome.deferred_recalc);
    assert!(part(&bytes, BOOK).contains(r#"<calcPr fullCalcOnLoad="1"/>"#));
    assert!(part(&bytes, SHEET1).contains("<f>1+1</f></c>"));

    let (bytes, outcome) = wb
        .apply_edits_bytes(
            &[set("D99", EditValue::Formula("=1+1".into()))],
            Default::default(),
        )
        .unwrap();
    #[cfg(feature = "calc")]
    {
        assert!(!outcome.deferred_recalc);
        let cell = reopen(&bytes).get_cell("Sheet1", c("D99")).unwrap();
        assert_eq!(cell.value, num(2.0));
        assert_eq!(cell.formula.as_deref(), Some("1+1"));
    }
    #[cfg(not(feature = "calc"))]
    {
        assert!(outcome.deferred_recalc);
        assert!(part(&bytes, BOOK).contains(r#"<calcPr fullCalcOnLoad="1"/>"#));
        assert!(part(&bytes, SHEET1).contains("<f>1+1</f></c>"));
    }
}

#[cfg(feature = "calc")]
#[test]
fn batch_eval_formula_and_dynamic_array_round_trip() {
    let wb = XlsxWorkbook::create_blank().unwrap();
    let (bytes, outcome) = wb
        .apply_edits_bytes(
            &[
                set("A1", EditValue::Number(1200.0)),
                set("A2", EditValue::Formula("=A1*2".into())),
                set("B2", EditValue::Formula("=SEQUENCE(3,2)".into())),
            ],
            Default::default(),
        )
        .unwrap();
    assert!(!outcome.deferred_recalc);
    let wb2 = reopen(&bytes);
    assert_eq!(wb2.get_cell("Sheet1", c("A2")).unwrap().value, num(2400.0));
    assert_eq!(wb2.get_cell("Sheet1", c("B2")).unwrap().value, num(1.0));
    assert_eq!(wb2.get_cell("Sheet1", c("C2")).unwrap().value, num(2.0));
    assert_eq!(wb2.get_cell("Sheet1", c("B4")).unwrap().value, num(5.0));
    assert_eq!(wb2.get_cell("Sheet1", c("C4")).unwrap().value, num(6.0));
    assert!(part(&bytes, "xl/metadata.xml").contains("XLDAPR"));

    let (shrunk, _) = wb2
        .apply_edits_bytes(
            &[set("B2", EditValue::Formula("=SEQUENCE(2,1)".into()))],
            Default::default(),
        )
        .unwrap();
    let wb3 = reopen(&shrunk);
    assert_eq!(wb3.get_cell("Sheet1", c("B2")).unwrap().value, num(1.0));
    assert_eq!(wb3.get_cell("Sheet1", c("B3")).unwrap().value, num(2.0));
    assert_eq!(
        wb3.get_cell("Sheet1", c("C2")).unwrap().value,
        CellValue::Empty
    );
    assert_eq!(
        wb3.get_cell("Sheet1", c("B4")).unwrap().value,
        CellValue::Empty
    );
    assert_eq!(
        wb3.get_cell("Sheet1", c("C4")).unwrap().value,
        CellValue::Empty
    );
}

#[test]
fn cse_clear_undo_redo_covers_unstored_followers() {
    let mut wb = sheet_xml(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="1"><f t="array" ref="A1:A10">B1:B10</f><v>3</v></c></row></sheetData></worksheet>"#,
    );
    let original = part(wb.source_bytes(), SHEET1);
    let opts = EditOptions::default();
    let undo = wb
        .apply_in_memory(
            &[clear("A1:A10", ClearKind::All)],
            &Default::default(),
            opts,
        )
        .unwrap();
    let redo = replay(&mut wb, undo, opts);
    assert_eq!(part(&wb.to_zip_bytes().unwrap(), SHEET1), original);
    replay(&mut wb, redo, opts);
    assert_eq!(wb.info().sheets[0].cell_count, 0);
}

#[test]
fn part_delta_replays_against_current_package_and_rolls_back_failed_reload() {
    use std::collections::BTreeMap;
    let mut wb = XlsxWorkbook::create_blank().unwrap();
    let original = wb.source_bytes().to_vec();
    let book = part(&original, BOOK);
    let sheet = part(&original, SHEET1);
    let new_sheet = sheet.replace(
        "<sheetData/>",
        r#"<sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>"#,
    );
    let new_book = book.replace("Sheet1", "Data");
    let extra = "xl/extra.xml";
    let styles = "xl/styles.xml";
    let replay = BatchReplay::PartDelta {
        before: BTreeMap::from([
            (BOOK.into(), Some(book.into_bytes())),
            (SHEET1.into(), Some(sheet.into_bytes())),
            (styles.into(), Some(part(&original, styles).into_bytes())),
            (extra.into(), None),
        ]),
        after: BTreeMap::from([
            (BOOK.into(), Some(new_book.into_bytes())),
            (SHEET1.into(), Some(new_sheet.into_bytes())),
            (styles.into(), None),
            (extra.into(), Some(b"<extra/>".to_vec())),
        ]),
        stripped_signatures: false,
    };
    let BatchReplay::PartDelta {
        before,
        after,
        stripped_signatures,
    } = replay
    else {
        unreachable!()
    };
    wb.apply_part_delta(&after, stripped_signatures).unwrap();
    assert_eq!(wb.sheet_names(), ["Data"]);
    assert_eq!(wb.get_cell("Data", c("A1")).unwrap().value, num(42.0));
    let current = wb.to_zip_bytes().unwrap();
    assert_eq!(part(&current, extra), "<extra/>");
    assert!(wb.has_importer_incompatible_layout());
    assert_raw_copied(&original, &current, &[BOOK, SHEET1, styles, extra]);
    wb.apply_part_delta(&after, false).unwrap();
    assert_eq!(wb.to_zip_bytes().unwrap(), current);
    let broken = BTreeMap::from([
        (SHEET1.into(), Some(b"<worksheet>".to_vec())),
        (extra.into(), None),
    ]);
    assert!(wb.apply_part_delta(&broken, false).is_err());
    assert_eq!(wb.to_zip_bytes().unwrap(), current);
    assert_eq!(wb.source_bytes(), original);
    assert_eq!(wb.get_cell("Data", c("A1")).unwrap().value, num(42.0));
    wb.apply_part_delta(&before, false).unwrap();
    assert_eq!(wb.sheet_names(), ["Sheet1"]);
    assert!(!wb.has_importer_incompatible_layout());
    let restored = wb.to_zip_bytes().unwrap();
    assert_eq!(part(&restored, styles), part(&original, styles));
    assert!(!raw_entries(&restored).iter().any(|e| e.name == extra));
    wb.apply_part_delta(&after, false).unwrap();
    assert_eq!(wb.get_cell("Data", c("A1")).unwrap().value, num(42.0));
}

#[test]
fn part_delta_signature_strip_requires_opt_in_again_after_undo() {
    let mut wb = XlsxWorkbook::create_blank().unwrap();
    let sig = "_xmlsignatures/sig.xml".to_owned();
    let before = [(sig.clone(), Some(b"<Signature/>".to_vec()))].into();
    let after = [(sig, None)].into();
    for _ in 0..2 {
        wb.apply_part_delta(&before, false).unwrap();
        assert!(wb.info().digitally_signed && wb.has_overlay());
        let base = wb.source_bytes().to_vec();
        // a signed view is never exported; the refusal names the signature it still holds
        let refusal = wb.to_zip_bytes().unwrap_err().to_string();
        assert!(refusal.contains("_xmlsignatures/sig.xml"), "{refusal}");
        assert!(matches!(
            wb.apply_part_delta(&after, false),
            Err(XlsxError::Opc(bitefoundry_opc::OpcError::DigitallySigned(
                _
            )))
        ));
        assert!(wb.info().digitally_signed);
        assert_eq!(wb.to_zip_bytes().unwrap_err().to_string(), refusal);
        assert_eq!(wb.source_bytes(), base);
        wb.apply_part_delta(&after, true).unwrap();
        assert!(!wb.info().digitally_signed);
    }
}

#[test]
fn worksheet_and_table_metadata_use_real_tab_indices_and_filter_owners() {
    use bitefoundry_xlsx::{
        FilterColumnRule, FilterOp, FilterOwner, FreezePane, SortKey, StyleColor,
    };
    let mut wb = XlsxWorkbook::create_blank().unwrap();
    let book = part(wb.source_bytes(), BOOK)
        .replace(
            "<sheets>",
            r#"<sheets><sheet name="Chart" sheetId="17" r:id="chart"/>"#,
        )
        .replace(
            "</sheets>",
            r#"</sheets><definedNames>
        <definedName name="Local" localSheetId="1" hidden="true">Sheet1!$B$2</definedName>
        <definedName name="Global">1&lt;2</definedName></definedNames>"#,
        );
    let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let links = part(wb.source_bytes(),RELS).replace("</Relationships>", &format!(r#"<Relationship Id="chart" Type="{rel}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>"#));
    let sheet = format!(
        r#"<worksheet xmlns="{ns}" xmlns:r="{rel}">
    <sheetPr><tabColor theme="3" tint="-0.25"/></sheetPr>
    <sheetViews><sheetView><pane ySplit="2.0" xSplit="1" state="frozenSplit" topLeftCell="B3"/></sheetView>
    <sheetView><pane ySplit="9" state="frozen"/></sheetView></sheetViews>
    <cols><col min="2" max="4" width="14.25" outlineLevel="1" hidden="1"/></cols>
    <sheetData><row ht="12.5" outlineLevel="2" collapsed="1"/></sheetData>
    <sheetProtection sheet="1" formatColumns="0" insertColumns="0" objects="1" scenarios="true"/>
    <autoFilter ref="B1:D5"><filterColumn colId="0"><filters blank="1"><filter val="A&amp;B"/></filters></filterColumn>
    <sortState ref="B2:D5" caseSensitive="1"><sortCondition descending="1" ref="D2:D5"/></sortState></autoFilter>
    <mergeCells><mergeCell ref="F2:G3"/></mergeCells>
    <tableParts count="1"><tablePart r:id="t"/></tableParts></worksheet>"#
    );
    let table_rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
    <Relationship Id="t" Type="{rel}/table" Target="../tables/table7.xml"/>
    <Relationship Id="ext" Type="{rel}/table" TargetMode="External" Target="https://example.invalid/table.xml"/></Relationships>"#
    );
    let table = format!(
        r#"<table xmlns="{ns}" ref="E6:G12" headerRowCount="1" totalsRowCount="1">
    <autoFilter ref="E6:G11"><filterColumn colId="0"><customFilters and="1">
    <customFilter operator="greaterThan" val="2"/><customFilter operator="lessThanOrEqual" val="8"/>
    </customFilters></filterColumn></autoFilter><sortState ref="E7:G11"><sortCondition ref="F7:F11"/></sortState></table>"#
    );
    let parts = [
        (BOOK, book),
        (RELS, links),
        (SHEET1, sheet),
        ("xl/worksheets/_rels/sheet1.xml.rels", table_rels),
        ("xl/tables/table7.xml", table),
        (
            "xl/chartsheets/sheet1.xml",
            format!(r#"<chartsheet xmlns="{ns}"/>"#),
        ),
    ]
    .into_iter()
    .map(|(name, xml)| (name.to_owned(), Some(xml.into_bytes())))
    .collect();
    wb.apply_part_delta(&parts, false).unwrap();
    let view = wb.view_meta();
    assert_eq!(
        (view.total_tabs, view.sheets.len(), wb.next_sheet_id()),
        (2, 1, 18)
    );
    assert_eq!(view.defined_names[0].local_sheet_id, Some(1));
    assert!(view.defined_names[0].hidden);
    assert_eq!(view.defined_names[0].formula, "Sheet1!$B$2");
    assert_eq!(view.defined_names[1].formula, "1<2");
    assert_eq!(view.defined_names[1].local_sheet_id, None);
    let meta = &view.sheets[0];
    assert_eq!(meta.workbook_tab_index, 1);
    assert_eq!(
        meta.tab_color,
        Some(StyleColor::Theme {
            theme: 3,
            tint: Some(-0.25)
        })
    );
    assert_eq!(
        meta.freeze,
        Some(FreezePane {
            rows: 2,
            cols: 1,
            top_left: Some(c("B3"))
        })
    );
    assert_eq!(meta.merges, [CellRange::parse("F2:G3").unwrap()]);
    assert_eq!(meta.col_widths[&4], 14.25);
    assert_eq!(meta.col_outline[&2], (1, false));
    assert!(meta.hidden_cols.contains(&3));
    assert_eq!(meta.row_heights[&1], 12.5);
    assert_eq!(meta.row_outline[&1], (2, true));
    let p = wb.sheet_protection("Sheet1").unwrap();
    assert!(p.protected && p.objects && p.scenarios && p.format_rows && p.delete_columns);
    assert!(!p.format_columns && !p.insert_columns);
    assert_eq!(meta.auto_filters.len(), 2);
    let f = &meta.auto_filters[0];
    assert_eq!(f.owner, FilterOwner::Worksheet);
    assert_eq!(
        f.columns[0].rule,
        FilterColumnRule::Values {
            values: vec!["A&B".into()],
            include_blank: true
        }
    );
    let sort = f.sort_state.as_ref().unwrap();
    assert!(sort.case_sensitive);
    assert_eq!(
        sort.keys,
        [SortKey {
            col_offset: 2,
            descending: true
        }]
    );
    let f = &meta.auto_filters[1];
    assert_eq!(f.owner, FilterOwner::Table { rel_id: "t".into() });
    assert_eq!((f.header_row_count, f.totals_row_count), (1, 1));
    assert_eq!(
        f.columns[0].rule,
        FilterColumnRule::Custom {
            and: true,
            predicates: vec![
                (FilterOp::GreaterThan, "2".into()),
                (FilterOp::LessThanOrEqual, "8".into())
            ]
        }
    );
    assert_eq!(
        f.sort_state.as_ref().unwrap().keys,
        [SortKey {
            col_offset: 1,
            descending: false
        }]
    );
}

#[test]
fn error_edits_survive_replay_and_invalid_pane_edits_are_atomic() {
    let mut wb = XlsxWorkbook::create_blank().unwrap();
    let opts = EditOptions::default();
    let error = set("A1", EditValue::Error("#DIV/0!".into()));
    let invalid_pane = XlsxEdit::Freeze(bitefoundry_xlsx::PaneEdit::Freeze {
        sheet_id: 1,
        rows: CellCoord::MAX_ROW,
        cols: 0,
    });
    let before = wb.source_bytes().to_vec();
    assert!(matches!(
        wb.apply_in_memory(
            &[error.clone(), invalid_pane.clone()],
            &CalcDiff::default(),
            opts
        ),
        Err(XlsxError::BatchError { index: 2, .. })
    ));
    assert!(wb
        .apply_edits_bytes(&[set("A1", EditValue::Error("bogus".into()))], opts)
        .is_err());
    assert!(!wb.has_overlay());
    assert_eq!(wb.source_bytes(), before);
    #[cfg(feature = "calc")]
    {
        use bitefoundry_xlsx::calc::CalcSession;
        let mut calc = CalcSession::open(&wb).unwrap();
        assert!(matches!(
            calc.apply_edits_and_evaluate(&wb, &[invalid_pane]),
            Err(XlsxError::BatchError { index: 1, .. })
        ));
        let diff = calc
            .apply_edits_and_evaluate(
                &wb,
                &[error.clone(), set("B1", EditValue::Formula("A1+1".into()))],
            )
            .unwrap();
        assert!(diff
            .updates
            .iter()
            .any(|u| u.coord == c("B1") && u.value == Some(CellValue::Error("#DIV/0!".into()))));
    }
    wb.apply_in_memory(&[error], &CalcDiff::default(), opts)
        .unwrap();
    let undo = wb
        .apply_in_memory(&[set("A1", EditValue::Empty)], &CalcDiff::default(), opts)
        .unwrap();
    replay(&mut wb, undo, opts);
    assert_eq!(
        wb.get_cell("Sheet1", c("A1")).unwrap().value,
        CellValue::Error("#DIV/0!".into())
    );
    assert!(part(&wb.to_zip_bytes().unwrap(), SHEET1).contains(r#"t="e"><v>#DIV/0!</v>"#));
}

mod wave3 {
    use super::*;
    use bitefoundry_xlsx::{
        AxisEdit, FilterColumnRule, FilterEdit, FilterOwner, FindMode, FindQuery, FindScope,
        MergeEdit, NameEdit, PaneEdit, PatchField, SheetEdit, SortEdit, SortKey, StylePatch,
    };

    const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const NOTES: &str = "xl/comments1.xml";
    const LINKS: &str = "xl/worksheets/_rels/sheet1.xml.rels";
    const STYLES: &str = "xl/styles.xml";

    fn range(r: &str) -> CellRange {
        CellRange::parse(r).unwrap()
    }
    fn grid(rows: &str, extra: &str) -> XlsxWorkbook {
        sheet_xml(&format!(
            r#"<worksheet xmlns="{NS}" xmlns:r="{REL}"><sheetData>{rows}</sheetData>{extra}</worksheet>"#
        ))
    }
    fn replace(wb: &mut XlsxWorkbook, parts: &[(&str, &str)]) {
        wb.apply_part_delta(
            &parts
                .iter()
                .map(|(p, x)| (p.to_string(), Some(x.as_bytes().to_vec())))
                .collect(),
            false,
        )
        .unwrap()
    }
    fn insert(at: u32, count: u32) -> XlsxEdit {
        XlsxEdit::Rows(AxisEdit::Insert {
            sheet_id: 1,
            at,
            count,
        })
    }
    fn bold(r: &str) -> XlsxEdit {
        XlsxEdit::Format {
            sheet_id: 1,
            range: range(r),
            patch: StylePatch {
                bold: PatchField::Set(true),
                ..Default::default()
            },
        }
    }
    fn freeze() -> XlsxEdit {
        XlsxEdit::Freeze(PaneEdit::Freeze {
            sheet_id: 1,
            rows: 1,
            cols: 0,
        })
    }
    fn cell(wb: &XlsxWorkbook, a: &str) -> bitefoundry_xlsx::CellData {
        wb.get_cell("Sheet1", c(a)).unwrap()
    }
    fn apply_batch(wb: &mut XlsxWorkbook, edits: &[XlsxEdit]) -> AppliedBatch {
        wb.apply_in_memory(edits, &CalcDiff::default(), Default::default())
            .unwrap()
    }
    fn snapshot(wb: &XlsxWorkbook) -> std::collections::BTreeMap<String, Vec<u8>> {
        let pkg = OpcPackage::from_bytes(wb.to_zip_bytes().unwrap(), Default::default()).unwrap();
        pkg.entry_names()
            .iter()
            .map(|p| (p.clone(), pkg.read_part(p).unwrap()))
            .collect()
    }
    // Compare all payloads in both directions, including removed and added parts.
    fn round_trip(wb: &mut XlsxWorkbook, edits: &[XlsxEdit]) {
        let original = snapshot(wb);
        let batch = apply_batch(wb, edits);
        let updated = snapshot(wb);
        let BatchReplay::PartDelta {
            before,
            after,
            stripped_signatures,
        } = batch.replay
        else {
            panic!("expected part delta")
        };
        assert_eq!(
            before.keys().collect::<Vec<_>>(),
            after.keys().collect::<Vec<_>>()
        );
        for (name, old) in &before {
            assert_ne!(old, &after[name]);
            assert_eq!(original.get(name), old.as_ref());
            assert_eq!(updated.get(name), after[name].as_ref());
        }
        wb.apply_part_delta(&before, false).unwrap();
        assert_eq!(snapshot(wb), original);
        wb.apply_part_delta(&after, stripped_signatures).unwrap();
        assert_eq!(snapshot(wb), updated);
    }

    #[test]
    fn sequential_rows_styles_and_delete() {
        let mut wb = grid(
            r#"<row r="2"><c r="A2"><v>7</v></c><c r="B2"><v>9</v></c></row>"#,
            "",
        );
        round_trip(&mut wb, &[bold("B2"), clear("B2", ClearKind::Formats)]);
        assert_eq!(cell(&wb, "B2").style_index, None);
        assert_eq!(cell(&wb, "B2").value, num(9.));
        round_trip(&mut wb, &[clear("B2", ClearKind::Formats), bold("B2")]);
        assert!(cell(&wb, "B2").style_index.is_some());
        round_trip(&mut wb, &[insert(2, 1), set("A2", EditValue::Number(42.))]);
        assert_eq!(cell(&wb, "A2").value, num(42.));
        assert_eq!(cell(&wb, "A3").value, num(7.));
        round_trip(
            &mut wb,
            &[XlsxEdit::Rows(AxisEdit::Delete {
                sheet_id: 1,
                at: 2,
                count: 1,
            })],
        );
        assert_eq!(cell(&wb, "A2").value, num(7.));
    }

    #[test]
    fn live_sheet_id_and_atomic_failure() {
        let mut wb = XlsxWorkbook::create_blank().unwrap();
        let id = wb.next_sheet_id();
        let add = XlsxEdit::Sheet(SheetEdit::Add {
            name: "Data".into(),
            after_sheet_id: Some(1),
            sheet_id: Some(id),
        });
        let edit = XlsxEdit::Set {
            sheet_id: id,
            coord: c("A1"),
            value: EditValue::Number(15.),
        };
        round_trip(
            &mut wb,
            &[
                add,
                edit.clone(),
                set("B1", EditValue::Formula("Data!A1+2".into())),
            ],
        );
        assert_eq!(wb.get_cell("Data", c("A1")).unwrap().value, num(15.));
        #[cfg(feature = "calc")]
        assert_eq!(cell(&wb, "B1").value, num(17.));
        let delete = XlsxEdit::Sheet(SheetEdit::Delete { sheet_id: id });
        let bad = [delete.clone(), edit];
        let (base, original) = (wb.source_bytes().to_vec(), wb.to_zip_bytes().unwrap());
        let dst = scratch("wave3_atomic").join("test.xlsx");
        fs::write(&dst, &original).unwrap();
        assert!(matches!(
            wb.apply_in_memory(&bad, &Default::default(), Default::default()),
            Err(XlsxError::BatchError { index: 2, .. })
        ));
        assert!(wb.apply_edits_save(&dst, &bad, Default::default()).is_err());
        assert_eq!(fs::read(&dst).unwrap(), original);
        assert_eq!(wb.to_zip_bytes().unwrap(), original);
        assert_eq!(wb.source_bytes(), base);
        round_trip(
            &mut wb,
            &[XlsxEdit::Sheet(SheetEdit::Rename {
                sheet_id: id,
                new_name: "Renamed".into(),
            })],
        );
        assert!(cell(&wb, "B1").formula.unwrap().contains("Renamed"));
        round_trip(&mut wb, &[delete]);
        assert!(cell(&wb, "B1").formula.unwrap().contains("#REF!"));
        assert_eq!(wb.sheet_names(), ["Sheet1"]);
    }

    #[test]
    fn merge_data_loss_and_confirmed_replay() {
        let mut wb = grid(
            r#"<row r="1"><c r="B1"><v>4</v></c><c r="C1"><f>1+1</f><v>2</v></c></row>"#,
            "",
        );
        let merge = |allow_data_loss| {
            XlsxEdit::Merge(MergeEdit::Merge {
                sheet_id: 1,
                range: range("A1:C1"),
                allow_data_loss,
            })
        };
        let err = wb
            .apply_in_memory(
                &[freeze(), merge(false)],
                &Default::default(),
                Default::default(),
            )
            .unwrap_err();
        assert!(
            matches!(err,XlsxError::MergeDataLoss{index:2,losing_coords,..} if losing_coords==[c("B1"),c("C1")])
        );
        assert!(wb.view_meta().sheets[0].freeze.is_none());
        round_trip(&mut wb, &[merge(true)]);
        assert_eq!(cell(&wb, "B1").value, CellValue::Empty);
        assert_eq!(cell(&wb, "C1").formula, None);
    }

    #[test]
    fn sort_uses_live_keys_and_coordinates() {
        let rows = r#"<row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>30</v></c></row>
        <row r="3"><c r="A3"><v>1</v></c><c r="B3"><v>10</v></c></row>
        <row r="4"><c r="A4"><v>2</v></c><c r="B4"><v>20</v></c></row>"#;
        let sort = XlsxEdit::Sort(SortEdit {
            sheet_id: 1,
            range: range("A2:C4"),
            has_header: false,
            case_sensitive: false,
            owner: FilterOwner::Worksheet,
            keys: vec![SortKey {
                col_offset: 0,
                descending: false,
            }],
        });
        let mut wb = grid(rows, "");
        round_trip(&mut wb, &[sort.clone(), set("B2", EditValue::Number(5.))]);
        for (a, n) in [("A2", 1.), ("B2", 5.), ("B4", 30.)] {
            assert_eq!(cell(&wb, a).value, num(n));
        }
        let mut wb = grid(rows, "");
        round_trip(&mut wb, &[set("A2", EditValue::Number(0.)), sort]);
        for (a, n) in [("A2", 0.), ("B2", 30.), ("B4", 20.)] {
            assert_eq!(cell(&wb, a).value, num(n));
        }
    }

    #[test]
    fn style_bootstrap_and_rich_text() {
        let mut wb = grid(
            r#"<row r="1"><c r="A1" t="inlineStr"><is><r><rPr><i/></rPr><t>Rich</t></r></is></c></row>"#,
            "",
        );
        let mut patch = PackagePatch::default();
        let links = part(wb.source_bytes(), RELS);
        let id = bitefoundry_opc::parse_relationships(RELS, links.as_bytes())
            .unwrap()
            .into_iter()
            .find(|r| r.rel_type.ends_with("/styles"))
            .unwrap()
            .id;
        patch
            .remove(STYLES)
            .replace(
                RELS,
                bitefoundry_opc::remove_relationship_by_id(links.as_bytes(), &id)
                    .unwrap()
                    .unwrap(),
            )
            .replace(
                TYPES,
                bitefoundry_opc::remove_content_type_override(
                    part(wb.source_bytes(), TYPES).as_bytes(),
                    STYLES,
                )
                .unwrap()
                .unwrap(),
            );
        wb = reopen(
            &OpcPackage::from_bytes(wb.source_bytes().to_vec(), Default::default())
                .unwrap()
                .save_patched_to_bytes(&patch)
                .unwrap(),
        );
        round_trip(&mut wb, &[bold("A1:J100")]);
        assert_eq!(wb.info().sheets[0].cell_count, 1000);
        assert_eq!(cell(&wb, "A1").style_index, cell(&wb, "J100").style_index);
        assert!(cell(&wb, "A1").style_index.is_some());
        assert_eq!(cell(&wb, "A1").value, text("Rich"));
        let zip = wb.to_zip_bytes().unwrap();
        let x = part(&zip, SHEET1);
        assert!(x.contains("<i/>") && x.contains("<b"));
        assert!(part(&zip, RELS).contains("/styles"));
        assert!(part(&zip, TYPES).contains("/xl/styles.xml"));
    }

    fn linked_grid() -> XlsxWorkbook {
        let mut wb = grid(
            r#"<row r="2"><c r="B2"><v>4</v></c></row><row r="4"><c r="C4"><v>9</v></c></row>
        <row r="6"><c r="B6"><f>SUM($B$2:$B$5)</f><v>4</v></c></row>"#,
            r#"<autoFilter ref="A1:C5"/><conditionalFormatting sqref="B2:B5"><cfRule type="expression" priority="1"><formula>B2&gt;2</formula></cfRule></conditionalFormatting>
        <dataValidations count="1"><dataValidation sqref="C4 D4"/></dataValidations><hyperlinks><hyperlink ref="C4" location="A1"/></hyperlinks>"#,
        );
        let links = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="notes" Type="{REL}/comments" Target="../comments1.xml"/></Relationships>"#
        );
        let comments = format!(
            r#"<comments xmlns="{NS}"><authors><author>A</author></authors><commentList><comment ref="C4" authorId="0"><text><t>note</t></text></comment></commentList></comments>"#
        );
        replace(&mut wb, &[(LINKS, &links), (NOTES, &comments)]);
        wb
    }
    #[test]
    fn worked_example_and_multipart_clear() {
        let mut wb = linked_grid();
        round_trip(&mut wb, &[insert(4, 2)]);
        assert_eq!(cell(&wb, "B8").formula.as_deref(), Some("SUM($B$2:$B$7)"));
        assert_eq!(
            wb.view_meta().sheets[0].auto_filters[0].range,
            range("A1:C7")
        );
        let zip = wb.to_zip_bytes().unwrap();
        assert!(part(&zip, SHEET1).contains(r#"sqref="B2:B7""#));
        assert!(part(&zip, NOTES).contains(r#"ref="C6""#));
        let mut wb = linked_grid();
        round_trip(&mut wb, &[clear("B2", ClearKind::Formats)]);
        assert!(part(&wb.to_zip_bytes().unwrap(), SHEET1).contains(r#"sqref="B3:B5""#));
        round_trip(&mut wb, &[clear("B3:C5", ClearKind::All)]);
        let zip = wb.to_zip_bytes().unwrap();
        let x = part(&zip, SHEET1);
        assert!(!x.contains("conditionalFormatting") && !x.contains("<hyperlink ref="));
        assert!(x.contains(r#"sqref="D4""#));
        assert!(!part(&zip, NOTES).contains("note"));
        assert_eq!(cell(&wb, "C4").value, CellValue::Empty);
    }

    fn filter() -> XlsxEdit {
        XlsxEdit::Filter(FilterEdit::SetColumn {
            sheet_id: 1,
            owner: FilterOwner::Worksheet,
            col_offset: 0,
            rule: FilterColumnRule::Values {
                values: vec!["1".into()],
                include_blank: false,
            },
        })
    }
    fn subtotal(code: u32) -> XlsxWorkbook {
        grid(
            &format!(
                r#"<row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row>
        <row r="4" hidden="1"><c r="A4"><v>1</v></c></row><row r="5"><c r="A5"><f>SUBTOTAL({code},A2:A4)</f><v>3</v></c></row>"#
            ),
            r#"<autoFilter ref="A1:A4"/>"#,
        )
    }
    #[test]
    fn filters_preserve_manual_rows() {
        let mut wb = subtotal(109);
        round_trip(&mut wb, &[filter()]);
        assert_eq!(wb.view_meta().sheets[0].hidden_rows, [3, 4].into());
        #[cfg(feature = "calc")]
        assert_eq!(cell(&wb, "A5").value, num(1.));
        #[cfg(not(feature = "calc"))]
        assert_eq!(cell(&wb, "A5").value, CellValue::Empty);
        round_trip(
            &mut wb,
            &[XlsxEdit::Filter(FilterEdit::ClearAllColumns {
                sheet_id: 1,
                owner: FilterOwner::Worksheet,
            })],
        );
        assert_eq!(wb.view_meta().sheets[0].hidden_rows, [4].into());
        #[cfg(feature = "calc")]
        assert_eq!(cell(&wb, "A5").value, num(3.));
    }
    #[cfg(feature = "calc")]
    #[test]
    fn unsupported_visibility_defers_without_mutating_warm_session() {
        let mut wb = subtotal(9);
        let mut session = bitefoundry_xlsx::calc::CalcSession::open(&wb).unwrap();
        let bytes = wb.source_bytes().to_vec();
        assert!(matches!(
            session.apply_edits_and_evaluate(&wb, &[filter()]),
            Err(XlsxError::UncomputableFormula { .. })
        ));
        assert!(matches!(
            wb.apply_edits_bytes(&[filter()], Default::default()),
            Err(XlsxError::UncomputableFormula { .. })
        ));
        assert!(!wb.has_overlay());
        assert_eq!(bytes, wb.source_bytes());
        let batch = wb
            .apply_in_memory(
                &[filter()],
                &CalcDiff {
                    deferred: true,
                    ..Default::default()
                },
                Default::default(),
            )
            .unwrap();
        assert!(batch.outcome.deferred_recalc);
        assert!(part(&wb.to_zip_bytes().unwrap(), BOOK).contains("fullCalcOnLoad"));
    }

    fn query(text: &str, mode: FindMode) -> FindQuery {
        FindQuery {
            scope: FindScope::Workbook,
            text: text.into(),
            mode,
            case_sensitive: false,
            whole_cell: false,
        }
    }
    #[test]
    fn protected_actions_and_hidden_formulas() {
        let mut wb = grid(
            r#"<row r="1"><c r="A1"><f>123+1</f><v>124</v></c></row>"#,
            "",
        );
        apply_batch(
            &mut wb,
            &[XlsxEdit::Format {
                sheet_id: 1,
                range: range("A1"),
                patch: StylePatch {
                    hidden: PatchField::Set(true),
                    locked: PatchField::Set(false),
                    ..Default::default()
                },
            }],
        );
        let zip = wb.to_zip_bytes().unwrap();
        let sheet = part(&zip, SHEET1).replace(
            "</worksheet>",
            r#"<sheetProtection sheet="1" formatCells="0" formatRows="0"/></worksheet>"#,
        );
        let book = part(&zip, BOOK).replace(
            "<sheets>",
            r#"<workbookProtection lockStructure="1"/><sheets>"#,
        );
        replace(&mut wb, &[(SHEET1, &sheet), (BOOK, &book)]);
        assert!(!wb.is_cell_locked("Sheet1", c("A1")).unwrap());
        assert!(cell(&wb, "A1").formula.is_none());
        let f = query("123", FindMode::Formulas);
        assert!(wb.find_cells(&f).unwrap().is_empty());
        assert!(wb.plan_replace(&f, "x").unwrap().edits.is_empty());
        let plan = wb
            .plan_replace(&query("124", FindMode::Values), "x")
            .unwrap();
        assert_eq!(plan.skipped_formulas, 1);
        assert!(plan.edits.is_empty());
        let opts = Default::default();
        wb.apply_edits_bytes(
            &[
                bold("B1"),
                XlsxEdit::Rows(AxisEdit::Resize {
                    sheet_id: 1,
                    start: 1,
                    end: 1,
                    size: 20.,
                }),
            ],
            opts,
        )
        .unwrap();
        assert!(matches!(
            wb.apply_edits_bytes(&[insert(1, 1)], opts),
            Err(XlsxError::ProtectedSheet { .. })
        ));
        assert!(matches!(
            wb.apply_edits_bytes(
                &[XlsxEdit::Sheet(SheetEdit::Rename {
                    sheet_id: 1,
                    new_name: "New".into()
                })],
                opts
            ),
            Err(XlsxError::ProtectedWorkbook)
        ));
    }
    #[test]
    fn mixed_force_unprotect_leaves_downstream_locked() {
        let p = r#"</sheetData><sheetProtection sheet="1"/>"#;
        let wb = reopen(&synth(
            "budget_kr.xlsx",
            &[(SHEET1, "</sheetData>", p), (SHEET2, "</sheetData>", p)],
        ));
        let (bytes, _) = wb
            .apply_edits_bytes(
                &[bold("B2"), set("B2", EditValue::Number(5.))],
                EditOptions {
                    force_unprotect: true,
                    ..Default::default()
                },
            )
            .unwrap();
        let wb = reopen(&bytes);
        assert!(!wb.sheet_protection("예산").unwrap().protected);
        assert!(wb.sheet_protection("요약").unwrap().protected);
        #[cfg(feature = "calc")]
        assert_eq!(
            wb.get_cell("요약", c("B2")).unwrap().value,
            num(3005. * 1.1)
        );
    }
    #[test]
    fn signature_strip_in_delta() {
        let mut wb = XlsxWorkbook::create_blank().unwrap();
        replace(&mut wb, &[("_xmlsignatures/sig1.xml", "<Signature/>")]);
        assert!(wb.info().digitally_signed);
        assert!(wb
            .apply_edits_bytes(&[freeze()], Default::default())
            .is_err());
        let strip = EditOptions {
            strip_signatures: true,
            ..Default::default()
        };
        let mut copy = wb.duplicate().unwrap();
        let batch = wb
            .apply_in_memory(&[freeze()], &Default::default(), strip)
            .unwrap();
        let stripped = snapshot(&wb);
        let BatchReplay::PartDelta {
            before,
            after,
            stripped_signatures,
        } = batch.replay
        else {
            panic!()
        };
        assert!(stripped_signatures);
        assert_eq!(
            before["_xmlsignatures/sig1.xml"].as_deref(),
            Some(b"<Signature/>".as_slice())
        );
        assert_eq!(after["_xmlsignatures/sig1.xml"], None);
        // Undo restores the signed view, which is neither exported nor edited without consent.
        wb.apply_part_delta(&before, false).unwrap();
        assert!(wb.info().digitally_signed && wb.view_meta().sheets[0].freeze.is_none());
        assert!(matches!(
            wb.to_zip_bytes(),
            Err(XlsxError::Opc(bitefoundry_opc::OpcError::DigitallySigned(
                _
            )))
        ));
        assert!(wb.apply_part_delta(&after, false).is_err());
        assert!(wb.info().digitally_signed);
        // Stripping the restored view again records the same parts as the first strip did.
        let again = wb
            .duplicate()
            .unwrap()
            .apply_in_memory(&[freeze()], &Default::default(), strip)
            .unwrap();
        assert!(matches!(&again.replay, BatchReplay::PartDelta { before: b, .. } if *b == before));
        copy.apply_in_memory(&[freeze()], &Default::default(), strip)
            .unwrap();
        wb.apply_part_delta(&after, true).unwrap();
        assert!(!wb.info().digitally_signed);
        assert_eq!(snapshot(&wb), stripped);
        assert_eq!(snapshot(&copy), stripped);
    }
    #[test]
    fn view_and_styles_keep_chain_even_in_1904() {
        let wb = open("budget_date1904.xlsx");
        let (bytes, out) = wb
            .apply_edits_bytes(&[bold("A1"), freeze()], Default::default())
            .unwrap();
        assert!(!out.deferred_recalc && !out.calc_chain_removed && out.recalculated.is_empty());
        assert_eq!(
            part(&bytes, "xl/calcChain.xml"),
            part(wb.source_bytes(), "xl/calcChain.xml")
        );
        #[cfg(feature = "calc")]
        assert!(matches!(
            wb.apply_edits_bytes(&[insert(2, 1)], Default::default()),
            Err(XlsxError::Date1904RecalcUnsupported)
        ));
    }
    #[test]
    fn names_and_post_shift_formula() {
        let mut wb = XlsxWorkbook::create_blank().unwrap();
        round_trip(
            &mut wb,
            &[
                set("A1", EditValue::Number(3.)),
                XlsxEdit::Name(NameEdit::Set {
                    name: "Amount".into(),
                    formula: "Sheet1!$A$1".into(),
                    local_sheet_id: Some(0),
                    hidden: false,
                }),
                set("B2", EditValue::Formula("=sum(Amount,A1)".into())),
                insert(2, 1),
            ],
        );
        assert_eq!(cell(&wb, "B2").value, CellValue::Empty);
        #[cfg(feature = "calc")]
        {
            assert_eq!(cell(&wb, "B3").formula.as_deref(), Some("SUM(Amount,A1)"));
            assert_eq!(cell(&wb, "B3").value, num(6.));
        }
    }
    #[cfg(not(feature = "calc"))]
    #[test]
    fn deferred_strips_only_dependencies_and_keeps_value_replace() {
        let wb = grid(
            r#"<row r="1"><c r="A1"><v>12</v></c><c r="B1"><f>SUM(A1:A4)</f><v>12</v></c><c r="C1"><f>B1+1</f><v>13</v></c><c r="D1"><f>7+1</f><v>8</v></c></row>"#,
            "",
        );
        assert!(matches!(
            wb.plan_replace(&query("SUM", FindMode::Formulas), "MAX"),
            Err(XlsxError::CalcUnavailable)
        ));
        let edits = wb
            .plan_replace(&query("12", FindMode::Values), "15")
            .unwrap()
            .edits;
        assert_eq!(edits.len(), 1);
        let (bytes, out) = wb.apply_edits_bytes(&edits, Default::default()).unwrap();
        assert!(out.deferred_recalc);
        let saved = reopen(&bytes);
        assert_eq!(cell(&saved, "A1").value, num(15.));
        assert_eq!(cell(&saved, "B1").value, CellValue::Empty);
        assert_eq!(cell(&saved, "C1").value, CellValue::Empty);
        assert_eq!(cell(&saved, "D1").value, num(8.));
        assert!(part(&bytes, BOOK).contains(r#"fullCalcOnLoad="1""#));
        let (bytes, _) = open("budget_kr.xlsx")
            .apply_edits_bytes(&[insert(2, 1)], Default::default())
            .unwrap();
        assert!(!part(&bytes, RELS).contains("calcChain"));
        assert!(!part(&bytes, TYPES).contains("calcChain"));
        assert!(!raw_entries(&bytes)
            .iter()
            .any(|e| e.name.contains("calcChain")));
    }
    #[test]
    fn deferred_bytes_follow_tables_and_array_followers() {
        let mut wb = grid(
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Cost</t></is></c><c r="C1"><f>SUM(Sales[Cost])</f><v>3</v></c><c r="D1"><f>A2*2</f><v>2</v></c><c r="E1"><f>7+1</f><v>8</v></c></row>
        <row r="2"><c r="A2"><v>1</v></c><c r="B2"><f t="array" ref="B2:B3">A2:A3*2</f><v>2</v></c></row>
        <row r="3"><c r="A3"><v>2</v></c><c r="B3"><v>4</v></c></row>"#,
            r#"<tableParts count="1"><tablePart r:id="t"/></tableParts>"#,
        );
        let links = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="t" Type="{REL}/table" Target="../tables/table1.xml"/></Relationships>"#
        );
        let table = format!(
            r#"<table xmlns="{NS}" ref="A1:A3" name="Sales" displayName="Sales"><tableColumns count="1"><tableColumn id="1" name="Cost"/></tableColumns></table>"#
        );
        replace(
            &mut wb,
            &[(LINKS, &links), ("xl/tables/table1.xml", &table)],
        );
        let edits = [
            set("A3", EditValue::Number(5.)),
            set("D1", EditValue::Number(7.)),
        ];
        let (bytes, out) = wb
            .apply_edits_deferred_bytes(&edits, Default::default())
            .unwrap();
        assert!(out.deferred_recalc);
        assert!(part(&bytes, BOOK).contains(r#"fullCalcOnLoad="1""#));
        let saved = reopen(&bytes);
        // The table column, the array anchor and its stored follower all recalculate on open.
        for a in ["C1", "B2", "B3"] {
            assert_eq!(cell(&saved, a).value, CellValue::Empty, "{a}");
        }
        assert!(cell(&saved, "C1").formula.is_some());
        let d1 = cell(&saved, "D1");
        assert_eq!((d1.value, d1.formula), (num(7.), None));
        assert_eq!(cell(&saved, "E1").value, num(8.));
    }

    #[test]
    fn manual_filter_overlap_survives_reload_and_replay() {
        let mut wb = subtotal(109);
        let hide = XlsxEdit::Rows(AxisEdit::SetHidden {
            sheet_id: 1,
            start: 3,
            end: 3,
            hidden: true,
        });
        apply_batch(&mut wb, &[hide]);
        round_trip(&mut wb, &[filter()]);
        apply_batch(&mut wb, &[set("D1", EditValue::Bool(true))]);
        apply_batch(
            &mut wb,
            &[XlsxEdit::Filter(FilterEdit::ClearAllColumns {
                sheet_id: 1,
                owner: FilterOwner::Worksheet,
            })],
        );
        assert_eq!(wb.view_meta().sheets[0].hidden_rows, [3, 4].into());
    }

    fn hide_row(row: u32) -> XlsxEdit {
        XlsxEdit::Rows(AxisEdit::SetHidden {
            sheet_id: 1,
            start: row,
            end: row,
            hidden: true,
        })
    }
    fn unfilter() -> XlsxEdit {
        XlsxEdit::Filter(FilterEdit::ClearAllColumns {
            sheet_id: 1,
            owner: FilterOwner::Worksheet,
        })
    }

    #[test]
    fn duplicate_keeps_manual_rows_through_filter_edit_and_unfilter() {
        let mut wb = subtotal(109);
        apply_batch(&mut wb, &[hide_row(3)]);
        apply_batch(&mut wb, &[filter()]);
        let mut copy = wb.duplicate().unwrap();
        assert!(copy.has_overlay());
        apply_batch(&mut copy, &[set("D1", EditValue::Bool(true))]);
        apply_batch(&mut copy, &[unfilter()]);
        assert_eq!(copy.view_meta().sheets[0].hidden_rows, [3, 4].into());
        assert_eq!(cell(&wb, "D1").value, CellValue::Empty);
        assert_eq!(wb.view_meta().sheets[0].hidden_rows, [3, 4].into());
    }

    #[test]
    fn reopen_saved_starts_clean_with_limits_and_manual_rows() {
        let wb = subtotal(109);
        let unpacked: u64 = snapshot(&wb).values().map(|p| p.len() as u64).sum();
        let cfg = OpcConfig {
            max_unpacked_bytes: unpacked + 4096,
            ..OpcConfig::default()
        };
        let mut wb = XlsxWorkbook::from_bytes(wb.to_zip_bytes().unwrap(), cfg).unwrap();
        apply_batch(&mut wb, &[hide_row(3)]);
        apply_batch(&mut wb, &[filter()]);
        let saved = wb.to_zip_bytes().unwrap();
        let mut fresh = wb.reopen_saved(saved.clone()).unwrap();
        assert!(wb.has_overlay() && !fresh.has_overlay());
        assert_eq!(fresh.source_bytes(), saved);
        assert_eq!(fresh.view_meta(), wb.view_meta());
        let big = [set("D1", EditValue::Text("x".repeat(8192)))];
        // the default limits take this edit, so the refusal below comes from `cfg`
        assert!(reopen(&saved)
            .apply_edits_bytes(&big, Default::default())
            .is_ok());
        assert!(matches!(
            fresh.apply_in_memory(&big, &CalcDiff::default(), Default::default()),
            Err(XlsxError::Opc(bitefoundry_opc::OpcError::UnpackedBudgetExceeded { limit, .. }))
                if limit == cfg.max_unpacked_bytes
        ));
        apply_batch(&mut fresh, &[unfilter()]);
        assert_eq!(fresh.view_meta().sheets[0].hidden_rows, [3, 4].into());
    }

    #[cfg(feature = "calc")]
    #[test]
    fn calc_session_opens_the_working_copy() {
        use bitefoundry_xlsx::calc::CalcSession;
        let probe = [set("C1", EditValue::Formula("=A1+1".into()))];
        let c1 = |wb: &XlsxWorkbook| {
            let mut session = CalcSession::open(wb).unwrap();
            let diff = session.apply_edits_and_evaluate(wb, &probe).unwrap();
            let c1 = diff.updates.into_iter().find(|u| u.coord == c("C1"));
            c1.and_then(|u| u.value)
        };
        let row = r#"<row r="1"><c r="A1"><v>2</v></c></row>"#;
        let mut wb = grid(row, "");
        apply_batch(&mut wb, &[set("A1", EditValue::Number(5.))]);
        assert!(wb.has_overlay());
        assert_eq!(c1(&wb), Some(num(6.)));
        // A restored signed overlay is read part by part; it is never exported.
        replace(&mut wb, &[("_xmlsignatures/sig1.xml", "<Signature/>")]);
        let strip = EditOptions {
            strip_signatures: true,
            ..Default::default()
        };
        let batch = wb
            .apply_in_memory(
                &[set("A1", EditValue::Number(9.))],
                &CalcDiff::default(),
                strip,
            )
            .unwrap();
        let BatchReplay::PartDelta { before, .. } = batch.replay else {
            panic!("expected part delta")
        };
        wb.apply_part_delta(&before, false).unwrap();
        assert!(wb.info().digitally_signed && wb.to_zip_bytes().is_err());
        assert_eq!(c1(&wb), Some(num(6.)));
        // Any other failure to build the working copy is reported.
        let src = grid(row, "").to_zip_bytes().unwrap();
        let cfg = OpcConfig {
            max_compressed_bytes: src.len() as u64,
            ..OpcConfig::default()
        };
        let mut wb = XlsxWorkbook::from_bytes(src, cfg).unwrap();
        let mut seed = 1u64;
        let noise: String = (0..4096)
            .map(|_| {
                seed = seed
                    .wrapping_mul(6364136223846793005)
                    .wrapping_add(1442695040888963407);
                char::from(b'a' + ((seed >> 33) % 26) as u8)
            })
            .collect();
        apply_batch(&mut wb, &[set("B1", EditValue::Text(noise))]);
        // The overlay is read part by part, so a copy too large to export still opens.
        assert!(matches!(
            wb.to_zip_bytes(),
            Err(XlsxError::Opc(
                bitefoundry_opc::OpcError::CompressedBudgetExceeded { .. }
            ))
        ));
        assert_eq!(c1(&wb), Some(num(3.)));
    }

    #[cfg(feature = "calc")]
    #[test]
    fn working_table_visibility_and_structured_references() {
        let mut wb = grid(
            r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Cost</t></is></c></row>
        <row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row>
        <row r="4"><c r="A4"><f>SUBTOTAL(9,A2:A3)</f><v>3</v></c><c r="B4"><f>SUM(Sales[Cost])</f><v>3</v></c></row>"#,
            r#"<tableParts count="1"><tablePart r:id="t"/></tableParts>"#,
        );
        let links = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="t" Type="{REL}/table" Target="../tables/table1.xml"/></Relationships>"#
        );
        let table = format!(
            r#"<table xmlns="{NS}" ref="A1:A4" name="Sales" displayName="Sales" totalsRowCount="1"><autoFilter ref="A1:A3"/><tableColumns count="1"><tableColumn id="1" name="Cost" totalsRowFunction="sum"/></tableColumns></table>"#
        );
        replace(
            &mut wb,
            &[(LINKS, &links), ("xl/tables/table1.xml", &table)],
        );
        let mut f = filter();
        if let XlsxEdit::Filter(FilterEdit::SetColumn { owner, .. }) = &mut f {
            *owner = FilterOwner::Table { rel_id: "t".into() };
        }
        round_trip(&mut wb, &[set("A3", EditValue::Number(5.)), f]);
        assert_eq!(wb.view_meta().sheets[0].hidden_rows, [3].into());
        assert_eq!(cell(&wb, "A4").value, num(1.));
        assert_eq!(cell(&wb, "B4").value, num(6.));
    }

    #[cfg(feature = "calc")]
    #[test]
    fn warm_structural_edits_evaluate_once_on_final_grid() {
        use bitefoundry_xlsx::calc::CalcSession;
        let mut wb = grid(
            r#"<row r="2"><c r="A2"><v>3</v></c><c r="B2"><f>A2*2</f><v>6</v></c></row>"#,
            "",
        );
        let mut session = CalcSession::open(&wb).unwrap();
        let edits = [insert(2, 1), set("A3", EditValue::Number(8.))];
        let diff = session.apply_edits_and_evaluate(&wb, &edits).unwrap();
        assert_eq!(diff.updates.len(), 1);
        assert_eq!(diff.updates[0].coord, c("B3"));
        wb.apply_in_memory(&edits, &diff, Default::default())
            .unwrap();
        assert_eq!(cell(&wb, "B3").value, num(16.));
        assert_eq!(session.recalculate_all(&wb).unwrap(), CalcDiff::default());
        let err = session.apply_edits_and_evaluate(
            &wb,
            &[
                set("A3", EditValue::Number(2.)),
                set("A4", EditValue::Number(f64::NAN)),
            ],
        );
        assert!(err.is_err());
        assert_eq!(session.recalculate_all(&wb).unwrap(), CalcDiff::default());
    }

    mod wave4 {
        use super::*;
        use bitefoundry_xlsx::*;

        const URL: &str = "https://example.org/?a=1&b=2";
        const VML: &str = "xl/drawings/vmlDrawing1.vml";
        const THREAD: &str = "xl/threadedComments/threadedComment1.xml";
        const PERSON: &str = "xl/persons/person.xml";
        const DATE: &str = "2026-12-14T00:00:00Z";

        fn note() -> XlsxEdit {
            XlsxEdit::Comment(CommentEdit::SetNote {
                sheet_id: 1,
                note: LegacyComment {
                    coord: c("B2"),
                    author: "Kim".into(),
                    text: "Memo & context".into(),
                    visible: true,
                },
            })
        }
        fn person() -> PersonEntry {
            PersonEntry {
                id: String::new(),
                display_name: "Lee".into(),
                user_id: Some("lee".into()),
                provider_id: Some("org".into()),
            }
        }
        fn thread() -> XlsxEdit {
            XlsxEdit::Comment(CommentEdit::StartThread {
                sheet_id: 1,
                coord: c("B3"),
                person: person(),
                text: "Review".into(),
                date_time: DATE.into(),
            })
        }
        fn link(area: &str) -> XlsxEdit {
            XlsxEdit::Hyperlink(LinkEdit::Upsert {
                sheet_id: 1,
                link: HyperlinkInfo {
                    range: range(area),
                    rel_id: None,
                    target: Some(URL.into()),
                    location: None,
                    display: Some("Example".into()),
                    tooltip: Some("Go".into()),
                },
            })
        }
        fn protect(sheet_id: u32) -> XlsxEdit {
            XlsxEdit::Protection(ProtectionEdit::SetSheet {
                sheet_id,
                protection: SheetProtection {
                    protected: true,
                    objects: true,
                    ..Default::default()
                },
            })
        }
        fn chart() -> XlsxEdit {
            let mut chart = open("budget_kr.xlsx").charts(1).unwrap().remove(0);
            chart.id.clear();
            chart.part_path.clear();
            chart.series[0].values_formula = "Sheet1!$A$1:$A$3".into();
            chart.series[0].categories_formula = None;
            chart.series[0].categories.clear();
            chart.series[0].values.clear();
            XlsxEdit::Chart(ChartEdit::Add { sheet_id: 1, chart })
        }
        fn spark() -> XlsxEdit {
            XlsxEdit::Sparkline(SparklineEdit::Upsert {
                sheet_id: 1,
                group: Box::new(SparklineGroupInfo {
                    id: String::new(),
                    kind: SparklineKind::Line,
                    items: vec![SparklineItem {
                        coord: c("D1"),
                        formula: "Sheet1!A1:A3".into(),
                    }],
                    colors: Default::default(),
                    line_weight: 1.,
                    empty_cells: EmptyCellsMode::Gap,
                    markers: true,
                    high: false,
                    low: false,
                    first: false,
                    last: false,
                    negative: false,
                    display_axis: false,
                    display_hidden: false,
                    right_to_left: false,
                }),
            })
        }
        fn validation() -> XlsxEdit {
            XlsxEdit::Validation(ValidationEdit::Upsert {
                sheet_id: 1,
                rule: DataValidationRule {
                    id: String::new(),
                    ranges: vec![range("A1")],
                    kind: ValidationKind::Whole,
                    operator: Some(ValidationOp::GreaterThan),
                    formula1: Some("0".into()),
                    formula2: None,
                    allow_blank: false,
                    show_dropdown: true,
                    show_input_message: false,
                    prompt_title: None,
                    prompt: None,
                    show_error_message: true,
                    error_style: ValidationAlert::Stop,
                    error_title: Some("Positive".into()),
                    error: Some("Use a positive integer".into()),
                },
            })
        }
        fn cf() -> XlsxEdit {
            XlsxEdit::ConditionalFormat(RuleEdit::Upsert {
                sheet_id: 1,
                rule: ConditionalFormatRule {
                    id: String::new(),
                    ranges: vec![range("A1:A3")],
                    priority: 1,
                    stop_if_true: false,
                    kind: CfRuleKind::CellIs,
                    operator: Some(CfOperator::GreaterThan),
                    formulas: vec!["0".into()],
                    dxf_id: None,
                    dxf: Some(Box::new(DxfStyle {
                        font: Some(DxfFont {
                            bold: Some(true),
                            ..Default::default()
                        }),
                        ..Default::default()
                    })),
                    thresholds: vec![],
                    colors: vec![],
                    show_value: true,
                },
            })
        }
        fn add_sheet() -> XlsxEdit {
            XlsxEdit::Sheet(SheetEdit::Add {
                name: "Other".into(),
                after_sheet_id: None,
                sheet_id: Some(2),
            })
        }
        #[test]
        fn metadata_objects_and_lossless_history() {
            let mut wb = grid(r#"<row r="1"><c r="A1"><v>2</v></c></row>"#, "");
            let original = snapshot(&wb);
            let edits = [
                cf(),
                validation(),
                note(),
                thread(),
                link("C2"),
                chart(),
                spark(),
                XlsxEdit::PageSetup(PageEdit::Set {
                    sheet_id: 1,
                    setup: Box::new(PageSetupInfo {
                        orientation: PageOrientation::Landscape,
                        ..Default::default()
                    }),
                }),
                protect(1),
            ];
            let batch = apply_batch(&mut wb, &edits);
            assert_eq!(
                batch
                    .outcome
                    .objects
                    .iter()
                    .map(|o| o.kind.as_str())
                    .collect::<Vec<_>>(),
                [
                    "conditionalFormatting",
                    "validation",
                    "note",
                    "threadedComment",
                    "hyperlink",
                    "chart",
                    "sparkline",
                    "pageSetup",
                    "sheetProtection"
                ]
            );
            assert!(!batch.outcome.deferred_recalc && batch.outcome.recalculated.is_empty());
            assert!(wb
                .evaluate_conditional_formats(1)
                .unwrap()
                .contains_key(&c("A1")));
            assert!(matches!(
                wb.validate_cell_value(1, c("A1"), &num(-1.), &[]).unwrap(),
                ValidationResult::Stop { .. }
            ));
            let mut list = wb.data_validations(1).unwrap().remove(0);
            list.kind = ValidationKind::List;
            list.formula1 = Some(r#""yes,no""#.into());
            assert_eq!(wb.resolve_list_options(1, &list).unwrap(), ["yes", "no"]);
            assert_eq!(wb.comments(1).unwrap()[0].text, "Memo & context");
            assert_eq!(wb.threaded_comments(1).unwrap()[0].text, "Review");
            assert_eq!(wb.hyperlinks(1).unwrap()[0].target.as_deref(), Some(URL));
            let info = wb.charts(1).unwrap().remove(0);
            assert_eq!(info.series[0].values[0], num(2.));
            wb.chart_display(1, &info.id).unwrap();
            wb.sparkline_axes(1, &wb.sparklines(1).unwrap()[0].id)
                .unwrap();
            assert_eq!(
                wb.page_setup(1).unwrap().orientation,
                PageOrientation::Landscape
            );
            assert!(wb.sheet_protection("Sheet1").unwrap().objects);
            let updated = snapshot(&wb);
            let BatchReplay::PartDelta { before, after, .. } = batch.replay else {
                panic!("expected part delta")
            };
            wb.apply_part_delta(&before, false).unwrap();
            assert_eq!(snapshot(&wb), original);
            wb.apply_part_delta(&after, false).unwrap();
            assert_eq!(snapshot(&wb), updated);
        }

        #[test]
        fn object_protection_is_scoped_and_checked_in_order() {
            let mut wb = XlsxWorkbook::create_blank().unwrap();
            apply_batch(
                &mut wb,
                &[
                    add_sheet(),
                    protect(1),
                    protect(2),
                    XlsxEdit::Protection(ProtectionEdit::SetWorkbook {
                        protection: WorkbookProtection {
                            lock_structure: true,
                            lock_windows: false,
                        },
                    }),
                ],
            );
            let before = snapshot(&wb);
            for edit in [note(), thread(), chart(), spark()] {
                assert!(matches!(
                    wb.apply_edits_bytes(&[edit], Default::default()),
                    Err(XlsxError::ProtectedSheet { .. })
                ));
            }
            assert_eq!(snapshot(&wb), before);
            wb.apply_in_memory(
                &[note(), spark()],
                &CalcDiff::default(),
                EditOptions {
                    force_unprotect: true,
                    ..Default::default()
                },
            )
            .unwrap();
            assert!(!wb.sheet_protection("Sheet1").unwrap().protected);
            assert!(
                wb.sheet_protection("Other").unwrap().protected
                    && wb.workbook_protection().lock_structure
            );
            assert_eq!(snapshot(&wb)[SHEET2], before[SHEET2]);
        }

        #[test]
        fn stop_is_atomic_for_scalars_batches_and_disk() {
            let mut wb = XlsxWorkbook::create_blank().unwrap();
            let bad = set("A1", EditValue::Number(-1.));
            let check = |e: XlsxError, i| {
                assert!(
                    matches!(&e,XlsxError::ValidationFailed{index,sheet,coord,style:ValidationAlert::Stop,title:Some(t),message} if *index==i && sheet=="Sheet1" && coord=="A1" && t=="Positive" && message=="Use a positive integer"),
                    "{e:?}"
                )
            };
            let original = wb.source_bytes().to_vec();
            check(
                wb.apply_in_memory(
                    &[bad.clone(), validation()],
                    &Default::default(),
                    Default::default(),
                )
                .unwrap_err(),
                1,
            );
            assert!(!wb.has_overlay());
            assert_eq!(wb.source_bytes(), original);
            apply_batch(&mut wb, &[validation()]);
            let (base, original) = (wb.source_bytes().to_vec(), wb.to_zip_bytes().unwrap());
            let dst = scratch("validation_stop").join("keep.xlsx");
            fs::write(&dst, &original).unwrap();
            let batch = [set("B2", EditValue::Bool(true)), bad.clone()];
            check(
                wb.set_cell_bytes("Sheet1", c("A1"), EditValue::Number(0.))
                    .unwrap_err(),
                1,
            );
            check(
                wb.set_cell_save(&dst, "Sheet1", c("A1"), EditValue::Number(0.))
                    .unwrap_err(),
                1,
            );
            check(
                wb.apply_edits_bytes(&batch, Default::default())
                    .unwrap_err(),
                2,
            );
            check(
                wb.apply_edits_save(&dst, &batch, Default::default())
                    .unwrap_err(),
                2,
            );
            check(
                wb.apply_edits_bytes(&[note(), bad.clone()], Default::default())
                    .unwrap_err(),
                2,
            );
            assert_eq!(wb.to_zip_bytes().unwrap(), original);
            assert_eq!(wb.source_bytes(), base);
            assert_eq!(fs::read(dst).unwrap(), original);
            apply_batch(&mut wb, &[bad, set("A1", EditValue::Number(3.))]);
            assert_eq!(cell(&wb, "A1").value, num(3.));
        }

        #[cfg(feature = "calc")]
        #[test]
        fn stop_checks_final_formula_and_rolls_back_model_and_spills() {
            use bitefoundry_xlsx::calc::CalcSession;
            let mut wb = XlsxWorkbook::create_blank().unwrap();
            apply_batch(
                &mut wb,
                &[
                    validation(),
                    set("A1", EditValue::Formula("=B1+1".into())),
                    set("B1", EditValue::Number(2.)),
                    set("C1", EditValue::Formula("=SEQUENCE(2)".into())),
                ],
            );
            assert_eq!(cell(&wb, "A1").value, num(3.));
            let mut session = CalcSession::open(&wb).unwrap();
            session.recalculate_all(&wb).unwrap();
            let spills = session.spill_owners().clone();
            assert!(!spills.is_empty());
            let bad = [
                set("C1", EditValue::Formula("=SEQUENCE(4)".into())),
                set("A1", EditValue::Formula("=B1+1".into())),
                set("B1", EditValue::Number(-3.)),
            ];
            assert!(matches!(
                session.apply_edits_and_evaluate(&wb, &bad),
                Err(XlsxError::ValidationFailed { index: 2, .. })
            ));
            assert_eq!(session.spill_owners(), &spills);
            assert_eq!(session.recalculate_all(&wb).unwrap(), CalcDiff::default());
            assert!(matches!(
                wb.apply_edits_bytes(&bad, Default::default()),
                Err(XlsxError::ValidationFailed { index: 2, .. })
            ));
        }

        #[test]
        fn unreferenced_cell_keeps_chart_raw_and_edits_replay() {
            let mut wb = open("budget_kr.xlsx");
            let before = wb.source_bytes().to_vec();
            let batch = apply_batch(&mut wb, &[set("D99", EditValue::Number(7.))]);
            // Without an engine, the first edit also sets `fullCalcOnLoad`, which only parts undo.
            let edits = matches!(batch.replay, BatchReplay::Edits { .. });
            assert_eq!(edits, cfg!(feature = "calc"));
            let chart = |bytes: &[u8]| {
                raw_entries(bytes)
                    .into_iter()
                    .find(|e| e.name == KR_CHART)
                    .unwrap()
            };
            assert_eq!(chart(&before), chart(&wb.to_zip_bytes().unwrap()));
        }

        #[test]
        fn chart_uses_final_grid_and_preserves_format_code_on_shift() {
            let value = set("A1", EditValue::Number(42.));
            let mut a = XlsxWorkbook::create_blank().unwrap();
            let mut b = XlsxWorkbook::create_blank().unwrap();
            round_trip(
                &mut a,
                &[set("A1", EditValue::Number(2.)), chart(), value.clone()],
            );
            apply_batch(&mut b, &[chart(), value]);
            assert_eq!(a.charts(1).unwrap(), b.charts(1).unwrap());
            assert_eq!(a.charts(1).unwrap()[0].series[0].values[0], num(42.));
            let mut wb = open("budget_kr.xlsx");
            round_trip(&mut wb, &[insert(3, 1), set("B3", EditValue::Number(800.))]);
            let xml = part(&wb.to_zip_bytes().unwrap(), KR_CHART);
            assert!(xml.contains("<c:formatCode>General</c:formatCode>"));
            let chart = wb.charts(1).unwrap().remove(0);
            assert!(chart.series[0].values_formula.ends_with("$B$2:$B$4"));
            assert_eq!(chart.series[0].values, [num(1000.), num(800.), num(2500.)]);
            let mut external = open("budget_kr.xlsx");
            let xml =
                part(external.source_bytes(), KR_CHART).replace("'예산'!$B$2", "'[1]예산'!$B$2");
            replace(&mut external, &[(KR_CHART, &xml)]);
            apply_batch(&mut external, &[insert(2, 1)]);
            assert_eq!(part(&external.to_zip_bytes().unwrap(), KR_CHART), xml);
            for plot in ["bar3DChart", "barChart"] {
                let mut wb = open("budget_kr.xlsx");
                let x = part(wb.source_bytes(), KR_CHART);
                let y = if plot == "barChart" {
                    x.replace("</c:barChart>", "</c:barChart><c:lineChart/>")
                } else {
                    x.replace("barChart", plot)
                };
                replace(&mut wb, &[(KR_CHART, &y)]);
                let before = snapshot(&wb);
                assert!(wb
                    .apply_in_memory(&[insert(2, 1)], &Default::default(), Default::default())
                    .is_err());
                assert_eq!(snapshot(&wb), before);
            }
        }
        #[test]
        fn f9_and_spill_clear_replay_exact_chart_bytes() {
            let mut wb = open("budget_kr.xlsx");
            let old = snapshot(&wb);
            let diff = CalcDiff {
                updates: vec![update("B2", Some(num(123.)))],
                ..Default::default()
            };
            let (bytes, _) = wb
                .apply_edits_with_diff(&[], &diff, Default::default())
                .unwrap();
            assert_chart_point(wb.source_bytes(), &bytes, KR_CHART, "1000", "123");
            let batch = wb.apply_in_memory(&[], &diff, Default::default()).unwrap();
            let new = snapshot(&wb);
            let BatchReplay::PartDelta { before, after, .. } = batch.replay else {
                panic!("expected delta")
            };
            assert!(before.contains_key(KR_CHART));
            wb.apply_part_delta(&before, false).unwrap();
            assert_eq!(snapshot(&wb), old);
            wb.apply_part_delta(&after, false).unwrap();
            assert_eq!(snapshot(&wb), new);
            wb.apply_in_memory(
                &[],
                &CalcDiff {
                    cleared_spills: vec![(1, c("B2"))],
                    ..Default::default()
                },
                Default::default(),
            )
            .unwrap();
            assert!(!part(&wb.to_zip_bytes().unwrap(), KR_CHART).contains("<c:v>123</c:v>"));
        }
        #[cfg(feature = "calc")]
        #[test]
        fn dependent_formula_refreshes_referenced_point() {
            let wb = reopen(&synth(
                "budget_kr.xlsx",
                &[(
                    SHEET1,
                    r#"<c r="B2"><v>1000"#,
                    r#"<c r="B2"><f>B4*2</f><v>1000"#,
                )],
            ));
            for edits in [
                vec![set("B4", EditValue::Number(600.))],
                vec![note(), set("B4", EditValue::Number(600.))],
            ] {
                let (bytes, out) = wb.apply_edits_bytes(&edits, Default::default()).unwrap();
                assert!(out
                    .recalculated
                    .iter()
                    .any(|v| v.coord == c("B2") && v.sheet == "예산" && v.after == num(1200.)));
                assert_chart_point(wb.source_bytes(), &bytes, KR_CHART, "1000", "1200");
            }
        }

        #[cfg(feature = "calc")]
        #[test]
        fn f9_recalculates_a_stale_formula_without_user_edits() {
            let mut wb = reopen(&synth(
                "budget_kr.xlsx",
                &[(
                    SHEET1,
                    r#"<c r="B2"><v>1000"#,
                    r#"<c r="B2"><f>B4*3</f><v>1000"#,
                )],
            ));
            let diff = calc::CalcSession::open(&wb)
                .unwrap()
                .recalculate_all(&wb)
                .unwrap();
            let old = snapshot(&wb);
            let (bytes, _) = wb
                .apply_edits_with_diff(&[], &diff, Default::default())
                .unwrap();
            assert_chart_point(wb.source_bytes(), &bytes, KR_CHART, "1000", "1500");
            let batch = wb.apply_in_memory(&[], &diff, Default::default()).unwrap();
            let new = snapshot(&wb);
            assert_eq!(snapshot(&reopen(&bytes)), new);
            let BatchReplay::PartDelta { before, after, .. } = batch.replay else {
                panic!("expected F9 part delta")
            };
            wb.apply_part_delta(&before, false).unwrap();
            assert_eq!(snapshot(&wb), old);
            wb.apply_part_delta(&after, false).unwrap();
            assert_eq!(snapshot(&wb), new);
        }

        #[test]
        fn cut_moves_notes_threads_and_clipped_links_between_sheets() {
            let mut wb = XlsxWorkbook::create_blank().unwrap();
            apply_batch(&mut wb, &[add_sheet(), note(), thread(), link("A2:C3")]);
            let original = wb.threaded_comments(1).unwrap().remove(0);
            round_trip(
                &mut wb,
                &[XlsxEdit::MoveRange {
                    src_sheet_id: 1,
                    src_range: range("B2:C3"),
                    dst_sheet_id: 2,
                    dst_origin: c("E5"),
                }],
            );
            assert!(
                wb.comments(1).unwrap().is_empty() && wb.threaded_comments(1).unwrap().is_empty()
            );
            let n = wb.comments(2).unwrap().remove(0);
            assert!(n.visible);
            assert_eq!(
                (n.coord, n.author.as_str(), n.text.as_str()),
                (c("E5"), "Kim", "Memo & context")
            );
            assert_eq!(
                wb.threaded_comments(2).unwrap(),
                [ThreadedComment {
                    coord: c("E6"),
                    ..original
                }]
            );
            for (id, area) in [(1, "A2:A3"), (2, "E5:F6")] {
                let links = wb.hyperlinks(id).unwrap();
                assert_eq!(links.len(), 1);
                assert_eq!(links[0].range, range(area));
                assert_eq!(links[0].target.as_deref(), Some(URL));
            }
            assert!(part(&wb.to_zip_bytes().unwrap(), VML)
                .contains("<x:Anchor>4, 0, 4, 0, 7, 15, 8, 10</x:Anchor>"));
            round_trip(
                &mut wb,
                &[XlsxEdit::MoveRange {
                    src_sheet_id: 2,
                    src_range: range("E5:F6"),
                    dst_sheet_id: 2,
                    dst_origin: c("F6"),
                }],
            );
            assert_eq!(wb.comments(2).unwrap()[0].coord, c("F6"));
            assert_eq!(wb.hyperlinks(2).unwrap()[0].range, range("F6:G7"));
        }
        #[test]
        fn cut_preserves_minimal_note_coordinates_and_namespace_aliases() {
            let mut wb = XlsxWorkbook::create_blank().unwrap();
            apply_batch(&mut wb, &[add_sheet(), note()]);
            replace(
                &mut wb,
                &[(
                    VML,
                    r#"<xml xmlns:e="urn:schemas-microsoft-com:office:excel"><e:Column>1</e:Column><e:Row>1</e:Row><e:Visible/></xml>"#,
                )],
            );
            round_trip(
                &mut wb,
                &[XlsxEdit::MoveRange {
                    src_sheet_id: 1,
                    src_range: range("B2"),
                    dst_sheet_id: 2,
                    dst_origin: c("C3"),
                }],
            );
            let note = wb.comments(2).unwrap().remove(0);
            assert_eq!(note.coord, c("C3"));
            assert!(note.visible);
            let x = part(&wb.to_zip_bytes().unwrap(), VML);
            assert!(x.contains(r#"id="_x0000_s1025"><x:ClientData ObjectType="Note">"#));
        }

        #[test]
        fn duplicate_remaps_thread_tree_and_placeholder_without_copying_people() {
            let mut wb = XlsxWorkbook::create_blank().unwrap();
            apply_batch(&mut wb, &[thread()]);
            let parent = wb.threaded_comments(1).unwrap()[0].id.clone();
            apply_batch(
                &mut wb,
                &[
                    XlsxEdit::Comment(CommentEdit::ReplyThread {
                        sheet_id: 1,
                        parent_id: parent.clone(),
                        person: person(),
                        text: "reply".into(),
                        date_time: DATE.into(),
                    }),
                    XlsxEdit::Comment(CommentEdit::SetNote {
                        sheet_id: 1,
                        note: LegacyComment {
                            coord: c("B3"),
                            author: format!("tc={parent}"),
                            text: "compat".into(),
                            visible: false,
                        },
                    }),
                ],
            );
            let old = wb.threaded_comments(1).unwrap();
            let people = part(&wb.to_zip_bytes().unwrap(), PERSON);
            round_trip(
                &mut wb,
                &[XlsxEdit::Sheet(SheetEdit::Duplicate {
                    source_sheet_id: 1,
                    new_name: "Copy".into(),
                    sheet_id: Some(2),
                })],
            );
            let new = wb.threaded_comments(2).unwrap();
            assert_eq!(new.len(), 2);
            assert_eq!(new[1].parent_id.as_ref(), Some(&new[0].id));
            for (src, dst) in old.iter().zip(&new) {
                assert_ne!(src.id, dst.id);
                assert_eq!(src.person_id, dst.person_id);
                assert_eq!(dst.id.len(), 38);
            }
            assert!(part(&wb.to_zip_bytes().unwrap(), "xl/comments1_copy2.xml")
                .contains(&format!("tc={}", new[0].id)));
            assert_eq!(wb.threaded_comments(1).unwrap(), old);
            round_trip(
                &mut wb,
                &[XlsxEdit::Sheet(SheetEdit::Delete { sheet_id: 1 })],
            );
            assert_eq!(wb.threaded_comments(2).unwrap(), new);
            assert_eq!(part(&wb.to_zip_bytes().unwrap(), PERSON), people);
            assert_eq!(
                snapshot(&wb)
                    .keys()
                    .filter(|p| p.contains("/persons/"))
                    .count(),
                1
            );
        }
        #[test]
        fn clear_collects_external_relationship_only_after_last_rectangle() {
            let mut wb = XlsxWorkbook::create_blank().unwrap();
            apply_batch(&mut wb, &[note(), thread(), link("A1:C3")]);
            round_trip(&mut wb, &[clear("B2", ClearKind::All)]);
            let links = wb.hyperlinks(1).unwrap();
            assert_eq!(links.len(), 4);
            assert_eq!(links.iter().map(|l| l.range.cell_count()).sum::<u64>(), 8);
            assert!(links
                .iter()
                .all(|l| l.target.as_deref() == Some(URL) && l.rel_id == links[0].rel_id));
            assert!(!snapshot(&wb).contains_key(NOTES) && !snapshot(&wb).contains_key(VML));
            assert!(!part(&wb.to_zip_bytes().unwrap(), SHEET1).contains("legacyDrawing"));
            round_trip(&mut wb, &[clear("A1:C3", ClearKind::All)]);
            assert!(wb.hyperlinks(1).unwrap().is_empty());
            let zip = wb.to_zip_bytes().unwrap();
            assert!(!part(&zip, LINKS).contains("hyperlink"));
            assert!(!snapshot(&wb).contains_key(THREAD));
            assert!(snapshot(&wb).contains_key(PERSON));
            assert!(!part(&zip, TYPES).contains("threadedComment"));
        }
        #[test]
        fn row_delete_keeps_non_note_vml_and_correct_break_counts() {
            let mut wb = XlsxWorkbook::create_blank().unwrap();
            apply_batch(&mut wb, &[note()]);
            let control = r#"<v:shape id="check"><x:ClientData ObjectType="Checkbox"><x:Anchor>1,0,1,0,3,0,4,0</x:Anchor><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>"#;
            let zip = wb.to_zip_bytes().unwrap();
            let vml = part(&zip, VML).replace("</xml>", &format!("{control}</xml>"));
            let xml=part(&zip,SHEET1).replace("<legacyDrawing",r#"<rowBreaks count="3" manualBreakCount="2"><brk id="2" man="1"/><brk id="3" man="0"/><brk id="7" man="1"/></rowBreaks><colBreaks count="1" manualBreakCount="1"><brk id="4" min="2" max="6" man="1"/></colBreaks><legacyDrawing"#);
            replace(&mut wb, &[(VML, &vml), (SHEET1, &xml)]);
            round_trip(
                &mut wb,
                &[XlsxEdit::Rows(AxisEdit::Delete {
                    sheet_id: 1,
                    at: 2,
                    count: 1,
                })],
            );
            let zip = wb.to_zip_bytes().unwrap();
            let sheet = part(&zip, SHEET1);
            assert!(sheet.contains(r#"<rowBreaks count="2" manualBreakCount="1"><brk id="2" man="0"/><brk id="6" man="1"/>"#));
            assert!(sheet.contains(r#"<brk id="4" min="1" max="5" man="1"/>"#));
            assert!(sheet.contains("legacyDrawing"));
            assert!(part(&zip, VML).contains(control));
            assert!(!part(&zip, VML).contains(r#"ObjectType="Note""#));
            assert!(wb.comments(1).unwrap().is_empty());
        }
        #[test]
        fn reapply_after_values_change_and_find_byte_spans() {
            let mut wb = grid(
                r#"<row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row><row r="5"><c r="C5" t="inlineStr"><is><t>한글 42</t></is></c><c r="D5"><f>40+2</f><v>42</v></c></row>"#,
                r#"<autoFilter ref="A1:A3"/>"#,
            );
            let q = query("42", FindMode::Values);
            let hits = wb.find_cells(&q).unwrap();
            assert_eq!(hits.len(), 2);
            assert_eq!((hits[0].match_start, hits[0].match_end), (7, 9));
            assert_eq!(
                wb.plan_replace(&q, "ok").unwrap().skipped_coords,
                [("Sheet1".into(), c("D5"))]
            );
            apply_batch(&mut wb, &[filter()]);
            assert_eq!(wb.view_meta().sheets[0].hidden_rows, [3].into());
            let reapply = XlsxEdit::Filter(FilterEdit::Reapply {
                sheet_id: 1,
                owner: FilterOwner::Worksheet,
            });
            let criteria = wb.view_meta().sheets[0].auto_filters.clone();
            apply_batch(
                &mut wb,
                &[
                    set("A2", EditValue::Number(3.)),
                    set("A3", EditValue::Number(1.)),
                ],
            );
            apply_batch(&mut wb, std::slice::from_ref(&reapply));
            assert_eq!(wb.view_meta().sheets[0].hidden_rows, [2].into());
            assert_eq!(wb.view_meta().sheets[0].auto_filters, criteria);
            apply_batch(&mut wb, &[set("A2", EditValue::Number(1.)), reapply]);
            assert!(wb.view_meta().sheets[0].hidden_rows.is_empty());
        }

        mod stage_1c {
            use super::*;

            fn bold_at(wb: &XlsxWorkbook, a: &str) -> bool {
                wb.style_at(cell(wb, a).style_index).font.bold
            }
            fn column(col: &str) -> String {
                format!("{col}1:{col}1048576")
            }
            fn force() -> EditOptions {
                EditOptions {
                    force_unprotect: true,
                    ..Default::default()
                }
            }
            fn expression(area: &str, formula: &str) -> XlsxEdit {
                let XlsxEdit::ConditionalFormat(RuleEdit::Upsert { sheet_id, mut rule }) = cf()
                else {
                    unreachable!()
                };
                rule.ranges = vec![range(area)];
                rule.kind = CfRuleKind::Expression;
                rule.operator = None;
                rule.formulas = vec![formula.into()];
                XlsxEdit::ConditionalFormat(RuleEdit::Upsert { sheet_id, rule })
            }
            fn sheet_lock(format_cells: bool) -> XlsxEdit {
                XlsxEdit::Protection(ProtectionEdit::SetSheet {
                    sheet_id: 1,
                    protection: SheetProtection {
                        protected: true,
                        format_cells,
                        ..Default::default()
                    },
                })
            }
            fn name(formula: Option<&str>) -> XlsxEdit {
                XlsxEdit::Name(match formula {
                    Some(f) => NameEdit::Set {
                        name: "Amount".into(),
                        formula: f.into(),
                        local_sheet_id: None,
                        hidden: false,
                    },
                    None => NameEdit::Delete {
                        name: "Amount".into(),
                        local_sheet_id: None,
                    },
                })
            }

            #[test]
            fn axis_formats_inherit_clear_and_cap_new_cells() {
                let mut wb = sheet_xml(&format!(
                    r#"<worksheet xmlns="{NS}"><cols><!-- keep --><col min="1" max="3" width="9" customWidth="1"/></cols><sheetData><row r="2"><c r="C2"><v>2</v></c><c r="B2"><v>1</v></c></row><row r="1"><c r="A1"><v>0</v></c></row></sheetData></worksheet>"#
                ));
                // Out-of-order rows and cells are sorted once, then found by binary search.
                assert_eq!(cell(&wb, "B2").value, num(1.));
                assert_eq!(cell(&wb, "A1").value, num(0.));
                assert!(!wb.has_axis_styles(1));
                round_trip(&mut wb, &[bold(&column("B"))]);
                let xml = part(&wb.to_zip_bytes().unwrap(), SHEET1);
                assert!(xml.contains("<!-- keep -->"));
                assert_eq!(xml.matches(r#"width="9""#).count(), 3);
                assert!(wb.has_axis_styles(1));
                assert!(bold_at(&wb, "B2") && bold_at(&wb, "B9") && !bold_at(&wb, "C9"));
                // A row style wins over the column style, so their intersection keeps both.
                let italic = XlsxEdit::Format {
                    sheet_id: 1,
                    range: range("A4:XFD4"),
                    patch: StylePatch {
                        italic: PatchField::Set(true),
                        ..Default::default()
                    },
                };
                round_trip(&mut wb, &[italic]);
                let font = |a| wb.style_at(cell(&wb, a).style_index).font;
                assert!(font("B4").bold && font("B4").italic);
                assert!(!font("C4").bold && font("C4").italic && !font("C5").italic);
                // A blank under an inherited style stores the default style when cleared.
                round_trip(&mut wb, &[clear("B9", ClearKind::Formats)]);
                assert!(!bold_at(&wb, "B9") && bold_at(&wb, "B8"));
                assert!(part(&wb.to_zip_bytes().unwrap(), SHEET1).contains(r#"r="B9" s="0""#));
                round_trip(&mut wb, &[clear(&column("B"), ClearKind::Formats)]);
                assert!(!bold_at(&wb, "B2") && !bold_at(&wb, "B4") && !bold_at(&wb, "B8"));
                round_trip(&mut wb, &[clear("A4:XFD4", ClearKind::Formats)]);
                assert!(!wb.has_axis_styles(1));
                let before = snapshot(&wb);
                assert!(matches!(
                    wb.apply_edits_bytes(&[bold("D1:D100001")], Default::default()),
                    Err(XlsxError::UnsupportedStructuralOp(_))
                ));
                assert_eq!(snapshot(&wb), before);
            }

            #[test]
            fn coalesced_cell_runs_keep_array_checks_and_indices() {
                let wb = grid(
                    r#"<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="B2"><f t="array" ref="B2:B3">A1:A2</f><v>1</v></c></row><row r="3"><c r="B3"><v>0</v></c></row>"#,
                    "",
                );
                let n = |a, v| set(a, EditValue::Number(v));
                let err = wb
                    .apply_edits_bytes(
                        &[insert(10, 1), n("A1", 4.), n("B3", 5.)],
                        Default::default(),
                    )
                    .unwrap_err();
                assert!(
                    matches!(&err, XlsxError::BatchError { index: 3, coord, .. } if coord == "B3"),
                    "{err:?}"
                );
                let edits = [
                    insert(10, 1),
                    n("A1", 4.),
                    n("A2", 5.),
                    set("C1", EditValue::Text("x".into())),
                ];
                let saved = reopen(&wb.apply_edits_bytes(&edits, Default::default()).unwrap().0);
                assert_eq!(cell(&saved, "A2").value, num(5.));
                assert_eq!(cell(&saved, "C1").value, CellValue::Text("x".into()));
                #[cfg(feature = "calc")]
                assert_eq!(cell(&saved, "B3").value, num(5.));
            }

            #[test]
            fn protection_flags_scope_each_edit() {
                let mut wb = grid(r#"<row r="1"><c r="A1"><v>2</v></c></row>"#, "");
                apply_batch(&mut wb, &[sheet_lock(false)]);
                // Conditional formats follow formatCells; validations are always locked.
                apply_batch(&mut wb, &[cf()]);
                assert!(matches!(
                    wb.apply_edits_bytes(&[validation()], Default::default()),
                    Err(XlsxError::ProtectedSheet { .. })
                ));
                apply_batch(&mut wb, &[sheet_lock(true)]);
                let locked = snapshot(&wb);
                for edit in [cf(), sheet_lock(false)] {
                    assert!(matches!(
                        wb.apply_edits_bytes(&[edit], Default::default()),
                        Err(XlsxError::ProtectedSheet { .. })
                    ));
                }
                assert_eq!(snapshot(&wb), locked);
                wb.apply_in_memory(&[sheet_lock(false)], &CalcDiff::default(), force())
                    .unwrap();
                assert!(!wb.sheet_protection("Sheet1").unwrap().format_cells);
                apply_batch(
                    &mut wb,
                    &[XlsxEdit::Protection(ProtectionEdit::SetWorkbook {
                        protection: WorkbookProtection {
                            lock_structure: true,
                            lock_windows: false,
                        },
                    })],
                );
                // Deleting a name that does not exist changes nothing, so it needs no unlock.
                apply_batch(&mut wb, &[name(None)]);
                let edit = [name(Some("Sheet1!$A$1"))];
                assert!(matches!(
                    wb.apply_edits_bytes(&edit, Default::default()),
                    Err(XlsxError::ProtectedWorkbook)
                ));
                wb.apply_in_memory(&edit, &CalcDiff::default(), force())
                    .unwrap();
                assert!(!wb.workbook_protection().lock_structure);
                assert!(part(&wb.to_zip_bytes().unwrap(), BOOK).contains("Amount"));
            }

            #[test]
            fn conditional_formats_count_cells_across_rules() {
                let mut wb = grid(
                    r#"<row r="1"><c r="A1"><v>2</v></c></row><row r="2"><c r="A2"><v>0</v></c></row>"#,
                    "",
                );
                assert!(wb.evaluate_conditional_formats(1).unwrap().is_empty());
                // A whole column evaluates its stored cells, not a million blanks.
                apply_batch(&mut wb, &[expression(&column("A"), "A1>1")]);
                #[cfg(feature = "calc")]
                assert_eq!(
                    wb.evaluate_conditional_formats(1)
                        .unwrap()
                        .into_keys()
                        .collect::<Vec<_>>(),
                    [c("A1")]
                );
                // 50,000 cells here plus the stored cell above exceed the shared cap.
                apply_batch(&mut wb, &[expression("B1:Z2000", "B1>1")]);
                #[cfg(feature = "calc")]
                assert!(matches!(
                    wb.evaluate_conditional_formats(1),
                    Err(XlsxError::UnsupportedStructuralOp(_))
                ));
            }

            #[test]
            fn large_part_deltas_deflate_within_one_budget() {
                let rows: String = (1..=3000)
                    .map(|r| format!(r#"<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>"#))
                    .collect();
                let wb = grid(&rows, "");
                let unpacked: u64 = snapshot(&wb).values().map(|p| p.len() as u64).sum();
                let cfg = OpcConfig {
                    max_unpacked_bytes: unpacked + 4096,
                    ..OpcConfig::default()
                };
                let mut wb = XlsxWorkbook::from_bytes(wb.to_zip_bytes().unwrap(), cfg).unwrap();
                let original = snapshot(&wb);
                let batch = apply_batch(&mut wb, &[insert(1, 1)]);
                let updated = snapshot(&wb);
                let BatchReplay::CompressedPartDelta {
                    before,
                    after,
                    stripped_signatures: false,
                } = batch.replay
                else {
                    panic!("expected a compressed part delta")
                };
                assert!(after[SHEET1].as_ref().unwrap().len() * 4 < updated[SHEET1].len());
                wb.apply_compressed_part_delta(&before, false).unwrap();
                assert_eq!(snapshot(&wb), original);
                // Each part fits alone; together they exceed the package budget.
                let mut twice = after.clone();
                twice.insert("xl/copy.xml".into(), after[SHEET1].clone());
                assert!(matches!(
                    wb.apply_compressed_part_delta(&twice, false),
                    Err(XlsxError::Opc(
                        bitefoundry_opc::OpcError::UnpackedBudgetExceeded { .. }
                    ))
                ));
                assert_eq!(snapshot(&wb), original);
                wb.apply_compressed_part_delta(&after, false).unwrap();
                assert_eq!(snapshot(&wb), updated);
            }

            #[test]
            fn prepared_saves_share_state_and_scope_refreshes() {
                let mut wb = subtotal(109);
                apply_batch(&mut wb, &[hide_row(3), bold("A2"), link("C2")]);
                let (saved, bytes) = wb.prepare_saved().unwrap();
                assert!(wb.has_overlay() && !saved.has_overlay());
                assert_eq!(saved.source_bytes(), &bytes[..]);
                assert_eq!(saved.view_meta(), wb.view_meta());
                assert!(bold_at(&saved, "A2"));
                assert_eq!(saved.hyperlinks(1).unwrap().len(), 1);
                apply_batch(&mut wb, &[link("D2")]);
                assert_eq!(wb.hyperlinks(1).unwrap().len(), 2);
                let scope = |names: &[&str]| {
                    saved.refresh_scope_for_parts(
                        &names.iter().map(|n| (n.to_string(), None)).collect(),
                    )
                };
                assert_eq!(
                    scope(&[SHEET1, "docProps/app.xml"]),
                    RefreshScope::Sheets([1].into())
                );
                assert_eq!(
                    scope(&["docProps/app.xml"]),
                    RefreshScope::Sheets([].into())
                );
                assert_eq!(scope(&[STYLES]), RefreshScope::Full);
                assert_eq!(scope(&[BOOK]), RefreshScope::Full);
            }

            #[cfg(feature = "calc")]
            #[test]
            fn filtered_aggregates_follow_their_hidden_row_option() {
                for (formula, rejected) in [
                    ("IFERROR(_xlfn.AGGREGATE(9,4,A2:A4),0)", true),
                    ("_xlfn.AGGREGATE(9,5,A2:A4)", false),
                    // Filtering hides whole rows, so every column of the sheet is affected.
                    ("SUBTOTAL(9,B2:B4)", true),
                    ("SUBTOTAL(109,A2:A4)+SUM(A2:A4)", false),
                ] {
                    let wb = grid(
                        &format!(
                            r#"<row r="2"><c r="A2"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row><row r="5"><c r="A5"><f>{formula}</f><v>3</v></c></row>"#
                        ),
                        r#"<autoFilter ref="A1:A4"/>"#,
                    );
                    let out = wb.apply_edits_bytes(&[filter()], Default::default());
                    let filtered = matches!(&out, Err(XlsxError::UncomputableFormula { detail, .. }) if detail.contains("AutoFilter"));
                    assert_eq!(filtered, rejected, "{formula}: {:?}", out.err());
                }
            }

            #[cfg(feature = "calc")]
            #[test]
            fn warm_sessions_forward_edit_options() {
                use bitefoundry_xlsx::calc::CalcSession;
                let mut wb = grid(
                    r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*2</f><v>4</v></c></row>"#,
                    "",
                );
                let lock = XlsxEdit::Protection(ProtectionEdit::SetSheet {
                    sheet_id: 1,
                    protection: SheetProtection {
                        protected: true,
                        insert_rows: true,
                        ..Default::default()
                    },
                });
                apply_batch(&mut wb, &[lock]);
                let mut session = CalcSession::open(&wb).unwrap();
                let edits = [insert(1, 1), set("A2", EditValue::Number(5.))];
                assert!(matches!(
                    session.apply_edits_and_evaluate(&wb, &edits),
                    Err(XlsxError::BatchError { index: 1, message, .. }) if message.contains("protected")
                ));
                let diff = session
                    .apply_edits_and_evaluate_with_options(&wb, &edits, force())
                    .unwrap();
                wb.apply_in_memory(&edits, &diff, force()).unwrap();
                assert_eq!(cell(&wb, "B2").value, num(10.));
                assert!(!wb.sheet_protection("Sheet1").unwrap().protected);
            }
        }
    }
}
