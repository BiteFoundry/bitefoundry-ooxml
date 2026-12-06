//! `bitefoundry-xlsx` v0.1.0 core: reading, display formats, surgical edits, and (with `calc`)
//! IronCalc recalculation. Fixtures are shared with `bitefoundry-opc` and only read.

use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use bitefoundry_xlsx::format::format_cell_display;
use bitefoundry_xlsx::{
    format_excel_date, CellChange, CellCoord, CellValue, EditValue, SheetTarget, XlsxError,
    XlsxWorkbook,
};
use std::fs;
use std::io::{Cursor, Read};
use std::path::{Path, PathBuf};
use zip::ZipArchive;

const SHEET1: &str = "xl/worksheets/sheet1.xml";
const SHEET2: &str = "xl/worksheets/sheet2.xml";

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
    assert_eq!(show(1234.5, Some("0.00E+00")), "1234.5");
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

        let changed = [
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
        assert!(
            copied.iter().any(|n| n.ends_with("charts/chart1.xml")),
            "{file}"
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
    assert!(assert_raw_copied(
        &original,
        &bytes,
        &[SHEET1, "[Content_Types].xml", "xl/_rels/workbook.xml.rels"]
    )
    .contains(&"xl/sharedStrings.xml".to_string()));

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
fn missing_cell_is_refused_and_macros_are_raw_copied() {
    let wb = open("budget_kr.xlsx");
    let err = wb
        .set_cell_bytes("예산", c("D99"), EditValue::Number(1.0))
        .unwrap_err();
    assert!(
        matches!(&err, XlsxError::CellNotFound { sheet, coord } if sheet == "예산" && coord == "D99"),
        "{err}"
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
    let copied = assert_raw_copied(
        &original,
        &saved,
        &[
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
        let changed = [SHEET1, "[Content_Types].xml", "xl/_rels/workbook.xml.rels"];
        assert!(assert_raw_copied(&original, &bytes, &changed).contains(&SHEET2.to_string()));
    }
}
