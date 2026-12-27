//! Raw XML edits and added parts in a workbook's edit batch, raw reads, and `validate`.

use bitefoundry_opc::{OpcError, OpcPackage, PackagePatch};
use bitefoundry_xlsx::*;

const BOOK: &str = "xl/workbook.xml";
const BOOK_RELS: &str = "xl/_rels/workbook.xml.rels";
const SHEET: &str = "xl/worksheets/sheet1.xml";
const STYLES: &str = "xl/styles.xml";
const DRAWING: &str = "xl/drawings/drawing1.xml";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn fixture(name: &str) -> Vec<u8> {
    let dir = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../bitefoundry-opc/tests/fixtures/"
    );
    std::fs::read(format!("{dir}{name}")).unwrap()
}

fn open(bytes: Vec<u8>) -> XlsxWorkbook {
    XlsxWorkbook::from_bytes(bytes, Default::default()).unwrap()
}

fn package(bytes: &[u8]) -> OpcPackage {
    OpcPackage::from_bytes(bytes.to_vec(), Default::default()).unwrap()
}

/// `bytes` with `change` made to a part, which is added when it is not there.
fn with(bytes: &[u8], part: &str, change: impl Fn(String) -> String) -> Vec<u8> {
    let package = package(bytes);
    let mut patch = PackagePatch::default();
    match package.read_part_xml_utf8(part) {
        Ok(xml) => patch.replace(part, change(xml)),
        Err(_) => patch.add(part, change(String::new())),
    };
    package.save_patched_to_bytes(&patch).unwrap()
}

/// A workbook of Sheet1, with these rows and worksheet children after them, and Sheet2. Style 1
/// hides its formula.
fn book(rows: &str, after: &str) -> Vec<u8> {
    let add = XlsxEdit::Sheet(SheetEdit::Add {
        name: "Sheet2".into(),
        after_sheet_id: Some(1),
        sheet_id: Some(2),
    });
    let blank = XlsxWorkbook::create_blank().unwrap();
    let bytes = blank
        .apply_edits_bytes(&[add], EditOptions::default())
        .unwrap()
        .0;
    let data = format!("<sheetData>{rows}</sheetData>{after}");
    let bytes = with(&bytes, SHEET, |x| x.replace("<sheetData/>", &data));
    let xf = r#"<xf applyProtection="1"><protection hidden="1"/></xf></cellXfs>"#;
    with(&bytes, STYLES, |x| x.replace("</cellXfs>", xf))
}

fn set(sheet_id: u32, a1: &str, n: f64) -> XlsxEdit {
    XlsxEdit::Set {
        sheet_id,
        coord: CellCoord::from_a1(a1).unwrap(),
        value: EditValue::Number(n),
    }
}

fn raw(part: &str, xpath: &str, action: RawAction, fragment: Option<&str>) -> XlsxEdit {
    let xml_fragment = fragment.map(String::from);
    XlsxEdit::RawSet(RawSet {
        xml_fragment,
        ..RawSet::new(part, xpath, action)
    })
}

fn attr(part: &str, xpath: &str, name: &str, value: &str) -> XlsxEdit {
    let (attr_name, attr_value) = (Some(name.into()), Some(value.into()));
    XlsxEdit::RawSet(RawSet {
        attr_name,
        attr_value,
        ..RawSet::new(part, xpath, RawAction::SetAttr)
    })
}

fn take_id(part: &str, xpath: &str, from: usize) -> XlsxEdit {
    let (attr_name, attr_value_from_op) = (Some("r:id".into()), Some(from));
    XlsxEdit::RawSet(RawSet {
        attr_name,
        attr_value_from_op,
        ..RawSet::new(part, xpath, RawAction::SetAttr)
    })
}

fn add(parent: &str, part: &str, content_type: &str, kind: &str, bytes: &[u8]) -> XlsxEdit {
    XlsxEdit::AddPart(AddPart {
        parent_part: parent.into(),
        part_path: part.into(),
        content_type: content_type.into(),
        rel_type: format!("{REL}/{kind}"),
        bytes: bytes.into(),
    })
}

fn apply(bytes: &[u8], edits: &[XlsxEdit]) -> Result<Vec<u8>, XlsxError> {
    let opts = EditOptions::default();
    let mut live = open(bytes.to_vec());
    let applied = live.apply_in_memory_deferred(edits, opts).map(drop);
    let out = open(bytes.to_vec()).apply_edits_bytes(edits, opts);
    assert_eq!(out.is_ok(), applied.is_ok());
    if out.is_err() {
        // the whole batch is undone
        assert!(!live.has_overlay());
        assert_eq!(live.to_zip_bytes().unwrap(), bytes);
    }
    let out = out?.0;
    assert_eq!(validate(&out).errors, []);
    Ok(out)
}

fn refused(bytes: &[u8], edits: &[XlsxEdit], said: &str) {
    let e = apply(bytes, edits).unwrap_err().to_string();
    assert!(e.contains(said), "{e}");
}

#[test]
fn raw_edits_compose_with_the_edits_around_them() {
    let bytes = book("", "");
    let cell = r#"<c r="B1"><v>5</v></c>"#;
    let batch = [
        set(1, "A1", 1.),
        raw(
            SHEET,
            "/worksheet/sheetData/row[@r='1']",
            RawAction::Append,
            Some(cell),
        ),
        set(1, "C1", 3.),
        attr(SHEET, "//x:c[@r='A1']", "s", "1"),
        set(1, "B1", 6.),
    ];
    let out = open(apply(&bytes, &batch).unwrap());
    let cells = out.raw_xml(SHEET, Some("//c/v"), None, None).unwrap().xml;
    assert_eq!(cells, "<v>1</v>\n<v>6</v>\n<v>3</v>");
    let first = out
        .raw_xml(SHEET, Some("(//s:c)[1]"), None, None)
        .unwrap()
        .xml;
    assert!(first.contains(r#"s="1""#), "{first}");

    let two = |last: XlsxEdit| [&batch[..], &[last]].concat();
    refused(
        &bytes,
        &two(raw(SHEET, "//c", RawAction::Remove, None)),
        "matches 3 elements",
    );
    refused(
        &bytes,
        &two(raw(SHEET, "//d", RawAction::Remove, None)),
        "matches no element",
    );
    refused(
        &bytes,
        &two(raw(SHEET, "//row", RawAction::Append, Some("<c>"))),
        "at byte offset",
    );
    refused(
        &bytes,
        &two(raw(SHEET, "//row", RawAction::Append, Some("<!DOCTYPE c>"))),
        "DOCTYPE",
    );
    // what the workbook reader cannot read back is refused too
    assert!(apply(&bytes, &two(attr(SHEET, "//c[@r='B1']", "r", "?"))).is_err());
}

#[test]
fn a_raw_error_names_its_edit() {
    let edits = [
        set(1, "A1", 1.),
        raw(SHEET, "//nothing", RawAction::Remove, None),
    ];
    let mut trace = EditTrace::default();
    let mut wb = open(book("", ""));
    let out = wb.apply_in_memory_deferred_traced(&edits, EditOptions::default(), &mut trace);
    match out.map(drop) {
        Err(XlsxError::BatchError { index, message, .. }) => {
            assert_eq!(index, 2);
            assert!(message.contains("matches no element"), "{message}");
        }
        other => panic!("{other:?}"),
    }
}

#[test]
fn raw_values_ask_for_recalculation_but_raw_layout_does_not() {
    let bytes = book(
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row>"#,
        "",
    );
    let value = raw(
        SHEET,
        "//c[@r='A1']/v",
        RawAction::Replace,
        Some("<v>4</v>"),
    );
    let mut wb = open(bytes.clone());
    let (_, diff) = wb
        .apply_in_memory_deferred(&[value], EditOptions::default())
        .unwrap();
    assert!(wb.full_calc_on_load() && !diff.updates.is_empty());
    let mut wb = open(bytes);
    let font = attr(STYLES, "/styleSheet/fonts", "count", "1");
    let before = wb.raw_xml(BOOK, None, None, None).unwrap();
    let batch = wb.apply_in_memory_deferred(&[font], EditOptions::default());
    assert!(batch.unwrap().1.updates.is_empty());
    assert_eq!(wb.raw_xml(BOOK, None, None, None).unwrap(), before);
}

#[test]
fn a_shared_string_changed_raw_is_read_by_later_edits() {
    let bytes = fixture("budget_kr.xlsx");
    let sst = "xl/sharedStrings.xml";
    let edits = [
        raw(
            sst,
            "/sst/si[1]",
            RawAction::Replace,
            Some("<si><t>raw text</t></si>"),
        ),
        set(1, "Z1", 1.),
    ];
    let out = open(apply(&bytes, &edits).unwrap());
    let first = out
        .raw_xml(sst, Some("/sst/si[1]"), None, None)
        .unwrap()
        .xml;
    assert_eq!(first, "<si><t>raw text</t></si>");
}

/// The chart part of the fixture's drawing, and an anchor to show it once more.
fn chart(bytes: &[u8]) -> (Vec<u8>, String) {
    let wb = open(bytes.to_vec());
    let chart = package(bytes).read_part("xl/charts/chart1.xml").unwrap();
    let anchor = wb.raw_xml(DRAWING, Some("/xdr:wsDr/xdr:twoCellAnchor[1]"), None, None);
    (chart, anchor.unwrap().xml)
}

#[test]
fn a_recreated_chart_does_not_revive_the_id_of_a_deleted_one() {
    const CHART3: &str = "xl/charts/chart3.xml";
    const TYPE: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
    let bytes = fixture("budget_excel_chart.xlsx");
    let mut info = open(bytes.clone()).charts(1).unwrap().remove(0);
    let old = info.id.clone();
    (info.id, info.part_path) = (String::new(), String::new());
    let chart_add = XlsxEdit::Chart(ChartEdit::Add {
        sheet_id: 1,
        chart: info,
    });
    // xl/charts/chart2.xml with rId2, so that the raw part is chart3 with rId3
    let bytes = apply(&bytes, std::slice::from_ref(&chart_add)).unwrap();
    let (part, anchor) = chart(&bytes);
    let frame = "//c:chart";
    let anchor = anchor.replace(&format!(r#"id="{old}""#), r#"id="77""#);
    let mut batch = vec![
        add(DRAWING, CHART3, TYPE, "chart", &part),
        raw(DRAWING, "/xdr:wsDr", RawAction::Append, Some(&anchor)),
        take_id(DRAWING, &format!("({frame})[3]"), 0),
    ];
    let state = |bytes: &[u8]| {
        let rel = open(bytes.to_vec())
            .raw_xml(
                "xl/drawings/_rels/drawing1.xml.rels",
                Some("//rel:Relationship[@Id='rId3']"),
                None,
                None,
            )
            .unwrap();
        (
            package(bytes).read_part(CHART3).ok(),
            rel.xml.contains("chart3.xml"),
        )
    };
    let added = apply(&bytes, &batch).unwrap();
    assert_eq!(state(&added), (Some(part.clone()), true));
    let charts = open(added).charts(1).unwrap();
    let id = charts
        .iter()
        .find(|c| c.part_path == CHART3)
        .unwrap()
        .id
        .clone();
    batch.push(XlsxEdit::Chart(ChartEdit::Delete { sheet_id: 1, id }));
    assert_eq!(state(&apply(&bytes, &batch).unwrap()), (None, false));
    batch.push(chart_add);
    // the same name and the same id, but another part
    let (again, linked) = state(&apply(&bytes, &batch).unwrap());
    assert!(linked && again.unwrap() != part);
    batch.push(take_id(DRAWING, &format!("({frame})[3]"), 0));
    refused(
        &bytes,
        &batch,
        "edit 5 (0-based): attr_value_from_op 0 names a part that a later edit deleted",
    );
}

#[test]
fn an_id_needs_its_own_part_and_a_live_relationship() {
    let bytes = book("", "");
    let png = add(SHEET, "xl/media/i.png", "image/png", "image", b"\x89PNG<");
    let picture = raw(
        SHEET,
        "/worksheet",
        RawAction::Append,
        Some(r#"<picture r:id=""/>"#),
    );
    let out = apply(
        &bytes,
        &[png.clone(), picture.clone(), take_id(SHEET, "//picture", 0)],
    )
    .unwrap();
    assert_eq!(
        package(&out).read_part("xl/media/i.png").unwrap(),
        b"\x89PNG<"
    );
    let out = open(out)
        .raw_xml(SHEET, Some("//picture[@r:id='rId1']"), None, None)
        .unwrap();
    assert_eq!(out.matches, 1);

    let rels = "xl/worksheets/_rels/sheet1.xml.rels";
    let target = attr(rels, "//rel:Relationship", "Target", "../styles.xml");
    refused(
        &bytes,
        &[png.clone(), picture, target, take_id(SHEET, "//picture", 0)],
        "no longer leads",
    );
    refused(
        &bytes,
        &[png, take_id(BOOK, "/workbook", 0)],
        "not of this part",
    );
    for (xml, said) in [
        ("<root><item></root>", "at byte offset"),
        ("<!DOCTYPE a><a/>", "DOCTYPE"),
    ] {
        let part = add(
            "",
            "customXml/item1.xml",
            "application/xml",
            "customXml",
            xml.as_bytes(),
        );
        refused(&bytes, &[part], said);
    }
}

const PROTECTED: &str = r#"<sheetProtection sheet="1"/>"#;
const ROWS: &str =
    r#"<row r="1"><c r="A1"><f>1+1</f><v>2</v></c><c r="B1" s="1"><f>2+2</f><v>4</v></c></row>"#;

#[test]
fn hidden_formulas_of_a_protected_sheet_are_not_read() {
    let bytes = book(ROWS, PROTECTED);
    let read = |bytes: &[u8], part: &str, xpath: Option<&str>, limit: Option<usize>| {
        open(bytes.to_vec())
            .raw_xml(part, xpath, None, limit)
            .map(|r| r.xml)
    };
    for (xpath, limit) in [
        (None, None),
        (None, Some(1)),
        (Some("//row"), None),
        (Some("//c[@r='B1']"), None),
        (Some("//f"), None),
        (Some("(//f)[2]"), None),
        (Some("//sheetData"), None),
    ] {
        for part in [SHEET, "/XL/worksheets/SHEET1.xml"] {
            match read(&bytes, part, xpath, limit) {
                Err(XlsxError::ProtectedSheet { sheet, coord }) => {
                    assert_eq!((sheet.as_str(), coord.as_deref()), ("Sheet1", Some("B1")));
                }
                other => panic!("{xpath:?}: {other:?}"),
            }
        }
    }
    assert_eq!(
        read(&bytes, SHEET, Some("//c[@r='A1']/f"), None).unwrap(),
        "<f>1+1</f>"
    );
    // the value beside a hidden formula is on show
    assert_eq!(
        read(&bytes, SHEET, Some("//c[@r='B1']/v"), None).unwrap(),
        "<v>4</v>"
    );
    assert_eq!(
        read(&bytes, SHEET, Some("//sheetProtection"), None).unwrap(),
        PROTECTED
    );
    read(&bytes, "xl/worksheets/sheet2.xml", None, None).unwrap();
    // nothing is hidden while the sheet is not protected
    assert!(read(&book(ROWS, ""), SHEET, None, None)
        .unwrap()
        .contains("2+2"));

    // a table repeats the formula of its column
    let table = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:B2"><autoFilter ref="A1:B2"/><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"><calculatedColumnFormula>2+2</calculatedColumnFormula></tableColumn></tableColumns></table>"#;
    let path = "xl/tables/table1.xml";
    let edits = [
        add(
            SHEET,
            path,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
            "table",
            table.as_bytes(),
        ),
        raw(
            SHEET,
            "/worksheet",
            RawAction::Append,
            Some(r#"<tableParts count="1"><tablePart r:id=""/></tableParts>"#),
        ),
        take_id(SHEET, "//tablePart", 0),
        raw(
            SHEET,
            "/worksheet/sheetData",
            RawAction::InsertAfter,
            Some(PROTECTED),
        ),
    ];
    let bytes = apply(&book(ROWS, ""), &edits).unwrap();
    assert!(read(&bytes, path, None, Some(5)).is_err());
    assert!(read(&bytes, path, Some("//tableColumn[2]"), None).is_err());
    for path in [path, "/XL/Tables/TABLE1.xml"] {
        read(&bytes, path, Some("//tableColumn[1]"), None).unwrap();
        assert!(matches!(
            read(&bytes, path, Some("//tableColumn[2]"), None),
            Err(XlsxError::ProtectedSheet { .. })
        ));
    }
}

#[test]
fn protection_covers_every_part_a_raw_edit_could_get_around_it_with() {
    let forced = EditOptions {
        force_unprotect: true,
        ..Default::default()
    };
    let run = |bytes: &[u8], edit: &XlsxEdit, opts| {
        open(bytes.to_vec())
            .apply_edits_bytes(std::slice::from_ref(edit), opts)
            .map(|o| o.0)
    };
    let types = "[Content_Types].xml";
    let png = |parent: &str| add(parent, "xl/media/i.png", "image/png", "image", b"x");
    let bytes = book(ROWS, PROTECTED);
    let edits = [
        raw(SHEET, "//sheetProtection", RawAction::Remove, None),
        attr(STYLES, "//cellXfs/xf[2]/protection", "hidden", "0"),
        attr(BOOK, "/workbook", "conformance", "transitional"),
        attr(
            BOOK_RELS,
            "//rel:Relationship[1]",
            "Target",
            "worksheets/sheet1.xml",
        ),
        raw(
            types,
            "/ct:Types",
            RawAction::Append,
            Some(r#"<Default Extension="q" ContentType="a/q"/>"#),
        ),
        png(SHEET),
        png(BOOK),
    ];
    for edit in &edits {
        let e = run(&bytes, edit, EditOptions::default()).unwrap_err();
        assert!(
            matches!(e, XlsxError::ProtectedSheet { .. }),
            "{edit:?}: {e}"
        );
    }
    // the other sheet is free
    let free = attr("xl/worksheets/sheet2.xml", "/worksheet/sheetData", "x", "1");
    run(&bytes, &free, EditOptions::default()).unwrap();
    run(
        &bytes,
        &png("xl/worksheets/sheet2.xml"),
        EditOptions::default(),
    )
    .unwrap();
    run(&bytes, &png(""), EditOptions::default()).unwrap();
    // forcing lifts the protection of the sheet whose part changes, and of no other
    let is_protected = |bytes: Vec<u8>| open(bytes).sheet_protection("Sheet1").unwrap().protected;
    let value = raw(SHEET, "//c[@r='B1']/v", RawAction::Remove, None);
    assert!(!is_protected(run(&bytes, &value, forced).unwrap()));
    assert!(is_protected(run(&bytes, &free, forced).unwrap()));

    let locked = with(&book(ROWS, ""), BOOK, |x| {
        x.replacen(
            "<sheets>",
            r#"<workbookProtection lockStructure="1"/><sheets>"#,
            1,
        )
    });
    for edit in &edits[2..5] {
        assert!(matches!(
            run(&locked, edit, EditOptions::default()),
            Err(XlsxError::ProtectedWorkbook)
        ));
    }
    run(&locked, &edits[1], EditOptions::default()).unwrap();
    let out = run(&locked, &edits[2], forced).unwrap();
    assert!(!open(out).workbook_protection().lock_structure);
}

#[test]
fn sheets_signatures_and_macros_are_respected() {
    let bytes = book("", "");
    for edit in [
        raw(BOOK, "//sheet[2]", RawAction::Remove, None),
        attr(BOOK, "//sheet[2]", "sheetId", "9"),
        attr(
            BOOK_RELS,
            "//rel:Relationship[@Target='worksheets/sheet2.xml']",
            "Target",
            "worksheets/sheet1.xml",
        ),
    ] {
        assert!(
            apply(&bytes, std::slice::from_ref(&edit)).is_err(),
            "{edit:?}"
        );
    }
    // a whole sheet can be added raw; the workbook is read after each edit, so its entry starts
    // with an id that exists
    let xml = package(&bytes)
        .read_part("xl/worksheets/sheet2.xml")
        .unwrap();
    let ty = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
    let first = open(bytes.clone())
        .raw_xml(BOOK, Some("//sheet[1]"), None, None)
        .unwrap()
        .xml;
    let entry = first
        .replace("Sheet1", "Raw")
        .replace(r#"sheetId="1""#, r#"sheetId="7""#);
    let edits = [
        add(BOOK, "xl/worksheets/sheet7.xml", ty, "worksheet", &xml),
        raw(BOOK, "//sheets", RawAction::Append, Some(&entry)),
        take_id(BOOK, "//sheet[@sheetId='7']", 0),
        set(7, "A1", 7.),
    ];
    let out = open(apply(&bytes, &edits).unwrap());
    assert_eq!(out.info().sheets[2].part_path, "xl/worksheets/sheet7.xml");
    let value = raw(
        SHEET,
        "/worksheet/sheetData",
        RawAction::Replace,
        Some("<sheetData/>"),
    );
    let signed = with(&bytes, "_xmlsignatures/sig1.xml", |_| "<x/>".into());
    let e = open(signed)
        .apply_edits_bytes(&[value], EditOptions::default())
        .unwrap_err();
    assert!(
        matches!(e, XlsxError::Opc(OpcError::DigitallySigned(_))),
        "{e}"
    );
    let macros = fixture("budget_macro.xlsm");
    let drop = raw(
        BOOK_RELS,
        "//rel:Relationship[@Target='vbaProject.bin']",
        RawAction::Remove,
        None,
    );
    refused(&macros, &[drop], "macros");
    // an Override goes before the Default that marks the project
    let types = "[Content_Types].xml";
    let hide =
        r#"<Override PartName="/xl/vbaProject.bin" ContentType="application/octet-stream"/>"#;
    let hide = raw(types, "/ct:Types", RawAction::Append, Some(hide));
    refused(&macros, &[hide], "macros");
    // the same type may come from an Override instead
    let project = |ty: &str| {
        let new = format!(r#"<Override PartName="/xl/vbaProject.bin" ContentType="{ty}"/>"#);
        let default = "//ct:Default[@Extension='bin']";
        raw(types, default, RawAction::Replace, Some(&new))
    };
    apply(&macros, &[project("application/vnd.ms-office.vbaProject")]).unwrap();
    refused(&macros, &[project("application/octet-stream")], "macros");
}

#[test]
fn validate_reports_workbook_faults() {
    let codes = |bytes: &[u8]| {
        let report = validate(bytes);
        assert_eq!(report.valid, report.errors.is_empty());
        let codes = report.errors.into_iter().map(|e| e.code);
        codes.collect::<Vec<_>>()
    };
    for name in [
        "budget_kr.xlsx",
        "budget_excel_chart.xlsx",
        "budget_date1904.xlsx",
        "budget_macro.xlsm",
    ] {
        assert_eq!(codes(&fixture(name)), [""; 0], "{name}");
    }
    assert_eq!(codes(b"PK"), ["invalid_zip"]);
    let merges = |refs: &[&str]| {
        let cells: String = refs
            .iter()
            .map(|r| format!(r#"<mergeCell ref="{r}"/>"#))
            .collect();
        codes(&book("", &format!("<mergeCells>{cells}</mergeCells>")))
    };
    assert_eq!(merges(&["A1:B2", "C1:D9", "A3:B4", "E5:F5"]), [""; 0]);
    assert_eq!(
        merges(&["C8:C9", "A1:B2", "B2:C8"]),
        ["overlapping_merge"; 2]
    );
    assert_eq!(merges(&["A1:?"]), ["invalid_merge"]);

    let bytes = book("", "");
    let chartsheet = with(&bytes, BOOK_RELS, |x| {
        let (a, b) = x.split_once("worksheets/sheet2.xml").unwrap();
        let at = a.rfind("<Relationship ").unwrap();
        let end = b.find('>').unwrap();
        let tag = format!("{}worksheets/sheet2.xml{}", &a[at..], &b[..end]);
        format!(
            "{}{}{}",
            &a[..at],
            tag.replace("/worksheet\"", "/chartsheet\""),
            &b[end..]
        )
    });
    assert_ne!(chartsheet, bytes);
    // the relationship and the root element have to agree on the kind of sheet
    assert_eq!(codes(&chartsheet), ["missing_sheet_part"]);
    let chartsheet = with(&chartsheet, "xl/worksheets/sheet2.xml", |_| {
        CHARTSHEET.into()
    });
    assert_eq!(codes(&chartsheet), [""; 0]);
    let styles = with(&bytes, BOOK_RELS, |x| {
        x.replace("worksheets/sheet2.xml", "styles.xml")
    });
    assert_eq!(codes(&styles), ["missing_sheet_part"]);
    let gone = with(&bytes, BOOK_RELS, |x| {
        x.replace("worksheets/sheet2.xml", "worksheets/gone.xml")
    });
    assert_eq!(codes(&gone), ["missing_target_part", "missing_sheet_part"]);
    // the namespace of legacy drawings is not that of a worksheet or a workbook
    let sheet = |ns: &str| {
        codes(&with(&bytes, SHEET, |_| {
            format!(r#"<worksheet xmlns="{ns}"/>"#)
        }))
    };
    const SML: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const LEGACY: &str = "urn:schemas-microsoft-com:office:excel";
    assert_eq!(sheet(SML), [""; 0]);
    assert_eq!(
        sheet("http://purl.oclc.org/ooxml/spreadsheetml/main"),
        [""; 0]
    );
    assert_eq!(sheet(LEGACY), ["missing_sheet_part"]);
    let legacy = with(&bytes, BOOK, |x| x.replace(SML, LEGACY));
    assert_eq!(codes(&legacy), ["wrong_main_part"]);
}

const CHARTSHEET: &str =
    r#"<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#;

#[test]
fn a_chart_sheet_is_not_detached() {
    let ty = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml";
    let first = open(book("", "")).raw_xml(BOOK, Some("//sheet[1]"), None, None);
    let entry = first.unwrap().xml.replace("Sheet1", "Chart");
    let entry = entry.replace(r#"sheetId="1""#, r#"sheetId="7""#);
    let edits = [
        add(
            BOOK,
            "xl/chartsheets/sheet1.xml",
            ty,
            "chartsheet",
            CHARTSHEET.as_bytes(),
        ),
        raw(BOOK, "//sheets", RawAction::Append, Some(&entry)),
        take_id(BOOK, "//sheet[@sheetId='7']", 0),
    ];
    let bytes = apply(&book("", ""), &edits).unwrap();
    let rel = "//rel:Relationship[@Target='chartsheets/sheet1.xml']";
    let id = open(bytes.clone())
        .raw_xml(BOOK, Some("//sheet[1]"), None, None)
        .unwrap()
        .xml;
    let id = id
        .split("r:id=\"")
        .nth(1)
        .unwrap()
        .split('"')
        .next()
        .unwrap()
        .to_owned();
    for edit in [
        attr(BOOK_RELS, rel, "Target", "worksheets/sheet1.xml"),
        attr(BOOK_RELS, rel, "Target", "styles.xml"),
        attr(BOOK_RELS, rel, "Type", &format!("{REL}/dialogsheet")),
        raw(BOOK_RELS, rel, RawAction::Remove, None),
        attr(BOOK, "//sheet[@sheetId='7']", "r:id", &id),
        raw(BOOK, "//sheet[@sheetId='7']", RawAction::Remove, None),
    ] {
        refused(&bytes, &[edit], "would detach a sheet");
    }
    // two sheets cannot trade their parts, by the ids or by the relationships
    let swap = |part: &str, xpath: &str, a: &str, b: &str| {
        let xml = open(bytes.clone()).raw_xml(part, Some(xpath), None, None);
        let xml = xml.unwrap().xml;
        assert!(xml.contains(a) && xml.contains(b), "{xml}");
        let new = xml.replace(a, "\0").replace(b, a).replace('\0', b);
        raw(part, xpath, RawAction::Replace, Some(&new))
    };
    let chart_id = open(bytes.clone())
        .raw_xml(BOOK_RELS, Some(rel), None, None)
        .unwrap()
        .xml;
    let chart_id = chart_id.split("Id=\"").nth(1).unwrap();
    let chart_id = chart_id.split('"').next().unwrap();
    let ids = [&id, chart_id].map(|id| format!("\"{id}\""));
    for edit in [
        swap(BOOK, "//sheets", &ids[0], &ids[1]),
        swap(BOOK_RELS, "/rel:Relationships", &ids[0], &ids[1]),
    ] {
        refused(&bytes, &[edit], "would detach a sheet");
    }
    // nor can a sheet take the part of one the batch adds
    let [add, append, _] = &edits;
    let take = take_id(BOOK, "//sheet[1]", 0);
    let batch = [add.clone(), append.clone(), take];
    refused(&book("", ""), &batch, "would detach a sheet");
    apply(
        &bytes,
        &[attr(BOOK, "//sheet[@sheetId='7']", "name", "Other")],
    )
    .unwrap();
}

#[test]
fn raw_values_are_validated_and_blamed_on_their_edit() {
    let rule = r#"<dataValidations count="1"><dataValidation type="decimal" operator="greaterThan" showErrorMessage="1" sqref="A1:B9"><formula1>0</formula1></dataValidation></dataValidations>"#;
    let bytes = book(
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>1</v></c></row>"#,
        rule,
    );
    let value = |cell: &str, n: &str| {
        let (path, v) = (format!("//c[@r='{cell}']/v"), format!("<v>{n}</v>"));
        raw(SHEET, &path, RawAction::Replace, Some(&v))
    };
    let blamed = |edits: &[XlsxEdit]| match apply(&bytes, edits) {
        Err(XlsxError::ValidationFailed { index, coord, .. }) => (index, coord),
        other => panic!("{other:?}"),
    };
    let a1 = |index| (index, "A1".to_string());
    assert_eq!(blamed(&[value("A1", "-5")]), a1(1));
    assert_eq!(blamed(&[set(1, "A1", 2.), value("A1", "-5")]), a1(2));
    assert_eq!(
        blamed(&[set(1, "A1", 2.), value("A1", "-5"), set(1, "B1", 3.)]),
        a1(2)
    );
    assert_eq!(blamed(&[value("A1", "5"), set(1, "A1", -2.)]), a1(2));
    apply(&bytes, &[value("A1", "-5"), set(1, "A1", 2.)]).unwrap();
    // a cell the raw edit leaves alone stays the matter of the edit that wrote it
    assert_eq!(blamed(&[set(1, "A1", -2.), value("B1", "5")]), a1(1));
}

#[test]
fn formulas_follow_a_shared_string_changed_in_place() {
    const SST: &str = "xl/sharedStrings.xml";
    let ty = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
    let table = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>abc</t></si><si><t>x</t></si></sst>"#;
    let bytes = apply(
        &book("", ""),
        &[add(BOOK, SST, ty, "sharedStrings", table.as_bytes())],
    );
    let rows = r#"<sheetData><row r="2"><c r="A2" t="s"><v>0</v></c><c r="B2"><f>LEN(A2)</f><v>3</v></c><c r="C2" t="s"><v>1</v></c><c r="D2"><f>LEN(C2)</f><v>1</v></c></row></sheetData>"#;
    let bytes = with(&bytes.unwrap(), SHEET, |x| {
        x.replace("<sheetData></sheetData>", rows)
    });
    let edit = raw(
        SST,
        "/sst/si[1]/t",
        RawAction::Replace,
        Some("<t>abcdefgh</t>"),
    );
    let shown = |wb: &XlsxWorkbook, cell: &str| {
        let path = format!("//c[@r='{cell}']/v");
        wb.raw_xml(SHEET, Some(&path), None, None).unwrap().xml
    };
    let mut wb = open(bytes.clone());
    assert_eq!(shown(&wb, "B2"), "<v>3</v>");
    wb.apply_in_memory_deferred(std::slice::from_ref(&edit), EditOptions::default())
        .unwrap();
    // the stale value goes, and only that one
    assert_eq!(
        (shown(&wb, "B2"), shown(&wb, "D2")),
        ("".into(), "<v>1</v>".into())
    );
    assert!(wb.full_calc_on_load());
    let now = open(apply(&bytes, &[edit]).unwrap());
    let want = if cfg!(feature = "calc") {
        "<v>8</v>"
    } else {
        ""
    };
    assert_eq!(
        (shown(&now, "B2").as_str(), shown(&now, "D2").as_str()),
        (want, "<v>1</v>")
    );
}

#[test]
fn the_outcome_lists_the_added_parts() {
    let run = |edits: &[XlsxEdit]| {
        let wb = open(book("", ""));
        wb.apply_edits_bytes(edits, EditOptions::default())
            .unwrap()
            .1
            .added_parts
    };
    let png = |name: &str| add(SHEET, name, "image/png", "image", b"x");
    let edits = [
        png("xl/media/a.png"),
        set(1, "A1", 1.),
        png("xl/media/b.png"),
    ];
    let part = |name: &str, id: &str| AddedPart {
        parent_part: SHEET.into(),
        part_path: name.into(),
        rel_id: id.into(),
    };
    let (a, b) = (
        part("xl/media/a.png", "rId1"),
        part("xl/media/b.png", "rId2"),
    );
    assert_eq!(run(&edits), [a, b.clone()]);
    let rels = "xl/worksheets/_rels/sheet1.xml.rels";
    let unlink = raw(
        rels,
        "//rel:Relationship[@Id='rId1']",
        RawAction::Remove,
        None,
    );
    assert_eq!(run(&[&edits[..], &[unlink]].concat()), [b]);
    assert_eq!(run(&edits[1..2]), []);
}

#[test]
fn an_added_part_keeps_its_index_after_a_range() {
    let range = XlsxEdit::SetRange {
        sheet_id: 1,
        start: CellCoord::from_a1("A1").unwrap(),
        rows: vec![vec![InputValue::Number(1.), InputValue::Number(2.)]],
        parse_formulas: false,
        style_patch: None,
    };
    let png = add(SHEET, "xl/media/i.png", "image/png", "image", b"\x89PNG<");
    let picture = raw(
        SHEET,
        "/worksheet",
        RawAction::Append,
        Some(r#"<picture r:id=""/>"#),
    );
    let batch = |from| {
        let id = take_id(SHEET, "//picture", from);
        [range.clone(), png.clone(), picture.clone(), id]
    };
    let bytes = book("", "");
    let out = open(apply(&bytes, &batch(1)).unwrap());
    let found = out.raw_xml(SHEET, Some("//picture[@r:id='rId1']"), None, None);
    assert_eq!(found.unwrap().matches, 1);
    let view = open(bytes.clone()).staged_view(&batch(1), true, EditOptions::default());
    assert!(view.is_ok());
    // the index the range takes up once it is split into cells names nothing
    refused(
        &bytes,
        &batch(2),
        "edit 3 (0-based): attr_value_from_op 2 is not an earlier add_part",
    );
}
