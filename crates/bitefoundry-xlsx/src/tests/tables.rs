//! `set_range` input, tables and queries.
use super::*;
use std::collections::BTreeMap;

fn add(name: &str, r: &str) -> TableEdit {
    TableEdit::Add {
        sheet_id: 1,
        name: name.into(),
        range: area(r),
        columns: None,
        has_header: true,
        auto_filter: true,
        totals_row: false,
        totals_functions: BTreeMap::new(),
        style: None,
    }
}

fn update(name: &str) -> TableEdit {
    TableEdit::Update {
        name: name.into(),
        new_name: None,
        columns: None,
        has_header: None,
        auto_filter: None,
        totals_row: None,
        totals_functions: BTreeMap::new(),
        style: None,
    }
}

fn sums(columns: &[&str]) -> BTreeMap<String, TotalsFunction> {
    columns
        .iter()
        .map(|c| (c.to_string(), TotalsFunction::Sum))
        .collect()
}

const DATA: &[(&str, &str)] = &[
    ("A1", "'Region"),
    ("B1", "'Rev"),
    ("A2", "'KR"),
    ("B2", "4"),
    ("A3", "'US"),
    ("B3", "6"),
];

fn sheet1(cells: &[(&str, &str)], tail: &str) -> Vec<u8> {
    book(
        &[
            Sheet {
                cells,
                tail,
                ..Sheet::default()
            },
            Sheet::default(),
        ],
        "",
    )
}

fn table(wb: &XlsxWorkbook, name: &str) -> TableInfo {
    wb.tables().into_iter().find(|t| t.name == name).unwrap()
}

fn message(bytes: &[u8], edits: &[XlsxEdit]) -> String {
    let messages: Vec<_> = modes()
        .into_iter()
        .map(|d| refused(bytes, edits, d).2)
        .collect();
    assert!(messages.iter().all(|m| *m == messages[0]), "{messages:?}");
    messages[0].clone()
}

#[test]
fn set_range_keeps_text_unless_formulas_are_asked_for() {
    let bytes = sheet1(&[("D2", "5")], "");
    let rows = vec![
        vec!["0012", "+12", "TRUE", "=CMD()"]
            .into_iter()
            .map(|s| InputValue::Text(s.into()))
            .collect(),
        vec![
            InputValue::Number(1.5),
            InputValue::Bool(true),
            InputValue::Text("=".into()),
            InputValue::Null,
        ],
        vec![InputValue::Text("=1+1".into())],
    ];
    let bold = StylePatch {
        bold: PatchField::Set(true),
        ..StylePatch::default()
    };
    let edit = |parse_formulas, rows: &Vec<Vec<InputValue>>| XlsxEdit::SetRange {
        sheet_id: 1,
        start: at("A1"),
        rows: rows.clone(),
        parse_formulas,
        style_patch: Some(bold.clone()),
    };
    let wb = open(&save(&bytes, &[edit(false, &rows)], false));
    assert_eq!(
        all_shown(&wb, "A1 B1 C1 D1 A2 B2 C2 D2 A3"),
        "0012 +12 TRUE =CMD() 1.5 TRUE =  =1+1"
    );
    let value = |a1| wb.get_cell("Sheet1", at(a1)).unwrap();
    assert_eq!(value("C1").value, CellValue::Text("TRUE".into()));
    assert_eq!(value("B2").value, CellValue::Bool(true));
    assert!(value("D1").formula.is_none() && value("A3").formula.is_none());
    assert!(wb.style_at(value("C3").style_index).font.bold);
    let wb = open(&save(&bytes, &[edit(true, &rows[2..].to_vec())], false));
    assert_eq!(
        (formula(&wb, "A1").as_str(), shown(&wb, "A1").as_str()),
        ("1+1", if CALC { "2" } else { "" })
    );
    // an address past the last column fails before anything is written, as the edit it came from
    let edits = [num("A9", 1.), range("XFD1", "1|2", false)];
    assert_eq!(refused(&bytes, &edits, true).0, 1);
}

#[test]
fn a_new_table_is_sorted_below_its_header() {
    let bytes = sheet1(&[], "");
    for (has_header, defer) in [(false, false), (true, false), (false, true)] {
        let sort = XlsxEdit::Sort(SortEdit {
            sheet_id: 1,
            owner: table_owner("rId1"),
            range: area("A1:A3"),
            has_header,
            case_sensitive: false,
            keys: vec![SortKey {
                col_offset: 0,
                descending: false,
            }],
        });
        let edits = [
            range("A1", "Price;2;1", false),
            XlsxEdit::Table(add("Prices", "A1:A3")),
            sort,
        ];
        let wb = open(&save(&bytes, &edits, defer));
        assert_eq!(all_shown(&wb, "A1 A2 A3"), "Price 1 2");
        assert_eq!(wb.full_calc_on_load(), defer || !CALC);
    }
    // one calculation at the end, and none without formulas
    #[cfg(feature = "calc")]
    for (cells, count) in [(&[][..], 0), (&[("C1", "=A2*10|0")][..], 1)] {
        let bytes = sheet1(cells, "");
        let edits = [
            range("A1", "Price;2;1", false),
            XlsxEdit::Table(add("Prices", "A1:A3")),
        ];
        crate::calc::EVALUATIONS.set(0);
        save(&bytes, &edits, false);
        assert_eq!(crate::calc::EVALUATIONS.get(), count);
    }
}

#[test]
fn tables_are_listed_with_what_they_were_given() {
    let mut edit = add("Sales", "A1:B4");
    if let TableEdit::Add {
        totals_row,
        totals_functions,
        ..
    } = &mut edit
    {
        (*totals_row, *totals_functions) = (true, sums(&["rev"]));
    }
    let bytes = save(&sheet1(DATA, ""), &[XlsxEdit::Table(edit)], false);
    let wb = open(&bytes);
    let t = table(&wb, "Sales");
    let column = |id, name: &str, f: Option<&str>| TableColumnInfo {
        id,
        name: name.into(),
        totals_function: f.map(str::to_owned),
    };
    assert_eq!(
        t,
        TableInfo {
            sheet_id: 1,
            sheet: "Sheet1".into(),
            rel_id: "rId1".into(),
            id: 1,
            name: "Sales".into(),
            range: area("A1:B4"),
            columns: vec![column(1, "Region", None), column(2, "Rev", Some("sum"))],
            header_rows: 1,
            totals_rows: 1,
            auto_filter: true,
            style: Some("TableStyleMedium2".into()),
        }
    );
    assert_eq!(formula(&wb, "B4"), "SUBTOTAL(109,Sales[Rev])");
    assert_eq!(shown(&wb, "B4"), if CALC { "10" } else { "" });
    assert!(part(&bytes, "xl/tables/table1.xml").contains(r#"<autoFilter ref="A1:B3"/>"#));
    assert!(part(&bytes, "xl/worksheets/sheet1.xml").contains(r#"<tableParts count="1">"#));
    assert!(part(&bytes, "[Content_Types].xml").contains("/xl/tables/table1.xml"));

    // headers come from the cells: blank ones are named, repeated ones numbered, numbers are text
    let cells = [("A1", "'x"), ("B1", "'X"), ("D1", "2024"), ("A2", "1")];
    let wb = open(&save(
        &sheet1(&cells, ""),
        &[XlsxEdit::Table(add("T", "A1:D2"))],
        false,
    ));
    let names: Vec<_> = table(&wb, "T")
        .columns
        .into_iter()
        .map(|c| c.name)
        .collect();
    assert_eq!(names, ["x", "X2", "Column3", "2024"]);
    assert_eq!(all_shown(&wb, "A1 B1 C1 D1"), "x X2 Column3 2024");
    assert_eq!(
        wb.get_cell("Sheet1", at("D1")).unwrap().value,
        CellValue::Text("2024".into())
    );
}

#[test]
fn ids_and_names_are_unique_in_the_workbook() {
    let names = "<definedName name=\"Rate\">Sheet1!$A$1</definedName>";
    let sheets = [
        Sheet {
            cells: DATA,
            ..Sheet::default()
        },
        Sheet {
            cells: DATA,
            ..Sheet::default()
        },
    ];
    let bytes = save(
        &book(&sheets, names),
        &[XlsxEdit::Table(add("Sales", "A1:B3"))],
        false,
    );
    let other = |name: &str| {
        let mut edit = add(name, "A1:B3");
        if let TableEdit::Add { sheet_id, .. } = &mut edit {
            *sheet_id = 2;
        }
        XlsxEdit::Table(edit)
    };
    for name in ["SALES", "rate", "A1", "R1C1", "R", "two words", "1st", ""] {
        assert!(!message(&bytes, &[other(name)]).is_empty(), "{name}");
    }
    let edits = [other("Costs"), XlsxEdit::Table(add("costs", "D1:E3"))];
    for defer in modes() {
        assert_eq!(refused(&bytes, &edits, defer).0, 1);
    }
    let out = save(&bytes, &edits[..1], false);
    let wb = open(&out);
    let costs = table(&wb, "Costs");
    // the same relationship id on another sheet is another table
    assert_eq!(
        (costs.id, costs.rel_id.as_str(), costs.sheet.as_str()),
        (2, "rId1", "Sheet2")
    );
    let sort = XlsxEdit::Sort(SortEdit {
        sheet_id: 2,
        owner: table_owner("rId1"),
        range: area("A1:B3"),
        has_header: false,
        case_sensitive: false,
        keys: vec![SortKey {
            col_offset: 1,
            descending: true,
        }],
    });
    let wb = open(&save(&out, &[sort], false));
    assert_eq!(
        all_shown(&wb, "A2 A3 Sheet2!A1 Sheet2!A2 Sheet2!A3"),
        "KR US Region US KR"
    );
}

#[test]
fn a_table_never_overwrites_cells_it_does_not_own() {
    let with = |edit: fn(&mut TableEdit)| {
        let mut t = add("T", "A1:B3");
        edit(&mut t);
        [XlsxEdit::Table(t)]
    };
    let renamed = with(|t| {
        if let TableEdit::Add { columns, .. } = t {
            *columns = Some(vec!["Region".into(), "Other".into()]);
        }
    });
    let totals = with(|t| {
        if let TableEdit::Add {
            totals_row,
            totals_functions,
            ..
        } = t
        {
            (*totals_row, *totals_functions) = (true, sums(&["Rev"]));
        }
    });
    let plain = with(|_| {});
    assert!(message(&sheet1(DATA, ""), &renamed).contains("Sheet1!B1"));
    assert!(message(&sheet1(DATA, ""), &totals).contains("Sheet1!B3"));
    let formula_header = [("A1", "=1+1|2"), ("B1", "'b"), ("A2", "1")];
    assert!(message(&sheet1(&formula_header, ""), &plain).contains("Sheet1!A1"));
    let spill = [
        ("A1", "'a"),
        ("B1", "{B1:C1}=SEQUENCE(1,2)|1"),
        ("C1", "2"),
        ("A2", "1"),
    ];
    let mut headers = add("T", "C1:C3");
    if let TableEdit::Add { columns, .. } = &mut headers {
        *columns = Some(vec!["2".into()]);
    }
    assert!(message(&sheet1(&spill, ""), &[XlsxEdit::Table(headers)]).contains("array"));
    let merged = r#"<mergeCells count="1"><mergeCell ref="B2:B3"/></mergeCells>"#;
    assert!(message(&sheet1(DATA, merged), &plain).contains("B2:B3"));
    assert!(message(&sheet1(DATA, r#"<autoFilter ref="A1:B3"/>"#), &plain).contains("AutoFilter"));
    assert!(message(&sheet1(DATA, ""), &[XlsxEdit::Table(add("T", "A1:B1"))]).contains("data row"));
    let both = [plain[0].clone(), XlsxEdit::Table(add("U", "B2:C5"))];
    assert_eq!(refused(&sheet1(DATA, ""), &both, true).0, 1);
    // protection: objects, and then the locks of the cells written
    let lock = r#"<sheetProtection sheet="1" objects="1"/>"#;
    assert!(message(&sheet1(DATA, lock), &plain).contains("protected"));
    let lock = r#"<sheetProtection sheet="1"/>"#;
    let blank = [("A2", "1")];
    assert!(
        message(&sheet1(&blank, lock), &[XlsxEdit::Table(add("T", "A1:A2"))]).contains("protected")
    );
    save(&sheet1(DATA, lock), &plain, false);
}

const SALES_USERS: &[(&str, &str)] = &[
    ("D1", "=SUM(Sales[Rev])|10"),
    ("D2", "=Sales[[#This Row],[Rev]]*2|8"),
    ("D3", "=ROWS(Sales[#All])|3"),
    (
        "D4",
        "=\"Sales[Rev]\"&COUNTA(Sales[[Region]:[Rev]])|'Sales[Rev]4",
    ),
];

/// A `Sales` table used by cells, a name, another sheet and a validation rule.
fn used_table() -> Vec<u8> {
    let cells = [DATA, SALES_USERS].concat();
    let rule = r#"<dataValidations count="1"><dataValidation type="custom" sqref="F1"><formula1>SUM(Sales[Rev])&gt;0</formula1></dataValidation></dataValidations>"#;
    let xml = r#"<table name="Sales" displayName="Sales" ref="A1:B3" totalsRowShown="0"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Rev"/></tableColumns><extLst><ext uri="{keep}"/></extLst></table>"#;
    let names = "<definedName name=\"Total\">SUM(Sales[Rev])</definedName>";
    let first = Sheet {
        cells: &cells,
        tail: rule,
        tables: &[xml],
        ..Sheet::default()
    };
    book(
        &[
            first,
            Sheet {
                cells: &[("A1", "=SUM(Sales[Rev])|10")],
                ..Sheet::default()
            },
        ],
        names,
    )
}

#[test]
fn deleting_a_table_keeps_its_values_and_converts_references() {
    let bytes = used_table();
    for defer in modes() {
        let out = save(
            &bytes,
            &[XlsxEdit::Table(TableEdit::Delete {
                name: "sales".into(),
            })],
            defer,
        );
        let wb = open(&out);
        assert!(wb.tables().is_empty());
        assert_eq!(all_shown(&wb, "A1 B1 A2 B2 B3"), "Region Rev KR 4 6");
        assert_eq!(formula(&wb, "D1"), "SUM(Sheet1!B2:B3)");
        assert_eq!(formula(&wb, "D2"), "Sheet1!B2*2");
        assert_eq!(formula(&wb, "D3"), "ROWS(Sheet1!A1:B3)");
        assert_eq!(formula(&wb, "D4"), "\"Sales[Rev]\"&COUNTA(Sheet1!A2:B3)");
        assert_eq!(formula(&wb, "Sheet2!A1"), "SUM(Sheet1!B2:B3)");
        assert_eq!(wb.view_meta().defined_names[0].formula, "SUM(Sheet1!B2:B3)");
        assert!(part(&out, "xl/worksheets/sheet1.xml").contains("SUM(Sheet1!B2:B3)&gt;0"));
        assert!(!part(&out, "[Content_Types].xml").contains("table1.xml"));
        if !defer {
            assert_eq!(all_shown(&wb, "D1 D2 D3 Sheet2!A1"), "10 8 3 10");
        }
    }
    // a row reference outside the rows of the table has no range to stand for it
    let bytes = save(&bytes, &[fx("D9", "Sales[[#This Row],[Rev]]")], true);
    let delete = [XlsxEdit::Table(TableEdit::Delete {
        name: "Sales".into(),
    })];
    assert!(message(&bytes, &delete).contains("Sheet1!D9"));
}

#[test]
fn a_shared_formula_is_split_when_its_rows_convert_differently() {
    let shared = r#"<f t="shared" ref="D2:D3" si="0">Sales[[#This Row],[Rev]]*2</f>"#;
    let source = OpcPackage::from_bytes(used_table(), OpcConfig::default()).unwrap();
    let sheet = "xl/worksheets/sheet1.xml";
    let xml = source.read_part_xml_utf8(sheet).unwrap();
    let xml = xml.replace("<f>Sales[[#This Row],[Rev]]*2</f>", shared);
    let xml = xml.replace(
        "<f>ROWS(Sales[#All])</f><v>3</v>",
        r#"<f t="shared" si="0"/><v>12</v>"#,
    );
    assert!(xml.matches("shared").count() == 2);
    let mut patch = bitefoundry_opc::PackagePatch::default();
    patch.replace(sheet, xml);
    let bytes = source.save_patched_to_bytes(&patch).unwrap();
    let delete = XlsxEdit::Table(TableEdit::Delete {
        name: "Sales".into(),
    });
    let wb = open(&save(&bytes, &[delete], true));
    assert_eq!(
        (formula(&wb, "D2"), formula(&wb, "D3")),
        ("Sheet1!B2*2".into(), "Sheet1!B3*2".into())
    );
}

#[test]
fn a_table_edit_can_be_undone() {
    let bytes = used_table();
    let mut wb = open(&bytes);
    let edits = [
        XlsxEdit::Table(TableEdit::Delete {
            name: "Sales".into(),
        }),
        range("A2", "JP;CN", false),
    ];
    let batch = wb
        .apply_in_memory(&edits, &CalcDiff::default(), EditOptions::default())
        .unwrap();
    assert!(wb.tables().is_empty());
    let BatchReplay::PartDelta {
        before,
        stripped_signatures,
        ..
    } = batch.replay
    else {
        panic!("a table edit changes whole parts")
    };
    wb.apply_part_delta(&before, stripped_signatures).unwrap();
    assert_eq!(
        (wb.tables(), formula(&wb, "D1")),
        (open(&bytes).tables(), "SUM(Sales[Rev])".into())
    );
    assert_eq!(all_shown(&wb, "A2 A3"), "KR US");
}

#[cfg(feature = "calc")]
#[test]
fn a_session_evaluates_a_range_like_its_cells() {
    let rule = r#"<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="B1"><formula1>0</formula1></dataValidation></dataValidations>"#;
    let wb = open(&sheet1(&[("C1", "=A1+B1|0")], rule));
    let evaluate = |edits: &[XlsxEdit]| {
        calc::CalcSession::open(&wb)
            .unwrap()
            .apply_edits_and_evaluate(&wb, edits)
    };
    let cells = evaluate(&[num("A1", 1.), num("B1", 2.)]).unwrap();
    assert_eq!(cells.updates.len(), 1);
    assert_eq!(evaluate(&[range("A1", "1|2", false)]).unwrap(), cells);
    let Err(XlsxError::ValidationFailed { index, coord, .. }) =
        evaluate(&[num("D1", 1.), range("A1", "1|-2", false)])
    else {
        panic!()
    };
    assert_eq!((index, coord.as_str()), (2, "B1"));
}

#[test]
fn deleting_a_table_shows_the_rows_its_filter_hid() {
    let bytes = save(
        &used_table(),
        &[filter_by(1, table_owner("rId1"), 0, "KR")],
        true,
    );
    assert_eq!(hidden(&open(&bytes), 1), [3]);
    let bytes = save(
        &bytes,
        &[XlsxEdit::Table(TableEdit::Delete {
            name: "Sales".into(),
        })],
        true,
    );
    assert!(hidden(&open(&bytes), 1).is_empty());
}

#[test]
fn updating_a_table_keeps_formulas_and_unknown_parts() {
    let mut edit = update("Sales");
    if let TableEdit::Update {
        new_name,
        columns,
        totals_row,
        totals_functions,
        style,
        ..
    } = &mut edit
    {
        *new_name = Some("Income".into());
        *columns = Some(vec!["Region".into(), "Won #".into()]);
        (*totals_row, *totals_functions) = (Some(true), sums(&["Won #"]));
        *style = Some("TableStyleLight1".into());
    }
    let out = save(&used_table(), &[XlsxEdit::Table(edit)], false);
    let wb = open(&out);
    let t = table(&wb, "Income");
    assert_eq!(
        (t.range, t.totals_rows, t.style.as_deref()),
        (area("A1:B4"), 1, Some("TableStyleLight1"))
    );
    assert_eq!(formula(&wb, "D1"), "SUM(Income[Won '#])");
    assert_eq!(formula(&wb, "D2"), "Income[[#This Row],[Won '#]]*2");
    assert_eq!(formula(&wb, "B4"), "SUBTOTAL(109,Income[Won '#])");
    assert_eq!(shown(&wb, "B1"), "Won #");
    if CALC {
        assert_eq!(all_shown(&wb, "D1 D2 B4 Sheet2!A1"), "10 8 10 10");
    }
    assert!(part(&out, "xl/tables/table1.xml").contains(r#"<ext uri="{keep}"/>"#));

    // the totals row goes again, and so does the header with its filter
    let mut edit = update("Income");
    if let TableEdit::Update {
        totals_row,
        has_header,
        ..
    } = &mut edit
    {
        (*totals_row, *has_header) = (Some(false), Some(false));
    }
    let bytes = save(&out, &[XlsxEdit::Table(edit)], false);
    let wb = open(&bytes);
    let t = table(&wb, "Income");
    assert_eq!(
        (t.range, t.header_rows, t.totals_rows, t.auto_filter),
        (area("A2:B3"), 0, 0, false)
    );
    assert_eq!(all_shown(&wb, "A1 B1 A2 B4"), "  KR ");
    let mut edit = update("Income");
    if let TableEdit::Update {
        has_header,
        auto_filter,
        ..
    } = &mut edit
    {
        (*has_header, *auto_filter) = (Some(true), Some(true));
    }
    let wb = open(&save(&bytes, &[XlsxEdit::Table(edit)], false));
    assert_eq!(
        (all_shown(&wb, "A1 B1"), table(&wb, "Income").auto_filter),
        ("Region Won #".into(), true)
    );
}

#[test]
fn resizing_moves_the_totals_and_keeps_columns() {
    let resize = |r: &str| {
        [XlsxEdit::Table(TableEdit::Resize {
            name: "Sales".into(),
            range: area(r),
        })]
    };
    let mut totals = update("Sales");
    if let TableEdit::Update {
        totals_row,
        totals_functions,
        ..
    } = &mut totals
    {
        (*totals_row, *totals_functions) = (Some(true), sums(&["Rev"]));
    }
    let bytes = save(&used_table(), &[XlsxEdit::Table(totals)], false);
    let out = save(&bytes, &resize("A1:C6"), false);
    let wb = open(&out);
    let t = table(&wb, "Sales");
    let names: Vec<_> = t.columns.iter().map(|c| (c.id, c.name.as_str())).collect();
    assert_eq!(
        (t.range, names),
        (
            area("A1:C6"),
            vec![(1, "Region"), (2, "Rev"), (3, "Column3")]
        )
    );
    assert_eq!(
        (formula(&wb, "B6").as_str(), formula(&wb, "B4").as_str()),
        ("SUBTOTAL(109,Sales[Rev])", "")
    );
    assert!(part(&out, "xl/tables/table1.xml").contains(r#"<autoFilter ref="A1:C5"/>"#));
    // a removed column that formulas still use, and cells in the way of the totals row
    assert!(message(&bytes, &resize("A1:A4")).contains("Sheet1!D1"));
    assert!(message(&bytes, &resize("A1:B3")).contains("Sheet1!A3"));
    assert!(message(&bytes, &resize("A2:B4")).contains("header"));
}

fn query(wb: &XlsxWorkbook, q: &str) -> QueryResult {
    let request = QueryRequest {
        query: q.into(),
        ..QueryRequest::default()
    };
    wb.query_workbook(&request).unwrap()
}

fn found(wb: &XlsxWorkbook, q: &str) -> String {
    let all = query(wb, q).matches.into_iter();
    let all: Vec<_> = all.map(|m| format!("{}!{}", m.sheet, m.address)).collect();
    all.join(" ").replace("Sheet", "")
}

#[test]
fn queries_find_rows_by_column_and_cells_by_property() {
    let staff = [
        ("B2", "'Name"),
        ("C2", "'Dept"),
        ("D2", "'Salary"),
        ("E2", "'Unit Price"),
        ("B3", "'Kim"),
        ("C3", "'Eng"),
        ("D3", "6000"),
        ("E3", "1"),
        ("B4", "'Lee"),
        ("C4", "'Ops"),
        ("D4", "7000"),
        ("E4", "2"),
        ("B5", "'Park"),
        ("C5", "'Engineering"),
        ("D5", "4000"),
        ("B7", "'Choi"),
        ("C7", "'Eng"),
        ("D7", "'n/a"),
        ("E7", "=XLOOKUP(1,D3:D5,E3:E5)|#N/A"),
        ("G3@2", "'bold"),
        ("H3@3", "=1+41|42"),
        ("H4", "=2*21|42"),
        ("H5", "=0-1|-1"),
        ("I3@2", ""),
    ];
    let first = Sheet {
        cells: &staff,
        tail: r#"<sheetProtection sheet="1"/>"#,
        ..Sheet::default()
    };
    let sales = r#"<table name="Sales" displayName="Sales" ref="A3:B6" totalsRowCount="1"><tableColumns count="2"><tableColumn id="1" name="Dept"/><tableColumn id="2" name="Salary"/></tableColumns></table>"#;
    let cells = [
        ("A1", "'Dept"),
        ("A2", "'Eng"),
        ("A3", "'Dept"),
        ("B3", "'Salary"),
        ("A4", "'Eng"),
        ("B4", "9000"),
        ("A5", "'Eng"),
        ("B5", "1"),
        ("A6", "'Eng"),
        ("B6", "9001"),
    ];
    let second = Sheet {
        cells: &cells,
        tables: &[sales],
        ..Sheet::default()
    };
    let bytes = book(&[first, second], "");
    let wb = open(&bytes);
    // one sheet, then every sheet that has the columns; a table leaves out its totals
    for (q, rows) in [
        (r#"Sheet1!row[Salary > 5000 and Dept = "Eng"]"#, "1!A3:I3"),
        (r#"row[salary>=6000 AND dept=Eng]"#, "1!A3:I3 2!A4:B4"),
        (r#"Sheet1!row[Dept ~= "ENG"]"#, "1!A3:I3 1!A5:I5 1!A7:I7"),
        (r#"Sheet1!row[Dept != "Eng"]"#, "1!A4:I4 1!A5:I5"),
        (
            r#"Sheet1!row[Name=Lee or Dept=Eng and Salary<7000]"#,
            "1!A3:I3 1!A4:I4",
        ),
        (
            r#"Sheet1!row[(Name=Lee or Dept=Eng) and "Unit Price" <= 1]"#,
            "1!A3:I3",
        ),
        (r#"'Sheet1'!row[Salary = "6000"]"#, ""),
        (r#"Sheet1!row["Unit Price" = "" ]"#, "1!A5:I5"),
        ("cell[type=error]", "1!E7"),
        ("cell[formula~=xlookup]", "1!E7"),
        ("cell[bold=true]", "1!G3"),
        ("cell[has=formula and value>0]", "1!H4"),
        ("Sheet2!cell[type=number and value > 9000]", "2!B6"),
    ] {
        assert_eq!(found(&wb, q), rows, "{q}");
    }
    // hidden formulas neither match nor show, though the value does
    assert_eq!(found(&wb, "cell[formula~=41]"), "");
    let hit = query(&wb, "cell[value=42]").matches;
    assert_eq!(
        (
            hit[0].address.as_str(),
            &hit[0].cells[0].formula,
            hit[0].cells[0].formula_hidden
        ),
        ("H3", &None, true)
    );
    let row = &query(&wb, "Sheet1!row[Name=Kim]").matches[0];
    assert!(row.cells.iter().all(|c| c.formula.is_none()));

    let page = |offset, limit, header_row, q: &str| {
        let request = QueryRequest {
            query: q.into(),
            sheet: Some("Sheet2".into()),
            header_row,
            limit,
            offset,
        };
        let r = wb.query_workbook(&request).unwrap();
        let rows: Vec<_> = r.matches.iter().map(|m| m.address.clone()).collect();
        (rows.join(" "), r.total, r.offset, r.limit, r.next_offset)
    };
    let eng = "row[Dept=Eng]";
    assert_eq!(
        page(0, Some(1), None, eng),
        ("A4:B4".into(), 2, 0, Some(1), Some(1))
    );
    assert_eq!(
        page(1, Some(1), None, eng),
        ("A5:B5".into(), 2, 1, Some(1), None)
    );
    assert_eq!(page(9, None, None, eng), (String::new(), 2, 9, None, None));
    // an empty page has no next one, or a caller would ask for it forever
    assert_eq!(
        page(0, Some(0), None, eng),
        (String::new(), 2, 0, Some(0), None)
    );
    assert_eq!(page(0, None, Some(1), eng).0, "A2:B2 A4:B4 A5:B5 A6:B6");

    for q in [
        "",
        "row",
        "row[]",
        "table[a=1]",
        "row[Dept]",
        "row[Dept=]",
        "row[(Dept=1]",
        "row[Dept=1)]",
        "row[Dept=1 Dept=2]",
        "row[Dept=\"x]",
        "row[Unit Price=1]",
        "row[Nope=1]",
        "cell[colour=red]",
        "cell[bold=5]",
        "cell[has=x]",
        "Nope!row[a=1]",
    ] {
        let request = QueryRequest {
            query: q.into(),
            ..QueryRequest::default()
        };
        assert!(wb.query_workbook(&request).is_err(), "{q}");
    }
    let deep = format!(
        "cell[{}value=42{}]",
        "(".repeat(100_000),
        ")".repeat(100_000)
    );
    assert_eq!(found(&wb, &deep), "1!H3 1!H4");
}

#[cfg(feature = "serde")]
#[test]
fn requests_deserialize_with_their_defaults() {
    use serde::de::{value, DeserializeOwned, IntoDeserializer};
    use serde::{Deserialize, Serialize};
    type Error = value::Error;
    fn both<T: Serialize + DeserializeOwned>() {}
    both::<XlsxEdit>();
    both::<TableInfo>();
    both::<QueryResult>();
    let text: Result<_, Error> = InputValue::deserialize("0012".into_deserializer());
    assert_eq!(text.unwrap(), InputValue::Text("0012".into()));
    let number: Result<_, Error> = InputValue::deserialize(5i64.into_deserializer());
    assert_eq!(number.unwrap(), InputValue::Number(5.));
    let flag: Result<_, Error> = InputValue::deserialize(true.into_deserializer());
    assert_eq!(flag.unwrap(), InputValue::Bool(true));
    let null: Result<_, Error> = InputValue::deserialize(().into_deserializer());
    assert_eq!(null.unwrap(), InputValue::Null);
    let map = value::MapDeserializer::<_, Error>::new([("query", "cell[bold=true]")].into_iter());
    let request = QueryRequest::deserialize(map).unwrap();
    assert_eq!(
        (request.sheet, request.limit, request.offset),
        (None, None, 0)
    );
}

fn resize(name: &str, r: &str) -> XlsxEdit {
    XlsxEdit::Table(TableEdit::Resize {
        name: name.into(),
        range: area(r),
    })
}

fn delete(name: &str) -> XlsxEdit {
    XlsxEdit::Table(TableEdit::Delete { name: name.into() })
}

#[test]
fn a_dropped_column_takes_only_its_own_total_with_it() {
    let mut edit = add("Sales", "A1:B4");
    if let TableEdit::Add {
        totals_row,
        totals_functions,
        ..
    } = &mut edit
    {
        (*totals_row, *totals_functions) = (true, sums(&["Rev"]));
    }
    let bytes = save(&sheet1(DATA, ""), &[XlsxEdit::Table(edit)], false);
    let drop = resize("Sales", "A1:A4");
    let text = |s: &str| set_on(1, "B4", EditValue::Text(s.into()));
    for (own, left) in [
        (None, ""),
        (Some(num("B4", 42.)), "42"),
        (Some(text("checked")), "checked"),
        (
            Some(fx("B4", "SUM(B2:B3)+32")),
            if CALC { "42" } else { "" },
        ),
    ] {
        // in one batch and in two
        let edits: Vec<_> = own.clone().into_iter().chain([drop.clone()]).collect();
        let before = save(&bytes, own.as_slice(), false);
        for out in [
            save(&bytes, &edits, false),
            save(&before, std::slice::from_ref(&drop), false),
        ] {
            let wb = open(&out);
            assert_eq!(table(&wb, "Sales").range, area("A1:A4"));
            assert_eq!(shown(&wb, "B4"), left);
            let kept = matches!(&own, Some(e) if *e == fx("B4", "SUM(B2:B3)+32"));
            assert_eq!(!formula(&wb, "B4").is_empty(), kept);
        }
    }
    // a formula of the user that needs the column stops the edit
    let edits = [fx("B4", "SUM(Sales[Rev])*2"), drop];
    assert!(message(&bytes, &edits).contains("Sheet1!B4"));
}

#[test]
fn deleting_a_table_respects_the_locks_of_the_formulas_it_converts() {
    let xml = r#"<table name="Sales" displayName="Sales" ref="A1:B4" totalsRowCount="1"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Rev" totalsRowFunction="sum"/></tableColumns></table>"#;
    const TOTAL: &str = "=SUBTOTAL(109,Sales[Rev])|10";
    let lock = r#"<sheetProtection sheet="1"/>"#;
    let book = |b4, [first, second]: [&str; 2], a1| {
        let cells = [DATA, &[(b4, TOTAL)]].concat();
        let sheet = Sheet {
            cells: &cells,
            tail: first,
            tables: &[xml],
            ..Sheet::default()
        };
        let other = Sheet {
            cells: &[(a1, "=SUM(Sales[Rev])|10")],
            tail: second,
            ..Sheet::default()
        };
        book(&[sheet, other], "")
    };
    let edits = [delete("Sales")];
    for (bytes, allowed) in [
        (book("B4", [lock, ""], "A1"), false),
        (book("B4", ["", lock], "A1"), false),
        (book("B4@1", [lock, lock], "A1@1"), true),
        (book("B4", ["", ""], "A1"), true),
    ] {
        if !allowed {
            assert!(message(&bytes, &edits).contains("protected"));
            let force = EditOptions {
                force_unprotect: true,
                ..EditOptions::default()
            };
            open(&bytes).apply_edits_bytes(&edits, force).unwrap();
            continue;
        }
        let wb = open(&save(&bytes, &edits, false));
        assert_eq!(formula(&wb, "B4"), "SUBTOTAL(109,Sheet1!B2:B3)");
        assert_eq!(formula(&wb, "Sheet2!A1"), "SUM(Sheet1!B2:B3)");
    }
}

#[test]
fn a_table_part_is_found_by_the_namespace_of_its_id() {
    let xml = |name: &str, r: &str| {
        format!(
            r#"<table name="{name}" displayName="{name}" ref="{r}"><tableColumns count="1"><tableColumn id="1" name="Region"/></tableColumns></table>"#
        )
    };
    let (one, two) = (xml("One", "A1:A3"), xml("Two", "D1:D3"));
    let cells = [DATA, &[("D1", "'Region"), ("D2", "1")]].concat();
    let first = Sheet {
        cells: &cells,
        tables: &[&one, &two],
        ..Sheet::default()
    };
    let source = OpcPackage::from_bytes(book(&[first], ""), OpcConfig::default()).unwrap();
    let sheet = "xl/worksheets/sheet1.xml";
    let xml = source.read_part_xml_utf8(sheet).unwrap();
    let mut patch = bitefoundry_opc::PackagePatch::default();
    patch.replace(
        sheet,
        xml.replace("xmlns:r=", "xmlns:rel=")
            .replace("r:id=", "rel:id="),
    );
    let bytes = source.save_patched_to_bytes(&patch).unwrap();
    assert_valid(&bytes);
    let out = save(&bytes, &[delete("One")], true);
    let left = part(&out, sheet);
    assert!(left.contains(r#"<tableParts count="1"><tablePart rel:id="rId2"/></tableParts>"#));
    let out = save(&out, &[delete("Two")], true);
    assert!(!part(&out, sheet).contains("tablePart"));
    // and a new one can follow
    let wb = open(&save(&out, &[XlsxEdit::Table(add("Three", "A1:B3"))], true));
    assert_eq!(table(&wb, "Three").range, area("A1:B3"));
}

#[test]
fn a_defined_name_cannot_take_the_name_of_a_table() {
    let name = |name: &str, local_sheet_id| {
        XlsxEdit::Name(NameEdit::Set {
            name: name.into(),
            local_sheet_id,
            formula: "Sheet1!$A$1".into(),
            hidden: false,
        })
    };
    let bytes = sheet1(DATA, "");
    let sales = XlsxEdit::Table(add("Sales", "A1:B3"));
    let mut rename = update("Sales");
    if let TableEdit::Update { new_name, .. } = &mut rename {
        *new_name = Some("Income".into());
    }
    let rename = XlsxEdit::Table(rename);
    for local in [None, Some(1)] {
        let taken = name("sALES", local);
        for (edits, at) in [
            (vec![sales.clone(), taken.clone()], 1),
            (vec![taken.clone(), sales.clone()], 1),
            (
                vec![sales.clone(), rename.clone(), name("income", local)],
                2,
            ),
        ] {
            for defer in modes() {
                assert_eq!(refused(&bytes, &edits, defer).0, at, "{edits:?}");
            }
        }
        let stored = save(&bytes, std::slice::from_ref(&sales), true);
        assert!(message(&stored, std::slice::from_ref(&taken)).contains("already exists"));
        // a name that a rename or a deletion gives back is free again
        for edits in [
            [sales.clone(), rename.clone(), taken.clone()],
            [sales.clone(), delete("Sales"), taken],
        ] {
            let wb = open(&save(&bytes, &edits, true));
            assert_eq!(wb.view_meta().defined_names[0].name, "sALES");
        }
    }
}

#[test]
fn shrinking_a_filtered_table_shows_the_rows_it_leaves() {
    let xml = |name: &str, r: &str, rule: &str| {
        format!(
            r#"<table name="{name}" displayName="{name}" ref="{r}" totalsRowShown="0"><autoFilter ref="{r}">{rule}</autoFilter><tableColumns count="1"><tableColumn id="1" name="Region"/></tableColumns></table>"#
        )
    };
    let rule = r#"<filterColumn colId="0"><filters><filter val="KR"/></filters></filterColumn>"#;
    let cells = [
        ("A1", "'Region"),
        ("A2", "'KR"),
        ("A3", "'US"),
        ("A4", "'US"),
        ("A5", "'KR"),
        ("D1", "'Region"),
        ("D2", "'KR"),
        ("D3", "'KR"),
        ("D4", "'US"),
        ("D5", "'KR"),
    ];
    let book = |hidden, other: &str, tail| {
        let (one, two) = (xml("One", "A1:A5", rule), xml("Two", "D1:D5", other));
        let sheet = Sheet {
            cells: &cells,
            hidden,
            tail,
            tables: &[&one, &two],
            ..Sheet::default()
        };
        super::book(&[sheet], "")
    };
    // row 5 is hidden by hand, and the filter of the other table hides row 4 as well
    for (hidden_rows, other, r, left) in [
        (&[3, 4][..], "", "A1:A2", &[][..]),
        (&[3, 4], "", "A1:A3", &[3]),
        (&[3, 4], "", "A1:A9", &[3, 4]),
        (&[3, 4, 5], "", "A1:A2", &[5]),
        (&[3, 4], rule, "A1:A2", &[4]),
    ] {
        let bytes = book(hidden_rows, other, "");
        for defer in modes() {
            let wb = open(&save(&bytes, &[resize("One", r)], defer));
            assert_eq!(hidden(&wb, 1), left, "{r}");
        }
    }
    // the reasons hold through a batch and through edits in memory
    let bytes = book(&[5], "", "");
    let edits = [
        filter_by(1, table_owner("rId1"), 0, "KR"),
        resize("One", "A1:A3"),
        filter_by(1, table_owner("rId1"), 0, "US"),
    ];
    assert_eq!(hidden(&open(&save(&bytes, &edits, true)), 1), [2, 5]);
    let mut wb = open(&bytes);
    for (edit, rows) in edits.into_iter().zip([&[3, 4, 5][..], &[3, 5], &[2, 5]]) {
        wb.apply_in_memory(&[edit], &CalcDiff::default(), EditOptions::default())
            .unwrap();
        assert_eq!(hidden(&wb, 1), rows);
    }
    // showing rows needs the filter permission, as deleting the table does
    let lock = r#"<sheetProtection sheet="1"/>"#;
    let bytes = book(&[3, 4], "", lock);
    assert!(message(&bytes, &[resize("One", "A1:A2")]).contains("protected"));
    assert!(message(&bytes, &[delete("One")]).contains("protected"));
    let lock = r#"<sheetProtection sheet="1" autoFilter="0"/>"#;
    let bytes = book(&[3, 4], "", lock);
    assert!(hidden(&open(&save(&bytes, &[resize("One", "A1:A2")], true)), 1).is_empty());
}

#[test]
fn a_total_with_another_string_is_not_the_one_of_the_table() {
    let book = |total: &str| {
        let text = total.replace('"', "&quot;");
        let xml = format!(
            r#"<table name="Sales" displayName="Sales" ref="A1:B4" totalsRowCount="1"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Rev" totalsRowFunction="custom"><totalsRowFormula>{text}</totalsRowFormula></tableColumn></tableColumns></table>"#
        );
        let total = format!("={total}|0");
        let cells = [DATA, &[("B4", total.as_str())]].concat();
        let sheet = Sheet {
            cells: &cells,
            tables: &[&xml],
            ..Sheet::default()
        };
        super::book(&[sheet], "")
    };
    let drop = resize("Sales", "A1:A4");
    for (total, own, kept) in [
        (
            r#"IF(EXACT(A2,"kr"),1,0)"#,
            r#"IF(EXACT(A2,"KR"),1,0)"#,
            true,
        ),
        (
            r#"IF(EXACT(A2,"kr"),1,0)"#,
            r#"if(exact(a2,"kr"),1,0)"#,
            false,
        ),
        (r#"LEN("a""b")+N(A2)"#, r#"LEN("a""B")+N(A2)"#, true),
        (r#"LEN("a""b")+N(A2)"#, r#"LEN("a""b")+n(a2)"#, false),
        (r#"SUM(LEN({"kr","b"}))"#, r#"SUM(LEN({"KR","b"}))"#, true),
    ] {
        let bytes = book(total);
        let edits = [fx("B4", own), drop.clone()];
        for defer in modes() {
            let before = save(&bytes, &edits[..1], defer);
            let mut live = open(&bytes);
            for edit in &edits {
                let (edit, opts) = (std::slice::from_ref(edit), EditOptions::default());
                match defer {
                    true => live.apply_in_memory_deferred(edit, opts).map(|_| ()),
                    false => live
                        .apply_in_memory(edit, &CalcDiff::default(), opts)
                        .map(|_| ()),
                }
                .unwrap();
            }
            for wb in [
                open(&save(&bytes, &edits, defer)),
                open(&save(&before, &edits[1..], defer)),
                live,
            ] {
                assert_eq!(table(&wb, "Sales").range, area("A1:A4"));
                let left = if kept { own } else { "" };
                assert_eq!(formula(&wb, "B4"), left, "{own}");
            }
        }
    }
}

#[test]
fn shrinking_a_table_reads_current_results_for_the_filters_that_stay() {
    let rule = r#"<filterColumn colId="0"><filters><filter val="KR"/></filters></filterColumn>"#;
    let xml = |name: &str, r: &str| {
        format!(
            r#"<table name="{name}" displayName="{name}" ref="{r}" totalsRowShown="0"><autoFilter ref="{r}">{rule}</autoFilter><tableColumns count="1"><tableColumn id="1" name="Region"/></tableColumns></table>"#
        )
    };
    let book = |d2, d3| {
        let cells = [
            ("A1", "'Region"),
            ("A2", "'KR"),
            ("A3", "'US"),
            ("D1", "'Region"),
            ("D2", d2),
            ("D3", d3),
            ("F1", "'KR"),
        ];
        let sheet = Sheet {
            cells: &cells,
            hidden: &[3],
            tables: &[&xml("One", "A1:A3"), &xml("Two", "D1:D3")],
            ..Sheet::default()
        };
        super::book(&[sheet], "")
    };
    let edits = [resize("One", "A1:A2")];
    for (d3, value, left) in [("=D2", "KR", &[][..]), ("=A3", "US", &[3])] {
        let bytes = book("'KR", d3);
        if CALC {
            let mut live = open(&bytes);
            live.apply_in_memory(&edits, &CalcDiff::default(), EditOptions::default())
                .unwrap();
            for wb in [open(&save(&bytes, &edits, false)), live] {
                assert_eq!(
                    (shown(&wb, "D3").as_str(), hidden(&wb, 1)),
                    (value, left.to_vec())
                );
                assert_eq!(table(&wb, "One").range, area("A1:A2"));
            }
        }
        let (index, _, message) = refused(&bytes, &edits, true);
        assert_eq!(index, 0);
        assert!(message.contains("D3"), "{message}");
    }
    // a missing result in a row the table keeps decides nothing here
    let bytes = book("=F1", "'KR");
    for defer in modes() {
        assert!(hidden(&open(&save(&bytes, &edits, defer)), 1).is_empty());
    }
}

/// Tables `One` and `Two` with one column each, both filtered by `KR`.
fn filtered_pair(
    one: &str,
    two: &str,
    hidden: &[u32],
    cells: &[(&str, &str)],
    names: &str,
) -> Vec<u8> {
    let xml = |name: &str, r: &str| {
        format!(
            r#"<table name="{name}" displayName="{name}" ref="{r}" totalsRowShown="0"><autoFilter ref="{r}"><filterColumn colId="0"><filters><filter val="KR"/></filters></filterColumn></autoFilter><tableColumns count="1"><tableColumn id="1" name="Region"/></tableColumns></table>"#
        )
    };
    let sheet = Sheet {
        cells,
        hidden,
        tables: &[&xml("One", one), &xml("Two", two)],
        ..Sheet::default()
    };
    super::book(&[sheet], names)
}

/// The workbook after `edits`, saved to bytes and changed in memory.
fn both(bytes: &[u8], edits: &[XlsxEdit], defer: bool) -> [XlsxWorkbook; 2] {
    let (mut live, opts) = (open(bytes), EditOptions::default());
    match defer {
        true => live.apply_in_memory_deferred(edits, opts).map(drop),
        false => live
            .apply_in_memory(edits, &CalcDiff::default(), opts)
            .map(drop),
    }
    .unwrap();
    assert_valid(&live.to_zip_bytes().unwrap());
    [open(&save(bytes, edits, defer)), live]
}

#[test]
fn the_filters_that_stay_see_the_resized_table() {
    let book = |d3: &str| {
        let cells = [
            ("A1", "'Region"),
            ("A2", "'KR"),
            ("A3", "'US"),
            ("D1", "'Region"),
            ("D2", "'KR"),
            ("D3", d3),
        ];
        let names = r#"<definedName name="Height">ROWS(One[Region])</definedName>"#;
        filtered_pair("A1:A3", "D1:D3", &[3], &cells, names)
    };
    let edits = [resize("One", "A1:A2")];
    for (d3, value, left) in [
        (r#"=IF(ROWS(One[Region])=1,"US","KR")|'KR"#, "US", &[3][..]),
        (r#"=IF(ROWS(One[Region])=1,"KR","US")|'US"#, "KR", &[]),
    ] {
        let bytes = book(d3);
        if CALC {
            for wb in both(&bytes, &edits, false) {
                assert_eq!(
                    (shown(&wb, "D3").as_str(), hidden(&wb, 1)),
                    (value, left.to_vec())
                );
                assert_eq!(table(&wb, "One").range, area("A1:A2"));
                assert!(!wb.full_calc_on_load());
            }
        }
        // nothing may be evaluated, and the stored result is of the larger table
        let (index, _, message) = refused(&bytes, &edits, true);
        assert_eq!(index, 0);
        assert!(message.contains("D3"), "{message}");
        #[cfg(not(feature = "calc"))]
        refused(&bytes, &edits, false);
    }
    // nor when only a name leads to the table
    let (_, _, message) = refused(&book(r#"=IF(Height=1,"US","KR")|'KR"#), &edits, true);
    assert!(message.contains("D3"), "{message}");
    // the size of the table does not change these
    for d3 in [
        r#"=IF(D2="None","US","KR")|'KR"#,
        r#"=IF(ROWS(One[#Headers])=1,"KR","US")|'KR"#,
    ] {
        for defer in modes() {
            for wb in both(&book(d3), &edits, defer) {
                assert_eq!((shown(&wb, "D3").as_str(), hidden(&wb, 1)), ("KR", vec![]));
            }
        }
    }
}

#[test]
fn names_that_refer_to_a_table_follow_its_size() {
    let names = r#"<definedName name="Height">ROWS(One[Region])</definedName>
        <definedName name="Twice">2*Height</definedName>
        <definedName name="Regions">One[Region]</definedName>
        <definedName name="Whole">ROWS(One[#All])</definedName>
        <definedName name="Body">COUNTA(One[#Data])</definedName>
        <definedName name="Title">One[[#Headers],[Region]]</definedName>
        <definedName name="Marks">(One[Region]="KR")*1</definedName>
        <definedName name="Local" localSheetId="0">Whole+1</definedName>
        <definedName name="Rate">0.5</definedName>
        <definedName name="Row">One[[#This Row],[Region]]</definedName>
        <definedName name="Gone">ROWS(One[None])</definedName>
        <definedName name="Bare">ROWS(One[])</definedName>
        <definedName name="Loop">Loop+1</definedName>"#;
    let book = |more: &[(&str, &str)]| {
        let cells = [
            ("A1", "'Region"),
            ("A2", "'KR"),
            ("A3", "'US"),
            ("D1", "'Region"),
            ("D2", "'KR"),
            ("D3", r#"=IF(Height=1,"KR","US")|'US"#),
        ];
        filtered_pair("A1:A3", "D1:D3", &[3], &[&cells, more].concat(), names)
    };
    let edits = [resize("One", "A1:A2")];
    let users = [
        ("F1", "=Height*10|20"),
        ("F2", "=Twice|4"),
        ("F3", "=ROWS(Regions)|2"),
        ("F4", "=Whole|3"),
        ("F5", "=Body|2"),
        ("F6", "=Title|'Region"),
        ("F7", "=SUMPRODUCT(Marks)|1"),
        ("F8", "=Local+Rate|4.5"),
    ];
    let bytes = book(&users);
    if CALC {
        for wb in both(&bytes, &edits, false) {
            let again = open(&wb.to_zip_bytes().unwrap());
            for wb in [wb, again] {
                assert_eq!((shown(&wb, "D3").as_str(), hidden(&wb, 1)), ("KR", vec![]));
                assert_eq!(formula(&wb, "D3"), r#"IF(Height=1,"KR","US")"#);
                assert_eq!(
                    all_shown(&wb, "F1 F2 F3 F4 F5 F6 F7 F8"),
                    "10 2 1 2 1 Region 1 3.5"
                );
                assert_eq!(table(&wb, "One").range, area("A1:A2"));
                assert!(!wb.full_calc_on_load());
                let names = part(&wb.to_zip_bytes().unwrap(), "xl/workbook.xml");
                assert!(names.contains(r#"name="Height">ROWS(One[Region])<"#));
            }
        }
        // a new formula is saved with the name, not with what stands for it
        let wb = open(&save(
            &bytes,
            &[fx("H1", "Height+Rate"), num("H2", 1.)],
            false,
        ));
        assert_eq!(
            (formula(&wb, "H1").as_str(), shown(&wb, "H1").as_str()),
            ("Height+Rate", "2.5")
        );
        assert_eq!(all_shown(&wb, "D3 F1 F7"), "US 20 1");
        assert_eq!(
            arrays(&open(&save(&bytes, &[num("H2", 1.)], false))),
            [""; 0]
        );
        // what the engine cannot take from a name is refused, not saved as an error value
        for f in ["=Row", "=Gone", "=Bare", "=Loop"] {
            let bytes = book(&[("F9", f)]);
            for edits in [&edits[..], &[num("H2", 1.)]] {
                let result = open(&bytes).apply_edits_bytes(edits, EditOptions::default());
                let message = result.unwrap_err().to_string();
                assert!(
                    message.contains("F9") || message.contains("D3"),
                    "{f}: {message}"
                );
            }
        }
    }
    let (index, _, message) = refused(&bytes, &edits, true);
    assert_eq!(index, 0);
    assert!(message.contains("D3"), "{message}");
    #[cfg(not(feature = "calc"))]
    refused(&bytes, &edits, false);
}

#[cfg(feature = "calc")]
#[test]
fn formulas_that_show_formulas_leave_names_working() {
    let names = r#"<definedName name="Height">ROWS(One[Region])</definedName>
        <definedName name="Cell">Sheet1!$D$3</definedName>
        <definedName name="Shown">FORMULATEXT(Sheet1!$D$3)</definedName>"#;
    let edits = [resize("One", "A1:A2")];
    for d3 in [
        r#"IF(Height=1,"KR","US")"#,
        r#"IFERROR(IF(Height=1,"KR","US"),"US")"#,
    ] {
        let text = format!("={d3}");
        let f1 = |f: &str| format!("=FORMULATEXT({f})");
        // cells, and what they show after the edit
        let cases: &[&[(&str, &str, &str)]] = &[
            &[("F1", r#"="FORMULATEXT("|'FORMULATEXT("#, "FORMULATEXT(")],
            &[("F1", &f1("F2"), "=1+1"), ("F2", "=1+1|2", "2")],
            &[
                ("F1", r#"="FORMULATEXT("|'FORMULATEXT("#, "FORMULATEXT("),
                ("F2", "=1+1|2", "2"),
                ("F3", &f1("F2"), "=1+1"),
            ],
            &[("F1", &f1("D3"), &text)],
            // one formula in several cells: only some of them lead to a name
            &[
                ("F1", &f1("G1"), "=Height"),
                ("F2", &f1("G2"), "=1+1"),
                ("F3", &f1("G3"), "=Height+1"),
                ("G1", "=Height|2", "1"),
                ("G2", "=1+1|2", "2"),
                ("G3", "=Height+1|3", "2"),
            ],
            // a target that is only known when it is evaluated
            &[
                ("F1", &f1(r#"INDIRECT("D"&(Height+2))"#), &text),
                ("F2", &f1(r#"INDIRECT("D3")"#), &text),
                ("F3", &f1("OFFSET(D1,2,0)"), &text),
                ("F4", &f1("Cell"), &text),
                ("F5", "=Shown", &text),
                ("F6", &f1(r#"INDIRECT("F7")"#), "=1+1"),
                ("F7", "=1+1|2", "2"),
                (
                    "F8",
                    r#"=IFERROR(FORMULATEXT(INDIRECT("A2")),"none")"#,
                    "none",
                ),
            ],
            // its own text, and the text of one that shows a text
            &[
                ("F1", "=Height&FORMULATEXT(F1)", "1=Height&FORMULATEXT(F1)"),
                ("F2", &f1("F1"), "=Height&FORMULATEXT(F1)"),
                ("F3", &f1("F2"), "=FORMULATEXT(F1)"),
            ],
        ];
        for case in cases {
            let d3 = format!("{text}|'US");
            let mut cells = vec![
                ("A1", "'Region"),
                ("A2", "'KR"),
                ("A3", "'US"),
                ("D1", "'Region"),
                ("D2", "'KR"),
                ("D3", &d3),
            ];
            cells.extend(case.iter().map(|(at, f, _)| (*at, *f)));
            let bytes = filtered_pair("A1:A3", "D1:D3", &[3], &cells, names);
            for wb in both(&bytes, &edits, false) {
                let again = open(&wb.to_zip_bytes().unwrap());
                for wb in [wb, again] {
                    assert_eq!((shown(&wb, "D3").as_str(), hidden(&wb, 1)), ("KR", vec![]));
                    assert_eq!(formula(&wb, "D3"), text[1..]);
                    assert!(!wb.full_calc_on_load());
                    for (at, f, value) in *case {
                        assert_eq!(shown(&wb, at), *value, "{at}: {f}");
                        let own = f.split('|').next().unwrap();
                        assert_eq!(formula(&wb, at), own[1..]);
                    }
                }
            }
        }
    }
}

#[cfg(feature = "calc")]
#[test]
fn a_formula_text_does_not_change_what_names_evaluate_to() {
    let names = r#"<definedName name="Sum">9</definedName>
        <definedName name="Both">Sheet1!$A$1:$A$2*1</definedName>
        <definedName name="Na">"나"</definedName>"#;
    let cells = [
        ("A1", "1"),
        ("A2", "2"),
        // a total inside the range of another is not added again
        ("A3", "=SUBTOTAL(Sum,A1:A2)|3"),
        ("A4", "=SUBTOTAL(9,A1:A3)|3"),
        ("B1", "=FORMULATEXT(A3)"),
        ("C1", "{C1:C2}=Both|1"),
        ("C2", "2"),
        ("D1", "=FORMULATEXT(C1)"),
        ("E1", r#"=Na&"다"|'나다"#),
        ("E2", "=FORMULATEXT(E1)"),
        ("E3", "=LEN(FORMULATEXT(E1))"),
    ];
    let sheet = Sheet {
        cells: &cells,
        ..Sheet::default()
    };
    let bytes = super::book(&[sheet], names);
    let wb = open(&save(&bytes, &[num("A2", 5.)], false));
    assert_eq!(all_shown(&wb, "A3 A4 C1 C2 E1"), "6 6 1 5 나다");
    assert_eq!(all_shown(&wb, "B1 D1"), "=SUBTOTAL(Sum,A1:A2) =Both");
    assert_eq!(all_shown(&wb, "E2 E3"), r#"=Na&"다" 7"#);
    assert_eq!(formula(&wb, "A3"), "SUBTOTAL(Sum,A1:A2)");
    let rule = r#"FORMULATEXT(A3)="=SUBTOTAL(Sum,A1:A2)""#.to_string();
    let hits = crate::calc::eval_boolean_formulas_isolated(&wb, 1, &[], &[(area("B5"), rule)]);
    assert_eq!(hits.unwrap().into_values().collect::<Vec<_>>(), [true]);
}

#[cfg(feature = "calc")]
#[test]
fn a_formula_text_keeps_table_references() {
    let names = r#"<definedName name="Height">ROWS(One[Region])</definedName>"#;
    let text = r#"=IF(AND(Height=1,ROWS(One[Region])=1),"KR","US")"#;
    let reads =
        r#"=IF(AND(Height=1,EXACT(FORMULATEXT(F1),"=Height+ROWS(One[Region])")),"KR","US")"#;
    let edits = [resize("One", "A1:A2")];
    // cells, and what they show after the edit
    type Cells<'a> = &'a [(&'a str, &'a str, &'a str)];
    let cases: &[(&str, Cells)] = &[
        (
            text,
            &[
                ("F1", "=FORMULATEXT(D3)", text),
                ("F2", r#"=FORMULATEXT(INDIRECT("D3"))"#, text),
            ],
        ),
        (reads, &[("F1", "=Height+ROWS(One[Region])|4", "2")]),
        // filled down, next to the same cells written without the table
        (
            text,
            &[
                ("E1", "=ROWS(One[Region])+G1|2", "1"),
                ("E2", "=ROWS(One[Region])+G2|2", "1"),
                ("E3", "=ROWS($A$2)+G3|1", "1"),
                ("F1", "=FORMULATEXT(E1)", "=ROWS(One[Region])+G1"),
                ("F2", "=FORMULATEXT(E2)", "=ROWS(One[Region])+G2"),
                ("F3", "=FORMULATEXT(E3)", "=ROWS($A$2)+G3"),
                ("H1", r#"="[x"&"]"|'[x]"#, "[x]"),
                ("H2", "=FORMULATEXT(H1)", r#"="[x"&"]""#),
            ],
        ),
    ];
    for (d3, case) in cases {
        let own = format!("{d3}|'US");
        let mut cells = vec![
            ("A1", "'Region"),
            ("A2", "'KR"),
            ("A3", "'US"),
            ("D1", "'Region"),
            ("D2", "'KR"),
            ("D3", &own),
        ];
        cells.extend(case.iter().map(|(at, f, _)| (*at, *f)));
        let bytes = filtered_pair("A1:A3", "D1:D3", &[3], &cells, names);
        for wb in both(&bytes, &edits, false) {
            let again = open(&wb.to_zip_bytes().unwrap());
            for wb in [wb, again] {
                assert_eq!((shown(&wb, "D3").as_str(), hidden(&wb, 1)), ("KR", vec![]));
                assert_eq!(formula(&wb, "D3"), d3[1..]);
                assert!(!wb.full_calc_on_load());
                for (at, f, value) in *case {
                    assert_eq!(shown(&wb, at), *value, "{at}: {f}");
                    assert_eq!(formula(&wb, at), f.split('|').next().unwrap()[1..]);
                }
            }
        }
    }
}

#[cfg(feature = "calc")]
#[test]
fn a_formula_text_is_the_formula_that_is_saved() {
    let shared = r#"<f t="shared" ref="C2:C3" si="0">SUM(One[Region])+D2</f>"#;
    let bytes = filtered_pair(
        "A1:A3",
        "J1:J3",
        &[],
        &[
            ("A1", "'Region"),
            ("A2", "1"),
            ("A3", "2"),
            ("C2", "=SUM(One[Region])+D2|3"),
            ("C3", "=SUM(One[Region])+D3|3"),
            ("E2", "=FORMULATEXT(C2)"),
            ("E3", "=FORMULATEXT(C3)"),
            ("F1", "=SUM(_xlfn._xlws.SORT(One[Region]))|3"),
            ("F2", "=FORMULATEXT(F1)"),
            ("G1", "{G1:G2}=One[Region]*2|2"),
            ("G2", "4"),
            ("G3", "=FORMULATEXT(G1)"),
            ("H2", "=FORMULATEXT(H1)"),
            ("I1", "=SUBTOTAL(9,One[Region])|3"),
            ("I2", "=SUBTOTAL(9,I1:I1,A2:A3)|3"),
            ("I3", "=FORMULATEXT(I1)"),
            ("J1", "'Region"),
        ],
        "",
    );
    let xml = part(&bytes, "xl/worksheets/sheet1.xml")
        .replace("<f>SUM(One[Region])+D2</f>", shared)
        .replace("<f>SUM(One[Region])+D3</f>", r#"<f t="shared" si="0"/>"#);
    let source = OpcPackage::from_bytes(bytes, OpcConfig::default()).unwrap();
    let mut patch = bitefoundry_opc::PackagePatch::default();
    patch.replace("xl/worksheets/sheet1.xml", xml);
    let bytes = source.save_patched_to_bytes(&patch).unwrap();
    let new = fx("H1", "ROWS(One[Region])");
    let check = |wb: &XlsxWorkbook| {
        assert_eq!(all_shown(wb, "C2 C3 G1 G2 I1 I2"), "7 7 2 8 5 5");
        for (at, of) in [
            ("E2", "C2"),
            ("E3", "C3"),
            ("G3", "G1"),
            ("H2", "H1"),
            ("I3", "I1"),
        ] {
            assert_eq!(shown(wb, at), format!("={}", formula(wb, of)), "{at}");
        }
        assert_eq!(formula(wb, "C3"), "SUM(One[Region])+D3");
        assert_eq!(shown(wb, "F2"), "=SUM(SORT(One[Region]))");
    };
    // on its own, and in a batch that changes a table
    for more in [vec![], vec![resize("Two", "J1:J4")]] {
        let edits = [
            vec![num("A3", 4.), num("D2", 2.), num("D3", 2.), new.clone()],
            more,
        ]
        .concat();
        let wb = open(&save(&bytes, &edits, false));
        assert_eq!(all_shown(&wb, "C2 C3"), "7 7");
        check(&wb);
        let rules = [
            r#"AND(C2=7,FORMULATEXT(C2)="=SUM(One[Region])+D2")"#,
            r#"FORMULATEXT(I$1)="=SUBTOTAL(9,One[Region])""#,
            "SUBTOTAL(9,I$1:I$1,A$2:A$3)=5",
        ];
        let rules = rules.map(|f| (area("C2:C3"), f.to_string()));
        let hits = crate::calc::eval_boolean_formulas_isolated(&wb, 1, &[], &rules);
        let hits: Vec<_> = hits.unwrap().into_values().collect();
        assert_eq!(hits, [true, false, true, true, true, true]);
    }
    // the filter reads the text that a new formula is saved with
    let d3 = r#"=IF(EXACT(FORMULATEXT(F1),"=ROWS(One[Region])"),"KR","US")|'US"#;
    let cells = [
        ("A1", "'Region"),
        ("A2", "'KR"),
        ("A3", "'US"),
        ("D1", "'Region"),
        ("D2", "'KR"),
        ("D3", d3),
    ];
    let filtered = filtered_pair("A1:A3", "D1:D3", &[3], &cells, "");
    let edits = [fx("F1", "ROWS(One[Region])"), resize("One", "A1:A2")];
    for wb in both(&filtered, &edits, false) {
        assert_eq!(formula(&wb, "F1"), "ROWS($A$2)");
        assert_eq!((shown(&wb, "D3").as_str(), hidden(&wb, 1)), ("US", vec![3]));
    }
    // a rejected batch leaves the live model as it was
    let wb = open(&bytes);
    let mut live = crate::calc::CalcSession::open(&wb).unwrap();
    let edits = [num("C2", 1.), fx("H1", "ROWS(One[None])")];
    assert!(live.apply_edits_and_evaluate(&wb, &edits).is_err());
    let diff = live
        .apply_edits_and_evaluate(&wb, &[num("D2", 9.)])
        .unwrap();
    let text = diff.updates.iter().find(|u| u.coord == area("E2").start);
    let text = text.and_then(|u| u.value.clone());
    assert_eq!(text, Some(CellValue::Text("=SUM(One[Region])+D2".into())));
}

#[cfg(feature = "calc")]
#[test]
fn a_formula_text_is_of_the_right_sheet() {
    let sheet = |cells| Sheet {
        cells,
        ..Sheet::default()
    };
    let bytes = super::book(
        &[
            sheet(&[
                ("A1", "=Two*1|2"),
                ("B1", "=FORMULATEXT(Sheet2!A1)"),
                ("B2", r#"=FORMULATEXT(INDIRECT("Sheet2!A1"))"#),
                ("B3", r#"=FORMULATEXT(INDIRECT("A1"))"#),
            ]),
            sheet(&[("A1", "=Two*3|6"), ("B1", "=FORMULATEXT(A1)")]),
        ],
        r#"<definedName name="Two">1+1</definedName>"#,
    );
    let wb = open(&save(&bytes, &[num("D1", 1.)], false));
    assert_eq!(all_shown(&wb, "A1 Sheet2!A1"), "2 6");
    assert_eq!(
        all_shown(&wb, "B1 B2 B3 Sheet2!B1"),
        "=Two*3 =Two*3 =Two*1 =Two*3"
    );
}

#[cfg(feature = "calc")]
#[test]
fn a_total_in_a_name_is_checked_like_one_in_a_cell() {
    let total = "SUBTOTAL(9,Sheet1!$A$2:$A$3)";
    let names = format!(r#"<definedName name="Total">{total}</definedName>"#);
    let filter = r#"<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>"#;
    for (tail, f) in [
        ("", "=Total"),
        (filter, "=Total"),
        (filter, &format!("={total}")),
    ] {
        let sheet = Sheet {
            cells: &[("A1", "'Rev"), ("A2", "1"), ("A3", "2"), ("C1", f)],
            tail,
            ..Sheet::default()
        };
        let bytes = super::book(&[sheet], &names);
        if tail.is_empty() {
            assert_eq!(
                shown(&open(&save(&bytes, &[num("D1", 1.)], false)), "C1"),
                "3"
            );
        } else {
            let result = open(&bytes).apply_edits_bytes(&[num("D1", 1.)], EditOptions::default());
            assert!(result.unwrap_err().to_string().contains("AutoFilter"));
        }
    }
}

#[test]
fn only_the_rows_a_resize_leaves_have_to_be_current() {
    let book = |d3| {
        [
            ("A1", "'Region"),
            ("A2", "'KR"),
            ("A3", "'US"),
            ("A4", "'KR"),
            ("A5", "'US"),
            ("D2", "'KR"),
            ("D3", d3),
            ("D4", "=D2"),
        ]
    };
    // row 4 stays visible, so its missing result decides nothing
    let edits = [resize("One", "A1:A2")];
    let bytes = filtered_pair("A1:A5", "D3:D4", &[3, 5], &book("'Region"), "");
    for defer in [false, true] {
        for wb in both(&bytes, &edits, defer) {
            assert_eq!(hidden(&wb, 1), []);
            assert_eq!(shown(&wb, "D4"), if CALC && !defer { "KR" } else { "" });
            assert_eq!(table(&wb, "One").range, area("A1:A2"));
        }
    }
    // but a missing result in either released row does
    let cells = [&book("'US")[..], &[("D1", "'Region"), ("D5", "=D2")]].concat();
    let bytes = filtered_pair("A1:A5", "D1:D5", &[3, 5], &cells, "");
    if CALC {
        for wb in both(&bytes, &edits, false) {
            assert_eq!((shown(&wb, "D5").as_str(), hidden(&wb, 1)), ("KR", vec![3]));
        }
    }
    let (_, _, message) = refused(&bytes, &edits, true);
    assert!(message.contains("D5"), "{message}");
}
