//! Shifted, sorted and frozen cells and what follows them.
use super::*;

const SHEET1: &str = "xl/worksheets/sheet1.xml";

fn sheet<'a>(cells: &'a [(&'a str, &'a str)], tail: &'a str) -> Sheet<'a> {
    Sheet {
        cells,
        tail,
        ..Sheet::default()
    }
}

fn shift(address: &str, direction: ShiftDirection) -> XlsxEdit {
    XlsxEdit::ShiftCells {
        sheet_id: 1,
        address: area(address),
        direction,
    }
}

fn rows(sheet_id: u32, at: u32, count: u32, insert: bool) -> XlsxEdit {
    XlsxEdit::Rows(match insert {
        true => AxisEdit::Insert {
            sheet_id,
            at,
            count,
        },
        false => AxisEdit::Delete {
            sheet_id,
            at,
            count,
        },
    })
}

/// `bytes` with `add`ed parts and `replace`d text.
fn patched(bytes: &[u8], add: &[(&str, &str)], replace: &[(&str, &str, &str)]) -> Vec<u8> {
    let source = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    let mut patch = bitefoundry_opc::PackagePatch::default();
    for (path, xml) in add {
        patch.add(*path, *xml);
    }
    let mut texts = std::collections::BTreeMap::new();
    for (path, from, to) in replace {
        let xml = (texts.entry(*path)).or_insert_with(|| source.read_part_xml_utf8(path).unwrap());
        assert!(xml.contains(from), "{path}: {from}");
        *xml = xml.replacen(from, to, 1);
    }
    for (path, xml) in texts {
        patch.replace(path, xml);
    }
    let bytes = source.save_patched_to_bytes(&patch).unwrap();
    assert_valid(&bytes);
    bytes
}

fn pane(pane: &str) -> Vec<u8> {
    let view = format!(
        r#"<sheetViews><sheetView workbookViewId="0">{pane}</sheetView></sheetViews><sheetData>"#
    );
    let bytes = book(&[sheet(&[("A1", "1"), ("A9", "9")], "")], "");
    patched(&bytes, &[], &[(SHEET1, "<sheetData>", &view)])
}

#[test]
fn only_frozen_splits_count_rows_and_columns() {
    let after = |bytes: &[u8], edit: XlsxEdit| {
        let xml = part(&save(bytes, &[edit], true), SHEET1);
        let start = xml.find("<pane").unwrap_or(0);
        xml[start..start + xml[start..].find('>').unwrap() + 1].to_owned()
    };
    let columns = |at, insert| {
        let (sheet_id, count) = (1, 1);
        XlsxEdit::Columns(match insert {
            true => AxisEdit::Insert {
                sheet_id,
                at,
                count,
            },
            false => AxisEdit::Delete {
                sheet_id,
                at,
                count,
            },
        })
    };
    for state in ["frozen", "frozenSplit"] {
        let tag = format!(
            r#"<pane xSplit="1.0" ySplit="2.0" topLeftCell="B3" activePane="bottomRight" state="{state}"/>"#
        );
        let bytes = pane(&tag);
        let out = after(&bytes, rows(1, 1, 2, true));
        assert!(
            out.contains(r#"xSplit="1.0" ySplit="4" topLeftCell="B5""#),
            "{out}"
        );
        let out = after(&bytes, rows(1, 2, 1, false));
        assert!(out.contains(r#"ySplit="1" topLeftCell="B2""#), "{out}");
        let out = after(&bytes, columns(1, true));
        assert!(
            out.contains(r#"xSplit="2" ySplit="2.0" topLeftCell="C3""#),
            "{out}"
        );
        assert_eq!(after(&bytes, rows(1, 9, 1, true)), tag);
        let out = after(&bytes, rows(1, 1, 2, false));
        assert!(
            !out.contains("ySplit") && out.contains(r#"activePane="topRight""#),
            "{out}"
        );
    }
    for state in ["", r#" state="split""#] {
        let tag = format!(
            r#"<pane xSplit="1200" ySplit="1200" topLeftCell="B5" activePane="bottomRight"{state}/>"#
        );
        let bytes = pane(&tag);
        for edit in [
            rows(1, 1, 3, true),
            rows(1, 1, 3, false),
            columns(1, true),
            columns(1, false),
        ] {
            assert_eq!(after(&bytes, edit), tag);
        }
    }
}

#[test]
fn a_validation_follows_its_cell_when_rows_are_sorted() {
    let cells = [
        ("A1", "3"),
        ("A2", "1"),
        ("A3", "2"),
        ("B1", "1"),
        ("B2", "1"),
        ("B3", "1"),
    ];
    // checking a value against a formula takes an engine
    let cells = if CALC { &cells[..] } else { &cells[..3] };
    let rule = |sqref: &str, f: &str| {
        format!(
            r#"<dataValidation type="whole" operator="between" allowBlank="1" sqref="{sqref}"><formula1>{f}</formula1><formula2>$A$1+A1+9</formula2></dataValidation>"#
        )
    };
    let tail = |rules: &[String]| {
        format!(
            r#"<dataValidations count="{}">{}</dataValidations>"#,
            rules.len(),
            rules.concat()
        )
    };
    let all = tail(&[
        rule("B1", "IF(A1&lt;9,0,1)"),
        rule("C1:C3", "A1"),
        rule("D1 D3 E9", "A1"),
    ]);
    let bytes = book(&[sheet(cells, &all)], "");
    for defer in modes() {
        let xml = part(
            &save(&bytes, &[sort_on(1, "A1:E3", 0, false, false)], defer),
            SHEET1,
        );
        // rows 1, 2 and 3 went to 3, 1 and 2
        for (sqref, formulas) in [
            (
                "B3",
                "<formula1>IF(A3&lt;9,0,1)</formula1><formula2>$A$1+A3+9</formula2>",
            ),
            (
                "C1:C3",
                "<formula1>A1</formula1><formula2>$A$1+A1+9</formula2>",
            ),
            (
                "D3 D2 E9",
                "<formula1>A2</formula1><formula2>$A$1+A2+9</formula2>",
            ),
        ] {
            assert!(
                xml.contains(&format!(r#"sqref="{sqref}">{formulas}"#)),
                "{xml}"
            );
        }
        let wb = open(&save(
            &bytes,
            &[sort_on(1, "A1:E3", 0, false, false)],
            defer,
        ));
        assert_eq!(wb.data_validations(1).unwrap().len(), 3);
    }
    // the form that can refer to other sheets
    let ext = r#"<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Sheet2!A1:B1</xm:f></x14:formula1><xm:sqref>B1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;
    let bytes = book(&[sheet(cells, ext), sheet(&[("A3", "1")], "")], "");
    let xml = part(
        &save(&bytes, &[sort_on(1, "A1:B3", 0, false, false)], true),
        SHEET1,
    );
    assert!(
        xml.contains("<xm:f>Sheet2!A3:B3</xm:f></x14:formula1><xm:sqref>B3</xm:sqref>"),
        "{xml}"
    );
}

/// Data on `Sheet1`, and two pivot tables on `Sheet2` that share one cache.
pub(super) fn pivots() -> Vec<u8> {
    const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PKG: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    const TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
    let data = [
        ("A2", "'Region"),
        ("B2", "'Rev"),
        ("A3", "'KR"),
        ("B3", "1"),
        ("A4", "'US"),
        ("B4", "2"),
    ];
    let report = [
        ("A3", "'Region"),
        ("B3", "'Sum"),
        ("A4", "'KR"),
        ("B4", "1"),
        ("A5", "'US"),
        ("B5", "2"),
        ("A6", "'Total"),
        ("B6", "3"),
        ("D3", "'Region"),
        ("E3", "'Sum"),
        ("D4", "'KR"),
        ("E4", "1"),
        ("D5", "'US"),
        ("E5", "2"),
        ("D6", "'Total"),
        ("E6", "3"),
    ];
    let bytes = book(&[sheet(&data, ""), sheet(&report, "")], "");
    let pivot = |name: &str, at: &str| {
        format!(
            r#"<pivotTableDefinition xmlns="{MAIN}" name="{name}" cacheId="7" dataCaption="Values"><location ref="{at}" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="2"><pivotField axis="axisRow" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></rowItems><colItems count="1"><i/></colItems><dataFields count="1"><dataField name="Sum" fld="1" baseField="0" baseItem="0"/></dataFields></pivotTableDefinition>"#
        )
    };
    let link = |list: &str| format!(r#"<Relationships xmlns="{PKG}">{list}</Relationships>"#);
    let cache_link = link(&format!(
        r#"<Relationship Id="rId1" Type="{REL}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>"#
    ));
    let tables = link(&format!(
        r#"<Relationship Id="rId1" Type="{REL}/pivotTable" Target="../pivotTables/pivotTable1.xml"/><Relationship Id="rId2" Type="{REL}/pivotTable" Target="../pivotTables/pivotTable2.xml"/>"#
    ));
    let cache = format!(
        r#"<pivotCacheDefinition xmlns="{MAIN}" xmlns:r="{REL}" refreshOnLoad="1" saveData="0" recordCount="2"><cacheSource type="worksheet"><worksheetSource ref="A2:B4" sheet="Sheet1"/></cacheSource><cacheFields count="2"><cacheField name="Region" numFmtId="0"><sharedItems count="2"><s v="KR"/><s v="US"/></sharedItems></cacheField><cacheField name="Rev" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="1" maxValue="2"/></cacheField></cacheFields></pivotCacheDefinition>"#
    );
    let types = format!(
        r#"<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="{TYPE}.pivotTable+xml"/><Override PartName="/xl/pivotTables/pivotTable2.xml" ContentType="{TYPE}.pivotTable+xml"/><Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="{TYPE}.pivotCacheDefinition+xml"/></Types>"#
    );
    let book_link = format!(
        r#"<Relationship Id="rId50" Type="{REL}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>"#
    );
    patched(
        &bytes,
        &[
            ("xl/pivotTables/pivotTable1.xml", &pivot("One", "A3:B6")),
            ("xl/pivotTables/pivotTable2.xml", &pivot("Two", "D3:E6")),
            ("xl/pivotTables/_rels/pivotTable1.xml.rels", &cache_link),
            ("xl/pivotTables/_rels/pivotTable2.xml.rels", &cache_link),
            ("xl/pivotCache/pivotCacheDefinition1.xml", &cache),
            ("xl/worksheets/_rels/sheet2.xml.rels", &tables),
        ],
        &[
            ("[Content_Types].xml", "</Types>", &types),
            ("xl/_rels/workbook.xml.rels", "</Relationships>", &book_link),
            (
                "xl/workbook.xml",
                "</workbook>",
                r#"<pivotCaches><pivotCache cacheId="7" r:id="rId50"/></pivotCaches></workbook>"#,
            ),
        ],
    )
}

fn pivot_refs(bytes: &[u8]) -> [String; 3] {
    [
        "xl/pivotTables/pivotTable1.xml",
        "xl/pivotTables/pivotTable2.xml",
        "xl/pivotCache/pivotCacheDefinition1.xml",
    ]
    .map(|name| {
        let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
        if !package.has_part(name) {
            return String::new();
        }
        let xml = package.read_part_xml_utf8(name).unwrap();
        let at = xml.find(" ref=\"").unwrap() + 6;
        xml[at..at + xml[at..].find('"').unwrap()].to_owned()
    })
}

#[test]
fn pivot_tables_and_their_source_shift_with_their_own_sheet() {
    let bytes = pivots();
    let on = |sheet_id, address: &str, direction| XlsxEdit::ShiftCells {
        sheet_id,
        address: area(address),
        direction,
    };
    use ShiftDirection::*;
    for (edit, refs) in [
        (rows(1, 1, 2, true), ["A3:B6", "D3:E6", "A4:B6"]),
        (rows(1, 4, 1, true), ["A3:B6", "D3:E6", "A2:B5"]),
        (rows(1, 1, 1, false), ["A3:B6", "D3:E6", "A1:B3"]),
        (rows(2, 1, 2, true), ["A5:B8", "D5:E8", "A2:B4"]),
        (rows(2, 1, 1, false), ["A2:B5", "D2:E5", "A2:B4"]),
        (on(1, "A1:B1", Down), ["A3:B6", "D3:E6", "A3:B5"]),
        (on(2, "A1:B1", Down), ["A4:B7", "D3:E6", "A2:B4"]),
        (on(2, "A3:A6", Right), ["B3:C6", "E3:F6", "A2:B4"]),
        (on(2, "A3:B6", Left), ["", "B3:C6", "A2:B4"]),
        (rows(1, 9, 1, true), ["A3:B6", "D3:E6", "A2:B4"]),
    ] {
        for defer in modes() {
            let out = save(&bytes, std::slice::from_ref(&edit), defer);
            assert_eq!(pivot_refs(&out), refs, "{edit:?}");
        }
    }
    let err = open(&bytes).apply_edits_bytes(&[on(2, "B4", Down)], EditOptions::default());
    assert!(err
        .unwrap_err()
        .to_string()
        .contains("a pivot table at A3:B6"));
}

/// Values around `B2:C3`, and formulas on both sheets that read them.
fn grid() -> Vec<u8> {
    let first = [
        ("A1", "1"),
        ("A2", "2"),
        ("B2", "3"),
        ("C2@2", "4"),
        ("D2", "=B2+C2|7"),
        ("A3", "5"),
        ("B3", "6"),
        ("C3", "7"),
        ("D3", "=SUM(B2:B3)|9"),
        ("B4", "8"),
        ("F9", "=SUM(B2:C3)+$B$4|28"),
    ];
    let second = [
        ("A1", "=Sheet1!B2|3"),
        ("A2", "=SUM(Sheet1!B:B)|17"),
        ("A3", "=SUM(Sheet1!$B$3:$B$4)|14"),
        ("A4", "=SUM(Sheet1!2:2)|16"),
        ("A5", "=Box|6"),
    ];
    let name = "<definedName name=\"Box\">Sheet1!$B$3</definedName>";
    book(&[sheet(&first, ""), sheet(&second, "")], name)
}

#[test]
fn cells_shift_in_all_four_directions() {
    use ShiftDirection::*;
    let cases: [(_, _, &str, &str, &str); 4] = [
        (
            "B2:C2",
            Down,
            "A2 B2 C2 D2 B3 C3 B4 C4 B5",
            "2   7 3 4 6 7 8",
            "D2=B3+C3 D3=SUM(B3:B4) F9=SUM(B3:C4)+$B$5 Sheet2!A1=Sheet1!B3 Sheet2!A2=SUM(Sheet1!B:B) Sheet2!A3=SUM(Sheet1!$B$4:$B$5) Sheet2!A4=SUM(Sheet1!2:2)",
        ),
        (
            "B2:B3",
            Right,
            "A2 B2 C2 D2 E2 A3 B3 C3 D3 E3 B4",
            "2  3 4 7 5  6 7 9 8",
            "E2=C2+D2 E3=SUM(C2:C3) F9=SUM(C2:D3)+$B$4 Sheet2!A1=Sheet1!C2 Sheet2!A2=SUM(Sheet1!B:B) Sheet2!A3=SUM(Sheet1!$B$3:$B$4) Sheet2!A4=SUM(Sheet1!2:2)",
        ),
        (
            "B2:B2",
            Up,
            "A2 B2 C2 B3 C3 B4",
            "2 6 4 8 7 ",
            "D2=#REF!+C2 D3=SUM(B2:B2) F9=SUM(B2:C3)+$B$3 Sheet2!A1=#REF! Sheet2!A3=SUM(Sheet1!$B$2:$B$3)",
        ),
        (
            "B2:B3",
            Left,
            "A2 B2 C2 A3 B3 C3 B4",
            "2 4 #REF! 5 7 #REF! 8",
            "C2=#REF!+B2 C3=SUM(#REF!) F9=SUM(B2:B3)+$B$4 Sheet2!A1=#REF!",
        ),
    ];
    for (address, direction, cells, values, formulas) in cases {
        for defer in modes() {
            let out = save(&grid(), &[shift(address, direction)], defer);
            let wb = open(&out);
            for f in formulas.split(' ') {
                let (at, f) = f.split_once('=').unwrap();
                assert_eq!(formula(&wb, at), f, "{direction:?} {at}");
            }
            if !defer {
                assert_eq!(all_shown(&wb, cells), values, "{direction:?}");
            }
        }
    }
    let out = save(&grid(), &[shift("B2:C2", Down)], true);
    assert!(part(&out, SHEET1).contains(r#"<c r="C3" s="2">"#));
    assert_eq!(
        open(&out).view_meta().defined_names[0].formula,
        "Sheet1!$B$4"
    );
    // the same cells back again
    if CALC {
        let back = open(&save(&out, &[shift("B2:C2", Up)], false));
        assert_eq!(formula(&back, "F9"), "SUM(B2:C3)+$B$4");
        assert_eq!(
            all_shown(&back, "B2 C2 D2 D3 B4 F9 Sheet2!A3"),
            "3 4 7 9 8 28 14"
        );
    }
}

#[test]
fn everything_on_a_shifted_cell_goes_with_it() {
    use ShiftDirection::*;
    let tail = r#"<mergeCells count="2"><mergeCell ref="B4:C5"/><mergeCell ref="E1:F1"/></mergeCells><conditionalFormatting sqref="B3 E3"><cfRule type="expression" dxfId="0" priority="1"><formula>B3&gt;1</formula></cfRule></conditionalFormatting><dataValidations count="2"><dataValidation type="whole" sqref="B2"><formula1>B3</formula1></dataValidation><dataValidation type="whole" sqref="A1"><formula1>1</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="B3" location="Sheet1!B4"/><hyperlink ref="B2" location="Sheet1!A1"/></hyperlinks>"#;
    let cells = [("B2", "1"), ("B3", "2"), ("B4", "3"), ("E1", "4")];
    let bytes = book(&[sheet(&cells, tail)], "");
    let note = |a1: &str| {
        XlsxEdit::Comment(CommentEdit::SetNote {
            sheet_id: 1,
            note: LegacyComment {
                coord: at(a1),
                author: "a".into(),
                text: format!("on {a1}"),
                visible: false,
            },
        })
    };
    let bytes = save(&bytes, &[note("B2"), note("B3"), note("E1")], true);
    let notes = |wb: &XlsxWorkbook| {
        let list = wb.comments(1).unwrap().into_iter();
        list.map(|c| c.coord.to_a1()).collect::<Vec<_>>().join(" ")
    };
    let down = save(&bytes, &[shift("B2:C2", Down)], true);
    let xml = part(&down, SHEET1);
    for s in [
        r#"<mergeCell ref="B5:C6"/><mergeCell ref="E1:F1"/>"#,
        r#"sqref="B4 E3""#,
        "<formula>B4&gt;1</formula>",
        r#"sqref="B3"><formula1>B4</formula1>"#,
        r#"<hyperlink ref="B4" location="Sheet1!B5"/>"#,
    ] {
        assert!(xml.contains(s), "{s}\n{xml}");
    }
    assert_eq!(notes(&open(&down)), "B3 B4 E1");
    let up = save(&bytes, &[shift("B2:C2", Up)], true);
    let xml = part(&up, SHEET1);
    for s in [
        r#"<mergeCell ref="B3:C4"/>"#,
        r#"sqref="B2 E3""#,
        r#"<dataValidations count="1">"#,
        r#"<hyperlinks><hyperlink ref="B2" location="Sheet1!B3"/></hyperlinks>"#,
    ] {
        assert!(xml.contains(s), "{s}\n{xml}");
    }
    assert_eq!(notes(&open(&up)), "B2 E1");
    let vml = open(&up)
        .package
        .entry_names()
        .iter()
        .find(|n| n.contains("vmlDrawing"))
        .cloned();
    let vml = part(&up, &vml.unwrap());
    assert!(vml.contains("Row>1<") && !vml.contains("Row>2<"), "{vml}");
}

#[test]
fn a_shift_moves_whole_arrays_or_nothing() {
    use ShiftDirection::*;
    let cells = [
        ("B2", "{B2:C3}=SEQUENCE(2,2)|1"),
        ("C2", "2"),
        ("B3", "3"),
        ("C3", "4"),
    ];
    let bytes = book(&[sheet(&cells, "")], "");
    let cse = bytes.clone();
    let cse = patched(&cse, &[], &[(SHEET1, r#" cm="1""#, "")]);
    for bytes in [bytes, cse] {
        let shifted = |address, direction| {
            open(&bytes)
                .apply_edits_deferred_bytes(&[shift(address, direction)], EditOptions::default())
        };
        for (address, direction) in [
            ("B2", Right),
            ("B2", Down),
            ("C2:C3", Right),
            ("A2", Left),
            ("B1", Up),
            ("B2:C2", Up),
            ("B2:B3", Left),
        ] {
            let err = shifted(address, direction).unwrap_err();
            assert!(
                matches!(err, XlsxError::ArrayFormulaOverlap { .. }),
                "{address} {err}"
            );
        }
        for (address, direction, range) in [
            ("B2:C2", Down, "B3:C4"),
            ("B2:B3", Right, "C2:D3"),
            ("A2:A3", Left, "A2:B3"),
            ("B1:C1", Up, "B1:C2"),
        ] {
            let out = shifted(address, direction).unwrap().0;
            assert_valid(&out);
            assert_eq!(arrays(&open(&out)), [range], "{address}");
        }
        let out = shifted("B2:C3", Up).unwrap().0;
        assert!(arrays(&open(&out)).is_empty());
    }
    if CALC {
        let wb = open(&save(&bytes_with_reader(), &[shift("B2:C2", Down)], false));
        assert_eq!(all_shown(&wb, "B2 B3 C3 B4 C4 E1"), " 1 2 3 4 10");
    }
}

fn bytes_with_reader() -> Vec<u8> {
    let cells = [
        ("E1", "=SUM(B2:C3)|10"),
        ("B2", "{B2:C3}=SEQUENCE(2,2)|1"),
        ("C2", "2"),
        ("B3", "3"),
        ("C3", "4"),
    ];
    book(&[sheet(&cells, "")], "")
}

#[test]
fn a_shift_that_cannot_keep_everything_is_refused() {
    use ShiftDirection::*;
    let table = r#"<table name="T" displayName="T" ref="H2:I3" totalsRowShown="0"><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns></table>"#;
    let cells = [
        ("A1", "1"),
        ("B1048576", "2"),
        ("XFD5", "3"),
        ("H2", "'a"),
        ("I2", "'b"),
        ("H3", "1"),
        ("I3", "2"),
    ];
    let first = Sheet {
        tables: &[table],
        ..sheet(
            &cells,
            r#"<mergeCells count="1"><mergeCell ref="D3:E4"/></mergeCells>"#,
        )
    };
    let bytes = book(&[first], "");
    let run = |edit: XlsxEdit| {
        let mut wb = open(&bytes);
        let result = wb.apply_in_memory_deferred(&[edit], EditOptions::default());
        assert!(wb.to_zip_bytes().unwrap() == bytes || result.is_ok());
        result.map(|_| wb).map_err(|e| e.to_string())
    };
    for (address, direction, message) in [
        ("B7", Down, "B1048576"),
        ("C5", Right, "XFD5"),
        ("D1", Down, "a merge at D3:E4"),
        ("D3", Left, "a merge at D3:E4"),
        ("H1", Down, "a table at H2:I3"),
        ("H3:I3", Up, "a table at H2:I3"),
    ] {
        let err = run(shift(address, direction)).err().unwrap();
        assert!(err.contains(message), "{address}: {err}");
    }
    let reversed = XlsxEdit::ShiftCells {
        sheet_id: 1,
        address: CellRange {
            start: at("B2"),
            end: at("A1"),
        },
        direction: Up,
    };
    assert!(run(reversed).is_err());
    let wb = run(shift("H1:I1", Down)).unwrap();
    assert_eq!(wb.tables()[0].range, area("H3:I4"));
    // a delete never moves cells off the sheet
    assert_eq!(shown(&run(shift("B7", Up)).unwrap(), "B1048575"), "2");
    assert!(run(shift("H2:I3", Up)).unwrap().tables().is_empty());

    let locked = book(
        &[sheet(
            &[("A1@1", "1"), ("A2@1", "2"), ("C1", "3")],
            r#"<sheetProtection sheet="1"/>"#,
        )],
        "",
    );
    let (wb, opts) = (open(&locked), EditOptions::default());
    for edit in [shift("A1", Down), shift("A1", Right), shift("A1", Left)] {
        let err = wb
            .apply_edits_deferred_bytes(std::slice::from_ref(&edit), opts)
            .unwrap_err();
        assert!(err.to_string().contains("protect"), "{err}");
        let force = EditOptions {
            force_unprotect: true,
            ..opts
        };
        assert!(wb.apply_edits_deferred_bytes(&[edit], force).is_ok());
    }
}

#[test]
fn an_active_filter_keeps_its_rows() {
    let cells = [("A1", "'a"), ("A2", "1"), ("A3", "2")];
    let tail = r#"<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>"#;
    let first = Sheet {
        hidden: &[3],
        ..sheet(&cells, tail)
    };
    let bytes = book(&[first], "");
    let run = |address, direction| {
        open(&bytes)
            .apply_edits_deferred_bytes(&[shift(address, direction)], EditOptions::default())
    };
    let err = run("A1", ShiftDirection::Down).unwrap_err();
    assert!(err.to_string().contains("an active filter at A1:A3"));
    let out = run("A1:A3", ShiftDirection::Right).unwrap().0;
    assert!(part(&out, SHEET1).contains(r#"<autoFilter ref="B1:B3"><filterColumn colId="0">"#));
}

#[test]
fn an_input_is_checked_where_a_shift_leaves_it() {
    let rule = r#"<dataValidations count="1"><dataValidation type="whole" operator="lessThan" showErrorMessage="1" sqref="A5"><formula1>10</formula1></dataValidation></dataValidations>"#;
    let bytes = book(&[sheet(&[("A1", "1")], rule)], "");
    let batch = [
        num("A4", 50.),
        shift("A5", ShiftDirection::Down),
        num("A9", 1.),
    ];
    save(&bytes, &batch, true);
    let batch = [num("A5", 50.), shift("A1", ShiftDirection::Down)];
    let (index, cell, _) = refused(&bytes, &batch, true);
    assert_eq!((index, cell.as_str()), (0, "A6"));
}

#[test]
fn a_shared_formula_is_split_when_part_of_it_shifts() {
    let cells = [
        ("A2", "1"),
        ("A3", "2"),
        ("A4", "3"),
        ("B2", "=A2*2|2"),
        ("B3", "=A3*2|4"),
        ("B4", "=A4*2|6"),
    ];
    let bytes = book(&[sheet(&cells, "")], "");
    let bytes = patched(
        &bytes,
        &[],
        &[
            (
                SHEET1,
                "<f>A2*2</f>",
                r#"<f t="shared" ref="B2:B4" si="0">A2*2</f>"#,
            ),
            (SHEET1, "<f>A3*2</f>", r#"<f t="shared" si="0"/>"#),
            (SHEET1, "<f>A4*2</f>", r#"<f t="shared" si="0"/>"#),
        ],
    );
    for (edit, formulas) in [
        (
            shift("B3", ShiftDirection::Down),
            [("B2", "A2*2"), ("B4", "A3*2"), ("B5", "A4*2")],
        ),
        (
            shift("A3", ShiftDirection::Down),
            [("B2", "A2*2"), ("B3", "A4*2"), ("B4", "A5*2")],
        ),
    ] {
        for defer in modes() {
            let wb = open(&save(&bytes, std::slice::from_ref(&edit), defer));
            for (at, f) in formulas {
                assert_eq!(formula(&wb, at), f, "{edit:?} {at}");
            }
        }
    }
}

#[test]
fn a_whole_array_can_be_shifted_away() {
    let cells = [
        ("A1", "{A1:A2}=B1:B2|3"),
        ("A2", "4"),
        ("B1", "3"),
        ("B2", "4"),
        ("C1", "=SUM(B1:B2)|7"),
    ];
    let bytes = book(&[sheet(&cells, "")], "");
    let cse = patched(&bytes, &[], &[(SHEET1, r#" cm="1""#, "")]);
    for bytes in [bytes, cse] {
        for defer in modes() {
            let wb = open(&save(
                &bytes,
                &[shift("A1:A2", ShiftDirection::Left)],
                defer,
            ));
            assert_eq!(all_shown(&wb, "A1 A2"), "3 4");
            assert_eq!(formula(&wb, "B1"), "SUM(A1:A2)");
            assert!(arrays(&wb).is_empty());
            let wb = open(&save(&bytes, &[shift("A1:A2", ShiftDirection::Up)], defer));
            assert_eq!(all_shown(&wb, "A1 A2 B1 B2"), "  3 4");
        }
    }
}

#[test]
fn a_shifted_cell_goes_before_the_extensions_of_its_row() {
    const EXT: &str = r#"<extLst><ext uri="{11111111-2222-3333-4444-555555555555}"/></extLst>"#;
    let cells = [("A1", "5"), ("B1", "6"), ("D1", "7"), ("C2", "8")];
    let bytes = book(&[sheet(&cells, "")], "");
    let row = |row: &str| format!("{row}{EXT}</row>");
    let c2 = r#"<c r="C2" s="0"><v>8</v></c>"#;
    let full = patched(&bytes, &[], &[(SHEET1, &format!("{c2}</row>"), &row(c2))]);
    let empty = patched(&full, &[], &[(SHEET1, c2, "")]);
    for (bytes, address, order) in [
        (&full, "B1", "B2 C2"),
        (&full, "D1", "C2 D2"),
        (&full, "A1:D1", "A2 B2 D2"),
        (&empty, "A1:D1", "A2 B2 D2"),
    ] {
        for defer in modes() {
            let edit = shift(address, ShiftDirection::Down);
            let xml = part(&save(bytes, &[edit], defer), SHEET1);
            let start = xml.find(r#"<row r="2""#).unwrap();
            let row = &xml[start..start + xml[start..].find("</row>").unwrap()];
            assert!(row.ends_with(EXT), "{row}");
            let found: Vec<_> = (row.split("<c r=\"").skip(1))
                .map(|c| c.split('"').next().unwrap())
                .collect();
            assert_eq!(found.join(" "), order);
        }
    }
    let xml = part(&save(&full, &[num("D2", 1.)], true), SHEET1);
    assert!(xml.contains(&format!("<v>1</v></c>{EXT}")), "{xml}");
}

/// [`pivots`] whose cache has records.
fn recorded_pivots() -> Vec<u8> {
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let records = r#"<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2"><r><x v="0"/><n v="1"/></r><r><x v="1"/><n v="2"/></r></pivotCacheRecords>"#;
    let link = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>"#
    );
    patched(
        &pivots(),
        &[
            ("xl/pivotCache/pivotCacheRecords1.xml", records),
            ("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", &link),
        ],
        &[
            (
                "[Content_Types].xml",
                "</Types>",
                r#"<Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/></Types>"#,
            ),
            (
                "xl/pivotCache/pivotCacheDefinition1.xml",
                r#"refreshOnLoad="1" saveData="0""#,
                r#"r:id="rId1" refreshOnLoad="1""#,
            ),
        ],
    )
}

#[test]
fn each_sheet_owns_its_pivot_tables() {
    let bytes = recorded_pivots();
    let copy = XlsxEdit::Sheet(SheetEdit::Duplicate {
        source_sheet_id: 2,
        new_name: "Copy".into(),
        sheet_id: Some(3),
    });
    let delete = |sheet_id| XlsxEdit::Sheet(SheetEdit::Delete { sheet_id });
    let names = |bytes: &[u8]| -> Vec<String> {
        let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
        let names = package.entry_names().iter();
        names.filter(|n| n.contains("pivot")).cloned().collect()
    };
    let gone = |bytes: &[u8]| {
        assert!(names(bytes).is_empty(), "{:?}", names(bytes));
        for name in [
            "[Content_Types].xml",
            "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels",
        ] {
            assert!(!part(bytes, name).contains("pivot"), "{name}");
        }
    };
    let refs = |bytes: &[u8]| -> Vec<String> {
        let tables = names(bytes).into_iter();
        let mut refs: Vec<_> = tables
            .filter(|n| n.starts_with("xl/pivotTables/pivotTable"))
            .map(|n| {
                let xml = part(bytes, &n);
                let at = xml.find(" ref=\"").unwrap() + 6;
                xml[at..at + 5].trim_end_matches('"').to_owned()
            })
            .collect();
        refs.sort();
        refs
    };
    for defer in modes() {
        let copied = save(&bytes, std::slice::from_ref(&copy), defer);
        assert_eq!(refs(&copied), ["A3:B6", "A3:B6", "D3:E6", "D3:E6"]);
        let caches = |bytes: &[u8]| {
            let names = names(bytes);
            let own = |n: &&String| n.starts_with("xl/pivotCache/pivot");
            names.iter().filter(own).count()
        };
        assert_eq!(caches(&copied), 2);
        for (sheet, original) in [(2, ["A4:B7", "D4:E7"]), (3, ["A3:B6", "D3:E6"])] {
            let out = save(&copied, &[rows(sheet, 1, 1, true)], defer);
            assert_eq!(refs(&out), ["A3:B6", "A4:B7", "D3:E6", "D4:E7"]);
            assert_eq!(pivot_refs(&out)[..2], original);
        }
        // the cache stays for as long as a pivot table reads it
        for sheet in [2, 3] {
            let left = save(&copied, &[delete(sheet)], defer);
            assert_eq!(refs(&left), ["A3:B6", "D3:E6"]);
            assert_eq!(caches(&left), 2);
            gone(&save(&left, &[delete(5 - sheet)], defer));
        }
        gone(&save(&bytes, &[delete(2)], defer));
        gone(&save(&bytes, &[rows(2, 3, 4, false)], defer));
    }
}

#[test]
fn a_shift_never_drops_what_lies_on_blank_cells() {
    use ShiftDirection::*;
    let plain = book(&[sheet(&[("A1", "1")], "")], "");
    let note = |a1: &str| {
        XlsxEdit::Comment(CommentEdit::SetNote {
            sheet_id: 1,
            note: LegacyComment {
                coord: at(a1),
                author: "a".into(),
                text: "note".into(),
                visible: false,
            },
        })
    };
    let noted = save(&plain, &[note("XFD5")], true);
    let link = |range: &str| {
        let tail =
            format!(r#"<hyperlinks><hyperlink ref="{range}" location="Sheet1!A1"/></hyperlinks>"#);
        book(&[sheet(&[("A1", "1")], &tail)], "")
    };
    let cell = [("B1048575", "{B1048575:C1048576}=A1|1")];
    let dynamic = book(&[sheet(&cell, "")], "");
    let cse = patched(&dynamic, &[], &[(SHEET1, r#" cm="1""#, "")]);
    for (bytes, address, direction, message) in [
        (&noted, "C5", Right, "XFD5"),
        (&link("XFD5"), "C5", Right, "XFD5"),
        (&link("B1048570:B1048576"), "B2", Down, "B1048576"),
        (&cse, "B1:C1", Down, "C1048576"),
        (&dynamic, "B1:C1", Down, "C1048576"),
    ] {
        for defer in modes() {
            let (mut wb, opts) = (open(bytes), EditOptions::default());
            let edits = [shift(address, direction)];
            let err = match defer {
                true => wb.apply_in_memory_deferred(&edits, opts).map(drop),
                false => wb
                    .apply_in_memory(&edits, &CalcDiff::default(), opts)
                    .map(drop),
            };
            let err = err.unwrap_err().to_string();
            assert!(err.contains(message), "{address}: {err}");
            assert!(&wb.to_zip_bytes().unwrap() == bytes);
        }
    }
    let up = save(&cse, &[shift("B1:C1", Up)], true);
    assert_eq!(arrays(&open(&up)), ["B1048574:C1048575"]);
    save(&noted, &[shift("C6", Right)], true);
    // a link on a whole column covers the same cells after the shift
    let column = link("B1:B1048576");
    let xml = part(&save(&column, &[shift("B2", Down)], true), SHEET1);
    assert!(xml.contains(r#"ref="B1:B1048576""#), "{xml}");
}

#[test]
fn a_sort_leaves_foreign_validations_alone() {
    let cells = [("A1", "2"), ("A2", "1"), ("B1", "1"), ("B2", "1")];
    let foreign = r#"<extLst><ext uri="{11111111-2222-3333-4444-555555555555}" xmlns:q="urn:q"><q:dataValidations><q:dataValidation sqref="B1"><q:formula1>A1</q:formula1><q:f>A1</q:f><q:sqref>B1</q:sqref></q:dataValidation><dataValidation sqref="B1"><formula1>A1</formula1></dataValidation></q:dataValidations></ext></extLst>"#;
    let own = |a1: &str, row| {
        format!(
            r#"<dataValidation type="custom" allowBlank="1" sqref="{a1}"><formula1>A{row}&lt;9</formula1></dataValidation>"#
        )
    };
    let cells = if CALC { &cells[..] } else { &cells[..2] };
    let tail = format!(
        r#"<dataValidations count="1">{}</dataValidations>{foreign}"#,
        own("B1", 1)
    );
    let bytes = book(&[sheet(cells, &tail)], "");
    for defer in modes() {
        let sort = sort_on(1, "A1:B2", 0, false, false);
        let xml = part(&save(&bytes, &[sort], defer), SHEET1);
        assert!(xml.contains(foreign), "{xml}");
        assert!(xml.contains(&own("B2", 2)), "{xml}");
    }
}

#[test]
fn a_filter_that_is_shifted_away_shows_its_rows() {
    use ShiftDirection::*;
    let cells = [
        ("A1", "'a"),
        ("A2", "1"),
        ("A3", "2"),
        ("A4", "2"),
        ("A5", "1"),
        ("A8", "6"),
        ("C1", "'b"),
        ("C2", "1"),
        ("C3", "1"),
        ("C4", "2"),
        ("C5", "1"),
    ];
    let column = r#"<filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn>"#;
    let tail = format!(r#"<autoFilter ref="A1:A5">{column}</autoFilter>"#);
    let table = format!(
        r#"<table name="T" displayName="T" ref="C1:C5" totalsRowShown="0"><autoFilter ref="C1:C5">{column}</autoFilter><tableColumns count="1"><tableColumn id="1" name="b"/></tableColumns></table>"#
    );
    // only the filter hides row 3, a table hides row 4 as well, and row 5 is hidden by hand
    let first = Sheet {
        hidden: &[3, 4, 5],
        tables: &[&table],
        ..sheet(&cells, &tail)
    };
    let bytes = book(&[first], "");
    let count = book(
        &[Sheet {
            hidden: &[3],
            ..sheet(
                &[
                    ("A1", "'a"),
                    ("A2", "1"),
                    ("A3", "2"),
                    ("C3", "4"),
                    ("A6", "6"),
                    ("E1", "=SUBTOTAL(109,C1:C3)|0"),
                ],
                &tail.replace("A5", "A3"),
            )
        }],
        "",
    );
    for defer in modes() {
        for (edits, shown_row, value) in [
            (vec![shift("A1:A5", Up)], "A3", "6"),
            (vec![num("A3", 1.), shift("A1:A5", Up)], "A3", "6"),
            (vec![shift("A1:B5", Left)], "A3", "1"),
        ] {
            let wb = open(&save(&bytes, &edits, defer));
            assert_eq!(hidden(&wb, 1), [4, 5], "{edits:?}");
            assert_eq!(shown(&wb, shown_row), value);
        }
        // clearing the table's filter leaves the rows of the other one
        let wb = open(&save(&bytes, &[shift("C1:C5", Up)], defer));
        assert_eq!(hidden(&wb, 1), [3, 4, 5]);
        let wb = open(&save(&count, &[shift("A1:A3", Up)], defer));
        assert!(hidden(&wb, 1).is_empty());
        let total = if defer { "" } else { "4" };
        assert_eq!(all_shown(&wb, "A3 E1"), format!("6 {total}"));
    }
}

#[test]
fn a_filter_shifted_away_after_other_edits_shows_its_rows() {
    use ShiftDirection::*;
    let cells = [
        ("A1", "'a"),
        ("A2", "1"),
        ("A3", "2"),
        ("A6", "33"),
        ("E9", "1"),
    ];
    let tail = r#"<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>"#;
    let filtered = Sheet {
        hidden: &[3],
        ..sheet(&cells, tail)
    };
    let bytes = book(&[filtered, sheet(&[("A1", "1"), ("A2", "2")], "")], "");
    let on = |sheet_id, address: &str, direction| XlsxEdit::ShiftCells {
        sheet_id,
        address: area(address),
        direction,
    };
    let hide = |hidden| {
        XlsxEdit::Rows(AxisEdit::SetHidden {
            sheet_id: 1,
            start: 3,
            end: 3,
            hidden,
        })
    };
    let resize = XlsxEdit::Rows(AxisEdit::Resize {
        sheet_id: 1,
        start: 3,
        end: 3,
        size: 20.,
    });
    let raw = XlsxEdit::RawSet(bitefoundry_opc::RawSet::new(
        "xl/worksheets/sheet2.xml",
        "/worksheet/sheetData/row[1]",
        bitefoundry_opc::RawAction::Remove,
    ));
    let copy = XlsxEdit::Sheet(SheetEdit::Duplicate {
        source_sheet_id: 1,
        new_name: "Copy".into(),
        sheet_id: Some(9),
    });
    let gone = XlsxEdit::Sheet(SheetEdit::Delete { sheet_id: 2 });
    let input = XlsxEdit::MoveRange {
        src_sheet_id: 1,
        src_range: area("E9"),
        dst_sheet_id: 1,
        dst_origin: at("A3"),
    };
    let up = || shift("A1:A3", Up);
    let one = || num("A3", 1.);
    // the edits, the sheet to look at, its hidden rows and where the last value went
    let cases = [
        (vec![one(), shift("D1", Down), up()], "Sheet1", vec![], "A3"),
        (vec![one(), on(2, "A1", Down), up()], "Sheet1", vec![], "A3"),
        (vec![input, shift("D1", Down), up()], "Sheet1", vec![], "A3"),
        (
            vec![one(), rows(2, 1, 1, false), up()],
            "Sheet1",
            vec![],
            "A3",
        ),
        (vec![one(), resize, up()], "Sheet1", vec![], "A3"),
        (vec![one(), raw, up()], "Sheet1", vec![], "A3"),
        (vec![one(), gone, up()], "Sheet1", vec![], "A3"),
        (
            vec![one(), rows(1, 1, 2, true), shift("A3:A5", Up)],
            "Sheet1",
            vec![],
            "A5",
        ),
        (vec![one(), copy, on(9, "A1:A3", Up)], "Copy", vec![], "A3"),
        // a row hidden by hand stays hidden
        (vec![one(), hide(true), up()], "Sheet1", vec![3], "A3"),
        (
            vec![one(), hide(false), hide(true), up()],
            "Sheet1",
            vec![3],
            "A3",
        ),
    ];
    for (edits, name, rows, a1) in cases {
        for defer in modes() {
            let wb = open(&save(&bytes, &edits, defer));
            let view = wb.view_meta();
            let tab = view.sheets.iter().find(|s| s.name == name).unwrap();
            assert!(tab.hidden_rows.iter().eq(&rows), "{edits:?}");
            assert_eq!(shown(&wb, &format!("{name}!{a1}")), "33");
        }
    }
}

#[test]
fn a_filtered_row_hidden_again_by_hand_stays_hidden() {
    use ShiftDirection::*;
    let cells = [
        ("A1", "'a"),
        ("A2", "1"),
        ("A3", "2"),
        ("A4", "1"),
        ("A6", "33"),
    ];
    let tail = r#"<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>"#;
    // the filter hides row 3, and row 4 is hidden by hand
    let filtered = Sheet {
        hidden: &[3, 4],
        ..sheet(&cells, tail)
    };
    let bytes = book(&[filtered, sheet(&[("A1", "1"), ("A2", "2")], "")], "");
    let hide = |hidden| {
        XlsxEdit::Rows(AxisEdit::SetHidden {
            sheet_id: 1,
            start: 3,
            end: 3,
            hidden,
        })
    };
    let there = || XlsxEdit::ShiftCells {
        sheet_id: 2,
        address: area("A1"),
        direction: Down,
    };
    let up = || shift("A1:A3", Up);
    for between in [shift("D1", Down), there()] {
        for first in [vec![], vec![num("J9", 1.)], vec![there()]] {
            for (by_hand, rows) in [
                (vec![hide(false), hide(true)], vec![3, 4]),
                (vec![hide(true)], vec![3, 4]),
                (vec![hide(false)], vec![4]),
                (vec![], vec![4]),
            ] {
                let mut edits = first.clone();
                edits.extend(by_hand);
                edits.extend([num("A3", 1.), between.clone(), up()]);
                for defer in modes() {
                    let mut live = open(&bytes);
                    let opts = EditOptions::default();
                    match defer {
                        true => live.apply_in_memory_deferred(&edits, opts).map(drop),
                        false => live
                            .apply_in_memory(&edits, &CalcDiff::default(), opts)
                            .map(drop),
                    }
                    .unwrap();
                    for wb in [open(&save(&bytes, &edits, defer)), live] {
                        assert_eq!(hidden(&wb, 1), rows, "{edits:?}");
                        assert_eq!(shown(&wb, "A3"), "33");
                    }
                }
            }
        }
    }
}
