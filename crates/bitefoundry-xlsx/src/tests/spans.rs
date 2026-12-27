//! References across sheets, which only Excel computes, and new formulas in Excel's stored form.
use super::*;

/// Three sheets with `B1` over all of them, `C1` that reads it, and `E1` that does not.
fn spanned() -> Vec<u8> {
    spanned_with("=SUM(Sheet1:Sheet3!A1)|6", "")
}

fn spanned_with(b1: &str, names: &str) -> Vec<u8> {
    let first = [
        ("A1", "1"),
        ("B1", b1),
        ("C1", "=B1+1|7"),
        ("D1", "4"),
        ("E1", "=D1*2|8"),
        ("F1", "=B1+D1|10"),
    ];
    let sheet = |cells| Sheet {
        cells,
        ..Sheet::default()
    };
    book(
        &[
            sheet(&first),
            sheet(&[("A1", "2")]),
            sheet(&[("A1", "3")]),
            sheet(&[("A1", "5")]),
        ],
        names,
    )
}

/// The batch saved to bytes and applied in memory, where a session evaluates cell edits first.
fn applied(bytes: &[u8], edits: &[XlsxEdit], defer: bool) -> Vec<XlsxWorkbook> {
    let opts = EditOptions::default();
    let mut live = open(bytes);
    if defer {
        live.apply_in_memory_deferred(edits, opts).unwrap();
    } else {
        #[allow(unused_mut)]
        let mut diff = CalcDiff::default();
        #[cfg(feature = "calc")]
        if !live.requires_sequential_stage(edits, opts).unwrap() {
            let mut session = crate::calc::CalcSession::open(&live).unwrap();
            diff = session.apply_edits_and_evaluate(&live, edits).unwrap();
        }
        live.apply_in_memory(edits, &diff, opts).unwrap();
    }
    let reopened = open(&live.to_zip_bytes().unwrap());
    vec![open(&save(bytes, edits, defer)), live, reopened]
}

#[test]
fn edits_outside_a_span_keep_its_result() {
    let texts = [
        "SUM(Sheet1:Sheet3!A1)",
        "SUM('Sheet1:Sheet3'!A1)",
        "SUM(Sheet3:Sheet1!$A$1)",
        "IF(D1>0,SUM(Sheet1:Sheet3!A1),0)",
    ];
    for f in &texts[..3] {
        let bytes = spanned_with(&format!("={f}|6"), "");
        for defer in modes() {
            for wb in applied(&bytes, &[num("D1", 9.)], defer) {
                assert_eq!(formula(&wb, "B1"), *f);
                let rest = if defer { "6 7  " } else { "6 7 18 15" };
                assert_eq!(all_shown(&wb, "B1 C1 E1 F1"), rest, "{f}");
                assert_eq!(wb.full_calc_on_load(), defer);
            }
        }
    }
    // the same cell is an input here
    let bytes = spanned_with(&format!("={}|6", texts[3]), "");
    for defer in modes() {
        for wb in applied(&bytes, &[num("D1", 9.)], defer) {
            let e1 = if defer { "" } else { "18" };
            assert_eq!(all_shown(&wb, "B1 C1 E1 F1"), format!("  {e1} "));
            assert!(wb.full_calc_on_load());
        }
    }
}

#[test]
fn an_edit_inside_a_span_clears_what_reads_it() {
    let name = r#"<definedName name="Total">SUM(Sheet1:Sheet3!$A$1)</definedName>"#;
    for (f, names) in [("SUM(Sheet1:Sheet3!A1)", ""), ("Total", name)] {
        let bytes = spanned_with(&format!("={f}|6"), names);
        for sheet in [1, 2, 3] {
            for defer in modes() {
                let edit = [set_on(sheet, "A1", EditValue::Number(9.))];
                for wb in applied(&bytes, &edit, defer) {
                    assert_eq!(
                        (formula(&wb, "B1"), formula(&wb, "C1")),
                        (f.into(), "B1+1".into())
                    );
                    assert_eq!(all_shown(&wb, "B1 C1 E1 F1"), "  8 ", "{f} {sheet}");
                    assert!(wb.full_calc_on_load());
                }
            }
        }
        for defer in modes() {
            for wb in applied(&bytes, &[set_on(4, "A1", EditValue::Number(9.))], defer) {
                assert_eq!(all_shown(&wb, "B1 C1 E1 F1"), "6 7 8 10");
                assert_eq!(wb.full_calc_on_load(), defer);
            }
        }
    }
}

#[test]
fn moving_a_sheet_into_or_out_of_a_span_clears_it() {
    let reorder = |sheet_id, to_index| XlsxEdit::Sheet(SheetEdit::Reorder { sheet_id, to_index });
    let inside = [
        reorder(4, 1),
        reorder(2, 3),
        reorder(3, 1),
        XlsxEdit::Sheet(SheetEdit::Delete { sheet_id: 2 }),
        XlsxEdit::Sheet(SheetEdit::Add {
            name: "New".into(),
            sheet_id: None,
            after_sheet_id: Some(1),
        }),
        XlsxEdit::Sheet(SheetEdit::Rename {
            sheet_id: 3,
            new_name: "Last".into(),
        }),
    ];
    for defer in modes() {
        for edit in &inside {
            for wb in applied(&spanned(), std::slice::from_ref(edit), defer) {
                assert_eq!(all_shown(&wb, "B1 C1 E1 F1"), "  8 ", "{edit:?}");
                assert!(wb.full_calc_on_load(), "{edit:?}");
            }
        }
        let outside = [
            reorder(4, 0),
            XlsxEdit::Sheet(SheetEdit::Delete { sheet_id: 4 }),
        ];
        for edit in &outside {
            for wb in applied(&spanned(), std::slice::from_ref(edit), defer) {
                assert_eq!(all_shown(&wb, "B1 C1 E1 F1"), "6 7 8 10", "{edit:?}");
            }
        }
    }
}

#[test]
fn a_moved_formula_keeps_its_result() {
    let insert = |sheet_id, at| {
        XlsxEdit::Rows(AxisEdit::Insert {
            sheet_id,
            at,
            count: 1,
        })
    };
    let sheet = |cells| Sheet {
        cells,
        ..Sheet::default()
    };
    let first = [
        ("A1", "1"),
        ("B5", "=SUM(Sheet1:Sheet2!A1)|6"),
        ("C5", "=B5+1|7"),
    ];
    let bytes = book(&[sheet(&first), sheet(&[("A1", "5")])], "");
    for wb in applied(&bytes, &[insert(1, 3)], !CALC) {
        assert_eq!(formula(&wb, "B6"), "SUM(Sheet1:Sheet2!A1)");
        if CALC {
            assert_eq!(all_shown(&wb, "B6 C6"), "6 7");
            assert!(!wb.full_calc_on_load());
        }
    }
    for defer in modes() {
        for wb in applied(&bytes, &[insert(2, 1)], defer) {
            assert_eq!(all_shown(&wb, "B5 C5"), " ");
            assert!(wb.full_calc_on_load());
        }
    }
}

#[test]
fn single_cell_saves_treat_spans_like_batches() {
    let dir = std::env::temp_dir().join(format!("bitefoundry-spans-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let wb = open(&spanned());
    for (sheet, a1, values, recalc) in [
        ("Sheet1", "D1", "6 7 18 15", false),
        ("Sheet2", "A1", "  8 ", true),
    ] {
        let value = EditValue::Number(9.);
        let bytes = wb.set_cell_bytes(sheet, at(a1), value.clone()).unwrap().0;
        let path = dir.join(format!("{sheet}.xlsx"));
        wb.set_cell_save(&path, sheet, at(a1), value).unwrap();
        for out in [bytes, std::fs::read(&path).unwrap()] {
            assert_valid(&out);
            let out = open(&out);
            // without an engine a single-cell save leaves every other cell alone
            let values = if CALC { values } else { "6 7 8 10" };
            assert_eq!(all_shown(&out, "B1 C1 E1 F1"), values);
            assert_eq!(out.full_calc_on_load(), CALC && recalc);
            assert_eq!(formula(&out, "B1"), "SUM(Sheet1:Sheet3!A1)");
        }
    }
    std::fs::remove_dir_all(dir).unwrap();
}

#[cfg(feature = "calc")]
#[test]
fn a_session_keeps_waiting_for_excel_once_a_span_is_cleared() {
    let opts = EditOptions::default();
    let mut wb = open(&spanned());
    let mut session = crate::calc::CalcSession::open(&wb).unwrap();
    for (edit, shown) in [
        (num("D1", 9.), "6 7 18 15"),
        (set_on(2, "A1", EditValue::Number(8.)), "  18 "),
        (num("D1", 1.), "  2 "),
        (fx("G1", "=B1*2"), "  2 "),
    ] {
        let edits = [edit];
        let diff = session.apply_edits_and_evaluate(&wb, &edits).unwrap();
        wb.apply_in_memory(&edits, &diff, opts).unwrap();
        assert_eq!(all_shown(&wb, "B1 C1 E1 F1"), shown);
        assert_eq!(wb.full_calc_on_load(), !shown.starts_with('6'));
    }
    let diff = session.recalculate_all(&wb).unwrap();
    assert!(diff.deferred && diff.updates.is_empty() && wb.is_calc_noop(&diff));
    wb.apply_in_memory_recalc(&diff, opts).unwrap();
    assert!(wb.full_calc_on_load());
}

#[cfg(feature = "calc")]
#[test]
fn a_spilled_span_feeds_its_readers() {
    let f = "{B1:B2}=_xlfn.VSTACK(Sheet1:Sheet2!A1)|1";
    let cells = [
        ("A1", "1"),
        ("B1", f),
        ("B2", "2"),
        ("C1", "=SUM(B1:B2)+D1|7"),
        ("D1", "4"),
    ];
    let first = Sheet {
        cells: &cells,
        ..Sheet::default()
    };
    let second = Sheet {
        cells: &[("A1", "2")],
        ..Sheet::default()
    };
    let bytes = book(&[first, second], "");
    for wb in applied(&bytes, &[num("D1", 9.)], false) {
        assert_eq!(all_shown(&wb, "B1 B2 C1"), "1 2 12");
        assert_eq!(arrays(&wb), ["B1:B2"]);
    }
    for wb in applied(&bytes, &[num("A1", 9.)], false) {
        assert_eq!(all_shown(&wb, "B1 B2 C1"), "  ");
        assert!(wb.full_calc_on_load());
    }
}

/// The formulas as typed and as Excel stores them, and whether they can spill.
const NEW: [(&str, &str, bool); 5] = [
    ("SEQUENCE(3)", "_xlfn.SEQUENCE(3)", true),
    (
        "XLOOKUP(2,D1:D3,E1:E3)",
        "_xlfn.XLOOKUP(2,D1:D3,E1:E3)",
        false,
    ),
    ("LET(x,2,x*3)", "_xlfn.LET(_xlpm.x,2,_xlpm.x*3)", true),
    (
        "FILTER(D1:D3,D1:D3>1)",
        "_xlfn._xlws.FILTER(D1:D3,D1:D3>1)",
        true,
    ),
    ("D1+E1", "D1+E1", false),
];

/// `metadata.xml` renamed to `other.xml`, with a record of another kind before the new one.
fn other_metadata() -> Vec<u8> {
    let cells = [
        ("D1", "1"),
        ("D2", "2"),
        ("D3", "3"),
        ("E1", "4"),
        ("E2", "5"),
        ("E3", "6"),
    ];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            ..Sheet::default()
        }],
        "",
    );
    let source = OpcPackage::from_bytes(bytes, OpcConfig::default()).unwrap();
    let mut patch = bitefoundry_opc::PackagePatch::default();
    patch.remove("xl/metadata.xml");
    patch.add("xl/other.xml", r#"<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><metadataTypes count="1"><metadataType name="OTHER" minSupportedVersion="120000"/></metadataTypes><cellMetadata count="1"><bk><rc t="1" v="9"/></bk></cellMetadata></metadata>"#);
    for (path, from, to) in [
        ("xl/_rels/workbook.xml.rels", "metadata.xml", "other.xml"),
        ("[Content_Types].xml", "/xl/metadata.xml", "/xl/other.xml"),
    ] {
        let xml = source.read_part_xml_utf8(path).unwrap();
        patch.replace(path, xml.replace(from, to));
    }
    source.save_patched_to_bytes(&patch).unwrap()
}

#[test]
fn new_formulas_are_stored_the_way_excel_does() {
    let bytes = other_metadata();
    for (typed, stored, array) in NEW {
        for defer in modes() {
            for edit in [fx("A1", typed), range("A1", &format!("={typed}"), true)] {
                for wb in applied(&bytes, &[edit, num("F9", 1.)], defer) {
                    let out = wb.to_zip_bytes().unwrap();
                    let sheet = part(&out, "xl/worksheets/sheet1.xml");
                    let stored = if CALC { stored } else { typed };
                    assert_eq!(formula(&wb, "A1"), stored);
                    if !CALC {
                        continue;
                    }
                    assert_eq!(sheet.contains(r#"cm="2""#), array, "{typed} {defer}");
                    if array && defer {
                        assert!(sheet.contains(r#"t="array" ref="A1""#), "{sheet}");
                    }
                    let meta = part(&out, "xl/other.xml");
                    assert_eq!(meta.contains("XLDAPR"), array);
                    assert!(meta.contains(r#"<bk><rc t="1" v="9"/></bk>"#));
                    // what was typed gives the same values once it is calculated
                    #[cfg(feature = "calc")]
                    {
                        let mut wb = wb;
                        let mut session = crate::calc::CalcSession::open(&wb).unwrap();
                        let diff = session.recalculate_all(&wb).unwrap();
                        wb.apply_in_memory_recalc(&diff, EditOptions::default())
                            .unwrap();
                        let values = ["1 2 3", "5  ", "6  ", "2 3 ", "5  "];
                        let i = NEW.iter().position(|n| n.0 == typed).unwrap();
                        assert_eq!(all_shown(&wb, "A1 A2 A3"), values[i]);
                        assert!(!wb.full_calc_on_load());
                    }
                }
            }
        }
    }
}

#[cfg(feature = "calc")]
#[test]
fn only_typed_formulas_are_rewritten() {
    // a stored formula in an unusual form, a spill the batch ends, and a structural edit
    let cells = [
        ("A1", "= 1 +  D1|5"),
        ("B1", "{B1:B3}=SEQUENCE(3,1,D1)|4"),
        ("B2", "5"),
        ("B3", "6"),
        ("D1", "4"),
    ];
    let bytes = book(
        &[
            Sheet {
                cells: &cells,
                ..Sheet::default()
            },
            Sheet::default(),
        ],
        "",
    );
    let insert = XlsxEdit::Rows(AxisEdit::Insert {
        sheet_id: 1,
        at: 1,
        count: 1,
    });
    let typed = fx("G1", "SEQUENCE(2)");
    for (edits, row) in [
        (vec![typed.clone(), num("B2", 7.), num("D1", 1.)], 1),
        (vec![typed, num("B2", 7.), insert], 2),
    ] {
        for wb in applied(&bytes, &edits, true) {
            assert_eq!(formula(&wb, &format!("G{row}")), "_xlfn.SEQUENCE(2)");
            assert_eq!(formula(&wb, &format!("A{row}")), format!(" 1 +  D{row}"));
            assert_eq!(
                formula(&wb, &format!("B{row}")),
                format!("SEQUENCE(3,1,D{row})")
            );
        }
    }
    // a reference across sheets stays as typed inside a function that needs its prefix
    let typed = [
        fx("G1", "=VSTACK('Sheet1:Sheet2'!A1:A2)"),
        fx("H1", "SUM(Sheet1:Sheet2!A1)"),
    ];
    for defer in modes() {
        for wb in applied(&bytes, &typed, defer) {
            assert_eq!(formula(&wb, "G1"), "_xlfn.VSTACK('Sheet1:Sheet2'!A1:A2)");
            assert_eq!(formula(&wb, "H1"), "SUM(Sheet1:Sheet2!A1)");
            assert!(wb.full_calc_on_load());
            let sheet = part(&wb.to_zip_bytes().unwrap(), "xl/worksheets/sheet1.xml");
            assert!(sheet.contains(r#"t="array" ref="G1""#), "{sheet}");
        }
    }
}

/// One written cell through every way to save: batches in each mode and, with an engine,
/// single-cell saves.
fn everywhere(bytes: &[u8], sheet: u32, a1: &str, value: EditValue) -> Vec<XlsxWorkbook> {
    use std::sync::atomic::{AtomicU32, Ordering};
    static NEXT: AtomicU32 = AtomicU32::new(0);
    let edit = [set_on(sheet, a1, value.clone())];
    let mut out: Vec<_> = (modes().into_iter())
        .flat_map(|defer| applied(bytes, &edit, defer))
        .collect();
    if CALC {
        let (wb, name) = (open(bytes), format!("Sheet{sheet}"));
        let n = NEXT.fetch_add(1, Ordering::Relaxed);
        let file = format!("bitefoundry-every-{}-{n}.xlsx", std::process::id());
        let path = std::env::temp_dir().join(file);
        wb.set_cell_save(&path, &name, at(a1), value.clone())
            .unwrap();
        let saved = std::fs::read(&path).unwrap();
        std::fs::remove_file(path).unwrap();
        for bytes in [wb.set_cell_bytes(&name, at(a1), value).unwrap().0, saved] {
            assert_valid(&bytes);
            out.push(open(&bytes));
        }
    }
    out
}

fn on_three(first: &[(&str, &str)]) -> Vec<u8> {
    let sheet = |cells| Sheet {
        cells,
        ..Sheet::default()
    };
    let others = [[("A1", "2")], [("A1", "3")]];
    book(&[sheet(first), sheet(&others[0]), sheet(&others[1])], "")
}

#[test]
fn a_value_written_into_a_spilled_span_survives_later_edits() {
    let bytes = on_three(&[
        ("A1", "1"),
        ("B1", "{B1:B3}=_xlfn.VSTACK(Sheet1:Sheet3!A1)|1"),
        ("B2", "2"),
        ("B3", "3"),
        ("C1", "=SUM(B1:B3)|6"),
    ]);
    let written = |wb: &XlsxWorkbook| {
        assert_eq!(all_shown(wb, "B1 B2 B3 C1"), " 9  ");
        assert_eq!(arrays(wb), ["B1"]);
        assert_eq!(formula(wb, "B1"), "_xlfn.VSTACK(Sheet1:Sheet3!A1)");
        assert!(wb.full_calc_on_load());
    };
    let mut saved = everywhere(&bytes, 1, "B2", EditValue::Number(9.));
    let (dir, wb) = (std::env::temp_dir(), open(&bytes));
    let path = dir.join(format!("bitefoundry-follower-{}.xlsx", std::process::id()));
    let edit = [num("B2", 9.)];
    wb.apply_edits_save(&path, &edit, EditOptions::default())
        .unwrap();
    saved.push(open(&std::fs::read(&path).unwrap()));
    std::fs::remove_file(path).unwrap();
    for wb in saved {
        written(&wb);
        let next = wb.to_zip_bytes().unwrap();
        for wb in everywhere(&next, 1, "A1", EditValue::Number(11.)) {
            written(&wb);
        }
    }
    for defer in modes() {
        for wb in applied(&bytes, &[fx("B2", "4+5")], defer) {
            assert_eq!(formula(&wb, "B2"), "4+5");
            assert_eq!(
                (arrays(&wb), shown(&wb, "B3")),
                (vec!["B1".into()], "".into())
            );
            assert!(wb.full_calc_on_load());
        }
        // an emptied follower is no obstacle, so the array keeps its range
        for wb in applied(&bytes, &[clear("B2", ClearKind::Contents)], defer) {
            let values = if defer { "1  3 6" } else { "1 2 3 6" };
            assert_eq!(all_shown(&wb, "B1 B2 B3 C1"), values);
            assert_eq!(arrays(&wb), ["B1:B3"]);
        }
    }
    #[cfg(feature = "calc")]
    {
        let mut wb = open(&bytes);
        let mut session = crate::calc::CalcSession::open(&wb).unwrap();
        for edit in [num("B2", 9.), num("A1", 11.), num("D1", 1.)] {
            let edits = [edit];
            let diff = session.apply_edits_and_evaluate(&wb, &edits).unwrap();
            wb.apply_in_memory(&edits, &diff, EditOptions::default())
                .unwrap();
            written(&wb);
            assert_eq!(session.spill_owners()[&(1, at("B1"))], area("B1"));
        }
    }
}

#[test]
fn computed_references_read_a_cleared_span() {
    for f in ["INDIRECT(\"B1\")+1", "offset(A1,0,1)+1", "Next"] {
        let name = "<definedName name=\"Next\">OFFSET(Sheet1!$A$1,0,1)+1</definedName>";
        let c1 = format!("={f}|7");
        let first = [
            ("A1", "1"),
            ("B1", "=SUM(Sheet1:Sheet3!A1)|6"),
            ("C1", c1.as_str()),
            ("D1", "=C1*2|14"),
            ("E1", "4"),
            ("F1", "=OFFSET(E1,0,0)*2|8"),
            ("G1", "=F1+1|9"),
        ];
        let sheet = |cells| Sheet {
            cells,
            ..Sheet::default()
        };
        let others = [[("A1", "2")], [("A1", "3")]];
        let bytes = book(&[sheet(&first), sheet(&others[0]), sheet(&others[1])], name);
        for wb in everywhere(&bytes, 2, "A1", EditValue::Number(9.)) {
            assert_eq!(all_shown(&wb, "B1 C1 D1"), "  ", "{f}");
            assert!(wb.full_calc_on_load());
        }
        if CALC {
            for wb in applied(&bytes, &[num("E1", 5.)], false) {
                assert_eq!(all_shown(&wb, "B1 C1 D1 F1 G1"), "6 7 14 10 11", "{f}");
                assert!(!wb.full_calc_on_load());
            }
        }
    }
}

#[test]
fn a_precedent_of_a_spanned_cell_reaches_the_span() {
    let sheet = |cells| Sheet {
        cells,
        ..Sheet::default()
    };
    let first = [
        ("A1", "1"),
        ("B1", "=SUM(Sheet1:Sheet3!A1)|6"),
        ("C1", "=B1+1|7"),
    ];
    let second = [("A1", "=IF(D1>0,2,0)|2"), ("D1", "1"), ("E1", "1")];
    let bytes = book(&[sheet(&first), sheet(&second), sheet(&[("A1", "3")])], "");
    // the result of Sheet2!A1 stays 2, which a deferred save cannot know
    for wb in everywhere(&bytes, 2, "D1", EditValue::Number(9.)) {
        assert_eq!(all_shown(&wb, "B1 C1"), " ");
        assert!(wb.full_calc_on_load());
    }
    for wb in everywhere(&bytes, 2, "E1", EditValue::Number(9.)) {
        assert_eq!(all_shown(&wb, "B1 C1"), "6 7");
    }
}

#[test]
fn a_function_the_engine_lacks_can_read_a_span() {
    let bytes = on_three(&[
        ("A1", "1"),
        ("B1", "=SUM(Sheet1:Sheet3!A1)|6"),
        ("C1", "=B1+_xlfn.SHEETS(B1)|7"),
        ("D1", "=IFERROR(C1,0)|7"),
        ("E1", "=IFERROR(B1+_xlfn.SHEETS(B1),0)|7"),
        ("F1", "=B1+_xlfn.SHEETS(B1)+G1|8"),
        ("G1", "1"),
        ("H1", "=G1+B1|7"),
    ]);
    let cells = "B1 C1 D1 E1 F1 H1";
    let run = |sheet, a1, values: &str, deferred: &str| {
        let edit = [set_on(sheet, a1, EditValue::Number(3.))];
        for defer in modes() {
            for wb in applied(&bytes, &edit, defer) {
                let values = if defer { deferred } else { values };
                assert_eq!(all_shown(&wb, cells), values, "{a1} {defer}");
                assert_eq!(wb.full_calc_on_load(), defer || a1 != "J1");
                assert_eq!(formula(&wb, "C1"), "B1+_xlfn.SHEETS(B1)");
            }
        }
        if CALC {
            let name = format!("Sheet{sheet}");
            let value = EditValue::Number(3.);
            let out = open(&bytes).set_cell_bytes(&name, at(a1), value).unwrap().0;
            assert_eq!(all_shown(&open(&out), cells), values, "{a1}");
        }
    };
    run(1, "J1", "6 7 7 7 8 7", "6 7 7 7 8 7");
    run(2, "A1", "     ", "     ");
    run(1, "G1", "6 7 7 7  9", "6 7 7 7  ");
    #[cfg(feature = "calc")]
    {
        let mut wb = open(&bytes);
        let mut session = crate::calc::CalcSession::open(&wb).unwrap();
        let diff = session.recalculate_all(&wb).unwrap();
        assert!(!diff.updates.iter().any(|u| u.coord == at("C1")));
        for (edit, shown) in [
            (set_on(2, "A1", EditValue::Number(3.)), "     "),
            (num("J1", 1.), "     "),
            (fx("K1", "B1+SHEETS(B1)"), "     "),
        ] {
            let edits = [edit];
            let diff = session.apply_edits_and_evaluate(&wb, &edits).unwrap();
            wb.apply_in_memory(&edits, &diff, EditOptions::default())
                .unwrap();
            assert_eq!(all_shown(&wb, cells), shown);
        }
        assert_eq!(formula(&wb, "K1"), "B1+_xlfn.SHEETS(B1)");
        assert!(wb.full_calc_on_load());
    }
}

#[cfg(feature = "calc")]
#[test]
fn a_formula_typed_again_is_stored_the_way_excel_does() {
    let cells = [("A1", "=SEQUENCE(3)"), ("D1", "=SEQUENCE(2)")];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            ..Sheet::default()
        }],
        "",
    );
    for edit in [fx("A1", "SEQUENCE(3)"), range("A1", "=SEQUENCE(3)", true)] {
        for defer in modes() {
            for wb in applied(&bytes, std::slice::from_ref(&edit), defer) {
                assert_eq!(formula(&wb, "A1"), "_xlfn.SEQUENCE(3)", "{defer}");
                let sheet = part(&wb.to_zip_bytes().unwrap(), "xl/worksheets/sheet1.xml");
                let range = if defer { "A1" } else { "A1:A3" };
                let cell = format!(r#"cm="1"><f t="array" ref="{range}">_xlfn.SEQUENCE(3)</f>"#);
                assert!(sheet.contains(&cell), "{sheet}");
                // nobody typed this one
                assert_eq!(formula(&wb, "D1"), "SEQUENCE(2)");
            }
        }
    }
}

#[cfg(feature = "calc")]
#[test]
fn text_in_a_formula_is_never_taken_for_a_kept_reference() {
    let bytes = spanned();
    for (typed, stored) in [
        (
            r#"IF(SUM(Sheet1:Sheet3!A1)>0,"_kept0_","")"#,
            r#"IF(SUM(Sheet1:Sheet3!A1)>0,"_kept0_","")"#,
        ),
        (
            r#"VSTACK(Sheet1:Sheet3!A1,"_KEPT_0_","_kept__1_",Sheet2:Sheet3!A1)"#,
            r#"_xlfn.VSTACK(Sheet1:Sheet3!A1,"_KEPT_0_","_kept__1_",Sheet2:Sheet3!A1)"#,
        ),
    ] {
        for defer in modes() {
            for wb in applied(&bytes, &[fx("H1", typed)], defer) {
                assert_eq!(formula(&wb, "H1"), stored);
            }
        }
    }
}

/// Rows 1 and 2 with a header, `B2` over three sheets and `C2` that reads it through `f`.
fn keyed(f: &str) -> Vec<u8> {
    let c2 = format!("={f}|7");
    let first = Sheet {
        cells: &[
            ("A1", "'a"),
            ("B1", "'b"),
            ("C1", "'c"),
            ("A2", "1"),
            ("B2", "=SUM(Sheet1:Sheet3!A2)|6"),
            ("C2", &c2),
            ("E2", "'B2"),
        ],
        tail: r#"<autoFilter ref="A1:C2"/>"#,
        ..Sheet::default()
    };
    let sheet = |cells| Sheet {
        cells,
        ..Sheet::default()
    };
    let others = [[("A2", "2")], [("A2", "3")]];
    book(&[first, sheet(&others[0]), sheet(&others[1])], "")
}

#[test]
fn a_key_that_finds_a_stale_span_by_address_is_refused() {
    let literal = [
        r#"INDIRECT("B2")+1"#,
        r#"indirect("Sheet1!$B$2", TRUE)+1"#,
        "OFFSET(A2,0,1)+1",
        "OFFSET(OFFSET(A2,0,2),,-1)+1",
        "SUM(OFFSET(A1,1,0,1,2))",
    ];
    let stale = set_on(2, "A2", EditValue::Number(9.));
    for f in literal
        .iter()
        .chain(&["INDIRECT(E2)+1", "OFFSET(A2,0,A2)+1"])
    {
        let bytes = keyed(f);
        for defer in modes() {
            for key in [filter(1, 2, "7"), sort_on(1, "A1:C2", 2, false, true)] {
                let (edit, _, why) = refused(&bytes, &[stale.clone(), key], defer);
                assert_eq!(edit, 1, "{f}");
                assert!(why.contains("the sort or filter reads"), "{f}: {why}");
            }
        }
    }
    for f in literal {
        for defer in modes() {
            // the result of a cell nothing here reads is not needed
            let edits = [set_on(2, "J9", EditValue::Number(9.)), filter(1, 2, "7")];
            for wb in applied(&keyed(f), &edits, defer) {
                assert_eq!((hidden(&wb, 1), shown(&wb, "C2")), (vec![], "7".into()));
            }
        }
    }
}

#[test]
fn a_computed_precedent_of_a_spanned_cell_reaches_the_span() {
    let first = [
        ("A2", "1"),
        ("B2", "=SUM(Sheet1:Sheet3!A2)|6"),
        ("C2", "=B2+1|7"),
    ];
    for f in [r#"INDIRECT("D2")"#, "OFFSET(A2,0,3)", "INDIRECT(E2)"] {
        let a2 = format!("={f}|2");
        let second = [("A2", a2.as_str()), ("D2", "2"), ("E2", "'D2")];
        let sheet = |cells| Sheet {
            cells,
            ..Sheet::default()
        };
        let bytes = book(&[sheet(&first), sheet(&second), sheet(&[("A2", "3")])], "");
        for wb in everywhere(&bytes, 2, "D2", EditValue::Number(9.)) {
            assert_eq!(all_shown(&wb, "B2 C2"), " ", "{f}");
            assert_ne!(shown(&wb, "Sheet2!A2"), "2");
            assert!(wb.full_calc_on_load());
        }
        if f != "INDIRECT(E2)" {
            for wb in everywhere(&bytes, 2, "J1", EditValue::Number(9.)) {
                assert_eq!(all_shown(&wb, "B2 C2 Sheet2!A2"), "6 7 2", "{f}");
            }
        }
    }
}

#[test]
fn a_literal_address_keeps_a_span_from_unrelated_edits() {
    let name = r#"<definedName name="Price">Sheet1!$H$1</definedName>"#;
    for f in [
        "OFFSET(D1,0,0)",
        r#"INDIRECT("D1")"#,
        "OFFSET(E2,-1,-1)",
        "OFFSET(D1 ,0,0)",
        "OFFSET( E2 , -1 , -1 )",
        r#"INDIRECT( "D1" )"#,
        "Price+OFFSET(D1,0,0)",
        "OFFSET(D1,0,0)+Price",
    ] {
        let b1 = format!("=SUM(Sheet1:Sheet3!A1)+{f}|10");
        let first = [
            ("A1", "1"),
            ("B1", &b1),
            ("C1", "=B1+1|11"),
            ("D1", "4"),
            ("E2", "5"),
            ("F1", "5"),
            ("G1", "=SUM(Sheet1:Sheet3!F1)|5"),
        ];
        let sheet = |cells| Sheet {
            cells,
            ..Sheet::default()
        };
        let sheets = [sheet(&first), sheet(&[("A1", "2")]), sheet(&[("A1", "3")])];
        let bytes = book(&sheets, name);
        for (sheet, a1, values) in [
            (1, "J1", "10 11 5"),
            (1, "E2", "10 11 5"),
            (2, "F1", "10 11 "),
            (1, "D1", "  5"),
            (3, "A1", "  5"),
        ] {
            for wb in everywhere(&bytes, sheet, a1, EditValue::Number(9.)) {
                assert_eq!(all_shown(&wb, "B1 C1 G1"), values, "{f} {a1}");
            }
        }
    }
    // what lies between the ends is read as well, and a new title can give an address its sheet
    for f in ["SUM(D1:OFFSET(D1,2,0))", "SUM(OFFSET(C2#,-1,1))", "Step"] {
        // in B1 the name starts from B1
        let name = r#"<definedName name="Step">OFFSET(Sheet1!A1,1,2)</definedName>"#;
        let bytes = spanned_with(&format!("=SUM(Sheet1:Sheet3!A1)+{f}|10"), name);
        for wb in everywhere(&bytes, 1, "D2", EditValue::Number(9.)) {
            assert_eq!(shown(&wb, "B1"), "", "{f}");
        }
    }
    let bytes = spanned_with(
        r#"=SUM(Sheet1:Sheet3!A1)+IFERROR(INDIRECT("New!A1"),0)|6"#,
        "",
    );
    let rename = XlsxEdit::Sheet(SheetEdit::Rename {
        sheet_id: 4,
        new_name: "New".into(),
    });
    for defer in modes() {
        for wb in applied(&bytes, std::slice::from_ref(&rename), defer) {
            assert_eq!(all_shown(&wb, "B1 C1"), " ");
        }
    }
}

#[test]
fn a_literal_address_follows_the_title_of_its_sheet() {
    let rename = |sheet_id, name: &str| {
        XlsxEdit::Sheet(SheetEdit::Rename {
            sheet_id,
            new_name: name.into(),
        })
    };
    let bytes = |f: &str| {
        let b2 = format!("=SUM(Sheet1:Sheet3!A2)+IFERROR({f},0)|6");
        let first = [
            ("C1", "'c"),
            ("A2", "1"),
            ("B2", b2.as_str()),
            ("C2", "=B2+1|7"),
            ("E2", "'Gone!A2"),
        ];
        let sheet = |cells, tail| Sheet {
            cells,
            tail,
            ..Sheet::default()
        };
        let others = [[("A2", "2")], [("A2", "3")], [("A2", "9")], [("A2", "8")]];
        let mut sheets = vec![sheet(&first, r#"<autoFilter ref="A1:C2"/>"#)];
        sheets.extend(others.iter().map(|c| sheet(c, "")));
        let name = r#"<definedName name="Far">INDIRECT("'O''Brien'!A2")</definedName>"#;
        book(&sheets, name)
    };
    let brien = || vec![rename(4, "O'Brien")];
    let swap = || vec![rename(4, "Tmp"), rename(5, "Sheet4"), rename(4, "Sheet5")];
    let own = r#"INDIRECT("A3")"#;
    let quoted = r#"INDIRECT("'O''Brien'!A2")"#;
    for (f, edits, kept) in [
        (quoted, brien(), false),
        (r#"indirect( "'o''brien'!R2C1", FALSE )"#, brien(), false),
        ("Far", brien(), false),
        (r#"INDIRECT("Sheet4!A2")"#, swap(), false),
        (r#"INDIRECT("sheet5!$A$2:$A$3")"#, swap(), false),
        (r#"INDIRECT("Sheet4!A2")"#, brien(), false),
        // only evaluation shows the sheet
        ("INDIRECT(E2)", brien(), false),
        (r#"INDIRECT("O'Bri"&"en!A2")"#, brien(), false),
        // a title is never looked for inside other text
        (own, vec![rename(4, "A")], true),
        (quoted, vec![rename(4, "A")], true),
        (quoted, vec![rename(4, "Brien")], true),
        (r#"INDIRECT("Sheet40!A2")"#, brien(), true),
        (r#"INDIRECT("Sheet4!A2")"#, vec![rename(5, "Last")], true),
        (r#"INDIRECT("Sheet4!A2")"#, vec![rename(4, "SHEET4")], true),
    ] {
        let bytes = bytes(f);
        if f == quoted {
            for wb in everywhere(&bytes, 1, "J9", EditValue::Number(9.)) {
                assert_eq!(all_shown(&wb, "B2 C2"), "6 7");
            }
        }
        for defer in modes() {
            for wb in applied(&bytes, &edits, defer) {
                let values = if kept { "6 7" } else { " " };
                assert_eq!(all_shown(&wb, "B2 C2"), values, "{f} {edits:?}");
                assert!(kept || wb.full_calc_on_load(), "{f} {edits:?}");
            }
            let mut edits = edits.clone();
            edits.push(filter(1, 2, "7"));
            if kept {
                for wb in applied(&bytes, &edits, defer) {
                    assert!(hidden(&wb, 1).is_empty(), "{f} {edits:?}");
                }
            } else {
                let (edit, _, why) = refused(&bytes, &edits, defer);
                assert_eq!(edit, edits.len() - 1, "{f}");
                assert!(why.contains("the sort or filter reads"), "{f}: {why}");
            }
        }
    }
}

#[test]
fn a_deferred_batch_rewrites_only_the_formulas_it_was_given() {
    let kept = [("B1", "=SEQUENCE(2)"), ("D1", r#"=T("OK")|~OK"#)];
    let cells = [("A1", "1"), ("A2", "2"), kept[0], kept[1]];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            ..Sheet::default()
        }],
        "",
    );
    let sort = || sort_on(1, "A1:D2", 0, false, false);
    let to = |src: &str, dst: &str| XlsxEdit::MoveRange {
        src_sheet_id: 1,
        src_range: area(src),
        dst_sheet_id: 1,
        dst_origin: at(dst),
    };
    let copy = XlsxEdit::Sheet(SheetEdit::Duplicate {
        source_sheet_id: 1,
        new_name: "Copy".into(),
        sheet_id: None,
    });
    let typed = || fx("J1", "SEQUENCE(3)");
    for (edits, sheets, a1) in [
        (vec![sort(), typed()], 1, "J1"),
        (vec![typed(), to("J1:J2", "K3"), sort(), copy], 2, "K3"),
    ] {
        for wb in applied(&bytes, &edits, true) {
            let out = wb.to_zip_bytes().unwrap();
            for n in 1..=sheets {
                let xml = part(&out, &format!("xl/worksheets/sheet{n}.xml"));
                // a new sheet waits for its results
                for (a1, content) in &kept[..3 - n] {
                    assert!(xml.contains(&cell_xml(a1, content)), "{n}: {xml}");
                }
                let name = ["Sheet1", "Copy"][n - 1];
                let stored = if CALC {
                    "_xlfn.SEQUENCE(3)"
                } else {
                    "SEQUENCE(3)"
                };
                assert_eq!(formula(&wb, &format!("{name}!{a1}")), stored);
            }
        }
    }
}
