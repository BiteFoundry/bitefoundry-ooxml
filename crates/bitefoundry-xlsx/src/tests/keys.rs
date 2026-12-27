//! Sorts and filters that read formula results.
use super::*;

const POSITIVE: &str = r#"<dataValidations count="1"><dataValidation type="whole" operator="greaterThan" sqref="REF"><formula1>0</formula1></dataValidation></dataValidations>"#;

#[test]
fn a_sort_moves_the_input_to_where_it_is_validated() {
    for defer in [false, true] {
        let bytes = book(
            &[Sheet {
                tail: &POSITIVE.replace("REF", "A2:A3"),
                ..Sheet::default()
            }],
            "",
        );
        let edits = [
            range("A1", "1;-1;2", false),
            sort_on(1, "A1:A3", 0, false, false),
        ];
        assert_eq!(
            all_shown(&open(&save(&bytes, &edits, defer)), "A1 A2 A3"),
            "-1 1 2"
        );
        // planning the sort sees the input, though it is not valid where it was typed
        let wb = open(&bytes);
        assert!(wb
            .requires_sequential_stage(&edits, EditOptions::default())
            .unwrap());
        assert!(!wb
            .requires_sequential_stage(&edits[..1], EditOptions::default())
            .unwrap());
        let view = wb
            .staged_view(&edits[..1], defer, EditOptions::default())
            .unwrap();
        assert_eq!(all_shown(&view, "A1 A2 A3"), "1 -1 2");

        let bytes = book(
            &[Sheet {
                tail: &POSITIVE.replace("REF", "A1:A2"),
                ..Sheet::default()
            }],
            "",
        );
        for (descending, cell) in [(true, "A2"), (false, "A1")] {
            let edits = [
                range("A1", "1;-1", false),
                sort_on(1, "A1:A2", 0, descending, false),
            ];
            let (index, at, _) = refused(&bytes, &edits, defer);
            assert_eq!((index, at.as_str()), (0, cell));
        }
    }
}

#[test]
fn dependents_follow_a_sort_that_reads_formulas() {
    // C1 = A2 * 10
    let bytes = book(
        &[Sheet {
            cells: &[("C1", "=A2*10|0")],
            ..Sheet::default()
        }],
        "",
    );
    let edits = [
        range("A1", "Price;2;1", false),
        sort_on(1, "A1:A3", 0, false, true),
    ];
    let wb = open(&save(&bytes, &edits, !CALC));
    assert_eq!(all_shown(&wb, "A1 A2 A3"), "Price 1 2");
    assert_eq!(shown(&wb, "C1"), if CALC { "10" } else { "" });

    // rows keep the reason they are hidden, and a finished calculation leaves nothing pending
    let filtered = r#"<autoFilter ref="A1:B3"><filterColumn colId="1"><filters><filter val="12"/></filters></filterColumn></autoFilter>"#;
    let cells = [
        ("A1", "'n"),
        ("B1", "'r"),
        ("A2", "1"),
        ("A3", "2"),
        ("B2", "=A2*10+ROW()|12"),
        ("B3", "=A3*10+ROW()|23"),
        ("A5", "9"),
    ];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            tail: filtered,
            hidden: &[3, 5],
            ..Sheet::default()
        }],
        "",
    );
    let edits = [
        range("A2", "2;1", false),
        sort_on(1, "A1:B3", 0, false, true),
    ];
    if CALC {
        let wb = open(&save(&bytes, &edits, false));
        assert_eq!(all_shown(&wb, "A2 A3 B2 B3"), "1 2 12 23");
        assert_eq!(
            (hidden(&wb, 1), wb.full_calc_on_load()),
            (vec![3, 5], false)
        );
    }
    assert_eq!(refused(&bytes, &edits, true).0, 1);
}

#[test]
fn a_missing_result_is_computed_or_refused() {
    let cells = [
        ("A1", "'n"),
        ("B1", "'r"),
        ("A2", "2"),
        ("A3", "1"),
        ("B2", "=A2*10"),
        ("B3", "=A3*10"),
    ];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            tail: r#"<autoFilter ref="A1:B3"/>"#,
            ..Sheet::default()
        }],
        "",
    );
    let (index, _, message) = refused(&bytes, &[filter(1, 1, "20")], true);
    assert_eq!(index, 0);
    assert!(
        message.contains("Sheet1!B2") && !message.contains("A2*10"),
        "{message}"
    );
    if CALC {
        let wb = open(&save(&bytes, &[filter(1, 1, "20")], false));
        assert_eq!((shown(&wb, "B2").as_str(), hidden(&wb, 1)), ("20", vec![3]));
    }
}

#[test]
fn every_kind_of_spilling_formula_feeds_the_filter() {
    let filter_12 = filter(1, 1, "12");
    let base = [
        ("A1", "'a"),
        ("B1", "'b"),
        ("B4", "15"),
        ("D2", "11"),
        ("E2", "12"),
        ("D3", "13"),
        ("E3", "14"),
    ];
    let tail = r#"<autoFilter ref="A1:B4"/>"#;
    for f in [
        "SEQUENCE(2,2,11)",
        "SEQUENCE(2,2,D2)",
        "D2:E3",
        "D2:E3+0",
        "{11,12;13,14}",
    ] {
        // stored by an older deferred save without its array range
        let stored = format!("={f}");
        let mut cells = base.to_vec();
        cells.push(("A2", &stored));
        let reopened = book(
            &[Sheet {
                cells: &cells,
                tail,
                ..Sheet::default()
            }],
            "",
        );
        let fresh = book(
            &[Sheet {
                cells: &base,
                tail,
                ..Sheet::default()
            }],
            "",
        );
        assert_eq!(
            refused(&reopened, std::slice::from_ref(&filter_12), true).0,
            0,
            "{f}"
        );
        let batch = [fx("A2", f), filter_12.clone()];
        assert_eq!(refused(&fresh, &batch, true).0, 1, "{f}");
        if CALC {
            for bytes in [
                save(&reopened, std::slice::from_ref(&filter_12), false),
                save(&fresh, &batch, false),
            ] {
                let wb = open(&bytes);
                assert_eq!(all_shown(&wb, "A2 B2 A3 B3"), "11 12 13 14", "{f}");
                assert_eq!(hidden(&wb, 1), [3, 4], "{f}");
            }
        }
    }
}

#[test]
fn arrays_that_grow_past_their_stored_range() {
    let grow = [
        ("A1", "'a"),
        ("B1", "'b"),
        ("C1", "'c"),
        ("D2", "2"),
        ("C3", "15"),
        ("A2", "{A2:B2}=SEQUENCE(1,$D$2,11)|11"),
        ("B2", "12"),
    ];
    let bytes = book(
        &[Sheet {
            cells: &grow,
            ..Sheet::default()
        }],
        "",
    );
    let sort = sort_on(1, "C1:C3", 0, false, true);
    let deferred = save(&bytes, &[num("D2", 3.)], true);
    assert_eq!(refused(&bytes, &[num("D2", 3.), sort.clone()], true).0, 1);
    assert_eq!(refused(&deferred, std::slice::from_ref(&sort), true).0, 0);
    if CALC {
        for out in [
            save(&bytes, &[num("D2", 3.), sort.clone()], false),
            save(&deferred, &[sort], false),
        ] {
            assert_eq!(all_shown(&open(&out), "C2 C3"), "13 15");
        }
    }

    let tail = r#"<autoFilter ref="A1:C4"/>"#;
    let cells = [
        ("A1", "'a"),
        ("B1", "'b"),
        ("C1", "'c"),
        ("D2", "1"),
        ("B4", "15"),
        ("A2", "{A2:A3}=SEQUENCE(2,D2,11)|11"),
        ("A3", "12"),
    ];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            tail,
            ..Sheet::default()
        }],
        "",
    );
    let edits = [num("D2", 2.), filter(1, 1, "12")];
    assert_eq!(refused(&bytes, &edits, true).0, 1);
    if CALC {
        assert_eq!(hidden(&open(&save(&bytes, &edits, false)), 1), [3, 4]);
    }

    // whether the array reaches column C depends on another formula
    let cells = [
        ("A1", "'a"),
        ("B1", "'b"),
        ("C1", "'c"),
        ("D2", "=E2+1"),
        ("E2", "1"),
        ("C4", "15"),
        ("A2", "=SEQUENCE(2,D2,11)"),
    ];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            tail,
            ..Sheet::default()
        }],
        "",
    );
    let by_c = |values: &str| {
        XlsxEdit::Filter(FilterEdit::SetColumn {
            sheet_id: 1,
            owner: FilterOwner::Worksheet,
            col_offset: 2,
            rule: FilterColumnRule::Values {
                values: vec![values.into()],
                include_blank: true,
            },
        })
    };
    assert_eq!(refused(&bytes, &[by_c("13")], true).0, 0);
    if CALC {
        assert_eq!(hidden(&open(&save(&bytes, &[by_c("13")], false)), 1), [4]);
        let wider = [num("E2", 2.), by_c("13")];
        assert_eq!(hidden(&open(&save(&bytes, &wider, false)), 1), [3, 4]);
    }
}

#[test]
fn keys_that_read_a_new_spill_on_another_sheet() {
    let names = "<definedName name=\"Price\">Sheet1!$C$2</definedName>";
    for f in ["Sheet1!$C$2+1", "Price+1"] {
        let key = format!("={f}|1");
        let second = [("B1", "'k"), ("B2", key.as_str()), ("B3", "10")];
        let sheets = |first: &[(&str, &str)]| {
            let tail = r#"<autoFilter ref="A1:C3"/>"#;
            let sheet2 = Sheet {
                cells: &second,
                tail: r#"<autoFilter ref="B1:B3"/>"#,
                ..Sheet::default()
            };
            book(
                &[
                    Sheet {
                        cells: first,
                        tail,
                        ..Sheet::default()
                    },
                    sheet2,
                ],
                names,
            )
        };
        let head = [("A1", "'a"), ("B1", "'b"), ("C1", "'c"), ("C3", "15")];
        let stored = [
            ("A2", "{A2:B2}=SEQUENCE(1,$D$2,11)|11"),
            ("B2", "12"),
            ("D2", "2"),
        ];
        let fresh = sheets(&[&head[..], &stored].concat());
        // an older deferred save left the previous result of B2 behind
        let old = sheets(&[&head[..], &[("A2", "=SEQUENCE(1,$D$2,11)"), ("D2", "3")]].concat());
        let (sort, by_14) = (sort_on(2, "B1:B3", 0, false, true), filter(2, 0, "14"));
        for key in [&sort, &by_14] {
            assert_eq!(refused(&old, std::slice::from_ref(key), true).0, 0, "{f}");
            assert_eq!(
                refused(&fresh, &[num("D2", 3.), key.clone()], true).0,
                1,
                "{f}"
            );
        }
        let first = filter(1, 2, "13");
        assert_eq!(refused(&old, std::slice::from_ref(&first), true).0, 0);
        if !CALC {
            continue;
        }
        for (bytes, set) in [(&old, None), (&fresh, Some(num("D2", 3.)))] {
            let edits =
                |key: &XlsxEdit| [set.clone().as_slice(), std::slice::from_ref(key)].concat();
            let wb = open(&save(bytes, &edits(&sort), false));
            assert_eq!(all_shown(&wb, "Sheet2!B2 Sheet2!B3"), "10 14", "{f}");
            let wb = open(&save(bytes, &edits(&by_14), false));
            assert_eq!(
                (shown(&wb, "Sheet2!B2").as_str(), hidden(&wb, 2)),
                ("14", vec![3]),
                "{f}"
            );
        }
        // in two requests, the first one only computes what its own filter reads
        let one = save(&old, &[first], false);
        let wb = open(&one);
        assert_eq!(
            (all_shown(&wb, "A2 B2 C2"), hidden(&wb, 1)),
            ("11 12 13".into(), vec![3])
        );
        assert_eq!(
            (shown(&wb, "Sheet2!B2").as_str(), wb.full_calc_on_load()),
            ("", true)
        );
        assert_eq!(refused(&one, std::slice::from_ref(&by_14), true).0, 0);
        let wb = open(&save(&one, &[by_14], false));
        assert_eq!(
            (shown(&wb, "Sheet2!B2").as_str(), hidden(&wb, 2)),
            ("14", vec![3])
        );
    }
}

const SALES: &str = r#"<table name="Sales" displayName="Sales" ref="A1:B3" totalsRowShown="0"><autoFilter ref="A1:B3"><filterColumn colId="0"><filters><filter val="KR"/></filters></filterColumn></autoFilter><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Rev"/></tableColumns></table>"#;

/// Two tables: the first filters by a formula that cannot be computed, the second by `e2`.
fn two_tables(e2: &str, wanted: &str, a2: &str, b2: &str) -> Vec<u8> {
    let second = format!(
        r#"<table name="Other" displayName="Other" ref="D1:E4" totalsRowCount="1"><autoFilter ref="D1:E3"><filterColumn colId="1"><filters><filter val="{wanted}"/></filters></filterColumn></autoFilter><tableColumns count="2"><tableColumn id="1" name="k"/><tableColumn id="2" name="v" totalsRowFunction="sum"/></tableColumns></table>"#
    );
    let cells = [
        ("A1", "'Region"),
        ("B1", "'Rev"),
        ("A2", a2),
        ("B2", b2),
        ("B3", "6"),
        ("D1", "'k"),
        ("E1", "'v"),
        ("D2", "2"),
        ("E2", e2),
        ("E3", "30"),
        ("E4", "=SUBTOTAL(109,E2:E3)|0"),
    ];
    book(
        &[Sheet {
            cells: &cells,
            tables: &[SALES, &second],
            hidden: &[3],
            ..Sheet::default()
        }],
        "",
    )
}

#[test]
fn a_removed_criterion_is_not_evaluated() {
    const REGION: &str = "=IF(D2=1,\"KR\",SHEETS(B2))";
    let sales = || table_owner("rId1");
    let first = [
        FilterEdit::ClearAllColumns {
            sheet_id: 1,
            owner: sales(),
        },
        FilterEdit::Toggle {
            sheet_id: 1,
            owner: sales(),
            range: area("A1:B3"),
        },
    ];
    for (e2, value) in [("=D2*10", "20"), ("=SUM(Sales[Rev])", "10")] {
        let bytes = two_tables(e2, value, REGION, "4");
        for edit in first.clone().map(XlsxEdit::Filter) {
            // the filter of the other table still reads E2
            assert_eq!(refused(&bytes, std::slice::from_ref(&edit), true).0, 0);
            if CALC {
                let wb = open(&save(&bytes, &[edit], false));
                assert_eq!(all_shown(&wb, "A2 E2 E4"), format!(" {value} {value}"));
                assert_eq!(formula(&wb, "A2"), REGION[1..]);
                assert_eq!(hidden(&wb, 1), [3]);
            }
        }
    }
    let reapply = [XlsxEdit::Filter(FilterEdit::Reapply {
        sheet_id: 1,
        owner: table_owner("rId2"),
    })];
    let toggle = [XlsxEdit::Filter(first[0].clone())];
    // only the column a reference names counts
    let bytes = two_tables("=SUM(Sales[Rev])|10", "10", REGION, "4");
    let wb = open(&save(&bytes, &toggle, true));
    assert_eq!(
        (all_shown(&wb, "A2 E2"), hidden(&wb, 1)),
        (" 10".into(), vec![3])
    );
    let stale = two_tables("=SUM(Sales[Rev])|10", "10", "'KR", "=D2*2");
    assert_eq!(refused(&stale, &reapply, true).0, 0);
}

#[test]
fn keys_the_engine_cannot_compute_are_refused_in_every_mode() {
    let key = |cached: &str| {
        let f = format!("=SUM(Sheet1:Sheet3!A2){cached}");
        let one = [
            ("A1", "'a"),
            ("B1", "'b"),
            ("A2", "1"),
            ("B2", f.as_str()),
            ("B3", "9"),
        ];
        let other = Sheet {
            cells: &[("A2", "2")],
            ..Sheet::default()
        };
        let last = Sheet {
            cells: &[("A2", "3")],
            ..Sheet::default()
        };
        book(
            &[
                Sheet {
                    cells: &one,
                    tail: r#"<autoFilter ref="A1:B3"/>"#,
                    ..Sheet::default()
                },
                other,
                last,
            ],
            "",
        )
    };
    for defer in modes() {
        assert_eq!(refused(&key(""), &[filter(1, 1, "24")], defer).0, 0);
        let edits = [set_on(2, "A2", EditValue::Number(20.)), filter(1, 1, "24")];
        assert_eq!(refused(&key("|6"), &edits, defer).0, 1);
        assert_eq!(
            hidden(&open(&save(&key("|6"), &[filter(1, 1, "6")], defer)), 1),
            [3]
        );
    }
}

#[test]
fn rows_hidden_by_hand_stay_hidden_when_the_filter_changes() {
    let tail = r#"<autoFilter ref="A1:A4"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>"#;
    let cells = [("A1", "'n"), ("A2", "1"), ("A3", "2"), ("A4", "1")];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            tail,
            hidden: &[3, 4],
            ..Sheet::default()
        }],
        "",
    );
    if CALC {
        let edits = [range("A2", "=1+1;=1+0;=1+0", true), filter(1, 0, "1")];
        assert_eq!(hidden(&open(&save(&bytes, &edits, false)), 1), [2, 4]);
    }
    let edits = [range("A2", "2;1;1", false), filter(1, 0, "1")];
    assert_eq!(hidden(&open(&save(&bytes, &edits, true)), 1), [2, 4]);
}

#[test]
fn inline_text_results_count_as_current() {
    let cells = [
        ("A1", "'a"),
        ("B1", "'b"),
        ("B3", "'US"),
        ("A2", "{A2:B2}=IF(SEQUENCE(1,2)>0,\"KR\",\"US\")|~KR"),
        ("B2", "'KR"),
    ];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            tail: r#"<autoFilter ref="A1:B3"/>"#,
            ..Sheet::default()
        }],
        "",
    );
    for defer in modes() {
        let wb = open(&save(&bytes, &[filter(1, 1, "KR")], defer));
        assert_eq!((shown(&wb, "B2").as_str(), hidden(&wb, 1)), ("KR", vec![3]));
    }
}

#[test]
fn an_array_that_grew_into_the_sorted_rows_is_not_torn_apart() {
    let cells = [
        ("A2", "{A2:B2}=SEQUENCE(1,$D$2,11)|11"),
        ("B2", "12"),
        ("D2", "2"),
        ("C3", "10"),
    ];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            ..Sheet::default()
        }],
        "",
    );
    let edits = |descending| [num("D2", 3.), sort_on(1, "C2:C3", 0, descending, false)];
    for defer in modes() {
        let (index, _, message) = refused(&bytes, &edits(false), defer);
        assert_eq!(index, 1);
        assert!(defer || message.contains("array"), "{message}");
    }
    if CALC {
        // rows that are in order already stay where they are
        let wb = open(&save(&bytes, &edits(true), false));
        assert_eq!(all_shown(&wb, "A2 B2 C2 C3"), "11 12 13 10");
    }
}

#[test]
fn a_missing_result_that_reads_a_reference_across_sheets_is_refused() {
    let one = |b2: &'static str| {
        let cells = [
            ("A1", "'a"),
            ("B1", "'b"),
            ("F2", "=SUM(Sheet1:Sheet3!A2)|6"),
            ("A2", "1"),
            ("B2", b2),
            ("B3", "=4+5"),
        ];
        let sheet = |cells| Sheet {
            cells,
            ..Sheet::default()
        };
        let first = Sheet {
            tail: r#"<autoFilter ref="A1:B3"/>"#,
            ..sheet(&cells)
        };
        book(
            &[first, sheet(&[("A2", "2")]), sheet(&[("A2", "3")])],
            "<definedName name=\"Total\">Sheet1!$F$2</definedName>",
        )
    };
    let by_7 = [filter(1, 1, "7")];
    for b2 in ["=F2+1", "=Total+1"] {
        for defer in modes() {
            assert_eq!(refused(&one(b2), &by_7, defer).0, 0, "{b2}");
        }
    }
    if CALC {
        // a stored result is not evaluated, whatever it reads
        let wb = open(&save(&one("=F2+1|7"), &by_7, false));
        assert_eq!(
            (all_shown(&wb, "F2 B2 B3"), hidden(&wb, 1)),
            ("6 7 9".into(), vec![3])
        );
    }
}

#[test]
fn a_name_used_twice_spills_wherever_it_is_not_reduced() {
    let names = "<definedName name=\"Price\">Sheet1!$D$2:$E$3</definedName>\
        <definedName name=\"Both\">SUM(Price)+Price</definedName>\
        <definedName name=\"Loop\">Loop+Price</definedName>";
    for f in [
        "=SUM(Price)+Price",
        "=Price+SUM(Price)",
        "=SUM(Both)*0+Both",
    ] {
        let cells = [
            ("A1", "'a"),
            ("B1", "'b"),
            ("B4", "99"),
            ("A2", f),
            ("D2", "11"),
            ("E2", "12"),
            ("D3", "13"),
            ("E3", "14"),
            ("H9", "=SUM(Loop)|0"),
        ];
        let bytes = book(
            &[Sheet {
                cells: &cells,
                tail: r#"<autoFilter ref="A1:B4"/>"#,
                ..Sheet::default()
            }],
            names,
        );
        let edits = [filter(1, 1, "62")];
        assert_eq!(refused(&bytes, &edits, true).0, 0, "{f}");
        // the engine does not follow a name inside a name
        if CALC && !f.contains("Both") {
            let wb = open(&save(&bytes, &edits, false));
            assert_eq!(all_shown(&wb, "A2 B2 A3 B3"), "61 62 63 64", "{f}");
            assert_eq!(hidden(&wb, 1), [3, 4], "{f}");
        }
    }
}

#[cfg(feature = "calc")]
#[test]
fn a_stale_result_that_is_overwritten_needs_no_recalculation() {
    let cells = [("A1", "'a"), ("A2", "=1+1"), ("A3", "5"), ("B2", "=A2*2|9")];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            tail: r#"<autoFilter ref="A1:A3"/>"#,
            ..Sheet::default()
        }],
        "",
    );
    let (none, opts) = (CalcDiff::default(), EditOptions::default());
    for (last, value) in [
        (num("B2", 99.), "99"),
        (clear("B2", ClearKind::Contents), ""),
    ] {
        let edits = [filter(1, 0, "2"), last];
        let mut live = open(&bytes);
        live.apply_in_memory(&edits, &none, opts).unwrap();
        let given = open(&bytes).apply_edits_with_diff(&edits, &none, opts);
        for wb in [
            open(&save(&bytes, &edits, false)),
            live,
            open(&given.unwrap().0),
        ] {
            assert_eq!(all_shown(&wb, "A2 B2"), format!("2 {value}"));
            assert_eq!((hidden(&wb, 1), wb.full_calc_on_load()), (vec![3], false));
        }
    }
    // a new formula has no result until something evaluates it
    let edits = [filter(1, 0, "2"), fx("B2", "A2*3")];
    let given = open(&bytes).apply_edits_with_diff(&edits, &none, opts);
    assert!(open(&given.unwrap().0).full_calc_on_load());
    let wb = open(&save(&bytes, &edits, false));
    assert_eq!(
        (shown(&wb, "B2").as_str(), wb.full_calc_on_load()),
        ("6", false)
    );
}

#[test]
fn only_calls_make_a_formula_depend_on_hidden_rows() {
    let depends = crate::patch::visibility_formula;
    for f in [
        "SUBTOTAL(109,A2:A4)",
        "1+subtotal(9,A1)",
        "_xlfn.AGGREGATE(9,5,A2:A4)",
        "IF(A1=\"x\",AGGREGATE(9,5,A2),0)",
    ] {
        assert!(depends(f), "{f}");
    }
    for f in [
        "IF(D2=1,\"Subtotal\",\"AGGREGATE(1)\")",
        "'Subtotal'!A1",
        "Sales[Subtotal]",
        "SUM(A1)",
    ] {
        assert!(!depends(f), "{f}");
    }
    let tail = r#"<autoFilter ref="A1:B3"><filterColumn colId="0"><filters><filter val="KR"/></filters></filterColumn></autoFilter>"#;
    let cells = [
        ("A1", "'a"),
        ("A2", "=IF(D2=1,\"Subtotal\",SHEETS(B2))|'KR"),
        ("A3", "'US"),
        ("G1", "=\"Subtotal\"&SHEETS(B2)|'kept"),
    ];
    let bytes = book(
        &[Sheet {
            cells: &cells,
            tail,
            hidden: &[3],
            ..Sheet::default()
        }],
        "",
    );
    let release = [XlsxEdit::Filter(FilterEdit::ClearAllColumns {
        sheet_id: 1,
        owner: FilterOwner::Worksheet,
    })];
    for defer in modes() {
        let wb = open(&save(&bytes, &release, defer));
        assert_eq!(all_shown(&wb, "A2 G1"), "KR kept");
        assert_eq!((hidden(&wb, 1), wb.full_calc_on_load()), (vec![], false));
    }
}

#[test]
fn a_filter_fills_in_the_missing_totals_of_its_sheet() {
    let table = r#"<table name="Sales" displayName="Sales" ref="A1:B4" totalsRowCount="1"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Rev" totalsRowFunction="custom"><totalsRowFormula>SUM(B2:B3)</totalsRowFormula></tableColumn></tableColumns></table>"#;
    let book = |total: &str| {
        let cells = [
            ("A1", "'Region"),
            ("B1", "'Rev"),
            ("A2", "'KR"),
            ("B2", "10"),
            ("A3", "'US"),
            ("B3", "20"),
            ("B4", total),
            ("D1", "=B4*2|7"),
            ("E1", "=1+1"),
        ];
        let first = Sheet {
            cells: &cells,
            tables: &[table],
            ..Sheet::default()
        };
        super::book(&[first, Sheet::default()], "")
    };
    let edits = [filter_by(1, table_owner("rId1"), 0, "KR")];
    let wb = open(&save(&book("=SUM(B2:B3)"), &edits, !CALC));
    // what has nothing to do with the table stays as it was
    let values = if CALC { "30 60 " } else { " 7 " };
    assert_eq!(
        (all_shown(&wb, "B4 D1 E1"), hidden(&wb, 1)),
        (values.into(), vec![3])
    );
    if CALC {
        // Excel alone can fill these in, which does not stop the filter
        for f in ["=SUM(Sheet1:Sheet2!B2)", "=CUBEVALUE(B2)"] {
            let wb = open(&save(&book(f), &edits, false));
            let left = (all_shown(&wb, "B4 D1"), hidden(&wb, 1));
            assert_eq!(left, (" 7".into(), vec![3]), "{f}");
        }
    }
}

/// A table over `A1:C4` with custom totals in B4 and C4 and the first column filtered by `KR`.
/// D1 and further cells are `more`.
fn totals_book(b4: &str, c4: &str, more: &[(&str, &str)]) -> Vec<u8> {
    let table = r#"<table name="Sales" displayName="Sales" ref="A1:C4" totalsRowCount="1"><autoFilter ref="A1:C3"><filterColumn colId="0"><filters><filter val="KR"/></filters></filterColumn></autoFilter><tableColumns count="3"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Rev"/><tableColumn id="3" name="Cost"/></tableColumns></table>"#;
    let cells = [
        ("A1", "'Region"),
        ("B1", "'Rev"),
        ("C1", "'Cost"),
        ("A2", "'KR"),
        ("B2", "10"),
        ("C2", "1"),
        ("A3", "'US"),
        ("B3", "20"),
        ("C3", "2"),
        ("B4", b4),
        ("C4", c4),
    ];
    let cells = [&cells, more].concat();
    let first = Sheet {
        cells: &cells,
        hidden: &[3],
        tables: &[table],
        ..Sheet::default()
    };
    book(&[first, Sheet::default()], "")
}

#[cfg(feature = "calc")]
#[test]
fn a_total_without_an_engine_result_does_not_hold_back_the_others() {
    let edits = [filter_by(1, table_owner("rId1"), 0, "US")];
    let (none, opts) = (CalcDiff::default(), EditOptions::default());
    let check = |bytes: &[u8], cells: &str, values: &str, recalc: bool| {
        let mut live = open(bytes);
        live.apply_in_memory(&edits, &none, opts).unwrap();
        let mut given = open(bytes);
        let mut session = crate::calc::CalcSession::open(&given).unwrap();
        let diff = session.apply_edits_and_evaluate(&given, &edits).unwrap();
        given.apply_in_memory(&edits, &diff, opts).unwrap();
        for wb in [open(&save(bytes, &edits, false)), live, given] {
            assert_eq!(all_shown(&wb, cells), values);
            assert_eq!((hidden(&wb, 1), wb.full_calc_on_load()), (vec![2], recalc));
        }
    };
    let more = [
        ("D1", "=B4*2|7"),
        ("E1", "=C4*2|7"),
        ("F1", "=B4+C4|7"),
        ("G1", "=F1+1|8"),
    ];
    for c4 in ["=CUBEVALUE(C2)", "=SUM(Sheet1:Sheet2!C2)"] {
        // what reads both totals is out of date, what reads only the missing one is as it was
        let bytes = totals_book("=SUM(B2:B3)", c4, &more);
        check(&bytes, "B4 D1 E1 C4 F1 G1", "30 60 7   ", true);
        let bytes = totals_book(c4, "=SUM(C2:C3)", &[("D1", "=C4*2|7")]);
        check(&bytes, "C4 D1 B4", "3 6 ", true);
    }
    // the totals are fine, but a result that reads one is not
    let more = [("D1", "=B4*2|7"), ("E1", "=B4+CUBEVALUE(C2)|7")];
    let bytes = totals_book("=SUM(B2:B3)", "=SUM(C2:C3)", &more);
    check(&bytes, "B4 C4 D1 E1", "30 3 60 ", true);
    let bytes = totals_book("=SUM(B2:B3)", "=SUM(C2:C3)", &more[..1]);
    check(&bytes, "B4 C4 D1", "30 3 60", false);
}

#[test]
fn turning_off_the_last_filter_fills_in_totals_like_clearing_it() {
    let toggle = XlsxEdit::Filter(FilterEdit::Toggle {
        sheet_id: 1,
        owner: table_owner("rId1"),
        range: area("A1:C4"),
    });
    let clear = XlsxEdit::Filter(FilterEdit::ClearAllColumns {
        sheet_id: 1,
        owner: table_owner("rId1"),
    });
    let bytes = totals_book("=SUM(B2:B3)", "", &[("D1", "=B4*2|7")]);
    let subtotal = totals_book("=SUBTOTAL(109,B2:B3)|10", "", &[("D1", "=B4*2|20")]);
    for edit in [toggle.clone(), clear] {
        let edits = [edit];
        for defer in modes() {
            let mut live = open(&bytes);
            let (none, opts) = (CalcDiff::default(), EditOptions::default());
            match defer {
                true => live.apply_in_memory_deferred(&edits, opts).map(drop),
                false => live.apply_in_memory(&edits, &none, opts).map(drop),
            }
            .unwrap();
            for wb in [open(&save(&bytes, &edits, defer)), live] {
                let left = if defer { " 7" } else { "30 60" };
                assert_eq!(all_shown(&wb, "B4 D1"), left);
                assert_eq!((hidden(&wb, 1), wb.full_calc_on_load()), (vec![], defer));
            }
            let wb = open(&save(&subtotal, &edits, defer));
            assert_eq!(all_shown(&wb, "B4 D1"), if defer { " " } else { "30 60" });
            assert_eq!(wb.full_calc_on_load(), defer);
        }
    }
    // the engine does not know 1904 dates, so Excel fills in the totals
    let source = OpcPackage::from_bytes(bytes, OpcConfig::default()).unwrap();
    let path = "xl/workbook.xml";
    let xml = source.read_part_xml_utf8(path).unwrap();
    let mut patch = bitefoundry_opc::PackagePatch::default();
    patch.replace(
        path,
        xml.replace("<sheets>", r#"<workbookPr date1904="1"/><sheets>"#),
    );
    let bytes = source.save_patched_to_bytes(&patch).unwrap();
    for defer in modes() {
        let wb = open(&save(&bytes, std::slice::from_ref(&toggle), defer));
        assert_eq!((hidden(&wb, 1), wb.full_calc_on_load()), (vec![], true));
    }
}
