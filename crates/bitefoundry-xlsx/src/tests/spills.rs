//! Edits into, and around, the cells of a dynamic array.
use super::*;

/// `A2:E3` holds 11 to 20, and only the edited cells are unlocked.
fn spilled(protected: bool, own_link: bool) -> Vec<u8> {
    let cells = [
        ("A2", "{A2:E3}=SEQUENCE(2,$G$2,11)|11"),
        ("B2", "12"),
        ("C2", "13"),
        ("D2", "14"),
        ("E2@1", "15"),
        ("A3", "16"),
        ("B3", "17"),
        ("C3", "18"),
        ("D3", "19"),
        ("E3", "20"),
        ("F2@1", ""),
        ("G2@1", "5"),
        ("H5@1", "7"),
        ("J5@1", "1"),
        ("K5", "=J5*2|2"),
    ];
    let lock = if protected {
        r#"<sheetProtection sheet="1" formatCells="0"/>"#
    } else {
        ""
    };
    let rule = r#"<conditionalFormatting sqref="H5"><cfRule type="expression" dxfId="0" priority="1"><formula>TRUE</formula></cfRule></conditionalFormatting>"#;
    let link = r#"<hyperlinks><hyperlink ref="H5" location="Sheet1!A1"/></hyperlinks>"#;
    let first = Sheet {
        cells: &cells,
        tail: &format!("{lock}{rule}"),
        links: if own_link { link } else { "" },
        ..Sheet::default()
    };
    let second = Sheet {
        cells: &[("H5", "1")],
        links: link,
        ..Sheet::default()
    };
    book(&[first, second], "")
}

fn update(a1: &str, n: f64) -> CalcCellUpdate {
    CalcCellUpdate {
        sheet_id: 1,
        coord: at(a1),
        value: Some(CellValue::Number(n)),
        owner_anchor: None,
        array_range: None,
        dynamic_array: false,
        formula_write: FormulaWriteMode::PreserveExisting,
    }
}

/// What a session that evaluated the edits on the original workbook reports.
fn outside_diff(range: Option<&str>, values: &str, cleared: &str) -> CalcDiff {
    let mut updates = vec![];
    if let Some(r) = range {
        let (array_range, dynamic_array) = (Some(area(r)), true);
        updates.push(CalcCellUpdate {
            array_range,
            dynamic_array,
            ..update("A2", 11.)
        });
    }
    for v in values.split_whitespace() {
        let (a1, n) = v.split_once('=').unwrap();
        let mut u = update(a1, n.parse().unwrap());
        if u.coord.col < 5 && u.coord.row == 3 {
            (u.owner_anchor, u.dynamic_array) = (Some(at("A2")), true);
        }
        updates.push(u);
    }
    let cleared_spills = cleared.split_whitespace().map(|a| (1, at(a))).collect();
    CalcDiff {
        updates,
        cleared_spills,
        deferred: false,
    }
}

#[cfg(feature = "calc")]
fn evaluations(run: impl FnOnce()) -> usize {
    crate::calc::EVALUATIONS.set(0);
    run();
    crate::calc::EVALUATIONS.get()
}
#[cfg(not(feature = "calc"))]
fn evaluations(run: impl FnOnce()) -> usize {
    run();
    0
}

#[test]
fn writing_over_a_follower_keeps_the_rest_of_the_array() {
    let empty = || set_on(1, "E2", EditValue::Empty);
    let undone = |last: XlsxEdit| {
        let first = range("E2", "99|=8*11", true);
        vec![first, clear("F2", ClearKind::Contents), last, num("J5", 4.)]
    };
    let narrow = outside_diff(Some("A2:B3"), "A3=13 B3=14", "C2 D2 C3 D3 E3");
    let formula = outside_diff(Some("A2:C3"), "A3=14 B3=15 C3=16 E2=99", "D2 D3 E3");
    let same = outside_diff(None, "K5=8", "");
    let cases = [
        (
            vec![range("E2", "99|88|2", false)],
            &narrow,
            "A2:B3",
            "11 12  99 88 13 14  ",
        ),
        (
            vec![num("E2", 99.), num("F2", 88.), num("G2", 2.)],
            &narrow,
            "A2:B3",
            "11 12  99 88 13 14  ",
        ),
        (
            vec![fx("E2", "50+49"), num("G2", 3.)],
            &formula,
            "A2:C3",
            "11 12 13 99  14 15 16 ",
        ),
        (
            undone(clear("E2", ClearKind::Contents)),
            &same,
            "A2:E3",
            "11 12 13 15  16 17 18 20",
        ),
        (undone(empty()), &same, "A2:E3", "11 12 13 15  16 17 18 20"),
    ];
    let mut link = clear("H5", ClearKind::All);
    if let XlsxEdit::Clear { sheet_id, .. } = &mut link {
        *sheet_id = 2;
    }
    let extras = [
        None,
        Some((clear("H5", ClearKind::All), true)),
        Some((clear("H5", ClearKind::All), false)),
        Some((link.clone(), true)),
        Some((link, false)),
    ];
    let opts = EditOptions::default();
    for protected in [false, true] {
        let bytes = spilled(protected, false);
        for (edits, diff, stored, values) in &cases {
            for extra in &extras {
                let mut edits = edits.clone();
                match extra {
                    Some((e, true)) => edits.insert(0, e.clone()),
                    Some((e, false)) => edits.push(e.clone()),
                    None => {}
                }
                let label = format!("{protected} {edits:?}");
                let check = |out: Vec<u8>| {
                    assert_valid(&out);
                    let wb = open(&out);
                    assert_eq!(arrays(&wb), [*stored], "{label}");
                    assert_eq!(
                        all_shown(&wb, "A2 B2 C2 E2 F2 A3 B3 C3 E3"),
                        *values,
                        "{label}"
                    );
                    assert!(!wb.full_calc_on_load(), "{label}");
                };
                let wb = open(&bytes);
                assert_eq!(
                    wb.requires_sequential_stage(&edits, opts).unwrap(),
                    extra.is_some()
                );
                #[cfg(feature = "calc")]
                {
                    let mut session = calc::CalcSession::open(&wb).unwrap();
                    let cells: Vec<_> = (edits.iter())
                        .filter(|e| {
                            !matches!(
                                e,
                                XlsxEdit::Clear {
                                    kind: ClearKind::All,
                                    ..
                                }
                            )
                        })
                        .cloned()
                        .collect();
                    let mut real = session.apply_edits_and_evaluate(&wb, &cells).unwrap();
                    real.updates.sort_by_key(|u| u.coord);
                    let mut given = (*diff).clone();
                    given.updates.sort_by_key(|u| u.coord);
                    assert_eq!(
                        real.cleared_spills.len(),
                        given.cleared_spills.len(),
                        "{label}"
                    );
                    let brief = |d: &CalcDiff| -> Vec<_> {
                        d.updates
                            .iter()
                            .map(|u| (u.coord, u.value.clone(), u.array_range))
                            .collect()
                    };
                    assert_eq!(brief(&real), brief(&given), "{label}");
                    assert_eq!(
                        evaluations(|| check(wb.apply_edits_bytes(&edits, opts).unwrap().0)),
                        1
                    );
                    // a session evaluates a batch of single cells itself and passes its diff
                    let lowered = (edits.iter()).any(|e| matches!(e, XlsxEdit::SetRange { .. }));
                    if lowered || extra.is_some() {
                        let mut live = open(&bytes);
                        let mut run = || {
                            live.apply_in_memory(&edits, &CalcDiff::default(), opts)
                                .map(drop)
                        };
                        assert_eq!(evaluations(|| run().unwrap()), 1, "{label}");
                        check(live.to_zip_bytes().unwrap());
                    }
                }
                let run = || check(wb.apply_edits_with_diff(&edits, diff, opts).unwrap().0);
                assert_eq!(evaluations(run), 0, "{label}");
                let mut live = open(&bytes);
                let mut run = || live.apply_in_memory(&edits, diff, opts).map(drop);
                assert_eq!(evaluations(|| run().unwrap()), 0, "{label}");
                check(live.to_zip_bytes().unwrap());
            }
        }
    }
}

#[test]
fn a_link_on_the_protected_sheet_itself_stays() {
    let bytes = spilled(true, true);
    for defer in modes() {
        let edits = [range("E2", "99|88|2", false), clear("H5", ClearKind::All)];
        let mut wb = open(&bytes);
        let mut trace = EditTrace::default();
        let opts = EditOptions::default();
        let result = match defer {
            true => (wb.apply_in_memory_deferred_traced(&edits, opts, &mut trace)).map(drop),
            false => (wb.apply_in_memory_traced(&edits, &CalcDiff::default(), opts, &mut trace))
                .map(drop),
        };
        let Err(XlsxError::BatchError { index, coord, .. }) = result else {
            panic!("{result:?}")
        };
        assert_eq!((index, coord.as_str()), (2, "H5"));
        assert!(wb.to_zip_bytes().unwrap() == bytes);
    }
}

#[test]
fn a_wider_array_still_needs_the_lock_of_new_cells() {
    // a supplied diff that claims a locked cell outside the array is not believed
    let bytes = spilled(true, false);
    let mut diff = outside_diff(Some("A2:F3"), "", "");
    diff.updates.push(update("F2", 1.));
    let edits = [num("J5", 4.)];
    let opts = EditOptions::default();
    assert!(open(&bytes)
        .apply_edits_with_diff(&edits, &diff, opts)
        .is_err());
}

fn depends_on(f: &str, cached: &str, b3: &str) -> Vec<(&'static str, String)> {
    vec![
        ("B1", "'k".into()),
        ("B2", format!("={f}|{cached}")),
        ("B3", b3.into()),
    ]
}

/// `first` with a filter ready on `Sheet2!B1:B3`.
fn with_dependent(first: &Sheet, second: &[(&'static str, String)]) -> Vec<u8> {
    let cells: Vec<_> = second.iter().map(|(a, c)| (*a, c.as_str())).collect();
    let tail = r#"<autoFilter ref="B1:B3"/>"#;
    let first = Sheet {
        cells: first.cells,
        tail: first.tail,
        ..Sheet::default()
    };
    book(
        &[
            first,
            Sheet {
                cells: &cells,
                tail,
                ..Sheet::default()
            },
        ],
        "",
    )
}

#[test]
fn a_deferred_overwrite_ends_the_spill_and_keeps_the_value() {
    let cells = [
        ("A2", "{A2:E3}=SEQUENCE(2,$G$2,11)|11"),
        ("B2", "12"),
        ("C2", "13"),
        ("D2", "14"),
        ("E2", "15"),
        ("A3", "16"),
        ("B3", "17"),
        ("C3", "18"),
        ("D3", "19"),
        ("E3", "20"),
        ("G2", "5"),
    ];
    let bytes = with_dependent(
        &Sheet {
            cells: &cells,
            ..Sheet::default()
        },
        &depends_on("Sheet1!$E$3+1", "21", "31"),
    );
    for edit in [num("E2", 99.), range("E2", "99", false)] {
        let out = save(&bytes, std::slice::from_ref(&edit), true);
        let wb = open(&out);
        assert_eq!(all_shown(&wb, "A2 B2 D2 E2 A3 E3 Sheet2!B2"), "   99   ");
        assert_eq!(
            (arrays(&wb), wb.full_calc_on_load()),
            (vec!["A2".into()], true)
        );
        let batch = [edit, filter(2, 0, "1")];
        assert_eq!(refused(&bytes, &batch, true).0, 1);
        assert_eq!(refused(&out, &batch[1..], true).0, 0);
        #[cfg(feature = "calc")]
        {
            let mut wb = wb;
            let diff = calc::CalcSession::open(&wb)
                .unwrap()
                .recalculate_all(&wb)
                .unwrap();
            wb.apply_in_memory_recalc(&diff, EditOptions::default())
                .unwrap();
            assert_eq!(all_shown(&wb, "A2 B2 E2 E3 Sheet2!B2"), "#SPILL!  99  1");
            // a filter alone computes only what it reads, and A2 no longer reaches E3
            for (bytes, a2) in [
                (save(&bytes, &batch, false), "#SPILL!"),
                (save(&out, &batch[1..], false), ""),
            ] {
                let wb = open(&bytes);
                let values = format!("{a2}  99  1");
                assert_eq!(all_shown(&wb, "A2 B2 E2 E3 Sheet2!B2"), values);
                assert_eq!(hidden(&wb, 2), [3]);
            }
        }
    }
}

#[test]
fn cells_a_spill_cannot_reach_keep_their_results() {
    let grown = [
        ("A1", "'a"),
        ("E1", "'e"),
        ("B2", "12"),
        ("D2", "2"),
        ("E2", "=10+10|20"),
        ("A2", "{A2:B2}=SEQUENCE(1,$D$2,11)|11"),
    ];
    let with_e3 = [&grown[..], &[("E3", "30")]].concat();
    let dependents = [("Sheet1!$E$2+1", "21"), ("SUM(Sheet1!$E$2:$E$3)+1", "21")];
    for (cells, dependents) in [(&grown[..], &dependents[..]), (&with_e3, &dependents[..1])] {
        for (f, cached) in dependents {
            let first = Sheet {
                cells,
                tail: r#"<autoFilter ref="E1:E3"/>"#,
                ..Sheet::default()
            };
            let bytes = with_dependent(&first, &depends_on(f, cached, "31"));
            let grow = num("D2", 3.);
            let deferred = save(&bytes, std::slice::from_ref(&grow), true);
            for defer in modes() {
                for (sheet, value) in [(1, "20"), (2, "21")] {
                    let key = filter(sheet, 0, value);
                    let alone = save(&deferred, std::slice::from_ref(&key), defer);
                    let batch = save(&bytes, &[grow.clone(), key], defer);
                    for wb in [open(&alone), open(&batch)] {
                        assert_eq!(all_shown(&wb, "E2 Sheet2!B2"), "20 21", "{f}");
                        assert_eq!(hidden(&wb, sheet as usize), [3], "{f}");
                    }
                }
            }
        }
    }
}

#[test]
fn an_empty_merge_blocks_a_spill() {
    let cells = [
        ("A2", "{A2:B3}=SEQUENCE(2,$G$2,11)|11"),
        ("B2", "12"),
        ("A3", "13"),
        ("B3", "14"),
        ("G2", "2"),
    ];
    let merge = r#"<mergeCells count="1"><mergeCell ref="D2:D3"/></mergeCells>"#;
    let edits = [num("G2", 5.), filter(2, 0, "1")];
    let dependent = depends_on("Sheet1!$E$3+1", "1", "31");
    let bytes = with_dependent(
        &Sheet {
            cells: &cells,
            tail: merge,
            ..Sheet::default()
        },
        &dependent,
    );
    for defer in modes() {
        let wb = open(&save(&bytes, &edits, defer));
        assert_eq!(
            (shown(&wb, "Sheet2!B2").as_str(), hidden(&wb, 2)),
            ("1", vec![3])
        );
        assert_eq!(shown(&wb, "A2"), if defer { "" } else { "#SPILL!" });
        assert_eq!(wb.full_calc_on_load(), defer);
    }
    let bytes = with_dependent(
        &Sheet {
            cells: &cells,
            ..Sheet::default()
        },
        &dependent,
    );
    assert_eq!(refused(&bytes, &edits, true).0, 1);
    if CALC {
        let wb = open(&save(&bytes, &edits[..1], false));
        assert_eq!(all_shown(&wb, "E3 Sheet2!B2"), "20 21");
    }
}

#[test]
fn an_array_spills_once_its_way_is_clear() {
    let merge = r#"<mergeCells count="1"><mergeCell ref="D2:D3"/></mergeCells>"#;
    let unmerge = XlsxEdit::Merge(MergeEdit::Unmerge {
        sheet_id: 1,
        range: area("D2:D3"),
    });
    let by_21 = filter(2, 0, "21");
    for anchor in [
        "{A2}=SEQUENCE(2,$G$2,11)|#SPILL!",
        "{A2}=SEQUENCE(2,$G$2,11)",
    ] {
        let cells = [
            ("A2", anchor),
            ("G2", "5"),
            ("J9", "1"),
            ("E2", "=10+10|20"),
        ];
        let dependent = depends_on("Sheet1!$E$3+1", "1", "31");
        let cases = [
            (
                Sheet {
                    cells: &cells,
                    ..Sheet::default()
                },
                clear("E2", ClearKind::Contents),
            ),
            (
                Sheet {
                    cells: &cells[..3],
                    tail: merge,
                    ..Sheet::default()
                },
                unmerge.clone(),
            ),
        ];
        for (first, free) in cases {
            let bytes = with_dependent(&first, &dependent);
            // while the obstacle stays, so does the result
            let wb = open(&save(&bytes, &[num("J9", 2.)], true));
            assert_eq!(shown(&wb, "Sheet2!B2"), "1", "{anchor}");
            let out = save(&bytes, std::slice::from_ref(&free), true);
            let wb = open(&out);
            assert_eq!(
                (shown(&wb, "Sheet2!B2").as_str(), wb.full_calc_on_load()),
                ("", true),
                "{anchor}"
            );
            let batch = [free, by_21.clone()];
            assert_eq!(refused(&bytes, &batch, true).0, 1);
            assert_eq!(refused(&out, &batch[1..], true).0, 0);
            if CALC {
                for bytes in [save(&bytes, &batch, false), save(&out, &batch[1..], false)] {
                    let wb = open(&bytes);
                    assert_eq!(all_shown(&wb, "E3 Sheet2!B2"), "20 21", "{anchor}");
                    assert_eq!(hidden(&wb, 2), [3], "{anchor}");
                }
            }
        }
    }
}

#[test]
fn an_overwrite_in_memory_ends_the_spill_like_a_saved_one() {
    let bytes = spilled(false, false);
    let opts = EditOptions::default();
    let edits = [num("E2", 99.)];
    let mut wb = open(&bytes);
    let batch = (wb.apply_in_memory(&edits, &CalcDiff::default(), opts)).unwrap();
    assert_eq!(all_shown(&wb, "B2 E2 A3 E3"), " 99  ");
    assert_eq!(
        (arrays(&wb), wb.full_calc_on_load()),
        (vec!["A2".into()], true)
    );
    let out = wb.to_zip_bytes().unwrap();
    assert_valid(&out);
    let sheet = "xl/worksheets/sheet1.xml";
    let saved = save(&bytes, &edits, true);
    if !CALC {
        assert_eq!(part(&out, sheet), part(&saved, sheet));
    }
    #[cfg(feature = "calc")]
    for bytes in [&out, &saved] {
        let mut wb = open(bytes);
        let diff = (calc::CalcSession::open(&wb).unwrap())
            .recalculate_all(&wb)
            .unwrap();
        wb.apply_in_memory_recalc(&diff, opts).unwrap();
        assert_eq!(all_shown(&wb, "A2 E2"), "#SPILL! 99");
    }
    let BatchReplay::PartDelta { before, .. } = batch.replay else {
        panic!("asking for a recalculation changes the workbook part")
    };
    wb.apply_part_delta(&before, false).unwrap();
    assert_eq!(
        part(&wb.to_zip_bytes().unwrap(), sheet),
        part(&bytes, sheet)
    );
}

#[test]
fn a_formatted_range_keeps_the_followers_a_diff_leaves_out() {
    let patch = StylePatch {
        bold: PatchField::Set(true),
        ..StylePatch::default()
    };
    let mut styled = range("E2", "99|88|2", false);
    if let XlsxEdit::SetRange { style_patch, .. } = &mut styled {
        *style_patch = Some(patch.clone());
    }
    let format = XlsxEdit::Format {
        sheet_id: 1,
        range: area("E2:G2"),
        patch,
    };
    let color = XlsxEdit::Sheet(SheetEdit::SetTabColor {
        sheet_id: 1,
        color: None,
    });
    let batches = [
        vec![styled.clone()],
        vec![styled, color],
        vec![format.clone(), range("E2", "99|88|2", false)],
        vec![num("E2", 99.), num("F2", 88.), num("G2", 2.), format],
    ];
    let diff = outside_diff(Some("A2:B3"), "A3=13 B3=14", "C2 D2 C3 D3 E3");
    let opts = EditOptions::default();
    for protected in [false, true] {
        let bytes = spilled(protected, false);
        for edits in &batches {
            let mut live = open(&bytes);
            live.apply_in_memory(edits, &diff, opts).unwrap();
            let out = open(&bytes).apply_edits_with_diff(edits, &diff, opts);
            for out in [live.to_zip_bytes().unwrap(), out.unwrap().0] {
                assert_valid(&out);
                let wb = open(&out);
                assert_eq!(arrays(&wb), ["A2:B3"], "{protected} {edits:?}");
                assert_eq!(
                    all_shown(&wb, "A2 B2 C2 E2 F2 G2 A3 B3 C3 E3"),
                    "11 12  99 88 2 13 14  ",
                    "{protected} {edits:?}"
                );
                let style = wb.get_cell("Sheet1", at("E2")).unwrap().style_index;
                assert!(wb.style_at(style).font.bold);
            }
        }
    }
}

#[test]
fn a_follower_of_another_array_does_not_open_a_lock() {
    let bytes = spilled(true, false);
    let opts = EditOptions::default();
    let staged = [num("J5", 4.), clear("H5", ClearKind::All)];
    for edits in [&staged[..1], &staged[..]] {
        for (owner, allowed) in [("A2", true), ("A1", false), ("H5", false)] {
            let mut diff = outside_diff(None, "K5=8 B2=77", "");
            let b2 = diff.updates.last_mut().unwrap();
            (b2.owner_anchor, b2.dynamic_array) = (Some(at(owner)), true);
            let mut live = open(&bytes);
            for result in [
                live.apply_in_memory(edits, &diff, opts).map(drop),
                (open(&bytes).apply_edits_with_diff(edits, &diff, opts)).map(drop),
            ] {
                match result {
                    Ok(()) => assert!(allowed, "{owner} {edits:?}"),
                    Err(e) => {
                        assert!(!allowed && e.to_string().contains("protected"), "{e}")
                    }
                }
            }
        }
    }
}
