//! The `_traced` edit methods: which edit, cell or validation rule an error comes from.

use bitefoundry_opc::{OpcConfig, PackagePatch};
use bitefoundry_xlsx::*;
use std::collections::BTreeMap;

const SHEET: &str = "xl/worksheets/sheet1.xml";
const STYLES: &str = "xl/styles.xml";

/// Sheet1 with `rows` and the worksheet children `after` them. Style 1 is unlocked and hides its formula.
fn book(rows: &str, after: &str) -> XlsxWorkbook {
    let blank = XlsxWorkbook::create_blank().unwrap();
    let package = bitefoundry_opc::OpcPackage::from_bytes(
        blank.to_zip_bytes().unwrap(),
        OpcConfig::default(),
    )
    .unwrap();
    let mut patch = PackagePatch::default();
    let sheet = package.read_part_xml_utf8(SHEET).unwrap();
    let data = format!("<sheetData>{rows}</sheetData>{after}");
    patch.replace(SHEET, sheet.replace("<sheetData/>", &data));
    let styles = package.read_part_xml_utf8(STYLES).unwrap();
    let xfs = r#"<xf applyProtection="1"><protection locked="0" hidden="1"/></xf></cellXfs>"#;
    patch.replace(STYLES, styles.replace("</cellXfs>", xfs));
    let bytes = package.save_patched_to_bytes(&patch).unwrap();
    XlsxWorkbook::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn c(a: &str) -> CellCoord {
    CellCoord::from_a1(a).unwrap()
}

fn r(a: &str) -> CellRange {
    CellRange::parse(a).unwrap()
}

fn num(a: &str, n: f64) -> XlsxEdit {
    set(a, EditValue::Number(n))
}

fn set(a: &str, value: EditValue) -> XlsxEdit {
    XlsxEdit::Set {
        sheet_id: 1,
        coord: c(a),
        value,
    }
}

fn clear(a: &str) -> XlsxEdit {
    XlsxEdit::Clear {
        sheet_id: 1,
        range: r(a),
        kind: ClearKind::All,
    }
}

fn deferred(wb: &mut XlsxWorkbook, edits: &[XlsxEdit]) -> (Result<(), XlsxError>, EditTrace) {
    let mut trace = EditTrace::default();
    let out = wb.apply_in_memory_deferred_traced(edits, EditOptions::default(), &mut trace);
    (out.map(drop), trace)
}

fn index(out: Result<(), XlsxError>) -> usize {
    match out {
        Err(XlsxError::BatchError { index, .. } | XlsxError::ValidationFailed { index, .. }) => {
            index
        }
        other => panic!("{other:?}"),
    }
}

fn dv(sqref: &str, rest: &str, formula: &str) -> String {
    format!(r#"<dataValidation sqref="{sqref}" {rest}>{formula}</dataValidation>"#)
}

fn dvs(items: &[String]) -> String {
    let n = items.len();
    format!(
        r#"<dataValidations count="{n}">{}</dataValidations>"#,
        items.concat()
    )
}

#[test]
fn protected_links_name_the_clear_that_hits_them() {
    let rows = r#"<row r="1"><c r="A1" s="1"/><c r="B1" s="1"/></row>"#;
    let after = r#"<sheetProtection sheet="1" formatCells="0"/><hyperlinks><hyperlink ref="B1" location="Sheet1!A1"/></hyperlinks>"#;
    for (edits, at) in [
        ([num("A1", 1.), clear("B1")], 2),
        ([clear("B1"), num("A1", 1.)], 1),
    ] {
        assert_eq!(index(deferred(&mut book(rows, after), &edits).0), at);
        let mut trace = EditTrace::default();
        let out = book(rows, after).apply_in_memory_traced(
            &edits,
            &CalcDiff::default(),
            EditOptions::default(),
            &mut trace,
        );
        assert_eq!(index(out.map(drop)), at);
        assert_eq!(trace, EditTrace::default());
        // Saves keep the plain error.
        assert!(matches!(
            book(rows, after).apply_edits_bytes(&edits, EditOptions::default()),
            Err(XlsxError::ProtectedSheet { .. })
        ));
    }
}

#[test]
fn untraced_protected_links_keep_the_plain_error() {
    let rows = r#"<row r="1"><c r="A1" s="1"/><c r="B1" s="1"/></row>"#;
    let after = r#"<sheetProtection sheet="1" formatCells="0"/><hyperlinks><hyperlink ref="B1" location="Sheet1!A1"/></hyperlinks>"#;
    let opts = EditOptions::default();
    let diff = CalcDiff::default();
    // Callers prefix their own edit number, so an index here would show twice.
    for (edits, at) in [
        (vec![clear("B1")], 1),
        (vec![clear("B1"), num("A1", 1.)], 1),
        (vec![num("A1", 1.), clear("B1")], 2),
    ] {
        let mut trace = EditTrace::default();
        for (plain, traced) in [
            (
                (book(rows, after).apply_in_memory(&edits, &diff, opts)).map(drop),
                (book(rows, after).apply_in_memory_traced(&edits, &diff, opts, &mut trace))
                    .map(drop),
            ),
            (
                (book(rows, after).apply_in_memory_deferred(&edits, opts)).map(drop),
                deferred(&mut book(rows, after), &edits).0,
            ),
        ] {
            let plain = plain.unwrap_err();
            assert!(matches!(plain, XlsxError::ProtectedSheet { .. }), "{plain}");
            match traced.unwrap_err() {
                XlsxError::BatchError { index, message, .. } => {
                    assert_eq!(index, at);
                    assert_eq!(message, plain.to_string());
                }
                other => panic!("{other:?}"),
            }
        }
    }
}

#[test]
fn sort_reports_the_sorted_range_and_moved_rows() {
    let rows = r#"<row r="1"><c r="A1"><v>9</v></c></row><row r="2"><c r="A2"><v>3</v></c></row><row r="3"><c r="A3"><v>2</v></c></row><row r="4"><c r="A4"><v>1</v></c></row>"#;
    let sort = XlsxEdit::Sort(SortEdit {
        sheet_id: 1,
        range: r("A1:B4"),
        owner: FilterOwner::Worksheet,
        keys: vec![SortKey {
            col_offset: 0,
            descending: false,
        }],
        has_header: true,
        case_sensitive: false,
    });
    let (out, trace) = deferred(&mut book(rows, ""), &[num("D1", 7.), sort]);
    out.unwrap();
    let sorted = TraceEvent::Sorted {
        index: 2,
        sheet_id: 1,
        range: r("A2:B4"),
        row_map: BTreeMap::from([(2, 4), (4, 2)]),
    };
    assert_eq!(trace.events, [sorted]);
}

#[test]
fn removed_validations_keep_their_old_positions() {
    let rules = dvs(&[
        dv("A1", "", ""),
        dv("A1:A2 C3", "", ""),
        dv("B1", "", ""),
        dv("C1:D1", "", ""),
    ]);
    let delete = |sheet_id| AxisEdit::Delete {
        sheet_id,
        at: 1,
        count: 1,
    };
    for (edit, removed, left) in [
        (clear("A1:B1"), vec![1, 3], vec!["A2 C3", "C1:D1"]),
        (XlsxEdit::Rows(delete(1)), vec![1, 3, 4], vec!["A1 C2"]),
        (
            XlsxEdit::Columns(delete(1)),
            vec![1],
            vec!["B3", "A1", "B1:C1"],
        ),
        (clear("Z9"), vec![], vec!["A1", "A1:A2 C3", "B1", "C1:D1"]),
    ] {
        let mut wb = book("", &rules);
        let (out, trace) = deferred(&mut wb, &[num("F9", 1.), edit]);
        out.unwrap();
        let expected = (!removed.is_empty()).then_some(TraceEvent::ValidationsRemoved {
            index: 2,
            sheet_id: 1,
            rules: removed,
        });
        assert_eq!(trace.events, Vec::from_iter(expected));
        let ranges: Vec<_> = (wb.data_validations(1).unwrap().iter())
            .map(|rule| {
                let refs = rule.ranges.iter().map(|r| match r.is_single() {
                    true => r.start.to_a1(),
                    false => format!("{}:{}", r.start, r.end),
                });
                refs.collect::<Vec<_>>().join(" ")
            })
            .collect();
        assert_eq!(ranges, left);
    }
}

#[cfg(feature = "calc")]
mod calc {
    use super::*;
    use bitefoundry_xlsx::calc::CalcSession;

    fn formula(a: &str, f: &str) -> XlsxEdit {
        set(a, EditValue::Formula(f.into()))
    }

    /// Evaluates in a session and commits, as an interactive caller does.
    fn immediate(wb: &mut XlsxWorkbook, edits: &[XlsxEdit]) -> (Result<(), XlsxError>, EditTrace) {
        let (mut trace, opts) = (EditTrace::default(), EditOptions::default());
        let mut session = CalcSession::open(wb).unwrap();
        let out = session
            .apply_edits_and_evaluate_traced(wb, edits, opts, &mut trace)
            .and_then(|diff| wb.apply_in_memory_traced(edits, &diff, opts, &mut trace));
        (out.map(drop), trace)
    }

    fn cell(a: &str) -> Option<FailureKey> {
        let coord = c(a);
        Some(FailureKey::Cell { sheet_id: 1, coord })
    }

    fn rule(id: &str) -> Option<FailureKey> {
        Some(FailureKey::Validation {
            sheet_id: 1,
            id: id.into(),
        })
    }

    #[test]
    fn array_overlap_names_the_edit_even_when_the_batch_covers_the_array() {
        let rows = r#"<row r="1"><c r="C1"><f t="array" ref="C1:C2">B1:B2+1</f><v>1</v></c></row><row r="2"><c r="C2"><v>1</v></c></row>"#;
        let (d1, c1, c2) = (num("D1", 7.), clear("C1"), num("C2", 7.));
        for (edits, at) in [
            (vec![d1.clone(), clear("B2:D2")], 2),
            (vec![clear("B2:D2"), d1.clone()], 1),
            (vec![d1.clone(), c1.clone(), c2.clone()], 2),
            (vec![c1, d1, c2], 1),
        ] {
            let mut wb = book(rows, "");
            assert_eq!(index(immediate(&mut wb, &edits).0), at);
            let plain = CalcSession::open(&wb)
                .unwrap()
                .apply_edits_and_evaluate(&wb, &edits);
            assert!(matches!(plain, Err(XlsxError::ArrayFormulaOverlap { .. })));
        }
        // Valid edits still give the real calculation.
        let mut wb = book("", "");
        immediate(&mut wb, &[num("B1", 7.), formula("A1", "B1+1")])
            .0
            .unwrap();
        let value = wb.get_cell("Sheet1", c("A1")).unwrap().value;
        assert_eq!(value, CellValue::Number(8.));
    }

    #[test]
    fn spill_failures_show_the_cell_and_key_the_anchor() {
        let format = XlsxEdit::Format {
            sheet_id: 1,
            range: r("F1"),
            patch: StylePatch {
                bold: PatchField::Set(true),
                ..Default::default()
            },
        };
        for staged in [false, true] {
            let edits = |f: &str| {
                let mut edits = vec![num("D1", 7.), formula("A1", f)];
                edits.extend(staged.then(|| format.clone()));
                edits
            };
            let failing = edits("IF(SEQUENCE(2)=2,SHEETS(B2),1)");
            let (out, trace) = immediate(&mut book("", ""), &failing);
            assert!(
                matches!(&out, Err(XlsxError::UncomputableFormula { sheet, coord, .. }) if sheet == "Sheet1" && coord == "A2"),
                "{out:?}"
            );
            assert_eq!(trace.failure, cell("A1"));
            deferred(&mut book("", ""), &failing).0.unwrap();

            let invalid = edits("IF(SEQUENCE(2)=2,CHAR(31),1)");
            let (out, trace) = immediate(&mut book("", ""), &invalid);
            assert!(
                matches!(&out, Err(XlsxError::InvalidXmlChar { address, code_point: 31 }) if address == "A2"),
                "{out:?}"
            );
            assert_eq!(trace.failure, cell("A1"));
            deferred(&mut book("", ""), &invalid).0.unwrap();

            let valid = edits("IF(SEQUENCE(2)=2,CHAR(10),1)");
            let (out, trace) = immediate(&mut book("", ""), &valid);
            out.unwrap();
            assert_eq!(trace, EditTrace::default());
        }
    }

    #[test]
    fn rule_errors_key_the_rule_and_false_keeps_the_input() {
        let whole = r#"type="whole" operator="greaterThan""#;
        let custom = r#"type="custom""#;
        let f = |s: &str| format!("<formula1>{}</formula1>", s.replace('>', "&gt;"));
        // B2 is blank. The first rule never applies, so the failing one is dv:2.
        let wb = |attrs, body: &str| {
            let rules = dvs(&[dv("A1", whole, &f("0")), dv("C3", attrs, body)]);
            let target = r#"<row r="3"><c r="C3" s="1"/></row>"#;
            let protected = format!(r#"<sheetProtection sheet="1"/>{rules}"#);
            book(target, &protected)
        };
        let input = [num("C3", 1.)];
        for run in [immediate, deferred] {
            for (attrs, formula) in [
                (whole, "SHEETS(B2)"),
                (whole, "1/B2"),
                (custom, "SHEETS(B2)>0"),
                (custom, "1/B2>0"),
                (custom, "NOSUCHFN(B2)"),
                (custom, "NA()"),
                (custom, "C3>"),
            ] {
                let (out, trace) = run(&mut wb(attrs, &f(formula)), &input);
                let err = out.unwrap_err();
                assert_eq!(trace.failure, rule("dv:2"), "{formula}: {err}");
                assert!(!matches!(err, XlsxError::ValidationFailed { .. }));
                assert!(!err.to_string().contains(formula), "{err}");
            }
            let (out, trace) = run(&mut wb(custom, ""), &input);
            assert!(out
                .unwrap_err()
                .to_string()
                .contains("missing custom predicate"));
            assert_eq!(trace.failure, rule("dv:2"));

            for (attrs, formula) in [(custom, "C3<0"), (whole, "SUM(5,1)"), (whole, "9")] {
                let formula = formula.replace('<', "&lt;");
                let (out, trace) = run(&mut wb(attrs, &f(&formula)), &input);
                assert!(matches!(
                    out,
                    Err(XlsxError::ValidationFailed { index: 1, .. })
                ));
                assert_eq!(trace.failure, None);
            }
            for (attrs, formula) in [(custom, "C3>0"), (whole, "SUM(B1:B2)"), (whole, "1/(B2+2)")] {
                run(&mut wb(attrs, &f(formula)), &input).0.unwrap();
            }
            // A warning still lets the input through.
            let warning = r#"type="custom" errorStyle="warning""#;
            run(&mut wb(warning, &f("1/B2>0")), &input).0.unwrap();
        }
        // The rule is on a hidden cell, so its formula must not show anywhere.
        let rules = wb(custom, &f("C3>")).data_validations(1).unwrap();
        assert_eq!(rules[1].formula1, None);
        // Without a trace an error value rejects the input as before.
        let plain = wb(custom, &f("1/B2>0")).apply_edits_bytes(&input, EditOptions::default());
        assert!(matches!(plain, Err(XlsxError::ValidationFailed { .. })));
    }

    #[test]
    fn untraced_sessions_keep_the_plain_link_error() {
        let rows = r#"<row r="1"><c r="B1" s="1"/></row>"#;
        let rules = dvs(&[dv("D1", r#"type="whole""#, "<formula1>1</formula1>")]);
        let after = format!(
            r#"<sheetProtection sheet="1" formatCells="0"/>{rules}<hyperlinks><hyperlink ref="B1" location="Sheet1!A1"/></hyperlinks>"#
        );
        let mut wb = book(rows, &after);
        let edits = [clear("B1")];
        let plain = CalcSession::open(&wb)
            .unwrap()
            .apply_edits_and_evaluate(&wb, &edits);
        assert!(
            matches!(plain, Err(XlsxError::ProtectedSheet { .. })),
            "{plain:?}"
        );
        assert_eq!(index(immediate(&mut wb, &edits).0), 1);
    }

    #[test]
    fn rules_the_engine_does_not_accept_are_keyed() {
        let whole = r#"type="whole" operator="greaterThan""#;
        let between = r#"type="whole" operator="between""#;
        let one = "<formula1>1</formula1>";
        let empty = "<formula1></formula1>";
        // dv:1 also needs the engine and is fine, so the key is not just the first rule.
        for (attrs, body) in [
            (whole, empty.to_owned()),
            (between, format!("{one}<formula2></formula2>")),
            (r#"type="list""#, empty.to_owned()),
            (r#"type="custom""#, empty.to_owned()),
        ] {
            let rules = dvs(&[
                dv("C3", whole, "<formula1>SUM(0,0)</formula1>"),
                dv("C3", attrs, &body),
            ]);
            for run in [immediate, deferred] {
                let (out, trace) = run(&mut book("", &rules), &[num("C3", 1.)]);
                let err = out.unwrap_err();
                assert_eq!(trace.failure, rule("dv:2"), "{attrs} {body}: {err}");
                assert!(!matches!(err, XlsxError::ValidationFailed { .. }));
            }
        }

        let upsert = XlsxEdit::Validation(ValidationEdit::Upsert {
            sheet_id: 1,
            rule: DataValidationRule {
                id: String::new(),
                ranges: vec![r("C3")],
                kind: ValidationKind::Whole,
                operator: Some(ValidationOp::GreaterThan),
                formula1: Some(String::new()),
                formula2: None,
                allow_blank: false,
                show_dropdown: true,
                show_input_message: false,
                prompt_title: None,
                prompt: None,
                show_error_message: true,
                error_title: None,
                error: None,
                error_style: ValidationAlert::Stop,
            },
        });
        let ext = r#"<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="whole" operator="greaterThan"><x14:formula1><xm:f></xm:f></x14:formula1><xm:sqref>C3</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;
        for run in [immediate, deferred] {
            let edits = [upsert.clone(), num("C3", 1.)];
            let (out, trace) = run(&mut book("", ""), &edits);
            let err = out.unwrap_err();
            assert_eq!(trace.failure, rule("dv:1"), "{err}");
            assert!(
                err.to_string().contains("invalid validation formula"),
                "{err}"
            );
            let (out, trace) = run(&mut book("", ext), &[num("C3", 1.)]);
            let err = out.unwrap_err();
            assert_eq!(trace.failure, rule("dvx:1"), "{err}");
        }
    }

    #[test]
    fn rule_keys_follow_removals_and_keep_extension_rules_apart() {
        let above = |id: &str, a: &str, formula: &str| {
            let rule = DataValidationRule {
                id: id.into(),
                ranges: vec![r(a)],
                kind: ValidationKind::Whole,
                operator: Some(ValidationOp::GreaterThan),
                formula1: Some(formula.into()),
                formula2: None,
                allow_blank: false,
                show_dropdown: true,
                show_input_message: false,
                prompt_title: None,
                prompt: None,
                show_error_message: true,
                error_title: None,
                error: None,
                error_style: ValidationAlert::Stop,
            };
            XlsxEdit::Validation(ValidationEdit::Upsert { sheet_id: 1, rule })
        };
        let edits = [
            above("", "A1", "0"),
            above("", "C3", "SHEETS(B2)"),
            clear("A1"),
            num("C3", 1.),
        ];
        for run in [immediate, deferred] {
            let (out, trace) = run(&mut book("", ""), &edits);
            out.unwrap_err();
            assert_eq!(trace.failure, rule("dv:1"));
            let removed = TraceEvent::ValidationsRemoved {
                index: 3,
                sheet_id: 1,
                rules: vec![1],
            };
            assert_eq!(trace.events, [removed]);
        }

        let ext = r#"<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="whole" operator="greaterThan"><x14:formula1><xm:f>SHEETS(B2)</xm:f></x14:formula1><xm:sqref>C3</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;
        let rules = dvs(&[dv("A1", r#"type="whole""#, "<formula1>1</formula1>")]) + ext;
        for run in [immediate, deferred] {
            let (out, trace) = run(&mut book("", &rules), &[num("C3", 1.)]);
            out.unwrap_err();
            assert_eq!(trace.failure, rule("dvx:1"));
        }
    }

    #[test]
    fn sort_is_traced_when_the_calculation_after_it_fails() {
        let sort = XlsxEdit::Sort(SortEdit {
            sheet_id: 1,
            range: r("A1:B2"),
            owner: FilterOwner::Worksheet,
            keys: vec![SortKey {
                col_offset: 0,
                descending: false,
            }],
            has_header: false,
            case_sensitive: false,
        });
        let edits = [
            num("A1", 2.),
            num("A2", 1.),
            formula("B1", "IF($D$1=7,SHEETS($D$2),1)"),
            formula("B2", "1+1"),
            sort,
            num("D1", 7.),
        ];
        let (out, trace) = immediate(&mut book("", ""), &edits);
        out.unwrap_err();
        assert_eq!(trace.failure, cell("B2"));
        let sorted = TraceEvent::Sorted {
            index: 5,
            sheet_id: 1,
            range: r("A1:B2"),
            row_map: BTreeMap::from([(1, 2), (2, 1)]),
        };
        assert_eq!(trace.events, [sorted]);
    }
}
