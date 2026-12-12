//! v0.5.0 table operations: grid footprints, cell styling, rectangular merge and split.

use bitefoundry_docx::{
    resolve_table_footprints, BodyBlock, BorderSpec, CellBorders, CellFootprint, CellVAlign,
    DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent, PropChange, TableData,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::Path;

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const T1: &str = "/body/tbl[1]";
const W1: &str = r#"<w:tcW w:w="1000" w:type="dxa"/>"#;
const W2: &str = r#"<w:tcW w:w="2000" w:type="dxa"/>"#;
const RED: &str = r#"<w:shd w:val="clear" w:color="auto" w:fill="FF0000"/>"#;
const CONT: &str = "<w:vMerge/>";
const RESTART: &str = r#"<w:vMerge w:val="restart"/>"#;
const SPAN2: &str = r#"<w:gridSpan w:val="2"/>"#;

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// `contract_kr.docx` with its body replaced by `inner`.
fn doc(inner: &str) -> DocxDocument {
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../bitefoundry-opc/tests/fixtures/contract_kr.docx");
    let xml = format!("{HEAD}<w:document {NS}><w:body>{inner}<w:sectPr/></w:body></w:document>");
    let mut patch = PackagePatch::default();
    patch.replace("word/document.xml", xml.into_bytes());
    let package = OpcPackage::open(fixture).unwrap();
    open_bytes(package.save_patched_to_bytes(&patch).unwrap())
}

/// Applies `edits`; returns the new main part and the reopened document.
fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> (String, DocxDocument) {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    let after = open_bytes(bytes);
    let xml = String::from_utf8(after.read_part_bytes(after.main_part()).unwrap()).unwrap();
    (xml, after)
}

fn invalid(doc: &DocxDocument, edit: DocEdit) -> String {
    match doc.apply_edits_bytes(&[edit], &EditOptions::default()) {
        Err(DocxError::InvalidEdit(message)) => message,
        other => panic!("expected InvalidEdit, got {:?}", other.map(|o| o.1)),
    }
}

fn table(doc: &DocxDocument, path: &str) -> TableData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Table(t) => t,
        other => panic!("{path}: {other:?}"),
    }
}

fn p(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn tc(props: &str, inner: &str) -> String {
    format!("<w:tc><w:tcPr>{props}</w:tcPr>{inner}</w:tc>")
}

fn tbl(cols: usize, rows: &[String]) -> String {
    let grid = r#"<w:gridCol w:w="1000"/>"#.repeat(cols);
    let rows: String = rows.iter().map(|r| format!("<w:tr>{r}</w:tr>")).collect();
    format!("<w:tbl><w:tblPr/><w:tblGrid>{grid}</w:tblGrid>{rows}</w:tbl>")
}

/// A table of unmerged cells holding `r{row}c{col}`.
fn plain(rows: usize, cols: usize) -> String {
    let row = |r| {
        (1..=cols)
            .map(|c| tc(W1, &p(&format!("r{r}c{c}"))))
            .collect()
    };
    tbl(cols, &(1..=rows).map(row).collect::<Vec<String>>())
}

fn merge(start_row: usize, start_col: usize, end_row: usize, end_col: usize) -> DocEdit {
    DocEdit::TableMergeCells {
        table_path: T1.to_string(),
        start_row,
        start_col,
        end_row,
        end_col,
    }
}

fn split(row: usize, col: usize) -> DocEdit {
    DocEdit::TableSplitCell {
        table_path: T1.to_string(),
        row,
        col,
    }
}

fn style(
    cell_path: &str,
    shading: PropChange<String>,
    v_align: PropChange<CellVAlign>,
    borders: Option<CellBorders>,
) -> DocEdit {
    DocEdit::TableStyleCell {
        cell_path: cell_path.to_string(),
        shading,
        v_align,
        borders: borders.map(Box::new),
        margins: None,
        text_direction: None,
        no_wrap: None,
    }
}

fn border(style: &str, size: Option<u32>, color: Option<&str>) -> Option<BorderSpec> {
    Some(BorderSpec {
        style: style.to_string(),
        size_eighths_pt: size,
        color: color.map(str::to_string),
    })
}

/// `(col_start, col_span, row_start, row_span)` of every footprint.
fn shape(table: &TableData) -> Vec<(usize, usize, usize, usize)> {
    let quad = |f: CellFootprint| (f.col_start, f.col_span, f.row_start, f.row_span);
    resolve_table_footprints(table)
        .into_iter()
        .map(quad)
        .collect()
}

/// Footprints of an unmerged `rows` x `cols` grid.
fn unit_grid(rows: usize, cols: usize) -> Vec<(usize, usize, usize, usize)> {
    let cells = (0..rows).flat_map(|r| (0..cols).map(move |c| (c, 1, r, 1)));
    cells.collect()
}

// ---- footprints ----

#[test]
fn footprints_follow_grid_before_spans_and_vertical_chains() {
    let one = p("x");
    let rows = [
        tc(RESTART, &one) + &tc(SPAN2, &one),
        tc(CONT, &one) + &tc("", &one) + &tc("", &one),
        format!(
            r#"<w:trPr><w:gridBefore w:val="1"/></w:trPr>{}"#,
            tc(CONT, &one)
        ),
    ];
    let t = table(&doc(&tbl(3, &rows)), T1);
    let found = resolve_table_footprints(&t);
    assert_eq!(found.len(), 5);
    assert_eq!(
        found[0],
        CellFootprint {
            physical_row: 0,
            physical_col: 0,
            col_start: 0,
            col_span: 1,
            row_start: 0,
            row_span: 2,
        }
    );
    // the last row's continuation sits under a plain cell: it stays a cell of its own
    assert_eq!(
        shape(&t),
        [
            (0, 1, 0, 2),
            (1, 2, 0, 1),
            (1, 1, 1, 1),
            (2, 1, 1, 1),
            (1, 1, 2, 1)
        ]
    );
    assert_eq!((found[4].physical_row, found[4].physical_col), (2, 0));
}

// ---- style ----

#[test]
fn style_sets_shading_valign_and_borders_in_schema_order() {
    let props = format!(r#"{W1}<w:noWrap/><w:hideMark/>"#);
    let source = doc(&tbl(1, &[tc(&props, &p("a"))]));
    let borders = CellBorders {
        top: border("single", Some(8), Some("00ff00")),
        inside_h: border("dashed", None, Some("auto")),
        inside_v: border("double", Some(4), None),
        ..CellBorders::default()
    };
    let edit = style(
        "/body/tbl[1]/tr[1]/tc[1]",
        PropChange::Set("#ff0000".to_string()),
        PropChange::Set(CellVAlign::Center),
        Some(borders.clone()),
    );
    let (xml, after) = apply(&source, &[edit]);
    let want = concat!(
        r#"<w:tcBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="00FF00"/>"#,
        r#"<w:insideH w:val="dashed" w:space="0" w:color="auto"/>"#,
        r#"<w:insideV w:val="double" w:sz="4" w:space="0"/></w:tcBorders>"#,
    );
    let want = format!(
        r#"<w:tcPr>{W1}{want}{RED}<w:noWrap/><w:vAlign w:val="center"/><w:hideMark/></w:tcPr>"#
    );
    assert!(xml.contains(&want), "{xml}");
    let cell = &table(&after, T1).rows[0].cells[0];
    assert_eq!(cell.shading.as_deref(), Some("FF0000"));
    assert_eq!(cell.v_align, Some(CellVAlign::Center));
    let read = cell.borders.as_ref().unwrap();
    assert_eq!(read.top, border("single", Some(8), Some("00FF00")));
    assert_eq!(read.inside_h, borders.inside_h);
    assert_eq!(read.inside_v, borders.inside_v);
}

#[test]
fn style_keep_preserves_and_clear_removes() {
    let left = r#"<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>"#;
    let props = format!(r#"{W1}<w:tcBorders>{left}</w:tcBorders>{RED}<w:vAlign w:val="bottom"/>"#);
    let source = doc(&tbl(1, &[tc(&props, &p("a"))]));
    let path = "/body/tbl[1]/tr[1]/tc[1]";

    // all `Keep` and no borders: the part is untouched
    let (xml, _) = apply(
        &source,
        &[style(path, PropChange::Keep, PropChange::Keep, None)],
    );
    assert!(xml.contains(&format!("<w:tcPr>{props}</w:tcPr>")));

    // a new edge joins the existing one; shading and alignment stay
    let top = CellBorders {
        top: border("single", None, None),
        ..CellBorders::default()
    };
    let (xml, after) = apply(
        &source,
        &[style(path, PropChange::Keep, PropChange::Keep, Some(top))],
    );
    let both = format!(r#"<w:tcBorders><w:top w:val="single" w:space="0"/>{left}</w:tcBorders>"#);
    assert!(xml.contains(&format!(
        r#"<w:tcPr>{W1}{both}{RED}<w:vAlign w:val="bottom"/></w:tcPr>"#
    )));
    assert_eq!(
        table(&after, T1).rows[0].cells[0].v_align,
        Some(CellVAlign::Bottom)
    );

    let (xml, after) = apply(
        &source,
        &[style(path, PropChange::Clear, PropChange::Clear, None)],
    );
    assert!(xml.contains(&format!(
        "<w:tcPr>{W1}<w:tcBorders>{left}</w:tcBorders></w:tcPr>"
    )));
    let cell = &table(&after, T1).rows[0].cells[0];
    assert_eq!((cell.shading.as_deref(), cell.v_align), (None, None));
}

#[test]
fn style_reaches_cells_without_tcpr_and_in_nested_tables() {
    let nested = tbl(1, &[format!("<w:tc>{}</w:tc>", p("in"))]);
    let outer = format!("<w:tc>{nested}<w:p/></w:tc><w:tc/>");
    let source = doc(&tbl(2, &[outer]));
    let set = || PropChange::Set("00FF00".to_string());
    let green = r#"<w:shd w:val="clear" w:color="auto" w:fill="00FF00"/>"#;

    let inner_path = "/body/tbl[1]/tr[1]/tc[1]/tbl[1]/tr[1]/tc[1]";
    let (xml, after) = apply(&source, &[style(inner_path, set(), PropChange::Keep, None)]);
    assert!(xml.contains(&format!("<w:tc><w:tcPr>{green}</w:tcPr>{}</w:tc>", p("in"))));
    // the outer cell that holds the nested table got nothing
    assert_eq!(xml.matches("<w:shd ").count(), 1);
    assert_eq!(table(&after, T1).rows[0].cells[0].shading, None);

    let (xml, _) = apply(
        &source,
        &[style(
            "/body/tbl[1]/tr[1]/tc[2]",
            set(),
            PropChange::Keep,
            None,
        )],
    );
    assert!(xml.contains(&format!(
        "<w:tc><w:tcPr>{green}</w:tcPr><w:p/></w:tc></w:tr>"
    )));
}

#[test]
fn style_rejects_bad_targets_and_values() {
    let source = doc(&plain(1, 1));
    let path = "/body/tbl[1]/tr[1]/tc[1]";
    invalid(&source, style(T1, PropChange::Keep, PropChange::Keep, None));
    invalid(
        &source,
        style(
            path,
            PropChange::Set("red".to_string()),
            PropChange::Keep,
            None,
        ),
    );
    let bad_color = CellBorders {
        left: border("single", None, Some("12345")),
        ..CellBorders::default()
    };
    invalid(
        &source,
        style(path, PropChange::Keep, PropChange::Keep, Some(bad_color)),
    );
    let bad_style = CellBorders {
        right: border("sin\u{1}gle", None, None),
        ..CellBorders::default()
    };
    invalid(
        &source,
        style(path, PropChange::Keep, PropChange::Keep, Some(bad_style)),
    );
    let missing = style(
        "/body/tbl[1]/tr[1]/tc[2]",
        PropChange::Keep,
        PropChange::Keep,
        None,
    );
    let err = source.apply_edits_bytes(&[missing], &EditOptions::default());
    assert!(matches!(err, Err(DocxError::TargetNotFound(_))));
}

// ---- merge ----

#[test]
fn merge_horizontal_joins_cells_and_content() {
    let (xml, after) = apply(&doc(&plain(2, 3)), &[merge(1, 1, 1, 2)]);
    let master = tc(&format!("{W2}{SPAN2}"), &(p("r1c1") + &p("r1c2")));
    assert!(xml.contains(&format!("<w:tr>{master}{}</w:tr>", tc(W1, &p("r1c3")))));
    // the grid and the other row are untouched
    assert_eq!(xml.matches("<w:gridCol ").count(), 3);
    assert!(xml.contains(&tc(W1, &p("r2c1"))));
    let t = table(&after, T1);
    assert_eq!(t.grid_cols_dxa, [1000, 1000, 1000]);
    assert_eq!(
        shape(&t),
        [
            (0, 2, 0, 1),
            (2, 1, 0, 1),
            (0, 1, 1, 1),
            (1, 1, 1, 1),
            (2, 1, 1, 1)
        ]
    );
}

#[test]
fn merge_vertical_restarts_then_continues() {
    let (xml, after) = apply(&doc(&plain(3, 2)), &[merge(1, 2, 3, 2)]);
    let content = p("r1c2") + &p("r2c2") + &p("r3c2");
    let master = tc(&format!("{W1}{RESTART}"), &content);
    assert!(xml.contains(&format!("<w:tr>{}{master}</w:tr>", tc(W1, &p("r1c1")))));
    let cont = tc(&format!("{W1}{CONT}"), "<w:p/>");
    for r in [2, 3] {
        let first = tc(W1, &p(&format!("r{r}c1")));
        assert!(xml.contains(&format!("<w:tr>{first}{cont}</w:tr>")));
    }
    assert_eq!(
        shape(&table(&after, T1)),
        [(0, 1, 0, 1), (1, 1, 0, 3), (0, 1, 1, 1), (0, 1, 2, 1)]
    );
}

#[test]
fn merge_rectangle_keeps_every_block_and_the_master_look() {
    let styled = concat!(
        r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r></w:p>"#,
        r#"<w:p><w:bookmarkStart w:id="7" w:name="mark"/><w:bookmarkEnd w:id="7"/></w:p>"#,
        "<w:p><w:r><w:t>second</w:t></w:r></w:p>",
    );
    let empty = r#"<w:p><w:pPr><w:jc w:val="right"/></w:pPr></w:p>"#;
    let nested = tbl(1, &[tc(W1, &p("deep"))]) + "<w:p/>";
    let rows = [
        tc(
            &format!(r#"{W1}{RED}<w:vAlign w:val="center"/>"#),
            &p("head"),
        ) + &tc(W1, styled),
        tc(W1, empty) + &tc(W1, &nested),
        tc(W1, &p("r3c1")) + &tc(W1, &p("r3c2")),
    ];
    let (xml, after) = apply(&doc(&tbl(2, &rows)), &[merge(1, 1, 2, 2)]);
    let props = format!(r#"{W2}{SPAN2}{RESTART}{RED}<w:vAlign w:val="center"/>"#);
    let master = tc(&props, &format!("{}{styled}{nested}", p("head")));
    assert!(xml.contains(&format!("<w:tr>{master}</w:tr>")), "{xml}");
    let cont = tc(&format!("{W2}{SPAN2}{CONT}"), "<w:p/>");
    assert!(xml.contains(&format!("<w:tr>{cont}</w:tr>")));
    assert!(!xml.contains(empty));

    let t = table(&after, T1);
    assert_eq!(shape(&t), [(0, 2, 0, 2), (0, 1, 2, 1), (1, 1, 2, 1)]);
    let master = &t.rows[0].cells[0];
    assert_eq!(master.shading.as_deref(), Some("FF0000"));
    let tables = |b: &&BodyBlock| matches!(b, BodyBlock::Table(_));
    assert_eq!(master.blocks.iter().filter(tables).count(), 1);
    assert_eq!(master.blocks.len(), 6);
}

#[test]
fn merge_ignores_merged_cells_outside_and_absorbs_those_inside() {
    let rows = [
        tc(W1, &p("a")) + &tc(W1, &p("b")) + &tc(W1, &p("c")),
        tc(W1, &p("d")) + &tc(W1, &p("e")) + &tc(W1, &p("f")),
        tc(&format!("{W2}{SPAN2}"), &p("wide")) + &tc(W1, &p("i")),
    ];
    let source = doc(&tbl(3, &rows));
    let (_, after) = apply(&source, &[merge(1, 2, 2, 3)]);
    assert_eq!(
        shape(&table(&after, T1)),
        [
            (0, 1, 0, 1),
            (1, 2, 0, 2),
            (0, 1, 1, 1),
            (0, 2, 2, 1),
            (2, 1, 2, 1)
        ]
    );

    let (xml, after) = apply(&source, &[merge(2, 1, 3, 3)]);
    assert_eq!(
        shape(&table(&after, T1)),
        [(0, 1, 0, 1), (1, 1, 0, 1), (2, 1, 0, 1), (0, 3, 1, 2)]
    );
    let content = p("d") + &p("e") + &p("f") + &p("wide") + &p("i");
    assert!(xml.contains(&format!("{RESTART}</w:tcPr>{content}</w:tc>")));
}

#[test]
fn merge_rejects_partial_overlap_and_bad_ranges() {
    let rows = [
        tc(W1, &p("a")) + &tc(W1, &p("b")) + &tc(W1, &p("c")),
        tc(&format!("{W2}{SPAN2}"), &p("wide")) + &tc(W1, &p("f")),
        format!(
            r#"<w:trPr><w:gridBefore w:val="1"/></w:trPr>{}{}"#,
            tc(W1, &p("h")),
            tc(W1, &p("i"))
        ),
    ];
    let source = doc(&tbl(3, &rows));
    let partial = invalid(&source, merge(1, 2, 2, 3));
    assert!(partial.contains("row 2, column 1"), "{partial}");
    // the position `gridBefore` skips holds no cell
    invalid(&source, merge(2, 1, 3, 2));
    invalid(&source, merge(1, 1, 1, 1));
    invalid(&source, merge(2, 1, 1, 1));
    invalid(&source, merge(1, 3, 1, 2));
    invalid(&source, merge(0, 1, 1, 2));
    invalid(&source, merge(1, 2, 1, 4));
    invalid(&source, merge(3, 2, 4, 2));
    invalid(&source, merge(1, 1, usize::MAX, usize::MAX));
    let cell_path = DocEdit::TableMergeCells {
        table_path: "/body/tbl[1]/tr[1]/tc[1]".to_string(),
        start_row: 1,
        start_col: 1,
        end_row: 1,
        end_col: 2,
    };
    invalid(&source, cell_path);
    // nothing above stopped a merge that is whole
    apply(&source, &[merge(1, 1, 1, 3)]);
}

// ---- split ----

#[test]
fn split_horizontal_restores_single_cells() {
    let merged = tc(&format!("{W2}{SPAN2}{RED}"), &(p("one") + &p("two")));
    let source = doc(&tbl(2, &[merged, tc(W1, &p("c")) + &tc(W1, &p("d"))]));
    let (xml, after) = apply(&source, &[split(1, 2)]);
    let first = tc(&format!("{W1}{RED}"), &(p("one") + &p("two")));
    let second = tc(&format!("{W1}{RED}"), "<w:p/>");
    assert!(
        xml.contains(&format!("<w:tr>{first}{second}</w:tr>")),
        "{xml}"
    );
    assert_eq!(shape(&table(&after, T1)), unit_grid(2, 2));
}

#[test]
fn split_vertical_restores_single_cells() {
    let source = doc(&plain(3, 2));
    let (_, merged) = apply(&source, &[merge(1, 1, 3, 1)]);
    let (xml, after) = apply(&merged, &[split(3, 1)]);
    let content = p("r1c1") + &p("r2c1") + &p("r3c1");
    assert!(xml.contains(&format!("<w:tr>{}", tc(W1, &content))));
    assert_eq!(xml.matches(&tc(W1, "<w:p/>")).count(), 2);
    assert!(!xml.contains("<w:vMerge"));
    assert_eq!(shape(&table(&after, T1)), unit_grid(3, 2));
}

#[test]
fn split_rectangle_round_trips_through_merge() {
    let source = doc(&plain(3, 3));
    let (bytes, _) = source
        .apply_edits_bytes(&[merge(2, 2, 3, 3), split(3, 3)], &EditOptions::default())
        .unwrap();
    let after = open_bytes(bytes);
    let t = table(&after, T1);
    assert_eq!(shape(&t), unit_grid(3, 3));
    assert_eq!(t.grid_cols_dxa, [1000, 1000, 1000]);
    assert!(t.rows.iter().all(|r| r.cells.len() == 3));
    assert!(t
        .rows
        .iter()
        .flat_map(|r| &r.cells)
        .all(|c| c.grid_span == 1 && c.v_merge.is_none()));
    // the merged content stays in the top-left cell of the old range
    assert_eq!(t.rows[1].cells[1].blocks.len(), 4);
    assert_eq!(t.rows[2].cells[2].blocks.len(), 1);
    let xml = String::from_utf8(after.read_part_bytes(after.main_part()).unwrap()).unwrap();
    assert!(!xml.contains("<w:gridSpan") && !xml.contains("<w:vMerge"));
    assert_eq!(xml.matches(W1).count(), 9);
}

#[test]
fn split_rejects_unmerged_and_missing_cells() {
    let source = doc(&plain(2, 2));
    assert_eq!(invalid(&source, split(1, 1)), "cell is not merged");
    invalid(&source, split(0, 1));
    invalid(&source, split(3, 1));
}
