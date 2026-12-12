//! v0.10.0 tables: TableAddCol and TableDeleteCol on merged tables (gridSpan, vMerge, gridBefore,
//! gridAfter, rows left without cells, reclaimed images), TableAddRow inside a vertical merge and
//! as a tracked insertion, and SetTableProps, row heights and cell margins, text direction and
//! no-wrap with their readback.

use bitefoundry_docx::protection::check_edits_allowed;
use bitefoundry_docx::{
    resolve_table_footprints, BorderSpec, CellBorders, CellMargins, CellVAlign, DocEdit, DocTarget,
    DocumentProtection, DocxDocument, DocxError, EditOptions, GetContent, ParagraphAlign,
    PropChange, ProtectionKind, RevisionKind, RowHeight, RowHeightRule, TableData, TableLook,
    TextDirection,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";
const MAIN: &str = "word/document.xml";
const MAIN_RELS: &str = "word/_rels/document.xml.rels";
const SECT: &str = "<w:sectPr/>";
const T1: &str = "/body/tbl[1]";
const OURS: &str = r#"w:author="me" w:date="2026-02-02T00:00:00Z""#;
const RESTART: &str = r#"<w:vMerge w:val="restart"/>"#;
const CONT: &str = "<w:vMerge/>";
const SPAN2: &str = r#"<w:gridSpan w:val="2"/>"#;

/// A document whose body is body followed by a section; image n of images is a media part the
/// main part relates to as rId{n}.
fn doc(body: &str, images: &[usize]) -> DocxDocument {
    let files: Vec<String> = images.iter().map(|n| media(*n)).collect();
    let overrides: String = files
        .iter()
        .map(|f| format!(r#"<Override PartName="/{f}" ContentType="image/png"/>"#))
        .collect();
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>{overrides}</Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels: String = images
        .iter()
        .map(|n| {
            format!(r#"<Relationship Id="rId{n}" Type="{REL}/image" Target="media/image{n}.png"/>"#)
        })
        .collect();
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {NS}><w:body>{body}{SECT}</w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        (MAIN_RELS, rels.as_bytes()),
        (MAIN, main.as_bytes()),
    ];
    parts.extend(files.iter().map(|f| (f.as_str(), b"png".as_slice())));
    open(OpcPackage::create(&parts).unwrap().source_bytes().to_vec())
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn media(n: usize) -> String {
    format!("word/media/image{n}.png")
}

fn part(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

/// The blocks of the body, without the section.
fn body(doc: &DocxDocument) -> String {
    let main = part(doc, MAIN);
    let (from, to) = (
        main.find("<w:body>").unwrap() + 8,
        main.rfind(SECT).unwrap(),
    );
    main[from..to].to_string()
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

/// A paragraph holding one inline picture whose blip embeds image n.
fn picture(n: usize) -> String {
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:extent cx="10" cy="10"/><wp:docPr id="{n}" name="p"/><a:graphic xmlns:a="{DML}/main"><a:graphicData uri="{DML}/picture"><pic:pic xmlns:pic="{DML}/picture"><pic:blipFill><a:blip r:embed="rId{n}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    )
}

/// A cell with the properties props (the inside of its <w:tcPr>) holding the blocks inner.
fn tc(props: &str, inner: &str) -> String {
    match props {
        "" => format!("<w:tc>{inner}</w:tc>"),
        props => format!("<w:tc><w:tcPr>{props}</w:tcPr>{inner}</w:tc>"),
    }
}

/// A row: trpr is the inside of its <w:trPr>.
fn tr(trpr: &str, cells: &[String]) -> String {
    let trpr = match trpr {
        "" => String::new(),
        trpr => format!("<w:trPr>{trpr}</w:trPr>"),
    };
    format!("<w:tr>{trpr}{}</w:tr>", cells.concat())
}

/// A table of cols grid columns, each 1000 wide; tblpr is its whole <w:tblPr>.
fn tbl(tblpr: &str, cols: usize, rows: &[String]) -> String {
    let grid = r#"<w:gridCol w:w="1000"/>"#.repeat(cols);
    format!(
        "<w:tbl>{tblpr}<w:tblGrid>{grid}</w:tblGrid>{}</w:tbl>",
        rows.concat()
    )
}

fn tcw(width: u32) -> String {
    format!(r#"<w:tcW w:w="{width}" w:type="dxa"/>"#)
}

fn options(track: bool) -> EditOptions {
    EditOptions {
        author: "me".to_string(),
        timestamp_utc: Some("2026-02-02T00:00:00Z".to_string()),
        track_all_changes: track,
        ..EditOptions::default()
    }
}

/// Applies edits, recording them as tracked changes when track is set, and reopens the result.
fn run(doc: &DocxDocument, edits: &[DocEdit], track: bool) -> DocxDocument {
    let (bytes, outcome) = doc.apply_edits_bytes(edits, &options(track)).unwrap();
    assert_eq!(outcome.applied, edits.len());
    open(bytes)
}

fn plain(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    run(doc, edits, false)
}

fn fail(doc: &DocxDocument, edit: DocEdit) -> DocxError {
    match doc.apply_edits_bytes(&[edit], &options(false)) {
        Err(err) => err,
        Ok(_) => panic!("the edit went through"),
    }
}

fn table(doc: &DocxDocument) -> TableData {
    match doc.get(&DocTarget::parse(T1).unwrap()).unwrap() {
        GetContent::Table(t) => t,
        other => panic!("{other:?}"),
    }
}

/// (col_start, col_span, row_start, row_span) of every footprint.
fn shape(doc: &DocxDocument) -> Vec<(usize, usize, usize, usize)> {
    let found = resolve_table_footprints(&table(doc)).into_iter();
    found
        .map(|f| (f.col_start, f.col_span, f.row_start, f.row_span))
        .collect()
}

/// How many cells each row holds.
fn cells(doc: &DocxDocument) -> Vec<usize> {
    table(doc).rows.iter().map(|r| r.cells.len()).collect()
}

fn add_col(at_col: Option<usize>) -> DocEdit {
    DocEdit::TableAddCol {
        table_path: T1.to_string(),
        at_col,
    }
}

fn delete_col(col: usize) -> DocEdit {
    DocEdit::TableDeleteCol {
        table_path: T1.to_string(),
        col,
    }
}

fn add_row(at_row: Option<usize>, cells: &[&str]) -> DocEdit {
    DocEdit::TableAddRow {
        table_path: T1.to_string(),
        at_row,
        cells: cells.iter().map(|c| c.to_string()).collect(),
    }
}

#[track_caller]
fn assert_reclaimed(doc: &DocxDocument, n: usize) {
    let file = format!("image{n}.png");
    assert!(doc.read_part_bytes(&media(n)).is_err(), "{file} is a part");
    assert!(!part(doc, MAIN_RELS).contains(&file), "{file} in .rels");
    assert!(!part(doc, "[Content_Types].xml").contains(&file));
}

#[track_caller]
fn assert_kept(doc: &DocxDocument, n: usize) {
    assert_eq!(doc.read_part_bytes(&media(n)).unwrap(), b"png");
    assert!(part(doc, MAIN_RELS).contains(&format!("image{n}.png")));
}

// ---- TableAddCol ----

/// Three grid columns: a 2x2 merge over columns 1-2, a row that skips column 1 and a row that
/// skips column 3.
fn merged() -> DocxDocument {
    let rows = [
        tr(
            "",
            &[
                tc(&format!("{SPAN2}{RESTART}"), &para("A")),
                tc("", &para("B")),
            ],
        ),
        tr(
            "",
            &[tc(&format!("{SPAN2}{CONT}"), "<w:p/>"), tc("", &para("C"))],
        ),
        tr(
            r#"<w:gridBefore w:val="1"/><w:wBefore w:w="1000" w:type="dxa"/>"#,
            &[tc("", &para("D")), tc("", &para("E"))],
        ),
        tr(
            r#"<w:gridAfter w:val="1"/><w:wAfter w:w="1000" w:type="dxa"/>"#,
            &[tc("", &para("F")), tc("", &para("G"))],
        ),
    ];
    doc(&tbl("<w:tblPr/>", 3, &rows), &[])
}

#[test]
fn a_column_inside_a_merge_widens_it_and_rows_that_skip_the_place_skip_one_more() {
    let source = merged();
    assert_eq!(
        shape(&source),
        [
            (0, 2, 0, 2),
            (2, 1, 0, 1),
            (2, 1, 1, 1),
            (1, 1, 2, 1),
            (2, 1, 2, 1),
            (0, 1, 3, 1),
            (1, 1, 3, 1)
        ]
    );
    let out = plain(&source, &[add_col(Some(2))]);
    let xml = body(&out);
    assert_eq!(table(&out).grid_cols_dxa, [750, 750, 750, 750]);
    // both rows of the merge span three columns now, and it is still one cell
    let wide = r#"<w:gridSpan w:val="3"/>"#;
    let head = format!("<w:tc><w:tcPr>{}{wide}{RESTART}</w:tcPr>", tcw(2250));
    let tail = format!("<w:tc><w:tcPr>{}{wide}{CONT}</w:tcPr>", tcw(2250));
    assert!(xml.contains(&head) && xml.contains(&tail), "{xml}");
    // the row that starts after column 1 starts one column later, the width it skips restated
    let skip = r#"<w:trPr><w:gridBefore w:val="2"/><w:wBefore w:w="1500" w:type="dxa"/></w:trPr>"#;
    assert!(xml.contains(skip), "{xml}");
    // the row whose cells lie around the place gets a cell there, and still skips its last column
    let fresh = format!(
        r#"<w:trPr><w:gridAfter w:val="1"/><w:wAfter w:w="750" w:type="dxa"/></w:trPr><w:tc><w:tcPr>{0}</w:tcPr>{1}</w:tc><w:tc><w:tcPr>{0}</w:tcPr><w:p/></w:tc><w:tc><w:tcPr>{0}</w:tcPr>{2}</w:tc></w:tr>"#,
        tcw(750),
        para("F"),
        para("G")
    );
    assert!(xml.contains(&fresh), "{xml}");
    assert_eq!(cells(&out), [2, 2, 2, 3]);
    assert_eq!(
        shape(&out),
        [
            (0, 3, 0, 2),
            (3, 1, 0, 1),
            (3, 1, 1, 1),
            (2, 1, 2, 1),
            (3, 1, 2, 1),
            (0, 1, 3, 1),
            (1, 1, 3, 1),
            (2, 1, 3, 1)
        ]
    );
}

#[test]
fn a_column_at_either_end_gets_plain_cells_or_extends_the_skip_there() {
    let source = merged();
    // first: the new cell looks like the merged one next to it but is no part of the merge
    let out = plain(&source, &[add_col(Some(1))]);
    let xml = body(&out);
    let first = format!(
        "<w:tr><w:tc><w:tcPr>{}</w:tcPr><w:p/></w:tc><w:tc><w:tcPr>{}{SPAN2}{RESTART}</w:tcPr>",
        tcw(750),
        tcw(1500)
    );
    assert!(xml.contains(&first), "{xml}");
    assert!(xml.contains(r#"<w:gridBefore w:val="2"/><w:wBefore w:w="1500" w:type="dxa"/>"#));
    assert_eq!(cells(&out), [3, 3, 2, 3]);
    assert_eq!(shape(&out)[1], (1, 2, 0, 2));

    // last: the row that skips the last column skips the new one too
    let out = plain(&source, &[add_col(None)]);
    let xml = body(&out);
    assert!(
        xml.contains(r#"<w:gridAfter w:val="2"/><w:wAfter w:w="1500" w:type="dxa"/>"#),
        "{xml}"
    );
    assert_eq!(cells(&out), [3, 3, 3, 2]);
    assert_eq!(table(&out).grid_cols_dxa.len(), 4);

    for bad in [
        add_col(Some(0)),
        add_col(Some(5)),
        delete_col(0),
        delete_col(4),
    ] {
        let err = fail(&source, bad.clone());
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{bad:?}: {err:?}");
    }
}

// ---- TableDeleteCol ----

/// Three grid columns; column 3 holds image 1 in row 1 and, as the only cell of row 3, image 2.
fn illustrated() -> DocxDocument {
    let rows = [
        tr("", &[tc(SPAN2, &para("A")), tc("", &picture(1))]),
        tr(
            "",
            &[tc("", &para("a")), tc("", &para("b")), tc("", &para("c"))],
        ),
        tr(
            r#"<w:gridBefore w:val="2"/><w:wBefore w:w="2000" w:type="dxa"/>"#,
            &[tc("", &picture(2))],
        ),
        tr(r#"<w:gridAfter w:val="1"/>"#, &[tc(SPAN2, &para("D"))]),
    ];
    doc(&tbl("<w:tblPr/>", 3, &rows), &[1, 2])
}

#[test]
fn deleting_a_column_removes_its_cells_the_row_left_empty_and_the_images_they_held() {
    let out = plain(&illustrated(), &[delete_col(3)]);
    let xml = body(&out);
    assert_eq!(table(&out).grid_cols_dxa, [1500, 1500]);
    // row 3 had its only cell in that column: the row is gone
    assert_eq!(cells(&out), [1, 2, 1]);
    assert!(
        !xml.contains("gridBefore") && !xml.contains("wBefore"),
        "{xml}"
    );
    // the last row skipped that column: it skips nothing now
    assert!(!xml.contains("gridAfter"), "{xml}");
    let wide = format!("<w:tc><w:tcPr>{}{SPAN2}</w:tcPr>", tcw(3000));
    assert_eq!(xml.matches(&wide).count(), 2, "{xml}");
    assert_eq!(
        shape(&out),
        [(0, 2, 0, 1), (0, 1, 1, 1), (1, 1, 1, 1), (0, 2, 2, 1)]
    );
    assert_reclaimed(&out, 1);
    assert_reclaimed(&out, 2);
}

#[test]
fn deleting_a_column_narrows_the_cells_that_span_it_and_the_skips_over_it() {
    let out = plain(&illustrated(), &[delete_col(1)]);
    let xml = body(&out);
    // a span of one column is no span
    assert!(!xml.contains("gridSpan"), "{xml}");
    assert_eq!(xml.matches(&tcw(1500)).count(), 6, "{xml}");
    let skip = r#"<w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="1500" w:type="dxa"/></w:trPr>"#;
    assert!(xml.contains(skip), "{xml}");
    assert!(xml.contains(r#"<w:gridAfter w:val="1"/>"#), "{xml}");
    assert_eq!(cells(&out), [2, 2, 1, 1]);
    assert_kept(&out, 1);
    assert_kept(&out, 2);

    // a skip of no column is no skip
    let out = plain(&illustrated(), &[delete_col(1), delete_col(1)]);
    let xml = body(&out);
    assert!(
        !xml.contains("gridBefore") && !xml.contains("wBefore"),
        "{xml}"
    );
    assert_eq!(table(&out).grid_cols_dxa, [3000]);
    // the last row lost its only cell with the second column
    assert_eq!(cells(&out), [1, 1, 1]);
}

#[test]
fn deleting_the_column_of_a_vertical_merge_takes_the_whole_merge() {
    let rows = [
        tr("", &[tc("", &para("x")), tc(RESTART, &para("M"))]),
        tr("", &[tc("", &para("y")), tc(CONT, "<w:p/>")]),
    ];
    let source = doc(&tbl("<w:tblPr/>", 2, &rows), &[]);
    let out = plain(&source, &[delete_col(2)]);
    assert!(!body(&out).contains("vMerge"));
    assert_eq!(shape(&out), [(0, 1, 0, 1), (0, 1, 1, 1)]);
    // the other column leaves the merge whole
    let out = plain(&source, &[delete_col(1)]);
    assert_eq!(shape(&out), [(0, 1, 0, 2)]);
}

#[test]
fn a_table_whose_every_row_loses_its_last_cell_goes_as_a_whole() {
    let rows = [tr(r#"<w:gridAfter w:val="1"/>"#, &[tc("", &picture(1))])];
    let source = doc(&tbl("", 2, &rows), &[1]);
    let out = plain(&source, &[delete_col(1)]);
    assert_eq!(body(&out), "<w:p/>");
    assert_reclaimed(&out, 1);
}

#[test]
fn column_edits_are_never_tracked_and_refuse_legacy_hmerge() {
    let out = run(&merged(), &[add_col(Some(2)), delete_col(1)], true);
    assert!(out.revisions().is_empty());
    assert_eq!(table(&out).grid_cols_dxa.len(), 3);

    let rows = [tr(
        "",
        &[
            tc(r#"<w:hMerge w:val="restart"/>"#, &para("a")),
            tc("<w:hMerge/>", "<w:p/>"),
        ],
    )];
    let legacy = doc(&tbl("", 2, &rows), &[]);
    for edit in [add_col(None), delete_col(1)] {
        let err = fail(&legacy, edit);
        assert!(
            matches!(&err, DocxError::MergedTableUnsupported { path, .. } if path == T1),
            "{err:?}"
        );
    }
}

// ---- TableAddRow ----

/// Two columns, the first one a vertical merge over both rows.
fn tall() -> DocxDocument {
    let rows = [
        tr("", &[tc(RESTART, &para("M")), tc("", &para("x"))]),
        tr("", &[tc(CONT, "<w:p/>"), tc("", &para("y"))]),
    ];
    doc(&tbl("<w:tblPr/>", 2, &rows), &[])
}

#[test]
fn a_row_added_inside_a_vertical_merge_continues_it() {
    let source = tall();
    let out = plain(&source, &[add_row(Some(2), &["", "new"])]);
    let xml = body(&out);
    let row = format!(
        r#"</w:tr><w:tr><w:tc><w:tcPr>{CONT}</w:tcPr><w:p/></w:tc><w:tc><w:p><w:r><w:t xml:space="preserve">new</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:tcPr>{CONT}"#
    );
    assert!(xml.contains(&row), "{xml}");
    assert_eq!(shape(&out)[0], (0, 1, 0, 3));
    // above the merge and below it the new row is no part of it
    for at in [Some(1), None] {
        let out = plain(&source, &[add_row(at, &[])]);
        assert_eq!(body(&out).matches("<w:vMerge").count(), 2);
        assert_eq!(table(&out).rows.len(), 3);
    }
}

#[test]
fn a_tracked_row_insertion_is_kept_by_accepting_it_and_removed_by_rejecting_it() {
    let source = tall();
    let pending = run(&source, &[add_row(Some(2), &["", "new"])], true);
    let xml = body(&pending);
    let rows: Vec<_> = pending.revisions().iter().collect();
    let row = rows.iter().find(|r| r.kind == RevisionKind::TableRowInsert);
    let row = row.expect("a row insertion").id.clone();
    let mark = format!(r#"<w:tr><w:trPr><w:ins w:id="{row}" {OURS}/></w:trPr>"#);
    assert!(xml.contains(&mark), "{xml}");
    let text = format!(
        r#"<w:p><w:ins w:id="{}" {OURS}><w:r><w:t xml:space="preserve">new</w:t></w:r></w:ins></w:p>"#,
        row.parse::<u64>().unwrap() + 1
    );
    assert!(xml.contains(&text), "{xml}");
    assert_eq!(rows.len(), 2, "{rows:?}");

    // rejected: the row goes with what it holds, and nothing else changed
    let reject = DocEdit::RejectRevision { id: row.clone() };
    let rejected = plain(&pending, &[reject]);
    assert_eq!(body(&rejected), body(&source));
    assert!(rejected.revisions().is_empty());
    assert_eq!(
        body(&plain(&pending, &[DocEdit::RejectAllRevisions])),
        body(&source)
    );

    // accepted: the row stays without its mark; its text is a revision of its own
    let accept = DocEdit::AcceptRevision { id: row };
    let kept = plain(&pending, &[accept]);
    assert_eq!(table(&kept).rows.len(), 3);
    assert!(!body(&kept).contains("<w:trPr><w:ins"));
    assert_eq!(kept.revisions().len(), 1);
    let clean = plain(&kept, &[DocEdit::AcceptAllRevisions]);
    let all = plain(&pending, &[DocEdit::AcceptAllRevisions]);
    for out in [&clean, &all] {
        let xml = body(out);
        assert!(!xml.contains("<w:ins") && xml.contains("new"), "{xml}");
        assert!(out.revisions().is_empty());
        assert_eq!(shape(out)[0], (0, 1, 0, 3));
    }
    assert_eq!(body(&clean), body(&all));
}

#[test]
fn tracked_changes_protection_takes_a_row_insertion_and_no_table_formatting() {
    let protection = DocumentProtection {
        kind: ProtectionKind::TrackedChanges,
        enforced: true,
        formatting: true,
    };
    let allowed = |edit: DocEdit| check_edits_allowed(Some(&protection), &[edit], &options(false));
    assert!(matches!(allowed(add_row(None, &[])), Ok(true)));
    assert!(allowed(add_col(None)).is_err());
    let formatting = DocumentProtection {
        kind: ProtectionKind::None,
        ..protection.clone()
    };
    let err = check_edits_allowed(Some(&formatting), &[props(|_| {})], &options(false));
    assert!(
        matches!(err, Err(DocxError::ProtectedDocument { .. })),
        "{err:?}"
    );
}

// ---- SetTableProps, row height, cell properties ----

/// SetTableProps that changes nothing, then what change makes of it.
fn props(change: impl FnOnce(&mut TableProps)) -> DocEdit {
    let mut p = TableProps::default();
    change(&mut p);
    DocEdit::SetTableProps {
        table_path: T1.to_string(),
        tbl_style: p.tbl_style,
        tbl_look: p.tbl_look,
        borders: p.borders,
        shading: p.shading,
        align: p.align,
        indent_dxa: p.indent_dxa,
        cell_margins: p.cell_margins,
        layout_fixed: p.layout_fixed,
    }
}

#[derive(Default)]
struct TableProps {
    tbl_style: Option<PropChange<String>>,
    tbl_look: Option<TableLook>,
    borders: Option<PropChange<Box<CellBorders>>>,
    shading: Option<PropChange<String>>,
    align: Option<PropChange<ParagraphAlign>>,
    indent_dxa: Option<PropChange<i32>>,
    cell_margins: Option<PropChange<CellMargins>>,
    layout_fixed: Option<bool>,
}

fn two_by_two(tblpr: &str) -> DocxDocument {
    let row = |r: usize| {
        tr(
            "",
            &[
                tc(&tcw(1000), &para(&format!("r{r}c1"))),
                tc(&tcw(1000), &para(&format!("r{r}c2"))),
            ],
        )
    };
    doc(&tbl(tblpr, 2, &[row(1), row(2)]), &[])
}

const AUTO: &str = r#"<w:tblW w:w="0" w:type="auto"/>"#;

#[test]
fn table_properties_are_written_in_schema_order_and_read_back() {
    let source = two_by_two(&format!(
        r#"<w:tblPr>{AUTO}<w:tblLook w:val="04A0"/></w:tblPr>"#
    ));
    // the legacy bit mask is read when the switches are not spelled out
    let look = source.table_format(T1).unwrap().look.unwrap();
    assert!(look.first_row && look.first_column && look.no_v_band);
    assert!(!look.last_row && !look.last_column && !look.no_h_band);

    let look = TableLook {
        first_row: true,
        no_v_band: true,
        ..TableLook::default()
    };
    let margins = CellMargins {
        top: Some(50),
        left: Some(100),
        ..CellMargins::default()
    };
    let top = BorderSpec {
        style: "single".to_string(),
        size_eighths_pt: Some(8),
        color: Some("000000".to_string()),
    };
    let borders = CellBorders {
        top: Some(top.clone()),
        ..CellBorders::default()
    };
    let edit = props(|p| {
        p.tbl_style = Some(PropChange::Set("TableGrid".to_string()));
        p.tbl_look = Some(look);
        p.borders = Some(PropChange::Set(Box::new(borders)));
        p.shading = Some(PropChange::Set("#eeeeee".to_string()));
        p.align = Some(PropChange::Set(ParagraphAlign::Center));
        p.indent_dxa = Some(PropChange::Set(-120));
        p.cell_margins = Some(PropChange::Set(margins));
        p.layout_fixed = Some(true);
    });
    let out = plain(&source, &[edit]);
    let want = concat!(
        r#"<w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/>"#,
        r#"<w:jc w:val="center"/><w:tblInd w:w="-120" w:type="dxa"/>"#,
        r#"<w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/></w:tblBorders>"#,
        r#"<w:shd w:val="clear" w:color="auto" w:fill="EEEEEE"/><w:tblLayout w:type="fixed"/>"#,
        r#"<w:tblCellMar><w:top w:w="50" w:type="dxa"/><w:left w:w="100" w:type="dxa"/></w:tblCellMar>"#,
        r#"<w:tblLook w:val="0420" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>"#,
        r#"</w:tblPr><w:tblGrid>"#,
    );
    assert!(body(&out).contains(want), "{}", body(&out));
    let t = table(&out);
    assert_eq!(t.style.as_deref(), Some("TableGrid"));
    assert_eq!(t.borders.unwrap().top, Some(top));
    let styles = part(&out, "word/styles.xml");
    assert!(
        styles.contains(r#"w:type="table" w:styleId="TableGrid""#),
        "{styles}"
    );
    let format = out.table_format(T1).unwrap();
    assert_eq!(format.look, Some(look));
    assert_eq!(format.shading.as_deref(), Some("EEEEEE"));
    assert_eq!(format.align, Some(ParagraphAlign::Center));
    assert_eq!(format.indent_dxa, Some(-120));
    assert_eq!(format.cell_margins, Some(margins));
    assert!(format.layout_fixed);
    assert_eq!((format.rows.len(), format.rows[0].cells.len()), (2, 2));

    // a side that is not named stays; what is cleared goes; the rest is left alone
    let bottom = CellMargins {
        bottom: Some(70),
        ..CellMargins::default()
    };
    let edit = props(|p| {
        p.tbl_style = Some(PropChange::Clear);
        p.borders = Some(PropChange::Clear);
        p.shading = Some(PropChange::Clear);
        p.align = Some(PropChange::Clear);
        p.indent_dxa = Some(PropChange::Clear);
        p.cell_margins = Some(PropChange::Set(bottom));
        p.layout_fixed = Some(false);
    });
    let out = plain(&out, &[edit]);
    let want = concat!(
        r#"<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="autofit"/>"#,
        r#"<w:tblCellMar><w:top w:w="50" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>"#,
        r#"<w:bottom w:w="70" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0420""#,
    );
    assert!(body(&out).contains(want), "{}", body(&out));
    let format = out.table_format(T1).unwrap();
    let all = CellMargins {
        bottom: Some(70),
        ..margins
    };
    assert_eq!(format.cell_margins, Some(all));
    assert_eq!(
        (format.shading, format.align, format.indent_dxa),
        (None, None, None)
    );
    assert!(!format.layout_fixed);
    let out = plain(&out, &[props(|p| p.cell_margins = Some(PropChange::Clear))]);
    assert_eq!(out.table_format(T1).unwrap().cell_margins, None);
    // an edit that names nothing changes nothing
    assert_eq!(body(&plain(&out, &[props(|_| {})])), body(&out));
}

#[test]
fn a_table_without_properties_gets_them_and_bad_values_are_refused() {
    let source = two_by_two("");
    let out = plain(&source, &[props(|p| p.layout_fixed = Some(true))]);
    let want = r#"<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>"#;
    assert!(body(&out).contains(want), "{}", body(&out));

    let bad = [
        props(|p| p.align = Some(PropChange::Set(ParagraphAlign::Justify))),
        props(|p| p.shading = Some(PropChange::Set("red".to_string()))),
        props(|p| p.tbl_style = Some(PropChange::Set(" ".to_string()))),
    ];
    for edit in bad {
        let err = fail(&source, edit.clone());
        assert!(
            matches!(err, DocxError::InvalidEdit(_)),
            "{edit:?}: {err:?}"
        );
    }
    let mut elsewhere = props(|p| p.layout_fixed = Some(true));
    if let DocEdit::SetTableProps { table_path, .. } = &mut elsewhere {
        *table_path = "/body/tbl[2]".to_string();
    }
    let err = fail(&source, elsewhere);
    assert!(matches!(err, DocxError::TargetNotFound(_)), "{err:?}");
}

fn row_height(height: PropChange<RowHeight>) -> DocEdit {
    DocEdit::SetTableRowProps {
        table_path: T1.to_string(),
        row: 1,
        cant_split: None,
        tbl_header: None,
        height: Some(height),
    }
}

#[test]
fn a_row_height_is_set_between_its_neighbours_read_back_and_cleared() {
    let rows = [
        tr("<w:cantSplit/><w:tblHeader/>", &[tc("", &para("a"))]),
        tr("", &[tc("", &para("b"))]),
    ];
    let source = doc(&tbl("<w:tblPr/>", 1, &rows), &[]);
    let height = RowHeight {
        val_twips: 300,
        rule: RowHeightRule::Exact,
    };
    let out = plain(&source, &[row_height(PropChange::Set(height))]);
    let want =
        r#"<w:trPr><w:cantSplit/><w:trHeight w:val="300" w:hRule="exact"/><w:tblHeader/></w:trPr>"#;
    assert!(body(&out).contains(want), "{}", body(&out));
    let format = out.table_format(T1).unwrap();
    assert_eq!(format.rows[0].height, Some(height));
    assert_eq!(format.rows[1].height, None);
    let t = table(&out);
    assert!(t.rows[0].cant_split && t.rows[0].tbl_header);

    let least = RowHeight {
        val_twips: 480,
        rule: RowHeightRule::AtLeast,
    };
    let out = plain(&out, &[row_height(PropChange::Set(least))]);
    assert!(body(&out).contains(r#"<w:trHeight w:val="480" w:hRule="atLeast"/>"#));
    assert_eq!(out.table_format(T1).unwrap().rows[0].height, Some(least));
    let out = plain(&out, &[row_height(PropChange::Clear)]);
    assert_eq!(body(&out), body(&source));
}

fn style_cell(
    margins: Option<PropChange<CellMargins>>,
    text_direction: Option<PropChange<TextDirection>>,
    no_wrap: Option<bool>,
) -> DocEdit {
    DocEdit::TableStyleCell {
        cell_path: format!("{T1}/tr[1]/tc[1]"),
        shading: PropChange::Keep,
        v_align: PropChange::Set(CellVAlign::Top),
        borders: None,
        margins,
        text_direction,
        no_wrap,
    }
}

#[test]
fn cell_margins_text_direction_and_no_wrap_are_set_read_back_and_cleared() {
    let start = r#"<w:tcMar><w:start w:w="10" w:type="dxa"/></w:tcMar>"#;
    let rows = [tr(
        "",
        &[
            tc(&format!("{}{start}<w:hideMark/>", tcw(1000)), &para("a")),
            tc("", &para("b")),
        ],
    )];
    let source = doc(&tbl("<w:tblPr/>", 2, &rows), &[]);
    let format = source.table_format(T1).unwrap();
    assert_eq!(format.rows[0].cells[0].margins.unwrap().left, Some(10));

    let margins = CellMargins {
        top: Some(15),
        left: Some(20),
        ..CellMargins::default()
    };
    let edit = style_cell(
        Some(PropChange::Set(margins)),
        Some(PropChange::Set(TextDirection::TbRl)),
        Some(true),
    );
    let out = plain(&source, &[edit]);
    // the side given as <w:start> is replaced, not doubled
    let want = format!(
        r#"<w:tcPr>{}<w:noWrap/><w:tcMar><w:top w:w="15" w:type="dxa"/><w:left w:w="20" w:type="dxa"/></w:tcMar><w:textDirection w:val="tbRl"/><w:vAlign w:val="top"/><w:hideMark/></w:tcPr>"#,
        tcw(1000)
    );
    assert!(body(&out).contains(&want), "{}", body(&out));
    let format = out.table_format(T1).unwrap();
    let cell = &format.rows[0].cells[0];
    assert_eq!(cell.margins, Some(margins));
    assert_eq!(cell.text_direction, Some(TextDirection::TbRl));
    assert!(cell.no_wrap);
    assert_eq!(format.rows[0].cells[1], Default::default());

    let edit = style_cell(
        Some(PropChange::Clear),
        Some(PropChange::Set(TextDirection::BtLr)),
        Some(false),
    );
    let out = plain(&out, &[edit]);
    let want = format!(
        r#"<w:tcPr>{}<w:noWrap w:val="0"/><w:textDirection w:val="btLr"/><w:vAlign w:val="top"/><w:hideMark/></w:tcPr>"#,
        tcw(1000)
    );
    assert!(body(&out).contains(&want), "{}", body(&out));
    let format = out.table_format(T1).unwrap();
    let cell = &format.rows[0].cells[0];
    assert_eq!(
        (cell.margins, cell.text_direction, cell.no_wrap),
        (None, Some(TextDirection::BtLr), false)
    );
    let out = plain(&out, &[style_cell(None, Some(PropChange::Clear), None)]);
    assert!(!body(&out).contains("textDirection"));
}
