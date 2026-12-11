//! v0.9.0 tracked table deletion: TableDeleteRow and DeleteTable recorded as <w:trPr><w:del/>,
//! what accepting them removes (rows, tables, the images only they used) and repairs (vertical
//! merges, a body left without a paragraph), TableRowData.deleted and the Markdown text.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, EditOutcome, RevisionKind,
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
const TYPES: &str = "[Content_Types].xml";
const SECT: &str = "<w:sectPr/>";
const T1: &str = "/body/tbl[1]";
/// The attributes of a revision someone else made, and of the ones the tests make.
const THEIRS: &str = r#"w:author="reviewer" w:date="2026-01-01T00:00:00Z""#;
const OURS: &str = r#"w:author="me" w:date="2026-02-02T00:00:00Z""#;
const RESTART: &str = r#"<w:vMerge w:val="restart"/>"#;

/// A document whose body is body followed by a section; images lists (rel id, image number)
/// relationships of the main part, and every image number gets a word/media part.
fn doc(body: &str, images: &[(&str, usize)]) -> DocxDocument {
    let mut numbers: Vec<usize> = images.iter().map(|(_, n)| *n).collect();
    numbers.sort_unstable();
    numbers.dedup();
    let files: Vec<String> = numbers.iter().map(|n| media(*n)).collect();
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
        .map(|(id, n)| {
            format!(r#"<Relationship Id="{id}" Type="{REL}/image" Target="media/image{n}.png"/>"#)
        })
        .collect();
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {NS}><w:body>{body}{SECT}</w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        (TYPES, types.as_bytes()),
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

/// A paragraph holding one inline picture whose blip embeds rel_id.
fn picture(rel_id: &str) -> String {
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:extent cx="10" cy="10"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="{DML}/main"><a:graphicData uri="{DML}/picture"><pic:pic xmlns:pic="{DML}/picture"><pic:blipFill><a:blip r:embed="{rel_id}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    )
}

/// A cell with the properties props (the inside of its <w:tcPr>) holding the blocks inner.
fn tc(props: &str, inner: &str) -> String {
    match props {
        "" => format!("<w:tc>{inner}</w:tc>"),
        props => format!("<w:tc><w:tcPr>{props}</w:tcPr>{inner}</w:tc>"),
    }
}

/// A row: head is what comes before its cells, each of which holds one paragraph.
fn tr(head: &str, cells: &[&str]) -> String {
    let cells: String = cells.iter().map(|text| tc("", &para(text))).collect();
    format!("<w:tr>{head}{cells}</w:tr>")
}

fn tbl(rows: &[String]) -> String {
    format!("<w:tbl><w:tblPr/>{}</w:tbl>", rows.concat())
}

/// The row revisions of a <w:trPr> this batch made, with the id given.
fn del(id: usize) -> String {
    format!(r#"<w:del w:id="{id}" {OURS}/>"#)
}

fn trpr(inner: &str) -> String {
    format!("<w:trPr>{inner}</w:trPr>")
}

fn delete_row(table: &str, row: usize) -> DocEdit {
    DocEdit::TableDeleteRow {
        table_path: table.to_string(),
        row,
    }
}

fn delete_table(path: &str) -> DocEdit {
    DocEdit::DeleteTable {
        path: path.to_string(),
    }
}

fn accept(id: usize) -> DocEdit {
    DocEdit::AcceptRevision { id: id.to_string() }
}

fn reject(id: usize) -> DocEdit {
    DocEdit::RejectRevision { id: id.to_string() }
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
fn run(doc: &DocxDocument, edits: &[DocEdit], track: bool) -> (DocxDocument, EditOutcome) {
    let (bytes, outcome) = doc.apply_edits_bytes(edits, &options(track)).unwrap();
    assert_eq!(outcome.applied, edits.len());
    (open(bytes), outcome)
}

fn tracked(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    run(doc, edits, true).0
}

fn plain(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    run(doc, edits, false).0
}

/// The deleted flag of every row of the table at path.
fn deleted(doc: &DocxDocument, path: &str) -> Vec<bool> {
    fn find<'a>(blocks: &'a [BodyBlock], path: &str) -> Option<&'a bitefoundry_docx::TableData> {
        blocks.iter().find_map(|b| match b {
            BodyBlock::Table(t) if t.path == path => Some(t),
            BodyBlock::Table(t) => {
                let cells = t.rows.iter().flat_map(|r| &r.cells);
                cells.flat_map(|c| find(&c.blocks, path)).next()
            }
            BodyBlock::Paragraph(_) => None,
        })
    }
    let table = find(doc.blocks(), path).unwrap_or_else(|| panic!("{path} is missing"));
    table.rows.iter().map(|r| r.deleted).collect()
}

fn row_deletions(doc: &DocxDocument) -> Vec<(String, String)> {
    let rows = doc.revisions().iter();
    let rows = rows.filter(|r| r.kind == RevisionKind::TableRowDelete);
    rows.map(|r| (r.id.clone(), r.path.clone())).collect()
}

fn markdown(doc: &DocxDocument) -> String {
    doc.to_annotated_markdown(&DocTarget::Body).unwrap()
}

/// Image n is gone from the package: its part, its override and every relationship to it.
#[track_caller]
fn assert_reclaimed(doc: &DocxDocument, n: usize) {
    let file = format!("image{n}.png");
    assert!(doc.read_part_bytes(&media(n)).is_err(), "{file} is a part");
    assert!(!part(doc, MAIN_RELS).contains(&file), "{file} in .rels");
    assert!(!part(doc, TYPES).contains(&file), "{file} in types");
}

/// Image n is still a part with its override, reached by the relationship id.
#[track_caller]
fn assert_kept(doc: &DocxDocument, n: usize, id: &str) {
    let file = format!("image{n}.png");
    assert_eq!(doc.read_part_bytes(&media(n)).unwrap(), b"png");
    assert!(part(doc, TYPES).contains(&format!("/word/media/{file}")));
    let rel = format!(r#"Id="{id}" Type="{REL}/image" Target="media/{file}""#);
    assert!(part(doc, MAIN_RELS).contains(&rel), "{id} -> {file}");
}

// ---- TableDeleteRow ----

#[test]
fn a_tracked_row_delete_marks_the_row_and_keeps_it() {
    let rows = |second: &str| [tr("", &["a", "b"]), tr(second, &["c", "d"])];
    let source = doc(&tbl(&rows("")), &[]);
    let (pending, outcome) = run(&source, &[delete_row(T1, 2)], true);
    assert_eq!(body(&pending), tbl(&rows(&trpr(&del(1)))));
    assert_eq!(outcome.tracked_revisions_added, 1);
    assert_eq!(deleted(&pending, T1), [false, true]);
    let at = |row: usize| format!("{T1}/tr[{row}]");
    assert_eq!(row_deletions(&pending), [("1".to_string(), at(2))]);

    // a row that is a pending deletion already takes no second mark
    let (again, outcome) = run(&pending, &[delete_row(T1, 2)], true);
    assert_eq!(body(&again), body(&pending));
    assert_eq!(outcome.tracked_revisions_added, 0);

    // the other row: the table stays with both rows marked, under a new id
    let both = tracked(&pending, &[delete_row(T1, 1)]);
    assert_eq!(
        body(&both),
        tbl(&[
            tr(&trpr(&del(2)), &["a", "b"]),
            tr(&trpr(&del(1)), &["c", "d"])
        ])
    );
    assert_eq!(deleted(&both, T1), [true, true]);

    match source.apply_edits_bytes(&[delete_row(T1, 3)], &options(true)) {
        Err(DocxError::InvalidEdit(message)) => assert!(message.contains("1..=2"), "{message}"),
        other => panic!("expected an invalid edit, got {:?}", other.map(|o| o.1)),
    }
    // without tracking the row goes right away
    assert_eq!(
        body(&plain(&source, &[delete_row(T1, 2)])),
        tbl(&[tr("", &["a", "b"])])
    );
}

#[test]
fn a_tracked_row_delete_keeps_the_row_properties_and_its_pending_insertion() {
    let ex = "<w:tblPrEx><w:jc w:val=\"center\"/></w:tblPrEx>";
    let ins = format!(r#"<w:ins w:id="5" {THEIRS}/>"#);
    let change = format!(r#"<w:trPrChange w:id="6" {THEIRS}><w:trPr/></w:trPrChange>"#);
    let props = |del: &str| trpr(&format!("<w:cantSplit/>{ins}{del}{change}"));
    let rows = |second: &str, third: &str| {
        [
            tr("", &["a"]),
            tr(&format!("{ex}{second}"), &["b"]),
            tr(&format!("{ex}{third}"), &["c"]),
        ]
    };
    let source = doc(&tbl(&rows(&props(""), "")), &[]);
    // the mark goes after <w:ins>, before <w:trPrChange>; a new <w:trPr> goes after <w:tblPrEx>
    let edits = [delete_row(T1, 2), delete_row(T1, 3)];
    let pending = tracked(&source, &edits);
    let marked = tbl(&rows(&props(&del(7)), &trpr(&del(8))));
    assert_eq!(body(&pending), marked);

    // each revision of the row resolves on its own
    let kept = plain(&pending, &[reject(7), reject(8)]);
    assert_eq!(body(&kept), tbl(&rows(&props(""), "<w:trPr></w:trPr>")));
    let inserted = plain(&pending, &[accept(5)]);
    assert!(body(&inserted).contains(&format!("<w:cantSplit/>{}{change}", del(7))));
    let gone = plain(&pending, &[accept(7)]);
    assert_eq!(
        body(&gone),
        tbl(&[
            tr("", &["a"]),
            tr(&format!("{ex}{}", trpr(&del(8))), &["c"])
        ])
    );
}

#[test]
fn a_nested_table_is_not_marked_with_the_row_or_table_around_it() {
    let nested = tbl(&[tr("", &["in 1"]), tr("", &["in 2"])]);
    let holder = format!("<w:tr>{}</w:tr>", tc("", &format!("{nested}{}", para(""))));
    let source = doc(&tbl(&[holder, tr("", &["out"])]), &[]);
    let inner = format!("{T1}/tr[1]/tc[1]/tbl[1]");

    let row = tracked(&source, &[delete_row(T1, 1)]);
    assert_eq!(body(&row).matches("<w:del ").count(), 1);
    assert_eq!(deleted(&row, T1), [true, false]);
    assert_eq!(deleted(&row, &inner), [false, false]);

    let table = tracked(&source, &[delete_table(T1)]);
    assert_eq!(body(&table).matches("<w:del ").count(), 2);
    assert_eq!(deleted(&table, T1), [true, true]);
    assert_eq!(deleted(&table, &inner), [false, false]);
    assert!(body(&table).contains(&nested));

    // and the other way around: the nested table alone
    let table = tracked(&source, &[delete_table(&inner)]);
    assert_eq!(deleted(&table, T1), [false, false]);
    assert_eq!(deleted(&table, &inner), [true, true]);
}

// ---- DeleteTable ----

#[test]
fn a_tracked_table_delete_marks_every_row_and_leaves_the_paths_as_they_are() {
    let first = |a: &str, b: &str| tbl(&[tr(a, &["a"]), tr(b, &["b"])]);
    let second = |rows: &[String]| format!("{}{}", para("between"), tbl(rows));
    let two = [tr("", &["c"]), tr("", &["d"])];
    let source = doc(&format!("{}{}", first("", ""), second(&two)), &[]);
    let t2 = "/body/tbl[2]";

    // the second table is still the second one, in the same batch
    let (pending, outcome) = run(&source, &[delete_table(T1), delete_row(t2, 1)], true);
    let marked = [tr(&trpr(&del(3)), &["c"]), tr("", &["d"])];
    let want = first(&trpr(&del(1)), &trpr(&del(2)));
    assert_eq!(body(&pending), format!("{want}{}", second(&marked)));
    assert_eq!(outcome.tracked_revisions_added, 3);
    let at = |table: usize, row: usize| format!("/body/tbl[{table}]/tr[{row}]");
    let ids = ["1", "2", "3"].map(String::from);
    let paths = [at(1, 1), at(1, 2), at(2, 1)];
    assert_eq!(
        row_deletions(&pending),
        ids.into_iter().zip(paths).collect::<Vec<_>>()
    );

    // and after a reload
    let reloaded = plain(&pending, &[delete_row(t2, 2)]);
    assert_eq!(body(&reloaded), format!("{want}{}", second(&marked[..1])));

    // a table with a pending row takes marks on the other rows only
    let (all, outcome) = run(&pending, &[delete_table(t2)], true);
    assert_eq!(outcome.tracked_revisions_added, 1);
    let marked = [tr(&trpr(&del(3)), &["c"]), tr(&trpr(&del(4)), &["d"])];
    assert_eq!(body(&all), format!("{want}{}", second(&marked)));

    // rejected, everything is as it was, less the emptied <w:trPr>
    let back = plain(&pending, &[DocEdit::RejectAllRevisions]);
    let empty = "<w:trPr></w:trPr>";
    let kept = [tr(empty, &["c"]), tr("", &["d"])];
    assert_eq!(
        body(&back),
        format!("{}{}", first(empty, empty), second(&kept))
    );
    assert!(row_deletions(&back).is_empty());

    // accepted, the first table and the row of the second are gone
    let done = plain(&pending, &[DocEdit::AcceptAllRevisions]);
    assert_eq!(body(&done), second(&[tr("", &["d"])]));
}

// ---- accepting: images ----

/// Row 1 alone uses image1 (rId5); image2 (rId6) is also used below the table; image3 is reached
/// through rId7 in row 1 and rId8 in row 2; nothing mentions rId9, the relationship of image9.
fn illustrated() -> DocxDocument {
    let first = format!("{}{}{}", picture("rId5"), picture("rId6"), picture("rId7"));
    let rows = [
        format!("<w:tr>{}</w:tr>", tc("", &first)),
        format!("<w:tr>{}</w:tr>", tc("", &picture("rId8"))),
    ];
    let body = format!("{}{}", tbl(&rows), picture("rId6"));
    let images = [
        ("rId5", 1),
        ("rId6", 2),
        ("rId7", 3),
        ("rId8", 3),
        ("rId9", 9),
    ];
    doc(&body, &images)
}

#[track_caller]
fn assert_all_kept(doc: &DocxDocument) {
    for (n, id) in [
        (1, "rId5"),
        (2, "rId6"),
        (3, "rId7"),
        (3, "rId8"),
        (9, "rId9"),
    ] {
        assert_kept(doc, n, id);
    }
}

#[test]
fn a_pending_or_rejected_deletion_keeps_every_image() {
    let source = illustrated();
    for edit in [delete_row(T1, 1), delete_table(T1)] {
        let pending = tracked(&source, std::slice::from_ref(&edit));
        assert_all_kept(&pending);
        assert_all_kept(&plain(&pending, &[DocEdit::RejectAllRevisions]));
        assert_all_kept(&plain(&pending, &[reject(1)]));
        assert_all_kept(&tracked(&source, &[edit, DocEdit::RejectAllRevisions]));
    }
}

#[test]
fn accepting_a_row_deletion_reclaims_the_images_only_that_row_used() {
    let source = illustrated();
    let pending = tracked(&source, &[delete_row(T1, 1)]);
    let same_batch = tracked(&source, &[delete_row(T1, 1), accept(1)]);
    let reopened = plain(&pending, &[accept(1)]);
    let all = plain(&pending, &[DocEdit::AcceptAllRevisions]);
    for done in [same_batch, reopened, all] {
        assert_reclaimed(&done, 1);
        assert_kept(&done, 2, "rId6");
        assert_kept(&done, 3, "rId8");
        assert!(!part(&done, MAIN_RELS).contains("rId7"));
        // what was unreferenced before the edit is not looked at
        assert_kept(&done, 9, "rId9");
        assert_eq!(body(&done).matches("<w:tr>").count(), 1);
    }
}

#[test]
fn accepting_a_table_deletion_reclaims_the_images_only_that_table_used() {
    let source = illustrated();
    let pending = tracked(&source, &[delete_table(T1)]);
    let same_batch = tracked(&source, &[delete_table(T1), DocEdit::AcceptAllRevisions]);
    let reopened = plain(&pending, &[DocEdit::AcceptAllRevisions]);
    let one_by_one = plain(&pending, &[accept(1), accept(2)]);
    for done in [same_batch, reopened, one_by_one] {
        assert_reclaimed(&done, 1);
        assert_reclaimed(&done, 3);
        assert_kept(&done, 2, "rId6");
        assert_kept(&done, 9, "rId9");
        assert_eq!(body(&done), picture("rId6"));
    }
    // one row at a time: image3 goes with the last relationship to it
    let half = plain(&pending, &[accept(1)]);
    assert_reclaimed(&half, 1);
    assert_kept(&half, 3, "rId8");
}

// ---- accepting: vertical merges ----

#[test]
fn accepting_the_rows_a_vertical_merge_starts_in_restarts_it_in_the_first_row_left() {
    let merged = |v: &str| {
        tc(
            &format!("<w:tcW w:w=\"10\" w:type=\"dxa\"/>{v}"),
            &para("m"),
        )
    };
    let row = |v: &str, text: &str| format!("<w:tr>{}{}</w:tr>", merged(v), tc("", &para(text)));
    let cont = "<w:vMerge/>";
    let source = doc(
        &tbl(&[
            row(RESTART, "a"),
            row(cont, "b"),
            row(cont, "c"),
            row("", "d"),
        ]),
        &[],
    );

    let one = tracked(&source, &[delete_row(T1, 1), accept(1)]);
    assert_eq!(
        body(&one),
        tbl(&[row(RESTART, "b"), row(cont, "c"), row("", "d")])
    );
    // rows 1 and 2 at once: row 3 is the first one left
    let pending = tracked(&source, &[delete_row(T1, 1), delete_row(T1, 2)]);
    let two = plain(&pending, &[DocEdit::AcceptAllRevisions]);
    assert_eq!(body(&two), tbl(&[row(RESTART, "c"), row("", "d")]));
    // one after the other
    let two = plain(&pending, &[accept(2), accept(1)]);
    assert_eq!(body(&two), tbl(&[row(RESTART, "c"), row("", "d")]));
    // a row in the middle or at the end of the merge changes nothing else
    let middle = tracked(&source, &[delete_row(T1, 2), accept(1)]);
    assert_eq!(
        body(&middle),
        tbl(&[row(RESTART, "a"), row(cont, "c"), row("", "d")])
    );
    // rejected, the merge is as it was
    let back = plain(&pending, &[DocEdit::RejectAllRevisions]);
    assert_eq!(body(&back).matches(RESTART).count(), 1);
    assert_eq!(body(&back).matches(cont).count(), 2);
}

#[test]
fn the_restarted_merge_is_found_by_grid_column_not_by_cell_position() {
    // row 1 skips grid column 0: its cells start in columns 1 and 3; row 2 has cells in columns
    // 0, 1 and 3, the second of them continuing nothing in row 1's column 1
    let span = r#"<w:gridSpan w:val="2"/>"#;
    let skip = trpr(r#"<w:gridBefore w:val="1"/>"#);
    let first = |head: &str| {
        let cells = [tc(span, &para("x")), tc(RESTART, &para("m"))];
        format!("<w:tr>{head}{}</w:tr>", cells.concat())
    };
    let second = |v: &str| {
        let cells = [
            tc("<w:vMerge/>", &para("y")),
            tc(span, &para("z")),
            tc(v, &para("")),
        ];
        format!("<w:tr>{}</w:tr>", cells.concat())
    };
    let source = doc(&tbl(&[first(&skip), second("<w:vMerge/>")]), &[]);
    let done = tracked(&source, &[delete_row(T1, 1), accept(1)]);
    assert_eq!(body(&done), tbl(&[second(RESTART)]));
}

// ---- accepting: the body keeps a paragraph ----

#[test]
fn accepting_the_deletion_of_the_only_block_of_the_body_leaves_a_paragraph() {
    let table = tbl(&[tr("", &["a"]), tr("", &["b"])]);
    let alone = doc(&table, &[]);
    let done = tracked(&alone, &[delete_table(T1), DocEdit::AcceptAllRevisions]);
    assert_eq!(body(&done), "<w:p/>");
    // the table goes with its last row
    let pending = tracked(&alone, &[delete_row(T1, 1)]);
    assert_eq!(body(&plain(&pending, &[accept(1)])), tbl(&[tr("", &["b"])]));
    let pending = tracked(&pending, &[delete_row(T1, 2)]);
    assert_eq!(body(&pending).matches("<w:tr>").count(), 2);
    assert_eq!(body(&plain(&pending, &[accept(1), accept(2)])), "<w:p/>");
    assert_eq!(
        body(&plain(&pending, &[DocEdit::AcceptAllRevisions])),
        "<w:p/>"
    );
    // a one-row table stays until its row deletion is accepted
    let single = doc(&tbl(&[tr("", &["a"])]), &[]);
    let pending = tracked(&single, &[delete_row(T1, 1)]);
    assert_eq!(body(&pending), tbl(&[tr(&trpr(&del(1)), &["a"])]));
    assert_eq!(body(&plain(&pending, &[accept(1)])), "<w:p/>");

    // next to a paragraph nothing is added
    for body_xml in [
        format!("{}{table}", para("kept")),
        format!("{table}{}", para("kept")),
    ] {
        let with = doc(&body_xml, &[]);
        let done = tracked(&with, &[delete_table(T1), DocEdit::AcceptAllRevisions]);
        assert_eq!(body(&done), para("kept"));
    }
    // a nested table leaves its cell the paragraph the cell ends with
    let cell = format!("{table}{}", para("tail"));
    let outer = doc(&tbl(&[format!("<w:tr>{}</w:tr>", tc("", &cell))]), &[]);
    let inner = format!("{T1}/tr[1]/tc[1]/tbl[1]");
    let done = tracked(&outer, &[delete_table(&inner), DocEdit::AcceptAllRevisions]);
    assert_eq!(
        body(&done),
        tbl(&[format!("<w:tr>{}</w:tr>", tc("", &para("tail")))])
    );
}

// ---- reading ----

#[test]
fn a_row_is_deleted_only_by_its_own_row_mark_and_markdown_leaves_it_out() {
    let mark = trpr(&format!(r#"<w:del w:id="1" {THEIRS}/>"#));
    let struck = format!(
        r#"<w:p><w:del w:id="2" {THEIRS}><w:r><w:delText>struck</w:delText></w:r></w:del><w:r><w:t>stays</w:t></w:r></w:p>"#
    );
    let nested = tbl(&[tr(&mark, &["inner gone"]), tr("", &["inner kept"])]);
    let rows = [
        tr("", &["head 1", "head 2"]),
        tr(&mark, &["gone 1", "gone 2"]),
        format!(
            "<w:tr>{}{}</w:tr>",
            tc("", &struck),
            tc("", &format!("{nested}{}", para("")))
        ),
    ];
    let all_gone = tbl(&[tr(&mark, &["lost 1"]), tr(&mark, &["lost 2"])]);
    let body_xml = format!(
        "{}{}{all_gone}{}",
        para("before"),
        tbl(&rows),
        para("after")
    );
    let read = doc(&body_xml, &[]);

    // a deletion inside a cell, or of a nested table's row, is not the row's own
    assert_eq!(deleted(&read, T1), [false, true, false]);
    assert_eq!(
        deleted(&read, &format!("{T1}/tr[3]/tc[2]/tbl[1]")),
        [true, false]
    );
    assert_eq!(deleted(&read, "/body/tbl[2]"), [true, true]);

    let text = markdown(&read);
    for kept in [
        "before",
        "head 1",
        "| --- | --- |",
        "stays",
        "inner kept",
        "after",
        T1,
    ] {
        assert!(text.contains(kept), "{kept}: {text}");
    }
    for dropped in [
        "gone 1",
        "gone 2",
        "inner gone",
        "lost 1",
        "lost 2",
        "/body/tbl[2] ",
    ] {
        assert!(!text.contains(dropped), "{dropped}: {text}");
    }
    // the header rule follows the first row that is left
    let headless = doc(
        &tbl(&[tr(&mark, &["gone"]), tr("", &["first"]), tr("", &["next"])]),
        &[],
    );
    let text = markdown(&headless);
    assert!(text.ends_with("| first |\n| --- |\n| next |"), "{text}");

    // clean Markdown export matches annotated Markdown on deleted rows
    let clean = read.to_clean_markdown(&bitefoundry_docx::CleanMarkdownOptions::default());
    for kept in ["before", "head 1", "stays", "inner kept", "after"] {
        assert!(clean.contains(kept), "{kept}: {clean}");
    }
    for dropped in ["gone 1", "gone 2", "inner gone", "lost 1", "lost 2"] {
        assert!(!clean.contains(dropped), "{dropped}: {clean}");
    }
    let clean_headless =
        headless.to_clean_markdown(&bitefoundry_docx::CleanMarkdownOptions::default());
    assert!(
        clean_headless.contains("| first |\n| --- |\n| next |"),
        "{clean_headless}"
    );
    assert!(!clean_headless.contains("gone"), "{clean_headless}");
}
