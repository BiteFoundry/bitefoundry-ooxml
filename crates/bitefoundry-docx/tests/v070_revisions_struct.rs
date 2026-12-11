//! v0.7.0: accepting and rejecting structural revisions on the element that owns them: tracked
//! table rows, table / row / cell / section property changes and the paragraph mark's run property
//! change. The fixture is shared with `bitefoundry-opc` and only read; synthetic documents are
//! built from it in memory.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocxDocument, EditOptions, EditOutcome, RevisionKind, TableData,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::{Path, PathBuf};

const DOC: &str = "word/document.xml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const BY: &str = r#"w:author="박편집" w:date="2026-12-06T00:00:00Z""#;
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const GRID: &str = r#"<w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>"#;
const HEADER: &str = r#"<w:headerReference w:type="default" r:id="rIdH"/>"#;
const PORTRAIT: &str = r#"<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/>"#;
const LANDSCAPE: &str = r#"<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"/>"#;

fn fixture() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../bitefoundry-opc/tests/fixtures/contract_kr.docx")
}

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// `contract_kr.docx` with `body` as its whole body, the final `<w:sectPr>` included.
fn synth(body: &str) -> DocxDocument {
    let xml = format!("{HEAD}<w:document {NS}><w:body>{body}</w:body></w:document>");
    let mut patch = PackagePatch::default();
    patch.replace(DOC, xml.into_bytes());
    let package = OpcPackage::open(fixture()).unwrap();
    open_bytes(package.save_patched_to_bytes(&patch).unwrap())
}

/// Applies `edits` to `body`; returns the new body, the reopened document and the outcome.
fn apply(body: &str, edits: &[DocEdit]) -> (String, DocxDocument, EditOutcome) {
    let (bytes, outcome) = synth(body)
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    let reopened = open_bytes(bytes);
    let xml = String::from_utf8(reopened.read_part_bytes(DOC).unwrap()).unwrap();
    let body = xml.split_once("<w:body>").unwrap().1;
    let body = body.rsplit_once("</w:body>").unwrap().0;
    (body.to_string(), reopened, outcome)
}

fn accept(id: &str) -> DocEdit {
    DocEdit::AcceptRevision { id: id.to_string() }
}

fn reject(id: &str) -> DocEdit {
    DocEdit::RejectRevision { id: id.to_string() }
}

fn p(content: &str) -> String {
    format!("<w:p>{content}</w:p>")
}

fn text(text: &str) -> String {
    p(&format!("<w:r><w:t>{text}</w:t></w:r>"))
}

/// A one-cell row: `<w:trPr>` content, `<w:tcPr>` content and the cell text.
fn row(trpr: &str, tcpr: &str, cell: &str) -> String {
    let wrap = |tag: &str, inner: &str| match inner {
        "" => String::new(),
        inner => format!("<w:{tag}>{inner}</w:{tag}>"),
    };
    let (trpr, tcpr) = (wrap("trPr", trpr), wrap("tcPr", tcpr));
    format!("<w:tr>{trpr}<w:tc>{tcpr}{}</w:tc></w:tr>", text(cell))
}

fn table(tblpr: &str, rows: &str) -> String {
    format!("<w:tbl><w:tblPr>{tblpr}</w:tblPr>{GRID}{rows}</w:tbl>")
}

/// A row revision marker (`ins` or `del`).
fn mark(tag: &str, id: u32) -> String {
    format!(r#"<w:{tag} w:id="{id}" {BY}/>"#)
}

/// A property change `tag` that recorded `old`.
fn change(tag: &str, id: u32, old: &str) -> String {
    format!(r#"<w:{tag} w:id="{id}" {BY}>{old}</w:{tag}>"#)
}

fn first_table(doc: &DocxDocument) -> &TableData {
    let table = doc.blocks().iter().find_map(|b| match b {
        BodyBlock::Table(t) => Some(t),
        BodyBlock::Paragraph(_) => None,
    });
    table.expect("the document has a table")
}

/// The text of each row's first cell.
fn row_texts(doc: &DocxDocument) -> Vec<String> {
    let cell = |b: &BodyBlock| match b {
        BodyBlock::Paragraph(p) => p.text.clone(),
        BodyBlock::Table(_) => String::new(),
    };
    let rows = first_table(doc).rows.iter();
    rows.map(|r| r.cells[0].blocks.iter().map(cell).collect())
        .collect()
}

/// Kind, id and path of every revision the reader lists.
fn listed(doc: &DocxDocument) -> Vec<(RevisionKind, &str, &str)> {
    let revs = doc.revisions().iter();
    revs.map(|r| (r.kind, r.id.as_str(), r.path.as_str()))
        .collect()
}

#[test]
fn a_tracked_deleted_row_goes_or_loses_its_marker() {
    let kept = row("", "", "유지");
    let deleted = |del: &str| row(&format!("<w:cantSplit/><w:tblHeader/>{del}"), "", "삭제");
    let body = table("", &format!("{kept}{}", deleted(&mark("del", 7))));

    let doc = synth(&body);
    assert_eq!(
        listed(&doc),
        [(RevisionKind::TableRowDelete, "7", "/body/tbl[1]/tr[2]")]
    );
    let rev = &doc.revisions()[0];
    assert_eq!(rev.author.as_deref(), Some("박편집"));
    assert_eq!(rev.date.as_deref(), Some("2026-12-06T00:00:00Z"));

    for edit in [accept("7"), DocEdit::AcceptAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, table("", &kept));
        assert_eq!(row_texts(&doc), ["유지"]);
        assert!(doc.revisions().is_empty());
        assert_eq!(outcome.skipped_revisions, 0);
    }
    for edit in [reject("7"), DocEdit::RejectAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, table("", &format!("{kept}{}", deleted(""))));
        assert_eq!(row_texts(&doc), ["유지", "삭제"]);
        assert!(first_table(&doc).rows[1].tbl_header);
        assert!(doc.revisions().is_empty());
        assert_eq!(outcome.skipped_revisions, 0);
    }
}

#[test]
fn a_tracked_inserted_row_stays_or_goes() {
    let kept = row("", "", "유지");
    let inserted = |ins: &str| row(&format!("<w:cantSplit/>{ins}"), "", "신규");
    let body = table("", &format!("{}{kept}", inserted(&mark("ins", 3))));
    assert_eq!(
        listed(&synth(&body)),
        [(RevisionKind::TableRowInsert, "3", "/body/tbl[1]/tr[1]")]
    );

    for edit in [accept("3"), DocEdit::AcceptAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, table("", &format!("{}{kept}", inserted(""))));
        assert_eq!(row_texts(&doc), ["신규", "유지"]);
        assert_eq!(outcome.skipped_revisions, 0);
    }
    for edit in [reject("3"), DocEdit::RejectAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, table("", &kept));
        assert_eq!(row_texts(&doc), ["유지"]);
        assert!(doc.revisions().is_empty());
        assert_eq!(outcome.skipped_revisions, 0);
    }
}

#[test]
fn a_table_goes_with_its_last_row() {
    // Word does not open a table without rows, so the whole <w:tbl> is removed
    let (before, after) = (text("앞"), text("뒤"));
    let rows = format!(
        "{}{}",
        row(&mark("del", 1), "", "하나"),
        row(&mark("del", 2), "", "둘")
    );
    let body = format!("{before}{}{after}", table("", &rows));
    let gone = format!("{before}{after}");

    let (xml, doc, outcome) = apply(&body, &[DocEdit::AcceptAllRevisions]);
    assert_eq!(xml, gone);
    assert_eq!((doc.blocks().len(), outcome.skipped_revisions), (2, 0));
    // one at a time: the table stays until its last row goes
    let (xml, doc, _) = apply(&body, &[accept("1")]);
    assert_eq!(row_texts(&doc), ["둘"]);
    assert!(xml.contains("<w:tbl>"));
    assert_eq!(apply(&body, &[accept("1"), accept("2")]).0, gone);

    // a rejected inserted row takes the revisions inside it along
    let inner = format!(r#"<w:ins w:id="5" {BY}><w:r><w:t>안</w:t></w:r></w:ins>"#);
    let only = format!(
        "<w:tr><w:trPr>{}</w:trPr><w:tc>{}</w:tc></w:tr>",
        mark("ins", 4),
        p(&inner)
    );
    let body = format!("{before}{}{after}", table("", &only));
    let (xml, doc, outcome) = apply(&body, &[reject("4")]);
    assert_eq!(xml, gone);
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 0);
}

#[test]
fn a_table_property_change_is_dropped_or_put_back() {
    let now = r#"<w:tblStyle w:val="New"/><w:tblBorders><w:top w:val="single" w:sz="8" w:color="FF0000"/></w:tblBorders>"#;
    let old = r#"<w:tblStyle w:val="Old"/><w:tblW w:w="5000" w:type="pct"/>"#;
    let rows = row("", "", "셀");
    let body = table(
        &format!(
            "{now}{}",
            change("tblPrChange", 1, &format!("<w:tblPr>{old}</w:tblPr>"))
        ),
        &rows,
    );

    // what the change recorded is not the table's current look
    let doc = synth(&body);
    assert_eq!(first_table(&doc).style.as_deref(), Some("New"));
    assert!(first_table(&doc).borders.is_some());
    assert_eq!(
        listed(&doc),
        [(RevisionKind::TablePropsChange, "1", "/body/tbl[1]")]
    );

    for edit in [accept("1"), DocEdit::AcceptAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, table(now, &rows));
        assert_eq!(first_table(&doc).style.as_deref(), Some("New"));
        assert!(first_table(&doc).borders.is_some());
        assert_eq!(outcome.skipped_revisions, 0);
    }
    for edit in [reject("1"), DocEdit::RejectAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, table(old, &rows));
        assert_eq!(first_table(&doc).style.as_deref(), Some("Old"));
        assert_eq!(first_table(&doc).borders, None);
        assert!(doc.revisions().is_empty());
        assert_eq!(outcome.skipped_revisions, 0);
    }

    // nothing recorded: the direct table properties are cleared, the required <w:tblPr> stays
    for old in ["<w:tblPr/>", "<w:tblPr></w:tblPr>", ""] {
        let body = table(&format!("{now}{}", change("tblPrChange", 1, old)), &rows);
        assert_eq!(apply(&body, &[reject("1")]).0, table("", &rows), "{old:?}");
    }
}

#[test]
fn a_table_grid_change_is_dropped_or_put_back() {
    let grid = |cols: &str| format!("<w:tblGrid>{cols}</w:tblGrid>");
    let (now, old) = (r#"<w:gridCol w:w="4000"/>"#, r#"<w:gridCol w:w="3000"/>"#);
    let tracked = format!(
        r#"{now}<w:tblGridChange w:id="6">{}</w:tblGridChange>"#,
        grid(old)
    );
    let table = |grid: &str| format!("<w:tbl><w:tblPr/>{grid}{}</w:tbl>", row("", "", "셀"));
    let body = table(&grid(&tracked));
    let doc = synth(&body);
    assert_eq!(first_table(&doc).grid_cols_dxa, [4000]);
    // `CT_Markup` has an id only: no author or date is made up for it
    assert_eq!(
        listed(&doc),
        [(RevisionKind::TableGridChange, "6", "/body/tbl[1]")]
    );
    let rev = &doc.revisions()[0];
    assert_eq!((rev.author.as_deref(), rev.date.as_deref()), (None, None));
    let (xml, doc, outcome) = apply(&body, &[accept("6")]);
    assert_eq!(xml, table(&grid(now)));
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 0);
    let (xml, doc, outcome) = apply(&body, &[reject("6")]);
    assert_eq!(xml, table(&grid(old)));
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 0);

    let (xml, doc, outcome) = apply(&body, &[DocEdit::AcceptAllRevisions]);
    assert_eq!(xml, table(&grid(now)));
    assert_eq!(first_table(&doc).grid_cols_dxa, [4000]);
    assert_eq!(outcome.skipped_revisions, 0);
    let (xml, doc, outcome) = apply(&body, &[DocEdit::RejectAllRevisions]);
    assert_eq!(xml, table(&grid(old)));
    assert_eq!(first_table(&doc).grid_cols_dxa, [3000]);
    assert_eq!(outcome.skipped_revisions, 0);
}

#[test]
fn a_row_table_property_exception_change_is_dropped_or_put_back() {
    let now = r#"<w:jc w:val="center"/>"#;
    let old = r#"<w:tblInd w:w="200" w:type="dxa"/>"#;
    let ex = |inner: &str| format!("<w:tblPrEx>{inner}</w:tblPrEx>");
    let tracked = format!("{now}{}", change("tblPrExChange", 8, &ex(old)));
    let rows = |ex: &str| {
        format!(
            "{}<w:tr>{ex}<w:tc>{}</w:tc></w:tr>",
            row("", "", "위"),
            text("셀")
        )
    };
    let body = table("", &rows(&ex(&tracked)));

    let doc = synth(&body);
    assert_eq!(
        listed(&doc),
        [(RevisionKind::TablePropsExChange, "8", "/body/tbl[1]/tr[2]")]
    );
    assert_eq!(doc.revisions()[0].author.as_deref(), Some("박편집"));

    for edit in [accept("8"), DocEdit::AcceptAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, table("", &rows(&ex(now))));
        assert!(doc.revisions().is_empty());
        assert_eq!(outcome.skipped_revisions, 0);
    }
    for edit in [reject("8"), DocEdit::RejectAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, table("", &rows(&ex(old))));
        assert_eq!(row_texts(&doc), ["위", "셀"]);
        assert!(doc.revisions().is_empty());
        assert_eq!(outcome.skipped_revisions, 0);
    }
}

#[test]
fn a_row_property_change_keeps_the_rows_own_revision() {
    let ins = mark("ins", 2);
    let recorded = change("trPrChange", 1, "<w:trPr><w:cantSplit/></w:trPr>");
    let body = table(
        "",
        &row(&format!("<w:tblHeader/>{ins}{recorded}"), "", "머리"),
    );

    let doc = synth(&body);
    assert!(first_table(&doc).rows[0].tbl_header);
    assert_eq!(
        listed(&doc),
        [
            (RevisionKind::TableRowInsert, "2", "/body/tbl[1]/tr[1]"),
            (RevisionKind::TableRowPropsChange, "1", "/body/tbl[1]/tr[1]")
        ]
    );

    let (xml, doc, _) = apply(&body, &[accept("1")]);
    assert_eq!(
        xml,
        table("", &row(&format!("<w:tblHeader/>{ins}"), "", "머리"))
    );
    assert!(first_table(&doc).rows[0].tbl_header);

    let (xml, doc, _) = apply(&body, &[reject("1")]);
    assert_eq!(
        xml,
        table("", &row(&format!("<w:cantSplit/>{ins}"), "", "머리"))
    );
    assert!(!first_table(&doc).rows[0].tbl_header);
    assert_eq!(
        listed(&doc),
        [(RevisionKind::TableRowInsert, "2", "/body/tbl[1]/tr[1]")]
    );

    let (xml, _, outcome) = apply(&body, &[DocEdit::AcceptAllRevisions]);
    assert_eq!(xml, table("", &row("<w:tblHeader/>", "", "머리")));
    assert_eq!(outcome.skipped_revisions, 0);

    // rejected together with a pending row deletion, the row stays with what it had before
    let del = mark("del", 2);
    let body = table(
        "",
        &row(&format!("<w:tblHeader/>{del}{recorded}"), "", "머리"),
    );
    let (xml, doc, outcome) = apply(&body, &[DocEdit::RejectAllRevisions]);
    assert_eq!(xml, table("", &row("<w:cantSplit/>", "", "머리")));
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 0);
}

#[test]
fn a_cell_property_change_is_dropped_or_put_back() {
    let shd = |fill: &str| format!(r#"<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>"#);
    let width = r#"<w:tcW w:w="3000" w:type="dxa"/>"#;
    let (now, old) = (format!("{width}{}", shd("FFFF00")), shd("00FF00"));
    let cell = |tcpr: &str| table("", &row("", tcpr, "셀"));
    let shading = |doc: &DocxDocument| first_table(doc).rows[0].cells[0].shading.clone();
    let body = cell(&format!(
        "{now}{}",
        change("tcPrChange", 4, &format!("<w:tcPr>{old}</w:tcPr>"))
    ));

    let doc = synth(&body);
    assert_eq!(shading(&doc).as_deref(), Some("FFFF00"));
    assert_eq!(
        listed(&doc),
        [(
            RevisionKind::TableCellPropsChange,
            "4",
            "/body/tbl[1]/tr[1]/tc[1]"
        )]
    );

    for edit in [accept("4"), DocEdit::AcceptAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, cell(&now));
        assert_eq!(shading(&doc).as_deref(), Some("FFFF00"));
        assert_eq!(outcome.skipped_revisions, 0);
    }
    for edit in [reject("4"), DocEdit::RejectAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, cell(&old));
        assert_eq!(shading(&doc).as_deref(), Some("00FF00"));
        assert!(doc.revisions().is_empty());
        assert_eq!(outcome.skipped_revisions, 0);
    }

    // nothing recorded: the cell is cleared
    let body = cell(&format!("{now}{}", change("tcPrChange", 4, "<w:tcPr/>")));
    let (xml, doc, _) = apply(&body, &[reject("4")]);
    assert_eq!(
        xml,
        table(
            "",
            "<w:tr><w:tc><w:tcPr></w:tcPr><w:p><w:r><w:t>셀</w:t></w:r></w:p></w:tc></w:tr>"
        )
    );
    assert_eq!(shading(&doc), None);
}

#[test]
fn a_section_property_change_keeps_the_header_reference() {
    let recorded = change(
        "sectPrChange",
        9,
        &format!("<w:sectPr>{PORTRAIT}</w:sectPr>"),
    );
    let sect = |inner: &str| format!(r#"<w:sectPr w:rsidR="00AB12CD">{inner}</w:sectPr>"#);
    let para = text("본문");
    let body = format!("{para}{}", sect(&format!("{HEADER}{LANDSCAPE}{recorded}")));
    let page = |doc: &DocxDocument| {
        let s = &doc.sections()[0];
        let refs = s
            .header_refs
            .iter()
            .map(|h| h.rel_id.clone())
            .collect::<Vec<_>>();
        (s.width_twips, s.landscape, s.margins.top_twips, refs)
    };
    let header = vec!["rIdH".to_string()];

    let doc = synth(&body);
    assert_eq!(page(&doc), (16838, true, 720, header.clone()));
    assert_eq!(
        listed(&doc),
        [(RevisionKind::SectionPropsChange, "9", "/body")]
    );

    for edit in [accept("9"), DocEdit::AcceptAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(
            xml,
            format!("{para}{}", sect(&format!("{HEADER}{LANDSCAPE}")))
        );
        assert_eq!(page(&doc), (16838, true, 720, header.clone()));
        assert_eq!(outcome.skipped_revisions, 0);
    }
    for edit in [reject("9"), DocEdit::RejectAllRevisions] {
        let (xml, doc, outcome) = apply(&body, &[edit]);
        assert_eq!(
            xml,
            format!("{para}{}", sect(&format!("{HEADER}{PORTRAIT}")))
        );
        assert_eq!(page(&doc), (11906, false, 1440, header.clone()));
        assert!(doc.revisions().is_empty());
        assert_eq!(outcome.skipped_revisions, 0);
    }

    // a section break in a paragraph: listed at the paragraph, the paragraph mark left alone
    let ins = mark("ins", 2);
    let ppr = |sect: &str| p(&format!("<w:pPr><w:rPr>{ins}</w:rPr>{sect}</w:pPr>"));
    let body = format!(
        "{}{para}<w:sectPr/>",
        ppr(&sect(&format!("{LANDSCAPE}{recorded}")))
    );
    let doc = synth(&body);
    assert_eq!(doc.sections()[0].width_twips, 16838);
    assert_eq!(
        listed(&doc),
        [
            (RevisionKind::ParagraphMarkInsert, "2", "/body/p[1]"),
            (RevisionKind::SectionPropsChange, "9", "/body/p[1]")
        ]
    );
    let (xml, doc, _) = apply(&body, &[reject("9")]);
    assert_eq!(xml, format!("{}{para}<w:sectPr/>", ppr(&sect(PORTRAIT))));
    assert_eq!(doc.sections()[0].width_twips, 11906);
}

#[test]
fn a_paragraph_mark_property_change_keeps_the_marks_own_revision() {
    let ins = mark("ins", 2);
    // the recorded properties may themselves say the mark was a tracked insertion
    let recorded = change(
        "rPrChange",
        1,
        &format!("<w:rPr>{}<w:i/></w:rPr>", mark("ins", 8)),
    );
    let para = |rpr: &str| {
        p(&format!(
            r#"<w:pPr><w:jc w:val="center"/><w:rPr>{rpr}</w:rPr></w:pPr><w:r><w:t>끝</w:t></w:r>"#
        ))
    };
    let body = format!(
        "{}{}<w:sectPr/>",
        para(&format!("{ins}<w:b/>{recorded}")),
        text("다음")
    );
    let rest = format!("{}<w:sectPr/>", text("다음"));

    assert_eq!(
        listed(&synth(&body)),
        [
            (RevisionKind::ParagraphMarkInsert, "2", "/body/p[1]"),
            (RevisionKind::RunPropsChange, "1", "/body/p[1]")
        ]
    );

    let (xml, doc, outcome) = apply(&body, &[accept("1")]);
    assert_eq!(xml, format!("{}{rest}", para(&format!("{ins}<w:b/>"))));
    assert_eq!(
        listed(&doc),
        [(RevisionKind::ParagraphMarkInsert, "2", "/body/p[1]")]
    );
    assert_eq!(outcome.skipped_revisions, 0);

    let (xml, doc, outcome) = apply(&body, &[reject("1")]);
    assert_eq!(xml, format!("{}{rest}", para(&format!("{ins}<w:i/>"))));
    assert_eq!(
        listed(&doc),
        [(RevisionKind::ParagraphMarkInsert, "2", "/body/p[1]")]
    );
    assert_eq!(outcome.skipped_revisions, 0);

    // with the mark's insertion accepted as well, both paragraphs stay
    let (xml, doc, outcome) = apply(&body, &[DocEdit::AcceptAllRevisions]);
    assert_eq!(xml, format!("{}{rest}", para("<w:b/>")));
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 0);
}

/// A Korean contract: a fee table with a tracked inserted row, a tracked deleted row and a cell
/// shading change, on a page turned to landscape, with a header.
fn contract() -> String {
    let shd = |fill: &str| format!(r#"<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>"#);
    let shaded = format!(
        "{}{}",
        shd("FFF2CC"),
        change(
            "tcPrChange",
            3,
            &format!("<w:tcPr>{}</w:tcPr>", shd("D9E2F3"))
        )
    );
    let rows = format!(
        "{}{}{}{}",
        row("<w:tblHeader/>", &shaded, "항목"),
        row("", "", "착수금 1,000만원"),
        row(&mark("ins", 1), "", "중도금 2,000만원"),
        row(&mark("del", 2), "", "잔금 3,000만원")
    );
    let sect = format!(
        "<w:sectPr>{HEADER}{LANDSCAPE}{}</w:sectPr>",
        change(
            "sectPrChange",
            4,
            &format!("<w:sectPr>{PORTRAIT}</w:sectPr>")
        )
    );
    format!(
        "{}{}{}{sect}",
        text("제3조 (대금의 지급)"),
        table(r#"<w:tblW w:w="5000" w:type="pct"/>"#, &rows),
        text("위 금액은 부가가치세를 포함한다.")
    )
}

#[test]
fn every_revision_of_a_contract_table_resolves() {
    let body = contract();
    let doc = synth(&body);
    let kinds: Vec<RevisionKind> = doc.revisions().iter().map(|r| r.kind).collect();
    assert_eq!(
        kinds,
        [
            RevisionKind::TableCellPropsChange,
            RevisionKind::TableRowInsert,
            RevisionKind::TableRowDelete,
            RevisionKind::SectionPropsChange
        ]
    );
    let view = |doc: &DocxDocument| {
        let (s, t) = (&doc.sections()[0], first_table(doc));
        (
            row_texts(doc).join(" / "),
            t.rows[0].cells[0].shading.clone().unwrap_or_default(),
            (s.width_twips, s.height_twips, s.landscape),
            s.header_refs.len(),
        )
    };

    let (xml, doc, outcome) = apply(&body, &[DocEdit::AcceptAllRevisions]);
    assert_eq!(outcome.skipped_revisions, 0);
    assert!(doc.revisions().is_empty());
    assert_eq!(
        view(&doc),
        (
            "항목 / 착수금 1,000만원 / 중도금 2,000만원".to_string(),
            "FFF2CC".to_string(),
            (16838, 11906, true),
            1
        )
    );
    assert!(first_table(&doc).rows[0].tbl_header);
    assert_eq!(first_table(&doc).grid_cols_dxa, [3000]);
    assert!(!xml.contains("Change") && !xml.contains("<w:ins") && !xml.contains("<w:del"));
    assert_eq!(doc.blocks().len(), 3);

    let (xml, doc, outcome) = apply(&body, &[DocEdit::RejectAllRevisions]);
    assert_eq!(outcome.skipped_revisions, 0);
    assert!(doc.revisions().is_empty());
    assert_eq!(
        view(&doc),
        (
            "항목 / 착수금 1,000만원 / 잔금 3,000만원".to_string(),
            "D9E2F3".to_string(),
            (11906, 16838, false),
            1
        )
    );
    assert!(first_table(&doc).rows[0].tbl_header);
    assert!(!xml.contains("Change") && !xml.contains("<w:ins") && !xml.contains("<w:del"));
    assert_eq!(doc.blocks().len(), 3);
}

#[test]
fn cell_and_numbering_revisions_are_still_counted_and_left_intact() {
    let cell_ins = format!(r#"<w:cellIns w:id="1" {BY}/>"#);
    let num = format!(
        r#"<w:pPr><w:numPr><w:ins w:id="2" {BY}/><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>"#
    );
    let body = format!(
        "{}{}<w:sectPr/>",
        table("", &row("", &cell_ins, "셀")),
        p(&num)
    );
    for edit in [DocEdit::AcceptAllRevisions, DocEdit::RejectAllRevisions] {
        let (xml, _, outcome) = apply(&body, &[edit]);
        assert_eq!(xml, body);
        assert_eq!(outcome.skipped_revisions, 2);
    }
}
