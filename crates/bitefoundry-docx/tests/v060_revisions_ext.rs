//! v0.6.0: accepting and rejecting tracked moves and run / paragraph property changes. The fixture
//! is shared with `bitefoundry-opc` and only read; synthetic documents are built from it in memory.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocxDocument, EditOptions, EditOutcome, InlineSegment, ListKind, ListSpec,
    ParagraphAlign, ParagraphData,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::{Path, PathBuf};

const DOC: &str = "word/document.xml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const BY: &str = r#"w:author="박편집" w:date="2026-12-06T00:00:00Z""#;
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NUM: &str = r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>"#;
const SECT: &str = r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#;

fn fixture() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../bitefoundry-opc/tests/fixtures/contract_kr.docx")
}

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// `contract_kr.docx` with `inner` as its whole body.
fn synth(inner: &str) -> DocxDocument {
    let xml = format!("{HEAD}<w:document {NS}><w:body>{inner}<w:sectPr/></w:body></w:document>");
    let mut patch = PackagePatch::default();
    patch.replace(DOC, xml.into_bytes());
    let package = OpcPackage::open(fixture()).unwrap();
    open_bytes(package.save_patched_to_bytes(&patch).unwrap())
}

/// Applies `edits` to `inner`; returns the new body content, the reopened document and the outcome.
fn apply(inner: &str, edits: &[DocEdit]) -> (String, DocxDocument, EditOutcome) {
    let (bytes, outcome) = synth(inner)
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    let reopened = open_bytes(bytes);
    let xml = String::from_utf8(reopened.read_part_bytes(DOC).unwrap()).unwrap();
    let body = xml.split_once("<w:body>").unwrap().1;
    let body = body.rsplit_once("<w:sectPr/></w:body>").unwrap().0;
    (body.to_string(), reopened, outcome)
}

fn body(inner: &str, edits: &[DocEdit]) -> String {
    apply(inner, edits).0
}

fn accept(id: &str) -> DocEdit {
    DocEdit::AcceptRevision { id: id.to_string() }
}

fn reject(id: &str) -> DocEdit {
    DocEdit::RejectRevision { id: id.to_string() }
}

fn r(text: &str) -> String {
    format!("<w:r><w:t>{text}</w:t></w:r>")
}

fn gone(text: &str) -> String {
    format!("<w:r><w:delText>{text}</w:delText></w:r>")
}

fn p(content: &str) -> String {
    format!("<w:p>{content}</w:p>")
}

fn first(doc: &DocxDocument) -> &ParagraphData {
    match &doc.blocks()[0] {
        BodyBlock::Paragraph(p) => p,
        BodyBlock::Table(_) => panic!("the first block is a table"),
    }
}

/// Bold and italic of the first text run.
fn bold_italic(doc: &DocxDocument) -> (bool, bool) {
    match &first(doc).segments[0] {
        InlineSegment::Text { bold, italic, .. } => (*bold, *italic),
        other => panic!("not a text run: {other:?}"),
    }
}

/// A move named `move1`: two source wrappers (ids 11, 12; `from` is the content of the first) in
/// range 10, one destination wrapper (id 21) in range 20.
fn named_move(from: &str) -> String {
    let source = format!(
        r#"<w:moveFromRangeStart w:id="10" w:name="move1" {BY}/><w:moveFrom w:id="11" {BY}>{from}</w:moveFrom><w:moveFrom w:id="12" {BY}>{}</w:moveFrom><w:moveFromRangeEnd w:id="10"/>"#,
        r("S2")
    );
    let dest = format!(
        r#"<w:moveToRangeStart w:id="20" w:name="move1" {BY}/><w:moveTo w:id="21" {BY}>{}</w:moveTo><w:moveToRangeEnd w:id="20"/>"#,
        r("S1S2")
    );
    format!("{}{}", p(&source), p(&dest))
}

#[test]
fn a_named_move_is_accepted_as_a_whole() {
    let inner = named_move(&gone("S1"));
    let kept = format!("{}{}", p(""), p(&r("S1S2")));
    for id in ["10", "11", "12", "20", "21"] {
        assert_eq!(body(&inner, &[accept(id)]), kept, "by id {id}");
    }
    let (xml, doc, outcome) = apply(&inner, &[DocEdit::AcceptAllRevisions]);
    assert_eq!(xml, kept);
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 0);
}

#[test]
fn a_named_move_is_rejected_as_a_whole() {
    let inner = named_move(&gone("S1"));
    let kept = format!("{}{}", p(&format!("{}{}", r("S1"), r("S2"))), p(""));
    for id in ["10", "11", "12", "20", "21"] {
        assert_eq!(body(&inner, &[reject(id)]), kept, "by id {id}");
    }
    let (xml, doc, outcome) = apply(&inner, &[DocEdit::RejectAllRevisions]);
    assert_eq!(xml, kept);
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 0);
}

#[test]
fn moves_outside_a_named_range_resolve_on_their_own() {
    let from = format!(r#"<w:moveFrom w:id="1" {BY}>{}</w:moveFrom>"#, gone("A"));
    let to = format!(r#"<w:moveTo w:id="2" {BY}>{}</w:moveTo>"#, r("B"));
    let inner = p(&format!("{from}{to}"));
    assert_eq!(body(&inner, &[accept("1")]), p(&to));
    assert_eq!(body(&inner, &[reject("1")]), p(&format!("{}{to}", r("A"))));
    assert_eq!(
        body(&inner, &[accept("2")]),
        p(&format!("{from}{}", r("B")))
    );
    assert_eq!(body(&inner, &[reject("2")]), p(&from));
    assert_eq!(body(&inner, &[DocEdit::AcceptAllRevisions]), p(&r("B")));
    assert_eq!(body(&inner, &[DocEdit::RejectAllRevisions]), p(&r("A")));
}

#[test]
fn rejecting_a_move_keeps_a_deletion_nested_in_its_source() {
    let del = format!(r#"<w:del w:id="30" {BY}>{}</w:del>"#, gone("StayDeleted"));
    let inner = named_move(&format!("{}{del}", gone("Keep")));
    let kept = format!("{}{del}{}", r("Keep"), r("S2"));
    assert_eq!(
        body(&inner, &[reject("11")]),
        format!("{}{}", p(&kept), p(""))
    );
    // rejecting the rest restores the nested deletion through its own revision
    let all = format!("{}{}{}", r("Keep"), r("StayDeleted"), r("S2"));
    assert_eq!(
        body(&inner, &[DocEdit::RejectAllRevisions]),
        format!("{}{}", p(&all), p(""))
    );
}

#[test]
fn an_insertion_inside_deleted_or_moved_out_text_is_not_visible() {
    let ins = |id: u32, text: &str| format!(r#"<w:ins w:id="{id}" {BY}>{}</w:ins>"#, r(text));
    let inner = p(&format!(
        r#"{}<w:del w:id="1" {BY}>{}</w:del><w:moveFrom w:id="3" {BY}>{}</w:moveFrom>"#,
        r("Shown"),
        ins(2, "InDel"),
        ins(4, "InMove")
    ));
    assert_eq!(first(&synth(&inner)).text, "Shown");
}

#[test]
fn a_run_property_change_is_dropped_or_put_back() {
    let run = |rpr: &str| format!("<w:r>{rpr}<w:t>N</w:t></w:r>");
    let change = |old: &str| format!(r#"<w:rPrChange w:id="2" {BY}>{old}</w:rPrChange>"#);

    for old in ["<w:rPr/>", "<w:rPr></w:rPr>", ""] {
        let inner = p(&run(&format!("<w:rPr><w:b/>{}</w:rPr>", change(old))));
        assert_eq!(bold_italic(&synth(&inner)), (true, false));
        let (xml, doc, outcome) = apply(&inner, &[accept("2")]);
        assert_eq!(xml, p(&run("<w:rPr><w:b/></w:rPr>")));
        assert_eq!(bold_italic(&doc), (true, false));
        assert_eq!(outcome.skipped_revisions, 0);
        let (xml, doc, _) = apply(&inner, &[reject("2")]);
        assert_eq!(xml, p(&run("")), "recorded {old:?}");
        assert_eq!(bold_italic(&doc), (false, false));
    }

    let inner = p(&run(&format!(
        "<w:rPr><w:b/>{}</w:rPr>",
        change("<w:rPr><w:i/></w:rPr>")
    )));
    let (xml, doc, _) = apply(&inner, &[DocEdit::RejectAllRevisions]);
    assert_eq!(xml, p(&run("<w:rPr><w:i/></w:rPr>")));
    assert_eq!(bold_italic(&doc), (false, true));
    assert!(doc.revisions().is_empty());
    let (xml, doc, _) = apply(&inner, &[DocEdit::AcceptAllRevisions]);
    assert_eq!(xml, p(&run("<w:rPr><w:b/></w:rPr>")));
    assert!(doc.revisions().is_empty());
}

#[test]
fn a_paragraph_property_change_is_dropped_or_put_back() {
    let mark = "<w:rPr><w:b/></w:rPr>";
    let change = |old: &str| format!(r#"<w:pPrChange w:id="5" {BY}>{old}</w:pPrChange>"#);
    let para = |ppr: &str| p(&format!("{ppr}{}", r("T")));
    let now = format!(r#"<w:jc w:val="center"/>{NUM}{mark}{SECT}"#);
    let inner = para(&format!(
        "<w:pPr>{now}{}</w:pPr>",
        change(r#"<w:pPr><w:jc w:val="left"/></w:pPr>"#)
    ));
    assert_eq!(first(&synth(&inner)).align, ParagraphAlign::Center);

    let (xml, doc, outcome) = apply(&inner, &[accept("5")]);
    assert_eq!(xml, para(&format!("<w:pPr>{now}</w:pPr>")));
    assert_eq!(first(&doc).align, ParagraphAlign::Center);
    assert_eq!(outcome.skipped_revisions, 0);

    let (xml, doc, _) = apply(&inner, &[reject("5")]);
    assert_eq!(
        xml,
        para(&format!(
            r#"<w:pPr><w:jc w:val="left"/>{mark}{SECT}</w:pPr>"#
        ))
    );
    assert_eq!(first(&doc).align, ParagraphAlign::Left);
    assert!(doc.revisions().is_empty());

    // the recorded numbering comes back, and what was added since goes
    let inner = para(&format!(
        r#"<w:pPr><w:pStyle w:val="a"/><w:spacing w:after="120"/>{mark}{}</w:pPr>"#,
        change(&format!("<w:pPr>{NUM}</w:pPr>"))
    ));
    assert_eq!(
        body(&inner, &[DocEdit::RejectAllRevisions]),
        para(&format!("<w:pPr>{NUM}{mark}</w:pPr>"))
    );

    // nothing recorded and nothing of its own: no `<w:pPr>` is left
    for old in ["<w:pPr/>", ""] {
        let inner = para(&format!(
            r#"<w:pPr><w:jc w:val="center"/>{}</w:pPr>"#,
            change(old)
        ));
        assert_eq!(body(&inner, &[reject("5")]), para(""), "recorded {old:?}");
    }
}

#[test]
fn the_reader_ignores_properties_recorded_in_a_paragraph_property_change() {
    let list = Some(ListSpec {
        kind: ListKind::Decimal,
        level: 0,
        num_id: None,
        start_override: None,
    });
    let path = "/body/p[1]".to_string();
    let edit = DocEdit::SetParagraphList { path, list };
    let (bytes, _) = synth(&p(&r("T")))
        .apply_edits_bytes(&[edit], &EditOptions::default())
        .unwrap();
    let numbered = open_bytes(bytes.clone());
    assert!(first(&numbered).list.is_some());

    // the same numbering and an alignment, now only as what the paragraph had before
    let xml = String::from_utf8(numbered.read_part_bytes(DOC).unwrap()).unwrap();
    let open = format!(r#"<w:pPr><w:pPrChange w:id="5" {BY}><w:pPr><w:jc w:val="right"/>"#);
    let xml = xml
        .replace("<w:pPr>", &open)
        .replace("</w:pPr>", "</w:pPr></w:pPrChange></w:pPr>");
    assert!(xml.contains("<w:numId") && xml.contains("</w:pPrChange>"));
    let mut patch = PackagePatch::default();
    patch.replace(DOC, xml.into_bytes());
    let package = OpcPackage::from_bytes(bytes, OpcConfig::default()).unwrap();
    let doc = open_bytes(package.save_patched_to_bytes(&patch).unwrap());
    assert_eq!(first(&doc).list, None);
    assert_eq!(first(&doc).align, ParagraphAlign::Left);
}

#[test]
fn structural_revisions_resolve_and_unsupported_ones_are_counted() {
    let table = |tblpr: &str, trpr: &str, tcpr: &str| {
        format!(
            "<w:tbl><w:tblPr>{tblpr}</w:tblPr><w:tr><w:trPr>{trpr}</w:trPr><w:tc><w:tcPr>{tcpr}</w:tcPr>{}</w:tc></w:tr></w:tbl>",
            p(&r("R"))
        )
    };
    // a tracked cell insertion is not resolved
    let cell = format!(r#"<w:cellIns w:id="5" {BY}/>"#);
    let tracked = table(
        &format!(r#"<w:tblPrChange w:id="1" {BY}><w:tblPr/></w:tblPrChange>"#),
        &format!(r#"<w:del w:id="2" {BY}/>"#),
        &cell,
    );
    let section = |inner: &str| format!("<w:pPr><w:sectPr>{inner}</w:sectPr></w:pPr>");
    let changed = section(&format!(
        r#"<w:sectPrChange w:id="3" {BY}><w:sectPr/></w:sectPrChange>"#
    ));
    let ins = format!(r#"<w:ins w:id="4" {BY}>{}</w:ins>"#, r("O"));
    let inner = format!("{tracked}{}", p(&format!("{changed}{ins}")));

    // the accepted deleted row was the only one: its table goes with it, cell revision included
    let (xml, doc, outcome) = apply(&inner, &[DocEdit::AcceptAllRevisions]);
    assert_eq!(xml, p(&format!("{}{}", section(""), r("O"))));
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 0);
    let (xml, doc, outcome) = apply(&inner, &[DocEdit::RejectAllRevisions]);
    assert_eq!(xml, format!("{}{}", table("", "", &cell), p(&section(""))));
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 1);
}
