//! v0.5.0: accepting and rejecting tracked changes, one by `w:id` or all at once. The fixture is
//! shared with `bitefoundry-opc` and only read; synthetic documents are built from it in memory.

use bitefoundry_docx::{
    DocEdit, DocxDocument, DocxError, EditOptions, EditOutcome, RevisionKind, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::{Path, PathBuf};

const DOC: &str = "word/document.xml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const BY: &str = r#"w:author="박편집" w:date="2026-12-06T00:00:00Z""#;
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
/// What is left of a paragraph's `<w:pPr>` once its mark revision is resolved.
const BARE: &str = "<w:pPr><w:rPr></w:rPr></w:pPr>";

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

/// Applies `edits`; returns the new body content, the reopened document and the outcome.
fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> (String, DocxDocument, EditOutcome) {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    let reopened = open_bytes(bytes);
    let xml = String::from_utf8(reopened.read_part_bytes(DOC).unwrap()).unwrap();
    let body = xml.split_once("<w:body>").unwrap().1;
    let body = body
        .rsplit_once("<w:sectPr/></w:body>")
        .map_or(body, |b| b.0);
    (body.to_string(), reopened, outcome)
}

/// The body of `inner` after `edits`.
fn body(inner: &str, edits: &[DocEdit]) -> String {
    apply(&synth(inner), edits).0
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

fn p(content: &str) -> String {
    format!("<w:p>{content}</w:p>")
}

/// A paragraph whose mark carries the revision `mark` (`ins` or `del`) with id `id`.
fn marked(mark: &str, id: u32, content: &str) -> String {
    let mark = format!(r#"<w:{mark} w:id="{id}" {BY}/>"#);
    p(&format!("<w:pPr><w:rPr>{mark}</w:rPr></w:pPr>{content}"))
}

#[test]
fn run_level_insertions_and_deletions_resolve_one_by_one() {
    let ins = format!(r#"<w:ins w:id="1" {BY}>{}</w:ins>"#, r("B"));
    // the deleted text itself spells a tag: only real tags may be renamed
    let text = "C &lt;w:delText&gt; &lt;/w:delText&gt; ";
    let del = format!(
        r#"<w:del w:id="2" {BY}><w:r><w:delText xml:space="preserve">{text}</w:delText></w:r><w:r><w:delInstrText>PAGE</w:delInstrText></w:r></w:del>"#
    );
    let restored = format!(
        r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r><w:r><w:instrText>PAGE</w:instrText></w:r>"#
    );
    let empty = format!(r#"<w:ins w:id="3" {BY}/>"#);
    let a = r("A");
    let inner = p(&format!("{a}{ins}{del}{empty}"));

    let b = r("B");
    assert_eq!(
        body(&inner, &[accept("1")]),
        p(&format!("{a}{b}{del}{empty}"))
    );
    assert_eq!(body(&inner, &[reject("1")]), p(&format!("{a}{del}{empty}")));
    assert_eq!(body(&inner, &[accept("2")]), p(&format!("{a}{ins}{empty}")));
    assert_eq!(
        body(&inner, &[reject("2")]),
        p(&format!("{a}{ins}{restored}{empty}"))
    );
    assert_eq!(body(&inner, &[accept("3")]), p(&format!("{a}{ins}{del}")));

    let missing = synth(&inner).apply_edits_bytes(&[accept("99")], &EditOptions::default());
    assert!(matches!(missing, Err(DocxError::TargetNotFound(t)) if t == "revision 99"));
}

#[test]
fn paragraph_marks_join_or_keep_the_paragraph() {
    let (a, b) = (r("A"), r("B"));
    let joined = p(&format!("{BARE}{a}{b}"));
    let apart = format!("{}{}", p(&format!("{BARE}{a}")), p(&b));

    let deleted = format!("{}{}", marked("del", 1, &a), p(&b));
    assert_eq!(body(&deleted, &[accept("1")]), joined);
    assert_eq!(body(&deleted, &[reject("1")]), apart);

    let inserted = format!("{}{}", marked("ins", 1, &a), p(&b));
    assert_eq!(body(&inserted, &[reject("1")]), joined);
    assert_eq!(body(&inserted, &[accept("1")]), apart);
}

#[test]
fn rejecting_a_tracked_inserted_paragraph_removes_it() {
    let (a, b) = (r("A"), r("B"));
    let doc = synth(&format!("{}{}", p(&a), p(&b)));
    let insert = DocEdit::InsertParagraphAfter {
        after_path: Some("/body/p[1]".to_string()),
        runs: vec![StyledRunInput {
            text: "new".to_string(),
            ..StyledRunInput::default()
        }],
        heading_level: None,
        align: None,
        style_id: None,
        list: None,
    };
    let opts = EditOptions {
        track_all_changes: true,
        ..EditOptions::default()
    };
    let tracked = open_bytes(doc.apply_edits_bytes(&[insert], &opts).unwrap().0);
    assert_eq!(tracked.blocks().len(), 3);
    let mut kinds: Vec<RevisionKind> = tracked.revisions().iter().map(|r| r.kind).collect();
    kinds.sort_by_key(|k| *k as u8);
    assert_eq!(
        kinds,
        [RevisionKind::Insert, RevisionKind::ParagraphMarkInsert]
    );

    let ids: Vec<DocEdit> = tracked.revisions().iter().map(|r| reject(&r.id)).collect();
    let (xml, reopened, _) = apply(&tracked, &ids);
    assert_eq!(xml, format!("{}{}", p(&a), p(&format!("{BARE}{b}"))));
    assert_eq!(reopened.blocks().len(), 2);
    assert!(reopened.revisions().is_empty());
}

#[test]
fn a_join_stays_in_its_container_and_keeps_sections_and_markers() {
    let (a, b, c) = (r("A"), r("B"), r("C"));
    let table = |cell: &str| format!("<w:tbl><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>");

    // a table follows the body paragraph, and the cell paragraph is the last one of its cell
    let inner = format!(
        "{}{}{}",
        marked("del", 1, &a),
        table(&marked("del", 2, &c)),
        p(&b)
    );
    let kept = format!(
        "{}{}{}",
        p(&format!("{BARE}{a}")),
        table(&p(&format!("{BARE}{c}"))),
        p(&b)
    );
    assert_eq!(body(&inner, &[DocEdit::AcceptAllRevisions]), kept);

    let markers = r#"<w:bookmarkEnd w:id="7"/><w:commentRangeEnd w:id="8"/>"#;
    let sect = r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#;
    let last = p(&format!(
        r#"<w:pPr><w:jc w:val="center"/>{sect}</w:pPr>{b}"#
    ));
    let inner = format!("{}{markers}{last}", marked("del", 1, &a));
    assert_eq!(
        body(&inner, &[accept("1")]),
        p(&format!(
            "<w:pPr><w:rPr></w:rPr>{sect}</w:pPr>{a}{markers}{b}"
        ))
    );
}

#[test]
fn consecutive_deleted_marks_join_into_one_paragraph() {
    let (a, b, c) = (r("A"), r("B"), r("C"));
    let inner = format!("{}{}{}", marked("del", 1, &a), marked("del", 2, &b), p(&c));
    // accepting the first leaves the second pending on the joined paragraph
    assert_eq!(
        body(&inner, &[accept("1")]),
        format!("{}{}", marked("del", 2, &format!("{a}{b}")), p(&c))
    );
    assert_eq!(
        body(&inner, &[DocEdit::AcceptAllRevisions]),
        p(&format!("{BARE}{a}{b}{c}"))
    );
    assert_eq!(
        body(&inner, &[accept("1"), accept("2")]),
        p(&format!("{BARE}{a}{b}{c}"))
    );
}

#[test]
fn nested_revisions_resolve_completely() {
    let inner = p(&format!(
        r#"<w:ins w:id="1" {BY}>{}<w:del w:id="2" {BY}><w:r><w:delText>Y</w:delText></w:r></w:del></w:ins>"#,
        r("X")
    ));
    let (xml, doc, _) = apply(&synth(&inner), &[DocEdit::AcceptAllRevisions]);
    assert_eq!(xml, p(&r("X")));
    assert!(doc.revisions().is_empty());
    let (xml, doc, _) = apply(&synth(&inner), &[DocEdit::RejectAllRevisions]);
    assert_eq!(xml, p(""));
    assert!(doc.revisions().is_empty());
}

#[test]
fn structural_revisions_resolve_and_unsupported_ones_are_counted() {
    let table = |tblpr: &str, trpr: &str| {
        format!(
            "<w:tbl><w:tblPr>{tblpr}</w:tblPr><w:tr><w:trPr>{trpr}</w:trPr><w:tc>{}</w:tc></w:tr></w:tbl>",
            p(&r("R"))
        )
    };
    let row = table(
        &format!(r#"<w:tblPrChange w:id="1" {BY}><w:tblPr/></w:tblPrChange>"#),
        &format!(r#"<w:ins w:id="4" {BY}/>"#),
    );
    let sect = |inner: &str| format!("<w:p><w:pPr><w:sectPr>{inner}</w:sectPr></w:pPr></w:p>");
    let changed = sect(&format!(
        r#"<w:sectPrChange w:id="2" {BY}><w:sectPr/></w:sectPrChange>"#
    ));
    let ins = format!(r#"<w:ins w:id="3" {BY}>{}</w:ins>"#, r("O"));
    // a tracked numbering change is not resolved
    let num = p(&format!(
        r#"<w:pPr><w:numPr><w:ins w:id="5" {BY}/><w:numId w:val="1"/></w:numPr></w:pPr>"#
    ));
    let inner = format!("{}{row}{num}{changed}", p(&ins));

    let (xml, doc, outcome) = apply(&synth(&inner), &[DocEdit::AcceptAllRevisions]);
    assert_eq!(
        xml,
        format!("{}{}{num}{}", p(&r("O")), table("", ""), sect(""))
    );
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 1);
    // the rejected inserted row was the only one: its table goes with it
    let (xml, doc, outcome) = apply(&synth(&inner), &[DocEdit::RejectAllRevisions]);
    assert_eq!(xml, format!("{}{num}{}", p(""), sect("")));
    assert!(doc.revisions().is_empty());
    assert_eq!(outcome.skipped_revisions, 1);
}

#[test]
fn the_shipped_contract_resolves_to_no_revisions() {
    let doc = DocxDocument::open(fixture()).unwrap();
    assert!(!doc.revisions().is_empty());
    for (edit, gone) in [
        (DocEdit::AcceptAllRevisions, "<w:delText"),
        (DocEdit::RejectAllRevisions, "</w:ins>"),
    ] {
        let (xml, reopened, outcome) = apply(&doc, &[edit]);
        assert!(reopened.revisions().is_empty());
        assert!(!xml.contains("<w:ins ") && !xml.contains("<w:del ") && !xml.contains(gone));
        assert_eq!(outcome.skipped_revisions, 0);
        assert_eq!(reopened.blocks().len(), doc.blocks().len());
    }
}
