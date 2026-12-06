//! v0.5.0: structural diff and redline comparison of two documents. Every redline is resolved both
//! ways: accepting it must give the revised document, rejecting it the original. The fixture is
//! shared with `bitefoundry-opc` and only read; synthetic documents are built from it in memory.

use bitefoundry_docx::{
    BodyBlock, CompareOutcome, DiffKind, DocEdit, DocxDocument, DocxError, EditOptions,
    InlineSegment, RevisionKind,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::{Path, PathBuf};

const DOC: &str = "word/document.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const BY: &str = r#"w:author="검토자" w:date="2026-12-07T00:00:00Z""#;

fn fixture() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../bitefoundry-opc/tests/fixtures/contract_kr.docx")
}

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// `contract_kr.docx` bytes with `inner` as its whole body and one more relationship.
fn synth_bytes(inner: &str, rel: &str) -> Vec<u8> {
    let xml = format!("{HEAD}<w:document {NS}><w:body>{inner}<w:sectPr/></w:body></w:document>");
    let package = OpcPackage::open(fixture()).unwrap();
    let rels = package.read_part_xml_utf8(RELS).unwrap();
    let mut patch = PackagePatch::default();
    patch.replace(DOC, xml.into_bytes());
    patch.replace(
        RELS,
        rels.replace("</Relationships>", &format!("{rel}</Relationships>")),
    );
    package.save_patched_to_bytes(&patch).unwrap()
}

fn synth(inner: &str) -> DocxDocument {
    open_bytes(synth_bytes(inner, ""))
}

fn p(text: &str) -> String {
    format!(r#"<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>"#)
}

fn doc(paragraphs: &[&str]) -> DocxDocument {
    synth(&paragraphs.iter().map(|t| p(t)).collect::<String>())
}

/// A table with one paragraph per `|`-separated part of a cell.
fn table(rows: &[&[&str]]) -> String {
    let cell = |c: &&str| format!("<w:tc>{}</w:tc>", c.split('|').map(p).collect::<String>());
    let row = |r: &&[&str]| format!("<w:tr>{}</w:tr>", r.iter().map(cell).collect::<String>());
    format!(
        "<w:tbl>{}</w:tbl>",
        rows.iter().map(row).collect::<String>()
    )
}

fn opts() -> EditOptions {
    EditOptions {
        author: "검토자".to_string(),
        timestamp_utc: Some("2026-12-07T00:00:00Z".to_string()),
        ..EditOptions::default()
    }
}

/// The text of every paragraph, with the paragraphs of table cells in place.
fn texts(blocks: &[BodyBlock]) -> Vec<String> {
    let mut out = Vec::new();
    for block in blocks {
        match block {
            BodyBlock::Paragraph(p) => out.push(p.text.clone()),
            BodyBlock::Table(t) => {
                let cells = t.rows.iter().flat_map(|r| &r.cells);
                cells.for_each(|c| out.extend(texts(&c.blocks)));
            }
        }
    }
    out
}

fn resolved(doc: &DocxDocument, edit: DocEdit) -> DocxDocument {
    let (bytes, _) = doc.apply_edits_bytes(&[edit], &opts()).unwrap();
    open_bytes(bytes)
}

fn body(doc: &DocxDocument) -> String {
    let xml = String::from_utf8(doc.read_part_bytes(DOC).unwrap()).unwrap();
    let body = xml.split_once("<w:body>").unwrap().1;
    body.rsplit_once("<w:sectPr/>").unwrap().0.to_string()
}

/// Compares, and checks the redline both ways. Returns the redline and its outcome.
fn redline(orig: &DocxDocument, revised: &DocxDocument) -> (DocxDocument, CompareOutcome) {
    let (bytes, outcome) = orig.compare_bytes(revised, &opts()).unwrap();
    let red = open_bytes(bytes);
    let accepted = resolved(&red, DocEdit::AcceptAllRevisions);
    let rejected = resolved(&red, DocEdit::RejectAllRevisions);
    let want_new = texts(resolved(revised, DocEdit::AcceptAllRevisions).blocks());
    let want_old = texts(resolved(orig, DocEdit::AcceptAllRevisions).blocks());
    assert_eq!(
        texts(accepted.blocks()),
        want_new,
        "accept:\n{}",
        body(&red)
    );
    assert_eq!(
        texts(rejected.blocks()),
        want_old,
        "reject:\n{}",
        body(&red)
    );
    assert!(accepted.revisions().is_empty() && rejected.revisions().is_empty());
    let count = |kinds: [RevisionKind; 2]| {
        let of_kind = red.revisions().iter().filter(|r| kinds.contains(&r.kind));
        of_kind.count()
    };
    let ins = count([RevisionKind::Insert, RevisionKind::ParagraphMarkInsert]);
    let del = count([RevisionKind::Delete, RevisionKind::ParagraphMarkDelete]);
    assert_eq!((outcome.insertions, outcome.deletions), (ins, del));
    let mut ids: Vec<&str> = red.revisions().iter().map(|r| r.id.as_str()).collect();
    ids.sort_unstable();
    ids.dedup();
    assert_eq!(ids.len(), red.revisions().len(), "revision ids are unique");
    (red, outcome)
}

const A: &str = "제1조 (목적) 본 계약은 갑과 을의 권리와 의무를 정한다.";
const B: &str = "The term of this agreement is 12 months.";
const C: &str = "제3조 (비밀유지) 을은 업무상 알게 된 비밀을 누설하지 아니한다.";
const NEW: &str = "Payment is due within 30 days of invoice.";
const NEW2: &str = "분쟁은 서울중앙지방법원을 관할로 한다.";

#[test]
fn paragraph_changes_round_trip_both_ways() {
    let b2 = "The term of this agreement is 24 months from signing.";
    let a2 = "제1조 (목적) 본 계약은 갑과 을의 권리 및 책임을 정한다.";
    let cases: &[(&[&str], &[&str])] = &[
        (&[A, B, C], &[A, B, C]),
        (&[A, B, C], &[A, b2, C]),
        (&[A, B, C], &[a2, B, C]),
        (&[A, B, C], &[NEW, A, B, C]),
        (&[A, B, C], &[A, NEW, B, C]),
        (&[A, B, C], &[A, B, C, NEW]),
        (&[A, B, C], &[A, B, C, NEW, NEW2]),
        (&[A, B, C], &[B, C]),
        (&[A, B, C], &[A, C]),
        (&[A, B, C], &[A, B]),
        (&[A, B, C], &[A]),
        // repeated identical paragraphs
        (&[A, A, B, A], &[A, B, A, A]),
        (&[A, A, A], &[A]),
        (&[A], &[A, A, A]),
        // nothing in common: the ends of both sides share the last paragraph
        (&[A, C], &[NEW, B]),
        (&[A, B, C], &[A, NEW, NEW2]),
        (&[A, B, C], &[b2, NEW, a2, NEW2]),
        (&[A, "", C], &[A, C, ""]),
    ];
    for (old, new) in cases {
        let (_, outcome) = redline(&doc(old), &doc(new));
        let changed = old != new;
        assert_eq!(
            outcome.insertions + outcome.deletions > 0,
            changed,
            "{old:?} -> {new:?}"
        );
    }
    let (_, outcome) = redline(&doc(&[A, B, C]), &doc(&[A, b2, C]));
    assert_eq!(outcome.modified_paragraphs, 1);
    assert!(outcome.skipped_table_paths.is_empty());
}

#[test]
fn modified_paragraph_is_redlined_by_word_and_hangul_character() {
    let old = doc(&["을은 갑에게 100만원을 지급한다. Net 30 days."]);
    let new = synth(
        r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>을은 갑에게 200만원을 지불한다. Net 45 days.</w:t></w:r></w:p>"#,
    );
    let (red, outcome) = redline(&old, &new);
    let run = |tag: &str, text: &str| {
        format!(r#"<w:r><w:rPr><w:b/></w:rPr><w:{tag} xml:space="preserve">{text}</w:{tag}></w:r>"#)
    };
    let pair = |id: u32, gone: &str, added: &str| {
        let (del, ins) = (run("delText", gone), run("t", added));
        let next = id + 1;
        format!(r#"<w:del w:id="{id}" {BY}>{del}</w:del><w:ins w:id="{next}" {BY}>{ins}</w:ins>"#)
    };
    // unchanged and inserted text keep the revised run's formatting
    let want = [
        run("t", "을은 갑에게 "),
        pair(1, "100", "200"),
        run("t", "만원을 지"),
        pair(3, "급", "불"),
        run("t", "한다. Net "),
        pair(5, "30", "45"),
        run("t", " days."),
    ];
    assert_eq!(body(&red), format!("<w:p>{}</w:p>", want.concat()));
    assert_eq!((outcome.insertions, outcome.deletions), (3, 3));
}

#[test]
fn whole_paragraph_marks_sit_where_they_can_join() {
    let mark = |name: &str, id: u32| {
        format!(r#"<w:pPr><w:rPr><w:{name} w:id="{id}" {BY}/></w:rPr></w:pPr>"#)
    };
    let gone = |id: u32, text: &str| {
        format!(
            r#"<w:del w:id="{id}" {BY}><w:r><w:delText xml:space="preserve">{text}</w:delText></w:r></w:del>"#
        )
    };
    let run = |text: &str| format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#);
    let added = |id: u32, text: &str| format!(r#"<w:ins w:id="{id}" {BY}>{}</w:ins>"#, run(text));

    // in the middle the paragraph carries its own mark
    let (red, _) = redline(&doc(&[A, B, C]), &doc(&[A, C]));
    let deleted = format!("<w:p>{}{}</w:p>", mark("del", 1), gone(2, B));
    assert_eq!(body(&red), [p(A), deleted, p(C)].concat());
    let (red, _) = redline(&doc(&[A, C]), &doc(&[A, NEW, C]));
    let inserted = format!("<w:p>{}{}</w:p>", mark("ins", 1), added(2, NEW));
    assert_eq!(body(&red), [p(A), inserted, p(C)].concat());

    // at the end of the body the mark of the paragraph before is the tracked one
    let (red, _) = redline(&doc(&[A, B]), &doc(&[A]));
    let before = format!("<w:p>{}{}</w:p>", mark("del", 1), run(A));
    assert_eq!(body(&red), format!("{before}<w:p>{}</w:p>", gone(2, B)));
    let (red, _) = redline(&doc(&[A]), &doc(&[A, NEW]));
    let before = format!("<w:p>{}{}</w:p>", mark("ins", 1), run(A));
    assert_eq!(body(&red), format!("{before}<w:p>{}</w:p>", added(2, NEW)));

    // and so it is right before a table
    let t = table(&[&["x"]]);
    let old = synth(&[p(A), p(B), t.clone(), p(C)].concat());
    let (red, _) = redline(&old, &synth(&[p(A), t.clone(), p(C)].concat()));
    let before = format!("<w:p>{}{}</w:p>", mark("del", 1), run(A));
    let want = format!("{before}<w:p>{}</w:p>{t}{}", gone(2, B), p(C));
    assert_eq!(body(&red), want);
}

#[test]
fn revision_ids_start_above_the_ids_of_the_revised_document() {
    let bookmark = r#"<w:bookmarkStart w:id="40" w:name="b"/><w:bookmarkEnd w:id="40"/>"#;
    let new = synth(&format!(
        "<w:p>{bookmark}<w:r><w:t>{A}</w:t></w:r></w:p>{}",
        p(NEW)
    ));
    let (red, _) = redline(&doc(&[A]), &new);
    let ids: Vec<&str> = red.revisions().iter().map(|r| r.id.as_str()).collect();
    assert_eq!(ids, ["41", "42"]);
}

#[test]
fn inputs_with_their_own_tracked_changes_are_compared_as_accepted() {
    let theirs = r#"w:author="갑" w:date="2026-11-01T00:00:00Z""#;
    let ins = format!(r#"<w:ins w:id="7" {theirs}><w:r><w:t> 추가 문구.</w:t></w:r></w:ins>"#);
    let del = format!(
        r#"<w:del w:id="8" {theirs}><w:r><w:delText>삭제된 문구 </w:delText></w:r></w:del>"#
    );
    let mark = format!(r#"<w:pPr><w:rPr><w:del w:id="9" {theirs}/></w:rPr></w:pPr>"#);
    let run = |text: &str| format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#);
    // accepted: [A + " 추가 문구.", B + C]
    let old = synth(&format!(
        "<w:p>{}{ins}</w:p><w:p>{mark}{del}{}</w:p>{}",
        run(A),
        run(B),
        p(C)
    ));
    // accepted: [A, NEW, B + C]
    let new = synth(&format!(
        "{}<w:p>{}{del}</w:p><w:p>{mark}{}</w:p>{}",
        p(A),
        run(NEW),
        run(B),
        p(C)
    ));
    let (red, outcome) = redline(&old, &new);
    assert_eq!(outcome.modified_paragraphs, 1);
    let ours = red
        .revisions()
        .iter()
        .all(|r| r.author.as_deref() == Some("검토자"));
    assert!(
        ours,
        "the inputs' own revisions are resolved before comparing"
    );
    let accepted = resolved(&red, DocEdit::AcceptAllRevisions);
    assert_eq!(
        texts(accepted.blocks()),
        [A.to_string(), NEW.to_string(), format!("{B}{C}")]
    );
}

#[test]
fn colliding_relationship_ids_keep_the_revised_target() {
    let rel = |url: &str| {
        format!(
            r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{url}" TargetMode="External"/>"#
        )
    };
    let link = |text: &str| {
        format!(
            r#"<w:p><w:r><w:t xml:space="preserve">약관은 </w:t></w:r><w:hyperlink r:id="rId2"><w:r><w:t>{text}</w:t></w:r></w:hyperlink></w:p>"#
        )
    };
    let old = [link("old terms page"), p(B)].concat();
    let new = [link("new terms page"), p(C)].concat();
    let old = open_bytes(synth_bytes(&old, &rel("https://old.example")));
    let new = open_bytes(synth_bytes(&new, &rel("https://new.example")));
    let (red, outcome) = redline(&old, &new);
    assert_eq!(outcome.modified_paragraphs, 2);

    assert_eq!(
        red.read_part_bytes(RELS).unwrap(),
        new.read_part_bytes(RELS).unwrap()
    );
    let xml = body(&red);
    assert_eq!(xml.matches("r:id=").count(), 1, "{xml}");
    assert!(
        xml.contains(r#"<w:delText xml:space="preserve">old</w:delText>"#),
        "{xml}"
    );
    // both resolutions keep the link, and it points where the revised document points
    for edit in [DocEdit::AcceptAllRevisions, DocEdit::RejectAllRevisions] {
        let doc = resolved(&red, edit);
        let BodyBlock::Paragraph(first) = &doc.blocks()[0] else {
            panic!("a paragraph");
        };
        let links: Vec<&str> = first
            .segments
            .iter()
            .filter_map(|s| match s {
                InlineSegment::Text { hyperlink, .. } => hyperlink.as_deref(),
                _ => None,
            })
            .collect();
        assert!(!links.is_empty() && links.iter().all(|l| *l == "https://new.example"));
    }
}

#[test]
fn same_shape_table_cells_are_redlined_and_other_tables_are_skipped() {
    let old = [
        p(A),
        table(&[&["품목", "단가 100원"], &["비고|첫째 줄", "없음"]]),
        p(B),
        table(&[&["a", "b"]]),
        table(&[&["지워질 표"], &["둘째 행"]]),
    ];
    let new = [
        p(A),
        table(&[
            &["품목", "단가 250원"],
            &["비고|첫째 줄|둘째 줄", "해당 없음"],
        ]),
        p(B),
        table(&[&["a", "b", "c"]]),
        p(NEW),
    ];
    let (old, new) = (synth(&old.concat()), synth(&new.concat()));
    let (bytes, outcome) = old.compare_bytes(&new, &opts()).unwrap();
    let red = open_bytes(bytes);
    assert_eq!(
        outcome.skipped_table_paths,
        ["/body/tbl[2]", "/body/tbl[3]"]
    );
    assert_eq!(outcome.modified_paragraphs, 2);

    // the skipped tables are the revised document's whatever is resolved
    let accepted = resolved(&red, DocEdit::AcceptAllRevisions);
    assert_eq!(texts(accepted.blocks()), texts(new.blocks()));
    let rejected = resolved(&red, DocEdit::RejectAllRevisions);
    let mut want = texts(old.blocks());
    want.truncate(7);
    // a paragraph inserted with no paragraph before it in its run leaves its empty mark behind
    want.extend(["a", "b", "c", ""].map(String::from));
    assert_eq!(texts(rejected.blocks()), want);

    // a table of the same shape alone goes both ways
    let old = synth(&table(&[
        &["품목", "단가 100원"],
        &["비고|첫째 줄", "없음"],
    ]));
    let new = synth(&table(&[
        &["품목|규격", "단가 250원"],
        &["첫째 줄", "없음"],
    ]));
    let (_, outcome) = redline(&old, &new);
    assert!(outcome.skipped_table_paths.is_empty());
}

#[test]
fn compare_save_never_overwrites_an_input() {
    let dir = Path::new(env!("CARGO_TARGET_TMPDIR")).join("v050_compare");
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).unwrap();
    let (old_path, new_path) = (dir.join("orig.docx"), dir.join("revised.docx"));
    std::fs::write(&old_path, synth_bytes(&[p(A), p(B)].concat(), "")).unwrap();
    std::fs::write(&new_path, synth_bytes(&[p(A), p(C)].concat(), "")).unwrap();
    let before = (
        std::fs::read(&old_path).unwrap(),
        std::fs::read(&new_path).unwrap(),
    );
    let (old, new) = (
        DocxDocument::open(&old_path).unwrap(),
        DocxDocument::open(&new_path).unwrap(),
    );

    let name = if cfg!(windows) {
        "REVISED.DOCX"
    } else {
        "revised.docx"
    };
    let alias = dir.join("sub").join("..").join(name);
    std::fs::create_dir_all(dir.join("sub")).unwrap();
    for dst in [&old_path, &new_path, &alias] {
        let err = old.compare_save(&new, dst, &opts()).unwrap_err();
        assert!(matches!(err, DocxError::SameSourceAndOutput(_)), "{err}");
    }
    let after = (
        std::fs::read(&old_path).unwrap(),
        std::fs::read(&new_path).unwrap(),
    );
    assert_eq!(before, after);

    let dst = dir.join("redline.docx");
    let outcome = old.compare_save(&new, &dst, &opts()).unwrap();
    assert_eq!(outcome.modified_paragraphs, 1);
    let red = DocxDocument::open(&dst).unwrap();
    assert_eq!(
        texts(resolved(&red, DocEdit::RejectAllRevisions).blocks()),
        [A, B]
    );
    assert_eq!(
        texts(resolved(&red, DocEdit::AcceptAllRevisions).blocks()),
        [A, C]
    );
    let mut names: Vec<String> = std::fs::read_dir(&dir)
        .unwrap()
        .map(|e| e.unwrap().file_name().to_string_lossy().into_owned())
        .collect();
    names.sort();
    assert_eq!(names, ["orig.docx", "redline.docx", "revised.docx", "sub"]);
}

type Row<'a> = (
    DiffKind,
    Option<&'a str>,
    Option<&'a str>,
    Option<&'a str>,
    Option<&'a str>,
);

#[test]
fn diff_lists_only_what_changed() {
    let b2 = "The term of this agreement is 24 months.";
    let old = [
        p(A),
        p(B),
        p("지워질 문단"),
        table(&[&["품목", "단가 100원"]]),
        table(&[&["a", "b"]]),
        p(C),
    ];
    let new = [
        p(NEW),
        p(A),
        p(b2),
        table(&[&["품목", "단가 250원"]]),
        table(&[&["a"], &["b"]]),
        p(C),
    ];
    let (old, new) = (synth(&old.concat()), synth(&new.concat()));
    let diff = old.diff(&new);
    assert_eq!(
        (diff.inserted(), diff.deleted(), diff.modified()),
        (1, 1, 3)
    );
    let rows: Vec<Row> = diff
        .entries
        .iter()
        .map(|e| {
            let (old_path, new_path) = (e.old_path.as_deref(), e.new_path.as_deref());
            (
                e.kind,
                old_path,
                new_path,
                e.old_text.as_deref(),
                e.new_text.as_deref(),
            )
        })
        .collect();
    let cell = "/body/tbl[1]/tr[1]/tc[2]";
    let want = [
        (
            DiffKind::Inserted,
            None,
            Some("/body/p[1]"),
            None,
            Some(NEW),
        ),
        (
            DiffKind::Modified,
            Some("/body/p[2]"),
            Some("/body/p[3]"),
            Some(B),
            Some(b2),
        ),
        (
            DiffKind::Deleted,
            Some("/body/p[3]"),
            None,
            Some("지워질 문단"),
            None,
        ),
        (
            DiffKind::Modified,
            Some(cell),
            Some(cell),
            Some("단가 100원"),
            Some("단가 250원"),
        ),
        (
            DiffKind::Modified,
            Some("/body/tbl[2]"),
            Some("/body/tbl[2]"),
            Some("a | b"),
            Some("a\nb"),
        ),
    ];
    assert_eq!(rows, want);
    assert!(old.diff(&old).entries.is_empty());
}
