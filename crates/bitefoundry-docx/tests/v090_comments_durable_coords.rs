//! v0.9.0: where a comment's range starts and ends, as Unicode scalar offsets in the reader's
//! paragraph text, and Word 365's durable comment parts (`commentsIds.xml`,
//! `commentsExtensible.xml`) for comments this crate creates. The fixture is shared with
//! `bitefoundry-opc` and only read; synthetic documents are built from it in memory.

use bitefoundry_docx::{
    CommentItem, DocEdit, DocTarget, DocxDocument, EditOptions, GetContent, NoteKind, RevisionKind,
    SanitizeOptions, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::Path;

const DOC: &str = "word/document.xml";
const COMMENTS: &str = "word/comments.xml";
const EXTENDED: &str = "word/commentsExtended.xml";
const IDS: &str = "word/commentsIds.xml";
const EXTENSIBLE: &str = "word/commentsExtensible.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const TYPES: &str = "[Content_Types].xml";
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const BY: &str = r#"w:author="박편집" w:date="2026-12-06T00:00:00Z""#;
const DATE: &str = "2026-12-07T00:00:00Z";
const IDS_ROOT: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid">"#;
const EXTENSIBLE_ROOT: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">"#;
/// The alpha of the Symbol font.
const ALPHA: &str = r#"<w:sym w:font="Symbol" w:char="F061"/>"#;
const PAGE: &str = r#"<w:br w:type="page"/>"#;
const P1: &str = "/body/p[1]";

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// `contract_kr.docx` with `body` as its whole body and `comments` as its only comments.
fn synth(body: &str, comments: &str) -> DocxDocument {
    let dir = Path::new(env!("CARGO_MANIFEST_DIR")).join("../bitefoundry-opc/tests/fixtures");
    let package = OpcPackage::open(dir.join("contract_kr.docx")).unwrap();
    let mut patch = PackagePatch::default();
    let doc = format!("{HEAD}<w:document {W}><w:body>{body}</w:body></w:document>");
    patch.replace(DOC, doc.into_bytes());
    let comments = format!("{HEAD}<w:comments {W}>{comments}</w:comments>");
    patch.replace(COMMENTS, comments.into_bytes());
    open_bytes(package.save_patched_to_bytes(&patch).unwrap())
}

/// A comment as a document Word 2007 wrote has it: no `w14:paraId`.
fn legacy(id: u32) -> String {
    format!(r#"<w:comment w:id="{id}" {BY}><w:p><w:r><w:t>메모</w:t></w:r></w:p></w:comment>"#)
}

fn part(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

fn text(doc: &DocxDocument, path: &str) -> String {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p.text,
        other => panic!("{path}: {other:?}"),
    }
}

fn comment(doc: &DocxDocument, id: &str) -> CommentItem {
    let found = doc.comments().iter().find(|c| c.id == id);
    found.unwrap_or_else(|| panic!("no comment {id}")).clone()
}

/// Start offset, end path and end offset of comment `id`.
fn range(doc: &DocxDocument, id: &str) -> (Option<usize>, Option<String>, Option<usize>) {
    let c = comment(doc, id);
    (c.start_char, c.end_path, c.end_char)
}

fn opts() -> EditOptions {
    EditOptions {
        author: "Jane Doe".to_string(),
        timestamp_utc: Some(DATE.to_string()),
        ..EditOptions::default()
    }
}

fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    let (bytes, outcome) = doc.apply_edits_bytes(edits, &opts()).unwrap();
    assert_eq!(outcome.applied, edits.len());
    open_bytes(bytes)
}

fn set_text(text: &str) -> DocEdit {
    DocEdit::SetParagraph {
        path: P1.to_string(),
        runs: vec![StyledRunInput {
            text: text.to_string(),
            ..StyledRunInput::default()
        }],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    }
}

fn add(start: (&str, Option<usize>), end: (Option<&str>, Option<usize>), text: &str) -> DocEdit {
    DocEdit::AddComment {
        start_path: start.0.to_string(),
        start_char: start.1,
        end_path: end.0.map(str::to_string),
        end_char: end.1,
        text: text.to_string(),
    }
}

fn reply(parent_id: &str, text: &str) -> DocEdit {
    let (parent_id, text) = (parent_id.to_string(), text.to_string());
    DocEdit::ReplyComment { parent_id, text }
}

fn resolve(id: &str, resolved: bool) -> DocEdit {
    let id = id.to_string();
    DocEdit::ResolveComment { id, resolved }
}

fn run(text: &str) -> String {
    format!("<w:r><w:t>{text}</w:t></w:r>")
}

fn reference(id: u32) -> String {
    format!(r#"<w:r><w:commentReference w:id="{id}"/></w:r>"#)
}

#[test]
fn every_one_character_range_reads_back_where_it_was_put() {
    let body = format!(
        r#"<w:p><w:r><w:t>a&amp;b</w:t>{ALPHA}{PAGE}<w:tab/><w:br/><w:t>😀z</w:t></w:r><w:ins w:id="1" {BY}>{}</w:ins><w:del w:id="2" {BY}><w:r><w:delText>gone</w:delText></w:r></w:del>{}</w:p>"#,
        run("in"),
        run("end")
    );
    let base = synth(&body, "");
    let shown = "a&bα\t\n😀zinend";
    assert_eq!(text(&base, P1), shown);

    for (k, ch) in shown.chars().enumerate() {
        let doc = apply(&base, &[add((P1, Some(k)), (None, Some(k + 1)), "메모")]);
        let c = comment(&doc, "0");
        assert_eq!(c.anchor_path.as_deref(), Some(P1), "{k}");
        assert_eq!(
            range(&doc, "0"),
            (Some(k), Some(P1.to_string()), Some(k + 1)),
            "{k}"
        );
        assert_eq!(c.quoted_text, Some(ch.to_string()), "{k}");
        assert_eq!(text(&doc, P1), shown, "{k}");
    }
}

#[test]
fn an_empty_paragraph_and_a_point_reply_have_equal_offsets_and_no_quote() {
    let doc = apply(
        &synth("<w:p/>", ""),
        &[add((P1, None), (None, None), "빈 문단")],
    );
    assert_eq!(range(&doc, "0"), (Some(0), Some(P1.to_string()), Some(0)));
    assert_eq!(comment(&doc, "0").quoted_text, None);

    let blank = DocxDocument::create_blank().unwrap();
    let doc = apply(
        &blank,
        &[
            set_text("Hello world"),
            add((P1, Some(6)), (None, Some(9)), "메모"),
            reply("0", "답글"),
        ],
    );
    assert_eq!(range(&doc, "0"), (Some(6), Some(P1.to_string()), Some(9)));
    let answer = comment(&doc, "1");
    assert_eq!(range(&doc, "1"), (Some(9), Some(P1.to_string()), Some(9)));
    assert_eq!(
        (
            answer.anchor_path.as_deref(),
            answer.quoted_text,
            answer.parent_id.as_deref()
        ),
        (Some(P1), None, Some("0"))
    );
}

#[test]
fn markers_as_written_give_only_the_endpoints_they_show() {
    let mark = |tag: &str, id: u32| format!(r#"<w:commentRange{tag} w:id="{id}"/>"#);
    let deleted = format!(r#"<w:del w:id="1" {BY}><w:r><w:delText>삭제</w:delText></w:r></w:del>"#);
    let body = [
        // a range whose whole text is a tracked deletion
        format!(
            "<w:p>{}{}{deleted}{}{}{}</w:p>",
            run("ab"),
            mark("Start", 5),
            mark("End", 5),
            reference(5),
            run("c")
        ),
        format!("<w:p>{}{}</w:p>", run("x"), reference(6)),
        format!(
            "<w:p>{}{}{}{}</w:p>",
            run("xy"),
            mark("Start", 7),
            run("z"),
            reference(7)
        ),
        format!("<w:p>{}{}{}</w:p>", run("q"), mark("End", 8), reference(8)),
    ];
    let comments: String = (5..=8).map(legacy).collect();
    let doc = synth(&body.concat(), &comments);
    let at = |n: u32| Some(format!("/body/p[{n}]"));

    assert_eq!(range(&doc, "5"), (Some(2), at(1), Some(2)));
    assert_eq!(comment(&doc, "5").quoted_text, None);
    // a reference alone anchors the comment and gives no range
    assert_eq!(comment(&doc, "6").anchor_path, at(2));
    assert_eq!(range(&doc, "6"), (None, None, None));
    assert_eq!(comment(&doc, "7").anchor_path, at(3));
    assert_eq!(range(&doc, "7"), (Some(2), None, None));
    assert_eq!(comment(&doc, "8").anchor_path, at(4));
    assert_eq!(range(&doc, "8"), (None, at(4), Some(1)));
}

#[test]
fn a_range_from_one_cell_into_the_next_reads_back_both_paragraphs() {
    let cell = |text: &str| format!("<w:tc><w:p>{}</w:p></w:tc>", run(text));
    let body = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>{}{}</w:tr></w:tbl><w:p/>"#,
        cell("left"),
        cell("right")
    );
    let (from, to) = (
        "/body/tbl[1]/tr[1]/tc[1]/p[1]",
        "/body/tbl[1]/tr[1]/tc[2]/p[1]",
    );
    let doc = apply(
        &synth(&body, ""),
        &[add((from, Some(2)), (Some(to), Some(3)), "셀을 넘는 메모")],
    );
    let c = comment(&doc, "0");
    assert_eq!(c.anchor_path.as_deref(), Some(from));
    assert_eq!(range(&doc, "0"), (Some(2), Some(to.to_string()), Some(3)));
    assert_eq!(c.quoted_text.as_deref(), Some("ft\nrig"));
}

#[test]
fn a_footnote_offset_counts_a_symbol_and_not_a_page_break() {
    let body = format!("<w:p><w:r>{ALPHA}{ALPHA}{PAGE}<w:t>ab</w:t></w:r></w:p>");
    let base = synth(&body, "");
    assert_eq!(text(&base, P1), "ααab");
    let note = DocEdit::AddNote {
        kind: NoteKind::Footnote,
        path: P1.to_string(),
        at_char: Some(3),
        text: "각주".to_string(),
    };
    let xml = part(&apply(&base, &[note]), DOC);
    let at = |needle: &str| {
        xml.find(needle)
            .unwrap_or_else(|| panic!("{needle} in {xml}"))
    };
    assert!(at(">a</w:t>") < at("<w:footnoteReference"), "{xml}");
    assert!(at("<w:footnoteReference") < at(">b</w:t>"), "{xml}");
}

/// The `<w16cid:commentId>` entries: paragraph id and durable id.
fn id_entries(doc: &DocxDocument) -> Vec<(String, String)> {
    let xml = part(doc, IDS);
    let entries = xml.split("<w16cid:commentId ").skip(1);
    let value = |entry: &str, key: &str| {
        let rest = entry.split_once(&format!(r#"w16cid:{key}=""#)).unwrap().1;
        rest.split_once('"').unwrap().0.to_string()
    };
    entries
        .map(|e| (value(e, "paraId"), value(e, "durableId")))
        .collect()
}

/// `commentsIds.xml` and `commentsExtensible.xml` as this crate writes them for `entries`.
fn durable_parts(entries: &[(String, String)]) -> (String, String) {
    let ids = entries.iter().map(|(pid, did)| {
        format!(r#"<w16cid:commentId w16cid:paraId="{pid}" w16cid:durableId="{did}"/>"#)
    });
    let dates = entries.iter().map(|(_, did)| {
        format!(r#"<w16cex:commentExtensible w16cex:durableId="{did}" w16cex:dateUtc="{DATE}"/>"#)
    });
    (
        format!("{IDS_ROOT}{}</w16cid:commentsIds>", ids.collect::<String>()),
        format!(
            "{EXTENSIBLE_ROOT}{}</w16cex:commentsExtensible>",
            dates.collect::<String>()
        ),
    )
}

#[test]
fn new_comments_get_durable_ids_that_stay_until_their_thread_is_deleted() {
    let blank = DocxDocument::create_blank().unwrap();
    let doc = apply(
        &blank,
        &[
            set_text("Hello world"),
            add((P1, Some(0)), (None, Some(5)), "첫 줄\n둘째 줄"),
            add((P1, Some(6)), (None, Some(11)), "둘째 메모"),
            reply("0", "답글"),
        ],
    );
    let entries = id_entries(&doc);
    let pids: Vec<&str> = entries.iter().map(|e| e.0.as_str()).collect();
    // one entry per comment, keyed by the comment's last paragraph
    assert_eq!(pids, ["00000001", "00000002", "00000003"]);
    assert!(part(&doc, COMMENTS).contains(
        r#"<w:p><w:r><w:t xml:space="preserve">첫 줄</w:t></w:r></w:p><w:p w14:paraId="00000001">"#
    ));
    for (i, (_, did)) in entries.iter().enumerate() {
        let n = u32::from_str_radix(did, 16).unwrap();
        assert!((1..=0x7FFF_FFFE).contains(&n), "{did}");
        assert_eq!(did, &format!("{n:08X}"));
        assert!(entries[..i].iter().all(|e| e.1 != *did), "{entries:?}");
    }
    let (ids, extensible) = durable_parts(&entries);
    assert_eq!(part(&doc, IDS), ids);
    assert_eq!(part(&doc, EXTENSIBLE), extensible);
    for (id, (pid, did)) in ["0", "1", "2"].into_iter().zip(&entries) {
        let c = comment(&doc, id);
        assert_eq!(
            (c.para_id.as_ref(), c.durable_id.as_ref()),
            (Some(pid), Some(did))
        );
    }
    let (rels, types) = (part(&doc, RELS), part(&doc, TYPES));
    for (xml, entry) in [
        (
            &rels,
            r#"Type="http://schemas.microsoft.com/office/2016/09/relationships/commentsIds" Target="commentsIds.xml""#,
        ),
        (
            &rels,
            r#"Type="http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible" Target="commentsExtensible.xml""#,
        ),
        (
            &types,
            r#"<Override PartName="/word/commentsIds.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml"/>"#,
        ),
        (
            &types,
            r#"<Override PartName="/word/commentsExtensible.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"/>"#,
        ),
    ] {
        assert_eq!(xml.matches(entry).count(), 1, "{entry} in {xml}");
    }

    // resolving and reopening touch commentsExtended.xml only
    let mut state = apply(&doc, &[resolve("0", true)]);
    assert!(comment(&state, "0").resolved);
    for _ in 0..2 {
        for name in [DOC, COMMENTS, IDS, EXTENSIBLE, RELS, TYPES] {
            assert_eq!(part(&state, name), part(&doc, name), "{name}");
        }
        state = apply(&state, &[resolve("0", false)]);
    }
    assert_eq!(part(&state, EXTENDED), part(&doc, EXTENDED));

    // a later reply adds its own entry and keeps the others
    let more = apply(&state, &[reply("1", "둘째 답글")]);
    let grown = id_entries(&more);
    assert_eq!(grown[..3], entries[..]);
    assert_eq!((grown.len(), grown[3].0.as_str()), (4, "00000004"));
    assert_eq!(part(&more, RELS), rels);
    assert_eq!(part(&more, TYPES), types);

    // deleting a thread takes its entries out of both parts
    let cut = apply(
        &more,
        &[DocEdit::DeleteComment {
            id: "0".to_string(),
        }],
    );
    let left = [grown[1].clone(), grown[3].clone()];
    assert_eq!(id_entries(&cut), left);
    let (ids, extensible) = durable_parts(&left);
    assert_eq!(part(&cut, IDS), ids);
    assert_eq!(part(&cut, EXTENSIBLE), extensible);

    let sanitize = SanitizeOptions {
        remove_comments: true,
        ..SanitizeOptions::default()
    };
    let clean = open_bytes(more.sanitize_bytes(&sanitize).unwrap().0);
    for name in [COMMENTS, EXTENDED, IDS, EXTENSIBLE] {
        assert!(clean.read_part_bytes(name).is_err(), "{name}");
    }
    assert!(!part(&clean, RELS).contains("omments"));
    assert!(!part(&clean, TYPES).contains("omments"));
    assert!(clean.comments().is_empty());
}

#[test]
fn a_comment_written_without_a_durable_id_is_not_given_one() {
    let body = format!(
        r#"<w:p><w:commentRangeStart w:id="5"/>{}<w:commentRangeEnd w:id="5"/>{}</w:p>"#,
        run("본문"),
        reference(5)
    );
    let base = synth(&body, &legacy(5));
    assert_eq!(comment(&base, "5").durable_id, None);

    let resolved = apply(&base, &[resolve("5", true)]);
    assert!(resolved.read_part_bytes(IDS).is_err());
    assert!(resolved.read_part_bytes(EXTENSIBLE).is_err());

    let answered = apply(&base, &[reply("5", "답글")]);
    let (parent, answer) = (comment(&answered, "5"), comment(&answered, "6"));
    assert_eq!(parent.para_id.as_deref(), Some("00000001"));
    assert_eq!(parent.durable_id, None);
    assert_eq!(answer.parent_id.as_deref(), Some("5"));
    let entries = id_entries(&answered);
    assert_eq!(entries.len(), 1);
    assert_eq!(
        (answer.para_id.as_ref(), answer.durable_id.as_ref()),
        (Some(&entries[0].0), Some(&entries[0].1))
    );
}

#[test]
fn a_new_revision_id_is_above_grid_cell_and_move_range_ids() {
    let body = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:tblGridChange w:id="50"><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid></w:tblGridChange></w:tblGrid><w:tr><w:tc><w:tcPr><w:cellMerge w:id="60" {BY} w:vMerge="rest"/></w:tcPr><w:p>{}</w:p></w:tc></w:tr></w:tbl><w:p><w:moveFromRangeStart w:id="70" w:name="move1" {BY}/>{}<w:moveFromRangeEnd w:id="70"/></w:p><w:p>{}</w:p>"#,
        run("셀"),
        run("옮김"),
        run("본문")
    );
    let edit = DocEdit::SetParagraph {
        path: "/body/p[2]".to_string(),
        runs: vec![StyledRunInput {
            text: "새 본문".to_string(),
            ..StyledRunInput::default()
        }],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    };
    let tracked = EditOptions {
        track_all_changes: true,
        ..opts()
    };
    let (bytes, _) = synth(&body, "")
        .apply_edits_bytes(&[edit], &tracked)
        .unwrap();
    let doc = open_bytes(bytes);
    let new = doc
        .revisions()
        .iter()
        .filter(|r| matches!(r.kind, RevisionKind::Insert | RevisionKind::Delete));
    let ids: Vec<u64> = new.map(|r| r.id.parse().unwrap()).collect();
    assert!(!ids.is_empty());
    assert!(ids.iter().all(|id| *id > 70), "{ids:?}");
}
