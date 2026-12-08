//! v0.5.0: threaded comments. Reading `commentsExtended.xml` (replies, resolved state) and the
//! quoted span; adding, replying to, resolving and deleting comments. The golden fixture is
//! shared with `bitefoundry-opc` and only read.

use bitefoundry_docx::{
    CommentItem, DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent,
    StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::Path;

const DOC: &str = "word/document.xml";
const COMMENTS: &str = "word/comments.xml";
const EXTENDED: &str = "word/commentsExtended.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const TYPES: &str = "[Content_Types].xml";
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const W14: &str = r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
const COMMENTS_ROOT: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">"#;
const EXTENDED_ROOT: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15">"#;
const COMMENTS_REL: &str = r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml""#;
const EXTENDED_REL: &str = r#"Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml""#;
const COMMENTS_TYPE: &str = r#"<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>"#;
const EXTENDED_TYPE: &str = r#"<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>"#;

fn contract() -> OpcPackage {
    let dir = Path::new(env!("CARGO_MANIFEST_DIR")).join("../bitefoundry-opc/tests/fixtures");
    OpcPackage::open(dir.join("contract_kr.docx")).unwrap()
}

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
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

fn ids(doc: &DocxDocument) -> Vec<&str> {
    doc.comments().iter().map(|c| c.id.as_str()).collect()
}

fn opts(author: &str) -> EditOptions {
    EditOptions {
        author: author.to_string(),
        timestamp_utc: Some("2026-12-07T00:00:00Z".to_string()),
        ..EditOptions::default()
    }
}

fn apply(doc: &DocxDocument, author: &str, edits: &[DocEdit]) -> DocxDocument {
    let (bytes, outcome) = doc.apply_edits_bytes(edits, &opts(author)).unwrap();
    assert_eq!(outcome.applied, edits.len());
    open_bytes(bytes)
}

fn refused(doc: &DocxDocument, edit: DocEdit) -> DocxError {
    doc.apply_edits_bytes(&[edit], &opts("user")).unwrap_err()
}

fn runs(text: &str, bold: bool) -> Vec<StyledRunInput> {
    vec![StyledRunInput {
        text: text.to_string(),
        bold,
        ..StyledRunInput::default()
    }]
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

fn delete(id: &str) -> DocEdit {
    DocEdit::DeleteComment { id: id.to_string() }
}

/// The reference run [`DocEdit::AddComment`] and [`DocEdit::ReplyComment`] write for comment `id`.
fn reference(id: u32) -> String {
    format!(r#"<w:r><w:commentReference w:id="{id}"/></w:r>"#)
}

#[test]
fn blank_document_add_reply_resolve_and_delete_a_thread() {
    const P1: &str = "/body/p[1]";
    const P2: &str = "/body/p[2]";
    let blank = DocxDocument::create_blank().unwrap();
    let doc = apply(
        &blank,
        "Jane Doe",
        &[
            DocEdit::SetParagraph {
                path: P1.to_string(),
                runs: runs("Hello world", true),
                align: None,
                spacing: None,
                indent: None,
                page_break_before: None,
                edit_hyperlinks: false,
                preserve_base_style: false,
            },
            DocEdit::InsertParagraphAfter {
                after_path: Some(P1.to_string()),
                runs: runs("둘째 문단", false),
                heading_level: None,
                align: None,
                style_id: None,
                list: None,
            },
            // inside one run: both ends cut it
            add((P1, Some(6)), (None, Some(9)), "첫 줄\n둘째 <줄>"),
            // from the middle of a paragraph into the next one
            add((P1, Some(9)), (Some(P2), Some(2)), "문단을 넘는 메모"),
            reply("0", "답글"),
        ],
    );
    let xml = part(&doc, DOC);
    let bold = r#"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">"#;
    let first = format!(
        r#"{bold}Hello </w:t></w:r><w:commentRangeStart w:id="0"/>{bold}wor</w:t></w:r><w:commentRangeEnd w:id="0"/>{}<w:commentRangeStart w:id="2"/><w:commentRangeEnd w:id="2"/>{}<w:commentRangeStart w:id="1"/>{bold}ld</w:t></w:r></w:p>"#,
        reference(0),
        reference(2)
    );
    assert!(xml.contains(&first), "{xml}");
    let second = format!(
        r#"<w:t xml:space="preserve">둘째</w:t></w:r><w:commentRangeEnd w:id="1"/>{}<w:r><w:t xml:space="preserve"> 문단</w:t></w:r></w:p>"#,
        reference(1)
    );
    assert!(xml.contains(&second), "{xml}");
    assert_eq!(
        (text(&doc, P1), text(&doc, P2)),
        ("Hello world".to_string(), "둘째 문단".to_string())
    );

    let by = r#"w:author="Jane Doe" w:date="2026-12-07T00:00:00Z" w:initials="JD""#;
    let body = |pid: &str, text: &str| {
        format!(
            r#"<w:p w14:paraId="{pid}"><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p></w:comment>"#
        )
    };
    let comments = format!(
        r#"{COMMENTS_ROOT}<w:comment w:id="0" {by}><w:p><w:r><w:t xml:space="preserve">첫 줄</w:t></w:r></w:p>{}<w:comment w:id="1" {by}>{}<w:comment w:id="2" {by}>{}</w:comments>"#,
        body("00000001", "둘째 &lt;줄&gt;"),
        body("00000002", "문단을 넘는 메모"),
        body("00000003", "답글")
    );
    assert_eq!(part(&doc, COMMENTS), comments);
    let extended = |done: u8| {
        format!(
            r#"{EXTENDED_ROOT}<w15:commentEx w15:paraId="00000001" w15:done="{done}"/><w15:commentEx w15:paraId="00000002" w15:done="0"/><w15:commentEx w15:paraId="00000003" w15:paraIdParent="00000001" w15:done="0"/></w15:commentsEx>"#
        )
    };
    assert_eq!(part(&doc, EXTENDED), extended(0));
    let (rels, types) = (part(&doc, RELS), part(&doc, TYPES));
    for (xml, entry) in [
        (&rels, COMMENTS_REL),
        (&rels, EXTENDED_REL),
        (&types, COMMENTS_TYPE),
        (&types, EXTENDED_TYPE),
    ] {
        assert_eq!(xml.matches(entry).count(), 1, "{entry} in {xml}");
    }

    // resolving touches `commentsExtended.xml` only
    let resolved = apply(&doc, "Jane Doe", &[resolve("0", true)]);
    assert_eq!(
        resolved.read_part_bytes(DOC).unwrap(),
        doc.read_part_bytes(DOC).unwrap()
    );
    assert_eq!(part(&resolved, COMMENTS), comments);
    assert_eq!(part(&resolved, EXTENDED), extended(1));
    assert_eq!(ids(&resolved), ["0", "1", "2"]);
    let (top, across, answer) = (
        comment(&resolved, "0"),
        comment(&resolved, "1"),
        comment(&resolved, "2"),
    );
    assert_eq!(top.text, "첫 줄\n둘째 <줄>");
    assert_eq!(
        (top.author.as_deref(), top.initials.as_deref()),
        (Some("Jane Doe"), Some("JD"))
    );
    assert_eq!(
        (top.quoted_text.as_deref(), top.resolved, top.parent_id),
        (Some("wor"), true, None)
    );
    assert_eq!(
        (across.quoted_text.as_deref(), across.resolved),
        (Some("ld\n둘째"), false)
    );
    assert_eq!(
        (across.anchor_path.as_deref(), answer.anchor_path.as_deref()),
        (Some(P1), Some(P1))
    );
    assert_eq!(
        (answer.parent_id.as_deref(), answer.quoted_text, answer.text),
        (Some("0"), None, "답글".to_string())
    );
    let reopened = apply(&resolved, "Jane Doe", &[resolve("0", false)]);
    assert_eq!(part(&reopened, EXTENDED), extended(0));

    // deleting the parent takes its reply along and leaves the other comment alone
    let deleted = apply(&resolved, "Jane Doe", &[delete("0")]);
    assert_eq!(ids(&deleted), ["1"]);
    assert_eq!(comment(&deleted, "1"), across);
    let xml = part(&deleted, DOC);
    let first = format!(
        r#"{bold}Hello </w:t></w:r>{bold}wor</w:t></w:r><w:commentRangeStart w:id="1"/>{bold}ld</w:t></w:r></w:p>"#
    );
    assert!(xml.contains(&first), "{xml}");
    assert_eq!(xml.matches("<w:comment").count(), 3, "{xml}");
    assert_eq!(
        part(&deleted, EXTENDED),
        format!(
            r#"{EXTENDED_ROOT}<w15:commentEx w15:paraId="00000002" w15:done="0"/></w15:commentsEx>"#
        )
    );
    // ids continue after what is left
    let again = apply(
        &deleted,
        "Jane Doe",
        &[add((P2, None), (None, None), "전체")],
    );
    assert_eq!(ids(&again), ["1", "2"]);
    assert_eq!(
        comment(&again, "2").quoted_text.as_deref(),
        Some("둘째 문단")
    );
    assert!(part(&again, COMMENTS).contains(r#"<w:p w14:paraId="00000003">"#));

    let out_of_range = refused(&doc, add((P1, Some(3)), (None, Some(12)), "x"));
    assert!(
        matches!(out_of_range, DocxError::InvalidEdit(_)),
        "{out_of_range:?}"
    );
    let reversed = refused(&doc, add((P2, Some(1)), (Some(P1), Some(4)), "x"));
    assert!(
        matches!(reversed, DocxError::InvalidEdit(_)),
        "{reversed:?}"
    );
    for edit in [reply("9", "x"), resolve("9", true), delete("9")] {
        let missing = refused(&doc, edit);
        assert!(
            matches!(missing, DocxError::TargetNotFound(_)),
            "{missing:?}"
        );
    }
    // the blank document has no comments part at all
    let nothing = refused(&blank, resolve("0", true));
    assert!(
        matches!(nothing, DocxError::TargetNotFound(_)),
        "{nothing:?}"
    );
}

#[test]
fn legacy_comment_without_para_id_gets_one_on_reply_and_resolve() {
    let doc = open_bytes(contract().source_bytes().to_vec());
    let legacy = comment(&doc, "30");
    assert_eq!(
        (legacy.quoted_text.as_deref(), legacy.resolved),
        (Some("지급 기한은 15일"), false)
    );
    assert!(!part(&doc, COMMENTS).contains("paraId"));

    let out = apply(
        &doc,
        "김철수",
        &[reply("30", "확인했습니다"), resolve("30", true)],
    );
    let comments = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments {W14} {W}><w:comment w:id="30" w:author="박PM" w:date="2026-12-02T12:00:00Z" w:initials="PM"><w:p w14:paraId="00000001"><w:r><w:t>재무팀 승인 완료</w:t></w:r></w:p></w:comment><w:comment w:id="31" w:author="김철수" w:date="2026-12-07T00:00:00Z" w:initials="김"><w:p w14:paraId="00000002"><w:r><w:t xml:space="preserve">확인했습니다</w:t></w:r></w:p></w:comment></w:comments>"#
    );
    assert_eq!(part(&out, COMMENTS), comments);
    assert_eq!(
        part(&out, EXTENDED),
        format!(
            r#"{EXTENDED_ROOT}<w15:commentEx w15:paraId="00000001" w15:done="1"/><w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001" w15:done="0"/></w15:commentsEx>"#
        )
    );
    let (rels, types) = (part(&out, RELS), part(&out, TYPES));
    assert_eq!(rels.matches(EXTENDED_REL).count(), 1, "{rels}");
    assert_eq!(
        rels.matches("relationships/comments\"").count(),
        1,
        "{rels}"
    );
    assert_eq!(types.matches(EXTENDED_TYPE).count(), 1, "{types}");
    let anchor = format!(
        r#"<w:commentRangeEnd w:id="30"/>{}<w:commentRangeStart w:id="31"/><w:commentRangeEnd w:id="31"/>{}<w:r><w:t> 이내입니다.</w:t></w:r>"#,
        reference(30),
        reference(31)
    );
    assert!(part(&out, DOC).contains(&anchor));

    assert_eq!(ids(&out), ["30", "31"]);
    let (parent, answer) = (comment(&out, "30"), comment(&out, "31"));
    assert_eq!(
        (parent.resolved, parent.parent_id, parent.quoted_text),
        (true, None, legacy.quoted_text.clone())
    );
    assert_eq!(
        (
            answer.parent_id.as_deref(),
            answer.resolved,
            answer.initials.as_deref()
        ),
        (Some("30"), false, Some("김"))
    );
    assert_eq!(answer.anchor_path, parent.anchor_path);

    // a range that starts in a plain run, passes a deletion and ends inside an insertion
    let p2 = "/body/p[2]";
    let ranged = apply(
        &doc,
        "김철수",
        &[add((p2, Some(3)), (None, Some(8)), "범위")],
    );
    let cut = r#"<w:r><w:t xml:space="preserve">지급 </w:t></w:r><w:commentRangeStart w:id="31"/><w:r><w:t xml:space="preserve">기한은 </w:t></w:r><w:del w:id="21" w:author="이검토" w:date="2026-12-02T10:00:00Z"><w:r><w:delText>30일</w:delText></w:r></w:del><w:ins w:id="20" w:author="김법무" w:date="2026-12-01T09:00:00Z"><w:r><w:t xml:space="preserve">1</w:t></w:r><w:commentRangeEnd w:id="31"/><w:r><w:commentReference w:id="31"/></w:r><w:r><w:t xml:space="preserve">5일</w:t></w:r></w:ins>"#;
    assert!(part(&ranged, DOC).contains(cut), "{}", part(&ranged, DOC));
    assert_eq!(
        comment(&ranged, "31").quoted_text.as_deref(),
        Some("기한은 1")
    );
    assert_eq!(comment(&ranged, "30").quoted_text, legacy.quoted_text);
    assert_eq!(text(&ranged, p2), text(&doc, p2));
    assert_eq!(ranged.revisions(), doc.revisions());

    // resolving alone also gives the legacy comment its paragraph id
    let only = apply(&doc, "김철수", &[resolve("30", true)]);
    assert!(part(&only, COMMENTS).contains(r#"<w:p w14:paraId="00000001">"#));
    assert_eq!(
        only.read_part_bytes(DOC).unwrap(),
        doc.read_part_bytes(DOC).unwrap()
    );
    assert!(comment(&only, "30").resolved);
}

#[test]
fn reference_only_comments_take_replies_and_are_deleted_with_their_durable_ids() {
    let head = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
    let styled = r#"<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="30"/></w:r>"#;
    let document = |inner: &str| {
        format!(
            r#"{head}<w:document {W}><w:body><w:p><w:r><w:t>본문</w:t></w:r>{inner}</w:p><w:sectPr/></w:body></w:document>"#
        )
    };
    let shared = r#"<w:r><w:t>끝</w:t><w:commentReference w:id="31"/></w:r>"#;
    let comments = format!(
        r#"{head}<w:comments {W} {W14}><w:comment w:id="30" w:author="A"><w:p w14:paraId="0A000001"><w:r><w:t>하나</w:t></w:r></w:p></w:comment><w:comment w:id="31" w:author="B"><w:p w14:paraId="0A000002"><w:r><w:t>둘</w:t></w:r></w:p></w:comment></w:comments>"#
    );
    let durable = |pid: &str, id: &str| {
        format!(r#"<w16cid:commentId w16cid:paraId="{pid}" w16cid:durableId="{id}"/>"#)
    };
    let ids_xml = |entries: &str| {
        format!(
            r#"{head}<w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid">{entries}</w16cid:commentsIds>"#
        )
    };
    let utc = |id: &str| {
        format!(
            r#"<w16cex:commentExtensible w16cex:durableId="{id}" w16cex:dateUtc="2026-12-02T12:00:00Z"/>"#
        )
    };
    let extensible = |entries: &str| {
        format!(
            r#"{head}<w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex">{entries}</w16cex:commentsExtensible>"#
        )
    };
    let both = |f: &dyn Fn(&str) -> String| f("11111111") + &f("22222222");
    let (ids_part, extensible_part) = ("word/commentsIds.xml", "word/commentsExtensible.xml");
    let mut patch = PackagePatch::default();
    patch.replace(DOC, document(&format!("{styled}{shared}")));
    patch.replace(COMMENTS, comments);
    let all_ids = durable("0A000001", "11111111") + &durable("0A000002", "22222222");
    patch.add(ids_part, ids_xml(&all_ids));
    patch.add(extensible_part, extensible(&both(&utc)));
    let doc = open_bytes(contract().save_patched_to_bytes(&patch).unwrap());
    assert_eq!(comment(&doc, "30").quoted_text, None);

    let replied = apply(&doc, "user", &[reply("30", "답글")]);
    let anchor = format!(
        r#"{styled}<w:commentRangeStart w:id="32"/><w:commentRangeEnd w:id="32"/>{}{shared}"#,
        reference(32)
    );
    assert_eq!(part(&replied, DOC), document(&anchor));
    assert_eq!(
        part(&replied, EXTENDED),
        format!(
            r#"{EXTENDED_ROOT}<w15:commentEx w15:paraId="0A000001" w15:done="0"/><w15:commentEx w15:paraId="0A000003" w15:paraIdParent="0A000001" w15:done="0"/></w15:commentsEx>"#
        )
    );
    let answer = comment(&replied, "32");
    assert_eq!(
        (answer.parent_id.as_deref(), answer.quoted_text),
        (Some("30"), None)
    );
    assert_eq!(answer.anchor_path, comment(&replied, "30").anchor_path);

    // the run that only held the reference goes; the reply goes with its parent
    let deleted = apply(&replied, "user", &[delete("30")]);
    assert_eq!(ids(&deleted), ["31"]);
    assert_eq!(part(&deleted, DOC), document(shared));
    assert_eq!(
        part(&deleted, ids_part),
        ids_xml(&durable("0A000002", "22222222"))
    );
    assert_eq!(
        part(&deleted, extensible_part),
        extensible(&utc("22222222"))
    );
    assert!(!part(&deleted, EXTENDED).contains("commentEx "));

    // a run with text keeps it
    let emptied = apply(&deleted, "user", &[delete("31")]);
    assert!(emptied.comments().is_empty());
    assert_eq!(part(&emptied, DOC), document("<w:r><w:t>끝</w:t></w:r>"));
    assert_eq!(part(&emptied, ids_part), ids_xml(""));
    assert_eq!(part(&emptied, extensible_part), extensible(""));
}
