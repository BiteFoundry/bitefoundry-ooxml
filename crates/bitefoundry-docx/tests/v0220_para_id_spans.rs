//! v0.22.0: paragraphs addressed by `w14:paraId`, and text replaced or formatted across runs.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocTarget, DocumentProtection, DocxDocument, DocxError, EditOptions,
    EditOutcome, GetContent, HeaderFooterAction, HeaderFooterKind, HeaderFooterSlot, NoteKind,
    ParagraphData, ProtectionKind, StyleRunPatch, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const W14: &str = r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn with_part(doc: &DocxDocument, part: &str, xml: String) -> DocxDocument {
    let package = OpcPackage::from_bytes(doc.to_zip_bytes().unwrap(), OpcConfig::default());
    let mut patch = PackagePatch::default();
    patch.replace(part, xml);
    open(package.unwrap().save_patched_to_bytes(&patch).unwrap())
}

fn rooted(attrs: &str, body: &str) -> DocxDocument {
    let blank = DocxDocument::create_blank().unwrap();
    let xml = format!("<w:document {attrs}><w:body>{body}<w:sectPr/></w:body></w:document>");
    with_part(&blank, "word/document.xml", xml)
}

fn doc(body: &str) -> DocxDocument {
    rooted(&format!("{W} {W14}"), body)
}

fn part(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

fn main_xml(doc: &DocxDocument) -> String {
    part(doc, doc.main_part())
}

/// What the body holds before its `<w:sectPr/>`.
fn body(doc: &DocxDocument) -> String {
    let xml = main_xml(doc);
    let (from, to) = (
        xml.find("<w:body>").unwrap(),
        xml.find("<w:sectPr/>").unwrap(),
    );
    xml[from + 8..to].to_string()
}

fn opts(track: bool) -> EditOptions {
    EditOptions {
        author: "Kim".into(),
        timestamp_utc: Some("2026-12-27T00:00:00Z".into()),
        track_all_changes: track,
        ..EditOptions::default()
    }
}

fn apply(doc: &DocxDocument, edits: &[DocEdit], track: bool) -> (DocxDocument, EditOutcome) {
    let (bytes, outcome) = doc.apply_edits_bytes(edits, &opts(track)).unwrap();
    (open(bytes), outcome)
}

fn fail(doc: &DocxDocument, edit: DocEdit) -> String {
    let err = doc.apply_edits_bytes(&[edit], &opts(false)).unwrap_err();
    err.to_string()
}

fn para(doc: &DocxDocument, path: &str) -> ParagraphData {
    let path = doc.resolve_para_id(path).unwrap();
    match doc.get(&DocTarget::parse(&path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p,
        other => panic!("{path}: {other:?}"),
    }
}

fn insert(after: Option<&str>, text: &str) -> DocEdit {
    DocEdit::InsertParagraphAfter {
        after_path: after.map(str::to_string),
        runs: vec![StyledRunInput {
            text: text.into(),
            ..StyledRunInput::default()
        }],
        heading_level: None,
        align: None,
        style_id: None,
        list: None,
    }
}

fn set(path: &str, text: &str) -> DocEdit {
    DocEdit::SetParagraph {
        path: path.into(),
        runs: vec![StyledRunInput {
            text: text.into(),
            ..StyledRunInput::default()
        }],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    }
}

fn replace(scope: Option<&str>, find: &str, with: &str, nth: Option<usize>) -> DocEdit {
    DocEdit::ReplaceText {
        scope_path: scope.map(str::to_string),
        find: find.into(),
        replace: with.into(),
        regex: false,
        case_sensitive: true,
        match_index: nth,
    }
}

fn pattern(find: &str, with: &str, case_sensitive: bool) -> DocEdit {
    DocEdit::ReplaceText {
        scope_path: None,
        find: find.into(),
        replace: with.into(),
        regex: true,
        case_sensitive,
        match_index: None,
    }
}

fn bold() -> StyleRunPatch {
    StyleRunPatch {
        bold: Some(true),
        ..StyleRunPatch::default()
    }
}

fn format(find: Option<(&str, Option<usize>)>, chars: (Option<usize>, Option<usize>)) -> DocEdit {
    DocEdit::FormatSpan {
        target: "/body/p[1]".into(),
        style: bold(),
        find: find.map(|f| f.0.to_string()),
        regex: false,
        case_sensitive: true,
        match_index: find.and_then(|f| f.1),
        start_char: chars.0,
        end_char: chars.1,
    }
}

fn chars(start: usize, end: usize) -> DocEdit {
    format(None, (Some(start), Some(end)))
}

/// A run with `rpr` as written by hand, and as the editor writes the ones it splits.
fn r(rpr: &str, text: &str) -> String {
    format!("<w:r>{rpr}<w:t>{text}</w:t></w:r>")
}

fn w(rpr: &str, text: &str) -> String {
    format!(r#"<w:r>{rpr}<w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn p(inner: &str) -> String {
    format!("<w:p>{inner}</w:p>")
}

const B: &str = "<w:rPr><w:b/></w:rPr>";
const I: &str = "<w:rPr><w:i/></w:rPr>";

// ---- 1. ids ----

#[test]
fn para_id_is_read_by_namespace_and_in_upper_case() {
    let d = doc(
        r#"<w:p w14:paraId="1a2b3c4d" w:rsidR="00AA"/><w:p w:paraId="11111111"/><w:p w14:paraId="xyz"/><w:tbl><w:tr w14:paraId="22222222"><w:tc><w:p w14:paraId="0000000B"/></w:tc></w:tr></w:tbl>"#,
    );
    assert_eq!(para(&d, "/body/p[1]").para_id.as_deref(), Some("1A2B3C4D"));
    assert_eq!(para(&d, "/body/p[2]").para_id, None);
    assert_eq!(para(&d, "/body/p[3]").para_id, None);
    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    assert_eq!(para(&d, cell).para_id.as_deref(), Some("0000000B"));
    // another prefix for the same namespace
    let uri = "http://schemas.microsoft.com/office/word/2010/wordml";
    let other = format!(r#"{W} xmlns:x="{uri}""#);
    let d = rooted(&other, r#"<w:p x:paraId="0000000C"/>"#);
    assert_eq!(para(&d, "/body/p[1]").para_id.as_deref(), Some("0000000C"));
}

#[test]
fn a_new_paragraph_gets_an_unused_id_and_binds_w14_once() {
    let d = rooted(W, &p(&r("", "a")));
    let edits = [insert(Some("/body/p[1]"), "b"), insert(None, "c")];
    let (out, outcome) = apply(&d, &edits, false);
    assert_eq!(outcome.created_paths, ["/body/p[2]", "/body/p[1]"]);
    let ids = ["/body/p[@paraId=00000001]", "/body/p[@paraId=00000002]"];
    assert_eq!(outcome.created_para_id_paths, ids);
    assert_eq!(main_xml(&out).matches("xmlns:w14=").count(), 1);
    assert_eq!(para(&out, ids[0]).text, "b");
    assert_eq!(para(&out, ids[1]).text, "c");
    // nothing inserted, nothing declared or reported
    let (out, outcome) = apply(&d, &[set("/body/p[1]", "z")], false);
    assert!(!main_xml(&out).contains("w14"));
    assert!(outcome.created_para_id_paths.is_empty());

    let taken = rooted(&format!(r#"{W} xmlns:w14="urn:other""#), &p(""));
    assert!(fail(&taken, insert(None, "x")).contains("w14"));
}

#[test]
fn new_ids_stay_in_range_and_clear_of_every_id_of_the_part() {
    let created = |body: &str| {
        let (_, outcome) = apply(&doc(body), &[insert(None, "x")], false);
        outcome.created_para_id_paths[0].clone()
    };
    // rows and text boxes carry ids too
    let row = r#"<w:p w14:paraId="00000005"/><w:tbl><w:tr w14:paraId="00000009"><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>"#;
    assert_eq!(created(row), "/body/p[@paraId=0000000A]");
    let boxed = r#"<w:p><w:r><w:pict><w:txbxContent><w:p w14:paraId="0000001F"/></w:txbxContent></w:pict></w:r></w:p>"#;
    assert_eq!(created(boxed), "/body/p[@paraId=00000020]");
    let last = r#"<w:p w14:paraId="7FFFFFFE"/>"#;
    assert_eq!(created(last), "/body/p[@paraId=7FFFFFFF]");
    for full in ["7FFFFFFF", "FFFFFFFF"] {
        let body = format!(r#"<w:p w14:paraId="{full}"/><w:p w14:paraId="00000001"/>"#);
        assert_eq!(created(&body), "/body/p[@paraId=00000002]");
    }
}

#[test]
fn para_ids_follow_their_paragraph_through_a_batch() {
    let d = doc(
        r#"<w:p w14:paraId="0000000A"><w:r><w:t>a</w:t></w:r></w:p><w:p w14:paraId="0000000B"><w:r><w:t>b</w:t></w:r></w:p>"#,
    );
    let edits = [
        insert(None, "first"),
        set("/body/p[@paraId=0000000b]", "B"),
        insert(Some("/body/p[@paraId='0000000A']"), "second"),
        set(r#"/body/p[@paraId="0000000C"]"#, "FIRST"),
        DocEdit::DeleteParagraph {
            path: "/body/p[@paraId=0000000D]".into(),
        },
        // the id of a deleted paragraph is not given out again
        insert(None, "third"),
    ];
    let (out, outcome) = apply(&d, &edits, false);
    let texts: Vec<_> = (1..=4)
        .map(|n| para(&out, &format!("/body/p[{n}]")).text)
        .collect();
    assert_eq!(texts, ["third", "FIRST", "a", "B"]);
    assert_eq!(
        outcome.created_para_id_paths.last().unwrap(),
        "/body/p[@paraId=0000000E]"
    );
    let gone = set("/body/p[@paraId=0000000D]", "x");
    let err = out.apply_edits_bytes(&[gone], &opts(false)).unwrap_err();
    assert!(matches!(err, DocxError::TargetNotFound(t) if t == "/body/p[@paraId=0000000D]"));
}

#[test]
fn resolve_para_id_reaches_cells_keeps_the_rest_and_refuses_ambiguity() {
    let d = doc(
        r#"<w:p w14:paraId="0000000A"/><w:tbl><w:tr><w:tc><w:p/><w:p w14:paraId="0000000B"/></w:tc><w:tc><w:p w14:paraId="0000000C"/></w:tc></w:tr></w:tbl><w:p w14:paraId="0000000C"/>"#,
    );
    let ok = |t: &str| d.resolve_para_id(t).unwrap();
    let cell = "/body/tbl[1]/tr[1]/tc[1]";
    assert_eq!(ok("/body/p[@paraId=0000000b]"), format!("{cell}/p[2]"));
    assert_eq!(
        ok(&format!("{cell}/p[@paraId='0000000B']")),
        format!("{cell}/p[2]")
    );
    assert_eq!(
        ok("/body/p[@w14:paraId=0000000A]/sdt[1]"),
        "/body/p[1]/sdt[1]"
    );
    for same in ["/body/p[3]", "/body/tbl[1]", "id:7", "tag:/p[@x"] {
        assert_eq!(ok(same), same);
    }
    let err = |t: &str| d.resolve_para_id(t).unwrap_err();
    assert!(matches!(
        err("/body/p[@paraId=0000000F]"),
        DocxError::TargetNotFound(_)
    ));
    let elsewhere = "/body/tbl[1]/tr[1]/tc[2]/p[@paraId=0000000B]";
    assert!(matches!(err(elsewhere), DocxError::TargetNotFound(_)));
    for bad in [
        "/body/p[@paraId=B]",
        "/body/p[@id=0000000B]",
        "/body/p[@paraId=0000000B",
    ] {
        assert!(matches!(err(bad), DocxError::InvalidPath(_)), "{bad}");
    }
    let twice = err("/body/p[@paraId=0000000C]").to_string();
    assert!(
        twice.contains("tc[2]/p[1]") && twice.contains("/body/p[2]"),
        "{twice}"
    );
}

#[test]
fn stories_give_and_take_their_own_ids() {
    let d = doc(&p(&r("", "body")));
    let header = |edits| DocEdit::EditHeaderFooter {
        section_index: None,
        kind: HeaderFooterKind::Header,
        slot: HeaderFooterSlot::Default,
        edits,
    };
    let edits = [
        DocEdit::SetHeaderFooter {
            section_index: None,
            kind: HeaderFooterKind::Header,
            slot: HeaderFooterSlot::Default,
            action: HeaderFooterAction::Set {
                text_runs: vec![StyledRunInput {
                    text: "old head".into(),
                    ..StyledRunInput::default()
                }],
                align: None,
                page_numbers: None,
            },
        },
        header(vec![
            insert(Some("/hdr/p[1]"), "second"),
            set("/hdr/p[@paraId=00000001]", "SECOND"),
            replace(None, "old", "new", None),
        ]),
        DocEdit::AddNote {
            kind: NoteKind::Footnote,
            path: "/body/p[1]".into(),
            at_char: None,
            text: "one".into(),
        },
        DocEdit::AddNote {
            kind: NoteKind::Footnote,
            path: "/body/p[1]".into(),
            at_char: None,
            text: "two".into(),
        },
    ];
    let (out, outcome) = apply(&d, &edits, false);
    assert_eq!(outcome.created_para_id_paths, ["/hdr/p[@paraId=00000001]"]);
    assert!(!main_xml(&out).contains("paraId"));
    let xml = part(&out, "word/header1.xml");
    assert!(xml.contains(W14) && xml.contains("new head") && xml.contains("SECOND"));

    let note = |id, edits| DocEdit::EditNoteStory {
        kind: NoteKind::Footnote,
        id,
        edits,
    };
    let last = out.notes().iter().map(|n| n.id).max().unwrap();
    let more = |text: &str| insert(Some("/footnote/p[1]"), text);
    let edits = [
        note(
            last,
            vec![more("x"), set("/footnote/p[@paraId=00000001]", "X")],
        ),
        note(last - 1, vec![more("y")]),
    ];
    let (out, outcome) = apply(&out, &edits, false);
    // the second note does not reuse the id the first one took
    assert_eq!(
        outcome.created_para_id_paths,
        [
            "/footnote/p[@paraId=00000001]",
            "/footnote/p[@paraId=00000002]"
        ]
    );
    let xml = part(&out, "word/footnotes.xml");
    assert_eq!(xml.matches("xmlns:w14=").count(), 1);
    assert!(xml.contains(">X<") && xml.contains(">y<"));
}

#[test]
fn resolving_a_paragraph_away_leaves_the_next_one_its_id() {
    let body_xml = r#"<w:p w14:paraId="0000000A"><w:r><w:t>a</w:t></w:r></w:p><w:p w14:paraId="0000000B"><w:r><w:t>b</w:t></w:r></w:p>"#;
    let d = doc(body_xml);
    let (tracked, _) = apply(&d, &[insert(Some("/body/p[1]"), "new")], true);
    let (back, _) = apply(&tracked, &[DocEdit::RejectAllRevisions], false);
    assert_eq!(back.outline().body_paragraph_count, 2);
    assert_eq!(para(&back, "/body/p[@paraId=0000000B]").text, "b");

    let delete = DocEdit::DeleteParagraph {
        path: "/body/p[@paraId=0000000A]".into(),
    };
    let (tracked, _) = apply(&d, &[delete], true);
    let (out, _) = apply(&tracked, &[DocEdit::AcceptAllRevisions], false);
    assert_eq!(out.outline().body_paragraph_count, 1);
    assert_eq!(para(&out, "/body/p[@paraId=0000000B]").text, "b");
    assert!(out.resolve_para_id("/body/p[@paraId=0000000A]").is_err());
}

// ---- 2. replace_text ----

#[test]
fn replace_crosses_runs_and_leaves_the_other_runs_alone() {
    let d = doc(&p(&[r(B, "Hel"), r(I, "lo wor"), r("", "ld!")].concat()));
    let (out, _) = apply(&d, &[replace(None, "lo wor", "p", None)], false);
    assert_eq!(
        body(&out),
        p(&[r(B, "Hel"), w(I, "p"), r("", "ld!")].concat())
    );
    let (out, _) = apply(&d, &[replace(None, "ello world", "i", None)], false);
    assert_eq!(body(&out), p(&[w(B, "Hi"), w("", "!")].concat()));
    // taken out, with a line break and an escaped character put in elsewhere
    let edits = [
        replace(None, "lo wor", "", None),
        replace(None, "!", "\n&", None),
    ];
    let (out, _) = apply(&d, &edits, false);
    let end = r#"<w:r><w:t xml:space="preserve">ld</w:t><w:br/><w:t xml:space="preserve">&amp;</w:t></w:r>"#;
    assert_eq!(body(&out), p(&(r(B, "Hel") + end)));
}

#[test]
fn replace_counts_matches_in_document_order_within_its_scope() {
    let cell = |s: &str| format!("<w:tc>{}</w:tc>", p(&r("", s)));
    let table = format!("<w:tbl><w:tr>{}{}</w:tr></w:tbl>", cell("x x"), cell("x"));
    let marked = format!(r#"<w:p w14:paraId="0000000A">{}</w:p>"#, r("", "x X"));
    let d = doc(&[p(&r("", "x x")), table, marked].concat());
    let text = |edit: DocEdit| {
        let (out, _) = apply(&d, &[edit], false);
        fn texts(blocks: &[BodyBlock], all: &mut Vec<String>) {
            for b in blocks {
                match b {
                    BodyBlock::Paragraph(p) => all.push(p.text.clone()),
                    BodyBlock::Table(t) => t
                        .rows
                        .iter()
                        .flat_map(|r| &r.cells)
                        .for_each(|c| texts(&c.blocks, all)),
                }
            }
        }
        let mut all = Vec::new();
        texts(out.blocks(), &mut all);
        all.join("|")
    };
    assert_eq!(text(replace(None, "x", "o", None)), "o o|o o|o|o X");
    assert_eq!(text(replace(None, "x", "o", Some(1))), "x o|x x|x|x X");
    assert_eq!(text(replace(None, "x", "o", Some(4))), "x x|x x|o|x X");
    assert_eq!(
        text(replace(Some("/body/tbl[1]"), "x", "o", None)),
        "x x|o o|o|x X"
    );
    let second = Some("/body/tbl[1]/tr[1]/tc[2]");
    assert_eq!(text(replace(second, "x", "o", Some(0))), "x x|x x|o|x X");
    let by_id = Some("/body/p[@paraId=0000000A]");
    assert_eq!(text(replace(by_id, "x", "o", None)), "x x|x x|x|o X");
    let any_case = DocEdit::ReplaceText {
        scope_path: by_id.map(str::to_string),
        find: "X".into(),
        replace: "$0".into(),
        regex: false,
        case_sensitive: false,
        match_index: None,
    };
    assert_eq!(text(any_case), "x x|x x|x|$0 $0");
    // no match: nothing to do for all, an error for one that was asked for
    assert_eq!(text(replace(None, "zzz", "o", None)), "x x|x x|x|x X");
    assert!(fail(&d, replace(None, "zzz", "o", Some(0))).contains("match_index 0"));
    assert!(fail(&d, replace(None, "x", "o", Some(6))).contains("6 match(es)"));
    assert!(fail(&d, replace(Some("/body/p[9]"), "x", "o", None)).contains("/body/p[9]"));
}

#[test]
fn replace_takes_a_regex_with_groups_and_refuses_bad_patterns() {
    let d = doc(&p(&[r(B, "Due 2026-"), r("", "12 가격")].concat()));
    let (out, _) = apply(&d, &[pattern(r"(\d+)-(\d+)", "$2/$1", true)], false);
    assert_eq!(para(&out, "/body/p[1]").text, "Due 12/2026 가격");
    let (out, _) = apply(&d, &[pattern("due", "By", false)], false);
    assert_eq!(para(&out, "/body/p[1]").text, "By 2026-12 가격");
    // empty matches are no matches
    let (out, _) = apply(&d, &[pattern("z*", "!", true)], false);
    assert_eq!(body(&out), body(&d));
    for bad in [
        pattern("", "x", true),
        pattern("(", "x", true),
        replace(None, "", "x", None),
    ] {
        let err = d.apply_edits_bytes(&[bad], &opts(false)).unwrap_err();
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{err}");
    }
}

const COMMENT_START: &str = r#"<w:commentRangeStart w:id="3"/>"#;
const COMMENT_END: &str =
    r#"<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>"#;
const MARK_START: &str = r#"<w:bookmarkStart w:id="1" w:name="term"/>"#;
const MARK_END: &str = r#"<w:bookmarkEnd w:id="1"/>"#;

#[test]
fn replace_keeps_bookmarks_and_comments_around_their_text() {
    let d = doc(&p(&[
        &r("", "The "),
        MARK_START,
        &r(B, "Sel"),
        COMMENT_START,
        &r("", "ler"),
        MARK_END,
        &r("", " pays"),
        COMMENT_END,
    ]
    .concat()));
    let (out, _) = apply(&d, &[replace(None, "Seller", "Vendor", None)], false);
    // the comment still covers " pays"
    let want = [
        &r("", "The "),
        MARK_START,
        &w(B, "Vendor"),
        COMMENT_START,
        MARK_END,
        &r("", " pays"),
        COMMENT_END,
    ];
    assert_eq!(body(&out), p(&want.concat()));
    // a match around both: the new text goes where neither ends up empty
    let (out, _) = apply(&d, &[replace(None, "The Seller pays", "Go", None)], false);
    let want = [
        MARK_START,
        COMMENT_START,
        &w("", "Go"),
        MARK_END,
        COMMENT_END,
    ];
    assert_eq!(body(&out), p(&want.concat()));

    // two that share no character cannot both keep text
    let d = doc(&p(&[
        MARK_START,
        &r("", "a"),
        MARK_END,
        COMMENT_START,
        &r("", "b"),
        COMMENT_END,
    ]
    .concat()));
    assert!(fail(&d, replace(None, "ab", "c", None)).contains("bookmark or comment"));
}

const FIELD: [&str; 3] = [
    r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF x </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
    "<w:r><w:t>Clause 3</w:t></w:r>",
    r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
];

fn locked(content: &str, lock: &str) -> String {
    format!(
        r#"<w:sdt><w:sdtPr><w:id w:val="5"/><w:lock w:val="{lock}"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
    )
}

#[test]
fn edits_that_would_break_a_field_or_a_locked_control_are_refused_with_the_place() {
    let field = FIELD.concat();
    let simple = format!(
        r#"<w:fldSimple w:instr=" REF x ">{}</w:fldSimple>"#,
        r("", "Clause 3")
    );
    let inline = locked(&r("", "Clause 3"), "sdtContentLocked");
    for (inner, boundary) in [
        (&field, "<w:fldChar>"),
        (&simple, "<w:fldSimple>"),
        (&inline, "<w:sdt>"),
    ] {
        let d = doc(&p(
            &[&r("", "See "), inner.as_str(), &r("", " now")].concat()
        ));
        for edit in [replace(None, "See Clause", "x", None), chars(5, 6)] {
            let err = fail(&d, edit);
            assert!(
                err.contains("/body/p[1]") && err.contains(boundary),
                "{err}"
            );
        }
        // text next to it is free
        let (out, _) = apply(&d, &[replace(None, "now", "x", None), chars(0, 3)], false);
        assert_eq!(para(&out, "/body/p[1]").text, "See Clause 3 x");
        assert!(body(&out).contains(inner.as_str()));
    }
    for lock in ["contentLocked", "sdtContentLocked"] {
        let block = locked(&p(&r("", "Clause 3")), lock);
        let d = doc(&(p(&r("", "Clause")) + &block));
        let err = fail(&d, replace(None, "Clause", "x", None));
        assert!(
            err.contains("/body/p[2]") && err.contains("locked"),
            "{err}"
        );
        assert!(d
            .apply_edits_bytes(&[replace(None, "Clause", "x", Some(0))], &opts(false))
            .is_ok());
    }
    let open = locked(&p(&r("", "Clause 3")), "sdtLocked");
    let (out, _) = apply(&doc(&open), &[replace(None, "3", "4", None)], false);
    assert_eq!(para(&out, "/body/p[1]").text, "Clause 4");
}

#[test]
fn replace_works_in_a_hyperlink_and_keeps_the_link() {
    let link = |inner: &str| format!(r#"<w:hyperlink w:anchor="t">{inner}</w:hyperlink>"#);
    let d = doc(&p(&[
        r("", "go "),
        link(&[r(I, "he"), r(B, "re")].concat()),
    ]
    .concat()));
    let (out, _) = apply(&d, &[replace(None, "her", "ther", None)], false);
    let want = link(&[w(I, "ther"), w(B, "e")].concat());
    assert_eq!(body(&out), p(&[r("", "go "), want].concat()));
}

#[test]
fn tracked_edits_are_accepted_and_rejected_whole() {
    let d = doc(&p(&[r(B, "one t"), r(I, "wo"), r("", " three")].concat()));
    let edits = [
        replace(None, "two", "2", None),
        format(Some(("three", None)), (None, None)),
    ];
    let (tracked, outcome) = apply(&d, &edits, true);
    assert_eq!(outcome.tracked_revisions_added, 4);
    assert_eq!(para(&tracked, "/body/p[1]").text, "one 2 three");
    let (yes, _) = apply(&tracked, &[DocEdit::AcceptAllRevisions], false);
    let want = [w(B, "one "), w(B, "2"), w("", " "), w(B, "three")];
    assert_eq!(body(&yes), p(&want.concat()));
    let (no, _) = apply(&tracked, &[DocEdit::RejectAllRevisions], false);
    let want = [
        w(B, "one "),
        w(B, "t"),
        w(I, "wo"),
        w("", " "),
        w("", "three"),
    ];
    assert_eq!(body(&no), p(&want.concat()));
    assert!(yes.revisions().is_empty() && no.revisions().is_empty());
}

#[test]
fn enforced_tracking_records_both_and_restricted_formatting_refuses_the_span() {
    let protect = |kind, formatting| DocEdit::SetDocumentProtection {
        protection: Some(DocumentProtection {
            kind,
            enforced: true,
            formatting,
        }),
    };
    let plain = doc(&p(&r("", "abc")));
    let (d, _) = apply(
        &plain,
        &[protect(ProtectionKind::TrackedChanges, false)],
        false,
    );
    let (out, _) = apply(&d, &[replace(None, "b", "x", None), chars(0, 1)], false);
    assert_eq!(out.revisions().len(), 3);
    let (d, _) = apply(
        &plain,
        &[protect(ProtectionKind::TrackedChanges, true)],
        false,
    );
    assert!(fail(&d, chars(0, 1)).contains("protected"));
    let (d, _) = apply(&plain, &[protect(ProtectionKind::ReadOnly, false)], false);
    assert!(fail(&d, replace(None, "b", "x", None)).contains("protected"));
}

// ---- 3. format_span ----

#[test]
fn format_span_takes_the_nth_match_or_all() {
    let d = doc(&p(&r(I, "margin and margin")));
    let both = "<w:rPr><w:b/><w:i/></w:rPr>";
    let (out, _) = apply(
        &d,
        &[format(Some(("margin", Some(1))), (None, None))],
        false,
    );
    assert_eq!(
        body(&out),
        p(&[w(I, "margin and "), w(both, "margin")].concat())
    );
    let (out, _) = apply(&d, &[format(Some(("margin", None)), (None, None))], false);
    let want = [w(both, "margin"), w(I, " and "), w(both, "margin")];
    assert_eq!(body(&out), p(&want.concat()));
    let err = fail(&d, format(Some(("margin", Some(2))), (None, None)));
    assert!(err.contains("2 match(es)"), "{err}");
}

#[test]
fn format_span_counts_unicode_scalars_across_runs_and_anchors() {
    let inner = [
        &r("", "가나"),
        MARK_START,
        &r(I, "다😀e"),
        MARK_END,
        &r("", "f"),
    ]
    .concat();
    let d = doc(&p(&inner));
    let (out, _) = apply(&d, &[chars(1, 4)], false);
    let want = [
        &w("", "가"),
        &w(B, "나"),
        MARK_START,
        &w("<w:rPr><w:b/><w:i/></w:rPr>", "다😀"),
        &w(I, "e"),
        MARK_END,
        &r("", "f"),
    ];
    assert_eq!(body(&out), p(&want.concat()));
    assert!(apply(&d, &[chars(0, 6)], false).1.applied == 1);
    assert!(fail(&d, chars(0, 7)).contains("which has 6"));
}

#[test]
fn format_span_offsets_are_those_of_the_paragraph_text() {
    // the reader leaves the number a page field shows out of the text
    let complex = FIELD
        .concat()
        .replace("REF x", "PAGE")
        .replace("Clause 3", "17");
    let simple = format!(
        r#"<w:fldSimple w:instr=" PAGE ">{}</w:fldSimple>"#,
        r("", "17")
    );
    for field in [complex, simple] {
        let d = doc(&p(
            &[&r("", "Page "), field.as_str(), &r("", " end")].concat()
        ));
        let text = para(&d, "/body/p[1]").text;
        assert_eq!(text, "Page  end");
        let (out, _) = apply(&d, &[chars(6, text.chars().count())], false);
        let want = [&r("", "Page "), field.as_str(), &w("", " "), &w(B, "end")];
        assert_eq!(body(&out), p(&want.concat()));
    }
    // a symbol is a character of the text and stays the element it is
    let sym = r#"<w:sym w:font="Wingdings" w:char="F0FC"/>"#;
    let d = doc(&p(&format!("<w:r><w:t>a</w:t>{sym}<w:t>b</w:t></w:r>")));
    let (out, _) = apply(&d, &[chars(1, 3)], false);
    let want = format!("{}<w:r>{B}{sym}</w:r>{}", w("", "a"), w(B, "b"));
    assert_eq!(body(&out), p(&want));
    let (tracked, _) = apply(&d, &[replace(None, "✓b", "c", None)], true);
    let (back, _) = apply(&tracked, &[DocEdit::RejectAllRevisions], false);
    assert!(body(&back).contains(sym));
}

#[test]
fn format_span_wants_one_way_to_name_the_characters() {
    let d = doc(&(p(&r("", "abc")) + "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"));
    let find = Some(("b", None));
    for bad in [
        format(None, (None, None)),
        format(find, (Some(0), Some(1))),
        format(find, (None, Some(1))),
        format(None, (Some(0), None)),
        format(None, (None, Some(1))),
        chars(1, 1),
        chars(2, 1),
        format(Some(("", None)), (None, None)),
        DocEdit::FormatSpan {
            target: "/body/tbl[1]".into(),
            style: bold(),
            find: Some("b".into()),
            regex: false,
            case_sensitive: true,
            match_index: None,
            start_char: None,
            end_char: None,
        },
        DocEdit::FormatSpan {
            target: "/body/p[1]".into(),
            style: StyleRunPatch::default(),
            find: Some("b".into()),
            regex: false,
            case_sensitive: true,
            match_index: None,
            start_char: None,
            end_char: None,
        },
    ] {
        let err = d.apply_edits_bytes(&[bad], &opts(false)).unwrap_err();
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{err}");
    }
}
