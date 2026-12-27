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

// ---- 4. ids, tags and records of valid but unusual XML ----

const URI14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";

/// [`apply`] whose result is a valid document.
fn sound(doc: &DocxDocument, edits: &[DocEdit], track: bool) -> (DocxDocument, EditOutcome) {
    let (out, outcome) = apply(doc, edits, track);
    let report = bitefoundry_docx::validate(&out.to_zip_bytes().unwrap());
    assert!(report.valid, "{:?}\n{}", report.errors, main_xml(&out));
    (out, outcome)
}

fn delete(path: &str) -> DocEdit {
    DocEdit::DeleteParagraph { path: path.into() }
}

fn head(edits: Vec<DocEdit>) -> DocEdit {
    DocEdit::EditHeaderFooter {
        section_index: None,
        kind: HeaderFooterKind::Header,
        slot: HeaderFooterSlot::Default,
        edits,
    }
}

#[test]
fn an_id_deleted_in_a_batch_is_not_given_out_again() {
    let two = r#"<w:p w14:paraId="00000001"/><w:p w14:paraId="00000002"/>"#;
    let d = doc(two);
    let stale = |root: &str| {
        vec![
            delete(&format!("{root}/p[2]")),
            insert(None, "new"),
            set(&format!("{root}/p[@paraId=00000002]"), "stale"),
        ]
    };
    let missing = |d: &DocxDocument, edits: &[DocEdit]| {
        let err = d.apply_edits_bytes(edits, &opts(false)).unwrap_err();
        assert!(matches!(err, DocxError::TargetNotFound(_)), "{err}");
    };
    missing(&d, &stale("/body"));
    let (_, outcome) = sound(&d, &stale("/body")[..2], false);
    assert_eq!(outcome.created_para_id_paths, ["/body/p[@paraId=00000003]"]);

    // in a story, also when two edits of it do that
    let set_head = DocEdit::SetHeaderFooter {
        section_index: None,
        kind: HeaderFooterKind::Header,
        slot: HeaderFooterSlot::Default,
        action: HeaderFooterAction::Set {
            text_runs: vec![],
            align: None,
            page_numbers: None,
        },
    };
    let (d, _) = apply(&d, &[set_head], false);
    let d = with_part(
        &d,
        "word/header1.xml",
        format!("<w:hdr {W} {W14}>{two}</w:hdr>"),
    );
    missing(&d, &[head(stale("/hdr"))]);
    let mut edits = stale("/hdr");
    let rest = edits.split_off(1);
    missing(&d, &[head(edits), head(rest)]);
}

#[test]
fn an_id_a_raw_edit_wrote_is_not_given_out_again() {
    let d = doc(r#"<w:p w14:paraId="00000001"/><w:p w14:paraId="00000002"/>"#);
    let edits = [
        DocEdit::RawSet(bitefoundry_opc::RawSet {
            part_path: "/word/document.xml".into(),
            xpath: "/w:document/w:body/w:p[2]".into(),
            action: bitefoundry_opc::RawAction::Replace,
            xml_fragment: Some(r#"<w:p w14:paraId="00000005"/>"#.into()),
            attr_name: None,
            attr_value: None,
            attr_value_from_op: None,
        }),
        delete("/body/p[@paraId=00000005]"),
        insert(None, "new"),
    ];
    let (_, outcome) = sound(&d, &edits, false);
    assert_eq!(outcome.created_para_id_paths, ["/body/p[@paraId=00000006]"]);
}

#[test]
fn paired_run_children_keep_their_end_tag() {
    let br = r#"<w:br w:type="textWrapping"></w:br>"#;
    let sym = r#"<w:sym w:font="Wingdings" w:char="F0FC"></w:sym>"#;
    let d = doc(&p(&format!("<w:r><w:t>ab</w:t>{br}<w:t>cd</w:t></w:r>")));
    for (edit, first, bold_first) in [
        (replace(None, "b", "x", None), "ax", false),
        (chars(0, 1), "ab", true),
    ] {
        for track in [false, true] {
            let (out, _) = sound(&d, std::slice::from_ref(&edit), track);
            assert!(body(&out).contains(br), "{}", body(&out));
            assert_eq!(para(&out, "/body/p[1]").text, format!("{first}\ncd"));
            assert_eq!(body(&out).contains("<w:b/>"), bold_first);
        }
    }
    let (out, _) = sound(&d, &[set("/body/p[1]", "ab\ncX")], false);
    assert!(body(&out).contains(br), "{}", body(&out));

    // the offsets are those of the text the reader gives
    let d = doc(&p(&format!("<w:r><w:t>a</w:t>{sym}<w:t>b</w:t></w:r>")));
    assert_eq!(para(&d, "/body/p[1]").text, "a✓b");
    let (out, _) = sound(&d, &[chars(1, 2)], false);
    let want = format!("{}<w:r>{B}{sym}</w:r>{}", w("", "a"), w("", "b"));
    assert_eq!(body(&out), p(&want));
}

#[test]
fn split_runs_keep_their_tag_prefix_attributes_and_namespaces() {
    let wml = W.trim_start_matches("xmlns:w=");
    let root = format!("{W} {W14} xmlns:x={wml}");
    let d = rooted(
        &root,
        r#"<x:p w14:paraId="0000000A"><x:r><x:rPr><x:i/></x:rPr><x:t>abc</x:t></x:r></x:p>"#,
    );
    let (out, _) = sound(&d, &[chars(0, 1)], false);
    let run = |rpr: &str, text: &str| {
        format!(r#"<x:r><x:rPr>{rpr}<x:i/></x:rPr><w:t xml:space="preserve">{text}</w:t></x:r>"#)
    };
    let want = format!(
        r#"<x:p w14:paraId="0000000A">{}{}</x:p>"#,
        run("<w:b/>", "a"),
        run("", "bc")
    );
    assert_eq!(body(&out), want);
    // the recorded change leaves the properties the run had
    let (out, _) = sound(&d, &[chars(0, 1)], true);
    assert!(body(&out).contains("<x:rPr><w:b/><x:i/><w:rPrChange "));
    let (back, _) = sound(&out, &[DocEdit::RejectAllRevisions], false);
    assert_eq!(body(&back), want.replace("<w:b/>", ""));
    let (out, _) = sound(&d, &[set("/body/p[1]", "abX")], false);
    assert!(body(&out).ends_with("</x:p>"));
    let (out, _) = sound(&rooted(&root, "<x:p/>"), &[set("/body/p[1]", "new")], false);
    assert!(body(&out).starts_with("<x:p>") && body(&out).ends_with("</x:p>"));

    let open = r#"<w:r w:rsidR="00AA00AA" xmlns:u="urn:u">"#;
    let rpr = "<w:rPr><w:i/><u:y/></w:rPr>";
    let run = |rpr: &str, inner: &str| format!("{open}{rpr}{inner}</w:r>");
    let text = |t: &str| format!(r#"<w:t xml:space="preserve">{t}</w:t>"#);
    let d = doc(&p(&run(rpr, "<w:t>abc</w:t><u:z/>")));
    let (out, _) = sound(&d, &[chars(0, 1)], false);
    let want = [
        run("<w:rPr><w:b/><w:i/><u:y/></w:rPr>", &text("a")),
        run(rpr, &text("bc")),
        run(rpr, "<u:z/>"),
    ];
    assert_eq!(body(&out), p(&want.concat()));
    for track in [false, true] {
        let edits = [replace(None, "b", "x", None)];
        let (out, _) = sound(&d, &edits, track);
        assert!(body(&out).matches(open).count() >= 2);
        let (out, _) = sound(&d, &[set("/body/p[1]", "aXc")], track);
        assert!(body(&out).matches(open).count() >= 2);
    }

    // what an insertion around the run declares goes along with text that leaves it
    let ins = format!(
        r#"<w:ins w:id="7" w:author="Alice" xmlns:u="urn:u"><w:r>{rpr}<w:t>abc</w:t></w:r><w:r>{rpr}<w:t>d</w:t></w:r></w:ins>"#
    );
    sound(&doc(&p(&ins)), &[replace(None, "b", "x", None)], true);
}

#[test]
fn joined_paragraphs_keep_the_namespaces_of_what_survives() {
    let wml = W.trim_start_matches("xmlns:w=");
    let text =
        |prefix: &str, t: &str| format!("<{prefix}:r><{prefix}:t>{t}</{prefix}:t></{prefix}:r>");
    let mark =
        |kind: &str| format!(r#"<w:pPr><w:rPr><w:{kind} w:id="1" w:author="A"/></w:rPr></w:pPr>"#);
    // the start tag of the first paragraph goes; its prefix may mean something else in the next
    for (root, next) in [("", ""), (r#" xmlns:x="urn:x""#, "<x:other/>")] {
        let d = rooted(
            &format!("{W} {W14}{root}"),
            &format!(
                r#"<w:p xmlns:x={wml} w14:paraId="0000000A">{}{}</w:p><w:p w14:paraId="0000000B">{}{next}</w:p>"#,
                mark("ins"),
                text("x", "a"),
                text("w", "b")
            ),
        );
        let (out, _) = sound(&d, &[DocEdit::RejectAllRevisions], false);
        assert_eq!(para(&out, "/body/p[@paraId=0000000B]").text, "ab");
        assert!(body(&out).contains(r#"<w:p w14:paraId="0000000B">"#));
    }
    // the start tag of the next one goes
    let next = format!(
        r#"<x:p xmlns:x={wml} w14:paraId="0000000B"><x:pPr><x:rPr><x:ins x:id="2" x:author="A"/></x:rPr></x:pPr>{}</x:p>"#,
        text("x", "b")
    );
    let empty = format!("<x:p xmlns:x={wml}/>");
    for (next, joined) in [(next, "ab"), (empty, "a")] {
        let first = format!(
            r#"<w:p w14:paraId="0000000A">{}{}</w:p>"#,
            mark("del"),
            text("w", "a")
        );
        let edit = DocEdit::AcceptRevision { id: "1".into() };
        let (out, _) = sound(&doc(&(first + &next)), &[edit], false);
        assert_eq!(para(&out, "/body/p[@paraId=0000000A]").text, joined);
    }
}

#[test]
fn enforced_tracking_records_who_formatted_an_insertion() {
    let tracked = DocEdit::SetDocumentProtection {
        protection: Some(DocumentProtection {
            kind: ProtectionKind::TrackedChanges,
            enforced: true,
            formatting: false,
        }),
    };
    let ins = |inner: &str| {
        p(&format!(
            r#"<w:ins w:id="7" w:author="Alice" w:date="2026-01-01T00:00:00Z">{inner}</w:ins>"#
        ))
    };
    let (d, _) = apply(&doc(&ins(&r(I, "abc"))), &[tracked], false);
    let (out, outcome) = sound(&d, &[chars(1, 2)], false);
    assert_eq!(outcome.tracked_revisions_added, 1);
    let record = format!(
        r#"<w:rPr><w:b/><w:i/><w:rPrChange w:id="8" w:author="Kim" w:date="2026-12-27T00:00:00Z">{I}</w:rPrChange></w:rPr>"#
    );
    let want = ins(&[w(I, "a"), w(&record, "b"), w(I, "c")].concat());
    assert_eq!(body(&out), want);

    // with tracking off there is no new record, and one that is there stays
    let (out, outcome) = sound(&doc(&ins(&r(I, "abc"))), &[chars(1, 2)], false);
    assert_eq!(outcome.tracked_revisions_added, 0);
    assert!(!body(&out).contains("rPrChange"));
    let (out, _) = sound(&doc(&want), &[replace(None, "b", "x", None)], false);
    assert!(body(&out).contains(r#"w:author="Kim""#));
    let underline = DocEdit::FormatSpan {
        target: "/body/p[1]".into(),
        style: StyleRunPatch {
            underline: Some(true),
            ..StyleRunPatch::default()
        },
        find: Some("b".into()),
        regex: false,
        case_sensitive: true,
        match_index: None,
        start_char: None,
        end_char: None,
    };
    let (out, _) = sound(&doc(&want), &[underline], false);
    assert!(body(&out).contains(r#"<w:rPrChange w:id="8" w:author="Kim""#));
}

#[test]
fn paired_range_markers_keep_their_text() {
    let comment = DocEdit::AddComment {
        start_path: "/body/p[1]".into(),
        end_path: None,
        start_char: Some(1),
        end_char: Some(3),
        text: "why".into(),
    };
    let (d, _) = apply(&doc(&p(&r("", "abcd"))), &[comment], false);
    let mut xml = main_xml(&d);
    for name in ["commentRangeStart", "commentRangeEnd"] {
        let from = xml.find(&format!("<w:{name}")).unwrap();
        let to = from + xml[from..].find("/>").unwrap();
        xml.replace_range(to..to + 2, &format!("></w:{name}>"));
    }
    let d = with_part(&d, "word/document.xml", xml);
    assert_eq!(d.comments()[0].quoted_text.as_deref(), Some("bc"));
    let (out, _) = sound(&d, &[replace(None, "abcd", "word", None)], false);
    assert_eq!(out.comments()[0].quoted_text.as_deref(), Some("word"));

    // a marker that moves to a neighbour moves whole
    let start = r#"<w:bookmarkStart w:id="1" w:name="n"></w:bookmarkStart>"#;
    let end = r#"<w:bookmarkEnd w:id="1"></w:bookmarkEnd>"#;
    let d = doc(&[
        p(&(start.to_string() + &r("", "a"))),
        p(&(r("", "b") + end)),
    ]
    .concat());
    let (out, _) = sound(&d, &[delete("/body/p[1]")], false);
    assert_eq!(body(&out), p(&[start, &r("", "b"), end].concat()));
}

#[test]
fn a_match_that_is_only_partly_in_a_hyperlink_is_refused() {
    let link = |t: &str| format!(r#"<w:hyperlink w:anchor="dest">{}</w:hyperlink>"#, r("", t));
    let d = doc(&p(&[
        r("", "prefix "),
        link("link"),
        link("next"),
        r("", " end"),
    ]
    .concat()));
    for (find, with) in [
        ("prefix link", "new link"),
        ("prefix li", ""),
        ("linknext", "x"),
        ("next end", "x"),
    ] {
        for track in [false, true] {
            let edit = replace(None, find, with, None);
            let err = d.apply_edits_bytes(&[edit], &opts(track)).unwrap_err();
            let shown = err.to_string();
            assert!(
                matches!(err, DocxError::TokenCrossesBoundary { .. })
                    && shown.contains("/body/p[1]")
                    && shown.contains("<w:hyperlink>"),
                "{shown}"
            );
        }
    }
    // each side by itself is free, and a format goes across
    let edits = [
        replace(None, "prefix", "new", None),
        replace(None, "link", "site", None),
        chars(2, 6),
    ];
    let (out, _) = sound(&d, &edits, false);
    assert_eq!(para(&out, "/body/p[1]").text, "new sitenext end");
    assert_eq!(body(&out).matches("<w:hyperlink ").count(), 2);
}

#[test]
fn a_section_break_takes_a_para_id() {
    let cell = r#"<w:tbl><w:tr><w:tc><w:p w14:paraId="00000003"/></w:tc></w:tr></w:tbl>"#;
    let d = doc(&format!(
        r#"<w:p w14:paraId="00000001"/><w:p w14:paraId="00000002"/>{cell}<w:p/>"#
    ));
    let after = |path: &str| DocEdit::InsertSectionBreak {
        after_path: path.into(),
        break_type: bitefoundry_docx::SectionBreakType::NextPage,
    };
    // resolved where the paragraph is by then
    let edits = [insert(None, "x"), after("/body/p[@paraId=00000001]")];
    let (out, _) = sound(&d, &edits, false);
    let (want, _) = apply(&d, &[insert(None, "x"), after("/body/p[2]")], false);
    assert_eq!(main_xml(&out), main_xml(&want));
    assert_eq!(main_xml(&out).matches("<w:sectPr").count(), 2);
    for bad in [
        "/body/p[@paraId=00000003]",
        "/body/tbl[1]/tr[1]/tc[1]/p[1]",
        "/body/tbl[1]",
    ] {
        assert!(fail(&d, after(bad)).contains("top-level"), "{bad}");
    }
    assert!(fail(&d, after("/body/p[@paraId=0000000F]")).contains("0000000F"));
}

#[test]
fn ids_outside_the_range_name_nothing_and_every_element_takes_one() {
    for bad in ["00000000", "80000000", "FFFFFFFF"] {
        let d = doc(&format!(r#"<w:p w14:paraId="{bad}"/>"#));
        assert_eq!(para(&d, "/body/p[1]").para_id, None);
        let path = format!("/body/p[@paraId={bad}]");
        assert!(matches!(
            d.resolve_para_id(&path),
            Err(DocxError::InvalidPath(_))
        ));
        assert!(fail(&d, set(&path, "x")).contains(bad));
        let (_, outcome) = apply(&d, &[insert(None, "x")], false);
        assert_eq!(outcome.created_para_id_paths, ["/body/p[@paraId=00000001]"]);
    }

    let comment = |text: &str| DocEdit::AddComment {
        start_path: "/body/p[1]".into(),
        end_path: None,
        start_char: None,
        end_char: None,
        text: text.into(),
    };
    let (d, _) = apply(&doc(&p(&r("", "a"))), &[comment("one")], false);
    let table = r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr w14:paraId="00000002"><w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    let xml = part(&d, "word/comments.xml");
    let at = xml.find("<w:p ").unwrap();
    let d = with_part(
        &d,
        "word/comments.xml",
        format!("{}{table}{}", &xml[..at], &xml[at..]),
    );
    let (out, _) = sound(&d, &[comment("two")], false);
    let ids: Vec<_> = out.comments().iter().map(|c| c.para_id.clone()).collect();
    assert_eq!(ids, [Some("00000001".into()), Some("00000003".into())]);
}

#[test]
fn a_new_id_is_in_the_word_2010_namespace_where_w14_is_something_else() {
    let blank = DocxDocument::create_blank().unwrap();
    for root in [format!("{W} {W14}"), W.to_string()] {
        let xml = format!(
            r#"<w:document {root}><w:body xmlns:w14="urn:other"><w:p w14:paraId="00000001"/><w:sectPr/></w:body></w:document>"#
        );
        let d = with_part(&blank, "word/document.xml", xml);
        assert_eq!(para(&d, "/body/p[1]").para_id, None);
        let (out, outcome) = sound(&d, &[insert(None, "a"), insert(None, "b")], false);
        let paths = outcome.created_para_id_paths;
        assert_eq!(para(&out, &paths[0]).text, "a");
        assert_eq!(para(&out, &paths[1]).text, "b");
        let local = format!(r#"<w:p xmlns:w14="{URI14}" w14:paraId="00000003">"#);
        assert!(main_xml(&out).contains(&local), "{}", main_xml(&out));
    }
}

#[test]
fn a_character_range_takes_no_search_options() {
    let d = doc(&p(&r("", "abc")));
    let ranged = |regex, case_sensitive, match_index| DocEdit::FormatSpan {
        target: "/body/p[1]".into(),
        style: bold(),
        find: None,
        regex,
        case_sensitive,
        match_index,
        start_char: Some(0),
        end_char: Some(2),
    };
    for bad in [
        ranged(true, true, None),
        ranged(false, false, None),
        ranged(false, true, Some(0)),
    ] {
        assert!(fail(&d, bad).contains("need find"));
    }
    assert_eq!(apply(&d, &[ranged(false, true, None)], false).1.applied, 1);
}

// ---- 5. ids and namespaces written in other ways ----

/// `d` with tracked changes enforced.
fn enforced(d: &DocxDocument) -> DocxDocument {
    let edit = DocEdit::SetDocumentProtection {
        protection: Some(DocumentProtection {
            kind: ProtectionKind::TrackedChanges,
            enforced: true,
            formatting: false,
        }),
    };
    apply(d, &[edit], false).0
}

/// The start tag of a tracked change with the namespace declaration `xmlns:x` of WordprocessingML.
fn declaring(name: &str, id: u32) -> String {
    let wml = W.trim_start_matches("xmlns:w=");
    format!(
        r#"<w:{name} xmlns:x={wml} w:id="{id}" w:author="Alice" w:date="2026-01-01T00:00:00Z">"#
    )
}

/// The ids of the `<w:rPrChange>` records of a body, in order.
fn record_ids(xml: &str) -> Vec<String> {
    let tags = xml.split("rPrChange ").skip(1);
    let ids = tags.map(|tag| tag.split_once("w:id").unwrap().1);
    ids.map(|v| v.split(['"', '\'']).nth(1).unwrap().to_string())
        .collect()
}

#[test]
fn an_id_written_with_character_references_is_taken() {
    let d = doc(r#"<w:p w14:paraId="0000000&#49;"/>"#);
    assert_eq!(para(&d, "/body/p[1]").para_id.as_deref(), Some("00000001"));
    let (_, outcome) = sound(&d, &[insert(None, "new")], false);
    assert_eq!(outcome.created_para_id_paths, ["/body/p[@paraId=00000002]"]);
    let stale = [
        delete("/body/p[@paraId=00000001]"),
        insert(None, "new"),
        set("/body/p[@paraId=00000001]", "stale"),
    ];
    let err = d.apply_edits_bytes(&stale, &opts(false)).unwrap_err();
    assert!(matches!(err, DocxError::TargetNotFound(_)), "{err}");
}

#[test]
fn a_resolved_wrapper_leaves_its_namespaces_to_what_it_held() {
    let run = "<x:r><x:t>abc</x:t></x:r>";
    let d = doc(&p(&format!("{}{run}</w:ins>", declaring("ins", 7))));
    for (edit, text) in [(replace(None, "b", "X", None), "aXc"), (chars(1, 2), "abc")] {
        for track in [false, true] {
            let (out, _) = sound(&d, std::slice::from_ref(&edit), track);
            let (out, _) = sound(&out, &[DocEdit::AcceptAllRevisions], false);
            assert_eq!(para(&out, "/body/p[1]").text, text);
            assert!(!body(&out).contains("<w:ins"));
        }
    }
    // a rejected deletion, and range markers that go in the same pass
    let deleted = "<x:r><x:delText>abc</x:delText></x:r>";
    let d = doc(&p(&format!("{}{deleted}</w:del>", declaring("del", 7))));
    let (out, _) = sound(&d, &[DocEdit::RejectAllRevisions], false);
    assert_eq!(para(&out, "/body/p[1]").text, "abc");
    let (from, to) = (
        r#"<w:moveToRangeStart w:id="8" w:name="m" w:author="Alice"/>"#,
        r#"<w:moveToRangeEnd w:id="8"/>"#,
    );
    let d = doc(&p(&format!(
        "{}{from}{run}{to}</w:ins>",
        declaring("ins", 7)
    )));
    let (out, _) = sound(&d, &[DocEdit::AcceptAllRevisions], false);
    assert_eq!(para(&out, "/body/p[1]").text, "abc");
    assert!(!body(&out).contains("Range"));
}

#[test]
fn a_split_record_keeps_the_namespaces_its_properties_declare() {
    let wml = W.trim_start_matches("xmlns:w=");
    let record = r#"<w:rPrChange w:id="8" w:author="Bob" w:date="2026-01-01T00:00:00Z"><w:rPr><x:i/></w:rPr></w:rPrChange>"#;
    let rpr = format!("<w:rPr xmlns:x={wml}>{record}</w:rPr>");
    let d = doc(&p(&r(&rpr, "abc")));
    for track in [false, true] {
        for edit in [chars(1, 2), replace(None, "b", "X", None)] {
            let (out, _) = sound(&d, &[edit], track);
            assert!(record_ids(&body(&out)).len() > 1);
            for all in [DocEdit::AcceptAllRevisions, DocEdit::RejectAllRevisions] {
                let rejected = all == DocEdit::RejectAllRevisions;
                let (out, _) = sound(&out, &[all], false);
                assert_eq!(body(&out).contains("<x:i/>"), rejected, "{}", body(&out));
            }
        }
    }
}

#[test]
fn every_split_record_has_an_id_of_its_own_however_it_is_quoted() {
    for id in ["w:id='8'", "w:id = '8'", "w:id\n=\"8\""] {
        let record = format!(
            "<w:rPr><w:i/><w:rPrChange {id} w:author='a > b' w:date='2026-01-01T00:00:00Z'><w:rPr/></w:rPrChange></w:rPr>"
        );
        let ins = format!(
            r#"<w:ins w:id="7" w:author="Alice">{}</w:ins>"#,
            r(&record, "abc")
        );
        let d = doc(&p(&ins));
        for d in [enforced(&d), d] {
            for (edit, ids) in [
                (chars(0, 1), ["8", "9"].as_slice()),
                (chars(1, 2), &["8", "9", "10"]),
            ] {
                let (out, _) = sound(&d, &[edit], false);
                let mut found = record_ids(&body(&out));
                found.sort_by_key(|id| id.parse::<u32>().unwrap());
                assert_eq!(found, ids, "{}", body(&out));
            }
        }
    }
}

#[test]
fn a_moved_section_and_mark_keep_the_namespaces_around_them() {
    let wml = W.trim_start_matches("xmlns:w=");
    let mark =
        |kind: &str| format!(r#"<w:pPr><w:rPr><w:{kind} w:id="1" w:author="A"/></w:rPr></w:pPr>"#);
    let kept = r#"<x:ins w:id="2" w:author="A"/>"#;
    for ppr in [
        format!("<w:pPr xmlns:x={wml}><x:sectPr/></w:pPr>"),
        format!("<w:pPr xmlns:x={wml}><w:rPr>{kept}</w:rPr><x:sectPr/></w:pPr>"),
        format!("<w:pPr><w:rPr xmlns:x={wml}>{kept}</w:rPr><w:sectPr/></w:pPr>"),
    ] {
        for (kind, edit) in [
            ("ins", DocEdit::RejectRevision { id: "1".into() }),
            ("del", DocEdit::AcceptRevision { id: "1".into() }),
        ] {
            let first = p(&(mark(kind) + &r("", "a")));
            let d = doc(&(first + &p(&(ppr.clone() + &r("", "b")))));
            let (out, _) = sound(&d, &[edit], false);
            assert_eq!(para(&out, "/body/p[1]").text, "ab");
            // with the one of the body
            assert_eq!(main_xml(&out).matches(":sectPr").count(), 2);
            assert_eq!(main_xml(&out).contains("<x:ins "), ppr.contains(kept));
        }
    }
}

#[test]
fn an_id_a_raw_edit_took_out_of_a_story_is_not_given_out_again() {
    let raw = |part: &str, xpath: &str, xml: &str| {
        DocEdit::RawSet(bitefoundry_opc::RawSet {
            part_path: part.into(),
            xpath: xpath.into(),
            action: bitefoundry_opc::RawAction::Replace,
            xml_fragment: Some(xml.into()),
            attr_name: None,
            attr_value: None,
            attr_value_from_op: None,
        })
    };
    let set_head = DocEdit::SetHeaderFooter {
        section_index: None,
        kind: HeaderFooterKind::Header,
        slot: HeaderFooterSlot::Default,
        action: HeaderFooterAction::Set {
            text_runs: vec![],
            align: None,
            page_numbers: None,
        },
    };
    let comment = |text: &str| DocEdit::AddComment {
        start_path: "/body/p[1]".into(),
        end_path: None,
        start_char: None,
        end_char: None,
        text: text.into(),
    };
    let (d, _) = apply(&doc(&p(&r("", "a"))), &[set_head, comment("one")], false);
    let d = with_part(
        &d,
        "word/header1.xml",
        format!("<w:hdr {W} {W14}><w:p/></w:hdr>"),
    );
    let header = |xml: &str| raw("word/header1.xml", "/w:hdr/w:p[1]", xml);
    let story = head(vec![
        insert(None, "new"),
        set("/hdr/p[@paraId=00000001]", "stale"),
    ]);
    let edits = [
        header(r#"<w:p w14:paraId="00000001"/>"#),
        header("<w:p/>"),
        story,
    ];
    let err = d.apply_edits_bytes(&edits, &opts(false)).unwrap_err();
    assert!(matches!(err, DocxError::TargetNotFound(_)), "{err}");
    let edits = [&edits[..2], &[head(vec![insert(None, "new")])]].concat();
    let (_, outcome) = sound(&d, &edits, false);
    assert_eq!(outcome.created_para_id_paths, ["/hdr/p[@paraId=00000002]"]);

    // a comment's id too
    let body = "/w:comments/w:comment/w:p";
    let edits = [
        raw("word/comments.xml", body, r#"<w:p w14:paraId="00000007"/>"#),
        raw("word/comments.xml", body, "<w:p/>"),
        comment("two"),
    ];
    let (out, _) = sound(&d, &edits, false);
    let ids: Vec<_> = out.comments().iter().map(|c| c.para_id.clone()).collect();
    assert_eq!(ids, [None, Some("00000008".into())]);
}

#[test]
fn enforced_tracking_takes_over_the_record_of_another_author() {
    let bob = r#"<w:rPr><w:i/><w:rPrChange w:id="8" w:author="Bob" w:date="2026-01-01T00:00:00Z"><w:rPr><w:u w:val="single"/></w:rPr></w:rPrChange></w:rPr>"#;
    let open = r#"<w:ins w:id="7" w:author="Alice" w:date="2026-01-01T00:00:00Z">"#;
    let ins = |inner: &str| p(&format!("{open}{inner}</w:ins>"));
    let kim = bob.replace("<w:i/>", "<w:b/><w:i/>").replace(
        r#"w:id="8" w:author="Bob" w:date="2026-01-01"#,
        r#"w:id="9" w:author="Kim" w:date="2026-12-27"#,
    );
    let plain = doc(&ins(&r(bob, "abc")));
    let d = enforced(&plain);
    let (out, outcome) = sound(&d, &[chars(0, 3)], false);
    assert_eq!(outcome.tracked_revisions_added, 1);
    assert_eq!(body(&out), ins(&w(&kim, "abc")));
    let (back, _) = sound(
        &doc(&body(&out)),
        &[DocEdit::RejectRevision { id: "9".into() }],
        false,
    );
    assert!(body(&back).contains(r#"<w:rPr><w:u w:val="single"/></w:rPr>"#));

    // the characters around the formatted ones stay Bob's
    let (out, _) = sound(&d, &[chars(1, 2)], false);
    let last = bob.replace(r#"w:id="8""#, r#"w:id="10""#);
    let want = [w(bob, "a"), w(&kim, "b"), w(&last, "c")].concat();
    assert_eq!(body(&out), ins(&want));
    // a format the run has already changes nothing, and with tracking off the record stays
    let bold = doc(&ins(&r(&bob.replace("<w:i/>", "<w:b/>"), "abc")));
    let (out, outcome) = sound(&enforced(&bold), &[chars(0, 3)], false);
    assert_eq!(outcome.tracked_revisions_added, 0);
    assert!(body(&out).contains("Bob"));
    let (out, _) = sound(&plain, &[chars(0, 3)], false);
    assert!(body(&out).contains("Bob"));
}

// ---- 6. attributes of other namespaces, ignorable prefixes and formats that change nothing ----

const META: &str = r#"xmlns:meta="urn:example" mc:Ignorable="meta""#;
const BOB: &str = r#"w:author="Bob" w:date="2026-01-01T00:00:00Z""#;

/// A document whose root also declares `mc`, and `attrs`.
fn mc_doc(attrs: &str, body: &str) -> DocxDocument {
    let mc = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#;
    rooted(&format!("{W} {mc} {attrs}"), body)
}

#[test]
fn a_split_record_keeps_the_id_of_another_namespace() {
    for (id, ids) in [("8", ["8", "9", "10"]), ("1", ["1", "2", "3"])] {
        let rpr = format!(
            r#"<w:rPr><w:i/><w:rPrChange meta:id='note' w:id="{id}" {BOB}><w:rPr/></w:rPrChange></w:rPr>"#
        );
        let d = mc_doc(META, &p(&r(&rpr, "abc")));
        let (out, _) = sound(&d, &[chars(1, 2)], false);
        assert_eq!(record_ids(&body(&out)), ids);
        assert_eq!(body(&out).matches("meta:id='note'").count(), 3);
        // new text around the same record
        let (out, _) = sound(&d, &[replace(None, "b", "X", None)], true);
        assert_eq!(body(&out).matches("meta:id='note'").count(), 3);
    }
    // the prefix of the attribute is not the one of the element
    let wml = W.trim_start_matches("xmlns:w=");
    let rpr = format!(
        r#"<w:rPr><w:rPrChange x:id="8" {BOB}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr>"#
    );
    let d = mc_doc(&format!("xmlns:x={wml}"), &p(&r(&rpr, "abc")));
    let (out, _) = sound(&d, &[chars(1, 2)], false);
    for id in ["8", "9", "10"] {
        assert_eq!(body(&out).matches(&format!(r#" x:id="{id}""#)).count(), 1);
    }
}

#[test]
fn a_replaced_or_resolved_wrapper_leaves_its_ignorable_prefixes() {
    let tagged = r#"<w:rPr><w:u meta:tag="ABC" w:val="single"/></w:rPr>"#;
    let record =
        format!(r#"<w:rPr><w:rPrChange {META} w:id="8" {BOB}>{tagged}</w:rPrChange></w:rPr>"#);
    let d = mc_doc("", &p(&r(&record, "abc")));
    let (out, _) = sound(&d, &[chars(0, 3)], true);
    let kept =
        format!(r#"<w:rPr {META}><w:u meta:tag="ABC" w:val="single"/></w:rPr></w:rPrChange>"#);
    assert!(body(&out).contains(&kept), "{}", body(&out));
    let (out, _) = sound(&out, &[DocEdit::RejectAllRevisions], false);
    assert!(
        body(&out).contains(&format!("<w:rPr {META}>")),
        "{}",
        body(&out)
    );

    let wrap = |name: &str, attrs: &str, inner: &str| {
        p(&format!(
            r#"<w:{name} {attrs} w:id="7" {BOB}>{inner}</w:{name}>"#
        ))
    };
    let run = r#"<w:r meta:tag="ABC"><w:t>abc</w:t></w:r>"#;
    let accept = [DocEdit::AcceptAllRevisions];
    let (out, _) = sound(&mc_doc("", &wrap("ins", META, run)), &accept, false);
    let want = run.replace("<w:r ", &format!("<w:r {META} "));
    assert_eq!(body(&out), p(&want));
    // new text next to it, and a deletion that is rejected
    let edits = [replace(None, "b", "X", None)];
    let (out, _) = sound(&mc_doc("", &wrap("ins", META, run)), &edits, true);
    assert_eq!(
        body(&out).matches(r#"mc:Ignorable="meta""#).count(),
        3,
        "{}",
        body(&out)
    );
    let del = wrap("del", META, &run.replace("w:t>", "w:delText>"));
    let (out, _) = sound(&mc_doc("", &del), &[DocEdit::RejectAllRevisions], false);
    assert_eq!(body(&out), p(&want));

    // prefixes the run lists itself stay; `mc` may be declared on the wrapper only
    let mc = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#;
    let own = r#"<w:r xmlns:own="urn:own" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable='own' own:a="1" meta:tag="ABC"><w:t>abc</w:t></w:r>"#;
    let local = rooted(W, &wrap("ins", &format!("{mc} {META}"), own));
    let (out, _) = sound(&local, &accept, false);
    assert!(
        body(&out).contains("mc:Ignorable='own meta'"),
        "{}",
        body(&out)
    );
    let local = rooted(W, &wrap("ins", &format!("{mc} {META}"), run));
    let (out, _) = sound(&local, &accept, false);
    assert!(
        body(&out).contains(&format!("<w:r {mc} {META} ")),
        "{}",
        body(&out)
    );

    // a prefix the run binds to something else is not ignorable there
    let wml = W.trim_start_matches("xmlns:w=");
    let other = format!(r#"<meta:r xmlns:meta={wml}><meta:t>abc</meta:t></meta:r>"#);
    let (out, _) = sound(&mc_doc("", &wrap("ins", META, &other)), &accept, false);
    assert_eq!(body(&out), p(&other));

    // a paragraph that joins the one before it
    let mark = r#"<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="A"/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>"#;
    let next = format!("<w:p {META}>{run}</w:p>");
    let (out, _) = sound(&mc_doc("", &(mark.to_string() + &next)), &accept, false);
    assert_eq!(para(&out, "/body/p[1]").text, "aabc");
}

#[test]
fn a_format_the_run_already_shows_leaves_the_record_of_another_author() {
    let set = |style: StyleRunPatch, target: &str| DocEdit::FormatSpan {
        target: target.into(),
        style,
        find: None,
        regex: false,
        case_sensitive: true,
        match_index: None,
        start_char: Some(0),
        end_char: Some(3),
    };
    let none = StyleRunPatch::default;
    let on = |on| {
        [
            StyleRunPatch {
                bold: Some(on),
                ..none()
            },
            StyleRunPatch {
                italic: Some(on),
                ..none()
            },
            StyleRunPatch {
                strikethrough: Some(on),
                ..none()
            },
            StyleRunPatch {
                underline: Some(on),
                ..none()
            },
        ]
    };
    let [b, i, strike, u] = on(true);
    let [no_b, _, _, no_u] = on(false);
    let size = StyleRunPatch {
        font_size_half_pt: Some(24),
        ..none()
    };
    let font = StyleRunPatch {
        font: Some("Arial".into()),
        ..none()
    };
    let east = StyleRunPatch {
        east_asia_font: Some("Batang".into()),
        ..none()
    };
    let color = StyleRunPatch {
        color: Some("ff0000".into()),
        ..none()
    };
    let mark = |m: &str| StyleRunPatch {
        highlight: Some(m.into()),
        ..none()
    };
    let same = [
        (r#"<w:b w:val="1"/>"#, &b),
        (r#"<w:b w:val="true"/>"#, &b),
        (r#"<w:b w:val="on"/>"#, &b),
        (r#"<w:b></w:b>"#, &b),
        (r#"<w:b w:val="false"/>"#, &no_b),
        ("<w:i/>", &no_b),
        (r#"<w:i w:val="1"/>"#, &i),
        (r#"<w:strike w:val="true"/>"#, &strike),
        (r#"<w:u w:val='single'/>"#, &u),
        (r#"<w:u w:val="none"/>"#, &no_u),
        ("<w:i/>", &no_u),
        (r#"<w:sz w:val='24'/><w:szCs w:val="24"/>"#, &size),
        (r#"<w:rFonts w:hAnsi="Arial" w:ascii="Arial"/>"#, &font),
        (r#"<w:rFonts w:eastAsia='Batang'/>"#, &east),
        (r#"<w:color w:val="ff0000"/>"#, &color),
        (r#"<w:highlight w:val='yellow'/>"#, &mark("yellow")),
        ("<w:i/>", &mark("none")),
    ];
    let differs = [
        (r#"<w:b w:val="0"/>"#, &b),
        ("<w:i/>", &b),
        (r#"<w:b w:val="1"/>"#, &no_b),
        (r#"<w:u w:val="double"/>"#, &u),
        (r#"<w:sz w:val="24"/><w:szCs w:val="20"/>"#, &size),
        (r#"<w:rFonts w:ascii="Arial" w:hAnsi="Times"/>"#, &font),
        (r#"<w:color w:val="FF0001"/>"#, &color),
        (r#"<w:highlight w:val="green"/>"#, &mark("yellow")),
    ];
    let bob = format!(r#"<w:rPrChange w:id="8" {BOB}><w:rPr/></w:rPrChange>"#);
    let run = |props: &str| r(&format!("<w:rPr>{props}{bob}</w:rPr>"), "abc");
    for (props, style) in same {
        // a rewritten run would be split at the hyphen
        let d = doc(&p(
            &run(props).replace("bc", "b</w:t><w:noBreakHyphen/><w:t>c")
        ));
        for (d, track) in [(enforced(&d), false), (d, true)] {
            let edits = [set(style.clone(), "/body/p[1]")];
            let (out, outcome) = sound(&d, &edits, track);
            assert_eq!(outcome.tracked_revisions_added, 0, "{props}");
            assert_eq!(body(&out), body(&d), "{props}");
        }
    }
    for (props, style) in differs {
        let d = doc(&p(&run(props)));
        let edits = [set(style.clone(), "/body/p[1]")];
        let (out, outcome) = sound(&d, &edits, true);
        assert_eq!(outcome.tracked_revisions_added, 1, "{props}");
        assert!(
            body(&out).contains("Kim") && !body(&out).contains("Bob"),
            "{props}"
        );
    }

    // a look that comes from the paragraph style; in a cell the table style may take it away
    let styled = |props: &str| {
        format!(
            r#"<w:p><w:pPr><w:pStyle w:val="Strong1"/></w:pPr>{}</w:p>"#,
            run(props)
        )
    };
    let cell = |inner: &str| {
        format!(
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>{inner}</w:tc></w:tr></w:tbl><w:p/>"#
        )
    };
    let with_style = |d: DocxDocument| {
        let styles = part(&d, "word/styles.xml");
        let style = r#"<w:style w:type="paragraph" w:customStyle="1" w:styleId="Strong1"><w:name w:val="Strong1"/><w:rPr><w:b/></w:rPr></w:style></w:styles>"#;
        with_part(&d, "word/styles.xml", styles.replace("</w:styles>", style))
    };
    let at = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    for (xml, target, style, added) in [
        (styled("<w:i/>"), "/body/p[1]", &b, 0),
        (styled("<w:i/>"), "/body/p[1]", &no_b, 1),
        (cell(&styled(r#"<w:b w:val="1"/>"#)), at, &b, 0),
        (cell(&styled("<w:i/>")), at, &b, 1),
        (cell(&styled("<w:i/>")), at, &no_b, 1),
    ] {
        let edits = [set(style.clone(), target)];
        let (_, outcome) = sound(&with_style(doc(&xml)), &edits, true);
        assert_eq!(outcome.tracked_revisions_added, added, "{xml}");
    }
}

// ---- 7. names resolved in the namespaces in scope, and properties of the run itself ----

#[test]
fn a_split_record_finds_its_id_however_the_namespace_is_declared() {
    let wml = W.trim_start_matches("xmlns:w=").trim_matches('"');
    let run = |on_run: &str, on_rpr: &str, on_record: &str| {
        p(&format!(
            r#"<w:r {on_run}><w:rPr {on_rpr}><w:rPrChange {on_record} x:id="8" {BOB}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>abc</w:t></w:r>"#
        ))
    };
    // the prefix names something else in another paragraph
    let other = p(r#"<w:r xmlns:x="urn:x" mc:Ignorable="x" x:id="8"><w:t>z</w:t></w:r>"#);
    for decl in [
        format!("xmlns:x='{wml}'"),
        format!("xmlns:x = \"{wml}\""),
        format!("xmlns:x\n=\n'{wml}'"),
    ] {
        for d in [
            mc_doc(&decl, &(run("", "", "") + &other)),
            mc_doc("", &(run(&decl, "", "") + &other)),
            mc_doc("", &(run("", &decl, "") + &other)),
            mc_doc("", &(run("", "", &decl) + &other)),
        ] {
            for track in [false, true] {
                let (out, _) = sound(&d, &[chars(1, 2)], track);
                let xml = body(&out);
                let ids = xml.split("<w:rPrChange ").skip(1).map(|tag| {
                    let id = tag.split_once(":id=\"").unwrap().1;
                    id.split('"').next().unwrap()
                });
                let mut ids: Vec<_> = ids.collect();
                ids.sort_by_key(|id| id.parse::<u32>().unwrap());
                assert_eq!(ids, ["8", "9", "10"], "{xml}");
            }
        }
    }
}

#[test]
fn a_new_revision_id_is_above_every_id_of_the_part_whatever_stands_before_it() {
    let run = |id: &str| {
        let rpr = format!(
            r#"<w:rPr><w:i/><w:rPrChange meta:id="note" {id} {BOB}><w:rPr/></w:rPrChange></w:rPr>"#
        );
        p(&r(&rpr, "abc"))
    };
    let d = mc_doc(META, &(run(r#"w:id="8""#) + &run(r#"w:id="1""#)));
    let (out, _) = sound(&d, &[chars(1, 2)], false);
    assert_eq!(record_ids(&body(&out)), ["8", "9", "10", "1"]);

    // the largest id is written with another prefix, and a number of another namespace is none
    let wml = W.trim_start_matches("xmlns:w=\"").trim_end_matches('"');
    let attrs = format!("{META} xmlns:x='{wml}'");
    let far = run("x:id='20'").replace("note", "99");
    let d = mc_doc(&attrs, &(run("w:id='8'") + &far));
    let (out, _) = sound(&d, &[chars(1, 2)], false);
    for id in ["w:id='8'", "w:id='21'", "w:id='22'", "x:id='20'"] {
        assert_eq!(body(&out).matches(id).count(), 1, "{id}: {}", body(&out));
    }
}

#[test]
fn an_ignorable_attribute_of_another_namespace_stays_as_it_is() {
    const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    let ins =
        |attrs: &str, run: &str| p(&format!(r#"<w:ins {attrs} w:id="7" {BOB}>{run}</w:ins>"#));
    let run = |attrs: &str| format!(r#"<w:r {attrs} meta:tag="ABC"><w:t>abc</w:t></w:r>"#);
    let accept = [DocEdit::AcceptAllRevisions];
    let foreign = r#"x:Ignorable="keep""#;
    let x = r#"xmlns:x="urn:x""#;
    let x_mc = format!(r#"xmlns:x="{MC}""#);
    let both = r#"xmlns:meta="urn:example" mc:Ignorable="meta x""#;
    // the foreign prefix is declared on the root, the wrapper or the run
    for (root, wrap, on_run, want) in [
        (x, both.to_string(), "", "meta x"),
        ("", format!("{x} {both} x:Ignorable='mine'"), "", "meta x"),
        (
            &x_mc,
            format!("{x} {both} x:Ignorable='mine'"),
            "",
            "meta x",
        ),
        (
            "",
            META.into(),
            r#"xmlns:x="urn:x" mc:Ignorable="x""#,
            "x meta",
        ),
    ] {
        let d = mc_doc(root, &ins(&wrap, &run(&format!("{on_run} {foreign}"))));
        let (out, _) = sound(&d, &accept, false);
        let xml = body(&out);
        assert_eq!(xml.matches(foreign).count(), 1, "{xml}");
        let want = format!(r#" mc:Ignorable="{want}""#);
        assert_eq!(xml.matches(&want).count(), 1, "{xml}");
        assert!(!xml.contains("mine"), "{xml}");
    }
    // a paragraph rebinds the prefix the root gives to Markup Compatibility
    let inner = ins(both, &run(foreign)).replacen("<w:p>", &format!("<w:p {x}>"), 1);
    let (out, _) = sound(&mc_doc(&x_mc, &inner), &accept, false);
    assert!(body(&out).contains(foreign), "{}", body(&out));
    assert!(body(&out).contains(r#" mc:Ignorable="meta x""#));

    // the attribute of Markup Compatibility may have another prefix, which takes the list
    let own = r#"xmlns:own="urn:own" x:Ignorable="own" own:a="1""#;
    let (out, _) = sound(&mc_doc(&x_mc, &ins(META, &run(own))), &accept, false);
    assert!(body(&out).contains(r#"x:Ignorable="own meta""#));
    assert!(!body(&out).contains("mc:Ignorable"), "{}", body(&out));

    // the run gives `mc` to something else
    let taken = r#"xmlns:mc="urn:x" mc:Ignorable="keep""#;
    let d = mc_doc("", &ins(&format!("{x} {both}"), &run(taken)));
    let (out, _) = sound(&d, &accept, false);
    let xml = body(&out);
    assert!(xml.contains(taken), "{xml}");
    let own = format!(r#"xmlns:mc1="{MC}" mc1:Ignorable="meta x""#);
    assert!(xml.contains(&own), "{xml}");

    // the run gives a prefix the wrapper lists, which the root declares, to WordprocessingML
    let other = format!(
        "<meta:r xmlns:meta={}><meta:t>abc</meta:t></meta:r>",
        W.trim_start_matches("xmlns:w=")
    );
    let d = mc_doc(
        r#"xmlns:meta="urn:example""#,
        &ins(r#"mc:Ignorable="meta""#, &other),
    );
    let (out, _) = sound(&d, &accept, false);
    assert_eq!(body(&out), p(&other));

    // the same for the properties a replaced or rejected record held
    let tagged = format!(r#"<w:rPr {foreign}><w:u meta:tag="ABC" w:val="single"/></w:rPr>"#);
    let record =
        format!(r#"<w:rPr><w:rPrChange {both} w:id="8" {BOB}>{tagged}</w:rPrChange></w:rPr>"#);
    let d = mc_doc(x, &p(&r(&record, "abc")));
    for (edit, track) in [(chars(0, 3), true), (DocEdit::RejectAllRevisions, false)] {
        let (out, _) = sound(&d, &[edit], track);
        let xml = body(&out);
        assert!(!xml.contains("Bob"), "{xml}");
        assert_eq!(xml.matches(foreign).count(), 1, "{xml}");
        assert_eq!(xml.matches(r#" mc:Ignorable="meta x""#).count(), 1, "{xml}");
    }
}

#[test]
fn a_format_is_compared_without_what_nested_content_holds() {
    let mc = r#"<mc:AlternateContent><mc:Choice Requires="meta"><w:color w:val="FF0000"/></mc:Choice><mc:Fallback><w:strike/><w:color w:val="00FF00"/></mc:Fallback></mc:AlternateContent>"#;
    let bob = format!(r#"<w:rPrChange w:id="8" {BOB}><w:rPr><w:i/></w:rPr></w:rPrChange>"#);
    for kept in [mc, r#"<meta:color w:val="FF0000"/>"#] {
        let run = |b: &str| r(&format!("<w:rPr>{b}{kept}{bob}</w:rPr>"), "abc");
        let d = mc_doc(META, &p(&run(r#"<w:b w:val="1"/>"#)));
        for (d, track) in [(enforced(&d), false), (d, true)] {
            let (out, outcome) = sound(&d, &[chars(0, 3)], track);
            assert_eq!(outcome.tracked_revisions_added, 0);
            assert_eq!(main_xml(&out), main_xml(&d));
        }
        // a format that does change is recorded
        let d = mc_doc(META, &p(&run(r#"<w:b w:val="0"/>"#)));
        let (out, outcome) = sound(&d, &[chars(0, 3)], true);
        assert_eq!(outcome.tracked_revisions_added, 1);
        assert!(body(&out).contains(kept) && body(&out).contains("Kim"));
    }
}

#[cfg(feature = "serde")]
mod serde_shape {
    use super::*;
    use serde::de::value::{Error, MapDeserializer};
    use serde::de::{Deserialize, Deserializer, IntoDeserializer, Visitor};

    /// A JSON-like value: `serde_json` is not a dependency of this crate.
    enum Json {
        Str(&'static str),
        Num(u64),
        Bool(bool),
        Object(Vec<(&'static str, Json)>),
    }

    impl<'de> IntoDeserializer<'de, Error> for Json {
        type Deserializer = Self;
        fn into_deserializer(self) -> Self {
            self
        }
    }

    impl<'de> Deserializer<'de> for Json {
        type Error = Error;
        fn deserialize_any<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, Error> {
            match self {
                Json::Str(text) => visitor.visit_str(text),
                Json::Num(n) => visitor.visit_u64(n),
                Json::Bool(b) => visitor.visit_bool(b),
                Json::Object(fields) => visitor.visit_map(MapDeserializer::new(fields.into_iter())),
            }
        }
        fn deserialize_option<V: Visitor<'de>>(self, visitor: V) -> Result<V::Value, Error> {
            visitor.visit_some(self)
        }
        serde::forward_to_deserialize_any! {
            bool i8 i16 i32 i64 i128 u8 u16 u32 u64 u128 f32 f64 char str string bytes byte_buf
            unit unit_struct newtype_struct seq tuple tuple_struct map struct enum
            identifier ignored_any
        }
    }

    fn read(fields: Vec<(&'static str, Json)>) -> DocEdit {
        DocEdit::deserialize(Json::Object(fields)).unwrap()
    }

    #[test]
    fn span_edits_read_with_their_defaults_and_stay_exclusive() {
        let span = |extra: Vec<(&'static str, Json)>| {
            let mut fields = vec![
                ("op", Json::Str("format_span")),
                ("target", Json::Str("/body/p[1]")),
                ("style", Json::Object(vec![("bold", Json::Bool(true))])),
            ];
            fields.extend(extra);
            read(fields)
        };
        let range = || vec![("start_char", Json::Num(0)), ("end_char", Json::Num(2))];
        assert_eq!(span(range()), chars(0, 2));
        let found = span(vec![("find", Json::Str("b"))]);
        assert_eq!(found, format(Some(("b", None)), (None, None)));
        let text = read(vec![
            ("op", Json::Str("replace_text")),
            ("find", Json::Str("a")),
            ("replace", Json::Str("b")),
        ]);
        assert_eq!(text, replace(None, "a", "b", None));

        let d = doc(&p(&r("", "abc")));
        for (name, value) in [
            ("regex", Json::Bool(true)),
            ("case_sensitive", Json::Bool(false)),
            ("match_index", Json::Num(0)),
            ("find", Json::Str("a")),
        ] {
            let mut fields = range();
            fields.push((name, value));
            let err = d.apply_edits_bytes(&[span(fields)], &opts(false));
            assert!(matches!(err, Err(DocxError::InvalidEdit(_))), "{name}");
        }
    }
}
