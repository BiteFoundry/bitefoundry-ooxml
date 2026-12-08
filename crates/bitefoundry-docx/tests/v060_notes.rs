//! v0.6.0: footnotes and endnotes. Reading both parts with reference-order display marks;
//! adding, editing and deleting notes together with their body references.

use bitefoundry_docx::{
    DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent, InlineSegment, NoteKind,
    StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const FOOTNOTES: &str = "word/footnotes.xml";
const ENDNOTES: &str = "word/endnotes.xml";
const SETTINGS: &str = "word/settings.xml";
const P1: &str = "/body/p[1]";
const P2: &str = "/body/p[2]";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const SUPER: &str = r#"<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>"#;
use NoteKind::{Endnote, Footnote};

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

fn paragraph(doc: &DocxDocument, path: &str) -> bitefoundry_docx::ParagraphData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p,
        other => panic!("{path}: {other:?}"),
    }
}

fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    assert!(outcome.created_paths.iter().all(|p| p.starts_with("/body")));
    open_bytes(bytes)
}

/// `doc` with the named existing parts replaced.
fn patched(doc: &DocxDocument, parts: &[(&str, String)]) -> DocxDocument {
    let package = OpcPackage::from_bytes(doc.source_bytes().to_vec(), OpcConfig::default());
    let mut patch = PackagePatch::default();
    for (name, xml) in parts {
        patch.replace(*name, xml.as_bytes());
    }
    open_bytes(package.unwrap().save_patched_to_bytes(&patch).unwrap())
}

fn set(path: &str, text: &str) -> DocEdit {
    DocEdit::SetParagraph {
        path: path.to_string(),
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

fn add(kind: NoteKind, path: &str, at_char: Option<usize>, text: &str) -> DocEdit {
    let (path, text) = (path.to_string(), text.to_string());
    DocEdit::AddNote {
        kind,
        path,
        at_char,
        text,
    }
}

fn edit(kind: NoteKind, id: i32, text: &str) -> DocEdit {
    let text = text.to_string();
    DocEdit::EditNote { kind, id, text }
}

fn document(body: &str) -> String {
    format!("{HEAD}<w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>")
}

fn run(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

/// The reference run [`DocEdit::AddNote`] writes into the body.
fn reference(tag: &str, id: i32) -> String {
    format!(r#"<w:r>{SUPER}<w:{tag}Reference w:id="{id}"/></w:r>"#)
}

/// A notes part with Word's two separators followed by `notes`.
fn notes_part(tag: &str, notes: &str) -> String {
    let separator = |kind: &str, id: i32| {
        format!(
            r#"<w:{tag} w:type="{kind}" w:id="{id}"><w:p><w:r><w:{kind}/></w:r></w:p></w:{tag}>"#
        )
    };
    let (first, second) = (
        separator("separator", -1),
        separator("continuationSeparator", 0),
    );
    format!("{HEAD}<w:{tag}s {NS}>{first}{second}{notes}</w:{tag}s>")
}

/// The note [`DocEdit::AddNote`] writes: its own mark, a space, then one paragraph per line.
fn note(tag: &str, id: i32, lines: &[&str]) -> String {
    let mut body = format!("<w:p><w:r>{SUPER}<w:{tag}Ref/></w:r>");
    for (i, line) in lines.iter().enumerate() {
        let (open, lead) = if i == 0 {
            ("", " ")
        } else {
            ("</w:p><w:p>", "")
        };
        body.push_str(&format!("{open}{}", run(&format!("{lead}{line}"))));
    }
    format!(r#"<w:{tag} w:id="{id}">{body}</w:p></w:{tag}>"#)
}

/// `(kind, id, display mark, text, anchor)` of every note, in the order `notes()` gives them.
fn listed(doc: &DocxDocument) -> Vec<(NoteKind, i32, &str, &str, Option<&str>)> {
    let mut rows = Vec::new();
    for n in doc.notes() {
        let (mark, anchor) = (n.display_mark.as_str(), n.anchor_path.as_deref());
        rows.push((n.kind, n.id, mark, n.text.as_str(), anchor));
    }
    rows
}

/// The paragraph as text, with `[kind id mark]` where a note reference sits.
fn inline(doc: &DocxDocument, path: &str) -> String {
    let mut out = String::new();
    for segment in &paragraph(doc, path).segments {
        match segment {
            InlineSegment::Text { text, .. } => out.push_str(text),
            InlineSegment::NoteRef {
                note_kind,
                id,
                display_mark,
            } => out.push_str(&format!("[{note_kind:?} {id} {display_mark}]")),
            other => panic!("{other:?}"),
        }
    }
    out
}

fn not_found(doc: &DocxDocument, edit: DocEdit) -> String {
    match doc.apply_edits_bytes(&[edit], &EditOptions::default()) {
        Err(DocxError::TargetNotFound(what)) => what,
        other => panic!("{other:?}"),
    }
}

#[test]
fn blank_document_gets_both_note_parts_wired_and_registered() {
    let blank = DocxDocument::create_blank().unwrap();
    let doc = apply(
        &blank,
        &[
            set(P1, "Hello"),
            add(Footnote, P1, None, "첫 줄\n둘째 <줄>"),
            add(Endnote, P1, Some(0), "끝 주석"),
        ],
    );
    assert_eq!(
        part(&doc, FOOTNOTES),
        notes_part(
            "footnote",
            &note("footnote", 1, &["첫 줄", "둘째 &lt;줄&gt;"])
        )
    );
    assert_eq!(
        part(&doc, ENDNOTES),
        notes_part("endnote", &note("endnote", 1, &["끝 주석"]))
    );
    let body = format!(
        "{}{}{}",
        reference("endnote", 1),
        run("Hello"),
        reference("footnote", 1)
    );
    assert!(part(&doc, DOC).contains(&body), "{}", part(&doc, DOC));

    let (rels, types) = (
        part(&doc, "word/_rels/document.xml.rels"),
        part(&doc, "[Content_Types].xml"),
    );
    for name in ["footnotes", "endnotes", "settings"] {
        let rel = format!(
            r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{name}" Target="{name}.xml""#
        );
        assert_eq!(rels.matches(&rel).count(), 1, "{rels}");
        let kind = "application/vnd.openxmlformats-officedocument.wordprocessingml";
        let over =
            format!(r#"<Override PartName="/word/{name}.xml" ContentType="{kind}.{name}+xml"/>"#);
        assert_eq!(types.matches(&over).count(), 1, "{types}");
    }
    let registered = r#"<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr><w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr></w:settings>"#;
    assert!(
        part(&doc, SETTINGS).ends_with(registered),
        "{}",
        part(&doc, SETTINGS)
    );

    assert_eq!(
        listed(&doc),
        [
            (Endnote, 1, "1", "끝 주석", Some(P1)),
            (Footnote, 1, "1", "첫 줄\n둘째 <줄>", Some(P1)),
        ]
    );
    assert_eq!(inline(&doc, P1), "[Endnote 1 1]Hello[Footnote 1 1]");
    assert_eq!(paragraph(&doc, P1).text, "Hello");

    // a later note reuses the parts and leaves the registration alone
    let more = apply(&doc, &[add(Footnote, P1, Some(2), "또 하나")]);
    assert_eq!(part(&more, SETTINGS), part(&doc, SETTINGS));
    assert_eq!(
        inline(&more, P1),
        "[Endnote 1 1]He[Footnote 2 1]llo[Footnote 1 2]"
    );
}

#[test]
fn two_notes_added_in_one_batch_get_distinct_ids_and_reference_order_marks() {
    let blank = DocxDocument::create_blank().unwrap();
    let doc = apply(
        &blank,
        &[
            set(P1, "Hello world"),
            add(Footnote, P1, None, "끝에 단 주석"),
            add(Footnote, P1, Some(5), "가운데 단 주석"),
        ],
    );
    // the second note sits earlier in the text, so it is numbered first
    assert_eq!(
        listed(&doc),
        [
            (Footnote, 2, "1", "가운데 단 주석", Some(P1)),
            (Footnote, 1, "2", "끝에 단 주석", Some(P1)),
        ]
    );
    assert_eq!(inline(&doc, P1), "Hello[Footnote 2 1] world[Footnote 1 2]");
    let notes = part(&doc, FOOTNOTES);
    let at = |id: i32| notes.find(&format!(r#"<w:footnote w:id="{id}">"#)).unwrap();
    assert!(at(1) < at(2), "{notes}");
}

/// A document whose footnote ids say nothing about their kind or their order: a separator with
/// id 99, a user note with id 0, and references to 5, 2 (in a table cell) and 0 in that order.
fn unordered() -> DocxDocument {
    let blank = DocxDocument::create_blank().unwrap();
    let wired = apply(&blank, &[add(Footnote, P1, None, "x")]);
    let plain = |id: i32, text: &str| {
        format!(
            r#"<w:footnote w:id="{id}"><w:p><w:r><w:footnoteRef/></w:r>{}</w:p></w:footnote>"#,
            run(&format!(" {text}"))
        )
    };
    let footnotes = format!(
        r#"{HEAD}<w:footnotes {NS}><w:footnote w:type="separator" w:id="99"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="normal" w:id="7"><w:p>{}</w:p></w:footnote>{}{}{}</w:footnotes>"#,
        run("참조 없는 주석"),
        plain(0, "영"),
        plain(2, "둘"),
        plain(5, "다섯")
    );
    let reference = |id: i32| format!(r#"<w:r><w:footnoteReference w:id="{id}"/></w:r>"#);
    let body = format!(
        "<w:p>{}{}</w:p><w:tbl><w:tr><w:tc><w:p>{}{}</w:p></w:tc></w:tr></w:tbl><w:p>{}{}{}</w:p>",
        run("가"),
        reference(5),
        run("나"),
        reference(2),
        reference(0),
        reference(99),
        reference(5)
    );
    patched(&wired, &[(FOOTNOTES, footnotes), (DOC, document(&body))])
}

#[test]
fn display_marks_follow_reference_order_and_special_notes_are_told_by_type() {
    let doc = unordered();
    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    assert_eq!(
        listed(&doc),
        [
            (Footnote, 5, "1", "다섯", Some(P1)),
            (Footnote, 2, "2", "둘", Some(cell)),
            (Footnote, 0, "3", "영", Some(P2)),
            (Footnote, 7, "7", "참조 없는 주석", None),
        ]
    );
    assert_eq!(inline(&doc, P1), "가[Footnote 5 1]");
    assert_eq!(inline(&doc, cell), "나[Footnote 2 2]");
    // the separator keeps its raw id, and a second reference to a note repeats its mark
    assert_eq!(
        inline(&doc, P2),
        "[Footnote 0 3][Footnote 99 99][Footnote 5 1]"
    );

    // a new note takes an id above every id in the part, separators included
    let added = apply(&doc, &[add(Footnote, P1, Some(0), "새 주석")]);
    assert_eq!(listed(&added)[0], (Footnote, 100, "1", "새 주석", Some(P1)));
    assert_eq!(listed(&added)[1].2, "2");

    let settings = |format: &str| {
        let own = format!(
            r#"<w:footnotePr><w:numFmt w:val="{format}"/><w:numStart w:val="3"/></w:footnotePr>"#
        );
        let all = format!(
            r#"{HEAD}<w:settings {NS}><w:zoom w:percent="100"/>{own}<w:compat/></w:settings>"#
        );
        patched(&doc, &[(SETTINGS, all)])
    };
    let marks = |format: &str| {
        let doc = settings(format);
        let marks = doc.notes().iter().map(|n| n.display_mark.clone());
        marks.collect::<Vec<_>>().join(" ")
    };
    assert_eq!(marks("upperRoman"), "III IV V 7");
    assert_eq!(marks("lowerRoman"), "iii iv v 7");
    assert_eq!(marks("lowerLetter"), "c d e 7");
    assert_eq!(marks("upperLetter"), "C D E 7");
    assert_eq!(marks("decimal"), "3 4 5 7");
    assert_eq!(inline(&settings("upperRoman"), P1), "가[Footnote 5 III]");
}

#[test]
fn a_reference_inside_hangul_text_survives_edits_and_leaves_alone() {
    let blank = DocxDocument::create_blank().unwrap();
    let doc = apply(
        &blank,
        &[set(P1, "한글"), add(Footnote, P1, Some(1), "주석")],
    );
    assert_eq!(paragraph(&doc, P1).text, "한글");
    assert_eq!(inline(&doc, P1), "한[Footnote 1 1]글");

    // rewriting the paragraph keeps the reference run
    let edited = apply(&doc, &[set(P1, "한국어")]);
    assert_eq!(paragraph(&edited, P1).text, "한국어");
    let xml = part(&edited, DOC);
    assert_eq!(xml.matches(&reference("footnote", 1)).count(), 1, "{xml}");
    assert_eq!(inline(&edited, P1).replace("[Footnote 1 1]", ""), "한국어");
    assert_eq!(listed(&edited), [(Footnote, 1, "1", "주석", Some(P1))]);

    // one run holding text on both sides of the reference: only the reference goes
    let mixed = r#"<w:r><w:rPr><w:b/></w:rPr><w:t>한</w:t><w:footnoteReference w:id="1"/><w:t>글</w:t></w:r>"#;
    let other =
        r#"<w:r><w:t>남</w:t><w:footnoteReference w:id="2"/><w:endnoteReference w:id="1"/></w:r>"#;
    let body = format!("<w:p>{mixed}{other}</w:p>");
    let doc = patched(&doc, &[(DOC, document(&body))]);
    let id = 1;
    let deleted = apply(&doc, &[DocEdit::DeleteNote { kind: Footnote, id }]);
    let kept = r#"<w:r><w:rPr><w:b/></w:rPr><w:t>한</w:t><w:t>글</w:t></w:r>"#;
    assert_eq!(
        part(&deleted, DOC),
        document(&format!("<w:p>{kept}{other}</w:p>"))
    );
    assert_eq!(paragraph(&deleted, P1).text, "한글남");
    assert_eq!(part(&deleted, FOOTNOTES), notes_part("footnote", ""));
    assert!(deleted.notes().is_empty());
}

#[test]
fn edit_note_keeps_the_note_mark_and_delete_note_removes_a_lone_reference_run() {
    let blank = DocxDocument::create_blank().unwrap();
    let before = apply(&blank, &[set(P1, "Hello")]);
    let doc = apply(
        &before,
        &[
            add(Footnote, P1, None, "첫 주석"),
            add(Endnote, P1, None, "끝 주석"),
            add(Footnote, P1, Some(2), "둘째 주석"),
        ],
    );
    let edited = apply(
        &doc,
        &[
            edit(Footnote, 1, "고친 주석\n둘째 줄"),
            edit(Endnote, 1, "고친 끝 주석"),
        ],
    );
    let expected = format!(
        "{}{}",
        note("footnote", 1, &["고친 주석", "둘째 줄"]),
        note("footnote", 2, &["둘째 주석"])
    );
    assert_eq!(part(&edited, FOOTNOTES), notes_part("footnote", &expected));
    assert_eq!(
        part(&edited, ENDNOTES),
        notes_part("endnote", &note("endnote", 1, &["고친 끝 주석"]))
    );
    assert_eq!(part(&edited, DOC), part(&doc, DOC));
    assert_eq!(
        listed(&edited),
        [
            (Footnote, 2, "1", "둘째 주석", Some(P1)),
            (Footnote, 1, "2", "고친 주석\n둘째 줄", Some(P1)),
            (Endnote, 1, "1", "고친 끝 주석", Some(P1)),
        ]
    );

    // a note Word wrote keeps its start tag, its paragraph style and its own mark run
    let mark = r#"<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>"#;
    let ppr = r#"<w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>"#;
    let styled = |text: &str| {
        format!(
            r#"<w:footnote w:id="1" w:customAttr="kept"><w:p w:rsidR="00AB12CD">{ppr}{mark}{}</w:p></w:footnote>"#,
            run(text)
        )
    };
    let word = patched(
        &doc,
        &[(
            FOOTNOTES,
            notes_part("footnote", &styled(" Word가 쓴 주석")),
        )],
    );
    let rewritten = apply(&word, &[edit(Footnote, 1, "고침\n둘째")]);
    let expected = format!(
        r#"<w:footnote w:id="1" w:customAttr="kept"><w:p>{ppr}{mark}{}</w:p><w:p>{ppr}{}</w:p></w:footnote>"#,
        run(" 고침"),
        run("둘째")
    );
    assert_eq!(
        part(&rewritten, FOOTNOTES),
        notes_part("footnote", &expected)
    );

    // separators and unknown ids are not notes a user can edit or delete
    for (kind, id) in [(Footnote, 0), (Footnote, -1), (Footnote, 9), (Endnote, 2)] {
        let what = format!("{} {id}", format!("{kind:?}").to_lowercase());
        assert_eq!(not_found(&doc, edit(kind, id, "x")), what);
        assert_eq!(not_found(&doc, DocEdit::DeleteNote { kind, id }), what);
    }
    assert_eq!(
        not_found(
            &before,
            DocEdit::DeleteNote {
                kind: Footnote,
                id: 1
            }
        ),
        "footnote 1"
    );

    let (kind, id) = (Footnote, 2);
    let deleted = apply(
        &doc,
        &[
            DocEdit::DeleteNote { kind, id },
            DocEdit::DeleteNote { kind, id: 1 },
            DocEdit::DeleteNote {
                kind: Endnote,
                id: 1,
            },
        ],
    );
    // the run the middle note cut in two stays cut; nothing else of the notes is left
    let whole = format!("<w:p>{}</w:p>", run("Hello"));
    let cut = format!("<w:p>{}{}</w:p>", run("He"), run("llo"));
    assert!(part(&before, DOC).contains(&whole));
    assert_eq!(
        part(&deleted, DOC),
        part(&before, DOC).replace(&whole, &cut)
    );
    assert_eq!(part(&deleted, FOOTNOTES), notes_part("footnote", ""));
    assert_eq!(part(&deleted, ENDNOTES), notes_part("endnote", ""));
    assert!(deleted.notes().is_empty());
    assert_eq!(inline(&deleted, P1), "Hello");
}

#[test]
fn annotated_markdown_lists_only_the_notes_its_target_refers_to() {
    let blank = DocxDocument::create_blank().unwrap();
    let doc = apply(
        &blank,
        &[
            set(P1, "첫 문단"),
            DocEdit::InsertParagraphAfter {
                after_path: Some(P1.to_string()),
                runs: vec![StyledRunInput {
                    text: "둘째 문단".to_string(),
                    ..StyledRunInput::default()
                }],
                heading_level: None,
                align: None,
                style_id: None,
                list: None,
            },
            add(Footnote, P1, None, "각주 본문"),
            add(Endnote, P1, Some(1), "미주 본문"),
        ],
    );
    let markdown = |path: &str| {
        doc.to_annotated_markdown(&DocTarget::parse(path).unwrap())
            .unwrap()
    };
    let first = markdown(P1);
    assert!(first.contains("첫[^en1] 문단[^fn1]"), "{first}");
    assert!(
        first.ends_with("\n\n## Footnotes\n[^fn1]: 각주 본문\n\n## Endnotes\n[^en1]: 미주 본문"),
        "{first}"
    );
    let second = markdown(P2);
    assert!(second.contains("둘째 문단"), "{second}");
    assert!(
        !second.contains("## Footnotes") && !second.contains("## Endnotes"),
        "{second}"
    );
    assert!(markdown("/body").contains("## Footnotes"));
}
