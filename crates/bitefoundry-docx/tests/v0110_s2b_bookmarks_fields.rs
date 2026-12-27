//! Bookmark markers, authoring in each story, and DATE/REF refresh.
use bitefoundry_docx::*;
use bitefoundry_opc::{add_relationship, OpcConfig, OpcError, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const P: &str = "/body/p[1]";
const DATE: &str = r#" DATE \@ "yyyy-MM-dd" "#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SEP: &str = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;
const END: &str = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;

fn opts() -> EditOptions {
    EditOptions {
        timestamp_utc: Some("2026-03-05T09:10:11Z".into()),
        ..Default::default()
    }
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn xml(doc: &DocxDocument, part: &str) -> String {
    String::from_utf8(doc.read_part_bytes(part).unwrap()).unwrap()
}

fn fixture(body: &str, extra: &[(&str, &str, &str)]) -> DocxDocument {
    let blank = DocxDocument::create_blank().unwrap();
    let pkg = OpcPackage::from_bytes(blank.source_bytes().to_vec(), OpcConfig::default()).unwrap();
    let mut patch = PackagePatch::default();
    let main =
        format!("\u{feff}<w:document {NS} xmlns:r=\"{REL}\"><w:body>{body}</w:body></w:document>");
    patch.replace(DOC, main.into_bytes());
    let rels_path = "word/_rels/document.xml.rels";
    let mut rels = pkg.read_part(rels_path).unwrap();
    for &(name, kind, data) in extra {
        patch.add(format!("word/{name}"), data.as_bytes());
        rels = add_relationship(&rels, kind, &format!("{REL}/{kind}"), name).unwrap();
    }
    patch.replace(rels_path, rels);
    open(pkg.save_patched_to_bytes(&patch).unwrap())
}

fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    open(doc.apply_edits_bytes(edits, &opts()).unwrap().0)
}

fn bookmark(path: &str, name: &str, start: usize, end: usize) -> DocEdit {
    DocEdit::AddBookmark {
        name: name.into(),
        start_path: path.into(),
        start_char: Some(start),
        end_path: None,
        end_char: Some(end),
    }
}

fn delete(name: &str) -> DocEdit {
    DocEdit::DeleteBookmark { name: name.into() }
}

fn field(path: &str, at: Option<usize>, instruction: &str, result: Option<&str>) -> DocEdit {
    DocEdit::InsertField {
        path: path.into(),
        at_char: at,
        instruction: instruction.into(),
        cached_result: result.map(String::from),
    }
}

fn complex(instruction: &str, result: &str) -> String {
    format!(
        r#"<w:r><w:fldChar w:fldCharType="begin" w:dirty="1"/></w:r><w:r><w:instrText>{instruction}</w:instrText></w:r>{SEP}{result}{END}"#
    )
}

#[test]
fn unicode_ranges_point_and_cross_paragraph_use_distinct_ids() {
    let doc = fixture(
        "<w:p><w:r><w:t>앞가😀나뒤</w:t></w:r></w:p><w:p><w:r><w:t>abc</w:t></w:r></w:p>",
        &[],
    );
    let doc = apply(
        &doc,
        &[
            bookmark(P, "한글", 1, 4),
            bookmark(P, "_Toc123", 2, 2),
            DocEdit::AddBookmark {
                name: "A&\"".into(),
                start_path: P.into(),
                start_char: Some(3),
                end_path: Some("/body/p[2]".into()),
                end_char: Some(2),
            },
        ],
    );
    let [first, point, last] = doc.bookmarks() else {
        panic!()
    };
    assert_eq!(
        (first.name.as_str(), first.text.as_str()),
        ("한글", "가😀나")
    );
    assert_eq!(first.start_path.as_deref(), Some(P));
    assert_eq!(first.story, DOC);
    assert_eq!(point.text, "");
    assert_eq!(point.end_path, first.start_path);
    assert_eq!(last.end_path.as_deref(), Some("/body/p[2]"));
    assert_eq!(last.text, "나뒤\nab");
    assert_eq!(doc.evaluate_ref("A&\"").as_deref(), Some("나뒤\nab"));
    assert_ne!(first.id, point.id);
    assert_ne!(last.id, point.id);
    let xml = xml(&doc, DOC);
    assert!(xml.contains(&format!(
        r#"w:name="_Toc123"/><w:bookmarkEnd w:id="{}"/>"#,
        point.id
    )));
    assert!(!xml.contains(r#"xml:space="preserve" xml:space"#));
}

#[test]
fn delete_only_the_named_pair_even_across_overlaps_and_body_children() {
    let name = "한".repeat(41);
    let start = format!(r#"<w:bookmarkStart w:id="87" w:name="{name}"></w:bookmarkStart>"#);
    let end = r#"<w:bookmarkEnd w:id="87"/>"#;
    let doc = fixture(
        &format!(
            r#"{start}<w:p><w:bookmarkStart w:id="2" w:name="keep"/><w:r><w:t>one</w:t></w:r></w:p>{end}<w:p><w:r><w:t>two</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>"#
        ),
        &[],
    );
    assert_eq!(doc.bookmarks()[0].start_path, None);
    assert_eq!(doc.bookmarks()[0].end_path, None);
    assert_eq!(doc.bookmarks()[0].text, "one");
    let after = apply(&doc, &[delete(&name)]);
    assert_eq!(
        xml(&after, DOC),
        xml(&doc, DOC).replace(&start, "").replace(end, "")
    );
    assert_eq!(after.bookmarks()[0].text, "one\ntwo");
    assert!(matches!(
        after.apply_edits_bytes(&[delete(&name)], &opts()),
        Err(DocxError::TargetNotFound(_))
    ));
}

#[test]
fn validate_new_names_and_field_strings_before_writing() {
    let doc = DocxDocument::create_blank().unwrap();
    let legal = bookmark(P, &"한".repeat(40), 0, 0);
    let saved = apply(&doc, std::slice::from_ref(&legal));
    assert_eq!(saved.bookmarks()[0].text, "");
    for name in ["", "12", "a b", "x\u{2003}y", "a\0", &"한".repeat(41)] {
        assert!(matches!(
            doc.apply_edits_bytes(&[bookmark(P, name, 0, 0)], &opts()),
            Err(DocxError::InvalidEdit(_))
        ));
    }
    assert!(matches!(
        doc.apply_edits_bytes(&[legal.clone(), legal], &opts()),
        Err(DocxError::InvalidEdit(_))
    ));
    for edit in [
        field(P, None, " \n", None),
        field(P, None, "x\0", None),
        field(P, None, "DATE", Some("\u{1}")),
    ] {
        assert!(matches!(
            doc.apply_edits_bytes(&[edit], &opts()),
            Err(DocxError::InvalidEdit(_))
        ));
    }
}

#[test]
fn cached_text_roundtrips_and_empty_cache_marks_only_begin_dirty() {
    let instruction = r#" IF "A&B" < "Z" "#;
    let doc = apply(
        &DocxDocument::create_blank().unwrap(),
        &[
            field(P, None, instruction, Some("A\tB\n<&>")),
            field(P, None, "PAGE", None),
        ],
    );
    assert_eq!(doc.fields()[0].raw_instr, instruction);
    assert_eq!(doc.fields()[0].cached_result, "A\tB\n<&>");
    assert_eq!(doc.fields()[1].kind, FieldKind::Page);
    let raw = xml(&doc, DOC);
    assert_eq!(raw.matches("w:dirty").count(), 1);
    assert!(raw.contains(r#"w:fldCharType="begin" w:dirty="true""#));
    assert_eq!(raw.matches(SEP).count(), 2);
    assert_eq!(raw.matches(END).count(), 2);
}

#[test]
fn field_boundaries_are_outside_and_interiors_fail() {
    let text = "<w:r><w:t>old</w:t></w:r>";
    for raw in [
        complex(DATE, text),
        format!(r#"<w:fldSimple w:instr="DATE">{text}</w:fldSimple>"#),
    ] {
        let doc = fixture(&format!("<w:p>{raw}</w:p>"), &[]);
        for edit in [
            bookmark(P, "mid", 1, 1),
            bookmark(P, "range", 0, 2),
            field(P, Some(1), "PAGE", None),
        ] {
            assert!(matches!(
                doc.apply_edits_bytes(&[edit], &opts()),
                Err(DocxError::TokenCrossesBoundary { .. })
            ));
        }
        let marked = apply(&doc, &[bookmark(P, "full", 0, 3)]);
        let output = xml(&marked, DOC);
        assert!(output.find("bookmarkStart").unwrap() < output.find(&raw).unwrap());
        assert!(output.find("bookmarkEnd").unwrap() > output.find(&raw).unwrap());
        for at in [0, 3] {
            let out = xml(&apply(&doc, &[field(P, Some(at), "PAGE", None)]), DOC);
            assert_eq!(out.find("PAGE").unwrap() < out.find(&raw).unwrap(), at == 0);
        }
    }
}

#[test]
fn edit_each_story_and_keep_notes_out_of_field_and_merge_writes() {
    let mut extra = Vec::new();
    let foot = format!(
        r#"<w:footnotes {NS}><w:footnote w:type="separator" w:id="0"><w:p><w:bookmarkStart w:id="0" w:name="skip"/></w:p></w:footnote><w:footnote w:id="7"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote></w:footnotes>"#
    );
    let end = format!(
        r#"<w:endnotes {NS}><w:endnote w:id="7"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:endnote></w:endnotes>"#
    );
    extra.push(("footnotes.xml", "footnotes", foot.as_str()));
    extra.push(("endnotes.xml", "endnotes", end.as_str()));
    let doc = fixture("<w:p/><w:sectPr/>", &extra);
    let local = |path: &str| {
        vec![
            bookmark(path, "temp", 0, 0),
            delete("temp"),
            field(path, None, DATE, Some("old")),
            bookmark(path, "local", 0, 3),
        ]
    };
    let hf = |kind, path| DocEdit::EditHeaderFooter {
        section_index: None,
        kind,
        slot: HeaderFooterSlot::Default,
        edits: local(path),
    };
    let note = |kind, path| DocEdit::EditNoteStory {
        kind,
        id: 7,
        edits: local(path),
    };
    let doc = apply(
        &doc,
        &[
            hf(HeaderFooterKind::Header, "/hdr/p[1]"),
            hf(HeaderFooterKind::Footer, "/ftr/p[1]"),
            note(NoteKind::Footnote, "/footnote/p[1]"),
            note(NoteKind::Endnote, "/endnote/p[1]"),
        ],
    );
    assert_eq!(doc.bookmarks().len(), 4);
    assert!(doc.bookmarks().iter().all(|b| b.name == "local"));
    assert_eq!(doc.evaluate_ref("local"), None);
    assert_eq!(doc.fields().len(), 2);
    for (item, path) in doc.fields().iter().zip(["/hdr/p[1]", "/ftr/p[1]"]) {
        assert_eq!(item.start_path, path);
        assert_eq!(item.raw_instr, DATE);
        let b = doc
            .bookmarks()
            .iter()
            .find(|b| b.story == item.story)
            .unwrap();
        assert_eq!(b.start_path.as_deref(), Some(path));
        assert_eq!(b.text, "old");
        assert_eq!(b.note_id, None);
    }
    let (bytes, count) = doc.update_fields_bytes(&opts()).unwrap();
    assert_eq!(count, 2);
    let refreshed = open(bytes);
    assert!(refreshed
        .fields()
        .iter()
        .all(|f| f.cached_result == "2026-03-05"));
    let merge = MergeOptions {
        eval_date_utc: opts().timestamp_utc,
        ..Default::default()
    };
    let merged = open(
        doc.merge_record_bytes(&Default::default(), &merge)
            .unwrap()
            .0,
    );
    for (kind, root) in [
        (NoteKind::Footnote, "footnote"),
        (NoteKind::Endnote, "endnote"),
    ] {
        let b = doc
            .bookmarks()
            .iter()
            .find(|b| b.note_kind == Some(kind))
            .unwrap();
        assert_eq!(b.story, format!("word/{root}s.xml"));
        assert_eq!(b.note_id, Some(7));
        assert_eq!(b.start_path, Some(format!("/{root}/p[1]")));
        assert_eq!(b.end_path, b.start_path);
        assert_eq!(b.text, "not");
        let raw = xml(&doc, &b.story);
        assert!(raw.contains(DATE));
        assert_eq!(xml(&refreshed, &b.story), raw);
        assert_eq!(xml(&merged, &b.story), raw);
    }
}

#[test]
fn refresh_date_before_refs_in_main_and_shared_header_with_bom() {
    let header = format!(
        r#"<w:hdr {NS}><w:p><w:fldSimple w:instr="REF Stamp" w:dirty='1' w:foo="keep"/></w:p></w:hdr>"#
    );
    let reference = r#"<w:headerReference w:type="default" r:id="header"/>"#;
    let body = format!(
        r#"<w:p/><w:p><w:pPr><w:sectPr>{reference}</w:sectPr></w:pPr></w:p><w:sectPr>{reference}</w:sectPr>"#
    );
    let doc = fixture(&body, &[("header.xml", "header", &header)]);
    let doc = apply(
        &doc,
        &[
            field(P, None, r"REF Stamp \h", None),
            field("/body/p[2]", None, DATE, Some("old")),
            bookmark("/body/p[2]", "Stamp", 0, 3),
        ],
    );
    assert_eq!(doc.evaluate_ref("Stamp").unwrap(), "old");
    let (bytes, count) = doc.update_fields_bytes(&opts()).unwrap();
    assert_eq!(count, 3);
    let out = open(bytes);
    assert_eq!(out.fields().len(), 3);
    assert!(out.fields().iter().all(|f| f.cached_result == "2026-03-05"));
    assert_eq!(out.evaluate_ref("Stamp").unwrap(), "2026-03-05");
    assert!(xml(&out, DOC).starts_with('\u{feff}'));
    assert!(!xml(&out, DOC).contains("w:dirty"));
    let hdr = xml(&out, "word/header.xml");
    assert!(hdr.contains(r#"w:foo="keep""#));
    assert!(!hdr.contains("w:dirty"));
}

#[test]
fn locked_nontext_unresolved_and_layout_fields_keep_original_xml() {
    let mut body = String::from(
        r#"<w:p><w:bookmarkStart w:id="1" w:name="B"/><w:r><w:t>abc</w:t></w:r><w:bookmarkEnd w:id="1"/>"#,
    );
    let old = "<w:r><w:t>old</w:t></w:r>";
    for instr in [
        r"REF B \p",
        r"REF B \N",
        r"REF B \r",
        r"REF B \w",
        r"REF B \t",
        "REF missing",
        "PAGE",
        "NUMPAGES",
        "SECTIONPAGES",
        "PAGEREF B",
        "TOC",
    ] {
        body.push_str(&complex(instr, old));
    }
    body.push_str(&complex(DATE, old).replace("w:dirty", r#"w:fldLock="1" w:dirty"#));
    body.push_str(r#"<w:fldSimple w:instr="REF B" w:fldLock="true" w:dirty="1">"#);
    body.push_str(&complex(DATE, old));
    body.push_str("</w:fldSimple></w:p>");
    let doc = fixture(&body, &[]);
    let (bytes, count) = doc.update_fields_bytes(&opts()).unwrap();
    assert_eq!(count, 0);
    assert_eq!(xml(&open(bytes), DOC), xml(&doc, DOC));
}

#[test]
fn nested_objects_markers_and_split_delimiters_survive() {
    let mut protected = String::new();
    for result in [
        r#"<w:fldSimple w:instr="PAGE"/>"#,
        r#"<w:bookmarkStart w:id="5" w:name="B"/><w:r><w:t>X</w:t></w:r><w:bookmarkEnd w:id="5"/>"#,
        "<w:r><w:drawing/></w:r>",
        r#"<w:r><w:footnoteReference w:id="3"/></w:r>"#,
        "<w:r><w:object/></w:r>",
    ] {
        protected.push_str(&complex(DATE, result));
    }
    protected.push_str(
        r#"<w:fldSimple w:instr="REF B" w:dirty="1"><w:r><w:drawing/></w:r></w:fldSimple>"#,
    );
    protected.push_str(&complex(DATE, "").replace(
        END,
        r#"<w:r><w:t>old</w:t><w:fldChar w:fldCharType="end"/></w:r>"#,
    ));
    let doc = fixture(
        &format!(r#"<w:p>{protected}<w:fldSimple w:instr="REF B" w:dirty="1"/></w:p>"#),
        &[],
    );
    let (bytes, count) = doc.update_fields_bytes(&opts()).unwrap();
    assert_eq!(count, 1);
    let doc = open(bytes);
    assert!(xml(&doc, DOC).contains(&protected));
    assert_eq!(doc.fields().last().unwrap().cached_result, "X");
}

#[test]
fn preserve_result_or_instruction_format_and_save_in_place() {
    let bold = "<w:rPr><w:b/></w:rPr>";
    let italic = "<w:rPr><w:i/></w:rPr>";
    let first = complex(DATE, &format!("<w:r>{bold}<w:t>old</w:t></w:r>"));
    let second = complex(DATE, "")
        .replace(SEP, "")
        .replace("<w:instrText>", &format!("{italic}<w:instrText>"));
    let doc = fixture(&format!("<w:p>{first}{second}</w:p>"), &[]);
    let path = std::env::temp_dir().join(format!("bf-s2b-{}.docx", std::process::id()));
    std::fs::write(&path, doc.source_bytes()).unwrap();
    let count = DocxDocument::open(&path)
        .unwrap()
        .update_fields_save(&path, &opts())
        .unwrap();
    let out = DocxDocument::open(&path).unwrap();
    std::fs::remove_file(path).unwrap();
    assert_eq!(count, 2);
    let raw = xml(&out, DOC);
    for props in [bold, italic] {
        assert!(raw.contains(&format!(
            r#"{SEP}<w:r>{props}<w:t xml:space="preserve">2026-03-05"#
        )));
    }
    assert!(!raw.contains("w:dirty"));
}

#[test]
fn protection_and_signature_guards_apply_to_refresh() {
    let body = r#"<w:p><w:fldSimple w:instr="DATE"/></w:p>"#;
    let settings = format!(
        r#"<w:settings {NS}><w:documentProtection w:edit="trackedChanges" w:enforcement="1"/></w:settings>"#
    );
    let doc = fixture(body, &[("settings.xml", "settings", &settings)]);
    assert!(matches!(
        doc.update_fields_bytes(&opts()),
        Err(DocxError::ProtectedDocument { .. })
    ));
    for op in [
        bookmark(P, "b", 0, 0),
        delete("b"),
        field(P, None, "PAGE", None),
    ] {
        assert!(matches!(
            doc.apply_edits_bytes(&[op], &opts()),
            Err(DocxError::ProtectedDocument { .. })
        ));
    }
    let forced = EditOptions {
        force_unprotect: true,
        ..opts()
    };
    assert!(open(doc.update_fields_bytes(&forced).unwrap().0)
        .protection()
        .is_none());
    let plain = fixture(body, &[]);
    let pkg = OpcPackage::from_bytes(plain.source_bytes().to_vec(), OpcConfig::default()).unwrap();
    let mut patch = PackagePatch::default();
    patch.add("_xmlsignatures/sig1.xml", b"<Signature/>".as_slice());
    let signed = open(pkg.save_patched_to_bytes(&patch).unwrap());
    assert!(matches!(
        signed.update_fields_bytes(&opts()),
        Err(DocxError::Opc(OpcError::DigitallySigned(_)))
    ));
    let strip = EditOptions {
        strip_signatures: true,
        ..opts()
    };
    assert!(
        !open(signed.update_fields_bytes(&strip).unwrap().0)
            .outline()
            .digitally_signed
    );
}

#[test]
fn nested_dates_do_not_overlap_and_simple_result_keeps_properties() {
    let nested = r#"<w:fldSimple w:instr="DATE" w:dirty="1"><w:r><w:rPr><w:b/></w:rPr><w:t>old</w:t></w:r></w:fldSimple>"#;
    let outer = complex(DATE, nested);
    let doc = fixture(&format!("<w:p>{outer}</w:p>"), &[]);
    let (bytes, count) = doc.update_fields_bytes(&opts()).unwrap();
    let out = open(bytes);
    assert_eq!(count, 1);
    assert_eq!(out.fields().len(), 2);
    let raw = xml(&out, DOC);
    assert!(raw.contains(r#"<w:fldSimple w:instr="DATE"><w:r><w:rPr><w:b/></w:rPr>"#));
    assert_eq!(raw.matches("w:dirty").count(), 1);
    assert_eq!(
        out.fields()[1].cached_result,
        DocxDocument::evaluate_date(None, "2026-03-05").unwrap()
    );
}

#[test]
fn only_fields_inside_the_toc_are_in_toc() {
    let begin = |instr: &str| {
        format!(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>{instr}</w:instrText></w:r>{SEP}"#
        )
    };
    let result = "<w:r><w:t>1</w:t></w:r>";
    let entry = |n: u8| {
        let page = complex(&format!("PAGEREF _Toc{n} \\h"), result);
        complex(&format!("HYPERLINK \\l _Toc{n}"), &page)
    };
    let locked_page =
        r#"<w:fldSimple w:instr="PAGE" w:fldLock="1"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#;
    let sdt = |lock: &str, inner: &str| {
        format!(
            r#"<w:sdt><w:sdtPr><w:lock w:val="{lock}"/></w:sdtPr><w:sdtContent>{inner}</w:sdtContent></w:sdt>"#
        )
    };
    let after = [
        complex("PAGE", result),
        complex("NUMPAGES", result),
        complex("SEQ Figure", result),
        sdt("sdtContentLocked", locked_page),
    ]
    .concat();
    let doc = fixture(
        &format!(
            "<w:p>{}</w:p><w:p>{}{}</w:p><w:p>{}{}{END}{after}</w:p>",
            complex("PAGE", result),
            begin("TOC \\o &quot;1-3&quot;"),
            entry(1),
            entry(2),
            sdt("sdtContentLocked", locked_page),
        ),
        &[],
    );
    let got: Vec<_> = doc
        .fields()
        .iter()
        .map(|f| (f.raw_instr.split(' ').next().unwrap(), f.locked, f.in_toc))
        .collect();
    assert_eq!(
        got,
        [
            ("PAGE", false, false),
            ("TOC", false, false),
            ("HYPERLINK", false, true),
            ("PAGEREF", false, true),
            ("HYPERLINK", false, true),
            ("PAGEREF", false, true),
            ("PAGE", true, true),
            ("PAGE", false, false),
            ("NUMPAGES", false, false),
            ("SEQ", false, false),
            ("PAGE", true, false),
        ]
    );
}

#[test]
fn bookmarks_say_where_in_their_paragraph_they_start() {
    let mark = |n: u8| {
        format!(r#"<w:bookmarkStart w:id="{n}" w:name="b{n}"/><w:bookmarkEnd w:id="{n}"/>"#)
    };
    let page = r#"<w:r><w:br w:type="page"/></w:r>"#;
    let body = [
        mark(0),
        "<w:p>".into(),
        mark(1),
        "<w:r><w:t>가😀&amp;</w:t><w:tab/><w:br/><w:cr/></w:r>".into(),
        mark(2),
        page.into(),
        mark(3),
        r#"<w:del w:id="90"><w:r><w:delText>gone</w:delText><w:tab/><w:br w:type="page"/></w:r></w:del>"#.into(),
        format!(r#"<w:moveFrom w:id="91"><w:r><w:t>moved</w:t></w:r>{page}</w:moveFrom>"#),
        mark(4),
        format!(r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>REF x</w:instrText><w:br w:type="page"/></w:r>{SEP}<w:r><w:t>see</w:t></w:r>{page}{END}"#),
        mark(5),
        r#"<w:r><w:sym w:font="Symbol" w:char="F0B1"/></w:r>"#.into(),
        format!("<w:r><w:pict><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r>{page}{}</w:p></w:txbxContent></w:pict></w:r>", mark(6)),
        r#"<w:ins w:id="92"><w:r><w:t>in</w:t></w:r></w:ins>"#.into(),
        mark(7),
        "</w:p><w:p><w:r><w:t>z</w:t></w:r>".into(),
        mark(8),
        "</w:p>".into(),
    ]
    .concat();
    let doc = fixture(&body, &[]);
    let got: Vec<_> = doc
        .bookmarks()
        .iter()
        .map(|b| (b.start_path.as_deref(), b.start_char, b.page_breaks_before))
        .collect();
    assert_eq!(
        got,
        [
            (None, None, 0),
            (Some(P), Some(0), 0),
            (Some(P), Some(6), 0),
            (Some(P), Some(6), 1),
            (Some(P), Some(6), 1),
            (Some(P), Some(9), 2),
            (Some(P), Some(10), 2),
            (Some(P), Some(12), 2),
            (Some("/body/p[2]"), Some(1), 0),
        ]
    );
    // the same characters the reader shows
    let BodyBlock::Paragraph(p) = &doc.blocks()[0] else {
        panic!()
    };
    assert_eq!(p.text.chars().count(), 12);
}

fn mark(name: &str) -> String {
    format!(r#"<w:bookmarkStart w:id="{name}" w:name="{name}"/><w:bookmarkEnd w:id="{name}"/>"#)
}

fn starts(doc: &DocxDocument) -> Vec<(Option<&str>, Option<usize>, usize)> {
    let marks = doc.bookmarks().iter();
    marks
        .map(|b| (b.start_path.as_deref(), b.start_char, b.page_breaks_before))
        .collect()
}

const BEGIN: &str = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
const PAGE_BREAK: &str = r#"<w:r><w:br w:type="page"/></w:r>"#;
const SEE: &str = "<w:r><w:t>see</w:t></w:r>";

#[test]
fn deleted_field_marks_leave_the_visible_fields_alone() {
    let instr = "<w:r><w:instrText>REF x</w:instrText></w:r>";
    let shown = format!("{SEE}{PAGE_BREAK}");
    for hidden in ["del", "moveFrom"] {
        // a replaced begin, and a replaced end inside a field
        let begin = format!("<w:{hidden}>{BEGIN}</w:{hidden}><w:ins>{BEGIN}</w:ins>{instr}{SEP}");
        let end = format!("<w:{hidden}>{instr}{SEP}{END}</w:{hidden}><w:ins>{END}</w:ins>");
        let doc = fixture(
            &format!(
                "<w:p>{begin}{shown}{end}{}</w:p><w:p>{shown}{}</w:p>",
                mark("a"),
                mark("b")
            ),
            &[],
        );
        assert_eq!(
            starts(&doc),
            [(Some(P), Some(3), 1), (Some("/body/p[2]"), Some(3), 1)]
        );
        let fields = doc.fields();
        assert_eq!(fields.len(), 1);
        assert_eq!(fields[0].raw_instr, "REF x");
        assert_eq!(fields[0].cached_result, "see");
    }
}

#[test]
fn alternate_content_branches_keep_their_fields_apart() {
    let both = |inner: &str| {
        format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">{inner}</mc:Choice><mc:Fallback>{inner}</mc:Fallback></mc:AlternateContent>"#
        )
    };
    let opening = format!("{BEGIN}<w:r><w:instrText>TOC</w:instrText></w:r>{SEP}");
    let page = complex("PAGE", SEE);
    let toc = format!("{opening}{SEE}{END}");
    let boxed =
        format!("<w:r><w:pict><w:txbxContent><w:p>{page}</w:p></w:txbxContent></w:pict></w:r>");
    let in_toc = |body: String| -> Vec<String> {
        let doc = fixture(&body, &[]);
        let fields = doc.fields().iter();
        fields
            .map(|f| format!("{} {}", f.raw_instr, f.in_toc))
            .collect()
    };
    // the opening alone in each branch, its end after them
    assert_eq!(
        in_toc(format!(
            "<w:p>{}{SEE}{END}</w:p><w:p>{page}</w:p>",
            both(&opening)
        )),
        ["PAGE false"]
    );
    // a whole TOC in each branch, and fields in text boxes, are still found
    assert_eq!(
        in_toc(format!("<w:p>{}{}{page}</w:p>", both(&toc), both(&boxed))),
        [
            "TOC false",
            "TOC false",
            "PAGE false",
            "PAGE false",
            "PAGE false"
        ]
    );
}

#[test]
fn block_level_alternate_content_has_no_bookmark_position() {
    let inner = format!("<w:p>{SEE}{PAGE_BREAK}{}</w:p>", mark("in"));
    let doc = fixture(
        &format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps">{inner}</mc:Choice></mc:AlternateContent><w:p>{SEE}{}</w:p>"#,
            mark("after")
        ),
        &[],
    );
    assert_eq!(starts(&doc), [(None, None, 0), (Some(P), Some(3), 0)]);
    assert_eq!(doc.bookmarks()[0].end_path, None);
}

#[test]
fn line_ends_count_once() {
    for text in [
        "a\r\nb",
        "a\rb",
        "a\nb",
        "<![CDATA[a\r\nb]]>",
        "<![CDATA[a\rb]]>",
    ] {
        let doc = fixture(
            &format!("<w:p><w:r><w:t>{text}</w:t></w:r>{}</w:p>", mark("a")),
            &[],
        );
        assert_eq!(starts(&doc), [(Some(P), Some(3), 0)], "{text:?}");
    }
    // a character reference is no line end
    let body = format!("<w:p><w:r><w:t>a&#13;\nb</w:t></w:r>{}</w:p>", mark("a"));
    assert_eq!(starts(&fixture(&body, &[])), [(Some(P), Some(4), 0)]);
}

#[test]
fn attributes_of_other_namespaces_are_not_the_word_ones() {
    let x = r#"xmlns:x="urn:x""#;
    let doc = fixture(
        &format!(
            r#"<w:p><w:r><w:br {x} x:type="other" w:type="page"/><w:br {x} x:type="page"/></w:r>{}<w:fldSimple {x} x:instr="other" w:instr="TOC">{}</w:fldSimple></w:p>"#,
            mark("a"),
            complex("PAGE", SEE)
        ),
        &[],
    );
    assert_eq!(starts(&doc), [(Some(P), Some(1), 1)]);
    let fields = doc.fields().iter();
    let got: Vec<_> = fields.map(|f| (f.raw_instr.as_str(), f.in_toc)).collect();
    assert_eq!(got, [("TOC", false), ("PAGE", true)]);
}

#[cfg(feature = "serde")]
#[test]
fn tagged_edits_roundtrip_through_document_bookmarks_and_fields() {
    use serde::de::value::{Error, MapDeserializer};
    use serde::Deserialize;

    fn edit(fields: &[(&str, &str)]) -> DocEdit {
        DocEdit::deserialize(MapDeserializer::<_, Error>::new(fields.iter().copied())).unwrap()
    }
    fn both<T: serde::Serialize + serde::de::DeserializeOwned>() {}
    both::<DocEdit>();
    both::<BookmarkItem>();
    let add = edit(&[("op", "add_bookmark"), ("name", "한글"), ("start_path", P)]);
    let insert = edit(&[
        ("op", "insert_field"),
        ("path", P),
        ("instruction", "REF 한글"),
    ]);
    let remove = edit(&[("op", "delete_bookmark"), ("name", "한글")]);
    let doc = fixture("<w:p><w:r><w:t>abc</w:t></w:r></w:p>", &[]);
    let doc = apply(&doc, &[add, insert]);
    assert_eq!(doc.bookmarks()[0].text, "abc");
    let out = open(doc.update_fields_bytes(&opts()).unwrap().0);
    assert_eq!(out.fields()[0].cached_result, "abc");
    assert!(apply(&out, &[remove]).bookmarks().is_empty());
}
