//! Raw XML edits and added parts in a document's edit batch, raw reads, and `validate`.

use bitefoundry_docx::*;
use bitefoundry_opc::{OpcError, OpcPackage, PackagePatch};
use std::path::Path;

const DOC: &str = "word/document.xml";
const STYLES: &str = "word/styles.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn fixture(name: &str) -> Vec<u8> {
    let dir = Path::new(env!("CARGO_MANIFEST_DIR")).join("../bitefoundry-opc/tests/fixtures");
    std::fs::read(dir.join(name)).unwrap()
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// `bytes` with `change` made to a part, which is added when it is not there.
fn with(bytes: Vec<u8>, part: &str, change: impl Fn(String) -> String) -> Vec<u8> {
    let package = OpcPackage::from_bytes(bytes, OpcConfig::default()).unwrap();
    let mut patch = PackagePatch::default();
    match package.read_part_xml_utf8(part) {
        Ok(xml) => patch.replace(part, change(xml)),
        Err(_) => patch.add(part, change(String::new())),
    };
    package.save_patched_to_bytes(&patch).unwrap()
}

/// A blank document with the paragraphs "one" and "two".
fn two() -> Vec<u8> {
    let blank = DocxDocument::create_blank()
        .unwrap()
        .to_zip_bytes()
        .unwrap();
    let body =
        "<w:body><w:p><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p></w:body>";
    with(blank, DOC, |xml| {
        let (a, b) = (xml.find("<w:body").unwrap(), xml.find("</w:body>").unwrap());
        format!("{}{body}{}", &xml[..a], &xml[b + 9..])
    })
}

fn text(path: &str, text: &str) -> DocEdit {
    DocEdit::SetParagraph {
        path: path.into(),
        runs: vec![StyledRunInput {
            text: text.into(),
            ..Default::default()
        }],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    }
}

fn raw(part: &str, xpath: &str, action: RawAction, fragment: Option<&str>) -> DocEdit {
    let xml_fragment = fragment.map(String::from);
    DocEdit::RawSet(RawSet {
        xml_fragment,
        ..RawSet::new(part, xpath, action)
    })
}

fn embed(xpath: &str, from: usize) -> DocEdit {
    DocEdit::RawSet(RawSet {
        attr_name: Some("r:embed".into()),
        attr_value_from_op: Some(from),
        ..RawSet::new(DOC, xpath, RawAction::SetAttr)
    })
}

fn image(part: &str) -> DocEdit {
    DocEdit::AddPart(AddPart {
        parent_part: DOC.into(),
        part_path: part.into(),
        content_type: "image/png".into(),
        rel_type: format!("{REL}/image"),
        bytes: b"\x89PNG\0<".to_vec(),
    })
}

fn apply(bytes: &[u8], edits: &[DocEdit]) -> Result<Vec<u8>, DocxError> {
    let doc = open(bytes.to_vec());
    let out = doc.apply_edits_bytes(edits, &EditOptions::default());
    let live = doc.apply_edits_in_memory(edits, &EditOptions::default());
    assert_eq!(out.is_ok(), live.is_ok());
    // nothing reaches the document the batch started from
    assert_eq!(doc.to_zip_bytes().unwrap(), bytes);
    let (out, outcome) = out?;
    assert_eq!(outcome.applied, edits.len());
    let live = live.unwrap().0;
    assert_eq!(
        live.raw_xml(DOC, None, None, None).unwrap(),
        open(out.clone()).raw_xml(DOC, None, None, None).unwrap()
    );
    assert_eq!(validate(&out).errors, []);
    Ok(out)
}

fn texts(bytes: Vec<u8>) -> Vec<String> {
    let xml = open(bytes)
        .raw_xml(DOC, Some("//w:t"), None, None)
        .unwrap()
        .xml;
    let inner = |t: &str| t[t.find('>').unwrap() + 1..t.rfind('<').unwrap()].to_string();
    xml.lines().map(inner).collect()
}

#[test]
fn raw_edits_compose_with_the_edits_around_them() {
    let bom = with(two(), DOC, |xml| format!("\u{feff}{xml}"));
    for bytes in [two(), bom.clone()] {
        let run = "<w:p><w:r><w:t>new</w:t></w:r></w:p>";
        let batch = [
            text("/body/p[1]", "ONE"),
            raw(
                DOC,
                "/w:document/w:body/w:p[1]",
                RawAction::InsertAfter,
                Some(run),
            ),
            text("/body/p[3]", "TWO"),
            text("/body/p[2]", "NEW"),
        ];
        assert_eq!(texts(apply(&bytes, &batch).unwrap()), ["ONE", "NEW", "TWO"]);
        // the last edit fails, so none is made
        let mut bad = batch.to_vec();
        bad.push(raw(DOC, "//w:p", RawAction::Remove, None));
        let e = apply(&bytes, &bad).unwrap_err();
        assert!(e.to_string().contains("matches 3 elements"), "{e}");
        for fragment in ["<w:p>", "<!DOCTYPE x>"] {
            let e = apply(
                &bytes,
                &[raw(DOC, "(//w:p)[1]", RawAction::Append, Some(fragment))],
            );
            let e = e.unwrap_err();
            assert!(e.to_string().contains("at byte offset"), "{e}");
        }
    }
    let saved = apply(&bom, &[raw(DOC, "(//w:p)[1]", RawAction::Remove, None)]).unwrap();
    let package = OpcPackage::from_bytes(saved, OpcConfig::default()).unwrap();
    assert!(package
        .read_part(DOC)
        .unwrap()
        .starts_with("\u{feff}<".as_bytes()));
}

#[test]
fn later_edits_see_raw_styles_and_ids() {
    let style = r#"<w:style w:type="paragraph" w:styleId="Mine"><w:name w:val="Mine"/></w:style>"#;
    let edits = [
        raw(STYLES, "/w:styles", RawAction::Append, Some(style)),
        DocEdit::SetParagraphStyle {
            path: "/body/p[1]".into(),
            style_id: "Mine".into(),
        },
        raw(
            DOC,
            "(//w:p)[1]",
            RawAction::Prepend,
            Some(r#"<w:bookmarkStart w:id="900" w:name="b"/><w:bookmarkEnd w:id="900"/>"#),
        ),
        DocEdit::AddBookmark {
            name: "c".into(),
            start_path: "/body/p[2]".into(),
            start_char: None,
            end_path: None,
            end_char: None,
        },
    ];
    // without the raw edit the style does not exist
    assert!(apply(&two(), &edits[1..2]).is_err());
    let out = open(apply(&two(), &edits).unwrap());
    let marks = out
        .raw_xml(DOC, Some("//w:bookmarkStart[@w:id='901']"), None, None)
        .unwrap();
    assert_eq!(marks.matches, 1);
    assert_eq!(
        out.raw_xml(DOC, Some("//w:pStyle[@w:val='Mine']"), None, None)
            .unwrap()
            .matches,
        1
    );
}

#[test]
fn an_added_part_gives_its_relationship_id_to_later_edits() {
    let blip = r#"<w:p><w:r><w:t>x</w:t></w:r><a:blip/></w:p>"#;
    let add = [
        image("word/media/new.png"),
        raw(
            DOC,
            "/w:document/w:body/w:p[1]",
            RawAction::InsertBefore,
            Some(blip),
        ),
        embed("//a:blip", 0),
    ];
    let out = open(apply(&two(), &add).unwrap());
    let id = open(two())
        .raw_xml(RELS, Some("//rel:Relationship"), None, None)
        .map_or(0, |r| r.matches)
        + 1;
    let blip = format!("//a:blip[@r:embed='rId{id}']");
    assert_eq!(
        out.raw_xml(DOC, Some(&blip), None, None).unwrap().matches,
        1
    );
    assert_eq!(
        out.read_part_bytes("word/media/new.png").unwrap(),
        b"\x89PNG\0<"
    );

    let fails = |edits: Vec<DocEdit>, said: &str| {
        let e = apply(&two(), &edits).unwrap_err().to_string();
        assert!(e.contains(said), "{e}");
    };
    let retarget = DocEdit::RawSet(RawSet {
        attr_name: Some("Target".into()),
        attr_value: Some("styles.xml".into()),
        ..RawSet::new(
            RELS,
            &format!("//rel:Relationship[@Id='rId{id}']"),
            RawAction::SetAttr,
        )
    });
    let [a, b, c] = add.clone();
    fails(
        vec![a.clone(), b.clone(), retarget, c],
        "edit 3 (0-based): attr_value_from_op 0",
    );
    let mut elsewhere = RawSet::new(STYLES, "/w:styles", RawAction::SetAttr);
    (elsewhere.attr_name, elsewhere.attr_value_from_op) = (Some("r:embed".into()), Some(0));
    fails(
        vec![a.clone(), DocEdit::RawSet(elsewhere)],
        "not of this part",
    );
    fails(
        vec![b, embed("//a:blip", 0), a],
        "is not an earlier add_part",
    );
    let mut xml = AddPart {
        parent_part: DOC.into(),
        part_path: "customXml/item9.xml".into(),
        content_type: "application/xml".into(),
        rel_type: format!("{REL}/customXml"),
        bytes: b"<root><item></root>".to_vec(),
    };
    fails(
        vec![DocEdit::AddPart(xml.clone())],
        "customXml/item9.xml: malformed XML: at byte offset",
    );
    xml.bytes = b"<root/>".to_vec();
    apply(&two(), &[DocEdit::AddPart(xml)]).unwrap();
}

#[test]
fn protection_signatures_macros_and_stories_are_respected() {
    let edits = [image("word/media/a.png")];
    let raw_edits = [raw(DOC, "(//w:p)[1]", RawAction::Remove, None)];
    let protect = DocEdit::SetDocumentProtection {
        protection: Some(DocumentProtection {
            kind: ProtectionKind::ReadOnly,
            enforced: true,
            formatting: false,
        }),
    };
    let locked = open(two())
        .apply_edits_bytes(&[protect], &EditOptions::default())
        .unwrap()
        .0;
    let force = EditOptions {
        force_unprotect: true,
        ..Default::default()
    };
    for edits in [&edits, &raw_edits] {
        assert!(matches!(
            open(locked.clone()).apply_edits_bytes(edits, &EditOptions::default()),
            Err(DocxError::ProtectedDocument { .. })
        ));
        assert!(
            open(locked.clone())
                .apply_edits_bytes(edits, &force)
                .unwrap()
                .0
                != locked
        );
        let signed = open(fixture("negative/signed_doc.docx"));
        assert!(matches!(
            signed.apply_edits_bytes(edits, &EditOptions::default()),
            Err(DocxError::Opc(OpcError::DigitallySigned(_)))
        ));
        let story = DocEdit::EditHeaderFooter {
            section_index: None,
            kind: HeaderFooterKind::Header,
            slot: HeaderFooterSlot::Default,
            edits: edits.to_vec(),
        };
        assert!(matches!(
            open(two()).apply_edits_bytes(&[story], &EditOptions::default()),
            Err(DocxError::InvalidEdit(_))
        ));
    }
    let project = AddPart {
        parent_part: DOC.into(),
        part_path: "word/vbaProject.bin".into(),
        content_type: "application/vnd.ms-office.vbaProject".into(),
        rel_type: "http://schemas.microsoft.com/office/2006/relationships/vbaProject".into(),
        bytes: b"x".to_vec(),
    };
    let macros = apply(&two(), &[DocEdit::AddPart(project)]).unwrap();
    let drop = raw(
        RELS,
        "//rel:Relationship[@Target='vbaProject.bin']",
        RawAction::Remove,
        None,
    );
    assert!(matches!(
        apply(&macros, &[drop]),
        Err(DocxError::Unsupported(_))
    ));
}

#[test]
fn validate_reports_document_faults() {
    let codes = |bytes: &[u8]| {
        let report = validate(bytes);
        assert_eq!(report.valid, report.errors.is_empty());
        let pair = |e: ValidationIssue| (e.part, e.code);
        report.errors.into_iter().map(pair).collect::<Vec<_>>()
    };
    let own = |part: &str, code: &str| vec![(part.to_string(), code.to_string())];
    assert_eq!(codes(&fixture("contract_kr.docx")), []);
    assert_eq!(codes(&two()), []);
    assert_eq!(codes(b"PK"), own("", "invalid_zip"));
    assert_eq!(
        codes(&fixture("budget_kr.xlsx")),
        own("xl/workbook.xml", "wrong_main_part")
    );
    let style = r#"<w:style w:type="character" w:styleId="Twice"/>"#;
    let twice = with(two(), STYLES, |xml| {
        xml.replace("</w:styles>", &format!("{style}{style}</w:styles>"))
    });
    assert_eq!(codes(&twice), own(STYLES, "duplicate_style_id"));
    let broken = with(two(), STYLES, |xml| xml.replace("</w:styles>", ""));
    assert_eq!(codes(&broken), own(STYLES, "malformed_xml"));
    let lost = with(two(), "_rels/.rels", |xml| {
        xml.replace("word/document.xml", "word/gone.xml")
    });
    let lost = codes(&lost);
    assert!(
        lost.contains(&own("_rels/.rels", "missing_main_part")[0]),
        "{lost:?}"
    );
    let undeclared = with(two(), DOC, |xml| {
        xml.replace("<w:p>", &format!(r#"<w:p xmlns:r="{REL}" r:id="rId99">"#))
    });
    assert_eq!(codes(&undeclared), own(DOC, "undeclared_rel_ref"));
}

#[test]
fn locked_content_controls_are_kept() {
    let control = |lock: &str, content: &str| {
        format!(
            r#"<w:sdt><w:sdtPr><w:alias w:val="x"/><w:lock w:val="{lock}"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
        )
    };
    let run = "<w:r><w:t>one</w:t></w:r>";
    let para = format!("<w:p>{run}</w:p>");
    let new = Some("<w:t>new</w:t>");
    let change = raw(DOC, "(//w:t)[1]", RawAction::Replace, new);
    let insert = raw(
        DOC,
        "(//w:sdtContent)[1]",
        RawAction::Append,
        Some("<w:p/>"),
    );
    let unlock = DocEdit::RawSet(RawSet {
        attr_name: Some("w:val".into()),
        attr_value: Some("unlocked".into()),
        ..RawSet::new(DOC, "//w:lock", RawAction::SetAttr)
    });
    let remove = |xpath: &str| raw(DOC, xpath, RawAction::Remove, None);
    for lock in ["sdtLocked", "contentLocked", "sdtContentLocked"] {
        // block and inline
        for body in [
            control(lock, &para),
            format!("<w:p>{}</w:p>", control(lock, run)),
        ] {
            let bytes = with(two(), DOC, |xml| xml.replacen(&para, &body, 1));
            let is_free = |edit: &DocEdit| match apply(&bytes, std::slice::from_ref(edit)) {
                Ok(_) => true,
                Err(DocxError::InvalidEdit(why)) => {
                    assert!(why.contains("w:lock"), "{why}");
                    false
                }
                Err(e) => panic!("{e}"),
            };
            assert_eq!(is_free(&change), lock == "sdtLocked", "{lock}");
            assert_eq!(is_free(&insert), lock == "sdtLocked", "{lock}");
            for edit in [
                unlock.clone(),
                remove("//w:sdt"),
                remove("//w:sdtContent"),
                remove("//w:lock"),
                remove("/w:document/w:body"),
                raw(DOC, "//w:sdt", RawAction::Replace, Some(&para)),
            ] {
                assert!(!is_free(&edit), "{lock}: {edit:?}");
            }
            // what is beside it is free
            assert!(is_free(&raw(DOC, "(//w:t)[2]", RawAction::Replace, new)));
            assert!(is_free(&raw(
                DOC,
                "//w:sdt",
                RawAction::InsertAfter,
                Some("<w:bookmarkEnd w:id=\"9\"/>")
            )));
        }
    }
    // the value may be spelled with character references
    let bytes = with(two(), DOC, |xml| {
        xml.replacen(&para, &control("sdtContentLock&#101;d", &para), 1)
    });
    for edit in [remove("//w:sdt"), change.clone()] {
        let e = apply(&bytes, &[edit]).unwrap_err().to_string();
        assert!(e.contains("w:lock"), "{e}");
    }
    // a lock counts for its own control only
    let nested = control("unlocked", &control("sdtContentLocked", &para));
    let bytes = with(two(), DOC, |xml| {
        xml.replacen(&para, &format!("{nested}{}", control("unlocked", &para)), 1)
    });
    apply(&bytes, &[remove("(//w:sdt)[3]")]).unwrap();
    apply(
        &bytes,
        &[raw(
            DOC,
            "(//w:sdtContent)[1]",
            RawAction::Append,
            Some("<w:p/>"),
        )],
    )
    .unwrap();
    assert!(apply(&bytes, &[remove("(//w:sdt)[1]")]).is_err());
    assert!(apply(&bytes, &[change]).is_err());
}

#[test]
fn the_outcome_lists_the_added_parts() {
    let run = |edits: &[DocEdit]| {
        open(two())
            .apply_edits_bytes(edits, &EditOptions::default())
            .unwrap()
            .1
    };
    let edits = [
        image("word/media/a.png"),
        text("/body/p[1]", "x"),
        image("word/media/b.png"),
    ];
    let outcome = run(&edits);
    let rels = open(two())
        .apply_edits_bytes(&edits, &EditOptions::default())
        .unwrap()
        .0;
    let rels = open(rels).raw_xml(RELS, None, None, None).unwrap().xml;
    let paths: Vec<_> = outcome
        .added_parts
        .iter()
        .map(|a| a.part_path.as_str())
        .collect();
    assert_eq!(paths, ["word/media/a.png", "word/media/b.png"]);
    for a in &outcome.added_parts {
        assert_eq!(a.parent_part, DOC);
        assert!(rels.contains(&format!(r#"Id="{}""#, a.rel_id)), "{rels}");
    }
    let unlink = format!(
        "//rel:Relationship[@Id='{}']",
        outcome.added_parts[0].rel_id
    );
    let last = [&edits[..], &[raw(RELS, &unlink, RawAction::Remove, None)]].concat();
    assert_eq!(run(&last).added_parts, outcome.added_parts[1..]);
    assert_eq!(run(&edits[1..2]).added_parts, []);
}
