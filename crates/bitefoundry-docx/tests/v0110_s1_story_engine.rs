//! Story-relative edits, ownership of package parts, and field boundaries.
use bitefoundry_docx::*;
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use HeaderFooterKind::{Footer, Header};
use HeaderFooterSlot as Slot;
use NoteKind::{Endnote, Footnote};

const DOC: &str = "word/document.xml";
const DOC_RELS: &str = "word/_rels/document.xml.rels";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";
const H1: &str = "word/header1.xml";
const H2: &str = "word/header2.xml";
const F1: &str = "word/footer1.xml";
const FT: &str = "word/footnotes.xml";
const EN: &str = "word/endnotes.xml";
const SETTINGS: &str = "word/settings.xml";
const HDR: &str = r#"<w:headerReference w:type="default" r:id="h"/>"#;
const FTR: &str = r#"<w:footerReference w:type="default" r:id="f"/>"#;
const BOM: &str = "\u{feff}";

/// A package whose body is `body`, whose main part has the relationships `rels`, and which
/// carries the `extra` parts as written.
fn package(body: &str, rels: &str, extra: &[(&str, &str)]) -> Vec<u8> {
    let settings = r#"<Override PartName="/word/settings.xml" ContentType="{CT}.settings+xml"/>"#;
    let settings = match extra.iter().any(|(name, _)| *name == "word/settings.xml") {
        true => settings.replace("{CT}", CT),
        false => String::new(),
    };
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>{settings}</Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = rels_part(rels);
    let main = main(body);
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        (DOC_RELS, rels.as_bytes()),
        (DOC, main.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(n, x)| (*n, x.as_bytes())));
    let package = OpcPackage::create(&parts).unwrap();
    package
        .save_patched_to_bytes(&PackagePatch::default())
        .unwrap()
}

fn main(body: &str) -> String {
    if body.is_empty() {
        format!("{HEAD}<w:document {NS}><w:body/></w:document>")
    } else {
        format!("{HEAD}<w:document {NS}><w:body>{body}</w:body></w:document>")
    }
}

fn rels_part(rels: &str) -> String {
    format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#)
}

fn rel(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

/// A paragraph holding one inline picture whose blip embeds `rel_id`.
fn picture(rel_id: &str) -> String {
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:extent cx="10" cy="10"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="{DML}/main"><a:graphicData uri="{DML}/picture"><pic:pic xmlns:pic="{DML}/picture"><pic:blipFill><a:blip r:embed="{rel_id}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    )
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(bytes: &[u8], name: &str) -> Option<String> {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package
        .has_part(name)
        .then(|| String::from_utf8(package.read_part(name).unwrap()).unwrap())
}

fn run(text: &str) -> Vec<StyledRunInput> {
    vec![StyledRunInput {
        text: text.to_string(),
        ..StyledRunInput::default()
    }]
}

fn set(path: &str, text: &str) -> DocEdit {
    DocEdit::SetParagraph {
        path: path.to_string(),
        runs: run(text),
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    }
}

fn delete(path: &str) -> DocEdit {
    DocEdit::DeleteParagraph {
        path: path.to_string(),
    }
}

fn image() -> DocEdit {
    let mut image_bytes = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
    image_bytes.extend([0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0]);
    DocEdit::InsertImage {
        after_path: None,
        image_bytes,
        extension: "png".into(),
        width_emu: None,
        height_emu: None,
        alt_name: None,
    }
}
fn insert(text: &str) -> DocEdit {
    DocEdit::InsertParagraphAfter {
        after_path: None,
        runs: run(text),
        heading_level: None,
        align: None,
        style_id: None,
        list: None,
    }
}
fn story(
    section_index: Option<usize>,
    kind: HeaderFooterKind,
    slot: Slot,
    edits: Vec<DocEdit>,
) -> DocEdit {
    DocEdit::EditHeaderFooter {
        section_index,
        kind,
        slot,
        edits,
    }
}
fn header(edits: Vec<DocEdit>) -> DocEdit {
    story(None, Header, Slot::Default, edits)
}
fn note(kind: NoteKind, id: i32, edits: Vec<DocEdit>) -> DocEdit {
    DocEdit::EditNoteStory { kind, id, edits }
}
fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> Vec<u8> {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    open(bytes.clone());
    bytes
}
fn fail(doc: &DocxDocument, edit: DocEdit) -> DocxError {
    doc.apply_edits_bytes(&[edit], &EditOptions::default())
        .unwrap_err()
}
fn sect(refs: &str) -> String {
    format!("<w:sectPr>{refs}</w:sectPr>")
}
fn first(refs: &str) -> String {
    format!("<w:p><w:pPr>{}</w:pPr></w:p>", sect(refs))
}
fn hrel() -> String {
    rel("h", "header", "header1.xml")
}
fn hdr(text: &str) -> String {
    format!("<w:hdr {NS}>{}</w:hdr>", para(text))
}
fn notes(inner: &str) -> String {
    format!(r#"{BOM}{HEAD}<w:footnotes {NS} xmlns:x="urn:a&amp;b">{inner}</w:footnotes>"#)
}
fn foot(id: i32, inner: &str) -> String {
    format!(r#"<w:footnote w:id="{id}">{inner}</w:footnote>"#)
}
fn with_notes(xml: &str) -> DocxDocument {
    open(package(
        "<w:p/>",
        &rel("n", "footnotes", "footnotes.xml"),
        &[(FT, xml)],
    ))
}

#[test]
fn flat_story_paths_are_canonical_and_body_get_stays_body_only() {
    let doc = DocxDocument::create_blank().unwrap();
    for (prefix, root) in [
        ("/hdr", StoryRoot::Header),
        ("/ftr", StoryRoot::Footer),
        ("/footnote", StoryRoot::Footnote),
        ("/endnote", StoryRoot::Endnote),
    ] {
        assert_eq!(
            DocTarget::parse(prefix).unwrap(),
            DocTarget::Story {
                root,
                target: StoryTarget::Root
            }
        );
        for tail in [
            "",
            "/p[1]",
            "/tbl[2]",
            "/tbl[1]/tr[3]/tc[2]",
            "/tbl[1]/tr[1]/tc[2]/tbl[3]/tr[1]/tc[1]/p[4]",
        ] {
            let path = format!("{prefix}{tail}");
            let target = DocTarget::parse(&format!("  {path}  ")).unwrap();
            assert_eq!(target.to_string(), path);
            assert!(matches!(
                doc.get(&target),
                Err(DocxError::TargetNotFound(_))
            ));
        }
    }
    for bad in [
        "/hdr/",
        "/hdr/body",
        "/hdrx",
        "/hdr/p[0]",
        "/ftr/tbl[1]/tr[0]/tc[1]",
        "/body/hdr",
        "/footnote/endnote",
    ] {
        assert!(matches!(
            DocTarget::parse(bad),
            Err(DocxError::InvalidPath(_))
        ));
    }
    assert_eq!(
        DocTarget::parse("/body/p[01]").unwrap(),
        DocTarget::Paragraph(1)
    );
}

#[test]
fn header_table_and_cell_paths_survive_edits_and_root_restoration() {
    let doc = DocxDocument::create_blank().unwrap();
    let edits = [
        header(vec![
            set("/hdr/p[1]", "letterhead"),
            DocEdit::InsertTable {
                after_path: Some("/hdr/p[1]".into()),
                rows: 1,
                cols: 1,
            },
            DocEdit::TableAddRow {
                table_path: "/hdr/tbl[1]".into(),
                at_row: None,
                cells: vec!["two".into()],
            },
            DocEdit::TableStyleCell {
                cell_path: "/hdr/tbl[1]/tr[1]/tc[1]".into(),
                shading: PropChange::Set("AABBCC".into()),
                v_align: PropChange::Keep,
                borders: None,
                margins: None,
                text_direction: None,
                no_wrap: None,
            },
            set("/hdr/tbl[1]/tr[1]/tc[1]/p[1]", "one"),
        ]),
        insert("main"),
    ];
    let (bytes, outcome) = doc
        .apply_edits_bytes(&edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, 2);
    assert_eq!(outcome.created_paths, ["/hdr/tbl[1]", "/body/p[1]"]);
    let xml = part(&bytes, H1).unwrap();
    for value in ["letterhead", "AABBCC", "one", "two"] {
        assert!(xml.contains(value), "{xml}");
    }
    assert!(part(&bytes, DOC).unwrap().contains("main"));
    let saved = open(bytes);
    assert_eq!(saved.sections()[0].header_refs[0].blocks.len(), 2);
    for op in [
        set("/body/p[1]", "bad"),
        DocEdit::DeleteTable {
            path: "/body/tbl[1]".into(),
        },
    ] {
        assert!(matches!(
            fail(&saved, header(vec![op])),
            DocxError::TargetNotFound(_)
        ));
    }
    for op in [header(vec![]), DocEdit::AcceptAllRevisions, insert("bad\0")] {
        assert!(matches!(
            fail(&saved, header(vec![op])),
            DocxError::InvalidEdit(_)
        ));
    }
}

#[test]
fn clone_uses_part_identity_for_inactive_slots_and_preserves_bom_and_rels() {
    for id in ["h", "alias"] {
        let body = sect(&format!(
            r#"{HDR}<w:headerReference w:type="first" r:id="{id}"/>"#
        ));
        let rels = hrel() + &rel("alias", "header", "./header1.xml");
        let old = format!("{BOM}{}", hdr("old"));
        let links = rels_part(&rel("photo", "image", "media/logo.png"));
        let doc = open(package(
            &body,
            &rels,
            &[
                (H1, &old),
                ("word/_rels/header1.xml.rels", &links),
                ("word/media/logo.png", "logo"),
            ],
        ));
        let bytes = apply(&doc, &[header(vec![set("/hdr/p[1]", "changed")])]);
        assert_eq!(part(&bytes, H1).unwrap(), old);
        let copy = part(&bytes, H2).unwrap();
        assert!(copy.starts_with(BOM) && copy.contains("changed"));
        assert_eq!(part(&bytes, "word/_rels/header2.xml.rels").unwrap(), links);
        let reopened = open(bytes);
        let refs = &reopened.sections()[0].header_refs;
        assert!(refs
            .iter()
            .any(|r| r.slot == Slot::Default && r.part_path == H2));
        assert!(refs
            .iter()
            .any(|r| r.slot == Slot::First && r.part_path == H1));
    }
}

#[test]
fn section_edits_pin_the_next_section_and_none_selects_the_last() {
    let body = first(HDR) + &sect("");
    let old = hdr("old");
    let doc = open(package(&body, &hrel(), &[(H1, &old)]));
    for i in [Some(0), None] {
        let bytes = apply(
            &doc,
            &[story(
                i,
                Header,
                Slot::Default,
                vec![set("/hdr/p[1]", "new")],
            )],
        );
        assert_eq!(part(&bytes, H1).unwrap(), old);
        let saved = open(bytes);
        let changed = i.unwrap_or(1);
        assert_eq!(saved.sections()[changed].header_refs[0].part_path, H2);
        assert_eq!(saved.sections()[1 - changed].header_refs[0].part_path, H1);
    }
    let doc = open(package(&(first("") + &sect("")), "", &[]));
    let bytes = apply(
        &doc,
        &[story(
            Some(0),
            Header,
            Slot::Default,
            vec![set("/hdr/p[1]", "new")],
        )],
    );
    assert!(part(&bytes, H2).unwrap().contains("<w:p/>"));
    assert_eq!(open(bytes).sections()[1].header_refs[0].part_path, H2);
}

#[test]
fn first_and_even_activation_preserve_unrelated_defaults() {
    let body = first(&format!("{HDR}{FTR}")) + &sect(&HDR.replace("id=\"h\"", "id=\"b\""));
    let rels = hrel()
        + &rel("b", "header", "header2.xml")
        + &rel("f", "footer", "footer1.xml")
        + &rel("s", "settings", "settings.xml");
    let doc = open(package(
        &body,
        &rels,
        &[
            (H1, &hdr("A")),
            (H2, &hdr("B")),
            (F1, &format!("<w:ftr {NS}><w:p/></w:ftr>")),
            (SETTINGS, &format!("{HEAD}<w:settings {NS}/>")),
        ],
    ));
    let bytes = apply(
        &doc,
        &[
            story(
                Some(0),
                Header,
                Slot::First,
                vec![set("/hdr/p[1]", "first")],
            ),
            story(Some(0), Header, Slot::Even, vec![set("/hdr/p[1]", "even")]),
        ],
    );
    assert!(part(&bytes, SETTINGS)
        .unwrap()
        .contains("<w:evenAndOddHeaders/>"));
    // H3 is the First slot, H4 the next section's blank First, H5 the Even slot.
    // The next section uses H2 on even pages with no extra blank part.
    assert!(part(&bytes, "word/header6.xml").is_none());
    let result = open(bytes);
    let sections = result.sections();
    assert!(sections[0].different_first_page);
    for slot in [Slot::First, Slot::Even] {
        assert!(sections[0]
            .footer_refs
            .iter()
            .any(|r| r.slot == slot && r.part_path == F1));
    }
    assert!(sections[1]
        .header_refs
        .iter()
        .any(|r| r.slot == Slot::Even && r.part_path == H2));
    assert!(sections[1]
        .footer_refs
        .iter()
        .any(|r| r.slot == Slot::Even && r.part_path == F1));
}

#[test]
fn empty_edits_do_not_create_or_touch_any_parts() {
    let doc = open(package("<w:p/>", "", &[]));
    let bytes = apply(
        &doc,
        &[
            story(None, Header, Slot::Even, vec![]),
            note(Footnote, 8, vec![]),
        ],
    );
    assert_eq!(bytes, doc.source_bytes());
}

#[test]
fn self_closing_containers_expand_and_incorrect_roots_fail() {
    let rels = hrel() + &rel("f", "footer", "footer1.xml") + &rel("n", "endnotes", "endnotes.xml");
    let en = format!(r#"{BOM}<w:endnotes {NS}><w:endnote w:id="1"/></w:endnotes>"#);
    let body = sect(&format!("{HDR}{FTR}"));
    let doc = open(package(
        &body,
        &rels,
        &[
            (H1, &format!("<w:hdr {NS}/>")),
            (F1, &format!("<w:ftr {NS}/>")),
            (EN, &en),
        ],
    ));
    let bytes = apply(
        &doc,
        &[
            header(vec![insert("H")]),
            story(None, Footer, Slot::Default, vec![insert("F")]),
            note(Endnote, 1, vec![insert("E")]),
        ],
    );
    for (part_name, tail) in [
        (H1, "</w:p></w:hdr>"),
        (F1, "</w:p></w:ftr>"),
        (EN, "</w:p></w:endnote>"),
    ] {
        assert!(part(&bytes, part_name).unwrap().contains(tail));
    }
    let empty = open(package("", "", &[]));
    let bytes = apply(&empty, &[insert("body")]);
    assert!(part(&bytes, DOC).unwrap().contains("</w:p></w:body>"));
    let bad = package(&sect(HDR), &hrel(), &[(H1, &format!("<w:ftr {NS}/>"))]);
    assert!(matches!(
        DocxDocument::from_bytes(bad, OpcConfig::default()),
        Err(DocxError::Xml { .. })
    ));
    let alias = r#"<x:hdr xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w="urn:other"/>"#;
    let doc = open(package(&sect(HDR), &hrel(), &[(H1, alias)]));
    assert!(matches!(
        fail(&doc, header(vec![insert("no")])),
        DocxError::Xml { .. }
    ));
}

#[test]
fn bom_note_mark_moves_with_properties_but_without_sibling_text() {
    let props = "<w:rPr><w:b/></w:rPr>";
    let marked = format!("<w:p><w:r>{props}<w:footnoteRef/><w:t>removed</w:t></w:r></w:p>");
    let tail = "<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>stay</w:t></w:r></w:p>";
    let xml =
        notes(&(foot(1, &(marked.clone() + tail)) + &foot(2, &marked) + &foot(3, &para("custom"))));
    let doc = with_notes(&xml);
    assert_eq!(doc.notes()[0].text, "removed\nstay");
    let edits: Vec<_> = (1..=3)
        .map(|id| note(Footnote, id, vec![delete("/footnote/p[1]")]))
        .collect();
    let bytes = apply(&doc, &edits);
    let mark = format!("<w:r>{props}<w:footnoteRef/></w:r>");
    let expected = foot(1, &tail.replace("</w:pPr>", &format!("</w:pPr>{mark}")))
        + &foot(2, &format!("<w:p>{mark}</w:p>"))
        + &foot(3, "<w:p/>");
    assert_eq!(part(&bytes, FT).unwrap(), notes(&expected));
    let saved = open(bytes);
    assert_eq!(saved.notes()[0].text, "stay");
    let bytes = apply(
        &saved,
        &[
            DocEdit::EditNote {
                kind: Footnote,
                id: 1,
                text: "plain".into(),
            },
            note(Footnote, 1, vec![set("/footnote/p[1]", "rich")]),
        ],
    );
    assert_eq!(part(&bytes, FT).unwrap().matches(BOM).count(), 1);
    assert_eq!(open(bytes).notes()[0].text, "rich");
}

#[test]
fn endnote_mark_and_special_notes() {
    let mark = "<w:r><w:endnoteRef/></w:r>";
    let xml = format!(
        r#"{BOM}<w:endnotes {NS}><w:endnote w:id="0" w:type="separator"><w:p/></w:endnote><w:endnote w:id="7"><w:p>{mark}</w:p><w:p/></w:endnote></w:endnotes>"#
    );
    let doc = open(package(
        "<w:p/>",
        &rel("n", "endnotes", "endnotes.xml"),
        &[(EN, &xml)],
    ));
    let bytes = apply(&doc, &[note(Endnote, 7, vec![delete("/endnote/p[1]")])]);
    assert_eq!(
        part(&bytes, EN).unwrap(),
        xml.replace("</w:p><w:p/>", "</w:p>")
    );
    for id in [0, 9] {
        assert!(matches!(
            fail(&doc, note(Endnote, id, vec![insert("bad")])),
            DocxError::TargetNotFound(_)
        ));
    }
}

#[test]
fn whole_note_part_controls_media_gc_and_drawing_ids() {
    let xml = notes(
        &(foot(1, &picture("rId1")) + &foot(2, &picture("rId1").replace("id=\"1\"", "id=\"70\""))),
    );
    let rels = rels_part(&rel("rId1", "image", "media/logo.png"));
    let media = "word/media/logo.png";
    let links = "word/_rels/footnotes.xml.rels";
    let doc = open(package(
        "<w:p/>",
        &rel("n", "footnotes", "footnotes.xml"),
        &[(FT, &xml), (media, "logo"), (links, &rels)],
    ));
    let remove = || DocEdit::DeleteImage {
        path: "/footnote/p[1]".into(),
        drawing_index: 0,
    };
    let bytes = apply(&doc, &[note(Footnote, 1, vec![remove(), image()]), image()]);
    assert_eq!(part(&bytes, media).unwrap(), "logo");
    assert!(part(&bytes, links).unwrap().contains("logo.png"));
    assert!(part(&bytes, FT).unwrap().contains(r#"<wp:docPr id="71""#));
    assert!(part(&bytes, DOC).unwrap().contains(r#"<wp:docPr id="72""#));
    let bytes = apply(&open(bytes), &[note(Footnote, 2, vec![remove()])]);
    assert!(part(&bytes, media).is_none());
    assert!(!part(&bytes, links).unwrap().contains("logo.png"));
}

#[test]
fn text_only_story_does_not_reset_main_drawing_ids() {
    let doc = open(package(
        &(picture("pic") + &sect(HDR)),
        &(hrel() + &rel("pic", "image", "media/logo.png")),
        &[(H1, &hdr("old")), ("word/media/logo.png", "logo")],
    ));
    let bytes = apply(&doc, &[header(vec![set("/hdr/p[1]", "new")]), image()]);
    assert!(part(&bytes, DOC).unwrap().contains(r#"<wp:docPr id="2""#));
}

#[test]
fn active_story_relationships_and_main_styles_and_numbering() {
    let name = "word/sub/header1.xml";
    let doc = open(package(
        &sect(HDR),
        &rel("h", "header", "sub/header1.xml"),
        &[(name, &hdr("old"))],
    ));
    let mut link = insert("link");
    if let DocEdit::InsertParagraphAfter { runs, .. } = &mut link {
        runs[0].hyperlink = Some("https://example.org/".into());
    }
    let list = |path: &str| DocEdit::SetParagraphList {
        path: path.into(),
        list: Some(ListSpec::default()),
    };
    let bytes = apply(
        &doc,
        &[
            header(vec![
                image(),
                link,
                DocEdit::SetParagraphStyle {
                    path: "/hdr/p[1]".into(),
                    style_id: "Quote".into(),
                },
                list("/hdr/p[1]"),
            ]),
            header(vec![list("/hdr/p[3]")]),
        ],
    );
    let local = part(&bytes, "word/sub/_rels/header1.xml.rels").unwrap();
    let main = part(&bytes, DOC_RELS).unwrap();
    assert!(
        local.contains(r#"Target="/word/media/image1.png""#)
            && local.contains("https://example.org/")
    );
    assert!(!local.contains("/styles") && !local.contains("/numbering"));
    assert!(
        main.contains("/styles")
            && main.contains("/numbering")
            && !main.contains("/image")
            && !main.contains("/hyperlink")
    );
    assert_eq!(
        part(&bytes, "word/numbering.xml")
            .unwrap()
            .matches("<w:num ")
            .count(),
        2
    );
    assert!(part(&bytes, name).unwrap().contains("Quote"));
}

#[test]
fn locked_bound_or_placeholder_block_controls_guard_story_edits() {
    for pr in [
        r#"<w:lock w:val="contentLocked"/>"#,
        "<w:dataBinding/>",
        "<w:showingPlcHdr/>",
    ] {
        let sdt =
            format!("<w:sdt><w:sdtPr>{pr}</w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>");
        let doc = open(package(
            &sect(HDR),
            &(hrel() + &rel("n", "footnotes", "footnotes.xml")),
            &[
                (H1, &format!("<w:hdr {NS}>{sdt}</w:hdr>")),
                (FT, &notes(&foot(1, &sdt))),
            ],
        ));
        for (prefix, op) in [
            ("/hdr", header(vec![set("/hdr/p[1]", "x")])),
            (
                "/footnote",
                note(Footnote, 1, vec![delete("/footnote/p[1]")]),
            ),
        ] {
            let err = fail(&doc, op);
            assert!(
                matches!(&err,DocxError::InvalidEdit(message) if message.contains(&format!("{prefix}/sdt[1]"))),
                "{err}"
            );
        }
    }
}

#[test]
fn field_error_in_second_note_reports_the_original_byte_offset() {
    let field = r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>42</w:t></w:r></w:fldSimple>"#;
    let xml = notes(&(foot(1, &para("\u{d55c}")) + &foot(2, &format!("<w:p>{field}</w:p>"))));
    let doc = with_notes(&xml);
    let err = fail(&doc, note(Footnote, 2, vec![set("/footnote/p[1]", "43")]));
    assert!(
        matches!(&err,DocxError::TokenCrossesBoundary{path,boundary,byte_offset,..} if path=="/footnote/p[1]" && boundary=="<w:fldSimple>" && *byte_offset==xml.find(field).unwrap()),
        "{err}"
    );
}

#[test]
fn tracked_protection_requires_exclusive_active_stories_and_tracked_children() {
    let settings = format!(
        r#"<w:settings {NS}><w:documentProtection w:edit="trackedChanges" w:enforcement="1"/></w:settings>"#
    );
    let protected = |body: &str| {
        open(package(
            body,
            &(hrel()
                + &rel("s", "settings", "settings.xml")
                + &rel("n", "footnotes", "footnotes.xml")),
            &[
                (H1, &hdr("A")),
                (SETTINGS, &settings),
                (
                    FT,
                    &notes(
                        &(foot(1, &para("B"))
                            + &foot(2, r#"<w:p><w:bookmarkStart w:id="83" w:name="x"/></w:p>"#)),
                    ),
                ),
            ],
        ))
    };
    let doc = protected(&sect(HDR));
    let bytes = apply(
        &doc,
        &[
            header(vec![set("/hdr/p[1]", "X")]),
            note(Footnote, 1, vec![insert("Y")]),
        ],
    );
    assert!(part(&bytes, H1).unwrap().contains("<w:ins "));
    assert!(part(&bytes, FT).unwrap().contains(r#"w:id="84""#));
    assert_eq!(part(&bytes, DOC), part(doc.source_bytes(), DOC));
    for op in [
        header(vec![image()]),
        note(Footnote, 1, vec![image()]),
        story(None, Header, Slot::Even, vec![insert("bad")]),
    ] {
        assert!(matches!(
            fail(&doc, op),
            DocxError::ProtectedDocument { .. }
        ));
    }
    for body in [
        first(HDR) + &sect(""),
        sect(&format!(
            r#"{HDR}<w:headerReference w:type="first" r:id="h"/>"#
        )),
        sect(""),
    ] {
        assert!(matches!(
            fail(&protected(&body), header(vec![insert("bad")])),
            DocxError::ProtectedDocument { .. }
        ));
    }
    let inactive = protected(&sect(&HDR.replace("default", "first")));
    assert!(matches!(
        fail(
            &inactive,
            story(None, Header, Slot::First, vec![insert("bad")])
        ),
        DocxError::ProtectedDocument { .. }
    ));
}

#[test]
fn watermark_cloning_preserves_header_bom_and_pending_relationships() {
    let body = first(HDR) + &sect("");
    let old = format!("{BOM}{}", hdr("original"));
    let links = rels_part(&rel("photo", "image", "media/logo.png"));
    let doc = open(package(
        &body,
        &hrel(),
        &[
            (H1, &old),
            ("word/_rels/header1.xml.rels", &links),
            ("word/media/logo.png", "logo"),
        ],
    ));
    let bytes = apply(
        &doc,
        &[DocEdit::SetWatermark {
            section_index: Some(0),
            action: WatermarkAction::Set(WatermarkSpec {
                text: "STAMP".into(),
                ..WatermarkSpec::default()
            }),
        }],
    );
    assert_eq!(part(&bytes, H1).unwrap(), old);
    let copy = part(&bytes, H2).unwrap();
    assert!(copy.starts_with(BOM) && copy.contains("STAMP"));
    assert_eq!(part(&bytes, "word/_rels/header2.xml.rels").unwrap(), links);
}

const BEGIN: &str = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
const END: &str = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
fn add_note(path: &str, at: usize) -> DocEdit {
    DocEdit::AddNote {
        kind: Footnote,
        path: path.into(),
        at_char: Some(at),
        text: "ref".into(),
    }
}
fn comment(start: usize, end: usize) -> DocEdit {
    DocEdit::AddComment {
        start_path: "/body/p[1]".into(),
        start_char: Some(start),
        end_path: None,
        end_char: Some(end),
        text: "comment".into(),
    }
}

#[test]
fn both_character_splicers_normalize_at_fields_and_reject_interior_cuts() {
    let result = "<w:r><w:t>AB</w:t></w:r>";
    for (field, boundary) in [
        (
            format!(r#"<w:fldSimple w:instr="PAGE">{result}</w:fldSimple>"#),
            "<w:fldSimple>",
        ),
        (
            format!(
                r#"{BEGIN}<w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}{END}"#
            ),
            "<w:fldChar>",
        ),
        (
            format!(r#"{BEGIN}<w:fldSimple w:instr="PAGE">{result}</w:fldSimple>{END}"#),
            "<w:fldChar>",
        ),
    ] {
        let body = format!("<w:p><w:r><w:t>X</w:t></w:r>{field}<w:r><w:t>Y</w:t></w:r></w:p>");
        let doc = open(package(&body, "", &[]));
        for op in [add_note("/body/p[1]", 2), comment(1, 2), comment(2, 4)] {
            assert!(
                matches!(fail(&doc,op),DocxError::TokenCrossesBoundary{boundary:b,path,..} if boundary==b && path=="/body/p[1]")
            );
        }
        let xml = part(&apply(&doc, &[comment(1, 3)]), DOC).unwrap();
        assert!(
            xml.find("commentRangeStart") < xml.find(&field)
                && xml.find(&field) < xml.find("commentRangeEnd")
        );
        for at in [1, 3] {
            let xml = part(&apply(&doc, &[add_note("/body/p[1]", at)]), DOC).unwrap();
            assert_eq!(
                xml.find("footnoteReference").unwrap() < xml.find(&field).unwrap(),
                at == 1
            );
        }
    }
}

#[test]
fn field_depth_crosses_paragraphs_and_a_shared_text_run_splits_once_per_cut() {
    let body = format!("<w:p>{BEGIN}</w:p><w:p><w:r><w:t>ABC</w:t></w:r>{END}</w:p>");
    let doc = open(package(&body, "", &[]));
    for at in 0..=2 {
        assert!(matches!(
            fail(&doc, add_note("/body/p[2]", at)),
            DocxError::TokenCrossesBoundary { .. }
        ));
    }
    let xml = part(&apply(&doc, &[add_note("/body/p[2]", 3)]), DOC).unwrap();
    assert!(xml.find(END) < xml.find("footnoteReference"));
    let doc = open(package(&para("A B C"), "", &[]));
    let xml = part(&apply(&doc, &[comment(1, 4)]), DOC).unwrap();
    assert_eq!(xml.matches("xml:space=").count(), 3);
    assert!(xml.contains("> B </w:t>"));
}

#[test]
fn formatting_protection_looks_through_the_story_wrapper() {
    let settings = format!(
        r#"<w:settings {NS}><w:documentProtection w:edit="trackedChanges" w:enforcement="1" w:formatting="1"/></w:settings>"#
    );
    let doc = open(package(
        &sect(HDR),
        &(hrel() + &rel("s", "settings", "settings.xml")),
        &[(H1, &hdr("A")), (SETTINGS, &settings)],
    ));
    let mut styled = set("/hdr/p[1]", "bold");
    if let DocEdit::SetParagraph { runs, .. } = &mut styled {
        runs[0].bold = true;
    }
    assert!(matches!(
        fail(&doc, header(vec![insert("x"), styled])),
        DocxError::ProtectedDocument { .. }
    ));
}
#[cfg(feature = "serde")]
mod serde_shape {
    use super::*;
    use serde::de::value::{Error, MapDeserializer, SeqDeserializer};
    use serde::de::{Deserialize, Deserializer, IntoDeserializer, Visitor};

    /// A JSON-like value: `serde_json` is not a dependency of this crate.
    enum Json {
        Str(&'static str),
        Int(i32),
        Array(Vec<Json>),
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
                Json::Int(i) => visitor.visit_i32(i),
                Json::Str(text) => visitor.visit_str(text),
                Json::Array(items) => visitor.visit_seq(SeqDeserializer::new(items.into_iter())),
                Json::Object(fields) => visitor.visit_map(MapDeserializer::new(fields.into_iter())),
            }
        }
        serde::forward_to_deserialize_any! {
            bool i8 i16 i32 i64 i128 u8 u16 u32 u64 u128 f32 f64 char str string bytes byte_buf
            option unit unit_struct newtype_struct seq tuple tuple_struct map struct enum
            identifier ignored_any
        }
    }

    #[test]
    fn nested_story_edits_read_from_their_tagged_serde_shape() {
        use Json::{Array, Int, Object, Str};
        let child = |path| {
            Array(vec![Object(vec![
                ("op", Str("delete_paragraph")),
                ("path", Str(path)),
            ])])
        };
        let hf = Object(vec![
            ("op", Str("edit_header_footer")),
            ("kind", Str("header")),
            ("slot", Str("default")),
            ("edits", child("/hdr/p[1]")),
        ]);
        assert_eq!(
            DocEdit::deserialize(hf).unwrap(),
            header(vec![delete("/hdr/p[1]")])
        );
        let ft = Object(vec![
            ("op", Str("edit_note_story")),
            ("kind", Str("footnote")),
            ("id", Int(7)),
            ("edits", child("/footnote/p[1]")),
        ]);
        assert_eq!(
            DocEdit::deserialize(ft).unwrap(),
            note(Footnote, 7, vec![delete("/footnote/p[1]")])
        );
        let root =
            |name| StoryRoot::deserialize(serde::de::value::StrDeserializer::<Error>::new(name));
        assert_eq!(root("endnote").unwrap(), StoryRoot::Endnote);
        assert!(root("body").is_err());
    }
}

#[test]
fn a_field_sharing_a_run_with_text_is_split_outside_its_delimiters() {
    let body = r#"<w:p><w:r><w:t>X</w:t><w:fldChar w:fldCharType="begin"/><w:fldChar w:fldCharType="separate"/><w:t>AB</w:t><w:fldChar w:fldCharType="end"> </w:fldChar><w:t>Y</w:t></w:r></w:p>"#;
    let doc = open(package(body, "", &[]));
    let bytes = apply(&doc, &[comment(1, 3)]);
    let xml = part(&bytes, DOC).unwrap();
    assert!(xml.contains("</w:fldChar></w:r><w:commentRangeEnd"));
    assert!(xml.contains(r#"/><w:r><w:fldChar w:fldCharType="begin"/>"#));
}
