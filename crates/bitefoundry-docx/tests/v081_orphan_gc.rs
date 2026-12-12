//! v0.8.1 edit-local orphan part reclamation: `DeleteImage` and `SetHeaderFooter` drop the
//! relationship and the part they detached, and nothing else.

use bitefoundry_docx::{
    DocEdit, DocxDocument, EditOptions, HeaderFooterAction, HeaderFooterKind, HeaderFooterSlot,
    StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const DOC_RELS: &str = "word/_rels/document.xml.rels";
const TYPES: &str = "[Content_Types].xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml""#;
const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";

/// A package whose body is `body`, whose main part has the relationships `rels`, and which
/// carries the `extra` parts as written; header and footer parts get their override.
fn package(body: &str, rels: &str, extra: &[(&str, &str)]) -> Vec<u8> {
    let mut overrides = String::new();
    for (name, _) in extra {
        let kind = ["header", "footer"]
            .into_iter()
            .find(|k| name.starts_with(&format!("word/{k}")) && name.ends_with(".xml"));
        if let Some(kind) = kind {
            overrides.push_str(&format!(
                r#"<Override PartName="/{name}" ContentType="{CT}.{kind}+xml"/>"#
            ));
        }
    }
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>{overrides}</Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = rels_part(rels);
    let main = format!("{HEAD}<w:document {NS}><w:body>{body}</w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        (TYPES, types.as_bytes()),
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

fn rels_part(rels: &str) -> String {
    format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#)
}

fn rel(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
}

/// A paragraph holding one inline picture whose blip embeds `rel_id`.
fn picture(rel_id: &str) -> String {
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:extent cx="10" cy="10"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="{DML}/main"><a:graphicData uri="{DML}/picture"><pic:pic xmlns:pic="{DML}/picture"><pic:blipFill><a:blip r:embed="{rel_id}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    )
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn header(inner: &str) -> String {
    format!("{HEAD}<w:hdr {NS}>{inner}</w:hdr>")
}

fn delete_image(path: &str) -> DocEdit {
    DocEdit::DeleteImage {
        path: path.into(),
        drawing_index: 0,
    }
}

fn set_header(section_index: Option<usize>, action: HeaderFooterAction) -> DocEdit {
    DocEdit::SetHeaderFooter {
        section_index,
        kind: HeaderFooterKind::Header,
        slot: HeaderFooterSlot::Default,
        action,
    }
}

fn set_text(text: &str) -> HeaderFooterAction {
    HeaderFooterAction::Set {
        text_runs: vec![StyledRunInput {
            text: text.to_string(),
            ..StyledRunInput::default()
        }],
        align: None,
        page_numbers: None,
    }
}

fn names(bytes: &[u8]) -> Vec<String> {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package.entry_names().to_vec()
}

fn raw(bytes: &[u8], name: &str) -> Option<Vec<u8>> {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package
        .has_part(name)
        .then(|| package.read_part(name).unwrap())
}

fn text(bytes: &[u8], name: &str) -> String {
    String::from_utf8(raw(bytes, name).unwrap_or_else(|| panic!("{name} is missing"))).unwrap()
}

/// Applies `edits` to `source`, checks that the result opens again and that every part outside
/// `touched` is still there with the same bytes, and returns the saved package.
fn apply(source: &[u8], edits: &[DocEdit], touched: &[&str]) -> Vec<u8> {
    let doc = DocxDocument::from_bytes(source.to_vec(), OpcConfig::default()).unwrap();
    let (saved, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    DocxDocument::from_bytes(saved.clone(), OpcConfig::default()).unwrap();
    for name in names(source) {
        if !touched.contains(&name.as_str()) {
            assert_eq!(raw(&saved, &name), raw(source, &name), "{name} changed");
        }
    }
    saved
}

// ---- DeleteImage ----

#[test]
fn deleting_the_only_use_of_an_image_drops_its_relationship_and_its_part() {
    let body = format!("{}{}", picture("rId5"), para("kept"));
    let rels = format!(
        "{}{}",
        rel("rId5", "image", "media/image1.png"),
        rel("rId6", "image", "media/image2.png")
    );
    let extra = [
        ("word/media/image1.png", "one"),
        ("word/media/image2.png", "two"),
    ];
    let source = package(&body, &rels, &extra);
    let touched = [DOC, DOC_RELS, "word/media/image1.png"];
    let saved = apply(&source, &[delete_image("/body/p[1]")], &touched);

    assert_eq!(raw(&saved, "word/media/image1.png"), None);
    // every other byte of the relationships part is kept, and so is the png default
    let kept = rels_part(&rel("rId6", "image", "media/image2.png"));
    assert_eq!(text(&saved, DOC_RELS), kept);
    assert!(!text(&saved, DOC).contains("rId5"));
}

#[test]
fn an_id_another_paragraph_still_uses_keeps_its_relationship_and_part() {
    let rels = rel("rId5", "image", "media/image1.png");
    let extra = [("word/media/image1.png", "one")];
    let fallback = r#"<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><w:skipped/></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:imagedata r:id="rId5"/></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>"#;
    for other in [picture("rId5"), fallback.to_string()] {
        let source = package(&format!("{}{other}", picture("rId5")), &rels, &extra);
        let saved = apply(&source, &[delete_image("/body/p[1]")], &[DOC]);
        assert!(text(&saved, DOC).contains(&other));
        assert_eq!(text(&saved, DOC).matches("rId5").count(), 1);
    }
}

#[test]
fn an_id_is_matched_whole_never_as_a_prefix() {
    let body = format!("{}{}", picture("rId1"), picture("rId10"));
    let rels = format!(
        "{}{}",
        rel("rId1", "image", "media/image1.png"),
        rel("rId10", "image", "media/image10.png")
    );
    let extra = [
        ("word/media/image1.png", "one"),
        ("word/media/image10.png", "ten"),
    ];
    let source = package(&body, &rels, &extra);

    let touched = [DOC, DOC_RELS, "word/media/image1.png"];
    let saved = apply(&source, &[delete_image("/body/p[1]")], &touched);
    assert_eq!(raw(&saved, "word/media/image1.png"), None);
    let kept = rels_part(&rel("rId10", "image", "media/image10.png"));
    assert_eq!(text(&saved, DOC_RELS), kept);

    let touched = [DOC, DOC_RELS, "word/media/image10.png"];
    let saved = apply(&source, &[delete_image("/body/p[2]")], &touched);
    assert_eq!(raw(&saved, "word/media/image10.png"), None);
    let kept = rels_part(&rel("rId1", "image", "media/image1.png"));
    assert_eq!(text(&saved, DOC_RELS), kept);
}

#[test]
fn a_part_two_ids_point_to_outlives_the_one_that_was_detached() {
    let body = format!("{}{}", picture("rId5"), picture("rId6"));
    // the second spelling resolves to the same part, in another case
    let rels = format!(
        "{}{}",
        rel("rId5", "image", "media/shared.png"),
        rel("rId6", "image", "/word/media/SHARED.png")
    );
    let source = package(&body, &rels, &[("word/media/shared.png", "shared")]);
    let saved = apply(&source, &[delete_image("/body/p[1]")], &[DOC, DOC_RELS]);

    let kept = rels_part(&rel("rId6", "image", "/word/media/SHARED.png"));
    assert_eq!(text(&saved, DOC_RELS), kept);

    // once the second id goes too, so does the part
    let both = [delete_image("/body/p[1]"), delete_image("/body/p[2]")];
    let touched = [DOC, DOC_RELS, "word/media/shared.png"];
    let saved = apply(&source, &both, &touched);
    assert_eq!(raw(&saved, "word/media/shared.png"), None);
    assert_eq!(text(&saved, DOC_RELS), rels_part(""));
}

// ---- SetHeaderFooter ----

const HDR_RELS: &str = "word/_rels/header1.xml.rels";

/// One section showing `word/header1.xml`, which holds a picture of its own and the logo the body
/// shows too.
fn header_with_media() -> Vec<u8> {
    let body = format!(
        r#"{}<w:sectPr><w:headerReference w:type="default" r:id="rId5"/><w:footerReference w:type="default" r:id="rId7"/></w:sectPr>"#,
        picture("rId6")
    );
    let rels = format!(
        "{}{}{}",
        rel("rId5", "header", "header1.xml"),
        rel("rId6", "image", "media/shared_logo.png"),
        rel("rId7", "footer", "footer1.xml")
    );
    let story = header(&format!("{}{}", picture("rId1"), picture("rId2")));
    let story_rels = rels_part(&format!(
        "{}{}",
        rel("rId1", "image", "media/hdr_only.png"),
        rel("rId2", "image", "media/shared_logo.png")
    ));
    let footer = format!("{HEAD}<w:ftr {NS}>{}</w:ftr>", para("foot"));
    let extra = [
        ("word/header1.xml", story.as_str()),
        (HDR_RELS, story_rels.as_str()),
        ("word/footer1.xml", footer.as_str()),
        ("word/media/hdr_only.png", "header only"),
        ("word/media/shared_logo.png", "logo"),
    ];
    package(&body, &rels, &extra)
}

#[test]
fn replacing_clearing_or_inheriting_a_header_drops_the_part_it_detached() {
    let source = header_with_media();
    let gone = ["word/header1.xml", HDR_RELS, "word/media/hdr_only.png"];
    let touched = [&[DOC, DOC_RELS, TYPES][..], &gone[..]].concat();
    let actions = [
        set_text("new"),
        HeaderFooterAction::Clear,
        HeaderFooterAction::Inherit,
    ];
    for action in actions {
        let replaced = matches!(action, HeaderFooterAction::Set { .. });
        let saved = apply(&source, &[set_header(None, action)], &touched);
        for name in gone {
            assert_eq!(raw(&saved, name), None, "{name}");
        }
        let types = text(&saved, TYPES);
        assert!(!types.contains("/word/header1.xml"), "{types}");
        assert!(types.contains(r#"<Default Extension="png" ContentType="image/png"/>"#));
        assert!(types.contains("/word/footer1.xml"), "{types}");
        let rels = text(&saved, DOC_RELS);
        assert!(!rels.contains(r#"Id="rId5""#) || replaced, "{rels}");
        assert!(!rels.contains(r#"Target="header1.xml""#), "{rels}");
        assert!(rels.contains(&rel("rId6", "image", "media/shared_logo.png")));
        assert!(rels.contains(&rel("rId7", "footer", "footer1.xml")));
        // a replacement is a new part with its own override
        assert_eq!(raw(&saved, "word/header2.xml").is_some(), replaced);
        assert_eq!(types.contains("/word/header2.xml"), replaced);
        let doc = DocxDocument::from_bytes(saved, OpcConfig::default()).unwrap();
        assert_eq!(doc.sections()[0].header_refs.len(), usize::from(replaced));
        assert_eq!(doc.sections()[0].footer_refs.len(), 1);
    }
}

#[test]
fn a_header_replaced_twice_in_one_batch_leaves_only_the_last_part() {
    let source = header_with_media();
    let edits = [
        set_header(None, set_text("first")),
        set_header(None, set_text("second")),
    ];
    let gone = ["word/header1.xml", HDR_RELS, "word/media/hdr_only.png"];
    let touched = [&[DOC, DOC_RELS, TYPES][..], &gone[..]].concat();
    let saved = apply(&source, &edits, &touched);

    assert_eq!(raw(&saved, "word/header2.xml"), None);
    assert!(text(&saved, "word/header3.xml").contains("second"));
    let types = text(&saved, TYPES);
    assert!(!types.contains("/word/header2.xml"), "{types}");
    assert!(types.contains("/word/header3.xml"), "{types}");
    let rels = text(&saved, DOC_RELS);
    assert_eq!(rels.matches("/header\"").count(), 1, "{rels}");
    assert!(rels.contains(r#"Target="header3.xml""#), "{rels}");
}

#[test]
fn a_header_another_section_still_shows_is_kept() {
    let reference = |id: &str| format!(r#"<w:headerReference w:type="default" r:id="{id}"/>"#);
    let body = |second: &str| {
        format!(
            "<w:p><w:pPr><w:sectPr>{}</w:sectPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p>{}<w:sectPr>{}</w:sectPr>",
            reference("rId5"),
            para("two"),
            reference(second)
        )
    };
    let story = header(&para("shared"));
    let extra = [("word/header1.xml", story.as_str())];
    let clear = [set_header(Some(0), HeaderFooterAction::Clear)];

    // through the same relationship id: nothing but the main part changes
    let rels = rel("rId5", "header", "header1.xml");
    let saved = apply(&package(&body("rId5"), &rels, &extra), &clear, &[DOC]);
    assert_eq!(text(&saved, DOC).matches("rId5").count(), 1);

    // through an id of its own: only the detached relationship goes
    let rels = format!("{rels}{}", rel("rId6", "header", "header1.xml"));
    let source = package(&body("rId6"), &rels, &extra);
    let saved = apply(&source, &clear, &[DOC, DOC_RELS]);
    let kept = rels_part(&rel("rId6", "header", "header1.xml"));
    assert_eq!(text(&saved, DOC_RELS), kept);
    let doc = DocxDocument::from_bytes(saved, OpcConfig::default()).unwrap();
    assert!(doc.sections()[0].header_refs.is_empty());
    assert_eq!(
        doc.sections()[1].header_refs[0].part_path,
        "word/header1.xml"
    );
}

// ---- what is never touched ----

#[test]
fn parts_that_were_unreferenced_before_the_edit_and_parts_off_the_allowlist_stay() {
    let chart = format!(
        r#"<w:p><w:r><w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><a:graphic xmlns:a="{DML}/main"><a:graphicData uri="{DML}/chart"><c:chart xmlns:c="{DML}/chart" r:id="rId9"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    );
    let body = format!(
        r#"{}{chart}<w:sectPr><w:headerReference w:type="default" r:id="rId6"/></w:sectPr>"#,
        picture("rId5")
    )
    .replace("<wp:inline ", r#"<wp:inline r:id="rId10" "#);
    let custom = rel("rId10", "customXml", "../customXml/item2.xml");
    let rels = format!(
        "{}{}{}",
        rel("rId5", "image", "media/image1.png"),
        rel("rId6", "header", "header1.xml"),
        rel("rId9", "chart", "charts/chart2.xml") + &custom
    );
    let story = header(&para("old"));
    let extra = [
        ("word/media/image1.png", "one"),
        ("word/header1.xml", story.as_str()),
        ("word/media/preexisting.png", "orphan"),
        ("word/header9.xml", story.as_str()),
        ("customXml/item1.xml", "<item/>"),
        ("customXml/item2.xml", "<referenced/>"),
        ("word/vbaProject.bin", "vba"),
        ("word/charts/chart1.xml", "<chart/>"),
        ("word/charts/chart2.xml", "<chart/>"),
    ];
    let source = package(&body, &rels, &extra);
    let edits = [
        delete_image("/body/p[1]"),
        delete_image("/body/p[2]"),
        set_header(None, HeaderFooterAction::Inherit),
    ];
    let gone = [
        "word/media/image1.png",
        "word/header1.xml",
        "word/charts/chart2.xml",
    ];
    let touched = [&[DOC, DOC_RELS, TYPES][..], &gone[..]].concat();
    // `apply` checks that every other part, the unreferenced ones included, kept its bytes
    let saved = apply(&source, &edits, &touched);

    for name in gone {
        assert_eq!(raw(&saved, name), None, "{name}");
    }
    let kept = rels_part(&custom);
    assert_eq!(text(&saved, DOC_RELS), kept);
    let types = text(&saved, TYPES);
    assert!(!types.contains("/word/header1.xml"), "{types}");
    assert!(types.contains("/word/header9.xml"), "{types}");
    assert_eq!(names(&saved).len(), names(&source).len() - gone.len());
}

#[test]
fn an_edit_that_detaches_nothing_leaves_the_package_parts_alone() {
    let source = header_with_media();
    let edit = DocEdit::SetHeaderFooter {
        section_index: None,
        kind: HeaderFooterKind::Header,
        slot: HeaderFooterSlot::First,
        action: HeaderFooterAction::Inherit,
    };
    let saved = apply(&source, &[edit], &[]);
    assert_eq!(names(&saved), names(&source));
}

#[test]
fn invalid_border_styles_are_rejected_for_paragraphs_and_table_cells() {
    use bitefoundry_docx::{BorderSpec, CellBorders, DocxError, ParagraphBorders, PropChange};

    let body = "<w:p><w:r><w:t>hi</w:t></w:r></w:p>\
                <w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid>\
                <w:tr><w:tc><w:p><w:r><w:t>c</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
    let source = package(body, "", &[]);
    let doc = DocxDocument::from_bytes(source, OpcConfig::default()).unwrap();
    let bad = BorderSpec {
        style: "bogus".to_string(),
        size_eighths_pt: Some(6),
        color: Some("1F4E79".to_string()),
    };
    let para_err = doc
        .apply_edits_bytes(
            &[DocEdit::SetParagraphProps {
                path: "/body/p[1]".to_string(),
                align: None,
                spacing: None,
                indent: None,
                page_break_before: None,
                keep_next: None,
                keep_lines: None,
                widow_control: None,
                tabs: PropChange::Keep,
                borders: PropChange::Set(Box::new(ParagraphBorders {
                    top: Some(bad.clone()),
                    ..ParagraphBorders::default()
                })),
                shading: PropChange::Keep,
            }],
            &EditOptions::default(),
        )
        .unwrap_err();
    assert!(
        matches!(para_err, DocxError::InvalidEdit(ref m) if m.contains("bogus")),
        "{para_err:?}"
    );
    let cell_err = doc
        .apply_edits_bytes(
            &[DocEdit::TableStyleCell {
                cell_path: "/body/tbl[1]/tr[1]/tc[1]".to_string(),
                shading: PropChange::Keep,
                v_align: PropChange::Keep,
                borders: Some(Box::new(CellBorders {
                    top: Some(bad),
                    ..CellBorders::default()
                })),
                margins: None,
                text_direction: None,
                no_wrap: None,
            }],
            &EditOptions::default(),
        )
        .unwrap_err();
    assert!(
        matches!(cell_err, DocxError::InvalidEdit(ref m) if m.contains("bogus")),
        "{cell_err:?}"
    );
}
