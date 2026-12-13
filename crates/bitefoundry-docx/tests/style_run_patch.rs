use bitefoundry_docx::{
    DocEdit, DocumentProtection, DocxDocument, DocxError, EditOptions, ProtectionKind,
    StyleRunPatch, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const STYLES: &str = "word/styles.xml";

fn xml(doc: &DocxDocument, part: &str) -> String {
    String::from_utf8(doc.read_part_bytes(part).unwrap()).unwrap()
}

fn reopen(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    reopen(bytes)
}

fn patch(id: &str, is_character: bool, props: StyleRunPatch) -> DocEdit {
    DocEdit::PatchStyleRun {
        style_id: id.into(),
        is_character,
        props: Box::new(props),
    }
}

fn derived() -> DocxDocument {
    derived_with("")
}

fn derived_with(color: &str) -> DocxDocument {
    let doc = DocxDocument::create_blank().unwrap();
    let style = concat!(
        r#"<w:style w:type="paragraph" w:styleId="Pull" xmlns:x="urn:test">"#,
        r#"<w:basedOn w:val="Heading1"/><w:rPr x:keep="yes">"#,
        r#"<w:rFonts w:ascii="A &amp; B" w:eastAsia="Batang" w:cs="Other" x:keep="1"/>"#,
        r#"<w:u w:val="double" w:color="CF0000"/><x:extra/></w:rPr></w:style>"#,
    );
    let style = style.replace("<w:u ", &format!("{color}<w:u "));
    let styles = xml(&doc, STYLES).replace("</w:styles>", &format!("{style}</w:styles>"));
    let package =
        OpcPackage::from_bytes(doc.source_bytes().to_vec(), OpcConfig::default()).unwrap();
    reopen(
        package
            .save_patched_to_bytes(PackagePatch::default().replace(STYLES, styles))
            .unwrap(),
    )
}

#[test]
fn color_only_keeps_inherited_bold_and_direct_formatting_byte_for_byte() {
    let doc = derived();
    let mut own = StyleRunPatch {
        underline: Some(true),
        font: Some("A & B".into()),
        east_asia_font: Some("Batang".into()),
        ..Default::default()
    };
    assert_eq!(doc.style_own_run_props("Pull", false), Some(own.clone()));
    assert_eq!(
        doc.style_own_run_props("Heading1", false).unwrap().bold,
        Some(true)
    );
    let color = StyleRunPatch {
        color: Some("1F4E79".into()),
        ..Default::default()
    };
    own.color.clone_from(&color.color);
    let after = apply(&doc, &[patch("Pull", false, color)]);
    assert_eq!(after.style_own_run_props("Pull", false), Some(own));
    let resolved = after.styles().iter().find(|s| s.id == "Pull").unwrap();
    assert!(resolved.bold);
    assert_eq!(resolved.font.as_deref(), Some("A & B"));
    assert_eq!(resolved.color.as_deref(), Some("1F4E79"));
    assert_eq!(
        xml(&after, STYLES),
        xml(&doc, STYLES).replace("<w:u ", r#"<w:color w:val="1F4E79"/><w:u "#)
    );
}

#[test]
fn replacing_theme_color_keeps_extension_attributes() {
    let old = r#"<w:color w:val="ABCDEF" w:themeColor="accent1" w:themeTint="33" x:keep="yes"/>"#;
    let new = r#"<w:color w:val="1F4E79" x:keep="yes"/>"#;
    let doc = derived_with(old);
    let props = StyleRunPatch {
        color: Some("#1f4e79".into()),
        ..Default::default()
    };
    let after = apply(&doc, &[patch("Pull", false, props)]);
    assert_eq!(xml(&after, STYLES), xml(&doc, STYLES).replace(old, new));
}

#[test]
fn explicit_off_overrides_inheritance_and_survives_a_keep() {
    let off = StyleRunPatch {
        bold: Some(false),
        italic: Some(false),
        underline: Some(false),
        strikethrough: Some(false),
        ..Default::default()
    };
    let doc = apply(&derived(), &[patch("Pull", false, off)]);
    let after = apply(&doc, &[patch("Pull", false, StyleRunPatch::default())]);
    assert_eq!(xml(&after, STYLES), xml(&doc, STYLES));
    assert!(!after.styles().iter().find(|s| s.id == "Pull").unwrap().bold);
    let own = after.style_own_run_props("Pull", false).unwrap();
    assert_eq!(own.bold, Some(false));
    assert_eq!(own.underline, Some(false));
    assert_eq!(own.italic, Some(false));
    assert_eq!(own.strikethrough, Some(false));
    assert!(xml(&after, STYLES).contains(concat!(
        r#"<w:b w:val="0"/><w:i w:val="0"/><w:strike w:val="0"/>"#,
        r#"<w:u w:val="none" w:color="CF0000"/>"#
    )));
}

#[test]
fn upsert_patch_and_insert_share_the_character_style_in_one_batch() {
    let create = DocEdit::UpsertStyle {
        style_id: "Accent".into(),
        is_character: true,
        name: None,
        based_on: None,
        next: None,
        is_default: None,
        quick_format: None,
        para_props: None,
        run_props: None,
    };
    let props = StyleRunPatch {
        bold: Some(true),
        italic: Some(true),
        strikethrough: Some(true),
        font_size_half_pt: Some(28),
        highlight: Some("yellow".into()),
        underline: Some(true),
        ..Default::default()
    };
    // The new run needs an explicit bold-off only if the batch saw the patch.
    let insert = DocEdit::InsertParagraphAfter {
        after_path: Some("/body/p[1]".into()),
        runs: vec![StyledRunInput {
            text: "Sample".into(),
            char_style: Some("Accent".into()),
            ..Default::default()
        }],
        heading_level: None,
        style_id: None,
        list: None,
        align: None,
    };
    let doc = DocxDocument::create_blank().unwrap();
    let after = apply(
        &doc,
        &[create, patch("Accent", true, props.clone()), insert],
    );
    assert_eq!(after.style_own_run_props("Accent", true), Some(props));
    assert_eq!(after.style_own_run_props("Accent", false), None);
    assert!(xml(&after, STYLES).contains(concat!(
        r#"<w:rPr><w:b/><w:i/><w:strike/><w:sz w:val="28"/><w:szCs w:val="28"/>"#,
        r#"<w:highlight w:val="yellow"/><w:u w:val="single"/></w:rPr>"#
    )));
    assert!(
        xml(&after, after.main_part()).contains(r#"<w:rStyle w:val="Accent"/><w:b w:val="0"/>"#)
    );
}

#[test]
fn font_changes_preserve_the_other_script_and_extension_attributes() {
    let latin = StyleRunPatch {
        font: Some("C & D".into()),
        ..Default::default()
    };
    let east = StyleRunPatch {
        east_asia_font: Some("Gulim".into()),
        ..Default::default()
    };
    let doc = apply(&derived(), &[patch("Pull", false, latin)]);
    let own = doc.style_own_run_props("Pull", false).unwrap();
    assert_eq!(own.east_asia_font.as_deref(), Some("Batang"));
    let after = apply(&doc, &[patch("Pull", false, east)]);
    let own = after.style_own_run_props("Pull", false).unwrap();
    assert_eq!(own.font.as_deref(), Some("C & D"));
    assert_eq!(own.east_asia_font.as_deref(), Some("Gulim"));
    assert!(xml(&after, STYLES).contains(r#"w:cs="Other" x:keep="1" w:hAnsi="C &amp; D""#));
}

#[test]
fn missing_or_wrong_kind_is_distinct_from_an_empty_style() {
    let doc = DocxDocument::create_blank().unwrap();
    assert_eq!(
        doc.style_own_run_props("Normal", false),
        Some(StyleRunPatch::default())
    );
    for (id, character) in [("Missing", false), ("Normal", true)] {
        assert_eq!(doc.style_own_run_props(id, character), None);
        let edit = patch(id, character, StyleRunPatch::default());
        assert!(
            matches!(doc.apply_edits_bytes(&[edit], &EditOptions::default()),
            Err(DocxError::InvalidEdit(reason)) if reason.contains(id))
        );
    }
}

#[test]
fn formatting_protection_blocks_the_patch() {
    let protect = DocEdit::SetDocumentProtection {
        protection: Some(DocumentProtection {
            kind: ProtectionKind::None,
            enforced: true,
            formatting: true,
        }),
    };
    let doc = apply(&DocxDocument::create_blank().unwrap(), &[protect]);
    let edit = patch(
        "Normal",
        false,
        StyleRunPatch {
            bold: Some(true),
            ..Default::default()
        },
    );
    assert!(matches!(
        doc.apply_edits_bytes(&[edit], &EditOptions::default()),
        Err(DocxError::ProtectedDocument { .. })
    ));
}
