//! v0.7.0 document protection: reading <w:documentProtection> and enforcing it on every write
//! entry (apply_edits, fill, compare).

use bitefoundry_docx::{
    DocEdit, DocTarget, DocumentProtection, DocxDocument, DocxError, EditOptions, ProtectionKind,
    StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcError, OpcPackage};
use std::collections::BTreeMap;

const SETTINGS: &str = "word/settings.xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const SIBLINGS: &str =
    r#"<w:evenAndOddHeaders/><w:footnotePr><w:footnote w:id="-1"/></w:footnotePr>"#;
const HASH: &str = r#"w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" w:hash="q1w2e3r4t5y6u7i8o9p0==" w:salt="c2FsdHNhbHQ=""#;
const BODY: &str =
    "<w:p><w:r><w:t>계약 당사자 {{name}}</w:t></w:r></w:p><w:p><w:r><w:t>제2조</w:t></w:r></w:p>";

/// A two-paragraph package whose settings part (when given) is stored as settings_name and
/// carries the extra parts as written.
fn package(settings: Option<(&str, &str)>, body: &str, extra: &[(&str, &str)]) -> Vec<u8> {
    let (mut overrides, mut doc_rels) = (String::new(), String::new());
    let settings_xml = settings.map(|(name, inner)| {
        overrides =
            format!(r#"<Override PartName="/word/{name}" ContentType="{CT}.settings+xml"/>"#);
        doc_rels = format!(r#"<Relationship Id="rId9" Type="{REL}/settings" Target="{name}"/>"#);
        (
            format!("word/{name}"),
            format!("{HEAD}<w:settings {W}>{inner}</w:settings>"),
        )
    });
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>{overrides}</Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{doc_rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {W}><w:body>{body}</w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        ("word/document.xml", main.as_bytes()),
    ];
    if let Some((name, xml)) = &settings_xml {
        parts.push((name, xml.as_bytes()));
    }
    parts.extend(extra.iter().map(|(n, x)| (*n, x.as_bytes())));
    let package = OpcPackage::create(&parts).unwrap();
    package.source_bytes().to_vec()
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// <w:documentProtection {attrs}/> with password hash attributes, between sibling settings.
fn protection_xml(attrs: &str) -> String {
    format!("<w:documentProtection {attrs} {HASH}/>")
}

fn settings_inner(attrs: &str) -> String {
    format!(
        "<w:zoom w:percent=\"100\"/>{}{SIBLINGS}",
        protection_xml(attrs)
    )
}

/// A document protected by <w:documentProtection {attrs} .../>.
fn protected(attrs: &str) -> DocxDocument {
    open(package(
        Some(("settings.xml", &settings_inner(attrs))),
        BODY,
        &[],
    ))
}

fn part(bytes: &[u8], name: &str) -> String {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    String::from_utf8(package.read_part(name).unwrap()).unwrap()
}

fn force() -> EditOptions {
    EditOptions {
        force_unprotect: true,
        ..EditOptions::default()
    }
}

fn run(text: &str) -> Vec<StyledRunInput> {
    vec![StyledRunInput {
        text: text.to_string(),
        ..StyledRunInput::default()
    }]
}

fn set_paragraph(text: &str) -> DocEdit {
    DocEdit::SetParagraph {
        path: "/body/p[2]".to_string(),
        runs: run(text),
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    }
}

fn insert_paragraph(text: &str) -> DocEdit {
    DocEdit::InsertParagraphAfter {
        after_path: Some("/body/p[1]".to_string()),
        runs: run(text),
        heading_level: None,
        align: None,
        style_id: None,
        list: None,
    }
}

fn add_comment() -> DocEdit {
    DocEdit::AddComment {
        start_path: "/body/p[1]".to_string(),
        start_char: None,
        end_path: None,
        end_char: None,
        text: "확인 필요".to_string(),
    }
}

fn props() -> DocEdit {
    DocEdit::SetParagraphProps {
        path: "/body/p[1]".to_string(),
        align: Some(bitefoundry_docx::ParagraphAlign::Center),
        spacing: None,
        indent: None,
        page_break_before: None,
        keep_next: None,
        keep_lines: None,
        widow_control: None,
        tabs: bitefoundry_docx::PropChange::Keep,
        borders: bitefoundry_docx::PropChange::Keep,
        shading: bitefoundry_docx::PropChange::Keep,
    }
}

fn insert_table() -> DocEdit {
    DocEdit::InsertTable {
        after_path: None,
        rows: 1,
        cols: 1,
    }
}

fn vars() -> BTreeMap<String, String> {
    BTreeMap::from([("name".to_string(), "홍길동".to_string())])
}

/// The restriction that refused the result, which must be a protection refusal.
#[track_caller]
fn refused<T>(result: Result<T, DocxError>) -> ProtectionKind {
    match result {
        Err(DocxError::ProtectedDocument { kind, .. }) => kind,
        Err(other) => panic!("expected a protection refusal, got {other}"),
        Ok(_) => panic!("expected a protection refusal, got success"),
    }
}

#[track_caller]
fn refuses_edits(doc: &DocxDocument, edits: &[DocEdit], kind: ProtectionKind) {
    assert_eq!(
        refused(doc.apply_edits_bytes(edits, &EditOptions::default())),
        kind
    );
}

fn kind_of(attrs: &str) -> DocumentProtection {
    protected(attrs).protection().unwrap().clone()
}

// ---- reading ----

#[test]
fn settings_part_is_found_through_the_relationship_not_by_name() {
    let inner = settings_inner(r#"w:edit="comments" w:enforcement="1""#);
    let doc = open(package(Some(("customSettings.xml", &inner)), BODY, &[]));
    let p = doc.protection().unwrap();
    assert_eq!(p.kind, ProtectionKind::Comments);
    assert!(p.enforced);
    assert_eq!(doc.outline().protection.as_ref(), Some(p));
    refuses_edits(&doc, &[set_paragraph("x")], ProtectionKind::Comments);

    // forced: the relocated part is the one rewritten
    let (bytes, _) = doc
        .apply_edits_bytes(&[set_paragraph("x")], &force())
        .unwrap();
    let settings = part(&bytes, "word/customSettings.xml");
    assert!(!settings.contains("documentProtection"));
    assert!(settings.contains(SIBLINGS));
    assert!(open(bytes).protection().is_none());
}

#[test]
fn absent_explicitly_off_and_omitted_enforcement_are_told_apart() {
    // no settings part, and a settings part without the element
    assert!(open(package(None, BODY, &[])).protection().is_none());
    assert!(open(package(Some(("settings.xml", SIBLINGS)), BODY, &[]))
        .protection()
        .is_none());

    for off in ["0", "false", "off"] {
        let attrs = format!(r#"w:edit="readOnly" w:enforcement="{off}""#);
        let doc = protected(&attrs);
        let p = doc.protection().unwrap();
        assert_eq!((p.kind, p.enforced), (ProtectionKind::ReadOnly, false));
        // not enforced: edits go through and the element stays
        let (bytes, _) = doc
            .apply_edits_bytes(&[set_paragraph("x")], &EditOptions::default())
            .unwrap();
        assert!(part(&bytes, SETTINGS).contains(&protection_xml(&attrs)));
        doc.fill_bytes(&vars()).unwrap();
    }
    for on in ["1", "true", "on"] {
        assert!(kind_of(&format!(r#"w:edit="readOnly" w:enforcement="{on}""#)).enforced);
    }

    // MS-OI29500 §2.1.402: Word enforces an element that omits w:enforcement
    let omitted = protected(r#"w:edit="readOnly""#);
    assert!(omitted.protection().unwrap().enforced);
    refuses_edits(&omitted, &[set_paragraph("x")], ProtectionKind::ReadOnly);
}

#[test]
fn edit_and_formatting_attributes_are_read() {
    let kinds = [
        ("readOnly", ProtectionKind::ReadOnly),
        ("comments", ProtectionKind::Comments),
        ("trackedChanges", ProtectionKind::TrackedChanges),
        ("forms", ProtectionKind::Forms),
        ("none", ProtectionKind::None),
    ];
    for (edit, kind) in kinds {
        let p = kind_of(&format!(r#"w:edit="{edit}" w:enforcement="1""#));
        assert_eq!((p.kind, p.formatting), (kind, false), "{edit}");
    }
    let p = kind_of(r#"w:formatting="1" w:enforcement="1""#);
    assert_eq!((p.kind, p.formatting), (ProtectionKind::None, true));
    assert!(kind_of(r#"w:edit="none" w:formatting="true""#).formatting);
    assert!(!kind_of(r#"w:edit="none" w:formatting="0""#).formatting);
}

// ---- enforcement ----

#[test]
fn read_only_refuses_every_write_entry_but_still_reads() {
    let doc = protected(r#"w:edit="readOnly" w:enforcement="1""#);
    refuses_edits(&doc, &[set_paragraph("x")], ProtectionKind::ReadOnly);
    refuses_edits(&doc, &[add_comment()], ProtectionKind::ReadOnly);
    assert_eq!(refused(doc.fill_bytes(&vars())), ProtectionKind::ReadOnly);
    let plain = open(package(None, "<w:p><w:r><w:t>이전</w:t></w:r></w:p>", &[]));
    assert_eq!(
        refused(plain.compare_bytes(&doc, &EditOptions::default())),
        ProtectionKind::ReadOnly
    );
    let message = doc
        .apply_edits_bytes(&[set_paragraph("x")], &EditOptions::default())
        .unwrap_err()
        .to_string();
    assert!(message.contains("read-only"), "{message}");
    assert!(message.contains("SetParagraph"), "{message}");
    assert!(message.contains("--force-unprotect"), "{message}");

    // an empty batch changes nothing and is not refused
    doc.apply_edits_bytes(&[], &EditOptions::default()).unwrap();
    // the protected document is only read as compare's original, and by diff
    doc.compare_bytes(&plain, &EditOptions::default()).unwrap();
    assert!(!plain.diff(&doc).entries.is_empty());
    assert_eq!(doc.outline().body_paragraph_count, 2);
    assert_eq!(doc.blocks().len(), 2);
    let markdown = doc.to_annotated_markdown(&DocTarget::Body).unwrap();
    assert!(markdown.contains("제2조"));
}

#[test]
fn comments_protection_allows_only_whole_comment_batches() {
    let attrs = r#"w:edit="comments" w:enforcement="1""#;
    let doc = protected(attrs);
    let (bytes, outcome) = doc
        .apply_edits_bytes(&[add_comment()], &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, 1);
    // the permitted save leaves the settings part, hash and salt included, byte-identical
    assert_eq!(part(&bytes, SETTINGS), part(doc.source_bytes(), SETTINGS));
    assert!(part(&bytes, SETTINGS).contains(&protection_xml(attrs)));
    let saved = open(bytes);
    assert_eq!(saved.comments().len(), 1);
    assert_eq!(saved.protection(), doc.protection());

    // one disallowed edit refuses the whole batch before the comment is written
    refuses_edits(
        &doc,
        &[add_comment(), set_paragraph("x")],
        ProtectionKind::Comments,
    );
    refuses_edits(
        &doc,
        &[DocEdit::AcceptAllRevisions],
        ProtectionKind::Comments,
    );
    assert_eq!(refused(doc.fill_bytes(&vars())), ProtectionKind::Comments);
}

#[test]
fn tracked_changes_protection_forces_tracking_and_refuses_untracked_edits() {
    let doc = protected(r#"w:edit="trackedChanges" w:enforcement="1""#);
    let edits = [
        set_paragraph("제2조 (개정)"),
        insert_paragraph("신설 조항"),
        DocEdit::DeleteParagraph {
            path: "/body/p[1]".to_string(),
        },
        add_comment(),
    ];
    // track_all_changes is off in the options: the protection turns it on
    let (bytes, outcome) = doc
        .apply_edits_bytes(&edits, &EditOptions::default())
        .unwrap();
    assert!(outcome.tracked_revisions_added >= 4, "{outcome:?}");
    let main = part(&bytes, "word/document.xml");
    assert!(
        main.contains("<w:ins ") && main.contains("<w:del "),
        "{main}"
    );
    assert_eq!(part(&bytes, SETTINGS), part(doc.source_bytes(), SETTINGS));
    assert!(!open(bytes).revisions().is_empty());

    let kind = ProtectionKind::TrackedChanges;
    let accept = DocEdit::AcceptRevision {
        id: "1".to_string(),
    };
    for edit in [
        accept,
        DocEdit::AcceptAllRevisions,
        DocEdit::RejectAllRevisions,
        insert_table(),
    ] {
        refuses_edits(&doc, std::slice::from_ref(&edit), kind);
        refuses_edits(&doc, &[set_paragraph("x"), edit], kind);
    }
    assert_eq!(refused(doc.fill_bytes(&vars())), kind);

    // a paragraph property edit is recorded as a <w:pPrChange>
    let (bytes, outcome) = doc
        .apply_edits_bytes(&[props()], &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.tracked_revisions_added, 1);
    let main = part(&bytes, "word/document.xml");
    assert!(
        main.contains(r#"<w:jc w:val="center"/><w:pPrChange "#) && main.contains("<w:pPr/>"),
        "{main}"
    );

    // with formatting restricted as well, it is refused and a text edit is still recorded
    let both = protected(r#"w:edit="trackedChanges" w:formatting="1" w:enforcement="1""#);
    refuses_edits(&both, &[props()], kind);
    let (bytes, _) = both
        .apply_edits_bytes(&[set_paragraph("x")], &EditOptions::default())
        .unwrap();
    assert!(part(&bytes, "word/document.xml").contains("<w:ins "));
}

#[test]
fn forms_protection_refuses_body_edits() {
    let doc = protected(r#"w:edit="forms" w:enforcement="1""#);
    refuses_edits(&doc, &[set_paragraph("x")], ProtectionKind::Forms);
    refuses_edits(&doc, &[add_comment()], ProtectionKind::Forms);
    assert_eq!(refused(doc.fill_bytes(&vars())), ProtectionKind::Forms);
}

#[test]
fn formatting_restriction_refuses_formatting_edits_only() {
    let doc = protected(r#"w:edit="none" w:formatting="1" w:enforcement="1""#);
    let bold = DocEdit::SetParagraph {
        path: "/body/p[2]".to_string(),
        runs: vec![StyledRunInput {
            text: "굵게".to_string(),
            bold: true,
            ..StyledRunInput::default()
        }],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    };
    refuses_edits(&doc, &[props()], ProtectionKind::None);
    refuses_edits(&doc, &[set_paragraph("x"), bold], ProtectionKind::None);
    let (bytes, _) = doc
        .apply_edits_bytes(
            &[set_paragraph("본문만"), insert_table()],
            &EditOptions::default(),
        )
        .unwrap();
    assert!(open(bytes).protection().is_some());
    doc.fill_bytes(&vars()).unwrap();

    // without w:formatting an enforced "none" restricts nothing
    let open_doc = protected(r#"w:edit="none" w:enforcement="1""#);
    open_doc
        .apply_edits_bytes(&[props()], &EditOptions::default())
        .unwrap();
}

// ---- force_unprotect ----

#[test]
fn force_unprotect_cuts_only_the_protection_element() {
    let attrs = r#"w:edit="readOnly" w:enforcement="1""#;
    let doc = protected(attrs);
    let expected = part(doc.source_bytes(), SETTINGS).replace(&protection_xml(attrs), "");
    assert!(expected.contains(SIBLINGS) && expected.contains("w:zoom"));

    let (bytes, outcome) = doc
        .apply_edits_bytes(&[set_paragraph("x")], &force())
        .unwrap();
    assert_eq!(outcome.applied, 1);
    assert!(!outcome.signature_stripped);
    assert_eq!(part(&bytes, SETTINGS), expected);
    let saved = open(bytes);
    assert!(saved.protection().is_none());
    assert!(saved.even_and_odd_headers());

    let (bytes, fill) = doc.fill_bytes_with_options(&vars(), &force()).unwrap();
    assert_eq!(fill.replacements.len(), 1);
    assert_eq!(part(&bytes, SETTINGS), expected);
    assert!(part(&bytes, "word/document.xml").contains("홍길동"));

    let plain = open(package(None, "<w:p><w:r><w:t>이전</w:t></w:r></w:p>", &[]));
    let (bytes, _) = plain.compare_bytes(&doc, &force()).unwrap();
    assert_eq!(part(&bytes, SETTINGS), expected);
    assert!(part(&bytes, "word/document.xml").contains("<w:ins "));
}

#[test]
fn force_unprotect_never_strips_signatures_by_itself() {
    let inner = settings_inner(r#"w:edit="readOnly" w:enforcement="1""#);
    let doc = open(package(
        Some(("settings.xml", &inner)),
        BODY,
        &[("_xmlsignatures/origin.sigs", "")],
    ));
    assert!(doc.outline().digitally_signed);
    assert!(doc.protection().is_some());
    let signed = |e: DocxError| matches!(e, DocxError::Opc(OpcError::DigitallySigned(_)));

    // protection alone refuses first; unprotecting alone still meets the signature
    refuses_edits(&doc, &[set_paragraph("x")], ProtectionKind::ReadOnly);
    assert!(signed(
        doc.apply_edits_bytes(&[set_paragraph("x")], &force())
            .unwrap_err()
    ));
    assert!(signed(doc.apply_edits_bytes(&[], &force()).unwrap_err()));
    assert!(signed(
        doc.fill_bytes_with_options(&vars(), &force()).unwrap_err()
    ));
    // and stripping signatures alone does not unprotect
    let strip = EditOptions {
        strip_signatures: true,
        ..EditOptions::default()
    };
    assert_eq!(
        refused(doc.apply_edits_bytes(&[set_paragraph("x")], &strip)),
        ProtectionKind::ReadOnly
    );

    let both = EditOptions {
        strip_signatures: true,
        ..force()
    };
    let (bytes, outcome) = doc.apply_edits_bytes(&[set_paragraph("x")], &both).unwrap();
    assert!(outcome.signature_stripped);
    let saved = open(bytes);
    assert!(!saved.outline().digitally_signed && saved.protection().is_none());
    let (bytes, _) = doc.fill_bytes_with_options(&vars(), &both).unwrap();
    assert!(!open(bytes).outline().digitally_signed);
}

#[cfg(feature = "serde")]
#[test]
fn edit_options_without_force_unprotect_still_deserialize() {
    use serde::de::value::{Error, MapDeserializer};
    use serde::Deserialize;

    // the crate has no JSON dependency: these maps stand for {} and {"strip_signatures": true}
    let empty = MapDeserializer::<_, Error>::new(std::iter::empty::<(&str, bool)>());
    assert_eq!(
        EditOptions::deserialize(empty).unwrap(),
        EditOptions::default()
    );
    let legacy = MapDeserializer::<_, Error>::new([("strip_signatures", true)].into_iter());
    let opts = EditOptions::deserialize(legacy).unwrap();
    assert!(opts.strip_signatures && !opts.force_unprotect);
    let forced = MapDeserializer::<_, Error>::new([("force_unprotect", true)].into_iter());
    assert!(EditOptions::deserialize(forced).unwrap().force_unprotect);
}
