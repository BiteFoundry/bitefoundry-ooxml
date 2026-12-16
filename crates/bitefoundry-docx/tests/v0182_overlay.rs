//! v0.18.2: in-memory edits over the OPC overlay, snapshots for undo/redo, and the edited
//! package as bytes. Fixtures are shared with `bitefoundry-opc` and only read.

use bitefoundry_docx::{
    DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent, SanitizeOptions,
    StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcError, OpcPackage, PackagePatch};
use std::collections::BTreeMap;
use std::fs;
use std::path::{Path, PathBuf};

const DOC: &str = "word/document.xml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const P1: &str = "/body/p[1]";

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../bitefoundry-opc/tests/fixtures")
        .join(name)
}

fn scratch(test: &str) -> PathBuf {
    let dir = Path::new(env!("CARGO_TARGET_TMPDIR"))
        .join("v0182_overlay")
        .join(test);
    let _ = fs::remove_dir_all(&dir);
    fs::create_dir_all(&dir).unwrap();
    dir
}

fn contract() -> DocxDocument {
    DocxDocument::open(fixture("contract_kr.docx")).unwrap()
}

fn opts() -> EditOptions {
    EditOptions {
        timestamp_utc: Some("2026-12-16T00:00:00Z".into()),
        ..Default::default()
    }
}

fn set_text(path: &str, text: &str) -> DocEdit {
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

fn text(doc: &DocxDocument, path: &str) -> String {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p.text,
        other => panic!("{path}: {other:?}"),
    }
}

/// Every part of a package, by name.
fn parts(zip: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let pkg = OpcPackage::from_bytes(zip.to_vec(), OpcConfig::default()).unwrap();
    let names = pkg.entry_names().iter();
    names
        .map(|n| (n.clone(), pkg.read_part(n).unwrap()))
        .collect()
}

/// A blank document whose body is `body`.
fn with_body(body: &str) -> DocxDocument {
    let blank = DocxDocument::create_blank().unwrap();
    let pkg = OpcPackage::from_bytes(blank.source_bytes().to_vec(), OpcConfig::default()).unwrap();
    let xml = format!(r#"<w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>"#);
    let bytes = pkg
        .save_patched_to_bytes(PackagePatch::default().replace(DOC, xml))
        .unwrap();
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

#[test]
fn apply_edits_in_memory_matches_apply_edits_bytes() {
    let doc = contract();
    let original = doc.source_bytes().to_vec();
    let edits = [set_text(P1, "메모리 편집")];
    let (bytes, expected) = doc.apply_edits_bytes(&edits, &opts()).unwrap();
    let (edited, outcome) = doc.apply_edits_in_memory(&edits, &opts()).unwrap();
    assert_eq!(outcome, expected);
    assert!(edited.has_overlay() && !doc.has_overlay());
    assert_eq!(text(&edited, P1), "메모리 편집");
    assert_eq!(edited.source_bytes(), original);
    assert_eq!(doc.to_zip_bytes().unwrap(), original);
    assert_eq!(parts(&edited.to_zip_bytes().unwrap()), parts(&bytes));
}

#[test]
fn update_fields_in_memory_matches_update_fields_bytes() {
    let doc = with_body(
        r#"<w:p><w:fldSimple w:instr="DATE" w:dirty="1"><w:r><w:t>old</w:t></w:r></w:fldSimple></w:p>"#,
    );
    let (bytes, expected) = doc.update_fields_bytes(&opts()).unwrap();
    let (updated, count) = doc.update_fields_in_memory(&opts()).unwrap();
    assert_eq!((count, expected), (1, 1));
    assert!(updated.has_overlay() && !doc.has_overlay());
    assert_eq!(parts(&updated.to_zip_bytes().unwrap()), parts(&bytes));
    let saved = DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap();
    assert_eq!(updated.fields(), saved.fields());
    assert_ne!(updated.fields()[0].cached_result, "old");
    let (same, count) = with_body("<w:p/>")
        .update_fields_in_memory(&opts())
        .unwrap();
    assert_eq!(count, 0);
    assert!(!same.has_overlay());
}

#[test]
fn snapshot_restores_the_signature_an_in_memory_edit_stripped() {
    let doc = DocxDocument::open(fixture("negative/signed_doc.docx")).unwrap();
    assert!(doc.outline().digitally_signed);
    let signed = parts(doc.source_bytes());
    assert!(signed.keys().any(|n| n.starts_with("_xmlsignatures/")));
    let before = doc.snapshot();
    let debug = format!("{before:?}");
    assert!(
        debug.contains("has_source_path: true") && debug.len() < 120,
        "{debug}"
    );
    let edits = [set_text(P1, "서명 해제 후 편집")];
    assert!(matches!(
        doc.apply_edits_in_memory(&edits, &opts()),
        Err(DocxError::Opc(OpcError::DigitallySigned(_)))
    ));
    let strip = EditOptions {
        strip_signatures: true,
        ..opts()
    };
    let (edited, outcome) = doc.apply_edits_in_memory(&edits, &strip).unwrap();
    assert!(outcome.signature_stripped && !edited.outline().digitally_signed);
    let stripped = parts(&edited.to_zip_bytes().unwrap());
    assert!(!stripped.keys().any(|n| n.starts_with("_xmlsignatures/")));
    assert_ne!(edited.snapshot(), before);

    let restored = DocxDocument::from_snapshot(&before).unwrap();
    assert!(restored.outline().digitally_signed && !restored.has_overlay());
    assert_eq!(restored.snapshot(), before);
    assert_eq!(restored.to_zip_bytes().unwrap(), doc.source_bytes());
    assert_eq!(parts(&restored.to_zip_bytes().unwrap()), signed);
}

#[test]
fn from_snapshot_keeps_the_source_path_for_same_file_checks() {
    let dir = scratch("source_path");
    let src = dir.join("contract.docx");
    fs::copy(fixture("contract_kr.docx"), &src).unwrap();
    let source = fs::read(&src).unwrap();
    let doc = DocxDocument::open(&src).unwrap();
    let (edited, _) = doc
        .apply_edits_in_memory(&[set_text(P1, "복원한 편집")], &opts())
        .unwrap();
    for (i, snap) in [doc.snapshot(), edited.snapshot()].iter().enumerate() {
        let restored = DocxDocument::from_snapshot(snap).unwrap();
        let vars = BTreeMap::new();
        assert!(matches!(
            restored.fill_save(&src, &vars),
            Err(DocxError::SameSourceAndOutput(_))
        ));
        assert!(matches!(
            restored.sanitize_save(&src, &SanitizeOptions::default()),
            Err(DocxError::SameSourceAndOutput(_))
        ));
        let dst = dir.join(format!("copy{i}.docx"));
        restored.fill_save(&dst, &vars).unwrap();
        assert_eq!(
            text(&DocxDocument::open(&dst).unwrap(), P1),
            text(&restored, P1)
        );
    }
    assert_eq!(fs::read(&src).unwrap(), source);
    let from_bytes = DocxDocument::from_bytes(source, OpcConfig::default()).unwrap();
    assert_ne!(from_bytes.snapshot(), doc.snapshot());
}

#[test]
fn empty_apply_edits_save_writes_the_in_memory_edits() {
    let (edited, _) = contract()
        .apply_edits_in_memory(&[set_text(P1, "저장될 편집")], &opts())
        .unwrap();
    let dst = scratch("empty_save").join("out.docx");
    let outcome = edited.apply_edits_save(&dst, &[], &opts()).unwrap();
    assert_eq!(outcome.applied, 0);
    let saved = fs::read(&dst).unwrap();
    assert_eq!(parts(&saved), parts(&edited.to_zip_bytes().unwrap()));
    assert_eq!(text(&DocxDocument::open(&dst).unwrap(), P1), "저장될 편집");
}

#[test]
fn custom_limits_survive_in_memory_edits_and_snapshots() {
    let src = fs::read(fixture("contract_kr.docx")).unwrap();
    let unpacked: u64 = parts(&src).values().map(|p| p.len() as u64).sum();
    let cfg = OpcConfig {
        max_unpacked_bytes: unpacked + 4096,
        ..OpcConfig::default()
    };
    let big = [set_text(P1, &"가".repeat(4096))];
    // the default limits take this edit, so a refusal below comes from `cfg`
    assert!(contract().apply_edits_in_memory(&big, &opts()).is_ok());
    let refused = |doc: &DocxDocument| {
        matches!(
            doc.apply_edits_in_memory(&big, &opts()),
            Err(DocxError::Opc(OpcError::UnpackedBudgetExceeded { limit, .. }))
                if limit == cfg.max_unpacked_bytes
        )
    };
    let doc = DocxDocument::from_bytes(src, cfg).unwrap();
    assert!(refused(&doc));
    let (edited, _) = doc
        .apply_edits_in_memory(&[set_text(P1, "작은 편집")], &opts())
        .unwrap();
    assert!(refused(&edited));
    assert!(refused(
        &DocxDocument::from_snapshot(&edited.snapshot()).unwrap()
    ));
    assert!(refused(
        &DocxDocument::from_snapshot(&doc.snapshot()).unwrap()
    ));
}
