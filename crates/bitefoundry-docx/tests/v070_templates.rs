//! v0.7.0 template instantiation: .dotx / .dotm to .docx / .docm, with VBA kept or stripped by
//! the output format.

use bitefoundry_docx::{BodyBlock, DocxDocument, DocxError, EditOptions};
use bitefoundry_opc::{OpcConfig, OpcError, OpcPackage};
use std::path::PathBuf;

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MS_REL: &str = "http://schemas.microsoft.com/office/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const WML: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const DOCX_CT: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const DOCM_CT: &str = "application/vnd.ms-word.document.macroEnabled.main+xml";
const DOTM_CT: &str = "application/vnd.ms-word.template.macroEnabledTemplate.main+xml";
const TYPES: &str = "[Content_Types].xml";
const DOC_RELS: &str = "word/_rels/document.xml.rels";
const PRINTER: &str = "word/printerSettings/printerSettings1.bin";
const VBA_PARTS: [&str; 4] = [
    "word/vbaProject.bin",
    "word/_rels/vbaProject.bin.rels",
    "word/vbaData.xml",
    "word/vbaProjectSignature.bin",
];
const SETTINGS: &str = r#"<w:zoom w:percent="100"/><w:documentProtection w:edit="readOnly" w:enforcement="1"/><w:evenAndOddHeaders/>"#;

#[derive(Default)]
struct Fixture {
    vba: bool,
    printer: bool,
    signed: bool,
    protected: bool,
}

impl Fixture {
    /// A one-paragraph template; the main part's override is spelled /Word/Document.xml.
    fn build(&self) -> Vec<u8> {
        let main_ct = if self.vba {
            DOTM_CT.to_string()
        } else {
            format!("{WML}.template.main+xml")
        };
        let mut types = format!(
            r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/Word/Document.xml" ContentType="{main_ct}"/><Override PartName="/word/styles.xml" ContentType="{WML}.styles+xml"/>"#
        );
        let mut root_rels = format!(
            r#"<Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/>"#
        );
        let mut doc_rels =
            format!(r#"<Relationship Id="rId1" Type="{REL}/styles" Target="styles.xml"/>"#);
        let mut parts: Vec<(&str, Vec<u8>)> = vec![
            (
                "word/document.xml",
                format!("{HEAD}<w:document {W}><w:body><w:p><w:r><w:t>회의록 양식</w:t></w:r></w:p></w:body></w:document>").into_bytes(),
            ),
            ("word/styles.xml", format!("{HEAD}<w:styles {W}/>").into_bytes()),
        ];
        if self.vba || self.printer {
            types +=
                r#"<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>"#;
        }
        if self.vba {
            types += r#"<Override PartName="/word/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/word/vbaData.xml" ContentType="application/vnd.ms-word.vbaData+xml"/><Override PartName="/word/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.vbaProjectSignature"/>"#;
            doc_rels += &format!(
                r#"<Relationship Id="rId7" Type="{MS_REL}/vbaProject" Target="vbaProject.bin"/>"#
            );
            let vba_rels = format!(
                r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{MS_REL}/wordVbaData" Target="vbaData.xml"/><Relationship Id="rId2" Type="{MS_REL}/vbaProjectSignature" Target="/word/vbaProjectSignature.bin"/></Relationships>"#
            );
            parts.push((VBA_PARTS[0], vec![0xD0, 0xCF, 0x11, 0xE0, 1, 2, 3]));
            parts.push((VBA_PARTS[1], vba_rels.into_bytes()));
            parts.push((VBA_PARTS[2], format!("{HEAD}<wne:vbaSuppData xmlns:wne=\"http://schemas.microsoft.com/office/word/2006/wordml\"/>").into_bytes()));
            parts.push((VBA_PARTS[3], vec![9, 8, 7]));
        }
        if self.printer {
            types += &format!(
                r#"<Override PartName="/{PRINTER}" ContentType="{WML}.printerSettings"/>"#
            );
            doc_rels += &format!(
                r#"<Relationship Id="rId8" Type="{REL}/printerSettings" Target="printerSettings/printerSettings1.bin"/>"#
            );
            parts.push((PRINTER, vec![0x50, 0x52, 0x4E]));
        }
        if self.protected {
            types += &format!(
                r#"<Override PartName="/word/settings.xml" ContentType="{WML}.settings+xml"/>"#
            );
            doc_rels += &format!(
                r#"<Relationship Id="rId9" Type="{REL}/settings" Target="settings.xml"/>"#
            );
            parts.push((
                "word/settings.xml",
                format!("{HEAD}<w:settings {W}>{SETTINGS}</w:settings>").into_bytes(),
            ));
        }
        if self.signed {
            types += r#"<Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/><Override PartName="/_xmlsignatures/sig1.xml" ContentType="application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/>"#;
            root_rels += r#"<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/>"#;
            parts.push(("_xmlsignatures/origin.sigs", Vec::new()));
            parts.push((
                "_xmlsignatures/sig1.xml",
                format!("{HEAD}<Signature/>").into_bytes(),
            ));
        }
        parts.push((
            TYPES,
            format!(r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{types}</Types>"#).into_bytes(),
        ));
        parts.push((
            "_rels/.rels",
            format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{root_rels}</Relationships>"#)
                .into_bytes(),
        ));
        parts.push((
            DOC_RELS,
            format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{doc_rels}</Relationships>"#)
                .into_bytes(),
        ));
        let parts: Vec<(&str, &[u8])> = parts.iter().map(|(n, b)| (*n, b.as_slice())).collect();
        OpcPackage::create(&parts).unwrap().source_bytes().to_vec()
    }

    fn open(&self) -> DocxDocument {
        open(self.build())
    }
}

fn dotm() -> Fixture {
    Fixture {
        vba: true,
        ..Fixture::default()
    }
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn package(bytes: &[u8]) -> OpcPackage {
    OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap()
}

fn text(bytes: &[u8], name: &str) -> String {
    String::from_utf8(package(bytes).read_part(name).unwrap()).unwrap()
}

fn body_text(doc: &DocxDocument) -> String {
    let texts = doc.blocks().iter().filter_map(|b| match b {
        BodyBlock::Paragraph(p) => Some(p.text.clone()),
        _ => None,
    });
    texts.collect()
}

/// The one content type [Content_Types].xml gives the main part, however its name is cased.
fn main_content_type(bytes: &[u8]) -> String {
    let types = text(bytes, TYPES);
    let lower = types.to_ascii_lowercase();
    let needle = r#"partname="/word/document.xml" contenttype=""#;
    assert_eq!(lower.matches(r#"partname="/word/document.xml""#).count(), 1);
    let start = lower.find(needle).unwrap() + needle.len();
    types[start..].split('"').next().unwrap().to_string()
}

fn assert_vba_gone(bytes: &[u8]) {
    let out = package(bytes);
    for name in VBA_PARTS {
        assert!(!out.has_part(name), "{name} survived");
    }
    let types = text(bytes, TYPES).to_ascii_lowercase();
    assert!(!types.contains("vbaproject.bin") && !types.contains("vbadata"));
    assert!(!types.contains("vbaprojectsignature"));
    let rels = text(bytes, DOC_RELS);
    assert!(!rels.contains("vbaProject") && rels.contains("styles.xml"));
    let doc = open(bytes.to_vec());
    assert_eq!(body_text(&doc), "회의록 양식");
}

/// A fresh path in the system temp directory, removed when dropped.
struct TempPath(PathBuf);

impl TempPath {
    fn new(name: &str) -> Self {
        let path = std::env::temp_dir().join(format!("bf-docx-tpl-{}-{name}", std::process::id()));
        let _ = std::fs::remove_file(&path);
        Self(path)
    }
}

impl Drop for TempPath {
    fn drop(&mut self) {
        let _ = std::fs::remove_file(&self.0);
    }
}

fn strip_signatures() -> EditOptions {
    EditOptions {
        strip_signatures: true,
        ..EditOptions::default()
    }
}

#[test]
fn dotx_becomes_docx_with_one_main_override() {
    let template = Fixture::default().build();
    let out = open(template.clone())
        .instantiate_template_bytes(false, &EditOptions::default())
        .unwrap();
    assert_eq!(main_content_type(&out), DOCX_CT);
    let (before, after) = (package(&template), package(&out));
    assert_eq!(before.entry_names(), after.entry_names());
    for name in before.entry_names().iter().filter(|n| *n != TYPES) {
        assert_eq!(
            before.read_part(name).unwrap(),
            after.read_part(name).unwrap()
        );
    }
    assert!(text(&out, TYPES).contains(r#"PartName="/word/styles.xml""#));
    assert_eq!(body_text(&open(out)), "회의록 양식");
}

#[test]
fn dotm_to_docm_keeps_vba_byte_identical() {
    let template = dotm().build();
    let out = open(template.clone())
        .instantiate_template_bytes(true, &EditOptions::default())
        .unwrap();
    assert_eq!(main_content_type(&out), DOCM_CT);
    let (before, after) = (package(&template), package(&out));
    for name in VBA_PARTS.iter().chain(&[DOC_RELS]) {
        assert_eq!(
            before.read_part(name).unwrap(),
            after.read_part(name).unwrap()
        );
    }
    let types = text(&out, TYPES);
    assert!(types.contains(r#"<Default Extension="bin""#) && types.contains("/word/vbaData.xml"));
}

#[test]
fn dotm_to_docx_strips_vba_and_bin_default() {
    let out = dotm()
        .open()
        .instantiate_template_bytes(false, &EditOptions::default())
        .unwrap();
    assert_eq!(main_content_type(&out), DOCX_CT);
    assert_vba_gone(&out);
    assert!(!text(&out, TYPES).contains(r#"Extension="bin""#));
    assert!(package(&out)
        .entry_names()
        .iter()
        .all(|n| !n.ends_with(".bin")));
}

#[test]
fn dotm_to_docx_keeps_unrelated_bin_part_and_default() {
    let fixture = Fixture {
        printer: true,
        ..dotm()
    };
    let out = fixture
        .open()
        .instantiate_template_bytes(false, &EditOptions::default())
        .unwrap();
    assert_vba_gone(&out);
    assert_eq!(
        package(&out).read_part(PRINTER).unwrap(),
        [0x50, 0x52, 0x4E]
    );
    let types = text(&out, TYPES);
    assert!(types.contains(r#"<Default Extension="bin""#));
    assert!(types.contains(&format!(r#"PartName="/{PRINTER}""#)));
    assert!(text(&out, DOC_RELS).contains("printerSettings/printerSettings1.bin"));
}

#[test]
fn save_picks_macros_from_destination_extension() {
    let doc = dotm().open();
    let (docm, docx) = (TempPath::new("ext.DOCM"), TempPath::new("ext.docx"));
    doc.instantiate_template_save(&docm.0, &EditOptions::default())
        .unwrap();
    doc.instantiate_template_save(&docx.0, &EditOptions::default())
        .unwrap();
    let kept = std::fs::read(&docm.0).unwrap();
    assert_eq!(main_content_type(&kept), DOCM_CT);
    assert!(package(&kept).has_part(VBA_PARTS[0]));
    let stripped = std::fs::read(&docx.0).unwrap();
    assert_eq!(main_content_type(&stripped), DOCX_CT);
    assert_vba_gone(&stripped);
}

#[test]
fn signed_template_is_refused_unless_signatures_are_stripped() {
    let fixture = Fixture {
        signed: true,
        ..dotm()
    };
    let doc = fixture.open();
    let dst = TempPath::new("signed.docx");
    let err = doc
        .instantiate_template_save(&dst.0, &EditOptions::default())
        .unwrap_err();
    assert!(
        matches!(err, DocxError::Opc(OpcError::DigitallySigned(_))),
        "{err}"
    );
    assert!(!dst.0.exists());

    doc.instantiate_template_save(&dst.0, &strip_signatures())
        .unwrap();
    let out = std::fs::read(&dst.0).unwrap();
    assert_vba_gone(&out);
    assert_eq!(main_content_type(&out), DOCX_CT);
    let names = package(&out).entry_names().to_vec();
    assert!(
        names.iter().all(|n| !n.starts_with("_xmlsignatures")),
        "{names:?}"
    );
    assert!(!text(&out, "_rels/.rels").contains("digital-signature"));
    assert!(!text(&out, TYPES).contains("_xmlsignatures"));
    assert!(!open(out).outline().digitally_signed);
}

#[test]
fn existing_destination_is_refused_untouched() {
    let dst = TempPath::new("existing.docx");
    std::fs::write(&dst.0, b"keep me").unwrap();
    let err = dotm()
        .open()
        .instantiate_template_save(&dst.0, &strip_signatures())
        .unwrap_err();
    let DocxError::Opc(OpcError::Io { source, .. }) = &err else {
        panic!("{err}");
    };
    assert_eq!(source.kind(), std::io::ErrorKind::AlreadyExists);
    assert_eq!(std::fs::read(&dst.0).unwrap(), b"keep me");
}

#[test]
fn protection_is_carried_over_unless_forced_off() {
    let fixture = Fixture {
        protected: true,
        ..Fixture::default()
    };
    let doc = fixture.open();
    let kept = doc
        .instantiate_template_bytes(false, &EditOptions::default())
        .unwrap();
    assert!(open(kept).protection().is_some());
    let force = EditOptions {
        force_unprotect: true,
        ..EditOptions::default()
    };
    let cleared = doc.instantiate_template_bytes(false, &force).unwrap();
    assert!(open(cleared.clone()).protection().is_none());
    let settings = text(&cleared, "word/settings.xml");
    assert!(settings.contains("w:zoom") && settings.contains("w:evenAndOddHeaders"));
}
