//! Core properties: title, creator, subject, description and keywords read on demand from the
//! part the package root relates to, and nothing when there is no such part or it does not parse.

use bitefoundry_docx::{CoreProperties, DocxDocument, SanitizeOptions};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const TRANSITIONAL: [&str; 3] = [
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://schemas.openxmlformats.org/package/2006/relationships",
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
];
const STRICT: [&str; 3] = [
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
    // the reader opens a Transitional main part only, so the body keeps that namespace
    TRANSITIONAL[2],
];
const CORE: &str = r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"><dc:title>용역 계약서 &amp; 부속서</dc:title><dc:creator> 홍길동 </dc:creator><dc:subject>2026년 유지보수</dc:subject><dc:description><![CDATA[갑 <-> 을]]></dc:description><cp:keywords>계약; 유지보수</cp:keywords><cp:lastModifiedBy>김변호사</cp:lastModifiedBy><cp:category>  </cp:category></cp:coreProperties>"#;

/// A package whose namespaces are `[document rels, package rels, wml]`, with `core` stored as
/// `docProps/core.xml` and related from the package root only when `related`.
fn docx(ns: [&str; 3], core: Option<&[u8]>, related: bool) -> DocxDocument {
    let [rel, pkg_rel, wml] = ns;
    let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>"#;
    let core_rel = format!(
        r#"<Relationship Id="rId2" Type="{pkg_rel}/metadata/core-properties" Target="docProps/core.xml"/>"#
    );
    let rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="word/document.xml"/>{}</Relationships>"#,
        if related { &core_rel } else { "" }
    );
    let main = format!(
        r#"<w:document xmlns:w="{wml}"><w:body><w:p><w:r><w:t>본문</w:t></w:r></w:p></w:body></w:document>"#
    );
    let mut entries: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", rels.as_bytes()),
        ("word/document.xml", main.as_bytes()),
    ];
    entries.extend(core.map(|xml| ("docProps/core.xml", xml)));
    let package = OpcPackage::create(&entries).unwrap();
    DocxDocument::from_bytes(package.source_bytes().to_vec(), OpcConfig::default()).unwrap()
}

fn populated() -> CoreProperties {
    CoreProperties {
        title: Some("용역 계약서 & 부속서".to_string()),
        creator: Some("홍길동".to_string()),
        subject: Some("2026년 유지보수".to_string()),
        description: Some("갑 <-> 을".to_string()),
        keywords: Some("계약; 유지보수".to_string()),
        last_modified_by: Some("김변호사".to_string()),
        ..CoreProperties::default()
    }
}

#[test]
fn transitional_and_strict_packages_read_korean_properties_behind_a_bom() {
    let with_bom = [b"\xEF\xBB\xBF", CORE.as_bytes()].concat();
    for ns in [TRANSITIONAL, STRICT] {
        for core in [CORE.as_bytes(), &with_bom] {
            let doc = docx(ns, Some(core), true);
            assert_eq!(doc.core_properties(), populated());
        }
    }
}

#[test]
fn blank_and_absent_properties_are_none() {
    let core = r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title> </dc:title><dc:creator/><cp:keywords>초안</cp:keywords></cp:coreProperties>"#;
    let expected = CoreProperties {
        keywords: Some("초안".to_string()),
        ..CoreProperties::default()
    };
    let doc = docx(TRANSITIONAL, Some(core.as_bytes()), true);
    assert_eq!(doc.core_properties(), expected);
}

#[test]
fn a_core_part_the_package_root_does_not_relate_to_is_ignored() {
    let decoy = docx(TRANSITIONAL, Some(CORE.as_bytes()), false);
    assert_eq!(decoy.core_properties(), CoreProperties::default());
    let none = docx(TRANSITIONAL, None, false);
    assert_eq!(none.core_properties(), CoreProperties::default());
    // related, but the part is not in the package
    let dangling = docx(TRANSITIONAL, None, true);
    assert_eq!(dangling.core_properties(), CoreProperties::default());
}

#[test]
fn a_sanitized_document_has_no_properties() {
    let doc = docx(TRANSITIONAL, Some(CORE.as_bytes()), true);
    assert_eq!(doc.core_properties(), populated());
    let (bytes, _) = doc.sanitize_bytes(&SanitizeOptions::default()).unwrap();
    let sanitized = DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap();
    assert_eq!(sanitized.core_properties(), CoreProperties::default());
}

#[test]
fn a_malformed_core_part_opens_and_reads_as_no_properties() {
    let mismatched = "<cp:coreProperties><dc:title>제목</dc:creator></cp:coreProperties>";
    let not_utf8 = b"<coreProperties><title>\xFF\xFE</title></coreProperties>";
    for core in [mismatched.as_bytes(), not_utf8] {
        let doc = docx(TRANSITIONAL, Some(core), true);
        assert_eq!(doc.blocks().len(), 1);
        assert_eq!(doc.core_properties(), CoreProperties::default());
    }
}
