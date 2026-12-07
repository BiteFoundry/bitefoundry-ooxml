//! v0.7.0 sanitize: properties, comments, hidden text and revision save ids removed and every
//! tracked change accepted, found through relationship types, behind the signature and
//! protection gates.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocxDocument, DocxError, EditOptions, ProtectionKind, SanitizeOptions,
    StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcError, OpcPackage};
use std::path::PathBuf;

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const MS_REL: &str = "http://schemas.microsoft.com/office/2011/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument";
const BY: &str = r#"w:author="법무팀" w:date="2026-11-30T09:00:00Z""#;
const PROTECTED: &str = r#"<w:documentProtection w:edit="comments" w:enforcement="1"/>"#;
const ARTICLE_3: &str = "제3조 (기간) 계약 기간은 체결일로부터 1년으로 한다.";

/// What a fixture package holds besides its main part, styles and settings.
#[derive(Default)]
struct Fixture<'a> {
    body: &'a str,
    settings: &'a str,
    /// `(part, relationship type, content type, xml)` related from the package root
    root: Vec<(&'a str, String, &'a str, &'a str)>,
    /// the same, related from the main part
    main: Vec<(&'a str, String, &'a str, &'a str)>,
    signed: bool,
}

fn package(fixture: &Fixture) -> Vec<u8> {
    let styles = format!(
        r#"{HEAD}<w:styles {W}><w:style w:type="paragraph" w:styleId="HiddenNote"><w:name w:val="Hidden Note"/><w:rsid w:val="00C0FFEE"/><w:rPr><w:vanish/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="HiddenChild"><w:basedOn w:val="HiddenNote"/></w:style></w:styles>"#
    );
    let settings = format!(
        r#"{HEAD}<w:settings {W}><w:zoom w:percent="100"/>{}<w:rsids><w:rsidRoot w:val="00A1B2C3"/><w:rsid w:val="00A1B2C3"/></w:rsids></w:settings>"#,
        fixture.settings
    );
    let main = format!(
        "{HEAD}<w:document {W}><w:body>{}</w:body></w:document>",
        fixture.body
    );
    let mut types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/><Override PartName="/word/document.xml" ContentType="{CT}.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="{CT}.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="{CT}.wordprocessingml.settings+xml"/>"#
    );
    let mut root_rels = format!(
        r#"{HEAD}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/>"#
    );
    let mut main_rels = format!(
        r#"{HEAD}<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" Type="{REL}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="{REL}/settings" Target="settings.xml"/><Relationship Id="rId3" Type="{REL}/hyperlink" Target="https://example.com/comments" TargetMode="External"/>"#
    );
    let mut parts: Vec<(String, Vec<u8>)> = Vec::new();
    for (owner, rels, list) in [
        ("", &mut root_rels, &fixture.root),
        ("word/", &mut main_rels, &fixture.main),
    ] {
        for (i, (part, rel_type, content_type, xml)) in list.iter().enumerate() {
            let target = part.strip_prefix(owner).unwrap();
            *rels += &format!(
                r#"<Relationship Id="rId{}" Type="{rel_type}" Target="{target}"/>"#,
                i + 10
            );
            if !content_type.is_empty() {
                types += &format!(r#"<Override PartName="/{part}" ContentType="{content_type}"/>"#);
            }
            parts.push((part.to_string(), xml.as_bytes().to_vec()));
        }
    }
    if fixture.signed {
        root_rels += &format!(
            r#"<Relationship Id="rId90" Type="{PKG_REL}/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/>"#
        );
        parts.push(("_xmlsignatures/origin.sigs".to_string(), Vec::new()));
    }
    for (name, xml) in [
        ("[Content_Types].xml", types + "</Types>"),
        ("_rels/.rels", root_rels + "</Relationships>"),
        (
            "word/_rels/document.xml.rels",
            main_rels + "</Relationships>",
        ),
        ("word/document.xml", main),
        ("word/styles.xml", styles),
        ("word/settings.xml", settings),
    ] {
        parts.push((name.to_string(), xml.into_bytes()));
    }
    let entries: Vec<(&str, &[u8])> = parts.iter().map(|(n, b)| (n.as_str(), &b[..])).collect();
    OpcPackage::create(&entries)
        .unwrap()
        .source_bytes()
        .to_vec()
}

fn core(part: &'static str) -> (&'static str, String, &'static str, &'static str) {
    (
        part,
        format!("{PKG_REL}/metadata/core-properties"),
        "application/vnd.openxmlformats-package.core-properties+xml",
        r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>홍길동</dc:creator><cp:lastModifiedBy>김변호사</cp:lastModifiedBy></cp:coreProperties>"#,
    )
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn names(bytes: &[u8]) -> Vec<String> {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package.entry_names().to_vec()
}

fn part(bytes: &[u8], name: &str) -> String {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    String::from_utf8(package.read_part(name).unwrap()).unwrap()
}

/// A fresh directory for one test, removed when dropped.
struct Dir(PathBuf);

impl Dir {
    fn new(test: &str) -> Self {
        let dir = std::env::temp_dir().join(format!("bf-docx-san-{}-{test}", std::process::id()));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(&dir).unwrap();
        Self(dir)
    }

    fn file(&self, name: &str) -> PathBuf {
        self.0.join(name)
    }
}

impl Drop for Dir {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

fn force() -> SanitizeOptions {
    SanitizeOptions {
        force_unprotect: true,
        ..SanitizeOptions::default()
    }
}

fn paragraphs(blocks: &[BodyBlock]) -> Vec<&str> {
    let mut texts = Vec::new();
    for block in blocks {
        if let BodyBlock::Paragraph(p) = block {
            texts.push(p.text.as_str());
        }
    }
    texts
}

fn hidden(text: &str) -> String {
    format!("<w:r><w:rPr><w:vanish/></w:rPr><w:t>{text}</w:t></w:r>")
}

/// The contract body: a commented article, hidden runs around a field, a paragraph hidden by
/// its style, a plain article and a table whose second row is a tracked deletion.
fn contract_body() -> String {
    let field = r#"<w:r><w:rPr><w:vanish/></w:rPr><w:fldChar w:fldCharType="begin"/><w:t>숨김필드</w:t></w:r><w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2026-12-07</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let row = |trpr: &str, text: &str| {
        format!("<w:tr w:rsidR=\"00A1B2C3\" w:rsidTr=\"00D4E5F6\">{trpr}<w:tc><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:tc></w:tr>")
    };
    [
        r#"<w:p w:rsidR="00A1B2C3" w:rsidRDefault="00A1B2C3" w:rsidP="00D4E5F6"><w:commentRangeStart w:id="0"/><w:r w:rsidRPr="00D4E5F6"><w:t>제1조 (목적) 본 계약은 갑과 을의 권리와 의무를 정한다.</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r></w:p>"#.to_string(),
        format!("<w:p><w:r><w:t>제2조 (비밀유지) </w:t></w:r>{}{field}</w:p>", hidden("내부 메모: 단가 재협상")),
        r#"<w:p><w:pPr><w:pStyle w:val="HiddenChild"/></w:pPr><w:r><w:t>스타일로 숨긴 문단</w:t></w:r><w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>보이는 주석</w:t></w:r></w:p>"#.to_string(),
        format!("<w:p><w:r><w:t>{ARTICLE_3}</w:t></w:r></w:p>"),
        format!(
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"9000\"/></w:tblGrid>{}{}</w:tbl>",
            row("", "납품 단가 1,000원"),
            row(&format!(r#"<w:trPr><w:del w:id="7" {BY}/></w:trPr>"#), "위약금 조항"),
        ),
        r#"<w:sectPr w:rsidR="00A1B2C3" w:rsidSect="00D4E5F6"><w:headerReference w:type="default" r:id="rId10"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#.to_string(),
    ]
    .concat()
}

/// The comment-only Korean contract of the Rev 2 acceptance case.
fn contract() -> Vec<u8> {
    let header = format!(
        "{HEAD}<w:hdr {W}><w:p w:rsidR=\"00A1B2C3\"><w:r><w:t>BiteFoundry 비밀문서</w:t></w:r>{}</w:p></w:hdr>",
        hidden("초안 v3 내부용")
    );
    let comments = format!(
        r#"{HEAD}<w:comments {W}><w:comment w:id="0" w:author="김변호사" w:initials="김" w:date="2026-11-30T09:00:00Z"><w:p><w:r><w:t>단가 확인 필요</w:t></w:r></w:p></w:comment></w:comments>"#
    );
    let people = r#"<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:person w15:author="김변호사"/></w15:people>"#;
    let wml = |kind: &str| format!("{CT}.wordprocessingml.{kind}+xml");
    let (header_ct, comments_ct, people_ct) = (wml("header"), wml("comments"), wml("people"));
    package(&Fixture {
        body: &contract_body(),
        settings: PROTECTED,
        root: vec![
            core("docProps/core.xml"),
            (
                "docProps/app.xml",
                format!("{REL}/extended-properties"),
                "application/vnd.openxmlformats-officedocument.extended-properties+xml",
                "<Properties><Company>BiteFoundry</Company></Properties>",
            ),
            (
                "docProps/custom.xml",
                format!("{REL}/custom-properties"),
                "application/vnd.openxmlformats-officedocument.custom-properties+xml",
                "<Properties><property name=\"사건번호\"/></Properties>",
            ),
            (
                "docProps/thumbnail.jpeg",
                format!("{PKG_REL}/metadata/thumbnail"),
                "",
                "jpeg",
            ),
        ],
        main: vec![
            (
                "word/header1.xml",
                format!("{REL}/header"),
                &header_ct,
                &header,
            ),
            (
                "word/comments.xml",
                format!("{REL}/comments"),
                &comments_ct,
                &comments,
            ),
            (
                "word/people.xml",
                format!("{MS_REL}/people"),
                &people_ct,
                people,
            ),
        ],
        signed: false,
    })
}

#[test]
fn first_rev_2_acceptance_case_comment_only_korean_contract() {
    let dir = Dir::new("acceptance");

    // 1. reading
    let original = open(contract());
    assert_eq!(
        original.protection().unwrap().kind,
        ProtectionKind::Comments
    );
    assert_eq!(original.comments().len(), 1);
    assert_eq!(original.revisions().len(), 1);

    // 2. a comment is allowed and leaves the protection in place
    let comment = DocEdit::AddComment {
        start_path: "/body/p[4]".to_string(),
        start_char: None,
        end_path: None,
        end_char: None,
        text: "기간 재검토".to_string(),
    };
    let (commented, _) = original
        .apply_edits_bytes(&[comment], &EditOptions::default())
        .unwrap();
    let src = dir.file("contract.docx");
    std::fs::write(&src, &commented).unwrap();
    let doc = DocxDocument::open(&src).unwrap();
    assert_eq!(doc.protection().unwrap().kind, ProtectionKind::Comments);
    assert_eq!(doc.comments().len(), 2);

    // 3. an unrelated text edit is refused before anything changes
    let edit = DocEdit::SetParagraph {
        path: "/body/p[4]".to_string(),
        runs: vec![StyledRunInput {
            text: "계약 기간은 10년으로 한다.".to_string(),
            ..StyledRunInput::default()
        }],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    };
    let refused = doc.apply_edits_bytes(&[edit], &EditOptions::default());
    assert!(matches!(
        refused,
        Err(DocxError::ProtectedDocument {
            kind: ProtectionKind::Comments,
            ..
        })
    ));

    // 4. sanitizing needs the protection lifted
    let clean = dir.file("clean.docx");
    let refused = doc.sanitize_save(&clean, &SanitizeOptions::default());
    assert!(matches!(
        refused,
        Err(DocxError::ProtectedDocument {
            kind: ProtectionKind::Comments,
            ..
        })
    ));
    assert!(!clean.exists());

    let outcome = doc.sanitize_save(&clean, &force()).unwrap();
    assert_eq!(std::fs::read(&src).unwrap(), commented);
    let bytes = std::fs::read(&clean).unwrap();
    let entries = names(&bytes);

    // properties, their relationships and overrides; the thumbnail is not asked for
    assert_eq!(
        outcome.removed_parts[..3],
        [
            "docProps/core.xml",
            "docProps/app.xml",
            "docProps/custom.xml"
        ]
    );
    let (types, root_rels) = (
        part(&bytes, "[Content_Types].xml"),
        part(&bytes, "_rels/.rels"),
    );
    assert!(!root_rels.contains("properties"));
    assert!(root_rels.contains("docProps/thumbnail.jpeg") && root_rels.contains("officeDocument"));
    assert!(
        !types.contains("docProps") && !types.contains("comments") && !types.contains("people")
    );
    assert!(entries.iter().any(|n| n == "docProps/thumbnail.jpeg"));

    // comments and people
    assert_eq!(outcome.removed_comments, 2);
    assert!(
        !entries.iter().any(|n| n.contains("comments")
            || n.contains("people")
            || n.ends_with("core.xml")
            || n.ends_with("app.xml")
            || n.ends_with("custom.xml")),
        "{entries:?}"
    );
    let main_rels = part(&bytes, "word/_rels/document.xml.rels");
    assert!(!main_rels.contains("comments.xml") && !main_rels.contains("people"));
    assert!(main_rels.contains("https://example.com/comments"));
    let main = part(&bytes, "word/document.xml");
    assert!(!main.contains("comment"), "{main}");

    // revision save ids
    assert_eq!(outcome.stripped_rsid_parts, 4);
    for name in entries.iter().filter(|n| n.ends_with(".xml")) {
        assert!(!part(&bytes, name).contains("rsid"), "{name}");
    }
    let settings = part(&bytes, "word/settings.xml");
    assert_eq!(
        settings,
        format!(r#"{HEAD}<w:settings {W}><w:zoom w:percent="100"/></w:settings>"#)
    );

    // hidden text in the body and the header; the field keeps its delimiters
    assert_eq!(outcome.removed_hidden_runs, 4);
    let header = part(&bytes, "word/header1.xml");
    for secret in ["내부 메모", "숨김필드", "스타일로 숨긴 문단", "초안 v3"] {
        assert!(
            !main.contains(secret) && !header.contains(secret),
            "{secret}"
        );
    }
    assert!(main.contains(
        r#"<w:r><w:rPr><w:vanish/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2026-12-07</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    ));
    assert_eq!(
        header,
        format!("{HEAD}<w:hdr {W}><w:p><w:r><w:t>BiteFoundry 비밀문서</w:t></w:r></w:p></w:hdr>")
    );

    // the tracked row is accepted, and the result reopens with the visible text as it was
    assert_eq!(outcome.accepted_revisions, 1);
    let reopened = DocxDocument::open(&clean).unwrap();
    assert!(reopened.protection().is_none());
    assert!(reopened.revisions().is_empty());
    assert!(reopened.comments().is_empty());
    assert_eq!(
        paragraphs(reopened.blocks()),
        [
            "제1조 (목적) 본 계약은 갑과 을의 권리와 의무를 정한다.",
            "제2조 (비밀유지) 2026-12-07",
            "보이는 주석",
            ARTICLE_3,
        ]
    );
    let Some(BodyBlock::Table(table)) = reopened.blocks().get(4) else {
        panic!("the table is gone");
    };
    assert_eq!(table.rows.len(), 1);
    assert!(main.contains("납품 단가 1,000원") && !main.contains("위약금 조항"));
    let headers = &reopened.page_setup().header_refs;
    assert_eq!(paragraphs(&headers[0].blocks), ["BiteFoundry 비밀문서"]);
}

#[test]
fn defaults_never_strip_signatures_thumbnails_or_web_hidden_text() {
    let opts = SanitizeOptions::default();
    assert!(!opts.strip_signatures && !opts.force_unprotect);
    assert!(!opts.remove_thumbnail && !opts.remove_web_hidden);
    assert!(opts.remove_properties && opts.remove_rsids && opts.remove_hidden_text);
    assert!(opts.remove_comments && opts.accept_revisions);
}

#[test]
fn web_hidden_text_stays_unless_asked_for() {
    let body = r#"<w:p><w:r><w:t>목차 </w:t></w:r><w:r><w:rPr><w:webHidden/></w:rPr><w:t>12쪽</w:t></w:r><w:r><w:rPr><w:webHidden w:val="false"/></w:rPr><w:t>부록</w:t></w:r></w:p>"#;
    let doc = open(package(&Fixture {
        body,
        ..Fixture::default()
    }));
    let (bytes, outcome) = doc.sanitize_bytes(&SanitizeOptions::default()).unwrap();
    assert_eq!(outcome.removed_hidden_runs, 0);
    assert!(part(&bytes, "word/document.xml").contains(body));

    let opts = SanitizeOptions {
        remove_web_hidden: true,
        ..SanitizeOptions::default()
    };
    let (bytes, outcome) = doc.sanitize_bytes(&opts).unwrap();
    assert_eq!(outcome.removed_hidden_runs, 1);
    let main = part(&bytes, "word/document.xml");
    assert!(!main.contains("12쪽"));
    assert!(main.contains("목차 ") && main.contains("부록"));
}

#[test]
fn hidden_runs_keep_drawings_and_note_references() {
    let body = r#"<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>비밀</w:t><w:tab/><w:br/><w:footnoteReference w:id="2"/></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"/></w:drawing><w:t>캡션</w:t></w:r><w:r><w:t>본문</w:t><w:commentReference w:id="9"/></w:r></w:p>"#;
    let doc = open(package(&Fixture {
        body,
        ..Fixture::default()
    }));
    let (bytes, outcome) = doc.sanitize_bytes(&SanitizeOptions::default()).unwrap();
    assert_eq!(outcome.removed_hidden_runs, 2);
    assert!(part(&bytes, "word/document.xml").contains(
        r#"<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="2"/></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"/></w:drawing></w:r><w:r><w:t>본문</w:t></w:r></w:p>"#
    ));
}

#[test]
fn relocated_core_properties_are_found_by_relationship_type() {
    let decoy = (
        "docProps/core.xml",
        format!("{REL}/customXml"),
        "application/xml",
        "<data>core.xml by name only</data>",
    );
    let doc = open(package(&Fixture {
        body: "<w:p><w:r><w:t>본문</w:t></w:r></w:p>",
        root: vec![core("docProps/customCore.xml"), decoy],
        ..Fixture::default()
    }));
    let (bytes, outcome) = doc.sanitize_bytes(&SanitizeOptions::default()).unwrap();
    assert_eq!(outcome.removed_parts, ["docProps/customCore.xml"]);
    let entries = names(&bytes);
    assert!(!entries.iter().any(|n| n == "docProps/customCore.xml"));
    assert!(entries.iter().any(|n| n == "docProps/core.xml"));
    let (types, rels) = (
        part(&bytes, "[Content_Types].xml"),
        part(&bytes, "_rels/.rels"),
    );
    assert!(!types.contains("customCore") && !rels.contains("customCore"));
    assert!(types.contains("/docProps/core.xml") && rels.contains(r#"Target="docProps/core.xml""#));
    open(bytes);
}

#[test]
fn thumbnail_goes_only_when_asked_for() {
    let doc = open(contract());
    let opts = SanitizeOptions {
        remove_thumbnail: true,
        ..force()
    };
    let (bytes, outcome) = doc.sanitize_bytes(&opts).unwrap();
    assert!(outcome
        .removed_parts
        .iter()
        .any(|p| p == "docProps/thumbnail.jpeg"));
    assert!(!names(&bytes).iter().any(|n| n.contains("thumbnail")));
    assert!(!part(&bytes, "_rels/.rels").contains("thumbnail"));
}

#[test]
fn signed_document_is_refused_unless_signatures_are_stripped() {
    let doc = open(package(&Fixture {
        body: &hidden("서명 전 메모"),
        root: vec![core("docProps/core.xml")],
        signed: true,
        ..Fixture::default()
    }));
    let refused = doc.sanitize_bytes(&SanitizeOptions::default());
    assert!(matches!(
        refused,
        Err(DocxError::Opc(OpcError::DigitallySigned(_)))
    ));

    let opts = SanitizeOptions {
        strip_signatures: true,
        ..SanitizeOptions::default()
    };
    let (bytes, _) = doc.sanitize_bytes(&opts).unwrap();
    assert!(!names(&bytes)
        .iter()
        .any(|n| n.contains("_xmlsignatures") || n.contains("docProps")));
    let rels = part(&bytes, "_rels/.rels");
    assert!(!rels.contains("digital-signature") && !rels.contains("core-properties"));
    assert!(!open(bytes).outline().digitally_signed);
}

#[test]
fn unsupported_revision_fails_without_writing_the_destination() {
    let dir = Dir::new("unsupported");
    let body = format!(
        r#"<w:p><w:pPr><w:numPr><w:ins w:id="2" {BY}/><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>항목</w:t></w:r></w:p>"#
    );
    let src = dir.file("src.docx");
    let source = package(&Fixture {
        body: &body,
        root: vec![core("docProps/core.xml")],
        ..Fixture::default()
    });
    std::fs::write(&src, &source).unwrap();
    let doc = DocxDocument::open(&src).unwrap();

    let dst = dir.file("clean.docx");
    let fresh = doc.sanitize_save(&dst, &SanitizeOptions::default());
    let Err(DocxError::InvalidEdit(message)) = fresh else {
        panic!("expected a refusal");
    };
    assert_eq!(
        message,
        "cannot fully sanitize word/document.xml: 1 unsupported revision(s) remain"
    );
    assert!(!dst.exists());

    // an existing destination is left as it was
    std::fs::write(&dst, b"earlier output").unwrap();
    assert!(doc
        .sanitize_save(&dst, &SanitizeOptions::default())
        .is_err());
    assert_eq!(std::fs::read(&dst).unwrap(), b"earlier output");
    assert_eq!(std::fs::read(&src).unwrap(), source);

    // leaving revisions alone is a choice the caller can make
    let opts = SanitizeOptions {
        accept_revisions: false,
        ..SanitizeOptions::default()
    };
    let outcome = doc.sanitize_save(&dst, &opts).unwrap();
    assert_eq!(outcome.accepted_revisions, 0);
    assert!(part(&std::fs::read(&dst).unwrap(), "word/document.xml").contains("<w:ins "));
}

#[test]
fn same_file_is_refused_without_touching_the_source() {
    let dir = Dir::new("same-file");
    let src = dir.file("contract.docx");
    let source = contract();
    std::fs::write(&src, &source).unwrap();
    let doc = DocxDocument::open(&src).unwrap();
    for dst in [src.clone(), dir.0.join(".").join("contract.docx")] {
        let refused = doc.sanitize_save(&dst, &force());
        assert!(matches!(refused, Err(DocxError::SameSourceAndOutput(_))));
    }
    assert_eq!(std::fs::read(&src).unwrap(), source);
}

#[test]
fn protection_allows_only_what_the_restriction_allows() {
    let protected = |edit: &str, body: &str| {
        let settings = format!(r#"<w:documentProtection w:edit="{edit}" w:enforcement="1"/>"#);
        open(package(&Fixture {
            body,
            settings: &settings,
            ..Fixture::default()
        }))
    };
    let kind = |result: Result<_, DocxError>| match result {
        Err(DocxError::ProtectedDocument { kind, .. }) => Some(kind),
        Err(other) => panic!("{other}"),
        Ok((_, _)) => None,
    };
    let none = SanitizeOptions {
        remove_properties: false,
        remove_rsids: false,
        remove_hidden_text: false,
        remove_comments: false,
        accept_revisions: false,
        ..SanitizeOptions::default()
    };
    let comments_only = SanitizeOptions {
        remove_comments: true,
        ..none.clone()
    };
    let body = r#"<w:p w:rsidR="00A1B2C3"><w:commentRangeStart w:id="0"/><w:r><w:t>본문</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>"#;

    for edit in ["readOnly", "forms"] {
        let doc = protected(edit, body);
        assert!(kind(doc.sanitize_bytes(&none)).is_some(), "{edit}");
        assert!(kind(doc.sanitize_bytes(&force())).is_none(), "{edit}");
    }

    // comments: removing comments is the one thing allowed, and the protection stays
    let doc = protected("comments", body);
    let (bytes, _) = doc.sanitize_bytes(&comments_only).unwrap();
    let main = part(&bytes, "word/document.xml");
    assert!(main.contains(r#"<w:p w:rsidR="00A1B2C3"><w:r><w:t>본문</w:t></w:r></w:p>"#));
    assert!(part(&bytes, "word/settings.xml").contains("documentProtection"));
    for beyond in [
        SanitizeOptions {
            remove_rsids: true,
            ..comments_only.clone()
        },
        SanitizeOptions {
            remove_properties: true,
            ..comments_only.clone()
        },
        SanitizeOptions {
            accept_revisions: true,
            ..comments_only.clone()
        },
    ] {
        assert_eq!(
            kind(doc.sanitize_bytes(&beyond)),
            Some(ProtectionKind::Comments)
        );
    }

    // trackedChanges: nothing that changes the text untracked
    let doc = protected("trackedChanges", body);
    let metadata = SanitizeOptions {
        remove_properties: true,
        remove_rsids: true,
        ..comments_only.clone()
    };
    assert!(kind(doc.sanitize_bytes(&metadata)).is_none());
    let accept = SanitizeOptions {
        accept_revisions: true,
        ..none.clone()
    };
    assert_eq!(
        kind(doc.sanitize_bytes(&accept)),
        Some(ProtectionKind::TrackedChanges)
    );

    // not enforced: no restriction
    let settings = r#"<w:documentProtection w:edit="readOnly" w:enforcement="0"/>"#;
    let doc = open(package(&Fixture {
        body,
        settings,
        ..Fixture::default()
    }));
    assert!(kind(doc.sanitize_bytes(&SanitizeOptions::default())).is_none());
}

#[test]
fn a_clean_document_comes_back_byte_identical() {
    let source = package(&Fixture {
        body: "<w:p><w:r><w:t>본문</w:t></w:r></w:p>",
        ..Fixture::default()
    });
    let opts = SanitizeOptions {
        remove_rsids: false,
        ..SanitizeOptions::default()
    };
    let (bytes, outcome) = open(source.clone()).sanitize_bytes(&opts).unwrap();
    assert_eq!(outcome, Default::default());
    for name in names(&source) {
        assert_eq!(part(&bytes, &name), part(&source, &name), "{name}");
    }
}
