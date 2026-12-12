//! v0.5.0: annotated Markdown rendering of `/body`, one paragraph, one table and one cell. The
//! golden fixture is shared with `bitefoundry-opc` and only read.

use bitefoundry_docx::{
    DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, ListKind, ListSpec,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::{Path, PathBuf};

const DOC: &str = "word/document.xml";
const RELS: &str = "word/_rels/document.xml.rels";
const NUMBERING: &str = "word/numbering.xml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006";

fn fixture() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../bitefoundry-opc/tests/fixtures/contract_kr.docx")
}

fn md(doc: &DocxDocument, path: &str) -> String {
    doc.to_annotated_markdown(&DocTarget::parse(path).unwrap())
        .unwrap()
}

fn p(inner: &str) -> String {
    format!("<w:p>{inner}</w:p>")
}

fn r(props: &str, text: &str) -> String {
    format!(r#"<w:r><w:rPr>{props}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn tc(inner: &str) -> String {
    format!("<w:tc>{inner}</w:tc>")
}

fn list(path: &str, kind: ListKind, level: u8) -> DocEdit {
    let list = Some(ListSpec {
        kind,
        level,
        num_id: None,
        start_override: None,
    });
    let path = path.to_string();
    DocEdit::SetParagraphList { path, list }
}

/// `contract_kr.docx` (keeping its comment `30`) with a body exercising every construct, a link
/// and an image relationship, three lists, and a resolved reply thread on the comment.
fn rich() -> DocxDocument {
    let link = format!(
        r#"<w:hyperlink xmlns:r="{REL}" r:id="rIdLink">{}</w:hyperlink>"#,
        r("", "약관 (terms)")
    );
    let image = format!(
        r#"<w:r><w:drawing><wp:inline xmlns:wp="{DML}/wordprocessingDrawing"><wp:extent cx="5" cy="6"/><wp:docPr id="1" name="로고"/><a:graphic xmlns:a="{DML}/main"><a:graphicData uri="{DML}/picture"><pic:pic xmlns:pic="{DML}/picture"><pic:blipFill><a:blip xmlns:r="{REL}" r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
    );
    let redline = [
        r#"<w:commentRangeStart w:id="30"/>"#,
        &r("", "지급 기한은 "),
        r#"<w:del w:id="21" w:author="이검토"><w:r><w:delText>30일</w:delText></w:r></w:del>"#,
        r#"<w:ins w:id="20" w:author="김법무"><w:r><w:t>15일</w:t></w:r></w:ins>"#,
        r#"<w:ins w:id="22"><w:r><w:t>[net]</w:t></w:r></w:ins>"#,
        r#"<w:commentRangeEnd w:id="30"/><w:r><w:commentReference w:id="30"/></w:r>"#,
    ];
    let table = [
        "<w:tbl><w:tr>",
        &tc(&p(&r("", "항목|key"))),
        &tc(&p(&r("<w:b/>", "값"))),
        "</w:tr><w:tr>",
        &tc(&p(&r("", "a*b"))),
        &tc(&(p(&(r("", "첫 줄") + "<w:r><w:tab/><w:br/></w:r>")) + &p(&r("", "둘째 줄")))),
        "</w:tr></w:tbl>",
    ];
    let body = [
        p(&(r#"<w:pPr><w:outlineLvl w:val="0"/></w:pPr>"#.to_string() + &r("", "제1조 Scope"))),
        p(&[
            r("<w:b/>", "굵게 "),
            r("<w:b/>", "*bold*"),
            r("<w:i/>", "기울임"),
            r("<w:strike/>", "취소"),
            r(r#"<w:vertAlign w:val="superscript"/>"#, "2"),
            r(r#"<w:vertAlign w:val="subscript"/>"#, "n"),
            link,
        ]
        .concat()),
        p(&r("", "글머리 bullet")),
        p(&r("", "하위 nested")),
        p(&r("", "첫째 first")),
        p(&r("", "가나다 ganada")),
        p(&redline.concat()),
        p(&[
            r#"<w:pPr><w:pageBreakBefore/><w:outlineLvl w:val="8"/></w:pPr>"#,
            &image,
            "<w:r><w:tab/><w:t>a_b</w:t><w:br/><w:t>c</w:t></w:r>",
        ]
        .concat()),
        table.concat(),
        p(r#"<w:r><w:t>앞</w:t><w:br w:type="page"/><w:t>뒤</w:t></w:r>"#),
    ]
    .concat();
    let main = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>"#
    );
    let package = OpcPackage::open(fixture()).unwrap();
    let rels = String::from_utf8(package.read_part(RELS).unwrap()).unwrap();
    let added = format!(
        r#"<Relationship Id="rIdLink" Type="{REL}/hyperlink" Target="https://example.com/a b" TargetMode="External"/><Relationship Id="rIdImg" Type="{REL}/image" Target="media/logo.png"/></Relationships>"#
    );
    let rels = rels.replace("</Relationships>", &added);
    let mut patch = PackagePatch::default();
    patch.replace(DOC, main.into_bytes());
    patch.replace(RELS, rels.into_bytes());
    // The fixture's self-closing `<w:numbering/>` cannot take list edits; give it an end tag.
    patch.replace(
        NUMBERING,
        format!("<w:numbering {NS}></w:numbering>").into_bytes(),
    );
    let bytes = package.save_patched_to_bytes(&patch).unwrap();
    let doc = DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap();
    let edits = [
        list("/body/p[3]", ListKind::Bullet, 0),
        list("/body/p[4]", ListKind::Bullet, 1),
        list("/body/p[5]", ListKind::Decimal, 0),
        list("/body/p[6]", ListKind::Ganada, 0),
        DocEdit::ReplyComment {
            parent_id: "30".to_string(),
            text: "확인했습니다".to_string(),
        },
        DocEdit::ResolveComment {
            id: "30".to_string(),
            resolved: true,
        },
    ];
    let opts = EditOptions {
        author: "최대리".to_string(),
        ..EditOptions::default()
    };
    let (bytes, _) = doc.apply_edits_bytes(&edits, &opts).unwrap();
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

#[test]
fn body_renders_every_construct() {
    assert_eq!(md(&rich(), "/body"), [
        r#"# 제1조 Scope <!-- /body/p[1] -->"#,
        "",
        r#"**굵게 \*bold\****기울임*~~취소~~<sup>2</sup><sub>n</sub>[약관 (terms)](https://example.com/a%20b) <!-- /body/p[2] -->"#,
        "",
        r#"- 글머리 bullet <!-- /body/p[3] -->"#,
        "",
        r#"  - 하위 nested <!-- /body/p[4] -->"#,
        "",
        r#"1. 첫째 first <!-- /body/p[5] -->"#,
        "",
        r#"가. 가나다 ganada <!-- /body/p[6] -->"#,
        "",
        r#"지급 기한은 [-이검토: 30일][+김법무: 15일][+\[net\]] [^c30] [^c31] <!-- /body/p[7] -->"#,
        "",
        r#"---"#,
        r#"###### ![로고](word/media/logo.png)    a\_b  "#,
        r#"c <!-- /body/p[8] -->"#,
        "",
        r#"<!-- /body/tbl[1] -->"#,
        r#"| 항목\|key | **값** |"#,
        r#"| --- | --- |"#,
        r#"| a\*b | 첫 줄 <br><br>둘째 줄 |"#,
        "",
        r#"앞"#,
        r#"---"#,
        r#"뒤 <!-- /body/p[9] -->"#,
        "",
        r#"## Comments"#,
        r#"[^c30]: 박PM: 재무팀 승인 완료 (resolved)"#,
        r#"  [^c31]: 최대리: 확인했습니다"#,
    ]
    .join("
"));
}

#[test]
fn a_paragraph_target_renders_only_that_paragraph() {
    assert_eq!(
        md(&rich(), "/body/p[2]"),
        r#"**굵게 \*bold\****기울임*~~취소~~<sup>2</sup><sub>n</sub>[약관 (terms)](https://example.com/a%20b) <!-- /body/p[2] -->"#
    );
    assert_eq!(md(&rich(), "/body/p[7]"), [
        r#"지급 기한은 [-이검토: 30일][+김법무: 15일][+\[net\]] [^c30] [^c31] <!-- /body/p[7] -->"#,
        "",
        r#"## Comments"#,
        r#"[^c30]: 박PM: 재무팀 승인 완료 (resolved)"#,
        r#"  [^c31]: 최대리: 확인했습니다"#,
    ]
    .join("
"));
}

#[test]
fn a_table_target_renders_only_that_table() {
    assert_eq!(
        md(&rich(), "/body/tbl[1]"),
        [
            r#"<!-- /body/tbl[1] -->"#,
            r#"| 항목\|key | **값** |"#,
            r#"| --- | --- |"#,
            r#"| a\*b | 첫 줄 <br><br>둘째 줄 |"#,
        ]
        .join(
            "
"
        )
    );
}

#[test]
fn a_cell_target_renders_only_that_cell() {
    assert_eq!(
        md(&rich(), "/body/tbl[1]/tr[1]/tc[2]"),
        "<!-- /body/tbl[1]/tr[1]/tc[2] -->

**값** <!-- /body/tbl[1]/tr[1]/tc[2]/p[1] -->"
    );
    assert_eq!(
        md(&rich(), "/body/tbl[1]/tr[2]/tc[2]"),
        "<!-- /body/tbl[1]/tr[2]/tc[2] -->

첫 줄      
 <!-- /body/tbl[1]/tr[2]/tc[2]/p[1] -->

둘째 줄 <!-- /body/tbl[1]/tr[2]/tc[2]/p[2] -->"
    );
}

#[test]
fn shipped_contract_shows_anchors_redlines_and_comment_30() {
    let doc = DocxDocument::open(fixture()).unwrap();
    assert_eq!(
        md(&doc, "/body"),
        [
            r#"본 계약은 **{{회사**명}}*과(와) 체결합니다.* <!-- /body/p[1] -->"#,
            "",
            r#"지급 기한은 [-이검토: 30일][+김법무: 15일] 이내입니다. [^c30] <!-- /body/p[2] -->"#,
            "",
            r#"경계 테스트: {{경계[+김법무: 토큰}}] <!-- /body/p[3] -->"#,
            "",
            r#"<!-- /body/tbl[1] -->"#,
            r#"| 대표자 | **{{대표**자}} |"#,
            r#"| --- | --- |"#,
            "",
            r#"<!-- /body/p[4] -->"#,
            "",
            r#"## Comments"#,
            r#"[^c30]: 박PM: 재무팀 승인 완료"#,
        ]
        .join(
            "
"
        )
    );
    assert_eq!(
        md(&doc, "/body/p[2]"),
        [
            r#"지급 기한은 [-이검토: 30일][+김법무: 15일] 이내입니다. [^c30] <!-- /body/p[2] -->"#,
            "",
            r#"## Comments"#,
            r#"[^c30]: 박PM: 재무팀 승인 완료"#,
        ]
        .join(
            "
"
        )
    );
    assert_eq!(
        md(&doc, "/body/tbl[1]/tr[1]/tc[2]"),
        "<!-- /body/tbl[1]/tr[1]/tc[2] -->

**{{대표**자}} <!-- /body/tbl[1]/tr[1]/tc[2]/p[1] -->"
    );
}

#[test]
fn a_missing_target_is_an_error() {
    let doc = DocxDocument::open(fixture()).unwrap();
    let err = doc.to_annotated_markdown(&DocTarget::Paragraph(99));
    assert!(matches!(err, Err(DocxError::TargetNotFound(_))), "{err:?}");
}
