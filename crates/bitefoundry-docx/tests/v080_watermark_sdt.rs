//! v0.8.0 content controls (<w:sdt>) and text watermarks: control paths that leave paragraph
//! and table paths alone, value updates per control kind, locks, data binding and forms
//! protection, and watermarks spliced into headers without touching what they already hold.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent,
    ProtectionKind, SdtKind, SdtLock, SdtOption, SdtValue, StyledRunInput, WatermarkAction,
    WatermarkSpec,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const DOC_RELS: &str = "word/_rels/document.xml.rels";
const TYPES: &str = "[Content_Types].xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const R: &str = r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const W14: &str = r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
const DRAW: &str = r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture""#;
const VO: &str =
    r#"xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const PNG: [u8; 67] = [
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
    0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00, 0x01, 0x00, 0x00,
    0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE,
    0x42, 0x60, 0x82,
];

/// A package whose <w:document {root_ns}> holds body, whose main part has the relationships
/// rels, and which carries the extra parts as written.
fn package(root_ns: &str, body: &str, rels: &str, extra: &[(&str, Vec<u8>)]) -> Vec<u8> {
    let mut overrides = String::new();
    for (name, _) in extra {
        let kind = ["header", "settings"]
            .into_iter()
            .find(|k| name.starts_with(&format!("word/{k}")));
        if let Some(kind) = kind {
            overrides.push_str(&format!(
                r#"<Override PartName="/{name}" ContentType="{CT}.{kind}+xml"/>"#
            ));
        }
    }
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>{overrides}</Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {root_ns}><w:body>{body}</w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        (TYPES, types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        (DOC_RELS, rels.as_bytes()),
        (DOC, main.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(n, x)| (*n, x.as_slice())));
    let package = OpcPackage::create(&parts).unwrap();
    package
        .save_patched_to_bytes(&PackagePatch::default())
        .unwrap()
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn try_apply(doc: &DocxDocument, edits: &[DocEdit]) -> Result<Vec<u8>, DocxError> {
    let (bytes, outcome) = doc.apply_edits_bytes(edits, &EditOptions::default())?;
    assert_eq!(outcome.applied, edits.len());
    Ok(bytes)
}

fn apply(doc: &DocxDocument, edit: DocEdit) -> Vec<u8> {
    try_apply(doc, &[edit]).unwrap()
}

/// The text of part name, or None when the package has no such part.
fn part(bytes: &[u8], name: &str) -> Option<String> {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package
        .has_part(name)
        .then(|| String::from_utf8(package.read_part(name).unwrap()).unwrap())
}

fn rel(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

// ---- content controls ----

const CUSTOMER: &str = r#"<w:sdt><w:sdtPr><w:alias w:val="고객명"/><w:tag w:val="customer"/><w:id w:val="101"/><w:placeholder><w:docPart w:val="DefaultPlaceholder_1"/></w:placeholder><w:showingPlcHdr/><w:text/></w:sdtPr><w:sdtContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/><w:b/></w:rPr><w:t>Click here</w:t></w:r><w:r><w:rPr><w:rStyle w:val="PlaceholderText"/></w:rPr><w:t xml:space="preserve"> to enter text.</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
const AGREE: &str = r#"<w:sdt><w:sdtPr><w:tag w:val="agree"/><w:id w:val="102"/><w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr><w:sdtContent><w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/></w:rPr><w:t>☐</w:t></w:r></w:sdtContent></w:sdt>"#;
const GRADE: &str = r#"<w:sdt><w:sdtPr><w:tag w:val="grade"/><w:id w:val="103"/><w:dropDownList><w:listItem w:displayText="골드 등급" w:value="gold"/><w:listItem w:displayText="실버 등급" w:value="silver"/></w:dropDownList></w:sdtPr><w:sdtContent><w:r><w:rPr><w:i/></w:rPr><w:t>실버 등급</w:t></w:r></w:sdtContent></w:sdt>"#;
const SIGNED: &str = r#"<w:sdt><w:sdtPr><w:tag w:val="signed"/><w:id w:val="104"/><w:date w:fullDate="2026-01-02T00:00:00Z"><w:dateFormat w:val="yyyy-MM-dd"/><w:lid w:val="ko-KR"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date></w:sdtPr><w:sdtContent><w:p><w:r><w:t>2026-01-02</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
const LOCKED: &str = r#"<w:sdt><w:sdtPr><w:tag w:val="locked"/><w:id w:val="105"/><w:lock w:val="contentLocked"/><w:text/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>고정</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
const BOUND: &str = r#"<w:sdt><w:sdtPr><w:tag w:val="bound"/><w:id w:val="106"/><w:dataBinding w:xpath="/root/name" w:storeItemID="{11111111-2222-3333-4444-555555555555}"/><w:text/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>연결됨</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
const CITY: &str = r#"<w:sdt><w:sdtPr><w:tag w:val="city"/><w:id w:val="107"/><w:comboBox><w:listItem w:displayText="서울" w:value="seoul"/></w:comboBox></w:sdtPr><w:sdtContent><w:r><w:t>서울</w:t></w:r></w:sdtContent></w:sdt>"#;

/// Three body paragraphs and a table around a block control, two controls inside a paragraph,
/// one inside a table cell, a locked one, a data-bound one and a combo box.
fn form_body() -> String {
    let p2 = format!(
        r#"<w:p><w:r><w:t xml:space="preserve">동의: </w:t></w:r>{AGREE}<w:r><w:t xml:space="preserve"> 등급: </w:t></w:r>{GRADE}</w:p>"#
    );
    let table = format!(
        "<w:tbl><w:tr><w:tc>{}</w:tc><w:tc>{SIGNED}{}</w:tc></w:tr></w:tbl>",
        para("계약일"),
        para("비고")
    );
    let p4 = format!(r#"<w:p><w:r><w:t xml:space="preserve">도시: </w:t></w:r>{CITY}</w:p>"#);
    format!(
        "{}{CUSTOMER}{p2}{table}{}{LOCKED}{BOUND}{p4}<w:sectPr/>",
        para("첫 문단"),
        para("끝 문단")
    )
}

fn form() -> DocxDocument {
    open(package(&format!("{W} {W14}"), &form_body(), "", &[]))
}

fn set(selector: &str, value: SdtValue) -> DocEdit {
    DocEdit::SetSdtValue {
        selector: selector.to_string(),
        value,
    }
}

fn block_paths(doc: &DocxDocument) -> Vec<String> {
    let path = |b: &BodyBlock| match b {
        BodyBlock::Paragraph(p) => p.path.clone(),
        BodyBlock::Table(t) => t.path.clone(),
    };
    doc.blocks().iter().map(path).collect()
}

fn paragraph_text(doc: &DocxDocument, path: &str) -> String {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p.text,
        other => panic!("{path} is not a paragraph: {other:?}"),
    }
}

fn targets(doc: &DocxDocument) -> Vec<&str> {
    doc.sdts().iter().map(|s| s.target.as_str()).collect()
}

/// The control whose <w:tag> is tag, as the document reports it.
fn control<'d>(doc: &'d DocxDocument, tag: &str) -> &'d bitefoundry_docx::SdtControl {
    let found = doc.sdts().iter().find(|s| s.tag.as_deref() == Some(tag));
    found.unwrap_or_else(|| panic!("no control tagged {tag}"))
}

/// Asserts that after is before with exactly the source of one control (old) changed, and
/// returns what that control's source became.
fn changed_control<'a>(before: &str, after: &'a str, old: &str) -> &'a str {
    let (head, tail) = before.split_once(old).unwrap();
    assert!(after.starts_with(head), "markup before the control changed");
    assert!(after.ends_with(tail), "markup after the control changed");
    &after[head.len()..after.len() - tail.len()]
}

const SDT_PATHS: [&str; 7] = [
    "/body/sdt[1]",
    "/body/p[3]/sdt[1]",
    "/body/p[3]/sdt[2]",
    "/body/tbl[1]/tr[1]/tc[2]/sdt[1]",
    "/body/sdt[2]",
    "/body/sdt[3]",
    "/body/p[7]/sdt[1]",
];
const BLOCK_PATHS: [&str; 8] = [
    "/body/p[1]",
    "/body/p[2]",
    "/body/p[3]",
    "/body/tbl[1]",
    "/body/p[4]",
    "/body/p[5]",
    "/body/p[6]",
    "/body/p[7]",
];

#[test]
fn controls_have_their_own_paths_and_block_controls_are_transparent_to_paragraph_paths() {
    let doc = form();
    assert_eq!(block_paths(&doc), BLOCK_PATHS);
    assert_eq!(doc.outline().body_paragraph_count, 7);
    assert_eq!(doc.outline().table_count, 1);
    assert_eq!(paragraph_text(&doc, "/body/p[1]"), "첫 문단");
    // the paragraph a block control holds counts as a body paragraph
    assert_eq!(
        paragraph_text(&doc, "/body/p[2]"),
        "Click here to enter text."
    );
    assert_eq!(paragraph_text(&doc, "/body/p[4]"), "끝 문단");
    // and the one a control of a cell holds counts as a paragraph of the cell
    assert_eq!(
        paragraph_text(&doc, "/body/tbl[1]/tr[1]/tc[2]/p[1]"),
        "2026-01-02"
    );
    assert_eq!(
        paragraph_text(&doc, "/body/tbl[1]/tr[1]/tc[2]/p[2]"),
        "비고"
    );
    assert_eq!(targets(&doc), SDT_PATHS);

    let bytes = try_apply(
        &doc,
        &[
            set("/body/sdt[1]", SdtValue::Text("홍길동".into())),
            set("/body/p[3]/sdt[1]", SdtValue::Checkbox(true)),
            set(
                "/body/tbl[1]/tr[1]/tc[2]/sdt[1]",
                SdtValue::Date {
                    full_date: "2026-12-25".into(),
                    display_text: None,
                },
            ),
        ],
    )
    .unwrap();
    let after = open(bytes);
    assert_eq!(block_paths(&after), BLOCK_PATHS);
    assert_eq!(targets(&after), SDT_PATHS);
    assert_eq!(paragraph_text(&after, "/body/p[2]"), "홍길동");
    assert_eq!(paragraph_text(&after, "/body/p[4]"), "끝 문단");
    assert_eq!(
        paragraph_text(&after, "/body/tbl[1]/tr[1]/tc[2]/p[1]"),
        "2026-12-25"
    );
}

#[test]
fn reads_every_control_kind_with_its_state() {
    let doc = form();
    let customer = control(&doc, "customer");
    assert_eq!(customer.target, "/body/sdt[1]");
    assert_eq!(customer.id.as_deref(), Some("101"));
    assert_eq!(customer.alias.as_deref(), Some("고객명"));
    assert_eq!(customer.kind, SdtKind::PlainText);
    assert_eq!(customer.text, "Click here to enter text.");
    assert!(customer.showing_placeholder);
    assert_eq!(customer.lock, SdtLock::Unlocked);
    assert!(!customer.data_bound);
    assert_eq!(customer.section_index, 0);

    assert_eq!(
        control(&doc, "agree").kind,
        SdtKind::Checkbox {
            checked: false,
            checked_char: "☒".into(),
            unchecked_char: "☐".into(),
        }
    );
    assert_eq!(control(&doc, "agree").text, "☐");
    let option = |display: &str, value: &str| SdtOption {
        display_text: display.into(),
        value: value.into(),
    };
    assert_eq!(
        control(&doc, "grade").kind,
        SdtKind::Dropdown {
            options: vec![option("골드 등급", "gold"), option("실버 등급", "silver")],
            selected_value: Some("silver".into()),
        }
    );
    assert_eq!(
        control(&doc, "signed").kind,
        SdtKind::Date {
            full_date: Some("2026-01-02T00:00:00Z".into()),
            format: Some("yyyy-MM-dd".into()),
        }
    );
    assert_eq!(control(&doc, "signed").text, "2026-01-02");
    assert_eq!(control(&doc, "locked").lock, SdtLock::ContentLocked);
    assert!(control(&doc, "bound").data_bound);
}

#[test]
fn a_control_after_a_section_break_reports_its_section() {
    let body = format!(
        "<w:p><w:pPr><w:sectPr/></w:pPr>{AGREE}</w:p>{}{CUSTOMER}<w:sectPr/>",
        para("둘째 구역")
    );
    let doc = open(package(&format!("{W} {W14}"), &body, "", &[]));
    // the paragraph that carries the break is the last one of the first section
    assert_eq!(control(&doc, "agree").section_index, 0);
    assert_eq!(control(&doc, "customer").section_index, 1);
}

#[test]
fn checkbox_updates_its_state_and_its_glyph() {
    let doc = form();
    let before = part(doc.source_bytes(), DOC).unwrap();
    let bytes = apply(&doc, set("tag:agree", SdtValue::Checkbox(true)));
    let after = part(&bytes, DOC).unwrap();
    let now = changed_control(&before, &after, AGREE);
    let expected = AGREE
        .replace(
            r#"<w14:checked w14:val="0"/>"#,
            r#"<w14:checked w14:val="1"/>"#,
        )
        .replace("<w:t>☐</w:t>", r#"<w:t xml:space="preserve">☒</w:t>"#);
    assert_eq!(now, expected);

    let checked = open(bytes);
    assert!(matches!(
        control(&checked, "agree").kind,
        SdtKind::Checkbox { checked: true, .. }
    ));
    assert_eq!(control(&checked, "agree").text, "☒");
    let bytes = apply(&checked, set("id:102", SdtValue::Checkbox(false)));
    let back = part(&bytes, DOC).unwrap();
    assert_eq!(
        changed_control(&before, &back, AGREE),
        AGREE.replace("<w:t>☐</w:t>", r#"<w:t xml:space="preserve">☐</w:t>"#)
    );
}

#[test]
fn a_checkbox_without_state_characters_uses_the_ballot_box_defaults() {
    let bare = r#"<w:sdt><w:sdtPr><w:tag w:val="bare"/><w14:checkbox/></w:sdtPr><w:sdtContent><w:r><w:t>?</w:t></w:r></w:sdtContent></w:sdt>"#;
    let body = format!("<w:p>{bare}</w:p><w:sectPr/>");
    let doc = open(package(&format!("{W} {W14}"), &body, "", &[]));
    let bytes = apply(&doc, set("tag:bare", SdtValue::Checkbox(true)));
    let after = part(&bytes, DOC).unwrap();
    assert!(after.contains(r#"<w14:checkbox><w14:checked w14:val="1"/></w14:checkbox>"#));
    assert_eq!(control(&open(bytes), "bare").text, "\u{2611}");
}

#[test]
fn dropdown_shows_the_display_text_of_the_chosen_item_and_rejects_unknown_items() {
    let doc = form();
    let before = part(doc.source_bytes(), DOC).unwrap();
    let bytes = apply(&doc, set("tag:grade", SdtValue::Dropdown("gold".into())));
    let after = part(&bytes, DOC).unwrap();
    let expected = GRADE
        .replace("<w:dropDownList>", r#"<w:dropDownList w:lastValue="gold">"#)
        .replace(
            "<w:t>실버 등급</w:t>",
            r#"<w:t xml:space="preserve">골드 등급</w:t>"#,
        );
    assert_eq!(changed_control(&before, &after, GRADE), expected);
    let chosen = open(bytes);
    assert_eq!(control(&chosen, "grade").text, "골드 등급");
    assert!(matches!(
        &control(&chosen, "grade").kind,
        SdtKind::Dropdown { selected_value: Some(v), .. } if v == "gold"
    ));
    // an item is also chosen by what it displays
    let by_display = apply(
        &chosen,
        set("tag:grade", SdtValue::Dropdown("실버 등급".into())),
    );
    assert!(part(&by_display, DOC)
        .unwrap()
        .contains(r#"<w:dropDownList w:lastValue="silver">"#));

    let unknown = try_apply(
        &doc,
        &[set("tag:grade", SdtValue::Dropdown("platinum".into()))],
    );
    let Err(DocxError::InvalidEdit(message)) = unknown else {
        panic!("an unknown list item must be refused");
    };
    assert!(message.contains("platinum") && message.contains("gold, silver"));

    // a combo box takes text that is not on its list
    let custom = apply(&doc, set("tag:city", SdtValue::Dropdown("부산".into())));
    assert_eq!(control(&open(custom), "city").text, "부산");
}

#[test]
fn date_updates_full_date_and_shows_it_in_the_control_format() {
    let doc = form();
    let before = part(doc.source_bytes(), DOC).unwrap();
    let date = |full: &str, display: Option<&str>| SdtValue::Date {
        full_date: full.into(),
        display_text: display.map(str::to_string),
    };
    let bytes = apply(&doc, set("tag:signed", date("2026-12-25", None)));
    let after = part(&bytes, DOC).unwrap();
    let expected = SIGNED
        .replace("2026-01-02T00:00:00Z", "2026-12-25T00:00:00Z")
        .replace(
            "<w:t>2026-01-02</w:t>",
            r#"<w:t xml:space="preserve">2026-12-25</w:t>"#,
        );
    assert_eq!(changed_control(&before, &after, SIGNED), expected);

    let shown = apply(
        &doc,
        set(
            "tag:signed",
            date("2027-03-01T09:30:00Z", Some("2027년 3월 1일")),
        ),
    );
    let shown = open(shown);
    assert_eq!(control(&shown, "signed").text, "2027년 3월 1일");
    assert_eq!(
        control(&shown, "signed").kind,
        SdtKind::Date {
            full_date: Some("2027-03-01T09:30:00Z".into()),
            format: Some("yyyy-MM-dd".into()),
        }
    );
    let bad = try_apply(&doc, &[set("tag:signed", date("25/12/2026", None))]);
    assert!(matches!(bad, Err(DocxError::InvalidEdit(_))));
}

#[test]
fn plain_text_replaces_the_prompt_and_keeps_run_and_paragraph_formatting() {
    let doc = form();
    let before = part(doc.source_bytes(), DOC).unwrap();
    let bytes = apply(
        &doc,
        set("tag:customer", SdtValue::Text("홍길동 & 김철수".into())),
    );
    let after = part(&bytes, DOC).unwrap();
    let expected = r#"<w:sdt><w:sdtPr><w:alias w:val="고객명"/><w:tag w:val="customer"/><w:id w:val="101"/><w:placeholder><w:docPart w:val="DefaultPlaceholder_1"/></w:placeholder><w:text/></w:sdtPr><w:sdtContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">홍길동 &amp; 김철수</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
    assert_eq!(changed_control(&before, &after, CUSTOMER), expected);
    let filled = open(bytes);
    assert!(!control(&filled, "customer").showing_placeholder);
    assert_eq!(control(&filled, "customer").text, "홍길동 & 김철수");
}

#[test]
fn an_empty_control_gets_a_run_for_its_value() {
    let block = r#"<w:sdt><w:sdtPr><w:tag w:val="block"/></w:sdtPr><w:sdtContent><w:p><w:pPr><w:jc w:val="right"/></w:pPr></w:p></w:sdtContent></w:sdt>"#;
    let inline =
        r#"<w:sdt><w:sdtPr><w:tag w:val="inline"/><w:text/></w:sdtPr><w:sdtContent/></w:sdt>"#;
    let body = format!("{block}<w:p>{inline}</w:p><w:sectPr/>");
    let doc = open(package(W, &body, "", &[]));
    assert_eq!(control(&doc, "block").kind, SdtKind::RichText);
    let bytes = try_apply(
        &doc,
        &[
            set("tag:block", SdtValue::Text("본문".into())),
            set("tag:inline", SdtValue::Text("한 줄".into())),
        ],
    )
    .unwrap();
    let after = part(&bytes, DOC).unwrap();
    assert!(after.contains(
        r#"<w:sdtContent><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t xml:space="preserve">본문</w:t></w:r></w:p></w:sdtContent>"#
    ));
    assert!(after.contains(
        r#"<w:sdtContent><w:r><w:t xml:space="preserve">한 줄</w:t></w:r></w:sdtContent>"#
    ));
    assert_eq!(block_paths(&open(bytes)), ["/body/p[1]", "/body/p[2]"]);
}

#[test]
fn locked_and_data_bound_controls_are_refused_and_nothing_is_written() {
    let doc = form();
    let source = doc.source_bytes().to_vec();
    let dir = std::env::temp_dir().join(format!("bf_sdt_refused_{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let dst = dir.join("out.docx");
    let save = |selector: &str| {
        let edit = set(selector, SdtValue::Text("변경".into()));
        doc.apply_edits_save(&dst, &[edit], &EditOptions::default())
    };

    let Err(DocxError::InvalidEdit(message)) = save("tag:locked") else {
        panic!("a content-locked control must be refused");
    };
    assert!(message.contains("/body/sdt[2]") && message.contains("locked"));
    let Err(DocxError::Unsupported(message)) = save("/body/sdt[3]") else {
        panic!("a data-bound control must be refused");
    };
    assert_eq!(
        message,
        "custom XML data-bound content control cannot be edited without updating its customXml store"
    );
    // one refused edit refuses the batch it is in
    let batch = [
        set("tag:customer", SdtValue::Text("홍길동".into())),
        set("tag:bound", SdtValue::Text("변경".into())),
    ];
    assert!(matches!(
        doc.apply_edits_save(&dst, &batch, &EditOptions::default()),
        Err(DocxError::Unsupported(_))
    ));
    assert!(!dst.exists(), "a refused edit must not write the output");
    assert_eq!(doc.source_bytes(), source);
    std::fs::remove_dir_all(&dir).unwrap();
}

#[test]
fn selectors_that_match_no_control_or_several_are_refused() {
    let body = format!("{LOCKED}{LOCKED}<w:sectPr/>");
    let doc = open(package(W, &body, "", &[]));
    let text = || SdtValue::Text("x".into());
    assert!(matches!(
        try_apply(&doc, &[set("tag:missing", text())]),
        Err(DocxError::TargetNotFound(_))
    ));
    assert!(matches!(
        try_apply(&doc, &[set("/body/sdt[3]", text())]),
        Err(DocxError::TargetNotFound(_))
    ));
    let Err(DocxError::InvalidEdit(message)) = try_apply(&doc, &[set("tag:locked", text())]) else {
        panic!("an ambiguous tag must be refused");
    };
    assert!(message.contains("/body/sdt[1], /body/sdt[2]"));
    // a value of the wrong kind
    let wrong = try_apply(&form(), &[set("tag:agree", SdtValue::Text("yes".into()))]);
    assert!(matches!(wrong, Err(DocxError::InvalidEdit(_))));
}

#[test]
fn forms_protection_lets_controls_be_filled_in_and_nothing_else() {
    let protection = r#"<w:documentProtection w:edit="forms" w:enforcement="1"/>"#;
    let settings =
        format!("{HEAD}<w:settings {W}><w:zoom w:percent=\"100\"/>{protection}</w:settings>");
    let doc = open(package(
        &format!("{W} {W14}"),
        &form_body(),
        &rel("rId9", "settings", "settings.xml"),
        &[("word/settings.xml", settings.clone().into_bytes())],
    ));
    assert_eq!(
        doc.protection().map(|p| p.kind),
        Some(ProtectionKind::Forms)
    );

    let fill = [
        set("tag:customer", SdtValue::Text("홍길동".into())),
        set("tag:agree", SdtValue::Checkbox(true)),
    ];
    let bytes = try_apply(&doc, &fill).unwrap();
    assert_eq!(part(&bytes, "word/settings.xml").unwrap(), settings);
    let filled = open(bytes);
    assert_eq!(control(&filled, "customer").text, "홍길동");
    assert_eq!(
        filled.protection().map(|p| (p.kind, p.enforced)),
        Some((ProtectionKind::Forms, true))
    );

    let rewrite = DocEdit::SetParagraph {
        path: "/body/p[1]".to_string(),
        runs: vec![StyledRunInput {
            text: "바꿈".to_string(),
            ..StyledRunInput::default()
        }],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    };
    let forms = |result: Result<Vec<u8>, DocxError>| {
        matches!(
            result,
            Err(DocxError::ProtectedDocument {
                kind: ProtectionKind::Forms,
                ..
            })
        )
    };
    assert!(forms(try_apply(&doc, std::slice::from_ref(&rewrite))));
    let mixed = [set("tag:agree", SdtValue::Checkbox(true)), rewrite];
    assert!(forms(try_apply(&doc, &mixed)));
    let mark = DocEdit::SetWatermark {
        section_index: None,
        action: WatermarkAction::Set(spec("대외비")),
    };
    assert!(forms(try_apply(&doc, &[mark])));
    // a locked control stays locked under forms protection
    let locked = try_apply(&doc, &[set("tag:locked", SdtValue::Text("x".into()))]);
    assert!(matches!(locked, Err(DocxError::InvalidEdit(_))));
}

// ---- watermarks ----

const H1: &str = "word/header1.xml";
const H2: &str = "word/header2.xml";
const H1_RELS: &str = "word/_rels/header1.xml.rels";
const H2_RELS: &str = "word/_rels/header2.xml.rels";
const MARK_ID: &str = "PowerPlusWaterMarkObject";

/// A logo, a line of text, a table and a page number, as a header might hold them.
const HEADER_INNER: &str = r#"<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="952500" cy="317500"/><wp:docPr id="1" name="logo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r><w:r><w:t xml:space="preserve"> 사내 문서</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>문서 번호</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>BF-001</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;

fn header(inner: &str) -> String {
    format!("{HEAD}<w:hdr {W} {R} {DRAW}>{inner}</w:hdr>")
}

/// The same header once a watermark has been set in it: the root also declares VML.
fn header_with_vml(inner: &str) -> String {
    format!("{HEAD}<w:hdr {W} {R} {DRAW} {VO}>{inner}</w:hdr>")
}

fn header_rels() -> String {
    format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}">{}</Relationships>"#,
        rel("rId1", "image", "media/logo.png")
    )
}

/// The parts of a header with a logo: the header, its relationships and the picture.
fn logo_header_parts() -> Vec<(&'static str, Vec<u8>)> {
    vec![
        (H1, header(HEADER_INNER).into_bytes()),
        (H1_RELS, header_rels().into_bytes()),
        ("word/media/logo.png", PNG.to_vec()),
    ]
}

/// One section whose default header is the logo header.
fn letterhead() -> DocxDocument {
    let body = format!(
        r#"{}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr>"#,
        para("본문")
    );
    open(package(
        &format!("{W} {R}"),
        &body,
        &rel("rId2", "header", "header1.xml"),
        &logo_header_parts(),
    ))
}

/// Two sections; the first refers to the logo header and the second inherits it.
fn two_sections() -> DocxDocument {
    let body = format!(
        r#"<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr><w:r><w:t>1구역</w:t></w:r></w:p>{}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#,
        para("2구역")
    );
    open(package(
        &format!("{W} {R}"),
        &body,
        &rel("rId2", "header", "header1.xml"),
        &logo_header_parts(),
    ))
}

fn spec(text: &str) -> WatermarkSpec {
    WatermarkSpec {
        text: text.to_string(),
        ..WatermarkSpec::default()
    }
}

fn mark(section_index: Option<usize>, spec: WatermarkSpec) -> DocEdit {
    DocEdit::SetWatermark {
        section_index,
        action: WatermarkAction::Set(spec),
    }
}

fn unmark(section_index: Option<usize>) -> DocEdit {
    DocEdit::SetWatermark {
        section_index,
        action: WatermarkAction::Clear,
    }
}

/// The watermark paragraph at the end of header xml, after checking that everything before
/// it is the header's own content, untouched.
fn mark_of<'x>(xml: &'x str, inner: &str) -> &'x str {
    let own = header_with_vml(inner);
    let own = own.strip_suffix("</w:hdr>").unwrap();
    assert!(xml.starts_with(own), "the header's own content changed");
    let added = xml[own.len()..].strip_suffix("</w:hdr>").unwrap();
    assert_eq!(xml.matches(MARK_ID).count(), 1);
    added
}

/// The paragraph path and text of every paragraph a header shows.
fn header_texts(doc: &DocxDocument, section: usize) -> Vec<String> {
    fn walk(blocks: &[BodyBlock], out: &mut Vec<String>) {
        for block in blocks {
            match block {
                BodyBlock::Paragraph(p) => out.push(p.text.clone()),
                BodyBlock::Table(t) => {
                    let cells = t.rows.iter().flat_map(|r| &r.cells);
                    cells.for_each(|c| walk(&c.blocks, out));
                }
            }
        }
    }
    let mut out = Vec::new();
    for header in &doc.sections()[section].header_refs {
        walk(&header.blocks, &mut out);
    }
    out
}

#[test]
fn setting_a_watermark_keeps_logo_text_table_and_page_field_verbatim() {
    let doc = letterhead();
    assert_eq!(doc.watermark(), None);
    let texts = header_texts(&doc, 0);
    let bytes = apply(&doc, mark(None, spec("대외비")));
    let xml = part(&bytes, H1).unwrap();
    let added = mark_of(&xml, HEADER_INNER);
    assert!(added.starts_with(
        r#"<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:pict><v:shapetype id="_x0000_t136" "#
    ));
    assert!(added.contains(
        r##"<v:shape id="PowerPlusWaterMarkObject357476642" o:spid="_x0000_s2049" type="#_x0000_t136" style="position:absolute;"##
    ));
    assert!(added.contains(
        ";rotation:315;z-index:-251658240;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin\""
    ));
    assert!(added.contains(
        r##" fillcolor="#C0C0C0" stroked="f"><v:fill opacity=".5"/><v:textpath style="font-family:&quot;Malgun Gothic&quot;;font-size:1pt" string="대외비"/></v:shape></w:pict></w:r></w:p>"##
    ));
    // the header's relationships, its picture and the main part are as they were
    assert_eq!(part(&bytes, H1_RELS).unwrap(), header_rels());
    assert_eq!(part(&bytes, DOC), part(doc.source_bytes(), DOC));
    assert_eq!(part(&bytes, H2), None);

    let marked = open(bytes);
    assert_eq!(
        marked.watermark(),
        Some(&WatermarkSpec {
            text: "대외비".into(),
            font: Some("Malgun Gothic".into()),
            color: Some("C0C0C0".into()),
            diagonal: true,
            semitransparent: true,
        })
    );
    // the watermark is a shape, not header text: the header reads as before plus one empty line
    let mut expected = texts;
    expected.push(String::new());
    assert_eq!(header_texts(&marked, 0), expected);
}

#[test]
fn replacing_and_clearing_a_watermark_leave_the_rest_of_the_header_alone() {
    let marked = open(apply(&letterhead(), mark(None, spec("대외비"))));
    let custom = WatermarkSpec {
        text: "사내한 <DRAFT>".into(),
        font: Some("Batang".into()),
        color: Some("ff0000".into()),
        diagonal: false,
        semitransparent: false,
    };
    let bytes = apply(&marked, mark(Some(0), custom.clone()));
    let xml = part(&bytes, H1).unwrap();
    let added = mark_of(&xml, HEADER_INNER);
    assert!(added.contains(";rotation:0;"));
    assert!(!added.contains("<v:fill"));
    assert!(added.contains(
        r##" fillcolor="#FF0000" stroked="f"><v:textpath style="font-family:&quot;Batang&quot;;font-size:1pt" string="사내한 &lt;DRAFT&gt;"/>"##
    ));
    let replaced = open(bytes);
    let read = WatermarkSpec {
        color: Some("FF0000".into()),
        ..custom
    };
    assert_eq!(replaced.watermark(), Some(&read));

    let cleared = apply(&replaced, unmark(None));
    assert_eq!(part(&cleared, H1).unwrap(), header_with_vml(HEADER_INNER));
    assert_eq!(part(&cleared, H1_RELS).unwrap(), header_rels());
    assert_eq!(open(cleared).watermark(), None);
    // clearing a header that has no watermark changes nothing
    let untouched = apply(&letterhead(), unmark(None));
    assert_eq!(part(&untouched, H1).unwrap(), header(HEADER_INNER));
}

/// A text watermark as Word writes it, in a Watermarks building-block control.
fn word_mark(text: &str) -> String {
    format!(
        r##"<w:sdt><w:sdtPr><w:id w:val="-1"/><w:docPartObj><w:docPartGallery w:val="Watermarks"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:r><w:rPr><w:noProof/></w:rPr><w:pict><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" path="m@7,l@8,m@5,21600l@6,21600e"><v:textpath on="t" fitshape="t"/></v:shapetype><v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s1025" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:412.4pt;height:247.45pt;rotation:315;z-index:-251657216" o:allowincell="f" fillcolor="silver" stroked="f"><v:fill opacity=".5"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="{text}"/></v:shape></w:pict></w:r></w:sdtContent></w:sdt>"##
    )
}

/// A one-section document whose default header is inner.
fn with_header(inner: &str) -> DocxDocument {
    let body = format!(
        r#"{}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr>"#,
        para("본문")
    );
    let xml = format!("{HEAD}<w:hdr {W} {R} {VO}>{inner}</w:hdr>");
    open(package(
        &format!("{W} {R}"),
        &body,
        &rel("rId2", "header", "header1.xml"),
        &[(H1, xml.into_bytes())],
    ))
}

#[test]
fn clearing_removes_only_the_watermark_word_itself_wrote() {
    // inside the header's own paragraph: only the control goes
    let rest = r#"<w:r><w:t>머리글</w:t></w:r>"#;
    let inner = format!(
        r#"<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>{}{rest}</w:p>"#,
        word_mark("DRAFT")
    );
    let doc = with_header(&inner);
    assert_eq!(
        doc.watermark(),
        Some(&WatermarkSpec {
            text: "DRAFT".into(),
            font: Some("Calibri".into()),
            color: Some("C0C0C0".into()),
            diagonal: true,
            semitransparent: true,
        })
    );
    let cleared = apply(&doc, unmark(None));
    assert_eq!(
        part(&cleared, H1).unwrap(),
        format!(
            r#"{HEAD}<w:hdr {W} {R} {VO}><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>{rest}</w:p></w:hdr>"#
        )
    );
    // replacing it leaves one watermark, after the header's own paragraph
    let replaced = part(&apply(&doc, mark(None, spec("사내한"))), H1).unwrap();
    assert_eq!(replaced.matches(MARK_ID).count(), 1);
    assert!(replaced.contains(&format!(
        r#"<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>{rest}</w:p><w:p>"#
    )));

    // a header that holds nothing but the watermark keeps one empty paragraph
    let alone = format!(
        r#"<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>{}</w:p>"#,
        word_mark("DRAFT")
    );
    let cleared = apply(&with_header(&alone), unmark(None));
    assert_eq!(
        part(&cleared, H1).unwrap(),
        format!("{HEAD}<w:hdr {W} {R} {VO}><w:p/></w:hdr>")
    );
    assert_eq!(open(cleared).watermark(), None);
}

#[test]
fn a_watermark_for_one_section_copies_the_header_it_shares() {
    let doc = two_sections();
    let before = part(doc.source_bytes(), DOC).unwrap();
    let bytes = apply(&doc, mark(Some(1), spec("사내한")));

    // the first section and the header it shows are untouched
    assert_eq!(part(&bytes, H1).unwrap(), header(HEADER_INNER));
    assert_eq!(part(&bytes, H1_RELS).unwrap(), header_rels());
    // the copy carries the header's content, its relationships and the watermark
    let copy = part(&bytes, H2).unwrap();
    assert!(mark_of(&copy, HEADER_INNER).contains(r#"string="사내한""#));
    assert_eq!(part(&bytes, H2_RELS).unwrap(), header_rels());
    assert!(part(&bytes, TYPES).unwrap().contains(&format!(
        r#"<Override PartName="/word/header2.xml" ContentType="{CT}.header+xml"/>"#
    )));
    let rels = part(&bytes, DOC_RELS).unwrap();
    assert!(rels.contains(&rel("rId2", "header", "header1.xml")));
    assert!(rels.contains(&rel("rId1", "header", "header2.xml")));
    // only the last section's properties changed in the main part
    let after = part(&bytes, DOC).unwrap();
    assert_eq!(
        after,
        before.replace(
            r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body>"#,
            r#"<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body>"#
        )
    );
    let marked = open(bytes);
    assert_eq!(marked.sections()[0].header_refs[0].part_path, H1);
    assert_eq!(marked.sections()[1].header_refs[0].part_path, H2);
    assert_eq!(marked.watermark().map(|w| w.text.as_str()), Some("사내한"));
    assert_eq!(header_texts(&marked, 0), header_texts(&doc, 0));

    // clearing it for that section alone leaves the copy without one, and the first as it is
    let cleared = apply(&marked, unmark(Some(1)));
    assert_eq!(part(&cleared, H2).unwrap(), header_with_vml(HEADER_INNER));
    assert_eq!(part(&cleared, H1).unwrap(), header(HEADER_INNER));
}

#[test]
fn a_watermark_for_the_first_section_leaves_the_section_that_inherits_from_it_alone() {
    let doc = two_sections();
    let bytes = apply(&doc, mark(Some(0), spec("대외비")));
    assert_eq!(part(&bytes, H1).unwrap(), header(HEADER_INNER));
    assert!(part(&bytes, H2).unwrap().contains(MARK_ID));
    let marked = open(bytes);
    // the first section now shows the copy; the second one refers to the original itself
    assert_eq!(marked.sections()[0].header_refs[0].part_path, H2);
    assert_eq!(marked.sections()[1].header_refs[0].part_path, H1);
    assert_eq!(header_texts(&marked, 1), header_texts(&doc, 0));
}

#[test]
fn a_watermark_for_every_section_patches_a_shared_header_once() {
    let doc = two_sections();
    let bytes = apply(&doc, mark(None, spec("CONFIDENTIAL")));
    let xml = part(&bytes, H1).unwrap();
    let added = mark_of(&xml, HEADER_INNER);
    assert!(
        added.contains(r#"font-family:&quot;Calibri&quot;;font-size:1pt" string="CONFIDENTIAL""#)
    );
    assert_eq!(part(&bytes, H2), None);
    assert_eq!(part(&bytes, DOC), part(doc.source_bytes(), DOC));
    assert_eq!(part(&bytes, DOC_RELS), part(doc.source_bytes(), DOC_RELS));
}

#[test]
fn a_document_without_headers_gets_one_for_the_watermark() {
    let body = format!("{}<w:sectPr/>", para("본문"));
    let doc = open(package(W, &body, "", &[]));
    let bytes = apply(&doc, mark(None, spec("대외비")));
    let xml = part(&bytes, H1).unwrap();
    assert_eq!(xml.matches(MARK_ID).count(), 1);
    assert!(xml.contains(VO));
    let main = part(&bytes, DOC).unwrap();
    assert!(main.contains(&format!("<w:document {W} {R}>")));
    assert!(main.contains(
        r#"<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr></w:body>"#
    ));
    assert!(part(&bytes, DOC_RELS)
        .unwrap()
        .contains(&rel("rId1", "header", "header1.xml")));
    assert!(part(&bytes, TYPES).unwrap().contains(&format!(
        r#"<Override PartName="/word/header1.xml" ContentType="{CT}.header+xml"/>"#
    )));
    let marked = open(bytes);
    assert_eq!(marked.watermark().map(|w| w.text.as_str()), Some("대외비"));
    // nothing to clear in a document that has no header
    let untouched = apply(&doc, unmark(None));
    assert_eq!(part(&untouched, DOC), part(doc.source_bytes(), DOC));
    assert_eq!(part(&untouched, H1), None);
}

#[test]
fn every_header_a_section_shows_gets_the_watermark() {
    let first = format!("{HEAD}<w:hdr {W} {R}>{}</w:hdr>", para("표지"));
    let body = format!(
        r#"{}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:headerReference w:type="first" r:id="rId3"/><w:titlePg/></w:sectPr>"#,
        para("본문")
    );
    let rels = rel("rId2", "header", "header1.xml") + &rel("rId3", "header", "header2.xml");
    let mut parts = logo_header_parts();
    parts.push((H2, first.into_bytes()));
    let doc = open(package(&format!("{W} {R}"), &body, &rels, &parts));
    let bytes = apply(&doc, mark(Some(0), spec("대외비")));
    assert_eq!(part(&bytes, H1).unwrap().matches(MARK_ID).count(), 1);
    let cover = part(&bytes, H2).unwrap();
    assert_eq!(cover.matches(MARK_ID).count(), 1);
    assert!(cover.starts_with(&format!("{HEAD}<w:hdr {W} {R} {VO}>{}<w:p>", para("표지"))));
    assert_eq!(part(&bytes, "word/header3.xml"), None);
    assert_eq!(part(&bytes, DOC), part(doc.source_bytes(), DOC));
}

#[test]
fn invalid_watermark_requests_are_refused() {
    let doc = letterhead();
    let bad_color = WatermarkSpec {
        color: Some("red".into()),
        ..spec("대외비")
    };
    assert!(matches!(
        try_apply(&doc, &[mark(None, bad_color)]),
        Err(DocxError::InvalidEdit(_))
    ));
    assert!(matches!(
        try_apply(&doc, &[mark(Some(3), spec("대외비"))]),
        Err(DocxError::InvalidEdit(_))
    ));
}
