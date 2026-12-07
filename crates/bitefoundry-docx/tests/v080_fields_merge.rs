//! v0.8.0 fields, mail merge and TOC update: story-wide field parsing and evaluators,
//! per-record merge of {{key}} placeholders and MERGEFIELD results, and updating an existing
//! table of contents in place.

use bitefoundry_docx::{
    BodyBlock, DocxDocument, DocxError, EditOptions, FieldKind, InlineSegment, MergeOptions,
    PageFieldKind, ProtectionKind, TocEntryInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};
use std::collections::BTreeMap;

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const MAIN: &str = "word/document.xml";
const BEGIN: &str = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
const SEP: &str = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;
const END: &str = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
const PAGE_SETUP: &str = r#"<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>"#;
const STYLES: &str = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style>"#;
const READ_ONLY: &str = r#"<w:documentProtection w:edit="readOnly" w:enforcement="1"/>"#;

/// A package whose main part has the given body; each extra part is (file under word/,
/// relationship type, root element, inner XML) and is related from the main part as rId1N.
fn package(body: &str, extra: &[(&str, &str, &str, &str)]) -> Vec<u8> {
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels: String = extra
        .iter()
        .enumerate()
        .map(|(i, (name, kind, _, _))| {
            format!(r#"<Relationship Id="rId1{i}" Type="{REL}/{kind}" Target="{name}"/>"#)
        })
        .collect();
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main =
        format!(r#"{HEAD}<w:document {W} xmlns:r="{REL}"><w:body>{body}</w:body></w:document>"#);
    let extra: Vec<(String, String)> = extra
        .iter()
        .map(|(name, _, root, inner)| {
            (
                format!("word/{name}"),
                format!("{HEAD}<w:{root} {W}>{inner}</w:{root}>"),
            )
        })
        .collect();
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        (MAIN, main.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(n, x)| (n.as_str(), x.as_bytes())));
    OpcPackage::create(&parts).unwrap().source_bytes().to_vec()
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(bytes: &[u8], name: &str) -> String {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    String::from_utf8(package.read_part(name).unwrap()).unwrap()
}

fn instr(text: &str) -> String {
    format!(r#"<w:r><w:instrText xml:space="preserve">{text}</w:instrText></w:r>"#)
}

fn p(inner: &str) -> String {
    format!("<w:p>{inner}</w:p>")
}

fn t(text: &str) -> String {
    format!("<w:r><w:t>{text}</w:t></w:r>")
}

/// Text of every paragraph, table cells included, in document order.
fn texts(blocks: &[BodyBlock]) -> Vec<String> {
    let mut out = Vec::new();
    for block in blocks {
        match block {
            BodyBlock::Paragraph(para) => out.push(para.text.clone()),
            BodyBlock::Table(table) => {
                for cell in table.rows.iter().flat_map(|r| &r.cells) {
                    out.extend(texts(&cell.blocks));
                }
            }
        }
    }
    out
}

fn page_fields(blocks: &[BodyBlock]) -> Vec<PageFieldKind> {
    let mut out = Vec::new();
    for block in blocks {
        if let BodyBlock::Paragraph(para) = block {
            out.extend(para.segments.iter().filter_map(|s| match s {
                InlineSegment::PageField { field } => Some(*field),
                _ => None,
            }));
        }
    }
    out
}

fn vars(pairs: &[(&str, &str)]) -> BTreeMap<String, String> {
    pairs
        .iter()
        .map(|(k, v)| (k.to_string(), v.to_string()))
        .collect()
}

// ---- fields ----

fn fields_document() -> DocxDocument {
    let toc = [
        p(&[
            BEGIN,
            &instr(r#" TOC \o "1-3" \h \z \u "#),
            SEP,
            BEGIN,
            &instr(r#" HYPERLINK \l "intro" "#),
            SEP,
            &t("Introduction"),
            "<w:r><w:tab/></w:r>",
            BEGIN,
            &instr(r" PAGEREF intro \h "),
            SEP,
            &t("3"),
            END,
            END,
        ]
        .concat()),
        p(&[&t("Scope"), "<w:r><w:tab/></w:r>", &t("4")].concat()),
        p(END),
    ]
    .concat();
    let body = [
        p(&format!(
            r#"{}<w:fldSimple w:instr=" PAGE \* MERGEFORMAT ">{}</w:fldSimple>"#,
            t("Page "),
            t("1")
        )),
        p(&[
            BEGIN,
            &instr(r#" DATE \@ "yyyy"#),
            &instr(r#"-MM-dd" "#),
            SEP,
            &t("2026-01-01"),
            END,
        ]
        .concat()),
        p(&format!(
            r#"<w:bookmarkStart w:id="1" w:name="intro"/>{}{}<w:bookmarkEnd w:id="1"/>"#,
            t("Intro"),
            t("duction")
        )),
        p(&format!(
            r#"{BEGIN}{}{SEP}{}{END}<w:fldSimple w:instr="PAGEREF intro">{}</w:fldSimple>"#,
            instr(r" REF intro \h "),
            t("Introduction"),
            t("3")
        )),
        toc,
        p(&format!(
            r#"<w:fldSimple w:instr="MERGEFIELD &quot;고객명&quot; \* MERGEFORMAT">{}</w:fldSimple>{BEGIN}{}{SEP}{}{END}"#,
            t("«고객명»"),
            instr(r#" MERGEFIELD company_name \b "주식회사 " "#),
            t("«company_name»")
        )),
        p(&format!(r#"<w:bookmarkStart w:id="2" w:name="multi"/>{}"#, t("첫 줄"))),
        p(&format!(r#"{}<w:bookmarkEnd w:id="2"/>{}"#, t("둘째 줄"), t(" 밖"))),
        format!(
            r#"<w:sectPr><w:headerReference w:type="default" r:id="rId10"/><w:footerReference w:type="default" r:id="rId11"/>{PAGE_SETUP}</w:sectPr>"#
        ),
    ]
    .concat();
    let header = p(&format!(
        r#"{BEGIN}{}{SEP}{}{END}{}<w:fldSimple w:instr="NUMPAGES">{}</w:fldSimple>"#,
        instr(" PAGE "),
        t("1"),
        t(" / "),
        t("7")
    ));
    let footer = p(&format!(
        r#"{BEGIN}{}{SEP}{}{END}"#,
        instr(" MERGEFIELD 담당자 "),
        t("홍길동")
    ));
    open(package(
        &body,
        &[
            ("header1.xml", "header", "hdr", &header),
            ("footer1.xml", "footer", "ftr", &footer),
        ],
    ))
}

#[test]
fn fields_are_parsed_across_stories() {
    let doc = fields_document();
    let got: Vec<_> = doc
        .fields()
        .iter()
        .map(|f| {
            let paths = format!("{} {}..{}", f.story, f.start_path, f.end_path);
            (paths, f.kind.clone(), f.cached_result.as_str(), f.is_simple)
        })
        .collect();
    let at = |story: &str, start: &str, end: &str| format!("word/{story}.xml {start}..{end}");
    let one = |n: usize| {
        at(
            "document",
            &format!("/body/p[{n}]"),
            &format!("/body/p[{n}]"),
        )
    };
    let page_ref = |hyperlink| FieldKind::PageRef {
        bookmark: "intro".to_string(),
        hyperlink,
    };
    let expected = vec![
        (one(1), FieldKind::Page, "1", true),
        (
            one(2),
            FieldKind::Date {
                format: Some("yyyy-MM-dd".to_string()),
            },
            "2026-01-01",
            false,
        ),
        (
            one(4),
            FieldKind::Ref {
                bookmark: "intro".to_string(),
                hyperlink: true,
            },
            "Introduction",
            false,
        ),
        (one(4), page_ref(false), "3", true),
        (
            at("document", "/body/p[5]", "/body/p[7]"),
            FieldKind::Toc {
                switches: r#"\o "1-3" \h \z \u"#.to_string(),
            },
            "Introduction\t3\nScope\t4",
            false,
        ),
        (
            one(5),
            FieldKind::Other("HYPERLINK".to_string()),
            "Introduction\t3",
            false,
        ),
        (one(5), page_ref(true), "3", false),
        (
            one(8),
            FieldKind::MergeField {
                name: "고객명".to_string(),
                switches: r"\* MERGEFORMAT".to_string(),
            },
            "«고객명»",
            true,
        ),
        (
            one(8),
            FieldKind::MergeField {
                name: "company_name".to_string(),
                switches: r#"\b "주식회사 ""#.to_string(),
            },
            "«company_name»",
            false,
        ),
        (
            at("header1", "/hdr/p[1]", "/hdr/p[1]"),
            FieldKind::Page,
            "1",
            false,
        ),
        (
            at("header1", "/hdr/p[1]", "/hdr/p[1]"),
            FieldKind::NumPages,
            "7",
            true,
        ),
        (
            at("footer1", "/ftr/p[1]", "/ftr/p[1]"),
            FieldKind::MergeField {
                name: "담당자".to_string(),
                switches: String::new(),
            },
            "홍길동",
            false,
        ),
    ];
    assert_eq!(got, expected);
    // the instruction split over two runs is joined as written
    assert_eq!(doc.fields()[1].raw_instr, r#" DATE \@ "yyyy-MM-dd" "#);
}

#[test]
fn page_field_segments_are_unchanged() {
    let doc = fields_document();
    assert_eq!(page_fields(doc.blocks()), [PageFieldKind::Page]);
    let header = &doc.sections()[0].header_refs[0];
    assert_eq!(
        page_fields(&header.blocks),
        [PageFieldKind::Page, PageFieldKind::NumPages]
    );
    assert_eq!(page_fields(&doc.sections()[0].footer_refs[0].blocks), []);
}

#[test]
fn evaluators() {
    let date = |format: Option<&str>, at: &str| DocxDocument::evaluate_date(format, at).unwrap();
    assert_eq!(date(None, "2026-12-07"), "2026-12-07");
    assert_eq!(date(None, "2026-12-07T09:05:03Z"), "2026-12-07");
    assert_eq!(date(Some("yyyy년 M월 d일"), "2026-03-05"), "2026년 3월 5일");
    assert_eq!(date(Some("MMMM d, yyyy"), "2026-03-05"), "March 5, 2026");
    assert_eq!(date(Some("M/d/yy"), "2026-03-05"), "3/5/26");
    assert_eq!(
        date(Some("dddd, dd MMM yyyy"), "2026-12-07"),
        "Monday, 07 Dec 2026"
    );
    assert_eq!(
        date(Some("yyyy-MM-dd HH:mm:ss"), "2026-12-07T21:05:03.250+09:00"),
        "2026-12-07 21:05:03"
    );
    assert_eq!(date(Some("h:mm am/pm"), "2026-12-07T21:05:03Z"), "9:05 pm");
    assert_eq!(
        date(Some("hh:mm AM/PM"), "2026-12-07T00:05:03Z"),
        "12:05 AM"
    );
    assert_eq!(
        date(Some("'Day' d 'of' MMMM"), "2024-02-29"),
        "Day 29 of February"
    );
    for bad in [
        "",
        "2026-13-01",
        "2026-02-30",
        "2025-02-29",
        "2026-12-07T25:00:00Z",
        "07/12/2026",
    ] {
        let err = DocxDocument::evaluate_date(None, bad).unwrap_err();
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{bad}: {err}");
    }

    let doc = fields_document();
    assert_eq!(doc.evaluate_ref("intro").as_deref(), Some("Introduction"));
    assert_eq!(doc.evaluate_ref("multi").as_deref(), Some("첫 줄\n둘째 줄"));
    assert_eq!(doc.evaluate_ref("absent"), None);

    let page = DocxDocument::format_page_number;
    assert_eq!(page(12, None), "12");
    assert_eq!(page(12, Some("decimal")), "12");
    assert_eq!(page(4, Some("lowerRoman")), "iv");
    assert_eq!(page(1994, Some("upperRoman")), "MCMXCIV");
    assert_eq!(page(1, Some("lowerLetter")), "a");
    assert_eq!(page(26, Some("lowerLetter")), "z");
    assert_eq!(page(27, Some("upperLetter")), "AA");
    assert_eq!(page(0, Some("upperRoman")), "0");
}

// ---- mail merge ----

const COMPANY_INSTR: &str = r#" MERGEFIELD company \b "주식회사 " \f " 귀중" "#;
const NAME_INSTR: &str = r#"<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:instrText> MERGEFIELD name </w:instrText></w:r>"#;
const CITY_FIELD: &str = r#"<w:fldSimple w:instr=" MERGEFIELD city \* Upper ">"#;

fn merge_template(settings: Option<&str>) -> Vec<u8> {
    let table = format!(
        r#"<w:tbl><w:tr><w:tc>{}</w:tc><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        p(&t("{{city}}")),
        p(&format!(
            r#"{CITY_FIELD}<w:r><w:rPr><w:i/></w:rPr><w:t>«city»</w:t></w:r></w:fldSimple>"#
        ))
    );
    let body = [
        p(r#"<w:r><w:rPr><w:b/></w:rPr><w:t>수신: {{na</w:t></w:r><w:r><w:t>me}} 귀하</w:t></w:r>"#),
        table,
        p(&format!(
            r#"{BEGIN}{}{SEP}<w:r><w:rPr><w:b/></w:rPr><w:t>«company»</w:t></w:r>{}{END}"#,
            instr(COMPANY_INSTR),
            t("leftover")
        )),
        p(&format!("{BEGIN}{NAME_INSTR}{END}{}", t(" 끝"))),
        p(r#"<w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId10"/></w:sectPr></w:pPr>"#),
        p(&t("본문 {{name}}")),
        format!(
            r#"<w:sectPr><w:headerReference w:type="default" r:id="rId10"/><w:footerReference w:type="default" r:id="rId11"/>{PAGE_SETUP}</w:sectPr>"#
        ),
    ]
    .concat();
    let header = p(&format!(
        r#"{}<w:fldSimple w:instr="MERGEFIELD company">{}</w:fldSimple>"#,
        t("{{name}} / "),
        t("OLD")
    ));
    let footer = p(&format!(
        r#"{BEGIN}{}{SEP}{}{END}"#,
        instr(r#" DATE \@ "yyyy년 M월 d일" "#),
        t("old date")
    ));
    let mut extra = vec![
        ("header1.xml", "header", "hdr", header.as_str()),
        ("footer1.xml", "footer", "ftr", footer.as_str()),
        ("styles.xml", "styles", "styles", STYLES),
    ];
    if let Some(settings) = settings {
        extra.push(("settings.xml", "settings", "settings", settings));
    }
    package(&body, &extra)
}

fn dated() -> MergeOptions {
    MergeOptions {
        eval_date_utc: Some("2026-12-07T09:30:00Z".to_string()),
        ..MergeOptions::default()
    }
}

#[test]
fn merge_replaces_placeholders_and_merge_fields_in_every_story() {
    let template = merge_template(None);
    let doc = open(template.clone());
    let record = vars(&[("name", "김철수"), ("city", "seoul"), ("company", "바이트")]);
    let (bytes, outcome) = doc.merge_record_bytes(&record, &dated()).unwrap();

    assert_eq!(outcome.placeholder_replacements, 4);
    assert_eq!(outcome.mergefield_replacements, 4);
    assert_eq!(outcome.date_updates, 1);
    assert_eq!(
        outcome.touched_parts,
        [MAIN, "word/header1.xml", "word/footer1.xml"]
    );

    let main = part(&bytes, MAIN);
    // the split-run placeholder: the value lands in the first run, formatting kept
    assert!(main.contains(
        r#"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">수신: 김철수</w:t></w:r><w:r><w:t xml:space="preserve"> 귀하</w:t></w:r>"#
    ));
    // simple field: tag and the first run's properties kept, \* Upper applied
    assert!(main.contains(&format!(
        r#"{CITY_FIELD}<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">SEOUL</w:t></w:r></w:fldSimple>"#
    )));
    // complex field: begin, instruction, separate and end as they were; \b and \f applied
    assert!(main.contains(&format!(
        r#"{BEGIN}{}{SEP}<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">주식회사 바이트 귀중</w:t></w:r>{END}"#,
        instr(COMPANY_INSTR)
    )));
    // complex field without a separate mark gets one, with the instruction run's properties
    assert!(main.contains(&format!(
        r#"{BEGIN}{NAME_INSTR}{SEP}<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">김철수</w:t></w:r>{END}"#
    )));
    assert!(!main.contains("leftover") && !main.contains("«") && !main.contains("{{"));

    // the header both sections share is patched once
    let header = part(&bytes, "word/header1.xml");
    assert_eq!(header.matches("김철수").count(), 1);
    assert!(header.contains(r#"<w:fldSimple w:instr="MERGEFIELD company"><w:r><w:t xml:space="preserve">바이트</w:t></w:r></w:fldSimple>"#));
    assert!(!header.contains("OLD"));
    assert!(part(&bytes, "word/footer1.xml")
        .contains(r#"<w:t xml:space="preserve">2026년 12월 7일</w:t>"#));

    // parts with nothing to merge are byte-identical
    for name in [
        "[Content_Types].xml",
        "word/styles.xml",
        "word/_rels/document.xml.rels",
    ] {
        assert_eq!(part(&bytes, name), part(&template, name), "{name}");
    }

    let merged = open(bytes);
    assert_eq!(
        texts(merged.blocks()),
        [
            "수신: 김철수 귀하",
            "seoul",
            "SEOUL",
            "주식회사 바이트 귀중",
            "김철수 끝",
            "",
            "본문 김철수"
        ]
    );
    assert_eq!(merged.sections().len(), 2);
    let results: Vec<&str> = merged
        .fields()
        .iter()
        .filter(|f| matches!(f.kind, FieldKind::MergeField { .. }))
        .map(|f| f.cached_result.as_str())
        .collect();
    assert_eq!(
        results,
        ["SEOUL", "주식회사 바이트 귀중", "김철수", "바이트"]
    );
}

#[test]
fn merge_records_do_not_bleed_into_each_other() {
    let doc = open(merge_template(None));
    let first = vars(&[("name", "김철수"), ("city", "seoul"), ("company", "바이트")]);
    let second = vars(&[("name", "Lee & Co"), ("city", "busan"), ("company", "")]);
    let (a, _) = doc
        .merge_record_bytes(&first, &MergeOptions::default())
        .unwrap();
    let (b, outcome) = doc
        .merge_record_bytes(&second, &MergeOptions::default())
        .unwrap();
    assert_ne!(a, b);
    assert_eq!(outcome.date_updates, 0);
    for name in [MAIN, "word/header1.xml"] {
        let xml = part(&b, name);
        for leaked in ["김철수", "seoul", "SEOUL", "바이트", "OLD", "«"] {
            assert!(!xml.contains(leaked), "{name} leaks {leaked}");
        }
        assert!(xml.contains("Lee &amp; Co"), "{name}");
    }
    // without a date the DATE field keeps its result, and so does its part
    assert!(part(&b, "word/footer1.xml").contains("old date"));
    let merged = open(b);
    // an empty value drops the \b and \f text with it
    assert_eq!(
        texts(merged.blocks()),
        [
            "수신: Lee & Co 귀하",
            "busan",
            "BUSAN",
            "",
            "Lee & Co 끝",
            "",
            "본문 Lee & Co"
        ]
    );
}

#[test]
fn merge_refuses_a_record_with_a_missing_field_before_writing() {
    let doc = open(merge_template(None));
    let record = vars(&[("name", "김철수")]);
    let err = doc
        .merge_record_bytes(&record, &MergeOptions::default())
        .unwrap_err();
    let DocxError::InvalidEdit(message) = &err else {
        panic!("{err}");
    };
    assert!(
        message.contains("city") && message.contains("company"),
        "{message}"
    );
    assert!(!message.contains("name"), "{message}");

    let dst = std::env::temp_dir().join(format!("bf-merge-missing-{}.docx", std::process::id()));
    let _ = std::fs::remove_file(&dst);
    assert!(doc
        .merge_record_save(&dst, &record, &MergeOptions::default())
        .is_err());
    assert!(!dst.exists());

    // not strict: the merge field is emptied, never left with an earlier value
    let lenient = MergeOptions {
        strict_missing: false,
        ..MergeOptions::default()
    };
    let (bytes, outcome) = doc.merge_record_bytes(&record, &lenient).unwrap();
    assert_eq!(
        (
            outcome.placeholder_replacements,
            outcome.mergefield_replacements
        ),
        (3, 1)
    );
    assert!(!part(&bytes, "word/header1.xml").contains("OLD"));
    let main = part(&bytes, MAIN);
    assert!(main.contains("{{city}}") && !main.contains("«"));

    // an illegal value is refused as fill refuses it
    let bad = vars(&[("name", "a\u{1}b"), ("city", "x"), ("company", "y")]);
    let err = doc
        .merge_record_bytes(&bad, &MergeOptions::default())
        .unwrap_err();
    assert!(matches!(err, DocxError::InvalidFillValue { .. }), "{err}");
}

#[test]
fn merge_save_writes_a_copy_and_refuses_the_source() {
    let dir = std::env::temp_dir();
    let src = dir.join(format!("bf-merge-src-{}.docx", std::process::id()));
    let dst = dir.join(format!("bf-merge-dst-{}.docx", std::process::id()));
    std::fs::write(&src, merge_template(None)).unwrap();
    let doc = DocxDocument::open(&src).unwrap();
    let record = vars(&[("name", "김철수"), ("city", "seoul"), ("company", "바이트")]);
    let err = doc
        .merge_record_save(&src, &record, &MergeOptions::default())
        .unwrap_err();
    assert!(matches!(err, DocxError::SameSourceAndOutput(_)), "{err}");
    let outcome = doc
        .merge_record_save(&dst, &record, &MergeOptions::default())
        .unwrap();
    assert_eq!(outcome.mergefield_replacements, 4);
    let saved = DocxDocument::open(&dst).unwrap();
    assert_eq!(texts(saved.blocks())[0], "수신: 김철수 귀하");
    let _ = std::fs::remove_file(&src);
    let _ = std::fs::remove_file(&dst);
}

#[test]
fn merge_honours_document_protection() {
    let doc = open(merge_template(Some(READ_ONLY)));
    let record = vars(&[("name", "김철수"), ("city", "seoul"), ("company", "바이트")]);
    let err = doc
        .merge_record_bytes(&record, &MergeOptions::default())
        .unwrap_err();
    let kind = match err {
        DocxError::ProtectedDocument { kind, .. } => kind,
        other => panic!("{other}"),
    };
    assert_eq!(kind, ProtectionKind::ReadOnly);

    let mut forced = MergeOptions::default();
    forced.edit.force_unprotect = true;
    let (bytes, _) = doc.merge_record_bytes(&record, &forced).unwrap();
    assert!(!part(&bytes, "word/settings.xml").contains("documentProtection"));
    assert!(part(&bytes, MAIN).contains("김철수"));
}

#[test]
fn merge_refuses_a_placeholder_split_by_other_markup() {
    let body = p(&format!("{}<w:r><w:tab/></w:r>{}", t("{{na"), t("me}}")));
    let doc = open(package(&body, &[]));
    let err = doc
        .merge_record_bytes(&vars(&[("name", "x")]), &MergeOptions::default())
        .unwrap_err();
    assert!(
        matches!(err, DocxError::TokenCrossesBoundary { .. }),
        "{err}"
    );
}

// ---- TOC ----

const TOC_INSTR: &str = r#" TOC \o "1-3" \h \z \u "#;
const SDT_OPEN: &str = r#"<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>"#;
const SDT_CLOSE: &str = "</w:sdtContent></w:sdt>";
const TITLE: &str = "<w:p><w:r><w:t>Report</w:t></w:r></w:p>";
const TOC_CLOSE: &str =
    r#"<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
const TAIL: &str = "<w:p><w:r><w:t>본문은 그대로</w:t></w:r></w:p>";

fn toc_open() -> String {
    format!(
        r#"<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>{BEGIN}{}{SEP}"#,
        instr(TOC_INSTR)
    )
}

fn toc_document(wrapped: bool) -> Vec<u8> {
    let toc = format!(
        r#"{}<w:hyperlink w:anchor="_Toc1">{}<w:r><w:tab/></w:r>{}</w:hyperlink></w:p><w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>{}<w:r><w:tab/></w:r>{}</w:p>{TOC_CLOSE}"#,
        toc_open(),
        t("Intro"),
        t("1"),
        t("Scope"),
        t("9")
    );
    let toc = if wrapped {
        format!("{SDT_OPEN}{toc}{SDT_CLOSE}")
    } else {
        toc
    };
    let body = [
        TITLE,
        &toc,
        r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="5" w:name="_Toc1"/><w:r><w:t>Intro</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p>"#,
        r#"<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Scope</w:t></w:r></w:p>"#,
        "<w:p><w:r><w:t>Appendix</w:t></w:r></w:p>",
        TAIL,
        &format!("<w:sectPr>{PAGE_SETUP}</w:sectPr>"),
    ]
    .concat();
    package(&body, &[("styles.xml", "styles", "styles", STYLES)])
}

/// Three entries for the headings at /body/p[first], the two paragraphs after it included.
fn entries(first: usize) -> Vec<TocEntryInput> {
    let entry = |level, text: &str, bookmark: &str, page: &str, at: usize| TocEntryInput {
        level,
        text: text.to_string(),
        bookmark: Some(bookmark.to_string()),
        page_label: page.to_string(),
        heading_path: Some(format!("/body/p[{at}]")),
    };
    vec![
        entry(1, "Intro", "_Toc1", "1", first),
        entry(2, "Scope", "_Toc900", "10", first + 1),
        entry(1, "Appendix", "_TocApp", "ii", first + 2),
    ]
}

fn check_toc_update(wrapped: bool) {
    let original = toc_document(wrapped);
    let doc = open(original.clone());
    let before = doc.inspect_toc().unwrap();
    assert_eq!(before.switches, r#"\o "1-3" \h \z \u"#);
    assert_eq!((before.min_level, before.max_level), (1, 3));
    assert!(before.use_hyperlinks);
    assert_eq!(before.sdt_wrapped, wrapped);
    assert_eq!(before.existing_entries, 2);

    // inside a content control the TOC paragraphs have no body path of their own
    let first_heading = if wrapped { 2 } else { 5 };
    let (bytes, written) = doc
        .update_toc_bytes(&entries(first_heading), &EditOptions::default())
        .unwrap();
    assert_eq!(written, 3);
    let main = part(&bytes, MAIN);

    // begin, instruction (switches as written) and separate stay; the first entry follows
    let first = r#"<w:hyperlink w:anchor="_Toc1" w:history="1"><w:r><w:t xml:space="preserve">Intro</w:t></w:r><w:r><w:tab/></w:r>"#;
    assert!(main.contains(&format!("{}{first}", toc_open())));
    // later entries are TOC paragraphs with a right-aligned dotted tab at the text width
    assert!(main.contains(
        r#"<w:p><w:pPr><w:pStyle w:val="TOC2"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9026"/></w:tabs></w:pPr><w:hyperlink w:anchor="_Toc900" w:history="1">"#
    ));
    let page = |name: &str, label: &str| {
        format!(
            r#"{BEGIN}<w:r><w:instrText xml:space="preserve"> PAGEREF {name} \h </w:instrText></w:r>{SEP}<w:r><w:t xml:space="preserve">{label}</w:t></w:r>{END}</w:hyperlink>"#
        )
    };
    assert!(main.contains(&page("_Toc900", "10")) && main.contains(&page("_TocApp", "ii")));
    assert!(!main.contains("<w:t>9</w:t>"));
    // the closing paragraph and what surrounds the field are as they were
    let close = if wrapped {
        format!("</w:hyperlink></w:p>{TOC_CLOSE}{SDT_CLOSE}")
    } else {
        format!("</w:hyperlink></w:p>{TOC_CLOSE}<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/>")
    };
    assert!(main.contains(&close));
    let before_toc = if wrapped {
        format!("<w:body>{TITLE}{SDT_OPEN}{}", toc_open())
    } else {
        format!("<w:body>{TITLE}{}", toc_open())
    };
    assert!(main.contains(&before_toc));
    assert!(main.contains(&format!("{TAIL}<w:sectPr>{PAGE_SETUP}</w:sectPr></w:body>")));

    // an existing bookmark is reused, missing ones are put around the heading's content
    assert_eq!(main.matches(r#"w:name="_Toc1""#).count(), 1);
    assert!(main.contains(
        r#"<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:bookmarkStart w:id="6" w:name="_Toc900"/><w:r><w:t>Scope</w:t></w:r><w:bookmarkEnd w:id="6"/></w:p>"#
    ));
    assert!(main.contains(
        r#"<w:p><w:bookmarkStart w:id="7" w:name="_TocApp"/><w:r><w:t>Appendix</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>"#
    ));

    // only the missing TOC style is added to the styles part
    let styles = part(&bytes, "word/styles.xml");
    let old_styles = part(&original, "word/styles.xml");
    assert!(styles.starts_with(old_styles.trim_end_matches("</w:styles>")));
    assert_eq!(styles.matches(r#"w:styleId="TOC2""#).count(), 1);
    assert_eq!(styles.matches(r#"w:styleId="TOC1""#).count(), 1);
    assert_eq!(
        part(&bytes, "[Content_Types].xml"),
        part(&original, "[Content_Types].xml")
    );

    let updated = open(bytes);
    let after = updated.inspect_toc().unwrap();
    assert_eq!(after.existing_entries, 3);
    assert_eq!(
        (after.switches, after.sdt_wrapped),
        (before.switches, wrapped)
    );
    assert_eq!(updated.evaluate_ref("_Toc900").as_deref(), Some("Scope"));
    let toc = &updated.fields()[0];
    assert_eq!(toc.cached_result, "Intro\t1\nScope\t10\nAppendix\tii");
    let pages: Vec<&str> = updated
        .fields()
        .iter()
        .filter(|f| {
            matches!(
                f.kind,
                FieldKind::PageRef {
                    hyperlink: true,
                    ..
                }
            )
        })
        .map(|f| f.cached_result.as_str())
        .collect();
    assert_eq!(pages, ["1", "10", "ii"]);
    let all = texts(updated.blocks());
    assert_eq!(all.last().map(String::as_str), Some("본문은 그대로"));

    // updating again replaces the entries instead of adding to them
    let (again, _) = updated
        .update_toc_bytes(
            &entries(first_heading + if wrapped { 0 } else { 1 })[..1],
            &EditOptions::default(),
        )
        .unwrap();
    let again = open(again);
    assert_eq!(again.inspect_toc().unwrap().existing_entries, 1);
    assert_eq!(again.fields()[0].cached_result, "Intro\t1");
}

#[test]
fn toc_update_in_body() {
    check_toc_update(false);
}

#[test]
fn toc_update_inside_content_control() {
    check_toc_update(true);
}

#[test]
fn toc_update_of_a_single_paragraph_field_without_links() {
    let body = [
        p(&format!(
            r#"{BEGIN}{}{SEP}{}{END}"#,
            instr(r#" TOC \o "1-2" "#),
            t("No entries found.")
        )),
        p(&t("Heading")),
    ]
    .concat();
    let doc = open(package(&body, &[]));
    let info = doc.inspect_toc().unwrap();
    assert_eq!(
        (info.min_level, info.max_level, info.use_hyperlinks),
        (1, 2, false)
    );
    assert_eq!(info.existing_entries, 1);
    let entry = |text: &str, page: &str| TocEntryInput {
        level: 1,
        text: text.to_string(),
        bookmark: Some("_TocA".to_string()),
        page_label: page.to_string(),
        heading_path: None,
    };
    let (bytes, _) = doc
        .update_toc_bytes(
            &[entry("가", "1"), entry("나", "2")],
            &EditOptions::default(),
        )
        .unwrap();
    let main = part(&bytes, MAIN);
    assert!(
        !main.contains("w:hyperlink") && !main.contains("PAGEREF") && !main.contains("No entries")
    );
    assert!(main.contains(&format!(
        "<w:p>{END}</w:p><w:p><w:r><w:t>Heading</w:t></w:r></w:p>"
    )));
    let updated = open(bytes);
    assert_eq!(updated.inspect_toc().unwrap().existing_entries, 2);
    assert_eq!(updated.fields()[0].cached_result, "가\t1\n나\t2");
    assert_eq!(updated.fields()[0].end_path, "/body/p[3]");

    // no entries: the field stays, empty
    let (bytes, written) = updated
        .update_toc_bytes(&[], &EditOptions::default())
        .unwrap();
    assert_eq!(written, 0);
    let emptied = open(bytes);
    assert_eq!(emptied.inspect_toc().unwrap().existing_entries, 0);
    assert_eq!(emptied.inspect_toc().unwrap().switches, r#"\o "1-2""#);
}

#[test]
fn toc_update_refusals() {
    let plain = open(package(&p(&t("no toc here")), &[]));
    assert_eq!(plain.inspect_toc(), None);
    let err = plain
        .update_toc_bytes(&entries(1), &EditOptions::default())
        .unwrap_err();
    let DocxError::InvalidEdit(message) = &err else {
        panic!("{err}");
    };
    assert_eq!(message, "document has no existing TOC field to update");

    let doc = open(toc_document(false));
    let mut bad = entries(5);
    bad[1].level = 0;
    let err = doc
        .update_toc_bytes(&bad, &EditOptions::default())
        .unwrap_err();
    assert!(matches!(err, DocxError::InvalidEdit(_)), "{err}");
    let mut gone = entries(5);
    gone[1].heading_path = Some("/body/p[99]".to_string());
    let err = doc
        .update_toc_bytes(&gone, &EditOptions::default())
        .unwrap_err();
    assert!(matches!(err, DocxError::TargetNotFound(_)), "{err}");

    let body = format!("{}{}", toc_open(), "</w:p>") + TOC_CLOSE;
    let protected = open(package(
        &body,
        &[("settings.xml", "settings", "settings", READ_ONLY)],
    ));
    let err = protected
        .update_toc_bytes(&[], &EditOptions::default())
        .unwrap_err();
    assert!(matches!(err, DocxError::ProtectedDocument { .. }), "{err}");
    let force = EditOptions {
        force_unprotect: true,
        ..EditOptions::default()
    };
    assert!(protected.update_toc_bytes(&[], &force).is_ok());
}

#[test]
fn toc_update_save_may_overwrite_the_source() {
    let path = std::env::temp_dir().join(format!("bf-toc-{}.docx", std::process::id()));
    std::fs::write(&path, toc_document(false)).unwrap();
    let doc = DocxDocument::open(&path).unwrap();
    assert_eq!(
        doc.update_toc_save(&path, &entries(5), &EditOptions::default())
            .unwrap(),
        3
    );
    let saved = DocxDocument::open(&path).unwrap();
    assert_eq!(saved.inspect_toc().unwrap().existing_entries, 3);
    let _ = std::fs::remove_file(&path);
}
