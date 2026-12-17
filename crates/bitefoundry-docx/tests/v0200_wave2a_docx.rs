//! Wave 2A stage 1B: in-memory merge, template and TOC results, per-side RTF borders and
//! per-part watermarks, safe Markdown links and richer Markdown, data-bound and deleted content
//! controls, sanitizing what a document carries beyond its text, and part names in any case.

use bitefoundry_docx::*;
use bitefoundry_opc::{OpcConfig, OpcError, OpcPackage};
use std::collections::BTreeMap;

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const TYPES: &str = "[Content_Types].xml";
const DOC: &str = "word/document.xml";
const DOC_RELS: &str = "word/_rels/document.xml.rels";

fn rels(list: &str) -> String {
    format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{list}</Relationships>"#)
}

fn rel(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
}

fn types(main: &str, more: &str) -> String {
    format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.{main}+xml"/>{more}</Types>"#
    )
}

/// A package whose main part (of content type `main`) has `body` and the relationships
/// `doc_rels`; `more` goes into `[Content_Types].xml` and `extra` are further parts.
fn package_as(
    main: &str,
    body: &str,
    doc_rels: &str,
    more: &str,
    extra: &[(&str, &[u8])],
) -> Vec<u8> {
    let types = types(main, more);
    let root = rels(&rel("rId1", "officeDocument", DOC));
    let doc_rels = rels(doc_rels);
    let xml = format!("{HEAD}<w:document {NS}><w:body>{body}</w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        (TYPES, types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        (DOC_RELS, doc_rels.as_bytes()),
        (DOC, xml.as_bytes()),
    ];
    parts.extend_from_slice(extra);
    OpcPackage::create(&parts).unwrap().source_bytes().to_vec()
}

fn package(body: &str, doc_rels: &str, more: &str, extra: &[(&str, &[u8])]) -> Vec<u8> {
    package_as("document.main", body, doc_rels, more, extra)
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn simple(body: &str) -> DocxDocument {
    open(package(body, "", "", &[]))
}

/// The text of part `name`, or `None` when the package has none.
fn part(bytes: &[u8], name: &str) -> Option<String> {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    let found = package.find_part_ci(name)?;
    Some(String::from_utf8(package.read_part(found).unwrap()).unwrap())
}

fn has(bytes: &[u8], name: &str) -> bool {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package.find_part_ci(name).is_some()
}

fn doc_part(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn texts(doc: &DocxDocument) -> Vec<String> {
    let mut out = Vec::new();
    for block in doc.blocks() {
        if let BodyBlock::Paragraph(p) = block {
            out.push(p.text.clone());
        }
    }
    out
}

// ---- DE-008: merge, validate and template results in memory ----

fn vars(pairs: &[(&str, &str)]) -> BTreeMap<String, String> {
    pairs
        .iter()
        .map(|(k, v)| (k.to_string(), v.to_string()))
        .collect()
}

#[test]
fn a_record_merges_in_memory_like_its_bytes_and_validates_without_writing() {
    let doc = simple(&format!("{}<w:sectPr/>", para("Dear {{name}},")));
    let opts = MergeOptions::default();
    let record = vars(&[("name", "홍길동")]);

    let (merged, outcome) = doc.merge_record_in_memory(&record, &opts).unwrap();
    assert_eq!(texts(&merged), ["Dear 홍길동,"]);
    assert_eq!(outcome.placeholder_replacements, 1);
    let (bytes, same) = doc.merge_record_bytes(&record, &opts).unwrap();
    assert_eq!(same, outcome);
    assert_eq!(doc_part(&merged, DOC), part(&bytes, DOC).unwrap());
    assert_eq!(doc.merge_record_validate(&record, &opts).unwrap(), outcome);
    // the source document is left as it was
    assert_eq!(texts(&doc), ["Dear {{name}},"]);

    let strict = MergeOptions {
        strict_missing: true,
        ..MergeOptions::default()
    };
    assert!(doc.merge_record_validate(&vars(&[]), &strict).is_err());
    assert!(doc.merge_record_in_memory(&vars(&[]), &strict).is_err());
}

#[test]
fn validating_a_record_runs_the_package_checks_of_a_save() {
    let sigs: &[u8] = b"<sig/>";
    let body = format!("{}<w:sectPr/>", para("{{name}}"));
    let signed = open(package(
        &body,
        "",
        "",
        &[("_xmlsignatures/origin.sigs", sigs)],
    ));
    let record = vars(&[("name", "x")]);
    let err = signed.merge_record_validate(&record, &MergeOptions::default());
    assert!(matches!(err, Err(DocxError::Opc(_))), "{err:?}");
}

#[test]
fn a_template_instantiates_in_memory_as_a_document() {
    let template = open(package_as("template.main", &para("양식"), "", "", &[]));
    let doc = template
        .instantiate_template_in_memory(false, &EditOptions::default())
        .unwrap();
    let types = doc_part(&doc, TYPES);
    assert!(types.contains(&format!("{CT}.document.main+xml")));
    assert!(!types.contains("template.main"));
    assert_eq!(texts(&doc), ["양식"]);
    let bytes = template
        .instantiate_template_bytes(false, &EditOptions::default())
        .unwrap();
    assert_eq!(doc_part(&doc, TYPES), part(&bytes, TYPES).unwrap());
}

// ---- DE-007: TOC update in memory ----

#[test]
fn a_toc_updates_in_memory_like_its_bytes() {
    let toc = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let heading =
        r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Intro</w:t></w:r></w:p>"#;
    let doc = simple(&format!("{toc}{heading}<w:sectPr/>"));
    let entry = TocEntryInput {
        level: 1,
        text: "Intro".to_string(),
        bookmark: Some("_Toc1".to_string()),
        page_label: "1".to_string(),
        heading_path: Some("/body/p[2]".to_string()),
    };
    let opts = EditOptions::default();
    let (updated, written) = doc
        .update_toc_in_memory(std::slice::from_ref(&entry), &opts)
        .unwrap();
    assert_eq!(written, 1);
    assert_eq!(updated.inspect_toc().unwrap().existing_entries, 1);
    assert_eq!(updated.fields()[0].cached_result, "Intro\t1");
    let (bytes, _) = doc.update_toc_bytes(&[entry], &opts).unwrap();
    assert_eq!(doc_part(&updated, DOC), part(&bytes, DOC).unwrap());
    assert_eq!(doc.inspect_toc().unwrap().existing_entries, 0);
}

// ---- DE-009: RTF borders per side, watermarks per header part ----

#[test]
fn rtf_cell_borders_resolve_each_side_from_cell_then_table() {
    let tbl = r#"<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="8"/><w:bottom w:val="dotted" w:sz="8"/><w:insideV w:val="dashed" w:sz="8"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcBorders><w:left w:val="double" w:sz="8"/><w:top w:val="nil"/></w:tcBorders></w:tcPr><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>"#;
    let rtf = simple(tbl).to_rtf().unwrap();
    let first = rtf.split("\\cellx").next().unwrap();
    // the cell's own nil top hides the table's top; its own left is double; the bottom and
    // right come from the table (insideV between columns)
    assert!(!first.contains("\\clbrdrt"), "{first}");
    assert!(first.contains("\\clbrdrl\\brdrdb\\brdrw20"), "{first}");
    assert!(first.contains("\\clbrdrb\\brdrdot\\brdrw20"), "{first}");
    assert!(first.contains("\\clbrdrr\\brdrdash\\brdrw20"), "{first}");
    let second = rtf.split("\\cellx").nth(1).unwrap();
    assert!(second.contains("\\clbrdrt\\brdrs\\brdrw20"), "{second}");
    assert!(second.contains("\\clbrdrl\\brdrdash"), "{second}");
}

#[test]
fn each_header_part_knows_its_own_watermark() {
    let doc = simple(&format!("{}<w:sectPr/>", para("본문")));
    let mark = DocEdit::SetWatermark {
        section_index: None,
        action: WatermarkAction::Set(WatermarkSpec {
            text: "대외비".into(),
            ..WatermarkSpec::default()
        }),
    };
    let (edited, _) = doc
        .apply_edits_in_memory(&[mark], &EditOptions::default())
        .unwrap();
    let marked = |d: &DocxDocument| -> Vec<Option<String>> {
        let refs = d.sections()[0].header_refs.iter();
        refs.map(|h| h.watermark.as_ref().map(|w| w.text.clone()))
            .collect()
    };
    assert!(
        marked(&edited).contains(&Some("대외비".to_string())),
        "{:?}",
        marked(&edited)
    );
    assert_eq!(edited.watermark().map(|w| w.text.as_str()), Some("대외비"));
    let (bytes, _) = doc
        .apply_edits_bytes(
            &[DocEdit::SetWatermark {
                section_index: None,
                action: WatermarkAction::Set(WatermarkSpec {
                    text: "대외비".into(),
                    ..WatermarkSpec::default()
                }),
            }],
            &EditOptions::default(),
        )
        .unwrap();
    let reopened = open(bytes);
    assert_eq!(marked(&reopened), marked(&edited));
    assert!(doc.sections()[0]
        .header_refs
        .iter()
        .all(|h| h.watermark.is_none()));
}

// ---- DE-019: tags split at any whitespace, root relationships in any case ----

#[test]
fn rejecting_a_format_change_restores_properties_written_across_lines() {
    let run = "<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id=\"1\" w:author=\"a\" w:date=\"2026-01-01T00:00:00Z\"><w:rPr\n\t><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>x</w:t></w:r></w:p><w:sectPr/>";
    let doc = simple(run);
    let (rejected, _) = doc
        .apply_edits_in_memory(&[DocEdit::RejectAllRevisions], &EditOptions::default())
        .unwrap();
    let xml = doc_part(&rejected, DOC);
    assert!(xml.contains("<w:i/>") && !xml.contains("<w:b/>"), "{xml}");
    assert!(!xml.contains("rPrChange"), "{xml}");
}

#[test]
fn a_package_whose_root_relationships_are_upper_case_opens() {
    let types = types("document.main", "");
    let root = rels(&rel("rId1", "officeDocument", DOC));
    let xml = format!(
        "{HEAD}<w:document {NS}><w:body>{}<w:sectPr/></w:body></w:document>",
        para("대문자")
    );
    let parts: Vec<(&str, &[u8])> = vec![
        (TYPES, types.as_bytes()),
        ("_RELS/.RELS", root.as_bytes()),
        (DOC, xml.as_bytes()),
    ];
    let bytes = OpcPackage::create(&parts).unwrap().source_bytes().to_vec();
    let doc = open(bytes);
    assert_eq!(doc.main_part(), DOC);
    assert_eq!(texts(&doc), ["대문자"]);
}

#[test]
fn signed_uppercase_root_rels_refuse_strip_and_reopen() {
    const SIG_ORIGIN: &str =
        "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
    let types = types("document.main", "");
    let root = rels(&format!(
        "{}<Relationship Id=\"rIdSig\" Type=\"{SIG_ORIGIN}\" Target=\"custom/origin.sigs\"/>",
        rel("rId1", "officeDocument", DOC)
    ));
    let xml = format!(
        "{HEAD}<w:document {NS}><w:body>{}<w:sectPr/></w:body></w:document>",
        para("signed")
    );
    let parts: Vec<(&str, &[u8])> = vec![
        (TYPES, types.as_bytes()),
        ("_RELS/.RELS", root.as_bytes()),
        (DOC, xml.as_bytes()),
        ("custom/origin.sigs", b"<origin/>"),
    ];
    let bytes = OpcPackage::create(&parts).unwrap().source_bytes().to_vec();
    let doc = open(bytes);
    let edit = vec![DocEdit::SetWatermark {
        section_index: None,
        action: WatermarkAction::Set(WatermarkSpec {
            text: "UNSIGNED".into(),
            ..WatermarkSpec::default()
        }),
    }];
    let err = doc.apply_edits_bytes(&edit, &EditOptions::default());
    assert!(
        matches!(err, Err(DocxError::Opc(OpcError::DigitallySigned(_)))),
        "{err:?}"
    );
    let strip = EditOptions {
        strip_signatures: true,
        ..EditOptions::default()
    };
    let (stripped, _) = doc.apply_edits_bytes(&edit, &strip).unwrap();
    assert!(!has(&stripped, "custom/origin.sigs"));
    assert!(!part(&stripped, "_RELS/.RELS")
        .unwrap()
        .contains("origin.sigs"));
    let reopened = open(stripped);
    assert_eq!(texts(&reopened), ["signed"]);
    assert!(reopened
        .apply_edits_bytes(&edit, &EditOptions::default())
        .is_ok());
}

// ---- DE-010: Markdown ----

fn md_doc(blocks: Vec<MdBlock>) -> MarkdownDoc {
    MarkdownDoc {
        blocks,
        footnotes: Vec::new(),
    }
}

fn text(s: &str) -> MdInline {
    MdInline::Text(s.to_string())
}

fn link(url: &str, label: &str) -> MdInline {
    MdInline::Link {
        url: url.to_string(),
        children: vec![text(label)],
    }
}

fn png(w: u32, h: u32) -> Vec<u8> {
    let mut bytes = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
    bytes.extend(w.to_be_bytes());
    bytes.extend(h.to_be_bytes());
    bytes.extend([8, 6, 0, 0, 0, 0, 0, 0, 0]);
    bytes
}

#[test]
fn only_web_and_mail_links_become_hyperlinks() {
    let urls = [
        ("https://example.com/a b", true),
        ("HTTP://example.com", true),
        ("mailto:a@example.com", true),
        ("docs/readme.md?x=1:2", true),
        ("javascript:alert(1)", false),
        ("JaVaScRiPt:alert(1)", false),
        (" javascript:alert(1)", false),
        ("file:///C:/secret.txt", false),
        ("data:text/html,<b>x</b>", false),
        ("https://example.com/\nnext", false),
        ("vbscript:msgbox", false),
    ];
    let inlines = urls.iter().map(|(u, _)| link(u, "label")).collect();
    let bytes =
        DocxDocument::from_markdown_doc_bytes(&md_doc(vec![MdBlock::Paragraph(inlines)])).unwrap();
    let rels = part(&bytes, DOC_RELS).unwrap();
    let doc = part(&bytes, DOC).unwrap();
    for (url, safe) in urls {
        let escaped = url
            .replace(' ', "%20")
            .replace('&', "&amp;")
            .replace('<', "&lt;");
        assert_eq!(
            rels.contains(&format!("Target=\"{escaped}\"")),
            safe,
            "{url}"
        );
    }
    let linked = urls.iter().filter(|u| u.1).count();
    assert_eq!(doc.matches("<w:hyperlink").count(), linked);
    assert_eq!(
        doc.matches("label").count(),
        urls.len(),
        "unsafe links keep their text"
    );
    // a bookmark link stays a link
    let anchor = md_doc(vec![MdBlock::Paragraph(vec![link("#intro", "see")])]);
    let bytes = DocxDocument::from_markdown_doc_bytes(&anchor).unwrap();
    assert!(part(&bytes, DOC)
        .unwrap()
        .contains(r#"<w:hyperlink w:anchor="intro""#));
}

#[test]
fn markdown_export_writes_unsafe_links_as_text() {
    let body = r#"<w:p><w:hyperlink r:id="rId7"><w:r><w:t>bad</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> and </w:t></w:r><w:hyperlink r:id="rId8"><w:r><w:t>good</w:t></w:r></w:hyperlink></w:p><w:sectPr/>"#;
    let ext = |id: &str, url: &str| {
        format!(
            r#"<Relationship Id="{id}" Type="{REL}/hyperlink" Target="{url}" TargetMode="External"/>"#
        )
    };
    let links = ext("rId7", "javascript:alert(1)") + &ext("rId8", "https://example.com");
    let doc = open(package(body, &links, "", &[]));
    let md = doc.to_clean_markdown(&CleanMarkdownOptions::default());
    assert_eq!(md, "bad and [good](https://example.com)\n");
}

fn tracked(kind: &str, text: &str) -> String {
    let tag = if kind == "del" { "delText" } else { "t" };
    format!(
        r#"<w:{kind} w:id="9" w:author="a" w:date="2026-01-01T00:00:00Z"><w:r><w:{tag}>{text}</w:{tag}></w:r></w:{kind}>"#
    )
}

fn view(doc: &DocxDocument, revisions: MarkdownRevisionView) -> String {
    doc.to_clean_markdown(&CleanMarkdownOptions {
        revisions,
        ..CleanMarkdownOptions::default()
    })
}

#[test]
fn code_blocks_and_table_rows_follow_the_revision_view() {
    let code = format!(
        r#"<w:p><w:pPr><w:pStyle w:val="CodeBlock"/></w:pPr><w:r><w:t>let x = </w:t></w:r>{}{}</w:p>"#,
        tracked("ins", "new"),
        tracked("del", "old")
    );
    let del_row = format!(
        r#"<w:tr><w:trPr><w:del w:id="3" w:author="a" w:date="2026-01-01T00:00:00Z"/></w:trPr><w:tc><w:p>{}</w:p></w:tc></w:tr>"#,
        tracked("del", "gone")
    );
    let table = format!(
        "<w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr>{del_row}</w:tbl>",
        para("head")
    );
    let doc = simple(&format!("{code}{table}<w:p/><w:sectPr/>"));
    let accepted = view(&doc, MarkdownRevisionView::Accepted);
    assert!(
        accepted.contains("let x = new\n") && !accepted.contains("old"),
        "{accepted}"
    );
    assert!(!accepted.contains("gone"), "{accepted}");
    let original = view(&doc, MarkdownRevisionView::Original);
    assert!(
        original.contains("let x = old\n") && !original.contains("new"),
        "{original}"
    );
    assert!(original.contains("| gone |"), "{original}");
    let marked = view(&doc, MarkdownRevisionView::Marked);
    assert!(marked.contains("let x = {++new++}{--old--}"), "{marked}");
    assert!(marked.contains("| ~~gone~~ |"), "{marked}");
}

#[test]
fn equations_and_opt_in_parts_follow_their_paragraph() {
    let md = md_doc(vec![
        MdBlock::Paragraph(vec![
            text("Area "),
            MdInline::Math {
                latex: "x^{2}".into(),
                display: false,
            },
        ]),
        MdBlock::Paragraph(vec![MdInline::Math {
            latex: "\\frac{a}{b}".into(),
            display: true,
        }]),
    ]);
    let doc = DocxDocument::from_markdown_doc(&md).unwrap();
    assert!(doc_part(&doc, DOC)
        .contains(r#"xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#));
    let eqs = doc.equations();
    assert_eq!(eqs.len(), 2);
    let out = doc.to_clean_markdown(&CleanMarkdownOptions::default());
    let inline = format!("Area\n\n${}$", eqs[0].latex);
    let display = format!("$$\n{}\n$$", eqs[1].latex);
    assert!(out.contains(&inline) && out.contains(&display), "{out}");

    let bad = md_doc(vec![MdBlock::Paragraph(vec![MdInline::Math {
        latex: "\\frac{1}".into(),
        display: false,
    }])]);
    assert!(DocxDocument::from_markdown_doc_bytes(&bad).is_err());
}

#[test]
fn text_boxes_charts_and_headers_are_written_only_when_asked_for() {
    let chart = r#"<w:p><w:r><w:t>Sales</w:t></w:r><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId9"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#;
    let chart_part = format!(
        r#"{HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:tx><c:v>Q</c:v></c:tx><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#
    );
    let header = format!(r#"{HEAD}<w:hdr {NS}>{}</w:hdr>"#, para("머리글"));
    let body = format!(
        r#"{}{chart}<w:sectPr><w:headerReference w:type="default" r:id="rId10"/></w:sectPr>"#,
        para("본문")
    );
    let doc_rels =
        rel("rId9", "chart", "charts/chart1.xml") + &rel("rId10", "header", "header1.xml");
    let more = format!(r#"<Override PartName="/word/header1.xml" ContentType="{CT}.header+xml"/>"#);
    let doc = open(package(
        &body,
        &doc_rels,
        &more,
        &[
            ("word/charts/chart1.xml", chart_part.as_bytes()),
            ("word/header1.xml", header.as_bytes()),
        ],
    ));
    let boxed = DocEdit::InsertTextbox {
        path: "/body/p[1]".into(),
        paragraphs: vec!["상자 글".into()],
        width_emu: 914400,
        height_emu: 457200,
        x_emu: 0,
        y_emu: 0,
        wrap: FloatingWrap::None,
        fill_color: None,
        border_color: None,
    };
    let (doc, _) = doc
        .apply_edits_in_memory(&[boxed], &EditOptions::default())
        .unwrap();
    assert_eq!(doc.charts().len(), 1);
    assert_eq!(doc.textboxes().len(), 1);

    let plain = doc.to_clean_markdown(&CleanMarkdownOptions::default());
    assert_eq!(plain, "본문\n\nSales\n");
    let all = doc.to_clean_markdown(&CleanMarkdownOptions {
        textboxes: true,
        charts: true,
        headers_footers: true,
        ..CleanMarkdownOptions::default()
    });
    let title = &doc.charts()[0].chart_type;
    let want = format!("머리글\n\n본문\n\n상자 글\n\nSales\n\n| {title} | Q |\n| --- | --- |\n| A | 1 |\n| B | 2 |\n");
    assert_eq!(all, want);
}

#[test]
fn tasks_scripts_and_pictures_are_built() {
    let item = |checked: Option<bool>, label: &str| MdListItem {
        checked,
        blocks: vec![MdBlock::Paragraph(vec![text(label)])],
    };
    let picture = MdInline::Image {
        alt: "로고".into(),
        data: png(192, 96),
        ext: "PNG".into(),
    };
    let md = MarkdownDoc {
        blocks: vec![
            MdBlock::List {
                ordered: false,
                start: 1,
                items: vec![
                    item(Some(true), "done"),
                    item(Some(false), "todo"),
                    item(None, "plain"),
                ],
            },
            MdBlock::Paragraph(vec![
                text("E=mc"),
                MdInline::Superscript(vec![text("2")]),
                text(" H"),
                MdInline::Subscript(vec![text("2")]),
                text("O "),
                picture.clone(),
                MdInline::FootnoteRef("n".into()),
            ]),
        ],
        footnotes: vec![MdFootnote {
            label: "n".into(),
            blocks: vec![MdBlock::Paragraph(vec![
                picture,
                MdInline::Math {
                    latex: "y".into(),
                    display: false,
                },
            ])],
        }],
    };
    let bytes = DocxDocument::from_markdown_doc_bytes(&md).unwrap();
    let doc = open(bytes.clone());
    assert_eq!(&texts(&doc)[..3], ["☒ done", "☐ todo", "plain"]);
    let main = part(&bytes, DOC).unwrap();
    assert!(main.contains(r#"<w:vertAlign w:val="superscript"/>"#));
    assert!(main.contains(r#"<w:vertAlign w:val="subscript"/>"#));
    assert!(
        main.contains(r#"<wp:extent cx="1828800" cy="914400"/>"#),
        "192 x 96 px at 96 dpi"
    );
    assert!(main.contains(r#"descr="로고""#));
    assert!(!main.contains("xmlns:m="), "the body has no equation");
    let notes = part(&bytes, "word/footnotes.xml").unwrap();
    assert!(notes.contains("xmlns:m=") && notes.contains("<w:drawing>"));
    let types = part(&bytes, TYPES).unwrap();
    assert_eq!(
        types
            .matches(r#"<Default Extension="png" ContentType="image/png"/>"#)
            .count(),
        1
    );
    let image = format!("Type=\"{REL}/image\" Target=\"media/image1.png\"");
    assert!(part(&bytes, DOC_RELS).unwrap().contains(&image));
    let image = format!("Type=\"{REL}/image\" Target=\"media/image2.png\"");
    assert!(part(&bytes, "word/_rels/footnotes.xml.rels")
        .unwrap()
        .contains(&image));
    assert!(has(&bytes, "word/media/image1.png"));
    let out = doc.to_clean_markdown(&CleanMarkdownOptions::default());
    assert!(out.contains("E=mc<sup>2</sup> H<sub>2</sub>O"), "{out}");

    let wrong = md_doc(vec![MdBlock::Paragraph(vec![MdInline::Image {
        alt: String::new(),
        data: b"not a picture".to_vec(),
        ext: "png".into(),
    }])]);
    assert!(matches!(
        DocxDocument::from_markdown_doc_bytes(&wrong),
        Err(DocxError::InvalidImage(_))
    ));
}

// ---- DE-011: data-bound and deleted content controls ----

const STORE_ID: &str = "{6D3C0A5E-1B2C-4D5E-8F90-A1B2C3D4E5F6}";

fn bound(tag: &str, xpath: &str) -> String {
    format!(
        r#"<w:sdt><w:sdtPr><w:tag w:val="{tag}"/><w:dataBinding w:prefixMappings="xmlns:ns0='urn:people'" w:xpath="{xpath}" w:storeItemID="{}"/><w:text/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>old</w:t></w:r></w:p></w:sdtContent></w:sdt>"#,
        STORE_ID.to_lowercase()
    )
}

/// A document whose custom XML store holds a person's name and city.
fn bound_doc(body: &str) -> DocxDocument {
    let item = r#"<root><ns0:person xmlns:ns0="urn:people"><ns0:name>Old</ns0:name><ns0:city/></ns0:person></root>"#;
    let props = format!(
        r#"{HEAD}<ds:datastoreItem ds:itemID="{STORE_ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>"#
    );
    let item_rels = rels(&rel("rId1", "customXmlProps", "itemProps1.xml"));
    let more = r#"<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>"#;
    open(package(
        &format!("{body}<w:sectPr/>"),
        &rel("rId3", "customXml", "../customXml/item1.xml"),
        more,
        &[
            ("customXml/item1.xml", item.as_bytes()),
            ("customXml/_rels/item1.xml.rels", item_rels.as_bytes()),
            ("customXml/itemProps1.xml", props.as_bytes()),
        ],
    ))
}

fn set_text(selector: &str, value: &str) -> DocEdit {
    DocEdit::SetSdtValue {
        selector: selector.to_string(),
        value: SdtValue::Text(value.to_string()),
    }
}

#[test]
fn a_bound_control_writes_its_store_and_its_text_together() {
    let body = bound("name", "/root[1]/ns0:person[1]/ns0:name[1]")
        + &bound("city", "/root/ns0:person/ns0:city");
    let doc = bound_doc(&body);
    let edits = [
        set_text("tag:name", "A<B & C"),
        set_text("tag:city", "서울"),
    ];
    let (bytes, outcome) = doc
        .apply_edits_bytes(&edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, 2);
    let item = part(&bytes, "customXml/item1.xml").unwrap();
    // the second edit keeps what the first one staged in the same store
    assert!(
        item.contains("<ns0:name>A&lt;B &amp; C</ns0:name>"),
        "{item}"
    );
    assert!(item.contains("<ns0:city>서울</ns0:city>"), "{item}");
    let main = part(&bytes, DOC).unwrap();
    assert!(
        main.contains("A&lt;B &amp; C") && main.contains("서울"),
        "{main}"
    );
}

#[test]
fn a_binding_that_names_no_single_text_node_refuses_the_batch() {
    let cases = [
        "/root/ns0:person[@id='1']/ns0:name",
        "/root/ns0:person[2]/ns0:name",
        "/root/ns0:person/ns0:name/text()",
        "/root/ns0:person",
        "/root/ns0:person/ns0:missing",
        "/root/ns1:person/ns0:name",
        "//ns0:name",
    ];
    for xpath in cases {
        let doc = bound_doc(&(bound("name", xpath) + &bound("ok", "/root/ns0:person/ns0:city")));
        let edits = [set_text("tag:ok", "fine"), set_text("tag:name", "x")];
        let err = doc.apply_edits_bytes(&edits, &EditOptions::default());
        assert!(
            matches!(err, Err(DocxError::InvalidEdit(_))),
            "{xpath}: {err:?}"
        );
    }
    // a binding to a store the package does not have keeps the original refusal
    let other = bound("name", "/root/ns0:person/ns0:name").replace(
        &STORE_ID.to_lowercase(),
        "{00000000-0000-0000-0000-000000000000}",
    );
    let doc = bound_doc(&other);
    let Err(DocxError::Unsupported(message)) =
        doc.apply_edits_bytes(&[set_text("tag:name", "x")], &EditOptions::default())
    else {
        panic!("a missing store must be refused");
    };
    assert_eq!(
        message,
        "custom XML data-bound content control cannot be edited without updating its customXml store"
    );
}

fn sdt(tag: &str, lock: &str, content: &str) -> String {
    let lock = match lock {
        "" => String::new(),
        lock => format!(r#"<w:lock w:val="{lock}"/>"#),
    };
    format!(
        r#"<w:sdt><w:sdtPr><w:tag w:val="{tag}"/>{lock}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
    )
}

fn delete(selector: &str, keep_content: bool) -> DocEdit {
    DocEdit::DeleteSdt {
        selector: selector.to_string(),
        keep_content,
    }
}

fn deleted(doc: &DocxDocument, edit: DocEdit) -> Result<DocxDocument, DocxError> {
    Ok(doc
        .apply_edits_in_memory(&[edit], &EditOptions::default())?
        .0)
}

#[test]
fn deleting_a_control_keeps_or_drops_what_it_holds() {
    let body = format!("{}{}<w:sectPr/>", sdt("a", "", &para("안쪽")), para("뒤"));
    let doc = simple(&body);
    let kept = deleted(&doc, delete("tag:a", true)).unwrap();
    assert!(kept.sdts().is_empty());
    assert_eq!(texts(&kept), ["안쪽", "뒤"]);
    let dropped = deleted(&doc, delete("tag:a", false)).unwrap();
    assert_eq!(texts(&dropped), ["뒤"]);

    let inline = format!(
        "<w:p><w:r><w:t xml:space=\"preserve\">앞 </w:t></w:r>{}</w:p><w:sectPr/>",
        sdt("i", "", "<w:r><w:t>값</w:t></w:r>")
    );
    let doc = simple(&inline);
    assert_eq!(
        texts(&deleted(&doc, delete("tag:i", true)).unwrap()),
        ["앞 값"]
    );
    assert_eq!(
        texts(&deleted(&doc, delete("tag:i", false)).unwrap()),
        ["앞 "]
    );

    // a cell left without a paragraph gets an empty one
    let cell = format!(
        "<w:tbl><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl><w:p/><w:sectPr/>",
        sdt("c", "", &para("셀"))
    );
    let emptied = deleted(&simple(&cell), delete("tag:c", false)).unwrap();
    assert!(doc_part(&emptied, DOC).contains("<w:tc><w:p/></w:tc>"));
    let BodyBlock::Table(t) = &emptied.blocks()[0] else {
        panic!("the table stays");
    };
    assert_eq!(t.rows[0].cells[0].blocks.len(), 1);
}

#[test]
fn locks_on_the_control_its_ancestors_and_its_descendants_refuse_a_delete() {
    let refused = |body: &str, edit: DocEdit| {
        let doc = simple(&format!("{body}<w:sectPr/>"));
        matches!(deleted(&doc, edit), Err(DocxError::InvalidEdit(_)))
    };
    for lock in ["sdtLocked", "sdtContentLocked"] {
        for keep in [true, false] {
            assert!(
                refused(&sdt("a", lock, &para("x")), delete("tag:a", keep)),
                "{lock} {keep}"
            );
        }
    }
    assert!(refused(
        &sdt("a", "contentLocked", &para("x")),
        delete("tag:a", false)
    ));
    assert!(!refused(
        &sdt("a", "contentLocked", &para("x")),
        delete("tag:a", true)
    ));

    let nested = |outer: &str, inner: &str| sdt("outer", outer, &sdt("inner", inner, &para("x")));
    for lock in ["contentLocked", "sdtContentLocked"] {
        assert!(
            refused(&nested(lock, ""), delete("tag:inner", true)),
            "{lock}"
        );
    }
    for lock in ["sdtLocked", "sdtContentLocked"] {
        assert!(
            refused(&nested("", lock), delete("tag:outer", false)),
            "{lock}"
        );
    }
    // keeping the content keeps the locked control inside it
    assert!(!refused(
        &nested("", "sdtLocked"),
        delete("tag:outer", true)
    ));
}

#[test]
fn forms_protection_refuses_deleting_a_control() {
    let settings = format!(
        r#"{HEAD}<w:settings {NS}><w:documentProtection w:edit="forms" w:enforcement="1"/></w:settings>"#
    );
    let more =
        format!(r#"<Override PartName="/word/settings.xml" ContentType="{CT}.settings+xml"/>"#);
    let body = format!("{}<w:sectPr/>", sdt("a", "", &para("x")));
    let doc = open(package(
        &body,
        &rel("rId2", "settings", "settings.xml"),
        &more,
        &[("word/settings.xml", settings.as_bytes())],
    ));
    let err = deleted(&doc, delete("tag:a", true)).err();
    assert!(
        matches!(err, Some(DocxError::ProtectedDocument { .. })),
        "{err:?}"
    );
}

// ---- DE-011: sanitize ----

/// An OOXML package with core properties, signed when `signed`.
fn embedded(signed: bool) -> Vec<u8> {
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>"#
    );
    let root = rels(
        &(rel("rId1", "officeDocument", DOC)
            + r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>"#),
    );
    let core = format!(
        r#"{HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Secret Author</dc:creator></cp:coreProperties>"#
    );
    let xml = format!("{HEAD}<w:document {NS}><w:body><w:p/></w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        (TYPES, types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("docProps/core.xml", core.as_bytes()),
        (DOC, xml.as_bytes()),
    ];
    if signed {
        parts.push(("_xmlsignatures/origin.sigs", b"".as_slice()));
    }
    OpcPackage::create(&parts).unwrap().source_bytes().to_vec()
}

/// A document carrying custom XML, printer settings, a glossary (sharing a picture with the
/// body), an ActiveX control, an attached template, embedded objects and an AUTHOR field.
fn loaded(signed_embedding: bool) -> DocxDocument {
    let body = format!(
        r#"{}<w:p><w:r><w:object><w:control r:id="rId6" w:name="CheckBox1"/></w:object></w:r></w:p><w:p><w:fldSimple w:instr=" AUTHOR "><w:r><w:t>Jane Doe</w:t></w:r></w:fldSimple></w:p><w:p><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:embed="rId9"/></w:drawing></w:r></w:p><w:sectPr/>"#,
        bound("name", "/root/ns0:person/ns0:name")
    );
    let doc_rels = [
        rel("rId2", "settings", "settings.xml"),
        rel("rId3", "customXml", "../customXml/item1.xml"),
        rel(
            "rId4",
            "printerSettings",
            "printerSettings/printerSettings1.bin",
        ),
        rel("rId5", "glossaryDocument", "glossary/document.xml"),
        rel("rId6", "control", "activeX/activeX1.xml"),
        rel("rId7", "package", "embeddings/Doc1.docx"),
        rel("rId8", "oleObject", "embeddings/oleObject1.bin"),
        rel("rId9", "image", "media/image1.png"),
    ]
    .concat();
    let settings = format!(
        r#"{HEAD}<w:settings {NS}><w:attachedTemplate r:id="rId1"/><w:rsids><w:rsidRoot w:val="00A1B2C3"/></w:rsids></w:settings>"#
    );
    let settings_rels = rels(
        &(format!(
            r#"<Relationship Id="rId1" Type="{REL}/attachedTemplate" Target="file:///C:/Templates/Secret.dotm" TargetMode="External"/>"#
        ) + &rel(
            "rId2",
            "printerSettings",
            "printerSettings/printerSettings1.bin",
        )),
    );
    let glossary = format!(r#"{HEAD}<w:glossaryDocument {NS}><w:docParts/></w:glossaryDocument>"#);
    let glossary_rels =
        rels(&(rel("rId1", "styles", "styles.xml") + &rel("rId2", "image", "../media/image1.png")));
    let glossary_styles = format!(r#"{HEAD}<w:styles {NS}/>"#);
    let active_x = r#"<ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX" ax:classid="{8BD21D40-EC42-11CE-9E0D-00AA006002F3}"/>"#;
    let active_x_rels = rels(&rel("rId1", "activeXControlBinary", "activeX1.bin"));
    let item =
        r#"<root><ns0:person xmlns:ns0="urn:people"><ns0:name>Old</ns0:name></ns0:person></root>"#;
    let props = format!(
        r#"{HEAD}<ds:datastoreItem ds:itemID="{STORE_ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>"#
    );
    let item_rels = rels(&rel("rId1", "customXmlProps", "itemProps1.xml"));
    let more = [
        r#"<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.printerSettings"/>"#.to_string(),
        r#"<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/>"#.to_string(),
        r#"<Default Extension="png" ContentType="image/png"/>"#.to_string(),
        format!(r#"<Override PartName="/word/settings.xml" ContentType="{CT}.settings+xml"/>"#),
        format!(r#"<Override PartName="/word/glossary/document.xml" ContentType="{CT}.document.glossary+xml"/>"#),
        format!(r#"<Override PartName="/word/glossary/styles.xml" ContentType="{CT}.styles+xml"/>"#),
        r#"<Override PartName="/word/activeX/activeX1.xml" ContentType="application/vnd.ms-office.activeX+xml"/>"#.to_string(),
        r#"<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>"#.to_string(),
    ]
    .concat();
    let embedding = embedded(signed_embedding);
    let png = png(1, 1);
    open(package(
        &body,
        &doc_rels,
        &more,
        &[
            ("word/settings.xml", settings.as_bytes()),
            ("word/_rels/settings.xml.rels", settings_rels.as_bytes()),
            (
                "word/printerSettings/printerSettings1.bin",
                b"\0printer".as_slice(),
            ),
            ("word/glossary/document.xml", glossary.as_bytes()),
            (
                "word/glossary/_rels/document.xml.rels",
                glossary_rels.as_bytes(),
            ),
            ("word/glossary/styles.xml", glossary_styles.as_bytes()),
            ("word/activeX/activeX1.xml", active_x.as_bytes()),
            (
                "word/activeX/_rels/activeX1.xml.rels",
                active_x_rels.as_bytes(),
            ),
            ("word/activeX/activeX1.bin", b"\0ocx".as_slice()),
            ("word/embeddings/Doc1.docx", embedding.as_slice()),
            (
                "word/embeddings/oleObject1.bin",
                b"\xD0\xCF\x11\xE0 not a zip".as_slice(),
            ),
            ("word/media/image1.png", png.as_slice()),
            ("customXml/item1.xml", item.as_bytes()),
            ("customXml/_rels/item1.xml.rels", item_rels.as_bytes()),
            ("customXml/itemProps1.xml", props.as_bytes()),
        ],
    ))
}

fn everything() -> SanitizeOptions {
    SanitizeOptions {
        remove_custom_xml: true,
        remove_printer_settings: true,
        remove_glossary: true,
        remove_active_x: true,
        remove_attached_template: true,
        remove_embedded_properties: true,
        clear_property_field_caches: true,
        ..SanitizeOptions::default()
    }
}

#[test]
fn the_new_sanitize_options_are_off_by_default() {
    let options = SanitizeOptions::default();
    assert_eq!(
        everything(),
        SanitizeOptions {
            remove_custom_xml: true,
            remove_printer_settings: true,
            remove_glossary: true,
            remove_active_x: true,
            remove_attached_template: true,
            remove_embedded_properties: true,
            clear_property_field_caches: true,
            ..options.clone()
        }
    );
    let doc = loaded(false);
    let (bytes, _) = doc.sanitize_bytes(&options).unwrap();
    for kept in [
        "customXml/item1.xml",
        "word/printerSettings/printerSettings1.bin",
        "word/glossary/document.xml",
        "word/activeX/activeX1.bin",
    ] {
        assert!(has(&bytes, kept), "{kept}");
    }
    let main = part(&bytes, DOC).unwrap();
    assert!(
        main.contains("<w:control") && main.contains("Jane Doe") && main.contains("dataBinding")
    );
    assert!(part(&bytes, "word/settings.xml")
        .unwrap()
        .contains("attachedTemplate"));
    let inner = part_bytes(&bytes, "word/embeddings/Doc1.docx");
    assert!(part(&inner, "docProps/core.xml").is_some());
}

fn part_bytes(bytes: &[u8], name: &str) -> Vec<u8> {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package.read_part(name).unwrap()
}

#[test]
fn sanitize_removes_what_a_document_carries_beyond_its_text() {
    let doc = loaded(false);
    let (bytes, outcome) = doc.sanitize_bytes(&everything()).unwrap();
    for gone in [
        "customXml/item1.xml",
        "customXml/itemProps1.xml",
        "customXml/_rels/item1.xml.rels",
        "word/printerSettings/printerSettings1.bin",
        "word/glossary/document.xml",
        "word/glossary/styles.xml",
        "word/glossary/_rels/document.xml.rels",
        "word/activeX/activeX1.xml",
        "word/activeX/activeX1.bin",
    ] {
        assert!(!has(&bytes, gone), "{gone}");
        assert!(
            outcome.removed_parts.iter().any(|p| p == gone) || gone.contains("_rels"),
            "{gone}"
        );
    }
    // a picture the glossary shared with the body stays
    assert!(has(&bytes, "word/media/image1.png"));
    let types = part(&bytes, TYPES).unwrap();
    for override_ in ["glossary", "activeX", "itemProps"] {
        assert!(!types.contains(override_), "{override_}: {types}");
    }
    let doc_rels = part(&bytes, DOC_RELS).unwrap();
    for kind in [
        "customXml",
        "printerSettings",
        "glossaryDocument",
        "/control",
    ] {
        assert!(!doc_rels.contains(kind), "{kind}: {doc_rels}");
    }
    assert!(doc_rels.contains("media/image1.png"));
    let main = part(&bytes, DOC).unwrap();
    assert!(
        !main.contains("<w:control") && !main.contains("dataBinding"),
        "{main}"
    );
    assert!(
        main.contains("<w:t>old</w:t>"),
        "a bound control keeps its text"
    );
    assert!(
        main.contains("AUTHOR") && !main.contains("Jane Doe"),
        "{main}"
    );
    // the settings part loses the template and, from the same staged bytes, its rsids
    let settings = part(&bytes, "word/settings.xml").unwrap();
    assert!(
        !settings.contains("attachedTemplate") && !settings.contains("rsid"),
        "{settings}"
    );
    let settings_rels = part(&bytes, "word/_rels/settings.xml.rels").unwrap();
    assert!(!settings_rels.contains("Secret.dotm") && !settings_rels.contains("printerSettings"));
    // the embedded package loses its properties; the OLE object that is no ZIP is untouched
    let inner = part_bytes(&bytes, "word/embeddings/Doc1.docx");
    assert!(part(&inner, "docProps/core.xml").is_none());
    assert!(!part(&inner, "_rels/.rels")
        .unwrap()
        .contains("core-properties"));
    assert!(!part(&inner, TYPES).unwrap().contains("core.xml"));
    assert_eq!(
        part_bytes(&bytes, "word/embeddings/oleObject1.bin"),
        b"\xD0\xCF\x11\xE0 not a zip"
    );
    // what is left opens
    assert!(DocxDocument::from_bytes(bytes, OpcConfig::default()).is_ok());
}

#[test]
fn a_signed_embedded_package_is_refused_unless_signatures_are_stripped() {
    let doc = loaded(true);
    let err = doc.sanitize_bytes(&everything());
    assert!(matches!(err, Err(DocxError::Opc(_))), "{err:?}");
    let strip = SanitizeOptions {
        strip_signatures: true,
        ..everything()
    };
    let (bytes, _) = doc.sanitize_bytes(&strip).unwrap();
    let inner = part_bytes(&bytes, "word/embeddings/Doc1.docx");
    assert!(part(&inner, "docProps/core.xml").is_none());
    assert!(part(&inner, "_xmlsignatures/origin.sigs").is_none());
    // without asking for the embedded properties, a signed embedding is no obstacle
    let only = SanitizeOptions {
        remove_embedded_properties: false,
        ..everything()
    };
    assert!(doc.sanitize_bytes(&only).is_ok());
}

#[test]
fn comment_and_tracked_changes_protection_bound_the_new_options() {
    let protected = |edit: &str| {
        let settings = format!(
            r#"{HEAD}<w:settings {NS}><w:documentProtection w:edit="{edit}" w:enforcement="1"/></w:settings>"#
        );
        let more =
            format!(r#"<Override PartName="/word/settings.xml" ContentType="{CT}.settings+xml"/>"#);
        let body = r#"<w:p><w:fldSimple w:instr=" AUTHOR "><w:r><w:t>Jane</w:t></w:r></w:fldSimple></w:p><w:sectPr/>"#;
        open(package(
            body,
            &rel("rId2", "settings", "settings.xml"),
            &more,
            &[("word/settings.xml", settings.as_bytes())],
        ))
    };
    let comments_only = SanitizeOptions {
        remove_properties: false,
        remove_rsids: false,
        remove_hidden_text: false,
        accept_revisions: false,
        ..SanitizeOptions::default()
    };
    let doc = protected("comments");
    assert!(doc.sanitize_bytes(&comments_only).is_ok());
    let flags: [fn(&mut SanitizeOptions); 7] = [
        |o| o.remove_custom_xml = true,
        |o| o.remove_printer_settings = true,
        |o| o.remove_glossary = true,
        |o| o.remove_active_x = true,
        |o| o.remove_attached_template = true,
        |o| o.remove_embedded_properties = true,
        |o| o.clear_property_field_caches = true,
    ];
    for flag in flags {
        let mut opts = comments_only.clone();
        flag(&mut opts);
        let err = doc.sanitize_bytes(&opts);
        assert!(
            matches!(err, Err(DocxError::ProtectedDocument { .. })),
            "{opts:?}"
        );
        let forced = SanitizeOptions {
            force_unprotect: true,
            ..opts
        };
        assert!(doc.sanitize_bytes(&forced).is_ok());
    }
    // under tracked changes protection only emptying field results changes the text
    let doc = protected("trackedChanges");
    let mut opts = comments_only.clone();
    opts.remove_glossary = true;
    assert!(doc.sanitize_bytes(&opts).is_ok());
    opts.clear_property_field_caches = true;
    let err = doc.sanitize_bytes(&opts);
    assert!(
        matches!(err, Err(DocxError::ProtectedDocument { .. })),
        "{err:?}"
    );
}
