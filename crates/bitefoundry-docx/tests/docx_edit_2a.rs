//! Milestone 2A: style-aware reading, blank documents and surgical paragraph edits (in-place
//! anchors, formatting-only edits, automatic Track Changes). Fixtures are shared with
//! `bitefoundry-opc` and only read.

use bitefoundry_docx::{
    DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent, InlineSegment,
    ParagraphAlign, ParagraphData, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcError, OpcPackage, PackagePatch};
use std::fs;
use std::io::{Cursor, Read};
use std::path::{Path, PathBuf};
use zip::ZipArchive;

const DOC: &str = "word/document.xml";
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#;
const P2: &str = "/body/p[2]";

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../bitefoundry-opc/tests/fixtures")
        .join(name)
}

fn scratch(test: &str) -> PathBuf {
    let dir = Path::new(env!("CARGO_TARGET_TMPDIR"))
        .join("docx_edit_2a")
        .join(test);
    let _ = fs::remove_dir_all(&dir);
    fs::create_dir_all(&dir).unwrap();
    dir
}

fn document(inner: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{inner}<w:sectPr/></w:body></w:document>"#
    )
}

/// `contract_kr.docx` with parts replaced.
fn synth(parts: &[(&str, &[u8])]) -> DocxDocument {
    let package = OpcPackage::open(fixture("contract_kr.docx")).unwrap();
    let mut patch = PackagePatch::default();
    for (name, bytes) in parts {
        patch.replace(*name, bytes.to_vec());
    }
    open_bytes(package.save_patched_to_bytes(&patch).unwrap())
}

fn synth_doc(inner: &str) -> DocxDocument {
    synth(&[(DOC, document(inner).as_bytes())])
}

fn contract() -> DocxDocument {
    DocxDocument::open(fixture("contract_kr.docx")).unwrap()
}

fn open_bytes(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(package: &[u8], name: &str) -> String {
    let package = OpcPackage::from_bytes(package.to_vec(), OpcConfig::default()).unwrap();
    String::from_utf8(package.read_part(name).unwrap()).unwrap()
}

fn para(doc: &DocxDocument, path: &str) -> ParagraphData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p,
        other => panic!("{path}: {other:?}"),
    }
}

fn body_texts(doc: &DocxDocument) -> Vec<String> {
    let count = doc.outline().body_paragraph_count;
    (1..=count)
        .map(|i| para(doc, &format!("/body/p[{i}]")).text)
        .collect()
}

fn run(text: &str) -> StyledRunInput {
    StyledRunInput {
        text: text.to_string(),
        ..StyledRunInput::default()
    }
}

/// The paragraph's plain text segments as edit input, exactly as read.
fn echo(p: &ParagraphData) -> Vec<StyledRunInput> {
    let runs = p.segments.iter().filter_map(|s| match s {
        InlineSegment::Text {
            text,
            bold,
            italic,
            underline,
            strike,
            font,
            font_size_half_pt,
            color,
            highlight,
            vert_align,
            hyperlink,
            shading,
            caps,
            small_caps,
            ..
        } => Some(StyledRunInput {
            text: text.clone(),
            bold: *bold,
            italic: *italic,
            underline: *underline,
            strike: *strike,
            font: font.clone(),
            font_size_half_pt: *font_size_half_pt,
            color: color.clone(),
            highlight: highlight.clone(),
            vert_align: *vert_align,
            hyperlink: hyperlink.clone(),
            shading: shading.clone(),
            caps: *caps,
            small_caps: *small_caps,
            char_style: None,
            underline_style: None,
            double_strike: None,
            letter_spacing_twips: None,
            east_asia_font: None,
        }),
        _ => None,
    });
    runs.collect()
}

/// The first text run of `path` as read, now saying `first`, followed by plain `rest`.
fn echo_with(doc: &DocxDocument, path: &str, first: &str, rest: &str) -> Vec<StyledRunInput> {
    let mut head = echo(&para(doc, path)).swap_remove(0);
    head.text = first.to_string();
    vec![head, run(rest)]
}

fn set(path: &str, runs: Vec<StyledRunInput>) -> DocEdit {
    DocEdit::SetParagraph {
        path: path.to_string(),
        runs,
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    }
}

fn insert(after: Option<&str>, text: &str) -> DocEdit {
    DocEdit::InsertParagraphAfter {
        after_path: after.map(str::to_string),
        runs: vec![run(text)],
        heading_level: None,
        align: None,
        style_id: None,
        list: None,
    }
}

fn delete(path: &str) -> DocEdit {
    DocEdit::DeleteParagraph {
        path: path.to_string(),
    }
}

fn opts() -> EditOptions {
    EditOptions {
        author: "박편집".to_string(),
        timestamp_utc: Some("2026-12-06T00:00:00Z".to_string()),
        strip_signatures: false,
        track_all_changes: false,
        force_unprotect: false,
    }
}

/// Applies `edits`; returns the new package, its main part and the reopened document.
fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> (Vec<u8>, String, DocxDocument) {
    let (bytes, outcome) = doc.apply_edits_bytes(edits, &opts()).unwrap();
    assert_eq!(outcome.applied, edits.len());
    let xml = part(&bytes, doc.main_part());
    (bytes.clone(), xml, open_bytes(bytes))
}

/// Text of every `<w:t>` in an XML fragment.
fn t_text(xml: &str) -> String {
    let mut out = String::new();
    for piece in xml.split("<w:t").skip(1) {
        if piece.starts_with('>') || piece.starts_with(' ') {
            let body = &piece[piece.find('>').unwrap() + 1..];
            out.push_str(&body[..body.find("</w:t>").unwrap()]);
        }
    }
    out
}

fn between<'a>(xml: &'a str, from: &str, to: &str) -> &'a str {
    let start = xml.find(from).unwrap_or_else(|| panic!("no {from}")) + from.len();
    &xml[start..start + xml[start..].find(to).unwrap_or_else(|| panic!("no {to}"))]
}

/// The n-th (1-based) body-level `<w:p>...</w:p>` of the synthetic or golden main part.
fn p_xml(xml: &str, n: usize) -> &str {
    let start = xml.match_indices("<w:p>").nth(n - 1).unwrap().0;
    &xml[start..start + xml[start..].find("</w:p>").unwrap() + 6]
}

fn ids(xml: &str, element: &str) -> Vec<u64> {
    let open = format!("<w:{element} w:id=\"");
    let found = xml.split(open.as_str()).skip(1);
    found
        .map(|s| s[..s.find('"').unwrap()].parse().unwrap())
        .collect()
}

fn entry_names(zip_bytes: &[u8]) -> Vec<String> {
    let mut zip = ZipArchive::new(Cursor::new(zip_bytes)).unwrap();
    (0..zip.len())
        .map(|i| zip.by_index_raw(i).unwrap().name().unwrap().into_owned())
        .collect()
}

/// Every entry but the main part is stored byte for byte as before.
fn assert_others_raw_copied(before: &[u8], after: &[u8]) {
    let raw = |bytes: &[u8]| {
        let mut zip = ZipArchive::new(Cursor::new(bytes)).unwrap();
        let len = zip.len();
        let entry = |i| {
            let mut entry = zip.by_index_raw(i).unwrap();
            let mut raw = Vec::new();
            entry.read_to_end(&mut raw).unwrap();
            (entry.name().unwrap().into_owned(), entry.crc32(), raw)
        };
        (0..len).map(entry).collect::<Vec<_>>()
    };
    let (before, after) = (raw(before), raw(after));
    assert_eq!(before.len(), after.len());
    for (old, new) in before.iter().zip(&after) {
        assert_eq!(old.0, new.0);
        if new.0 != DOC {
            assert_eq!(old, new, "{} was not raw-copied", new.0);
        }
    }
}

// ---- 1. reader: fonts, sizes, colors, alignment, revisions ----

#[test]
fn golden_contract_reads_run_formatting_from_runs_and_doc_defaults() {
    let doc = contract();
    let p1 = para(&doc, "/body/p[1]");
    assert!(!p1.has_revisions);
    assert_eq!(p1.align, ParagraphAlign::Left);
    let look = |i: usize| match &p1.segments[i] {
        InlineSegment::Text {
            font,
            font_size_half_pt,
            color,
            ..
        } => (font.clone(), *font_size_half_pt, color.clone()),
        other => panic!("{other:?}"),
    };
    let (korean, latin) = (
        Some("맑은 고딕".to_string()),
        Some("Times New Roman".to_string()),
    );
    assert_eq!(look(0), (korean.clone(), Some(22), None), "eastAsia font");
    assert_eq!(look(1), (latin, Some(22), Some("1F4E79".to_string())));
    assert_eq!(look(2), (korean, Some(22), Some("1F4E79".to_string())));
    assert!(para(&doc, P2).has_revisions);
    assert!(para(&doc, "/body/p[3]").has_revisions);
}

#[test]
fn styles_inherit_through_based_on_and_explicit_off_overrides() {
    let styles = format!(
        r##"<?xml version="1.0"?><w:styles {NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="Batang"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Base"><w:basedOn w:val="Loop"/><w:rPr><w:b/><w:i/><w:color w:val="#ff0000"/><w:sz w:val="30"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/><w:rPr><w:rFonts w:hAnsi="Georgia"/><w:b w:val="0"/><w:u w:val="single"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Loop"><w:basedOn w:val="Base"/><w:rPr><w:strike/></w:rPr></w:style><w:style w:type="character" w:styleId="Ch"><w:rPr><w:sz w:val="99"/></w:rPr></w:style></w:styles>"##
    );
    let body = r#"<w:p><w:pPr><w:pStyle w:val="Child"/><w:jc w:val="both"/></w:pPr><w:r><w:t>abc</w:t></w:r><w:r><w:rPr><w:i w:val="false"/><w:color w:val="auto"/><w:sz w:val="44"/></w:rPr><w:t>한글</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:del w:id="1" w:author="a"/></w:rPr></w:pPr><w:r><w:t>plain</w:t></w:r></w:p><w:p><w:pPr><w:jc w:val="end"/></w:pPr></w:p>"#;
    let doc = synth(&[
        ("word/styles.xml", styles.as_bytes()),
        (DOC, document(body).as_bytes()),
    ]);
    let p1 = para(&doc, "/body/p[1]");
    assert_eq!(p1.align, ParagraphAlign::Justify);
    assert_eq!(
        p1.segments[0],
        InlineSegment::Text {
            text: "abc".into(),
            bold: false,
            italic: true,
            underline: true,
            strike: true,
            font: Some("Georgia".into()),
            font_size_half_pt: Some(30),
            color: Some("FF0000".into()),
            highlight: None,
            vert_align: None,
            hyperlink: None,
            shading: None,
            caps: false,
            small_caps: false,
            char_style: None,
            underline_style: None,
            double_strike: None,
            letter_spacing_twips: None,
            east_asia_font: Some("Batang".into()),
        },
        "Child -> Base -> Loop (cycle stops) -> docDefaults"
    );
    assert_eq!(
        p1.segments[1],
        InlineSegment::Text {
            text: "한글".into(),
            bold: false,
            italic: false,
            underline: true,
            strike: true,
            font: Some("Batang".into()),
            font_size_half_pt: Some(44),
            color: None,
            highlight: None,
            vert_align: None,
            hyperlink: None,
            shading: None,
            caps: false,
            small_caps: false,
            char_style: None,
            underline_style: None,
            double_strike: None,
            letter_spacing_twips: None,
            east_asia_font: None,
        },
        "direct formatting wins; auto color is no color"
    );
    let p2 = para(&doc, P2);
    assert_eq!(p2.align, ParagraphAlign::Center);
    assert!(p2.has_revisions, "paragraph-mark deletion");
    assert!(matches!(
        &p2.segments[0],
        InlineSegment::Text { font: Some(f), font_size_half_pt: Some(20), bold: false, .. } if f == "Arial"
    ));
    assert_eq!(para(&doc, "/body/p[3]").align, ParagraphAlign::Right);
}

// ---- 2. blank document ----

#[test]
fn blank_document_opens_edits_saves_and_reopens() {
    let blank = DocxDocument::create_blank().unwrap();
    assert_eq!(blank.outline().paragraph_count, 1);
    assert_eq!(body_texts(&blank), [""]);
    let dir = scratch("blank");
    let dst = dir.join("new.docx");
    let edits = [
        DocEdit::SetParagraph {
            path: "/body/p[1]".into(),
            runs: vec![StyledRunInput {
                bold: true,
                ..run("제목")
            }],
            align: Some(ParagraphAlign::Center),
            spacing: None,
            indent: None,
            page_break_before: None,
            edit_hyperlinks: false,
            preserve_base_style: false,
        },
        DocEdit::InsertParagraphAfter {
            after_path: Some("/body/p[1]".into()),
            runs: vec![run("Chapter\tone\nline two")],
            heading_level: Some(2),
            align: Some(ParagraphAlign::Right),
            style_id: None,
            list: None,
        },
    ];
    let outcome = blank.apply_edits_save(&dst, &edits, &opts()).unwrap();
    assert_eq!(outcome.created_paths, ["/body/p[2]"]);
    assert_eq!(outcome.tracked_revisions_added, 0);

    let saved = DocxDocument::open(&dst).unwrap();
    assert_eq!(body_texts(&saved), ["제목", "Chapter\tone\nline two"]);
    let (p1, p2) = (para(&saved, "/body/p[1]"), para(&saved, P2));
    assert_eq!(p1.align, ParagraphAlign::Center);
    assert!(matches!(
        &p1.segments[0],
        InlineSegment::Text { bold: true, font: Some(f), font_size_half_pt: Some(22), .. } if f == "Malgun Gothic"
    ));
    assert_eq!(
        (p2.heading_level, p2.align),
        (Some(2), ParagraphAlign::Right)
    );
    assert_eq!(saved.outline().headings.len(), 1);
    let xml = part(&fs::read(&dst).unwrap(), DOC);
    assert!(xml.contains(r#"<w:pPr><w:pStyle w:val="Heading2"/><w:jc w:val="right"/><w:outlineLvl w:val="1"/></w:pPr>"#));
    assert!(xml.contains("<w:tab/>") && xml.contains("<w:br/>"));
    assert!(xml.ends_with("</w:sectPr></w:body></w:document>"));

    // a second save on top of the first
    let again = saved
        .apply_edits_save(&dst, &[delete("/body/p[1]")], &opts())
        .unwrap();
    assert_eq!(again.applied, 1);
    let reopened = DocxDocument::open(&dst).unwrap();
    assert_eq!(body_texts(&reopened), ["Chapter\tone\nline two"]);
}

// ---- 3. plain paragraph: anchors stay in place, formatting-only edits ----

#[test]
fn plain_edit_keeps_the_bookmark_around_its_text_and_untouched_runs_verbatim() {
    let source = fs::read(fixture("contract_kr.docx")).unwrap();
    let doc = contract();
    let mut runs = echo(&para(&doc, "/body/p[1]"));
    runs.splice(
        1..4,
        [StyledRunInput {
            text: "ACME".into(),
            ..runs[1].clone()
        }],
    );
    let (bytes, xml, out) = apply(&doc, &[set("/body/p[1]", runs)]);

    assert_eq!(
        p_xml(&xml, 1),
        r#"<w:p><w:r><w:t xml:space="preserve">본 계약은 </w:t></w:r><w:bookmarkStart w:id="10" w:name="bm_client"/><w:r><w:rPr><w:b/><w:color w:val="1F4E79"/></w:rPr><w:t xml:space="preserve">ACME</w:t></w:r><w:bookmarkEnd w:id="10"/><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">과(와) 체결합니다.</w:t></w:r></w:p>"#
    );
    let p1 = para(&out, "/body/p[1]");
    assert_eq!(p1.text, "본 계약은 ACME과(와) 체결합니다.");
    assert_eq!(p1.bookmark_names, ["bm_client"]);
    assert!(
        !xml.contains("<w:ins w:id=\"23\""),
        "a plain paragraph is edited without redlines"
    );
    assert_eq!(out.revisions(), doc.revisions());
    assert_eq!(out.comments(), doc.comments());
    assert_others_raw_copied(&source, &bytes);

    // text typed next to existing text joins that run's formatting
    let mut runs = echo(&p1);
    runs[2].text = "과(와) 오늘 체결합니다.".into();
    let (_, xml, _) = apply(&out, &[set("/body/p[1]", runs)]);
    assert!(p_xml(&xml, 1).ends_with(
        r#"<w:bookmarkEnd w:id="10"/><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">과(와) 오늘 체결합니다.</w:t></w:r></w:p>"#
    ));
}

#[test]
fn formatting_only_edit_restyles_runs_without_touching_text_or_parts() {
    let source = fs::read(fixture("contract_kr.docx")).unwrap();
    let doc = contract();
    let before = para(&doc, "/body/p[1]");
    let mut runs = echo(&before);
    for run in &mut runs {
        run.font = Some("Batang".into());
        run.font_size_half_pt = Some(28);
        run.color = Some("#1f4e79".into());
    }
    let (bytes, xml, out) = apply(&doc, &[set("/body/p[1]", runs)]);
    let after = para(&out, "/body/p[1]");
    assert_eq!(after.text, before.text);
    assert_eq!(after.bookmark_names, ["bm_client"]);
    let bookmarked = between(&xml, r#"w:name="bm_client"/>"#, "<w:bookmarkEnd");
    assert_eq!(t_text(bookmarked), "{{회사명}}");
    for segment in &after.segments {
        assert!(matches!(
            segment,
            InlineSegment::Text { font: Some(f), font_size_half_pt: Some(28), color: Some(c), .. }
                if f == "Batang" && c == "1F4E79"
        ));
    }
    let bold = |p: &ParagraphData| -> String {
        let bold = p.segments.iter().filter_map(|s| match s {
            InlineSegment::Text {
                text, bold: true, ..
            } => Some(text.as_str()),
            _ => None,
        });
        bold.collect()
    };
    assert_eq!(
        (bold(&after), bold(&before)),
        ("{{회사".into(), "{{회사".into())
    );
    assert!(xml.contains(r#"<w:rPr><w:rFonts w:ascii="Batang" w:hAnsi="Batang" w:eastAsia="Batang"/><w:b/><w:color w:val="1F4E79"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>"#));

    let fonts = |b: &[u8]| {
        entry_names(b)
            .iter()
            .filter(|n| n.starts_with("word/fonts/"))
            .count()
    };
    let added_font_parts = fonts(&bytes) - fonts(&source);
    assert_eq!(added_font_parts, 0);
    assert_others_raw_copied(&source, &bytes);

    // echoing a paragraph back changes nothing but can still set the alignment
    let edit = DocEdit::SetParagraph {
        path: "/body/p[1]".into(),
        runs: echo(&before),
        align: Some(ParagraphAlign::Justify),
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    };
    let (_, xml, out) = apply(&doc, &[edit]);
    let original = part(&source, DOC);
    let expected =
        p_xml(&original, 1).replacen("<w:p>", r#"<w:p><w:pPr><w:jc w:val="both"/></w:pPr>"#, 1);
    assert_eq!(p_xml(&xml, 1), expected);
    assert_eq!(para(&out, "/body/p[1]").align, ParagraphAlign::Justify);

    // without `preserve_base_style` every run takes the look of its input
    let edit = DocEdit::SetParagraph {
        path: "/body/p[1]".into(),
        runs: vec![run(&before.text)],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    };
    let (_, xml, out) = apply(&doc, &[edit]);
    assert_eq!(para(&out, "/body/p[1]").text, before.text);
    assert!(!p_xml(&xml, 1).contains("<w:rPr>"));
    assert!(p_xml(&xml, 1).contains(r#"<w:bookmarkStart w:id="10" w:name="bm_client"/><w:r><w:t xml:space="preserve">{{회사명}}</w:t></w:r><w:bookmarkEnd w:id="10"/>"#));
}

#[test]
fn jc_is_replaced_or_placed_in_schema_order() {
    let doc = synth_doc(
        r#"<w:p><w:pPr><w:keepNext/><w:jc w:val="left"/><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p><w:p><w:pPr><w:keepNext/><w:rPr><w:b/></w:rPr></w:pPr></w:p><w:p><w:pPr/></w:p><w:p><w:pPr><w:keepNext/></w:pPr></w:p>"#,
    );
    let center = |n: usize| DocEdit::SetParagraph {
        path: format!("/body/p[{n}]"),
        runs: vec![run("a")],
        align: Some(ParagraphAlign::Center),
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: true,
    };
    let (_, xml, _) = apply(&doc, &[center(1), center(2), center(3), center(4)]);
    let jc = r#"<w:jc w:val="center"/>"#;
    assert!(xml.contains(&format!(
        "<w:p><w:pPr><w:keepNext/>{jc}<w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>"
    )));
    assert!(xml.contains(&format!(r#"<w:p><w:pPr><w:keepNext/>{jc}<w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">a</w:t></w:r></w:p>"#)));
    assert!(xml.contains(&format!("<w:p><w:pPr>{jc}</w:pPr><w:r>")));
    assert!(xml.contains(&format!("<w:p><w:pPr><w:keepNext/>{jc}</w:pPr><w:r>")));
}

// ---- 4. automatic Track Changes ----

#[test]
fn editing_inside_an_insertion_splits_it_into_sibling_insertions() {
    let source = fs::read(fixture("contract_kr.docx")).unwrap();
    let doc = contract();
    let edits = [set(P2, vec![run("지급 기한은 1X5일 이내입니다.")])];
    let (bytes, outcome) = doc.apply_edits_bytes(&edits, &opts()).unwrap();
    assert_eq!(
        outcome.tracked_revisions_added, 2,
        "new insertion + continued right half"
    );
    let xml = part(&bytes, DOC);
    assert_eq!(
        p_xml(&xml, 2),
        r#"<w:p><w:commentRangeStart w:id="30"/><w:r><w:t xml:space="preserve">지급 기한은 </w:t></w:r><w:del w:id="21" w:author="이검토" w:date="2026-12-02T10:00:00Z"><w:r><w:delText>30일</w:delText></w:r></w:del><w:ins w:id="20" w:author="김법무" w:date="2026-12-01T09:00:00Z"><w:r><w:t xml:space="preserve">1</w:t></w:r></w:ins><w:ins w:id="23" w:author="박편집" w:date="2026-12-06T00:00:00Z"><w:r><w:t xml:space="preserve">X</w:t></w:r></w:ins><w:ins w:id="24" w:author="김법무" w:date="2026-12-01T09:00:00Z"><w:r><w:t xml:space="preserve">5일</w:t></w:r></w:ins><w:commentRangeEnd w:id="30"/><w:r><w:commentReference w:id="30"/></w:r><w:r><w:t> 이내입니다.</w:t></w:r></w:p>"#
    );
    let scope = between(
        &xml,
        r#"<w:commentRangeStart w:id="30"/>"#,
        "<w:commentRangeEnd",
    );
    assert_eq!(t_text(scope), "지급 기한은 1X5일");
    assert_others_raw_copied(&source, &bytes);

    let out = open_bytes(bytes);
    let p2 = para(&out, P2);
    assert_eq!(p2.text, "지급 기한은 1X5일 이내입니다.");
    assert_eq!(p2.comment_ids, ["30"]);
    let mut expected_comments = doc.comments().to_vec();
    expected_comments[0].quoted_text = Some("지급 기한은 1X5일".to_string());
    // the inserted character moved the range end
    expected_comments[0].end_char = Some(11);
    assert_eq!(out.comments(), expected_comments.as_slice());
    let inserted: Vec<_> = p2
        .segments
        .iter()
        .filter_map(|s| match s {
            InlineSegment::Inserted {
                id, author, text, ..
            } => Some((id.as_str(), author.as_deref().unwrap(), text.as_str())),
            _ => None,
        })
        .collect();
    assert_eq!(
        inserted,
        [
            ("20", "김법무", "1"),
            ("23", "박편집", "X"),
            ("24", "김법무", "5일")
        ]
    );

    // ids keep counting across a batch, and a second edit sees the first one's result
    let edits = [
        set(P2, vec![run("지급 기한은 1X5일 이내입니다.")]),
        set(P2, vec![run("지급 기한은 1XY5일 이내입니다!")]),
        set("/body/p[3]", vec![run("경계: {{경계토큰}}")]),
    ];
    let (bytes, outcome) = doc.apply_edits_bytes(&edits, &opts()).unwrap();
    let xml = part(&bytes, DOC);
    let mut all = [ids(&xml, "ins"), ids(&xml, "del")].concat();
    all.sort_unstable();
    assert_eq!(
        all,
        [20, 21, 22, 23, 24, 25, 26, 27, 28],
        "unique, all new ones above 22"
    );
    assert_eq!(outcome.tracked_revisions_added, 6);
    for piece in xml.split("<w:ins ").skip(1) {
        let inner = &piece[..piece.find("</w:ins>").unwrap()];
        assert!(!inner.contains("<w:ins"), "nested <w:ins>: {inner}");
    }
    let out = open_bytes(bytes);
    assert_eq!(para(&out, P2).text, "지급 기한은 1XY5일 이내입니다!");
    assert_eq!(para(&out, "/body/p[3]").text, "경계: {{경계토큰}}");
    assert!(xml.contains(r#"<w:del w:id="28" w:author="박편집" w:date="2026-12-06T00:00:00Z"><w:r><w:delText xml:space="preserve"> 테스트</w:delText></w:r></w:del>"#));
}

#[test]
fn tracked_deletions_nest_in_insertions_and_keep_tabs_and_breaks() {
    let doc = contract();
    let edits = [set(P2, vec![run("지급은 1일\t이내\n입니다.")])];
    let (_, xml, out) = apply(&doc, &edits);
    let p2 = p_xml(&xml, 2);
    assert_eq!(para(&out, P2).text, "지급은 1일\t이내\n입니다.");
    // the deletion inside 김법무's insertion stays inside it
    assert!(p2.contains(r#"<w:ins w:id="20" w:author="김법무" w:date="2026-12-01T09:00:00Z"><w:r><w:t xml:space="preserve">1</w:t></w:r><w:del w:id="24" w:author="박편집" w:date="2026-12-06T00:00:00Z"><w:r><w:delText xml:space="preserve">5</w:delText></w:r></w:del><w:r><w:t xml:space="preserve">일</w:t></w:r></w:ins>"#));
    assert!(p2.contains(r#"<w:del w:id="23" w:author="박편집" w:date="2026-12-06T00:00:00Z"><w:r><w:delText xml:space="preserve"> 기한</w:delText></w:r></w:del>"#));
    assert!(p2.contains(r#"<w:del w:id="21" w:author="이검토" w:date="2026-12-02T10:00:00Z"><w:r><w:delText>30일</w:delText></w:r></w:del>"#));
    assert!(p2.contains(r#"<w:r><w:tab/></w:r></w:ins>"#) || p2.contains("<w:tab/>"));
    assert!(p2.contains("<w:br/>"));
    let deleted: String = out
        .revisions()
        .iter()
        .filter(|r| r.author.as_deref() == Some("박편집") && r.id != "25" && r.id != "27")
        .map(|r| r.text.clone())
        .collect();
    assert!(
        deleted.contains(" 기한") && deleted.contains('5'),
        "{deleted}"
    );

    // an existing tab and break deleted from a revised paragraph stay elements
    let doc = synth_doc(
        r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>a</w:t><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t></w:r><w:ins w:id="7" w:author="x"><w:r><w:t>d</w:t></w:r></w:ins></w:p>"#,
    );
    let (bytes, outcome) = doc
        .apply_edits_bytes(
            &[set("/body/p[1]", echo_with(&doc, "/body/p[1]", "ac", "d"))],
            &EditOptions::default(),
        )
        .unwrap();
    assert_eq!(outcome.tracked_revisions_added, 1);
    let xml = part(&bytes, DOC);
    let date = between(&xml, r#"<w:del w:id="8" w:author="user" w:date=""#, "\"");
    assert!(
        date.len() == 20 && date.ends_with('Z') && date.starts_with("20"),
        "{date}"
    );
    assert!(xml.contains(&format!(
        r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">a</w:t></w:r><w:del w:id="8" w:author="user" w:date="{date}"><w:r><w:rPr><w:b/></w:rPr><w:tab/><w:delText xml:space="preserve">b</w:delText><w:br/></w:r></w:del><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">c</w:t></w:r><w:ins w:id="7" w:author="x"><w:r><w:t>d</w:t></w:r></w:ins></w:p>"#
    )), "{xml}");
}

#[test]
fn distant_changes_redline_only_what_changed() {
    let doc = synth_doc(
        r#"<w:p><w:r><w:t>The quick brown fox jumps over the lazy dog</w:t></w:r><w:del w:id="3" w:author="x"><w:r><w:delText>!</w:delText></w:r></w:del></w:p>"#,
    );
    let (_, xml, out) = apply(
        &doc,
        &[set(
            "/body/p[1]",
            vec![run("The slow brown fox jumps over the lazy cat")],
        )],
    );
    assert_eq!(
        para(&out, "/body/p[1]").text,
        "The slow brown fox jumps over the lazy cat"
    );
    assert!(
        xml.contains(r#"<w:t xml:space="preserve"> brown fox jumps over the lazy </w:t>"#),
        "{xml}"
    );
    let redlined: usize = out
        .revisions()
        .iter()
        .filter(|r| r.id != "3")
        .map(|r| r.text.chars().count())
        .sum();
    assert_eq!(
        redlined,
        "quick".len() + "slow".len() + "dog".len() + "cat".len()
    );
}

// ---- 5. batches, structure, markers, fields ----

#[test]
fn every_edit_addresses_the_document_as_the_previous_edit_left_it() {
    let doc = synth_doc(
        r#"<w:p><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r></w:p><w:p><w:r><w:t>C</w:t></w:r></w:p>"#,
    );
    let edits = [
        delete("/body/p[1]"),
        set("/body/p[1]", vec![run("B2")]),
        insert(Some(" /body/p[2] "), "D"),
        insert(None, "first"),
        insert(Some("/body/p[1]"), "second"),
    ];
    let (bytes, outcome) = doc.apply_edits_bytes(&edits, &opts()).unwrap();
    assert_eq!(
        outcome.created_paths,
        ["/body/p[3]", "/body/p[1]", "/body/p[2]"]
    );
    let out = open_bytes(bytes.clone());
    assert_eq!(body_texts(&out), ["first", "second", "B2", "C", "D"]);
    assert!(part(&bytes, DOC).ends_with("D</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"));
}

#[test]
fn inserts_after_tables_and_in_cells_and_sole_paragraphs_survive_deletion() {
    let doc = contract();
    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    let edits = [
        insert(Some("/body/tbl[1]"), "표 다음"),
        insert(Some(cell), "셀 둘째"),
        delete(cell),
        delete(cell),
        insert(Some("/body/p[5]"), "끝"),
    ];
    let (bytes, outcome) = doc.apply_edits_bytes(&edits, &opts()).unwrap();
    let cell2 = "/body/tbl[1]/tr[1]/tc[1]/p[2]";
    assert_eq!(outcome.created_paths, ["/body/p[4]", cell2, "/body/p[6]"]);
    let xml = part(&bytes, DOC);
    assert!(
        xml.contains("<w:tr><w:tc><w:p/></w:tc><w:tc>"),
        "sole cell paragraph becomes empty"
    );
    assert!(xml.contains(r#"</w:tbl><w:p w14:paraId="00000001"><w:r><w:t xml:space="preserve">표 다음</w:t></w:r></w:p><w:p><mc:AlternateContent>"#));
    assert!(xml.ends_with(r#"끝</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>"#));
    let out = open_bytes(bytes);
    assert_eq!(out.outline().table_count, 1);
    assert_eq!(para(&out, cell).text, "");

    let blank = DocxDocument::create_blank().unwrap();
    let (_, xml, out) = apply(&blank, &[delete("/body/p[1]")]);
    assert_eq!(body_texts(&out), [""]);
    assert!(xml.contains("<w:body><w:p/><w:sectPr>"));
}

#[test]
fn deleting_a_paragraph_moves_unpaired_range_markers_to_a_neighbour() {
    let body = r#"<w:p><w:bookmarkStart w:id="1" w:name="span"/><w:bookmarkStart w:id="2" w:name="local"/><w:r><w:t>A</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p><w:p><w:r><w:t>B</w:t></w:r><w:commentRangeStart w:id="5"/></w:p><w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>C</w:t></w:r><w:commentRangeEnd w:id="5"/><w:bookmarkEnd w:id="1"/></w:p>"#;
    let doc = synth_doc(body);
    let count = |xml: &str| {
        [
            "<w:bookmarkStart w:id=\"1\"",
            "<w:bookmarkEnd w:id=\"1\"",
            "<w:commentRangeStart w:id=\"5\"",
            "<w:commentRangeEnd w:id=\"5\"",
            "w:name=\"local\"",
        ]
        .map(|m| xml.matches(m).count())
    };

    let (_, xml, out) = apply(&doc, &[delete(P2)]);
    assert_eq!(count(&xml), [1, 1, 1, 1, 1]);
    assert!(xml.contains(
        r#"<w:p><w:pPr><w:keepNext/></w:pPr><w:commentRangeStart w:id="5"/><w:r><w:t>C</w:t></w:r>"#
    ));
    assert_eq!(body_texts(&out), ["A", "C"]);

    let (_, xml, out) = apply(&doc, &[delete("/body/p[1]")]);
    assert_eq!(
        count(&xml),
        [1, 1, 1, 1, 0],
        "the paired bookmark goes with its paragraph"
    );
    assert!(xml.contains(
        r#"<w:body><w:p><w:bookmarkStart w:id="1" w:name="span"/><w:r><w:t>B</w:t></w:r>"#
    ));
    assert_eq!(para(&out, "/body/p[1]").bookmark_names, ["span"]);

    let (_, xml, _) = apply(&doc, &[delete("/body/p[3]")]);
    assert_eq!(count(&xml), [1, 1, 1, 1, 1]);
    assert!(xml.contains(r#"<w:commentRangeStart w:id="5"/><w:commentRangeEnd w:id="5"/><w:bookmarkEnd w:id="1"/></w:p><w:sectPr/>"#));

    let (_, xml, out) = apply(&doc, &[delete(P2), delete(P2), delete("/body/p[1]")]);
    assert_eq!(
        count(&xml),
        [0; 5],
        "pairs reunited in one paragraph go with it"
    );
    assert!(xml.contains("<w:body><w:p/><w:sectPr/>"));
    assert_eq!(body_texts(&out), [""]);
    let sole = DocxDocument::create_blank().unwrap();
    let (_, _, sole) = apply(&sole, &[insert(None, "x"), delete(P2)]);
    assert_eq!(body_texts(&sole), ["x"]);
}

fn crossing(err: DocxError) -> (String, String) {
    match err {
        DocxError::TokenCrossesBoundary { path, boundary, .. } => (path, boundary),
        other => panic!("expected TokenCrossesBoundary, got {other:?}"),
    }
}

#[test]
fn text_inside_fields_and_other_containers_is_protected_but_text_around_it_is_not() {
    let body = r#"<w:p><w:r><w:t>before </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>REF x</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>one</w:t></w:r></w:p><w:p><w:r><w:t>two</w:t></w:r></w:p><w:p><w:r><w:t>three</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t> after</w:t></w:r></w:p><w:p><w:r><w:t>see </w:t></w:r><w:hyperlink w:anchor="x"><w:r><w:t>link</w:t></w:r></w:hyperlink><w:r><w:t> here</w:t></w:r></w:p>"#;
    let doc = synth_doc(body);
    let try_edit = |edit: DocEdit| doc.apply_edits_bytes(&[edit], &opts()).map(|_| ());
    let field = |path: &str| (path.to_string(), "<w:fldChar>".to_string());

    let err = try_edit(set(P2, vec![run("2")])).unwrap_err();
    assert_eq!(crossing(err), field(P2));
    let err = try_edit(set("/body/p[1]", vec![run("before 1")])).unwrap_err();
    assert_eq!(crossing(err), field("/body/p[1]"));
    for path in ["/body/p[1]", P2, "/body/p[3]"] {
        assert_eq!(crossing(try_edit(delete(path)).unwrap_err()), field(path));
    }
    let err = try_edit(insert(Some(P2), "x")).unwrap_err();
    assert_eq!(crossing(err), field(P2));
    let err = try_edit(set("/body/p[4]", vec![run("see lnk here")])).unwrap_err();
    assert_eq!(
        crossing(err),
        ("/body/p[4]".to_string(), "<w:hyperlink>".to_string())
    );

    let edits = [
        set("/body/p[1]", vec![run("BEFORE: one")]),
        set("/body/p[3]", vec![run("three, AFTER")]),
        set("/body/p[4]", vec![run("See the link over here")]),
        insert(Some("/body/p[3]"), "new"),
        delete("/body/p[5]"),
    ];
    let (_, xml, out) = apply(&doc, &edits);
    assert_eq!(
        body_texts(&out),
        ["BEFORE: one", "two", "three, AFTER", "new"]
    );
    assert_eq!(xml.matches("<w:fldChar ").count(), 3);
    let (_, xml, _) = apply(
        &doc,
        &[set("/body/p[4]", vec![run("See the link over here")])],
    );
    assert!(xml.contains(r#"<w:t xml:space="preserve">See the </w:t></w:r><w:hyperlink w:anchor="x"><w:r><w:t>link</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> over here</w:t></w:r></w:p>"#), "{xml}");
}

// ---- 6. signatures, failed batches, validation ----

#[test]
fn signed_document_is_refused_unless_signatures_are_stripped() {
    let src = fixture("negative/signed_doc.docx");
    let doc = DocxDocument::open(&src).unwrap();
    assert!(doc.outline().digitally_signed);
    let dir = scratch("signed");
    let dst = dir.join("out.docx");
    fs::write(&dst, b"keep me").unwrap();
    let edits = [set("/body/p[1]", vec![run("서명 해제 후 편집")])];

    let err = doc.apply_edits_save(&dst, &edits, &opts()).unwrap_err();
    assert!(
        matches!(err, DocxError::Opc(OpcError::DigitallySigned(_))),
        "{err:?}"
    );
    assert_eq!(fs::read(&dst).unwrap(), b"keep me");
    assert_eq!(fs::read_dir(&dir).unwrap().count(), 1, "no temp file left");

    let strip = EditOptions {
        strip_signatures: true,
        ..opts()
    };
    let outcome = doc.apply_edits_save(&dst, &edits, &strip).unwrap();
    assert!(outcome.signature_stripped);
    let saved = DocxDocument::open(&dst).unwrap();
    assert!(!saved.outline().digitally_signed);
    assert_eq!(para(&saved, "/body/p[1]").text, "서명 해제 후 편집");
    let bytes = fs::read(&dst).unwrap();
    assert!(!entry_names(&bytes)
        .iter()
        .any(|n| n.contains("_xmlsignatures")));
    assert!(!part(&bytes, "[Content_Types].xml").contains("digital-signature"));
    assert!(!part(&bytes, "_rels/.rels").contains("digital-signature"));

    // the option changes nothing on an unsigned document
    let (_, outcome) = contract().apply_edits_bytes(&edits, &strip).unwrap();
    assert!(!outcome.signature_stripped);
}

#[test]
fn invalid_or_failing_edits_write_nothing() {
    let doc = contract();
    let dir = scratch("invalid");
    let dst = dir.join("out.docx");
    let ok = set("/body/p[1]", vec![run("ok")]);
    let styled = |f: fn(&mut StyledRunInput)| {
        let mut r = run("x");
        f(&mut r);
        set("/body/p[1]", vec![r])
    };
    let invalid = [
        set("/body/p[1]", vec![run("nul\0")]),
        set("/body/p[1]", vec![run("bell\u{7}")]),
        styled(|r| r.color = Some("12345".into())),
        styled(|r| r.color = Some("auto".into())),
        styled(|r| r.font_size_half_pt = Some(1)),
        styled(|r| r.font_size_half_pt = Some(3201)),
        DocEdit::InsertParagraphAfter {
            after_path: None,
            runs: vec![],
            heading_level: Some(10),
            align: None,
            style_id: None,
            list: None,
        },
        DocEdit::InsertTable {
            after_path: None,
            rows: 0,
            cols: 1,
        },
        DocEdit::TableDeleteRow {
            table_path: "/body/tbl[1]".into(),
            row: 0,
        },
        DocEdit::DeleteImage {
            path: "/body/p[1]".into(),
            drawing_index: 0,
        },
    ];
    for bad in invalid {
        let err = doc
            .apply_edits_save(&dst, &[ok.clone(), bad.clone()], &opts())
            .unwrap_err();
        assert!(matches!(err, DocxError::InvalidEdit(_)), "{bad:?}: {err:?}");
    }
    let err = doc
        .apply_edits_save(&dst, &[ok.clone(), delete("/body/p[9]")], &opts())
        .unwrap_err();
    assert!(matches!(err, DocxError::TargetNotFound(p) if p == "/body/p[9]"));
    let err = doc
        .apply_edits_save(&dst, &[ok.clone(), set("/body/tbl[1]", vec![])], &opts())
        .unwrap_err();
    assert!(matches!(err, DocxError::TargetNotFound(_)));
    let err = doc
        .apply_edits_save(&dst, &[ok.clone(), delete("body/p[1]")], &opts())
        .unwrap_err();
    assert!(matches!(err, DocxError::InvalidPath(_)));
    // p[4] holds only mc:AlternateContent, which is kept as is; p[3] ends in an insertion
    let err = doc
        .apply_edits_save(&dst, &[ok, set("/body/p[9]", vec![run("x")])], &opts())
        .unwrap_err();
    assert!(matches!(err, DocxError::TargetNotFound(_)));
    assert!(!dst.exists());
    assert_eq!(fs::read_dir(&dir).unwrap().count(), 0);

    let (_, xml, out) = apply(&doc, &[set("/body/p[4]", vec![run("추가 & <글>")])]);
    assert_eq!(para(&out, "/body/p[4]").text, "추가 & <글>");
    assert!(xml.contains(r#"</mc:AlternateContent><w:r><w:t xml:space="preserve">추가 &amp; &lt;글&gt;</w:t></w:r></w:p>"#));
}

// ---- 7. UTF-8 BOM ----

#[test]
fn bom_main_part_survives_set_insert_and_delete() {
    let xml = document(
        r#"<w:p><w:r><w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>B</w:t></w:r><w:ins w:id="4" w:author="x"><w:r><w:t>!</w:t></w:r></w:ins></w:p><w:p><w:r><w:t>C</w:t></w:r></w:p>"#,
    );
    let doc = synth(&[(DOC, format!("\u{feff}{xml}").as_bytes())]);
    for edits in [
        vec![set("/body/p[1]", vec![run("A1")])],
        vec![insert(Some("/body/p[1]"), "new")],
        vec![delete("/body/p[1]")],
        vec![
            set(P2, vec![run("B2!")]),
            insert(None, "top"),
            delete("/body/p[4]"),
        ],
    ] {
        let (bytes, _) = doc.apply_edits_bytes(&edits, &opts()).unwrap();
        let package = OpcPackage::from_bytes(bytes.clone(), OpcConfig::default()).unwrap();
        let raw = package.read_part(DOC).unwrap();
        assert!(
            raw.starts_with(b"\xEF\xBB\xBF<?xml"),
            "exactly one BOM, at the start"
        );
        assert_eq!(raw.windows(3).filter(|w| w == b"\xEF\xBB\xBF").count(), 1);
        let texts = body_texts(&open_bytes(bytes));
        match edits.len() {
            3 => assert_eq!(texts, ["top", "A", "B2!"]),
            _ => assert!(texts.len() >= 2, "{texts:?}"),
        }
    }
    let field = document(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:t>locked</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
    );
    let doc = synth(&[(DOC, format!("\u{feff}{field}").as_bytes())]);
    let err = doc
        .apply_edits_bytes(&[set("/body/p[1]", vec![run("x")])], &opts())
        .unwrap_err();
    match err {
        DocxError::TokenCrossesBoundary {
            byte_offset, token, ..
        } => {
            let raw = format!("\u{feff}{field}");
            assert_eq!(token, "locked");
            assert!(
                raw[byte_offset..].starts_with("<w:r><w:t>locked"),
                "offset counts the BOM"
            );
        }
        other => panic!("{other:?}"),
    }
}
