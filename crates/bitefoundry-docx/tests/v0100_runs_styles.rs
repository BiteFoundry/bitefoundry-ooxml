//! v0.10.0 rich authoring: character style, underline style, double strike, character spacing
//! and East Asian font of a run, highlight "none", UpsertStyle, SetDocDefaults, the built-in
//! styles added with them, and the list kinds and numbering restart of ListSpec.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocxDocument, DocxError, EditOptions, InlineSegment, ListKind, ListSpec,
    ParagraphAlign, ParagraphSpacing, StyleParaProps, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const MAIN: &str = "word/document.xml";
const STYLES_PART: &str = "word/styles.xml";
const NUMBERING: &str = "word/numbering.xml";
const NORMAL: &str = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#;
const DEFAULT_FONT: &str = r#"<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>"#;
/// Strong is bold, Marked highlights in yellow.
const CHARS: &str = r#"<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="character" w:styleId="Marked"><w:name w:val="Marked"/><w:rPr><w:highlight w:val="yellow"/></w:rPr></w:style>"#;

/// A document with body, the styles part styles and, when given, the numbering part.
fn doc(body: &str, styles: &str, numbering: Option<&str>) -> DocxDocument {
    let mut kinds = vec![("styles", styles)];
    kinds.extend(numbering.map(|n| ("numbering", n)));
    let (mut types, mut rels, mut extra) = (String::new(), String::new(), Vec::new());
    for (kind, inner) in kinds {
        types.push_str(&format!(
            r#"<Override PartName="/word/{kind}.xml" ContentType="{CT}.{kind}+xml"/>"#
        ));
        rels.push_str(&format!(
            r#"<Relationship Id="rId{kind}" Type="{REL}/{kind}" Target="{kind}.xml"/>"#
        ));
        extra.push((
            format!("word/{kind}.xml"),
            format!("{HEAD}<w:{kind} {NS}>{inner}</w:{kind}>"),
        ));
    }
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/>{types}</Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        (MAIN, main.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(n, x)| (n.as_str(), x.as_bytes())));
    open(OpcPackage::create(&parts).unwrap().source_bytes().to_vec())
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// Applies edits and reopens the result.
fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> DocxDocument {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    open(bytes)
}

/// Why the batch of one edit is refused.
fn refused(doc: &DocxDocument, edit: DocEdit) -> String {
    match doc.apply_edits_bytes(&[edit], &EditOptions::default()) {
        Err(DocxError::InvalidEdit(why)) => why,
        other => panic!("not refused as an invalid edit: {:?}", other.map(|o| o.1)),
    }
}

fn part(doc: &DocxDocument, name: &str) -> String {
    String::from_utf8(doc.read_part_bytes(name).unwrap()).unwrap()
}

/// The inside of the root element of the styles part.
fn styles_xml(doc: &DocxDocument) -> String {
    let xml = part(doc, STYLES_PART);
    let from = xml.find("<w:styles").unwrap();
    let from = from + xml[from..].find('>').unwrap() + 1;
    xml[from..xml.rfind("</w:styles>").unwrap()].to_string()
}

/// The <w:style> of id in the styles part.
fn style_xml(doc: &DocxDocument, id: &str) -> String {
    let xml = styles_xml(doc);
    let at = xml.find(&format!(r#"w:styleId="{id}""#)).unwrap();
    let from = xml[..at].rfind("<w:style ").unwrap();
    let to = from + xml[from..].find("</w:style>").unwrap() + "</w:style>".len();
    xml[from..to].to_string()
}

fn body(doc: &DocxDocument) -> String {
    let main = part(doc, MAIN);
    let (from, to) = (
        main.find("<w:body>").unwrap() + 8,
        main.rfind("<w:sectPr").unwrap(),
    );
    main[from..to].to_string()
}

fn assert_in_order(xml: &str, needles: &[&str]) {
    let at: Vec<usize> = needles
        .iter()
        .map(|n| xml.find(n).unwrap_or_else(|| panic!("no {n} in {xml}")))
        .collect();
    assert!(at.windows(2).all(|w| w[0] < w[1]), "{needles:?} in {xml}");
}

fn run(text: &str) -> StyledRunInput {
    StyledRunInput {
        text: text.to_string(),
        ..StyledRunInput::default()
    }
}

fn set(path: &str, runs: Vec<StyledRunInput>, preserve: bool) -> DocEdit {
    DocEdit::SetParagraph {
        path: path.to_string(),
        runs,
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: preserve,
    }
}

/// The text runs of paragraph index of the body.
fn texts(doc: &DocxDocument, index: usize) -> Vec<InlineSegment> {
    let BodyBlock::Paragraph(p) = &doc.blocks()[index] else {
        panic!("block {index} is not a paragraph");
    };
    let text = |s: &&InlineSegment| matches!(s, InlineSegment::Text { .. });
    p.segments.iter().filter(text).cloned().collect()
}

fn plain_doc() -> DocxDocument {
    let styles = format!("{NORMAL}{CHARS}");
    doc("<w:p><w:r><w:t>Hello</w:t></w:r></w:p>", &styles, None)
}

// ---- run typography ----

fn rich(text: &str) -> StyledRunInput {
    StyledRunInput {
        font: Some("Georgia".into()),
        underline: true,
        char_style: Some("Strong".into()),
        underline_style: Some("double".into()),
        double_strike: Some(true),
        letter_spacing_twips: Some(40),
        east_asia_font: Some("Batang".into()),
        // what the reader shows of the character style
        bold: true,
        ..run(text)
    }
}

/// The five run attributes of [rich] as a read run shows them.
fn assert_rich(seg: &InlineSegment) {
    let InlineSegment::Text {
        font,
        bold,
        underline,
        strike,
        char_style,
        underline_style,
        double_strike,
        letter_spacing_twips,
        east_asia_font,
        ..
    } = seg
    else {
        panic!("{seg:?} is not text");
    };
    assert_eq!(font.as_deref(), Some("Georgia"));
    assert!(*bold && *underline && !*strike, "{seg:?}");
    assert_eq!(char_style.as_deref(), Some("Strong"));
    assert_eq!(underline_style.as_deref(), Some("double"));
    assert_eq!(*double_strike, Some(true));
    assert_eq!(*letter_spacing_twips, Some(40));
    assert_eq!(east_asia_font.as_deref(), Some("Batang"));
}

#[test]
fn the_five_run_attributes_are_written_in_schema_order_and_read_back() {
    for preserve in [false, true] {
        let after = apply(
            &plain_doc(),
            &[set("/body/p[1]", vec![rich("Hello")], preserve)],
        );
        let xml = body(&after);
        assert_in_order(
            &xml,
            &[
                r#"<w:rStyle w:val="Strong"/>"#,
                r#"<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="Batang"/>"#,
                "<w:dstrike/>",
                r#"<w:spacing w:val="40"/>"#,
                r#"<w:u w:val="double"/>"#,
            ],
        );
        // bold is the character style's, and a double strike is no strike
        assert!(
            !xml.contains("<w:b/>") && !xml.contains("<w:strike"),
            "{xml}"
        );
        let runs = texts(&after, 0);
        assert_eq!(runs.len(), 1, "{runs:?}");
        assert_rich(&runs[0]);
        // asking for the same again changes nothing
        let again = apply(&after, &[set("/body/p[1]", vec![rich("Hello")], preserve)]);
        assert_eq!(body(&again), xml);
    }
}

#[test]
fn a_new_paragraph_gets_the_five_run_attributes() {
    let insert = DocEdit::InsertParagraphAfter {
        after_path: Some("/body/p[1]".to_string()),
        runs: vec![rich("New")],
        style_id: None,
        heading_level: None,
        list: None,
        align: None,
    };
    let after = apply(&plain_doc(), &[insert]);
    let xml = body(&after);
    assert!(
        xml.contains(r#"<w:rPr><w:rStyle w:val="Strong"/><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="Batang"/><w:dstrike/><w:spacing w:val="40"/><w:u w:val="double"/></w:rPr>"#),
        "{xml}"
    );
    assert_rich(&texts(&after, 1)[0]);
}

/// A run with every attribute the five fields stand for, and more the engine does not manage.
const LIVE_RPR: &str = r#"<w:rPr><w:rStyle w:val="Strong"/><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="Batang" w:cs="Arial"/><w:bCs/><w:dstrike/><w:spacing w:val="-10"/><w:u w:val="wave" w:color="FF0000"/><w:lang w:val="en-US" w:eastAsia="ko-KR"/></w:rPr>"#;

fn live_doc() -> DocxDocument {
    let styles = format!("{NORMAL}{CHARS}");
    let body = format!("<w:p><w:r>{LIVE_RPR}<w:t>Hello</w:t></w:r></w:p>");
    doc(&body, &styles, None)
}

#[test]
fn a_live_run_reads_as_its_five_attributes() {
    let runs = texts(&live_doc(), 0);
    let InlineSegment::Text {
        font,
        strike,
        underline,
        char_style,
        underline_style,
        double_strike,
        letter_spacing_twips,
        east_asia_font,
        ..
    } = &runs[0]
    else {
        panic!("{runs:?}");
    };
    assert_eq!(font.as_deref(), Some("Georgia"));
    assert!(*underline && !*strike, "{runs:?}");
    assert_eq!(char_style.as_deref(), Some("Strong"));
    assert_eq!(underline_style.as_deref(), Some("wave"));
    assert_eq!(*double_strike, Some(true));
    assert_eq!(*letter_spacing_twips, Some(-10));
    assert_eq!(east_asia_font.as_deref(), Some("Batang"));
}

#[test]
fn fields_left_unset_keep_what_the_run_has() {
    // the look the reader shows, with none of the five fields named, and italic added
    let italic = StyledRunInput {
        font: Some("Georgia".into()),
        bold: true,
        italic: true,
        underline: true,
        ..run("Hello")
    };
    for preserve in [false, true] {
        let after = apply(
            &live_doc(),
            &[set("/body/p[1]", vec![italic.clone()], preserve)],
        );
        let xml = body(&after);
        let kept = [
            r#"<w:rStyle w:val="Strong"/>"#,
            "<w:bCs/><w:i/>",
            "<w:dstrike/>",
            r#"<w:spacing w:val="-10"/>"#,
            r#"<w:u w:val="wave" w:color="FF0000"/>"#,
            r#"<w:lang w:val="en-US" w:eastAsia="ko-KR"/></w:rPr>"#,
            r#"<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="Batang" w:cs="Arial"/>"#,
        ];
        for kept in kept {
            assert!(
                xml.contains(kept),
                "{kept} is gone from {xml} (preserve {preserve})"
            );
        }
        assert!(!xml.contains("<w:strike"), "{xml}");
    }
    // the Latin font going back to the paragraph's leaves the East Asian font the run names
    let unnamed = StyledRunInput {
        font: None,
        ..italic
    };
    let after = apply(&live_doc(), &[set("/body/p[1]", vec![unnamed], false)]);
    let xml = body(&after);
    assert!(
        xml.contains(r#"<w:rFonts w:eastAsia="Batang" w:cs="Arial"/>"#),
        "{xml}"
    );
}

#[test]
fn double_strike_and_strike_are_set_and_cleared_apart() {
    let styles = format!("{NORMAL}{CHARS}");
    let both = r#"<w:p><w:r><w:rPr><w:strike/><w:dstrike/><w:lang w:val="en-US"/></w:rPr><w:t>Hello</w:t></w:r></w:p>"#;
    let before = doc(both, &styles, None);
    let struck = |strike: bool, double: Option<bool>| StyledRunInput {
        strike,
        double_strike: double,
        ..run("Hello")
    };
    for preserve in [false, true] {
        let edit = |r: StyledRunInput| set("/body/p[1]", vec![r], preserve);
        // the double strike goes, the strike and the language stay
        let xml = body(&apply(&before, &[edit(struck(true, Some(false)))]));
        assert!(
            xml.contains(r#"<w:rPr><w:strike/><w:lang w:val="en-US"/></w:rPr>"#),
            "{xml}"
        );
        // the strike goes, the double strike is not asked about and stays
        let after = apply(&before, &[edit(struck(false, None))]);
        let xml = body(&after);
        assert!(
            xml.contains(r#"<w:rPr><w:dstrike/><w:lang w:val="en-US"/></w:rPr>"#),
            "{xml}"
        );
        let runs = texts(&after, 0);
        assert!(
            matches!(
                &runs[0],
                InlineSegment::Text {
                    strike: false,
                    double_strike: Some(true),
                    ..
                }
            ),
            "{runs:?}"
        );
        // and comes back on a run that has neither
        let xml = body(&apply(&plain_doc(), &[edit(struck(false, Some(true)))]));
        assert!(xml.contains("<w:rPr><w:dstrike/></w:rPr>"), "{xml}");
    }
}

#[test]
fn underline_defaults_to_single_and_none_switches_it_off() {
    let underlined = |style: Option<&str>| StyledRunInput {
        underline: true,
        underline_style: style.map(str::to_string),
        ..run("Hello")
    };
    let edit = |r: StyledRunInput| set("/body/p[1]", vec![r], false);
    let single = apply(&plain_doc(), &[edit(underlined(None))]);
    assert!(body(&single).contains(r#"<w:u w:val="single"/>"#));
    let runs = texts(&single, 0);
    assert!(
        matches!(
            &runs[0],
            InlineSegment::Text {
                underline: true,
                underline_style: None,
                ..
            }
        ),
        "{runs:?}"
    );
    for style in ["double", "dotted", "dash", "wave", "thick", "words"] {
        let after = apply(&single, &[edit(underlined(Some(style)))]);
        let xml = body(&after);
        assert!(xml.contains(&format!(r#"<w:u w:val="{style}"/>"#)), "{xml}");
        let runs = texts(&after, 0);
        let InlineSegment::Text {
            underline_style, ..
        } = &runs[0]
        else {
            panic!("{runs:?}");
        };
        assert_eq!(underline_style.as_deref(), Some(style));
    }
    let off = apply(&single, &[edit(underlined(Some("none")))]);
    assert!(!body(&off).contains("<w:u "), "{}", body(&off));
    let why = refused(&plain_doc(), edit(underlined(Some("squiggle"))));
    assert!(why.contains("squiggle"), "{why}");
}

#[test]
fn an_east_asian_font_alone_leaves_the_other_fonts_and_their_theme_fonts() {
    let themed = r#"<w:p><w:r><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cs="Arial"/></w:rPr><w:t>Hello</w:t></w:r></w:p>"#;
    let before = doc(themed, NORMAL, None);
    let batang = StyledRunInput {
        east_asia_font: Some("Batang".into()),
        ..run("Hello")
    };
    let after = apply(&before, &[set("/body/p[1]", vec![batang], true)]);
    let xml = body(&after);
    assert!(
        xml.contains(r#"<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:cs="Arial" w:eastAsia="Batang"/>"#),
        "{xml}"
    );
}

#[test]
fn a_run_of_a_character_style_the_document_lacks_is_refused() {
    let unknown = StyledRunInput {
        char_style: Some("Nope".into()),
        ..run("Hello")
    };
    let why = refused(&plain_doc(), set("/body/p[1]", vec![unknown], false));
    assert!(why.contains("Nope"), "{why}");
}

// ---- highlight "none" ----

#[test]
fn highlight_none_clears_a_direct_highlight_and_overrides_an_inherited_one() {
    let cleared = StyledRunInput {
        highlight: Some("none".into()),
        ..run("Hello")
    };
    let styles = format!("{NORMAL}{CHARS}");
    let direct =
        r#"<w:p><w:r><w:rPr><w:highlight w:val="green"/></w:rPr><w:t>Hello</w:t></w:r></w:p>"#;
    let inherited =
        r#"<w:p><w:r><w:rPr><w:rStyle w:val="Marked"/></w:rPr><w:t>Hello</w:t></w:r></w:p>"#;
    for preserve in [false, true] {
        let edit = set("/body/p[1]", vec![cleared.clone()], preserve);
        let after = apply(&doc(direct, &styles, None), std::slice::from_ref(&edit));
        assert!(!body(&after).contains("<w:highlight"), "{}", body(&after));

        let before = doc(inherited, &styles, None);
        assert!(
            matches!(&texts(&before, 0)[0], InlineSegment::Text { highlight: Some(h), .. } if h == "yellow")
        );
        let after = apply(&before, &[edit]);
        let xml = body(&after);
        assert!(
            xml.contains(r#"<w:rStyle w:val="Marked"/><w:highlight w:val="none"/>"#),
            "{xml}"
        );
        let runs = texts(&after, 0);
        assert!(
            matches!(
                &runs[0],
                InlineSegment::Text {
                    highlight: None,
                    ..
                }
            ),
            "{runs:?}"
        );
    }
    // a new run of that style says it outright
    let marked = StyledRunInput {
        char_style: Some("Marked".into()),
        ..cleared
    };
    let insert = DocEdit::InsertParagraphAfter {
        after_path: Some("/body/p[1]".to_string()),
        runs: vec![marked],
        style_id: None,
        heading_level: None,
        list: None,
        align: None,
    };
    let xml = body(&apply(&plain_doc(), &[insert]));
    assert!(
        xml.contains(r#"<w:rStyle w:val="Marked"/><w:highlight w:val="none"/>"#),
        "{xml}"
    );
}

// ---- UpsertStyle ----

fn upsert(id: &str) -> DocEdit {
    DocEdit::UpsertStyle {
        style_id: id.to_string(),
        name: None,
        is_character: false,
        based_on: None,
        next: None,
        is_default: None,
        quick_format: None,
        para_props: None,
        run_props: None,
    }
}

#[test]
fn upsert_style_creates_a_paragraph_style_the_same_batch_can_use() {
    let DocEdit::UpsertStyle { style_id, .. } = upsert("Callout") else {
        unreachable!()
    };
    let create = DocEdit::UpsertStyle {
        style_id,
        name: Some("Call Out".into()),
        is_character: false,
        based_on: Some("Normal".into()),
        next: Some("Normal".into()),
        is_default: None,
        quick_format: Some(true),
        para_props: Some(Box::new(StyleParaProps {
            align: Some(ParagraphAlign::Center),
            keep_next: Some(true),
            heading_level: Some(2),
            ..StyleParaProps::default()
        })),
        run_props: Some(Box::new(StyledRunInput {
            bold: true,
            color: Some("C00000".into()),
            font_size_half_pt: Some(28),
            ..StyledRunInput::default()
        })),
    };
    let restyle = DocEdit::SetParagraphStyle {
        path: "/body/p[1]".to_string(),
        style_id: "Callout".to_string(),
    };
    let after = apply(&plain_doc(), &[create, restyle]);
    let style = style_xml(&after, "Callout");
    assert!(
        style.starts_with(r#"<w:style w:type="paragraph" w:styleId="Callout"><w:name w:val="Call Out"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr>"#),
        "{style}"
    );
    assert_in_order(
        &style,
        &[
            "<w:pPr>",
            "<w:keepNext/>",
            r#"<w:jc w:val="center"/>"#,
            r#"<w:outlineLvl w:val="1"/>"#,
            "</w:pPr><w:rPr>",
            "<w:b/>",
            r#"<w:color w:val="C00000"/>"#,
            r#"<w:sz w:val="28"/>"#,
            "</w:rPr></w:style>",
        ],
    );
    // the styles before it are as they were
    assert!(styles_xml(&after).starts_with(&format!("{NORMAL}{CHARS}")));
    assert!(body(&after).contains(r#"<w:pStyle w:val="Callout"/>"#));
    let read = after.styles().iter().find(|s| s.id == "Callout").unwrap();
    assert_eq!(read.name, "Call Out");
    assert_eq!(read.heading_level, Some(2));
    assert_eq!(read.align, Some(ParagraphAlign::Center));
    assert!(read.bold && !read.is_default);
    assert_eq!(read.color.as_deref(), Some("C00000"));
    assert_eq!(read.font_size_half_pt, Some(28));
}

#[test]
fn upsert_style_creates_a_character_style_the_same_batch_can_use() {
    let DocEdit::UpsertStyle { style_id, name, .. } = upsert("Accent") else {
        unreachable!()
    };
    let create = DocEdit::UpsertStyle {
        style_id,
        name,
        is_character: true,
        based_on: None,
        next: None,
        is_default: None,
        quick_format: None,
        para_props: None,
        run_props: Some(Box::new(StyledRunInput {
            italic: true,
            underline: true,
            underline_style: Some("dotted".into()),
            letter_spacing_twips: Some(20),
            ..StyledRunInput::default()
        })),
    };
    let accented = StyledRunInput {
        char_style: Some("Accent".into()),
        italic: true,
        underline: true,
        ..run("Hello")
    };
    let after = apply(
        &plain_doc(),
        &[create, set("/body/p[1]", vec![accented], false)],
    );
    assert_eq!(
        style_xml(&after, "Accent"),
        r#"<w:style w:type="character" w:styleId="Accent"><w:name w:val="Accent"/><w:rPr><w:i/><w:spacing w:val="20"/><w:u w:val="dotted"/></w:rPr></w:style>"#
    );
    // the run carries the style and nothing the style already gives it
    let xml = body(&after);
    assert!(
        xml.contains(r#"<w:rPr><w:rStyle w:val="Accent"/></w:rPr>"#),
        "{xml}"
    );
    let ids: Vec<&str> = after.char_styles().iter().map(|s| s.id.as_str()).collect();
    assert_eq!(ids, ["Strong", "Marked", "Accent"]);
    let read = &after.char_styles()[2];
    assert!(read.italic && !read.bold, "{read:?}");
    let runs = texts(&after, 0);
    let InlineSegment::Text {
        italic,
        char_style,
        underline_style,
        letter_spacing_twips,
        ..
    } = &runs[0]
    else {
        panic!("{runs:?}");
    };
    assert!(*italic);
    assert_eq!(char_style.as_deref(), Some("Accent"));
    assert_eq!(underline_style.as_deref(), Some("dotted"));
    assert_eq!(*letter_spacing_twips, Some(20));
}

#[test]
fn upsert_style_updates_a_style_in_place_and_keeps_what_it_does_not_name() {
    let quote = r#"<w:style w:type="paragraph" w:customStyle="1" w:styleId="Pull"><w:name w:val="Pull Quote"/><w:uiPriority w:val="29"/><w:rsid w:val="00AB12CD"/><w:pPr><w:keepLines/><w:pBdr><w:left w:val="single" w:sz="8" w:space="4" w:color="auto"/></w:pBdr></w:pPr><w:rPr><w:b/><w:lang w:val="en-GB"/></w:rPr></w:style>"#;
    let styles = format!("{NORMAL}{quote}{CHARS}");
    let before = doc("<w:p><w:r><w:t>Hello</w:t></w:r></w:p>", &styles, None);
    let DocEdit::UpsertStyle { style_id, name, .. } = upsert("Pull") else {
        unreachable!()
    };
    let update = DocEdit::UpsertStyle {
        style_id,
        name,
        is_character: false,
        based_on: Some("Normal".into()),
        next: None,
        is_default: None,
        quick_format: Some(true),
        para_props: Some(Box::new(StyleParaProps {
            spacing: Some(ParagraphSpacing {
                before_twips: Some(120),
                ..ParagraphSpacing::default()
            }),
            ..StyleParaProps::default()
        })),
        run_props: Some(Box::new(StyledRunInput {
            bold: true,
            italic: true,
            ..StyledRunInput::default()
        })),
    };
    let after = apply(&before, std::slice::from_ref(&update));
    assert_eq!(
        style_xml(&after, "Pull"),
        r#"<w:style w:type="paragraph" w:customStyle="1" w:styleId="Pull"><w:name w:val="Pull Quote"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="29"/><w:qFormat/><w:rsid w:val="00AB12CD"/><w:pPr><w:keepLines/><w:pBdr><w:left w:val="single" w:sz="8" w:space="4" w:color="auto"/></w:pBdr><w:spacing w:before="120"/></w:pPr><w:rPr><w:b/><w:i/><w:lang w:val="en-GB"/></w:rPr></w:style>"#
    );
    // in its place between the styles around it, which are as they were
    let xml = styles_xml(&after);
    assert!(xml.starts_with(NORMAL) && xml.ends_with(CHARS), "{xml}");
    // the same again changes nothing, and an edit that names nothing leaves the style alone
    assert_eq!(styles_xml(&apply(&after, &[update])), xml);
    assert_eq!(styles_xml(&apply(&after, &[upsert("Pull")])), xml);
    // off again
    let DocEdit::UpsertStyle { style_id, name, .. } = upsert("Pull") else {
        unreachable!()
    };
    let unquick = DocEdit::UpsertStyle {
        style_id,
        name,
        is_character: false,
        based_on: None,
        next: None,
        is_default: None,
        quick_format: Some(false),
        para_props: None,
        run_props: None,
    };
    assert!(!style_xml(&apply(&after, &[unquick]), "Pull").contains("qFormat"));
}

#[test]
fn a_default_style_takes_the_mark_from_the_default_of_its_type_only() {
    let styles = format!("{NORMAL}{DEFAULT_FONT}{CHARS}");
    let before = doc("<w:p><w:r><w:t>Hello</w:t></w:r></w:p>", &styles, None);
    let default = |id: &str, character: bool, on: bool| {
        let DocEdit::UpsertStyle { style_id, name, .. } = upsert(id) else {
            unreachable!()
        };
        DocEdit::UpsertStyle {
            style_id,
            name,
            is_character: character,
            based_on: None,
            next: None,
            is_default: Some(on),
            quick_format: None,
            para_props: None,
            run_props: None,
        }
    };
    let defaults = |doc: &DocxDocument| styles_xml(doc).matches(r#"w:default="1""#).count();
    // a new paragraph style
    let after = apply(&before, &[default("Body", false, true)]);
    assert!(
        style_xml(&after, "Body")
            .starts_with(r#"<w:style w:type="paragraph" w:default="1" w:styleId="Body">"#),
        "{}",
        styles_xml(&after)
    );
    assert_eq!(
        style_xml(&after, "Normal"),
        r#"<w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#
    );
    assert!(style_xml(&after, "DefaultParagraphFont").contains(r#"w:default="1""#));
    assert_eq!(defaults(&after), 2);
    let marked: Vec<&str> = after
        .styles()
        .iter()
        .filter(|s| s.is_default)
        .map(|s| s.id.as_str())
        .collect();
    assert_eq!(marked, ["Body"]);
    // an existing character style
    let after = apply(&after, &[default("Strong", true, true)]);
    assert!(!style_xml(&after, "DefaultParagraphFont").contains("w:default"));
    assert!(style_xml(&after, "Strong").contains(r#"w:default="1""#));
    assert!(style_xml(&after, "Body").contains(r#"w:default="1""#));
    assert_eq!(defaults(&after), 2);
    let marked: Vec<&str> = after
        .char_styles()
        .iter()
        .filter(|s| s.is_default)
        .map(|s| s.id.as_str())
        .collect();
    assert_eq!(marked, ["Strong"]);
    // and off
    let after = apply(&after, &[default("Strong", true, false)]);
    assert_eq!(defaults(&after), 1);
}

#[test]
fn upsert_style_refuses_what_does_not_fit_the_style() {
    let before = plain_doc();
    let DocEdit::UpsertStyle { style_id, name, .. } = upsert("Normal") else {
        unreachable!()
    };
    // a paragraph style is not made a character style
    let why = refused(
        &before,
        DocEdit::UpsertStyle {
            style_id,
            name: name.clone(),
            is_character: true,
            based_on: None,
            next: None,
            is_default: None,
            quick_format: None,
            para_props: None,
            run_props: None,
        },
    );
    assert!(why.contains("Normal"), "{why}");
    // a character style has no paragraph properties
    let why = refused(
        &before,
        DocEdit::UpsertStyle {
            style_id: "Strong".into(),
            name,
            is_character: true,
            based_on: None,
            next: None,
            is_default: None,
            quick_format: None,
            para_props: Some(Box::default()),
            run_props: None,
        },
    );
    assert!(why.contains("character style"), "{why}");
    assert!(refused(&before, upsert(" ")).contains("empty"));
}

// ---- SetDocDefaults ----

fn defaults() -> DocEdit {
    DocEdit::SetDocDefaults {
        font: Some("Georgia".into()),
        east_asia_font: Some("Batang".into()),
        font_size_half_pt: Some(22),
        color: Some("333333".into()),
        spacing: Some(ParagraphSpacing {
            after_twips: Some(160),
            line: Some(259),
            line_rule: Some("auto".into()),
            ..ParagraphSpacing::default()
        }),
        align: Some(ParagraphAlign::Justify),
    }
}

#[test]
fn doc_defaults_go_in_as_the_first_child_of_the_styles_part() {
    let latent = r#"<w:latentStyles w:defLockedState="0" w:count="1"/>"#;
    let styles = format!("{latent}{NORMAL}{CHARS}");
    let before = doc("<w:p><w:r><w:t>Hello</w:t></w:r></w:p>", &styles, None);
    assert_eq!(before.doc_defaults().font, None);
    let after = apply(&before, &[defaults()]);
    let xml = styles_xml(&after);
    assert_eq!(
        xml,
        format!(
            r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="Batang"/><w:color w:val="333333"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr></w:pPrDefault></w:docDefaults>{styles}"#
        )
    );
    let read = after.doc_defaults();
    assert_eq!(read.font.as_deref(), Some("Georgia"));
    assert_eq!(read.east_asia_font.as_deref(), Some("Batang"));
    assert_eq!(read.font_size_half_pt, Some(22));
    assert_eq!(read.color.as_deref(), Some("333333"));
    assert_eq!(read.align, Some(ParagraphAlign::Justify));
    assert_eq!(read.spacing.as_ref().and_then(|s| s.after_twips), Some(160));
    // the runs of the document take them
    let runs = texts(&after, 0);
    assert!(
        matches!(&runs[0], InlineSegment::Text { font: Some(f), font_size_half_pt: Some(22), .. } if f == "Georgia"),
        "{runs:?}"
    );
    // a styles part with nothing in it
    let empty = apply(&doc("<w:p/>", "", None), &[defaults()]);
    assert!(styles_xml(&empty).starts_with("<w:docDefaults><w:rPrDefault>"));
}

#[test]
fn doc_defaults_are_updated_in_place_child_by_child() {
    let old = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi"/><w:kern w:val="2"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="ko-KR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:widowControl w:val="0"/><w:spacing w:after="200"/></w:pPr></w:pPrDefault></w:docDefaults>"#;
    let styles = format!("{old}{NORMAL}");
    let before = doc("<w:p><w:r><w:t>Hello</w:t></w:r></w:p>", &styles, None);
    let font = DocEdit::SetDocDefaults {
        font: Some("Georgia".into()),
        east_asia_font: None,
        font_size_half_pt: Some(20),
        color: None,
        spacing: None,
        align: Some(ParagraphAlign::Center),
    };
    let after = apply(&before, std::slice::from_ref(&font));
    let xml = styles_xml(&after);
    assert_eq!(
        xml,
        format!(
            r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi" w:ascii="Georgia" w:hAnsi="Georgia"/><w:kern w:val="2"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="en-US" w:eastAsia="ko-KR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:widowControl w:val="0"/><w:spacing w:after="200"/><w:jc w:val="center"/></w:pPr></w:pPrDefault></w:docDefaults>{NORMAL}"#
        )
    );
    assert_eq!(styles_xml(&apply(&after, &[font])), xml);
    // the East Asian font takes the place of its theme font only
    let east = DocEdit::SetDocDefaults {
        font: None,
        east_asia_font: Some("Batang".into()),
        font_size_half_pt: None,
        color: None,
        spacing: None,
        align: None,
    };
    let after = apply(&before, &[east]);
    assert!(
        styles_xml(&after).contains(r#"<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:cstheme="minorBidi" w:eastAsia="Batang"/>"#),
        "{}",
        styles_xml(&after)
    );
    assert_eq!(
        after.doc_defaults().east_asia_font.as_deref(),
        Some("Batang")
    );
}

#[test]
fn doc_defaults_are_seen_by_the_edits_after_them() {
    // a run asked for the new default font needs no font of its own
    let georgia = StyledRunInput {
        font: Some("Georgia".into()),
        east_asia_font: Some("Batang".into()),
        font_size_half_pt: Some(22),
        ..run("Hello there")
    };
    let after = apply(
        &plain_doc(),
        &[defaults(), set("/body/p[1]", vec![georgia], false)],
    );
    let xml = body(&after);
    assert!(
        !xml.contains("<w:rFonts") && !xml.contains("<w:sz"),
        "{xml}"
    );
}

// ---- built-in styles ----

#[test]
fn the_new_built_in_paragraph_styles_are_added_on_first_use() {
    let cases = [
        ("No Spacing", "NoSpacing", None),
        ("ListParagraph", "ListParagraph", None),
        ("Intense Quote", "IntenseQuote", None),
        ("Heading7", "Heading7", Some(7)),
        ("heading 8", "Heading8", Some(8)),
        ("Heading9", "Heading9", Some(9)),
    ];
    for (wanted, id, level) in cases {
        let restyle = DocEdit::SetParagraphStyle {
            path: "/body/p[1]".to_string(),
            style_id: wanted.to_string(),
        };
        let after = apply(&plain_doc(), &[restyle]);
        assert!(body(&after).contains(&format!(r#"<w:pStyle w:val="{id}"/>"#)));
        let style = style_xml(&after, id);
        assert!(style.contains(r#"<w:basedOn w:val="Normal"/>"#), "{style}");
        let read = after.styles().iter().find(|s| s.id == id).unwrap();
        assert_eq!(read.heading_level, level, "{id}");
    }
    // Table Grid is a table style: no paragraph takes it
    let grid = DocEdit::SetParagraphStyle {
        path: "/body/p[1]".to_string(),
        style_id: "TableGrid".to_string(),
    };
    assert!(refused(&plain_doc(), grid).contains("TableGrid"));
}

// ---- lists ----

const P3: &str = "<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p><w:r><w:t>b</w:t></w:r></w:p><w:p><w:r><w:t>c</w:t></w:r></w:p>";

fn list(path: &str, spec: ListSpec) -> DocEdit {
    DocEdit::SetParagraphList {
        path: path.to_string(),
        list: Some(spec),
    }
}

fn markers(doc: &DocxDocument) -> Vec<String> {
    let marker = |b: &BodyBlock| match b {
        BodyBlock::Paragraph(p) => p
            .list
            .as_ref()
            .map_or("-".to_string(), |l| l.marker.clone()),
        BodyBlock::Table(_) => "table".to_string(),
    };
    doc.blocks().iter().map(marker).collect()
}

#[test]
fn list_spec_defaults_to_a_new_bullet_list() {
    let spec = ListSpec::default();
    assert_eq!(spec.kind, ListKind::Bullet);
    assert_eq!(
        (spec.level, spec.num_id, spec.start_override),
        (0, None, None)
    );
}

#[test]
fn each_new_list_kind_numbers_every_level_in_its_format() {
    let cases = [
        (ListKind::LowerLetter, "lowerLetter", ["a.", "b.", "a."]),
        (ListKind::UpperLetter, "upperLetter", ["A.", "B.", "A."]),
        (ListKind::LowerRoman, "lowerRoman", ["i.", "ii.", "i."]),
        (ListKind::UpperRoman, "upperRoman", ["I.", "II.", "I."]),
        (ListKind::Chosung, "chosung", ["ㄱ.", "ㄴ.", "ㄱ."]),
        (
            ListKind::KoreanCounting,
            "koreanCounting",
            ["일.", "이.", "일."],
        ),
        (
            ListKind::DecimalEnclosedCircle,
            "decimalEnclosedCircle",
            ["①", "②", "①"],
        ),
    ];
    for (kind, fmt, want) in cases {
        let item = |path: &str, level: u8| {
            let spec = ListSpec {
                kind,
                level,
                num_id: Some(-1),
                ..ListSpec::default()
            };
            list(path, spec)
        };
        let edits = [
            item("/body/p[1]", 0),
            item("/body/p[2]", 0),
            item("/body/p[3]", 1),
        ];
        let after = apply(&doc(P3, NORMAL, None), &edits);
        assert_eq!(markers(&after), want, "{kind:?}");
        let xml = part(&after, NUMBERING);
        assert_eq!(xml.matches("<w:abstractNum ").count(), 1, "{xml}");
        assert_eq!(
            xml.matches(&format!(r#"<w:numFmt w:val="{fmt}"/>"#))
                .count(),
            9,
            "{xml}"
        );
        let dot = if kind == ListKind::DecimalEnclosedCircle {
            ""
        } else {
            "."
        };
        for n in 1..=9 {
            let text = format!(r#"<w:lvlText w:val="%{n}{dot}"/>"#);
            assert!(xml.contains(&text), "{text} is not in {xml}");
        }
    }
}

/// List 1 of definition 5: decimal.
const DECIMAL: &str = r#"<w:abstractNum w:abstractNumId="5"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="5"/></w:num>"#;

fn numbered_doc() -> DocxDocument {
    let item = |text: &str| {
        format!(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
        )
    };
    let body: String = ["a", "b", "c", "d"].map(item).concat();
    doc(&body, NORMAL, Some(DECIMAL))
}

#[test]
fn a_restart_is_a_new_instance_of_the_definition_the_list_uses() {
    let before = numbered_doc();
    assert_eq!(markers(&before), ["1.", "2.", "3.", "4."]);
    let restart = ListSpec {
        kind: ListKind::Decimal,
        num_id: Some(1),
        start_override: Some(7),
        ..ListSpec::default()
    };
    let after = apply(&before, &[list("/body/p[3]", restart)]);
    let xml = part(&after, NUMBERING);
    assert!(
        xml.ends_with(r#"<w:num w:numId="1"><w:abstractNumId w:val="5"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="5"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="7"/></w:lvlOverride></w:num></w:numbering>"#),
        "{xml}"
    );
    assert_eq!(xml.matches("<w:abstractNum ").count(), 1, "{xml}");
    assert!(body(&after).contains(r#"<w:numId w:val="2"/>"#));
    // the fourth paragraph is still of list 1, which goes on counting
    assert_eq!(markers(&after), ["1.", "2.", "7.", "3."]);
    // and joins the restarted list by its id
    let join = ListSpec {
        kind: ListKind::Decimal,
        num_id: Some(2),
        ..ListSpec::default()
    };
    let joined = apply(&after, &[list("/body/p[4]", join)]);
    assert_eq!(markers(&joined), ["1.", "2.", "7.", "8."]);
    assert_eq!(part(&joined, NUMBERING), xml);
}

#[test]
fn a_restart_with_no_list_named_starts_a_new_definition_at_that_number() {
    let grouped = |start: Option<i32>| ListSpec {
        kind: ListKind::UpperRoman,
        num_id: Some(-1),
        start_override: start,
        ..ListSpec::default()
    };
    let lone = ListSpec {
        kind: ListKind::Decimal,
        start_override: Some(0),
        ..ListSpec::default()
    };
    let edits = [
        list("/body/p[1]", grouped(Some(4))),
        list("/body/p[2]", grouped(None)),
        list("/body/p[3]", lone),
    ];
    let after = apply(&doc(P3, NORMAL, None), &edits);
    assert_eq!(markers(&after), ["IV.", "V.", "0."]);
    let xml = part(&after, NUMBERING);
    assert_eq!(xml.matches("<w:abstractNum ").count(), 2, "{xml}");
    assert_eq!(xml.matches("<w:num ").count(), 2, "{xml}");
    assert_eq!(xml.matches("<w:startOverride ").count(), 2, "{xml}");
    assert_in_order(
        &xml,
        &["</w:abstractNum><w:num ", r#"<w:startOverride w:val="4"/>"#],
    );
}

#[test]
fn a_restart_below_zero_or_of_a_list_the_document_lacks_is_refused() {
    let spec = |num_id: Option<i32>, start: i32| ListSpec {
        kind: ListKind::Decimal,
        num_id,
        start_override: Some(start),
        ..ListSpec::default()
    };
    let why = refused(&numbered_doc(), list("/body/p[1]", spec(Some(1), -1)));
    assert!(why.contains("-1"), "{why}");
    let why = refused(&numbered_doc(), list("/body/p[1]", spec(Some(9), 3)));
    assert!(why.contains('9'), "{why}");
}
