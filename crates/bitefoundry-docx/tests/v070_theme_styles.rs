//! v0.7.0 theme and styles: theme colours and fonts (MS-OI29500 §2.1.72 tint / shade,
//! w:clrSchemeMapping), the styles cascade with character styles and toggle properties, the
//! paragraph style listing, and the style-only DocEdit::SetParagraphStyle.

use bitefoundry_docx::{
    BodyBlock, DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent, InlineSegment,
    ParagraphAlign, ParagraphData, ProtectionKind, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const A: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const STYLES: &str = "word/styles.xml";
const MAIN: &str = "word/document.xml";

/// What goes into a test package besides the body: the inside of the styles and settings roots,
/// and the theme as (part name under word/, whole XML).
#[derive(Default)]
struct Parts<'a> {
    styles: Option<&'a str>,
    settings: Option<&'a str>,
    theme: Option<(&'a str, String)>,
}

fn package(body: &str, parts: Parts) -> Vec<u8> {
    let (mut rels, mut files) = (String::new(), Vec::<(String, String)>::new());
    let mut add = |kind: &str, name: &str, xml: String| {
        let id = files.len() + 1;
        rels += &format!(r#"<Relationship Id="rId{id}" Type="{REL}/{kind}" Target="{name}"/>"#);
        files.push((format!("word/{name}"), xml));
    };
    if let Some(inner) = parts.styles {
        let xml = format!("{HEAD}<w:styles {W}>{inner}</w:styles>");
        add("styles", "styles.xml", xml);
    }
    if let Some(inner) = parts.settings {
        let xml = format!("{HEAD}<w:settings {W}>{inner}</w:settings>");
        add("settings", "settings.xml", xml);
    }
    if let Some((name, xml)) = parts.theme {
        add("theme", name, xml);
    }
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/></Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {W}><w:body>{body}</w:body></w:document>");
    let mut all: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        (MAIN, main.as_bytes()),
    ];
    all.extend(files.iter().map(|(n, x)| (n.as_str(), x.as_bytes())));
    OpcPackage::create(&all).unwrap().source_bytes().to_vec()
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn part(bytes: &[u8], name: &str) -> String {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    String::from_utf8(package.read_part(name).unwrap()).unwrap()
}

fn has_part(bytes: &[u8], name: &str) -> bool {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    package.has_part(name)
}

fn para(doc: &DocxDocument, path: &str) -> ParagraphData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p,
        other => panic!("{path} is not a paragraph: {other:?}"),
    }
}

/// (text, bold, italic, font, colour) of every text run of the paragraph at path.
type Look = (String, bool, bool, Option<String>, Option<String>);

fn looks(doc: &DocxDocument, path: &str) -> Vec<Look> {
    let texts = para(doc, path)
        .segments
        .into_iter()
        .filter_map(|s| match s {
            InlineSegment::Text {
                text,
                bold,
                italic,
                font,
                color,
                ..
            } => Some((text, bold, italic, font, color)),
            _ => None,
        });
    texts.collect()
}

fn colors(doc: &DocxDocument, path: &str) -> Vec<Option<String>> {
    looks(doc, path).into_iter().map(|l| l.4).collect()
}

fn hex(colors: &[&str]) -> Vec<Option<String>> {
    colors.iter().map(|c| Some(c.to_string())).collect()
}

fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> Vec<u8> {
    doc.apply_edits_bytes(edits, &EditOptions::default())
        .unwrap()
        .0
}

fn set_style(path: &str, style_id: &str) -> DocEdit {
    DocEdit::SetParagraphStyle {
        path: path.to_string(),
        style_id: style_id.to_string(),
    }
}

/// The Office 2007 accents on system dark / light colours, and a font scheme whose East Asian
/// slots are empty, as Word writes them, with a Korean supplemental font.
fn theme() -> String {
    let fonts = |latin: &str, hang: &str| {
        format!(
            r#"<a:latin typeface="{latin}"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Jpan" typeface="ＭＳ 明朝"/><a:font script="Hang" typeface="{hang}"/>"#
        )
    };
    format!(
        r#"{HEAD}<a:theme {A} name="Office"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F497D"/></a:dk2><a:lt2><a:srgbClr val="EEECE1"/></a:lt2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:srgbClr val="C0504D"/></a:accent2><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont>{}</a:majorFont><a:minorFont>{}</a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:fillStyleLst></a:fmtScheme></a:themeElements><a:extraClrSchemeLst><a:extraClrScheme><a:clrScheme name="Other"><a:accent1><a:srgbClr val="111111"/></a:accent1></a:clrScheme></a:extraClrScheme></a:extraClrSchemeLst></a:theme>"#,
        fonts("Cambria", "바탕"),
        fonts("Calibri", "맑은 고딕"),
    )
}

fn colored(attrs: &str) -> String {
    format!("<w:r><w:rPr><w:color {attrs}/></w:rPr><w:t>x</w:t></w:r>")
}

#[test]
fn theme_tint_and_shade_match_the_ms_oi29500_vectors() {
    let body = format!(
        "<w:p>{}{}{}{}{}{}{}</w:p>",
        // the cached w:val is deliberately wrong: the theme decides
        colored(r#"w:val="000000" w:themeColor="accent1" w:themeTint="99""#),
        colored(r#"w:val="000000" w:themeColor="accent2" w:themeShade="BF""#),
        colored(r#"w:val="000000" w:themeColor="accent1" w:themeTint="99" w:themeShade="BF""#),
        colored(r#"w:val="123123" w:themeColor="text1""#),
        colored(r#"w:val="123123" w:themeColor="background1""#),
        colored(r#"w:val="123123" w:themeColor="accent1" w:themeTint="FF""#),
        // the theme has no accent6: the cached value stands
        colored(r#"w:val="abcdef" w:themeColor="accent6" w:themeTint="99""#),
    );
    let parts = Parts {
        theme: Some(("theme/theme1.xml", theme())),
        ..Parts::default()
    };
    let doc = open(package(&body, parts));
    assert_eq!(
        colors(&doc, "/body/p[1]"),
        hex(&["95B3D7", "943634", "95B3D7", "000000", "FFFFFF", "4F81BD", "ABCDEF"])
    );

    // without a theme part every run falls back to its cached value
    let doc = open(package(&body, Parts::default()));
    assert_eq!(
        colors(&doc, "/body/p[1]"),
        hex(&["000000", "000000", "000000", "123123", "123123", "123123", "ABCDEF"])
    );
}

#[test]
fn clr_scheme_mapping_remaps_text_background_and_accents() {
    let body = format!(
        "<w:p>{}{}{}{}{}</w:p>",
        colored(r#"w:themeColor="text1""#),
        colored(r#"w:themeColor="background1""#),
        colored(r#"w:themeColor="accent1""#),
        colored(r#"w:themeColor="hyperlink""#),
        // dark1 names the slot itself and is never remapped
        colored(r#"w:themeColor="dark1""#),
    );
    let parts = Parts {
        settings: Some(
            r#"<w:zoom w:percent="100"/><w:clrSchemeMapping w:bg1="dark1" w:t1="light1" w:bg2="light2" w:t2="dark2" w:accent1="accent2" w:accent2="accent2" w:hyperlink="followedHyperlink" w:followedHyperlink="followedHyperlink"/>"#,
        ),
        theme: Some(("theme/theme1.xml", theme())),
        ..Parts::default()
    };
    let doc = open(package(&body, parts));
    assert_eq!(
        colors(&doc, "/body/p[1]"),
        hex(&["FFFFFF", "000000", "C0504D", "800080", "000000"])
    );

    // no mapping element: the MS-OI29500 defaults
    let parts = Parts {
        theme: Some(("theme/theme1.xml", theme())),
        ..Parts::default()
    };
    let doc = open(package(&body, parts));
    assert_eq!(
        colors(&doc, "/body/p[1]"),
        hex(&["000000", "FFFFFF", "4F81BD", "0000FF", "000000"])
    );
}

const THEMED_FONTS: &str = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsia="Gulim" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi" w:eastAsiaTheme="majorEastAsia"/><w:color w:val="365F91" w:themeColor="accent1" w:themeShade="BF"/></w:rPr></w:style>"#;

#[test]
fn relocated_theme_gives_latin_and_korean_runs_their_own_faces() {
    let body = "<w:p><w:r><w:t>Hello</w:t></w:r><w:r><w:t>안녕</w:t></w:r><w:r><w:t>Hello 안녕</w:t></w:r><w:r><w:t>bye</w:t></w:r></w:p>\
        <w:p><w:pPr><w:pStyle w:val=\"Heading1\"/></w:pPr><w:r><w:t>Title</w:t></w:r><w:r><w:t>제목</w:t></w:r></w:p>";
    let parts = Parts {
        styles: Some(THEMED_FONTS),
        settings: Some(r#"<w:themeFontLang w:val="en-US" w:eastAsia="ko-KR"/>"#),
        // not word/theme/theme1.xml: only the relationship says where the theme is
        theme: Some(("customTheme.xml", theme())),
    };
    let doc = open(package(body, parts));
    let fonts = |path: &str| -> Vec<(String, String)> {
        let runs = looks(&doc, path).into_iter();
        runs.map(|l| (l.0, l.3.unwrap_or_default())).collect()
    };
    let pair = |text: &str, font: &str| (text.to_string(), font.to_string());
    assert_eq!(
        fonts("/body/p[1]"),
        [
            pair("Hello", "Calibri"),
            // <a:ea typeface=""/> falls back to the Hang font of the w:themeFontLang language
            pair("안녕", "맑은 고딕"),
            pair("Hello 안녕", "Calibri"),
            pair("bye", "Calibri"),
        ]
    );
    assert_eq!(
        fonts("/body/p[2]"),
        [pair("Title", "Cambria"), pair("제목", "바탕")]
    );
    let mixed = &para(&doc, "/body/p[1]").segments[2];
    assert!(
        matches!(mixed, InlineSegment::Text { east_asia_font: Some(face), .. } if face == "맑은 고딕")
    );
    // the paragraph style's theme colour reaches its runs
    assert_eq!(colors(&doc, "/body/p[2]"), hex(&["366091", "366091"]));

    // no w:themeFontLang: an empty <a:ea> names no face, so the plain w:eastAsia written next
    // to the theme attribute stands
    let parts = Parts {
        styles: Some(THEMED_FONTS),
        theme: Some(("customTheme.xml", theme())),
        ..Parts::default()
    };
    let doc = open(package(body, parts));
    assert_eq!(looks(&doc, "/body/p[1]")[1].3.as_deref(), Some("Gulim"));
}

const CASCADE: &str = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong Para"/><w:basedOn w:val="Normal"/><w:pPr><w:pageBreakBefore/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Child"><w:name w:val="Child"/><w:basedOn w:val="Strong"/></w:style><w:style w:type="character" w:styleId="Emph"><w:name w:val="Emph"/><w:rPr><w:b/><w:i/><w:color w:val="FF0000"/></w:rPr></w:style><w:style w:type="character" w:styleId="EmphChild"><w:name w:val="Emph Child"/><w:basedOn w:val="Emph"/><w:rPr><w:sz w:val="30"/></w:rPr></w:style><w:style w:type="character" w:styleId="LoopA"><w:basedOn w:val="LoopB"/><w:rPr><w:i/></w:rPr></w:style><w:style w:type="character" w:styleId="LoopB"><w:basedOn w:val="LoopA"/></w:style>"#;

#[test]
fn character_styles_toggle_and_paragraph_styles_give_alignment() {
    let run = |rpr: &str, text: &str| format!("<w:r><w:rPr>{rpr}</w:rPr><w:t>{text}</w:t></w:r>");
    let body = format!(
        "<w:p><w:pPr><w:pStyle w:val=\"Child\"/></w:pPr>{}{}{}{}{}{}</w:p>\
         <w:p><w:pPr><w:pStyle w:val=\"Child\"/><w:pageBreakBefore w:val=\"0\"/><w:jc w:val=\"left\"/></w:pPr><w:r><w:t>g</w:t></w:r></w:p>\
         <w:p>{}</w:p>",
        run("", "a"),
        run(r#"<w:rStyle w:val="EmphChild"/>"#, "b"),
        run(r#"<w:rStyle w:val="EmphChild"/><w:b/>"#, "c"),
        run(r#"<w:b w:val="0"/>"#, "d"),
        run(r#"<w:rStyle w:val="EmphChild"/><w:i w:val="false"/>"#, "e"),
        run(r#"<w:rStyle w:val="LoopA"/>"#, "f"),
        run(r#"<w:rStyle w:val="Emph"/>"#, "h"),
    );
    let parts = Parts {
        styles: Some(CASCADE),
        ..Parts::default()
    };
    let doc = open(package(&body, parts));
    let flags = |path: &str| -> Vec<(String, bool, bool, Option<String>)> {
        let runs = looks(&doc, path).into_iter();
        runs.map(|l| (l.0, l.1, l.2, l.4)).collect()
    };
    let red = Some("FF0000".to_string());
    let row = |t: &str, bold, italic, color: &Option<String>| {
        (t.to_string(), bold, italic, color.clone())
    };
    assert_eq!(
        flags("/body/p[1]"),
        [
            // bold from the paragraph style's basedOn chain
            row("a", true, false, &None),
            // the character style's <w:b/> toggles the paragraph style's bold off
            row("b", false, true, &red),
            // direct formatting is absolute, not a toggle
            row("c", true, true, &red),
            row("d", false, false, &None),
            row("e", false, false, &red),
            // a basedOn cycle ends instead of looping
            row("f", true, true, &None),
        ]
    );
    // in a paragraph that is not bold the same character style turns bold on
    assert_eq!(flags("/body/p[3]"), [row("h", true, true, &red)]);

    let size = |path: &str| match &para(&doc, path).segments[0] {
        InlineSegment::Text {
            font_size_half_pt, ..
        } => *font_size_half_pt,
        other => panic!("{other:?}"),
    };
    assert_eq!(
        (size("/body/p[1]"), size("/body/p[3]")),
        (Some(20), Some(20))
    );
    let sizes: Vec<_> = para(&doc, "/body/p[1]").segments.into_iter().collect();
    assert!(matches!(
        &sizes[1],
        InlineSegment::Text {
            font_size_half_pt: Some(30),
            ..
        }
    ));

    // alignment and page break come from the style chain unless the paragraph says otherwise
    let (p1, p2, p3) = (
        para(&doc, "/body/p[1]"),
        para(&doc, "/body/p[2]"),
        para(&doc, "/body/p[3]"),
    );
    assert_eq!(
        (p1.align, p1.page_break_before),
        (ParagraphAlign::Center, true)
    );
    assert_eq!(
        (p2.align, p2.page_break_before),
        (ParagraphAlign::Left, false)
    );
    assert_eq!(
        (p3.align, p3.page_break_before),
        (ParagraphAlign::Left, false)
    );
}

#[test]
fn table_style_theme_fill_colour_and_font_resolve_to_rgb() {
    let styles = r#"<w:style w:type="table" w:styleId="Themed"><w:name w:val="Themed"/><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="000000" w:themeColor="accent2"/></w:tblBorders></w:tblPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="FFFFFF" w:themeFill="accent1" w:themeFillTint="33"/></w:tcPr><w:tblStylePr w:type="firstRow"><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/><w:b/><w:color w:val="000000" w:themeColor="accent2" w:themeShade="BF"/></w:rPr><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="123456" w:themeFill="accent9"/></w:tcPr></w:tblStylePr></w:style>"#;
    let cell = "<w:tc><w:p><w:r><w:t>c</w:t></w:r></w:p></w:tc>";
    let body = format!(
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="Themed"/><w:tblLook w:val="0420"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>{cell}</w:tr><w:tr>{cell}</w:tr></w:tbl><w:p/>"#
    );
    let parts = Parts {
        styles: Some(styles),
        theme: Some(("theme/theme1.xml", theme())),
        ..Parts::default()
    };
    let doc = open(package(&body, parts));
    let BodyBlock::Table(table) = &doc.blocks()[0] else {
        panic!("no table")
    };
    let resolved = |row: usize| {
        let style = table.rows[row].cells[0].resolved_style.clone();
        *style.expect("the cell has a resolved style")
    };
    let (first, second) = (resolved(0), resolved(1));
    // 4F81BD with themeFillTint 33
    assert_eq!(second.shading.as_deref(), Some("DBE5F1"));
    // an unknown theme fill keeps the cached w:fill
    assert_eq!(first.shading.as_deref(), Some("123456"));
    assert_eq!(first.color.as_deref(), Some("943634"));
    assert_eq!(first.font.as_deref(), Some("Cambria"));
    assert_eq!(first.bold, Some(true));
    let top = first.borders.unwrap().top.unwrap();
    assert_eq!(top.color.as_deref(), Some("C0504D"));
}

#[test]
fn styles_lists_every_paragraph_style_in_document_order() {
    let styles = format!(
        r#"{THEMED_FONTS}<w:style w:type="paragraph" w:customStyle="1" w:styleId="a1"><w:name w:val="계약 조항"/><w:basedOn w:val="Heading1"/><w:pPr><w:jc w:val="both"/></w:pPr><w:rPr><w:b/><w:i/><w:sz w:val="26"/></w:rPr></w:style><w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/></w:style><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/></w:style>"#
    );
    let parts = Parts {
        styles: Some(&styles),
        settings: Some(r#"<w:themeFontLang w:val="en-US" w:eastAsia="ko-KR"/>"#),
        theme: Some(("theme/theme1.xml", theme())),
    };
    let doc = open(package("<w:p/>", parts));
    let listed: Vec<(&str, &str)> = doc
        .styles()
        .iter()
        .map(|s| (s.id.as_str(), s.name.as_str()))
        .collect();
    assert_eq!(
        listed,
        [
            ("Normal", "Normal"),
            ("Heading1", "heading 1"),
            ("a1", "계약 조항")
        ]
    );
    let [normal, heading, custom] = doc.styles() else {
        panic!("three paragraph styles")
    };
    assert!(normal.is_default && !heading.is_default && !custom.is_default);
    assert_eq!(
        (normal.heading_level, normal.font.as_deref(), normal.align),
        (None, Some("Calibri"), None)
    );
    assert_eq!(
        (heading.heading_level, heading.font.as_deref()),
        (Some(1), Some("Cambria"))
    );
    assert_eq!(heading.color.as_deref(), Some("366091"));
    assert!(!heading.bold && !heading.italic);
    // everything the custom style does not set comes down its basedOn chain
    assert_eq!(
        (
            custom.heading_level,
            custom.font.as_deref(),
            custom.color.as_deref()
        ),
        (Some(1), Some("Cambria"), Some("366091"))
    );
    assert_eq!(
        (
            custom.bold,
            custom.italic,
            custom.font_size_half_pt,
            custom.align
        ),
        (true, true, Some(26), Some(ParagraphAlign::Justify))
    );

    // a document without a styles part lists nothing
    assert!(open(package("<w:p/>", Parts::default()))
        .styles()
        .is_empty());
}

const LOCALIZED: &str = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults><w:latentStyles w:defLockedState="0" w:count="2"><w:lsdException w:name="Normal" w:qFormat="1"/></w:latentStyles><w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="1"><w:name w:val="heading 1"/><w:basedOn w:val="a"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:customStyle="1" w:styleId="MyQuote"><w:name w:val="내 인용"/><w:basedOn w:val="a"/><w:rPr><w:i/></w:rPr></w:style>"#;
const RUNS: &str = r#"<w:r w:rsidR="00AB12CD"><w:rPr><w:rFonts w:ascii="Arial" w:cs="Arial"/><w:b/><w:noProof/></w:rPr><w:t xml:space="preserve">제1조 </w:t></w:r><w:r><w:t>목적</w:t></w:r>"#;

fn localized() -> DocxDocument {
    let body = format!(
        r#"<w:p><w:pPr><w:keepNext/><w:jc w:val="right"/></w:pPr>{RUNS}</w:p><w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p>{RUNS}</w:p></w:tc></w:tr></w:tbl><w:p/>"#
    );
    let parts = Parts {
        styles: Some(LOCALIZED),
        ..Parts::default()
    };
    open(package(&body, parts))
}

#[test]
fn set_paragraph_style_reuses_localized_and_custom_styles() {
    let doc = localized();
    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    let edits = [
        // "Heading 1" is the name of the style whose id is "1"
        set_style("/body/p[1]", "Heading 1"),
        set_style(cell, "MyQuote"),
    ];
    let out = apply(&doc, &edits);
    // nothing was added: the styles part is the original one, byte for byte
    assert_eq!(part(&out, STYLES), part(doc.source_bytes(), STYLES));
    let xml = part(&out, MAIN);
    // only <w:pStyle> went in, in schema order, and every run is as it was
    assert!(xml.contains(&format!(
        r#"<w:p><w:pPr><w:pStyle w:val="1"/><w:keepNext/><w:jc w:val="right"/></w:pPr>{RUNS}</w:p>"#
    )));
    assert!(xml.contains(&format!(
        r#"<w:tc><w:p><w:pPr><w:pStyle w:val="MyQuote"/></w:pPr>{RUNS}</w:p></w:tc>"#
    )));

    let reopened = open(out);
    let (p1, in_cell) = (para(&reopened, "/body/p[1]"), para(&reopened, cell));
    assert_eq!(
        (p1.style.as_deref(), p1.heading_level),
        (Some("1"), Some(1))
    );
    assert_eq!(p1.align, ParagraphAlign::Right);
    assert_eq!(
        (in_cell.style.as_deref(), in_cell.heading_level),
        (Some("MyQuote"), None)
    );
    // the second run had no formatting of its own: it now shows the new style
    assert!(looks(&reopened, cell)[1].2);
    assert_eq!(reopened.outline().headings.len(), 1);

    // an exact id wins, and a second switch replaces the first
    let again = apply(&reopened, &[set_style("/body/p[1]", "myquote")]);
    assert!(part(&again, MAIN).contains(r#"<w:pPr><w:pStyle w:val="MyQuote"/><w:keepNext/>"#));
    assert_eq!(part(&again, STYLES), part(doc.source_bytes(), STYLES));
}

fn bold_run(text: &str) -> StyledRunInput {
    StyledRunInput {
        text: text.to_string(),
        bold: true,
        italic: true,
        font_size_half_pt: Some(22),
        ..StyledRunInput::default()
    }
}

#[test]
fn set_paragraph_style_adds_only_the_missing_built_in_and_refreshes_the_batch() {
    let blank = DocxDocument::create_blank().unwrap();
    let heading = DocEdit::InsertParagraphAfter {
        after_path: Some("/body/p[1]".to_string()),
        runs: vec![StyledRunInput {
            text: "개요".to_string(),
            ..StyledRunInput::default()
        }],
        heading_level: Some(1),
        align: None,
        style_id: None,
        list: None,
    };
    let set_text = DocEdit::SetParagraph {
        path: "/body/p[1]".to_string(),
        runs: vec![StyledRunInput {
            text: "본문".to_string(),
            ..StyledRunInput::default()
        }],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    };
    let doc = open(apply(&blank, &[set_text, heading]));
    // the engine wrote the heading with a direct outline level
    assert!(part(doc.source_bytes(), MAIN).contains(r#"<w:outlineLvl w:val="0"/>"#));
    assert_eq!(doc.outline().headings.len(), 1);
    let before = part(doc.source_bytes(), STYLES);

    let restyle = DocEdit::SetParagraph {
        path: "/body/p[1]".to_string(),
        runs: vec![bold_run("본문")],
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: false,
    };
    let edits = [
        set_style("/body/p[2]", "Quote"),
        set_style("/body/p[1]", "heading 4"),
        // Heading4 is bold italic 11pt: asked for after the style exists, that look is inherited
        restyle,
    ];
    let out = apply(&doc, &edits);
    let styles = part(&out, STYLES);
    // the two new styles sit before </w:styles>; everything that was there is still there
    let kept = before.strip_suffix("</w:styles>").unwrap();
    assert!(styles.starts_with(kept) && styles.ends_with("</w:style></w:styles>"));
    let added = &styles[kept.len()..];
    assert_eq!(added.matches("<w:style ").count(), 2);
    assert!(added.contains(r#"w:styleId="Quote""#) && added.contains(r#"w:styleId="Heading4""#));
    assert!(added.contains(r#"<w:basedOn w:val="Normal"/>"#));
    // no other built-in was preloaded
    for other in ["Heading5", "Heading6", "Title", "Subtitle"] {
        assert!(!styles.contains(other), "{other} was added");
    }

    let xml = part(&out, MAIN);
    assert!(!xml.contains("outlineLvl"), "{xml}");
    assert!(xml.contains(r#"<w:pPr><w:pStyle w:val="Quote"/></w:pPr>"#));
    // the restyled run asks for exactly what Heading4 gives, so nothing is written on the run
    assert!(xml.contains(
        r#"<w:p><w:pPr><w:pStyle w:val="Heading4"/></w:pPr><w:r><w:t xml:space="preserve">본문</w:t></w:r></w:p>"#
    ), "{xml}");

    let reopened = open(out);
    let (p1, p2) = (para(&reopened, "/body/p[1]"), para(&reopened, "/body/p[2]"));
    assert_eq!(
        (p1.style.as_deref(), p1.heading_level),
        (Some("Heading4"), Some(4))
    );
    assert_eq!(
        (p2.style.as_deref(), p2.heading_level),
        (Some("Quote"), None)
    );
    assert_eq!(p2.align, ParagraphAlign::Center);
    // the former Heading1 left the outline; the new Heading4 is in it
    let headings: Vec<(&str, u8)> = reopened
        .outline()
        .headings
        .iter()
        .map(|h| (h.path.as_str(), h.level))
        .collect();
    assert_eq!(headings, [("/body/p[1]", 4)]);
    assert!(looks(&reopened, "/body/p[1]")[0].1);
    let ids: Vec<&str> = reopened.styles().iter().map(|s| s.id.as_str()).collect();
    assert_eq!(
        ids,
        ["Normal", "Heading1", "Heading2", "Heading3", "Quote", "Heading4"]
    );

    // the style exists now: using it again leaves the styles part alone
    let again = apply(&reopened, &[set_style("/body/p[1]", "Quote")]);
    assert_eq!(part(&again, STYLES), styles);
}

#[test]
fn set_paragraph_style_creates_a_styles_part_when_there_is_none() {
    let body = format!("<w:p>{RUNS}</w:p>");
    let doc = open(package(&body, Parts::default()));
    assert!(!has_part(doc.source_bytes(), STYLES));
    let out = apply(
        &doc,
        &[
            set_style("/body/p[1]", "Title"),
            set_style("/body/p[1]", "Normal"),
        ],
    );
    let styles = part(&out, STYLES);
    assert_eq!(styles.matches("<w:style ").count(), 2);
    // with no default paragraph style in the document, the new Normal becomes it
    assert!(styles.contains(r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal">"#));
    assert!(part(&out, "word/_rels/document.xml.rels").contains("/styles\" Target=\"styles.xml\""));
    assert!(part(&out, "[Content_Types].xml").contains(&format!(
        r#"<Override PartName="/word/styles.xml" ContentType="{CT}.styles+xml"/>"#
    )));
    assert!(part(&out, MAIN).contains(&format!(
        r#"<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr>{RUNS}</w:p>"#
    )));
    let reopened = open(out);
    let ids: Vec<(&str, bool)> = reopened
        .styles()
        .iter()
        .map(|s| (s.id.as_str(), s.is_default))
        .collect();
    assert_eq!(ids, [("Title", false), ("Normal", true)]);
    assert_eq!(reopened.styles()[0].font_size_half_pt, Some(56));
}

#[test]
fn set_paragraph_style_refuses_unknown_styles_and_bad_targets() {
    let doc = localized();
    let fails = |edit: DocEdit| doc.apply_edits_bytes(&[edit], &EditOptions::default());
    assert!(matches!(
        fails(set_style("/body/p[1]", "NoSuchStyle")),
        Err(DocxError::InvalidEdit(m)) if m.contains("NoSuchStyle")
    ));
    assert!(matches!(
        fails(set_style("/body/p[1]", "Heading10")),
        Err(DocxError::InvalidEdit(_))
    ));
    assert!(matches!(
        fails(set_style("/body/p[1]", " ")),
        Err(DocxError::InvalidEdit(_))
    ));
    assert!(matches!(
        fails(set_style("/body/p[9]", "MyQuote")),
        Err(DocxError::TargetNotFound(_))
    ));
    assert!(matches!(
        fails(set_style("/body/tbl[1]", "MyQuote")),
        Err(DocxError::TargetNotFound(_))
    ));
}

#[test]
fn set_paragraph_style_is_refused_under_protection() {
    let protected = |attrs: &str| {
        let settings = format!(r#"<w:documentProtection {attrs} w:enforcement="1"/>"#);
        let parts = Parts {
            styles: Some(LOCALIZED),
            settings: Some(&settings),
            ..Parts::default()
        };
        open(package(&format!("<w:p>{RUNS}</w:p>"), parts))
    };
    let edit = [set_style("/body/p[1]", "MyQuote")];
    for (attrs, kind) in [
        (r#"w:edit="readOnly""#, ProtectionKind::ReadOnly),
        (r#"w:edit="comments""#, ProtectionKind::Comments),
        (
            r#"w:edit="trackedChanges" w:formatting="1""#,
            ProtectionKind::TrackedChanges,
        ),
        (r#"w:edit="forms""#, ProtectionKind::Forms),
        (r#"w:formatting="1""#, ProtectionKind::None),
    ] {
        let doc = protected(attrs);
        match doc.apply_edits_bytes(&edit, &EditOptions::default()) {
            Err(DocxError::ProtectedDocument { kind: got, detail }) => {
                assert_eq!(got, kind, "{attrs}");
                assert!(detail.starts_with("SetParagraphStyle"), "{detail}");
            }
            other => panic!(
                "{attrs}: expected a protection refusal, got {:?}",
                other.map(|o| o.1)
            ),
        }
        // forcing it through works and changes the paragraph
        let force = EditOptions {
            force_unprotect: true,
            ..EditOptions::default()
        };
        let (out, _) = doc.apply_edits_bytes(&edit, &force).unwrap();
        assert_eq!(
            para(&open(out), "/body/p[1]").style.as_deref(),
            Some("MyQuote")
        );
    }

    // tracked-changes protection alone records the style change as a <w:pPrChange>
    let doc = protected(r#"w:edit="trackedChanges""#);
    let (out, outcome) = doc
        .apply_edits_bytes(&edit, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.tracked_revisions_added, 1);
    let main = part(&out, MAIN);
    assert!(
        main.contains(r#"<w:pStyle w:val="MyQuote"/><w:pPrChange "#),
        "{main}"
    );
    let reopened = open(out);
    assert_eq!(
        para(&reopened, "/body/p[1]").style.as_deref(),
        Some("MyQuote")
    );
    let force = EditOptions {
        force_unprotect: true,
        ..EditOptions::default()
    };
    let (back, _) = reopened
        .apply_edits_bytes(&[DocEdit::RejectAllRevisions], &force)
        .unwrap();
    assert_eq!(para(&open(back), "/body/p[1]").style, None);
}

#[cfg(feature = "serde")]
#[test]
fn set_paragraph_style_and_style_summary_round_trip_through_serde() {
    // serde_json is not a dependency: the derive compiling for both types is the check
    fn assert_serde<T: serde::Serialize + serde::de::DeserializeOwned>() {}
    assert_serde::<DocEdit>();
    assert_serde::<bitefoundry_docx::StyleSummary>();
}
