//! v0.7.0 tabs and boxes: custom tab stops and w:defaultTabStop, paragraph borders and shading
//! through the style cascade and the theme, run shading next to run highlight, the display-only
//! w:caps / w:smallCaps toggles, and writing all of them with SetParagraphProps / SetParagraph.

use bitefoundry_docx::{
    BorderSpec, DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent,
    InlineSegment, ParagraphBorders, ParagraphData, PropChange, StyledRunInput, TabAlign,
    TabLeader, TabStop,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const MAIN: &str = "word/document.xml";

/// A package with the body, plus the parts (relationship kind, name under word/, whole XML)
/// the main part points to.
fn package(body: &str, parts: &[(&str, &str, String)]) -> Vec<u8> {
    let mut rels = String::new();
    for (i, (kind, name, _)) in parts.iter().enumerate() {
        let id = i + 1;
        rels += &format!(r#"<Relationship Id="rId{id}" Type="{REL}/{kind}" Target="{name}"/>"#);
    }
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/></Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {W}><w:body>{body}</w:body></w:document>");
    let names: Vec<String> = parts.iter().map(|p| format!("word/{}", p.1)).collect();
    let mut all: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        (MAIN, main.as_bytes()),
    ];
    all.extend(
        names
            .iter()
            .zip(parts)
            .map(|(n, p)| (n.as_str(), p.2.as_bytes())),
    );
    OpcPackage::create(&all).unwrap().source_bytes().to_vec()
}

fn styles(inner: &str) -> (&'static str, &'static str, String) {
    let xml = format!("{HEAD}<w:styles {W}>{inner}</w:styles>");
    ("styles", "styles.xml", xml)
}

fn settings(name: &'static str, inner: &str) -> (&'static str, &'static str, String) {
    let xml = format!("{HEAD}<w:settings {W}>{inner}</w:settings>");
    ("settings", name, xml)
}

/// A theme whose accent1 is 4F81BD: tint 99 of it is 95B3D7 (MS-OI29500 §2.1.72).
fn theme() -> (&'static str, &'static str, String) {
    let a = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;
    let slot = |name: &str, rgb: &str| format!(r#"<a:{name}><a:srgbClr val="{rgb}"/></a:{name}>"#);
    let colors = slot("dk1", "000000") + &slot("lt1", "FFFFFF") + &slot("accent1", "4F81BD");
    let xml = format!(
        r#"{HEAD}<a:theme {a} name="T"><a:themeElements><a:clrScheme name="T">{colors}</a:clrScheme></a:themeElements></a:theme>"#
    );
    ("theme", "theme/theme1.xml", xml)
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn main_xml(bytes: &[u8]) -> String {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    String::from_utf8(package.read_part(MAIN).unwrap()).unwrap()
}

fn para(doc: &DocxDocument, path: &str) -> ParagraphData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p,
        other => panic!("{path} is not a paragraph: {other:?}"),
    }
}

fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> Vec<u8> {
    doc.apply_edits_bytes(edits, &EditOptions::default())
        .unwrap()
        .0
}

fn stop(pos_twips: i32, align: TabAlign, leader: TabLeader) -> TabStop {
    TabStop {
        pos_twips,
        align,
        leader,
    }
}

fn border(style: &str, size: u32, color: &str) -> Option<BorderSpec> {
    Some(BorderSpec {
        style: style.to_string(),
        size_eighths_pt: Some(size),
        color: Some(color.to_string()),
    })
}

/// (text, shading, highlight, caps, small caps) of every text run of the paragraph at path.
type Look = (String, Option<String>, Option<String>, bool, bool);

fn looks(doc: &DocxDocument, path: &str) -> Vec<Look> {
    let texts = para(doc, path)
        .segments
        .into_iter()
        .filter_map(|s| match s {
            InlineSegment::Text {
                text,
                shading,
                highlight,
                caps,
                small_caps,
                ..
            } => Some((text, shading, highlight, caps, small_caps)),
            _ => None,
        });
    texts.collect()
}

fn look(text: &str, shading: Option<&str>, highlight: Option<&str>, caps: [bool; 2]) -> Look {
    let owned = |v: Option<&str>| v.map(str::to_string);
    let [caps, small] = caps;
    (
        text.to_string(),
        owned(shading),
        owned(highlight),
        caps,
        small,
    )
}

/// SetParagraphProps on path that changes tabs, borders and shading only.
fn props(
    path: &str,
    tabs: PropChange<Vec<TabStop>>,
    borders: PropChange<ParagraphBorders>,
    shading: PropChange<String>,
) -> DocEdit {
    let borders = match borders {
        PropChange::Set(b) => PropChange::Set(Box::new(b)),
        PropChange::Keep => PropChange::Keep,
        PropChange::Clear => PropChange::Clear,
    };
    DocEdit::SetParagraphProps {
        path: path.to_string(),
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        keep_next: None,
        keep_lines: None,
        widow_control: None,
        tabs,
        borders,
        shading,
    }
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
        preserve_base_style: false,
    }
}

#[test]
fn default_tab_stop_comes_from_the_related_settings_part_or_is_720() {
    let body = "<w:p><w:r><w:t>a</w:t></w:r></w:p>";
    // the settings part is found through its relationship, not at word/settings.xml
    let moved = settings("custom/prefs.xml", r#"<w:defaultTabStop w:val="1440"/>"#);
    assert_eq!(open(package(body, &[moved])).default_tab_stop_twips(), 1440);
    let silent = settings("settings.xml", "<w:evenAndOddHeaders/>");
    assert_eq!(open(package(body, &[silent])).default_tab_stop_twips(), 720);
    assert_eq!(open(package(body, &[])).default_tab_stop_twips(), 720);
}

#[test]
fn tab_stops_add_up_through_the_style_chain_and_clear_cancels_an_inherited_stop() {
    let defs = r#"<w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/><w:pPr><w:tabs><w:tab w:val="right" w:pos="3000" w:leader="hyphen"/><w:tab w:val="left" w:pos="1000"/><w:tab w:val="center" w:pos="2000" w:leader="dot"/></w:tabs></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Child"><w:name w:val="Child"/><w:basedOn w:val="Base"/><w:pPr><w:tabs><w:tab w:val="decimal" w:pos="2000" w:leader="underscore"/><w:tab w:val="clear" w:pos="1000"/></w:tabs></w:pPr></w:style>"#;
    let body = r#"<w:p><w:pPr><w:pStyle w:val="Base"/></w:pPr><w:r><w:t>base</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Child"/></w:pPr><w:r><w:t>child</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Child"/><w:tabs><w:tab w:val="clear" w:pos="3000"/><w:tab w:val="left" w:pos="500"/></w:tabs></w:pPr><w:r><w:t>direct</w:t></w:r></w:p><w:p><w:r><w:t>plain</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="9000" w:leader="dot"/></w:tabs></w:pPr><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let doc = open(package(body, &[styles(defs)]));
    let inherited = stop(3000, TabAlign::Right, TabLeader::Hyphen);
    assert_eq!(
        para(&doc, "/body/p[1]").tabs,
        [
            stop(1000, TabAlign::Left, TabLeader::None),
            stop(2000, TabAlign::Center, TabLeader::Dot),
            inherited.clone(),
        ],
        "sorted by position"
    );
    let overridden = stop(2000, TabAlign::Decimal, TabLeader::Underscore);
    assert_eq!(
        para(&doc, "/body/p[2]").tabs,
        [overridden.clone(), inherited],
        "the child replaces the stop at 2000 and clears the one at 1000"
    );
    assert_eq!(
        para(&doc, "/body/p[3]").tabs,
        [stop(500, TabAlign::Left, TabLeader::None), overridden],
        "the paragraph clears the stop at 3000 and adds its own"
    );
    assert!(para(&doc, "/body/p[4]").tabs.is_empty());
    assert_eq!(
        para(&doc, "/body/tbl[1]/tr[1]/tc[1]/p[1]").tabs,
        [stop(9000, TabAlign::Right, TabLeader::Dot)]
    );
}

#[test]
fn paragraph_borders_cascade_resolve_theme_colours_and_none_clears_a_side() {
    let defs = r#"<w:style w:type="paragraph" w:styleId="Boxed"><w:name w:val="Boxed"/><w:pPr><w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="FF0000"/><w:left w:val="dotted" w:sz="2" w:color="auto"/><w:bottom w:val="double" w:sz="6" w:color="000000" w:themeColor="accent1" w:themeTint="99"/><w:right w:val="single" w:sz="8" w:color="00ff00"/><w:between w:val="dashed" w:sz="4" w:color="0000FF"/></w:pBdr></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Open"><w:name w:val="Open"/><w:basedOn w:val="Boxed"/><w:pPr><w:pBdr><w:top w:val="none"/></w:pBdr></w:pPr></w:style>"#;
    let body = r#"<w:p><w:pPr><w:pStyle w:val="Boxed"/></w:pPr><w:r><w:t>boxed</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Open"/><w:pBdr><w:left w:val="thick" w:sz="12" w:color="123456"/><w:bottom w:val="nil"/></w:pBdr></w:pPr><w:r><w:t>open</w:t></w:r></w:p><w:p><w:pPr><w:pBdr><w:top w:val="none"/></w:pBdr><w:pPrChange w:id="1" w:author="a"><w:pPr><w:pBdr><w:top w:val="single" w:sz="4" w:color="FF0000"/></w:pBdr></w:pPr></w:pPrChange></w:pPr><w:r><w:t>plain</w:t></w:r></w:p>"#;
    let doc = open(package(body, &[styles(defs), theme()]));
    let boxed = ParagraphBorders {
        top: border("single", 4, "FF0000"),
        bottom: border("double", 6, "95B3D7"),
        left: border("dotted", 2, "auto"),
        right: border("single", 8, "00FF00"),
        between: border("dashed", 4, "0000FF"),
    };
    assert_eq!(para(&doc, "/body/p[1]").borders, Some(boxed.clone()));
    let open_top = ParagraphBorders {
        top: None,
        bottom: None,
        left: border("thick", 12, "123456"),
        ..boxed
    };
    assert_eq!(
        para(&doc, "/body/p[2]").borders,
        Some(open_top),
        "the style clears the top, the paragraph clears the bottom and replaces the left"
    );
    assert_eq!(
        para(&doc, "/body/p[3]").borders,
        None,
        "a none side draws nothing; the borders of a tracked earlier state are not the paragraph's"
    );
}

#[test]
fn paragraph_shading_run_shading_and_run_highlight_stay_apart() {
    let defs = r#"<w:style w:type="paragraph" w:styleId="Tinted"><w:name w:val="Tinted"/><w:pPr><w:shd w:val="clear" w:color="auto" w:fill="EEEEEE"/></w:pPr></w:style><w:style w:type="character" w:styleId="Marked"><w:name w:val="Marked"/><w:rPr><w:shd w:val="clear" w:color="auto" w:fill="DDDDDD" w:themeFill="accent1"/></w:rPr></w:style>"#;
    let shd = |attrs: &str| format!(r#"<w:shd w:val="clear" w:color="auto" {attrs}/>"#);
    let p = |ppr: &str, runs: &str| format!("<w:p><w:pPr>{ppr}</w:pPr>{runs}</w:p>");
    let run = |rpr: &str, text: &str| format!("<w:r><w:rPr>{rpr}</w:rPr><w:t>{text}</w:t></w:r>");
    let tinted = r#"<w:pStyle w:val="Tinted"/>"#;
    let body = [
        p(&shd(r#"w:fill="ffff00""#), &run("", "literal")),
        p(
            &shd(r#"w:fill="DDDDDD" w:themeFill="accent1" w:themeFillTint="99""#),
            &run("", "themed"),
        ),
        p(tinted, &run("", "styled")),
        p(
            &format!("{tinted}{}", shd(r#"w:fill="auto""#)),
            &run("", "auto"),
        ),
        p(&format!(r#"{tinted}<w:shd w:val="nil"/>"#), &run("", "nil")),
        p(
            tinted,
            &[
                run(&shd(r#"w:fill="00FF00""#), "shaded"),
                run(r#"<w:highlight w:val="yellow"/>"#, "lit"),
                run(r#"<w:rStyle w:val="Marked"/>"#, "marked"),
                run(
                    &format!(r#"<w:rStyle w:val="Marked"/>{}"#, shd(r#"w:fill="auto""#)),
                    "unmarked",
                ),
            ]
            .concat(),
        ),
    ]
    .concat();
    let doc = open(package(&body, &[styles(defs), theme()]));
    let shading = |n: usize| para(&doc, &format!("/body/p[{n}]")).shading;
    assert_eq!(shading(1).as_deref(), Some("FFFF00"));
    assert_eq!(
        shading(2).as_deref(),
        Some("95B3D7"),
        "the theme fill wins over the cached hex"
    );
    assert_eq!(shading(3).as_deref(), Some("EEEEEE"), "from the style");
    assert_eq!(shading(4), None, "an auto fill clears the style's fill");
    assert_eq!(shading(5), None, "a nil pattern clears the style's fill");
    assert_eq!(shading(6).as_deref(), Some("EEEEEE"));
    assert_eq!(
        looks(&doc, "/body/p[6]"),
        [
            look("shaded", Some("00FF00"), None, [false; 2]),
            look("lit", None, Some("yellow"), [false; 2]),
            look("marked", Some("4F81BD"), None, [false; 2]),
            look("unmarked", None, None, [false; 2]),
        ],
        "paragraph shading is not run shading, and run shading is not highlight"
    );
}

#[test]
fn caps_and_small_caps_are_toggle_properties_and_never_change_the_text() {
    let defs = r#"<w:style w:type="paragraph" w:styleId="Shout"><w:name w:val="Shout"/><w:rPr><w:caps/></w:rPr></w:style><w:style w:type="character" w:styleId="CapsChar"><w:name w:val="CapsChar"/><w:rPr><w:caps/></w:rPr></w:style><w:style w:type="character" w:styleId="SmallChar"><w:name w:val="SmallChar"/><w:rPr><w:smallCaps/></w:rPr></w:style>"#;
    let run = |rpr: &str, text: &str| format!("<w:r><w:rPr>{rpr}</w:rPr><w:t>{text}</w:t></w:r>");
    let runs = [
        run("", "plain "),
        run(r#"<w:rStyle w:val="CapsChar"/>"#, "toggled "),
        run(r#"<w:caps w:val="0"/>"#, "direct off "),
        run(r#"<w:rStyle w:val="SmallChar"/>"#, "small"),
    ]
    .concat();
    let body = format!(
        r#"<w:p><w:pPr><w:pStyle w:val="Shout"/></w:pPr>{runs}</w:p><w:p>{}{}</w:p>"#,
        run("<w:smallCaps/>", "hello World "),
        run(r#"<w:rStyle w:val="CapsChar"/>"#, "caps"),
    );
    let doc = open(package(&body, &[styles(defs)]));
    assert_eq!(
        looks(&doc, "/body/p[1]"),
        [
            look("plain ", None, None, [true, false]),
            look("toggled ", None, None, [false, false]),
            look("direct off ", None, None, [false, false]),
            look("small", None, None, [true, true]),
        ],
        "a character style flips what the paragraph style gives; direct formatting sets it"
    );
    assert_eq!(
        looks(&doc, "/body/p[2]"),
        [
            look("hello World ", None, None, [false, true]),
            look("caps", None, None, [true, false]),
        ]
    );
    let text = para(&doc, "/body/p[2]").text;
    assert_eq!(text, "hello World caps", "the characters stay as typed");
}

const KEPT_RUN: &str = r#"<w:r><w:rPr><w:b/><w:noProof/></w:rPr><w:t>Alpha</w:t></w:r><w:bookmarkStart w:id="1" w:name="bm"/><w:bookmarkEnd w:id="1"/>"#;
const SIBLING: &str = r#"<w:p><w:pPr><w:keepLines/></w:pPr><w:r><w:t>beta</w:t></w:r></w:p>"#;

fn edit_body() -> String {
    format!(
        r#"<w:p><w:pPr><w:keepNext/><w:pBdr><w:bar w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:pBdr><w:spacing w:after="120"/><w:jc w:val="center"/></w:pPr>{KEPT_RUN}</w:p>{SIBLING}<w:p/>"#
    )
}

#[test]
fn set_paragraph_props_writes_and_clears_tabs_borders_and_shading_in_schema_order() {
    let doc = open(package(&edit_body(), &[]));
    let tabs = vec![
        stop(7200, TabAlign::Right, TabLeader::Dot),
        stop(1440, TabAlign::Decimal, TabLeader::None),
        stop(2880, TabAlign::Center, TabLeader::Underscore),
    ];
    let borders = ParagraphBorders {
        top: border("single", 4, "ff0000"),
        bottom: border("double", 6, "auto"),
        left: None,
        right: border("dashed", 8, "0000FF"),
        between: border("dotted", 2, "00FF00"),
    };
    let edits = [
        props(
            "/body/p[1]",
            PropChange::Set(tabs.clone()),
            PropChange::Set(borders.clone()),
            PropChange::Set("#ddeeff".to_string()),
        ),
        props(
            "/body/p[3]",
            PropChange::Keep,
            PropChange::Keep,
            PropChange::Set("ABCDEF".to_string()),
        ),
    ];
    let bytes = apply(&doc, &edits);
    let xml = main_xml(&bytes);
    let order = [
        "<w:keepNext/>",
        "<w:pBdr>",
        "<w:top ",
        "<w:bottom ",
        "<w:right ",
        "<w:between ",
        "<w:bar ",
        "</w:pBdr>",
        r#"<w:shd w:val="clear" w:color="auto" w:fill="DDEEFF"/>"#,
        "<w:tabs>",
        r#"<w:tab w:val="decimal" w:pos="1440"/>"#,
        r#"<w:tab w:val="center" w:leader="underscore" w:pos="2880"/>"#,
        r#"<w:tab w:val="right" w:leader="dot" w:pos="7200"/>"#,
        "</w:tabs>",
        r#"<w:spacing w:after="120"/>"#,
        r#"<w:jc w:val="center"/>"#,
        KEPT_RUN,
        SIBLING,
    ];
    let mut from = 0;
    for piece in order {
        let at = xml[from..].find(piece);
        from += at.unwrap_or_else(|| panic!("{piece} is missing or out of order in {xml}"));
    }

    let saved = open(bytes);
    let p1 = para(&saved, "/body/p[1]");
    let mut sorted = tabs;
    sorted.sort_by_key(|t| t.pos_twips);
    assert_eq!(p1.tabs, sorted);
    let read = ParagraphBorders {
        top: border("single", 4, "FF0000"),
        ..borders
    };
    assert_eq!(p1.borders, Some(read));
    assert_eq!(p1.shading.as_deref(), Some("DDEEFF"));
    assert_eq!(p1.text, "Alpha");
    assert_eq!(p1.bookmark_names, ["bm"]);
    let p3 = para(&saved, "/body/p[3]");
    assert_eq!(p3.shading.as_deref(), Some("ABCDEF"), "an empty <w:p/>");
    assert_eq!((p3.tabs.len(), p3.borders), (0, None));

    // replacing the borders keeps what the engine does not model, and drops a side left out
    let only_left = ParagraphBorders {
        left: border("single", 4, "auto"),
        ..ParagraphBorders::default()
    };
    let change = props(
        "/body/p[1]",
        PropChange::Keep,
        PropChange::Set(only_left.clone()),
        PropChange::Keep,
    );
    let bytes = apply(&saved, &[change]);
    let xml = main_xml(&bytes);
    assert!(xml.contains(
        r#"<w:pBdr><w:left w:val="single" w:sz="4" w:space="4" w:color="auto"/><w:bar "#
    ));
    let saved = open(bytes);
    let p1 = para(&saved, "/body/p[1]");
    assert_eq!(p1.borders, Some(only_left));
    assert_eq!((p1.tabs.len(), p1.shading.as_deref()), (3, Some("DDEEFF")));

    let clear = props(
        "/body/p[1]",
        PropChange::Clear,
        PropChange::Clear,
        PropChange::Clear,
    );
    let bytes = apply(&saved, &[clear]);
    let xml = main_xml(&bytes);
    let expected = format!(
        r#"<w:p><w:pPr><w:keepNext/><w:spacing w:after="120"/><w:jc w:val="center"/></w:pPr>{KEPT_RUN}</w:p>{SIBLING}"#
    );
    assert!(xml.contains(&expected), "{xml}");
    let p1 = para(&open(bytes), "/body/p[1]");
    assert_eq!((p1.tabs.len(), p1.borders, p1.shading), (0, None, None));
}

#[test]
fn set_paragraph_props_cancels_what_the_style_gives() {
    let defs = r#"<w:style w:type="paragraph" w:styleId="Boxed"><w:name w:val="Boxed"/><w:pPr><w:pBdr><w:top w:val="single" w:sz="4" w:color="FF0000"/></w:pBdr><w:tabs><w:tab w:val="left" w:pos="1000"/></w:tabs></w:pPr></w:style>"#;
    let body = r#"<w:p><w:pPr><w:pStyle w:val="Boxed"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>"#;
    let doc = open(package(body, &[styles(defs)]));
    let none = BorderSpec {
        style: "none".to_string(),
        size_eighths_pt: None,
        color: None,
    };
    let borders = ParagraphBorders {
        top: Some(none),
        ..ParagraphBorders::default()
    };
    let tabs = vec![stop(1000, TabAlign::Clear, TabLeader::None)];
    let edit = props(
        "/body/p[1]",
        PropChange::Set(tabs),
        PropChange::Set(borders),
        PropChange::Keep,
    );
    let p = para(&open(apply(&doc, &[edit])), "/body/p[1]");
    assert_eq!((p.tabs.len(), p.borders), (0, None));
}

#[test]
fn set_paragraph_writes_caps_small_caps_and_run_shading_in_schema_order() {
    let doc = open(package(&edit_body(), &[]));
    let every = StyledRunInput {
        text: "be".to_string(),
        bold: true,
        italic: true,
        underline: true,
        strike: true,
        font_size_half_pt: Some(24),
        color: Some("FF0000".to_string()),
        highlight: Some("yellow".to_string()),
        vert_align: Some(bitefoundry_docx::VertAlign::Superscript),
        shading: Some("00ff00".to_string()),
        caps: true,
        small_caps: true,
        ..StyledRunInput::default()
    };
    let small = StyledRunInput {
        text: "ta".to_string(),
        small_caps: true,
        ..StyledRunInput::default()
    };
    let bytes = apply(&doc, &[set("/body/p[2]", vec![every, small])]);
    let xml = main_xml(&bytes);
    let rpr = r#"<w:rPr><w:b/><w:i/><w:caps/><w:smallCaps/><w:strike/><w:color w:val="FF0000"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:highlight w:val="yellow"/><w:u w:val="single"/><w:shd w:val="clear" w:color="auto" w:fill="00FF00"/><w:vertAlign w:val="superscript"/></w:rPr>"#;
    assert!(xml.contains(rpr), "{xml}");
    assert!(xml.contains("<w:rPr><w:smallCaps/></w:rPr>"), "{xml}");
    assert!(xml.contains(KEPT_RUN) && xml.contains("<w:keepLines/>"));

    let saved = open(bytes);
    assert_eq!(
        looks(&saved, "/body/p[2]"),
        [
            look("be", Some("00FF00"), Some("yellow"), [true, true]),
            look("ta", None, None, [false, true]),
        ]
    );
    assert_eq!(para(&saved, "/body/p[2]").text, "beta");

    // turning both off again leaves a plain run
    let plain = StyledRunInput {
        text: "beta".to_string(),
        ..StyledRunInput::default()
    };
    let bytes = apply(&saved, &[set("/body/p[2]", vec![plain])]);
    assert_eq!(
        looks(&open(bytes), "/body/p[2]"),
        [look("beta", None, None, [false; 2])]
    );
}

#[test]
fn a_colour_that_is_not_hex_or_a_border_without_a_style_is_refused() {
    let doc = open(package(&edit_body(), &[]));
    let refused = |edit: DocEdit| {
        let result = doc.apply_edits_bytes(&[edit], &EditOptions::default());
        assert!(
            matches!(result, Err(DocxError::InvalidEdit(_))),
            "{result:?}"
        );
    };
    let keep = || (PropChange::Keep, PropChange::Keep);
    let (tabs, borders) = keep();
    refused(props(
        "/body/p[1]",
        tabs,
        borders,
        PropChange::Set("red".into()),
    ));
    let bad_color = ParagraphBorders {
        top: border("single", 4, "red"),
        ..ParagraphBorders::default()
    };
    refused(props(
        "/body/p[1]",
        PropChange::Keep,
        PropChange::Set(bad_color),
        PropChange::Keep,
    ));
    let no_style = ParagraphBorders {
        top: border(" ", 4, "auto"),
        ..ParagraphBorders::default()
    };
    refused(props(
        "/body/p[1]",
        PropChange::Keep,
        PropChange::Set(no_style),
        PropChange::Keep,
    ));
    let run = StyledRunInput {
        text: "x".to_string(),
        shading: Some("green".to_string()),
        ..StyledRunInput::default()
    };
    refused(set("/body/p[2]", vec![run]));
}

#[cfg(feature = "serde")]
#[test]
fn edits_written_before_tabs_and_boxes_still_deserialize() {
    use serde::de::value::{Error, MapDeserializer};
    use serde::Deserialize;

    // the crate has no JSON dependency: these maps stand for
    // {"op": "set_paragraph_props", "path": "/body/p[1]"} and {"text": "hi"}
    let old = [("op", "set_paragraph_props"), ("path", "/body/p[1]")];
    let edit = DocEdit::deserialize(MapDeserializer::<_, Error>::new(old.into_iter())).unwrap();
    let kept = props(
        "/body/p[1]",
        PropChange::Keep,
        PropChange::Keep,
        PropChange::Keep,
    );
    assert_eq!(edit, kept);
    let old = MapDeserializer::<_, Error>::new([("text", "hi")].into_iter());
    let run = StyledRunInput::deserialize(old).unwrap();
    assert_eq!(
        (run.shading, run.caps, run.small_caps),
        (None, false, false)
    );
    let old = MapDeserializer::<_, Error>::new([("align", "left")].into_iter());
    assert!(TabStop::deserialize(old).is_err(), "a position is required");

    fn assert_serde<T: serde::Serialize + serde::de::DeserializeOwned>() {}
    assert_serde::<TabStop>();
    assert_serde::<ParagraphBorders>();
    assert_serde::<ParagraphData>();
}
