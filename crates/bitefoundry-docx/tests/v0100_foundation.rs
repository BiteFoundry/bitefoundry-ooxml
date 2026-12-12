//! v0.10.0 foundation: <w:pgBorders> keeps its schema position when a section gains <w:cols> or
//! <w:titlePg>, a SetParagraph restyle changes only the run properties it is asked to change, and
//! ChartSummary names its chart part and embedded workbook.

use bitefoundry_docx::{
    DocEdit, DocxDocument, EditOptions, HeaderFooterAction, HeaderFooterKind, HeaderFooterSlot,
    PropChange, RevisionKind, SectionColumns, StyledRunInput,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#,
);
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const MAIN: &str = "word/document.xml";
/// A paragraph style and the character style Strong, which is bold.
const STYLES: &str = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>"#;

fn rels(list: &str) -> String {
    format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{list}</Relationships>"#)
}

/// A document with body and a styles part; main_rels are further relationships of the main part
/// and extra further parts, as written.
fn doc(body: &str, main_rels: &str, extra: &[(&str, String)]) -> DocxDocument {
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/></Types>"#
    );
    let root = rels(&format!(
        r#"<Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/>"#
    ));
    let doc_rels = rels(&format!(
        r#"<Relationship Id="rIdStyles" Type="{REL}/styles" Target="styles.xml"/>{main_rels}"#
    ));
    let styles = format!("{HEAD}<w:styles {NS}>{STYLES}</w:styles>");
    let main = format!("{HEAD}<w:document {NS}><w:body>{body}</w:body></w:document>");
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", doc_rels.as_bytes()),
        (MAIN, main.as_bytes()),
        ("word/styles.xml", styles.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(n, x)| (*n, x.as_bytes())));
    open(OpcPackage::create(&parts).unwrap().source_bytes().to_vec())
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// Applies edits, recording them as tracked changes when track is set, and reopens the result.
fn apply(doc: &DocxDocument, edits: &[DocEdit], track: bool) -> DocxDocument {
    let opts = EditOptions {
        track_all_changes: track,
        ..EditOptions::default()
    };
    open(doc.apply_edits_bytes(edits, &opts).unwrap().0)
}

/// The inside of <w:body>.
fn body(doc: &DocxDocument) -> String {
    let main = String::from_utf8(doc.read_part_bytes(MAIN).unwrap()).unwrap();
    let (from, to) = (
        main.find("<w:body>").unwrap() + 8,
        main.rfind("</w:body>").unwrap(),
    );
    main[from..to].to_string()
}

// ---- <w:pgBorders> ----

const BORDERS: &str = r#"<w:pgBorders w:offsetFrom="page"><w:top w:val="single" w:sz="4" w:space="24" w:color="auto"/></w:pgBorders>"#;

fn bordered_doc() -> DocxDocument {
    doc(
        &format!(
            r#"<w:p><w:r><w:t>text</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>{BORDERS}<w:docGrid w:linePitch="360"/></w:sectPr>"#
        ),
        "",
        &[],
    )
}

/// Offsets in the body of each needle, which must all be there, in the order given.
fn assert_in_order(xml: &str, needles: &[&str]) {
    let at: Vec<usize> = needles
        .iter()
        .map(|n| xml.find(n).unwrap_or_else(|| panic!("no {n} in {xml}")))
        .collect();
    assert!(at.windows(2).all(|w| w[0] < w[1]), "{needles:?} in {xml}");
}

#[test]
fn columns_and_title_page_go_after_existing_page_borders() {
    let two = SectionColumns {
        num: 2,
        ..SectionColumns::default()
    };
    let columns = DocEdit::SetSectionColumns {
        section_index: None,
        columns: two,
    };
    let first_header = DocEdit::SetHeaderFooter {
        section_index: None,
        kind: HeaderFooterKind::Header,
        slot: HeaderFooterSlot::First,
        action: HeaderFooterAction::Set {
            text_runs: vec![run("cover")],
            align: None,
            page_numbers: None,
        },
    };
    let after = apply(&bordered_doc(), &[columns, first_header], false);
    let xml = body(&after);
    assert!(xml.contains(BORDERS), "{xml}");
    assert_in_order(
        &xml,
        &[
            "<w:headerReference",
            "<w:pgSz",
            "<w:pgMar",
            "<w:pgBorders",
            "<w:cols",
            "<w:titlePg",
            "<w:docGrid",
        ],
    );
    assert_eq!(after.sections()[0].columns.num, 2);
    assert!(after.sections()[0].different_first_page);
}

#[test]
fn set_page_setup_puts_title_page_and_page_numbering_after_page_borders() {
    let setup = DocEdit::SetPageSetup {
        section_index: None,
        width_twips: None,
        height_twips: None,
        landscape: None,
        margin_top_twips: None,
        margin_bottom_twips: None,
        margin_left_twips: None,
        margin_right_twips: None,
        margin_header_twips: None,
        margin_footer_twips: None,
        margin_gutter_twips: None,
        different_first_page: Some(true),
        page_num_start: PropChange::Set(3),
        page_num_fmt: PropChange::Keep,
    };
    let xml = body(&apply(&bordered_doc(), &[setup], false));
    assert!(xml.contains(BORDERS), "{xml}");
    assert_in_order(
        &xml,
        &[
            "<w:pgMar",
            "<w:pgBorders",
            "<w:pgNumType",
            "<w:titlePg",
            "<w:docGrid",
        ],
    );
}

// ---- lossless <w:rPr> restyle ----

/// What the engine does not manage in the run of [RICH]: none of it may be lost or reordered.
const KEPT: [&str; 6] = [
    r#"<w:rStyle w:val="Strong"/>"#,
    r#"w:cs="Arial""#,
    r#"w:hint="eastAsia""#,
    "<w:bCs/>",
    "<w:dstrike/>",
    r#"<w:lang w:val="en-US" w:eastAsia="ko-KR"/><w14:ligatures w14:val="standard"/></w:rPr>"#,
];
const RICH_RPR: &str = r#"<w:rPr><w:rStyle w:val="Strong"/><w:rFonts w:cs="Arial" w:hint="eastAsia"/><w:bCs/><w:dstrike/><w:lang w:val="en-US" w:eastAsia="ko-KR"/><w14:ligatures w14:val="standard"/></w:rPr>"#;

fn rich_doc() -> DocxDocument {
    doc(
        &format!("<w:p><w:r>{RICH_RPR}<w:t>Hello</w:t></w:r></w:p>"),
        "",
        &[],
    )
}

fn run(text: &str) -> StyledRunInput {
    StyledRunInput {
        text: text.to_string(),
        ..StyledRunInput::default()
    }
}

/// The run of [rich_doc] as the reader shows it: bold from its character style, with a double
/// strike.
fn rich_run(text: &str) -> StyledRunInput {
    StyledRunInput {
        bold: true,
        double_strike: Some(true),
        ..run(text)
    }
}

fn set(runs: Vec<StyledRunInput>, preserve: bool) -> DocEdit {
    DocEdit::SetParagraph {
        path: "/body/p[1]".to_string(),
        runs,
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        edit_hyperlinks: false,
        preserve_base_style: preserve,
    }
}

fn assert_kept(xml: &str) {
    for kept in KEPT {
        assert!(xml.contains(kept), "{kept} is gone from {xml}");
    }
}

#[test]
fn a_text_edit_keeps_every_run_property_it_does_not_manage() {
    for preserve in [false, true] {
        let after = apply(
            &rich_doc(),
            &[set(vec![rich_run("Hello there")], preserve)],
            false,
        );
        let xml = body(&after);
        // the new text lands in the run it follows, with all of that run's formatting
        assert_eq!(
            xml.matches(RICH_RPR).count(),
            xml.matches("<w:rPr>").count(),
            "{xml}"
        );
        assert!(
            !xml.contains("<w:b/>") && !xml.contains("<w:strike"),
            "{xml}"
        );
        assert!(xml.contains("Hello") && xml.contains(" there"), "{xml}");
    }
}

#[test]
fn a_restyle_splices_what_changes_into_the_live_run_properties() {
    for preserve in [false, true] {
        // italic on: one new child, in schema order
        let italic = StyledRunInput {
            italic: true,
            ..rich_run("Hello")
        };
        let xml = body(&apply(&rich_doc(), &[set(vec![italic], preserve)], false));
        assert_kept(&xml);
        assert_eq!(
            xml,
            format!(
                "<w:p><w:r>{}<w:t xml:space=\"preserve\">Hello</w:t></w:r></w:p>",
                RICH_RPR.replace("<w:bCs/>", "<w:bCs/><w:i/>")
            )
        );

        // bold off: the character style stays, and its bold is switched off outright
        let plain = StyledRunInput {
            bold: false,
            ..rich_run("Hello")
        };
        let after = apply(&rich_doc(), &[set(vec![plain.clone()], preserve)], false);
        let xml = body(&after);
        assert_kept(&xml);
        assert!(
            xml.contains(r#"<w:rFonts w:cs="Arial" w:hint="eastAsia"/><w:b w:val="0"/><w:bCs/>"#),
            "{xml}"
        );
        // which the engine then sees as the look asked for: nothing more to change
        assert_eq!(
            body(&apply(&after, &[set(vec![plain], preserve)], true)),
            xml
        );
    }
}

#[test]
fn a_font_change_merges_into_r_fonts_and_drops_only_the_theme_fonts_it_overrides() {
    let themed = r#"<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi" w:cs="Arial" w:hint="eastAsia"/>"#;
    let rpr = RICH_RPR.replace(r#"<w:rFonts w:cs="Arial" w:hint="eastAsia"/>"#, themed);
    let before = doc(
        &format!("<w:p><w:r>{rpr}<w:t>Hello</w:t></w:r></w:p>"),
        "",
        &[],
    );
    let georgia = StyledRunInput {
        font: Some("Georgia".into()),
        font_size_half_pt: Some(28),
        ..rich_run("Hello")
    };
    let after = apply(&before, &[set(vec![georgia.clone()], true)], false);
    let xml = body(&after);
    assert_kept(&xml);
    assert!(
        xml.contains(r#"<w:rFonts w:cstheme="minorBidi" w:cs="Arial" w:hint="eastAsia" w:ascii="Georgia" w:hAnsi="Georgia" w:eastAsia="Georgia"/>"#),
        "{xml}"
    );
    assert!(
        !xml.contains("asciiTheme") && !xml.contains("eastAsiaTheme"),
        "{xml}"
    );
    assert_in_order(
        &xml,
        &[
            "<w:dstrike/>",
            r#"<w:sz w:val="28"/><w:szCs w:val="28"/>"#,
            "<w:lang",
        ],
    );
    // asking for the same again changes nothing
    assert_eq!(body(&apply(&after, &[set(vec![georgia], true)], true)), xml);
}

#[test]
fn a_run_asked_to_drop_its_double_strike_loses_that_and_nothing_else() {
    let unstruck = StyledRunInput {
        double_strike: Some(false),
        ..rich_run("Hello")
    };
    let xml = body(&apply(&rich_doc(), &[set(vec![unstruck], true)], false));
    assert_eq!(
        xml,
        format!(
            "<w:p><w:r>{}<w:t xml:space=\"preserve\">Hello</w:t></w:r></w:p>",
            RICH_RPR.replace("<w:dstrike/>", "")
        )
    );
}

#[test]
fn a_tracked_no_op_records_nothing_and_a_tracked_restyle_records_the_whole_old_look() {
    for preserve in [false, true] {
        let before = rich_doc();
        let same = apply(&before, &[set(vec![rich_run("Hello")], preserve)], true);
        // without preserve the run is written anew, which only adds xml:space to its text
        let rewritten = body(&same).replace(r#"<w:t xml:space="preserve">"#, "<w:t>");
        assert_eq!(rewritten, body(&before));
        assert!(same.revisions().is_empty(), "{:?}", same.revisions());

        let plain = StyledRunInput {
            bold: false,
            ..rich_run("Hello")
        };
        let after = apply(&before, &[set(vec![plain], preserve)], true);
        let xml = body(&after);
        let (from, to) = (
            xml.find("<w:rPrChange").unwrap(),
            xml.find("</w:rPrChange>").unwrap() + 14,
        );
        assert_kept(&format!("{}{}", &xml[..from], &xml[to..]));
        assert!(
            xml.contains(&format!("{RICH_RPR}</w:rPrChange></w:rPr>")),
            "{xml}"
        );
        let [revision] = after.revisions() else {
            panic!("one revision, got {:?}", after.revisions())
        };
        assert_eq!(revision.kind, RevisionKind::RunPropsChange);
        // rejecting it gives the run its properties back, byte for byte
        let reject = DocEdit::RejectRevision {
            id: revision.id.clone(),
        };
        let back = body(&apply(&after, &[reject], false));
        assert!(back.contains(&format!("<w:r>{RICH_RPR}<w:t")), "{back}");
    }
}

// ---- chart parts ----

const CHART_REL: &str = r#"<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>"#;

fn chart_para(rel: &str) -> String {
    format!(
        r#"<w:p><w:r><w:drawing><wp:inline><wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="{rel}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"#
    )
}

fn chart_xml(tail: &str) -> String {
    format!(
        r#"{HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="{REL}"><c:chart><c:plotArea><c:pieChart/></c:plotArea></c:chart>{tail}</c:chartSpace>"#
    )
}

#[test]
fn a_chart_names_its_part_and_the_workbook_it_embeds() {
    let data = r#"<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>"#;
    let package = format!(
        r#"<Relationship Id="rId1" Type="{REL}/package" Target="../embeddings/Microsoft_Excel_Worksheet1.xlsx"/>"#
    );
    let embedded = [
        ("word/charts/chart1.xml", chart_xml(data)),
        ("word/charts/_rels/chart1.xml.rels", rels(&package)),
        (
            "word/embeddings/Microsoft_Excel_Worksheet1.xlsx",
            "PK".to_string(),
        ),
    ];
    let with = doc(&chart_para("rId7"), CHART_REL, &embedded);
    let [chart] = with.charts() else {
        panic!("one chart, got {:?}", with.charts())
    };
    assert_eq!(chart.chart_type, "pie");
    assert_eq!(chart.part_path.as_deref(), Some("word/charts/chart1.xml"));
    assert_eq!(
        chart.embedded_xlsx_path.as_deref(),
        Some("word/embeddings/Microsoft_Excel_Worksheet1.xlsx")
    );

    // no <c:externalData>, or one whose relationship is missing or links to a file outside
    let linked = rels(&format!(
        r#"<Relationship Id="rId1" Type="{REL}/oleObject" Target="file:///C:/data/book.xlsx" TargetMode="External"/>"#
    ));
    let without: [Vec<(&str, String)>; 3] = [
        vec![("word/charts/chart1.xml", chart_xml(""))],
        vec![("word/charts/chart1.xml", chart_xml(data))],
        vec![
            ("word/charts/chart1.xml", chart_xml(data)),
            ("word/charts/_rels/chart1.xml.rels", linked),
        ],
    ];
    for parts in without {
        let doc = doc(&chart_para("rId7"), CHART_REL, &parts);
        let chart = &doc.charts()[0];
        assert_eq!(chart.part_path.as_deref(), Some("word/charts/chart1.xml"));
        assert_eq!(chart.embedded_xlsx_path, None);
    }

    // a drawing whose relationship does not resolve has no part to name
    let dangling = doc(&chart_para("rId9"), CHART_REL, &[]);
    assert_eq!(dangling.charts()[0].part_path, None);
    assert_eq!(dangling.charts()[0].embedded_xlsx_path, None);
}
