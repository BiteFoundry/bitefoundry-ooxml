//! v0.8.0 text columns (<w:cols>), column breaks and column balancing, floating drawings
//! (<wp:anchor>) and text boxes written as DrawingML, as VML or as a pair of both.

use bitefoundry_docx::{
    BodyBlock, ColumnSpec, DocEdit, DocxDocument, DocxError, EditOptions, FloatingWrap,
    InlineSegment, ProtectionKind, SectionColumns, TextboxBranch, WrapSide,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const DOC: &str = "word/document.xml";
const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";

/// A package whose body is body; settings, when given, is the inside of its <w:settings>.
fn package(body: &str, settings: Option<&str>) -> Vec<u8> {
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="{CT}.settings+xml"/></Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/settings" Target="settings.xml"/><Relationship Id="rId5" Type="{REL}/image" Target="media/image1.png"/></Relationships>"#
    );
    let main = format!("{HEAD}<w:document {NS}><w:body>{body}</w:body></w:document>");
    let settings = format!(
        r#"{HEAD}<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{}</w:settings>"#,
        settings.unwrap_or_default()
    );
    let parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        (DOC, main.as_bytes()),
        ("word/settings.xml", settings.as_bytes()),
        ("word/media/image1.png", b"png"),
    ];
    let package = OpcPackage::create(&parts).unwrap();
    package
        .save_patched_to_bytes(&PackagePatch::default())
        .unwrap()
}

fn open(bytes: Vec<u8>) -> DocxDocument {
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn doc(body: &str) -> DocxDocument {
    open(package(body, None))
}

fn try_apply(doc: &DocxDocument, edit: DocEdit) -> Result<Vec<u8>, DocxError> {
    Ok(doc.apply_edits_bytes(&[edit], &EditOptions::default())?.0)
}

fn main_xml(bytes: &[u8]) -> String {
    let package = OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()).unwrap();
    String::from_utf8(package.read_part(DOC).unwrap()).unwrap()
}

fn para(text: &str) -> String {
    format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
}

fn body_text(doc: &DocxDocument) -> Vec<String> {
    let text = |b: &BodyBlock| match b {
        BodyBlock::Paragraph(p) => Some(p.text.clone()),
        BodyBlock::Table(_) => None,
    };
    doc.blocks().iter().filter_map(text).collect()
}

fn set_columns(section_index: Option<usize>, columns: SectionColumns) -> DocEdit {
    DocEdit::SetSectionColumns {
        section_index,
        columns,
    }
}

fn set_text(target: &str, paragraphs: &[&str]) -> DocEdit {
    DocEdit::SetTextboxText {
        target: target.to_string(),
        paragraphs: paragraphs.iter().map(|p| p.to_string()).collect(),
    }
}

// ---- columns ----

const PAGE: &str = r#"<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>"#;

#[test]
fn equal_and_unequal_columns_are_read_per_section() {
    let body = format!(
        r#"<w:p><w:pPr><w:sectPr>{PAGE}<w:cols w:num="2" w:space="708"/></w:sectPr></w:pPr></w:p><w:p><w:pPr><w:sectPr>{PAGE}<w:cols w:num="3" w:sep="1" w:space="360"/></w:sectPr></w:pPr></w:p>{}<w:sectPr>{PAGE}<w:cols w:num="2" w:equalWidth="0"><w:col w:w="3000" w:space="500"/><w:col w:w="5000"/></w:cols><w:docGrid w:linePitch="360"/></w:sectPr>"#,
        para("last")
    );
    let doc = doc(&body);
    let s = doc.sections();
    assert_eq!(s.len(), 3);

    let two = &s[0].columns;
    assert_eq!(
        (two.num, two.equal_width, two.space_twips, two.sep),
        (2, true, 708, false)
    );
    assert!(two.cols.is_empty());
    assert_eq!(
        two.effective_column_widths_twips(9000),
        [(4146, 708), (4146, 0)]
    );

    let three = &s[1].columns;
    assert_eq!(
        (three.num, three.equal_width, three.space_twips, three.sep),
        (3, true, 360, true)
    );
    assert_eq!(
        three.effective_column_widths_twips(9000),
        [(2760, 360), (2760, 360), (2760, 0)]
    );

    let uneven = &s[2].columns;
    assert_eq!(
        (uneven.num, uneven.equal_width, uneven.sep),
        (2, false, false)
    );
    let (wide, narrow) = (
        ColumnSpec {
            width_twips: 5000,
            space_twips: 0,
        },
        ColumnSpec {
            width_twips: 3000,
            space_twips: 500,
        },
    );
    assert_eq!(uneven.cols, [narrow, wide]);
    assert_eq!(
        uneven.effective_column_widths_twips(9000),
        [(3000, 500), (5000, 0)]
    );
    // explicit widths never run past the content width
    assert_eq!(
        uneven.effective_column_widths_twips(4000),
        [(3000, 500), (500, 0)]
    );
}

#[test]
fn a_section_without_cols_has_one_column() {
    let doc = doc(&format!("{}<w:sectPr>{PAGE}</w:sectPr>", para("x")));
    let columns = &doc.page_setup().columns;
    assert!(columns.is_default());
    assert_eq!(columns.effective_column_widths_twips(9026), [(9026, 0)]);
    // a gap wider than the page leaves the columns no width rather than overflowing
    let cramped = SectionColumns {
        num: 3,
        space_twips: 9000,
        ..SectionColumns::default()
    };
    assert_eq!(
        cramped.effective_column_widths_twips(1000),
        [(0, 500), (0, 500), (0, 0)]
    );
}

#[test]
fn set_section_columns_splices_cols_in_schema_order() {
    let body = format!(
        r#"<w:p><w:pPr><w:sectPr>{PAGE}<w:cols w:space="720" w:foo="kept"/><w:titlePg/></w:sectPr></w:pPr></w:p>{}<w:sectPr>{PAGE}<w:docGrid w:linePitch="360"/></w:sectPr>"#,
        para("last")
    );
    let doc = doc(&body);
    let uneven = SectionColumns {
        num: 2,
        equal_width: false,
        space_twips: 720,
        sep: true,
        cols: vec![
            ColumnSpec {
                width_twips: 2500,
                space_twips: 400,
            },
            ColumnSpec {
                width_twips: 6000,
                space_twips: 0,
            },
        ],
    };
    // the final section had no <w:cols>: it goes between <w:pgMar> and <w:docGrid>
    let bytes = try_apply(&doc, set_columns(None, uneven.clone())).unwrap();
    let xml = main_xml(&bytes);
    assert!(xml.contains(
        r#"w:gutter="0"/><w:cols w:num="2" w:space="720" w:sep="1" w:equalWidth="0"><w:col w:w="2500" w:space="400"/><w:col w:w="6000" w:space="0"/></w:cols><w:docGrid w:linePitch="360"/></w:sectPr></w:body>"#
    ));
    let after = open(bytes);
    assert_eq!(after.page_setup().columns, uneven);
    assert!(after.sections()[0].columns.is_default());

    // an existing <w:cols> is rewritten where it stands and keeps what the edit does not cover
    let three = SectionColumns {
        num: 3,
        sep: true,
        space_twips: 300,
        ..SectionColumns::default()
    };
    let bytes = try_apply(&after, set_columns(Some(0), three.clone())).unwrap();
    let xml = main_xml(&bytes);
    assert!(xml.contains(
        r#"w:gutter="0"/><w:cols w:space="300" w:foo="kept" w:num="3" w:sep="1"/><w:titlePg/></w:sectPr></w:pPr>"#
    ));
    let after = open(bytes);
    assert_eq!(after.sections()[0].columns, three);
    assert_eq!(after.page_setup().columns, uneven);

    // back to equal columns: the per-column list goes
    let bytes = try_apply(&after, set_columns(None, SectionColumns::default())).unwrap();
    let xml = main_xml(&bytes);
    assert!(xml.contains(r#"<w:cols w:num="1" w:space="720"/><w:docGrid"#));
    assert!(!xml.contains("<w:col "));
}

#[test]
fn set_section_columns_adds_a_missing_sect_pr_and_refuses_bad_input() {
    let doc = doc(&para("only"));
    let two = SectionColumns {
        num: 2,
        ..SectionColumns::default()
    };
    let xml = main_xml(&try_apply(&doc, set_columns(None, two.clone())).unwrap());
    assert!(xml.ends_with(
        r#"<w:sectPr><w:cols w:num="2" w:space="720"/></w:sectPr></w:body></w:document>"#
    ));

    let bad = [
        SectionColumns {
            num: 0,
            ..two.clone()
        },
        SectionColumns {
            num: 13,
            ..two.clone()
        },
        SectionColumns {
            equal_width: false,
            ..two.clone()
        },
        SectionColumns {
            equal_width: false,
            cols: vec![
                ColumnSpec {
                    width_twips: 0,
                    space_twips: 0
                };
                2
            ],
            ..two.clone()
        },
    ];
    for columns in bad {
        let refused = try_apply(&doc, set_columns(None, columns));
        assert!(matches!(refused, Err(DocxError::InvalidEdit(_))));
    }
    let missing = try_apply(&doc, set_columns(Some(4), two));
    assert!(matches!(missing, Err(DocxError::InvalidEdit(_))));
}

#[test]
fn columns_count_as_formatting_under_a_formatting_restriction() {
    let settings = r#"<w:documentProtection w:formatting="1" w:enforcement="1"/>"#;
    let doc = open(package(&para("x"), Some(settings)));
    let two = SectionColumns {
        num: 2,
        ..SectionColumns::default()
    };
    let refused = try_apply(&doc, set_columns(None, two.clone()));
    assert!(matches!(
        refused,
        Err(DocxError::ProtectedDocument {
            kind: ProtectionKind::None,
            ..
        })
    ));
    let forced = EditOptions {
        force_unprotect: true,
        ..EditOptions::default()
    };
    assert!(doc
        .apply_edits_bytes(&[set_columns(None, two)], &forced)
        .is_ok());
}

#[test]
fn column_breaks_are_offsets_beside_unchanged_paragraph_data() {
    let body = format!(
        r#"{}<w:p><w:r><w:t>ab</w:t><w:br w:type="column"/><w:t>cd</w:t><w:br/><w:t>é</w:t></w:r><w:r><w:br w:type="column"/></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:br w:type="column"/><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
        para("plain")
    );
    let doc = doc(&body);
    let BodyBlock::Paragraph(p) = &doc.blocks()[1] else {
        panic!("paragraph expected");
    };
    assert_eq!(p.text, "ab\ncd\né\n");
    let breaks = p
        .segments
        .iter()
        .filter(|s| **s == InlineSegment::LineBreak);
    assert_eq!((p.segments.len(), breaks.count()), (6, 3));

    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    assert_eq!(
        doc.column_breaks(),
        [
            ("/body/p[2]".to_string(), 2),
            ("/body/p[2]".to_string(), 7),
            (cell.to_string(), 0)
        ]
    );
    assert_eq!(doc.paragraph_column_breaks("/body/p[2]"), [2, 7]);
    assert_eq!(doc.column_break_offsets(cell), [0]);
    assert!(doc.paragraph_column_breaks("/body/p[1]").is_empty());
}

#[test]
fn no_column_balance_is_read_from_settings_compat() {
    let read = |settings: Option<&str>| open(package(&para("x"), settings)).no_column_balance();
    assert!(read(Some("<w:compat><w:noColumnBalance/></w:compat>")));
    assert!(read(Some(
        r#"<w:compat><w:noColumnBalance w:val="1"/></w:compat>"#
    )));
    assert!(!read(Some(
        r#"<w:compat><w:noColumnBalance w:val="0"/></w:compat>"#
    )));
    assert!(!read(Some(
        "<w:compat><w:balanceSingleByteDoubleByteWidth/></w:compat>"
    )));
    // only as a compatibility setting
    assert!(!read(Some("<w:noColumnBalance/>")));
    assert!(!read(None));
}

// ---- floating drawings ----

/// A floating picture drawing with the given anchor attributes, positions and wrap element.
fn anchor(attrs: &str, pos_h: &str, pos_v: &str, wrap: &str) -> String {
    format!(
        r#"<w:r><w:drawing><wp:anchor {attrs}><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column">{pos_h}</wp:positionH><wp:positionV relativeFrom="paragraph">{pos_v}</wp:positionV><wp:extent cx="914400" cy="457200"/>{wrap}<wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId5"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#
    )
}

const TIGHT: &str = r#"<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="21600" y="0"/></wp:wrapPolygon></wp:wrapTight>"#;

#[test]
fn floating_anchors_report_position_size_and_wrap() {
    let offset = |emu: i64| format!("<wp:posOffset>{emu}</wp:posOffset>");
    let behind = anchor(
        r#"distT="0" distB="12700" distL="114300" distR="114935" simplePos="0" relativeHeight="2" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1""#,
        &offset(-360000),
        &offset(72000),
        "<wp:wrapNone/>",
    );
    let aligned = anchor(
        r#"behindDoc="0""#,
        "<wp:align>center</wp:align>",
        "<wp:align>top</wp:align>",
        "<wp:wrapTopAndBottom/>",
    );
    let square = |side: &str| {
        let wrap = format!(r#"<wp:wrapSquare wrapText="{side}"/>"#);
        anchor(r#"behindDoc="0""#, &offset(1), &offset(2), &wrap)
    };
    let tight = anchor(r#"behindDoc="0""#, &offset(1), &offset(2), TIGHT);
    let through = anchor(
        r#"behindDoc="0""#,
        &offset(1),
        &offset(2),
        &TIGHT
            .replace("wrapTight", "wrapThrough")
            .replace("bothSides", "largest"),
    );
    let body = format!(
        "{}<w:p><w:r><w:t>beside</w:t></w:r>{behind}{aligned}</w:p><w:tbl><w:tr><w:tc><w:p>{}{}{}{}{tight}{through}</w:p></w:tc></w:tr></w:tbl>",
        para("first"),
        square("left"),
        square("right"),
        square("bothSides"),
        square("largest"),
    );
    let doc = doc(&body);
    let anchors = doc.floating_anchors();
    assert_eq!(anchors.len(), 8);

    let a = &anchors[0];
    assert_eq!(
        (a.target.as_str(), a.anchor_path.as_str()),
        ("/body/p[2]/anchor[1]", "/body/p[2]")
    );
    assert!(a.behind_doc);
    assert_eq!(
        (a.relative_h.as_str(), a.pos_h_emu, a.align_h.as_deref()),
        ("column", -360000, None)
    );
    assert_eq!(
        (a.relative_v.as_str(), a.pos_v_emu, a.align_v.as_deref()),
        ("paragraph", 72000, None)
    );
    assert_eq!((a.width_emu, a.height_emu), (914400, 457200));
    assert_eq!(
        (a.dist_t_emu, a.dist_b_emu, a.dist_l_emu, a.dist_r_emu),
        (0, 12700, 114300, 114935)
    );
    assert_eq!(a.wrap, FloatingWrap::None);
    assert_eq!(a.image_rel_id.as_deref(), Some("rId5"));
    assert_eq!(a.image_part_path.as_deref(), Some("word/media/image1.png"));
    assert_eq!((a.drawing_index, a.textbox_target.as_deref()), (0, None));

    let b = &anchors[1];
    assert_eq!(
        (b.target.as_str(), b.drawing_index, b.behind_doc),
        ("/body/p[2]/anchor[2]", 1, false)
    );
    assert_eq!(
        (b.align_h.as_deref(), b.align_v.as_deref()),
        (Some("center"), Some("top"))
    );
    assert_eq!(b.wrap, FloatingWrap::TopAndBottom);

    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    let sides = [
        WrapSide::Left,
        WrapSide::Right,
        WrapSide::BothSides,
        WrapSide::Largest,
    ];
    for (i, side) in sides.into_iter().enumerate() {
        let a = &anchors[2 + i];
        assert_eq!(a.target, format!("{cell}/anchor[{}]", i + 1));
        assert_eq!(a.wrap, FloatingWrap::Square { side });
    }
    assert_eq!(
        anchors[6].wrap,
        FloatingWrap::Tight {
            side: WrapSide::BothSides
        }
    );
    assert_eq!(
        anchors[7].wrap,
        FloatingWrap::Through {
            side: WrapSide::Largest
        }
    );
    // the body reader still sees these drawings as the pictures they are, and no extra text
    assert_eq!(body_text(&doc), ["first", "beside"]);

    // an edit elsewhere leaves the tight wrap, polygon and all, as written
    let two = SectionColumns {
        num: 2,
        ..SectionColumns::default()
    };
    let bytes = try_apply(&doc, set_columns(None, two)).unwrap();
    assert!(main_xml(&bytes).contains(&tight));
    assert!(main_xml(&bytes).contains(&through));
    assert_eq!(open(bytes).floating_anchors(), anchors);
}

// ---- text boxes ----

const BOX_PPR: &str = r#"<w:pPr><w:jc w:val="center"/></w:pPr>"#;
const BOX_RPR: &str = r#"<w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>"#;
const VML_RPR: &str = r#"<w:rPr><w:i/></w:rPr>"#;

/// <w:txbxContent> with one paragraph per text, the first run of each carrying rpr.
fn content(rpr: &str, texts: &[&str]) -> String {
    let paras: String = texts
        .iter()
        .map(|t| format!("<w:p>{BOX_PPR}<w:r>{rpr}<w:t>{t}</w:t></w:r></w:p>"))
        .collect();
    format!("<w:txbxContent>{paras}</w:txbxContent>")
}

fn dml_box(content: &str) -> String {
    format!(
        r#"<w:drawing><wp:anchor distT="45720" distB="45720" distL="114300" distR="114300" behindDoc="0"><wp:positionH relativeFrom="margin"><wp:posOffset>100</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>200</wp:posOffset></wp:positionV><wp:extent cx="2360930" cy="1404620"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="7" name="Text Box 2"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="ffff00"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></wps:spPr><wps:txbx>{content}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>"#
    )
}

fn vml_box(content: &str) -> String {
    format!(
        r##"<w:pict><v:shape id="Text Box 2" type="#_x0000_t202" style="position:absolute;width:185.9pt" fillcolor="#0f0" strokecolor="black [3213]"><v:textbox style="mso-fit-shape-to-text:t">{content}</v:textbox></v:shape></w:pict>"##
    )
}

fn paired(choice: &str, fallback: &str) -> String {
    format!(
        r#"<mc:AlternateContent><mc:Choice Requires="wps">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>"#,
        dml_box(choice),
        vml_box(fallback)
    )
}

/// The pieces of xml outside every <w:txbxContent>.
fn outside_boxes(xml: &str) -> Vec<&str> {
    let mut out = Vec::new();
    let mut rest = xml;
    while let Some(open) = rest.find("<w:txbxContent>") {
        out.push(&rest[..open]);
        let close = rest.find("</w:txbxContent>").unwrap();
        rest = &rest[close..];
        rest = &rest["</w:txbxContent>".len()..];
    }
    out.push(rest);
    out
}

#[test]
fn a_paired_text_box_is_one_item_and_both_branches_are_rewritten() {
    let body = format!(
        "{}<w:p><w:r><w:t>host</w:t></w:r><w:r>{}</w:r></w:p>{}",
        para("before"),
        paired(
            &content(BOX_RPR, &["Choice one", "two &amp; 2"]),
            &content(VML_RPR, &["Fallback one", "two &amp; 2"])
        ),
        para("after")
    );
    let doc = doc(&body);
    let boxes = doc.textboxes();
    assert_eq!(boxes.len(), 1);
    let b = &boxes[0];
    assert_eq!(
        (b.target.as_str(), b.anchor_path.as_str()),
        ("/body/p[2]/txbx[1]", "/body/p[2]")
    );
    assert!(b.has_choice && b.has_fallback);
    assert_eq!(b.active_branch, TextboxBranch::Choice);
    assert_eq!(b.paragraphs, ["Choice one", "two & 2"]);
    assert_eq!(
        (b.fill_color.as_deref(), b.border_color.as_deref()),
        (Some("FFFF00"), Some("0000FF"))
    );
    // neither branch leaks into the body text
    assert_eq!(body_text(&doc), ["before", "host", "after"]);

    let anchors = doc.floating_anchors();
    assert_eq!(anchors.len(), 1);
    let a = &anchors[0];
    assert_eq!(a.textbox_target.as_deref(), Some("/body/p[2]/txbx[1]"));
    assert_eq!(
        (
            a.relative_h.as_str(),
            a.pos_h_emu,
            a.relative_v.as_str(),
            a.pos_v_emu
        ),
        ("margin", 100, "page", 200)
    );
    assert_eq!(
        a.wrap,
        FloatingWrap::Square {
            side: WrapSide::BothSides
        }
    );
    assert_eq!(a.image_rel_id, None);

    let before = main_xml(doc.source_bytes());
    let bytes = try_apply(&doc, set_text(&b.target, &["New <1>", "line\nbreak", ""])).unwrap();
    let after = main_xml(&bytes);
    // the anchor, the shape and the rest of the body are the bytes they were
    assert_eq!(outside_boxes(&before), outside_boxes(&after));
    assert_eq!(outside_boxes(&after).len(), 3);
    let new = |rpr: &str| {
        format!(
            r#"<w:txbxContent><w:p>{BOX_PPR}<w:r>{rpr}<w:t xml:space="preserve">New &lt;1&gt;</w:t></w:r></w:p><w:p>{BOX_PPR}<w:r>{rpr}<w:t xml:space="preserve">line</w:t><w:br/><w:t xml:space="preserve">break</w:t></w:r></w:p><w:p>{BOX_PPR}<w:r>{rpr}<w:t xml:space="preserve"></w:t></w:r></w:p></w:txbxContent>"#
        )
    };
    assert!(after.contains(&format!("<wps:txbx>{}</wps:txbx>", new(BOX_RPR))));
    assert!(after.contains(&format!("{}</v:textbox>", new(VML_RPR))));
    assert!(!after.contains("Choice one") && !after.contains("Fallback one"));

    let edited = open(bytes);
    assert_eq!(edited.textboxes().len(), 1);
    assert_eq!(
        edited.textboxes()[0].paragraphs,
        ["New <1>", "line\nbreak", ""]
    );
    assert_eq!(edited.floating_anchors(), anchors);
    assert_eq!(body_text(&edited), ["before", "host", "after"]);
}

#[test]
fn choice_only_and_vml_only_text_boxes_read_and_edit() {
    let choice_only = format!(
        r#"<mc:AlternateContent><mc:Choice Requires="wps">{}</mc:Choice></mc:AlternateContent>"#,
        dml_box(&content(BOX_RPR, &["in a choice"]))
    );
    let bare = dml_box("<w:txbxContent/>");
    let vml = vml_box(&content(VML_RPR, &["old", "vml"]));
    let body = format!(
        "<w:p><w:r>{choice_only}</w:r><w:r>{bare}</w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r>{vml}</w:r></w:p></w:tc></w:tr></w:tbl>"
    );
    let doc = doc(&body);
    let boxes = doc.textboxes();
    let cell = "/body/tbl[1]/tr[1]/tc[1]/p[1]/txbx[1]";
    let targets: Vec<&str> = boxes.iter().map(|b| b.target.as_str()).collect();
    assert_eq!(targets, ["/body/p[1]/txbx[1]", "/body/p[1]/txbx[2]", cell]);

    assert_eq!((boxes[0].has_choice, boxes[0].has_fallback), (true, false));
    assert_eq!(boxes[0].paragraphs, ["in a choice"]);
    assert_eq!((boxes[1].has_choice, boxes[1].has_fallback), (true, false));
    assert!(boxes[1].paragraphs.is_empty());
    assert_eq!((boxes[2].has_choice, boxes[2].has_fallback), (false, true));
    assert_eq!(boxes[2].active_branch, TextboxBranch::Fallback);
    assert_eq!(boxes[2].paragraphs, ["old", "vml"]);
    assert_eq!(
        (
            boxes[2].fill_color.as_deref(),
            boxes[2].border_color.as_deref()
        ),
        (Some("00FF00"), Some("000000"))
    );

    // the drawing in the choice is not one the body reader counts; the bare one is its first
    let anchors = doc.floating_anchors();
    let links: Vec<_> = anchors
        .iter()
        .map(|a| (a.drawing_index, a.textbox_target.as_deref()))
        .collect();
    assert_eq!(
        links,
        [
            (0, Some("/body/p[1]/txbx[1]")),
            (0, Some("/body/p[1]/txbx[2]"))
        ]
    );

    let edits = [
        set_text("/body/p[1]/txbx[1]", &["one"]),
        set_text("/body/p[1]/txbx[2]", &["filled"]),
        set_text(cell, &[]),
    ];
    let (bytes, outcome) = doc
        .apply_edits_bytes(&edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, 3);
    let xml = main_xml(&bytes);
    assert!(xml.contains(&format!(
        r#"<wps:txbx><w:txbxContent><w:p>{BOX_PPR}<w:r>{BOX_RPR}<w:t xml:space="preserve">one</w:t></w:r></w:p></w:txbxContent></wps:txbx>"#
    )));
    assert!(xml.contains(
        r#"<wps:txbx><w:txbxContent><w:p><w:r><w:t xml:space="preserve">filled</w:t></w:r></w:p></w:txbxContent></wps:txbx>"#
    ));
    assert!(xml.contains(&format!(
        r#"<v:textbox style="mso-fit-shape-to-text:t"><w:txbxContent><w:p>{BOX_PPR}<w:r>{VML_RPR}<w:t xml:space="preserve"></w:t></w:r></w:p></w:txbxContent></v:textbox>"#
    )));
    let edited = open(bytes);
    let texts: Vec<_> = edited
        .textboxes()
        .iter()
        .map(|b| b.paragraphs.clone())
        .collect();
    assert_eq!(texts, [vec!["one"], vec!["filled"], vec![""]]);
}

#[test]
fn a_fallback_the_choice_does_not_show_is_not_a_text_box() {
    // the choice is a picture; only an old Word would show the fallback's text box
    let picture = anchor(r#"behindDoc="0""#, "", "", "<wp:wrapNone/>");
    let picture = picture
        .trim_start_matches("<w:r>")
        .trim_end_matches("</w:r>");
    let body = format!(
        r#"<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps">{picture}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent></w:r></w:p>"#,
        vml_box(&content("", &["ghost"]))
    );
    let doc = doc(&body);
    assert!(doc.textboxes().is_empty());
    assert_eq!(doc.floating_anchors().len(), 1);
}

#[test]
fn set_textbox_text_refuses_unknown_targets_bad_text_and_protection() {
    let body = format!("<w:p><w:r>{}</w:r></w:p>", vml_box(&content("", &["text"])));
    let doc = doc(&body);
    let missing = try_apply(&doc, set_text("/body/p[1]/txbx[2]", &["x"]));
    assert!(matches!(missing, Err(DocxError::TargetNotFound(_))));
    let illegal = try_apply(&doc, set_text("/body/p[1]/txbx[1]", &["ok", "\u{1}"]));
    assert!(matches!(illegal, Err(DocxError::InvalidEdit(_))));

    let settings = r#"<w:documentProtection w:edit="readOnly" w:enforcement="1"/>"#;
    let locked = open(package(&body, Some(settings)));
    let refused = try_apply(&locked, set_text("/body/p[1]/txbx[1]", &["x"]));
    assert!(matches!(
        refused,
        Err(DocxError::ProtectedDocument {
            kind: ProtectionKind::ReadOnly,
            ..
        })
    ));
}
