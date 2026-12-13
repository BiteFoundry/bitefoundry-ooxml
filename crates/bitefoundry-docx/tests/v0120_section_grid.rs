use bitefoundry_docx::{BodyBlock, DocxDocument, FloatingWrap, WrapSide};
use bitefoundry_opc::{OpcConfig, OpcPackage};

fn document(body: &str, compat: &str, numbering: &str) -> DocxDocument {
    let w = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
    let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let ns = "http://schemas.openxmlformats.org/package/2006/relationships";
    let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>
        <Default Extension="png" ContentType="image/png"/>
        <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#;
    let root = format!(
        r#"<Relationships xmlns="{ns}"><Relationship Id="doc" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(
        r#"<Relationships xmlns="{ns}">
        <Relationship Id="s" Type="{rel}/settings" Target="settings.xml"/>
        <Relationship Id="n" Type="{rel}/numbering" Target="numbering.xml"/>
        <Relationship Id="i" Type="{rel}/image" Target="media/image.png"/></Relationships>"#
    );
    let main = format!(
        r#"<w:document {w} xmlns:r="{rel}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body>{body}</w:body></w:document>"#
    );
    let settings = format!("<w:settings {w}><w:compat>{compat}</w:compat></w:settings>");
    let numbering = format!("<w:numbering {w}>{numbering}</w:numbering>");
    let pkg = OpcPackage::create(&[
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        ("word/document.xml", main.as_bytes()),
        ("word/settings.xml", settings.as_bytes()),
        ("word/numbering.xml", numbering.as_bytes()),
        ("word/media/image.png", b"png"),
    ])
    .unwrap();
    DocxDocument::from_bytes(pkg.source_bytes().to_vec(), OpcConfig::default()).unwrap()
}

#[test]
fn grid_is_local_to_each_section_and_compat_applies_to_all() {
    let doc = document(
        r#"<w:p><w:pPr><w:sectPr><w:docGrid w:type="lines" w:linePitch="360"/></w:sectPr></w:pPr></w:p>
        <w:p><w:pPr><w:sectPr><w:docGrid w:type="linesAndChars" w:linePitch="240"/></w:sectPr></w:pPr></w:p>
        <w:sectPr><w:docGrid w:linePitch="300"/></w:sectPr>"#,
        "<w:splitPgBreakAndParaMark/><w:noColumnBalance/><w:adjustLineHeightInTable/>",
        "",
    );
    assert!(doc.no_column_balance());
    assert_eq!(doc.sections().len(), 3);
    for (section, (kind, pitch)) in doc.sections().iter().zip([
        (Some("lines"), 360),
        (Some("linesAndChars"), 240),
        (None, 300),
    ]) {
        let grid = section.doc_grid.as_ref().unwrap();
        assert_eq!(
            (grid.grid_type.as_deref(), grid.line_pitch),
            (kind, Some(pitch))
        );
        assert!(section.split_pg_break_and_para_mark);
        assert!(section.adjust_line_height_in_table);
    }
}

#[test]
fn implicit_section_respects_independent_compat_switches() {
    for (flags, expected) in [
        ("", (false, false)),
        (
            r#"<w:splitPgBreakAndParaMark w:val="0"/><w:adjustLineHeightInTable/>"#,
            (false, true),
        ),
        (
            r#"<w:splitPgBreakAndParaMark/><w:adjustLineHeightInTable w:val="false"/>"#,
            (true, false),
        ),
    ] {
        let doc = document("<w:p/>", flags, "");
        let s = doc.page_setup();
        assert!(s.doc_grid.is_none());
        assert_eq!(
            (
                s.split_pg_break_and_para_mark,
                s.adjust_line_height_in_table
            ),
            expected
        );
    }
}

#[test]
fn list_marker_uses_instance_level_indents_when_overridden() {
    let doc = document(
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:p>
        <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr></w:p>"#,
        "",
        r#"<w:abstractNum w:abstractNumId="7"><w:lvl w:ilvl="0">
        <w:pPr><w:ind w:left="720" w:hanging="360"/>
        <w:pPrChange w:id="1" w:author="A"><w:pPr><w:ind w:left="240"/></w:pPr></w:pPrChange>
        </w:pPr></w:lvl></w:abstractNum>
        <w:num w:numId="1"><w:abstractNumId w:val="7"/></w:num>
        <w:num w:numId="2"><w:abstractNumId w:val="7"/><w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0">
        <w:pPr><w:ind w:left="0" w:firstLine="120"/></w:pPr></w:lvl></w:lvlOverride></w:num>"#,
    );
    let indents = |i| {
        let BodyBlock::Paragraph(p) = &doc.blocks()[i] else {
            panic!()
        };
        let m = p.list.as_ref().unwrap();
        (m.left_twips, m.hanging_twips, m.first_line_twips)
    };
    assert_eq!(indents(0), (Some(720), Some(360), None));
    assert_eq!(indents(1), (Some(0), None, Some(120)));
}

#[test]
fn image_wraps_keep_the_requested_side() {
    let doc = document(
        r#"<w:p><w:r>
        <w:drawing><wp:anchor><wp:wrapTight wrapText="left"/><a:graphic><a:graphicData><a:blip r:embed="i"/></a:graphicData></a:graphic></wp:anchor></w:drawing>
        <w:drawing><wp:anchor><wp:wrapThrough wrapText="right"/><a:graphic><a:graphicData><a:blip r:embed="i"/></a:graphicData></a:graphic></wp:anchor></w:drawing>
        </w:r></w:p>"#,
        "",
        "",
    );
    let anchors = doc.floating_anchors();
    assert_eq!(
        anchors[0].wrap,
        FloatingWrap::Tight {
            side: WrapSide::Left
        }
    );
    assert_eq!(
        anchors[1].wrap,
        FloatingWrap::Through {
            side: WrapSide::Right
        }
    );
}
