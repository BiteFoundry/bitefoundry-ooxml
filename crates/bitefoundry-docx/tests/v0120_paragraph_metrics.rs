use bitefoundry_docx::{
    BodyBlock, DocEdit, DocxDocument, EditOptions, InlineSegment, ParagraphData, ParagraphMarkStyle,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

fn document(body: &str, styles: &str) -> DocxDocument {
    let w = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
    let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let ns = "http://schemas.openxmlformats.org/package/2006/relationships";
    let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>
        <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#;
    let root = format!(
        r#"<Relationships xmlns="{ns}"><Relationship Id="doc" Type="{rel}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(
        r#"<Relationships xmlns="{ns}">
        <Relationship Id="s" Type="{rel}/styles" Target="styles.xml"/>
        <Relationship Id="t" Type="{rel}/theme" Target="theme.xml"/></Relationships>"#
    );
    let theme = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
        <a:themeElements><a:fontScheme>
        <a:majorFont><a:ea typeface=""/><a:font script="Hang" typeface="Batang"/></a:majorFont>
        <a:minorFont><a:latin typeface="Calibri"/><a:font script="Hang" typeface="Gulim"/></a:minorFont>
        </a:fontScheme></a:themeElements></a:theme>"#;
    let main = format!("<w:document {w}><w:body>{body}</w:body></w:document>");
    let styles = format!("<w:styles {w}>{styles}</w:styles>");
    let pkg = OpcPackage::create(&[
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        ("word/document.xml", main.as_bytes()),
        ("word/styles.xml", styles.as_bytes()),
        ("word/theme.xml", theme.as_bytes()),
    ])
    .unwrap();
    DocxDocument::from_bytes(pkg.source_bytes().to_vec(), OpcConfig::default()).unwrap()
}

fn para(doc: &DocxDocument, index: usize) -> &ParagraphData {
    let BodyBlock::Paragraph(p) = &doc.blocks()[index] else {
        panic!("expected paragraph")
    };
    p
}

#[test]
fn nearest_line_owns_the_rule_through_based_on_and_defaults() {
    let styles = r#"<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:line="480" w:lineRule="atLeast"/></w:pPr></w:pPrDefault></w:docDefaults>
        <w:style w:type="paragraph" w:styleId="Base"><w:pPr><w:spacing w:line="400" w:lineRule="exact" w:after="160"/></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="Child" w:default="1"><w:basedOn w:val="Base"/><w:pPr><w:spacing w:lineRule="auto"/></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="Single"><w:pPr><w:spacing w:line="240"/></w:pPr></w:style>"#;
    let doc = document(
        r#"
        <w:p><w:pPr><w:spacing w:line="360"/></w:pPr></w:p>
        <w:p><w:pPr><w:spacing w:lineRule="auto"/></w:pPr></w:p>
        <w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>
        <w:p><w:pPr><w:spacing w:line="360" w:lineRule="exact"/></w:pPr></w:p>
        <w:p><w:pPr><w:pStyle w:val="Single"/></w:pPr></w:p>"#,
        styles,
    );
    let spacing = |i| para(&doc, i).spacing.as_ref().unwrap();
    for (i, (line, rule)) in [
        (360, "auto"),
        (400, "exact"),
        (400, "exact"),
        (360, "exact"),
        (240, "auto"),
    ]
    .into_iter()
    .enumerate()
    {
        assert_eq!(
            (spacing(i).line, spacing(i).line_rule.as_deref()),
            (Some(line), Some(rule))
        );
    }
    assert_eq!(spacing(0).after_twips, Some(160));
    assert_eq!(spacing(2).after_twips, Some(0));
}

#[test]
fn line_units_and_switches_distinguish_zero_from_inheritance() {
    let doc = document(
        r#"<w:p/><w:p><w:pPr>
        <w:spacing w:beforeLines="0" w:afterLines="0"/>
        <w:contextualSpacing w:val="0"/><w:snapToGrid w:val="false"/>
        </w:pPr></w:p>"#,
        r#"<w:docDefaults><w:pPrDefault><w:pPr>
        <w:spacing w:beforeLines="100"/><w:snapToGrid/></w:pPr></w:pPrDefault></w:docDefaults>
        <w:style w:type="paragraph" w:styleId="Base" w:default="1">
        <w:pPr><w:spacing w:afterLines="50"/><w:contextualSpacing/></w:pPr></w:style>"#,
    );
    let metrics = |p: &ParagraphData| {
        (
            p.before_lines,
            p.after_lines,
            p.contextual_spacing,
            p.snap_to_grid,
        )
    };
    assert_eq!(
        metrics(para(&doc, 0)),
        (Some(100), Some(50), Some(true), Some(true))
    );
    assert_eq!(
        metrics(para(&doc, 1)),
        (Some(0), Some(0), Some(false), Some(false))
    );
}

#[test]
fn paragraph_mark_inherits_independently_of_runs() {
    let doc = document(
        r#"<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="48"/><w:b w:val="0"/><w:i/></w:rPr></w:pPr></w:p>
        <w:p/><w:p><w:pPr><w:rPr><w:sz w:val="16"/></w:rPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#,
        r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:eastAsia="Batang"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults>
        <w:style w:type="paragraph" w:styleId="Base" w:default="1"><w:rPr><w:b/><w:color w:val="aabbcc"/></w:rPr></w:style>"#,
    );
    let p = para(&doc, 0);
    assert!(p.text.is_empty() && p.segments.is_empty());
    assert_eq!(
        p.para_mark_style.as_deref(),
        Some(&ParagraphMarkStyle {
            font: Some("Arial".into()),
            east_asia_font: Some("Batang".into()),
            size_half_pt: Some(48),
            bold: false,
            italic: true,
            color: Some("AABBCC".into()),
        })
    );
    let inherited = para(&doc, 1).para_mark_style.as_ref().unwrap();
    assert!(inherited.bold);
    assert_eq!(inherited.size_half_pt, Some(20));
    assert!(matches!(
        para(&doc, 2).segments[0],
        InlineSegment::Text {
            font_size_half_pt: Some(20),
            ..
        }
    ));
}

#[test]
fn missing_east_asian_hint_uses_hang_only_for_hangul() {
    let doc = document(
        r#"<w:p><w:r><w:t>ABC 한글</w:t></w:r><w:r><w:t>한글</w:t></w:r>
        <w:r><w:t>日本語</w:t></w:r><w:r><w:rPr><w:rFonts w:eastAsiaTheme="majorEastAsia"/></w:rPr><w:t>제목</w:t></w:r></w:p>"#,
        r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:eastAsiaTheme="minorEastAsia"/></w:rPr></w:rPrDefault></w:docDefaults>"#,
    );
    let faces: Vec<_> = para(&doc, 0)
        .segments
        .iter()
        .map(|s| match s {
            InlineSegment::Text {
                font,
                east_asia_font,
                ..
            } => (font.as_deref(), east_asia_font.as_deref()),
            _ => panic!("expected text"),
        })
        .collect();
    assert_eq!(
        faces,
        [
            (Some("Calibri"), Some("Gulim")),
            (Some("Gulim"), None),
            (Some("Calibri"), None),
            (Some("Batang"), None)
        ]
    );
}

#[test]
fn mixed_and_inserted_runs_keep_their_faces_and_revision_after_an_edit() {
    let original = r#"<w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="Batang"/></w:rPr><w:t>한글A</w:t></w:r>
        <w:ins w:id="3" w:author="Kim"><w:r><w:rPr><w:rFonts w:hAnsi="Calibri" w:eastAsia="Gulim"/><w:b/><w:i/><w:sz w:val="32"/></w:rPr><w:t>AB한</w:t></w:r></w:ins></w:p>"#;
    let doc = document(
        &format!("{original}<w:p/>"),
        r#"<w:style w:type="paragraph" w:styleId="Other"><w:name w:val="Other"/></w:style>"#,
    );
    let p = para(&doc, 0);
    assert_eq!(p.text, "한글AAB한");
    assert!(
        matches!(&p.segments[0], InlineSegment::Text {font: Some(f), east_asia_font: Some(e), ..} if f=="Arial" && e=="Batang")
    );
    assert!(matches!(&p.segments[1], InlineSegment::Inserted {
        id, text, font: Some(f), east_asia_font: Some(e), font_size_half_pt: Some(32), bold: true, italic: true, ..
    } if id=="3" && text=="AB한" && f=="Calibri" && e=="Gulim"));
    let edit = DocEdit::SetParagraphStyle {
        path: "/body/p[2]".into(),
        style_id: "Other".into(),
    };
    let (bytes, _) = doc
        .apply_edits_bytes(&[edit], &EditOptions::default())
        .unwrap();
    let reopened = DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap();
    assert_eq!(para(&reopened, 0), p);
    assert_eq!(reopened.revisions()[0].text, "AB한");
    let xml = String::from_utf8(reopened.read_part_bytes(reopened.main_part()).unwrap()).unwrap();
    assert!(xml.contains(original));
}
