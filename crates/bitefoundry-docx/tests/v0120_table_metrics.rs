use bitefoundry_docx::{
    BodyBlock, CellMargins, DocxDocument, ParagraphAlign, RowHeightRule, TableCellResolvedStyle,
    TableData, TableWidth,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const STYLES: &str = r#"
<w:style w:type="table" w:styleId="Base">
  <w:pPr><w:jc w:val="center"/><w:spacing w:before="40" w:after="80" w:line="400" w:lineRule="exact" w:afterLines="50"/>
    <w:contextualSpacing/><w:snapToGrid/><w:ind w:left="90" w:hanging="45"/></w:pPr>
  <w:tblPr><w:tblCellMar><w:left w:w="108"/><w:right w:w="120"/><w:top w:w="10"/><w:bottom w:w="20"/></w:tblCellMar></w:tblPr>
</w:style>
<w:style w:type="table" w:styleId="S">
  <w:basedOn w:val="Base"/>
  <w:tblStylePr w:type="firstRow">
    <w:pPr><w:spacing w:after="0" w:beforeLines="25" w:line="360"/><w:contextualSpacing w:val="0"/>
      <w:ind w:end="33" w:firstLine="0"/><w:jc w:val="end"/></w:pPr>
    <w:tblPr><w:tblCellMar><w:start w:w="70"/><w:top w:w="0"/></w:tblCellMar></w:tblPr>
    <w:tcPr><w:shd w:fill="AA0000"/></w:tcPr>
  </w:tblStylePr>
  <w:tblStylePr w:type="band1Horz">
    <w:pPr><w:spacing w:lineRule="auto"/></w:pPr>
    <w:tcPr><w:shd w:fill="00BB00"/><w:tcMar><w:end w:w="0"/></w:tcMar></w:tcPr>
  </w:tblStylePr>
  <w:tblStylePr w:type="lastRow"><w:tcPr><w:shd w:fill="0000CC"/></w:tcPr></w:tblStylePr>
</w:style>"#;

fn document(body: &str, header: &str, footer: &str) -> DocxDocument {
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
        <Relationship Id="h" Type="{rel}/header" Target="header1.xml"/>
        <Relationship Id="f" Type="{rel}/footer" Target="footer1.xml"/></Relationships>"#
    );
    let main = format!(
        r#"<w:document {w} xmlns:r="{rel}"><w:body>{body}<w:sectPr>
        <w:headerReference w:type="default" r:id="h"/><w:footerReference w:type="default" r:id="f"/>
        </w:sectPr></w:body></w:document>"#
    );
    let styles = format!("<w:styles {w}>{STYLES}</w:styles>");
    let header = format!("<w:hdr {w}>{header}</w:hdr>");
    let footer = format!("<w:ftr {w}>{footer}</w:ftr>");
    let pkg = OpcPackage::create(&[
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        ("word/document.xml", main.as_bytes()),
        ("word/styles.xml", styles.as_bytes()),
        ("word/header1.xml", header.as_bytes()),
        ("word/footer1.xml", footer.as_bytes()),
    ])
    .unwrap();
    DocxDocument::from_bytes(pkg.source_bytes().to_vec(), OpcConfig::default()).unwrap()
}

fn table(blocks: &[BodyBlock]) -> &TableData {
    let BodyBlock::Table(t) = &blocks[0] else {
        panic!("expected table")
    };
    t
}

fn style(t: &TableData, row: usize) -> &TableCellResolvedStyle {
    t.rows[row].cells[0].resolved_style.as_deref().unwrap()
}

#[test]
fn each_story_owns_its_grid_and_nested_tables() {
    let story = |height: u32, look: &str| {
        format!(
            r#"
        <w:tbl><w:tblPr><w:tblStyle w:val="S"/><w:tblLook w:val="{look}"/>
          <w:shd w:fill="123456"/><w:tblCellMar><w:bottom w:w="{height}"/></w:tblCellMar></w:tblPr>
        <w:tr><w:trPr><w:trHeight w:val="{height}" w:hRule="exact"/></w:trPr>
        <w:tc><w:tcPr><w:tcW w:type="dxa" w:w="{height}"/><w:tcMar><w:left w:w="0"/></w:tcMar></w:tcPr>
          <w:tbl><w:tblPr><w:tblStyle w:val="S"/></w:tblPr><w:tr><w:tc>
            <w:tcPr><w:tcW w:type="pct" w:w="2500"/><w:cnfStyle w:lastRow="1"/></w:tcPr>
            <w:p/></w:tc></w:tr></w:tbl><w:p><w:pPr><w:jc w:val="both"/></w:pPr></w:p>
        </w:tc></w:tr></w:tbl>"#
        )
    };
    let doc = document(
        &story(300, "0020"),
        &story(400, "0000"),
        &story(500, "0040"),
    );
    let section = &doc.sections()[0];
    for (root, hf, height, fill) in [
        ("body", None, 300, "AA0000"),
        ("hdr", Some(&section.header_refs[0]), 400, "00BB00"),
        ("ftr", Some(&section.footer_refs[0]), 500, "0000CC"),
    ] {
        let t = table(hf.map_or(doc.blocks(), |h| &h.blocks));
        let path = format!("/{root}/tbl[1]");
        assert_eq!(t.path, path);
        let format = |key: &str| match hf {
            Some(h) => {
                assert_eq!(h.table_formats.len(), 2);
                h.table_formats[key].clone()
            }
            None => doc.table_format(key).unwrap(),
        };
        let f = format(&path);
        assert_eq!(f.shading.as_deref(), Some("123456"));
        assert_eq!(f.rows.len(), 1);
        let row = &f.rows[0];
        let h = row.height.as_ref().unwrap();
        assert_eq!((h.val_twips, h.rule), (height, RowHeightRule::Exact));
        assert_eq!(row.cells[0].width, Some(TableWidth::Dxa(height)));
        assert_eq!(row.cells[0].margins.as_ref().unwrap().left, Some(0));
        let resolved = style(t, 0);
        assert_eq!(resolved.shading.as_deref(), Some(fill));
        assert_eq!(resolved.align, Some(ParagraphAlign::Justify));
        let m = resolved.cell_margins.as_ref().unwrap();
        assert_eq!((m.left, m.bottom), (Some(0), Some(height)));
        let nested = table(&t.rows[0].cells[0].blocks);
        assert_eq!(nested.path, format!("{path}/tr[1]/tc[1]/tbl[1]"));
        let inner = format(&nested.path);
        assert_eq!(inner.rows[0].cells[0].width, Some(TableWidth::Pct(2500)));
        assert_eq!(style(nested, 0).shading.as_deref(), Some("0000CC"));
        assert_eq!(style(nested, 0).align, Some(ParagraphAlign::Center));
        assert_eq!(
            style(nested, 0).cell_margins.as_ref().unwrap().left,
            Some(108)
        );
    }
}

#[test]
fn multiple_paragraphs_keep_direct_overrides_local() {
    let doc = document(
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="S"/></w:tblPr><w:tr><w:tc>
        <w:p><w:pPr><w:jc w:val="left"/><w:spacing w:line="600"/></w:pPr></w:p>
        <w:p><w:pPr><w:jc w:val="both"/><w:spacing w:line="240"/></w:pPr></w:p>
        </w:tc></w:tr></w:tbl>"#,
        "",
        "",
    );
    let t = table(doc.blocks());
    let shared = style(t, 0);
    assert_eq!(shared.align, Some(ParagraphAlign::Right));
    assert_eq!(shared.spacing.as_ref().unwrap().line, Some(360));
    let [BodyBlock::Paragraph(a), BodyBlock::Paragraph(b)] = t.rows[0].cells[0].blocks.as_slice()
    else {
        panic!("expected two paragraphs")
    };
    assert_eq!(a.align, ParagraphAlign::Left);
    assert_eq!(a.spacing.as_ref().unwrap().line, Some(600));
    assert_eq!(b.align, ParagraphAlign::Justify);
    assert_eq!(b.spacing.as_ref().unwrap().line, Some(240));
}

#[test]
fn cell_metrics_cascade_per_side_and_keep_line_pairs() {
    let doc = document(
        r#"<w:tbl><w:tblPr><w:tblStyle w:val="S"/>
        <w:tblCellMar><w:bottom w:w="0"/></w:tblCellMar></w:tblPr>
        <w:tr><w:tc><w:p/></w:tc></w:tr>
        <w:tr><w:tc><w:p/></w:tc></w:tr>
        <w:tr><w:tc><w:tcPr><w:tcW w:type="auto" w:w="0"/><w:tcMar><w:bottom w:w="12"/></w:tcMar></w:tcPr>
          <w:p><w:pPr><w:spacing w:line="300" w:before="0" w:afterLines="0"/>
          <w:snapToGrid w:val="0"/><w:jc w:val="left"/><w:ind w:left="0"/></w:pPr></w:p>
        </w:tc></w:tr></w:tbl>"#,
        "",
        "",
    );
    let t = table(doc.blocks());
    let first = style(t, 0);
    assert_eq!(
        first.cell_margins,
        Some(CellMargins {
            top: Some(0),
            bottom: Some(0),
            left: Some(70),
            right: Some(120)
        })
    );
    let s = first.spacing.as_ref().unwrap();
    assert_eq!((s.before_twips, s.after_twips), (Some(40), Some(0)));
    assert_eq!((s.line, s.line_rule.as_deref()), (Some(360), Some("auto")));
    assert_eq!(
        (first.before_lines, first.after_lines),
        (Some(25), Some(50))
    );
    assert_eq!(first.contextual_spacing, Some(false));
    assert_eq!(first.align, Some(ParagraphAlign::Right));
    let i = first.indent.as_ref().unwrap();
    assert_eq!((i.left_twips, i.right_twips), (Some(90), Some(33)));
    assert_eq!((i.first_line_twips, i.hanging_twips), (Some(0), None));
    let band = style(t, 1);
    let s = band.spacing.as_ref().unwrap();
    assert_eq!((s.line, s.line_rule.as_deref()), (Some(400), Some("exact")));
    assert_eq!(band.cell_margins.as_ref().unwrap().right, Some(0));
    assert_eq!(band.contextual_spacing, Some(true));
    assert_eq!(band.snap_to_grid, Some(true));
    let direct = style(t, 2);
    assert_eq!(direct.cell_margins.as_ref().unwrap().bottom, Some(12));
    assert_eq!(direct.align, Some(ParagraphAlign::Left));
    assert_eq!(direct.indent.as_ref().unwrap().left_twips, Some(0));
    assert_eq!(direct.snap_to_grid, Some(false));
    assert_eq!(direct.after_lines, Some(0));
    let s = direct.spacing.as_ref().unwrap();
    assert_eq!((s.before_twips, s.after_twips), (Some(0), Some(80)));
    assert_eq!((s.line, s.line_rule.as_deref()), (Some(300), Some("auto")));
    assert_eq!(
        doc.table_format(&t.path).unwrap().rows[2].cells[0].width,
        None
    );
}
