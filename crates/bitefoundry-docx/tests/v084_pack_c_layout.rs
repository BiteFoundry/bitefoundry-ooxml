//! v0.8.4 Pack C layout: paragraph flow flags (keepNext, keepLines, widowControl), table width
//! and fixed column widths, and row properties (cantSplit, tblHeader).

use bitefoundry_docx::{
    DocEdit, DocTarget, DocxDocument, DocxError, EditOptions, GetContent, ParagraphData,
    PropChange, ProtectionKind, TableData, TableWidth,
};
use bitefoundry_opc::{OpcConfig, OpcPackage};

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const W: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const T1: &str = "/body/tbl[1]";
const P: &str = "<w:p><w:r><w:t>x</w:t></w:r></w:p>";
/// A table of its own inside a cell: no edit of the outer table may change a byte of it.
const NESTED: &str = r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="500"/></w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="500" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>"#;
const GRID_BEFORE: &str = r#"<w:gridBefore w:val="1"/><w:wBefore w:w="1000" w:type="dxa"/>"#;
const SHD: &str = r#"<w:shd w:val="clear" w:color="auto" w:fill="FF0000"/>"#;

/// A package with this body and, when given, the inside of its styles and settings roots.
fn package(body: &str, styles: Option<&str>, settings: Option<&str>) -> DocxDocument {
    let (mut rels, mut files) = (String::new(), Vec::<(String, String)>::new());
    for (kind, inner) in [("styles", styles), ("settings", settings)] {
        if let Some(inner) = inner {
            rels +=
                &format!(r#"<Relationship Id="{kind}" Type="{REL}/{kind}" Target="{kind}.xml"/>"#);
            let xml = format!("{HEAD}<w:{kind} {W}>{inner}</w:{kind}>");
            files.push((format!("word/{kind}.xml"), xml));
        }
    }
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{CT}.document.main+xml"/></Types>"#
    );
    let root = format!(
        r#"{HEAD}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
    );
    let rels = format!(r#"{HEAD}<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#);
    let main = format!("{HEAD}<w:document {W}><w:body>{body}<w:sectPr/></w:body></w:document>");
    let mut all: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        ("word/document.xml", main.as_bytes()),
    ];
    all.extend(files.iter().map(|(n, x)| (n.as_str(), x.as_bytes())));
    let bytes = OpcPackage::create(&all).unwrap().source_bytes().to_vec();
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn doc(body: &str) -> DocxDocument {
    package(body, None, None)
}

/// The body XML (without the trailing `<w:sectPr/>`) of a document.
fn body(doc: &DocxDocument) -> String {
    let xml = String::from_utf8(doc.read_part_bytes(doc.main_part()).unwrap()).unwrap();
    let from = xml.find("<w:body>").unwrap() + "<w:body>".len();
    xml[from..xml.rfind("<w:sectPr/>").unwrap()].to_string()
}

/// Applies `edits`; returns the new body XML and the reopened document.
fn apply(doc: &DocxDocument, edits: &[DocEdit]) -> (String, DocxDocument) {
    let (bytes, outcome) = doc
        .apply_edits_bytes(edits, &EditOptions::default())
        .unwrap();
    assert_eq!(outcome.applied, edits.len());
    let after = DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap();
    (body(&after), after)
}

fn invalid(doc: &DocxDocument, edit: DocEdit) -> String {
    match doc.apply_edits_bytes(&[edit], &EditOptions::default()) {
        Err(DocxError::InvalidEdit(message)) => message,
        other => panic!("expected InvalidEdit, got {:?}", other.map(|o| o.1)),
    }
}

fn para(doc: &DocxDocument, path: &str) -> ParagraphData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Paragraph(p) => p,
        other => panic!("{path}: {other:?}"),
    }
}

fn table(doc: &DocxDocument, path: &str) -> TableData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Table(t) => t,
        other => panic!("{path}: {other:?}"),
    }
}

/// (keep_next, keep_lines, widow_control) of the paragraph at `path`.
fn flow(doc: &DocxDocument, path: &str) -> (bool, bool, bool) {
    let p = para(doc, path);
    (p.keep_next, p.keep_lines, p.widow_control)
}

fn flow_edit(flags: [Option<bool>; 3]) -> DocEdit {
    let [keep_next, keep_lines, widow_control] = flags;
    DocEdit::SetParagraphProps {
        path: "/body/p[1]".to_string(),
        align: None,
        spacing: None,
        indent: None,
        page_break_before: None,
        keep_next,
        keep_lines,
        widow_control,
        tabs: PropChange::Keep,
        borders: PropChange::Keep,
        shading: PropChange::Keep,
    }
}

fn layout(width: Option<TableWidth>, cols: Option<&[u32]>) -> DocEdit {
    DocEdit::SetTableLayout {
        table_path: T1.to_string(),
        width,
        col_widths_dxa: cols.map(<[u32]>::to_vec),
    }
}

fn row_props(row: usize, cant_split: Option<bool>, tbl_header: Option<bool>) -> DocEdit {
    DocEdit::SetTableRowProps {
        table_path: T1.to_string(),
        row,
        cant_split,
        tbl_header,
        height: None,
    }
}

fn tcw(width: u32) -> String {
    format!(r#"<w:tcW w:w="{width}" w:type="dxa"/>"#)
}

/// A three-column table: row 1 is a two-column cell and a cell holding [NESTED]; row 2 skips
/// one grid column and has two cells, the first shaded. `look` fills the places an edit changes.
struct Look<'a> {
    tblpr: &'a str,
    grid: [u32; 3],
    /// `<w:tcW>` of the four cells in document order
    tcw: [String; 4],
    /// the inside of `<w:trPr>` of row 2
    trpr2: &'a str,
}

fn merged_table(look: &Look) -> String {
    let grid: String = look
        .grid
        .iter()
        .map(|w| format!(r#"<w:gridCol w:w="{w}"/>"#))
        .collect();
    let [a, b, c, d] = &look.tcw;
    let tcpr = |inner: &str| match inner {
        "" => String::new(),
        inner => format!("<w:tcPr>{inner}</w:tcPr>"),
    };
    format!(
        r#"<w:tbl><w:tblPr>{}</w:tblPr><w:tblGrid>{grid}</w:tblGrid><w:tr><w:tc><w:tcPr>{a}<w:gridSpan w:val="2"/></w:tcPr>{P}</w:tc><w:tc>{}{NESTED}<w:p/></w:tc></w:tr><w:tr><w:trPr>{}</w:trPr><w:tc><w:tcPr>{c}{SHD}</w:tcPr>{P}</w:tc><w:tc>{}{P}</w:tc></w:tr></w:tbl>"#,
        look.tblpr,
        tcpr(b),
        look.trpr2,
        tcpr(d),
    )
}

const TBLPR: &str =
    r#"<w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="04A0"/>"#;

fn before() -> Look<'static> {
    Look {
        tblpr: TBLPR,
        grid: [1000, 1000, 1000],
        tcw: [tcw(2000), String::new(), String::new(), String::new()],
        trpr2: GRID_BEFORE,
    }
}

// ---- reading ----

#[test]
fn flow_flags_default_to_off_off_on_and_read_w_val() {
    let ppr = |inner: &str| format!("<w:p><w:pPr>{inner}</w:pPr></w:p>");
    let doc = doc(&format!(
        "{P}{}{}{}",
        ppr("<w:keepNext/><w:keepLines w:val=\"1\"/><w:widowControl w:val=\"0\"/>"),
        ppr("<w:keepNext w:val=\"false\"/><w:keepLines w:val=\"off\"/><w:widowControl w:val=\"true\"/>"),
        ppr("<w:keepNext w:val=\"on\"/><w:widowControl w:val=\"off\"/>"),
    ));
    assert_eq!(flow(&doc, "/body/p[1]"), (false, false, true));
    assert_eq!(flow(&doc, "/body/p[2]"), (true, true, false));
    assert_eq!(flow(&doc, "/body/p[3]"), (false, false, true));
    assert_eq!(flow(&doc, "/body/p[4]"), (true, false, false));
}

#[test]
fn flow_flags_come_through_the_style_chain_and_the_document_defaults() {
    let styles = r#"<w:docDefaults><w:pPrDefault><w:pPr><w:keepLines/><w:widowControl w:val="0"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:keepNext/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Base"><w:name w:val="Base"/><w:pPr><w:keepNext w:val="false"/><w:widowControl/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Child"><w:name w:val="Child"/><w:basedOn w:val="Base"/><w:pPr><w:keepLines w:val="off"/></w:pPr></w:style>"#;
    let child = r#"<w:pStyle w:val="Child"/>"#;
    let body = format!(
        r#"{P}<w:p><w:pPr>{child}</w:pPr></w:p><w:p><w:pPr>{child}<w:keepNext/><w:widowControl w:val="0"/></w:pPr></w:p>"#
    );
    let doc = package(&body, Some(styles), None);
    // default paragraph style, then the document defaults
    assert_eq!(flow(&doc, "/body/p[1]"), (true, true, false));
    // the style and the style it is based on win over the document defaults
    assert_eq!(flow(&doc, "/body/p[2]"), (false, false, true));
    // the paragraph's own properties win over its style
    assert_eq!(flow(&doc, "/body/p[3]"), (true, false, false));
}

#[test]
fn table_width_and_cant_split_are_read() {
    let tbl = |tblpr: &str, trpr: &str| {
        format!(
            r#"<w:tbl><w:tblPr>{tblpr}</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr>{trpr}</w:trPr><w:tc>{P}</w:tc></w:tr></w:tbl>"#
        )
    };
    let doc = doc(&[
        tbl(r#"<w:tblW w:w="5670" w:type="dxa"/>"#, "<w:cantSplit/>"),
        tbl(
            r#"<w:tblW w:w="2500" w:type="pct"/>"#,
            r#"<w:cantSplit w:val="0"/>"#,
        ),
        tbl(r#"<w:tblW w:w="0" w:type="auto"/>"#, "<w:tblHeader/>"),
        tbl(
            r#"<w:tblW w:w="0" w:type="nil"/>"#,
            r#"<w:cantSplit w:val="true"/>"#,
        ),
        tbl("", ""),
    ]
    .join(P));
    let read = |n: usize| {
        let t = table(&doc, &format!("/body/tbl[{n}]"));
        (t.width, t.rows[0].cant_split, t.rows[0].tbl_header)
    };
    assert_eq!(read(1), (Some(TableWidth::Dxa(5670)), true, false));
    assert_eq!(read(2), (Some(TableWidth::Pct(2500)), false, false));
    assert_eq!(read(3), (None, false, true));
    assert_eq!(read(4), (None, true, false));
    assert_eq!(read(5), (None, false, false));
}

// ---- paragraph flags ----

#[test]
fn set_paragraph_props_writes_flow_flags_in_schema_order() {
    let para = |ppr: &str| {
        format!(
            r#"<w:p><w:pPr><w:pStyle w:val="X"/>{ppr}<w:jc w:val="center"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#
        )
    };
    let start = doc(&para("<w:keepLines/>"));
    let (xml, after) = apply(&start, &[flow_edit([Some(true), None, Some(false)])]);
    assert_eq!(
        xml,
        para(r#"<w:keepNext/><w:keepLines/><w:widowControl w:val="0"/>"#)
    );
    assert_eq!(flow(&after, "/body/p[1]"), (true, true, false));

    // false is written out, so that it also overrides a style; true drops the w:val
    let (xml, after) = apply(&after, &[flow_edit([Some(false), Some(false), Some(true)])]);
    assert_eq!(
        xml,
        para(r#"<w:keepNext w:val="0"/><w:keepLines w:val="0"/><w:widowControl/>"#)
    );
    assert_eq!(flow(&after, "/body/p[1]"), (false, false, true));

    // nothing asked, nothing changed
    let (same, _) = apply(&after, &[flow_edit([None; 3])]);
    assert_eq!(same, xml);

    // a paragraph without properties gets a <w:pPr>
    let (xml, _) = apply(&doc(P), &[flow_edit([None, Some(true), None])]);
    assert_eq!(
        xml,
        "<w:p><w:pPr><w:keepLines/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"
    );
}

// ---- table width and column widths ----

#[test]
fn set_table_layout_sets_the_width_alone() {
    let start = doc(&format!("{P}{}{P}", merged_table(&before())));
    let pct = r#"<w:tblStyle w:val="TableGrid"/><w:tblW w:w="2500" w:type="pct"/><w:tblLook w:val="04A0"/>"#;
    let (xml, after) = apply(&start, &[layout(Some(TableWidth::Pct(2500)), None)]);
    let want = Look {
        tblpr: pct,
        ..before()
    };
    assert_eq!(xml, format!("{P}{}{P}", merged_table(&want)));
    assert_eq!(table(&after, T1).width, Some(TableWidth::Pct(2500)));

    let (xml, after) = apply(&after, &[layout(Some(TableWidth::Dxa(5670)), None)]);
    assert!(xml.contains(r#"<w:tblStyle w:val="TableGrid"/><w:tblW w:w="5670" w:type="dxa"/><w:tblLook w:val="04A0"/>"#));
    assert_eq!(table(&after, T1).width, Some(TableWidth::Dxa(5670)));

    // nothing asked, nothing changed
    let (same, _) = apply(&after, &[layout(None, None)]);
    assert_eq!(same, xml);

    // an empty <w:tblPr/> is filled
    let empty = doc(&format!("<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"1000\"/></w:tblGrid><w:tr><w:tc>{P}</w:tc></w:tr></w:tbl>"));
    let (xml, _) = apply(&empty, &[layout(Some(TableWidth::Dxa(4000)), None)]);
    assert!(xml
        .starts_with(r#"<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid>"#));
}

#[test]
fn set_table_layout_fixes_column_widths_across_spans_and_grid_before() {
    let start = doc(&format!("{P}{}{P}", merged_table(&before())));
    let (xml, after) = apply(&start, &[layout(None, Some(&[1200, 1800, 3000]))]);
    let want = Look {
        tblpr: r#"<w:tblStyle w:val="TableGrid"/><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0"/>"#,
        grid: [1200, 1800, 3000],
        // columns 1-2, column 3; after the skipped column 1: column 2, column 3
        tcw: [tcw(3000), tcw(3000), tcw(1800), tcw(3000)],
        trpr2: GRID_BEFORE,
    };
    // the nested table and the row's gridBefore are byte-identical; only the widths changed
    assert_eq!(xml, format!("{P}{}{P}", merged_table(&want)));
    assert_eq!(xml.matches(NESTED).count(), 1);

    let outer = table(&after, T1);
    assert_eq!(outer.grid_cols_dxa, [1200, 1800, 3000]);
    assert_eq!(outer.width, Some(TableWidth::Dxa(6000)));
    assert_eq!(outer.rows[1].grid_before, 1);
    let inner = table(&after, "/body/tbl[1]/tr[1]/tc[2]/tbl[1]");
    assert_eq!((inner.grid_cols_dxa, inner.width), (vec![500], None));
    assert!(inner.rows[0].cant_split);

    // a width given beside the columns is the one written
    let both = layout(Some(TableWidth::Pct(5000)), Some(&[1000, 1000, 2000]));
    let (xml, after) = apply(&after, &[both]);
    assert!(xml.contains(r#"<w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/>"#));
    assert_eq!(xml.matches("<w:tblLayout").count(), 1);
    assert_eq!(table(&after, T1).grid_cols_dxa, [1000, 1000, 2000]);
}

#[test]
fn set_table_layout_refuses_a_wrong_column_count_or_a_zero_width() {
    let start = doc(&merged_table(&before()));
    let message = invalid(&start, layout(None, Some(&[4500, 4500])));
    assert!(message.contains("needs 3 column widths"), "{message}");
    let message = invalid(&start, layout(None, Some(&[3000, 0, 3000])));
    assert!(message.contains("needs 3 column widths"), "{message}");
    let missing = DocEdit::SetTableLayout {
        table_path: "/body/tbl[2]".to_string(),
        width: Some(TableWidth::Pct(5000)),
        col_widths_dxa: None,
    };
    let result = start.apply_edits_bytes(&[missing], &EditOptions::default());
    assert!(matches!(result, Err(DocxError::TargetNotFound(_))));
}

// ---- row properties ----

#[test]
fn set_table_row_props_writes_cant_split_and_tbl_header() {
    let start = doc(&merged_table(&before()));
    // row 1 has no <w:trPr>, row 2 has one with gridBefore
    let edits = [
        row_props(1, None, Some(true)),
        row_props(2, Some(true), Some(false)),
    ];
    let (xml, after) = apply(&start, &edits);
    let want = Look {
        trpr2: &format!(r#"{GRID_BEFORE}<w:cantSplit/><w:tblHeader w:val="0"/>"#),
        ..before()
    };
    let want = merged_table(&want).replacen(
        "<w:tr><w:tc>",
        "<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc>",
        1,
    );
    assert_eq!(xml, want);
    let rows = table(&after, T1).rows;
    assert_eq!((rows[0].tbl_header, rows[0].cant_split), (true, false));
    assert_eq!(
        (rows[1].tbl_header, rows[1].cant_split, rows[1].grid_before),
        (false, true, 1)
    );

    // off is written out; a flag that is not named stays as it is
    let (xml, after) = apply(&after, &[row_props(2, Some(false), None)]);
    assert!(xml.contains(&format!(
        r#"<w:trPr>{GRID_BEFORE}<w:cantSplit w:val="0"/><w:tblHeader w:val="0"/></w:trPr>"#
    )));
    assert!(!table(&after, T1).rows[1].cant_split);
    let (same, _) = apply(&after, &[row_props(1, None, None)]);
    assert_eq!(same, xml);
}

#[test]
fn set_table_row_props_keeps_schema_order_beside_other_row_properties() {
    let tbl = |trpr: &str| {
        format!(
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tblPrEx><w:jc w:val="center"/></w:tblPrEx>{trpr}<w:tc>{P}</w:tc></w:tr><w:tr><w:trPr><w:trHeight w:val="400"/><w:jc w:val="center"/></w:trPr><w:tc>{P}</w:tc></w:tr></w:tbl>"#
        )
    };
    let start = doc(&tbl(""));
    // a new <w:trPr> goes after <w:tblPrEx>; cantSplit before trHeight, tblHeader after it
    let edits = [
        row_props(1, Some(true), None),
        row_props(2, Some(true), Some(true)),
    ];
    let (xml, _) = apply(&start, &edits);
    let want = tbl("<w:trPr><w:cantSplit/></w:trPr>").replace(
        r#"<w:trHeight w:val="400"/>"#,
        r#"<w:cantSplit/><w:trHeight w:val="400"/><w:tblHeader/>"#,
    );
    assert_eq!(xml, want);
}

#[test]
fn set_table_row_props_refuses_a_row_out_of_range() {
    let start = doc(&merged_table(&before()));
    for row in [0, 3] {
        let message = invalid(&start, row_props(row, Some(true), None));
        assert!(message.contains(&format!("no row {row}")), "{message}");
    }
}

// ---- protection and RTF ----

#[test]
fn a_formatting_restriction_refuses_both_table_edits() {
    let settings = r#"<w:documentProtection w:edit="none" w:formatting="1" w:enforcement="1"/>"#;
    let doc = package(&merged_table(&before()), None, Some(settings));
    let edits = [
        layout(Some(TableWidth::Pct(5000)), None),
        row_props(1, Some(true), None),
    ];
    for edit in edits {
        match doc.apply_edits_bytes(&[edit], &EditOptions::default()) {
            Err(DocxError::ProtectedDocument { kind, .. }) => {
                assert_eq!(kind, ProtectionKind::None)
            }
            other => panic!(
                "expected a protection refusal, got {:?}",
                other.map(|o| o.1)
            ),
        }
    }
}

#[test]
fn rtf_export_writes_the_flow_flags_and_the_row_flag() {
    let flagged = r#"<w:p><w:pPr><w:keepNext/><w:keepLines/><w:widowControl w:val="0"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#;
    let rows = r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr><w:tc><w:p/></w:tc></w:tr><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    let rtf = doc(&format!("{flagged}{rows}")).to_rtf().unwrap();
    assert!(rtf.contains("\\ql\\keepn\\keep\\nowidctlpar "), "{rtf}");
    assert!(rtf.contains("\\trowd\\trgaph108\\trhdr\\trkeep"), "{rtf}");
    assert_eq!(rtf.matches("\\trkeep").count(), 1);

    // widow control is on by default and then says nothing
    let rtf = doc(P).to_rtf().unwrap();
    assert!(
        !rtf.contains("\\keep") && !rtf.contains("\\nowidctlpar"),
        "{rtf}"
    );
}
