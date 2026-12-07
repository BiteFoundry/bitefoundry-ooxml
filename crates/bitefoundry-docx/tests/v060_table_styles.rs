//! v0.6.0 table style resolution: `tblLook`, `cnfStyle`, `tblStylePr` precedence and `basedOn`.

use bitefoundry_docx::{
    BodyBlock, DocTarget, DocxDocument, GetContent, InlineSegment, TableCellData,
    TableCellResolvedStyle,
};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use std::path::Path;

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
const ALL_BORDERS: &str = r#"<w:tblBorders><w:top w:val="single" w:sz="4" w:color="000000"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="dotted" w:sz="4"/><w:insideV w:val="dotted" w:sz="4"/></w:tblBorders>"#;

/// `contract_kr.docx` with its table styles replaced by `styles` and its body by `body`.
fn doc(styles: &str, body: &str) -> DocxDocument {
    let fixture = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../bitefoundry-opc/tests/fixtures/contract_kr.docx");
    let mut patch = PackagePatch::default();
    let styles = format!("{HEAD}<w:styles {NS}>{styles}</w:styles>");
    patch.replace("word/styles.xml", styles.into_bytes());
    let body = format!("{HEAD}<w:document {NS}><w:body>{body}<w:sectPr/></w:body></w:document>");
    patch.replace("word/document.xml", body.into_bytes());
    let package = OpcPackage::open(fixture).unwrap();
    let bytes = package.save_patched_to_bytes(&patch).unwrap();
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

fn cell(doc: &DocxDocument, path: &str) -> TableCellData {
    match doc.get(&DocTarget::parse(path).unwrap()).unwrap() {
        GetContent::Cell(c) => c,
        other => panic!("{path}: {other:?}"),
    }
}

/// Resolved style of the cell at `/body/{path}` (all `None` when the cell has none).
fn look(doc: &DocxDocument, path: &str) -> TableCellResolvedStyle {
    let style = cell(doc, &format!("/body/{path}")).resolved_style;
    style.map(|s| *s).unwrap_or_default()
}

fn fill(doc: &DocxDocument, path: &str) -> Option<String> {
    look(doc, path).shading
}

fn style(id: &str, inner: &str) -> String {
    format!(r#"<w:style w:type="table" w:styleId="{id}">{inner}</w:style>"#)
}

fn shd(fill: &str) -> String {
    format!(r#"<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>"#)
}

/// A `<w:tblStylePr>` shading its region with `fill`, with extra `tcPr` and `rPr` content.
fn cond(kind: &str, fill: &str, tcpr: &str, rpr: &str) -> String {
    let shd = shd(fill);
    format!(
        r#"<w:tblStylePr w:type="{kind}"><w:rPr>{rpr}</w:rPr><w:tcPr>{shd}{tcpr}</w:tcPr></w:tblStylePr>"#
    )
}

/// A `rows` x `cols` table with `tblpr`, whose cells get their `tcPr` and extra content from `tc`.
fn grid(
    tblpr: &str,
    rows: usize,
    cols: usize,
    tc: impl Fn(usize, usize) -> (String, String),
) -> String {
    let row = |r| {
        let cells = (1..=cols).map(|c| {
            let (tcpr, extra) = tc(r, c);
            format!("<w:tc><w:tcPr>{tcpr}</w:tcPr><w:p><w:r><w:t>x</w:t></w:r></w:p>{extra}</w:tc>")
        });
        format!("<w:tr>{}</w:tr>", cells.collect::<String>())
    };
    let rows: String = (1..=rows).map(row).collect();
    format!("<w:tbl><w:tblPr>{tblpr}</w:tblPr><w:tblGrid/>{rows}</w:tbl>")
}

fn plain(_: usize, _: usize) -> (String, String) {
    Default::default()
}

fn styled(id: &str, tbl_look: &str) -> String {
    format!(r#"<w:tblStyle w:val="{id}"/>{tbl_look}"#)
}

fn some(s: &str) -> Option<String> {
    Some(s.to_string())
}

#[test]
fn tbl_look_bits_named_overrides_and_default() {
    let bands = style(
        "S",
        &(cond("band1Horz", "AAAAAA", "", "") + &cond("band1Vert", "BBBBBB", "", "")),
    );
    let tables = [
        r#"<w:tblLook w:val="04A0" w:noVBand="0" w:noHBand="1"/>"#,
        "",
        r#"<w:tblLook w:val="0000"/>"#,
    ]
    .map(|tbl_look| grid(&styled("S", tbl_look), 3, 3, plain));
    let doc = doc(&bands, &tables.concat());

    // named attributes win over the bits: vertical bands on, horizontal bands off
    assert_eq!(fill(&doc, "tbl[1]/tr[2]/tc[2]"), some("BBBBBB"));
    assert_eq!(fill(&doc, "tbl[1]/tr[2]/tc[3]"), None);
    assert_eq!(fill(&doc, "tbl[1]/tr[2]/tc[1]"), None);
    // no tblLook is 04A0: first row and column, horizontal bands only, starting below the header
    assert_eq!(fill(&doc, "tbl[2]/tr[1]/tc[2]"), None);
    assert_eq!(fill(&doc, "tbl[2]/tr[2]/tc[2]"), some("AAAAAA"));
    assert_eq!(fill(&doc, "tbl[2]/tr[3]/tc[2]"), None);
    // no bits: both bandings from the first row and column, vertical over horizontal
    assert_eq!(fill(&doc, "tbl[3]/tr[1]/tc[1]"), some("BBBBBB"));
    assert_eq!(fill(&doc, "tbl[3]/tr[1]/tc[2]"), some("AAAAAA"));
    assert_eq!(fill(&doc, "tbl[3]/tr[2]/tc[2]"), None);
}

#[test]
fn layers_apply_in_word_precedence_order() {
    let layers = [
        format!("<w:tblPr>{ALL_BORDERS}</w:tblPr>"),
        cond("band1Horz", "AAAAAA", "", ""),
        cond("band1Vert", "BBBBBB", "", ""),
        cond("firstCol", "CCCCCC", "", "<w:i/>"),
        cond(
            "firstRow",
            "DDDDDD",
            "",
            r#"<w:b/><w:color w:val="ffffff"/>"#,
        ),
        cond(
            "nwCell",
            "EEEEEE",
            r#"<w:tcBorders><w:top w:val="nil"/></w:tcBorders>"#,
            r#"<w:b w:val="0"/>"#,
        ),
    ];
    let table = grid(
        &styled("P", r#"<w:tblLook w:val="00A0"/>"#),
        3,
        3,
        |r, c| {
            let tcpr = match (r, c) {
                (2, 3) => shd("123456"),
                (3, 2) => shd("auto"),
                _ => String::new(),
            };
            (tcpr, String::new())
        },
    );
    let doc = doc(&style("P", &layers.concat()), &table);

    let nw = look(&doc, "tbl[1]/tr[1]/tc[1]");
    assert_eq!(nw.shading, some("EEEEEE"), "nwCell beats firstRow");
    assert_eq!(nw.bold, Some(false), "explicit b=0 beats firstRow bold");
    assert_eq!(nw.italic, Some(true), "firstCol italic survives");
    assert_eq!(nw.color, some("FFFFFF"));
    let borders = nw.borders.unwrap();
    assert_eq!(
        borders.top.unwrap().style,
        "nil",
        "nil beats the table border"
    );
    assert_eq!(borders.left.unwrap().style, "single");
    assert_eq!(borders.right.unwrap().style, "dotted");

    let first_row = look(&doc, "tbl[1]/tr[1]/tc[2]");
    assert_eq!(first_row.shading, some("DDDDDD"));
    assert_eq!((first_row.bold, first_row.italic), (Some(true), None));
    assert_eq!(first_row.borders.unwrap().top.unwrap().style, "single");
    assert_eq!(fill(&doc, "tbl[1]/tr[2]/tc[1]"), some("CCCCCC"));

    let inner = look(&doc, "tbl[1]/tr[2]/tc[2]");
    assert_eq!(inner.shading, some("BBBBBB"), "band1Vert beats band1Horz");
    assert_eq!(inner.bold, None);
    let borders = inner.borders.unwrap();
    assert_eq!(borders.top.unwrap().style, "dotted");
    assert_eq!(borders.inside_h, None);

    let last = look(&doc, "tbl[1]/tr[3]/tc[3]");
    assert_eq!(last.shading, None);
    assert_eq!(last.borders.unwrap().bottom.unwrap().style, "single");
    // direct cell formatting beats every style layer, including clearing the fill
    assert_eq!(fill(&doc, "tbl[1]/tr[2]/tc[3]"), some("123456"));
    assert_eq!(fill(&doc, "tbl[1]/tr[3]/tc[2]"), None);
}

#[test]
fn based_on_inherits_and_overrides() {
    let first_row = |fill: &str| {
        cond(
            "firstRow",
            fill,
            "",
            &format!(r#"<w:color w:val="{fill}"/>"#),
        )
    };
    let base = cond("band1Horz", "AAAAAA", "", "")
        + &cond(
            "firstRow",
            "111111",
            "",
            r#"<w:b/><w:color w:val="111111"/>"#,
        );
    let styles = [
        style("Base", &base),
        style(
            "Derived",
            &(r#"<w:basedOn w:val="Base"/>"#.to_string() + &first_row("222222")),
        ),
        style(
            "X",
            &(r#"<w:basedOn w:val="Y"/>"#.to_string() + &first_row("333333")),
        ),
        style("Y", r#"<w:basedOn w:val="X"/>"#),
    ];
    let tables = ["Derived", "X"].map(|id| grid(&styled(id, ""), 2, 2, plain));
    let doc = doc(&styles.concat(), &tables.concat());

    let head = look(&doc, "tbl[1]/tr[1]/tc[2]");
    assert_eq!((head.shading, head.color), (some("222222"), some("222222")));
    assert_eq!(head.bold, Some(true), "bold comes from the base firstRow");
    assert_eq!(fill(&doc, "tbl[1]/tr[2]/tc[2]"), some("AAAAAA"));
    // a basedOn cycle still resolves
    assert_eq!(fill(&doc, "tbl[2]/tr[1]/tc[1]"), some("333333"));
}

#[test]
fn cnf_style_selects_regions() {
    let corners = [
        ("neCell", "0000EE"),
        ("nwCell", "0000DD"),
        ("seCell", "0000CC"),
        ("swCell", "0000BB"),
    ]
    .map(|(kind, fill)| cond(kind, fill, "", ""));
    let styles = style(
        "C",
        &(corners.concat() + &cond("firstRow", "0000AA", "", "")),
    );
    let cnf = [
        r#"w:val="000000001000""#,
        r#"w:val="000000000100""#,
        r#"w:val="000000000010""#,
        r#"w:val="000000000001""#,
        r#"w:val="000000000000" w:firstRowFirstColumn="1""#,
    ];
    let cells = grid(&styled("C", ""), 1, 5, |_, c| {
        (format!("<w:cnfStyle {}/>", cnf[c - 1]), String::new())
    });
    // a row cnfStyle decides the row regions of cells that have none
    let rows = format!(
        "<w:tbl><w:tblPr>{}</w:tblPr><w:tr><w:tc><w:p/></w:tc></w:tr><w:tr><w:trPr>{}</w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl>",
        styled("C", r#"<w:tblLook w:val="0000"/>"#),
        r#"<w:cnfStyle w:val="100000000000"/>"#,
    );
    let doc = doc(&styles, &(cells + &rows));

    let fills = [1, 2, 3, 4, 5].map(|c| fill(&doc, &format!("tbl[1]/tr[1]/tc[{c}]")).unwrap());
    assert_eq!(fills, ["0000EE", "0000DD", "0000CC", "0000BB", "0000DD"]);
    assert_eq!(fill(&doc, "tbl[2]/tr[1]/tc[1]"), None);
    assert_eq!(fill(&doc, "tbl[2]/tr[2]/tc[1]"), some("0000AA"));
}

#[test]
fn resolution_never_leaks_into_editable_fields() {
    let layers = format!("<w:tblPr>{ALL_BORDERS}</w:tblPr>")
        + &cond(
            "firstRow",
            "DDDDDD",
            "",
            r#"<w:b/><w:color w:val="FFFFFF"/>"#,
        );
    let nested = grid(&styled("Z", ""), 1, 1, plain);
    let table = grid(&styled("Z", ""), 2, 2, |r, c| match (r, c) {
        (1, 1) => (shd("123456"), String::new()),
        (2, 2) => (String::new(), nested.clone() + "<w:p/>"),
        _ => plain(r, c),
    });
    let direct = r#"<w:tblBorders><w:top w:val="double"/></w:tblBorders>"#;
    let unstyled = grid("", 1, 1, plain) + &grid(direct, 2, 1, plain);
    let doc = doc(&style("Z", &layers), &(table + &unstyled));

    for (path, shading, resolved) in [
        ("/body/tbl[1]/tr[1]/tc[1]", some("123456"), "123456"),
        ("/body/tbl[1]/tr[1]/tc[2]", None, "DDDDDD"),
        (
            "/body/tbl[1]/tr[2]/tc[2]/tbl[1]/tr[1]/tc[1]",
            None,
            "DDDDDD",
        ),
    ] {
        let cell = cell(&doc, path);
        assert_eq!(
            (&cell.shading, &cell.borders, cell.v_align),
            (&shading, &None, None)
        );
        let BodyBlock::Paragraph(p) = &cell.blocks[0] else {
            panic!("{path}: {:?}", cell.blocks)
        };
        let InlineSegment::Text { bold, color, .. } = &p.segments[0] else {
            panic!("{path}: {:?}", p.segments)
        };
        assert_eq!((*bold, color), (false, &None), "{path}");
        let style = cell.resolved_style.unwrap();
        assert_eq!((style.bold, &style.color), (Some(true), &some("FFFFFF")));
        assert_eq!(style.shading, some(resolved));
        assert_eq!(style.borders.unwrap().top.unwrap().style, "single");
    }
    // without a table style only direct formatting resolves
    assert_eq!(cell(&doc, "/body/tbl[2]/tr[1]/tc[1]").resolved_style, None);
    let top = look(&doc, "tbl[3]/tr[1]/tc[1]").borders.unwrap();
    assert_eq!(
        (top.top.unwrap().style.as_str(), top.bottom),
        ("double", None)
    );
    assert_eq!(cell(&doc, "/body/tbl[3]/tr[2]/tc[1]").resolved_style, None);
}
