//! Inserting charts with their workbook, exact chart kinds, and the raw image and style accessors.

use bitefoundry_docx::*;
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
use bitefoundry_xlsx::{CellCoord, CellValue, XlsxWorkbook};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN: &str = "word/document.xml";

/// A document of `body`, the relationships `(id, type, target)` of its main part and the parts
/// they need.
fn document(body: &str, rels: &[(&str, &str, &str)], extra: &[(&str, &str)]) -> DocxDocument {
    let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#;
    let list = |items: &[(&str, &str, &str)]| {
        let item = |(id, kind, target): &(&str, &str, &str)| {
            format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
        };
        let items: String = items.iter().map(item).collect();
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{items}</Relationships>"#
        )
    };
    let root = list(&[("rId1", "officeDocument", MAIN)]);
    let rels = list(rels);
    let main = format!(
        r#"<w:document xmlns:w="{W}" xmlns:r="{REL}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><w:body>{body}</w:body></w:document>"#
    );
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", rels.as_bytes()),
        (MAIN, main.as_bytes()),
    ];
    parts.extend(extra.iter().map(|(name, xml)| (*name, xml.as_bytes())));
    let package = OpcPackage::create(&parts).unwrap();
    let bytes = package.save_patched_to_bytes(&PackagePatch::default());
    DocxDocument::from_bytes(bytes.unwrap(), OpcConfig::default()).unwrap()
}

fn text(doc: &DocxDocument, part: &str) -> String {
    String::from_utf8(doc.read_part_bytes(part).unwrap()).unwrap()
}

fn strings(values: &[&str]) -> Vec<String> {
    values.iter().map(|v| v.to_string()).collect()
}

fn spec(kind: ChartKind) -> InsertChartSpec {
    let scatter = kind == ChartKind::Scatter;
    let series = |name: &str, values: &[&str]| InsertChartSeries {
        name: name.into(),
        categories: strings(if scatter {
            &[]
        } else {
            &["=SUM(A1)", "나", "C & D"]
        }),
        x_values: strings(if scatter { &["0.5", "1", "2"] } else { &[] }),
        values: strings(values),
    };
    let axis = |t: &str| (kind != ChartKind::Pie).then(|| t.to_string());
    InsertChartSpec {
        kind,
        title: Some("Q1 <매출>".into()),
        series: vec![
            series("=SUM(A1)", &["1", "-2.5", "3e2"]),
            series("B", &["4", "", "6"]),
        ],
        show_legend: true,
        x_axis_title: axis("month"),
        y_axis_title: axis("won"),
        show_data_labels: true,
        ..InsertChartSpec::default()
    }
}

fn insert(target: &str, position: Option<usize>, spec: InsertChartSpec) -> DocEdit {
    DocEdit::InsertChart {
        target: target.into(),
        position,
        spec,
    }
}

fn apply(doc: &DocxDocument, edit: DocEdit) -> Result<(DocxDocument, EditOutcome), DocxError> {
    let (bytes, outcome) = doc.apply_edits_bytes(&[edit], &EditOptions::default())?;
    Ok((
        DocxDocument::from_bytes(bytes, OpcConfig::default())?,
        outcome,
    ))
}

#[test]
fn every_kind_is_inserted_with_its_data_in_the_workbook() {
    let doc = document("<w:p><w:r><w:t>앞😀뒤</w:t></w:r></w:p>", &[], &[]);
    for kind in ChartKind::ALL {
        let (out, outcome) = apply(&doc, insert("/body/p[1]", Some(2), spec(kind))).unwrap();
        assert_eq!(outcome.created_paths, ["/body/p[1]/chart[1]"]);
        let main = text(&out, MAIN);
        assert!(main.find("앞😀").unwrap() < main.find("<w:drawing>").unwrap());
        assert!(main.find("</w:drawing>").unwrap() < main.find("뒤").unwrap());

        let [summary] = out.charts() else {
            panic!("{kind:?}")
        };
        assert_eq!(summary.chart_type, kind.as_str());
        assert_eq!(
            (summary.width_emu, summary.height_emu),
            (Some(5_486_400), Some(3_200_400))
        );
        let details = out.chart_details().unwrap();
        let [chart] = details.as_slice() else {
            panic!("{kind:?}")
        };
        assert_eq!(chart.target.as_deref(), Some("/body/p[1]/chart[1]"));
        assert_eq!(chart.title.as_deref(), Some("Q1 <매출>"));
        assert_eq!(chart.legend.as_deref(), Some("r"));
        assert!(!chart.is_chart_ex && !chart.is_fallback_only);
        let axes = (chart.x_axis_title.as_deref(), chart.y_axis_title.as_deref());
        let [plot] = chart.plots.as_slice() else {
            panic!("{kind:?}")
        };
        assert_eq!(plot.kind_2d(), Some(kind));
        let [first, second] = plot.series.as_slice() else {
            panic!("{kind:?}")
        };
        assert_eq!(first.name.as_deref(), Some("=SUM(A1)"));
        assert!(first.data_labels);
        assert_eq!(first.values, [Some(1.0), Some(-2.5), Some(300.0)]);
        assert_eq!(second.values, [Some(4.0), None, Some(6.0)]);
        let scatter = kind == ChartKind::Scatter;
        if scatter {
            assert_eq!(second.x_values, [Some(0.5), Some(1.0), Some(2.0)]);
        } else {
            assert_eq!(first.categories, ["=SUM(A1)", "나", "C & D"]);
        }
        let titled = (Some("month"), Some("won"));
        assert_eq!(
            axes,
            if kind == ChartKind::Pie {
                (None, None)
            } else {
                titled
            }
        );

        let book = summary.embedded_xlsx_path.as_deref().unwrap();
        assert_eq!(book, "word/embeddings/Microsoft_Excel_Worksheet1.xlsx");
        let book = XlsxWorkbook::from_bytes(out.read_part_bytes(book).unwrap(), Default::default());
        let book = book.unwrap();
        let cell = |row, col| {
            let cell = book.get_cell("Sheet1", CellCoord { row, col }).unwrap();
            assert!(cell.formula.is_none(), "{kind:?} R{row}C{col}");
            cell.value
        };
        let literal = CellValue::Text("=SUM(A1)".into());
        assert_eq!(cell(1, 2), literal);
        assert_eq!(
            cell(2, 1),
            if scatter {
                CellValue::Number(0.5)
            } else {
                literal
            }
        );
        assert_eq!(cell(4, 2), CellValue::Number(300.0));
        assert_eq!(
            (cell(1, 3), cell(3, 3)),
            (CellValue::Text("B".into()), CellValue::Empty)
        );

        let types = text(&out, "[Content_Types].xml");
        for part in [
            "/word/charts/chart1.xml",
            "/word/embeddings/Microsoft_Excel_Worksheet1.xlsx",
        ] {
            assert!(types.contains(&format!(r#"PartName="{part}""#)), "{types}");
        }
        let package = OpcPackage::from_bytes(out.source_bytes().to_vec(), OpcConfig::default());
        assert_eq!(package.unwrap().audit_relationships().unwrap(), []);
    }
}

#[test]
fn a_second_chart_gets_its_own_parts_and_series_their_own_categories() {
    let doc = document("<w:p/><w:p><w:r><w:t>x</w:t></w:r></w:p>", &[], &[]);
    let (doc, _) = apply(&doc, insert("/body/p[1]", None, spec(ChartKind::Col))).unwrap();
    let mut own = spec(ChartKind::Line);
    own.series[1].categories = strings(&["p", "q", "r"]);
    (own.width_emu, own.height_emu) = (Some(100), Some(200));
    let (doc, _) = apply(&doc, insert("/body/p[2]", None, own)).unwrap();
    let details = doc.chart_details().unwrap();
    assert_eq!(
        details[1].part_path.as_deref(),
        Some("word/charts/chart2.xml")
    );
    assert_eq!(
        (details[1].width_emu, details[1].height_emu),
        (Some(100), Some(200))
    );
    assert_eq!(details[1].plots[0].series[1].categories, ["p", "q", "r"]);
    let xml = text(&doc, "word/charts/chart2.xml");
    assert!(xml.contains("<c:f>Sheet1!$C$2:$C$4</c:f>") && xml.contains("<c:f>Sheet1!$D$1</c:f>"));
    let main = text(&doc, MAIN);
    assert!(main.contains(r#"<wp:docPr id="1""#) && main.contains(r#"<wp:docPr id="2""#));
}

#[test]
fn invalid_specs_are_refused() {
    let doc = document("<w:p/>", &[], &[]);
    let refused = |change: fn(&mut InsertChartSpec)| {
        let mut spec = spec(ChartKind::Col);
        change(&mut spec);
        let result = apply(&doc, insert("/body/p[1]", None, spec));
        assert!(matches!(result, Err(DocxError::InvalidEdit(_))));
    };
    refused(|s| s.series.clear());
    refused(|s| s.series[0].values[0] = "many".into());
    refused(|s| s.series[0].values[0] = "NaN".into());
    refused(|s| s.series[0].categories.truncate(1));
    refused(|s| s.series[0].x_values = strings(&["1", "2", "3"]));
    refused(|s| s.width_emu = Some(0));
    refused(|s| s.kind = ChartKind::Pie);
}

#[test]
fn a_chart_stays_out_of_locked_controls_and_fields() {
    for lock in ["contentLocked", "sdtContentLocked"] {
        let held = "<w:sdtContent><w:r><w:t>held</w:t></w:r></w:sdtContent>";
        let doc = document(
            &format!(
                r#"<w:p><w:r><w:t>ab</w:t></w:r><w:sdt><w:sdtPr><w:lock w:val="{lock}"/></w:sdtPr>{held}</w:sdt><w:r><w:t>cd</w:t></w:r></w:p>"#
            ),
            &[],
            &[],
        );
        let at = |n| apply(&doc, insert("/body/p[1]", Some(n), spec(ChartKind::Bar)));
        let error = at(4).err().unwrap().to_string();
        assert!(error.contains("locked"), "{error}");
        for outside in [0, 1, 7, 8] {
            let (out, _) = at(outside).unwrap();
            assert_eq!(out.charts().len(), 1);
            assert!(text(&out, MAIN).contains(held));
        }
        let block = document(
            &format!(
                r#"<w:sdt><w:sdtPr><w:lock w:val="{lock}"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>"#
            ),
            &[],
            &[],
        );
        assert!(apply(&block, insert("/body/p[1]", None, spec(ChartKind::Bar))).is_err());
    }
    let field = document(
        r#"<w:p><w:r><w:t>a</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> DATE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2020</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
        &[],
        &[],
    );
    let at = |n| apply(&field, insert("/body/p[1]", Some(n), spec(ChartKind::Bar)));
    assert!(at(3).is_err());
    assert!(at(0).is_ok() && at(5).is_ok());
}

const FRAME: &str = r#"<wp:extent cx="70" cy="80"/><wp:docPr id="5" name="Chart 5"/>"#;

fn drawing(uri: &str, chart: &str) -> String {
    format!(
        r#"<w:drawing><wp:inline>{FRAME}<a:graphic><a:graphicData uri="{uri}">{chart}</a:graphicData></a:graphic></wp:inline></w:drawing>"#
    )
}

#[test]
fn three_d_and_chart_ex_keep_their_kind_and_alternate_content() {
    const C: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    let part = |kind: &str| {
        format!(
            r#"<c:chartSpace xmlns:c="{C}"><c:chart><c:plotArea><c:{kind}Chart><c:grouping val="stacked"/><c:ser><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="1"><c:v>7</c:v></c:pt></c:numLit></c:val></c:ser></c:{kind}Chart></c:plotArea></c:chart></c:chartSpace>"#
        )
    };
    let (bar, line, pie) = (part("bar3D"), part("line3D"), part("pie3D"));
    let ex = r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><cx:chartData/><cx:chart><cx:title><cx:tx><cx:txData><cx:v>Steps</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="waterfall"><cx:tx><cx:txData><cx:f>S!B1</cx:f><cx:v>Flow</cx:v></cx:txData></cx:tx></cx:series></cx:plotAreaRegion></cx:plotArea><cx:legend pos="t"/></cx:chart></cx:chartSpace>"#;
    let chart = |id: &str| {
        let xml = drawing(C, &format!(r#"<c:chart r:id="{id}"/>"#));
        format!("<w:p><w:r>{xml}</w:r></w:p>")
    };
    let choice = drawing(
        "http://schemas.microsoft.com/office/drawing/2014/chartex",
        r#"<cx:chart r:id="rId4"/>"#,
    );
    let alternate = format!(
        r#"<mc:AlternateContent><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">{choice}</mc:Choice><mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent>"#
    );
    let body = format!(
        "{}<w:p><w:r><w:t>t</w:t></w:r><w:r>{alternate}</w:r></w:p>{}{}",
        chart("rId1"),
        chart("rId2"),
        chart("rId3")
    );
    let names = [
        "charts/chart1.xml",
        "charts/chart2.xml",
        "charts/chart3.xml",
        "charts/chartEx1.xml",
    ];
    let rels = [
        ("rId1", "chart", names[0]),
        ("rId2", "chart", names[1]),
        ("rId3", "chart", names[2]),
        ("rId4", "chartEx", names[3]),
    ];
    let names = names.map(|n| format!("word/{n}"));
    let parts = [
        (&*names[0], &*bar),
        (&*names[1], &*line),
        (&*names[2], &*pie),
        (&*names[3], ex),
    ];
    let doc = document(&body, &rels, &parts);

    // the list edits address is as before
    let targets: Vec<_> = doc.charts().iter().map(|c| c.target.as_str()).collect();
    assert_eq!(
        targets,
        [
            "/body/p[1]/chart[1]",
            "/body/p[3]/chart[1]",
            "/body/p[4]/chart[1]"
        ]
    );
    assert_eq!(doc.charts()[0].chart_type, "column");

    let details = doc.chart_details().unwrap();
    let kinds: Vec<_> = details.iter().map(|d| d.plots[0].kind.as_str()).collect();
    assert_eq!(kinds, ["bar3D", "waterfall", "line3D", "pie3D"]);
    assert!(details.iter().all(|d| d.plots[0].kind_2d().is_none()));
    assert_eq!(details[0].plots[0].grouping.as_deref(), Some("stacked"));
    assert_eq!(details[0].plots[0].series[0].values, [None, Some(7.0)]);
    let ex = &details[1];
    assert!(ex.is_chart_ex && ex.is_fallback_only && ex.target.is_none());
    assert_eq!(
        (ex.para_path.as_str(), ex.width_emu),
        ("/body/p[2]", Some(70))
    );
    assert_eq!(
        (ex.title.as_deref(), ex.legend.as_deref()),
        (Some("Steps"), Some("t"))
    );
    assert_eq!(ex.plots[0].series[0].name.as_deref(), Some("Flow"));

    let (out, _) = apply(&doc, insert("/body/p[2]", Some(0), spec(ChartKind::Pie))).unwrap();
    assert!(text(&out, MAIN).contains(&alternate));
    let kinds = out.chart_details().unwrap();
    let kinds: Vec<_> = kinds.iter().map(|d| d.plots[0].kind.as_str()).collect();
    assert_eq!(kinds, ["bar3D", "pie", "waterfall", "line3D", "pie3D"]);
}

#[test]
fn images_and_styles_are_reported_as_written() {
    let image = |frame: &str, props: &str, blip: &str| {
        format!(
            r#"<w:drawing><wp:{frame}><wp:extent cx="70" cy="80"/><wp:docPr id="5" name="pic.png"{props}/><a:graphic><a:graphicData uri="x"><a:blip {blip}/></a:graphicData></a:graphic></wp:{frame}></w:drawing>"#
        )
    };
    let body = format!(
        r#"<w:p><w:pPr><w:spacing w:line="300" w:lineRule="exact"/></w:pPr><w:r>{}{}</w:r></w:p><w:p><w:r>{}</w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr>"#,
        image("inline", "", r#"r:embed="rId1""#),
        image("anchor", r#" descr="""#, r#"r:embed="rId9""#),
        image("inline", r#" descr="a &amp; b""#, r#"r:link="rId1""#),
    );
    let header = format!(
        r#"<w:hdr xmlns:w="{W}" xmlns:r="{REL}" xmlns:wp="urn:wp" xmlns:a="urn:a"><w:p><w:r>{}</w:r></w:p></w:hdr>"#,
        image("inline", r#" descr="logo""#, r#"r:embed="rId1""#)
    );
    let header_rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/image" Target="media/logo.png"/></Relationships>"#
    );
    let styles = format!(
        r#"<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="A"><w:name w:val="Alpha"/><w:basedOn w:val="Gone"/></w:style><w:style w:type="table" w:styleId="T"/><w:style w:styleId="B"><w:basedOn w:val="B"/></w:style></w:styles>"#
    );
    let doc = document(
        &body,
        &[
            ("rId1", "image", "media/a.png"),
            ("rId2", "header", "header1.xml"),
            ("rId3", "styles", "styles.xml"),
        ],
        &[
            ("word/media/a.png", "x"),
            ("word/media/logo.png", "x"),
            ("word/header1.xml", &header),
            ("word/_rels/header1.xml.rels", &header_rels),
            ("word/styles.xml", &styles),
        ],
    );
    let images = doc.raw_images().unwrap();
    let descr: Vec<_> = images.iter().map(|i| i.descr.as_deref()).collect();
    assert_eq!(descr, [None, Some(""), Some("a & b"), Some("logo")]);
    let targets: Vec<_> = images.iter().map(|i| i.target_path.as_deref()).collect();
    let (a, logo) = (Some("word/media/a.png"), Some("word/media/logo.png"));
    assert_eq!(targets, [a, None, None, logo]);
    let inline: Vec<_> = images
        .iter()
        .map(|i| (i.is_inline, i.drawing_index))
        .collect();
    assert_eq!(inline, [(true, 0), (false, 1), (true, 0), (true, 0)]);
    assert_eq!((images[0].width_emu, images[0].height_emu), (70, 80));
    assert_eq!(
        (images[0].line_rule.as_deref(), images[0].line),
        (Some("exact"), Some(300))
    );
    assert_eq!(images[1].line, Some(300));
    assert_eq!(
        (images[3].story.as_str(), images[3].para_path.as_str()),
        ("word/header1.xml", "/hdr/p[1]")
    );

    let links = doc.style_graph().unwrap();
    let links: Vec<_> = links
        .iter()
        .map(|s| (s.style_id.as_str(), s.based_on.as_deref(), s.kind.as_str()))
        .collect();
    assert_eq!(
        links,
        [
            ("A", Some("Gone"), "paragraph"),
            ("T", None, "table"),
            ("B", Some("B"), "paragraph")
        ]
    );
}

#[test]
fn trailing_gaps_of_a_series_are_kept() {
    let doc = document("<w:p/>", &[], &[]);
    let one = InsertChartSpec {
        kind: ChartKind::Line,
        series: vec![InsertChartSeries {
            name: "A".into(),
            categories: strings(&["p", "q"]),
            x_values: Vec::new(),
            values: strings(&["1", ""]),
        }],
        ..InsertChartSpec::default()
    };
    let (out, _) = apply(&doc, insert("/body/p[1]", None, one)).unwrap();
    let details = out.chart_details().unwrap();
    let series = &details[0].plots[0].series[0];
    assert_eq!(series.values, [Some(1.0), None]);
    assert_eq!(series.categories, ["p", "q"]);
}

#[test]
fn a_cache_has_as_many_points_as_it_says_and_keeps_sparse_ones_in_place() {
    const C: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    let read = |cat: &str, val: &str| {
        let part = format!(
            r#"<c:chartSpace xmlns:c="{C}"><c:chart><c:plotArea><c:lineChart><c:ser><c:cat>{cat}</c:cat><c:val><c:numRef><c:f>S!A1</c:f><c:numCache>{val}</c:numCache></c:numRef></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>"#
        );
        let chart = drawing(C, r#"<c:chart r:id="rId1"/>"#);
        let doc = document(
            &format!("<w:p><w:r>{chart}</w:r></w:p>"),
            &[("rId1", "chart", "charts/chart1.xml")],
            &[("word/charts/chart1.xml", &part)],
        );
        let mut details = doc.chart_details().unwrap();
        details[0].plots[0].series.remove(0)
    };
    let levels = r#"<c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val="3"/><c:lvl><c:pt idx="1"><c:v>in</c:v></c:pt></c:lvl><c:lvl><c:pt idx="0"><c:v>out</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef>"#;
    let sparse = r#"<c:ptCount val="4"/><c:pt idx="2"><c:v>7</c:v></c:pt>"#;
    let series = read(levels, sparse);
    assert_eq!(series.categories, ["", "in", ""]);
    assert_eq!(series.values, [None, None, Some(7.0), None]);
    // a count that is too low, absurd or absent leaves the points there are
    for count in [
        r#"<c:ptCount val="1"/>"#,
        r#"<c:ptCount val="99999999999"/>"#,
        "",
    ] {
        let val = format!(r#"{count}<c:pt idx="1"><c:v>7</c:v></c:pt>"#);
        assert_eq!(read("", &val).values, [None, Some(7.0)]);
    }
}
