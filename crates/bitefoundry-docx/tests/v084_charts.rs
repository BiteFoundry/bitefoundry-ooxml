//! v0.8.4: `DocxDocument::charts()` lists the DrawingML charts of the body and its cells with what
//! their chart parts cache, and the viewer shows one line for each.

use bitefoundry_docx::{ChartSeries, ChartSummary, DocxDocument};
use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#,
);
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// A document whose body is `body`; `charts[i]` is the part `word/charts/chart{i+1}.xml`, which
/// `rId{i+1}` points to. A `None` leaves the relationship without its part.
fn document(body: &str, charts: &[Option<&str>]) -> DocxDocument {
    let types = format!(
        r#"{HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#
    );
    let rels = |list: String| {
        format!(
            r#"{HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{list}</Relationships>"#
        )
    };
    let root = rels(format!(
        r#"<Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/>"#
    ));
    let rel = |i: usize| {
        let n = i + 1;
        format!(r#"<Relationship Id="rId{n}" Type="{REL}/chart" Target="charts/chart{n}.xml"/>"#)
    };
    let doc_rels = rels((0..charts.len()).map(rel).collect());
    let main = format!("{HEAD}<w:document {NS}><w:body>{body}</w:body></w:document>");
    let names: Vec<String> = (1..=charts.len())
        .map(|n| format!("word/charts/chart{n}.xml"))
        .collect();
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", root.as_bytes()),
        ("word/_rels/document.xml.rels", doc_rels.as_bytes()),
        ("word/document.xml", main.as_bytes()),
    ];
    for (name, xml) in names.iter().zip(charts) {
        if let Some(xml) = xml {
            parts.push((name, xml.as_bytes()));
        }
    }
    let package = OpcPackage::create(&parts).unwrap();
    let bytes = package
        .save_patched_to_bytes(&PackagePatch::default())
        .unwrap();
    DocxDocument::from_bytes(bytes, OpcConfig::default()).unwrap()
}

/// A paragraph holding `text` and a chart drawing, inline or floating, for relationship `rel`.
fn chart_para(text: &str, rel: &str, floating: bool) -> String {
    let frame = if floating { "wp:anchor" } else { "wp:inline" };
    format!(
        r#"<w:p><w:r><w:t>{text}</w:t></w:r><w:r><w:drawing><{frame}><wp:extent cx="5486400" cy="3200400"/><wp:docPr id="1" name="Chart 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="{rel}"/></a:graphicData></a:graphic></{frame}></w:drawing></w:r></w:p>"#
    )
}

/// A chart part whose `<c:chart>` holds `inner`.
fn chart_xml(inner: &str) -> String {
    format!(
        r#"{HEAD}<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>{inner}</c:chart></c:chartSpace>"#
    )
}

fn pts(count: usize, points: &[(usize, &str)]) -> String {
    let point = |(i, v): &(usize, &str)| format!(r#"<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>"#);
    let points: String = points.iter().map(point).collect();
    format!(r#"<c:ptCount val="{count}"/>{points}"#)
}

fn strings(values: &[&str]) -> Vec<String> {
    values.iter().map(|v| v.to_string()).collect()
}

fn series(name: Option<&str>, values: &[&str]) -> ChartSeries {
    ChartSeries {
        name: name.map(str::to_string),
        values: strings(values),
    }
}

/// The real chart part Excel wrote into the OPC crate's fixture workbook.
fn excel_chart() -> String {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../bitefoundry-opc/tests/fixtures/budget_excel_chart.xlsx"
    );
    let package = OpcPackage::open(path).unwrap();
    String::from_utf8(package.read_part("xl/charts/chart1.xml").unwrap()).unwrap()
}

#[test]
fn a_real_excel_chart_part_gives_its_type_title_categories_and_series() {
    let chart = excel_chart();
    let body = format!(
        "<w:p><w:r><w:t>intro</w:t></w:r></w:p>{}",
        chart_para("", "rId1", false)
    );
    let doc = document(&body, &[Some(&chart)]);
    let expected = ChartSummary {
        target: "/body/p[2]/chart[1]".into(),
        para_path: "/body/p[2]".into(),
        chart_type: "column".into(),
        title: Some("예산 요약".into()),
        width_emu: Some(5_486_400),
        height_emu: Some(3_200_400),
        categories: strings(&["서버비", "서버비", "기타"]),
        series: vec![series(Some("금액"), &["1000", "2500", "500"])],
        part_path: Some("word/charts/chart1.xml".into()),
        embedded_xlsx_path: None,
    };
    assert_eq!(doc.charts(), [expected]);
}

#[test]
fn charts_are_listed_from_floating_drawings_and_table_cells_in_document_order() {
    let line = chart_xml("<c:plotArea><c:lineChart/></c:plotArea>");
    let pie = chart_xml("<c:plotArea><c:layout/><c:pieChart/></c:plotArea>");
    let cell = format!(
        "<w:tbl><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>",
        chart_para("in a cell", "rId2", false)
    );
    let two = chart_para("", "rId1", true).replace(
        "</w:p>",
        &chart_para("", "rId2", false).replace("<w:p>", ""),
    );
    let body = format!("{two}{cell}<w:p/>");
    let doc = document(&body, &[Some(&line), Some(&pie)]);
    let seen: Vec<(&str, &str, &str)> = doc
        .charts()
        .iter()
        .map(|c| {
            (
                c.target.as_str(),
                c.para_path.as_str(),
                c.chart_type.as_str(),
            )
        })
        .collect();
    assert_eq!(
        seen,
        [
            ("/body/p[1]/chart[1]", "/body/p[1]", "line"),
            ("/body/p[1]/chart[2]", "/body/p[1]", "pie"),
            (
                "/body/tbl[1]/tr[1]/tc[1]/p[1]/chart[1]",
                "/body/tbl[1]/tr[1]/tc[1]/p[1]",
                "pie"
            ),
        ]
    );
    // the chart is not a picture: the paragraph's segments are what they were
    let bitefoundry_docx::BodyBlock::Paragraph(p) = &doc.blocks()[0] else {
        panic!("the first block is a paragraph")
    };
    assert!(p.segments.is_empty(), "{:?}", p.segments);
}

#[test]
fn the_type_names_each_plot_and_joins_several_kinds() {
    let kind = |plots: &str| {
        let xml = chart_xml(&format!(
            "<c:plotArea><c:layout/>{plots}<c:catAx/><c:valAx/><c:dateAx/><c:serAx/><c:dTable/><c:spPr/><c:extLst/></c:plotArea>"
        ));
        let doc = document(&chart_para("", "rId1", false), &[Some(&xml)]);
        doc.charts()[0].chart_type.clone()
    };
    assert_eq!(
        kind(r#"<c:barChart><c:barDir val="bar"/></c:barChart>"#),
        "bar"
    );
    assert_eq!(
        kind(r#"<c:bar3DChart><c:barDir val="col"/></c:bar3DChart>"#),
        "column"
    );
    assert_eq!(kind("<c:barChart/>"), "column");
    assert_eq!(kind("<c:barChart/><c:lineChart/>"), "column+line");
    assert_eq!(
        kind(
            r#"<c:barChart><c:barDir val="bar"/></c:barChart><c:barChart><c:barDir val="bar"/></c:barChart><c:areaChart/>"#
        ),
        "bar+area"
    );
    for plot in [
        "line3D", "ofPie", "doughnut", "area", "scatter", "pie", "stock", "radar",
    ] {
        assert_eq!(kind(&format!("<c:{plot}Chart/>")), plot);
    }
}

#[test]
fn the_title_is_the_charts_own_and_values_sit_at_their_point_index() {
    let name = format!(
        "<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>{}</c:strCache></c:strRef></c:tx>",
        pts(1, &[(0, "Q1 &amp; Q2")])
    );
    let cat = format!(
        "<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$5</c:f><c:strCache>{}</c:strCache></c:strRef></c:cat>",
        pts(4, &[(0, "a"), (1, "b"), (2, "c"), (3, "d")])
    );
    // the second point is missing, and the points are not written in order
    let val = format!(
        "<c:val><c:numRef><c:f>Sheet1!$B$2:$B$5</c:f><c:numCache><c:formatCode>General</c:formatCode>{}</c:numCache></c:numRef></c:val>",
        pts(4, &[(3, "40"), (0, "10"), (2, "30")])
    );
    let literal = format!(
        "<c:ser><c:idx val=\"1\"/><c:tx><c:v>typed</c:v></c:tx><c:val><c:numLit>{}</c:numLit></c:val></c:ser>",
        pts(2, &[(0, "1.5"), (1, "2.5")])
    );
    let title = format!(
        "<c:title><c:tx><c:strRef><c:f>Sheet1!$A$1</c:f><c:strCache>{}</c:strCache></c:strRef></c:tx></c:title>",
        pts(1, &[(0, "From a cell")])
    );
    let axis_title = "<c:catAx><c:title><c:tx><c:rich><a:p><a:r><a:t>Months</a:t></a:r></a:p></c:rich></c:tx></c:title></c:catAx>";
    let xml = chart_xml(&format!(
        "{title}<c:plotArea><c:lineChart><c:ser><c:idx val=\"0\"/>{name}{cat}{val}</c:ser>{literal}</c:lineChart>{axis_title}</c:plotArea>"
    ));
    let doc = document(&chart_para("", "rId1", false), &[Some(&xml)]);
    let chart = &doc.charts()[0];
    assert_eq!(chart.title.as_deref(), Some("From a cell"));
    assert_eq!(chart.categories, strings(&["a", "b", "c", "d"]));
    assert_eq!(
        chart.series,
        [
            series(Some("Q1 & Q2"), &["10", "", "30", "40"]),
            series(Some("typed"), &["1.5", "2.5"]),
        ]
    );

    // an axis title alone is not the chart's title
    let untitled = chart_xml(&format!(
        "<c:plotArea><c:lineChart/>{axis_title}</c:plotArea>"
    ));
    let doc = document(&chart_para("", "rId1", false), &[Some(&untitled)]);
    assert_eq!(doc.charts()[0].title, None);
}

#[test]
fn scatter_points_and_multi_level_categories() {
    let scatter = chart_xml(&format!(
        "<c:plotArea><c:scatterChart><c:ser><c:xVal><c:numRef><c:f>S!$A$1:$A$2</c:f><c:numCache>{}</c:numCache></c:numRef></c:xVal><c:yVal><c:numRef><c:f>S!$B$1:$B$2</c:f><c:numCache>{}</c:numCache></c:numRef></c:yVal></c:ser></c:scatterChart></c:plotArea>",
        pts(2, &[(0, "1"), (1, "2")]),
        pts(2, &[(0, "0.5"), (1, "0.25")]),
    ));
    let levels = chart_xml(&format!(
        "<c:plotArea><c:barChart><c:ser><c:cat><c:multiLvlStrRef><c:f>S!$A$1:$B$3</c:f><c:multiLvlStrCache><c:ptCount val=\"3\"/><c:lvl>{}</c:lvl><c:lvl>{}</c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat><c:val><c:numLit>{}</c:numLit></c:val></c:ser></c:barChart></c:plotArea>",
        r#"<c:pt idx="0"><c:v>Jan</c:v></c:pt><c:pt idx="1"><c:v>Feb</c:v></c:pt><c:pt idx="2"><c:v>Mar</c:v></c:pt>"#,
        r#"<c:pt idx="0"><c:v>2025</c:v></c:pt>"#,
        pts(3, &[(0, "7"), (1, "8"), (2, "9")]),
    ));
    let body = format!(
        "{}{}",
        chart_para("", "rId1", false),
        chart_para("", "rId2", false)
    );
    let doc = document(&body, &[Some(&scatter), Some(&levels)]);
    let [scatter, levels] = doc.charts() else {
        panic!("two charts, got {:?}", doc.charts())
    };
    assert_eq!(scatter.chart_type, "scatter");
    assert_eq!(scatter.categories, strings(&["1", "2"]));
    assert_eq!(scatter.series, [series(None, &["0.5", "0.25"])]);
    assert_eq!(levels.categories, strings(&["Jan", "Feb", "Mar"]));
    assert_eq!(levels.series, [series(None, &["7", "8", "9"])]);
}

#[test]
fn a_document_whose_chart_part_is_missing_still_opens() {
    let doc = document(&chart_para("text", "rId1", false), &[None]);
    let [chart] = doc.charts() else {
        panic!("one chart, got {:?}", doc.charts())
    };
    assert_eq!(chart.para_path, "/body/p[1]");
    assert_eq!(chart.chart_type, "");
    assert_eq!(chart.title, None);
    assert!(chart.categories.is_empty() && chart.series.is_empty());
    // so does one whose drawing names a relationship the part does not have
    let doc = document(&chart_para("text", "rId9", false), &[]);
    assert_eq!(doc.charts().len(), 1);
    assert_eq!(doc.charts()[0].chart_type, "");
}

#[cfg(feature = "tui")]
#[test]
fn the_viewer_shows_one_line_for_each_chart_after_its_paragraph() {
    use bitefoundry_docx::tui::{DocViewState, DocViewer};
    use ratatui::backend::TestBackend;
    use ratatui::Terminal;

    let untitled = chart_xml("<c:plotArea><c:pieChart><c:ser/><c:ser/></c:pieChart></c:plotArea>");
    let body = format!(
        "{}{}",
        chart_para("Budget", "rId1", false),
        chart_para("", "rId2", false)
    );
    let doc = document(&body, &[Some(&excel_chart()), Some(&untitled)]);
    let theme = bitefoundry_theme::ThemeTokens::default();
    let mut terminal = Terminal::new(TestBackend::new(60, 8)).unwrap();
    let mut state = DocViewState::default();
    terminal
        .draw(|f| {
            let viewer = DocViewer::new(doc.blocks(), &theme).charts(doc.charts());
            f.render_stateful_widget(viewer, f.area(), &mut state)
        })
        .unwrap();
    let buf = terminal.backend().buffer();
    let line = |y: u16| -> String {
        let cells = (0..60).map(|x| buf[(x, y)].symbol());
        cells.collect::<String>().replace(' ', "")
    };
    assert_eq!(line(0), "Budget");
    assert_eq!(line(1), "[chart:예산요약(column,1series)]");
    assert_eq!(line(2), "");
    assert_eq!(line(3), "[chart:(pie,2series)]");
}
