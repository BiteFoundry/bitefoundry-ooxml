use bitefoundry_opc::{rels_path_for, resolve_rel_target};
use bitefoundry_pptx::{
    charts::*, fill::*, notes_comments::*, sanitize::sanitize, slide_ops::*, tables::*,
    xml_util::*, *,
};
use std::collections::BTreeMap;
const MAIN: &str = "ppt/presentation.xml";
const S: &str = "ppt/slides/slide1.xml";
const S2: &str = "ppt/slides/slide2.xml";
const LAYOUT: &str = "ppt/slideLayouts/slideLayout5.xml";
fn text(s: &str) -> TextBody {
    TextBody {
        paragraphs: vec![TextParagraph {
            runs: vec![TextRun {
                text: s.into(),
                ..Default::default()
            }],
            ..Default::default()
        }],
        ..Default::default()
    }
}
fn table() -> TableData {
    TableData {
        rows: vec![
            TableRow {
                height_emu: 200000,
                cells: vec![TableCell::default(); 3]
            };
            3
        ],
        cols_emu: vec![100000; 3],
        first_row: true,
        first_col: true,
        last_row: true,
        last_col: true,
        band_row: true,
        band_col: true,
        ..Default::default()
    }
}
fn reopen(d: &PptxDeck, w: WorkingParts<'_>) -> Result<PptxDeck> {
    for name in w
        .part_names()
        .iter()
        .filter(|p| p.ends_with(".xml") || p.ends_with(".rels"))
    {
        scan(&w.read_utf8(name)?, None)?;
        if let Some(src) = bitefoundry_opc::rels_source(name) {
            assert!(src.is_empty() || w.has_part(&src));
            for r in w.read_rels(&src)?.into_iter().filter(|r| !r.is_external()) {
                let dst = resolve_rel_target(&src, &r.target)?;
                assert!(w.has_part(&dst), "{src} -> {dst}");
            }
        }
    }
    let patch = w.into_patch_and_replay(false)?.0;
    PptxDeck::from_bytes(d.save_patched_to_bytes(&patch)?, Default::default())
}
fn target(w: &WorkingParts<'_>, src: &str, kind: &str) -> String {
    let r = w
        .read_rels(src)
        .unwrap()
        .into_iter()
        .find(|r| r.rel_type == kind)
        .unwrap();
    resolve_rel_target(src, &r.target).unwrap()
}
fn add_xml(w: &mut WorkingParts<'_>, part: &str, end: &str, content: &str) {
    let mut xml = w.read_utf8(part).unwrap();
    xml.insert_str(xml.rfind(end).unwrap(), content);
    w.stage(part, xml);
}
#[test]
fn rectangular_merge_promotions_and_styles() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let mut t = table();
    t.rows[0].cells[0].text = text("A & B");
    merge_cells(&mut t, 0, 0, 2, 2)?;
    assert!(merge_cells(&mut t, 1, 1, 2, 2).is_err());
    insert_row(&mut t, 1, 44)?;
    insert_col(&mut t, 1, 12)?;
    validate_table_grid(&t)?;
    assert_eq!(t.rows[0].cells[1].row_span, 3);
    assert_eq!(t.rows[2].cells[0].grid_span, 3);
    delete_row(&mut t, 0)?;
    delete_col(&mut t, 0)?;
    assert_eq!(t.rows[0].cells[0].text, text("A & B"));
    let id = set_table(&mut w, S, None, None, &t)?;
    let (_, mut t) = read_tables(&w, S)?.remove(0);
    validate_table_grid(&t)?;
    assert!(t.rows[1].cells[1].h_merge && t.rows[1].cells[1].v_merge);
    t.rows[1].cells[1].h_merge = false;
    assert!(validate_table_grid(&t).is_err());
    t.rows[1].cells[1].h_merge = true;
    unmerge_cells(&mut t, 1, 1)?;
    let mut styles =
        format!(r#"<a:tblStyleLst xmlns:a="{NS_DML}" def="X"><a:tblStyle styleId="X">"#);
    for key in [
        "wholeTbl", "band1H", "band1V", "lastCol", "firstCol", "lastRow", "seCell", "swCell",
        "firstRow", "neCell", "nwCell",
    ] {
        styles += &format!(
            r#"<a:{key}><a:tcStyle><a:fill><a:solidFill><a:schemeClr val="{key}"/></a:solidFill></a:fill></a:tcStyle></a:{key}>"#
        );
    }
    let set = parse_table_styles(&(styles + "</a:tblStyle></a:tblStyleLst>"))?;
    for (r, c, key) in [
        (0, 0, "nwCell"),
        (0, 2, "neCell"),
        (1, 1, "band1V"),
        (2, 0, "swCell"),
        (2, 2, "seCell"),
        (1, 0, "firstCol"),
        (0, 1, "firstRow"),
    ] {
        assert_eq!(
            resolve_cell_style(&set, &t, r, c).fill,
            FillSpec::Solid(ColorSpec::Scheme(key.into(), vec![]))
        );
    }
    t.rows[0].cells[0].fill = FillSpec::None;
    t.rows[0].cells[0].borders.insert(
        "lnT".into(),
        LineSpec {
            width_emu: Some(10),
            ..Default::default()
        },
    );
    set_table(&mut w, S, Some(id), None, &t)?;
    let d = reopen(&d, w)?;
    let tables = read_tables(&WorkingParts::new(d.package()), S)?;
    assert_eq!(tables.len(), 1);
    let style = resolve_cell_style(&set, &tables[0].1, 0, 0);
    assert_eq!(style.fill, FillSpec::None);
    assert_eq!(style.borders["lnT"].width_emu, Some(10));
    Ok(())
}
fn payload(kind: ChartKind, n: u8) -> ChartEditPayload {
    ChartEditPayload {
        kind: Some(kind),
        title: Some("Chart <1>".into()),
        series: Some(vec![ChartSeriesData {
            name: "Revenue & tax".into(),
            categories: if kind == ChartKind::Scatter {
                vec![]
            } else {
                vec!["Jan".into(), "Feb".into(), "Mar".into()]
            },
            values: vec![Some(2.), None, Some(f64::from(n))],
            x_values: if kind == ChartKind::Scatter {
                vec![Some(3.), Some(6.), Some(7.)]
            } else {
                vec![]
            },
            color: Some(ColorSpec::Scheme(
                "accent1".into(),
                vec![ColorTransform::Tint(50000)],
            )),
            ..Default::default()
        }]),
        workbook_bytes: Some(vec![n; 10]),
        ..Default::default()
    }
}
const CHART_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";

fn chart_kind(kind: ChartKind) -> ChartEditPayload {
    ChartEditPayload {
        kind: Some(kind),
        ..Default::default()
    }
}

#[test]
fn chart_sparse_budget_and_leaf_labels() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let path = "ppt/charts/chart1.xml";
    let plot = |content: &str| {
        format!(
            r#"<chartSpace xmlns="{CHART_NS}"><chart><plotArea>{content}</plotArea></chart></chartSpace>"#
        )
    };
    for content in [
        r#"<barChart><ser><val><numLit><ptCount val="1048576"/></numLit></val></ser></barChart>"#,
        r#"<barChart><ser><cat><strLit><pt idx="65536"><v>x</v></pt></strLit></cat></ser></barChart>"#,
        r#"<barChart><ser><val><numLit><pt idx="18446744073709551616"/></numLit></val></ser></barChart>"#,
        r#"<barChart><ser><val><numLit><ptCount val="32768"/></numLit></val></ser><ser><val><numLit><pt idx="32768"/></numLit></val></ser></barChart>"#,
        r#"<barChart><ser><cat><strLit><ptCount val="65536"/></strLit></cat></ser></barChart><lineChart><ser><val><numLit><pt idx="0"/></numLit></val></ser></lineChart>"#,
    ] {
        w.stage(path, plot(content));
        assert!(
            matches!(
                parse_chart(&w, path, 2, "rId1"),
                Err(PptxError::InvalidPptx(_))
            ),
            "{content}"
        );
    }
    w.stage(
        path,
        plot(
            r#"<barChart><ser><cat><multiLvlStrRef><f>S!A1:B3</f><multiLvlStrCache>
        <ptCount val="3"/><lvl><pt idx="0"><v>Jan</v></pt><pt idx="2"><v>Mar</v></pt></lvl>
        <lvl><pt idx="0"><v>Q1</v></pt></lvl></multiLvlStrCache></multiLvlStrRef></cat>
        <val><numLit><ptCount val="65533"/><pt idx="65532"><v>7</v></pt></numLit></val>
        </ser></barChart>"#,
        ),
    );
    let c = parse_chart(&w, path, 2, "rId1")?;
    assert_eq!(c.series[0].categories, ["Jan", "", "Mar"]);
    assert_eq!(c.series[0].values.len(), 65533);
    assert_eq!(c.series[0].values[65532], Some(7.));
    Ok(())
}

#[test]
fn chart_default_namespace_conversion_changes_only_element_names() -> Result<()> {
    use ChartKind::*;
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let id = Some(upsert_chart(&mut w, S, None, None, &chart_kind(Col))?);
    let path = target(&w, S, REL_CHART);
    w.stage(&path,format!(r#"<chartSpace xmlns="{CHART_NS}"><chart><plotArea>
        <barChart xmlns:z="urn:test" z:keep="1"><barDir val="col"/><ser><idx val="0"/><order val="0"/>
        <invertIfNegative val="1"/><trendline/><errBars/>
        <cat><strRef><f>strRef!$A$1:$A$3</f><strCache><ptCount val="3"/><pt idx="0"><v>2</v></pt></strCache></strRef></cat>
        <val z:key="val"><numRef><f>val!$B$1:$B$3</f><numCache><ptCount val="3"/><pt idx="2"><v>5</v></pt></numCache></numRef></val>
        <extLst><z:val>strCache</z:val></extLst></ser><extLst><z:keep/></extLst></barChart>
        </plotArea></chart></chartSpace>"#));
    upsert_chart(&mut w, S, id, None, &chart_kind(Scatter))?;
    let xml = w.read_utf8(&path)?;
    assert_eq!(xml.matches(r#"<ptCount val="3"/>"#).count(), 2);
    assert!(xml.contains(r#"<yVal z:key="val"><numRef><f>val!$B$1:$B$3</f>"#));
    assert!(xml.contains("<xVal><numRef><f>strRef!$A$1:$A$3</f><numCache>"));
    assert!(xml.contains("<z:val>strCache</z:val>"));
    assert!(xml.contains("<extLst><z:keep/></extLst>"));
    assert!(!xml.contains("invertIfNegative"));
    let scatter = read_charts(&w, S)?.remove(0);
    assert_eq!(scatter.series[0].x_values, [Some(2.), None, None]);
    assert_eq!(scatter.series[0].values, [None, None, Some(5.)]);
    add_xml(&mut w, &path, "</ser>", "<smooth/>");
    upsert_chart(&mut w, S, id, None, &chart_kind(Pie))?;
    let xml = w.read_utf8(&path)?;
    for tag in [
        "smooth",
        "trendline",
        "errBars",
        "axId",
        "valAx",
        "xVal",
        "yVal",
    ] {
        assert!(!xml.contains(tag), "{tag}");
    }
    add_xml(&mut w, &path, "</ser>", "<explosion/>");
    upsert_chart(&mut w, S, id, None, &chart_kind(Area))?;
    assert!(!w.read_utf8(&path)?.contains("explosion"));
    let d = reopen(&d, w)?;
    let a = read_charts(&WorkingParts::new(d.package()), S)?.remove(0);
    assert_eq!(a.series[0].categories, ["2", "", ""]);
    assert_eq!(a.series[0].values, scatter.series[0].values);
    Ok(())
}

#[test]
fn chart_combo_keeps_shared_and_secondary_axes() -> Result<()> {
    use ChartKind::*;
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let id = Some(upsert_chart(&mut w, S, None, None, &chart_kind(Col))?);
    let path = target(&w, S, REL_CHART);
    let shared = r#"<ch:lineChart><ch:axId val="1"/><ch:axId val="2"/></ch:lineChart>"#;
    let secondary = r#"<ch:lineChart><ch:axId val="3"/><ch:axId val="4"/></ch:lineChart>"#;
    let primary_axes = r#"<ch:catAx><ch:axId val="1"/><ch:axPos val="b"/><ch:crossAx val="2"/></ch:catAx><ch:valAx><ch:axId val="2"/><ch:axPos val="l"/><ch:crossAx val="1"/></ch:valAx>"#;
    let secondary_axes = r#"<ch:dateAx><ch:axId val="3"/><ch:axPos val="t"/><ch:crossAx val="4"/></ch:dateAx><ch:valAx><ch:axId val="4"/><ch:axPos val="r"/><ch:crossAx val="3"/></ch:valAx>"#;
    let fixture = |line: &str| {
        format!(
            r#"<ch:chartSpace xmlns:ch="{CHART_NS}" xmlns:c="urn:wrong" xmlns:a="urn:wrong"><ch:chart><ch:plotArea>
        <ch:barChart><ch:barDir val="col"/><ch:axId val="1"/><ch:axId val="2"/></ch:barChart>
        {line}{secondary}{primary_axes}{secondary_axes}<ch:extLst/></ch:plotArea></ch:chart></ch:chartSpace>"#
        )
    };
    w.stage(&path, fixture(shared));
    upsert_chart(&mut w, S, id, None, &chart_kind(Area))?;
    let xml = w.read_utf8(&path)?;
    let root = parse(&xml)?;
    assert_eq!(root.namespaces["c"], CHART_NS);
    assert_eq!(root.namespaces["a"], NS_DML);
    assert!(xml.contains(r#"<c:axId val="1"/><c:axId val="2"/></ch:areaChart>"#));
    assert!(!xml.contains("<c:valAx>"));
    upsert_chart(&mut w, S, id, None, &chart_kind(Scatter))?;
    let xml = w.read_utf8(&path)?;
    for raw in [shared, secondary, primary_axes, secondary_axes] {
        assert!(xml.contains(raw), "{raw}");
    }
    assert!(xml.contains(r#"<c:axId val="5"/><c:axId val="6"/></ch:scatterChart>"#));
    assert_eq!(xml.matches("<c:valAx>").count(), 2);
    assert!(xml.contains(r#"<c:crossAx val="5"/>"#));
    assert!(xml.contains(r#"<c:crossAx val="6"/>"#));
    assert!(xml.rfind("</ch:lineChart>").unwrap() < xml.find("<c:valAx>").unwrap());
    upsert_chart(&mut w, S, id, None, &chart_kind(Pie))?;
    let xml = w.read_utf8(&path)?;
    assert!(!xml.contains("<c:valAx>"));
    assert!(xml.contains(primary_axes) && xml.contains(secondary_axes));
    // Only the category axis is shared, but it still crosses the original value axis.
    let partial = r#"<ch:lineChart><ch:axId val="1"/><ch:axId val="4"/></ch:lineChart>"#;
    w.stage(&path, fixture(partial));
    upsert_chart(&mut w, S, id, None, &chart_kind(Pie))?;
    let xml = w.read_utf8(&path)?;
    assert!(xml.contains(partial) && xml.contains(primary_axes));
    w.stage(&path, fixture(""));
    upsert_chart(&mut w, S, id, None, &payload(Doughnut, 1))?;
    let xml = w.read_utf8(&path)?;
    assert!(!xml.contains(primary_axes));
    assert!(xml.contains(secondary) && xml.contains(secondary_axes));
    upsert_chart(&mut w, S, id, None, &chart_kind(Line))?;
    let xml = w.read_utf8(&path)?;
    assert!(xml.contains(r#"<c:axId val="3"/><c:axId val="4"/></ch:lineChart>"#));
    assert!(xml.contains(secondary_axes));
    w.stage(
        &path,
        format!(
            r#"<ch:chartSpace xmlns:ch="{CHART_NS}"><ch:chart><ch:plotArea>
        <ch:pieChart xmlns:z="urn:test" z:keep="1"/>{secondary}{secondary_axes}
        </ch:plotArea></ch:chart></ch:chartSpace>"#
        ),
    );
    upsert_chart(&mut w, S, id, None, &chart_kind(Bar))?;
    let xml = w.read_utf8(&path)?;
    assert!(xml.contains(r#"<ch:barChart xmlns:z="urn:test" z:keep="1">"#));
    assert!(xml.contains(r#"<c:axId val="1"/><c:axId val="2"/></ch:barChart>"#));
    assert!(xml.contains(r#"<c:axPos val="l"/><c:crossAx val="2"/></c:catAx>"#));
    reopen(&d, w)?;
    Ok(())
}

#[test]
fn chart_unsupported_siblings_and_direct_edit_guards() -> Result<()> {
    use ChartKind::*;
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let id = upsert_chart(&mut w, S, None, None, &chart_kind(Bar))?;
    let other = upsert_chart(&mut w, S, None, None, &chart_kind(Col))?;
    let charts = read_charts(&w, S)?;
    let path = &charts[1].part_path;
    // Families without a ChartKind stay discoverable; the last one is staged
    // for the edit guards below.
    for (family, kind) in [
        ("pie3DChart", Pie3D),
        ("line3DChart", Line3D),
        ("area3DChart", Area3D),
        ("ofPieChart", OfPie),
        ("radarChart", Radar),
        ("bubbleChart", Bubble),
        ("stockChart", Stock),
        ("bar3DChart", Bar3D),
        ("surfaceChart", Unsupported),
        ("surface3DChart", Unsupported),
    ] {
        w.stage(path,format!(r#"<chartSpace xmlns="{CHART_NS}"><chart><plotArea><{family}/></plotArea></chart></chartSpace>"#));
        let summary = read_charts(&w, S)?.pop().unwrap();
        assert_eq!(summary.kind, kind);
        let raw = (kind == Unsupported).then_some(family);
        assert_eq!(summary.raw_family.as_deref(), raw);
    }
    let ex = "ppt/charts/chartEx1.xml";
    let rid = w.ensure_rel(
        S,
        "http://schemas.microsoft.com/office/2014/relationships/chartEx",
        "../charts/chartEx1.xml",
        false,
    )?;
    w.stage(
        ex,
        format!(r#"<cx:chartSpace xmlns:cx="{NS_CHART_EX}"><cx:chart/></cx:chartSpace>"#),
    );
    add_xml(
        &mut w,
        S,
        "</p:spTree>",
        &format!(
            r#"<mc:AlternateContent xmlns:mc="{NS_MC}"><mc:Choice Requires="cx" xmlns:cx="{NS_CHART_EX}">
        <p:graphicFrame xmlns:r="{NS_REL}" xmlns:a="{NS_DML}"><p:nvGraphicFramePr><p:cNvPr id="99"/></p:nvGraphicFramePr>
        <a:graphic><a:graphicData uri="{NS_CHART_EX}"><cx:chart r:id="{rid}"/></a:graphicData></a:graphic></p:graphicFrame>
        </mc:Choice><mc:Fallback/></mc:AlternateContent>"#
        ),
    );
    let summaries = read_charts(&w, S)?;
    assert_eq!(summaries.len(), 3);
    assert_eq!(summaries[2].kind, Unsupported);
    assert_eq!(summaries[2].raw_family.as_deref(), Some("chartEx"));
    let before = (w.read(S)?, w.read(path)?, w.read(ex)?);
    for target in [Some(id), None] {
        assert!(matches!(
            upsert_chart(&mut w, S, target, None, &chart_kind(Unsupported)),
            Err(PptxError::Unsupported(_))
        ));
    }
    for target in [other, 99] {
        assert!(matches!(
            upsert_chart(&mut w, S, Some(target), None, &chart_kind(Line)),
            Err(PptxError::Unsupported(_))
        ));
    }
    upsert_chart(&mut w, S, Some(id), None, &payload(Bar, 3))?;
    assert_eq!(read_charts(&w, S)?[0].series[0].values[2], Some(3.));
    assert_eq!(before, (w.read(S)?, w.read(path)?, w.read(ex)?));
    // An unreadable sibling would still break a slide-wide lookup.
    w.stage(path, "<broken>");
    assert!(read_charts(&w, S).is_err());
    upsert_chart(&mut w, S, Some(id), None, &chart_kind(Line))?;
    assert_eq!(
        parse_chart(&w, &charts[0].part_path, id, &charts[0].rel_id)?.kind,
        Line
    );
    Ok(())
}

#[test]
fn chart_series_distinguish_fill_and_stroke() -> Result<()> {
    use ChartKind::*;
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let fill = r#"<a:solidFill><a:srgbClr val="112233"/></a:solidFill>"#;
    let stroke = r#"<a:ln w="100"><a:solidFill><a:srgbClr val="445566"/></a:solidFill></a:ln>"#;
    for kind in [Bar, Col, Area, Pie, Doughnut, Line, Scatter] {
        let p = payload(kind, 7);
        let id = upsert_chart(&mut w, S, None, None, &p)?;
        let summary = read_charts(&w, S)?.pop().unwrap();
        let path = &summary.part_path;
        let xml = w.read_utf8(path)?;
        let line = matches!(kind, Line | Scatter);
        for both in [true, false] {
            let mut fixture = xml.clone();
            let start = fixture.find("<c:spPr>").unwrap() + "<c:spPr>".len();
            let end = fixture.find("</c:spPr>").unwrap();
            let keep = if line { fill } else { stroke };
            let props = if both {
                format!("{fill}{stroke}")
            } else {
                keep.into()
            };
            fixture.replace_range(start..end, &props);
            w.stage(path, fixture);
            let summary = read_charts(&w, S)?.pop().unwrap();
            let expected = if line {
                [0x44, 0x55, 0x66]
            } else {
                [0x11, 0x22, 0x33]
            };
            assert_eq!(
                summary.series[0].color,
                both.then_some(ColorSpec::Srgb(expected, vec![]))
            );
            upsert_chart(&mut w, S, Some(id), None, &p)?;
            let edited = w.read_utf8(path)?;
            assert!(edited.contains(keep));
            assert_eq!(edited.matches("<a:solidFill>").count(), 2);
            if both || !line {
                assert!(edited.contains(r#"<a:ln w="100">"#));
            }
            assert_eq!(
                read_charts(&w, S)?.pop().unwrap().series,
                *p.series.as_ref().unwrap()
            );
        }
    }
    reopen(&d, w)?;
    Ok(())
}

#[test]
fn chart_finite_values_multiline_title_and_frame_update() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let mut p = payload(ChartKind::Scatter, 4);
    let s = &mut p.series.as_mut().unwrap()[0];
    s.x_values = vec![Some(f64::NEG_INFINITY), Some(4.), Some(f64::NAN)];
    s.values = vec![Some(f64::INFINITY), Some(f64::NAN), Some(7.)];
    let id = upsert_chart(&mut w, S, None, None, &p)?;
    let path = target(&w, S, REL_CHART);
    let xml = w.read_utf8(&path)?;
    assert!(!xml.contains("NaN") && !xml.contains("inf"));
    let c = read_charts(&w, S)?.remove(0);
    assert_eq!(c.series[0].values, [None, None, Some(7.)]);
    assert_eq!(c.series[0].x_values, [None, Some(4.), None]);
    let xml = xml
        .replace("<c:v>7</c:v>", "<c:v>NaN</c:v>")
        .replace(
            "</a:r></a:p>",
            "</a:r><a:r><a:t>!</a:t></a:r></a:p><a:p><a:r><a:t>Second</a:t></a:r></a:p>",
        )
        .replace("</c:title>", "<c:txPr><a:p/></c:txPr></c:title>");
    w.stage(&path, xml);
    let c = read_charts(&w, S)?.remove(0);
    assert_eq!(c.title.as_deref(), Some("Chart <1>!\nSecond"));
    assert_eq!(c.series[0].values, [None, None, None]);
    let x = Transform2D {
        off_x: 42,
        off_y: 77,
        ext_cx: 888,
        ext_cy: 999,
        rot_60k: 90000,
        flip_h: true,
        flip_v: false,
    };
    upsert_chart(&mut w, S, Some(id), Some(x), &p)?;
    let xml = w.read_utf8(&path)?;
    assert!(!xml.contains("NaN") && !xml.contains("inf"));
    let d = reopen(&d, w)?;
    let summary = read_charts(&WorkingParts::new(d.package()), S)?.remove(0);
    assert_eq!(summary.title, p.title);
    let shape = d.shapes(256)?.into_iter().find(|s| s.id == id).unwrap();
    assert_eq!(shape.raw_xfrm, Some(x));
    Ok(())
}

#[test]
fn chart_families_and_workbook_sync() -> Result<()> {
    use ChartKind::*;
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    for kind in [Bar, Col, Area, Line, Pie, Doughnut, Scatter] {
        let p = payload(kind, 4);
        let id = upsert_chart(&mut w, S, None, None, &p)?;
        let c = read_charts(&w, S)?.pop().unwrap();
        assert_eq!(c.shape_id, id);
        assert_eq!(c.kind, kind);
        assert_eq!(c.title, p.title);
        assert_eq!(c.series, p.series.unwrap());
        assert!(!c.external_data);
    }
    let d = reopen(&d, w)?;
    let mut w = WorkingParts::new(d.package());
    let c = &read_charts(&w, S)?[0];
    let book = c.workbook_part.as_ref().unwrap();
    let id = Some(c.shape_id);
    let title = ChartEditPayload {
        title: Some("New & changed".into()),
        style: Some(4),
        ..Default::default()
    };
    upsert_chart(&mut w, S, id, None, &title)?;
    assert_eq!(read_charts(&w, S)?[0].title, title.title);
    assert_eq!(w.read(book)?, vec![4; 10]);
    let prev = w.read(&c.part_path)?;
    let mut p = payload(Bar, 11);
    p.workbook_bytes = None;
    assert!(matches!(
        upsert_chart(&mut w, S, id, None, &p),
        Err(PptxError::ChartExternalData(_))
    ));
    assert_eq!(prev, w.read(&c.part_path)?);
    let p = payload(Bar, 11);
    upsert_chart(&mut w, S, id, None, &p)?;
    assert_eq!(read_charts(&w, S)?[0].series, p.series.unwrap());
    assert_eq!(w.read(book)?, vec![11; 10]);
    assert!(w.read_utf8(&c.part_path)?.contains("Sheet1!$B$2:$B$4"));
    let xml = w.read_utf8(&c.part_path)?;
    for formula in [
        "Other!$B$2:$B$4",
        "Sheet1!$B$2:$C$4",
        "Sheet1!XFE2",
        "SUM(A3:A6)",
    ] {
        w.stage(&c.part_path, xml.replace("Sheet1!$B$2:$B$4", formula));
        assert!(matches!(
            upsert_chart(&mut w, S, id, None, &payload(Bar, 6)),
            Err(PptxError::ChartExternalData(_))
        ));
    }
    w.stage(&c.part_path, xml);
    let rel = rels_path_for(&c.part_path);
    w.stage(
        &rel,
        w.read_utf8(&rel)?
            .replace(" Target=", r#" TargetMode="External" Target="#),
    );
    assert!(read_charts(&w, S)?[0].external_data);
    assert!(matches!(
        upsert_chart(&mut w, S, id, None, &payload(Bar, 6)),
        Err(PptxError::ChartExternalData(_))
    ));
    assert_eq!(w.read(book)?, vec![11; 10]);
    Ok(())
}
#[test]
fn copy_on_write_and_chart_deletion() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let id = upsert_chart(&mut w, S, None, None, &payload(ChartKind::Line, 4))?;
    add_slide(&mut w, MAIN, 1, LAYOUT)?;
    w.stage(S2, w.read(S)?);
    w.stage(&rels_path_for(S2), w.read(&rels_path_for(S))?);
    let first = read_charts(&w, S)?.remove(0);
    upsert_chart(
        &mut w,
        S2,
        Some(id),
        None,
        &ChartEditPayload {
            title: Some("Only second".into()),
            ..Default::default()
        },
    )?;
    let copy = read_charts(&w, S2)?.remove(0);
    assert_ne!(first.part_path, copy.part_path);
    assert_eq!(first.workbook_part, copy.workbook_part);
    upsert_chart(&mut w, S2, Some(id), None, &payload(ChartKind::Line, 8))?;
    let second = read_charts(&w, S2)?.remove(0);
    assert_ne!(first.workbook_part, second.workbook_part);
    assert_eq!(read_charts(&w, S)?[0], first);
    assert_eq!(w.read(first.workbook_part.as_ref().unwrap())?, vec![4; 10]);
    delete_chart(&mut w, S2, id)?;
    assert!(!w.has_part(&second.part_path));
    assert!(!w.has_part(&second.workbook_part.unwrap()));
    assert!(w.has_part(&first.part_path));
    assert!(!w
        .read_utf8(overlay::CONTENT_TYPES)?
        .contains(&second.part_path));
    Ok(())
}
#[test]
fn notes_match_only_explicit_body() -> Result<()> {
    let d = PptxDeck::from_bytes(
        include_bytes!("../../bitefoundry-opc/tests/fixtures/deck_kr.pptx").to_vec(),
        Default::default(),
    )?;
    let mut w = WorkingParts::new(d.package());
    let path = "ppt/notesSlides/notesSlide1.xml";
    let slide = target(&w, path, REL_SLIDE);
    let original = read_notes(&w, &slide)?.unwrap();
    assert_eq!(
        original.body.paragraphs[0].runs[0].text,
        "발표자 메모: Q4 실적 하이라이트"
    );
    w.stage(path, w.read_utf8(path)?.replace("idx=\"0\"", "idx=\"1\""));
    set_notes(&mut w, &slide, &text("edited"))?;
    assert!(w.read_utf8(path)?.contains("Slide Image Placeholder"));
    assert_eq!(
        read_notes(&w, &slide)?.unwrap().body.paragraphs[0].runs[0].text,
        "edited"
    );
    clear_notes(&mut w, &slide)?;
    assert!(!w.read_utf8(path)?.contains("edited"));
    Ok(())
}

fn legacy(w: &mut WorkingParts<'_>) -> Result<()> {
    let path = "ppt/comments/comment1.xml";
    w.ensure_rel(S, REL_COMMENTS_LEGACY, "../comments/comment1.xml", false)?;
    w.ensure_rel(
        MAIN,
        REL_COMMENT_AUTHORS_LEGACY,
        "commentAuthors.xml",
        false,
    )?;
    w.stage("ppt/commentAuthors.xml",format!(r#"<p:cmAuthorLst xmlns:p="{NS_PML}"><p:cmAuthor id="0" name="Lee" lastIdx="1" initials="L" clrIdx="0"/></p:cmAuthorLst>"#));
    w.stage(path,format!(r#"<p:cmLst xmlns:p="{NS_PML}"><p:cm authorId="0" idx="1"><p:pos x="2" y="4"/><p:text>Old</p:text></p:cm></p:cmLst>"#));
    w.ensure_ct_override(
        path,
        "application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
    )
}
#[test]
fn native_comment_threads() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    legacy(&mut w)?;
    let old = add_comment(&mut w, S, "Lee", "Two", &CommentAnchor::Pos(3, 4))?;
    assert_eq!(read_comments(&w, S)?[1].format, CommentFormat::Legacy);
    assert!(!w.has_part("ppt/authors.xml"));
    assert!(matches!(
        reply_comment(&mut w, S, &old, "A", "No"),
        Err(PptxError::Unsupported(_))
    ));
    assert!(matches!(
        resolve_comment(&mut w, S, &old, true),
        Err(PptxError::Unsupported(_))
    ));
    w.ensure_rel(MAIN, REL_AUTHORS_MODERN, "authors.xml", false)?;
    w.stage(
        "ppt/authors.xml",
        format!(r#"<p188:authorLst xmlns:p188="{NS_P188}"/>"#),
    );
    let anchor = CommentAnchor::TextRange {
        shape_id: 7,
        start: 2,
        end: 8,
    };
    let id = add_comment(&mut w, S, "Kim", "Hi & bye", &anchor)?;
    let reply = reply_comment(&mut w, S, &id, "Park", "Reply")?;
    resolve_comment(&mut w, S, &id, true)?;
    let all = read_comments(&w, S)?;
    assert_eq!(all.len(), 3);
    assert_eq!(all[0].text, "Old");
    assert_eq!(all[2].anchor, anchor);
    assert_eq!(all[2].replies[0].author, "Park");
    assert_eq!(all[2].resolved, Some(true));
    assert_eq!(all[2].format, CommentFormat::Modern365);
    assert_eq!(all[2].text, "Hi & bye");
    delete_comment(&mut w, S, &reply)?;
    delete_comment(&mut w, S, &old)?;
    assert_eq!(read_comments(&w, S)?.len(), 2);
    assert_eq!(
        w.read_rels(MAIN)?
            .iter()
            .filter(|r| r.rel_type == REL_AUTHORS_MODERN)
            .count(),
        1
    );
    Ok(())
}
fn jump(w: &mut WorkingParts<'_>, slide: &str, target: &str) -> Result<String> {
    let r = w.ensure_rel(slide, REL_SLIDE, target, false)?;
    add_xml(
        w,
        slide,
        "</p:spTree>",
        &format!(
            r#"<p:sp><p:txBody><a:p><a:r><a:rPr><a:hlinkClick r:id="{r}" action="ppaction://hlinksldjump"/></a:rPr><a:t>jump text</a:t></a:r></a:p></p:txBody></p:sp>"#
        ),
    );
    Ok(r)
}
#[test]
fn duplicate_private_parts_and_circular_gc() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    set_notes(&mut w, S, &text("Speaker"))?;
    let original_notes = target(&w, S, REL_NOTES_SLIDE);
    let cid = add_comment(&mut w, S, "A", "Thread", &CommentAnchor::Slide)?;
    reply_comment(&mut w, S, &cid, "B", "Reply")?;
    let comments = target(&w, S, REL_COMMENTS_MODERN);
    upsert_chart(&mut w, S, None, None, &payload(ChartKind::Col, 2))?;
    let chart = read_charts(&w, S)?.remove(0);
    let self_id = jump(&mut w, S, "slide1.xml")?;
    let other = add_slide(&mut w, MAIN, 1, LAYOUT)?;
    let other_id = jump(&mut w, S, "slide2.xml")?;
    jump(&mut w, S2, "slide1.xml")?;
    w.stage("ppt/media/shared.png", vec![1]);
    w.ensure_rel(S, REL_IMAGE, "../media/shared.png", false)?;
    let clone = duplicate_slide(&mut w, MAIN, 256, 1)?;
    let s3 = "ppt/slides/slide3.xml";
    let copy = read_charts(&w, s3)?.remove(0);
    assert_ne!(copy.part_path, chart.part_path);
    assert_ne!(copy.workbook_part, chart.workbook_part);
    assert_ne!(read_comments(&w, s3)?[0].id, cid);
    assert!(w
        .read_utf8(&target(&w, s3, REL_COMMENTS_MODERN))?
        .contains(&format!("sldId=\"{clone}\"")));
    assert_eq!(target(&w, &target(&w, s3, REL_NOTES_SLIDE), REL_SLIDE), s3);
    for (id, dest) in [(self_id, s3), (other_id, S2)] {
        let r = w.read_rels(s3)?.into_iter().find(|r| r.id == id).unwrap();
        assert_eq!(resolve_rel_target(s3, &r.target)?, dest);
    }
    w.stage("ppt/media/unrelated.png", vec![3]);
    w.stage("ppt/media/only-choice.png", vec![2]);
    w.ensure_rel(S, REL_IMAGE, "../media/only-choice.png", false)?;
    let rid = w.ensure_rel(S2, REL_IMAGE, "../media/only-choice.png", false)?;
    add_xml(
        &mut w,
        S2,
        "</p:spTree>",
        &format!(
            r#"<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:x="urn:other"><mc:Choice Requires="x"><a:blip r:embed="{rid}"/></mc:Choice><mc:Fallback/></mc:AlternateContent>"#
        ),
    );
    let section = SectionInfo {
        id: "sec".into(),
        name: "A & B".into(),
        slide_ids: vec![256, clone],
    };
    upsert_section(&mut w, MAIN, &section)?;
    let rid = w
        .read_rels(MAIN)?
        .into_iter()
        .find(|r| r.target == "slides/slide1.xml")
        .unwrap()
        .id;
    add_xml(
        &mut w,
        MAIN,
        "<p:extLst",
        &format!(
            r#"<p:custShowLst><p:custShow name="show" id="1"><p:sldLst><p:sld r:id="{rid}"/></p:sldLst></p:custShow></p:custShowLst>"#
        ),
    );
    delete_slide(&mut w, MAIN, 256)?;
    for part in [
        S,
        &original_notes,
        &comments,
        &chart.part_path,
        &chart.workbook_part.unwrap(),
    ] {
        assert!(!w.has_part(part), "{part}");
        assert!(!w.has_part(&rels_path_for(part)));
    }
    for part in [
        "ppt/media/shared.png",
        "ppt/media/unrelated.png",
        "ppt/media/only-choice.png",
        &copy.part_path,
    ] {
        assert!(w.has_part(part), "{part}")
    }
    assert!(w.read_utf8(S2)?.contains("jump text"));
    assert!(!w.read_utf8(S2)?.contains("hlinkClick"));
    assert!(!w.read_rels(S2)?.iter().any(|r| r.rel_type == REL_SLIDE));
    reorder_slide(&mut w, MAIN, other, 0)?;
    let d = reopen(&d, w)?;
    assert_eq!(d.slides()[0].slide_id, other);
    assert_eq!(d.sections()[0].slide_ids, [clone]);
    assert!(d.custom_shows()[0].slide_rel_ids.is_empty());
    Ok(())
}
#[test]
fn timing_transition_layout_and_theme() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    add_xml(
        &mut w,
        S,
        "</p:sld>",
        r#"<p:timing><p:tnLst><p:anim><p:cBhvr><p:tgtEl><p:spTgt spid="7"/></p:tgtEl></p:cBhvr></p:anim><p:set><p:cBhvr><p:tgtEl><p:spTgt spid="8"/></p:tgtEl></p:cBhvr></p:set></p:tnLst></p:timing>"#,
    );
    prune_timing_for_shapes(&mut w, S, &[7])?;
    set_transition(
        &mut w,
        S,
        Some(&TransitionSpec {
            kind: "fade".into(),
            duration_ms: Some(300),
            ..Default::default()
        }),
    )?;
    let xml = w.read_utf8(S)?;
    assert!(!xml.contains("<p:anim"));
    assert!(xml.contains("spid=\"8\""));
    assert!(xml.find("p:transition") < xml.find("p:timing"));
    set_transition(&mut w, S, None)?;
    let master = &d.masters()[0].part_path;
    assert!(apply_theme(&mut w, master, "<bad/>").is_err());
    let theme = w
        .read_utf8(&target(&w, master, REL_THEME))?
        .replace("Default", "New");
    apply_theme(&mut w, master, &theme)?;
    let layout = "ppt/slideLayouts/slideLayout1.xml";
    set_slide_layout(&mut w, S, layout)?;
    let d = reopen(&d, w)?;
    assert_eq!(d.slides()[0].layout_part.as_deref(), Some(layout));
    assert_eq!(d.slide_resolved(256)?.slide.theme.name, "New");
    Ok(())
}

#[test]
fn boundaries_and_non_recursive_replacement() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let mut t = table();
    t.rows[0].cells[0].text = text("{{name}}");
    t.rows[1].cells[0].text = text("{{");
    t.rows[1].cells[1].text = text("name}}");
    set_table(&mut w, S, None, None, &t)?;
    set_notes(&mut w, S, &text("Hello {{name}}"))?;
    let mut content = String::from(
        r#"<p:grpSp><p:grpSp><p:sp><p:txBody><a:p><a:r><a:rPr b="1"/><a:t>Hi {{</a:t></a:r><a:r><a:t>name</a:t></a:r><a:r><a:t>}}!</a:t></a:r></a:p>"#,
    );
    for boundary in [
        "<a:br/>",
        "<a:fld><a:t/></a:fld>",
        r#"<a:r><a:rPr><a:hlinkClick r:id="rId1"/></a:rPr><a:t/></a:r>"#,
    ] {
        content += "<a:p><a:r><a:t>{{</a:t></a:r>";
        content += boundary;
        content += "<a:r><a:t>name}}</a:t></a:r></a:p>";
    }
    content += "</p:txBody></p:sp></p:grpSp></p:grpSp>";
    add_xml(&mut w, S, "</p:spTree>", &content);
    assert_eq!(
        fill_template(
            &mut w,
            MAIN,
            &BTreeMap::from([
                ("name".into(), "김 & {{z}}".into()),
                ("z".into(), "no".into())
            ])
        )?,
        3
    );
    let xml = w.read_utf8(S)?;
    assert!(xml.contains(r#"<a:rPr b="1"/><a:t>Hi 김 &amp; {{z}}</a:t>"#));
    assert_eq!(xml.matches("name}}").count(), 4);
    assert_eq!(
        read_notes(&w, S)?.unwrap().body.paragraphs[0].runs[0].text,
        "Hello 김 & {{z}}"
    );
    assert_eq!(replace_text(&mut w, MAIN, "{{z}}", "OK")?, 3);
    Ok(())
}
#[test]
fn selective_sanitize() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    set_notes(&mut w, S, &text("Speaker"))?;
    add_comment(&mut w, S, "A", "Hello", &CommentAnchor::Slide)?;
    add_slide(&mut w, MAIN, 1, LAYOUT)?;
    set_slide_hidden(&mut w, S2, true)?;
    w.ensure_rel(
        "",
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail",
        "docProps/thumbnail.jpeg",
        false,
    )?;
    w.stage("docProps/thumbnail.jpeg", vec![1]);
    sanitize(&mut w, MAIN, true, false, true, false, false)?;
    assert!(!w.has_part("ppt/authors.xml") && !w.has_part("docProps/core.xml"));
    assert!(read_comments(&w, S)?.is_empty());
    assert!(read_notes(&w, S)?.is_some() && w.has_part(S2));
    assert!(w.has_part("docProps/thumbnail.jpeg"));
    sanitize(&mut w, MAIN, false, true, false, true, true)?;
    assert!(!w.has_part("docProps/thumbnail.jpeg"));
    assert!(read_notes(&w, S)?.is_none() && !w.has_part(S2));
    assert_eq!(reopen(&d, w)?.slides().len(), 1);
    Ok(())
}
#[cfg(feature = "tui")]
#[test]
fn outline_clips_and_handles_empty_areas() -> Result<()> {
    use bitefoundry_pptx::tui::SlideDeckOutline;
    use ratatui::{buffer::Buffer, layout::Rect, widgets::Widget};
    let d = PptxDeck::blank()?;
    let theme = bitefoundry_theme::midnight_dark();
    for area in [Rect::new(0, 0, 16, 2), Rect::default()] {
        let mut b = Buffer::empty(area);
        SlideDeckOutline::new(d.slides(), &theme)
            .selected(256)
            .render(area, &mut b);
        if !area.is_empty() {
            assert_eq!(b[(0, 0)].symbol(), "1")
        }
    }
    Ok(())
}

#[test]
fn excel_chart_preserves_extensions_and_syncs_real_package() -> Result<()> {
    let bytes =
        include_bytes!("../../bitefoundry-opc/tests/fixtures/budget_excel_chart.xlsx").to_vec();
    let xlsx = OpcPackage::from_bytes(bytes.clone(), Default::default())?;
    let chart_xml = xlsx.read_part_xml_utf8("xl/charts/chart1.xml")?;
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let id = upsert_chart(&mut w, S, None, None, &payload(ChartKind::Col, 1))?;
    let path = target(&w, S, REL_CHART);
    let book = target(&w, &path, &format!("{NS_REL}/package"));
    let rid = w.read_rels(&path)?[0].id.clone();
    let xml = chart_xml.replace(
        "</c:chartSpace>",
        &format!(r#"<c:externalData r:id="{rid}"/></c:chartSpace>"#),
    );
    w.stage(&path, xml);
    w.stage(&book, bytes.clone());
    let d = reopen(&d, w)?;
    let mut w = WorkingParts::new(d.package());
    upsert_chart(
        &mut w,
        S,
        Some(id),
        None,
        &ChartEditPayload {
            title: Some("New title".into()),
            ..Default::default()
        },
    )?;
    let (patch, replay) = w.into_patch_and_replay(false)?;
    assert_eq!(replay.deltas.len(), 1);
    assert_eq!(replay.deltas[0].part, path);
    let d = PptxDeck::from_bytes(d.save_patched_to_bytes(&patch)?, Default::default())?;
    let mut w = WorkingParts::new(d.package());
    assert_eq!(w.read(&book)?, bytes);
    let mut series = read_charts(&w, S)?.remove(0).series;
    series[0].values[0] = Some(1234.);
    let mut patch = PackagePatch::default();
    let sheet = "xl/worksheets/sheet1.xml";
    patch.replace(
        sheet,
        xlsx.read_part_xml_utf8(sheet)?
            .replace(">1000<", ">1234<")
            .into_bytes(),
    );
    let changed = xlsx.save_patched_to_bytes(&patch)?;
    upsert_chart(
        &mut w,
        S,
        Some(id),
        None,
        &ChartEditPayload {
            series: Some(series.clone()),
            workbook_bytes: Some(changed.clone()),
            ..Default::default()
        },
    )?;
    let xml = w.read_utf8(&path)?;
    assert!(xml.contains("{00000001-E2A7-4CE5-8050-5F5E1E9936AA}"));
    assert!(xml.contains("<mc:Choice") && xml.contains("<c:invertIfNegative"));
    assert_eq!(read_charts(&w, S)?[0].series, series);
    assert_eq!(w.read(&book)?, changed);
    let embedded = OpcPackage::from_bytes(w.read(&book)?, Default::default())?;
    assert!(embedded.read_part_xml_utf8(sheet)?.contains(">1234<"));
    Ok(())
}

#[test]
fn shared_chart_and_book_split_on_one_series_write() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let id = upsert_chart(&mut w, S, None, None, &payload(ChartKind::Col, 4))?;
    add_slide(&mut w, MAIN, 1, LAYOUT)?;
    w.stage(S2, w.read(S)?);
    w.stage(&rels_path_for(S2), w.read(&rels_path_for(S))?);
    let first = read_charts(&w, S)?.remove(0);
    upsert_chart(&mut w, S2, Some(id), None, &payload(ChartKind::Area, 8))?;
    let second = read_charts(&w, S2)?.remove(0);
    assert_ne!(first.part_path, second.part_path);
    assert_ne!(first.workbook_part, second.workbook_part);
    assert_eq!(read_charts(&w, S)?[0], first);
    assert_eq!(w.read(&second.workbook_part.unwrap())?, vec![8; 10]);
    Ok(())
}

#[test]
fn rich_cells_and_notes_keep_formatting_and_own_their_links() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let target_id = add_slide(&mut w, MAIN, 1, LAYOUT)?;
    let mut rich = text("  東京 & 서울 ");
    rich.props.anchor = Some(TextAnchor::Bottom);
    let p = &mut rich.paragraphs[0];
    p.level = 11;
    p.style.align = Some(TextAlign::Center);
    p.style.bullet = Some(BulletSpec::Char("•".into()));
    let r = &mut p.runs[0];
    r.style.latin = Some("Custom".into());
    r.style.ea = Some("한글".into());
    r.style.cs = Some("Complex".into());
    r.hyperlink = Some(HyperlinkAction::External(
        "https://example.org/?a=1&b=2".into(),
    ));
    p.runs.push(TextRun {
        line_break: true,
        ..Default::default()
    });
    p.runs.push(TextRun {
        text: "2".into(),
        field_type: Some("slidenum".into()),
        hyperlink: Some(HyperlinkAction::SlideJump {
            rel_id: "rId1".into(),
            target_slide_id: target_id,
        }),
        ..Default::default()
    });
    let mut t = table();
    t.rows[0].cells[0].text = rich.clone();
    let id = set_table(&mut w, S, None, None, &t)?;
    set_notes(&mut w, S, &rich)?;
    let notes = target(&w, S, REL_NOTES_SLIDE);
    let list = r#"<a:lstStyle><a:lvl1pPr marL="123" local:extra="test"/></a:lstStyle>"#;
    let attrs = r#"marL="1" marR="2" marT="3" marB="4" anchor="ctr""#;
    for path in [S, &notes] {
        let src = w
            .read_utf8(path)?
            .replacen("<a:txBody>", r#"<a:txBody xmlns:local="urn:extra">"#, 1)
            .replacen("<p:txBody>", r#"<p:txBody xmlns:local="urn:extra">"#, 1)
            .replacen("<a:lstStyle/>", list, 1)
            .replacen("<a:bodyPr ", r#"<a:bodyPr forceAA="1" "#, 1)
            .replacen("<a:tcPr>", &format!("<a:tcPr {attrs}>"), 1);
        w.stage(path, src);
    }
    let x = Transform2D {
        off_x: 555,
        ext_cx: 600,
        ext_cy: 800,
        ..Default::default()
    };
    let parsed = read_tables(&w, S)?.remove(0).1;
    set_table(&mut w, S, Some(id), Some(x), &parsed)?;
    let body = read_notes(&w, S)?.unwrap().body;
    set_notes(&mut w, S, &body)?;
    let saved = reopen(&d, w)?;
    assert_eq!(saved.shapes(256)?[0].raw_xfrm, Some(x));
    let mut w = WorkingParts::new(saved.package());
    assert!(w.read_utf8(S)?.contains(attrs));
    let cell = &saved.tables(256)?[0].1.rows[0].cells[0].text;
    let note = saved.notes(256)?.unwrap();
    for (path, tx) in [(S, cell), (notes.as_str(), &note.body)] {
        let xml = w.read_utf8(path)?;
        for expected in [
            list,
            r#"xmlns:local="urn:extra""#,
            r#"forceAA="1""#,
            r#"xml:space="preserve""#,
            "<a:br/>",
            "<a:fld ",
        ] {
            assert!(xml.contains(expected), "{path} {expected}");
        }
        assert_eq!(tx.props, rich.props);
        let p = &tx.paragraphs[0];
        assert_eq!(p.level, 8);
        assert_eq!(p.style, rich.paragraphs[0].style);
        assert_eq!(p.runs[0].style, rich.paragraphs[0].runs[0].style);
        assert_eq!(p.runs[0].hyperlink, rich.paragraphs[0].runs[0].hyperlink);
        assert_eq!(p.runs[2].field_type.as_deref(), Some("slidenum"));
        assert!(
            matches!(&p.runs[2].hyperlink,Some(HyperlinkAction::SlideJump{target_slide_id,..}) if *target_slide_id==target_id)
        );
    }
    set_table(&mut w, S, Some(id), None, &table())?;
    clear_notes(&mut w, S)?;
    for path in [S, &notes] {
        assert!(!w
            .read_rels(path)?
            .iter()
            .any(|r| r.rel_type == REL_HYPERLINK
                || (r.rel_type == REL_SLIDE
                    && resolve_rel_target(path, &r.target).unwrap() == S2)));
    }
    assert_eq!(target(&w, &notes, REL_SLIDE), S);
    Ok(())
}

#[test]
fn demand_created_notes_have_master_mapping_and_placeholders() -> Result<()> {
    for mapping in ["", r#"<other:clrMap bg1="dk2"/>"#] {
        let d = PptxDeck::blank()?;
        let mut w = WorkingParts::new(d.package());
        let rel = w
            .read_rels(MAIN)?
            .into_iter()
            .find(|r| r.rel_type == REL_NOTES_MASTER)
            .unwrap();
        w.remove_rel(MAIN, &rel.id)?;
        let xml = w.read_utf8(MAIN)?;
        let range = parse(&xml)?.p("notesMasterIdLst").unwrap().range();
        w.stage(MAIN, splice(&xml, vec![(range, String::new())])?);
        let master = target(&w, MAIN, REL_SLIDE_MASTER);
        let xml = w.read_utf8(&master)?;
        let map = parse(&xml)?.p("clrMap").unwrap().range();
        w.stage(
            &master,
            splice(&xml, vec![(map, mapping.into())])?.replace(
                "<p:sldMaster ",
                &format!(r#"<p:sldMaster xmlns:other="{NS_PML}" "#),
            ),
        );
        set_notes(&mut w, S, &text("new"))?;
        let note = read_notes(&w, S)?.unwrap();
        let master = w.read_utf8(&note.master_part.unwrap())?;
        let slide = w.read_utf8(&note.part_path)?;
        let root = parse(&master)?;
        let map = root.p("clrMap").unwrap();
        assert_eq!(map.attrs.len(), 12);
        assert_eq!(
            map.attr("bg1"),
            Some(if mapping.is_empty() { "lt1" } else { "dk2" })
        );
        assert!(root.p("notesStyle").is_some());
        for part in [master, slide] {
            for kind in ["body", "sldImg"] {
                assert!(part.contains(&format!(r#"type="{kind}""#)));
            }
        }
        assert_eq!(
            reopen(&d, w)?.notes(256)?.unwrap().body.paragraphs[0].runs[0].text,
            "new"
        );
    }
    Ok(())
}

#[test]
fn escaped_author_ids_and_reply_schema() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    w.ensure_rel(MAIN, REL_AUTHORS_MODERN, "authors.xml", false)?;
    w.stage("ppt/authors.xml",format!(r#"<p188:authorLst xmlns:p188="{NS_P188}"><p188:author name="Kim" id="x&amp;&quot;y"/></p188:authorLst>"#));
    let id = add_comment(
        &mut w,
        S,
        "Kim",
        " first \r\n\n last ",
        &CommentAnchor::Slide,
    )?;
    let reply = reply_comment(&mut w, S, &id, "Kim", " ok ")?;
    assert!(matches!(
        resolve_comment(&mut w, S, &reply, true),
        Err(PptxError::Unsupported(_))
    ));
    let xml = w.read_utf8(&target(&w, S, REL_COMMENTS_MODERN))?;
    let root = parse(&xml)?;
    let cm = root.child(NS_P188, "cm").unwrap();
    let child = cm
        .child(NS_P188, "replyLst")
        .unwrap()
        .child(NS_P188, "reply")
        .unwrap();
    assert_eq!(child.attr("status"), None);
    assert_eq!(cm.attr("status"), Some("active"));
    assert_eq!(xml.matches(r#"xml:space="preserve""#).count(), 4);
    let entries = read_comments(&w, S)?;
    assert_eq!(entries[0].author_id, "x&\"y");
    assert_eq!(entries[0].text, " first \n\n last ");
    assert_eq!(entries[0].replies[0].author, "Kim");
    Ok(())
}

#[test]
fn legacy_indexes_use_author_identity_across_slides() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    legacy(&mut w)?;
    w.stage("ppt/commentAuthors.xml", format!(r#"<p:cmAuthorLst xmlns:p="{NS_PML}"><p:cmAuthor id="0" name="Lee" lastIdx="2"/><p:cmAuthor id="1" name="Lee" lastIdx="4"/><p:cmAuthor id="x&amp;&quot;y" name="Kim"/></p:cmAuthorLst>"#));
    let path = target(&w, S, REL_COMMENTS_LEGACY);
    w.stage(
        &path,
        w.read_utf8(&path)?
            .replace(r#"authorId="0" idx="1""#, r#"authorId="1" idx="8""#),
    );
    duplicate_slide(&mut w, MAIN, 256, 1)?;
    assert_eq!(read_comments(&w, S2)?[0].id, "1:9");
    assert_eq!(
        add_comment(&mut w, S, "Lee", "new", &CommentAnchor::Slide)?,
        "0:3"
    );
    assert_eq!(
        add_comment(&mut w, S, "Kim", "escaped", &CommentAnchor::Slide)?,
        "x&\"y:1"
    );
    assert_eq!(read_comments(&w, S)?[2].author, "Kim");
    Ok(())
}

#[test]
fn table_theme_references_inside_borders_and_percentages() -> Result<()> {
    let set = parse_table_styles(&format!(
        r#"<a:tblStyleLst xmlns:a="{NS_DML}" def="X"><a:tblStyle styleId="X">
    <a:wholeTbl><a:tcTxStyle b="on" i="off"/><a:tcStyle>
    <a:tcBdr><a:insideH><a:lnRef idx="1"><a:schemeClr val="accent2"/></a:lnRef></a:insideH>
    <a:insideV><a:ln w="37"/></a:insideV></a:tcBdr>
    <a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></a:tcStyle></a:wholeTbl>
    <a:firstRow><a:tcTxStyle b="def"/></a:firstRow></a:tblStyle></a:tblStyleLst>"#
    ))?;
    let mut t = table();
    let style = resolve_cell_style(&set, &t, 0, 1);
    assert_eq!(
        (style.text.bold, style.text.italic),
        (Some(true), Some(false))
    );
    assert_eq!(
        style.fill,
        FillSpec::Solid(ColorSpec::Scheme("accent1".into(), vec![]))
    );
    assert_eq!(
        style.borders["lnB"].fill,
        FillSpec::Solid(ColorSpec::Scheme("accent2".into(), vec![]))
    );
    assert!(!style.borders.contains_key("lnT"));
    assert_eq!(style.borders["lnR"].width_emu, Some(37));
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    t.rows[0].cells[0].fill = FillSpec::Gradient {
        stops: vec![(50000, ColorSpec::Preset("red".into(), vec![]))],
        angle_60k: None,
        path: None,
    };
    t.rows[0].cells[1].fill = FillSpec::Blip {
        rel_id: "img".into(),
        crop: None,
    };
    set_table(&mut w, S, None, None, &t)?;
    let xml = w.read_utf8(S)?;
    assert!(xml.contains("<a:stretch><a:fillRect/></a:stretch>"));
    w.stage(S, xml.replace("50000", "50%"));
    assert_eq!(
        read_tables(&w, S)?[0].1.rows[0].cells[0].fill,
        t.rows[0].cells[0].fill
    );
    Ok(())
}
