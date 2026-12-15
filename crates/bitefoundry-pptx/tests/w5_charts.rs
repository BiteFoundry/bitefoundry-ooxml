//! Stage 1C charts: every standard family, combo plots on secondary axes,
//! chart options and Office 2016 ChartEx parts.
use bitefoundry_opc::{rels_path_for, resolve_rel_target};
use bitefoundry_pptx::{charts::*, xml_util::*, *};
use ChartKind::*;

const S: &str = "ppt/slides/slide1.xml";
const SLIDE_ID: u32 = 256;
const C: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const CHART_EX_CT: &str = "application/vnd.ms-office.chartex+xml";

/// Saves and reopens after checking every XML part and internal relationship.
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
/// The deck's chart summaries from both readers.
fn both(d: &PptxDeck) -> Result<(Vec<ChartSummary>, Vec<ChartSummary>)> {
    let id = SLIDE_ID;
    let shapes = d
        .shapes(id)?
        .into_iter()
        .filter_map(|n| match n.kind {
            ShapeKind::GraphicFrame(GraphicFrameKind::Chart(c)) => Some(*c),
            _ => None,
        })
        .collect();
    Ok((d.charts(id)?, shapes))
}
fn ser(name: &str, cats: &[&str], vals: &[f64]) -> ChartSeriesData {
    ChartSeriesData {
        name: name.into(),
        categories: cats.iter().map(|s| s.to_string()).collect(),
        values: vals.iter().map(|&v| Some(v)).collect(),
        ..Default::default()
    }
}
fn new_chart(kind: ChartKind, series: Vec<ChartSeriesData>) -> ChartEditPayload {
    ChartEditPayload {
        kind: Some(kind),
        series: Some(series),
        workbook_bytes: Some(vec![7; 8]),
        ..Default::default()
    }
}
fn only(w: &WorkingParts<'_>) -> Result<ChartSummary> {
    let mut charts = read_charts(w, S)?;
    assert_eq!(charts.len(), 1);
    Ok(charts.remove(0))
}
fn srgb(rgb: [u8; 3]) -> ColorSpec {
    ColorSpec::Srgb(rgb, vec![])
}

#[test]
fn combo_column_line_secondary_axis_round_trip() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let cats = ["Q1", "Q2", "Q3"];
    let mut margin = ser("Margin", &cats, &[0.1, 0.25, 0.2]);
    margin.secondary_axis = true;
    let plot = |kind, grouping, series| ChartPlot {
        kind,
        grouping: Some(grouping),
        series,
        axis_ids: vec![],
    };
    let mut p = new_chart(Col, vec![ser("Revenue", &cats, &[10., 12., 9.]), margin]);
    p.title = Some("Revenue & margin".into());
    p.plots = vec![
        plot(Col, ChartGrouping::Clustered, vec![0]),
        plot(Line, ChartGrouping::Standard, vec![1]),
    ];
    let id = upsert_chart(&mut w, S, None, None, &p)?;
    let c = only(&w)?;
    let value_axis = |id, title: &str, fmt: &str| ChartAxisSpec {
        id,
        kind: ChartAxisKind::Value,
        title: Some(title.into()),
        min: Some(0.),
        num_fmt: Some(fmt.into()),
        major_gridlines: id == c.plots[0].axis_ids[1],
        ..c.axes.iter().find(|a| a.id == id).unwrap().clone()
    };
    let axes = vec![
        value_axis(c.plots[0].axis_ids[1], "Revenue", "#,##0"),
        ChartAxisSpec {
            max: Some(1.),
            ..value_axis(c.plots[1].axis_ids[1], "Margin", "0%")
        },
    ];
    upsert_chart(
        &mut w,
        S,
        Some(id),
        None,
        &ChartEditPayload {
            axes: axes.clone(),
            ..Default::default()
        },
    )?;
    let xml = w.read_utf8(&c.part_path)?;
    assert_eq!(xml.matches("<c:barChart>").count(), 1);
    assert_eq!(xml.matches("<c:lineChart>").count(), 1);
    assert_eq!(xml.matches("<c:valAx>").count(), 2);

    let d = reopen(&d, w)?;
    let (charts, shapes) = both(&d)?;
    assert_eq!(charts, shapes);
    let c = &charts[0];
    assert_eq!(
        (c.shape_id, c.kind, c.grouping),
        (id, Col, Some(ChartGrouping::Clustered))
    );
    assert_eq!(c.title.as_deref(), Some("Revenue & margin"));
    assert_eq!(c.series, p.series.clone().unwrap());
    assert!(!c.series[0].secondary_axis && c.series[1].secondary_axis);
    let kinds: Vec<_> = c.plots.iter().map(|p| (p.kind, p.series.clone())).collect();
    assert_eq!(kinds, vec![(Col, vec![0]), (Line, vec![1])]);
    let (primary, secondary) = (&c.plots[0].axis_ids, &c.plots[1].axis_ids);
    assert_eq!((primary.len(), secondary.len()), (2, 2));
    assert!(primary.iter().all(|id| !secondary.contains(id)));
    assert_eq!(c.axes.len(), 4);
    let axis = |id: u32| c.axes.iter().find(|a| a.id == id).unwrap();
    assert_eq!(axis(primary[1]).position.as_deref(), Some("l"));
    assert_eq!(axis(secondary[1]).position.as_deref(), Some("r"));
    assert_eq!(axis(secondary[1]).cross_axis_id, Some(secondary[0]));
    assert!(axis(secondary[0]).delete && !axis(primary[0]).delete);
    assert_eq!(*axis(primary[1]), axes[0]);
    assert_eq!(*axis(secondary[1]), axes[1]);

    // A data edit keeps each family's own series.
    let mut w = WorkingParts::new(d.package());
    let mut data = c.series.clone();
    data[1].values[0] = Some(0.5);
    upsert_chart(
        &mut w,
        S,
        Some(id),
        None,
        &ChartEditPayload {
            series: Some(data.clone()),
            workbook_bytes: Some(vec![2; 8]),
            ..Default::default()
        },
    )?;
    let edited = only(&w)?;
    assert_eq!(edited.series, data);
    assert_eq!(edited.plots, c.plots);
    assert_eq!(edited.axes, c.axes);
    reopen(&d, w)?;
    Ok(())
}

#[test]
fn every_standard_family_round_trips() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let cats = ["A", "B", "C"];
    for (kind, tag) in [
        (Col, "barChart"),
        (Bar, "barChart"),
        (Line, "lineChart"),
        (Area, "areaChart"),
        (Pie, "pieChart"),
        (Doughnut, "doughnutChart"),
        (Scatter, "scatterChart"),
        (Bubble, "bubbleChart"),
        (Radar, "radarChart"),
        (Stock, "stockChart"),
        (OfPie, "ofPieChart"),
        (Bar3D, "bar3DChart"),
        (Line3D, "line3DChart"),
        (Area3D, "area3DChart"),
        (Pie3D, "pie3DChart"),
    ] {
        let series: Vec<_> = match kind {
            Stock => ["High", "Low", "Close"]
                .iter()
                .enumerate()
                .map(|(i, n)| ser(n, &cats, &[3. - i as f64, 4., 5.]))
                .collect(),
            Scatter | Bubble => vec![ChartSeriesData {
                x_values: vec![Some(1.), Some(2.), Some(4.)],
                bubble_sizes: if kind == Bubble {
                    vec![Some(7.), Some(8.), Some(9.)]
                } else {
                    vec![]
                },
                ..ser("XY", &[], &[4., 5., 6.])
            }],
            _ => vec![ser("Sales", &cats, &[1., 2., 3.])],
        };
        let id = upsert_chart(&mut w, S, None, None, &new_chart(kind, series.clone()))?;
        let c = read_charts(&w, S)?.pop().unwrap();
        assert_eq!(
            (c.shape_id, c.kind, c.raw_family.as_deref()),
            (id, kind, None)
        );
        assert_eq!(c.series, series, "{kind:?}");
        assert_eq!(c.plots.len(), 1);
        let xml = w.read_utf8(&c.part_path)?;
        assert!(xml.contains(&format!("<c:{tag}>")), "{kind:?}");
        if kind == Bubble {
            for part in ["<c:xVal>", "<c:yVal>", "<c:bubbleSize>"] {
                assert!(xml.contains(part));
            }
        }
        if kind == Radar {
            assert!(xml.contains(r#"<c:radarStyle val="marker"/>"#));
        }
    }
    let d = reopen(&d, w)?;
    let (charts, shapes) = both(&d)?;
    assert_eq!(charts.len(), 15);
    assert_eq!(charts, shapes);
    Ok(())
}

#[test]
fn multi_level_categories_parse_and_round_trip() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let mut s = ser("Sales", &["Jan", "Feb", "Mar", "Apr"], &[1., 2., 3., 4.]);
    s.multi_level_categories = vec![vec!["H1".into(), String::new(), "H2".into(), String::new()]];
    let id = upsert_chart(&mut w, S, None, None, &new_chart(Col, vec![s.clone()]))?;
    let c = only(&w)?;
    assert_eq!(c.series, vec![s.clone()]);
    let xml = w.read_utf8(&c.part_path)?;
    assert!(xml.contains("<c:multiLvlStrRef><c:f>Sheet1!$A$2:$B$5</c:f>"));

    // An Excel-written cache: leaf level first, sparse outer level.
    let pt = |i: usize, v: &str| format!(r#"<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>"#);
    let leaf: String = ["Jan", "Feb", "Mar", "Apr"]
        .iter()
        .enumerate()
        .map(|(i, v)| pt(i, v))
        .collect();
    let vals: String = (0..4).map(|i| pt(i, &(i * 10).to_string())).collect();
    w.stage(
        &c.part_path,
        format!(
            r#"<c:chartSpace xmlns:c="{C}" xmlns:a="{NS_DML}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:multiLvlStrRef><c:f>Sheet1!$A$2:$B$5</c:f><c:multiLvlStrCache><c:ptCount val="4"/><c:lvl>{leaf}</c:lvl><c:lvl>{}{}</c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat><c:val><c:numRef><c:f>Sheet1!$C$2:$C$5</c:f><c:numCache><c:ptCount val="4"/>{vals}</c:numCache></c:numRef></c:val></c:ser><c:axId val="10"/><c:axId val="20"/></c:barChart><c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="20"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="20"/><c:scaling><c:logBase val="10"/><c:orientation val="maxMin"/><c:max val="1000"/><c:min val="1"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Units</a:t></a:r></a:p></c:rich></c:tx></c:title><c:numFmt formatCode="0.0" sourceLinked="0"/><c:crossAx val="10"/><c:majorUnit val="10"/></c:valAx></c:plotArea><c:legend><c:legendPos val="tr"/><c:overlay val="1"/></c:legend></c:chart></c:chartSpace>"#,
            pt(0, "H1"),
            pt(2, "H2")
        ),
    );
    let c = only(&w)?;
    assert_eq!(c.series[0].categories, ["Jan", "Feb", "Mar", "Apr"]);
    assert_eq!(c.series[0].multi_level_categories, s.multi_level_categories);
    assert_eq!(
        c.series[0].values,
        [Some(0.), Some(10.), Some(20.), Some(30.)]
    );
    let v = &c.axes[1];
    assert_eq!(
        (v.id, v.kind, v.cross_axis_id),
        (20, ChartAxisKind::Value, Some(10))
    );
    assert_eq!(
        (v.min, v.max, v.log_base, v.major_unit),
        (Some(1.), Some(1000.), Some(10.), Some(10.))
    );
    assert!(v.reversed && v.major_gridlines && !v.delete);
    assert_eq!(
        (v.title.as_deref(), v.num_fmt.as_deref()),
        (Some("Units"), Some("0.0"))
    );
    let legend = c.legend.unwrap();
    assert_eq!(
        (legend.position.as_deref(), legend.overlay),
        (Some("tr"), true)
    );

    // Writing new data keeps the multi-level reference editable.
    let mut s2 = s.clone();
    s2.values[3] = Some(9.);
    upsert_chart(&mut w, S, Some(id), None, &new_chart(Col, vec![s2.clone()]))?;
    assert_eq!(only(&w)?.series, vec![s2]);
    reopen(&d, w)?;
    Ok(())
}

#[test]
fn pie_slices_labels_legend_and_family_options() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let mut share = ser("Share", &["A", "B", "C"], &[50., 30., 20.]);
    share.point_colors = vec![
        (0, srgb([255, 0, 0])),
        (2, ColorSpec::Scheme("accent2".into(), vec![])),
    ];
    let labels = ChartDataLabelSpec {
        show_category: true,
        show_percent: true,
        position: Some("outEnd".into()),
        num_fmt: Some("0%".into()),
        ..Default::default()
    };
    let pie = ChartEditPayload {
        pie_opts: Some(ChartPieOpts {
            first_slice_angle: Some(90),
            explosion_pct: Some(10),
            ..Default::default()
        }),
        data_labels: Some(labels.clone()),
        legend: Some(ChartLegendSpec {
            position: Some("r".into()),
            ..Default::default()
        }),
        fill: Some(FillSpec::Solid(srgb([1, 2, 3]))),
        plot_fill: Some(FillSpec::None),
        ..new_chart(Pie, vec![share.clone()])
    };
    let id = upsert_chart(&mut w, S, None, None, &pie)?;
    let c = only(&w)?;
    assert_eq!(c.series, vec![share]);
    assert_eq!(c.pie_opts, pie.pie_opts);
    assert_eq!(c.data_labels, Some(labels));
    assert_eq!(c.legend.as_ref().unwrap().position.as_deref(), Some("r"));
    assert_eq!(
        (c.fill.clone(), c.plot_fill.clone()),
        (pie.fill, pie.plot_fill)
    );

    // Legend moves, then hides; an absent legend reads as None.
    let legend = |l| ChartEditPayload {
        legend: Some(l),
        ..Default::default()
    };
    upsert_chart(
        &mut w,
        S,
        Some(id),
        None,
        &legend(ChartLegendSpec {
            position: Some("tr".into()),
            overlay: true,
            delete: false,
        }),
    )?;
    let l = only(&w)?.legend.unwrap();
    assert_eq!((l.position.as_deref(), l.overlay), (Some("tr"), true));
    upsert_chart(
        &mut w,
        S,
        Some(id),
        None,
        &legend(ChartLegendSpec {
            delete: true,
            ..Default::default()
        }),
    )?;
    assert_eq!(only(&w)?.legend, None);
    assert!(!w.read_utf8(&c.part_path)?.contains("legend"));

    // Doughnut hole, bar spacing and line/scatter options.
    let doughnut = ChartEditPayload {
        pie_opts: Some(ChartPieOpts {
            hole_size_pct: Some(60),
            first_slice_angle: Some(45),
            ..Default::default()
        }),
        ..new_chart(Doughnut, vec![ser("D", &["x", "y"], &[1., 2.])])
    };
    let bars = ChartEditPayload {
        bar_opts: Some(ChartBarOpts {
            gap_width_pct: Some(80),
            overlap_pct: Some(-10),
            invert_if_negative: Some(true),
        }),
        ..new_chart(Col, vec![ser("B", &["x", "y"], &[-1., 2.])])
    };
    let scatter = ChartEditPayload {
        line_scatter_opts: Some(ChartLineScatterOpts {
            scatter_style: Some("smoothMarker".into()),
            marker: Some("diamond".into()),
            smooth: Some(true),
            disp_blanks_as: Some("zero".into()),
        }),
        ..new_chart(
            Scatter,
            vec![ChartSeriesData {
                x_values: vec![Some(1.), Some(2.)],
                ..ser("S", &[], &[3., 4.])
            }],
        )
    };
    for p in [&doughnut, &bars, &scatter] {
        let id = upsert_chart(&mut w, S, None, None, p)?;
        let c = read_charts(&w, S)?
            .into_iter()
            .find(|c| c.shape_id == id)
            .unwrap();
        assert_eq!(c.kind, p.kind.unwrap());
        if p.pie_opts.is_some() {
            assert_eq!(c.pie_opts, p.pie_opts);
        }
        if p.bar_opts.is_some() {
            assert_eq!(c.bar_opts, p.bar_opts);
        }
        if p.line_scatter_opts.is_some() {
            assert_eq!(c.line_scatter_opts, p.line_scatter_opts);
        }
    }
    reopen(&d, w)?;
    Ok(())
}

#[test]
fn trendlines_and_error_bars() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let trend = ChartTrendlineSpec {
        series: 1,
        kind: "poly".into(),
        order: Some(2),
        forward: Some(1.5),
        display_equation: true,
        display_r_squared: true,
        name: Some("Fit & trend".into()),
        ..Default::default()
    };
    let bars = ChartErrorBarSpec {
        series: 0,
        direction: Some("y".into()),
        bar_type: "both".into(),
        value_type: "percentage".into(),
        value: Some(5.),
        no_end_cap: true,
    };
    let cats = ["a", "b", "c"];
    let p = ChartEditPayload {
        trendlines: vec![trend.clone()],
        error_bars: vec![bars.clone()],
        ..new_chart(
            Line,
            vec![
                ser("One", &cats, &[1., 2., 3.]),
                ser("Two", &cats, &[2., 4., 9.]),
            ],
        )
    };
    let id = upsert_chart(&mut w, S, None, None, &p)?;
    let c = only(&w)?;
    assert_eq!(c.trendlines, vec![trend]);
    assert_eq!(c.error_bars, vec![bars.clone()]);
    // Replacing keeps one of each on the series.
    let moving = ChartTrendlineSpec {
        series: 1,
        kind: "movingAvg".into(),
        period: Some(2),
        ..Default::default()
    };
    upsert_chart(
        &mut w,
        S,
        Some(id),
        None,
        &ChartEditPayload {
            trendlines: vec![moving.clone()],
            ..Default::default()
        },
    )?;
    let c = only(&w)?;
    assert_eq!((c.trendlines, c.error_bars), (vec![moving], vec![bars]));

    // Pie series take neither; the edit is refused before anything is written.
    let pie = upsert_chart(
        &mut w,
        S,
        None,
        None,
        &new_chart(Pie, vec![ser("P", &cats, &[1., 2., 3.])]),
    )?;
    let path = read_charts(&w, S)?[1].part_path.clone();
    let before = w.read(&path)?;
    let refused = upsert_chart(
        &mut w,
        S,
        Some(pie),
        None,
        &ChartEditPayload {
            trendlines: vec![ChartTrendlineSpec {
                series: 0,
                kind: "linear".into(),
                ..Default::default()
            }],
            ..Default::default()
        },
    );
    assert!(matches!(refused, Err(PptxError::Unsupported(_))));
    assert_eq!(w.read(&path)?, before);
    reopen(&d, w)?;
    Ok(())
}

#[test]
fn chart_ex_create_update_and_delete() -> Result<()> {
    for kind in [Waterfall, Treemap, Sunburst, Funnel, Histogram, BoxWhisker] {
        let d = PptxDeck::blank()?;
        let mut w = WorkingParts::new(d.package());
        let s = ser(
            "Flow",
            &["Start", "Up", "Down", "End"],
            &[100., 20., -5., 115.],
        );
        let p = ChartEditPayload {
            title: Some(format!("{kind:?} <1>")),
            legend: Some(ChartLegendSpec {
                position: Some("b".into()),
                ..Default::default()
            }),
            ..new_chart(kind, vec![s.clone()])
        };
        let id = upsert_chart(&mut w, S, None, None, &p)?;
        let c = only(&w)?;
        assert!(c.chart_ex, "{kind:?}");
        assert_eq!((c.kind, c.raw_family.as_deref()), (kind, None));
        assert_eq!(
            (c.title.as_deref(), c.series.clone()),
            (p.title.as_deref(), vec![s.clone()])
        );
        assert_eq!(c.legend.as_ref().unwrap().position.as_deref(), Some("b"));
        assert!(c.part_path.starts_with("ppt/charts/chartEx"));
        assert_eq!(w.content_type(&c.part_path)?.unwrap().0, CHART_EX_CT);
        let rel = w
            .read_rels(S)?
            .into_iter()
            .find(|r| r.id == c.rel_id)
            .unwrap();
        assert_eq!(rel.rel_type, REL_CHART_EX);
        let book = c.workbook_part.clone().unwrap();
        assert_eq!(w.read(&book)?, vec![7; 8]);

        let mut s2 = s.clone();
        s2.values[1] = Some(42.);
        s2.name = "Renamed".into();
        upsert_chart(
            &mut w,
            S,
            Some(id),
            None,
            &ChartEditPayload {
                title: Some("Updated".into()),
                data_labels: Some(ChartDataLabelSpec {
                    show_value: true,
                    ..Default::default()
                }),
                ..new_chart(kind, vec![s2.clone()])
            },
        )?;
        let c2 = only(&w)?;
        assert_eq!(
            (c2.title.as_deref(), c2.series.clone()),
            (Some("Updated"), vec![s2])
        );
        assert_eq!(
            (&c2.part_path, &c2.workbook_part),
            (&c.part_path, &c.workbook_part)
        );
        assert!(c2.data_labels.unwrap().show_value);
        assert_eq!(w.read(&book)?, vec![7; 8]);

        let d = reopen(&d, w)?;
        assert_eq!(d.charts(SLIDE_ID)?.len(), 1);
        let mut w = WorkingParts::new(d.package());
        delete_chart(&mut w, S, id)?;
        assert!(read_charts(&w, S)?.is_empty());
        for part in [&c.part_path, &rels_path_for(&c.part_path), &book] {
            assert!(!w.has_part(part), "{kind:?} {part}");
        }
        assert!(w.read_rels(S)?.iter().all(|r| r.id != c.rel_id));
        assert!(!w.read_utf8(S)?.contains(NS_CHART_EX));
        reopen(&d, w)?;
    }
    Ok(())
}

#[test]
fn chart_ex_parts_written_by_office() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    upsert_chart(
        &mut w,
        S,
        None,
        None,
        &new_chart(Waterfall, vec![ser("x", &["a"], &[1.])]),
    )?;
    let c = only(&w)?;
    let text = |s: &str| format!("<cx:tx><cx:txData><cx:v>{s}</cx:v></cx:txData></cx:tx>");
    let space = |layout: &str, count: usize| {
        format!(
            r#"<cx:chartSpace xmlns:cx="{NS_CHART_EX}" xmlns:a="{NS_DML}"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>Sheet1!$A$2:$A$4</cx:f><cx:lvl ptCount="{count}"><cx:pt idx="0">A</cx:pt><cx:pt idx="1">B</cx:pt><cx:pt idx="2">C</cx:pt></cx:lvl></cx:strDim><cx:numDim type="val"><cx:f>Sheet1!$B$2:$B$4</cx:f><cx:lvl ptCount="3" formatCode="General"><cx:pt idx="0">5</cx:pt><cx:pt idx="1">-2</cx:pt><cx:pt idx="2">3</cx:pt></cx:lvl></cx:numDim></cx:data></cx:chartData><cx:chart><cx:title pos="t" align="ctr" overlay="0">{}</cx:title><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="{layout}" uniqueId="{{0}}"><cx:tx><cx:txData><cx:f>Sheet1!$B$1</cx:f><cx:v>Delta</cx:v></cx:txData></cx:tx><cx:dataLabels pos="outEnd"><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels><cx:dataId val="0"/><cx:layoutPr><cx:subtotals><cx:idx val="2"/></cx:subtotals></cx:layoutPr></cx:series></cx:plotAreaRegion><cx:axis id="0"><cx:catScaling gapWidth="0.5"/><cx:title>{}</cx:title><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling max="10" min="-5"/><cx:title>{}</cx:title><cx:majorGridlines/><cx:tickLabels/><cx:numFmt formatCode="0.0" sourceLinked="0"/></cx:axis></cx:plotArea><cx:legend pos="r" align="ctr" overlay="0"/></cx:chart></cx:chartSpace>"#,
            text("Bridge"),
            text("Step"),
            text("Amount")
        )
    };
    w.stage(&c.part_path, space("waterfall", 3));
    let c = only(&w)?;
    assert!(c.chart_ex);
    assert_eq!((c.kind, c.title.as_deref()), (Waterfall, Some("Bridge")));
    assert_eq!(
        c.series,
        vec![ser("Delta", &["A", "B", "C"], &[5., -2., 3.])]
    );
    let titles: Vec<_> = c
        .axes
        .iter()
        .map(|a| (a.kind, a.title.as_deref()))
        .collect();
    assert_eq!(
        titles,
        [
            (ChartAxisKind::Category, Some("Step")),
            (ChartAxisKind::Value, Some("Amount"))
        ]
    );
    let v = &c.axes[1];
    assert_eq!(
        (v.min, v.max, v.num_fmt.as_deref(), v.major_gridlines),
        (Some(-5.), Some(10.), Some("0.0"), true)
    );
    assert_eq!(c.legend.unwrap().position.as_deref(), Some("r"));
    let l = c.data_labels.unwrap();
    assert!(l.show_value && !l.show_series && l.position.as_deref() == Some("outEnd"));

    // Unknown layouts stay discoverable but are not edited.
    w.stage(&c.part_path, space("regionMap", 3));
    let u = only(&w)?;
    assert_eq!(
        (u.kind, u.raw_family.as_deref(), u.chart_ex),
        (Unsupported, Some("chartEx"), false)
    );
    let refused = upsert_chart(
        &mut w,
        S,
        Some(u.shape_id),
        None,
        &ChartEditPayload {
            title: Some("x".into()),
            ..Default::default()
        },
    );
    assert!(matches!(refused, Err(PptxError::Unsupported(_))));
    // The point budget covers ChartEx dimensions too.
    w.stage(&c.part_path, space("funnel", 70_000));
    assert!(matches!(read_charts(&w, S), Err(PptxError::InvalidPptx(_))));
    Ok(())
}

#[test]
fn unsupported_and_corrupt_charts_degrade_safely() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let id = upsert_chart(
        &mut w,
        S,
        None,
        None,
        &new_chart(Col, vec![ser("s", &["a"], &[1.])]),
    )?;
    let c = only(&w)?;
    let book = c.workbook_part.clone().unwrap();
    let rels = w.read_utf8(&rels_path_for(&c.part_path))?;
    let rid = &rels[rels.find("Id=\"").unwrap() + 4..];
    let rid = &rid[..rid.find('"').unwrap()];
    let surface = format!(
        r#"<c:chartSpace xmlns:c="{C}" xmlns:r="{NS_REL}"><c:chart><c:plotArea><c:surface3DChart><c:ser><c:idx val="0"/><c:order val="0"/></c:ser><c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:surface3DChart><c:lineChart><c:ser><c:idx val="1"/><c:order val="1"/></c:ser></c:lineChart></c:plotArea></c:chart><c:externalData r:id="{rid}"/></c:chartSpace>"#
    );
    w.stage(&c.part_path, surface);
    let u = only(&w)?;
    assert_eq!(
        (u.kind, u.raw_family.as_deref()),
        (Unsupported, Some("surface3DChart"))
    );
    assert!(u.series.is_empty() && u.plots.is_empty());
    let before = w.read(&c.part_path)?;
    for p in [
        ChartEditPayload {
            title: Some("t".into()),
            ..Default::default()
        },
        new_chart(Line, vec![ser("s", &["a"], &[1.])]),
    ] {
        assert!(matches!(
            upsert_chart(&mut w, S, Some(id), None, &p),
            Err(PptxError::Unsupported(_))
        ));
    }
    assert_eq!(w.read(&c.part_path)?, before);
    let d = reopen(&d, w)?;
    let (charts, shapes) = both(&d)?;
    assert_eq!(charts, shapes);
    assert_eq!(charts[0].raw_family.as_deref(), Some("surface3DChart"));

    // Oversized caches are corrupt rather than unsupported.
    let mut w = WorkingParts::new(d.package());
    w.stage(
        &c.part_path,
        format!(
            r#"<c:chartSpace xmlns:c="{C}"><c:chart><c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="70000"/></c:numLit></c:val></c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>"#
        ),
    );
    assert!(matches!(read_charts(&w, S), Err(PptxError::InvalidPptx(_))));
    w.stage(&c.part_path, before);
    // Unsupported charts can still be deleted with their workbook.
    delete_chart(&mut w, S, id)?;
    assert!(!w.has_part(&c.part_path) && !w.has_part(&book));
    reopen(&d, w)?;
    Ok(())
}
