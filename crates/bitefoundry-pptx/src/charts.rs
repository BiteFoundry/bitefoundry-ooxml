//! Chart parts and their embedded workbooks. All writes use the same overlay.
//!
//! Standard charts (`c:chartSpace`) read every family of the plot area, so a
//! combo chart is several plots over shared or secondary axes. Office 2016
//! charts (`cx:chartSpace`) cover waterfall, treemap, sunburst, funnel,
//! histogram and box & whisker.
use crate::{
    slide_ops::*,
    tables::{color_xml, frame, frames},
    text::{parse_fill, render_fill_xml},
    theme::parse_color,
    types::*,
    xml_util::*,
    WorkingParts,
};
use bitefoundry_opc::resolve_rel_target;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Display;
use ChartGrouping::*;
use ChartKind::*;

const MAX_CHART_POINTS: usize = 65_536;
const C: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const CX: &str = NS_CHART_EX;
const PACKAGE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";
const CHART_EX: &str = "ppt/charts/chartEx";
const CHART_EX_CT: &str = "application/vnd.ms-office.chartex+xml";
const REL_CHART_STYLE: &str = "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
const REL_CHART_COLORS: &str =
    "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";
/// PowerPoint refuses a ChartEx part without its style and color parts as
/// corrupt; these are the defaults Office writes for a new waterfall.
const CHART_EX_STYLES: [(&str, &str, &str, &str); 2] = [
    (
        "ppt/charts/style",
        REL_CHART_STYLE,
        "application/vnd.ms-office.chartstyle+xml",
        include_str!("chartex_style.xml"),
    ),
    (
        "ppt/charts/colors",
        REL_CHART_COLORS,
        "application/vnd.ms-office.chartcolorstyle+xml",
        r#"<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle" id="10"><a:schemeClr val="accent1"/><a:schemeClr val="accent2"/><a:schemeClr val="accent3"/><a:schemeClr val="accent4"/><a:schemeClr val="accent5"/><a:schemeClr val="accent6"/><cs:variation/><cs:variation><a:lumMod val="60000"/></cs:variation><cs:variation><a:lumMod val="80000"/><a:lumOff val="20000"/></cs:variation><cs:variation><a:lumMod val="80000"/></cs:variation><cs:variation><a:lumMod val="60000"/><a:lumOff val="40000"/></cs:variation><cs:variation><a:lumMod val="50000"/></cs:variation><cs:variation><a:lumMod val="70000"/><a:lumOff val="30000"/></cs:variation><cs:variation><a:lumMod val="70000"/></cs:variation><cs:variation><a:lumMod val="50000"/><a:lumOff val="50000"/></cs:variation></cs:colorStyle>"#,
    ),
];
// Child orders from the chart schema. A list used by several families is their
// union, which keeps each family's own sequence.
const SPACE_ORDER: &str = "date1904 lang roundedCorners style clrMapOvr pivotSource protection \
    chart spPr txPr externalData printSettings userShapes extLst";
const CHART_ORDER: &str = "title autoTitleDeleted pivotFmts view3D floor sideWall backWall \
    plotArea legend plotVisOnly dispBlanksAs showDLblsOverMax extLst";
const AREA_ORDER: &str = "layout *Chart *Ax dTable spPr extLst";
const FAMILY_ORDER: &str = "barDir ofPieType radarStyle scatterStyle grouping varyColors ser \
    dLbls dropLines hiLowLines upDownBars marker smooth gapWidth overlap gapDepth shape \
    firstSliceAng holeSize splitType splitPos custSplit secondPieSize serLines bubble3D \
    bubbleScale showNegBubbles sizeRepresents axId extLst";
const SERIES_ORDER: &str = "idx order tx spPr invertIfNegative pictureOptions marker explosion \
    dPt dLbls trendline errBars cat val xVal yVal bubbleSize bubble3D smooth shape extLst";
const AXIS_ORDER: &str = "axId scaling delete axPos majorGridlines minorGridlines title numFmt \
    majorTickMark minorTickMark tickLblPos spPr txPr crossAx crosses crossesAt crossBetween auto \
    lblAlgn lblOffset baseTimeUnit tickLblSkip tickMarkSkip majorUnit majorTimeUnit minorUnit \
    minorTimeUnit dispUnits noMultiLvlLbl extLst";
const SCALING_ORDER: &str = "logBase orientation max min extLst";
const LEGEND_ORDER: &str = "legendPos legendEntry layout overlay spPr txPr extLst";
const MARKER_ORDER: &str = "symbol size spPr extLst";
const FILLS: [&str; 6] = [
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
];
const EX_LAYOUTS: [(ChartKind, &str); 6] = [
    (Waterfall, "waterfall"),
    (Treemap, "treemap"),
    (Sunburst, "sunburst"),
    (Funnel, "funnel"),
    (Histogram, "clusteredColumn"),
    (BoxWhisker, "boxWhisker"),
];

fn data_error(reason: &str) -> PptxError {
    PptxError::ChartExternalData(reason.into())
}
fn chart(root: &Element) -> Result<&Element> {
    root.child(C, "chart")
        .ok_or_else(|| PptxError::NotFound("c:chart".into()))
}
fn cx<'a>(n: &'a Element, name: &str) -> Option<&'a Element> {
    n.child(CX, name)
}
fn cval<'a>(n: &'a Element, name: &str) -> Option<&'a str> {
    n.child(C, name)?.attr("val")
}
fn cnum<T: std::str::FromStr>(n: &Element, name: &str) -> Option<T> {
    n.child(C, name)?.num("val")
}
/// A `CT_Boolean` element, whose `val` defaults to true.
fn on(n: Option<&Element>) -> bool {
    n.is_some_and(|n| n.flag("val").unwrap_or(true))
}
fn finite(s: &str) -> Option<f64> {
    s.parse::<f64>().ok().filter(|v| v.is_finite())
}
fn cv(name: &str, v: impl Display) -> String {
    format!(r#"<c:{name} val="{}"/>"#, xml_escape_attr(&v.to_string()))
}
fn cb(name: &str, v: bool) -> String {
    cv(name, u8::from(v))
}
fn num_fmt(code: &str) -> String {
    format!(
        r#"<c:numFmt formatCode="{}" sourceLinked="0"/>"#,
        xml_escape_attr(code)
    )
}
fn pie_like(k: ChartKind) -> bool {
    matches!(k, Pie | Doughnut | OfPie | Pie3D)
}
fn xy(k: ChartKind) -> bool {
    matches!(k, Scatter | Bubble)
}
fn line_like(k: ChartKind) -> bool {
    matches!(k, Line | Scatter | Radar | Stock)
}
fn bar_like(k: ChartKind) -> bool {
    matches!(k, Col | Bar | Bar3D)
}
fn is_ex(k: ChartKind) -> bool {
    EX_LAYOUTS.iter().any(|e| e.0 == k)
}
fn axis_count(k: ChartKind) -> usize {
    match k {
        _ if pie_like(k) => 0,
        Line3D => 3,
        _ => 2,
    }
}
fn is_axis(n: &Element) -> bool {
    n.uri == C && matches!(n.name.as_str(), "catAx" | "valAx" | "dateAx" | "serAx")
}
fn is_chart_rel(kind: &str) -> bool {
    kind == REL_CHART || kind == REL_CHART_EX || kind.ends_with("/chartEx")
}
fn kind_of(n: &Element) -> Option<ChartKind> {
    if n.uri != C {
        return None;
    }
    Some(match n.name.as_str() {
        "barChart" if cval(n, "barDir") == Some("bar") => Bar,
        "barChart" => Col,
        "bar3DChart" => Bar3D,
        "lineChart" => Line,
        "line3DChart" => Line3D,
        "areaChart" => Area,
        "area3DChart" => Area3D,
        "pieChart" => Pie,
        "pie3DChart" => Pie3D,
        "doughnutChart" => Doughnut,
        "ofPieChart" => OfPie,
        "scatterChart" => Scatter,
        "bubbleChart" => Bubble,
        "radarChart" => Radar,
        "stockChart" => Stock,
        name if name.ends_with("Chart") => Unsupported,
        _ => return None,
    })
}
/// The plot area and its chart families, primary first.
fn plot(root: &Element) -> Result<(&Element, Vec<(&Element, ChartKind)>)> {
    let area = chart(root)?
        .child(C, "plotArea")
        .ok_or_else(|| PptxError::NotFound("plotArea".into()))?;
    let families: Vec<_> = area
        .children
        .iter()
        .filter_map(|n| Some((n, kind_of(n)?)))
        .collect();
    if families.is_empty() {
        return Err(PptxError::Unsupported("chart family".into()));
    }
    Ok((area, families))
}
fn grouping_of(n: &Element) -> Option<ChartGrouping> {
    match cval(n, "grouping") {
        Some("standard") => Some(Standard),
        Some("clustered") => Some(Clustered),
        Some("stacked") => Some(Stacked),
        Some("percentStacked") => Some(PercentStacked),
        _ => None,
    }
}
fn is_cache(n: &Element) -> bool {
    n.uri == C
        && matches!(
            n.name.as_str(),
            "strCache" | "numCache" | "strLit" | "numLit" | "multiLvlStrCache"
        )
}
fn is_dim(n: &Element) -> bool {
    n.uri == CX && matches!(n.name.as_str(), "strDim" | "numDim")
}

// Count each sparse cache once, including caches in other combo families.
// All levels describe the same slots, only the first supplies their labels.
fn check_point_budget(root: &Element) -> Result<()> {
    let mut remaining = MAX_CHART_POINTS;
    for cache in nodes(root).filter(|n| is_cache(n) || is_dim(n)) {
        let mut len = 0;
        for p in cache.children.iter().chain(
            cache
                .children
                .iter()
                .filter(|n| n.name == "lvl")
                .flat_map(|n| &n.children),
        ) {
            let size = match p.name.as_str() {
                "ptCount" if p.uri == C => p.num("val").unwrap_or(usize::MAX),
                "lvl" if p.uri == CX => p
                    .attr("ptCount")
                    .map_or(0, |v| v.parse().unwrap_or(usize::MAX)),
                "pt" => p
                    .num::<usize>("idx")
                    .unwrap_or(usize::MAX)
                    .saturating_add(1),
                _ => continue,
            };
            len = len.max(size);
        }
        remaining = remaining.checked_sub(len).ok_or_else(|| {
            PptxError::InvalidPptx(format!("chart exceeds {MAX_CHART_POINTS} points"))
        })?;
    }
    Ok(())
}
/// Every level of the first cache under `n`, innermost first. Each level is
/// as long as the point count, with empty strings for sparse points.
fn levels(n: Option<&Element>) -> Vec<Vec<String>> {
    let Some(cache) = n.and_then(|n| nodes(n).find(|c| is_cache(c) || is_dim(c))) else {
        return vec![];
    };
    let count = cache.child(C, "ptCount").and_then(|n| n.num("val"));
    let mut lvls: Vec<&Element> = cache.children.iter().filter(|n| n.name == "lvl").collect();
    if lvls.is_empty() {
        lvls.push(cache);
    }
    lvls.into_iter()
        .map(|lvl| {
            let mut pts = vec![String::new(); count.or_else(|| lvl.num("ptCount")).unwrap_or(0)];
            for p in lvl.children.iter().filter(|p| p.name == "pt") {
                let i = p.num::<usize>("idx").unwrap_or(pts.len());
                if i >= pts.len() {
                    pts.resize(i + 1, String::new());
                }
                if p.uri == CX {
                    pts[i].clone_from(&p.text);
                } else if let Some(v) = p.child(C, "v") {
                    pts[i].clone_from(&v.text);
                }
            }
            pts
        })
        .collect()
}
fn points(n: Option<&Element>) -> Vec<String> {
    levels(n).into_iter().next().unwrap_or_default()
}
fn label(n: &Element) -> String {
    let mut out = String::new();
    let mut paragraph = false;
    let tx = n.child(C, "tx").or_else(|| n.child(CX, "tx")).unwrap_or(n);
    for el in nodes(tx) {
        if el.is(NS_DML, "p") {
            if paragraph {
                out.push('\n');
            }
            paragraph = true;
        } else if el.is(NS_DML, "t") || el.is(C, "v") || el.is(CX, "v") {
            out.push_str(&el.text);
        }
    }
    out
}
fn color_parent(sp: &Element, kind: ChartKind) -> Option<&Element> {
    if line_like(kind) {
        sp.a("ln")
    } else {
        Some(sp)
    }
}
fn solid_color(sp: &Element, kind: ChartKind) -> Option<ColorSpec> {
    color_parent(sp, kind)?
        .a("solidFill")?
        .children
        .iter()
        .find_map(parse_color)
}
fn series(n: &Element, kind: ChartKind) -> ChartSeriesData {
    let nums = |name| points(n.child(C, name)).iter().map(|s| finite(s)).collect();
    let mut cats = levels(n.child(C, "cat"));
    ChartSeriesData {
        name: n.child(C, "tx").map(label).unwrap_or_default(),
        categories: if cats.is_empty() {
            vec![]
        } else {
            cats.remove(0)
        },
        multi_level_categories: cats,
        x_values: nums("xVal"),
        values: nums(if n.child(C, "yVal").is_some() {
            "yVal"
        } else {
            "val"
        }),
        bubble_sizes: nums("bubbleSize"),
        color: n.child(C, "spPr").and_then(|sp| solid_color(sp, kind)),
        point_colors: n
            .children
            .iter()
            .filter(|d| d.is(C, "dPt"))
            .filter_map(|d| Some((cnum(d, "idx")?, solid_color(d.child(C, "spPr")?, kind)?)))
            .collect(),
        secondary_axis: false,
    }
}
fn first_ser(f: &Element) -> Option<&Element> {
    f.children.iter().find(|s| s.is(C, "ser"))
}
fn axis_ids(n: &Element) -> Vec<u32> {
    n.children
        .iter()
        .filter(|c| c.is(C, "axId"))
        .filter_map(|c| c.num("val"))
        .collect()
}
fn axis(n: &Element) -> Option<ChartAxisSpec> {
    let kind = match n.name.as_str() {
        _ if !is_axis(n) => return None,
        "catAx" => ChartAxisKind::Category,
        "valAx" => ChartAxisKind::Value,
        "dateAx" => ChartAxisKind::Date,
        _ => ChartAxisKind::Series,
    };
    let scaling = n.child(C, "scaling");
    let scale = |name| {
        scaling
            .and_then(|s| cnum::<f64>(s, name))
            .filter(|v| v.is_finite())
    };
    Some(ChartAxisSpec {
        id: cnum(n, "axId")?,
        kind,
        position: cval(n, "axPos").map(Into::into),
        title: n.child(C, "title").map(label),
        min: scale("min"),
        max: scale("max"),
        major_unit: cnum::<f64>(n, "majorUnit").filter(|v| v.is_finite()),
        log_base: scale("logBase"),
        reversed: scaling.and_then(|s| cval(s, "orientation")) == Some("maxMin"),
        num_fmt: n
            .child(C, "numFmt")
            .and_then(|f| f.attr("formatCode"))
            .map(Into::into),
        major_gridlines: n.child(C, "majorGridlines").is_some(),
        cross_axis_id: cnum(n, "crossAx"),
        delete: on(n.child(C, "delete")),
    })
}
fn data_labels(d: &Element) -> ChartDataLabelSpec {
    ChartDataLabelSpec {
        show_value: on(d.child(C, "showVal")),
        show_category: on(d.child(C, "showCatName")),
        show_series: on(d.child(C, "showSerName")),
        show_percent: on(d.child(C, "showPercent")),
        position: cval(d, "dLblPos").map(Into::into),
        num_fmt: d
            .child(C, "numFmt")
            .and_then(|f| f.attr("formatCode"))
            .map(Into::into),
        delete: on(d.child(C, "delete")),
    }
}
fn trendline(t: &Element, series: usize) -> ChartTrendlineSpec {
    ChartTrendlineSpec {
        series,
        kind: cval(t, "trendlineType").unwrap_or("linear").into(),
        order: cnum(t, "order"),
        period: cnum(t, "period"),
        forward: cnum(t, "forward"),
        backward: cnum(t, "backward"),
        display_equation: on(t.child(C, "dispEq")),
        display_r_squared: on(t.child(C, "dispRSqr")),
        name: t.child(C, "name").map(|n| n.text.clone()),
    }
}
fn error_bar(e: &Element, series: usize) -> ChartErrorBarSpec {
    ChartErrorBarSpec {
        series,
        direction: cval(e, "errDir").map(Into::into),
        bar_type: cval(e, "errBarType").unwrap_or("both").into(),
        value_type: cval(e, "errValType").unwrap_or("fixedVal").into(),
        value: cnum(e, "val"),
        no_end_cap: on(e.child(C, "noEndCap")),
    }
}
fn workbook(
    w: &WorkingParts<'_>,
    path: &str,
    ext: Option<&Element>,
    c: &mut ChartSummary,
) -> Result<()> {
    let Some(ext) = ext else {
        return Ok(());
    };
    let rels = w.read_rels(path)?;
    match rels
        .iter()
        .find(|r| Some(r.id.as_str()) == ext.attr_ns(NS_REL, "id"))
    {
        Some(r)
            if !r.is_external()
                && r.rel_type == PACKAGE
                && r.target.to_ascii_lowercase().ends_with(".xlsx") =>
        {
            c.workbook_part = Some(resolve_rel_target(path, &r.target)?)
        }
        _ => c.external_data = true,
    }
    Ok(())
}
pub fn parse_chart(
    w: &WorkingParts<'_>,
    path: &str,
    shape_id: u32,
    rel_id: &str,
) -> Result<ChartSummary> {
    let root = parse(&w.read_utf8(path)?)?;
    let mut c = ChartSummary {
        shape_id,
        rel_id: rel_id.into(),
        part_path: path.into(),
        ..Default::default()
    };
    if root.is(CX, "chartSpace") {
        return parse_ex(w, &root, c);
    }
    let (area, families) = plot(&root)?;
    let (first, kind) = families[0];
    if kind == Unsupported {
        c.raw_family = Some(first.name.clone());
        return Ok(c);
    }
    check_point_budget(&root)?;
    // A family is secondary when it plots against axes the primary one does not use.
    let primary = families
        .iter()
        .map(|f| axis_ids(f.0))
        .find(|ids| !ids.is_empty())
        .unwrap_or_default();
    for &(n, kind) in &families {
        let axis_ids = axis_ids(n);
        let secondary = axis_ids.iter().any(|id| !primary.contains(id));
        let start = c.series.len();
        for s in n.children.iter().filter(|s| s.is(C, "ser")) {
            let i = c.series.len();
            c.trendlines.extend(
                s.children
                    .iter()
                    .filter(|t| t.is(C, "trendline"))
                    .map(|t| trendline(t, i)),
            );
            c.error_bars.extend(
                s.children
                    .iter()
                    .filter(|e| e.is(C, "errBars"))
                    .map(|e| error_bar(e, i)),
            );
            c.series.push(ChartSeriesData {
                secondary_axis: secondary,
                ..series(s, kind)
            });
        }
        c.plots.push(ChartPlot {
            kind,
            grouping: grouping_of(n),
            series: (start..c.series.len()).collect(),
            axis_ids,
        });
    }
    let ch = chart(&root)?;
    c.kind = kind;
    c.grouping = c.plots[0].grouping;
    c.title = ch.child(C, "title").map(label);
    c.axes = area.children.iter().filter_map(axis).collect();
    c.legend = ch.child(C, "legend").map(|l| ChartLegendSpec {
        position: cval(l, "legendPos").map(Into::into),
        overlay: on(l.child(C, "overlay")),
        delete: false,
    });
    c.data_labels = first
        .children
        .iter()
        .filter(|s| s.is(C, "ser"))
        .find_map(|s| s.child(C, "dLbls"))
        .or_else(|| first.child(C, "dLbls"))
        .map(data_labels);
    let find = |pred: fn(ChartKind) -> bool| families.iter().find(|f| pred(f.1)).map(|f| f.0);
    if let Some(f) = find(pie_like) {
        c.pie_opts = Some(ChartPieOpts {
            first_slice_angle: cnum(f, "firstSliceAng"),
            hole_size_pct: cnum(f, "holeSize"),
            explosion_pct: first_ser(f).and_then(|s| cnum(s, "explosion")),
        });
    }
    if let Some(f) = find(bar_like) {
        c.bar_opts = Some(ChartBarOpts {
            gap_width_pct: cnum(f, "gapWidth"),
            overlap_pct: cnum(f, "overlap"),
            invert_if_negative: first_ser(f)
                .and_then(|s| s.child(C, "invertIfNegative"))
                .map(|n| on(Some(n))),
        });
    }
    let line = find(line_like);
    let blanks = cval(ch, "dispBlanksAs");
    if line.is_some() || blanks.is_some() {
        let s = line.and_then(first_ser);
        c.line_scatter_opts = Some(ChartLineScatterOpts {
            scatter_style: line.and_then(|f| cval(f, "scatterStyle")).map(Into::into),
            marker: s
                .and_then(|s| s.child(C, "marker"))
                .and_then(|m| cval(m, "symbol"))
                .map(Into::into),
            smooth: s.and_then(|s| s.child(C, "smooth")).map(|n| on(Some(n))),
            disp_blanks_as: blanks.map(Into::into),
        });
    }
    let fill = |n: &Element| {
        n.child(C, "spPr")
            .map(parse_fill)
            .filter(|f| *f != FillSpec::Inherit)
    };
    c.fill = fill(&root);
    c.plot_fill = fill(area);
    workbook(w, path, root.child(C, "externalData"), &mut c)?;
    Ok(c)
}
fn ex_kind(layout: Option<&str>) -> ChartKind {
    match layout {
        Some("histogram") => Histogram,
        l => EX_LAYOUTS
            .iter()
            .find(|e| Some(e.1) == l)
            .map_or(Unsupported, |e| e.0),
    }
}
fn parse_ex(w: &WorkingParts<'_>, root: &Element, mut c: ChartSummary) -> Result<ChartSummary> {
    let ch = cx(root, "chart");
    let area = ch.and_then(|n| cx(n, "plotArea"));
    let series: Vec<&Element> = area
        .and_then(|a| cx(a, "plotAreaRegion"))
        .into_iter()
        .flat_map(|r| &r.children)
        .filter(|n| n.is(CX, "series"))
        .collect();
    c.kind = series
        .first()
        .map_or(Unsupported, |s| ex_kind(s.attr("layoutId")));
    if c.kind == Unsupported {
        c.raw_family = Some("chartEx".into());
        return Ok(c);
    }
    check_point_budget(root)?;
    c.chart_ex = true;
    let data = cx(root, "chartData");
    for s in &series {
        let id = cx(s, "dataId").and_then(|n| n.attr("val"));
        let mut d = ChartSeriesData {
            name: cx(s, "tx").map(label).unwrap_or_default(),
            ..Default::default()
        };
        let dims = data
            .into_iter()
            .flat_map(|d| &d.children)
            .find(|n| n.is(CX, "data") && n.attr("id") == id)
            .into_iter()
            .flat_map(|n| &n.children);
        for dim in dims {
            match (dim.name.as_str(), dim.attr("type")) {
                ("strDim", Some("cat")) => {
                    let mut l = levels(Some(dim));
                    if !l.is_empty() {
                        d.categories = l.remove(0);
                    }
                    d.multi_level_categories = l;
                }
                ("numDim", Some("val" | "size")) => {
                    d.values = points(Some(dim)).iter().map(|s| finite(s)).collect()
                }
                _ => {}
            }
        }
        c.series.push(d);
    }
    let ids: BTreeSet<u32> = series
        .iter()
        .flat_map(|s| &s.children)
        .filter(|n| n.is(CX, "axisId"))
        .filter_map(|n| n.num("val"))
        .collect();
    c.plots = vec![ChartPlot {
        kind: c.kind,
        grouping: None,
        series: (0..c.series.len()).collect(),
        axis_ids: ids.into_iter().collect(),
    }];
    c.title = ch.and_then(|n| cx(n, "title")).map(label);
    c.legend = ch.and_then(|n| cx(n, "legend")).map(|l| ChartLegendSpec {
        position: l.attr("pos").map(Into::into),
        overlay: l.flag("overlay").unwrap_or(false),
        delete: false,
    });
    c.axes = area
        .into_iter()
        .flat_map(|a| &a.children)
        .filter(|n| n.is(CX, "axis"))
        .filter_map(|n| {
            let scale = cx(n, "valScaling");
            let get = |k| {
                scale
                    .and_then(|v| v.num::<f64>(k))
                    .filter(|v| v.is_finite())
            };
            Some(ChartAxisSpec {
                id: n.num("id")?,
                kind: if scale.is_some() {
                    ChartAxisKind::Value
                } else {
                    ChartAxisKind::Category
                },
                title: cx(n, "title").map(label),
                min: get("min"),
                max: get("max"),
                major_unit: get("majorUnit"),
                num_fmt: cx(n, "numFmt")
                    .and_then(|f| f.attr("formatCode"))
                    .map(Into::into),
                major_gridlines: cx(n, "majorGridlines").is_some(),
                delete: n.flag("hidden").unwrap_or(false),
                ..Default::default()
            })
        })
        .collect();
    c.data_labels = series.first().and_then(|s| cx(s, "dataLabels")).map(|d| {
        let shown = |k| cx(d, "visibility").and_then(|v| v.flag(k)).unwrap_or(false);
        ChartDataLabelSpec {
            show_value: shown("value"),
            show_category: shown("categoryName"),
            show_series: shown("seriesName"),
            position: d.attr("pos").map(Into::into),
            num_fmt: cx(d, "numFmt")
                .and_then(|f| f.attr("formatCode"))
                .map(Into::into),
            ..Default::default()
        }
    });
    let path = c.part_path.clone();
    workbook(w, &path, data.and_then(|d| cx(d, "externalData")), &mut c)?;
    Ok(c)
}
pub fn read_charts(w: &WorkingParts<'_>, slide: &str) -> Result<Vec<ChartSummary>> {
    charts_on_slide(w, slide, None)
}
fn charts_on_slide(
    w: &WorkingParts<'_>,
    slide: &str,
    only: Option<u32>,
) -> Result<Vec<ChartSummary>> {
    let root = parse(&w.read_utf8(slide)?)?;
    let rels = w.read_rels(slide)?;
    frames(&root)
        .filter(|(id, _, _)| only.is_none_or(|target| target == *id))
        .filter_map(|(id, _, data)| {
            let chart = data.child(C, "chart").or_else(|| data.child(CX, "chart"))?;
            Some((id, chart.attr_ns(NS_REL, "id")?))
        })
        .map(|(id, rid)| {
            let r = rels
                .iter()
                .find(|r| r.id == rid && is_chart_rel(&r.rel_type) && !r.is_external())
                .ok_or_else(|| PptxError::NotFound(rid.into()))?;
            parse_chart(w, &resolve_rel_target(slide, &r.target)?, id, rid)
        })
        .collect()
}

fn sheet_name(root: &Element) -> Result<String> {
    fn cell(s: &str) -> Option<(u32, u32)> {
        let s = s.strip_prefix('$').unwrap_or(s);
        let len = s.bytes().take_while(u8::is_ascii_alphabetic).count();
        if !(1..=3).contains(&len) {
            return None;
        }
        let col = s[..len].bytes().fold(0u32, |n, b| {
            26 * n + u32::from(b.to_ascii_uppercase() - b'A' + 1)
        });
        let digits = s[len..].strip_prefix('$').unwrap_or(&s[len..]);
        let row = digits.parse::<u32>().ok()?;
        (col <= 16384
            && digits.bytes().all(|b| b.is_ascii_digit())
            && (1..=1_048_576).contains(&row))
        .then_some((col, row))
    }
    // Only multi-level category ranges span several columns.
    let wide: BTreeSet<usize> = nodes(root)
        .filter(|n| n.is(C, "multiLvlStrRef") || n.is(CX, "strDim"))
        .flat_map(|n| &n.children)
        .filter(|f| f.name == "f")
        .map(|f| f.span.start)
        .collect();
    let mut sheet = None;
    for f in nodes(root).filter(|n| n.is(C, "f") || n.is(CX, "f")) {
        let error = || data_error(&f.text);
        let (name, addr) = f.text.rsplit_once('!').ok_or_else(error)?;
        let mut range = addr.split(':');
        let (col, row) = cell(range.next().unwrap()).ok_or_else(error)?;
        if let Some(last) = range.next() {
            let (end_col, end_row) = cell(last).ok_or_else(error)?;
            if col > end_col || (col != end_col && !wide.contains(&f.span.start)) || row > end_row {
                return Err(error());
            }
        }
        let quoted = name.starts_with('\'') && name.ends_with('\'') && name.len() > 2;
        if name.is_empty()
            || name.contains(['[', ']', ':', '!'])
            || (!quoted
                && !name
                    .chars()
                    .all(|c| c.is_alphanumeric() || c == '_' || c == '.'))
            || range.next().is_some()
            || sheet.is_some_and(|s: &str| s.trim_matches('\'') != name.trim_matches('\''))
        {
            return Err(error());
        }
        sheet = Some(name);
    }
    Ok(sheet.unwrap_or("Sheet1").into())
}
fn column(mut i: usize) -> String {
    let mut out = String::new();
    while i > 0 {
        i -= 1;
        out.insert(0, (b'A' + (i % 26) as u8) as char);
        i /= 26
    }
    out
}
/// Worksheet columns of a series, from 1: its categories (outer levels
/// first) or X values, its values, and its bubble sizes (0 for none).
struct Cols {
    lead: usize,
    width: usize,
    val: usize,
    size: usize,
}
/// Series with the same categories and X values share the leading columns.
fn layout(data: &[ChartSeriesData]) -> Vec<Cols> {
    let shared = data.windows(2).all(|p| {
        p[0].categories == p[1].categories
            && p[0].multi_level_categories == p[1].multi_level_categories
            && p[0].x_values == p[1].x_values
    });
    let (mut next, mut lead) = (1, 1);
    data.iter()
        .enumerate()
        .map(|(i, s)| {
            let width = 1 + s.multi_level_categories.len();
            if i == 0 || !shared {
                lead = next;
                next += width;
            }
            let val = next;
            next += 1;
            let size = if s.bubble_sizes.is_empty() {
                0
            } else {
                next += 1;
                next - 1
            };
            Cols {
                lead,
                width,
                val,
                size,
            }
        })
        .collect()
}
fn range(sheet: &str, first: usize, last: usize, rows: usize) -> String {
    format!(
        "{sheet}!${}$2:${}${}",
        column(first),
        column(last),
        rows.max(1) + 1
    )
}
fn numbers(v: &[Option<f64>]) -> Vec<String> {
    v.iter()
        .map(|n| {
            n.filter(|v| v.is_finite())
                .map(|n| n.to_string())
                .unwrap_or_default()
        })
        .collect()
}
fn pts(values: &[String]) -> String {
    let mut out = String::new();
    for (idx, s) in values.iter().enumerate().filter(|(_, s)| !s.is_empty()) {
        out += &format!(
            r#"<c:pt idx="{idx}"><c:v>{}</c:v></c:pt>"#,
            xml_escape_text(s)
        );
    }
    out
}
fn reference(tag: &str, kind: &str, formula: &str, values: &[String]) -> String {
    let mut out = format!(
        r#"<c:{tag}><c:{kind}Ref><c:f>{}</c:f><c:{kind}Cache>"#,
        xml_escape_text(formula)
    );
    if kind == "num" {
        out += "<c:formatCode>General</c:formatCode>"
    }
    out += &format!(r#"<c:ptCount val="{}"/>{}"#, values.len(), pts(values));
    out + &format!("</c:{kind}Cache></c:{kind}Ref></c:{tag}>")
}
fn sp_pr(color: &ColorSpec, kind: ChartKind) -> String {
    let fill = format!("<a:solidFill>{}</a:solidFill>", color_xml(color));
    if line_like(kind) {
        format!("<c:spPr><a:ln>{fill}</a:ln></c:spPr>")
    } else {
        format!("<c:spPr>{fill}</c:spPr>")
    }
}
/// One `c:ser` per series, numbered across the chart. `kinds` gives each
/// series the family it is written for.
fn write_series(data: &[ChartSeriesData], kinds: &[ChartKind], sheet: &str) -> Vec<String> {
    data.iter()
        .zip(layout(data))
        .enumerate()
        .map(|(i, (s, c))| {
            let kind = kinds.get(i).copied().unwrap_or(Col);
            let mut out = format!(r#"<c:ser><c:idx val="{i}"/><c:order val="{i}"/>"#);
            let name = format!("{sheet}!${}$1", column(c.val));
            out += &reference("tx", "str", &name, std::slice::from_ref(&s.name));
            if let Some(color) = &s.color {
                out += &sp_pr(color, kind)
            }
            for (idx, color) in &s.point_colors {
                out += &format!(
                    r#"<c:dPt><c:idx val="{idx}"/>{}</c:dPt>"#,
                    sp_pr(color, kind)
                );
            }
            let values = range(sheet, c.val, c.val, s.values.len());
            if xy(kind) {
                let x = range(sheet, c.lead, c.lead, s.x_values.len());
                out += &reference("xVal", "num", &x, &numbers(&s.x_values));
                out += &reference("yVal", "num", &values, &numbers(&s.values));
            } else {
                let last = c.lead + c.width - 1;
                if s.multi_level_categories.is_empty() {
                    let cats = range(sheet, c.lead, last, s.categories.len());
                    out += &reference("cat", "str", &cats, &s.categories);
                } else {
                    let lvls: Vec<&Vec<String>> = std::iter::once(&s.categories)
                        .chain(&s.multi_level_categories)
                        .collect();
                    let n = lvls.iter().map(|l| l.len()).max().unwrap_or(0);
                    out += &format!(
                        r#"<c:cat><c:multiLvlStrRef><c:f>{}</c:f><c:multiLvlStrCache><c:ptCount val="{n}"/>"#,
                        xml_escape_text(&range(sheet, c.lead, last, n))
                    );
                    for l in lvls {
                        out += &format!("<c:lvl>{}</c:lvl>", pts(l))
                    }
                    out += "</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>";
                }
                out += &reference("val", "num", &values, &numbers(&s.values));
            }
            if kind == Bubble {
                if c.size > 0 {
                    let sizes = range(sheet, c.size, c.size, s.bubble_sizes.len());
                    out += &reference("bubbleSize", "num", &sizes, &numbers(&s.bubble_sizes));
                }
                out += &cb("bubble3D", false);
            }
            out + "</c:ser>"
        })
        .collect()
}
fn grouped(kind: ChartKind) -> bool {
    matches!(kind, Col | Bar | Bar3D | Line | Line3D | Area | Area3D)
}
fn grouping(g: Option<ChartGrouping>, kind: ChartKind) -> String {
    let val = match g {
        Some(Stacked) => "stacked",
        Some(PercentStacked) => "percentStacked",
        Some(Standard) if kind == Bar3D => "standard",
        _ if bar_like(kind) => "clustered",
        _ => "standard",
    };
    cv("grouping", val)
}
fn family(
    kind: ChartKind,
    g: Option<ChartGrouping>,
    ids: &[u32],
) -> Result<(&'static str, String, String)> {
    let tag = match kind {
        Col | Bar => "barChart",
        Bar3D => "bar3DChart",
        Line => "lineChart",
        Line3D => "line3DChart",
        Area => "areaChart",
        Area3D => "area3DChart",
        Pie => "pieChart",
        Pie3D => "pie3DChart",
        Doughnut => "doughnutChart",
        OfPie => "ofPieChart",
        Scatter => "scatterChart",
        Bubble => "bubbleChart",
        Radar => "radarChart",
        Stock => "stockChart",
        _ => return Err(PptxError::Unsupported(format!("{kind:?} chart edit"))),
    };
    let mut start = match kind {
        Col | Bar3D => cv("barDir", "col"),
        Bar => cv("barDir", "bar"),
        OfPie => cv("ofPieType", "pie"),
        Radar => cv("radarStyle", "marker"),
        Scatter => cv("scatterStyle", "lineMarker"),
        _ => String::new(),
    };
    if grouped(kind) {
        start += &grouping(g, kind)
    } else if pie_like(kind) {
        start += &cb("varyColors", true)
    }
    let mut end = if kind == Doughnut {
        cv("holeSize", 50)
    } else {
        String::new()
    };
    for id in ids {
        end += &cv("axId", id);
    }
    Ok((tag, start, end))
}
/// Default axes of a family: category (X for XY charts), value, then the
/// series axis of a 3D line chart. Secondary axes hide their category axis
/// and put the value axis on the far side.
fn axes(kind: ChartKind, ids: &[u32], secondary: bool) -> String {
    let mut out = String::new();
    for (i, id) in ids.iter().enumerate() {
        let name = match i {
            0 if !xy(kind) => "catAx",
            2 => "serAx",
            _ => "valAx",
        };
        let pos = if secondary && i == 1 {
            if kind == Bar {
                "t"
            } else {
                "r"
            }
        } else if (i != 1) ^ (kind == Bar) {
            "b"
        } else {
            "l"
        };
        out += &format!(
            r#"<c:{name}><c:axId val="{id}"/><c:scaling><c:orientation val="minMax"/></c:scaling>{}{}{}"#,
            cb("delete", secondary && i == 0),
            cv("axPos", pos),
            cv("crossAx", ids[usize::from(i != 1)])
        );
        if secondary && i == 1 {
            out += &cv("crosses", "max")
        }
        out += &format!("</c:{name}>");
    }
    out
}
/// Families and axes for `plots`. A plot after the first shares the primary
/// axes unless it names its own or one of its series is on the secondary axis.
fn plot_area(
    plots: &[ChartPlot],
    data: &[ChartSeriesData],
    sheet: &str,
) -> Result<(String, String)> {
    let mut kinds = vec![Col; data.len()];
    for plot in plots {
        for &i in &plot.series {
            if let Some(k) = kinds.get_mut(i) {
                *k = plot.kind
            }
        }
    }
    let ser = write_series(data, &kinds, sheet);
    let mut used: BTreeSet<u32> = plots.iter().flat_map(|p| p.axis_ids.clone()).collect();
    let mut defined = BTreeSet::new();
    let mut primary: Vec<u32> = vec![];
    let (mut families, mut axis_xml) = (String::new(), String::new());
    for (n, plot) in plots.iter().enumerate() {
        let count = axis_count(plot.kind);
        let secondary = n > 0
            && plot
                .series
                .iter()
                .any(|&i| data.get(i).is_some_and(|s| s.secondary_axis));
        let ids = if plot.axis_ids.len() == count {
            plot.axis_ids.clone()
        } else if !secondary && primary.len() == count {
            primary.clone()
        } else {
            let ids: Vec<u32> = (1..).filter(|id| !used.contains(id)).take(count).collect();
            used.extend(&ids);
            ids
        };
        if !ids.is_empty() && !defined.contains(&ids[0]) {
            axis_xml += &axes(plot.kind, &ids, !primary.is_empty() && ids != primary);
            defined.extend(ids.iter().copied());
        }
        if primary.is_empty() {
            primary.clone_from(&ids)
        }
        let (tag, start, end) = family(plot.kind, plot.grouping, &ids)?;
        let body: String = plot
            .series
            .iter()
            .filter_map(|&i| ser.get(i).map(String::as_str))
            .collect();
        families += &format!("<c:{tag}>{start}{body}{end}</c:{tag}>");
    }
    Ok((families, axis_xml))
}
fn build(p: &ChartEditPayload) -> Result<String> {
    let data = p.series.as_deref().unwrap_or_default();
    let single = [ChartPlot {
        kind: p.kind.unwrap_or(Col),
        grouping: p.grouping,
        series: (0..data.len()).collect(),
        axis_ids: vec![],
    }];
    let plots = if p.plots.is_empty() {
        &single[..]
    } else {
        &p.plots[..]
    };
    let (families, axes) = plot_area(plots, data, "Sheet1")?;
    let style = p.style.map(|n| cv("style", n)).unwrap_or_default();
    let heading = p.title.as_deref().map(title).unwrap_or_default();
    Ok(format!(
        r#"<c:chartSpace xmlns:c="{C}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}">{style}<c:chart>{heading}<c:plotArea><c:layout/>{families}{axes}</c:plotArea></c:chart></c:chartSpace>"#
    ))
}
fn convert_axes(
    area: &Element,
    old: &Element,
    kind: ChartKind,
    edits: &mut Vec<Change>,
) -> Vec<u32> {
    let mut defs = BTreeMap::new();
    let mut after = old.span.end;
    let mut pairs = vec![axis_ids(old)];
    for child in area.children.iter().filter(|n| n.uri == C) {
        if kind_of(child).is_some() {
            after = child
                .alt_wrapper
                .as_ref()
                .map_or(child.span.end, |w| w.span.end);
            if child.span.start != old.span.start {
                pairs.push(axis_ids(child));
            }
        } else if is_axis(child) {
            if let Some(id) = cnum::<u32>(child, "axId") {
                defs.insert(id, child);
            }
        }
    }
    let mut siblings = BTreeSet::new();
    for id in pairs[1..].iter().flatten() {
        siblings.insert(*id);
        if let Some(cross) = defs.get(id).and_then(|axis| cnum::<u32>(axis, "crossAx")) {
            siblings.insert(cross);
        }
    }
    let mut ids = vec![];
    let count = axis_count(kind);
    if count > 0 {
        // Reuse a complete set, keeping primary/secondary axes and their formatting together.
        let compatible = |(i, id): (usize, &u32)| {
            let Some(axis) = defs.get(id) else {
                return false;
            };
            let right_type = match i {
                0 if !xy(kind) => matches!(axis.name.as_str(), "catAx" | "dateAx"),
                2 => axis.name == "serAx",
                _ => axis.name == "valAx",
            };
            let horizontal = (i == 0) ^ (kind == Bar);
            right_type
                && (i == 2
                    || cval(axis, "axPos").is_none_or(|p| matches!(p, "b" | "t") == horizontal))
        };
        if let Some(pair) = pairs
            .iter()
            .find(|pair| pair.len() == count && pair.iter().enumerate().all(compatible))
        {
            ids.clone_from(pair);
        } else {
            let mut used = siblings.clone();
            used.extend(&pairs[0]);
            used.extend(defs.keys());
            ids = (1..).filter(|id| !used.contains(id)).take(count).collect();
            edits.push((after..after, axes(kind, &ids, false)));
        }
    }
    for id in &pairs[0] {
        if !siblings.contains(id) && !ids.contains(id) {
            if let Some(axis) = defs.remove(id) {
                edits.push((axis.range(), String::new()));
            }
        }
    }
    ids
}

// The qualified tag name can share text with attributes, formulas and values.
fn tag_prefix<'a>(xml: &'a str, el: &Element) -> &'a str {
    let tag = el.open(xml)[1..]
        .split(|c: char| c.is_ascii_whitespace() || matches!(c, '/' | '>'))
        .next()
        .unwrap();
    &tag[..tag.len() - el.name.len()]
}
fn rename(xml: &str, el: &Element, name: &str, edits: &mut Vec<Change>) {
    let prefix_len = tag_prefix(xml, el).len();
    let mut change = |start| {
        let pos = start + prefix_len;
        edits.push((pos..pos + el.name.len(), name.into()));
    };
    change(el.span.start + 1);
    if el.close < el.span.end {
        change(el.close + 2);
    }
}
/// Series children each chart family's series type allows.
fn allowed(kind: ChartKind, name: &str) -> bool {
    match name {
        "invertIfNegative" => bar_like(kind) || kind == Bubble,
        "shape" => bar_like(kind),
        "marker" => line_like(kind) || kind == Line3D,
        "smooth" => matches!(kind, Line | Line3D | Stock | Scatter),
        "trendline" | "errBars" => !pie_like(kind) && kind != Radar,
        "explosion" => pie_like(kind),
        "pictureOptions" => matches!(kind, Col | Bar | Bar3D | Area | Area3D),
        "bubbleSize" | "bubble3D" => kind == Bubble,
        _ => true,
    }
}
fn convert_series(
    xml: &str,
    ser: &Element,
    kind: ChartKind,
    edits: &mut Vec<Change>,
) -> Result<()> {
    for el in ser.children.iter().filter(|n| n.uri == C) {
        if !allowed(kind, &el.name) {
            edits.push((el.range(), String::new()));
            continue;
        }
        let to = match (xy(kind), el.name.as_str()) {
            (true, "cat") => "xVal",
            (true, "val") => "yVal",
            (true, _) => continue,
            (false, "xVal") => "cat",
            (false, "yVal") => "val",
            _ => continue,
        };
        rename(xml, el, to, edits);
        if to == "xVal" {
            if points(Some(el))
                .iter()
                .any(|x| !x.is_empty() && finite(x).is_none())
            {
                return Err(data_error("scatter requires numeric X values"));
            }
            for source in el.children.iter().filter(|n| n.uri == C) {
                match source.name.as_str() {
                    "strLit" => rename(xml, source, "numLit", edits),
                    "strRef" => {
                        rename(xml, source, "numRef", edits);
                        if let Some(cache) = source.child(C, "strCache") {
                            rename(xml, cache, "numCache", edits);
                        }
                    }
                    _ => {}
                }
            }
        }
    }
    Ok(())
}
fn title(s: &str) -> String {
    format!(
        r#"<c:title xmlns:c="{C}" xmlns:a="{NS_DML}"><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{}</a:t></a:r></a:p></c:rich></c:tx></c:title>"#,
        xml_escape_text(s)
    )
}
fn cache_nodes(item: &Element) -> Option<(&Element, &Element)> {
    let reference = item
        .child(C, "numRef")
        .or_else(|| item.child(C, "strRef"))?;
    Some((
        reference.child(C, "f")?,
        reference
            .child(C, "numCache")
            .or_else(|| reference.child(C, "strCache"))?,
    ))
}
// Change only the data children of matching series. Excel stores point styles,
// trendlines and stable series IDs alongside the references.
fn patch_series(
    xml: &str,
    old: &Element,
    kind: ChartKind,
    series: &str,
    edits: &mut Vec<Change>,
) -> Result<()> {
    let fresh = format!(r#"<root xmlns:c="{C}" xmlns:a="{NS_DML}">{series}</root>"#);
    let new = parse(&fresh)?;
    let mut existing = old.children.iter().filter(|n| n.is(C, "ser"));
    for next in &new.children {
        let Some(prev) = existing.next() else {
            edits.push(place(
                xml,
                old,
                "ser",
                FAMILY_ORDER,
                fresh[next.range()].into(),
            ));
            continue;
        };
        let dpt: String = next
            .children
            .iter()
            .filter(|n| n.name == "dPt")
            .map(|n| &fresh[n.range()])
            .collect();
        if !dpt.is_empty() {
            edits.extend(replace(xml, prev, "dPt", Some(dpt), SERIES_ORDER));
        }
        for item in next
            .children
            .iter()
            .filter(|n| !matches!(n.name.as_str(), "idx" | "order" | "dPt"))
        {
            let key = item.name.as_str();
            if let Some(before) = prev.child(C, key) {
                if key == "spPr" {
                    if let Some(parent) = color_parent(before, kind) {
                        let value = color_parent(item, kind).unwrap().a("solidFill").unwrap();
                        let fill = parent.children.iter().find(|n| {
                            n.uri == NS_DML
                                && matches!(
                                    n.name.as_str(),
                                    "noFill"
                                        | "solidFill"
                                        | "gradFill"
                                        | "blipFill"
                                        | "pattFill"
                                        | "grpFill"
                                )
                        });
                        let at = parent
                            .children
                            .iter()
                            .find(|n| !matches!(n.name.as_str(), "xfrm" | "prstGeom" | "custGeom"))
                            .map_or(parent.close, |n| n.span.start);
                        edits.push(crate::shapes::put_child(
                            xml,
                            parent,
                            fill,
                            at,
                            fresh[value.range()].into(),
                        ));
                    } else {
                        let line = item.a("ln").unwrap();
                        let following = before.children.iter().find(|n| {
                            matches!(
                                n.name.as_str(),
                                "effectLst" | "effectDag" | "scene3d" | "sp3d" | "extLst"
                            )
                        });
                        edits.push(insert(xml, before, following, fresh[line.range()].into()));
                    }
                    continue;
                }
                if let Some((formula, points)) = cache_nodes(before) {
                    if let Some((new_formula, new_points)) =
                        cache_nodes(item).filter(|(_, n)| n.name == points.name)
                    {
                        edits.push((formula.range(), fresh[new_formula.range()].into()));
                        let is_point = |n: &&Element| n.is(C, "ptCount") || n.is(C, "pt");
                        let mut children = points.children.iter().filter(is_point);
                        let values = new_points
                            .children
                            .iter()
                            .filter(is_point)
                            .map(|n| &fresh[n.range()])
                            .collect::<String>();
                        if let Some(first) = children.next() {
                            edits.push((first.range(), values));
                            edits.extend(children.map(|n| (n.range(), String::new())));
                        } else {
                            edits.push(append(xml, points, values))
                        }
                        continue;
                    }
                }
                edits.push((before.range(), fresh[item.range()].into()));
            } else {
                edits.push(place(
                    xml,
                    prev,
                    key,
                    SERIES_ORDER,
                    fresh[item.range()].into(),
                ));
            }
        }
    }
    edits.extend(existing.map(|n| (n.range(), String::new())));
    Ok(())
}
fn declare(xml: &str) -> Result<String> {
    let root = parse(xml)?;
    let mut tag = root.open(xml).to_owned();
    for (prefix, ns) in [("c", C), ("a", NS_DML)] {
        if root.namespaces.get(prefix).is_none_or(|v| v != ns) {
            tag = patch_attr(&tag, &format!("xmlns:{prefix}"), Some(ns))?
        }
    }
    splice(xml, vec![(root.span.start..root.body, tag)])
}
fn update(xml: &str, p: &ChartEditPayload, summary: &ChartSummary) -> Result<String> {
    if summary.chart_ex {
        return update_ex(xml, p, summary);
    }
    let root = parse(xml)?;
    let ch = chart(&root)?;
    let (area, families) = plot(&root)?;
    let (old, prev) = families[0];
    let kind = p.kind.unwrap_or(prev);
    let mut edits = vec![];
    if let Some(s) = &p.title {
        let value = title(s);
        if let Some(n) = ch.child(C, "title") {
            let tx = n.child(C, "tx").unwrap_or(n);
            let mut paragraphs = tx
                .child(C, "rich")
                .into_iter()
                .flat_map(|rich| &rich.children)
                .filter(|p| p.is(NS_DML, "p"));
            let first = paragraphs.next().unwrap_or(tx);
            let texts: Vec<_> = nodes(first)
                .filter(|n| n.is(NS_DML, "t") && n.close < n.span.end)
                .collect();
            if texts.is_empty() {
                edits.push((n.range(), value))
            } else {
                edits.extend(paragraphs.map(|p| (p.range(), String::new())));
                for (i, t) in texts.iter().enumerate() {
                    edits.push((
                        t.body..t.close,
                        if i == 0 {
                            xml_escape_text(s).into_owned()
                        } else {
                            String::new()
                        },
                    ))
                }
            }
        } else {
            edits.push(insert(xml, ch, ch.children.first(), value))
        }
    }
    if let Some(style) = p.style {
        if let Some(n) = root.child(C, "style") {
            edits.push((
                n.span.start..n.body,
                patch_attr(n.open(xml), "val", Some(&style.to_string()))?,
            ))
        } else {
            edits.push(insert(
                xml,
                &root,
                root.children.iter().find(|n| {
                    matches!(
                        n.name.as_str(),
                        "clrMapOvr" | "pivotSource" | "protection" | "chart"
                    )
                }),
                format!(r#"<c:style xmlns:c="{C}" val="{style}"/>"#),
            ))
        }
    }
    let restructure = !p.plots.is_empty() && p.plots != summary.plots;
    let mut written = vec![];
    if let Some(data) = &p.series {
        if summary.external_data {
            return Err(data_error("linked or unsupported workbook"));
        }
        let sheet = sheet_name(&root)?;
        if restructure {
            let (fams, axes) = plot_area(&p.plots, data, &sheet)?;
            let mut content = Some(fams + &axes);
            for n in area
                .children
                .iter()
                .filter(|n| kind_of(n).is_some() || is_axis(n))
            {
                edits.push((n.range(), content.take().unwrap_or_default()));
            }
        } else {
            let mut kinds = vec![kind; data.len()];
            for plot in summary.plots.iter().skip(1) {
                for &i in &plot.series {
                    if let Some(k) = kinds.get_mut(i) {
                        *k = plot.kind
                    }
                }
            }
            written = write_series(data, &kinds, &sheet);
        }
    } else if restructure {
        return Err(data_error(
            "supply series and workbook_bytes to change plots",
        ));
    }
    // Each family keeps its own series; new ones join the primary family.
    let own = |n: usize| -> String {
        let mut idx = summary
            .plots
            .get(n)
            .map(|p| p.series.clone())
            .unwrap_or_default();
        if n == 0 {
            idx.extend(summary.series.len()..written.len());
        }
        idx.iter()
            .filter_map(|&i| written.get(i).map(String::as_str))
            .collect()
    };
    if !restructure && kind != prev {
        let ser = own(0);
        let ids = convert_axes(area, old, kind, &mut edits);
        let (tag, mut start, end) = family(kind, p.grouping.or(summary.grouping), &ids)?;
        rename(xml, old, tag, &mut edits);
        if old.open(xml).ends_with("/>") {
            let prefix = tag_prefix(xml, old);
            edits.push((
                old.body - 2..old.body,
                format!(">{start}{ser}{end}</{prefix}{tag}>"),
            ));
        } else {
            for child in old.children.iter().filter(|n| n.uri == C) {
                match child.name.as_str() {
                    "ser" if p.series.is_none() => convert_series(xml, child, kind, &mut edits)?,
                    "ser" | "barDir" | "grouping" | "varyColors" | "scatterStyle" | "axId"
                    | "gapWidth" | "overlap" | "serLines" | "dropLines" | "hiLowLines"
                    | "upDownBars" | "marker" | "smooth" | "firstSliceAng" | "holeSize"
                    | "ofPieType" | "radarStyle" | "gapDepth" | "shape" | "splitType"
                    | "splitPos" | "custSplit" | "secondPieSize" | "bubble3D" | "bubbleScale"
                    | "showNegBubbles" | "sizeRepresents" => {
                        edits.push((child.range(), String::new()));
                    }
                    _ => {}
                }
            }
            start += &ser;
            edits.push((old.body..old.body, start));
            edits.push(append(xml, old, end));
        }
    } else if !restructure {
        if p.grouping.is_some() && grouped(kind) {
            let group = grouping(p.grouping, kind);
            edits.push(match old.child(C, "grouping") {
                Some(n) => (n.range(), group),
                None => place(xml, old, "grouping", FAMILY_ORDER, group),
            });
        }
        if p.series.is_some() {
            patch_series(xml, old, kind, &own(0), &mut edits)?;
        }
    }
    if p.series.is_some() && !restructure {
        for (n, &(f, k)) in families.iter().enumerate().skip(1) {
            patch_series(xml, f, k, &own(n), &mut edits)?;
        }
    }
    let touched = p.series.is_some() || kind != prev || p.grouping.is_some();
    let xml = splice(xml, edits)?;
    apply(if touched { declare(&xml)? } else { xml }, p)
}

/// Elements of a standard chart that option edits address. Series are
/// numbered across all families, as in `ChartSummary::series`.
#[derive(Clone, Copy)]
enum At {
    Space,
    Chart,
    Legend,
    Area,
    Families,
    Family(usize),
    Series(usize),
    AllSeries,
    Marker(usize),
    Axis(u32),
    Scaling(u32),
}
fn find(root: &Element, at: At) -> Vec<&Element> {
    let ch = root.child(C, "chart");
    let area = ch.and_then(|c| c.child(C, "plotArea"));
    let children = area.map_or(&[][..], |a| &a.children[..]);
    let fams: Vec<&Element> = children.iter().filter(|n| kind_of(n).is_some()).collect();
    let sers: Vec<&Element> = fams
        .iter()
        .flat_map(|&f| f.children.iter().filter(|s| s.is(C, "ser")))
        .collect();
    let axis = |id: u32| {
        children
            .iter()
            .find(|n| is_axis(n) && cnum::<u32>(n, "axId") == Some(id))
    };
    match at {
        At::Space => vec![root],
        At::Chart => ch.into_iter().collect(),
        At::Legend => ch.and_then(|c| c.child(C, "legend")).into_iter().collect(),
        At::Area => area.into_iter().collect(),
        At::Families => fams
            .into_iter()
            .filter(|f| kind_of(f) != Some(Unsupported))
            .collect(),
        At::Family(i) => fams.get(i).copied().into_iter().collect(),
        At::Series(i) => sers.get(i).copied().into_iter().collect(),
        At::AllSeries => sers,
        At::Marker(i) => sers
            .get(i)
            .and_then(|s| s.child(C, "marker"))
            .into_iter()
            .collect(),
        At::Axis(id) => axis(id).into_iter().collect(),
        At::Scaling(id) => axis(id)
            .and_then(|a| a.child(C, "scaling"))
            .into_iter()
            .collect(),
    }
}
/// Inserts `value` among the children of `parent` in schema `order`.
fn place(xml: &str, parent: &Element, name: &str, order: &str, value: String) -> Change {
    let rank = |n: &str| {
        order
            .split_ascii_whitespace()
            .position(|o| o == n || o.strip_prefix('*').is_some_and(|s| n.ends_with(s)))
    };
    let me = rank(name);
    match parent
        .children
        .iter()
        .find(|n| n.uri == parent.uri && rank(&n.name) > me)
    {
        Some(n) => {
            let at = n
                .alt_wrapper
                .as_ref()
                .map_or(n.span.start, |w| w.span.start);
            (at..at, value)
        }
        None => insert(xml, parent, None, value),
    }
}
/// Replaces every `name` child of `parent` with `value`; None removes them.
fn replace(
    xml: &str,
    parent: &Element,
    name: &str,
    value: Option<String>,
    order: &str,
) -> Vec<Change> {
    let old: Vec<&Element> = parent
        .children
        .iter()
        .filter(|n| n.uri == parent.uri && n.name == name)
        .collect();
    let mut edits: Vec<Change> = old.iter().map(|n| (n.range(), String::new())).collect();
    if let Some(v) = value {
        edits.push(match old.first() {
            Some(n) => (n.span.start..n.span.start, v),
            None => place(xml, parent, name, order, v),
        });
    }
    edits
}
fn put(xml: &str, at: At, name: &str, value: Option<String>, order: &str) -> Result<String> {
    let root = parse(xml)?;
    let edits = find(&root, at)
        .into_iter()
        .flat_map(|n| replace(xml, n, name, value.clone(), order))
        .collect();
    splice(xml, edits)
}
/// Writes `<c:name val="v"/>`; None keeps the current value.
fn set(xml: &str, at: At, name: &str, v: Option<impl Display>, order: &str) -> Result<String> {
    match v {
        Some(v) => put(xml, at, name, Some(cv(name, v)), order),
        None => Ok(xml.into()),
    }
}
fn ensure(xml: &str, at: At, name: &str, order: &str) -> Result<String> {
    let root = parse(xml)?;
    let edits = find(&root, at)
        .into_iter()
        .filter(|n| n.child(C, name).is_none())
        .map(|n| place(xml, n, name, order, format!("<c:{name}/>")))
        .collect();
    splice(xml, edits)
}
fn for_series(mut xml: String, kinds: &[ChartKind], name: &str, value: &str) -> Result<String> {
    for (i, &k) in kinds.iter().enumerate() {
        if allowed(k, name) {
            xml = put(&xml, At::Series(i), name, Some(value.into()), SERIES_ORDER)?;
        }
    }
    Ok(xml)
}
fn labels(d: &ChartDataLabelSpec) -> String {
    let mut out = String::from("<c:dLbls>");
    if let Some(f) = &d.num_fmt {
        out += &num_fmt(f)
    }
    if let Some(p) = &d.position {
        out += &cv("dLblPos", p)
    }
    for (name, show) in [
        ("showLegendKey", false),
        ("showVal", d.show_value),
        ("showCatName", d.show_category),
        ("showSerName", d.show_series),
        ("showPercent", d.show_percent),
        ("showBubbleSize", false),
    ] {
        out += &cb(name, show)
    }
    out + "</c:dLbls>"
}
fn trend_xml(t: &ChartTrendlineSpec) -> String {
    let mut out = String::from("<c:trendline>");
    if let Some(n) = &t.name {
        out += &format!("<c:name>{}</c:name>", xml_escape_text(n))
    }
    out += &cv("trendlineType", &t.kind);
    if let Some(v) = t.order {
        out += &cv("order", v)
    }
    if let Some(v) = t.period {
        out += &cv("period", v)
    }
    if let Some(v) = t.forward {
        out += &cv("forward", v)
    }
    if let Some(v) = t.backward {
        out += &cv("backward", v)
    }
    out += &cb("dispRSqr", t.display_r_squared);
    out + &cb("dispEq", t.display_equation) + "</c:trendline>"
}
fn err_xml(e: &ChartErrorBarSpec) -> String {
    let mut out = String::from("<c:errBars>");
    if let Some(d) = &e.direction {
        out += &cv("errDir", d)
    }
    out += &cv("errBarType", &e.bar_type);
    out += &cv("errValType", &e.value_type);
    out += &cb("noEndCap", e.no_end_cap);
    if let Some(v) = e.value {
        out += &cv("val", v)
    }
    out + "</c:errBars>"
}
fn set_axis(mut xml: String, a: &ChartAxisSpec) -> Result<String> {
    let root = parse(&xml)?;
    if find(&root, At::Axis(a.id)).is_empty() {
        let name = match a.kind {
            ChartAxisKind::Category => "catAx",
            ChartAxisKind::Value => "valAx",
            ChartAxisKind::Date => "dateAx",
            ChartAxisKind::Series => "serAx",
        };
        let new = format!(
            r#"<c:{name}><c:axId val="{}"/><c:scaling/>{}{}{}</c:{name}>"#,
            a.id,
            cb("delete", false),
            cv("axPos", a.position.as_deref().unwrap_or("l")),
            cv("crossAx", a.cross_axis_id.unwrap_or_default())
        );
        if let Some(area) = find(&root, At::Area).first() {
            let edit = place(&xml, area, name, AREA_ORDER, new);
            xml = splice(&xml, vec![edit])?;
        }
    }
    let (at, sc) = (At::Axis(a.id), At::Scaling(a.id));
    let orientation = if a.reversed { "maxMin" } else { "minMax" };
    xml = put(
        &xml,
        sc,
        "orientation",
        Some(cv("orientation", orientation)),
        SCALING_ORDER,
    )?;
    xml = set(&xml, sc, "logBase", a.log_base, SCALING_ORDER)?;
    xml = set(&xml, sc, "max", a.max, SCALING_ORDER)?;
    xml = set(&xml, sc, "min", a.min, SCALING_ORDER)?;
    xml = put(&xml, at, "delete", Some(cb("delete", a.delete)), AXIS_ORDER)?;
    xml = set(&xml, at, "axPos", a.position.as_ref(), AXIS_ORDER)?;
    xml = if a.major_gridlines {
        ensure(&xml, at, "majorGridlines", AXIS_ORDER)?
    } else {
        put(&xml, at, "majorGridlines", None, AXIS_ORDER)?
    };
    if let Some(t) = &a.title {
        xml = put(&xml, at, "title", Some(title(t)), AXIS_ORDER)?
    }
    if let Some(f) = &a.num_fmt {
        xml = put(&xml, at, "numFmt", Some(num_fmt(f)), AXIS_ORDER)?
    }
    xml = set(&xml, at, "crossAx", a.cross_axis_id, AXIS_ORDER)?;
    set(&xml, at, "majorUnit", a.major_unit, AXIS_ORDER)
}
fn fill(xml: &str, at: At, f: &FillSpec, order: &str) -> Result<String> {
    let xml = ensure(xml, at, "spPr", order)?;
    let root = parse(&xml)?;
    let Some(sp) = find(&root, at).into_iter().find_map(|n| n.child(C, "spPr")) else {
        return Ok(xml);
    };
    let old = sp
        .children
        .iter()
        .find(|n| n.uri == NS_DML && FILLS.contains(&n.name.as_str()));
    let value = render_fill_xml(f)?;
    let edit = match old {
        Some(n) => (n.range(), value),
        None => insert(&xml, sp, sp.children.first(), value),
    };
    splice(&xml, vec![edit])
}
/// Writes the option fields of `p` into a standard chart. None keeps a
/// value, as for the rest of the payload.
fn apply(mut xml: String, p: &ChartEditPayload) -> Result<String> {
    let options = p.legend.is_some()
        || p.data_labels.is_some()
        || !p.axes.is_empty()
        || !p.trendlines.is_empty()
        || !p.error_bars.is_empty()
        || p.pie_opts.is_some()
        || p.line_scatter_opts.is_some()
        || p.bar_opts.is_some()
        || p.fill.is_some()
        || p.plot_fill.is_some();
    if !options {
        return Ok(xml);
    }
    xml = declare(&xml)?;
    let (fams, sers): (Vec<ChartKind>, Vec<ChartKind>) = {
        let root = parse(&xml)?;
        let (_, families) = plot(&root)?;
        let sers = families
            .iter()
            .flat_map(|&(n, k)| n.children.iter().filter(|s| s.is(C, "ser")).map(move |_| k))
            .collect();
        (families.iter().map(|f| f.1).collect(), sers)
    };
    if let Some(l) = &p.legend {
        if l.delete {
            xml = put(&xml, At::Chart, "legend", None, CHART_ORDER)?;
        } else {
            xml = ensure(&xml, At::Chart, "legend", CHART_ORDER)?;
            xml = set(
                &xml,
                At::Legend,
                "legendPos",
                l.position.as_ref(),
                LEGEND_ORDER,
            )?;
            xml = put(
                &xml,
                At::Legend,
                "overlay",
                Some(cb("overlay", l.overlay)),
                LEGEND_ORDER,
            )?;
        }
    }
    if let Some(d) = &p.data_labels {
        xml = put(&xml, At::AllSeries, "dLbls", None, SERIES_ORDER)?;
        xml = put(
            &xml,
            At::Families,
            "dLbls",
            (!d.delete).then(|| labels(d)),
            FAMILY_ORDER,
        )?;
    }
    if let Some(o) = &p.bar_opts {
        for (i, &k) in fams.iter().enumerate() {
            if bar_like(k) {
                xml = set(
                    &xml,
                    At::Family(i),
                    "gapWidth",
                    o.gap_width_pct,
                    FAMILY_ORDER,
                )?;
            }
            if matches!(k, Col | Bar) {
                xml = set(&xml, At::Family(i), "overlap", o.overlap_pct, FAMILY_ORDER)?;
            }
        }
        if let Some(v) = o.invert_if_negative {
            xml = for_series(xml, &sers, "invertIfNegative", &cb("invertIfNegative", v))?;
        }
    }
    if let Some(o) = &p.pie_opts {
        for (i, &k) in fams.iter().enumerate() {
            if matches!(k, Pie | Doughnut) {
                xml = set(
                    &xml,
                    At::Family(i),
                    "firstSliceAng",
                    o.first_slice_angle,
                    FAMILY_ORDER,
                )?;
            }
            if k == Doughnut {
                xml = set(
                    &xml,
                    At::Family(i),
                    "holeSize",
                    o.hole_size_pct,
                    FAMILY_ORDER,
                )?;
            }
        }
        if let Some(v) = o.explosion_pct {
            xml = for_series(xml, &sers, "explosion", &cv("explosion", v))?;
        }
    }
    if let Some(o) = &p.line_scatter_opts {
        for (i, &k) in fams.iter().enumerate() {
            if k == Scatter {
                xml = set(
                    &xml,
                    At::Family(i),
                    "scatterStyle",
                    o.scatter_style.as_ref(),
                    FAMILY_ORDER,
                )?;
            }
        }
        if let Some(m) = &o.marker {
            for (i, &k) in sers.iter().enumerate() {
                if allowed(k, "marker") {
                    xml = ensure(&xml, At::Series(i), "marker", SERIES_ORDER)?;
                    xml = set(&xml, At::Marker(i), "symbol", Some(m), MARKER_ORDER)?;
                }
            }
        }
        if let Some(v) = o.smooth {
            xml = for_series(xml, &sers, "smooth", &cb("smooth", v))?;
        }
        xml = set(
            &xml,
            At::Chart,
            "dispBlanksAs",
            o.disp_blanks_as.as_ref(),
            CHART_ORDER,
        )?;
    }
    let mut extras: BTreeMap<(usize, &str), String> = BTreeMap::new();
    for t in &p.trendlines {
        *extras.entry((t.series, "trendline")).or_default() += &trend_xml(t);
    }
    for e in &p.error_bars {
        *extras.entry((e.series, "errBars")).or_default() += &err_xml(e);
    }
    for ((s, name), value) in extras {
        if !sers.get(s).is_some_and(|&k| allowed(k, name)) {
            return Err(PptxError::Unsupported(format!("{name} on series {s}")));
        }
        xml = put(&xml, At::Series(s), name, Some(value), SERIES_ORDER)?;
    }
    for a in &p.axes {
        xml = set_axis(xml, a)?;
    }
    if let Some(f) = &p.fill {
        xml = fill(&xml, At::Space, f, SPACE_ORDER)?;
    }
    if let Some(f) = &p.plot_fill {
        xml = fill(&xml, At::Area, f, AREA_ORDER)?;
    }
    Ok(xml)
}

fn ex_text(s: &str) -> String {
    format!(
        "<cx:tx><cx:txData><cx:v>{}</cx:v></cx:txData></cx:tx>",
        xml_escape_text(s)
    )
}
fn ex_title(s: &str) -> String {
    format!(
        r#"<cx:title pos="t" align="ctr" overlay="0">{}</cx:title>"#,
        ex_text(s)
    )
}
fn ex_pos(pos: &Option<String>) -> String {
    pos.as_deref()
        .map(|p| format!(r#" pos="{}""#, xml_escape_attr(p)))
        .unwrap_or_default()
}
fn ex_legend(l: &ChartLegendSpec) -> String {
    format!(
        r#"<cx:legend{} align="ctr" overlay="{}"/>"#,
        ex_pos(&l.position),
        u8::from(l.overlay)
    )
}
fn ex_fmt(f: &Option<String>) -> String {
    f.as_deref()
        .map(|f| {
            format!(
                r#"<cx:numFmt formatCode="{}" sourceLinked="0"/>"#,
                xml_escape_attr(f)
            )
        })
        .unwrap_or_default()
}
fn ex_labels(d: &ChartDataLabelSpec) -> String {
    format!(
        r#"<cx:dataLabels{}>{}<cx:visibility seriesName="{}" categoryName="{}" value="{}"/></cx:dataLabels>"#,
        ex_pos(&d.position),
        ex_fmt(&d.num_fmt),
        u8::from(d.show_series),
        u8::from(d.show_category),
        u8::from(d.show_value)
    )
}
fn ex_axis(a: &ChartAxisSpec) -> String {
    let attr = |k: &str, v: Option<f64>| v.map(|v| format!(r#" {k}="{v}""#)).unwrap_or_default();
    let scaling = if a.kind == ChartAxisKind::Value {
        format!(
            "<cx:valScaling{}{}{}/>",
            attr("max", a.max),
            attr("min", a.min),
            attr("majorUnit", a.major_unit)
        )
    } else {
        "<cx:catScaling/>".into()
    };
    let title = a
        .title
        .as_deref()
        .map(|t| format!("<cx:title>{}</cx:title>", ex_text(t)))
        .unwrap_or_default();
    let grid = if a.major_gridlines {
        "<cx:majorGridlines/>"
    } else {
        ""
    };
    format!(
        r#"<cx:axis id="{}"{}>{scaling}{title}{grid}<cx:tickLabels/>{}</cx:axis>"#,
        a.id,
        if a.delete { r#" hidden="1""# } else { "" },
        ex_fmt(&a.num_fmt)
    )
}
/// The `cx:data` blocks and `cx:series` of a ChartEx chart, one block per series.
fn write_ex(
    data: &[ChartSeriesData],
    kind: ChartKind,
    sheet: &str,
    labels: Option<&ChartDataLabelSpec>,
) -> Result<(String, String)> {
    let layout_id = EX_LAYOUTS
        .iter()
        .find(|e| e.0 == kind)
        .ok_or_else(|| PptxError::Unsupported(format!("{kind:?} chartEx")))?
        .1;
    let props = match kind {
        Treemap => r#"<cx:layoutPr><cx:parentLabelLayout val="overlapping"/></cx:layoutPr>"#,
        Histogram => r#"<cx:layoutPr><cx:binning intervalClosed="r"/></cx:layoutPr>"#,
        BoxWhisker => r#"<cx:layoutPr><cx:statistics quartileMethod="exclusive"/></cx:layoutPr>"#,
        _ => "",
    };
    let labels = labels
        .filter(|d| !d.delete)
        .map(ex_labels)
        .unwrap_or_default();
    let ex_pts = |v: &[String]| -> String {
        v.iter()
            .enumerate()
            .filter(|(_, s)| !s.is_empty())
            .map(|(i, s)| format!(r#"<cx:pt idx="{i}">{}</cx:pt>"#, xml_escape_text(s)))
            .collect()
    };
    let (mut blocks, mut series) = (String::new(), String::new());
    for (i, (s, c)) in data.iter().zip(layout(data)).enumerate() {
        blocks += &format!(r#"<cx:data id="{i}">"#);
        if !s.categories.is_empty() {
            let cats = range(sheet, c.lead, c.lead + c.width - 1, s.categories.len());
            blocks += &format!(
                r#"<cx:strDim type="cat"><cx:f>{}</cx:f>"#,
                xml_escape_text(&cats)
            );
            for l in std::iter::once(&s.categories).chain(&s.multi_level_categories) {
                blocks += &format!(r#"<cx:lvl ptCount="{}">{}</cx:lvl>"#, l.len(), ex_pts(l));
            }
            blocks += "</cx:strDim>";
        }
        let dim = if matches!(kind, Treemap | Sunburst) {
            "size"
        } else {
            "val"
        };
        blocks += &format!(
            r#"<cx:numDim type="{dim}"><cx:f>{}</cx:f><cx:lvl ptCount="{}" formatCode="General">{}</cx:lvl></cx:numDim></cx:data>"#,
            xml_escape_text(&range(sheet, c.val, c.val, s.values.len())),
            s.values.len(),
            ex_pts(&numbers(&s.values))
        );
        series += &format!(
            r#"<cx:series layoutId="{layout_id}"><cx:tx><cx:txData><cx:f>{}</cx:f><cx:v>{}</cx:v></cx:txData></cx:tx>{labels}<cx:dataId val="{i}"/>{props}</cx:series>"#,
            xml_escape_text(&format!("{sheet}!${}$1", column(c.val))),
            xml_escape_text(&s.name)
        );
    }
    Ok((blocks, series))
}
fn build_ex(p: &ChartEditPayload) -> Result<String> {
    let kind = p.kind.unwrap_or(Waterfall);
    let data = p.series.as_deref().unwrap_or_default();
    let (blocks, series) = write_ex(data, kind, "Sheet1", p.data_labels.as_ref())?;
    let axis = |id, kind| ChartAxisSpec {
        id,
        kind,
        major_gridlines: kind == ChartAxisKind::Value,
        ..Default::default()
    };
    let mut axes = match kind {
        Treemap | Sunburst => vec![],
        Funnel => vec![axis(0, ChartAxisKind::Category)],
        _ => vec![
            axis(0, ChartAxisKind::Category),
            axis(1, ChartAxisKind::Value),
        ],
    };
    for a in &p.axes {
        match axes.iter_mut().find(|x| x.id == a.id) {
            Some(x) => *x = a.clone(),
            None => axes.push(a.clone()),
        }
    }
    let axes: String = axes.iter().map(ex_axis).collect();
    let title = p.title.as_deref().map(ex_title).unwrap_or_default();
    let legend = p
        .legend
        .as_ref()
        .filter(|l| !l.delete)
        .map(ex_legend)
        .unwrap_or_default();
    Ok(format!(
        r#"<cx:chartSpace xmlns:cx="{CX}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><cx:chartData>{blocks}</cx:chartData><cx:chart>{title}<cx:plotArea><cx:plotAreaRegion>{series}</cx:plotAreaRegion>{axes}</cx:plotArea>{legend}</cx:chart></cx:chartSpace>"#
    ))
}
/// Title, legend, family, axes, labels and data of a ChartEx part. Series
/// edits rewrite the data blocks and series, keeping the workbook link.
fn update_ex(xml: &str, p: &ChartEditPayload, summary: &ChartSummary) -> Result<String> {
    const CHART_EX_ORDER: &str = "title plotArea legend extLst";
    const SERIES_EX_ORDER: &str =
        "tx spPr valueColors valueColorPositions dataPt dataLabels dataId layoutPr axisId extLst";
    let root = parse(xml)?;
    let missing = |name: &str| PptxError::NotFound(format!("cx:{name}"));
    let ch = cx(&root, "chart").ok_or_else(|| missing("chart"))?;
    let area = cx(ch, "plotArea").ok_or_else(|| missing("plotArea"))?;
    let region = cx(area, "plotAreaRegion").ok_or_else(|| missing("plotAreaRegion"))?;
    let kind = p.kind.unwrap_or(summary.kind);
    let mut edits = vec![];
    if let Some(t) = &p.title {
        edits.extend(replace(xml, ch, "title", Some(ex_title(t)), CHART_EX_ORDER));
    }
    if let Some(l) = &p.legend {
        let value = (!l.delete).then(|| ex_legend(l));
        edits.extend(replace(xml, ch, "legend", value, CHART_EX_ORDER));
    }
    if let Some(data) = &p.series {
        if summary.external_data {
            return Err(data_error("linked or unsupported workbook"));
        }
        let sheet = sheet_name(&root)?;
        let (blocks, series) = write_ex(data, kind, &sheet, p.data_labels.as_ref())?;
        let chart_data = cx(&root, "chartData").ok_or_else(|| missing("chartData"))?;
        edits.extend(replace(
            xml,
            chart_data,
            "data",
            Some(blocks),
            "externalData data extLst",
        ));
        edits.extend(replace(
            xml,
            region,
            "series",
            Some(series),
            "plotSurface series extLst",
        ));
    } else {
        let layout_id = EX_LAYOUTS.iter().find(|e| e.0 == kind).map(|e| e.1);
        for s in region.children.iter().filter(|n| n.is(CX, "series")) {
            if let Some(id) = layout_id.filter(|_| p.kind.is_some()) {
                edits.push((
                    s.span.start..s.body,
                    patch_attr(s.open(xml), "layoutId", Some(id))?,
                ));
            }
            if let Some(d) = &p.data_labels {
                let value = (!d.delete).then(|| ex_labels(d));
                edits.extend(replace(xml, s, "dataLabels", value, SERIES_EX_ORDER));
            }
        }
    }
    for a in &p.axes {
        let value = ex_axis(a);
        edits.push(
            match area
                .children
                .iter()
                .find(|n| n.is(CX, "axis") && n.num("id") == Some(a.id))
            {
                Some(n) => (n.range(), value),
                None => place(xml, area, "axis", "plotAreaRegion axis spPr extLst", value),
            },
        );
    }
    splice(xml, edits)
}
fn attach(w: &mut WorkingParts<'_>, path: &str, xml: &str, book: &str) -> Result<String> {
    let rid = link(w, path, PACKAGE, book)?;
    let root = parse(xml)?;
    let change = match cx(&root, "chartData") {
        Some(data) => insert(
            xml,
            data,
            data.children.first(),
            format!(r#"<cx:externalData xmlns:cx="{CX}" xmlns:r="{NS_REL}" r:id="{rid}"/>"#),
        ),
        None => insert(
            xml,
            &root,
            root.children
                .iter()
                .find(|n| matches!(n.name.as_str(), "printSettings" | "userShapes" | "extLst")),
            format!(r#"<c:externalData xmlns:c="{C}" xmlns:r="{NS_REL}" r:id="{rid}"/>"#),
        ),
    };
    splice(xml, vec![change])
}
fn referenced(xml: &str, id: &str) -> Result<usize> {
    let root = scan(xml, None)?;
    Ok(nodes(&root)
        .filter(|n| (n.is(C, "chart") || n.is(CX, "chart")) && n.attr_ns(NS_REL, "id") == Some(id))
        .count())
}
/// Series payloads include a caller-prepared workbook. On the referenced
/// sheet (Sheet1 for new charts), row 1 holds series names, data starts at
/// row 2. Each series has its category columns (outer levels first) or X
/// column, then its value column and, with bubble sizes, a size column.
/// Series with the same categories and X values share the leading columns.
pub fn upsert_chart(
    w: &mut WorkingParts<'_>,
    slide: &str,
    shape_id: Option<u32>,
    xfrm: Option<Transform2D>,
    p: &ChartEditPayload,
) -> Result<u32> {
    if p.kind == Some(Unsupported) {
        return Err(PptxError::Unsupported("chart family".into()));
    }
    let info = if let Some(id) = shape_id {
        let chart = charts_on_slide(w, slide, Some(id))?
            .pop()
            .ok_or_else(|| PptxError::NotFound(id.to_string()))?;
        if chart.kind == Unsupported || p.kind.is_some_and(|k| is_ex(k) != chart.chart_ex) {
            return Err(PptxError::Unsupported(
                chart
                    .raw_family
                    .unwrap_or_else(|| "chart family conversion".into()),
            ));
        }
        Some(chart)
    } else {
        None
    };
    let bytes = if p.series.is_some() {
        Some(
            p.workbook_bytes
                .as_ref()
                .ok_or_else(|| data_error("supply workbook_bytes for series edits"))?,
        )
    } else {
        None
    };
    let ex = info
        .as_ref()
        .map_or(p.chart_ex || p.kind.is_some_and(is_ex), |c| c.chart_ex);
    let (prefix, content_type, rel) = if ex {
        (CHART_EX, CHART_EX_CT, REL_CHART_EX)
    } else {
        (CHART, CHART_CT, REL_CHART)
    };
    let mut path = w.next_part_path(prefix, "xml");
    let mut book = None;
    let mut copy = None;
    let mut xml;
    if let Some(info) = info {
        xml = update(&w.read_utf8(&info.part_path)?, p, &info)?;
        book = info.workbook_part;
        let sx = w.read_utf8(slide)?;
        let uses = referenced(&sx, &info.rel_id)?;
        if uses > 1 || inbound(w, &info.part_path)? > 1 {
            copy = Some((info.part_path, info.rel_id, sx, uses));
        } else {
            path = info.part_path
        }
    } else {
        let slide_root = parse(&w.read_utf8(slide)?)?;
        if slide_root.p("cSld").and_then(|n| n.p("spTree")).is_none() {
            return Err(PptxError::NotFound("slide shape tree".into()));
        }
        xml = if ex {
            build_ex(p)?
        } else {
            apply(build(p)?, p)?
        };
    }
    validate_xml10_str(&xml)?;
    check_point_budget(&parse(&xml)?)?;
    let mut targets = BTreeMap::new();
    let mut workbook = None;
    if let Some(bytes) = bytes {
        let mut dest = w.next_part_path(BOOK, "xlsx");
        if let Some(src) = &book {
            if copy.is_some() || inbound(w, src)? > 1 {
                targets.insert(src.clone(), dest.clone());
                copy_rels(w, src, &dest, &BTreeMap::new())?;
            } else {
                dest.clone_from(src)
            }
        }
        workbook = Some((dest, bytes));
    }
    let new_chart = shape_id.is_none() || copy.is_some();
    if let Some((src, rid, sx, uses)) = copy {
        copy_rels(w, &src, &path, &targets)?;
        let new = link(w, slide, rel, &path)?;
        let root = parse(&sx)?;
        let n = frames(&root)
            .find(|f| Some(f.0) == shape_id)
            .and_then(|f| f.2.child(C, "chart").or_else(|| f.2.child(CX, "chart")))
            .ok_or_else(|| PptxError::NotFound(rid.clone()))?;
        let key = n
            .attrs
            .keys()
            .find(|k| {
                k.split_once(':').is_some_and(|(p, l)| {
                    l == "id" && n.namespaces.get(p).is_some_and(|v| v == NS_REL)
                })
            })
            .unwrap();
        let tag = patch_attr(n.open(&sx), key, Some(&new))?;
        w.stage(slide, splice(&sx, vec![(n.span.start..n.body, tag)])?);
        if uses == 1 {
            w.remove_rel(slide, &rid)?
        }
    } else if !targets.is_empty() {
        copy_rels(w, &path, &path, &targets)?
    }
    if new_chart {
        w.ensure_ct_override(&path, content_type)?;
    }
    if let Some((dest, bytes)) = workbook {
        if book.is_none() {
            xml = attach(w, &path, &xml, &dest)?
        }
        w.ensure_ct_override(&dest, XLSX_CT)?;
        w.stage(&dest, bytes.clone());
    }
    w.stage(&path, xml);
    if let Some(id) = shape_id {
        if let Some(x) = xfrm {
            crate::shapes::move_resize_rotate_shape(w, slide, id, &x)?;
        }
        return Ok(id);
    }
    if ex {
        for (prefix, kind, content_type, body) in CHART_EX_STYLES {
            let part = w.next_part_path(prefix, "xml");
            link(w, &path, kind, &part)?;
            w.ensure_ct_override(&part, content_type)?;
            w.stage(&part, body);
        }
    }
    let rid = link(w, slide, rel, &path)?;
    let (ns, px) = if ex { (CX, "cx") } else { (C, "c") };
    frame(
        w,
        slide,
        xfrm,
        ns,
        &format!(r#"<{px}:chart xmlns:{px}="{ns}" r:id="{rid}"/>"#),
    )
}
pub fn delete_chart(w: &mut WorkingParts<'_>, slide: &str, id: u32) -> Result<()> {
    let mut xml = w.read_utf8(slide)?;
    let root = parse(&xml)?;
    let (_, node, data) = frames(&root)
        .find(|f| f.0 == id)
        .ok_or_else(|| PptxError::NotFound(id.to_string()))?;
    let rid = data
        .child(C, "chart")
        .or_else(|| data.child(CX, "chart"))
        .and_then(|n| n.attr_ns(NS_REL, "id"))
        .ok_or_else(|| PptxError::NotFound("chart reference".into()))?;
    let rel = w
        .read_rels(slide)?
        .into_iter()
        .find(|r| r.id == rid && is_chart_rel(&r.rel_type) && !r.is_external())
        .ok_or_else(|| PptxError::NotFound(rid.into()))?;
    let part = resolve_rel_target(slide, &rel.target)?;
    let frame = match &node.alt_wrapper {
        Some(w) if w.single_child => w.span.start..w.span.end,
        _ => node.range(),
    };
    xml.replace_range(frame, "");
    if referenced(&xml, rid)? == 0 {
        w.remove_rel(slide, rid)?;
        if inbound(w, &part)? == 0 {
            let book = related(w, &part, PACKAGE)?;
            let styles = [REL_CHART_STYLE, REL_CHART_COLORS]
                .map(|kind| related(w, &part, kind))
                .into_iter()
                .collect::<Result<Vec<_>>>()?;
            drop_part(w, &part)?;
            for s in styles.into_iter().flatten() {
                if inbound(w, &s)? == 0 {
                    drop_part(w, &s)?
                }
            }
            if let Some(b) = book {
                if b.to_ascii_lowercase().ends_with(".xlsx") && inbound(w, &b)? == 0 {
                    drop_part(w, &b)?
                }
            }
        }
    }
    w.stage(slide, xml);
    Ok(())
}
