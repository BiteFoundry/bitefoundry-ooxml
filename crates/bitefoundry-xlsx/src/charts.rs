//! DrawingML charts and worksheet sparklines. All edit spans refer to the input XML.
use crate::struct_edit::{self, WorkingParts};
use crate::xml_util::*;
use crate::{coords, reader, types::*, XlsxWorkbook};
use bitefoundry_opc::{self as opc, rels_path_for, resolve_rel_target};
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

type Result<T> = std::result::Result<T, XlsxError>;
type Changes = Vec<(Range<usize>, String)>;
const ART: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const SPARK: &str = "{05C60535-1F16-4FD2-B633-F4F36F0B64E0}";

fn invalid(msg: &str) -> XlsxError {
    XlsxError::UnsupportedStructuralOp(msg.into())
}

pub(crate) fn sheet(wb: &XlsxWorkbook, id: u32) -> Result<&SheetInfo> {
    wb.info
        .sheets
        .iter()
        .find(|s| s.sheet_id == id)
        .ok_or_else(|| XlsxError::SheetNotFound(id.to_string()))
}

pub(crate) fn change(s: &SheetInfo, kind: &str, id: String, action: &str) -> Vec<ObjectChange> {
    vec![ObjectChange {
        kind: kind.into(),
        id,
        action: action.into(),
        sheet: Some(s.name.clone()),
        address: None,
    }]
}

/// A borrowed subtree. Keep the original namespace context even when editing a fragment.
#[derive(Clone, Copy)]
pub(crate) struct Node<'a> {
    xml: &'a str,
    nodes: &'a [Element],
    pub(crate) e: &'a Element,
}

impl<'a> Node<'a> {
    pub(crate) fn root(xml: &'a str, nodes: &'a [Element]) -> Result<Self> {
        let e = nodes.first().ok_or_else(|| invalid("missing XML root"))?;
        Ok(Self { xml, nodes, e })
    }
    fn descendants(self) -> impl Iterator<Item = Self> {
        self.nodes[1..]
            .iter()
            .enumerate()
            .take_while(move |(_, n)| n.start < self.e.close)
            .map(move |(i, e)| Self {
                nodes: &self.nodes[i + 1..],
                e,
                ..self
            })
    }
    pub(crate) fn direct(self) -> impl Iterator<Item = Self> {
        self.descendants()
            .filter(move |n| n.e.depth == self.e.depth + 1)
    }
    pub(crate) fn children(self) -> impl Iterator<Item = Self> {
        self.direct().filter(move |n| n.e.uri == self.e.uri)
    }
    pub(crate) fn child(self, name: &str) -> Option<Self> {
        self.children().find(|n| n.e.name == name)
    }
    fn require(self, name: &str) -> Result<Self> {
        self.child(name)
            .ok_or_else(|| invalid(&format!("missing {name}")))
    }
    fn find(self, uri: &str, name: &str) -> Option<Self> {
        self.descendants()
            .find(|n| n.e.uri == uri && n.e.name == name)
    }
    pub(crate) fn tag(self) -> &'a str {
        self.e.open(self.xml)
    }
    pub(crate) fn raw(self) -> &'a str {
        &self.xml[self.span()]
    }
    pub(crate) fn span(self) -> Range<usize> {
        self.e.start..self.e.end
    }
    pub(crate) fn get(self, key: &str) -> Option<&'a str> {
        attr(self.tag(), key)
    }
    pub(crate) fn flag(self, key: &str) -> bool {
        matches!(self.get(key), Some("1" | "true" | "on"))
    }
    pub(crate) fn num<T: std::str::FromStr>(self, key: &str) -> Option<T> {
        self.get(key)?.parse().ok()
    }
    pub(crate) fn text(self) -> String {
        let s = &self.xml[self.e.body..self.e.close];
        quick_xml::escape::unescape(s).map_or_else(|_| s.into(), |v| v.into_owned())
    }
    fn val(self, name: &str) -> Option<&'a str> {
        self.child(name)?.get("val")
    }
    fn at(self, order: &str, name: &str) -> usize {
        let rank = |s: &str| order.split_whitespace().position(|v| v == s);
        self.children()
            .find(|n| rank(&n.e.name) > rank(name))
            .map_or(self.e.close, |n| n.e.start)
    }
    // Splices are relative to the original part, including for nested edits.
    pub(crate) fn edit(self, changes: Changes) -> String {
        let start = self.e.start;
        let edits = changes
            .into_iter()
            .map(|(r, v)| (r.start - start..r.end - start, v))
            .collect();
        splice(self.raw(), edits)
    }
    fn append(self, body: &str) -> String {
        if let Some(t) = self.tag().strip_suffix("/>") {
            format!("{t}>{body}</{}{}>", prefix(self.tag()), self.e.name)
        } else {
            self.edit(vec![(self.e.close..self.e.close, body.into())])
        }
    }
    fn set(self, changes: &mut Changes, order: &str, key: &str, value: String) {
        if let Some(old) = self.child(key) {
            changes.push((old.span(), value))
        } else if !value.is_empty() {
            let i = self.at(order, key);
            changes.push((i..i, value))
        }
    }
}

fn empty(v: Option<&str>) -> EmptyCellsMode {
    match v {
        Some("span") => EmptyCellsMode::Span,
        Some("zero") => EmptyCellsMode::Zero,
        _ => EmptyCellsMode::Gap,
    }
}
fn mode(v: EmptyCellsMode) -> &'static str {
    match v {
        EmptyCellsMode::Gap => "gap",
        EmptyCellsMode::Span => "span",
        EmptyCellsMode::Zero => "zero",
    }
}

fn rid(n: Node<'_>) -> Option<&str> {
    n.get("r:id").or_else(|| {
        let mut rd = quick_xml::Reader::from_str(n.tag());
        use quick_xml::events::Event;
        let (Event::Start(e) | Event::Empty(e)) = rd.read_event().ok()? else {
            return None;
        };
        let key = e
            .attributes()
            .flatten()
            .find(|a| a.key.0.ends_with(":id"))?
            .key;
        n.get(key.0)
    })
}

// Some producers (including budget_kr) leave the relationship as the only link.
fn drawing(w: &WorkingParts, s: &SheetInfo) -> Result<Option<(String, String)>> {
    let links: Vec<_> = w
        .rels(&s.part_path)?
        .into_iter()
        .filter(|r| reader::rel_kind(r) == Some("drawing"))
        .collect();
    if links.is_empty() {
        return Ok(None);
    }
    let x = w.xml(&s.part_path)?;
    let ns = elements(&x)?;
    let id = Node::root(&x, &ns)?.child("drawing").and_then(rid);
    let r = links
        .iter()
        .find(|r| id.is_none_or(|v| r.id == v))
        .ok_or_else(|| invalid("missing drawing relationship"))?;
    Ok(Some((
        r.id.clone(),
        resolve_rel_target(&s.part_path, &r.target)?,
    )))
}

fn anchors<'a>(
    w: &WorkingParts,
    path: &str,
    root: Node<'a>,
) -> Result<Vec<(Node<'a>, String, String)>> {
    let rels = w.rels(path)?;
    let mut out = vec![];
    for a in root.children().filter(|n| n.e.name == "twoCellAnchor") {
        if let Some(id) = a
            .child("graphicFrame")
            .and_then(|f| f.find(CHART, "chart"))
            .and_then(rid)
        {
            if let Some(r) = rels
                .iter()
                .find(|r| r.id == id && reader::rel_kind(r) == Some("chart"))
            {
                out.push((a, id.into(), resolve_rel_target(path, &r.target)?))
            }
        }
    }
    Ok(out)
}
fn anchor(n: Node) -> TwoCellAnchor {
    let get = |key: &str| {
        let v = |k: &str| {
            n.child(key)
                .and_then(|m| m.child(k))
                .and_then(|c| c.text().trim().parse::<i64>().ok())
                .unwrap_or(0)
        };
        (v("col") as u32, v("row") as u32, v("colOff"), v("rowOff"))
    };
    let (from_col, from_row, from_col_off, from_row_off) = get("from");
    let (to_col, to_row, to_col_off, to_row_off) = get("to");
    TwoCellAnchor {
        from_col,
        from_row,
        from_col_off,
        from_row_off,
        to_col,
        to_row,
        to_col_off,
        to_row_off,
    }
}

use ChartKind::*;
fn family(k: ChartKind) -> &'static str {
    match k {
        Col | Bar => "barChart",
        Line => "lineChart",
        Area => "areaChart",
        Pie => "pieChart",
        Doughnut => "doughnutChart",
        Scatter => "scatterChart",
    }
}
fn plots(area: Node) -> impl Iterator<Item = Node> {
    area.children().filter(|n| n.e.name.ends_with("Chart"))
}
pub(crate) fn unsupported(area: Node) -> Option<String> {
    if area.e.uri != CHART
        || area.direct().any(|n| {
            n.e.name == "AlternateContent" || (n.e.name.ends_with("Chart") && n.e.uri != CHART)
        })
    {
        return Some("unsupported plot namespace or alternate content".into());
    }
    let names: Vec<_> = plots(area).map(|n| n.e.name.as_str()).collect();
    match names.as_slice() {
        ["barChart" | "lineChart" | "areaChart" | "pieChart" | "doughnutChart" | "scatterChart"] => {
            None
        }
        _ => Some(names.join("+")),
    }
}
fn title(n: Node) -> Option<String> {
    let tx = n.child("title")?.child("tx")?;
    Some(
        tx.descendants()
            .filter(|v| {
                (v.e.uri == ART && v.e.name == "t") || (v.e.uri == CHART && v.e.name == "v")
            })
            .map(Node::text)
            .collect(),
    )
}

fn series_data(n: Option<Node>) -> (Option<String>, Vec<CellValue>) {
    let Some(n) = n else {
        return Default::default();
    };
    let f = n.find(CHART, "f").map(Node::text);
    let mut values = vec![];
    if let Some(cache) = n.descendants().find(|v| {
        v.e.uri == CHART
            && matches!(
                v.e.name.as_str(),
                "numCache" | "strCache" | "numLit" | "strLit"
            )
    }) {
        let limit = CellCoord::MAX_ROW as usize;
        let count = cache
            .child("ptCount")
            .and_then(|v| v.num::<usize>("val"))
            .unwrap_or(0);
        values.resize(count.min(limit), CellValue::Empty);
        for pt in cache.children().filter(|v| v.e.name == "pt") {
            if let (Some(i), Some(v)) =
                (pt.num::<usize>("idx").filter(|i| *i < limit), pt.child("v"))
            {
                if i >= values.len() {
                    values.resize(i + 1, CellValue::Empty)
                }
                let text = v.text();
                values[i] = if cache.e.name.starts_with("num") {
                    text.parse()
                        .map_or(CellValue::Text(text), CellValue::Number)
                } else {
                    CellValue::Text(text)
                }
            }
        }
    }
    (f, values)
}
const THEMES: [&str; 12] = [
    "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];
fn series(n: Node) -> ChartSeries {
    let tx = n.child("tx");
    let (categories_formula, categories) = series_data(n.child("cat").or_else(|| n.child("xVal")));
    let (formula, values) = series_data(n.child("val").or_else(|| n.child("yVal")));
    let color = n
        .child("spPr")
        .and_then(|v| v.find(ART, "solidFill"))
        .and_then(|v| {
            if let Some(rgb) = v.val("srgbClr") {
                return Some(StyleColor::Rgb(rgb.into()));
            }
            let scheme = v.val("schemeClr")?;
            Some(StyleColor::Theme {
                theme: THEMES.iter().position(|k| *k == scheme)? as u32,
                tint: None,
            })
        });
    ChartSeries {
        name: tx.and_then(|v| v.find(CHART, "v")).map(Node::text),
        name_formula: tx.and_then(|v| v.find(CHART, "f")).map(Node::text),
        categories_formula,
        categories,
        values_formula: formula.unwrap_or_default(),
        values,
        color,
    }
}
pub(crate) fn external(n: Node) -> Option<String> {
    n.descendants()
        .filter(|v| v.e.uri == CHART && v.e.name == "f")
        .map(Node::text)
        .find(|v| external_ref(v))
}

/// Whether `f` names another workbook, as in `[1]Sheet!A1` or `'[1]Other'!B1`. String
/// literals and structured references such as `Table1[Sales]` are local.
fn external_ref(f: &str) -> bool {
    let (mut string, mut sheet, mut depth, mut prev) = (false, false, 0u32, ' ');
    for (i, c) in f.char_indices() {
        match c {
            '"' if !sheet && depth == 0 => string = !string,
            '\'' if !string && depth == 0 => sheet = !sheet,
            _ if string => {}
            // Sheet names cannot contain brackets.
            '[' if sheet => return true,
            '[' if depth > 0
                || prev.is_alphanumeric()
                || "_.]".contains(prev)
                || f[i + 1..].starts_with(['@', '#', '[']) =>
            {
                depth += 1
            }
            '[' => return true,
            ']' => depth = depth.saturating_sub(1),
            _ => {}
        }
        prev = c;
    }
    false
}

/// Display flags stored separately from the frozen ChartInfo fields.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct ChartDisplay {
    pub data_labels: bool,
    pub plot_visible_only: bool,
}
fn read_chart(
    chart: Node,
    id: String,
    part_path: String,
    anchor: TwoCellAnchor,
) -> Result<(ChartInfo, ChartDisplay)> {
    let area = chart.require("plotArea")?;
    let plot = plots(area).next().unwrap_or(area);
    let unsupported_plot = unsupported(area);
    let kind = match plot.e.name.as_str() {
        "barChart" | "bar3DChart" if plot.val("barDir") == Some("bar") => Bar,
        "lineChart" | "line3DChart" => Line,
        "pieChart" | "pie3DChart" => Pie,
        "areaChart" | "area3DChart" => Area,
        "doughnutChart" => Doughnut,
        "scatterChart" => Scatter,
        _ => Col,
    };
    let grouping = match plot.val("grouping") {
        Some("percentStacked") => ChartGrouping::PercentStacked,
        Some("stacked") => ChartGrouping::Stacked,
        Some("clustered") => ChartGrouping::Clustered,
        _ => ChartGrouping::Standard,
    };
    let legend = chart.child("legend").map(|v| match v.val("legendPos") {
        Some("l") => LegendPos::Left,
        Some("t") => LegendPos::Top,
        Some("b") => LegendPos::Bottom,
        Some("tr") => LegendPos::TopRight,
        _ => LegendPos::Right,
    });
    let mut category_axis_title = None;
    let mut value_axis_title = None;
    for ax in area.children() {
        match ax.e.name.as_str() {
            "catAx" | "dateAx" => category_axis_title = title(ax),
            "valAx" if kind == Scatter && matches!(ax.val("axPos"), Some("b" | "t")) => {
                category_axis_title = title(ax)
            }
            "valAx" => value_axis_title = title(ax),
            _ => (),
        }
    }
    let series = plots(area)
        .flat_map(Node::children)
        .filter(|v| v.e.name == "ser")
        .map(series)
        .collect();
    let display = ChartDisplay {
        data_labels: plot.child("dLbls").is_some_and(|n| {
            n.children()
                .any(|c| c.e.name.starts_with("show") && c.flag("val"))
        }),
        plot_visible_only: chart.child("plotVisOnly").is_none_or(|v| v.flag("val")),
    };
    Ok((
        ChartInfo {
            id,
            part_path,
            anchor,
            kind,
            grouping,
            legend,
            title: title(chart),
            category_axis_title,
            value_axis_title,
            series,
            empty_cells: empty(chart.val("dispBlanksAs")),
            external_source: external(area),
            is_3d_unsupported: unsupported_plot.is_some(),
            unsupported_plot,
        },
        display,
    ))
}

fn read_all(w: &WorkingParts, s: &SheetInfo) -> Result<Vec<(ChartInfo, ChartDisplay)>> {
    let Some((_, path)) = drawing(w, s)? else {
        return Ok(vec![]);
    };
    let x = w.xml(&path)?;
    let ns = namespaced_elements(&x)?;
    anchors(w, &path, Node::root(&x, &ns)?)?
        .into_iter()
        .map(|(a, id, part)| {
            let xml = w.xml(&part)?;
            let nodes = namespaced_elements(&xml)?;
            read_chart(
                Node::root(&xml, &nodes)?.require("chart")?,
                id,
                part,
                anchor(a),
            )
        })
        .collect()
}
pub fn drawing_object_counts(wb: &XlsxWorkbook, sheet_id: u32) -> Result<DrawingObjectCounts> {
    let w = WorkingParts::new(&wb.package);
    let mut counts = DrawingObjectCounts::default();
    let Some((_, path)) = drawing(&w, sheet(wb, sheet_id)?)? else {
        return Ok(counts);
    };
    let x = w.xml(&path)?;
    let ns = namespaced_elements(&x)?;
    for object in Node::root(&x, &ns)?.children().flat_map(|a| a.children()) {
        match object.e.name.as_str() {
            "pic" => counts.pictures += 1,
            "sp" => counts.shapes += 1,
            "cxnSp" => counts.connectors += 1,
            "grpSp" => counts.groups += 1,
            _ => {}
        }
    }
    Ok(counts)
}
pub fn charts(wb: &XlsxWorkbook, sheet_id: u32) -> Result<Vec<ChartInfo>> {
    Ok(
        read_all(&WorkingParts::new(&wb.package), sheet(wb, sheet_id)?)?
            .into_iter()
            .map(|v| v.0)
            .collect(),
    )
}
pub fn chart_display(wb: &XlsxWorkbook, sheet_id: u32, id: &str) -> Result<ChartDisplay> {
    read_all(&WorkingParts::new(&wb.package), sheet(wb, sheet_id)?)?
        .into_iter()
        .find(|v| v.0.id == id)
        .map(|v| v.1)
        .ok_or_else(|| invalid("missing chart"))
}
// Only simple row/column references can be mapped to point indices without evaluation.
fn source(f: &str, owner: &str) -> Option<(String, CellRange)> {
    let mut refs = vec![];
    coords::references(f, owner, |s, r| refs.push((s.to_owned(), r)));
    let (sheet, r) = refs.pop()?;
    (refs.is_empty()
        && (r.start.row == r.end.row || r.start.col == r.end.col)
        && CellRange::parse(f.rsplit('!').next()?.trim_start_matches('=')) == Some(r))
    .then_some((sheet, r))
}

fn values(wb: &XlsxWorkbook, s: &str, r: CellRange) -> Result<Vec<CellValue>> {
    let sheet = wb
        .info
        .sheets
        .iter()
        .find(|v| coords::same(&v.name, s))
        .ok_or_else(|| XlsxError::SheetNotFound(s.into()))?;
    let index = |c: CellCoord| (c.row - r.start.row + c.col - r.start.col) as usize;
    let mut out = vec![CellValue::Empty; index(r.end) + 1];
    for c in &wb.parsed[&sheet.part_path].cells {
        if coords::contains(r, c.coord) {
            out[index(c.coord)] = reader::cell_value(wb, &sheet.part_path, c)?
        }
    }
    Ok(out)
}
fn point_value(v: &CellValue, num: bool) -> Option<String> {
    match v {
        CellValue::Number(n) if n.is_finite() => Some(n.to_string()),
        CellValue::Bool(b) => Some(u8::from(*b).to_string()),
        CellValue::Text(t) | CellValue::Error(t) if !num => Some(t.clone()),
        _ => None,
    }
}
fn point(p: &str, i: usize, v: &str) -> String {
    format!(
        r#"<{p}pt idx="{i}"><{p}v>{}</{p}v></{p}pt>"#,
        xml_escape_text(v)
    )
}
fn cache_body(p: &str, num: bool, vals: &[CellValue]) -> String {
    let mut out = format!(r#"<{p}ptCount val="{}"/>"#, vals.len());
    for (i, v) in vals.iter().enumerate() {
        if let Some(t) = point_value(v, num) {
            out += &point(p, i, &t)
        }
    }
    out
}

fn sync_ref(
    reference: Node,
    vals: &[CellValue],
    touched: Option<&BTreeSet<usize>>,
    changes: &mut Changes,
) {
    let p = prefix(reference.tag());
    let num = reference.e.name == "numRef";
    let key = if num { "numCache" } else { "strCache" };
    let body = || cache_body(p, num, vals);
    let Some(cache) = reference.child(key) else {
        reference.set(
            changes,
            "f numCache strCache extLst",
            key,
            format!("<{p}{key}>{}</{p}{key}>", body()),
        );
        return;
    };
    if cache.tag().ends_with("/>") {
        changes.push((cache.span(), cache.append(&body())));
        return;
    }
    let p = prefix(cache.tag());
    if cache.child("ptCount").and_then(|v| v.num("val")) != Some(vals.len()) {
        cache.set(
            changes,
            "formatCode ptCount pt extLst",
            "ptCount",
            format!(r#"<{p}ptCount val="{}"/>"#, vals.len()),
        )
    }
    let mut pts = BTreeMap::new();
    for pt in cache.children().filter(|n| n.e.name == "pt") {
        if let Some(i) = pt.num::<usize>("idx") {
            if i >= vals.len() {
                changes.push((pt.span(), String::new()))
            } else {
                pts.insert(i, pt);
            }
        }
    }
    let end = cache.child("extLst").map_or(cache.e.close, |v| v.e.start);
    for (i, value) in vals.iter().enumerate() {
        if touched.is_some_and(|set| !set.contains(&i)) {
            continue;
        }
        match (pts.get(&i), point_value(value, num)) {
            (Some(old), Some(v)) => {
                if let Some(n) = old.child("v").filter(|n| !n.tag().ends_with("/>")) {
                    let text = n.text();
                    if text != v && !(num && text.parse::<f64>().ok() == v.parse().ok()) {
                        changes.push((n.e.body..n.e.close, xml_escape_text(&v).into_owned()));
                    }
                } else {
                    changes.push((old.span(), point(p, i, &v)))
                }
            }
            (Some(old), None) => changes.push((old.span(), String::new())),
            (None, Some(v)) => {
                let k = pts.range(i..).next().map_or(end, |(_, n)| n.e.start);
                changes.push((k..k, point(p, i, &v)))
            }
            _ => (),
        }
    }
}

/// Refresh staged charts and shifted references in full, and other charts point by point.
pub(crate) fn sync_affected_chart_caches(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    affected_sheets: &BTreeSet<String>,
    touched_coords: &BTreeSet<(String, CellCoord)>,
) -> Result<bool> {
    if affected_sheets.is_empty()
        && touched_coords.is_empty()
        && w.refresh_charts.is_empty()
        && w.shifted_refs.is_empty()
    {
        return Ok(false);
    }
    let mut changed = false;
    let mut live = if w.parts.contains_key(&wb.workbook_part) {
        Some(reader::read_working(&wb.package, w)?)
    } else {
        None
    };
    let sheets = live.as_ref().unwrap_or(wb).info.sheets.clone();
    for s in &sheets {
        if !w.has(&s.part_path) {
            continue;
        }
        let Some((_, d)) = drawing(w, s)? else {
            continue;
        };
        // Follow chart relationships independently of the anchor kind.
        for link in w
            .rels(&d)?
            .into_iter()
            .filter(|r| reader::rel_kind(r) == Some("chart"))
        {
            let path = resolve_rel_target(&d, &link.target)?;
            if !w.has(&path) {
                continue;
            }
            let xml = w.xml(&path)?;
            let nodes = namespaced_elements(&xml)?;
            let Some(area) = Node::root(&xml, &nodes)?
                .child("chart")
                .and_then(|n| n.child("plotArea"))
            else {
                continue;
            };
            if unsupported(area).is_some() {
                continue;
            }
            let mut edits = vec![];
            for ser in plots(area)
                .flat_map(Node::children)
                .filter(|n| n.e.name == "ser" && external(*n).is_none())
            {
                for reference in ser
                    .children()
                    .filter(|n| matches!(n.e.name.as_str(), "cat" | "val" | "xVal" | "yVal" | "tx"))
                    .flat_map(Node::children)
                    .filter(|n| matches!(n.e.name.as_str(), "numRef" | "strRef"))
                {
                    let Some(formula) = reference.child("f").map(Node::text) else {
                        continue;
                    };
                    let Some((name, r)) = source(&formula, &s.name) else {
                        continue;
                    };
                    let mut indices = BTreeSet::new();
                    // A staged chart may have been added, copied or had its
                    // reference rewritten even if no source cell was edited.
                    let full = w.refresh_charts.contains(&path)
                        || w.shifted_refs
                            .get(&path)
                            .is_some_and(|fs| fs.contains(&formula));
                    if !full && !affected_sheets.iter().any(|s| coords::same(s, &name)) {
                        continue;
                    }
                    for (_, c) in touched_coords
                        .iter()
                        .filter(|(v, _)| coords::same(v, &name))
                    {
                        if coords::contains(r, *c) {
                            indices.insert((c.row - r.start.row + c.col - r.start.col) as usize);
                        }
                    }
                    if !full && indices.is_empty() {
                        continue;
                    }
                    if live.is_none() {
                        live = Some(reader::read_working(&wb.package, w)?)
                    }
                    let book = live.as_ref().unwrap();
                    if book
                        .info
                        .sheets
                        .iter()
                        .any(|v| coords::same(&v.name, &name))
                    {
                        sync_ref(
                            reference,
                            &values(book, &name, r)?,
                            (!full).then_some(&indices),
                            &mut edits,
                        )
                    }
                }
            }
            if !edits.is_empty() {
                let after = splice(&xml, edits);
                if after != xml {
                    w.put(&path, after);
                    changed = true
                }
            }
        }
    }
    Ok(changed)
}

fn link(
    w: &mut WorkingParts,
    owner: &str,
    kind: &str,
    is_strict: bool,
) -> Result<(String, String)> {
    let dir = if kind == "chart" {
        "charts"
    } else {
        "drawings"
    };
    let path = (1..)
        .map(|i| format!("xl/{dir}/{kind}{i}.xml"))
        .find(|v| !w.has(v) && !w.has(&rels_path_for(v)))
        .unwrap();
    let rp = rels_path_for(owner);
    let x = if w.has(&rp) {
        w.xml(&rp)?
    } else {
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#
            .into()
    };
    let id = w.next_rel_id(owner)?;
    let uri = struct_edit::rel_uri(is_strict);
    w.put(
        &rp,
        opc::add_relationship(
            x.as_bytes(),
            &id,
            &format!("{uri}/{kind}"),
            &format!("/{path}"),
        )?,
    );
    let ct = "[Content_Types].xml";
    let ty = if kind == "chart" {
        "drawingml.chart"
    } else {
        "drawing"
    };
    if let Some(b) = opc::ensure_content_type_override(
        w.xml(ct)?.as_bytes(),
        &path,
        &format!("application/vnd.openxmlformats-officedocument.{ty}+xml"),
    )? {
        w.put(ct, b)
    }
    Ok((id, path))
}
fn markers(p: &str, a: TwoCellAnchor) -> Result<[String; 2]> {
    if a.from_col.max(a.to_col) >= CellCoord::MAX_COL
        || a.from_row.max(a.to_row) >= CellCoord::MAX_ROW
    {
        return Err(invalid("anchor outside worksheet"));
    }
    let marker = |k, col, co, row, ro| {
        format!("<{p}{k}><{p}col>{col}</{p}col><{p}colOff>{co}</{p}colOff><{p}row>{row}</{p}row><{p}rowOff>{ro}</{p}rowOff></{p}{k}>")
    };
    Ok([
        marker(
            "from",
            a.from_col,
            a.from_col_off,
            a.from_row,
            a.from_row_off,
        ),
        marker("to", a.to_col, a.to_col_off, a.to_row, a.to_row_off),
    ])
}

pub(crate) fn apply_chart_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &ChartEdit,
) -> Result<Vec<ObjectChange>> {
    apply_chart_edit_with_display(w, wb, edit, None)
}
pub(crate) fn apply_chart_edit_with_display(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &ChartEdit,
    display: Option<ChartDisplay>,
) -> Result<Vec<ObjectChange>> {
    use ChartEdit::*;
    let (sheet_id, id, action) = match edit {
        Add { sheet_id, chart } => (sheet_id, &chart.id, "add"),
        Update { sheet_id, chart } => (sheet_id, &chart.id, "update"),
        Move { sheet_id, id, .. } => (sheet_id, id, "move"),
        Delete { sheet_id, id } => (sheet_id, id, "delete"),
    };
    let s = sheet(wb, *sheet_id)?;
    let x = w.xml(&s.part_path)?;
    let is_strict = struct_edit::strict(&x);
    let ns = elements(&x)?;
    let root = Node::root(&x, &ns)?;
    let (dr, d) = if let Some(pair) = drawing(w, s)? {
        pair
    } else if matches!(edit, Add { .. }) && root.child("drawing").is_none() {
        let pair = link(w, &s.part_path, "drawing", is_strict)?;
        w.put(&pair.1, format!(r#"<xdr:wsDr xmlns:xdr="{XDR}"/>"#));
        pair
    } else {
        return Err(invalid("missing drawing"));
    };
    let xml = w.xml(&d)?;
    let nodes = namespaced_elements(&xml)?;
    let doc = Node::root(&xml, &nodes)?;
    if doc.e.uri != XDR || doc.e.name != "wsDr" {
        return Err(invalid("unsupported drawing root"));
    }
    if let Add { chart, .. } = edit {
        if root.child("drawing").is_none() {
            let tag = format!(
                r#"<{}drawing r:id="{}"/>"#,
                prefix(root.tag()),
                xml_escape_attr(&dr)
            );
            let y = struct_edit::ensure_worksheet_rel_ns(&x, is_strict);
            w.put(
                &s.part_path,
                struct_edit::insert_worksheet_child_ordered(&y, "drawing", &tag)?,
            )
        }
        let used: BTreeSet<u32> = doc
            .descendants()
            .filter(|n| n.e.name == "cNvPr")
            .filter_map(|n| n.num("id"))
            .collect();
        let no = (1..).find(|i| !used.contains(i)).unwrap();
        let (rid, path) = link(w, &d, "chart", is_strict)?;
        let [from, to] = markers("xdr:", chart.anchor)?;
        let rel = struct_edit::rel_uri(is_strict);
        let frame = format!(
            r#"<xdr:twoCellAnchor xmlns:xdr="{XDR}" xmlns:a="{ART}" xmlns:c="{CHART}" xmlns:r="{rel}">{from}{to}<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="{no}" name="Chart {no}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="{CHART}"><c:chart r:id="{rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"#
        );
        let template = format!(
            r#"<c:chartSpace xmlns:c="{CHART}"><c:chart><c:plotArea><c:barChart></c:barChart></c:plotArea></c:chart></c:chartSpace>"#
        );
        let live = reader::read_working(&wb.package, w)?;
        let body = write_chart(&template, &live, s, chart, display, true)?;
        w.refresh_charts.insert(path.clone());
        w.put(&path, body);
        w.put(&d, splice(&xml, vec![(doc.span(), doc.append(&frame))]));
        return Ok(change(s, "chart", rid, action));
    }
    let (a, _, path) = anchors(w, &d, doc)?
        .into_iter()
        .find(|(_, k, _)| k == id)
        .ok_or_else(|| invalid("missing chart"))?;
    match edit {
        Move { anchor, .. } => {
            let [from, to] = markers(prefix(a.tag()), *anchor)?;
            w.put(
                &d,
                splice(
                    &xml,
                    vec![
                        (a.require("from")?.span(), from),
                        (a.require("to")?.span(), to),
                    ],
                ),
            )
        }
        Delete { .. } => {
            if doc.direct().count() == 1 {
                struct_edit::remove_tree(w, &s.part_path, &d, &dr)?;
                if let Some(n) = root.child("drawing") {
                    w.put(&s.part_path, splice(&x, vec![(n.span(), String::new())]))
                }
            } else {
                w.put(&d, splice(&xml, vec![(a.span(), String::new())]));
                if !doc
                    .descendants()
                    .any(|n| !a.span().contains(&n.e.start) && rid(n) == Some(id))
                {
                    struct_edit::remove_tree(w, &d, &path, id)?
                }
            }
        }
        Update { chart, .. } => {
            let body = w.xml(&path)?;
            let ns = namespaced_elements(&body)?;
            let area = Node::root(&body, &ns)?
                .require("chart")?
                .require("plotArea")?;
            if unsupported(area).is_some() {
                return Err(invalid("unsupported or mixed chart is read-only"));
            }
            w.refresh_charts.insert(path.clone());
            let live = reader::read_working(&wb.package, w)?;
            let y = write_chart(&body, &live, s, chart, display, false)?;
            if y != body {
                w.put(&path, y)
            }
        }
        Add { .. } => unreachable!(),
    }
    Ok(change(s, "chart", id.clone(), action))
}

fn tag(p: &str, key: &str, v: &str) -> String {
    format!(r#"<{p}{key} val="{v}"/>"#)
}
fn rich(p: &str, v: &Option<String>) -> Result<String> {
    let Some(v) = v else { return Ok(String::new()) };
    validate_xml10_str("title", v)?;
    Ok(format!(
        r#"<{p}title><{p}tx><{p}rich xmlns:a="{ART}"><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{}</a:t></a:r></a:p></{p}rich></{p}tx></{p}title>"#,
        xml_escape_text(v)
    ))
}
fn write_series(
    wb: &XlsxWorkbook,
    owner: &str,
    p: &str,
    i: usize,
    s: &ChartSeries,
    kind: ChartKind,
    old: Option<Node>,
) -> Result<String> {
    let scatter = kind == Scatter;
    let previous = old.map(series);
    let data = |key: &str, f: &str, num: bool, fallback: &[CellValue]| -> Result<String> {
        let f = f.trim_start_matches('=');
        validate_xml10_str(key, f)?;
        let ty = if num { "num" } else { "str" };
        let vals = if let Some((name, r)) = source(f, owner) {
            values(wb, &name, r)?
        } else {
            fallback.to_vec()
        };
        for v in &vals {
            if let CellValue::Text(text) | CellValue::Error(text) = v {
                validate_xml10_str(key, text)?
            }
        }
        let body = cache_body(p, num, &vals);
        let data = if f.is_empty() {
            if key == "tx" {
                format!(
                    "<{p}v>{}</{p}v>",
                    xml_escape_text(s.name.as_deref().unwrap_or_default())
                )
            } else {
                format!("<{p}{ty}Lit>{body}</{p}{ty}Lit>")
            }
        } else {
            format!(
                "<{p}{ty}Ref><{p}f>{}</{p}f><{p}{ty}Cache>{body}</{p}{ty}Cache></{p}{ty}Ref>",
                xml_escape_text(f)
            )
        };
        Ok(format!("<{p}{key}>{data}</{p}{key}>"))
    };
    let mut out = format!(r#"<{p}ser><{p}idx val="{i}"/><{p}order val="{i}"/>"#);
    let mut edits = vec![];
    let mut set = |key: &str, body: String| {
        if let Some(n) = old {
            let order = "idx order tx spPr invertIfNegative marker dPt dLbls trendline \
                         errBars cat val xVal yVal smooth extLst";
            n.set(&mut edits, order, key, body)
        } else {
            out += &body
        }
    };
    if previous
        .as_ref()
        .is_none_or(|v| v.name != s.name || v.name_formula != s.name_formula)
    {
        let mut tx = String::new();
        if s.name.is_some() || s.name_formula.is_some() {
            let name = s.name.clone().unwrap_or_default();
            validate_xml10_str("series", &name)?;
            tx = data(
                "tx",
                s.name_formula.as_deref().unwrap_or(""),
                false,
                &[CellValue::Text(name)],
            )?;
        }
        set("tx", tx)
    }
    if previous.as_ref().is_none_or(|v| v.color != s.color) {
        let fill = match &s.color {
            Some(StyleColor::Rgb(v)) => format!(
                r#"<a:srgbClr val="{}"/>"#,
                xml_escape_attr(if v.len() == 8 {
                    v.get(2..).unwrap_or(v)
                } else {
                    v
                })
            ),
            Some(StyleColor::Theme { theme, .. }) => format!(
                r#"<a:schemeClr val="{}"/>"#,
                THEMES
                    .get(*theme as usize)
                    .ok_or_else(|| invalid("unknown theme"))?
            ),
            _ => String::new(),
        };
        set(
            "spPr",
            if fill.is_empty() {
                String::new()
            } else {
                format!(r#"<{p}spPr xmlns:a="{ART}"><a:solidFill>{fill}</a:solidFill></{p}spPr>"#)
            },
        )
    }
    let (cat, val) = if scatter {
        ("xVal", "yVal")
    } else {
        ("cat", "val")
    };
    if previous.as_ref().is_none_or(|v| {
        v.categories_formula != s.categories_formula || v.categories != s.categories
    }) || old.is_some_and(|n| n.child(cat).is_none())
    {
        let text = if s.categories_formula.is_none() && s.categories.is_empty() {
            String::new()
        } else {
            data(
                cat,
                s.categories_formula.as_deref().unwrap_or(""),
                scatter,
                &s.categories,
            )?
        };
        set(cat, text)
    }
    if previous
        .as_ref()
        .is_none_or(|v| v.values_formula != s.values_formula || v.values != s.values)
        || old.is_some_and(|n| n.child(val).is_none())
    {
        set(val, data(val, &s.values_formula, true, &s.values)?)
    }
    if let Some(n) = old {
        for field in n.children().filter(|n| match n.e.name.as_str() {
            "invertIfNegative" => !matches!(kind, Bar | Col),
            "marker" | "smooth" => !matches!(kind, Line | Scatter),
            "explosion" => !matches!(kind, Pie | Doughnut),
            _ => false,
        }) {
            edits.push((field.span(), String::new()))
        }
        for c in n.children().filter(|c| {
            matches!(c.e.name.as_str(), "cat" | "val" | "xVal" | "yVal")
                && c.e.name != cat
                && c.e.name != val
        }) {
            edits.push((c.span(), String::new()))
        }
        return Ok(n.edit(edits));
    }
    Ok(out + &format!("</{p}ser>"))
}

fn write_chart(
    x: &str,
    wb: &XlsxWorkbook,
    s: &SheetInfo,
    c: &ChartInfo,
    display: Option<ChartDisplay>,
    new: bool,
) -> Result<String> {
    if c.is_3d_unsupported || c.unsupported_plot.is_some() {
        return Err(invalid("unsupported chart"));
    }
    let ns = namespaced_elements(x)?;
    let chart = Node::root(x, &ns)?.require("chart")?;
    let area = chart.require("plotArea")?;
    let plot = plots(area).next().ok_or_else(|| invalid("missing plot"))?;
    if plot.tag().ends_with("/>") {
        return Err(invalid("empty chart plot"));
    }
    let (old, flags) = read_chart(chart, String::new(), String::new(), c.anchor)?;
    let mut edits = vec![];
    let p = prefix(chart.tag());
    let order = "title autoTitleDeleted pivotFmts view3D floor sideWall backWall plotArea \
                 legend plotVisOnly dispBlanksAs showDLblsOverMax extLst";
    if c.title != old.title {
        let xml = rich(p, &c.title)?;
        let runs: Vec<_> = chart
            .child("title")
            .and_then(|t| t.child("tx"))
            .into_iter()
            .flat_map(Node::descendants)
            .filter(|v| v.e.uri == ART && v.e.name == "t" && !v.tag().ends_with("/>"))
            .collect();
        if let Some(v) = c.title.as_ref().filter(|_| !runs.is_empty()) {
            for (i, t) in runs.iter().enumerate() {
                edits.push((
                    t.e.body..t.e.close,
                    if i == 0 {
                        xml_escape_text(v).into_owned()
                    } else {
                        String::new()
                    },
                ))
            }
        } else {
            chart.set(&mut edits, order, "title", xml)
        }
        if let Some(auto) = chart.child("autoTitleDeleted") {
            edits.push((
                auto.e.start..auto.e.body,
                attribute(
                    auto.tag(),
                    "val",
                    Some(if c.title.is_some() { "0" } else { "1" }),
                ),
            ))
        }
    }
    if c.legend != old.legend {
        let mut legend = String::new();
        if let Some(pos) = c.legend {
            let pos = match pos {
                LegendPos::Left => "l",
                LegendPos::Right => "r",
                LegendPos::Top => "t",
                LegendPos::Bottom => "b",
                LegendPos::TopRight => "tr",
            };
            let item = tag(p, "legendPos", pos);
            if let Some(n) = chart.child("legend").filter(|n| !n.tag().ends_with("/>")) {
                let mut e = vec![];
                n.set(
                    &mut e,
                    "legendPos legendEntry layout overlay spPr txPr extLst",
                    "legendPos",
                    item,
                );
                legend = n.edit(e)
            } else {
                legend = format!("<{p}legend>{item}</{p}legend>")
            }
        }
        chart.set(&mut edits, order, "legend", legend)
    }
    let show = display.unwrap_or(flags);
    if new || show.plot_visible_only != flags.plot_visible_only {
        chart.set(
            &mut edits,
            order,
            "plotVisOnly",
            tag(
                p,
                "plotVisOnly",
                if show.plot_visible_only { "1" } else { "0" },
            ),
        )
    }
    if new || c.empty_cells != old.empty_cells {
        chart.set(
            &mut edits,
            order,
            "dispBlanksAs",
            tag(p, "dispBlanksAs", mode(c.empty_cells)),
        )
    }
    let p = prefix(plot.tag());
    let k = c.kind;
    let kind = family(k);
    let order = "barDir scatterStyle grouping varyColors ser dLbls dropLines hiLowLines \
                 upDownBars marker smooth gapWidth overlap serLines firstSliceAng holeSize axId extLst";
    let axes = !matches!(k, Pie | Doughnut);
    if new || k != old.kind || c.grouping != old.grouping {
        if plot.e.name != kind {
            let i = plot.e.start + 1 + p.len();
            let j = plot.e.close + 2 + p.len();
            for pos in [i, j] {
                edits.push((pos..pos + plot.e.name.len(), kind.into()))
            }
        }
        let group = match c.grouping {
            ChartGrouping::Stacked => "stacked",
            ChartGrouping::PercentStacked => "percentStacked",
            _ if matches!(k, Col | Bar) => "clustered",
            _ => "standard",
        };
        for (name, value) in [
            (
                "barDir",
                matches!(k, Col | Bar).then_some(if k == Bar { "bar" } else { "col" }),
            ),
            ("scatterStyle", (k == Scatter).then_some("lineMarker")),
            ("grouping", (axes && k != Scatter).then_some(group)),
        ] {
            plot.set(
                &mut edits,
                order,
                name,
                value.map_or(String::new(), |v| tag(p, name, v)),
            )
        }
        for n in plot.children() {
            if match n.e.name.as_str() {
                "gapWidth" | "overlap" | "serLines" => !matches!(k, Col | Bar),
                "holeSize" => k != Doughnut,
                "firstSliceAng" => axes,
                "marker" | "smooth" | "upDownBars" | "hiLowLines" => k != Line,
                "dropLines" => !matches!(k, Line | Area),
                "axId" => !axes,
                _ => false,
            } {
                edits.push((n.span(), String::new()))
            }
        }
    }
    let series: Vec<_> = plot.children().filter(|n| n.e.name == "ser").collect();
    for (i, v) in c.series.iter().enumerate() {
        let n = series.get(i).copied();
        if k == old.kind && old.series.get(i) == Some(v) {
            continue;
        }
        let text = write_series(wb, &s.name, p, i, v, k, n)?;
        if let Some(n) = n {
            if text != n.raw() {
                edits.push((n.span(), text))
            }
        } else {
            let pos = plot.at(order, "ser");
            edits.push((pos..pos, text))
        }
    }
    for n in series.iter().skip(c.series.len()) {
        edits.push((n.span(), String::new()))
    }
    if show.data_labels != flags.data_labels {
        let labels = if let Some(n) = plot.child("dLbls").filter(|n| !n.tag().ends_with("/>")) {
            let mut changes = vec![];
            let order="delete numFmt spPr txPr dLblPos showLegendKey showVal showCatName \
                       showSerName showPercent showBubbleSize separator showLeaderLines leaderLines extLst";
            if show.data_labels {
                n.set(&mut changes, order, "showVal", tag(p, "showVal", "1"));
            } else {
                for flag in n
                    .children()
                    .filter(|v| v.e.name.starts_with("show") && v.flag("val"))
                {
                    changes.push((
                        flag.e.start..flag.e.body,
                        attribute(flag.tag(), "val", Some("0")),
                    ));
                }
            }
            n.edit(changes)
        } else if show.data_labels {
            format!(r#"<{p}dLbls><{p}showVal val="1"/></{p}dLbls>"#)
        } else {
            String::new()
        };
        plot.set(&mut edits, order, "dLbls", labels)
    }
    let mut ids = plot
        .children()
        .filter(|n| n.e.name == "axId")
        .filter_map(|v| v.num::<u32>("val"))
        .collect::<Vec<_>>();
    if axes && ids.is_empty() && (new || matches!(old.kind, Pie | Doughnut)) {
        ids = vec![1, 2];
        plot.set(
            &mut edits,
            order,
            "axId",
            format!(r#"<{p}axId val="1"/><{p}axId val="2"/>"#),
        )
    }
    let p = prefix(area.tag());
    let mut added = String::new();
    for (i, name) in [&c.category_axis_title, &c.value_axis_title]
        .into_iter()
        .enumerate()
    {
        let ty = if i == 0 && k != Scatter {
            "catAx"
        } else {
            "valAx"
        };
        let axis = area.children().find(|n| {
            matches!(n.e.name.as_str(), "catAx" | "valAx" | "dateAx")
                && n.val("axId")
                    .and_then(|v| v.parse::<u32>().ok())
                    .is_some_and(|id| ids.get(i) == Some(&id))
        });
        if let Some(n) = axis {
            if !axes {
                edits.push((n.span(), String::new()));
                continue;
            }
            if (k == Bar) != (old.kind == Bar)
                || (i == 0 && (k == Scatter) != (old.kind == Scatter))
            {
                if let Some(pos) = n.child("axPos") {
                    let side = if (i == 0) ^ (k == Bar) { "b" } else { "l" };
                    edits.push((
                        pos.e.start..pos.e.body,
                        attribute(pos.tag(), "val", Some(side)),
                    ))
                }
            }
            if i == 0 && (k == Scatter) != (old.kind == Scatter) {
                for j in [n.e.start + 1, n.e.close + 2] {
                    let pos = j + prefix(n.tag()).len();
                    edits.push((pos..pos + n.e.name.len(), ty.into()))
                }
                for ch in n.children().filter(|n| {
                    matches!(
                        n.e.name.as_str(),
                        "auto"
                            | "lblAlgn"
                            | "lblOffset"
                            | "tickLblSkip"
                            | "tickMarkSkip"
                            | "noMultiLvlLbl"
                            | "crossBetween"
                    )
                }) {
                    edits.push((ch.span(), String::new()))
                }
            }
            let prior = if i == 0 {
                &old.category_axis_title
            } else {
                &old.value_axis_title
            };
            if prior != name {
                let order = "axId scaling delete axPos majorGridlines minorGridlines title numFmt \
                           majorTickMark minorTickMark tickLblPos spPr txPr crossAx extLst";
                n.set(&mut edits, order, "title", rich(p, name)?)
            }
        } else if axes && ids.len() == 2 {
            let pos = if (i == 0) ^ (k == Bar) { "b" } else { "l" };
            added += &format!(
                r#"<{p}{ty}><{p}axId val="{}"/><{p}scaling><{p}orientation val="minMax"/></{p}scaling><{p}axPos val="{pos}"/>{}<{p}crossAx val="{}"/></{p}{ty}>"#,
                ids[i],
                rich(p, name)?,
                ids[1 - i]
            )
        }
    }
    if !added.is_empty() {
        edits.push((plot.e.end..plot.e.end, added))
    }
    Ok(splice(x, edits))
}

fn spark_ext(root: Node) -> Option<Node> {
    root.child("extLst")?
        .children()
        .find(|v| v.e.name == "ext" && v.get("uri").is_some_and(|s| s.eq_ignore_ascii_case(SPARK)))
}
fn groups(root: Node) -> impl Iterator<Item = Node> {
    spark_ext(root)
        .and_then(|v| v.find(X14, "sparklineGroups"))
        .into_iter()
        .flat_map(Node::children)
        .filter(|n| n.e.name == "sparklineGroup")
}
fn item(n: Node) -> Option<SparklineItem> {
    Some(SparklineItem {
        coord: CellCoord::from_a1(&n.find(XM, "sqref")?.text())?,
        formula: n.find(XM, "f")?.text(),
    })
}
fn group(n: Node) -> Result<SparklineGroupInfo> {
    let mut colors = SparklineColors::default();
    for c in n.children() {
        let target = match c.e.name.as_str() {
            "colorSeries" => &mut colors.series,
            "colorNegative" => &mut colors.negative,
            "colorAxis" => &mut colors.axis,
            "colorMarkers" => &mut colors.markers,
            "colorFirst" => &mut colors.first,
            "colorLast" => &mut colors.last,
            "colorHigh" => &mut colors.high,
            "colorLow" => &mut colors.low,
            _ => continue,
        };
        use quick_xml::events::Event;
        if let Ok(Event::Start(e) | Event::Empty(e)) =
            quick_xml::Reader::from_str(c.tag()).read_event()
        {
            *target = crate::styles::color("sparkline", &e)?
        }
    }
    let items: Vec<_> = n
        .child("sparklines")
        .into_iter()
        .flat_map(Node::children)
        .filter(|n| n.e.name == "sparkline")
        .filter_map(item)
        .collect();
    let id = n
        .get("xr2:uid")
        .map(str::to_owned)
        .or_else(|| items.first().map(|i| i.coord.to_string()))
        .unwrap_or_default();
    Ok(SparklineGroupInfo {
        id,
        items,
        colors,
        kind: match n.get("type") {
            Some("column") => SparklineKind::Column,
            Some("stacked") => SparklineKind::Stacked,
            _ => SparklineKind::Line,
        },
        line_weight: n.num("lineWeight").unwrap_or(0.75),
        empty_cells: empty(n.get("displayEmptyCellsAs")),
        markers: n.flag("markers"),
        high: n.flag("high"),
        low: n.flag("low"),
        first: n.flag("first"),
        last: n.flag("last"),
        negative: n.flag("negative"),
        display_axis: n.flag("displayXAxis"),
        display_hidden: n.flag("displayHidden"),
        right_to_left: n.flag("rightToLeft"),
    })
}
// Parsed once per sheet version; a sheet without the element name has no groups.
fn cached_groups(
    wb: &XlsxWorkbook,
    sheet_id: u32,
) -> Result<&[(SparklineGroupInfo, SparklineAxes)]> {
    let path = &sheet(wb, sheet_id)?.part_path;
    let d = &wb.parsed[path];
    if let Some(v) = d.sparklines.get() {
        return Ok(v);
    }
    let mut v = vec![];
    if d.has_sparklines {
        let xml = WorkingParts::new(&wb.package).xml(path)?;
        let ns = namespaced_elements(&xml)?;
        for n in groups(Node::root(&xml, &ns)?) {
            let axes = SparklineAxes {
                group_min: n.get("minAxisType") == Some("group"),
                group_max: n.get("maxAxisType") == Some("group"),
            };
            v.push((group(n)?, axes));
        }
    }
    Ok(d.sparklines.get_or_init(|| v))
}
pub fn sparklines(wb: &XlsxWorkbook, sheet_id: u32) -> Result<Vec<SparklineGroupInfo>> {
    Ok(cached_groups(wb, sheet_id)?
        .iter()
        .map(|(g, _)| g.clone())
        .collect())
}

/// True means group scaling, false means individual scaling.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct SparklineAxes {
    pub group_min: bool,
    pub group_max: bool,
}
pub fn sparkline_axes(wb: &XlsxWorkbook, sheet_id: u32, id: &str) -> Result<SparklineAxes> {
    (cached_groups(wb, sheet_id)?.iter())
        .find(|(g, _)| g.id == id)
        .map(|(_, axes)| *axes)
        .ok_or_else(|| invalid("missing sparkline group"))
}
fn write_group(
    g: &SparklineGroupInfo,
    old: Option<Node>,
    axes: Option<SparklineAxes>,
) -> Result<String> {
    let mut coords = BTreeSet::new();
    if g.items.is_empty() || !g.line_weight.is_finite() || g.line_weight <= 0. {
        return Err(invalid("invalid sparkline group"));
    }
    let mut tag = old.map_or_else(
        || format!(r#"<x14:sparklineGroup xmlns:x14="{X14}">"#),
        |v| v.tag().into(),
    );
    let kind = match g.kind {
        SparklineKind::Column => "column",
        SparklineKind::Line => "line",
        SparklineKind::Stacked => "stacked",
    };
    for (k, v) in [
        ("type", kind),
        ("displayEmptyCellsAs", mode(g.empty_cells)),
        ("lineWeight", &g.line_weight.to_string()),
    ] {
        tag = attribute(&tag, k, Some(v))
    }
    for (name, yes) in [
        ("markers", g.markers),
        ("high", g.high),
        ("low", g.low),
        ("first", g.first),
        ("last", g.last),
        ("negative", g.negative),
        ("displayXAxis", g.display_axis),
        ("displayHidden", g.display_hidden),
        ("rightToLeft", g.right_to_left),
    ] {
        tag = attribute(&tag, name, yes.then_some("1"))
    }
    if let Some(a) = axes.or_else(|| old.is_none().then(SparklineAxes::default)) {
        for (k, b) in [("minAxisType", a.group_min), ("maxAxisType", a.group_max)] {
            tag = attribute(&tag, k, Some(if b { "group" } else { "individual" }))
        }
    }
    let p = prefix(&tag);
    let mut out = tag.trim_end_matches('>').trim_end_matches('/').to_owned() + ">";
    let c = &g.colors;
    for (key, color) in [
        ("colorSeries", &c.series),
        ("colorNegative", &c.negative),
        ("colorAxis", &c.axis),
        ("colorMarkers", &c.markers),
        ("colorFirst", &c.first),
        ("colorLast", &c.last),
        ("colorHigh", &c.high),
        ("colorLow", &c.low),
    ] {
        if let Some(color) = color {
            let attrs = match color {
                StyleColor::Rgb(s) => format!(r#"rgb="{}""#, xml_escape_attr(s)),
                StyleColor::Theme { theme, tint } => format!(
                    r#"theme="{theme}"{}"#,
                    tint.map_or(String::new(), |v| format!(r#" tint="{v}""#))
                ),
                StyleColor::Auto => r#"auto="1""#.into(),
                StyleColor::Indexed(v) => format!(r#"indexed="{v}""#),
            };
            out += &format!("<{p}{key} {attrs}/>")
        }
    }
    for n in old
        .into_iter()
        .flat_map(Node::direct)
        .filter(|n| n.e.uri != X14 || (!n.e.name.starts_with("color") && n.e.name != "sparklines"))
    {
        out += n.raw()
    }
    out += &format!(r#"<{p}sparklines xmlns:xm="{XM}">"#);
    for i in &g.items {
        if !i.coord.is_valid() || !coords.insert(i.coord) {
            return Err(invalid("invalid sparkline location"));
        }
        validate_xml10_str("sparkline", &i.formula)?;
        out += &format!(
            "<{p}sparkline><xm:f>{}</xm:f><xm:sqref>{}</xm:sqref></{p}sparkline>",
            xml_escape_text(&i.formula),
            i.coord
        )
    }
    Ok(out + &format!("</{p}sparklines></{p}sparklineGroup>"))
}

pub(crate) fn apply_sparkline_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &SparklineEdit,
) -> Result<Vec<ObjectChange>> {
    apply_sparkline_edit_with_axes(w, wb, edit, None)
}
pub(crate) fn apply_sparkline_edit_with_axes(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &SparklineEdit,
    axes: Option<SparklineAxes>,
) -> Result<Vec<ObjectChange>> {
    use SparklineEdit::*;
    let s = sheet(
        wb,
        match edit {
            Upsert { sheet_id, .. } | Delete { sheet_id, .. } => *sheet_id,
        },
    )?;
    let xml = w.xml(&s.part_path)?;
    let ns = namespaced_elements(&xml)?;
    let root = Node::root(&xml, &ns)?;
    let ext = spark_ext(root);
    let container = ext.and_then(|v| v.find(X14, "sparklineGroups"));
    let existing = groups(root)
        .map(|n| Ok((n, group(n)?)))
        .collect::<Result<Vec<_>>>()?;
    let (id, action, y) = match edit {
        Upsert { group: g, .. } => {
            let first = g
                .items
                .first()
                .ok_or_else(|| invalid("empty sparkline group"))?
                .coord;
            let mut old = None;
            for (n, info) in existing {
                let overlaps = info
                    .items
                    .iter()
                    .any(|i| g.items.iter().any(|v| i.coord == v.coord));
                if info.id == g.id || (g.id.is_empty() && overlaps) {
                    if old.is_some() {
                        return Err(invalid("overlapping sparkline groups"));
                    }
                    old = Some(n)
                } else if overlaps {
                    return Err(invalid("duplicate sparkline location"));
                }
            }
            let mut text = write_group(g, old, axes)?;
            let y = if let Some(n) = old {
                splice(&xml, vec![(n.span(), text)])
            } else if let Some(n) = container {
                splice(&xml, vec![(n.span(), n.append(&text))])
            } else {
                text = format!(
                    r#"<x14:sparklineGroups xmlns:x14="{X14}">{text}</x14:sparklineGroups>"#
                );
                if let Some(n) = ext {
                    splice(&xml, vec![(n.span(), n.append(&text))])
                } else {
                    let p = prefix(root.tag());
                    struct_edit::splice_container_child(
                        &xml,
                        "extLst",
                        &format!("<{p}extLst>"),
                        &format!(r#"<{p}ext uri="{SPARK}">{text}</{p}ext>"#),
                    )?
                }
            };
            (
                old.and_then(|n| n.get("xr2:uid"))
                    .map_or_else(|| first.to_string(), str::to_owned),
                "upsert",
                y,
            )
        }
        Delete { coord, .. } => {
            let Some((n, g)) = existing
                .iter()
                .find(|(_, g)| g.items.iter().any(|i| i.coord == *coord))
            else {
                return Ok(vec![]);
            };
            let list = n.require("sparklines")?;
            let mut target = list
                .children()
                .find(|v| item(*v).is_some_and(|i| i.coord == *coord))
                .ok_or_else(|| invalid("missing sparkline"))?;
            if list.children().filter(|n| n.e.name == "sparkline").count() == 1 {
                target = *n;
                if existing.len() == 1 {
                    target = container.unwrap();
                    for parent in [ext.unwrap(), root.require("extLst")?] {
                        if parent.direct().count() != 1 {
                            break;
                        }
                        target = parent
                    }
                }
            }
            (
                g.id.clone(),
                "delete",
                splice(&xml, vec![(target.span(), String::new())]),
            )
        }
    };
    if y != xml {
        w.put(&s.part_path, y)
    }
    Ok(change(s, "sparkline", id, action))
}

#[cfg(test)]
pub(crate) fn reopen(w: &WorkingParts) -> XlsxWorkbook {
    let mut parts = BTreeMap::new();
    for k in w
        .package
        .entry_names()
        .iter()
        .chain(w.parts.keys())
        .filter(|k| w.has(k))
    {
        let bytes = w
            .parts
            .get(k)
            .and_then(|v| v.clone())
            .unwrap_or_else(|| w.package.read_part(k).unwrap());
        parts.insert(k.as_str(), bytes);
    }
    let entries = parts
        .iter()
        .map(|(k, v)| (*k, v.as_slice()))
        .collect::<Vec<_>>();
    reader::load_workbook(opc::OpcPackage::create(&entries).unwrap()).unwrap()
}

#[cfg(test)]
mod tests {
    use super::*;
    const SHEET: &str = "xl/worksheets/sheet1.xml";
    const DRAW: &str = "xl/drawings/drawing1.xml";
    const KR: &str = "xl/drawings/charts/chart1.xml";
    fn fixture(file: &str) -> XlsxWorkbook {
        XlsxWorkbook::open(
            std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../bitefoundry-opc/tests/fixtures")
                .join(file),
        )
        .unwrap()
    }
    fn sample(kind: ChartKind) -> ChartInfo {
        ChartInfo {
            id: String::new(),
            part_path: String::new(),
            kind,
            grouping: ChartGrouping::Stacked,
            title: Some("Q1 & Q2".into()),
            legend: Some(LegendPos::TopRight),
            category_axis_title: Some("Months".into()),
            value_axis_title: Some("Sales".into()),
            empty_cells: EmptyCellsMode::Span,
            anchor: TwoCellAnchor {
                from_col_off: 9525,
                from_row_off: 20,
                to_col: 8,
                to_row: 13,
                to_row_off: 22,
                ..Default::default()
            },
            is_3d_unsupported: false,
            external_source: None,
            unsupported_plot: None,
            series: vec![ChartSeries {
                name: Some("West".into()),
                categories_formula: Some("Sheet1!$A$1:$A$3".into()),
                values_formula: "Sheet1!$B$1:$B$3".into(),
                color: Some(StyleColor::Rgb("FF1234".into())),
                ..Default::default()
            }],
        }
    }
    fn cells(w: &mut WorkingParts) {
        w.put(SHEET,w.xml(SHEET).unwrap().replace("<sheetData/>",r#"<sheetData><row r="1"><c r="A1"><v>9</v></c><c r="B1"><v>1</v></c></row><row r="2"><c r="B2"><f>1+2</f></c></row><row r="3"><c r="B3"><v>8</v></c></row></sheetData>"#))
    }

    #[test]
    fn all_families_cached_values_and_display() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let mut w = WorkingParts::new(&wb.package);
        cells(&mut w);
        let kinds = [Col, Bar, Line, Area, Pie, Doughnut, Scatter];
        let display = ChartDisplay {
            data_labels: true,
            plot_visible_only: false,
        };
        for kind in kinds {
            let c = sample(kind);
            apply_chart_edit_with_display(
                &mut w,
                &wb,
                &ChartEdit::Add {
                    sheet_id: 1,
                    chart: c,
                },
                Some(display),
            )
            .unwrap();
        }
        let book = reopen(&w);
        let read = book.charts(1).unwrap();
        assert_eq!(read.len(), kinds.len());
        for (c, k) in read.into_iter().zip(kinds) {
            let original = sample(k);
            assert_eq!(c.kind, k);
            assert_eq!(c.title, original.title);
            assert_eq!(c.anchor, original.anchor);
            assert_eq!(c.legend, original.legend);
            assert_eq!(c.empty_cells, original.empty_cells);
            assert_eq!(chart_display(&book, 1, &c.id).unwrap(), display);
            if !matches!(k, Pie | Doughnut) {
                assert_eq!(c.category_axis_title, original.category_axis_title);
                assert_eq!(c.value_axis_title, original.value_axis_title);
            }
            if !matches!(k, Pie | Doughnut | Scatter) {
                assert_eq!(c.grouping, original.grouping)
            }
            assert_eq!(
                c.series[0].values,
                vec![
                    CellValue::Number(1.),
                    CellValue::Empty,
                    CellValue::Number(8.)
                ]
            );
            assert_eq!(
                c.series[0].categories_formula,
                original.series[0].categories_formula
            );
            assert_eq!(c.series[0].name, original.series[0].name);
            assert_eq!(c.series[0].color, original.series[0].color);
            if k == Scatter {
                assert_eq!(c.series[0].categories[0], CellValue::Number(9.));
                assert!(w.xml(&c.part_path).unwrap().contains("<c:yVal>"))
            }
        }
    }
    #[test]
    fn drawing_sharing_move_and_exclusive_gc() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let mut w = WorkingParts::new(&wb.package);
        let add = ChartEdit::Add {
            sheet_id: 1,
            chart: sample(Line),
        };
        let first = apply_chart_edit(&mut w, &wb, &add).unwrap()[0].id.clone();
        let second = apply_chart_edit(&mut w, &wb, &add).unwrap()[0].id.clone();
        assert_ne!(first, second);
        assert_eq!(w.xml(SHEET).unwrap().matches("<drawing ").count(), 1);
        assert!(w.xml(SHEET).unwrap().contains("xmlns:r="));
        let drawing = w.xml(DRAW).unwrap();
        assert!(drawing.contains("cNvPr id=\"1\"") && drawing.contains("cNvPr id=\"2\""));
        let chart = "xl/charts/chart1.xml";
        let bytes = w.xml(chart).unwrap();
        let anchor = TwoCellAnchor {
            from_col: 2,
            to_col: 7,
            to_row: 33,
            to_col_off: 9525,
            ..Default::default()
        };
        apply_chart_edit(
            &mut w,
            &wb,
            &ChartEdit::Move {
                sheet_id: 1,
                id: first.clone(),
                anchor,
            },
        )
        .unwrap();
        assert_eq!(w.xml(chart).unwrap(), bytes);
        assert_eq!(reopen(&w).charts(1).unwrap()[0].anchor, anchor);
        let links = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style1.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors1.xml"/></Relationships>"#;
        w.put(&rels_path_for(chart), links);
        w.put("xl/charts/style1.xml", "<style/>");
        w.put("xl/charts/colors1.xml", "<colors/>");
        w.put(
            "xl/charts/_rels/chart2.xml.rels",
            links.replace("style1.xml", "style2.xml"),
        );
        apply_chart_edit(
            &mut w,
            &wb,
            &ChartEdit::Delete {
                sheet_id: 1,
                id: first,
            },
        )
        .unwrap();
        assert!(!w.has(chart) && !w.has("xl/charts/style1.xml"));
        assert!(w.has(DRAW) && w.has("xl/charts/colors1.xml"));
        assert_eq!(reopen(&w).charts(1).unwrap().len(), 1);
        apply_chart_edit(
            &mut w,
            &wb,
            &ChartEdit::Delete {
                sheet_id: 1,
                id: second,
            },
        )
        .unwrap();
        assert!(!w.has(DRAW) && !w.has("xl/charts/colors1.xml"));
        assert!(!w.xml(SHEET).unwrap().contains("<drawing "));
    }

    fn sync(w: &mut WorkingParts, wb: &XlsxWorkbook, coord: &str) -> bool {
        let name = wb.info.sheets[0].name.clone();
        sync_affected_chart_caches(
            w,
            wb,
            &BTreeSet::from([name.clone()]),
            &BTreeSet::from([(name, CellCoord::from_a1(coord).unwrap())]),
        )
        .unwrap()
    }

    #[test]
    fn rooted_bom_and_excel_targeted_sync() {
        for file in ["budget_kr.xlsx", "budget_excel_chart.xlsx"] {
            let wb = fixture(file);
            let mut w = WorkingParts::new(&wb.package);
            let c = wb.charts(1).unwrap().remove(0);
            assert_eq!(c.title.as_deref(), Some("예산 요약"));
            if file == "budget_kr.xlsx" {
                assert_eq!(c.part_path, KR)
            }
            let x = w.xml(&c.part_path).unwrap();
            w.put(
                SHEET,
                w.xml(SHEET).unwrap().replace("<v>1000</v>", "<v>1200</v>"),
            );
            assert!(!sync(&mut w, &wb, "D99"));
            assert!(!w.parts.contains_key(&c.part_path));
            assert!(sync(&mut w, &wb, "B2"));
            let expected = x.replace("<c:v>1000</c:v>", "<c:v>1200</c:v>");
            assert_eq!(w.xml(&c.part_path).unwrap(), expected);
            assert!(!sync(&mut w, &wb, "B2"));
            w.put(
                SHEET,
                w.xml(SHEET)
                    .unwrap()
                    .replace(r#"<c r="A2" t="s">"#, r#"<c r="A2" t="str">"#)
                    .replace(
                        r#"<c r="A2" t="str"><v>0</v>"#,
                        r#"<c r="A2" t="str"><v>클라우드비</v>"#,
                    )
                    .replace(
                        r#"<c r="A2" t="str"><v>2</v>"#,
                        r#"<c r="A2" t="str"><v>클라우드비</v>"#,
                    ),
            );
            assert!(sync(&mut w, &wb, "A2"));
            assert_eq!(
                w.xml(&c.part_path).unwrap(),
                expected.replacen("서버비", "클라우드비", 1)
            );
        }
    }
    #[test]
    fn no_op_sparse_and_external() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        let mut w = WorkingParts::new(&wb.package);
        cells(&mut w);
        let mut chart = sample(Col);
        chart.series.push(ChartSeries {
            values_formula: "'[1]Other'!B1:B3".into(),
            values: vec![CellValue::Number(77.)],
            ..Default::default()
        });
        apply_chart_edit(&mut w, &wb, &ChartEdit::Add { sheet_id: 1, chart }).unwrap();
        let wb = reopen(&w);
        let mut w = WorkingParts::new(&wb.package);
        let c = wb.charts(1).unwrap().remove(0);
        assert!(c.external_source.is_some());
        assert!(!sync(&mut w, &wb, "B1"));
        assert!(w.parts.is_empty());
        let x = w.xml(&c.part_path).unwrap();
        w.put(
            SHEET,
            w.xml(SHEET)
                .unwrap()
                .replace("<f>1+2</f>", "<f>1+2</f><v>3</v>"),
        );
        assert!(sync(&mut w, &wb, "B2"));
        assert_eq!(
            w.xml(&c.part_path).unwrap(),
            x.replace(
                r#"<c:pt idx="2">"#,
                r#"<c:pt idx="1"><c:v>3</c:v></c:pt><c:pt idx="2">"#
            )
        );
        w.parts.remove(SHEET);
        assert!(sync(&mut w, &wb, "B2"));
        assert_eq!(w.xml(&c.part_path).unwrap(), x);
    }
    #[test]
    fn external_refs_skip_strings_and_structured_refs() {
        for f in [
            "[1]Sheet1!$A$1",
            "'[1]Other'!B1:B3",
            "SUM([2]S!A1)",
            r#""x"&[1]S!A1"#,
        ] {
            assert!(external_ref(f), "{f}");
        }
        for f in [
            "Sheet1!$A$1:$A$3",
            r#""[1]"&Sheet1!A1"#,
            "Table1[Sales]",
            "Table1[[#Data],[Sales]]",
            "Table1[@Sales]",
            "'It''s'!A1",
        ] {
            assert!(!external_ref(f), "{f}");
        }
    }

    #[test]
    fn unsupported_charts_still_move_and_delete() {
        let wb = fixture("budget_kr.xlsx");
        let mut w = WorkingParts::new(&wb.package);
        w.put(KR, w.xml(KR).unwrap().replace("barChart", "radarChart"));
        let c = read_all(&w, sheet(&wb, 1).unwrap()).unwrap().remove(0).0;
        assert!(c.is_3d_unsupported);
        let anchor = TwoCellAnchor {
            to_col: c.anchor.to_col + 1,
            ..c.anchor
        };
        let id = c.id.clone();
        let moved = ChartEdit::Move {
            sheet_id: 1,
            id: id.clone(),
            anchor,
        };
        apply_chart_edit(&mut w, &wb, &moved).unwrap();
        apply_chart_edit(&mut w, &wb, &ChartEdit::Delete { sheet_id: 1, id }).unwrap();
        assert!(read_all(&w, sheet(&wb, 1).unwrap()).unwrap().is_empty());
    }
    #[test]
    fn unsupported_plots_never_flattened() {
        let wb = fixture("budget_kr.xlsx");
        for name in [
            "stockChart",
            "bar3DChart",
            "area3DChart",
            "line3DChart",
            "pie3DChart",
            "surfaceChart",
            "surface3DChart",
            "radarChart",
            "bubbleChart",
            "ofPieChart",
            "combo",
        ] {
            let mut w = WorkingParts::new(&wb.package);
            let x = w.xml(KR).unwrap();
            let x = if name == "combo" {
                x.replace("</c:barChart>", "</c:barChart><c:lineChart/>")
            } else {
                x.replace("barChart", name)
            };
            w.put(KR, x.clone());
            let mut c = read_all(&w, sheet(&wb, 1).unwrap()).unwrap().remove(0).0;
            assert!(c.is_3d_unsupported && !c.series.is_empty());
            c.is_3d_unsupported = false;
            c.unsupported_plot = None;
            assert!(apply_chart_edit(
                &mut w,
                &wb,
                &ChartEdit::Update {
                    sheet_id: 1,
                    chart: c
                }
            )
            .is_err());
            w.put(SHEET, w.xml(SHEET).unwrap().replace("1000", "2000"));
            assert!(!sync(&mut w, &wb, "B2"));
            assert_eq!(w.xml(KR).unwrap(), x);
        }
    }
    #[test]
    fn kind_changes_keep_axis_identity_and_sibling_markup() -> Result<()> {
        let wb = fixture("budget_kr.xlsx");
        let mut w = WorkingParts::new(&wb.package);
        let chart = wb.charts(1)?.remove(0);
        w.put(KR, w.xml(KR)?.replace("예산 요약", "예산</a:t><a:t> 요약"));
        for kind in [Scatter, Line, Pie, Doughnut, Bar, Col] {
            let mut c = read_all(&w, sheet(&wb, 1)?)?.remove(0).0;
            c.title = Some("New".into());
            c.kind = kind;
            c.category_axis_title = Some("X".into());
            c.value_axis_title = Some("Y".into());
            apply_chart_edit(
                &mut w,
                &wb,
                &ChartEdit::Update {
                    sheet_id: 1,
                    chart: c,
                },
            )?;
            let read = reopen(&w).charts(1)?.remove(0);
            assert_eq!(read.title.as_deref(), Some("New"));
            assert_eq!(read.kind, kind);
            assert_eq!(read.series[0].values, chart.series[0].values);
            assert_eq!(read.series[0].color, chart.series[0].color);
            if !matches!(kind, Pie | Doughnut) {
                assert_eq!(read.category_axis_title.as_deref(), Some("X"));
                assert_eq!(read.value_axis_title.as_deref(), Some("Y"));
                assert!(w.xml(KR)?.contains("crossAx"));
            }
        }
        let mut c = chart;
        c.id.clear();
        apply_chart_edit(
            &mut w,
            &wb,
            &ChartEdit::Add {
                sheet_id: 1,
                chart: c,
            },
        )?;
        assert_eq!(reopen(&w).charts(1)?.len(), 2);
        assert!(w.xml(&rels_path_for(DRAW))?.starts_with('\u{feff}'));
        assert_eq!(w.xml(SHEET)?.matches("<drawing ").count(), 1);
        Ok(())
    }

    #[test]
    fn update_preserves_styles_and_picture() {
        let wb = fixture("budget_excel_chart.xlsx");
        let mut w = WorkingParts::new(&wb.package);
        let mut c = wb.charts(1).unwrap().remove(0);
        let x = w.xml(&c.part_path).unwrap();
        c.title = Some("Title & name".into());
        let update = |c: ChartInfo| ChartEdit::Update {
            sheet_id: 1,
            chart: c,
        };
        apply_chart_edit(&mut w, &wb, &update(c.clone())).unwrap();
        assert_eq!(
            w.xml(&c.part_path).unwrap(),
            x.replace("예산 요약", "Title &amp; name")
        );
        c.kind = Line;
        c.series[0].values_formula = "예산!$B$2:$B$3".into();
        apply_chart_edit(&mut w, &wb, &update(c.clone())).unwrap();
        let result = w.xml(&c.part_path).unwrap();
        assert!(result.contains("167771007") && result.contains("uniqueId"));
        assert!(!result.contains("invertIfNegative"));
        assert_eq!(reopen(&w).charts(1).unwrap()[0].kind, Line);
        let pic = "<xdr:oneCellAnchor><xdr:pic/></xdr:oneCellAnchor>";
        w.put(
            DRAW,
            w.xml(DRAW)
                .unwrap()
                .replace("</xdr:wsDr>", &format!("{pic}</xdr:wsDr>")),
        );
        apply_chart_edit(
            &mut w,
            &wb,
            &ChartEdit::Delete {
                sheet_id: 1,
                id: c.id,
            },
        )
        .unwrap();
        assert!(w.xml(DRAW).unwrap().contains(pic));
    }
    #[test]
    fn drawing_objects_count_top_level_anchors() {
        let wb = fixture("budget_kr.xlsx");
        assert_eq!(wb.drawing_object_counts(1).unwrap(), Default::default());
        let mut w = WorkingParts::new(&wb.package);
        let objects = "<xdr:oneCellAnchor><xdr:pic/></xdr:oneCellAnchor><xdr:twoCellAnchor><xdr:sp/></xdr:twoCellAnchor><xdr:absoluteAnchor><xdr:grpSp><xdr:sp/><xdr:pic/></xdr:grpSp></xdr:absoluteAnchor><xdr:twoCellAnchor><xdr:cxnSp/></xdr:twoCellAnchor>";
        let x = w.xml(DRAW).unwrap();
        w.put(
            DRAW,
            x.replace("</xdr:wsDr>", &format!("{objects}</xdr:wsDr>")),
        );
        let counts = DrawingObjectCounts {
            pictures: 1,
            shapes: 1,
            connectors: 1,
            groups: 1,
        };
        assert_eq!(reopen(&w).drawing_object_counts(1).unwrap(), counts);
    }
}

#[cfg(test)]
#[test]
fn sparkline_aliases_upsert_and_partial_delete() -> Result<()> {
    let wb = XlsxWorkbook::create_blank()?;
    let mut w = WorkingParts::new(&wb.package);
    let path = &sheet(&wb, 1)?.part_path;
    let sibling = r#"<ext uri="unrelated"><a:keep xmlns:a="urn:alias"/></ext>"#;
    let before = format!(
        r#"<extLst>{sibling}<ext uri="{}"><z:sparklineGroups xmlns:z="{X14}" xmlns:q="{XM}"><z:sparklineGroup type="column" minAxisType="group"><z:colorSeries theme="4" tint="-0.2"/><z:sparklines><z:sparkline><q:f>Sheet1!A1:A3</q:f><q:sqref>C1</q:sqref></z:sparkline></z:sparklines></z:sparklineGroup></z:sparklineGroups></ext>{sibling}</extLst>"#,
        SPARK.to_lowercase()
    );
    w.put(
        path,
        w.xml(path)?
            .replace("</worksheet>", &format!("{before}</worksheet>")),
    );
    let mut g = reopen(&w).sparklines(1)?.remove(0);
    assert_eq!(g.kind, SparklineKind::Column);
    assert_eq!(
        g.colors.series,
        Some(StyleColor::Theme {
            theme: 4,
            tint: Some(-0.2)
        })
    );
    g.kind = SparklineKind::Stacked;
    g.negative = true;
    g.high = true;
    g.low = true;
    g.display_axis = true;
    g.empty_cells = EmptyCellsMode::Zero;
    g.items.push(SparklineItem {
        coord: CellCoord::from_a1("C2").unwrap(),
        formula: "Sheet1!B1:B3".into(),
    });
    let upsert = |g| SparklineEdit::Upsert {
        sheet_id: 1,
        group: Box::new(g),
    };
    apply_sparkline_edit(&mut w, &wb, &upsert(g.clone()))?;
    let book = reopen(&w);
    assert_eq!(book.sparklines(1)?, vec![g.clone()]);
    assert!(sparkline_axes(&book, 1, &g.id)?.group_min);
    assert_eq!(w.xml(path)?.to_uppercase().matches(SPARK).count(), 1);
    let axes = SparklineAxes {
        group_min: false,
        group_max: true,
    };
    apply_sparkline_edit_with_axes(&mut w, &wb, &upsert(g.clone()), Some(axes))?;
    assert_eq!(sparkline_axes(&reopen(&w), 1, &g.id)?, axes);
    let delete = |row| SparklineEdit::Delete {
        sheet_id: 1,
        coord: CellCoord::new(row, 3).unwrap(),
    };
    apply_sparkline_edit(&mut w, &wb, &delete(2))?;
    g.items.pop();
    assert_eq!(reopen(&w).sparklines(1)?, vec![g.clone()]);
    apply_sparkline_edit(&mut w, &wb, &delete(1))?;
    assert!(w
        .xml(path)?
        .contains(&format!("<extLst>{sibling}{sibling}</extLst>")));
    g.kind = SparklineKind::Line;
    apply_sparkline_edit(&mut w, &wb, &upsert(g.clone()))?;
    assert_eq!(reopen(&w).sparklines(1)?, vec![g]);
    Ok(())
}
