//! Chart parts and their embedded workbooks. All writes use the same overlay.
use crate::{
    slide_ops::*,
    tables::{color_xml, frame, frames},
    theme::parse_color,
    types::*,
    xml_util::*,
    WorkingParts,
};
use bitefoundry_opc::resolve_rel_target;
use std::collections::{BTreeMap, BTreeSet};
use ChartGrouping::*;
use ChartKind::*;

const MAX_CHART_POINTS: usize = 65_536;
const C: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const PACKAGE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";
fn data_error(reason: &str) -> PptxError {
    PptxError::ChartExternalData(reason.into())
}
fn chart(root: &Element) -> Result<&Element> {
    root.child(C, "chart")
        .ok_or_else(|| PptxError::NotFound("c:chart".into()))
}
fn plot(root: &Element) -> Result<(&Element, &Element, ChartKind)> {
    let area = chart(root)?
        .child(C, "plotArea")
        .ok_or_else(|| PptxError::NotFound("plotArea".into()))?;
    for n in area.children.iter().filter(|n| n.uri == C) {
        let kind = match n.name.as_str() {
            "barChart" => {
                if n.child(C, "barDir").and_then(|n| n.attr("val")) == Some("bar") {
                    Bar
                } else {
                    Col
                }
            }
            "lineChart" => Line,
            "areaChart" => Area,
            "pieChart" => Pie,
            "doughnutChart" => Doughnut,
            "scatterChart" => Scatter,
            name if name.ends_with("Chart") => Unsupported,
            _ => continue,
        };
        return Ok((area, n, kind));
    }
    Err(PptxError::Unsupported("chart family".into()))
}
fn is_cache(n: &Element) -> bool {
    n.uri == C
        && matches!(
            n.name.as_str(),
            "strCache" | "numCache" | "strLit" | "numLit" | "multiLvlStrCache"
        )
}

// Count each sparse cache once, including caches in other combo families.
// All levels describe the same slots, only the first supplies their labels.
fn check_point_budget(root: &Element) -> Result<()> {
    let mut remaining = MAX_CHART_POINTS;
    for cache in nodes(root).filter(|n| is_cache(n)) {
        let mut len = 0;
        for p in cache.children.iter().chain(
            cache
                .children
                .iter()
                .filter(|n| n.is(C, "lvl"))
                .flat_map(|n| &n.children),
        ) {
            let size = if p.is(C, "ptCount") {
                p.num("val").unwrap_or(usize::MAX)
            } else if p.is(C, "pt") {
                p.num::<usize>("idx")
                    .unwrap_or(usize::MAX)
                    .saturating_add(1)
            } else {
                continue;
            };
            len = len.max(size);
        }
        remaining = remaining.checked_sub(len).ok_or_else(|| {
            PptxError::InvalidPptx(format!("chart exceeds {MAX_CHART_POINTS} points"))
        })?;
    }
    Ok(())
}
fn points(n: Option<&Element>) -> Vec<String> {
    let Some(cache) = n.and_then(|n| nodes(n).find(|c| is_cache(c))) else {
        return vec![];
    };
    let count = cache
        .child(C, "ptCount")
        .and_then(|n| n.num("val"))
        .unwrap_or(0);
    let mut pts = vec![String::new(); count];
    let leaf = cache.child(C, "lvl").unwrap_or(cache);
    for p in leaf.children.iter().filter(|p| p.is(C, "pt")) {
        let i = p.num::<usize>("idx").unwrap_or(pts.len());
        if i >= pts.len() {
            pts.resize(i + 1, String::new());
        }
        if let Some(v) = p.child(C, "v") {
            pts[i].clone_from(&v.text);
        }
    }
    pts
}
fn label(n: &Element) -> String {
    let mut out = String::new();
    let mut paragraph = false;
    for el in nodes(n.child(C, "tx").unwrap_or(n)) {
        if el.is(NS_DML, "p") {
            if paragraph {
                out.push('\n');
            }
            paragraph = true;
        } else if el.is(NS_DML, "t") || el.is(C, "v") {
            out.push_str(&el.text);
        }
    }
    out
}
fn color_parent(sp: &Element, kind: ChartKind) -> Option<&Element> {
    if matches!(kind, Line | Scatter) {
        sp.a("ln")
    } else {
        Some(sp)
    }
}
fn finite(s: &str) -> Option<f64> {
    s.parse::<f64>().ok().filter(|v| v.is_finite())
}
fn series(n: &Element, kind: ChartKind) -> ChartSeriesData {
    let nums = |name| points(n.child(C, name)).iter().map(|s| finite(s)).collect();
    ChartSeriesData {
        name: n.child(C, "tx").map(label).unwrap_or_default(),
        categories: points(n.child(C, "cat")),
        x_values: nums("xVal"),
        values: nums(if n.child(C, "yVal").is_some() {
            "yVal"
        } else {
            "val"
        }),
        color: n
            .child(C, "spPr")
            .and_then(|sp| color_parent(sp, kind)?.a("solidFill"))
            .and_then(|f| f.children.iter().find_map(parse_color)),
        ..Default::default()
    }
}
pub fn parse_chart(
    w: &WorkingParts<'_>,
    path: &str,
    shape_id: u32,
    rel_id: &str,
) -> Result<ChartSummary> {
    let root = parse(&w.read_utf8(path)?)?;
    let (family, kind) = if root.is(NS_CHART_EX, "chartSpace") {
        (&root, Unsupported)
    } else {
        let (_, family, kind) = plot(&root)?;
        (family, kind)
    };
    if kind == Unsupported {
        return Ok(ChartSummary {
            shape_id,
            rel_id: rel_id.into(),
            part_path: path.into(),
            kind,
            raw_family: Some(if family.uri == NS_CHART_EX {
                "chartEx".into()
            } else {
                family.name.clone()
            }),
            ..Default::default()
        });
    }
    check_point_budget(&root)?;
    let grouping = match family.child(C, "grouping").and_then(|g| g.attr("val")) {
        Some("standard") => Some(Standard),
        Some("clustered") => Some(Clustered),
        Some("stacked") => Some(Stacked),
        Some("percentStacked") => Some(PercentStacked),
        _ => None,
    };
    let mut workbook_part = None;
    let mut external_data = false;
    if let Some(ext) = root.child(C, "externalData") {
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
                workbook_part = Some(resolve_rel_target(path, &r.target)?)
            }
            _ => external_data = true,
        }
    }
    Ok(ChartSummary {
        shape_id,
        rel_id: rel_id.into(),
        part_path: path.into(),
        kind,
        raw_family: None,
        grouping,
        workbook_part,
        external_data,
        title: chart(&root)?.child(C, "title").map(label),
        series: family
            .children
            .iter()
            .filter(|n| n.is(C, "ser"))
            .map(|n| series(n, kind))
            .collect(),
        ..Default::default()
    })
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
            let chart = data
                .child(C, "chart")
                .or_else(|| data.child(NS_CHART_EX, "chart"))?;
            Some((id, chart.attr_ns(NS_REL, "id")?))
        })
        .map(|(id, rid)| {
            let r = rels
                .iter()
                .find(|r| {
                    r.id == rid
                        && (r.rel_type == REL_CHART || r.rel_type.ends_with("/chartEx"))
                        && !r.is_external()
                })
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
    let mut sheet = None;
    for f in nodes(root).filter(|n| n.is(C, "f")) {
        let error = || data_error(&f.text);
        let (name, addr) = f.text.rsplit_once('!').ok_or_else(error)?;
        let mut range = addr.split(':');
        let (col, row) = cell(range.next().unwrap()).ok_or_else(error)?;
        if let Some(last) = range.next() {
            let (end_col, end_row) = cell(last).ok_or_else(error)?;
            if col != end_col || row > end_row {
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
fn reference(tag: &str, kind: &str, sheet: &str, col: &str, values: &[String]) -> String {
    let n = values.len();
    let formula = if tag == "tx" {
        format!("{sheet}!${col}$1")
    } else {
        format!("{sheet}!${col}$2:${col}${}", n.max(1) + 1)
    };
    let mut out = format!(
        r#"<c:{tag}><c:{kind}Ref><c:f>{}</c:f><c:{kind}Cache>"#,
        xml_escape_text(&formula)
    );
    if kind == "num" {
        out += "<c:formatCode>General</c:formatCode>"
    }
    out += &format!(r#"<c:ptCount val="{n}"/>"#);
    for (idx, s) in values.iter().enumerate() {
        if !s.is_empty() {
            out += &format!(
                r#"<c:pt idx="{idx}"><c:v>{}</c:v></c:pt>"#,
                xml_escape_text(s)
            )
        }
    }
    out + &format!("</c:{kind}Cache></c:{kind}Ref></c:{tag}>")
}
fn write_series(data: &[ChartSeriesData], kind: ChartKind, sheet: &str) -> String {
    let numbers = |v: &[Option<f64>]| {
        v.iter()
            .map(|n| {
                n.filter(|v| v.is_finite())
                    .map(|n| n.to_string())
                    .unwrap_or_default()
            })
            .collect::<Vec<_>>()
    };
    let mut out = String::new();
    let shared = data.windows(2).all(|p| {
        if kind == Scatter {
            p[0].x_values == p[1].x_values
        } else {
            p[0].categories == p[1].categories
        }
    });
    for (i, s) in data.iter().enumerate() {
        let x = column(if shared { 1 } else { 2 * i + 1 });
        let col = column(if shared { i + 2 } else { 2 * i + 2 });
        out += &format!(r#"<c:ser><c:idx val="{i}"/><c:order val="{i}"/>"#);
        out += &reference("tx", "str", sheet, &col, std::slice::from_ref(&s.name));
        if let Some(c) = &s.color {
            let mut fill = format!("<a:solidFill>{}</a:solidFill>", color_xml(c));
            if matches!(kind, Line | Scatter) {
                fill = format!("<a:ln>{fill}</a:ln>")
            }
            out += &format!("<c:spPr>{fill}</c:spPr>");
        }
        if kind == Scatter {
            out += &reference("xVal", "num", sheet, &x, &numbers(&s.x_values));
            out += &reference("yVal", "num", sheet, &col, &numbers(&s.values));
        } else {
            out += &reference("cat", "str", sheet, &x, &s.categories);
            out += &reference("val", "num", sheet, &col, &numbers(&s.values));
        }
        out += "</c:ser>";
    }
    out
}

fn grouping(g: Option<ChartGrouping>, kind: ChartKind) -> String {
    let bar = matches!(kind, Col | Bar);
    let val = match g {
        Some(Stacked) => "stacked",
        Some(PercentStacked) => "percentStacked",
        _ if bar => "clustered",
        _ => "standard",
    };
    format!(r#"<c:grouping val="{val}"/>"#)
}
/// The chart families chart edits can write.
fn editable(kind: ChartKind) -> bool {
    matches!(kind, Col | Bar | Area | Pie | Doughnut | Line | Scatter)
}
fn family(
    kind: ChartKind,
    g: Option<ChartGrouping>,
    ids: &[u32],
) -> Result<(&'static str, String, String)> {
    let tag = match kind {
        Col | Bar => "barChart",
        Area => "areaChart",
        Pie => "pieChart",
        Doughnut => "doughnutChart",
        Line => "lineChart",
        Scatter => "scatterChart",
        _ => return Err(PptxError::Unsupported(format!("{kind:?} chart edit"))),
    };
    let mut out = String::new();
    if matches!(kind, Col | Bar) {
        out += &format!(
            r#"<c:barDir val="{}"/>"#,
            if kind == Col { "col" } else { "bar" }
        )
    }
    match kind {
        Scatter => out += r#"<c:scatterStyle val="lineMarker"/>"#,
        Pie | Doughnut => out += r#"<c:varyColors val="1"/>"#,
        _ => out += &grouping(g, kind),
    }
    let mut end = String::new();
    if kind == Doughnut {
        end += r#"<c:holeSize val="50"/>"#
    }
    for id in ids {
        end += &format!(r#"<c:axId val="{id}"/>"#);
    }
    Ok((tag, out, end))
}
fn axes(kind: ChartKind, ids: &[u32]) -> String {
    let mut out = String::new();
    for (i, id) in ids.iter().enumerate() {
        let axis = if i == 0 && kind != Scatter {
            "catAx"
        } else {
            "valAx"
        };
        let pos = if (i == 0) ^ (kind == Bar) { "b" } else { "l" };
        out += &format!(
            r#"<c:{axis}><c:axId val="{id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="{pos}"/><c:crossAx val="{}"/></c:{axis}>"#,
            ids[1 - i]
        );
    }
    out
}
fn axis_ids(n: &Element) -> Vec<u32> {
    n.children
        .iter()
        .filter(|c| c.is(C, "axId"))
        .filter_map(|c| c.num("val"))
        .collect()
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
        if child.name.ends_with("Chart") {
            after = child
                .alt_wrapper
                .as_ref()
                .map_or(child.span.end, |w| w.span.end);
            if child.span.start != old.span.start {
                pairs.push(axis_ids(child));
            }
        } else if matches!(child.name.as_str(), "catAx" | "dateAx" | "valAx" | "serAx") {
            if let Some(id) = child.child(C, "axId").and_then(|n| n.num::<u32>("val")) {
                defs.insert(id, child);
            }
        }
    }
    let mut siblings = BTreeSet::new();
    for id in pairs[1..].iter().flatten() {
        siblings.insert(*id);
        if let Some(cross) = defs.get(id).and_then(|axis| axis.child(C, "crossAx")) {
            siblings.extend(cross.num::<u32>("val"));
        }
    }
    let mut ids = vec![];
    if !matches!(kind, Pie | Doughnut) {
        // Reuse a complete pair, keeping primary/secondary axes and their formatting together.
        let compatible = |(i, id): (usize, &u32)| {
            let Some(axis) = defs.get(id) else {
                return false;
            };
            let right_type = if i == 0 && kind != Scatter {
                matches!(axis.name.as_str(), "catAx" | "dateAx")
            } else {
                axis.name == "valAx"
            };
            let horizontal = (i == 0) ^ (kind == Bar);
            right_type
                && axis
                    .child(C, "axPos")
                    .and_then(|n| n.attr("val"))
                    .is_none_or(|p| matches!(p, "b" | "t") == horizontal)
        };
        if let Some(pair) = pairs
            .iter()
            .find(|pair| pair.len() == 2 && pair.iter().enumerate().all(compatible))
        {
            ids.clone_from(pair);
        } else {
            let mut used = siblings.clone();
            used.extend(&pairs[0]);
            used.extend(defs.keys());
            ids = (1..).filter(|id| !used.contains(id)).take(2).collect();
            edits.push((after..after, axes(kind, &ids)));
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
fn convert_series(
    xml: &str,
    ser: &Element,
    kind: ChartKind,
    edits: &mut Vec<Change>,
) -> Result<()> {
    for el in ser.children.iter().filter(|n| n.uri == C) {
        let keep = match el.name.as_str() {
            "invertIfNegative" | "shape" => matches!(kind, Bar | Col),
            "marker" | "smooth" => matches!(kind, Line | Scatter),
            "trendline" | "errBars" => !matches!(kind, Pie | Doughnut),
            "explosion" => matches!(kind, Pie | Doughnut),
            "pictureOptions" => matches!(kind, Bar | Col | Area),
            _ => true,
        };
        if !keep {
            edits.push((el.range(), String::new()));
            continue;
        }
        let to = match (kind, el.name.as_str()) {
            (Scatter, "cat") => "xVal",
            (Scatter, "val") => "yVal",
            (Scatter, _) => continue,
            (_, "xVal") => "cat",
            (_, "yVal") => "val",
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
            edits.push(insert(
                xml,
                old,
                old.children.iter().find(|n| {
                    !matches!(
                        n.name.as_str(),
                        "barDir" | "scatterStyle" | "grouping" | "varyColors" | "ser"
                    )
                }),
                fresh[next.range()].into(),
            ));
            continue;
        };
        for item in &next.children {
            let key = item.name.as_str();
            if matches!(key, "idx" | "order") {
                continue;
            }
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
                let following = prev.children.iter().find(|n| match key {
                    "tx" => !matches!(n.name.as_str(), "idx" | "order"),
                    "spPr" => !matches!(n.name.as_str(), "idx" | "order" | "tx"),
                    "cat" | "xVal" => matches!(
                        n.name.as_str(),
                        "val" | "yVal" | "smooth" | "shape" | "extLst"
                    ),
                    _ => matches!(n.name.as_str(), "smooth" | "shape" | "extLst"),
                });
                edits.push(insert(xml, prev, following, fresh[item.range()].into()));
            }
        }
    }
    edits.extend(existing.map(|n| (n.range(), String::new())));
    Ok(())
}
fn update(xml: &str, p: &ChartEditPayload, summary: &ChartSummary) -> Result<String> {
    let root = parse(xml)?;
    let ch = chart(&root)?;
    let (area, old, prev) = plot(&root)?;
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
    let mut ser = String::new();
    if let Some(data) = &p.series {
        if summary.external_data {
            return Err(data_error("linked or unsupported workbook"));
        }
        let sheet = sheet_name(&root)?;
        ser = write_series(data, kind, &sheet);
    }
    if kind != prev {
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
                    | "upDownBars" | "marker" | "smooth" | "firstSliceAng" | "holeSize" => {
                        edits.push((child.range(), String::new()));
                    }
                    _ => {}
                }
            }
            start += &ser;
            edits.push((old.body..old.body, start));
            edits.push(append(xml, old, end));
        }
    } else {
        if p.grouping.is_some() && !matches!(kind, Pie | Doughnut | Scatter) {
            let group = grouping(p.grouping, kind);
            edits.push(match old.child(C, "grouping") {
                Some(n) => (n.range(), group),
                None => insert(
                    xml,
                    old,
                    old.children.iter().find(|n| !n.is(C, "barDir")),
                    group,
                ),
            });
        }
        if p.series.is_some() {
            patch_series(xml, old, kind, &ser, &mut edits)?;
        }
    }
    if p.series.is_some() || kind != prev || p.grouping.is_some() {
        let mut tag = root.open(xml).to_owned();
        for (prefix, ns) in [("c", C), ("a", NS_DML)] {
            if root.namespaces.get(prefix).is_none_or(|v| v != ns) {
                tag = patch_attr(&tag, &format!("xmlns:{prefix}"), Some(ns))?
            }
        }
        edits.push((root.span.start..root.body, tag));
    }
    splice(xml, edits)
}
fn attach(w: &mut WorkingParts<'_>, path: &str, xml: &str, book: &str) -> Result<String> {
    let rid = link(w, path, PACKAGE, book)?;
    let root = parse(xml)?;
    let before = root
        .children
        .iter()
        .find(|n| matches!(n.name.as_str(), "printSettings" | "userShapes" | "extLst"));
    splice(
        xml,
        vec![insert(
            xml,
            &root,
            before,
            format!(r#"<c:externalData xmlns:c="{C}" xmlns:r="{NS_REL}" r:id="{rid}"/>"#),
        )],
    )
}
fn referenced(xml: &str, id: &str) -> Result<usize> {
    let root = scan(xml, None)?;
    Ok(nodes(&root)
        .filter(|n| n.is(C, "chart") && n.attr_ns(NS_REL, "id") == Some(id))
        .count())
}
/// Series payloads include a caller-prepared workbook. On the referenced
/// sheet (Sheet1 for new charts), row 1 holds series names, data starts at
/// row 2. Column A holds shared categories/X, followed by each value column.
/// Distinct category/X sets use adjacent X/Y pairs instead.
pub fn upsert_chart(
    w: &mut WorkingParts<'_>,
    slide: &str,
    shape_id: Option<u32>,
    xfrm: Option<Transform2D>,
    p: &ChartEditPayload,
) -> Result<u32> {
    if p.kind.is_some_and(|k| !editable(k)) {
        return Err(PptxError::Unsupported("chart family".into()));
    }
    let info = if let Some(id) = shape_id {
        let chart = charts_on_slide(w, slide, Some(id))?
            .pop()
            .ok_or_else(|| PptxError::NotFound(id.to_string()))?;
        if !editable(chart.kind) {
            return Err(PptxError::Unsupported(chart.raw_family.unwrap_or_default()));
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
    let mut path = w.next_part_path(CHART, "xml");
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
        let kind = p.kind.unwrap_or(Col);
        let ser = write_series(p.series.as_deref().unwrap_or_default(), kind, "Sheet1");
        let style = p
            .style
            .map(|n| format!(r#"<c:style val="{n}"/>"#))
            .unwrap_or_default();
        let heading = p.title.as_deref().map(title).unwrap_or_default();
        let ids: &[u32] = if matches!(kind, Pie | Doughnut) {
            &[]
        } else {
            &[1, 2]
        };
        let (tag, start, end) = family(kind, p.grouping, ids)?;
        xml = format!(
            r#"<c:chartSpace xmlns:c="{C}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}">{style}<c:chart>{heading}<c:plotArea><c:layout/><c:{tag}>{start}{ser}{end}</c:{tag}>{}</c:plotArea></c:chart></c:chartSpace>"#,
            axes(kind, ids)
        );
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
        let new = link(w, slide, REL_CHART, &path)?;
        let root = parse(&sx)?;
        let n = frames(&root)
            .find(|f| Some(f.0) == shape_id)
            .and_then(|f| f.2.child(C, "chart"))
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
        w.ensure_ct_override(&path, CHART_CT)?;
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
    let rid = link(w, slide, REL_CHART, &path)?;
    frame(
        w,
        slide,
        xfrm,
        C,
        &format!(r#"<c:chart xmlns:c="{C}" r:id="{rid}"/>"#),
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
        .and_then(|n| n.attr_ns(NS_REL, "id"))
        .ok_or_else(|| PptxError::NotFound("chart reference".into()))?;
    let rel = w
        .read_rels(slide)?
        .into_iter()
        .find(|r| r.id == rid && r.rel_type == REL_CHART && !r.is_external())
        .ok_or_else(|| PptxError::NotFound(rid.into()))?;
    let part = resolve_rel_target(slide, &rel.target)?;
    xml.replace_range(node.range(), "");
    if referenced(&xml, rid)? == 0 {
        w.remove_rel(slide, rid)?;
        if inbound(w, &part)? == 0 {
            let book = related(w, &part, PACKAGE)?;
            drop_part(w, &part)?;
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
