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
use std::collections::BTreeMap;
use ChartGrouping::*;
use ChartKind::*;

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
            _ => continue,
        };
        return Ok((area, n, kind));
    }
    Err(PptxError::Unsupported("chart family".into()))
}
fn points(n: Option<&Element>) -> Result<Vec<String>> {
    let mut pts = vec![];
    if let Some(n) = n {
        for p in nodes(n).filter(|p| p.uri == C) {
            let index = match p.name.as_str() {
                "ptCount" => p.num("val").unwrap_or(0),
                "pt" => p.num::<usize>("idx").unwrap_or(pts.len()).saturating_add(1),
                _ => continue,
            };
            if index > 1_048_576 {
                return Err(data_error("point outside worksheet"));
            }
            if pts.len() < index {
                pts.resize(index, String::new())
            }
            if p.name == "pt" {
                if let Some(v) = p.child(C, "v") {
                    pts[index - 1] = v.text.clone()
                }
            }
        }
    }
    Ok(pts)
}
fn label(n: &Element) -> String {
    nodes(n)
        .filter(|n| n.is(NS_DML, "t") || n.is(C, "v"))
        .map(|n| n.text.as_str())
        .collect()
}
fn series(n: &Element) -> Result<ChartSeriesData> {
    let nums = |name| -> Result<Vec<Option<f64>>> {
        Ok(points(n.child(C, name))?
            .iter()
            .map(|s| s.parse().ok())
            .collect())
    };
    Ok(ChartSeriesData {
        name: n.child(C, "tx").map(label).unwrap_or_default(),
        categories: points(n.child(C, "cat"))?,
        x_values: nums("xVal")?,
        values: nums(if n.child(C, "yVal").is_some() {
            "yVal"
        } else {
            "val"
        })?,
        color: n
            .child(C, "spPr")
            .and_then(|sp| sp.a("solidFill").or_else(|| sp.a("ln")?.a("solidFill")))
            .and_then(|f| f.children.iter().find_map(parse_color)),
    })
}
pub fn parse_chart(
    w: &WorkingParts<'_>,
    path: &str,
    shape_id: u32,
    rel_id: &str,
) -> Result<ChartSummary> {
    let root = parse(&w.read_utf8(path)?)?;
    let (_, family, kind) = plot(&root)?;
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
            .map(series)
            .collect::<Result<_>>()?,
    })
}
pub fn read_charts(w: &WorkingParts<'_>, slide: &str) -> Result<Vec<ChartSummary>> {
    let root = parse(&w.read_utf8(slide)?)?;
    let rels = w.read_rels(slide)?;
    frames(&root)
        .filter_map(|(id, _, data)| Some((id, data.child(C, "chart")?.attr_ns(NS_REL, "id")?)))
        .map(|(id, rid)| {
            let r = rels
                .iter()
                .find(|r| r.id == rid && r.rel_type == REL_CHART && !r.is_external())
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
            .map(|n| n.map(|n| n.to_string()).unwrap_or_default())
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
fn family(kind: ChartKind, g: Option<ChartGrouping>, series: &str) -> String {
    let tag = match kind {
        Col | Bar => "barChart",
        Area => "areaChart",
        Pie => "pieChart",
        Doughnut => "doughnutChart",
        Line => "lineChart",
        Scatter => "scatterChart",
        Unsupported => return String::new(),
    };
    let mut out = format!("<c:{tag}>");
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
    out += series;
    if kind == Doughnut {
        out += r#"<c:holeSize val="50"/>"#
    }
    let axes = !matches!(kind, Pie | Doughnut);
    if axes {
        out += r#"<c:axId val="1"/><c:axId val="2"/>"#
    }
    out += &format!("</c:{tag}>");
    if axes {
        for id in [1, 2] {
            let axis = if id == 1 && kind != Scatter {
                "catAx"
            } else {
                "valAx"
            };
            let pos = if (id == 1) ^ (kind == Bar) { "b" } else { "l" };
            out += &format!(
                r#"<c:{axis}><c:axId val="{id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="{pos}"/><c:crossAx val="{}"/></c:{axis}>"#,
                3 - id
            );
        }
    }
    out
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
fn patch_series(xml: &str, old: &Element, series: &str, edits: &mut Vec<Change>) -> Result<()> {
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
                    if let Some(fill) = nodes(before).find(|n| n.is(NS_DML, "solidFill")) {
                        let value = nodes(item).find(|n| n.is(NS_DML, "solidFill")).unwrap();
                        edits.push((fill.range(), fresh[value.range()].into()));
                        continue;
                    }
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
            let texts: Vec<_> = nodes(n)
                .filter(|n| n.is(NS_DML, "t") && n.close < n.span.end)
                .collect();
            if texts.is_empty() {
                edits.push((n.range(), value))
            } else {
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
        if p.series.is_none() {
            for n in old.children.iter().filter(|n| n.is(C, "ser")) {
                let mut raw = xml[n.range()].to_owned();
                if (kind == Scatter) != (prev == Scatter) {
                    for (from, to) in if kind == Scatter {
                        [("cat", "xVal"), ("val", "yVal")]
                    } else {
                        [("xVal", "cat"), ("yVal", "val")]
                    } {
                        if let Some(el) = n.child(C, from) {
                            let tag = el.open(xml)[1..].split([' ', '>', '/']).next().unwrap();
                            let mut changed = xml[el.range()].replace(tag, &tag.replace(from, to));
                            if to == "xVal" {
                                if points(Some(el))?
                                    .iter()
                                    .any(|x| !x.is_empty() && x.parse::<f64>().is_err())
                                {
                                    return Err(data_error("scatter requires numeric X values"));
                                }
                                changed = changed
                                    .replace("strRef", "numRef")
                                    .replace("strCache", "numCache")
                                    .replace("strLit", "numLit");
                            }
                            raw = raw.replace(&xml[el.range()], &changed);
                        }
                    }
                }
                ser += &raw;
            }
        }
        let content = family(kind, p.grouping.or(summary.grouping), &ser);
        edits.push((old.range(), content));
        for axis in area.children.iter().filter(|n| {
            n.uri == C && matches!(n.name.as_str(), "catAx" | "dateAx" | "valAx" | "serAx")
        }) {
            edits.push((axis.range(), String::new()));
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
            patch_series(xml, old, &ser, &mut edits)?;
        }
    }
    if p.series.is_some() || kind != prev || p.grouping.is_some() {
        let mut tag = root.open(xml).to_owned();
        for (prefix, ns) in [("c", C), ("a", NS_DML)] {
            if !root.namespaces.contains_key(prefix) {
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
    if let Some(id) = shape_id {
        let info = read_charts(w, slide)?
            .into_iter()
            .find(|c| c.shape_id == id)
            .ok_or_else(|| PptxError::NotFound(id.to_string()))?;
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
        xml = format!(
            r#"<c:chartSpace xmlns:c="{C}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}">{style}<c:chart>{heading}<c:plotArea><c:layout/>{}</c:plotArea></c:chart></c:chartSpace>"#,
            family(kind, p.grouping, &ser)
        );
    }
    validate_xml10_str(&xml)?;
    parse(&xml)?;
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
