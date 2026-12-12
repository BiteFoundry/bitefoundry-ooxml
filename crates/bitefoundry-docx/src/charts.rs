//! DrawingML chart parts: what a chart shows, read from the caches its part carries.

use crate::reader::{attr, decode_ref, internal_targets, next, xml_reader};
use crate::types::{ChartSeries, ChartSummary};
use bitefoundry_opc::OpcPackage;
use quick_xml::events::Event;
use std::mem::take;

/// `chart` with the type, title, categories and series its chart `part` gives, the path of that
/// part and of the workbook its `<c:externalData>` embeds. A part that is missing gives none, and
/// one that is not well-formed gives what precedes the fault.
pub(crate) fn summary(
    package: &OpcPackage,
    part: Option<&str>,
    mut chart: ChartSummary,
) -> ChartSummary {
    let xml = part.and_then(|p| package.read_part_xml_utf8(p).ok());
    let xml = xml.unwrap_or_default();
    let mut reader = xml_reader(&xml);
    // local names of the open elements
    let mut stack: Vec<String> = Vec::new();
    let (mut kinds, mut title, mut text) = (Vec::<String>::new(), String::new(), String::new());
    // the points of the open cache, the `idx` of the open point, the open `<c:lvl>` from 1
    let (mut pts, mut idx, mut lvl) = (Vec::<String>::new(), 0usize, 0usize);
    let mut data_rel: Option<String> = None;
    while let Ok((_, event)) = next(&mut reader, "") {
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let local = e.local_name().as_ref().to_string();
                let number = |name: &str| attr(e, name).and_then(|v| v.parse::<usize>().ok());
                match local.as_str() {
                    "catAx" | "valAx" | "dateAx" | "serAx" | "layout" | "dTable" | "spPr"
                    | "extLst" => {}
                    kind if stack.last().is_some_and(|p| p == "plotArea") => {
                        let kind = kind.strip_suffix("Chart").unwrap_or(kind);
                        let bars = matches!(kind, "bar" | "bar3D");
                        kinds.push(if bars { "column" } else { kind }.to_string());
                    }
                    "barDir" if attr(e, "val").as_deref() == Some("bar") => {
                        kinds.pop();
                        kinds.push("bar".to_string());
                    }
                    "externalData" => data_rel = attr(e, "id"),
                    "ser" => chart.series.push(ChartSeries::default()),
                    "strCache" | "numCache" | "strLit" | "numLit" | "multiLvlStrCache" => {
                        (pts, lvl) = (Vec::new(), 0);
                    }
                    // a part cannot hold more points than it has bytes
                    "ptCount" => {
                        pts = vec![String::new(); number("val").unwrap_or(0).min(xml.len())];
                    }
                    "lvl" => lvl += 1,
                    "pt" => idx = number("idx").unwrap_or(usize::MAX),
                    "v" | "t" => text.clear(),
                    _ => {}
                }
                if matches!(event, Event::Start(_)) {
                    stack.push(local);
                }
            }
            Event::Text(t) => text.push_str(&t.xml10_content()),
            Event::CData(t) => text.push_str(&t.xml10_content()),
            Event::GeneralRef(r) => text.extend(decode_ref(&r, "").ok()),
            Event::End(_) => {
                let Some(local) = stack.pop() else { break };
                let up = |k: usize| stack.len().checked_sub(k).map_or("", |i| &stack[i]);
                // the chart's own title; an axis has one too
                let in_title = stack.windows(2).any(|w| w[0] == "chart" && w[1] == "title");
                let ser = chart.series.last_mut();
                match local.as_str() {
                    "t" if in_title => title.push_str(&text),
                    // of multi-level categories the first level is the innermost
                    "v" if up(1) == "pt" && lvl <= 1 => {
                        if idx < xml.len() {
                            if pts.len() <= idx {
                                pts.resize(idx + 1, String::new());
                            }
                            pts[idx] = take(&mut text);
                        }
                    }
                    "v" if (up(2), up(1)) == ("ser", "tx") => {
                        ser.into_iter().for_each(|s| s.name = Some(take(&mut text)));
                    }
                    "strCache" | "numCache" | "strLit" | "numLit" | "multiLvlStrCache" => {
                        let k = if up(1).ends_with("Ref") { 2 } else { 1 };
                        match (up(k + 1), up(k), ser) {
                            ("title", "tx", _) if in_title => title = pts.concat(),
                            ("ser", "tx", Some(s)) => s.name = Some(pts.concat()),
                            ("ser", "cat" | "xVal", _) if chart.categories.is_empty() => {
                                chart.categories = take(&mut pts);
                            }
                            ("ser", "val" | "yVal", Some(s)) => s.values = take(&mut pts),
                            _ => {}
                        }
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let mut seen = Vec::new();
    kinds.retain(|k| !seen.contains(k) && (seen.push(k.clone()), true).1);
    chart.chart_type = kinds.join("+");
    chart.title = Some(title).filter(|t| !t.is_empty());
    let embedded = |part: &str| internal_targets(package, part).ok()?.remove(&data_rel?);
    chart.embedded_xlsx_path = part.and_then(embedded);
    chart.part_path = part.map(str::to_string);
    chart
}
