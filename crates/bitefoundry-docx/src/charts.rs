//! DrawingML chart reading, cache editing and embedded workbook replacement.

use crate::edit::{invalid, replace_xml_attr, splice, Batch, CONTENT_TYPES};
use crate::headers_footers::read_staged_xml;
use crate::orphan_gc::{self, is_external, still_referenced, DetachedCandidate};
use crate::page_setup::{children, on, Kid};
use crate::reader::{
    attr, decode_ref, internal_targets, is_opaque, next, walk_story, xml_reader, Mark, Ns, Tracker,
};
use crate::types::{
    ChartDetails, ChartPlot, ChartPlotSeries, ChartSeries, ChartSeriesInput, ChartSummary,
    DocxError,
};
use crate::DocxDocument;
use bitefoundry_opc::{
    parse_relationships, rels_path_for, resolve_rel_target, xml_escape_text, OpcConfig, OpcError,
    OpcPackage,
};
use quick_xml::events::Event;
use std::mem::take;
use std::ops::Range;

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

/// Text of the `local` elements in `raw`, joined.
fn texts(raw: &str, part: &str, local: &str) -> Result<String, DocxError> {
    let (mut reader, mut inside, mut out) = (xml_reader(raw), false, String::new());
    loop {
        match next(&mut reader, part)?.1 {
            Event::Start(e) => inside = e.local_name().as_ref() == local,
            Event::End(_) => inside = false,
            Event::Text(t) if inside => out.push_str(&t.xml10_content()),
            Event::CData(t) if inside => out.push_str(&t.xml10_content()),
            Event::GeneralRef(r) if inside => out.push(decode_ref(&r, part)?),
            Event::Eof => return Ok(out),
            _ => {}
        }
    }
}

/// What a title or a series name shows: its typed runs, else the value it caches.
fn label(raw: &str, part: &str) -> Result<Option<String>, DocxError> {
    let mut text = texts(raw, part, "t")?;
    if text.is_empty() {
        text = texts(raw, part, "v")?;
    }
    Ok(Some(text).filter(|t| !t.is_empty()))
}

/// The points a data source (`c:cat`, `c:val`, ...) caches, each at its index and as many as its
/// `c:ptCount` says; the innermost level of multi-level categories.
fn cached(raw: &str, part: &str) -> Result<Vec<String>, DocxError> {
    const MAX_POINTS: usize = 1 << 20;
    let (mut raw, mut kids) = (raw, children(raw, part)?);
    // multi-level categories have it beside their levels
    let mut count = 0;
    while let Some(k) = kids.iter().find(|k| {
        let name = k.name.as_str();
        name.ends_with("Ref") || name.ends_with("Cache") || name.ends_with("Lit") || name == "lvl"
    }) {
        raw = &raw[k.range.clone()];
        kids = children(raw, part)?;
        let stated = child(&kids, "ptCount").and_then(|k| k.attr("val")?.parse().ok());
        count = stated.filter(|n| *n <= MAX_POINTS).unwrap_or(count);
    }
    let mut out = vec![String::new(); count];
    for k in kids.iter().filter(|k| k.name == "pt") {
        let index = k.attr("idx").and_then(|v| v.parse::<usize>().ok());
        let Some(index) = index.filter(|i| *i < MAX_POINTS) else {
            continue;
        };
        if out.len() <= index {
            out.resize(index + 1, String::new());
        }
        out[index] = texts(&raw[k.range.clone()], part, "v")?;
    }
    Ok(out)
}

fn numbers(values: &[String]) -> Vec<Option<f64>> {
    let number = |v: &String| v.trim().parse::<f64>().ok().filter(|n| n.is_finite());
    values.iter().map(number).collect()
}

/// Whether a `c:dLbls` shows anything.
fn shows_labels(raw: &str, part: &str) -> Result<bool, DocxError> {
    let kids = children(raw, part)?;
    let shown = |k: &Kid| {
        let kind = matches!(
            k.name.as_str(),
            "showVal" | "showCatName" | "showSerName" | "showPercent" | "showBubbleSize"
        );
        kind && on(k.attr("val"))
    };
    Ok(kids.iter().any(shown))
}

fn plot_series(raw: &str, part: &str, labels: bool) -> Result<ChartPlotSeries, DocxError> {
    let mut out = ChartPlotSeries {
        data_labels: labels,
        ..ChartPlotSeries::default()
    };
    for k in children(raw, part)? {
        let source = &raw[k.range.clone()];
        match k.name.as_str() {
            "tx" => out.name = label(source, part)?,
            "cat" => out.categories = cached(source, part)?,
            "xVal" => {
                out.categories = cached(source, part)?;
                out.x_values = numbers(&out.categories);
            }
            "val" | "yVal" => out.values = numbers(&cached(source, part)?),
            "dLbls" => out.data_labels = shows_labels(source, part)?,
            _ => {}
        }
    }
    Ok(out)
}

/// Fills `out` from the `plotArea` of a `c:chart`.
fn read_plots(raw: &str, part: &str, out: &mut ChartDetails) -> Result<(), DocxError> {
    let kids = children(raw, part)?;
    // the axes of the first plot: categories (or X), then values
    let mut axes: Option<Vec<String>> = None;
    for k in kids.iter().filter(|k| k.name.ends_with("Chart")) {
        let source = &raw[k.range.clone()];
        let inner = children(source, part)?;
        let val = |name: &str| child(&inner, name).and_then(|k| k.attr("val"));
        let kind = match k.name.trim_end_matches("Chart") {
            "bar" if val("barDir") == Some("bar") => "bar",
            "bar" => "column",
            other => other,
        };
        let labels = child(&inner, "dLbls").map(|k| shows_labels(&source[k.range.clone()], part));
        let labels = labels.transpose()?.unwrap_or(false);
        let series = inner.iter().filter(|k| k.name == "ser");
        out.plots.push(ChartPlot {
            kind: kind.to_string(),
            grouping: val("grouping").map(str::to_string),
            series: series
                .map(|k| plot_series(&source[k.range.clone()], part, labels))
                .collect::<Result<_, _>>()?,
        });
        axes.get_or_insert_with(|| {
            let ids = inner.iter().filter(|k| k.name == "axId");
            ids.filter_map(|k| Some(k.attr("val")?.to_string()))
                .collect()
        });
    }
    for k in kids.iter().filter(|k| k.name.ends_with("Ax")) {
        let source = &raw[k.range.clone()];
        let inner = children(source, part)?;
        let id = child(&inner, "axId").and_then(|k| k.attr("val"));
        let at = axes.iter().flatten().position(|a| Some(a.as_str()) == id);
        let title = child(&inner, "title").map(|k| label(&source[k.range.clone()], part));
        let title = title.transpose()?.flatten();
        match at {
            Some(0) => out.x_axis_title = title,
            Some(1) => out.y_axis_title = title,
            _ => {}
        }
    }
    Ok(())
}

fn read_details(xml: &str, part: &str, out: &mut ChartDetails) -> Result<(), DocxError> {
    let root = children(xml, part)?;
    // only a ChartEx part keeps its data beside the chart
    out.is_chart_ex |= child(&root, "chartData").is_some();
    let Some(chart) = child(&root, "chart") else {
        return Ok(());
    };
    let raw = &xml[chart.range.clone()];
    for k in children(raw, part)? {
        let source = &raw[k.range.clone()];
        match k.name.as_str() {
            "title" => out.title = label(source, part)?,
            "legend" => {
                let inner = children(source, part)?;
                let pos = child(&inner, "legendPos").and_then(|p| p.attr("val"));
                out.legend = Some(pos.or(k.attr("pos")).unwrap_or("r").to_string());
            }
            "plotArea" if out.is_chart_ex => {
                let inner = children(source, part)?;
                let Some(region) = child(&inner, "plotAreaRegion") else {
                    continue;
                };
                let region = &source[region.range.clone()];
                for s in children(region, part)?
                    .iter()
                    .filter(|k| k.name == "series")
                {
                    let one = &region[s.range.clone()];
                    let name = children(one, part)?.into_iter().find(|k| k.name == "tx");
                    let name = name.map(|k| label(&one[k.range], part)).transpose()?;
                    out.plots.push(ChartPlot {
                        kind: s.attr("layoutId").unwrap_or_default().to_string(),
                        grouping: None,
                        series: vec![ChartPlotSeries {
                            name: name.flatten(),
                            ..ChartPlotSeries::default()
                        }],
                    });
                }
            }
            "plotArea" => read_plots(source, part, out)?,
            _ => {}
        }
    }
    Ok(())
}

/// Every chart of the main part in document order, ChartEx ones in `<mc:AlternateContent>`
/// included. A chart part that is missing or not well-formed gives what precedes the fault.
pub(crate) fn details(doc: &DocxDocument) -> Result<Vec<ChartDetails>, DocxError> {
    let (package, main) = (&doc.package, doc.main_part.as_str());
    let walk = walk_story(package, main, "body", "/body", &doc.parsed_styles)?;
    let mut alternates = walk.chart_ex.into_iter().peekable();
    let mut out = Vec::new();
    for i in 0..=doc.charts.len() {
        while let Some(a) = alternates.next_if(|a| a.after == i) {
            let side = |v: u64| i64::try_from(v).ok();
            out.push(ChartDetails {
                para_path: a.para_path,
                part_path: a.part,
                width_emu: a.extent.and_then(|e| side(e.0)),
                height_emu: a.extent.and_then(|e| side(e.1)),
                is_chart_ex: true,
                is_fallback_only: true,
                ..ChartDetails::default()
            });
        }
        out.extend(doc.charts.get(i).map(|c| ChartDetails {
            target: Some(c.target.clone()),
            para_path: c.para_path.clone(),
            part_path: c.part_path.clone(),
            width_emu: c.width_emu,
            height_emu: c.height_emu,
            ..ChartDetails::default()
        }));
    }
    for chart in &mut out {
        let Some(part) = chart.part_path.clone() else {
            continue;
        };
        if let Ok(xml) = package.read_part_xml_utf8(&part) {
            let _ = read_details(xml.trim_start_matches('\u{feff}'), &part, chart);
        }
    }
    Ok(out)
}

pub(crate) struct ChartDrawing {
    pub(crate) target: String,
    span: Range<usize>,
    tag: Range<usize>,
    pub(crate) id: String,
}

fn first_chart(
    xml: &str,
    part: &str,
    content: Range<u64>,
) -> Result<Option<(String, Range<usize>)>, DocxError> {
    let base = content.start as usize;
    let mut reader = xml_reader(&xml[base..content.end as usize]);
    loop {
        let start = base + reader.buffer_position() as usize;
        match next(&mut reader, part)?.1 {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "chart" => {
                if let Some(id) = attr(&e, "id") {
                    return Ok(Some((id, start..base + reader.buffer_position() as usize)));
                }
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// Use the reader's paragraph paths and count only visible drawings with a chart.
pub(crate) fn find_chart_drawings(xml: &str, part: &str) -> Result<Vec<ChartDrawing>, DocxError> {
    let mut reader = xml_reader(xml);
    let mut tracker = Tracker::default();
    let mut charts = Vec::new();
    let (mut para, mut number) = (None, 0);
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let local = local.as_ref();
                if let Mark::Para(path) = tracker.open(ns, local) {
                    (para, number) = (Some(path), 0);
                }
                if matches!(event, Event::Start(_)) {
                    // A deleted paragraph mark hides only its own <w:del/> element.
                    let hidden = ns == Ns::W && matches!(local, "del" | "moveFrom");
                    let Some(path) = para.as_ref().filter(|_| hidden || is_opaque(ns, local))
                    else {
                        continue;
                    };
                    let content = reader
                        .read_to_end(e.name())
                        .map_err(|err| crate::reader::xml_err(part, err))?;
                    if (ns, local) == (Ns::W, "drawing") {
                        if let Some((id, tag)) = first_chart(xml, part, content)? {
                            number += 1;
                            charts.push(ChartDrawing {
                                target: format!("{path}/chart[{number}]"),
                                span: start..reader.buffer_position() as usize,
                                tag,
                                id,
                            });
                        }
                    }
                }
            }
            Event::End(_) => {}
            Event::Eof => return Ok(charts),
            _ => continue,
        }
        if matches!(tracker.close(), Mark::ParaEnd) {
            para = None;
        }
    }
}

fn drawing(xml: &str, part: &str, target: &str) -> Result<ChartDrawing, DocxError> {
    find_chart_drawings(xml, part)?
        .into_iter()
        .find(|d| d.target == target)
        .ok_or_else(|| DocxError::TargetNotFound(target.to_string()))
}

pub(crate) fn apply_delete_chart(
    batch: &mut Batch<'_>,
    xml: &str,
    target: &str,
) -> Result<String, DocxError> {
    let span = drawing(xml, batch.main, target)?.span;
    orphan_gc::record_span(batch, xml, &span)?;
    Ok(splice(xml, vec![(span, String::new())]))
}

pub(crate) fn fresh_part(batch: &Batch<'_>, base: &str, ext: &str) -> String {
    let names = orphan_gc::staged_names(batch);
    (1..)
        .map(|i| format!("word/{base}{i}.{ext}"))
        .find(|p| {
            let rels = rels_path_for(p);
            !names
                .iter()
                .any(|n| n.eq_ignore_ascii_case(p) || n.eq_ignore_ascii_case(&rels))
        })
        .unwrap()
}

/// Cloning within word/charts leaves the relationships byte-for-byte intact. A chart
/// stored elsewhere needs its relative targets resolved against the original location.
fn copy_chart_rels(batch: &mut Batch<'_>, old: &str, new: &str) -> Result<(), DocxError> {
    let path = rels_path_for(old);
    if !batch.has_part_pending(&path) {
        return Ok(());
    }
    let mut rels = read_staged_xml(batch, &path)?;
    if old.rsplit_once('/').map(|(dir, _)| dir) != Some("word/charts") {
        let parsed = parse_relationships(&path, rels.xml.as_bytes())?;
        let kids = children(&rels.xml, &path)?;
        let mut edits = Vec::new();
        for (kid, rel) in kids.iter().filter(|k| k.name == "Relationship").zip(parsed) {
            if !is_external(&rel) && !rel.target.starts_with('/') {
                let target = format!("/{}", resolve_rel_target(old, &rel.target)?);
                let updated = replace_xml_attr(
                    &rels.xml[kid.range.clone()],
                    "Target",
                    &quick_xml::escape::escape(&target),
                );
                edits.push((kid.range.clone(), updated));
            }
        }
        rels.xml = splice(&rels.xml, edits);
    }
    rels.part = rels_path_for(new);
    rels.save(batch);
    Ok(())
}

pub(crate) fn apply_update_chart(
    batch: &mut Batch<'_>,
    xml: &str,
    target: &str,
    title: Option<&str>,
    categories: Option<&[String]>,
    series: Option<&[ChartSeriesInput]>,
    workbook: Option<&[u8]>,
) -> Result<String, DocxError> {
    let ChartDrawing { tag, id, .. } = drawing(xml, batch.main, target)?;
    let rels = batch.main_rels()?;
    let Some(rel) = rels
        .iter()
        .find(|r| r.id == id && r.rel_type.ends_with("/chart"))
    else {
        return invalid(format!("{target} has no internal chart relationship {id}"));
    };
    let path = resolve_rel_target(batch.main, &rel.target)?;
    if !batch.has_part_pending(&path) {
        return invalid(format!("missing chart part {path}"));
    }
    let mut chart = read_staged_xml(batch, &path)?;
    // Include other uses in deleted content and AlternateContent branches too.
    let shared = orphan_gc::mentions(xml, batch.main, &id, Some(tag.start))?
        || still_referenced(batch, &path, Some((&rels_path_for(batch.main), &id)));
    let main = if shared {
        chart.part = fresh_part(batch, "charts/chart", "xml");
        copy_chart_rels(batch, &path, &chart.part)?;
        let name = format!("/{}", chart.part);
        batch.ensure_override(
            &name,
            "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
        )?;
        let new_id = batch.add_main_rel(&rel.rel_type, &name, false)?;
        batch.detached.push(DetachedCandidate {
            source_part: batch.main.into(),
            rel_id: id,
        });
        splice(
            xml,
            vec![(tag.clone(), replace_xml_attr(&xml[tag], "id", &new_id))],
        )
    } else {
        xml.to_string()
    };
    let kids = children(&chart.xml, &chart.part)?;
    if let Some(bytes) = workbook {
        let external = kids.iter().find(|k| k.name == "externalData");
        let Some(id) = external.and_then(|k| k.attr("id")) else {
            return invalid(format!("{} has no embedded workbook", chart.part));
        };
        replace_workbook(batch, &chart.part, id, bytes)?;
    }
    let Some(root) = kids.iter().find(|k| k.name == "chart") else {
        return invalid(format!("{} has no chart", chart.part));
    };
    let text = patch_chart(
        &chart.xml[root.range.clone()],
        &chart.part,
        title,
        categories,
        series,
    )?;
    chart.xml.replace_range(root.range.clone(), &text);
    chart.save(batch);
    Ok(main)
}

/// Checks embedded workbook `bytes` under the limits of the document that embeds them.
fn validate_xlsx(bytes: &[u8], cfg: OpcConfig) -> Result<(), DocxError> {
    if bytes.len() as u64 > cfg.max_compressed_bytes {
        let limit = cfg.max_compressed_bytes;
        return Err(OpcError::CompressedBudgetExceeded { path: None, limit }.into());
    }
    let package = OpcPackage::from_bytes(bytes.to_vec(), cfg)?;
    let root = "_rels/.rels";
    let rels = parse_relationships(root, &package.read_part(root)?)?;
    let Some(rel) = rels
        .iter()
        .find(|r| !is_external(r) && r.rel_type.ends_with("/officeDocument"))
    else {
        return invalid("no internal officeDocument".into());
    };
    let part = resolve_rel_target("", &rel.target)?;
    let types = package.read_part_xml_utf8(CONTENT_TYPES)?;
    let mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
    let name = format!("/{part}");
    let entries = children(&types, CONTENT_TYPES)?;
    let entry = entries
        .iter()
        .find(|k| k.name == "Override" && k.attr("PartName") == Some(&name))
        .or_else(|| {
            entries
                .iter()
                .find(|k| k.name == "Default" && k.attr("Extension") == Some("xml"))
        });
    if entry.and_then(|k| k.attr("ContentType")) != Some(mime) {
        return invalid(format!("{part} has no XLSX workbook content type"));
    }
    let workbook = package.read_part_xml_utf8(&part)?;
    let mut reader = xml_reader(&workbook);
    loop {
        match next(&mut reader, &part)?.1 {
            Event::Start(e) | Event::Empty(e) => {
                if e.local_name().as_ref() == "workbook" {
                    return Ok(());
                }
                break;
            }
            Event::Eof => break,
            _ => {}
        }
    }
    invalid(format!("{part} has no workbook root"))
}

fn replace_workbook(
    batch: &mut Batch<'_>,
    chart: &str,
    id: &str,
    bytes: &[u8],
) -> Result<(), DocxError> {
    validate_xlsx(bytes, batch.package.config())
        .map_err(|err| DocxError::InvalidEdit(format!("invalid embedded XLSX: {err}")))?;
    let path = rels_path_for(chart);
    if !batch.has_part_pending(&path) {
        return invalid(format!("missing {path}"));
    }
    let mut rels = read_staged_xml(batch, &path)?;
    let parsed = parse_relationships(&path, rels.xml.as_bytes())?;
    let target = parsed
        .iter()
        .find(|r| r.id == id && !is_external(r) && r.rel_type.ends_with("/package"))
        .and_then(|r| resolve_rel_target(chart, &r.target).ok());
    let Some(mut book) = target.filter(|p| batch.has_part_pending(p)) else {
        return invalid(format!("{chart} has no internal workbook for {id}"));
    };
    if still_referenced(batch, &book, Some((&path, id))) {
        book = fresh_part(batch, "embeddings/Microsoft_Excel_Worksheet", "xlsx");
        let entries = children(&rels.xml, &path)?;
        let Some(entry) = entries
            .iter()
            .find(|k| k.name == "Relationship" && k.attr("Id") == Some(id))
        else {
            return invalid(format!("missing relationship {id} in {path}"));
        };
        let tag = replace_xml_attr(
            &rels.xml[entry.range.clone()],
            "Target",
            &format!("/{book}"),
        );
        rels.xml.replace_range(entry.range.clone(), &tag);
        rels.save(batch);
        batch.ensure_default_ct(
            "xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            Some(&book),
        )?;
    }
    batch.stage_part(book, bytes.to_vec());
    Ok(())
}

fn child<'a>(kids: &'a [Kid], name: &str) -> Option<&'a Kid> {
    kids.iter().find(|k| k.name == name)
}

/// The snippets below always start with an element (no XML declaration or BOM).
fn tag_name(raw: &str) -> &str {
    raw[1..]
        .split([' ', '\t', '\n', '\r', '/', '>'])
        .next()
        .unwrap_or_default()
}

fn prefix(raw: &str) -> &str {
    let name = tag_name(raw);
    name.rfind(':').map_or("", |at| &name[..=at])
}

/// Insert first, or replace the text of a leaf. Keep attributes even on empty elements.
fn put_content(raw: &str, part: &str, text: &str, leaf: bool) -> Result<String, DocxError> {
    if let Some(open) = raw.strip_suffix("/>") {
        return Ok(format!("{open}>{text}</{}>", tag_name(raw)));
    }
    let mut reader = xml_reader(raw);
    next(&mut reader, part)?;
    let start = reader.buffer_position() as usize;
    let end = if leaf {
        raw.rfind("</").unwrap_or(start)
    } else {
        start
    };
    Ok(splice(raw, vec![(start..end, text.into())]))
}

pub(crate) fn points(p: &str, values: &[String]) -> String {
    let mut out = format!(r#"<{p}ptCount val="{}"/>"#, values.len());
    for (i, value) in values.iter().enumerate().filter(|(_, v)| !v.is_empty()) {
        out.push_str(&format!(
            r#"<{p}pt idx="{i}"><{p}v>{}</{p}v></{p}pt>"#,
            xml_escape_text(value)
        ));
    }
    out
}

/// Rewrite only the points of a literal or cache, keeping formatCode, extensions and siblings.
fn patch_points(raw: &str, part: &str, values: &[String]) -> Result<String, DocxError> {
    let kids = children(raw, part)?;
    let mut text = points(prefix(raw), values);
    let mut edits = Vec::new();
    for kid in &kids {
        if matches!(kid.name.as_str(), "ptCount" | "pt") {
            edits.push((kid.range.clone(), take(&mut text)));
        }
    }
    if edits.is_empty() {
        if let Some(format) = child(&kids, "formatCode") {
            let at = format.range.end;
            edits.push((at..at, text));
        } else {
            return put_content(raw, part, &text, false);
        }
    }
    Ok(splice(raw, edits))
}

/// CT_AxDataSource, CT_NumDataSource or the strRef branch of a text source.
fn patch_data(raw: &str, part: &str, values: &[String]) -> Result<String, DocxError> {
    let kids = children(raw, part)?;
    let Some(data) = kids.iter().find(|k| {
        matches!(
            k.name.as_str(),
            "strRef" | "numRef" | "numLit" | "strLit" | "multiLvlStrRef" | "multiLvlStrCache"
        )
    }) else {
        return invalid(format!("missing chart data source in {}", tag_name(raw)));
    };
    let source = &raw[data.range.clone()];
    let updated = match data.name.as_str() {
        "strLit" | "numLit" => patch_points(source, part, values)?,
        "strRef" | "numRef" => {
            let cache = if data.name == "strRef" {
                "strCache"
            } else {
                "numCache"
            };
            let fields = children(source, part)?;
            if let Some(k) = child(&fields, cache) {
                let replacement = patch_points(&source[k.range.clone()], part, values)?;
                splice(source, vec![(k.range.clone(), replacement)])
            } else {
                let p = prefix(source);
                let text = format!("<{p}{cache}>{}</{p}{cache}>", points(p, values));
                if let Some(f) = child(&fields, "f") {
                    let at = f.range.end;
                    splice(source, vec![(at..at, text)])
                } else {
                    put_content(source, part, &text, false)?
                }
            }
        }
        _ => return invalid("cannot replace multi-level chart categories".into()),
    };
    Ok(splice(raw, vec![(data.range.clone(), updated)]))
}

const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

pub(crate) fn rich_text(p: &str, text: &str) -> String {
    format!(
        r#"<{p}rich xmlns:a="{DRAWING_NS}"><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></{p}rich>"#
    )
}

/// Keep title run formatting. Only the first text run gets the new title.
fn patch_rich(raw: &str, part: &str, mut text: &str) -> Result<String, DocxError> {
    let mut edits = Vec::new();
    let kids = children(raw, part)?;
    for para in kids.iter().filter(|k| k.name == "p") {
        let px = &raw[para.range.clone()];
        for run in children(px, part)?
            .iter()
            .filter(|k| matches!(k.name.as_str(), "r" | "fld"))
        {
            let rx = &px[run.range.clone()];
            if let Some(t) = child(&children(rx, part)?, "t") {
                let base = para.range.start + run.range.start;
                let updated = put_content(&rx[t.range.clone()], part, text, true)?;
                edits.push((base + t.range.start..base + t.range.end, updated));
                text = "";
            }
        }
    }
    if edits.is_empty() {
        if let Some(para) = child(&kids, "p") {
            let px = &raw[para.range.clone()];
            let run = format!(r#"<a:r xmlns:a="{DRAWING_NS}"><a:t>{text}</a:t></a:r>"#);
            let new = if let Some(props) = child(&children(px, part)?, "pPr") {
                let at = props.range.end;
                splice(px, vec![(at..at, run)])
            } else {
                put_content(px, part, &run, false)?
            };
            edits.push((para.range.clone(), new));
        } else {
            return Ok(rich_text(prefix(raw), text));
        }
    }
    Ok(splice(raw, edits))
}

/// A title takes rich text or a reference. A series name takes a value or a reference.
fn patch_text(raw: &str, part: &str, value: &str, title: bool) -> Result<String, DocxError> {
    let kids = children(raw, part)?;
    let text = xml_escape_text(value);
    let p = prefix(raw);
    let literal = || {
        if title {
            rich_text(p, &text)
        } else {
            format!("<{p}v>{text}</{p}v>")
        }
    };
    let Some(tx) = child(&kids, "tx") else {
        let tx = format!("<{p}tx>{}</{p}tx>", literal());
        if !title {
            if let Some(k) = child(&kids, "order").or_else(|| child(&kids, "idx")) {
                let at = k.range.end;
                return Ok(splice(raw, vec![(at..at, tx)]));
            }
        }
        return put_content(raw, part, &tx, false);
    };
    let source = &raw[tx.range.clone()];
    let fields = children(source, part)?;
    let updated = if child(&fields, "strRef").is_some() {
        patch_data(source, part, &[value.to_string()])?
    } else if let Some(k) = child(&fields, if title { "rich" } else { "v" }) {
        let old = &source[k.range.clone()];
        let new = if title {
            patch_rich(old, part, &text)?
        } else {
            put_content(old, part, &text, true)?
        };
        splice(source, vec![(k.range.clone(), new)])
    } else {
        put_content(source, part, &literal(), false)?
    };
    Ok(splice(raw, vec![(tx.range.clone(), updated)]))
}

fn patch_title(raw: &str, part: &str, title: &str) -> Result<String, DocxError> {
    let kids = children(raw, part)?;
    let p = prefix(raw);
    let mut edits = Vec::new();
    let mut insert = String::new();
    if let Some(auto) = child(&kids, "autoTitleDeleted") {
        let mut reader = xml_reader(&raw[auto.range.clone()]);
        next(&mut reader, part)?;
        let start = auto.range.start;
        let tag = start..start + reader.buffer_position() as usize;
        edits.push((tag.clone(), replace_xml_attr(&raw[tag], "val", "0")));
    } else {
        insert = format!(r#"<{p}autoTitleDeleted val="0"/>"#);
    }
    let new = if let Some(k) = child(&kids, "title") {
        let updated = patch_text(&raw[k.range.clone()], part, title, true)?;
        edits.push((k.range.clone(), String::new()));
        updated
    } else {
        let rich = rich_text(p, &xml_escape_text(title));
        format!("<{p}title><{p}tx>{rich}</{p}tx></{p}title>")
    };
    put_content(&splice(raw, edits), part, &(new + &insert), false)
}

fn patch_series(
    raw: &str,
    part: &str,
    scatter: bool,
    categories: Option<&[String]>,
    input: Option<&ChartSeriesInput>,
) -> Result<String, DocxError> {
    let kids = children(raw, part)?;
    let (cat, val) = if scatter {
        ("xVal", "yVal")
    } else {
        ("cat", "val")
    };
    let mut edits = Vec::new();
    let mut missing = String::new();
    for (name, data) in [(cat, categories), (val, input.map(|s| s.values.as_slice()))] {
        let Some(data) = data else { continue };
        if let Some(k) = child(&kids, name) {
            let new = patch_data(&raw[k.range.clone()], part, data)?;
            edits.push((k.range.clone(), take(&mut missing) + &new));
        } else {
            let p = prefix(raw);
            let lit = if name == "cat" { "strLit" } else { "numLit" };
            missing.push_str(&format!(
                "<{p}{name}><{p}{lit}>{}</{p}{lit}></{p}{name}>",
                points(p, data)
            ));
        }
    }
    if !missing.is_empty() {
        let tail = kids.iter().find(|k| {
            matches!(
                k.name.as_str(),
                "bubbleSize" | "bubble3D" | "shape" | "smooth" | "extLst"
            )
        });
        if let Some(at) = tail.map(|k| k.range.start).or_else(|| raw.rfind("</")) {
            edits.push((at..at, missing));
        } else {
            edits.push((0..raw.len(), put_content(raw, part, &missing, false)?));
        }
    }
    let result = splice(raw, edits);
    match input.and_then(|s| s.name.as_deref()) {
        Some(name) => patch_text(&result, part, name, false),
        None => Ok(result),
    }
}

fn patch_chart(
    raw: &str,
    part: &str,
    title: Option<&str>,
    categories: Option<&[String]>,
    series: Option<&[ChartSeriesInput]>,
) -> Result<String, DocxError> {
    let mut edits = Vec::new();
    if categories.is_some() || series.is_some() {
        let mut existing = Vec::new();
        if let Some(area) = child(&children(raw, part)?, "plotArea") {
            let plots = &raw[area.range.clone()];
            for plot in children(plots, part)?
                .iter()
                .filter(|k| k.name.ends_with("Chart"))
            {
                let scatter = matches!(plot.name.as_str(), "scatterChart" | "bubbleChart");
                let base = area.range.start + plot.range.start;
                for ser in children(&plots[plot.range.clone()], part)?
                    .iter()
                    .filter(|k| k.name == "ser")
                {
                    existing.push((base + ser.range.start..base + ser.range.end, scatter));
                }
            }
        }
        if series.is_some_and(|s| s.len() != existing.len()) {
            return invalid(format!("expected {} chart series", existing.len()));
        }
        for (i, (range, scatter)) in existing.into_iter().enumerate() {
            let updated = patch_series(
                &raw[range.clone()],
                part,
                scatter,
                categories,
                series.map(|s| &s[i]),
            )?;
            edits.push((range, updated));
        }
    }
    let result = splice(raw, edits);
    match title {
        Some(value) => patch_title(&result, part, value),
        None => Ok(result),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_workbook_over_the_document_budget_is_refused_before_it_is_read() {
        let cfg = OpcConfig {
            max_compressed_bytes: 8,
            ..OpcConfig::default()
        };
        let over = |r: Result<(), DocxError>| {
            let budget = |e: &OpcError| {
                matches!(
                    e,
                    OpcError::CompressedBudgetExceeded {
                        path: None,
                        limit: 8
                    }
                )
            };
            matches!(r, Err(DocxError::Opc(e)) if budget(&e))
        };
        assert!(over(validate_xlsx(&[0; 9], cfg)));
        assert!(!over(validate_xlsx(&[0; 8], cfg)));
    }
}
