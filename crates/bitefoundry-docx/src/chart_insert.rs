//! Adding a 2D chart: its chart part and the workbook behind it are written from the same
//! columns, so Word's Edit Data opens exactly what the chart shows.

use crate::charts::{find_chart_drawings, fresh_part, points, rich_text};
use crate::edit::{check_chars, invalid, splice, Batch, DML, DRAWING_MAIN, REL, WP};
use crate::fields::esc_attr;
use crate::types::{ChartKind, DocxError, InsertChartSeries, InsertChartSpec};
use bitefoundry_opc::xml_escape_text;
use bitefoundry_xlsx::{CellCoord, EditValue, XlsxEdit, XlsxWorkbook};

const DEFAULT_EXTENT: (u64, u64) = (5_486_400, 3_200_400);
/// Largest `ST_PositiveCoordinate`.
const MAX_EMU: u64 = 27_273_042_316_900;

/// The number `text` gives; `None` for a gap.
fn number(text: &str) -> Result<Option<f64>, DocxError> {
    let text = text.trim();
    if text.is_empty() {
        return Ok(None);
    }
    match text.parse::<f64>() {
        Ok(n) if n.is_finite() => Ok(Some(n)),
        _ => invalid(format!("chart value {text:?} is not a number")),
    }
}

pub(crate) fn validate(spec: &InsertChartSpec) -> Result<(), DocxError> {
    let titles = [&spec.title, &spec.x_axis_title, &spec.y_axis_title];
    titles
        .into_iter()
        .flatten()
        .try_for_each(|t| check_chars(t))?;
    if spec.series.is_empty() {
        return invalid("a chart needs at least one series".into());
    }
    if spec.kind == ChartKind::Pie && titles[1..].iter().any(|t| t.is_some()) {
        return invalid("a pie chart has no axes to title".into());
    }
    if [spec.width_emu, spec.height_emu]
        .into_iter()
        .flatten()
        .any(|v| !(1..=MAX_EMU).contains(&v))
    {
        return invalid(format!("a chart side is 1 to {MAX_EMU} EMU"));
    }
    for s in &spec.series {
        let name = &s.name;
        check_chars(name)?;
        s.categories.iter().try_for_each(|c| check_chars(c))?;
        let (labels, unused, hint) = match spec.kind {
            ChartKind::Scatter => (s.x_values.len(), &s.categories, "x_values, not categories"),
            _ => (s.categories.len(), &s.x_values, "categories, not x_values"),
        };
        if !unused.is_empty() {
            let kind = spec.kind.as_str();
            return invalid(format!("series {name:?}: a {kind} chart takes {hint}"));
        }
        if s.values.is_empty() || (labels > 0 && labels != s.values.len()) {
            return invalid(format!(
                "series {name:?}: {} values for {labels} categories or X values",
                s.values.len()
            ));
        }
        s.values
            .iter()
            .chain(&s.x_values)
            .try_for_each(|v| number(v).map(|_| ()))?;
    }
    Ok(())
}

/// Workbook cells and the chart references to them, filled column by column.
struct Sheet {
    sheet_id: u32,
    col: u32,
    edits: Vec<XlsxEdit>,
}

impl Sheet {
    fn set(&mut self, row: u32, value: EditValue) {
        let (sheet_id, col) = (self.sheet_id, self.col);
        let coord = CellCoord { row, col };
        self.edits.push(XlsxEdit::Set {
            sheet_id,
            coord,
            value,
        });
    }

    fn reference(&self, from: u32, to: u32) -> String {
        let a1 = CellCoord {
            row: 1,
            col: self.col,
        };
        let a1 = a1.to_a1();
        let col = a1.trim_end_matches('1');
        match from == to {
            true => format!("Sheet1!${col}${from}"),
            false => format!("Sheet1!${col}${from}:${col}${to}"),
        }
    }

    /// The current column from row `from` down as a `strRef`. Text is stored as text, whatever
    /// it looks like: `=SUM(A1)` never becomes a formula.
    fn text(&mut self, from: u32, values: &[String]) -> String {
        for (row, v) in (from..).zip(values).filter(|(_, v)| !v.is_empty()) {
            self.set(row, EditValue::Text(v.clone()));
        }
        let f = self.reference(from, from + values.len() as u32 - 1);
        let points = points("c:", values);
        format!("<c:strRef><c:f>{f}</c:f><c:strCache>{points}</c:strCache></c:strRef>")
    }

    /// The current column from row 2 down as a `numRef`.
    fn numbers(&mut self, values: &[String]) -> Result<String, DocxError> {
        let mut cache = Vec::with_capacity(values.len());
        for (row, v) in (2..).zip(values) {
            let n = number(v)?;
            cache.push(n.map_or(String::new(), |n| n.to_string()));
            if let Some(n) = n {
                self.set(row, EditValue::Number(n));
            }
        }
        let f = self.reference(2, values.len() as u32 + 1);
        let points = points("c:", &cache);
        Ok(format!(
            "<c:numRef><c:f>{f}</c:f><c:numCache><c:formatCode>General</c:formatCode>{points}</c:numCache></c:numRef>"
        ))
    }
}

/// The `<c:ser>` elements of `spec` and the workbook they refer to: each series is a column with
/// its name on top, after the column of its categories or X values, which series that have the
/// same ones share.
fn series_and_workbook(spec: &InsertChartSpec) -> Result<(String, Vec<u8>), DocxError> {
    let failed = |e| DocxError::InvalidEdit(format!("the chart's workbook: {e}"));
    let book = XlsxWorkbook::create_blank().map_err(failed)?;
    let mut sheet = Sheet {
        sheet_id: book.info().sheets[0].sheet_id,
        col: 1,
        edits: Vec::new(),
    };
    let scatter = spec.kind == ChartKind::Scatter;
    let labels = |s: &InsertChartSeries| match scatter {
        true => s.x_values.clone(),
        false => s.categories.clone(),
    };
    let (mut out, mut held, mut label_ref) = (String::new(), None, String::new());
    for (i, s) in spec.series.iter().enumerate() {
        let own = labels(s);
        if held.as_ref() != Some(&own) {
            label_ref = match (own.is_empty(), scatter) {
                (true, _) => String::new(),
                (_, true) => format!("<c:xVal>{}</c:xVal>", sheet.numbers(&own)?),
                (_, false) => format!("<c:cat>{}</c:cat>", sheet.text(2, &own)),
            };
            sheet.col += 1;
            held = Some(own);
        }
        let name = sheet.text(1, std::slice::from_ref(&s.name));
        let values = sheet.numbers(&s.values)?;
        sheet.col += 1;
        // markers only: a scatter chart does not connect its points
        let (look, val, smooth) = match spec.kind {
            ChartKind::Scatter => (
                r#"<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>"#,
                "yVal",
                r#"<c:smooth val="0"/>"#,
            ),
            ChartKind::Line => ("", "val", r#"<c:smooth val="0"/>"#),
            ChartKind::Bar | ChartKind::Col => ("<c:invertIfNegative val=\"0\"/>", "val", ""),
            ChartKind::Area | ChartKind::Pie => ("", "val", ""),
        };
        out.push_str(&format!(
            r#"<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx>{name}</c:tx>{look}{label_ref}<c:{val}>{values}</c:{val}>{smooth}</c:ser>"#
        ));
    }
    let (bytes, _) = book
        .apply_edits_bytes(&sheet.edits, Default::default())
        .map_err(failed)?;
    Ok((out, bytes))
}

fn title_xml(title: Option<&str>) -> String {
    title.map_or(String::new(), |t| {
        let rich = rich_text("c:", &xml_escape_text(t));
        format!(r#"<c:title><c:tx>{rich}</c:tx><c:overlay val="0"/></c:title>"#)
    })
}

fn axes_xml(spec: &InsertChartSpec) -> String {
    let (x_pos, y_pos) = match spec.kind {
        ChartKind::Bar => ("l", "b"),
        _ => ("b", "l"),
    };
    let between = match spec.kind {
        ChartKind::Area | ChartKind::Scatter => "midCat",
        _ => "between",
    };
    let axis = |name: &str, (id, cross): (u8, u8), pos: &str, title: Option<&str>, tail: &str| {
        let grid = if id == 2 { "<c:majorGridlines/>" } else { "" };
        let title = title_xml(title);
        format!(
            r#"<c:{name}><c:axId val="{id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="{pos}"/>{grid}{title}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="{cross}"/><c:crosses val="autoZero"/>{tail}</c:{name}>"#
        )
    };
    let cross = format!(r#"<c:crossBetween val="{between}"/>"#);
    let (x, x_tail) = match spec.kind {
        ChartKind::Scatter => ("valAx", cross.as_str()),
        _ => (
            "catAx",
            r#"<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>"#,
        ),
    };
    axis(x, (1, 2), x_pos, spec.x_axis_title.as_deref(), x_tail)
        + &axis("valAx", (2, 1), y_pos, spec.y_axis_title.as_deref(), &cross)
}

fn chart_xml(spec: &InsertChartSpec, series: &str, book_rel: &str) -> String {
    const IDS: &str = r#"<c:axId val="1"/><c:axId val="2"/>"#;
    let labels = match spec.show_data_labels {
        true => {
            r#"<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>"#
        }
        false => "",
    };
    let (name, head, tail) = match spec.kind {
        ChartKind::Bar | ChartKind::Col => (
            "barChart",
            format!(
                r#"<c:barDir val="{}"/><c:grouping val="clustered"/><c:varyColors val="0"/>"#,
                if spec.kind == ChartKind::Bar {
                    "bar"
                } else {
                    "col"
                }
            ),
            format!(r#"<c:gapWidth val="150"/>{IDS}"#),
        ),
        ChartKind::Line | ChartKind::Area => {
            let line = spec.kind == ChartKind::Line;
            let marker = if line { r#"<c:marker val="1"/>"# } else { "" };
            (
                if line { "lineChart" } else { "areaChart" },
                r#"<c:grouping val="standard"/><c:varyColors val="0"/>"#.into(),
                format!("{marker}{IDS}"),
            )
        }
        ChartKind::Pie => (
            "pieChart",
            r#"<c:varyColors val="1"/>"#.into(),
            r#"<c:firstSliceAng val="0"/>"#.into(),
        ),
        ChartKind::Scatter => (
            "scatterChart",
            r#"<c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>"#.into(),
            IDS.into(),
        ),
    };
    let axes = match spec.kind {
        ChartKind::Pie => String::new(),
        _ => axes_xml(spec),
    };
    let title = title_xml(spec.title.as_deref());
    let untitled = u8::from(title.is_empty());
    let legend = match spec.show_legend {
        true => r#"<c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>"#,
        false => "",
    };
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="{DML}/chart" xmlns:a="{DRAWING_MAIN}" xmlns:r="{REL}"><c:date1904 val="0"/><c:roundedCorners val="0"/><c:chart>{title}<c:autoTitleDeleted val="{untitled}"/><c:plotArea><c:layout/><c:{name}>{head}{series}{labels}{tail}</c:{name}>{axes}</c:plotArea>{legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:externalData r:id="{book_rel}"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>"#
    )
}

pub(crate) fn apply(
    batch: &mut Batch<'_>,
    xml: &str,
    target: &str,
    position: Option<usize>,
    spec: &InsertChartSpec,
) -> Result<String, DocxError> {
    let scan = crate::edit::scan(xml, &batch.part, batch.root, None)?;
    let para = crate::fields::paragraph(batch, xml, &scan, target)?;
    let locked = crate::sdt::locked_content_ranges(xml, &batch.part, batch.root)?;
    let (series, book_bytes) = series_and_workbook(spec)?;

    let chart = fresh_part(batch, "charts/chart", "xml");
    let book = fresh_part(batch, "embeddings/Microsoft_Excel_Worksheet", "xlsx");
    let id = batch.alloc_docpr_id()?;
    let rel_id = batch.add_main_rel(&format!("{REL}/chart"), &format!("/{chart}"), false)?;
    let (cx, cy) = (
        spec.width_emu.unwrap_or(DEFAULT_EXTENT.0),
        spec.height_emu.unwrap_or(DEFAULT_EXTENT.1),
    );
    let descr = spec
        .title
        .as_ref()
        .map_or(String::new(), |t| format!(r#" descr="{}""#, esc_attr(t)));
    let run = format!(
        r#"<w:r><w:drawing><wp:inline xmlns:wp="{WP}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{id}" name="Chart {id}"{descr}/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="{DRAWING_MAIN}"><a:graphicData uri="{DML}/chart"><c:chart xmlns:c="{DML}/chart" xmlns:r="{REL}" r:id="{rel_id}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
    );
    let edits = crate::comments::splice_at_char_outside_fields(
        xml,
        &batch.part,
        &para.path,
        &para.span,
        para.fld.0,
        position,
        &run,
        batch.byte_offset(0),
    )?;
    if edits
        .iter()
        .any(|e| crate::sdt::range_hits_locked_sdt(&locked, e.0.clone()))
    {
        return invalid(format!(
            "{target}: the position is inside a content control locked against content changes (w:lock)"
        ));
    }

    let book_rel = batch.add_rel_on(
        &chart,
        &format!("{REL}/package"),
        &format!("/{book}"),
        false,
    )?;
    let types = "application/vnd.openxmlformats-officedocument";
    batch.ensure_override(
        &format!("/{chart}"),
        &format!("{types}.drawingml.chart+xml"),
    )?;
    batch.ensure_override(&format!("/{book}"), &format!("{types}.spreadsheetml.sheet"))?;
    batch.stage_part(chart, chart_xml(spec, &series, &book_rel).into_bytes());
    batch.stage_part(book, book_bytes);
    let out = splice(xml, edits);
    let added = find_chart_drawings(&out, &batch.part)?;
    let added = added.into_iter().find(|d| d.id == rel_id);
    batch.outcome.created_paths.extend(added.map(|d| d.target));
    Ok(out)
}
