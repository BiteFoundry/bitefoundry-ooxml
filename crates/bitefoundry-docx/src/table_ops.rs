//! Lossless table cell styling (`w:shd`, `w:vAlign`, `w:tcBorders`), grid-footprint resolution,
//! and rectangular cell merge / split operations.

use crate::edit::{grid_xml, invalid, on_off, splice, splice_props_container, Batch};
use crate::reader::{attr, hex_color, next, xml_reader, Mark, Ns, Tracker};
use crate::types::{
    BorderSpec, CellBorders, CellVAlign, DocTarget, DocxError, PropChange, TableCellData,
    TableData, TableRowData, TableWidth, VMerge,
};
use quick_xml::escape::escape;
use quick_xml::events::{BytesStart, Event};
use std::collections::BTreeMap;
use std::ops::Range;

/// ECMA-376 `CT_TcPr` child order.
pub const TCPR_ORDER: &[&str] = &[
    "cnfStyle",
    "tcW",
    "gridSpan",
    "hMerge",
    "vMerge",
    "tcBorders",
    "shd",
    "noWrap",
    "tcMar",
    "textDirection",
    "tcFitText",
    "vAlign",
    "hideMark",
    "headers",
    "cellIns",
    "cellDel",
    "cellMerge",
    "tcPrChange",
];

/// ECMA-376 `CT_TblPr` child order.
pub const TBLPR_ORDER: &[&str] = &[
    "tblStyle",
    "tblpPr",
    "tblOverlap",
    "bidiVisual",
    "tblStyleRowBandSize",
    "tblStyleColBandSize",
    "tblW",
    "jc",
    "tblCellSpacing",
    "tblInd",
    "tblBorders",
    "shd",
    "tblLayout",
    "tblCellMar",
    "tblLook",
    "tblCaption",
    "tblDescription",
    "tblPrChange",
];

/// ECMA-376 `CT_TrPr` child order: `CT_TrPrBase`, then the row's revisions.
pub const TRPR_ORDER: &[&str] = &[
    "cnfStyle",
    "divId",
    "gridBefore",
    "gridAfter",
    "wBefore",
    "wAfter",
    "cantSplit",
    "trHeight",
    "tblHeader",
    "tblCellSpacing",
    "jc",
    "hidden",
    "ins",
    "del",
    "trPrChange",
];

/// ECMA-376 `CT_TcBorders` / `CT_TblBorders` child order (`start`/`end` share `left`/`right`).
pub const BORDERS_ORDER: &[&str] = &[
    "top", "left", "bottom", "right", "insideH", "insideV", "tl2br", "tr2bl",
];

/// Resolved visual footprint of one logical master cell in a table grid (0-based indices).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CellFootprint {
    pub physical_row: usize,
    pub physical_col: usize,
    pub col_start: usize,
    pub col_span: usize,
    pub row_start: usize,
    pub row_span: usize,
}

/// Resolves every master cell's visual grid footprint (accounting for `gridBefore`, `gridSpan`,
/// and vertical `vMerge` chains). Shared by the engine and Canvas table renderer/hit-tester.
pub fn resolve_table_footprints(table: &TableData) -> Vec<CellFootprint> {
    let cell = |c: &TableCellData| (usize::from(c.grid_span.max(1)), c.v_merge);
    let row = |r: &TableRowData| {
        (
            usize::from(r.grid_before),
            r.cells.iter().map(cell).collect(),
        )
    };
    footprints(table.rows.iter().map(row))
}

/// Footprints of rows given as `(grid_before, [(grid_span, v_merge)])`. A continuation extends
/// the chain right above it; one with nothing to continue stands as its own cell.
fn footprints(
    rows: impl Iterator<Item = (usize, Vec<(usize, Option<VMerge>)>)>,
) -> Vec<CellFootprint> {
    let mut out: Vec<CellFootprint> = Vec::new();
    // grid column -> index in `out` of the vertical chain running down it
    let mut chains: BTreeMap<usize, usize> = BTreeMap::new();
    for (r, (grid_before, cells)) in rows.enumerate() {
        let mut col = grid_before;
        for (c, (span, v_merge)) in cells.into_iter().enumerate() {
            let above = chains.get(&col).copied().filter(|&i| {
                v_merge == Some(VMerge::Continue)
                    && out[i].row_start + out[i].row_span == r
                    && out[i].col_span == span
            });
            match above {
                Some(i) => out[i].row_span += 1,
                None => {
                    if v_merge.is_some() {
                        chains.insert(col, out.len());
                    } else {
                        chains.remove(&col);
                    }
                    out.push(CellFootprint {
                        physical_row: r,
                        physical_col: c,
                        col_start: col,
                        col_span: span,
                        row_start: r,
                        row_span: 1,
                    });
                }
            }
            col += span;
        }
    }
    out
}

// ---- scanning the live XML ----

/// One direct `<w:tc>` of the scanned table.
#[derive(Default)]
struct Tc {
    span: Range<usize>,
    /// end of the `<w:tc>` start tag
    open_end: usize,
    /// start of `</w:tc>` (`span.end` for `<w:tc/>`)
    close: usize,
    tcpr: Option<Range<usize>>,
    /// direct children of `<w:tcPr>`
    props: Vec<(String, Range<usize>)>,
    /// grid column the cell starts in
    col: usize,
    grid_span: usize,
    v_merge: Option<VMerge>,
}

impl Tc {
    /// The block content: everything after `<w:tcPr>` up to `</w:tc>`.
    fn inner<'a>(&self, xml: &'a str) -> &'a str {
        &xml[self.tcpr.as_ref().map_or(self.open_end, |t| t.end)..self.close]
    }

    /// The start tag, never self-closing.
    fn head(&self, xml: &str) -> String {
        let tag = &xml[self.span.start..self.open_end];
        match tag.strip_suffix("/>") {
            Some(open) => format!("{open}>"),
            None => tag.to_string(),
        }
    }

    fn tcpr_xml(&self, xml: &str, sets: &[(&str, String)]) -> String {
        let raw = self.tcpr.clone().map(|t| &xml[t]);
        splice_props_container(raw, "w:tcPr", TCPR_ORDER, sets)
    }

    /// The splice that puts `sets` into the cell's `<w:tcPr>`.
    fn set_props(&self, xml: &str, sets: &[(&str, String)]) -> (Range<usize>, String) {
        let tcpr = self.tcpr_xml(xml, sets);
        match &self.tcpr {
            Some(old) => (old.clone(), tcpr),
            None if self.close == self.span.end => (
                self.span.clone(),
                format!("{}{tcpr}<w:p/></w:tc>", self.head(xml)),
            ),
            None => (self.open_end..self.open_end, tcpr),
        }
    }
}

#[derive(Default)]
struct Tr {
    /// start of the `<w:tr>` start tag
    start: usize,
    /// `<w:trPr>` holds a `<w:del>`: the row is a pending deletion
    deleted: bool,
    grid_before: usize,
    trpr: Option<Range<usize>>,
    /// where a new `<w:trPr>` goes: after the `<w:tr>` start tag and its `<w:tblPrEx>`
    props_at: usize,
    cells: Vec<Tc>,
}

/// The direct rows and cells of one table, never a nested table's.
#[derive(Default)]
struct Grid {
    /// `<w:tblGrid>` column widths
    cols: Vec<u32>,
    rows: Vec<Tr>,
    /// end of the `<w:tbl>` start tag
    open_end: usize,
    tblpr: Option<Range<usize>>,
    tblgrid: Option<Range<usize>>,
}

impl Grid {
    /// Takes an element that starts inside the table; `at` names its ancestors below the table.
    fn start(&mut self, at: &[&str], name: &str, e: &BytesStart, span: Range<usize>) {
        let number = || attr(e, "val").and_then(|v| v.parse::<usize>().ok());
        match (at, name) {
            (["tblGrid"], "gridCol") => {
                let width = attr(e, "w").and_then(|w| w.parse().ok());
                self.cols.push(width.unwrap_or(0));
            }
            ([], "tr") => self.rows.push(Tr {
                start: span.start,
                props_at: span.end,
                ..Tr::default()
            }),
            ([], "tblPr") => self.tblpr = Some(span.clone()),
            ([], "tblGrid") => self.tblgrid = Some(span.clone()),
            _ => {}
        }
        let Some(row) = self.rows.last_mut() else {
            return;
        };
        match (at, name) {
            (["tr"], "trPr") => row.trpr = Some(span.clone()),
            (["tr", "trPr"], "gridBefore") => row.grid_before = number().unwrap_or(0),
            (["tr", "trPr"], "del") => row.deleted = true,
            (["tr"], "tc") => row.cells.push(Tc {
                open_end: span.end,
                close: span.end,
                span: span.clone(),
                grid_span: 1,
                ..Tc::default()
            }),
            _ => {}
        }
        let Some(cell) = row.cells.last_mut() else {
            return;
        };
        match (at, name) {
            (["tr", "tc"], "tcPr") => cell.tcpr = Some(span),
            (["tr", "tc", "tcPr"], _) => {
                match name {
                    "gridSpan" => cell.grid_span = number().unwrap_or(1).max(1),
                    "vMerge" => {
                        cell.v_merge = Some(match attr(e, "val").as_deref() {
                            Some("restart") => VMerge::Restart,
                            _ => VMerge::Continue,
                        });
                    }
                    _ => {}
                }
                cell.props.push((name.to_string(), span));
            }
            _ => {}
        }
    }

    /// Takes the end tag (or the whole empty element) of an element [`Grid::start`] saw.
    fn end(&mut self, at: &[&str], name: &str, span: Range<usize>) {
        let closed = |r: Option<Range<usize>>| r.map(|r| r.start..span.end);
        match (at, name) {
            ([], "tblPr") => self.tblpr = closed(self.tblpr.take()),
            ([], "tblGrid") => self.tblgrid = closed(self.tblgrid.take()),
            _ => {}
        }
        if let Some(row) = self.rows.last_mut() {
            match (at, name) {
                (["tr"], "tblPrEx") => row.props_at = span.end,
                (["tr"], "trPr") => row.trpr = closed(row.trpr.take()),
                _ => {}
            }
        }
        let Some(cell) = self.rows.last_mut().and_then(|r| r.cells.last_mut()) else {
            return;
        };
        match (at, name) {
            (["tr"], "tc") => {
                if span.start != cell.span.start {
                    cell.close = span.start;
                }
                cell.span.end = span.end;
            }
            (["tr", "tc"], "tcPr") => {
                if let Some(tcpr) = cell.tcpr.as_mut() {
                    tcpr.end = span.end;
                }
            }
            (["tr", "tc", "tcPr"], _) => {
                if let Some(prop) = cell.props.last_mut() {
                    prop.1.end = span.end;
                }
            }
            _ => {}
        }
    }

    fn footprints(&self) -> Vec<CellFootprint> {
        let cells = |r: &Tr| r.cells.iter().map(|c| (c.grid_span, c.v_merge)).collect();
        footprints(self.rows.iter().map(|r| (r.grid_before, cells(r))))
    }

    /// Grid columns the table has: what `<w:tblGrid>` lists, or more when a row reaches further.
    fn logical_cols(&self) -> usize {
        let reach = |r: &Tr| r.grid_before + r.cells.iter().map(|c| c.grid_span).sum::<usize>();
        let widest = self.rows.iter().map(reach).max().unwrap_or(0);
        widest.max(self.cols.len())
    }

    /// `<w:tcW>` for grid columns `col..col + span`, when `<w:tblGrid>` has them all.
    fn tcw(&self, col: usize, span: usize) -> Option<String> {
        let width: u32 = self.cols.get(col..col + span)?.iter().sum();
        Some(format!(r#"<w:tcW w:w="{width}" w:type="dxa"/>"#))
    }
}

/// Reads the direct rows and cells of the table at `path`.
fn scan_table(xml: &str, part: &str, path: &str) -> Result<Grid, DocxError> {
    let found = scan_grid(
        xml,
        part,
        |mark, _| matches!(mark, Mark::Table(found) if found == path),
    )?;
    found.ok_or_else(|| DocxError::TargetNotFound(path.to_string()))
}

/// Reads the direct rows and cells of the first table `wanted` picks by its path mark or by
/// where its start tag starts.
fn scan_grid(
    xml: &str,
    part: &str,
    wanted: impl Fn(&Mark, usize) -> bool,
) -> Result<Option<Grid>, DocxError> {
    let (mut reader, mut tracker) = (xml_reader(xml), Tracker::default());
    let (mut grid, mut base) = (Grid::default(), None::<usize>);
    let mut names: Vec<String> = Vec::new();
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let span = start..reader.buffer_position() as usize;
        let closes = match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let name = if ns == Ns::W { local.as_ref() } else { "" };
                let mark = tracker.open(ns, local.as_ref());
                if base.is_some() {
                    let at: Vec<&str> = names.iter().map(String::as_str).collect();
                    grid.start(&at, name, e, span.clone());
                    names.push(name.to_string());
                } else if wanted(&mark, span.start) {
                    base = Some(tracker.depth);
                    grid.open_end = span.end;
                }
                matches!(event, Event::Empty(_))
            }
            Event::End(_) => true,
            Event::Eof => return Ok(None),
            _ => false,
        };
        if closes {
            if base == Some(tracker.depth) {
                break;
            }
            if let Some(name) = names.pop() {
                let at: Vec<&str> = names.iter().map(String::as_str).collect();
                grid.end(&at, &name, span);
            }
            tracker.close();
        }
    }
    for row in &mut grid.rows {
        let mut col = row.grid_before;
        for cell in &mut row.cells {
            cell.col = col;
            col += cell.grid_span;
        }
    }
    Ok(Some(grid))
}

/// The canonical path of a table target.
pub(crate) fn table_target(path: &str) -> Result<String, DocxError> {
    match DocTarget::parse(path)? {
        target @ DocTarget::Table { .. } => Ok(target.to_path_string()),
        _ => invalid(format!("{path}: not a table path")),
    }
}

/// Whether cell content is nothing or one paragraph holding at most its `<w:pPr>`.
fn is_blank(inner: &str) -> bool {
    let (mut reader, mut depth, mut paragraphs) = (xml_reader(inner), 0usize, 0usize);
    loop {
        let Ok((_, event)) = next(&mut reader, "") else {
            return false;
        };
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let want = ["w:p", "w:pPr"].get(depth);
                paragraphs += usize::from(depth == 0);
                if want.is_some_and(|w| e.name().as_ref() != *w) || paragraphs > 1 {
                    return false;
                }
                depth += usize::from(matches!(event, Event::Start(_)));
            }
            Event::End(_) => depth = depth.saturating_sub(1),
            Event::Eof => return true,
            _ => {}
        }
    }
}

/// A new `<w:tc>` with `props` in its `<w:tcPr>`; empty `inner` becomes the paragraph Word needs.
fn fresh_tc(props: &str, inner: &str) -> String {
    let tcpr = match props {
        "" => String::new(),
        props => format!("<w:tcPr>{props}</w:tcPr>"),
    };
    let inner = if inner.is_empty() { "<w:p/>" } else { inner };
    format!("<w:tc>{tcpr}{inner}</w:tc>")
}

// ---- edits ----

fn border_xml(edge: &str, spec: &BorderSpec) -> Result<String, DocxError> {
    crate::para_box::validate_border_style(edge, &spec.style)?;
    let color = match spec.color.as_deref() {
        None => String::new(),
        Some(c) if c.eq_ignore_ascii_case("auto") => r#" w:color="auto""#.to_string(),
        Some(c) => match hex_color(c) {
            Some(rgb) => format!(r#" w:color="{rgb}""#),
            None => return invalid(format!("border color {c:?} is not 6 hex digits or auto")),
        },
    };
    let size = spec.size_eighths_pt;
    let size = size.map_or(String::new(), |s| format!(r#" w:sz="{s}""#));
    let style = escape(spec.style.as_str());
    Ok(format!(
        r#"<w:{edge} w:val="{style}"{size} w:space="0"{color}/>"#
    ))
}

pub(crate) fn apply_style_cell(
    batch: &mut Batch<'_>,
    xml: &str,
    cell_path: &str,
    shading: &PropChange<String>,
    v_align: &PropChange<CellVAlign>,
    borders: Option<&CellBorders>,
) -> Result<String, DocxError> {
    let DocTarget::Cell { steps } = DocTarget::parse(cell_path)? else {
        return invalid(format!("{cell_path}: not a table cell path"));
    };
    let Some((at, prefix)) = steps.split_last() else {
        return invalid(format!("{cell_path}: not a table cell path"));
    };
    let table = DocTarget::Table {
        prefix: prefix.to_vec(),
        table: at.table,
    };
    let grid = scan_table(xml, batch.part, &table.to_path_string())?;
    let row = grid.rows.get(at.row - 1);
    let cell = row
        .and_then(|r| r.cells.get(at.col - 1))
        .ok_or_else(|| DocxError::TargetNotFound(cell_path.to_string()))?;

    let mut sets: Vec<(&str, String)> = Vec::new();
    match shading {
        PropChange::Keep => {}
        PropChange::Clear => sets.push(("shd", String::new())),
        PropChange::Set(color) => match hex_color(color) {
            Some(rgb) => sets.push((
                "shd",
                format!(r#"<w:shd w:val="clear" w:color="auto" w:fill="{rgb}"/>"#),
            )),
            None => return invalid(format!("shading {color:?} is not 6 hex digits")),
        },
    }
    match v_align {
        PropChange::Keep => {}
        PropChange::Clear => sets.push(("vAlign", String::new())),
        PropChange::Set(v) => {
            let v = match v {
                CellVAlign::Top => "top",
                CellVAlign::Center => "center",
                CellVAlign::Bottom => "bottom",
            };
            sets.push(("vAlign", format!(r#"<w:vAlign w:val="{v}"/>"#)));
        }
    }
    if let Some(b) = borders {
        let edges = [
            ("top", &b.top),
            ("left", &b.left),
            ("bottom", &b.bottom),
            ("right", &b.right),
            ("insideH", &b.inside_h),
            ("insideV", &b.inside_v),
        ];
        let mut edge_sets = Vec::new();
        for (edge, spec) in edges {
            if let Some(spec) = spec {
                edge_sets.push((edge, border_xml(edge, spec)?));
            }
        }
        if !edge_sets.is_empty() {
            let old = cell.props.iter().find(|p| p.0 == "tcBorders");
            let old = old.map(|p| &xml[p.1.clone()]);
            let new = splice_props_container(old, "w:tcBorders", BORDERS_ORDER, &edge_sets);
            sets.push(("tcBorders", new));
        }
    }

    Ok(splice(xml, vec![cell.set_props(xml, &sets)]))
}

pub(crate) fn apply_table_layout(
    batch: &mut Batch<'_>,
    xml: &str,
    table_path: &str,
    width: Option<TableWidth>,
    col_widths: Option<&[u32]>,
) -> Result<String, DocxError> {
    let path = table_target(table_path)?;
    let grid = scan_table(xml, batch.part, &path)?;
    let sum = |widths: &[u32]| widths.iter().map(|w| u64::from(*w)).sum::<u64>();
    let mut tblw = width.map(|w| match w {
        TableWidth::Dxa(w) => (u64::from(w), "dxa"),
        TableWidth::Pct(w) => (u64::from(w), "pct"),
    });
    let tblpr = grid.tblpr.clone();
    let tblpr_at = tblpr.clone().unwrap_or(grid.open_end..grid.open_end);
    let (mut sets, mut edits) = (Vec::new(), Vec::new());
    if let Some(cols) = col_widths {
        let n = grid.logical_cols();
        if cols.len() != n || cols.contains(&0) {
            return invalid(format!(
                "{path}: needs {n} column widths above 0, got {cols:?}"
            ));
        }
        tblw = tblw.or(Some((sum(cols), "dxa")));
        let fixed = r#"<w:tblLayout w:type="fixed"/>"#;
        sets.push(("tblLayout", fixed.to_string()));
        // before the `<w:tblPr>` splice, so that a new `<w:tblPr>` lands in front of a new grid
        let at = grid.tblgrid.clone().unwrap_or(tblpr_at.end..tblpr_at.end);
        edits.push((at, grid_xml(cols)));
        for cell in grid.rows.iter().flat_map(|r| &r.cells) {
            let w = sum(&cols[cell.col..cell.col + cell.grid_span]);
            let tcw = format!(r#"<w:tcW w:w="{w}" w:type="dxa"/>"#);
            edits.push(cell.set_props(xml, &[("tcW", tcw)]));
        }
    }
    if let Some((w, unit)) = tblw {
        let tblw = format!(r#"<w:tblW w:w="{w}" w:type="{unit}"/>"#);
        sets.push(("tblW", tblw));
    }
    let old = tblpr.map(|t| &xml[t]);
    let new = splice_props_container(old, "w:tblPr", TBLPR_ORDER, &sets);
    edits.push((tblpr_at, new));
    Ok(splice(xml, edits))
}

pub(crate) fn apply_row_props(
    batch: &mut Batch<'_>,
    xml: &str,
    table_path: &str,
    row: usize,
    cant_split: Option<bool>,
    tbl_header: Option<bool>,
) -> Result<String, DocxError> {
    let path = table_target(table_path)?;
    let grid = scan_table(xml, batch.part, &path)?;
    let Some(tr) = row.checked_sub(1).and_then(|r| grid.rows.get(r)) else {
        let rows = grid.rows.len();
        return invalid(format!("{path}: no row {row}, the table has {rows}"));
    };
    let flags = [("cantSplit", cant_split), ("tblHeader", tbl_header)];
    let sets: Vec<(&str, String)> = flags
        .into_iter()
        .filter_map(|(name, on)| Some(on_off(name, on?)))
        .collect();
    let old = tr.trpr.clone().map(|t| &xml[t]);
    let new = splice_props_container(old, "w:trPr", TRPR_ORDER, &sets);
    let at = tr.trpr.clone().unwrap_or(tr.props_at..tr.props_at);
    Ok(splice(xml, vec![(at, new)]))
}

/// The splice that puts a `<w:del/>` of this batch into the row's `<w:trPr>`; none for a row
/// that is a pending deletion already.
fn mark_row_deleted(batch: &mut Batch<'_>, xml: &str, tr: &Tr) -> Option<(Range<usize>, String)> {
    if tr.deleted {
        return None;
    }
    let old = tr.trpr.clone().map(|t| &xml[t]);
    let del = [("del", batch.mark("del"))];
    let new = splice_props_container(old, "w:trPr", TRPR_ORDER, &del);
    Some((tr.trpr.clone().unwrap_or(tr.props_at..tr.props_at), new))
}

/// Records the removal of row `row` of the table at `table_path`, or of all its rows, as tracked
/// deletions. The rows and what they hold stay as they are until the revisions are accepted.
pub(crate) fn apply_delete_rows_tracked(
    batch: &mut Batch<'_>,
    xml: &str,
    table_path: &str,
    row: Option<usize>,
) -> Result<String, DocxError> {
    let path = table_target(table_path)?;
    let grid = scan_table(xml, batch.part, &path)?;
    let count = grid.rows.len();
    let rows = match row {
        Some(row) if !(1..=count).contains(&row) => {
            return invalid(format!("{path}: row {row} is not 1..={count}"));
        }
        Some(row) => &grid.rows[row - 1..row],
        None => &grid.rows[..],
    };
    let marks = rows
        .iter()
        .filter_map(|tr| mark_row_deleted(batch, xml, tr));
    Ok(splice(xml, marks.collect()))
}

/// The splices that keep vertical merges whole once the rows starting at `gone` leave the table
/// starting at `table`: a merge that started in one of them starts in the first row left below.
pub(crate) fn promote_vmerge(
    xml: &str,
    part: &str,
    table: usize,
    gone: &[usize],
) -> Result<Vec<(Range<usize>, String)>, DocxError> {
    let grid = scan_grid(xml, part, |_, at| at == table)?.unwrap_or_default();
    // grid columns of the merges whose start went with the rows right above
    let (mut edits, mut heads) = (Vec::new(), Vec::<usize>::new());
    for row in &grid.rows {
        let gone = gone.contains(&row.start);
        let mut below = Vec::new();
        for cell in &row.cells {
            let heir = cell.v_merge == Some(VMerge::Continue) && heads.contains(&cell.col);
            if gone && (heir || cell.v_merge == Some(VMerge::Restart)) {
                below.push(cell.col);
            } else if heir {
                let old = cell.props.iter().find(|p| p.0 == "vMerge");
                let restart = r#"<w:vMerge w:val="restart"/>"#.to_string();
                edits.extend(old.map(|p| (p.1.clone(), restart)));
            }
        }
        heads = below;
    }
    Ok(edits)
}

pub(crate) fn apply_merge_cells(
    batch: &mut Batch<'_>,
    xml: &str,
    table_path: &str,
    start_row: usize,
    start_col: usize,
    end_row: usize,
    end_col: usize,
) -> Result<String, DocxError> {
    let path = table_target(table_path)?;
    let range = format!("({start_row}, {start_col})..=({end_row}, {end_col})");
    if start_row == 0
        || start_col == 0
        || start_row > end_row
        || start_col > end_col
        || (start_row, start_col) == (end_row, end_col)
    {
        return invalid(format!(
            "{path}: {range} is not a 1-based range of two or more cells"
        ));
    }
    let grid = scan_table(xml, batch.part, &path)?;
    // 0-based half-open: rows `r0..end_row`, columns `c0..end_col`
    let (r0, c0) = (start_row - 1, start_col - 1);
    let (rows, cols) = (end_row - r0, end_col - c0);
    let mut area = 0usize;
    for f in grid.footprints() {
        let (r1, c1) = (f.row_start + f.row_span, f.col_start + f.col_span);
        if f.row_start >= r0 && r1 <= end_row && f.col_start >= c0 && c1 <= end_col {
            area += f.row_span * f.col_span;
        } else if f.row_start < end_row && r1 > r0 && f.col_start < end_col && c1 > c0 {
            return invalid(format!(
                "{path}: the merged cell at row {}, column {} is only partly inside {range}",
                f.row_start + 1,
                f.col_start + 1
            ));
        }
    }
    if area != rows.saturating_mul(cols) {
        return invalid(format!(
            "{path}: {range} reaches grid positions that hold no cell"
        ));
    }

    let span_xml = match cols {
        1 => String::new(),
        n => format!(r#"<w:gridSpan w:val="{n}"/>"#),
    };
    let width = grid.tcw(c0, cols);
    let (mut edits, mut body, mut master) = (Vec::new(), String::new(), None);
    for row in &grid.rows[r0..end_row] {
        let mut covered = row.cells.iter().filter(|c| (c0..end_col).contains(&c.col));
        let Some(first) = covered.next() else {
            continue;
        };
        let mut last = first;
        for cell in std::iter::once(first).chain(covered) {
            let inner = cell.inner(xml);
            if master.is_none() || !is_blank(inner) {
                body.push_str(inner);
            }
            master = master.or(Some(cell));
            last = cell;
        }
        let props = format!(
            "{}{span_xml}<w:vMerge/>",
            width.as_deref().unwrap_or_default()
        );
        edits.push((first.span.start..last.span.end, fresh_tc(&props, "")));
    }
    if let (Some(master), Some(edit)) = (master, edits.first_mut()) {
        let mut sets = vec![("gridSpan", span_xml.clone())];
        let restart = r#"<w:vMerge w:val="restart"/>"#;
        sets.push(("vMerge", if rows > 1 { restart } else { "" }.to_string()));
        sets.extend(width.clone().map(|w| ("tcW", w)));
        let tcpr = master.tcpr_xml(xml, &sets);
        let body = if body.is_empty() { "<w:p/>" } else { &body };
        edit.1 = format!("{}{tcpr}{body}</w:tc>", master.head(xml));
    }
    Ok(splice(xml, edits))
}

pub(crate) fn apply_split_cell(
    batch: &mut Batch<'_>,
    xml: &str,
    table_path: &str,
    row: usize,
    col: usize,
) -> Result<String, DocxError> {
    let path = table_target(table_path)?;
    let grid = scan_table(xml, batch.part, &path)?;
    let (r, c) = (row.wrapping_sub(1), col.wrapping_sub(1));
    let covers = |f: &CellFootprint| {
        (f.row_start..f.row_start + f.row_span).contains(&r)
            && (f.col_start..f.col_start + f.col_span).contains(&c)
    };
    let Some(f) = grid.footprints().into_iter().find(covers) else {
        return invalid(format!("{path}: no cell at row {row}, column {col}"));
    };
    if f.row_span == 1 && f.col_span == 1 {
        return invalid("cell is not merged".to_string());
    }
    let master = &grid.rows[f.physical_row].cells[f.physical_col];
    let look = |p: &&(String, Range<usize>)| matches!(p.0.as_str(), "tcBorders" | "shd" | "vAlign");
    let look: String = master
        .props
        .iter()
        .filter(look)
        .map(|p| &xml[p.1.clone()])
        .collect();
    // cells for the footprint's columns from `from` on; the first of them takes `inner`
    let pieces = |from: usize, inner: &str| -> String {
        let piece = |i: usize| {
            let width = grid.tcw(f.col_start + i, 1).unwrap_or_default();
            fresh_tc(
                &format!("{width}{look}"),
                if i == from { inner } else { "" },
            )
        };
        (from..f.col_span).map(piece).collect()
    };
    let mut sets = vec![("gridSpan", String::new()), ("vMerge", String::new())];
    sets.extend(grid.tcw(f.col_start, 1).map(|w| ("tcW", w)));
    let mut edits = vec![(master.span.end..master.span.end, pieces(1, ""))];
    if let Some(tcpr) = &master.tcpr {
        edits.push((tcpr.clone(), master.tcpr_xml(xml, &sets)));
    }
    for row in &grid.rows[f.row_start + 1..f.row_start + f.row_span] {
        if let Some(cell) = row.cells.iter().find(|cell| cell.col == f.col_start) {
            edits.push((cell.span.clone(), pieces(0, cell.inner(xml))));
        }
    }
    Ok(splice(xml, edits))
}
