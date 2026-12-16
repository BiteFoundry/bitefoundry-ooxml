//! Lossless table, row and cell styling, grid-footprint resolution, rectangular cell merge /
//! split and grid column operations.
//!
//! Column operations read merges from `<w:gridSpan>`, `<w:vMerge>`, `<w:gridBefore>` and
//! `<w:gridAfter>` only: a table that uses the legacy `<w:hMerge>` is refused. They are never
//! recorded as tracked changes, also when the batch tracks everything else.

use crate::edit::{
    canonical, grid_xml, invalid, on_off, splice, splice_props_container, widths, Batch, EditRoot,
    NOT_CLONED, PAGE_DXA,
};
use crate::reader::{attr, hex_color, next, xml_reader, Mark, Ns};
use crate::types::{
    BorderSpec, CellBorders, CellFormat, CellMargins, CellVAlign, DocEdit, DocTarget, DocxError,
    ParagraphAlign, PropChange, RowFormat, RowHeight, RowHeightRule, StoryTarget, TableCellData,
    TableData, TableFormat, TableLook, TableRowData, TableWidth, TextDirection, VMerge,
};
use quick_xml::escape::escape;
use quick_xml::events::{BytesStart, Event};
use std::collections::{BTreeMap, HashMap};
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

    /// The `<w:tcPr>` children that make the cell's look, for a new cell next to it: not its
    /// width, its merges or its history.
    fn look(&self, xml: &str) -> String {
        let skip = |name: &str| NOT_CLONED.contains(&name) || matches!(name, "tcW" | "gridSpan");
        let kept = self.props.iter().filter(|p| !skip(&p.0));
        kept.map(|p| &xml[p.1.clone()]).collect()
    }

    /// Whether the cell covers grid column `col`.
    fn covers(&self, col: usize) -> bool {
        (self.col..self.col + self.grid_span).contains(&col)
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
    /// the whole `<w:tr>`
    span: Range<usize>,
    /// `<w:trPr>` holds a `<w:del>`: the row is a pending deletion
    deleted: bool,
    grid_before: usize,
    grid_after: usize,
    /// `<w:wBefore>` / `<w:wAfter>`: the row states the width of the columns it skips
    w_before: bool,
    w_after: bool,
    trpr: Option<Range<usize>>,
    /// where a new `<w:trPr>` goes: after the `<w:tr>` start tag and its `<w:tblPrEx>`
    props_at: usize,
    cells: Vec<Tc>,
}

impl Tr {
    /// The grid column right after the row's last cell.
    fn end(&self) -> usize {
        self.grid_before + self.cells.iter().map(|c| c.grid_span).sum::<usize>()
    }

    /// The splice that makes the row skip `before` and `after` grid columns of `widths` around
    /// its cells, which then end before grid column `end`; none when nothing changes.
    fn set_skips(
        &self,
        xml: &str,
        (before, after): (usize, usize),
        end: usize,
        widths: &[u32],
    ) -> Option<(Range<usize>, String)> {
        let mut sets: Vec<(&str, String)> = Vec::new();
        let sides = [
            (
                "gridBefore",
                "wBefore",
                before,
                self.grid_before,
                self.w_before,
                0,
            ),
            (
                "gridAfter",
                "wAfter",
                after,
                self.grid_after,
                self.w_after,
                end,
            ),
        ];
        for (count, width, n, was, stated, from) in sides {
            if n != was {
                let xml = format!(r#"<w:{count} w:val="{n}"/>"#);
                sets.push((count, if n == 0 { String::new() } else { xml }));
            }
            if stated {
                let w = sum(widths, from..from + n);
                let xml = format!(r#"<w:{width} w:w="{w}" w:type="dxa"/>"#);
                sets.push((width, if n == 0 { String::new() } else { xml }));
            }
        }
        if sets.is_empty() {
            return None;
        }
        let old = self.trpr.clone().map(|t| &xml[t]);
        let new = splice_props_container(old, "w:trPr", TRPR_ORDER, &sets);
        Some((
            self.trpr.clone().unwrap_or(self.props_at..self.props_at),
            new,
        ))
    }
}

/// What the grid columns `cols` of `widths` add up to; columns `widths` lacks count nothing.
fn sum(widths: &[u32], cols: Range<usize>) -> u32 {
    let cols = cols.start.min(widths.len())..cols.end.min(widths.len());
    widths[cols].iter().fold(0, |a, w| a.saturating_add(*w))
}

fn tcw_xml(width: u32) -> String {
    format!(r#"<w:tcW w:w="{width}" w:type="dxa"/>"#)
}

fn span_xml(span: usize) -> String {
    match span {
        0 | 1 => String::new(),
        n => format!(r#"<w:gridSpan w:val="{n}"/>"#),
    }
}

/// The direct rows and cells of one table, never a nested table's.
#[derive(Default)]
pub(crate) struct Grid {
    /// `<w:tblGrid>` column widths
    cols: Vec<u32>,
    rows: Vec<Tr>,
    /// end of the `<w:tbl>` start tag
    open_end: usize,
    tblpr: Option<Range<usize>>,
    tblgrid: Option<Range<usize>>,
    /// direct children of `<w:tblPr>`
    props: Vec<(String, Range<usize>)>,
    pub(crate) format: TableFormat,
}

fn is_on(e: &BytesStart, name: &str) -> Option<bool> {
    attr(e, name).map(|v| !matches!(v.as_str(), "0" | "false" | "off"))
}

/// `<w:tblLook>`: its switches, or the bits of its legacy `w:val` for the ones it leaves out.
fn parse_look(e: &BytesStart) -> TableLook {
    let bits = attr(e, "val").and_then(|v| u32::from_str_radix(&v, 16).ok());
    let flag = |name: &str, bit: u32| is_on(e, name).unwrap_or(bits.unwrap_or(0) & bit != 0);
    TableLook {
        first_row: flag("firstRow", 0x20),
        last_row: flag("lastRow", 0x40),
        first_column: flag("firstColumn", 0x80),
        last_column: flag("lastColumn", 0x100),
        no_h_band: flag("noHBand", 0x200),
        no_v_band: flag("noVBand", 0x400),
    }
}

/// Takes one side of `<w:tblCellMar>` / `<w:tcMar>` given in twips.
pub(crate) fn parse_margin(margins: &mut Option<CellMargins>, side: &str, e: &BytesStart) {
    let dxa = matches!(attr(e, "type").as_deref(), None | Some("dxa"));
    let Some(w) = attr(e, "w").and_then(|w| w.parse().ok()).filter(|_| dxa) else {
        return;
    };
    let m = margins.get_or_insert_with(CellMargins::default);
    match side {
        "top" => m.top = Some(w),
        "bottom" => m.bottom = Some(w),
        "left" | "start" => m.left = Some(w),
        "right" | "end" => m.right = Some(w),
        _ => {}
    }
}

impl Grid {
    /// Reads a grid element for both story formatting and single-table edits.
    pub(crate) fn scan_grid(
        &mut self,
        at: &[&str],
        name: &str,
        e: &BytesStart,
        span: Range<usize>,
    ) {
        let number = || attr(e, "val").and_then(|v| v.parse::<usize>().ok());
        match (at, name) {
            (["tblGrid"], "gridCol") => {
                let width = attr(e, "w").and_then(|w| w.parse().ok());
                self.cols.push(width.unwrap_or(0));
            }
            ([], "tr") => {
                self.format.rows.push(RowFormat::default());
                self.rows.push(Tr {
                    span: span.clone(),
                    props_at: span.end,
                    ..Tr::default()
                });
            }
            ([], "tblPr") => self.tblpr = Some(span.clone()),
            ([], "tblGrid") => self.tblgrid = Some(span.clone()),
            (["tblPr"], _) => {
                self.props.push((name.to_string(), span.clone()));
                let format = &mut self.format;
                match name {
                    "tblLook" => format.look = Some(parse_look(e)),
                    "shd" => format.shading = attr(e, "fill").and_then(|f| hex_color(&f)),
                    "jc" => {
                        format.align = match attr(e, "val").as_deref() {
                            Some("left" | "start") => Some(ParagraphAlign::Left),
                            Some("center") => Some(ParagraphAlign::Center),
                            Some("right" | "end") => Some(ParagraphAlign::Right),
                            _ => None,
                        };
                    }
                    "tblInd" => format.indent_dxa = attr(e, "w").and_then(|w| w.parse().ok()),
                    "tblLayout" => {
                        format.layout_fixed = attr(e, "type").as_deref() == Some("fixed")
                    }
                    _ => {}
                }
            }
            (["tblPr", "tblCellMar"], side) => parse_margin(&mut self.format.cell_margins, side, e),
            _ => {}
        }
        let mut no_format = RowFormat::default();
        let format = self.format.rows.last_mut().unwrap_or(&mut no_format);
        let Some(row) = self.rows.last_mut() else {
            return;
        };
        match (at, name) {
            (["tr"], "trPr") => row.trpr = Some(span.clone()),
            (["tr", "trPr"], "gridBefore") => row.grid_before = number().unwrap_or(0),
            (["tr", "trPr"], "gridAfter") => row.grid_after = number().unwrap_or(0),
            (["tr", "trPr"], "wBefore") => row.w_before = true,
            (["tr", "trPr"], "wAfter") => row.w_after = true,
            (["tr", "trPr"], "del") => row.deleted = true,
            (["tr", "trPr"], "trHeight") => {
                let rule = match attr(e, "hRule").as_deref() {
                    Some("exact") => RowHeightRule::Exact,
                    Some("atLeast") => RowHeightRule::AtLeast,
                    _ => RowHeightRule::Auto,
                };
                let val = attr(e, "val").and_then(|v| v.parse().ok());
                format.height = val.map(|val_twips| RowHeight { val_twips, rule });
            }
            (["tr"], "tc") => {
                format.cells.push(CellFormat::default());
                row.cells.push(Tc {
                    open_end: span.end,
                    close: span.end,
                    span: span.clone(),
                    grid_span: 1,
                    ..Tc::default()
                });
            }
            _ => {}
        }
        let mut no_format = CellFormat::default();
        let format = format.cells.last_mut().unwrap_or(&mut no_format);
        let Some(cell) = row.cells.last_mut() else {
            return;
        };
        match (at, name) {
            (["tr", "tc"], "tcPr") => cell.tcpr = Some(span),
            (["tr", "tc", "tcPr"], _) => {
                match name {
                    "tcW" => {
                        let w = attr(e, "w").and_then(|w| w.parse().ok());
                        format.width = match attr(e, "type").as_deref() {
                            Some("pct") => w.map(TableWidth::Pct),
                            None | Some("dxa") => w.map(TableWidth::Dxa),
                            _ => None,
                        };
                    }
                    "gridSpan" => cell.grid_span = number().unwrap_or(1).max(1),
                    "noWrap" => format.no_wrap = is_on(e, "val").unwrap_or(true),
                    "textDirection" => {
                        format.text_direction = match attr(e, "val").as_deref() {
                            Some("lrTb" | "lr") => Some(TextDirection::LrTb),
                            Some("tbRl" | "tb") => Some(TextDirection::TbRl),
                            Some("btLr" | "bt") => Some(TextDirection::BtLr),
                            _ => None,
                        };
                    }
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
            (["tr", "tc", "tcPr", "tcMar"], side) => parse_margin(&mut format.margins, side, e),
            _ => {}
        }
    }

    /// Takes the end tag (or the whole empty element) of an element [`Grid::scan_grid`] saw.
    fn end(&mut self, at: &[&str], name: &str, span: Range<usize>) {
        let closed = |r: Option<Range<usize>>| r.map(|r| r.start..span.end);
        match (at, name) {
            ([], "tblPr") => self.tblpr = closed(self.tblpr.take()),
            ([], "tblGrid") => self.tblgrid = closed(self.tblgrid.take()),
            (["tblPr"], _) => {
                if let Some(prop) = self.props.last_mut() {
                    prop.1.end = span.end;
                }
            }
            _ => {}
        }
        if let Some(row) = self.rows.last_mut() {
            match (at, name) {
                ([], "tr") => row.span.end = span.end,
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

    /// The grid column count for a column edit; a table with legacy `<w:hMerge>` cells has none
    /// this module can tell.
    fn columns(&self, path: &str) -> Result<usize, DocxError> {
        for (r, row) in self.rows.iter().enumerate() {
            let legacy = |c: &Tc| c.props.iter().any(|p| p.0 == "hMerge");
            if let Some(c) = row.cells.iter().position(legacy) {
                return Err(DocxError::MergedTableUnsupported {
                    path: path.to_string(),
                    detail: format!("row {} cell {} uses legacy w:hMerge", r + 1, c + 1),
                });
            }
        }
        match self.logical_cols() {
            0 => invalid(format!("{path}: the table has no cells")),
            n => Ok(n),
        }
    }

    /// The width columns share: what the grid adds up to, or the page when it says nothing.
    fn width(&self) -> u32 {
        match sum(&self.cols, 0..self.cols.len()) {
            0 => PAGE_DXA,
            sum => sum,
        }
    }

    /// The splice that makes `<w:tblGrid>` hold `widths`.
    fn set_grid(&self, widths: &[u32]) -> (Range<usize>, String) {
        let at = self.tblpr.as_ref().map_or(self.open_end, |t| t.end);
        (self.tblgrid.clone().unwrap_or(at..at), grid_xml(widths))
    }

    /// The direct child `name` of `<w:tblPr>`.
    fn prop<'a>(&self, xml: &'a str, name: &str) -> Option<&'a str> {
        let found = self.props.iter().find(|p| p.0 == name);
        found.map(|p| &xml[p.1.clone()])
    }

    /// Grid columns the table has: what `<w:tblGrid>` lists, or more when a row reaches further.
    fn logical_cols(&self) -> usize {
        let widest = self.rows.iter().map(|r| r.end() + r.grid_after);
        let widest = widest.max().unwrap_or(0);
        widest.max(self.cols.len())
    }

    /// `<w:tcW>` for grid columns `col..col + span`, when `<w:tblGrid>` has them all.
    fn tcw(&self, col: usize, span: usize) -> Option<String> {
        self.cols.get(col..col + span)?;
        Some(tcw_xml(sum(&self.cols, col..col + span)))
    }
}

/// Reads the direct rows and cells of the table at `path`.
fn scan_table(xml: &str, part: &str, root: EditRoot, path: &str) -> Result<Grid, DocxError> {
    let found = scan_grid(
        xml,
        part,
        Some(root),
        |mark, _| matches!(mark, Mark::Table(found) if found == path),
    )?;
    let grid = found.ok_or_else(|| DocxError::TargetNotFound(path.to_string()))?;
    if root != EditRoot::Body {
        crate::sdt::guard_block_edit(xml, part, root, path, &(grid.open_end..grid.open_end))?;
    }
    Ok(grid)
}

/// Reads the direct rows and cells of the first table `wanted` picks by its path mark or by
/// where its start tag starts.
fn scan_grid(
    xml: &str,
    part: &str,
    root: Option<EditRoot>,
    wanted: impl Fn(&Mark, usize) -> bool,
) -> Result<Option<Grid>, DocxError> {
    let (mut reader, mut tracker) = (xml_reader(xml), root.unwrap_or_default().tracker());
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
                if let Some(root) = root.filter(|_| tracker.depth == 0) {
                    root.validate(ns, e, part)?;
                }
                let mark = tracker.open(ns, local.as_ref());
                if base.is_some() {
                    let at: Vec<&str> = names.iter().map(String::as_str).collect();
                    grid.scan_grid(&at, name, e, span.clone());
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
        target @ (DocTarget::Table { .. }
        | DocTarget::Story {
            target: StoryTarget::Table { .. },
            ..
        }) => Ok(target.to_path_string()),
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

/// The set a tri-state `change` makes of the property `name`: none to keep it, an empty one to
/// clear it.
fn change<T>(
    name: &'static str,
    change: Option<&PropChange<T>>,
    xml: impl FnOnce(&T) -> Result<String, DocxError>,
) -> Result<Option<(&'static str, String)>, DocxError> {
    Ok(match change {
        None | Some(PropChange::Keep) => None,
        Some(PropChange::Clear) => Some((name, String::new())),
        Some(PropChange::Set(value)) => Some((name, xml(value)?)),
    })
}

fn shd_xml(color: &str) -> Result<String, DocxError> {
    match hex_color(color) {
        Some(rgb) => Ok(format!(
            r#"<w:shd w:val="clear" w:color="auto" w:fill="{rgb}"/>"#
        )),
        None => invalid(format!("shading {color:?} is not 6 hex digits")),
    }
}

/// `old` (a `<w:tcBorders>` / `<w:tblBorders>` named `tag`) with the edges `borders` names.
fn borders_xml(old: Option<&str>, tag: &str, borders: &CellBorders) -> Result<String, DocxError> {
    let edges = [
        ("top", &borders.top),
        ("left", &borders.left),
        ("bottom", &borders.bottom),
        ("right", &borders.right),
        ("insideH", &borders.inside_h),
        ("insideV", &borders.inside_v),
    ];
    let mut sets = Vec::new();
    for (edge, spec) in edges {
        if let Some(spec) = spec {
            sets.push((edge, border_xml(edge, spec)?));
        }
    }
    Ok(splice_props_container(old, tag, BORDERS_ORDER, &sets))
}

/// `old` (a `<w:tcMar>` / `<w:tblCellMar>` named `tag`) with the sides `margins` names.
fn margins_xml(old: Option<&str>, tag: &str, margins: &CellMargins) -> String {
    let sides = [
        ("top", "", margins.top),
        ("left", "start", margins.left),
        ("bottom", "", margins.bottom),
        ("right", "end", margins.right),
    ];
    let mut sets = Vec::new();
    for (side, alias, width) in sides {
        if let Some(w) = width {
            sets.push((side, format!(r#"<w:{side} w:w="{w}" w:type="dxa"/>"#)));
            sets.push((alias, String::new()));
        }
    }
    sets.retain(|s| !s.0.is_empty());
    splice_props_container(old, tag, BORDERS_ORDER, &sets)
}

pub(crate) fn apply_style_cell(
    batch: &mut Batch<'_>,
    xml: &str,
    edit: &DocEdit,
) -> Result<String, DocxError> {
    let DocEdit::TableStyleCell {
        cell_path,
        shading,
        v_align,
        borders,
        margins,
        text_direction,
        no_wrap,
    } = edit
    else {
        return Ok(xml.to_string());
    };
    let target = DocTarget::parse(cell_path)?;
    let path = target.to_path_string();
    let steps = match target {
        DocTarget::Cell { steps }
        | DocTarget::Story {
            target: StoryTarget::Cell { steps },
            ..
        } => steps,
        _ => return invalid(format!("{cell_path}: not a table cell path")),
    };
    let Some(at) = steps.last() else {
        return invalid(format!("{cell_path}: not a table cell path"));
    };
    let table = path.rsplitn(3, '/').last().unwrap_or_default();
    let grid = scan_table(xml, &batch.part, batch.root, table)?;
    let row = grid.rows.get(at.row - 1);
    let cell = row
        .and_then(|r| r.cells.get(at.col - 1))
        .ok_or_else(|| DocxError::TargetNotFound(cell_path.to_string()))?;

    let old = |name: &str| {
        let found = cell.props.iter().find(|p| p.0 == name);
        found.map(|p| &xml[p.1.clone()])
    };
    let mut sets: Vec<(&str, String)> = Vec::new();
    sets.extend(change("shd", Some(shading), |c| shd_xml(c))?);
    sets.extend(change("vAlign", Some(v_align), |v| {
        let v = match v {
            CellVAlign::Top => "top",
            CellVAlign::Center => "center",
            CellVAlign::Bottom => "bottom",
        };
        Ok(format!(r#"<w:vAlign w:val="{v}"/>"#))
    })?);
    if let Some(b) = borders {
        let new = borders_xml(old("tcBorders"), "w:tcBorders", b)?;
        if !new.is_empty() {
            sets.push(("tcBorders", new));
        }
    }
    sets.extend(change("tcMar", margins.as_ref(), |m| {
        Ok(margins_xml(old("tcMar"), "w:tcMar", m))
    })?);
    sets.extend(change("textDirection", text_direction.as_ref(), |d| {
        let d = match d {
            TextDirection::LrTb => "lrTb",
            TextDirection::TbRl => "tbRl",
            TextDirection::BtLr => "btLr",
        };
        Ok(format!(r#"<w:textDirection w:val="{d}"/>"#))
    })?);
    sets.extend(no_wrap.map(|on| on_off("noWrap", on)));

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
    let grid = scan_table(xml, &batch.part, batch.root, &path)?;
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
    height: Option<&PropChange<RowHeight>>,
) -> Result<String, DocxError> {
    let path = table_target(table_path)?;
    let grid = scan_table(xml, &batch.part, batch.root, &path)?;
    let Some(tr) = row.checked_sub(1).and_then(|r| grid.rows.get(r)) else {
        let rows = grid.rows.len();
        return invalid(format!("{path}: no row {row}, the table has {rows}"));
    };
    let flags = [("cantSplit", cant_split), ("tblHeader", tbl_header)];
    let mut sets: Vec<(&str, String)> = flags
        .into_iter()
        .filter_map(|(name, on)| Some(on_off(name, on?)))
        .collect();
    sets.extend(change("trHeight", height, |h| {
        let rule = match h.rule {
            RowHeightRule::Auto => "auto",
            RowHeightRule::AtLeast => "atLeast",
            RowHeightRule::Exact => "exact",
        };
        let val = h.val_twips;
        Ok(format!(r#"<w:trHeight w:val="{val}" w:hRule="{rule}"/>"#))
    })?);
    let old = tr.trpr.clone().map(|t| &xml[t]);
    let new = splice_props_container(old, "w:trPr", TRPR_ORDER, &sets);
    let at = tr.trpr.clone().unwrap_or(tr.props_at..tr.props_at);
    Ok(splice(xml, vec![(at, new)]))
}

pub(crate) fn apply_table_props(
    batch: &mut Batch<'_>,
    xml: &str,
    edit: &DocEdit,
) -> Result<String, DocxError> {
    let DocEdit::SetTableProps {
        table_path,
        tbl_style,
        tbl_look,
        borders,
        shading,
        align,
        indent_dxa,
        cell_margins,
        layout_fixed,
    } = edit
    else {
        return Ok(xml.to_string());
    };
    let path = table_target(table_path)?;
    let grid = scan_table(xml, &batch.part, batch.root, &path)?;
    let resolved_style = match tbl_style.as_ref() {
        Some(PropChange::Set(id)) => Some(PropChange::Set(
            crate::styles_edit::ensure_built_in_table_style(batch, id)?,
        )),
        Some(PropChange::Clear) => Some(PropChange::Clear),
        Some(PropChange::Keep) => Some(PropChange::Keep),
        None => None,
    };
    let mut sets: Vec<(&str, String)> = Vec::new();
    sets.extend(change("tblStyle", resolved_style.as_ref(), |id| {
        Ok(format!(r#"<w:tblStyle w:val="{}"/>"#, escape(id.as_str())))
    })?);
    sets.extend(change("jc", align.as_ref(), |a| {
        let val = match a {
            ParagraphAlign::Left => "left",
            ParagraphAlign::Center => "center",
            ParagraphAlign::Right => "right",
            ParagraphAlign::Justify => return invalid(format!("{path}: a table is not justified")),
        };
        Ok(format!(r#"<w:jc w:val="{val}"/>"#))
    })?);
    sets.extend(change("tblInd", indent_dxa.as_ref(), |w| {
        Ok(format!(r#"<w:tblInd w:w="{w}" w:type="dxa"/>"#))
    })?);
    sets.extend(change("tblBorders", borders.as_ref(), |b| {
        borders_xml(grid.prop(xml, "tblBorders"), "w:tblBorders", b)
    })?);
    sets.extend(change("shd", shading.as_ref(), |c| shd_xml(c))?);
    if let Some(fixed) = layout_fixed {
        let kind = if *fixed { "fixed" } else { "autofit" };
        sets.push(("tblLayout", format!(r#"<w:tblLayout w:type="{kind}"/>"#)));
    }
    sets.extend(change("tblCellMar", cell_margins.as_ref(), |m| {
        Ok(margins_xml(grid.prop(xml, "tblCellMar"), "w:tblCellMar", m))
    })?);
    if let Some(look) = tbl_look {
        let flags = [
            ("firstRow", look.first_row, 0x20),
            ("lastRow", look.last_row, 0x40),
            ("firstColumn", look.first_column, 0x80),
            ("lastColumn", look.last_column, 0x100),
            ("noHBand", look.no_h_band, 0x200),
            ("noVBand", look.no_v_band, 0x400),
        ];
        let bits: u32 = flags.iter().filter(|f| f.1).map(|f| f.2).sum();
        let attrs: String = flags
            .iter()
            .map(|(name, on, _)| format!(r#" w:{name}="{}""#, u8::from(*on)))
            .collect();
        sets.push((
            "tblLook",
            format!(r#"<w:tblLook w:val="{bits:04X}"{attrs}/>"#),
        ));
    }
    let old = grid.tblpr.clone().map(|t| &xml[t]);
    let new = splice_props_container(old, "w:tblPr", TBLPR_ORDER, &sets);
    let at = grid.tblpr.clone().unwrap_or(grid.open_end..grid.open_end);
    Ok(splice(xml, vec![(at, new)]))
}

/// The direct formatting of the table at `table_path`, its rows and its cells.
pub(crate) fn table_format(
    xml: &str,
    part: &str,
    table_path: &str,
) -> Result<TableFormat, DocxError> {
    Ok(scan_table(xml, part, EditRoot::Body, &table_target(table_path)?)?.format)
}

/// [`table_format`] of every table of the body, nested ones included, by path, in one pass: each
/// element goes to the innermost open table only, so a nested table's rows stay out of the
/// table that holds it.
pub(crate) fn all_table_formats(
    xml: &str,
    part: &str,
) -> Result<HashMap<String, TableFormat>, DocxError> {
    let root = EditRoot::Body;
    let (mut reader, mut tracker) = (xml_reader(xml), root.tracker());
    // path, depth, grid and open element names of each open table
    let mut stack: Vec<(String, usize, Grid, Vec<String>)> = Vec::new();
    let mut out = HashMap::new();
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let span = start..reader.buffer_position() as usize;
        let closes = match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let name = if ns == Ns::W { local.as_ref() } else { "" };
                if tracker.depth == 0 {
                    root.validate(ns, e, part)?;
                }
                match tracker.open(ns, local.as_ref()) {
                    Mark::Table(path) => {
                        let grid = Grid {
                            open_end: span.end,
                            ..Grid::default()
                        };
                        stack.push((path, tracker.depth, grid, Vec::new()));
                    }
                    _ => {
                        if let Some((_, _, grid, names)) = stack.last_mut() {
                            let at: Vec<&str> = names.iter().map(String::as_str).collect();
                            grid.scan_grid(&at, name, e, span.clone());
                            names.push(name.to_string());
                        }
                    }
                }
                matches!(event, Event::Empty(_))
            }
            Event::End(_) => true,
            Event::Eof => return Ok(out),
            _ => false,
        };
        if closes {
            match stack.last_mut() {
                Some((_, depth, ..)) if *depth == tracker.depth => {
                    let (path, _, grid, _) = stack.pop().expect("the open table");
                    out.insert(path, grid.format);
                }
                Some((_, _, grid, names)) => {
                    if let Some(name) = names.pop() {
                        let at: Vec<&str> = names.iter().map(String::as_str).collect();
                        grid.end(&at, &name, span);
                    }
                }
                None => {}
            }
            tracker.close();
        }
    }
}

pub(crate) fn apply_add_col(
    batch: &mut Batch<'_>,
    xml: &str,
    table_path: &str,
    at_col: Option<usize>,
) -> Result<String, DocxError> {
    let path = canonical(table_path)?;
    let grid = scan_table(xml, &batch.part, batch.root, &path)?;
    let count = grid.columns(&path)?;
    let at_col = at_col.unwrap_or(count + 1);
    if !(1..=count + 1).contains(&at_col) {
        return invalid(format!("{path}: column {at_col} is not 1..={}", count + 1));
    }
    let at = at_col - 1;
    let widths = widths(grid.width(), count + 1);
    // the new cells go in after the cell edits: one may start where an edited cell starts
    let (mut edits, mut cells) = (vec![grid.set_grid(&widths)], Vec::new());
    for row in &grid.rows {
        let across = |c: &Tc| c.col < at && c.covers(at);
        for cell in &row.cells {
            let col = cell.col + usize::from(cell.col >= at);
            let span = cell.grid_span + usize::from(across(cell));
            let mut sets = vec![("tcW", tcw_xml(sum(&widths, col..col + span)))];
            if across(cell) {
                sets.push(("gridSpan", span_xml(span)));
            }
            edits.push(cell.set_props(xml, &sets));
        }
        let (mut before, mut after) = (row.grid_before, row.grid_after);
        let left = row.cells.iter().rfind(|c| c.col + c.grid_span <= at);
        let right = row.cells.iter().find(|c| c.col >= at);
        if row.cells.iter().any(across) {
        } else if before > 0 && at <= before {
            before += 1;
        } else if after > 0 && at >= row.end() {
            after += 1;
        } else if let Some(like) = left.or(right) {
            let props = format!("{}{}", tcw_xml(widths[at]), like.look(xml));
            let to = left.map_or(like.span.start, |c| c.span.end);
            cells.push((to..to, fresh_tc(&props, "")));
        }
        let end = row.end() + usize::from(after == row.grid_after);
        edits.extend(row.set_skips(xml, (before, after), end, &widths));
    }
    edits.extend(cells);
    Ok(splice(xml, edits))
}

pub(crate) fn apply_delete_col(
    batch: &mut Batch<'_>,
    xml: &str,
    table_path: &str,
    col: usize,
) -> Result<String, DocxError> {
    let path = canonical(table_path)?;
    let grid = scan_table(xml, &batch.part, batch.root, &path)?;
    let count = grid.columns(&path)?;
    if !(1..=count).contains(&col) {
        return invalid(format!("{path}: column {col} is not 1..={count}"));
    }
    if count == 1 {
        return batch.remove_table(xml, &path);
    }
    let at = col - 1;
    let widths = widths(grid.width(), count - 1);
    let (mut edits, mut removed, mut rows_left) = (vec![grid.set_grid(&widths)], Vec::new(), 0);
    for row in &grid.rows {
        let hit = row.cells.iter().position(|c| c.covers(at));
        // a cell that is only in this column goes, and the row with its last cell
        let cut = hit.filter(|i| row.cells[*i].grid_span == 1);
        if cut.is_some() && row.cells.len() == 1 {
            removed.push(row.span.clone());
            continue;
        }
        rows_left += 1;
        for (i, cell) in row.cells.iter().enumerate() {
            if Some(i) == cut {
                removed.push(cell.span.clone());
                continue;
            }
            let col = cell.col - usize::from(cell.col > at);
            let span = cell.grid_span - usize::from(Some(i) == hit);
            let mut sets = vec![("tcW", tcw_xml(sum(&widths, col..col + span)))];
            if Some(i) == hit {
                sets.push(("gridSpan", span_xml(span)));
            }
            edits.push(cell.set_props(xml, &sets));
        }
        let before = row.grid_before - usize::from(at < row.grid_before);
        let skipped = hit.is_none() && at >= row.end() && row.grid_after > 0;
        let after = row.grid_after - usize::from(skipped);
        let end = row.end() - usize::from(at < row.end());
        edits.extend(row.set_skips(xml, (before, after), end, &widths));
    }
    if rows_left == 0 {
        return batch.remove_table(xml, &path);
    }
    crate::orphan_gc::record_spans(batch, xml, &removed)?;
    edits.extend(removed.into_iter().map(|span| (span, String::new())));
    Ok(splice(xml, edits))
}

/// The splice that puts a `<w:del/>` of this batch into the row's `<w:trPr>`; none for a row
/// that is a pending deletion already.
fn mark_row_deleted(
    batch: &mut Batch<'_>,
    xml: &str,
    tr: &Tr,
) -> Result<Option<(Range<usize>, String)>, DocxError> {
    if tr.deleted {
        return Ok(None);
    }
    let old = tr.trpr.clone().map(|t| &xml[t]);
    let del = [("del", batch.mark("del")?)];
    let new = splice_props_container(old, "w:trPr", TRPR_ORDER, &del);
    Ok(Some((
        tr.trpr.clone().unwrap_or(tr.props_at..tr.props_at),
        new,
    )))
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
    let grid = scan_table(xml, &batch.part, batch.root, &path)?;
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
        .filter_map(|tr| mark_row_deleted(batch, xml, tr).transpose());
    Ok(splice(xml, marks.collect::<Result<_, _>>()?))
}

/// The splices that keep vertical merges whole once the rows starting at `gone` leave the table
/// starting at `table`: a merge that started in one of them starts in the first row left below.
pub(crate) fn promote_vmerge(
    xml: &str,
    part: &str,
    table: usize,
    gone: &[usize],
) -> Result<Vec<(Range<usize>, String)>, DocxError> {
    let grid = scan_grid(xml, part, None, |_, at| at == table)?.unwrap_or_default();
    // grid columns of the merges whose start went with the rows right above
    let (mut edits, mut heads) = (Vec::new(), Vec::<usize>::new());
    for row in &grid.rows {
        let gone = gone.contains(&row.span.start);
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
    let grid = scan_table(xml, &batch.part, batch.root, &path)?;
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
    let grid = scan_table(xml, &batch.part, batch.root, &path)?;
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
