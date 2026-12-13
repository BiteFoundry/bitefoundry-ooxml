//! Word MS-OI29500 `tblLook` / `cnfStyle` / `tblStylePr` table style resolution into rendering-only
//! [`crate::types::TableCellResolvedStyle`].

use crate::edit::EditRoot;
use crate::reader::{attr, hex_color, next, related_part, xml_reader, Mark, Ns};
use crate::table_ops::{parse_margin, Grid};
use crate::theme::Theme;
use crate::types::{
    BodyBlock, BorderSpec, CellBorders, CellMargins, CellVAlign, DocxError, ParagraphAlign,
    ParagraphIndent, ParagraphSpacing, TableCellResolvedStyle, TableData, TableFormat,
};
use bitefoundry_opc::OpcPackage;
use quick_xml::events::{BytesStart, Event};
use std::collections::{BTreeMap, HashMap, HashSet};

/// Conditional formats by `cnfStyle` bit position (ECMA-376 `ST_Cnf`), then `wholeTable`.
const LAYERS: [&str; 13] = [
    "firstRow",
    "lastRow",
    "firstCol",
    "lastCol",
    "band1Vert",
    "band2Vert",
    "band1Horz",
    "band2Horz",
    "neCell",
    "nwCell",
    "seCell",
    "swCell",
    "wholeTable",
];
const WHOLE: usize = 12;
/// Named `cnfStyle` attributes, in the bit order of [`LAYERS`].
const CNF_ATTRS: [&str; 12] = [
    "firstRow",
    "lastRow",
    "firstColumn",
    "lastColumn",
    "oddVBand",
    "evenVBand",
    "oddHBand",
    "evenHBand",
    "firstRowLastColumn",
    "firstRowFirstColumn",
    "lastRowLastColumn",
    "lastRowFirstColumn",
];
/// `cnfStyle` bits a row decides: first row, last row and the horizontal bands.
const ROW_BITS: u16 = 0b1100_0011;
/// Conditional layers from lowest to highest precedence (after `wholeTable`).
const ORDER: [usize; 12] = [7, 6, 5, 4, 3, 2, 1, 0, 10, 11, 8, 9];
const LOOK_ATTRS: [(&str, u16); 6] = [
    ("firstRow", 0x20),
    ("lastRow", 0x40),
    ("firstColumn", 0x80),
    ("lastColumn", 0x100),
    ("noHBand", 0x200),
    ("noVBand", 0x400),
];
/// `tblLook` of a styled table that has none: first row, first column, no vertical bands.
const DEFAULT_LOOK: u16 = 0x04A0;

/// Formatting written by one layer; `None` means "inherit".
#[derive(Clone, Default)]
struct Props {
    margins: Option<CellMargins>,
    para: CellPara,
    /// `Some(None)` clears the fill of lower layers
    shading: Option<Option<String>>,
    v_align: Option<CellVAlign>,
    borders: CellBorders,
    bold: Option<bool>,
    italic: Option<bool>,
    color: Option<String>,
    font: Option<String>,
    size: Option<u16>,
}

#[derive(Clone, Default)]
struct CellPara {
    align: Option<ParagraphAlign>,
    spacing: ParagraphSpacing,
    indent: ParagraphIndent,
    before_lines: Option<i32>,
    after_lines: Option<i32>,
    contextual_spacing: Option<bool>,
    snap_to_grid: Option<bool>,
}

impl CellPara {
    fn read(&mut self, name: &str, e: &BytesStart) {
        fn num<T: std::str::FromStr>(e: &BytesStart, name: &str) -> Option<T> {
            attr(e, name)?.parse().ok()
        }
        let val = || attr(e, "val");
        match name {
            "spacing" => {
                self.before_lines = num(e, "beforeLines");
                self.after_lines = num(e, "afterLines");
                self.spacing.before_twips = num(e, "before");
                self.spacing.after_twips = num(e, "after");
                if let Some(line) = num(e, "line") {
                    self.spacing.line = Some(line);
                    self.spacing.line_rule =
                        Some(attr(e, "lineRule").unwrap_or_else(|| "auto".into()));
                }
            }
            "ind" => {
                self.indent.left_twips = num(e, "left").or_else(|| num(e, "start"));
                self.indent.right_twips = num(e, "right").or_else(|| num(e, "end"));
                self.indent.first_line_twips = num(e, "firstLine");
                self.indent.hanging_twips = num(e, "hanging");
            }
            "jc" => {
                self.align = Some(match val().as_deref() {
                    Some("center") => ParagraphAlign::Center,
                    Some("right" | "end") => ParagraphAlign::Right,
                    Some("both" | "distribute") => ParagraphAlign::Justify,
                    _ => ParagraphAlign::Left,
                })
            }
            "contextualSpacing" => self.contextual_spacing = Some(on(val().as_deref())),
            "snapToGrid" => self.snap_to_grid = Some(on(val().as_deref())),
            _ => {}
        }
    }

    fn merge(&mut self, other: &Self) {
        lay(&mut self.align, &other.align);
        lay(&mut self.before_lines, &other.before_lines);
        lay(&mut self.after_lines, &other.after_lines);
        lay(&mut self.contextual_spacing, &other.contextual_spacing);
        lay(&mut self.snap_to_grid, &other.snap_to_grid);
        let (s, src) = (&mut self.spacing, &other.spacing);
        lay(&mut s.before_twips, &src.before_twips);
        lay(&mut s.after_twips, &src.after_twips);
        if src.line.is_some() {
            (s.line, s.line_rule) = (src.line, src.line_rule.clone());
        }
        let (i, src) = (&mut self.indent, &other.indent);
        lay(&mut i.left_twips, &src.left_twips);
        lay(&mut i.right_twips, &src.right_twips);
        if src.first_line_twips.is_some() || src.hanging_twips.is_some() {
            (i.first_line_twips, i.hanging_twips) = (src.first_line_twips, src.hanging_twips);
        }
    }
}

fn lay<T: Clone>(dst: &mut Option<T>, src: &Option<T>) {
    if src.is_some() {
        dst.clone_from(src);
    }
}

fn lay_borders(dst: &mut CellBorders, src: &CellBorders) {
    lay(&mut dst.top, &src.top);
    lay(&mut dst.bottom, &src.bottom);
    lay(&mut dst.left, &src.left);
    lay(&mut dst.right, &src.right);
    lay(&mut dst.inside_h, &src.inside_h);
    lay(&mut dst.inside_v, &src.inside_v);
}

/// The four edges one cell gets from a region's `borders`; `outer` tells which of the cell's
/// top, bottom, left and right edges lie on the region's outline.
fn place(borders: &CellBorders, outer: [bool; 4]) -> CellBorders {
    let pick = |outer: bool, edge: &Option<BorderSpec>, inside: &Option<BorderSpec>| {
        if outer { edge } else { inside }.clone()
    };
    CellBorders {
        top: pick(outer[0], &borders.top, &borders.inside_h),
        bottom: pick(outer[1], &borders.bottom, &borders.inside_h),
        left: pick(outer[2], &borders.left, &borders.inside_v),
        right: pick(outer[3], &borders.right, &borders.inside_v),
        ..CellBorders::default()
    }
}

/// The outline of conditional `layer` around a cell whose table-outline edges are `edge`.
fn outline(layer: usize, edge: [bool; 4]) -> [bool; 4] {
    match layer {
        0 | 1 | 6 | 7 => [true, true, edge[2], edge[3]],
        2..=5 => [edge[0], edge[1], true, true],
        WHOLE => edge,
        _ => [true; 4],
    }
}

impl Props {
    fn merge_margins(&mut self, margins: &Option<CellMargins>) {
        if let Some(src) = margins {
            let dst = self.margins.get_or_insert_with(CellMargins::default);
            lay(&mut dst.top, &src.top);
            lay(&mut dst.bottom, &src.bottom);
            lay(&mut dst.left, &src.left);
            lay(&mut dst.right, &src.right);
        }
    }

    /// Overlays `other`, taking its borders from `borders`.
    fn merge(&mut self, other: &Props, borders: &CellBorders) {
        self.merge_margins(&other.margins);
        self.para.merge(&other.para);
        lay(&mut self.shading, &other.shading);
        lay(&mut self.v_align, &other.v_align);
        lay_borders(&mut self.borders, borders);
        lay(&mut self.bold, &other.bold);
        lay(&mut self.italic, &other.italic);
        lay(&mut self.color, &other.color);
        lay(&mut self.font, &other.font);
        lay(&mut self.size, &other.size);
    }

    fn finish(self) -> Option<Box<TableCellResolvedStyle>> {
        let p = self.para;
        let style = TableCellResolvedStyle {
            cell_margins: self.margins,
            align: p.align,
            spacing: Some(p.spacing).filter(|s| *s != ParagraphSpacing::default()),
            indent: Some(p.indent).filter(|i| *i != ParagraphIndent::default()),
            before_lines: p.before_lines,
            after_lines: p.after_lines,
            contextual_spacing: p.contextual_spacing,
            snap_to_grid: p.snap_to_grid,
            shading: self.shading.flatten(),
            borders: Some(self.borders).filter(|b| *b != CellBorders::default()),
            v_align: self.v_align,
            bold: self.bold,
            italic: self.italic,
            color: self.color,
            font: self.font,
            font_size_half_pt: self.size,
        };
        (style != TableCellResolvedStyle::default()).then(|| Box::new(style))
    }
}

fn on(v: Option<&str>) -> bool {
    !matches!(v, Some("0" | "false" | "off"))
}

const THEME_FILL: [&str; 3] = ["themeFill", "themeFillTint", "themeFillShade"];
const THEME_COLOR: [&str; 3] = ["themeColor", "themeTint", "themeShade"];

/// A `<w:shd>`: its theme fill or hex fill, or `Some(None)` for an explicit `auto` fill.
fn shading(e: &BytesStart, theme: &Theme) -> Option<Option<String>> {
    if let Some(themed) = theme.themed(e, THEME_FILL) {
        return Some(Some(themed));
    }
    let fill = attr(e, "fill")?;
    match hex_color(&fill) {
        Some(hex) => Some(Some(hex)),
        None => fill.eq_ignore_ascii_case("auto").then_some(None),
    }
}

fn set_edge(borders: &mut CellBorders, local: &str, e: &BytesStart, theme: &Theme) {
    let slot = match local {
        "top" => &mut borders.top,
        "bottom" => &mut borders.bottom,
        "left" | "start" => &mut borders.left,
        "right" | "end" => &mut borders.right,
        "insideH" => &mut borders.inside_h,
        "insideV" => &mut borders.inside_v,
        _ => return,
    };
    let Some(style) = attr(e, "val") else { return };
    let color = attr(e, "color").and_then(|c| match c.eq_ignore_ascii_case("auto") {
        true => Some("auto".to_string()),
        false => hex_color(&c),
    });
    let color = theme.themed(e, THEME_COLOR).or(color);
    *slot = Some(BorderSpec {
        style,
        size_eighths_pt: attr(e, "sz").and_then(|v| v.parse().ok()),
        color,
    });
}

/// `bits` with every present on/off attribute of `flags` overriding its bit.
fn named<'a>(e: &BytesStart, mut bits: u16, flags: impl Iterator<Item = (&'a str, u16)>) -> u16 {
    for (name, bit) in flags {
        match attr(e, name).map(|v| on(Some(&v))) {
            Some(true) => bits |= bit,
            Some(false) => bits &= !bit,
            None => {}
        }
    }
    bits
}

fn look(e: &BytesStart) -> u16 {
    let val = attr(e, "val").and_then(|v| u16::from_str_radix(&v, 16).ok());
    named(e, val.unwrap_or(0), LOOK_ATTRS.into_iter())
}

fn cnf(e: &BytesStart) -> u16 {
    let val = attr(e, "val").unwrap_or_default();
    let ones = val.bytes().take(12).enumerate().filter(|(_, b)| *b == b'1');
    let bits = ones.fold(0, |mask, (i, _)| mask | 1 << i);
    named(
        e,
        bits,
        CNF_ATTRS.iter().zip(0..).map(|(n, i)| (*n, 1 << i)),
    )
}

#[derive(Clone, Default)]
pub(crate) struct Style {
    based_on: Option<String>,
    row_band: Option<usize>,
    col_band: Option<usize>,
    /// index into `layers` of the open `<w:tblStylePr>`
    cond: Option<usize>,
    layers: [Props; 13],
}

impl Style {
    /// Reads the element at `path` below `<w:style>`.
    fn read(&mut self, path: &[&str], e: &BytesStart, theme: &Theme) {
        let (layer, path) = match path {
            ["tblStylePr"] => {
                self.cond = attr(e, "type").and_then(|t| LAYERS.iter().position(|n| *n == t));
                return;
            }
            ["tblStylePr", rest @ ..] => match self.cond {
                Some(layer) => (layer, rest),
                None => return,
            },
            _ => (WHOLE, path),
        };
        let val = attr(e, "val");
        let props = &mut self.layers[layer];
        match path {
            ["basedOn"] => self.based_on = val,
            ["tblPr", "tblCellMar", side] | ["tcPr", "tcMar", side] => {
                parse_margin(&mut props.margins, side, e)
            }
            ["pPr", name] => props.para.read(name, e),
            ["tblPr", "tblStyleRowBandSize"] => self.row_band = val.and_then(|v| v.parse().ok()),
            ["tblPr", "tblStyleColBandSize"] => self.col_band = val.and_then(|v| v.parse().ok()),
            ["tblPr" | "tcPr", "shd"] => lay(&mut props.shading, &shading(e, theme)),
            ["tblPr", "tblBorders", edge] | ["tcPr", "tcBorders", edge] => {
                set_edge(&mut props.borders, edge, e, theme)
            }
            ["tcPr", "vAlign"] => match val.as_deref() {
                Some("top") => props.v_align = Some(CellVAlign::Top),
                Some("center") => props.v_align = Some(CellVAlign::Center),
                Some("bottom") => props.v_align = Some(CellVAlign::Bottom),
                _ => {}
            },
            ["rPr", "b"] => props.bold = Some(on(val.as_deref())),
            ["rPr", "i"] => props.italic = Some(on(val.as_deref())),
            ["rPr", "color"] => {
                let themed = theme.themed(e, THEME_COLOR);
                lay(
                    &mut props.color,
                    &themed.or_else(|| val.and_then(|v| hex_color(&v))),
                );
            }
            ["rPr", "rFonts"] => {
                let themed = ["asciiTheme", "hAnsiTheme", "eastAsiaTheme"]
                    .iter()
                    .find_map(|a| theme.font(&attr(e, a)?));
                let plain = || {
                    let mut names = ["ascii", "hAnsi", "eastAsia"].iter();
                    names.find_map(|a| attr(e, a))
                };
                lay(&mut props.font, &themed.or_else(plain));
            }
            ["rPr", "sz"] => lay(&mut props.size, &val.and_then(|v| v.parse().ok())),
            _ => {}
        }
    }
}

/// Every `<w:style w:type="table">` of the styles part, by style id.
fn parse_styles(part: &str, xml: &str, theme: &Theme) -> Result<HashMap<String, Style>, DocxError> {
    let mut reader = xml_reader(xml);
    let (mut styles, mut names) = (HashMap::new(), Vec::<String>::new());
    let mut open: Option<(String, Style)> = None;
    loop {
        let (ns, event) = next(&mut reader, part)?;
        let closed = match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let local: &str = local.as_ref();
                names.push(if ns == Ns::W { local } else { "" }.to_string());
                if names.len() == 2 {
                    let table = ns == Ns::W
                        && local == "style"
                        && attr(e, "type").as_deref() == Some("table");
                    open = attr(e, "styleId")
                        .filter(|_| table)
                        .map(|id| (id, Style::default()));
                } else if let Some((_, style)) = open.as_mut().filter(|_| names.len() > 2) {
                    let path: Vec<&str> = names[2..].iter().map(String::as_str).collect();
                    style.read(&path, e, theme);
                }
                matches!(event, Event::Empty(_))
            }
            Event::End(_) => true,
            Event::Eof => return Ok(styles),
            _ => false,
        };
        if closed {
            names.pop();
            if names.len() == 1 {
                styles.extend(open.take());
            }
        }
    }
}

/// Style `id` with everything it inherits through `basedOn`, base first.
fn flatten(styles: &HashMap<String, Style>, id: &str) -> Style {
    let (mut chain, mut seen, mut id) = (Vec::new(), HashSet::new(), Some(id));
    while let Some(style) = id.filter(|i| seen.insert(*i)).and_then(|i| styles.get(i)) {
        chain.push(style);
        id = style.based_on.as_deref();
    }
    let mut flat = Style::default();
    for style in chain.into_iter().rev() {
        flat.row_band = style.row_band.or(flat.row_band);
        flat.col_band = style.col_band.or(flat.col_band);
        for (dst, src) in flat.layers.iter_mut().zip(&style.layers) {
            dst.merge(src, &src.borders);
        }
    }
    flat
}

/// Direct properties in one story, keyed by the same paths as its blocks.
#[derive(Default)]
struct Scan {
    formats: BTreeMap<String, TableFormat>,
    paragraphs: HashMap<String, CellPara>,
    /// `tblLook` bits by table path
    look: HashMap<String, u16>,
    /// `cnfStyle` bits by cell path and by row path (`<table>/tr[N]`)
    cnf: HashMap<String, u16>,
    /// cells whose own `<w:shd>` has an `auto` fill
    cleared: HashSet<String>,
}

fn scan(part: &str, xml: &str, theme: &Theme, root: EditRoot) -> Result<Scan, DocxError> {
    let mut reader = xml_reader(xml);
    let (mut out, mut tracker) = (Scan::default(), root.tracker());
    let mut parents = Vec::<String>::new();
    // Open tables hold the path, depth, row count, latest row depth and direct grid.
    let mut tables = Vec::<(String, usize, usize, usize, Grid)>::new();
    let mut para = None;
    let mut cells = Vec::<(String, usize)>::new();
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let closed = match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let local: &str = local.as_ref();
                let mark = tracker.open(ns, local);
                let depth = tracker.depth;
                match mark {
                    Mark::Table(path) => tables.push((path, depth, 0, 0, Grid::default())),
                    Mark::Para(path) if !cells.is_empty() => para = Some((path, depth)),
                    Mark::Row => {
                        if let Some(table) = tables.last_mut() {
                            (table.2, table.3) = (table.2 + 1, depth);
                        }
                    }
                    Mark::Cell(path) => cells.push((path, depth)),
                    _ => {}
                }
                let name = if ns == Ns::W { local } else { "" };
                let active = tables.last_mut().filter(|t| t.1 < depth && para.is_none());
                if let Some((_, base, _, _, grid)) = active {
                    let at: Vec<_> = parents[*base..].iter().map(String::as_str).collect();
                    grid.scan_grid(&at, name, e, start..reader.buffer_position() as usize);
                }
                let parent = parents.last().map_or("", String::as_str);
                let (table, cell) = (tables.last(), cells.last());
                match (parent, local) {
                    _ if ns != Ns::W => {}
                    ("pPr", name) => {
                        if let Some((path, _)) = para.as_ref().filter(|p| p.1 + 2 == depth) {
                            out.paragraphs
                                .entry(path.clone())
                                .or_default()
                                .read(name, e);
                        }
                    }
                    ("tblPr", "tblLook") => {
                        if let Some(t) = table.filter(|t| t.1 + 2 == depth) {
                            out.look.insert(t.0.clone(), look(e));
                        }
                    }
                    ("trPr", "cnfStyle") => {
                        if let Some(t) = table.filter(|t| t.3 + 2 == depth) {
                            out.cnf.insert(format!("{}/tr[{}]", t.0, t.2), cnf(e));
                        }
                    }
                    ("tcPr", "cnfStyle") => {
                        if let Some(c) = cell.filter(|c| c.1 + 2 == depth) {
                            out.cnf.insert(c.0.clone(), cnf(e));
                        }
                    }
                    ("tcPr", "shd") => {
                        if let Some(c) = cell.filter(|c| c.1 + 2 == depth) {
                            if shading(e, theme) == Some(None) {
                                out.cleared.insert(c.0.clone());
                            }
                        }
                    }
                    _ => {}
                }
                parents.push(name.to_string());
                matches!(event, Event::Empty(_))
            }
            Event::End(_) => true,
            Event::Eof => return Ok(out),
            _ => false,
        };
        if closed {
            parents.pop();
            match tracker.close() {
                Mark::TableEnd => {
                    if let Some((path, _, _, _, grid)) = tables.pop() {
                        out.formats.insert(path, grid.format);
                    }
                }
                Mark::ParaEnd => para = None,
                Mark::CellEnd => drop(cells.pop()),
                _ => {}
            }
        }
    }
}

/// Conditional regions of the cell at row `r` spanning grid columns `c0..c1`, from `tblLook`.
fn auto_mask(look: u16, [r, rows]: [usize; 2], [c0, c1, cols]: [usize; 3], style: &Style) -> u16 {
    let has = |bit: u16| look & bit != 0;
    let (first_row, last_row) = (has(0x20) && r == 0, has(0x40) && r + 1 == rows);
    let (first_col, last_col) = (has(0x80) && c0 == 0, has(0x100) && c1 == cols);
    // 0 for an odd (`band1`) band, 1 for an even one
    let band = |at: usize, skipped: bool, size: Option<usize>| {
        (at - usize::from(skipped)) / size.unwrap_or(1).max(1) % 2
    };
    let mut mask = 0;
    let mut set = |on: bool, layer: usize| mask |= u16::from(on) << layer;
    set(first_row, 0);
    set(last_row, 1);
    set(first_col, 2);
    set(last_col, 3);
    if !(has(0x400) || first_col || last_col) {
        set(true, 4 + band(c0, has(0x80), style.col_band));
    }
    if !(has(0x200) || first_row || last_row) {
        set(true, 6 + band(r, has(0x20), style.row_band));
    }
    set(first_row && last_col, 8);
    set(first_row && first_col, 9);
    set(last_row && last_col, 10);
    set(last_row && first_col, 11);
    mask
}

fn resolve_table(table: &mut TableData, styles: &HashMap<String, Style>, scan: &Scan) {
    let format = &scan.formats[&table.path];
    let style = table.style.as_deref().map(|id| flatten(styles, id));
    let look = scan.look.get(&table.path).copied();
    let look = look.unwrap_or(DEFAULT_LOOK);
    let rows = table.rows.len();
    let widths = table.rows.iter().map(|row| {
        let spans = row.cells.iter().map(|c| usize::from(c.grid_span));
        usize::from(row.grid_before) + spans.sum::<usize>()
    });
    let cols = widths.max().unwrap_or(0).max(table.grid_cols_dxa.len());
    let table_borders = table.borders.clone().unwrap_or_default();
    for (r, row) in table.rows.iter_mut().enumerate() {
        let row_cnf = scan.cnf.get(&format!("{}/tr[{}]", table.path, r + 1));
        let mut c0 = usize::from(row.grid_before);
        for (c, cell) in row.cells.iter_mut().enumerate() {
            let c1 = c0 + usize::from(cell.grid_span);
            let edge = [r == 0, r + 1 == rows, c0 == 0, c1 == cols];
            let mut props = Props::default();
            if let Some(style) = &style {
                let auto = || auto_mask(look, [r, rows], [c0, c1, cols], style);
                let mask = match (scan.cnf.get(&cell.path), row_cnf) {
                    (Some(cell), row) => cell | row.copied().unwrap_or(0),
                    (None, Some(row)) => row | auto() & !ROW_BITS,
                    (None, None) => auto(),
                };
                let whole = &style.layers[WHOLE];
                props.merge(whole, &place(&whole.borders, edge));
                for layer in ORDER.into_iter().filter(|layer| mask & 1 << layer != 0) {
                    let cond = &style.layers[layer];
                    props.merge(cond, &place(&cond.borders, outline(layer, edge)));
                }
            }
            props.merge_margins(&format.cell_margins);
            props.merge_margins(&format.rows[r].cells[c].margins);
            // Multiple paragraphs keep their own overrides, never a sibling's.
            let mut paragraphs = cell.blocks.iter().filter_map(|b| match b {
                BodyBlock::Paragraph(p) => Some(p),
                BodyBlock::Table(_) => None,
            });
            if let (Some(p), None) = (paragraphs.next(), paragraphs.next()) {
                if let Some(direct) = scan.paragraphs.get(&p.path) {
                    props.para.merge(direct);
                }
            }
            lay_borders(&mut props.borders, &place(&table_borders, edge));
            if cell.shading.is_some() || scan.cleared.contains(&cell.path) {
                props.shading = Some(cell.shading.clone());
            }
            lay(&mut props.v_align, &cell.v_align);
            if let Some(borders) = &cell.borders {
                lay_borders(&mut props.borders, &place(borders, [true; 4]));
            }
            cell.resolved_style = props.finish();
            resolve_blocks(&mut cell.blocks, styles, scan);
            c0 = c1;
        }
    }
}

fn resolve_blocks(blocks: &mut [BodyBlock], styles: &HashMap<String, Style>, scan: &Scan) {
    for block in blocks {
        if let BodyBlock::Table(table) = block {
            resolve_table(table, styles, scan);
        }
    }
}

pub(crate) fn resolve_table_styles(
    package: &OpcPackage,
    main_part: &str,
    main_xml: &str,
    blocks: &mut [BodyBlock],
    theme: &Theme,
) -> Result<(), DocxError> {
    let styles = load_table_styles(package, main_part, theme)?;
    resolve_part(main_part, main_xml, EditRoot::Body, blocks, theme, &styles)?;
    Ok(())
}

pub(crate) fn load_table_styles(
    package: &OpcPackage,
    main_part: &str,
    theme: &Theme,
) -> Result<HashMap<String, Style>, DocxError> {
    match related_part(package, main_part, "/styles")? {
        Some(part) => parse_styles(&part, &package.read_part_xml_utf8(&part)?, theme),
        None => Ok(HashMap::new()),
    }
}

pub(crate) fn resolve_part(
    part: &str,
    xml: &str,
    root: EditRoot,
    blocks: &mut [BodyBlock],
    theme: &Theme,
    styles: &HashMap<String, Style>,
) -> Result<BTreeMap<String, TableFormat>, DocxError> {
    let scan = scan(part, xml, theme, root)?;
    resolve_blocks(blocks, styles, &scan);
    Ok(scan.formats)
}
