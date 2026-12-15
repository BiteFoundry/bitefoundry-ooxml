//! Physical DrawingML grids, including the cells covered by each merge.
use crate::{
    slide_ops::{append, nodes},
    table_styles_catalog::{builtin_table_style, style_key},
    text,
    theme::{parse_color, ColorMap, StyleMatrix, Theme, ThemeStyle},
    types::*,
    xml_util::*,
    WorkingParts,
};
use std::collections::BTreeMap;

impl Default for TableCell {
    fn default() -> Self {
        Self {
            grid_span: 1,
            row_span: 1,
            h_merge: false,
            v_merge: false,
            text: TextBody::default(),
            fill: FillSpec::Inherit,
            borders: BTreeMap::new(),
            mar_l_emu: None,
            mar_r_emu: None,
            mar_t_emu: None,
            mar_b_emu: None,
            anchor: None,
            anchor_ctr: None,
            vert: None,
            diag_tl_br: None,
            diag_bl_tr: None,
        }
    }
}
#[derive(Clone, Copy)]
struct Rect {
    r: usize,
    c: usize,
    h: usize,
    w: usize,
}
impl Rect {
    fn contains(self, r: usize, c: usize) -> bool {
        (self.r..self.r + self.h).contains(&r) && (self.c..self.c + self.w).contains(&c)
    }
    fn paint(self, t: &mut TableData) {
        for r in self.r..self.r + self.h {
            for c in self.c..self.c + self.w {
                let cell = &mut t.rows[r].cells[c];
                cell.h_merge = c != self.c;
                cell.v_merge = r != self.r;
                cell.row_span = if cell.v_merge { 1 } else { self.h as u32 };
                cell.grid_span = if cell.h_merge { 1 } else { self.w as u32 };
            }
        }
    }
}
fn invalid() -> PptxError {
    PptxError::InvalidPptx("invalid table grid or merge range".into())
}
fn merges(t: &TableData) -> Result<Vec<Rect>> {
    let (nr, nc) = (t.rows.len(), t.cols_emu.len());
    if nr == 0 || nc == 0 || t.rows.iter().any(|row| row.cells.len() != nc) {
        return Err(invalid());
    }
    let mut out = vec![];
    let mut covered = vec![false; nr * nc];
    for (r, row) in t.rows.iter().enumerate() {
        for (c, cell) in row.cells.iter().enumerate() {
            if covered[r * nc + c] {
                continue;
            }
            let (h, w) = (cell.row_span as usize, cell.grid_span as usize);
            if h == 0 || w == 0 || h > nr - r || w > nc - c {
                return Err(invalid());
            }
            for i in r..r + h {
                for j in c..c + w {
                    let sub = &t.rows[i].cells[j];
                    if covered[i * nc + j]
                        || sub.h_merge != (j != c)
                        || sub.v_merge != (i != r)
                        || sub.grid_span as usize != if j == c { w } else { 1 }
                        || sub.row_span as usize != if i == r { h } else { 1 }
                    {
                        return Err(invalid());
                    }
                    covered[i * nc + j] = true;
                }
            }
            if h > 1 || w > 1 {
                out.push(Rect { r, c, h, w })
            }
        }
    }
    Ok(out)
}
pub fn validate_table_grid(t: &TableData) -> Result<()> {
    merges(t).map(drop)
}
/// Zero-based anchor and dimensions in physical cells.
pub fn merge_cells(t: &mut TableData, r: usize, c: usize, h: usize, w: usize) -> Result<()> {
    if h == 0
        || w == 0
        || h > t.rows.len().saturating_sub(r)
        || w > t.cols_emu.len().saturating_sub(c)
        || merges(t)?
            .iter()
            .any(|m| r < m.r + m.h && m.r < r + h && c < m.c + m.w && m.c < c + w)
    {
        return Err(invalid());
    }
    Rect { r, c, h, w }.paint(t);
    Ok(())
}
fn split(t: &mut TableData, m: Rect) {
    for r in m.r..m.r + m.h {
        for c in m.c..m.c + m.w {
            Rect { r, c, h: 1, w: 1 }.paint(t)
        }
    }
}
pub fn unmerge_cells(t: &mut TableData, r: usize, c: usize) -> Result<()> {
    let m = merges(t)?
        .into_iter()
        .find(|m| m.contains(r, c))
        .ok_or_else(invalid)?;
    split(t, m);
    Ok(())
}
fn resize(t: &mut TableData, row: bool, i: usize, size: Option<i64>) -> Result<()> {
    let n = if row { t.rows.len() } else { t.cols_emu.len() };
    if i > n || size.is_none() && (i == n || n == 1) {
        return Err(invalid());
    }
    let mut ranges = merges(t)?;
    for m in &mut ranges {
        split(t, *m);
        let (start, len) = if row {
            (&mut m.r, &mut m.h)
        } else {
            (&mut m.c, &mut m.w)
        };
        if size.is_some() {
            if i <= *start {
                *start += 1
            } else if i < *start + *len {
                *len += 1
            }
        } else if i < *start {
            *start -= 1
        } else if i < *start + *len {
            if i == *start && *len > 1 {
                t.rows[m.r + usize::from(row)].cells[m.c + usize::from(!row)] =
                    t.rows[m.r].cells[m.c].clone();
            }
            *len -= 1;
        }
    }
    match (row, size) {
        (true, Some(height_emu)) => t.rows.insert(
            i,
            TableRow {
                height_emu,
                cells: vec![TableCell::default(); t.cols_emu.len()],
            },
        ),
        (true, None) => {
            t.rows.remove(i);
        }
        (false, Some(width)) => {
            t.cols_emu.insert(i, width);
            for row in &mut t.rows {
                row.cells.insert(i, TableCell::default())
            }
        }
        (false, None) => {
            t.cols_emu.remove(i);
            for row in &mut t.rows {
                row.cells.remove(i);
            }
        }
    }
    for m in ranges {
        m.paint(t)
    }
    Ok(())
}
pub fn insert_row(t: &mut TableData, index: usize, height_emu: i64) -> Result<()> {
    resize(t, true, index, Some(height_emu))
}
pub fn insert_col(t: &mut TableData, index: usize, width_emu: i64) -> Result<()> {
    resize(t, false, index, Some(width_emu))
}
pub fn delete_row(t: &mut TableData, index: usize) -> Result<()> {
    resize(t, true, index, None)
}
pub fn delete_col(t: &mut TableData, index: usize) -> Result<()> {
    resize(t, false, index, None)
}

pub(crate) fn color_xml(color: &ColorSpec) -> String {
    let hex = |[r, g, b]: [u8; 3]| format!("{r:02X}{g:02X}{b:02X}");
    let val = |s: &str| format!(r#"val="{}""#, xml_escape_attr(s));
    let (tag, attrs, ops) = match color {
        ColorSpec::Srgb(rgb, t) => ("srgbClr", val(&hex(*rgb)), t),
        ColorSpec::Scheme(s, t) => ("schemeClr", val(s), t),
        ColorSpec::Preset(s, t) => ("prstClr", val(s), t),
        ColorSpec::Sys(s, rgb, t) => (
            "sysClr",
            val(s)
                + &rgb
                    .map(|v| format!(r#" lastClr="{}""#, hex(v)))
                    .unwrap_or_default(),
            t,
        ),
        ColorSpec::Hsl(h, s, l, t) => ("hslClr", format!(r#"hue="{h}" sat="{s}" lum="{l}""#), t),
        ColorSpec::ScRgb(r, g, b, t) => ("scrgbClr", format!(r#"r="{r}" g="{g}" b="{b}""#), t),
    };
    let mut out = format!("<a:{tag} {attrs}>");
    for op in ops {
        out += &text::transform_xml(op)
    }
    out + &format!("</a:{tag}>")
}
#[derive(Default, Clone, Debug, PartialEq)]
pub struct CellStyle {
    pub fill: FillSpec,
    pub borders: BTreeMap<String, LineSpec>,
    pub text: TextStyle,
    /// Theme style references behind `fill` (key "fill") and `borders`, which
    /// hold only the reference's color until a theme resolves them.
    pub refs: BTreeMap<String, StyleMatrixRef>,
}
const SIDES: [(&str, &str); 4] = [
    ("lnL", "left"),
    ("lnR", "right"),
    ("lnT", "top"),
    ("lnB", "bottom"),
];
fn properties(pr: &Element) -> CellStyle {
    let reference = |n: &Element| StyleMatrixRef {
        idx: n.num("idx").unwrap_or(0),
        color: text::color(n),
    };
    let color = |r: &StyleMatrixRef| match (r.idx, &r.color) {
        (0, _) => FillSpec::None,
        (_, c) => c.clone().map(FillSpec::Solid).unwrap_or_default(),
    };
    let fill = pr.a("fill").unwrap_or(pr);
    let mut style = CellStyle::default();
    if let Some(r) = fill.a("fillRef").or_else(|| pr.a("fillRef")).map(reference) {
        style.fill = color(&r);
        style.refs.insert("fill".into(), r);
    } else {
        style.fill = text::parse_fill(fill);
    }
    for (key, side) in SIDES
        .into_iter()
        .chain([("insideH", "insideH"), ("insideV", "insideV")])
    {
        let edge = pr.a("tcBdr").and_then(|b| b.a(side));
        if let Some(n) = pr.a(key).or_else(|| edge?.a("ln")) {
            style.borders.insert(key.into(), text::parse_line(n));
        } else if let Some(r) = edge.and_then(|e| e.a("lnRef")).map(reference) {
            let fill = color(&r);
            style.borders.insert(
                key.into(),
                LineSpec {
                    fill,
                    ..Default::default()
                },
            );
            style.refs.insert(key.into(), r);
        }
    }
    style
}
#[derive(Default, Debug)]
pub struct TableStyleSet {
    pub default_id: Option<String>,
    pub styles: BTreeMap<String, BTreeMap<String, CellStyle>>,
}
impl TableStyleSet {
    /// The style `id` names, matched case-insensitively with or without braces.
    pub fn get(&self, id: &str) -> Option<&BTreeMap<String, CellStyle>> {
        let key = style_key(id);
        self.styles
            .iter()
            .find(|(k, _)| style_key(k) == key)
            .map(|(_, v)| v)
    }
    /// The table's style, else the deck default: this set's, then Office's built-in one.
    fn style_of(&self, t: &TableData) -> Option<&BTreeMap<String, CellStyle>> {
        let id = t.style_id.as_deref().or(self.default_id.as_deref())?;
        self.get(id).or_else(|| builtin_table_style(id))
    }
}
pub fn parse_table_styles(xml: &str) -> Result<TableStyleSet> {
    let root = parse(xml)?;
    let mut set = TableStyleSet {
        default_id: root.attr("def").map(Into::into),
        ..Default::default()
    };
    for n in root.children.iter().filter(|n| n.is(NS_DML, "tblStyle")) {
        let Some(id) = n.attr("styleId") else {
            continue;
        };
        let map = set.styles.entry(id.to_owned()).or_default();
        for entry in &n.children {
            let mut s = if entry.name == "tblBg" {
                properties(entry)
            } else {
                entry.a("tcStyle").map(properties).unwrap_or_default()
            };
            if let Some(tx) = entry.a("tcTxStyle") {
                let on_off = |k| match tx.attr(k) {
                    Some("on") => Some(true),
                    Some("off") => Some(false),
                    _ => None,
                };
                s.text.bold = on_off("b");
                s.text.italic = on_off("i");
                let font_ref = tx.a("fontRef");
                s.text.fill = tx
                    .children
                    .iter()
                    .chain(font_ref.into_iter().flat_map(|f| &f.children))
                    .find_map(parse_color)
                    .map(FillSpec::Solid);
                // Theme font tokens, which a theme resolves to faces.
                let set = match font_ref.and_then(|f| f.attr("idx")) {
                    Some("major") => "+mj",
                    Some("minor") => "+mn",
                    _ => "",
                };
                let font = tx.a("font");
                for (face, name, kind) in [
                    (&mut s.text.latin, "latin", "lt"),
                    (&mut s.text.ea, "ea", "ea"),
                    (&mut s.text.cs, "cs", "cs"),
                ] {
                    *face = match font.and_then(|f| f.a(name)?.attr("typeface")) {
                        Some(typeface) => Some(typeface.into()),
                        None if !set.is_empty() => Some(format!("{set}-{kind}")),
                        None => None,
                    };
                }
            }
            map.insert(entry.name.clone(), s);
        }
    }
    Ok(set)
}
/// `s` with its theme style references and font tokens resolved by `theme`.
fn themed(s: &CellStyle, theme: Option<&Theme>) -> CellStyle {
    let mut s = s.clone();
    let Some(theme) = theme else {
        return s;
    };
    for (key, r) in std::mem::take(&mut s.refs) {
        let kind = if key == "fill" {
            StyleMatrix::Fill
        } else {
            StyleMatrix::Line
        };
        match theme.resolve_style_matrix(kind, &r) {
            Some(ThemeStyle::Fill(f)) => s.fill = f,
            Some(ThemeStyle::Line(l)) => {
                s.borders.insert(key, l);
            }
            _ => {}
        }
    }
    for face in [&mut s.text.latin, &mut s.text.ea, &mut s.text.cs]
        .into_iter()
        .flatten()
    {
        if let Some(f) = theme.font(face, "").filter(|f| !f.is_empty()) {
            *face = f.into()
        }
    }
    s
}
pub fn resolve_cell_style(set: &TableStyleSet, t: &TableData, r: usize, c: usize) -> CellStyle {
    resolve_cell_style_with_theme(set, None, None, t, r, c)
}
/// Resolve a cell with the slide's theme, which resolves the style's theme
/// style and font references. Colors stay scheme colors for the color map.
pub fn resolve_cell_style_with_theme(
    set: &TableStyleSet,
    theme: Option<&Theme>,
    _clr_map: Option<&ColorMap>,
    t: &TableData,
    r: usize,
    c: usize,
) -> CellStyle {
    let mut out = CellStyle::default();
    let Some(cell) = t.rows.get(r).and_then(|r| r.cells.get(c)) else {
        return out;
    };
    let (last_r, last_c) = (t.rows.len() - 1, t.cols_emu.len().saturating_sub(1));
    // The last row and column the cell covers.
    let r1 = r + cell.row_span.max(1) as usize - 1;
    let c1 = c + cell.grid_span.max(1) as usize - 1;
    let fr = t.first_row && r == 0;
    let fc = t.first_col && c == 0;
    let lr = t.last_row && r == last_r;
    let lc = t.last_col && c == last_c;
    // Bands count body rows and columns only, from the first one.
    let band_h = (t.band_row && !fr && !lr)
        .then(|| ["band1H", "band2H"][(r - usize::from(t.first_row)) % 2]);
    let band_v = (t.band_col && !fc && !lc)
        .then(|| ["band1V", "band2V"][(c - usize::from(t.first_col)) % 2]);
    // Each part with the rows and columns it covers: top, bottom, left, right.
    let row = (r, r, 0, last_c);
    let col = (0, last_r, c, c);
    let one = (r, r, c, c);
    let parts = [
        (Some("wholeTbl"), (0, last_r, 0, last_c)),
        (band_h, row),
        (band_v, col),
        (lc.then_some("lastCol"), col),
        (fc.then_some("firstCol"), col),
        (lr.then_some("lastRow"), row),
        ((lr && lc).then_some("seCell"), one),
        ((lr && fc).then_some("swCell"), one),
        (fr.then_some("firstRow"), row),
        ((fr && lc).then_some("neCell"), one),
        ((fr && fc).then_some("nwCell"), one),
    ];
    if let Some(map) = set.style_of(t) {
        for (key, (top, bottom, left, right)) in parts {
            let Some(s) = key.and_then(|k| map.get(k)) else {
                continue;
            };
            let s = themed(s, theme);
            if s.fill != FillSpec::Inherit {
                out.fill = s.fill
            }
            // A part's outer borders draw only on its own edges, and its inside
            // borders between its cells.
            for (key, inside, edge) in [
                ("lnL", "insideV", c <= left),
                ("lnR", "insideV", c1 >= right),
                ("lnT", "insideH", r <= top),
                ("lnB", "insideH", r1 >= bottom),
            ] {
                if let Some(line) = s.borders.get(if edge { key } else { inside }) {
                    out.borders.insert(key.into(), line.clone());
                }
            }
            out.text.bold = s.text.bold.or(out.text.bold);
            out.text.italic = s.text.italic.or(out.text.italic);
            out.text.fill = s.text.fill.or(out.text.fill.take());
            out.text.latin = s.text.latin.or(out.text.latin.take());
            out.text.ea = s.text.ea.or(out.text.ea.take());
            out.text.cs = s.text.cs.or(out.text.cs.take());
        }
    }
    if cell.fill != FillSpec::Inherit {
        out.fill = cell.fill.clone()
    }
    out.borders.extend(cell.borders.clone());
    out
}
/// The table's background: its own fill, else its style's `tblBg`.
pub fn resolve_table_background(
    set: &TableStyleSet,
    theme: Option<&Theme>,
    t: &TableData,
) -> Option<FillSpec> {
    t.tbl_bg.clone().or_else(|| {
        let bg = set.style_of(t)?.get("tblBg")?;
        Some(themed(bg, theme).fill)
    })
}
const ANCHORS: [(TextAnchor, &str); 5] = [
    (TextAnchor::Top, "t"),
    (TextAnchor::Center, "ctr"),
    (TextAnchor::Bottom, "b"),
    (TextAnchor::Justified, "just"),
    (TextAnchor::Distributed, "dist"),
];
/// Parse a standalone DrawingML table. Package reads also resolve its links.
pub fn parse_table(tbl: &Element) -> TableData {
    parse_table_with_rels(tbl, "", &[], &BTreeMap::new())
        .expect("a detached table has no relationship targets to resolve")
}

pub(crate) fn parse_table_with_rels(
    tbl: &Element,
    part: &str,
    rels: &[bitefoundry_opc::Relationship],
    ids: &BTreeMap<String, u32>,
) -> Result<TableData> {
    let pr = tbl.a("tblPr");
    let flag = |key| pr.and_then(|n| n.flag(key)).unwrap_or(false);
    Ok(TableData {
        cols_emu: tbl
            .a("tblGrid")
            .into_iter()
            .flat_map(|g| &g.children)
            .filter(|c| c.is(NS_DML, "gridCol"))
            .map(|n| n.num("w").unwrap_or_default())
            .collect(),
        style_id: pr.and_then(|n| {
            n.a("tableStyleId").map(|n| n.text.clone()).or_else(|| {
                // An inline style is kept as written; its id names it.
                n.a("tableStyle")?.attr("styleId").map(Into::into)
            })
        }),
        band_row: flag("bandRow"),
        band_col: flag("bandCol"),
        first_row: flag("firstRow"),
        first_col: flag("firstCol"),
        last_row: flag("lastRow"),
        last_col: flag("lastCol"),
        tbl_bg: pr.map(text::parse_fill).filter(|f| *f != FillSpec::Inherit),
        rtl: flag("rtl"),
        rows: tbl
            .children
            .iter()
            .filter(|n| n.is(NS_DML, "tr"))
            .map(|tr| {
                Ok(TableRow {
                    height_emu: tr.num("h").unwrap_or_default(),
                    cells: tr
                        .children
                        .iter()
                        .filter(|n| n.is(NS_DML, "tc"))
                        .map(|c| {
                            let pr = c.a("tcPr");
                            let s = pr.map(properties).unwrap_or_default();
                            let num = |key| pr.and_then(|n| n.num(key));
                            let diagonal = |key| pr.and_then(|n| n.a(key)).map(text::parse_line);
                            let anchor = pr.and_then(|n| n.attr("anchor"));
                            Ok(TableCell {
                                grid_span: c.num("gridSpan").unwrap_or(1),
                                row_span: c.num("rowSpan").unwrap_or(1),
                                h_merge: c.flag("hMerge").unwrap_or(false),
                                v_merge: c.flag("vMerge").unwrap_or(false),
                                text: c
                                    .a("txBody")
                                    .map(|tx| text::parse_text_body(tx, part, rels, ids))
                                    .transpose()?
                                    .unwrap_or_default(),
                                fill: s.fill,
                                borders: s.borders,
                                mar_l_emu: num("marL"),
                                mar_r_emu: num("marR"),
                                mar_t_emu: num("marT"),
                                mar_b_emu: num("marB"),
                                anchor: ANCHORS
                                    .iter()
                                    .find(|(_, k)| Some(*k) == anchor)
                                    .map(|(a, _)| a.clone()),
                                anchor_ctr: pr.and_then(|n| n.flag("anchorCtr")),
                                vert: pr.and_then(|n| n.attr("vert")).map(Into::into),
                                diag_tl_br: diagonal("lnTlToBr"),
                                diag_bl_tr: diagonal("lnBlToTr"),
                            })
                        })
                        .collect::<Result<_>>()?,
                })
            })
            .collect::<Result<_>>()?,
    })
}
pub(crate) fn frames(root: &Element) -> impl Iterator<Item = (u32, &Element, &Element)> {
    nodes(root)
        .filter(|n| n.is(NS_PML, "graphicFrame"))
        .filter_map(|n| {
            Some((
                n.p("nvGraphicFramePr")?.p("cNvPr")?.num("id")?,
                n,
                n.a("graphic")?.a("graphicData")?,
            ))
        })
}
pub fn read_tables(w: &WorkingParts<'_>, slide: &str) -> Result<Vec<(u32, TableData)>> {
    let rels = w.read_rels(slide)?;
    let ids = w.slide_ids()?;
    frames(&parse(&w.read_utf8(slide)?)?)
        .filter_map(|(id, _, d)| Some((id, d.a("tbl")?)))
        .map(|(id, tbl)| Ok((id, parse_table_with_rels(tbl, slide, &rels, &ids)?)))
        .collect()
}
pub(crate) fn frame(
    w: &mut WorkingParts<'_>,
    slide: &str,
    xfrm: Option<Transform2D>,
    uri: &str,
    content: &str,
) -> Result<u32> {
    let xml = w.read_utf8(slide)?;
    let root = scan(&xml, None)?;
    let tree = root
        .p("cSld")
        .and_then(|n| n.p("spTree"))
        .ok_or_else(|| PptxError::NotFound("slide shape tree".into()))?;
    let used: std::collections::BTreeSet<u32> = nodes(tree)
        .filter(|n| n.is(NS_PML, "cNvPr"))
        .filter_map(|n| n.num("id"))
        .collect();
    let id = (2..).find(|id| !used.contains(id)).unwrap();
    let t = xfrm.unwrap_or(Transform2D {
        ext_cx: 6096000,
        ext_cy: 3429000,
        ..Default::default()
    });
    let value = format!(
        r#"<p:graphicFrame xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><p:nvGraphicFramePr><p:cNvPr id="{id}" name="Graphic {id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm rot="{}" flipH="{}" flipV="{}"><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></p:xfrm><a:graphic><a:graphicData uri="{uri}">{content}</a:graphicData></a:graphic></p:graphicFrame>"#,
        t.rot_60k, t.flip_h, t.flip_v, t.off_x, t.off_y, t.ext_cx, t.ext_cy
    );
    w.stage(slide, splice(&xml, vec![append(&xml, tree, value)])?);
    Ok(id)
}
const CELL_ATTRS: [&str; 7] = [
    "marL",
    "marR",
    "marT",
    "marB",
    "vert",
    "anchor",
    "anchorCtr",
];
const CELL_LINES: [&str; 6] = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr"];
const CELL_FILLS: [&str; 6] = [
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
];
/// A cell border, which takes `a:ln`'s content, so no group or picture fill.
fn border_xml(key: &str, line: &LineSpec) -> Result<String> {
    let ln = text::render_line_xml(line)?;
    let inner = &ln["<a:ln".len()..ln.len() - "</a:ln>".len()];
    Ok(format!("<a:{key}{inner}</a:{key}>"))
}
/// Declarations for prefixes in scope at `old` but not at the slide root, for
/// content copied from it. The new table declares a and r itself.
fn scoped(old: Option<&Element>, root: &Element) -> String {
    let mut out = String::new();
    for (prefix, uri) in old.into_iter().flat_map(|n| n.namespaces.iter()) {
        if !matches!(prefix.as_str(), "a" | "r") && root.namespaces.get(prefix) != Some(uri) {
            let key = if prefix.is_empty() {
                "xmlns".into()
            } else {
                format!("xmlns:{prefix}")
            };
            out += &text::attr(&key, Some(uri));
        }
    }
    out
}
pub fn set_table(
    w: &mut WorkingParts<'_>,
    slide: &str,
    shape_id: Option<u32>,
    xfrm: Option<Transform2D>,
    t: &TableData,
) -> Result<u32> {
    validate_table_grid(t)?;
    let ids = w.slide_ids()?;
    let xml = w.read_utf8(slide)?;
    let root = parse(&xml)?;
    let old = shape_id
        .map(|id| {
            frames(&root)
                .find(|f| f.0 == id)
                .and_then(|f| f.2.a("tbl"))
                .ok_or_else(|| PptxError::NotFound(id.to_string()))
        })
        .transpose()?;
    let by_span: BTreeMap<_, _> = old
        .into_iter()
        .flat_map(nodes)
        .filter(|n| n.is(NS_DML, "tc"))
        .filter_map(|tc| {
            let span = tc.a("txBody")?.span;
            Some(((span.start, span.end), tc))
        })
        .collect();
    let mut rows = old
        .into_iter()
        .flat_map(|t| &t.children)
        .filter(|n| n.is(NS_DML, "tr"));
    let raw = |n: &Element| &xml[n.range()];
    // Children of an old tcPr or tblPr this model does not edit, copied as written.
    let kept = |pr: Option<&Element>, keep: &dyn Fn(&Element) -> bool| -> String {
        pr.into_iter()
            .flat_map(|p| &p.children)
            .filter(|n| keep(n))
            .map(raw)
            .collect()
    };
    let old_pr = old.and_then(|t| t.a("tblPr"));
    let mut out = format!(
        r#"<a:tbl xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><a:tblPr{}{} bandRow="{}" bandCol="{}" firstRow="{}" firstCol="{}" lastRow="{}" lastCol="{}">"#,
        scoped(old_pr, &root),
        if t.rtl { r#" rtl="1""# } else { "" },
        t.band_row,
        t.band_col,
        t.first_row,
        t.first_col,
        t.last_row,
        t.last_col
    );
    out += &text::render_fill_xml(t.tbl_bg.as_ref().unwrap_or(&FillSpec::Inherit))?;
    out += &kept(old_pr, &|n| {
        matches!(n.name.as_str(), "effectLst" | "effectDag")
    });
    let inline = old_pr
        .and_then(|p| p.a("tableStyle"))
        .filter(|s| s.attr("styleId").map(style_key) == t.style_id.as_deref().map(style_key));
    if let Some(style) = inline {
        out += raw(style)
    } else if let Some(id) = &t.style_id {
        out += &format!("<a:tableStyleId>{}</a:tableStyleId>", xml_escape_text(id))
    }
    out += &kept(old_pr, &|n| n.name == "extLst");
    out += "</a:tblPr><a:tblGrid>";
    for width in &t.cols_emu {
        out += &format!(r#"<a:gridCol w="{width}"/>"#)
    }
    out += "</a:tblGrid>";
    for row in &t.rows {
        let mut cells = rows
            .next()
            .into_iter()
            .flat_map(|n| &n.children)
            .filter(|n| n.is(NS_DML, "tc"));
        out += &format!(r#"<a:tr h="{}">"#, row.height_emu);
        for cell in &row.cells {
            out += &format!(
                r#"<a:tc gridSpan="{}" rowSpan="{}" hMerge="{}" vMerge="{}">"#,
                cell.grid_span, cell.row_span, cell.h_merge, cell.v_merge
            );
            // Row and column insertions can shift the original cell.
            let previous = cell
                .text
                .xml_span
                .and_then(|s| by_span.get(&(s.start, s.end)).copied())
                .or(cells.next());
            let tx = previous.and_then(|tc| tc.a("txBody"));
            let mut body = text::edited_body(w, slide, "a:txBody", &cell.text, tx, &xml, &ids)?;
            // Copied bodyPr/lstStyle can use prefixes scoped to the old table or cell.
            if tx.is_some() {
                body.replace_range(
                    .."<a:txBody".len(),
                    &format!("<a:txBody{}", scoped(tx, &root)),
                );
            }
            out += &body;
            let pr = previous.and_then(|tc| tc.a("tcPr"));
            out += &format!("<a:tcPr{}", scoped(pr, &root));
            let num = |v: Option<i64>| v.map(|v| v.to_string());
            let anchor = ANCHORS
                .iter()
                .find(|(a, _)| Some(a) == cell.anchor.as_ref());
            for (key, value) in [
                ("marL", num(cell.mar_l_emu)),
                ("marR", num(cell.mar_r_emu)),
                ("marT", num(cell.mar_t_emu)),
                ("marB", num(cell.mar_b_emu)),
                ("vert", cell.vert.clone()),
                ("anchor", anchor.map(|(_, k)| k.to_string())),
                (
                    "anchorCtr",
                    cell.anchor_ctr.map(|v| u8::from(v).to_string()),
                ),
            ] {
                out += &text::attr(key, value.as_deref());
            }
            for (key, value) in pr.into_iter().flat_map(|n| &n.attrs) {
                if !CELL_ATTRS.contains(&key.as_str()) {
                    out += &text::attr(key, Some(value));
                }
            }
            out += ">";
            let diagonals = [
                ("lnTlToBr", cell.diag_tl_br.as_ref()),
                ("lnBlToTr", cell.diag_bl_tr.as_ref()),
            ];
            for (key, line) in SIDES
                .into_iter()
                .map(|(key, _)| (key, cell.borders.get(key)))
                .chain(diagonals)
            {
                if let Some(line) = line {
                    out += &border_xml(key, line)?;
                }
            }
            // Schema order: borders, cell3D, fill, then headers and extLst.
            let unmodeled = |n: &Element| {
                !(n.uri == NS_DML
                    && (CELL_LINES.contains(&n.name.as_str())
                        || CELL_FILLS.contains(&n.name.as_str())))
            };
            out += &kept(pr, &|n| unmodeled(n) && n.name == "cell3D");
            out += &text::render_fill_xml(&cell.fill)?;
            out += &kept(pr, &|n| unmodeled(n) && n.name != "cell3D");
            out += "</a:tcPr></a:tc>";
        }
        out += "</a:tr>";
    }
    out += "</a:tbl>";
    validate_xml10_str(&out)?;
    if let (Some(id), Some(tbl)) = (shape_id, old) {
        let updated = splice(&xml, vec![(tbl.range(), out)])?;
        text::stage_text_edit(w, slide, &xml, updated)?;
        if let Some(x) = xfrm {
            crate::shapes::move_resize_rotate_shape(w, slide, id, &x)?;
        }
        Ok(id)
    } else {
        frame(
            w,
            slide,
            xfrm,
            "http://schemas.openxmlformats.org/drawingml/2006/table",
            &out,
        )
    }
}
