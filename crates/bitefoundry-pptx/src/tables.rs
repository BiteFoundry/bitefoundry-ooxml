//! Physical DrawingML grids, including the cells covered by each merge.
use crate::{
    slide_ops::{append, nodes},
    table_styles_catalog, text,
    theme::{parse_color, ColorMap, Theme},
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
}
const SIDES: [(&str, &str); 4] = [
    ("lnL", "left"),
    ("lnR", "right"),
    ("lnT", "top"),
    ("lnB", "bottom"),
];
fn properties(pr: &Element) -> CellStyle {
    let reference = |n: &Element| {
        if n.num::<u32>("idx") == Some(0) {
            FillSpec::None
        } else {
            text::color(n).map(FillSpec::Solid).unwrap_or_default()
        }
    };
    let fill = pr.a("fill").unwrap_or(pr);
    let mut style = CellStyle {
        fill: fill
            .a("fillRef")
            .or_else(|| pr.a("fillRef"))
            .map(reference)
            .unwrap_or_else(|| text::parse_fill(fill)),
        ..Default::default()
    };
    for (key, side) in SIDES
        .into_iter()
        .chain([("insideH", "insideH"), ("insideV", "insideV")])
    {
        let edge = pr.a("tcBdr").and_then(|b| b.a(side));
        if let Some(n) = pr.a(key).or_else(|| edge?.a("ln")) {
            style.borders.insert(key.into(), text::parse_line(n));
        } else if let Some(n) = edge.and_then(|e| e.a("lnRef")) {
            style.borders.insert(
                key.into(),
                LineSpec {
                    fill: reference(n),
                    ..Default::default()
                },
            );
        }
    }
    style
}
#[derive(Default, Debug)]
pub struct TableStyleSet {
    pub default_id: Option<String>,
    pub styles: BTreeMap<String, BTreeMap<String, CellStyle>>,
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
            let mut s = entry.a("tcStyle").map(properties).unwrap_or_default();
            if let Some(tx) = entry.a("tcTxStyle") {
                let on_off = |k| match tx.attr(k) {
                    Some("on") => Some(true),
                    Some("off") => Some(false),
                    _ => None,
                };
                s.text.bold = on_off("b");
                s.text.italic = on_off("i");
                s.text.fill = tx
                    .children
                    .iter()
                    .find_map(parse_color)
                    .map(FillSpec::Solid);
            }
            map.insert(entry.name.clone(), s);
        }
    }
    Ok(set)
}
pub fn resolve_cell_style(set: &TableStyleSet, t: &TableData, r: usize, c: usize) -> CellStyle {
    resolve_cell_style_with_theme(set, None, None, t, r, c)
}
/// Resolve a cell with the slide's theme, for built-in styles and scheme colors.
pub fn resolve_cell_style_with_theme(
    set: &TableStyleSet,
    _theme: Option<&Theme>,
    _clr_map: Option<&ColorMap>,
    t: &TableData,
    r: usize,
    c: usize,
) -> CellStyle {
    let mut out = CellStyle::default();
    let Some(cell) = t.rows.get(r).and_then(|r| r.cells.get(c)) else {
        return out;
    };
    let fr = t.first_row && r == 0;
    let fc = t.first_col && c == 0;
    let lr = t.last_row && r + 1 == t.rows.len();
    let lc = t.last_col && c + 1 == t.cols_emu.len();
    let id = t.style_id.as_ref().or(set.default_id.as_ref());
    let builtin = id
        .filter(|id| !set.styles.contains_key(*id))
        .and_then(|id| table_styles_catalog::builtin_table_style(id));
    if let Some(map) = id.and_then(|id| set.styles.get(id)).or(builtin.as_ref()) {
        for (use_it, key) in [
            (true, "wholeTbl"),
            (
                t.band_row,
                if r % 2 == usize::from(t.first_row) {
                    "band1H"
                } else {
                    "band2H"
                },
            ),
            (
                t.band_col,
                if c % 2 == usize::from(t.first_col) {
                    "band1V"
                } else {
                    "band2V"
                },
            ),
            (lc, "lastCol"),
            (fc, "firstCol"),
            (lr, "lastRow"),
            (lr && lc, "seCell"),
            (lr && fc, "swCell"),
            (fr, "firstRow"),
            (fr && lc, "neCell"),
            (fr && fc, "nwCell"),
        ] {
            if let Some(s) = map.get(key).filter(|_| use_it) {
                if s.fill != FillSpec::Inherit {
                    out.fill = s.fill.clone()
                }
                for (key, inside, applies) in [
                    ("lnT", "insideH", r > 0),
                    ("lnB", "insideH", r + 1 < t.rows.len()),
                    ("lnL", "insideV", c > 0),
                    ("lnR", "insideV", c + 1 < t.cols_emu.len()),
                ] {
                    if let Some(line) = s.borders.get(inside).filter(|_| applies) {
                        out.borders.insert(key.into(), line.clone());
                    }
                }
                for (key, _) in SIDES {
                    if let Some(line) = s.borders.get(key) {
                        out.borders.insert(key.into(), line.clone());
                    }
                }
                out.text.bold = s.text.bold.or(out.text.bold);
                out.text.italic = s.text.italic.or(out.text.italic);
                if s.text.fill.is_some() {
                    out.text.fill = s.text.fill.clone()
                }
            }
        }
    }
    if cell.fill != FillSpec::Inherit {
        out.fill = cell.fill.clone()
    }
    out.borders.extend(cell.borders.clone());
    out
}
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
        style_id: pr.and_then(|n| n.a("tableStyleId")).map(|n| n.text.clone()),
        band_row: flag("bandRow"),
        band_col: flag("bandCol"),
        first_row: flag("firstRow"),
        first_col: flag("firstCol"),
        last_row: flag("lastRow"),
        last_col: flag("lastCol"),
        tbl_bg: None,
        rtl: false,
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
                            let s = c.a("tcPr").map(properties).unwrap_or_default();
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
                                ..Default::default()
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
    let mut out = format!(
        r#"<a:tbl xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><a:tblPr bandRow="{}" bandCol="{}" firstRow="{}" firstCol="{}" lastRow="{}" lastCol="{}">"#,
        t.band_row, t.band_col, t.first_row, t.first_col, t.last_row, t.last_col
    );
    if let Some(id) = &t.style_id {
        out += &format!("<a:tableStyleId>{}</a:tableStyleId>", xml_escape_text(id))
    }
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
            if let Some(tx) = tx {
                let mut open = String::from("<a:txBody");
                for (prefix, uri) in tx.namespaces.iter() {
                    if !matches!(prefix.as_str(), "a" | "r")
                        && root.namespaces.get(prefix) != Some(uri)
                    {
                        let key = if prefix.is_empty() {
                            "xmlns".into()
                        } else {
                            format!("xmlns:{prefix}")
                        };
                        open += &text::attr(&key, Some(uri));
                    }
                }
                body.replace_range(.."<a:txBody".len(), &open);
            }
            out += &body;
            let pr = previous.and_then(|tc| tc.a("tcPr"));
            out += "<a:tcPr";
            for key in ["marL", "marR", "marT", "marB", "anchor"] {
                out += &text::attr(key, pr.and_then(|n| n.attr(key)));
            }
            out += ">";
            for (key, _) in SIDES {
                if let Some(line) = cell.borders.get(key) {
                    let tag = patch_attr(
                        &format!("<a:{key}>"),
                        "w",
                        line.width_emu.map(|v| v.to_string()).as_deref(),
                    )?;
                    out += &patch_attr(&tag, "cap", line.cap.as_deref())?;
                    out += &text::render_fill_xml(&line.fill)?;
                    if let Some(d) = &line.dash {
                        out += &format!(r#"<a:prstDash val="{}"/>"#, xml_escape_attr(d))
                    }
                    out += &format!("</a:{key}>");
                }
            }
            out += &text::render_fill_xml(&cell.fill)?;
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
