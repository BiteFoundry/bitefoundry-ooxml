//! Physical DrawingML grids, including the cells covered by each merge.
use crate::{
    slide_ops::{append, nodes},
    theme::parse_color,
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

pub(crate) fn body(n: &Element) -> TextBody {
    let cascade = TextStyleCascade::default();
    TextBody {
        xml_span: Some(n.span),
        paragraphs: n
            .children
            .iter()
            .filter(|p| p.is(NS_DML, "p"))
            .map(|p| TextParagraph {
                level: p.a("pPr").and_then(|pr| pr.num("lvl")).unwrap_or_default(),
                style: cascade.resolve(p, None),
                xml_span: Some(p.span),
                runs: p
                    .children
                    .iter()
                    .filter(|r| r.uri == NS_DML && matches!(r.name.as_str(), "r" | "br" | "fld"))
                    .map(|r| TextRun {
                        text: r.a("t").map(|t| t.text.clone()).unwrap_or_default(),
                        style: cascade.resolve(p, Some(r)),
                        line_break: r.name == "br",
                        field_type: r.attr("type").map(Into::into),
                        xml_span: Some(r.span),
                        hyperlink: None,
                    })
                    .collect(),
            })
            .collect(),
        ..Default::default()
    }
}
pub(crate) fn body_xml(tag: &str, text: &TextBody) -> Result<String> {
    let mut out =
        format!(r#"<{tag} xmlns:a="{NS_DML}" xmlns:p="{NS_PML}"><a:bodyPr/><a:lstStyle/>"#);
    if text.paragraphs.is_empty() {
        out += "<a:p/>"
    }
    for p in &text.paragraphs {
        out += &format!(r#"<a:p><a:pPr lvl="{}"/>"#, p.level);
        for r in &p.runs {
            if r.line_break {
                out += "<a:br/>";
                continue;
            }
            let mut props = String::from("<a:rPr>");
            for (key, v) in [
                ("sz", r.style.size_100pt.map(|i| i.to_string())),
                ("b", r.style.bold.map(|b| b.to_string())),
                ("i", r.style.italic.map(|b| b.to_string())),
                ("lang", r.style.lang.clone()),
                ("u", r.style.underline.clone()),
            ] {
                props = patch_attr(&props, key, v.as_deref())?;
            }
            if let Some(f) = &r.style.fill {
                props += &fill_xml(f)
            }
            props += "</a:rPr>";
            out += &format!("<a:r>{props}<a:t>{}</a:t></a:r>", xml_escape_text(&r.text));
        }
        out += "</a:p>";
    }
    out += &format!("</{tag}>");
    validate_xml10_str(&out)?;
    Ok(out)
}
fn fill(n: &Element) -> FillSpec {
    if n.a("noFill").is_some() {
        return FillSpec::None;
    }
    if let Some(g) = n.a("gradFill") {
        let stops = g
            .a("gsLst")
            .into_iter()
            .flat_map(|l| &l.children)
            .filter_map(|s| Some((s.num("pos")?, s.children.iter().find_map(parse_color)?)))
            .collect();
        return FillSpec::Gradient {
            stops,
            angle_60k: g.a("lin").and_then(|n| n.num("ang")),
            path: g.a("path").and_then(|n| n.attr("path")).map(Into::into),
        };
    }
    if let Some(p) = n.a("pattFill") {
        let color = |k| p.a(k)?.children.iter().find_map(parse_color);
        return FillSpec::Pattern {
            preset: p.attr("prst").unwrap_or_default().into(),
            fg: color("fgClr"),
            bg: color("bgClr"),
        };
    }
    if let Some(b) = n.a("blipFill") {
        if let Some(id) = b.a("blip").and_then(|n| n.attr_ns(NS_REL, "embed")) {
            return FillSpec::Blip {
                rel_id: id.into(),
                crop: b.a("srcRect").map(|n| CropRect {
                    left: n.num("l").unwrap_or_default(),
                    right: n.num("r").unwrap_or_default(),
                    top: n.num("t").unwrap_or_default(),
                    bottom: n.num("b").unwrap_or_default(),
                }),
            };
        }
    }
    n.a("solidFill")
        .and_then(|f| f.children.iter().find_map(parse_color))
        .map(FillSpec::Solid)
        .unwrap_or_default()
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
        use ColorTransform::*;
        let (key, v) = match op {
            LumMod(v) => ("lumMod", v),
            LumOff(v) => ("lumOff", v),
            Tint(v) => ("tint", v),
            Shade(v) => ("shade", v),
            SatMod(v) => ("satMod", v),
            SatOff(v) => ("satOff", v),
            Alpha(v) => ("alpha", v),
        };
        out += &format!(r#"<a:{key} val="{v}"/>"#)
    }
    out + &format!("</a:{tag}>")
}
fn fill_xml(f: &FillSpec) -> String {
    match f {
        FillSpec::Inherit => String::new(),
        FillSpec::None => "<a:noFill/>".into(),
        FillSpec::Solid(c) => format!("<a:solidFill>{}</a:solidFill>", color_xml(c)),
        FillSpec::Gradient {
            stops,
            angle_60k,
            path,
        } => {
            let mut out = String::from("<a:gradFill><a:gsLst>");
            for (pos, c) in stops {
                out += &format!(r#"<a:gs pos="{pos}">{}</a:gs>"#, color_xml(c))
            }
            out += "</a:gsLst>";
            if let Some(p) = path {
                out += &format!(r#"<a:path path="{}"/>"#, xml_escape_attr(p))
            } else if let Some(a) = angle_60k {
                out += &format!(r#"<a:lin ang="{a}"/>"#)
            }
            out + "</a:gradFill>"
        }
        FillSpec::Pattern { preset, fg, bg } => {
            let mut out = format!(r#"<a:pattFill prst="{}">"#, xml_escape_attr(preset));
            for (key, opt) in [("fgClr", fg), ("bgClr", bg)] {
                if let Some(c) = opt {
                    out += &format!("<a:{key}>{}</a:{key}>", color_xml(c))
                }
            }
            out + "</a:pattFill>"
        }
        FillSpec::Blip { rel_id, crop } => {
            let mut out = format!(
                r#"<a:blipFill><a:blip xmlns:r="{NS_REL}" r:embed="{}"/>"#,
                xml_escape_attr(rel_id)
            );
            if let Some(c) = crop {
                out += &format!(
                    r#"<a:srcRect l="{}" t="{}" r="{}" b="{}"/>"#,
                    c.left, c.top, c.right, c.bottom
                )
            }
            out + "</a:blipFill>"
        }
    }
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
    let mut style = CellStyle {
        fill: fill(pr.a("fill").unwrap_or(pr)),
        ..Default::default()
    };
    for (key, side) in SIDES {
        if let Some(n) = pr.a(key).or_else(|| pr.a("tcBdr")?.a(side)?.a("ln")) {
            style.borders.insert(
                key.into(),
                LineSpec {
                    width_emu: n.num("w"),
                    fill: fill(n),
                    dash: n.a("prstDash").and_then(|n| n.attr("val")).map(Into::into),
                    cap: n.attr("cap").map(Into::into),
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
                s.text.bold = tx.flag("b");
                s.text.italic = tx.flag("i");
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
    let mut out = CellStyle::default();
    let Some(cell) = t.rows.get(r).and_then(|r| r.cells.get(c)) else {
        return out;
    };
    let fr = t.first_row && r == 0;
    let fc = t.first_col && c == 0;
    let lr = t.last_row && r + 1 == t.rows.len();
    let lc = t.last_col && c + 1 == t.cols_emu.len();
    if let Some(map) = t
        .style_id
        .as_ref()
        .or(set.default_id.as_ref())
        .and_then(|id| set.styles.get(id))
    {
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
                out.borders.extend(s.borders.clone());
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
pub fn parse_table(tbl: &Element) -> TableData {
    let pr = tbl.a("tblPr");
    let flag = |key| pr.and_then(|n| n.flag(key)).unwrap_or(false);
    TableData {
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
        rows: tbl
            .children
            .iter()
            .filter(|n| n.is(NS_DML, "tr"))
            .map(|tr| TableRow {
                height_emu: tr.num("h").unwrap_or_default(),
                cells: tr
                    .children
                    .iter()
                    .filter(|n| n.is(NS_DML, "tc"))
                    .map(|c| {
                        let s = c.a("tcPr").map(properties).unwrap_or_default();
                        TableCell {
                            grid_span: c.num("gridSpan").unwrap_or(1),
                            row_span: c.num("rowSpan").unwrap_or(1),
                            h_merge: c.flag("hMerge").unwrap_or(false),
                            v_merge: c.flag("vMerge").unwrap_or(false),
                            text: c.a("txBody").map(body).unwrap_or_default(),
                            fill: s.fill,
                            borders: s.borders,
                        }
                    })
                    .collect(),
            })
            .collect(),
    }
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
    Ok(frames(&parse(&w.read_utf8(slide)?)?)
        .filter_map(|(id, _, d)| Some((id, parse_table(d.a("tbl")?))))
        .collect())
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
    let mut out = format!(
        r#"<a:tbl xmlns:a="{NS_DML}"><a:tblPr bandRow="{}" bandCol="{}" firstRow="{}" firstCol="{}" lastRow="{}" lastCol="{}">"#,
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
        out += &format!(r#"<a:tr h="{}">"#, row.height_emu);
        for cell in &row.cells {
            out += &format!(
                r#"<a:tc gridSpan="{}" rowSpan="{}" hMerge="{}" vMerge="{}">"#,
                cell.grid_span, cell.row_span, cell.h_merge, cell.v_merge
            );
            out += &body_xml("a:txBody", &cell.text)?;
            out += "<a:tcPr>";
            for (key, _) in SIDES {
                if let Some(line) = cell.borders.get(key) {
                    let tag = patch_attr(
                        &format!("<a:{key}>"),
                        "w",
                        line.width_emu.map(|v| v.to_string()).as_deref(),
                    )?;
                    out += &patch_attr(&tag, "cap", line.cap.as_deref())?;
                    out += &fill_xml(&line.fill);
                    if let Some(d) = &line.dash {
                        out += &format!(r#"<a:prstDash val="{}"/>"#, xml_escape_attr(d))
                    }
                    out += &format!("</a:{key}>");
                }
            }
            out += &fill_xml(&cell.fill);
            out += "</a:tcPr></a:tc>";
        }
        out += "</a:tr>";
    }
    out += "</a:tbl>";
    validate_xml10_str(&out)?;
    if let Some(id) = shape_id {
        let mut xml = w.read_utf8(slide)?;
        let root = parse(&xml)?;
        let tbl = frames(&root)
            .find(|f| f.0 == id)
            .and_then(|f| f.2.a("tbl"))
            .ok_or_else(|| PptxError::NotFound(id.to_string()))?;
        xml.replace_range(tbl.range(), &out);
        w.stage(slide, xml);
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
