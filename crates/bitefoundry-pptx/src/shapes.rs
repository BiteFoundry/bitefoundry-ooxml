//! Slide drawing tree, group transforms and span-based shape edits.
use crate::{
    charts, inherit, media, slide_ops, tables, text, types::*, xml_util::*, Inheritance,
    WorkingParts,
};
use bitefoundry_opc::{resolve_rel_target, Relationship};
use std::{
    collections::{BTreeMap, BTreeSet},
    ops::Range,
};

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Affine2D {
    pub a: f64,
    pub b: f64,
    pub c: f64,
    pub d: f64,
    pub tx: f64,
    pub ty: f64,
}

impl Affine2D {
    pub fn identity() -> Self {
        Self {
            a: 1.,
            b: 0.,
            c: 0.,
            d: 1.,
            tx: 0.,
            ty: 0.,
        }
    }
    pub fn apply_point(&self, x: f64, y: f64) -> (f64, f64) {
        (
            self.a * x + self.c * y + self.tx,
            self.b * x + self.d * y + self.ty,
        )
    }
    /// Apply self first, then the outer transform.
    pub fn then(&self, outer: &Self) -> Self {
        let (tx, ty) = outer.apply_point(self.tx, self.ty);
        Self {
            a: outer.a * self.a + outer.c * self.b,
            b: outer.b * self.a + outer.d * self.b,
            c: outer.a * self.c + outer.c * self.d,
            d: outer.b * self.c + outer.d * self.d,
            tx,
            ty,
        }
    }
    /// Map a point in the local [0,cx] × [0,cy] rectangle to parent coordinates.
    pub fn from_shape_xfrm(x: &Transform2D) -> Self {
        let (s, c) = (x.rot_60k as f64 / media::ANGLE_PER_DEGREE as f64)
            .to_radians()
            .sin_cos();
        let (cx, cy) = (x.ext_cx as f64 / 2., x.ext_cy as f64 / 2.);
        let (a, b) = if x.flip_h { (-c, -s) } else { (c, s) };
        let (c, d) = if x.flip_v { (s, -c) } else { (-s, c) };
        Self {
            a,
            b,
            c,
            d,
            tx: x.off_x as f64 + cx - a * cx - c * cy,
            ty: x.off_y as f64 + cy - b * cx - d * cy,
        }
    }
}

pub fn compose_group_affine(
    parent: &Affine2D,
    grp_xfrm: &Transform2D,
    child_frame: &GroupChildFrame,
) -> Affine2D {
    let scale = |size: i64, child: i64| {
        if child == 0 {
            1.
        } else {
            size as f64 / child as f64
        }
    };
    let a = scale(grp_xfrm.ext_cx, child_frame.ch_ext_cx);
    let d = scale(grp_xfrm.ext_cy, child_frame.ch_ext_cy);
    Affine2D {
        a,
        d,
        tx: -(child_frame.ch_off_x as f64) * a,
        ty: -(child_frame.ch_off_y as f64) * d,
        ..Affine2D::identity()
    }
    .then(&Affine2D::from_shape_xfrm(grp_xfrm))
    .then(parent)
}

// Keep the full matrix until the last center projection. Transform2D cannot
// represent shear, so retain the separate DrawingML flip and rotation fields.
#[derive(Clone, Copy)]
struct Frame {
    map: Affine2D,
    rot: i32,
    h: bool,
    v: bool,
}
impl Frame {
    fn root() -> Self {
        Self {
            map: Affine2D::identity(),
            rot: 0,
            h: false,
            v: false,
        }
    }
    fn group(self, x: &Transform2D, f: &GroupChildFrame) -> Self {
        let effective = self.child(x);
        Self {
            map: compose_group_affine(&self.map, x, f),
            rot: effective.rot_60k,
            h: effective.flip_h,
            v: effective.flip_v,
        }
    }
    fn child(self, x: &Transform2D) -> Transform2D {
        let (w, h) = (x.ext_cx as f64, x.ext_cy as f64);
        let (cx, cy) = self
            .map
            .apply_point(x.off_x as f64 + w / 2., x.off_y as f64 + h / 2.);
        // A rotated child's local axes can have different scale factors from
        // the group's axes (a quarter turn exchanges them).
        let axes = Affine2D::from_shape_xfrm(x).then(&self.map);
        let width = w * axes.a.hypot(axes.b);
        let height = h * axes.c.hypot(axes.d);
        let angle = if self.h ^ self.v {
            -(x.rot_60k as i64)
        } else {
            x.rot_60k as i64
        };
        Transform2D {
            off_x: (cx - width / 2.).round() as i64,
            off_y: (cy - height / 2.).round() as i64,
            ext_cx: width.round() as i64,
            ext_cy: height.round() as i64,
            rot_60k: ((self.rot as i64 + angle) % 21_600_000) as i32,
            flip_h: self.h ^ x.flip_h,
            flip_v: self.v ^ x.flip_v,
        }
    }
}
pub fn effective_child_xfrm(
    grp_xfrm: &Transform2D,
    child_frame: &GroupChildFrame,
    child: &Transform2D,
) -> Transform2D {
    Frame::root().group(grp_xfrm, child_frame).child(child)
}

fn child_frame(group: &Element) -> GroupChildFrame {
    let x = group.p("grpSpPr").and_then(|p| p.a("xfrm"));
    let off = x.and_then(|x| x.a("chOff"));
    let ext = x.and_then(|x| x.a("chExt"));
    GroupChildFrame {
        ch_off_x: off.and_then(|n| n.num("x")).unwrap_or_default(),
        ch_off_y: off.and_then(|n| n.num("y")).unwrap_or_default(),
        ch_ext_cx: ext.and_then(|n| n.num("cx")).unwrap_or_default(),
        ch_ext_cy: ext.and_then(|n| n.num("cy")).unwrap_or_default(),
    }
}

fn tree(root: &Element) -> Result<&Element> {
    root.p("cSld")
        .and_then(|s| s.p("spTree"))
        .ok_or_else(|| PptxError::InvalidPptx("missing spTree".into()))
}
fn shapes(parent: &Element) -> impl Iterator<Item = &Element> {
    parent.children.iter().filter(|s| {
        s.uri == NS_PML
            && matches!(
                s.name.as_str(),
                "sp" | "pic" | "grpSp" | "cxnSp" | "graphicFrame"
            )
    })
}
fn nv(s: &Element) -> Option<&Element> {
    s.children
        .iter()
        .find(|n| n.uri == NS_PML && n.p("cNvPr").is_some())
}
fn id(s: &Element) -> Option<u32> {
    nv(s)?.p("cNvPr")?.num("id")
}
fn locate(parent: &Element, wanted: u32) -> Option<(&Element, &Element)> {
    for s in shapes(parent) {
        if id(s) == Some(wanted) {
            return Some((parent, s));
        }
        if s.name == "grpSp" {
            if let Some(found) = locate(s, wanted) {
                return Some(found);
            }
        }
    }
    None
}
fn with_parent(root: &Element, wanted: u32) -> Result<(&Element, &Element)> {
    locate(tree(root)?, wanted).ok_or_else(|| PptxError::NotFound(format!("shape {wanted}")))
}
pub(crate) fn find_shape(root: &Element, wanted: u32) -> Result<&Element> {
    Ok(with_parent(root, wanted)?.1)
}

pub fn next_shape_id(root: &Element) -> u32 {
    let ids = || {
        slide_ops::nodes(root)
            .filter(|n| n.is(NS_PML, "cNvPr"))
            .filter_map(|n| n.num::<u32>("id"))
    };
    ids()
        .max()
        .unwrap_or(1)
        .max(1)
        .checked_add(1)
        .unwrap_or_else(|| {
            let used: BTreeSet<_> = ids().collect();
            (2..).find(|id| !used.contains(id)).unwrap()
        })
}

fn geom(pr: &Element, xml: &str) -> Option<ShapeGeom> {
    if let Some(g) = pr.a("prstGeom") {
        Some(ShapeGeom::Preset {
            name: g.attr("prst")?.into(),
            av_lst: g
                .a("avLst")
                .into_iter()
                .flat_map(|l| &l.children)
                .filter(|n| n.is(NS_DML, "gd"))
                .filter_map(|n| Some((n.attr("name")?.into(), n.attr("fmla")?.into())))
                .collect(),
        })
    } else {
        let g = pr.a("custGeom")?;
        let guides = |key| -> Vec<GeomGuide> {
            g.a(key)
                .into_iter()
                .flat_map(|l| &l.children)
                .filter(|n| n.is(NS_DML, "gd"))
                .filter_map(|n| {
                    Some(GeomGuide {
                        name: n.attr("name")?.into(),
                        fmla: n.attr("fmla")?.into(),
                    })
                })
                .collect()
        };
        Some(ShapeGeom::Custom {
            av_lst: guides("avLst"),
            gd_lst: guides("gdLst"),
            text_rect: g.a("rect").map(|n| {
                let edge = |k| n.attr(k).unwrap_or_default().to_owned();
                CustomTextRect {
                    l: edge("l"),
                    t: edge("t"),
                    r: edge("r"),
                    b: edge("b"),
                }
            }),
            paths: g
                .a("pathLst")
                .into_iter()
                .flat_map(|l| &l.children)
                .filter(|n| n.is(NS_DML, "path"))
                .map(|n| CustomPath {
                    w: n.num("w"),
                    h: n.num("h"),
                    fill: n.attr("fill").map(Into::into),
                    stroke: n.flag("stroke"),
                    xml_cmds: n.children.iter().map(|c| &xml[c.range()]).collect(),
                })
                .collect(),
        })
    }
}

fn conn(s: &Element, key: &str) -> Option<Connection> {
    let n = s.p("nvCxnSpPr")?.p("cNvCxnSpPr")?.a(key)?;
    Some((n.num("id")?, n.num("idx")?))
}
fn descendant<'a>(n: &'a Element, uri: &str, key: &str) -> Option<&'a Element> {
    if n.is(uri, key) {
        return Some(n);
    }
    n.children.iter().find_map(|c| descendant(c, uri, key))
}

fn diagram_drawing<'a>(
    w: &WorkingParts<'_>,
    part: &str,
    rels: &'a [Relationship],
    dm: Option<&str>,
) -> Result<Option<&'a Relationship>> {
    let mut drawings = rels
        .iter()
        .filter(|r| !r.is_external() && r.rel_type.ends_with("/diagramDrawing"));
    let first = drawings.next();
    if drawings.next().is_none() {
        return Ok(first);
    }
    let Some(data) = rels
        .iter()
        .find(|r| Some(r.id.as_str()) == dm && !r.is_external())
    else {
        return Ok(None);
    };
    let path = resolve_rel_target(part, &data.target)?;
    if !w.has_part(&path) {
        return Ok(None);
    }
    let model = parse(&w.read_utf8(&path)?)?;
    let rid = slide_ops::nodes(&model)
        .find(|n| n.name == "dataModelExt")
        .and_then(|n| n.attr("relId"));
    Ok(rels.iter().find(|r| {
        Some(r.id.as_str()) == rid && !r.is_external() && r.rel_type.ends_with("/diagramDrawing")
    }))
}

struct Reader<'a> {
    parts: &'a WorkingParts<'a>,
    xml: &'a str,
    part: &'a str,
    rels: &'a [Relationship],
    inheritance: &'a Inheritance,
    slide_ids: &'a BTreeMap<String, u32>,
}
impl Reader<'_> {
    fn target(&self, id: &str) -> Result<Option<String>> {
        self.rels
            .iter()
            .find(|r| r.id == id && !r.is_external())
            .map(|r| resolve_rel_target(self.part, &r.target))
            .transpose()
            .map_err(Into::into)
    }
    fn graphic(&self, s: &Element, shape_id: u32) -> Result<GraphicFrameKind> {
        let data = s
            .a("graphic")
            .and_then(|g| g.a("graphicData"))
            .ok_or_else(|| PptxError::InvalidPptx("missing graphicData".into()))?;
        let uri = data.attr("uri").unwrap_or_default();
        Ok(match uri {
            "http://schemas.openxmlformats.org/drawingml/2006/table" => GraphicFrameKind::Table(
                data.a("tbl")
                    .map(|t| tables::parse_table_with_rels(t, self.part, self.rels, self.slide_ids))
                    .transpose()?
                    .unwrap_or_default(),
            ),
            "http://schemas.openxmlformats.org/drawingml/2006/chart" | NS_CHART_EX => {
                let rid = data
                    .child(uri, "chart")
                    .and_then(|c| c.attr_ns(NS_REL, "id"))
                    .ok_or_else(|| PptxError::InvalidPptx("missing chart reference".into()))?;
                let rel = self
                    .rels
                    .iter()
                    .find(|r| {
                        r.id == rid
                            && (r.rel_type == REL_CHART || r.rel_type.ends_with("/chartEx"))
                            && !r.is_external()
                    })
                    .ok_or_else(|| PptxError::NotFound(rid.into()))?;
                let path = resolve_rel_target(self.part, &rel.target)?;
                let raw_family = if uri == NS_CHART_EX {
                    Some("chartEx".into())
                } else if !self.parts.has_part(&path) {
                    None
                } else {
                    match charts::parse_chart(self.parts, &path, shape_id, rid) {
                        Ok(summary) => return Ok(GraphicFrameKind::Chart(Box::new(summary))),
                        Err(PptxError::Unsupported(_)) => {
                            let root = parse(&self.parts.read_utf8(&path)?)?;
                            descendant(&root, uri, "plotArea")
                                .and_then(|area| {
                                    area.children
                                        .iter()
                                        .find(|c| c.uri == uri && c.name.ends_with("Chart"))
                                })
                                .map(|c| c.name.clone())
                        }
                        Err(e) => return Err(e),
                    }
                };
                GraphicFrameKind::Chart(Box::new(ChartSummary {
                    shape_id,
                    rel_id: rid.into(),
                    part_path: path,
                    kind: ChartKind::Unsupported,
                    raw_family,
                    ..Default::default()
                }))
            }
            "http://schemas.openxmlformats.org/drawingml/2006/diagram" => {
                let rel_ids = data
                    .child(uri, "relIds")
                    .into_iter()
                    .flat_map(|r| {
                        ["dm", "lo", "qs", "cs"]
                            .into_iter()
                            .filter_map(|k| r.attr_ns(NS_REL, k).map(Into::into))
                    })
                    .collect();
                let dm = data
                    .child(uri, "relIds")
                    .and_then(|n| n.attr_ns(NS_REL, "dm"));
                let fallback_drawing = diagram_drawing(self.parts, self.part, self.rels, dm)?
                    .map(|r| resolve_rel_target(self.part, &r.target))
                    .transpose()?;
                GraphicFrameKind::SmartArt {
                    rel_ids,
                    fallback_drawing,
                    nodes: vec![],
                    fallback_shapes: vec![],
                }
            }
            "http://schemas.openxmlformats.org/presentationml/2006/ole" => {
                GraphicFrameKind::Ole(OleNode {
                    prog_id: data
                        .p("oleObj")
                        .and_then(|o| o.attr("progId"))
                        .map(Into::into),
                    preview_pic: None,
                })
            }
            _ => GraphicFrameKind::Unknown { uri: uri.into() },
        })
    }

    fn children(&self, parent: &Element, frame: Frame) -> Result<Vec<ShapeNode>> {
        shapes(parent).map(|s| self.node(s, frame)).collect()
    }

    fn node(&self, s: &Element, frame: Frame) -> Result<ShapeNode> {
        let id = id(s).ok_or_else(|| PptxError::InvalidPptx(format!("missing {} id", s.name)))?;
        let nv = nv(s).unwrap();
        let info = nv.p("cNvPr").unwrap();
        let placeholder = nv
            .p("nvPr")
            .and_then(|n| n.p("ph"))
            .map(|ph| PlaceholderRef {
                kind: ph.attr("type").unwrap_or("obj").into(),
                idx: ph.num("idx"),
            });
        let raw_xfrm = inherit::transform(s);
        let local = raw_xfrm.or_else(|| {
            self.inheritance
                .placeholders
                .iter()
                .find(|p| p.shape_id == id)?
                .effective_xfrm
        });
        let effective_xfrm = local.map(|x| frame.child(&x));
        let pr = s.p("spPr");
        let geom = pr.and_then(|p| geom(p, self.xml));
        let style_color = |name| {
            let r = s.p("style")?.a(name)?;
            if r.num::<u32>("idx") == Some(0) {
                return None;
            }
            text::color(r).map(FillSpec::Solid)
        };
        let mut line = pr.and_then(|p| p.a("ln")).map(text::parse_line);
        if let Some(fill) = style_color("lnRef") {
            let ln = line.get_or_insert_with(LineSpec::default);
            if ln.fill == FillSpec::Inherit {
                ln.fill = fill;
            }
        }
        let line = line.map(Box::new);
        let kind = match s.name.as_str() {
            "sp" => {
                let mut fill = pr.map(text::parse_fill).unwrap_or_default();
                if fill == FillSpec::Inherit && pr.and_then(|p| p.a("grpFill")).is_none() {
                    fill = style_color("fillRef").unwrap_or_default();
                }
                let text = s
                    .p("txBody")
                    .map(|t| text::parse_text_body(t, self.part, self.rels, self.slide_ids))
                    .transpose()?
                    .map(Box::new);
                ShapeKind::Shape {
                    geom,
                    fill,
                    line,
                    effects: EffectSpec {
                        outer_shadow: pr.and_then(text::parse_shadow),
                        ..Default::default()
                    },
                    text,
                }
            }
            "pic" => {
                let fill = s.p("blipFill");
                let blip = fill.and_then(|f| f.a("blip"));
                let rid = blip
                    .and_then(|b| b.attr_ns(NS_REL, "embed"))
                    .unwrap_or_default();
                let svg = blip
                    .and_then(|b| descendant(b, NS_SVG_BLIP, "svgBlip"))
                    .and_then(|b| b.attr_ns(NS_REL, "embed"));
                ShapeKind::Picture {
                    rel_id: rid.into(),
                    part_path: self.target(rid)?.unwrap_or_default(),
                    svg_part_path: svg.map(|id| self.target(id)).transpose()?.flatten(),
                    crop: fill.and_then(text::crop),
                    geom,
                    line,
                    effects: PictureEffects::default(),
                    media: None,
                }
            }
            "cxnSp" => ShapeKind::Connector {
                geom,
                line,
                start_cxn: conn(s, "stCxn"),
                end_cxn: conn(s, "endCxn"),
            },
            "grpSp" => {
                let child_frame = child_frame(s);
                let next = local.map_or(frame, |x| frame.group(&x, &child_frame));
                ShapeKind::Group {
                    child_frame,
                    children: self.children(s, next)?,
                }
            }
            _ => ShapeKind::GraphicFrame(self.graphic(s, id)?),
        };
        Ok(ShapeNode {
            id,
            name: info.attr("name").unwrap_or_default().into(),
            alt_title: info.attr("title").map(Into::into),
            alt_desc: info.attr("descr").map(Into::into),
            placeholder,
            raw_xfrm,
            effective_xfrm,
            xml_span: s.span,
            style: None,
            locks: ShapeLock::default(),
            kind,
        })
    }
}

pub fn read_shapes(
    w: &WorkingParts<'_>,
    slide_part: &str,
    inheritance: &Inheritance,
    slide_ids: &BTreeMap<String, u32>,
) -> Result<Vec<ShapeNode>> {
    let xml = w.read_utf8(slide_part)?;
    let root = parse(&xml)?;
    Reader {
        parts: w,
        xml: &xml,
        part: slide_part,
        rels: &w.read_rels(slide_part)?,
        inheritance,
        slide_ids,
    }
    .children(tree(&root)?, Frame::root())
}

type Change = (Range<usize>, String);

// Some producers bind a: and r: on each child instead of on the slide.
fn scoped(parent: &Element, mut xml: String) -> String {
    if xml.is_empty() {
        return xml;
    }
    let mut ns = String::new();
    for (p, uri) in [("p", NS_PML), ("a", NS_DML), ("r", NS_REL)] {
        if parent.namespaces.get(p).is_none_or(|v| v != uri) && xml.contains(&format!("{p}:")) {
            ns += &format!(r#" xmlns:{p}="{uri}""#);
        }
    }
    if !ns.is_empty() {
        if let Some(pos) = xml.find([' ', '/', '>']) {
            xml.insert_str(pos, &ns);
        }
    }
    xml
}

pub(crate) fn put_child(
    xml: &str,
    parent: &Element,
    old: Option<&Element>,
    at: usize,
    new: String,
) -> Change {
    let new = scoped(parent, new);
    if let Some(n) = old {
        return (n.range(), new);
    }
    if parent.open(xml).ends_with("/>") {
        return expand(xml, parent, new);
    }
    (at..at, new)
}

fn expand(xml: &str, parent: &Element, content: String) -> Change {
    let open = parent.open(xml).trim_end_matches("/>");
    let name = open[1..].split_ascii_whitespace().next().unwrap();
    (parent.range(), format!("{open}>{content}</{name}>"))
}

fn before(parent: &Element, names: &[&str]) -> usize {
    parent
        .children
        .iter()
        .find(|n| (n.uri == NS_PML || n.uri == NS_DML) && names.contains(&n.name.as_str()))
        .map_or(parent.close, |n| n.span.start)
}

fn xfrm_xml(tag: &str, x: &Transform2D, frame: Option<&GroupChildFrame>) -> String {
    let mut xml = format!(
        r#"<{tag} rot="{}" flipH="{}" flipV="{}"><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/>"#,
        x.rot_60k,
        u8::from(x.flip_h),
        u8::from(x.flip_v),
        x.off_x,
        x.off_y,
        x.ext_cx,
        x.ext_cy
    );
    if let Some(f) = frame {
        xml += &format!(
            r#"<a:chOff x="{}" y="{}"/><a:chExt cx="{}" cy="{}"/>"#,
            f.ch_off_x, f.ch_off_y, f.ch_ext_cx, f.ch_ext_cy
        );
    }
    xml + &format!("</{tag}>")
}

fn edit_xfrm(xml: &str, s: &Element, x: &Transform2D) -> Result<Vec<Change>> {
    let (parent, tag, old, at) = if s.name == "graphicFrame" {
        (s, "p:xfrm", s.p("xfrm"), before(s, &["graphic", "extLst"]))
    } else {
        let pr = s.p("spPr").or_else(|| s.p("grpSpPr")).ok_or_else(|| {
            PptxError::InvalidPptx(format!("missing shape properties for {}", s.name))
        })?;
        (pr, "a:xfrm", pr.a("xfrm"), pr.body)
    };
    let Some(n) = old.filter(|n| n.a("off").is_some() && n.a("ext").is_some()) else {
        return Ok(vec![put_child(
            xml,
            parent,
            old,
            at,
            xfrm_xml(tag, x, None),
        )]);
    };
    let mut open = n.open(xml).to_owned();
    for (key, val) in [
        ("rot", x.rot_60k),
        ("flipH", x.flip_h as i32),
        ("flipV", x.flip_v as i32),
    ] {
        if val != 0 || n.attr(key).is_some() {
            open = patch_attr(&open, key, Some(&val.to_string()))?;
        }
    }
    let mut changes = vec![(n.span.start..n.body, open)];
    for (node, k1, v1, k2, v2) in [
        (n.a("off").unwrap(), "x", x.off_x, "y", x.off_y),
        (n.a("ext").unwrap(), "cx", x.ext_cx, "cy", x.ext_cy),
    ] {
        let open = patch_attr(node.open(xml), k1, Some(&v1.to_string()))?;
        changes.push((
            node.span.start..node.body,
            patch_attr(&open, k2, Some(&v2.to_string()))?,
        ));
    }
    Ok(changes)
}

fn rounded((x, y): (f64, f64)) -> (i64, i64) {
    (x.round() as i64, y.round() as i64)
}
fn site(x: &Transform2D, idx: u32) -> (f64, f64) {
    let (w, h) = (x.ext_cx as f64, x.ext_cy as f64);
    let (px, py) = match idx % 4 {
        0 => (w / 2., 0.),
        1 => (0., h / 2.),
        2 => (w / 2., h),
        _ => (w, h / 2.),
    };
    Affine2D::from_shape_xfrm(x).apply_point(px, py)
}
pub fn connection_site_point(xfrm: &Transform2D, site_idx: u32) -> (i64, i64) {
    rounded(site(xfrm, site_idx))
}

fn walk<'a>(parent: &'a Element, map: Affine2D, out: &mut Vec<(&'a Element, Affine2D)>) {
    for s in shapes(parent) {
        out.push((s, map));
        if s.name == "grpSp" {
            let child = inherit::transform(s)
                .map_or(map, |x| compose_group_affine(&map, &x, &child_frame(s)));
            walk(s, child, out);
        }
    }
}

pub fn sync_attached_connectors(
    xml: &str,
    moved_shape_id: u32,
    new_xfrm: &Transform2D,
) -> Result<String> {
    let root = parse(xml)?;
    let mut nodes = vec![];
    walk(tree(&root)?, Affine2D::identity(), &mut nodes);
    let mut targets = BTreeMap::new();
    if let Some(&(s, parent)) = nodes.iter().find(|(n, _)| id(n) == Some(moved_shape_id)) {
        targets.insert(moved_shape_id, (*new_xfrm, parent));
        if s.name == "grpSp" {
            let mut descendants = vec![];
            walk(
                s,
                compose_group_affine(&parent, new_xfrm, &child_frame(s)),
                &mut descendants,
            );
            for (n, map) in descendants {
                if let (Some(i), Some(x)) = (id(n), inherit::transform(n)) {
                    targets.insert(i, (x, map));
                }
            }
        }
    } else {
        targets.insert(moved_shape_id, (*new_xfrm, Affine2D::identity()));
    }
    let mut changes = vec![];
    for (s, map) in nodes.into_iter().filter(|(s, _)| s.name == "cxnSp") {
        let endpoint = |key| {
            let (i, idx) = conn(s, key)?;
            let (target, parent) = targets.get(&i)?;
            let (x, y) = site(target, idx);
            let (x, y) = parent.apply_point(x, y);
            let (x, y) = (x - map.tx, y - map.ty);
            let det = map.a * map.d - map.b * map.c;
            (det != 0.)
                .then(|| rounded(((map.d * x - map.c * y) / det, (map.a * y - map.b * x) / det)))
        };
        let (start, end) = (endpoint("stCxn"), endpoint("endCxn"));
        if start.is_none() && end.is_none() {
            continue;
        }
        let old = inherit::transform(s).unwrap_or_default();
        let transform = Affine2D::from_shape_xfrm(&old);
        let (x1, y1) = start.unwrap_or_else(|| rounded(transform.apply_point(0., 0.)));
        let (x2, y2) = end.unwrap_or_else(|| {
            rounded(transform.apply_point(old.ext_cx as f64, old.ext_cy as f64))
        });
        let new = Transform2D {
            off_x: x1.min(x2),
            off_y: y1.min(y2),
            ext_cx: (x2 - x1).abs(),
            ext_cy: (y2 - y1).abs(),
            flip_h: x1 > x2,
            flip_v: y1 > y2,
            rot_60k: 0,
        };
        changes.extend(edit_xfrm(xml, s, &new)?);
    }
    splice(xml, changes)
}

pub fn move_resize_rotate_shape(
    w: &mut WorkingParts<'_>,
    part: &str,
    shape_id: u32,
    xfrm: &Transform2D,
) -> Result<()> {
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let shape = find_shape(&root, shape_id)?;
    let moved = splice(&xml, edit_xfrm(&xml, shape, xfrm)?)?;
    w.stage(part, sync_attached_connectors(&moved, shape_id, xfrm)?);
    Ok(())
}

fn node_range(s: &Element) -> Range<usize> {
    match &s.alt_wrapper {
        Some(w) if w.single_child => w.span.start..w.span.end,
        _ => s.range(),
    }
}

fn moved_xml(xml: &str, s: &Element) -> Result<String> {
    let Some(wrapper) = s.alt_wrapper.as_ref().filter(|w| !w.single_child) else {
        return Ok(xml[node_range(s)].into());
    };
    let mut open = s.open(xml).to_owned();
    for (prefix, uri) in &wrapper.xmlns {
        if s.namespaces.get(prefix) == Some(uri) {
            let key = if prefix.is_empty() {
                "xmlns".into()
            } else {
                format!("xmlns:{prefix}")
            };
            open = patch_attr(&open, &key, Some(uri))?;
        }
    }
    Ok(open + &xml[s.body..s.span.end])
}

pub fn reorder_shape_z(
    w: &mut WorkingParts<'_>,
    part: &str,
    shape_id: u32,
    index: usize,
) -> Result<()> {
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let (parent, s) = with_parent(&root, shape_id)?;
    let at = shapes(parent)
        .filter(|n| id(n) != Some(shape_id))
        .nth(index)
        .map_or_else(|| before(parent, &["extLst"]), |n| node_range(n).start);
    w.stage(
        part,
        splice(
            &xml,
            vec![
                (node_range(s), String::new()),
                (at..at, moved_xml(&xml, s)?),
            ],
        )?,
    );
    Ok(())
}

fn detach(tree: &Element, removed: &[u32], changes: &mut Vec<Change>) {
    for s in shapes(tree) {
        if id(s).is_some_and(|i| removed.contains(&i)) {
            continue;
        }
        if s.name == "grpSp" {
            detach(s, removed, changes);
        }
        if let Some(pr) = s.p("nvCxnSpPr").and_then(|nv| nv.p("cNvCxnSpPr")) {
            for n in [pr.a("stCxn"), pr.a("endCxn")].into_iter().flatten() {
                if n.num("id").is_some_and(|i| removed.contains(&i)) {
                    changes.push((n.range(), String::new()));
                }
            }
        }
    }
}

// Only prune references lost in this edit, including those in unselected MC branches.
pub(crate) fn removed_rels(
    w: &WorkingParts<'_>,
    part: &str,
    before: &str,
    after: &str,
) -> Result<Vec<Relationship>> {
    fn ids(root: &Element) -> BTreeSet<&str> {
        slide_ops::nodes(root)
            .flat_map(|n| {
                n.attrs.iter().filter_map(|(key, value)| {
                    let (prefix, _) = key.split_once(':')?;
                    (n.namespaces.get(prefix)? == NS_REL).then_some(value.as_str())
                })
            })
            .collect()
    }
    let before = scan(before, None)?;
    let after = scan(after, None)?;
    let rels = w.read_rels(part)?;
    let mut old = ids(&before);
    let mut new = ids(&after);
    // SmartArt drawing IDs live in the data model, not the slide markup.
    if rels.iter().any(|r| {
        r.rel_type.ends_with("/diagramData")
            && old.contains(r.id.as_str())
            && !new.contains(r.id.as_str())
    }) {
        for data in rels.iter().filter(|r| r.rel_type.ends_with("/diagramData")) {
            if let Some(drawing) = diagram_drawing(w, part, &rels, Some(&data.id))? {
                for refs in [&mut old, &mut new] {
                    if refs.contains(data.id.as_str()) {
                        refs.insert(&drawing.id);
                    }
                }
            }
        }
    }
    let mut removed = Vec::new();
    for r in &rels {
        if !old.contains(r.id.as_str()) || new.contains(r.id.as_str()) {
            continue;
        }
        // A notes page has an implicit backlink, sometimes reused for a jump.
        if after.is(NS_PML, "notes") && r.rel_type == REL_SLIDE && !r.is_external() {
            let target = resolve_rel_target(part, &r.target)?;
            if slide_ops::related(w, &target, REL_NOTES_SLIDE)?
                .is_some_and(|p| p.eq_ignore_ascii_case(part))
            {
                continue;
            }
        }
        removed.push(r.clone());
    }
    Ok(removed)
}

pub fn delete_shape(w: &mut WorkingParts<'_>, part: &str, shape_id: u32) -> Result<Vec<u32>> {
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let shape = find_shape(&root, shape_id)?;
    let mut removed = vec![shape_id];
    let mut nodes = vec![];
    walk(shape, Affine2D::identity(), &mut nodes);
    removed.extend(nodes.iter().filter_map(|(n, _)| id(n)));
    let mut edits = vec![(node_range(shape), String::new())];
    detach(tree(&root)?, &removed, &mut edits);
    let updated = splice(&xml, edits)?;
    let lost = removed_rels(w, part, &xml, &updated)?;
    w.stage(part, updated);
    for r in lost {
        w.remove_rel(part, &r.id)?;
        if !r.is_external()
            && matches!(
                r.rel_type.rsplit('/').next(),
                Some(
                    "chart"
                        | "chartEx"
                        | "image"
                        | "video"
                        | "audio"
                        | "media"
                        | "oleObject"
                        | "package"
                        | "diagramData"
                        | "diagramLayout"
                        | "diagramQuickStyle"
                        | "diagramColors"
                        | "diagramDrawing"
                )
            )
        {
            let path = resolve_rel_target(part, &r.target)?;
            if slide_ops::inbound(w, &path)? == 0 {
                let main = slide_ops::related(w, "", REL_OFFICE_DOCUMENT)?
                    .unwrap_or_else(|| "ppt/presentation.xml".into());
                slide_ops::collect(w, &main, &path)?;
            }
        }
    }
    Ok(removed)
}

pub fn group_shapes(w: &mut WorkingParts<'_>, part: &str, shape_ids: &[u32]) -> Result<u32> {
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let wanted: BTreeSet<_> = shape_ids.iter().copied().collect();
    let first = shape_ids
        .first()
        .ok_or_else(|| PptxError::InvalidPptx("empty group".into()))?;
    let (parent, _) = with_parent(&root, *first)?;
    let members: Vec<_> = shapes(parent)
        .filter(|s| id(s).is_some_and(|i| wanted.contains(&i)))
        .collect();
    if members.len() != wanted.len() {
        return Err(PptxError::InvalidPptx(
            "group members must share a parent".into(),
        ));
    }
    let mut bounds = None;
    let mut children = String::new();
    let mut changes = vec![];
    for s in &members {
        let x = inherit::transform(s).ok_or_else(|| {
            PptxError::InvalidPptx("grouping requires explicit shape coordinates".into())
        })?;
        let (l, t, r, b): (i64, i64, i64, i64) =
            bounds.unwrap_or((x.off_x, x.off_y, x.off_x, x.off_y));
        bounds = Some((
            l.min(x.off_x),
            t.min(x.off_y),
            r.max(x.off_x + x.ext_cx),
            b.max(x.off_y + x.ext_cy),
        ));
        children += &moved_xml(&xml, s)?;
        changes.push((node_range(s), String::new()));
    }
    let (l, t, r, b) = bounds.unwrap();
    let x = Transform2D {
        off_x: l,
        off_y: t,
        ext_cx: r - l,
        ext_cy: b - t,
        ..Default::default()
    };
    let frame = GroupChildFrame {
        ch_off_x: l,
        ch_off_y: t,
        ch_ext_cx: r - l,
        ch_ext_cy: b - t,
    };
    let gid = next_shape_id(&scan(&xml, None)?);
    let xf = xfrm_xml("a:xfrm", &x, Some(&frame));
    let group = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{gid}" name="Group {gid}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>{xf}</p:grpSpPr>{children}</p:grpSp>"#
    );
    changes[0].1 = scoped(parent, group);
    w.stage(part, splice(&xml, changes)?);
    Ok(gid)
}

pub fn ungroup_shapes(w: &mut WorkingParts<'_>, part: &str, shape_id: u32) -> Result<Vec<u32>> {
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let (parent, g) = with_parent(&root, shape_id)?;
    if g.name != "grpSp" {
        return Err(PptxError::InvalidPptx(format!(
            "shape {shape_id} is not a group"
        )));
    }
    let frame = child_frame(g);
    let mut ids = vec![];
    let mut changes = vec![];
    let start = g.p("grpSpPr").map_or(g.body, |pr| pr.span.end);
    let end = g.p("extLst").map_or(g.close, |n| n.span.start);
    changes.push((g.span.start..start, String::new()));
    changes.push((end..g.span.end, String::new()));
    for s in shapes(g) {
        if let Some(i) = id(s) {
            ids.push(i);
        }
        if let (Some(x), Some(c)) = (inherit::transform(g), inherit::transform(s)) {
            changes.extend(edit_xfrm(&xml, s, &effective_child_xfrm(&x, &frame, &c))?);
        }
        let mut open = s.open(&xml).to_owned();
        for (prefix, uri) in g.namespaces.iter() {
            if parent.namespaces.get(prefix) != Some(uri) && s.namespaces.get(prefix) == Some(uri) {
                let key = if prefix.is_empty() {
                    "xmlns".into()
                } else {
                    format!("xmlns:{prefix}")
                };
                open = patch_attr(&open, &key, Some(uri))?;
            }
        }
        if open != s.open(&xml) {
            changes.push((s.span.start..s.body, open));
        }
    }
    detach(tree(&root)?, &[shape_id], &mut changes);
    w.stage(part, splice(&xml, changes)?);
    Ok(ids)
}

fn geom_xml(g: &ShapeGeom) -> Result<String> {
    Ok(match g {
        ShapeGeom::Preset { name, av_lst } => {
            let mut xml = format!(r#"<a:prstGeom prst="{}"><a:avLst>"#, xml_escape_attr(name));
            for (key, formula) in av_lst {
                xml += &format!(
                    r#"<a:gd name="{}" fmla="{}"/>"#,
                    xml_escape_attr(key),
                    xml_escape_attr(formula)
                );
            }
            xml + "</a:avLst></a:prstGeom>"
        }
        ShapeGeom::Custom {
            av_lst,
            gd_lst,
            text_rect,
            paths,
        } => {
            let guides = |tag: &str, list: &[GeomGuide]| {
                let mut xml = format!("<a:{tag}>");
                for g in list {
                    xml += &format!(
                        r#"<a:gd name="{}" fmla="{}"/>"#,
                        xml_escape_attr(&g.name),
                        xml_escape_attr(&g.fmla)
                    );
                }
                xml + &format!("</a:{tag}>")
            };
            let rect = text_rect
                .as_ref()
                .map(|r| {
                    format!(
                        r#"<a:rect l="{}" t="{}" r="{}" b="{}"/>"#,
                        xml_escape_attr(&r.l),
                        xml_escape_attr(&r.t),
                        xml_escape_attr(&r.r),
                        xml_escape_attr(&r.b)
                    )
                })
                .unwrap_or_default();
            let mut list = String::new();
            for p in paths {
                let path = format!(
                    "<a:path{}{}{}{}>{}</a:path>",
                    text::attr("w", p.w.map(|v| v.to_string()).as_deref()),
                    text::attr("h", p.h.map(|v| v.to_string()).as_deref()),
                    text::attr("fill", p.fill.as_deref()),
                    text::attr("stroke", p.stroke.map(|s| if s { "1" } else { "0" })),
                    p.xml_cmds
                );
                parse(&path)?;
                list += &path;
            }
            format!(
                "<a:custGeom>{}{}<a:ahLst/><a:cxnLst/>{rect}<a:pathLst>{list}</a:pathLst></a:custGeom>",
                guides("avLst", av_lst),
                guides("gdLst", gd_lst)
            )
        }
    })
}

fn shadow_xml(s: &ShadowSpec) -> Result<String> {
    Ok(format!(
        r#"<a:outerShdw blurRad="{}" dist="{}" dir="{}">{}</a:outerShdw>"#,
        s.blur_emu,
        s.distance_emu,
        s.direction_60k,
        text::render_color_xml(&s.color)?
    ))
}

fn connection_xml(tag: &str, connection: Option<Connection>) -> String {
    connection
        .map(|(id, idx)| format!(r#"<a:{tag} id="{id}" idx="{idx}"/>"#))
        .unwrap_or_default()
}
fn ph_xml(ph: &PlaceholderRef) -> String {
    format!(
        "<p:ph{}{}/>",
        text::attr("type", Some(&ph.kind)),
        text::attr("idx", ph.idx.map(|i| i.to_string()).as_deref())
    )
}
fn nv_xml(
    kind: &str,
    id: u32,
    name: &str,
    title: Option<&str>,
    descr: Option<&str>,
    ph: Option<&PlaceholderRef>,
    connection: &str,
) -> String {
    let title = text::attr("title", title);
    let descr = text::attr("descr", descr);
    let name = xml_escape_attr(name);
    let ph = ph.map(ph_xml).unwrap_or_default();
    format!(
        r#"<p:nv{kind}Pr><p:cNvPr id="{id}" name="{name}"{title}{descr}/><p:cNv{kind}Pr>{connection}</p:cNv{kind}Pr><p:nvPr>{ph}</p:nvPr></p:nv{kind}Pr>"#
    )
}

fn append_shape(
    w: &mut WorkingParts<'_>,
    part: &str,
    build: impl FnOnce(u32) -> String,
) -> Result<u32> {
    let xml = w.read_utf8(part)?;
    let root = scan(&xml, None)?;
    let parent = tree(&root)?;
    let id = next_shape_id(&root);
    let shape = build(id);
    validate_xml10_str(&shape)?;
    let edit = put_child(&xml, parent, None, before(parent, &["extLst"]), shape);
    w.stage(part, splice(&xml, vec![edit])?);
    Ok(id)
}

struct Drawing<'a> {
    geom: Option<&'a ShapeGeom>,
    line: Option<&'a LineSpec>,
    fill: &'a FillSpec,
    shadow: Option<&'a ShadowSpec>,
    body: Option<&'a TextBody>,
    links: Option<[Option<Connection>; 2]>,
}
fn drawing(s: &ShapeNode, connector: bool) -> Result<Drawing<'_>> {
    match &s.kind {
        ShapeKind::Shape {
            geom,
            fill,
            line,
            effects,
            text,
        } if !connector => Ok(Drawing {
            geom: geom.as_ref(),
            line: line.as_deref(),
            fill,
            shadow: effects.outer_shadow.as_ref(),
            body: text.as_deref(),
            links: None,
        }),
        ShapeKind::Connector {
            geom,
            line,
            start_cxn,
            end_cxn,
        } if connector => Ok(Drawing {
            geom: geom.as_ref(),
            line: line.as_deref(),
            fill: &FillSpec::Inherit,
            shadow: None,
            body: None,
            links: Some([*start_cxn, *end_cxn]),
        }),
        _ => Err(PptxError::InvalidPptx("wrong shape kind".into())),
    }
}

fn add_drawing(
    w: &mut WorkingParts<'_>,
    part: &str,
    s: &ShapeNode,
    connector: bool,
) -> Result<u32> {
    let d = drawing(s, connector)?;
    let (tag, kind, connections) = if let Some([start, end]) = d.links {
        (
            "cxnSp",
            "CxnSp",
            connection_xml("stCxn", start) + &connection_xml("endCxn", end),
        )
    } else {
        ("sp", "Sp", String::new())
    };
    let mut pr = s
        .raw_xfrm
        .as_ref()
        .map(|x| xfrm_xml("a:xfrm", x, None))
        .unwrap_or_default();
    if let Some(g) = d.geom {
        pr += &geom_xml(g)?;
    } else if connector {
        pr += r#"<a:prstGeom prst="line"><a:avLst/></a:prstGeom>"#;
    }
    pr += &text::render_fill_xml(d.fill)?;
    if let Some(l) = d.line {
        pr += &text::render_line_xml(l)?;
    }
    if let Some(sh) = d.shadow {
        pr += &format!("<a:effectLst>{}</a:effectLst>", shadow_xml(sh)?);
    }
    let body = d
        .body
        .map(|t| text::render_text_body_with_rels(w, part, "p:txBody", t, None, &w.slide_ids()?))
        .transpose()?
        .unwrap_or_default();
    append_shape(w, part, |id| {
        let nv = nv_xml(
            kind,
            id,
            &s.name,
            s.alt_title.as_deref(),
            s.alt_desc.as_deref(),
            s.placeholder.as_ref(),
            &connections,
        );
        format!("<p:{tag}>{nv}<p:spPr>{pr}</p:spPr>{body}</p:{tag}>")
    })
}

pub fn add_shape(w: &mut WorkingParts<'_>, part: &str, shape: &ShapeNode) -> Result<u32> {
    add_drawing(w, part, shape, false)
}
pub fn add_connector(w: &mut WorkingParts<'_>, part: &str, shape: &ShapeNode) -> Result<u32> {
    add_drawing(w, part, shape, true)
}

const FILLS: &[&str] = &[
    "noFill",
    "solidFill",
    "gradFill",
    "blipFill",
    "pattFill",
    "grpFill",
];
fn fill_node(pr: &Element) -> Option<&Element> {
    pr.children
        .iter()
        .find(|n| n.uri == NS_DML && FILLS.contains(&n.name.as_str()))
}

fn update_drawing(
    w: &mut WorkingParts<'_>,
    part: &str,
    shape: &ShapeNode,
    connector: bool,
) -> Result<()> {
    let d = drawing(shape, connector)?;
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let s = find_shape(&root, shape.id)?;
    if s.name != if connector { "cxnSp" } else { "sp" } {
        return Err(PptxError::InvalidPptx("wrong shape kind".into()));
    }
    let slide_ids = w.slide_ids()?;
    let old_node = Reader {
        parts: w,
        xml: &xml,
        part,
        rels: &w.read_rels(part)?,
        inheritance: &Inheritance::default(),
        slide_ids: &slide_ids,
    }
    .node(s, Frame::root())?;
    let previous = drawing(&old_node, connector)?;
    let nv = nv(s).unwrap();
    let info = nv.p("cNvPr").unwrap();
    let mut open = info.open(&xml).to_owned();
    for (key, value) in [
        ("name", Some(shape.name.as_str())),
        ("title", shape.alt_title.as_deref()),
        ("descr", shape.alt_desc.as_deref()),
    ] {
        if info.attr(key) != value {
            open = patch_attr(&open, key, value)?;
        }
    }
    let mut edits = vec![(info.span.start..info.body, open)];
    if let Some(pr) = nv.p("nvPr") {
        if old_node.placeholder != shape.placeholder {
            edits.push(put_child(
                &xml,
                pr,
                pr.p("ph"),
                pr.body,
                shape.placeholder.as_ref().map(ph_xml).unwrap_or_default(),
            ));
        }
    }
    if let Some([start, end]) = d.links.filter(|_| d.links != previous.links) {
        let c = nv
            .p("cNvCxnSpPr")
            .ok_or_else(|| PptxError::InvalidPptx("missing connector properties".into()))?;
        if c.open(&xml).ends_with("/>") {
            let links = scoped(c, connection_xml("stCxn", start))
                + &scoped(c, connection_xml("endCxn", end));
            edits.push(expand(&xml, c, links));
        } else {
            for (key, value) in [("stCxn", start), ("endCxn", end)] {
                let at = if key == "stCxn" {
                    before(c, &["endCxn", "extLst"])
                } else {
                    before(c, &["extLst"])
                };
                edits.push(put_child(&xml, c, c.a(key), at, connection_xml(key, value)));
            }
        }
    }
    let pr = s
        .p("spPr")
        .ok_or_else(|| PptxError::InvalidPptx("missing spPr".into()))?;
    if shape.raw_xfrm.is_none() {
        if let Some(x) = pr.a("xfrm") {
            edits.push((x.range(), String::new()));
        }
    }
    let old_geom = pr.a("prstGeom").or_else(|| pr.a("custGeom"));
    let mut pending = String::new();
    let mut property = |old: Option<&Element>, at, new: String| {
        if pr.open(&xml).ends_with("/>") {
            pending += &scoped(pr, new);
        } else {
            edits.push(put_child(&xml, pr, old, at, new));
        }
    };
    let effects = ["effectLst", "effectDag", "scene3d", "sp3d", "extLst"];
    let after_line = before(pr, &effects);
    let after_fill = pr.a("ln").map_or(after_line, |l| l.span.start);
    if previous.geom != d.geom {
        property(
            old_geom,
            fill_node(pr).map_or(after_fill, |n| n.span.start),
            d.geom.map(geom_xml).transpose()?.unwrap_or_default(),
        );
    }
    if previous.fill != d.fill {
        property(fill_node(pr), after_fill, text::render_fill_xml(d.fill)?);
    }
    if previous.line != d.line {
        property(
            pr.a("ln"),
            after_line,
            d.line
                .map(text::render_line_xml)
                .transpose()?
                .unwrap_or_default(),
        );
    }
    if previous.shadow != d.shadow {
        let new = d.shadow.map(shadow_xml).transpose()?.unwrap_or_default();
        if let Some(lst) = pr.a("effectLst") {
            edits.push(put_child(
                &xml,
                lst,
                lst.a("outerShdw"),
                before(lst, &["prstShdw", "reflection", "softEdge"]),
                new,
            ));
        } else {
            property(
                None,
                after_line,
                format!("<a:effectLst>{new}</a:effectLst>"),
            );
        }
    }
    if !pending.is_empty() {
        edits.push(expand(&xml, pr, pending));
    }
    if previous.body != d.body {
        if let Some(body) = d.body {
            edits.push(text::text_change(w, part, &xml, s, body, &slide_ids)?);
        } else if let Some(old) = s.p("txBody") {
            edits.push((old.range(), String::new()));
        }
    }
    let updated = splice(&xml, edits)?;
    validate_xml10_str(&updated)?;
    let updated = if let Some(x) = shape.raw_xfrm.filter(|x| Some(*x) != inherit::transform(s)) {
        let root = parse(&updated)?;
        let moved = splice(
            &updated,
            edit_xfrm(&updated, find_shape(&root, shape.id)?, &x)?,
        )?;
        sync_attached_connectors(&moved, shape.id, &x)?
    } else {
        updated
    };
    if previous.body != d.body {
        return text::stage_text_edit(w, part, &xml, updated);
    }
    w.stage(part, updated);
    Ok(())
}
pub fn update_shape(w: &mut WorkingParts<'_>, part: &str, shape: &ShapeNode) -> Result<()> {
    update_drawing(w, part, shape, false)
}
pub fn update_connector(w: &mut WorkingParts<'_>, part: &str, shape: &ShapeNode) -> Result<()> {
    update_drawing(w, part, shape, true)
}

fn add_media(w: &mut WorkingParts<'_>, part: &str, bytes: &[u8]) -> Result<String> {
    let image = media::sniff_image(bytes)
        .ok_or_else(|| PptxError::InvalidPptx("unrecognized image".into()))?;
    let ext = match image.mime {
        "image/svg+xml" => "svg",
        "image/jpeg" => "jpg",
        other => other.trim_start_matches("image/"),
    };
    let path = w.next_part_path("ppt/media/image", ext);
    w.ensure_ct_for_part(&path, ext, image.mime)?;
    let id = w.ensure_rel(part, REL_IMAGE, &text::relative_path(part, &path), false)?;
    w.stage(&path, bytes);
    Ok(id)
}

pub fn add_picture(
    w: &mut WorkingParts<'_>,
    part: &str,
    bytes: &[u8],
    xfrm: &Transform2D,
    alt_desc: Option<&str>,
) -> Result<u32> {
    let none = PictureEffects::default();
    add_picture_with(w, part, bytes, None, xfrm, None, alt_desc, None, &none)
}

/// [PptxEdit::AddPicture]. With `svg`, `bytes` is its PNG fallback.
#[allow(clippy::too_many_arguments)]
pub fn add_picture_with(
    w: &mut WorkingParts<'_>,
    part: &str,
    bytes: &[u8],
    svg: Option<&[u8]>,
    xfrm: &Transform2D,
    alt_title: Option<&str>,
    alt_desc: Option<&str>,
    crop: Option<&CropRect>,
    effects: &PictureEffects,
) -> Result<u32> {
    if svg.is_some() || *effects != PictureEffects::default() {
        return Err(PptxError::Unsupported(
            "SVG picture or picture effects".into(),
        ));
    }
    validate_xml10_str(alt_title.unwrap_or_default())?;
    validate_xml10_str(alt_desc.unwrap_or_default())?;
    let rid = xml_escape_attr(&add_media(w, part, bytes)?);
    let x = xfrm_xml("a:xfrm", xfrm, None);
    let crop = crop.map(text::crop_xml).unwrap_or_default();
    append_shape(w, part, |id| {
        let nv = nv_xml(
            "Pic",
            id,
            &format!("Picture {id}"),
            alt_title,
            alt_desc,
            None,
            "",
        );
        format!(
            r#"<p:pic>{nv}<p:blipFill><a:blip r:embed="{rid}"/>{crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{x}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#
        )
    })
}

/// Use a fresh media part so shared image references keep the original bytes.
pub fn update_picture(
    w: &mut WorkingParts<'_>,
    part: &str,
    shape_id: u32,
    bytes: Option<&[u8]>,
    crop: Option<&CropRect>,
) -> Result<()> {
    update_picture_with(w, part, shape_id, bytes, None, crop, None, None, None)
}

/// [PptxEdit::UpdatePicture]. None keeps the current value.
#[allow(clippy::too_many_arguments)]
pub fn update_picture_with(
    w: &mut WorkingParts<'_>,
    part: &str,
    shape_id: u32,
    bytes: Option<&[u8]>,
    svg: Option<&[u8]>,
    crop: Option<&CropRect>,
    alt_title: Option<&str>,
    alt_desc: Option<&str>,
    effects: Option<&PictureEffects>,
) -> Result<()> {
    if svg.is_some() || alt_title.is_some() || alt_desc.is_some() || effects.is_some() {
        return Err(PptxError::Unsupported(
            "picture SVG, alt text or effects update".into(),
        ));
    }
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let s = find_shape(&root, shape_id)?;
    let fill = s
        .p("blipFill")
        .ok_or_else(|| PptxError::NotFound(format!("picture {shape_id}")))?;
    let mut changes = vec![];
    let mut old_ids = vec![];
    if let Some(bytes) = bytes {
        let blip = fill
            .a("blip")
            .ok_or_else(|| PptxError::InvalidPptx("missing image blip".into()))?;
        let rid = add_media(w, part, bytes)?;
        if let Some(old) = blip.attr_ns(NS_REL, "embed") {
            old_ids.push(old);
        }
        changes.push((
            blip.span.start..blip.body,
            text::patch_rel_attr(&xml, blip, "embed", Some(&rid))?,
        ));
        if let Some(svg) = descendant(blip, NS_SVG_BLIP, "svgBlip") {
            if let Some(old) = svg.attr_ns(NS_REL, "embed") {
                old_ids.push(old);
            }
            changes.push((svg.range(), String::new()));
        }
    }
    if let Some(crop) = crop {
        changes.push(put_child(
            &xml,
            fill,
            fill.a("srcRect"),
            before(fill, &["tile", "stretch"]),
            text::crop_xml(crop),
        ));
    }
    let updated = splice(&xml, changes)?;
    for id in old_ids {
        text::remove_unused_rel(w, part, &updated, id)?;
    }
    w.stage(part, updated);
    Ok(())
}

pub fn set_slide_background(w: &mut WorkingParts<'_>, part: &str, fill: &FillSpec) -> Result<()> {
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let at = tree(&root)?.span.start;
    let slide = root.p("cSld").unwrap();
    let bg = slide.p("bg");
    let new = text::render_fill_xml(fill)?;
    let edit = if new.is_empty() {
        put_child(&xml, slide, bg, at, new)
    } else if let Some(pr) = bg.and_then(|b| b.p("bgPr")) {
        put_child(&xml, pr, fill_node(pr), pr.body, new)
    } else {
        put_child(
            &xml,
            slide,
            bg,
            at,
            format!("<p:bg><p:bgPr>{new}</p:bgPr></p:bg>"),
        )
    };
    w.stage(part, splice(&xml, vec![edit])?);
    Ok(())
}

/// [PptxEdit::AddMedia]: an audio or video poster picture.
pub fn add_media_shape(
    _w: &mut WorkingParts<'_>,
    _part: &str,
    _xfrm: &Transform2D,
    _media: &MediaInput,
) -> Result<u32> {
    Err(PptxError::Unsupported("audio and video".into()))
}

/// [PptxEdit::UpdateSmartArtText]: the data model and its drawing together.
pub fn update_smart_art_text(
    _w: &mut WorkingParts<'_>,
    _part: &str,
    _shape_id: u32,
    _model_id: &str,
    _text: &str,
) -> Result<()> {
    Err(PptxError::Unsupported("SmartArt text edit".into()))
}

/// [PptxEdit::SetShapeLock].
pub fn set_shape_lock(
    _w: &mut WorkingParts<'_>,
    _part: &str,
    _shape_id: u32,
    _lock: &ShapeLock,
) -> Result<()> {
    Err(PptxError::Unsupported("shape locks".into()))
}
