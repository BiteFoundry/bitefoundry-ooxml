//! Slide drawing tree, group transforms and span-based shape edits.
use crate::{
    charts, inherit, media,
    overlay::{content_type_in, CONTENT_TYPES},
    slide_ops, tables, text,
    theme::{self, StyleMatrix, ThemeStyle},
    types::*,
    xml_util::*,
    Inheritance, Theme, WorkingParts,
};
use bitefoundry_opc::{resolve_rel_target, Relationship};
use std::{
    cell::OnceCell,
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
    /// Map a point in the local `[0,cx] × [0,cy]` rectangle to parent coordinates.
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
                "sp" | "pic" | "grpSp" | "cxnSp" | "graphicFrame" | "contentPart"
            )
    })
}
fn nv(s: &Element) -> Option<&Element> {
    s.children
        .iter()
        .find(|n| (n.uri == NS_PML || n.uri == NS_P14) && c_nv_pr(n).is_some())
}
/// `p:cNvPr`, or `p14:cNvPr` on ink content parts.
fn c_nv_pr(nv: &Element) -> Option<&Element> {
    nv.p("cNvPr").or_else(|| nv.child(NS_P14, "cNvPr"))
}
fn id(s: &Element) -> Option<u32> {
    c_nv_pr(nv(s)?)?.num("id")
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
            .filter(|n| n.is(NS_PML, "cNvPr") || n.is(NS_P14, "cNvPr"))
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
    /// `[Content_Types].xml`, parsed on first use by a media shape.
    types: &'a OnceCell<Element>,
}
impl Reader<'_> {
    fn content_type(&self, part: &str) -> Result<Option<String>> {
        let types = match self.types.get() {
            Some(types) => types,
            None => {
                let types = parse(&self.parts.read_utf8(CONTENT_TYPES)?)?;
                self.types.get_or_init(|| types)
            }
        };
        Ok(content_type_in(types, part).map(|(ct, _)| ct))
    }
    fn target(&self, id: &str) -> Result<Option<String>> {
        self.rels
            .iter()
            .find(|r| r.id == id && !r.is_external())
            .map(|r| resolve_rel_target(self.part, &r.target))
            .transpose()
            .map_err(Into::into)
    }
    fn graphic(
        &self,
        s: &Element,
        shape_id: u32,
        frame: Frame,
        x: Option<Transform2D>,
    ) -> Result<GraphicFrameKind> {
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
                let raw_family = if !self.parts.has_part(&path) {
                    (uri == NS_CHART_EX).then(|| "chartEx".into())
                } else {
                    match charts::parse_chart(self.parts, &path, shape_id, rid) {
                        Ok(summary) => return Ok(GraphicFrameKind::Chart(Box::new(summary))),
                        Err(PptxError::Unsupported(_)) if uri == NS_CHART_EX => {
                            Some("chartEx".into())
                        }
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
            NS_DGM => {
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
                let fallback_shapes = match &fallback_drawing {
                    Some(p) if self.parts.has_part(p) => self.diagram_shapes(p, frame, x)?,
                    _ => vec![],
                };
                let model = dm.map(|id| self.target(id)).transpose()?.flatten();
                let nodes = match model.filter(|p| self.parts.has_part(p)) {
                    Some(p) => smart_art_nodes(&parse(&self.parts.read_utf8(&p)?)?),
                    None => vec![],
                };
                GraphicFrameKind::SmartArt {
                    rel_ids,
                    fallback_drawing,
                    nodes,
                    fallback_shapes,
                }
            }
            "http://schemas.openxmlformats.org/presentationml/2006/ole" => {
                let ole = descendant(data, NS_PML, "oleObj");
                GraphicFrameKind::Ole(OleNode {
                    prog_id: ole.and_then(|o| o.attr("progId")).map(Into::into),
                    preview_pic: ole
                        .and_then(|o| descendant(o, NS_PML, "pic"))
                        .map(|p| self.node(p, frame, &FillSpec::Inherit))
                        .transpose()?
                        .map(Box::new),
                })
            }
            _ => GraphicFrameKind::Unknown { uri: uri.into() },
        })
    }

    /// A diagram drawing's dsp: shapes use the p: grammar, so read them under the PML URI.
    fn diagram_shapes(
        &self,
        path: &str,
        frame: Frame,
        x: Option<Transform2D>,
    ) -> Result<Vec<ShapeNode>> {
        let src = self.parts.read_utf8(path)?;
        let xml = src.replace(NS_DSP, NS_PML);
        let root = parse(&xml)?;
        let Some(tree) = root.p("spTree") else {
            return Ok(vec![]);
        };
        let rels = self.parts.read_rels(path)?;
        let reader = Reader {
            xml: &xml,
            part: path,
            rels: &rels,
            ..*self
        };
        // The drawing's coordinates start at the frame origin.
        let inner = x.map_or(frame, |x| {
            frame.group(
                &x,
                &GroupChildFrame {
                    ch_off_x: 0,
                    ch_off_y: 0,
                    ch_ext_cx: x.ext_cx,
                    ch_ext_cy: x.ext_cy,
                },
            )
        });
        let mut shapes = reader.children(tree, inner, &FillSpec::Inherit)?;
        let at: Vec<_> = src.match_indices(NS_DSP).map(|(i, _)| i).collect();
        for s in &mut shapes {
            unshift(s, &at, NS_PML.len() - NS_DSP.len());
        }
        Ok(shapes)
    }

    fn children(
        &self,
        parent: &Element,
        frame: Frame,
        group_fill: &FillSpec,
    ) -> Result<Vec<ShapeNode>> {
        shapes(parent)
            .map(|s| self.node(s, frame, group_fill))
            .collect()
    }

    /// The theme style a p:style reference names. Without the theme entry,
    /// the reference's own color is a solid fill, as before themes were read.
    fn style(&self, kind: StyleMatrix, r: Option<&StyleMatrixRef>) -> Option<ThemeStyle> {
        let r = r.filter(|r| r.idx != 0)?;
        if let Some(style) = self.inheritance.theme.resolve_style_matrix(kind, r) {
            return Some(style);
        }
        let fill = FillSpec::Solid(r.color.clone()?);
        match kind {
            StyleMatrix::Fill => Some(ThemeStyle::Fill(fill)),
            StyleMatrix::Line => Some(ThemeStyle::Line(LineSpec {
                fill,
                ..Default::default()
            })),
            StyleMatrix::Effect => None,
        }
    }

    fn media(&self, nv: &Element, poster: &str) -> Result<Option<MediaNode>> {
        let Some(pr) = nv.p("nvPr") else {
            return Ok(None);
        };
        let file = pr.children.iter().find(|n| {
            n.uri == NS_DML
                && matches!(
                    n.name.as_str(),
                    "audioFile" | "videoFile" | "wavAudioFile" | "quickTimeFile"
                )
        });
        let embedded = pr
            .p("extLst")
            .into_iter()
            .flat_map(|l| &l.children)
            .find_map(|e| e.child(NS_P14, "media"))
            .and_then(|m| m.attr_ns(NS_REL, "embed"));
        let linked = file.and_then(|f| f.attr_ns(NS_REL, "link").or(f.attr_ns(NS_REL, "embed")));
        if file.is_none() && embedded.is_none() {
            return Ok(None);
        }
        let path = match embedded.map(|id| self.target(id)).transpose()?.flatten() {
            Some(p) => Some(p),
            None => linked.map(|id| self.target(id)).transpose()?.flatten(),
        };
        let mime = match &path {
            Some(p) => self.content_type(p)?,
            None => None,
        };
        let kind = match file.map(|f| f.name.as_str()) {
            Some("videoFile" | "quickTimeFile") => MediaKind::Video,
            Some(_) => MediaKind::Audio,
            None if mime.as_deref().is_some_and(|m| m.starts_with("audio/")) => MediaKind::Audio,
            None => MediaKind::Video,
        };
        let name = file
            .and_then(|f| f.attr("name"))
            .or_else(|| nv.p("cNvPr")?.attr("name"))
            .filter(|n| !n.is_empty());
        Ok(Some(MediaNode {
            kind,
            media_part_path: path,
            poster_part_path: (!poster.is_empty()).then(|| poster.into()),
            name: name.map(Into::into),
            mime,
        }))
    }

    fn ink(&self, s: &Element, frame: Frame) -> Result<ShapeNode> {
        let info = nv(s).and_then(c_nv_pr);
        let raw_xfrm = s.child(NS_P14, "xfrm").and_then(xfrm_of);
        let part_path = s
            .attr_ns(NS_REL, "id")
            .map(|id| self.target(id))
            .transpose()?
            .flatten();
        let strokes = match &part_path {
            Some(p) if self.parts.has_part(p) => ink_strokes(&parse(&self.parts.read_utf8(p)?)?),
            _ => vec![],
        };
        let attr = |k| info.and_then(|n| n.attr(k));
        Ok(ShapeNode {
            id: info.and_then(|n| n.num("id")).unwrap_or_default(),
            name: attr("name").unwrap_or_default().into(),
            alt_title: attr("title").map(Into::into),
            alt_desc: attr("descr").map(Into::into),
            placeholder: None,
            raw_xfrm,
            effective_xfrm: raw_xfrm.map(|x| frame.child(&x)),
            xml_span: s.span,
            style: None,
            locks: ShapeLock::default(),
            kind: ShapeKind::Ink { part_path, strokes },
        })
    }

    fn node(&self, s: &Element, frame: Frame, group_fill: &FillSpec) -> Result<ShapeNode> {
        if s.name == "contentPart" {
            return self.ink(s, frame);
        }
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
        let style = s.p("style").map(inherit::shape_style);
        let refs = |pick: fn(&ShapeStyleRef) -> &StyleMatrixRef| style.as_ref().map(pick);
        let mut line = pr.and_then(|p| p.a("ln")).map(text::parse_line);
        if let Some(ThemeStyle::Line(base)) = self.style(StyleMatrix::Line, refs(|s| &s.ln_ref)) {
            line = Some(match line {
                None => base,
                Some(mut ln) => {
                    if ln.fill == FillSpec::Inherit {
                        ln.fill = base.fill;
                    }
                    ln.width_emu = ln.width_emu.or(base.width_emu);
                    ln.dash = ln.dash.or(base.dash);
                    ln.cap = ln.cap.or(base.cap);
                    ln.join = ln.join.or(base.join);
                    ln.compound = ln.compound.or(base.compound);
                    ln.align = ln.align.or(base.align);
                    ln
                }
            });
        }
        let line = line.map(Box::new);
        let kind = match s.name.as_str() {
            "sp" => {
                let mut fill = pr.map(text::parse_fill).unwrap_or_default();
                if fill == FillSpec::Group && *group_fill != FillSpec::Inherit {
                    fill = group_fill.clone();
                }
                if fill == FillSpec::Inherit {
                    if let Some(ThemeStyle::Fill(f)) =
                        self.style(StyleMatrix::Fill, refs(|s| &s.fill_ref))
                    {
                        fill = f;
                    }
                }
                let effects = match pr.and_then(|p| p.a("effectLst")) {
                    Some(lst) => text::parse_effects(lst),
                    None => match self.style(StyleMatrix::Effect, refs(|s| &s.effect_ref)) {
                        Some(ThemeStyle::Effect(e)) => e,
                        _ => EffectSpec::default(),
                    },
                };
                let text = s
                    .p("txBody")
                    .map(|t| text::parse_text_body(t, self.part, self.rels, self.slide_ids))
                    .transpose()?
                    .map(Box::new);
                ShapeKind::Shape {
                    geom,
                    fill,
                    line,
                    effects,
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
                let part_path = self.target(rid)?.unwrap_or_default();
                let media = self.media(nv, &part_path)?;
                ShapeKind::Picture {
                    rel_id: rid.into(),
                    part_path,
                    svg_part_path: svg.map(|id| self.target(id)).transpose()?.flatten(),
                    crop: fill.and_then(text::crop),
                    geom,
                    line,
                    effects: picture_effects(fill),
                    media,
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
                    children: self.children(s, next, &group_fill_of(s, group_fill))?,
                }
            }
            _ => ShapeKind::GraphicFrame(self.graphic(s, id, frame, local)?),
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
            style,
            locks: locks(nv),
            kind,
        })
    }
}

/// The fill a child's a:grpFill takes inside this group.
fn group_fill_of(g: &Element, outer: &FillSpec) -> FillSpec {
    match g.p("grpSpPr").map(text::parse_fill).unwrap_or_default() {
        FillSpec::Group => outer.clone(),
        own => own,
    }
}

/// The fill an a:grpFill on shape `wanted` takes from its enclosing groups.
fn group_fill_for(parent: &Element, wanted: u32, outer: &FillSpec) -> Option<FillSpec> {
    shapes(parent).find_map(|s| {
        if id(s) == Some(wanted) {
            Some(outer.clone())
        } else if s.name == "grpSp" {
            group_fill_for(s, wanted, &group_fill_of(s, outer))
        } else {
            None
        }
    })
}

/// The theme a slide, layout or master part takes style references from.
fn part_theme(w: &WorkingParts<'_>, part: &str) -> Result<Theme> {
    let layout = slide_ops::related(w, part, REL_SLIDE_LAYOUT)?;
    let owner = layout.as_deref().unwrap_or(part);
    let master = slide_ops::related(w, owner, REL_SLIDE_MASTER)?;
    let mut theme = match slide_ops::related(w, master.as_deref().unwrap_or(owner), REL_THEME)? {
        Some(t) => Theme::parse(&w.read_utf8(&t)?)?,
        None => Theme::default(),
    };
    for p in layout.as_deref().into_iter().chain([part]) {
        if let Some(o) = slide_ops::related(w, p, REL_THEME_OVERRIDE)? {
            theme.apply_override(&w.read_utf8(&o)?)?;
        }
    }
    Ok(theme)
}

fn locks(nv: &Element) -> ShapeLock {
    let lock = nv
        .children
        .iter()
        .filter(|c| c.uri == NS_PML && c.name.starts_with("cNv") && c.name != "cNvPr")
        .flat_map(|c| &c.children)
        .find(|n| n.uri == NS_DML && n.name.ends_with("Locks"));
    let on = |k| lock.and_then(|l| l.flag(k)).unwrap_or_default();
    ShapeLock {
        no_move: on("noMove"),
        no_resize: on("noResize"),
        no_select: on("noSelect"),
        no_rot: on("noRot"),
        no_change_aspect: on("noChangeAspect"),
    }
}

fn picture_effects(fill: Option<&Element>) -> PictureEffects {
    let Some(fill) = fill else {
        return PictureEffects::default();
    };
    let blip = fill.a("blip");
    let effect = |name| blip.and_then(|b| b.a(name));
    let pct = |n: &Element, k| n.attr(k).and_then(theme::percent);
    let lum = effect("lum");
    PictureEffects {
        alpha_mod_fix: effect("alphaModFix").map(|n| pct(n, "amt").unwrap_or(100_000)),
        lum_bright: lum.and_then(|n| pct(n, "bright")),
        lum_contrast: lum.and_then(|n| pct(n, "contrast")),
        grayscale: effect("grayscl").is_some(),
        duotone: effect("duotone").and_then(|d| {
            let mut colors = d.children.iter().filter_map(text::parse_deferred_color);
            Some((colors.next()?, colors.next()?))
        }),
        tile: fill.a("tile").map(|t| BlipTile {
            tx_emu: t.num("tx").unwrap_or_default(),
            ty_emu: t.num("ty").unwrap_or_default(),
            sx: pct(t, "sx").unwrap_or(100_000),
            sy: pct(t, "sy").unwrap_or(100_000),
            flip: t.attr("flip").map(Into::into),
            align: t.attr("algn").map(Into::into),
        }),
        fill_rect: fill
            .a("stretch")
            .and_then(|s| s.a("fillRect"))
            .filter(|r| !r.attrs.is_empty())
            .map(|r| {
                let [left, top, right, bottom] =
                    ["l", "t", "r", "b"].map(|k| pct(r, k).unwrap_or_default());
                CropRect {
                    left,
                    top,
                    right,
                    bottom,
                }
            }),
        r_link: blip.and_then(|b| b.attr_ns(NS_REL, "link")).map(Into::into),
    }
}

// Map spans from the URI-rewritten drawing back to its source text.
fn unshift(n: &mut ShapeNode, at: &[usize], grow: usize) {
    let back = |p: usize| {
        p - grow
            * at.iter()
                .enumerate()
                .filter(|&(j, &a)| a + j * grow < p)
                .count()
    };
    n.xml_span = XmlSpan {
        start: back(n.xml_span.start),
        end: back(n.xml_span.end),
    };
    if let ShapeKind::Group { children, .. } = &mut n.kind {
        for c in children {
            unshift(c, at, grow);
        }
    }
}

fn smart_art_nodes(model: &Element) -> Vec<SmartArtNode> {
    let list = |name| {
        model
            .child(NS_DGM, name)
            .into_iter()
            .flat_map(|l| &l.children)
    };
    let parents: BTreeMap<&str, &str> = list("cxnLst")
        .filter(|c| c.is(NS_DGM, "cxn") && c.attr("type").is_none_or(|t| t == "parOf"))
        .filter_map(|c| Some((c.attr("destId")?, c.attr("srcId")?)))
        .collect();
    list("ptLst")
        .filter(|p| {
            p.is(NS_DGM, "pt") && matches!(p.attr("type").unwrap_or("node"), "node" | "asst")
        })
        .filter_map(|p| {
            let id = p.attr("modelId")?;
            Some(SmartArtNode {
                model_id: id.into(),
                parent_id: parents.get(id).map(|s| s.to_string()),
                text: p.child(NS_DGM, "t").map(body_text).unwrap_or_default(),
            })
        })
        .collect()
}

fn body_text(body: &Element) -> String {
    body.children
        .iter()
        .filter(|p| p.is(NS_DML, "p"))
        .map(|p| {
            p.children
                .iter()
                .filter(|r| r.is(NS_DML, "r") || r.is(NS_DML, "fld"))
                .filter_map(|r| r.a("t"))
                .map(|t| t.text.as_str())
                .collect::<String>()
        })
        .collect::<Vec<_>>()
        .join("\n")
}

const NS_INKML: &str = "http://www.w3.org/2003/InkML";

fn ink_strokes(root: &Element) -> Vec<InkStroke> {
    let all: Vec<&Element> = slide_ops::nodes(root)
        .filter(|n| n.uri == NS_INKML)
        .collect();
    let emu = |units: &str| {
        Some(match units {
            "cm" => 360_000.,
            "mm" => 36_000.,
            "in" => 914_400.,
            "pt" => 12_700.,
            "himetric" => 360.,
            _ => return None,
        })
    };
    // Trace values count 1/resolution units of the X channel; PowerPoint writes 1/1000 cm.
    let scale = all
        .iter()
        .find(|n| {
            n.name == "channelProperty"
                && n.attr("channel") == Some("X")
                && n.attr("name") == Some("resolution")
        })
        .and_then(|n| {
            let per = emu(n.attr("units")?.strip_prefix("1/")?)?;
            Some(per / n.num::<f64>("value").filter(|v| *v > 0.)?)
        })
        .unwrap_or(360.);
    let property = |brush: Option<&str>, name: &str| {
        let id = brush?.trim_start_matches('#');
        all.iter()
            .find(|n| n.name == "brush" && n.attr("xml:id") == Some(id))?
            .children
            .iter()
            .find(|p| p.name == "brushProperty" && p.attr("name") == Some(name))
    };
    let mut strokes: Vec<InkStroke> = all
        .iter()
        .filter(|n| n.name == "trace")
        .map(|t| {
            let brush = t.attr("brushRef");
            InkStroke {
                points: trace_points(&t.text)
                    .into_iter()
                    .map(|(x, y)| ((x * scale).round() as i64, (y * scale).round() as i64))
                    .collect(),
                color: property(brush, "color").and_then(|p| hex_color(p.attr("value")?)),
                width_emu: property(brush, "width").and_then(|p| {
                    let v = p.num::<f64>("value")? * emu(p.attr("units").unwrap_or("cm"))?;
                    Some(v.round() as i64)
                }),
            }
        })
        .collect();
    // The content part frame is the bounding box of the ink.
    let min = |f: fn(&(i64, i64)) -> i64| strokes.iter().flat_map(|s| &s.points).map(f).min();
    if let (Some(x0), Some(y0)) = (min(|p| p.0), min(|p| p.1)) {
        for p in strokes.iter_mut().flat_map(|s| &mut s.points) {
            *p = (p.0 - x0, p.1 - y0);
        }
    }
    strokes
}

/// InkML points: explicit values, or ' first and " second differences that
/// stay in effect for their channel until the next prefix.
fn trace_points(text: &str) -> Vec<(f64, f64)> {
    let mut channels: Vec<(f64, f64, u8)> = vec![];
    let mut out = vec![];
    for point in text.split(',') {
        let b = point.as_bytes();
        let (mut i, mut ch) = (0, 0);
        while i < b.len() {
            let mode = match b[i] {
                c @ (b'!' | b'\'' | b'"') => {
                    i += 1;
                    Some(c)
                }
                c if c.is_ascii_whitespace() => {
                    i += 1;
                    continue;
                }
                _ => None,
            };
            let start = i;
            while i < b.len()
                && (b[i].is_ascii_digit() || b[i] == b'.' || (i == start && b[i] == b'-'))
            {
                i += 1;
            }
            let Ok(v) = point[start..i].parse::<f64>() else {
                i += usize::from(i == start && mode.is_none());
                continue;
            };
            if channels.len() <= ch {
                channels.push((0., 0., b'!'));
            }
            let c = &mut channels[ch];
            c.2 = mode.unwrap_or(c.2);
            match c.2 {
                b'\'' => c.1 = v,
                b'"' => c.1 += v,
                _ => c.1 = v - c.0,
            }
            c.0 += c.1;
            ch += 1;
        }
        if let [x, y, ..] = channels[..] {
            out.push((x.0, y.0));
        }
    }
    out
}

fn hex_color(v: &str) -> Option<ColorSpec> {
    let n = u32::from_str_radix(v.strip_prefix('#')?.get(..6)?, 16).ok()?;
    Some(ColorSpec::Srgb(
        [(n >> 16) as u8, (n >> 8) as u8, n as u8],
        vec![],
    ))
}

fn xfrm_of(x: &Element) -> Option<Transform2D> {
    let (off, ext) = (x.a("off")?, x.a("ext")?);
    Some(Transform2D {
        off_x: off.num("x")?,
        off_y: off.num("y")?,
        ext_cx: ext.num("cx")?,
        ext_cy: ext.num("cy")?,
        rot_60k: x.num("rot").unwrap_or(0),
        flip_h: x.flag("flipH").unwrap_or(false),
        flip_v: x.flag("flipV").unwrap_or(false),
    })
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
        types: &OnceCell::new(),
    }
    .children(tree(&root)?, Frame::root(), &FillSpec::Inherit)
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
type Guides<'a> = &'a [(&'a str, &'a str)];
const RECT_SITES: Guides = &[("hc", "t"), ("l", "vc"), ("hc", "b"), ("r", "vc")];
const ELLIPSE_GUIDES: Guides = &[
    ("idx", "cos wd2 2700000"),
    ("idy", "sin hd2 2700000"),
    ("il", "+- hc 0 idx"),
    ("ir", "+- hc idx 0"),
    ("it", "+- vc 0 idy"),
    ("ib", "+- vc idy 0"),
];
const ELLIPSE_SITES: Guides = &[
    ("hc", "t"),
    ("il", "it"),
    ("l", "vc"),
    ("il", "ib"),
    ("hc", "b"),
    ("ir", "ib"),
    ("r", "vc"),
    ("ir", "it"),
];
const TRIANGLE_GUIDES: Guides = &[
    ("adj", "val 50000"),
    ("a", "pin 0 adj 100000"),
    ("x1", "*/ w a 200000"),
    ("x2", "*/ w a 100000"),
    ("x3", "+- x1 wd2 0"),
];
const TRIANGLE_SITES: Guides = &[
    ("x2", "t"),
    ("x1", "vc"),
    ("l", "b"),
    ("x2", "b"),
    ("r", "b"),
    ("x3", "vc"),
];

/// One DrawingML shape guide formula.
fn formula(env: &BTreeMap<String, f64>, fmla: &str) -> f64 {
    let mut tokens = fmla.split_ascii_whitespace();
    let op = tokens.next().unwrap_or_default();
    let v: Vec<f64> = tokens
        .map(|t| {
            t.parse()
                .unwrap_or_else(|_| env.get(t).copied().unwrap_or(0.))
        })
        .collect();
    let a = |i: usize| v.get(i).copied().unwrap_or(0.);
    let angle = |i: usize| (a(i) / 60_000.).to_radians();
    let div = |n: f64, d: f64| if d == 0. { 0. } else { n / d };
    match op {
        "val" => a(0),
        "*/" => div(a(0) * a(1), a(2)),
        "+-" => a(0) + a(1) - a(2),
        "+/" => div(a(0) + a(1), a(2)),
        "?:" => {
            if a(0) > 0. {
                a(1)
            } else {
                a(2)
            }
        }
        "abs" => a(0).abs(),
        "at2" => a(1).atan2(a(0)).to_degrees() * 60_000.,
        "cat2" => a(0) * a(2).atan2(a(1)).cos(),
        "sat2" => a(0) * a(2).atan2(a(1)).sin(),
        "cos" => a(0) * angle(1).cos(),
        "sin" => a(0) * angle(1).sin(),
        "tan" => a(0) * angle(1).tan(),
        "max" => a(0).max(a(1)),
        "min" => a(0).min(a(1)),
        "mod" => (a(0) * a(0) + a(1) * a(1) + a(2) * a(2)).sqrt(),
        "pin" => a(1).max(a(0)).min(a(2)),
        "sqrt" => a(0).sqrt(),
        _ => 0.,
    }
}

/// Connection sites of a preset or custom geometry in its local box.
fn sites(geom: Option<&Element>, w: f64, h: f64) -> Vec<(f64, f64)> {
    let mut env: BTreeMap<String, f64> = [
        ("l", 0.),
        ("t", 0.),
        ("r", w),
        ("b", h),
        ("w", w),
        ("h", h),
        ("hc", w / 2.),
        ("vc", h / 2.),
        ("ss", w.min(h)),
        ("ls", w.max(h)),
        ("cd2", 10_800_000.),
        ("cd4", 5_400_000.),
        ("cd8", 2_700_000.),
        ("3cd4", 16_200_000.),
        ("3cd8", 8_100_000.),
        ("5cd8", 13_500_000.),
        ("7cd8", 18_900_000.),
    ]
    .into_iter()
    .map(|(k, v)| (k.to_owned(), v))
    .collect();
    for n in [2, 3, 4, 5, 6, 8, 10, 12, 16, 32] {
        env.insert(format!("wd{n}"), w / n as f64);
        env.insert(format!("hd{n}"), h / n as f64);
        env.insert(format!("ssd{n}"), w.min(h) / n as f64);
    }
    let own = |name| {
        geom.and_then(|g| g.a(name))
            .into_iter()
            .flat_map(|l| &l.children)
            .filter_map(|gd| Some((gd.attr("name")?, gd.attr("fmla")?)))
            .collect::<Vec<_>>()
    };
    let (defaults, positions): (Guides, Vec<(&str, &str)>) = match geom {
        Some(g) if g.name == "custGeom" => (
            &[],
            g.a("cxnLst")
                .into_iter()
                .flat_map(|l| &l.children)
                .filter_map(|c| {
                    let pos = c.a("pos")?;
                    Some((pos.attr("x")?, pos.attr("y")?))
                })
                .collect(),
        ),
        _ => match geom.and_then(|g| g.attr("prst")).unwrap_or("rect") {
            "ellipse" | "flowChartConnector" | "donut" => (ELLIPSE_GUIDES, ELLIPSE_SITES.into()),
            "triangle" => (TRIANGLE_GUIDES, TRIANGLE_SITES.into()),
            _ => (&[], RECT_SITES.into()),
        },
    };
    // Adjust values come before the guides that read them; a shape's own avLst wins.
    let (adjust, guides) = defaults.split_at(
        defaults
            .iter()
            .take_while(|g| g.1.starts_with("val"))
            .count(),
    );
    for (name, fmla) in adjust
        .iter()
        .copied()
        .chain(own("avLst"))
        .chain(guides.iter().copied())
        .chain(own("gdLst"))
    {
        let v = formula(&env, fmla);
        env.insert(name.to_owned(), v);
    }
    let value = |t: &str| {
        t.parse()
            .unwrap_or_else(|_| env.get(t).copied().unwrap_or(0.))
    };
    let points: Vec<_> = positions
        .iter()
        .map(|&(x, y)| (value(x), value(y)))
        .collect();
    if points.is_empty() {
        return sites(None, w, h);
    }
    points
}

fn site(x: &Transform2D, geom: Option<&Element>, idx: u32) -> (f64, f64) {
    let all = sites(geom, x.ext_cx as f64, x.ext_cy as f64);
    let (px, py) = all[idx as usize % all.len()];
    Affine2D::from_shape_xfrm(x).apply_point(px, py)
}
/// A rectangle's connection site; site_idx counts top, left, bottom, right.
pub fn connection_site_point(xfrm: &Transform2D, site_idx: u32) -> (i64, i64) {
    rounded(site(xfrm, None, site_idx))
}
fn geometry(s: &Element) -> Option<&Element> {
    let pr = s.p("spPr")?;
    pr.a("prstGeom").or_else(|| pr.a("custGeom"))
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
    if !xml.contains("cxnSp") {
        return Ok(xml.to_owned());
    }
    let root = parse(xml)?;
    let mut nodes = vec![];
    walk(tree(&root)?, Affine2D::identity(), &mut nodes);
    let mut targets = BTreeMap::new();
    if let Some(&(s, parent)) = nodes.iter().find(|(n, _)| id(n) == Some(moved_shape_id)) {
        targets.insert(moved_shape_id, (*new_xfrm, parent, geometry(s)));
        if s.name == "grpSp" {
            let mut descendants = vec![];
            walk(
                s,
                compose_group_affine(&parent, new_xfrm, &child_frame(s)),
                &mut descendants,
            );
            for (n, map) in descendants {
                if let (Some(i), Some(x)) = (id(n), inherit::transform(n)) {
                    targets.insert(i, (x, map, geometry(n)));
                }
            }
        }
    } else {
        targets.insert(moved_shape_id, (*new_xfrm, Affine2D::identity(), None));
    }
    let mut changes = vec![];
    for (s, map) in nodes.into_iter().filter(|(s, _)| s.name == "cxnSp") {
        let endpoint = |key| {
            let (i, idx) = conn(s, key)?;
            let (target, parent, geom) = targets.get(&i)?;
            let (x, y) = site(target, *geom, idx);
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
        // Keep the rotation, which sets a bent connector's first segment: the box
        // turns about the endpoints' midpoint, so unrotate the endpoint vector.
        let (sin, cos) = (old.rot_60k as f64 / 60_000.).to_radians().sin_cos();
        let (ex, ey) = ((x2 - x1) as f64, (y2 - y1) as f64);
        let (dx, dy) = (cos * ex + sin * ey, cos * ey - sin * ex);
        let (cx, cy) = ((x1 + x2) as f64 / 2., (y1 + y2) as f64 / 2.);
        let new = Transform2D {
            off_x: (cx - dx.abs() / 2.).round() as i64,
            off_y: (cy - dy.abs() / 2.).round() as i64,
            ext_cx: dx.abs().round() as i64,
            ext_cy: dy.abs().round() as i64,
            flip_h: dx < 0.,
            flip_v: dy < 0.,
            rot_60k: old.rot_60k,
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
        // The axis-aligned box of the shape turned about its center.
        let (sin, cos) = (x.rot_60k as f64 / 60_000.).to_radians().sin_cos();
        let (w, h) = (x.ext_cx as f64, x.ext_cy as f64);
        let (hw, hh) = (
            ((w * cos).abs() + (h * sin).abs()) / 2.,
            ((w * sin).abs() + (h * cos).abs()) / 2.,
        );
        let (cx, cy) = (x.off_x as f64 + w / 2., x.off_y as f64 + h / 2.);
        let edge = |v: f64| v.round() as i64;
        let (l, t, r, b): (i64, i64, i64, i64) =
            bounds.unwrap_or((i64::MAX, i64::MAX, i64::MIN, i64::MIN));
        bounds = Some((
            l.min(edge(cx - hw)),
            t.min(edge(cy - hh)),
            r.max(edge(cx + hw)),
            b.max(edge(cy + hh)),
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

const EFFECT_ORDER: [&str; 8] = [
    "blur",
    "fillOverlay",
    "glow",
    "innerShdw",
    "outerShdw",
    "prstShdw",
    "reflection",
    "softEdge",
];
/// The modeled effect a:effectLst child `name` holds, alone.
fn pick(e: &EffectSpec, name: &str) -> EffectSpec {
    let mut one = EffectSpec::default();
    match name {
        "glow" => one.glow = e.glow.clone(),
        "innerShdw" => one.inner_shadow = e.inner_shadow.clone(),
        "outerShdw" => one.outer_shadow = e.outer_shadow.clone(),
        "reflection" => one.reflection = e.reflection.clone(),
        "softEdge" => one.soft_edge_emu = e.soft_edge_emu,
        _ => {}
    }
    one
}
/// Rewrite only the changed effects of an a:effectLst, in schema order.
fn effect_list_xml(xml: &str, lst: &Element, new: &EffectSpec) -> Result<String> {
    let old = text::parse_effects(lst);
    let mut body = String::new();
    for name in EFFECT_ORDER {
        let (was, now) = (pick(&old, name), pick(new, name));
        if was == now {
            body.extend(lst.a(name).map(|c| &xml[c.range()]));
        } else {
            let one = text::render_effects_xml(&now)?;
            body += one
                .strip_prefix("<a:effectLst>")
                .and_then(|s| s.strip_suffix("</a:effectLst>"))
                .unwrap_or_default();
        }
    }
    Ok(format!("<a:effectLst>{body}</a:effectLst>"))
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
    effects: Option<&'a EffectSpec>,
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
            effects: Some(effects),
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
            effects: None,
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
    if let Some(e) = d.effects.filter(|e| **e != EffectSpec::default()) {
        pr += &text::render_effects_xml(e)?;
    }
    let style = s
        .style
        .as_ref()
        .map(style_xml)
        .transpose()?
        .unwrap_or_default();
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
        format!("<p:{tag}>{nv}<p:spPr>{pr}</p:spPr>{style}{body}</p:{tag}>")
    })
}

/// `p:style` with its four theme references, in schema order.
fn style_xml(s: &ShapeStyleRef) -> Result<String> {
    let color = |c: &Option<ColorSpec>| -> Result<String> {
        Ok(c.as_ref()
            .map(text::render_color_xml)
            .transpose()?
            .unwrap_or_default())
    };
    let mut out = String::from("<p:style>");
    for (tag, r) in [
        ("lnRef", &s.ln_ref),
        ("fillRef", &s.fill_ref),
        ("effectRef", &s.effect_ref),
    ] {
        out += &format!(r#"<a:{tag} idx="{}">{}</a:{tag}>"#, r.idx, color(&r.color)?);
    }
    let font = match s.font_ref.idx {
        FontCollection::Major => "major",
        FontCollection::Minor => "minor",
        FontCollection::None => "none",
    };
    out += &format!(
        r#"<a:fontRef idx="{font}">{}</a:fontRef></p:style>"#,
        color(&s.font_ref.color)?
    );
    Ok(out)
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
    // Read the old node as read_shapes does, so values that come from the
    // theme or the group compare equal and are not written out.
    let inheritance = Inheritance {
        theme: part_theme(w, part)?,
        ..Default::default()
    };
    let group_fill = group_fill_for(tree(&root)?, shape.id, &FillSpec::Inherit).unwrap_or_default();
    let old_node = Reader {
        parts: w,
        xml: &xml,
        part,
        rels: &w.read_rels(part)?,
        inheritance: &inheritance,
        slide_ids: &slide_ids,
        types: &OnceCell::new(),
    }
    .node(s, Frame::root(), &group_fill)?;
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
    if previous.effects != d.effects {
        let new = d.effects.cloned().unwrap_or_default();
        match pr.a("effectLst") {
            Some(lst) => property(Some(lst), after_line, effect_list_xml(&xml, lst, &new)?),
            None => property(None, after_line, text::render_effects_xml(&new)?),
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

fn store(
    w: &mut WorkingParts<'_>,
    prefix: &str,
    ext: &str,
    mime: &str,
    bytes: &[u8],
) -> Result<String> {
    let path = w.next_part_path(prefix, ext);
    w.ensure_ct_for_part(&path, ext, mime)?;
    w.stage(&path, bytes);
    Ok(path)
}

/// Store an image part and relate it to \`part\`; returns the relationship id.
fn add_image(w: &mut WorkingParts<'_>, part: &str, bytes: &[u8]) -> Result<String> {
    let (ext, mime) = media::sniff_image(bytes)
        .and_then(|i| Some((media::extension_for(i.mime)?, i.mime)))
        .ok_or_else(|| PptxError::InvalidPptx("unrecognized image".into()))?;
    let path = store(w, "ppt/media/image", ext, mime, bytes)?;
    w.ensure_rel(part, REL_IMAGE, &text::relative_path(part, &path), false)
}

/// Drop a relationship the part no longer uses, and its target once nothing
/// else in the package points at it.
fn release(w: &mut WorkingParts<'_>, part: &str, xml: &str, id: &str) -> Result<()> {
    let Some(r) = w.read_rels(part)?.into_iter().find(|r| r.id == id) else {
        return Ok(());
    };
    text::remove_unused_rel(w, part, xml, id)?;
    if !r.is_external() && !w.read_rels(part)?.iter().any(|x| x.id == id) {
        let path = resolve_rel_target(part, &r.target)?;
        if slide_ops::inbound(w, &path)? == 0 {
            slide_ops::drop_part(w, &path)?;
        }
    }
    Ok(())
}

const SVG_EXT: &str = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";
fn add_svg(w: &mut WorkingParts<'_>, part: &str, svg: &[u8]) -> Result<String> {
    if media::sniff_image(svg).is_none_or(|i| i.mime != "image/svg+xml") {
        return Err(PptxError::InvalidPptx("svg_bytes is not SVG".into()));
    }
    let rid = xml_escape_attr(&add_image(w, part, svg)?);
    Ok(format!(
        r#"<a:ext uri="{SVG_EXT}"><asvg:svgBlip xmlns:asvg="{NS_SVG_BLIP}" r:embed="{rid}"/></a:ext>"#
    ))
}

fn blip_effects_xml(e: &PictureEffects) -> Result<String> {
    let mut xml = String::new();
    if let Some(amt) = e.alpha_mod_fix {
        xml += &format!(r#"<a:alphaModFix amt="{amt}"/>"#);
    }
    if let Some((dark, light)) = &e.duotone {
        xml += &format!(
            "<a:duotone>{}{}</a:duotone>",
            text::render_color_xml(dark)?,
            text::render_color_xml(light)?
        );
    }
    if e.grayscale {
        xml += "<a:grayscl/>";
    }
    if e.lum_bright.is_some() || e.lum_contrast.is_some() {
        let pct = |v: Option<i32>| v.map(|v| v.to_string());
        xml += &format!(
            "<a:lum{}{}/>",
            text::attr("bright", pct(e.lum_bright).as_deref()),
            text::attr("contrast", pct(e.lum_contrast).as_deref())
        );
    }
    Ok(xml)
}

/// \`a:tile\`, or \`a:stretch\` with its fill rectangle.
fn placement_xml(e: &PictureEffects) -> String {
    if let Some(t) = &e.tile {
        return format!(
            r#"<a:tile tx="{}" ty="{}" sx="{}" sy="{}"{}{}/>"#,
            t.tx_emu,
            t.ty_emu,
            t.sx,
            t.sy,
            text::attr("flip", t.flip.as_deref()),
            text::attr("algn", t.align.as_deref())
        );
    }
    let rect = e.fill_rect.as_ref().map_or(String::new(), |r| {
        format!(
            r#" l="{}" t="{}" r="{}" b="{}""#,
            r.left, r.top, r.right, r.bottom
        )
    });
    format!("<a:stretch><a:fillRect{rect}/></a:stretch>")
}

/// An element from its open tag and content, self-closing when empty.
fn element(open: &str, body: &str) -> String {
    let head = open.trim_end_matches('>').trim_end_matches('/').trim_end();
    if body.is_empty() {
        return format!("{head}/>");
    }
    let name = head[1..]
        .split_ascii_whitespace()
        .next()
        .unwrap_or_default();
    format!("{head}>{body}</{name}>")
}

/// patch_rel_attr on an open tag already patched.
fn rel_attr(open: &str, n: &Element, local: &str, value: Option<&str>) -> Result<String> {
    let key = n.attrs.keys().find(|k| {
        k.split_once(':').is_some_and(|(p, name)| {
            name == local && n.namespaces.get(p).is_some_and(|v| v == NS_REL)
        })
    });
    match (key, value) {
        (Some(k), _) => patch_attr(open, k, value),
        (None, None) => Ok(open.into()),
        (None, Some(_)) => {
            let mut open = open.to_owned();
            if n.namespaces.get("r").is_none_or(|v| v != NS_REL) {
                open = patch_attr(&open, "xmlns:r", Some(NS_REL))?;
            }
            patch_attr(&open, &format!("r:{local}"), value)
        }
    }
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

/// [PptxEdit::AddPicture]. With \`svg\`, \`bytes\` is its raster fallback.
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
    validate_xml10_str(alt_title.unwrap_or_default())?;
    validate_xml10_str(alt_desc.unwrap_or_default())?;
    let rid = xml_escape_attr(&add_image(w, part, bytes)?);
    let ext = match svg {
        Some(svg) => format!("<a:extLst>{}</a:extLst>", add_svg(w, part, svg)?),
        None => String::new(),
    };
    let link = text::attr("r:link", effects.r_link.as_deref());
    let blip = element(
        &format!(r#"<a:blip r:embed="{rid}"{link}/>"#),
        &(blip_effects_xml(effects)? + &ext),
    );
    let crop = crop.map(text::crop_xml).unwrap_or_default();
    let place = placement_xml(effects);
    let x = xfrm_xml("a:xfrm", xfrm, None);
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
            r#"<p:pic>{nv}<p:blipFill>{blip}{crop}{place}</p:blipFill><p:spPr>{x}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#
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

/// [PptxEdit::UpdatePicture]. None keeps the current value and an empty alt
/// text removes it. New raster bytes without \`svg\` drop the SVG, which would
/// no longer match; media no part references any more is removed.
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
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let s = find_shape(&root, shape_id)?;
    let fill = s
        .p("blipFill")
        .ok_or_else(|| PptxError::NotFound(format!("picture {shape_id}")))?;
    let blip = fill
        .a("blip")
        .ok_or_else(|| PptxError::InvalidPptx("missing image blip".into()))?;
    let mut changes = vec![];
    if alt_title.is_some() || alt_desc.is_some() {
        let info = nv(s).and_then(c_nv_pr).unwrap();
        let mut open = info.open(&xml).to_owned();
        for (key, value) in [("title", alt_title), ("descr", alt_desc)] {
            if let Some(v) = value {
                open = patch_attr(&open, key, Some(v).filter(|v| !v.is_empty()))?;
            }
        }
        changes.push((info.span.start..info.body, open));
    }
    let mut old_ids = vec![];
    if bytes.is_some() || svg.is_some() || effects.is_some() {
        let mut open = blip.open(&xml).to_owned();
        if let Some(bytes) = bytes {
            old_ids.extend(blip.attr_ns(NS_REL, "embed"));
            open = rel_attr(&open, blip, "embed", Some(&add_image(w, part, bytes)?))?;
        }
        if let Some(e) = effects {
            open = rel_attr(&open, blip, "link", e.r_link.as_deref())?;
        }
        let body: String = match effects {
            Some(e) => blip_effects_xml(e)?,
            None => blip
                .children
                .iter()
                .filter(|c| !c.is(NS_DML, "extLst"))
                .map(|c| &xml[c.range()])
                .collect(),
        };
        let new_svg = bytes.is_some() || svg.is_some();
        let mut exts = String::new();
        for ext in blip.a("extLst").into_iter().flat_map(|l| &l.children) {
            match descendant(ext, NS_SVG_BLIP, "svgBlip") {
                Some(old) if new_svg => old_ids.extend(old.attr_ns(NS_REL, "embed")),
                _ => exts += &xml[ext.range()],
            }
        }
        if let Some(svg) = svg {
            exts += &add_svg(w, part, svg)?;
        }
        if !exts.is_empty() {
            exts = format!("<a:extLst>{exts}</a:extLst>");
        }
        changes.push((blip.range(), element(&open, &(body + &exts))));
    }
    if let Some(e) = effects {
        let old = fill.a("tile").or_else(|| fill.a("stretch"));
        changes.push(put_child(&xml, fill, old, fill.close, placement_xml(e)));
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
    validate_xml10_str(&updated)?;
    for id in old_ids {
        release(w, part, &updated, id)?;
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

/// \`p:bgRef\`: theme background style \`idx\` (1001 and up name
/// bgFillStyleLst) drawn in \`color\`, in place of any \`p:bgPr\`.
pub fn set_slide_background_ref(
    w: &mut WorkingParts<'_>,
    part: &str,
    idx: u32,
    color: &ColorSpec,
) -> Result<()> {
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let slide = root.p("cSld").unwrap();
    let new = format!(
        r#"<p:bgRef idx="{idx}">{}</p:bgRef>"#,
        text::render_color_xml(color)?
    );
    let edit = match slide.p("bg") {
        Some(bg) => put_child(
            &xml,
            bg,
            bg.p("bgPr").or_else(|| bg.p("bgRef")),
            bg.body,
            new,
        ),
        None => put_child(
            &xml,
            slide,
            None,
            tree(&root)?.span.start,
            format!("<p:bg>{new}</p:bg>"),
        ),
    };
    w.stage(part, splice(&xml, vec![edit])?);
    Ok(())
}

/// [PptxEdit::AddMedia]: a picture showing \`poster\` that plays the media,
/// written as PowerPoint 2010 does: \`a:videoFile\`/\`a:audioFile\` links and a
/// \`p14:media\` embed, both to one part.
pub fn add_media_shape(
    w: &mut WorkingParts<'_>,
    part: &str,
    xfrm: &Transform2D,
    m: &MediaInput,
) -> Result<u32> {
    validate_xml10_str(m.name.as_deref().unwrap_or_default())?;
    let mime = match &m.mime {
        Some(mime) => mime.as_str(),
        None => {
            media::sniff_media(&m.bytes)
                .ok_or_else(|| PptxError::InvalidPptx("unrecognized media".into()))?
                .mime
        }
    };
    let ext = media::extension_for(mime)
        .ok_or_else(|| PptxError::InvalidPptx(format!("unsupported media type {mime}")))?;
    let path = store(w, "ppt/media/media", ext, mime, &m.bytes)?;
    let target = text::relative_path(part, &path);
    let (rel, tag) = match m.kind {
        MediaKind::Audio => (REL_AUDIO, "audioFile"),
        MediaKind::Video => (REL_VIDEO, "videoFile"),
    };
    let link = xml_escape_attr(&w.ensure_rel(part, rel, &target, false)?);
    let embed = xml_escape_attr(&w.ensure_rel(part, REL_MEDIA, &target, false)?);
    let poster = xml_escape_attr(&add_image(w, part, &m.poster)?);
    let x = xfrm_xml("a:xfrm", xfrm, None);
    append_shape(w, part, |id| {
        let name = xml_escape_attr(&m.name.clone().unwrap_or_else(|| format!("Media {id}")));
        format!(
            r#"<p:pic><p:nvPicPr><p:cNvPr id="{id}" name="{name}"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr><a:{tag} r:link="{link}"/><p:extLst><p:ext uri="{{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}}"><p14:media xmlns:p14="{NS_P14}" r:embed="{embed}"/></p:ext></p:extLst></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="{poster}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{x}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#
        )
    })
}

/// Replace a text body's paragraphs with one per line, formatted like its
/// first paragraph and run.
fn set_paragraphs(xml: &str, body: &Element, text: &str) -> Change {
    let paras: Vec<&Element> = body.children.iter().filter(|c| c.is(NS_DML, "p")).collect();
    let new = paragraphs_xml(xml, paras.first().copied(), text);
    match (paras.first(), paras.last()) {
        (Some(f), Some(l)) => (f.span.start..l.span.end, new),
        _ => put_child(xml, body, None, body.close, new),
    }
}
fn paragraphs_xml(xml: &str, first: Option<&Element>, text: &str) -> String {
    let own = |n: Option<&Element>| n.map_or("", |n| &xml[n.range()]);
    let ppr = own(first.and_then(|p| p.a("pPr")));
    let rpr = own(first.and_then(|p| p.a("r")).and_then(|r| r.a("rPr")));
    let end = own(first.and_then(|p| p.a("endParaRPr")));
    text.split('\n')
        .map(|line| {
            let line = line.trim_end_matches('\r');
            let run = if line.is_empty() {
                String::new()
            } else {
                format!("<a:r>{rpr}<a:t>{}</a:t></a:r>", xml_escape_attr(line))
            };
            format!("<a:p>{ppr}{run}{end}</a:p>")
        })
        .collect()
}

/// [PptxEdit::UpdateSmartArtText]: the data model point and the drawing
/// shapes that show its text, together.
pub fn update_smart_art_text(
    w: &mut WorkingParts<'_>,
    part: &str,
    shape_id: u32,
    model_id: &str,
    text: &str,
) -> Result<()> {
    validate_xml10_str(text)?;
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let dm = descendant(find_shape(&root, shape_id)?, NS_DGM, "relIds")
        .and_then(|r| r.attr_ns(NS_REL, "dm"))
        .ok_or_else(|| PptxError::InvalidPptx(format!("shape {shape_id} is not SmartArt")))?;
    let rels = w.read_rels(part)?;
    let data = rels
        .iter()
        .find(|r| r.id == dm)
        .ok_or_else(|| PptxError::NotFound(dm.into()))?;
    let data = resolve_rel_target(part, &data.target)?;
    let drawing = diagram_drawing(w, part, &rels, Some(dm))?
        .map(|r| resolve_rel_target(part, &r.target))
        .transpose()?;
    let src = w.read_utf8(&data)?;
    let model = parse(&src)?;
    let points: Vec<&Element> = model
        .child(NS_DGM, "ptLst")
        .into_iter()
        .flat_map(|l| &l.children)
        .filter(|p| p.is(NS_DGM, "pt"))
        .collect();
    let pt = points
        .iter()
        .find(|p| p.attr("modelId") == Some(model_id))
        .ok_or_else(|| PptxError::NotFound(format!("SmartArt node {model_id}")))?;
    let old_text = pt.child(NS_DGM, "t").map(body_text).unwrap_or_default();
    let change = match pt.child(NS_DGM, "t") {
        Some(t) => set_paragraphs(&src, t, text),
        None => {
            let tag = pt.open(&src)[1..]
                .split(|c: char| c.is_ascii_whitespace() || c == '/' || c == '>')
                .next()
                .unwrap_or_default();
            let t = format!("{}t", tag.strip_suffix("pt").unwrap_or("dgm:"));
            let at = pt
                .child(NS_DGM, "extLst")
                .map_or(pt.close, |n| n.span.start);
            let body = paragraphs_xml("", None, text);
            put_child(
                &src,
                pt,
                None,
                at,
                format!("<{t}><a:bodyPr/><a:lstStyle/>{body}</{t}>"),
            )
        }
    };
    // Drawing shapes belong to the node's presentation points (prSet presAssocID).
    let shown: BTreeSet<&str> = points
        .iter()
        .filter(|p| p.child(NS_DGM, "prSet").and_then(|s| s.attr("presAssocID")) == Some(model_id))
        .filter_map(|p| p.attr("modelId"))
        .chain([model_id])
        .collect();
    let drawing_edit = match drawing.filter(|p| w.has_part(p)) {
        Some(path) => {
            let src = w.read_utf8(&path)?;
            let root = parse(&src)?;
            let changes = slide_ops::nodes(&root)
                .filter(|n| {
                    n.is(NS_DSP, "sp") && n.attr("modelId").is_some_and(|i| shown.contains(i))
                })
                .filter_map(|n| n.child(NS_DSP, "txBody"))
                .filter(|t| body_text(t) == old_text)
                .map(|t| set_paragraphs(&src, t, text))
                .collect();
            Some((path, splice(&src, changes)?))
        }
        None => None,
    };
    w.stage(&data, splice(&src, vec![change])?);
    if let Some((path, updated)) = drawing_edit {
        w.stage(&path, updated);
    }
    Ok(())
}

/// [PptxEdit::SetShapeLock]: the a:*Locks flags of the shape's kind; other
/// lock attributes stay.
pub fn set_shape_lock(
    w: &mut WorkingParts<'_>,
    part: &str,
    shape_id: u32,
    lock: &ShapeLock,
) -> Result<()> {
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let s = find_shape(&root, shape_id)?;
    let tag = match s.name.as_str() {
        "sp" => "spLocks",
        "cxnSp" => "cxnSpLocks",
        "pic" => "picLocks",
        "grpSp" => "grpSpLocks",
        "graphicFrame" if !lock.no_rot => "graphicFrameLocks",
        _ => {
            return Err(PptxError::InvalidPptx(format!(
                "{} cannot take these locks",
                s.name
            )))
        }
    };
    let pr = nv(s)
        .into_iter()
        .flat_map(|n| &n.children)
        .find(|c| c.uri == NS_PML && c.name.starts_with("cNv") && c.name != "cNvPr")
        .ok_or_else(|| {
            PptxError::InvalidPptx(format!("shape {shape_id} has no non-visual properties"))
        })?;
    let flags = [
        ("noMove", lock.no_move),
        ("noResize", lock.no_resize),
        ("noSelect", lock.no_select),
        ("noRot", lock.no_rot),
        ("noChangeAspect", lock.no_change_aspect),
    ];
    let edit = match pr.children.iter().find(|n| n.is(NS_DML, tag)) {
        Some(n) => {
            let mut open = n.open(&xml).to_owned();
            for (key, on) in flags {
                if n.flag(key).unwrap_or(false) != on {
                    open = patch_attr(&open, key, on.then_some("1"))?;
                }
            }
            (n.span.start..n.body, open)
        }
        None if *lock == ShapeLock::default() => return Ok(()),
        None => {
            let attrs: String = flags
                .iter()
                .filter(|(_, on)| *on)
                .map(|(key, _)| format!(r#" {key}="1""#))
                .collect();
            put_child(&xml, pr, None, pr.body, format!("<a:{tag}{attrs}/>"))
        }
    };
    w.stage(part, splice(&xml, vec![edit])?);
    Ok(())
}
