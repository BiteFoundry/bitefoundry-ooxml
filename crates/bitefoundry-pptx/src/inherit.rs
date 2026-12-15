//! Presentation order, master chains and DrawingML property inheritance.
use crate::{
    overlay::WorkingParts,
    shapes::{find_shape, next_shape_id, put_child},
    slide_ops,
    text::{parse_fill, parse_line, parse_shadow},
    theme::{self, ColorMap, Theme},
    types::*,
    xml_util::*,
    PptxDeck,
};
use bitefoundry_opc::{resolve_rel_target, Relationship};

#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct Inheritance {
    pub part_path: String,
    pub layout_part: Option<String>,
    pub master_part: Option<String>,
    pub theme_part: Option<String>,
    pub theme: Theme,
    pub color_map: ColorMap,
    pub visibility: SlideVisibility,
    pub background: Option<Background>,
    pub placeholders: Vec<PlaceholderInfo>,
    /// Parallel to placeholders.
    pub placeholder_props: Vec<PlaceholderProps>,
    pub default_style: TextStyleCascade,
}
/// What a placeholder takes from its layout and master placeholders where its
/// own `p:spPr`, `a:bodyPr` or `p:style` leaves it out.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct PlaceholderProps {
    pub shape_id: u32,
    pub body: TextBodyProps,
    /// [FillSpec::Inherit] when no placeholder in the chain sets a fill.
    pub fill: FillSpec,
    pub line: Option<LineSpec>,
    /// `a:prstGeom` preset.
    pub geom: Option<String>,
    pub effects: Option<EffectSpec>,
    pub style: Option<ShapeStyleRef>,
}
impl PlaceholderProps {
    fn inherit(&mut self, shape: &Element) {
        if let Some(body) = shape.p("txBody").and_then(|t| t.a("bodyPr")) {
            body_props(&mut self.body, body)
        }
        if let Some(pr) = shape.p("spPr") {
            let fill = parse_fill(pr);
            if fill != FillSpec::Inherit {
                self.fill = fill
            }
            self.line = pr.a("ln").map(parse_line).or(self.line.take());
            self.geom = pr
                .a("prstGeom")
                .and_then(|g| g.attr("prst"))
                .map(Into::into)
                .or(self.geom.take());
            if pr.a("effectLst").is_some() {
                self.effects = Some(EffectSpec {
                    outer_shadow: parse_shadow(pr),
                    ..Default::default()
                })
            }
        }
        self.style = shape.p("style").map(shape_style).or(self.style.take());
    }
}
/// Merge an `a:bodyPr` over the inherited one.
pub fn body_props(b: &mut TextBodyProps, n: &Element) {
    b.left_inset = n.num("lIns").or(b.left_inset);
    b.right_inset = n.num("rIns").or(b.right_inset);
    b.top_inset = n.num("tIns").or(b.top_inset);
    b.bottom_inset = n.num("bIns").or(b.bottom_inset);
    if let Some(a) = n.attr("anchor") {
        b.anchor = Some(match a {
            "ctr" => TextAnchor::Center,
            "b" => TextAnchor::Bottom,
            "just" => TextAnchor::Justified,
            "dist" => TextAnchor::Distributed,
            _ => TextAnchor::Top,
        })
    }
    b.anchor_ctr = n.flag("anchorCtr").or(b.anchor_ctr);
    b.wrap = n.attr("wrap").map(|v| v != "none").or(b.wrap);
    b.vertical = n.attr("vert").map(Into::into).or(b.vertical.take());
    b.num_col = n.num("numCol").or(b.num_col);
    b.spc_col_emu = n.num("spcCol").or(b.spc_col_emu);
    b.rot_60k = n.num("rot").or(b.rot_60k);
    b.upright = n.flag("upright").or(b.upright);
    let pct = |f: &Element, k| f.attr(k).and_then(theme::percent);
    if let Some(f) = n.a("normAutofit") {
        b.autofit = Some(AutofitMode::Normal {
            font_scale_pct: pct(f, "fontScale").unwrap_or(100000),
            ln_spc_reduction_pct: pct(f, "lnSpcReduction").unwrap_or(0),
        })
    } else if n.a("spAutoFit").is_some() {
        b.autofit = Some(AutofitMode::Shape)
    } else if n.a("noAutofit").is_some() {
        b.autofit = Some(AutofitMode::None)
    }
    if let Some(w) = n.a("prstTxWarp").and_then(|w| w.attr("prst")) {
        b.wordart_warp = Some(w.into())
    }
}
/// Read `p:style`. Its references stay unresolved; see [Theme::resolve_style_matrix].
pub fn shape_style(n: &Element) -> ShapeStyleRef {
    let color = |r: Option<&Element>| r?.children.iter().find_map(theme::parse_color);
    let matrix = |name| {
        let r = n.a(name);
        StyleMatrixRef {
            idx: r.and_then(|r| r.num("idx")).unwrap_or(0),
            color: color(r),
        }
    };
    let font = n.a("fontRef");
    ShapeStyleRef {
        ln_ref: matrix("lnRef"),
        fill_ref: matrix("fillRef"),
        effect_ref: matrix("effectRef"),
        font_ref: FontStyleRef {
            idx: match font.and_then(|f| f.attr("idx")) {
                Some("major") => FontCollection::Major,
                Some("minor") => FontCollection::Minor,
                _ => FontCollection::None,
            },
            color: color(font),
        },
    }
}
/// Whether the master's and the layout's own shapes show on this part.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SlideVisibility {
    pub show_master_sp: bool,
    pub show_layout_sp: bool,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct Background {
    pub part_path: String,
    pub xml_span: XmlSpan,
    pub style_index: Option<u32>,
    pub color: Option<ColorSpec>,
    pub effective_color: Option<RgbaColor>,
    pub xml: String,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SlideInheritance {
    pub slide: Inheritance,
    pub notes: Option<Inheritance>,
}

fn run_style(s: &mut TextStyle, r: &Element) {
    if let Some(size) = r.num("sz") {
        s.size_100pt = Some(size)
    }
    if let Some(b) = r.flag("b") {
        s.bold = Some(b)
    }
    if let Some(i) = r.flag("i") {
        s.italic = Some(i)
    }
    for (key, prop) in [
        ("u", &mut s.underline),
        ("strike", &mut s.strike),
        ("lang", &mut s.lang),
    ] {
        if let Some(v) = r.attr(key) {
            *prop = Some(v.into());
        }
    }
    for (key, prop) in [
        ("latin", &mut s.latin),
        ("ea", &mut s.ea),
        ("cs", &mut s.cs),
    ] {
        if let Some(v) = r.a(key).and_then(|n| n.attr("typeface")) {
            *prop = Some(v.into());
        }
    }
    if let Some(c) = r
        .a("solidFill")
        .and_then(|n| n.children.iter().find_map(theme::parse_color))
    {
        s.fill = Some(FillSpec::Solid(c))
    }
    if r.a("noFill").is_some() {
        s.fill = Some(FillSpec::None)
    }
}
fn para_style(s: &mut TextStyle, p: &Element) {
    if let Some(a) = p.attr("algn") {
        s.align = Some(match a {
            "ctr" => TextAlign::Center,
            "r" => TextAlign::Right,
            "just" | "justLow" => TextAlign::Justified,
            "dist" | "thaiDist" => TextAlign::Distributed,
            _ => TextAlign::Left,
        });
    }
    s.indent = p.num("indent").or(s.indent);
    s.margin_left = p.num("marL").or(s.margin_left);
    if let Some(f) = p.a("buFont").and_then(|f| f.attr("typeface")) {
        s.bullet_font = Some(f.into())
    }
    if p.a("buNone").is_some() {
        s.bullet = Some(BulletSpec::None)
    } else if let Some(c) = p.a("buChar").and_then(|n| n.attr("char")) {
        s.bullet = Some(BulletSpec::Char(c.into()))
    } else if let Some(n) = p.a("buAutoNum") {
        s.bullet = Some(BulletSpec::AutoNum {
            scheme: n.attr("type").unwrap_or_default().into(),
            start_at: n.num("startAt").unwrap_or(1),
        })
    }
    for (key, prop) in [
        ("lnSpc", &mut s.line_spacing),
        ("spcBef", &mut s.space_before),
        ("spcAft", &mut s.space_after),
    ] {
        if let Some(n) = p.a(key) {
            let spacing = n
                .a("spcPct")
                .and_then(|n| theme::percent(n.attr("val")?))
                .map(TextSpacing::Percent)
                .or_else(|| n.a("spcPts")?.num("val").map(TextSpacing::Points));
            if spacing.is_some() {
                *prop = spacing;
            }
        }
    }
    if let Some(r) = p.a("defRPr") {
        run_style(s, r)
    }
}
impl TextStyleCascade {
    pub fn apply_list(&mut self, list: &Element) {
        for (i, s) in self.levels.iter_mut().enumerate() {
            if let Some(p) = list.a("defPPr") {
                para_style(s, p)
            }
            if let Some(p) = list.a(&format!("lvl{}pPr", i + 1)) {
                para_style(s, p)
            }
        }
    }
    /// Resolve a paragraph and one of its runs without mutating the level defaults.
    pub fn resolve(&self, paragraph: &Element, run: Option<&Element>) -> TextStyle {
        let p = paragraph.a("pPr");
        let level = p.and_then(|n| n.num::<usize>("lvl")).unwrap_or(0).min(8);
        let mut style = self.levels[level].clone();
        if let Some(p) = p {
            para_style(&mut style, p)
        }
        if let Some(r) = run.and_then(|r| r.a("rPr")) {
            run_style(&mut style, r)
        }
        style
    }
}
pub fn transform(shape: &Element) -> Option<Transform2D> {
    let x = shape
        .p("xfrm")
        .or_else(|| shape.p("spPr").or_else(|| shape.p("grpSpPr"))?.a("xfrm"))?;
    let off = x.a("off")?;
    let ext = x.a("ext")?;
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

fn role(kind: &str) -> &str {
    match kind {
        "ctrTitle" => "title",
        "obj" | "subTitle" | "pic" | "tbl" | "chart" | "dgm" | "media" | "clipArt" => "body",
        k => k,
    }
}
struct Ph<'a> {
    shape: &'a Element,
    id: u32,
    key: PlaceholderRef,
}
fn placeholders(root: &Element) -> Vec<Ph<'_>> {
    let Some(tree) = root.p("cSld").and_then(|s| s.p("spTree")) else {
        return vec![];
    };
    tree.children
        .iter()
        .filter(|s| s.uri == NS_PML)
        .filter_map(|shape| {
            let nv = shape.children.iter().find(|n| n.p("nvPr").is_some())?;
            let ph = nv.p("nvPr")?.p("ph")?;
            Some(Ph {
                shape,
                id: nv.p("cNvPr")?.num("id")?,
                key: PlaceholderRef {
                    kind: ph.attr("type").unwrap_or("obj").into(),
                    idx: ph.num("idx"),
                },
            })
        })
        .collect()
}
fn layout_match<'a>(ph: &PlaceholderRef, layouts: &'a [Ph<'_>]) -> Option<&'a Ph<'a>> {
    let same_role = |p: &&Ph<'_>| role(&p.key.kind) == role(&ph.kind);
    let Some(idx) = ph.idx else {
        return layouts
            .iter()
            .find(|p| p.key.kind == ph.kind)
            .or_else(|| layouts.iter().find(same_role));
    };
    if idx == u32::MAX {
        return None;
    }
    if let Some(p) = layouts.iter().find(|p| p.key.idx == Some(idx)) {
        return Some(p);
    }
    let mut candidates = layouts.iter().filter(same_role);
    if idx == 0 {
        return candidates.find(|p| p.key.idx.is_none());
    }
    // Some producers index a slide title but leave the sole layout title unindexed.
    let only = candidates.next()?;
    (only.key.idx.is_none() && candidates.next().is_none()).then_some(only)
}
fn resolve_placeholders(
    path: &str,
    root: &Element,
    layout: &Element,
    master: &Element,
    base: &TextStyleCascade,
    notes: bool,
) -> Vec<(PlaceholderInfo, PlaceholderProps)> {
    let ls = placeholders(layout);
    let ms = placeholders(master);
    placeholders(root)
        .into_iter()
        .map(|ph| {
            let l = layout_match(&ph.key, &ls);
            let parent = if root.is(NS_PML, "sldLayout") || notes {
                Some(&ph)
            } else {
                l
            };
            let kind = role(&parent.unwrap_or(&ph).key.kind);
            let m = parent.and_then(|p| {
                ms.iter().find(|m| {
                    if notes {
                        m.key.kind == p.key.kind
                    } else {
                        role(&m.key.kind) == kind
                    }
                })
            });
            let mut styles = base.clone();
            if !notes {
                let name = match kind {
                    "title" => "titleStyle",
                    "body" => "bodyStyle",
                    _ => "otherStyle",
                };
                if let Some(list) = master.p("txStyles").and_then(|s| s.p(name)) {
                    styles.apply_list(list)
                }
            }
            let mut effective_xfrm = None;
            let mut props = PlaceholderProps {
                shape_id: ph.id,
                ..Default::default()
            };
            for p in [m, l, Some(&ph)].into_iter().flatten() {
                effective_xfrm = transform(p.shape).or(effective_xfrm);
                props.inherit(p.shape);
                if let Some(tx) = p.shape.p("txBody") {
                    if let Some(list) = tx.a("lstStyle") {
                        styles.apply_list(list)
                    }
                    // Master and layout sample paragraphs and runs supply level defaults.
                    if !std::ptr::eq(p.shape, ph.shape) {
                        for para in tx.children.iter().filter(|p| p.is(NS_DML, "p")) {
                            let pp = para.a("pPr");
                            let level = pp.and_then(|n| n.num::<usize>("lvl")).unwrap_or(0);
                            let Some(style) = styles.levels.get_mut(level) else {
                                continue;
                            };
                            if let Some(pp) = pp {
                                para_style(style, pp)
                            }
                            let run = para.a("r").and_then(|r| r.a("rPr"));
                            for r in [para.a("endParaRPr"), run].into_iter().flatten() {
                                run_style(style, r)
                            }
                        }
                    }
                }
            }
            let info = PlaceholderInfo {
                part_path: path.into(),
                shape_id: ph.id,
                xml_span: ph.shape.span,
                placeholder: ph.key.clone(),
                raw_xfrm: transform(ph.shape),
                effective_xfrm,
                layout: l.map(|p| p.key.clone()),
                master: m.map(|p| p.key.clone()),
                styles,
            };
            (info, props)
        })
        .collect()
}
fn related(w: &WorkingParts<'_>, source: &str, kind: &str) -> Result<Option<String>> {
    rel_part(w, source, &w.read_rels(source)?, kind)
}
/// The first internal target of `kind` among `source`'s `rels`, spelled as stored.
fn rel_part(
    w: &WorkingParts<'_>,
    source: &str,
    rels: &[Relationship],
    kind: &str,
) -> Result<Option<String>> {
    let Some(r) = rels.iter().find(|r| !r.is_external() && r.rel_type == kind) else {
        return Ok(None);
    };
    let part = resolve_rel_target(source, &r.target)?;
    Ok(Some(
        w.pkg().find_part_ci(&part).unwrap_or(&part).to_owned(),
    ))
}
fn read(w: &WorkingParts<'_>, part: &str) -> Result<Element> {
    parse(&w.read_utf8(part)?)
}
fn size(n: Option<&Element>, (cx, cy): (i64, i64)) -> SlideSize {
    SlideSize {
        cx_emu: n.and_then(|n| n.num("cx")).unwrap_or(cx),
        cy_emu: n.and_then(|n| n.num("cy")).unwrap_or(cy),
        kind: n.and_then(|n| n.attr("type")).map(Into::into),
    }
}
fn name(root: &Element) -> Option<String> {
    root.p("cSld")?.attr("name").map(Into::into)
}
pub(crate) fn title(root: &Element) -> Option<String> {
    let shapes = placeholders(root);
    let ph = shapes.iter().find(|p| role(&p.key.kind) == "title")?;
    let lines = ph
        .shape
        .p("txBody")?
        .children
        .iter()
        .filter(|p| p.is(NS_DML, "p"))
        .map(|p| {
            p.children
                .iter()
                .filter_map(|r| {
                    if r.is(NS_DML, "br") {
                        Some("\n")
                    } else {
                        r.a("t").map(|t| t.text.as_str())
                    }
                })
                .collect::<String>()
        })
        .collect::<Vec<_>>();
    let text = lines.join("\n");
    (!text.trim().is_empty()).then_some(text)
}
fn list<'a>(root: &'a Element, container: &str, tag: &'a str) -> impl Iterator<Item = &'a Element> {
    root.p(container)
        .into_iter()
        .flat_map(|n| &n.children)
        .filter(move |n| n.is(NS_PML, tag))
}
fn ids(
    w: &WorkingParts<'_>,
    path: &str,
    node: &Element,
    tag: &str,
    kind: &str,
) -> Result<Vec<(u32, String, String)>> {
    let rels = w.read_rels(path)?;
    list(node, &format!("{tag}Lst"), tag)
        .map(|n| {
            let id = n.attr_ns(NS_REL, "id").unwrap_or_default();
            let rel = rels
                .iter()
                .find(|r| r.id == id && r.rel_type == kind && !r.is_external())
                .ok_or_else(|| PptxError::NotFound(format!("{path} relationship {id}")))?;
            let target = resolve_rel_target(path, &rel.target)?;
            let part = w
                .pkg()
                .find_part_ci(&target)
                .ok_or(PptxError::NotFound(target))?;
            Ok((n.num("id").unwrap_or_default(), id.into(), part.into()))
        })
        .collect()
}

#[derive(Default, Clone)]
pub(crate) struct Index {
    pub summary: PresentationSummary,
    pub sections: Vec<SectionInfo>,
    pub shows: Vec<CustomShowInfo>,
    pub masters: Vec<MasterInfo>,
    pub layouts: Vec<LayoutInfo>,
    pub slides: Vec<SlideInfo>,
    pub defaults: TextStyleCascade,
    /// The main part's content type, for [crate::template::instantiate_fast].
    pub presentation_ct: Option<String>,
}
pub(crate) fn index(w: &WorkingParts<'_>, path: &str) -> Result<Index> {
    let root = read(w, path)?;
    if !root.is(NS_PML, "presentation") {
        return Err(PptxError::InvalidPptx("expected presentation root".into()));
    }
    let mut ix = Index::default();
    if let Some(style) = root.p("defaultTextStyle") {
        ix.defaults.apply_list(style)
    }
    for ext in list(&root, "extLst", "ext") {
        if let Some(sections) = ext.child(NS_P14, "sectionLst") {
            for sec in sections.children.iter().filter(|s| s.is(NS_P14, "section")) {
                let slide_ids = sec
                    .child(NS_P14, "sldIdLst")
                    .into_iter()
                    .flat_map(|n| &n.children)
                    .filter(|s| s.is(NS_P14, "sldId"))
                    .filter_map(|s| s.num("id"))
                    .collect();
                ix.sections.push(SectionInfo {
                    id: sec.attr("id").unwrap_or_default().into(),
                    name: sec.attr("name").unwrap_or_default().into(),
                    slide_ids,
                });
            }
        }
    }
    for show in list(&root, "custShowLst", "custShow") {
        ix.shows.push(CustomShowInfo {
            id: show.num("id").unwrap_or_default(),
            name: show.attr("name").unwrap_or_default().into(),
            slide_rel_ids: list(show, "sldLst", "sld")
                .filter_map(|s| s.attr_ns(NS_REL, "id").map(Into::into))
                .collect(),
        });
    }
    for (id, rel_id, part_path) in ids(w, path, &root, "sldMasterId", REL_SLIDE_MASTER)? {
        let master = read(w, &part_path)?;
        let mut layout_parts = Vec::new();
        for (id, rel_id, layout) in ids(w, &part_path, &master, "sldLayoutId", REL_SLIDE_LAYOUT)? {
            let tree = read(w, &layout)?;
            let placeholders = resolve_placeholders(
                &layout,
                &tree,
                &Element::default(),
                &master,
                &ix.defaults,
                false,
            )
            .into_iter()
            .map(|(info, _)| info)
            .collect();
            layout_parts.push(layout.clone());
            ix.layouts.push(LayoutInfo {
                id,
                rel_id,
                part_path: layout,
                master_part: part_path.clone(),
                name: name(&tree),
                kind: tree.attr("type").map(Into::into),
                placeholders,
            });
        }
        ix.masters.push(MasterInfo {
            id,
            rel_id,
            name: name(&master),
            theme_part: related(w, &part_path, REL_THEME)?,
            part_path,
            layout_parts,
        });
    }
    for (slide_id, rel_id, part_path) in ids(w, path, &root, "sldId", REL_SLIDE)? {
        let slide = read(w, &part_path)?;
        let rels = w.read_rels(&part_path)?;
        let layout_part = rel_part(w, &part_path, &rels, REL_SLIDE_LAYOUT)?;
        let notes_part = rel_part(w, &part_path, &rels, REL_NOTES_SLIDE)?;
        let layout_name = ix
            .layouts
            .iter()
            .find(|l| Some(&l.part_path) == layout_part.as_ref())
            .and_then(|l| l.name.clone());
        ix.slides.push(SlideInfo {
            slide_id,
            rel_id,
            index: ix.slides.len(),
            hidden: !slide.flag("show").unwrap_or(true),
            layout_part,
            layout_name,
            notes_part,
            section: ix
                .sections
                .iter()
                .find(|s| s.slide_ids.contains(&slide_id))
                .map(|s| s.name.clone()),
            title: title(&slide),
            part_path,
        });
    }
    ix.summary = PresentationSummary {
        // OOXML defaults to 4:3.
        slide_size: size(root.p("sldSz"), (9_144_000, 6_858_000)),
        notes_size: size(root.p("notesSz"), (6_858_000, 9_144_000)),
        slide_count: ix.slides.len(),
        master_count: ix.masters.len(),
        layout_count: ix.layouts.len(),
        notes_master_parts: ids(w, path, &root, "notesMasterId", REL_NOTES_MASTER)?
            .into_iter()
            .map(|(_, _, p)| p)
            .collect(),
        protection: root.p("modifyVerifier").map(|n| ModifyProtectionInfo {
            attributes: n.attrs.clone(),
            xml_span: n.span,
        }),
        digitally_signed: w.pkg().is_digitally_signed()?.is_some(),
        has_vba_macros: crate::template::has_project(w, path)?,
    };
    // Only a shortcut: without it, instantiate_fast reads the content types itself.
    ix.presentation_ct = crate::template::presentation_content_type(w, path)
        .ok()
        .flatten();
    Ok(ix)
}
impl PptxDeck {
    fn slide_info(&self, slide_id: u32) -> Result<&SlideInfo> {
        self.slides()
            .iter()
            .find(|s| s.slide_id == slide_id)
            .ok_or_else(|| PptxError::NotFound(format!("slide {slide_id}")))
    }
    pub fn resolve_slide_inheritance(&self, slide_id: u32) -> Result<SlideInheritance> {
        let w = self.working_parts();
        let notes = |p: &str| {
            let master = related(&w, p, REL_NOTES_MASTER)?
                .or_else(|| self.summary().notes_master_parts.first().cloned());
            self.resolve_part(&w, p, None, master, true)
        };
        Ok(SlideInheritance {
            slide: self.resolve_slide_only_inheritance(slide_id)?,
            notes: self
                .slide_info(slide_id)?
                .notes_part
                .as_deref()
                .map(notes)
                .transpose()?,
        })
    }
    /// The slide half of [PptxDeck::resolve_slide_inheritance].
    pub(crate) fn resolve_slide_only_inheritance(&self, slide_id: u32) -> Result<Inheritance> {
        let slide = self.slide_info(slide_id)?;
        let w = self.working_parts();
        let master = match &slide.layout_part {
            Some(l) => related(&w, l, REL_SLIDE_MASTER)?,
            None => None,
        };
        self.resolve_part(
            &w,
            &slide.part_path,
            slide.layout_part.clone(),
            master,
            false,
        )
    }
    /// The notes pages' header and footer flags, from the first notes master.
    pub fn notes_header_footer(&self) -> Result<Option<HeaderFooterSpec>> {
        let Some(part) = self.summary().notes_master_parts.first().cloned() else {
            return Ok(None);
        };
        read_header_footer(&self.working_parts(), &self.main_part, Some(&part)).map(Some)
    }
    /// A slide master or layout part against its own chain, for reading its shapes.
    pub(crate) fn resolve_owner(&self, part: &str) -> Result<Inheritance> {
        let w = self.working_parts();
        let master = related(&w, part, REL_SLIDE_MASTER)?.unwrap_or_else(|| part.into());
        self.resolve_part(&w, part, None, Some(master), false)
    }
    fn resolve_part(
        &self,
        w: &WorkingParts<'_>,
        path: &str,
        layout_part: Option<String>,
        master_part: Option<String>,
        notes: bool,
    ) -> Result<Inheritance> {
        let theme_part = if let Some(m) = &master_part {
            related(w, m, REL_THEME)?
        } else {
            None
        };
        let mut theme = match &theme_part {
            Some(t) => Theme::parse(&w.read_utf8(t)?)?,
            None => Theme::default(),
        };
        for part in [layout_part.as_deref(), Some(path)].into_iter().flatten() {
            if let Some(o) = related(w, part, REL_THEME_OVERRIDE)? {
                theme.apply_override(&w.read_utf8(&o)?)?;
            }
        }
        // Keep the text so a background is sliced from it, not read again.
        let load = |p: Option<&str>| -> Result<(String, Element)> {
            let Some(p) = p else {
                return Ok(Default::default());
            };
            let xml = w.read_utf8(p)?;
            let root = parse(&xml)?;
            Ok((xml, root))
        };
        let (master_xml, master) = load(master_part.as_deref())?;
        let (layout_xml, layout) = load(layout_part.as_deref())?;
        let (root_xml, root) = load(Some(path))?;
        let master_map = theme::color_map(&master, &ColorMap::new(), &ColorMap::new());
        let layout_map = theme::color_map(&layout, &master_map, &master_map);
        let color_map = theme::color_map(&root, &master_map, &layout_map);
        let mut background = None;
        for (node, xml, part) in [
            (&root, &root_xml, Some(path)),
            (&layout, &layout_xml, layout_part.as_deref()),
            (&master, &master_xml, master_part.as_deref()),
        ] {
            if let (Some(bg), Some(part)) = (node.p("cSld").and_then(|s| s.p("bg")), part) {
                let fill = bg.p("bgRef").or_else(|| bg.p("bgPr")?.a("solidFill"));
                background = Some(Background {
                    part_path: part.into(),
                    xml_span: bg.span,
                    style_index: bg.p("bgRef").and_then(|r| r.num("idx")),
                    color: fill.and_then(|f| f.children.iter().find_map(theme::parse_color)),
                    effective_color: None,
                    xml: xml[bg.range()].into(),
                });
                break;
            }
        }
        if let Some(bg) = &mut background {
            let color = bg
                .color
                .as_ref()
                .and_then(|c| theme.resolve(c, &color_map, None));
            bg.effective_color = match bg.style_index {
                Some(i) => theme.solid_fill(i, &color_map, color),
                None => color,
            };
        }
        let mut base = self.index.defaults.clone();
        if notes {
            if let Some(list) = master.p("notesStyle") {
                base.apply_list(list)
            }
        }
        let (placeholders, placeholder_props) =
            resolve_placeholders(path, &root, &layout, &master, &base, notes)
                .into_iter()
                .unzip();
        if !notes {
            if let Some(other) = master.p("txStyles").and_then(|s| s.p("otherStyle")) {
                base.apply_list(other)
            }
        }
        Ok(Inheritance {
            part_path: path.into(),
            layout_part,
            master_part,
            theme_part,
            theme,
            color_map,
            background,
            // A slide's showMasterSp="0" hides the master's and the layout's shapes,
            // a layout's only the master's.
            visibility: {
                let shown = root.flag("showMasterSp").unwrap_or(true);
                SlideVisibility {
                    show_master_sp: shown && layout.flag("showMasterSp").unwrap_or(true),
                    show_layout_sp: shown,
                }
            },
            placeholders,
            placeholder_props,
            default_style: base,
        })
    }
}

type Change = (std::ops::Range<usize>, String);
fn plain_text(shape: &Element) -> Option<String> {
    let lines: Vec<String> = shape
        .p("txBody")?
        .children
        .iter()
        .filter(|p| p.is(NS_DML, "p"))
        .map(|p| {
            p.children
                .iter()
                .filter(|r| r.is(NS_DML, "r"))
                .filter_map(|r| r.a("t").map(|t| t.text.as_str()))
                .collect()
        })
        .collect();
    let text = lines.join("\n");
    (!text.is_empty()).then_some(text)
}
fn targets(w: &WorkingParts<'_>, src: &str, kind: &str) -> Result<Vec<String>> {
    w.read_rels(src)?
        .iter()
        .filter(|r| !r.is_external() && r.rel_type == kind)
        .map(|r| Ok(resolve_rel_target(src, &r.target)?))
        .collect()
}

/// The header and footer of a slide, or the p:hf flags of a master, layout
/// or notes master; the first master's for no part. Field text (dates, slide
/// numbers) reads as None.
pub fn read_header_footer(
    w: &WorkingParts<'_>,
    main: &str,
    slide: Option<&str>,
) -> Result<HeaderFooterSpec> {
    let pres = parse(&w.read_utf8(main)?)?;
    let part = match slide {
        Some(s) => s.to_owned(),
        None => slide_ops::related(w, main, REL_SLIDE_MASTER)?
            .ok_or_else(|| PptxError::NotFound("slide master".into()))?,
    };
    let root = parse(&w.read_utf8(&part)?)?;
    let phs = placeholders(&root);
    let ph = |kind: &str| phs.iter().find(|p| p.key.kind == kind);
    let text = |kind| ph(kind).and_then(|p| plain_text(p.shape));
    // A slide shows the footer placeholders it has. Masters and layouts keep
    // the flags in p:hf, whose attributes default to on; no p:hf means off.
    let on = |kind: &str| match root.p("hf") {
        _ if root.is(NS_PML, "sld") => ph(kind).is_some(),
        Some(hf) => hf.flag(kind).unwrap_or(true),
        None => false,
    };
    Ok(HeaderFooterSpec {
        sld_num: on("sldNum"),
        dt: on("dt"),
        ftr: on("ftr"),
        hdr: on("hdr"),
        dt_text: text("dt"),
        ftr_text: text("ftr"),
        hdr_text: text("hdr"),
        first_slide_num: Some(pres.num("firstSlideNum").unwrap_or(1)),
    })
}

/// [PptxEdit::SetSlideSize]. Shapes keep their positions.
pub fn set_slide_size(w: &mut WorkingParts<'_>, main: &str, size: &SlideSize) -> Result<()> {
    // ST_SlideSizeCoordinate: PowerPoint refuses a deck outside it.
    for v in [size.cx_emu, size.cy_emu] {
        if !(914_400..=51_206_400).contains(&v) {
            return Err(PptxError::InvalidPptx(format!(
                "slide size {v} EMU is outside 914400..=51206400"
            )));
        }
    }
    let xml = w.read_utf8(main)?;
    let root = parse(&xml)?;
    let (cx, cy) = (size.cx_emu.to_string(), size.cy_emu.to_string());
    let change = match root.p("sldSz") {
        Some(n) => {
            let mut tag = n.open(&xml).to_owned();
            for (k, v) in [
                ("cx", Some(cx.as_str())),
                ("cy", Some(cy.as_str())),
                ("type", size.kind.as_deref()),
            ] {
                tag = patch_attr(&tag, k, v)?;
            }
            (n.span.start..n.body, tag)
        }
        None => {
            let kind = size
                .kind
                .as_deref()
                .map(|k| format!(r#" type="{}""#, xml_escape_attr(k)))
                .unwrap_or_default();
            let at = root.p("notesSz").map_or(root.close, |n| n.span.start);
            let sz = format!(r#"<p:sldSz cx="{cx}" cy="{cy}"{kind}/>"#);
            put_child(&xml, &root, None, at, sz)
        }
    };
    w.stage(main, splice(&xml, vec![change])?);
    Ok(())
}

/// [PptxEdit::SetHeaderFooter]. None writes p:hf on every master and layout,
/// then edits every slide. A slide gets the date, footer and slide number
/// placeholders that are on, copied from its layout or master, and loses those
/// that are off.
pub fn set_header_footer(
    w: &mut WorkingParts<'_>,
    main: &str,
    slide: Option<&str>,
    spec: &HeaderFooterSpec,
) -> Result<()> {
    if let Some(n) = spec.first_slide_num {
        let xml = w.read_utf8(main)?;
        let root = parse(&xml)?;
        let value = (n != 1).then(|| n.to_string());
        let tag = patch_attr(root.open(&xml), "firstSlideNum", value.as_deref())?;
        w.stage(main, splice(&xml, vec![(root.span.start..root.body, tag)])?);
    }
    let slides = match slide {
        Some(s) => vec![s.to_owned()],
        None => {
            for master in targets(w, main, REL_SLIDE_MASTER)? {
                write_footers(w, &master, &[], spec, false)?;
                for layout in targets(w, &master, REL_SLIDE_LAYOUT)? {
                    write_footers(w, &layout, std::slice::from_ref(&master), spec, false)?;
                }
            }
            slide_ops::slides(w, main)?
                .into_iter()
                .map(|s| s.2)
                .collect()
        }
    };
    for s in slides {
        let layout = slide_ops::related(w, &s, REL_SLIDE_LAYOUT)?;
        let master = match &layout {
            Some(l) => slide_ops::related(w, l, REL_SLIDE_MASTER)?,
            None => None,
        };
        let parents: Vec<String> = layout.into_iter().chain(master).collect();
        write_footers(w, &s, &parents, spec, true)?;
    }
    // New slide number placeholders and a new firstSlideNum change the cached numbers.
    slide_ops::refresh_slide_number_fields(w, main)
}

fn write_footers(
    w: &mut WorkingParts<'_>,
    part: &str,
    parents: &[String],
    spec: &HeaderFooterSpec,
    slide: bool,
) -> Result<()> {
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    let tree = root
        .p("cSld")
        .and_then(|c| c.p("spTree"))
        .ok_or_else(|| PptxError::InvalidPptx(format!("{part} has no shape tree")))?;
    let mut changes = Vec::new();
    if !slide {
        let mut hf = String::from("<p:hf");
        for (k, on) in [
            ("sldNum", spec.sld_num),
            ("hdr", spec.hdr),
            ("ftr", spec.ftr),
            ("dt", spec.dt),
        ] {
            if !on {
                hf += &format!(r#" {k}="0""#);
            }
        }
        let at = root
            .children
            .iter()
            .find(|c| {
                c.uri == NS_PML && matches!(c.name.as_str(), "txStyles" | "notesStyle" | "extLst")
            })
            .map_or(root.close, |c| c.span.start);
        changes.push(put_child(&xml, &root, root.p("hf"), at, hf + "/>"));
    }
    let parent_xml = parents
        .iter()
        .map(|p| w.read_utf8(p))
        .collect::<Result<Vec<_>>>()?;
    let parent_roots = parent_xml
        .iter()
        .map(|x| parse(x))
        .collect::<Result<Vec<_>>>()?;
    let own = placeholders(&root);
    let mut id = next_shape_id(&root);
    let at = tree.p("extLst").map_or(tree.close, |n| n.span.start);
    for (kind, on, text) in [
        ("dt", spec.dt, spec.dt_text.as_deref()),
        ("ftr", spec.ftr, spec.ftr_text.as_deref()),
        ("sldNum", spec.sld_num, None),
    ] {
        let body = footer_paragraph(part, kind, text);
        match own.iter().find(|p| p.key.kind == kind) {
            Some(ph) if !on && slide => changes.push((ph.shape.range(), String::new())),
            Some(ph) if on && text.is_some() => {
                changes.push(replace_paragraphs(&xml, ph.shape, body))
            }
            Some(_) => {}
            None if on => {
                let source = parent_roots.iter().find_map(|r| {
                    placeholders(r)
                        .into_iter()
                        .find(|p| p.key.kind == kind)
                        .map(|p| p.key)
                });
                // Nothing to inherit a position from.
                let Some(key) = source else { continue };
                let idx = key
                    .idx
                    .map(|i| format!(r#" idx="{i}""#))
                    .unwrap_or_default();
                let sp = format!(
                    r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{kind} {id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="{kind}"{idx}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{body}</p:txBody></p:sp>"#
                );
                changes.push(put_child(&xml, tree, None, at, sp));
                id += 1;
            }
            None => {}
        }
    }
    w.stage(part, splice(&xml, changes)?);
    Ok(())
}
fn footer_paragraph(part: &str, kind: &str, text: Option<&str>) -> String {
    let field = |kind: &str, text: &str| {
        let id = next_guid(&format!("{part}/{kind}"), &mut Default::default());
        format!(r#"<a:p><a:fld id="{id}" type="{kind}"><a:t>{text}</a:t></a:fld></a:p>"#)
    };
    match (kind, text) {
        (_, Some(t)) => format!("<a:p><a:r><a:t>{}</a:t></a:r></a:p>", xml_escape_text(t)),
        ("sldNum", None) => field("slidenum", "‹#›"),
        ("dt", None) => field("datetime1", ""),
        _ => "<a:p/>".into(),
    }
}
fn replace_paragraphs(xml: &str, shape: &Element, body: String) -> Change {
    let Some(tx) = shape.p("txBody") else {
        let at = shape.p("extLst").map_or(shape.close, |n| n.span.start);
        let tx = format!("<p:txBody><a:bodyPr/><a:lstStyle/>{body}</p:txBody>");
        return put_child(xml, shape, None, at, tx);
    };
    let mut paras = tx.children.iter().filter(|p| p.is(NS_DML, "p"));
    match paras.next() {
        Some(first) => {
            let end = paras.next_back().unwrap_or(first).span.end;
            (first.span.start..end, body)
        }
        None => put_child(xml, tx, None, tx.close, body),
    }
}

/// [PptxEdit::UpdateMasterLayout]. Shapes replace the shape with the same id,
/// or are added.
pub fn update_master_layout(
    w: &mut WorkingParts<'_>,
    part: &str,
    name: Option<&str>,
    background: Option<&FillSpec>,
    shapes: &[ShapeNode],
) -> Result<()> {
    let xml = w.read_utf8(part)?;
    let root = parse(&xml)?;
    if !root.is(NS_PML, "sldMaster") && !root.is(NS_PML, "sldLayout") {
        return Err(PptxError::InvalidPptx(format!(
            "{part} is not a slide master or layout"
        )));
    }
    if let Some(name) = name {
        let c = root
            .p("cSld")
            .ok_or_else(|| PptxError::InvalidPptx(format!("{part} has no cSld")))?;
        let tag = patch_attr(c.open(&xml), "name", Some(name))?;
        w.stage(part, splice(&xml, vec![(c.span.start..c.body, tag)])?);
    }
    if let Some(fill) = background {
        crate::shapes::set_slide_background(w, part, fill)?;
    }
    for shape in shapes {
        let exists = find_shape(&parse(&w.read_utf8(part)?)?, shape.id).is_ok();
        let connector = matches!(shape.kind, ShapeKind::Connector { .. });
        match (exists, connector) {
            (true, false) => crate::shapes::update_shape(w, part, shape)?,
            (true, true) => crate::shapes::update_connector(w, part, shape)?,
            (false, false) => drop(crate::shapes::add_shape(w, part, shape)?),
            (false, true) => drop(crate::shapes::add_connector(w, part, shape)?),
        }
    }
    Ok(())
}
