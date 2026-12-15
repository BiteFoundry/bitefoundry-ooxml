//! Presentation order, master chains and DrawingML property inheritance.
use crate::{
    overlay::WorkingParts,
    theme::{self, ColorMap, Theme},
    types::*,
    xml_util::*,
    PptxDeck,
};
use bitefoundry_opc::{related_part, resolve_rel_target, OpcPackage};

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
    pub default_style: TextStyleCascade,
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
        "obj" | "subTitle" => "body",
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
) -> Vec<PlaceholderInfo> {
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
            for p in [m, l, Some(&ph)].into_iter().flatten() {
                effective_xfrm = transform(p.shape).or(effective_xfrm);
                if let Some(tx) = p.shape.p("txBody") {
                    if let Some(list) = tx.a("lstStyle") {
                        styles.apply_list(list)
                    }
                    // Master and layout sample paragraphs may supply level defaults.
                    if !std::ptr::eq(p.shape, ph.shape) {
                        for pp in tx
                            .children
                            .iter()
                            .filter(|p| p.is(NS_DML, "p"))
                            .filter_map(|p| p.a("pPr"))
                        {
                            if let Some(style) =
                                styles.levels.get_mut(pp.num::<usize>("lvl").unwrap_or(0))
                            {
                                para_style(style, pp)
                            }
                        }
                    }
                }
            }
            PlaceholderInfo {
                part_path: path.into(),
                shape_id: ph.id,
                xml_span: ph.shape.span,
                placeholder: ph.key.clone(),
                raw_xfrm: transform(ph.shape),
                effective_xfrm,
                layout: l.map(|p| p.key.clone()),
                master: m.map(|p| p.key.clone()),
                styles,
            }
        })
        .collect()
}
fn related(pkg: &OpcPackage, source: &str, kind: &str) -> Result<Option<String>> {
    Ok(related_part(pkg, source, kind)?.map(|p| pkg.find_part_ci(&p).unwrap_or(&p).to_owned()))
}
fn read(pkg: &OpcPackage, part: &str) -> Result<Element> {
    parse(&pkg.read_part_xml_utf8(part)?)
}
fn size(n: Option<&Element>) -> SlideSize {
    let Some(n) = n else {
        return SlideSize::default();
    };
    SlideSize {
        cx_emu: n.num("cx").unwrap_or_default(),
        cy_emu: n.num("cy").unwrap_or_default(),
        kind: n.attr("type").map(Into::into),
    }
}
fn name(root: &Element) -> Option<String> {
    root.p("cSld")?.attr("name").map(Into::into)
}
fn title(root: &Element) -> Option<String> {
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
    pkg: &OpcPackage,
    path: &str,
    node: &Element,
    tag: &str,
    kind: &str,
) -> Result<Vec<(u32, String, String)>> {
    let rels = WorkingParts::new(pkg).read_rels(path)?;
    list(node, &format!("{tag}Lst"), tag)
        .map(|n| {
            let id = n.attr_ns(NS_REL, "id").unwrap_or_default();
            let rel = rels
                .iter()
                .find(|r| r.id == id && r.rel_type == kind && !r.is_external())
                .ok_or_else(|| PptxError::NotFound(format!("{path} relationship {id}")))?;
            let target = resolve_rel_target(path, &rel.target)?;
            let part = pkg
                .find_part_ci(&target)
                .ok_or(PptxError::NotFound(target))?;
            Ok((n.num("id").unwrap_or_default(), id.into(), part.into()))
        })
        .collect()
}

#[derive(Default)]
pub(crate) struct Index {
    pub summary: PresentationSummary,
    pub sections: Vec<SectionInfo>,
    pub shows: Vec<CustomShowInfo>,
    pub masters: Vec<MasterInfo>,
    pub layouts: Vec<LayoutInfo>,
    pub slides: Vec<SlideInfo>,
    pub defaults: TextStyleCascade,
}
pub(crate) fn index(pkg: &OpcPackage, path: &str) -> Result<Index> {
    let root = read(pkg, path)?;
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
    for (id, rel_id, part_path) in ids(pkg, path, &root, "sldMasterId", REL_SLIDE_MASTER)? {
        let master = read(pkg, &part_path)?;
        let mut layout_parts = Vec::new();
        for (id, rel_id, layout) in ids(pkg, &part_path, &master, "sldLayoutId", REL_SLIDE_LAYOUT)?
        {
            let tree = read(pkg, &layout)?;
            let placeholders = resolve_placeholders(
                &layout,
                &tree,
                &Element::default(),
                &master,
                &ix.defaults,
                false,
            );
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
            theme_part: related(pkg, &part_path, REL_THEME)?,
            part_path,
            layout_parts,
        });
    }
    for (slide_id, rel_id, part_path) in ids(pkg, path, &root, "sldId", REL_SLIDE)? {
        let slide = read(pkg, &part_path)?;
        let layout_part = related(pkg, &part_path, REL_SLIDE_LAYOUT)?;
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
            notes_part: related(pkg, &part_path, REL_NOTES_SLIDE)?,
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
        slide_size: size(root.p("sldSz")),
        notes_size: size(root.p("notesSz")),
        slide_count: ix.slides.len(),
        master_count: ix.masters.len(),
        layout_count: ix.layouts.len(),
        notes_master_parts: ids(pkg, path, &root, "notesMasterId", REL_NOTES_MASTER)?
            .into_iter()
            .map(|(_, _, p)| p)
            .collect(),
        protection: root.p("modifyVerifier").map(|n| ModifyProtectionInfo {
            attributes: n.attrs.clone(),
            xml_span: n.span,
        }),
        digitally_signed: pkg.is_digitally_signed()?.is_some(),
        has_vba_macros: crate::template::has_vba_macros(pkg, path)?,
    };
    Ok(ix)
}
impl PptxDeck {
    pub fn resolve_slide_inheritance(&self, slide_id: u32) -> Result<SlideInheritance> {
        let slide = self
            .slides()
            .iter()
            .find(|s| s.slide_id == slide_id)
            .ok_or_else(|| PptxError::NotFound(format!("slide {slide_id}")))?;
        Ok(SlideInheritance {
            slide: self.resolve_part(&slide.part_path, slide.layout_part.clone(), false)?,
            notes: slide
                .notes_part
                .as_deref()
                .map(|p| self.resolve_part(p, None, true))
                .transpose()?,
        })
    }
    fn resolve_part(
        &self,
        path: &str,
        layout_part: Option<String>,
        notes: bool,
    ) -> Result<Inheritance> {
        let pkg = self.package();
        let master_part = if notes {
            related(pkg, path, REL_NOTES_MASTER)?
                .or_else(|| self.summary().notes_master_parts.first().cloned())
        } else if let Some(l) = &layout_part {
            related(pkg, l, REL_SLIDE_MASTER)?
        } else {
            None
        };
        let theme_part = if let Some(m) = &master_part {
            related(pkg, m, REL_THEME)?
        } else {
            None
        };
        let theme = match &theme_part {
            Some(t) => Theme::parse(&pkg.read_part_xml_utf8(t)?)?,
            None => Theme::default(),
        };
        let load = |p: Option<&str>| {
            p.map(|p| read(pkg, p))
                .transpose()
                .map(Option::unwrap_or_default)
        };
        let master = load(master_part.as_deref())?;
        let layout = load(layout_part.as_deref())?;
        let root = read(pkg, path)?;
        let master_map = theme::color_map(&master, &ColorMap::new(), &ColorMap::new());
        let layout_map = theme::color_map(&layout, &master_map, &master_map);
        let color_map = theme::color_map(&root, &master_map, &layout_map);
        let mut background = None;
        for (node, part) in [
            (&root, Some(path)),
            (&layout, layout_part.as_deref()),
            (&master, master_part.as_deref()),
        ] {
            if let (Some(bg), Some(part)) = (node.p("cSld").and_then(|s| s.p("bg")), part) {
                let fill = bg.p("bgRef").or_else(|| bg.p("bgPr")?.a("solidFill"));
                background = Some(Background {
                    part_path: part.into(),
                    xml_span: bg.span,
                    style_index: bg.p("bgRef").and_then(|r| r.num("idx")),
                    color: fill.and_then(|f| {
                        f.children
                            .iter()
                            .find_map(|c| theme.parse_color(c, &color_map, None))
                    }),
                    effective_color: None,
                    xml: pkg.read_part_xml_utf8(part)?[bg.range()].into(),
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
        let placeholders = resolve_placeholders(path, &root, &layout, &master, &base, notes);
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
            // Stage 1B splits the slide flag (hides both) from the layout flag (hides the master).
            visibility: {
                let shown = root.flag("showMasterSp").unwrap_or(true)
                    && layout.flag("showMasterSp").unwrap_or(true);
                SlideVisibility {
                    show_master_sp: shown,
                    show_layout_sp: shown,
                }
            },
            placeholders,
            default_style: base,
        })
    }
}

/// The slide's header and footer flags, or the deck's defaults for no slide.
pub fn read_header_footer(
    _w: &WorkingParts<'_>,
    _main: &str,
    _slide: Option<&str>,
) -> Result<HeaderFooterSpec> {
    Err(PptxError::Unsupported("header and footer read".into()))
}

pub fn set_slide_size(_w: &mut WorkingParts<'_>, _main: &str, _size: &SlideSize) -> Result<()> {
    Err(PptxError::Unsupported("slide size edit".into()))
}

/// None edits every slide and the masters and layouts.
pub fn set_header_footer(
    _w: &mut WorkingParts<'_>,
    _main: &str,
    _slide: Option<&str>,
    _spec: &HeaderFooterSpec,
) -> Result<()> {
    Err(PptxError::Unsupported("header and footer edit".into()))
}

pub fn update_master_layout(
    _w: &mut WorkingParts<'_>,
    _part: &str,
    _name: Option<&str>,
    _background: Option<&FillSpec>,
    _shapes: &[ShapeNode],
) -> Result<()> {
    Err(PptxError::Unsupported("master and layout edit".into()))
}
