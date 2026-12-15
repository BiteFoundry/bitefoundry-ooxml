//! DrawingML text and appearance shared by shapes, notes and table cells.
//!
//! Edits are written over the source XML: an unchanged paragraph, run or
//! property element is copied as is, and a changed one keeps the attributes
//! and children the model does not cover.
use crate::{
    shapes::{find_shape, put_child},
    theme::percent,
    types::*,
    xml_util::*,
    WorkingParts,
};
use bitefoundry_opc::{resolve_rel_target, Relationship};
use std::collections::{BTreeMap, BTreeSet};

/// Whether any listed field differs from the source element's parsed value.
macro_rules! changed {
    ($old:expr, $new:expr, $($f:ident),+) => {
        $old.is_none_or(|o| $(o.$f != $new.$f)||+)
    };
}

fn pct(n: &Element, key: &str) -> Option<i32> {
    percent(n.attr(key)?)
}

pub(crate) fn crop(n: &Element) -> Option<CropRect> {
    let rect = n.a("srcRect")?;
    let [left, top, right, bottom] = ["l", "t", "r", "b"].map(|k| pct(rect, k).unwrap_or_default());
    Some(CropRect {
        left,
        top,
        right,
        bottom,
    })
}

pub(crate) fn crop_xml(r: &CropRect) -> String {
    format!(
        r#"<a:srcRect l="{}" t="{}" r="{}" b="{}"/>"#,
        r.left, r.top, r.right, r.bottom
    )
}

pub(crate) fn color(n: &Element) -> Option<ColorSpec> {
    n.children.iter().find_map(parse_deferred_color)
}

/// Parse a color element with its transforms unresolved and in source order,
/// so a scheme color keeps hueMod and alphaMod for the theme to apply.
pub fn parse_deferred_color(n: &Element) -> Option<ColorSpec> {
    use ColorSpec::*;
    use ColorTransform::*;
    if n.uri != NS_DML {
        return None;
    }
    let mut ops = vec![];
    for e in n.children.iter().filter(|e| e.uri == NS_DML) {
        let op = match (e.name.as_str(), pct(e, "val")) {
            ("comp", _) => Comp,
            ("inv", _) => Inv,
            ("gray", _) => Gray,
            ("gamma", _) => Gamma,
            ("invGamma", _) => InvGamma,
            (_, None) => continue,
            ("lum", Some(v)) => {
                ops.push(LumMod(0));
                LumOff(v)
            }
            ("sat", Some(v)) => {
                ops.push(SatMod(0));
                SatOff(v)
            }
            (name, Some(v)) => match name {
                "lumMod" => LumMod(v),
                "lumOff" => LumOff(v),
                "tint" => Tint(v),
                "shade" => Shade(v),
                "satMod" => SatMod(v),
                "satOff" => SatOff(v),
                "alpha" => Alpha(v),
                "alphaMod" => AlphaMod(v),
                "alphaOff" => AlphaOff(v),
                "hue" => Hue(v),
                "hueMod" => HueMod(v),
                "hueOff" => HueOff(v),
                "red" => Red(v),
                "redMod" => RedMod(v),
                "redOff" => RedOff(v),
                "green" => Green(v),
                "greenMod" => GreenMod(v),
                "greenOff" => GreenOff(v),
                "blue" => Blue(v),
                "blueMod" => BlueMod(v),
                "blueOff" => BlueOff(v),
                _ => continue,
            },
        };
        ops.push(op);
    }
    let hex = |s: &str| {
        let [_, r, g, b] = u32::from_str_radix(s, 16)
            .ok()
            .filter(|_| s.len() == 6)?
            .to_be_bytes();
        Some([r, g, b])
    };
    let v = n.attr("val");
    let p = |k| pct(n, k);
    Some(match n.name.as_str() {
        "srgbClr" => Srgb(hex(v?)?, ops),
        "schemeClr" => Scheme(v?.into(), ops),
        "sysClr" => Sys(v?.into(), n.attr("lastClr").and_then(hex), ops),
        "prstClr" => Preset(v?.into(), ops),
        "hslClr" => Hsl(n.num("hue")?, p("sat")?, p("lum")?, ops),
        "scrgbClr" => ScRgb(p("r")?, p("g")?, p("b")?, ops),
        _ => return None,
    })
}

fn fill(n: &Element) -> Option<FillSpec> {
    if n.uri != NS_DML {
        return None;
    }
    Some(match n.name.as_str() {
        "noFill" => FillSpec::None,
        "grpFill" => FillSpec::Group,
        "solidFill" => color(n).map(FillSpec::Solid).unwrap_or_default(),
        "gradFill" => FillSpec::Gradient {
            stops: n
                .a("gsLst")
                .into_iter()
                .flat_map(|l| &l.children)
                .filter(|s| s.is(NS_DML, "gs"))
                .filter_map(|s| Some((pct(s, "pos")?, color(s)?)))
                .collect(),
            angle_60k: n.a("lin").and_then(|l| l.num("ang")),
            path: n.a("path").and_then(|p| p.attr("path")).map(Into::into),
        },
        "blipFill" => FillSpec::Blip {
            rel_id: n
                .a("blip")
                .and_then(|b| {
                    b.attr_ns(NS_REL, "embed")
                        .or_else(|| b.attr_ns(NS_REL, "link"))
                })
                .unwrap_or_default()
                .into(),
            crop: crop(n),
        },
        "pattFill" => FillSpec::Pattern {
            preset: n.attr("prst").unwrap_or_default().into(),
            fg: n.a("fgClr").and_then(color),
            bg: n.a("bgClr").and_then(color),
        },
        _ => return None,
    })
}

/// Unmodeled fill details (tileRect, rotWithShape, tile modes) survive text
/// edits because an unchanged fill keeps its source XML.
pub fn parse_fill(parent: &Element) -> FillSpec {
    parent.children.iter().find_map(fill).unwrap_or_default()
}

pub(crate) fn attr(key: &str, value: Option<&str>) -> String {
    value
        .map(|v| format!(r#" {key}="{}""#, xml_escape_attr(v)))
        .unwrap_or_default()
}
fn number(key: &str, value: Option<impl std::fmt::Display>) -> String {
    value
        .map(|v| format!(r#" {key}="{v}""#))
        .unwrap_or_default()
}
fn validated(xml: String) -> Result<String> {
    validate_xml10_str(&xml)?;
    Ok(xml)
}

fn lookup<T: Clone>(table: &[(T, &str)], key: Option<&str>) -> Option<T> {
    let key = key?;
    table
        .iter()
        .find(|(_, k)| *k == key)
        .map(|(v, _)| v.clone())
}
fn name_of<T: PartialEq>(table: &[(T, &'static str)], value: &T) -> &'static str {
    table
        .iter()
        .find(|(v, _)| v == value)
        .map_or("", |(_, k)| k)
}
const ANCHORS: [(TextAnchor, &str); 5] = [
    (TextAnchor::Top, "t"),
    (TextAnchor::Center, "ctr"),
    (TextAnchor::Bottom, "b"),
    (TextAnchor::Justified, "just"),
    (TextAnchor::Distributed, "dist"),
];
const ALIGNS: [(TextAlign, &str); 5] = [
    (TextAlign::Left, "l"),
    (TextAlign::Center, "ctr"),
    (TextAlign::Right, "r"),
    (TextAlign::Justified, "just"),
    (TextAlign::Distributed, "dist"),
];
const TABS: [(TabAlign, &str); 4] = [
    (TabAlign::Left, "l"),
    (TabAlign::Center, "ctr"),
    (TabAlign::Right, "r"),
    (TabAlign::Decimal, "dec"),
];
const CAPS: [(TextCap, &str); 3] = [
    (TextCap::None, "none"),
    (TextCap::Small, "small"),
    (TextCap::All, "all"),
];
const COMPOUNDS: [(LineCompound, &str); 5] = [
    (LineCompound::Single, "sng"),
    (LineCompound::Double, "dbl"),
    (LineCompound::ThickThin, "thickThin"),
    (LineCompound::ThinThick, "thinThick"),
    (LineCompound::Triple, "tri"),
];
const LINE_ALIGNS: [(LineAlign, &str); 2] = [(LineAlign::Center, "ctr"), (LineAlign::Inset, "in")];

pub fn render_color_xml(color: &ColorSpec) -> Result<String> {
    use ColorSpec::*;
    let hex = |[r, g, b]: [u8; 3]| format!("{r:02X}{g:02X}{b:02X}");
    let (name, attrs, ops) = match color {
        Srgb(c, t) => ("srgbClr", attr("val", Some(&hex(*c))), t),
        Scheme(k, t) => ("schemeClr", attr("val", Some(k)), t),
        Sys(k, c, t) => (
            "sysClr",
            attr("val", Some(k)) + &attr("lastClr", c.map(hex).as_deref()),
            t,
        ),
        Preset(k, t) => ("prstClr", attr("val", Some(k)), t),
        Hsl(h, s, l, t) => ("hslClr", format!(r#" hue="{h}" sat="{s}" lum="{l}""#), t),
        ScRgb(r, g, b, t) => ("scrgbClr", format!(r#" r="{r}" g="{g}" b="{b}""#), t),
    };
    if ops.is_empty() {
        return validated(format!("<a:{name}{attrs}/>"));
    }
    let mut xml = format!("<a:{name}{attrs}>");
    for op in ops {
        xml += &transform_xml(op);
    }
    validated(xml + &format!("</a:{name}>"))
}

pub(crate) fn transform_xml(op: &ColorTransform) -> String {
    use ColorTransform::*;
    let (key, v) = match op {
        LumMod(v) => ("lumMod", v),
        LumOff(v) => ("lumOff", v),
        SatMod(v) => ("satMod", v),
        SatOff(v) => ("satOff", v),
        Tint(v) => ("tint", v),
        Shade(v) => ("shade", v),
        Alpha(v) => ("alpha", v),
        Hue(v) => ("hue", v),
        HueMod(v) => ("hueMod", v),
        HueOff(v) => ("hueOff", v),
        AlphaMod(v) => ("alphaMod", v),
        AlphaOff(v) => ("alphaOff", v),
        Red(v) => ("red", v),
        RedMod(v) => ("redMod", v),
        RedOff(v) => ("redOff", v),
        Green(v) => ("green", v),
        GreenMod(v) => ("greenMod", v),
        GreenOff(v) => ("greenOff", v),
        Blue(v) => ("blue", v),
        BlueMod(v) => ("blueMod", v),
        BlueOff(v) => ("blueOff", v),
        Comp => return "<a:comp/>".into(),
        Inv => return "<a:inv/>".into(),
        Gray => return "<a:gray/>".into(),
        Gamma => return "<a:gamma/>".into(),
        InvGamma => return "<a:invGamma/>".into(),
    };
    format!(r#"<a:{key} val="{v}"/>"#)
}

pub fn render_fill_xml(fill: &FillSpec) -> Result<String> {
    validated(match fill {
        FillSpec::Inherit => String::new(),
        FillSpec::None => "<a:noFill/>".into(),
        FillSpec::Group => "<a:grpFill/>".into(),
        FillSpec::Solid(c) => format!("<a:solidFill>{}</a:solidFill>", render_color_xml(c)?),
        FillSpec::Gradient {
            stops,
            angle_60k,
            path,
        } => {
            let mut xml = String::from("<a:gradFill><a:gsLst>");
            for (pos, c) in stops {
                xml += &format!(r#"<a:gs pos="{pos}">{}</a:gs>"#, render_color_xml(c)?);
            }
            xml += "</a:gsLst>";
            if let Some(v) = angle_60k {
                xml += &format!(r#"<a:lin ang="{v}"/>"#);
            } else if let Some(v) = path {
                xml += &format!(r#"<a:path path="{}"/>"#, xml_escape_attr(v));
            }
            xml + "</a:gradFill>"
        }
        FillSpec::Blip { rel_id, crop } => format!(
            r#"<a:blipFill><a:blip r:embed="{}"/>{}<a:stretch><a:fillRect/></a:stretch></a:blipFill>"#,
            xml_escape_attr(rel_id),
            crop.as_ref().map(crop_xml).unwrap_or_default()
        ),
        FillSpec::Pattern { preset, fg, bg } => {
            let mut xml = format!(r#"<a:pattFill prst="{}">"#, xml_escape_attr(preset));
            for (name, c) in [("fgClr", fg), ("bgClr", bg)] {
                if let Some(c) = c {
                    xml += &format!("<a:{name}>{}</a:{name}>", render_color_xml(c)?);
                }
            }
            xml + "</a:pattFill>"
        }
    })
}

const LINE_FILLS: [&str; 4] = ["noFill", "solidFill", "gradFill", "pattFill"];

pub fn parse_line(ln: &Element) -> LineSpec {
    let end = |key| {
        let n = ln.a(key)?;
        Some(LineEndSpec {
            kind: n.attr("type").unwrap_or("none").into(),
            width: n.attr("w").map(Into::into),
            length: n.attr("len").map(Into::into),
        })
    };
    LineSpec {
        width_emu: ln.num("w"),
        fill: ln
            .children
            .iter()
            .filter(|n| LINE_FILLS.contains(&n.name.as_str()))
            .find_map(fill)
            .unwrap_or_default(),
        dash: ln.a("prstDash").and_then(|n| n.attr("val")).map(Into::into),
        cap: ln.attr("cap").map(Into::into),
        head: end("headEnd"),
        tail: end("tailEnd"),
        join: ln.children.iter().find_map(|n| match n.name.as_str() {
            "round" => Some(LineJoin::Round),
            "bevel" => Some(LineJoin::Bevel),
            "miter" => Some(LineJoin::Miter(pct(n, "lim"))),
            _ => None,
        }),
        compound: lookup(&COMPOUNDS, ln.attr("cmpd")),
        align: lookup(&LINE_ALIGNS, ln.attr("algn")),
        cust_dash: ln
            .a("custDash")
            .into_iter()
            .flat_map(|c| &c.children)
            .filter(|d| d.is(NS_DML, "ds"))
            .filter_map(|d| {
                let len = |k| u32::try_from(pct(d, k)?).ok();
                Some((len("d")?, len("sp")?))
            })
            .collect(),
    }
}

/// CT_LineProperties only takes noFill, solidFill, gradFill or pattFill.
pub fn render_line_xml(line: &LineSpec) -> Result<String> {
    if matches!(line.fill, FillSpec::Group | FillSpec::Blip { .. }) {
        return Err(PptxError::InvalidPptx(
            "a:ln takes only noFill, solidFill, gradFill or pattFill".into(),
        ));
    }
    let mut xml = format!(
        "<a:ln{}{}{}{}>{}",
        number("w", line.width_emu),
        attr("cap", line.cap.as_deref()),
        attr("cmpd", line.compound.map(|c| name_of(&COMPOUNDS, &c))),
        attr("algn", line.align.map(|a| name_of(&LINE_ALIGNS, &a))),
        render_fill_xml(&line.fill)?
    );
    if !line.cust_dash.is_empty() {
        xml += "<a:custDash>";
        for (d, sp) in &line.cust_dash {
            xml += &format!(r#"<a:ds d="{d}" sp="{sp}"/>"#);
        }
        xml += "</a:custDash>";
    } else if let Some(dash) = &line.dash {
        xml += &format!(r#"<a:prstDash val="{}"/>"#, xml_escape_attr(dash));
    }
    xml += &match line.join {
        Some(LineJoin::Round) => "<a:round/>".into(),
        Some(LineJoin::Bevel) => "<a:bevel/>".into(),
        Some(LineJoin::Miter(lim)) => format!("<a:miter{}/>", number("lim", lim)),
        None => String::new(),
    };
    for (key, end) in [("headEnd", &line.head), ("tailEnd", &line.tail)] {
        if let Some(e) = end {
            xml += &format!(
                "<a:{key}{}{}{}/>",
                attr("type", Some(&e.kind)),
                attr("w", e.width.as_deref()),
                attr("len", e.length.as_deref())
            );
        }
    }
    validated(xml + "</a:ln>")
}

fn shadow(n: &Element) -> Option<ShadowSpec> {
    Some(ShadowSpec {
        color: color(n)?,
        blur_emu: n.num("blurRad").unwrap_or_default(),
        distance_emu: n.num("dist").unwrap_or_default(),
        direction_60k: n.num("dir").unwrap_or_default(),
    })
}

pub fn parse_shadow(sp_pr: &Element) -> Option<ShadowSpec> {
    shadow(sp_pr.a("effectLst")?.a("outerShdw")?)
}

/// Parse an a:effectLst element. Unmodeled attributes such as shadow
/// alignment stay in the source XML when the effect is unchanged.
pub fn parse_effects(lst: &Element) -> EffectSpec {
    EffectSpec {
        outer_shadow: lst.a("outerShdw").and_then(shadow),
        inner_shadow: lst.a("innerShdw").and_then(shadow),
        glow: lst.a("glow").and_then(|g| {
            Some(GlowSpec {
                color: color(g)?,
                radius_emu: g.num("rad").unwrap_or_default(),
            })
        }),
        soft_edge_emu: lst.a("softEdge").and_then(|n| n.num("rad")),
        reflection: lst.a("reflection").map(|r| ReflectionSpec {
            blur_emu: r.num("blurRad").unwrap_or_default(),
            distance_emu: r.num("dist").unwrap_or_default(),
            direction_60k: r.num("dir").unwrap_or_default(),
            start_alpha: pct(r, "stA"),
            end_alpha: pct(r, "endA"),
            end_pos: pct(r, "endPos"),
        }),
    }
}

pub fn render_effects_xml(effects: &EffectSpec) -> Result<String> {
    validated(effects_xml("", effects, None)?)
}

const EFFECTS: &[&[&str]] = &[
    &["blur"],
    &["fillOverlay"],
    &["glow"],
    &["innerShdw"],
    &["outerShdw"],
    &["prstShdw"],
    &["reflection"],
    &["softEdge"],
];
fn effects_xml(src: &str, e: &EffectSpec, old: Option<&Element>) -> Result<String> {
    let o = old.map(parse_effects);
    let o = o.as_ref();
    let shadow = |tag: &str, s: &Option<ShadowSpec>| -> Result<String> {
        let Some(s) = s else { return Ok(String::new()) };
        Ok(format!(
            r#"<a:{tag} blurRad="{}" dist="{}" dir="{}">{}</a:{tag}>"#,
            s.blur_emu,
            s.distance_emu,
            s.direction_60k,
            render_color_xml(&s.color)?
        ))
    };
    let mut k = vec![None; EFFECTS.len()];
    if changed!(o, e, glow) {
        k[2] = Some(match &e.glow {
            Some(g) => format!(
                r#"<a:glow rad="{}">{}</a:glow>"#,
                g.radius_emu,
                render_color_xml(&g.color)?
            ),
            None => String::new(),
        });
    }
    if changed!(o, e, inner_shadow) {
        k[3] = Some(shadow("innerShdw", &e.inner_shadow)?);
    }
    if changed!(o, e, outer_shadow) {
        k[4] = Some(shadow("outerShdw", &e.outer_shadow)?);
    }
    if changed!(o, e, reflection) {
        k[6] = Some(e.reflection.as_ref().map_or(String::new(), |r| {
            format!(
                "<a:reflection{}{}{}{}{}{}/>",
                number("blurRad", Some(r.blur_emu)),
                number("stA", r.start_alpha),
                number("endA", r.end_alpha),
                number("endPos", r.end_pos),
                number("dist", Some(r.distance_emu)),
                number("dir", Some(r.direction_60k))
            )
        }));
    }
    if changed!(o, e, soft_edge_emu) {
        k[7] = Some(
            e.soft_edge_emu
                .map_or(String::new(), |r| format!(r#"<a:softEdge rad="{r}"/>"#)),
        );
    }
    rebuild(src, old, "a:effectLst", EFFECTS, vec![], k, true)
}

type Attrs = Vec<(&'static str, Option<String>)>;
/// Queue an attribute write when its value differs from the source element.
fn set<S>(
    a: &mut Attrs,
    old: Option<&S>,
    new: &S,
    key: &'static str,
    f: impl Fn(&S) -> Option<String>,
) {
    let v = f(new);
    if old.is_none_or(|o| f(o) != v) {
        a.push((key, v));
    }
}
fn int(v: Option<impl ToString>) -> Option<String> {
    v.map(|v| v.to_string())
}
fn bit(v: Option<bool>) -> Option<String> {
    v.map(|v| u8::from(v).to_string())
}

/// Write `old` (or a new element) with the queued attributes patched and each
/// `Some` slot replacing the source children of that slot. Children the
/// slots do not name keep their place after the preceding known child.
fn rebuild(
    src: &str,
    old: Option<&Element>,
    name: &str,
    slots: &[&[&str]],
    attrs: Attrs,
    kids: Vec<Option<String>>,
    keep_empty: bool,
) -> Result<String> {
    if let Some(o) = old.filter(|_| attrs.is_empty() && kids.iter().all(Option::is_none)) {
        return Ok(src[o.range()].into());
    }
    let mut open = old.map_or_else(|| format!("<{name}>"), |o| o.open(src).to_owned());
    for (key, value) in &attrs {
        open = patch_attr(&open, key, value.as_deref())?;
    }
    let mut own = vec![String::new(); slots.len()];
    let mut after = vec![String::new(); slots.len() + 1];
    let mut at = 0;
    for c in old.map_or(&[][..], |o| &o.children) {
        let slot = (c.uri == NS_DML)
            .then(|| slots.iter().position(|s| s.contains(&c.name.as_str())))
            .flatten();
        match slot {
            Some(i) => {
                own[i] += &src[c.range()];
                at = i + 1;
            }
            None => after[at] += &src[c.range()],
        }
    }
    let mut body = std::mem::take(&mut after[0]);
    for (i, kid) in kids.into_iter().enumerate() {
        body += kid.as_deref().unwrap_or(&own[i]);
        body += &after[i + 1];
    }
    if old.is_none() && !keep_empty && body.is_empty() && attrs.iter().all(|(_, v)| v.is_none()) {
        return Ok(String::new());
    }
    let bare = open
        .trim_end()
        .trim_end_matches('>')
        .trim_end_matches('/')
        .trim_end();
    if body.is_empty() {
        return Ok(format!("{bare}/>"));
    }
    Ok(format!("{bare}>{body}</{}>", qname(bare)))
}
fn qname(open: &str) -> &str {
    open[1..]
        .split(|c: char| c.is_ascii_whitespace() || c == '>' || c == '/')
        .next()
        .unwrap_or_default()
}
fn opening(tag: &str) -> String {
    tag.strip_suffix("/>")
        .map_or_else(|| tag.into(), |t| format!("{}>", t.trim_end()))
}

fn props(n: &Element) -> TextBodyProps {
    let autofit = if let Some(f) = n.a("normAutofit") {
        Some(AutofitMode::Normal {
            font_scale_pct: pct(f, "fontScale").unwrap_or(100000),
            ln_spc_reduction_pct: pct(f, "lnSpcReduction").unwrap_or(0),
        })
    } else if n.a("spAutoFit").is_some() {
        Some(AutofitMode::Shape)
    } else {
        n.a("noAutofit").map(|_| AutofitMode::None)
    };
    TextBodyProps {
        left_inset: n.num("lIns"),
        right_inset: n.num("rIns"),
        top_inset: n.num("tIns"),
        bottom_inset: n.num("bIns"),
        anchor: lookup(&ANCHORS, n.attr("anchor")),
        wrap: n.attr("wrap").map(|v| v != "none"),
        vertical: n.attr("vert").map(Into::into),
        autofit,
        num_col: n.num("numCol"),
        spc_col_emu: n.num("spcCol"),
        rot_60k: n.num("rot"),
        upright: n.flag("upright"),
        anchor_ctr: n.flag("anchorCtr"),
        wordart_warp: n
            .a("prstTxWarp")
            .and_then(|w| w.attr("prst"))
            .map(Into::into),
    }
}

const BODY: &[&[&str]] = &[
    &["prstTxWarp"],
    &["noAutofit", "normAutofit", "spAutoFit"],
    &["scene3d"],
    &["sp3d", "flatTx"],
    &["extLst"],
];
fn body_pr(src: &str, p: &TextBodyProps, old: Option<&Element>) -> Result<String> {
    let o = old.map(props);
    let o = o.as_ref();
    let mut a = vec![];
    set(&mut a, o, p, "lIns", |p| int(p.left_inset));
    set(&mut a, o, p, "rIns", |p| int(p.right_inset));
    set(&mut a, o, p, "tIns", |p| int(p.top_inset));
    set(&mut a, o, p, "bIns", |p| int(p.bottom_inset));
    set(&mut a, o, p, "anchor", |p| {
        p.anchor.as_ref().map(|v| name_of(&ANCHORS, v).into())
    });
    set(&mut a, o, p, "wrap", |p| {
        p.wrap.map(|v| if v { "square" } else { "none" }.into())
    });
    set(&mut a, o, p, "vert", |p| p.vertical.clone());
    set(&mut a, o, p, "rot", |p| int(p.rot_60k));
    set(&mut a, o, p, "numCol", |p| int(p.num_col));
    set(&mut a, o, p, "spcCol", |p| int(p.spc_col_emu));
    set(&mut a, o, p, "upright", |p| bit(p.upright));
    set(&mut a, o, p, "anchorCtr", |p| bit(p.anchor_ctr));
    let mut k = vec![None; BODY.len()];
    if changed!(o, p, wordart_warp) {
        k[0] = Some(p.wordart_warp.as_ref().map_or(String::new(), |w| {
            format!(
                r#"<a:prstTxWarp prst="{}"><a:avLst/></a:prstTxWarp>"#,
                xml_escape_attr(w)
            )
        }));
    }
    if changed!(o, p, autofit) {
        k[1] = Some(match &p.autofit {
            None => String::new(),
            Some(AutofitMode::None) => "<a:noAutofit/>".into(),
            Some(AutofitMode::Shape) => "<a:spAutoFit/>".into(),
            Some(AutofitMode::Normal {
                font_scale_pct,
                ln_spc_reduction_pct,
            }) => format!(
                r#"<a:normAutofit fontScale="{font_scale_pct}" lnSpcReduction="{ln_spc_reduction_pct}"/>"#
            ),
        });
    }
    rebuild(src, old, "a:bodyPr", BODY, a, k, true)
}

fn typeface(n: Option<&Element>) -> Option<String> {
    n?.attr("typeface").map(Into::into)
}
/// Character properties of an a:rPr, a:defRPr or a:endParaRPr.
fn char_style(r: &Element) -> TextStyle {
    let fill = parse_fill(r);
    TextStyle {
        size_100pt: r.num("sz"),
        bold: r.flag("b"),
        italic: r.flag("i"),
        underline: r.attr("u").map(Into::into),
        strike: r.attr("strike").map(Into::into),
        lang: r.attr("lang").map(Into::into),
        latin: typeface(r.a("latin")),
        ea: typeface(r.a("ea")),
        cs: typeface(r.a("cs")),
        sym_font: typeface(r.a("sym")),
        fill: (fill != FillSpec::Inherit).then_some(fill),
        baseline_pct: pct(r, "baseline"),
        cap: lookup(&CAPS, r.attr("cap")),
        spc_100pt: r.num("spc"),
        kern_100pt: r.num("kern"),
        highlight: r.a("highlight").and_then(color),
        outline: r.a("ln").map(|n| Box::new(parse_line(n))),
        effects: r.a("effectLst").map(|n| Box::new(parse_effects(n))),
        ..Default::default()
    }
}

#[derive(Clone, Copy)]
struct Ctx<'a> {
    part: &'a str,
    rels: &'a [Relationship],
    ids: &'a BTreeMap<String, u32>,
}

fn para_style(pr: &Element, cx: &Ctx<'_>) -> TextStyle {
    let mut s = pr.a("defRPr").map(char_style).unwrap_or_default();
    s.align = pr.attr("algn").map(|a| {
        let a = match a {
            "justLow" => "just",
            "thaiDist" => "dist",
            a => a,
        };
        lookup(&ALIGNS, Some(a)).unwrap_or(TextAlign::Left)
    });
    s.margin_left = pr.num("marL");
    s.mar_r_emu = pr.num("marR");
    s.indent = pr.num("indent");
    s.rtl = pr.flag("rtl");
    s.bullet_font = typeface(pr.a("buFont"));
    s.bullet = if pr.a("buNone").is_some() {
        Some(BulletSpec::None)
    } else if let Some(c) = pr.a("buChar").and_then(|n| n.attr("char")) {
        Some(BulletSpec::Char(c.into()))
    } else {
        pr.a("buAutoNum").map(|n| BulletSpec::AutoNum {
            scheme: n.attr("type").unwrap_or_default().into(),
            start_at: n.num("startAt").unwrap_or(1),
        })
    };
    s.bu_blip_part = pr
        .a("buBlip")
        .and_then(|b| b.a("blip")?.attr_ns(NS_REL, "embed"))
        .and_then(|id| cx.rels.iter().find(|r| r.id == id && !r.is_external()))
        .and_then(|r| resolve_rel_target(cx.part, &r.target).ok());
    s.bu_clr = pr.a("buClr").and_then(color);
    s.bu_sz_pct = pr.a("buSzPct").and_then(|n| pct(n, "val"));
    s.bu_sz_pts = pr.a("buSzPts").and_then(|n| n.num("val"));
    s.tab_stops = pr
        .a("tabLst")
        .into_iter()
        .flat_map(|l| &l.children)
        .filter(|t| t.is(NS_DML, "tab"))
        .map(|t| TabStop {
            pos_emu: t.num("pos").unwrap_or_default(),
            align: lookup(&TABS, t.attr("algn")),
        })
        .collect();
    for (key, dst) in [
        ("lnSpc", &mut s.line_spacing),
        ("spcBef", &mut s.space_before),
        ("spcAft", &mut s.space_after),
    ] {
        *dst = pr.a(key).and_then(|n| {
            n.a("spcPct")
                .and_then(|n| pct(n, "val"))
                .map(TextSpacing::Percent)
                .or_else(|| n.a("spcPts")?.num("val").map(TextSpacing::Points))
        });
    }
    s
}

const JUMP: &str = "ppaction://hlinksldjump";
fn hyperlink(
    n: &Element,
    source: &str,
    rels: &[Relationship],
    ids: &BTreeMap<String, u32>,
) -> Result<Option<HyperlinkAction>> {
    let action = n.attr("action").unwrap_or_default();
    let id = n.attr_ns(NS_REL, "id").unwrap_or_default();
    let rel = rels.iter().find(|r| r.id == id);
    if action == JUMP {
        if let Some(rel) = rel.filter(|r| !r.is_external()) {
            let target = resolve_rel_target(source, &rel.target)?;
            if let Some((_, &target_slide_id)) =
                ids.iter().find(|(k, _)| k.eq_ignore_ascii_case(&target))
            {
                return Ok(Some(HyperlinkAction::SlideJump {
                    rel_id: id.into(),
                    target_slide_id,
                }));
            }
        }
        return Ok(None);
    }
    if action.starts_with("ppaction://") {
        return Ok(Some(HyperlinkAction::Builtin(action.into())));
    }
    Ok(rel
        .filter(|r| r.is_external())
        .map(|r| HyperlinkAction::External(r.target.clone())))
}

fn math_choice(ac: &Element) -> Option<&Element> {
    ac.children
        .iter()
        .filter(|c| c.is(NS_MC, "Choice"))
        .find_map(|c| c.child(NS_A14, "m"))
}
/// Paragraph children that become [TextRun]s.
fn is_run(n: &Element) -> bool {
    n.uri == NS_DML && matches!(n.name.as_str(), "r" | "br" | "fld")
        || n.is(NS_A14, "m")
        || n.is(NS_MC, "AlternateContent") && math_choice(n).is_some()
}
fn runs(p: &Element) -> impl Iterator<Item = &Element> {
    p.children.iter().filter(|n| is_run(n))
}

fn field_kind(kind: &str) -> Option<FieldKind> {
    match kind {
        "slidenum" => Some(FieldKind::SlideNum),
        "footer" => Some(FieldKind::Footer),
        "header" => Some(FieldKind::Header),
        k if k.starts_with("datetime") => Some(FieldKind::DateTime(k.into())),
        _ => None,
    }
}
fn field_name(kind: &FieldKind) -> String {
    match kind {
        FieldKind::SlideNum => "slidenum".into(),
        FieldKind::DateTime(k) => k.clone(),
        FieldKind::Footer => "footer".into(),
        FieldKind::Header => "header".into(),
    }
}

fn parse_run(r: &Element, cx: &Ctx<'_>) -> Result<TextRun> {
    if r.uri != NS_DML {
        // a14:m, bare or as the a14 choice of an inline mc:AlternateContent.
        let m = math_choice(r).unwrap_or(r);
        let fallback = r
            .child(NS_MC, "Fallback")
            .into_iter()
            .flat_map(|f| f.children.iter().filter(|n| n.uri == NS_DML && is_run(n)))
            .map(|n| parse_run(n, cx))
            .collect::<Result<Vec<_>>>()?;
        return Ok(TextRun {
            text: if fallback.is_empty() {
                math_text(m)
            } else {
                fallback.iter().map(|r| r.text.as_str()).collect()
            },
            style: fallback
                .first()
                .map(|r| r.style.clone())
                .unwrap_or_default(),
            equation: Some(Box::new(math_seq(m))),
            xml_span: Some(r.span),
            ..Default::default()
        });
    }
    let pr = r.a("rPr");
    let line_break = r.name == "br";
    let field_type = r.attr("type").filter(|_| r.name == "fld");
    Ok(TextRun {
        text: if line_break {
            "\n".into()
        } else {
            r.a("t").map(|t| t.text.clone()).unwrap_or_default()
        },
        style: pr.map(char_style).unwrap_or_default(),
        line_break,
        field_type: field_type.map(Into::into),
        field: field_type.and_then(field_kind),
        equation: None,
        hyperlink: pr
            .and_then(|pr| pr.a("hlinkClick"))
            .map(|h| hyperlink(h, cx.part, cx.rels, cx.ids))
            .transpose()?
            .flatten(),
        xml_span: Some(r.span),
    })
}

fn parse_paragraph(p: &Element, cx: &Ctx<'_>) -> Result<TextParagraph> {
    let pr = p.a("pPr");
    Ok(TextParagraph {
        level: pr.and_then(|n| n.num::<u32>("lvl")).unwrap_or(0).min(8) as u8,
        style: pr.map(|n| para_style(n, cx)).unwrap_or_default(),
        runs: runs(p).map(|r| parse_run(r, cx)).collect::<Result<_>>()?,
        end_para_rpr: p.a("endParaRPr").map(|n| Box::new(char_style(n))),
        xml_span: Some(p.span),
    })
}

/// Office Math under an inline `mc:AlternateContent` is only visible in a
/// tree scanned with every branch kept (`scan(xml, None)`).
pub fn parse_text_body(
    tx_body: &Element,
    slide_part: &str,
    rels: &[Relationship],
    slide_ids: &BTreeMap<String, u32>,
) -> Result<TextBody> {
    let cx = Ctx {
        part: slide_part,
        rels,
        ids: slide_ids,
    };
    Ok(TextBody {
        props: tx_body.a("bodyPr").map(props).unwrap_or_default(),
        paragraphs: tx_body
            .children
            .iter()
            .filter(|p| p.is(NS_DML, "p"))
            .map(|p| parse_paragraph(p, &cx))
            .collect::<Result<_>>()?,
        xml_span: Some(tx_body.span),
    })
}

fn math_text(n: &Element) -> String {
    if n.is(NS_M, "t") {
        return n.text.clone();
    }
    n.children.iter().map(math_text).collect()
}
fn math_seq(n: &Element) -> OmmlNode {
    let mut items: Vec<_> = n
        .children
        .iter()
        .filter(|c| c.uri == NS_M && !c.name.ends_with("Pr"))
        .map(math)
        .collect();
    if items.len() == 1 {
        items.remove(0)
    } else {
        OmmlNode::Seq(items)
    }
}
fn math(n: &Element) -> OmmlNode {
    use OmmlNode::*;
    let part = |name| Box::new(n.child(NS_M, name).map_or(Seq(vec![]), math_seq));
    let some = |name| {
        n.child(NS_M, name)
            .filter(|c| c.children.iter().any(|c| !c.name.ends_with("Pr")))
            .map(|c| Box::new(math_seq(c)))
    };
    let chr = |pr, key, default: &str| {
        n.child(NS_M, pr)
            .and_then(|p| p.child(NS_M, key)?.attr_ns(NS_M, "val"))
            .unwrap_or(default)
            .to_owned()
    };
    let all = |parent: &Element, name| {
        parent
            .children
            .iter()
            .filter(|c| c.is(NS_M, name))
            .map(math_seq)
            .collect::<Vec<_>>()
    };
    match n.name.as_str() {
        "r" => Run(math_text(n)),
        "f" => Fraction {
            num: part("num"),
            den: part("den"),
        },
        "sSup" => Sup {
            base: part("e"),
            sup: part("sup"),
        },
        "sSub" => Sub {
            base: part("e"),
            sub: part("sub"),
        },
        "sSubSup" => SubSup {
            base: part("e"),
            sub: part("sub"),
            sup: part("sup"),
        },
        "rad" => Radical {
            degree: some("deg"),
            base: part("e"),
        },
        "d" => Delim {
            open: chr("dPr", "begChr", "("),
            close: chr("dPr", "endChr", ")"),
            items: all(n, "e"),
        },
        "m" => Matrix(
            n.children
                .iter()
                .filter(|c| c.is(NS_M, "mr"))
                .map(|r| all(r, "e"))
                .collect(),
        ),
        "nary" => Nary {
            op: chr("naryPr", "chr", "\u{222B}"),
            sub: some("sub"),
            sup: some("sup"),
            base: part("e"),
        },
        _ => math_seq(n),
    }
}
fn text_xml(tag: &str, text: &str) -> String {
    let space = if text.trim() != text || text.contains("  ") {
        r#" xml:space="preserve""#
    } else {
        ""
    };
    format!("<{tag}{space}>{}</{tag}>", xml_escape_text(text))
}
fn omml(n: &OmmlNode) -> String {
    use OmmlNode::*;
    let e = |tag: &str, n: &OmmlNode| format!("<m:{tag}>{}</m:{tag}>", omml(n));
    let opt = |tag: &str, n: &Option<Box<OmmlNode>>| {
        n.as_deref().map_or(format!("<m:{tag}/>"), |n| e(tag, n))
    };
    let val = |tag: &str, v: &str| format!(r#"<m:{tag} m:val="{}"/>"#, xml_escape_attr(v));
    let hide = |tag: &str, n: &Option<Box<OmmlNode>>| {
        if n.is_none() {
            val(tag, "1")
        } else {
            String::new()
        }
    };
    let items = |v: &[OmmlNode]| v.iter().map(|n| e("e", n)).collect::<String>();
    match n {
        Run(t) => format!("<m:r>{}</m:r>", text_xml("m:t", t)),
        Seq(v) => v.iter().map(omml).collect(),
        Fraction { num, den } => format!("<m:f>{}{}</m:f>", e("num", num), e("den", den)),
        Sup { base, sup } => format!("<m:sSup>{}{}</m:sSup>", e("e", base), e("sup", sup)),
        Sub { base, sub } => format!("<m:sSub>{}{}</m:sSub>", e("e", base), e("sub", sub)),
        SubSup { base, sub, sup } => format!(
            "<m:sSubSup>{}{}{}</m:sSubSup>",
            e("e", base),
            e("sub", sub),
            e("sup", sup)
        ),
        Radical { degree, base } => format!(
            "<m:rad><m:radPr>{}</m:radPr>{}{}</m:rad>",
            hide("degHide", degree),
            opt("deg", degree),
            e("e", base)
        ),
        Delim {
            open,
            close,
            items: v,
        } => format!(
            "<m:d><m:dPr>{}{}</m:dPr>{}</m:d>",
            val("begChr", open),
            val("endChr", close),
            items(v)
        ),
        Matrix(rows) => format!(
            "<m:m>{}</m:m>",
            rows.iter()
                .map(|r| format!("<m:mr>{}</m:mr>", items(r)))
                .collect::<String>()
        ),
        Nary { op, sub, sup, base } => format!(
            "<m:nary><m:naryPr>{}{}{}</m:naryPr>{}{}{}</m:nary>",
            val("chr", op),
            hide("subHide", sub),
            hide("supHide", sup),
            opt("sub", sub),
            opt("sup", sup),
            e("e", base)
        ),
    }
}

const PPR: &[&[&str]] = &[
    &["lnSpc"],
    &["spcBef"],
    &["spcAft"],
    &["buClrTx", "buClr"],
    &["buSzTx", "buSzPct", "buSzPts"],
    &["buFontTx", "buFont"],
    &["buNone", "buAutoNum", "buChar", "buBlip"],
    &["tabLst"],
    &["defRPr"],
    &["extLst"],
];
const RPR: &[&[&str]] = &[
    &["ln"],
    &[
        "noFill",
        "solidFill",
        "gradFill",
        "blipFill",
        "pattFill",
        "grpFill",
    ],
    &["effectLst", "effectDag"],
    &["highlight"],
    &["uLnTx", "uLn"],
    &["uFillTx", "uFill"],
    &["latin"],
    &["ea"],
    &["cs"],
    &["sym"],
    &["hlinkClick"],
    &["hlinkMouseOver"],
    &["rtl"],
    &["extLst"],
];

/// a:rPr, a:defRPr or a:endParaRPr. `link` replaces the hlinkClick slot.
fn rpr_xml(
    src: &str,
    name: &str,
    s: &TextStyle,
    old: Option<&Element>,
    link: Option<String>,
    keep_empty: bool,
) -> Result<String> {
    let o = old.map(char_style);
    let o = o.as_ref();
    let mut a = vec![];
    set(&mut a, o, s, "sz", |s| int(s.size_100pt));
    set(&mut a, o, s, "b", |s| bit(s.bold));
    set(&mut a, o, s, "i", |s| bit(s.italic));
    set(&mut a, o, s, "lang", |s| s.lang.clone());
    set(&mut a, o, s, "u", |s| s.underline.clone());
    set(&mut a, o, s, "strike", |s| s.strike.clone());
    set(&mut a, o, s, "kern", |s| int(s.kern_100pt));
    set(&mut a, o, s, "cap", |s| {
        s.cap.map(|c| name_of(&CAPS, &c).into())
    });
    set(&mut a, o, s, "spc", |s| int(s.spc_100pt));
    set(&mut a, o, s, "baseline", |s| int(s.baseline_pct));
    let mut k = vec![None; RPR.len()];
    if changed!(o, s, outline) {
        k[0] = Some(
            s.outline
                .as_deref()
                .map(render_line_xml)
                .transpose()?
                .unwrap_or_default(),
        );
    }
    if changed!(o, s, fill) {
        k[1] = Some(
            s.fill
                .as_ref()
                .map(render_fill_xml)
                .transpose()?
                .unwrap_or_default(),
        );
    }
    if changed!(o, s, effects) {
        let lst = old.and_then(|n| n.a("effectLst"));
        k[2] = Some(
            s.effects
                .as_deref()
                .map(|e| effects_xml(src, e, lst))
                .transpose()?
                .unwrap_or_default(),
        );
    }
    if changed!(o, s, highlight) {
        k[3] = Some(match &s.highlight {
            Some(c) => format!("<a:highlight>{}</a:highlight>", render_color_xml(c)?),
            None => String::new(),
        });
    }
    for (i, key, new, old) in [
        (6, "latin", &s.latin, o.map(|o| &o.latin)),
        (7, "ea", &s.ea, o.map(|o| &o.ea)),
        (8, "cs", &s.cs, o.map(|o| &o.cs)),
        (9, "sym", &s.sym_font, o.map(|o| &o.sym_font)),
    ] {
        if old != Some(new) {
            k[i] = Some(new.as_ref().map_or(String::new(), |v| {
                format!(r#"<a:{key} typeface="{}"/>"#, xml_escape_attr(v))
            }));
        }
    }
    k[10] = link;
    rebuild(src, old, name, RPR, a, k, keep_empty)
}

enum Bind<'a> {
    Link(&'a HyperlinkAction),
    Image(&'a str),
}

struct Writer<'a, F> {
    src: &'a str,
    cx: Option<Ctx<'a>>,
    bind: F,
    fields: BTreeSet<String>,
}

impl<F: FnMut(Bind<'_>) -> Result<String>> Writer<'_, F> {
    fn ppr(&mut self, p: &TextParagraph, old: Option<&Element>) -> Result<String> {
        let src = self.src;
        let o = old.zip(self.cx).map(|(n, cx)| para_style(n, &cx));
        let o = o.as_ref();
        let s = &p.style;
        let level = p.level.min(8);
        let mut a = vec![];
        if old.map(|n| n.num::<u32>("lvl").unwrap_or(0).min(8) as u8) != Some(level) {
            a.push(("lvl", Some(level.to_string())));
        }
        set(&mut a, o, s, "algn", |s| {
            s.align.as_ref().map(|v| name_of(&ALIGNS, v).into())
        });
        set(&mut a, o, s, "marL", |s| int(s.margin_left));
        set(&mut a, o, s, "indent", |s| int(s.indent));
        set(&mut a, o, s, "marR", |s| int(s.mar_r_emu));
        set(&mut a, o, s, "rtl", |s| bit(s.rtl));
        let mut k = vec![None; PPR.len()];
        for (i, (key, new, old)) in [
            ("lnSpc", &s.line_spacing, o.map(|o| &o.line_spacing)),
            ("spcBef", &s.space_before, o.map(|o| &o.space_before)),
            ("spcAft", &s.space_after, o.map(|o| &o.space_after)),
        ]
        .into_iter()
        .enumerate()
        {
            if old != Some(new) {
                k[i] = Some(new.as_ref().map_or(String::new(), |v| {
                    let (kind, v) = match v {
                        TextSpacing::Points(v) => ("spcPts", v),
                        TextSpacing::Percent(v) => ("spcPct", v),
                    };
                    format!(r#"<a:{key}><a:{kind} val="{v}"/></a:{key}>"#)
                }));
            }
        }
        if changed!(o, s, bu_clr) {
            k[3] = Some(match &s.bu_clr {
                Some(c) => format!("<a:buClr>{}</a:buClr>", render_color_xml(c)?),
                None => String::new(),
            });
        }
        if changed!(o, s, bu_sz_pct, bu_sz_pts) {
            k[4] = Some(match (s.bu_sz_pct, s.bu_sz_pts) {
                (Some(v), _) => format!(r#"<a:buSzPct val="{v}"/>"#),
                (_, Some(v)) => format!(r#"<a:buSzPts val="{v}"/>"#),
                _ => String::new(),
            });
        }
        if changed!(o, s, bullet_font) {
            k[5] = Some(s.bullet_font.as_ref().map_or(String::new(), |f| {
                format!(r#"<a:buFont typeface="{}"/>"#, xml_escape_attr(f))
            }));
        }
        if changed!(o, s, bullet, bu_blip_part) {
            k[6] = Some(match (&s.bu_blip_part, &s.bullet) {
                (Some(part), _) => format!(
                    r#"<a:buBlip><a:blip r:embed="{}"/></a:buBlip>"#,
                    xml_escape_attr(&(self.bind)(Bind::Image(part))?)
                ),
                (_, Some(BulletSpec::None)) => "<a:buNone/>".into(),
                (_, Some(BulletSpec::Char(c))) => {
                    format!(r#"<a:buChar char="{}"/>"#, xml_escape_attr(c))
                }
                (_, Some(BulletSpec::AutoNum { scheme, start_at })) => format!(
                    r#"<a:buAutoNum type="{}" startAt="{start_at}"/>"#,
                    xml_escape_attr(scheme)
                ),
                (None, None) => String::new(),
            });
        }
        if changed!(o, s, tab_stops) && !(old.is_none() && s.tab_stops.is_empty()) {
            let mut tabs = String::new();
            for t in &s.tab_stops {
                tabs += &format!(
                    r#"<a:tab pos="{}"{}/>"#,
                    t.pos_emu,
                    attr("algn", t.align.map(|a| name_of(&TABS, &a)))
                );
            }
            k[7] = Some(if tabs.is_empty() {
                tabs
            } else {
                format!("<a:tabLst>{tabs}</a:tabLst>")
            });
        }
        let def = old.and_then(|n| n.a("defRPr"));
        k[8] = Some(rpr_xml(src, "a:defRPr", s, def, None, false)?);
        rebuild(src, old, "a:pPr", PPR, a, k, true)
    }

    fn run(&mut self, r: &TextRun, old: Option<(&Element, &TextRun)>) -> Result<String> {
        let src = self.src;
        let (oe, or) = (old.map(|o| o.0), old.map(|o| o.1));
        if let Some(eq) = &r.equation {
            // The math is the content; a changed fallback text alone keeps it.
            if let Some((e, _)) =
                old.filter(|(e, q)| q.equation == r.equation && e.alt_wrapper.is_none())
            {
                return Ok(src[e.range()].into());
            }
            // As PowerPoint writes it: readers without a14 show the text run.
            return Ok(format!(
                r#"<mc:AlternateContent xmlns:mc="{NS_MC}"><mc:Choice xmlns:a14="{NS_A14}" Requires="a14"><a14:m><m:oMathPara xmlns:m="{NS_M}"><m:oMath>{}</m:oMath></m:oMathPara></a14:m></mc:Choice><mc:Fallback><a:r>{}{}</a:r></mc:Fallback></mc:AlternateContent>"#,
                omml(eq),
                rpr_xml("", "a:rPr", &r.style, None, None, false)?,
                text_xml("a:t", &r.text)
            ));
        }
        let link = if or.is_none_or(|q| q.hyperlink != r.hyperlink) {
            Some(match &r.hyperlink {
                None => String::new(),
                Some(HyperlinkAction::Builtin(a)) => link_xml(None, Some(a))?,
                Some(action) => link_xml(
                    Some(&(self.bind)(Bind::Link(action))?),
                    matches!(action, HyperlinkAction::SlideJump { .. }).then_some(JUMP),
                )?,
            })
        } else {
            None
        };
        let pr = rpr_xml(
            src,
            "a:rPr",
            &r.style,
            oe.and_then(|e| e.a("rPr")),
            link,
            false,
        )?;
        if r.line_break {
            return Ok(if pr.is_empty() {
                "<a:br/>".into()
            } else {
                format!("<a:br>{pr}</a:br>")
            });
        }
        let t = text_xml("a:t", &r.text);
        let Some(kind) = r
            .field_type
            .clone()
            .or_else(|| r.field.as_ref().map(field_name))
        else {
            let open = oe
                .filter(|e| e.is(NS_DML, "r"))
                .map_or_else(|| "<a:r>".into(), |e| opening(e.open(src)));
            return Ok(format!("{open}{pr}{t}</{}>", qname(&open)));
        };
        let (open, para) = match oe.filter(|e| e.is(NS_DML, "fld")) {
            // Keep the field ID and any field paragraph properties.
            Some(e) => (
                patch_attr(&opening(e.open(src)), "type", Some(&kind))?,
                e.a("pPr").map_or("", |n| &src[n.range()]),
            ),
            None => {
                let id = next_guid(&format!("{kind}-{:?}", r.xml_span), &mut self.fields);
                (
                    format!(r#"<a:fld id="{id}" type="{}">"#, xml_escape_attr(&kind)),
                    "",
                )
            }
        };
        Ok(format!("{open}{pr}{para}{t}</{}>", qname(&open)))
    }

    /// The math run of the source mc:AlternateContent at `span`.
    fn math_at(&self, span: XmlSpan) -> Result<Option<TextRun>> {
        let Some(cx) = self.cx else { return Ok(None) };
        let all = scan(self.src, None)?;
        let ac = crate::slide_ops::nodes(&all).find(|n| n.span == span && is_run(n));
        ac.map(|n| parse_run(n, &cx)).transpose()
    }

    fn paragraph(&mut self, p: &TextParagraph, old: Option<&Element>) -> Result<String> {
        let src = self.src;
        let parsed = old
            .zip(self.cx)
            .map(|(o, cx)| parse_paragraph(o, &cx))
            .transpose()?;
        if let Some((o, _)) = old.zip(parsed.as_ref()).filter(|(_, q)| *q == p) {
            return Ok(src[o.range()].into());
        }
        let olds: Vec<(&Element, &TextRun)> = old
            .zip(parsed.as_ref())
            .map(|(o, q)| runs(o).zip(&q.runs).collect())
            .unwrap_or_default();
        // An mc:AlternateContent is copied whole only while all its runs are unchanged.
        let mut intact = BTreeMap::new();
        for (e, q) in &olds {
            if let Some(w) = &e.alt_wrapper {
                *intact.entry(w.span.start).or_insert(true) &= p.runs.contains(q);
            }
        }
        let open = old.map_or_else(|| "<a:p>".into(), |o| opening(o.open(src)));
        let mut xml = open.clone() + &self.ppr(p, old.and_then(|o| o.a("pPr")))?;
        let mut copied = BTreeSet::new();
        for r in &p.runs {
            // Math read with every branch kept spans its whole mc:AlternateContent.
            let whole = r.xml_span.and_then(|s| {
                olds.iter()
                    .find_map(|(e, _)| e.alt_wrapper.as_ref().filter(|w| w.span == s))
            });
            if let Some(w) = whole {
                copied.insert(w.span.start);
                if self
                    .math_at(w.span)?
                    .is_some_and(|q| q.equation == r.equation)
                {
                    xml += &src[w.span.start..w.span.end];
                } else {
                    xml += &self.run(r, None)?;
                }
                continue;
            }
            let hit = r
                .xml_span
                .and_then(|s| olds.iter().find(|(e, _)| e.span == s))
                .copied();
            if let Some((e, q)) = hit {
                if let Some(w) = e.alt_wrapper.as_ref().filter(|w| intact[&w.span.start]) {
                    if copied.insert(w.span.start) {
                        xml += &src[w.span.start..w.span.end];
                    }
                    continue;
                }
                if q == r && e.alt_wrapper.is_none() {
                    xml += &src[e.range()];
                    continue;
                }
            }
            xml += &self.run(r, hit)?;
        }
        for c in old.map_or(&[][..], |o| &o.children) {
            let known = c.uri == NS_DML && matches!(c.name.as_str(), "pPr" | "endParaRPr");
            if !known && !is_run(c) {
                let range = c
                    .alt_wrapper
                    .as_ref()
                    .map_or(c.range(), |w| w.span.start..w.span.end);
                if copied.insert(range.start) {
                    xml += &src[range];
                }
            }
        }
        if let Some(end) = &p.end_para_rpr {
            let old_end = old.and_then(|o| o.a("endParaRPr"));
            xml += &rpr_xml(src, "a:endParaRPr", end, old_end, None, true)?;
        }
        Ok(xml + &format!("</{}>", qname(&open)))
    }
}

fn link_xml(id: Option<&str>, action: Option<&str>) -> Result<String> {
    validated(format!(
        "<a:hlinkClick{}{}/>",
        attr("r:id", id),
        attr("action", action)
    ))
}

/// External links need a source part and are bound by set_shape_text.
pub fn render_text_body_xml(
    tag: &str,
    body: &TextBody,
    existing_lst_style: Option<&str>,
) -> Result<String> {
    render_body(tag, body, existing_lst_style, None, |b| match b {
        Bind::Link(HyperlinkAction::SlideJump { rel_id, .. }) => Ok(rel_id.clone()),
        Bind::Link(_) => Err(PptxError::InvalidPptx(
            "external link needs a relationship".into(),
        )),
        Bind::Image(_) => Err(PptxError::InvalidPptx(
            "bullet image needs a relationship".into(),
        )),
    })
}

/// The text body being replaced, with what its runs need to parse.
struct Old<'a> {
    xml: &'a str,
    tx: &'a Element,
    cx: Ctx<'a>,
}

fn render_body(
    tag: &str,
    body: &TextBody,
    list: Option<&str>,
    old: Option<Old<'_>>,
    bind: impl FnMut(Bind<'_>) -> Result<String>,
) -> Result<String> {
    if tag.split(':').count() > 2
        || !tag.split(':').all(|part| {
            let mut chars = part.chars();
            chars.next().is_some_and(|c| c.is_alphabetic() || c == '_')
                && chars.all(|c| c.is_alphanumeric() || matches!(c, '_' | '-' | '.'))
        })
    {
        return Err(PptxError::InvalidPptx(format!(
            "invalid text body tag {tag}"
        )));
    }
    let tx = old.as_ref().map(|o| o.tx);
    let mut w = Writer {
        src: old.as_ref().map_or("", |o| o.xml),
        cx: old.as_ref().map(|o| o.cx),
        bind,
        fields: BTreeSet::new(),
    };
    let old_pr = tx.and_then(|t| t.a("bodyPr"));
    let pr = match old_pr {
        // A body built from scratch keeps the shape's text box settings.
        Some(n) if body.props == TextBodyProps::default() && body.xml_span.is_none() => {
            w.src[n.range()].to_owned()
        }
        _ => body_pr(w.src, &body.props, old_pr)?,
    };
    let mut xml = format!("<{tag}>{pr}{}", list.unwrap_or("<a:lstStyle/>"));
    let olds: Vec<&Element> = tx.map_or(vec![], |t| {
        t.children.iter().filter(|p| p.is(NS_DML, "p")).collect()
    });
    for p in &body.paragraphs {
        let old_p = p
            .xml_span
            .and_then(|s| olds.iter().copied().find(|o| o.span == s));
        xml += &w.paragraph(p, old_p)?;
    }
    if body.paragraphs.is_empty() {
        xml += "<a:p/>";
    }
    validated(xml + &format!("</{tag}>"))
}

fn render_with_rels(
    w: &mut WorkingParts<'_>,
    part: &str,
    tag: &str,
    body: &TextBody,
    list: Option<&str>,
    old: Option<Old<'_>>,
    slide_ids: &BTreeMap<String, u32>,
) -> Result<String> {
    render_body(tag, body, list, old, |b| match b {
        Bind::Link(HyperlinkAction::External(url)) => w.ensure_rel(part, REL_HYPERLINK, url, true),
        Bind::Link(HyperlinkAction::SlideJump {
            target_slide_id, ..
        }) => {
            let (target, _) = slide_ids
                .iter()
                .find(|(_, id)| *id == target_slide_id)
                .ok_or_else(|| PptxError::NotFound(format!("slide {target_slide_id}")))?;
            w.ensure_rel(part, REL_SLIDE, &relative_path(part, target), false)
        }
        Bind::Link(HyperlinkAction::Builtin(_)) => unreachable!(),
        Bind::Image(path) => w.ensure_rel(part, REL_IMAGE, &relative_path(part, path), false),
    })
}

pub fn render_text_body_with_rels(
    w: &mut WorkingParts<'_>,
    part: &str,
    tag: &str,
    body: &TextBody,
    existing_lst_style: Option<&str>,
    slide_ids: &BTreeMap<String, u32>,
) -> Result<String> {
    render_with_rels(w, part, tag, body, existing_lst_style, None, slide_ids)
}

/// Write `body` over the text body `old` in `xml`, keeping what it does not change.
pub(crate) fn edited_body(
    w: &mut WorkingParts<'_>,
    part: &str,
    tag: &str,
    body: &TextBody,
    old: Option<&Element>,
    xml: &str,
    ids: &BTreeMap<String, u32>,
) -> Result<String> {
    let list = old.and_then(|tx| tx.a("lstStyle")).map(|n| &xml[n.range()]);
    let rels = w.read_rels(part)?;
    let old = old.map(|tx| Old {
        xml,
        tx,
        cx: Ctx {
            part,
            rels: &rels,
            ids,
        },
    });
    render_with_rels(w, part, tag, body, list, old, ids)
}

pub(crate) fn stage_text_edit(
    w: &mut WorkingParts<'_>,
    part: &str,
    before: &str,
    after: String,
) -> Result<()> {
    for r in crate::shapes::removed_rels(w, part, before, &after)? {
        if matches!(r.rel_type.as_str(), REL_HYPERLINK | REL_SLIDE) {
            w.remove_rel(part, &r.id)?;
        }
    }
    w.stage(part, after);
    Ok(())
}

pub fn set_shape_text(
    w: &mut WorkingParts<'_>,
    slide_part: &str,
    shape_id: u32,
    body: &TextBody,
) -> Result<()> {
    let xml = w.read_utf8(slide_part)?;
    let root = parse(&xml)?;
    let shape = find_shape(&root, shape_id)?;
    if !shape.is(NS_PML, "sp") {
        return Err(PptxError::InvalidPptx(format!(
            "shape {shape_id} cannot contain text"
        )));
    }
    let change = text_change(w, slide_part, &xml, shape, body, &w.slide_ids()?)?;
    stage_text_edit(w, slide_part, &xml, splice(&xml, vec![change])?)
}

pub(crate) fn text_change(
    w: &mut WorkingParts<'_>,
    part: &str,
    xml: &str,
    shape: &Element,
    body: &TextBody,
    ids: &BTreeMap<String, u32>,
) -> Result<(std::ops::Range<usize>, String)> {
    let old = shape.p("txBody");
    let new = edited_body(w, part, "p:txBody", body, old, xml, ids)?;
    if let Some(tx) = old.filter(|t| !t.open(xml).ends_with("/>")) {
        // List styles may use prefixes declared on txBody itself.
        let mut open = tx.open(xml).to_owned();
        for (p, uri) in [("a", NS_DML), ("r", NS_REL)] {
            if tx.namespaces.get(p).is_none_or(|v| v != uri) && new.contains(&format!("{p}:")) {
                open = patch_attr(&open, &format!("xmlns:{p}"), Some(uri))?;
            }
        }
        let content = &new["<p:txBody>".len()..new.len() - "</p:txBody>".len()];
        return Ok((tx.span.start..tx.close, open + content));
    }
    let at = shape.p("extLst").map_or(shape.close, |n| n.span.start);
    Ok(put_child(xml, shape, old, at, new))
}

pub(crate) fn patch_rel_attr(
    xml: &str,
    n: &Element,
    local: &str,
    value: Option<&str>,
) -> Result<String> {
    let mut open = n.open(xml).to_owned();
    if let Some(key) = n.attrs.keys().find(|k| {
        k.split_once(':').is_some_and(|(p, name)| {
            name == local && n.namespaces.get(p).is_some_and(|v| v == NS_REL)
        })
    }) {
        return patch_attr(&open, key, value);
    }
    if value.is_some() && n.namespaces.get("r").is_none_or(|v| v != NS_REL) {
        open = patch_attr(&open, "xmlns:r", Some(NS_REL))?;
    }
    patch_attr(&open, &format!("r:{local}"), value)
}

pub(crate) fn relative_path(source: &str, target: &str) -> String {
    let mut from: Vec<_> = source.trim_start_matches('/').split('/').collect();
    from.pop();
    let to: Vec<_> = target.trim_start_matches('/').split('/').collect();
    let n = from.iter().zip(&to).take_while(|(l, r)| l == r).count();
    "../".repeat(from.len() - n) + &to[n..].join("/")
}

pub(crate) fn remove_unused_rel(
    w: &mut WorkingParts<'_>,
    part: &str,
    xml: &str,
    id: &str,
) -> Result<()> {
    fn used(n: &Element, id: &str) -> bool {
        n.attrs.iter().any(|(k, v)| {
            v == id
                && k.split_once(':')
                    .is_some_and(|(p, _)| n.namespaces.get(p).is_some_and(|s| s == NS_REL))
        }) || n.children.iter().any(|c| used(c, id))
    }
    if !id.is_empty() && !used(&scan(xml, None)?, id) {
        w.remove_rel(part, id)?;
    }
    Ok(())
}

pub fn set_run_hyperlink<F>(
    w: &mut WorkingParts<'_>,
    slide_part: &str,
    shape_id: u32,
    paragraph: usize,
    run: usize,
    action: Option<&HyperlinkAction>,
    slide_path_for_id: F,
) -> Result<()>
where
    F: Fn(u32) -> Result<String>,
{
    let xml = w.read_utf8(slide_part)?;
    let root = parse(&xml)?;
    let r = find_shape(&root, shape_id)?
        .p("txBody")
        .and_then(|t| {
            t.children
                .iter()
                .filter(|p| p.is(NS_DML, "p"))
                .nth(paragraph)
        })
        .and_then(|p| runs(p).nth(run))
        .ok_or_else(|| {
            PptxError::NotFound(format!(
                "shape {shape_id}, paragraph {paragraph}, run {run}"
            ))
        })?;
    if r.uri != NS_DML {
        return Err(PptxError::InvalidPptx(
            "an equation run cannot carry a link".into(),
        ));
    }
    let pr = r.a("rPr");
    let old = pr.and_then(|p| p.a("hlinkClick"));
    let (rid, uri) = match action {
        None if old.is_none() => return Ok(()),
        None => (None, None),
        Some(HyperlinkAction::External(url)) => (
            Some(w.ensure_rel(slide_part, REL_HYPERLINK, url, true)?),
            None,
        ),
        Some(HyperlinkAction::SlideJump {
            target_slide_id, ..
        }) => {
            let target = relative_path(slide_part, &slide_path_for_id(*target_slide_id)?);
            (
                Some(w.ensure_rel(slide_part, REL_SLIDE, &target, false)?),
                Some(JUMP),
            )
        }
        Some(HyperlinkAction::Builtin(a)) => (None, Some(a.as_str())),
    };
    let edit = if let Some(h) = old {
        if action.is_some() {
            let open = patch_rel_attr(&xml, h, "id", rid.as_deref())?;
            (h.span.start..h.body, patch_attr(&open, "action", uri)?)
        } else {
            (h.range(), String::new())
        }
    } else if let Some(pr) = pr {
        let new = link_xml(rid.as_deref(), uri)?;
        let at = pr
            .children
            .iter()
            .find(|n| {
                n.uri == NS_DML && matches!(n.name.as_str(), "hlinkMouseOver" | "rtl" | "extLst")
            })
            .map_or(pr.close, |n| n.span.start);
        put_child(&xml, pr, old, at, new)
    } else {
        let new = link_xml(rid.as_deref(), uri)?;
        put_child(&xml, r, None, r.body, format!("<a:rPr>{new}</a:rPr>"))
    };
    let updated = splice(&xml, vec![edit])?;
    if let Some(id) = old.and_then(|h| h.attr_ns(NS_REL, "id")) {
        remove_unused_rel(w, slide_part, &updated, id)?;
    }
    w.stage(slide_part, updated);
    Ok(())
}
