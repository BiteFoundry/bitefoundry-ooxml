//! DrawingML text and appearance shared by shapes, notes and table cells.
use crate::{
    shapes::{find_shape, put_child},
    theme::parse_color,
    types::*,
    xml_util::*,
    WorkingParts,
};
use bitefoundry_opc::{resolve_rel_target, Relationship};
use std::collections::BTreeMap;

fn pct(n: &Element, key: &str) -> Option<i32> {
    match n.attr(key)?.strip_suffix('%') {
        Some(v) => Some((v.parse::<f64>().ok()? * 1000.).round() as i32),
        None => n.num(key),
    }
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
    n.children.iter().find_map(parse_color)
}

pub fn parse_fill(parent: &Element) -> FillSpec {
    for n in parent.children.iter().filter(|n| n.uri == NS_DML) {
        return match n.name.as_str() {
            "noFill" => FillSpec::None,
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
                    .and_then(|b| b.attr_ns(NS_REL, "embed"))
                    .unwrap_or_default()
                    .into(),
                crop: crop(n),
            },
            "pattFill" => FillSpec::Pattern {
                preset: n.attr("prst").unwrap_or_default().into(),
                fg: n.a("fgClr").and_then(color),
                bg: n.a("bgClr").and_then(color),
            },
            _ => continue,
        };
    }
    FillSpec::Inherit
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
        fill: parse_fill(ln),
        dash: ln.a("prstDash").and_then(|n| n.attr("val")).map(Into::into),
        cap: ln.attr("cap").map(Into::into),
        head: end("headEnd"),
        tail: end("tailEnd"),
        ..Default::default()
    }
}

pub fn render_line_xml(line: &LineSpec) -> Result<String> {
    let mut xml = format!(
        "<a:ln{}{}>{}",
        number("w", line.width_emu),
        attr("cap", line.cap.as_deref()),
        render_fill_xml(&line.fill)?
    );
    if let Some(dash) = &line.dash {
        xml += &format!(r#"<a:prstDash val="{}"/>"#, xml_escape_attr(dash));
    }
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

pub fn parse_shadow(sp_pr: &Element) -> Option<ShadowSpec> {
    let n = sp_pr.a("effectLst")?.a("outerShdw")?;
    Some(ShadowSpec {
        color: color(n)?,
        blur_emu: n.num("blurRad").unwrap_or_default(),
        distance_emu: n.num("dist").unwrap_or_default(),
        direction_60k: n.num("dir").unwrap_or_default(),
    })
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
        anchor: match n.attr("anchor") {
            Some("t") => Some(TextAnchor::Top),
            Some("ctr") => Some(TextAnchor::Center),
            Some("b") => Some(TextAnchor::Bottom),
            Some("just") => Some(TextAnchor::Justified),
            Some("dist") => Some(TextAnchor::Distributed),
            _ => None,
        },
        wrap: n.attr("wrap").map(|v| v != "none"),
        vertical: n.attr("vert").map(Into::into),
        autofit,
        ..Default::default()
    }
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

fn runs(p: &Element) -> impl Iterator<Item = &Element> {
    p.children
        .iter()
        .filter(|n| n.uri == NS_DML && matches!(n.name.as_str(), "r" | "br" | "fld"))
}

pub fn parse_text_body(
    tx_body: &Element,
    slide_part: &str,
    rels: &[Relationship],
    slide_ids: &BTreeMap<String, u32>,
) -> Result<TextBody> {
    // Resolve against empty defaults to keep the local run and paragraph layers separate.
    let defaults = TextStyleCascade::default();
    let empty = Element::default();
    let mut body = TextBody {
        props: tx_body.a("bodyPr").map(props).unwrap_or_default(),
        xml_span: Some(tx_body.span),
        ..Default::default()
    };
    for p in tx_body.children.iter().filter(|p| p.is(NS_DML, "p")) {
        let mut para = TextParagraph {
            style: defaults.resolve(p, None),
            xml_span: Some(p.span),
            ..Default::default()
        };
        if let Some(pr) = p.a("pPr") {
            para.level = pr.num::<u32>("lvl").unwrap_or(0).min(8) as u8;
            para.style.fill = pr
                .a("defRPr")
                .map(parse_fill)
                .filter(|f| *f != FillSpec::Inherit);
            for (key, dst) in [
                ("lnSpc", &mut para.style.line_spacing),
                ("spcBef", &mut para.style.space_before),
                ("spcAft", &mut para.style.space_after),
            ] {
                if let Some(val) = pr
                    .a(key)
                    .and_then(|n| n.a("spcPct"))
                    .and_then(|n| pct(n, "val"))
                {
                    *dst = Some(TextSpacing::Percent(val));
                }
            }
        }
        for r in runs(p) {
            let mut style = defaults.resolve(&empty, Some(r));
            let pr = r.a("rPr");
            style.fill = pr.map(parse_fill).filter(|f| *f != FillSpec::Inherit);
            let line_break = r.name == "br";
            para.runs.push(TextRun {
                text: if line_break {
                    "\n".into()
                } else {
                    r.a("t").map(|t| t.text.clone()).unwrap_or_default()
                },
                style,
                line_break,
                field_type: r.attr("type").map(Into::into),
                field: None,
                equation: None,
                hyperlink: pr
                    .and_then(|pr| pr.a("hlinkClick"))
                    .map(|h| hyperlink(h, slide_part, rels, slide_ids))
                    .transpose()?
                    .flatten(),
                xml_span: Some(r.span),
            });
        }
        body.paragraphs.push(para);
    }
    Ok(body)
}

fn body_props(p: &TextBodyProps) -> String {
    let mut xml = String::from("<a:bodyPr");
    for (k, v) in [
        ("lIns", p.left_inset),
        ("rIns", p.right_inset),
        ("tIns", p.top_inset),
        ("bIns", p.bottom_inset),
    ] {
        xml += &number(k, v);
    }
    xml += &attr(
        "anchor",
        p.anchor.as_ref().map(|a| match a {
            TextAnchor::Top => "t",
            TextAnchor::Center => "ctr",
            TextAnchor::Bottom => "b",
            TextAnchor::Justified => "just",
            TextAnchor::Distributed => "dist",
        }),
    );
    xml += &attr("wrap", p.wrap.map(|v| if v { "square" } else { "none" }));
    xml += &attr("vert", p.vertical.as_deref());
    match &p.autofit {
        None => xml + "/>",
        Some(AutofitMode::None) => xml + "><a:noAutofit/></a:bodyPr>",
        Some(AutofitMode::Shape) => xml + "><a:spAutoFit/></a:bodyPr>",
        Some(AutofitMode::Normal {
            font_scale_pct,
            ln_spc_reduction_pct,
        }) => {
            xml + &format!(
                r#"><a:normAutofit fontScale="{font_scale_pct}" lnSpcReduction="{ln_spc_reduction_pct}"/></a:bodyPr>"#
            )
        }
    }
}

fn run_props(tag: &str, s: &TextStyle, link: &str) -> Result<String> {
    let mut attrs = number("sz", s.size_100pt)
        + &number("b", s.bold.map(u8::from))
        + &number("i", s.italic.map(u8::from));
    for (k, v) in [
        ("lang", &s.lang),
        ("u", &s.underline),
        ("strike", &s.strike),
    ] {
        attrs += &attr(k, v.as_deref());
    }
    let mut children = s
        .fill
        .as_ref()
        .map(render_fill_xml)
        .transpose()?
        .unwrap_or_default();
    for (key, v) in [("latin", &s.latin), ("ea", &s.ea), ("cs", &s.cs)] {
        if let Some(v) = v {
            children += &format!(r#"<a:{key} typeface="{}"/>"#, xml_escape_attr(v));
        }
    }
    if attrs.is_empty() && children.is_empty() && link.is_empty() {
        return Ok(String::new());
    }
    Ok(format!("<a:{tag}{attrs}>{children}{link}</a:{tag}>"))
}
fn paragraph_props(p: &TextParagraph) -> Result<String> {
    let s = &p.style;
    let align = s.align.as_ref().map(|a| match a {
        TextAlign::Left => "l",
        TextAlign::Right => "r",
        TextAlign::Center => "ctr",
        TextAlign::Justified => "just",
        TextAlign::Distributed => "dist",
    });
    let mut xml = format!(
        r#"<a:pPr lvl="{}"{}{}{}>"#,
        p.level.min(8),
        attr("algn", align),
        number("marL", s.margin_left),
        number("indent", s.indent)
    );
    for (key, spacing) in [
        ("lnSpc", &s.line_spacing),
        ("spcBef", &s.space_before),
        ("spcAft", &s.space_after),
    ] {
        if let Some(spacing) = spacing {
            let (kind, v) = match spacing {
                TextSpacing::Points(v) => ("spcPts", v),
                TextSpacing::Percent(v) => ("spcPct", v),
            };
            xml += &format!(r#"<a:{key}><a:{kind} val="{v}"/></a:{key}>"#);
        }
    }
    if let Some(face) = &s.bullet_font {
        xml += &format!(r#"<a:buFont typeface="{}"/>"#, xml_escape_attr(face));
    }
    if let Some(b) = &s.bullet {
        xml += &match b {
            BulletSpec::None => "<a:buNone/>".into(),
            BulletSpec::Char(c) => format!(r#"<a:buChar char="{}"/>"#, xml_escape_attr(c)),
            BulletSpec::AutoNum { scheme, start_at } => format!(
                r#"<a:buAutoNum type="{}" startAt="{start_at}"/>"#,
                xml_escape_attr(scheme)
            ),
        };
    }
    Ok(xml + &run_props("defRPr", s, "")? + "</a:pPr>")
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
    render_body(tag, body, existing_lst_style, |action| {
        if let HyperlinkAction::SlideJump { rel_id, .. } = action {
            return Ok(rel_id.clone());
        }
        Err(PptxError::InvalidPptx(
            "external link needs a relationship".into(),
        ))
    })
}

fn render_body(
    tag: &str,
    body: &TextBody,
    list: Option<&str>,
    mut bind: impl FnMut(&HyperlinkAction) -> Result<String>,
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
    let mut xml = format!(
        "<{tag}>{}{}",
        body_props(&body.props),
        list.unwrap_or("<a:lstStyle/>")
    );
    let mut fields = Default::default();
    for p in &body.paragraphs {
        xml += "<a:p>";
        xml += &paragraph_props(p)?;
        for r in &p.runs {
            let link = match &r.hyperlink {
                None => String::new(),
                Some(HyperlinkAction::Builtin(a)) => link_xml(None, Some(a))?,
                Some(action) => link_xml(
                    Some(&bind(action)?),
                    matches!(action, HyperlinkAction::SlideJump { .. }).then_some(JUMP),
                )?,
            };
            let pr = run_props("rPr", &r.style, &link)?;
            if r.line_break {
                if pr.is_empty() {
                    xml += "<a:br/>";
                } else {
                    xml += &format!("<a:br>{pr}</a:br>");
                }
                continue;
            }
            let space = if r.text.trim() != r.text || r.text.contains("  ") {
                r#" xml:space="preserve""#
            } else {
                ""
            };
            let t = format!("<a:t{space}>{}</a:t>", xml_escape_text(&r.text));
            if let Some(kind) = &r.field_type {
                let id = next_guid(&format!("{kind}-{:?}", r.xml_span), &mut fields);
                xml += &format!(
                    r#"<a:fld id="{id}" type="{}">{pr}{t}</a:fld>"#,
                    xml_escape_attr(kind)
                );
            } else {
                xml += &format!("<a:r>{pr}{t}</a:r>");
            }
        }
        xml += "</a:p>";
    }
    if body.paragraphs.is_empty() {
        xml += "<a:p/>";
    }
    validated(xml + &format!("</{tag}>"))
}

pub fn render_text_body_with_rels(
    w: &mut WorkingParts<'_>,
    part: &str,
    tag: &str,
    body: &TextBody,
    existing_lst_style: Option<&str>,
    slide_ids: &BTreeMap<String, u32>,
) -> Result<String> {
    render_body(tag, body, existing_lst_style, |action| match action {
        HyperlinkAction::External(url) => w.ensure_rel(part, REL_HYPERLINK, url, true),
        HyperlinkAction::SlideJump {
            target_slide_id, ..
        } => {
            let (target, _) = slide_ids
                .iter()
                .find(|(_, id)| *id == target_slide_id)
                .ok_or_else(|| PptxError::NotFound(format!("slide {target_slide_id}")))?;
            w.ensure_rel(part, REL_SLIDE, &relative_path(part, target), false)
        }
        HyperlinkAction::Builtin(_) => unreachable!(),
    })
}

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
    let mut new = render_text_body_with_rels(w, part, tag, body, list, ids)?;
    if let Some(pr) = old.and_then(|tx| tx.a("bodyPr")) {
        // Keep unmodeled options (rotation, columns, extensions) on text-only edits.
        if body.props == props(pr)
            || body.props == TextBodyProps::default() && body.xml_span.is_none()
        {
            let start = tag.len() + 2;
            new.replace_range(
                start..start + body_props(&body.props).len(),
                &xml[pr.range()],
            );
        }
    }
    Ok(new)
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
