//! Stage 1B O5-ThemeInherit: theme colors, style matrix, overrides and variants;
//! placeholder inheritance and visibility; slide size, header/footer and
//! master/layout edits.
use bitefoundry_pptx::{
    inherit::*, shapes::add_picture, text::render_color_xml, theme::*, xml_util::*, *,
};
use std::collections::BTreeMap;

const MAIN: &str = "ppt/presentation.xml";
const SLIDE: &str = "ppt/slides/slide1.xml";
const MASTER: &str = "ppt/slideMasters/slideMaster1.xml";
const TITLE_LAYOUT: &str = "ppt/slideLayouts/slideLayout1.xml";
const CONTENT_LAYOUT: &str = "ppt/slideLayouts/slideLayout2.xml";

fn saved(deck: &PptxDeck, w: WorkingParts<'_>) -> PptxDeck {
    let patch = w.into_patch_and_replay(false).unwrap().0;
    PptxDeck::from_bytes(
        deck.save_patched_to_bytes(&patch).unwrap(),
        OpcConfig::default(),
    )
    .unwrap()
}
fn edited(deck: &PptxDeck, edits: &[PptxEdit]) -> Result<PptxDeck> {
    let (patch, _) = deck.apply_edits(edits, &EditOptions::default())?;
    PptxDeck::from_bytes(deck.save_patched_to_bytes(&patch)?, OpcConfig::default())
}
fn restage(deck: &PptxDeck, part: &str, f: impl FnOnce(String) -> String) -> PptxDeck {
    let mut w = WorkingParts::new(deck.package());
    let xml = w.read_utf8(part).unwrap();
    w.stage(part, f(xml));
    saved(deck, w)
}
fn xml(deck: &PptxDeck, part: &str) -> String {
    deck.package().read_part_xml_utf8(part).unwrap()
}
fn color(xml: &str) -> ColorSpec {
    let n = parse(&format!(
        r#"<a:solidFill xmlns:a="{NS_DML}">{xml}</a:solidFill>"#
    ))
    .unwrap();
    parse_color(&n.children[0]).unwrap()
}
fn rgba(t: &Theme, xml: &str) -> [u8; 4] {
    let c = t.resolve(&color(xml), &ColorMap::new(), None).unwrap();
    [c.r, c.g, c.b, c.a]
}
fn rgb(r: u8, g: u8, b: u8) -> RgbaColor {
    RgbaColor { r, g, b, a: 255 }
}
fn theme() -> Theme {
    Theme::parse(&format!(
        r#"<a:theme xmlns:a="{NS_DML}" name="T"><a:themeElements>
<a:clrScheme name="T"><a:dk1><a:sysClr val="windowText"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
 <a:accent1><a:srgbClr val="FF0000"/></a:accent1><a:accent2><a:srgbClr val="00FF00"/></a:accent2></a:clrScheme>
<a:fontScheme name="T"><a:majorFont><a:latin typeface="Major"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hang" typeface="Gulim"/></a:majorFont>
 <a:minorFont><a:latin typeface="Minor"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="T"><a:fillStyleLst><a:solidFill><a:srgbClr val="111111"/></a:solidFill>
 <a:solidFill><a:schemeClr val="phClr"><a:lumMod val="50000"/></a:schemeClr></a:solidFill>
 <a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="50000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
 <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"><a:alpha val="50000"/></a:schemeClr></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000">
 <a:schemeClr val="phClr"><a:alpha val="40000"/></a:schemeClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:srgbClr val="222222"/></a:solidFill></a:bgFillStyleLst>
</a:fmtScheme></a:themeElements></a:theme>"#
    ))
    .unwrap()
}

#[test]
fn scheme_color_transforms_stay_deferred_until_resolved() -> Result<()> {
    use ColorTransform::*;
    assert_eq!(
        color(
            r#"<a:schemeClr val="accent1"><a:hueMod val="50%"/><a:hueOff val="60000"/><a:alphaMod val="50000"/><a:alphaOff val="-10%"/><a:comp/><a:inv/><a:gray/><a:gamma/><a:invGamma/></a:schemeClr>"#
        ),
        ColorSpec::Scheme(
            "accent1".into(),
            vec![
                HueMod(50000),
                HueOff(60000),
                AlphaMod(50000),
                AlphaOff(-10000),
                Comp,
                Inv,
                Gray,
                Gamma,
                InvGamma
            ]
        )
    );
    // srgbClr keeps its value and transforms, so a rewrite is lossless.
    let srgb = color(
        r#"<a:srgbClr val="FF0000"><a:hueOff val="7200000"/><a:redMod val="1"/></a:srgbClr>"#,
    );
    assert_eq!(
        srgb,
        ColorSpec::Srgb([255, 0, 0], vec![HueOff(7200000), RedMod(1)])
    );
    assert_eq!(color(&render_color_xml(&srgb)?), srgb);

    let t = theme();
    for (xml, want) in [
        (
            r#"<a:schemeClr val="accent1"><a:hueOff val="7200000"/></a:schemeClr>"#,
            [0, 255, 0, 255],
        ),
        (
            r#"<a:schemeClr val="accent1"><a:hue val="14400000"/></a:schemeClr>"#,
            [0, 0, 255, 255],
        ),
        (
            r#"<a:schemeClr val="accent2"><a:hueMod val="200%"/></a:schemeClr>"#,
            [0, 0, 255, 255],
        ),
        (
            r#"<a:schemeClr val="accent1"><a:alphaMod val="50%"/><a:alphaOff val="-25%"/></a:schemeClr>"#,
            [255, 0, 0, 64],
        ),
        (
            r#"<a:schemeClr val="accent1"><a:comp/></a:schemeClr>"#,
            [0, 255, 255, 255],
        ),
        (
            r#"<a:schemeClr val="lt1"><a:inv/></a:schemeClr>"#,
            [0, 0, 0, 255],
        ),
        (
            r#"<a:schemeClr val="accent1"><a:gray/></a:schemeClr>"#,
            [54, 54, 54, 255],
        ),
        (
            r#"<a:srgbClr val="808080"><a:gamma/></a:srgbClr>"#,
            [188, 188, 188, 255],
        ),
        (
            r#"<a:srgbClr val="808080"><a:invGamma/></a:srgbClr>"#,
            [55, 55, 55, 255],
        ),
        (
            r#"<a:schemeClr val="dk1"><a:red val="100%"/></a:schemeClr>"#,
            [255, 0, 0, 255],
        ),
        (
            r#"<a:schemeClr val="lt1"><a:greenMod val="0"/></a:schemeClr>"#,
            [255, 0, 255, 255],
        ),
        (
            r#"<a:schemeClr val="dk1"><a:blueOff val="100000"/></a:schemeClr>"#,
            [0, 0, 255, 255],
        ),
        // Hue survives a trip through gray, as in PowerPoint.
        (
            r#"<a:schemeClr val="accent2"><a:satMod val="0"/><a:satOff val="100%"/><a:hueOff val="-7200000"/></a:schemeClr>"#,
            [255, 0, 0, 255],
        ),
    ] {
        assert_eq!(rgba(&t, xml), want, "{xml}");
    }
    let ph = RgbaColor {
        r: 0,
        g: 0,
        b: 255,
        a: 200,
    };
    let spec = color(r#"<a:schemeClr val="phClr"><a:alphaMod val="50%"/></a:schemeClr>"#);
    assert_eq!(
        t.resolve(&spec, &ColorMap::new(), Some(ph)),
        Some(RgbaColor { a: 100, ..ph })
    );
    Ok(())
}

#[test]
fn every_system_color_has_a_fallback() {
    let t = theme();
    let names = "scrollBar background activeCaption inactiveCaption menu window windowFrame menuText
        windowText captionText activeBorder inactiveBorder appWorkspace highlight highlightText btnFace
        btnShadow grayText btnText inactiveCaptionText btnHighlight 3dDkShadow 3dLight infoText infoBk
        hotLight gradientActiveCaption gradientInactiveCaption menuHighlight menuBar";
    let names: Vec<_> = names.split_whitespace().collect();
    assert_eq!(names.len(), 30);
    for name in names {
        let spec = color(&format!(r#"<a:sysClr val="{name}"/>"#));
        assert!(t.resolve(&spec, &ColorMap::new(), None).is_some(), "{name}");
    }
    assert_eq!(
        rgba(&t, r#"<a:sysClr val="highlight"/>"#),
        [0x33, 0x99, 0xFF, 255]
    );
    assert_eq!(
        rgba(&t, r#"<a:sysClr val="infoBk"/>"#),
        [0xFF, 0xFF, 0xE1, 255]
    );
    assert_eq!(
        rgba(&t, r#"<a:sysClr val="window" lastClr="123456"/>"#),
        [0x12, 0x34, 0x56, 255]
    );
    assert_eq!(t.colors["dk1"], rgb(0, 0, 0));
    let unknown = color(r#"<a:sysClr val="nope"/>"#);
    assert_eq!(t.resolve(&unknown, &ColorMap::new(), None), None);
}

#[test]
fn style_matrix_resolves_fills_lines_effects_backgrounds_and_fonts() {
    use ColorSpec::*;
    use ColorTransform::*;
    let t = theme();
    let r = |idx, slot: Option<&str>| StyleMatrixRef {
        idx,
        color: slot.map(|s| Scheme(s.into(), vec![])),
    };
    let get = |kind, idx, slot| t.resolve_style_matrix(kind, &r(idx, slot));
    assert_eq!(
        get(StyleMatrix::Fill, 1, Some("accent1")),
        Some(ThemeStyle::Fill(FillSpec::Solid(Srgb([0x11; 3], vec![]))))
    );
    assert_eq!(
        get(StyleMatrix::Fill, 2, Some("accent2")),
        Some(ThemeStyle::Fill(FillSpec::Solid(Scheme(
            "accent2".into(),
            vec![LumMod(50000)]
        ))))
    );
    let Some(ThemeStyle::Fill(FillSpec::Gradient {
        stops, angle_60k, ..
    })) = get(StyleMatrix::Fill, 3, Some("accent1"))
    else {
        panic!("gradient")
    };
    assert_eq!(angle_60k, Some(5400000));
    assert_eq!(stops[0].1, Scheme("accent1".into(), vec![]));
    assert_eq!(stops[1].1, Scheme("accent1".into(), vec![Shade(50000)]));
    // From 1001 the index names bgFillStyleLst.
    assert_eq!(
        get(StyleMatrix::Fill, 1001, Some("accent2")),
        Some(ThemeStyle::Fill(FillSpec::Solid(Scheme(
            "accent2".into(),
            vec![]
        ))))
    );
    assert_eq!(
        t.solid_fill(1002, &ColorMap::new(), None),
        Some(rgb(0x22, 0x22, 0x22))
    );
    assert_eq!(
        t.solid_fill(1001, &ColorMap::new(), Some(rgb(1, 2, 3))),
        Some(rgb(1, 2, 3))
    );
    assert_eq!(
        t.solid_fill(2, &ColorMap::new(), Some(rgb(200, 0, 0))),
        Some(rgb(100, 0, 0))
    );
    let Some(ThemeStyle::Line(line)) = get(StyleMatrix::Line, 2, Some("accent2")) else {
        panic!("line")
    };
    assert_eq!(line.width_emu, Some(12700));
    assert_eq!(
        line.fill,
        FillSpec::Solid(Scheme("accent2".into(), vec![Alpha(50000)]))
    );
    // Without a reference color phClr stays for the caller.
    let Some(ThemeStyle::Line(line)) = get(StyleMatrix::Line, 1, None) else {
        panic!("line")
    };
    assert_eq!(line.fill, FillSpec::Solid(Scheme("phClr".into(), vec![])));
    let Some(ThemeStyle::Effect(effect)) = get(StyleMatrix::Effect, 2, Some("accent1")) else {
        panic!("effect")
    };
    let shadow = effect.outer_shadow.unwrap();
    assert_eq!((shadow.blur_emu, shadow.distance_emu), (40000, 20000));
    assert_eq!(shadow.color, Scheme("accent1".into(), vec![Alpha(40000)]));
    assert_eq!(
        get(StyleMatrix::Effect, 1, None),
        Some(ThemeStyle::Effect(EffectSpec::default()))
    );
    for (kind, idx) in [
        (StyleMatrix::Fill, 0),
        (StyleMatrix::Fill, 4),
        (StyleMatrix::Fill, 1000),
        (StyleMatrix::Fill, 1003),
        (StyleMatrix::Line, 3),
        (StyleMatrix::Effect, 0),
    ] {
        assert_eq!(get(kind, idx, None), None, "{kind:?} {idx}");
    }
    let font = |idx| FontStyleRef { idx, color: None };
    assert_eq!(
        t.resolve_font_ref(&font(FontCollection::Major), "lt", ""),
        Some("Major")
    );
    assert_eq!(
        t.resolve_font_ref(&font(FontCollection::Minor), "lt", "Hang"),
        Some("Minor")
    );
    assert_eq!(
        t.resolve_font_ref(&font(FontCollection::Major), "ea", "Hang"),
        Some("Gulim")
    );
    assert_eq!(
        t.resolve_font_ref(&font(FontCollection::None), "lt", ""),
        None
    );
}

#[test]
fn theme_override_replaces_the_master_schemes_for_its_slide() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let over = "ppt/theme/themeOverride1.xml";
    let font =
        |face| format!(r#"<a:latin typeface="{face}"/><a:ea typeface=""/><a:cs typeface=""/>"#);
    w.stage(
        over,
        format!(
            r#"<a:themeOverride xmlns:a="{NS_DML}"><a:clrScheme name="O"><a:dk1><a:srgbClr val="010101"/></a:dk1>
<a:lt1><a:srgbClr val="FEFEFE"/></a:lt1><a:accent1><a:srgbClr val="ABCDEF"/></a:accent1></a:clrScheme>
<a:fontScheme name="O"><a:majorFont>{}</a:majorFont><a:minorFont>{}</a:minorFont></a:fontScheme>
<a:fmtScheme name="O"><a:fillStyleLst><a:solidFill><a:srgbClr val="333333"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="1"/></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:srgbClr val="444444"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeOverride>"#,
            font("Georgia"),
            font("Verdana")
        ),
    );
    w.ensure_ct_override(
        over,
        "application/vnd.openxmlformats-officedocument.themeOverride+xml",
    )?;
    w.ensure_rel(
        SLIDE,
        REL_THEME_OVERRIDE,
        "../theme/themeOverride1.xml",
        false,
    )?;
    let d = saved(&deck, w);
    let s = d.resolve_slide_inheritance(256)?.slide;
    let t = &s.theme;
    assert_eq!(t.name, "Default");
    assert_eq!(t.colors["accent1"], rgb(0xAB, 0xCD, 0xEF));
    assert!(
        !t.colors.contains_key("accent2"),
        "a scheme replaces the whole scheme"
    );
    assert_eq!(t.font("+mj-lt", ""), Some("Georgia"));
    assert_eq!(t.font("+mn-ea", "Hang"), None);
    assert_eq!(
        t.solid_fill(1, &ColorMap::new(), None),
        Some(rgb(0x33, 0x33, 0x33))
    );
    assert_eq!(t.line_styles.len(), 1);
    // The master's bgRef idx="1001" now names the override's background list.
    assert_eq!(
        s.background.unwrap().effective_color,
        Some(rgb(0x44, 0x44, 0x44))
    );
    let base = Theme::parse(&xml(&d, "ppt/theme/theme1.xml"))?;
    assert_eq!(base.colors["accent1"], rgb(0x44, 0x72, 0xC4));
    Ok(())
}

fn placeholder(id: u32, kind: &str, idx: &str, body_pr: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="p{id}"/><p:cNvSpPr/><p:nvPr><p:ph type="{kind}"{idx}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody>{body_pr}<a:lstStyle/><a:p/></p:txBody></p:sp>"#
    )
}
fn with_shapes(xml: String, shapes: &str) -> String {
    xml.replace("</p:spTree>", &format!("{shapes}</p:spTree>"))
}

#[test]
fn blank_title_slide_placeholders_inherit_body_shape_and_style() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let shapes = placeholder(2, "ctrTitle", "", r#"<a:bodyPr rot="60000"/>"#)
        + &placeholder(3, "subTitle", r#" idx="1""#, "<a:bodyPr/>");
    w.stage(SLIDE, with_shapes(w.read_utf8(SLIDE)?, &shapes));
    let layout = w
        .read_utf8(TITLE_LAYOUT)?
        .replacen(
            r#"<a:bodyPr anchor="ctr"/>"#,
            r#"<a:bodyPr lIns="1" numCol="2" anchor="ctr"><a:normAutofit fontScale="90%"/></a:bodyPr>"#,
            1,
        )
        .replacen(
            "</a:prstGeom></p:spPr>",
            r#"</a:prstGeom><a:solidFill><a:srgbClr val="123456"/></a:solidFill><a:ln w="9525"/></p:spPr><p:style><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="2"><a:schemeClr val="accent2"/></a:fillRef><a:effectRef idx="0"/><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>"#,
            1,
        )
        .replacen(
            "<a:p/>",
            r#"<a:p><a:r><a:rPr b="1"/><a:t>Title</a:t></a:r><a:endParaRPr sz="5000"/></a:p>"#,
            1,
        );
    w.stage(TITLE_LAYOUT, layout);
    let d = saved(&deck, w);
    let s = d.resolve_slide_inheritance(256)?.slide;
    assert_eq!(s.placeholder_props.len(), s.placeholders.len());
    let props = |id| {
        s.placeholder_props
            .iter()
            .find(|p| p.shape_id == id)
            .unwrap()
    };
    let title = props(2);
    assert_eq!(title.body.anchor, Some(TextAnchor::Center));
    assert_eq!(title.body.left_inset, Some(1));
    assert_eq!(title.body.num_col, Some(2));
    assert_eq!(title.body.rot_60k, Some(60000));
    assert_eq!(
        title.body.autofit,
        Some(AutofitMode::Normal {
            font_scale_pct: 90000,
            ln_spc_reduction_pct: 0
        })
    );
    assert_eq!(title.geom.as_deref(), Some("rect"));
    assert_eq!(
        title.fill,
        FillSpec::Solid(ColorSpec::Srgb([0x12, 0x34, 0x56], vec![]))
    );
    assert_eq!(title.line.as_ref().and_then(|l| l.width_emu), Some(9525));
    let style = title.style.as_ref().unwrap();
    assert_eq!(
        (style.ln_ref.idx, style.fill_ref.idx, style.effect_ref.idx),
        (1, 2, 0)
    );
    assert_eq!(style.font_ref.idx, FontCollection::Minor);
    assert_eq!(
        s.theme
            .resolve_style_matrix(StyleMatrix::Fill, &style.fill_ref),
        Some(ThemeStyle::Fill(FillSpec::Solid(ColorSpec::Scheme(
            "accent2".into(),
            vec![ColorTransform::Tint(60000)]
        ))))
    );
    assert_eq!(props(3).body.anchor, Some(TextAnchor::Top));
    assert_eq!(props(3).style, None);
    // The layout's sample run and end paragraph properties are level defaults.
    let level = &s
        .placeholders
        .iter()
        .find(|p| p.shape_id == 2)
        .unwrap()
        .styles
        .levels[0];
    assert_eq!((level.bold, level.size_100pt), (Some(true), Some(5000)));

    // A Title and Content slide takes the master's title anchor.
    let d = edited(
        &deck,
        &[PptxEdit::AddSlide {
            index: 1,
            layout_part: CONTENT_LAYOUT.into(),
        }],
    )?;
    let part = d.slides()[1].part_path.clone();
    let shapes = placeholder(2, "title", "", "<a:bodyPr/>")
        + &placeholder(3, "obj", r#" idx="1""#, "<a:bodyPr/>");
    let d = restage(&d, &part, |x| with_shapes(x, &shapes));
    let s = d.resolve_slide_inheritance(d.slides()[1].slide_id)?.slide;
    assert_eq!(s.placeholder_props[0].body.anchor, Some(TextAnchor::Center));
    assert_eq!(s.placeholder_props[1].body.anchor, None);
    Ok(())
}

#[test]
fn graphic_placeholder_kinds_take_the_body_style() -> Result<()> {
    let deck = PptxDeck::blank()?;
    for kind in ["pic", "tbl", "chart", "dgm", "media", "clipArt"] {
        let d = restage(&deck, CONTENT_LAYOUT, |x| {
            x.replace(r#"type="obj""#, &format!(r#"type="{kind}""#))
        });
        let p = d.layouts()[1]
            .placeholders
            .iter()
            .find(|p| p.placeholder.kind == kind)
            .unwrap();
        assert_eq!(
            p.master.as_ref().map(|m| m.kind.as_str()),
            Some("body"),
            "{kind}"
        );
        // bodyStyle's first level, not otherStyle's 1800.
        assert_eq!(p.styles.levels[0].size_100pt, Some(2400), "{kind}");
    }
    Ok(())
}

#[test]
fn show_master_sp_on_the_slide_hides_both_and_on_the_layout_only_the_master() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let xfrm = Transform2D {
        off_x: 1,
        off_y: 2,
        ext_cx: 3,
        ext_cy: 4,
        rot_60k: 0,
        flip_h: false,
        flip_v: false,
    };
    for owner in [MASTER, TITLE_LAYOUT] {
        add_picture(&mut w, owner, b"GIF89a\x04\0\x05\0", &xfrm, None)?;
    }
    let d = saved(&deck, w);
    let owners = |d: &PptxDeck| -> Vec<String> {
        let shapes = d.master_layout_shapes(256).unwrap();
        for s in &shapes {
            assert_eq!(s.shape.effective_xfrm, Some(xfrm));
        }
        shapes.into_iter().map(|s| s.owner_part).collect()
    };
    let off = |d: &PptxDeck, part: &str, root: &str| {
        restage(d, part, |x| {
            x.replacen(
                &format!("<p:{root} "),
                &format!(r#"<p:{root} showMasterSp="0" "#),
                1,
            )
        })
    };
    let visibility = |d: &PptxDeck| d.resolve_slide_inheritance(256).unwrap().slide.visibility;
    let shown = |master, layout| SlideVisibility {
        show_master_sp: master,
        show_layout_sp: layout,
    };
    assert_eq!(owners(&d), [MASTER, TITLE_LAYOUT]);
    assert_eq!(visibility(&d), shown(true, true));
    let layout_off = off(&d, TITLE_LAYOUT, "sldLayout");
    assert_eq!(owners(&layout_off), [TITLE_LAYOUT]);
    assert_eq!(visibility(&layout_off), shown(false, true));
    let slide_off = off(&d, SLIDE, "sld");
    assert!(owners(&slide_off).is_empty());
    assert_eq!(visibility(&slide_off), shown(false, false));
    let both = off(&layout_off, SLIDE, "sld");
    assert!(owners(&both).is_empty());
    Ok(())
}

#[test]
fn slide_size_defaults_to_4x3_and_edits_in_place() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let size = |cx_emu, cy_emu, kind: Option<&str>| SlideSize {
        cx_emu,
        cy_emu,
        kind: kind.map(Into::into),
    };
    let four_three = size(9_144_000, 6_858_000, Some("screen4x3"));
    let d = edited(&deck, &[PptxEdit::SetSlideSize(four_three.clone())])?;
    assert_eq!(d.summary().slide_size, four_three);
    assert!(xml(&d, MAIN).contains(r#"<p:sldSz cx="9144000" cy="6858000" type="screen4x3"/>"#));
    let d = edited(
        &d,
        &[PptxEdit::SetSlideSize(size(12_192_000, 6_858_000, None))],
    )?;
    assert!(xml(&d, MAIN).contains(r#"<p:sldSz cx="12192000" cy="6858000"/>"#));
    let tiny = deck.apply_edits(
        &[PptxEdit::SetSlideSize(size(100, 6_858_000, None))],
        &EditOptions::default(),
    );
    assert!(matches!(tiny, Err(PptxError::InvalidPptx(_))));

    let bare = restage(&deck, MAIN, |x| {
        x.replace(r#"<p:sldSz cx="12192000" cy="6858000"/>"#, "")
    });
    assert_eq!(bare.summary().slide_size, size(9_144_000, 6_858_000, None));
    let d = edited(
        &bare,
        &[PptxEdit::SetSlideSize(size(10_287_000, 6_429_375, None))],
    )?;
    let x = xml(&d, MAIN);
    assert!(x.find("<p:sldSz").unwrap() < x.find("<p:notesSz").unwrap());
    assert_eq!(d.summary().slide_size, size(10_287_000, 6_429_375, None));
    Ok(())
}

#[test]
fn header_footer_flags_placeholders_and_first_slide_number() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let none = HeaderFooterSpec {
        first_slide_num: Some(1),
        ..Default::default()
    };
    assert_eq!(deck.header_footer(None)?, none);
    assert_eq!(deck.header_footer(Some(256))?, none);
    let spec = HeaderFooterSpec {
        sld_num: true,
        ftr: true,
        ftr_text: Some("Confidential & internal".into()),
        first_slide_num: Some(0),
        ..Default::default()
    };
    let d = edited(
        &deck,
        &[PptxEdit::SetHeaderFooter {
            slide_id: None,
            spec: spec.clone(),
        }],
    )?;
    assert_eq!(d.header_footer(None)?, spec);
    assert_eq!(d.header_footer(Some(256))?, spec);
    assert!(xml(&d, MAIN).contains(r#"firstSlideNum="0""#));
    assert!(xml(&d, MASTER).contains(r#"<p:hf hdr="0" dt="0"/><p:txStyles>"#));
    let layout = xml(&d, TITLE_LAYOUT);
    assert!(layout.contains(r#"<p:hf hdr="0" dt="0"/></p:sldLayout>"#));
    assert!(layout.contains(r#"<p:ph type="ftr" idx="11"/>"#));
    assert!(layout.contains(r#"<p:ph type="sldNum" idx="12"/>"#));
    assert!(!layout.contains(r#"type="dt""#));
    let slide = xml(&d, SLIDE);
    assert!(slide.contains(r#"type="slidenum""#));
    assert!(slide.contains("Confidential &amp; internal"));
    // Slide footers sit where the master puts them, with its alignment.
    let s = d.resolve_slide_inheritance(256)?.slide;
    let ftr = s
        .placeholders
        .iter()
        .find(|p| p.placeholder.kind == "ftr")
        .unwrap();
    assert_eq!(ftr.layout.as_ref().and_then(|l| l.idx), Some(11));
    assert_eq!(
        ftr.effective_xfrm.map(|x| (x.off_x, x.off_y)),
        Some((4038600, 6356350))
    );
    assert_eq!(ftr.styles.levels[0].align, Some(TextAlign::Center));
    assert_eq!(ftr.styles.levels[0].size_100pt, Some(1200));

    // One slide drops its number; the deck defaults and first number stay.
    let one = HeaderFooterSpec {
        ftr: true,
        ..Default::default()
    };
    let d = edited(
        &d,
        &[PptxEdit::SetHeaderFooter {
            slide_id: Some(256),
            spec: one,
        }],
    )?;
    let slide = d.header_footer(Some(256))?;
    assert!(!slide.sld_num && slide.ftr);
    assert_eq!(slide.ftr_text.as_deref(), Some("Confidential & internal"));
    assert_eq!(d.header_footer(None)?, spec);
    let d = edited(
        &d,
        &[PptxEdit::SetHeaderFooter {
            slide_id: Some(256),
            spec: HeaderFooterSpec {
                first_slide_num: Some(1),
                ..Default::default()
            },
        }],
    )?;
    assert!(!xml(&d, MAIN).contains("firstSlideNum"));
    assert_eq!(d.header_footer(Some(256))?, none);

    let five = restage(&deck, MAIN, |x| {
        x.replacen(
            "<p:presentation ",
            r#"<p:presentation firstSlideNum="5" "#,
            1,
        )
    });
    assert_eq!(five.header_footer(None)?.first_slide_num, Some(5));

    // Notes pages keep their own flags on the notes master.
    let notes = "ppt/notesMasters/notesMaster1.xml";
    assert!(!deck.notes_header_footer()?.unwrap().sld_num);
    let d = restage(&deck, notes, |x| {
        x.replacen("<p:notesStyle>", r#"<p:hf ftr="0"/><p:notesStyle>"#, 1)
    });
    let spec = d.notes_header_footer()?.unwrap();
    assert!(spec.hdr && spec.dt && spec.sld_num && !spec.ftr);
    Ok(())
}

#[test]
fn update_master_layout_edits_name_background_and_shapes() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let w = WorkingParts::new(deck.package());
    let mut title =
        shapes::read_shapes(&w, TITLE_LAYOUT, &Inheritance::default(), &BTreeMap::new())?
            .into_iter()
            .find(|s| s.id == 2)
            .unwrap();
    title.name = "Cover title".into();
    let mut stripe = title.clone();
    stripe.id = 0;
    stripe.name = "Stripe".into();
    stripe.placeholder = None;
    stripe.kind = ShapeKind::Shape {
        geom: None,
        fill: FillSpec::Solid(ColorSpec::Scheme("accent1".into(), vec![])),
        line: None,
        effects: Default::default(),
        text: None,
    };
    let d = edited(
        &deck,
        &[PptxEdit::UpdateMasterLayout {
            part: TITLE_LAYOUT.into(),
            name: Some("Cover".into()),
            background: Some(FillSpec::Solid(ColorSpec::Srgb([1, 2, 3], vec![]))),
            shapes: vec![title, stripe],
        }],
    )?;
    assert_eq!(d.layouts()[0].name.as_deref(), Some("Cover"));
    let layout = xml(&d, TITLE_LAYOUT);
    assert!(layout.contains(r#"<p:cSld name="Cover">"#));
    assert!(layout.contains(r#"name="Cover title""#));
    let s = d.resolve_slide_inheritance(256)?.slide;
    let bg = s.background.unwrap();
    assert_eq!(
        (bg.part_path.as_str(), bg.effective_color),
        (TITLE_LAYOUT, Some(rgb(1, 2, 3)))
    );
    let decorations = d.master_layout_shapes(256)?;
    assert!(decorations
        .iter()
        .any(|m| m.owner_part == TITLE_LAYOUT && m.shape.name == "Stripe"));
    let d = edited(
        &d,
        &[PptxEdit::UpdateMasterLayout {
            part: MASTER.into(),
            name: Some("Brand".into()),
            background: None,
            shapes: vec![],
        }],
    )?;
    assert_eq!(d.masters()[0].name.as_deref(), Some("Brand"));
    let slide = deck.apply_edits(
        &[PptxEdit::UpdateMasterLayout {
            part: SLIDE.into(),
            name: Some("x".into()),
            background: None,
            shapes: vec![],
        }],
        &EditOptions::default(),
    );
    assert!(matches!(slide, Err(PptxError::InvalidPptx(_))));
    Ok(())
}

#[test]
fn theme_variant_patches_only_its_slots_and_faces() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let part = deck.masters()[0].theme_part.clone().unwrap();
    let before = xml(&deck, &part);
    let colors = BTreeMap::from([
        (
            "accent1".to_string(),
            ColorSpec::Srgb([0x11, 0x22, 0x33], vec![]),
        ),
        (
            "dk2".to_string(),
            ColorSpec::Srgb([0x40; 3], vec![ColorTransform::LumMod(50000)]),
        ),
    ]);
    let fonts = BTreeMap::from([
        ("+mj-lt".to_string(), "Georgia".to_string()),
        ("+mn-Hang".to_string(), "Batang".to_string()),
        ("+mn-Thai".to_string(), "Leelawadee UI".to_string()),
    ]);
    let d = edited(
        &deck,
        &[PptxEdit::SetThemeVariant {
            master_part: MASTER.into(),
            colors,
            fonts,
        }],
    )?;
    let t = d.resolve_slide_inheritance(256)?.slide.theme;
    assert_eq!(t.colors["accent1"], rgb(0x11, 0x22, 0x33));
    assert_eq!(t.colors["dk2"], rgb(0x20, 0x20, 0x20));
    assert_eq!(t.colors["accent2"], rgb(0xED, 0x7D, 0x31));
    assert_eq!(t.font("+mj-lt", ""), Some("Georgia"));
    assert_eq!(t.font("+mn-ea", "Hang"), Some("Batang"));
    assert_eq!(t.font("+mn-ea", "Thai"), Some("Leelawadee UI"));
    assert_eq!(t.font("+mj-ea", "Hang"), Some("Malgun Gothic"));
    let after = xml(&d, &part);
    let tail = |x: &str| x[x.find("<a:fmtScheme").unwrap()..].to_string();
    assert_eq!(tail(&before), tail(&after));
    assert!(after.contains(r#"<a:accent1><a:srgbClr val="112233"/></a:accent1>"#));
    let unknown = deck.apply_edits(
        &[PptxEdit::SetThemeVariant {
            master_part: MASTER.into(),
            colors: BTreeMap::from([("accent9".to_string(), ColorSpec::Srgb([0; 3], vec![]))]),
            fonts: BTreeMap::new(),
        }],
        &EditOptions::default(),
    );
    assert!(matches!(unknown, Err(PptxError::NotFound(_))));
    Ok(())
}
