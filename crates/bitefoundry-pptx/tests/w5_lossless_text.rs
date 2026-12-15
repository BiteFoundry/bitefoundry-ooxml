//! Stage 1B O5-LosslessText: lossless SetText, text, line and effect
//! properties, and template fill in SmartArt parts and fields.
use bitefoundry_pptx::{fill::*, shapes::*, text::*, xml_util::*, *};
use std::collections::BTreeMap;
use ColorSpec::*;
use ColorTransform::*;

const SLIDE: &str = "ppt/slides/slide1.xml";

fn slide(w: &mut WorkingParts<'_>, content: &str) {
    w.stage(SLIDE, format!(r#"<p:sld xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}" xmlns:mc="{NS_MC}" xmlns:a14="{NS_A14}" xmlns:m="{NS_M}" xmlns:x="urn:x"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{content}</p:spTree></p:cSld></p:sld>"#));
}
fn sp(tx: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/>{tx}</p:sp>"#
    )
}
fn text_of(w: &WorkingParts<'_>) -> TextBody {
    let nodes = read_shapes(w, SLIDE, &Inheritance::default(), &BTreeMap::new()).unwrap();
    let ShapeKind::Shape { text: Some(t), .. } = &nodes[0].kind else {
        panic!("expected text")
    };
    TextBody::clone(t)
}
/// The text body with every mc:AlternateContent branch kept, so wrapped math is visible.
fn all_branches(xml: &str) -> TextBody {
    let root = scan(xml, None).unwrap();
    let tree = root.p("cSld").unwrap().p("spTree").unwrap();
    let tx = tree.p("sp").unwrap().p("txBody").unwrap();
    parse_text_body(tx, SLIDE, &[], &BTreeMap::new()).unwrap()
}
fn in_order(xml: &str, needles: &[&str]) {
    let mut at = 0;
    for n in needles {
        at += xml[at..]
            .find(n)
            .unwrap_or_else(|| panic!("{n} missing or out of order in {xml}"));
    }
}
fn el(xml: &str) -> Element {
    let root = parse(&format!(
        r#"<p:spPr xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}">{xml}</p:spPr>"#
    ))
    .unwrap();
    root.children.into_iter().next().unwrap()
}
fn without_spans(mut b: TextBody) -> TextBody {
    b.xml_span = None;
    for p in &mut b.paragraphs {
        p.xml_span = None;
        for r in &mut p.runs {
            r.xml_span = None;
        }
    }
    b
}

const BODY_PR: &str = r#"<a:bodyPr x:keep="b" rot="60000" upright="1" anchorCtr="1" numCol="2" spcCol="91440" anchor="ctr"><a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp><a:normAutofit/><a:extLst><a:ext uri="{B}"><x:body/></a:ext></a:extLst></a:bodyPr>"#;
const LIST: &str = r#"<a:lstStyle><a:lvl1pPr marL="5" x:l="1"/></a:lstStyle>"#;
const PPR: &str = r#"<a:pPr marR="12700" rtl="1" x:ppr="1"><a:buClr><a:schemeClr val="accent2"><a:hueMod val="50000"/><a:alphaMod val="40000"/></a:schemeClr></a:buClr><a:buSzPct val="75000"/><a:buChar char="-"/><a:tabLst><a:tab pos="914400" algn="dec"/></a:tabLst><a:extLst><a:ext uri="{P}"/></a:extLst></a:pPr>"#;
const SHADOW: &str = r#"<a:outerShdw blurRad="40000" dist="23000" dir="5400000" rotWithShape="0" algn="tl"><a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr></a:outerShdw>"#;
const RPR_HEAD: &str = r#"<a:rPr lang="en-US" baseline="30000" cap="small" spc="120" kern="1200" x:rpr="1"><a:ln w="9525" cmpd="dbl"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:round/></a:ln><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:effectLst><a:glow rad="63500"><a:srgbClr val="00FF00"/></a:glow>"#;
const RPR_TAIL: &str = r#"</a:effectLst><a:highlight><a:srgbClr val="FFFF00"/></a:highlight><a:uLnTx/><a:sym typeface="Wingdings"/><a:extLst><a:ext uri="{R}"/></a:extLst></a:rPr>"#;
const FLD: &str = r#"<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum" x:f="1"><a:rPr lang="en-US"/><a:pPr/><a:t>7</a:t></a:fld>"#;
const MATH: &str = r#"<mc:AlternateContent><mc:Choice Requires="a14"><a14:m><m:oMathPara><m:oMath><m:f><m:fPr><m:type m:val="lin"/></m:fPr><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara></a14:m></mc:Choice><mc:Fallback><a:r><a:rPr lang="en-US"/><a:t>a/b</a:t></a:r></mc:Fallback></mc:AlternateContent>"#;
const END: &str = r#"<a:endParaRPr lang="en-US" sz="1800" x:end="1"><a:solidFill><a:srgbClr val="445566"/></a:solidFill></a:endParaRPr>"#;
const GRAD: &str = r#"<a:gradFill flip="x" rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="accent1"><a:hueMod val="50000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/><a:tileRect/></a:gradFill>"#;
const PATT: &str = r#"<a:pattFill prst="pct20"><a:fgClr><a:srgbClr val="000000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>"#;

fn rich_body() -> String {
    format!(
        r#"<p:txBody>{BODY_PR}{LIST}<a:p x:p="1">{PPR}<a:r x:r="1">{RPR_HEAD}{SHADOW}{RPR_TAIL}<a:t>Hello</a:t></a:r>{FLD}{MATH}<x:para/>{END}</a:p><a:p><a:r><a:rPr lang="en-US">{GRAD}</a:rPr><a:t>second</a:t></a:r><a:r><a:rPr lang="en-US">{PATT}</a:rPr><a:t>third</a:t></a:r></a:p></p:txBody>"#
    )
}

#[test]
fn set_text_keeps_every_unedited_byte_of_a_rich_body() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    slide(&mut w, &sp(&rich_body()));
    let before = w.read_utf8(SLIDE)?;
    let mut body = text_of(&w);

    let props = &body.props;
    assert_eq!(
        (props.num_col, props.spc_col_emu, props.rot_60k),
        (Some(2), Some(91440), Some(60000))
    );
    assert_eq!((props.upright, props.anchor_ctr), (Some(true), Some(true)));
    assert_eq!(props.wordart_warp.as_deref(), Some("textArchUp"));
    let p = &body.paragraphs[0];
    assert_eq!((p.style.mar_r_emu, p.style.rtl), (Some(12700), Some(true)));
    assert_eq!(
        p.style.bu_clr,
        Some(Scheme(
            "accent2".into(),
            vec![HueMod(50000), AlphaMod(40000)]
        ))
    );
    assert_eq!(p.style.bu_sz_pct, Some(75000));
    assert_eq!(
        p.style.tab_stops,
        [TabStop {
            pos_emu: 914400,
            align: Some(TabAlign::Decimal)
        }]
    );
    let s = &p.runs[0].style;
    assert_eq!(
        (s.baseline_pct, s.cap, s.spc_100pt, s.kern_100pt),
        (Some(30000), Some(TextCap::Small), Some(120), Some(1200))
    );
    assert_eq!(s.highlight, Some(Srgb([255, 255, 0], vec![])));
    assert_eq!(
        s.fill,
        Some(FillSpec::Solid(Srgb([0x11, 0x22, 0x33], vec![])))
    );
    assert_eq!(s.sym_font.as_deref(), Some("Wingdings"));
    let outline = s.outline.as_deref().unwrap();
    assert_eq!(
        (outline.width_emu, outline.compound, outline.join),
        (
            Some(9525),
            Some(LineCompound::Double),
            Some(LineJoin::Round)
        )
    );
    let effects = s.effects.as_deref().unwrap();
    assert_eq!(effects.glow.as_ref().unwrap().radius_emu, 63500);
    assert_eq!(
        effects.outer_shadow.as_ref().unwrap().direction_60k,
        5400000
    );
    assert_eq!(p.runs[1].field, Some(FieldKind::SlideNum));
    assert_eq!(p.runs[1].text, "7");
    // With a14 support enabled in xml_util::parse, the reader parses the OMML equation directly.
    assert!(matches!(
        p.runs[2].equation.as_deref(),
        Some(OmmlNode::Fraction { .. })
    ));
    let end = p.end_para_rpr.as_deref().unwrap();
    assert_eq!(end.size_100pt, Some(1800));
    assert_eq!(
        end.fill,
        Some(FillSpec::Solid(Srgb([0x44, 0x55, 0x66], vec![])))
    );
    let second = &body.paragraphs[1].runs;
    assert!(
        matches!(&second[0].style.fill, Some(FillSpec::Gradient { stops, angle_60k: Some(5400000), .. })
        if stops[0].1 == Scheme("accent1".into(), vec![HueMod(50000)]))
    );
    assert!(
        matches!(&second[1].style.fill, Some(FillSpec::Pattern { preset, .. }) if preset == "pct20")
    );

    body.paragraphs[0].runs[0].text = "Hi  there".into();
    set_shape_text(&mut w, SLIDE, 2, &body)?;
    let after = w.read_utf8(SLIDE)?;
    assert_eq!(
        after,
        before.replace(
            "<a:t>Hello</a:t>",
            r#"<a:t xml:space="preserve">Hi  there</a:t>"#
        )
    );
    assert_eq!(text_of(&w).paragraphs[0].runs[0].text, "Hi  there");
    Ok(())
}

#[test]
fn set_text_patches_modeled_properties_and_keeps_the_rest() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    slide(&mut w, &sp(&rich_body()));
    let mut body = text_of(&w);
    body.props.num_col = Some(3);
    body.props.wordart_warp = Some("textWave1".into());
    let p = &mut body.paragraphs[0];
    p.style.tab_stops.push(TabStop {
        pos_emu: 1828800,
        align: Some(TabAlign::Right),
    });
    p.style.bu_sz_pct = None;
    p.style.bu_sz_pts = Some(1400);
    let s = &mut p.runs[0].style;
    s.cap = Some(TextCap::All);
    s.highlight = Some(Scheme("accent6".into(), vec![LumMod(75000)]));
    s.effects
        .as_mut()
        .unwrap()
        .glow
        .as_mut()
        .unwrap()
        .radius_emu = 76200;
    p.runs[1].text = "8".into();
    p.end_para_rpr.as_mut().unwrap().size_100pt = Some(2000);
    body.paragraphs[1].runs[0].text = "2nd".into();
    set_shape_text(&mut w, SLIDE, 2, &body)?;
    let xml = w.read_utf8(SLIDE)?;
    for kept in [
        r#"x:keep="b""#,
        r#"<a:extLst><a:ext uri="{B}"><x:body/></a:ext></a:extLst></a:bodyPr>"#,
        LIST,
        r#"<a:p x:p="1"><a:pPr marR="12700" rtl="1" x:ppr="1">"#,
        r#"<a:extLst><a:ext uri="{P}"/></a:extLst></a:pPr>"#,
        r#"<a:r x:r="1"><a:rPr lang="en-US" baseline="30000" cap="all" spc="120" kern="1200" x:rpr="1">"#,
        SHADOW,
        r#"<a:uLnTx/><a:sym typeface="Wingdings"/><a:extLst><a:ext uri="{R}"/></a:extLst></a:rPr>"#,
        r#"<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum" x:f="1"><a:rPr lang="en-US"/><a:pPr/><a:t>8</a:t></a:fld>"#,
        MATH,
        r#"<x:para/><a:endParaRPr lang="en-US" sz="2000" x:end="1">"#,
        GRAD,
        PATT,
    ] {
        assert!(xml.contains(kept), "lost {kept}");
    }
    in_order(
        &xml,
        &[
            r#"numCol="3""#,
            r#"<a:prstTxWarp prst="textWave1">"#,
            "<a:normAutofit/>",
            r#"<a:buClr>"#,
            r#"<a:buSzPts val="1400"/>"#,
            r#"<a:buChar char="-"/>"#,
            r#"<a:tabLst><a:tab pos="914400" algn="dec"/><a:tab pos="1828800" algn="r"/></a:tabLst>"#,
            "</a:ln>",
            r#"<a:solidFill><a:srgbClr val="112233"/>"#,
            r#"<a:effectLst><a:glow rad="76200"><a:srgbClr val="00FF00"/></a:glow><a:outerShdw"#,
            r#"<a:highlight><a:schemeClr val="accent6"><a:lumMod val="75000"/></a:schemeClr></a:highlight>"#,
            "<a:uLnTx/>",
        ],
    );
    assert!(!xml.contains("buSzPct"));
    let again = text_of(&w);
    assert_eq!(again.props, body.props);
    for (new, old) in again.paragraphs.iter().zip(&body.paragraphs) {
        assert_eq!(new.style, old.style);
        assert_eq!(new.end_para_rpr, old.end_para_rpr);
        for (a, b) in new.runs.iter().zip(&old.runs) {
            assert_eq!((&a.text, &a.style, &a.field), (&b.text, &b.style, &b.field));
        }
    }
    Ok(())
}

#[test]
fn wrapped_math_parses_and_an_edited_equation_is_rewritten() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    slide(&mut w, &sp(&rich_body()));
    let mut body = all_branches(&w.read_utf8(SLIDE)?);
    let math = &mut body.paragraphs[0].runs[2];
    let run = |t: &str| Box::new(OmmlNode::Run(t.into()));
    assert_eq!(
        math.equation.as_deref(),
        Some(&OmmlNode::Fraction {
            num: run("a"),
            den: run("b")
        })
    );
    assert_eq!(math.text, "a/b");
    // A changed fallback text alone keeps the math as it is.
    math.text = "a over b".into();
    set_shape_text(&mut w, SLIDE, 2, &body)?;
    assert!(w.read_utf8(SLIDE)?.contains(MATH));

    let mut body = all_branches(&w.read_utf8(SLIDE)?);
    let math = &mut body.paragraphs[0].runs[2];
    math.equation = Some(Box::new(OmmlNode::Fraction {
        num: run("a"),
        den: run("c"),
    }));
    set_shape_text(&mut w, SLIDE, 2, &body)?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(!xml.contains(MATH) && xml.contains(FLD));
    assert!(xml.contains(r#"<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m>"#));
    assert!(xml.contains(r#"<m:den><m:r><m:t>c</m:t></m:r></m:den>"#));
    assert!(xml
        .contains(r#"<mc:Fallback><a:r><a:rPr lang="en-US"/><a:t>a/b</a:t></a:r></mc:Fallback>"#));
    assert_eq!(
        all_branches(&xml).paragraphs[0].runs[2].equation,
        body.paragraphs[0].runs[2].equation
    );
    assert_eq!(
        text_of(&w).paragraphs[0].runs[2].equation,
        body.paragraphs[0].runs[2].equation
    );
    Ok(())
}

#[test]
fn bare_math_parses_every_structure_and_renders_back() -> Result<()> {
    let e = |x: &str| format!("<m:e>{x}</m:e>");
    let r = |t: &str| format!("<m:r><m:t>{t}</m:t></m:r>");
    let math = [
        format!("<m:sSup>{}<m:sup>{}</m:sup></m:sSup>", e(&r("x")), r("2")),
        format!("<m:sSub>{}<m:sub>{}</m:sub></m:sSub>", e(&r("y")), r("i")),
        format!(
            "<m:sSubSup>{}<m:sub>{}</m:sub><m:sup>{}</m:sup></m:sSubSup>",
            e(&r("z")),
            r("0"),
            r("n")
        ),
        format!(r#"<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>{}</m:rad>"#, e(&r("2"))),
        format!("<m:rad><m:deg>{}</m:deg>{}</m:rad>", r("3"), e(&r("8"))),
        format!(
            r#"<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr>{}{}</m:d>"#,
            e(&r("p")),
            e(&r("q"))
        ),
        format!(
            "<m:m><m:mr>{}{}</m:mr><m:mr>{}{}</m:mr></m:m>",
            e(&r("1")),
            e(&r("0")),
            e(&r("0")),
            e(&r("1"))
        ),
        format!(
            r#"<m:nary><m:naryPr><m:chr m:val="&#8721;"/></m:naryPr><m:sub>{}</m:sub><m:sup>{}</m:sup>{}</m:nary>"#,
            r("k"),
            r("n"),
            e(&r("k"))
        ),
    ]
    .concat();
    let tx = format!(
        r#"<p:txBody><a:bodyPr/><a:p><a:r><a:t>f = </a:t></a:r><a14:m><m:oMathPara><m:oMath>{math}</m:oMath></m:oMathPara></a14:m></a:p></p:txBody>"#
    );
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    slide(&mut w, &sp(&tx));
    use OmmlNode::*;
    let run = |t: &str| Box::new(Run(t.into()));
    let expected = Seq(vec![
        Sup {
            base: run("x"),
            sup: run("2"),
        },
        Sub {
            base: run("y"),
            sub: run("i"),
        },
        SubSup {
            base: run("z"),
            sub: run("0"),
            sup: run("n"),
        },
        Radical {
            degree: None,
            base: run("2"),
        },
        Radical {
            degree: Some(run("3")),
            base: run("8"),
        },
        Delim {
            open: "[".into(),
            close: "]".into(),
            items: vec![Run("p".into()), Run("q".into())],
        },
        Matrix(vec![
            vec![Run("1".into()), Run("0".into())],
            vec![Run("0".into()), Run("1".into())],
        ]),
        Nary {
            op: "\u{2211}".into(),
            sub: Some(run("k")),
            sup: Some(run("n")),
            base: run("k"),
        },
    ]);
    let body = text_of(&w);
    let m = &body.paragraphs[0].runs[1];
    assert_eq!(m.equation.as_deref(), Some(&expected));
    assert_eq!(m.text, "x2yiz0n238pq1001knk");

    // Unchanged math keeps its source; a new body writes it from the model.
    let mut edited = body.clone();
    edited.paragraphs[0].runs[0].text = "g = ".into();
    set_shape_text(&mut w, SLIDE, 2, &edited)?;
    assert!(w.read_utf8(SLIDE)?.contains(&math));
    let fresh = render_text_body_xml("p:txBody", &without_spans(body.clone()), None)?;
    slide(&mut w, &sp(&fresh));
    let back = all_branches(&w.read_utf8(SLIDE)?);
    assert_eq!(
        back.paragraphs[0].runs[1].equation.as_deref(),
        Some(&expected)
    );
    assert_eq!(back.paragraphs[0].runs[1].text, m.text);
    Ok(())
}

#[test]
fn fields_parse_their_kind_and_new_fields_get_an_id() -> Result<()> {
    let tx = r#"<p:txBody><a:bodyPr/><a:p><a:fld id="{1}" type="datetime3"><a:t>Monday</a:t></a:fld><a:fld id="{2}" type="ftr"><a:t>x</a:t></a:fld><a:fld id="{3}" type="footer"><a:t>F</a:t></a:fld><a:fld id="{4}" type="header"><a:t>H</a:t></a:fld></a:p></p:txBody>"#;
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    slide(&mut w, &sp(tx));
    let runs = &text_of(&w).paragraphs[0].runs;
    assert_eq!(
        runs.iter().map(|r| r.field.clone()).collect::<Vec<_>>(),
        [
            Some(FieldKind::DateTime("datetime3".into())),
            None,
            Some(FieldKind::Footer),
            Some(FieldKind::Header)
        ]
    );
    assert_eq!(runs[1].field_type.as_deref(), Some("ftr"));
    assert_eq!(runs[0].text, "Monday");

    let body = TextBody {
        paragraphs: vec![TextParagraph {
            runs: vec![TextRun {
                text: "1".into(),
                field: Some(FieldKind::SlideNum),
                ..Default::default()
            }],
            ..Default::default()
        }],
        ..Default::default()
    };
    let xml = render_text_body_xml("p:txBody", &body, None)?;
    assert!(
        xml.contains(r#"type="slidenum"><a:t>1</a:t></a:fld>"#),
        "{xml}"
    );
    assert!(xml.contains(r#"<a:fld id="{"#));
    Ok(())
}

#[test]
fn new_text_writes_every_modeled_property_in_schema_order() -> Result<()> {
    let outline = LineSpec {
        width_emu: Some(3175),
        fill: FillSpec::None,
        ..Default::default()
    };
    let style = TextStyle {
        size_100pt: Some(2400),
        baseline_pct: Some(-25000),
        cap: Some(TextCap::All),
        spc_100pt: Some(-50),
        kern_100pt: Some(1000),
        outline: Some(Box::new(outline)),
        fill: Some(FillSpec::Solid(Scheme("tx1".into(), vec![HueMod(90000)]))),
        effects: Some(Box::new(EffectSpec {
            soft_edge_emu: Some(12700),
            ..Default::default()
        })),
        highlight: Some(Srgb([1, 2, 3], vec![])),
        latin: Some("Arial".into()),
        sym_font: Some("Symbol".into()),
        ..Default::default()
    };
    let body = TextBody {
        props: TextBodyProps {
            num_col: Some(2),
            spc_col_emu: Some(45720),
            rot_60k: Some(-5400000),
            upright: Some(true),
            anchor_ctr: Some(false),
            wordart_warp: Some("textArchUp".into()),
            autofit: Some(AutofitMode::Shape),
            ..Default::default()
        },
        paragraphs: vec![TextParagraph {
            style: TextStyle {
                mar_r_emu: Some(25400),
                rtl: Some(true),
                bu_clr: Some(Srgb([9, 9, 9], vec![Alpha(50000)])),
                bu_sz_pts: Some(1200),
                bullet: Some(BulletSpec::Char("*".into())),
                tab_stops: vec![TabStop {
                    pos_emu: 457200,
                    align: Some(TabAlign::Center),
                }],
                ..Default::default()
            },
            runs: vec![
                TextRun {
                    text: "x".into(),
                    style: style.clone(),
                    ..Default::default()
                },
                TextRun {
                    text: "F".into(),
                    field: Some(FieldKind::Footer),
                    field_type: Some("footer".into()),
                    ..Default::default()
                },
            ],
            end_para_rpr: Some(Box::new(TextStyle {
                size_100pt: Some(1100),
                kern_100pt: Some(1200),
                ..Default::default()
            })),
            ..Default::default()
        }],
        ..Default::default()
    };
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    slide(&mut w, &sp(""));
    set_shape_text(&mut w, SLIDE, 2, &body)?;
    let xml = w.read_utf8(SLIDE)?;
    in_order(
        &xml,
        &[
            r#"rot="-5400000""#,
            r#"numCol="2""#,
            r#"spcCol="45720""#,
            r#"upright="1""#,
            r#"anchorCtr="0""#,
            r#"<a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp><a:spAutoFit/>"#,
            r#"marR="25400" rtl="1">"#,
            r#"<a:buClr><a:srgbClr val="090909"><a:alpha val="50000"/></a:srgbClr></a:buClr><a:buSzPts val="1200"/><a:buChar char="*"/><a:tabLst><a:tab pos="457200" algn="ctr"/></a:tabLst>"#,
            r#"kern="1000" cap="all" spc="-50" baseline="-25000">"#,
            r#"<a:ln w="3175"><a:noFill/></a:ln><a:solidFill><a:schemeClr val="tx1"><a:hueMod val="90000"/></a:schemeClr></a:solidFill><a:effectLst><a:softEdge rad="12700"/></a:effectLst><a:highlight><a:srgbClr val="010203"/></a:highlight><a:latin typeface="Arial"/><a:sym typeface="Symbol"/></a:rPr>"#,
            r#"type="footer"><a:t>F</a:t></a:fld>"#,
            r#"<a:endParaRPr sz="1100" kern="1200"/></a:p>"#,
        ],
    );
    let back = text_of(&w);
    assert_eq!(back.props, body.props);
    let (p, q) = (&back.paragraphs[0], &body.paragraphs[0]);
    assert_eq!((&p.style, &p.end_para_rpr), (&q.style, &q.end_para_rpr));
    for (a, b) in p.runs.iter().zip(&q.runs) {
        assert_eq!((&a.text, &a.style, &a.field), (&b.text, &b.style, &b.field));
    }
    Ok(())
}

#[test]
fn line_join_compound_align_and_custom_dash_round_trip() -> Result<()> {
    let accent = Scheme("accent1".into(), vec![HueMod(50000), AlphaMod(30000)]);
    let lines = [
        LineSpec {
            width_emu: Some(12700),
            fill: FillSpec::Gradient {
                stops: vec![(0, Srgb([0, 0, 0], vec![])), (100000, accent.clone())],
                angle_60k: Some(5400000),
                path: None,
            },
            cap: Some("flat".into()),
            join: Some(LineJoin::Miter(Some(800000))),
            compound: Some(LineCompound::ThickThin),
            align: Some(LineAlign::Inset),
            cust_dash: vec![(300000, 100000), (100000, 100000)],
            head: Some(LineEndSpec {
                kind: "arrow".into(),
                width: Some("sm".into()),
                length: None,
            }),
            ..Default::default()
        },
        LineSpec {
            fill: FillSpec::Pattern {
                preset: "dkDnDiag".into(),
                fg: Some(accent.clone()),
                bg: Some(Preset("white".into(), vec![])),
            },
            dash: Some("sysDot".into()),
            join: Some(LineJoin::Round),
            compound: Some(LineCompound::Triple),
            align: Some(LineAlign::Center),
            ..Default::default()
        },
        LineSpec {
            fill: FillSpec::None,
            join: Some(LineJoin::Bevel),
            compound: Some(LineCompound::ThinThick),
            ..Default::default()
        },
        LineSpec {
            fill: FillSpec::Solid(accent),
            join: Some(LineJoin::Miter(None)),
            compound: Some(LineCompound::Single),
            tail: Some(LineEndSpec {
                kind: "oval".into(),
                width: None,
                length: Some("lg".into()),
            }),
            ..Default::default()
        },
    ];
    for line in &lines {
        let xml = render_line_xml(line)?;
        assert_eq!(&parse_line(&el(&xml)), line, "{xml}");
    }
    let xml = render_line_xml(&lines[0])?;
    assert!(xml.starts_with(r#"<a:ln w="12700" cap="flat" cmpd="thickThin" algn="in">"#));
    in_order(
        &xml,
        &[
            "<a:gradFill>",
            r#"<a:custDash><a:ds d="300000" sp="100000"/><a:ds d="100000" sp="100000"/></a:custDash>"#,
            r#"<a:miter lim="800000"/>"#,
            r#"<a:headEnd type="arrow" w="sm"/>"#,
        ],
    );
    // As PowerPoint writes it, with a percent-style dash and a theme color.
    let ln = el(
        r#"<a:ln w="9525" cap="rnd" cmpd="tri" algn="ctr"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></a:solidFill><a:custDash><a:ds d="400000" sp="300000"/></a:custDash><a:bevel/><a:tailEnd type="triangle"/></a:ln>"#,
    );
    let parsed = parse_line(&ln);
    assert_eq!(
        parsed.fill,
        FillSpec::Solid(Scheme("tx1".into(), vec![LumMod(65000), LumOff(35000)]))
    );
    assert_eq!(parsed.cust_dash, [(400000, 300000)]);
    assert_eq!(
        (parsed.join, parsed.compound, parsed.align),
        (
            Some(LineJoin::Bevel),
            Some(LineCompound::Triple),
            Some(LineAlign::Center)
        )
    );
    Ok(())
}

#[test]
fn effects_round_trip_in_schema_order() -> Result<()> {
    let effects = EffectSpec {
        outer_shadow: Some(ShadowSpec {
            color: Srgb([0, 0, 0], vec![Alpha(40000)]),
            blur_emu: 50800,
            distance_emu: 38100,
            direction_60k: 2700000,
        }),
        inner_shadow: Some(ShadowSpec {
            color: Scheme("accent1".into(), vec![AlphaMod(50000)]),
            blur_emu: 63500,
            distance_emu: 12700,
            direction_60k: 13500000,
        }),
        glow: Some(GlowSpec {
            color: Scheme("accent2".into(), vec![SatMod(175000), Alpha(40000)]),
            radius_emu: 101600,
        }),
        soft_edge_emu: Some(31750),
        reflection: Some(ReflectionSpec {
            blur_emu: 6350,
            distance_emu: 4500,
            direction_60k: 5400000,
            start_alpha: Some(52000),
            end_alpha: Some(300),
            end_pos: Some(35000),
        }),
    };
    let xml = render_effects_xml(&effects)?;
    assert_eq!(parse_effects(&el(&xml)), effects);
    in_order(
        &xml,
        &[
            r#"<a:effectLst><a:glow rad="101600">"#,
            r#"<a:innerShdw blurRad="63500" dist="12700" dir="13500000">"#,
            r#"<a:outerShdw blurRad="50800" dist="38100" dir="2700000">"#,
            r#"<a:reflection blurRad="6350" stA="52000" endA="300" endPos="35000" dist="4500" dir="5400000"/>"#,
            r#"<a:softEdge rad="31750"/></a:effectLst>"#,
        ],
    );
    let lst = el(&format!(
        r#"<a:effectLst><a:innerShdw blurRad="1" dist="2" dir="3"><a:prstClr val="black"/></a:innerShdw>{SHADOW}<a:softEdge rad="9"/></a:effectLst>"#
    ));
    let parsed = parse_effects(&lst);
    let outer = parsed.outer_shadow.unwrap();
    assert_eq!(
        (outer.blur_emu, outer.distance_emu, outer.color),
        (40000, 23000, Srgb([0, 0, 0], vec![Alpha(35000)]))
    );
    assert_eq!(
        parsed.inner_shadow.unwrap().color,
        Preset("black".into(), vec![])
    );
    assert_eq!(parsed.soft_edge_emu, Some(9));
    assert_eq!(
        parse_shadow(&el(&lst_wrap(SHADOW))).unwrap().direction_60k,
        5400000
    );
    Ok(())
}
fn lst_wrap(inner: &str) -> String {
    format!("<p:spPr><a:effectLst>{inner}</a:effectLst></p:spPr>")
}

#[test]
fn group_fill_parses_and_lines_refuse_group_and_picture_fills() -> Result<()> {
    assert_eq!(
        parse_fill(&el("<p:spPr><a:grpFill/></p:spPr>")),
        FillSpec::Group
    );
    assert_eq!(render_fill_xml(&FillSpec::Group)?, "<a:grpFill/>");
    for fill in [
        FillSpec::Group,
        FillSpec::Blip {
            rel_id: "rId1".into(),
            crop: None,
        },
    ] {
        let line = LineSpec {
            fill,
            ..Default::default()
        };
        assert!(matches!(
            render_line_xml(&line),
            Err(PptxError::InvalidPptx(_))
        ));
        // A run outline goes through the same writer.
        let body = TextBody {
            paragraphs: vec![TextParagraph {
                runs: vec![TextRun {
                    text: "x".into(),
                    style: TextStyle {
                        outline: Some(Box::new(line)),
                        ..Default::default()
                    },
                    ..Default::default()
                }],
                ..Default::default()
            }],
            ..Default::default()
        };
        assert!(render_text_body_xml("p:txBody", &body, None).is_err());
    }
    // Fills a:ln cannot hold are not read as the stroke.
    for bad in [
        "<a:grpFill/>",
        r#"<a:blipFill><a:blip r:embed="rId1"/></a:blipFill>"#,
    ] {
        let ln = el(&format!(r#"<a:ln w="1">{bad}</a:ln>"#));
        assert_eq!(parse_line(&ln).fill, FillSpec::Inherit);
    }
    // Scheme colors keep their transforms for the theme to resolve.
    let src = r#"<a:schemeClr val="accent1"><a:hueMod val="50000"/><a:alphaMod val="30000"/><a:hueOff val="10"/><a:alphaOff val="-5"/></a:schemeClr>"#;
    let color = Scheme(
        "accent1".into(),
        vec![HueMod(50000), AlphaMod(30000), HueOff(10), AlphaOff(-5)],
    );
    let solid = el(&format!("<a:solidFill>{src}</a:solidFill>"));
    assert_eq!(
        parse_deferred_color(&solid.children[0]),
        Some(color.clone())
    );
    assert_eq!(
        parse_fill(&el(&format!(
            "<p:spPr><a:solidFill>{src}</a:solidFill></p:spPr>"
        ))),
        FillSpec::Solid(color.clone())
    );
    assert_eq!(render_color_xml(&color)?, src);
    Ok(())
}

const DATA: &str = "ppt/diagrams/data1.xml";
const DRAWING: &str = "ppt/diagrams/drawing1.xml";
const ORPHAN: &str = "ppt/diagrams/drawing9.xml";

#[test]
fn template_fill_reaches_smartart_parts_and_fields() -> Result<()> {
    let deck = PptxDeck::blank()?;
    assert_eq!(deck.slides()[0].part_path, SLIDE);
    let mut w = WorkingParts::new(deck.package());
    slide(
        &mut w,
        &sp(
            r#"<p:txBody><a:bodyPr/><a:p><a:fld id="{1}" type="datetime1"><a:rPr lang="en-US"/><a:t xml:space="preserve">{{date}} </a:t></a:fld><a:r><a:t>{{name}}</a:t></a:r></a:p></p:txBody>"#,
        ),
    );
    w.ensure_rel(SLIDE, REL_DIAGRAM_DATA, "../diagrams/data1.xml", false)?;
    w.ensure_rel(
        SLIDE,
        REL_DIAGRAM_DRAWING,
        "../diagrams/drawing1.xml",
        false,
    )?;
    w.stage(DATA, format!(r#"<dgm:dataModel xmlns:dgm="{NS_DGM}" xmlns:a="{NS_DML}"><dgm:ptLst><dgm:pt modelId="{{0}}" type="doc"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>{{{{na</a:t></a:r><a:r><a:rPr lang="en-US" b="1"/><a:t>me}}}} </a:t></a:r></a:p></dgm:t></dgm:pt><dgm:pt modelId="{{1}}"><dgm:t><a:p><a:fld id="{{2}}" type="slidenum"><a:t>{{{{date}}}}</a:t></a:fld></a:p></dgm:t></dgm:pt></dgm:ptLst></dgm:dataModel>"#));
    let drawing = |name: &str| {
        format!(
            r#"<dsp:drawing xmlns:dsp="{NS_DSP}" xmlns:a="{NS_DML}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/><dsp:sp modelId="{{3}}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr/><dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Hi {name}</a:t></a:r></a:p></dsp:txBody></dsp:sp></dsp:spTree></dsp:drawing>"#
        )
    };
    w.stage(DRAWING, drawing("{{name}}"));
    w.stage(ORPHAN, drawing("{{name}}"));
    let rels = w.read_rels(SLIDE)?;
    let values = BTreeMap::from([
        ("name".to_string(), "Ada".to_string()),
        ("date".to_string(), "2026-12-15".to_string()),
    ]);
    assert_eq!(fill_template(&mut w, deck.main_part(), &values)?, 5);
    let xml = w.read_utf8(SLIDE)?;
    assert!(xml.contains(r#"<a:fld id="{1}" type="datetime1"><a:rPr lang="en-US"/><a:t xml:space="preserve">2026-12-15 </a:t></a:fld><a:r><a:t>Ada</a:t></a:r>"#), "{xml}");
    let data = w.read_utf8(DATA)?;
    assert!(data.contains(r#"<a:t>Ada</a:t></a:r><a:r><a:rPr lang="en-US" b="1"/><a:t xml:space="preserve"> </a:t>"#), "{data}");
    assert!(data.contains(r#"<a:fld id="{2}" type="slidenum"><a:t>2026-12-15</a:t></a:fld>"#));
    assert!(w.read_utf8(DRAWING)?.contains("<a:t>Hi Ada</a:t>"));
    assert_eq!(w.read_utf8(ORPHAN)?, drawing("{{name}}"));
    assert_eq!(w.read_rels(SLIDE)?, rels);

    assert_eq!(replace_text(&mut w, deck.main_part(), "Ada", " Grace ")?, 3);
    assert!(w
        .read_utf8(DRAWING)?
        .contains(r#"<a:t xml:space="preserve">Hi  Grace </a:t>"#));
    assert_eq!(replace_text(&mut w, deck.main_part(), "2026", "2027")?, 2);
    assert!(w.read_utf8(DATA)?.contains("<a:t>2027-12-15</a:t></a:fld>"));
    let saved = {
        let (patch, _) = w.into_patch_and_replay(false)?;
        PptxDeck::from_bytes(deck.save_patched_to_bytes(&patch)?, Default::default())?
    };
    let w = WorkingParts::new(saved.package());
    assert!(w.read_utf8(DATA)?.contains("Grace"));
    Ok(())
}
