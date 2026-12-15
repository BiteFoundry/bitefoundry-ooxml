use bitefoundry_pptx::{shapes::*, text::*, xml_util::*, *};
use std::collections::BTreeMap;

const SLIDE: &str = "ppt/slides/slide1.xml";
fn fixture() -> PptxDeck {
    PptxDeck::from_bytes(
        include_bytes!("../../bitefoundry-opc/tests/fixtures/deck_kr.pptx").to_vec(),
        Default::default(),
    )
    .unwrap()
}
fn saved(deck: &PptxDeck, w: WorkingParts<'_>) -> PptxDeck {
    let (patch, _) = w.into_patch_and_replay(false).unwrap();
    PptxDeck::from_bytes(
        deck.save_patched_to_bytes(&patch).unwrap(),
        Default::default(),
    )
    .unwrap()
}
fn read(w: &WorkingParts<'_>) -> Vec<ShapeNode> {
    read_shapes(
        w,
        SLIDE,
        &Inheritance::default(),
        &BTreeMap::from([("PPT/SLIDES/SLIDE2.XML".into(), 257)]),
    )
    .unwrap()
}
fn body(s: &ShapeNode) -> &TextBody {
    let ShapeKind::Shape { text: Some(t), .. } = &s.kind else {
        panic!("expected text")
    };
    t
}
fn slide(w: &mut WorkingParts<'_>, content: &str) {
    w.stage(SLIDE,format!(r#"<p:sld xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/></p:nvGrpSpPr><p:grpSpPr/>{content}<p:extLst/></p:spTree></p:cSld></p:sld>"#));
}
fn rect(x: i64, y: i64, w: i64, h: i64) -> Transform2D {
    Transform2D {
        off_x: x,
        off_y: y,
        ext_cx: w,
        ext_cy: h,
        ..Default::default()
    }
}
fn shape(x: Transform2D) -> ShapeNode {
    ShapeNode {
        id: 0,
        name: "Box & label".into(),
        alt_title: None,
        alt_desc: None,
        placeholder: None,
        raw_xfrm: Some(x),
        effective_xfrm: None,
        xml_span: XmlSpan::default(),
        style: None,
        locks: Default::default(),
        kind: ShapeKind::Shape {
            geom: Some(ShapeGeom::Preset {
                name: "roundRect".into(),
                av_lst: vec![("adj".into(), "val 123".into())],
            }),
            fill: FillSpec::None,
            line: None,
            effects: Default::default(),
            text: None,
        },
    }
}
#[test]
fn korean_deck_order_spans_and_local_namespace_bindings() -> Result<()> {
    let deck = fixture();
    let mut w = WorkingParts::new(deck.package());
    let nodes = read(&w);
    assert_eq!(
        nodes.iter().map(|s| s.id).collect::<Vec<_>>(),
        [100000, 100001]
    );
    assert_eq!(
        nodes[0].raw_xfrm,
        Some(rect(720000, 720000, 7200000, 1080000))
    );
    assert_eq!(nodes[0].effective_xfrm, nodes[0].raw_xfrm);
    let xml = w.read_utf8(SLIDE)?;
    let mut text = body(&nodes[0]).clone();
    let p = &mut text.paragraphs[0];
    let r = &mut p.runs[0];
    assert_eq!(r.text, "Q4 매출: ₩10.0B");
    assert_eq!(r.style.ea.as_deref(), Some("Carlito"));
    for (span, tag) in [
        (text.xml_span, "<p:txBody"),
        (p.xml_span, "<a:p "),
        (r.xml_span, "<a:r>"),
    ] {
        let span = span.unwrap();
        let slice = &xml[span.start..span.end];
        assert!(slice.starts_with(tag) && slice.contains(&r.text));
    }
    let ShapeKind::Picture { part_path, .. } = &nodes[1].kind else {
        panic!()
    };
    assert!(w.has_part(part_path));
    r.text = " 새  매출 & 계획 <1> ".into();
    p.style.bullet = Some(BulletSpec::None);
    set_shape_text(&mut w, SLIDE, 100000, &text)?;
    let edited = w.read_utf8(SLIDE)?;
    assert!(edited.contains(r#"xml:space="preserve""#));
    assert!(edited.contains("<a:buNone/>"));
    assert!(edited.ends_with(&xml[nodes[1].xml_span.start..]));
    let nodes = read(&w);
    assert_eq!(
        body(&nodes[0]).paragraphs[0].runs[0].text,
        " 새  매출 & 계획 <1> "
    );
    assert_eq!(
        body(&nodes[0]).paragraphs[0].style.bullet,
        Some(BulletSpec::None)
    );
    Ok(())
}

#[test]
fn placeholder_text_keeps_geometry_list_and_all_other_parts() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let layout = w
        .read_rels(SLIDE)?
        .into_iter()
        .find(|r| r.rel_type == REL_SLIDE_LAYOUT)
        .unwrap();
    w.remove_rel(SLIDE, &layout.id)?;
    w.ensure_rel(
        SLIDE,
        REL_SLIDE_LAYOUT,
        "../slideLayouts/slideLayout2.xml",
        false,
    )?;
    let list = r#"<a:lstStyle keep="1"><a:lvl1pPr marL="300"/></a:lstStyle>"#;
    slide(
        &mut w,
        &format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="A"/><p:nvPr><p:ph type="title" idx="0"/></p:nvPr></p:nvSpPr><p:spPr preserve="yes"/><p:txBody><a:bodyPr/>{list}<a:p><a:r><a:t>원본</a:t></a:r></a:p></p:txBody><p:extLst/></p:sp>"#
        ),
    );
    let deck = saved(&deck, w);
    let mut w = WorkingParts::new(deck.package());
    let inheritance = deck.resolve_slide_inheritance(256)?.slide;
    let nodes = read_shapes(&w, SLIDE, &inheritance, &BTreeMap::new())?;
    assert_eq!(nodes[0].raw_xfrm, None);
    assert_eq!(
        nodes[0].effective_xfrm,
        Some(rect(600000, 300000, 10992000, 1100000))
    );
    let before = w.read_utf8(SLIDE)?;
    let mut t = body(&nodes[0]).clone();
    t.paragraphs[0].runs[0].text = "수정".into();
    set_shape_text(&mut w, SLIDE, 2, &t)?;
    let after = w.read_utf8(SLIDE)?;
    assert!(after.contains(list) && !after.contains("xfrm"));
    let span = t.xml_span.unwrap();
    assert!(after.starts_with(&before[..span.start]) && after.ends_with(&before[span.end..]));
    let output = saved(&deck, w);
    for part in deck.package().entry_names().iter().filter(|p| *p != SLIDE) {
        assert_eq!(
            output.package().read_part(part)?,
            deck.package().read_part(part)?,
            "{part}"
        );
    }
    Ok(())
}

#[test]
fn paragraph_and_run_properties_round_trip() -> Result<()> {
    for (scale, reduction) in [("90000", "12500"), ("90%", "12.5%")] {
        let xml = format!(
            r#"<a:txBody xmlns:a="{NS_DML}"><a:bodyPr wrap="none" anchor="ctr" vert="vert" lIns="3" tIns="7"><a:normAutofit fontScale="{scale}" lnSpcReduction="{reduction}"/></a:bodyPr><a:p><a:pPr lvl="12" algn="r" indent="-5" marL="50"><a:lnSpc><a:spcPct val="112.5%"/></a:lnSpc><a:spcBef><a:spcPts val="42"/></a:spcBef><a:spcAft><a:spcPct val="7000"/></a:spcAft><a:buFont typeface="Gulim"/><a:buAutoNum type="arabicPeriod" startAt="4"/><a:defRPr sz="2000" b="1"/></a:pPr><a:r><a:rPr i="1" lang="ko-KR"><a:ea typeface="한글"/></a:rPr><a:t>가</a:t></a:r><a:br/><a:fld type="slidenum"><a:t>4</a:t></a:fld></a:p><a:p><a:pPr><a:buChar char="•"/></a:pPr></a:p></a:txBody>"#
        );
        let t = parse_text_body(&parse(&xml)?, SLIDE, &[], &BTreeMap::new())?;
        assert_eq!(
            t.props.autofit,
            Some(AutofitMode::Normal {
                font_scale_pct: 90000,
                ln_spc_reduction_pct: 12500
            })
        );
        assert_eq!(t.props.wrap, Some(false));
        let p = &t.paragraphs[0];
        assert_eq!(p.level, 8);
        assert_eq!(
            p.style.bullet,
            Some(BulletSpec::AutoNum {
                scheme: "arabicPeriod".into(),
                start_at: 4
            })
        );
        assert_eq!(p.style.bold, Some(true));
        assert_eq!(p.style.line_spacing, Some(TextSpacing::Percent(112500)));
        assert_eq!(p.style.space_before, Some(TextSpacing::Points(42)));
        assert_eq!(p.runs[0].style.bold, None);
        assert!(p.runs[1].line_break && p.runs[1].text == "\n");
        assert_eq!(p.runs[2].field_type.as_deref(), Some("slidenum"));
        assert_eq!(
            t.paragraphs[1].style.bullet,
            Some(BulletSpec::Char("•".into()))
        );
        let rendered = render_text_body_xml("a:txBody", &t, None)?;
        let root = parse(&format!(r#"<a:tc xmlns:a="{NS_DML}">{rendered}</a:tc>"#))?;
        let round = parse_text_body(root.a("txBody").unwrap(), SLIDE, &[], &BTreeMap::new())?;
        assert_eq!(t.props, round.props);
        assert_eq!(p.style, round.paragraphs[0].style);
        assert_eq!(p.runs[0].style, round.paragraphs[0].runs[0].style);
    }
    Ok(())
}

#[test]
fn color_fill_line_shadow_and_validation() -> Result<()> {
    use ColorTransform::*;
    let colors = [
        ColorSpec::Srgb(
            [1, 2, 255],
            vec![
                SatMod(10),
                LumOff(20),
                Tint(30),
                Shade(50),
                Alpha(60),
                LumMod(70),
                SatOff(-1),
            ],
        ),
        ColorSpec::Scheme("accent1".into(), vec![]),
        ColorSpec::Sys("window".into(), Some([255; 3]), vec![]),
        ColorSpec::Preset("red".into(), vec![]),
        ColorSpec::Hsl(9000, 31000, 70000, vec![]),
        ColorSpec::ScRgb(500, 1000, 2500, vec![]),
    ];
    let stops = colors
        .iter()
        .cloned()
        .enumerate()
        .map(|(i, c)| (i as i32 * 20000, c))
        .collect();
    for fill in [
        FillSpec::Gradient {
            stops,
            angle_60k: Some(5000),
            path: None,
        },
        FillSpec::Pattern {
            preset: "cross".into(),
            fg: Some(colors[1].clone()),
            bg: None,
        },
        FillSpec::Blip {
            rel_id: "img1".into(),
            crop: Some(CropRect {
                top: 500,
                ..Default::default()
            }),
        },
        FillSpec::None,
        FillSpec::Inherit,
    ] {
        let line = LineSpec {
            fill,
            width_emu: Some(12000),
            dash: Some("dash".into()),
            cap: Some("rnd".into()),
            head: Some(LineEndSpec {
                kind: "triangle".into(),
                length: Some("lg".into()),
                width: None,
            }),
            ..Default::default()
        };
        let pr = parse(&format!(
            r#"<p:spPr xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}">{}<a:effectLst><a:outerShdw blurRad="7" dist="12" dir="70">{}</a:outerShdw></a:effectLst></p:spPr>"#,
            render_line_xml(&line)?,
            render_color_xml(&colors[0])?
        ))?;
        assert_eq!(parse_line(pr.a("ln").unwrap()), line);
        assert_eq!(parse_shadow(&pr).unwrap().distance_emu, 12);
    }
    assert!(render_color_xml(&ColorSpec::Scheme("bad\0".into(), vec![])).is_err());
    Ok(())
}

#[test]
fn nested_group_projection_and_ungroup_preserve_z_order() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    slide(&mut w, "");
    let a = add_shape(&mut w, SLIDE, &shape(rect(0, 0, 20, 20)))?;
    let b = add_shape(&mut w, SLIDE, &shape(rect(80, 80, 20, 20)))?;
    let c = add_shape(&mut w, SLIDE, &shape(rect(50, 50, 20, 20)))?;
    let inner = group_shapes(&mut w, SLIDE, &[b, a])?;
    let outer = group_shapes(&mut w, SLIDE, &[inner, c])?;
    let x = Transform2D {
        rot_60k: 5_400_000,
        flip_h: true,
        ..rect(100, 200, 200, 300)
    };
    move_resize_rotate_shape(&mut w, SLIDE, outer, &x)?;
    let nodes = read(&w);
    let ShapeKind::Group {
        child_frame,
        children,
    } = &nodes[0].kind
    else {
        panic!()
    };
    let map = compose_group_affine(&Affine2D::identity(), &x, child_frame);
    let (px, py) = map.apply_point(10., 10.);
    assert!((px - 320.).abs() < 1e-8 && (py - 430.).abs() < 1e-8);
    let ShapeKind::Group {
        children: leaves, ..
    } = &children[0].kind
    else {
        panic!()
    };
    let expected = Transform2D {
        rot_60k: 5_400_000,
        flip_h: true,
        ..rect(300, 400, 40, 60)
    };
    assert_eq!(leaves[0].raw_xfrm, Some(rect(0, 0, 20, 20)));
    assert_eq!(leaves[0].effective_xfrm, Some(expected));
    assert_eq!(leaves[0].id, a);
    let mut text = TextBody::default();
    text.paragraphs.push(TextParagraph {
        runs: vec![TextRun {
            text: "안녕".into(),
            ..Default::default()
        }],
        ..Default::default()
    });
    set_shape_text(&mut w, SLIDE, a, &text)?;
    assert_eq!(ungroup_shapes(&mut w, SLIDE, outer)?, [inner, c]);
    assert_eq!(ungroup_shapes(&mut w, SLIDE, inner)?, [a, b]);
    assert_eq!(read(&w)[0].raw_xfrm, Some(expected));
    reorder_shape_z(&mut w, SLIDE, c, 0)?;
    let nodes = read(&w);
    assert_eq!(nodes.iter().map(|n| n.id).collect::<Vec<_>>(), [c, a, b]);
    assert_eq!(body(&nodes[1]).paragraphs[0].runs[0].text, "안녕");
    let xml = w.read_utf8(SLIDE)?;
    assert!(xml.contains("<p:grpSpPr/><p:sp>") && xml.contains("</p:sp><p:extLst/>"));
    let mut changed = nodes[1].clone();
    changed.name = "updated".into();
    let ShapeKind::Shape { fill, .. } = &mut changed.kind else {
        panic!()
    };
    *fill = FillSpec::Solid(ColorSpec::Preset("blue".into(), vec![]));
    update_shape(&mut w, SLIDE, &changed)?;
    assert_eq!(read(&w)[1].name, "updated");
    Ok(())
}

#[test]
fn connector_tracks_flips_rotation_and_detaches_nested_targets() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let a = add_shape(&mut w, SLIDE, &shape(rect(0, 0, 20, 20)))?;
    let b = add_shape(&mut w, SLIDE, &shape(rect(100, 100, 20, 20)))?;
    let c = add_shape(&mut w, SLIDE, &shape(rect(30, 30, 20, 20)))?;
    let mut link = shape(rect(10, 0, 90, 110));
    link.kind = ShapeKind::Connector {
        geom: None,
        line: Some(Box::new(LineSpec {
            tail: Some(LineEndSpec {
                kind: "arrow".into(),
                width: None,
                length: None,
            }),
            ..Default::default()
        })),
        start_cxn: Some((a, 0)),
        end_cxn: Some((b, 1)),
    };
    let link_id = add_connector(&mut w, SLIDE, &link)?;
    let moved = Transform2D {
        rot_60k: 5_400_000,
        flip_v: true,
        ..rect(200, 160, 60, 40)
    };
    assert_eq!(connection_site_point(&moved, 4), (210, 180));
    move_resize_rotate_shape(&mut w, SLIDE, a, &moved)?;
    let mut link = read(&w).pop().unwrap();
    assert_eq!(
        link.raw_xfrm,
        Some(Transform2D {
            flip_h: true,
            flip_v: true,
            ..rect(100, 110, 110, 70)
        })
    );
    let ShapeKind::Connector {
        line: Some(line), ..
    } = &mut link.kind
    else {
        panic!()
    };
    assert_eq!(line.tail.as_ref().unwrap().kind, "arrow");
    line.width_emu = Some(3000);
    update_connector(&mut w, SLIDE, &link)?;
    let group = group_shapes(&mut w, SLIDE, &[a, c])?;
    let outer = group_shapes(&mut w, SLIDE, &[group, b])?;
    assert_eq!(delete_shape(&mut w, SLIDE, outer)?, [outer, group, a, c, b]);
    let survivor = read(&w).pop().unwrap();
    assert_eq!(survivor.id, link_id);
    assert!(matches!(
        survivor.kind,
        ShapeKind::Connector {
            start_cxn: None,
            end_cxn: None,
            ..
        }
    ));
    Ok(())
}

#[test]
fn pictures_use_uri_for_svg_and_preserve_shared_media() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 4 5"/>"#;
    let image = b"GIF89a\x04\0\x05\0";
    let id = add_picture(&mut w, SLIDE, image, &rect(1, 2, 3, 4), Some("A & B"))?;
    let svg_id = w.ensure_rel(SLIDE, REL_IMAGE, "../media/custom.svg", false)?;
    w.stage("ppt/media/custom.svg", svg.as_slice());
    w.ensure_ct_default("svg", "image/svg+xml")?;
    let mut xml = w.read_utf8(SLIDE)?;
    let pos = xml.find("<a:blip ").unwrap();
    let end = pos + xml[pos..].find("/>").unwrap();
    xml.replace_range(end..end+2,&format!(r#"><a:extLst><a:ext uri="test"><customsvg:svgBlip xmlns:customsvg="{NS_SVG_BLIP}" r:embed="{svg_id}"/></a:ext></a:extLst></a:blip>"#));
    w.stage(SLIDE, xml);
    let nodes = read(&w);
    assert_eq!(nodes[0].alt_desc.as_deref(), Some("A & B"));
    let ShapeKind::Picture {
        svg_part_path,
        part_path,
        ..
    } = &nodes[0].kind
    else {
        panic!()
    };
    assert_eq!(svg_part_path.as_deref(), Some("ppt/media/custom.svg"));
    assert_eq!(w.read(part_path)?, image);
    let crop = CropRect {
        left: 1300,
        top: 900,
        right: 500,
        bottom: 0,
    };
    update_picture(&mut w, SLIDE, id, None, Some(&crop))?;
    update_picture(&mut w, SLIDE, id, Some(svg), None)?;
    let deck = saved(&deck, w);
    let w = WorkingParts::new(deck.package());
    let nodes = read(&w);
    let ShapeKind::Picture {
        part_path: new,
        crop: actual,
        svg_part_path,
        ..
    } = &nodes[0].kind
    else {
        panic!()
    };
    assert_eq!(actual, &Some(crop));
    assert!(svg_part_path.is_none());
    assert_eq!(w.read(new)?, svg);
    assert_eq!(w.read(part_path)?, image);
    assert!(w.read_utf8(overlay::CONTENT_TYPES)?.contains("image/gif"));
    Ok(())
}

#[test]
fn links_switch_targets_without_touching_sibling_runs() -> Result<()> {
    let deck = fixture();
    let mut w = WorkingParts::new(deck.package());
    let sibling = r#"<a:r><a:rPr b="1"/><a:t>두 번째</a:t></a:r>"#;
    let before = w
        .read_utf8(SLIDE)?
        .replacen("</a:r>", &format!("</a:r>{sibling}"), 1);
    w.stage(SLIDE, before);
    let ext = HyperlinkAction::External("https://example.org/?a=1&b=2".into());
    let jump = HyperlinkAction::SlideJump {
        rel_id: "ignored".into(),
        target_slide_id: 257,
    };
    let builtin = HyperlinkAction::Builtin("ppaction://hlinkshowjump?jump=nextslide".into());
    let initial = w.read_rels(SLIDE)?;
    for action in [Some(&ext), Some(&jump), Some(&builtin), None] {
        set_run_hyperlink(&mut w, SLIDE, 100000, 0, 0, action, |id| {
            assert_eq!(id, 257);
            Ok("ppt/slides/slide2.xml".into())
        })?;
        let nodes = read(&w);
        let link = body(&nodes[0]).paragraphs[0].runs[0].hyperlink.as_ref();
        if action == Some(&jump) {
            let Some(HyperlinkAction::SlideJump {
                rel_id,
                target_slide_id,
            }) = link
            else {
                panic!()
            };
            assert_eq!(*target_slide_id, 257);
            assert!(w
                .read_rels(SLIDE)?
                .iter()
                .any(|r| r.id == *rel_id && r.target == "slide2.xml" && !r.is_external()));
        } else {
            assert_eq!(link, action);
        }
        assert!(w.read_utf8(SLIDE)?.contains(sibling));
    }
    assert_eq!(w.read_rels(SLIDE)?, initial);
    for i in [0, 1] {
        set_run_hyperlink(&mut w, SLIDE, 100000, 0, i, Some(&ext), |_| unreachable!())?;
    }
    set_run_hyperlink(&mut w, SLIDE, 100000, 0, 0, None, |_| unreachable!())?;
    assert_eq!(
        body(&read(&w)[0]).paragraphs[0].runs[1].hyperlink,
        Some(ext)
    );
    Ok(())
}

#[test]
fn frames_style_references_background_and_nested_ids() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let chart = w.ensure_rel(SLIDE, REL_CHART, "../charts/chart2.xml", false)?;
    let mut content = String::from(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5"/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="800"/></p:nvSpPr><p:spPr/><p:style><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:lnRef idx="2"><a:prstClr val="red"/></a:lnRef></p:style></p:sp></p:grpSp>"#,
    );
    for (idx,(uri,inner)) in [
        ("drawingml/2006/table",String::new()),
        ("drawingml/2006/chart",format!(r#"<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="{chart}"/>"#)),
        ("drawingml/2006/diagram",r#"<d:relIds xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId4"/>"#.into()),
        ("presentationml/2006/ole",r#"<p:oleObj progId="Sheet"/>"#.into()),
        ("custom",String::new())
    ].into_iter().enumerate(){
        content+=&format!(r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{}"/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="4" cy="5"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/{uri}">{inner}</a:graphicData></a:graphic></p:graphicFrame>"#,idx+10);
    }
    slide(&mut w, &content);
    assert_eq!(next_shape_id(&parse(&w.read_utf8(SLIDE)?)?), 801);
    let new = rect(10, 20, 30, 40);
    move_resize_rotate_shape(&mut w, SLIDE, 11, &new)?;
    let nodes = read(&w);
    let ShapeKind::Group { children, .. } = &nodes[0].kind else {
        panic!()
    };
    assert!(matches!(
        children[0].kind,
        ShapeKind::Shape {
            fill: FillSpec::Solid(_),
            line: Some(_),
            ..
        }
    ));
    use GraphicFrameKind::*;
    assert!(matches!(nodes[1].kind, ShapeKind::GraphicFrame(Table(_))));
    assert!(
        matches!(&nodes[2].kind,ShapeKind::GraphicFrame(Chart(c)) if c.part_path=="ppt/charts/chart2.xml")
    );
    assert_eq!(nodes[2].raw_xfrm, Some(new));
    assert!(
        matches!(&nodes[3].kind,ShapeKind::GraphicFrame(SmartArt{rel_ids,..}) if rel_ids==&["rId4"])
    );
    assert!(
        matches!(&nodes[4].kind,ShapeKind::GraphicFrame(Ole(o)) if o.prog_id.as_deref()==Some("Sheet"))
    );
    assert!(matches!(
        nodes[5].kind,
        ShapeKind::GraphicFrame(Unknown { .. })
    ));
    let original = w.read_utf8(SLIDE)?;
    set_slide_background(&mut w, SLIDE, &FillSpec::None)?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(xml.contains("<p:bg><p:bgPr><a:noFill/></p:bgPr></p:bg><p:spTree>"));
    set_slide_background(&mut w, SLIDE, &FillSpec::Inherit)?;
    assert_eq!(original, w.read_utf8(SLIDE)?);
    Ok(())
}

#[test]
fn nonuniform_group_maps_rotated_axes_and_nonzero_child_origin() {
    let group = Transform2D {
        flip_h: true,
        rot_60k: 5_400_000,
        ..rect(100, 200, 200, 300)
    };
    let frame = GroupChildFrame {
        ch_off_x: 20,
        ch_off_y: 30,
        ch_ext_cx: 100,
        ch_ext_cy: 100,
    };
    let child = Transform2D {
        rot_60k: 5_400_000,
        ..rect(20, 30, 20, 10)
    };
    let projected = effective_child_xfrm(&group, &frame, &child);
    assert_eq!(
        projected,
        Transform2D {
            flip_h: true,
            ..rect(305, 420, 60, 20)
        }
    );
    let map = Affine2D::from_shape_xfrm(&child).then(&compose_group_affine(
        &Affine2D::identity(),
        &group,
        &frame,
    ));
    for (x, y) in [(0., 0.), (20., 10.)] {
        let (px, py) = map.apply_point(x, y);
        let (qx, qy) = Affine2D::from_shape_xfrm(&projected).apply_point(x * 3., y * 2.);
        assert!((px - qx).abs() < 1e-8 && (py - qy).abs() < 1e-8);
    }
    let zero = compose_group_affine(&Affine2D::identity(), &group, &GroupChildFrame::default());
    assert!(zero.a.is_finite() && zero.d.is_finite());
}

#[test]
fn editing_metadata_keeps_unknown_properties_and_link_extensions() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let list = r#"<a:lstStyle><local:entry/></a:lstStyle>"#;
    slide(
        &mut w,
        &format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="old"/><p:nvPr><p:ph idx="0" sz="half"/></p:nvPr></p:nvSpPr><p:spPr keep="true"/><p:style><a:fillRef idx="1"><a:prstClr val="red"/></a:fillRef></p:style><p:txBody xmlns:local="urn:local"><a:bodyPr/>{list}<a:p><a:r><a:rPr><a:hlinkClick action="ppaction://foo" tooltip="keep"><a:extLst/></a:hlinkClick></a:rPr><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>"#
        ),
    );
    let before = w.read_utf8(SLIDE)?;
    let mut node = read(&w).remove(0);
    node.name = "new".into();
    update_shape(&mut w, SLIDE, &node)?;
    assert_eq!(w.read_utf8(SLIDE)?, before.replace("old", "new"));
    set_run_hyperlink(
        &mut w,
        SLIDE,
        2,
        0,
        0,
        Some(&HyperlinkAction::External("https://example.org".into())),
        |_| unreachable!(),
    )?;
    let updated = w.read_utf8(SLIDE)?;
    assert!(
        updated.contains(r#"tooltip="keep""#) && updated.contains("<a:extLst/></a:hlinkClick>")
    );
    set_shape_text(&mut w, SLIDE, 2, body(&node))?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(xml.contains(list) && xml.contains(r#"xmlns:local="urn:local""#));
    Ok(())
}

#[test]
fn master_layout_shapes_keep_their_media_owner() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let m = &deck.masters()[0].part_path;
    let l = deck.slides()[0].layout_part.as_ref().unwrap();
    for owner in [m, l] {
        add_picture(
            &mut w,
            owner,
            b"GIF89a\x04\0\x05\0",
            &rect(1, 2, 3, 4),
            None,
        )?;
    }
    let d = saved(&deck, w);
    let decorations = d.master_layout_shapes(256)?;
    assert_eq!(decorations.len(), 2);
    for (i, owner) in [m, l].into_iter().enumerate() {
        assert_eq!(&decorations[i].owner_part, owner);
        assert!(
            matches!(&decorations[i].shape.kind,ShapeKind::Picture{part_path,..} if part_path==&format!("ppt/media/image{}.gif",i+1))
        );
    }
    let mut w = WorkingParts::new(d.package());
    w.stage(
        SLIDE,
        w.read_utf8(SLIDE)?
            .replace("<p:sld ", r#"<p:sld showMasterSp="0" "#),
    );
    assert!(saved(&d, w).master_layout_shapes(256)?.is_empty());
    Ok(())
}

#[test]
fn alternate_content_moves_whole_or_preserves_siblings_and_bindings() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let sp = |id| {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5" cy="5"/></a:xfrm></p:spPr><u:extra v:attr="yes"/></p:sp>"#
        )
    };
    let wrapper = |body: String| {
        format!(
            r#"<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:u="urn:outer"><mc:Choice Requires="p" xmlns:v="urn:inner">{body}</mc:Choice><mc:Fallback><u:original/></mc:Fallback></mc:AlternateContent>"#
        )
    };
    let one = wrapper(sp(2));
    let many = wrapper(sp(3) + &sp(4));
    slide(&mut w, &(one.clone() + &many));
    reorder_shape_z(&mut w, SLIDE, 2, 2)?;
    assert!(w.read_utf8(SLIDE)?.contains(&(many.clone() + &one)));
    reorder_shape_z(&mut w, SLIDE, 3, 2)?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(xml.contains(&wrapper(sp(4))));
    let root = parse(&xml)?;
    let tree = root.p("cSld").unwrap().p("spTree").unwrap();
    let moved = tree.children.iter().rfind(|n| n.is(NS_PML, "sp")).unwrap();
    assert_eq!(
        moved
            .child("urn:outer", "extra")
            .unwrap()
            .attr_ns("urn:inner", "attr"),
        Some("yes")
    );
    delete_shape(&mut w, SLIDE, 2)?;
    assert_eq!(w.read_utf8(SLIDE)?.matches("u:original").count(), 1);
    slide(&mut w, &(one.clone() + &many));
    group_shapes(&mut w, SLIDE, &[2, 3])?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(xml.contains(&one) && xml.contains(&wrapper(sp(4))));
    let group = read(&w).remove(0);
    let ShapeKind::Group { children, .. } = group.kind else {
        panic!()
    };
    assert_eq!(children.len(), 2);
    let moved = &xml[children[1].xml_span.start..children[1].xml_span.end];
    assert!(moved.contains(r#"xmlns:u="urn:outer""#) && moved.contains(r#"xmlns:v="urn:inner""#));
    slide(&mut w, &many);
    delete_shape(&mut w, SLIDE, 4)?;
    assert!(w.read_utf8(SLIDE)?.contains(&wrapper(sp(3))));
    Ok(())
}

#[test]
fn delete_shape_removes_only_unshared_media() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let id = add_picture(
        &mut w,
        SLIDE,
        b"GIF89a\x04\0\x05\0",
        &rect(1, 2, 3, 4),
        None,
    )?;
    let xml = w.read_utf8(SLIDE)?;
    let node = read(&w).remove(0);
    let ShapeKind::Picture {
        part_path, rel_id, ..
    } = node.kind
    else {
        panic!()
    };
    let copy = xml[node.xml_span.start..node.xml_span.end].replace(r#"id="2""#, r#"id="3""#);
    w.stage(SLIDE, xml.replace("</p:spTree>", &(copy + "</p:spTree>")));
    delete_shape(&mut w, SLIDE, id)?;
    assert!(w.has_part(&part_path));
    assert!(w.read_rels(SLIDE)?.iter().any(|r| r.id == rel_id));
    delete_shape(&mut w, SLIDE, 3)?;
    assert!(!w.has_part(&part_path));
    assert!(!w.read_rels(SLIDE)?.iter().any(|r| r.id == rel_id));
    Ok(())
}

#[test]
fn unsupported_charts_and_smartart_stay_discoverable() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    let diagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    let mut frames = String::new();
    for (id, uri, kind) in [
        (2, c, REL_CHART),
        (
            3,
            NS_CHART_EX,
            "http://schemas.microsoft.com/office/2014/relationships/chartEx",
        ),
    ] {
        let path = format!("ppt/charts/chart{id}.xml");
        let rid = w.ensure_rel(SLIDE, kind, &format!("/{path}"), false)?;
        w.stage(&path,format!(r#"<x:chartSpace xmlns:x="{uri}"><x:chart><x:plotArea><x:radarChart/></x:plotArea></x:chart></x:chartSpace>"#));
        let frame = format!(
            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id}"/></p:nvGraphicFramePr><a:graphic><a:graphicData uri="{uri}"><x:chart xmlns:x="{uri}" r:id="{rid}"/></a:graphicData></a:graphic></p:graphicFrame>"#
        );
        if id == 3 {
            frames += &format!(
                r#"<mc:AlternateContent xmlns:mc="{NS_MC}"><mc:Choice Requires="cx" xmlns:cx="{uri}">{frame}</mc:Choice><mc:Fallback/></mc:AlternateContent>"#
            );
        } else {
            frames += &frame;
        }
    }
    w.ensure_rel(
        SLIDE,
        "urn:x/diagramDrawing",
        "../diagrams/drawing1.xml",
        false,
    )?;
    let drawing = w.ensure_rel(
        SLIDE,
        "urn:x/diagramDrawing",
        "../diagrams/drawing2.xml",
        false,
    )?;
    let dm = w.ensure_rel(SLIDE, "urn:x/diagramData", "../diagrams/data1.xml", false)?;
    w.stage("ppt/diagrams/data1.xml",format!(r#"<dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="{drawing}"/>"#));
    frames += &format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4"/></p:nvGraphicFramePr><a:graphic><a:graphicData uri="{diagram}"><d:relIds xmlns:d="{diagram}" r:dm="{dm}"/></a:graphicData></a:graphic></p:graphicFrame>"#
    );
    slide(&mut w, &frames);
    let saved = saved(&deck, w);
    let nodes = saved.shapes(256)?;
    let mut w = WorkingParts::new(saved.package());
    w.stage("ppt/diagrams/drawing1.xml", "<drawing/>");
    w.stage("ppt/diagrams/drawing2.xml", "<drawing/>");
    delete_shape(&mut w, SLIDE, 4)?;
    assert!(w.has_part("ppt/diagrams/drawing1.xml"));
    assert!(!w.has_part("ppt/diagrams/drawing2.xml"));
    assert!(!w.has_part("ppt/diagrams/data1.xml"));
    for (node, raw) in nodes[..2].iter().zip(["radarChart", "chartEx"]) {
        assert!(
            matches!(&node.kind,ShapeKind::GraphicFrame(GraphicFrameKind::Chart(c)) if c.kind==ChartKind::Unsupported && c.raw_family.as_deref()==Some(raw))
        );
    }
    assert!(
        matches!(&nodes[2].kind,ShapeKind::GraphicFrame(GraphicFrameKind::SmartArt{fallback_drawing:Some(path),..}) if path=="ppt/diagrams/drawing2.xml")
    );
    Ok(())
}

#[test]
fn group_fill_and_overflow_shape_id() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    slide(
        &mut w,
        r#"<p:sp><p:nvSpPr><p:cNvPr id="4294967295"/></p:nvSpPr><p:spPr><a:grpFill/></p:spPr><p:style><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></p:style></p:sp>"#,
    );
    assert!(matches!(
        read(&w)[0].kind,
        ShapeKind::Shape {
            fill: FillSpec::Inherit,
            ..
        }
    ));
    assert_eq!(add_shape(&mut w, SLIDE, &shape(rect(0, 0, 2, 2)))?, 2);
    Ok(())
}
#[test]
fn custom_geometry_keeps_guides_text_rect_and_path_attributes() -> Result<()> {
    let deck = fixture();
    let mut w = WorkingParts::new(deck.package());
    let geom = ShapeGeom::Custom {
        av_lst: vec![GeomGuide {
            name: "adj".into(),
            fmla: "val 500".into(),
        }],
        gd_lst: vec![GeomGuide {
            name: "x1".into(),
            fmla: "*/ w adj 1000".into(),
        }],
        text_rect: Some(CustomTextRect {
            l: "l".into(),
            t: "t".into(),
            r: "x1".into(),
            b: "b".into(),
        }),
        paths: vec![CustomPath {
            w: Some(100),
            h: Some(50),
            fill: Some("none".into()),
            stroke: Some(false),
            xml_cmds:
                r#"<a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="50"/></a:lnTo>"#
                    .into(),
        }],
    };
    let mut s = shape(rect(0, 0, 2, 2));
    let ShapeKind::Shape { geom: g, .. } = &mut s.kind else {
        panic!("expected shape")
    };
    *g = Some(geom.clone());
    let id = add_shape(&mut w, SLIDE, &s)?;
    let node = read(&w).into_iter().find(|n| n.id == id).unwrap();
    assert!(matches!(&node.kind, ShapeKind::Shape { geom: Some(g), .. } if *g == geom));
    Ok(())
}
