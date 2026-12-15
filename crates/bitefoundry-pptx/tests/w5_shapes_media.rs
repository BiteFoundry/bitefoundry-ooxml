//! Stage 1C O5-ShapesMedia: style references, locks, group fill, effects,
//! SVG pictures, picture effects, audio/video, SmartArt, OLE previews, ink,
//! connection sites, rotated groups, background references and media sniffing.
use bitefoundry_pptx::{media::*, shapes::*, xml_util::*, *};
use std::collections::BTreeMap;

const SLIDE: &str = "ppt/slides/slide1.xml";
const PNG: &[u8] = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR\0\0\0\x04\0\0\0\x05\x08\x06\0\0\0";
const PNG2: &[u8] = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR\0\0\0\x08\0\0\0\x09\x08\x06\0\0\0";
const SVG: &[u8] = br#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 4 5"/>"#;

fn saved(deck: &PptxDeck, w: WorkingParts<'_>) -> PptxDeck {
    let (patch, _) = w.into_patch_and_replay(false).unwrap();
    PptxDeck::from_bytes(
        deck.save_patched_to_bytes(&patch).unwrap(),
        Default::default(),
    )
    .unwrap()
}
fn edited(deck: &PptxDeck, edits: &[PptxEdit]) -> Result<PptxDeck> {
    let (patch, _) = deck.apply_edits(edits, &EditOptions::default())?;
    PptxDeck::from_bytes(deck.save_patched_to_bytes(&patch)?, Default::default())
}
fn read(w: &WorkingParts<'_>) -> Vec<ShapeNode> {
    read_shapes(w, SLIDE, &Inheritance::default(), &BTreeMap::new()).unwrap()
}
fn slide(w: &mut WorkingParts<'_>, content: &str) {
    w.stage(SLIDE, format!(r#"<p:sld xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{content}</p:spTree></p:cSld></p:sld>"#));
}
fn deck_with(content: &str) -> PptxDeck {
    let deck = PptxDeck::blank().unwrap();
    let mut w = WorkingParts::new(deck.package());
    slide(&mut w, content);
    saved(&deck, w)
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
fn sp(id: u32, x: Transform2D, inner: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="S{id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="{}"><a:off x="{}" y="{}"/><a:ext cx="{}" cy="{}"/></a:xfrm>{inner}</p:spPr></p:sp>"#,
        x.rot_60k, x.off_x, x.off_y, x.ext_cx, x.ext_cy
    )
}
fn srgb(hex: u32) -> ColorSpec {
    ColorSpec::Srgb([(hex >> 16) as u8, (hex >> 8) as u8, hex as u8], vec![])
}
fn slide_id(deck: &PptxDeck) -> u32 {
    deck.slides()[0].slide_id
}
fn xml(deck: &PptxDeck, part: &str) -> String {
    deck.package().read_part_xml_utf8(part).unwrap()
}

#[test]
fn style_refs_resolve_the_theme_matrix_and_update_keeps_them_implicit() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let theme = w.read_utf8("ppt/theme/theme1.xml")?;
    let (start, end) = (
        theme.find("<a:fmtScheme").unwrap(),
        theme.find("</a:fmtScheme>").unwrap(),
    );
    let fmt = r#"<a:fmtScheme name="T"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:srgbClr val="123456"/></a:solidFill><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="50000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000"/></a:gradFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="40000" dist="20000" dir="5400000"><a:schemeClr val="phClr"/></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>"#;
    w.stage(
        "ppt/theme/theme1.xml",
        format!("{}{fmt}{}", &theme[..start], &theme[end..]),
    );
    let style = r#"<p:style><a:lnRef idx="2"><a:schemeClr val="accent2"/></a:lnRef><a:fillRef idx="3"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="2"><a:srgbClr val="000000"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>"#;
    let shape = sp(
        2,
        rect(0, 0, 10, 10),
        r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
    )
    .replace("</p:spPr>", &format!("</p:spPr>{style}"));
    slide(&mut w, &shape);
    let deck = saved(&deck, w);
    let id = slide_id(&deck);
    let node = deck.shapes(id)?.remove(0);
    let style = node.style.clone().unwrap();
    assert_eq!(style.font_ref.idx, FontCollection::Minor);
    assert_eq!(
        style.font_ref.color,
        Some(ColorSpec::Scheme("lt1".into(), vec![]))
    );
    assert_eq!(
        (style.fill_ref.idx, style.ln_ref.idx, style.effect_ref.idx),
        (3, 2, 2)
    );
    let ShapeKind::Shape {
        fill,
        line,
        effects,
        ..
    } = &node.kind
    else {
        panic!()
    };
    let FillSpec::Gradient { stops, .. } = fill else {
        panic!("{fill:?}")
    };
    assert!(matches!(&stops[0].1, ColorSpec::Scheme(k, _) if k == "accent1"));
    let line = line.as_deref().unwrap();
    assert_eq!(line.width_emu, Some(12700));
    assert_eq!(
        line.fill,
        FillSpec::Solid(ColorSpec::Scheme("accent2".into(), vec![]))
    );
    assert_eq!(effects.outer_shadow.as_ref().unwrap().color, srgb(0));
    // The resolved values compare equal on update, so nothing is written out.
    let before = xml(&deck, SLIDE);
    let deck = edited(
        &deck,
        &[PptxEdit::UpdateShape {
            slide_id: id,
            shape: Box::new(node),
        }],
    )?;
    assert_eq!(xml(&deck, SLIDE), before);
    Ok(())
}

#[test]
fn shape_locks_read_and_set_per_shape_kind() -> Result<()> {
    let connector = r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="3" name="C"/><p:cNvCxnSpPr><a:stCxn id="2" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp>"#;
    let shape = sp(2, rect(0, 0, 10, 10), "").replace(
        "<p:cNvSpPr/>",
        r#"<p:cNvSpPr><a:spLocks noGrp="1" noMove="1"/></p:cNvSpPr>"#,
    );
    let deck = deck_with(&(shape + connector));
    let id = slide_id(&deck);
    let nodes = deck.shapes(id)?;
    assert!(nodes[0].locks.no_move && !nodes[0].locks.no_rot);
    assert_eq!(nodes[1].locks, ShapeLock::default());
    let lock = ShapeLock {
        no_resize: true,
        no_rot: true,
        ..Default::default()
    };
    let deck = edited(
        &deck,
        &[
            PptxEdit::SetShapeLock {
                slide_id: id,
                shape_id: 2,
                lock,
            },
            PptxEdit::SetShapeLock {
                slide_id: id,
                shape_id: 3,
                lock: ShapeLock {
                    no_select: true,
                    ..Default::default()
                },
            },
        ],
    )?;
    let x = xml(&deck, SLIDE);
    assert!(
        x.contains(r#"<a:spLocks noGrp="1" noResize="1" noRot="1"/>"#),
        "{x}"
    );
    assert!(x.contains(r#"<p:cNvCxnSpPr><a:cxnSpLocks noSelect="1"/><a:stCxn id="2" idx="0"/>"#));
    let nodes = deck.shapes(id)?;
    assert_eq!(nodes[0].locks, lock);
    assert!(nodes[1].locks.no_select);
    Ok(())
}

#[test]
fn grp_fill_takes_the_nearest_group_fill() -> Result<()> {
    let child = sp(4, rect(0, 0, 5, 5), "<a:grpFill/>");
    let inner = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="G2"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:grpFill/></p:grpSpPr>{child}</p:grpSp>"#
    );
    let outer = format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></p:grpSpPr>{inner}{}</p:grpSp>"#,
        sp(5, rect(0, 0, 5, 5), "<a:grpFill/>")
    );
    let deck = deck_with(&outer);
    let nodes = deck.shapes(slide_id(&deck))?;
    let ShapeKind::Group { children, .. } = &nodes[0].kind else {
        panic!()
    };
    let ShapeKind::Group { children: deep, .. } = &children[0].kind else {
        panic!()
    };
    for s in [&deep[0], &children[1]] {
        assert!(
            matches!(&s.kind, ShapeKind::Shape { fill, .. } if *fill == FillSpec::Solid(srgb(0xFF0000)))
        );
    }
    // Unchanged, the inherited fill stays a:grpFill.
    let before = xml(&deck, SLIDE);
    let deck = edited(
        &deck,
        &[PptxEdit::UpdateShape {
            slide_id: slide_id(&deck),
            shape: Box::new(deep[0].clone()),
        }],
    )?;
    assert_eq!(xml(&deck, SLIDE), before);
    Ok(())
}

#[test]
fn effects_serialize_on_add_and_update_only_changed_children() -> Result<()> {
    let shadow = r#"<a:outerShdw blurRad="1" dist="2" dir="3" algn="bl"><a:srgbClr val="000000"/></a:outerShdw>"#;
    let deck = deck_with(&sp(
        2,
        rect(0, 0, 10, 10),
        &format!(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst><a:blur rad="5"/>{shadow}</a:effectLst>"#
        ),
    ));
    let id = slide_id(&deck);
    let mut node = deck.shapes(id)?.remove(0);
    let ShapeKind::Shape { effects, .. } = &mut node.kind else {
        panic!()
    };
    assert_eq!(effects.outer_shadow.as_ref().unwrap().blur_emu, 1);
    effects.glow = Some(GlowSpec {
        color: srgb(0x00FF00),
        radius_emu: 63500,
    });
    effects.soft_edge_emu = Some(12700);
    let mut added = node.clone();
    added.id = 0;
    let deck = edited(
        &deck,
        &[
            PptxEdit::UpdateShape {
                slide_id: id,
                shape: Box::new(node.clone()),
            },
            PptxEdit::AddShape {
                slide_id: id,
                shape: Box::new(added),
            },
        ],
    )?;
    let x = xml(&deck, SLIDE);
    assert!(x.contains(&format!(r#"<a:effectLst><a:blur rad="5"/><a:glow rad="63500"><a:srgbClr val="00FF00"/></a:glow>{shadow}<a:softEdge rad="12700"/></a:effectLst>"#)), "{x}");
    let nodes = deck.shapes(id)?;
    assert_eq!(nodes[0].kind, node.kind);
    let (ShapeKind::Shape { effects: a, .. }, ShapeKind::Shape { effects: b, .. }) =
        (&nodes[0].kind, &nodes[1].kind)
    else {
        panic!()
    };
    assert_eq!(a, b);
    Ok(())
}

#[test]
fn svg_pictures_store_png_fallback_and_svg_blip_extension() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let id = slide_id(&deck);
    let effects = PictureEffects {
        alpha_mod_fix: Some(60000),
        ..Default::default()
    };
    let deck = edited(
        &deck,
        &[PptxEdit::AddPicture {
            slide_id: id,
            bytes: PNG.to_vec(),
            svg_bytes: Some(SVG.to_vec()),
            xfrm: rect(1, 2, 3, 4),
            alt_title: Some("Logo".into()),
            alt_desc: Some("A & B".into()),
            crop: None,
            effects: effects.clone(),
        }],
    )?;
    let x = xml(&deck, SLIDE);
    assert!(x.contains(r#"<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="#));
    let nodes = deck.shapes(id)?;
    let pic = nodes.last().unwrap();
    assert_eq!(
        (pic.alt_title.as_deref(), pic.alt_desc.as_deref()),
        (Some("Logo"), Some("A & B"))
    );
    let ShapeKind::Picture {
        part_path,
        svg_part_path: Some(svg),
        effects: read,
        ..
    } = &pic.kind
    else {
        panic!()
    };
    assert!(part_path.ends_with(".png") && svg.ends_with(".svg"));
    assert_eq!(deck.package().read_part(svg)?, SVG);
    assert_eq!(read, &effects);
    assert!(xml(&deck, "[Content_Types].xml").contains("image/svg+xml"));
    Ok(())
}

#[test]
fn update_picture_sets_alt_crop_effects_and_collects_replaced_media() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let id = slide_id(&deck);
    let add = PptxEdit::AddPicture {
        slide_id: id,
        bytes: PNG.to_vec(),
        svg_bytes: Some(SVG.to_vec()),
        xfrm: rect(1, 2, 3, 4),
        alt_title: None,
        alt_desc: Some("old".into()),
        crop: None,
        effects: PictureEffects::default(),
    };
    let deck = edited(&deck, &[add])?;
    let pic = deck.shapes(id)?.pop().unwrap();
    let ShapeKind::Picture {
        part_path: old_png,
        svg_part_path: Some(old_svg),
        ..
    } = pic.kind.clone()
    else {
        panic!()
    };
    let crop = CropRect {
        left: 1000,
        top: 2000,
        right: 3000,
        bottom: 0,
    };
    let effects = PictureEffects {
        alpha_mod_fix: Some(50000),
        lum_bright: Some(20000),
        lum_contrast: Some(-10000),
        grayscale: true,
        duotone: Some((srgb(0), srgb(0xFFFFFF))),
        fill_rect: Some(CropRect::default()),
        ..Default::default()
    };
    let update = |bytes: Option<&[u8]>, svg: Option<&[u8]>| PptxEdit::UpdatePicture {
        slide_id: id,
        shape_id: pic.id,
        bytes: bytes.map(<[u8]>::to_vec),
        svg_bytes: svg.map(<[u8]>::to_vec),
        crop: Some(crop),
        alt_title: Some("Title".into()),
        alt_desc: Some(String::new()),
        effects: Some(effects.clone()),
    };
    let deck = edited(&deck, &[update(None, None)])?;
    let node = deck.shapes(id)?.pop().unwrap();
    assert_eq!(
        (node.alt_title.as_deref(), node.alt_desc.as_deref()),
        (Some("Title"), None)
    );
    let ShapeKind::Picture {
        crop: c,
        effects: e,
        svg_part_path,
        ..
    } = &node.kind
    else {
        panic!()
    };
    assert_eq!((c, e), (&Some(crop), &effects));
    assert_eq!(svg_part_path.as_ref(), Some(&old_svg));
    // New raster bytes drop the stale SVG; both old parts lose their last reference.
    let deck = edited(&deck, &[update(Some(PNG2), None)])?;
    let ShapeKind::Picture {
        part_path,
        svg_part_path,
        effects: e,
        ..
    } = deck.shapes(id)?.pop().unwrap().kind
    else {
        panic!()
    };
    assert_eq!(deck.package().read_part(&part_path)?, PNG2);
    assert_eq!((svg_part_path, e), (None, effects.clone()));
    assert!(deck.package().read_part(&old_png).is_err());
    assert!(deck.package().read_part(&old_svg).is_err());
    // An SVG alone keeps the raster and adds the extension again.
    let deck = edited(&deck, &[update(None, Some(SVG))])?;
    let ShapeKind::Picture {
        part_path: same,
        svg_part_path: Some(_),
        ..
    } = deck.shapes(id)?.pop().unwrap().kind
    else {
        panic!()
    };
    assert_eq!(same, part_path);
    Ok(())
}

#[test]
fn audio_and_video_round_trip_with_poster_and_both_relationships() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let id = slide_id(&deck);
    let mp4 = b"\0\0\0\x18ftypisom\0\0\x02\0isomiso2".to_vec();
    let mp3 = b"ID3\x04\0\0\0\0\0\0".to_vec();
    let media = |kind, bytes, mime: Option<&str>, name: Option<&str>| PptxEdit::AddMedia {
        slide_id: id,
        xfrm: rect(10, 20, 300, 200),
        media: MediaInput {
            kind,
            bytes,
            mime: mime.map(Into::into),
            poster: PNG.to_vec(),
            name: name.map(Into::into),
        },
    };
    let deck = edited(
        &deck,
        &[
            media(MediaKind::Video, mp4.clone(), None, Some("clip.mp4")),
            media(MediaKind::Audio, mp3.clone(), Some("audio/mpeg"), None),
        ],
    )?;
    let x = xml(&deck, SLIDE);
    assert!(x.contains(r#"<a:videoFile r:link="#) && x.contains(r#"<a:audioFile r:link="#));
    assert!(x.contains("<p14:media "));
    let rels = xml(&deck, "ppt/slides/_rels/slide1.xml.rels");
    for t in ["/video", "/audio", "/2007/relationships/media"] {
        assert!(
            rels.contains(&format!(r#"{t}" Target="../media/media"#)) || rels.contains(t),
            "{t}"
        );
    }
    let nodes = deck.shapes(id)?;
    let found: Vec<_> = nodes
        .iter()
        .filter_map(|n| match &n.kind {
            ShapeKind::Picture {
                media: Some(m),
                part_path,
                ..
            } => Some((m.clone(), part_path.clone())),
            _ => None,
        })
        .collect();
    let [(video, poster), (audio, _)] = &found[..] else {
        panic!("{found:?}")
    };
    assert_eq!(video.kind, MediaKind::Video);
    assert_eq!(video.mime.as_deref(), Some("video/mp4"));
    assert_eq!(video.name.as_deref(), Some("clip.mp4"));
    assert_eq!(video.poster_part_path.as_ref(), Some(poster));
    assert_eq!(
        deck.package()
            .read_part(video.media_part_path.as_ref().unwrap())?,
        mp4
    );
    assert_eq!(audio.kind, MediaKind::Audio);
    assert_eq!(audio.mime.as_deref(), Some("audio/mpeg"));
    assert!(audio.media_part_path.as_ref().unwrap().ends_with(".mp3"));
    Ok(())
}

const DATA: &str = "ppt/diagrams/data1.xml";
const DRAWING: &str = "ppt/diagrams/drawing1.xml";

fn smart_art() -> PptxDeck {
    let deck = PptxDeck::blank().unwrap();
    let mut w = WorkingParts::new(deck.package());
    let dm = w
        .ensure_rel(
            SLIDE,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData",
            "../diagrams/data1.xml",
            false,
        )
        .unwrap();
    w.ensure_rel(
        SLIDE,
        "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing",
        "../diagrams/drawing1.xml",
        false,
    )
    .unwrap();
    let dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    w.stage(DATA, format!(r#"<dgm:dataModel xmlns:dgm="{dgm}" xmlns:a="{NS_DML}"><dgm:ptLst><dgm:pt modelId="doc" type="doc"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></dgm:t></dgm:pt><dgm:pt modelId="A"><dgm:prSet phldrT="[Text]"/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR" b="1"/><a:t>Alpha</a:t></a:r></a:p></dgm:t></dgm:pt><dgm:pt modelId="B"><dgm:prSet/><dgm:spPr/></dgm:pt><dgm:pt modelId="PA" type="pres"><dgm:prSet presAssocID="A" presName="node"/><dgm:spPr/></dgm:pt><dgm:pt modelId="PB" type="pres"><dgm:prSet presAssocID="B" presName="node"/><dgm:spPr/></dgm:pt></dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="c1" srcId="doc" destId="A" srcOrd="0" destOrd="0"/><dgm:cxn modelId="c2" srcId="A" destId="B" srcOrd="0" destOrd="0"/></dgm:cxnLst></dgm:dataModel>"#));
    let dsp = |id: &str, text: &str, x: i64| {
        format!(
            r#"<dsp:sp modelId="{id}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="100" cy="50"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ko-KR"/><a:t>{text}</a:t></a:r></a:p></dsp:txBody></dsp:sp>"#
        )
    };
    w.stage(DRAWING, format!(r#"<dsp:drawing xmlns:dsp="{NS_DSP}" xmlns:a="{NS_DML}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>{}{}</dsp:spTree></dsp:drawing>"#, dsp("PA", "Alpha", 0), dsp("PB", "", 200)));
    slide(
        &mut w,
        &format!(
            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="1000" y="2000"/><a:ext cx="300" cy="50"/></p:xfrm><a:graphic><a:graphicData uri="{dgm}"><dgm:relIds xmlns:dgm="{dgm}" r:dm="{dm}" r:lo="" r:qs="" r:cs=""/></a:graphicData></a:graphic></p:graphicFrame>"#
        ),
    );
    saved(&deck, w)
}

fn smart_art_kind(deck: &PptxDeck) -> (Vec<SmartArtNode>, Vec<ShapeNode>) {
    let nodes = deck.shapes(slide_id(deck)).unwrap();
    let ShapeKind::GraphicFrame(GraphicFrameKind::SmartArt {
        nodes,
        fallback_shapes,
        fallback_drawing,
        ..
    }) = &nodes[0].kind
    else {
        panic!()
    };
    assert_eq!(fallback_drawing.as_deref(), Some(DRAWING));
    (nodes.clone(), fallback_shapes.clone())
}
fn shape_text(s: &ShapeNode) -> String {
    let ShapeKind::Shape { text: Some(t), .. } = &s.kind else {
        panic!()
    };
    t.paragraphs
        .iter()
        .map(|p| p.runs.iter().map(|r| r.text.as_str()).collect::<String>())
        .collect::<Vec<_>>()
        .join("\n")
}

#[test]
fn smart_art_reads_drawing_shapes_and_edits_both_parts() -> Result<()> {
    let deck = smart_art();
    let (nodes, shapes) = smart_art_kind(&deck);
    assert_eq!(
        nodes,
        vec![
            SmartArtNode {
                model_id: "A".into(),
                parent_id: Some("doc".into()),
                text: "Alpha".into(),
            },
            SmartArtNode {
                model_id: "B".into(),
                parent_id: Some("A".into()),
                text: String::new(),
            },
        ]
    );
    assert_eq!(shapes.len(), 2);
    assert_eq!(shapes[1].effective_xfrm, Some(rect(1200, 2000, 100, 50)));
    assert!(matches!(
        &shapes[0].kind,
        ShapeKind::Shape {
            fill: FillSpec::Solid(_),
            ..
        }
    ));
    assert_eq!(shape_text(&shapes[0]), "Alpha");
    let span = shapes[0].xml_span;
    assert!(xml(&deck, DRAWING)[span.start..span.end].starts_with(r#"<dsp:sp modelId="PA">"#));
    let id = slide_id(&deck);
    let set = |model: &str, text: &str| PptxEdit::UpdateSmartArtText {
        slide_id: id,
        shape_id: 2,
        model_id: model.into(),
        text: text.into(),
    };
    let deck = edited(&deck, &[set("A", "첫째 & one\nsecond"), set("B", "Beta")])?;
    let (nodes, shapes) = smart_art_kind(&deck);
    assert_eq!(nodes[0].text, "첫째 & one\nsecond");
    assert_eq!(nodes[1].text, "Beta");
    assert_eq!(shape_text(&shapes[0]), "첫째 & one\nsecond");
    assert_eq!(shape_text(&shapes[1]), "Beta");
    // The first run's formatting carries over to every line.
    assert_eq!(
        xml(&deck, DATA)
            .matches(r#"<a:rPr lang="ko-KR" b="1"/>"#)
            .count(),
        2
    );
    assert!(edited(&deck, &[set("missing", "x")]).is_err());
    Ok(())
}

#[test]
fn ole_objects_expose_their_preview_picture() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let img = w.ensure_rel(SLIDE, REL_IMAGE, "../media/image9.png", false)?;
    w.stage("ppt/media/image9.png", PNG);
    let pic = format!(
        r#"<p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{img}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#
    );
    let frame = |id: u32, data: &str| {
        format!(
            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id}" name="Object"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">{data}</a:graphicData></a:graphic></p:graphicFrame>"#
        )
    };
    let alternate = format!(
        r#"<mc:AlternateContent xmlns:mc="{NS_MC}"><mc:Choice xmlns:v="urn:schemas-microsoft-com:vml" Requires="v"><p:oleObj spid="_x0000_s1026" name="Worksheet" r:id="{img}" progId="Excel.Sheet.12"><p:embed/></p:oleObj></mc:Choice><mc:Fallback><p:oleObj name="Worksheet" r:id="{img}" progId="Excel.Sheet.12"><p:embed/>{pic}</p:oleObj></mc:Fallback></mc:AlternateContent>"#
    );
    let direct = format!(r#"<p:oleObj progId="Word.Document.12"><p:embed/>{pic}</p:oleObj>"#);
    slide(&mut w, &(frame(2, &alternate) + &frame(3, &direct)));
    for node in read(&w) {
        let ShapeKind::GraphicFrame(GraphicFrameKind::Ole(ole)) = &node.kind else {
            panic!()
        };
        assert!(ole.prog_id.as_deref().is_some_and(|p| p.ends_with(".12")));
        let preview = ole.preview_pic.as_deref().unwrap();
        assert_eq!(preview.raw_xfrm, Some(rect(1, 2, 3, 4)));
        assert!(
            matches!(&preview.kind, ShapeKind::Picture { part_path, .. } if part_path == "ppt/media/image9.png")
        );
    }
    Ok(())
}

#[test]
fn ink_content_parts_read_their_traces() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let ink = w.ensure_rel(
        SLIDE,
        "http://schemas.microsoft.com/office/2011/relationships/inkAction",
        "../ink/ink1.xml",
        false,
    )?;
    w.stage("ppt/ink/ink1.xml", r##"<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:definitions><inkml:context xml:id="ctx0"><inkml:inkSource xml:id="s0"><inkml:traceFormat><inkml:channel name="X" type="integer" units="cm"/><inkml:channel name="Y" type="integer" units="cm"/></inkml:traceFormat><inkml:channelProperties><inkml:channelProperty channel="X" name="resolution" value="1000" units="1/cm"/><inkml:channelProperty channel="Y" name="resolution" value="1000" units="1/cm"/></inkml:channelProperties></inkml:inkSource></inkml:context><inkml:brush xml:id="br0"><inkml:brushProperty name="width" value="0.05" units="cm"/><inkml:brushProperty name="color" value="#FF0000"/></inkml:brush></inkml:definitions><inkml:trace contextRef="#ctx0" brushRef="#br0">1000 2000, 1010 2020, 1030 2030</inkml:trace><inkml:trace contextRef="#ctx0">1000 2000, '10 '20, "5 "0</inkml:trace></inkml:ink>"##);
    slide(
        &mut w,
        &format!(
            r#"<p:contentPart xmlns:p14="{NS_P14}" p14:bwMode="auto" r:id="{ink}"><p14:nvContentPartPr><p14:cNvPr id="7" name="Ink 6"/><p14:cNvContentPartPr/><p14:nvPr/></p14:nvContentPartPr><p14:xfrm><a:off x="100" y="200"/><a:ext cx="10800" cy="14400"/></p14:xfrm></p:contentPart>"#
        ),
    );
    assert_eq!(next_shape_id(&parse(&w.read_utf8(SLIDE)?)?), 8);
    let nodes = read(&w);
    assert_eq!((nodes[0].id, nodes[0].name.as_str()), (7, "Ink 6"));
    assert_eq!(nodes[0].raw_xfrm, Some(rect(100, 200, 10800, 14400)));
    let ShapeKind::Ink { part_path, strokes } = &nodes[0].kind else {
        panic!()
    };
    assert_eq!(part_path.as_deref(), Some("ppt/ink/ink1.xml"));
    assert_eq!(
        strokes[0].points,
        vec![(0, 0), (3600, 7200), (10800, 10800)]
    );
    assert_eq!(strokes[0].color, Some(srgb(0xFF0000)));
    assert_eq!(strokes[0].width_emu, Some(18000));
    assert_eq!(strokes[1].points, vec![(0, 0), (3600, 7200), (9000, 14400)]);
    assert_eq!(strokes[1].color, None);
    Ok(())
}

#[test]
fn chart_ex_frames_go_through_the_chart_reader() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    let rid = w.ensure_rel(SLIDE, REL_CHART_EX, "../charts/chartEx1.xml", false)?;
    w.stage("ppt/charts/chartEx1.xml", format!(r#"<cx:chartSpace xmlns:cx="{NS_CHART_EX}"><cx:chart><cx:plotArea/></cx:chart></cx:chartSpace>"#));
    slide(
        &mut w,
        &format!(
            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="1" cy="1"/></p:xfrm><a:graphic><a:graphicData uri="{NS_CHART_EX}"><cx:chart xmlns:cx="{NS_CHART_EX}" r:id="{rid}"/></a:graphicData></a:graphic></p:graphicFrame>"#
        ),
    );
    let ShapeKind::GraphicFrame(GraphicFrameKind::Chart(c)) = &read(&w)[0].kind else {
        panic!()
    };
    assert_eq!(c.part_path, "ppt/charts/chartEx1.xml");
    assert_eq!(c.raw_family.as_deref(), Some("chartEx"));
    Ok(())
}

fn connector(id: u32, rot: i32, geom: &str, start: (u32, u32), end: (u32, u32)) -> String {
    format!(
        r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{id}" name="C"/><p:cNvCxnSpPr><a:stCxn id="{}" idx="{}"/><a:endCxn id="{}" idx="{}"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm rot="{rot}"><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm><a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#,
        start.0, start.1, end.0, end.1
    )
}
fn ends(x: &Transform2D) -> ((i64, i64), (i64, i64)) {
    let m = Affine2D::from_shape_xfrm(x);
    let r = |(a, b): (f64, f64)| (a.round() as i64, b.round() as i64);
    (
        r(m.apply_point(0., 0.)),
        r(m.apply_point(x.ext_cx as f64, x.ext_cy as f64)),
    )
}

#[test]
fn connectors_follow_preset_sites_and_keep_their_rotation() -> Result<()> {
    let ellipse = sp(
        2,
        rect(0, 0, 200, 100),
        r#"<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>"#,
    );
    let triangle = sp(
        3,
        rect(1000, 0, 100, 100),
        r#"<a:prstGeom prst="triangle"><a:avLst><a:gd name="adj" fmla="val 0"/></a:avLst></a:prstGeom>"#,
    );
    let custom = sp(
        4,
        rect(2000, 0, 100, 100),
        r#"<a:custGeom><a:avLst/><a:gdLst><a:gd name="q" fmla="*/ w 1 4"/></a:gdLst><a:ahLst/><a:cxnLst><a:cxn ang="0"><a:pos x="q" y="b"/></a:cxn><a:cxn ang="0"><a:pos x="r" y="30"/></a:cxn></a:cxnLst><a:pathLst/></a:custGeom>"#,
    );
    let content = ellipse
        + &triangle
        + &custom
        + &connector(10, 0, "straightConnector1", (2, 6), (3, 0))
        + &connector(11, 5_400_000, "bentConnector3", (2, 1), (4, 1))
        + &connector(12, 0, "straightConnector1", (4, 0), (3, 2));
    let base = PptxDeck::blank()?;
    let mut w2 = WorkingParts::new(base.package());
    slide(&mut w2, &content);
    let xf = |w: &WorkingParts<'_>, id: u32| {
        read(w)
            .into_iter()
            .find(|n| n.id == id)
            .unwrap()
            .raw_xfrm
            .unwrap()
    };
    let bent_end = ends(&xf(&w2, 11)).1;
    move_resize_rotate_shape(&mut w2, SLIDE, 2, &rect(100, 100, 200, 100))?;
    // Ellipse site 6 is the right middle, site 1 the upper-left 45° point.
    assert_eq!(ends(&xf(&w2, 10)).0, (300, 150));
    assert_eq!(ends(&xf(&w2, 11)), ((129, 115), bent_end));
    move_resize_rotate_shape(&mut w2, SLIDE, 4, &rect(2000, 500, 100, 100))?;
    move_resize_rotate_shape(&mut w2, SLIDE, 3, &rect(1000, 0, 100, 100))?;
    // Custom sites evaluate their guides: (w/4, b) and (r, 30). Triangle sites
    // at adj 0: the apex is the left corner, site 2 the bottom left.
    assert_eq!(ends(&xf(&w2, 11)), ((129, 115), (2100, 530)));
    assert_eq!(ends(&xf(&w2, 12)), ((2025, 600), (1000, 100)));
    assert_eq!(ends(&xf(&w2, 10)), ((300, 150), (1000, 0)));
    // The bent connector keeps the quarter turn that sets its first segment.
    assert_eq!(xf(&w2, 11).rot_60k, 5_400_000);
    assert_eq!(xf(&w2, 10).rot_60k, 0);
    Ok(())
}

#[test]
fn grouping_rotated_shapes_bounds_their_rotated_boxes() -> Result<()> {
    let turned = Transform2D {
        rot_60k: 5_400_000,
        ..rect(0, 0, 100, 50)
    };
    let tilted = Transform2D {
        rot_60k: 2_700_000,
        ..rect(300, 0, 100, 100)
    };
    let deck =
        deck_with(&(sp(2, turned, "") + &sp(3, tilted, "") + &sp(4, rect(200, 0, 10, 10), "")));
    let mut w = WorkingParts::new(deck.package());
    let gid = group_shapes(&mut w, SLIDE, &[2, 3, 4])?;
    let nodes = read(&w);
    let group = nodes.iter().find(|n| n.id == gid).unwrap();
    // 100×50 turned a quarter spans x 25..75, y -25..75; 100×100 at 45° spans
    // x 279..421, y -21..121.
    assert_eq!(group.raw_xfrm, Some(rect(25, -25, 396, 146)));
    let ShapeKind::Group { children, .. } = &group.kind else {
        panic!()
    };
    assert_eq!(children[0].effective_xfrm, Some(turned));
    Ok(())
}

#[test]
fn slide_background_writes_a_theme_reference() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let mut w = WorkingParts::new(deck.package());
    set_slide_background(&mut w, SLIDE, &FillSpec::Solid(srgb(0x112233)))?;
    set_slide_background_ref(
        &mut w,
        SLIDE,
        1001,
        &ColorSpec::Scheme("bg2".into(), vec![]),
    )?;
    let x = w.read_utf8(SLIDE)?;
    assert!(
        x.contains(
            r#"<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg2"/></p:bgRef></p:bg><p:spTree>"#
        ),
        "{x}"
    );
    let deck = saved(&deck, w);
    let resolved = deck.slide_resolved(slide_id(&deck))?.slide;
    assert_eq!(resolved.background.unwrap().style_index, Some(1001));
    let mut w = WorkingParts::new(deck.package());
    set_slide_background(&mut w, SLIDE, &FillSpec::Solid(srgb(0x112233)))?;
    let x = w.read_utf8(SLIDE)?;
    assert!(
        x.contains(
            r#"<p:bg><p:bgPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></p:bgPr></p:bg>"#
        ),
        "{x}"
    );
    Ok(())
}

#[test]
fn media_signatures_and_extension_tables() {
    let tiff_le = b"II*\0\x08\0\0\0\x02\0\x00\x01\x03\0\x01\0\0\0\x40\0\0\0\x01\x01\x03\0\x01\0\0\0\x20\0\0\0";
    let tiff_be = b"MM\0*\0\0\0\x08\0\x02\x01\x00\0\x04\0\0\0\x01\0\0\x01\x2c\x01\x01\0\x03\0\0\0\x01\0\x0a\0\0";
    let mut emf = vec![0u8; 88];
    emf[0] = 1;
    emf[32..36].copy_from_slice(&2540i32.to_le_bytes());
    emf[36..40].copy_from_slice(&1270i32.to_le_bytes());
    emf[40..44].copy_from_slice(b" EMF");
    let mut wmf = vec![0xd7, 0xcd, 0xc6, 0x9a, 0, 0, 0, 0, 0, 0];
    wmf.extend(1440i16.to_le_bytes());
    wmf.extend(720i16.to_le_bytes());
    wmf.extend(1440u16.to_le_bytes());
    let size = |b: &[u8]| sniff_image(b).map(|i| (i.width, i.height, i.mime));
    assert_eq!(size(tiff_le), Some((64, 32, "image/tiff")));
    assert_eq!(size(tiff_be), Some((300, 10, "image/tiff")));
    assert_eq!(size(&emf), Some((96, 48, "image/x-emf")));
    assert_eq!(size(&wmf), Some((96, 48, "image/x-wmf")));
    assert_eq!(
        size(b"\x01\0\x09\0\0\x03\0\0\0\0"),
        Some((0, 0, "image/x-wmf"))
    );
    assert_eq!(size(SVG), Some((4, 5, "image/svg+xml")));
    let kind = |b: &[u8]| sniff_media(b).map(|m| (m.kind, m.mime));
    use MediaKind::*;
    assert_eq!(
        kind(b"\0\0\0\x18ftypisom\0\0\0\0"),
        Some((Video, "video/mp4"))
    );
    assert_eq!(
        kind(b"\0\0\0\x18ftypM4A \0\0\0\0"),
        Some((Audio, "audio/mp4"))
    );
    assert_eq!(
        kind(b"\0\0\0\x14ftypqt  \0\0\0\0"),
        Some((Video, "video/quicktime"))
    );
    assert_eq!(kind(b"ID3\x03\0"), Some((Audio, "audio/mpeg")));
    assert_eq!(kind(b"\xff\xfb\x90\x64"), Some((Audio, "audio/mpeg")));
    assert_eq!(kind(b"RIFF\0\0\0\0WAVEfmt "), Some((Audio, "audio/wav")));
    assert_eq!(kind(b"OggS\0\x02"), Some((Audio, "audio/ogg")));
    assert_eq!(
        kind(b"\x1a\x45\xdf\xa3\x9f\x42\x82\x84webm"),
        Some((Video, "video/webm"))
    );
    assert_eq!(
        kind(&[
            0x30, 0x26, 0xb2, 0x75, 0x8e, 0x66, 0xcf, 0x11, 0xa6, 0xd9, 0, 0xaa, 0, 0x62, 0xce,
            0x6c
        ]),
        Some((Video, "video/x-ms-wmv"))
    );
    assert_eq!(kind(PNG), None);
    for (ext, mime) in [
        ("tif", "image/tiff"),
        ("emf", "image/x-emf"),
        ("wmf", "image/x-wmf"),
        ("svg", "image/svg+xml"),
        ("mp4", "video/mp4"),
        ("mp3", "audio/mpeg"),
        ("mov", "video/quicktime"),
    ] {
        assert_eq!(mime_for(ext), Some(mime));
        assert_eq!(mime_for(&format!(".{}", ext.to_uppercase())), Some(mime));
    }
    assert_eq!(extension_for("image/jpeg"), Some("jpg"));
    assert_eq!(extension_for("audio/wav"), Some("wav"));
}
