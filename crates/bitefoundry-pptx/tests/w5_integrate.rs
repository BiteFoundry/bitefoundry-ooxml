//! Stage 1D: the v0.18.0 slices wired together, and read back the way
//! PowerPoint saves them.
use bitefoundry_pptx::{xml_util::*, *};

const PNG: &[u8] = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR\0\0\0\x04\0\0\0\x05\x08\x06\0\0\0";
const SVG: &[u8] = br#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 4 5"/>"#;
const MP4: &[u8] = b"\0\0\0\x18ftypisom\0\0\x02\0isomiso2";
const MP3: &[u8] = b"ID3\x04\0\0\0\0\0\0";
const MAIN: &str = "ppt/presentation.xml";
const FONT: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font";
/// A picture's alt title, SVG bytes and media bytes.
type Picture = (
    Option<String>,
    Option<Vec<u8>>,
    Option<(MediaKind, Vec<u8>)>,
);

fn edited(d: &PptxDeck, edits: &[PptxEdit]) -> Result<PptxDeck> {
    let (patch, _) = d.apply_edits(edits, &EditOptions::default())?;
    PptxDeck::from_bytes(d.save_patched_to_bytes(&patch)?, Default::default())
}
fn reopen(d: &PptxDeck, w: WorkingParts<'_>) -> Result<PptxDeck> {
    let patch = w.into_patch_and_replay(false)?.0;
    PptxDeck::from_bytes(d.save_patched_to_bytes(&patch)?, Default::default())
}
fn ids(d: &PptxDeck) -> Vec<u32> {
    d.slides().iter().map(|s| s.slide_id).collect()
}
fn add_slides(d: &PptxDeck, n: usize) -> Result<PptxDeck> {
    let layout = d.slides()[0].layout_part.clone().unwrap();
    let edits: Vec<_> = (0..n)
        .map(|i| PptxEdit::AddSlide {
            index: d.slides().len() + i,
            layout_part: layout.clone(),
        })
        .collect();
    edited(d, &edits)
}
fn rect(x: i64) -> Transform2D {
    Transform2D {
        off_x: x,
        ext_cx: 914400,
        ext_cy: 914400,
        ..Default::default()
    }
}
fn scheme(name: &str) -> ColorSpec {
    ColorSpec::Scheme(name.into(), vec![])
}
fn text_shape(name: &str, runs: Vec<TextRun>) -> ShapeNode {
    ShapeNode {
        id: 0,
        name: name.into(),
        alt_title: None,
        alt_desc: None,
        placeholder: None,
        raw_xfrm: Some(rect(0)),
        effective_xfrm: None,
        xml_span: XmlSpan::default(),
        style: None,
        locks: Default::default(),
        kind: ShapeKind::Shape {
            geom: Some(ShapeGeom::Preset {
                name: "rect".into(),
                av_lst: vec![],
            }),
            fill: FillSpec::None,
            line: None,
            effects: Default::default(),
            text: Some(Box::new(TextBody {
                paragraphs: vec![TextParagraph {
                    runs,
                    ..Default::default()
                }],
                ..Default::default()
            })),
        },
    }
}
fn run(text: &str) -> TextRun {
    TextRun {
        text: text.into(),
        ..Default::default()
    }
}
fn add(slide_id: u32, shape: ShapeNode) -> PptxEdit {
    PptxEdit::AddShape {
        slide_id,
        shape: Box::new(shape),
    }
}

#[test]
fn chart_ex_reads_the_same_through_charts_and_shapes_bare_or_wrapped() -> Result<()> {
    use ChartKind::*;
    let both = |d: &PptxDeck, id: u32| -> Result<(Vec<ChartSummary>, Vec<ChartSummary>)> {
        let shapes = d
            .shapes(id)?
            .into_iter()
            .filter_map(|n| match n.kind {
                ShapeKind::GraphicFrame(GraphicFrameKind::Chart(c)) => Some(*c),
                _ => None,
            })
            .collect();
        Ok((d.charts(id)?, shapes))
    };
    for kind in [Waterfall, Treemap, Funnel, BoxWhisker] {
        let d = PptxDeck::blank()?;
        let id = ids(&d)[0];
        let series = ChartSeriesData {
            name: "Cash".into(),
            categories: ["Start", "Sales", "End"].map(String::from).to_vec(),
            values: vec![Some(10.0), Some(-4.0), Some(6.0)],
            ..Default::default()
        };
        let payload = ChartEditPayload {
            kind: Some(kind),
            title: Some(format!("{kind:?}")),
            series: Some(vec![series]),
            workbook_bytes: Some(vec![7; 8]),
            ..Default::default()
        };
        let d = edited(
            &d,
            &[PptxEdit::UpsertChart {
                slide_id: id,
                shape_id: None,
                xfrm: Some(rect(0)),
                payload: Box::new(payload),
            }],
        )?;
        let (charts, shapes) = both(&d, id)?;
        assert_eq!(charts, shapes, "{kind:?}");
        assert_eq!((charts.len(), charts[0].kind), (1, kind));
        assert!(charts[0].chart_ex && charts[0].workbook_part.is_some());
        // PowerPoint reports a ChartEx part without these as a corrupt file.
        let w = WorkingParts::new(d.package());
        let rels: Vec<_> = w.read_rels(&charts[0].part_path)?;
        for t in ["/chartStyle", "/chartColorStyle", "/package"] {
            assert!(rels.iter().any(|r| r.rel_type.ends_with(t)), "{kind:?} {t}");
        }

        // PowerPoint saves the frame under mc:AlternateContent with a picture fallback.
        let slide = d.slides()[0].part_path.clone();
        let sx = w.read_utf8(&slide)?;
        let start = sx.find("<p:graphicFrame").unwrap();
        let end = sx.find("</p:graphicFrame>").unwrap() + "</p:graphicFrame>".len();
        let fallback = format!(
            r#"<p:pic><p:nvPicPr><p:cNvPr id="{}" name="Fallback"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill/><p:spPr/></p:pic>"#,
            charts[0].shape_id
        );
        let wrapped = format!(
            r#"{}<mc:AlternateContent xmlns:mc="{NS_MC}"><mc:Choice xmlns:cx1="{NS_CX1}" Requires="cx1">{}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>{}"#,
            &sx[..start],
            &sx[start..end],
            &sx[end..]
        );
        let mut w = WorkingParts::new(d.package());
        w.stage(&slide, wrapped);
        let saved = reopen(&d, w)?;
        let (again, shapes) = both(&saved, id)?;
        assert_eq!((&again, &shapes), (&charts, &charts), "{kind:?}");

        let gone = edited(
            &saved,
            &[PptxEdit::DeleteChart {
                slide_id: id,
                shape_id: charts[0].shape_id,
            }],
        )?;
        let w = WorkingParts::new(gone.package());
        assert!(!w.read_utf8(&slide)?.contains("AlternateContent"));
        let left: Vec<_> = w
            .part_names()
            .into_iter()
            .filter(|p| p.starts_with("ppt/charts/") || p.starts_with("ppt/embeddings/"))
            .collect();
        assert!(left.is_empty(), "{kind:?} {left:?}");
    }
    Ok(())
}

#[test]
fn custom_show_svg_and_media_survive_sanitize_and_split() -> Result<()> {
    let d = add_slides(&PptxDeck::blank()?, 2)?;
    let [a, b, c] = ids(&d)[..] else { panic!() };
    let media = |kind, bytes: &[u8], name: &str| PptxEdit::AddMedia {
        slide_id: c,
        xfrm: rect(914400),
        media: MediaInput {
            kind,
            bytes: bytes.to_vec(),
            mime: None,
            poster: PNG.to_vec(),
            name: Some(name.into()),
        },
    };
    let d = edited(
        &d,
        &[
            PptxEdit::AddPicture {
                slide_id: a,
                bytes: PNG.to_vec(),
                svg_bytes: Some(SVG.to_vec()),
                xfrm: rect(0),
                alt_title: Some("Logo".into()),
                alt_desc: None,
                crop: None,
                effects: Default::default(),
            },
            media(MediaKind::Video, MP4, "clip.mp4"),
            media(MediaKind::Audio, MP3, "tone.mp3"),
            PptxEdit::UpsertCustomShow(CustomShowSpec {
                id: 0,
                name: "Tour".into(),
                slide_ids: vec![c, b, a],
            }),
            PptxEdit::SetSlideHidden {
                slide_id: b,
                hidden: true,
            },
            PptxEdit::AddComment {
                slide_id: a,
                author: "Kim".into(),
                text: "Check the logo".into(),
                anchor: CommentAnchor::Slide,
            },
        ],
    )?;
    // What each picture keeps: its alt title, its SVG and its media, with their bytes.
    let rich = |d: &PptxDeck| -> Result<Vec<Picture>> {
        let w = WorkingParts::new(d.package());
        let mut out = vec![];
        for id in ids(d) {
            for n in d.shapes(id)? {
                if let ShapeKind::Picture {
                    svg_part_path,
                    media,
                    ..
                } = n.kind
                {
                    let svg = svg_part_path.map(|p| w.read(&p)).transpose()?;
                    let media = media
                        .map(|m| Ok::<_, PptxError>((m.kind, w.read(&m.media_part_path.unwrap())?)))
                        .transpose()?;
                    out.push((n.alt_title, svg, media));
                }
            }
        }
        Ok(out)
    };
    let expected = vec![
        (Some("Logo".into()), Some(SVG.to_vec()), None),
        (None, None, Some((MediaKind::Video, MP4.to_vec()))),
        (None, None, Some((MediaKind::Audio, MP3.to_vec()))),
    ];
    assert_eq!(rich(&d)?, expected);

    let s = edited(
        &d,
        &[PptxEdit::Sanitize {
            doc_props: true,
            thumbnail: true,
            comments: true,
            notes: true,
            hidden_slides: true,
        }],
    )?;
    assert_eq!(ids(&s), [a, c]);
    assert_eq!(
        s.custom_shows_full()?,
        [CustomShowSpec {
            id: d.custom_shows_full()?[0].id,
            name: "Tour".into(),
            slide_ids: vec![c, a],
        }]
    );
    assert!(s.comments(a)?.is_empty());
    assert_eq!(rich(&s)?, expected);

    let [first, second] = &s.split_slides(&[vec![a], vec![c]])?[..] else {
        panic!()
    };
    let first = PptxDeck::from_bytes(first.clone(), Default::default())?;
    let second = PptxDeck::from_bytes(second.clone(), Default::default())?;
    assert_eq!(rich(&first)?, expected[..1]);
    assert_eq!(rich(&second)?, expected[1..]);
    Ok(())
}

#[test]
fn effects_on_one_shape_keep_their_own_build_groups() -> Result<()> {
    let d = PptxDeck::blank()?;
    let id = ids(&d)[0];
    let d = edited(&d, &[add(id, text_shape("Box", vec![run("Box")]))])?;
    let spid = d
        .shapes(id)?
        .into_iter()
        .find(|n| n.name == "Box")
        .unwrap()
        .id;
    let anim = |class, order| PptxEdit::UpsertAnimation {
        slide_id: id,
        animation: AnimationNode {
            target_shape_id: spid,
            class,
            preset_id: 10,
            trigger: AnimationTrigger::OnClick,
            order,
            duration_ms: 500,
            ..Default::default()
        },
    };
    use AnimationClass::*;
    let d = edited(&d, &[anim(Entrance, 0), anim(MotionPath, 1), anim(Exit, 2)])?;
    let slide = d.slides()[0].part_path.clone();
    let x = WorkingParts::new(d.package()).read_utf8(&slide)?;
    for (class, g) in [("entr", 0), ("path", 1), ("exit", 2)] {
        assert!(x.contains(&format!(
            r#"presetClass="{class}" presetSubtype="0" fill="hold" grpId="{g}""#
        )));
        assert!(x.contains(&format!(r#"<p:bldP spid="{spid}" grpId="{g}"/>"#)));
    }
    // A rebuilt effect keeps its group.
    let path = d.slide_animations(id)?.remove(1);
    let d = edited(
        &d,
        &[PptxEdit::UpsertAnimation {
            slide_id: id,
            animation: AnimationNode {
                duration_ms: 900,
                ..path
            },
        }],
    )?;
    let x = WorkingParts::new(d.package()).read_utf8(&slide)?;
    assert!(x.contains(r#"presetClass="path" presetSubtype="0" fill="hold" grpId="1""#));
    assert_eq!(x.matches("<p:bldP ").count(), 3);
    assert_eq!(d.slide_animations(id)?.len(), 3);
    Ok(())
}

#[test]
fn slide_number_caches_follow_first_slide_num_and_merges() -> Result<()> {
    let numbered = |d: &PptxDeck| -> Result<PptxDeck> {
        let mut field = run("?");
        field.field = Some(FieldKind::SlideNum);
        let edits: Vec<_> = ids(d)
            .into_iter()
            .map(|id| add(id, text_shape("Page", vec![run("Page "), field.clone()])))
            .collect();
        edited(d, &edits)
    };
    let caches = |d: &PptxDeck| -> Result<Vec<String>> {
        let mut out = vec![];
        for id in ids(d) {
            for n in d.shapes(id)? {
                if let ShapeKind::Shape { text: Some(t), .. } = n.kind {
                    out.extend(
                        t.paragraphs
                            .iter()
                            .flat_map(|p| &p.runs)
                            .filter(|r| r.field == Some(FieldKind::SlideNum))
                            .map(|r| r.text.clone()),
                    );
                }
            }
        }
        Ok(out)
    };
    let a = numbered(&add_slides(&PptxDeck::blank()?, 1)?)?;
    let a = edited(
        &a,
        &[PptxEdit::SetHeaderFooter {
            slide_id: None,
            spec: HeaderFooterSpec {
                first_slide_num: Some(3),
                ..Default::default()
            },
        }],
    )?;
    assert_eq!(caches(&a)?, ["3", "4"]);
    let b = numbered(&PptxDeck::blank()?)?;
    let (patch, _) = a.merge_from(&b, &[], None, &EditOptions::default())?;
    let merged = PptxDeck::from_bytes(a.save_patched_to_bytes(&patch)?, Default::default())?;
    assert_eq!(caches(&merged)?, ["3", "4", "5"]);
    Ok(())
}

#[test]
fn new_slides_take_the_id_past_the_highest() -> Result<()> {
    let d = add_slides(&PptxDeck::blank()?, 2)?;
    assert_eq!(ids(&d), [256, 257, 258]);
    let d2 = add_slides(&edited(&d, &[PptxEdit::DeleteSlide { slide_id: 257 }])?, 1)?;
    assert_eq!(ids(&d2), [256, 258, 259]);
    let status: Vec<_> = d
        .compare_against(&d2)?
        .slides
        .into_iter()
        .map(|s| (s.base_slide_id, s.target_slide_id, s.status))
        .collect();
    assert_eq!(
        status,
        [
            (Some(256), Some(256), SlideStatus::Unchanged),
            (Some(257), None, SlideStatus::Removed),
            (Some(258), Some(258), SlideStatus::Unchanged),
            (None, Some(259), SlideStatus::Added),
        ]
    );
    // Past ST_SlideId's maximum the lowest free ID is used.
    let mut w = WorkingParts::new(d.package());
    let main = w.read_utf8(MAIN)?;
    w.stage(
        MAIN,
        main.replace(r#" id="258" r:id="#, r#" id="2147483647" r:id="#),
    );
    let top = add_slides(&reopen(&d, w)?, 1)?;
    assert_eq!(ids(&top), [256, 257, 2147483647, 258]);
    Ok(())
}

#[test]
fn background_ref_shape_style_and_deck_readers() -> Result<()> {
    let d = PptxDeck::blank()?;
    let id = ids(&d)[0];
    let style = ShapeStyleRef {
        ln_ref: StyleMatrixRef {
            idx: 2,
            color: Some(ColorSpec::Scheme(
                "accent1".into(),
                vec![ColorTransform::Shade(50000)],
            )),
        },
        fill_ref: StyleMatrixRef {
            idx: 1,
            color: Some(scheme("accent1")),
        },
        effect_ref: StyleMatrixRef {
            idx: 0,
            color: None,
        },
        font_ref: FontStyleRef {
            idx: FontCollection::Minor,
            color: Some(scheme("lt1")),
        },
    };
    let mut styled = text_shape("Styled", vec![run("x")]);
    styled.style = Some(style.clone());
    let d = edited(
        &d,
        &[
            add(id, styled),
            PptxEdit::SetSlideBackgroundRef {
                slide_id: id,
                idx: 1002,
                color: scheme("bg2"),
            },
        ],
    )?;
    let read = d
        .shapes(id)?
        .into_iter()
        .find(|n| n.name == "Styled")
        .unwrap();
    assert_eq!(read.style, Some(style));
    let bg = d.slide_resolved(id)?.slide.background.unwrap();
    assert_eq!(
        (bg.style_index, bg.color),
        (Some(1002), Some(scheme("bg2")))
    );
    assert!(d.notes_header_footer()?.is_some());

    let mut w = WorkingParts::new(d.package());
    set_slide_background_ref(&mut w, &d.slides()[0].part_path, 1001, &scheme("bg1"))?;
    w.stage("ppt/fonts/font1.fntdata", vec![1, 2, 3]);
    w.ensure_ct_default("fntdata", "application/x-fontdata")?;
    let rid = w.ensure_rel(MAIN, FONT, "fonts/font1.fntdata", false)?;
    let main = w.read_utf8(MAIN)?;
    let fonts = format!(
        r#"<p:embeddedFontLst><p:embeddedFont><p:font typeface="Lato"/><p:regular r:id="{rid}"/></p:embeddedFont></p:embeddedFontLst><p:defaultTextStyle"#
    );
    w.stage(MAIN, main.replacen("<p:defaultTextStyle", &fonts, 1));
    let d = reopen(&d, w)?;
    assert_eq!(
        d.slide_resolved(id)?.slide.background.unwrap().style_index,
        Some(1001)
    );
    let face = d.embedded_fonts()?.remove(0).faces.remove(0);
    assert_eq!(d.embedded_font_data(&face)?.bytes, [1, 2, 3]);
    Ok(())
}
