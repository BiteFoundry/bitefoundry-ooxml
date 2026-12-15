use bitefoundry_pptx::{PptxEdit::*, *};

const FIXTURE: &str = "../bitefoundry-opc/tests/fixtures/deck_kr.pptx";
const SLIDE: &str = "ppt/slides/slide1.xml";

fn body(value: &str) -> TextBody {
    TextBody {
        paragraphs: vec![TextParagraph {
            runs: vec![TextRun {
                text: value.into(),
                ..Default::default()
            }],
            ..Default::default()
        }],
        ..Default::default()
    }
}

fn bounds(y: i64) -> Transform2D {
    Transform2D {
        off_x: 600_000,
        off_y: y,
        ext_cx: 6_000_000,
        ext_cy: 800_000,
        ..Default::default()
    }
}

fn shape(name: &str, y: i64) -> Box<ShapeNode> {
    Box::new(ShapeNode {
        id: 0,
        name: name.into(),
        alt_title: None,
        alt_desc: None,
        placeholder: None,
        raw_xfrm: Some(bounds(y)),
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
            text: Some(Box::new(body(name))),
        },
    })
}

fn first_run(shape: &ShapeNode) -> &TextRun {
    let ShapeKind::Shape {
        text: Some(text), ..
    } = &shape.kind
    else {
        panic!("expected text shape")
    };
    &text.paragraphs[0].runs[0]
}

fn reopen(deck: &PptxDeck, patch: &PackagePatch) -> Result<PptxDeck> {
    PptxDeck::from_bytes(deck.save_patched_to_bytes(patch)?, OpcConfig::default())
}

fn edited(deck: &PptxDeck, edits: &[PptxEdit]) -> Result<PptxDeck> {
    reopen(deck, &deck.apply_edits(edits, &EditOptions::default())?.0)
}

#[test]
fn batch_uses_live_slide_ids_and_replays_every_part() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let section = SectionInfo {
        id: "{BE81E800-4F06-45E3-B82C-8372E840CE52}".into(),
        name: "Review".into(),
        slide_ids: vec![257, 256],
    };
    let table = TableData {
        cols_emu: vec![6_000_000],
        rows: vec![TableRow {
            height_emu: 800_000,
            cells: vec![TableCell {
                grid_span: 1,
                row_span: 1,
                h_merge: false,
                v_merge: false,
                text: body("Net sales"),
                fill: FillSpec::None,
                borders: Default::default(),
                ..Default::default()
            }],
        }],
        ..Default::default()
    };
    let mut edits = vec![
        AddSlide {
            index: 1,
            layout_part: deck.slides()[0].layout_part.clone().unwrap(),
        },
        AddShape {
            slide_id: 257,
            shape: shape("Title", 400_000),
        },
        SetText {
            slide_id: 257,
            shape_id: 2,
            text: body("Quarterly review"),
        },
        SetTable {
            slide_id: 257,
            shape_id: None,
            xfrm: Some(bounds(1_700_000)),
            table,
        },
        SetNotes {
            slide_id: 257,
            body: body("Review the figures"),
        },
        AddComment {
            slide_id: 257,
            author: "Kim".into(),
            text: "Verified?".into(),
            anchor: CommentAnchor::Slide,
        },
    ];
    // Preview the generated thread ID, then submit the complete batch to the original deck.
    let id = edited(&deck, &edits)?.comments(257)?[0].id.clone();
    edits.extend([
        ReplyComment {
            slide_id: 257,
            id: id.clone(),
            author: "Lee".into(),
            text: "Yes".into(),
        },
        ResolveComment {
            slide_id: 257,
            id,
            resolved: true,
        },
        SetSlideBackground {
            slide_id: 257,
            fill: FillSpec::Solid(ColorSpec::Srgb([238, 241, 246], vec![])),
        },
        SetTransition {
            slide_id: 257,
            transition: Some(TransitionSpec {
                kind: "fade".into(),
                ..Default::default()
            }),
        },
        AddShape {
            slide_id: 256,
            shape: shape("Outlook", 400_000),
        },
        ReorderSlide {
            slide_id: 257,
            index: 0,
        },
        UpsertSection(section.clone()),
        SetCoreProperties(CoreProperties {
            title: Some("Quarterly review".into()),
            ..Default::default()
        }),
    ]);
    let (patch, replay) = deck.apply_edits(&edits, &EditOptions::default())?;
    let saved = reopen(&deck, &patch)?;
    let inheritance = saved.slide_resolved(257)?;
    assert_ne!(
        inheritance.slide.theme_part,
        inheritance.notes.unwrap().theme_part
    );
    assert_eq!(deck.slides().len(), 1);
    assert_eq!(
        saved
            .slides()
            .iter()
            .map(|s| s.slide_id)
            .collect::<Vec<_>>(),
        [257, 256]
    );
    assert_eq!(saved.sections(), &[section]);
    assert_eq!(
        saved.core_properties()?.unwrap().title.as_deref(),
        Some("Quarterly review")
    );
    let shapes = saved.shapes(257)?;
    assert_eq!(first_run(&shapes[0]).text, "Quarterly review");
    assert_eq!(first_run(&saved.shapes(256)?[0]).text, "Outlook");
    let tables = saved.tables(257)?;
    assert_eq!(tables[0].0, shapes[1].id);
    assert_eq!(
        tables[0].1.rows[0].cells[0].text.paragraphs[0].runs[0].text,
        "Net sales"
    );
    assert_eq!(
        shapes[1].kind,
        ShapeKind::GraphicFrame(GraphicFrameKind::Table(tables[0].1.clone()))
    );
    assert_eq!(
        saved.notes(257)?.unwrap().body.paragraphs[0].runs[0].text,
        "Review the figures"
    );
    let comments = saved.comments(257)?;
    assert_eq!(comments[0].text, "Verified?");
    assert_eq!(comments[0].replies[0].text, "Yes");
    assert_eq!(comments[0].resolved, Some(true));
    let slide = &saved.slides()[0].part_path;
    assert_eq!(
        saved
            .slide_resolved(257)?
            .slide
            .background
            .unwrap()
            .part_path,
        *slide
    );
    assert!(saved
        .package()
        .read_part_xml_utf8(slide)?
        .contains("<p:fade"));
    assert_eq!(
        replay.deltas.len(),
        patch.added.len() + patch.modified.len()
    );
    assert!(!patch.added.is_empty() && !patch.modified.is_empty());
    for delta in replay.deltas {
        let before = deck
            .package()
            .has_part(&delta.part)
            .then(|| deck.package().read_part(&delta.part))
            .transpose()?;
        assert_eq!(delta.before, before);
        assert_eq!(delta.after, Some(saved.package().read_part(&delta.part)?));
    }
    Ok(())
}

// This small fixture and its saves use ZIP32 without data descriptors. Compare
// local-header CRCs and raw payloads without introducing a ZIP test dependency.
fn raw_entries(pkg: &OpcPackage) -> std::collections::BTreeMap<&str, (u32, &[u8])> {
    let mut bytes = pkg.source_bytes();
    let mut entries = std::collections::BTreeMap::new();
    for name in pkg.entry_names() {
        assert_eq!(&bytes[..4], b"PK\x03\x04");
        assert_eq!(bytes[6] & 8, 0);
        let word = |i: usize| u16::from_le_bytes(bytes[i..i + 2].try_into().unwrap()) as usize;
        let dword = |i: usize| u32::from_le_bytes(bytes[i..i + 4].try_into().unwrap());
        assert_eq!(&bytes[30..30 + word(26)], name.as_bytes());
        let start = 30 + word(26) + word(28);
        let end = start + dword(18) as usize;
        entries.insert(name.as_str(), (dword(14), &bytes[start..end]));
        bytes = &bytes[end..];
    }
    assert_eq!(&bytes[..4], b"PK\x01\x02");
    entries
}

#[test]
fn korean_deck_preserves_untouched_entries_and_original() -> Result<()> {
    let deck = PptxDeck::open(FIXTURE)?;
    let original = raw_entries(deck.package());
    let (empty, replay) = deck.apply_edits(&[], &EditOptions::default())?;
    assert_eq!(empty, PackagePatch::default());
    assert!(replay.deltas.is_empty());
    let noop = reopen(&deck, &empty)?;
    assert_eq!(original, raw_entries(noop.package()));

    let saved = edited(
        &deck,
        &[
            SetText {
                slide_id: 256,
                shape_id: 100000,
                text: body("Q4 매출 수정"),
            },
            SetNotes {
                slide_id: 256,
                body: body("수정된 발표자 메모"),
            },
        ],
    )?;
    assert_eq!(first_run(&saved.shapes(256)?[0]).text, "Q4 매출 수정");
    assert_eq!(
        saved.notes(256)?.unwrap().body.paragraphs[0].runs[0].text,
        "수정된 발표자 메모"
    );
    assert!(saved
        .package()
        .read_part_xml_utf8(SLIDE)?
        .contains("bf:slideTag"));
    let after = raw_entries(saved.package());
    assert_eq!(original.len(), after.len());
    for (name, entry) in original {
        if !matches!(name, SLIDE | "ppt/notesSlides/notesSlide1.xml") {
            assert_eq!(entry, after[name], "{name}");
        }
    }
    // Compare the full source, including ZIP headers, to the bytes opened before editing.
    assert_eq!(
        std::fs::read(FIXTURE).unwrap(),
        deck.package().source_bytes()
    );
    Ok(())
}

#[test]
fn delete_group_prunes_descendant_timing_and_detaches_connector() -> Result<()> {
    let blank = PptxDeck::blank()?;
    let mut connector = shape("Link", 1_000_000);
    connector.kind = ShapeKind::Connector {
        geom: None,
        line: None,
        start_cxn: Some((2, 0)),
        end_cxn: Some((4, 1)),
    };
    let source = edited(
        &blank,
        &[
            AddShape {
                slide_id: 256,
                shape: shape("A", 200_000),
            },
            AddShape {
                slide_id: 256,
                shape: shape("B", 1_200_000),
            },
            AddShape {
                slide_id: 256,
                shape: shape("C", 2_200_000),
            },
            AddConnector {
                slide_id: 256,
                shape: connector,
            },
            GroupShapes {
                slide_id: 256,
                shape_ids: vec![2, 3],
            },
        ],
    )?;
    let mut patch = PackagePatch::default();
    let xml = source.package().read_part_xml_utf8(SLIDE)?;
    patch.replace(SLIDE, xml.replace("</p:sld>", r#"<p:timing><p:bldLst><p:bldP spid="2" grpId="1"/><p:bldP spid="6" grpId="2"/><p:bldP spid="4" grpId="3"/></p:bldLst></p:timing></p:sld>"#));
    let deck = reopen(&source, &patch)?;
    let mut link = deck.shapes(256)?.pop().unwrap();
    assert_eq!(link.id, 5);
    link.name = "Updated".into();
    let saved = edited(
        &deck,
        &[
            UpdateConnector {
                slide_id: 256,
                shape: Box::new(link),
            },
            DeleteShape {
                slide_id: 256,
                shape_id: 6,
            },
        ],
    )?;
    let shapes = saved.shapes(256)?;
    assert_eq!(shapes.len(), 2);
    assert_eq!(shapes[1].name, "Updated");
    assert!(matches!(
        shapes[1].kind,
        ShapeKind::Connector {
            start_cxn: None,
            end_cxn: Some((4, 1)),
            ..
        }
    ));
    let xml = saved.package().read_part_xml_utf8(SLIDE)?;
    assert_eq!(xml.matches("spid=").count(), 1);
    assert!(xml.contains(r#"spid="4""#));
    Ok(())
}

#[test]
fn real_workbook_and_owned_parts_follow_chart_and_slide_deletion() -> Result<()> {
    let book = include_bytes!("../../bitefoundry-opc/tests/fixtures/budget_excel_chart.xlsx");
    let source = edited(
        &PptxDeck::blank()?,
        &[
            UpsertChart {
                slide_id: 256,
                shape_id: None,
                xfrm: None,
                payload: Box::new(ChartEditPayload {
                    kind: Some(ChartKind::Line),
                    title: Some("Sales".into()),
                    series: Some(vec![ChartSeriesData {
                        name: "Sales".into(),
                        categories: vec!["Jan".into()],
                        values: vec![Some(10.)],
                        ..Default::default()
                    }]),
                    workbook_bytes: Some(book.to_vec()),
                    ..Default::default()
                }),
            },
            SetNotes {
                slide_id: 256,
                body: body("Notes"),
            },
            AddComment {
                slide_id: 256,
                author: "Lee".into(),
                text: "Review".into(),
                anchor: CommentAnchor::Slide,
            },
            DuplicateSlide {
                slide_id: 256,
                index: 1,
            },
            SetSlideLayout {
                slide_id: 257,
                layout_part: "ppt/slideLayouts/slideLayout2.xml".into(),
            },
        ],
    )?;
    let chart = &source.charts(256)?[0];
    assert_eq!(chart.kind, ChartKind::Line);
    assert_eq!(chart.series[0].values, [Some(10.)]);
    assert_eq!(
        source.shapes(256)?[0].kind,
        ShapeKind::GraphicFrame(GraphicFrameKind::Chart(Box::new(chart.clone())))
    );
    let workbook = chart.workbook_part.as_ref().unwrap();
    assert_eq!(source.package().read_part(workbook)?, book.as_slice());
    let second = &source.charts(257)?[0];
    let second_book = second.workbook_part.as_ref().unwrap();
    assert_ne!(workbook, second_book);
    let copy = &source.slides()[1];
    assert_eq!(
        copy.layout_part.as_deref(),
        Some("ppt/slideLayouts/slideLayout2.xml")
    );
    let comments = bitefoundry_opc::related_part(
        source.package(),
        &copy.part_path,
        xml_util::REL_COMMENTS_MODERN,
    )?
    .unwrap();
    let saved = edited(&source, &[DeleteSlide { slide_id: 257 }])?;
    assert_eq!(saved.slides().len(), 1);
    for part in [
        &copy.part_path,
        copy.notes_part.as_ref().unwrap(),
        &comments,
        &second.part_path,
        second_book,
    ] {
        assert!(source.package().has_part(part));
        assert!(!saved.package().has_part(part), "{part}");
        assert!(!saved
            .package()
            .has_part(&bitefoundry_opc::rels_path_for(part)));
        assert!(!saved
            .package()
            .read_part_xml_utf8(overlay::CONTENT_TYPES)?
            .contains(part));
    }
    assert_eq!(&saved.charts(256)?[0], chart);
    assert!(saved.package().has_part(workbook));
    assert!(matches!(saved.notes(257), Err(PptxError::NotFound(_))));
    assert!(source
        .apply_edits(
            &[DeleteSlide { slide_id: 257 }, ClearNotes { slide_id: 257 }],
            &EditOptions::default()
        )
        .is_err());
    let saved = edited(
        &saved,
        &[
            ClearNotes { slide_id: 256 },
            DeleteComment {
                slide_id: 256,
                id: source.comments(256)?[0].id.clone(),
            },
            DeleteChart {
                slide_id: 256,
                shape_id: chart.shape_id,
            },
        ],
    )?;
    assert!(saved.charts(256)?.is_empty() && saved.comments(256)?.is_empty());
    assert!(saved
        .notes(256)?
        .unwrap()
        .body
        .paragraphs
        .iter()
        .all(|p| p.runs.is_empty()));
    assert!(!saved.package().has_part(workbook));
    assert!(!saved.package().has_part(&chart.part_path));
    Ok(())
}

#[test]
fn fill_replace_link_to_new_slide_and_sanitize() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let master = &deck.masters()[0];
    let theme = master.theme_part.as_ref().unwrap();
    let theme_xml = deck
        .package()
        .read_part_xml_utf8(theme)?
        .replace("4472C4", "ABCDEF");
    let saved = edited(
        &deck,
        &[
            AddShape {
                slide_id: 256,
                shape: shape("Hello {{name}}", 200_000),
            },
            AddShape {
                slide_id: 256,
                shape: shape("Detail", 1_200_000),
            },
            GroupShapes {
                slide_id: 256,
                shape_ids: vec![2, 3],
            },
            UngroupShapes {
                slide_id: 256,
                shape_id: 4,
            },
            FillTemplate {
                values: [("name".into(), "Kim".into())].into(),
            },
            ReplaceText {
                find: "Hello".into(),
                replace: "Welcome".into(),
            },
            AddSlide {
                index: 1,
                layout_part: deck.layouts()[0].part_path.clone(),
            },
            SetHyperlink {
                slide_id: 256,
                shape_id: 2,
                paragraph: 0,
                run: 0,
                action: Some(HyperlinkAction::SlideJump {
                    rel_id: String::new(),
                    target_slide_id: 257,
                }),
            },
            SetSlideHidden {
                slide_id: 257,
                hidden: true,
            },
            SetNotes {
                slide_id: 256,
                body: body("Private"),
            },
            AddComment {
                slide_id: 256,
                author: "Kim".into(),
                text: "Draft".into(),
                anchor: CommentAnchor::Slide,
            },
            ApplyTheme {
                master_part: master.part_path.clone(),
                theme_xml: theme_xml.clone(),
            },
        ],
    )?;
    assert_eq!(saved.package().read_part_xml_utf8(theme)?, theme_xml);
    assert!(saved.slides()[1].hidden);
    let shapes = saved.shapes(256)?;
    assert_eq!(shapes.len(), 2);
    assert_eq!(first_run(&shapes[0]).text, "Welcome Kim");
    assert!(matches!(
        first_run(&shapes[0]).hyperlink,
        Some(HyperlinkAction::SlideJump {
            target_slide_id: 257,
            ..
        })
    ));
    let clean = edited(
        &saved,
        &[Sanitize {
            doc_props: true,
            thumbnail: true,
            comments: true,
            notes: true,
            hidden_slides: true,
        }],
    )?;
    assert_eq!(clean.slides().len(), 1);
    assert!(first_run(&clean.shapes(256)?[0]).hyperlink.is_none());
    assert!(
        clean.core_properties()?.is_none()
            && clean.notes(256)?.is_none()
            && clean.comments(256)?.is_empty()
    );
    Ok(())
}

#[test]
fn drawing_order_picture_crop_and_related_styles() -> Result<()> {
    let deck = PptxDeck::blank()?;
    assert!(deck.table_styles()?.is_some());
    let mut strip = WorkingParts::new(deck.package());
    for r in strip.read_rels(deck.main_part())? {
        if r.rel_type == xml_util::REL_TABLE_STYLES {
            strip.remove_rel(deck.main_part(), &r.id)?;
        }
    }
    strip.remove("ppt/tableStyles.xml");
    let deck = reopen(&deck, &strip.into_patch_and_replay(false)?.0)?;
    assert!(deck.table_styles()?.is_none());
    let mut parts = WorkingParts::new(deck.package());
    parts.ensure_rel(
        deck.main_part(),
        xml_util::REL_TABLE_STYLES,
        "styles.xml",
        false,
    )?;
    parts.stage("ppt/styles.xml",format!(r#"<a:tblStyleLst xmlns:a="{}" def="sales"><a:tblStyle styleId="sales"/></a:tblStyleLst>"#,xml_util::NS_DML));
    let deck = reopen(&deck, &parts.into_patch_and_replay(false)?.0)?;
    let styles = deck.table_styles()?.unwrap();
    assert_eq!(styles.default_id.as_deref(), Some("sales"));
    assert!(styles.styles.contains_key("sales"));
    let png = PptxDeck::open(FIXTURE)?
        .package()
        .read_part("ppt/media/image.png")?;
    let crop = CropRect {
        left: 1000,
        ..Default::default()
    };
    let mut update = shape("Revised", 100_000);
    update.id = 2;
    let section_id = "{2BC74EEA-8535-449E-8EE2-2290FE41093F}".to_owned();
    let saved = edited(
        &deck,
        &[
            AddShape {
                slide_id: 256,
                shape: shape("Original", 100_000),
            },
            UpdateShape {
                slide_id: 256,
                shape: update,
            },
            MoveResizeRotateShape {
                slide_id: 256,
                shape_id: 2,
                xfrm: bounds(200_000),
            },
            AddPicture {
                slide_id: 256,
                bytes: png,
                svg_bytes: None,
                xfrm: bounds(2_000_000),
                alt_title: None,
                alt_desc: Some("Logo".into()),
                crop: None,
                effects: Default::default(),
            },
            UpdatePicture {
                slide_id: 256,
                shape_id: 3,
                bytes: None,
                svg_bytes: None,
                crop: Some(crop),
                alt_title: None,
                alt_desc: None,
                effects: None,
            },
            ReorderShapeZ {
                slide_id: 256,
                shape_id: 3,
                index: 0,
            },
            UpsertSection(SectionInfo {
                id: section_id.clone(),
                name: "One".into(),
                slide_ids: vec![256],
            }),
            DeleteSection { id: section_id },
        ],
    )?;
    let shapes = saved.shapes(256)?;
    assert!(matches!(shapes[0].kind,ShapeKind::Picture{crop:Some(c),..} if c==crop));
    assert_eq!(shapes[1].name, "Revised");
    assert_eq!(shapes[1].raw_xfrm, Some(bounds(200_000)));
    assert!(saved.sections().is_empty());
    Ok(())
}

#[test]
fn set_text_and_update_shape_rebind_live_jumps_and_preserve_metadata() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut text = body("jump");
    text.paragraphs[0].runs[0].hyperlink = Some(HyperlinkAction::SlideJump {
        rel_id: String::new(),
        target_slide_id: 257,
    });
    let saved = edited(
        &d,
        &[
            AddSlide {
                index: 1,
                layout_part: d.slides()[0].layout_part.clone().unwrap(),
            },
            AddShape {
                slide_id: 256,
                shape: shape("box", 1),
            },
            SetText {
                slide_id: 256,
                shape_id: 2,
                text,
            },
        ],
    )?;
    let mut node = saved.shapes(256)?.remove(0);
    let Some(HyperlinkAction::SlideJump {
        rel_id,
        target_slide_id: 257,
    }) = &first_run(&node).hyperlink
    else {
        panic!()
    };
    let stale = rel_id.clone();
    node.name = "renamed".into();
    let renamed = edited(
        &saved,
        &[UpdateShape {
            slide_id: 256,
            shape: Box::new(node),
        }],
    )?;
    assert_eq!(
        renamed.package().read_part_xml_utf8(SLIDE)?,
        saved
            .package()
            .read_part_xml_utf8(SLIDE)?
            .replace(r#"name="box""#, r#"name="renamed""#)
    );
    let mut node = renamed.shapes(256)?.remove(0);
    node.raw_xfrm = None;
    let ShapeKind::Shape { text: Some(t), .. } = &mut node.kind else {
        panic!()
    };
    t.paragraphs[0].runs[0].hyperlink = Some(HyperlinkAction::SlideJump {
        rel_id: stale.clone(),
        target_slide_id: 256,
    });
    let changed = edited(
        &renamed,
        &[UpdateShape {
            slide_id: 256,
            shape: Box::new(node),
        }],
    )?;
    let node = changed.shapes(256)?.remove(0);
    assert_eq!(node.raw_xfrm, None);
    assert!(
        matches!(&first_run(&node).hyperlink,Some(HyperlinkAction::SlideJump{target_slide_id:256,rel_id}) if rel_id!=&stale)
    );
    let rels = WorkingParts::new(changed.package()).read_rels(SLIDE)?;
    assert!(!rels.iter().any(|r| r.id == stale));
    let cleared = edited(
        &changed,
        &[SetText {
            slide_id: 256,
            shape_id: 2,
            text: body("plain"),
        }],
    )?;
    assert!(!WorkingParts::new(cleared.package())
        .read_rels(SLIDE)?
        .iter()
        .any(|r| r.rel_type == xml_util::REL_SLIDE));
    Ok(())
}
