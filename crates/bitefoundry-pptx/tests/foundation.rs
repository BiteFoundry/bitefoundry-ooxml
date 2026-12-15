use bitefoundry_opc::{self as opc, rels_source, resolve_rel_target};
use bitefoundry_pptx::{overlay::CONTENT_TYPES, theme::parse_color, xml_util::*, *};
use std::{collections::BTreeSet, fs};

fn reopen(bytes: Vec<u8>) -> PptxDeck {
    PptxDeck::from_bytes(bytes, OpcConfig::default()).unwrap()
}
fn fixture() -> PptxDeck {
    reopen(include_bytes!("../../bitefoundry-opc/tests/fixtures/deck_kr.pptx").to_vec())
}
fn patched(deck: &PptxDeck, w: WorkingParts<'_>) -> PptxDeck {
    let (patch, _) = w.into_patch_and_replay(false).unwrap();
    reopen(deck.save_patched_to_bytes(&patch).unwrap())
}
fn assert_package(pkg: &OpcPackage) {
    let types = parse(&pkg.read_part_xml_utf8(CONTENT_TYPES).unwrap()).unwrap();
    let w = WorkingParts::new(pkg);
    for part in pkg.entry_names() {
        if part == CONTENT_TYPES {
            continue;
        }
        let ext = part.rsplit('.').next().unwrap();
        assert!(
            types
                .children
                .iter()
                .any(|c| c.attr("PartName") == Some(&format!("/{part}"))
                    || c.attr("Extension") == Some(ext)),
            "untyped {part}"
        );
        if matches!(ext, "xml" | "rels") {
            parse(&w.read_utf8(part).unwrap()).unwrap();
        }
        if let Some(source) = rels_source(part) {
            assert!(source.is_empty() || w.has_part(&source));
            let mut ids = BTreeSet::new();
            for rel in w.read_rels(&source).unwrap() {
                assert!(ids.insert(rel.id.clone()));
                if !rel.is_external() {
                    let target = resolve_rel_target(&source, &rel.target).unwrap();
                    assert!(w.has_part(&target), "{part} -> {target}");
                }
            }
        }
    }
}
#[test]
fn korean_deck_notes_use_type_and_roundtrip_is_lossless() {
    let d = fixture();
    assert_eq!(
        (d.slides().len(), d.masters().len(), d.layouts().len()),
        (2, 1, 5)
    );
    let r = d.resolve_slide_inheritance(256).unwrap();
    assert_eq!(r.slide.theme_part.as_deref(), Some("ppt/theme/theme1.xml"));
    assert_eq!(r.slide.theme.font("+mj-lt", ""), Some("Calibri Light"));
    let notes = r.notes.unwrap();
    assert_eq!(
        notes.theme_part.as_deref(),
        Some("ppt/notesMasters/theme/theme2.xml")
    );
    assert_eq!(
        notes.master_part.as_deref(),
        Some("ppt/notesMasters/notesMaster1.xml")
    );
    let body = notes
        .placeholders
        .iter()
        .find(|p| p.placeholder.kind == "body")
        .unwrap();
    assert_eq!(body.placeholder.idx, Some(1));
    assert_eq!(
        body.master,
        Some(PlaceholderRef {
            kind: "body".into(),
            idx: Some(3)
        })
    );
    assert!(body.raw_xfrm.is_none());
    assert_eq!(body.effective_xfrm.unwrap().off_y, 3429000);
    assert_eq!(body.styles.levels[0].size_100pt, Some(1200));
    assert!(d.resolve_slide_inheritance(257).unwrap().notes.is_none());
    let (p, r) = d.apply_edits(&[], &Default::default()).unwrap();
    assert_eq!(p, PackagePatch::default());
    assert!(r.deltas.is_empty());
    let out = reopen(d.save_patched_to_bytes(&p).unwrap());
    assert_eq!(d.package().entry_names(), out.package().entry_names());
    for name in d.package().entry_names() {
        assert_eq!(
            d.package().read_part(name).unwrap(),
            out.package().read_part(name).unwrap(),
            "{name}"
        );
    }
}

fn ph(id: u32, attrs: &str, tx: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="ph"/><p:cNvSpPr/><p:nvPr><p:ph {attrs}/></p:nvPr></p:nvSpPr><p:spPr/>{tx}</p:sp>"#
    )
}
fn synthetic_slide(w: &mut WorkingParts<'_>, layout: u32, shapes: &str) {
    let path = "ppt/slides/slide1.xml";
    let rel = w
        .read_rels(path)
        .unwrap()
        .into_iter()
        .find(|r| r.rel_type == REL_SLIDE_LAYOUT)
        .unwrap();
    w.remove_rel(path, &rel.id).unwrap();
    w.ensure_rel(
        path,
        REL_SLIDE_LAYOUT,
        &format!("../slideLayouts/slideLayout{layout}.xml"),
        false,
    )
    .unwrap();
    w.stage(path,format!(r#"<p:sld xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" showMasterSp="0"><p:cSld><p:spTree>{shapes}</p:spTree></p:cSld></p:sld>"#));
}
#[test]
fn two_content_layout_keeps_both_positions_and_never_matches_sentinel() {
    let d = fixture();
    let mut w = WorkingParts::new(d.package());
    let shapes = ph(2, "type='body' idx='1'", "")
        + &ph(3, "type='body' idx='2'", "")
        + &ph(4, "type='title' idx='4294967295'", "")
        + &ph(5, "type='ctrTitle' idx='8'", "")
        + &ph(6, "type='body' idx='5'", "");
    synthetic_slide(&mut w, 4, &shapes);
    let d = patched(&d, w);
    let s = d.resolve_slide_inheritance(256).unwrap().slide;
    assert!(!s.visibility.show_master_sp);
    let p = &s.placeholders;
    assert_eq!(p[0].effective_xfrm.unwrap().off_x, 838200);
    assert_eq!(p[1].effective_xfrm.unwrap().off_x, 6172200);
    assert_eq!(p[2].effective_xfrm, None);
    assert_eq!(p[3].layout.as_ref().unwrap().kind, "title");
    assert_eq!(p[4].effective_xfrm, None);
    assert!(p.iter().all(|p| p.raw_xfrm.is_none()));
}
#[test]
fn blank_roundtrip_has_complete_package_and_master_links() {
    let deck = PptxDeck::blank().unwrap();
    let deck = reopen(
        deck.save_patched_to_bytes(&PackagePatch::default())
            .unwrap(),
    );
    assert_package(deck.package());
    assert_eq!(deck.slides().len(), 1);
    assert_eq!(deck.masters().len(), 1);
    assert_eq!(
        deck.layouts()
            .iter()
            .map(|l| l.name.as_deref().unwrap())
            .collect::<Vec<_>>(),
        [
            "Title",
            "TitleAndContent",
            "SectionHeader",
            "TwoContent",
            "Blank"
        ]
    );
    let size = &deck.summary().slide_size;
    assert_eq!((size.cx_emu, size.cy_emu), (12192000, 6858000));
    let slide = deck.resolve_slide_inheritance(256).unwrap().slide;
    let bg = slide.background.unwrap();
    assert!(bg.part_path.contains("slideMaster1"));
    assert_eq!(
        bg.effective_color,
        Some(RgbaColor {
            r: 255,
            g: 255,
            b: 255,
            a: 255
        })
    );
    assert_eq!(slide.theme.colors.len(), 12);
    assert_eq!(slide.theme.formats["fillStyleLst"].len(), 3);
    assert_eq!(slide.theme.font("+mn-ea", "Hang"), Some("Malgun Gothic"));
    assert!(deck.core_properties().unwrap().is_some());
}
#[test]
fn blank_title_uses_layout_only_and_nine_levels() -> Result<()> {
    let d = PptxDeck::blank()?;
    assert_eq!(d.slides()[0].layout_name.as_deref(), Some("Title"));
    assert_eq!(
        d.slides()[0].layout_part.as_ref(),
        Some(&d.layouts()[0].part_path)
    );
    assert!(d.shapes(256)?.is_empty());
    assert!(d.slide_resolved(256)?.slide.placeholders.is_empty());
    assert_eq!(
        d.table_styles()?.unwrap().default_id.as_deref(),
        Some("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}")
    );
    let types = parse(&d.package().read_part_xml_utf8(CONTENT_TYPES)?)?;
    assert!(types
        .children
        .iter()
        .any(|n| n.attr("PartName") == Some("/ppt/tableStyles.xml")
            && n.attr("ContentType")
                == Some(
                    "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"
                )));
    let title = &d.layouts()[0].placeholders;
    assert_eq!(title[0].placeholder.kind, "ctrTitle");
    assert_eq!(title[1].placeholder.kind, "subTitle");
    for l in [&d.layouts()[0], &d.layouts()[2]] {
        let xml = d.package().read_part_xml_utf8(&l.part_path)?;
        assert_eq!(xml.matches(r#"<a:spLocks noGrp="1"/>"#).count(), 2);
        for (ph, anchor) in l.placeholders.iter().zip(["ctr", "t"]) {
            let shape = &xml[ph.xml_span.start..ph.xml_span.end];
            assert!(shape.contains(&format!(r#"anchor="{anchor}""#)));
            for level in &ph.styles.levels {
                assert_eq!(level.align, Some(TextAlign::Center));
                assert_eq!(level.bullet, Some(BulletSpec::None));
            }
        }
    }
    let master = parse(&d.package().read_part_xml_utf8(&d.masters()[0].part_path)?)?;
    let styles = master.p("txStyles").unwrap();
    let main = parse(&d.package().read_part_xml_utf8(d.main_part())?)?;
    for list in [
        styles.p("titleStyle"),
        styles.p("bodyStyle"),
        styles.p("otherStyle"),
        main.p("defaultTextStyle"),
    ] {
        let list = list.unwrap();
        assert_eq!(list.children.len(), 9);
        let font = if list.name == "titleStyle" {
            "+mj"
        } else {
            "+mn"
        };
        for i in 1..=9 {
            let p = list.a(&format!("lvl{i}pPr")).unwrap();
            let r = p.a("defRPr").unwrap();
            assert_eq!(
                r.a("solidFill")
                    .unwrap()
                    .a("schemeClr")
                    .unwrap()
                    .attr("val"),
                Some("tx1")
            );
            assert_eq!(
                r.a("latin").unwrap().attr("typeface").unwrap(),
                format!("{font}-lt")
            );
            assert_eq!(
                r.a("ea").unwrap().attr("typeface").unwrap(),
                format!("{font}-ea")
            );
            if list.name == "bodyStyle" {
                assert_eq!(p.a("buChar").unwrap().attr("char"), Some("•"));
                assert!(p.num::<i32>("indent").unwrap() < 0);
                assert!(p.a("spcBef").is_some());
            }
        }
    }
    assert!(title[0]
        .styles
        .levels
        .iter()
        .all(|s| s.size_100pt == Some(4400)));
    let body = &d.layouts()[1].placeholders[1].styles.levels;
    assert_eq!(body[0].size_100pt, Some(2400));
    assert_eq!(body[8].size_100pt, Some(1400));
    Ok(())
}

#[test]
fn builtin_themes_apply_and_resolve_script_before_generic_face() -> Result<()> {
    let d = PptxDeck::blank()?;
    let themes = blank::builtin_themes();
    assert_eq!(
        themes.iter().map(|t| t.0).collect::<Vec<_>>(),
        [
            "Office Coral",
            "Executive Navy",
            "Slate Dark",
            "Emerald Clean",
            "Minimal Warm"
        ]
    );
    for &(name, xml) in themes {
        let edit = PptxEdit::ApplyTheme {
            master_part: d.masters()[0].part_path.clone(),
            theme_xml: xml.into(),
        };
        let (patch, _) = d.apply_edits(&[edit], &Default::default())?;
        let saved = reopen(d.save_patched_to_bytes(&patch)?);
        let t = saved.slide_resolved(256)?.slide.theme;
        assert_eq!(t.name, name);
        assert_eq!(t.colors.len(), 12);
        for list in [
            "fillStyleLst",
            "lnStyleLst",
            "effectStyleLst",
            "bgFillStyleLst",
        ] {
            assert_eq!(t.formats[list].len(), 3);
        }
        assert_ne!(t.font("+mj-lt", ""), t.font("+mn-lt", ""));
        let t = Theme::parse(&xml.replace(r#"typeface="""#, r#"typeface="Generic""#))?;
        for (script, face) in [
            ("Hang", "Malgun Gothic"),
            ("Jpan", "Yu Gothic"),
            ("Hans", "Microsoft YaHei"),
            ("Hant", "Microsoft JhengHei"),
        ] {
            assert_eq!(t.font("+mj-ea", script), Some(face));
            assert_eq!(t.font("+mn-cs", script), Some(face));
        }
        assert_eq!(t.font("+mn-ea", ""), Some("Generic"));
        assert_eq!(t.font("+mj-lt", "Hang"), t.font("+mj-lt", ""));
    }
    Ok(())
}

#[test]
fn omitted_placeholder_index_and_multiline_title() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let tx = "<p:txBody><a:p><a:r><a:t>First</a:t></a:r><a:br/><a:r><a:t>Second</a:t></a:r></a:p></p:txBody>";
    let shapes = ph(2, "type='title'", tx)
        + &ph(3, "type='body'", "")
        + &ph(4, "type='subTitle'", "")
        + &ph(5, "type='dt'", "")
        + &ph(6, "type='ftr'", "")
        + &ph(7, "type='sldNum'", "");
    synthetic_slide(&mut w, 1, &shapes);
    let saved = patched(&d, w);
    assert_eq!(saved.slides()[0].title.as_deref(), Some("First\nSecond"));
    #[cfg(feature = "tui")]
    {
        use ratatui::{buffer::Buffer, layout::Rect, widgets::Widget};
        let area = Rect::new(0, 0, 14, 1);
        let mut buf = Buffer::empty(area);
        tui::SlideDeckOutline::new(saved.slides(), &bitefoundry_theme::midnight_dark())
            .render(area, &mut buf);
        let line: String = buf.content.iter().map(|cell| cell.symbol()).collect();
        assert_eq!(line, "1 First Second");
    }
    let p = saved.slide_resolved(256)?.slide.placeholders;
    assert_eq!(p[0].layout.as_ref().unwrap().kind, "ctrTitle");
    for item in &p[1..3] {
        assert_eq!(item.layout.as_ref().unwrap().kind, "subTitle");
        assert_eq!(item.styles.levels[0].bullet, Some(BulletSpec::None));
    }
    assert!(p[3..].iter().all(|item| item.layout.is_none()));
    let mut w = WorkingParts::new(d.package());
    synthetic_slide(
        &mut w,
        1,
        &shapes.replace("First", " ").replace("Second", ""),
    );
    assert_eq!(patched(&d, w).slides()[0].title, None);
    Ok(())
}

#[test]
fn fill_and_replace_preserve_spaces_in_both_alternate_branches() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let tx = r#"<p:txBody><a:p><a:r><a:t keep="1">{{na</a:t></a:r><a:r><a:t>me}}</a:t></a:r><a:r><a:t xml:space='default'>word</a:t></a:r></a:p></p:txBody>"#;
    let s = ph(2, "type='title'", tx);
    synthetic_slide(
        &mut w,
        1,
        &format!(
            r#"<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:v="{NS_SVG_BLIP}"><mc:Choice Requires="v">{s}</mc:Choice><mc:Fallback>{s}</mc:Fallback></mc:AlternateContent>"#
        ),
    );
    assert_eq!(
        fill::fill_template(
            &mut w,
            d.main_part(),
            &[("name".into(), " A & B ".into())].into()
        )?,
        2
    );
    assert_eq!(
        fill::replace_text(&mut w, d.main_part(), "word", "two  words")?,
        2
    );
    let xml = w.read_utf8(&d.slides()[0].part_path)?;
    scan(&xml, None)?;
    assert_eq!(
        xml.matches(r#"<a:t keep="1" xml:space="preserve"> A &amp; B </a:t>"#)
            .count(),
        2
    );
    assert_eq!(
        xml.matches("<a:t xml:space='preserve'>two  words</a:t>")
            .count(),
        2
    );
    assert_eq!(xml.matches("xml:space=").count(), 4);
    Ok(())
}

#[test]
fn default_master_layout_slide_paragraph_and_run_cascade() {
    let d = PptxDeck::blank().unwrap();
    let mut w = WorkingParts::new(d.package());
    let path = d.main_part();
    let extra = r#"<p:defaultTextStyle><a:lvl9pPr><a:defRPr lang="ko-KR" sz="800"/></a:lvl9pPr></p:defaultTextStyle>"#;
    let xml = w.read_utf8(path).unwrap();
    let defaults = parse(&xml).unwrap().p("defaultTextStyle").unwrap().range();
    w.stage(path, splice(&xml, vec![(defaults, extra.into())]).unwrap());
    let master = d.masters()[0].part_path.as_str();
    let xml = w.read_utf8(master).unwrap();
    let level = parse(&xml)
        .unwrap()
        .p("txStyles")
        .unwrap()
        .p("bodyStyle")
        .unwrap()
        .a("lvl9pPr")
        .unwrap()
        .range();
    let replacement = r#"<a:lvl9pPr><a:lnSpc><a:spcPct val="120%"/></a:lnSpc><a:buChar char="x"/><a:defRPr sz="1400" b="1"/></a:lvl9pPr>"#;
    w.stage(
        master,
        splice(&xml, vec![(level, replacement.into())]).unwrap(),
    );
    let layout = &d.layouts()[1].part_path;
    let xml = w.read_utf8(layout).unwrap();
    let root = parse(&xml).unwrap();
    let x = root
        .p("cSld")
        .unwrap()
        .p("spTree")
        .unwrap()
        .children
        .last()
        .unwrap()
        .p("spPr")
        .unwrap()
        .a("xfrm")
        .unwrap();
    w.stage(
        layout,
        splice(&xml, vec![(x.range(), String::new())])
            .unwrap()
            .replace(
                "<a:lstStyle/>",
                r#"<a:lstStyle><a:lvl9pPr><a:lnSpc/><a:spcAft><a:spcPct val="112.5%"/></a:spcAft><a:defRPr i="1"/></a:lvl9pPr></a:lstStyle>"#,
            )
            .replace(
                "</p:sldLayout>",
                r#"<p:clrMapOvr><a:overrideClrMapping tx1="accent1"/></p:clrMapOvr></p:sldLayout>"#,
            ),
    );
    let tx = r#"<p:txBody><a:bodyPr/><a:lstStyle><a:lvl9pPr marL="333"><a:buNone/></a:lvl9pPr></a:lstStyle><a:p/></p:txBody>"#;
    synthetic_slide(&mut w, 2, &ph(2, "idx='1'", tx));
    let d = patched(&d, w);
    let s = d.resolve_slide_inheritance(256).unwrap().slide;
    assert_eq!(s.color_map["tx1"], "accent1");
    let p = &s.placeholders[0];
    assert_eq!(p.master.as_ref().unwrap().kind, "body");
    assert_eq!(p.raw_xfrm, None);
    assert_eq!(p.effective_xfrm.unwrap().off_y, 1600000);
    let para=parse(&format!(r#"<a:p xmlns:a="{NS_DML}"><a:pPr lvl="8" algn="ctr"><a:defRPr b="0"/></a:pPr><a:r><a:rPr u="sng"/></a:r></a:p>"#)).unwrap();
    let style = p.styles.resolve(&para, para.a("r"));
    assert_eq!(style.lang.as_deref(), Some("ko-KR"));
    assert_eq!(style.line_spacing, Some(TextSpacing::Percent(120000)));
    assert_eq!(style.space_after, Some(TextSpacing::Percent(112500)));
    assert_eq!(style.size_100pt, Some(1400));
    assert_eq!(style.bold, Some(false));
    assert_eq!(style.italic, Some(true));
    assert_eq!(style.margin_left, Some(333));
    assert_eq!(style.bullet, Some(BulletSpec::None));
    assert_eq!(style.align, Some(TextAlign::Center));
    assert_eq!(style.underline.as_deref(), Some("sng"));
}

#[test]
fn alternate_content_retains_original_offsets_and_all_other_branches() {
    let xml = format!(
        "\u{feff}{}",
        format_args!(
            r#"<root xmlns:z="{NS_MC}" xmlns:g="{NS_SVG_BLIP}" xmlns:unknown="urn:unsupported">
 <z:AlternateContent><z:Choice Requires="unknown g"><g:svgBlip keep="yes"/></z:Choice>
 <z:Choice Requires="g"><g:svgBlip foo = '원본' other="1"/></z:Choice>
 <z:Choice Requires="g"><g:later/></z:Choice>
 <z:Fallback><plain/></z:Fallback></z:AlternateContent><extLst/></root>"#
        )
    );
    let all = scan(&xml, None).unwrap();
    let wrapper = &all.children[0];
    assert_eq!(
        resolve_alternate_content(wrapper, &[]).unwrap().name,
        "Fallback"
    );
    let selected = parse(&xml).unwrap();
    let svg = &selected.children[0];
    assert!(svg.is(
        "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
        "svgBlip"
    ));
    let tag = patch_attr(svg.open(&xml), "foo", Some("A'&")).unwrap();
    let edited = splice(&xml, vec![(svg.range(), tag)]).unwrap();
    assert_eq!(edited, xml.replace("원본", "A&apos;&amp;"));
    let rebound = xml.replace("Requires=\"g\"", "xmlns:g=\"urn:no\" Requires=\"g\"");
    assert_eq!(parse(&rebound).unwrap().children[0].name, "plain");
    let mut used = BTreeSet::new();
    let guid = next_guid("id", &mut used);
    assert_eq!(&guid[15..16], "8");
    assert_ne!(next_guid("id", &mut used), guid);
}

#[test]
fn drawingml_colors_apply_transforms_in_order() {
    let deck = PptxDeck::blank().unwrap();
    let s = deck.resolve_slide_inheritance(256).unwrap().slide;
    let root=parse(&format!(r#"<p:sld xmlns:p="{NS_PML}" xmlns:a="{NS_DML}"><p:clrMapOvr><a:overrideClrMapping tx1="lt1"/></p:clrMapOvr></p:sld>"#)).unwrap();
    let map = theme::color_map(&root, &s.color_map, &s.color_map);
    let color = |xml: &str| {
        let n = parse(&format!(
            r#"<a:solidFill xmlns:a="{NS_DML}">{xml}</a:solidFill>"#
        ))
        .unwrap();
        let spec = parse_color(&n.children[0]).unwrap();
        let c = s
            .theme
            .resolve(
                &spec,
                &map,
                Some(RgbaColor {
                    r: 1,
                    g: 2,
                    b: 3,
                    a: 42,
                }),
            )
            .unwrap();
        [c.r, c.g, c.b, c.a]
    };
    assert_eq!(color("<a:schemeClr val='tx1'/>"), [255; 4]);
    assert_eq!(color("<a:schemeClr val='phClr'/>"), [1, 2, 3, 42]);
    assert_eq!(
        color("<a:srgbClr val='FF0000'><a:alpha val='80%'/><a:alphaMod val='50000'/><a:alphaOff val='-20%'/><a:hueOff val='7200000'/><a:hueMod val='200%'/></a:srgbClr>"),
        [0, 0, 255, 51]
    );
    assert_eq!(
        color("<a:srgbClr val='00FF00'><a:sat val='0'/><a:lum val='25%'/><a:sat val='100%'/><a:hueOff val='-7200000'/></a:srgbClr>"),
        [128, 0, 0, 255]
    );
    assert_eq!(
        color("<a:srgbClr val='FF00FF'><a:hueMod val='50%'/><a:alphaOff val='-50%'/></a:srgbClr>"),
        [0, 255, 128, 128]
    );
    assert_eq!(color("<a:srgbClr val='FF0000'><a:lumMod val='50000'/><a:lumOff val='25000'/><a:alpha val='50%'/></a:srgbClr>"),[255,0,0,128]);
    assert_eq!(
        color("<a:srgbClr val='FF0000'><a:lumOff val='25000'/><a:lumMod val='50000'/></a:srgbClr>"),
        [191, 0, 0, 255]
    );
    assert_eq!(color("<a:sysClr val='window' lastClr='000000'><a:tint val='50000'/><a:shade val='50000'/></a:sysClr>"),[137,137,137,255]);
    assert_eq!(color("<a:prstClr val='dkBlue'/>"), [0, 0, 139, 255]);
    assert_eq!(color("<a:hslClr hue='7200000' sat='100%' lum='50000'><a:satMod val='0'/><a:satOff val='50000'/></a:hslClr>"),[64,191,64,255]);
    assert_eq!(
        color("<a:scrgbClr r='0' g='50000' b='100000'/>"),
        [0, 188, 255, 255]
    );
}
#[test]
fn relative_theme_fill_transforms_use_the_placeholder_color() -> Result<()> {
    let theme = Theme::parse(&format!(
        r#"<a:theme xmlns:a="{NS_DML}"><a:themeElements><a:fmtScheme><a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"><a:hueOff val="7200000"/><a:alphaMod val="50%"/></a:schemeClr></a:solidFill>
    </a:fillStyleLst></a:fmtScheme></a:themeElements></a:theme>"#
    ))?;
    let original = RgbaColor {
        r: 255,
        g: 0,
        b: 0,
        a: 80,
    };
    assert_eq!(
        theme.solid_fill(1, &ColorMap::new(), Some(original)),
        Some(RgbaColor {
            r: 0,
            g: 255,
            b: 0,
            a: 40
        })
    );
    Ok(())
}

#[test]
fn overlay_collapses_changes_and_replays_only_final_values() {
    let d = fixture();
    let mut w = WorkingParts::new(d.package());
    let p = "ppt/media/image2.png";
    assert_eq!(
        w.next_part_path("ppt/media/image", "png"),
        "ppt/media/image1.png"
    );
    w.stage(p, b"before".to_vec());
    w.stage(&p.to_uppercase(), b"after".to_vec());
    assert_eq!(w.read(p).unwrap(), b"after");
    w.remove(&p.to_uppercase());
    assert!(!w.part_names().contains(p));
    assert!(!w.has_part(p));
    assert_eq!(
        w.into_patch_and_replay(false).unwrap(),
        (PackagePatch::default(), EditReplay::default())
    );
    let mut w = WorkingParts::new(d.package());
    w.stage("PPT/MEDIA/image.png", vec![1]);
    w.stage(p, vec![2]);
    let id = w.ensure_rel(p, REL_IMAGE, "image.png", false).unwrap();
    assert_eq!(w.ensure_rel(p, REL_IMAGE, "image.png", false).unwrap(), id);
    w.remove_rel(p, &id).unwrap();
    assert!(w.read_rels(p).unwrap().is_empty());
    w.remove(&opc::rels_path_for(p));
    w.remove("docProps/custom.xml");
    let (patch, replay) = w.into_patch_and_replay(false).unwrap();
    assert_eq!(replay.deltas.len(), 3);
    let out = reopen(d.save_patched_to_bytes(&patch).unwrap());
    for delta in replay.deltas {
        assert_eq!(delta.before, d.package().read_part(&delta.part).ok());
        assert_eq!(delta.after, out.package().read_part(&delta.part).ok());
    }
}
#[test]
fn metadata_batch_and_modify_protection() {
    let d = PptxDeck::blank().unwrap();
    let mut w = WorkingParts::new(d.package());
    let path = d.main_part();
    let xml=w.read_utf8(path).unwrap().replace("</p:presentation>",r#"<p:custShowLst><p:custShow name="show" id="7"><p:sldLst><p:sld r:id="rId3"/></p:sldLst></p:custShow></p:custShowLst>
 <p:modifyVerifier hashData="x"/><p:extLst><p:ext uri="custom"><s:sectionLst xmlns:s="http://schemas.microsoft.com/office/powerpoint/2010/main"><s:section id="A" name="Intro"><s:sldIdLst><s:sldId id="256"/></s:sldIdLst></s:section></s:sectionLst></p:ext></p:extLst></p:presentation>"#);
    w.stage(path, xml.clone());
    let d = patched(&d, w);
    assert_eq!(d.slides()[0].section.as_deref(), Some("Intro"));
    assert_eq!(d.custom_shows()[0].slide_rel_ids, ["rId3"]);
    assert_eq!(d.custom_shows_full().unwrap()[0].slide_ids, [256]);
    let edits = [
        PptxEdit::SetCoreProperties(CoreProperties {
            title: Some("한글 <&>".into()),
            ..Default::default()
        }),
        PptxEdit::SetCoreProperties(CoreProperties {
            creator: Some("me".into()),
            ..Default::default()
        }),
    ];
    assert_eq!(
        d.apply_edits(&edits, &Default::default()),
        Err(PptxError::Protected)
    );
    let (patch, r) = d
        .apply_edits(
            &edits,
            &EditOptions {
                force_unprotect: true,
                ..Default::default()
            },
        )
        .unwrap();
    assert_eq!(r.deltas.len(), 2);
    let d = reopen(d.save_patched_to_bytes(&patch).unwrap());
    assert_eq!(
        d.package().read_part_xml_utf8(path).unwrap(),
        xml.replace(r#"<p:modifyVerifier hashData="x"/>"#, "")
    );
    let core = d.core_properties().unwrap().unwrap();
    assert_eq!(core.title.as_deref(), Some("한글 <&>"));
    assert_eq!(core.creator.as_deref(), Some("me"));
    let (patch, _) = d
        .apply_edits(
            &[PptxEdit::DeleteSlide { slide_id: 256 }],
            &Default::default(),
        )
        .unwrap();
    let deleted = reopen(d.save_patched_to_bytes(&patch).unwrap());
    assert!(deleted.slides().is_empty());
    assert!(deleted.sections()[0].slide_ids.is_empty());
    assert!(deleted.custom_shows()[0].slide_rel_ids.is_empty());
    assert_package(deleted.package());
}

fn signed_pptm() -> Vec<u8> {
    let d = PptxDeck::blank().unwrap();
    let mut w = WorkingParts::new(d.package());
    w.ensure_rel(d.main_part(), REL_VBA_PROJECT, "vbaProject.bin", false)
        .unwrap();
    w.ensure_ct_override(d.main_part(), blank::PPTM_CT).unwrap();
    w.ensure_ct_default("bin", "application/vnd.ms-office.vbaProject")
        .unwrap();
    w.stage("ppt/vbaProject.bin", vec![0, 1, 2]);
    for (kind, file) in [
        ("pptVbaData", "data.xml"),
        ("vbaProjectSignatureAgile", "signature.bin"),
    ] {
        w.ensure_rel(
            "ppt/vbaProject.bin",
            &format!("http://schemas.microsoft.com/office/2006/relationships/{kind}"),
            file,
            false,
        )
        .unwrap();
        w.stage(&format!("ppt/{file}"), "<dummy/>");
        w.ensure_ct_override(&format!("ppt/{file}"), "application/test")
            .unwrap();
    }
    w.ensure_rel(
        "",
        "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin",
        "_xmlsignatures/origin.sigs",
        false,
    )
    .unwrap();
    w.stage("_xmlsignatures/origin.sigs", vec![]);
    w.ensure_ct_override(
        "_xmlsignatures/origin.sigs",
        "application/vnd.openxmlformats-package.digital-signature-origin",
    )
    .unwrap();
    d.save_patched_to_bytes(&w.into_patch_and_replay(false).unwrap().0)
        .unwrap()
}
#[test]
fn signature_guard_and_explicit_macro_consent() {
    let bytes = signed_pptm();
    let dir = std::env::temp_dir().join(format!(
        "pptx-foundation-{}-{}",
        std::process::id(),
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap()
            .as_nanos()
    ));
    fs::create_dir(&dir).unwrap();
    let path = dir.join("signed.pptm");
    let copy = dir.join("copy.pptm");
    let stripped = dir.join("out.pptx");
    fs::write(&path, &bytes).unwrap();
    let d = PptxDeck::open(&path).unwrap();
    assert!(d.is_digitally_signed() && d.has_vba_macros());
    assert!(d.apply_edits(&[], &Default::default()).is_err());
    let mut opts = EditOptions {
        strip_signatures: true,
        ..Default::default()
    };
    let (p, r) = d.apply_edits(&[], &opts).unwrap();
    assert!(r
        .deltas
        .iter()
        .any(|d| d.part.ends_with(".sigs") && d.after.is_none()));
    assert_eq!(
        d.save_patched(&path, &p),
        Err(PptxError::SignedOriginalOverwrite)
    );
    assert_eq!(
        d.save_patched(&stripped, &p),
        Err(PptxError::MacroLossRequiresConsent)
    );
    assert!(!stripped.exists());
    d.save_patched(&copy, &p).unwrap();
    let unsigned = PptxDeck::open(&copy).unwrap();
    assert!(!unsigned.is_digitally_signed() && unsigned.has_vba_macros());
    assert_package(unsigned.package());
    assert_eq!(
        unsigned.package().read_part("ppt/vbaProject.bin").unwrap(),
        [0, 1, 2]
    );
    opts.strip_macros = true;
    let (p, _) = d.apply_edits(&[], &opts).unwrap();
    d.save_patched(&stripped, &p).unwrap();
    let out = PptxDeck::open(&stripped).unwrap();
    assert!(!out.has_vba_macros() && !out.is_digitally_signed());
    assert_package(out.package());
    let ct = out.package().read_part_xml_utf8(CONTENT_TYPES).unwrap();
    assert!(ct.contains(blank::PPTX_CT));
    assert!(!ct.contains("bin"));
    assert!(!out.package().has_part("ppt/data.xml"));
    assert_eq!(fs::read(&path).unwrap(), bytes);
    for f in [path, copy, stripped] {
        fs::remove_file(f).unwrap()
    }
    fs::remove_dir(dir).unwrap();
}

#[test]
fn template_and_slideshow_content_types() {
    let d = PptxDeck::blank().unwrap();
    for kind in ["slideshow", "template"] {
        for macros in [false, true] {
            let mut w = WorkingParts::new(d.package());
            let ct = if macros {
                format!("application/vnd.ms-powerpoint.{kind}.macroEnabled.main+xml")
            } else {
                format!(
                    "application/vnd.openxmlformats-officedocument.presentationml.{kind}.main+xml"
                )
            };
            if macros {
                w.stage("ppt/vbaProject.bin", vec![1u8, 2, 3]);
                w.ensure_rel(
                    d.main_part(),
                    xml_util::REL_VBA_PROJECT,
                    "vbaProject.bin",
                    false,
                )
                .unwrap();
            }
            w.ensure_ct_override(d.main_part(), &ct).unwrap();
            let types = w.read_utf8(CONTENT_TYPES).unwrap().replace(
                &format!("ContentType=\"{ct}\""),
                &format!("xmlns:m='urn:private' m:keep='yes' ContentType = '{ct}'"),
            );
            w.stage(CONTENT_TYPES, types.clone());
            let t = patched(&d, w);
            let (p, _) = t.apply_edits(&[], &Default::default()).unwrap();
            let out = reopen(t.save_patched_to_bytes(&p).unwrap());
            let expected = types.replace(
                &ct,
                if macros {
                    blank::PPTM_CT
                } else {
                    blank::PPTX_CT
                },
            );
            assert_eq!(
                out.package().read_part_xml_utf8(CONTENT_TYPES).unwrap(),
                expected
            );
            assert_eq!(
                template::presentation_content_type(
                    &WorkingParts::new(out.package()),
                    out.main_part()
                )
                .unwrap()
                .unwrap(),
                if macros {
                    blank::PPTM_CT
                } else {
                    blank::PPTX_CT
                }
            );
        }
    }
}
#[test]
fn media_headers() {
    use media::*;
    for (bytes, mime) in [
        (&b"GIF89a\x02\0\x03\0"[..], "image/gif"),
        (
            b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\0\x02\0\0\0\x03",
            "image/png",
        ),
        (b"BM............\x0c\0\0\0\x02\0\x03\0", "image/bmp"),
        (b"RIFF....WEBPVP8X........\x01\0\0\x02\0\0", "image/webp"),
        (
            b"\xff\xd8\xff\xe0\0\x04..\xff\xc2\0\x08\x08\0\x03\0\x02",
            "image/jpeg",
        ),
        (
            b"<?xml version='1.0'?><svg viewBox='-1, 0 2 3'/>",
            "image/svg+xml",
        ),
    ] {
        assert_eq!(
            sniff_image(bytes),
            Some(ImageInfo {
                width: 2,
                height: 3,
                mime
            })
        );
        assert_eq!(sniff_image(&bytes[..bytes.len() / 2]), None);
    }
}

#[test]
fn xml_depth_boundary_counts_empty_elements() {
    let nested = |n| "<x>".repeat(n) + "<leaf/>" + &"</x>".repeat(n);
    assert!(parse(&nested(255)).is_ok());
    assert!(
        matches!(scan(&nested(256), None), Err(PptxError::InvalidPptx(s)) if s == "XML nesting depth limit exceeded")
    );
}

#[test]
fn conflicting_image_extension_and_equivalent_internal_targets() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let part = "ppt/media/image1.svg";
    let slide = &d.slides()[0].part_path;
    w.ensure_ct_default("svg", "application/octet-stream")?;
    w.ensure_ct_for_part(part, "svg", "image/svg+xml")?;
    let ct = parse(&w.read_utf8(CONTENT_TYPES)?)?;
    assert!(ct
        .children
        .iter()
        .any(|n| n.attr("Extension") == Some("svg")
            && n.attr("ContentType") == Some("application/octet-stream")));
    assert!(ct
        .children
        .iter()
        .any(|n| n.attr("PartName") == Some("/ppt/media/image1.svg")
            && n.attr("ContentType") == Some("image/svg+xml")));
    assert_eq!(
        w.ensure_rel(slide, REL_IMAGE, "../media/image1.svg", false)?,
        w.ensure_rel(slide, REL_IMAGE, "/PPT/media/image1.svg", false)?
    );
    Ok(())
}

#[test]
fn protected_template_noop_and_macro_enabled_content_type_without_project() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let main = d.main_part();
    w.stage(
        main,
        w.read_utf8(main)?.replace(
            "</p:presentation>",
            r#"<p:modifyVerifier hashData="x"/></p:presentation>"#,
        ),
    );
    w.ensure_ct_override(
        main,
        "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
    )?;
    let protected = patched(&d, w);
    assert!(protected
        .apply_edits(&[], &Default::default())?
        .1
        .deltas
        .is_empty());
    let mut w = WorkingParts::new(d.package());
    w.ensure_ct_override(main, blank::PPTM_CT)?;
    let enabled = patched(&d, w);
    assert!(!enabled.has_vba_macros());
    let dst = std::env::temp_dir().join(format!("no-project-{}.pptx", std::process::id()));
    assert_eq!(
        enabled.save_patched(&dst, &Default::default()),
        Err(PptxError::MacroLossRequiresConsent)
    );
    Ok(())
}
