use bitefoundry_opc::{rels_path_for, resolve_rel_target};
use bitefoundry_pptx::{
    blank::{PPTM_CT, PPTX_CT},
    charts::{read_charts, upsert_chart},
    media::svg_view_box,
    notes_comments::{add_comment, read_comments, read_notes, set_notes},
    overlay::CONTENT_TYPES,
    sanitize::sanitize,
    slide_ops::*,
    template::{instantiate, presentation_content_type},
    xml_util::*,
    *,
};

const MAIN: &str = "ppt/presentation.xml";
const SLIDE: &str = "ppt/slides/slide1.xml";
const SECOND: &str = "ppt/slides/slide2.xml";
const LAYOUT: &str = "ppt/slideLayouts/slideLayout1.xml";
const MASTER: &str = "ppt/slideMasters/slideMaster1.xml";
const NOTES: &str = "ppt/notesSlides/notesSlide1.xml";

fn reopen(deck: &PptxDeck, w: WorkingParts<'_>) -> Result<PptxDeck> {
    let (patch, _) = w.into_patch_and_replay(false)?;
    PptxDeck::from_bytes(deck.save_patched_to_bytes(&patch)?, Default::default())
}

fn append_xml(w: &mut WorkingParts<'_>, part: &str, xml: &str) -> Result<()> {
    let mut source = w.read_utf8(part)?;
    source.insert_str(parse(&source)?.close, xml);
    w.stage(part, source);
    Ok(())
}

fn properties(w: &mut WorkingParts<'_>) -> Result<()> {
    for (name, kind) in [
        ("core", REL_CORE),
        ("app", "urn:office/extended-properties"),
        ("custom", "urn:office/custom-properties"),
    ] {
        let path = format!("docProps/{name}.xml");
        w.stage(&path, "<private/>");
        w.ensure_ct_override(&path, "application/xml")?;
        w.ensure_rel("", kind, &path, false)?;
        w.ensure_rel(&path, REL_HYPERLINK, "https://example.org", true)?;
    }
    w.stage("customXml/item1.xml", "<business/>");
    w.ensure_rel(
        "",
        "urn:office/custom-properties",
        "customXml/item1.xml",
        false,
    )?;
    Ok(())
}

fn check_clean(pkg: &OpcPackage) -> Result<()> {
    let w = WorkingParts::new(pkg);
    for name in ["core", "app", "custom"] {
        let path = format!("docProps/{name}.xml");
        assert!(!w.has_part(&path));
        assert!(!w.has_part(&rels_path_for(&path)));
        assert!(!w.read_utf8(CONTENT_TYPES)?.contains(&path));
        assert!(!w.read_rels("")?.iter().any(|r| r.target.ends_with(&path)));
    }
    assert_eq!(w.read_utf8("customXml/item1.xml")?, "<business/>");
    Ok(())
}

#[test]
fn doc_props_cleans_unlinked_and_embedded_properties_only() -> Result<()> {
    let pkg = OpcPackage::create(&[
        (CONTENT_TYPES, br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#),
        ("xl/workbook.xml", b"<workbook/>"),
    ])?;
    let mut book = WorkingParts::new(&pkg);
    book.ensure_rel("", REL_OFFICE_DOCUMENT, "xl/workbook.xml", false)?;
    properties(&mut book)?;
    let bytes = pkg.save_patched_to_bytes(&book.into_patch_and_replay(false)?.0)?;

    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    properties(&mut w)?;
    let core = w
        .read_rels("")?
        .into_iter()
        .find(|r| r.rel_type == REL_CORE)
        .unwrap();
    w.remove_rel("", &core.id)?;
    w.stage("ppt/printerSettings/printerSettings1.bin", [1, 2]);
    w.stage("ppt/tags/tag1.xml", "<tags/>");
    w.stage("docProps/thumbnail.jpeg", [3]);
    w.ensure_rel("", "urn:office/thumbnail", "docProps/thumbnail.jpeg", false)?;
    set_notes(&mut w, SLIDE, &TextBody::default())?;
    add_comment(&mut w, SLIDE, "A", "Keep", &CommentAnchor::Slide)?;
    add_slide(&mut w, MAIN, 1, LAYOUT)?;
    set_slide_hidden(&mut w, SECOND, true)?;
    upsert_chart(
        &mut w,
        SLIDE,
        None,
        None,
        &ChartEditPayload {
            series: Some(vec![ChartSeriesData {
                name: "Sales".into(),
                categories: vec!["Jan".into()],
                values: vec![Some(1.)],
                ..Default::default()
            }]),
            workbook_bytes: Some(bytes.clone()),
            ..Default::default()
        },
    )?;
    let path = read_charts(&w, SLIDE)?.remove(0).workbook_part.unwrap();
    let opaque = "ppt/data/book.bin";
    w.stage(opaque, bytes.clone());
    w.ensure_ct_override(
        opaque,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )?;
    let extra = "ppt/embeddings/other.XLSX";
    w.stage(extra, bytes.clone());
    let staged = reopen(&d, w)?;
    let mut w = WorkingParts::new(staged.package());
    sanitize(&mut w, MAIN, false, false, false, false, false)?;
    assert!(w.has_part("docProps/core.xml"));
    assert_eq!(w.read(&path)?, bytes);
    sanitize(&mut w, MAIN, true, false, false, false, false)?;
    assert!(read_notes(&w, SLIDE)?.is_some());
    assert_eq!(read_comments(&w, SLIDE)?.len(), 1);
    assert!(w.has_part(SECOND));
    assert_eq!(w.read("ppt/printerSettings/printerSettings1.bin")?, [1, 2]);
    assert_eq!(w.read_utf8("ppt/tags/tag1.xml")?, "<tags/>");
    assert_eq!(w.read("docProps/thumbnail.jpeg")?, [3]);
    let saved = reopen(&staged, w)?;
    check_clean(saved.package())?;
    for part in [&*path, opaque, extra] {
        let book = OpcPackage::from_bytes(saved.package().read_part(part)?, Default::default())?;
        check_clean(&book)?;
        assert_eq!(book.read_part("xl/workbook.xml")?, b"<workbook/>");
        assert_eq!(WorkingParts::new(&book).read_rels("")?.len(), 1);
    }
    let mut again = WorkingParts::new(saved.package());
    sanitize(&mut again, MAIN, true, false, false, false, false)?;
    assert!(again.into_patch_and_replay(false)?.1.deltas.is_empty());
    Ok(())
}

#[test]
fn remove_hidden_slide_jumps_without_breaking_notes_backlinks() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    add_slide(&mut w, MAIN, 1, LAYOUT)?;
    set_notes(&mut w, SLIDE, &TextBody::default())?;
    set_notes(&mut w, SECOND, &TextBody::default())?;
    set_slide_hidden(&mut w, SECOND, true)?;
    for src in [SLIDE, LAYOUT, MASTER, NOTES] {
        let kind = if src == MASTER {
            REL_HYPERLINK
        } else {
            REL_SLIDE
        };
        let id = w.ensure_rel(src, kind, "../slides/Slide2.xml", false)?;
        let keep = w.ensure_rel(src, REL_HYPERLINK, "https://example.org", true)?;
        append_xml(
            &mut w,
            src,
            &format!(
                r#"<a:rPr xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><a:hlinkClick r:id="{id}" action="ppaction://hlinksldjump"/><a:hlinkMouseOver r:id="{keep}"/></a:rPr>"#
            ),
        )?;
    }
    sanitize(&mut w, MAIN, false, false, false, false, true)?;
    let saved = reopen(&d, w)?;
    let w = WorkingParts::new(saved.package());
    assert!(!w.has_part(SECOND));
    assert!(!w.has_part(&rels_path_for(SECOND)));
    assert!(!w.has_part("ppt/notesSlides/notesSlide2.xml"));
    assert!(!w.read_utf8(CONTENT_TYPES)?.contains(SECOND));
    for src in [SLIDE, LAYOUT, MASTER, NOTES] {
        let xml = w.read_utf8(src)?;
        assert!(!xml.contains("hlinkClick"));
        assert!(xml.contains("hlinkMouseOver"));
        let rels = w.read_rels(src)?;
        assert!(!rels.iter().any(|r| r.target.contains("Slide2")));
        assert!(rels.iter().any(|r| r.is_external()));
    }
    let back = w
        .read_rels(NOTES)?
        .into_iter()
        .find(|r| r.rel_type == REL_SLIDE)
        .unwrap();
    assert_eq!(resolve_rel_target(NOTES, &back.target)?, SLIDE);
    Ok(())
}

#[test]
fn section_membership_tracks_insertion_and_moves() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let second = add_slide(&mut w, MAIN, 1, LAYOUT)?;
    for (name, id) in [("One", 256), ("Two", second)] {
        upsert_section(
            &mut w,
            MAIN,
            &SectionInfo {
                name: name.into(),
                id: name.into(),
                slide_ids: vec![id],
            },
        )?;
    }
    let first = add_slide(&mut w, MAIN, 0, LAYOUT)?;
    let copy = duplicate_slide(&mut w, MAIN, 256, 2)?;
    let saved = reopen(&d, w)?;
    assert_eq!(saved.sections()[0].slide_ids, [first, 256, copy]);
    assert_eq!(saved.sections()[1].slide_ids, [second]);
    let mut w = WorkingParts::new(saved.package());
    reorder_slide(&mut w, MAIN, 256, 0)?;
    reorder_slide(&mut w, MAIN, first, 3)?;
    let moved = reopen(&saved, w)?;
    assert_eq!(moved.sections()[0].slide_ids, [256, copy]);
    assert_eq!(moved.sections()[1].slide_ids, [second, first]);
    assert_eq!(
        moved
            .slides()
            .iter()
            .map(|s| s.slide_id)
            .collect::<Vec<_>>(),
        [256, copy, second, first]
    );
    Ok(())
}

#[test]
fn prune_only_targeted_effects_and_empty_lists() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    append_xml(
        &mut w,
        SLIDE,
        r#"<p:timing><p:tnLst><p:par><p:cTn>
        <p:stCondLst><p:cond><p:tgtEl><p:spTgt spid="7"/></p:tgtEl></p:cond></p:stCondLst>
        <p:endCondLst/><p:childTnLst>
        <p:anim><p:cBhvr><p:tgtEl><p:spTgt spid="7"/></p:tgtEl></p:cBhvr></p:anim>
        </p:childTnLst></p:cTn></p:par>
        <p:seq><p:cTn><p:childTnLst><p:set><p:cBhvr><p:tgtEl><p:spTgt spid="8"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:seq>
        </p:tnLst><p:extLst><p:ext uri="custom"><p:spTgt spid="7"/></p:ext></p:extLst></p:timing>"#,
    )?;
    prune_timing_for_shapes(&mut w, SLIDE, &[7])?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(parse(&xml)?.p("timing").is_some());
    assert!(xml.contains(r#"spid="8""#));
    for tag in ["stCondLst", "endCondLst", "p:anim", r#"spid="7""#] {
        assert!(!xml.contains(tag), "{tag}");
    }
    assert_eq!(xml.matches("<p:childTnLst").count(), 1);
    prune_timing_for_shapes(&mut w, SLIDE, &[8])?;
    assert!(!w.read_utf8(SLIDE)?.contains("childTnLst"));
    Ok(())
}

#[test]
fn transitions_replace_the_whole_single_child_alternate_content() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let original = w.read_utf8(SLIDE)?;
    let mut spec = TransitionSpec {
        kind: "vortex".into(),
        duration_ms: Some(350),
        advance_ms: Some(900),
        ..Default::default()
    };
    set_transition(&mut w, SLIDE, Some(&spec))?;
    let xml = w.read_utf8(SLIDE)?;
    let root = parse(&xml)?;
    let t = root.p("transition").unwrap();
    assert!(t.child(NS_P14, "vortex").is_some());
    assert_eq!(t.attr_ns(NS_P14, "dur"), Some("350"));
    let raw = scan(&xml, None)?;
    let alt = raw.child(NS_MC, "AlternateContent").unwrap();
    assert_eq!(
        alt.child(NS_MC, "Choice").unwrap().attr("Requires"),
        Some("p14")
    );
    let fallback = alt
        .child(NS_MC, "Fallback")
        .unwrap()
        .p("transition")
        .unwrap();
    assert!(fallback.p("fade").is_some());
    assert_eq!(fallback.attr("advTm"), Some("900"));
    assert!(fallback.attr_ns(NS_P14, "dur").is_none());
    spec.kind = "wipe".into();
    set_transition(&mut w, SLIDE, Some(&spec))?;
    let xml = w.read_utf8(SLIDE)?;
    assert_eq!(xml.matches("<mc:AlternateContent").count(), 1);
    assert_eq!(xml.matches("<p:wipe").count(), 2);
    assert!(!xml.contains("vortex"));
    set_transition(&mut w, SLIDE, None)?;
    assert_eq!(w.read_utf8(SLIDE)?, original);
    append_xml(
        &mut w,
        SLIDE,
        &format!(
            r#"<mc:AlternateContent xmlns:mc="{NS_MC}" xmlns:p14="{NS_P14}"><mc:Choice Requires="p14"><p:transition/><p:timing/></mc:Choice><mc:Fallback><p:timing/></mc:Fallback></mc:AlternateContent>"#
        ),
    )?;
    set_transition(&mut w, SLIDE, None)?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(parse(&xml)?.p("timing").is_some());
    assert!(!xml.contains("transition"));
    Ok(())
}

#[test]
fn theme_rejects_xml10_controls() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let xml = format!("<a:theme xmlns:a=\"{NS_DML}\"><a:themeElements/>\x01</a:theme>");
    assert!(apply_theme(&mut w, MASTER, &xml).is_err());
    assert!(w.into_patch_and_replay(false)?.1.deltas.is_empty());
    Ok(())
}

#[test]
fn svg_dimensions_without_viewbox() {
    assert_eq!(
        svg_view_box(br#"<svg width="2.5px" height="3.75"/>"#),
        Some([0., 0., 2.5, 3.75])
    );
    assert_eq!(
        svg_view_box(br#"<svg width="6" height="9px" viewBox="-1 0 1 2"/>"#),
        Some([-1., 0., 1., 2.])
    );
    for invalid in ["0", "-1", "1cm", "100%", "inf", "NaN"] {
        assert!(svg_view_box(format!("<svg width='{invalid}' height='3'/>").as_bytes()).is_none());
    }
}

#[test]
fn macro_template_needs_an_existing_project() -> Result<()> {
    let d = PptxDeck::blank()?;
    for kind in ["slideshow", "template"] {
        let mut w = WorkingParts::new(d.package());
        let ct = format!("application/vnd.ms-powerpoint.{kind}.macroEnabled.main+xml");
        w.ensure_ct_override(MAIN, &ct)?;
        instantiate(&mut w, MAIN, false)?;
        assert_eq!(
            presentation_content_type(&w, MAIN)?.as_deref(),
            Some(PPTX_CT)
        );
        w.ensure_ct_override(MAIN, &ct)?;
        w.ensure_rel(MAIN, REL_VBA_PROJECT, "vbaProject.bin", false)?;
        instantiate(&mut w, MAIN, false)?;
        assert_eq!(
            presentation_content_type(&w, MAIN)?.as_deref(),
            Some(PPTX_CT)
        );
        w.stage("ppt/vbaProject.bin", [1, 2]);
        instantiate(&mut w, MAIN, false)?;
        assert_eq!(
            presentation_content_type(&w, MAIN)?.as_deref(),
            Some(PPTM_CT)
        );
    }
    Ok(())
}

#[test]
fn duplicate_and_collect_companions_with_mixed_case_targets_and_opaque_parts() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let utf16 = "\u{feff}<data/>"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect::<Vec<_>>();
    for (name, bytes) in [
        ("customXml/item1.xml", utf16.clone()),
        ("customXml/item2.XML", b"<bad>".to_vec()),
    ] {
        w.stage(name, bytes);
        w.ensure_rel(MAIN, "urn:x/customXml", &format!("/{name}"), false)?;
        w.ensure_rel(name, "urn:x/customXmlProps", "itemProps.xml", false)?;
    }
    w.stage("customXml/itemProps.xml", "<props/>");
    let layout = "ppt/slideLayouts/unused.XML";
    let shared = "ppt/media/shared.png";
    w.stage(layout, "<layout/>");
    w.stage(shared, [42]);
    w.ensure_rel(layout, REL_IMAGE, "../media/SHARED.png", false)?;
    w.ensure_rel(SLIDE, REL_IMAGE, "../media/shared.png", false)?;
    set_notes(&mut w, SLIDE, &TextBody::default())?;
    let rels = rels_path_for(NOTES);
    w.stage(
        &rels,
        w.read_utf8(&rels)?.replace("slide1.xml", "Slide1.xml"),
    );
    w.ensure_rel(SLIDE, REL_HYPERLINK, "https://example.org", true)?;
    let rels = rels_path_for(SLIDE);
    w.stage(&rels, w.read_utf8(&rels)?.replace("External", "eXTERNAL"));
    let chart = "ppt/charts/chart1.xml";
    let data = "ppt/diagrams/data1.xml";
    let companions = [
        (SLIDE, REL_CHART, chart),
        (chart, "urn:office/chartStyle", "ppt/charts/style1.xml"),
        (
            chart,
            "urn:office/chartColorStyle",
            "ppt/charts/colors1.xml",
        ),
        (SLIDE, "urn:office/diagramData", data),
        (
            data,
            "urn:office/diagramDrawing",
            "ppt/diagrams/drawing1.xml",
        ),
        (
            SLIDE,
            "urn:office/diagramLayout",
            "ppt/diagrams/layout1.xml",
        ),
        (
            SLIDE,
            "urn:office/diagramQuickStyle",
            "ppt/diagrams/style1.xml",
        ),
        (
            SLIDE,
            "urn:office/diagramColors",
            "ppt/diagrams/colors1.xml",
        ),
        (
            SLIDE,
            "urn:office/oleObject",
            "ppt/embeddings/oleObject1.bin",
        ),
        (
            SLIDE,
            "urn:office/vmlDrawing",
            "ppt/drawings/vmlDrawing1.vml",
        ),
    ];
    for (owner, kind, path) in companions {
        w.stage(path, "<data/>");
        w.ensure_rel(owner, kind, &format!("/{path}"), false)?;
        w.ensure_ct_override(path, "application/x-test")?;
    }
    duplicate_slide(&mut w, MAIN, 256, 1)?;
    let notes = "ppt/notesSlides/notesSlide2.xml";
    let back = w
        .read_rels(notes)?
        .into_iter()
        .find(|r| r.rel_type == REL_SLIDE)
        .unwrap();
    assert_eq!(resolve_rel_target(notes, &back.target)?, SECOND);
    assert!(w
        .read_rels(SECOND)?
        .iter()
        .any(|r| r.is_external() && r.target == "https://example.org"));
    delete_slide(&mut w, MAIN, 256)?;
    assert_eq!(w.read("customXml/item1.xml")?, utf16);
    assert!(!w.has_part(SLIDE));
    for (src, kind, path) in companions {
        assert!(!w.has_part(path), "{path}");
        let owner = src.replace('1', "2");
        let rel = w
            .read_rels(&owner)?
            .into_iter()
            .find(|r| r.rel_type == kind)
            .unwrap();
        let target = resolve_rel_target(&owner, &rel.target)?;
        assert!(w.has_part(&target), "{target}");
        assert_ne!(target, path);
        if path != chart {
            assert_eq!(
                presentation_content_type(&w, &target)?.as_deref(),
                Some("application/x-test")
            );
        }
    }
    delete_slide(&mut w, MAIN, 257)?;
    assert_eq!(w.read(shared)?, [42]);
    Ok(())
}
