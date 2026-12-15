//! Cross-package transfer: merging, splitting, slide and shape snapshots, embedded fonts.
use bitefoundry_opc::resolve_rel_target;
use bitefoundry_pptx::{
    charts::upsert_chart,
    notes_comments::{add_comment, set_notes},
    overlay::CONTENT_TYPES,
    package_transfer::*,
    shapes::{add_picture, group_shapes},
    slide_ops::{add_slide, upsert_section},
    xml_util::*,
    *,
};
use std::collections::BTreeSet;

const MAIN: &str = "ppt/presentation.xml";
const SLIDE: &str = "ppt/slides/slide1.xml";
const PACKAGE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";
const XLSX: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const DIAGRAM: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagram";
const FONT: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font";
const GUID: &str = "{0C0D0E0F-1111-2222-3333-444455556666}";

fn png(tag: u8) -> Vec<u8> {
    let mut b = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\0\x02\0\0\0\x03".to_vec();
    b.push(tag);
    b
}

fn book(tag: &str) -> Result<Vec<u8>> {
    let body = format!("<workbook>{tag}</workbook>");
    let pkg = OpcPackage::create(&[
        (CONTENT_TYPES, br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#),
        ("xl/workbook.xml", body.as_bytes()),
    ])?;
    let mut w = WorkingParts::new(&pkg);
    w.ensure_rel("", REL_OFFICE_DOCUMENT, "xl/workbook.xml", false)?;
    Ok(pkg.save_patched_to_bytes(&w.into_patch_and_replay(false)?.0)?)
}

/// `deck` after `f` edits its parts.
fn edit(deck: &PptxDeck, f: impl FnOnce(&mut WorkingParts<'_>) -> Result<()>) -> Result<PptxDeck> {
    let mut w = WorkingParts::new(deck.package());
    f(&mut w)?;
    let (patch, _) = w.into_patch_and_replay(false)?;
    PptxDeck::from_bytes(deck.save_patched_to_bytes(&patch)?, Default::default())
}

fn apply(
    deck: &PptxDeck,
    (patch, replay): (PackagePatch, EditReplay),
) -> Result<(PptxDeck, Vec<String>)> {
    let out = PptxDeck::from_bytes(deck.save_patched_to_bytes(&patch)?, Default::default())?;
    Ok((out, replay.notes))
}

fn open(bytes: Vec<u8>) -> Result<PptxDeck> {
    PptxDeck::from_bytes(bytes, Default::default())
}

/// A blank deck with `count` slides.
fn deck(count: usize) -> Result<PptxDeck> {
    let d = PptxDeck::blank()?;
    let layout = d.slides()[0].layout_part.clone().unwrap();
    edit(&d, |w| {
        for i in 1..count {
            add_slide(w, MAIN, i, &layout)?;
        }
        Ok(())
    })
}

fn part(deck: &PptxDeck, id: u32) -> String {
    deck.slides()
        .iter()
        .find(|s| s.slide_id == id)
        .unwrap()
        .part_path
        .clone()
}

fn add_xml(w: &mut WorkingParts<'_>, part: &str, xml: &str) -> Result<()> {
    let mut source = w.read_utf8(part)?;
    source.insert_str(source.find("</p:spTree>").unwrap(), xml);
    w.stage(part, source);
    Ok(())
}

/// Insert `xml` into `p:presentation` before the elements that follow custom shows.
fn add_pres(w: &mut WorkingParts<'_>, xml: &str) -> Result<()> {
    let mut source = w.read_utf8(MAIN)?;
    let at = [
        "<p:custShowLst",
        "<p:photoAlbum",
        "<p:custDataLst",
        "<p:kinsoku",
        "<p:defaultTextStyle",
        "<p:extLst",
        "</p:presentation>",
    ]
    .iter()
    .find_map(|tag| source.find(tag))
    .unwrap();
    source.insert_str(at, xml);
    w.stage(MAIN, source);
    Ok(())
}

fn text_box(id: u32, link: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Box {id}">{link}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{id}" y="0"/><a:ext cx="10" cy="10"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Box {id}</a:t></a:r></a:p></p:txBody></p:sp>"#
    )
}

fn jump(w: &mut WorkingParts<'_>, from: &str, to: &str) -> Result<String> {
    let rid = w.ensure_rel(from, REL_SLIDE, to.trim_start_matches("ppt/slides/"), false)?;
    Ok(format!(
        r#"<a:hlinkClick r:id="{rid}" action="ppaction://hlinksldjump"/>"#
    ))
}

fn show_link(id: u32) -> String {
    format!(r#"<a:hlinkClick r:id="" action="ppaction://customshow?id={id}&amp;return=true"/>"#)
}

fn chart(w: &mut WorkingParts<'_>, slide: &str, tag: &str) -> Result<u32> {
    upsert_chart(
        w,
        slide,
        None,
        None,
        &ChartEditPayload {
            series: Some(vec![ChartSeriesData {
                name: tag.into(),
                categories: vec!["Jan".into()],
                values: vec![Some(1.)],
                ..Default::default()
            }]),
            workbook_bytes: Some(book(tag)?),
            ..Default::default()
        },
    )
}

fn picture(w: &mut WorkingParts<'_>, slide: &str, tag: u8) -> Result<u32> {
    let xfrm = Transform2D {
        ext_cx: 100,
        ext_cy: 100,
        ..Default::default()
    };
    add_picture(w, slide, &png(tag), &xfrm, None)
}

fn notes_text(text: &str) -> TextBody {
    let mut body = TextBody::default();
    body.paragraphs.push(TextParagraph {
        runs: vec![TextRun {
            text: text.into(),
            ..Default::default()
        }],
        ..Default::default()
    });
    body
}

/// SmartArt on `slide`: the five diagram parts, with a drawing that shows `image`.
fn smart_art(w: &mut WorkingParts<'_>, slide: &str, id: u32, image: &str) -> Result<()> {
    let n = w.next_part_path("ppt/diagrams/data", "xml");
    let n = n
        .trim_start_matches("ppt/diagrams/data")
        .trim_end_matches(".xml")
        .to_owned();
    let drawing = format!("ppt/diagrams/drawing{n}.xml");
    let drawing_rel = w.ensure_rel(
        slide,
        REL_DIAGRAM_DRAWING,
        &format!("../diagrams/drawing{n}.xml"),
        false,
    )?;
    let embed = w.ensure_rel(&drawing, REL_IMAGE, &format!("../media/{image}"), false)?;
    w.stage(
        &drawing,
        format!(r#"<dsp:drawing xmlns:dsp="{NS_DSP}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><dsp:spTree><dsp:sp><dsp:spPr><a:blipFill><a:blip r:embed="{embed}"/></a:blipFill></dsp:spPr></dsp:sp></dsp:spTree></dsp:drawing>"#),
    );
    w.ensure_ct_override(
        &drawing,
        "application/vnd.ms-office.drawingml.diagramDrawing+xml",
    )?;
    let mut ids = vec![];
    for (name, kind, ct, xml) in [
        (
            "data",
            "diagramData",
            "diagramData",
            format!(
                r#"<dgm:dataModel xmlns:dgm="{NS_DGM}" xmlns:a="{NS_DML}"><dgm:ptLst/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="{NS_DSP}" relId="{drawing_rel}" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>"#
            ),
        ),
        (
            "layout",
            "diagramLayout",
            "diagramLayout",
            format!(r#"<dgm:layoutDef xmlns:dgm="{NS_DGM}"/>"#),
        ),
        (
            "quickStyle",
            "diagramQuickStyle",
            "diagramStyle",
            format!(r#"<dgm:styleDef xmlns:dgm="{NS_DGM}"/>"#),
        ),
        (
            "colors",
            "diagramColors",
            "diagramColors",
            format!(r#"<dgm:colorsDef xmlns:dgm="{NS_DGM}"/>"#),
        ),
    ] {
        let path = format!("ppt/diagrams/{name}{n}.xml");
        w.stage(&path, xml);
        w.ensure_ct_override(
            &path,
            &format!("application/vnd.openxmlformats-officedocument.drawingml.{ct}+xml"),
        )?;
        ids.push(w.ensure_rel(
            slide,
            &format!("http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}"),
            &format!("../diagrams/{name}{n}.xml"),
            false,
        )?);
    }
    let frame = format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id}" name="Diagram {id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic><a:graphicData uri="{}"><dgm:relIds xmlns:dgm="{NS_DGM}" r:dm="{}" r:lo="{}" r:qs="{}" r:cs="{}"/></a:graphicData></a:graphic></p:graphicFrame>"#,
        DIAGRAM.replace("officeDocument/2006/relationships", "drawingml/2006"),
        ids[0],
        ids[1],
        ids[2],
        ids[3]
    );
    add_xml(w, slide, &frame)
}

/// A ChartEx frame whose part embeds the workbook `tag`.
fn chart_ex(w: &mut WorkingParts<'_>, slide: &str, id: u32, tag: &str) -> Result<()> {
    let path = w.next_part_path("ppt/charts/chartEx", "xml");
    let workbook = w.next_part_path("ppt/embeddings/Microsoft_Excel_Worksheet", "xlsx");
    w.stage(&workbook, book(tag)?);
    w.ensure_ct_for_part(&workbook, "xlsx", XLSX)?;
    let data = w.ensure_rel(
        &path,
        PACKAGE,
        &format!("../embeddings/{}", workbook.rsplit('/').next().unwrap()),
        false,
    )?;
    w.stage(
        &path,
        format!(r#"<cx:chartSpace xmlns:cx="{NS_CHART_EX}" xmlns:r="{NS_REL}"><cx:chartData><cx:externalData r:id="{data}"/></cx:chartData><cx:chart/></cx:chartSpace>"#),
    );
    w.ensure_ct_override(&path, "application/vnd.ms-office.chartex+xml")?;
    let rid = w.ensure_rel(
        slide,
        REL_CHART_EX,
        &format!("../charts/{}", path.rsplit('/').next().unwrap()),
        false,
    )?;
    add_xml(
        w,
        slide,
        &format!(
            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id}" name="ChartEx {id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic><a:graphicData uri="{NS_CHART_EX}"><cx:chart xmlns:cx="{NS_CHART_EX}" r:id="{rid}"/></a:graphicData></a:graphic></p:graphicFrame>"#
        ),
    )
}

fn all<'a>(e: &'a Element, out: &mut Vec<&'a Element>) {
    out.push(e);
    for c in &e.children {
        all(c, out);
    }
}

fn elements(e: &Element) -> Vec<&Element> {
    let mut out = vec![];
    all(e, &mut out);
    out
}

fn rel_ids(n: &Element) -> Vec<&str> {
    n.attrs
        .iter()
        .filter(|(k, _)| {
            k.split_once(':')
                .is_some_and(|(p, _)| n.namespaces.get(p).map(String::as_str) == Some(NS_REL))
        })
        .map(|(_, v)| v.as_str())
        .collect()
}

/// Targets of `part`'s internal relationships of `kind`.
fn targets(deck: &PptxDeck, part: &str, kind: &str) -> Result<Vec<String>> {
    let w = WorkingParts::new(deck.package());
    w.read_rels(part)?
        .iter()
        .filter(|r| r.rel_type == kind && !r.is_external())
        .map(|r| Ok(resolve_rel_target(part, &r.target)?))
        .collect()
}

fn read(deck: &PptxDeck, part: &str) -> Result<Vec<u8>> {
    WorkingParts::new(deck.package()).read(part)
}

fn xml(deck: &PptxDeck, part: &str) -> Result<String> {
    WorkingParts::new(deck.package()).read_utf8(part)
}

fn shape_ids(deck: &PptxDeck, slide: &str) -> Result<Vec<u32>> {
    let source = xml(deck, slide)?;
    let root = scan(&source, None)?;
    Ok(elements(&root)
        .into_iter()
        .filter(|n| n.is(NS_PML, "cNvPr"))
        .filter_map(|n| n.num("id"))
        .collect())
}

/// Package invariants: every part is reachable, typed and its relationship IDs exist;
/// slide, master and layout IDs are unique and in range; shape IDs are unique per slide.
fn check(deck: &PptxDeck) -> Result<()> {
    let w = WorkingParts::new(deck.package());
    let mut reached = BTreeSet::from([String::new()]);
    let mut queue = vec![String::new()];
    while let Some(part) = queue.pop() {
        let rels = w.read_rels(&part)?;
        let ids: BTreeSet<&str> = rels.iter().map(|r| r.id.as_str()).collect();
        assert_eq!(
            ids.len(),
            rels.len(),
            "duplicate relationship IDs in {part}"
        );
        for r in rels.iter().filter(|r| !r.is_external()) {
            let to = resolve_rel_target(&part, &r.target)?;
            assert!(w.has_part(&to), "{part} {} points at missing {to}", r.id);
            if reached.insert(to.clone()) {
                queue.push(to);
            }
        }
        if part.ends_with(".xml") {
            let source = w.read_utf8(&part)?;
            for n in elements(&scan(&source, None)?) {
                for id in rel_ids(n).into_iter().filter(|id| !id.is_empty()) {
                    assert!(ids.contains(id), "{part}: <{}> uses missing {id}", n.name);
                }
            }
        }
    }
    for part in w.part_names() {
        if part == CONTENT_TYPES || part.ends_with(".rels") {
            continue;
        }
        assert!(reached.contains(&part), "unreachable {part}");
        assert!(
            w.content_type(&part)?.is_some(),
            "no content type for {part}"
        );
    }
    let slides: BTreeSet<u32> = deck.slides().iter().map(|s| s.slide_id).collect();
    assert_eq!(slides.len(), deck.slides().len(), "duplicate slide IDs");
    assert!(slides.iter().all(|id| (256..2_147_483_648).contains(id)));
    let pres = scan(&w.read_utf8(MAIN)?, None)?;
    let mut master_ids = vec![];
    for m in elements(&pres)
        .into_iter()
        .filter(|n| n.is(NS_PML, "sldMasterId"))
    {
        master_ids.push(m.num::<u32>("id").unwrap());
    }
    for m in deck.masters() {
        let source = w.read_utf8(&m.part_path)?;
        for l in elements(&scan(&source, None)?)
            .into_iter()
            .filter(|n| n.is(NS_PML, "sldLayoutId"))
        {
            master_ids.push(l.num::<u32>("id").unwrap());
        }
    }
    let unique: BTreeSet<u32> = master_ids.iter().copied().collect();
    assert_eq!(
        unique.len(),
        master_ids.len(),
        "duplicate master or layout IDs {master_ids:?}"
    );
    assert!(master_ids.iter().all(|id| *id >= 2_147_483_648));
    for s in deck.slides() {
        let ids = shape_ids(deck, &s.part_path)?;
        let unique: BTreeSet<u32> = ids.iter().copied().collect();
        assert_eq!(
            unique.len(),
            ids.len(),
            "duplicate shape IDs on {}",
            s.part_path
        );
    }
    Ok(())
}

fn theme_name(deck: &PptxDeck, slide: &str) -> Result<String> {
    let layout = targets(deck, slide, REL_SLIDE_LAYOUT)?.remove(0);
    let master = targets(deck, &layout, REL_SLIDE_MASTER)?.remove(0);
    let theme = targets(deck, &master, REL_THEME)?.remove(0);
    Ok(scan(&xml(deck, &theme)?, None)?
        .attr("name")
        .unwrap()
        .to_owned())
}

/// Deck A: one slide with a picture, a chart, a comment by Ann, an "Intro" section and a
/// "Mine" custom show.
fn deck_a() -> Result<PptxDeck> {
    let d = deck(1)?;
    let rid = d.slides()[0].rel_id.clone();
    edit(&d, |w| {
        picture(w, SLIDE, b'a')?;
        chart(w, SLIDE, "A")?;
        add_comment(w, SLIDE, "Ann", "Mine", &CommentAnchor::Slide)?;
        upsert_section(
            w,
            MAIN,
            &SectionInfo {
                id: "{11111111-2222-3333-4444-555555555555}".into(),
                name: "Intro".into(),
                slide_ids: vec![256],
            },
        )?;
        add_pres(
            w,
            &format!(
                r#"<p:custShowLst><p:custShow name="Mine" id="0"><p:sldLst><p:sld r:id="{rid}"/></p:sldLst></p:custShow></p:custShowLst>"#
            ),
        )
    })
}

/// Deck B: three slides on a theme named "B Theme".
/// 256: picture, chart, notes, comments by Bea and Ann, a jump to 257.
/// 257: SmartArt showing the 256 picture, ChartEx, jumps to 256 and 258, links to both shows.
/// 258: a picture of its own. Shows "Tour" (5: 256, 258) and "Left" (6: 258).
fn deck_b() -> Result<PptxDeck> {
    let d = deck(3)?;
    let [one, two, three] = [256, 257, 258].map(|id| part(&d, id));
    let rels: Vec<String> = d.slides().iter().map(|s| s.rel_id.clone()).collect();
    edit(&d, |w| {
        let theme = "ppt/theme/theme1.xml";
        let source = w.read_utf8(theme)?;
        let name = scan(&source, None)?.attr("name").unwrap().to_owned();
        w.stage(
            theme,
            source.replacen(&format!(r#"name="{name}""#), r#"name="B Theme""#, 1),
        );

        picture(w, &one, b'b')?;
        chart(w, &one, "B")?;
        set_notes(w, &one, &notes_text("B notes"))?;
        add_comment(w, &one, "Bea", "Look", &CommentAnchor::Slide)?;
        add_comment(w, &one, "Ann", "Seen", &CommentAnchor::Slide)?;
        let link = jump(w, &one, &two)?;
        add_xml(w, &one, &text_box(40, &link))?;

        let image = targets_in(w, &one, REL_IMAGE)?.remove(0);
        smart_art(w, &two, 41, image.rsplit('/').next().unwrap())?;
        chart_ex(w, &two, 42, "BX")?;
        let back = jump(w, &two, &one)?;
        add_xml(w, &two, &text_box(43, &back))?;
        let away = jump(w, &two, &three)?;
        add_xml(w, &two, &text_box(44, &away))?;
        add_xml(w, &two, &text_box(45, &show_link(5)))?;
        add_xml(w, &two, &text_box(46, &show_link(6)))?;

        picture(w, &three, b'c')?;
        add_pres(
            w,
            &format!(
                r#"<p:custShowLst><p:custShow name="Tour" id="5"><p:sldLst><p:sld r:id="{}"/><p:sld r:id="{}"/></p:sldLst></p:custShow><p:custShow name="Left" id="6"><p:sldLst><p:sld r:id="{}"/></p:sldLst></p:custShow></p:custShowLst>"#,
                rels[0], rels[2], rels[2]
            ),
        )
    })
}

fn targets_in(w: &WorkingParts<'_>, part: &str, kind: &str) -> Result<Vec<String>> {
    w.read_rels(part)?
        .iter()
        .filter(|r| r.rel_type == kind && !r.is_external())
        .map(|r| Ok(resolve_rel_target(part, &r.target)?))
        .collect()
}

fn workbook(deck: &PptxDeck, id: u32) -> Result<Vec<Vec<u8>>> {
    deck.charts(id)?
        .iter()
        .filter_map(|c| c.workbook_part.clone())
        .map(|p| read(deck, &p))
        .collect()
}

#[test]
fn fixtures_are_valid() -> Result<()> {
    check(&deck_a()?)?;
    check(&deck_b()?)
}

#[test]
fn merge_brings_every_part_with_fresh_ids() -> Result<()> {
    let a = deck_a()?;
    let b = deck_b()?;
    assert_eq!(b.slides()[0].slide_id, 256);
    let (m, notes) = apply(
        &a,
        a.merge_from(&b, &[256, 257], None, &EditOptions::default())?,
    )?;
    assert_eq!(notes, ["slide 257", "slide 258"]);
    check(&m)?;
    let ids: Vec<u32> = m.slides().iter().map(|s| s.slide_id).collect();
    assert_eq!(ids, [256, 257, 258]);
    let [old, one, two] = [256, 257, 258].map(|id| part(&m, id));

    // Themes, masters and layouts: B's master comes with only the layout its slides use.
    assert_eq!(theme_name(&m, &old)?, theme_name(&a, SLIDE)?);
    assert_eq!(theme_name(&m, &one)?, "B Theme");
    assert_eq!(m.masters().len(), 2);
    let layout = targets(&m, &one, REL_SLIDE_LAYOUT)?;
    assert_eq!(layout, targets(&m, &two, REL_SLIDE_LAYOUT)?);
    let master = targets(&m, &layout[0], REL_SLIDE_MASTER)?.remove(0);
    assert_eq!(targets(&m, &master, REL_SLIDE_LAYOUT)?, layout);

    // Media and charts keep their own bytes under new names.
    let image = targets(&m, &one, REL_IMAGE)?.remove(0);
    assert_eq!(read(&m, &image)?, png(b'b'));
    assert_eq!(read(&m, &targets(&m, &old, REL_IMAGE)?[0])?, png(b'a'));
    assert_eq!(workbook(&m, 256)?, [book("A")?]);
    assert_eq!(workbook(&m, 257)?, [book("B")?]);
    assert!(!WorkingParts::new(m.package())
        .part_names()
        .iter()
        .any(|p| read(&m, p).is_ok_and(|d| d == png(b'c'))));

    // Notes join the target's notes master.
    let n = m.notes(257)?.unwrap();
    let text: String = n
        .body
        .paragraphs
        .iter()
        .flat_map(|p| &p.runs)
        .map(|r| r.text.as_str())
        .collect();
    assert_eq!(text, "B notes");
    assert_eq!(m.summary().notes_master_parts.len(), 1);
    assert_eq!(
        n.master_part.as_ref(),
        m.summary().notes_master_parts.first()
    );

    // Comments point at merged authors: Ann once, Bea added.
    let names = |id| -> Result<Vec<(String, String)>> {
        Ok(m.comments(id)?
            .into_iter()
            .map(|c| (c.author, c.text))
            .collect())
    };
    assert_eq!(names(256)?, [("Ann".into(), "Mine".into())]);
    assert_eq!(
        names(257)?,
        [("Bea".into(), "Look".into()), ("Ann".into(), "Seen".into())]
    );
    let ann = |id| {
        m.comments(id)
            .unwrap()
            .into_iter()
            .find(|c| c.author == "Ann")
            .unwrap()
            .author_id
    };
    assert_eq!(ann(256), ann(257));
    let authors = targets(&m, MAIN, REL_AUTHORS_MODERN)?.remove(0);
    let list = scan(&xml(&m, &authors)?, None)?;
    let mut people: Vec<&str> = list
        .children
        .iter()
        .filter_map(|a| a.attr("name"))
        .collect();
    people.sort();
    assert_eq!(people, ["Ann", "Bea"]);

    // Jumps between transferred slides follow them; the jump to slide 258 of B is gone.
    assert_eq!(targets(&m, &one, REL_SLIDE)?, std::slice::from_ref(&two));
    assert_eq!(targets(&m, &two, REL_SLIDE)?, std::slice::from_ref(&one));
    let second = xml(&m, &two)?;
    assert_eq!(second.matches("hlinksldjump").count(), 1);
    assert!(second.contains("Box 44"));

    // Shows: Tour keeps its transferred slide under a fresh ID, Left is dropped with its link.
    let shows = m.custom_shows_full()?;
    let shows: Vec<(&str, u32, &[u32])> = shows
        .iter()
        .map(|s| (s.name.as_str(), s.id, &s.slide_ids[..]))
        .collect();
    assert_eq!(shows, [("Mine", 0, &[256][..]), ("Tour", 1, &[257][..])]);
    assert!(second.contains("ppaction://customshow?id=1&amp;return=true"));
    assert!(!second.contains("customshow?id=6") && !second.contains("customshow?id=5"));

    // SmartArt and ChartEx parts come along; the drawing shares the slide's copied image.
    let drawing = targets(&m, &two, REL_DIAGRAM_DRAWING)?.remove(0);
    assert_eq!(targets(&m, &drawing, REL_IMAGE)?, [image]);
    let data = targets(&m, &two, REL_DIAGRAM_DATA)?.remove(0);
    let rel = xml(&m, &data)?;
    let model = scan(&rel, None)?;
    let rid = elements(&model)
        .into_iter()
        .find(|n| n.name == "dataModelExt")
        .unwrap()
        .attr("relId")
        .unwrap()
        .to_owned();
    let w = WorkingParts::new(m.package());
    let r = w
        .read_rels(&two)?
        .into_iter()
        .find(|r| r.id == rid)
        .unwrap();
    assert_eq!(resolve_rel_target(&two, &r.target)?, drawing);
    let ex = targets(&m, &two, REL_CHART_EX)?.remove(0);
    assert_eq!(read(&m, &targets(&m, &ex, PACKAGE)?[0])?, book("BX")?);

    // New slides join the section of the slide before them.
    assert_eq!(m.sections()[0].slide_ids, [256, 257, 258]);
    Ok(())
}

#[test]
fn merge_at_front_and_whole_deck() -> Result<()> {
    let a = deck_a()?;
    let b = deck_b()?;
    let (m, notes) = apply(
        &a,
        a.merge_from(&b, &[258], Some(0), &EditOptions::default())?,
    )?;
    check(&m)?;
    assert_eq!(notes, ["slide 257"]);
    assert_eq!(
        m.slides().iter().map(|s| s.slide_id).collect::<Vec<_>>(),
        [257, 256]
    );
    assert_eq!(m.sections()[0].slide_ids, [257, 256]);
    let shows: Vec<String> = m.custom_shows_full()?.into_iter().map(|s| s.name).collect();
    assert_eq!(shows, ["Mine", "Tour", "Left"]);

    let (m, notes) = apply(&m, m.merge_from(&b, &[], None, &EditOptions::default())?)?;
    check(&m)?;
    assert_eq!(notes, ["slide 258", "slide 259", "slide 260"]);
    assert_eq!(m.slides().len(), 5);
    assert_eq!(m.masters().len(), 3);
    let full = m.custom_shows_full()?;
    let tour: Vec<&[u32]> = full
        .iter()
        .filter(|s| s.name == "Tour")
        .map(|s| &s.slide_ids[..])
        .collect();
    assert_eq!(tour, [&[257][..], &[258, 260][..]]);
    assert!(matches!(
        a.merge_from(&b, &[999], None, &EditOptions::default()),
        Err(PptxError::NotFound(_))
    ));
    assert!(matches!(
        a.merge_from(&b, &[256], Some(5), &EditOptions::default()),
        Err(PptxError::NotFound(_))
    ));
    Ok(())
}

#[test]
fn merge_remaps_legacy_comment_authors() -> Result<()> {
    let legacy = |authors: &[(&str, &str)], said: &[(&str, &str)]| -> Result<PptxDeck> {
        edit(&deck(1)?, |w| {
            let list: String = authors
                .iter()
                .map(|(id, name)| format!(r#"<p:cmAuthor id="{id}" name="{name}" initials="X" lastIdx="1" clrIdx="0"/>"#))
                .collect();
            w.stage(
                "ppt/commentAuthors.xml",
                format!(r#"<p:cmAuthorLst xmlns:p="{NS_PML}">{list}</p:cmAuthorLst>"#),
            );
            w.ensure_ct_override(
                "ppt/commentAuthors.xml",
                "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml",
            )?;
            w.ensure_rel(
                MAIN,
                REL_COMMENT_AUTHORS_LEGACY,
                "commentAuthors.xml",
                false,
            )?;
            let cms: String = said
                .iter()
                .map(|(id, text)| format!(r#"<p:cm authorId="{id}" dt="2026-01-01T00:00:00.000" idx="1"><p:pos x="0" y="0"/><p:text>{text}</p:text></p:cm>"#))
                .collect();
            w.stage(
                "ppt/comments/comment1.xml",
                format!(r#"<p:cmLst xmlns:p="{NS_PML}">{cms}</p:cmLst>"#),
            );
            w.ensure_ct_override(
                "ppt/comments/comment1.xml",
                "application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
            )?;
            w.ensure_rel(
                SLIDE,
                REL_COMMENTS_LEGACY,
                "../comments/comment1.xml",
                false,
            )?;
            Ok(())
        })
    };
    let a = legacy(&[("0", "Ann")], &[("0", "Mine")])?;
    let b = legacy(
        &[("0", "Bea"), ("1", "Ann")],
        &[("0", "Look"), ("1", "Seen")],
    )?;
    let (m, _) = apply(&a, a.merge_from(&b, &[], None, &EditOptions::default())?)?;
    check(&m)?;
    let got: Vec<(String, String, String)> = m
        .comments(257)?
        .into_iter()
        .map(|c| (c.author_id, c.author, c.text))
        .collect();
    assert_eq!(
        got,
        [
            ("1".into(), "Bea".into(), "Look".into()),
            ("0".into(), "Ann".into(), "Seen".into())
        ]
    );
    assert_eq!(m.comments(256)?[0].author, "Ann");
    let list = scan(&xml(&m, "ppt/commentAuthors.xml")?, None)?;
    assert_eq!(list.children.len(), 2);
    Ok(())
}

#[test]
fn split_keeps_only_what_the_slides_use() -> Result<()> {
    let d = deck(4)?;
    let parts: Vec<String> = d.slides().iter().map(|s| s.part_path.clone()).collect();
    let d = edit(&d, |w| {
        for (i, p) in parts.iter().enumerate() {
            picture(w, p, i as u8 + 1)?;
        }
        chart(w, &parts[1], "2")?;
        chart(w, &parts[3], "4")?;
        Ok(())
    })?;
    let out = d.split_slides(&[vec![257, 259], vec![259], vec![259, 256]])?;
    assert_eq!(out.len(), 3);
    let first = open(out[0].clone())?;
    check(&first)?;
    assert_eq!(
        first
            .slides()
            .iter()
            .map(|s| s.slide_id)
            .collect::<Vec<_>>(),
        [257, 259]
    );
    assert_eq!(first.summary().slide_size, d.summary().slide_size);
    assert_eq!(workbook(&first, 257)?, [book("2")?]);
    assert_eq!(workbook(&first, 259)?, [book("4")?]);
    let bytes: Vec<Vec<u8>> = WorkingParts::new(first.package())
        .part_names()
        .iter()
        .map(|p| read(&first, p).unwrap())
        .collect();
    assert!(bytes.contains(&png(2)) && bytes.contains(&png(4)));
    assert!(!bytes.contains(&png(1)) && !bytes.contains(&png(3)));
    let second = open(out[1].clone())?;
    check(&second)?;
    assert_eq!(second.slides().len(), 1);
    let third = open(out[2].clone())?;
    check(&third)?;
    assert_eq!(
        third
            .slides()
            .iter()
            .map(|s| s.slide_id)
            .collect::<Vec<_>>(),
        [259, 256]
    );
    assert!(matches!(
        d.split_slides(&[vec![300]]),
        Err(PptxError::NotFound(_))
    ));
    Ok(())
}

#[test]
fn slide_snapshot_crosses_decks_without_id_collision() -> Result<()> {
    let a = deck_a()?;
    let b = deck_b()?;
    let snap = extract_slide_snapshot(&b, 257)?;
    let s = open(snap.clone())?;
    check(&s)?;
    assert_eq!(
        s.slides().iter().map(|s| s.slide_id).collect::<Vec<_>>(),
        [257]
    );

    let (m, notes) = apply(
        &a,
        insert_slide_snapshot(&a, &snap, Some(0), &EditOptions::default())?,
    )?;
    check(&m)?;
    assert_eq!(notes, ["slide 257"]);
    assert_eq!(
        m.slides().iter().map(|s| s.slide_id).collect::<Vec<_>>(),
        [257, 256]
    );
    let first = part(&m, 257);
    assert!(targets(&m, &first, REL_SLIDE)?.is_empty());
    assert!(!xml(&m, &first)?.contains("hlinksldjump"));
    let ex = targets(&m, &first, REL_CHART_EX)?.remove(0);
    assert_eq!(read(&m, &targets(&m, &ex, PACKAGE)?[0])?, book("BX")?);

    // Two blank decks both start at slide 256.
    let one = deck(1)?;
    let snap = extract_slide_snapshot(&one, 256)?;
    let (twice, _) = apply(
        &m,
        insert_slide_snapshot(&m, &snap, None, &EditOptions::default())?,
    )?;
    let (twice, notes) = apply(
        &twice,
        insert_slide_snapshot(&twice, &snap, None, &EditOptions::default())?,
    )?;
    check(&twice)?;
    assert_eq!(notes, ["slide 259"]);
    assert_eq!(
        twice
            .slides()
            .iter()
            .map(|s| s.slide_id)
            .collect::<Vec<_>>(),
        [257, 256, 258, 259]
    );
    Ok(())
}

#[test]
fn shape_snapshot_brings_pictures_charts_groups_and_smart_art() -> Result<()> {
    let b = deck(1)?;
    let mut keep = vec![];
    let mut left = 0;
    let b = edit(&b, |w| {
        left = shape_ids_in(w, SLIDE)?[0];
        keep.push(picture(w, SLIDE, b'p')?);
        keep.push(chart(w, SLIDE, "S")?);
        add_xml(w, SLIDE, &(text_box(20, "") + &text_box(21, "")))?;
        keep.push(group_shapes(w, SLIDE, &[20, 21])?);
        add_xml(
            w,
            SLIDE,
            &format!(
                r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="30" name="Line"/><p:cNvCxnSpPr><a:stCxn id="20" idx="0"/><a:endCxn id="{left}" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5" cy="5"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#
            ),
        )?;
        keep.push(30);
        let image = targets_in(w, SLIDE, REL_IMAGE)?.remove(0);
        smart_art(w, SLIDE, 31, image.rsplit('/').next().unwrap())?;
        keep.push(31);
        Ok(())
    })?;
    check(&b)?;
    let snap = extract_shape_snapshot(&b, 256, &keep)?;
    let s = open(snap.clone())?;
    check(&s)?;
    let mut expect = keep.clone();
    expect.extend([20, 21]);
    expect.sort();
    let mut got = shape_ids(&s, SLIDE)?;
    got.retain(|id| *id != 1);
    got.sort();
    assert_eq!(got, expect);
    assert!(matches!(
        extract_shape_snapshot(&b, 256, &[20]),
        Err(PptxError::NotFound(_))
    ));

    let a = deck_a()?;
    let before = shape_ids(&a, SLIDE)?;
    let (m, notes) = apply(
        &a,
        insert_shape_snapshot(&a, 256, &snap, &EditOptions::default())?,
    )?;
    check(&m)?;
    let added: Vec<u32> = notes
        .iter()
        .map(|n| n.trim_start_matches("shape ").parse().unwrap())
        .collect();
    assert_eq!(added.len(), keep.len());
    let after = shape_ids(&m, SLIDE)?;
    assert_eq!(after.len(), before.len() + keep.len() + 2);
    assert!(added
        .iter()
        .all(|id| !before.contains(id) && after.contains(id)));

    // The chart and picture carry their own parts; A's stay untouched.
    assert_eq!(workbook(&m, 256)?, [book("A")?, book("S")?]);
    let images: Vec<Vec<u8>> = targets(&m, SLIDE, REL_IMAGE)?
        .iter()
        .map(|p| read(&m, p).unwrap())
        .collect();
    assert_eq!(images, [png(b'a'), png(b'p')]);

    // The group keeps its children; the connector keeps the end it can still reach.
    let source = xml(&m, SLIDE)?;
    let root = scan(&source, None)?;
    let tree = elements(&root);
    let group = tree.iter().find(|n| n.is(NS_PML, "grpSp")).unwrap();
    assert_eq!(
        group.children.iter().filter(|c| c.is(NS_PML, "sp")).count(),
        2
    );
    let rect = elements(group)
        .into_iter()
        .filter(|n| n.is(NS_PML, "cNvPr"))
        .nth(1)
        .unwrap()
        .num::<u32>("id")
        .unwrap();
    let start = tree.iter().find(|n| n.is(NS_DML, "stCxn")).unwrap();
    assert_eq!(start.num::<u32>("id"), Some(rect));
    assert!(!tree.iter().any(|n| n.is(NS_DML, "endCxn")));

    // SmartArt: the data model names the drawing by the target slide's new relationship.
    let drawing = targets(&m, SLIDE, REL_DIAGRAM_DRAWING)?.remove(0);
    let data = targets(&m, SLIDE, REL_DIAGRAM_DATA)?.remove(0);
    let model = xml(&m, &data)?;
    let model = scan(&model, None)?;
    let rid = elements(&model)
        .into_iter()
        .find(|n| n.name == "dataModelExt")
        .unwrap()
        .attr("relId")
        .unwrap()
        .to_owned();
    let w = WorkingParts::new(m.package());
    let r = w
        .read_rels(SLIDE)?
        .into_iter()
        .find(|r| r.id == rid)
        .unwrap();
    assert_eq!(resolve_rel_target(SLIDE, &r.target)?, drawing);
    assert_eq!(read(&m, &targets(&m, &drawing, REL_IMAGE)?[0])?, png(b'p'));

    // A second paste on the same slide gets IDs again.
    let (m2, notes2) = apply(
        &m,
        insert_shape_snapshot(&m, 256, &snap, &EditOptions::default())?,
    )?;
    check(&m2)?;
    assert!(notes2.iter().all(|n| !notes.contains(n)));
    Ok(())
}

fn shape_ids_in(w: &WorkingParts<'_>, slide: &str) -> Result<Vec<u32>> {
    let source = w.read_utf8(slide)?;
    let root = scan(&source, None)?;
    Ok(elements(&root)
        .into_iter()
        .filter(|n| n.is(NS_PML, "cNvPr"))
        .filter_map(|n| n.num("id"))
        .collect())
}

#[test]
fn embedded_fonts_read_faces_and_bytes() -> Result<()> {
    let obfuscated = format!("ppt/fonts/{GUID}.odttf");
    let d = edit(&deck(1)?, |w| {
        w.stage("ppt/fonts/font1.fntdata", vec![1, 2, 3]);
        w.ensure_ct_default("fntdata", "application/x-fontdata")?;
        w.stage(&obfuscated, vec![9, 8]);
        w.ensure_ct_override(
            &obfuscated,
            "application/vnd.openxmlformats-officedocument.obfuscatedFont",
        )?;
        let regular = w.ensure_rel(MAIN, FONT, "fonts/font1.fntdata", false)?;
        let bold = w.ensure_rel(MAIN, FONT, &format!("fonts/{GUID}.odttf"), false)?;
        let mut source = w.read_utf8(MAIN)?;
        let list = format!(
            r#"<p:embeddedFontLst><p:embeddedFont><p:font typeface="Lato" charset="0"/><p:regular r:id="{regular}"/><p:bold r:id="{bold}"/></p:embeddedFont></p:embeddedFontLst>"#
        );
        source.insert_str(source.find("<p:defaultTextStyle").unwrap(), &list);
        w.stage(MAIN, source);
        Ok(())
    })?;
    check(&d)?;
    let fonts = d.embedded_fonts()?;
    assert_eq!(fonts.len(), 1);
    assert_eq!(fonts[0].typeface, "Lato");
    let faces: Vec<(&str, &str)> = fonts[0]
        .faces
        .iter()
        .map(|f| (f.style.as_str(), f.part_path.as_str()))
        .collect();
    assert_eq!(
        faces,
        [
            ("regular", "ppt/fonts/font1.fntdata"),
            ("bold", obfuscated.as_str())
        ]
    );
    assert_eq!(
        embedded_font_data(&d, &fonts[0].faces[0])?,
        EmbeddedFontData {
            content_type: Some("application/x-fontdata".into()),
            font_key: None,
            bytes: vec![1, 2, 3],
        }
    );
    assert_eq!(
        embedded_font_data(&d, &fonts[0].faces[1])?,
        EmbeddedFontData {
            content_type: Some(
                "application/vnd.openxmlformats-officedocument.obfuscatedFont".into()
            ),
            font_key: Some(GUID.into()),
            bytes: vec![9, 8],
        }
    );
    // A split deck keeps the fonts.
    let split = open(d.split_slides(&[vec![256]])?.remove(0))?;
    assert_eq!(split.embedded_fonts()?, fonts);
    assert!(PptxDeck::blank()?.embedded_fonts()?.is_empty());
    Ok(())
}
