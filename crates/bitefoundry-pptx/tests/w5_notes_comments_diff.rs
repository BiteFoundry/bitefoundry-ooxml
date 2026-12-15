//! Stage 1C O5-NotesCommentsDiff: comment text edits on both comment
//! formats, rich speaker notes, structural deck diff, and sanitize and
//! template handling of the v0.18.0 parts.
use bitefoundry_opc::{rels_source, resolve_rel_target};
use bitefoundry_pptx::{
    charts::upsert_chart, diff::*, notes_comments::*, sanitize::sanitize, shapes::add_shape,
    slide_ops::*, tables::set_table, template::presentation_content_type, xml_util::*, *,
};
use std::collections::BTreeMap;

const MAIN: &str = "ppt/presentation.xml";
const S: &str = "ppt/slides/slide1.xml";
const LAYOUT: &str = "ppt/slideLayouts/slideLayout5.xml";
const LEGACY: &str = "ppt/comments/comment9.xml";
const CM: &str = "{11111111-2222-3333-4444-555555555555}";
const REPLY: &str = "{66666666-7777-8888-9999-000000000000}";
const BARE: &str = "{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}";
const EXT: &str = "{C676402C-5697-4E1C-873F-D02D1690AC5C}";
const PC: &str = "http://schemas.microsoft.com/office/powerpoint/2013/main/command";
const AC: &str = "http://schemas.microsoft.com/office/drawing/2013/main/command";

/// Fails on a relationship or content type override without its part.
fn check_links(w: &WorkingParts<'_>) -> Result<()> {
    for name in w.part_names() {
        if let Some(src) = rels_source(&name) {
            assert!(src.is_empty() || w.has_part(&src), "{name}");
            for r in w.read_rels(&src)?.into_iter().filter(|r| !r.is_external()) {
                let dst = resolve_rel_target(&src, &r.target)?;
                assert!(w.has_part(&dst), "{src} -> {dst}");
            }
        }
    }
    for t in parse(&w.read_utf8("[Content_Types].xml")?)?.children {
        if let Some(p) = t.attr("PartName") {
            assert!(w.has_part(p.trim_start_matches('/')), "{p}");
        }
    }
    Ok(())
}
fn reopen(d: &PptxDeck, w: WorkingParts<'_>) -> Result<PptxDeck> {
    check_links(&w)?;
    let patch = w.into_patch_and_replay(false)?.0;
    PptxDeck::from_bytes(d.save_patched_to_bytes(&patch)?, Default::default())
}
fn apply(d: &PptxDeck, edits: &[PptxEdit]) -> Result<PptxDeck> {
    let patch = d.apply_edits(edits, &EditOptions::default())?.0;
    let out = PptxDeck::from_bytes(d.save_patched_to_bytes(&patch)?, Default::default())?;
    check_links(&WorkingParts::new(out.package()))?;
    Ok(out)
}
fn target(w: &WorkingParts<'_>, src: &str, kind: &str) -> String {
    let r = w.read_rels(src).unwrap();
    let r = r.iter().find(|r| r.rel_type == kind).unwrap();
    resolve_rel_target(src, &r.target).unwrap()
}
fn run(text: &str) -> TextRun {
    TextRun {
        text: text.into(),
        ..Default::default()
    }
}
fn lines(lines: &[&str]) -> TextBody {
    TextBody {
        paragraphs: lines
            .iter()
            .map(|s| TextParagraph {
                runs: vec![run(s)],
                ..Default::default()
            })
            .collect(),
        ..Default::default()
    }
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

fn legacy(w: &mut WorkingParts<'_>, cms: &str) -> Result<String> {
    w.ensure_rel(S, REL_COMMENTS_LEGACY, "../comments/comment9.xml", false)?;
    w.ensure_rel(
        MAIN,
        REL_COMMENT_AUTHORS_LEGACY,
        "commentAuthors.xml",
        false,
    )?;
    w.stage("ppt/commentAuthors.xml", format!(r#"<p:cmAuthorLst xmlns:p="{NS_PML}"><p:cmAuthor id="0" name="Lee" initials="L" lastIdx="3" clrIdx="0"/><p:cmAuthor id="1" name="Kim" initials="K" lastIdx="1" clrIdx="1"/></p:cmAuthorLst>"#));
    w.ensure_ct_override(
        "ppt/commentAuthors.xml",
        "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml",
    )?;
    let xml = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<p:cmLst xmlns:a=\"{NS_DML}\" xmlns:r=\"{NS_REL}\" xmlns:p=\"{NS_PML}\">{cms}</p:cmLst>"
    );
    w.stage(LEGACY, xml.clone());
    w.ensure_ct_override(
        LEGACY,
        "application/vnd.openxmlformats-officedocument.presentationml.comments+xml",
    )?;
    Ok(xml)
}
fn threading() -> String {
    format!(
        r#"<p:extLst><p:ext uri="{EXT}"><p15:threadingInfo xmlns:p15="{NS_P15}" timeZoneBias="-540"/></p:ext></p:extLst>"#
    )
}
fn legacy_comments() -> String {
    let ext = threading();
    [
        format!(r#"<p:cm authorId="0" dt="2026-01-02T03:04:05.678" idx="1"><p:pos x="10" y="20"/><p:text>Old &amp; first</p:text>{ext}</p:cm>"#),
        r#"<p:cm authorId="1" dt="2026-01-03T00:00:00.000" idx="1"><p:pos x="30" y="40"/><p:text>Kim's note</p:text></p:cm>"#.into(),
        r#"<p:cm authorId="0" dt="2026-01-04T00:00:00.000" idx="2"><p:pos x="0" y="0"/><p:text/></p:cm>"#.into(),
        format!(r#"<p:cm authorId="0" dt="2026-01-05T00:00:00.000" idx="3"><p:pos x="5" y="5"/>{ext}</p:cm>"#),
    ]
    .concat()
}

#[test]
fn legacy_comment_edit_patches_only_its_text() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let before = legacy(&mut w, &legacy_comments())?;
    edit_comment_text(&mut w, S, "0:1", "New <b> & \"more\"")?;
    let after = w.read_utf8(LEGACY)?;
    assert_eq!(
        after,
        before.replace("Old &amp; first", r#"New &lt;b&gt; &amp; "more""#)
    );
    edit_comment_text(&mut w, S, "0:2", "Filled")?;
    edit_comment_text(&mut w, S, "0:3", "Added")?;
    let ext = threading();
    assert_eq!(
        w.read_utf8(LEGACY)?,
        after
            .replace("<p:text/>", "<p:text>Filled</p:text>")
            .replace(
                &format!(r#"<p:pos x="5" y="5"/>{ext}"#),
                &format!(r#"<p:pos x="5" y="5"/><p:text xmlns:p="{NS_PML}">Added</p:text>{ext}"#)
            )
    );
    let edited = w.read_utf8(LEGACY)?;
    for id in ["1:9", "9:1", CM] {
        assert!(matches!(
            edit_comment_text(&mut w, S, id, "x"),
            Err(PptxError::NotFound(_))
        ));
    }
    assert!(edit_comment_text(&mut w, S, "1:1", "bad \u{1}").is_err());
    assert_eq!(w.read_utf8(LEGACY)?, edited);
    // Legacy stays legacy: no modern comment or author part appears.
    assert!(!w.has_part("ppt/authors.xml"));
    assert!(!w
        .read_rels(S)?
        .iter()
        .any(|r| r.rel_type == REL_COMMENTS_MODERN));

    let d = reopen(&d, w)?;
    let d = apply(
        &d,
        &[PptxEdit::EditComment {
            slide_id: 256,
            id: "1:1".into(),
            text: "Kim\nedited".into(),
        }],
    )?;
    let all = d.comments(256)?;
    let got: Vec<_> = all
        .iter()
        .map(|c| (c.id.as_str(), c.author.as_str(), c.text.as_str(), c.format))
        .collect();
    use CommentFormat::Legacy;
    assert_eq!(
        got,
        [
            ("0:1", "Lee", "New <b> & \"more\"", Legacy),
            ("1:1", "Kim", "Kim\nedited", Legacy),
            ("0:2", "Lee", "Filled", Legacy),
            ("0:3", "Lee", "Added", Legacy),
        ]
    );
    assert_eq!(all[0].created.as_deref(), Some("2026-01-02T03:04:05.678"));
    assert_eq!(all[0].anchor, CommentAnchor::Pos(10, 20));
    assert_eq!(all[1].anchor, CommentAnchor::Pos(30, 40));
    let slide2 = apply(
        &d,
        &[PptxEdit::AddSlide {
            index: 1,
            layout_part: LAYOUT.into(),
        }],
    )?;
    let missing = slide2.apply_edits(
        &[PptxEdit::EditComment {
            slide_id: 257,
            id: "0:1".into(),
            text: "x".into(),
        }],
        &EditOptions::default(),
    );
    assert!(matches!(missing, Err(PptxError::NotFound(_))));
    Ok(())
}

/// A resolved modern comment with an anchor, a reply and an extension, and a
/// bare one without text, from \`author\`.
fn modern_comments(author: &str) -> String {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<p188:cmLst xmlns:a=\"{NS_DML}\" xmlns:r=\"{NS_REL}\" xmlns:p188=\"{NS_P188}\">\
<p188:cm id=\"{CM}\" authorId=\"{author}\" status=\"resolved\" created=\"2026-01-02T03:04:05.678\">\
<ac:deMkLst xmlns:ac=\"{AC}\"><pc:docMk xmlns:pc=\"{PC}\"/><pc:sldMk xmlns:pc=\"{PC}\" cId=\"1234\" sldId=\"256\"/><ac:spMk id=\"2\" creationId=\"{{1D2B}}\"/></ac:deMkLst>\
<p188:pos x=\"100\" y=\"200\"/>\
<p188:replyLst><p188:reply id=\"{REPLY}\" authorId=\"{author}\" created=\"2026-01-03T00:00:00.000\"><p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\"/><a:t>Reply stays</a:t></a:r></a:p></p188:txBody></p188:reply></p188:replyLst>\
<p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"ko-KR\" altLang=\"en-US\" dirty=\"0\"/><a:t>Old</a:t></a:r></a:p><a:p><a:r><a:rPr lang=\"ko-KR\"/><a:t>second</a:t></a:r></a:p></p188:txBody>\
<p188:extLst><p:ext xmlns:p=\"{NS_PML}\" uri=\"{EXT}\"><p223:reactions xmlns:p223=\"urn:reactions\"/></p:ext></p188:extLst></p188:cm>\
<p188:cm id=\"{BARE}\" authorId=\"{author}\" created=\"2026-01-04T00:00:00.000\"><pc:sldMkLst xmlns:pc=\"{PC}\"><pc:docMk/><pc:sldMk cId=\"0\" sldId=\"256\"/></pc:sldMkLst><p188:extLst/></p188:cm>\
</p188:cmLst>"
    )
}

#[test]
fn modern_comment_edit_patches_only_its_paragraphs() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    add_comment(&mut w, S, "Kim", "seed", &CommentAnchor::Slide)?;
    let author = read_comments(&w, S)?[0].author_id.clone();
    let path = target(&w, S, REL_COMMENTS_MODERN);
    let before = modern_comments(&author);
    w.stage(&path, before.clone());
    let legacy_xml = legacy(&mut w, &legacy_comments())?;

    edit_comment_text(&mut w, S, CM, "New & line\r\ntwo")?;
    let rpr = r#"<a:rPr lang="ko-KR" altLang="en-US" dirty="0"/>"#;
    let after = w.read_utf8(&path)?;
    assert_eq!(
        after,
        before.replace(
            &format!(r#"<a:p><a:r>{rpr}<a:t>Old</a:t></a:r></a:p><a:p><a:r><a:rPr lang="ko-KR"/><a:t>second</a:t></a:r></a:p>"#),
            &format!(r#"<a:p><a:r>{rpr}<a:t xml:space="preserve">New &amp; line</a:t></a:r></a:p><a:p><a:r>{rpr}<a:t xml:space="preserve">two</a:t></a:r></a:p>"#),
        )
    );
    edit_comment_text(&mut w, S, REPLY, "Reply edited")?;
    edit_comment_text(&mut w, S, BARE, "Fresh")?;
    assert_eq!(
        w.read_utf8(&path)?,
        after
            .replace(
                "<a:t>Reply stays</a:t>",
                r#"<a:t xml:space="preserve">Reply edited</a:t>"#
            )
            .replace(
                "</pc:sldMkLst><p188:extLst/>",
                &format!(r#"</pc:sldMkLst><p188:txBody xmlns:p188="{NS_P188}" xmlns:a="{NS_DML}"><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t xml:space="preserve">Fresh</a:t></a:r></a:p></p188:txBody><p188:extLst/>"#)
            )
    );
    // Each format edits only its own part.
    assert_eq!(w.read_utf8(LEGACY)?, legacy_xml);
    let modern_xml = w.read_utf8(&path)?;
    edit_comment_text(&mut w, S, "1:1", "legacy only")?;
    assert_eq!(w.read_utf8(&path)?, modern_xml);
    assert!(matches!(
        edit_comment_text(&mut w, S, "{00000000-0000-0000-0000-000000000000}", "x"),
        Err(PptxError::NotFound(_))
    ));

    let d = reopen(&d, w)?;
    let all = d.comments(256)?;
    let modern: Vec<_> = all
        .iter()
        .filter(|c| c.format == CommentFormat::Modern365)
        .collect();
    assert_eq!(modern.len(), 2);
    let c = modern.iter().find(|c| c.id == CM).unwrap();
    assert_eq!(
        (c.author.as_str(), c.text.as_str(), c.resolved),
        ("Kim", "New & line\ntwo", Some(true))
    );
    assert_eq!(c.created.as_deref(), Some("2026-01-02T03:04:05.678"));
    assert_eq!(c.anchor, CommentAnchor::Shape(2));
    assert_eq!(c.replies.len(), 1);
    assert_eq!(
        (
            c.replies[0].id.as_str(),
            c.replies[0].author.as_str(),
            c.replies[0].text.as_str()
        ),
        (REPLY, "Kim", "Reply edited")
    );
    let bare = modern.iter().find(|c| c.id == BARE).unwrap();
    assert_eq!(bare.text, "Fresh");
    let legacy = all.iter().find(|c| c.id == "1:1").unwrap();
    assert_eq!(
        (legacy.format, legacy.text.as_str()),
        (CommentFormat::Legacy, "legacy only")
    );
    Ok(())
}

#[test]
fn rich_speaker_notes_round_trip() -> Result<()> {
    let style = |f: fn(&mut TextStyle)| {
        let mut s = TextStyle::default();
        f(&mut s);
        s
    };
    let notes = TextBody {
        props: TextBodyProps {
            left_inset: Some(91440),
            anchor: Some(TextAnchor::Top),
            wrap: Some(true),
            ..Default::default()
        },
        paragraphs: vec![
            TextParagraph {
                style: style(|s| {
                    s.bullet = Some(BulletSpec::Char("•".into()));
                    s.margin_left = Some(342900);
                    s.indent = Some(-342900);
                }),
                runs: vec![
                    TextRun {
                        style: style(|s| s.bold = Some(true)),
                        ..run("Bold")
                    },
                    run(" and "),
                    TextRun {
                        style: style(|s| s.italic = Some(true)),
                        ..run("italic")
                    },
                ],
                ..Default::default()
            },
            TextParagraph {
                level: 1,
                style: style(|s| {
                    s.bullet = Some(BulletSpec::AutoNum {
                        scheme: "arabicPeriod".into(),
                        start_at: 3,
                    })
                }),
                runs: vec![TextRun {
                    style: style(|s| s.underline = Some("sng".into())),
                    hyperlink: Some(HyperlinkAction::External(
                        "https://example.com/a?b=1&c=2".into(),
                    )),
                    ..run("Link")
                }],
                ..Default::default()
            },
            TextParagraph {
                style: style(|s| s.align = Some(TextAlign::Right)),
                runs: vec![
                    TextRun {
                        style: style(|s| {
                            s.size_100pt = Some(2400);
                            s.fill =
                                Some(FillSpec::Solid(ColorSpec::Srgb([0x11, 0x22, 0x33], vec![])));
                        }),
                        ..run("line one")
                    },
                    TextRun {
                        line_break: true,
                        ..run("\n")
                    },
                    run("line two <&>"),
                ],
                ..Default::default()
            },
        ],
        xml_span: None,
    };
    let d = PptxDeck::blank()?;
    let d = apply(
        &d,
        &[PptxEdit::SetNotes {
            slide_id: 256,
            body: notes.clone(),
        }],
    )?;
    let read = d.notes(256)?.unwrap();
    assert_eq!(without_spans(read.body.clone()), notes);
    let w = WorkingParts::new(d.package());
    let link = w
        .read_rels(&read.part_path)?
        .into_iter()
        .find(|r| r.rel_type == REL_HYPERLINK)
        .unwrap();
    assert!(link.is_external());
    assert_eq!(link.target, "https://example.com/a?b=1&c=2");

    // Rewriting the read body is lossless; editing one run leaves the rest.
    let xml = w.read_utf8(&read.part_path)?;
    let mut edited = read.body.clone();
    edited.paragraphs[0].runs[0].text = "Strong".into();
    let mut w = WorkingParts::new(d.package());
    set_notes(&mut w, S, &read.body)?;
    assert_eq!(w.read_utf8(&read.part_path)?, xml);
    set_notes(&mut w, S, &edited)?;
    assert_eq!(
        w.read_utf8(&read.part_path)?,
        xml.replacen(">Bold<", ">Strong<", 1)
    );
    let d = reopen(&d, w)?;
    assert_eq!(
        without_spans(d.notes(256)?.unwrap().body),
        without_spans(edited)
    );
    Ok(())
}

fn shape(name: &str, text: &str, title: bool, x: i64) -> ShapeNode {
    ShapeNode {
        id: 0,
        name: name.into(),
        alt_title: None,
        alt_desc: None,
        placeholder: title.then(|| PlaceholderRef {
            kind: "title".into(),
            idx: None,
        }),
        raw_xfrm: Some(xfrm(x)),
        effective_xfrm: None,
        xml_span: XmlSpan::default(),
        style: None,
        locks: Default::default(),
        kind: ShapeKind::Shape {
            geom: None,
            fill: FillSpec::None,
            line: None,
            effects: Default::default(),
            text: Some(Box::new(lines(&[text]))),
        },
    }
}
fn xfrm(x: i64) -> Transform2D {
    Transform2D {
        off_x: x,
        off_y: 100,
        ext_cx: 1000,
        ext_cy: 500,
        ..Default::default()
    }
}
fn table(cells: [&str; 4]) -> TableData {
    let cell = |s: &str| TableCell {
        text: lines(&[s]),
        ..Default::default()
    };
    TableData {
        rows: vec![
            TableRow {
                height_emu: 200000,
                cells: vec![cell(cells[0]), cell(cells[1])],
            },
            TableRow {
                height_emu: 200000,
                cells: vec![cell(cells[2]), cell(cells[3])],
            },
        ],
        cols_emu: vec![100000; 2],
        ..Default::default()
    }
}
fn chart(values: [f64; 2]) -> ChartEditPayload {
    ChartEditPayload {
        kind: Some(ChartKind::Col),
        title: Some("Sales".into()),
        series: Some(vec![ChartSeriesData {
            name: "2026".into(),
            categories: vec!["Q1".into(), "Q2".into()],
            values: values.map(Some).to_vec(),
            ..Default::default()
        }]),
        workbook_bytes: Some(vec![values[0] as u8; 4]),
        ..Default::default()
    }
}
/// Shape and comment ids of [base_deck].
struct Ids {
    title: u32,
    body: u32,
    boxed: u32,
    obsolete: String,
    table: u32,
    chart: u32,
    comment: String,
}
/// Four slides: 256 with a title, two text boxes, notes and two comments,
/// 257 with a table, 258 with a chart and 259 titled Appendix.
fn base_deck() -> Result<(PptxDeck, Ids)> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let title = add_shape(&mut w, S, &shape("Title", "Quarterly review", true, 100))?;
    let body = add_shape(&mut w, S, &shape("Body", "Hello", false, 200))?;
    let boxed = add_shape(&mut w, S, &shape("Box", "Box", false, 300))?;
    set_notes(&mut w, S, &lines(&["Speaker one"]))?;
    let comment = add_comment(&mut w, S, "Kim", "Check this", &CommentAnchor::Shape(body))?;
    let obsolete = add_comment(&mut w, S, "Lee", "Obsolete", &CommentAnchor::Slide)?;
    let mut ids = vec![];
    for i in 1..4 {
        ids.push(add_slide(&mut w, MAIN, i, LAYOUT)?);
    }
    assert_eq!(ids, [257, 258, 259]);
    let table = set_table(
        &mut w,
        "ppt/slides/slide2.xml",
        None,
        None,
        &table(["a", "b", "c", "d"]),
    )?;
    let chart = upsert_chart(
        &mut w,
        "ppt/slides/slide3.xml",
        None,
        None,
        &chart([1., 2.]),
    )?;
    add_shape(
        &mut w,
        "ppt/slides/slide4.xml",
        &shape("Title", "Appendix", true, 100),
    )?;
    let ids = Ids {
        title,
        body,
        boxed,
        obsolete,
        table,
        chart,
        comment,
    };
    Ok((reopen(&d, w)?, ids))
}

#[test]
fn identical_decks_have_no_changes() -> Result<()> {
    let (base, _) = base_deck()?;
    assert!(compare_decks(&base, &base)?.is_empty());
    assert_eq!(diff_decks(&base, &base)?, DeckDiff::default());
    let saved = apply(&base, &[])?;
    let same = compare_decks(&base, &saved)?;
    assert!(same.is_empty());
    assert_eq!(
        same.slides
            .iter()
            .map(|s| (s.base_slide_id, s.target_slide_id, s.status))
            .collect::<Vec<_>>(),
        [256, 257, 258, 259].map(|id| (Some(id), Some(id), SlideStatus::Unchanged))
    );
    // A comment on slide 257 rewrites its XML and relationships; only the
    // comment is reported, not the shifted table.
    let commented = apply(
        &base,
        &[PptxEdit::AddComment {
            slide_id: 257,
            author: "Kim".into(),
            text: "Only this".into(),
            anchor: CommentAnchor::Slide,
        }],
    )?;
    let c = compare_decks(&base, &commented)?;
    let changed: Vec<_> = c
        .slides
        .iter()
        .filter(|s| s.status != SlideStatus::Unchanged)
        .collect();
    assert_eq!(changed.len(), 1);
    assert_eq!(changed[0].base_slide_id, Some(257));
    assert!(changed[0].shapes.is_empty());
    assert_eq!(
        changed[0]
            .comments
            .iter()
            .map(|c| (c.change, c.new_text.as_deref()))
            .collect::<Vec<_>>(),
        [(CommentDiff::Added, Some("Only this"))]
    );
    Ok(())
}

#[test]
fn mutated_deck_reports_exact_structured_changes() -> Result<()> {
    let (base, ids) = base_deck()?;
    let mut boxed = base
        .shapes(256)?
        .into_iter()
        .find(|s| s.id == ids.boxed)
        .unwrap();
    if let ShapeKind::Shape { fill, .. } = &mut boxed.kind {
        *fill = FillSpec::Solid(ColorSpec::Srgb([0xFF, 0, 0], vec![]));
    }
    let target = apply(
        &base,
        &[
            PptxEdit::SetText {
                slide_id: 256,
                shape_id: ids.body,
                text: lines(&["Hello world"]),
            },
            PptxEdit::MoveResizeRotateShape {
                slide_id: 256,
                shape_id: ids.title,
                xfrm: xfrm(500),
            },
            PptxEdit::UpdateShape {
                slide_id: 256,
                shape: Box::new(boxed),
            },
            PptxEdit::SetNotes {
                slide_id: 256,
                body: lines(&["Speaker two"]),
            },
            PptxEdit::EditComment {
                slide_id: 256,
                id: ids.comment.clone(),
                text: "Check this again".into(),
            },
            PptxEdit::ResolveComment {
                slide_id: 256,
                id: ids.comment.clone(),
                resolved: true,
            },
            PptxEdit::DeleteComment {
                slide_id: 256,
                id: ids.obsolete.clone(),
            },
            PptxEdit::AddComment {
                slide_id: 256,
                author: "Lee".into(),
                text: "New thread".into(),
                anchor: CommentAnchor::Slide,
            },
            PptxEdit::SetTable {
                slide_id: 257,
                shape_id: Some(ids.table),
                xfrm: None,
                table: table(["a", "B", "c", "d"]),
            },
            PptxEdit::SetSlideHidden {
                slide_id: 257,
                hidden: true,
            },
            PptxEdit::SetSlideLayout {
                slide_id: 257,
                layout_part: "ppt/slideLayouts/slideLayout2.xml".into(),
            },
            PptxEdit::UpsertChart {
                slide_id: 258,
                shape_id: Some(ids.chart),
                xfrm: None,
                payload: Box::new(chart([3., 2.])),
            },
            PptxEdit::SetSlideBackground {
                slide_id: 258,
                fill: FillSpec::Solid(ColorSpec::Srgb([0, 0x80, 0], vec![])),
            },
            PptxEdit::AddSlide {
                index: 4,
                layout_part: LAYOUT.into(),
            },
            PptxEdit::DeleteSlide { slide_id: 259 },
            PptxEdit::ReorderSlide {
                slide_id: 258,
                index: 0,
            },
        ],
    )?;
    let c = compare_decks(&base, &target)?;
    assert_eq!(
        (&c.slide_size, &c.core_properties, &c.sections, &c.themes),
        (&None, &vec![], &None, &None)
    );
    use SlideStatus::*;
    assert_eq!(
        c.slides
            .iter()
            .map(|s| (
                s.base_slide_id,
                s.target_slide_id,
                s.base_index,
                s.target_index,
                s.status,
                s.reordered
            ))
            .collect::<Vec<_>>(),
        [
            (Some(258), Some(258), Some(2), Some(0), Modified, true),
            (Some(256), Some(256), Some(0), Some(1), Modified, false),
            (Some(257), Some(257), Some(1), Some(2), Modified, false),
            (Some(259), None, Some(3), None, Removed, false),
            (None, Some(260), None, Some(3), Added, false),
        ]
    );
    let [chart_slide, first, table_slide, removed, added] = &c.slides[..] else {
        unreachable!()
    };

    assert!(chart_slide.background_changed);
    assert_eq!((&chart_slide.hidden, &chart_slide.layout), (&None, &None));
    let [ShapeChange {
        shape_id,
        change: ShapeDiff::ChartChanged { old, new },
        ..
    }] = &chart_slide.shapes[..]
    else {
        panic!("{:?}", chart_slide.shapes)
    };
    assert_eq!(*shape_id, ids.chart);
    assert_eq!(old.series[0].values, [Some(1.), Some(2.)]);
    assert_eq!(new.series[0].values, [Some(3.), Some(2.)]);
    assert!(chart_slide.notes.is_none() && chart_slide.comments.is_empty());

    assert_eq!(
        first.shapes,
        [
            ShapeChange {
                shape_id: ids.title,
                name: "Title".into(),
                change: ShapeDiff::MovedResized {
                    old: Some(xfrm(100)),
                    new: Some(xfrm(500)),
                },
            },
            ShapeChange {
                shape_id: ids.body,
                name: "Body".into(),
                change: ShapeDiff::TextChanged {
                    old_text: "Hello".into(),
                    new_text: "Hello world".into(),
                },
            },
            ShapeChange {
                shape_id: ids.boxed,
                name: "Box".into(),
                change: ShapeDiff::StyleChanged {
                    properties: vec!["fill".into()],
                },
            },
        ]
    );
    assert_eq!(
        first.notes,
        Some(NotesChange {
            old_notes: "Speaker one".into(),
            new_notes: "Speaker two".into(),
        })
    );
    let thread = target
        .comments(256)?
        .into_iter()
        .find(|c| c.text == "New thread")
        .unwrap()
        .id;
    let mut comments = first.comments.clone();
    comments.sort_by_key(|c| c.change as u8);
    let change =
        |id: &str, author: &str, change, old: Option<&str>, new: Option<&str>| CommentChange {
            id: id.into(),
            author: author.into(),
            change,
            old_text: old.map(Into::into),
            new_text: new.map(Into::into),
        };
    assert_eq!(
        comments,
        [
            change(&thread, "Lee", CommentDiff::Added, None, Some("New thread")),
            change(
                &ids.obsolete,
                "Lee",
                CommentDiff::Removed,
                Some("Obsolete"),
                None
            ),
            change(
                &ids.comment,
                "Kim",
                CommentDiff::Edited,
                Some("Check this"),
                Some("Check this again")
            ),
            change(
                &ids.comment,
                "Kim",
                CommentDiff::Resolved,
                Some("Check this"),
                Some("Check this again")
            ),
        ]
    );
    assert!(first.hidden.is_none() && first.layout.is_none() && !first.background_changed);

    assert_eq!(
        table_slide.hidden,
        Some(ValueChange {
            old: false,
            new: true
        })
    );
    assert_eq!(
        table_slide.layout,
        Some(ValueChange {
            old: Some("Blank".into()),
            new: Some("TitleAndContent".into())
        })
    );
    assert_eq!(
        table_slide.shapes,
        [ShapeChange {
            shape_id: ids.table,
            name: base.shapes(257)?[0].name.clone(),
            change: ShapeDiff::TableChanged {
                rows: ValueChange { old: 2, new: 2 },
                cols: ValueChange { old: 2, new: 2 },
                cells: vec![(0, 1)],
            },
        }]
    );
    for s in [removed, added] {
        assert!(s.shapes.is_empty() && s.notes.is_none() && s.comments.is_empty());
    }

    let slide = |b, t, kind, moved, changed: Vec<u32>, notes, comments| SlideDiff {
        base_slide_id: b,
        target_slide_id: t,
        kind,
        moved,
        shapes_added: vec![],
        shapes_removed: vec![],
        shapes_changed: changed,
        notes_changed: notes,
        comments_changed: comments,
    };
    use DiffKind::Changed;
    assert_eq!(
        base.diff_against(&target)?,
        DeckDiff {
            slides: vec![
                slide(
                    Some(258),
                    Some(258),
                    Changed,
                    true,
                    vec![ids.chart],
                    false,
                    false
                ),
                slide(
                    Some(256),
                    Some(256),
                    Changed,
                    false,
                    vec![ids.title, ids.body, ids.boxed],
                    true,
                    true
                ),
                slide(
                    Some(257),
                    Some(257),
                    Changed,
                    false,
                    vec![ids.table],
                    false,
                    false
                ),
                slide(
                    Some(259),
                    None,
                    DiffKind::Removed,
                    false,
                    vec![],
                    false,
                    false
                ),
                slide(
                    None,
                    Some(260),
                    DiffKind::Added,
                    false,
                    vec![],
                    false,
                    false
                ),
            ],
            core_properties_changed: false,
            slide_size_changed: false,
        }
    );
    // Shapes added and removed within a slide.
    let mut w = WorkingParts::new(target.package());
    let extra = add_shape(
        &mut w,
        "ppt/slides/slide1.xml",
        &shape("Extra", "x", false, 9),
    )?;
    delete_shape_by_id(&mut w, ids.body);
    let edited = reopen(&target, w)?;
    let d = target.diff_against(&edited)?;
    assert_eq!(
        d.slides,
        [SlideDiff {
            shapes_added: vec![extra],
            shapes_removed: vec![ids.body],
            ..slide(Some(256), Some(256), Changed, false, vec![], false, false)
        }]
    );
    Ok(())
}
fn delete_shape_by_id(w: &mut WorkingParts<'_>, id: u32) {
    bitefoundry_pptx::shapes::delete_shape(w, S, id).unwrap();
}

#[test]
fn deck_metadata_and_slide_pairing_without_ids() -> Result<()> {
    let (base, _) = base_deck()?;
    let theme = WorkingParts::new(base.package()).read_utf8("ppt/theme/theme1.xml")?;
    let size = SlideSize {
        cx_emu: 9144000,
        cy_emu: 6858000,
        kind: Some("screen4x3".into()),
    };
    let meta = apply(
        &base,
        &[
            PptxEdit::SetCoreProperties(CoreProperties {
                title: Some("Deck".into()),
                ..Default::default()
            }),
            PptxEdit::SetSlideSize(size.clone()),
            PptxEdit::UpsertSection(SectionInfo {
                id: "{5E3F2B6A-1C2D-4E5F-8A9B-0C1D2E3F4A5B}".into(),
                name: "Intro".into(),
                slide_ids: vec![256, 257, 258, 259],
            }),
            PptxEdit::ApplyTheme {
                master_part: "ppt/slideMasters/slideMaster1.xml".into(),
                theme_xml: theme.replacen(r#"name="Default""#, r#"name="Retheme""#, 1),
            },
        ],
    )?;
    let c = compare_decks(&base, &meta)?;
    assert_eq!(
        c.slide_size,
        Some(ValueChange {
            old: base.summary().slide_size.clone(),
            new: meta.summary().slide_size.clone(),
        })
    );
    assert_eq!(meta.summary().slide_size, size);
    assert_eq!(
        c.core_properties,
        [PropertyChange {
            name: "title".into(),
            old: None,
            new: Some("Deck".into()),
        }]
    );
    assert_eq!(
        c.sections,
        Some(ValueChange {
            old: vec![],
            new: vec!["Intro".to_string()],
        })
    );
    assert_eq!(
        c.themes,
        Some(ValueChange {
            old: vec!["Default".to_string()],
            new: vec!["Retheme".to_string()],
        })
    );
    let d = base.diff_against(&meta)?;
    assert!(d.core_properties_changed && d.slide_size_changed);

    // A copy of slide 259 replaces it: no id in common, the same title.
    let copied = apply(
        &base,
        &[
            PptxEdit::DuplicateSlide {
                slide_id: 259,
                index: 4,
            },
            PptxEdit::DeleteSlide { slide_id: 259 },
        ],
    )?;
    let pair = |target: &PptxDeck| -> Result<Vec<_>> {
        Ok(compare_decks(&base, target)?
            .slides
            .into_iter()
            .filter(|s| s.base_slide_id != s.target_slide_id)
            .map(|s| (s.base_slide_id, s.target_slide_id, s.status, s.shapes))
            .collect())
    };
    assert_eq!(
        pair(&copied)?,
        [(Some(259), Some(260), SlideStatus::Unchanged, vec![])]
    );
    assert_eq!(base.diff_against(&copied)?, DeckDiff::default());
    // A similar title at the same position still pairs, as a text change.
    let title = |text: &str| -> Result<PptxDeck> {
        apply(
            &copied,
            &[PptxEdit::SetText {
                slide_id: 260,
                shape_id: 2,
                text: lines(&[text]),
            }],
        )
    };
    assert_eq!(
        pair(&title("Appendix A")?)?,
        [(
            Some(259),
            Some(260),
            SlideStatus::Modified,
            vec![ShapeChange {
                shape_id: 2,
                name: "Title".into(),
                change: ShapeDiff::TextChanged {
                    old_text: "Appendix".into(),
                    new_text: "Appendix A".into(),
                },
            }]
        )]
    );
    // A different title is a removed slide and an added one.
    assert_eq!(
        pair(&title("Budget")?)?,
        [
            (Some(259), None, SlideStatus::Removed, vec![]),
            (None, Some(260), SlideStatus::Added, vec![]),
        ]
    );
    Ok(())
}

const DIAGRAM_LAYOUT: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout";
const DIAGRAM_STYLE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle";
const DIAGRAM_COLORS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors";
const FONT: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font";
const DML_CT: &str = "application/vnd.openxmlformats-officedocument.drawingml";

fn add_xml(w: &mut WorkingParts<'_>, part: &str, before: &str, content: &str) {
    let mut xml = w.read_utf8(part).unwrap();
    xml.insert_str(xml.rfind(before).unwrap(), content);
    w.stage(part, xml);
}
fn main_rel(w: &WorkingParts<'_>, slide: &str) -> String {
    let rels = w.read_rels(MAIN).unwrap();
    let mut r = rels.into_iter();
    r.find(|r| resolve_rel_target(MAIN, &r.target).unwrap() == slide)
        .unwrap()
        .id
}
/// SmartArt on slide 1 whose data model and drawing say \`text\`; returns its
/// graphic frame.
fn smartart(w: &mut WorkingParts<'_>, text: &str) -> Result<String> {
    let t = format!(r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>{text}</a:t></a:r></a:p>"#);
    let parts = [
        (
            "data1",
            REL_DIAGRAM_DATA,
            format!("{DML_CT}.diagramData+xml"),
            format!(
                r#"<dgm:dataModel xmlns:dgm="{NS_DGM}" xmlns:a="{NS_DML}"><dgm:ptLst><dgm:pt modelId="{{0}}" type="doc"><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/>{t}</dgm:t></dgm:pt></dgm:ptLst><dgm:cxnLst/></dgm:dataModel>"#
            ),
        ),
        (
            "layout1",
            DIAGRAM_LAYOUT,
            format!("{DML_CT}.diagramLayout+xml"),
            format!(
                r#"<dgm:layoutDef xmlns:dgm="{NS_DGM}" uniqueId="urn:microsoft.com/office/officeart/2005/8/layout/default"/>"#
            ),
        ),
        (
            "quickStyle1",
            DIAGRAM_STYLE,
            format!("{DML_CT}.diagramStyle+xml"),
            format!(
                r#"<dgm:styleDef xmlns:dgm="{NS_DGM}" uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/simple1"/>"#
            ),
        ),
        (
            "colors1",
            DIAGRAM_COLORS,
            format!("{DML_CT}.diagramColors+xml"),
            format!(
                r#"<dgm:colorsDef xmlns:dgm="{NS_DGM}" uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/accent1_2"/>"#
            ),
        ),
        (
            "drawing1",
            REL_DIAGRAM_DRAWING,
            "application/vnd.ms-office.drawingml.diagramDrawing+xml".into(),
            format!(
                r#"<dsp:drawing xmlns:dsp="{NS_DSP}" xmlns:a="{NS_DML}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/><dsp:sp modelId="{{1}}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr/><dsp:txBody><a:bodyPr/><a:lstStyle/>{t}</dsp:txBody></dsp:sp></dsp:spTree></dsp:drawing>"#
            ),
        ),
    ];
    let mut ids = vec![];
    for (name, rel, ct, xml) in parts {
        let path = format!("ppt/diagrams/{name}.xml");
        w.stage(&path, xml);
        w.ensure_ct_override(&path, &ct)?;
        ids.push(w.ensure_rel(S, rel, &format!("../diagrams/{name}.xml"), false)?);
    }
    let frame = format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="20" name="Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic><a:graphicData uri="{NS_DGM}"><dgm:relIds xmlns:dgm="{NS_DGM}" r:dm="{}" r:lo="{}" r:qs="{}" r:cs="{}"/></a:graphicData></a:graphic></p:graphicFrame>"#,
        ids[0], ids[1], ids[2], ids[3]
    );
    add_xml(w, S, "</p:spTree>", &frame);
    Ok(frame)
}
/// An embedded font, SmartArt, a video, an SVG picture, a transition and an
/// animation on slide 1; returns the slide XML that carries them.
fn rich(w: &mut WorkingParts<'_>) -> Result<Vec<String>> {
    w.stage("ppt/fonts/font1.fntdata", vec![1, 2, 3]);
    w.ensure_ct_default("fntdata", "application/x-fontdata")?;
    let font = w.ensure_rel(MAIN, FONT, "fonts/font1.fntdata", false)?;
    let fonts = format!(
        r#"<p:embeddedFontLst><p:embeddedFont><p:font typeface="Lato" charset="0"/><p:regular r:id="{font}"/></p:embeddedFont></p:embeddedFontLst>"#
    );
    add_xml(w, MAIN, "<p:defaultTextStyle", &fonts);
    let frame = smartart(w, "Plan")?;
    for (name, bytes) in [
        ("media1.mp4", b"mp4".to_vec()),
        ("image1.png", vec![0x89, b'P', b'N', b'G']),
        ("image2.png", vec![0x89, b'P', b'N', b'G', 2]),
        ("image3.svg", b"<svg/>".to_vec()),
    ] {
        w.stage(&format!("ppt/media/{name}"), bytes);
    }
    w.ensure_ct_default("mp4", "video/mp4")?;
    w.ensure_ct_default("png", "image/png")?;
    w.ensure_ct_default("svg", "image/svg+xml")?;
    let video = w.ensure_rel(S, REL_VIDEO, "../media/media1.mp4", false)?;
    let media = w.ensure_rel(S, REL_MEDIA, "../media/media1.mp4", false)?;
    let poster = w.ensure_rel(S, REL_IMAGE, "../media/image1.png", false)?;
    let png = w.ensure_rel(S, REL_IMAGE, "../media/image2.png", false)?;
    let svg = w.ensure_rel(S, REL_IMAGE, "../media/image3.svg", false)?;
    let pic = |id: u32, nv: &str, blip: &str| {
        format!(
            r#"<p:pic><p:nvPicPr><p:cNvPr id="{id}" name="Pic {id}"/><p:cNvPicPr/><p:nvPr>{nv}</p:nvPr></p:nvPicPr><p:blipFill>{blip}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#
        )
    };
    let movie = pic(
        21,
        &format!(
            r#"<a:videoFile r:link="{video}"/><p:extLst><p:ext uri="{{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}}"><p14:media xmlns:p14="{NS_P14}" r:embed="{media}"/></p:ext></p:extLst>"#
        ),
        &format!(r#"<a:blip r:embed="{poster}"/>"#),
    );
    let vector = pic(
        22,
        "",
        &format!(
            r#"<a:blip r:embed="{png}"><a:extLst><a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}"><asvg:svgBlip xmlns:asvg="{NS_SVG_BLIP}" r:embed="{svg}"/></a:ext></a:extLst></a:blip>"#
        ),
    );
    add_xml(w, S, "</p:spTree>", &(movie.clone() + &vector));
    let timing = r#"<p:transition spd="med"><p:fade/></p:transition><p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:par><p:cTn id="2" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="3" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="22"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"#;
    add_xml(w, S, "</p:sld>", timing);
    Ok(vec![fonts, frame, movie, vector, timing.into()])
}
const PRES_PROPS: &str = "ppt/presProps.xml";

#[test]
fn sanitize_cleans_custom_shows_and_keeps_rich_parts() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let kept = rich(&mut w)?;
    let (hidden, last) = (
        add_slide(&mut w, MAIN, 1, LAYOUT)?,
        add_slide(&mut w, MAIN, 2, LAYOUT)?,
    );
    let s2 = "ppt/slides/slide2.xml";
    set_slide_hidden(&mut w, s2, true)?;
    for slide in [S, s2] {
        set_notes(&mut w, slide, &lines(&["Speaker"]))?;
        add_comment(&mut w, slide, "Kim", "Note", &CommentAnchor::Slide)?;
    }
    let [a, b, c] = [S, s2, "ppt/slides/slide3.xml"].map(|s| main_rel(&w, s));
    add_xml(
        &mut w,
        MAIN,
        "<p:defaultTextStyle",
        &format!(
            r#"<p:custShowLst><p:custShow name="Tour" id="5"><p:sldLst><p:sld r:id="{a}"/><p:sld r:id="{b}"/><p:sld r:id="{c}"/></p:sldLst></p:custShow><p:custShow name="Hidden only" id="6"><p:sldLst><p:sld r:id="{b}"/></p:sldLst></p:custShow></p:custShowLst>"#
        ),
    );
    let props = format!(
        r#"<p:presentationPr xmlns:p="{NS_PML}"><p:showPr showNarration="1"><p:custShow id="6"/></p:showPr></p:presentationPr>"#
    );
    w.stage(PRES_PROPS, props.clone());
    w.ensure_ct_override(
        PRES_PROPS,
        "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml",
    )?;
    w.ensure_rel(MAIN, &format!("{NS_REL}/presProps"), "presProps.xml", false)?;
    w.ensure_rel(
        "",
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail",
        "docProps/thumbnail.jpeg",
        false,
    )?;
    w.stage("docProps/thumbnail.jpeg", vec![1]);
    let d = reopen(&d, w)?;
    assert_eq!(d.custom_shows_full()?.len(), 2);
    let before = WorkingParts::new(d.package());
    let rich_parts: Vec<_> = before
        .part_names()
        .into_iter()
        .filter(|p| {
            ["ppt/fonts/", "ppt/diagrams/", "ppt/media/"]
                .iter()
                .any(|d| p.starts_with(d))
        })
        .collect();
    assert_eq!(rich_parts.len(), 10);
    let rels: Vec<_> = before
        .read_rels(S)?
        .into_iter()
        .filter(|r| ![REL_NOTES_SLIDE, REL_COMMENTS_MODERN].contains(&r.rel_type.as_str()))
        .collect();

    let s = apply(
        &d,
        &[PptxEdit::Sanitize {
            doc_props: true,
            thumbnail: true,
            comments: true,
            notes: true,
            hidden_slides: true,
        }],
    )?;
    let w = WorkingParts::new(s.package());
    assert_eq!(
        s.slides().iter().map(|s| s.slide_id).collect::<Vec<_>>(),
        [256, last]
    );
    assert!(!w.has_part(s2) && hidden == 257);
    assert_eq!(
        s.custom_shows_full()?,
        [CustomShowSpec {
            id: 5,
            name: "Tour".into(),
            slide_ids: vec![256, last],
        }]
    );
    assert_eq!(
        w.read_utf8(PRES_PROPS)?,
        props.replace(r#"<p:custShow id="6"/>"#, "")
    );
    for p in &rich_parts {
        assert_eq!(w.read(p)?, before.read(p)?, "{p}");
    }
    assert_eq!(w.read_rels(S)?, rels);
    let slide = w.read_utf8(S)?;
    for xml in &kept[1..] {
        assert!(slide.contains(xml.as_str()), "{xml}");
    }
    assert!(w.read_utf8(MAIN)?.contains(&kept[0]));
    assert_eq!(s.embedded_fonts()?[0].typeface, "Lato");
    assert!(!slide.contains("commentRel"));
    assert!(s.notes(256)?.is_none() && s.comments(256)?.is_empty());
    for gone in [
        "docProps/core.xml",
        "docProps/thumbnail.jpeg",
        "ppt/authors.xml",
    ] {
        assert!(!w.has_part(gone), "{gone}");
    }
    assert!(!w
        .part_names()
        .iter()
        .any(|p| p.starts_with("ppt/comments/") || p.starts_with("ppt/notesSlides/")));
    Ok(())
}

#[test]
fn sanitize_drops_a_custom_show_list_left_empty() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    add_slide(&mut w, MAIN, 1, LAYOUT)?;
    let s2 = "ppt/slides/slide2.xml";
    set_slide_hidden(&mut w, s2, true)?;
    let b = main_rel(&w, s2);
    add_xml(
        &mut w,
        MAIN,
        "<p:defaultTextStyle",
        &format!(
            r#"<p:custShowLst><p:custShow name="Hidden" id="3"><p:sldLst><p:sld r:id="{b}"/></p:sldLst></p:custShow></p:custShowLst>"#
        ),
    );
    let props = format!(
        r#"<p:presentationPr xmlns:p="{NS_PML}"><p:showPr><p:custShow id="4"/></p:showPr></p:presentationPr>"#
    );
    w.stage(PRES_PROPS, props.clone());
    w.ensure_rel(MAIN, &format!("{NS_REL}/presProps"), "presProps.xml", false)?;
    let d = reopen(&d, w)?;
    // Without hidden_slides nothing about custom shows changes.
    let mut keep = WorkingParts::new(d.package());
    sanitize(&mut keep, MAIN, false, false, true, true, false)?;
    assert_eq!(
        keep.read_utf8(MAIN)?,
        WorkingParts::new(d.package()).read_utf8(MAIN)?
    );
    let mut w = WorkingParts::new(d.package());
    sanitize(&mut w, MAIN, false, false, false, false, true)?;
    let main = w.read_utf8(MAIN)?;
    assert!(!main.contains("custShow"), "{main}");
    // A show the removal did not empty is not touched in presProps.
    assert_eq!(w.read_utf8(PRES_PROPS)?, props);
    let s = reopen(&d, w)?;
    assert!(s.custom_shows().is_empty());
    assert_eq!(s.slides().len(), 1);
    Ok(())
}

const TEMPLATE_CT: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml";

#[test]
fn template_instantiation_fills_smartart_and_fields() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    w.ensure_ct_override(MAIN, TEMPLATE_CT)?;
    smartart(&mut w, "{{name}}")?;
    add_xml(
        &mut w,
        S,
        "</p:spTree>",
        r#"<p:sp><p:nvSpPr><p:cNvPr id="30" name="Date"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:fld id="{1}" type="datetime1"><a:rPr lang="en-US"/><a:t>{{date}}</a:t></a:fld><a:r><a:t> by {{name}}</a:t></a:r></a:p></p:txBody></p:sp>"#,
    );
    let potx = reopen(&d, w)?;
    let ct = |d: &PptxDeck| presentation_content_type(&WorkingParts::new(d.package()), MAIN);
    assert_eq!(ct(&potx)?.as_deref(), Some(TEMPLATE_CT));
    let values = BTreeMap::from([
        ("name".to_string(), "Ada".to_string()),
        ("date".to_string(), "2026-12-15".to_string()),
    ]);
    let out = apply(&potx, &[PptxEdit::FillTemplate { values }])?;
    assert_eq!(
        ct(&out)?.as_deref(),
        Some("application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml")
    );
    let w = WorkingParts::new(out.package());
    let slide = w.read_utf8(S)?;
    assert!(
        slide.contains(r#"<a:fld id="{1}" type="datetime1"><a:rPr lang="en-US"/><a:t>2026-12-15</a:t></a:fld><a:r><a:t xml:space="preserve"> by Ada</a:t></a:r>"#),
        "{slide}"
    );
    for part in ["ppt/diagrams/data1.xml", "ppt/diagrams/drawing1.xml"] {
        let xml = w.read_utf8(part)?;
        assert!(
            xml.contains("<a:t>Ada</a:t>") && !xml.contains("{{"),
            "{xml}"
        );
    }
    Ok(())
}
