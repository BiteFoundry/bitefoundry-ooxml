//! Raw XML edits and added parts in a deck's edit batch, raw reads, and `validate`.
use bitefoundry_pptx::*;

const MAIN: &str = "ppt/presentation.xml";
const MAIN_RELS: &str = "ppt/_rels/presentation.xml.rels";
const SLIDE: &str = "ppt/slides/slide1.xml";
const SLIDE_RELS: &str = "ppt/slides/_rels/slide1.xml.rels";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn png(len: usize) -> Vec<u8> {
    let mut b = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\0\x02\0\0\0\x03".to_vec();
    b.resize(len, 0);
    b
}
fn blank() -> PptxDeck {
    PptxDeck::blank().unwrap()
}
fn open(bytes: Vec<u8>) -> PptxDeck {
    PptxDeck::from_bytes(bytes, OpcConfig::default()).unwrap()
}
fn save(deck: &PptxDeck, edits: &[PptxEdit], opts: &EditOptions) -> Result<Vec<u8>> {
    let (patch, replay) = deck.apply_edits(edits, opts)?;
    assert_eq!(
        patch.added.len() + patch.modified.len() + patch.removed.len(),
        replay.deltas.len()
    );
    deck.save_patched_to_bytes(&patch)
}
fn apply(deck: &PptxDeck, edits: &[PptxEdit]) -> Result<PptxDeck> {
    let bytes = save(deck, edits, &EditOptions::default())?;
    assert_eq!(validate(&bytes).errors, []);
    Ok(open(bytes))
}
/// `deck` with `change` made to a part.
fn with(deck: &PptxDeck, part: &str, change: impl Fn(String) -> String) -> Vec<u8> {
    let mut patch = PackagePatch::default();
    match deck.package().read_part_xml_utf8(part) {
        Ok(xml) => patch.replace(part, change(xml)),
        Err(_) => patch.add(part, change(String::new())),
    };
    deck.package().save_patched_to_bytes(&patch).unwrap()
}
fn raw(part: &str, xpath: &str, action: RawAction, fragment: Option<&str>) -> PptxEdit {
    let xml_fragment = fragment.map(String::from);
    PptxEdit::RawSet(RawSet {
        xml_fragment,
        ..RawSet::new(part, xpath, action)
    })
}
fn attr(part: &str, xpath: &str, name: &str, value: &str) -> PptxEdit {
    let (attr_name, attr_value) = (Some(name.into()), Some(value.into()));
    PptxEdit::RawSet(RawSet {
        attr_name,
        attr_value,
        ..RawSet::new(part, xpath, RawAction::SetAttr)
    })
}
fn embed(xpath: &str, from: usize) -> PptxEdit {
    let (attr_name, attr_value_from_op) = (Some("r:embed".into()), Some(from));
    PptxEdit::RawSet(RawSet {
        attr_name,
        attr_value_from_op,
        ..RawSet::new(SLIDE, xpath, RawAction::SetAttr)
    })
}
fn image(part: &str, bytes: Vec<u8>) -> PptxEdit {
    PptxEdit::AddPart(AddPart {
        parent_part: SLIDE.into(),
        part_path: part.into(),
        content_type: "image/png".into(),
        rel_type: format!("{REL}/image"),
        bytes,
    })
}
const PIC: &str = r#"<p:pic><p:nvPicPr><p:cNvPr id="77" name="raw"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#;
const TREE: &str = "/p:sld/p:cSld/p:spTree";

#[test]
fn raw_edits_compose_with_the_edits_around_them() -> Result<()> {
    let deck = blank();
    let id = deck.slides()[0].slide_id;
    let hide = |hidden| PptxEdit::SetSlideHidden {
        slide_id: id,
        hidden,
    };
    let batch = [
        hide(true),
        image("ppt/media/raw.png", png(40)),
        raw(SLIDE, TREE, RawAction::Append, Some(PIC)),
        embed("//a:blip", 1),
        PptxEdit::DuplicateSlide {
            slide_id: id,
            index: 1,
        },
        hide(false),
    ];
    let out = apply(&deck, &batch)?;
    assert_eq!(out.slides().len(), 2);
    assert_eq!(
        out.package().read_part("ppt/media/raw.png").unwrap(),
        png(40)
    );
    for slide in out.slides() {
        let blip = out.raw_xml(
            &slide.part_path,
            Some("//p:pic/p:blipFill/a:blip"),
            None,
            None,
        )?;
        assert_eq!(blip.matches, 1);
        assert_eq!(
            out.shapes(slide.slide_id)?
                .iter()
                .filter(|s| s.id == 77)
                .count(),
            1
        );
    }
    // the last edit fails, so none is made
    let before = deck.package().to_zip_bytes().unwrap();
    for last in [
        raw(SLIDE, "//a:nothing", RawAction::Remove, None),
        raw(SLIDE, TREE, RawAction::Append, Some("<p:x>")),
        raw(SLIDE, TREE, RawAction::Append, Some("<!DOCTYPE x>")),
    ] {
        let mut bad = batch.to_vec();
        bad.push(last);
        assert!(deck.apply_edits(&bad, &EditOptions::default()).is_err());
    }
    assert_eq!(deck.package().to_zip_bytes().unwrap(), before);
    Ok(())
}

#[test]
fn a_recreated_part_does_not_revive_the_id_of_a_deleted_one() -> Result<()> {
    let deck = blank();
    let id = deck.slides()[0].slide_id;
    let mut batch = vec![
        image("ppt/media/image1.png", png(50)),
        image("ppt/media/image2.png", png(51)),
        image("ppt/media/image3.png", png(68)),
        raw(SLIDE, TREE, RawAction::Append, Some(PIC)),
        embed("//a:blip", 2),
    ];
    let state = |deck: &PptxDeck| {
        let len = deck
            .package()
            .read_part("ppt/media/image3.png")
            .unwrap()
            .len();
        let rel = "//rel:Relationship[@Id='rId4'][@Target='../media/image3.png']";
        (
            len,
            deck.raw_xml(SLIDE_RELS, Some(rel), None, None)
                .unwrap()
                .matches,
        )
    };
    assert_eq!(state(&apply(&deck, &batch)?), (68, 1));
    batch.push(PptxEdit::DeleteShape {
        slide_id: id,
        shape_id: 77,
    });
    assert!(apply(&deck, &batch)?
        .package()
        .read_part("ppt/media/image3.png")
        .is_err());
    batch.push(PptxEdit::AddPicture {
        slide_id: id,
        bytes: png(73),
        svg_bytes: None,
        xfrm: Transform2D {
            ext_cx: 9,
            ext_cy: 9,
            ..Default::default()
        },
        alt_title: None,
        alt_desc: None,
        crop: None,
        effects: Default::default(),
    });
    // the same name and the same id, but another part
    assert_eq!(state(&apply(&deck, &batch)?), (73, 1));
    batch.push(embed("//a:blip", 2));
    let e = apply(&deck, &batch).err().unwrap().to_string();
    assert!(
        e.contains("edit 7 (0-based): attr_value_from_op 2") && e.contains("deleted"),
        "{e}"
    );
    Ok(())
}

#[test]
fn an_id_needs_its_own_part_and_a_live_relationship() {
    let deck = blank();
    let add = image("ppt/media/a.png", png(40));
    let pic = raw(SLIDE, TREE, RawAction::Append, Some(PIC));
    let fails = |edits: &[PptxEdit], said: &str| {
        let e = apply(&deck, edits).err().unwrap().to_string();
        assert!(e.contains(said), "{e}");
    };
    let target = attr(
        SLIDE_RELS,
        "//rel:Relationship[@Id='rId2']",
        "Target",
        "../media/b.png",
    );
    fails(
        &[add.clone(), pic, target, embed("//a:blip", 0)],
        "no longer leads to ppt/media/a.png",
    );
    let mut other = RawSet::new(MAIN, "/p:presentation", RawAction::SetAttr);
    (other.attr_name, other.attr_value_from_op) = (Some("r:embed".into()), Some(0));
    fails(&[add, PptxEdit::RawSet(other)], "not of this part");
    let bad = PptxEdit::AddPart(AddPart {
        parent_part: SLIDE.into(),
        part_path: "ppt/tags/tag1.xml".into(),
        content_type: "application/vnd.openxmlformats-officedocument.presentationml.tags+xml"
            .into(),
        rel_type: format!("{REL}/tags"),
        bytes: b"<root><item></root>".to_vec(),
    });
    fails(&[bad], "at byte offset");
}

#[test]
fn slides_protection_signatures_and_macros_are_respected() -> Result<()> {
    let two = apply(
        &blank(),
        &[PptxEdit::DuplicateSlide {
            slide_id: blank().slides()[0].slide_id,
            index: 1,
        }],
    )?;
    let rel = two.slides()[1].rel_id.clone();
    let rel = format!("//rel:Relationship[@Id='{rel}']");
    for edit in [
        raw(MAIN, "//p:sldId[2]", RawAction::Remove, None),
        attr(MAIN, "//p:sldId[2]", "id", "999"),
        attr(MAIN_RELS, &rel, "Target", "slides/slide1.xml"),
        raw(MAIN_RELS, &rel, RawAction::Remove, None),
    ] {
        assert!(apply(&two, &[edit]).is_err());
    }
    assert!(apply(
        &two,
        &[attr(MAIN, "/p:presentation", "saveSubsetFonts", "1")]
    )
    .is_ok());

    // a whole slide can be added raw: its list entry leads nowhere until it takes the new id
    let xml = blank().package().read_part(SLIDE).unwrap();
    let mut add = vec![
        PptxEdit::AddPart(AddPart {
            parent_part: MAIN.into(),
            part_path: "ppt/slides/slide9.xml".into(),
            content_type: "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
                .into(),
            rel_type: format!("{REL}/slide"),
            bytes: xml,
        }),
        raw(
            MAIN,
            "//p:sldIdLst",
            RawAction::Append,
            Some(r#"<p:sldId id="900" r:id=""/>"#),
        ),
    ];
    assert!(apply(&two, &add).is_err());
    let mut take = RawSet::new(MAIN, "//p:sldId[@id='900']", RawAction::SetAttr);
    (take.attr_name, take.attr_value_from_op) = (Some("r:id".into()), Some(0));
    add.push(PptxEdit::RawSet(take));
    let three = apply(&two, &add)?;
    assert_eq!(three.slides()[2].part_path, "ppt/slides/slide9.xml");

    let harmless = attr(SLIDE, "/p:sld", "showMasterSp", "0");
    let locked = with(&blank(), MAIN, |xml| {
        xml.replace(
            "</p:presentation>",
            r#"<p:modifyVerifier/></p:presentation>"#,
        )
    });
    let locked = open(locked);
    assert!(matches!(
        locked.apply_edits(std::slice::from_ref(&harmless), &EditOptions::default()),
        Err(PptxError::Protected)
    ));
    let force = EditOptions {
        force_unprotect: true,
        ..Default::default()
    };
    assert!(locked
        .apply_edits(std::slice::from_ref(&harmless), &force)
        .is_ok());

    let signed = open(with(&blank(), "_xmlsignatures/sig1.xml", |_| "<x/>".into()));
    assert!(signed
        .apply_edits(&[harmless], &EditOptions::default())
        .is_err());

    let project = PptxEdit::AddPart(AddPart {
        parent_part: MAIN.into(),
        part_path: "ppt/vbaProject.bin".into(),
        content_type: "application/vnd.ms-office.vbaProject".into(),
        rel_type: "http://schemas.microsoft.com/office/2006/relationships/vbaProject".into(),
        bytes: b"x".to_vec(),
    });
    let drop = raw(
        MAIN_RELS,
        "//rel:Relationship[@Target='vbaProject.bin']",
        RawAction::Remove,
        None,
    );
    let edits = [project, drop];
    assert!(matches!(
        blank().apply_edits(&edits, &EditOptions::default()),
        Err(PptxError::MacroLossRequiresConsent)
    ));
    let strip = EditOptions {
        strip_macros: true,
        ..Default::default()
    };
    assert!(blank().apply_edits(&edits, &strip).is_ok());
    Ok(())
}

#[test]
fn validate_reports_deck_faults() {
    let codes = |bytes: &[u8]| {
        let report = validate(bytes);
        assert_eq!(report.valid, report.errors.is_empty());
        let codes = report.errors.into_iter().map(|e| e.code);
        codes.collect::<Vec<_>>()
    };
    let deck = blank();
    let fixture = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../bitefoundry-opc/tests/fixtures/deck_kr.pptx"
    );
    assert_eq!(codes(&std::fs::read(fixture).unwrap()), [""; 0]);
    assert_eq!(codes(b"PK"), ["invalid_zip"]);
    let link = |id: &str| {
        with(&deck, SLIDE, |xml| {
            xml.replace("</p:spTree>", &format!(r#"<p:x xmlns:q="{REL}"><a:hlinkClick xmlns:a="urn:a" q:id="{id}" action="ppaction://hlinkshowjump?jump=nextslide"/></p:x></p:spTree>"#))
        })
    };
    assert_eq!(codes(&link("")), [""; 0]);
    assert_eq!(codes(&link("rId99")), ["undeclared_rel_ref"]);
    let rel = deck.slides()[0].rel_id.clone();
    let id = deck.slides()[0].slide_id;
    let main = |from: String, to: &str| {
        with(&deck, MAIN, |xml| {
            assert!(xml.contains(&from), "{xml}");
            xml.replace(&from, to)
        })
    };
    let list = deck
        .raw_xml(MAIN, Some("//p:sldId"), None, None)
        .unwrap()
        .xml;
    assert_eq!(
        codes(&main(list.clone(), &list.replace(&rel, "rId99"))),
        ["undeclared_rel_ref", "missing_slide_part"]
    );
    assert_eq!(
        codes(&main(list.clone(), &list.replace(&rel, ""))),
        ["missing_slide_part"]
    );
    assert_eq!(
        codes(&main(
            list.clone(),
            &list.replace(&format!(r#"id="{id}""#), r#"id="7""#)
        )),
        ["invalid_slide_id"]
    );
    assert_eq!(
        codes(&main(list.clone(), &list.repeat(2))),
        ["duplicate_slide_id"]
    );
    // the namespace of legacy drawings is not that of a slide or a presentation
    let slide = |ns: &str| {
        codes(&with(&deck, SLIDE, |_| {
            format!(r#"<p:sld xmlns:p="{ns}"/>"#)
        }))
    };
    const PML: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const LEGACY: &str = "urn:schemas-microsoft-com:office:powerpoint";
    assert_eq!(slide(PML), [""; 0]);
    assert_eq!(
        slide("http://purl.oclc.org/ooxml/presentationml/main"),
        [""; 0]
    );
    assert_eq!(slide(LEGACY), ["missing_slide_part"]);
    assert_eq!(codes(&main(PML.into(), LEGACY)), ["wrong_main_part"]);
}

#[test]
fn validate_wants_a_slide_behind_the_slide_list() {
    let deck = blank();
    let target = deck.slides()[0].part_path.replace("ppt/", "");
    let bytes = with(&deck, MAIN_RELS, |xml| {
        assert!(xml.contains(&target), "{xml}");
        xml.replace(&target, "theme/theme1.xml")
    });
    let codes: Vec<_> = validate(&bytes)
        .errors
        .into_iter()
        .map(|e| e.code)
        .collect();
    assert_eq!(codes, ["missing_slide_part"]);
}

#[test]
fn the_replay_lists_the_added_parts() -> Result<()> {
    let deck = blank();
    let added = |edits: &[PptxEdit]| -> Result<Vec<AddedPart>> {
        Ok(deck
            .apply_edits(edits, &EditOptions::default())?
            .1
            .added_parts)
    };
    let edits = [
        image("ppt/media/a.png", png(40)),
        image("ppt/media/b.png", png(41)),
    ];
    let parts = added(&edits)?;
    let paths: Vec<_> = parts.iter().map(|a| a.part_path.as_str()).collect();
    assert_eq!(paths, ["ppt/media/a.png", "ppt/media/b.png"]);
    assert!(parts.iter().all(|a| a.parent_part == SLIDE));
    let rels = apply(&deck, &edits)?
        .raw_xml(SLIDE_RELS, None, None, None)?
        .xml;
    assert!(
        parts
            .iter()
            .all(|a| rels.contains(&format!(r#"Id="{}""#, a.rel_id))),
        "{rels}"
    );
    let unlink = format!("//rel:Relationship[@Id='{}']", parts[0].rel_id);
    let last = [
        &edits[..],
        &[raw(SLIDE_RELS, &unlink, RawAction::Remove, None)],
    ]
    .concat();
    assert_eq!(added(&last)?, parts[1..]);
    assert_eq!(added(&[])?, []);
    Ok(())
}
