//! Stage 1C O5-TransAnim: extension transitions, main-sequence animations,
//! slide number field caches and custom shows.
use bitefoundry_pptx::{notes_comments::set_notes, slide_ops::*, xml_util::*, *};
use std::collections::BTreeSet;
use AnimationClass::*;
use AnimationTrigger::*;

const MAIN: &str = "ppt/presentation.xml";
const SLIDE: &str = "ppt/slides/slide1.xml";
const LAYOUT: &str = "ppt/slideLayouts/slideLayout1.xml";
const GROUP: &str =
    r#"<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"#;

/// Slide 1 with text shapes 2 to 4 and `tail` after the colour map override.
fn slide(w: &mut WorkingParts<'_>, tail: &str) {
    let shapes: String = (2..5)
        .map(|id| {
            format!(
                r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Shape {id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>"#
            )
        })
        .collect();
    w.stage(
        SLIDE,
        format!(
            r#"<p:sld xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><p:cSld><p:spTree>{GROUP}{shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{tail}</p:sld>"#
        ),
    );
}
fn reopen(deck: &PptxDeck, w: WorkingParts<'_>) -> Result<PptxDeck> {
    let (patch, _) = w.into_patch_and_replay(false)?;
    PptxDeck::from_bytes(deck.save_patched_to_bytes(&patch)?, OpcConfig::default())
}
fn edited(deck: &PptxDeck, edits: &[PptxEdit]) -> Result<PptxDeck> {
    let (patch, _) = deck.apply_edits(edits, &EditOptions::default())?;
    PptxDeck::from_bytes(deck.save_patched_to_bytes(&patch)?, OpcConfig::default())
}
fn part(deck: &PptxDeck, name: &str) -> String {
    deck.package().read_part_xml_utf8(name).unwrap()
}
fn in_order(xml: &str, needles: &[&str]) {
    let mut at = 0;
    for n in needles {
        at += xml[at..]
            .find(n)
            .unwrap_or_else(|| panic!("{n} missing or out of order in {xml}"));
    }
}
fn all(e: &Element) -> Vec<&Element> {
    let mut out = vec![e];
    for c in &e.children {
        out.extend(all(c));
    }
    out
}
/// Every `p:cTn` id in the slide, asserting none repeats.
fn unique_ids(xml: &str) -> BTreeSet<u32> {
    let root = scan(xml, None).unwrap();
    let ids: Vec<u32> = all(&root)
        .into_iter()
        .filter(|n| n.is(NS_PML, "cTn"))
        .map(|n| n.num("id").unwrap())
        .collect();
    let set: BTreeSet<u32> = ids.iter().copied().collect();
    assert_eq!(set.len(), ids.len(), "duplicate cTn id in {xml}");
    set
}
/// The effect `p:par` whose `p:cTn` has this id, as written.
fn effect(xml: &str, id: u32) -> String {
    let root = scan(xml, None).unwrap();
    let par = all(&root)
        .into_iter()
        .find(|n| n.is(NS_PML, "par") && n.p("cTn").and_then(|c| c.num::<u32>("id")) == Some(id))
        .unwrap_or_else(|| panic!("no effect {id} in {xml}"));
    xml[par.range()].to_owned()
}
fn spec(kind: &str) -> TransitionSpec {
    TransitionSpec {
        kind: kind.into(),
        ..Default::default()
    }
}
fn anim(
    target: u32,
    class: AnimationClass,
    trigger: AnimationTrigger,
    order: usize,
) -> AnimationNode {
    AnimationNode {
        target_shape_id: target,
        class,
        trigger,
        order,
        preset_id: 10,
        duration_ms: 500,
        ..Default::default()
    }
}
fn text(s: &str) -> TextBody {
    TextBody {
        paragraphs: vec![TextParagraph {
            runs: vec![TextRun {
                text: s.into(),
                ..Default::default()
            }],
            ..Default::default()
        }],
        ..Default::default()
    }
}

#[test]
fn transitions_use_their_schema_namespace_and_read_back() -> Result<()> {
    let blank = PptxDeck::blank()?;
    let mut w = WorkingParts::new(blank.package());
    slide(
        &mut w,
        r#"<p:timing><p:tnLst/></p:timing><p:extLst><p:ext uri="{X}"/></p:extLst>"#,
    );
    let cases = [
        (
            TransitionSpec {
                speed: Some("med".into()),
                advance_on_click: Some(true),
                ..spec("fade")
            },
            None,
            "<p:fade/>",
            "",
        ),
        (
            TransitionSpec {
                direction: Some("d".into()),
                ..spec("push")
            },
            None,
            r#"<p:push dir="d"/>"#,
            "",
        ),
        (
            TransitionSpec {
                direction: Some("r".into()),
                duration_ms: Some(2000),
                advance_ms: Some(3000),
                advance_on_click: Some(false),
                ..spec("vortex")
            },
            Some("p14"),
            r#"<p14:vortex dir="r"/>"#,
            "fade",
        ),
        (
            TransitionSpec {
                speed: Some("slow".into()),
                duration_ms: Some(1250),
                ..spec("origami")
            },
            Some("p15"),
            r#"<p15:prstTrans prst="origami"/>"#,
            "fade",
        ),
        (
            spec("pageCurlDouble"),
            Some("p15"),
            r#"<p15:prstTrans prst="pageCurlDouble"/>"#,
            "fade",
        ),
        (
            TransitionSpec {
                morph_option: Some("byWord".into()),
                ..spec("morph")
            },
            Some("p159"),
            r#"<p159:morph option="byWord"/>"#,
            "fade",
        ),
        (spec("cube"), Some("p14"), "<p14:prism/>", "fade"),
        (
            spec("orbit"),
            Some("p14"),
            r#"<p14:prism isContent="1" isInverted="1"/>"#,
            "fade",
        ),
        (
            TransitionSpec {
                duration_ms: Some(700),
                ..spec("wipe")
            },
            Some("p14"),
            "<p:wipe/>",
            "wipe",
        ),
    ];
    for (t, requires, element, fallback) in cases {
        set_transition(&mut w, SLIDE, Some(&t))?;
        let xml = w.read_utf8(SLIDE)?;
        in_order(&xml, &["</p:clrMapOvr>", element, "<p:timing", "<p:extLst"]);
        for invalid in ["<p14:origami", "<p14:morph", "<p14:prstTrans", "<p:morph"] {
            assert!(!xml.contains(invalid), "{xml}");
        }
        assert_eq!(xml.matches("<p:timing").count(), 1);
        let raw = scan(&xml, None)?;
        let alt = raw.child(NS_MC, "AlternateContent");
        assert_eq!(alt.is_some(), requires.is_some(), "{xml}");
        if let (Some(alt), Some(prefix)) = (alt, requires) {
            let choice = alt.child(NS_MC, "Choice").unwrap();
            assert_eq!(choice.attr("Requires"), Some(prefix));
            let chosen = choice.p("transition").unwrap();
            let dur = t.duration_ms.map(|n| n.to_string());
            assert_eq!(chosen.attr_ns(NS_P14, "dur"), dur.as_deref());
            let back = alt
                .child(NS_MC, "Fallback")
                .unwrap()
                .p("transition")
                .unwrap();
            let names: Vec<&str> = back.children.iter().map(|c| c.name.as_str()).collect();
            assert_eq!(names, [fallback]);
            assert!(back.attr_ns(NS_P14, "dur").is_none());
            assert_eq!(back.attr("advTm"), chosen.attr("advTm"));
            assert_eq!(back.attr("spd"), chosen.attr("spd"));
        }
        assert_eq!(read_transition(&w, SLIDE)?, Some(t));
    }
    assert!(set_transition(&mut w, SLIDE, Some(&spec("sparkle"))).is_err());
    let bad_morph = TransitionSpec {
        morph_option: Some("byLetter".into()),
        ..spec("morph")
    };
    assert!(set_transition(&mut w, SLIDE, Some(&bad_morph)).is_err());
    set_transition(&mut w, SLIDE, None)?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(!xml.contains("transition") && !xml.contains("AlternateContent"));
    assert!(read_transition(&w, SLIDE)?.is_none());
    let morph = TransitionSpec {
        morph_option: Some("byChar".into()),
        duration_ms: Some(900),
        ..spec("morph")
    };
    set_transition(&mut w, SLIDE, Some(&morph))?;
    let deck = reopen(&blank, w)?;
    assert_eq!(deck.slide_transition(256)?, Some(morph));
    let deck = edited(
        &deck,
        &[PptxEdit::SetTransition {
            slide_id: 256,
            transition: Some(spec("airplane")),
        }],
    )?;
    let xml = part(&deck, SLIDE);
    assert_eq!(xml.matches("<mc:AlternateContent").count(), 1);
    assert!(!xml.contains("morph"));
    assert_eq!(deck.slide_transition(256)?, Some(spec("airplane")));
    Ok(())
}

#[test]
fn transition_sound_is_linked_in_both_branches() -> Result<()> {
    let blank = PptxDeck::blank()?;
    let mut w = WorkingParts::new(blank.package());
    let sound = "ppt/media/chime.wav";
    let t = TransitionSpec {
        sound_part: Some(sound.into()),
        ..spec("origami")
    };
    assert!(set_transition(&mut w, SLIDE, Some(&t)).is_err());
    w.stage(sound, b"RIFF".to_vec());
    w.ensure_ct_default("wav", "audio/wav")?;
    set_transition(&mut w, SLIDE, Some(&t))?;
    let xml = w.read_utf8(SLIDE)?;
    assert_eq!(xml.matches(r#"name="chime.wav""#).count(), 2);
    assert_eq!(read_transition(&w, SLIDE)?, Some(t.clone()));
    let deck = reopen(&blank, w)?;
    assert_eq!(deck.slide_transition(256)?, Some(t));
    Ok(())
}

/// An interactive sequence triggered by a click on shape 4, as PowerPoint writes it.
const TRIGGERED: &str = r#"<p:seq concurrent="1" nextAc="seek"><p:cTn id="20" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cond></p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst><p:par><p:cTn id="21" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="22" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="23" presetID="8" presetClass="emph" presetSubtype="0" fill="hold" grpId="1" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:animRot by="21600000"><p:cBhvr><p:cTn id="24" dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="4"/></p:tgtEl><p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>"#;

#[test]
fn main_sequence_edits_keep_ids_builds_and_other_sequences() -> Result<()> {
    let blank = PptxDeck::blank()?;
    let mut w = WorkingParts::new(blank.package());
    slide(
        &mut w,
        &format!(
            r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>{TRIGGERED}</p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="4" grpId="1"/></p:bldLst></p:timing>"#
        ),
    );
    let path = "M 0 0 L 0.25 0 E";
    let adds = [
        anim(2, Entrance, OnClick, 0),
        AnimationNode {
            preset_id: 26,
            ..anim(3, Emphasis, WithPrev, 1)
        },
        AnimationNode {
            preset_id: 0,
            duration_ms: 2000,
            delay_ms: 250,
            motion_path: Some(path.into()),
            ..anim(3, MotionPath, AfterPrev, 2)
        },
        anim(2, Exit, OnClick, 3),
    ];
    for a in &adds {
        upsert_animation(&mut w, SLIDE, a)?;
    }
    let read = read_animations(&w, SLIDE)?;
    assert_eq!(read.len(), 4);
    for (got, want) in read.iter().zip(&adds) {
        assert!(got.ctn_id > 24);
        let model = AnimationNode {
            ctn_id: 0,
            parent_ctn_id: None,
            ..got.clone()
        };
        assert_eq!(model, *want);
    }
    assert_eq!(read[0].parent_ctn_id, read[1].parent_ctn_id);
    assert_ne!(read[1].parent_ctn_id, read[2].parent_ctn_id);
    let xml = w.read_utf8(SLIDE)?;
    let before = unique_ids(&xml);
    assert!(xml.contains(TRIGGERED));
    in_order(
        &xml,
        &[
            r#"nodeType="mainSeq""#,
            r#"<p:strVal val="visible"/>"#,
            r#"transition="in" filter="fade""#,
            "<p:animScale>",
            &format!(r#"path="{path}""#),
            r#"transition="out" filter="fade""#,
            r#"<p:strVal val="hidden"/>"#,
            r#"<p:prevCondLst>"#,
            r#"nodeType="interactiveSeq""#,
            "<p:bldLst>",
        ],
    );
    for b in [
        r#"<p:bldP spid="2" grpId="0"/>"#,
        r#"<p:bldP spid="3" grpId="0"/>"#,
        r#"<p:bldP spid="4" grpId="1"/>"#,
    ] {
        assert_eq!(xml.matches(b).count(), 1, "{b}");
    }
    // Two clicks; the after-previous step waits for the longest effect before it.
    let root = scan(&xml, None)?;
    let main = all(&root)
        .into_iter()
        .find(|n| n.attr("nodeType") == Some("mainSeq"))
        .unwrap();
    let clicks = &main.p("childTnLst").unwrap().children;
    assert_eq!(clicks.len(), 2);
    let delay = |par: &Element| {
        par.p("cTn")?
            .p("stCondLst")?
            .p("cond")?
            .attr("delay")
            .map(str::to_owned)
    };
    let first = &clicks[0]
        .p("cTn")
        .unwrap()
        .p("childTnLst")
        .unwrap()
        .children;
    let delays: Vec<_> = first.iter().map(delay).collect();
    assert_eq!(delays, [Some("0".into()), Some("500".into())]);
    assert_eq!(delay(&clicks[0]).as_deref(), Some("indefinite"));

    // Reordering moves the exit effect as written and reuses the group ids.
    let ids: Vec<u32> = read.iter().map(|a| a.ctn_id).collect();
    let exit = effect(&xml, ids[3]);
    reorder_animation(&mut w, SLIDE, ids[3], 0)?;
    let xml = w.read_utf8(SLIDE)?;
    let order: Vec<u32> = read_animations(&w, SLIDE)?
        .iter()
        .map(|a| a.ctn_id)
        .collect();
    assert_eq!(order, [ids[3], ids[0], ids[1], ids[2]]);
    assert_eq!(effect(&xml, ids[3]), exit);
    assert_eq!(unique_ids(&xml), before);
    assert!(xml.contains(TRIGGERED));
    assert!(reorder_animation(&mut w, SLIDE, ids[3], 9).is_err());

    // Trigger and delay alone patch the effect and keep its behaviours.
    let mut entrance = read_animations(&w, SLIDE)?[1].clone();
    let old = effect(&xml, ids[0]);
    let behaviours = &old[old.find("<p:childTnLst>").unwrap()..];
    entrance.trigger = WithPrev;
    entrance.delay_ms = 100;
    upsert_animation(&mut w, SLIDE, &entrance)?;
    let xml = w.read_utf8(SLIDE)?;
    let now = read_animations(&w, SLIDE)?;
    assert_eq!(now[1].parent_ctn_id, now[0].parent_ctn_id);
    assert_eq!(
        now[1],
        AnimationNode {
            parent_ctn_id: now[0].parent_ctn_id,
            ..entrance
        }
    );
    let patched = effect(&xml, ids[0]);
    assert!(patched.contains(r#"nodeType="withEffect""#));
    assert!(patched.ends_with(behaviours));
    unique_ids(&xml);

    // A new duration rewrites the effect under the same id.
    let mut pulse = now[2].clone();
    pulse.duration_ms = 1000;
    upsert_animation(&mut w, SLIDE, &pulse)?;
    let now = read_animations(&w, SLIDE)?;
    assert_eq!(now[2].ctn_id, ids[1]);
    assert_eq!(now[2].duration_ms, 1000);
    unique_ids(&w.read_utf8(SLIDE)?);

    // Builds go with the last effect on their shape; the trigger sequence stays.
    delete_animation(&mut w, SLIDE, ids[3])?;
    assert!(w
        .read_utf8(SLIDE)?
        .contains(r#"<p:bldP spid="2" grpId="0"/>"#));
    delete_animation(&mut w, SLIDE, ids[0])?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(!xml.contains(r#"<p:bldP spid="2""#));
    assert!(xml.contains(r#"<p:bldP spid="3" grpId="0"/>"#));
    assert!(delete_animation(&mut w, SLIDE, ids[0]).is_err());
    delete_animation(&mut w, SLIDE, ids[1])?;
    delete_animation(&mut w, SLIDE, ids[2])?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(!xml.contains("mainSeq"));
    assert!(xml.contains(TRIGGERED));
    assert!(xml.contains(r#"<p:bldLst><p:bldP spid="4" grpId="1"/></p:bldLst>"#));
    assert!(read_animations(&w, SLIDE)?.is_empty());
    reopen(&blank, w)?;
    Ok(())
}

/// A fly-in with keyframed behaviours, and a media call the model leaves alone.
const FLY_IN: &str = r##"<p:par><p:cTn id="5" presetID="2" presetClass="entr" presetSubtype="4" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set><p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="7" dur="500" fill="hold"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="1+#ppt_h/2"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim></p:childTnLst></p:cTn></p:par>"##;
const MEDIA: &str = r#"<p:par><p:cTn id="8" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="withEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="9" dur="3000" fill="hold"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>"#;

#[test]
fn effects_the_model_does_not_rebuild_survive_as_written() -> Result<()> {
    let blank = PptxDeck::blank()?;
    let mut w = WorkingParts::new(blank.package());
    slide(
        &mut w,
        &format!(
            r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{FLY_IN}{MEDIA}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="2" grpId="0"/></p:bldLst></p:timing>"#
        ),
    );
    let fly = AnimationNode {
        ctn_id: 5,
        parent_ctn_id: Some(4),
        order: 0,
        target_shape_id: 2,
        class: Entrance,
        preset_id: 2,
        preset_subtype: 4,
        trigger: OnClick,
        duration_ms: 500,
        delay_ms: 0,
        motion_path: None,
    };
    assert_eq!(read_animations(&w, SLIDE)?, std::slice::from_ref(&fly));
    upsert_animation(&mut w, SLIDE, &anim(4, Emphasis, OnClick, 0))?;
    let xml = w.read_utf8(SLIDE)?;
    in_order(&xml, &[r#"spid="4""#, FLY_IN, MEDIA]);
    unique_ids(&xml);
    let added = read_animations(&w, SLIDE)?[0].ctn_id;
    assert!(added > 9);

    reorder_animation(&mut w, SLIDE, 5, 0)?;
    let xml = w.read_utf8(SLIDE)?;
    in_order(&xml, &[FLY_IN, r#"spid="4""#, MEDIA]);
    let order: Vec<u32> = read_animations(&w, SLIDE)?
        .iter()
        .map(|a| a.ctn_id)
        .collect();
    assert_eq!(order, [5, added]);
    unique_ids(&xml);

    let retimed = AnimationNode {
        trigger: AfterPrev,
        delay_ms: 200,
        ..fly
    };
    upsert_animation(&mut w, SLIDE, &retimed)?;
    let xml = w.read_utf8(SLIDE)?;
    let tav = &FLY_IN[FLY_IN.find("<p:anim ").unwrap()..];
    assert!(effect(&xml, 5).ends_with(tav));
    assert!(effect(&xml, 5).contains(r#"nodeType="afterEffect""#));
    assert_eq!(read_animations(&w, SLIDE)?[0].delay_ms, 200);
    assert!(xml.contains(MEDIA));

    delete_animation(&mut w, SLIDE, added)?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(!xml.contains(r#"spid="4""#));
    assert!(xml.contains(r#"<p:bldP spid="2" grpId="0"/>"#));
    // The sequence now opens with an after-previous effect, so it starts by itself.
    assert!(xml.contains(r#"<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>"#));
    delete_animation(&mut w, SLIDE, 5)?;
    let xml = w.read_utf8(SLIDE)?;
    assert!(xml.contains(MEDIA));
    assert!(xml.contains(r#"nodeType="mainSeq""#));
    assert!(!xml.contains("bldLst"));
    assert!(read_animations(&w, SLIDE)?.is_empty());
    reopen(&blank, w)?;
    Ok(())
}

#[test]
fn first_animation_builds_the_time_tree_and_the_last_removes_it() -> Result<()> {
    let blank = PptxDeck::blank()?;
    let mut w = WorkingParts::new(blank.package());
    slide(&mut w, r#"<p:extLst><p:ext uri="{X}"/></p:extLst>"#);
    let deck = reopen(&blank, w)?;
    let original = part(&deck, SLIDE);
    let upsert = |animation| PptxEdit::UpsertAnimation {
        slide_id: 256,
        animation,
    };
    let deck = edited(
        &deck,
        &[
            upsert(anim(2, Entrance, WithPrev, 0)),
            upsert(anim(3, Exit, OnClick, 1)),
        ],
    )?;
    let xml = part(&deck, SLIDE);
    in_order(
        &xml,
        &[
            "</p:clrMapOvr>",
            r#"nodeType="tmRoot""#,
            r#"nodeType="mainSeq""#,
            r#"evt="onBegin""#,
            "<p:bldLst>",
            "</p:timing>",
            "<p:extLst>",
        ],
    );
    unique_ids(&xml);
    let read = deck.slide_animations(256)?;
    let shape: Vec<_> = read
        .iter()
        .map(|a| (a.target_shape_id, a.class, a.trigger, a.order))
        .collect();
    assert_eq!(shape, [(2, Entrance, WithPrev, 0), (3, Exit, OnClick, 1)]);
    let refused = [
        upsert(anim(9, Entrance, OnClick, 0)),
        upsert(anim(2, Entrance, OnClick, 3)),
        upsert(AnimationNode {
            motion_path: Some("M 0 0\u{1} E".into()),
            ..anim(2, MotionPath, OnClick, 0)
        }),
        PptxEdit::DeleteAnimation {
            slide_id: 256,
            ctn_id: 999,
        },
    ];
    for edit in refused {
        assert!(deck.apply_edits(&[edit], &EditOptions::default()).is_err());
    }
    let deck = edited(
        &deck,
        &[PptxEdit::ReorderAnimation {
            slide_id: 256,
            ctn_id: read[1].ctn_id,
            order: 0,
        }],
    )?;
    let order: Vec<u32> = deck
        .slide_animations(256)?
        .iter()
        .map(|a| a.ctn_id)
        .collect();
    assert_eq!(order, [read[1].ctn_id, read[0].ctn_id]);
    let deck = edited(
        &deck,
        &[
            PptxEdit::DeleteAnimation {
                slide_id: 256,
                ctn_id: read[0].ctn_id,
            },
            PptxEdit::DeleteAnimation {
                slide_id: 256,
                ctn_id: read[1].ctn_id,
            },
        ],
    )?;
    assert_eq!(part(&deck, SLIDE), original);
    Ok(())
}

const FIELD: &str = r#"<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>99</a:t></a:fld>"#;

/// The cached slide number on each slide and on its notes.
fn numbers(deck: &PptxDeck) -> Vec<(String, Option<String>)> {
    let field = |name: &str| {
        let xml = part(deck, name);
        let root = scan(&xml, None).unwrap();
        all(&root)
            .into_iter()
            .find(|n| n.is(NS_DML, "fld") && n.attr("type") == Some("slidenum"))
            .and_then(|f| f.a("t"))
            .map(|t| t.text.clone())
            .unwrap_or_default()
    };
    deck.slides()
        .iter()
        .map(|s| (field(&s.part_path), s.notes_part.as_deref().map(field)))
        .collect()
}

#[test]
fn slide_number_fields_follow_the_slide_order() -> Result<()> {
    for first in [None, Some(5)] {
        let blank = PptxDeck::blank()?;
        let mut w = WorkingParts::new(blank.package());
        slide(&mut w, "");
        let xml = w
            .read_utf8(SLIDE)?
            .replacen("<a:r><a:t>x</a:t></a:r>", FIELD, 1);
        w.stage(SLIDE, xml);
        set_notes(&mut w, SLIDE, &text("Page "))?;
        if let Some(n) = first {
            let pres = w.read_utf8(MAIN)?.replacen(
                "<p:presentation ",
                &format!(r#"<p:presentation firstSlideNum="{n}" "#),
                1,
            );
            w.stage(MAIN, pres);
        }
        let deck = reopen(&blank, w)?;
        let notes = deck.slides()[0].notes_part.clone().unwrap();
        let mut w = WorkingParts::new(deck.package());
        let xml = w
            .read_utf8(&notes)?
            .replacen("</a:r>", &format!("</a:r>{FIELD}"), 1);
        w.stage(&notes, xml);
        let deck = reopen(&deck, w)?;
        assert_eq!(numbers(&deck), [("99".into(), Some("99".into()))]);

        let n = |i: usize| (first.unwrap_or(1) as usize + i).to_string();
        let numbered = |i| (n(i), Some(n(i)));
        let plain = || (String::new(), None);
        let deck = edited(
            &deck,
            &[PptxEdit::AddSlide {
                index: 0,
                layout_part: LAYOUT.into(),
            }],
        )?;
        assert_eq!(numbers(&deck), [plain(), numbered(1)]);
        let deck = edited(
            &deck,
            &[PptxEdit::DuplicateSlide {
                slide_id: 256,
                index: 0,
            }],
        )?;
        assert_eq!(numbers(&deck), [numbered(0), plain(), numbered(2)]);
        let copy = deck.slides()[0].slide_id;
        let deck = edited(
            &deck,
            &[PptxEdit::ReorderSlide {
                slide_id: 256,
                index: 1,
            }],
        )?;
        assert_eq!(deck.slides()[1].slide_id, 256);
        assert_eq!(numbers(&deck), [numbered(0), numbered(1), plain()]);
        let deck = edited(&deck, &[PptxEdit::DeleteSlide { slide_id: copy }])?;
        assert_eq!(numbers(&deck), [numbered(0), plain()]);
    }
    Ok(())
}

#[test]
fn custom_shows_are_created_renamed_trimmed_and_deleted() -> Result<()> {
    let deck = PptxDeck::blank()?;
    let add = |index| PptxEdit::AddSlide {
        index,
        layout_part: LAYOUT.into(),
    };
    let deck = edited(&deck, &[add(1), add(2)])?;
    let ids: Vec<u32> = deck.slides().iter().map(|s| s.slide_id).collect();
    let show = CustomShowSpec {
        id: 0,
        name: "Short & sweet".into(),
        slide_ids: vec![ids[2], ids[0]],
    };
    let deck = edited(&deck, &[PptxEdit::UpsertCustomShow(show.clone())])?;
    assert_eq!(deck.custom_shows_full()?, std::slice::from_ref(&show));
    let xml = part(&deck, MAIN);
    assert!(xml.contains(r#"name="Short &amp; sweet""#));
    in_order(
        &xml,
        &[
            "<p:sldIdLst",
            "<p:sldSz",
            "<p:custShowLst",
            "</p:custShowLst>",
            "<p:defaultTextStyle",
        ],
    );

    let renamed = CustomShowSpec {
        name: "Renamed".into(),
        slide_ids: vec![ids[1]],
        ..show
    };
    let second = CustomShowSpec {
        id: 1,
        name: "Second".into(),
        slide_ids: ids.clone(),
    };
    let deck = edited(
        &deck,
        &[
            PptxEdit::UpsertCustomShow(renamed.clone()),
            PptxEdit::UpsertCustomShow(second.clone()),
        ],
    )?;
    assert_eq!(deck.custom_shows_full()?, [renamed.clone(), second.clone()]);
    let xml = part(&deck, MAIN);
    assert_eq!(xml.matches("<p:custShowLst").count(), 1);
    assert!(!xml.contains("Short"));

    // Deleting a slide drops it from every show.
    let deck = edited(&deck, &[PptxEdit::DeleteSlide { slide_id: ids[1] }])?;
    let trimmed = [
        CustomShowSpec {
            slide_ids: vec![],
            ..renamed
        },
        CustomShowSpec {
            slide_ids: vec![ids[0], ids[2]],
            ..second
        },
    ];
    assert_eq!(deck.custom_shows_full()?, trimmed);
    assert_eq!(part(&deck, MAIN).matches("<p:sld r:id").count(), 2);

    let missing = CustomShowSpec {
        id: 7,
        name: "Missing".into(),
        slide_ids: vec![9999],
    };
    let opts = EditOptions::default();
    assert!(deck
        .apply_edits(&[PptxEdit::UpsertCustomShow(missing)], &opts)
        .is_err());
    assert!(deck
        .apply_edits(&[PptxEdit::DeleteCustomShow { id: 7 }], &opts)
        .is_err());
    let deck = edited(&deck, &[PptxEdit::DeleteCustomShow { id: 0 }])?;
    assert_eq!(deck.custom_shows_full()?, trimmed[1..]);
    let deck = edited(&deck, &[PptxEdit::DeleteCustomShow { id: 1 }])?;
    assert!(deck.custom_shows().is_empty());
    assert!(!part(&deck, MAIN).contains("custShow"));
    Ok(())
}
