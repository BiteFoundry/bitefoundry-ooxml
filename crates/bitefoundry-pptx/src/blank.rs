//! Minimal widescreen presentation. Layout and master IDs occupy the high range.
use crate::{
    overlay::{WorkingParts, CONTENT_TYPES},
    xml_util::*,
    Result,
};
use bitefoundry_opc::{create_core_properties_xml, CoreProperties, OpcPackage};
pub const PPTX_CT: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";
pub const PPTM_CT: &str = "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml";
pub const CORE_CT: &str = "application/vnd.openxmlformats-package.core-properties+xml";
const TREE: &str =
    r#"<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"#;
const MAP: &str = r#"<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>"#;
fn placeholder(kind: &str, idx: u32, x: i64, y: i64, w: i64, h: i64) -> String {
    let id = idx + 2;
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{kind} {id}"/><p:cNvSpPr/><p:nvPr><p:ph type="{kind}" idx="{idx}"/></p:nvPr></p:nvSpPr>
 <p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
 <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>"#
    )
}
fn theme() -> String {
    let mut colors = String::new();
    for (key, rgb) in [
        "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5",
        "accent6", "hlink", "folHlink",
    ]
    .iter()
    .zip([
        "000000", "FFFFFF", "203864", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5",
        "70AD47", "0563C1", "954F72",
    ]) {
        colors += &format!(r#"<a:{key}><a:srgbClr val="{rgb}"/></a:{key}>"#);
    }
    let fonts = r#"<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hang" typeface="Malgun Gothic"/>"#;
    let solid = r#"<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>"#;
    let fills = solid.repeat(3);
    let lines = format!(r#"<a:ln w="12700">{solid}<a:prstDash val="solid"/></a:ln>"#).repeat(3);
    let effects = "<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3);
    format!(
        r#"<a:theme xmlns:a="{NS_DML}" name="Default"><a:themeElements><a:clrScheme name="Default">{colors}</a:clrScheme>
 <a:fontScheme name="Default"><a:majorFont>{fonts}</a:majorFont><a:minorFont>{fonts}</a:minorFont></a:fontScheme>
 <a:fmtScheme name="Default"><a:fillStyleLst>{fills}</a:fillStyleLst><a:lnStyleLst>{lines}</a:lnStyleLst>
 <a:effectStyleLst>{effects}</a:effectStyleLst><a:bgFillStyleLst>{fills}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"#
    )
}
pub fn blank_presentation_bytes() -> Result<Vec<u8>> {
    let pkg=OpcPackage::create(&[(CONTENT_TYPES,br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#)])?;
    let mut w = WorkingParts::new(&pkg);
    let ns = format!(r#"xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}""#);
    let main = "ppt/presentation.xml";
    let master = "ppt/slideMasters/slideMaster1.xml";
    let notes = "ppt/notesMasters/notesMaster1.xml";
    let slide = "ppt/slides/slide1.xml";
    let theme_part = "ppt/theme/theme1.xml";
    let core = "docProps/core.xml";
    w.ensure_rel("", REL_OFFICE_DOCUMENT, main, false)?;
    w.ensure_rel("", REL_CORE, core, false)?;
    w.stage(
        core,
        create_core_properties_xml(&CoreProperties::default())?,
    );
    w.ensure_ct_override(core, CORE_CT)?;
    let m = w.ensure_rel(
        main,
        REL_SLIDE_MASTER,
        "slideMasters/slideMaster1.xml",
        false,
    )?;
    let n = w.ensure_rel(
        main,
        REL_NOTES_MASTER,
        "notesMasters/notesMaster1.xml",
        false,
    )?;
    let s = w.ensure_rel(main, REL_SLIDE, "slides/slide1.xml", false)?;
    w.stage(
        main,
        format!(
            r#"<p:presentation {ns}>
 <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="{m}"/></p:sldMasterIdLst>
 <p:notesMasterIdLst><p:notesMasterId r:id="{n}"/></p:notesMasterIdLst>
 <p:sldIdLst><p:sldId id="256" r:id="{s}"/></p:sldIdLst>
 <p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>"#
        ),
    );
    w.ensure_ct_override(main, PPTX_CT)?;
    w.stage(theme_part, theme());
    w.ensure_ct_override(
        theme_part,
        "application/vnd.openxmlformats-officedocument.theme+xml",
    )?;
    w.ensure_rel(master, REL_THEME, "../theme/theme1.xml", false)?;
    crate::notes_comments::copy_notes_theme(&mut w, notes, theme_part)?;
    let ct = |kind: &str| {
        format!("application/vnd.openxmlformats-officedocument.presentationml.{kind}+xml")
    };
    let title = placeholder("title", 0, 600000, 300000, 10992000, 1100000);
    let body = placeholder("body", 1, 600000, 1600000, 10992000, 4800000);
    let mut ids = String::new();
    for (i, (name, kind, shapes)) in [
        (
            "Title",
            "title",
            placeholder("ctrTitle", 0, 600000, 1900000, 10992000, 1500000)
                + &placeholder("subTitle", 1, 600000, 3600000, 10992000, 1600000),
        ),
        (
            "TitleAndContent",
            "obj",
            title.clone() + &placeholder("obj", 1, 600000, 1600000, 10992000, 4800000),
        ),
        ("SectionHeader", "secHead", title.clone() + &body),
        (
            "TwoContent",
            "twoObj",
            title.clone()
                + &placeholder("obj", 1, 600000, 1600000, 5300000, 4800000)
                + &placeholder("obj", 2, 6292000, 1600000, 5300000, 4800000),
        ),
        ("Blank", "blank", String::new()),
    ]
    .into_iter()
    .enumerate()
    {
        let path = format!("ppt/slideLayouts/slideLayout{}.xml", i + 1);
        let target = format!("../{}", &path[4..]);
        let id = w.ensure_rel(master, REL_SLIDE_LAYOUT, &target, false)?;
        ids += &format!(
            r#"<p:sldLayoutId id="{}" r:id="{id}"/>"#,
            2147483649u32 + i as u32
        );
        w.ensure_rel(
            &path,
            REL_SLIDE_MASTER,
            "../slideMasters/slideMaster1.xml",
            false,
        )?;
        if kind == "blank" {
            w.ensure_rel(slide, REL_SLIDE_LAYOUT, &target, false)?;
        }
        w.stage(&path,format!(r#"<p:sldLayout {ns} type="{kind}" preserve="1"><p:cSld name="{name}"><p:spTree>{TREE}{shapes}</p:spTree></p:cSld></p:sldLayout>"#));
        w.ensure_ct_override(&path, &ct("slideLayout"))?;
    }
    w.stage(master,format!(r#"<p:sldMaster {ns}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
 <p:spTree>{TREE}{title}{body}</p:spTree></p:cSld>{MAP}<p:sldLayoutIdLst>{ids}</p:sldLayoutIdLst>
 <p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="3600"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="2400"/></a:lvl1pPr></p:bodyStyle><p:otherStyle/></p:txStyles></p:sldMaster>"#));
    let img = placeholder("sldImg", 2, 1143000, 685800, 4572000, 2571750);
    let text = placeholder("body", 3, 685800, 3429000, 5486400, 4114800);
    w.stage(notes,format!(r#"<p:notesMaster {ns}><p:cSld><p:spTree>{TREE}{img}{text}</p:spTree></p:cSld>{MAP}<p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:notesStyle></p:notesMaster>"#));
    w.stage(
        slide,
        format!(r#"<p:sld {ns}><p:cSld><p:spTree>{TREE}</p:spTree></p:cSld></p:sld>"#),
    );
    for (part, kind) in [
        (master, "slideMaster"),
        (notes, "notesMaster"),
        (slide, "slide"),
    ] {
        w.ensure_ct_override(part, &ct(kind))?;
    }
    Ok(pkg.save_patched_to_bytes(&w.into_patch_and_replay(false)?.0)?)
}
