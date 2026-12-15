//! Widescreen presentation. Layout and master IDs occupy the high range.
use crate::{
    overlay::{WorkingParts, CONTENT_TYPES},
    slide_ops::TREE,
    xml_util::*,
    Result,
};
use bitefoundry_opc::{create_core_properties_xml, CoreProperties, OpcPackage};
use std::sync::LazyLock;
pub const PPTX_CT: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";
pub const PPTM_CT: &str = "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml";
pub const CORE_CT: &str = "application/vnd.openxmlformats-package.core-properties+xml";
const MAP: &str = r#"<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>"#;
fn placeholder(kind: &str, idx: u32, [x, y, w, h]: [i64; 4], centered: bool) -> String {
    let id = idx + 2;
    let text = if centered {
        let anchor = if idx == 0 { "ctr" } else { "t" };
        let levels = (1..=9).map(|i| format!(
            r#"<a:lvl{i}pPr marL="0" indent="0" algn="ctr"><a:spcBef><a:spcPts val="0"/></a:spcBef><a:buNone/></a:lvl{i}pPr>"#
        )).collect::<String>();
        format!(r#"<a:bodyPr anchor="{anchor}"/><a:lstStyle>{levels}</a:lstStyle>"#)
    } else {
        "<a:bodyPr/><a:lstStyle/>".into()
    };
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{kind} {id}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="{kind}" idx="{idx}"/></p:nvPr></p:nvSpPr>
 <p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
 <p:txBody>{text}<a:p/></p:txBody></p:sp>"#
    )
}

fn text_style(name: &str) -> String {
    let mut xml = format!("<p:{name}>");
    for level in 1..=9 {
        let (size, font) = match name {
            "titleStyle" => (4400, "mj"),
            "bodyStyle" => (
                [2400, 2200, 2000, 1800, 1800, 1600, 1600, 1400, 1400][level - 1],
                "mn",
            ),
            _ => (1800, "mn"),
        };
        let (margin, indent, bullet) = if name == "bodyStyle" {
            (
                level * 342900,
                -285750,
                r#"<a:spcBef><a:spcPts val="600"/></a:spcBef><a:buChar char="•"/>"#,
            )
        } else {
            (0, 0, "<a:buNone/>")
        };
        xml += &format!(
            r#"<a:lvl{level}pPr marL="{margin}" indent="{indent}">{bullet}<a:defRPr sz="{size}">
 <a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+{font}-lt"/><a:ea typeface="+{font}-ea"/><a:cs typeface="+{font}-cs"/>
 </a:defRPr></a:lvl{level}pPr>"#
        );
    }
    xml + &format!("</p:{name}>")
}

fn theme(name: &str, palette: [&str; 12]) -> String {
    let mut colors = String::new();
    for (key, rgb) in [
        "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5",
        "accent6", "hlink", "folHlink",
    ]
    .iter()
    .zip(palette)
    {
        colors += &format!(r#"<a:{key}><a:srgbClr val="{rgb}"/></a:{key}>"#);
    }
    let fonts = r#"<a:ea typeface=""/><a:cs typeface=""/>
 <a:font script="Hang" typeface="Malgun Gothic"/><a:font script="Jpan" typeface="Yu Gothic"/>
 <a:font script="Hans" typeface="Microsoft YaHei"/><a:font script="Hant" typeface="Microsoft JhengHei"/>"#;
    let solid = r#"<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>"#;
    let fills = format!(
        r#"{solid}<a:solidFill><a:schemeClr val="phClr"><a:tint val="60000"/></a:schemeClr></a:solidFill>
 <a:solidFill><a:schemeClr val="phClr"><a:shade val="70000"/></a:schemeClr></a:solidFill>"#
    );
    let lines = [6350, 12700, 19050]
        .map(|width| format!(r#"<a:ln w="{width}">{solid}<a:prstDash val="solid"/></a:ln>"#))
        .concat();
    let mut effects = "<a:effectStyle><a:effectLst/></a:effectStyle>".to_owned();
    for (blur, dist) in [(25400, 12700), (50800, 38100)] {
        effects += &format!(
            r#"<a:effectStyle><a:effectLst><a:outerShdw blurRad="{blur}" dist="{dist}" dir="2700000"><a:srgbClr val="000000"><a:alpha val="25000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>"#
        );
    }
    format!(
        r#"<a:theme xmlns:a="{NS_DML}" name="{name}"><a:themeElements><a:clrScheme name="{name}">{colors}</a:clrScheme>
 <a:fontScheme name="{name}"><a:majorFont><a:latin typeface="Calibri Light"/>{fonts}</a:majorFont><a:minorFont><a:latin typeface="Calibri"/>{fonts}</a:minorFont></a:fontScheme>
 <a:fmtScheme name="{name}"><a:fillStyleLst>{fills}</a:fillStyleLst><a:lnStyleLst>{lines}</a:lnStyleLst>
 <a:effectStyleLst>{effects}</a:effectStyleLst><a:bgFillStyleLst>{fills}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"#
    )
}

/// Named DrawingML documents for `PptxEdit::ApplyTheme`.
pub fn builtin_themes() -> &'static [(&'static str, &'static str)] {
    static THEMES: LazyLock<[(&str, String); 5]> = LazyLock::new(|| {
        [
            (
                "Office Coral",
                [
                    "22242C", "FFFFFF", "293C59", "FFF1EC", "E45A49", "296A92", "FFAB76", "458779",
                    "8956A1", "D69522", "135EA4", "803E79",
                ],
            ),
            (
                "Executive Navy",
                [
                    "12223C", "FFFFFF", "223E63", "EDF2F7", "204779", "C69D51", "317D94", "768499",
                    "477760", "B56351", "1559AB", "634483",
                ],
            ),
            (
                "Slate Dark",
                [
                    "F4F6FA", "171E2C", "C8D4E6", "2D384D", "77C9FF", "FF937A", "78E2BC", "B9A6FF",
                    "FFCC70", "F694CD", "8FD5FF", "DBB3FF",
                ],
            ),
            (
                "Emerald Clean",
                [
                    "112D29", "FFFFFF", "1E4940", "ECF7F2", "008362", "3286AB", "84AE54", "E1A346",
                    "49659B", "B55761", "00726A", "655284",
                ],
            ),
            (
                "Minimal Warm",
                [
                    "372E28", "FFFCF7", "604D40", "F2EAE0", "AF583E", "9E7B45", "72856F", "4E737F",
                    "986B82", "CCA36E", "86522B", "79455B",
                ],
            ),
        ]
        .map(|(name, colors)| (name, theme(name, colors)))
    });
    static PRESETS: LazyLock<[(&str, &str); 5]> =
        LazyLock::new(|| THEMES.each_ref().map(|(name, xml)| (*name, xml.as_str())));
    &*PRESETS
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
    w.ensure_rel(main, REL_TABLE_STYLES, "tableStyles.xml", false)?;
    w.stage(
        "ppt/tableStyles.xml",
        format!(
            r#"<a:tblStyleLst xmlns:a="{NS_DML}" def="{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}"/>"#
        ),
    );
    w.ensure_ct_override(
        "ppt/tableStyles.xml",
        "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml",
    )?;
    let defaults = text_style("defaultTextStyle");
    w.stage(
        main,
        format!(
            r#"<p:presentation {ns}>
 <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="{m}"/></p:sldMasterIdLst>
 <p:notesMasterIdLst><p:notesMasterId r:id="{n}"/></p:notesMasterIdLst>
 <p:sldIdLst><p:sldId id="256" r:id="{s}"/></p:sldIdLst>
 <p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>{defaults}</p:presentation>"#
        ),
    );
    w.ensure_ct_override(main, PPTX_CT)?;
    w.stage(
        theme_part,
        theme(
            "Default",
            [
                "000000", "FFFFFF", "203864", "E7E6E6", "4472C4", "ED7D31", "A5A5A5", "FFC000",
                "5B9BD5", "70AD47", "0563C1", "954F72",
            ],
        ),
    );
    w.ensure_ct_override(
        theme_part,
        "application/vnd.openxmlformats-officedocument.theme+xml",
    )?;
    w.ensure_rel(master, REL_THEME, "../theme/theme1.xml", false)?;
    crate::notes_comments::copy_notes_theme(&mut w, notes, theme_part)?;
    let ct = |kind: &str| {
        format!("application/vnd.openxmlformats-officedocument.presentationml.{kind}+xml")
    };
    let title = placeholder("title", 0, [600000, 300000, 10992000, 1100000], false);
    let content = [600000, 1600000, 10992000, 4800000];
    let body = placeholder("body", 1, content, false);
    let heading = |top, bottom| {
        placeholder(top, 0, [600000, 1900000, 10992000, 1500000], true)
            + &placeholder(bottom, 1, [600000, 3600000, 10992000, 1600000], true)
    };
    let mut ids = String::new();
    for (i, (name, kind, shapes)) in [
        ("Title", "title", heading("ctrTitle", "subTitle")),
        (
            "TitleAndContent",
            "obj",
            title.clone() + &placeholder("obj", 1, content, false),
        ),
        ("SectionHeader", "secHead", heading("title", "body")),
        (
            "TwoContent",
            "twoObj",
            title.clone()
                + &placeholder("obj", 1, [600000, 1600000, 5300000, 4800000], false)
                + &placeholder("obj", 2, [6292000, 1600000, 5300000, 4800000], false),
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
        if kind == "title" {
            w.ensure_rel(slide, REL_SLIDE_LAYOUT, &target, false)?;
        }
        w.stage(&path,format!(r#"<p:sldLayout {ns} type="{kind}" preserve="1"><p:cSld name="{name}"><p:spTree>{TREE}{shapes}</p:spTree></p:cSld></p:sldLayout>"#));
        w.ensure_ct_override(&path, &ct("slideLayout"))?;
    }
    let styles = ["titleStyle", "bodyStyle", "otherStyle"]
        .map(text_style)
        .concat();
    // Layout titles and slide footers inherit these anchors and positions.
    let master_title = title.replace("<a:bodyPr/>", r#"<a:bodyPr anchor="ctr"/>"#);
    let footers = [
        ("dt", 10, 600000, "l"),
        ("ftr", 11, 4038600, "ctr"),
        ("sldNum", 12, 8848800, "r"),
    ]
    .map(|(kind, idx, x, align)| {
        let width = if kind == "ftr" { 4114800 } else { 2743200 };
        placeholder(kind, idx, [x, 6356350, width, 365125], false).replace(
            "<a:bodyPr/><a:lstStyle/>",
            &format!(r#"<a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr algn="{align}"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle>"#),
        )
    })
    .concat();
    w.stage(master,format!(r#"<p:sldMaster {ns}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
 <p:spTree>{TREE}{master_title}{body}{footers}</p:spTree></p:cSld>{MAP}<p:sldLayoutIdLst>{ids}</p:sldLayoutIdLst>
 <p:txStyles>{styles}</p:txStyles></p:sldMaster>"#));
    let img = placeholder("sldImg", 2, [1143000, 685800, 4572000, 2571750], false);
    let text = placeholder("body", 3, [685800, 3429000, 5486400, 4114800], false);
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
