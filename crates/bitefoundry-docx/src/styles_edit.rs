//! `DocEdit::SetParagraphStyle`: a style-only paragraph edit. It finds the paragraph style the
//! caller names, adds that one built-in style to the styles part when the document lacks it, and
//! rewrites the paragraph's `<w:pStyle>`; the paragraph's runs are not touched.
//!
//! `DocEdit::UpsertStyle` and `DocEdit::SetDocDefaults` write the styles part itself: one
//! `<w:style>` or `<w:docDefaults>`, child by child, the rest of the part as it is.

use crate::edit::{
    build_ppr_sets, canonical, gen_rpr, invalid, restyle_rpr, scan, splice, splice_ppr_tracked,
    splice_props_container, Batch, StagedXml, PPR_ORDER, REL, RPR_ORDER,
};
use crate::page_setup::{children, on, with_attrs, Kid};
use crate::reader::{parse_styles, xml_err, RunProps};
use crate::types::{DocEdit, DocxError, StyleRunPatch};
use bitefoundry_opc::{resolve_rel_target, strip_utf8_bom};
use quick_xml::escape::{escape, unescape};
use std::sync::Arc;

const STYLES_CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
const EMPTY_STYLES: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>"#;

/// Canonical `CT_Style` child order.
pub(crate) const STYLE_ORDER: &[&str] = &[
    "name",
    "aliases",
    "basedOn",
    "next",
    "link",
    "autoRedefine",
    "hidden",
    "uiPriority",
    "semiHidden",
    "unhideWhenUsed",
    "qFormat",
    "locked",
    "personal",
    "personalCompose",
    "personalReply",
    "rsid",
    "pPr",
    "rPr",
];

/// The built-in style `wanted` names (`Normal`, `Heading1`..`Heading9`, `Title`, `Subtitle`,
/// `Quote`, `IntenseQuote`, `NoSpacing`, `ListParagraph`, and the table style `TableGrid`; case
/// and spaces do not matter): its id and its `<w:style>`, based on `based_on`. `default` marks
/// it as the default paragraph style.
fn built_in(wanted: &str, based_on: Option<&str>, default: bool) -> Option<(String, String)> {
    let link = |name: &str| {
        let link = based_on.map(|b| format!(r#"<w:{name} w:val="{}"/>"#, escape(b)));
        link.unwrap_or_default()
    };
    let head = format!("{}{}<w:qFormat/>", link("basedOn"), link("next"));
    let size = |half: u16| format!(r#"<w:sz w:val="{half}"/><w:szCs w:val="{half}"/>"#);
    let (id, name, rest) = match wanted.to_ascii_lowercase().replace(' ', "").as_str() {
        "normal" => {
            let default = if default { r#" w:default="1""# } else { "" };
            let style = format!(
                r#"<w:style w:type="paragraph"{default} w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>"#
            );
            return Some(("Normal".to_string(), style));
        }
        "title" => ("Title".to_string(), "Title".to_string(), {
            format!("{head}<w:rPr>{}</w:rPr>", size(56))
        }),
        "subtitle" => ("Subtitle".to_string(), "Subtitle".to_string(), {
            format!(
                r#"{head}<w:rPr><w:color w:val="5A5A5A"/>{}</w:rPr>"#,
                size(28)
            )
        }),
        "quote" => ("Quote".to_string(), "Quote".to_string(), {
            format!(
                r#"{head}<w:pPr><w:spacing w:before="200" w:after="160"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/></w:pPr><w:rPr><w:i/><w:color w:val="404040"/></w:rPr>"#
            )
        }),
        "intensequote" => (
            "IntenseQuote".to_string(),
            "Intense Quote".to_string(),
            format!(
                r#"{head}<w:pPr><w:pBdr><w:top w:val="single" w:sz="4" w:space="10" w:color="4472C4"/><w:bottom w:val="single" w:sz="4" w:space="10" w:color="4472C4"/></w:pBdr><w:spacing w:before="360" w:after="360"/><w:ind w:left="864" w:right="864"/><w:jc w:val="center"/></w:pPr><w:rPr><w:i/><w:color w:val="4472C4"/></w:rPr>"#
            ),
        ),
        "nospacing" => (
            "NoSpacing".to_string(),
            "No Spacing".to_string(),
            format!(
                r#"{}<w:qFormat/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>"#,
                link("basedOn")
            ),
        ),
        "listparagraph" => (
            "ListParagraph".to_string(),
            "List Paragraph".to_string(),
            format!(
                r#"{}<w:qFormat/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr>"#,
                link("basedOn")
            ),
        ),
        "tablegrid" => {
            let side = |name: &str| {
                format!(r#"<w:{name} w:val="single" w:sz="4" w:space="0" w:color="auto"/>"#)
            };
            let sides = ["top", "left", "bottom", "right", "insideH", "insideV"];
            let borders: String = sides.into_iter().map(side).collect();
            let style = format!(
                r#"<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>{borders}</w:tblBorders></w:tblPr></w:style>"#
            );
            return Some(("TableGrid".to_string(), style));
        }
        key => {
            let n: usize = key.strip_prefix("heading")?.parse().ok()?;
            let looks = [
                (32, ""),
                (28, ""),
                (24, ""),
                (22, "<w:i/>"),
                (20, ""),
                (20, "<w:i/>"),
                (20, ""),
                (20, "<w:i/>"),
                (20, ""),
            ];
            let (half, italic) = *looks.get(n.checked_sub(1)?)?;
            let rest = format!(
                r#"{head}<w:pPr><w:keepNext/><w:outlineLvl w:val="{}"/></w:pPr><w:rPr><w:b/>{italic}{}</w:rPr>"#,
                n - 1,
                size(half)
            );
            (format!("Heading{n}"), format!("heading {n}"), rest)
        }
    };
    let style = format!(
        r#"<w:style w:type="paragraph" w:styleId="{id}"><w:name w:val="{name}"/>{rest}</w:style>"#
    );
    Some((id, style))
}

/// The styles part as the batch would write it, through the main part's `/styles` relationship;
/// an empty one, wired up with its relationship and content type, when the document has none.
fn styles_part(batch: &mut Batch<'_>) -> Result<StagedXml, DocxError> {
    let rels = batch.main_rels()?;
    let rel = rels.iter().find(|r| r.rel_type.ends_with("/styles"));
    let part = match rel {
        Some(rel) => resolve_rel_target(batch.main, &rel.target)?,
        None => format!("{}styles.xml", batch.main_dir()),
    };
    if rel.is_none() {
        batch.ensure_main_rel(&format!("{REL}/styles"), "styles.xml", false)?;
    }
    let Some(raw) = batch.read_part_pending(&part)? else {
        batch.ensure_override(&format!("/{part}"), STYLES_CT)?;
        let (bom, xml) = (Vec::new(), EMPTY_STYLES.to_string());
        return Ok(StagedXml { part, bom, xml });
    };
    let (body, bom) = strip_utf8_bom(&raw);
    let xml = String::from_utf8(body.to_vec()).map_err(|e| xml_err(&part, e))?;
    let bom = raw[..bom].to_vec();
    Ok(StagedXml { part, bom, xml })
}

/// `xml` (a styles part) with `style` as the last child of its root element. `style` is written
/// with the `w:` prefix and takes the prefix the root element uses.
fn append_style(xml: &str, part: &str, style: &str) -> Result<String, DocxError> {
    let body = xml.trim_end();
    // the root's end tag, or its whole start tag when the root is an empty element
    let at = match body.strip_suffix("/>") {
        Some(_) => body.rfind('<'),
        None => body.rfind("</"),
    };
    let at = at.ok_or_else(|| xml_err(part, "the styles part has no root element"))?;
    let name = body[at..].trim_start_matches(['<', '/']);
    let mut name = name.split(|c: char| c.is_whitespace() || matches!(c, '>' | '/'));
    let name = name.next().unwrap_or_default();
    let Some((prefix, _)) = name.split_once(':') else {
        return Err(xml_err(
            part,
            "the styles root element has no namespace prefix",
        ));
    };
    let style = match prefix {
        "w" => style.to_string(),
        _ => style
            .replace("<w:", &format!("<{prefix}:"))
            .replace("</w:", &format!("</{prefix}:"))
            .replace(" w:", &format!(" {prefix}:")),
    };
    Ok(match body.strip_suffix("/>") {
        Some(open) => format!("{open}>{style}</{name}>{}", &xml[body.len()..]),
        None => format!("{}{style}{}", &xml[..at], &xml[at..]),
    })
}

/// The `w:styleId` to write for `wanted`: a paragraph style the document has, or a built-in
/// one that is added to the styles part first. The batch then reads its styles again, so the
/// edits after this one see the new style.
fn resolve(batch: &mut Batch<'_>, wanted: &str) -> Result<String, DocxError> {
    if let Some(id) = batch.styles.para_style_id(wanted) {
        return Ok(id.to_string());
    }
    let base = batch.styles.default_para().map(str::to_string);
    let Some((id, style)) = built_in(wanted, base.as_deref(), base.is_none()) else {
        return invalid(format!(
            "paragraph style {wanted:?} is not in this document and is not a built-in style"
        ));
    };
    if batch.styles.has_id(&id) || style.contains(r#"w:type="table""#) {
        return invalid(format!(
            "style id {id:?} belongs to a style that is not a paragraph style"
        ));
    }
    let mut staged = styles_part(batch)?;
    staged.xml = append_style(&staged.xml, &staged.part, &style)?;
    commit(batch, staged)?;
    Ok(id)
}

/// Ensures a built-in table style (currently `TableGrid`) exists in `styles.xml` when requested
/// by [`DocEdit::SetTableProps`]; any other style ID passes through untouched.
pub(crate) fn ensure_built_in_table_style(
    batch: &mut Batch<'_>,
    wanted: &str,
) -> Result<String, DocxError> {
    if let Some((id, style)) = built_in(wanted, None, false) {
        if style.contains(r#"w:type="table""#) {
            if !batch.styles.has_id(&id) {
                let mut staged = styles_part(batch)?;
                staged.xml = append_style(&staged.xml, &staged.part, &style)?;
                commit(batch, staged)?;
            }
            return Ok(id);
        }
    }
    Ok(wanted.to_string())
}

/// Stages the styles part and has the batch read its styles from it again, so the edits after
/// this one see what it wrote.
fn commit(batch: &mut Batch<'_>, staged: StagedXml) -> Result<(), DocxError> {
    let theme = batch.styles.theme.clone();
    batch.styles = Arc::new(parse_styles(&staged.part, &staged.xml, theme)?);
    staged.save(batch);
    Ok(())
}

/// The styles part for an edit that writes `w:`-prefixed children into what the part has.
fn editable_styles(batch: &mut Batch<'_>) -> Result<StagedXml, DocxError> {
    let staged = styles_part(batch)?;
    if !staged.xml.contains("<w:styles") {
        let why = "the styles part does not use the w: prefix";
        return Err(DocxError::Unsupported(why.to_string()));
    }
    Ok(staged)
}

fn val(name: &str, value: &str) -> String {
    format!(r#"<w:{name} w:val="{}"/>"#, escape(value))
}

/// `element`, the source of the `<w:style>` that `kid` is, with its `w:default` on or gone.
fn with_default(element: &str, kid: &Kid, default: bool) -> String {
    let mark = default.then(|| "1".to_string());
    let tag = with_attrs("style", Some(kid), vec![("default", mark)]);
    let open = element.find('>').map_or(element.len(), |i| i + 1);
    match element[..open].ends_with("/>") {
        true => tag,
        false => format!("{}>{}", tag.trim_end_matches("/>"), &element[open..]),
    }
}

pub(crate) fn upsert_style(batch: &mut Batch<'_>, edit: &DocEdit) -> Result<(), DocxError> {
    let DocEdit::UpsertStyle {
        style_id,
        name,
        is_character,
        based_on,
        next,
        is_default,
        quick_format,
        para_props,
        run_props,
    } = edit
    else {
        return Ok(());
    };
    let mut staged = editable_styles(batch)?;
    let kind = if *is_character {
        "character"
    } else {
        "paragraph"
    };
    let kids = children(&staged.xml, &staged.part)?;
    let styles = || kids.iter().filter(|k| k.name == "style");
    let id = escape(style_id.as_str());
    let old = styles().find(|k| k.attr("styleId") == Some(id.as_ref()));
    if old.is_some_and(|k| k.attr("type").unwrap_or("paragraph") != kind) {
        return invalid(format!("style {style_id:?} is not a {kind} style"));
    }
    let old_xml = old.map(|k| &staged.xml[k.range.clone()]);
    let inner = match old_xml {
        Some(xml) => children(xml, &staged.part)?,
        None => Vec::new(),
    };
    let child = |name: &str| {
        let kid = inner.iter().find(|k| k.name == name)?;
        Some(&old_xml?[kid.range.clone()])
    };

    let mut sets: Vec<(&str, String)> = Vec::new();
    match (name, old) {
        (Some(name), _) => sets.push(("name", val("name", name))),
        (None, None) => sets.push(("name", val("name", style_id))),
        (None, Some(_)) => {}
    }
    sets.extend(based_on.as_deref().map(|b| ("basedOn", val("basedOn", b))));
    sets.extend(next.as_deref().map(|n| ("next", val("next", n))));
    let quick = |q: bool| if q { "<w:qFormat/>" } else { "" };
    sets.extend(quick_format.map(|q| ("qFormat", quick(q).to_string())));
    if let Some(p) = para_props {
        let flow = [p.keep_next, p.keep_lines, None];
        let (align, spacing, indent) = (p.align.as_ref(), p.spacing.as_ref(), p.indent.as_ref());
        let mut ppr = build_ppr_sets(align, spacing, indent, p.page_break_before, flow);
        let level = p
            .heading_level
            .map(|n| val("outlineLvl", &(n - 1).to_string()));
        ppr.extend(level.map(|l| ("outlineLvl", l)));
        let ppr = splice_props_container(child("pPr"), "w:pPr", PPR_ORDER, &ppr);
        sets.push(("pPr", ppr.replace("<w:pPr></w:pPr>", "")));
    }
    if let Some(run) = run_props {
        let plain = RunProps::default();
        let rpr = match child("rPr") {
            Some(live) => {
                let now = batch.styles.own_rpr(style_id, *is_character);
                restyle_rpr(live, run, &now, &plain, false)
            }
            None => gen_rpr(run, &plain),
        };
        sets.push(("rPr", rpr));
    }

    let mut edits = Vec::new();
    if let (Some(kid), Some(xml)) = (old, old_xml) {
        let style = splice_props_container(Some(xml), "w:style", STYLE_ORDER, &sets);
        let style = match is_default {
            Some(default) => with_default(&style, kid, *default),
            None => style,
        };
        edits.push((kid.range.clone(), style));
    }
    if *is_default == Some(true) {
        // one default style of each type: the style that was it no longer is
        let rival = |k: &&Kid| {
            let other = k.attr("styleId") != Some(id.as_ref());
            other && k.attr("type") == Some(kind) && k.attr("default").is_some_and(|d| on(Some(d)))
        };
        for kid in styles().filter(rival) {
            let style = with_default(&staged.xml[kid.range.clone()], kid, false);
            edits.push((kid.range.clone(), style));
        }
    }
    let created = old.is_none().then(|| {
        let default = match is_default {
            Some(true) => r#" w:default="1""#,
            _ => "",
        };
        let open = format!(r#"<w:style w:type="{kind}"{default} w:styleId="{id}">"#);
        let style = splice_props_container(None, "w:style", STYLE_ORDER, &sets);
        style.replacen("<w:style>", &open, 1)
    });
    staged.xml = splice(&staged.xml, edits);
    if let Some(style) = created {
        staged.xml = append_style(&staged.xml, &staged.part, &style)?;
    }
    commit(batch, staged)
}

fn style_run<'a>(
    xml: &'a str,
    part: &str,
    id: &str,
    character: bool,
) -> Result<(Kid, Option<&'a str>), DocxError> {
    let kind = if character { "character" } else { "paragraph" };
    let style = children(xml, part)?.into_iter().find(|k| {
        k.name == "style"
            && k.attr("type").unwrap_or("paragraph") == kind
            && k.attr("styleId").and_then(|s| unescape(s).ok()).as_deref() == Some(id)
    });
    let Some(style) = style else {
        return invalid(format!("{kind} style {id:?} not found"));
    };
    let raw = &xml[style.range.clone()];
    let rpr = children(raw, part)?.into_iter().find(|k| k.name == "rPr");
    Ok((style, rpr.map(|k| &raw[k.range])))
}

pub(crate) fn own_run_props(
    xml: &str,
    part: &str,
    id: &str,
    character: bool,
) -> Result<StyleRunPatch, DocxError> {
    let (_, rpr) = style_run(xml, part, id, character)?;
    let kids = children(rpr.unwrap_or_default(), part)?;
    let child = |name: &str| kids.iter().find(|k| k.name == name);
    let flag = |name| child(name).map(|k| on(k.attr("val")) && k.attr("val") != Some("none"));
    let value = |name| child(name)?.attr("val");
    let font = |attr| Some(unescape(child("rFonts")?.attr(attr)?).ok()?.into_owned());
    Ok(StyleRunPatch {
        bold: flag("b"),
        italic: flag("i"),
        underline: flag("u"),
        strikethrough: flag("strike"),
        font: font("ascii").or_else(|| font("hAnsi")),
        east_asia_font: font("eastAsia"),
        font_size_half_pt: value("sz").and_then(|v| v.parse().ok()),
        color: value("color").map(str::to_owned),
        highlight: value("highlight").map(str::to_owned),
    })
}

pub(crate) fn patch_style_run(
    batch: &mut Batch<'_>,
    id: &str,
    character: bool,
    props: &StyleRunPatch,
) -> Result<(), DocxError> {
    let mut staged = editable_styles(batch)?;
    let (style, rpr) = style_run(&staged.xml, &staged.part, id, character)?;
    let raw = &staged.xml[style.range.clone()];
    let rpr = patch_rpr(rpr, &staged.part, props)?;
    let updated = splice_props_container(Some(raw), "w:style", STYLE_ORDER, &[("rPr", rpr)]);
    staged.xml.replace_range(style.range, &updated);
    commit(batch, staged)
}

/// `raw`, a `<w:rPr>` without its `<w:rPrChange>`, with what `p` sets.
pub(crate) fn patch_rpr(
    raw: Option<&str>,
    part: &str,
    p: &StyleRunPatch,
) -> Result<String, DocxError> {
    let kids = children(raw.unwrap_or_default(), part)?;
    let old = |name: &str| kids.iter().find(|k| k.name == name);
    let mut sets = Vec::new();
    let mut fonts = Vec::new();
    for (key, theme, face) in [
        ("ascii", "asciiTheme", &p.font),
        ("hAnsi", "hAnsiTheme", &p.font),
        ("eastAsia", "eastAsiaTheme", &p.east_asia_font),
    ] {
        if let Some(face) = face {
            let value = escape(face.as_str()).into_owned();
            fonts.extend([(key, Some(value)), (theme, None)]);
        }
    }
    if !fonts.is_empty() {
        sets.push(("rFonts", with_attrs("rFonts", old("rFonts"), fonts)));
    }
    let mut set = |name, value: &str| {
        let mut attrs = vec![("val", Some(escape(value).into_owned()))];
        if name == "color" {
            attrs.extend(["themeColor", "themeTint", "themeShade"].map(|key| (key, None)));
        }
        sets.push((name, with_attrs(name, old(name), attrs)));
    };
    if let Some(c) = p.color.as_deref().and_then(crate::reader::hex_color) {
        set("color", &c);
    }
    if let Some(size) = p.font_size_half_pt.map(|n| n.to_string()) {
        set("sz", &size);
        set("szCs", &size);
    }
    if let Some(mark) = &p.highlight {
        set("highlight", mark);
    }
    if let Some(on) = p.underline {
        set("u", if on { "single" } else { "none" });
    }
    for (name, flag) in [("b", p.bold), ("i", p.italic), ("strike", p.strikethrough)] {
        if let Some(on) = flag {
            let attrs = vec![("val", (!on).then(|| "0".to_string()))];
            let xml = with_attrs(name, old(name), attrs);
            sets.push(if xml.is_empty() {
                crate::edit::on_off(name, on)
            } else {
                (name, xml)
            });
        }
    }
    Ok(splice_props_container(raw, "w:rPr", RPR_ORDER, &sets))
}

pub(crate) fn set_doc_defaults(batch: &mut Batch<'_>, edit: &DocEdit) -> Result<(), DocxError> {
    let DocEdit::SetDocDefaults {
        font,
        east_asia_font,
        font_size_half_pt,
        color,
        spacing,
        align,
    } = edit
    else {
        return Ok(());
    };
    let mut staged = editable_styles(batch)?;
    let part = staged.part.clone();
    let kids = children(&staged.xml, &part)?;
    let old = kids.iter().find(|k| k.name == "docDefaults");
    // `<w:rPr>` of `<w:rPrDefault>` and `<w:pPr>` of `<w:pPrDefault>`, as written
    let props = |wrap: &str, name: &str| -> Result<Option<String>, DocxError> {
        let Some(xml) = old.map(|k| &staged.xml[k.range.clone()]) else {
            return Ok(None);
        };
        let Some(wrap) = children(xml, &part)?.into_iter().find(|k| k.name == wrap) else {
            return Ok(None);
        };
        let xml = &xml[wrap.range];
        let found = children(xml, &part)?.into_iter().find(|k| k.name == name);
        Ok(found.map(|k| xml[k.range].to_string()))
    };
    let (rpr, ppr) = (props("rPrDefault", "rPr")?, props("pPrDefault", "pPr")?);

    let mut sets: Vec<(&str, String)> = Vec::new();
    let mut fonts: Vec<(&str, Option<String>)> = Vec::new();
    if let Some(font) = font {
        let font = Some(escape(font.as_str()).to_string());
        fonts.extend([("ascii", font.clone()), ("hAnsi", font)]);
        fonts.extend([("asciiTheme", None), ("hAnsiTheme", None)]);
    }
    if let Some(font) = east_asia_font {
        let font = Some(escape(font.as_str()).to_string());
        fonts.extend([("eastAsia", font), ("eastAsiaTheme", None)]);
    }
    if !fonts.is_empty() {
        let written = match &rpr {
            Some(rpr) => children(rpr, &part)?,
            None => Vec::new(),
        };
        let old = written.iter().find(|k| k.name == "rFonts");
        sets.push(("rFonts", with_attrs("rFonts", old, fonts)));
    }
    let color = color.as_deref().and_then(crate::reader::hex_color);
    sets.extend(color.map(|c| ("color", val("color", &c))));
    if let Some(size) = font_size_half_pt.map(|s| s.to_string()) {
        sets.extend([("sz", val("sz", &size)), ("szCs", val("szCs", &size))]);
    }
    let rpr = splice_props_container(rpr.as_deref(), "w:rPr", RPR_ORDER, &sets);
    let sets = build_ppr_sets(align.as_ref(), spacing.as_ref(), None, None, [None; 3]);
    let ppr = splice_props_container(ppr.as_deref(), "w:pPr", PPR_ORDER, &sets);
    let wrap = |name: &str, props: String| match props.is_empty() {
        true => props,
        false => format!("<w:{name}>{props}</w:{name}>"),
    };
    let defaults = format!(
        "<w:docDefaults>{}{}</w:docDefaults>",
        wrap("rPrDefault", rpr),
        wrap("pPrDefault", ppr)
    );
    // the schema has it before everything else of the part
    staged.xml = match (old, kids.first()) {
        (Some(old), _) => splice(&staged.xml, vec![(old.range.clone(), defaults)]),
        (None, Some(first)) => {
            let at = first.range.start;
            splice(&staged.xml, vec![(at..at, defaults)])
        }
        (None, None) => append_style(&staged.xml, &part, &defaults)?,
    };
    commit(batch, staged)
}

/// Gives the paragraph at `path` the paragraph style `style_id`. Only its `<w:pStyle>` changes,
/// and a direct `<w:outlineLvl>` goes: the style alone then says whether it is a heading, so a
/// paragraph that was written as a heading leaves the outline when it becomes `Quote`.
pub(crate) fn set_paragraph_style(
    batch: &mut Batch<'_>,
    xml: &str,
    path: &str,
    style_id: &str,
) -> Result<String, DocxError> {
    let path = canonical(path)?;
    let found = scan(xml, &batch.part, batch.root, Some(&path))?;
    let span = found.blocks[found.index(&path)?].span.clone();
    crate::sdt::guard_block_edit(xml, &batch.part, batch.root, &path, &span)?;
    let para = found.para.ok_or(DocxError::TargetNotFound(path))?;
    let id = resolve(batch, style_id)?;
    let style = format!(r#"<w:pStyle w:val="{}"/>"#, escape(id.as_str()));
    let sets = [("pStyle", style), ("outlineLvl", String::new())];
    splice_ppr_tracked(batch, xml, &para, span, &sets)
}

#[cfg(test)]
mod tests {
    use super::built_in;

    #[test]
    fn table_grid_is_a_built_in_table_style_with_all_six_borders() {
        let (id, style) = built_in("Table Grid", Some("Normal"), false).unwrap();
        assert_eq!(id, "TableGrid");
        assert!(style.starts_with(r#"<w:style w:type="table" w:styleId="TableGrid">"#));
        for side in ["top", "left", "bottom", "right", "insideH", "insideV"] {
            assert!(
                style.contains(&format!(r#"<w:{side} w:val="single""#)),
                "{style}"
            );
        }
    }
}
