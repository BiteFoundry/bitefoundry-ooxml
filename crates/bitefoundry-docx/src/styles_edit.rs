//! `DocEdit::SetParagraphStyle`: a style-only paragraph edit. It finds the paragraph style the
//! caller names, adds that one built-in style to the styles part when the document lacks it, and
//! rewrites the paragraph's `<w:pStyle>`; the paragraph's runs are not touched.

use crate::edit::{canonical, invalid, scan, splice_ppr_tracked, Batch, StagedXml, REL};
use crate::reader::{parse_styles, xml_err};
use crate::types::DocxError;
use bitefoundry_opc::{parse_relationships, rels_path_for, resolve_rel_target, strip_utf8_bom};
use quick_xml::escape::escape;

const STYLES_CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";
const EMPTY_STYLES: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:styles>"#;

/// The built-in paragraph style `wanted` names (`Normal`, `Heading1`..`Heading6`, `Title`,
/// `Subtitle`, `Quote`; case and spaces do not matter): its id and its `<w:style>`, based on
/// `based_on`. `default` marks it as the default paragraph style.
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
        key => {
            let n: usize = key.strip_prefix("heading")?.parse().ok()?;
            let looks = [
                (32, ""),
                (28, ""),
                (24, ""),
                (22, "<w:i/>"),
                (20, ""),
                (20, "<w:i/>"),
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
    let rels_part = rels_path_for(batch.part);
    let rels = match batch.read_part_pending(&rels_part)? {
        Some(bytes) => parse_relationships(&rels_part, &bytes)?,
        None => Vec::new(),
    };
    let external = |mode: &Option<String>| {
        mode.as_deref()
            .is_some_and(|m| m.eq_ignore_ascii_case("External"))
    };
    let rel = rels
        .iter()
        .find(|r| r.rel_type.ends_with("/styles") && !external(&r.target_mode));
    let part = match rel {
        Some(rel) => resolve_rel_target(batch.part, &rel.target)?,
        None => format!("{}styles.xml", batch.part_dir()),
    };
    if rel.is_none() {
        batch.ensure_rel(&format!("{REL}/styles"), "styles.xml", false)?;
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
    if batch.styles.has_id(&id) {
        return invalid(format!(
            "style id {id:?} belongs to a style that is not a paragraph style"
        ));
    }
    let mut staged = styles_part(batch)?;
    staged.xml = append_style(&staged.xml, &staged.part, &style)?;
    let theme = std::mem::take(&mut batch.styles.theme);
    batch.styles = parse_styles(&staged.part, &staged.xml, theme)?;
    staged.save(batch);
    Ok(id)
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
    let found = scan(xml, batch.part, Some(&path))?;
    let span = found.blocks[found.index(&path)?].span.clone();
    let para = found.para.ok_or(DocxError::TargetNotFound(path))?;
    let id = resolve(batch, style_id)?;
    let style = format!(r#"<w:pStyle w:val="{}"/>"#, escape(id.as_str()));
    let sets = [("pStyle", style), ("outlineLvl", String::new())];
    Ok(splice_ppr_tracked(batch, xml, &para, span, &sets))
}
