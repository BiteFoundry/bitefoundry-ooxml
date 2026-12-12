//! Writer of the package's core properties part (`docProps/core.xml`): the properties
//! [`CoreProperties`] models are set or removed where they stand, everything else in the part is
//! kept, and a package without the part gets it with its relationship and content type.

use crate::comments::name_end;
use crate::edit::{check_chars, invalid, splice, Batch, StagedXml};
use crate::page_setup::children;
use crate::reader::{next, xml_err, xml_reader};
use crate::types::{CoreProperties, DocxError};
use bitefoundry_opc::{
    add_relationship, parse_relationships, resolve_rel_target, strip_utf8_bom, xml_escape_text,
};
use quick_xml::events::Event;

const PART: &str = "docProps/core.xml";
const ROOT_RELS: &str = "_rels/.rels";
const REL: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
const CONTENT_TYPE: &str = "application/vnd.openxmlformats-package.core-properties+xml";
/// The prefixes the written elements use, bound as the empty part binds them.
const NAMESPACES: [(&str, &str); 4] = [
    (
        "cp",
        "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    ),
    ("dc", "http://purl.org/dc/elements/1.1/"),
    ("dcterms", "http://purl.org/dc/terms/"),
    ("xsi", "http://www.w3.org/2001/XMLSchema-instance"),
];
const EMPTY: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"></cp:coreProperties>"#;

/// Each property with the element that holds it, in the order Word writes them.
fn fields(props: &CoreProperties) -> [(&'static str, &Option<String>); 11] {
    [
        ("dc:title", &props.title),
        ("dc:subject", &props.subject),
        ("dc:creator", &props.creator),
        ("cp:keywords", &props.keywords),
        ("dc:description", &props.description),
        ("cp:lastModifiedBy", &props.last_modified_by),
        ("cp:revision", &props.revision),
        ("dcterms:created", &props.created),
        ("dcterms:modified", &props.modified),
        ("cp:category", &props.category),
        ("cp:contentStatus", &props.content_status),
    ]
}

/// Refuses characters XML cannot hold and a date that is not W3CDTF, which Word rejects the
/// whole file for.
pub(crate) fn validate(props: &CoreProperties) -> Result<(), DocxError> {
    for (name, value) in fields(props) {
        let Some(value) = value else { continue };
        check_chars(value)?;
        let year = value.len() >= 4 && value.bytes().take(4).all(|b| b.is_ascii_digit());
        let date = year
            && value
                .bytes()
                .all(|b| b.is_ascii_digit() || b"-:.TZ+".contains(&b));
        if name.starts_with("dcterms:") && !date {
            return invalid(format!("{name} {value:?} is not a W3CDTF date"));
        }
    }
    Ok(())
}

/// The element `raw` with `value` as its whole content, its start tag kept as it is.
fn rewritten(raw: &str, part: &str, value: &str) -> Result<String, DocxError> {
    let mut reader = xml_reader(raw);
    next(&mut reader, part)?;
    let tag = &raw[..reader.buffer_position() as usize];
    let (open, name) = (tag.trim_end_matches(['/', '>']), &tag[1..name_end(tag)]);
    Ok(format!("{open}>{}</{name}>", xml_escape_text(value)))
}

/// A new `<{qname}>` holding `value`. It declares the namespaces the root start tag `root` does
/// not bind the way this module writes them.
fn element(root: &str, qname: &str, value: &str) -> String {
    let prefix = qname.split(':').next().unwrap_or_default();
    let date = prefix == "dcterms";
    let mut attrs = String::new();
    for (p, uri) in NAMESPACES {
        let bound = root.contains(&format!(r#"xmlns:{p}="{uri}""#));
        if (p == prefix || (date && p == "xsi")) && !bound {
            attrs += &format!(r#" xmlns:{p}="{uri}""#);
        }
    }
    if date {
        attrs += r#" xsi:type="dcterms:W3CDTF""#;
    }
    format!("<{qname}{attrs}>{}</{qname}>", xml_escape_text(value))
}

/// The core properties part `xml` holding exactly `props` for the properties it models.
fn update(xml: &str, part: &str, props: &CoreProperties) -> Result<String, DocxError> {
    let mut reader = xml_reader(xml);
    let root = loop {
        let start = reader.buffer_position() as usize;
        match next(&mut reader, part)?.1 {
            Event::Start(_) | Event::Empty(_) => break start..reader.buffer_position() as usize,
            Event::Eof => return Err(xml_err(part, "no root element")),
            _ => {}
        }
    };
    let open = &xml[root.clone()];
    let kids = children(xml, part)?;
    let (mut edits, mut added) = (Vec::new(), String::new());
    for (qname, value) in fields(props) {
        let local = qname.rsplit(':').next().unwrap_or(qname);
        let mut same = kids.iter().filter(|k| k.name == local);
        match (same.next(), value) {
            (Some(k), Some(v)) => {
                let new = rewritten(&xml[k.range.clone()], part, v)?;
                edits.push((k.range.clone(), new));
            }
            (Some(k), None) => edits.push((k.range.clone(), String::new())),
            (None, Some(v)) => added += &element(open, qname, v),
            (None, None) => {}
        }
        // readers take the last of a repeated property: only the one just written stays
        edits.extend(same.map(|k| (k.range.clone(), String::new())));
    }
    if !added.is_empty() {
        match xml.rfind("</").filter(|_| !open.ends_with("/>")) {
            Some(at) => edits.push((at..at, added)),
            None => {
                let (start, name) = (open.trim_end_matches(['/', '>']), &open[1..name_end(open)]);
                edits.push((root, format!("{start}>{added}</{name}>")));
            }
        }
    }
    Ok(splice(xml, edits))
}

pub(crate) fn apply_set_core_properties(
    batch: &mut Batch<'_>,
    props: &CoreProperties,
) -> Result<(), DocxError> {
    let missing = || DocxError::TargetNotFound(ROOT_RELS.to_string());
    let rels = batch.read_part_pending(ROOT_RELS)?.ok_or_else(missing)?;
    let parsed = parse_relationships(ROOT_RELS, &rels)?;
    let external = |mode: &Option<String>| {
        mode.as_deref()
            .is_some_and(|m| m.eq_ignore_ascii_case("External"))
    };
    let rel = parsed
        .iter()
        .find(|r| r.rel_type.ends_with("/metadata/core-properties") && !external(&r.target_mode));
    let part = match rel {
        Some(r) => resolve_rel_target("", &r.target)?,
        None => {
            let free = |n: &usize| !parsed.iter().any(|r| r.id == format!("rId{n}"));
            let id = format!("rId{}", (1..).find(free).unwrap_or_default());
            let rels = add_relationship(&rels, &id, REL, PART)?;
            batch.stage_part(ROOT_RELS.to_string(), rels);
            PART.to_string()
        }
    };
    batch.ensure_override(&part, CONTENT_TYPE)?;
    let (bom, xml) = match batch.read_part_pending(&part)? {
        Some(raw) => {
            let (body, bom) = strip_utf8_bom(&raw);
            let xml = String::from_utf8(body.to_vec()).map_err(|e| xml_err(&part, e))?;
            (raw[..bom].to_vec(), xml)
        }
        None => (Vec::new(), EMPTY.to_string()),
    };
    let xml = update(&xml, &part, props)?;
    StagedXml { part, bom, xml }.save(batch);
    Ok(())
}
