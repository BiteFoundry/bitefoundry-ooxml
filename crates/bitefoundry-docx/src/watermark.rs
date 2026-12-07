//! Text watermarks: the WordArt shape Word itself puts in a header (`PowerPlusWaterMarkObject`),
//! so Word shows it behind the page text and its own Remove Watermark command finds it.
//!
//! Setting or clearing one only ever takes the watermark shape out of a header (with the run,
//! paragraph or content control that holds nothing else) and, for a new one, adds one paragraph
//! at the end. Text, pictures, tables and fields of the header are never rewritten. A header
//! another section also shows is copied (with its relationships) before it is changed for one
//! section alone.

use crate::edit::{check_chars, invalid, splice, Batch, REL};
use crate::fields::esc_attr;
use crate::page_setup::{children, find_section_spans, on};
use crate::reader::{attr, hex_color, next, xml_err, xml_reader};
use crate::types::{DocxError, SectionSetup, WatermarkAction, WatermarkSpec};
use bitefoundry_opc::{
    parse_relationships, rels_path_for, resolve_rel_target, strip_utf8_bom, OpcPackage,
    Relationship,
};
use quick_xml::events::{BytesStart, Event};
use std::collections::{HashMap, HashSet};
use std::ops::Range;

const MARK_ID: &str = "PowerPlusWaterMarkObject";
const WML: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const VML: &str = "urn:schemas-microsoft-com:vml";
const OFFICE: &str = "urn:schemas-microsoft-com:office:office";
const HEADER_CT: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
/// The WordArt "plain text" shape type (136) every Word text watermark refers to.
const SHAPETYPE: &str = r##"<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>"##;

/// A watermark shape of a header and the smallest element that holds nothing but it.
struct Found {
    unit: Range<usize>,
    spec: WatermarkSpec,
}

fn has_hangul(text: &str) -> bool {
    let hangul = |c: char| matches!(c, '\u{1100}'..='\u{11FF}' | '\u{3130}'..='\u{318F}' | '\u{AC00}'..='\u{D7A3}');
    text.chars().any(hangul)
}

/// `RRGGBB` of a VML color, for the forms Word writes a watermark fill in.
fn vml_color(value: &str) -> Option<String> {
    match value.trim() {
        "silver" => Some("C0C0C0".to_string()),
        other => hex_color(other),
    }
}

/// What the start tag of a watermark `<v:shape>` says.
fn read_shape(e: &BytesStart) -> WatermarkSpec {
    let style = attr(e, "style").unwrap_or_default();
    let rotation = style
        .split(';')
        .find_map(|s| s.trim().strip_prefix("rotation:"));
    WatermarkSpec {
        text: String::new(),
        font: None,
        color: attr(e, "fillcolor").and_then(|c| vml_color(&c)),
        diagonal: rotation.is_some_and(|r| r.trim() != "0"),
        semitransparent: false,
    }
}

/// What a child of the watermark shape adds: `<v:fill opacity>` and `<v:textpath>`.
fn read_shape_child(name: &str, e: &BytesStart, spec: &mut WatermarkSpec) {
    match name {
        "fill" => {
            let opacity = attr(e, "opacity");
            spec.semitransparent = opacity.is_some_and(|o| !matches!(o.trim(), "1" | "1.0"));
        }
        "textpath" => {
            spec.text = attr(e, "string").unwrap_or_default();
            let style = attr(e, "style").unwrap_or_default();
            let family = style
                .split(';')
                .find_map(|s| s.trim().strip_prefix("font-family:"));
            spec.font = family
                .map(|f| f.trim().trim_matches(['"', '\'']).to_string())
                .filter(|f| !f.is_empty());
        }
        _ => {}
    }
}

/// Every watermark shape of a header part, each with the element to remove for it: the shape,
/// widened to its `<w:pict>`, run, paragraph and content control as long as each of them holds
/// nothing else.
fn find_marks(xml: &str, part: &str) -> Result<Vec<Found>, DocxError> {
    struct Frame {
        name: String,
        start: usize,
        kids: usize,
    }
    let mut reader = xml_reader(xml);
    let mut stack: Vec<Frame> = Vec::new();
    let mut found = Vec::new();
    // the watermark shape being read (with its depth), then the unit growing around it
    let mut shape: Option<(usize, WatermarkSpec)> = None;
    let mut unit: Option<Found> = None;
    loop {
        let start = reader.buffer_position() as usize;
        let (_, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let name = e.local_name().as_ref().to_string();
                if let Some(parent) = stack.last_mut() {
                    let own = matches!(
                        (parent.name.as_str(), name.as_str()),
                        ("r", "rPr")
                            | ("p", "pPr")
                            | ("sdt", "sdtPr" | "sdtEndPr")
                            | ("pict", "shapetype")
                    );
                    parent.kids += usize::from(!own);
                }
                let marked = |id: String| id.starts_with(MARK_ID);
                match shape.as_mut() {
                    Some((_, spec)) => read_shape_child(&name, e, spec),
                    None if name == "shape" && attr(e, "id").is_some_and(marked) => {
                        shape = Some((stack.len(), read_shape(e)));
                    }
                    None => {}
                }
                stack.push(Frame {
                    name,
                    start,
                    kids: 0,
                });
                if matches!(event, Event::Start(_)) {
                    continue;
                }
            }
            Event::End(_) => {}
            Event::Eof => {
                found.extend(unit);
                return Ok(found);
            }
            _ => continue,
        }
        let Some(frame) = stack.pop() else {
            continue;
        };
        let range = frame.start..end;
        if let Some((_, spec)) = shape.take_if(|s| s.0 == stack.len()) {
            unit = Some(Found { unit: range, spec });
            continue;
        }
        // The first element to end after the unit is its parent, or a leaf further on in the
        // parent. Only a parent with nothing else in it becomes the unit.
        if let Some(inner) = unit.take() {
            let only = frame.kids == 1
                && match frame.name.as_str() {
                    "pict" | "r" | "sdt" | "sdtContent" => true,
                    // a table cell needs a paragraph
                    "p" => stack.last().is_none_or(|f| f.name != "tc"),
                    _ => false,
                };
            match only {
                true => {
                    unit = Some(Found {
                        unit: range,
                        spec: inner.spec,
                    })
                }
                false => found.push(inner),
            }
        }
    }
}

/// The first text watermark in the headers the sections refer to.
pub(crate) fn read(
    package: &OpcPackage,
    sections: &[SectionSetup],
) -> Result<Option<WatermarkSpec>, DocxError> {
    let mut seen = HashSet::new();
    for header in sections.iter().flat_map(|s| &s.header_refs) {
        let part = header.part_path.as_str();
        if part.is_empty() || !seen.insert(part) || !package.has_part(part) {
            continue;
        }
        let xml = package.read_part_xml_utf8(part)?;
        if let Some(mark) = find_marks(&xml, part)?.into_iter().next() {
            return Ok(Some(mark.spec));
        }
    }
    Ok(None)
}

/// The header paragraph that shows spec, as Word writes a text watermark.
fn mark_paragraph(spec: &WatermarkSpec) -> Result<String, DocxError> {
    check_chars(&spec.text)?;
    let font = match spec.font.as_deref() {
        Some(font) => font,
        None if has_hangul(&spec.text) => "Malgun Gothic",
        None => "Calibri",
    };
    check_chars(font)?;
    if font.is_empty() || font.contains(['"', '\'', ';']) {
        return invalid(format!("watermark font {font:?} is not a font name"));
    }
    let color = spec.color.as_deref().unwrap_or("C0C0C0");
    let Some(color) = hex_color(color) else {
        return invalid(format!("watermark color {color:?} is not 6 hex digits"));
    };
    let (size, rotation) = match spec.diagonal {
        true => ("width:527.85pt;height:131.95pt", 315),
        false => ("width:468pt;height:117pt", 0),
    };
    let fill = match spec.semitransparent {
        true => r#"<v:fill opacity=".5"/>"#,
        false => "",
    };
    Ok(format!(
        r##"<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:pict>{SHAPETYPE}<v:shape id="{MARK_ID}357476642" o:spid="_x0000_s2049" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;{size};rotation:{rotation};z-index:-251658240;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f" fillcolor="#{color}" stroked="f">{fill}<v:textpath style="font-family:&quot;{}&quot;;font-size:1pt" string="{}"/></v:shape></w:pict></w:r></w:p>"##,
        esc_attr(font),
        esc_attr(&spec.text)
    ))
}

/// xml with its root element opened (never an empty element) and declaring each
/// `(prefix, namespace)` of wanted it does not declare yet.
fn root_with_ns(xml: &str, part: &str, wanted: &[(&str, &str)]) -> Result<String, DocxError> {
    let mut reader = xml_reader(xml);
    loop {
        let (_, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        let (e, empty) = match &event {
            Event::Start(e) => (e, false),
            Event::Empty(e) => (e, true),
            Event::Eof => return Err(xml_err(part, "no root element")),
            _ => continue,
        };
        let declared = |prefix: &str| {
            let key = format!("xmlns:{prefix}");
            e.attributes().flatten().any(|a| a.key.as_ref() == key)
        };
        let missing = wanted.iter().filter(|(prefix, _)| !declared(prefix));
        let mut tail: String = missing
            .map(|(prefix, uri)| format!(r#" xmlns:{prefix}="{uri}""#))
            .collect();
        let at = end - if empty { 2 } else { 1 };
        if empty {
            tail = format!("{tail}></{}>", e.name().as_ref());
            return Ok(splice(xml, vec![(at..end, tail)]));
        }
        return Ok(splice(xml, vec![(at..at, tail)]));
    }
}

/// A header part after action; `None` when it has no watermark to clear.
fn splice_header(
    xml: &str,
    part: &str,
    action: &WatermarkAction,
) -> Result<Option<String>, DocxError> {
    let marks = find_marks(xml, part)?;
    if marks.is_empty() && matches!(action, WatermarkAction::Clear) {
        return Ok(None);
    }
    let cuts = marks.into_iter().map(|m| (m.unit, String::new()));
    let cut = splice(xml, cuts.collect());
    let (mut out, added) = match action {
        WatermarkAction::Set(spec) => (
            root_with_ns(&cut, part, &[("v", VML), ("o", OFFICE)])?,
            mark_paragraph(spec)?,
        ),
        // a header needs at least one paragraph
        WatermarkAction::Clear if children(&cut, part)?.is_empty() => {
            (root_with_ns(&cut, part, &[])?, "<w:p/>".to_string())
        }
        WatermarkAction::Clear => return Ok(Some(cut)),
    };
    let at = out
        .rfind("</")
        .ok_or_else(|| xml_err(part, "no root end tag"))?;
    out.insert_str(at, &added);
    Ok(Some(out))
}

/// A new header part holding only inner.
fn fresh_header(inner: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="{WML}" xmlns:r="{REL}" xmlns:v="{VML}" xmlns:o="{OFFICE}">{inner}</w:hdr>"#
    )
}

/// The header references and first-page switch of one section's `<w:sectPr>`.
#[derive(Default)]
struct Sect {
    /// `(w:type, r:id)` of each `<w:headerReference>`
    refs: Vec<(String, String)>,
    title_pg: bool,
}

impl Sect {
    /// The header slots that show on this section's pages.
    fn slots(&self, even: bool) -> Vec<&'static str> {
        let more = [(self.title_pg, "first"), (even, "even")];
        let more = more.into_iter().filter(|m| m.0).map(|m| m.1);
        ["default"].into_iter().chain(more).collect()
    }
}

fn sections(xml: &str, part: &str) -> Result<Vec<Sect>, DocxError> {
    let mut sects = Vec::new();
    for span in find_section_spans(xml, part)? {
        let mut sect = Sect::default();
        let kids = match span.raw(xml) {
            Some(raw) => children(raw, part)?,
            None => Vec::new(),
        };
        for k in kids {
            match k.name.as_str() {
                "headerReference" => {
                    let slot = k.attr("type").unwrap_or("default").to_string();
                    sect.refs
                        .push((slot, k.attr("id").unwrap_or_default().to_string()));
                }
                "titlePg" => sect.title_pg = on(k.attr("val")),
                _ => {}
            }
        }
        sects.push(sect);
    }
    Ok(sects)
}

/// The relationship id of the header section i shows in slot: its own, or the one of the
/// nearest earlier section that has one.
fn effective<'s>(sects: &'s [Sect], i: usize, slot: &str) -> Option<&'s str> {
    let own = |s: &'s Sect| s.refs.iter().find(|r| r.0 == slot).map(|r| r.1.as_str());
    sects[..=i].iter().rev().find_map(own)
}

fn main_rels(batch: &Batch<'_>) -> Result<Vec<Relationship>, DocxError> {
    let rels_part = rels_path_for(batch.part);
    let rels = match batch.read_part_pending(&rels_part)? {
        Some(bytes) => parse_relationships(&rels_part, &bytes)?,
        None => Vec::new(),
    };
    let internal = |r: &Relationship| {
        !(r.target_mode.as_deref()).is_some_and(|m| m.eq_ignore_ascii_case("External"))
    };
    Ok(rels.into_iter().filter(internal).collect())
}

/// A part as the batch has it: its BOM and its text.
fn read_xml(batch: &Batch<'_>, part: &str) -> Result<(Vec<u8>, String), DocxError> {
    let bytes = batch
        .read_part_pending(part)?
        .ok_or_else(|| DocxError::TargetNotFound(part.to_string()))?;
    let (body, bom) = strip_utf8_bom(&bytes);
    let xml = String::from_utf8(body.to_vec()).map_err(|e| xml_err(part, e))?;
    Ok((bytes[..bom].to_vec(), xml))
}

/// Whether the settings part turns `<w:evenAndOddHeaders>` on.
fn even_and_odd(batch: &Batch<'_>, rels: &[Relationship]) -> Result<bool, DocxError> {
    let Some(rel) = rels.iter().find(|r| r.rel_type.ends_with("/settings")) else {
        return Ok(false);
    };
    let part = resolve_rel_target(batch.part, &rel.target)?;
    if !batch.has_part_pending(&part) {
        return Ok(false);
    }
    let kids = children(&read_xml(batch, &part)?.1, &part)?;
    let even = kids.iter().find(|k| k.name == "evenAndOddHeaders");
    Ok(even.is_some_and(|k| on(k.attr("val"))))
}

/// Adds a header part holding xml next to like (which it then shares the relationships of)
/// or next to the main part, and returns its relationship id and path.
fn new_header(
    batch: &mut Batch<'_>,
    like: Option<&str>,
    xml: String,
) -> Result<(String, String), DocxError> {
    let dir = match like.map(|p| p.rsplit_once('/')) {
        Some(Some((dir, _))) => format!("{dir}/"),
        Some(None) => String::new(),
        None => batch.part_dir(),
    };
    let free = |n: &usize| !batch.has_part_pending(&format!("{dir}header{n}.xml"));
    let file = format!("header{}.xml", (1..).find(free).unwrap_or_default());
    let path = format!("{dir}{file}");
    if let Some(rels) = like.map(rels_path_for) {
        if let Some(bytes) = batch.read_part_pending(&rels)? {
            batch.stage_part(rels_path_for(&path), bytes);
        }
    }
    batch.stage_part(path.clone(), xml.into_bytes());
    let target = match dir == batch.part_dir() {
        true => file,
        false => format!("/{path}"),
    };
    let rel_id = batch.add_rel(&format!("{REL}/header"), &target, false)?;
    batch.ensure_override(&format!("/{path}"), HEADER_CT)?;
    Ok((rel_id, path))
}

/// Points slot of section i at the header rel_id, replacing the reference it has.
fn set_reference(
    xml: &str,
    part: &str,
    i: usize,
    slot: &str,
    rel_id: &str,
) -> Result<String, DocxError> {
    let spans = find_section_spans(xml, part)?;
    let span = (spans.get(i)).ok_or_else(|| xml_err(part, format!("no section {i}")))?;
    let new = format!(r#"<w:headerReference w:type="{slot}" r:id="{rel_id}"/>"#);
    let sect_pr = match span.raw(xml) {
        None => format!("<w:sectPr>{new}</w:sectPr>"),
        Some(raw) if raw.ends_with("/>") => {
            format!("{}>{new}</w:sectPr>", raw.trim_end_matches("/>"))
        }
        Some(raw) => {
            let kids = children(raw, part)?;
            let same = |k: &&crate::page_setup::Kid| {
                k.name == "headerReference" && k.attr("type").unwrap_or("default") == slot
            };
            let range = match kids.iter().find(same) {
                Some(kid) => kid.range.clone(),
                // header and footer references come first, in any order
                None => {
                    let end = raw.rfind("</").unwrap_or(raw.len());
                    let at = kids.first().map_or(end, |k| k.range.start);
                    at..at
                }
            };
            splice(raw, vec![(range, new)])
        }
    };
    let xml = splice(xml, vec![(span.range(), sect_pr)]);
    root_with_ns(&xml, part, &[("r", REL)])
}

/// Sets or clears the text watermark of section section_index, or of every section.
pub(crate) fn apply_set_watermark(
    batch: &mut Batch<'_>,
    xml: &str,
    section_index: Option<usize>,
    action: &WatermarkAction,
) -> Result<String, DocxError> {
    let part = batch.part;
    let count = sections(xml, part)?.len();
    if let Some(i) = section_index.filter(|i| *i >= count) {
        return invalid(format!(
            "section {i} does not exist (the document has {count})"
        ));
    }
    let even = even_and_odd(batch, &main_rels(batch)?)?;
    let targets = match section_index {
        Some(i) => i..i + 1,
        None => 0..count,
    };
    let mut xml = xml.to_string();
    // header parts that already hold the result, and the copy made of a shared one
    let mut patched: HashSet<String> = HashSet::new();
    let mut copies: HashMap<String, String> = HashMap::new();
    for i in targets {
        for slot in sections(&xml, part)?[i].slots(even) {
            let sects = sections(&xml, part)?;
            let parts: HashMap<String, String> = main_rels(batch)?
                .into_iter()
                .filter_map(|r| Some((r.id, resolve_rel_target(part, &r.target).ok()?)))
                .collect();
            let shown = effective(&sects, i, slot)
                .filter(|id| parts.get(*id).is_some_and(|p| batch.has_part_pending(p)));
            let rel_id = match shown.and_then(|id| parts.get(id)) {
                Some(source) if patched.contains(source) => continue,
                Some(source) => {
                    let (bom, old) = read_xml(batch, source)?;
                    let Some(new) = splice_header(&old, source, action)? else {
                        continue;
                    };
                    // another section shows this part, in a slot of its own or by inheriting it
                    let elsewhere = |(k, s): (usize, &Sect)| {
                        let own = s.refs.iter().map(|r| r.1.as_str());
                        let inherited = s.slots(even).into_iter();
                        let inherited = inherited.filter_map(|slot| effective(&sects, k, slot));
                        k != i && own.chain(inherited).any(|id| parts.get(id) == Some(source))
                    };
                    if section_index.is_none() || !sects.iter().enumerate().any(elsewhere) {
                        batch.stage_part(source.clone(), [bom, new.into_bytes()].concat());
                        patched.insert(source.clone());
                        continue;
                    }
                    match copies.get(source) {
                        Some(copy) => copy.clone(),
                        None => {
                            let (copy, _) = new_header(batch, Some(source), new)?;
                            copies.insert(source.clone(), copy.clone());
                            copy
                        }
                    }
                }
                None => match action {
                    WatermarkAction::Set(spec) => {
                        let header = fresh_header(&mark_paragraph(spec)?);
                        let (rel_id, path) = new_header(batch, None, header)?;
                        patched.insert(path);
                        rel_id
                    }
                    WatermarkAction::Clear => continue,
                },
            };
            let before = shown.map(str::to_string);
            xml = set_reference(&xml, part, i, slot, &rel_id)?;
            // The next section inherited this slot: it keeps the header it showed, or none.
            let inherits = |s: &Sect| !s.refs.iter().any(|r| r.0 == slot);
            if section_index.is_some() && sects.get(i + 1).is_some_and(inherits) {
                let keep = match before {
                    Some(rel_id) => rel_id,
                    None => new_header(batch, None, fresh_header("<w:p/>"))?.0,
                };
                xml = set_reference(&xml, part, i + 1, slot, &keep)?;
            }
        }
    }
    Ok(xml)
}
