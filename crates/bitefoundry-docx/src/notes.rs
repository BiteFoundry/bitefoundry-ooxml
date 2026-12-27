//! Footnotes (`word/footnotes.xml`) and endnotes (`word/endnotes.xml`) reader and surgical writer.

use crate::comments::splice_at_char_outside_fields;
use crate::edit::{canonical, invalid, run_xml, scan, splice, Batch, EditRoot, REL};
use crate::reader::{
    attr, next, parse_story_blocks, related_part, xml_err, xml_reader, Ns, Styles, W14_NS,
};
use crate::types::{BodyBlock, DocxError, InlineSegment, NoteItem, NoteKind};
use bitefoundry_opc::{resolve_rel_target, strip_utf8_bom, OpcPackage};
use quick_xml::escape::escape;
use quick_xml::events::{BytesStart, Event};
use quick_xml::XmlVersion;
use std::ops::Range;

const HEAD: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const WML_TYPE: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const SUPER: &str = r#"<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>"#;

/// Local name of the note element; `{tag}s` names the part root, its file and its relationship.
fn tag(kind: NoteKind) -> &'static str {
    match kind {
        NoteKind::Footnote => "footnote",
        NoteKind::Endnote => "endnote",
    }
}

// ---- scanning a notes part ----

/// A `<w:footnote>` / `<w:endnote>` child of a notes part root.
struct NoteEl {
    id: Option<i32>,
    /// a separator or continuation notice, told by `w:type` and never by its id
    special: bool,
    open: Range<usize>,
    span: Range<usize>,
    /// `<w:pPr>` of its first paragraph
    ppr: Range<usize>,
    /// the run holding its `<w:footnoteRef/>` / `<w:endnoteRef/>`
    mark: Option<Range<usize>>,
}

/// Length of `<name` in a start tag.
fn name_end(open: &str) -> usize {
    let end = open.find(|c: char| c.is_whitespace() || matches!(c, '/' | '>'));
    end.unwrap_or(open.len())
}

/// Namespace declarations of a start tag as `(xmlns:prefix, escaped value)`.
type Decls = Vec<(String, String)>;

fn declarations(e: &BytesStart) -> Decls {
    let all = e.attributes().flatten().filter_map(|a| {
        let key = a.key.as_ref().to_string();
        let value = a.normalized_value(XmlVersion::Implicit1_0).ok()?;
        key.starts_with("xmlns")
            .then(|| (key, escape(value.as_ref()).into_owned()))
    });
    all.collect()
}

/// The notes of `xml` in part order, with the namespace declarations of its root.
fn note_els(xml: &str, part: &str, tag: &str) -> Result<(Vec<NoteEl>, Decls), DocxError> {
    let (mut reader, mut notes, mut decls) = (xml_reader(xml), Vec::<NoteEl>::new(), Vec::new());
    // the outermost open `<w:r>` of the open note: its depth, its start, whether it holds the mark
    let (mut depth, mut live, mut paras, mut run) = (0usize, false, 0usize, None);
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                let name = e.local_name();
                let local = if ns == Ns::W { name.as_ref() } else { "" };
                if depth == 0 {
                    decls = declarations(e);
                } else if depth == 1 && local == tag {
                    let kind = attr(e, "type");
                    let special = ["separator", "continuationSeparator", "continuationNotice"];
                    notes.push(NoteEl {
                        id: attr(e, "id").and_then(|v| v.parse().ok()),
                        special: kind.is_some_and(|k| special.contains(&k.as_str())),
                        open: start..end,
                        span: start..end,
                        ppr: 0..0,
                        mark: None,
                    });
                    (live, paras) = (!empty, 0);
                } else if live && depth == 2 && local == "p" {
                    paras += 1;
                } else if live && depth == 3 && local == "pPr" && paras == 1 {
                    if !empty {
                        let skipped = reader.read_to_end(e.name());
                        skipped.map_err(|err| xml_err(part, err))?;
                    }
                    if let Some(note) = notes.last_mut() {
                        note.ppr = start..reader.buffer_position() as usize;
                    }
                    continue;
                } else if live && local == "r" && run.is_none() && !empty {
                    run = Some((depth, start, false));
                } else if let Some(run) = run
                    .as_mut()
                    .filter(|_| local.strip_suffix("Ref") == Some(tag))
                {
                    run.2 = true;
                }
                depth += usize::from(!empty);
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                let note = notes.last_mut().filter(|_| live);
                if let (Some(note), Some((at, from, marked))) = (note, run) {
                    if at == depth {
                        run = None;
                        if marked && note.mark.is_none() {
                            note.mark = Some(from..end);
                        }
                    }
                }
                if let Some(note) = notes.last_mut().filter(|_| live && depth == 1) {
                    (note.span.end, live) = (end, false);
                }
            }
            Event::Eof => return Ok((notes, decls)),
            _ => {}
        }
    }
}

// ---- reading ----

/// Loads the user notes of both parts and numbers them in the order the body refers to them,
/// writing each display mark back into its `NoteRef` segment.
pub(crate) fn load_notes(
    package: &OpcPackage,
    main_part: &str,
    styles: &Styles,
    blocks: &mut [BodyBlock],
    bookmarks: &mut Vec<crate::BookmarkItem>,
) -> Result<Vec<NoteItem>, DocxError> {
    let mut notes = Vec::new();
    for kind in [NoteKind::Footnote, NoteKind::Endnote] {
        let tag = tag(kind);
        let Some(part) = related_part(package, main_part, &format!("/{tag}s"))? else {
            continue;
        };
        let xml = package.read_part_xml_utf8(&part)?;
        let xml = &xml[strip_utf8_bom(xml.as_bytes()).1..];
        let (els, decls) = note_els(xml, &part, tag)?;
        for el in els.iter().filter(|el| !el.special) {
            let Some(id) = el.id else { continue };
            // the note alone, as a document that declares what its part's root declares
            let open = &xml[el.open.clone()];
            let missing = decls
                .iter()
                .filter(|d| !open.contains(&format!("{}=", d.0)));
            let missing: String = missing.map(|(k, v)| format!(r#" {k}="{v}""#)).collect();
            let (name, rest) = xml[el.span.clone()].split_at(name_end(open));
            let fragment = format!("{name}{missing}{rest}");
            if fragment.contains("bookmarkStart") {
                let prefix = match kind {
                    NoteKind::Footnote => "/footnote",
                    NoteKind::Endnote => "/endnote",
                };
                let scan = crate::fields::scan_story(&part, &fragment, tag, prefix)?;
                for mut item in scan.bookmarks {
                    item.note_kind = Some(kind);
                    item.note_id = Some(id);
                    bookmarks.push(item);
                }
            }
            let blocks = parse_story_blocks(package, &part, &fragment, styles, tag)?;
            let lines = blocks.iter().filter_map(|b| match b {
                BodyBlock::Paragraph(p) => Some(p.text.as_str()),
                BodyBlock::Table(_) => None,
            });
            // the separator after the note's own mark is not part of its text
            let text = lines
                .collect::<Vec<_>>()
                .join("\n")
                .trim_start()
                .to_string();
            notes.push(NoteItem {
                kind,
                id,
                display_mark: id.to_string(),
                text,
                blocks,
                anchor_path: None,
            });
        }
    }
    let formats = number_formats(package, main_part)?;
    let (mut order, mut seen) = (Vec::new(), [0u32; 2]);
    each_ref(blocks, &mut |path, kind, id, mark| {
        let Some(i) = notes.iter().position(|n| n.kind == kind && n.id == id) else {
            return;
        };
        if notes[i].anchor_path.is_none() {
            let (format, first) = &formats[kind as usize];
            notes[i].display_mark = format_mark(format, first + seen[kind as usize]);
            notes[i].anchor_path = Some(path.to_string());
            seen[kind as usize] += 1;
            order.push(i);
        }
        mark.clone_from(&notes[i].display_mark);
    });
    let mut notes: Vec<Option<NoteItem>> = notes.into_iter().map(Some).collect();
    let mut out: Vec<NoteItem> = order.iter().filter_map(|i| notes[*i].take()).collect();
    out.extend(notes.into_iter().flatten());
    Ok(out)
}

/// Calls `f(paragraph path, kind, id, display mark)` for every note reference in document order,
/// table cells included.
fn each_ref(blocks: &mut [BodyBlock], f: &mut impl FnMut(&str, NoteKind, i32, &mut String)) {
    for block in blocks {
        match block {
            BodyBlock::Paragraph(p) => {
                for segment in &mut p.segments {
                    if let InlineSegment::NoteRef {
                        note_kind,
                        id,
                        display_mark,
                    } = segment
                    {
                        f(&p.path, *note_kind, *id, display_mark);
                    }
                }
            }
            BodyBlock::Table(t) => {
                for cell in t.rows.iter_mut().flat_map(|r| &mut r.cells) {
                    each_ref(&mut cell.blocks, f);
                }
            }
        }
    }
}

/// `(w:numFmt, w:numStart)` of the document-wide `<w:footnotePr>` and `<w:endnotePr>`.
fn number_formats(package: &OpcPackage, main_part: &str) -> Result<[(String, u32); 2], DocxError> {
    let mut out = [("decimal".to_string(), 1), ("decimal".to_string(), 1)];
    let Some(part) = related_part(package, main_part, "/settings")? else {
        return Ok(out);
    };
    let xml = package.read_part_xml_utf8(&part)?;
    let (mut reader, mut names) = (xml_reader(&xml), Vec::<String>::new());
    loop {
        let (ns, event) = next(&mut reader, &part)?;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name().as_ref().to_string();
                let slot = match names.get(1).map(String::as_str) {
                    Some("footnotePr") => Some(0),
                    Some("endnotePr") => Some(1),
                    _ => None,
                };
                let slot = slot.filter(|_| names.len() == 2 && ns == Ns::W);
                if let (Some(slot), Some(val)) = (slot, attr(e, "val")) {
                    match local.as_str() {
                        "numFmt" => out[slot].0 = val,
                        "numStart" => out[slot].1 = val.parse().unwrap_or(1),
                        _ => {}
                    }
                }
                if matches!(event, Event::Start(_)) {
                    names.push(local);
                }
            }
            Event::End(_) => {
                names.pop();
            }
            Event::Eof => return Ok(out),
            _ => {}
        }
    }
}

/// `n` in a `w:numFmt`; formats other than roman and letter ones read as decimal.
fn format_mark(format: &str, n: u32) -> String {
    const VALUES: [u32; 13] = [1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1];
    const DIGITS: &str = "M CM D CD C XC L XL X IX V IV I";
    let mark = match format {
        "lowerRoman" | "upperRoman" if (1..4000).contains(&n) => {
            let (mut left, mut out) = (n, String::new());
            for (value, digits) in VALUES.into_iter().zip(DIGITS.split(' ')) {
                out.push_str(&digits.repeat((left / value) as usize));
                left %= value;
            }
            out
        }
        // a..z, then aa..zz, as Word counts
        "lowerLetter" | "upperLetter" if n > 0 => {
            let letter = char::from(b'A' + ((n - 1) % 26) as u8);
            letter.to_string().repeat(((n - 1) / 26 + 1) as usize)
        }
        _ => return n.to_string(),
    };
    if format.starts_with("lower") {
        mark.to_lowercase()
    } else {
        mark
    }
}

// ---- writing ----

/// A notes part as the batch has it so far.
struct Part {
    name: String,
    bom: Vec<u8>,
    xml: String,
    /// the part exists
    found: bool,
    /// the main part has a relationship to it
    related: bool,
}

/// The notes part the main part relates to (or its sibling of that name); a missing one starts
/// from Word's two separators.
fn load(batch: &Batch<'_>, tag: &str) -> Result<Part, DocxError> {
    let rels = batch.main_rels()?;
    let suffix = format!("/{tag}s");
    let rel = rels.iter().find(|r| r.rel_type.ends_with(&suffix));
    let name = match rel {
        Some(r) => resolve_rel_target(batch.main, &r.target)?,
        None => format!("{}{tag}s.xml", batch.main_dir()),
    };
    let (found, related) = (batch.read_part_pending(&name)?, rel.is_some());
    let Some(raw) = found else {
        let separator = |kind: &str, id: i32| {
            format!(
                r#"<w:{tag} w:type="{kind}" w:id="{id}"><w:p><w:r><w:{kind}/></w:r></w:p></w:{tag}>"#
            )
        };
        let (first, second) = (
            separator("separator", -1),
            separator("continuationSeparator", 0),
        );
        return Ok(Part {
            xml: format!("{HEAD}<w:{tag}s {NS}>{first}{second}</w:{tag}s>"),
            bom: Vec::new(),
            found: false,
            name,
            related,
        });
    };
    let (body, bom) = strip_utf8_bom(&raw);
    Ok(Part {
        xml: String::from_utf8(body.to_vec()).map_err(|e| xml_err(&name, e))?,
        bom: raw[..bom].to_vec(),
        found: true,
        name,
        related,
    })
}

/// Stages `part`; a new one also gets its relationship, its content type and its separators
/// registered in the settings part.
fn save(batch: &mut Batch<'_>, tag: &str, part: Part) -> Result<(), DocxError> {
    if !part.found {
        if !part.related {
            batch.ensure_main_rel(&format!("{REL}/{tag}s"), &format!("{tag}s.xml"), false)?;
        }
        batch.ensure_override(&part.name, &format!("{WML_TYPE}.{tag}s+xml"))?;
        let mut settings = batch.ensure_settings_part()?;
        register_separators(&mut settings.xml, &settings.part, tag)?;
        settings.save(batch);
    }
    batch.stage_part(part.name, [part.bom, part.xml.into_bytes()].concat());
    Ok(())
}

/// Lists the separators `-1` and `0` in the `<w:footnotePr>` / `<w:endnotePr>` of a settings
/// part, creating that element where the schema's child order puts it.
fn register_separators(xml: &mut String, part: &str, tag: &str) -> Result<(), DocxError> {
    // the settings children that follow `<w:footnotePr>`; other namespaces come later still
    const AFTER: &str = "endnotePr compat docVars rsids attachedSchema themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions readModeInkLockDown smartTagType shapeDefaults doNotEmbedSmartTags decimalSymbol listSeparator";
    let own = format!("{tag}Pr");
    let (mut reader, mut depth, mut ids) = (xml_reader(xml), 0usize, Vec::<String>::new());
    // the element: its start tag and where its end tag starts (`None` when self-closing)
    let (mut found, mut inside, mut later, mut root_end) = (None, false, None, None);
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                let name = e.local_name();
                let local = if ns == Ns::W { name.as_ref() } else { "" };
                if depth == 1 && local == own {
                    (found, inside) = (Some((start..end, None)), !empty);
                } else if depth == 1 {
                    let after = local.is_empty() || AFTER.split(' ').any(|name| name == local);
                    if after && found.is_none() && later.is_none() {
                        later = Some(start);
                    }
                } else if depth == 2 && inside && local == tag {
                    ids.extend(attr(e, "id"));
                }
                depth += usize::from(!empty);
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if let Some((_, close)) = found.as_mut().filter(|_| inside && depth == 1) {
                    (*close, inside) = (Some(start), false);
                }
                if depth == 0 {
                    root_end = Some(start);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let missing = ["-1", "0"]
        .into_iter()
        .filter(|id| !ids.iter().any(|i| i == id));
    let refs: String = missing
        .map(|id| format!(r#"<w:{tag} w:id="{id}"/>"#))
        .collect();
    match found {
        _ if refs.is_empty() => {}
        Some((_, Some(close))) => xml.insert_str(close, &refs),
        Some((open, None)) => {
            let whole = format!(
                "{}>{refs}</w:{own}>",
                xml[open.clone()].trim_end_matches("/>")
            );
            xml.replace_range(open, &whole);
        }
        None => {
            let at = later.or(root_end);
            let at = at.ok_or_else(|| xml_err(part, "no </w:settings> end tag"))?;
            xml.insert_str(at, &format!("<w:{own}>{refs}</w:{own}>"));
        }
    }
    Ok(())
}

/// The paragraphs of a note holding `text`, one per line, each with the paragraph properties
/// `ppr`; `mark` is the run with the note's own number, which a space separates from the text.
fn body(text: &str, ppr: &str, mark: Option<&str>) -> String {
    let mut out = String::new();
    for (i, line) in text.split('\n').enumerate() {
        let runs = match mark.filter(|_| i == 0) {
            Some(mark) => format!("{mark}{}", run_xml("", &format!(" {line}"), "t")),
            None => run_xml("", line, "t"),
        };
        out.push_str(&format!("<w:p>{ppr}{runs}</w:p>"));
    }
    out
}

/// The user note `id` of a part.
fn user_note(els: Vec<NoteEl>, tag: &str, id: i32) -> Result<NoteEl, DocxError> {
    let found = els.into_iter().find(|el| !el.special && el.id == Some(id));
    found.ok_or_else(|| DocxError::TargetNotFound(format!("{tag} {id}")))
}

pub(crate) fn apply_add_note(
    batch: &mut Batch<'_>,
    xml: &str,
    kind: NoteKind,
    path: &str,
    at_char: Option<usize>,
    text: &str,
) -> Result<String, DocxError> {
    let tag = tag(kind);
    let scanned = scan(xml, batch.main, batch.root, None)?;
    let block = &scanned.blocks[scanned.index(&canonical(path)?)?];
    if !block.para {
        return invalid(format!("{path} is not a paragraph"));
    }
    let mut part = load(batch, tag)?;
    let (els, _) = note_els(&part.xml, &part.name, tag)?;
    let id = els.iter().filter_map(|el| el.id).max().unwrap_or(0).max(0) + 1;
    let reference = format!(r#"<w:r>{SUPER}<w:{tag}Reference w:id="{id}"/></w:r>"#);
    let edits = splice_at_char_outside_fields(
        xml,
        batch.main,
        &block.path,
        &block.span,
        block.fld.0,
        at_char,
        &reference,
        batch.byte_offset(0),
    )?;
    let mark = format!("<w:r>{SUPER}<w:{tag}Ref/></w:r>");
    let note = format!(
        r#"<w:{tag} w:id="{id}">{}</w:{tag}>"#,
        body(text, "", Some(&mark))
    );
    let close = part.xml.rfind("</");
    let close = close.ok_or_else(|| xml_err(&part.name, format!("no </w:{tag}s> end tag")))?;
    part.xml.insert_str(close, &note);
    save(batch, tag, part)?;
    Ok(splice(xml, edits))
}

pub(crate) fn apply_edit_story(
    batch: &mut Batch<'_>,
    xml: &str,
    kind: NoteKind,
    id: i32,
    edits: &[crate::DocEdit],
) -> Result<String, DocxError> {
    let tag = tag(kind);
    let root = match kind {
        NoteKind::Footnote => EditRoot::Footnote,
        NoteKind::Endnote => EditRoot::Endnote,
    };
    let mut part = load(batch, tag)?;
    let (els, mut decls) = note_els(&part.xml, &part.name, tag)?;
    let el = user_note(els, tag, id)?;
    batch.sync_ids(&part.xml, &part.name)?;
    // the edits see one note only: they get the ids of the others, and the prefix new ids need
    let ids = crate::para_id::used(&part.xml, &part.name)?;
    let known = batch.para_ids.entry(part.name.clone()).or_default();
    known.extend(ids);
    if !decls.iter().any(|d| d.0 == "xmlns:w14") {
        decls.push(("xmlns:w14".into(), W14_NS.into()));
    }
    let attrs: String = decls
        .iter()
        .map(|(k, v)| format!(r#" {k}="{v}""#))
        .collect();
    let open = format!("<w:{tag}s{attrs}>");
    let close = format!("</w:{tag}s>");
    let wrapped = format!("{open}{}{close}", &part.xml[el.span.clone()]);
    // Escaping declarations can make the synthetic prefix longer than the original.
    let offset = el.span.start.wrapping_sub(open.len());
    let out = batch.apply_story(&part.name, root, part.bom.len(), offset, wrapped, edits)?;
    part.xml
        .replace_range(el.span, &out[open.len()..out.len() - close.len()]);
    if out.contains(" w14:") {
        crate::para_id::bind_w14(&mut part.xml, &part.name, &format!("{tag}s"))?;
    }
    save(batch, tag, part)?;
    Ok(xml.to_string())
}

pub(crate) fn apply_edit_note(
    batch: &mut Batch<'_>,
    xml: &str,
    kind: NoteKind,
    id: i32,
    text: &str,
) -> Result<String, DocxError> {
    let tag = tag(kind);
    let mut part = load(batch, tag)?;
    let el = user_note(note_els(&part.xml, &part.name, tag)?.0, tag, id)?;
    let open = &part.xml[el.open.clone()];
    let mark = el.mark.clone().map(|run| &part.xml[run]);
    let (name, attrs) = open[1..].split_at(name_end(open) - 1);
    let attrs = attrs.trim_end_matches('>').trim_end_matches('/');
    let inner = body(text, &part.xml[el.ppr.clone()], mark);
    let whole = format!("<{name}{attrs}>{inner}</{name}>");
    part.xml.replace_range(el.span, &whole);
    save(batch, tag, part)?;
    Ok(xml.to_string())
}

pub(crate) fn apply_delete_note(
    batch: &mut Batch<'_>,
    xml: &str,
    kind: NoteKind,
    id: i32,
) -> Result<String, DocxError> {
    let tag = tag(kind);
    let mut part = load(batch, tag)?;
    let el = user_note(note_els(&part.xml, &part.name, tag)?.0, tag, id)?;
    part.xml.replace_range(el.span, "");
    save(batch, tag, part)?;
    // each open `<w:r>`: its depth, its start, its children other than `<w:rPr>`, and the
    // references to this note among them
    let mut runs = Vec::<(usize, usize, usize, Vec<Range<usize>>)>::new();
    let (mut reader, mut depth, mut edits) = (xml_reader(xml), 0usize, Vec::new());
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, batch.main)?;
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let name = e.local_name();
                let local = if ns == Ns::W { name.as_ref() } else { "" };
                if let Some(run) = runs.last_mut().filter(|run| run.0 + 1 == depth) {
                    run.2 += usize::from(local != "rPr");
                    let same = || attr(e, "id").and_then(|v| v.parse().ok()) == Some(id);
                    if local.strip_suffix("Reference") == Some(tag) && same() {
                        run.3.push(start..end);
                    }
                }
                if matches!(event, Event::Start(_)) {
                    if local == "r" {
                        runs.push((depth, start, 0, Vec::new()));
                    }
                    depth += 1;
                }
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if let Some((_, from, children, refs)) = runs.pop_if(|run| run.0 == depth) {
                    // the run goes with its reference when it holds nothing else
                    if !refs.is_empty() && refs.len() == children {
                        edits.push((from..end, String::new()));
                    } else {
                        edits.extend(refs.into_iter().map(|span| (span, String::new())));
                    }
                }
            }
            Event::Eof => return Ok(splice(xml, edits)),
            _ => {}
        }
    }
}
