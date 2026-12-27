//! Stable paragraph addresses: the `w14:paraId` of a paragraph and the `p[@paraId=1A2B3C4D]` step
//! that names a paragraph by it, wherever edits have moved it.

use crate::edit::{invalid, EditRoot};
use crate::reader::{next, xml_err, xml_reader, Mark, W14_NS};
use crate::types::{DocEdit, DocTarget, DocxError};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use quick_xml::XmlVersion;
use std::collections::BTreeSet;

/// The largest id MS-DOCX §2.6.2.3 allows; the smallest is 1.
const MAX: u32 = 0x7FFF_FFFF;

/// The id `id` writes; `None` for one outside `00000001..=7FFFFFFF`, which names no paragraph.
fn parse(id: &str) -> Option<u32> {
    let hex = id.len() == 8 && id.bytes().all(|b| b.is_ascii_hexdigit());
    let id = hex.then(|| u32::from_str_radix(id, 16).ok()).flatten();
    id.filter(|id| (1..=MAX).contains(id))
}

/// The `w14:paraId` of the start tag `e` the reader just read, in upper case.
pub(crate) fn of(reader: &NsReader<&[u8]>, e: &BytesStart) -> Option<String> {
    let found = e.attributes().flatten().find(|a| {
        a.key.local_name().as_ref() == "paraId"
            && reader.resolver().resolve_attribute(a.key).0
                == ResolveResult::Bound(Namespace(W14_NS))
    })?;
    let id = found.normalized_value(XmlVersion::Implicit1_0).ok()?;
    parse(&id).map(|_| id.to_ascii_uppercase())
}

/// Every `paraId` of a part, on whatever element (`<w:p>`, `<w:tr>`, `<w15:commentEx>`) and in
/// whatever namespace.
pub(crate) fn used(xml: &str, part: &str) -> Result<BTreeSet<u32>, DocxError> {
    let (mut reader, mut ids) = (xml_reader(xml), BTreeSet::new());
    loop {
        match next(&mut reader, part)?.1 {
            Event::Start(e) | Event::Empty(e) => {
                let named = e.attributes().flatten();
                let named = named.filter(|a| a.key.local_name().as_ref() == "paraId");
                let values = named.map(|a| a.normalized_value(XmlVersion::Implicit1_0));
                ids.extend(values.filter_map(|id| parse(&id.ok()?)));
            }
            Event::Eof => return Ok(ids),
            _ => {}
        }
    }
}

/// An id that is not in `used`: the one after the largest, or the first gap once that is taken.
pub(crate) fn fresh(used: &BTreeSet<u32>) -> u32 {
    match used.last().copied() {
        Some(MAX..) => (1..MAX).find(|id| !used.contains(id)).unwrap_or(MAX),
        last => last.unwrap_or(0) + 1,
    }
}

fn taken(part: &str) -> DocxError {
    DocxError::Unsupported(format!("{part} uses the prefix w14: for another namespace"))
}

/// Declares the `w14` prefix on the `root` element of `xml` when it does not.
pub(crate) fn bind_w14(xml: &mut String, part: &str, root: &str) -> Result<(), DocxError> {
    let mut reader = xml_reader(xml);
    let at = loop {
        let start = reader.buffer_position() as usize;
        match next(&mut reader, part)?.1 {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == root => {
                let mut attrs = e.attributes().flatten();
                match attrs.find(|a| a.key.as_ref() == "xmlns:w14") {
                    Some(a) if a.value.as_ref() == W14_NS => return Ok(()),
                    Some(_) => return Err(taken(part)),
                    None => break start + 1 + e.name().as_ref().len(),
                }
            }
            Event::Start(_) | Event::Empty(_) | Event::Eof => {
                return Err(xml_err(part, format!("no <{root}> root element")))
            }
            _ => {}
        }
    };
    xml.insert_str(at, &format!(r#" xmlns:w14="{W14_NS}""#));
    Ok(())
}

/// Declares `w14` on the element with `w14:paraId="{id}"` itself when an element around it gives
/// the prefix another namespace than the root of `xml` does.
pub(crate) fn unshadow(xml: &mut String, part: &str, id: &str) -> Result<(), DocxError> {
    let mut reader = xml_reader(xml);
    let at = loop {
        let start = reader.buffer_position() as usize;
        match next(&mut reader, part)?.1 {
            Event::Start(e) | Event::Empty(e) => {
                let mut attrs = e.attributes().flatten();
                let own = attrs.find(|a| a.key.as_ref() == "w14:paraId" && a.value.as_ref() == id);
                let Some(own) = own else { continue };
                let bound = reader.resolver().resolve_attribute(own.key).0;
                if bound == ResolveResult::Bound(Namespace(W14_NS)) {
                    return Ok(());
                }
                if e.attributes()
                    .flatten()
                    .any(|a| a.key.as_ref() == "xmlns:w14")
                {
                    return Err(taken(part));
                }
                break start + 1 + e.name().as_ref().len();
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    };
    xml.insert_str(at, &format!(r#" xmlns:w14="{W14_NS}""#));
    Ok(())
}

/// The path and id of every paragraph of a story that has both, in document order.
pub(crate) fn paragraphs(
    xml: &str,
    part: &str,
    root: EditRoot,
) -> Result<Vec<(String, String)>, DocxError> {
    let (mut reader, mut tracker, mut found) = (xml_reader(xml), root.tracker(), Vec::new());
    loop {
        let (ns, event) = next(&mut reader, part)?;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                if let Mark::Para(path) = tracker.open(ns, e.local_name().as_ref()) {
                    found.extend(of(&reader, e).map(|id| (path, id)));
                }
                if matches!(event, Event::Empty(_)) {
                    tracker.close();
                }
            }
            Event::End(_) => {
                tracker.close();
            }
            Event::Eof => return Ok(found),
            _ => {}
        }
    }
}

/// `target` with its `p[@paraId=...]` step replaced by the paragraph's present position; any other
/// target as it is. Right under the story root (`/body/p[@paraId=...]`) the id is looked for in the
/// whole story, table cells included; after a cell path, in that cell only. `paragraphs` gives the
/// path and id of the story's paragraphs.
pub(crate) fn resolve(
    target: &str,
    root: &str,
    paragraphs: impl FnOnce() -> Result<Vec<(String, String)>, DocxError>,
) -> Result<String, DocxError> {
    let trimmed = target.trim();
    let Some(at) = trimmed.find("/p[@").filter(|_| trimmed.starts_with('/')) else {
        return Ok(target.to_string());
    };
    let (parent, step) = trimmed.split_at(at);
    let step = step["/p[@".len()..]
        .split_once(']')
        .and_then(|(test, rest)| {
            let (name, id) = test.split_once('=')?;
            let id = id.trim();
            let quoted = |q: char| id.strip_prefix(q)?.strip_suffix(q);
            let id = quoted('"').or_else(|| quoted('\'')).unwrap_or(id);
            let named = matches!(name.trim(), "paraId" | "w14:paraId") && parse(id).is_some();
            named.then(|| (id.to_ascii_uppercase(), rest))
        });
    let (id, rest) = step.ok_or_else(|| DocxError::InvalidPath(target.to_string()))?;
    let cell = match parent == root {
        true => None,
        false => Some(DocTarget::parse(parent)?.to_path_string()),
    };
    let held = |path: &str| {
        let cell = cell.as_deref();
        cell.is_none_or(|c| path.rsplit_once('/').is_some_and(|(parent, _)| parent == c))
    };
    let mut hits = paragraphs()?;
    hits.retain(|(path, own)| *own == id && held(path));
    match hits.as_slice() {
        [(path, _)] => Ok(format!("{path}{rest}")),
        [] => Err(DocxError::TargetNotFound(target.to_string())),
        many => {
            let paths: Vec<&str> = many.iter().map(|h| h.0.as_str()).collect();
            invalid(format!(
                "paraId {id} is on {} paragraphs; use the path of one: {}",
                many.len(),
                paths.join(", ")
            ))
        }
    }
}

/// The targets of `edit` that are a paragraph or lie in one. Edits of a story resolve their own.
pub(crate) fn targets_mut(edit: &mut DocEdit) -> Vec<&mut String> {
    match edit {
        DocEdit::SetParagraph { path, .. }
        | DocEdit::SetParagraphProps { path, .. }
        | DocEdit::SetParagraphStyle { path, .. }
        | DocEdit::SetParagraphList { path, .. }
        | DocEdit::DeleteParagraph { path }
        | DocEdit::InsertInlineImage { path, .. }
        | DocEdit::ReplaceImage { path, .. }
        | DocEdit::DeleteImage { path, .. }
        | DocEdit::ResizeImage { path, .. }
        | DocEdit::InsertField { path, .. }
        | DocEdit::AddNote { path, .. }
        | DocEdit::InsertTextbox { path, .. }
        | DocEdit::InsertEquation { path, .. }
        | DocEdit::InsertSectionBreak {
            after_path: path, ..
        }
        | DocEdit::SetSdtValue { selector: path, .. }
        | DocEdit::DeleteSdt { selector: path, .. }
        | DocEdit::SetTextboxText { target: path, .. }
        | DocEdit::DeleteTextbox { target: path }
        | DocEdit::InsertChart { target: path, .. }
        | DocEdit::UpdateChart { target: path, .. }
        | DocEdit::DeleteChart { target: path }
        | DocEdit::SetEquation { target: path, .. }
        | DocEdit::DeleteEquation { target: path }
        | DocEdit::FormatSpan { target: path, .. } => vec![path],
        DocEdit::InsertParagraphAfter { after_path, .. }
        | DocEdit::InsertTable { after_path, .. }
        | DocEdit::InsertImage { after_path, .. }
        | DocEdit::InsertToc { after_path, .. }
        | DocEdit::ReplaceText {
            scope_path: after_path,
            ..
        } => after_path.iter_mut().collect(),
        DocEdit::InsertSdt {
            after_path,
            in_paragraph,
            ..
        } => after_path.iter_mut().chain(in_paragraph).collect(),
        DocEdit::AddBookmark {
            start_path,
            end_path,
            ..
        }
        | DocEdit::AddComment {
            start_path,
            end_path,
            ..
        } => std::iter::once(start_path).chain(end_path).collect(),
        _ => Vec::new(),
    }
}
