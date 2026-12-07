//! `sanitize`: a copy of the document without what it says about its authors and its history.
//! Document properties, comments and people are found through their relationship types, never by
//! file name. Every story (main part, headers, footers, footnotes, endnotes) has its revisions
//! accepted, comment markers cut, hidden text removed and `w:rsid*` stripped. Nothing is written
//! when a signature, the document protection or an unsupported revision stands in the way.

use crate::edit::splice;
use crate::page_setup::{children, on};
use crate::reader::{attr, next, xml_err, xml_reader, Ns};
use crate::types::{DocxError, EditOptions, ProtectionKind};
use crate::DocxDocument;
use bitefoundry_opc::{
    parse_relationships, rels_path_for, remove_content_type_override, remove_relationship_by_id,
    resolve_rel_target, strip_utf8_bom, OpcError, OpcPackage, PackagePatch,
};
use quick_xml::events::Event;
use std::collections::{HashMap, HashSet};
use std::ops::Range;
use std::path::Path;

const CONTENT_TYPES: &str = "[Content_Types].xml";
const PROPERTIES: [&str; 3] = [
    "/metadata/core-properties",
    "/extended-properties",
    "/custom-properties",
];
const THUMBNAIL: &str = "/metadata/thumbnail";
const STORIES: [&str; 4] = ["/header", "/footer", "/footnotes", "/endnotes"];
const COMMENT_PARTS: [&str; 5] = [
    "/comments",
    "/commentsExtended",
    "/commentsIds",
    "/commentsExtensible",
    "/people",
];
const MARKS: [&str; 3] = ["commentRangeStart", "commentRangeEnd", "commentReference"];
/// Run children that are the run's visible text.
const TEXT: [&str; 9] = [
    "t",
    "delText",
    "tab",
    "br",
    "cr",
    "sym",
    "ptab",
    "noBreakHyphen",
    "softHyphen",
];

/// What [`DocxDocument::sanitize_bytes`] removes.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct SanitizeOptions {
    /// Core, extended (app) and custom document properties.
    pub remove_properties: bool,
    /// The package thumbnail. Off by default.
    pub remove_thumbnail: bool,
    /// Every `w:rsid*` attribute, `<w:rsid>` in styles and `<w:rsids>` in settings.
    pub remove_rsids: bool,
    /// The text of runs hidden by `<w:vanish>`, set directly or inherited from a style.
    pub remove_hidden_text: bool,
    /// The text of `<w:webHidden>` runs. Off by default: such text is printed, so removing it
    /// changes the printed document.
    pub remove_web_hidden: bool,
    /// Comment markers in every story, the comment parts and the people part.
    pub remove_comments: bool,
    /// Accepts every tracked change in every story.
    pub accept_revisions: bool,
    /// Sanitizes a protected document and removes its protection from the output.
    pub force_unprotect: bool,
    /// Removes digital signatures; a signed document is refused without it. Off by default.
    pub strip_signatures: bool,
}

impl Default for SanitizeOptions {
    fn default() -> Self {
        Self {
            remove_properties: true,
            remove_thumbnail: false,
            remove_rsids: true,
            remove_hidden_text: true,
            remove_web_hidden: false,
            remove_comments: true,
            accept_revisions: true,
            force_unprotect: false,
            strip_signatures: false,
        }
    }
}

/// What [`DocxDocument::sanitize_bytes`] removed.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SanitizeOutcome {
    /// Parts dropped from the package (properties, thumbnail, comment parts, people).
    pub removed_parts: Vec<String>,
    /// Parts that had revision save ids.
    pub stripped_rsid_parts: usize,
    /// Hidden runs whose text was removed.
    pub removed_hidden_runs: usize,
    pub removed_comments: usize,
    pub accepted_revisions: usize,
}

pub(crate) fn sanitize_bytes(
    doc: &DocxDocument,
    opts: &SanitizeOptions,
) -> Result<(Vec<u8>, SanitizeOutcome), DocxError> {
    let (patch, outcome) = build_patch(doc, opts)?;
    Ok((doc.package.save_patched_to_bytes(&patch)?, outcome))
}

pub(crate) fn sanitize_save(
    doc: &DocxDocument,
    dst: &Path,
    opts: &SanitizeOptions,
) -> Result<SanitizeOutcome, DocxError> {
    let source = doc.source_path.as_deref();
    if source.is_some_and(|src| crate::fill::same_file(src, dst)) {
        return Err(DocxError::SameSourceAndOutput(dst.to_path_buf()));
    }
    let (patch, outcome) = build_patch(doc, opts)?;
    doc.package.save_patched(dst, &patch)?;
    Ok(outcome)
}

/// Refuses what an enforced protection does not allow: `readOnly` and `forms` everything,
/// `comments` everything but removing comments, `trackedChanges` the changes to document text
/// (accepting revisions, removing hidden text), which cannot be recorded as tracked changes.
fn check_protection(doc: &DocxDocument, opts: &SanitizeOptions) -> Result<(), DocxError> {
    let active = |p: &&crate::types::DocumentProtection| p.enforced && !opts.force_unprotect;
    let Some(p) = doc.protection().filter(active) else {
        return Ok(());
    };
    let text = opts.accept_revisions || opts.remove_hidden_text || opts.remove_web_hidden;
    let beyond_comments =
        text || opts.remove_properties || opts.remove_thumbnail || opts.remove_rsids;
    let why = match p.kind {
        ProtectionKind::ReadOnly => "the document is read-only",
        ProtectionKind::Forms => "only form fields may be filled in",
        ProtectionKind::Comments if beyond_comments => "only removing comments is allowed",
        ProtectionKind::TrackedChanges if text => {
            "accepting revisions or removing hidden text cannot be recorded as a tracked change"
        }
        _ => return Ok(()),
    };
    Err(DocxError::ProtectedDocument {
        kind: p.kind,
        detail: format!("sanitize: {why}"),
    })
}

fn build_patch(
    doc: &DocxDocument,
    opts: &SanitizeOptions,
) -> Result<(PackagePatch, SanitizeOutcome), DocxError> {
    let signed = doc.package.is_digitally_signed()?;
    if let (Some(why), false) = (&signed, opts.strip_signatures) {
        return Err(DocxError::Opc(OpcError::DigitallySigned(why.clone())));
    }
    check_protection(doc, opts)?;

    let types = doc.package.read_part(CONTENT_TYPES)?;
    let mut job = Job {
        doc,
        opts,
        patch: PackagePatch::default(),
        types: types.clone(),
        outcome: SanitizeOutcome::default(),
    };
    let main = doc.main_part.as_str();
    let mut metadata = Vec::new();
    if opts.remove_properties {
        metadata.extend(PROPERTIES);
    }
    if opts.remove_thumbnail {
        metadata.push(THUMBNAIL);
    }
    job.drop_related("", &metadata)?;

    let styles = match related(doc, &["/styles"])?.first() {
        Some(part) if opts.remove_hidden_text || opts.remove_web_hidden => {
            parse_styles(&doc.package.read_part_xml_utf8(part)?, part)?
        }
        _ => HiddenStyles::default(),
    };
    job.story(main, &styles)?;
    for part in related(doc, &STORIES)? {
        job.story(&part, &styles)?;
    }

    let mut plain = vec!["/styles", "/numbering", "/settings"];
    if opts.remove_comments {
        for part in related(doc, &["/comments"])? {
            let kids = children(&doc.package.read_part_xml_utf8(&part)?, &part)?;
            job.outcome.removed_comments += kids.iter().filter(|k| k.name == "comment").count();
        }
        job.drop_related(main, &COMMENT_PARTS)?;
    } else {
        plain.push("/comments");
    }
    if opts.remove_rsids {
        for part in related(doc, &plain)? {
            job.rewrite(&part, |xml, _| Ok(xml))?;
        }
    }

    let Job {
        mut patch,
        types: new_types,
        outcome,
        ..
    } = job;
    if new_types != types {
        patch.replace(CONTENT_TYPES, new_types);
    }
    if signed.is_some() {
        patch.strip_signatures();
    }
    if opts.force_unprotect {
        let force = EditOptions {
            force_unprotect: true,
            ..EditOptions::default()
        };
        crate::protection::strip_if_forced(doc, &force, &mut patch)?;
    }
    Ok((patch, outcome))
}

/// A byte span and what replaces it.
type Cut = (Range<usize>, String);
/// A relationships part and the `(relationship id, part)` pairs picked from it.
type Rels<'a> = (&'a str, Vec<(String, String)>);

/// The package entry named `part`, compared ASCII case-insensitively as OPC part names are.
fn entry<'a>(package: &'a OpcPackage, part: &str) -> Option<&'a str> {
    let mut names = package.entry_names().iter();
    names
        .find(|name| name.eq_ignore_ascii_case(part))
        .map(String::as_str)
}

/// `(relationship id, part)` of every internal relationship of `source` whose type ends with one
/// of `kinds`, and the relationships part they are in.
fn relationships<'a>(
    package: &'a OpcPackage,
    source: &str,
    kinds: &[&str],
) -> Result<Option<Rels<'a>>, DocxError> {
    let Some(rels_part) = entry(package, &rels_path_for(source)) else {
        return Ok(None);
    };
    let mut found = Vec::new();
    for rel in parse_relationships(rels_part, &package.read_part(rels_part)?)? {
        let external = rel.target_mode.as_deref();
        if external.is_some_and(|mode| mode.eq_ignore_ascii_case("External"))
            || !kinds.iter().any(|kind| rel.rel_type.ends_with(kind))
        {
            continue;
        }
        found.push((rel.id, resolve_rel_target(source, &rel.target)?));
    }
    Ok(Some((rels_part, found)))
}

/// The existing parts the main part relates to by one of `kinds`, each once.
fn related(doc: &DocxDocument, kinds: &[&str]) -> Result<Vec<String>, DocxError> {
    let mut parts = Vec::<String>::new();
    if let Some((_, rels)) = relationships(&doc.package, &doc.main_part, kinds)? {
        for (_, part) in rels {
            match entry(&doc.package, &part) {
                Some(name) if !parts.iter().any(|p| p == name) => parts.push(name.to_string()),
                _ => {}
            }
        }
    }
    Ok(parts)
}

struct Job<'a> {
    doc: &'a DocxDocument,
    opts: &'a SanitizeOptions,
    patch: PackagePatch,
    types: Vec<u8>,
    outcome: SanitizeOutcome,
}

impl Job<'_> {
    /// Drops every part `source` (`""` for the package) relates to by one of `kinds`: the part,
    /// its relationships part, its content type override and the relationship to it.
    fn drop_related(&mut self, source: &str, kinds: &[&str]) -> Result<(), DocxError> {
        let package = &self.doc.package;
        let Some((rels_part, doomed)) = relationships(package, source, kinds)? else {
            return Ok(());
        };
        if doomed.is_empty() {
            return Ok(());
        }
        let mut rels_xml = package.read_part(rels_part)?;
        for (id, part) in doomed {
            if let Some(cut) = remove_relationship_by_id(&rels_xml, &id)? {
                rels_xml = cut;
            }
            if let Some(cut) = remove_content_type_override(&self.types, &part)? {
                self.types = cut;
            }
            if let Some(owned) = entry(package, &rels_path_for(&part)) {
                self.patch.remove(owned);
            }
            if let Some(name) = entry(package, &part) {
                self.patch.remove(name);
                if !self.outcome.removed_parts.iter().any(|p| p == name) {
                    self.outcome.removed_parts.push(name.to_string());
                }
            }
        }
        self.patch.replace(rels_part, rels_xml);
        Ok(())
    }

    /// Stages `part` as `scrub` leaves it, then without revision save ids when those are to go.
    /// A leading byte order mark is kept; an unchanged part is not staged.
    fn rewrite(
        &mut self,
        part: &str,
        scrub: impl FnOnce(String, &mut SanitizeOutcome) -> Result<String, DocxError>,
    ) -> Result<(), DocxError> {
        let bytes = self.doc.package.read_part(part)?;
        let (body, bom) = strip_utf8_bom(&bytes);
        let original = std::str::from_utf8(body).map_err(|e| xml_err(part, e))?;
        let mut xml = scrub(original.to_string(), &mut self.outcome)?;
        if self.opts.remove_rsids {
            if let Some(stripped) = strip_rsids(&xml, part)? {
                xml = stripped;
                self.outcome.stripped_rsid_parts += 1;
            }
        }
        if xml != original {
            self.patch
                .replace(part, [&bytes[..bom], xml.as_bytes()].concat());
        }
        Ok(())
    }

    /// One story: revisions accepted, then comment markers and hidden text cut.
    fn story(&mut self, part: &str, styles: &HiddenStyles) -> Result<(), DocxError> {
        let opts = self.opts;
        self.rewrite(part, |mut xml, outcome| {
            if opts.accept_revisions {
                let (out, accepted, skipped) =
                    crate::revisions::resolve_xml_part(xml.as_bytes(), part, true)?;
                if skipped > 0 {
                    return Err(DocxError::InvalidEdit(format!(
                        "cannot fully sanitize {part}: {skipped} unsupported revision(s) remain"
                    )));
                }
                outcome.accepted_revisions += accepted;
                xml = String::from_utf8(out).map_err(|e| xml_err(part, e))?;
            }
            if opts.remove_comments || opts.remove_hidden_text || opts.remove_web_hidden {
                let (cuts, hidden_runs) = scrub_story(&xml, part, opts, styles)?;
                outcome.removed_hidden_runs += hidden_runs;
                xml = splice(&xml, cuts);
            }
            Ok(xml)
        })
    }
}

/// `<w:vanish>` (0) and `<w:webHidden>` (1) as one `<w:rPr>` sets them; `None` inherits.
type Hide = [Option<bool>; 2];

fn hide_slot(local: &str) -> Option<usize> {
    ["vanish", "webHidden"].iter().position(|n| *n == local)
}

/// What the styles part says about hidden text: per style, `<w:docDefaults>`, and the default
/// paragraph style.
#[derive(Default)]
struct HiddenStyles {
    /// style id to its `basedOn` and its own setting
    map: HashMap<String, (Option<String>, Hide)>,
    defaults: Hide,
    default_para: Option<String>,
}

impl HiddenStyles {
    fn inherited(&self, id: Option<&str>, slot: usize) -> Option<bool> {
        let (mut seen, mut cur) = (HashSet::new(), id);
        while let Some((based_on, hide)) = cur
            .filter(|s| seen.insert(*s))
            .and_then(|s| self.map.get(s))
        {
            if hide[slot].is_some() {
                return hide[slot];
            }
            cur = based_on.as_deref();
        }
        None
    }

    /// Whether a run is hidden: its own setting, else its character style, else its paragraph's
    /// style, else the document defaults. An explicit off at one level ends the search.
    fn hidden(&self, slot: usize, run: &Run, para_style: Option<&str>) -> bool {
        let para_style = para_style.or(self.default_para.as_deref());
        run.hide[slot]
            .or_else(|| self.inherited(run.style.as_deref(), slot))
            .or_else(|| self.inherited(para_style, slot))
            .or(self.defaults[slot])
            .unwrap_or(false)
    }
}

fn parse_styles(xml: &str, part: &str) -> Result<HiddenStyles, DocxError> {
    let (mut reader, mut styles) = (xml_reader(xml), HiddenStyles::default());
    let mut stack = Vec::<String>::new();
    let mut current: Option<(String, (Option<String>, Hide))> = None;
    loop {
        let (ns, event) = next(&mut reader, part)?;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name().as_ref().to_string();
                let above = |n: usize| stack.len().checked_sub(n).map(|i| stack[i].as_str());
                match (local.as_str(), above(1), above(2)) {
                    _ if ns != Ns::W => {}
                    ("style", ..) => {
                        let id = attr(e, "styleId").unwrap_or_default();
                        let default = attr(e, "default").is_some_and(|v| v == "1" || v == "true");
                        if default && attr(e, "type").as_deref() == Some("paragraph") {
                            styles.default_para = Some(id.clone());
                        }
                        current = Some((id, Default::default()));
                    }
                    ("basedOn", Some("style"), _) => {
                        if let Some(style) = current.as_mut() {
                            style.1 .0 = attr(e, "val");
                        }
                    }
                    (name, Some("rPr"), Some(owner @ ("style" | "rPrDefault"))) => {
                        let hide = match current.as_mut() {
                            Some(style) if owner == "style" => Some(&mut style.1 .1),
                            _ if owner == "rPrDefault" => Some(&mut styles.defaults),
                            _ => None,
                        };
                        if let (Some(hide), Some(slot)) = (hide, hide_slot(name)) {
                            hide[slot] = Some(on(attr(e, "val").as_deref()));
                        }
                    }
                    _ => {}
                }
                if matches!(event, Event::Start(_)) {
                    stack.push(local);
                }
            }
            Event::End(_) => {
                if stack.pop().as_deref() == Some("style") {
                    styles.map.extend(current.take());
                }
            }
            Event::Eof => return Ok(styles),
            _ => {}
        }
    }
}

/// An open `<w:r>`: where it starts, its depth, what its `<w:rPr>` says, and its children.
#[derive(Default)]
struct Run {
    start: usize,
    depth: usize,
    style: Option<String>,
    hide: Hide,
    text: Vec<Range<usize>>,
    marks: Vec<Range<usize>>,
    /// has a child that is neither text, a comment mark nor `<w:rPr>`: a field character, a
    /// drawing, a note reference
    kept: bool,
}

/// The spans to cut out of one story, and how many hidden runs lose their text. Comment marks go
/// everywhere; a hidden run loses its text. A run left with nothing but its `<w:rPr>` goes
/// whole, any other run keeps every child that is not cut.
fn scrub_story(
    xml: &str,
    part: &str,
    opts: &SanitizeOptions,
    styles: &HiddenStyles,
) -> Result<(Vec<Cut>, usize), DocxError> {
    let mut reader = xml_reader(xml);
    // open elements: where each starts and its WordprocessingML name ("" for any other)
    let mut stack = Vec::<(usize, String)>::new();
    let (mut paras, mut runs) = (Vec::<(usize, Option<String>)>::new(), Vec::<Run>::new());
    let (mut cuts, mut hidden_runs) = (Vec::new(), 0);
    let wanted = [opts.remove_hidden_text, opts.remove_web_hidden];
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        let closed = match &event {
            Event::Start(e) | Event::Empty(e) => {
                let depth = stack.len();
                let name = match ns {
                    Ns::W => e.local_name().as_ref().to_string(),
                    _ => String::new(),
                };
                let parent = stack.last().map(|open| open.1.as_str());
                match name.as_str() {
                    "p" => paras.push((depth, None)),
                    "r" => runs.push(Run {
                        start,
                        depth,
                        ..Run::default()
                    }),
                    "pStyle" if parent == Some("pPr") => {
                        if let Some(para) = paras.last_mut().filter(|p| p.0 + 2 == depth) {
                            para.1 = attr(e, "val");
                        }
                    }
                    "rStyle" | "vanish" | "webHidden" if parent == Some("rPr") => {
                        if let Some(run) = runs.last_mut().filter(|r| r.depth + 2 == depth) {
                            match hide_slot(&name) {
                                Some(slot) => {
                                    run.hide[slot] = Some(on(attr(e, "val").as_deref()));
                                }
                                None => run.style = attr(e, "val"),
                            }
                        }
                    }
                    _ => {}
                }
                if matches!(event, Event::Start(_)) {
                    stack.push((start, name));
                    None
                } else {
                    Some((start, name))
                }
            }
            Event::End(_) => stack.pop(),
            Event::Eof => return Ok((cuts, hidden_runs)),
            _ => None,
        };
        let Some((from, name)) = closed else {
            continue;
        };
        let (depth, span, name) = (stack.len(), from..end, name.as_str());
        let cut = |span: Range<usize>| (span, String::new());
        match name {
            "p" => {
                paras.pop();
            }
            "r" => {
                let Some(mut run) = runs.pop() else {
                    continue;
                };
                let para_style = paras.last().and_then(|p| p.1.as_deref());
                let hidden =
                    (0..2).any(|slot| wanted[slot] && styles.hidden(slot, &run, para_style));
                let mut doomed = std::mem::take(&mut run.marks);
                if hidden && !run.text.is_empty() {
                    hidden_runs += 1;
                    doomed.append(&mut run.text);
                }
                if doomed.is_empty() {
                } else if run.kept || !run.text.is_empty() {
                    cuts.extend(doomed.into_iter().map(cut));
                } else {
                    cuts.push(cut(run.start..end));
                }
            }
            _ => {
                let mark = opts.remove_comments && MARKS.contains(&name);
                match runs.last_mut().filter(|r| r.depth + 1 == depth) {
                    Some(run) if mark => run.marks.push(span),
                    Some(run) if TEXT.contains(&name) => run.text.push(span),
                    Some(run) => run.kept |= name != "rPr",
                    None if mark => cuts.push(cut(span)),
                    None => {}
                }
            }
        }
    }
}

/// Byte ranges, within one start tag, of its prefixed `rsid*` attributes with the white space
/// before each.
fn rsid_attrs(tag: &str) -> Vec<Range<usize>> {
    let bytes = tag.as_bytes();
    let space = |i: usize| bytes.get(i).is_some_and(u8::is_ascii_whitespace);
    let mut at = (0..bytes.len()).find(|i| space(*i)).unwrap_or(bytes.len());
    let mut found = Vec::new();
    loop {
        let from = at;
        while space(at) {
            at += 1;
        }
        let key = at;
        while at < bytes.len() && !space(at) && !matches!(bytes[at], b'=' | b'/' | b'>') {
            at += 1;
        }
        let name = &tag[key..at];
        while space(at) || bytes.get(at) == Some(&b'=') {
            at += 1;
        }
        let quote = bytes.get(at).filter(|q| matches!(q, b'"' | b'\''));
        let close = quote.and_then(|q| bytes[at + 1..].iter().position(|b| b == q));
        let Some(len) = close else {
            return found;
        };
        at += len + 2;
        let local = name.rsplit_once(':').map(|n| n.1);
        if local.is_some_and(|local| local.starts_with("rsid")) {
            found.push(from..at);
        }
    }
}

/// `xml` without `w:rsid*` attributes, `<w:rsid>` and `<w:rsids>`; `None` when it has none.
fn strip_rsids(xml: &str, part: &str) -> Result<Option<String>, DocxError> {
    let mut reader = xml_reader(xml);
    let (mut depth, mut cuts) = (0usize, Vec::new());
    // the depth and start of the <w:rsids> being dropped
    let mut dropping: Option<(usize, usize)> = None;
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                let element = matches!(e.local_name().as_ref(), "rsids" | "rsid");
                match (dropping, ns) {
                    (None, Ns::W) if element && empty => cuts.push((start..end, String::new())),
                    (None, Ns::W) if element => dropping = Some((depth, start)),
                    (None, Ns::W) => {
                        let attrs = rsid_attrs(&xml[start..end]).into_iter();
                        cuts.extend(attrs.map(|a| (start + a.start..start + a.end, String::new())));
                    }
                    _ => {}
                }
                depth += usize::from(!empty);
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if let Some((_, from)) = dropping.filter(|d| d.0 == depth) {
                    cuts.push((from..end, String::new()));
                    dropping = None;
                }
            }
            Event::Eof => return Ok((!cuts.is_empty()).then(|| splice(xml, cuts))),
            _ => {}
        }
    }
}
