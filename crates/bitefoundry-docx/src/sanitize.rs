//! `sanitize`: a copy of the document without what it says about its authors and its history.
//! Document properties, comments and people are found through their relationship types, never by
//! file name. Every story (main part, headers, footers, footnotes, endnotes) has its revisions
//! accepted, comment markers cut, hidden text removed and `w:rsid*` stripped. Nothing is written
//! when a signature, the document protection or an unsupported revision stands in the way.

use crate::edit::{splice, REL};
use crate::fields::{result_edit, scan_story, FieldKind};
use crate::page_setup::{children, on};
use crate::reader::{attr, next, xml_err, xml_reader, Ns};
use crate::types::{DocxError, EditOptions, ProtectionKind};
use crate::DocxDocument;
use bitefoundry_opc::{
    parse_relationships, rels_path_for, remove_content_type_override, remove_relationship_by_id,
    resolve_rel_target, strip_utf8_bom, OpcError, OpcPackage, PackagePatch,
};
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::NsReader;
use quick_xml::XmlVersion;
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
    /// Custom XML data parts with their properties; content controls bound to them keep the
    /// text they show. Off by default.
    pub remove_custom_xml: bool,
    /// Printer settings parts. Off by default.
    pub remove_printer_settings: bool,
    /// The glossary document (building blocks, AutoText) with the parts only it uses. Off by
    /// default.
    pub remove_glossary: bool,
    /// ActiveX controls: their parts and the `<w:control>` elements that refer to them. Off by
    /// default.
    pub remove_active_x: bool,
    /// The settings part's relationship to the attached template (never fetched) and its
    /// `<w:attachedTemplate>`. Off by default.
    pub remove_attached_template: bool,
    /// Document properties inside embedded Office packages. A signed one is refused unless
    /// `strip_signatures`; an embedded object that is not a ZIP package is left as it is. Off by
    /// default.
    pub remove_embedded_properties: bool,
    /// Empties the cached results of the fields that show document properties (`AUTHOR`,
    /// `TITLE`, `DOCPROPERTY`, `FILENAME`, ...) in the body, headers and footers. Off by default.
    pub clear_property_field_caches: bool,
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
            remove_custom_xml: false,
            remove_printer_settings: false,
            remove_glossary: false,
            remove_active_x: false,
            remove_attached_template: false,
            remove_embedded_properties: false,
            clear_property_field_caches: false,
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
/// (accepting revisions, removing hidden text, emptying field results), which cannot be recorded
/// as tracked changes.
fn check_protection(doc: &DocxDocument, opts: &SanitizeOptions) -> Result<(), DocxError> {
    let active = |p: &&crate::types::DocumentProtection| p.enforced && !opts.force_unprotect;
    let Some(p) = doc.protection().filter(active) else {
        return Ok(());
    };
    let text = opts.accept_revisions
        || opts.remove_hidden_text
        || opts.remove_web_hidden
        || opts.clear_property_field_caches;
    let parts = [
        opts.remove_properties,
        opts.remove_thumbnail,
        opts.remove_rsids,
        opts.remove_custom_xml,
        opts.remove_printer_settings,
        opts.remove_glossary,
        opts.remove_active_x,
        opts.remove_attached_template,
        opts.remove_embedded_properties,
    ];
    let beyond_comments = text || parts.contains(&true);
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
    job.drop_related("", &metadata, false)?;
    let wanted = [
        (opts.remove_custom_xml, "/customXml"),
        (opts.remove_glossary, "/glossaryDocument"),
        (opts.remove_active_x, "/control"),
        (opts.remove_printer_settings, "/printerSettings"),
    ];
    let kinds: Vec<&str> = wanted.iter().filter(|w| w.0).map(|w| w.1).collect();
    job.drop_related(main, &kinds, false)?;
    for settings in job.related(main, &["/settings"])? {
        if opts.remove_printer_settings {
            job.drop_related(&settings, &["/printerSettings"], false)?;
        }
        if opts.remove_attached_template {
            // the template is never fetched: its relationship is external
            job.drop_related(&settings, &["/attachedTemplate"], true)?;
        }
    }
    if opts.remove_embedded_properties {
        job.embedded_properties()?;
    }

    let styles = match job.related(main, &["/styles"])?.first() {
        Some(part) if opts.remove_hidden_text || opts.remove_web_hidden => {
            parse_styles(&doc.package.read_part_xml_utf8(part)?, part)?
        }
        _ => HiddenStyles::default(),
    };
    job.story(main, Some(("body", "/body")), &styles)?;
    let stories: [(&[&str], _); 3] = [
        (&["/header"], Some(("hdr", "/hdr"))),
        (&["/footer"], Some(("ftr", "/ftr"))),
        (&["/footnotes", "/endnotes"], None),
    ];
    for (kinds, root) in stories {
        for part in job.related(main, kinds)? {
            job.story(&part, root, &styles)?;
        }
    }

    let mut plain = vec!["/styles", "/numbering", "/settings"];
    if opts.remove_comments {
        for part in job.related(main, &["/comments"])? {
            let kids = children(&doc.package.read_part_xml_utf8(&part)?, &part)?;
            job.outcome.removed_comments += kids.iter().filter(|k| k.name == "comment").count();
        }
        job.drop_related(main, &COMMENT_PARTS, false)?;
    } else {
        plain.push("/comments");
    }
    if opts.remove_rsids {
        for part in job.related(main, &plain)? {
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
/// A relationships part and the `(relationship id, part)` pairs picked from it; the part is
/// `None` for an external relationship.
type Rels = (String, Vec<(String, Option<String>)>);
/// Every relationship type.
const ANY: [&str; 1] = [""];

/// The package entry named `part`, compared ASCII case-insensitively as OPC part names are.
fn entry<'a>(package: &'a OpcPackage, part: &str) -> Option<&'a str> {
    package.find_part_ci(part)
}

/// `s` without `suffix`, compared ASCII case-insensitively.
fn strip_suffix_ci<'s>(s: &'s str, suffix: &str) -> Option<&'s str> {
    let at = s.len().checked_sub(suffix.len())?;
    let tail = s.get(at..)?;
    tail.eq_ignore_ascii_case(suffix).then(|| &s[..at])
}

fn is_rels(name: &str) -> bool {
    strip_suffix_ci(name, ".rels").is_some()
}

/// The part a relationships part belongs to: `word/_rels/document.xml.rels` gives
/// `word/document.xml`, `_rels/.rels` gives `""`, the package.
fn rels_source(rels: &str) -> String {
    let (dir, file) = rels.rsplit_once('/').unwrap_or(("", rels));
    let dir = strip_suffix_ci(dir, "_rels").map_or(dir, |d| d.trim_end_matches('/'));
    let file = strip_suffix_ci(file, ".rels").unwrap_or(file);
    match dir {
        "" => file.to_string(),
        dir => format!("{dir}/{file}"),
    }
}

struct Job<'a> {
    doc: &'a DocxDocument,
    opts: &'a SanitizeOptions,
    patch: PackagePatch,
    types: Vec<u8>,
    outcome: SanitizeOutcome,
}

impl Job<'_> {
    /// `part` as the job has left it so far: `None` once dropped (or never there).
    fn read(&self, part: &str) -> Result<Option<Vec<u8>>, DocxError> {
        let Some(name) = entry(&self.doc.package, part) else {
            return Ok(None);
        };
        if self.patch.removed.contains(name) {
            return Ok(None);
        }
        match self.patch.modified.get(name) {
            Some(bytes) => Ok(Some(bytes.clone())),
            None => Ok(Some(self.doc.package.read_part(name)?)),
        }
    }

    /// `(relationship id, part)` of every relationship of `source` whose type ends with one of
    /// `kinds`, external ones only with `external`, and the relationships part they are in.
    fn relationships(
        &self,
        source: &str,
        kinds: &[&str],
        external: bool,
    ) -> Result<Option<Rels>, DocxError> {
        let rels_part = rels_path_for(source);
        let Some(rels_part) = entry(&self.doc.package, &rels_part) else {
            return Ok(None);
        };
        let Some(bytes) = self.read(rels_part)? else {
            return Ok(None);
        };
        let mut found = Vec::new();
        for rel in parse_relationships(rels_part, &bytes)? {
            if !kinds.iter().any(|kind| rel.rel_type.ends_with(kind)) {
                continue;
            }
            match rel.is_external() {
                true if external => found.push((rel.id, None)),
                true => {}
                false => found.push((rel.id, Some(resolve_rel_target(source, &rel.target)?))),
            }
        }
        Ok(Some((rels_part.to_string(), found)))
    }

    /// The parts `source` relates to by one of `kinds` that are still there, each once.
    fn related(&self, source: &str, kinds: &[&str]) -> Result<Vec<String>, DocxError> {
        let mut parts = Vec::<String>::new();
        if let Some((_, rels)) = self.relationships(source, kinds, false)? {
            for part in rels.into_iter().filter_map(|r| r.1) {
                let name = entry(&self.doc.package, &part);
                match name.filter(|n| !self.patch.removed.contains(*n)) {
                    Some(name) if !parts.iter().any(|p| p == name) => parts.push(name.to_string()),
                    _ => {}
                }
            }
        }
        Ok(parts)
    }

    /// Whether a relationships part still there relates to `name`.
    fn referenced(&self, name: &str) -> Result<bool, DocxError> {
        for rels in self.doc.package.entry_names().iter().filter(|n| is_rels(n)) {
            let Some(bytes) = self.read(rels)? else {
                continue;
            };
            let source = rels_source(rels);
            for rel in parse_relationships(rels, &bytes)? {
                let target = resolve_rel_target(&source, &rel.target);
                if !rel.is_external() && target.is_ok_and(|t| t.eq_ignore_ascii_case(name)) {
                    return Ok(true);
                }
            }
        }
        Ok(false)
    }

    /// Drops the relationships of `source` (`""` for the package) whose type ends with one of
    /// `kinds` (external ones too with `external`), the elements of `source` that refer to
    /// them, and each part they lead to with its relationships part and content type override,
    /// as well as the parts only it relates to. A part another relationship still leads to stays.
    fn drop_related(
        &mut self,
        source: &str,
        kinds: &[&str],
        external: bool,
    ) -> Result<(), DocxError> {
        if kinds.is_empty() {
            return Ok(());
        }
        let Some((rels_part, doomed)) = self.relationships(source, kinds, external)? else {
            return Ok(());
        };
        if doomed.is_empty() {
            return Ok(());
        }
        let mut rels_xml = self.read(&rels_part)?.unwrap_or_default();
        let (mut ids, mut queue) = (HashSet::new(), Vec::new());
        for (id, part) in doomed {
            if let Some(cut) = remove_relationship_by_id(&rels_xml, &id)? {
                rels_xml = cut;
            }
            ids.insert(id);
            queue.extend(part);
        }
        self.patch.replace(rels_part, rels_xml);
        if !source.is_empty() {
            self.cut_refs(source, &ids)?;
        }
        let mut next = 0;
        while let Some(part) = queue.get(next).cloned() {
            next += 1;
            let Some(name) = entry(&self.doc.package, &part).map(str::to_string) else {
                continue;
            };
            if self.patch.removed.contains(&name) || self.referenced(&name)? {
                continue;
            }
            if let Some((rels, owned)) = self.relationships(&name, &ANY, false)? {
                queue.extend(owned.into_iter().filter_map(|o| o.1));
                self.patch.remove(rels);
            }
            if let Some(cut) = remove_content_type_override(&self.types, &name)? {
                self.types = cut;
            }
            self.patch.remove(name.clone());
            if !self.outcome.removed_parts.contains(&name) {
                self.outcome.removed_parts.push(name);
            }
        }
        Ok(())
    }

    /// Stages `part` without the elements that refer to one of the relationships `ids`.
    fn cut_refs(&mut self, part: &str, ids: &HashSet<String>) -> Result<(), DocxError> {
        let Some(bytes) = self.read(part)? else {
            return Ok(());
        };
        let (body, bom) = strip_utf8_bom(&bytes);
        let xml = std::str::from_utf8(body).map_err(|e| xml_err(part, e))?;
        let refers = |_: Ns, e: &BytesStart, reader: &NsReader<&[u8]>| {
            e.attributes().flatten().any(|a| {
                let ns = reader.resolver().resolve_attribute(a.key).0;
                let value = a.normalized_value(XmlVersion::Implicit1_0);
                ns == ResolveResult::Bound(Namespace(REL))
                    && value.is_ok_and(|v| ids.contains(v.as_ref()))
            })
        };
        let cut = cut_elements(xml, part, refers)?;
        if cut != xml {
            let name = entry(&self.doc.package, part).unwrap_or(part).to_string();
            self.patch
                .replace(name, [&bytes[..bom], cut.as_bytes()].concat());
        }
        Ok(())
    }

    /// Takes the document properties out of every embedded OOXML package (`package` and
    /// `oleObject` relationships of any part). An embedded object that is not a ZIP package is
    /// left as it is; a signed one is refused unless signatures are stripped.
    fn embedded_properties(&mut self) -> Result<(), DocxError> {
        let package = &self.doc.package;
        let mut embedded = Vec::<String>::new();
        for rels in package.entry_names().iter().filter(|n| is_rels(n)) {
            let source = rels_source(rels);
            for (_, part) in self
                .relationships(&source, &["/package", "/oleObject"], false)?
                .map(|r| r.1)
                .unwrap_or_default()
            {
                let name = part.as_deref().and_then(|p| entry(package, p));
                if let Some(name) = name.filter(|n| !embedded.iter().any(|e| e == n)) {
                    embedded.push(name.to_string());
                }
            }
        }
        for name in embedded {
            let Some(bytes) = self.read(&name)? else {
                continue;
            };
            if !bytes.starts_with(b"PK\x03\x04") {
                continue;
            }
            let inner = OpcPackage::from_bytes(bytes, package.config())?;
            let Some(mut patch) = properties_patch(&inner)? else {
                continue;
            };
            if let Some(why) = inner.is_digitally_signed()? {
                if !self.opts.strip_signatures {
                    let why = format!("embedded package {name}: {why}");
                    return Err(DocxError::Opc(OpcError::DigitallySigned(why)));
                }
                patch.strip_signatures();
            }
            self.patch
                .replace(name, inner.save_patched_to_bytes(&patch)?);
        }
        Ok(())
    }

    /// Stages `part` as `scrub` leaves it, then without revision save ids when those are to go.
    /// A leading byte order mark is kept; an unchanged or dropped part is not staged.
    fn rewrite(
        &mut self,
        part: &str,
        scrub: impl FnOnce(String, &mut SanitizeOutcome) -> Result<String, DocxError>,
    ) -> Result<(), DocxError> {
        let Some(bytes) = self.read(part)? else {
            return Ok(());
        };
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

    /// One story: revisions accepted, then property field results emptied (in the body, a
    /// header or a footer, whose root element and path `root` gives), data bindings to removed
    /// custom XML cut, then comment markers and hidden text cut.
    fn story(
        &mut self,
        part: &str,
        root: Option<(&'static str, &'static str)>,
        styles: &HiddenStyles,
    ) -> Result<(), DocxError> {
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
            if let (true, Some((root, prefix))) = (opts.clear_property_field_caches, root) {
                xml = clear_property_fields(&xml, part, root, prefix)?;
            }
            if opts.remove_custom_xml && xml.contains("dataBinding") {
                // the controls keep the text they show, no longer bound to a removed store
                let binding = |ns, e: &BytesStart, _: &NsReader<&[u8]>| {
                    ns == Ns::W && e.local_name().as_ref() == "dataBinding"
                };
                xml = cut_elements(&xml, part, binding)?;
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

/// `xml` without each element (and its content) that `doomed` picks.
fn cut_elements(
    xml: &str,
    part: &str,
    mut doomed: impl FnMut(Ns, &BytesStart, &NsReader<&[u8]>) -> bool,
) -> Result<String, DocxError> {
    let (mut reader, mut cuts) = (xml_reader(xml), Vec::<Cut>::new());
    // the element being cut: where it starts and its depth
    let (mut depth, mut open) = (0usize, None);
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(event, Event::Empty(_));
                match (open.is_none() && doomed(ns, e, &reader), empty) {
                    (true, true) => cuts.push((start..end, String::new())),
                    (true, false) => open = Some((start, depth)),
                    _ => {}
                }
                depth += usize::from(!empty);
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if let Some((from, _)) = open.filter(|o| o.1 == depth) {
                    cuts.push((from..end, String::new()));
                    open = None;
                }
            }
            Event::Eof => return Ok(splice(xml, cuts)),
            _ => {}
        }
    }
}

/// The patch that drops the document properties of `package`; `None` when it has none.
fn properties_patch(package: &OpcPackage) -> Result<Option<PackagePatch>, DocxError> {
    let (Some(rels), Some(ct)) = (
        package.find_part_ci("_rels/.rels"),
        package.find_part_ci(CONTENT_TYPES),
    ) else {
        return Ok(None);
    };
    let mut rels_xml = package.read_part(rels)?;
    let mut types = package.read_part(ct)?;
    let mut patch = PackagePatch::default();
    for rel in parse_relationships(rels, &rels_xml.clone())? {
        if rel.is_external() || !PROPERTIES.iter().any(|kind| rel.rel_type.ends_with(kind)) {
            continue;
        }
        if let Some(cut) = remove_relationship_by_id(&rels_xml, &rel.id)? {
            rels_xml = cut;
        }
        let part = resolve_rel_target("", &rel.target)?;
        if let Some(cut) = remove_content_type_override(&types, &part)? {
            types = cut;
        }
        if let Some(name) = package.find_part_ci(&part) {
            patch.remove(name);
        }
    }
    if patch.removed.is_empty() {
        return Ok(None);
    }
    patch.replace(rels, rels_xml);
    patch.replace(ct, types);
    Ok(Some(patch))
}

/// Keywords of the fields whose result shows a document property or the file's identity.
const PROPERTY_FIELDS: [&str; 18] = [
    "AUTHOR",
    "COMMENTS",
    "CREATEDATE",
    "DOCPROPERTY",
    "EDITTIME",
    "FILENAME",
    "INFO",
    "KEYWORDS",
    "LASTSAVEDBY",
    "PRINTDATE",
    "REVNUM",
    "SAVEDATE",
    "SUBJECT",
    "TEMPLATE",
    "TITLE",
    "USERADDRESS",
    "USERINITIALS",
    "USERNAME",
];

/// `xml` with the cached result of every property field emptied (a field inside one already
/// emptied goes with it).
fn clear_property_fields(
    xml: &str,
    part: &str,
    root: &'static str,
    prefix: &'static str,
) -> Result<String, DocxError> {
    if !xml.contains("instr") {
        return Ok(xml.to_string());
    }
    let scan = scan_story(part, xml, root, prefix)?;
    let (mut edits, mut done) = (Vec::new(), Vec::new());
    for field in &scan.fields {
        let FieldKind::Other(keyword) = &field.kind else {
            continue;
        };
        if !PROPERTY_FIELDS.contains(&keyword.as_str())
            || field.result.is_empty()
            || field.is_contained(&scan, &done)
        {
            continue;
        }
        edits.push(result_edit(xml, &scan, field, "")?);
        done.push(field.span(&scan));
    }
    Ok(splice(xml, edits))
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
