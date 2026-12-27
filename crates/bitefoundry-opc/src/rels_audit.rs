//! Read-only check of the package's relationships: every internal target exists, ids are unique
//! in their `.rels` part, and every `r:id`, `r:embed` and `r:link` names a declared id.

use crate::{
    attr_text, is_external, is_xml_part, parse_relationships, rels_path_for, resolve_rel_target,
    xml_error, OpcError, OpcPackage,
};
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::NsReader;
use std::collections::{BTreeSet, HashMap, HashSet};
use std::fmt;

const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/// The same namespace in ISO/IEC 29500 Strict documents.
const STRICT_REL_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";

/// What is wrong with a relationship or a reference to one.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum RelationshipIssueKind {
    /// Two relationships of one `.rels` part have the same `Id`.
    DuplicateRelId,
    /// An internal relationship points to a part the package does not have, or has no `Target`.
    MissingTargetPart,
    /// An `r:id`, `r:embed` or `r:link` names an id its part's `.rels` does not declare.
    UndeclaredRelRef,
}

impl RelationshipIssueKind {
    /// `duplicate_rel_id`, `missing_target_part` or `undeclared_rel_ref`.
    pub fn as_str(self) -> &'static str {
        match self {
            Self::DuplicateRelId => "duplicate_rel_id",
            Self::MissingTargetPart => "missing_target_part",
            Self::UndeclaredRelRef => "undeclared_rel_ref",
        }
    }
}

/// One finding of [`OpcPackage::audit_relationships`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RelationshipIssue {
    pub kind: RelationshipIssueKind,
    /// The part that owns the relationship or holds the reference; empty for the package root.
    pub source_part: String,
    /// The `.rels` part of `source_part`, whether or not the package has it.
    pub rels_part: String,
    pub rel_id: String,
    /// `Target` as written, empty when the relationship has none; `None` for an undeclared
    /// reference.
    pub target: Option<String>,
    /// Qualified name of the referring attribute (`r:embed`), for an undeclared reference.
    pub attribute: Option<String>,
}

impl fmt::Display for RelationshipIssue {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let (rels, id) = (&self.rels_part, &self.rel_id);
        match self.kind {
            RelationshipIssueKind::DuplicateRelId => {
                write!(
                    f,
                    "{rels}: relationship id {id:?} is declared more than once"
                )
            }
            RelationshipIssueKind::MissingTargetPart => write!(
                f,
                "{rels}: relationship {id:?} points to {:?}, which is not in the package",
                self.target.as_deref().unwrap_or_default()
            ),
            RelationshipIssueKind::UndeclaredRelRef => write!(
                f,
                "{}: {}={id:?} is not declared in {rels}",
                self.source_part,
                self.attribute.as_deref().unwrap_or("r:id")
            ),
        }
    }
}

/// Part names compare ASCII case-insensitively, and a target may percent-encode what the ZIP
/// entry name spells out (or the other way round).
pub(crate) fn part_key(name: &str) -> String {
    let (bytes, mut out, mut i) = (name.as_bytes(), Vec::new(), 0);
    while i < bytes.len() {
        let hex = bytes.get(i + 1..i + 3).filter(|_| bytes[i] == b'%');
        let code = hex
            .and_then(|h| std::str::from_utf8(h).ok())
            .and_then(|h| u8::from_str_radix(h, 16).ok());
        out.push(code.unwrap_or(bytes[i]));
        i += if code.is_some() { 3 } else { 1 };
    }
    String::from_utf8_lossy(&out).to_ascii_lowercase()
}

/// The part a `.rels` entry belongs to (`""` for the package root), whatever its case;
/// `None` for any other entry.
fn owner(name: &str) -> Option<String> {
    let (dir, file) = name.rsplit_once('/')?;
    let cut = file.len().checked_sub(".rels".len())?;
    let (parent, folder) = dir.rsplit_once('/').unwrap_or(("", dir));
    let is_rels = file.get(cut..)?.eq_ignore_ascii_case(".rels");
    (is_rels && folder.eq_ignore_ascii_case("_rels")).then(|| match parent {
        "" => file[..cut].to_string(),
        _ => format!("{parent}/{}", &file[..cut]),
    })
}

impl OpcPackage {
    /// Checks every `.rels` part (unique ids, internal targets present) and every XML part
    /// (each non-empty `r:id`, `r:embed` and `r:link` declared), without opening the document the
    /// package holds. An external relationship counts as declared and its target is not looked
    /// up; an empty `r:id=""`, as PowerPoint's built-in actions have, refers to nothing. An
    /// undeclared id is reported once per part. Fails only on a part that is not well-formed;
    /// legacy VML, which Office itself writes with unclosed HTML tags, is read past such faults.
    pub fn audit_relationships(&self) -> Result<Vec<RelationshipIssue>, OpcError> {
        self.audit_except(&HashSet::new())
    }

    /// The audit without what only the `unreadable` parts could tell.
    pub(crate) fn audit_except(
        &self,
        unreadable: &HashSet<String>,
    ) -> Result<Vec<RelationshipIssue>, OpcError> {
        let names = self.entry_names();
        let parts: HashSet<String> = names.iter().map(|n| part_key(n)).collect();
        let mut declared: HashMap<String, HashSet<String>> = HashMap::new();
        let (mut issues, mut unknown) = (Vec::new(), HashSet::new());
        for rels_part in names {
            let Some(source) = owner(rels_part) else {
                continue;
            };
            if unreadable.contains(rels_part) {
                unknown.insert(part_key(&source));
                continue;
            }
            let ids = declared.entry(part_key(&source)).or_default();
            for rel in parse_relationships(rels_part, &self.read_part(rels_part)?)? {
                let issue = |kind| RelationshipIssue {
                    kind,
                    source_part: source.clone(),
                    rels_part: rels_part.clone(),
                    rel_id: rel.id.clone(),
                    target: Some(rel.target.clone()),
                    attribute: None,
                };
                if !ids.insert(rel.id.clone()) {
                    issues.push(issue(RelationshipIssueKind::DuplicateRelId));
                }
                // a bare `#fragment` is a place in the source part itself
                if is_external(&rel) || rel.target.starts_with('#') {
                    continue;
                }
                let target = rel.target.split('#').next().unwrap_or_default();
                let found = !target.is_empty()
                    && resolve_rel_target(&source, target)
                        .is_ok_and(|part| parts.contains(&part_key(&part)));
                if !found {
                    issues.push(issue(RelationshipIssueKind::MissingTargetPart));
                }
            }
        }
        for part in names {
            let skip = unreadable.contains(part) || unknown.contains(&part_key(part));
            if skip || !is_xml_part(part) || owner(part).is_some() {
                continue;
            }
            let none = HashSet::new();
            let ids = declared.get(&part_key(part)).unwrap_or(&none);
            for (rel_id, attribute) in undeclared(part, &self.read_part(part)?, ids)? {
                issues.push(RelationshipIssue {
                    kind: RelationshipIssueKind::UndeclaredRelRef,
                    source_part: part.clone(),
                    rels_part: rels_path_for(part),
                    rel_id,
                    target: None,
                    attribute: Some(attribute),
                });
            }
        }
        Ok(issues)
    }
}

/// The ids `xml` refers to that `ids` lacks, each with the first attribute naming it.
fn undeclared(
    part: &str,
    xml: &[u8],
    ids: &HashSet<String>,
) -> Result<Vec<(String, String)>, OpcError> {
    let has = |needle: &str| xml.windows(needle.len()).any(|w| w == needle.as_bytes());
    if !["r:id", "r:embed", "r:link", REL_NS, STRICT_REL_NS]
        .iter()
        .any(|n| has(n))
    {
        return Ok(Vec::new());
    }
    let vml = part.to_ascii_lowercase().ends_with(".vml");
    let mut reader = NsReader::from_reader(xml);
    if vml {
        // Office itself writes legacy VML that is not well-formed XML (`<br>`)
        let config = reader.config_mut();
        config.check_end_names = false;
        config.allow_unmatched_ends = true;
        config.allow_dangling_amp = true;
    }
    let (mut seen, mut found) = (BTreeSet::new(), Vec::new());
    loop {
        let event = match reader.read_event() {
            Ok(event) => event,
            // after a fault it cannot read past, the reader gives `Eof`
            Err(_) if vml => continue,
            Err(err) => return Err(xml_error(part, err)),
        };
        let (Event::Start(e) | Event::Empty(e)) = &event else {
            match event {
                Event::DocType(_) => return Err(OpcError::DtdForbidden(part.into())),
                Event::Eof => return Ok(found),
                _ => continue,
            }
        };
        let mut attributes = e.attributes();
        if vml {
            attributes = e.html_attributes();
        }
        for attr in attributes {
            let attr = match attr {
                Ok(attr) => attr,
                Err(_) if vml => continue,
                Err(err) => return Err(xml_error(part, err)),
            };
            if !matches!(attr.key.local_name().as_ref(), "id" | "embed" | "link") {
                continue;
            }
            let relational = match reader.resolver().resolve_attribute(attr.key).0 {
                ResolveResult::Bound(Namespace(ns)) => ns == REL_NS || ns == STRICT_REL_NS,
                ResolveResult::Unknown(_) => attr.key.as_ref().starts_with("r:"),
                ResolveResult::Unbound => false,
            };
            if !relational {
                continue;
            }
            let id = attr_text(part, &attr)?;
            if !id.is_empty() && !ids.contains(&id) && seen.insert(id.clone()) {
                found.push((id, attr.key.as_ref().to_string()));
            }
        }
    }
}
