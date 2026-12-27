//! Structural check of raw package bytes. It runs before any format loader, so a file that does not
//! open still gives a list of what is wrong with it.

use crate::raw::{check_xml, is_main_rel, xml_attributes};
use crate::rels_audit::part_key;
use crate::{
    parse_relationships, rels_path_for, resolve_rel_target, OpcConfig, OpcError, OpcPackage,
    RelationshipIssueKind,
};
use std::collections::HashSet;

/// One thing wrong with a package.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ValidationIssue {
    /// The part to look at; empty when the whole file is meant.
    pub part: String,
    /// A stable identifier such as `malformed_xml`.
    pub code: String,
    pub message: String,
}

/// The result of [`validate_package`] or of a format crate's `validate`.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ValidationReport {
    /// Whether `errors` is empty.
    pub valid: bool,
    pub errors: Vec<ValidationIssue>,
}

impl ValidationReport {
    pub fn push(&mut self, part: &str, code: &str, message: impl Into<String>) {
        self.valid = false;
        self.errors.push(ValidationIssue {
            part: part.into(),
            code: code.into(),
            message: message.into(),
        });
    }

    fn push_error(&mut self, part: &str, error: &OpcError) {
        let code = match error {
            OpcError::Io { .. } | OpcError::Zip(_) => "invalid_zip",
            OpcError::UnsupportedOle2Container => "unsupported_container",
            OpcError::UnsafeEntryPath(_) => "unsafe_part_name",
            OpcError::DuplicatePart(_) => "duplicate_part",
            OpcError::CompressedBudgetExceeded { .. } | OpcError::UnpackedBudgetExceeded { .. } => {
                "size_limit"
            }
            OpcError::DtdForbidden(_) => "doctype",
            _ => "malformed_xml",
        };
        self.push(part, code, error.to_string());
    }
}

/// Checks the ZIP container, that every `.xml` and `.rels` part is well-formed, that
/// `[Content_Types].xml` covers every part, and the relationships as
/// [`OpcPackage::audit_relationships`] does.
pub fn validate_package(bytes: &[u8]) -> ValidationReport {
    check(bytes).0
}

/// [`validate_package`], then `check_format` on the opened package and its main part, which the
/// root `officeDocument` relationship has to lead to and `root_xpath` has to match.
pub fn validate_package_with(
    bytes: &[u8],
    root_xpath: &str,
    check_format: impl FnOnce(&OpcPackage, &str, &mut ValidationReport),
) -> ValidationReport {
    let (mut report, package) = check(bytes);
    if let Some(package) = package {
        match main_part(&package) {
            Some(main) => {
                if !has_root(&package, &main, root_xpath) {
                    let why = format!("the main part is not a {root_xpath}");
                    report.push(&main, "wrong_main_part", why);
                }
                check_format(&package, &main, &mut report)
            }
            None => {
                let why = "no readable officeDocument relationship leads to a main part";
                report.push("_rels/.rels", "missing_main_part", why);
            }
        }
    }
    report
}

fn check(bytes: &[u8]) -> (ValidationReport, Option<OpcPackage>) {
    let mut report = ValidationReport {
        valid: true,
        errors: Vec::new(),
    };
    let package = match OpcPackage::from_bytes(bytes.to_vec(), OpcConfig::default()) {
        Ok(package) => package,
        Err(e) => {
            report.push_error("", &e);
            return (report, None);
        }
    };
    let mut malformed = HashSet::new();
    for part in package.entry_names() {
        if !is_checked(part) {
            continue;
        }
        let checked = (package.read_part(part)).and_then(|xml| check_xml(part, &utf8(xml)));
        if let Err(e) = checked {
            report.push_error(part, &e);
            malformed.insert(part.clone());
        }
    }
    content_types(&package, &malformed, &mut report);
    match package.audit_except(&malformed) {
        Ok(issues) => {
            for issue in issues {
                let part = match issue.kind {
                    RelationshipIssueKind::UndeclaredRelRef => &issue.source_part,
                    _ => &issue.rels_part,
                };
                report.push(part, issue.kind.as_str(), issue.to_string());
            }
        }
        Err(e) => {
            let part = match &e {
                OpcError::Xml { part, .. } => part.as_str(),
                _ => "",
            };
            report.push_error(part, &e);
        }
    }
    (report, Some(package))
}

/// Whether `part` has to be well-formed XML.
fn is_checked(part: &str) -> bool {
    let lower = part.to_ascii_lowercase();
    lower.ends_with(".xml") || lower.ends_with(".rels")
}

/// Whether `xpath` (`/p:sld`) names the root element of `part`, by namespace and local name.
/// True as well for a malformed part, which [`validate_package`] reports already.
pub fn has_root(package: &OpcPackage, part: &str, xpath: &str) -> bool {
    let xml = package.read_part(part);
    let root = xml.and_then(|xml| xml_attributes(part, &utf8(xml), xpath, &[]));
    root.map_or(is_checked(part), |root| !root.is_empty())
}

/// Custom XML may be stored as UTF-16, which is well-formed too.
fn utf8(xml: Vec<u8>) -> Vec<u8> {
    let unit: fn([u8; 2]) -> u16 = match xml.get(..2) {
        Some([0xFF, 0xFE]) => u16::from_le_bytes,
        Some([0xFE, 0xFF]) => u16::from_be_bytes,
        _ => return xml,
    };
    let units = xml[2..]
        .chunks(2)
        .map(|c| unit([c[0], *c.get(1).unwrap_or(&0)]));
    let text: Result<String, _> = char::decode_utf16(units).collect();
    text.map_or(xml, String::into_bytes)
}

fn main_part(package: &OpcPackage) -> Option<String> {
    let rels = relationships(package, "");
    let target = &rels.iter().find(|r| is_main_rel(r))?.target;
    let part = resolve_rel_target("", target).ok()?;
    package.find_part_ci(&part).map(str::to_owned)
}

fn relationships(package: &OpcPackage, source: &str) -> Vec<crate::Relationship> {
    let part = package.find_part_ci(&rels_path_for(source));
    part.and_then(|p| parse_relationships(p, &package.read_part(p).ok()?).ok())
        .unwrap_or_default()
}

/// The last segment of the type and the existing part of the internal relationship `id` of
/// `source`.
pub fn rel_target(package: &OpcPackage, source: &str, id: &str) -> Option<(String, String)> {
    let rels = relationships(package, source);
    let rel = rels.iter().find(|r| r.id == id && !r.is_external())?;
    let part = resolve_rel_target(source, &rel.target).ok()?;
    let kind = rel.rel_type.rsplit('/').next()?.to_owned();
    Some((kind, package.find_part_ci(&part)?.to_owned()))
}

fn content_types(package: &OpcPackage, malformed: &HashSet<String>, report: &mut ValidationReport) {
    const PART: &str = "[Content_Types].xml";
    let Some(types) = package.find_part_ci(PART) else {
        report.push(
            PART,
            "missing_content_types",
            "the package has no such part",
        );
        return;
    };
    if malformed.contains(types) {
        return;
    }
    let values = |path: &str, name: &str| -> Result<HashSet<String>, OpcError> {
        let rows = xml_attributes(
            types,
            &package.read_part(types)?,
            path,
            &[name, "ContentType"],
        )?;
        let typed = rows
            .into_iter()
            .filter(|r| r[1].as_deref().is_some_and(|t| !t.is_empty()));
        let names = typed.filter_map(|mut r| r[0].take());
        Ok(names.map(|n| part_key(n.trim_start_matches('/'))).collect())
    };
    let (Ok(parts), Ok(extensions)) = (
        values("/Types/Override", "PartName"),
        values("/Types/Default", "Extension"),
    ) else {
        return;
    };
    for part in package.entry_names() {
        let lower = part_key(part);
        let file = lower.rsplit('/').next().unwrap_or_default();
        let extension = file.rsplit_once('.').map(|(_, ext)| ext);
        let covered = parts.contains(&lower) || extension.is_some_and(|e| extensions.contains(e));
        // a folder entry of the ZIP is no part
        if !covered && !lower.ends_with('/') && part != types {
            let why = "neither an Override nor a Default gives its content type";
            report.push(part, "missing_content_type", why);
        }
    }
}
