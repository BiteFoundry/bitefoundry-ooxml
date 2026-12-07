//! Per-record mail merge: {{key}} placeholders (across split runs) and MERGEFIELD results are
//! replaced in the main part and in every distinct header and footer part the sections refer
//! to. Everything is checked before anything is written; only the replaced spans change, and
//! parts with nothing to replace are copied as they are.

use crate::fields::{evaluate_date, run_xml, scan_story, stories, switch_arg, tokenize};
use crate::fields::{FieldKind, ParaScan, RawField, StoryScan};
use crate::fill::{illegal_xml_char, same_file};
use crate::types::{DocxError, EditOptions};
use crate::DocxDocument;
use bitefoundry_opc::{xml_escape_text, PackagePatch};
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;
use std::path::Path;

type Vars = BTreeMap<String, String>;
type Edit = (Range<usize>, String);

const SEPARATE: &str = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;

/// How one record is merged.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct MergeOptions {
    /// Refuse the record (writing nothing) when a {{key}} or MERGEFIELD in the document has no
    /// value in it. When false, such a MERGEFIELD result is emptied, so no earlier record's
    /// value stays behind, and such a {{key}} is left as it is.
    pub strict_missing: bool,
    /// A timestamp (as [`crate::fields::evaluate_date`] takes it) to set every DATE field's
    /// result to.
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub eval_date_utc: Option<String>,
    /// Protection and signature handling, as for edits.
    pub edit: EditOptions,
}

impl Default for MergeOptions {
    fn default() -> Self {
        Self {
            strict_missing: true,
            eval_date_utc: None,
            edit: EditOptions::default(),
        }
    }
}

/// What one merge replaced.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct MergeOutcome {
    pub placeholder_replacements: usize,
    pub mergefield_replacements: usize,
    pub date_updates: usize,
    /// Story parts that changed, the main part first.
    pub touched_parts: Vec<String>,
}

pub(crate) fn merge_bytes(
    doc: &DocxDocument,
    vars: &Vars,
    opts: &MergeOptions,
) -> Result<(Vec<u8>, MergeOutcome), DocxError> {
    let (patch, outcome) = build_patch(doc, vars, opts)?;
    Ok((doc.package.save_patched_to_bytes(&patch)?, outcome))
}

pub(crate) fn merge_save(
    doc: &DocxDocument,
    dst: &Path,
    vars: &Vars,
    opts: &MergeOptions,
) -> Result<MergeOutcome, DocxError> {
    let source = doc.source_path.as_deref();
    if source.is_some_and(|src| same_file(src, dst)) {
        return Err(DocxError::SameSourceAndOutput(dst.to_path_buf()));
    }
    let (patch, outcome) = build_patch(doc, vars, opts)?;
    doc.package.save_patched(dst, &patch)?;
    Ok(outcome)
}

fn validate(vars: &Vars) -> Result<(), DocxError> {
    for (key, value) in vars {
        if key.is_empty() || key.contains(['\r', '\n', '\0', '{', '}']) {
            return Err(DocxError::InvalidFillKey(key.clone()));
        }
        if let Some(c) = value.chars().find(illegal_xml_char) {
            let detail = format!("character U+{:04X} is not allowed in XML 1.0", c as u32);
            let key = key.clone();
            return Err(DocxError::InvalidFillValue { key, detail });
        }
    }
    Ok(())
}

fn build_patch(
    doc: &DocxDocument,
    vars: &Vars,
    opts: &MergeOptions,
) -> Result<(PackagePatch, MergeOutcome), DocxError> {
    crate::protection::check_rewrite_allowed(doc.protection(), &opts.edit, "mail merge")?;
    validate(vars)?;
    let mut merge = Merge {
        vars,
        date: opts.eval_date_utc.as_deref(),
        missing: BTreeSet::new(),
        outcome: MergeOutcome::default(),
    };
    let mut patch = PackagePatch::default();
    for (part, root, prefix) in stories(&doc.package, &doc.main_part, &doc.sections) {
        let xml = doc.package.read_part_xml_utf8(&part)?;
        let scan = scan_story(&part, &xml, root, prefix)?;
        let edits = merge.story(&xml, &scan)?;
        if !edits.is_empty() {
            patch.replace(part.as_str(), crate::edit::splice(&xml, edits).into_bytes());
            merge.outcome.touched_parts.push(part);
        }
    }
    if opts.strict_missing && !merge.missing.is_empty() {
        let names: Vec<&str> = merge.missing.iter().map(String::as_str).collect();
        return Err(DocxError::InvalidEdit(format!(
            "the record has no value for: {}; nothing written",
            names.join(", ")
        )));
    }
    if opts.edit.strip_signatures && doc.outline.digitally_signed {
        patch.strip_signatures();
    }
    crate::protection::strip_if_forced(doc, &opts.edit, &mut patch)?;
    Ok((patch, merge.outcome))
}

struct Merge<'a> {
    vars: &'a Vars,
    date: Option<&'a str>,
    /// names the document asks for that the record does not have
    missing: BTreeSet<String>,
    outcome: MergeOutcome,
}

impl Merge<'_> {
    /// A record value by field name: exact, else ignoring ASCII case as Word does.
    fn value(&self, name: &str) -> Option<&str> {
        let found = self.vars.get(name).or_else(|| {
            let same = |(k, _): &(&String, &String)| k.eq_ignore_ascii_case(name);
            self.vars.iter().find(same).map(|(_, v)| v)
        });
        found.map(String::as_str)
    }

    fn story(&mut self, xml: &str, scan: &StoryScan) -> Result<Vec<Edit>, DocxError> {
        let mut edits = Vec::new();
        // spans of the fields given a new result; an outer field comes before those inside it
        let mut patched: Vec<Range<usize>> = Vec::new();
        for field in &scan.fields {
            let span = field.span(scan);
            if patched
                .iter()
                .any(|p| p.start <= span.start && span.end <= p.end)
            {
                continue;
            }
            let value = match (&field.kind, self.date) {
                (FieldKind::MergeField { name, switches }, _) => {
                    match self.value(name).map(str::to_string) {
                        Some(value) => {
                            self.outcome.mergefield_replacements += 1;
                            format_value(&value, switches)
                        }
                        None => {
                            self.missing.insert(name.clone());
                            String::new()
                        }
                    }
                }
                (FieldKind::Date { format }, Some(now)) => {
                    self.outcome.date_updates += 1;
                    evaluate_date(format.as_deref(), now)?
                }
                _ => continue,
            };
            edits.push(result_edit(xml, scan, field, &value)?);
            patched.push(span);
        }
        for para in &scan.paras {
            self.placeholders(xml, para, &patched, &mut edits)?;
        }
        Ok(edits)
    }

    fn placeholders(
        &mut self,
        xml: &str,
        para: &ParaScan,
        patched: &[Range<usize>],
        edits: &mut Vec<Edit>,
    ) -> Result<(), DocxError> {
        let mut preserved = BTreeSet::new();
        for (m, key) in tokens(&para.text) {
            let first = para.chars.partition_point(|c| c.at < m.start);
            let chars = &para.chars[first..para.chars.partition_point(|c| c.at < m.end)];
            let at = chars[0].raw.start;
            if patched.iter().any(|p| p.contains(&at)) {
                continue;
            }
            let Some(value) = self.vars.get(key) else {
                self.missing.insert(key.to_string());
                continue;
            };
            let inside = |mark: &&(usize, String)| m.start < mark.0 && mark.0 < m.end;
            if let Some((_, boundary)) = para.marks.iter().find(inside) {
                return Err(DocxError::TokenCrossesBoundary {
                    token: para.text[m].to_string(),
                    path: para.path.clone(),
                    byte_offset: at,
                    boundary: boundary.clone(),
                });
            }
            for (k, c) in chars.iter().enumerate() {
                let text = if k == 0 {
                    text_xml(value)
                } else {
                    String::new()
                };
                edits.push((c.raw.clone(), text));
                // what is left of every touched <w:t> may now start or end with a space
                let open = &para.nodes[c.node];
                if !xml[open.clone()].contains("xml:space") && preserved.insert(open.start) {
                    let before_close = open.end - 1;
                    let attr = " xml:space=\"preserve\"".to_string();
                    edits.push((before_close..before_close, attr));
                }
            }
            self.outcome.placeholder_replacements += 1;
        }
        Ok(())
    }
}

/// (byte range, key) of every {{key}} in text, left to right.
fn tokens(text: &str) -> Vec<(Range<usize>, &str)> {
    let (mut found, mut from) = (Vec::new(), 0);
    while let Some(start) = text[from..].find("{{").map(|i| i + from) {
        let Some(len) = text[start + 2..].find("}}") else {
            break;
        };
        let key = &text[start + 2..start + 2 + len];
        if key.is_empty() || key.contains(['{', '}', '\r', '\n']) {
            from = start + 1;
        } else {
            found.push((start..start + len + 4, key));
            from = start + len + 4;
        }
    }
    found
}

/// value as the content of a <w:t>: a line feed closes it for a <w:br/>, a tab for a <w:tab/>.
fn text_xml(value: &str) -> String {
    let reopen = |element: &str| format!("</w:t><w:{element}/><w:t xml:space=\"preserve\">");
    xml_escape_text(&value.replace("\r\n", "\n"))
        .replace('\n', &reopen("br"))
        .replace('\t', &reopen("tab"))
}

/// A merge value under the field's \b "before", \f "after" and \* Upper, Lower, FirstCap, Caps
/// switches; an empty value stays empty.
fn format_value(value: &str, switches: &str) -> String {
    if value.is_empty() {
        return String::new();
    }
    let capital = |word: &str| {
        let mut chars = word.chars();
        let first = chars.next().map(|c| c.to_uppercase().to_string());
        first.unwrap_or_default() + chars.as_str()
    };
    let toks = tokenize(switches);
    let mut out = value.to_string();
    for (i, tok) in toks.iter().enumerate() {
        let format = toks.get(i + 1).filter(|_| !tok.quoted && tok.text == "\\*");
        out = match format.map(|t| t.text.to_ascii_lowercase()).as_deref() {
            Some("upper") => out.to_uppercase(),
            Some("lower") => out.to_lowercase(),
            Some("firstcap") => capital(&out),
            Some("caps") => {
                let words: Vec<String> = out.split(' ').map(capital).collect();
                words.join(" ")
            }
            _ => out,
        };
    }
    let (before, after) = (switch_arg(&toks, "\\b"), switch_arg(&toks, "\\f"));
    format!("{}{out}{}", before.unwrap_or(""), after.unwrap_or(""))
}

/// The edit giving field the result value: the content of a simple field, or what lies between
/// the separate and end runs of a complex one. The begin, instruction, separate and end runs
/// stay as they are, and the new run takes the run properties of the old result (of the
/// instruction when there was none).
fn result_edit(
    xml: &str,
    scan: &StoryScan,
    field: &RawField,
    value: &str,
) -> Result<Edit, DocxError> {
    let rpr = |run: Option<usize>| {
        let range = run.and_then(|r| scan.runs[r].rpr.clone());
        range.map_or("", |r| &xml[r])
    };
    if let Some(simple) = &field.simple {
        let run = run_xml(rpr(field.result_run), value);
        if !simple.empty {
            return Ok((simple.open.end..simple.close_start, run));
        }
        let open = xml[simple.open.clone()].trim_end_matches("/>").trim_end();
        let name = open[1..].split_whitespace().next().unwrap_or("w:fldSimple");
        return Ok((simple.open.clone(), format!("{open}>{run}</{name}>")));
    }
    let (begin, end) = (&scan.runs[field.begin], &scan.runs[field.end]);
    let run = run_xml(rpr(field.result_run.or(field.instr_run)), value);
    let unsupported = || {
        let path = field.start_para.map(|p| scan.paras[p].path.as_str());
        DocxError::InvalidEdit(format!(
            "{}: the field {:?} does not keep its begin, separate and end marks in separate sibling runs; nothing written",
            path.unwrap_or_default(),
            field.instr.trim()
        ))
    };
    match field.sep.map(|s| &scan.runs[s]) {
        Some(sep) if sep.parent == end.parent && sep.span.end <= end.span.start => {
            Ok((sep.span.end..end.span.start, run))
        }
        None if begin.span.end <= end.span.start => {
            let at = end.span.start;
            Ok((at..at, format!("{SEPARATE}{run}")))
        }
        _ => Err(unsupported()),
    }
}
