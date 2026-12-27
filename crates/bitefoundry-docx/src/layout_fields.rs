//! Refreshing cached field results with what a layout pass worked out: SEQ numbering, then DATE
//! and REF, then the page numbers the caller supplies, then the table of contents. Fields and
//! contents locked against changes keep their XML, w:dirty mark included.

use crate::edit::{self, check_chars, invalid, EditRoot};
use crate::fields::{evaluate_date, push_result, ref_text, scan_story, stories, tokenize};
use crate::fields::{has_switch, Edit, FieldKind, RawField, StoryScan};
use crate::reader::{next, xml_reader};
use crate::sdt::{locked_content_ranges, range_hits_locked_sdt};
use crate::toc::{self, TocEntryInput};
use crate::types::{BookmarkItem, DocxError, EditOptions};
use crate::DocxDocument;
use bitefoundry_opc::PackagePatch;
use quick_xml::events::Event;
use std::collections::{BTreeMap, HashMap};
use std::ops::Range;

/// What a layout pass found, for [`DocxDocument::refresh_layout_fields_bytes`]. Every value is
/// written as given, so format it for its field (`iv`, `- 3 -`) first. A field no value is given
/// for keeps its result and its w:dirty mark.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct LayoutFieldValues {
    /// Result of single `PAGE`, `NUMPAGES`, `SECTIONPAGES` and `PAGEREF` fields, by their index in
    /// [`DocxDocument::fields`]; it goes before the values below.
    pub fields: BTreeMap<usize, String>,
    /// Result of every `PAGEREF` to a bookmark, by bookmark name.
    pub page_refs: BTreeMap<String, String>,
    /// Result of every `NUMPAGES`.
    pub num_pages: Option<String>,
    /// What a header or footer part stores for the pages that share it, by part name.
    pub stories: BTreeMap<String, StoryPageValues>,
    /// New entries for the table of contents, as [`DocxDocument::update_toc_bytes`] takes them;
    /// `None` leaves it alone. Without the TOC's `\h` switch no heading is bookmarked.
    pub toc_entries: Option<Vec<TocEntryInput>>,
}

/// The representative page numbers of one header or footer part.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct StoryPageValues {
    pub page: Option<String>,
    /// Goes before [`LayoutFieldValues::num_pages`].
    pub num_pages: Option<String>,
}

/// What a layout refresh did. The counts cover `SEQ`, `DATE`, `REF`, `PAGE`, `NUMPAGES`,
/// `SECTIONPAGES` and `PAGEREF` fields outside tables of contents.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct LayoutRefreshOutcome {
    /// Fields whose stored result or w:dirty mark changed.
    pub updated: usize,
    /// Fields that showed the right result already.
    pub unchanged: usize,
    /// Fields kept because they, a field around them (w:fldLock) or a content control they
    /// overlap is locked.
    pub locked: usize,
    /// Fields kept because no value was given for them, their switches are not supported, or
    /// their result holds more than plain runs.
    pub skipped: usize,
    pub unsupported_switches: Vec<UnsupportedSwitches>,
    /// Entries written to the table of contents; `None` when it was not rewritten.
    pub toc_entries: Option<usize>,
    pub preserved_tocs: Vec<PreservedToc>,
}

/// A `SEQ` field that kept its result because of switches this crate does not evaluate.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct UnsupportedSwitches {
    /// Part the field is in.
    pub story: String,
    pub para_path: String,
    pub raw_instr: String,
    /// As written, with their argument (`\* ROMAN`, `\s 1`).
    pub switches: Vec<String>,
}

/// A table of contents of the main part that was left as it is, w:dirty mark included.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct PreservedToc {
    /// Path of the paragraph the field starts in.
    pub para_path: String,
    pub reason: PreservedTocReason,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum PreservedTocReason {
    /// No entries were given.
    NoEntries,
    /// Only the first table of contents is rewritten.
    NotFirst,
    /// The field (w:fldLock) or a content control it overlaps is locked.
    Locked,
    /// Its entries hold a content control, a drawing, a note or a field other than the links
    /// and page numbers `\h` generates for its headings.
    ProtectedContent,
    /// `\h` needs a new bookmark inside a locked content control of a heading.
    LockedHeading,
    /// Its separate and end marks are not in runs directly inside sibling paragraphs.
    UnsupportedLayout,
}

/// What a pass wants a field to show.
enum Value {
    Show(String),
    /// Nothing is known for the field.
    Keep,
    Unsupported(Vec<String>),
    /// The field is not one of this pass.
    Other,
}

fn hits(ranges: &[Range<usize>], at: usize) -> bool {
    ranges.iter().any(|r| r.contains(&at))
}

/// The w:fldLock fields of `scan`; what they hold is locked too.
fn locked_fields(scan: &StoryScan) -> Vec<Range<usize>> {
    let locked = scan.fields.iter().filter(|f| f.locked);
    locked.map(|f| f.span(scan)).collect()
}

fn is_toc(field: &RawField) -> bool {
    matches!(field.kind, FieldKind::Toc { .. })
}

/// One story part as the passes rewrite it.
struct Story {
    part: String,
    root: &'static str,
    prefix: &'static str,
    xml: String,
    scan: StoryScan,
}

impl Story {
    fn locked(&self) -> Result<Vec<Range<usize>>, DocxError> {
        let root = match self.root {
            "hdr" => EditRoot::Header,
            "ftr" => EditRoot::Footer,
            _ => EditRoot::Body,
        };
        locked_content_ranges(&self.xml, &self.part, root)
    }

    /// Sets the fields `value` gives a result for. It is asked for locked fields too, so that
    /// they still count in their sequence.
    fn pass(
        &mut self,
        outcome: &mut LayoutRefreshOutcome,
        mut value: impl FnMut(usize, &RawField) -> Result<Value, DocxError>,
    ) -> Result<(), DocxError> {
        let (scan, locked_sdts) = (&self.scan, self.locked()?);
        let locked = locked_fields(scan);
        let tocs = scan.fields.iter().filter(|f| is_toc(f));
        let tocs: Vec<_> = tocs.map(|f| f.span(scan)).collect();
        let (mut edits, mut patched): (Vec<Edit>, Vec<Range<usize>>) = Default::default();
        for (i, field) in scan.fields.iter().enumerate() {
            if hits(&tocs, field.at) {
                continue;
            }
            let value = value(i, field)?;
            let span = field.span(scan);
            if matches!(value, Value::Other) {
                continue;
            }
            if hits(&locked, field.at) || range_hits_locked_sdt(&locked_sdts, span.clone()) {
                outcome.locked += 1;
                continue;
            }
            match value {
                Value::Show(text) if text == field.result && !field.is_dirty => {
                    outcome.unchanged += 1;
                }
                Value::Show(text)
                    if field.plain_result
                        && !field.is_contained(scan, &patched)
                        && push_result(&self.xml, scan, field, &text, &mut edits) =>
                {
                    outcome.updated += 1;
                    patched.push(span);
                }
                Value::Unsupported(switches) => {
                    outcome.skipped += 1;
                    let para = field.start_para.map(|p| scan.paras[p].path.clone());
                    outcome.unsupported_switches.push(UnsupportedSwitches {
                        story: self.part.clone(),
                        para_path: para.unwrap_or_else(|| self.prefix.to_string()),
                        raw_instr: field.instr.clone(),
                        switches,
                    });
                }
                _ => outcome.skipped += 1,
            }
        }
        if !edits.is_empty() {
            self.xml = edit::splice(&self.xml, edits);
            self.scan = scan_story(&self.part, &self.xml, self.root, self.prefix)?;
        }
        Ok(())
    }
}

/// Each `<mc:Fallback>` with the start of its `<mc:AlternateContent>`: it repeats what the choice
/// shows, so its captions repeat the numbers too.
fn fallbacks(xml: &str, part: &str) -> Result<Vec<(Range<usize>, usize)>, DocxError> {
    let (mut out, mut open) = (Vec::new(), Vec::new());
    if !xml.contains("Fallback") {
        return Ok(out);
    }
    let bom = xml.len() - xml.trim_start_matches('\u{feff}').len();
    let mut reader = xml_reader(&xml[bom..]);
    loop {
        let at = reader.buffer_position() as usize + bom;
        match next(&mut reader, part)?.1 {
            Event::Start(e) => match e.local_name().as_ref() {
                "AlternateContent" => open.push(at),
                "Fallback" => out.extend(open.last().map(|start| (at..at, *start))),
                _ => {}
            },
            Event::End(e) => match e.local_name().as_ref() {
                "AlternateContent" => drop(open.pop()),
                "Fallback" => {
                    let last = out.iter_mut().rev().find(|(r, _)| r.is_empty());
                    last.into_iter().for_each(|(r, _)| r.end = at);
                }
                _ => {}
            },
            Event::Eof => return Ok(out),
            _ => {}
        }
    }
}

/// The SEQ counters of one story, by lower-cased identifier.
#[derive(Default)]
struct Sequences {
    counters: HashMap<String, i64>,
    fallbacks: Vec<(Range<usize>, usize)>,
    /// the counters where each `fallbacks` entry's alternate content starts, once reached
    before: Vec<Option<HashMap<String, i64>>>,
}

impl Sequences {
    fn next(&mut self, field: &RawField) -> Value {
        self.before.resize(self.fallbacks.len(), None);
        for (i, (range, start)) in self.fallbacks.iter_mut().enumerate() {
            if *start <= field.at && self.before[i].is_none() {
                self.before[i] = Some(self.counters.clone());
            }
            if range.contains(&field.at) {
                self.counters = self.before[i].take().unwrap_or_default();
                // counted again once
                (*range, *start) = (0..0, usize::MAX);
            }
        }
        self.evaluate(&field.instr, &field.result)
    }

    /// The number `instr` shows. Unsupported switches keep `cached`, which the sequence then
    /// continues from.
    fn evaluate(&mut self, instr: &str, cached: &str) -> Value {
        let toks = tokenize(instr);
        let is_switch = |i: usize| {
            let tok = toks.get(i)?;
            (!tok.quoted && tok.text.starts_with('\\')).then_some(tok.text.as_str())
        };
        let mut i = 1;
        let Some(id) = toks.get(i).filter(|_| is_switch(i).is_none()) else {
            return Value::Keep;
        };
        let (mut reset, mut repeat, mut hide, mut format) = (None, false, false, false);
        let (mut unsupported, mut bookmark) = (Vec::new(), false);
        i += 1;
        while let Some(tok) = toks.get(i) {
            i += 1;
            let Some(switch) = is_switch(i - 1) else {
                bookmark = true;
                unsupported.push(tok.text.clone());
                continue;
            };
            let name: String = switch.chars().take(2).collect::<String>().to_lowercase();
            // the argument is attached (\r5) or the next token
            let mut arg = switch.chars().skip(2).collect::<String>();
            if arg.is_empty() && !matches!(name.as_str(), "\\n" | "\\c" | "\\h") {
                if let Some(next) = toks.get(i).filter(|_| is_switch(i).is_none()) {
                    arg.clone_from(&next.text);
                    i += 1;
                }
            }
            let number = arg.parse::<i64>().ok();
            match name.as_str() {
                "\\n" if arg.is_empty() => {}
                "\\c" if arg.is_empty() => repeat = true,
                "\\h" if arg.is_empty() => hide = true,
                "\\r" if number.is_some() => reset = number,
                "\\*" if ["arabic", "mergeformat"].contains(&arg.to_lowercase().as_str()) => {
                    format = true;
                }
                _ => {
                    let name: String = switch.chars().take(2).collect();
                    unsupported.push(format!("{name} {arg}").trim_end().to_string());
                }
            }
        }
        if bookmark {
            // the number of another item: this one is not counted
            return Value::Unsupported(unsupported);
        }
        let counter = self.counters.entry(id.text.to_lowercase()).or_default();
        *counter = match (reset, repeat) {
            (Some(n), _) => n,
            (None, true) => *counter,
            (None, false) => counter.saturating_add(1),
        };
        if !unsupported.is_empty() {
            *counter = cached.trim().parse().unwrap_or(*counter);
            return Value::Unsupported(unsupported);
        }
        // a format switch shows the number in spite of \h
        Value::Show(match hide && !format {
            true => String::new(),
            false => counter.to_string(),
        })
    }
}

/// The caller's result for a page field; `index` is its place in [`DocxDocument::fields`].
fn page_value(values: &LayoutFieldValues, part: &str, index: usize, field: &RawField) -> Value {
    let story = values.stories.get(part);
    let shared = match &field.kind {
        FieldKind::Page => story.and_then(|s| s.page.as_ref()),
        FieldKind::NumPages => {
            let own = story.and_then(|s| s.num_pages.as_ref());
            own.or(values.num_pages.as_ref())
        }
        FieldKind::SectionPages => None,
        // \p shows the position (above, below), which depends on where the field is
        FieldKind::PageRef { .. } if has_switch(&tokenize(&field.instr), "\\p") => None,
        FieldKind::PageRef { bookmark, .. } => values.page_refs.get(bookmark),
        _ => return Value::Other,
    };
    let value = values.fields.get(&index).or(shared);
    value.map_or(Value::Keep, |v| Value::Show(v.clone()))
}

fn validate(doc: &DocxDocument, values: &LayoutFieldValues) -> Result<(), DocxError> {
    let stories = values.stories.values();
    let stories = stories.flat_map(|s| s.page.iter().chain(&s.num_pages));
    let displays = values.fields.values().chain(values.page_refs.values());
    displays
        .chain(&values.num_pages)
        .chain(stories)
        .try_for_each(|v| check_chars(v))?;
    for i in values.fields.keys() {
        use FieldKind::{NumPages, Page, PageRef, SectionPages};
        let kind = doc.fields.get(*i).map(|f| &f.kind);
        if !matches!(kind, Some(Page | NumPages | SectionPages | PageRef { .. })) {
            return invalid(format!(
                "field {i} is not a PAGE, NUMPAGES, SECTIONPAGES or PAGEREF field"
            ));
        }
    }
    Ok(())
}

/// Rewrites the first table of contents of the main part unless something in it, or in a
/// heading it needs to bookmark, is protected.
fn refresh_toc(
    doc: &DocxDocument,
    main: &mut Story,
    entries: Option<&[TocEntryInput]>,
    patch: &mut PackagePatch,
    outcome: &mut LayoutRefreshOutcome,
) -> Result<(), DocxError> {
    use PreservedTocReason as Reason;
    let (xml, scan, locked) = (&main.xml, &main.scan, main.locked()?);
    let first = toc::locate(scan).map(|f| f.at);
    let mut rewritten = None;
    for field in scan.fields.iter().filter(|f| is_toc(f)) {
        let mut entries = entries.map(<[_]>::to_vec);
        // without \h nothing links to a heading
        if !toc::info(scan, field).use_hyperlinks {
            for entry in entries.iter_mut().flatten() {
                (entry.bookmark, entry.heading_path) = (None, None);
            }
        }
        let is_locked = hits(&locked_fields(scan), field.at)
            || range_hits_locked_sdt(&locked, field.span(scan));
        let reason = match &entries {
            _ if is_locked => Reason::Locked,
            _ if field.simple.is_some() => Reason::UnsupportedLayout,
            _ if Some(field.at) != first => Reason::NotFirst,
            None => Reason::NoEntries,
            Some(e) if toc::holds_protected(xml, scan, field, e) => Reason::ProtectedContent,
            Some(_) if toc::bounds(scan, field).is_none() => Reason::UnsupportedLayout,
            Some(e) if toc::locked_heading(xml, scan, e, &locked).is_some() => {
                Reason::LockedHeading
            }
            Some(e) => {
                rewritten = Some(toc::rewrite(doc, xml, scan, field, e, true, patch)?);
                outcome.toc_entries = Some(e.len());
                continue;
            }
        };
        let para = field.start_para.map(|p| scan.paras[p].path.clone());
        outcome.preserved_tocs.push(PreservedToc {
            para_path: para.unwrap_or_else(|| main.prefix.to_string()),
            reason,
        });
    }
    if let Some(xml) = rewritten {
        main.xml = xml;
    }
    Ok(())
}

pub(crate) fn build_patch(
    doc: &DocxDocument,
    values: &LayoutFieldValues,
    opts: &EditOptions,
) -> Result<(PackagePatch, LayoutRefreshOutcome), DocxError> {
    crate::protection::check_rewrite_allowed(doc.protection(), opts, "layout field refresh")?;
    validate(doc, values)?;
    let now = opts.timestamp_utc.clone().unwrap_or_else(edit::now_utc);
    let mut patch = PackagePatch::default();
    let mut outcome = LayoutRefreshOutcome::default();
    let mut bookmarks: Vec<BookmarkItem> = Vec::new();
    // index in doc.fields() of the first field of the story
    let mut base = 0;
    for (part, root, prefix) in stories(&doc.package, &doc.main_part, &doc.sections) {
        let original = doc.package.read_part_xml_utf8(&part)?;
        let main = part == doc.main_part;
        let mut story = Story {
            scan: scan_story(&part, &original, root, prefix)?,
            xml: original.clone(),
            part,
            root,
            prefix,
        };
        let mut sequences = Sequences {
            fallbacks: fallbacks(&original, &story.part)?,
            ..Sequences::default()
        };
        // REF shows bookmarked text, so numbers and dates come first
        story.pass(&mut outcome, |_, field| {
            Ok(match &field.kind {
                FieldKind::Other(name) if name == "SEQ" => sequences.next(field),
                FieldKind::Date { format } => Value::Show(evaluate_date(format.as_deref(), &now)?),
                _ => Value::Other,
            })
        })?;
        if main {
            bookmarks.clone_from(&story.scan.bookmarks);
        }
        let part = story.part.clone();
        story.pass(&mut outcome, |i, field| {
            Ok(match &field.kind {
                FieldKind::Ref { bookmark, .. } => ref_text(field, bookmark, &bookmarks)
                    .map_or(Value::Keep, |text| Value::Show(text.to_string())),
                _ => page_value(values, &part, base + i, field),
            })
        })?;
        base += story.scan.fields.len();
        if main {
            let entries = values.toc_entries.as_deref();
            refresh_toc(doc, &mut story, entries, &mut patch, &mut outcome)?;
        }
        if story.xml != original {
            patch.replace(&part, story.xml.into_bytes());
        }
    }
    if opts.strip_signatures && doc.outline.digitally_signed {
        patch.strip_signatures();
    }
    crate::protection::strip_if_forced(doc, opts, &mut patch)?;
    Ok((patch, outcome))
}
