//! Raw XML reads, raw edits and added parts in an edit batch, and the structural check of
//! workbook bytes.

use crate::reader::{self, ParsedSheet, RawCell};
use crate::struct_edit::{check_workbook_protection, WorkingParts};
use crate::types::{CellCoord, CellRange, EditOptions, ProtectionEdit, XlsxError};
use crate::XlsxWorkbook;
use bitefoundry_opc::{
    self as opc, rel_target, rels_path_for, resolve_rel_target, validate_package_with,
    xml_attributes, AddPart, OpcError, PartView, RawSet, RawXml, ValidationReport,
};
use std::collections::BTreeSet;

const CONTENT_TYPES: &str = "[Content_Types].xml";

impl PartView for WorkingParts<'_> {
    fn stored_name(&self, name: &str) -> Option<String> {
        let mut staged = self.parts.keys().filter(|p| p.eq_ignore_ascii_case(name));
        let part = staged.next().map(String::as_str);
        let part = part.or_else(|| self.package.find_part_ci(name))?;
        self.has(part).then(|| part.to_owned())
    }

    fn part_bytes(&self, name: &str) -> Result<Vec<u8>, OpcError> {
        match self.parts.get(name) {
            Some(staged) => (staged.clone()).ok_or_else(|| OpcError::PartNotFound(name.into())),
            None => self.package.read_part(name),
        }
    }
}

/// Applies `op`, edit `index` (0-based) of its batch, to `wb` as staged in `w`.
pub(crate) fn raw_set(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    index: usize,
    op: &RawSet,
    opts: EditOptions,
) -> Result<(), XlsxError> {
    check_protection(w, wb, op.part_path.trim_start_matches('/'), opts)?;
    let change = w.added.raw_set(&*w, index, op)?;
    if change.drops_macros {
        let why = "raw_set cannot take the workbook's macros away";
        return Err(XlsxError::UnsupportedStructuralOp(why.into()));
    }
    w.sst_items_changed |= wb.strings_path.as_ref() == Some(&change.part);
    w.put(&change.part, change.bytes);
    Ok(())
}

/// Stages the part `op` adds as edit `index` (0-based) of its batch.
pub(crate) fn add_part(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    index: usize,
    op: &AddPart,
    opts: EditOptions,
) -> Result<(), XlsxError> {
    let parent = op.parent_part.trim_start_matches('/');
    if !parent.is_empty() {
        check_protection(w, wb, parent, opts)?;
    }
    let (patch, added) = opc::add_part(&*w, op)?;
    for (part, bytes) in patch.modified.into_iter().chain(patch.added) {
        w.put(&part, bytes);
    }
    w.added.record(index, added);
    Ok(())
}

/// Every sheet has to stay in its part: taking one out is `SheetEdit::Delete`, which also
/// rewrites what refers to it.
pub(crate) fn check_sheets(old: &XlsxWorkbook, new: &XlsxWorkbook) -> Result<(), XlsxError> {
    let kept = |s: &crate::SheetInfo| {
        let mut sheets = new.info.sheets.iter();
        sheets.any(|n| n.part_path == s.part_path)
    };
    if old.tab_ids.is_subset(&new.tab_ids) && old.info.sheets.iter().all(kept) {
        return Ok(());
    }
    let why = "raw_set would detach a sheet; use SheetEdit::Delete";
    Err(XlsxError::UnsupportedStructuralOp(why.into()))
}

/// Whether raw changes to `part` can change what formulas give.
pub(crate) fn affects_values(wb: &XlsxWorkbook, part: &str) -> bool {
    let part = part.trim_start_matches('/');
    let tables = wb.parsed.values().flat_map(|d| &d.table_paths);
    let sheets = wb.info.sheets.iter().map(|s| &s.part_path);
    let book_rels = rels_path_for(&wb.workbook_part);
    let is_book = [&wb.workbook_part, &book_rels].map(|p| p.eq_ignore_ascii_case(part));
    is_book.contains(&true)
        || (wb.strings_path.iter())
            .chain(&wb.metadata_path)
            .chain(tables)
            .chain(sheets)
            .any(|p| p.eq_ignore_ascii_case(part))
}

/// The cells whose stored value or formula differs, by sheet name.
pub(crate) fn changed_cells(
    old: &XlsxWorkbook,
    new: &XlsxWorkbook,
) -> BTreeSet<(String, CellCoord)> {
    fn stored<'a>(wb: &'a XlsxWorkbook, c: &'a RawCell) -> [Option<&'a str>; 3] {
        let shared = (c.t.as_deref() == Some("s")).then(|| c.v.as_deref()?.parse().ok());
        let shared = shared
            .flatten()
            .and_then(|i: usize| wb.shared_strings.get(i));
        let v = shared.or(c.v.as_ref()).or(c.inline.as_ref());
        [c.t.as_deref(), v.map(String::as_str), c.formula.as_deref()]
    }
    let mut changed = BTreeSet::new();
    for s in &new.info.sheets {
        let Some(before) = old.parsed.get(&s.part_path) else {
            continue;
        };
        let after = &new.parsed[&s.part_path];
        for (a, a_book, b, b_book) in [(before, old, after, new), (after, new, before, old)] {
            for c in &a.cells {
                if b.cell(c.coord).map(|d| stored(b_book, d)) != Some(stored(a_book, c)) {
                    changed.insert((s.name.clone(), c.coord));
                }
            }
        }
    }
    changed
}

/// Collects `part` and what its internal relationships lead to, not going past parts in `seen`.
fn reach(w: &WorkingParts, part: &str, seen: &mut BTreeSet<String>) -> Result<(), XlsxError> {
    let mut open = vec![part.to_owned()];
    while let Some(part) = open.pop() {
        if seen.contains(&part) || !w.has(&part) {
            continue;
        }
        for rel in w.rels(&part)? {
            open.extend(resolve_rel_target(&part, &rel.target));
        }
        seen.insert(part);
    }
    Ok(())
}

/// Raw edits cannot tell which cells or objects they change, so protection covers whole parts:
/// a locked workbook its own part, content types and relationships, and a protected sheet all it
/// owns or shares through the workbook (styles, strings, names). `force_unprotect` drops the
/// protection of what `part` belongs to instead.
fn check_protection(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    part: &str,
    opts: EditOptions,
) -> Result<(), XlsxError> {
    let is = |p: &str| p.eq_ignore_ascii_case(part) || rels_path_for(p).eq_ignore_ascii_case(part);
    let book = is("") || is(CONTENT_TYPES) || is(&wb.workbook_part);
    let data = |s: &crate::SheetInfo| &wb.parsed[&s.part_path];
    if opts.force_unprotect {
        if book {
            check_workbook_protection(w, &wb.workbook_part, true)?;
        }
        for s in &wb.info.sheets {
            let others = wb.info.sheets.iter().map(|o| o.part_path.clone());
            let others: BTreeSet<_> = others.filter(|p| *p != s.part_path).collect();
            let mut owned = others.clone();
            reach(w, &s.part_path, &mut owned)?;
            if data(s).protection_span.is_some() && owned.difference(&others).any(|p| is(p)) {
                let sheet_id = s.sheet_id;
                let clear = ProtectionEdit::ClearSheet { sheet_id };
                crate::review::apply_protection_edit(w, wb, &clear, true)?;
            }
        }
        return Ok(());
    }
    if book && wb.protection.lock_structure {
        return Err(XlsxError::ProtectedWorkbook);
    }
    let sheets = wb.info.sheets.iter();
    let (locked, free): (Vec<_>, Vec<_>) = sheets.partition(|s| data(s).protection.protected);
    let Some(first) = locked.first() else {
        return Ok(());
    };
    let free: BTreeSet<_> = free.into_iter().map(|s| s.part_path.clone()).collect();
    let mut covered = free.clone();
    reach(w, &wb.workbook_part, &mut covered)?;
    if book || covered.difference(&free).any(|p| is(p)) {
        return Err(XlsxError::ProtectedSheet {
            sheet: first.name.clone(),
            coord: None,
        });
    }
    Ok(())
}

impl XlsxWorkbook {
    /// The XML of any part, or the elements an XPath selects in it; see
    /// [`bitefoundry_opc::raw_xml`]. Refused when the selection, whatever `offset` and `limit`
    /// take of it, holds a formula that a protected sheet hides.
    pub fn raw_xml(
        &self,
        part_path: &str,
        xpath: Option<&str>,
        offset: Option<usize>,
        limit: Option<usize>,
    ) -> Result<RawXml, XlsxError> {
        let part = part_path.trim_start_matches('/');
        let raw = opc::raw_xml(&*self.package, part, xpath, offset, limit)?;
        for s in &self.info.sheets {
            let d: &ParsedSheet = &self.parsed[&s.part_path];
            if !d.protection.protected {
                continue;
            }
            let hidden = |c: &&RawCell| {
                c.f_span.is_some() && self.styles.hidden(d.effective_style(c.coord, c.s))
            };
            let shown = if s.part_path.eq_ignore_ascii_case(part) {
                let mut cells = d.cells.iter().filter(hidden);
                cells.find(|c| {
                    let overlaps =
                        |r: &std::ops::Range<usize>| r.start < c.span.end && c.span.start < r.end;
                    raw.spans.iter().any(overlaps)
                })
            } else if d.table_paths.iter().any(|p| p.eq_ignore_ascii_case(part)) {
                // a table repeats the formulas of its columns
                let xml = self.package.read_part(part)?;
                let formulas = [&b"calculatedColumnFormula"[..], b"totalsRowFormula"];
                let holds = |r: &std::ops::Range<usize>| {
                    let xml = &xml[r.clone()];
                    (formulas.iter()).any(|f| xml.windows(f.len()).any(|w| w == *f))
                };
                let mut cells = d.cells.iter().filter(hidden);
                cells.next().filter(|_| raw.spans.iter().any(holds))
            } else {
                None
            };
            if let Some(c) = shown {
                return Err(XlsxError::ProtectedSheet {
                    sheet: s.name.clone(),
                    coord: Some(c.coord.to_a1()),
                });
            }
        }
        Ok(raw)
    }
}

/// Checks workbook bytes without loading the workbook: the package as
/// [`bitefoundry_opc::validate_package`] does, its main part, that every sheet leads to a sheet
/// part, and that no merged ranges of a worksheet overlap.
pub fn validate(bytes: &[u8]) -> ValidationReport {
    validate_package_with(bytes, "/x:workbook", |package, main, report| {
        let xml = package.read_part(main).unwrap_or_default();
        let list = "/x:workbook/x:sheets/x:sheet";
        // a part that cannot be read is reported already
        let sheets = xml_attributes(main, &xml, list, &["name", "r:id"]).unwrap_or_default();
        for sheet in sheets {
            let [name, id] = [0, 1].map(|i| sheet[i].as_deref().unwrap_or_default());
            match rel_target(package, main, id) {
                Some((kind, part)) if kind == "worksheet" => check_merges(package, &part, report),
                // dialog and macro sheets are legacy kinds Excel still writes
                Some((kind, _))
                    if matches!(kind.as_str(), "chartsheet" | "dialogsheet")
                        || kind.ends_with("Macrosheet") => {}
                _ => {
                    let why = format!("sheet {name:?}: r:id {id:?} leads to no sheet part");
                    report.push(main, "missing_sheet_part", why);
                }
            }
        }
    })
}

fn check_merges(package: &opc::OpcPackage, part: &str, report: &mut ValidationReport) {
    let Ok(xml) = package.read_part_xml_utf8(part) else {
        return;
    };
    let mut ranges = Vec::new();
    let read = reader::walk(part, &xml, |path, node| {
        if let Some(tag) = node
            .tag
            .filter(|_| path == "/worksheet/mergeCells/mergeCell")
        {
            let text = reader::attr(part, tag, "ref")?.unwrap_or_default();
            match CellRange::parse(&text).filter(|r| r.is_valid()) {
                Some(range) => ranges.push(range),
                None => {
                    let why = format!("merged range {text:?} is not a cell range");
                    report.push(part, "invalid_merge", why);
                }
            }
        }
        Ok(())
    });
    if read.is_err() {
        return;
    }
    ranges.sort_by_key(|r| r.start);
    // the ranges above that reach down to the row at hand
    let mut open: Vec<CellRange> = Vec::new();
    for r in ranges {
        open.retain(|o| o.end.row >= r.start.row);
        let mut above = open.iter();
        if let Some(o) = above.find(|o| o.start.col <= r.end.col && r.start.col <= o.end.col) {
            let [a, b] = [o, &r].map(|r| format!("{}:{}", r.start, r.end));
            report.push(part, "overlapping_merge", format!("{a} and {b} overlap"));
        }
        open.push(r);
    }
}
