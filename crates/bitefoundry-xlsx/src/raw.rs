//! Raw XML reads, raw edits and added parts in an edit batch, and the structural check of
//! workbook bytes.

use crate::reader::{self, ParsedSheet, RawCell};
use crate::struct_edit::{check_workbook_protection, WorkingParts};
use crate::types::{CellCoord, CellRange, EditOptions, ProtectionEdit, XlsxError};
use crate::XlsxWorkbook;
use bitefoundry_opc::{
    self as opc, has_root, rel_target, rels_path_for, resolve_rel_target, validate_package_with,
    xml_attributes, AddPart, OpcError, PartView, RawSet, RawXml, ValidationReport,
};
use std::collections::BTreeSet;

const CONTENT_TYPES: &str = "[Content_Types].xml";
const SHEETS: &str = "/x:workbook/x:sheets/x:sheet";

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
    let names = w.package.entry_names().iter().chain(w.parts.keys());
    let names = names.filter(|p| w.has(p)).cloned();
    let change = w.added.raw_set(&*w, names, index, op)?;
    if change.drops_macros {
        let why = "raw_set cannot take the workbook's macros away";
        return Err(XlsxError::UnsupportedStructuralOp(why.into()));
    }
    w.sst_items_changed |= wb.strings_path.as_ref() == Some(&change.part);
    let book = &wb.workbook_part;
    let lists_sheets = [book, &rels_path_for(book)].contains(&&change.part);
    let before = lists_sheets.then(|| listed(w, book)).transpose()?;
    w.put(&change.part, change.bytes);
    if let Some(before) = before {
        let (after, base) = (
            listed(w, book)?,
            listed(&WorkingParts::new(w.package), book)?,
        );
        let leads = |sheets: &BTreeSet<Listed>, part: &Option<_>| {
            sheets.iter().filter(|s| s.1 == *part).count()
        };
        let kept = |sheet: &Listed| {
            let (id, part) = sheet;
            // the entry of a sheet this batch adds may name the part of another one until it
            // takes its own
            let borrows = !base.contains(sheet) && leads(&before, part) > 1;
            let free = part.is_none() || (borrows && leads(&after, part) > 0);
            after.contains(sheet) || (free && after.iter().any(|s| s.0 == *id))
        };
        if !before.iter().all(kept) {
            let why = "raw_set would detach a sheet or lead it to another part; use \
                       SheetEdit::Delete to remove one";
            return Err(XlsxError::UnsupportedStructuralOp(why.into()));
        }
    }
    Ok(())
}

/// The id of a sheet, and the kind and name of the part it leads to.
type Listed = (String, Option<(String, String)>);

/// Every entry of the sheet list: chart, dialog and macro sheets too. All have to stay with their
/// parts, as `SheetEdit::Delete` also rewrites what refers to a sheet.
fn listed(w: &WorkingParts, book: &str) -> Result<BTreeSet<Listed>, XlsxError> {
    let rels = w.rels(book)?;
    let mut found = BTreeSet::new();
    for sheet in xml_attributes(book, w.xml(book)?.as_bytes(), SHEETS, &["sheetId", "r:id"])? {
        let rel = rels.iter().find(|r| Some(&r.id) == sheet[1].as_ref());
        let part = rel.map(|rel| -> Result<_, XlsxError> {
            let kind = rel.rel_type.rsplit('/').next().unwrap_or_default();
            Ok((kind.to_owned(), resolve_rel_target(book, &rel.target)?))
        });
        found.insert((sheet[0].clone().unwrap_or_default(), part.transpose()?));
    }
    Ok(found)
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

/// The shared string `c` shows.
pub(crate) fn shared_text<'a>(wb: &'a XlsxWorkbook, c: &RawCell) -> Option<&'a String> {
    let index = c.v.as_deref().filter(|_| c.t.as_deref() == Some("s"))?;
    wb.shared_strings.get(index.parse::<usize>().ok()?)
}

/// The cells whose stored value or formula differs, by sheet id and name.
pub(crate) fn changed_cells(
    old: &XlsxWorkbook,
    new: &XlsxWorkbook,
) -> BTreeSet<(u32, String, CellCoord)> {
    fn stored<'a>(wb: &'a XlsxWorkbook, c: &'a RawCell) -> [Option<&'a str>; 3] {
        let v = shared_text(wb, c).or(c.v.as_ref()).or(c.inline.as_ref());
        [c.t.as_deref(), v.map(String::as_str), c.formula.as_deref()]
    }
    let mut changed = BTreeSet::new();
    for s in &new.info.sheets {
        let Some(before) = old.parsed.get(&s.part_path) else {
            continue;
        };
        let after = &new.parsed[&s.part_path];
        if std::sync::Arc::ptr_eq(before, after)
            && std::sync::Arc::ptr_eq(&old.shared_strings, &new.shared_strings)
        {
            continue;
        }
        for (a, a_book, b, b_book) in [(before, old, after, new), (after, new, before, old)] {
            for c in &a.cells {
                if b.cell(c.coord).map(|d| stored(b_book, d)) != Some(stored(a_book, c)) {
                    changed.insert((s.sheet_id, s.name.clone(), c.coord));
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
        let part = self.package.find_part_ci(part).unwrap_or(part);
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
                // the value beside a hidden formula is what the sheet shows
                cells.find(|c| {
                    c.f_span.as_ref().is_some_and(|f| {
                        let mut spans = raw.spans.iter();
                        spans.any(|r| r.start < f.end && f.start < r.end)
                    })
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
        // a part that cannot be read is reported already
        let sheets = xml_attributes(main, &xml, SHEETS, &["name", "r:id"]).unwrap_or_default();
        for sheet in sheets {
            let [name, id] = [0, 1].map(|i| sheet[i].as_deref().unwrap_or_default());
            let target = rel_target(package, main, id).filter(|(kind, part)| {
                let is = |root| has_root(package, part, root);
                match kind.as_str() {
                    "worksheet" => is("/x:worksheet"),
                    // dialog and macro sheets are legacy kinds Excel still writes
                    "chartsheet" => is("/x:chartsheet"),
                    "dialogsheet" => is("/x:dialogsheet"),
                    kind => {
                        kind.ends_with("Macrosheet")
                            && (is("/xm:macrosheet") || is("/x:macrosheet"))
                    }
                }
            });
            match target {
                Some((kind, part)) if kind == "worksheet" => check_merges(package, &part, report),
                Some(_) => {}
                None => {
                    let why = format!("sheet {name:?}: r:id {id:?} leads to no such sheet part");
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
