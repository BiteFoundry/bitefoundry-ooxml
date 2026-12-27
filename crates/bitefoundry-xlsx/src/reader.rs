use crate::coords::shift_formula;
use crate::format::format_cell_display;
use crate::struct_edit::WorkingParts;
use crate::styles::{parse_styles, StylesTable};
use crate::types::*;
use crate::xml_util::unescape_xstring;
use crate::XlsxWorkbook;
use bitefoundry_opc::{
    parse_relationships, rels_path_for, resolve_rel_target, strip_utf8_bom, OpcPackage,
    Relationship,
};
use quick_xml::escape::unescape;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver, ResolveResult};
use quick_xml::{NsReader, Reader, XmlVersion};
use std::collections::{BTreeMap, BTreeSet, HashSet};
use std::ops::Range;
use std::sync::{Arc, OnceLock};

pub(crate) const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
pub(crate) const STRICT: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";
pub(crate) const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub(crate) const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
pub(crate) const XDA: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
const WORKBOOK: &str = "xl/workbook.xml";
pub(crate) const STYLES: &str = "xl/styles.xml";
const SHEET1: &str = "xl/worksheets/sheet1.xml";

pub(crate) fn create_blank_package() -> Result<OpcPackage, XlsxError> {
    let content_types = br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"#;
    let rels = "http://schemas.openxmlformats.org/package/2006/relationships";
    let root = format!(
        r#"<Relationships xmlns="{rels}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="{WORKBOOK}"/></Relationships>"#
    );
    let book = format!(
        r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
    );
    let links = format!(
        r#"<Relationships xmlns="{rels}"><Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL}/styles" Target="styles.xml"/></Relationships>"#
    );
    let sheet = format!(
        r#"<worksheet xmlns="{MAIN}"><sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews><sheetData/></worksheet>"#
    );
    let styles = crate::styles::blank_styles();
    Ok(OpcPackage::create(&[
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root.as_bytes()),
        (WORKBOOK, book.as_bytes()),
        ("xl/_rels/workbook.xml.rels", links.as_bytes()),
        (SHEET1, sheet.as_bytes()),
        (STYLES, styles.as_bytes()),
    ])?)
}

#[derive(Default)]
pub(crate) struct ParsedSheet {
    pub(crate) view: SheetViewMeta,
    /// Sorted by coordinate.
    pub(crate) cells: Vec<RawCell>,
    pub(crate) rows: BTreeMap<u32, Range<usize>>,
    pub(crate) sheet_data_span: Option<Range<usize>>,
    pub(crate) dimension_span: Option<Range<usize>>,
    pub(crate) protection: SheetProtection,
    pub(crate) protection_span: Option<Range<usize>>,
    incompatible: bool,
    pub(crate) has_cf: bool,
    pub(crate) has_dv: bool,
    pub(crate) has_hyperlinks: bool,
    /// A substring hint only. Readers still parse the extension list.
    pub(crate) has_sparklines: bool,
    pub(crate) summary_below: bool,
    pub(crate) legacy_drawing_rid: Option<String>,
    pub(crate) legacy_drawing_hf_rid: Option<String>,
    /// Non-overlapping `(lo, hi, style)` runs; a later `<col>` wins.
    pub(crate) col_styles: Vec<(u32, u32, u32)>,
    /// Row styles that apply, i.e. with `customFormat` set.
    pub(crate) row_styles: BTreeMap<u32, u32>,
    /// Caches for immutable workbooks only; overlay writers never read them.
    pub(crate) sparklines: OnceLock<Vec<(SparklineGroupInfo, crate::charts::SparklineAxes)>>,
    pub(crate) hyperlinks: OnceLock<Vec<HyperlinkInfo>>,
    pub(crate) table_paths: Vec<String>,
    /// The tables with a `ref`, in relationship order.
    pub(crate) tables: Vec<TableInfo>,
    pub(crate) rels_path: String,
    pub(crate) comment_paths: Vec<String>,
}

impl ParsedSheet {
    pub(crate) fn cell(&self, coord: CellCoord) -> Option<&RawCell> {
        let i = self.cells.binary_search_by_key(&coord, |c| c.coord).ok()?;
        Some(&self.cells[i])
    }

    /// Stored cells inside `area`, in row-major order.
    pub(crate) fn cells_in(&self, area: CellRange) -> impl Iterator<Item = &RawCell> {
        let lo = self.cells.partition_point(|c| c.coord < area.start);
        let hi = self.cells.partition_point(|c| c.coord <= area.end).max(lo);
        self.cells[lo..hi]
            .iter()
            .filter(move |c| (area.start.col..=area.end.col).contains(&c.coord.col))
    }

    pub(crate) fn col_style(&self, col: u32) -> Option<u32> {
        let i = self.col_styles.partition_point(|r| r.1 < col);
        self.col_styles.get(i).filter(|r| r.0 <= col).map(|r| r.2)
    }

    /// `cell@s`, then `row@s` with `customFormat`, then `col@style`.
    pub(crate) fn effective_style(&self, coord: CellCoord, cell_s: Option<u32>) -> Option<u32> {
        cell_s
            .or_else(|| self.row_styles.get(&coord.row).copied())
            .or_else(|| self.col_style(coord.col))
    }

    pub(crate) fn cell_style_index(&self, coord: CellCoord) -> Option<u32> {
        self.effective_style(coord, self.cell(coord).and_then(|c| c.s))
    }

    /// Whether any cell of `area`, stored or inherited, has an effective style matching `pred`.
    /// Counts blanks exactly instead of visiting them.
    pub(crate) fn any_style_in_range(
        &self,
        area: CellRange,
        pred: impl Fn(Option<u32>) -> bool,
    ) -> bool {
        if !area.is_valid() {
            return false;
        }
        let width = u64::from(area.end.col - area.start.col + 1);
        let height = u64::from(area.end.row - area.start.row + 1);
        let runs: Vec<_> = self
            .col_styles
            .iter()
            .filter_map(|&(lo, hi, s)| {
                let (lo, hi) = (lo.max(area.start.col), hi.min(area.end.col));
                (lo <= hi).then_some((lo, hi, s))
            })
            .collect();
        let mut in_rows = BTreeMap::<u32, u64>::new();
        let mut in_runs = vec![0u64; runs.len()];
        let mut in_default = 0u64;
        for c in self.cells_in(area) {
            if pred(self.effective_style(c.coord, c.s)) {
                return true;
            }
            if self.row_styles.contains_key(&c.coord.row) {
                *in_rows.entry(c.coord.row).or_default() += 1;
                continue;
            }
            let i = runs.partition_point(|r| r.1 < c.coord.col);
            match runs.get(i) {
                Some(r) if r.0 <= c.coord.col => in_runs[i] += 1,
                _ => in_default += 1,
            }
        }
        let mut styled = 0u64;
        for (r, &s) in self.row_styles.range(area.start.row..=area.end.row) {
            styled += 1;
            if width > in_rows.get(r).copied().unwrap_or(0) && pred(Some(s)) {
                return true;
            }
        }
        let unrow = height - styled;
        let mut covered = 0u64;
        for (i, &(lo, hi, s)) in runs.iter().enumerate() {
            let w = u64::from(hi - lo + 1);
            covered += w;
            if w * unrow > in_runs[i] && pred(Some(s)) {
                return true;
            }
        }
        (width - covered) * unrow > in_default && pred(None)
    }
}

/// Paints `(lo, hi, style)` spans in order so a later span wins, dropping unstyled runs.
pub(crate) fn paint_runs(
    spans: impl IntoIterator<Item = (u32, u32, Option<u32>)>,
) -> Vec<(u32, u32, u32)> {
    let mut map = BTreeMap::<u32, (u32, Option<u32>)>::new();
    for (lo, hi, s) in spans {
        if lo > hi {
            continue;
        }
        let hit: Vec<u32> = map
            .range(..=hi)
            .rev()
            .take_while(|(_, r)| r.0 >= lo)
            .map(|(&k, _)| k)
            .collect();
        for k in hit {
            let (h, old) = map.remove(&k).unwrap();
            if k < lo {
                map.insert(k, (lo - 1, old));
            }
            if h > hi {
                map.insert(hi + 1, (h, old));
            }
        }
        map.insert(lo, (hi, s));
    }
    let mut out = Vec::<(u32, u32, u32)>::new();
    for (lo, (hi, s)) in map {
        let Some(s) = s else { continue };
        match out.last_mut() {
            Some(last) if last.1 + 1 == lo && last.2 == s => last.1 = hi,
            _ => out.push((lo, hi, s)),
        }
    }
    out
}

/// Cell offsets refer to the original XML, including its BOM.
pub(crate) struct RawCell {
    pub(crate) coord: CellCoord,
    pub(crate) t: Option<String>,
    pub(crate) s: Option<u32>,
    pub(crate) formula: Option<String>,
    pub(crate) formula_kind: Option<FormulaKind>,
    pub(crate) cm: Option<u32>,
    pub(crate) v_span: Option<Range<usize>>,
    pub(crate) is_span: Option<Range<usize>>,
    pub(crate) v: Option<String>,
    pub(crate) inline: Option<String>,
    /// The whole element; `tag_end` ends its start tag; `f_span` is its `<f>` element.
    pub(crate) span: Range<usize>,
    pub(crate) tag_end: usize,
    pub(crate) f_span: Option<Range<usize>>,
}

impl RawCell {
    /// The formula the engine evaluates; data tables keep their cached results.
    #[cfg(feature = "calc")]
    pub(crate) fn calc_formula(&self) -> Option<&str> {
        let table = matches!(self.formula_kind, Some(FormulaKind::DataTable { .. }));
        self.formula.as_deref().filter(|_| !table)
    }
}

pub(crate) fn relationships(
    package: &OpcPackage,
    source: &str,
) -> Result<Vec<Relationship>, XlsxError> {
    let mut part = rels_path_for(source);
    // Some producers store the root relationships as `_RELS/.RELS`.
    if !package.has_part(&part) {
        part = package.find_part_ci(&part).map_or(part, str::to_owned);
    }
    let bytes = package.read_part(&part)?;
    let mut rels = parse_relationships(&part, strip_utf8_bom(&bytes).0)?;
    rels.retain(|r| {
        !r.target_mode
            .as_deref()
            .is_some_and(|m| m.eq_ignore_ascii_case("External"))
    });
    Ok(rels)
}

pub(crate) fn rel_kind(rel: &Relationship) -> Option<&str> {
    let (ns, kind) = rel.rel_type.rsplit_once('/')?;
    match (ns, kind) {
        (REL | STRICT_REL, _)
        | (
            "http://schemas.microsoft.com/office/2017/10/relationships",
            "threadedComment" | "person",
        )
        | (
            "http://schemas.microsoft.com/office/2011/relationships",
            "chartStyle" | "chartColorStyle",
        ) => Some(kind),
        _ => None,
    }
}

pub(crate) fn load_workbook(package: OpcPackage) -> Result<XlsxWorkbook, XlsxError> {
    let package = std::sync::Arc::new(package);
    read_working(&package, &WorkingParts::new(&package))
}

pub(crate) fn read_working(
    package: &std::sync::Arc<OpcPackage>,
    w: &WorkingParts,
) -> Result<XlsxWorkbook, XlsxError> {
    let root = relationships(package, "")?;
    let doc = root
        .iter()
        .find(|r| rel_kind(r) == Some("officeDocument"))
        .ok_or_else(|| {
            xml_err(
                "_rels/.rels",
                "missing internal officeDocument relationship",
            )
        })?;
    let workbook_part = resolve_rel_target("", &doc.target)?;
    let part = workbook_part.as_str();
    let rels = w.rels(part)?;
    let related = |kind: &str| -> Result<Option<String>, XlsxError> {
        Ok(rels
            .iter()
            .find(|r| rel_kind(r) == Some(kind))
            .map(|r| resolve_rel_target(part, &r.target))
            .transpose()?)
    };
    let styles_path = related("styles")?.filter(|p| w.has(p));
    let strings_path = related("sharedStrings")?;
    let styles = match styles_path.as_deref() {
        Some(p) => parse_styles(p, &w.xml(p)?)?,
        None => StylesTable::default(),
    };
    let shared_strings = match &strings_path {
        Some(p) => parse_shared_strings(p, &w.xml(p)?)?,
        None => Vec::new(),
    };
    let metadata_path = related("sheetMetadata")?;
    let dynamic = dynamic_for(w, metadata_path.as_deref())?;
    let mut protection = WorkbookProtection::default();
    let mut date1904 = false;
    let mut full_calc_on_load = false;
    let mut active_tab = None;
    let mut defined_names = Vec::<DefinedNameInfo>::new();
    let mut total_tabs = 0;
    let mut tab_ids = HashSet::new();
    let mut sheets = Vec::new();
    let mut parsed = BTreeMap::new();
    walk(part, &w.xml(part)?, |path, node| {
        let Some(e) = node.tag else {
            if path == "/workbook/definedNames/definedName" {
                defined_names.last_mut().unwrap().formula = text(part, node.content)?;
            }
            return Ok(());
        };
        match path {
            "/workbook/bookViews/workbookView" if active_tab.is_none() => {
                active_tab = Some(number(part, e, "activeTab")?.unwrap_or(0) as usize);
            }
            "/workbook/workbookPr" => date1904 = flag(part, e, "date1904", false)?,
            "/workbook/calcPr" => full_calc_on_load = flag(part, e, "fullCalcOnLoad", false)?,
            "/workbook/workbookProtection" => {
                protection = WorkbookProtection {
                    lock_structure: flag(part, e, "lockStructure", false)?,
                    lock_windows: flag(part, e, "lockWindows", false)?,
                }
            }
            "/workbook/definedNames/definedName" => defined_names.push(DefinedNameInfo {
                name: attr(part, e, "name")?.unwrap_or_default(),
                formula: String::new(),
                local_sheet_id: number(part, e, "localSheetId")?,
                hidden: flag(part, e, "hidden", false)?,
            }),
            "/workbook/sheets/sheet" => {
                total_tabs += 1;
                let sheet_id = number(part, e, "sheetId")?.unwrap_or(0);
                tab_ids.insert(sheet_id);
                let id = relationship_id(part, e, node.resolver)?;
                let rel = rels.iter().find(|r| r.id == id).ok_or_else(|| {
                    xml_err(
                        part,
                        format!("<sheet> internal relationship {id:?} not found"),
                    )
                })?;
                if rel_kind(rel) != Some("worksheet") {
                    return Ok(());
                }
                let part_path = resolve_rel_target(part, &rel.target)?;
                let mut view = SheetViewMeta {
                    workbook_tab_index: total_tabs - 1,
                    sheet_id,
                    name: attr(part, e, "name")?.unwrap_or_default(),
                    visibility: match attr(part, e, "state")?.as_deref() {
                        Some("hidden") => SheetVisibility::Hidden,
                        Some("veryHidden") => SheetVisibility::VeryHidden,
                        _ => SheetVisibility::Visible,
                    },
                    ..Default::default()
                };
                let data = load_sheet(w, &part_path, &mut view, &dynamic)?;
                sheets.push(sheet_info(&part_path, &data));
                parsed.insert(part_path, Arc::new(data));
            }
            _ => {}
        }
        Ok(())
    })?;
    let info = WorkbookInfo {
        date1904,
        sheets,
        shared_string_count: shared_strings.len(),
        digitally_signed: package.is_digitally_signed()?.is_some(),
    };
    let mut wb = XlsxWorkbook {
        package: package.clone(),
        manual_rows: BTreeMap::new(),
        info,
        active_tab: active_tab.unwrap_or_default(),
        shared_strings: Arc::new(shared_strings),
        styles: Arc::new(styles),
        styles_part: styles_path,
        strings_path,
        metadata_path,
        defined_names,
        total_tabs,
        tab_ids,
        workbook_part,
        protection,
        parsed,
        has_importer_incompatible_layout: false,
        full_calc_on_load,
    };
    wb.has_importer_incompatible_layout = incompatible_layout(&wb);
    Ok(wb)
}

fn incompatible_layout(wb: &XlsxWorkbook) -> bool {
    wb.workbook_part != WORKBOOK
        || wb
            .strings_path
            .as_deref()
            .is_some_and(|p| p != "xl/sharedStrings.xml")
        || wb.info.sheets.iter().any(|s| {
            wb.parsed[&s.part_path].incompatible || !s.part_path.starts_with("xl/worksheets/")
        })
}

pub(crate) fn dynamic_for(
    w: &WorkingParts,
    metadata: Option<&str>,
) -> Result<HashSet<u32>, XlsxError> {
    match metadata {
        Some(p) => dynamic_indices(p, &w.xml(p)?),
        None => Ok(HashSet::new()),
    }
}

/// Parses one worksheet with the tab metadata the workbook part gives it.
fn load_sheet(
    w: &WorkingParts,
    part_path: &str,
    view: &mut SheetViewMeta,
    dynamic: &HashSet<u32>,
) -> Result<ParsedSheet, XlsxError> {
    let mut data = parse_sheet(part_path, &w.xml(part_path)?, &view.name, dynamic)?;
    data.view.workbook_tab_index = view.workbook_tab_index;
    data.view.sheet_id = view.sheet_id;
    data.view.name = std::mem::take(&mut view.name);
    data.view.visibility = view.visibility;
    data.rels_path = rels_path_for(part_path);
    crate::sort_filter::read_tables(w, part_path, &mut data)?;
    Ok(data)
}

fn sheet_info(part_path: &str, data: &ParsedSheet) -> SheetInfo {
    let cells = &data.cells;
    SheetInfo {
        name: data.view.name.clone(),
        sheet_id: data.view.sheet_id,
        part_path: part_path.into(),
        max_row: cells.last().map_or(0, |c| c.coord.row),
        max_col: cells.iter().map(|c| c.coord.col).max().unwrap_or(0),
        cell_count: cells.len(),
        formula_count: cells.iter().filter(|c| c.formula.is_some()).count(),
    }
}

/// Reloads only what the step's written parts can change; anything else is shared.
pub(crate) fn reload_working(
    prev: &XlsxWorkbook,
    w: &WorkingParts,
    dirty: &BTreeSet<String>,
    sst_items_changed: bool,
) -> Result<XlsxWorkbook, XlsxError> {
    let book_rels = rels_path_for(&prev.workbook_part);
    if dirty.iter().any(|p| {
        *p == prev.workbook_part || *p == book_rels || p.eq_ignore_ascii_case("_rels/.rels")
    }) {
        return read_working(&prev.package, w);
    }
    let mut next = XlsxWorkbook {
        package: prev.package.clone(),
        info: prev.info.clone(),
        manual_rows: prev.manual_rows.clone(),
        active_tab: prev.active_tab,
        shared_strings: prev.shared_strings.clone(),
        workbook_part: prev.workbook_part.clone(),
        parsed: prev.parsed.clone(),
        protection: prev.protection,
        has_importer_incompatible_layout: prev.has_importer_incompatible_layout,
        styles: prev.styles.clone(),
        styles_part: prev.styles_part.clone(),
        strings_path: prev.strings_path.clone(),
        metadata_path: prev.metadata_path.clone(),
        defined_names: prev.defined_names.clone(),
        total_tabs: prev.total_tabs,
        tab_ids: prev.tab_ids.clone(),
        full_calc_on_load: prev.full_calc_on_load,
    };
    if next.styles_part.is_none() {
        // The relationship can predate its part.
        next.styles_part = w
            .rels(&next.workbook_part)?
            .iter()
            .find(|r| rel_kind(r) == Some("styles"))
            .map(|r| resolve_rel_target(&next.workbook_part, &r.target))
            .transpose()?
            .filter(|p| dirty.contains(p) && w.has(p));
    }
    if let Some(p) = next.styles_part.as_deref().filter(|p| dirty.contains(*p)) {
        next.styles = Arc::new(match w.has(p) {
            true => parse_styles(p, &w.xml(p)?)?,
            false => StylesTable::default(),
        });
    }
    if let Some(p) = next.strings_path.as_deref() {
        if sst_items_changed && dirty.contains(p) {
            next.shared_strings = Arc::new(parse_shared_strings(p, &w.xml(p)?)?);
            next.info.shared_string_count = next.shared_strings.len();
        }
    }
    let all = next
        .metadata_path
        .as_ref()
        .is_some_and(|p| dirty.contains(p));
    let stale: Vec<usize> = (0..next.info.sheets.len())
        .filter(|&i| {
            let d = &prev.parsed[&prev.info.sheets[i].part_path];
            all || dirty.contains(&prev.info.sheets[i].part_path)
                || dirty.contains(&d.rels_path)
                || d.table_paths
                    .iter()
                    .chain(&d.comment_paths)
                    .any(|p| dirty.contains(p))
        })
        .collect();
    if stale.is_empty() {
        return Ok(next);
    }
    let dynamic = dynamic_for(w, next.metadata_path.as_deref())?;
    for i in stale {
        let part_path = next.info.sheets[i].part_path.clone();
        let old = &prev.parsed[&part_path].view;
        let mut view = SheetViewMeta {
            workbook_tab_index: old.workbook_tab_index,
            sheet_id: old.sheet_id,
            name: old.name.clone(),
            visibility: old.visibility,
            ..Default::default()
        };
        let data = load_sheet(w, &part_path, &mut view, &dynamic)?;
        next.info.sheets[i] = sheet_info(&part_path, &data);
        next.parsed.insert(part_path, Arc::new(data));
    }
    next.has_importer_incompatible_layout = incompatible_layout(&next);
    Ok(next)
}

pub(crate) fn read_sheet_internal(
    wb: &XlsxWorkbook,
    sheet: &str,
) -> Result<SheetGridData, XlsxError> {
    let (info, cells) = sheet_cells(wb, sheet)?;
    let cells = cells
        .iter()
        .map(|c| {
            Ok((
                (c.coord.row, c.coord.col),
                cell_data(wb, &info.part_path, c)?,
            ))
        })
        .collect::<Result<_, XlsxError>>()?;
    Ok(SheetGridData {
        name: info.name.clone(),
        max_row: info.max_row,
        max_col: info.max_col,
        cells,
    })
}

pub(crate) fn read_range(
    wb: &XlsxWorkbook,
    target: &SheetTarget,
) -> Result<Vec<CellData>, XlsxError> {
    if !target.range.is_valid() {
        return Err(XlsxError::InvalidAddress(format!(
            "{}:{}",
            target.range.start, target.range.end
        )));
    }
    let (info, _) = sheet_cells(wb, &target.sheet)?;
    wb.parsed[&info.part_path]
        .cells_in(target.range)
        .map(|c| cell_data(wb, &info.part_path, c))
        .collect()
}

pub(crate) fn read_cell(
    wb: &XlsxWorkbook,
    sheet: &str,
    coord: CellCoord,
) -> Result<CellData, XlsxError> {
    if !coord.is_valid() {
        return Err(XlsxError::InvalidAddress(coord.to_a1()));
    }
    let (info, _) = sheet_cells(wb, sheet)?;
    let data = &wb.parsed[&info.part_path];
    match data.cell(coord) {
        Some(c) => cell_data(wb, &info.part_path, c),
        None => {
            let style_index = data.effective_style(coord, None);
            Ok(CellData {
                coord,
                value: CellValue::Empty,
                display: String::new(),
                formula: None,
                formula_hidden: false,
                style_index,
                num_fmt: wb.styles.num_fmt(style_index),
            })
        }
    }
}

/// The sheet's info and its parsed `<c>` elements.
pub(crate) fn sheet_cells<'a>(
    wb: &'a XlsxWorkbook,
    sheet: &str,
) -> Result<(&'a SheetInfo, &'a [RawCell]), XlsxError> {
    let info = wb.info.sheets.iter().find(|s| s.name == sheet);
    let info = info.ok_or_else(|| XlsxError::SheetNotFound(sheet.to_string()))?;
    Ok((info, &wb.parsed[&info.part_path].cells))
}

/// The value a `<c>` stores, resolving `t="s"` through the shared string table.
pub(crate) fn cell_value(
    wb: &XlsxWorkbook,
    part: &str,
    c: &RawCell,
) -> Result<CellValue, XlsxError> {
    Ok(match (c.t.as_deref(), c.v.clone()) {
        (Some("inlineStr"), _) => CellValue::Text(c.inline.clone().unwrap_or_default()),
        (_, None) => CellValue::Empty,
        (Some("s"), Some(v)) => {
            let s = v
                .trim()
                .parse::<usize>()
                .ok()
                .and_then(|i| wb.shared_strings.get(i));
            let missing = || xml_err(part, format!("{}: no shared string {v:?}", c.coord));
            CellValue::Text(s.ok_or_else(missing)?.clone())
        }
        (Some("str"), Some(v)) => CellValue::Text(v),
        (Some("b"), Some(v)) => CellValue::Bool(v == "1" || v.eq_ignore_ascii_case("true")),
        (Some("e"), Some(v)) => CellValue::Error(v),
        (Some("d"), Some(v)) => crate::format::iso_serial(&v, wb.info.date1904)
            .map_or(CellValue::Text(v), CellValue::Number),
        (_, Some(v)) => v
            .trim()
            .parse()
            .map_or(CellValue::Text(v), CellValue::Number),
    })
}

fn cell_data(wb: &XlsxWorkbook, part: &str, c: &RawCell) -> Result<CellData, XlsxError> {
    let value = cell_value(wb, part, c)?;
    let data = &wb.parsed[part];
    let s = data.effective_style(c.coord, c.s);
    let num_fmt = wb.styles.num_fmt(s);
    Ok(CellData {
        coord: c.coord,
        display: format_cell_display(&value, num_fmt.as_deref(), wb.info.date1904),
        value,
        formula: c.formula.clone(),
        formula_hidden: data.protection.protected && wb.styles.hidden(s),
        style_index: s,
        num_fmt,
    })
}

pub(crate) struct Node<'a, 'i> {
    pub(crate) tag: Option<&'a BytesStart<'i>>,
    pub(crate) resolver: &'a NamespaceResolver,
    pub(crate) span: Range<usize>,
    pub(crate) content: &'i str,
}

/// Emit an opening tag and a complete span at close, including for self-closing elements.
/// A foreign namespace breaks the path even when its local names match SpreadsheetML.
pub(crate) fn walk(
    part: &str,
    xml: &str,
    mut visit: impl FnMut(&str, Node) -> Result<(), XlsxError>,
) -> Result<(), XlsxError> {
    let (_, offset) = strip_utf8_bom(xml.as_bytes());
    let mut rd = NsReader::from_str(&xml[offset..]);
    rd.config_mut().expand_empty_elements = true;
    let mut path = String::new();
    let mut stack = Vec::new();
    loop {
        let start = offset + rd.buffer_position() as usize;
        let event = rd.read_event().map_err(|e| xml_err(part, e))?;
        let end = offset + rd.buffer_position() as usize;
        let resolver = rd.resolver();
        match event {
            Event::Start(e) => {
                stack.push((path.len(), start, end));
                let (ns, local) = resolver.resolve_element(e.name());
                path.push('/');
                path.push_str(match ns {
                    ResolveResult::Bound(Namespace(MAIN | STRICT)) => local.as_ref(),
                    ResolveResult::Bound(Namespace(XDA))
                        if local.as_ref() == "dynamicArrayProperties" =>
                    {
                        "xda:dynamicArrayProperties"
                    }
                    _ => "?",
                });
                visit(
                    &path,
                    Node {
                        tag: Some(&e),
                        resolver,
                        span: start..end,
                        content: "",
                    },
                )?;
            }
            Event::End(_) => {
                let (len, open, body) = stack
                    .pop()
                    .ok_or_else(|| xml_err(part, "unexpected closing tag"))?;
                visit(
                    &path,
                    Node {
                        tag: None,
                        resolver,
                        span: open..end,
                        content: &xml[body..start],
                    },
                )?;
                path.truncate(len);
            }
            Event::Eof if !stack.is_empty() => {
                return Err(xml_err(part, format!("unterminated {path}")))
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

pub(crate) fn relationship_id(
    part: &str,
    e: &BytesStart,
    resolver: &NamespaceResolver,
) -> Result<String, XlsxError> {
    for a in e.attributes() {
        let a = a.map_err(|err| xml_err(part, err))?;
        let (ns, local) = resolver.resolve_attribute(a.key);
        if local.as_ref() == "id" && matches!(ns, ResolveResult::Bound(Namespace(REL | STRICT_REL)))
        {
            return Ok(a
                .normalized_value(XmlVersion::Implicit1_0)
                .map_err(|err| xml_err(part, err))?
                .into_owned());
        }
    }
    Err(xml_err(part, "<sheet> missing relationship r:id"))
}

pub(crate) fn number(part: &str, e: &BytesStart, key: &str) -> Result<Option<u32>, XlsxError> {
    attr(part, e, key)?
        .map(|s| {
            s.parse()
                .map_err(|_| xml_err(part, format!("invalid {key}={s:?}")))
        })
        .transpose()
}

pub(crate) fn flag(
    part: &str,
    e: &BytesStart,
    key: &str,
    default: bool,
) -> Result<bool, XlsxError> {
    Ok(attr(part, e, key)?.map_or(default, |s| matches!(s.as_str(), "1" | "true" | "on")))
}

fn text(part: &str, body: &str) -> Result<String, XlsxError> {
    if !body.contains('<') && !body.contains('\r') {
        return Ok(unescape(body).map_err(|e| xml_err(part, e))?.into_owned());
    }
    // quick-xml strips a leading U+FEFF as a document BOM and shifts buffer_position() by 3 bytes.
    // Inside element character data, U+FEFF is ordinary text and must be preserved verbatim.
    let trimmed = body.trim_start_matches('\u{FEFF}');
    let leading_bom_count = (body.len() - trimmed.len()) / '\u{FEFF}'.len_utf8();
    let mut rd = Reader::from_str(trimmed);
    let mut out = String::with_capacity(body.len());
    for _ in 0..leading_bom_count {
        out.push('\u{FEFF}');
    }
    loop {
        let start = rd.buffer_position() as usize;
        match rd.read_event().map_err(|e| xml_err(part, e))? {
            Event::Text(t) => out.push_str(&t.xml10_content()),
            Event::CData(t) => out.push_str(&t.xml10_content()),
            Event::GeneralRef(_) => {
                let raw = &trimmed[start..rd.buffer_position() as usize];
                out.push_str(&unescape(raw).map_err(|e| xml_err(part, e))?);
            }
            Event::Eof => return Ok(out),
            _ => {}
        }
    }
}

fn parse_shared_strings(part: &str, xml: &str) -> Result<Vec<String>, XlsxError> {
    let mut out = Vec::new();
    walk(part, xml, |path, node| {
        match (path, node.tag) {
            ("/sst/si", Some(_)) => out.push(String::new()),
            ("/sst/si/t" | "/sst/si/r/t", None) => out
                .last_mut()
                .unwrap()
                .push_str(&unescape_xstring(&text(part, node.content)?)),
            _ => {}
        }
        Ok(())
    })?;
    Ok(out)
}

/// cm and metadata type indices are one-based. rc@v indexes futureMetadata from zero.
fn dynamic_indices(part: &str, xml: &str) -> Result<HashSet<u32>, XlsxError> {
    let (mut type_id, mut dynamic_type, mut cm) = (0, None, 0);
    let mut future = false;
    let mut blocks = Vec::new();
    let mut records = Vec::new();
    walk(part, xml, |path, node| {
        let Some(e) = node.tag else {
            return Ok(());
        };
        match path {
            "/metadata/metadataTypes/metadataType" => {
                type_id += 1;
                if attr(part, e, "name")?.as_deref() == Some("XLDAPR") {
                    dynamic_type = Some(type_id);
                }
            }
            "/metadata/futureMetadata" => {
                future = attr(part, e, "name")?.as_deref() == Some("XLDAPR")
            }
            "/metadata/futureMetadata/bk" if future => blocks.push(false),
            "/metadata/futureMetadata/bk/extLst/ext/xda:dynamicArrayProperties" if future => {
                *blocks.last_mut().unwrap() = flag(part, e, "fDynamic", true)?;
            }
            "/metadata/cellMetadata/bk" => cm += 1,
            "/metadata/cellMetadata/bk/rc" => records.push((
                cm,
                number(part, e, "t")?,
                number(part, e, "v")?.unwrap_or(0),
            )),
            _ => {}
        }
        Ok(())
    })?;
    Ok(records
        .into_iter()
        .filter_map(|(cm, t, v)| {
            (dynamic_type.is_some()
                && t == dynamic_type
                && (blocks.is_empty() || blocks.get(v as usize) == Some(&true)))
            .then_some(cm)
        })
        .collect())
}

pub(crate) fn decimal(part: &str, e: &BytesStart, key: &str) -> Result<Option<f64>, XlsxError> {
    Ok(attr(part, e, key)?.and_then(|s| s.parse().ok()))
}

fn outline(part: &str, e: &BytesStart) -> Result<Option<(u8, bool)>, XlsxError> {
    let level = number(part, e, "outlineLevel")?.unwrap_or(0) as u8;
    let collapsed = flag(part, e, "collapsed", false)?;
    Ok((level > 0 || collapsed).then_some((level, collapsed)))
}

pub(crate) fn parse_sheet(
    part: &str,
    xml: &str,
    name: &str,
    dynamic: &HashSet<u32>,
) -> Result<ParsedSheet, XlsxError> {
    let mut data = ParsedSheet {
        summary_below: true,
        view: SheetViewMeta {
            show_grid_lines: true,
            ..Default::default()
        },
        ..Default::default()
    };
    let mut col_spans = Vec::new();
    let mut filter = crate::sort_filter::FilterReader::default();
    let mut first_view = true;
    let mut first_selection = true;
    let mut seen = HashSet::new();
    let (mut row, mut col) = (0, 0);
    walk(part, xml, |path, node| {
        let span = node.span;
        match (path, node.tag) {
            ("/worksheet/sheetViews/sheetView", Some(e)) if first_view => {
                data.view.top_left = attr(part, e, "topLeftCell")?
                    .as_deref()
                    .and_then(CellCoord::from_a1);
                data.view.show_grid_lines = flag(part, e, "showGridLines", true)?;
            }
            ("/worksheet/sheetFormatPr", Some(e)) => {
                data.view.default_row_height = decimal(part, e, "defaultRowHeight")?;
                data.view.default_col_width = decimal(part, e, "defaultColWidth")?;
            }
            ("/worksheet/sheetViews/sheetView", None) => first_view = false,
            ("/worksheet/sheetViews/sheetView/selection", Some(e))
                if first_view && first_selection =>
            {
                first_selection = false;
                data.view.active_cell = attr(part, e, "activeCell")?
                    .as_deref()
                    .and_then(CellCoord::from_a1);
                data.view.selection = attr(part, e, "sqref")?
                    .as_deref()
                    .and_then(|s| s.split_whitespace().next())
                    .and_then(CellRange::parse);
            }
            ("/worksheet/sheetPr/tabColor", Some(e)) => {
                data.view.tab_color = crate::styles::color(part, e)?
            }
            ("/worksheet/sheetViews/sheetView/pane", Some(e)) if first_view => {
                if matches!(
                    attr(part, e, "state")?.as_deref(),
                    Some("frozen" | "frozenSplit")
                ) {
                    let rows = decimal(part, e, "ySplit")?.unwrap_or_default() as u32;
                    let cols = decimal(part, e, "xSplit")?.unwrap_or_default() as u32;
                    if rows != 0 || cols != 0 {
                        data.view.freeze = Some(FreezePane {
                            rows,
                            cols,
                            top_left: attr(part, e, "topLeftCell")?
                                .as_deref()
                                .and_then(CellCoord::from_a1),
                        });
                    }
                }
            }
            ("/worksheet/mergeCells/mergeCell", Some(e)) => {
                data.view
                    .merges
                    .extend(attr(part, e, "ref")?.as_deref().and_then(CellRange::parse));
            }
            ("/worksheet/cols/col", Some(e)) => {
                if let (Some(min), Some(max)) = (number(part, e, "min")?, number(part, e, "max")?) {
                    let cols = min.max(1)..=max.min(CellCoord::MAX_COL);
                    if flag(part, e, "hidden", false)? {
                        data.view.hidden_cols.extend(cols.clone());
                    }
                    if let Some(w) = decimal(part, e, "width")? {
                        data.view.col_widths.extend(cols.clone().map(|i| (i, w)));
                    }
                    col_spans.push((*cols.start(), *cols.end(), number(part, e, "style")?));
                    if let Some(o) = outline(part, e)? {
                        data.view.col_outline.extend(cols.map(|i| (i, o)));
                    }
                }
            }
            ("/worksheet/dimension", None) => data.dimension_span = Some(span),
            ("/worksheet/sheetData", None) => data.sheet_data_span = Some(span),
            ("/worksheet/sheetProtection", Some(e)) => {
                data.protection = SheetProtection {
                    protected: flag(part, e, "sheet", false)?,
                    select_locked_cells: flag(part, e, "selectLockedCells", false)?,
                    select_unlocked_cells: flag(part, e, "selectUnlockedCells", false)?,
                    format_cells: flag(part, e, "formatCells", true)?,
                    format_columns: flag(part, e, "formatColumns", true)?,
                    format_rows: flag(part, e, "formatRows", true)?,
                    insert_columns: flag(part, e, "insertColumns", true)?,
                    delete_columns: flag(part, e, "deleteColumns", true)?,
                    objects: flag(part, e, "objects", false)?,
                    scenarios: flag(part, e, "scenarios", false)?,
                    insert_rows: flag(part, e, "insertRows", true)?,
                    delete_rows: flag(part, e, "deleteRows", true)?,
                    sort: flag(part, e, "sort", true)?,
                    auto_filter: flag(part, e, "autoFilter", true)?,
                }
            }
            ("/worksheet/sheetProtection", None) => data.protection_span = Some(span),
            ("/worksheet/sheetData/row", Some(e)) => {
                let r = number(part, e, "r")?;
                row = r.unwrap_or(row + 1);
                col = 0;
                if !(1..=CellCoord::MAX_ROW).contains(&row) {
                    return Err(xml_err(part, format!("invalid row {row}")));
                }
                data.incompatible |= r.is_none();
                if let Some(ht) = decimal(part, e, "ht")? {
                    data.view.row_heights.insert(row, ht);
                }
                if let Some(o) = outline(part, e)? {
                    data.view.row_outline.insert(row, o);
                }
                if flag(part, e, "hidden", false)? {
                    data.view.hidden_rows.insert(row);
                }
                if flag(part, e, "customFormat", false)? {
                    if let Some(s) = number(part, e, "s")? {
                        data.row_styles.insert(row, s);
                    }
                }
            }
            ("/worksheet/sheetData/row", None) => {
                data.rows.insert(row, span);
            }
            ("/worksheet/sheetData/row/c", Some(e)) => {
                let coord = if let Some(r) = attr(part, e, "r")? {
                    CellCoord::from_a1(&r)
                        .ok_or_else(|| xml_err(part, format!("bad cell reference {r:?}")))?
                } else {
                    data.incompatible = true;
                    CellCoord::new(row, col + 1)
                        .ok_or_else(|| xml_err(part, format!("row {row} exceeds XFD")))?
                };
                if coord.row != row {
                    return Err(xml_err(part, format!("{coord} does not match row {row}")));
                }
                if !seen.insert(coord) {
                    return Err(xml_err(part, format!("duplicate cell {coord}")));
                }
                col = coord.col;
                data.cells.push(RawCell {
                    coord,
                    t: attr(part, e, "t")?,
                    s: number(part, e, "s")?,
                    cm: number(part, e, "cm")?,
                    formula: None,
                    formula_kind: None,
                    v: None,
                    inline: None,
                    tag_end: span.end,
                    span,
                    f_span: None,
                    v_span: None,
                    is_span: None,
                });
            }
            ("/worksheet/sheetData/row/c", None) => data.cells.last_mut().unwrap().span = span,
            ("/worksheet/sheetData/row/c/v", None) => {
                let c = data.cells.last_mut().unwrap();
                c.v_span = Some(span);
                if !node.content.is_empty() || c.t.as_deref() == Some("str") {
                    c.v = Some(text(part, node.content)?);
                }
            }
            ("/worksheet/sheetData/row/c/is", None) => {
                data.cells.last_mut().unwrap().is_span = Some(span)
            }
            ("/worksheet/sheetData/row/c/is/t" | "/worksheet/sheetData/row/c/is/r/t", None) => {
                let c = data.cells.last_mut().unwrap();
                c.inline
                    .get_or_insert_default()
                    .push_str(&unescape_xstring(&text(part, node.content)?));
            }
            ("/worksheet/sheetData/row/c/f", Some(e)) => {
                let c = data.cells.last_mut().unwrap();
                let ref_range = attr(part, e, "ref")?.and_then(|r| CellRange::parse(&r));
                c.formula_kind = Some(match attr(part, e, "t")?.as_deref() {
                    Some("shared") => {
                        let si = number(part, e, "si")?.ok_or_else(|| {
                            xml_err(part, format!("{}: missing shared formula si", c.coord))
                        })?;
                        FormulaKind::SharedMaster { si, ref_range }
                    }
                    Some("dataTable") => FormulaKind::DataTable { ref_range },
                    _ if c.cm.is_some_and(|id| dynamic.contains(&id)) => {
                        data.incompatible |= c.cm != Some(1);
                        FormulaKind::DynamicArray {
                            ref_range,
                            cm: c.cm,
                        }
                    }
                    Some("array") => FormulaKind::ArrayCse { ref_range },
                    _ => FormulaKind::Normal,
                });
            }
            ("/worksheet/sheetData/row/c/f", None) => {
                let c = data.cells.last_mut().unwrap();
                let formula = text(part, node.content)?;
                if let Some(FormulaKind::SharedMaster { si, .. }) = c.formula_kind {
                    if formula.trim().is_empty() {
                        c.formula_kind = Some(FormulaKind::SharedFollower { si });
                    }
                }
                c.formula = Some(formula);
                c.f_span = Some(span);
            }
            (_, Some(e)) => {
                // A missing id never matches, so a later lookup reports the dangling drawing.
                let rid = || relationship_id(part, e, node.resolver).unwrap_or_default();
                match path {
                    "/worksheet/legacyDrawing" => data.legacy_drawing_rid = Some(rid()),
                    "/worksheet/legacyDrawingHF" => data.legacy_drawing_hf_rid = Some(rid()),
                    "/worksheet/sheetPr/outlinePr" => {
                        data.summary_below = flag(part, e, "summaryBelow", true)?
                    }
                    _ => {}
                }
                filter.read(part, path, e)?
            }
            _ => {}
        }
        Ok(())
    })?;
    filter.finish(&mut data.view, FilterOwner::Worksheet);
    link_shared(name, &mut data.cells)?;
    if !data.cells.windows(2).all(|w| w[0].coord < w[1].coord) {
        data.cells.sort_unstable_by_key(|c| c.coord);
    }
    data.col_styles = paint_runs(col_spans);
    // Hints only: a false positive costs a parse, never a skipped object.
    let span = data.sheet_data_span.clone();
    let outside = |needle: &str| match &span {
        Some(s) => xml[..s.start].contains(needle) || xml[s.end..].contains(needle),
        None => xml.contains(needle),
    };
    data.has_cf = outside("conditionalFormatting");
    data.has_dv = outside("dataValidation");
    data.has_hyperlinks = outside("hyperlink");
    data.has_sparklines = outside("sparklineGroup");
    Ok(data)
}

fn link_shared(sheet: &str, cells: &mut [RawCell]) -> Result<(), XlsxError> {
    let error = |c: &RawCell, si, detail: &str| XlsxError::SharedFormulaError {
        sheet: sheet.into(),
        si,
        coord: c.coord.to_a1(),
        detail: detail.into(),
    };
    let mut masters = BTreeMap::new();
    for c in cells.iter() {
        if let Some(FormulaKind::SharedMaster { si, .. }) = c.formula_kind {
            if masters
                .insert(si, (c.coord, c.formula.clone().unwrap()))
                .is_some()
            {
                return Err(error(c, si, "duplicate master"));
            }
        }
    }
    for c in cells {
        if let Some(FormulaKind::SharedFollower { si }) = c.formula_kind {
            let (from, formula) = masters
                .get(&si)
                .ok_or_else(|| error(c, si, "missing master"))?;
            c.formula = Some(shift_formula(formula, *from, c.coord));
        }
    }
    Ok(())
}

pub(crate) fn attr(part: &str, e: &BytesStart, local: &str) -> Result<Option<String>, XlsxError> {
    for a in e.attributes() {
        let a = a.map_err(|err| xml_err(part, err))?;
        if a.key.as_ref() == local {
            let value = a.normalized_value(XmlVersion::Implicit1_0);
            return Ok(Some(value.map_err(|err| xml_err(part, err))?.into_owned()));
        }
    }
    Ok(None)
}

pub(crate) fn xml_err(part: &str, message: impl std::fmt::Display) -> XlsxError {
    XlsxError::Xml {
        part: part.to_string(),
        message: message.to_string(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use bitefoundry_opc::{OpcConfig, PackagePatch};

    fn fixture(sheet: &str, styles: &str, metadata: Option<&str>) -> XlsxWorkbook {
        let package = create_blank_package().unwrap();
        let mut patch = PackagePatch::default();
        patch.replace(
            SHEET1,
            format!("\u{feff}<worksheet xmlns=\"{MAIN}\">{sheet}</worksheet>"),
        );
        patch.replace(
            STYLES,
            format!("\u{feff}<styleSheet xmlns=\"{MAIN}\">{styles}</styleSheet>"),
        );
        if let Some(xml) = metadata {
            let path = rels_path_for(WORKBOOK);
            let rels=package.read_part_xml_utf8(&path).unwrap().replace("</Relationships>",&format!(r#"<Relationship Id="meta" Type="{REL}/sheetMetadata" Target="data/arrays.xml"/></Relationships>"#));
            patch.replace(path, rels);
            patch.add(
                "xl/data/arrays.xml",
                format!("\u{feff}<metadata xmlns=\"{MAIN}\" xmlns:xda=\"{XDA}\">{xml}</metadata>"),
            );
        }
        XlsxWorkbook::from_bytes(
            package.save_patched_to_bytes(&patch).unwrap(),
            OpcConfig::default(),
        )
        .unwrap()
    }

    #[test]
    fn create_blank() {
        let wb = XlsxWorkbook::create_blank().unwrap();
        assert_eq!(wb.package.entry_names().len(), 6);
        assert_eq!(wb.sheet_names(), ["Sheet1"]);
        let view = wb.view_meta();
        assert_eq!(view.active_tab, 0);
        assert_eq!(view.sheets[0].visibility, SheetVisibility::Visible);
        assert_eq!(view.sheets[0].active_cell, CellCoord::from_a1("A1"));
        assert_eq!(view.sheets[0].selection, CellRange::parse("A1"));
        assert!(wb.read_sheet("Sheet1").unwrap().cells.is_empty());
        assert!(!wb.has_importer_incompatible_layout());
        let reopened =
            XlsxWorkbook::from_bytes(wb.source_bytes().to_vec(), OpcConfig::default()).unwrap();
        assert_eq!(wb.info(), reopened.info());
        #[cfg(feature = "calc")]
        ironcalc::import::load_from_xlsx_bytes(wb.source_bytes(), "blank", "en", "UTC").unwrap();
    }

    #[test]
    fn first_view_selection_and_hidden_dimensions() {
        let wb = fixture(
            r#"<sheetViews><sheetView workbookViewId="0" topLeftCell="C3">
            <selection activeCell="D5" sqref="D5:F8 H9"/><selection activeCell="A1" sqref="A1"/>
            </sheetView><sheetView workbookViewId="1" topLeftCell="E5"><selection activeCell="Z1"/></sheetView></sheetViews>
            <cols><col min="0" max="2" hidden="true"/><col min="3" max="5" hidden="0"/>
            <col min="16384" max="4294967295" hidden="1"/></cols>
            <sheetData><row r="4" hidden="1"/><row r="7" hidden="true"/><row r="8" hidden="false"/></sheetData>"#,
            "",
            None,
        );
        let view = &wb.view_meta().sheets[0];
        assert_eq!(view.top_left, CellCoord::from_a1("C3"));
        assert_eq!(view.active_cell, CellCoord::from_a1("D5"));
        assert_eq!(view.selection, CellRange::parse("D5:F8"));
        assert_eq!(view.hidden_cols, [1, 2, 16384].into());
        assert_eq!(view.hidden_rows, [4, 7].into());
    }

    #[test]
    fn importer_layout_flags() {
        let package = create_blank_package().unwrap();
        let mut patch = PackagePatch::default();
        patch.remove(STYLES);
        let wb = XlsxWorkbook::from_bytes(
            package.save_patched_to_bytes(&patch).unwrap(),
            OpcConfig::default(),
        )
        .unwrap();
        assert!(wb.has_importer_incompatible_layout());
        for row in [
            r#"<row r="1"><c/></row>"#,
            "<row/>",
            r#"<row><c r="A1"/></row>"#,
        ] {
            let wb = fixture(&format!("<sheetData>{row}</sheetData>"), "", None);
            assert!(wb.has_importer_incompatible_layout(), "{row}");
        }
    }

    #[test]
    fn e2_bom_offsets_implicit_coordinates_and_extensions() {
        let body = r#"<dimension ref="A1:D3"/><sheetData><row/><row><c><f>2+3</f><v>5</v></c><c r="C2"/><c t="inlineStr"><is><t>한</t></is></c><c xmlns="foreign" r="Z2"/><extLst><c r="Z2"/></extLst></row><row><c/></row></sheetData><extLst><c r="Z9"/></extLst><sheetProtection sheet="1"/>"#;
        let wb = fixture(body, "", None);
        let xml = wb.package.read_part_xml_utf8(SHEET1).unwrap();
        let data = &wb.parsed[SHEET1];
        assert!(wb.has_importer_incompatible_layout());
        let coords: Vec<_> = data.cells.iter().map(|c| c.coord.to_a1()).collect();
        assert_eq!(coords, ["A2", "C2", "D2", "A3"]);
        let a = &data.cells[0];
        let d = &data.cells[2];
        let slice = |range: &Option<Range<usize>>| &xml[range.clone().unwrap()];
        assert_eq!(slice(&data.dimension_span), r#"<dimension ref="A1:D3"/>"#);
        assert_eq!(
            slice(&data.protection_span),
            r#"<sheetProtection sheet="1"/>"#
        );
        assert!(slice(&data.sheet_data_span).starts_with("<sheetData>"));
        assert!(slice(&data.sheet_data_span).ends_with("</sheetData>"));
        assert_eq!(&xml[data.rows[&1].clone()], "<row/>");
        assert_eq!(&xml[data.rows[&3].clone()], "<row><c/></row>");
        assert_eq!(&xml[a.span.clone()], "<c><f>2+3</f><v>5</v></c>");
        assert_eq!(&xml[a.span.start..a.tag_end], "<c>");
        assert_eq!(slice(&a.f_span), "<f>2+3</f>");
        assert_eq!(slice(&a.v_span), "<v>5</v>");
        assert_eq!(slice(&d.is_span), "<is><t>한</t></is>");
    }

    #[test]
    fn e2_bad_coordinates() {
        for (cells, detail) in [
            (r#"<c r="B1"/><c r="B1"/>"#, "duplicate"),
            (r#"<c r="B2"/>"#, "row 1"),
            (r#"<c r="XFE1"/>"#, "bad cell"),
        ] {
            let xml = format!(
                r#"<worksheet xmlns="{MAIN}"><sheetData><row>{cells}</row></sheetData></worksheet>"#
            );
            assert!(
                matches!(parse_sheet(SHEET1,&xml,"Sheet1",&HashSet::new()),Err(XlsxError::Xml{message,..}) if message.contains(detail))
            );
        }
    }

    #[test]
    fn e2_strict_relocated_parts_relationship_ids_and_external_targets() {
        let build = |ns: &str, mode: &str| {
            let root = format!(
                r#"<Relationships><Relationship Id="book" Type="{STRICT_REL}/officeDocument" Target="/folder/book.xml"/></Relationships>"#
            );
            let book = format!(
                r#"<workbook xmlns="{STRICT}" xmlns:link="{ns}" xmlns:other="other"><workbookProtection lockStructure="true" lockWindows="1"/><sheets><sheet name="Data" sheetId="7" other:id="bad" link:id="ws"/></sheets></workbook>"#
            );
            let links = format!(
                r#"<Relationships><Relationship Id="ws" Type="{STRICT_REL}/worksheet" Target="../tab.xml" {mode}/><Relationship Id="s" Type="{STRICT_REL}/sharedStrings" Target="text.xml"/><Relationship Id="remote" Type="{STRICT_REL}/styles" Target="https://example.invalid/styles.xml" TargetMode="External"/><Relationship Id="fmt" Type="{STRICT_REL}/styles" Target="formats.xml"/></Relationships>"#
            );
            let sheet = format!(
                r#"<x:worksheet xmlns:x="{STRICT}"><x:sheetData><x:row r="1"><x:c r="A1" t="s"><x:v>0</x:v></x:c><x:c r="B1"><x:v>2</x:v></x:c></x:row></x:sheetData></x:worksheet>"#
            );
            let strings = format!(r#"<sst xmlns="{STRICT}"><si><t>_x005F_x000A_</t></si></sst>"#);
            let styles = format!(
                r#"<styleSheet xmlns="{STRICT}"><cellXfs><xf numFmtId="2"/></cellXfs></styleSheet>"#
            );
            let bom = |s: &str| format!("\u{feff}{s}").into_bytes();
            load_workbook(
                OpcPackage::create(&[
                    ("[Content_Types].xml", b"<Types/>"),
                    ("_rels/.rels", &bom(&root)),
                    ("folder/book.xml", &bom(&book)),
                    ("folder/_rels/book.xml.rels", &bom(&links)),
                    ("tab.xml", &bom(&sheet)),
                    ("folder/text.xml", &bom(&strings)),
                    ("folder/formats.xml", &bom(&styles)),
                ])
                .unwrap(),
            )
        };
        let wb = build(STRICT_REL, "").unwrap();
        assert_eq!(wb.info().sheets[0].sheet_id, 7);
        assert!(wb.has_importer_incompatible_layout());
        assert!(wb.workbook_protection().lock_structure && wb.workbook_protection().lock_windows);
        let grid = wb.read_sheet("Data").unwrap();
        assert_eq!(grid.cells[&(1, 1)].display, "_x000A_");
        assert_eq!(grid.cells[&(1, 2)].display, "2.00");
        assert!(
            matches!(build("wrong",""),Err(XlsxError::Xml{message,..}) if message.contains("r:id"))
        );
        assert!(
            matches!(build(STRICT_REL,r#"TargetMode="External""#),Err(XlsxError::Xml{message,..}) if message.contains("internal"))
        );
    }

    #[test]
    fn hidden_formulas_masked_only_in_protected_public_views() {
        let styles = r#"<cellXfs><xf><protection hidden="1"/></xf><xf><protection locked="0"/></xf></cellXfs>"#;
        let sheet = r#"<sheetData><row r="1"><c r="A1"><f>1+1</f><v>2</v></c><c r="B1" s="1"><f>2+2</f></c></row></sheetData>"#;
        let wb = fixture(
            &format!(r#"{sheet}<sheetProtection sheet="1" sort="0" selectLockedCells="1"/>"#),
            styles,
            None,
        );
        let target = SheetTarget::parse("Sheet1!A1", None).unwrap();
        let a1 = target.range.start;
        let protection = wb.sheet_protection("Sheet1").unwrap();
        assert!(protection.select_locked_cells && !protection.sort && protection.format_cells);
        assert!(wb.is_cell_locked("Sheet1", a1).unwrap());
        assert!(!wb
            .is_cell_locked("Sheet1", CellCoord::from_a1("B1").unwrap())
            .unwrap());
        let grid = wb.read_sheet("Sheet1").unwrap();
        assert_eq!(grid.cells[&(1, 2)].formula.as_deref(), Some("2+2"));
        for c in [
            grid.cells[&(1, 1)].clone(),
            wb.get_range(&target).unwrap().remove(0),
            wb.get_cell("Sheet1", a1).unwrap(),
        ] {
            assert!(c.formula_hidden && c.formula.is_none());
            assert_eq!(c.display, "2");
        }
        assert_eq!(
            wb.read_sheet_internal("Sheet1").unwrap().cells[&(1, 1)]
                .formula
                .as_deref(),
            Some("1+1")
        );
        let visible = fixture(sheet, styles, None).get_cell("Sheet1", a1).unwrap();
        assert!(!visible.formula_hidden);
        assert_eq!(visible.formula.as_deref(), Some("1+1"));
    }

    #[test]
    fn shared_followers_shift_mixed_refs_and_skip_literals() {
        assert_eq!(
            shift_formula(
                "SUM(B:$C,$2:3)",
                CellCoord::new(1, 1).unwrap(),
                CellCoord::new(2, 3).unwrap()
            ),
            "SUM(D:$C,$2:4)"
        );
        let sheet = r#"<sheetData><row r="2"><c r="B2"><f t="shared" si="5" ref="B2:D4">SUM(A1:B2,$A1,A$1,$A$1,'Q1!Plan'!A1,'O''Brien'!C4,"A1",LOG10(A1),A1!A1)</f></c></row><row r="4"><c r="D4"><f t="shared" si="5"/></c></row></sheetData>"#;
        let wb = fixture(sheet, "", None);
        let raw = &wb.parsed[SHEET1].cells;
        assert!(matches!(
            raw[0].formula_kind,
            Some(FormulaKind::SharedMaster {
                si: 5,
                ref_range: Some(_)
            })
        ));
        assert_eq!(
            raw[1].formula_kind,
            Some(FormulaKind::SharedFollower { si: 5 })
        );
        assert_eq!(
            raw[1].formula.as_deref(),
            Some(r#"SUM(C3:D4,$A3,C$1,$A$1,'Q1!Plan'!C3,'O''Brien'!E6,"A1",LOG10(C3),A1!C3)"#)
        );
        let bad = format!(
            r#"<worksheet xmlns="{MAIN}"><sheetData><row><c><f t="shared" si="5"/></c></row></sheetData></worksheet>"#
        );
        assert!(matches!(
            parse_sheet("other.xml", &bad, "Other", &HashSet::new()),
            Err(XlsxError::SharedFormulaError { si: 5, .. })
        ));
    }

    #[test]
    fn cse_and_dynamic_arrays_follow_metadata_indices() {
        let metadata = r#"<metadataTypes><metadataType name="OTHER"/><metadataType name="XLDAPR"/></metadataTypes>
        <futureMetadata name="XLDAPR"><bk><extLst><ext><xda:dynamicArrayProperties fDynamic="1"/></ext></extLst></bk></futureMetadata>
        <cellMetadata><bk><rc t="1" v="0"/></bk><bk><rc t="2" v="0"/></bk></cellMetadata>"#;
        let wb = fixture(
            r#"<sheetData><row r="1"><c r="A1" cm="1"><f t="array" ref="A1:A2">B1:B2</f></c><c r="C1" cm="2"><f t="array" ref="C1:C2">SEQUENCE(2)</f></c></row></sheetData>"#,
            "",
            Some(metadata),
        );
        let cells = &wb.parsed[SHEET1].cells;
        assert_eq!(
            wb.array_ranges(1),
            [
                (cells[0].coord, CellRange::parse("A1:A2").unwrap(), false),
                (cells[1].coord, CellRange::parse("C1:C2").unwrap(), true),
            ]
        );
        assert!(wb.array_ranges(99).is_empty());
        assert_eq!(
            cells[0].formula_kind,
            Some(FormulaKind::ArrayCse {
                ref_range: CellRange::parse("A1:A2")
            })
        );
        assert_eq!(
            cells[1].formula_kind,
            Some(FormulaKind::DynamicArray {
                ref_range: CellRange::parse("C1:C2"),
                cm: Some(2)
            })
        );
        assert!(wb.has_importer_incompatible_layout());
    }

    #[test]
    fn sheet_format_and_grid_lines_default_like_excel() {
        let view = |body: &str| {
            let xml = format!(r#"<worksheet xmlns="{MAIN}">{body}<sheetData/></worksheet>"#);
            parse_sheet(SHEET1, &xml, "Sheet1", &HashSet::new())
                .unwrap()
                .view
        };
        let plain = view("");
        assert!(plain.show_grid_lines && plain.default_row_height.is_none());
        let v = view(
            r#"<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="18" defaultColWidth="12.5"/>"#,
        );
        assert_eq!(
            (v.show_grid_lines, v.default_row_height, v.default_col_width),
            (false, Some(18.0), Some(12.5))
        );
    }
}
