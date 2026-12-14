use crate::format::format_cell_display;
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
use quick_xml::{NsReader, XmlVersion};
use std::collections::{BTreeMap, HashSet};
use std::ops::Range;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const XDA: &str = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
const WORKBOOK: &str = "xl/workbook.xml";
const STYLES: &str = "xl/styles.xml";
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
    let styles = format!(
        r#"<styleSheet xmlns="{MAIN}">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"#
    );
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
pub(crate) struct StylesTable {
    custom_num_fmts: BTreeMap<u32, String>,
    cell_xfs: Vec<CellXf>,
}

struct CellXf {
    num_fmt_id: u32,
    locked: bool,
    hidden: bool,
}

impl StylesTable {
    fn xf(&self, s: Option<u32>) -> Option<&CellXf> {
        self.cell_xfs.get(s.unwrap_or(0) as usize)
    }

    pub(crate) fn locked(&self, s: Option<u32>) -> bool {
        self.xf(s).is_none_or(|xf| xf.locked)
    }

    fn num_fmt(&self, s: Option<u32>) -> Option<String> {
        let id = self.xf(s)?.num_fmt_id;
        let custom = self.custom_num_fmts.get(&id).cloned();
        custom.or_else(|| builtin_num_fmt(id).map(str::to_string))
    }
}

#[derive(Default)]
pub(crate) struct ParsedSheet {
    pub(crate) view: SheetViewMeta,
    pub(crate) cells: Vec<RawCell>,
    pub(crate) rows: BTreeMap<u32, Range<usize>>,
    pub(crate) sheet_data_span: Option<Range<usize>>,
    pub(crate) dimension_span: Option<Range<usize>>,
    pub(crate) protection: SheetProtection,
    pub(crate) protection_span: Option<Range<usize>>,
    incompatible: bool,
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

fn relationships(package: &OpcPackage, source: &str) -> Result<Vec<Relationship>, XlsxError> {
    let part = rels_path_for(source);
    let bytes = package.read_part(&part)?;
    let mut rels = parse_relationships(&part, strip_utf8_bom(&bytes).0)?;
    rels.retain(|r| {
        !r.target_mode
            .as_deref()
            .is_some_and(|m| m.eq_ignore_ascii_case("External"))
    });
    Ok(rels)
}

fn rel_kind(rel: &Relationship) -> Option<&str> {
    let (ns, kind) = rel.rel_type.rsplit_once('/')?;
    matches!(ns, REL | STRICT_REL).then_some(kind)
}

pub(crate) fn load_workbook(package: OpcPackage) -> Result<XlsxWorkbook, XlsxError> {
    let root = relationships(&package, "")?;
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
    let rels = relationships(&package, part)?;
    let related = |kind: &str| -> Result<Option<String>, XlsxError> {
        Ok(rels
            .iter()
            .find(|r| rel_kind(r) == Some(kind))
            .map(|r| resolve_rel_target(part, &r.target))
            .transpose()?)
    };
    let styles_path = related("styles")?.filter(|p| package.has_part(p));
    let strings_path = related("sharedStrings")?;
    let mut incompatible = part != WORKBOOK
        || styles_path.as_deref() != Some(STYLES)
        || strings_path
            .as_deref()
            .is_some_and(|p| p != "xl/sharedStrings.xml");
    let styles = match styles_path {
        Some(p) => parse_styles(&p, &package.read_part_xml_utf8(&p)?)?,
        None => StylesTable::default(),
    };
    let shared_strings = match strings_path {
        Some(p) => parse_shared_strings(&p, &package.read_part_xml_utf8(&p)?)?,
        None => Vec::new(),
    };
    let dynamic = match related("sheetMetadata")? {
        Some(p) => dynamic_indices(&p, &package.read_part_xml_utf8(&p)?)?,
        None => HashSet::new(),
    };
    let mut protection = WorkbookProtection::default();
    let mut date1904 = false;
    let mut active_tab = None;
    let mut sheets = Vec::new();
    let mut parsed = BTreeMap::new();
    walk(part, &package.read_part_xml_utf8(part)?, |path, node| {
        let Some(e) = node.tag else {
            return Ok(());
        };
        match path {
            "/workbook/bookViews/workbookView" if active_tab.is_none() => {
                active_tab = Some(number(part, e, "activeTab")?.unwrap_or(0) as usize);
            }
            "/workbook/workbookPr" => date1904 = flag(part, e, "date1904", false)?,
            "/workbook/workbookProtection" => {
                protection = WorkbookProtection {
                    lock_structure: flag(part, e, "lockStructure", false)?,
                    lock_windows: flag(part, e, "lockWindows", false)?,
                }
            }
            "/workbook/sheets/sheet" => {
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
                let name = attr(part, e, "name")?.unwrap_or_default();
                let sheet_id = number(part, e, "sheetId")?.unwrap_or(0);
                let mut data = parse_sheet(
                    &part_path,
                    &package.read_part_xml_utf8(&part_path)?,
                    &name,
                    &dynamic,
                )?;
                data.view.sheet_id = sheet_id;
                data.view.name = name.clone();
                data.view.visibility = match attr(part, e, "state")?.as_deref() {
                    Some("hidden") => SheetVisibility::Hidden,
                    Some("veryHidden") => SheetVisibility::VeryHidden,
                    _ => SheetVisibility::Visible,
                };
                incompatible |= data.incompatible || !part_path.starts_with("xl/worksheets/");
                let cells = &data.cells;
                sheets.push(SheetInfo {
                    name,
                    sheet_id,
                    part_path: part_path.clone(),
                    max_row: cells.iter().map(|c| c.coord.row).max().unwrap_or(0),
                    max_col: cells.iter().map(|c| c.coord.col).max().unwrap_or(0),
                    cell_count: cells.len(),
                    formula_count: cells.iter().filter(|c| c.formula.is_some()).count(),
                });
                parsed.insert(part_path, data);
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
    Ok(XlsxWorkbook {
        package,
        info,
        active_tab: active_tab.unwrap_or_default(),
        shared_strings,
        styles,
        workbook_part,
        protection,
        parsed,
        has_importer_incompatible_layout: incompatible,
    })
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
    let (info, cells) = sheet_cells(wb, &target.sheet)?;
    let (a, b) = (target.range.start, target.range.end);
    cells
        .iter()
        .filter(|c| {
            (a.row..=b.row).contains(&c.coord.row) && (a.col..=b.col).contains(&c.coord.col)
        })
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
    let (info, cells) = sheet_cells(wb, sheet)?;
    match cells.iter().find(|c| c.coord == coord) {
        Some(c) => cell_data(wb, &info.part_path, c),
        None => Ok(CellData {
            coord,
            value: CellValue::Empty,
            display: String::new(),
            formula: None,
            formula_hidden: false,
            style_index: None,
            num_fmt: None,
        }),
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
        (_, Some(v)) => v
            .trim()
            .parse()
            .map_or(CellValue::Text(v), CellValue::Number),
    })
}

fn cell_data(wb: &XlsxWorkbook, part: &str, c: &RawCell) -> Result<CellData, XlsxError> {
    let value = cell_value(wb, part, c)?;
    let num_fmt = wb.styles.num_fmt(c.s);
    Ok(CellData {
        coord: c.coord,
        display: format_cell_display(&value, num_fmt.as_deref(), wb.info.date1904),
        value,
        formula: c.formula.clone(),
        formula_hidden: wb.parsed[part].protection.protected
            && wb.styles.xf(c.s).is_some_and(|xf| xf.hidden),
        style_index: c.s,
        num_fmt,
    })
}

struct Node<'a, 'i> {
    tag: Option<&'a BytesStart<'i>>,
    resolver: &'a NamespaceResolver,
    span: Range<usize>,
    content: &'i str,
}

/// Emit an opening tag and a complete span at close, including for self-closing elements.
/// A foreign namespace breaks the path even when its local names match SpreadsheetML.
fn walk(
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

fn relationship_id(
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

fn number(part: &str, e: &BytesStart, key: &str) -> Result<Option<u32>, XlsxError> {
    attr(part, e, key)?
        .map(|s| {
            s.parse()
                .map_err(|_| xml_err(part, format!("invalid {key}={s:?}")))
        })
        .transpose()
}

fn flag(part: &str, e: &BytesStart, key: &str, default: bool) -> Result<bool, XlsxError> {
    Ok(attr(part, e, key)?.map_or(default, |s| matches!(s.as_str(), "1" | "true" | "on")))
}

fn text(part: &str, body: &str) -> Result<String, XlsxError> {
    Ok(unescape(body).map_err(|e| xml_err(part, e))?.into_owned())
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

fn parse_styles(part: &str, xml: &str) -> Result<StylesTable, XlsxError> {
    let mut table = StylesTable::default();
    walk(part, xml, |path, node| {
        let Some(e) = node.tag else {
            return Ok(());
        };
        match path {
            "/styleSheet/numFmts/numFmt" => {
                if let (Some(id), Some(code)) =
                    (number(part, e, "numFmtId")?, attr(part, e, "formatCode")?)
                {
                    table.custom_num_fmts.insert(id, code);
                }
            }
            "/styleSheet/cellXfs/xf" => table.cell_xfs.push(CellXf {
                num_fmt_id: number(part, e, "numFmtId")?.unwrap_or(0),
                locked: true,
                hidden: false,
            }),
            "/styleSheet/cellXfs/xf/protection" => {
                let xf = table.cell_xfs.last_mut().unwrap();
                xf.locked = flag(part, e, "locked", true)?;
                xf.hidden = flag(part, e, "hidden", false)?;
            }
            _ => {}
        }
        Ok(())
    })?;
    Ok(table)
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

fn parse_sheet(
    part: &str,
    xml: &str,
    name: &str,
    dynamic: &HashSet<u32>,
) -> Result<ParsedSheet, XlsxError> {
    let mut data = ParsedSheet::default();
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
            ("/worksheet/cols/col", Some(e)) if flag(part, e, "hidden", false)? => {
                if let (Some(min), Some(max)) = (number(part, e, "min")?, number(part, e, "max")?) {
                    data.view
                        .hidden_cols
                        .extend(min.max(1)..=max.min(CellCoord::MAX_COL));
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
                if flag(part, e, "hidden", false)? {
                    data.view.hidden_rows.insert(row);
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
            _ => {}
        }
        Ok(())
    })?;
    link_shared(name, &mut data.cells)?;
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

/// Whole-column and whole-row ranges only have one axis per endpoint.
fn shift_axis(token: &str, from: CellCoord, to: CellCoord) -> Option<String> {
    let (n, start, end, limit, column) = if let Some(col) = letters_to_col(token) {
        (col, from.col, to.col, CellCoord::MAX_COL, true)
    } else {
        (
            token.parse::<u32>().ok()?,
            from.row,
            to.row,
            CellCoord::MAX_ROW,
            false,
        )
    };
    if !(1..=limit).contains(&n) {
        return None;
    }
    let shifted = (n + end).saturating_sub(start);
    Some(if !(1..=limit).contains(&shifted) {
        "#REF!".into()
    } else if column {
        col_to_letters(shifted)
    } else {
        shifted.to_string()
    })
}

/// Shift complete A1 tokens while leaving strings, sheet names, structured references
/// and function names such as LOG10 intact. Doubled quotes start another quoted run.
fn shift_formula(mut s: &str, from: CellCoord, to: CellCoord) -> String {
    let mut out = String::with_capacity(s.len());
    let word = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '$' | '\\');
    while let Some(ch) = s.chars().next() {
        if matches!(ch, '"' | '\'' | '[') {
            let close = if ch == '[' { ']' } else { ch };
            let len = s[1..].find(close).map_or(s.len(), |i| i + 2);
            out.push_str(&s[..len]);
            s = &s[len..];
        } else if word(ch) {
            let (token, rest) = s.split_at(s.find(|c| !word(c)).unwrap_or(s.len()));
            s = rest;
            if let Some(coord) =
                CellCoord::from_a1(token).filter(|_| !rest.starts_with(['!', '(', '[']))
            {
                let abs_col = token.starts_with('$');
                let abs_row = token[1..].contains('$');
                let col = if abs_col {
                    coord.col
                } else {
                    (coord.col + to.col).saturating_sub(from.col)
                };
                let row = if abs_row {
                    coord.row
                } else {
                    (coord.row + to.row).saturating_sub(from.row)
                };
                if let Some(new) = CellCoord::new(row, col) {
                    if abs_col {
                        out.push('$');
                    }
                    out.push_str(&col_to_letters(new.col));
                    if abs_row {
                        out.push('$');
                    }
                    out.push_str(&new.row.to_string());
                } else {
                    out.push_str("#REF!");
                }
            } else if (rest.starts_with(':') || out.ends_with(':')) && !rest.starts_with('!') {
                out.push_str(&shift_axis(token, from, to).unwrap_or_else(|| token.into()));
            } else {
                out.push_str(token);
            }
        } else {
            out.push(ch);
            s = &s[ch.len_utf8()..];
        }
    }
    out
}

/// ECMA-376 Part 1 §18.8.30 built-in formats. Locale-specific ids: 27–36 are East Asian
/// dates/times; the currency ids 5–8 and 41–44 are given without a currency symbol.
fn builtin_num_fmt(id: u32) -> Option<&'static str> {
    Some(match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 | 5 | 6 | 41 | 42 => "#,##0",
        4 | 7 | 8 | 43 | 44 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 | 32 => "h:mm",
        21 | 33 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        27..=31 | 34..=36 => "yyyy-mm-dd",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}

fn attr(part: &str, e: &BytesStart, local: &str) -> Result<Option<String>, XlsxError> {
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
}
