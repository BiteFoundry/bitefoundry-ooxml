//! Worksheet print settings and sheet-local print names.
use crate::charts::{change, sheet, Node};
use crate::struct_edit::{
    apply_name_edit, insert_worksheet_child_ordered, splice_container_child, WorkingParts,
};
use crate::xml_util::*;
use crate::{coords, types::*, XlsxWorkbook};
type Result<T> = std::result::Result<T, XlsxError>;
const AREA: &str = "_xlnm.Print_Area";
const TITLES: &str = "_xlnm.Print_Titles";
const HEADERS: [&str; 6] = [
    "oddHeader",
    "oddFooter",
    "evenHeader",
    "evenFooter",
    "firstHeader",
    "firstFooter",
];

fn tab(wb: &XlsxWorkbook, s: &SheetInfo) -> u32 {
    wb.parsed[&s.part_path].view.workbook_tab_index as u32
}

pub fn page_setup(wb: &XlsxWorkbook, sheet_id: u32) -> Result<PageSetupInfo> {
    let s = sheet(wb, sheet_id)?;
    let xml = WorkingParts::new(&wb.package).xml(&s.part_path)?;
    let ns = elements(&xml)?;
    let root = Node::root(&xml, &ns)?;
    let mut p = PageSetupInfo::default();
    if let Some(n) = root.child("printOptions") {
        p.grid_lines = n.flag("gridLines");
        p.headings = n.flag("headings");
        p.horizontal_centered = n.flag("horizontalCentered");
        p.vertical_centered = n.flag("verticalCentered");
    }
    p.fit_to_page = root
        .child("sheetPr")
        .and_then(|n| n.child("pageSetUpPr"))
        .is_some_and(|n| n.flag("fitToPage"));
    if let Some(n) = root.child("pageSetup") {
        p.orientation = match n.get("orientation") {
            Some("portrait") => PageOrientation::Portrait,
            Some("landscape") => PageOrientation::Landscape,
            _ => PageOrientation::Default,
        };
        p.scale = n.num("scale");
        p.paper_size = n.num("paperSize");
        p.fit_to_width = n.num("fitToWidth");
        p.fit_to_height = n.num("fitToHeight");
        if n.get("pageOrder") == Some("overThenDown") {
            p.page_order = PageOrder::OverThenDown;
        }
    }
    if let Some(n) = root.child("pageMargins") {
        let get = |k| n.num(k).unwrap_or_default();
        p.margins = Some(PageMargins {
            left: get("left"),
            right: get("right"),
            top: get("top"),
            bottom: get("bottom"),
            header: get("header"),
            footer: get("footer"),
        });
    }
    if let Some(n) = root.child("headerFooter") {
        let [odd_header, odd_footer, even_header, even_footer, first_header, first_footer] =
            HEADERS.map(|k| n.child(k).map(|v| unescape_xstring(&v.text())));
        p.header_footer = HeaderFooter {
            odd_header,
            odd_footer,
            even_header,
            even_footer,
            first_header,
            first_footer,
            different_first: n.flag("differentFirst"),
            different_odd_even: n.flag("differentOddEven"),
        };
    }
    let breaks = |key: &str, max| {
        root.child(key)
            .into_iter()
            .flat_map(Node::children)
            .filter(|n| n.e.name == "brk" && n.flag("man"))
            .filter_map(|n| {
                Some(ManualBreak {
                    id: n.num("id")?,
                    min: n.num("min").unwrap_or(0),
                    max: n.num("max").unwrap_or(max),
                })
            })
            .collect()
    };
    p.row_breaks = breaks("rowBreaks", CellCoord::MAX_COL - 1);
    p.col_breaks = breaks("colBreaks", CellCoord::MAX_ROW - 1);
    for name in wb
        .defined_names
        .iter()
        .filter(|n| n.local_sheet_id == Some(tab(wb, s)))
    {
        // The formula walker handles quoted commas, doubled apostrophes and whole axes.
        coords::references(&name.formula, &s.name, |owner, r| {
            if !coords::same(owner, &s.name) {
                return;
            }
            if coords::same(&name.name, AREA) {
                p.print_area.push(r)
            } else if coords::same(&name.name, TITLES) {
                if r.start.col == 1 && r.end.col == CellCoord::MAX_COL {
                    p.repeat_rows = Some((r.start.row, r.end.row))
                } else if r.start.row == 1 && r.end.row == CellCoord::MAX_ROW {
                    p.repeat_cols = Some((r.start.col, r.end.col))
                }
            }
        });
    }
    Ok(p)
}

fn print_names(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    s: &SheetInfo,
    p: &PageSetupInfo,
    force: bool,
) -> Result<()> {
    let pre = coords::format_sheet_prefix(&s.name);
    let local_sheet_id = Some(tab(wb, s));
    let abs = |c: CellCoord| format!("${}${}", col_to_letters(c.col), c.row);
    let mut area = vec![];
    for r in &p.print_area {
        if !r.start.is_valid() || !r.end.is_valid() {
            return Err(XlsxError::InvalidAddress(coords::range_text(*r)));
        }
        area.push(format!("{pre}{}:{}", abs(r.start), abs(r.end)));
    }
    let mut titles = vec![];
    for (axis, limit) in [
        (p.repeat_rows, CellCoord::MAX_ROW),
        (p.repeat_cols, CellCoord::MAX_COL),
    ] {
        if let Some((a, b)) = axis {
            if a == 0 || a > b || b > limit {
                return Err(XlsxError::InvalidAddress(format!("{a}:{b}")));
            }
            let label = |v: u32| {
                if limit == CellCoord::MAX_ROW {
                    v.to_string()
                } else {
                    col_to_letters(v)
                }
            };
            titles.push(format!("{pre}${}:${}", label(a), label(b)))
        }
    }
    for (key, parts) in [(AREA, area), (TITLES, titles)] {
        let name = key.into();
        let hidden = wb
            .defined_names
            .iter()
            .any(|n| n.local_sheet_id == local_sheet_id && coords::same(&n.name, key) && n.hidden);
        apply_name_edit(
            w,
            &if parts.is_empty() {
                NameEdit::Delete {
                    name,
                    local_sheet_id,
                }
            } else {
                NameEdit::Set {
                    name,
                    local_sheet_id,
                    hidden,
                    formula: parts.join(","),
                }
            },
            &wb.workbook_part,
            force,
        )?;
    }
    Ok(())
}

// Keep the original opening tag, including printer settings links and vendor attributes.
fn section(
    root: Node,
    key: &str,
    attrs: &[(&str, Option<String>)],
    content: Option<String>,
) -> String {
    let old = root.child(key);
    let p = prefix(root.tag());
    let mut tag = old.map_or_else(|| format!("<{p}{key}/>"), |n| n.tag().into());
    for (k, v) in attrs {
        tag = attribute(&tag, k, v.as_deref())
    }
    let body = content.unwrap_or_else(|| {
        old.map_or(String::new(), |n| {
            n.raw()[n.tag().len()..n.e.close - n.e.start].into()
        })
    });
    if body.is_empty()
        && tag[1..tag.len() - 1]
            .trim_end_matches('/')
            .split_whitespace()
            .count()
            == 1
    {
        return String::new();
    }
    let pre = prefix(&tag);
    format!(
        "{}>{body}</{pre}{key}>",
        tag.trim_end_matches('>').trim_end_matches('/')
    )
}

fn breaks(root: Node, key: &str, items: &[ManualBreak], limit: u32, max: u32) -> Result<String> {
    let mut lines = vec![];
    let mut manual = items.to_vec();
    let mut extra = String::new();
    let p = prefix(root.tag());
    if let Some(old) = root.child(key) {
        for n in old.direct() {
            if n.e.name != "brk" || n.e.uri != root.e.uri {
                extra += n.raw();
                continue;
            }
            let id = n.num("id").unwrap_or(0);
            if n.flag("man") {
                let item = ManualBreak {
                    id,
                    min: n.num("min").unwrap_or(0),
                    max: n.num("max").unwrap_or(max),
                };
                let Some(i) = manual.iter().position(|v| *v == item) else {
                    continue;
                };
                manual.remove(i);
            }
            lines.push((id, n.raw().to_owned()))
        }
    }
    for b in manual {
        if b.id >= limit || b.min > b.max || b.max > max {
            return Err(XlsxError::InvalidAddress(format!("break {}", b.id)));
        }
        lines.push((
            b.id,
            format!(
                r#"<{p}brk id="{}" min="{}" max="{}" man="1"/>"#,
                b.id, b.min, b.max
            ),
        ))
    }
    lines.sort_by_key(|v| v.0);
    let count = lines.len();
    let mut body: String = lines.into_iter().map(|v| v.1).collect();
    body += &extra;
    Ok(section(
        root,
        key,
        &[
            ("count", (count > 0).then(|| count.to_string())),
            (
                "manualBreakCount",
                (count > 0).then(|| items.len().to_string()),
            ),
        ],
        Some(body),
    ))
}

#[allow(dead_code)] // Batch dispatch is wired in the integration stage.
pub(crate) fn apply_page_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &PageEdit,
    force: bool,
) -> Result<Vec<ObjectChange>> {
    let clear = PageSetupInfo::default();
    let (id, p, action) = match edit {
        PageEdit::Set { sheet_id, setup } => (*sheet_id, setup.as_ref(), "set"),
        PageEdit::Clear { sheet_id } => (*sheet_id, &clear, "clear"),
    };
    let s = sheet(wb, id)?;
    let x = w.xml(&s.part_path)?;
    let ns = elements(&x)?;
    let root = Node::root(&x, &ns)?;
    let pre = prefix(root.tag());
    let yes = |b: bool| b.then(|| "1".into());
    let mut y = if let Some(n) = root.child("sheetPr").and_then(|n| n.child("pageSetUpPr")) {
        splice(
            &x,
            vec![(
                n.e.start..n.e.body,
                attribute(n.tag(), "fitToPage", p.fit_to_page.then_some("1")),
            )],
        )
    } else if p.fit_to_page {
        splice_container_child(
            &x,
            "sheetPr",
            &format!("<{pre}sheetPr>"),
            &format!(r#"<{pre}pageSetUpPr fitToPage="1"/>"#),
        )?
    } else {
        x.clone()
    };
    let print = section(
        root,
        "printOptions",
        &[
            ("horizontalCentered", yes(p.horizontal_centered)),
            ("verticalCentered", yes(p.vertical_centered)),
            ("gridLines", yes(p.grid_lines)),
            ("headings", yes(p.headings)),
        ],
        None,
    );
    let margins = if let Some(m) = p.margins {
        let attrs = [
            ("left", m.left),
            ("right", m.right),
            ("top", m.top),
            ("bottom", m.bottom),
            ("header", m.header),
            ("footer", m.footer),
        ];
        if attrs.iter().any(|(_, v)| !v.is_finite() || *v < 0.) {
            return Err(XlsxError::UnsupportedStructuralOp("invalid margin".into()));
        }
        section(
            root,
            "pageMargins",
            &attrs.map(|(k, v)| (k, Some(v.to_string()))),
            None,
        )
    } else {
        String::new()
    };
    let orientation = match p.orientation {
        PageOrientation::Default => None,
        PageOrientation::Portrait => Some("portrait".into()),
        PageOrientation::Landscape => Some("landscape".into()),
    };
    let num = |v: Option<u32>| v.map(|i| i.to_string());
    let setup = section(
        root,
        "pageSetup",
        &[
            ("orientation", orientation),
            ("scale", num(p.scale)),
            ("paperSize", num(p.paper_size)),
            ("fitToWidth", num(p.fit_to_width)),
            ("fitToHeight", num(p.fit_to_height)),
            (
                "pageOrder",
                matches!(p.page_order, PageOrder::OverThenDown).then(|| "overThenDown".into()),
            ),
        ],
        None,
    );
    let h = &p.header_footer;
    let old = root.child("headerFooter");
    let mut body = String::new();
    for (key, value) in HEADERS.into_iter().zip([
        &h.odd_header,
        &h.odd_footer,
        &h.even_header,
        &h.even_footer,
        &h.first_header,
        &h.first_footer,
    ]) {
        if let Some(text) = value {
            validate_xml10_str(key, text)?;
            let escaped = xml_escape_text(&escape_xstring(text)).into_owned();
            if let Some(n) = old
                .and_then(|n| n.child(key))
                .filter(|n| !n.tag().ends_with("/>"))
            {
                body += &n.edit(vec![(n.e.body..n.e.close, escaped)]);
            } else {
                body += &format!("<{pre}{key}>{escaped}</{pre}{key}>")
            }
        }
    }
    for n in old
        .into_iter()
        .flat_map(Node::direct)
        .filter(|n| n.e.uri != root.e.uri || !HEADERS.contains(&n.e.name.as_str()))
    {
        body += n.raw()
    }
    let header = section(
        root,
        "headerFooter",
        &[
            ("differentFirst", yes(h.different_first)),
            ("differentOddEven", yes(h.different_odd_even)),
        ],
        Some(body),
    );
    for (key, value) in [
        ("printOptions", print),
        ("pageMargins", margins),
        ("pageSetup", setup),
        ("headerFooter", header),
        (
            "rowBreaks",
            breaks(
                root,
                "rowBreaks",
                &p.row_breaks,
                CellCoord::MAX_ROW,
                CellCoord::MAX_COL - 1,
            )?,
        ),
        (
            "colBreaks",
            breaks(
                root,
                "colBreaks",
                &p.col_breaks,
                CellCoord::MAX_COL,
                CellCoord::MAX_ROW - 1,
            )?,
        ),
    ] {
        if !value.is_empty() || root.child(key).is_some() {
            y = insert_worksheet_child_ordered(&y, key, &value)?
        }
    }
    print_names(w, wb, s, p, force)?;
    if x != y {
        w.put(&s.part_path, y)
    }
    Ok(change(s, "pageSetup", id.to_string(), action))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::charts::reopen;
    const SHEET: &str = "xl/worksheets/sheet1.xml";
    const BOOK: &str = "xl/workbook.xml";
    #[test]
    fn print_names_real_tab_and_page_order() -> Result<()> {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        // A chartsheet comes before the only worksheet.
        w.put(
            BOOK,
            w.xml(BOOK)?
                .replace(
                    "<sheets>",
                    r#"<sheets><sheet name="Chart" sheetId="7" r:id="rId7"/>"#,
                )
                .replace("Sheet1", "Q1, 예산's"),
        );
        let rp = bitefoundry_opc::rels_path_for(BOOK);
        w.put(
            &rp,
            bitefoundry_opc::add_relationship(
                w.xml(&rp)?.as_bytes(),
                "rId7",
                &format!("{}/chartsheet", crate::reader::REL),
                "chartsheets/sheet1.xml",
            )?,
        );
        w.put("xl/chartsheets/sheet1.xml", "<chartsheet/>");
        let pr = r#"<sheetPr codeName="orig"><tabColor theme="5"/><outlinePr summaryBelow="0"/>"#;
        let auto = r#"<brk id="5" min="0" max="16383" man="0"/>"#;
        w.put(SHEET,w.xml(SHEET)?.replace("<sheetViews>",&format!("{pr}</sheetPr><sheetViews>")).replace("</worksheet>",&format!(r#"<pageSetup custom="keep"/><rowBreaks count="1" manualBreakCount="0">{auto}</rowBreaks><extLst/></worksheet>"#)));
        apply_name_edit(
            &mut w,
            &NameEdit::Set {
                name: AREA.into(),
                formula: "Chart!$B$1".into(),
                local_sheet_id: Some(0),
                hidden: false,
            },
            "xl/workbook.xml",
            false,
        )?;
        let wb = reopen(&w);
        let mut w = WorkingParts::new(&wb.package);
        let setup = PageSetupInfo {
            orientation: PageOrientation::Landscape,
            paper_size: Some(9),
            scale: Some(90),
            fit_to_page: true,
            fit_to_width: Some(1),
            fit_to_height: Some(0),
            page_order: PageOrder::OverThenDown,
            grid_lines: true,
            headings: true,
            horizontal_centered: true,
            vertical_centered: true,
            margins: Some(PageMargins {
                left: 0.7,
                right: 0.7,
                top: 1.,
                bottom: 1.,
                header: 0.3,
                footer: 0.3,
            }),
            header_footer: HeaderFooter {
                odd_header: Some("&LLeft &RRight".into()),
                odd_footer: Some("&P".into()),
                different_first: true,
                first_footer: Some("예산".into()),
                ..Default::default()
            },
            row_breaks: vec![ManualBreak {
                id: 3,
                min: 0,
                max: 16383,
            }],
            col_breaks: vec![ManualBreak {
                id: 7,
                min: 0,
                max: 1048575,
            }],
            print_area: vec![
                CellRange::parse("B2:E20").unwrap(),
                CellRange::parse("G3:G8").unwrap(),
            ],
            repeat_rows: Some((1, 2)),
            repeat_cols: Some((1, 1)),
        };
        let set = PageEdit::Set {
            sheet_id: 1,
            setup: Box::new(setup.clone()),
        };
        apply_page_edit(&mut w, &wb, &set, false)?;
        apply_page_edit(&mut w, &wb, &set, false)?;
        let x = w.xml(SHEET)?;
        assert!(x.contains(&format!(r#"{pr}<pageSetUpPr fitToPage="1"/></sheetPr>"#)));
        assert!(x.contains(r#"<rowBreaks count="2" manualBreakCount="1">"#));
        assert!(x.contains(r#"<brk id="3" min="0" max="16383" man="1"/>"#));
        assert!(x.contains(r#"<brk id="7" min="0" max="1048575" man="1"/>"#));
        assert!(x.contains(auto) && x.contains("custom=\"keep\""));
        assert!(x.contains(r#"pageOrder="overThenDown""#));
        let ns = elements(&x)?;
        let order: Vec<_> = ns
            .iter()
            .filter(|n| n.depth == 1)
            .map(|n| n.name.as_str())
            .collect();
        assert_eq!(
            order,
            [
                "sheetPr",
                "sheetViews",
                "sheetData",
                "printOptions",
                "pageMargins",
                "pageSetup",
                "headerFooter",
                "rowBreaks",
                "colBreaks",
                "extLst"
            ]
        );
        let names = w.xml(BOOK)?;
        assert!(names.contains(r#"name="_xlnm.Print_Area" localSheetId="1">'Q1, 예산''s'!$B$2:$E$20,'Q1, 예산''s'!$G$3:$G$8"#));
        assert!(names.contains("'Q1, 예산''s'!$1:$2,'Q1, 예산''s'!$A:$A"));
        assert_eq!(reopen(&w).page_setup(1)?, setup);
        apply_page_edit(&mut w, &wb, &PageEdit::Clear { sheet_id: 1 }, false)?;
        let x = w.xml(SHEET)?;
        assert!(x.contains(auto) && x.contains(pr) && x.contains("custom=\"keep\""));
        assert!(x.contains(r#"count="1" manualBreakCount="0""#));
        assert!(w.xml(BOOK)?.contains("Chart!$B$1"));
        assert_eq!(reopen(&w).page_setup(1)?, PageSetupInfo::default());
        Ok(())
    }
    #[test]
    fn self_closing_sheet_pr_and_prefixed_sheet() -> Result<()> {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        w.put(
            SHEET,
            format!(
                r#"<x:worksheet xmlns:x="{}"><x:sheetPr custom="1"/><x:sheetData/></x:worksheet>"#,
                crate::reader::MAIN
            ),
        );
        let setup = PageSetupInfo {
            fit_to_page: true,
            grid_lines: true,
            ..Default::default()
        };
        apply_page_edit(
            &mut w,
            &wb,
            &PageEdit::Set {
                sheet_id: 1,
                setup: Box::new(setup.clone()),
            },
            false,
        )?;
        assert!(w
            .xml(SHEET)?
            .contains(r#"<x:sheetPr custom="1"><x:pageSetUpPr fitToPage="1"/></x:sheetPr>"#));
        assert_eq!(reopen(&w).page_setup(1)?, setup);
        Ok(())
    }
}
