//! Stage 1C O5-Tables: Office's built-in table styles, style part regions and
//! banding, theme references, and full cell and table properties.
use bitefoundry_pptx::{tables::*, theme::*, xml_util::*, *};

const S: &str = "ppt/slides/slide1.xml";
/// PowerPoint's default style, Medium Style 2 - Accent 1.
const MEDIUM2_ACCENT1: &str = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
const LIGHT1_ACCENT1: &str = "{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}";
const THEMED1_ACCENT1: &str = "{3C2FFA5D-87B4-456A-9821-1D502468CF0F}";

fn table(rows: usize, cols: usize) -> TableData {
    TableData {
        rows: vec![
            TableRow {
                height_emu: 370840,
                cells: vec![TableCell::default(); cols]
            };
            rows
        ],
        cols_emu: vec![1828800; cols],
        ..Default::default()
    }
}
fn scheme(name: &str, ops: Vec<ColorTransform>) -> FillSpec {
    FillSpec::Solid(ColorSpec::Scheme(name.into(), ops))
}
fn srgb(hex: u32) -> FillSpec {
    let [_, r, g, b] = hex.to_be_bytes();
    FillSpec::Solid(ColorSpec::Srgb([r, g, b], vec![]))
}
fn styles(body: &str) -> TableStyleSet {
    parse_table_styles(&format!(
        r#"<a:tblStyleLst xmlns:a="{NS_DML}" def="X"><a:tblStyle styleId="X">{body}</a:tblStyle></a:tblStyleLst>"#
    ))
    .unwrap()
}
fn width(s: &CellStyle, key: &str) -> Option<i64> {
    s.borders.get(key).and_then(|l| l.width_emu)
}
fn blank_theme(d: &PptxDeck) -> Theme {
    Theme::parse(
        &d.package()
            .read_part_xml_utf8("ppt/theme/theme1.xml")
            .unwrap(),
    )
    .unwrap()
}

#[test]
fn powerpoint_default_style_resolves_on_a_deck_without_style_definitions() -> Result<()> {
    let d = PptxDeck::blank()?;
    let set = d
        .table_styles()?
        .expect("blank decks have ppt/tableStyles.xml");
    assert!(set.styles.is_empty());
    assert_eq!(set.default_id.as_deref(), Some(MEDIUM2_ACCENT1));
    let theme = blank_theme(&d);
    let mut t = table(4, 3);
    (t.first_row, t.band_row) = (true, true);
    let s = |r, c| resolve_cell_style_with_theme(&set, Some(&theme), None, &t, r, c);
    let rgb = |f: &FillSpec| match f {
        FillSpec::Solid(c) => theme
            .resolve(c, &ColorMap::new(), None)
            .map(|c| [c.r, c.g, c.b]),
        _ => None,
    };
    let header = s(0, 1);
    assert_eq!(header.fill, scheme("accent1", vec![]));
    assert_eq!(header.text.bold, Some(true));
    assert_eq!(
        rgb(header.text.fill.as_ref().unwrap()),
        Some([255, 255, 255])
    );
    // tcTxStyle's fontRef names the theme's minor font.
    assert_eq!(header.text.latin.as_deref(), Some("Calibri"));
    let band = |pct| scheme("accent1", vec![ColorTransform::Tint(pct)]);
    assert_eq!(
        [s(1, 1).fill, s(2, 1).fill, s(3, 1).fill],
        [band(40000), band(20000), band(40000)]
    );
    assert_eq!(s(1, 1).text.bold, None);
    // The header's own bottom edge is firstRow's; the body's inside borders stay.
    assert_eq!(width(&header, "lnB"), Some(38100));
    assert_eq!(width(&header, "lnR"), Some(12700));
    let body = s(2, 1);
    for key in ["lnL", "lnR", "lnT", "lnB"] {
        assert_eq!(width(&body, key), Some(12700), "{key}");
        assert_eq!(body.borders[key].fill, scheme("lt1", vec![]));
    }
    Ok(())
}

#[test]
fn outer_borders_stay_on_each_part_edge_and_inside_borders_survive() {
    let line =
        |w| format!(r#"<a:ln w="{w}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>"#);
    let set = styles(&format!(
        "<a:wholeTbl><a:tcStyle><a:tcBdr><a:left>{}</a:left><a:right>{}</a:right><a:top>{}</a:top>\
         <a:bottom>{}</a:bottom><a:insideH>{}</a:insideH><a:insideV>{}</a:insideV></a:tcBdr></a:tcStyle></a:wholeTbl>\
         <a:firstRow><a:tcStyle><a:tcBdr><a:bottom>{}</a:bottom><a:insideV>{}</a:insideV></a:tcBdr></a:tcStyle></a:firstRow>",
        line(1), line(2), line(3), line(4), line(7), line(8), line(50), line(5)
    ));
    let mut t = table(4, 3);
    t.first_row = true;
    let s = |t: &TableData, r, c| resolve_cell_style(&set, t, r, c);
    let sides = |s: CellStyle| ["lnL", "lnR", "lnT", "lnB"].map(|k| width(&s, k));
    assert_eq!(sides(s(&t, 2, 1)), [Some(8), Some(8), Some(7), Some(7)]);
    assert_eq!(sides(s(&t, 3, 0)), [Some(1), Some(8), Some(7), Some(4)]);
    assert_eq!(sides(s(&t, 3, 2)), [Some(8), Some(2), Some(7), Some(4)]);
    // firstRow is one row: its bottom is its edge, and its insideV replaces the table's.
    assert_eq!(sides(s(&t, 0, 1)), [Some(5), Some(5), Some(3), Some(50)]);
    assert_eq!(sides(s(&t, 0, 0)), [Some(1), Some(5), Some(3), Some(50)]);
    // A cell merged across the table's width reaches both side edges.
    merge_cells(&mut t, 1, 0, 2, 3).unwrap();
    assert_eq!(sides(s(&t, 1, 0)), [Some(1), Some(2), Some(7), Some(7)]);
    // Office's Light Style 1 draws its table top and bottom, nothing inside.
    let empty = TableStyleSet::default();
    let mut t = table(3, 3);
    t.style_id = Some(LIGHT1_ACCENT1.into());
    let middle = resolve_cell_style(&empty, &t, 1, 1);
    assert_eq!(middle.borders["lnT"].fill, FillSpec::None);
    assert_eq!(middle.borders["lnB"].fill, FillSpec::None);
    let top = resolve_cell_style(&empty, &t, 0, 1);
    assert_eq!(
        (width(&top, "lnT"), &top.borders["lnT"].fill),
        (Some(12700), &scheme("accent1", vec![]))
    );
    assert_eq!(top.borders["lnB"].fill, FillSpec::None);
}

#[test]
fn bands_count_body_rows_and_columns_only() {
    let fill = |hex| {
        format!(
            r#"<a:tcStyle><a:fill><a:solidFill><a:srgbClr val="{hex}"/></a:solidFill></a:fill></a:tcStyle>"#
        )
    };
    let bar = r#"<a:tcStyle><a:tcBdr><a:top><a:ln w="9"/></a:top></a:tcBdr></a:tcStyle>"#;
    let set = styles(&format!(
        "<a:wholeTbl>{}</a:wholeTbl><a:band1H>{}</a:band1H><a:band2H>{}</a:band2H>\
         <a:band1V>{}</a:band1V><a:band2V>{bar}</a:band2V>\
         <a:firstRow><a:tcTxStyle b=\"on\"/></a:firstRow><a:lastRow><a:tcTxStyle b=\"on\"/></a:lastRow>",
        fill("000000"), fill("111111"), fill("222222"), fill("333333")
    ));
    let mut t = table(5, 1);
    (t.band_row, t.first_row, t.last_row) = (true, true, true);
    let rows = |t: &TableData| {
        (0..5)
            .map(|r| resolve_cell_style(&set, t, r, 0).fill)
            .collect::<Vec<_>>()
    };
    let [w, b1, b2] = [0x000000, 0x111111, 0x222222].map(srgb);
    assert_eq!(
        rows(&t),
        [w.clone(), b1.clone(), b2.clone(), b1.clone(), w.clone()]
    );
    assert_eq!(resolve_cell_style(&set, &t, 0, 0).text.bold, Some(true));
    (t.first_row, t.last_row) = (false, false);
    assert_eq!(rows(&t), [b1.clone(), b2.clone(), b1.clone(), b2, b1]);
    let mut t = table(1, 5);
    (t.band_col, t.first_col, t.last_col) = (true, true, true);
    let cols: Vec<_> = (0..5).map(|c| resolve_cell_style(&set, &t, 0, c)).collect();
    assert_eq!(
        cols.iter().map(|s| s.fill.clone()).collect::<Vec<_>>(),
        [w.clone(), srgb(0x333333), w.clone(), srgb(0x333333), w]
    );
    // band2V's border lands on column 2 only, not on the first or last column.
    assert_eq!(
        cols.iter().map(|s| width(s, "lnT")).collect::<Vec<_>>(),
        [None, None, Some(9), None, None]
    );
}

#[test]
fn deck_styles_override_builtin_ids_case_insensitively() -> Result<()> {
    let set = parse_table_styles(&format!(
        r#"<a:tblStyleLst xmlns:a="{NS_DML}" def="{{5c22544a-7ee6-4342-b048-85bdc9fd1c3a}}">
<a:tblStyle styleId="{{5c22544a-7ee6-4342-b048-85bdc9fd1c3a}}" styleName="Mine"><a:wholeTbl><a:tcStyle>
<a:fill><a:solidFill><a:srgbClr val="123456"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle></a:tblStyleLst>"#
    ))?;
    assert!(set.get(MEDIUM2_ACCENT1).is_some());
    assert!(set.get("5C22544A-7EE6-4342-B048-85BDC9FD1C3A").is_some());
    let mut t = table(3, 3);
    (t.first_row, t.band_row) = (true, true);
    // The deck default and an explicit id both reach the deck's own definition.
    for id in [
        None,
        Some(MEDIUM2_ACCENT1),
        Some("5c22544a-7ee6-4342-b048-85bdc9fd1c3a"),
    ] {
        t.style_id = id.map(Into::into);
        assert_eq!(
            resolve_cell_style(&set, &t, 0, 0).fill,
            srgb(0x123456),
            "{id:?}"
        );
        assert_eq!(resolve_cell_style(&set, &t, 0, 0).text.bold, None);
    }
    // Other built-in ids still come from Office's catalog, in any case.
    t.style_id = Some(LIGHT1_ACCENT1.to_lowercase());
    let header = resolve_cell_style(&set, &t, 0, 0);
    assert_eq!(
        (header.text.bold, width(&header, "lnB")),
        (Some(true), Some(12700))
    );
    t.style_id = Some("{00000000-0000-0000-0000-000000000000}".into());
    assert_eq!(resolve_cell_style(&set, &t, 1, 1), CellStyle::default());
    Ok(())
}

#[test]
fn theme_style_matrix_resolves_references_and_table_background() -> Result<()> {
    let d = PptxDeck::blank()?;
    let theme = blank_theme(&d);
    let empty = TableStyleSet::default();
    let mut t = table(3, 3);
    t.style_id = Some(THEMED1_ACCENT1.into());
    let accent1 = Some(ColorSpec::Scheme("accent1".into(), vec![]));
    let matrix = |kind, idx| {
        theme.resolve_style_matrix(
            kind,
            &StyleMatrixRef {
                idx,
                color: accent1.clone(),
            },
        )
    };
    // Without a theme a reference keeps only its color.
    let plain = resolve_cell_style(&empty, &t, 1, 1);
    assert_eq!(
        plain.borders["lnT"],
        LineSpec {
            fill: scheme("accent1", vec![]),
            ..Default::default()
        }
    );
    let themed = resolve_cell_style_with_theme(&empty, Some(&theme), None, &t, 1, 1);
    let Some(ThemeStyle::Line(line)) = matrix(StyleMatrix::Line, 1) else {
        panic!()
    };
    assert!(line.width_emu.is_some());
    assert_eq!(themed.borders["lnT"], line);
    assert!(themed.refs.is_empty());
    let Some(ThemeStyle::Fill(bg)) = matrix(StyleMatrix::Fill, 2) else {
        panic!()
    };
    assert_eq!(resolve_table_background(&empty, Some(&theme), &t), Some(bg));
    t.tbl_bg = Some(srgb(0xABCDEF));
    assert_eq!(
        resolve_table_background(&empty, Some(&theme), &t),
        Some(srgb(0xABCDEF))
    );
    Ok(())
}

#[test]
fn every_builtin_table_style_resolves() {
    let ids = [
        "5C22544A-7EE6-4342-B048-85BDC9FD1C3A",
        "2D5ABB26-0587-4C30-8999-92F81FD0307C",
        "3C2FFA5D-87B4-456A-9821-1D502468CF0F",
        "284E427A-3D55-4303-BF80-6455036E1DE7",
        "69C7853C-536D-4A76-A0AE-DD22124D55A5",
        "775DCB02-9BB8-47FD-8907-85C794F793BA",
        "35758FB7-9AC5-4552-8A53-C91805E547FA",
        "08FB837D-C827-4EFA-A057-4D05807E0F7C",
        "5940675A-B579-460E-94D1-54222C63F5DA",
        "D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7",
        "18603FDC-E32A-4AB5-989C-0864C3EAD2B8",
        "306799F8-075E-4A3A-A7F6-7FBC6576F1A4",
        "E269D01E-BC32-4049-B463-5C60D7B0CCD2",
        "327F97BB-C833-4FB7-BDE5-3F7075034690",
        "638B1855-1B75-4FBE-930C-398BA8C253C6",
        "9D7B26C5-4107-4FEC-AEDC-1716B250A1EF",
        "3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5",
        "0E3FDE45-AF77-4B5C-9715-49D594BDF05E",
        "C083E6E3-FA7D-4D7B-A595-EF9225AFEA82",
        "D27102A9-8310-4765-A935-A1911B00CA55",
        "5FD0F851-EC5A-4D38-B0AD-8093EC10F338",
        "68D230F3-CF80-4859-8CE7-A43EE81993B5",
        "7E9639D4-E3E2-4D34-9284-5A2195B3D0D7",
        "69012ECD-51FC-41F1-AA8D-1B2483CD663E",
        "72833802-FEF1-4C79-8D5D-14CF1EAF98D9",
        "F2DE63D5-997A-4646-A377-4702673A728D",
        "17292A2E-F333-43FB-9621-5CBBE7FDCDCB",
        "5A111915-BE36-4E01-A7E5-04B1672EAD32",
        "912C8C85-51F0-491E-9774-3900AFEF0FD7",
        "616DA210-FB5B-4158-B5E0-FEB733F419BA",
        "BC89EF96-8CEA-46FF-86C4-4CE0E7609802",
        "5DA37D80-6434-44D0-A028-1B22A696006F",
        "8799B23B-EC83-4686-B30A-512413B5E67A",
        "ED083AE6-46FA-4A59-8FB0-9F97EB10719F",
        "BDBED569-4797-4DF1-A0F4-6AAB3CD982D8",
        "E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3",
        "793D81CF-94F2-401A-BA57-92F5A7B2D0C5",
        "B301B821-A1FF-4177-AEE7-76D212191A09",
        "9DCAF9ED-07DC-4A11-8D7F-57B35C25682E",
        "1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90",
        "1E171933-4619-4E11-9A3F-F7608DF75F80",
        "FABFCF23-3B69-468F-B69F-88F6DE6A72F2",
        "10A1B5D5-9B99-4C35-A422-299274C87663",
        "073A0DAA-6AF3-43AB-8588-CEC1D06C72B9",
        "21E4AEA4-8DFA-4A89-87EB-49C32662AFE0",
        "F5AB1C69-6EDB-4FF4-983F-18BD219EF322",
        "00A15C55-8517-42AA-B614-E9B94910E393",
        "7DF18680-E054-41AD-8BC1-D1AEF772440D",
        "93296810-A885-4BE3-A3E7-6D5BEEA58F35",
        "8EC20E35-A176-4012-BC5E-935CFFF8708E",
        "6E25E649-3F16-4E02-A733-19D2CDBF48F0",
        "85BE263C-DBD7-4A20-BB59-AAB30ACAA65A",
        "EB344D84-9AFB-497E-A393-DC336BA19D2E",
        "EB9631B5-78F2-41C9-869B-9F39066F8104",
        "74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6",
        "2A488322-F2BA-4B5B-9748-0D474271808F",
        "D7AC3CCA-C797-4891-BE02-D94E43425B78",
        "69CF1AB2-1976-4502-BF36-3FF5EA218861",
        "8A107856-5554-42FB-B03E-39F5DBC370BA",
        "0505E3EF-67EA-436B-97B2-0124C06EBD24",
        "C4B1156A-380E-4F78-BDF5-A606A8083BF9",
        "22838BEF-8BB2-4498-84A7-C5851F593DF1",
        "16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4",
        "E8034E78-7F5D-4C2E-B375-FC64B27BC917",
        "125E5076-3810-47DD-B79F-674D7AD40C01",
        "37CE84F3-28C3-443E-9E96-99CF82512B78",
        "D03447BB-5D67-496B-8E87-E561075AD55C",
        "E929F9F4-4A8F-4326-A1B4-22849713DDAB",
        "8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B",
        "AF606853-7671-496A-8E4F-DF71F8EC918B",
        "5202B0CA-FC54-4496-8BCA-5EF66A818D29",
        "0660B408-B3CF-4A94-85FC-2B1E0A45F4A2",
        "91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28",
        "46F890A9-2807-4EBB-B81D-B2AA78EC7F39",
    ];
    assert_eq!(ids.len(), 74);
    let empty = TableStyleSet::default();
    let mut t = table(3, 3);
    (t.first_row, t.band_row) = (true, true);
    for id in ids {
        t.style_id = Some(format!("{{{id}}}"));
        let header = resolve_cell_style(&empty, &t, 0, 0);
        assert_ne!(header, CellStyle::default(), "{id}");
        t.style_id = Some(id.to_lowercase());
        assert_eq!(resolve_cell_style(&empty, &t, 0, 0), header, "{id}");
    }
}

#[test]
fn cell_and_table_properties_round_trip() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let mut t = table(2, 2);
    (t.tbl_bg, t.rtl, t.style_id) = (
        Some(scheme("accent2", vec![])),
        true,
        Some(LIGHT1_ACCENT1.into()),
    );
    let red = |w| LineSpec {
        width_emu: Some(w),
        fill: srgb(0xFF0000),
        ..Default::default()
    };
    let cell = &mut t.rows[0].cells[1];
    (
        cell.mar_l_emu,
        cell.mar_r_emu,
        cell.mar_t_emu,
        cell.mar_b_emu,
    ) = (Some(1), Some(2), Some(3), Some(4));
    (cell.anchor, cell.anchor_ctr, cell.vert) =
        (Some(TextAnchor::Center), Some(true), Some("vert270".into()));
    (cell.diag_tl_br, cell.diag_bl_tr) = (Some(red(12700)), Some(red(25400)));
    cell.borders.insert(
        "lnB".into(),
        LineSpec {
            compound: Some(LineCompound::Double),
            ..red(38100)
        },
    );
    cell.fill = srgb(0x00FF00);
    let id = set_table(&mut w, S, None, None, &t)?;
    let xml = w.read_utf8(S)?;
    let at = |s: &str| xml.find(s).unwrap_or_else(|| panic!("{s} in {xml}"));
    assert!(at("<a:lnB") < at("<a:lnTlToBr") && at("<a:lnTlToBr") < at("<a:lnBlToTr"));
    assert!(at("<a:lnBlToTr") < at(r#"<a:solidFill><a:srgbClr val="00FF00"/>"#));
    assert!(xml.contains(r#"cmpd="dbl""#));
    let back = read_tables(&w, S)?.remove(0).1;
    assert_eq!(
        (back.tbl_bg.clone(), back.rtl, back.style_id.clone()),
        (t.tbl_bg.clone(), true, t.style_id.clone())
    );
    let (a, b) = (&back.rows[0].cells[1], &t.rows[0].cells[1]);
    assert_eq!(
        (a.mar_l_emu, a.mar_r_emu, a.mar_t_emu, a.mar_b_emu),
        (Some(1), Some(2), Some(3), Some(4))
    );
    assert_eq!(
        (&a.anchor, a.anchor_ctr, &a.vert),
        (&b.anchor, b.anchor_ctr, &b.vert)
    );
    assert_eq!(
        (&a.diag_tl_br, &a.diag_bl_tr),
        (&b.diag_tl_br, &b.diag_bl_tr)
    );
    assert_eq!((&a.borders, &a.fill), (&b.borders, &b.fill));
    assert_eq!(back.rows[0].cells[0].mar_l_emu, None);

    // Unmodeled tcPr and tblPr content survives an edit, in schema order.
    let xml = xml
        .replace("<a:tcPr", r#"<a:tcPr horzOverflow="overflow""#)
        .replace(
            "</a:lnBlToTr>",
            "</a:lnBlToTr><a:cell3D><a:bevel/></a:cell3D>",
        )
        .replace(
            "</a:tcPr>",
            r#"<a:extLst><a:ext uri="{X}"/></a:extLst></a:tcPr>"#,
        )
        .replace("<a:tableStyleId>", "<a:effectLst/><a:tableStyleId>");
    w.stage(S, xml);
    let mut edited = read_tables(&w, S)?.remove(0).1;
    edited.rows[0].cells[1].fill = srgb(0x0000FF);
    edited.rows[0].cells[1].mar_l_emu = Some(9);
    set_table(&mut w, S, Some(id), None, &edited)?;
    let xml = w.read_utf8(S)?;
    let at = |s: &str| xml.find(s).unwrap_or_else(|| panic!("{s} in {xml}"));
    assert_eq!(xml.matches(r#"horzOverflow="overflow""#).count(), 4);
    // Only cell (0, 1) has diagonals, so its cell3D, then its fill, then its extLst.
    let cell = &xml[at("<a:cell3D>")..];
    let fill = cell.find(r#"<a:srgbClr val="0000FF"/>"#).unwrap();
    assert!(fill < cell.find("<a:extLst>").unwrap());
    assert!(xml.contains(r#"marL="9""#) && at("<a:effectLst/>") < at("<a:tableStyleId>"));
    assert_eq!(
        read_tables(&w, S)?.remove(0).1.rows[0].cells[1].mar_l_emu,
        Some(9)
    );
    Ok(())
}

#[test]
fn inline_table_style_is_read_and_kept() -> Result<()> {
    let d = PptxDeck::blank()?;
    let mut w = WorkingParts::new(d.package());
    let mut t = table(1, 1);
    t.style_id = Some("{ABC}".into());
    let id = set_table(&mut w, S, None, None, &t)?;
    let inline = r#"<a:tableStyle styleId="{ABC}" styleName="Inline"><a:wholeTbl><a:tcStyle><a:tcBdr/></a:tcStyle></a:wholeTbl></a:tableStyle>"#;
    let xml = w
        .read_utf8(S)?
        .replace("<a:tableStyleId>{ABC}</a:tableStyleId>", inline);
    w.stage(S, xml);
    let mut t = read_tables(&w, S)?.remove(0).1;
    assert_eq!(t.style_id.as_deref(), Some("{ABC}"));
    t.rows[0].height_emu = 1;
    set_table(&mut w, S, Some(id), None, &t)?;
    let xml = w.read_utf8(S)?;
    assert!(xml.contains(inline) && !xml.contains("tableStyleId"));
    t.style_id = Some(MEDIUM2_ACCENT1.into());
    set_table(&mut w, S, Some(id), None, &t)?;
    let xml = w.read_utf8(S)?;
    assert!(!xml.contains("<a:tableStyle ") && xml.contains("tableStyleId"));
    Ok(())
}

#[test]
fn cell_borders_reject_group_and_picture_fills() -> Result<()> {
    let d = PptxDeck::blank()?;
    let before = WorkingParts::new(d.package()).read_utf8(S)?;
    let blip = FillSpec::Blip {
        rel_id: "rId1".into(),
        crop: None,
    };
    for (diagonal, fill) in [
        (false, FillSpec::Group),
        (false, blip.clone()),
        (true, FillSpec::Group),
        (true, blip),
    ] {
        let mut w = WorkingParts::new(d.package());
        let mut t = table(1, 1);
        let line = LineSpec {
            fill,
            ..Default::default()
        };
        if diagonal {
            t.rows[0].cells[0].diag_bl_tr = Some(line);
        } else {
            t.rows[0].cells[0].borders.insert("lnT".into(), line);
        }
        assert!(set_table(&mut w, S, None, None, &t).is_err());
        assert_eq!(w.read_utf8(S)?, before);
    }
    // Cells themselves still take group and picture fills.
    let mut w = WorkingParts::new(d.package());
    let mut t = table(1, 1);
    t.rows[0].cells[0].fill = FillSpec::Group;
    set_table(&mut w, S, None, None, &t)?;
    Ok(())
}
