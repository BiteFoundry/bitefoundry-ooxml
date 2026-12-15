//! Office's built-in table styles, by style GUID.
//!
//! Each template is PowerPoint 16's own `ppt/tableStyles.xml` definition for a
//! style family, one style part per line, with the family's accent written `A`
//! (and Dark Style 2's header accent `B`):
//!
//! - `b` is bold text and `tx=color` the text color, in the theme's minor font.
//! - `fill=` is the cell fill, or the table background on `tblBg`.
//! - Other `sides=line` tokens set borders on `L` `R` `T` `B`, `H` (insideH)
//!   and `V` (insideV).
//! - A fill is `-` (none), `rN:color` (the theme's style N in that color) or a
//!   color. A line is `-`, `rN:color` or `width:color`, with `:dbl` after a
//!   double line.
//! - A color is a scheme color with an optional `+tintN`, `+shadeN` or `+alphaN`
//!   (percent).
use crate::tables::{parse_table_styles, CellStyle};
use crate::xml_util::NS_DML;
use std::collections::BTreeMap;
use std::sync::OnceLock;

/// Style parts (wholeTbl, firstRow, band1H, tblBg, ...) as in [crate::tables::TableStyleSet::styles].
pub type TableStyleDef = BTreeMap<String, CellStyle>;

const NO_GRID: &str = "
wholeTbl tx=tx1 LRTBHV=- fill=-";
const THEMED1: &str = "
tblBg fill=r2:A
wholeTbl tx=dk1 LRTBHV=r1:A fill=-
band1H fill=A+alpha40
band1V TB=r1:A fill=A+alpha40
lastCol b L=r2:A RTBH=r1:A V=-
firstCol b LTBH=r1:A R=r2:A V=-
lastRow b LR=r1:A TB=r2:A HV=- fill=-
firstRow b tx=lt1 LRT=r1:A B=r2:lt1 HV=- fill=A";
const TABLE_GRID: &str = "
wholeTbl tx=tx1 LRTBHV=12700:tx1 fill=-";
const THEMED2: &str = "
tblBg fill=r3:A
wholeTbl tx=lt1 LRTB=r1:A+tint50 HV=- fill=-
band1H fill=lt1+alpha20
band1V fill=lt1+alpha20
lastCol b L=r2:lt1
firstCol b R=r2:lt1
lastRow b T=r2:lt1 fill=-
seCell LT=-
swCell RT=-
firstRow b B=r3:lt1 fill=-
neCell B=-";
const LIGHT1: &str = "
wholeTbl tx=tx1 LRHV=- TB=12700:A fill=-
band1H fill=A+alpha20
band1V fill=A+alpha20
lastCol b
firstCol b
lastRow b T=12700:A fill=-
firstRow b B=12700:A fill=-";
const LIGHT2: &str = "
wholeTbl tx=tx1 LRTB=r1:A HV=- fill=-
band1H TB=r1:A
band1V LR=r1:A
band2V LR=r1:A
lastCol b
firstCol b
lastRow b T=50800:A:dbl
firstRow b tx=bg1 fill=r1:A";
const LIGHT3: &str = "
wholeTbl tx=tx1 LRTBHV=12700:A fill=-
band1H fill=A+alpha20
band1V fill=A+alpha20
lastCol b
firstCol b
lastRow b T=50800:A:dbl fill=-
firstRow b B=25400:A fill=-";
const MEDIUM1: &str = "
wholeTbl tx=dk1 LRTBH=12700:A V=- fill=lt1
band1H fill=A+tint20
band1V fill=A+tint20
lastCol b
firstCol b
lastRow b T=50800:A:dbl fill=lt1
firstRow b tx=lt1 fill=A";
const MEDIUM2: &str = "
wholeTbl tx=dk1 LRTBHV=12700:lt1 fill=A+tint20
band1H fill=A+tint40
band1V fill=A+tint40
lastCol b tx=lt1 fill=A
firstCol b tx=lt1 fill=A
lastRow b tx=lt1 T=38100:lt1 fill=A
firstRow b tx=lt1 B=38100:lt1 fill=A";
const MEDIUM3: &str = "
wholeTbl tx=dk1 LRHV=- TB=25400:dk1 fill=lt1
band1H fill=dk1+tint20
band1V fill=dk1+tint20
lastCol b tx=lt1 fill=A
firstCol b tx=lt1 fill=A
lastRow b T=50800:dk1:dbl fill=lt1
seCell b tx=dk1
swCell b tx=dk1
firstRow b tx=lt1 B=25400:dk1 fill=A";
const MEDIUM4: &str = "
wholeTbl tx=dk1 LRTBHV=12700:A fill=A+tint20
band1H fill=A+tint40
band1V fill=A+tint40
lastCol b
firstCol b
lastRow b T=25400:A fill=A+tint20
firstRow b fill=A+tint20";
const DARK1: &str = "
wholeTbl tx=lt1 LRTBHV=- fill=A
band1H fill=A+shade60
band1V fill=A+shade60
lastCol b L=25400:lt1 fill=A+shade60
firstCol b R=25400:lt1 fill=A+shade60
lastRow b T=25400:lt1 fill=A+shade40
seCell L=-
swCell R=-
firstRow b B=25400:lt1 fill=dk1
neCell L=-
nwCell R=-";
const DARK1_BASE: &str = "
wholeTbl tx=lt1 LRTBHV=- fill=dk1+tint20
band1H fill=dk1+tint40
band1V fill=dk1+tint40
lastCol b L=25400:lt1 fill=dk1+tint60
firstCol b R=25400:lt1 fill=dk1+tint60
lastRow b T=25400:lt1 fill=dk1+tint60
seCell L=-
swCell R=-
firstRow b B=25400:lt1 fill=dk1
neCell L=-
nwCell R=-";
const DARK2: &str = "
wholeTbl tx=dk1 LRTBHV=- fill=A+tint20
band1H fill=A+tint40
band1V fill=A+tint40
lastCol b
firstCol b
lastRow b T=50800:dk1:dbl fill=A+tint20
firstRow b tx=lt1 fill=B";

/// GUID, template, then what `A` and `B` stand for, a digit naming an accent.
/// All 74 styles PowerPoint offers.
const STYLES: [(&str, &str, &str, &str); 74] = [
    // No Style, No Grid; Themed Style 1 - Accent 1..6
    ("2D5ABB26-0587-4C30-8999-92F81FD0307C", NO_GRID, "", ""),
    ("3C2FFA5D-87B4-456A-9821-1D502468CF0F", THEMED1, "1", ""),
    ("284E427A-3D55-4303-BF80-6455036E1DE7", THEMED1, "2", ""),
    ("69C7853C-536D-4A76-A0AE-DD22124D55A5", THEMED1, "3", ""),
    ("775DCB02-9BB8-47FD-8907-85C794F793BA", THEMED1, "4", ""),
    ("35758FB7-9AC5-4552-8A53-C91805E547FA", THEMED1, "5", ""),
    ("08FB837D-C827-4EFA-A057-4D05807E0F7C", THEMED1, "6", ""),
    // No Style, Table Grid; Themed Style 2 - Accent 1..6
    ("5940675A-B579-460E-94D1-54222C63F5DA", TABLE_GRID, "", ""),
    ("D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7", THEMED2, "1", ""),
    ("18603FDC-E32A-4AB5-989C-0864C3EAD2B8", THEMED2, "2", ""),
    ("306799F8-075E-4A3A-A7F6-7FBC6576F1A4", THEMED2, "3", ""),
    ("E269D01E-BC32-4049-B463-5C60D7B0CCD2", THEMED2, "4", ""),
    ("327F97BB-C833-4FB7-BDE5-3F7075034690", THEMED2, "5", ""),
    ("638B1855-1B75-4FBE-930C-398BA8C253C6", THEMED2, "6", ""),
    // Light Style 1; - Accent 1..6
    ("9D7B26C5-4107-4FEC-AEDC-1716B250A1EF", LIGHT1, "tx1", ""),
    ("3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5", LIGHT1, "1", ""),
    ("0E3FDE45-AF77-4B5C-9715-49D594BDF05E", LIGHT1, "2", ""),
    ("C083E6E3-FA7D-4D7B-A595-EF9225AFEA82", LIGHT1, "3", ""),
    ("D27102A9-8310-4765-A935-A1911B00CA55", LIGHT1, "4", ""),
    ("5FD0F851-EC5A-4D38-B0AD-8093EC10F338", LIGHT1, "5", ""),
    ("68D230F3-CF80-4859-8CE7-A43EE81993B5", LIGHT1, "6", ""),
    // Light Style 2; - Accent 1..6
    ("7E9639D4-E3E2-4D34-9284-5A2195B3D0D7", LIGHT2, "tx1", ""),
    ("69012ECD-51FC-41F1-AA8D-1B2483CD663E", LIGHT2, "1", ""),
    ("72833802-FEF1-4C79-8D5D-14CF1EAF98D9", LIGHT2, "2", ""),
    ("F2DE63D5-997A-4646-A377-4702673A728D", LIGHT2, "3", ""),
    ("17292A2E-F333-43FB-9621-5CBBE7FDCDCB", LIGHT2, "4", ""),
    ("5A111915-BE36-4E01-A7E5-04B1672EAD32", LIGHT2, "5", ""),
    ("912C8C85-51F0-491E-9774-3900AFEF0FD7", LIGHT2, "6", ""),
    // Light Style 3; - Accent 1..6
    ("616DA210-FB5B-4158-B5E0-FEB733F419BA", LIGHT3, "tx1", ""),
    ("BC89EF96-8CEA-46FF-86C4-4CE0E7609802", LIGHT3, "1", ""),
    ("5DA37D80-6434-44D0-A028-1B22A696006F", LIGHT3, "2", ""),
    ("8799B23B-EC83-4686-B30A-512413B5E67A", LIGHT3, "3", ""),
    ("ED083AE6-46FA-4A59-8FB0-9F97EB10719F", LIGHT3, "4", ""),
    ("BDBED569-4797-4DF1-A0F4-6AAB3CD982D8", LIGHT3, "5", ""),
    ("E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3", LIGHT3, "6", ""),
    // Medium Style 1; - Accent 1..6
    ("793D81CF-94F2-401A-BA57-92F5A7B2D0C5", MEDIUM1, "dk1", ""),
    ("B301B821-A1FF-4177-AEE7-76D212191A09", MEDIUM1, "1", ""),
    ("9DCAF9ED-07DC-4A11-8D7F-57B35C25682E", MEDIUM1, "2", ""),
    ("1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90", MEDIUM1, "3", ""),
    ("1E171933-4619-4E11-9A3F-F7608DF75F80", MEDIUM1, "4", ""),
    ("FABFCF23-3B69-468F-B69F-88F6DE6A72F2", MEDIUM1, "5", ""),
    ("10A1B5D5-9B99-4C35-A422-299274C87663", MEDIUM1, "6", ""),
    // Medium Style 2; - Accent 1..6
    ("073A0DAA-6AF3-43AB-8588-CEC1D06C72B9", MEDIUM2, "dk1", ""),
    ("5C22544A-7EE6-4342-B048-85BDC9FD1C3A", MEDIUM2, "1", ""),
    ("21E4AEA4-8DFA-4A89-87EB-49C32662AFE0", MEDIUM2, "2", ""),
    ("F5AB1C69-6EDB-4FF4-983F-18BD219EF322", MEDIUM2, "3", ""),
    ("00A15C55-8517-42AA-B614-E9B94910E393", MEDIUM2, "4", ""),
    ("7DF18680-E054-41AD-8BC1-D1AEF772440D", MEDIUM2, "5", ""),
    ("93296810-A885-4BE3-A3E7-6D5BEEA58F35", MEDIUM2, "6", ""),
    // Medium Style 3; - Accent 1..6
    ("8EC20E35-A176-4012-BC5E-935CFFF8708E", MEDIUM3, "dk1", ""),
    ("6E25E649-3F16-4E02-A733-19D2CDBF48F0", MEDIUM3, "1", ""),
    ("85BE263C-DBD7-4A20-BB59-AAB30ACAA65A", MEDIUM3, "2", ""),
    ("EB344D84-9AFB-497E-A393-DC336BA19D2E", MEDIUM3, "3", ""),
    ("EB9631B5-78F2-41C9-869B-9F39066F8104", MEDIUM3, "4", ""),
    ("74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6", MEDIUM3, "5", ""),
    ("2A488322-F2BA-4B5B-9748-0D474271808F", MEDIUM3, "6", ""),
    // Medium Style 4; - Accent 1..6
    ("D7AC3CCA-C797-4891-BE02-D94E43425B78", MEDIUM4, "dk1", ""),
    ("69CF1AB2-1976-4502-BF36-3FF5EA218861", MEDIUM4, "1", ""),
    ("8A107856-5554-42FB-B03E-39F5DBC370BA", MEDIUM4, "2", ""),
    ("0505E3EF-67EA-436B-97B2-0124C06EBD24", MEDIUM4, "3", ""),
    ("C4B1156A-380E-4F78-BDF5-A606A8083BF9", MEDIUM4, "4", ""),
    ("22838BEF-8BB2-4498-84A7-C5851F593DF1", MEDIUM4, "5", ""),
    ("16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4", MEDIUM4, "6", ""),
    // Dark Style 1; - Accent 1..6
    ("E8034E78-7F5D-4C2E-B375-FC64B27BC917", DARK1_BASE, "", ""),
    ("125E5076-3810-47DD-B79F-674D7AD40C01", DARK1, "1", ""),
    ("37CE84F3-28C3-443E-9E96-99CF82512B78", DARK1, "2", ""),
    ("D03447BB-5D67-496B-8E87-E561075AD55C", DARK1, "3", ""),
    ("E929F9F4-4A8F-4326-A1B4-22849713DDAB", DARK1, "4", ""),
    ("8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B", DARK1, "5", ""),
    ("AF606853-7671-496A-8E4F-DF71F8EC918B", DARK1, "6", ""),
    // Dark Style 2; - Accent 1/Accent 2, 3/4, 5/6
    ("5202B0CA-FC54-4496-8BCA-5EF66A818D29", DARK2, "dk1", "dk1"),
    ("0660B408-B3CF-4A94-85FC-2B1E0A45F4A2", DARK2, "1", "2"),
    ("91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28", DARK2, "3", "4"),
    ("46F890A9-2807-4EBB-B81D-B2AA78EC7F39", DARK2, "5", "6"),
];

/// The catalog's key for a style id: braces dropped, upper case.
pub(crate) fn style_key(id: &str) -> String {
    id.trim()
        .trim_start_matches('{')
        .trim_end_matches('}')
        .to_ascii_uppercase()
}
fn color(token: &str, a: &str, b: &str) -> String {
    let (name, op) = token.split_once('+').unwrap_or((token, ""));
    let name = match name {
        "A" => a,
        "B" => b,
        name => name,
    };
    let name = match name.len() {
        1 => format!("accent{name}"),
        _ => name.into(),
    };
    match op.split_at(op.find(|c: char| c.is_ascii_digit()).unwrap_or(op.len())) {
        ("", _) => format!(r#"<a:schemeClr val="{name}"/>"#),
        (op, pct) => format!(r#"<a:schemeClr val="{name}"><a:{op} val="{pct}000"/></a:schemeClr>"#),
    }
}
fn line(token: &str, a: &str, b: &str) -> String {
    match token.split_once(':') {
        None => "<a:ln><a:noFill/></a:ln>".into(),
        Some((r, c)) if r.starts_with('r') => {
            format!(r#"<a:lnRef idx="{}">{}</a:lnRef>"#, &r[1..], color(c, a, b))
        }
        Some((w, c)) => {
            let (c, cmpd) = c.strip_suffix(":dbl").map_or((c, "sng"), |c| (c, "dbl"));
            format!(
                r#"<a:ln w="{w}" cmpd="{cmpd}"><a:solidFill>{}</a:solidFill></a:ln>"#,
                color(c, a, b)
            )
        }
    }
}
fn fill(token: &str, a: &str, b: &str) -> String {
    match token.split_once(':') {
        _ if token == "-" => "<a:fill><a:noFill/></a:fill>".into(),
        Some((r, c)) => format!(
            r#"<a:fillRef idx="{}">{}</a:fillRef>"#,
            &r[1..],
            color(c, a, b)
        ),
        None => format!(
            "<a:fill><a:solidFill>{}</a:solidFill></a:fill>",
            color(token, a, b)
        ),
    }
}
fn part_xml(line_spec: &str, a: &str, b: &str) -> String {
    let mut tokens = line_spec.split_whitespace();
    let part = tokens.next().unwrap_or_default();
    let (mut bold, mut text, mut sides, mut fill_xml) = (false, None, [""; 6], String::new());
    for token in tokens {
        match token.split_once('=') {
            None => bold = true,
            Some(("tx", c)) => text = Some(color(c, a, b)),
            Some(("fill", f)) => fill_xml = fill(f, a, b),
            Some((keys, l)) => {
                for i in keys.chars().filter_map(|k| "LRTBHV".find(k)) {
                    sides[i] = l
                }
            }
        }
    }
    if part == "tblBg" {
        return format!("<a:tblBg>{fill_xml}</a:tblBg>");
    }
    let mut xml = format!("<a:{part}>");
    if bold || text.is_some() {
        xml += &format!("<a:tcTxStyle{}>", if bold { r#" b="on""# } else { "" });
        if let Some(c) = text {
            xml += &format!(r#"<a:fontRef idx="minor"/>{c}"#)
        }
        xml += "</a:tcTxStyle>";
    }
    xml += "<a:tcStyle><a:tcBdr>";
    let names = ["left", "right", "top", "bottom", "insideH", "insideV"];
    for (side, l) in names.into_iter().zip(sides).filter(|(_, l)| !l.is_empty()) {
        xml += &format!("<a:{side}>{}</a:{side}>", line(l, a, b));
    }
    xml + "</a:tcBdr>" + &fill_xml + &format!("</a:tcStyle></a:{part}>")
}
fn catalog() -> &'static BTreeMap<String, TableStyleDef> {
    static CATALOG: OnceLock<BTreeMap<String, TableStyleDef>> = OnceLock::new();
    CATALOG.get_or_init(|| {
        let mut xml = format!(r#"<a:tblStyleLst xmlns:a="{NS_DML}">"#);
        for (id, template, a, b) in STYLES {
            xml += &format!(r#"<a:tblStyle styleId="{id}">"#);
            for spec in template.lines().filter(|l| !l.is_empty()) {
                xml += &part_xml(spec, a, b);
            }
            xml += "</a:tblStyle>";
        }
        parse_table_styles(&(xml + "</a:tblStyleLst>"))
            .expect("the built-in table style templates are well-formed")
            .styles
    })
}

/// The built-in style `id` names, matched case-insensitively with or without
/// braces. None for a style the catalog does not have.
pub fn builtin_table_style(id: &str) -> Option<&'static TableStyleDef> {
    catalog().get(&style_key(id))
}
