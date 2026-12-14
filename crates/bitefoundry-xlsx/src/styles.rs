use crate::reader::{attr, decimal, flag, number, walk, MAIN};
use crate::{types::*, XlsxWorkbook};
use quick_xml::events::BytesStart;
use std::collections::BTreeMap;

pub(crate) fn blank_styles() -> String {
    format!(
        r#"<styleSheet xmlns="{MAIN}">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"#
    )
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

    pub(crate) fn hidden(&self, s: Option<u32>) -> bool {
        self.xf(s).is_some_and(|xf| xf.hidden)
    }

    pub(crate) fn locked(&self, s: Option<u32>) -> bool {
        self.xf(s).is_none_or(|xf| xf.locked)
    }

    pub(crate) fn num_fmt(&self, s: Option<u32>) -> Option<String> {
        let id = self.xf(s)?.num_fmt_id;
        let custom = self.custom_num_fmts.get(&id).cloned();
        custom.or_else(|| builtin_num_fmt(id).map(str::to_string))
    }
}

pub(crate) fn parse_styles(part: &str, xml: &str) -> Result<StylesTable, XlsxError> {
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

pub(crate) fn color(part: &str, e: &BytesStart) -> Result<Option<StyleColor>, XlsxError> {
    Ok(if let Some(rgb) = attr(part, e, "rgb")? {
        Some(StyleColor::Rgb(rgb))
    } else if let Some(theme) = number(part, e, "theme")? {
        Some(StyleColor::Theme {
            theme,
            tint: decimal(part, e, "tint")?,
        })
    } else if flag(part, e, "auto", false)? {
        Some(StyleColor::Auto)
    } else {
        number(part, e, "indexed")?.map(StyleColor::Indexed)
    })
}

impl XlsxWorkbook {
    pub fn cell_style(&self, sheet: &str, coord: CellCoord) -> Result<ResolvedStyle, XlsxError> {
        let cell = self.get_cell(sheet, coord)?;
        let s = cell.style_index;
        Ok(ResolvedStyle {
            num_fmt: cell.num_fmt,
            protection: ProtectionStyle {
                locked: self.styles.locked(s),
                hidden: self.styles.hidden(s),
            },
            ..Default::default()
        })
    }

    pub fn normal_font_spec(&self) -> NormalFontSpec {
        NormalFontSpec {
            family: "Calibri".into(),
            size_pt: 11.0,
        }
    }
}
