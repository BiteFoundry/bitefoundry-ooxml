//! Paragraph tab stops (`<w:tabs>`), paragraph borders (`<w:pBdr>`) and shading (`<w:shd>`, of a
//! paragraph or a run): reading them one `<w:pPr>` layer at a time through the style cascade,
//! and writing them for `DocEdit::SetParagraphProps`. Also `<w:defaultTabStop>` of the settings part.

use crate::edit::{check_chars, invalid, splice_props_container};
use crate::page_setup::children;
use crate::reader::{attr, hex_color, parse_border, related_part};
use crate::theme::Theme;
use crate::types::{
    BorderSpec, DocxError, ParagraphBorders, PropChange, TabAlign, TabLeader, TabStop,
};
use bitefoundry_opc::OpcPackage;
use quick_xml::escape::escape;
use quick_xml::events::BytesStart;

/// `<w:pBdr>` children in `CT_PBdr` order.
const PBDR_ORDER: &[&str] = &["top", "left", "bottom", "right", "between", "bar"];

/// Standard ISO/IEC 29500-1 §17.18.2 `ST_Border` line values for paragraph and table borders.
const BORDER_STYLES: &[&str] = &[
    "nil",
    "none",
    "single",
    "thick",
    "double",
    "dotted",
    "dashed",
    "dotDash",
    "dotDotDash",
    "triple",
    "thinThickSmallGap",
    "thickThinSmallGap",
    "thinThickThinSmallGap",
    "thinThickMediumGap",
    "thickThinMediumGap",
    "thinThickThinMediumGap",
    "thinThickLargeGap",
    "thickThinLargeGap",
    "thinThickThinLargeGap",
    "wave",
    "doubleWave",
    "dashSmallGap",
    "dashDotStroked",
    "threeDEmboss",
    "threeDEngrave",
    "outset",
    "inset",
];

pub(crate) fn validate_border_style(edge: &str, style: &str) -> Result<(), DocxError> {
    check_chars(style)?;
    if style.trim().is_empty() {
        return invalid(format!("{edge} border has no style"));
    }
    if !BORDER_STYLES.contains(&style) {
        return invalid(format!(
            "unknown {edge} border style {style:?}; expected an OOXML ST_Border value such as \
             single, double, thick, dotted, dashed, none or nil"
        ));
    }
    Ok(())
}

/// `<w:defaultTabStop w:val>` of the settings part the main part points to; 720 twips (ECMA-376)
/// when the part or the element is missing.
pub(crate) fn default_tab_stop(package: &OpcPackage, main_part: &str) -> Result<u32, DocxError> {
    let part = related_part(package, main_part, "/settings")?.filter(|p| package.has_part(p));
    let Some(part) = part else {
        return Ok(720);
    };
    let kids = children(&package.read_part_xml_utf8(&part)?, &part)?;
    let stop = kids.iter().find(|k| k.name == "defaultTabStop");
    Ok(stop
        .and_then(|k| k.attr("val")?.parse().ok())
        .unwrap_or(720))
}

/// The fill of one `<w:shd>`: `RRGGBB`, or `""` for an explicit "no fill" (`w:fill="auto"`,
/// `w:val="nil"`), which still overrides an inherited fill.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct Shd {
    fill: String,
    /// `w:themeFill` with its `w:themeFillTint` and `w:themeFillShade`, until [`Shd::resolve`]
    theme: Option<(String, Option<u8>, Option<u8>)>,
}

impl Shd {
    pub(crate) fn read(e: &BytesStart) -> Shd {
        if attr(e, "val").as_deref() == Some("nil") {
            return Shd::default();
        }
        let byte = |a: &str| attr(e, a).and_then(|v| u8::from_str_radix(&v, 16).ok());
        Shd {
            fill: attr(e, "fill")
                .and_then(|f| hex_color(&f))
                .unwrap_or_default(),
            theme: attr(e, "themeFill").map(|n| (n, byte("themeFillTint"), byte("themeFillShade"))),
        }
    }

    /// Looks the theme fill up in `theme`; one it cannot resolve leaves the cached hex fill.
    pub(crate) fn resolve(&mut self, theme: &Theme) {
        if let Some((name, tint, shade)) = self.theme.take() {
            self.fill = theme.color(&name, tint, shade).unwrap_or(self.fill.clone());
        }
    }

    pub(crate) fn fill(&self) -> Option<&str> {
        Some(self.fill.as_str()).filter(|f| !f.is_empty())
    }
}

fn sides(b: &ParagraphBorders) -> [&Option<BorderSpec>; 5] {
    [&b.top, &b.left, &b.bottom, &b.right, &b.between]
}

fn sides_mut(b: &mut ParagraphBorders) -> [&mut Option<BorderSpec>; 5] {
    let ParagraphBorders {
        top,
        left,
        bottom,
        right,
        between,
    } = b;
    [top, left, bottom, right, between]
}

/// Tab stops, borders and shading as written in one `<w:pPr>`: `clear` tab stops, `none` border
/// sides and a "no fill" shading are kept, because they cancel what a style further down gives.
#[derive(Debug, Clone, Default)]
pub(crate) struct ParaBox {
    tabs: Vec<TabStop>,
    borders: ParagraphBorders,
    shd: Option<Shd>,
}

impl ParaBox {
    /// Reads the element `local` whose parent is `parent`: a `<w:tab>` of `<w:tabs>`, a side of
    /// `<w:pBdr>`, or the `<w:shd>` of `<w:pPr>`.
    pub(crate) fn apply(&mut self, parent: &str, local: &str, e: &BytesStart, theme: &Theme) {
        match (parent, local) {
            ("tabs", "tab") => {
                let Some(pos_twips) = attr(e, "pos").and_then(|v| v.parse().ok()) else {
                    return;
                };
                let align = match attr(e, "val").as_deref() {
                    Some("center") => TabAlign::Center,
                    Some("right" | "end") => TabAlign::Right,
                    Some("decimal") => TabAlign::Decimal,
                    Some("clear") => TabAlign::Clear,
                    _ => TabAlign::Left,
                };
                let leader = match attr(e, "leader").as_deref() {
                    Some("dot") => TabLeader::Dot,
                    Some("hyphen") => TabLeader::Hyphen,
                    Some("underscore") => TabLeader::Underscore,
                    _ => TabLeader::None,
                };
                self.tabs.retain(|t| t.pos_twips != pos_twips);
                self.tabs.push(TabStop {
                    pos_twips,
                    align,
                    leader,
                });
            }
            ("pBdr", side) => {
                let slot = match side {
                    "top" => &mut self.borders.top,
                    "left" | "start" => &mut self.borders.left,
                    "bottom" => &mut self.borders.bottom,
                    "right" | "end" => &mut self.borders.right,
                    "between" => &mut self.borders.between,
                    _ => return,
                };
                if let Some(mut spec) = parse_border(e) {
                    let themed = theme.themed(e, ["themeColor", "themeTint", "themeShade"]);
                    spec.color = themed.or(spec.color);
                    *slot = Some(spec);
                }
            }
            ("pPr", "shd") => {
                let mut shd = Shd::read(e);
                shd.resolve(theme);
                self.shd = Some(shd);
            }
            _ => {}
        }
    }

    /// `self` on top of `base`, the layer below it: tab stops add up by position, a border side
    /// and the shading are inherited where `self` has none.
    pub(crate) fn or(mut self, base: &ParaBox) -> ParaBox {
        let own = self.tabs.len();
        for stop in &base.tabs {
            if self.tabs[..own]
                .iter()
                .all(|t| t.pos_twips != stop.pos_twips)
            {
                self.tabs.push(stop.clone());
            }
        }
        for (slot, inherited) in sides_mut(&mut self.borders)
            .into_iter()
            .zip(sides(&base.borders))
        {
            if slot.is_none() {
                slot.clone_from(inherited);
            }
        }
        self.shd = self.shd.or_else(|| base.shd.clone());
        self
    }

    /// What the paragraph shows once every layer is in: tab stops by position without the
    /// `clear` ones, the border sides that draw a line, and the fill colour.
    pub(crate) fn resolve(mut self) -> (Vec<TabStop>, Option<ParagraphBorders>, Option<String>) {
        self.tabs.retain(|t| t.align != TabAlign::Clear);
        self.tabs.sort_by_key(|t| t.pos_twips);
        for slot in sides_mut(&mut self.borders) {
            slot.take_if(|s| matches!(s.style.as_str(), "none" | "nil"));
        }
        let borders = Some(self.borders).filter(|b| *b != ParagraphBorders::default());
        let shading = self.shd.and_then(|s| s.fill().map(str::to_string));
        (self.tabs, borders, shading)
    }
}

/// `<w:shd>` filling with the solid colour `rgb` (`RRGGBB`).
pub(crate) fn shd_xml(rgb: &str) -> String {
    format!(r#"<w:shd w:val="clear" w:color="auto" w:fill="{rgb}"/>"#)
}

fn tab_xml(stop: &TabStop) -> String {
    let val = match stop.align {
        TabAlign::Left => "left",
        TabAlign::Center => "center",
        TabAlign::Right => "right",
        TabAlign::Decimal => "decimal",
        TabAlign::Clear => "clear",
    };
    let leader = match stop.leader {
        TabLeader::None => "",
        TabLeader::Dot => r#" w:leader="dot""#,
        TabLeader::Hyphen => r#" w:leader="hyphen""#,
        TabLeader::Underscore => r#" w:leader="underscore""#,
    };
    let pos = stop.pos_twips;
    format!(r#"<w:tab w:val="{val}"{leader} w:pos="{pos}"/>"#)
}

fn border_xml(edge: &str, spec: &BorderSpec) -> Result<String, DocxError> {
    validate_border_style(edge, &spec.style)?;
    let color = match spec.color.as_deref() {
        None => String::new(),
        Some(c) if c.eq_ignore_ascii_case("auto") => r#" w:color="auto""#.to_string(),
        Some(c) => match hex_color(c) {
            Some(rgb) => format!(r#" w:color="{rgb}""#),
            None => return invalid(format!("border color {c:?} is not 6 hex digits or auto")),
        },
    };
    let size = spec.size_eighths_pt;
    let size = size.map_or(String::new(), |s| format!(r#" w:sz="{s}""#));
    // the distance from the text Word itself gives a new paragraph border, in points
    let space = if matches!(edge, "left" | "right") {
        4
    } else {
        1
    };
    let style = escape(spec.style.as_str());
    Ok(format!(
        r#"<w:{edge} w:val="{style}"{size} w:space="{space}"{color}/>"#
    ))
}

/// The `<w:pPr>` children a `DocEdit::SetParagraphProps` asks for, as `(name, XML)` with empty XML
/// removing the child. `Set` borders become the paragraph's own five sides (a side left `None` is
/// removed); whatever else `old_pbdr`, the `<w:pBdr>` it has now, holds (`<w:bar>`) stays.
pub(crate) fn ppr_sets(
    old_pbdr: Option<&str>,
    tabs: &PropChange<Vec<TabStop>>,
    borders: &PropChange<Box<ParagraphBorders>>,
    shading: &PropChange<String>,
) -> Result<Vec<(&'static str, String)>, DocxError> {
    let mut sets = Vec::new();
    match tabs {
        PropChange::Keep => {}
        PropChange::Clear => sets.push(("tabs", String::new())),
        PropChange::Set(stops) => {
            let mut stops: Vec<&TabStop> = stops.iter().collect();
            stops.sort_by_key(|t| t.pos_twips);
            let inner: String = stops.into_iter().map(tab_xml).collect();
            let wrapped = format!("<w:tabs>{inner}</w:tabs>");
            sets.push(("tabs", if inner.is_empty() { inner } else { wrapped }));
        }
    }
    match borders {
        PropChange::Keep => {}
        PropChange::Clear => sets.push(("pBdr", String::new())),
        PropChange::Set(b) => {
            // a strict document's <w:start> / <w:end> give way to the <w:left> / <w:right> written
            let mut edges = vec![("start", String::new()), ("end", String::new())];
            for (edge, spec) in PBDR_ORDER.iter().zip(sides(b)) {
                let xml = spec.as_ref().map(|s| border_xml(edge, s)).transpose()?;
                edges.push((*edge, xml.unwrap_or_default()));
            }
            let pbdr = splice_props_container(old_pbdr, "w:pBdr", PBDR_ORDER, &edges);
            sets.push(("pBdr", pbdr));
        }
    }
    match shading {
        PropChange::Keep => {}
        PropChange::Clear => sets.push(("shd", String::new())),
        PropChange::Set(color) => match hex_color(color) {
            Some(rgb) => sets.push(("shd", shd_xml(&rgb))),
            None => return invalid(format!("shading {color:?} is not 6 hex digits")),
        },
    }
    Ok(sets)
}
