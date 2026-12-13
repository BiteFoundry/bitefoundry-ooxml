//! The theme part (`<a:theme>`) as WordprocessingML uses it: the twelve colour slots behind
//! `w:themeColor` / `w:themeFill`, `w:clrSchemeMapping` and the tint / shade arithmetic of
//! MS-OI29500 §2.1.72, and the major / minor font scheme behind `w:asciiTheme` and its siblings.

use crate::page_setup::children;
use crate::reader::{attr, hex_color, next, related_part, xml_reader};
use crate::types::DocxError;
use bitefoundry_opc::OpcPackage;
use quick_xml::events::{BytesStart, Event};
use std::collections::HashMap;

const SLOTS: [&str; 12] = [
    "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

/// One of `<a:majorFont>` / `<a:minorFont>`.
#[derive(Debug, Clone, Default)]
struct FontScheme {
    latin: Option<String>,
    ea: Option<String>,
    cs: Option<String>,
    /// `<a:font script="Hang" typeface="..."/>` by script
    scripts: HashMap<String, String>,
}

#[derive(Debug, Clone, Default)]
pub(crate) struct Theme {
    /// `RRGGBB` by colour scheme slot (`dk1` .. `folHlink`)
    colors: HashMap<String, String>,
    /// `w:clrSchemeMapping` attributes that are present: `bg1` to `light1`, and so on
    mapping: HashMap<String, String>,
    major: FontScheme,
    minor: FontScheme,
    /// `w:themeFontLang` languages for East Asian and complex script text
    ea_lang: Option<String>,
    bidi_lang: Option<String>,
}

/// The theme and settings parts the main part points to through its internal relationships
/// (wherever they live in the package); an empty theme when there is none.
pub(crate) fn load(package: &OpcPackage, main_part: &str) -> Result<Theme, DocxError> {
    let related = |kind: &str| -> Result<Option<String>, DocxError> {
        Ok(related_part(package, main_part, kind)?.filter(|p| package.has_part(p)))
    };
    let mut theme = Theme::default();
    if let Some(part) = related("/theme")? {
        theme.read(&part, &package.read_part_xml_utf8(&part)?)?;
    }
    if let Some(part) = related("/settings")? {
        for kid in children(&package.read_part_xml_utf8(&part)?, &part)? {
            match kid.name.as_str() {
                "clrSchemeMapping" => {
                    for name in MAPPED {
                        let index = kid.attr(name).map(str::to_string);
                        theme.mapping.extend(index.map(|i| (name.to_string(), i)));
                    }
                }
                "themeFontLang" => {
                    theme.ea_lang = kid.attr("eastAsia").map(str::to_string);
                    theme.bidi_lang = kid.attr("bidi").map(str::to_string);
                }
                _ => {}
            }
        }
    }
    Ok(theme)
}

/// `w:clrSchemeMapping` attributes.
const MAPPED: [&str; 12] = [
    "bg1",
    "t1",
    "bg2",
    "t2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hyperlink",
    "followedHyperlink",
];

/// `RRGGBB` with its HLS luminance scaled by the 2-hex-digit `byte` (MS-OI29500 §2.1.72):
/// `L' = L * b + (1 - b)` for a tint, `L' = L * b` for a shade, with `b = byte / 255`.
///
/// Microsoft publishes the formula and two results (`4F81BD` tint `99` is `95B3D7`, `C0504D`
/// shade `BF` is `943634`) but not its rounding. Luminance is taken in whole 1/240 steps, the
/// Windows HLS scale, and channels are cut down to whole numbers: that gives both results.
fn tint_shade(hex: &str, byte: u8, tint: bool) -> String {
    if byte == 0xFF {
        return hex.to_string();
    }
    let channel = |i: usize| f64::from(u8::from_str_radix(&hex[i..i + 2], 16).unwrap_or(0)) / 255.0;
    let (r, g, b) = (channel(0), channel(2), channel(4));
    let (max, min) = (r.max(g).max(b), r.min(g).min(b));
    let (sum, delta) = (max + min, max - min);
    let (mut h, mut s) = (0.0, 0.0);
    if delta > 0.0 {
        s = delta / if sum > 1.0 { 2.0 - sum } else { sum };
        h = if max == r {
            (g - b) / delta + if g < b { 6.0 } else { 0.0 }
        } else if max == g {
            (b - r) / delta + 2.0
        } else {
            (r - g) / delta + 4.0
        } / 6.0;
    }
    let (l, by) = ((sum / 2.0 * 240.0).floor() / 240.0, f64::from(byte) / 255.0);
    let l = if tint { l * by + (1.0 - by) } else { l * by };
    let q = if l < 0.5 {
        l * (1.0 + s)
    } else {
        l + s - l * s
    };
    let p = 2.0 * l - q;
    let out = |t: f64| {
        let t = t.rem_euclid(1.0);
        let v = if t < 1.0 / 6.0 {
            p + (q - p) * 6.0 * t
        } else if t < 0.5 {
            q
        } else if t < 2.0 / 3.0 {
            p + (q - p) * (2.0 / 3.0 - t) * 6.0
        } else {
            p
        };
        (v * 255.0).clamp(0.0, 255.0) as u8
    };
    let third = 1.0 / 3.0;
    format!("{:02X}{:02X}{:02X}", out(h + third), out(h), out(h - third))
}

impl Theme {
    fn read(&mut self, part: &str, xml: &str) -> Result<(), DocxError> {
        let mut reader = xml_reader(xml);
        // inside <a:clrScheme> / <a:fontScheme>; the open colour slot; the open major (true) font
        let (mut in_colors, mut in_fonts) = (false, false);
        let (mut slot, mut font) = (None::<String>, None::<bool>);
        loop {
            match next(&mut reader, part)?.1 {
                Event::Start(e) | Event::Empty(e) => {
                    let local = e.local_name();
                    let local: &str = local.as_ref();
                    let filled = |name: &str| attr(&e, name).filter(|v| !v.is_empty());
                    match local {
                        "clrScheme" => in_colors = true,
                        "fontScheme" => in_fonts = true,
                        "majorFont" | "minorFont" if in_fonts => font = Some(local == "majorFont"),
                        _ if in_colors && SLOTS.contains(&local) => slot = Some(local.to_string()),
                        "srgbClr" | "sysClr" if in_colors => {
                            let name = if local == "srgbClr" { "val" } else { "lastClr" };
                            let rgb = attr(&e, name).and_then(|v| hex_color(&v));
                            if let (Some(slot), Some(rgb)) = (slot.take(), rgb) {
                                // the first scheme wins over <a:extraClrSchemeLst>
                                self.colors.entry(slot).or_insert(rgb);
                            }
                        }
                        "latin" | "ea" | "cs" | "font" => {
                            let scheme = match font {
                                Some(true) => &mut self.major,
                                Some(false) => &mut self.minor,
                                None => continue,
                            };
                            let face = filled("typeface");
                            match local {
                                "latin" => scheme.latin = face,
                                "ea" => scheme.ea = face,
                                "cs" => scheme.cs = face,
                                _ => scheme.scripts.extend(filled("script").zip(face)),
                            }
                        }
                        _ => {}
                    }
                }
                Event::End(e) => match e.local_name().as_ref() {
                    "clrScheme" => in_colors = false,
                    "fontScheme" => in_fonts = false,
                    "majorFont" | "minorFont" => font = None,
                    _ => {}
                },
                Event::Eof => return Ok(()),
                _ => {}
            }
        }
    }

    /// `RRGGBB` of the `ST_ThemeColor` `name` (`accent1`, `text1`, `background2`, ...) through
    /// `w:clrSchemeMapping`, tinted or shaded. Word applies the tint when both are given.
    pub(crate) fn color(&self, name: &str, tint: Option<u8>, shade: Option<u8>) -> Option<String> {
        let (key, default) = match name {
            "background1" => ("bg1", "light1"),
            "text1" => ("t1", "dark1"),
            "background2" => ("bg2", "light2"),
            "text2" => ("t2", "dark2"),
            "dark1" | "light1" | "dark2" | "light2" => ("", name),
            _ => (name, name),
        };
        let slot = match self.mapping.get(key).map_or(default, String::as_str) {
            "dark1" => "dk1",
            "light1" => "lt1",
            "dark2" => "dk2",
            "light2" => "lt2",
            "hyperlink" => "hlink",
            "followedHyperlink" => "folHlink",
            other => other,
        };
        let rgb = self.colors.get(slot)?;
        Some(match (tint, shade) {
            (Some(tint), _) => tint_shade(rgb, tint, true),
            (None, Some(shade)) => tint_shade(rgb, shade, false),
            (None, None) => rgb.clone(),
        })
    }

    /// The theme colour element `e` names with its `name`, `tint` and `shade` attributes; `None` when
    /// it names none, or one this theme cannot resolve (the caller then falls back to the cached
    /// hex value next to it).
    pub(crate) fn themed(&self, e: &BytesStart, [name, tint, shade]: [&str; 3]) -> Option<String> {
        let byte = |a: &str| attr(e, a).and_then(|v| u8::from_str_radix(&v, 16).ok());
        self.color(&attr(e, name)?, byte(tint), byte(shade))
    }

    /// With no East Asian language hint, defer script selection to the run text.
    pub(crate) fn hangul_font(&self, name: &str) -> Option<String> {
        let scheme = match name {
            "majorEastAsia" => &self.major,
            "minorEastAsia" => &self.minor,
            _ => return None,
        };
        if self.ea_lang.as_deref().is_some_and(|lang| !lang.is_empty()) || scheme.ea.is_some() {
            return None;
        }
        scheme.scripts.get("Hang").cloned()
    }

    /// The typeface of an `ST_Theme` font `name` (`minorHAnsi`, `majorEastAsia`, `minorBidi`, ...).
    /// An empty `<a:ea>` / `<a:cs>` falls back to the `<a:font>` of the `w:themeFontLang` script.
    pub(crate) fn font(&self, name: &str) -> Option<String> {
        let (scheme, kind) = match (name.strip_prefix("major"), name.strip_prefix("minor")) {
            (Some(kind), _) => (&self.major, kind),
            (_, Some(kind)) => (&self.minor, kind),
            _ => return None,
        };
        let script = |lang: &Option<String>| {
            let lang = lang.as_deref()?.to_ascii_lowercase();
            let script = match lang.split('-').next()? {
                "ko" => "Hang",
                "ja" => "Jpan",
                "zh" if ["tw", "hk", "mo", "hant"].iter().any(|r| lang.contains(r)) => "Hant",
                "zh" => "Hans",
                "ar" | "fa" | "ur" => "Arab",
                "he" => "Hebr",
                "th" => "Thai",
                _ => return None,
            };
            scheme.scripts.get(script).cloned()
        };
        match kind {
            "Ascii" | "HAnsi" => scheme.latin.clone(),
            "EastAsia" => scheme.ea.clone().or_else(|| script(&self.ea_lang)),
            "Bidi" => scheme.cs.clone().or_else(|| script(&self.bidi_lang)),
            _ => None,
        }
    }
}
