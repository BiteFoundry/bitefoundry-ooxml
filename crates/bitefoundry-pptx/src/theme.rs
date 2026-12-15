//! DrawingML colors and the theme style matrix.
use crate::{
    overlay::WorkingParts,
    shapes::put_child,
    slide_ops::related,
    text::{parse_fill, parse_line, parse_shadow, render_color_xml},
    xml_util::{parse, patch_attr, splice, xml_escape_attr, Element, NS_DML, REL_THEME},
    ColorSpec, ColorTransform, EffectSpec, FillSpec, FontCollection, FontStyleRef, LineSpec,
    PptxError, Result, RgbaColor, StyleMatrixRef,
};
use std::collections::BTreeMap;
pub type ColorMap = BTreeMap<String, String>;
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct Theme {
    pub name: String,
    pub colors: BTreeMap<String, RgbaColor>,
    /// Theme font token or token prefix and script, e.g. +mj-lt, +mn-Hang.
    pub fonts: BTreeMap<String, String>,
    /// Original style XML by list name, in one-based style reference order.
    pub formats: BTreeMap<String, Vec<String>>,
    pub fill_styles: Vec<FillSpec>,
    /// Fill references from 1001 name these.
    pub bg_fill_styles: Vec<FillSpec>,
    pub line_styles: Vec<LineSpec>,
    pub effect_styles: Vec<EffectSpec>,
}
/// The theme style list a \`p:style\` reference indexes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum StyleMatrix {
    Fill,
    Line,
    Effect,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ThemeStyle {
    Fill(FillSpec),
    Line(LineSpec),
    Effect(EffectSpec),
}
impl Theme {
    pub fn parse(xml: &str) -> Result<Self> {
        let mut root = parse(xml)?;
        let mut t = Self {
            name: root.attr("name").unwrap_or_default().into(),
            ..Default::default()
        };
        let el = match root
            .children
            .iter()
            .position(|n| n.is(NS_DML, "themeElements"))
        {
            Some(i) => &mut root.children[i],
            None => &mut root,
        };
        t.load(el, xml);
        Ok(t)
    }
    /// Apply a \`ppt/theme/themeOverride*.xml\` part. Each scheme it has
    /// replaces the theme's.
    pub fn apply_override(&mut self, xml: &str) -> Result<()> {
        self.load(&mut parse(xml)?, xml);
        Ok(())
    }
    fn load(&mut self, el: &mut Element, xml: &str) {
        if let Some(scheme) = el.a("clrScheme") {
            self.colors.clear();
            for slot in &scheme.children {
                if let Some(c) = slot
                    .children
                    .iter()
                    .find_map(parse_color)
                    .and_then(|c| self.resolve(&c, &ColorMap::new(), None))
                {
                    self.colors.insert(slot.name.clone(), c);
                }
            }
        }
        if let Some(scheme) = el.a("fontScheme") {
            self.fonts.clear();
            for (name, key) in [("majorFont", "+mj"), ("minorFont", "+mn")] {
                for f in scheme.a(name).into_iter().flat_map(|f| &f.children) {
                    let Some(face) = f.attr("typeface").filter(|s| !s.is_empty()) else {
                        continue;
                    };
                    let suffix = match f.name.as_str() {
                        "latin" => "lt",
                        "ea" => "ea",
                        "cs" => "cs",
                        "font" => f.attr("script").unwrap_or_default(),
                        _ => continue,
                    };
                    self.fonts.insert(format!("{key}-{suffix}"), face.into());
                }
            }
        }
        let Some(fmt) = el.children.iter_mut().find(|n| n.is(NS_DML, "fmtScheme")) else {
            return;
        };
        for list in &fmt.children {
            self.formats.insert(
                list.name.clone(),
                list.children
                    .iter()
                    .map(|n| xml[n.range()].into())
                    .collect(),
            );
        }
        let mut entries = |name: &str| {
            fmt.children
                .iter_mut()
                .find(|n| n.is(NS_DML, name))
                .map(|n| std::mem::take(&mut n.children))
                .unwrap_or_default()
                .into_iter()
                .filter(|n| n.uri == NS_DML)
        };
        // A fill entry is the fill element itself, which parse_fill looks for among children.
        let fill = |n| {
            parse_fill(&Element {
                children: vec![n],
                ..Default::default()
            })
        };
        self.fill_styles = entries("fillStyleLst").map(fill).collect();
        self.bg_fill_styles = entries("bgFillStyleLst").map(fill).collect();
        self.line_styles = entries("lnStyleLst").map(|n| parse_line(&n)).collect();
        self.effect_styles = entries("effectStyleLst")
            .map(|n| EffectSpec {
                outer_shadow: parse_shadow(&n),
                ..Default::default()
            })
            .collect();
    }
    /// A fill reference uses 1..=999 for fills and 1001.. for backgrounds.
    pub fn solid_fill(
        &self,
        index: u32,
        map: &ColorMap,
        ph: Option<RgbaColor>,
    ) -> Option<RgbaColor> {
        let r = StyleMatrixRef {
            idx: index,
            color: None,
        };
        match self.resolve_style_matrix(StyleMatrix::Fill, &r)? {
            ThemeStyle::Fill(FillSpec::Solid(c)) => self.resolve(&c, map, ph),
            _ => None,
        }
    }
    /// The theme style an \`a:fillRef\`, \`a:lnRef\` or \`a:effectRef\` names, with
    /// phClr replaced by the reference's color. idx is one-based, and fill
    /// references from 1001 name bgFillStyleLst. idx 0 means no style.
    pub fn resolve_style_matrix(
        &self,
        kind: StyleMatrix,
        r: &StyleMatrixRef,
    ) -> Option<ThemeStyle> {
        let i = (r.idx as usize).checked_sub(1)?;
        let mut style = match kind {
            StyleMatrix::Fill if r.idx > 1000 => {
                ThemeStyle::Fill(self.bg_fill_styles.get(i - 1000)?.clone())
            }
            StyleMatrix::Fill => ThemeStyle::Fill(self.fill_styles.get(i)?.clone()),
            StyleMatrix::Line => ThemeStyle::Line(self.line_styles.get(i)?.clone()),
            StyleMatrix::Effect => ThemeStyle::Effect(self.effect_styles.get(i)?.clone()),
        };
        if let Some(ph) = &r.color {
            let colors = match &mut style {
                ThemeStyle::Fill(f) => fill_colors(f),
                ThemeStyle::Line(l) => fill_colors(&mut l.fill),
                ThemeStyle::Effect(e) => [&mut e.outer_shadow, &mut e.inner_shadow]
                    .into_iter()
                    .filter_map(|s| s.as_mut().map(|s| &mut s.color))
                    .chain(e.glow.as_mut().map(|g| &mut g.color))
                    .collect(),
            };
            for c in colors {
                if matches!(c, ColorSpec::Scheme(k, _) if k == "phClr") {
                    let mut new = ph.clone();
                    transforms(&mut new).extend(transforms(c).iter().copied());
                    *c = new;
                }
            }
        }
        Some(style)
    }
    /// The face an \`a:fontRef\` names for a kind (lt, ea or cs) and script, or
    /// None for idx="none".
    pub fn resolve_font_ref(&self, r: &FontStyleRef, kind: &str, script: &str) -> Option<&str> {
        let set = match r.idx {
            FontCollection::Major => "+mj",
            FontCollection::Minor => "+mn",
            FontCollection::None => return None,
        };
        self.font(&format!("{set}-{kind}"), script)
    }
    pub fn font(&self, token: &str, script: &str) -> Option<&str> {
        let (prefix, kind) = token.rsplit_once('-')?;
        if kind != "lt" && !script.is_empty() {
            if let Some(face) = self.fonts.get(&format!("{prefix}-{script}")) {
                return Some(face);
            }
        }
        self.fonts.get(token).map(String::as_str)
    }
    /// Apply the color's transforms in order. phClr takes ph.
    pub fn resolve(
        &self,
        spec: &ColorSpec,
        map: &ColorMap,
        ph: Option<RgbaColor>,
    ) -> Option<RgbaColor> {
        use ColorSpec::*;
        let mut c = Channels {
            rgb: [0.; 3],
            alpha: 1.,
            hsl: None,
        };
        let ops = match spec {
            Srgb(rgb, t) => {
                c.rgb = unit(*rgb);
                t
            }
            Scheme(k, t) => {
                let base = if k == "phClr" {
                    ph?
                } else {
                    let key = map.get(k).map(String::as_str).unwrap_or(match k.as_str() {
                        "tx1" => "dk1",
                        "tx2" => "dk2",
                        "bg1" => "lt1",
                        "bg2" => "lt2",
                        s => s,
                    });
                    *self.colors.get(key)?
                };
                c.rgb = unit([base.r, base.g, base.b]);
                c.alpha = base.a as f64 / 255.;
                t
            }
            Sys(k, rgb, t) => {
                c.rgb = unit(rgb.or_else(|| lookup(SYSTEM, k))?);
                t
            }
            Preset(k, t) => {
                c.rgb = unit(preset(k)?);
                t
            }
            Hsl(h, s, l, t) => {
                // Keep hue and saturation across HSL transforms, even through gray.
                let hsl = (*h as f64 / 21600000., pct(*s), pct(*l));
                c.rgb = from_hsl(hsl.0, hsl.1, hsl.2);
                c.hsl = Some(hsl);
                t
            }
            ScRgb(r, g, b, t) => {
                c.rgb = [*r, *g, *b].map(|v| gamma(pct(v)));
                t
            }
        };
        for op in ops {
            c.apply(*op);
        }
        let [r, g, b] = c.rgb.map(byte);
        Some(RgbaColor {
            r,
            g,
            b,
            a: byte(c.alpha),
        })
    }
}

struct Channels {
    /// sRGB, 0..=1.
    rgb: [f64; 3],
    alpha: f64,
    hsl: Option<(f64, f64, f64)>,
}
impl Channels {
    fn apply(&mut self, op: ColorTransform) {
        use ColorTransform::*;
        let turn = |v: i32| v as f64 / 21600000.;
        match op {
            Alpha(v) => self.alpha = pct(v),
            AlphaMod(v) => self.alpha *= pct(v),
            AlphaOff(v) => self.alpha += pct(v),
            LumMod(_) | LumOff(_) | SatMod(_) | SatOff(_) | Hue(_) | HueMod(_) | HueOff(_)
            | Comp => {
                let (mut h, mut s, mut l) = self.hsl.unwrap_or_else(|| to_hsl(self.rgb));
                match op {
                    LumMod(v) => l *= pct(v),
                    LumOff(v) => l += pct(v),
                    SatMod(v) => s *= pct(v),
                    SatOff(v) => s += pct(v),
                    Hue(v) => h = turn(v),
                    HueMod(v) => h *= pct(v),
                    HueOff(v) => h += turn(v),
                    _ => h += 0.5,
                }
                let (h, s, l) = (h.rem_euclid(1.), s.clamp(0., 1.), l.clamp(0., 1.));
                self.hsl = Some((h, s, l));
                self.rgb = from_hsl(h, s, l);
            }
            _ => {
                self.hsl = None;
                // Tint, shade and the component transforms work on linear RGB.
                let [r, g, b] = self.rgb;
                self.rgb = match op {
                    Tint(v) => self.rgb.map(|c| gamma(linear(c) * pct(v) + 1. - pct(v))),
                    Shade(v) => self.rgb.map(|c| gamma(linear(c) * pct(v))),
                    Inv => self.rgb.map(|c| 1. - c),
                    Gray => [0.2126 * r + 0.7152 * g + 0.0722 * b; 3],
                    Gamma => self.rgb.map(gamma),
                    InvGamma => self.rgb.map(linear),
                    _ => {
                        let (i, v) = match op {
                            Red(v) | RedMod(v) | RedOff(v) => (0, v),
                            Green(v) | GreenMod(v) | GreenOff(v) => (1, v),
                            Blue(v) | BlueMod(v) | BlueOff(v) => (2, v),
                            _ => unreachable!(),
                        };
                        let mut rgb = self.rgb;
                        let c = linear(rgb[i]);
                        rgb[i] = gamma(match op {
                            Red(_) | Green(_) | Blue(_) => pct(v),
                            RedMod(_) | GreenMod(_) | BlueMod(_) => c * pct(v),
                            _ => c + pct(v),
                        });
                        rgb
                    }
                };
            }
        }
        self.alpha = self.alpha.clamp(0., 1.);
    }
}

fn fill_colors(f: &mut FillSpec) -> Vec<&mut ColorSpec> {
    match f {
        FillSpec::Solid(c) => vec![c],
        FillSpec::Gradient { stops, .. } => stops.iter_mut().map(|(_, c)| c).collect(),
        FillSpec::Pattern { fg, bg, .. } => fg.iter_mut().chain(bg).collect(),
        _ => vec![],
    }
}
fn transforms(spec: &mut ColorSpec) -> &mut Vec<ColorTransform> {
    use ColorSpec::*;
    match spec {
        Srgb(_, t)
        | Scheme(_, t)
        | Sys(_, _, t)
        | Preset(_, t)
        | Hsl(_, _, _, t)
        | ScRgb(_, _, _, t) => t,
    }
}

pub fn color_map(node: &Element, master: &ColorMap, inherited: &ColorMap) -> ColorMap {
    let over = node.p("clrMapOvr");
    if over.is_some_and(|n| n.a("masterClrMapping").is_some()) {
        return master.clone();
    }
    let mut map = inherited.clone();
    if let Some(m) = node.p("clrMap").or_else(|| over?.a("overrideClrMapping")) {
        map.extend(m.attrs.clone());
    }
    map
}
pub(crate) fn percent(s: &str) -> Option<i32> {
    if let Some(v) = s.strip_suffix('%') {
        let value = (v.parse::<f64>().ok()? * 1000.).round();
        (i32::MIN as f64..=i32::MAX as f64)
            .contains(&value)
            .then_some(value as i32)
    } else {
        s.parse().ok()
    }
}
/// Parse a color and its transforms, which [Theme::resolve] applies.
pub fn parse_color(n: &Element) -> Option<ColorSpec> {
    use ColorSpec::*;
    use ColorTransform::*;
    if n.uri != NS_DML {
        return None;
    }
    let mut ops = Vec::new();
    for e in n.children.iter().filter(|e| e.uri == NS_DML) {
        let v = e.attr("val").and_then(percent);
        ops.push(match (e.name.as_str(), v) {
            ("comp", _) => Comp,
            ("inv", _) => Inv,
            ("gray", _) => Gray,
            ("gamma", _) => Gamma,
            ("invGamma", _) => InvGamma,
            (_, None) => continue,
            ("lum", Some(v)) => {
                ops.extend([LumMod(0), LumOff(v)]);
                continue;
            }
            ("sat", Some(v)) => {
                ops.extend([SatMod(0), SatOff(v)]);
                continue;
            }
            (name, Some(v)) => match name {
                "lumMod" => LumMod(v),
                "lumOff" => LumOff(v),
                "satMod" => SatMod(v),
                "satOff" => SatOff(v),
                "tint" => Tint(v),
                "shade" => Shade(v),
                "alpha" => Alpha(v),
                "alphaMod" => AlphaMod(v),
                "alphaOff" => AlphaOff(v),
                "hue" => Hue(v),
                "hueMod" => HueMod(v),
                "hueOff" => HueOff(v),
                "red" => Red(v),
                "redMod" => RedMod(v),
                "redOff" => RedOff(v),
                "green" => Green(v),
                "greenMod" => GreenMod(v),
                "greenOff" => GreenOff(v),
                "blue" => Blue(v),
                "blueMod" => BlueMod(v),
                "blueOff" => BlueOff(v),
                _ => continue,
            },
        });
    }
    let v = n.attr("val");
    let p = |k| percent(n.attr(k)?);
    Some(match n.name.as_str() {
        "srgbClr" => Srgb(hex(v?)?, ops),
        "schemeClr" => Scheme(v?.into(), ops),
        "sysClr" => Sys(v?.into(), n.attr("lastClr").and_then(hex), ops),
        "prstClr" => Preset(v?.into(), ops),
        "hslClr" => Hsl(n.num("hue")?, p("sat")?, p("lum")?, ops),
        "scrgbClr" => ScRgb(p("r")?, p("g")?, p("b")?, ops),
        _ => return None,
    })
}
/// Windows defaults for sysClr without lastClr.
const SYSTEM: &str = "
scrollBar=C8C8C8 background=000000 activeCaption=99B4D1 inactiveCaption=BFCDDB menu=F0F0F0
window=FFFFFF windowFrame=646464 menuText=000000 windowText=000000 captionText=000000
activeBorder=B4B4B4 inactiveBorder=F4F7FC appWorkspace=ABABAB highlight=3399FF highlightText=FFFFFF
btnFace=F0F0F0 btnShadow=A0A0A0 grayText=6D6D6D btnText=000000 inactiveCaptionText=434E54
btnHighlight=FFFFFF 3dDkShadow=696969 3dLight=E3E3E3 infoText=000000 infoBk=FFFFE1
hotLight=0066CC gradientActiveCaption=B9D1EA gradientInactiveCaption=D7E4F2 menuHighlight=3399FF menuBar=F0F0F0
";
fn lookup(table: &str, key: &str) -> Option<[u8; 3]> {
    table.split_whitespace().find_map(|s| {
        let (k, v) = s.split_once('=')?;
        (k == key).then(|| hex(v)).flatten()
    })
}
fn hex(s: &str) -> Option<[u8; 3]> {
    if s.len() != 6 {
        return None;
    }
    let [_, r, g, b] = u32::from_str_radix(s, 16).ok()?.to_be_bytes();
    Some([r, g, b])
}
fn preset(name: &str) -> Option<[u8; 3]> {
    // DrawingML accepts abbreviated dark, medium and light prefixes.
    let key = name.to_ascii_lowercase().replace("grey", "gray");
    let key = match key.get(..2) {
        Some("dk") => key.replacen("dk", "dark", 1),
        Some("lt") => key.replacen("lt", "light", 1),
        _ if key.starts_with("med") && !key.starts_with("medium") => {
            key.replacen("med", "medium", 1)
        }
        _ => key,
    };
    const COLORS: &str = "
aliceblue=F0F8FF antiquewhite=FAEBD7 aqua=00FFFF aquamarine=7FFFD4 azure=F0FFFF
beige=F5F5DC bisque=FFE4C4 black=000000 blanchedalmond=FFEBCD blue=0000FF
blueviolet=8A2BE2 brown=A52A2A burlywood=DEB887 cadetblue=5F9EA0 chartreuse=7FFF00
chocolate=D2691E coral=FF7F50 cornflowerblue=6495ED cornsilk=FFF8DC crimson=DC143C
cyan=00FFFF darkblue=00008B darkcyan=008B8B darkgoldenrod=B8860B darkgray=A9A9A9
darkgreen=006400 darkkhaki=BDB76B darkmagenta=8B008B darkolivegreen=556B2F darkorange=FF8C00
darkorchid=9932CC darkred=8B0000 darksalmon=E9967A darkseagreen=8FBC8F darkslateblue=483D8B
darkslategray=2F4F4F darkturquoise=00CED1 darkviolet=9400D3 deeppink=FF1493 deepskyblue=00BFFF
dimgray=696969 dodgerblue=1E90FF firebrick=B22222 floralwhite=FFFAF0 forestgreen=228B22
fuchsia=FF00FF gainsboro=DCDCDC ghostwhite=F8F8FF gold=FFD700 goldenrod=DAA520
gray=808080 green=008000 greenyellow=ADFF2F honeydew=F0FFF0 hotpink=FF69B4
indianred=CD5C5C indigo=4B0082 ivory=FFFFF0 khaki=F0E68C lavender=E6E6FA
lavenderblush=FFF0F5 lawngreen=7CFC00 lemonchiffon=FFFACD lightblue=ADD8E6 lightcoral=F08080
lightcyan=E0FFFF lightgoldenrodyellow=FAFAD2 lightgray=D3D3D3 lightgreen=90EE90 lightpink=FFB6C1
lightsalmon=FFA07A lightseagreen=20B2AA lightskyblue=87CEFA lightslategray=778899 lightsteelblue=B0C4DE
lightyellow=FFFFE0 lime=00FF00 limegreen=32CD32 linen=FAF0E6 magenta=FF00FF
maroon=800000 mediumaquamarine=66CDAA mediumblue=0000CD mediumorchid=BA55D3 mediumpurple=9370DB
mediumseagreen=3CB371 mediumslateblue=7B68EE mediumspringgreen=00FA9A mediumturquoise=48D1CC mediumvioletred=C71585
midnightblue=191970 mintcream=F5FFFA mistyrose=FFE4E1 moccasin=FFE4B5 navajowhite=FFDEAD
navy=000080 oldlace=FDF5E6 olive=808000 olivedrab=6B8E23 orange=FFA500
orangered=FF4500 orchid=DA70D6 palegoldenrod=EEE8AA palegreen=98FB98 paleturquoise=AFEEEE
palevioletred=DB7093 papayawhip=FFEFD5 peachpuff=FFDAB9 peru=CD853F pink=FFC0CB
plum=DDA0DD powderblue=B0E0E6 purple=800080 red=FF0000 rosybrown=BC8F8F
royalblue=4169E1 saddlebrown=8B4513 salmon=FA8072 sandybrown=F4A460 seagreen=2E8B57
seashell=FFF5EE sienna=A0522D silver=C0C0C0 skyblue=87CEEB slateblue=6A5ACD
slategray=708090 snow=FFFAFA springgreen=00FF7F steelblue=4682B4 tan=D2B48C
teal=008080 thistle=D8BFD8 tomato=FF6347 turquoise=40E0D0 violet=EE82EE
wheat=F5DEB3 white=FFFFFF whitesmoke=F5F5F5 yellow=FFFF00 yellowgreen=9ACD32
";
    lookup(COLORS, &key)
}

fn unit(c: [u8; 3]) -> [f64; 3] {
    c.map(|v| v as f64 / 255.)
}
fn pct(v: i32) -> f64 {
    v as f64 / 100000.
}
fn byte(v: f64) -> u8 {
    (v * 255.).round() as u8
}
fn linear(v: f64) -> f64 {
    if v <= 0.04045 {
        v / 12.92
    } else {
        ((v + 0.055) / 1.055).powf(2.4)
    }
}
fn gamma(v: f64) -> f64 {
    let v = v.clamp(0., 1.);
    if v <= 0.0031308 {
        12.92 * v
    } else {
        1.055 * v.powf(1. / 2.4) - 0.055
    }
}
fn to_hsl([r, g, b]: [f64; 3]) -> (f64, f64, f64) {
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let d = max - min;
    let l = (max + min) / 2.;
    if d == 0. {
        return (0., 0., l);
    }
    let h = if max == r {
        (g - b) / d
    } else if max == g {
        (b - r) / d + 2.
    } else {
        (r - g) / d + 4.
    };
    ((h / 6.).rem_euclid(1.), d / (1. - (2. * l - 1.).abs()), l)
}
fn from_hsl(h: f64, s: f64, l: f64) -> [f64; 3] {
    let l = l.clamp(0., 1.);
    let a = s.clamp(0., 1.) * l.min(1. - l);
    [0., 8., 4.].map(|n| {
        let k = (n + h * 12.).rem_euclid(12.);
        l - a * (k - 3.).min(9. - k).clamp(-1., 1.)
    })
}

/// [crate::PptxEdit::SetThemeVariant]: patch the color slots and font faces of
/// the master's theme in place.
pub fn set_theme_variant(
    w: &mut WorkingParts<'_>,
    master: &str,
    colors: &BTreeMap<String, ColorSpec>,
    fonts: &BTreeMap<String, String>,
) -> Result<()> {
    let part = related(w, master, REL_THEME)?
        .ok_or_else(|| PptxError::NotFound(format!("{master} theme")))?;
    let xml = w.read_utf8(&part)?;
    let root = parse(&xml)?;
    let el = root.a("themeElements").unwrap_or(&root);
    let mut changes = Vec::new();
    for (slot, spec) in colors {
        let n = el
            .a("clrScheme")
            .and_then(|s| s.a(slot))
            .ok_or_else(|| PptxError::NotFound(format!("theme color {slot}")))?;
        let old = n.children.iter().find(|c| c.uri == NS_DML);
        changes.push(put_child(&xml, n, old, n.close, render_color_xml(spec)?));
    }
    for (token, face) in fonts {
        let missing = || PptxError::NotFound(format!("theme font {token}"));
        let (set, kind) = token.split_once('-').ok_or_else(missing)?;
        let list = match set {
            "+mj" => "majorFont",
            "+mn" => "minorFont",
            _ => return Err(missing()),
        };
        let list = el
            .a("fontScheme")
            .and_then(|s| s.a(list))
            .ok_or_else(missing)?;
        let node = match kind {
            "lt" => list.a("latin"),
            "ea" | "cs" => list.a(kind),
            script => list
                .children
                .iter()
                .find(|f| f.is(NS_DML, "font") && f.attr("script") == Some(script)),
        };
        if let Some(n) = node {
            changes.push((
                n.span.start..n.body,
                patch_attr(n.open(&xml), "typeface", Some(face))?,
            ));
        } else if matches!(kind, "lt" | "ea" | "cs") {
            return Err(missing());
        } else {
            let at = list.a("extLst").map_or(list.close, |n| n.span.start);
            let font = format!(
                r#"<a:font script="{}" typeface="{}"/>"#,
                xml_escape_attr(kind),
                xml_escape_attr(face)
            );
            changes.push(put_child(&xml, list, None, at, font));
        }
    }
    w.stage(&part, splice(&xml, changes)?);
    Ok(())
}
