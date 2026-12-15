//! DrawingML colors and the theme style matrix.
use crate::{
    xml_util::{parse, Element, NS_DML},
    ColorSpec, ColorTransform, Result, RgbaColor,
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
    /// Solid entries parallel to fillStyleLst and bgFillStyleLst. Other
    /// entries keep their XML for gradient, image and pattern consumers.
    pub solid_styles: BTreeMap<String, Vec<Option<ColorSpec>>>,
}
impl Theme {
    pub fn parse(xml: &str) -> Result<Self> {
        let root = parse(xml)?;
        let mut t = Self {
            name: root.attr("name").unwrap_or_default().into(),
            ..Default::default()
        };
        let el = root.a("themeElements").unwrap_or(&root);
        if let Some(scheme) = el.a("clrScheme") {
            for slot in &scheme.children {
                if let Some(c) = slot
                    .children
                    .iter()
                    .find_map(|n| t.parse_color(n, &ColorMap::new(), None))
                    .and_then(|c| t.resolve(&c, &ColorMap::new(), None))
                {
                    t.colors.insert(slot.name.clone(), c);
                }
            }
        }
        for (name, key) in [("majorFont", "+mj"), ("minorFont", "+mn")] {
            if let Some(font) = el.a("fontScheme").and_then(|s| s.a(name)) {
                for f in &font.children {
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
                    t.fonts.insert(format!("{key}-{suffix}"), face.into());
                }
            }
        }
        if let Some(fmt) = el.a("fmtScheme") {
            for list in &fmt.children {
                if matches!(list.name.as_str(), "fillStyleLst" | "bgFillStyleLst") {
                    t.solid_styles.insert(
                        list.name.clone(),
                        list.children
                            .iter()
                            .map(|entry| {
                                if entry.is(NS_DML, "solidFill") {
                                    entry.children.iter().find_map(parse_color)
                                } else {
                                    None
                                }
                            })
                            .collect(),
                    );
                }
                t.formats.insert(
                    list.name.clone(),
                    list.children
                        .iter()
                        .map(|n| xml[n.range()].into())
                        .collect(),
                );
            }
        }
        Ok(t)
    }
    /// A fill reference uses 1..=999 for fills and 1001.. for backgrounds.
    pub fn solid_fill(
        &self,
        index: u32,
        map: &ColorMap,
        ph: Option<RgbaColor>,
    ) -> Option<RgbaColor> {
        let (list, i) = match index {
            1..=999 => ("fillStyleLst", index - 1),
            1001.. => ("bgFillStyleLst", index - 1001),
            _ => return None,
        };
        let spec = self.solid_styles.get(list)?.get(i as usize)?.as_ref()?;
        // Relative alpha and hue need the actual placeholder or mapped scheme color.
        if let Some(xml) = self.formats.get(list).and_then(|v| v.get(i as usize)) {
            if ["alphaMod", "alphaOff", "hueMod", "hueOff"]
                .iter()
                .any(|op| xml.contains(op))
            {
                // The saved fragment may inherit its DrawingML prefix from the theme.
                let (prefix, _) = xml.strip_prefix('<')?.split_once("solidFill")?;
                let namespace = match prefix.strip_suffix(':') {
                    Some(prefix) => format!("xmlns:{prefix}"),
                    None => "xmlns".into(),
                };
                let root = parse(&format!(r#"<root {namespace}="{NS_DML}">{xml}</root>"#)).ok()?;
                let spec = root
                    .children
                    .first()?
                    .children
                    .iter()
                    .find_map(|n| self.parse_color(n, map, ph))?;
                return self.resolve(&spec, map, ph);
            }
        }
        self.resolve(spec, map, ph)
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
    pub fn resolve(
        &self,
        spec: &ColorSpec,
        map: &ColorMap,
        ph: Option<RgbaColor>,
    ) -> Option<RgbaColor> {
        let (rgb, a, _) = self.channels(spec, map, ph)?;
        let [r, g, b] = rgb.map(byte);
        Some(RgbaColor { r, g, b, a })
    }

    fn channels(
        &self,
        spec: &ColorSpec,
        map: &ColorMap,
        ph: Option<RgbaColor>,
    ) -> Option<Channels> {
        use ColorSpec::*;
        let mut alpha = 255;
        // Keep hue and saturation across consecutive HSL operations, even
        // when an intermediate value is gray, pure black or pure white.
        let mut hsl = None;
        let (mut rgb, ops) = match spec {
            Srgb(c, t) => (unit(*c), t),
            Scheme(k, t) => {
                let c = if k == "phClr" {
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
                alpha = c.a;
                (unit([c.r, c.g, c.b]), t)
            }
            Sys(k, c, t) => (
                unit(c.or_else(|| match k.as_str() {
                    "windowText" | "btnText" => Some([0; 3]),
                    "window" => Some([255; 3]),
                    _ => None,
                })?),
                t,
            ),
            Preset(k, t) => (unit(preset(k)?), t),
            Hsl(h, s, l, t) => {
                let hue = *h as f64 / 21600000.;
                hsl = Some((hue, pct(*s), pct(*l)));
                (from_hsl(hue, pct(*s), pct(*l)), t)
            }
            ScRgb(r, g, b, t) => ([*r, *g, *b].map(|c| gamma(pct(c))), t),
        };
        for op in ops {
            use ColorTransform::*;
            match *op {
                Alpha(v) => alpha = byte(pct(v)),
                Tint(v) | Shade(v) => {
                    hsl = None;
                    let offset = if matches!(op, Tint(_)) {
                        1. - pct(v)
                    } else {
                        0.
                    };
                    rgb = rgb.map(|c| gamma(linear(c) * pct(v) + offset));
                }
                LumMod(_) | LumOff(_) | SatMod(_) | SatOff(_) => {
                    let (h, mut s, mut l) = hsl.unwrap_or_else(|| to_hsl(rgb));
                    match *op {
                        LumMod(v) => l *= pct(v),
                        LumOff(v) => l += pct(v),
                        SatMod(v) => s *= pct(v),
                        SatOff(v) => s += pct(v),
                        _ => unreachable!(),
                    }
                    hsl = Some((h, s.clamp(0., 1.), l.clamp(0., 1.)));
                    rgb = from_hsl(h, s, l);
                }
                // The other transforms are resolved from Stage 1B on.
                _ => {}
            }
        }
        Some((rgb, alpha, hsl))
    }

    /// Resolve relative transforms on scheme colors with their mapped base available.
    pub fn parse_color(
        &self,
        n: &Element,
        map: &ColorMap,
        ph: Option<RgbaColor>,
    ) -> Option<ColorSpec> {
        parse_with_base(n, |spec| self.channels(spec, map, ph))
    }
}
type Channels = ([f64; 3], u8, Option<(f64, f64, f64)>);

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
/// Parse a standalone color. Use [Theme::parse_color] for a scheme color whose
/// hue or opacity depends on the mapped color or a style reference.
pub fn parse_color(n: &Element) -> Option<ColorSpec> {
    parse_with_base(n, |spec| {
        Theme::default().channels(spec, &ColorMap::new(), None)
    })
}

fn parse_with_base(
    n: &Element,
    channels: impl Fn(&ColorSpec) -> Option<Channels>,
) -> Option<ColorSpec> {
    fn transforms(spec: &mut ColorSpec) -> &mut Vec<ColorTransform> {
        match spec {
            Srgb(_, t)
            | Scheme(_, t)
            | Sys(_, _, t)
            | Preset(_, t)
            | Hsl(_, _, _, t)
            | ScRgb(_, _, _, t) => t,
        }
    }
    if n.uri != NS_DML {
        return None;
    }
    let v = n.attr("val");
    let p = |k| percent(n.attr(k)?);
    use ColorSpec::*;
    use ColorTransform::*;
    let ops = Vec::new();
    let mut spec = match n.name.as_str() {
        "srgbClr" => Srgb(hex(v?)?, ops),
        "schemeClr" => Scheme(v?.into(), ops),
        "sysClr" => Sys(v?.into(), n.attr("lastClr").and_then(hex), ops),
        "prstClr" => Preset(v?.into(), ops),
        "hslClr" => Hsl(n.num("hue")?, p("sat")?, p("lum")?, ops),
        "scrgbClr" => ScRgb(p("r")?, p("g")?, p("b")?, ops),
        _ => return None,
    };
    let mut alpha = None;
    for e in n.children.iter().filter(|e| e.uri == NS_DML) {
        let Some(v) = e.attr("val").and_then(percent) else {
            continue;
        };
        let ops = transforms(&mut spec);
        match e.name.as_str() {
            "lumMod" => ops.push(LumMod(v)),
            "lumOff" => ops.push(LumOff(v)),
            "satMod" => ops.push(SatMod(v)),
            "satOff" => ops.push(SatOff(v)),
            "tint" => ops.push(Tint(v)),
            "shade" => ops.push(Shade(v)),
            "lum" => ops.extend([LumMod(0), LumOff(v)]),
            "sat" => ops.extend([SatMod(0), SatOff(v)]),
            "alpha" => {
                alpha = Some(pct(v).clamp(0., 1.));
                ops.push(Alpha(v));
            }
            "alphaMod" | "alphaOff" => {
                let a = alpha
                    .unwrap_or_else(|| channels(&spec).map_or(1., |(_, a, _)| a as f64 / 255.));
                let value = if e.name == "alphaMod" {
                    a * pct(v)
                } else {
                    a + pct(v)
                };
                let value = value.clamp(0., 1.);
                alpha = Some(value);
                let ops = transforms(&mut spec);
                let new = Alpha((value * 100000.).round() as i32);
                match ops.last_mut() {
                    Some(last @ Alpha(_)) => *last = new,
                    _ => ops.push(new),
                }
            }
            "hueMod" | "hueOff" => {
                let Some((rgb, a, hsl)) = channels(&spec) else {
                    continue;
                };
                let (h, s, l) = hsl.unwrap_or_else(|| to_hsl(rgb));
                let h = h.rem_euclid(1.);
                let hue = if e.name == "hueMod" {
                    h * pct(v)
                } else {
                    h + v as f64 / 21600000.
                };
                let mut ops = vec![];
                if a != 255 || alpha.is_some() {
                    let a = alpha.unwrap_or(a as f64 / 255.);
                    ops.push(Alpha((a * 100000.).round() as i32));
                }
                spec = Hsl(
                    (hue.rem_euclid(1.) * 21600000.).round() as i32 % 21600000,
                    (s * 100000.).round() as i32,
                    (l * 100000.).round() as i32,
                    ops,
                );
            }
            _ => {}
        }
    }
    Some(spec)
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
    COLORS.split_whitespace().find_map(|s| {
        let (k, v) = s.split_once('=')?;
        (k == key).then(|| hex(v)).flatten()
    })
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
    (h / 6., d / (1. - (2. * l - 1.).abs()), l)
}
fn from_hsl(h: f64, s: f64, l: f64) -> [f64; 3] {
    let l = l.clamp(0., 1.);
    let a = s.clamp(0., 1.) * l.min(1. - l);
    [0., 8., 4.].map(|n| {
        let k = (n + h * 12.).rem_euclid(12.);
        l - a * (k - 3.).min(9. - k).clamp(-1., 1.)
    })
}

/// [crate::PptxEdit::SetThemeVariant].
pub fn set_theme_variant(
    _w: &mut crate::WorkingParts<'_>,
    _master: &str,
    _colors: &BTreeMap<String, ColorSpec>,
    _fonts: &BTreeMap<String, String>,
) -> Result<()> {
    Err(crate::PptxError::Unsupported("theme variant".into()))
}
