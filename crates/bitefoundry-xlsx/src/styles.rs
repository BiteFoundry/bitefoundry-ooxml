use crate::reader::{attr, decimal, flag, number, walk, xml_err, MAIN, STYLES};
use crate::xml_util::{self as xml, attribute, prefix, xml_escape_attr};
use crate::PatchField::{Clear, Keep, Set};
use crate::{types::*, XlsxWorkbook};
use quick_xml::events::BytesStart;
use std::collections::{BTreeMap, HashMap};

pub(crate) fn blank_styles() -> String {
    defaults("")
}

fn defaults(p: &str) -> String {
    let ns = if p.is_empty() {
        String::new()
    } else {
        format!(":{}", p.trim_end_matches(':'))
    };
    format!(
        r#"<{p}styleSheet xmlns{ns}="{MAIN}">
<{p}fonts count="1"><{p}font><{p}sz val="11"/><{p}name val="Calibri"/></{p}font></{p}fonts>
<{p}fills count="2"><{p}fill><{p}patternFill patternType="none"/></{p}fill><{p}fill><{p}patternFill patternType="gray125"/></{p}fill></{p}fills>
<{p}borders count="1"><{p}border><{p}left/><{p}right/><{p}top/><{p}bottom/><{p}diagonal/></{p}border></{p}borders>
<{p}cellStyleXfs count="1"><{p}xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></{p}cellStyleXfs>
<{p}cellXfs count="1"><{p}xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></{p}cellXfs>
<{p}cellStyles count="1"><{p}cellStyle name="Normal" xfId="0" builtinId="0"/></{p}cellStyles>
</{p}styleSheet>"#
    )
}

// Keep the original tags, inter-element text and unrecognized subtrees intact.
// Only descend as far as a border edge's color. Deeper markup stays in the tail.
#[derive(Clone, Default)]
struct Node {
    name: String,
    tag: String,
    children: Vec<Node>,
    tail: String,
}

impl Node {
    fn parse(part: &str, source: &str) -> Result<Self, XlsxError> {
        let mut stack = vec![Node::default()];
        let mut pos = 0;
        walk(part, source, |path, event| {
            let depth = 5 + usize::from(path.starts_with("/styleSheet/dxfs/"));
            if path.matches('/').count() > depth || path.contains("/?") {
                return Ok(());
            }
            let parent = stack.last_mut().unwrap();
            let start = if event.tag.is_some() {
                event.span.start
            } else {
                event.span.start + parent.tag.len() + event.content.len()
            };
            if pos < start {
                parent.children.push(Node {
                    tag: source[pos..start].into(),
                    ..Self::default()
                });
            }
            if event.tag.is_some() {
                stack.push(Node {
                    name: path.rsplit('/').next().unwrap().into(),
                    tag: source[event.span.clone()].into(),
                    ..Self::default()
                });
            } else {
                let mut node = stack.pop().unwrap();
                node.tail = source[start..event.span.end].into();
                stack.last_mut().unwrap().children.push(node);
            }
            pos = event.span.end;
            Ok(())
        })?;
        let mut doc = stack.pop().unwrap();
        doc.tail = source[pos..].into();
        Ok(doc)
    }

    fn named(&self, name: &'static str) -> impl Iterator<Item = &Self> {
        self.children.iter().filter(move |n| n.name == name)
    }

    fn child(&self, name: &str) -> Option<&Self> {
        self.children.iter().find(|n| n.name == name)
    }

    fn items(&self, group: &str, item: &'static str) -> impl Iterator<Item = &Self> {
        self.child(group)
            .into_iter()
            .flat_map(move |c| c.named(item))
    }

    fn get(&self, key: &str) -> Option<&str> {
        xml::attr(&self.tag, key)
    }

    fn text(&self, part: &str, key: &str) -> Result<Option<String>, XlsxError> {
        self.get(key)
            .map(|s| {
                quick_xml::escape::unescape(s)
                    .map(|v| v.into_owned())
                    .map_err(|e| xml_err(part, e))
            })
            .transpose()
    }

    fn id(&self, part: &str, key: &str) -> Result<Option<u32>, XlsxError> {
        self.get(key)
            .map(|s| {
                s.parse()
                    .map_err(|_| xml_err(part, format!("invalid {key}={s:?}")))
            })
            .transpose()
    }

    fn flag(&self, key: &str, default: bool) -> bool {
        self.get(key)
            .map_or(default, |s| matches!(s, "1" | "true" | "on"))
    }

    fn color(&self, part: &str, name: &str) -> Result<Option<StyleColor>, XlsxError> {
        use quick_xml::events::Event;
        let Some(c) = self.child(name) else {
            return Ok(None);
        };
        let mut reader = quick_xml::Reader::from_str(&c.tag);
        match reader.read_event().map_err(|e| xml_err(part, e))? {
            Event::Start(e) | Event::Empty(e) => color(part, &e),
            _ => Ok(None),
        }
    }
}

#[derive(Default)]
pub(crate) struct StylesTable {
    doc: Node,
    dxfs: Vec<DxfStyle>,
    custom_num_fmts: BTreeMap<u32, String>,
    // The public structs omit scheme and diagonal. Retain both alongside them.
    fonts: Vec<(FontStyle, Option<String>)>,
    fills: Vec<FillStyle>,
    borders: Vec<(BorderStyle, BorderEdge)>,
    style_xfs: Vec<CellXf>,
    cell_xfs: Vec<CellXf>,
    normal: Option<u32>,
}

#[derive(Clone, Default)]
struct CellXf {
    num_fmt_id: u32,
    font_id: u32,
    fill_id: u32,
    border_id: u32,
    alignment: AlignmentStyle,
    protection: ProtectionStyle,
}

// The same SpreadsheetML spellings are used in both directions.
const HORIZONTAL: &[(HorizontalAlign, &str)] = {
    use HorizontalAlign::*;
    &[
        (General, "general"),
        (Left, "left"),
        (Center, "center"),
        (Right, "right"),
        (Fill, "fill"),
        (Justify, "justify"),
        (CenterContinuous, "centerContinuous"),
        (Distributed, "distributed"),
    ]
};
const VERTICAL: &[(VerticalAlign, &str)] = {
    use VerticalAlign::*;
    &[
        (Top, "top"),
        (Center, "center"),
        (Bottom, "bottom"),
        (Justify, "justify"),
        (Distributed, "distributed"),
    ]
};
const LINE: &[(BorderLineStyle, &str)] = {
    use BorderLineStyle::*;
    &[
        (None, "none"),
        (Thin, "thin"),
        (Medium, "medium"),
        (Dashed, "dashed"),
        (Dotted, "dotted"),
        (Thick, "thick"),
        (Double, "double"),
        (Hair, "hair"),
        (MediumDashed, "mediumDashed"),
        (DashDot, "dashDot"),
        (MediumDashDot, "mediumDashDot"),
        (DashDotDot, "dashDotDot"),
        (MediumDashDotDot, "mediumDashDotDot"),
        (SlantDashDot, "slantDashDot"),
    ]
};

fn enum_value<T: Default + Copy>(values: &[(T, &str)], value: Option<&str>) -> T {
    values
        .iter()
        .find(|v| Some(v.1) == value)
        .map(|v| v.0)
        .unwrap_or_default()
}

fn parse_xf(part: &str, node: &Node, bases: &[CellXf]) -> Result<CellXf, XlsxError> {
    let base = node.id(part, "xfId")?.and_then(|id| bases.get(id as usize));
    let mut xf = base.cloned().unwrap_or_default();
    let applies = |key| base.is_none() || node.flag(key, true);
    for (id, key, apply) in [
        (&mut xf.font_id, "fontId", "applyFont"),
        (&mut xf.fill_id, "fillId", "applyFill"),
        (&mut xf.border_id, "borderId", "applyBorder"),
        (&mut xf.num_fmt_id, "numFmtId", "applyNumberFormat"),
    ] {
        if applies(apply) {
            *id = node.id(part, key)?.unwrap_or(*id);
        }
    }
    if let Some(a) = node
        .child("alignment")
        .filter(|_| applies("applyAlignment"))
    {
        xf.alignment = AlignmentStyle {
            horizontal: enum_value(HORIZONTAL, a.get("horizontal")),
            vertical: enum_value(VERTICAL, a.get("vertical")),
            wrap_text: a.flag("wrapText", false),
            indent: a.id(part, "indent")?.unwrap_or_default(),
            text_rotation: a.id(part, "textRotation")?.unwrap_or_default(),
        };
    }
    if let Some(p) = node
        .child("protection")
        .filter(|_| applies("applyProtection"))
    {
        xf.protection = ProtectionStyle {
            locked: p.flag("locked", true),
            hidden: p.flag("hidden", false),
        };
    }
    Ok(xf)
}

impl StylesTable {
    fn xf(&self, s: Option<u32>) -> Option<&CellXf> {
        self.cell_xfs.get(s.unwrap_or(0) as usize)
    }

    pub(crate) fn hidden(&self, s: Option<u32>) -> bool {
        self.xf(s).is_some_and(|xf| xf.protection.hidden)
    }

    pub(crate) fn locked(&self, s: Option<u32>) -> bool {
        self.xf(s).is_none_or(|xf| xf.protection.locked)
    }

    pub(crate) fn num_fmt(&self, s: Option<u32>) -> Option<String> {
        let id = self.xf(s)?.num_fmt_id;
        let custom = self.custom_num_fmts.get(&id).cloned();
        custom.or_else(|| builtin_num_fmt(id).map(str::to_string))
    }
}

pub(crate) fn parse_styles(part: &str, source: &str) -> Result<StylesTable, XlsxError> {
    let mut t = StylesTable {
        doc: Node::parse(part, source)?,
        ..Default::default()
    };
    let root = t
        .doc
        .child("styleSheet")
        .ok_or_else(|| xml_err(part, "missing styleSheet"))?;
    for n in root.items("numFmts", "numFmt") {
        if let (Some(id), Some(code)) = (n.id(part, "numFmtId")?, n.text(part, "formatCode")?) {
            t.custom_num_fmts.insert(id, code);
        }
    }
    for f in root.items("fonts", "font") {
        let val = |key| {
            f.child(key)
                .map(|n| n.text(part, "val"))
                .transpose()
                .map(Option::flatten)
        };
        let on = |key| f.child(key).is_some_and(|n| n.flag("val", true));
        let font = FontStyle {
            name: val("name")?.unwrap_or_default(),
            size_pt: val("sz")?.and_then(|s| s.parse().ok()).unwrap_or_default(),
            bold: on("b"),
            italic: on("i"),
            strike: on("strike"),
            underline: f
                .child("u")
                .is_some_and(|n| !matches!(n.get("val"), Some("none" | "0" | "false"))),
            color: f.color(part, "color")?,
        };
        t.fonts.push((font, val("scheme")?));
    }
    for f in root.items("fills", "fill") {
        t.fills.push(if let Some(p) = f.child("patternFill") {
            FillStyle {
                pattern: p.text(part, "patternType")?,
                fg_color: p.color(part, "fgColor")?,
                bg_color: p.color(part, "bgColor")?,
            }
        } else {
            FillStyle::default()
        });
    }
    for b in root.items("borders", "border") {
        let edge = |key| -> Result<BorderEdge, XlsxError> {
            let Some(e) = b.child(key) else {
                return Ok(BorderEdge::default());
            };
            Ok(BorderEdge {
                style: enum_value(LINE, e.get("style")),
                color: e.color(part, "color")?,
            })
        };
        t.borders.push((
            BorderStyle {
                left: edge("left")?,
                right: edge("right")?,
                top: edge("top")?,
                bottom: edge("bottom")?,
            },
            edge("diagonal")?,
        ));
    }
    for n in root.items("dxfs", "dxf") {
        t.dxfs.push(read_dxf(part, n, &t)?);
    }
    for n in root.items("cellStyleXfs", "xf") {
        t.style_xfs.push(parse_xf(part, n, &[])?);
    }
    for n in root.items("cellXfs", "xf") {
        t.cell_xfs.push(parse_xf(part, n, &t.style_xfs)?);
    }
    if let Some(n) = root
        .items("cellStyles", "cellStyle")
        .find(|n| n.get("builtinId") == Some("0"))
    {
        t.normal = n.id(part, "xfId")?;
    }
    Ok(t)
}

/// ECMA-376 Part 1 §18.8.30 built-in formats. Locale-specific ids: 27–36 are East Asian
/// dates/times; currency and accounting follow the US built-in codes.
fn builtin_num_fmt(id: u32) -> Option<&'static str> {
    Some(match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => "$#,##0_);($#,##0)",
        6 => "$#,##0_);[Red]($#,##0)",
        7 => "$#,##0.00_);($#,##0.00)",
        8 => "$#,##0.00_);[Red]($#,##0.00)",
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
        41 => r#"_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)"#,
        42 => r#"_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)"#,
        43 => r#"_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)"#,
        44 => r#"_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)"#,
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
        if !coord.is_valid() {
            return Err(XlsxError::InvalidAddress(coord.to_a1()));
        }
        let (info, _) = crate::reader::sheet_cells(self, sheet)?;
        Ok(self.style_at(self.parsed[&info.part_path].cell_style_index(coord)))
    }

    /// The resolved format of a cell style index, as stored or inherited.
    pub fn style_at(&self, style_index: Option<u32>) -> ResolvedStyle {
        self.styles.resolve(style_index)
    }
}

impl StylesTable {
    pub(crate) fn resolve(&self, s: Option<u32>) -> ResolvedStyle {
        let t = self;
        let xf = t.xf(s).cloned().unwrap_or_default();
        ResolvedStyle {
            num_fmt: t.num_fmt(s),
            font: t
                .fonts
                .get(xf.font_id as usize)
                .map(|f| f.0.clone())
                .unwrap_or_default(),
            fill: t
                .fills
                .get(xf.fill_id as usize)
                .cloned()
                .unwrap_or_default(),
            border: t
                .borders
                .get(xf.border_id as usize)
                .map(|b| b.0.clone())
                .unwrap_or_default(),
            alignment: xf.alignment,
            protection: xf.protection,
        }
    }
}

impl XlsxWorkbook {
    pub fn normal_font_spec(&self) -> NormalFontSpec {
        let t = &self.styles;
        let font = t
            .normal
            .and_then(|i| t.style_xfs.get(i as usize))
            .and_then(|xf| t.fonts.get(xf.font_id as usize))
            .map(|f| &f.0);
        NormalFontSpec {
            family: font
                .map(|f| f.name.clone())
                .filter(|s| !s.is_empty())
                .unwrap_or_else(|| "Calibri".into()),
            size_pt: font.map(|f| f.size_pt).filter(|s| *s > 0.).unwrap_or(11.),
        }
    }
}

const GROUPS: &[&str] = &[
    "numFmts",
    "fonts",
    "fills",
    "borders",
    "cellStyleXfs",
    "cellXfs",
    "cellStyles",
    "dxfs",
    "tableStyles",
    "colors",
    "extLst",
];
const EDGES: &[&str] = &[
    "left",
    "right",
    "top",
    "bottom",
    "diagonal",
    "vertical",
    "horizontal",
    "extLst",
];
const XF_CHILDREN: &[&str] = &["alignment", "protection", "extLst"];

impl Node {
    fn new(parent: &Self, name: &str) -> Self {
        Self {
            name: name.into(),
            tag: format!("<{}{name}/>", prefix(&parent.tag)),
            ..Self::default()
        }
    }

    fn write(&self, out: &mut String) {
        let expand = !self.children.is_empty() && self.tag.ends_with("/>");
        if expand {
            out.push_str(self.tag.trim_end_matches("/>"));
            out.push('>');
        } else {
            out.push_str(&self.tag);
        }
        for c in &self.children {
            c.write(out);
        }
        if expand {
            out.push_str(&format!("</{}{}>", prefix(&self.tag), self.name));
        }
        out.push_str(&self.tail);
    }

    fn component(&self, group: &str, item: &'static str, id: u32) -> Result<Self, XlsxError> {
        self.items(group, item)
            .nth(id as usize)
            .cloned()
            .ok_or_else(|| xml_err(STYLES, format!("missing {group}/{item} {id}")))
    }

    fn set(&mut self, key: &str, value: impl ToString) {
        self.tag = attribute(&self.tag, key, Some(&xml_escape_attr(&value.to_string())));
    }

    fn remove(&mut self, name: &str) {
        self.children.retain(|n| n.name != name);
    }

    fn insert(&mut self, node: Self, order: &[&str]) -> &mut Self {
        let mut at = self.children.len();
        if let Some(rank) = order.iter().position(|&n| n == node.name) {
            if let Some(i) = self
                .children
                .iter()
                .position(|c| order[rank + 1..].contains(&c.name.as_str()))
            {
                at = i;
            }
        }
        self.children.insert(at, node);
        &mut self.children[at]
    }

    fn ensure(&mut self, name: &str, order: &[&str]) -> &mut Self {
        if let Some(i) = self.children.iter().position(|n| n.name == name) {
            return &mut self.children[i];
        }
        self.insert(Self::new(self, name), order)
    }

    // Normalize known attribute order while leaving unmodeled XML in the key verbatim.
    fn key(&self) -> String {
        let keys: &[&str] = match self.name.as_str() {
            "xf" => &[
                "numFmtId",
                "fontId",
                "fillId",
                "borderId",
                "xfId",
                "applyFont",
                "applyFill",
                "applyBorder",
                "applyNumberFormat",
                "applyAlignment",
                "applyProtection",
            ],
            "alignment" => &[
                "horizontal",
                "vertical",
                "wrapText",
                "indent",
                "textRotation",
            ],
            "protection" => &["locked", "hidden"],
            "color" | "fgColor" | "bgColor" => &["auto", "indexed", "rgb", "theme", "tint"],
            "name" | "sz" | "scheme" | "b" | "i" | "strike" | "u" => &["val"],
            "patternFill" => &["patternType"],
            "left" | "right" | "top" | "bottom" | "diagonal" => &["style"],
            "font" | "fill" | "border" => &[],
            _ => {
                let mut raw = String::new();
                self.write(&mut raw);
                return raw;
            }
        };
        let mut tag = self.tag.clone();
        let mut attrs = String::new();
        for k in keys {
            if let Some(v) = self.get(k) {
                attrs.push_str(&format!(" {k}=\"{v}\""));
                tag = attribute(&tag, k, None);
            } else if *k == "val" && matches!(self.name.as_str(), "b" | "i" | "strike") {
                attrs.push_str(" val=\"1\"");
            }
        }
        let mut children: Vec<_> = self
            .children
            .iter()
            .filter(|n| !n.tag.trim().is_empty())
            .map(Self::key)
            .collect();
        if self.name == "font"
            && self.children.iter().all(|c| {
                c.tag.trim().is_empty()
                    || matches!(
                        c.name.as_str(),
                        "name" | "sz" | "b" | "i" | "strike" | "color" | "u" | "scheme"
                    )
            })
        {
            children.sort();
        }
        format!(
            "{}{}>{}</{}>",
            tag.trim_end_matches('>').trim_end_matches('/').trim_end(),
            attrs,
            children.concat(),
            self.name
        )
    }

    fn patch_color(&mut self, name: &str, color: Option<&StyleColor>) {
        let Some(value) = color else {
            self.remove(name);
            return;
        };
        let n = self.ensure(name, &["fgColor", "bgColor", "extLst"]);
        for key in ["rgb", "theme", "tint", "indexed", "auto"] {
            n.tag = attribute(&n.tag, key, None);
        }
        match value {
            StyleColor::Rgb(s) => n.set("rgb", s),
            StyleColor::Theme { theme, tint } => {
                n.set("theme", theme);
                if let Some(t) = tint {
                    n.set("tint", t);
                }
            }
            StyleColor::Auto => n.set("auto", 1),
            StyleColor::Indexed(i) => n.set("indexed", i),
        }
    }

    fn patch_font(&mut self, p: &StylePatch, rich: bool) {
        let order = &[
            "rFont",
            "name",
            "charset",
            "family",
            "b",
            "i",
            "strike",
            "outline",
            "shadow",
            "condense",
            "extend",
            "color",
            "sz",
            "u",
            "vertAlign",
            "scheme",
            "extLst",
        ];
        let mut val = |name: &str, field: PatchField<String>| match field {
            Keep => (),
            Clear => self.remove(name),
            Set(v) => self.ensure(name, order).set("val", v),
        };
        val(if rich { "rFont" } else { "name" }, p.font_name.clone());
        val("sz", map_field(&p.font_size_pt, |v| v.to_string()));
        for (key, field) in [("b", &p.bold), ("i", &p.italic), ("strike", &p.strike)] {
            val(key, map_field(field, |v| u8::from(*v).to_string()));
        }
        val(
            "u",
            map_field(&p.underline, |v| if *v { "single" } else { "none" }.into()),
        );
        match &p.font_color {
            Keep => (),
            Clear => self.remove("color"),
            Set(c) => {
                self.ensure("color", order);
                self.patch_color("color", Some(c));
            }
        }
    }

    fn patch_attr(&mut self, key: &str, field: PatchField<String>) {
        match field {
            Keep => (),
            Clear => self.tag = attribute(&self.tag, key, None),
            Set(v) => self.set(key, v),
        }
    }
}

fn map_field<T>(field: &PatchField<T>, f: impl FnOnce(&T) -> String) -> PatchField<String> {
    match field {
        Keep => Keep,
        Clear => Clear,
        Set(v) => Set(f(v)),
    }
}

fn spelling<T: PartialEq>(values: &[(T, &'static str)], value: &T) -> &'static str {
    values.iter().find(|v| &v.0 == value).unwrap().1
}

fn font_changed(p: &StylePatch) -> bool {
    !matches!(
        (
            &p.font_name,
            &p.font_size_pt,
            &p.bold,
            &p.italic,
            &p.underline,
            &p.strike,
            &p.font_color
        ),
        (Keep, Keep, Keep, Keep, Keep, Keep, Keep)
    )
}

fn patch_xf_properties(xf: &mut Node, base: Option<&Node>, p: &StylePatch) {
    let boolean = |v: &bool| u8::from(*v).to_string();
    let alignment = [
        (
            "horizontal",
            map_field(&p.horizontal, |v| spelling(HORIZONTAL, v).into()),
        ),
        (
            "vertical",
            map_field(&p.vertical, |v| spelling(VERTICAL, v).into()),
        ),
        ("wrapText", map_field(&p.wrap_text, boolean)),
        ("indent", map_field(&p.indent, u32::to_string)),
        ("textRotation", map_field(&p.text_rotation, u32::to_string)),
    ];
    let protection = [
        ("locked", map_field(&p.locked, boolean)),
        ("hidden", map_field(&p.hidden, boolean)),
    ];
    for (name, apply, fields) in [
        ("alignment", "applyAlignment", alignment.as_slice()),
        ("protection", "applyProtection", protection.as_slice()),
    ] {
        if fields.iter().all(|(_, f)| matches!(f, Keep)) {
            continue;
        }
        let inherited = base.and_then(|b| b.child(name));
        if xf.child(name).is_none() {
            if let Some(parent) = inherited {
                xf.insert(parent.clone(), XF_CHILDREN);
            }
        } else if base.is_some() && !xf.flag(apply, true) {
            // Activate inherited values without discarding vendor markup on the local tag.
            let local = xf.ensure(name, XF_CHILDREN);
            for (key, _) in fields {
                local.tag = attribute(&local.tag, key, inherited.and_then(|n| n.get(key)));
            }
        }
        let child = xf.ensure(name, XF_CHILDREN);
        for (key, f) in fields {
            child.patch_attr(key, f.clone());
        }
        xf.set(apply, 1);
    }
}

type Indexes = HashMap<&'static str, HashMap<String, u32>>;

fn intern(
    root: &mut Node,
    indexes: &mut Indexes,
    group: &'static str,
    item: &'static str,
    node: Node,
) -> u32 {
    let collection = root.ensure(group, GROUPS);
    let index = indexes.entry(group).or_insert_with(|| {
        let mut ids = HashMap::new();
        for (i, n) in collection.named(item).enumerate() {
            ids.entry(n.key()).or_insert(i as u32);
        }
        ids
    });
    *index.entry(node.key()).or_insert_with(|| {
        let i = collection.named(item).count() as u32;
        collection.insert(node, &[item, "extLst"]);
        collection.set("count", i + 1);
        i
    })
}

fn format_id(root: &mut Node, t: &StylesTable, code: &str) -> u32 {
    if let Some(id) = (0..164).find(|&id| builtin_num_fmt(id) == Some(code)) {
        return id;
    }
    if let Some((&id, _)) = t.custom_num_fmts.iter().find(|(_, v)| *v == code) {
        return id;
    }
    let id = (164..)
        .find(|i| {
            !t.custom_num_fmts.contains_key(i)
                && !t
                    .cell_xfs
                    .iter()
                    .chain(&t.style_xfs)
                    .any(|xf| xf.num_fmt_id == *i)
        })
        .unwrap();
    let formats = root.ensure("numFmts", GROUPS);
    let mut fmt = Node::new(formats, "numFmt");
    fmt.set("numFmtId", id);
    fmt.set("formatCode", code);
    formats.insert(fmt, &["numFmt", "extLst"]);
    formats.set("count", formats.named("numFmt").count());
    id
}

fn supply_defaults(root: &mut Node) -> Result<(), XlsxError> {
    let template = Node::parse(STYLES, &defaults(prefix(&root.tag)))?;
    for group in &template.child("styleSheet").unwrap().children {
        if group.name.is_empty() {
            continue;
        }
        let collection = root.ensure(&group.name, GROUPS);
        let item = &group.children[0].name;
        let existing = collection
            .children
            .iter()
            .filter(|n| n.name == *item)
            .count();
        if existing < group.children.len() {
            for n in &group.children[existing..] {
                collection.insert(n.clone(), &[item, "extLst"]);
            }
            collection.set("count", group.children.len());
        }
    }
    Ok(())
}

fn patch_edges(border: &mut Node, edges: [&PatchField<BorderEdge>; 4]) {
    for (key, field) in EDGES.iter().zip(edges) {
        if matches!(field, Keep) {
            continue;
        }
        let node = border.ensure(key, EDGES);
        if let Set(edge) = field {
            node.set("style", spelling(LINE, &edge.style));
            node.patch_color("color", edge.color.as_ref());
        } else {
            node.tag = attribute(&node.tag, "style", None);
            node.remove("color");
        }
    }
}

#[cfg(test)]
type PatchedStyles = (String, BTreeMap<CellCoord, u32>, StylesTable);

/// Derives patched cell formats from base `xf`s, sharing one result per base and edge mask.
pub(crate) struct StylePatcher<'a> {
    table: &'a StylesTable,
    fallback: Option<StylesTable>,
    doc: Node,
    indexes: Indexes,
    fmt: Option<u32>,
    patch: &'a StylePatch,
    cache: HashMap<(u32, [u8; 4]), u32>,
}

impl<'a> StylePatcher<'a> {
    /// The table must correspond to the supplied styles part.
    pub(crate) fn new(
        styles_xml: Option<&str>,
        table: &'a StylesTable,
        patch: &'a StylePatch,
    ) -> Result<Self, XlsxError> {
        let fallback = match styles_xml {
            Some(_) if table.doc.child("styleSheet").is_some() => None,
            source => Some(parse_styles(
                STYLES,
                &source.map(str::to_owned).unwrap_or_else(blank_styles),
            )?),
        };
        let t = fallback.as_ref().unwrap_or(table);
        let mut doc = t.doc.clone();
        let root = doc
            .children
            .iter_mut()
            .find(|n| n.name == "styleSheet")
            .unwrap();
        supply_defaults(root)?;
        let fmt = match &patch.num_fmt {
            Keep => None,
            Clear => Some(0),
            Set(code) => {
                xml::validate_xml10_str("formatCode", code)?;
                Some(format_id(root, t, code))
            }
        };
        if let Set(name) = &patch.font_name {
            xml::validate_xml10_str("font name", name)?;
        }
        Ok(Self {
            table,
            fallback,
            doc,
            indexes: Indexes::new(),
            fmt,
            patch,
            cache: HashMap::new(),
        })
    }

    /// Which edge each side takes (left, right, top, bottom): explicit sides win, then the
    /// outline on the perimeter and the inner edge elsewhere.
    pub(crate) fn mask(&self, perimeter: [bool; 4]) -> [u8; 4] {
        let p = self.patch;
        let sides = [
            &p.border_left,
            &p.border_right,
            &p.border_top,
            &p.border_bottom,
        ];
        std::array::from_fn(|i| {
            if !matches!(sides[i], Keep) {
                0
            } else if perimeter[i] && !matches!(p.border_outline, Keep) {
                1
            } else if !perimeter[i] && !matches!(p.border_inner, Keep) {
                2
            } else {
                0
            }
        })
    }

    pub(crate) fn xf(&mut self, source: u32, mask: [u8; 4]) -> Result<u32, XlsxError> {
        if let Some(&id) = self.cache.get(&(source, mask)) {
            return Ok(id);
        }
        let patch = self.patch;
        let t = self.fallback.as_ref().unwrap_or(self.table);
        let root = self
            .doc
            .children
            .iter_mut()
            .find(|n| n.name == "styleSheet")
            .unwrap();
        let indexes = &mut self.indexes;
        let mut xf = root.component("cellXfs", "xf", source)?;
        let current = t.xf(Some(source)).cloned().unwrap_or_default();
        if let Some(id) = self.fmt {
            xf.set("numFmtId", id);
            xf.set("applyNumberFormat", 1);
        }
        if font_changed(patch) {
            let mut font = root.component("fonts", "font", current.font_id)?;
            font.patch_font(patch, false);
            xf.set("fontId", intern(root, indexes, "fonts", "font", font));
            xf.set("applyFont", 1);
        }
        if !matches!(patch.fill_color, Keep) {
            let id = if let Set(c) = &patch.fill_color {
                let mut fill = root.component("fills", "fill", current.fill_id)?;
                fill.remove("gradientFill");
                let pattern = fill.ensure("patternFill", &["patternFill", "extLst"]);
                pattern.set("patternType", "solid");
                pattern.patch_color("fgColor", Some(c));
                intern(root, indexes, "fills", "fill", fill)
            } else {
                0
            };
            xf.set("fillId", id);
            xf.set("applyFill", 1);
        }
        let sides = [
            &patch.border_left,
            &patch.border_right,
            &patch.border_top,
            &patch.border_bottom,
        ];
        let edges = std::array::from_fn(|i| match mask[i] {
            1 => &patch.border_outline,
            2 => &patch.border_inner,
            _ => sides[i],
        });
        if edges.iter().any(|f| !matches!(f, Keep)) {
            let mut border = root.component("borders", "border", current.border_id)?;
            patch_edges(&mut border, edges);
            xf.set(
                "borderId",
                intern(root, indexes, "borders", "border", border),
            );
            xf.set("applyBorder", 1);
        }
        let base = xf
            .id(STYLES, "xfId")?
            .and_then(|id| root.items("cellStyleXfs", "xf").nth(id as usize));
        patch_xf_properties(&mut xf, base, patch);
        let id = intern(root, indexes, "cellXfs", "xf", xf);
        self.cache.insert((source, mask), id);
        Ok(id)
    }

    pub(crate) fn finish(self) -> String {
        let mut out = String::new();
        self.doc.write(&mut out);
        out
    }
}

/// Missing cells use xf 0.
#[cfg(test)]
pub(crate) fn apply_style_patch(
    styles_xml: Option<&str>,
    table: &StylesTable,
    cell_base_xfs: &BTreeMap<CellCoord, Option<u32>>,
    range: CellRange,
    patch: &StylePatch,
) -> Result<PatchedStyles, XlsxError> {
    let mut p = StylePatcher::new(styles_xml, table, patch)?;
    let mut result = BTreeMap::new();
    let CellRange { start, end } = range;
    for row in start.row..=end.row {
        for col in start.col..=end.col {
            let coord = CellCoord { row, col };
            let source = cell_base_xfs.get(&coord).copied().flatten().unwrap_or(0);
            let mask = p.mask([
                col == start.col,
                col == end.col,
                row == start.row,
                row == end.row,
            ]);
            result.insert(coord, p.xf(source, mask)?);
        }
    }
    let out = p.finish();
    let updated = parse_styles(STYLES, &out)?;
    Ok((out, result, updated))
}

// A fragment may inherit its namespace declaration from the worksheet.
fn wrap_fragment(fragment: &str) -> String {
    let p = fragment
        .trim_start()
        .strip_prefix('<')
        .and_then(|s| s.split([' ', '>', '/', '\n', '\r', '\t']).next())
        .and_then(|name| name.split_once(':'))
        .map(|(ns, _)| format!(r#" xmlns:{ns}="{MAIN}""#))
        .unwrap_or_default();
    let start = format!(r#"<root xmlns="{MAIN}"{p}>"#);
    format!("{start}{fragment}</root>")
}

pub(crate) fn patch_inline_rich_runs(is_xml: &str, patch: &StylePatch) -> String {
    if !font_changed(patch) {
        return is_xml.into();
    }
    let wrapped = wrap_fragment(is_xml);
    let Ok(mut doc) = Node::parse("inline string", &wrapped) else {
        return is_xml.into();
    };
    let wrapper = &mut doc.children[0];
    for inline in wrapper.children.iter_mut().filter(|n| n.name == "is") {
        for run in inline.children.iter_mut().filter(|n| n.name == "r") {
            run.ensure("rPr", &["rPr", "t"]).patch_font(patch, true);
        }
    }
    let mut out = String::new();
    for n in &wrapper.children {
        n.write(&mut out);
    }
    out
}

impl StylesTable {
    pub(crate) fn dxf_style(&self, id: u32) -> Option<DxfStyle> {
        self.dxfs.get(id as usize).cloned()
    }
}

fn read_dxf(part: &str, d: &Node, t: &StylesTable) -> Result<DxfStyle, XlsxError> {
    let mut style = DxfStyle::default();
    if let Some(f) = d.child("font") {
        let on = |key| f.child(key).map(|n| n.flag("val", true));
        style.font = Some(DxfFont {
            name: f
                .child("name")
                .map(|n| n.text(part, "val"))
                .transpose()?
                .flatten(),
            size_pt: f.child("sz").and_then(|n| n.get("val")?.parse().ok()),
            bold: on("b"),
            italic: on("i"),
            strike: on("strike"),
            underline: f
                .child("u")
                .map(|n| !matches!(n.get("val"), Some("none" | "0" | "false"))),
            color: f.color(part, "color")?,
        });
    }
    if let Some(p) = d.child("fill").and_then(|n| n.child("patternFill")) {
        style.fill = Some(FillStyle {
            pattern: p.text(part, "patternType")?,
            fg_color: p.color(part, "fgColor")?,
            bg_color: p.color(part, "bgColor")?,
        });
    }
    if let Some(b) = d.child("border") {
        let mut border = BorderStyle::default();
        for (name, edge) in EDGES.iter().zip([
            &mut border.left,
            &mut border.right,
            &mut border.top,
            &mut border.bottom,
        ]) {
            if let Some(e) = b.child(name) {
                edge.style = enum_value(LINE, e.get("style"));
                edge.color = e.color(part, "color")?;
            }
        }
        style.border = Some(border);
    }
    if let Some(n) = d.child("numFmt") {
        style.num_fmt = n.text(part, "formatCode")?.or_else(|| {
            let id = n.get("numFmtId")?.parse().ok()?;
            t.custom_num_fmts
                .get(&id)
                .cloned()
                .or_else(|| builtin_num_fmt(id).map(str::to_owned))
        });
    }
    Ok(style)
}

// Compare the unmodeled XML as well as the parsed values. In particular an
// imported extension, extra attribute, or double underline prevents reuse.
fn dxf_key(n: &Node) -> String {
    let mut tag = n.tag.clone();
    let known: &[&str] = match n.name.as_str() {
        "numFmt" => &["formatCode", "numFmtId"],
        "color" | "fgColor" | "bgColor" => &["theme", "tint", "rgb", "indexed", "auto"],
        "patternFill" => &["patternType"],
        "left" | "right" | "top" | "bottom" => &["style"],
        "name" | "sz" | "b" | "i" | "strike" => &["val"],
        "u" if n
            .get("val")
            .is_some_and(|v| matches!(v, "none" | "single" | "0" | "1" | "true" | "false")) =>
        {
            &["val"]
        }
        _ => &[],
    };
    for k in known {
        tag = attribute(&tag, k, None);
    }
    let mut children: Vec<_> = n
        .children
        .iter()
        .filter(|c| !c.tag.trim().is_empty())
        .map(dxf_key)
        .collect();
    children.sort();
    format!(
        "{}>{:?}",
        tag.trim_end_matches('>').trim_end_matches('/').trim_end(),
        children
    )
}

#[allow(dead_code)] // Called by the rule writer when staged by patch.rs.
pub(crate) fn ensure_dxf(
    w: &mut crate::struct_edit::WorkingParts,
    wb: &XlsxWorkbook,
    style: &DxfStyle,
) -> Result<u32, XlsxError> {
    use crate::struct_edit::{rel_uri, strict};
    use bitefoundry_opc::{
        add_relationship, ensure_content_type_override, rels_path_for, resolve_rel_target,
    };
    let book = &wb.workbook_part;
    let rels = w.rels(book)?;
    let rel = rels
        .iter()
        .find(|r| crate::reader::rel_kind(r) == Some("styles"));
    let part = if let Some(r) = rel {
        resolve_rel_target(book, &r.target)?
    } else {
        let path = rels_path_for(book);
        let ns = rel_uri(strict(&w.xml(book)?));
        w.put(
            &path,
            add_relationship(
                w.xml(&path)?.as_bytes(),
                &w.next_rel_id(book)?,
                &format!("{ns}/styles"),
                "/xl/styles.xml",
            )?,
        );
        STYLES.to_owned()
    };
    let ct = "[Content_Types].xml";
    if !w.has(&part) || rel.is_none() {
        if let Some(types) = ensure_content_type_override(
            w.xml(ct)?.as_bytes(),
            &part,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
        )? {
            w.put(ct, types);
        }
    }
    let source = if w.has(&part) {
        w.xml(&part)?
    } else if strict(&w.xml(book)?) {
        blank_styles().replace(MAIN, crate::reader::STRICT)
    } else {
        blank_styles()
    };
    let t = parse_styles(&part, &source)?;
    let mut doc = t.doc.clone();
    let root = doc.ensure("styleSheet", &[]);
    let mut d = Node::new(root.ensure("dxfs", GROUPS), "dxf");
    if let Some(font) = &style.font {
        let f = d.ensure("font", &[]);
        if let Some(s) = &font.name {
            f.ensure("name", &[]).set("val", s);
        }
        for (k, v) in [
            ("b", font.bold),
            ("i", font.italic),
            ("strike", font.strike),
        ] {
            if let Some(v) = v {
                f.ensure(k, &[]).set("val", u8::from(v));
            }
        }
        f.patch_color("color", font.color.as_ref());
        if let Some(size) = font.size_pt {
            f.ensure("sz", &[]).set("val", size);
        }
        if let Some(v) = font.underline {
            f.ensure("u", &[])
                .set("val", if v { "single" } else { "none" });
        }
    }
    if let Some(code) = &style.num_fmt {
        let n = d.ensure("numFmt", &[]);
        n.set("numFmtId", format_id(root, &t, code));
        n.set("formatCode", code);
    }
    if let Some(fill) = &style.fill {
        let p = d.ensure("fill", &[]).ensure("patternFill", &[]);
        if let Some(pattern) = &fill.pattern {
            p.set("patternType", pattern);
        }
        p.patch_color("fgColor", fill.fg_color.as_ref());
        p.patch_color("bgColor", fill.bg_color.as_ref());
    }
    if let Some(b) = &style.border {
        let border = d.ensure("border", &[]);
        for (key, edge) in EDGES.iter().zip([&b.left, &b.right, &b.top, &b.bottom]) {
            if *edge != BorderEdge::default() {
                let e = border.ensure(key, EDGES);
                e.set("style", spelling(LINE, &edge.style));
                e.patch_color("color", edge.color.as_ref());
            }
        }
    }
    let group = root.ensure("dxfs", GROUPS);
    let key = dxf_key(&d);
    let existing = group
        .named("dxf")
        .zip(&t.dxfs)
        .position(|(n, s)| s == style && dxf_key(n) == key);
    let id = existing.unwrap_or_else(|| {
        group.insert(d, &["dxf", "extLst"]);
        t.dxfs.len()
    });
    group.set("count", group.named("dxf").count());
    let mut out = String::new();
    doc.write(&mut out);
    xml::validate_xml10_str("dxf", &out)?;
    if out != source {
        w.put(&part, out);
    }
    Ok(id as u32)
}

fn subtract(rect: CellRange, cut: CellRange, out: &mut Vec<String>) -> bool {
    let (a, b) = (rect.start, rect.end);
    let top = a.row.max(cut.start.row);
    let bottom = b.row.min(cut.end.row);
    let left = a.col.max(cut.start.col);
    let right = b.col.min(cut.end.col);
    if top > bottom || left > right {
        return false;
    }
    for (r, c, y, x) in [
        (a.row, a.col, top - 1, b.col),
        (top, a.col, bottom, left - 1),
        (top, right + 1, bottom, b.col),
        (bottom + 1, a.col, b.row, b.col),
    ] {
        if r <= y && c <= x {
            let start = CellCoord { row: r, col: c };
            let end = CellCoord { row: y, col: x };
            out.push(if start == end {
                start.to_a1()
            } else {
                format!("{start}:{end}")
            });
        }
    }
    true
}

/// The sheet without `range` in its conditional formats and, with `all`, its validations, plus
/// the 1-based position of each `dataValidation` removed because no range was left.
pub(crate) fn subtract_range_from_conditional_formatting(
    sheet_xml: &str,
    range: CellRange,
    all: bool,
) -> Result<(String, Vec<usize>), XlsxError> {
    let mut changes = Vec::new();
    let mut open_end = 0;
    let mut validations = None;
    let mut formulas = Vec::new();
    let mut formula_start = 0;
    let mut count = 0;
    let mut removed = Vec::new();
    walk("worksheet", sheet_xml, |path, event| {
        let validation = all && path == "/worksheet/dataValidations/dataValidation";
        if path == "/worksheet/conditionalFormatting/cfRule/formula" {
            if event.tag.is_some() {
                formula_start = event.span.end;
            } else if !event.content.is_empty() {
                formulas.push(formula_start..formula_start + event.content.len());
            }
            return Ok(());
        }
        if all && path == "/worksheet/dataValidations" && event.tag.is_some() {
            validations = Some(event.span.clone());
        }
        if !validation && path != "/worksheet/conditionalFormatting" {
            return Ok(());
        }
        if event.tag.is_some() {
            count += usize::from(validation);
            formulas.clear();
            open_end = event.span.end;
            return Ok(());
        }
        let span = event.span.start..open_end;
        let tag = &sheet_xml[span.clone()];
        let Some(sqref) = xml::attr(tag, "sqref") else {
            return Ok(());
        };
        let mut cells = Vec::new();
        let mut changed = false;
        let refs = quick_xml::escape::unescape(sqref).map_err(|e| xml_err("worksheet", e))?;
        for token in refs.split_whitespace() {
            if CellRange::parse(token).is_some_and(|rect| subtract(rect, range, &mut cells)) {
                changed = true;
            } else {
                cells.push(token.into());
            }
        }
        if changed {
            if cells.is_empty() {
                if validation {
                    removed.push(count);
                }
                changes.push((event.span, String::new()));
            } else {
                if !formulas.is_empty() {
                    let old: Vec<_> = refs
                        .split_whitespace()
                        .filter_map(CellRange::parse)
                        .collect();
                    let new: Vec<_> = cells.iter().filter_map(|s| CellRange::parse(s)).collect();
                    let (from, to) = (crate::rules::origin(&old), crate::rules::origin(&new));
                    if from != to {
                        for r in formulas.drain(..) {
                            let s = quick_xml::escape::unescape(&sheet_xml[r.clone()])
                                .map_err(|e| xml_err("worksheet", e))?;
                            changes.push((
                                r,
                                xml::xml_escape_text(&crate::coords::shift_formula(&s, from, to))
                                    .into_owned(),
                            ));
                        }
                    }
                }
                changes.push((
                    span,
                    attribute(tag, "sqref", Some(&xml_escape_attr(&cells.join(" ")))),
                ));
            }
        }
        Ok(())
    })?;
    if let Some(span) = validations.filter(|_| !removed.is_empty()) {
        let left = (count - removed.len()).to_string();
        let tag = attribute(&sheet_xml[span.clone()], "count", Some(&left));
        changes.push((span, tag));
    }
    Ok((xml::splice(sheet_xml, changes), removed))
}

/// SpreadsheetML widths include five pixels of padding and use 1/256 character units.
pub fn mdw_width_from_chars(chars: f64, mdw: f64) -> f64 {
    mdw_width_from_px(chars * mdw + 5., mdw)
}

pub fn px_from_mdw_width(width: f64, mdw: f64) -> u32 {
    ((256. * width + (128. / mdw).trunc()) / 256. * mdw).trunc() as u32
}

pub fn mdw_width_from_px(px: f64, mdw: f64) -> f64 {
    (px / mdw * 256.).trunc() / 256.
}

pub fn px_from_row_pt(pt: f64) -> u32 {
    (pt * 96. / 72.).round() as u32
}

pub fn row_pt_from_px(px: f64) -> f64 {
    px * 72. / 96.
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::collections::BTreeSet;

    fn range(s: &str) -> CellRange {
        CellRange::parse(s).unwrap()
    }

    fn apply(source: Option<&str>, area: &str, p: &StylePatch) -> PatchedStyles {
        let t = source
            .map(|s| parse_styles(STYLES, s).unwrap())
            .unwrap_or_default();
        apply_style_patch(source, &t, &BTreeMap::new(), range(area), p).unwrap()
    }

    #[test]
    fn normal_and_resolved_style_follow_xf_references() {
        let source = format!(
            r#"<styleSheet xmlns="{MAIN}">
            <numFmts><numFmt numFmtId="170" formatCode="0 &quot;ms&quot;"/></numFmts>
            <fonts><font/><font><name val="Wrong"/></font><font><name val="A &amp; B"/><sz val="12.5"/><b/><i val="0"/><u val="double"/><strike/><color theme="2" tint="-0.3"/><scheme val="minor"/></font></fonts>
            <fills><fill><patternFill patternType="gray0625"><fgColor indexed="10"/><bgColor auto="1"/></patternFill></fill></fills>
            <borders><border><left style="thin"><color rgb="FFAABBCC"/></left><diagonal style="double"/></border></borders>
            <cellStyleXfs><xf/><xf fontId="2" numFmtId="170"><protection locked="0" hidden="1"/></xf></cellStyleXfs>
            <cellXfs><xf xfId="1" fontId="1" applyFont="0" applyProtection="0"><alignment horizontal="centerContinuous" vertical="top" wrapText="1" indent="2" textRotation="45"/><protection locked="1" vendor="preserved"/></xf></cellXfs>
            <cellStyles><cellStyle name="Normal" builtinId="1" xfId="0"/><cellStyle name="표준" builtinId="0" xfId="1"/></cellStyles>
        </styleSheet>"#
        );
        let mut wb = XlsxWorkbook::create_blank().unwrap();
        wb.styles = StylesTable::default().into();
        assert_eq!(
            wb.normal_font_spec(),
            NormalFontSpec {
                family: "Calibri".into(),
                size_pt: 11.
            }
        );
        wb.styles = parse_styles(STYLES, &source).unwrap().into();
        assert_eq!(
            wb.normal_font_spec(),
            NormalFontSpec {
                family: "A & B".into(),
                size_pt: 12.5
            }
        );
        let r = wb.cell_style("Sheet1", range("A1").start).unwrap();
        assert_eq!(r.num_fmt.as_deref(), Some("0 \"ms\""));
        assert_eq!(r.font.name, "A & B");
        assert!(r.font.bold && r.font.underline && r.font.strike && !r.font.italic);
        assert_eq!(
            r.font.color,
            Some(StyleColor::Theme {
                theme: 2,
                tint: Some(-0.3)
            })
        );
        assert_eq!(wb.styles.fonts[2].1.as_deref(), Some("minor"));
        assert_eq!(r.fill.fg_color, Some(StyleColor::Indexed(10)));
        assert_eq!(r.fill.bg_color, Some(StyleColor::Auto));
        assert_eq!(
            r.border.left.color,
            Some(StyleColor::Rgb("FFAABBCC".into()))
        );
        assert_eq!(wb.styles.borders[0].1.style, BorderLineStyle::Double);
        assert_eq!(
            r.alignment,
            AlignmentStyle {
                horizontal: HorizontalAlign::CenterContinuous,
                vertical: VerticalAlign::Top,
                wrap_text: true,
                indent: 2,
                text_rotation: 45
            }
        );
        assert!(!r.protection.locked && r.protection.hidden);
        let (out, ids, t) = apply(
            Some(&source),
            "A1",
            &StylePatch {
                hidden: Set(false),
                italic: Set(true),
                ..Default::default()
            },
        );
        let xf = t.xf(Some(ids[&range("A1").start])).unwrap();
        assert!(!xf.protection.locked && !xf.protection.hidden);
        assert_eq!(out.matches("vendor=").count(), 2);
        assert_eq!(t.fonts[xf.font_id as usize].0.name, "A & B");
        assert!(out.contains(r#"<i val="1"/>"#));
    }

    #[test]
    fn bootstrap_thousand_cells_repeat_and_clear() {
        let p = StylePatch {
            font_name: Set("A&B".into()),
            font_size_pt: Set(13.5),
            bold: Set(false),
            italic: Set(true),
            underline: Set(false),
            font_color: Set(StyleColor::Theme {
                theme: 1,
                tint: Some(0.25),
            }),
            fill_color: Set(StyleColor::Rgb("FF002244".into())),
            num_fmt: Set("0.000 \"sec\"".into()),
            locked: Set(false),
            hidden: Set(false),
            horizontal: Set(HorizontalAlign::Right),
            wrap_text: Set(false),
            ..Default::default()
        };
        let area = range("A1:J100");
        let (out, ids, t) = apply(None, "A1:J100", &p);
        assert_eq!(ids.len(), 1000);
        assert!(ids.values().all(|&id| id == 1));
        assert_eq!((t.cell_xfs.len(), t.fonts.len(), t.fills.len()), (2, 2, 3));
        assert_eq!(t.fills[0].pattern.as_deref(), Some("none"));
        assert_eq!(t.fills[1].pattern.as_deref(), Some("gray125"));
        assert_eq!(t.fills[2].pattern.as_deref(), Some("solid"));
        assert_eq!(
            t.fills[2].fg_color,
            Some(StyleColor::Rgb("FF002244".into()))
        );
        assert_eq!(t.cell_xfs[1].num_fmt_id, 164);
        assert_eq!(t.fonts[1].0.name, "A&B");
        assert!(out.contains(r#"<b val="0"/>"#));
        assert!(out.contains(r#"<u val="none"/>"#));
        assert!(out.contains(r#"wrapText="0""#));
        assert!(out.contains(r#"<cellXfs count="2">"#));
        assert!(out.contains(r#"<numFmts count="1">"#));
        let bases = ids.iter().map(|(&c, &id)| (c, Some(id))).collect();
        for patch in [p, StylePatch::default()] {
            let (again, updated, _) =
                apply_style_patch(Some(&out), &t, &bases, area, &patch).unwrap();
            assert_eq!(again, out);
            assert_eq!(ids, updated);
        }
        let clear = StylePatch {
            bold: Clear,
            fill_color: Clear,
            num_fmt: Clear,
            locked: Clear,
            wrap_text: Clear,
            ..Default::default()
        };
        let (cleared, new_ids, new) =
            apply_style_patch(Some(&out), &t, &bases, area, &clear).unwrap();
        let id = new_ids[&area.start];
        let xf = &new.cell_xfs[id as usize];
        assert_eq!((xf.fill_id, xf.num_fmt_id), (0, 0));
        assert!(xf.protection.locked);
        assert_eq!(xf.alignment.horizontal, HorizontalAlign::Right);
        let font = &new.fonts[xf.font_id as usize].0;
        assert!(font.italic && !font.bold);
        assert_eq!(cleared.matches("<b val=").count(), 1);
        assert_eq!(cleared.matches("wrapText=").count(), 1);
    }

    #[test]
    fn ordered_prefixed_collections_and_custom_id_holes() {
        let ext = r#"<x:dxfs count='0'/><mc:AlternateContent><mc:Choice Requires="z"/></mc:AlternateContent><x:extLst><x:ext uri="x"/></x:extLst>"#;
        let source = format!(
            r#"<?xml version="1.0"?><x:styleSheet xmlns:x="{MAIN}" xmlns:mc="urn:mc"><x:fonts custom="v"/>{ext}</x:styleSheet>"#
        );
        let patch = |code: &str| StylePatch {
            num_fmt: Set(code.into()),
            bold: Set(true),
            ..Default::default()
        };
        let (out, _, _) = apply(Some(&source), "A1", &patch("0.000"));
        let mut last = 0;
        for name in &GROUPS[..8] {
            let i = out.find(&format!("<x:{name}")).unwrap();
            assert!(i > last, "{out}");
            last = i;
        }
        assert!(out.contains(ext));
        assert!(out.contains(r#"<x:fonts custom="v" count="2">"#));
        assert!(out.contains(r#"<x:b val="1"/>"#));
        let source = out.replace(
            "</x:numFmts>",
            r#"<x:numFmt numFmtId="166" formatCode="0.00000"/></x:numFmts>"#,
        );
        for (code, id) in [("0.0000", 165), ("0.00000", 166), ("0.00E+00", 11)] {
            let (_, ids, t) = apply(Some(&source), "A1", &patch(code));
            assert_eq!(t.cell_xfs[ids[&range("A1").start] as usize].num_fmt_id, id);
        }
    }

    #[test]
    fn perimeter_and_inner_edges_do_not_overwrite_diagonal() {
        use BorderLineStyle::*;
        let source = blank_styles()
            .replace(
                "<diagonal/>",
                r#"<diagonal style="thick"><color auto="1"/></diagonal>"#,
            )
            .replace("<top/>", r#"<top style="hair"/>"#);
        let edge = |style| {
            Set(BorderEdge {
                style,
                color: Some(StyleColor::Indexed(5)),
            })
        };
        let p = StylePatch {
            border_outline: edge(Double),
            border_inner: edge(Thin),
            ..Default::default()
        };
        let (out, ids, t) = apply(Some(&source), "B2:F6", &p);
        assert_eq!(ids.values().collect::<BTreeSet<_>>().len(), 9);
        for (coord, id) in &ids {
            let (b, d) = &t.borders[t.cell_xfs[*id as usize].border_id as usize];
            for (edge, outer) in [
                (&b.left, coord.col == 2),
                (&b.right, coord.col == 6),
                (&b.top, coord.row == 2),
                (&b.bottom, coord.row == 6),
            ] {
                assert_eq!(edge.style, if outer { Double } else { Thin });
                assert_eq!(edge.color, Some(StyleColor::Indexed(5)));
            }
            assert_eq!(d.style, Thick);
            assert_eq!(d.color, Some(StyleColor::Auto));
        }
        assert_eq!(out.matches("<diagonal ").count(), 10);
        let (_, _, t) = apply(
            Some(&source),
            "A1",
            &StylePatch {
                border_left: edge(Dotted),
                ..Default::default()
            },
        );
        assert_eq!(t.borders[1].0.top.style, Hair);
        assert_eq!(t.borders[1].0.left.style, Dotted);
    }

    #[test]
    fn dedup_distinguishes_invisible_data_and_reuses_equal_components() {
        let source = format!(
            r#"<styleSheet xmlns="{MAIN}" xmlns:v="urn:v">
        <fonts count="4"><font v:id="1"><color theme="1" tint="0.1"/><v:keep/></font><font v:id="2"><color theme="1" tint="0.1"/><v:keep/></font><font v:id="1"><color theme="1" tint="0.2"/><v:keep/></font><font v:id="1"><color theme="1" tint="0.1"/><v:other/></font></fonts>
        <cellXfs><xf fontId="0"/><xf fontId="1"/><xf fontId="2"/><xf fontId="3"/><xf fontId="0" applyFill="0"/><xf fontId="0" xfId="0"/><xf fontId="0"><alignment wrapText="1"/></xf><xf fontId="0"><protection hidden="1"/></xf><xf fontId="0"><v:keep/></xf></cellXfs></styleSheet>"#
        );
        let bases = (0..9)
            .map(|i| (CellCoord { row: i + 1, col: 1 }, Some(i)))
            .collect();
        let t = parse_styles(STYLES, &source).unwrap();
        let p = StylePatch {
            italic: Set(true),
            ..Default::default()
        };
        let (out, ids, t) =
            apply_style_patch(Some(&source), &t, &bases, range("A1:A9"), &p).unwrap();
        assert_eq!(t.fonts.len(), 8);
        assert_eq!(ids.values().collect::<BTreeSet<_>>().len(), 9);
        assert_eq!(out.matches("<v:other/>").count(), 2);
        let (again, _, _) = apply_style_patch(Some(&out), &t, &bases, range("A1:A9"), &p).unwrap();
        assert_eq!(again, out);
    }

    #[test]
    fn rich_runs_preserve_text_and_other_properties() {
        let original = r#"<x:is><x:r><x:rPr data="a"><x:i/><x:b/><x:color theme="1"/><x:vertAlign val="superscript"/></x:rPr><x:t xml:space="preserve"> A &amp; B</x:t></x:r><x:r><x:t>two</x:t></x:r></x:is>"#;
        let p = StylePatch {
            font_name: Set("C&D".into()),
            bold: Clear,
            strike: Set(false),
            ..Default::default()
        };
        let out = patch_inline_rich_runs(original, &p);
        assert_eq!(out.matches(r#"<x:rFont val="C&amp;D"/>"#).count(), 2);
        assert_eq!(out.matches(r#"<x:strike val="0"/>"#).count(), 2);
        assert!(!out.contains("<x:b/>"));
        assert!(out.contains("<x:i/>"));
        assert!(out.contains(r#"<x:color theme="1"/><x:vertAlign val="superscript"/>"#));
        assert!(out.contains(r#"<x:t xml:space="preserve"> A &amp; B</x:t>"#));
        assert_eq!(patch_inline_rich_runs(&out, &p), out);
        let shared = "<si><r><t>text</t></r></si>";
        assert_eq!(patch_inline_rich_runs(shared, &p), shared);
    }

    #[test]
    fn conditional_format_subtraction_splits_only_intersections() {
        let source = format!(
            r#"<worksheet xmlns="{MAIN}"><conditionalFormatting sqref="A1:E5 F7 $G$8"><cfRule priority="1"/></conditionalFormatting><conditionalFormatting sqref="B2 C3:D4"><cfRule priority="2"/></conditionalFormatting><conditionalFormatting sqref='Z1'/><extLst><conditionalFormatting sqref="C3"/></extLst></worksheet>"#
        );
        let (out, _) =
            subtract_range_from_conditional_formatting(&source, range("B2:D4"), false).unwrap();
        assert!(out.contains(r#"sqref="A1:E1 A2:A4 E2:E4 A5:E5 F7 $G$8"><cfRule priority="1"/>"#));
        assert!(!out.contains("priority=\"2\""));
        assert!(out.contains("sqref='Z1'"));
        assert!(out.contains(r#"<extLst><conditionalFormatting sqref="C3"/></extLst>"#));
        assert_eq!(
            subtract_range_from_conditional_formatting(&out, range("B2:D4"), false).unwrap(),
            (out, vec![])
        );
    }

    #[test]
    fn built_in_accounting_has_split_for_zero_and_negative() {
        let fmt = builtin_num_fmt(44);
        for (n, right) in [(0., "-"), (-2500., "(2,500.00)")] {
            let cell = crate::format::format_cell_styled(&CellValue::Number(n), fmt, false);
            assert_eq!(cell.accounting_split, Some(("$".into(), right.into())));
        }
    }

    #[test]
    fn matching_font_uses_existing_id_but_keeps_unknown_order() {
        let source = format!(
            r#"<styleSheet xmlns="{MAIN}" xmlns:v="urn:vendor">
        <fonts><font><name val="A"/></font><font>
          <b/><name val='A'/>
        </font><font><v:one/><name val="A"/><v:two/></font><font><v:two/><name val="A"/><v:one/></font></fonts>
        <cellXfs><xf fontId="0"/><xf fontId="2"/><xf fontId="3"/></cellXfs></styleSheet>"#
        );
        let t = parse_styles(STYLES, &source).unwrap();
        let bases = (0..3)
            .map(|i| (CellCoord { row: i + 1, col: 1 }, Some(i)))
            .collect();
        let p = StylePatch {
            bold: Set(true),
            ..Default::default()
        };
        let (out, ids, t) =
            apply_style_patch(Some(&source), &t, &bases, range("A1:A3"), &p).unwrap();
        assert_eq!(t.cell_xfs[ids[&range("A1").start] as usize].font_id, 1);
        assert_eq!(t.fonts.len(), 6);
        assert_eq!(out.matches("<v:one/>").count(), 4);
        assert_eq!(out.matches("<v:two/>").count(), 4);
    }

    #[test]
    fn mdw_and_row_height_round_trip() {
        assert_eq!(mdw_width_from_chars(8., 7.), 8.7109375);
        assert_eq!(px_from_mdw_width(8.7109375, 7.), 61);
        assert_eq!(mdw_width_from_px(61., 7.), 8.7109375);
        assert_eq!(px_from_row_pt(15.), 20);
        assert_eq!(row_pt_from_px(20.), 15.);
    }
}
