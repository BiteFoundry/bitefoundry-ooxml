//! Spans always index the original UTF-8 string, including its BOM.
use crate::{PptxError, Result, XmlSpan};
pub use bitefoundry_opc::{strip_utf8_bom, validate_xml10_str, xml_escape_attr, xml_escape_text};
use quick_xml::{events::Event, Reader, XmlVersion};
use std::{collections::BTreeMap, ops::Range, sync::Arc};

pub const NS_PML: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
pub const NS_DML: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
pub const NS_REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAX_XML_DEPTH: usize = 256;
pub const NS_CHART_EX: &str = "http://schemas.microsoft.com/office/drawing/2014/chartex";
/// The `Requires="cx1"` / `"cx2"` namespaces PowerPoint wraps ChartEx frames in.
pub const NS_CX1: &str = "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex";
pub const NS_CX2: &str = "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex";
pub const NS_MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
pub const NS_P14: &str = "http://schemas.microsoft.com/office/powerpoint/2010/main";
pub const NS_P188: &str = "http://schemas.microsoft.com/office/powerpoint/2018/8/main";
pub const NS_SVG_BLIP: &str = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";
pub const NS_P15: &str = "http://schemas.microsoft.com/office/powerpoint/2012/main";
pub const NS_P159: &str = "http://schemas.microsoft.com/office/powerpoint/2015/09/main";
pub const NS_A14: &str = "http://schemas.microsoft.com/office/drawing/2010/main";
/// Office Math (OMML).
pub const NS_M: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";
pub const NS_DGM: &str = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
pub const NS_DSP: &str = "http://schemas.microsoft.com/office/drawing/2008/diagram";
pub const REL_SLIDE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
pub const REL_SLIDE_LAYOUT: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
pub const REL_SLIDE_MASTER: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";
pub const REL_NOTES_SLIDE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";
pub const REL_NOTES_MASTER: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster";
pub const REL_THEME: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
pub const REL_IMAGE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
pub const REL_CHART: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
pub const REL_COMMENTS_LEGACY: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
pub const REL_COMMENT_AUTHORS_LEGACY: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors";
pub const REL_TABLE_STYLES: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles";
pub const REL_HYPERLINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
pub const REL_OFFICE_DOCUMENT: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
pub const REL_COMMENTS_MODERN: &str =
    "http://schemas.microsoft.com/office/2018/10/relationships/comments";
pub const REL_AUTHORS_MODERN: &str =
    "http://schemas.microsoft.com/office/2018/10/relationships/authors";
pub const REL_VBA_PROJECT: &str =
    "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
pub const REL_CORE: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
pub const REL_THEME_OVERRIDE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride";
pub const REL_MEDIA: &str = "http://schemas.microsoft.com/office/2007/relationships/media";
pub const REL_AUDIO: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio";
pub const REL_VIDEO: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/video";
pub const REL_CHART_EX: &str = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
pub const REL_DIAGRAM_DRAWING: &str =
    "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";
pub const REL_DIAGRAM_DATA: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData";

#[derive(Debug, Clone)]
pub struct AltWrapper {
    pub span: XmlSpan,
    pub single_child: bool,
    pub xmlns: Vec<(String, String)>,
}

#[derive(Debug, Default)]
pub struct Element {
    pub alt_wrapper: Option<AltWrapper>,
    pub name: String,
    pub uri: String,
    pub span: XmlSpan,
    pub body: usize,
    pub close: usize,
    pub namespaces: Arc<BTreeMap<String, String>>,
    pub attrs: BTreeMap<String, String>,
    pub children: Vec<Element>,
    pub text: String,
}
impl Element {
    pub fn is(&self, uri: &str, name: &str) -> bool {
        self.uri == uri && self.name == name
    }
    pub fn attr(&self, key: &str) -> Option<&str> {
        self.attrs.get(key).map(String::as_str)
    }
    pub fn attr_ns(&self, uri: &str, name: &str) -> Option<&str> {
        self.attrs.iter().find_map(|(k, v)| {
            let (p, n) = k.split_once(':')?;
            (n == name && self.namespaces.get(p)? == uri).then_some(v.as_str())
        })
    }
    pub fn num<T: std::str::FromStr>(&self, key: &str) -> Option<T> {
        self.attr(key)?.parse().ok()
    }
    pub fn flag(&self, key: &str) -> Option<bool> {
        self.attr(key).map(|s| matches!(s, "1" | "true" | "on"))
    }
    pub fn child(&self, uri: &str, name: &str) -> Option<&Self> {
        self.children.iter().find(|n| n.is(uri, name))
    }
    pub fn p(&self, name: &str) -> Option<&Self> {
        self.child(NS_PML, name)
    }
    pub fn a(&self, name: &str) -> Option<&Self> {
        self.child(NS_DML, name)
    }
    pub fn range(&self) -> Range<usize> {
        self.span.start..self.span.end
    }
    pub fn open<'a>(&self, xml: &'a str) -> &'a str {
        &xml[self.span.start..self.body]
    }
}
pub fn resolve_alternate_content<'a>(node: &'a Element, supported: &[&str]) -> Option<&'a Element> {
    node.children
        .iter()
        .find(|c| {
            c.is(NS_MC, "Choice")
                && c.attr("Requires").is_some_and(|s| {
                    !s.trim().is_empty()
                        && s.split_ascii_whitespace().all(|p| {
                            c.namespaces
                                .get(p)
                                .is_some_and(|uri| supported.contains(&uri.as_str()))
                        })
                })
        })
        .or_else(|| node.child(NS_MC, "Fallback"))
}
fn invalid(e: impl std::fmt::Display) -> PptxError {
    PptxError::InvalidPptx(e.to_string())
}

/// Use None to inspect all branches. Selecting a branch only changes the
/// traversal tree. Its descendants keep their original spans and bindings.
pub fn scan(xml: &str, supported: Option<&[&str]>) -> Result<Element> {
    let (_, bom) = strip_utf8_bom(xml.as_bytes());
    let mut rd = Reader::from_str(&xml[bom..]);
    rd.config_mut().expand_empty_elements = true;
    let mut stack = vec![Element::default()];
    loop {
        let start = bom + rd.buffer_position() as usize;
        let event = rd.read_event().map_err(invalid)?;
        let end = bom + rd.buffer_position() as usize;
        // The first stack entry is the synthetic document parent.
        if matches!(event, Event::Start(_)) && stack.len() > MAX_XML_DEPTH {
            return Err(invalid("XML nesting depth limit exceeded"));
        }
        let parent = stack.last_mut().unwrap();
        match event {
            Event::Start(e) => {
                let mut node = Element {
                    namespaces: parent.namespaces.clone(),
                    span: XmlSpan { start, end },
                    body: end,
                    ..Default::default()
                };
                for attr in e.attributes() {
                    let attr = attr.map_err(invalid)?;
                    let key = attr.key.0;
                    let value = attr
                        .normalized_value(XmlVersion::Implicit1_0)
                        .map_err(invalid)?
                        .into_owned();
                    if let Some(prefix) = key
                        .strip_prefix("xmlns:")
                        .or_else(|| (key == "xmlns").then_some(""))
                    {
                        Arc::make_mut(&mut node.namespaces).insert(prefix.into(), value);
                    } else {
                        node.attrs.insert(key.into(), value);
                    }
                }
                let (prefix, name) = e.name().0.split_once(':').unwrap_or(("", e.name().0));
                node.name = name.into();
                node.uri = node.namespaces.get(prefix).cloned().unwrap_or_default();
                stack.push(node);
            }
            Event::End(_) => {
                if stack.len() == 1 {
                    return Err(invalid("unexpected closing tag"));
                }
                let mut n = stack.pop().unwrap();
                n.close = start;
                n.span.end = end;
                let parent = stack.last_mut().unwrap();
                if let Some(uris) = supported.filter(|_| n.is(NS_MC, "AlternateContent")) {
                    if let Some(index) = resolve_alternate_content(&n, uris).map(|b| b.span.start) {
                        let branch = n
                            .children
                            .into_iter()
                            .find(|b| b.span.start == index)
                            .unwrap();
                        let wrapper = AltWrapper {
                            span: n.span,
                            single_child: branch.children.len() == 1,
                            xmlns: branch
                                .namespaces
                                .iter()
                                .filter(|(p, uri)| parent.namespaces.get(*p) != Some(*uri))
                                .map(|(p, uri)| (p.clone(), uri.clone()))
                                .collect(),
                        };
                        for mut child in branch.children {
                            child.alt_wrapper = Some(wrapper.clone());
                            parent.children.push(child);
                        }
                    }
                } else {
                    parent.children.push(n);
                }
            }
            Event::Text(t) => parent.text.push_str(&t.xml10_content()),
            Event::CData(t) => parent.text.push_str(&t.xml10_content()),
            Event::GeneralRef(_) => parent
                .text
                .push_str(&quick_xml::escape::unescape(&xml[start..end]).map_err(invalid)?),
            Event::DocType(_) => return Err(invalid("DOCTYPE is not allowed")),
            Event::Eof => break,
            _ => {}
        }
    }
    if stack.len() != 1 || stack[0].children.len() != 1 {
        return Err(invalid("expected one complete root"));
    }
    Ok(stack[0].children.pop().unwrap())
}
pub fn parse(xml: &str) -> Result<Element> {
    scan(
        xml,
        Some(&[
            NS_PML,
            NS_DML,
            NS_REL,
            NS_P14,
            NS_P15,
            NS_P159,
            NS_P188,
            NS_A14,
            NS_SVG_BLIP,
            NS_CHART_EX,
            NS_CX1,
            NS_CX2,
        ]),
    )
}

pub fn splice(xml: &str, mut changes: Vec<(Range<usize>, String)>) -> Result<String> {
    changes.sort_by_key(|(r, _)| (r.start, r.end));
    let mut out = String::with_capacity(xml.len());
    let mut pos = 0;
    for (r, s) in changes {
        if xml.get(r.clone()).is_none() {
            return Err(invalid("invalid XML span"));
        }
        out.push_str(
            xml.get(pos..r.start)
                .ok_or_else(|| invalid("overlapping XML spans"))?,
        );
        out.push_str(&s);
        pos = r.end;
    }
    out.push_str(&xml[pos..]);
    Ok(out)
}
pub fn patch_attr(tag: &str, key: &str, value: Option<&str>) -> Result<String> {
    let mut rd = Reader::from_str(tag.trim_start());
    let (Event::Start(e) | Event::Empty(e)) = rd.read_event().map_err(invalid)? else {
        return Err(invalid("expected opening tag"));
    };
    if let Some(s) = value {
        validate_xml10_str(s)?;
    }
    let mut out = tag.to_owned();
    if let Some(a) = e.try_get_attribute(key).map_err(invalid)? {
        let start = a.key.0.as_ptr() as usize - tag.as_ptr() as usize;
        let v = a.value.as_ptr() as usize - tag.as_ptr() as usize;
        let end = v + a.value.len();
        match value {
            Some(s) => out.replace_range(v..end, &xml_escape_attr(s)),
            None => out.replace_range(tag[..start].trim_end().len()..end + 1, ""),
        }
    } else if let Some(s) = value {
        let i = tag.len() - if tag.ends_with("/>") { 2 } else { 1 };
        out.insert_str(i, &format!(r#" {key}="{}""#, xml_escape_attr(s)));
    }
    Ok(out)
}

pub fn next_guid(seed: &str, used: &mut std::collections::BTreeSet<String>) -> String {
    // FNV-1a 128, with the version-8 and RFC variant bits set below.
    let mut hash = 0x6c62272e07bb014262b821756295c58d_u128;
    for byte in seed.bytes() {
        hash = (hash ^ u128::from(byte)).wrapping_mul(0x1000000000000000000013b);
    }
    loop {
        let h = format!("{hash:032X}");
        let variant = 8 | ((hash >> 60) & 3);
        let id = format!(
            "{{{}-{}-8{}-{variant:X}{}-{}}}",
            &h[..8],
            &h[8..12],
            &h[13..16],
            &h[17..20],
            &h[20..]
        );
        if !used.iter().any(|s| s.eq_ignore_ascii_case(&id)) {
            used.insert(id.clone());
            return id;
        }
        hash = hash.wrapping_add(1);
    }
}

#[test]
fn patch_indented_utf8_tag() -> Result<()> {
    let tag = r#"  <a:t name="한글" title="東京"/>"#;
    let changed = patch_attr(tag, "title", Some("서울"))?;
    assert_eq!(changed, tag.replace("東京", "서울"));
    assert_eq!(
        patch_attr(&changed, "name", None)?,
        r#"  <a:t title="서울"/>"#
    );
    Ok(())
}
