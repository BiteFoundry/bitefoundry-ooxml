//! XML 1.0 and SpreadsheetML string handling.
use crate::reader::{self, MAIN, STRICT, XDA};
use crate::XlsxError;
pub use bitefoundry_opc::xml_escape_text;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::{NsReader, Reader};
use std::ops::Range;

pub(crate) fn error_literal(s: &str, coord: crate::CellCoord) -> Result<&str, XlsxError> {
    match s {
        "#DIV/0!" | "#REF!" | "#N/A" | "#VALUE!" | "#NAME?" | "#NUM!" | "#NULL!" | "#SPILL!"
        | "#CALC!" | "#GETTING_DATA" => Ok(s),
        _ => Err(reader::xml_err(
            coord.to_a1().as_str(),
            format!("invalid Excel error {s:?}"),
        )),
    }
}

pub fn is_valid_xml10_char(c: char) -> bool {
    matches!(c, '\t' | '\n' | '\r' | ' '..='\u{d7ff}' | '\u{e000}'..='\u{fffd}' | '\u{10000}'..='\u{10ffff}')
}

pub fn validate_xml10_str(address: &str, s: &str) -> Result<(), XlsxError> {
    if let Some(c) = s.chars().find(|&c| !is_valid_xml10_char(c)) {
        return Err(XlsxError::InvalidXmlChar {
            address: address.into(),
            code_point: c as u32,
        });
    }
    Ok(())
}

pub fn xml_escape_attr(s: &str) -> String {
    xml_escape_text(s)
        .replace('"', "&quot;")
        .replace('\'', "&apos;")
        .replace('\n', "&#10;")
        .replace('\t', "&#9;")
}

fn escape_unit(s: &str) -> Option<u16> {
    let hex = s.strip_prefix("_x")?.get(..5)?.strip_suffix('_')?;
    hex.bytes()
        .all(|b| b.is_ascii_hexdigit())
        .then(|| u16::from_str_radix(hex, 16).ok())
        .flatten()
}

/// Protect literal escape sequences before XML escaping a text node.
pub fn escape_xstring(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for (i, c) in s.char_indices() {
        if c == '_' && escape_unit(&s[i..]).is_some() {
            out.push_str("_x005F_");
        } else if !is_valid_xml10_char(c) || c == '\r' {
            out.push_str(&format!("_x{:04X}_", c as u32));
        } else {
            out.push(c);
        }
    }
    out
}

/// Decode UTF-16 escapes once, so escaped literal underscores stay literal.
pub fn unescape_xstring(mut s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    while let Some(i) = s.find("_x") {
        out.push_str(&s[..i]);
        s = &s[i..];
        if let Some(unit) = escape_unit(s) {
            if let Some(c) = char::from_u32(unit.into()) {
                out.push(c);
                s = &s[7..];
                continue;
            }
            if let Some(low) = escape_unit(&s[7..]) {
                if let Some(Ok(c)) = char::decode_utf16([unit, low]).next() {
                    out.push(c);
                    s = &s[14..];
                    continue;
                }
            }
        }
        out.push('_');
        s = &s[1..];
    }
    out.push_str(s);
    out
}

// Use the parser's borrowed slices to change only the attribute value, retaining original
// quoting, namespace declarations and whitespace on all other attributes.
fn attr_span(tag: &str, key: &str) -> Option<(usize, Range<usize>)> {
    let mut rd = Reader::from_str(tag);
    let (Event::Start(e) | Event::Empty(e)) = rd.read_event().ok()? else {
        return None;
    };
    let a = e.try_get_attribute(key).ok()??;
    let start = a.key.0.as_ptr() as usize - e.as_ptr() as usize + 1;
    let value = a.value.as_ptr() as usize - e.as_ptr() as usize + 1;
    Some((start, value..value + a.value.len()))
}

pub(crate) fn attr<'a>(tag: &'a str, key: &str) -> Option<&'a str> {
    attr_span(tag, key).map(|(_, r)| &tag[r])
}

pub(crate) fn attribute(tag: &str, key: &str, value: Option<&str>) -> String {
    let mut out = tag.to_owned();
    match (attr_span(tag, key), value) {
        (Some((_, r)), Some(s)) => out.replace_range(r, s),
        (Some((k, r)), None) => out.replace_range(tag[..k].trim_end().len()..r.end + 1, ""),
        (None, Some(s)) => {
            let i = tag.len() - if tag.ends_with("/>") { 2 } else { 1 };
            out.insert_str(i, &format!(r#" {key}="{s}""#));
        }
        _ => {}
    }
    out
}

pub(crate) fn prefix(xml: &str) -> &str {
    let name = xml[1..]
        .split([' ', '\t', '\r', '\n', '/', '>'])
        .next()
        .unwrap();
    &name[..name.find(':').map_or(0, |i| i + 1)]
}

type Splices = Vec<(Range<usize>, String)>;

pub(crate) fn splice(xml: &str, mut changes: Splices) -> String {
    changes.sort_by_key(|(span, _)| (span.start, span.end));
    let mut out = String::with_capacity(xml.len());
    let mut pos = 0;
    for (span, s) in changes {
        out.push_str(&xml[pos..span.start]);
        out.push_str(&s);
        pos = span.end;
    }
    out.push_str(&xml[pos..]);
    out
}

// Only small auxiliary XML parts need a fresh namespace-aware scan.
pub(crate) struct Element {
    pub(crate) name: String,
    pub(crate) depth: usize,
    pub(crate) start: usize,
    pub(crate) body: usize,
    pub(crate) close: usize,
    pub(crate) end: usize,
}

impl Element {
    pub(crate) fn open<'a>(&self, xml: &'a str) -> &'a str {
        &xml[self.start..self.body]
    }
    pub(crate) fn children<'a>(
        &'a self,
        nodes: &'a [Self],
        name: &'a str,
    ) -> impl Iterator<Item = &'a Self> {
        nodes.iter().filter(move |n| {
            n.depth == self.depth + 1
                && n.start >= self.body
                && n.end <= self.close
                && n.name == name
        })
    }
}

pub(crate) fn elements(xml: &str) -> Result<Vec<Element>, XlsxError> {
    let (_, offset) = bitefoundry_opc::strip_utf8_bom(xml.as_bytes());
    let mut rd = NsReader::from_str(&xml[offset..]);
    rd.config_mut().expand_empty_elements = true;
    let mut nodes = Vec::new();
    let mut stack = Vec::new();
    loop {
        let start = offset + rd.buffer_position() as usize;
        let event = rd
            .read_event()
            .map_err(|e| reader::xml_err("spreadsheet", e))?;
        let end = offset + rd.buffer_position() as usize;
        match event {
            Event::Start(e) => {
                let (ns, local) = rd.resolver().resolve_element(e.name());
                let name = match ns {
                    ResolveResult::Bound(Namespace(MAIN | STRICT | XDA)) => local.as_ref(),
                    _ => "?",
                };
                nodes.push(Element {
                    name: name.to_owned(),
                    depth: stack.len(),
                    start,
                    body: end,
                    close: end,
                    end,
                });
                // A shared string edit touches only the root count, regardless of table size.
                if stack.is_empty() && name == "sst" {
                    return Ok(nodes);
                }
                stack.push(nodes.len() - 1);
            }
            Event::End(_) => {
                let i = stack.pop().unwrap();
                nodes[i].close = start;
                nodes[i].end = end;
            }
            Event::Eof => return Ok(nodes),
            _ => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn e2_xml_and_spreadsheet_text() {
        validate_xml10_str("A1", "\t\n\r 한😀").unwrap();
        for c in ['\0', '\x08', '\u{ffff}'] {
            assert!(
                matches!(validate_xml10_str("C2",&c.to_string()), Err(XlsxError::InvalidXmlChar{address,code_point}) if address=="C2" && code_point==c as u32)
            );
        }
        let literal = "_x000A_한_x005F_\r\n";
        assert_eq!(unescape_xstring(&escape_xstring(literal)), literal);
        assert_eq!(unescape_xstring("_xD83D__xDE00__x000D_"), "😀\r");
        assert_eq!(xml_escape_attr("a<&\"'\n"), "a&lt;&amp;&quot;&apos;&#10;");
    }
}
