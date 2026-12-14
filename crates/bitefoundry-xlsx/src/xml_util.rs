//! XML 1.0 and SpreadsheetML string handling.
use crate::reader::{self, MAIN, STRICT, XDA};
use crate::XlsxError;
pub use bitefoundry_opc::xml_escape_text;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::{NsReader, Reader};
use std::borrow::Cow;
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

/// Reserve a deterministic ST_Guid for an object in a workbook. Include the
/// workbook/part identity in the seed and reserve imported IDs as well.
#[allow(dead_code)] // Used by threaded comments and sheet duplication.
pub(crate) fn next_guid(seed: &str, used: &mut std::collections::BTreeSet<String>) -> String {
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

pub(crate) const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
pub(crate) const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
pub(crate) const X14: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
pub(crate) const XM: &str = "http://schemas.microsoft.com/office/excel/2006/main";
pub(crate) const VML: &str = "urn:schemas-microsoft-com:vml";
pub(crate) const EXCEL: &str = "urn:schemas-microsoft-com:office:excel";
pub(crate) const THREADED: &str =
    "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

pub(crate) struct Element {
    pub(crate) name: String,
    pub(crate) uri: Cow<'static, str>,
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
    scan(xml, true, false)
}

/// Local names paired with their resolved URI, in document order. Use the
/// byte spans and depth to constrain matches to their original parent.
pub(crate) fn namespaced_elements(xml: &str) -> Result<Vec<Element>, XlsxError> {
    scan(xml, false, false)
}

pub(crate) fn root_element(xml: &str) -> Result<Element, XlsxError> {
    scan(xml, false, true)?
        .pop()
        .ok_or_else(|| reader::xml_err("spreadsheet", "missing root"))
}

fn scan(xml: &str, spreadsheet_only: bool, root_only: bool) -> Result<Vec<Element>, XlsxError> {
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
                let uri = match ns {
                    ResolveResult::Bound(Namespace(MAIN)) => Cow::Borrowed(MAIN),
                    ResolveResult::Bound(Namespace(STRICT)) => Cow::Borrowed(STRICT),
                    ResolveResult::Bound(Namespace(XDA)) => Cow::Borrowed(XDA),
                    ResolveResult::Bound(Namespace(s)) => Cow::Owned(s.to_owned()),
                    _ => Cow::Borrowed(""),
                };
                // Spreadsheet-only consumers compare bare names. Keep foreign
                // spans in place without letting them masquerade as sheet nodes.
                let name = if spreadsheet_only && !matches!(uri.as_ref(), MAIN | STRICT | XDA) {
                    ""
                } else {
                    local.as_ref()
                };
                nodes.push(Element {
                    name: name.to_owned(),
                    uri,
                    depth: stack.len(),
                    start,
                    body: end,
                    close: end,
                    end,
                });
                // A shared string edit touches only the root count, regardless of table size.
                if root_only || (spreadsheet_only && stack.is_empty() && name == "sst") {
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
    fn aliases_and_unknown_namespaces_keep_their_uris_and_spans() {
        for uri in [
            XDR,
            CHART,
            "http://schemas.openxmlformats.org/drawingml/2006/main",
            X14,
            XM,
            VML,
            EXCEL,
            THREADED,
            "urn:private",
        ] {
            let x = format!("\u{feff}<root xmlns:z='{uri}'><z:item><z:item xmlns:z='urn:inner'/></z:item></root>");
            let nodes = namespaced_elements(&x).unwrap();
            let child = nodes[0].children(&nodes, "item").next().unwrap();
            assert_eq!(child.uri, uri);
            assert_eq!(nodes[2].uri, "urn:inner");
            assert_eq!(&x[child.body..child.close], "<z:item xmlns:z='urn:inner'/>");
        }
    }

    #[test]
    fn deterministic_guids_reserve_imported_ids_case_insensitively() {
        let mut used = std::collections::BTreeSet::new();
        let first = next_guid("sheet1:C4", &mut used);
        let second = next_guid("sheet1:C4", &mut used);
        assert_ne!(first, second);
        assert_eq!(first.len(), 38);
        assert!(first.starts_with('{') && first.ends_with('}'));
        assert_eq!(
            first[1..37].split('-').map(str::len).collect::<Vec<_>>(),
            [8, 4, 4, 4, 12]
        );
        assert!(first[1..37]
            .bytes()
            .all(|c| matches!(c, b'0'..=b'9' | b'A'..=b'F' | b'-')));
        used.clear();
        used.insert(first.to_lowercase());
        assert_eq!(next_guid("sheet1:C4", &mut used), second);
    }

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
