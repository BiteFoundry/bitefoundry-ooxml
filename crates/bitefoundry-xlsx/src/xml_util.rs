//! XML 1.0 and SpreadsheetML string handling.
use crate::XlsxError;
pub use bitefoundry_opc::xml_escape_text;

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
