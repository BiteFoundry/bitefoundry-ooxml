//! Header metadata only. No raster decoding or SVG rendering.
use quick_xml::{events::Event, Reader};
pub const EMU_PER_INCH: i64 = 914_400;
pub const EMU_PER_PT: i64 = 12_700;
pub const EMU_PER_CM: i64 = 360_000;
pub const EMU_PER_PX: i64 = 9_525;
pub const ANGLE_PER_DEGREE: i32 = 60_000;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ImageInfo {
    pub width: u32,
    pub height: u32,
    pub mime: &'static str,
}

pub fn sniff_image(b: &[u8]) -> Option<ImageInfo> {
    let be16 = |i: usize| {
        Some(u32::from(u16::from_be_bytes(
            b.get(i..i + 2)?.try_into().ok()?,
        )))
    };
    let le16 = |i: usize| {
        Some(u32::from(u16::from_le_bytes(
            b.get(i..i + 2)?.try_into().ok()?,
        )))
    };
    let be32 = |i: usize| Some(u32::from_be_bytes(b.get(i..i + 4)?.try_into().ok()?));
    let le32 = |i: usize| Some(i32::from_le_bytes(b.get(i..i + 4)?.try_into().ok()?));
    let le24 = |i: usize| {
        Some(u32::from_le_bytes([
            *b.get(i)?,
            *b.get(i + 1)?,
            *b.get(i + 2)?,
            0,
        ]))
    };
    let (width, height, mime) = if b.starts_with(b"\x89PNG\r\n\x1a\n") && b.get(12..16)? == b"IHDR"
    {
        (be32(16)?, be32(20)?, "image/png")
    } else if b.starts_with(b"GIF87a") || b.starts_with(b"GIF89a") {
        (le16(6)?, le16(8)?, "image/gif")
    } else if b.starts_with(b"BM") {
        match le32(14)? {
            12 => (le16(18)?, le16(20)?, "image/bmp"),
            40.. => (
                le32(18)?.try_into().ok()?,
                le32(22)?.unsigned_abs(),
                "image/bmp",
            ),
            _ => return None,
        }
    } else if b.starts_with(b"\xff\xd8") {
        let mut i = 2;
        loop {
            if *b.get(i)? != 0xff {
                return None;
            }
            match *b.get(i + 1)? {
                0xff => i += 1,
                0x01 | 0xd0..=0xd8 => i += 2,
                0xd9 | 0xda => return None,
                0xc0..=0xc3 | 0xc5..=0xc7 | 0xc9..=0xcb | 0xcd..=0xcf => {
                    break (be16(i + 7)?, be16(i + 5)?, "image/jpeg")
                }
                _ => {
                    let len = be16(i + 2)?;
                    if len < 2 {
                        return None;
                    }
                    i += len as usize + 2;
                }
            }
        }
    } else if b.starts_with(b"RIFF") && b.get(8..12)? == b"WEBP" {
        let (w, h) = match b.get(12..16)? {
            b"VP8 " if b.get(20)? & 1 == 0 && b.get(23..26)? == b"\x9d\x01\x2a" => {
                (le16(26)? & 0x3fff, le16(28)? & 0x3fff)
            }
            b"VP8L" if *b.get(20)? == 0x2f => {
                let bits = le32(21)? as u32;
                ((bits & 0x3fff) + 1, ((bits >> 14) & 0x3fff) + 1)
            }
            b"VP8X" => (le24(24)? + 1, le24(27)? + 1),
            _ => return None,
        };
        (w, h, "image/webp")
    } else {
        let [_, _, w, h] = svg_view_box(b)?;
        (w.ceil() as u32, h.ceil() as u32, "image/svg+xml")
    };
    (width > 0 && height > 0).then_some(ImageInfo {
        width,
        height,
        mime,
    })
}
pub fn svg_view_box(b: &[u8]) -> Option<[f64; 4]> {
    let mut rd = Reader::from_str(std::str::from_utf8(b).ok()?);
    loop {
        match rd.read_event().ok()? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "svg" => {
                let Some(attr) = e.try_get_attribute("viewBox").ok()? else {
                    let dimension = |name: &str| {
                        let attr = e.try_get_attribute(name).ok()??;
                        let s = attr.value.trim();
                        let v = s.strip_suffix("px").unwrap_or(s).parse::<f64>().ok()?;
                        (v.is_finite() && v > 0.).then_some(v)
                    };
                    return Some([0., 0., dimension("width")?, dimension("height")?]);
                };
                let values = attr
                    .value
                    .split(|c: char| c == ',' || c.is_whitespace())
                    .filter(|s| !s.is_empty())
                    .map(str::parse)
                    .collect::<Result<Vec<f64>, _>>()
                    .ok()?;
                let v: [f64; 4] = values.try_into().ok()?;
                return (v.iter().all(|x| x.is_finite()) && v[2] > 0. && v[3] > 0.).then_some(v);
            }
            Event::Text(t) if t.trim().is_empty() => {}
            Event::Decl(_) | Event::Comment(_) | Event::PI(_) => {}
            _ => return None,
        }
    }
}
