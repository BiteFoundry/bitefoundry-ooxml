//! Header metadata only. No raster decoding or SVG rendering.
use crate::MediaKind;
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
    let le16i = |i: usize| Some(i16::from_le_bytes(b.get(i..i + 2)?.try_into().ok()?));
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
    } else if b.starts_with(b"II*\0") || b.starts_with(b"MM\0*") {
        let (w, h) = tiff_size(b)?;
        (w, h, "image/tiff")
    } else if le32(0)? == 1 && b.get(40..44)? == b" EMF" {
        // rclFrame, in 0.01 mm, at 96 DPI.
        let px = |lo: usize, hi: usize| {
            let v = (i64::from(le32(hi)?) - i64::from(le32(lo)?)) * 96 / 2540;
            u32::try_from(v).ok()
        };
        (px(24, 32)?, px(28, 36)?, "image/x-emf")
    } else if b.starts_with(&[0xd7, 0xcd, 0xc6, 0x9a]) {
        // Aldus placeable header: bounding box in units per inch.
        let inch = i32::from(le16i(14)?.max(1));
        let px = |lo: usize, hi: usize| {
            u32::try_from((i32::from(le16i(hi)?) - i32::from(le16i(lo)?)) * 96 / inch).ok()
        };
        (px(6, 10)?, px(8, 12)?, "image/x-wmf")
    } else if matches!(le16(0)?, 1 | 2) && le16(2)? == 9 && matches!(le16(4)?, 0x100 | 0x300) {
        // A standard metafile header has no size.
        return Some(ImageInfo {
            width: 0,
            height: 0,
            mime: "image/x-wmf",
        });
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
fn tiff_size(b: &[u8]) -> Option<(u32, u32)> {
    let le = b[0] == b'I';
    let u16_at = |i: usize| {
        let s = b.get(i..i + 2)?.try_into().ok()?;
        Some(u32::from(if le {
            u16::from_le_bytes(s)
        } else {
            u16::from_be_bytes(s)
        }))
    };
    let u32_at = |i: usize| {
        let s = b.get(i..i + 4)?.try_into().ok()?;
        Some(if le {
            u32::from_le_bytes(s)
        } else {
            u32::from_be_bytes(s)
        })
    };
    let ifd = u32_at(4)? as usize;
    let (mut width, mut height) = (None, None);
    for n in 0..u16_at(ifd)? as usize {
        let entry = ifd + 2 + n * 12;
        let value = match u16_at(entry + 2)? {
            3 => u16_at(entry + 8)?,
            4 => u32_at(entry + 8)?,
            _ => continue,
        };
        match u16_at(entry)? {
            256 => width = Some(value),
            257 => height = Some(value),
            _ => {}
        }
    }
    Some((width?, height?))
}

/// File extensions and content types for parts under ppt/media.
pub const FORMATS: &[(&str, &str)] = &[
    ("png", "image/png"),
    ("jpg", "image/jpeg"),
    ("jpeg", "image/jpeg"),
    ("gif", "image/gif"),
    ("bmp", "image/bmp"),
    ("webp", "image/webp"),
    ("tif", "image/tiff"),
    ("tiff", "image/tiff"),
    ("emf", "image/x-emf"),
    ("wmf", "image/x-wmf"),
    ("svg", "image/svg+xml"),
    ("mp4", "video/mp4"),
    ("m4a", "audio/mp4"),
    ("mp3", "audio/mpeg"),
    ("wav", "audio/wav"),
    ("ogg", "audio/ogg"),
    ("webm", "video/webm"),
    ("wmv", "video/x-ms-wmv"),
    ("wma", "audio/x-ms-wma"),
    ("mov", "video/quicktime"),
];
pub fn extension_for(mime: &str) -> Option<&'static str> {
    FORMATS
        .iter()
        .find(|(_, m)| m.eq_ignore_ascii_case(mime))
        .map(|(e, _)| *e)
}
pub fn mime_for(ext: &str) -> Option<&'static str> {
    let ext = ext.trim_start_matches('.');
    FORMATS
        .iter()
        .find(|(e, _)| e.eq_ignore_ascii_case(ext))
        .map(|(_, m)| *m)
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct MediaFormat {
    pub kind: MediaKind,
    pub mime: &'static str,
}

const ASF: [u8; 16] = [
    0x30, 0x26, 0xb2, 0x75, 0x8e, 0x66, 0xcf, 0x11, 0xa6, 0xd9, 0x00, 0xaa, 0x00, 0x62, 0xce, 0x6c,
];

/// Audio or video container from its signature.
pub fn sniff_media(b: &[u8]) -> Option<MediaFormat> {
    use MediaKind::*;
    let at = |i: usize, s: &[u8]| b.get(i..i + s.len()) == Some(s);
    let (kind, mime) = if at(4, b"ftyp") {
        match b.get(8..12)? {
            b"M4A " | b"M4B " => (Audio, "audio/mp4"),
            b"qt  " => (Video, "video/quicktime"),
            _ => (Video, "video/mp4"),
        }
    } else if at(4, b"moov") || at(4, b"mdat") || at(4, b"wide") {
        (Video, "video/quicktime")
    } else if b.starts_with(b"ID3") || (b.first() == Some(&0xff) && b.get(1)? & 0xe6 == 0xe2) {
        (Audio, "audio/mpeg")
    } else if b.starts_with(b"RIFF") && at(8, b"WAVE") {
        (Audio, "audio/wav")
    } else if b.starts_with(b"OggS") {
        (Audio, "audio/ogg")
    } else if b.starts_with(b"\x1a\x45\xdf\xa3") && b.windows(4).take(64).any(|w| w == b"webm") {
        (Video, "video/webm")
    } else if b.starts_with(&ASF) {
        (Video, "video/x-ms-wmv")
    } else {
        return None;
    };
    Some(MediaFormat { kind, mime })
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
