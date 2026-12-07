//! `{{key}}` fill across split `<w:r>` runs. Every token is checked before anything is written;
//! only the byte spans of touched `<w:t>` elements in the main part change, every other byte and
//! part is copied as is.

use crate::reader::{attr, decode_ref, next, xml_reader, Mark, Ns, Tracker};
use crate::types::{DocxError, EditOptions, FillChange, FillOutcome};
use crate::DocxDocument;
use bitefoundry_opc::{xml_escape_text, PackagePatch};
use quick_xml::events::{BytesStart, Event};
use std::collections::BTreeMap;
use std::fs;
use std::mem::take;
use std::ops::Range;
use std::path::{Path, PathBuf};

type Vars = BTreeMap<String, String>;

pub(crate) fn fill_bytes(
    doc: &DocxDocument,
    vars: &Vars,
    opts: &EditOptions,
) -> Result<(Vec<u8>, FillOutcome), DocxError> {
    let (patch, outcome) = build_patch(doc, vars, opts)?;
    Ok((doc.package.save_patched_to_bytes(&patch)?, outcome))
}

pub(crate) fn fill_save(
    doc: &DocxDocument,
    dst: &Path,
    vars: &Vars,
    opts: &EditOptions,
) -> Result<FillOutcome, DocxError> {
    if doc
        .source_path
        .as_deref()
        .is_some_and(|src| same_file(src, dst))
    {
        return Err(DocxError::SameSourceAndOutput(dst.to_path_buf()));
    }
    let (patch, outcome) = build_patch(doc, vars, opts)?;
    doc.package.save_patched(dst, &patch)?;
    Ok(outcome)
}

/// Same file after resolving links, `..`, relative paths and (on Windows) letter case and `\\?\`
/// verbatim prefix; on Unix also the same `(dev, inode)`, which catches hard links.
pub(crate) fn same_file(src: &Path, dst: &Path) -> bool {
    let resolve = |p: &Path| -> PathBuf {
        fs::canonicalize(p)
            .or_else(|_| std::path::absolute(p))
            .unwrap_or_else(|_| p.to_path_buf())
    };
    let (a, b) = (resolve(src), resolve(dst));
    let fold = |p: &Path| {
        let s = p.to_string_lossy();
        let s = s.strip_prefix(r"\\?\").unwrap_or(&s);
        s.to_lowercase()
    };
    if a == b || (cfg!(windows) && fold(&a) == fold(&b)) {
        return true;
    }
    #[cfg(unix)]
    {
        use std::os::unix::fs::MetadataExt;
        if let (Ok(x), Ok(y)) = (fs::metadata(src), fs::metadata(dst)) {
            return (x.dev(), x.ino()) == (y.dev(), y.ino());
        }
    }
    false
}

/// Characters XML 1.0 cannot carry, not even as a character reference.
pub(crate) fn illegal_xml_char(c: &char) -> bool {
    (*c < ' ' && !matches!(c, '\t' | '\n' | '\r')) || matches!(c, '\u{FFFE}' | '\u{FFFF}')
}

/// Follows the complex-field depth across paragraphs: `<w:fldChar>` `begin` opens, `end` closes.
pub(crate) fn track_fld(ns: Ns, local: &str, e: &BytesStart, fld: &mut usize) {
    if (ns, local) == (Ns::W, "fldChar") {
        match attr(e, "fldCharType").as_deref() {
            Some("begin") => *fld += 1,
            Some("end") => *fld = fld.saturating_sub(1),
            _ => {}
        }
    }
}

fn validate(vars: &Vars) -> Result<(), DocxError> {
    for (key, value) in vars {
        if key.is_empty() || key.contains(['\r', '\n', '\0', '{', '}']) {
            return Err(DocxError::InvalidFillKey(key.clone()));
        }
        if let Some(c) = value.chars().find(illegal_xml_char) {
            let detail = format!("character U+{:04X} is not allowed in XML 1.0", c as u32);
            return Err(DocxError::InvalidFillValue {
                key: key.clone(),
                detail,
            });
        }
    }
    Ok(())
}

fn build_patch(
    doc: &DocxDocument,
    vars: &Vars,
    opts: &EditOptions,
) -> Result<(PackagePatch, FillOutcome), DocxError> {
    crate::protection::check_rewrite_allowed(doc.protection(), opts, "fill")?;
    validate(vars)?;
    let part = doc.main_part.as_str();
    let xml = doc.package.read_part_xml_utf8(part)?;
    // quick-xml drops a leading UTF-8 BOM silently: parse after it and add it back to positions.
    let bom = if xml.starts_with('\u{feff}') { 3 } else { 0 };
    let mut reader = xml_reader(&xml[bom..]);
    let (mut tracker, mut para, mut fld) = (Tracker::default(), None::<Para>, 0usize);
    let mut fill = Fill {
        xml: &xml,
        vars,
        patches: Vec::new(),
        changes: Vec::new(),
    };
    loop {
        let start = reader.buffer_position() as usize + bom;
        let (ns, event) = next(&mut reader, part)?;
        let span = start..reader.buffer_position() as usize + bom;
        let closes = match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let local = local.as_ref();
                track_fld(ns, local, e, &mut fld);
                if let Mark::Para(path) = tracker.open(ns, local) {
                    para = Some(Para {
                        path,
                        ..Para::default()
                    });
                }
                let empty = matches!(event, Event::Empty(_));
                if let Some(p) = para.as_mut() {
                    p.start(ns, local, empty, tracker.depth, span.clone(), fld);
                }
                empty
            }
            Event::End(_) => true,
            Event::Text(_) | Event::GeneralRef(_) | Event::CData(_) | Event::Comment(_) => {
                if let Some(p) = para.as_mut() {
                    p.content(&xml, span.clone(), &event, part)?;
                }
                false
            }
            Event::Eof => break,
            _ => false,
        };
        if closes {
            if let Some(p) = para.as_mut() {
                p.end(tracker.depth, span);
            }
            if let (Mark::ParaEnd, Some(p)) = (tracker.close(), para.as_ref()) {
                fill.paragraph(p)?;
                para = None;
            }
        }
    }

    let Fill {
        patches,
        changes: replacements,
        ..
    } = fill;
    let mut patch = PackagePatch::default();
    if !patches.is_empty() {
        let mut bytes = xml.as_bytes().to_vec();
        for (range, text) in patches.iter().rev() {
            bytes.splice(range.clone(), text.bytes());
        }
        patch.replace(part, bytes);
    }
    if opts.strip_signatures && doc.outline.digitally_signed {
        patch.strip_signatures();
    }
    crate::protection::strip_if_forced(doc, opts, &mut patch)?;
    let used = |key: &str| {
        replacements
            .iter()
            .any(|c| c.token == format!("{{{{{key}}}}}"))
    };
    let unmatched_keys = vars.keys().filter(|k| !used(k)).cloned().collect();
    Ok((
        patch,
        FillOutcome {
            replacements,
            unmatched_keys,
        },
    ))
}

/// `(byte range in text, key)` of every `{{key}}` whose key is in `vars`, left to right, without
/// rescanning replaced text.
fn scan<'t>(text: &'t str, vars: &Vars) -> Vec<(Range<usize>, &'t str)> {
    let (mut found, mut from) = (Vec::new(), 0);
    while let Some(start) = text[from..].find("{{").map(|i| i + from) {
        let Some(len) = text[start + 2..].find("}}") else {
            break;
        };
        let key = &text[start + 2..start + 2 + len];
        if vars.contains_key(key) {
            found.push((start..start + len + 4, key));
            from = start + len + 4;
        } else {
            from = start + 1;
        }
    }
    found
}

/// A boundary element's name, and whether it is a container (marks at its start and end).
fn boundary(ns: Ns, local: &str) -> Option<(&'static str, bool)> {
    let (name, container) = match (ns, local) {
        (Ns::Mc, "AlternateContent") => ("<mc:AlternateContent>", true),
        (Ns::W, "ins") => ("<w:ins>", true),
        (Ns::W, "del") => ("<w:del>", true),
        (Ns::W, "moveFrom") => ("<w:moveFrom>", true),
        (Ns::W, "moveTo") => ("<w:moveTo>", true),
        (Ns::W, "hyperlink") => ("<w:hyperlink>", true),
        (Ns::W, "fldSimple") => ("<w:fldSimple>", true),
        (Ns::W, "sdt") => ("<w:sdt>", true),
        (Ns::W, "txbxContent") => ("<w:txbxContent>", true),
        (Ns::W, "drawing") => ("<w:drawing>", true),
        (Ns::W, "pict") => ("<w:pict>", true),
        (Ns::W, "delText") => ("<w:del>", false),
        (Ns::W, "fldChar") => ("<w:fldChar>", false),
        (Ns::W, "bookmarkStart") => ("<w:bookmarkStart>", false),
        (Ns::W, "bookmarkEnd") => ("<w:bookmarkEnd>", false),
        (Ns::W, "commentRangeStart") => ("<w:commentRangeStart>", false),
        (Ns::W, "commentRangeEnd") => ("<w:commentRangeEnd>", false),
        (Ns::W, "commentReference") => ("<w:commentReference>", false),
        (Ns::W, "tab") => ("<w:tab>", false),
        (Ns::W, "br") => ("<w:br>", false),
        (Ns::W, "cr") => ("<w:cr>", false),
        _ => return None,
    };
    Some((name, container))
}

#[derive(Clone, Copy)]
enum Unit {
    Char(char),
    CdataOpen,
    CdataClose,
    /// zero-width raw bytes kept verbatim (an XML comment)
    Raw,
}

/// One non-empty `<w:t>`: tag spans and content units, all as byte ranges of the original part.
struct TNode {
    open: Range<usize>,
    close: Range<usize>,
    units: Vec<(Range<usize>, Unit)>,
}

struct VisChar {
    at: usize,
    node: usize,
    unit: usize,
    guard: Option<&'static str>,
}

/// One body or table-cell paragraph: its visible text mapped back to `<w:t>` units.
#[derive(Default)]
struct Para {
    path: String,
    text: String,
    chars: Vec<VisChar>,
    marks: Vec<(usize, &'static str)>,
    nodes: Vec<TNode>,
    /// open containers: depth, boundary name, hides its text (`del` / `moveFrom`)
    ctx: Vec<(usize, &'static str, bool)>,
    /// open visible `<w:t>`: depth, protection reason
    cur: Option<(usize, Option<&'static str>)>,
    /// tracked-deleted text with the part offset of each character
    del: String,
    del_at: Vec<(usize, usize)>,
    in_del: Option<usize>,
}

impl Para {
    fn start(
        &mut self,
        ns: Ns,
        local: &str,
        empty: bool,
        depth: usize,
        span: Range<usize>,
        fld: usize,
    ) {
        if let Some((name, container)) = boundary(ns, local) {
            self.marks.push((self.text.len(), name));
            if container && !empty {
                self.ctx
                    .push((depth, name, matches!(local, "del" | "moveFrom")));
            }
        }
        match (ns, local, empty) {
            (Ns::W, "t", false) if !self.ctx.iter().any(|c| c.2) => {
                let guard = self
                    .ctx
                    .first()
                    .map(|c| c.1)
                    .or((fld > 0).then_some("<w:fldChar>"));
                self.nodes.push(TNode {
                    open: span,
                    close: 0..0,
                    units: Vec::new(),
                });
                self.cur = Some((depth, guard));
            }
            (Ns::W, "delText", false) => self.in_del = Some(depth),
            _ => {}
        }
    }

    fn content(
        &mut self,
        xml: &str,
        span: Range<usize>,
        event: &Event,
        part: &str,
    ) -> Result<(), DocxError> {
        if let (Some((_, guard)), Some(node)) = (self.cur, self.nodes.len().checked_sub(1)) {
            for (range, unit) in units(xml, span, event, part)? {
                let units = &mut self.nodes[node].units;
                if let Unit::Char(c) = unit {
                    self.chars.push(VisChar {
                        at: self.text.len(),
                        node,
                        unit: units.len(),
                        guard,
                    });
                    self.text.push(c);
                }
                units.push((range, unit));
            }
        } else if self.in_del.is_some() {
            for (range, unit) in units(xml, span, event, part)? {
                if let Unit::Char(c) = unit {
                    self.del_at.push((self.del.len(), range.start));
                    self.del.push(c);
                }
            }
        }
        Ok(())
    }

    fn end(&mut self, depth: usize, span: Range<usize>) {
        if self.cur.is_some_and(|c| c.0 == depth) {
            self.cur = None;
            if let Some(node) = self.nodes.last_mut() {
                node.close = span;
            }
        }
        if self.in_del == Some(depth) {
            self.in_del = None;
        }
        if let Some((_, name, _)) = self.ctx.pop_if(|c| c.0 == depth) {
            self.marks.push((self.text.len(), name));
        }
    }
}

/// Decoded characters of a text-like event with their raw byte ranges.
fn units(
    xml: &str,
    span: Range<usize>,
    event: &Event,
    part: &str,
) -> Result<Vec<(Range<usize>, Unit)>, DocxError> {
    let cdata = matches!(event, Event::CData(_));
    let body = match event {
        Event::GeneralRef(r) => return Ok(vec![(span, Unit::Char(decode_ref(r, part)?))]),
        Event::Comment(_) => return Ok(vec![(span, Unit::Raw)]),
        Event::CData(_) => span.start + 9..span.end - 3,
        _ => span.clone(),
    };
    let mut out = Vec::new();
    if cdata {
        out.push((span.start..body.start, Unit::CdataOpen));
    }
    for (i, c) in xml[body.clone()].char_indices() {
        let at = body.start + i;
        out.push((at..at + c.len_utf8(), Unit::Char(c)));
    }
    if cdata {
        out.push((body.end..span.end, Unit::CdataClose));
    }
    Ok(out)
}

struct Fill<'a> {
    xml: &'a str,
    vars: &'a Vars,
    patches: Vec<(Range<usize>, String)>,
    changes: Vec<FillChange>,
}

impl Fill<'_> {
    fn paragraph(&mut self, p: &Para) -> Result<(), DocxError> {
        let crosses = |m: Range<usize>, text: &str, byte_offset: usize, boundary: &str| {
            let (token, path, boundary) =
                (text[m].to_string(), p.path.clone(), boundary.to_string());
            DocxError::TokenCrossesBoundary {
                token,
                path,
                byte_offset,
                boundary,
            }
        };
        if let Some((m, _)) = scan(&p.del, self.vars).into_iter().next() {
            let at = p.del_at[p.del_at.partition_point(|d| d.0 < m.start)].1;
            return Err(crosses(m, &p.del, at, "<w:del>"));
        }
        let vars = self.vars;
        let mut edits: BTreeMap<(usize, usize), Option<&str>> = BTreeMap::new();
        for (m, key) in scan(&p.text, vars) {
            let (a, b) = (
                p.chars.partition_point(|c| c.at < m.start),
                p.chars.partition_point(|c| c.at < m.end),
            );
            let inside = p
                .marks
                .iter()
                .find(|(at, _)| m.start < *at && *at < m.end)
                .map(|x| x.1);
            if let Some(why) = inside.or_else(|| p.chars[a..b].iter().find_map(|c| c.guard)) {
                let first = &p.chars[a];
                return Err(crosses(
                    m,
                    &p.text,
                    p.nodes[first.node].units[first.unit].0.start,
                    why,
                ));
            }
            for (k, c) in p.chars[a..b].iter().enumerate() {
                edits.insert((c.node, c.unit), (k == 0).then(|| vars[key].as_str()));
            }
            self.changes.push(FillChange {
                token: p.text[m].to_string(),
                path: p.path.clone(),
            });
        }
        for (n, node) in p.nodes.iter().enumerate() {
            if edits.range((n, 0)..(n + 1, 0)).next().is_some() {
                let text = splice(self.xml, node, |u| edits.get(&(n, u)).copied());
                self.patches.push((node.open.start..node.close.end, text));
            }
        }
        Ok(())
    }
}

/// The new markup for one touched `<w:t>`: unedited units are copied raw, the replacement is
/// escaped, and each `\n` / `\t` in it becomes a sibling `<w:br/>` / `<w:tab/>` between `<w:t>`s
/// of the same run.
fn splice<'v>(xml: &str, node: &TNode, edit: impl Fn(usize) -> Option<Option<&'v str>>) -> String {
    let (open, close) = (&xml[node.open.clone()], &xml[node.close.clone()]);
    let prefix = close[2..close.len() - 1]
        .trim_end()
        .strip_suffix('t')
        .unwrap_or("");
    // finished <w:t> pieces: raw content, decoded text, element that follows
    let mut pieces: Vec<(String, String, &str)> = Vec::new();
    let (mut raw, mut text, mut in_cdata) = (String::new(), String::new(), false);
    for (k, (range, unit)) in node.units.iter().enumerate() {
        match edit(k) {
            Some(None) => {}
            Some(Some(value)) => {
                if in_cdata {
                    raw.push_str("]]>");
                }
                for c in value.replace("\r\n", "\n").chars() {
                    if c == '\n' || c == '\t' {
                        pieces.push((
                            take(&mut raw),
                            take(&mut text),
                            if c == '\n' { "br" } else { "tab" },
                        ));
                    } else {
                        raw.push_str(&xml_escape_text(c.encode_utf8(&mut [0; 4])));
                        text.push(c);
                    }
                }
                if in_cdata {
                    raw.push_str("<![CDATA[");
                }
            }
            None => {
                raw.push_str(&xml[range.clone()]);
                match unit {
                    Unit::Char(c) => text.push(*c),
                    Unit::CdataOpen => in_cdata = true,
                    Unit::CdataClose => in_cdata = false,
                    Unit::Raw => {}
                }
            }
        }
    }
    pieces.push((raw, text, ""));
    let mut out = String::new();
    for (raw, text, next) in pieces {
        let ws = |c: Option<char>| c.is_some_and(|c| matches!(c, ' ' | '\t' | '\n' | '\r'));
        let edge_space = ws(text.chars().next()) || ws(text.chars().next_back());
        out.push_str(&if edge_space {
            preserve(open)
        } else {
            open.to_string()
        });
        out.push_str(&raw);
        out.push_str(close);
        if !next.is_empty() {
            out.push_str(&format!("<{prefix}{next}/>"));
        }
    }
    out
}

/// `open` with `xml:space="preserve"`: an existing `xml:space` value is replaced, not duplicated.
fn preserve(open: &str) -> String {
    let Some(i) = open.find("xml:space") else {
        return format!("{} xml:space=\"preserve\">", &open[..open.len() - 1]);
    };
    let rest = &open[i..];
    let q = rest.find(['"', '\'']).unwrap_or(0);
    let len = rest[q + 1..].find(&rest[q..q + 1]).unwrap_or(0);
    format!(
        "{}{}preserve{}",
        &open[..i],
        &rest[..=q],
        &rest[q + 1 + len..]
    )
}
