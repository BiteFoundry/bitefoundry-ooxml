//! WordprocessingML reader: resolves the main part through `_rels/.rels`, then reads styles, the
//! `<w:body>` tree (paragraphs, tables, revisions, bookmarks, comment anchors) and comments.

use crate::types::{
    BodyBlock, CommentItem, DocOutline, DocTarget, DocxError, GetContent, HeadingItem,
    InlineSegment, ParagraphData, RevisionItem, RevisionKind, TableCellData, TableData,
    TableRowData,
};
use crate::DocxDocument;
use bitefoundry_opc::{parse_relationships, rels_path_for, resolve_rel_target, OpcPackage};
use quick_xml::events::{BytesRef, BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use quick_xml::XmlVersion;
use std::collections::{HashMap, HashSet};
use std::fmt::Display;
use std::path::PathBuf;

const WML_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const MC_NS: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

pub(crate) fn load_document(
    package: OpcPackage,
    source_path: Option<PathBuf>,
) -> Result<DocxDocument, DocxError> {
    let main_part = related_part(&package, "", "/officeDocument")?.ok_or_else(|| {
        xml_err(
            &rels_path_for(""),
            "no internal officeDocument relationship",
        )
    })?;
    let styles = match related_part(&package, &main_part, "/styles")? {
        Some(part) => parse_styles(&part, &package.read_part_xml_utf8(&part)?)?,
        None => Styles::new(),
    };
    let mut body = parse_body(
        &main_part,
        &package.read_part_xml_utf8(&main_part)?,
        &styles,
    )?;
    let comments = match related_part(&package, &main_part, "/comments")? {
        Some(part) => parse_comments(&part, &package.read_part_xml_utf8(&part)?, &body)?,
        None => Vec::new(),
    };

    let blocks = body.stack.pop().map(|b| b.1).unwrap_or_default();
    let (mut headings, mut paragraph_count) = (Vec::new(), 0);
    visit(&blocks, &mut |p| {
        paragraph_count += 1;
        if let Some(level) = p.heading_level {
            let (path, style, text) = (p.path.clone(), p.style.clone(), p.text.clone());
            headings.push(HeadingItem {
                path,
                level,
                style,
                text,
            });
        }
    });
    let count = |table: bool| {
        let is_table = |b: &BodyBlock| matches!(b, BodyBlock::Table(_));
        blocks.iter().filter(|b| is_table(b) == table).count()
    };
    let outline = DocOutline {
        headings,
        paragraph_count,
        body_paragraph_count: count(false),
        table_count: count(true),
        revision_count: body.revisions.len(),
        comment_count: comments.len(),
        digitally_signed: package.is_digitally_signed()?.is_some(),
    };
    Ok(DocxDocument {
        package,
        source_path,
        main_part,
        outline,
        blocks,
        revisions: body.revisions,
        comments,
    })
}

pub(crate) fn get_target(
    blocks: &[BodyBlock],
    target: &DocTarget,
) -> Result<GetContent, DocxError> {
    if *target == DocTarget::Body {
        let blocks = blocks.to_vec();
        return Ok(GetContent::Body { blocks });
    }
    let path = target.to_path_string();
    find(blocks, &path).ok_or(DocxError::TargetNotFound(path))
}

fn find(blocks: &[BodyBlock], path: &str) -> Option<GetContent> {
    for block in blocks {
        match block {
            BodyBlock::Paragraph(p) if p.path == path => {
                return Some(GetContent::Paragraph(p.clone()))
            }
            BodyBlock::Table(t) if t.path == path => return Some(GetContent::Table(t.clone())),
            BodyBlock::Table(t) if path.starts_with(&format!("{}/", t.path)) => {
                for cell in t.rows.iter().flat_map(|r| &r.cells) {
                    if cell.path == path {
                        return Some(GetContent::Cell(cell.clone()));
                    }
                    if let Some(found) = find(&cell.blocks, path) {
                        return Some(found);
                    }
                }
            }
            _ => {}
        }
    }
    None
}

fn visit(blocks: &[BodyBlock], f: &mut impl FnMut(&ParagraphData)) {
    for block in blocks {
        match block {
            BodyBlock::Paragraph(p) => f(p),
            BodyBlock::Table(t) => t
                .rows
                .iter()
                .flat_map(|r| &r.cells)
                .for_each(|c| visit(&c.blocks, f)),
        }
    }
}

/// The internal relationship of `source` whose type ends with `type_suffix`, resolved to a part.
fn related_part(
    package: &OpcPackage,
    source: &str,
    type_suffix: &str,
) -> Result<Option<String>, DocxError> {
    let rels_part = rels_path_for(source);
    if !package.has_part(&rels_part) {
        return Ok(None);
    }
    let rels = parse_relationships(&rels_part, &package.read_part(&rels_part)?)?;
    let external = |mode: &Option<String>| {
        mode.as_deref()
            .is_some_and(|m| m.eq_ignore_ascii_case("External"))
    };
    let rel = rels
        .iter()
        .find(|r| r.rel_type.ends_with(type_suffix) && !external(&r.target_mode));
    Ok(rel
        .map(|r| resolve_rel_target(source, &r.target))
        .transpose()?)
}

// ---- shared XML helpers (also used by `fill`) ----

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Ns {
    W,
    Mc,
    Other,
}

pub(crate) fn xml_reader(xml: &str) -> NsReader<&[u8]> {
    let mut reader = NsReader::from_str(xml);
    reader.config_mut().trim_text(false);
    reader.config_mut().expand_empty_elements = false;
    reader
}

/// Next event with its element namespace reduced to [`Ns`].
pub(crate) fn next<'i>(
    reader: &mut NsReader<&'i [u8]>,
    part: &str,
) -> Result<(Ns, Event<'i>), DocxError> {
    let (ns, event) = reader.read_resolved_event().map_err(|e| xml_err(part, e))?;
    let ns = match ns {
        ResolveResult::Bound(Namespace(WML_NS)) => Ns::W,
        ResolveResult::Bound(Namespace(MC_NS)) => Ns::Mc,
        _ => Ns::Other,
    };
    Ok((ns, event))
}

/// Unescaped value of the attribute with local name `local`.
pub(crate) fn attr(e: &BytesStart, local: &str) -> Option<String> {
    let found = e
        .attributes()
        .flatten()
        .find(|a| a.key.local_name().as_ref() == local)?;
    Some(
        found
            .normalized_value(XmlVersion::Implicit1_0)
            .ok()?
            .into_owned(),
    )
}

/// The character an `&...;` reference stands for (OOXML forbids DTDs, so only the predefined ones).
pub(crate) fn decode_ref(r: &BytesRef, part: &str) -> Result<char, DocxError> {
    let named = match &**r {
        "amp" => Some('&'),
        "lt" => Some('<'),
        "gt" => Some('>'),
        "quot" => Some('"'),
        "apos" => Some('\''),
        _ => r.resolve_char_ref().ok().flatten(),
    };
    named.ok_or_else(|| xml_err(part, format!("unknown entity reference &{};", &**r)))
}

pub(crate) fn xml_err(part: &str, message: impl Display) -> DocxError {
    let (part, message) = (part.to_string(), message.to_string());
    DocxError::Xml { part, message }
}

/// Structural change reported by [`Tracker`].
pub(crate) enum Mark {
    None,
    Para(String),
    ParaEnd,
    Table(String),
    TableEnd,
    Row,
    Cell(String),
    CellEnd,
}

/// Follows `body -> p | tbl -> tr -> tc -> p | tbl`, counting only direct same-kind children, so
/// paragraphs nested in text boxes, `mc:AlternateContent`, drawings or block wrappers never count.
#[derive(Default)]
pub(crate) struct Tracker {
    pub(crate) depth: usize,
    frames: Vec<Frame>,
    para: Option<usize>,
}

struct Frame {
    kind: &'static str,
    depth: usize,
    path: String,
    counts: [usize; 4],
}

impl Tracker {
    /// Call for every start (and empty) element.
    pub(crate) fn open(&mut self, ns: Ns, local: &str) -> Mark {
        self.depth += 1;
        let depth = self.depth;
        if ns != Ns::W {
            return Mark::None;
        }
        let Some(top) = self.frames.last_mut() else {
            if local == "body" {
                self.push("body", depth, "/body".into());
            }
            return Mark::None;
        };
        let slot = match (top.kind, local) {
            _ if top.depth + 1 != depth => return Mark::None,
            ("body" | "tc", "p") => 0,
            ("body" | "tc", "tbl") => 1,
            ("tbl", "tr") => 2,
            ("tr", "tc") => 3,
            _ => return Mark::None,
        };
        top.counts[slot] += 1;
        let path = format!("{}/{local}[{}]", top.path, top.counts[slot]);
        match slot {
            0 => {
                self.para = Some(depth);
                Mark::Para(path)
            }
            1 => {
                self.push("tbl", depth, path.clone());
                Mark::Table(path)
            }
            2 => {
                self.push("tr", depth, path);
                Mark::Row
            }
            _ => {
                self.push("tc", depth, path.clone());
                Mark::Cell(path)
            }
        }
    }

    /// Call for every end element, and right after `open` for an empty element.
    pub(crate) fn close(&mut self) -> Mark {
        let depth = self.depth;
        self.depth -= 1;
        if self.para == Some(depth) {
            self.para = None;
            return Mark::ParaEnd;
        }
        match self.frames.pop_if(|f| f.depth == depth).map(|f| f.kind) {
            Some("tbl") => Mark::TableEnd,
            Some("tc") => Mark::CellEnd,
            _ => Mark::None,
        }
    }

    fn push(&mut self, kind: &'static str, depth: usize, path: String) {
        let counts = [0; 4];
        self.frames.push(Frame {
            kind,
            depth,
            path,
            counts,
        });
    }
}

// ---- styles ----

#[derive(Default)]
struct StyleDef {
    name: Option<String>,
    based_on: Option<String>,
    outline: Option<u8>,
}

type Styles = HashMap<String, StyleDef>;

fn parse_styles(part: &str, xml: &str) -> Result<Styles, DocxError> {
    let (mut reader, mut styles) = (xml_reader(xml), Styles::new());
    let mut current: Option<(String, StyleDef)> = None;
    loop {
        match next(&mut reader, part)? {
            (Ns::W, Event::Start(e) | Event::Empty(e)) => {
                let local = e.local_name();
                if local.as_ref() == "style" && attr(&e, "type").as_deref() == Some("paragraph") {
                    current = Some((attr(&e, "styleId").unwrap_or_default(), StyleDef::default()));
                }
                let Some((_, def)) = current.as_mut() else {
                    continue;
                };
                match local.as_ref() {
                    "name" => def.name = attr(&e, "val"),
                    "basedOn" => def.based_on = attr(&e, "val"),
                    "outlineLvl" => def.outline = attr(&e, "val").and_then(|v| v.parse().ok()),
                    _ => {}
                }
            }
            (Ns::W, Event::End(e)) if e.local_name().as_ref() == "style" => {
                styles.extend(current.take());
            }
            (_, Event::Eof) => return Ok(styles),
            _ => {}
        }
    }
}

/// `outlineLvl` 0..=8 is heading level 1..=9; 9 (or anything else) is body text.
fn outline_level(n: u8) -> Option<u8> {
    (n <= 8).then_some(n + 1)
}

/// Outline level from the `basedOn` chain, else a `Heading1`..`Heading9` / `heading 1` id or name.
fn style_level(styles: &Styles, id: &str) -> Option<u8> {
    let (mut seen, mut cur) = (HashSet::new(), Some(id));
    while let Some(def) = cur.filter(|s| seen.insert(*s)).and_then(|s| styles.get(s)) {
        if let Some(n) = def.outline {
            return outline_level(n);
        }
        cur = def.based_on.as_deref();
    }
    let name = styles.get(id).and_then(|d| d.name.as_deref());
    [Some(id), name].into_iter().flatten().find_map(|s| {
        let n: u8 = s
            .to_ascii_lowercase()
            .replace(' ', "")
            .strip_prefix("heading")?
            .parse()
            .ok()?;
        (1..=9).contains(&n).then_some(n)
    })
}

// ---- body ----

/// An open `<w:ins>` / `<w:del>` / `<w:moveFrom>` / `<w:moveTo>` inside a paragraph.
struct Wrap {
    depth: usize,
    deleted: bool,
    id: String,
    author: Option<String>,
    date: Option<String>,
    rev: Option<usize>,
}

impl Wrap {
    fn new(e: &BytesStart, depth: usize, deleted: bool) -> Self {
        let (id, author, date) = (
            attr(e, "id").unwrap_or_default(),
            attr(e, "author"),
            attr(e, "date"),
        );
        Wrap {
            depth,
            deleted,
            id,
            author,
            date,
            rev: None,
        }
    }

    fn item(&self, kind: RevisionKind, path: &str, text: &str) -> RevisionItem {
        let (id, author, date) = (self.id.clone(), self.author.clone(), self.date.clone());
        let (path, text) = (path.to_string(), text.to_string());
        RevisionItem {
            id,
            kind,
            author,
            date,
            path,
            text,
        }
    }
}

struct Para {
    data: ParagraphData,
    outline: Option<u8>,
    /// bold, italic, underline, strike of the current run
    fmt: [bool; 4],
    wraps: Vec<Wrap>,
    /// open `<w:t>` / `<w:delText>`: depth, is `delText`, decoded text so far
    buf: Option<(usize, bool, String)>,
}

impl Para {
    fn new(path: String) -> Self {
        let data = ParagraphData {
            path,
            style: None,
            heading_level: None,
            text: String::new(),
            segments: Vec::new(),
            bookmark_names: Vec::new(),
            comment_ids: Vec::new(),
        };
        Para {
            data,
            outline: None,
            fmt: [false; 4],
            wraps: Vec::new(),
            buf: None,
        }
    }

    fn deleted(&self) -> bool {
        self.wraps.last().is_some_and(|w| w.deleted)
    }

    fn inline(&mut self, segment: InlineSegment, ch: char) {
        if !self.deleted() {
            self.data.text.push(ch);
            self.data.segments.push(segment);
        }
    }

    fn flush(&mut self, revisions: &mut [RevisionItem]) {
        let Some((_, del_text, text)) = self.buf.take().filter(|b| !b.2.is_empty()) else {
            return;
        };
        let deleted = del_text || self.deleted();
        let segment = match self.wraps.last() {
            Some(w) => {
                if let Some(i) = w.rev {
                    revisions[i].text.push_str(&text);
                }
                let (id, author, date, text) =
                    (w.id.clone(), w.author.clone(), w.date.clone(), text.clone());
                if deleted {
                    InlineSegment::Deleted {
                        id,
                        author,
                        date,
                        text,
                    }
                } else {
                    InlineSegment::Inserted {
                        id,
                        author,
                        date,
                        text,
                    }
                }
            }
            None if deleted => return,
            None => {
                let [bold, italic, underline, strike] = self.fmt;
                InlineSegment::Text {
                    text: text.clone(),
                    bold,
                    italic,
                    underline,
                    strike,
                }
            }
        };
        if !deleted {
            self.data.text.push_str(&text);
        }
        self.data.segments.push(segment);
    }
}

#[derive(Default)]
struct BodyWalk {
    tracker: Tracker,
    /// WML local names of open elements (`""` for other namespaces)
    names: Vec<String>,
    /// open block containers: `/body`, then each open `<w:tc>`
    stack: Vec<(String, Vec<BodyBlock>)>,
    tables: Vec<TableData>,
    para: Option<Para>,
    revisions: Vec<RevisionItem>,
    range_anchor: HashMap<String, String>,
    ref_anchor: HashMap<String, String>,
}

fn parse_body(part: &str, xml: &str, styles: &Styles) -> Result<BodyWalk, DocxError> {
    let mut reader = xml_reader(xml);
    let mut walk = BodyWalk {
        stack: vec![("/body".into(), Vec::new())],
        ..BodyWalk::default()
    };
    let mut root = false;
    loop {
        let (ns, event) = next(&mut reader, part)?;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let local = e.local_name();
                let local = local.as_ref();
                if !std::mem::replace(&mut root, true) && (ns, local) != (Ns::W, "document") {
                    return Err(xml_err(
                        part,
                        "root element is not a WordprocessingML <w:document>",
                    ));
                }
                let mark = walk.tracker.open(ns, local);
                walk.mark(mark, styles);
                if walk.para.is_some() && is_opaque(ns, local) {
                    if matches!(event, Event::Start(_)) {
                        reader
                            .read_to_end(e.name())
                            .map_err(|err| xml_err(part, err))?;
                    }
                    walk.tracker.close();
                    continue;
                }
                walk.para_start(ns, local, e);
                walk.names.push(if ns == Ns::W {
                    local.to_string()
                } else {
                    String::new()
                });
                if matches!(event, Event::Empty(_)) {
                    walk.end(styles);
                }
            }
            Event::End(_) => walk.end(styles),
            Event::Text(t) => walk.text(&t.xml10_content()),
            Event::CData(t) => walk.text(&t.xml10_content()),
            Event::GeneralRef(r) => walk.text(decode_ref(r, part)?.encode_utf8(&mut [0; 4])),
            Event::Eof if root => return Ok(walk),
            Event::Eof => return Err(xml_err(part, "no root element")),
            _ => {}
        }
    }
}

/// Containers whose inner paragraphs and text are not part of the enclosing paragraph.
fn is_opaque(ns: Ns, local: &str) -> bool {
    matches!(
        (ns, local),
        (Ns::W, "txbxContent" | "drawing" | "pict") | (Ns::Mc, "AlternateContent")
    )
}

impl BodyWalk {
    fn mark(&mut self, mark: Mark, styles: &Styles) {
        match mark {
            Mark::Para(path) => self.para = Some(Para::new(path)),
            Mark::ParaEnd => {
                if let Some(mut p) = self.para.take() {
                    p.data.heading_level = match p.outline {
                        Some(n) => outline_level(n),
                        None => p.data.style.as_deref().and_then(|s| style_level(styles, s)),
                    };
                    self.push(BodyBlock::Paragraph(p.data));
                }
            }
            Mark::Table(path) => self.tables.push(TableData {
                path,
                rows: Vec::new(),
            }),
            Mark::Row => {
                if let Some(t) = self.tables.last_mut() {
                    t.rows.push(TableRowData { cells: Vec::new() });
                }
            }
            Mark::Cell(path) => self.stack.push((path, Vec::new())),
            Mark::CellEnd => {
                let row = self.tables.last_mut().and_then(|t| t.rows.last_mut());
                if let (Some((path, blocks)), Some(row)) = (self.stack.pop(), row) {
                    row.cells.push(TableCellData { path, blocks });
                }
            }
            Mark::TableEnd => {
                if let Some(t) = self.tables.pop() {
                    self.push(BodyBlock::Table(t));
                }
            }
            Mark::None => {}
        }
    }

    fn push(&mut self, block: BodyBlock) {
        if let Some((_, blocks)) = self.stack.last_mut() {
            blocks.push(block);
        }
    }

    fn para_start(&mut self, ns: Ns, local: &str, e: &BytesStart) {
        let Some(p) = self.para.as_mut().filter(|_| ns == Ns::W) else {
            return;
        };
        let up = |k: usize| {
            self.names
                .len()
                .checked_sub(k)
                .map_or("", |i| self.names[i].as_str())
        };
        let (parent, grand, depth) = (up(1), up(2), self.tracker.depth);
        match local {
            "pStyle" if (parent, grand) == ("pPr", "p") => p.data.style = attr(e, "val"),
            "outlineLvl" if (parent, grand) == ("pPr", "p") => {
                p.outline = attr(e, "val").and_then(|v| v.parse().ok());
            }
            "del" if (parent, grand) == ("rPr", "pPr") => {
                let kind = RevisionKind::ParagraphMarkDelete;
                self.revisions
                    .push(Wrap::new(e, depth, true).item(kind, &p.data.path, "¶"));
            }
            "r" => p.fmt = [false; 4],
            "b" | "i" | "u" | "strike" | "dstrike" if (parent, grand) == ("rPr", "r") => {
                let off = |v: String| matches!(v.as_str(), "0" | "false" | "off" | "none");
                let on = attr(e, "val").is_none_or(|v| !off(v));
                p.fmt[["b", "i", "u"]
                    .iter()
                    .position(|n| *n == local)
                    .unwrap_or(3)] = on;
            }
            "ins" | "del" | "moveFrom" | "moveTo" if !matches!(parent, "rPr" | "numPr") => {
                let mut wrap = Wrap::new(e, depth, matches!(local, "del" | "moveFrom"));
                if matches!(local, "ins" | "del") {
                    let kind = if local == "ins" {
                        RevisionKind::Insert
                    } else {
                        RevisionKind::Delete
                    };
                    self.revisions.push(wrap.item(kind, &p.data.path, ""));
                    wrap.rev = Some(self.revisions.len() - 1);
                }
                p.wraps.push(wrap);
            }
            "t" | "delText" if parent == "r" => {
                p.buf = Some((depth, local == "delText", String::new()))
            }
            "tab" if parent == "r" => p.inline(InlineSegment::Tab, '\t'),
            "br" | "cr" if parent == "r" => p.inline(InlineSegment::LineBreak, '\n'),
            "bookmarkStart" => p.data.bookmark_names.extend(attr(e, "name")),
            "commentRangeStart" | "commentReference" => {
                let Some(id) = attr(e, "id") else { return };
                let anchors = match local {
                    "commentRangeStart" => &mut self.range_anchor,
                    _ => &mut self.ref_anchor,
                };
                anchors
                    .entry(id.clone())
                    .or_insert_with(|| p.data.path.clone());
                if !p.data.comment_ids.contains(&id) {
                    p.data.comment_ids.push(id);
                }
            }
            _ => {}
        }
    }

    fn end(&mut self, styles: &Styles) {
        let depth = self.tracker.depth;
        self.names.pop();
        if let Some(p) = self.para.as_mut() {
            if p.buf.as_ref().is_some_and(|b| b.0 == depth) {
                p.flush(&mut self.revisions);
            }
            p.wraps.pop_if(|w| w.depth == depth);
        }
        let mark = self.tracker.close();
        self.mark(mark, styles);
    }

    fn text(&mut self, s: &str) {
        if let Some((_, _, buf)) = self.para.as_mut().and_then(|p| p.buf.as_mut()) {
            buf.push_str(s);
        }
    }
}

// ---- comments ----

fn parse_comments(part: &str, xml: &str, body: &BodyWalk) -> Result<Vec<CommentItem>, DocxError> {
    let (mut reader, mut comments) = (xml_reader(xml), Vec::<CommentItem>::new());
    let (mut in_text, mut paragraphs) = (false, 0);
    loop {
        let (ns, event) = next(&mut reader, part)?;
        let comment = comments.last_mut();
        match (&event, comment) {
            (Event::Start(e) | Event::Empty(e), comment) if ns == Ns::W => {
                match e.local_name().as_ref() {
                    "comment" => {
                        let id = attr(e, "id").unwrap_or_default();
                        let anchor = body
                            .range_anchor
                            .get(&id)
                            .or_else(|| body.ref_anchor.get(&id));
                        comments.push(CommentItem {
                            anchor_path: anchor.cloned(),
                            author: attr(e, "author"),
                            date: attr(e, "date"),
                            initials: attr(e, "initials"),
                            text: String::new(),
                            id,
                        });
                        paragraphs = 0;
                    }
                    "p" => {
                        if let Some(c) = comment.filter(|_| paragraphs > 0) {
                            c.text.push('\n');
                        }
                        paragraphs += 1;
                    }
                    "t" => in_text = matches!(event, Event::Start(_)),
                    _ => {}
                }
            }
            (Event::End(e), _) if ns == Ns::W && e.local_name().as_ref() == "t" => in_text = false,
            (Event::Text(t), Some(c)) if in_text => c.text.push_str(&t.xml10_content()),
            (Event::CData(t), Some(c)) if in_text => c.text.push_str(&t.xml10_content()),
            (Event::GeneralRef(r), Some(c)) if in_text => c.text.push(decode_ref(r, part)?),
            (Event::Eof, _) => return Ok(comments),
            _ => {}
        }
    }
}
