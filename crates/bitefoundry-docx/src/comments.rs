//! Comments (`word/comments.xml` + `word/commentsExtended.xml`, with Word 365's
//! `word/commentsIds.xml` + `word/commentsExtensible.xml`) reader and surgical writer supporting
//! add, edit, reply threading, resolve/reopen, and delete.

use crate::edit::{canonical, invalid, replace_xml_attr, scan, splice, Batch};
use crate::reader::{attr, decode_ref, is_opaque, next, related_part, xml_err, xml_reader, Ns};
use crate::types::{CommentItem, DocxError};
use bitefoundry_opc::{resolve_rel_target, strip_utf8_bom, xml_escape_text, OpcPackage};
use quick_xml::escape::escape;
use quick_xml::events::{BytesStart, Event};
use std::collections::hash_map::RandomState;
use std::collections::HashMap;
use std::hash::BuildHasher;
use std::ops::Range;

const W14: &str = r#" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
const WML_TYPE: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml";

/// A comments part this module creates: file name next to the main part, relationship type,
/// content type and empty root.
struct Kind {
    file: &'static str,
    rel: &'static str,
    ct: &'static str,
    root: &'static str,
}

const COMMENTS: Kind = Kind {
    file: "comments.xml",
    rel: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments",
    ct: "comments+xml",
    root: r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"></w:comments>"#,
};
const EXTENDED: Kind = Kind {
    file: "commentsExtended.xml",
    rel: "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
    ct: "commentsExtended+xml",
    root: r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15"></w15:commentsEx>"#,
};
const IDS: Kind = Kind {
    file: "commentsIds.xml",
    rel: "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
    ct: "commentsIds+xml",
    root: r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w16cid:commentsIds xmlns:w16cid="http://schemas.microsoft.com/office/word/2016/wordml/cid"></w16cid:commentsIds>"#,
};
const EXTENSIBLE: Kind = Kind {
    file: "commentsExtensible.xml",
    rel: "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible",
    ct: "commentsExtensible+xml",
    root: r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w16cex:commentsExtensible xmlns:w16cex="http://schemas.microsoft.com/office/word/2018/wordml/cex"></w16cex:commentsExtensible>"#,
};

/// `range_start` / `range_end`: by comment id, the paragraph path and character offset of its
/// range markers; `ref_anchor`: the paragraph of its reference.
pub(crate) fn parse_comments_full(
    package: &OpcPackage,
    main_part: &str,
    body_xml: &str,
    range_start: &HashMap<String, (String, usize)>,
    range_end: &HashMap<String, (String, usize)>,
    ref_anchor: &HashMap<String, String>,
) -> Result<Vec<CommentItem>, DocxError> {
    let Some(part) = related_part(package, main_part, "/comments")? else {
        return Ok(Vec::new());
    };
    let xml = package.read_part_xml_utf8(&part)?;
    let (mut reader, mut comments) = (xml_reader(&xml), Vec::<CommentItem>::new());
    let (mut in_text, mut paragraphs) = (false, 0);
    // `w14:paraId` of each comment's last paragraph
    let mut pids = Vec::<Option<String>>::new();
    loop {
        let (ns, event) = next(&mut reader, &part)?;
        let comment = comments.last_mut();
        match (&event, comment) {
            (Event::Start(e) | Event::Empty(e), comment) if ns == Ns::W => {
                match e.local_name().as_ref() {
                    "comment" => {
                        let id = attr(e, "id").unwrap_or_default();
                        let (from, to) = (range_start.get(&id), range_end.get(&id));
                        let anchor = from.map(|a| &a.0).or_else(|| ref_anchor.get(&id));
                        comments.push(CommentItem {
                            anchor_path: anchor.cloned(),
                            start_char: from.map(|a| a.1),
                            end_path: to.map(|a| a.0.clone()),
                            end_char: to.map(|a| a.1),
                            para_id: None,
                            durable_id: None,
                            author: attr(e, "author"),
                            date: attr(e, "date"),
                            initials: attr(e, "initials"),
                            text: String::new(),
                            id,
                            parent_id: None,
                            resolved: false,
                            quoted_text: None,
                        });
                        paragraphs = 0;
                        pids.push(None);
                    }
                    "p" => {
                        if let Some(pid) = pids.last_mut() {
                            *pid = attr(e, "paraId");
                        }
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
            (Event::GeneralRef(r), Some(c)) if in_text => c.text.push(decode_ref(r, &part)?),
            (Event::Eof, _) => break,
            _ => {}
        }
    }
    // the part the main part relates to as `kind`, or its sibling of that name
    let linked = |kind: &Kind| -> Result<Option<String>, DocxError> {
        let sibling = match main_part.rsplit_once('/') {
            Some((dir, _)) => format!("{dir}/{}", kind.file),
            None => kind.file.to_string(),
        };
        let suffix = format!("/{}", kind.file.trim_end_matches(".xml"));
        let related = related_part(package, main_part, &suffix)?;
        Ok(related.or_else(|| package.has_part(&sibling).then_some(sibling)))
    };
    let owner = |pid: Option<&str>| pids.iter().position(|p| p.is_some() && p.as_deref() == pid);
    if let Some(part) = linked(&EXTENDED)? {
        for ex in elements(&package.read_part_xml_utf8(&part)?, &part, &["commentEx"])? {
            let Some(i) = owner(ex.get("paraId")) else {
                continue;
            };
            let parent = owner(ex.get("paraIdParent")).map(|j| comments[j].id.clone());
            comments[i].resolved = is_done(&ex);
            comments[i].parent_id = parent;
        }
    }
    if let Some(part) = linked(&IDS)? {
        for entry in elements(&package.read_part_xml_utf8(&part)?, &part, &["commentId"])? {
            if let Some(i) = owner(entry.get("paraId")) {
                comments[i].durable_id = entry.get("durableId").map(str::to_string);
            }
        }
    }
    let mut quoted = quoted_text(body_xml, main_part)?;
    for (c, pid) in comments.iter_mut().zip(pids) {
        c.quoted_text = quoted.remove(&c.id).filter(|q| !q.is_empty());
        c.para_id = pid;
    }
    Ok(comments)
}

// ---- shared scanning ----

/// An element found by [`elements`]: local name, the attributes comments are keyed by, its start
/// tag and its whole span.
struct El {
    name: String,
    attrs: Vec<(&'static str, String)>,
    open: Range<usize>,
    span: Range<usize>,
}

impl El {
    fn get(&self, key: &str) -> Option<&str> {
        let found = self.attrs.iter().find(|a| a.0 == key);
        found.map(|a| a.1.as_str())
    }

    fn holds(&self, other: &El) -> bool {
        self.span.start <= other.span.start && other.span.end <= self.span.end
    }
}

fn is_done(ex: &El) -> bool {
    matches!(ex.get("done"), Some("1" | "true" | "on"))
}

/// Every element of `xml` whose local name is in `names`, in document order.
fn elements(xml: &str, part: &str, names: &[&str]) -> Result<Vec<El>, DocxError> {
    const KEYS: [&str; 5] = ["id", "paraId", "paraIdParent", "done", "durableId"];
    let (mut reader, mut out, mut open) = (xml_reader(xml), Vec::<El>::new(), Vec::new());
    loop {
        let start = reader.buffer_position() as usize;
        let (_, event) = next(&mut reader, part)?;
        let span = start..reader.buffer_position() as usize;
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let name = e.local_name().as_ref().to_string();
                let hit = names.contains(&name.as_str());
                if matches!(event, Event::Start(_)) {
                    open.push(hit.then_some(out.len()));
                }
                if hit {
                    let attrs = KEYS.iter().filter_map(|k| Some((*k, attr(e, k)?)));
                    let (attrs, open) = (attrs.collect(), span.clone());
                    out.push(El {
                        name,
                        attrs,
                        open,
                        span,
                    });
                }
            }
            Event::End(_) => {
                if let Some(Some(i)) = open.pop() {
                    out[i].span.end = span.end;
                }
            }
            Event::Eof => return Ok(out),
            _ => {}
        }
    }
}

/// Which text is accepted and visible, by the rule the paragraph editor counts characters with:
/// run children outside deletions and outside text boxes, drawings and alternate content.
#[derive(Default)]
struct Visible {
    names: Vec<String>,
    hidden: Vec<usize>,
    opaque: Option<usize>,
    /// inside a visible `<w:t>`
    text: bool,
}

impl Visible {
    /// Opens an element: its WML local name (empty for other namespaces) and the character a
    /// visible `<w:tab/>`, `<w:br/>` or `<w:sym/>` stands for in the reader's paragraph text
    /// (a page break and a symbol the tables do not know stand for none).
    fn open(&mut self, ns: Ns, e: &BytesStart, empty: bool) -> (String, Option<char>) {
        let raw = e.local_name();
        let local = if ns == Ns::W { raw.as_ref() } else { "" }.to_string();
        let parent = self.names.last().map_or("", String::as_str);
        let shown = parent == "r" && self.hidden.is_empty() && self.opaque.is_none();
        let ch = match local.as_str() {
            "tab" if shown => Some('\t'),
            "br" if shown && attr(e, "type").as_deref() == Some("page") => None,
            "br" | "cr" if shown => Some('\n'),
            "sym" if shown => {
                let (font, code) = (attr(e, "font"), attr(e, "char"));
                crate::symbols::map_sym(&font.unwrap_or_default(), &code.unwrap_or_default())
            }
            _ => None,
        };
        if !empty {
            let depth = self.names.len();
            if matches!(local.as_str(), "del" | "moveFrom") && !matches!(parent, "rPr" | "numPr") {
                self.hidden.push(depth);
            }
            if self.opaque.is_none() && is_opaque(ns, raw.as_ref()) {
                self.opaque = Some(depth);
            }
            self.text = local == "t" && shown;
            self.names.push(local.clone());
        }
        (local, ch)
    }

    fn close(&mut self) -> String {
        let name = self.names.pop().unwrap_or_default();
        let depth = self.names.len();
        self.hidden.pop_if(|d| *d == depth);
        self.opaque.take_if(|d| *d == depth);
        self.text = false;
        name
    }
}

/// Visible text between each `<w:commentRangeStart>` and its `<w:commentRangeEnd>`, by comment
/// id; a paragraph that starts inside the range adds `\n`.
fn quoted_text(xml: &str, part: &str) -> Result<HashMap<String, String>, DocxError> {
    let (mut reader, mut seen) = (xml_reader(xml), Visible::default());
    let (mut open, mut done) = (Vec::<(String, String)>::new(), HashMap::new());
    loop {
        let (ns, event) = next(&mut reader, part)?;
        let put = |open: &mut Vec<(String, String)>, s: &str| {
            open.iter_mut().for_each(|(_, q)| q.push_str(s));
        };
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let (local, ch) = seen.open(ns, e, matches!(event, Event::Empty(_)));
                let id = || attr(e, "id").unwrap_or_default();
                match local.as_str() {
                    "commentRangeStart" => open.push((id(), String::new())),
                    "commentRangeEnd" => {
                        let id = id();
                        if let Some(i) = open.iter().position(|o| o.0 == id) {
                            done.insert(id, open.remove(i).1);
                        }
                    }
                    "p" if seen.opaque.is_none() => put(&mut open, "\n"),
                    _ => {
                        if let Some(c) = ch {
                            put(&mut open, c.encode_utf8(&mut [0; 4]));
                        }
                    }
                }
            }
            Event::End(_) => {
                seen.close();
            }
            Event::Text(t) if seen.text => put(&mut open, &t.xml10_content()),
            Event::CData(t) if seen.text => put(&mut open, &t.xml10_content()),
            Event::GeneralRef(r) if seen.text => {
                put(&mut open, decode_ref(r, part)?.encode_utf8(&mut [0; 4]));
            }
            Event::Eof => return Ok(done),
            _ => {}
        }
    }
}

// ---- comment parts ----

/// A comments part as the batch has it so far.
struct Part {
    name: String,
    xml: String,
    /// the part exists
    found: bool,
    /// the main part has a relationship to it
    related: bool,
}

/// The part the main part relates to as `file` (or its sibling of that name), empty when absent.
fn load(batch: &Batch<'_>, file: &str) -> Result<Part, DocxError> {
    let rels = batch.main_rels()?;
    let suffix = format!("/{}", file.trim_end_matches(".xml"));
    let rel = rels.iter().find(|r| r.rel_type.ends_with(&suffix));
    let name = match rel {
        Some(r) => resolve_rel_target(batch.main, &r.target)?,
        None => format!("{}{file}", batch.main_dir()),
    };
    let bytes = batch.read_part_pending(&name)?;
    let text = |b: &Vec<u8>| String::from_utf8(strip_utf8_bom(b).0.to_vec());
    let xml = bytes.as_ref().map(text).transpose();
    Ok(Part {
        xml: xml.map_err(|e| xml_err(&name, e))?.unwrap_or_default(),
        name,
        found: bytes.is_some(),
        related: rel.is_some(),
    })
}

/// [`load`] for a part this module may create: a missing one starts from its empty root.
fn open(batch: &Batch<'_>, kind: &Kind) -> Result<Part, DocxError> {
    let mut part = load(batch, kind.file)?;
    if !part.found {
        part.xml = kind.root.to_string();
    }
    Ok(part)
}

/// Stages `part` with its relationship and content type.
fn save(batch: &mut Batch<'_>, kind: &Kind, part: Part) -> Result<(), DocxError> {
    if !part.related {
        batch.ensure_main_rel(kind.rel, kind.file, false)?;
    }
    batch.ensure_override(&part.name, &format!("{WML_TYPE}.{}", kind.ct))?;
    batch.stage_part(part.name, part.xml.into_bytes());
    Ok(())
}

/// Length of `<name` in a start tag.
pub(crate) fn name_end(tag: &str) -> usize {
    let end = tag.find(|c: char| c.is_whitespace() || matches!(c, '/' | '>'));
    end.unwrap_or(tag.len())
}

/// The first element of `xml` named `local`.
fn root(xml: &str, part: &str, local: &str) -> Result<El, DocxError> {
    let found = elements(xml, part, &[local])?.into_iter().next();
    found.ok_or_else(|| xml_err(part, format!("no <{local}> element")))
}

/// Adds `child` as the last child of the `local` root element.
fn append(xml: &mut String, part: &str, local: &str, child: &str) -> Result<(), DocxError> {
    let root = root(xml, part, local)?;
    match xml[root.span.clone()].rfind("</") {
        Some(at) => xml.insert_str(root.span.start + at, child),
        None => {
            let tag = &xml[root.open.clone()];
            let (open, name) = (tag.trim_end_matches("/>"), &tag[1..name_end(tag)]);
            let whole = format!("{open}>{child}</{name}>");
            xml.replace_range(root.span, &whole);
        }
    }
    Ok(())
}

/// Each `<w:comment>` with its last `<w:p>`.
fn threads(xml: &str, part: &str) -> Result<Vec<(El, Option<El>)>, DocxError> {
    let mut out = Vec::<(El, Option<El>)>::new();
    for el in elements(xml, part, &["comment", "p"])? {
        match out.last_mut() {
            _ if el.name == "comment" => out.push((el, None)),
            Some((comment, last)) if comment.holds(&el) => *last = Some(el),
            _ => {}
        }
    }
    Ok(out)
}

fn not_found(id: &str) -> DocxError {
    DocxError::TargetNotFound(format!("comment {id}"))
}

/// An 8-digit `w14:paraId` neither part uses yet.
fn fresh_para_id(c: &Part, x: &Part) -> Result<String, DocxError> {
    let mut used = elements(&c.xml, &c.name, &["p"])?;
    used.extend(elements(&x.xml, &x.name, &["commentEx"])?);
    let used = used.iter().filter_map(|e| e.get("paraId"));
    let used: Vec<u32> = used
        .filter_map(|v| u32::from_str_radix(v, 16).ok())
        .collect();
    let max = used.iter().copied().max().unwrap_or(0);
    let id = match max {
        0x7FFF_FFFF.. => (1..).find(|n| !used.contains(n)).unwrap_or(1),
        _ => max + 1,
    };
    Ok(format!("{id:08X}"))
}

/// Declares the `w14` prefix on a `<w:comments>` root that does not have it.
fn bind_w14(c: &mut Part) -> Result<(), DocxError> {
    let open = root(&c.xml, &c.name, "comments")?.open;
    if !c.xml[open.clone()].contains("xmlns:w14=") {
        let at = open.start + name_end(&c.xml[open]);
        c.xml.insert_str(at, W14);
    }
    Ok(())
}

/// Writes the `<w15:commentEx>` of `pid`; a `None` parent or state keeps what is there.
fn set_ex(
    x: &mut Part,
    pid: &str,
    parent: Option<&str>,
    done: Option<bool>,
) -> Result<(), DocxError> {
    let all = elements(&x.xml, &x.name, &["commentEx"])?;
    let old = all.iter().find(|e| e.get("paraId") == Some(pid));
    let parent = parent.or(old.and_then(|e| e.get("paraIdParent")));
    let parent = parent.map_or(String::new(), |p| format!(r#" w15:paraIdParent="{p}""#));
    let done = u8::from(done.unwrap_or(old.is_some_and(is_done)));
    let new = format!(r#"<w15:commentEx w15:paraId="{pid}"{parent} w15:done="{done}"/>"#);
    match old {
        Some(e) => x.xml.replace_range(e.span.clone(), &new),
        None => append(&mut x.xml, &x.name, "commentsEx", &new)?,
    }
    Ok(())
}

/// The `w14:paraId` of comment `id` and its `<w15:commentEx>`, both created for a comment that
/// was written without them.
fn para_id(c: &mut Part, x: &mut Part, id: &str) -> Result<String, DocxError> {
    let all = threads(&c.xml, &c.name)?;
    let found = all
        .iter()
        .find(|(comment, _)| comment.get("id") == Some(id));
    let (_, last) = found.ok_or_else(|| not_found(id))?;
    let no_paragraph = || xml_err(&c.name, format!("comment {id} has no paragraph"));
    let last = last.as_ref().ok_or_else(no_paragraph)?;
    let pid = match last.get("paraId") {
        Some(pid) => pid.to_string(),
        None => {
            let pid = fresh_para_id(c, x)?;
            let at = last.open.start + name_end(&c.xml[last.open.clone()]);
            c.xml.insert_str(at, &format!(r#" w14:paraId="{pid}""#));
            bind_w14(c)?;
            pid
        }
    };
    set_ex(x, &pid, None, None)?;
    Ok(pid)
}

/// The first of `candidates`, cut to 31 bits, that is a `w16cid:durableId` (`1..=0x7FFFFFFE`)
/// outside `used`.
fn fresh_durable_id_with(used: &[u32], candidates: impl Iterator<Item = u32>) -> String {
    let mut ids = candidates.map(|n| n & 0x7FFF_FFFF);
    let id = ids.find(|n| (1..=0x7FFF_FFFE).contains(n) && !used.contains(n));
    format!("{:08X}", id.unwrap_or(1))
}

/// Gives the new comment whose last paragraph is `pid` its random durable id in
/// `commentsIds.xml` and its UTC date in `commentsExtensible.xml`.
fn add_durable(batch: &mut Batch<'_>, pid: &str) -> Result<(), DocxError> {
    let (mut ids, mut ext) = (open(batch, &IDS)?, open(batch, &EXTENSIBLE)?);
    let mut used = elements(&ids.xml, &ids.name, &["commentId"])?;
    used.extend(elements(&ext.xml, &ext.name, &["commentExtensible"])?);
    let used = used.iter().filter_map(|e| e.get("durableId"));
    let used: Vec<u32> = used
        .filter_map(|v| u32::from_str_radix(v, 16).ok())
        .collect();
    let seed = RandomState::new();
    let did = fresh_durable_id_with(&used, (0u64..).map(|i| seed.hash_one(i) as u32));
    let entry = format!(r#"<w16cid:commentId w16cid:paraId="{pid}" w16cid:durableId="{did}"/>"#);
    append(&mut ids.xml, &ids.name, "commentsIds", &entry)?;
    let entry = format!(
        r#"<w16cex:commentExtensible w16cex:durableId="{did}" w16cex:dateUtc="{}"/>"#,
        escape(batch.date.as_str())
    );
    append(&mut ext.xml, &ext.name, "commentsExtensible", &entry)?;
    save(batch, &IDS, ids)?;
    save(batch, &EXTENSIBLE, ext)
}

/// The paragraphs of a comment that says `text`, one per line; the last one carries `pid`.
fn body_xml(text: &str, pid: Option<&str>) -> String {
    let lines: Vec<&str> = text.split('\n').collect();
    let mut body = String::new();
    for (i, line) in lines.iter().enumerate() {
        let (line, mut attr) = (xml_escape_text(line), String::new());
        if let Some(pid) = pid.filter(|_| i + 1 == lines.len()) {
            attr = format!(r#" w14:paraId="{pid}""#);
        }
        body.push_str(&format!(
            r#"<w:p{attr}><w:r><w:t xml:space="preserve">{line}</w:t></w:r></w:p>"#
        ));
    }
    body
}

/// The start tag `tag` with its `local` attribute set to `value`; one it lacks is added as
/// `{prefix}:{local}`.
fn dated(
    tag: &str,
    part: &str,
    prefix: &str,
    local: &str,
    value: &str,
) -> Result<String, DocxError> {
    let has = match next(&mut xml_reader(tag), part)?.1 {
        Event::Start(e) | Event::Empty(e) => attr(&e, local).is_some(),
        _ => false,
    };
    // `replace_xml_attr` matches by local name and appends a name it does not find
    let name = match has {
        true => local.to_string(),
        false => format!("{prefix}:{local}"),
    };
    Ok(replace_xml_attr(tag, &name, &escape(value)))
}

/// Replaces the paragraphs of comment `id` with `text`. Its start tag and the `w14:paraId` of
/// its last paragraph stay, so `commentsExtended.xml` and `commentsIds.xml` still point at it.
/// A batch with a caller-given date also puts it on the comment and its `w16cex:dateUtc`.
pub(crate) fn apply_edit_comment(
    batch: &mut Batch<'_>,
    id: &str,
    text: &str,
) -> Result<(), DocxError> {
    let mut c = load(batch, COMMENTS.file)?;
    let all = threads(&c.xml, &c.name)?;
    let found = all
        .iter()
        .find(|(comment, _)| comment.get("id") == Some(id));
    let (comment, last) = found.ok_or_else(|| not_found(id))?;
    let pid = last.as_ref().and_then(|p| p.get("paraId"));
    let pid = pid.map(str::to_string);
    let mut tag = c.xml[comment.open.clone()].to_string();
    if batch.stamped {
        tag = dated(&tag, &c.name, "w", "date", &batch.date)?;
    }
    let (open, name) = (tag.trim_end_matches(['/', '>']), &tag[1..name_end(&tag)]);
    let whole = format!("{open}>{}</{name}>", body_xml(text, pid.as_deref()));
    c.xml.replace_range(comment.span.clone(), &whole);
    if pid.is_some() {
        bind_w14(&mut c)?;
    }
    batch.stage_part(c.name, c.xml.into_bytes());
    let Some(pid) = pid.filter(|_| batch.stamped) else {
        return Ok(());
    };
    let (ids, mut ext) = (load(batch, IDS.file)?, load(batch, EXTENSIBLE.file)?);
    let entries = elements(&ids.xml, &ids.name, &["commentId"])?;
    let entry = entries.iter().find(|e| e.get("paraId") == Some(&pid));
    let Some(did) = entry.and_then(|e| e.get("durableId")) else {
        return Ok(());
    };
    let entries = elements(&ext.xml, &ext.name, &["commentExtensible"])?;
    if let Some(e) = entries.iter().find(|e| e.get("durableId") == Some(did)) {
        let tag = dated(
            &ext.xml[e.open.clone()],
            &ext.name,
            "w16cex",
            "dateUtc",
            &batch.date,
        )?;
        ext.xml.replace_range(e.open.clone(), &tag);
        batch.stage_part(ext.name, ext.xml.into_bytes());
    }
    Ok(())
}

/// Appends a new comment by the batch author and returns its id and the `w14:paraId` of its last
/// paragraph; `parent` makes it a reply.
fn new_comment(
    batch: &Batch<'_>,
    (c, x): (&mut Part, &mut Part),
    doc: &str,
    text: &str,
    parent: Option<&str>,
) -> Result<(u64, String), DocxError> {
    const MARKS: [&str; 3] = ["commentRangeStart", "commentRangeEnd", "commentReference"];
    let mut ids = elements(&c.xml, &c.name, &["comment"])?;
    ids.extend(elements(doc, batch.main, &MARKS)?);
    let ids = ids.iter().filter_map(|e| e.get("id")?.parse::<u64>().ok());
    let id = ids.max().map_or(0, |max| max + 1);
    let pid = fresh_para_id(c, x)?;
    let body = body_xml(text, Some(&pid));
    let words = batch.author.split_whitespace();
    let initials: String = words
        .filter_map(|w| w.chars().next())
        .flat_map(char::to_uppercase)
        .collect();
    let comment = format!(
        r#"<w:comment w:id="{id}" w:author="{}" w:date="{}" w:initials="{}">{body}</w:comment>"#,
        escape(batch.author.as_str()),
        escape(batch.date.as_str()),
        escape(initials.as_str())
    );
    append(&mut c.xml, &c.name, "comments", &comment)?;
    bind_w14(c)?;
    set_ex(x, &pid, parent, Some(false))?;
    Ok((id, pid))
}

// ---- anchoring in the main part ----

/// One accepted visible character of a paragraph.
struct Ch {
    /// where the run can be cut right before it; `None` inside a CDATA section
    at: Option<usize>,
    /// start tag of its `<w:t>` when the cut falls inside that element's text
    text: Option<Range<usize>>,
    run: usize,
}

/// A `<w:r>`: its span, its `<w:rPr>` and the index of its first character.
struct RunAt {
    span: Range<usize>,
    rpr: Range<usize>,
    first: usize,
}

/// Only outer fields have legal insertion points. Missing edges are in other paragraphs.
struct Field {
    first: Option<usize>,
    last: Option<usize>,
    start: usize,
    end: usize,
    start_run: Option<usize>,
    end_run: Option<usize>,
    boundary: &'static str,
}

struct ParaChars {
    chars: Vec<Ch>,
    runs: Vec<RunAt>,
    fields: Vec<Field>,
}

/// The characters and runs of the paragraph at `span`.
fn para_chars(
    xml: &str,
    part: &str,
    span: &Range<usize>,
    initial_fld_depth: usize,
) -> Result<ParaChars, DocxError> {
    let mut depth = initial_fld_depth;
    let mut fields = Vec::new();
    if depth > 0 {
        fields.push(Field {
            first: None,
            last: None,
            start: span.start,
            end: 0,
            start_run: None,
            end_run: None,
            boundary: "<w:fldChar>",
        });
    }
    let (mut reader, mut seen) = (xml_reader(xml), Visible::default());
    let (mut chars, mut runs, mut open) = (Vec::new(), Vec::<RunAt>::new(), Vec::<usize>::new());
    // start tag of the open visible `<w:t>`, and whether its first character is still to come
    let mut text = (0..0, false);
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = next(&mut reader, part)?;
        let end = reader.buffer_position() as usize;
        if end <= span.start {
            continue;
        }
        if start >= span.end {
            return Ok(ParaChars {
                chars,
                runs,
                fields,
            });
        }
        let before = depth;
        let mut simple = false;
        match &event {
            Event::Start(e) | Event::Empty(e) if ns == Ns::W => {
                let name = e.local_name();
                simple = name.as_ref() == "fldSimple";
                if simple && matches!(event, Event::Start(_)) {
                    depth += 1;
                } else {
                    crate::fill::track_fld(ns, name.as_ref(), e, &mut depth);
                }
            }
            Event::End(e) if ns == Ns::W && e.local_name().as_ref() == "fldSimple" => {
                simple = true;
                depth = depth.saturating_sub(1);
            }
            _ => {}
        }
        let edge_run = if simple { None } else { open.last().copied() };
        if before == 0 && depth > 0 {
            fields.push(Field {
                first: Some(chars.len()),
                last: None,
                start,
                end: 0,
                start_run: edge_run,
                end_run: None,
                boundary: if simple {
                    "<w:fldSimple>"
                } else {
                    "<w:fldChar>"
                },
            });
        } else if before > 0 && depth == 0 {
            if let Some(field) = fields.last_mut() {
                field.last = Some(chars.len());
                field.end = end;
                field.end_run = edge_run;
            }
        } else if depth == 0
            && matches!(&event, Event::End(e) if ns == Ns::W && e.local_name().as_ref() == "fldChar")
        {
            // The end delimiter may be written as a pair of tags with content.
            if let Some(field) = fields
                .last_mut()
                .filter(|f| f.end_run == edge_run && f.last.is_some())
            {
                field.end = end;
            }
        }
        let run = open.last().copied().unwrap_or(0);
        // one character per item: its byte offset in this text node, when the node can be cut
        let mut put = |cuts: &mut dyn Iterator<Item = Option<usize>>| {
            for cut in cuts {
                let (at, inside) = match (text.1, cut) {
                    (true, _) => (Some(text.0.start), None),
                    (false, cut) => (cut.map(|i| start + i), cut.map(|_| text.0.clone())),
                };
                chars.push(Ch {
                    at,
                    text: inside,
                    run,
                });
                text.1 = false;
            }
        };
        match &event {
            Event::Start(e) | Event::Empty(e) => {
                let in_run = seen.names.last().is_some_and(|n| n == "r");
                let (local, ch) = seen.open(ns, e, matches!(event, Event::Empty(_)));
                match local.as_str() {
                    "r" if matches!(event, Event::Start(_)) => {
                        open.push(runs.len());
                        runs.push(RunAt {
                            span: start..end,
                            rpr: 0..0,
                            first: chars.len(),
                        });
                    }
                    "rPr" if in_run => runs[run].rpr = start..end,
                    "t" if seen.text => text = (start..end, true),
                    _ if ch.is_some() => chars.push(Ch {
                        at: Some(start),
                        text: None,
                        run,
                    }),
                    _ => {}
                }
            }
            Event::End(_) => match seen.close().as_str() {
                "r" => {
                    if let Some(i) = open.pop() {
                        runs[i].span.end = end;
                    }
                }
                "rPr" if seen.names.last().is_some_and(|n| n == "r") => runs[run].rpr.end = end,
                _ => {}
            },
            Event::Text(_) if seen.text => {
                put(&mut xml[start..end].char_indices().map(|c| Some(c.0)));
            }
            Event::CData(t) if seen.text => {
                let count = t.xml10_content().chars().count();
                put(&mut (0..count).map(|i| (i == 0).then_some(0)));
            }
            Event::GeneralRef(_) if seen.text => put(&mut [Some(0)].into_iter()),
            _ => {}
        }
    }
}

/// The splices that put `markers` right before character `at` of the paragraph at `span`
/// (`at == chars.len()` is the paragraph end), cutting a run in two when `at` is inside it.
fn place(
    xml: &str,
    span: &Range<usize>,
    para: &ParaChars,
    path: &str,
    offset: usize,
    at: usize,
    markers: &str,
) -> Result<Vec<(Range<usize>, String)>, DocxError> {
    let ParaChars {
        chars,
        runs,
        fields,
    } = para;
    for f in fields {
        if f.first.is_some_and(|n| at < n) || f.last.is_some_and(|n| at > n) {
            continue;
        }
        let first = f.first == Some(at);
        if !first && f.last != Some(at) {
            return Err(DocxError::TokenCrossesBoundary {
                token: String::new(),
                path: path.into(),
                byte_offset: offset.wrapping_add(f.start),
                boundary: f.boundary.into(),
            });
        }
        let (mut cut, idx) = if first {
            (f.start, f.start_run)
        } else {
            (f.end, f.end_run)
        };
        if let Some(i) = idx {
            let r = &runs[i];
            // A delimiter can share its run with text outside the field.
            if (first && r.first < at) || (!first && chars.get(at).is_some_and(|c| c.run == i)) {
                let props = &xml[r.rpr.clone()];
                return Ok(vec![(cut..cut, format!("</w:r>{markers}<w:r>{props}"))]);
            }
            cut = if first { r.span.start } else { r.span.end };
        }
        return Ok(vec![(cut..cut, markers.into())]);
    }
    let Some(ch) = chars.get(at) else {
        let raw = &xml[span.clone()];
        return Ok(vec![match raw.strip_suffix("/>") {
            Some(open) => (span.clone(), format!("{open}>{markers}</w:p>")),
            None => {
                let close = span.start + raw.rfind("</").unwrap_or(raw.len());
                (close..close, markers.to_string())
            }
        }]);
    };
    let run = &runs[ch.run];
    if run.first == at {
        return Ok(vec![(run.span.start..run.span.start, markers.to_string())]);
    }
    let Some(cut) = ch.at else {
        return invalid(format!("character {at} is inside a CDATA section"));
    };
    let rpr = &xml[run.rpr.clone()];
    let Some(open) = &ch.text else {
        return Ok(vec![(cut..cut, format!("</w:r>{markers}<w:r>{rpr}"))]);
    };
    let split = format!(r#"</w:t></w:r>{markers}<w:r>{rpr}<w:t xml:space="preserve">"#);
    let mut edits = vec![(cut..cut, split)];
    if !xml[open.clone()].contains("xml:space") {
        // the first half may now end in a space
        let at = open.end - 1;
        edits.push((at..at, r#" xml:space="preserve""#.to_string()));
    }
    Ok(edits)
}

/// Splices `markers` right before Unicode scalar offset `at` (`None` = paragraph end) inside the
/// paragraph at `span`, cutting an enclosing `<w:r>` / `<w:t>` cleanly when `at` falls inside it.
#[allow(clippy::too_many_arguments)]
pub(crate) fn splice_at_char_outside_fields(
    xml: &str,
    part: &str,
    path: &str,
    span: &Range<usize>,
    initial_fld_depth: usize,
    at: Option<usize>,
    markers: &str,
    offset: usize,
) -> Result<Vec<(Range<usize>, String)>, DocxError> {
    let para = para_chars(xml, part, span, initial_fld_depth)?;
    let idx = at.unwrap_or(para.chars.len());
    if idx > para.chars.len() {
        return invalid(format!(
            "character offset {idx} is outside paragraph text (len {})",
            para.chars.len()
        ));
    }
    place(xml, span, &para, path, offset, idx, markers)
}

pub(crate) fn apply_add_comment(
    batch: &mut Batch<'_>,
    xml: &str,
    start_path: &str,
    start_char: Option<usize>,
    end_path: Option<&str>,
    end_char: Option<usize>,
    text: &str,
) -> Result<String, DocxError> {
    let scanned = scan(xml, batch.main, batch.root, None)?;
    let block = |path: &str| {
        let i = scanned.index(&canonical(path)?)?;
        if scanned.blocks[i].para {
            Ok(i)
        } else {
            invalid(format!("{path} is not a paragraph"))
        }
    };
    let (si, ei) = (block(start_path)?, block(end_path.unwrap_or(start_path))?);
    let (start, end) = (&scanned.blocks[si], &scanned.blocks[ei]);
    let (mut c, mut x) = (open(batch, &COMMENTS)?, open(batch, &EXTENDED)?);
    let (id, pid) = new_comment(batch, (&mut c, &mut x), xml, text, None)?;
    save(batch, &COMMENTS, c)?;
    save(batch, &EXTENDED, x)?;
    add_durable(batch, &pid)?;
    let from = format!(r#"<w:commentRangeStart w:id="{id}"/>"#);
    let to =
        format!(r#"<w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#);
    let edits = splice_range_outside_fields(
        xml,
        batch.main,
        &start.path,
        &start.span,
        start.fld.0,
        &end.path,
        &end.span,
        end.fld.0,
        start_char,
        end_char,
        &from,
        &to,
        batch.byte_offset(0),
    )?;
    Ok(splice(xml, edits))
}

/// Place a pair of markers, combining coincident cuts and shared text attributes.
/// The offset is the BOM plus the active story's wrapper adjustment.
#[allow(clippy::too_many_arguments)]
pub(crate) fn splice_range_outside_fields(
    xml: &str,
    part: &str,
    start_path: &str,
    s_span: &Range<usize>,
    start_fld_depth: usize,
    end_path: &str,
    e_span: &Range<usize>,
    end_fld_depth: usize,
    start_char: Option<usize>,
    end_char: Option<usize>,
    from: &str,
    to: &str,
    offset: usize,
) -> Result<Vec<(Range<usize>, String)>, DocxError> {
    let s_para = para_chars(xml, part, s_span, start_fld_depth)?;
    let other;
    let e_para = if s_span == e_span {
        &s_para
    } else {
        other = para_chars(xml, part, e_span, end_fld_depth)?;
        &other
    };
    let (s, e) = (
        start_char.unwrap_or(0),
        end_char.unwrap_or(e_para.chars.len()),
    );
    if s > s_para.chars.len() || e > e_para.chars.len() || (s_span.start, s) > (e_span.start, e) {
        return invalid(format!(
            "comment range {s}..{e} is reversed or outside the paragraph text"
        ));
    }
    if s_span == e_span && s == e {
        return place(
            xml,
            s_span,
            &s_para,
            start_path,
            offset,
            s,
            &format!("{from}{to}"),
        );
    }
    let mut edits = place(xml, s_span, &s_para, start_path, offset, s, from)?;
    for more in place(xml, e_span, e_para, end_path, offset, e, to)? {
        if !edits.contains(&more) {
            edits.push(more);
        }
    }
    Ok(edits)
}

pub(crate) fn apply_reply_comment(
    batch: &mut Batch<'_>,
    xml: &str,
    parent_id: &str,
    text: &str,
) -> Result<String, DocxError> {
    let (mut c, mut x) = (open(batch, &COMMENTS)?, open(batch, &EXTENDED)?);
    let parent_pid = para_id(&mut c, &mut x, parent_id)?;
    let (id, pid) = new_comment(batch, (&mut c, &mut x), xml, text, Some(&parent_pid))?;
    save(batch, &COMMENTS, c)?;
    save(batch, &EXTENDED, x)?;
    add_durable(batch, &pid)?;
    let all = elements(
        xml,
        batch.main,
        &["commentRangeEnd", "commentReference", "r"],
    )?;
    let of_parent = |name: &str| {
        let mut named = all.iter().filter(|e| e.name == name);
        named.find(|e| e.get("id") == Some(parent_id))
    };
    let at = match (of_parent("commentReference"), of_parent("commentRangeEnd")) {
        (Some(reference), _) => {
            let run = all.iter().rfind(|e| e.name == "r" && e.holds(reference));
            run.unwrap_or(reference).span.end
        }
        (None, Some(end)) => end.span.end,
        // a comment the document does not anchor: its reply has no anchor either
        (None, None) => return Ok(xml.to_string()),
    };
    let anchor = format!(
        r#"<w:commentRangeStart w:id="{id}"/><w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#
    );
    Ok(splice(xml, vec![(at..at, anchor)]))
}

pub(crate) fn apply_resolve_comment(
    batch: &mut Batch<'_>,
    xml: &str,
    id: &str,
    resolved: bool,
) -> Result<String, DocxError> {
    let (mut c, mut x) = (open(batch, &COMMENTS)?, open(batch, &EXTENDED)?);
    let before = c.xml.clone();
    let pid = para_id(&mut c, &mut x, id)?;
    set_ex(&mut x, &pid, None, Some(resolved))?;
    if c.xml != before {
        save(batch, &COMMENTS, c)?;
    }
    save(batch, &EXTENDED, x)?;
    Ok(xml.to_string())
}

/// `part` without the `doomed` spans.
fn cut(part: Part, doomed: Vec<Range<usize>>) -> Part {
    let edits = doomed.into_iter().map(|r| (r, String::new())).collect();
    Part {
        xml: splice(&part.xml, edits),
        ..part
    }
}

pub(crate) fn apply_delete_comment(
    batch: &mut Batch<'_>,
    xml: &str,
    id: &str,
) -> Result<String, DocxError> {
    let (c, x) = (open(batch, &COMMENTS)?, open(batch, &EXTENDED)?);
    let all = threads(&c.xml, &c.name)?;
    let exs = elements(&x.xml, &x.name, &["commentEx"])?;
    let para = |last: &Option<El>| Some(last.as_ref()?.get("paraId")?.to_string());
    let target = all
        .iter()
        .find(|(comment, _)| comment.get("id") == Some(id));
    let (mut ids, mut pids) = (vec![id.to_string()], Vec::<String>::new());
    pids.extend(para(&target.ok_or_else(|| not_found(id))?.1));
    // replies, and replies to those
    loop {
        let known = ids.len();
        for (comment, last) in &all {
            let (Some(cid), Some(pid)) = (comment.get("id"), para(last)) else {
                continue;
            };
            let ex = exs.iter().find(|e| e.get("paraId") == Some(&pid));
            let parent = ex.and_then(|e| e.get("paraIdParent"));
            if parent.is_some_and(|p| pids.iter().any(|q| q == p)) && !pids.contains(&pid) {
                ids.push(cid.to_string());
                pids.push(pid);
            }
        }
        if ids.len() == known {
            break;
        }
    }
    let gone = |e: &El, key: &str, list: &[String]| {
        e.get(key).is_some_and(|v| list.iter().any(|l| l == v))
    };
    let comments = all.iter().filter(|(comment, _)| gone(comment, "id", &ids));
    let comments = comments.map(|(comment, _)| comment.span.clone()).collect();
    save(batch, &COMMENTS, cut(c, comments))?;
    if x.found {
        let entries = exs.iter().filter(|e| gone(e, "paraId", &pids));
        let entries = entries.map(|e| e.span.clone()).collect();
        save(batch, &EXTENDED, cut(x, entries))?;
    }
    // Word's durable ids for the same comments
    let mut durable = Vec::new();
    for (file, local, key) in [
        ("commentsIds.xml", "commentId", "paraId"),
        ("commentsExtensible.xml", "commentExtensible", "durableId"),
    ] {
        let part = load(batch, file)?;
        let entries = elements(&part.xml, &part.name, &[local])?;
        let list = if key == "paraId" { &pids } else { &durable };
        let entries: Vec<&El> = entries.iter().filter(|e| gone(e, key, list)).collect();
        let found = entries.iter().filter_map(|e| e.get("durableId"));
        let found: Vec<String> = found.map(str::to_string).collect();
        if !entries.is_empty() {
            let part = cut(part, entries.iter().map(|e| e.span.clone()).collect());
            batch.stage_part(part.name, part.xml.into_bytes());
        }
        durable.extend(found);
    }
    let marks = elements(
        xml,
        batch.main,
        &[
            "commentRangeStart",
            "commentRangeEnd",
            "commentReference",
            "r",
            "rPr",
        ],
    )?;
    let doomed = |m: &&El| m.name.starts_with("comment") && gone(m, "id", &ids);
    let mut edits = Vec::new();
    for mark in marks.iter().filter(doomed) {
        let run = marks.iter().rfind(|e| e.name == "r" && e.holds(mark));
        let span = match run.filter(|_| mark.name == "commentReference") {
            // the run goes with its reference when it holds nothing else but `<w:rPr>`
            Some(run) => {
                let rpr = |e: &&El| e.name == "rPr" && e.span.start == run.open.end;
                let head = marks.iter().find(rpr).map_or(run.open.end, |e| e.span.end);
                let tail = run.span.start + xml[run.span.clone()].rfind("</").unwrap_or(0);
                let alone = xml[head..mark.span.start].trim().is_empty()
                    && xml[mark.span.end..tail].trim().is_empty();
                if alone {
                    run.span.clone()
                } else {
                    mark.span.clone()
                }
            }
            None => mark.span.clone(),
        };
        edits.push((span, String::new()));
    }
    Ok(splice(xml, edits))
}

#[cfg(test)]
mod tests {
    use super::fresh_durable_id_with;

    #[test]
    fn a_durable_id_skips_candidates_out_of_range_or_in_use() {
        // 0 and 0x7FFFFFFF are outside the range, 5 is taken, and bit 31 is cut off
        let candidates = [0, 5, 0x7FFF_FFFF, 0x8000_0005, 0x8000_0009, 7];
        assert_eq!(
            fresh_durable_id_with(&[5], candidates.into_iter()),
            "00000009"
        );
        assert_eq!(
            fresh_durable_id_with(&[], [0x7FFF_FFFE].into_iter()),
            "7FFFFFFE"
        );
    }
}
