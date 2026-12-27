//! Raw XML access to the parts of a package: read a part or the elements an XPath selects, change
//! one element ([`RawSet`]), and add a part with its relationship ([`AddPart`]). The format crates run
//! these inside their edit batches through [`PartView`]; nothing here writes a package.

use crate::rels_audit::part_key;
use crate::{
    add_relationship, check_entry_name, ensure_content_type_default, ensure_content_type_override,
    is_signature_prefix, is_valid_xml10_char, next_rel_id, parse_relationships, rels_path_for,
    resolve_rel_target, strip_utf8_bom, xml_error, xml_escape_attr, ContentTypeUpdate, OpcError,
    OpcPackage, PackagePatch, Relationship,
};
use quick_xml::escape::unescape;
use quick_xml::events::Event;
use quick_xml::Reader;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::ops::Range;

const CONTENT_TYPES: &str = "[Content_Types].xml";
const ROOT_RELS: &str = "_rels/.rels";
const XML_NS: &str = "http://www.w3.org/XML/1998/namespace";
const STRICT: &str = "http://purl.oclc.org/ooxml/";
const TRANSITIONAL: &str = "http://schemas.openxmlformats.org/";
const LEGACY: &str = "urn:schemas-microsoft-com:office:";

/// The parts raw operations read: a package, or the staged parts of an edit batch.
pub trait PartView {
    /// The stored spelling of part `name`, which compares ASCII case-insensitively.
    fn stored_name(&self, name: &str) -> Option<String>;
    /// The current bytes of the part stored as `name`.
    fn part_bytes(&self, name: &str) -> Result<Vec<u8>, OpcError>;
}

impl PartView for OpcPackage {
    fn stored_name(&self, name: &str) -> Option<String> {
        self.find_part_ci(name).map(str::to_owned)
    }
    fn part_bytes(&self, name: &str) -> Result<Vec<u8>, OpcError> {
        self.read_part(name)
    }
}

/// What [`RawSet`] does to the one element its `xpath` selects.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum RawAction {
    /// Adds `xml_fragment` as the last content of the element.
    Append,
    /// Adds `xml_fragment` as the first content of the element.
    Prepend,
    InsertBefore,
    InsertAfter,
    /// Puts `xml_fragment` in place of the element.
    Replace,
    Remove,
    /// Sets `attr_name` to `attr_value`, or to the relationship id `attr_value_from_op` names.
    SetAttr,
}

/// One change to the XML of a part. Every byte outside the change stays as it is.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct RawSet {
    pub part_path: String,
    /// Has to select exactly one element; see [`raw_xml`] for the supported subset.
    pub xpath: String,
    pub action: RawAction,
    /// Needed by the inserting actions and `Replace`. A well-known OOXML prefix that is not
    /// declared at that place is declared on the inserted element.
    #[cfg_attr(feature = "serde", serde(default))]
    pub xml_fragment: Option<String>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub attr_name: Option<String>,
    /// The unescaped value.
    #[cfg_attr(feature = "serde", serde(default))]
    pub attr_value: Option<String>,
    /// 0-based index, in the same batch, of the earlier [`AddPart`] whose relationship id to write.
    #[cfg_attr(feature = "serde", serde(default))]
    pub attr_value_from_op: Option<usize>,
}

impl RawSet {
    pub fn new(part_path: &str, xpath: &str, action: RawAction) -> Self {
        Self {
            part_path: part_path.into(),
            xpath: xpath.into(),
            action,
            xml_fragment: None,
            attr_name: None,
            attr_value: None,
            attr_value_from_op: None,
        }
    }
}

/// Adds a part and the relationship of `parent_part` that points to it.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct AddPart {
    /// The part that gets the relationship; empty for the package itself.
    pub parent_part: String,
    /// Name in the package (`ppt/media/image9.png`), not relative to `parent_part`.
    pub part_path: String,
    pub content_type: String,
    /// The full relationship type URI.
    pub rel_type: String,
    /// Stored as they are. Those of an XML part have to be well-formed and declare no DTD.
    pub bytes: Vec<u8>,
}

/// What an [`AddPart`] of the running batch created.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct AddedPart {
    pub parent_part: String,
    pub part_path: String,
    pub rel_id: String,
}

/// A part as a [`RawSet`] leaves it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RawChange {
    pub part: String,
    pub bytes: Vec<u8>,
    /// The bytes of the part before the change that it replaces; empty where it only inserts.
    pub at: Range<usize>,
    /// The change takes the VBA project's relationship away, or gives a macro part another
    /// content type.
    pub drops_macros: bool,
}

/// XML read by [`raw_xml`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct RawXml {
    /// The requested characters of the selected elements, which are joined by line breaks.
    pub xml: String,
    pub matches: usize,
    /// Characters of all selected elements, however few `limit` returned.
    pub total_chars: usize,
    /// The `offset` to continue from, when `limit` cut the text.
    pub next_offset: Option<usize>,
    /// Byte range of each selected element in the part.
    #[cfg_attr(feature = "serde", serde(skip))]
    pub spans: Vec<Range<usize>>,
}

fn raw_error(part: &str, message: impl Into<String>) -> OpcError {
    OpcError::Raw {
        part: part.into(),
        message: message.into(),
    }
}

/// Where and why XML is not well-formed; no reason stands for a `<!DOCTYPE>`.
struct Fault {
    at: usize,
    why: Option<String>,
}

impl Fault {
    fn new(at: usize, why: impl ToString) -> Self {
        let why = Some(why.to_string());
        Self { at, why }
    }
    fn into_error(self, part: &str) -> OpcError {
        let at = self.at;
        match self.why {
            Some(why) => xml_error(part, format!("at byte offset {at}: {why}")),
            None => OpcError::DtdForbidden(format!("{part} at byte offset {at}")),
        }
    }
}

struct Attr<'x> {
    name: &'x str,
    raw: &'x str,
    /// Offset of `raw` in the document.
    at: usize,
}

struct Element {
    parent: Option<usize>,
    /// Qualified name.
    name: Range<usize>,
    /// Index into `Doc::uris`.
    ns: usize,
    span: Range<usize>,
    /// Content between the tags; empty at the end of a self-closing element.
    inner: Range<usize>,
    /// Prefix and URI index of each `xmlns` attribute.
    decls: Vec<(String, usize)>,
}

struct Doc<'x> {
    xml: &'x str,
    nodes: Vec<Element>,
    /// Namespace URIs in use; the first is "no namespace".
    uris: Vec<String>,
    /// Element, prefix and offset of every use of an undeclared prefix.
    undeclared: Vec<(usize, String, usize)>,
}

/// `NameStartChar` of XML 1.0 without the colon.
fn starts_name(c: char) -> bool {
    matches!(c, 'A'..='Z' | '_' | 'a'..='z' | '\u{C0}'..='\u{D6}' | '\u{D8}'..='\u{F6}'
        | '\u{F8}'..='\u{2FF}' | '\u{370}'..='\u{37D}' | '\u{37F}'..='\u{1FFF}'
        | '\u{200C}'..='\u{200D}' | '\u{2070}'..='\u{218F}' | '\u{2C00}'..='\u{2FEF}'
        | '\u{3001}'..='\u{D7FF}' | '\u{F900}'..='\u{FDCF}' | '\u{FDF0}'..='\u{FFFD}'
        | '\u{10000}'..='\u{EFFFF}')
}

/// A name without a colon.
fn is_ncname(name: &str) -> bool {
    let more = |c| {
        starts_name(c)
            || matches!(c, '-' | '.' | '0'..='9' | '\u{B7}' | '\u{300}'..='\u{36F}'
                | '\u{203F}'..='\u{2040}')
    };
    name.starts_with(starts_name) && name.chars().all(more)
}

fn is_name(name: &str) -> bool {
    match name.split_once(':') {
        Some((prefix, local)) => is_ncname(prefix) && is_ncname(local),
        None => is_ncname(name),
    }
}

fn split(name: &str) -> (&str, &str) {
    name.split_once(':').unwrap_or(("", name))
}

/// The attributes in `span`, the inside of a start tag after its element name.
fn attributes(xml: &str, span: Range<usize>) -> Result<Vec<Attr<'_>>, Fault> {
    let (mut at, end) = (span.start, span.end);
    let mut found: Vec<Attr> = Vec::new();
    loop {
        let rest = &xml[at..end];
        let name_at = at + rest.len() - rest.trim_start().len();
        if name_at == end {
            return Ok(found);
        }
        if name_at == at {
            return Err(Fault::new(at, "attributes need white space between them"));
        }
        let rest = &xml[name_at..end];
        let Some((name, value)) = rest.split_once('=') else {
            return Err(Fault::new(name_at, "attribute without a value"));
        };
        let name = name.trim_end();
        if !is_name(name) {
            return Err(Fault::new(
                name_at,
                format!("invalid attribute name {name:?}"),
            ));
        }
        let value = value.trim_start();
        let from = end - value.len() + 1;
        let quoted = value.chars().next().filter(|c| matches!(c, '"' | '\''));
        let Some((raw, _)) = quoted.and_then(|q| value[1..].split_once(q)) else {
            return Err(Fault::new(
                from - 1,
                format!("value of {name} is not quoted"),
            ));
        };
        if let Some(i) = raw.find('<') {
            return Err(Fault::new(from + i, "< in an attribute value"));
        }
        check_references(raw, from)?;
        if found.iter().any(|a| a.name == name) {
            return Err(Fault::new(name_at, format!("duplicate attribute {name}")));
        }
        found.push(Attr {
            name,
            raw,
            at: from,
        });
        at = from + raw.len() + 1;
    }
}

/// The XML declaration at `span` has a version, then maybe an encoding, then maybe standalone.
fn check_declaration(xml: &str, span: Range<usize>) -> Result<(), Fault> {
    let attrs = attributes(xml, span.start + "<?xml".len()..span.end - "?>".len())?;
    if attrs.first().is_none_or(|a| a.name != "version") {
        let why = "the XML declaration has to start with a version";
        return Err(Fault::new(span.start, why));
    }
    let mut order = ["version", "encoding", "standalone"].into_iter();
    for a in attrs {
        let valid = match a.name {
            "version" => (a.raw.strip_prefix("1."))
                .is_some_and(|n| !n.is_empty() && n.bytes().all(|b| b.is_ascii_digit())),
            "encoding" => {
                a.raw.starts_with(|c: char| c.is_ascii_alphabetic())
                    && (a.raw.bytes()).all(|b| b.is_ascii_alphanumeric() || b"._-".contains(&b))
            }
            _ => matches!(a.raw, "yes" | "no"),
        };
        if !order.any(|name| name == a.name) || !valid {
            let why = format!("invalid {}={:?} in the XML declaration", a.name, a.raw);
            return Err(Fault::new(span.start, why));
        }
    }
    Ok(())
}

/// Entity and character references have to be predefined and give XML characters.
fn check_references(raw: &str, at: usize) -> Result<(), Fault> {
    let text = unescape(raw).map_err(|e| Fault::new(at, e))?;
    match text.chars().find(|c| !is_valid_xml10_char(*c)) {
        Some(c) => Err(Fault::new(at, format!("reference to U+{:04X}", c as u32))),
        None => Ok(()),
    }
}

impl<'x> Doc<'x> {
    /// Parses all of `xml` and checks that it is well-formed. Without `keep`, elements are
    /// forgotten once they are closed.
    fn scan(xml: &'x str, keep: bool) -> Result<Self, Fault> {
        let bom = strip_utf8_bom(xml.as_bytes()).1;
        if let Some((i, c)) = xml.char_indices().find(|(_, c)| !is_valid_xml10_char(*c)) {
            return Err(Fault::new(
                i,
                format!("invalid character U+{:04X}", c as u32),
            ));
        }
        let mut reader = Reader::from_str(&xml[bom..]);
        reader.config_mut().check_comments = true;
        let mut doc = Doc {
            xml,
            nodes: Vec::new(),
            uris: vec![String::new()],
            undeclared: Vec::new(),
        };
        let mut open: Vec<usize> = Vec::new();
        let mut rooted = false;
        loop {
            let at = bom + reader.buffer_position() as usize;
            let event = match reader.read_event() {
                Ok(event) => event,
                Err(e) => return Err(Fault::new(bom + reader.error_position() as usize, e)),
            };
            let end = bom + reader.buffer_position() as usize;
            let outside = open.is_empty();
            match event {
                Event::DocType(_) => return Err(Fault { at, why: None }),
                Event::Decl(_) if at != bom => {
                    return Err(Fault::new(at, "XML declaration after the start"))
                }
                Event::Decl(_) => check_declaration(xml, at..end)?,
                Event::PI(_) => {
                    let inside = &xml[at + "<?".len()..end - "?>".len()];
                    let target = inside.split([' ', '\t', '\r', '\n']).next();
                    let target = target.unwrap_or_default();
                    if !is_ncname(target) || target.eq_ignore_ascii_case("xml") {
                        let why = format!("invalid processing instruction target {target:?}");
                        return Err(Fault::new(at, why));
                    }
                }
                Event::Start(ref e) | Event::Empty(ref e) => {
                    if outside && std::mem::replace(&mut rooted, true) {
                        return Err(Fault::new(at, "more than one root element"));
                    }
                    let name = at + 1..at + 1 + e.name().as_ref().len();
                    let i = doc.open(open.last().copied(), name, at..end)?;
                    if matches!(event, Event::Start(_)) {
                        open.push(i);
                    } else if !keep {
                        doc.nodes.truncate(i);
                    }
                }
                Event::End(_) => {
                    if let Some(i) = open.pop() {
                        doc.nodes[i].inner.end = at;
                        doc.nodes[i].span.end = end;
                        if !keep {
                            doc.nodes.truncate(i);
                        }
                    }
                }
                Event::Text(_) if outside && !xml[at..end].trim().is_empty() => {
                    return Err(Fault::new(at, "text outside the root element"))
                }
                Event::Text(_) => {
                    if let Some(i) = xml[at..end].find("]]>") {
                        return Err(Fault::new(at + i, "]]> in text"));
                    }
                }
                Event::CData(_) | Event::GeneralRef(_) if outside => {
                    return Err(Fault::new(at, "text outside the root element"))
                }
                Event::GeneralRef(_) => check_references(&xml[at..end], at)?,
                Event::Eof => break,
                _ => {}
            }
        }
        if let Some(i) = open.last() {
            let name = &xml[doc.nodes[*i].name.clone()];
            return Err(Fault::new(xml.len(), format!("<{name}> is not closed")));
        }
        if !rooted {
            return Err(Fault::new(xml.len(), "no root element"));
        }
        Ok(doc)
    }

    /// [`Doc::scan`] of a part, which also has to declare every prefix it uses.
    fn parse(part: &str, bytes: &'x [u8], keep: bool) -> Result<Self, OpcError> {
        let xml = std::str::from_utf8(bytes).map_err(|source| OpcError::InvalidUtf8 {
            part: part.into(),
            source,
        })?;
        let doc = Self::scan(xml, keep).map_err(|f| f.into_error(part))?;
        match doc.undeclared.first() {
            Some((_, prefix, at)) => {
                let why = format!("namespace prefix {prefix:?} is not declared");
                Err(Fault::new(*at, why).into_error(part))
            }
            None => Ok(doc),
        }
    }

    fn open(
        &mut self,
        parent: Option<usize>,
        name: Range<usize>,
        span: Range<usize>,
    ) -> Result<usize, Fault> {
        let inner = span.end..span.end;
        let (xml, at, i) = (self.xml, span.start, self.nodes.len());
        let qname = &xml[name.clone()];
        if !is_name(qname) {
            return Err(Fault::new(at, format!("invalid element name {qname:?}")));
        }
        self.nodes.push(Element {
            parent,
            name,
            ns: 0,
            span,
            inner,
            decls: Vec::new(),
        });
        let attrs = attributes(xml, self.attr_span(i))?;
        for a in &attrs {
            let prefix = match a.name.strip_prefix("xmlns") {
                Some("") => "",
                Some(p) if p.starts_with(':') => &p[1..],
                _ => continue,
            };
            let uri = unescape(a.raw).map_err(|e| Fault::new(a.at, e))?;
            if uri.is_empty() && !prefix.is_empty() {
                return Err(Fault::new(a.at, format!("empty namespace of {prefix:?}")));
            }
            let id = self.intern(&uri);
            self.nodes[i].decls.push((prefix.into(), id));
        }
        self.nodes[i].ns = self.resolve(i, split(qname).0, at);
        let mut seen: Vec<(usize, &str)> = Vec::new();
        for a in &attrs {
            let (prefix, local) = split(a.name);
            if prefix.is_empty() || prefix == "xmlns" {
                continue;
            }
            let key = (self.resolve(i, prefix, a.at), local);
            if key.0 != 0 && seen.contains(&key) {
                return Err(Fault::new(a.at, format!("duplicate attribute {}", a.name)));
            }
            seen.push(key);
        }
        Ok(i)
    }

    fn intern(&mut self, uri: &str) -> usize {
        let known = self.uris.iter().position(|u| u == uri);
        known.unwrap_or_else(|| {
            self.uris.push(uri.into());
            self.uris.len() - 1
        })
    }

    /// The URI of `prefix` at element `i`, noting one that is not declared.
    fn resolve(&mut self, i: usize, prefix: &str, at: usize) -> usize {
        if prefix == "xml" {
            return self.intern(XML_NS);
        }
        self.lookup(Some(i), prefix).unwrap_or_else(|| {
            if !prefix.is_empty() {
                self.undeclared.push((i, prefix.into(), at));
            }
            0
        })
    }

    fn lookup(&self, mut i: Option<usize>, prefix: &str) -> Option<usize> {
        while let Some(node) = i.map(|i| &self.nodes[i]) {
            if let Some((_, uri)) = node.decls.iter().find(|(p, _)| p == prefix) {
                return Some(*uri);
            }
            i = node.parent;
        }
        None
    }

    /// The inside of the start tag of `i` after the element name.
    fn attr_span(&self, i: usize) -> Range<usize> {
        let node = &self.nodes[i];
        let slash = self.xml[..node.inner.start].ends_with("/>");
        node.name.end..node.inner.start - if slash { 2 } else { 1 }
    }

    fn attrs(&self, i: usize) -> Vec<Attr<'x>> {
        attributes(self.xml, self.attr_span(i)).unwrap_or_default()
    }

    /// The namespaces of attribute `name` in an XPath, as for a step; `None` for a name that
    /// is compared as it is.
    fn attr_uris(&self, name: &str) -> Option<Vec<usize>> {
        match split(name).0 {
            "" | "xml" | "xmlns" => None,
            prefix => Some(self.step_uris(prefix).unwrap_or_default()),
        }
    }

    /// The attribute of `i` with the local name of `name` in one of the namespaces `uris`.
    fn attr(&self, i: usize, name: &str, uris: &Option<Vec<usize>>) -> Option<Attr<'x>> {
        self.attrs(i).into_iter().find(|a| {
            let (prefix, local) = split(a.name);
            match uris {
                None => a.name == name,
                Some(uris) => {
                    local == split(name).1
                        && !prefix.is_empty()
                        && (self.lookup(Some(i), prefix)).is_some_and(|u| uris.contains(&u))
                }
            }
        })
    }

    fn attr_value(&self, i: usize, name: &str, uris: &Option<Vec<usize>>) -> Option<String> {
        let a = self.attr(i, name, uris)?;
        unescape(a.raw).ok().map(|v| v.into_owned())
    }

    fn is_strict(&self) -> bool {
        self.uris[self.nodes[0].ns].starts_with(STRICT)
    }

    /// The URIs an XPath name with `prefix` stands for. No prefix means the default namespace of
    /// the root element, or the root's own when it has no default. A prefix means what it stands
    /// for in OOXML, whatever the part binds it to; another one what the root declares, else what
    /// any element declares.
    fn step_uris(&self, prefix: &str) -> Option<Vec<usize>> {
        let known = well_known(prefix);
        if !known.is_empty() {
            let ids = 0..self.uris.len();
            return Some(ids.filter(|i| known.contains(&self.uris[*i])).collect());
        }
        let root = self.lookup(Some(0), prefix);
        if prefix.is_empty() {
            return Some(vec![root.unwrap_or(self.nodes[0].ns)]);
        }
        if let Some(uri) = root {
            return Some(vec![uri]);
        }
        let decls = self.nodes.iter().flat_map(|n| &n.decls);
        let found: BTreeSet<usize> = decls.filter(|d| d.0 == prefix).map(|d| d.1).collect();
        (!found.is_empty()).then(|| found.into_iter().collect())
    }

    /// The elements `xpath` selects, in document order.
    fn select(&self, part: &str, xpath: &str) -> Result<Vec<usize>, OpcError> {
        let path = XPath::parse(xpath).ok_or_else(|| {
            let forms = "/a/b[1], //a[@name='value'], a//b or (//a)[2]";
            raw_error(part, format!("unsupported xpath {xpath:?}: use {forms}"))
        })?;
        // Slot 0 is the document, slot i + 1 element i.
        let mut current = vec![false; self.nodes.len() + 1];
        current[0] = true;
        current[1] = !path.absolute;
        let slot = |node: &Element| node.parent.map_or(0, |p| p + 1);
        let legacy_root = self.uris[self.nodes[0].ns].starts_with(LEGACY);
        for step in &path.steps {
            let (prefix, local) = split(&step.name);
            // no format has a root element in the legacy namespace that shares its prefix
            let skips_root = legacy_root && matches!(prefix, "p" | "x");
            let uris = self.step_uris(prefix).ok_or_else(|| {
                let why = format!("xpath {xpath:?}: namespace prefix {prefix:?} is not declared");
                raw_error(part, why)
            })?;
            if step.deep {
                for (i, node) in self.nodes.iter().enumerate() {
                    current[i + 1] |= current[slot(node)];
                }
            }
            let mut next = vec![false; current.len()];
            let mut counts = vec![HashMap::<usize, usize>::new(); step.tests.len()];
            let attr_uris = |test: &Test| match test {
                Test::Attr(name, _) => self.attr_uris(name),
                Test::Index(_) => None,
            };
            let named: Vec<_> = step.tests.iter().map(attr_uris).collect();
            for (i, node) in self.nodes.iter().enumerate() {
                let parent = slot(node);
                next[i + 1] = current[parent]
                    && !(i == 0 && skips_root)
                    && uris.contains(&node.ns)
                    && split(&self.xml[node.name.clone()]).1 == local
                    && (step.tests.iter().zip(&named).zip(&mut counts)).all(
                        |((test, uris), counts)| match test {
                            Test::Attr(name, value) => {
                                self.attr_value(i, name, uris).as_ref() == Some(value)
                            }
                            Test::Index(n) => {
                                let count = counts.entry(parent).or_default();
                                *count += 1;
                                count == n
                            }
                        },
                    );
            }
            current = next;
        }
        let hits = (0..self.nodes.len()).filter(|i| current[i + 1]);
        Ok(match path.nth {
            Some(n) => hits.skip(n - 1).take(1).collect(),
            None => hits.collect(),
        })
    }

    /// `fragment` with the well-known prefixes it uses undeclared, there and in `scope`,
    /// declared on its outermost elements.
    fn bind(&self, scope: Option<usize>, part: &str, fragment: &str) -> Result<String, OpcError> {
        const OPEN: &str = "<_>";
        let wrapped = format!("{OPEN}{fragment}</_>");
        let inner = Doc::scan(&wrapped, true).map_err(|mut f| {
            f.at = f.at.saturating_sub(OPEN.len());
            f.into_error(&format!("xml_fragment for {part}"))
        })?;
        let mut needed = BTreeSet::new();
        for (mut i, prefix, _) in inner.undeclared.iter().cloned() {
            if self.lookup(scope, &prefix).is_some() {
                continue;
            }
            while let Some(parent) = inner.nodes[i].parent.filter(|p| *p != 0) {
                i = parent;
            }
            needed.insert((inner.nodes[i].name.end - OPEN.len(), prefix));
        }
        let mut out = fragment.to_owned();
        for (at, prefix) in needed.into_iter().rev() {
            out.insert_str(at, &self.declaration(part, &prefix)?);
        }
        Ok(out)
    }

    /// ` xmlns:prefix="..."` for a well-known prefix.
    fn declaration(&self, part: &str, prefix: &str) -> Result<String, OpcError> {
        let known = well_known(prefix);
        let strict = known
            .iter()
            .find(|u| u.starts_with(STRICT) == self.is_strict());
        let uri = strict.or(known.first()).ok_or_else(|| {
            let why = format!("namespace prefix {prefix:?} is not declared; declare it in the XML");
            raw_error(part, why)
        })?;
        Ok(format!(r#" xmlns:{prefix}="{uri}""#))
    }

    /// The edit that sets an attribute of `i`.
    fn set_attr(
        &self,
        i: usize,
        part: &str,
        name: &str,
        value: &str,
    ) -> Result<(Range<usize>, String), OpcError> {
        if !is_name(name) {
            return Err(raw_error(part, format!("invalid attribute name {name:?}")));
        }
        let value = xml_escape_attr(value)
            .replace('\n', "&#10;")
            .replace('\t', "&#9;");
        let prefix = split(name).0;
        let bound = self.lookup(Some(i), prefix);
        let uris = match well_known(prefix).is_empty() {
            // a name of the part's own means what it does at that element
            true => (self.attr_uris(name)).map(|_| bound.into_iter().collect()),
            false => self.attr_uris(name),
        };
        if let Some(old) = self.attr(i, name, &uris) {
            return Ok((old.at..old.at + old.raw.len(), value));
        }
        let decl = match (&uris, bound) {
            (None, _) => String::new(),
            (Some(_), None) => self.declaration(part, prefix)?,
            (Some(uris), Some(uri)) if uris.contains(&uri) => String::new(),
            (Some(_), Some(uri)) => {
                let uri = &self.uris[uri];
                let why = format!("{name} cannot be set where {prefix:?} is bound to {uri:?}");
                return Err(raw_error(part, why));
            }
        };
        let at = self.attr_span(i).end;
        Ok((at..at, format!(r#"{decl} {name}="{value}""#)))
    }
}

/// The namespaces a customary OOXML prefix stands for, transitional first.
fn well_known(prefix: &str) -> Vec<String> {
    let both = |path: &str| {
        vec![format!("{TRANSITIONAL}{path}"), {
            let (kind, rest) = path.split_once("/2006/").unwrap_or((path, ""));
            format!("{STRICT}{kind}/{rest}")
        }]
    };
    let one = |uri: &str| vec![uri.to_owned()];
    // legacy drawings (VML) use the prefix of the format for a namespace of their own
    let vml = |path: &str, kind: &str| {
        let mut uris = both(path);
        uris.push(format!("{LEGACY}{kind}"));
        uris
    };
    let ms = |path: &str| vec![format!("http://schemas.microsoft.com/office/{path}")];
    match prefix {
        "w" => both("wordprocessingml/2006/main"),
        "p" => vml("presentationml/2006/main", "powerpoint"),
        "a" => both("drawingml/2006/main"),
        "x" => vml("spreadsheetml/2006/main", "excel"),
        "s" | "sml" => both("spreadsheetml/2006/main"),
        "r" => both("officeDocument/2006/relationships"),
        "c" => both("drawingml/2006/chart"),
        "pic" => both("drawingml/2006/picture"),
        "dgm" => both("drawingml/2006/diagram"),
        "wp" => both("drawingml/2006/wordprocessingDrawing"),
        "xdr" => both("drawingml/2006/spreadsheetDrawing"),
        "m" => both("officeDocument/2006/math"),
        "rel" => one("http://schemas.openxmlformats.org/package/2006/relationships"),
        "ct" => one("http://schemas.openxmlformats.org/package/2006/content-types"),
        "cp" => one("http://schemas.openxmlformats.org/package/2006/metadata/core-properties"),
        "mc" => one("http://schemas.openxmlformats.org/markup-compatibility/2006"),
        "dc" => one("http://purl.org/dc/elements/1.1/"),
        "dcterms" => one("http://purl.org/dc/terms/"),
        "xsi" => one("http://www.w3.org/2001/XMLSchema-instance"),
        "v" => one("urn:schemas-microsoft-com:vml"),
        "o" => one("urn:schemas-microsoft-com:office:office"),
        "w14" => ms("word/2010/wordml"),
        "w15" => ms("word/2012/wordml"),
        "wps" => ms("word/2010/wordprocessingShape"),
        "wpg" => ms("word/2010/wordprocessingGroup"),
        "wp14" => ms("word/2010/wordprocessingDrawing"),
        "p14" => ms("powerpoint/2010/main"),
        "a14" => ms("drawing/2010/main"),
        "a16" => ms("drawing/2014/main"),
        "x14" => ms("spreadsheetml/2009/9/main"),
        "x14ac" => ms("spreadsheetml/2009/9/ac"),
        "xm" => ms("excel/2006/main"),
        _ => Vec::new(),
    }
}

enum Test {
    /// 1-based position among the siblings that passed the tests before it.
    Index(usize),
    Attr(String, String),
}

struct Step {
    /// After `//`.
    deep: bool,
    name: String,
    tests: Vec<Test>,
}

struct XPath {
    absolute: bool,
    steps: Vec<Step>,
    /// The `n` of `(path)[n]`.
    nth: Option<usize>,
}

impl XPath {
    fn parse(text: &str) -> Option<Self> {
        let index = |s: &str| s.trim().parse::<usize>().ok().filter(|n| *n > 0);
        let (mut rest, mut nth) = (text.trim(), None);
        if let Some(group) = rest.strip_prefix('(') {
            let (path, n) = group.strip_suffix(']')?.rsplit_once('[')?;
            nth = Some(index(n)?);
            rest = path.trim_end().strip_suffix(')')?.trim();
        }
        let absolute = rest.starts_with('/');
        let mut steps = Vec::new();
        loop {
            let mut deep = false;
            if absolute || !steps.is_empty() {
                rest = rest.strip_prefix('/')?;
                if let Some(after) = rest.strip_prefix('/') {
                    (deep, rest) = (true, after);
                }
            }
            let (name, after) = rest.split_at(rest.find(['/', '[']).unwrap_or(rest.len()));
            let name = name.trim().to_owned();
            if !is_name(&name) {
                return None;
            }
            rest = after;
            let mut tests = Vec::new();
            while let Some(test) = rest.strip_prefix('[') {
                let after = match test.trim_start().strip_prefix('@') {
                    Some(test) => {
                        let (key, value) = test.split_once('=')?;
                        let (key, value) = (key.trim(), value.trim_start());
                        let quote = value.chars().next().filter(|c| matches!(c, '"' | '\''))?;
                        let (value, after) = value[1..].split_once(quote)?;
                        if !is_name(key) {
                            return None;
                        }
                        tests.push(Test::Attr(key.into(), value.into()));
                        after.trim_start().strip_prefix(']')?
                    }
                    None => {
                        let (n, after) = test.split_once(']')?;
                        tests.push(Test::Index(index(n)?));
                        after
                    }
                };
                rest = after.trim_start();
            }
            steps.push(Step { deep, name, tests });
            if rest.is_empty() {
                break;
            }
        }
        Some(Self {
            absolute,
            steps,
            nth,
        })
    }
}

/// Checks that `bytes` are one well-formed UTF-8 XML document without a `<!DOCTYPE>`; the error
/// names the byte offset and the cause.
pub fn check_xml(part: &str, bytes: &[u8]) -> Result<(), OpcError> {
    Doc::parse(part, bytes, false).map(drop)
}

/// The whole XML of part `part_path`, or the elements `xpath` selects; `offset` and `limit`
/// count characters of that text.
///
/// The XPath subset has element paths (`/a/b`, `//b`, `a//b`) with positions (`b[2]`) and
/// attribute values (`b[@r:id='rId1']`). As in XPath, a position counts among siblings, and
/// `(//b)[2]` takes the second match of all. A path without a leading `/` starts at the document
/// or at its root element. Names match by namespace URI: a customary OOXML prefix (`w`, `r`, `x`)
/// means that namespace, whatever the part binds the prefix to, any other prefix what the part
/// declares, and a name without one is in the part's default namespace.
pub fn raw_xml(
    view: &impl PartView,
    part_path: &str,
    xpath: Option<&str>,
    offset: Option<usize>,
    limit: Option<usize>,
) -> Result<RawXml, OpcError> {
    let (part, bytes) = read(view, part_path)?;
    let xml = std::str::from_utf8(&bytes).map_err(|source| OpcError::InvalidUtf8 {
        part: part.clone(),
        source,
    })?;
    let spans: Vec<_> = match xpath {
        Some(xpath) => {
            let doc = Doc::parse(&part, &bytes, true)?;
            let hits = doc.select(&part, xpath)?;
            hits.iter().map(|i| doc.nodes[*i].span.clone()).collect()
        }
        None => std::iter::once(strip_utf8_bom(&bytes).1..bytes.len()).collect(),
    };
    let texts: Vec<&str> = spans.iter().map(|s| &xml[s.clone()]).collect();
    let text = texts.join("\n");
    let (offset, total_chars) = (offset.unwrap_or(0), text.chars().count());
    let end = offset.saturating_add(limit.unwrap_or(usize::MAX));
    Ok(RawXml {
        xml: text.chars().take(end).skip(offset).collect(),
        matches: spans.len(),
        total_chars,
        next_offset: (end > offset && end < total_chars).then_some(end),
        spans,
    })
}

/// For each element `xpath` selects, the value of each attribute in `names`.
pub fn xml_attributes(
    part: &str,
    bytes: &[u8],
    xpath: &str,
    names: &[&str],
) -> Result<Vec<Vec<Option<String>>>, OpcError> {
    let doc = Doc::parse(part, bytes, true)?;
    let hits = doc.select(part, xpath)?;
    let names: Vec<_> = names.iter().map(|n| (*n, doc.attr_uris(n))).collect();
    let row = |i: usize| (names.iter().map(|(n, uris)| doc.attr_value(i, n, uris))).collect();
    Ok(hits.into_iter().map(row).collect())
}

fn read(view: &impl PartView, name: &str) -> Result<(String, Vec<u8>), OpcError> {
    let part = view.stored_name(name.trim_start_matches('/'));
    let part = part.ok_or_else(|| OpcError::PartNotFound(name.into()))?;
    let bytes = view.part_bytes(&part)?;
    Ok((part, bytes))
}

/// The parts the [`AddPart`]s of one batch created, by the 0-based index of the edit.
#[derive(Debug, Clone, Default)]
pub struct AddedParts(BTreeMap<usize, Option<AddedPart>>);

impl AddedParts {
    pub fn record(&mut self, index: usize, added: AddedPart) {
        self.0.insert(index, Some(added));
    }

    /// [`OpcPackage::apply_patch_in_memory`], after which the parts `patch` removes count as
    /// deleted here too.
    pub fn apply_patch(
        &mut self,
        package: &OpcPackage,
        patch: &PackagePatch,
    ) -> Result<OpcPackage, OpcError> {
        let patch = package.resolve_effective_patch(patch)?;
        let next = package.apply_patch_in_memory(&patch)?;
        patch
            .removed
            .iter()
            .for_each(|part| self.part_removed(part));
        Ok(next)
    }

    /// What the batch added and `view` still has, by the order of the edits.
    pub fn live(&self, view: &impl PartView) -> Result<Vec<AddedPart>, OpcError> {
        let mut live = Vec::new();
        for added in self.0.values().flatten() {
            if is_live(view, added)? {
                live.push(added.clone());
            }
        }
        Ok(live)
    }

    /// Has to be called whenever a batch that stages its parts itself deletes one;
    /// [`AddedParts::apply_patch`] does so. A part created later under the same name, even with
    /// the same relationship id, is not the one the [`AddPart`] added.
    pub fn part_removed(&mut self, part: &str) {
        for added in self.0.values_mut() {
            if (added.as_ref()).is_some_and(|a| a.part_path.eq_ignore_ascii_case(part)) {
                *added = None;
            }
        }
    }

    /// The relationship id edit `from` created, for edit `index` to write into `part`. The id
    /// still has to lead from `part` to the added part.
    fn rel_id(
        &self,
        view: &impl PartView,
        index: usize,
        from: usize,
        part: &str,
    ) -> Result<&str, OpcError> {
        let fail = |why: String| {
            let what = format!("edit {index} (0-based): attr_value_from_op {from} {why}");
            Err(raw_error(part, what))
        };
        let added = match self.0.get(&from) {
            Some(Some(added)) => added,
            Some(None) => return fail("names a part that a later edit deleted".into()),
            None => return fail("is not an earlier add_part of this batch".into()),
        };
        let AddedPart {
            parent_part,
            part_path,
            rel_id,
        } = added;
        if !parent_part.eq_ignore_ascii_case(part) {
            return fail(format!(
                "has a relationship of {parent_part:?}, not of this part"
            ));
        }
        if !is_live(view, added)? {
            return fail(format!(
                "has {rel_id}, which no longer leads to {part_path}"
            ));
        }
        Ok(rel_id)
    }

    /// Applies `op`, which is edit `index` of its batch, to the part as `view` has it. `parts` are
    /// the names of all parts `view` has. The result is one well-formed document; nothing is
    /// staged.
    pub fn raw_set(
        &self,
        view: &impl PartView,
        parts: impl IntoIterator<Item = String>,
        index: usize,
        op: &RawSet,
    ) -> Result<RawChange, OpcError> {
        use RawAction::*;
        let (part, bytes) = read(view, &op.part_path)?;
        let refuse = |why: String| Err(raw_error(&part, why));
        let sets_attr = op.action == SetAttr;
        let inserts = !matches!(op.action, Remove | SetAttr);
        if inserts != op.xml_fragment.is_some() {
            let verb = if inserts { "needs" } else { "takes no" };
            return refuse(format!("{:?} {verb} xml_fragment", op.action));
        }
        let values = [op.attr_value.is_some(), op.attr_value_from_op.is_some()];
        let values = values.into_iter().filter(|v| *v).count();
        if (op.attr_name.is_some(), values) != (sets_attr, usize::from(sets_attr)) {
            let need = "SetAttr, and no other action, takes attr_name and either attr_value or \
                        attr_value_from_op";
            return refuse(need.into());
        }
        let value = match op.attr_value_from_op {
            Some(from) => Some(self.rel_id(view, index, from, &part)?),
            None => op.attr_value.as_deref(),
        };

        let doc = Doc::parse(&part, &bytes, true)?;
        let hits = doc.select(&part, &op.xpath)?;
        let &[i] = hits.as_slice() else {
            let (n, xpath) = (hits.len(), &op.xpath);
            return refuse(match n {
                0 => format!("xpath {xpath:?} matches no element"),
                _ => {
                    format!("xpath {xpath:?} matches {n} elements; pick one with [n] or (path)[n]")
                }
            });
        };
        let (node, xml) = (&doc.nodes[i], doc.xml);
        let (span, inner) = (node.span.clone(), node.inner.clone());
        let fragment = op.xml_fragment.as_deref().unwrap_or_default();
        let into = matches!(op.action, Append | Prepend);
        let scope = if into { Some(i) } else { node.parent };
        let fragment = doc.bind(scope, &part, fragment)?;
        let (at, new) = match op.action {
            // a self-closing element
            Append | Prepend if inner.start == span.end => {
                let name = &xml[node.name.clone()];
                (inner.start - 2..span.end, format!(">{fragment}</{name}>"))
            }
            Append => (inner.end..inner.end, fragment),
            Prepend => (inner.start..inner.start, fragment),
            InsertBefore => (span.start..span.start, fragment),
            InsertAfter => (span.end..span.end, fragment),
            Replace | Remove => (span, fragment),
            SetAttr => {
                let name = op.attr_name.as_deref().unwrap_or_default();
                doc.set_attr(i, &part, name, value.unwrap_or_default())?
            }
        };
        let new = [&xml[..at.start], new.as_str(), &xml[at.end..]]
            .concat()
            .into_bytes();
        check_xml(&part, &new)?;
        if part.eq_ignore_ascii_case(ROOT_RELS) {
            let main = |xml: &[u8]| -> Result<_, OpcError> {
                let rels = parse_relationships(&part, xml)?;
                let main = rels.iter().find(|r| is_main_rel(r));
                Ok(main.and_then(|r| resolve_rel_target("", &r.target).ok()))
            };
            if main(&bytes)? != main(&new)? {
                return refuse("the officeDocument relationship has to stay as it is".into());
            }
        }
        Ok(RawChange {
            drops_macros: drops_macros(&part, parts, &bytes, &new)?,
            part,
            bytes: new,
            at,
        })
    }
}

pub(crate) fn is_main_rel(rel: &Relationship) -> bool {
    !rel.is_external() && rel.rel_type.ends_with("/officeDocument")
}

/// Whether the relationship `added` got still leads from its parent to the added part.
fn is_live(view: &impl PartView, added: &AddedPart) -> Result<bool, OpcError> {
    let rels = read_rels(view, &added.parent_part)?.1;
    let mut named = rels.iter().filter(|r| r.id == added.rel_id);
    let leads = |r: &Relationship| {
        !r.is_external()
            && resolve_rel_target(&added.parent_part, &r.target)
                .is_ok_and(|p| p.eq_ignore_ascii_case(&added.part_path))
    };
    Ok(named.next().is_some_and(leads) && named.next().is_none())
}

/// The content types `[Content_Types].xml` gives, in lower case, by part and by extension.
#[derive(Default)]
struct ContentTypes {
    parts: BTreeMap<String, BTreeSet<String>>,
    extensions: BTreeMap<String, BTreeSet<String>>,
}

impl ContentTypes {
    fn parse(xml: &[u8]) -> Result<Self, OpcError> {
        let mut types = Self::default();
        for (map, path, name) in [
            (&mut types.parts, "/Types/Override", "PartName"),
            (&mut types.extensions, "/Types/Default", "Extension"),
        ] {
            for row in xml_attributes(CONTENT_TYPES, xml, path, &[name, "ContentType"])? {
                let [name, kind] = [0, 1].map(|i| row[i].as_deref().unwrap_or_default());
                let kinds = map.entry(part_key(name.trim_start_matches('/')));
                kinds.or_default().insert(kind.to_ascii_lowercase());
            }
        }
        Ok(types)
    }

    /// What applies to `part`: its Override, else the Default of its extension.
    fn of(&self, part: &str) -> Option<&BTreeSet<String>> {
        let extension = || {
            part.rsplit('/')
                .next()?
                .rsplit_once('.')
                .map(|(_, ext)| ext)
        };
        (self.parts.get(part)).or_else(|| self.extensions.get(extension()?))
    }
}

/// Whether changing `part` from `old` to `new` takes a VBA project's relationship away, or gives
/// a macro part among `parts` another content type than the one in effect: also by an Override
/// above the Default of its extension.
fn drops_macros(
    part: &str,
    parts: impl IntoIterator<Item = String>,
    old: &[u8],
    new: &[u8],
) -> Result<bool, OpcError> {
    if part.eq_ignore_ascii_case(CONTENT_TYPES) {
        let (old, new) = (ContentTypes::parse(old)?, ContentTypes::parse(new)?);
        let is_macro = |kinds: &BTreeSet<String>| {
            (kinds.iter()).any(|k| k.contains("vba") || k.contains("macro"))
        };
        return Ok(parts.into_iter().any(|name| {
            let name = part_key(&name);
            let was = old.of(&name);
            was.is_some_and(is_macro) && was != new.of(&name)
        }));
    }
    if !part.to_ascii_lowercase().ends_with(".rels") {
        return Ok(false);
    }
    let projects = |xml: &[u8]| -> Result<BTreeSet<String>, OpcError> {
        let mut rels = parse_relationships(part, xml)?;
        rels.retain(|r| r.rel_type.ends_with("/vbaProject") && !r.is_external());
        Ok(rels.into_iter().map(|r| r.target).collect())
    };
    Ok(!projects(old)?.is_subset(&projects(new)?))
}

/// Name, relationships and, when it is stored, XML of a `.rels` part.
type RelsPart = (String, Vec<Relationship>, Option<Vec<u8>>);

/// The `.rels` part of `source`, stored or not.
fn read_rels(view: &impl PartView, source: &str) -> Result<RelsPart, OpcError> {
    let path = rels_path_for(source);
    let Some(path) = view.stored_name(&path) else {
        return Ok((path, Vec::new(), None));
    };
    let xml = view.part_bytes(&path)?;
    let rels = parse_relationships(&path, &xml)?;
    Ok((path, rels, Some(xml)))
}

/// `part` as a relationship target of `source`: relative to the folder of `source`.
fn relative_target(source: &str, part: &str) -> String {
    let mut from: Vec<&str> = source.split('/').collect();
    from.pop();
    let to: Vec<&str> = part.split('/').collect();
    let shared = from.iter().zip(&to[..to.len() - 1]);
    let shared = shared.take_while(|(a, b)| a == b).count();
    "../".repeat(from.len() - shared) + &to[shared..].join("/")
}

/// The patch that adds the part, its content type and its relationship, with a new id, to the
/// package as `view` has it.
pub fn add_part(view: &impl PartView, op: &AddPart) -> Result<(PackagePatch, AddedPart), OpcError> {
    let part_path = op.part_path.trim_start_matches('/').to_owned();
    let refuse = |why: &str| Err(raw_error(&part_path, why));
    check_entry_name(&part_path)?;
    let lower = part_path.to_ascii_lowercase();
    if lower
        .split('/')
        .any(|s| s.is_empty() || s.ends_with('.') || s == "_rels")
        || part_path.contains(|c: char| c.is_whitespace() || c.is_control() || "#?%:".contains(c))
    {
        return refuse("not a part name");
    }
    if lower.ends_with(".rels") || part_path.eq_ignore_ascii_case(CONTENT_TYPES) {
        return refuse("add_part writes relationships and content types itself");
    }
    if is_signature_prefix(&part_path) || op.rel_type.contains("/digital-signature/") {
        return refuse("a signature cannot be added as a part");
    }
    if view.stored_name(&part_path).is_some() {
        return Err(OpcError::DuplicatePart(part_path));
    }
    if op.rel_type.trim().is_empty() || !op.content_type.contains('/') {
        return refuse("needs a relationship type URI and a content type");
    }
    let mime = op.content_type.split(';').next().unwrap_or_default();
    let mime = mime.trim().to_ascii_lowercase();
    if mime.ends_with("+xml") || matches!(mime.as_str(), "application/xml" | "text/xml") {
        check_xml(&part_path, &op.bytes)?;
    }

    let parent = op.parent_part.trim_start_matches('/');
    if parent.to_ascii_lowercase().ends_with(".rels") || parent.eq_ignore_ascii_case(CONTENT_TYPES)
    {
        return refuse("its parent_part cannot have relationships");
    }
    let parent_part = match parent {
        "" => String::new(),
        _ => (view.stored_name(parent)).ok_or_else(|| OpcError::PartNotFound(parent.into()))?,
    };
    let mut patch = PackagePatch::default();
    let (types_part, stored) = read(view, CONTENT_TYPES)?;
    let mut types = stored;
    let (rels_part, rels, rels_xml) = read_rels(view, &parent_part)?;
    let rel_id = next_rel_id(&rels);
    let target = relative_target(&parent_part, &part_path);
    match rels_xml {
        Some(xml) => {
            let xml = add_relationship(&xml, &rel_id, &op.rel_type, &target)?;
            patch.replace(rels_part, xml);
        }
        None => {
            const EMPTY: &[u8] = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#;
            const MIME: &str = "application/vnd.openxmlformats-package.relationships+xml";
            let xml = add_relationship(EMPTY, &rel_id, &op.rel_type, &target)?;
            patch.add(rels_part, xml);
            if let ContentTypeUpdate::Updated(xml) =
                ensure_content_type_default(&types, "rels", MIME)?
            {
                types = xml;
            }
        }
    }
    if let Some(xml) = ensure_content_type_override(&types, &part_path, &op.content_type)? {
        types = xml;
    }
    patch.replace(types_part, types);
    patch.add(part_path.as_str(), op.bytes.as_slice());
    Ok((
        patch,
        AddedPart {
            parent_part,
            part_path,
            rel_id,
        },
    ))
}
