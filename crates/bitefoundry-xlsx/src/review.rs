//! Review objects and their worksheet/workbook-owned package parts.
use crate::coords::range_text;
use crate::reader::{self, xml_err, MAIN, STRICT};
use crate::struct_edit::{
    ensure_worksheet_rel_ns, insert_worksheet_child_ordered, rel_uri, splice_container_child,
    strict, WorkingParts,
};
use crate::types::*;
use crate::xml_util::*;
use crate::XlsxWorkbook;
use bitefoundry_opc::{self as opc, rels_path_for, resolve_rel_target};
use quick_xml::name::{Namespace, ResolveResult};
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

type Result<T = ()> = std::result::Result<T, XlsxError>;
type Change = (Range<usize>, String);
const CT: &str = "[Content_Types].xml";
const MS: &str = "http://schemas.microsoft.com/office/2017/10/relationships";
const THREAD: &str = "threadedComment";
const VML_REL: &str = "vmlDrawing";
const REVISION: &str = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision";

fn sheet(wb: &XlsxWorkbook, id: u32) -> Result<&SheetInfo> {
    wb.info
        .sheets
        .iter()
        .find(|s| s.sheet_id == id)
        .ok_or_else(|| XlsxError::SheetNotFound(id.to_string()))
}

fn report(
    s: Option<&SheetInfo>,
    kind: &str,
    action: &str,
    id: String,
    address: Option<String>,
) -> Vec<ObjectChange> {
    vec![ObjectChange {
        kind: kind.into(),
        action: action.into(),
        id,
        address,
        sheet: s.map(|s| s.name.clone()),
    }]
}

fn decode(s: &str) -> Result<String> {
    quick_xml::escape::unescape(s)
        .map(|s| s.into_owned())
        .map_err(|e| xml_err("review", e))
}
fn get(tag: &str, key: &str) -> Result<Option<String>> {
    attr(tag, key).map(decode).transpose()
}
fn required(tag: &str, key: &str) -> Result<String> {
    get(tag, key)?.ok_or_else(|| xml_err("review", format!("missing {key}")))
}
fn coord(tag: &str) -> Result<CellCoord> {
    let addr = required(tag, "ref")?;
    CellCoord::from_a1(&addr).ok_or(XlsxError::InvalidAddress(addr))
}
fn body<'a>(x: &'a str, n: &Element) -> &'a str {
    &x[n.body..n.close]
}
fn descendants<'a>(nodes: &'a [Element], n: &Element) -> &'a [Element] {
    &nodes
        [nodes.partition_point(|e| e.start < n.body)..nodes.partition_point(|e| e.start < n.close)]
}
fn root<'a>(ns: &'a [Element], name: &str) -> Result<&'a Element> {
    ns.first()
        .filter(|e| e.name == name)
        .ok_or_else(|| xml_err("review", format!("expected {name}")))
}
fn child<'a>(ns: &'a [Element], name: &str) -> Option<&'a Element> {
    ns.iter().find(|e| e.depth == 1 && e.name == name)
}
pub(crate) fn append(x: &str, n: &Element, s: String) -> Change {
    if let Some(open) = n.open(x).strip_suffix("/>") {
        (
            n.start..n.end,
            format!("{open}>{s}</{}{}>", prefix(open), n.name),
        )
    } else {
        (n.close..n.close, s)
    }
}

pub(crate) fn related(w: &WorkingParts, owner: &str, kind: &str) -> Result<Option<String>> {
    let mut rid = None;
    let mut header = None;
    if kind == VML_REL {
        reader::walk(owner, &w.xml(owner)?, |path, n| {
            if let Some(e) = n.tag {
                match path {
                    "/worksheet/legacyDrawing" => {
                        rid = Some(reader::relationship_id(owner, e, n.resolver)?)
                    }
                    "/worksheet/legacyDrawingHF" => {
                        header = Some(reader::relationship_id(owner, e, n.resolver)?)
                    }
                    _ => {}
                }
            }
            Ok(())
        })?;
    }
    related_by_ids(w, owner, kind, rid.as_deref(), header.as_deref())
}

/// The target of `kind`. For VML, `rid` is `legacyDrawing` and `header` is
/// `legacyDrawingHF`, which can precede the notes drawing in the rels file.
fn related_by_ids(
    w: &WorkingParts,
    owner: &str,
    kind: &str,
    rid: Option<&str>,
    header: Option<&str>,
) -> Result<Option<String>> {
    for r in w.rels(owner)? {
        if reader::rel_kind(&r) == Some(kind)
            && rid.is_none_or(|id| id == r.id)
            && header != Some(r.id.as_str())
        {
            return Ok(Some(resolve_rel_target(owner, &r.target)?));
        }
    }
    if rid.is_some() {
        return Err(xml_err(owner, "dangling legacyDrawing"));
    }
    Ok(None)
}

pub(crate) fn add_rel(
    w: &mut WorkingParts,
    owner: &str,
    kind: &str,
    target: &str,
) -> Result<String> {
    let id = w.next_rel_id(owner)?;
    let rp = rels_path_for(owner);
    let xml = if w.has(&rp) {
        w.xml(&rp)?
    } else {
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#
            .into()
    };
    let ns = match kind {
        THREAD | "person" => MS,
        _ => rel_uri(strict(&w.xml(owner)?)),
    };
    let ty = format!("{ns}/{kind}");
    let bytes = if kind == "hyperlink" {
        validate_xml10_str(owner, target)?;
        opc::add_external_relationship(xml.as_bytes(), &id, &ty, target)?
    } else {
        opc::add_relationship(xml.as_bytes(), &id, &ty, &format!("/{target}"))?
    };
    w.put(&rp, bytes);
    Ok(id)
}

fn remove_rel(w: &mut WorkingParts, owner: &str, id: &str) -> Result {
    let rp = rels_path_for(owner);
    if let Some(bytes) = opc::remove_relationship_by_id(w.xml(&rp)?.as_bytes(), id)? {
        w.put(&rp, bytes)
    }
    Ok(())
}
fn drop_part(w: &mut WorkingParts, owner: &str, path: &str) -> Result {
    for r in w.rels(owner)? {
        if resolve_rel_target(owner, &r.target)? == path {
            remove_rel(w, owner, &r.id)?;
        }
    }
    if let Some(bytes) = opc::remove_content_type_override(w.xml(CT)?.as_bytes(), path)? {
        w.put(CT, bytes)
    }
    w.remove(path);
    Ok(())
}

pub(crate) fn create_part(w: &mut WorkingParts, owner: &str, kind: &str) -> Result<String> {
    let (stem, ty) = match kind {
        "comments" => (
            "xl/comments",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
        ),
        VML_REL => (
            "xl/drawings/vmlDrawing",
            "application/vnd.openxmlformats-officedocument.vmlDrawing",
        ),
        THREAD => (
            "xl/threadedComments/threadedComment",
            "application/vnd.ms-excel.threadedcomments+xml",
        ),
        "person" => ("xl/persons/person", "application/vnd.ms-excel.person+xml"),
        _ => unreachable!(),
    };
    let ext = if kind == VML_REL { "vml" } else { "xml" };
    let path = (1..)
        .map(|i| {
            if kind == "person" && i == 1 {
                format!("{stem}.xml")
            } else {
                format!("{stem}{i}.{ext}")
            }
        })
        .find(|p| !w.has(p))
        .unwrap();
    let id = add_rel(w, owner, kind, &path)?;
    let ct = w.xml(CT)?;
    let override_type = || opc::ensure_content_type_override(ct.as_bytes(), &path, ty);
    let bytes = if kind == VML_REL {
        match opc::ensure_content_type_default(ct.as_bytes(), ext, ty)? {
            opc::ContentTypeUpdate::Unchanged => None,
            opc::ContentTypeUpdate::Updated(b) => Some(b),
            opc::ContentTypeUpdate::Conflict { .. } => override_type()?,
        }
    } else {
        override_type()?
    };
    if let Some(bytes) = bytes {
        w.put(CT, bytes)
    }
    let xml = match kind {
        "comments" => {
            let ns = if strict(&w.xml(owner)?) { STRICT } else { MAIN };
            format!(r#"<comments xmlns="{ns}"><authors/><commentList/></comments>"#)
        }
        VML_REL => {
            let sheet = w.xml(owner)?;
            let sheet = ensure_worksheet_rel_ns(&sheet, strict(&sheet));
            let p = prefix(root_element(&sheet)?.open(&sheet));
            w.put(
                owner,
                insert_worksheet_child_ordered(
                    &sheet,
                    "legacyDrawing",
                    &format!(r#"<{p}legacyDrawing r:id="{id}"/>"#),
                )?,
            );
            format!(r#"<xml xmlns:v="{VML}" xmlns:x="{EXCEL}"/>"#)
        }
        THREAD => format!(r#"<ThreadedComments xmlns="{THREADED}"/>"#),
        _ => format!(r#"<personList xmlns="{THREADED}"/>"#),
    };
    w.put(&path, xml);
    Ok(path)
}

// Keep the exact attribute name for documents that alias the revision namespace.
struct Note {
    value: LegacyComment,
    author_index: usize,
    uid: Option<(String, String)>,
    span: Range<usize>,
}

fn read_notes(x: &str) -> Result<(Vec<String>, Vec<Note>)> {
    let mut authors = Vec::new();
    let mut notes = Vec::new();
    reader::walk("comments", x, |path, n| {
        match (path, n.tag) {
            ("/comments/authors/author", None) => {
                authors.push(unescape_xstring(&decode(n.content)?))
            }
            ("/comments/commentList/comment", Some(e)) => {
                let tag = &x[n.span.clone()];
                let author_index = required(tag, "authorId")?
                    .parse::<usize>()
                    .map_err(|e| xml_err("comments", e))?;
                let mut uid = None;
                for a in e.attributes() {
                    let a = a.map_err(|e| xml_err("comments", e))?;
                    let (ns, local) = n.resolver.resolve_attribute(a.key);
                    if local.as_ref() == "uid"
                        && (a.key.as_ref() == "uid"
                            || matches!(ns, ResolveResult::Bound(Namespace(REVISION))))
                    {
                        uid = Some((a.key.as_ref().to_string(), required(tag, a.key.as_ref())?));
                    }
                }
                let value = LegacyComment {
                    coord: coord(tag)?,
                    author: authors
                        .get(author_index)
                        .cloned()
                        .ok_or_else(|| xml_err("comments", "invalid authorId"))?,
                    text: String::new(),
                    visible: false,
                };
                notes.push(Note {
                    value,
                    author_index,
                    uid,
                    span: n.span,
                });
            }
            (
                "/comments/commentList/comment/text/t" | "/comments/commentList/comment/text/r/t",
                None,
            ) => {
                notes
                    .last_mut()
                    .unwrap()
                    .value
                    .text
                    .push_str(&unescape_xstring(&decode(n.content)?));
            }
            ("/comments/commentList/comment", None) => notes.last_mut().unwrap().span = n.span,
            _ => {}
        }
        Ok(())
    })?;
    Ok((authors, notes))
}

fn guid(s: &str) -> bool {
    s.len() == 38
        && s.bytes().enumerate().all(|(i, c)| match i {
            0 => c == b'{',
            37 => c == b'}',
            9 | 14 | 19 | 24 => c == b'-',
            _ => c.is_ascii_hexdigit(),
        })
}

/// Match only a top-level thread on the same cell. A conflicting revision UID
/// takes precedence over an author that merely looks like a compatibility name.
pub fn is_threaded_placeholder(
    note: &LegacyComment,
    uid: Option<&str>,
    threads: &[ThreadedComment],
) -> bool {
    note.author.strip_prefix("tc=").is_some_and(|id| {
        guid(id)
            && uid.is_none_or(|u| u.eq_ignore_ascii_case(id))
            && threads.iter().any(|t| {
                t.parent_id.is_none() && t.coord == note.coord && id.eq_ignore_ascii_case(&t.id)
            })
    })
}
impl Note {
    fn placeholder(&self, threads: &[ThreadedComment]) -> bool {
        is_threaded_placeholder(
            &self.value,
            self.uid.as_ref().map(|(_, u)| u.as_str()),
            threads,
        )
    }
}

pub fn comments(wb: &XlsxWorkbook, sheet_id: u32) -> Result<Vec<LegacyComment>> {
    let w = WorkingParts::new(&wb.package);
    let owner = &sheet(wb, sheet_id)?.part_path;
    let d = &wb.parsed[owner];
    let Some(path) = related(&w, owner, "comments")? else {
        return Ok(vec![]);
    };
    let (_, notes) = read_notes(&w.xml(&path)?)?;
    let threads = threaded_comments(wb, sheet_id)?;
    let mut visible = BTreeSet::new();
    let (rid, header) = (
        d.legacy_drawing_rid.as_deref(),
        d.legacy_drawing_hf_rid.as_deref(),
    );
    if let Some(vml) = related_by_ids(&w, owner, VML_REL, rid, header)? {
        let x = w.xml(&vml)?;
        let ns = namespaced_elements(&x)?;
        for shape in note_shapes(&x, &ns) {
            if shape.visible.is_some()
                || attr(shape.shape.open(&x), "style")
                    .is_some_and(|s| s.contains("visibility:visible"))
            {
                visible.insert(shape.coord);
            }
        }
    }
    Ok(notes
        .into_iter()
        .filter(|n| !n.placeholder(&threads))
        .map(|mut n| {
            n.value.visible = visible.contains(&n.value.coord);
            n.value
        })
        .collect())
}

pub(crate) struct NoteShape<'a> {
    pub(crate) shape: &'a Element,
    data: &'a Element,
    pub(crate) coord: CellCoord,
    visible: Option<&'a Element>,
}
pub(crate) fn note_shapes<'a>(
    x: &'a str,
    ns: &'a [Element],
) -> impl Iterator<Item = NoteShape<'a>> {
    ns.iter()
        .filter(|s| s.uri == VML && s.name == "shape" || s.depth == 0 && s.name == "xml")
        .filter_map(move |s| {
            let inner = descendants(ns, s);
            let data = match s.children(inner, "ClientData").find(|d| d.uri == EXCEL) {
                Some(d) if s.uri == VML && attr(d.open(x), "ObjectType") == Some("Note") => d,
                // Old minimal fixtures contain only direct Excel row/column/anchor elements.
                None if inner.iter().all(|e| {
                    e.depth == s.depth + 1
                        && e.uri == EXCEL
                        && matches!(e.name.as_str(), "Row" | "Column" | "Anchor" | "Visible")
                }) =>
                {
                    s
                }
                _ => return None,
            };
            let field = |name| data.children(inner, name).find(|e| e.uri == EXCEL);
            let pos = |name| {
                body(x, field(name)?)
                    .trim()
                    .parse::<u32>()
                    .ok()?
                    .checked_add(1)
            };
            let coord = CellCoord::new(pos("Row")?, pos("Column")?)?;
            Some(NoteShape {
                shape: s,
                data,
                coord,
                visible: field("Visible"),
            })
        })
}

fn edit_vml(
    w: &mut WorkingParts,
    owner: &str,
    c: CellCoord,
    visible: Option<bool>,
    last: bool,
) -> Result {
    let path = match related(w, owner, VML_REL)? {
        Some(p) => p,
        None if visible.is_some() => create_part(w, owner, VML_REL)?,
        None => return Ok(()),
    };
    let x = w.xml(&path)?;
    let ns = namespaced_elements(&x)?;
    let mut changes = vec![];
    let mut found = false;
    let style = |v: bool| if v { "visible" } else { "hidden" };
    for n in note_shapes(&x, &ns).filter(|n| n.coord == c) {
        found = true;
        let s = n.shape;
        if let Some(v) = visible {
            if s.uri == VML {
                let tag = s.open(&x);
                let old = attr(tag, "style").unwrap_or("");
                let mut parts: Vec<_> = old
                    .split(';')
                    .filter(|p| {
                        !p.trim().is_empty() && p.split(':').next().unwrap().trim() != "visibility"
                    })
                    .collect();
                let visibility = format!("visibility:{}", style(v));
                parts.push(&visibility);
                changes.push((
                    s.start..s.body,
                    attribute(tag, "style", Some(&parts.join(";"))),
                ));
            }
            match (n.visible, v) {
                (Some(e), false) => changes.push((e.start..e.end, String::new())),
                (None, true) => changes.push(append(
                    &x,
                    n.data,
                    format!(r#"<x:Visible xmlns:x="{EXCEL}"/>"#),
                )),
                _ => {}
            }
        } else if s.depth == 0 {
            for e in descendants(&ns, s) {
                changes.push((e.start..e.end, String::new()));
            }
        } else {
            changes.push((s.start..s.end, String::new()));
        }
    }
    if let Some(v) = visible.filter(|_| !found) {
        let id = (1025..)
            .map(|i| format!("_x0000_s{i}"))
            .find(|id| !x.contains(id))
            .unwrap();
        let (r, col) = (c.row - 1, c.col - 1);
        let right = (col + 3).min(CellCoord::MAX_COL - 1);
        let bottom = (r + 4).min(CellCoord::MAX_ROW - 1);
        let show = if v { "<x:Visible/>" } else { "" };
        let visibility = style(v);
        // A drawing shared with controls may not define the note shape type.
        let definition = if ns.iter().any(|n| {
            n.uri == VML && n.name == "shapetype" && attr(n.open(&x), "id") == Some("_x0000_t202")
        }) {
            String::new()
        } else {
            format!(
                r#"<v:shapetype xmlns:v="{VML}" xmlns:o="urn:schemas-microsoft-com:office:office"
                id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">
                <v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>"#
            )
        };
        let shape = format!(
            r##"{definition}<v:shape xmlns:v="{VML}" xmlns:x="{EXCEL}" id="{id}" type="#_x0000_t202"
            style="position:absolute;width:108pt;height:60pt;visibility:{visibility}" fillcolor="#ffffe1">
            <v:textbox><div/></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>
            <x:Anchor>{col}, 0, {r}, 0, {right}, 15, {bottom}, 10</x:Anchor><x:AutoFill>False</x:AutoFill>
            <x:Row>{r}</x:Row><x:Column>{col}</x:Column>{show}</x:ClientData></v:shape>"##
        );
        changes.push(append(&x, root(&ns, "xml")?, shape));
    }
    let x = splice(&x, changes);
    if last
        && !namespaced_elements(&x)?.iter().any(|e| {
            e.name == "shape"
                || e.uri == VML
                    && !matches!(e.name.as_str(), "shapetype" | "stroke" | "path")
                    && e.depth == 1
        })
    {
        drop_part(w, owner, &path)?;
        let xml = w.xml(owner)?;
        if let Some(n) = child(&elements(&xml)?, "legacyDrawing") {
            w.put(owner, splice(&xml, vec![(n.start..n.end, String::new())]));
        }
    } else {
        w.put(&path, x)
    }
    Ok(())
}

fn note_text(p: &str, text: &str) -> String {
    let text = xml_escape_text(&escape_xstring(text)).into_owned();
    format!(r#"<{p}text><{p}t xml:space="preserve">{text}</{p}t></{p}text>"#)
}

fn edit_note(
    w: &mut WorkingParts,
    owner: &str,
    c: CellCoord,
    note: Option<&LegacyComment>,
    threads: &[ThreadedComment],
    delete_thread: Option<&str>,
) -> Result {
    let path = match related(w, owner, "comments")? {
        Some(p) => p,
        None if note.is_some() => create_part(w, owner, "comments")?,
        None => return Ok(()),
    };
    let x = w.xml(&path)?;
    let (authors, notes) = read_notes(&x)?;
    let ns = elements(&x)?;
    let list = child(&ns, "commentList").ok_or_else(|| xml_err(&path, "missing commentList"))?;
    let target = notes.iter().find(|n| {
        n.value.coord == c
            && match delete_thread {
                None => !n.placeholder(threads),
                Some(id) => n.placeholder(threads) && n.value.author[3..].eq_ignore_ascii_case(id),
            }
    });
    let Some(note) = note else {
        let Some(old) = target else { return Ok(()) };
        if notes.len() == 1 {
            drop_part(w, owner, &path)?
        } else {
            w.put(&path, splice(&x, vec![(old.span.clone(), String::new())]));
        }
        if !notes
            .iter()
            .any(|n| n.value.coord == c && n.span != old.span)
        {
            edit_vml(w, owner, c, None, notes.len() == 1)?;
        }
        return Ok(());
    };
    let mut changes = vec![];
    let i = authors
        .iter()
        .position(|a| a == &note.author)
        .unwrap_or(authors.len());
    if i == authors.len() {
        let a = child(&ns, "authors").ok_or_else(|| xml_err(&path, "missing authors"))?;
        let p = prefix(a.open(&x));
        changes.push(append(
            &x,
            a,
            format!(
                "<{p}author>{}</{p}author>",
                xml_escape_text(&escape_xstring(&note.author))
            ),
        ));
    }
    if let Some(old) = target {
        let n = ns.iter().find(|n| n.start == old.span.start).unwrap();
        let p = prefix(n.open(&x));
        let tag = attribute(n.open(&x), "authorId", Some(&i.to_string()));
        let text = note_text(p, &note.text);
        if let Some(t) = n.children(&ns, "text").next() {
            changes.push((n.start..n.body, tag));
            changes.push((t.start..t.end, text));
        } else if let Some(open) = tag.strip_suffix("/>") {
            changes.push((old.span.clone(), format!("{open}>{text}</{p}comment>")));
        } else {
            changes.push((n.start..n.body, tag + &text))
        }
    } else {
        let p = prefix(list.open(&x));
        changes.push(append(
            &x,
            list,
            format!(
                r#"<{p}comment ref="{c}" authorId="{i}">{}</{p}comment>"#,
                note_text(p, &note.text)
            ),
        ));
    }
    w.put(&path, splice(&x, changes));
    edit_vml(w, owner, c, Some(note.visible), false)
}

fn modern<'a>(ns: &'a [Element], name: &'a str) -> impl Iterator<Item = &'a Element> {
    ns.iter()
        .filter(move |e| e.depth == 1 && e.name == name && e.uri == THREADED)
}

fn read_people(x: &str) -> Result<Vec<PersonEntry>> {
    let ns = namespaced_elements(x)?;
    modern(&ns, "person")
        .map(|n| {
            let tag = n.open(x);
            Ok(PersonEntry {
                id: required(tag, "id")?,
                display_name: required(tag, "displayName")?,
                user_id: get(tag, "userId")?,
                provider_id: get(tag, "providerId")?,
            })
        })
        .collect()
}

pub fn persons(wb: &XlsxWorkbook) -> Result<Vec<PersonEntry>> {
    let w = WorkingParts::new(&wb.package);
    match related(&w, &wb.workbook_part, "person")? {
        Some(path) => read_people(&w.xml(&path)?),
        None => Ok(vec![]),
    }
}

fn modern_append(x: &str, name: &str, s: String) -> Result<String> {
    let ns = namespaced_elements(x)?;
    let n = root(&ns, name)?;
    if n.uri != THREADED {
        return Err(xml_err(name, "unexpected namespace"));
    }
    let change = if let Some(ext) = modern(&ns, "extLst").next() {
        (ext.start..ext.start, s)
    } else {
        append(x, n, s)
    };
    Ok(splice(x, vec![change]))
}

fn optional_attrs(mut tag: String, fields: &[(&str, Option<&str>)]) -> Result<String> {
    for &(key, value) in fields {
        if let Some(v) = value {
            validate_xml10_str(key, v)?;
            tag = attribute(&tag, key, Some(&xml_escape_attr(v)));
        }
    }
    Ok(tag)
}

fn ensure_person(w: &mut WorkingParts, book: &str, p: &PersonEntry) -> Result<String> {
    let path = match related(w, book, "person")? {
        Some(path) => path,
        None => create_part(w, book, "person")?,
    };
    let x = w.xml(&path)?;
    let people = read_people(&x)?;
    if let Some(old) = people.iter().find(|old| {
        if !p.id.is_empty() {
            old.id.eq_ignore_ascii_case(&p.id)
        } else {
            p.provider_id == old.provider_id
                && p.user_id == old.user_id
                && (p.user_id.is_some() || old.display_name == p.display_name)
        }
    }) {
        return Ok(old.id.clone());
    }
    let id = if p.id.is_empty() {
        next_guid(
            &format!("{book}:{p:?}"),
            &mut people.into_iter().map(|p| p.id).collect(),
        )
    } else if guid(&p.id) {
        p.id.clone()
    } else {
        return Err(xml_err(&path, "invalid person GUID"));
    };
    let pre = prefix(root_element(&x)?.open(&x));
    let person = optional_attrs(
        format!(r#"<{pre}person id="{id}"/>"#),
        &[
            ("displayName", Some(&p.display_name)),
            ("userId", p.user_id.as_deref()),
            ("providerId", p.provider_id.as_deref()),
        ],
    )?;
    w.put(&path, modern_append(&x, "personList", person)?);
    Ok(id)
}

fn read_threads(x: &str, ns: &[Element]) -> Result<Vec<ThreadedComment>> {
    modern(ns, THREAD)
        .map(|n| {
            let tag = n.open(x);
            let text = n
                .children(descendants(ns, n), "text")
                .find(|e| e.uri == THREADED)
                .map(|t| decode(body(x, t)))
                .transpose()?
                .unwrap_or_default();
            Ok(ThreadedComment {
                coord: coord(tag)?,
                id: required(tag, "id")?,
                parent_id: get(tag, "parentId")?,
                person_id: required(tag, "personId")?,
                date_time: get(tag, "dT")?.unwrap_or_default(),
                text,
                done: matches!(attr(tag, "done"), Some("1" | "true")),
            })
        })
        .collect()
}

pub fn threaded_comments(wb: &XlsxWorkbook, sheet_id: u32) -> Result<Vec<ThreadedComment>> {
    let w = WorkingParts::new(&wb.package);
    let Some(path) = related(&w, &sheet(wb, sheet_id)?.part_path, THREAD)? else {
        return Ok(vec![]);
    };
    let x = w.xml(&path)?;
    read_threads(&x, &namespaced_elements(&x)?)
}

fn check_coord(c: CellCoord) -> Result {
    if !c.is_valid() {
        return Err(XlsxError::InvalidAddress(c.to_string()));
    }
    Ok(())
}

pub(crate) fn apply_comment_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &CommentEdit,
) -> Result<Vec<ObjectChange>> {
    use CommentEdit::*;
    let sheet_id = match edit {
        SetNote { sheet_id, .. }
        | DeleteNote { sheet_id, .. }
        | StartThread { sheet_id, .. }
        | ReplyThread { sheet_id, .. }
        | EditThread { sheet_id, .. }
        | SetThreadResolved { sheet_id, .. }
        | DeleteThread { sheet_id, .. } => *sheet_id,
    };
    let s = sheet(wb, sheet_id)?;
    let owner = &s.part_path;
    let path = related(w, owner, THREAD)?;
    let x = match &path {
        Some(p) => w.xml(p)?,
        None => format!(r#"<ThreadedComments xmlns="{THREADED}"/>"#),
    };
    let ns = namespaced_elements(&x)?;
    let threads = read_threads(&x, &ns)?;
    let find = |id: &str| {
        threads
            .iter()
            .position(|t| t.id.eq_ignore_ascii_case(id))
            .ok_or_else(|| xml_err(owner, format!("unknown thread {id}")))
    };
    let (id, c, action) = match edit {
        SetNote { .. } | DeleteNote { .. } => {
            let (c, note, action) = match edit {
                SetNote { note, .. } => (note.coord, Some(note), "set"),
                DeleteNote { coord, .. } => (*coord, None, "delete"),
                _ => unreachable!(),
            };
            check_coord(c)?;
            edit_note(w, owner, c, note, &threads, None)?;
            return Ok(report(
                Some(s),
                "note",
                action,
                c.to_string(),
                Some(c.to_string()),
            ));
        }
        StartThread {
            person,
            text,
            date_time,
            ..
        }
        | ReplyThread {
            person,
            text,
            date_time,
            ..
        } => {
            let (c, parent, action) = match edit {
                StartThread { coord, .. } => (*coord, None, "start"),
                ReplyThread { parent_id, .. } => {
                    let t = &threads[find(parent_id)?];
                    (t.coord, Some(t.id.as_str()), "reply")
                }
                _ => unreachable!(),
            };
            check_coord(c)?;
            validate_xml10_str(owner, text)?;
            let person = ensure_person(w, &wb.workbook_part, person)?;
            let path = match path {
                Some(p) => p,
                None => create_part(w, owner, THREAD)?,
            };
            let id = next_guid(
                &format!("{owner}/{path}:{c}:{person}:{date_time}"),
                &mut threads.iter().map(|t| t.id.clone()).collect(),
            );
            let p = prefix(root_element(&x)?.open(&x));
            let tag = optional_attrs(
                format!(
                    r#"<{p}threadedComment ref="{c}" id="{id}" personId="{}">"#,
                    xml_escape_attr(&person)
                ),
                &[("dT", Some(date_time)), ("parentId", parent)],
            )?;
            let entry = format!(
                "{tag}<{p}text>{}</{p}text></{p}threadedComment>",
                xml_escape_text(text)
            );
            w.put(&path, modern_append(&x, "ThreadedComments", entry)?);
            (id, c, action)
        }
        EditThread { id, .. } | SetThreadResolved { id, .. } | DeleteThread { id, .. } => {
            let i = find(id)?;
            let t = &threads[i];
            let path = path.unwrap();
            let n = modern(&ns, THREAD).nth(i).unwrap();
            let action = match edit {
                EditThread { text, .. } => {
                    validate_xml10_str(owner, text)?;
                    let p = prefix(n.open(&x));
                    let v = xml_escape_text(text);
                    let change =
                        if let Some(e) = n.children(&ns, "text").find(|e| e.uri == THREADED) {
                            if e.open(&x).ends_with("/>") {
                                append(&x, e, v.into_owned())
                            } else {
                                (e.body..e.close, v.into_owned())
                            }
                        } else {
                            let text = format!("<{p}text>{v}</{p}text>");
                            if n.open(&x).ends_with("/>") {
                                append(&x, n, text)
                            } else {
                                (n.body..n.body, text)
                            }
                        };
                    w.put(&path, splice(&x, vec![change]));
                    "edit"
                }
                SetThreadResolved { resolved, .. } => {
                    let tag =
                        attribute(n.open(&x), "done", Some(if *resolved { "1" } else { "0" }));
                    w.put(&path, splice(&x, vec![(n.start..n.body, tag)]));
                    if *resolved {
                        "resolve"
                    } else {
                        "reopen"
                    }
                }
                DeleteThread { .. } => {
                    let mut deleted = BTreeSet::from([id.to_ascii_uppercase()]);
                    loop {
                        let count = deleted.len();
                        for t in &threads {
                            if t.parent_id
                                .as_ref()
                                .is_some_and(|p| deleted.contains(&p.to_ascii_uppercase()))
                            {
                                deleted.insert(t.id.to_ascii_uppercase());
                            }
                        }
                        if deleted.len() == count {
                            break;
                        }
                    }
                    let changes: Vec<_> = threads
                        .iter()
                        .zip(modern(&ns, THREAD))
                        .filter(|(t, _)| deleted.contains(&t.id.to_ascii_uppercase()))
                        .map(|(_, e)| (e.start..e.end, String::new()))
                        .collect();
                    if changes.len() == threads.len() {
                        drop_part(w, owner, &path)?
                    } else {
                        w.put(&path, splice(&x, changes))
                    }
                    if t.parent_id.is_none() {
                        edit_note(w, owner, t.coord, None, &threads, Some(id))?;
                    }
                    "delete"
                }
                _ => unreachable!(),
            };
            (t.id.clone(), t.coord, action)
        }
    };
    Ok(report(Some(s), THREAD, action, id, Some(c.to_string())))
}

/// Duplicating the same sheet repeatedly must allocate distinct IDs even when
/// the source bytes are identical. Keep person and mention references intact.
pub(crate) fn remap_duplicated_threaded_comments(
    xml: &str,
    compat_comments_xml: Option<&str>,
) -> Result<(String, Option<String>)> {
    use std::hash::{BuildHasher, RandomState};
    let ns = namespaced_elements(xml)?;
    let threads = read_threads(xml, &ns)?;
    let mut used = threads.iter().map(|t| t.id.clone()).collect();
    let seed = RandomState::new().hash_one(xml);
    let ids: BTreeMap<_, _> = threads
        .iter()
        .map(|t| {
            (
                t.id.to_ascii_uppercase(),
                next_guid(&format!("{seed}:{}", t.id), &mut used),
            )
        })
        .collect();
    let mut changes = vec![];
    for (t, n) in threads.iter().zip(modern(&ns, THREAD)) {
        let mut tag = attribute(n.open(xml), "id", Some(&ids[&t.id.to_ascii_uppercase()]));
        if let Some(parent) = &t.parent_id {
            let id = ids
                .get(&parent.to_ascii_uppercase())
                .ok_or_else(|| xml_err(THREAD, "missing parent"))?;
            tag = attribute(&tag, "parentId", Some(id));
        }
        changes.push((n.start..n.body, tag));
    }
    let xml = splice(xml, changes);
    let Some(x) = compat_comments_xml else {
        return Ok((xml, None));
    };
    let (authors, notes) = read_notes(x)?;
    let ns = elements(x)?;
    let mut changes = vec![];
    let mut extra = String::new();
    let Some(a) = child(&ns, "authors") else {
        return Ok((xml, Some(x.to_owned())));
    };
    let author_nodes: Vec<_> = a.children(&ns, "author").collect();
    let mut updated = BTreeSet::new();
    // A real note can reference the same author index as a placeholder.
    // Split that author instead of renaming it for every cell.
    let (compat, real): (Vec<_>, Vec<_>) = notes.iter().partition(|n| n.placeholder(&threads));
    let shared: BTreeSet<_> = real.iter().map(|m| m.author_index).collect();
    let mut added = BTreeMap::new();
    for n in compat {
        let new = &ids[&n.value.author[3..].to_ascii_uppercase()];
        let e = &ns[ns.partition_point(|e| e.start < n.span.start)];
        let mut tag = e.open(x).to_string();
        if let Some((k, _)) = &n.uid {
            tag = attribute(&tag, k, Some(new))
        }
        if shared.contains(&n.author_index) {
            let next = authors.len() + added.len();
            let index = added.entry(n.author_index).or_insert_with(|| {
                let p = prefix(a.open(x));
                extra.push_str(&format!("<{p}author>tc={new}</{p}author>"));
                next.to_string()
            });
            tag = attribute(&tag, "authorId", Some(index));
        } else if updated.insert(n.author_index) {
            let author = author_nodes
                .get(n.author_index)
                .ok_or_else(|| xml_err("comments", "missing author"))?;
            changes.push((author.body..author.close, format!("tc={new}")));
        }
        changes.push((e.start..e.body, tag));
    }
    if !extra.is_empty() {
        changes.push(append(x, a, extra))
    }
    Ok((xml, Some(splice(x, changes))))
}

pub(crate) struct Link {
    pub(crate) info: HyperlinkInfo,
    pub(crate) span: Range<usize>,
    pub(crate) body: usize,
}

pub(crate) fn read_links(path: &str, x: &str) -> Result<Vec<Link>> {
    let mut links = vec![];
    reader::walk(path, x, |name, n| {
        if name == "/worksheet/hyperlinks/hyperlink" {
            if let Some(e) = n.tag {
                let tag = &x[n.span.clone()];
                let addr = required(tag, "ref")?;
                let field =
                    |key| reader::attr(path, e, key).map(|v| v.map(|s| unescape_xstring(&s)));
                let info = HyperlinkInfo {
                    range: CellRange::parse(&addr).ok_or(XlsxError::InvalidAddress(addr))?,
                    rel_id: reader::relationship_id(path, e, n.resolver).ok(),
                    target: None,
                    location: field("location")?,
                    display: field("display")?,
                    tooltip: field("tooltip")?,
                };
                links.push(Link {
                    info,
                    body: n.span.end,
                    span: n.span,
                });
            } else {
                links.last_mut().unwrap().span = n.span;
            }
        }
        Ok(())
    })?;
    Ok(links)
}

pub(crate) fn external_links(w: &WorkingParts, path: &str) -> Result<BTreeMap<String, String>> {
    Ok(w.all_rels(path)?
        .into_iter()
        .filter(|r| {
            reader::rel_kind(r) == Some("hyperlink")
                && r.target_mode
                    .as_ref()
                    .is_some_and(|m| m.eq_ignore_ascii_case("External"))
        })
        .map(|r| (r.id, r.target))
        .collect())
}

pub fn hyperlinks(wb: &XlsxWorkbook, sheet_id: u32) -> Result<Vec<HyperlinkInfo>> {
    let path = &sheet(wb, sheet_id)?.part_path;
    let d = &wb.parsed[path];
    if !d.has_hyperlinks {
        return Ok(vec![]);
    }
    if let Some(links) = d.hyperlinks.get() {
        return Ok(links.clone());
    }
    let w = WorkingParts::new(&wb.package);
    let external = external_links(&w, path)?;
    let links: Vec<_> = read_links(path, &w.xml(path)?)?
        .into_iter()
        .map(|mut l| {
            l.info.target = l
                .info
                .rel_id
                .as_ref()
                .and_then(|id| external.get(id))
                .cloned();
            l.info
        })
        .collect();
    Ok(d.hyperlinks.get_or_init(|| links).clone())
}

// As in styles::subtract, take the full-width strips first, then the sides
// between them. An untouched rectangle is distinct from an empty remainder.
fn subtract(rect: CellRange, cut: CellRange) -> Option<Vec<CellRange>> {
    let (a, b) = (rect.start, rect.end);
    let (top, left) = (a.row.max(cut.start.row), a.col.max(cut.start.col));
    let (bottom, right) = (b.row.min(cut.end.row), b.col.min(cut.end.col));
    if top > bottom || left > right {
        return None;
    }
    Some(
        [
            (a.row, a.col, top - 1, b.col),
            (top, a.col, bottom, left - 1),
            (top, right + 1, bottom, b.col),
            (bottom + 1, a.col, b.row, b.col),
        ]
        .into_iter()
        .filter(|&(r, c, y, x)| r <= y && c <= x)
        .map(|(r, c, y, x)| {
            CellRange::new(CellCoord { row: r, col: c }, CellCoord { row: y, col: x })
        })
        .collect(),
    )
}

pub(crate) fn subtract_range_from_hyperlinks(
    w: &mut WorkingParts,
    sheet_part: &str,
    range: CellRange,
) -> Result {
    cut_links(w, sheet_part, range, false)
}

fn cut_links(w: &mut WorkingParts, sheet_part: &str, range: CellRange, replacing: bool) -> Result {
    if !range.is_valid() {
        return Err(XlsxError::InvalidAddress(range_text(range)));
    }
    let x = w.xml(sheet_part)?;
    let links = read_links(sheet_part, &x)?;
    let mut changes = vec![];
    let mut removed = BTreeSet::new();
    let mut kept = BTreeSet::new();
    let mut empty = true;
    for l in links {
        let mut survives = true;
        if let Some(rest) = subtract(l.info.range, range) {
            survives = !rest.is_empty();
            let mut snippets = String::new();
            for r in rest {
                snippets.push_str(&attribute(
                    &x[l.span.start..l.body],
                    "ref",
                    Some(&range_text(r)),
                ));
                snippets.push_str(&x[l.body..l.span.end]);
            }
            changes.push((l.span, snippets));
        }
        empty &= !survives;
        if let Some(id) = l.info.rel_id {
            if survives {
                kept.insert(id);
            } else {
                removed.insert(id);
            }
        }
    }
    if changes.is_empty() {
        return Ok(());
    }
    if empty && !replacing {
        let ns = elements(&x)?;
        if let Some(n) = child(&ns, "hyperlinks") {
            if !descendants(&ns, n)
                .iter()
                .any(|e| e.depth == 2 && e.name != "hyperlink")
            {
                changes = vec![(n.start..n.end, String::new())];
            }
        }
    }
    w.put(sheet_part, splice(&x, changes));
    let external = external_links(w, sheet_part)?;
    for id in removed.difference(&kept) {
        if external.contains_key(id) {
            remove_rel(w, sheet_part, id)?;
        }
    }
    Ok(())
}

pub(crate) fn apply_link_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &LinkEdit,
) -> Result<Vec<ObjectChange>> {
    let (s, r, link) = match edit {
        LinkEdit::Upsert { sheet_id, link } => (sheet(wb, *sheet_id)?, link.range, Some(link)),
        LinkEdit::Delete { sheet_id, range } => (sheet(wb, *sheet_id)?, *range, None),
    };
    let path = &s.part_path;
    let address = range_text(r);
    let mut id = address.clone();
    let mut action = "delete";
    let mut rid = None;
    if let Some(link) = link {
        if !r.is_valid()
            || link.target.as_deref() == Some("")
            || link.target.is_none() && link.location.as_deref().is_none_or(str::is_empty)
        {
            return Err(XlsxError::InvalidAddress(address));
        }
        if let Some(target) = &link.target {
            id = add_rel(w, path, "hyperlink", target)?;
            rid = Some(id.as_str());
        }
    }
    if let Some(link) = link {
        cut_links(w, path, r, true)?;
        let mut x = w.xml(path)?;
        if rid.is_some() {
            x = ensure_worksheet_rel_ns(&x, strict(&x))
        }
        let p = prefix(root_element(&x)?.open(&x));
        let tag = optional_attrs(
            format!(r#"<{p}hyperlink ref="{address}"/>"#),
            &[
                ("r:id", rid),
                (
                    "location",
                    link.location.as_deref().map(escape_xstring).as_deref(),
                ),
                (
                    "display",
                    link.display.as_deref().map(escape_xstring).as_deref(),
                ),
                (
                    "tooltip",
                    link.tooltip.as_deref().map(escape_xstring).as_deref(),
                ),
            ],
        )?;
        w.put(
            path,
            splice_container_child(&x, "hyperlinks", &format!("<{p}hyperlinks>"), &tag)?,
        );
        action = "upsert";
    } else {
        subtract_range_from_hyperlinks(w, path, r)?;
    }
    Ok(report(Some(s), "hyperlink", action, id, Some(address)))
}

pub(crate) fn apply_protection_edit(
    w: &mut WorkingParts,
    wb: &XlsxWorkbook,
    edit: &ProtectionEdit,
    force_unprotect: bool,
) -> Result<Vec<ObjectChange>> {
    use ProtectionEdit::*;
    let s = match edit {
        SetSheet { sheet_id, .. } | ClearSheet { sheet_id } => Some(sheet(wb, *sheet_id)?),
        _ => None,
    };
    let (path, name) = match s {
        Some(s) => (&s.part_path, "sheetProtection"),
        None => (&wb.workbook_part, "workbookProtection"),
    };
    let x = w.xml(path)?;
    let ns = elements(&x)?;
    let old = child(&ns, name);
    let flags: &[(&str, bool)] = match edit {
        SetSheet { protection: p, .. } => &[
            ("sheet", p.protected),
            ("selectLockedCells", p.select_locked_cells),
            ("selectUnlockedCells", p.select_unlocked_cells),
            ("formatCells", p.format_cells),
            ("formatColumns", p.format_columns),
            ("formatRows", p.format_rows),
            ("insertColumns", p.insert_columns),
            ("deleteColumns", p.delete_columns),
            ("objects", p.objects),
            ("scenarios", p.scenarios),
            ("insertRows", p.insert_rows),
            ("deleteRows", p.delete_rows),
            ("sort", p.sort),
            ("autoFilter", p.auto_filter),
        ],
        SetWorkbook { protection: p } => &[
            ("lockStructure", p.lock_structure),
            ("lockWindows", p.lock_windows),
        ],
        _ if !force_unprotect => {
            return Err(match s {
                Some(s) => XlsxError::ProtectedSheet {
                    sheet: s.name.clone(),
                    coord: None,
                },
                None => XlsxError::ProtectedWorkbook,
            })
        }
        _ => &[],
    };
    if let Some(e) = old.filter(|_| !force_unprotect && !flags.is_empty()) {
        // Absent attributes take their OOXML defaults; a set flag always restricts more.
        let on = |key: &str| {
            attr(e.open(&x), key).map_or(
                matches!(
                    key,
                    "formatCells"
                        | "formatColumns"
                        | "formatRows"
                        | "insertColumns"
                        | "insertRows"
                        | "insertHyperlinks"
                        | "deleteColumns"
                        | "deleteRows"
                        | "sort"
                        | "autoFilter"
                        | "pivotTables"
                ),
                |v| matches!(v, "1" | "true" | "on"),
            )
        };
        let active = match s {
            Some(_) => on("sheet"),
            None => on("lockStructure") || on("lockWindows"),
        };
        if active && flags.iter().any(|&(key, value)| on(key) && !value) {
            return Err(match s {
                Some(s) => XlsxError::ProtectedSheet {
                    sheet: s.name.clone(),
                    coord: None,
                },
                None => XlsxError::ProtectedWorkbook,
            });
        }
    }
    let action = if flags.is_empty() {
        if let Some(e) = old {
            w.put(path, splice(&x, vec![(e.start..e.end, String::new())]))
        }
        "clear"
    } else {
        let root = root_element(&x)?;
        let p = prefix(root.open(&x));
        let mut tag = old.map_or_else(|| format!("<{p}{name}/>"), |e| e.open(&x).to_string());
        // reader::flag applies a default only when the attribute is absent.
        for &(key, value) in flags {
            tag = attribute(&tag, key, Some(if value { "1" } else { "0" }));
        }
        let xml = if let Some(e) = old {
            splice(&x, vec![(e.start..e.body, tag)])
        } else if s.is_some() {
            insert_worksheet_child_ordered(&x, name, &tag)?
        } else {
            let pos = ns
                .iter()
                .find(|e| {
                    e.depth == 1
                        && !matches!(
                            e.name.as_str(),
                            "" | "fileVersion" | "fileSharing" | "workbookPr"
                        )
                })
                .map_or(root.close, |e| e.start);
            splice(&x, vec![(pos..pos, tag)])
        };
        w.put(path, xml);
        "set"
    };
    Ok(report(s, name, action, path.clone(), None))
}

#[cfg(test)]
mod tests {
    use super::*;
    use CommentEdit::*;
    use ProtectionEdit::*;

    const S: &str = "xl/worksheets/sheet1.xml";
    const C: &str = "xl/comments1.xml";
    const V: &str = "xl/drawings/vmlDrawing1.vml";
    const T: &str = "xl/threadedComments/threadedComment1.xml";
    const P: &str = "xl/persons/person.xml";
    const DT: &str = "2026-12-14T05:00:00Z";
    const URL: &str = "https://example.org/?q=one&n=2";

    fn reopen(w: &WorkingParts) -> Result<XlsxWorkbook> {
        let mut patch = opc::PackagePatch::default();
        for (path, bytes) in &w.parts {
            match bytes {
                None => patch.remove(path),
                Some(b) if w.package.has_part(path) => patch.replace(path, b.clone()),
                Some(b) => patch.add(path, b.clone()),
            };
        }
        XlsxWorkbook::from_bytes(w.package.save_patched_to_bytes(&patch)?, Default::default())
    }
    fn range(s: &str) -> CellRange {
        CellRange::parse(s).unwrap()
    }
    fn note(c: &str, visible: bool) -> LegacyComment {
        LegacyComment {
            coord: range(c).start,
            author: "A & B".into(),
            text: " <한> _x000D_ &\r\n".into(),
            visible,
        }
    }
    fn set(c: &str, visible: bool) -> CommentEdit {
        SetNote {
            sheet_id: 1,
            note: note(c, visible),
        }
    }
    fn delete(c: &str) -> CommentEdit {
        DeleteNote {
            sheet_id: 1,
            coord: range(c).start,
        }
    }
    fn person() -> PersonEntry {
        PersonEntry {
            id: String::new(),
            display_name: "Kim & Lee".into(),
            user_id: Some("abc".into()),
            provider_id: Some("org".into()),
        }
    }
    fn start() -> CommentEdit {
        StartThread {
            sheet_id: 1,
            coord: range("C4").start,
            person: person(),
            text: "<Hello & everyone>".into(),
            date_time: DT.into(),
        }
    }
    fn upsert(addr: &str, url: Option<&str>) -> LinkEdit {
        LinkEdit::Upsert {
            sheet_id: 1,
            link: HyperlinkInfo {
                range: range(addr),
                rel_id: Some("stale".into()),
                target: url.map(str::to_string),
                location: Some("'Sheet 1'!D4".into()),
                display: Some("A & B".into()),
                tooltip: Some("\"_x0041_\"".into()),
            },
        }
    }

    #[test]
    fn notes_reuse_author_update_visibility_and_remove_owned_parts() -> Result {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        for edit in [set("C4", true), set("B2", false)] {
            apply_comment_edit(&mut w, &wb, &edit)?;
        }
        assert_eq!(w.xml(C)?.matches("<author>").count(), 1);
        assert!(w.xml(V)?.contains("<x:Row>3</x:Row><x:Column>2</x:Column>"));
        assert!(w
            .xml(V)?
            .contains("<x:Anchor>2, 0, 3, 0, 5, 15, 7, 10</x:Anchor>"));
        assert!(w.xml(CT)?.contains("Extension=\"vml\""));
        assert!(w.xml(CT)?.contains("/xl/comments1.xml"));
        assert!(w.xml(S)?.contains("xmlns:r="));
        assert_eq!(
            reopen(&w)?.comments(1)?,
            [note("C4", true), note("B2", false)]
        );
        w.put(
            V,
            w.xml(V)?.replace("2, 0, 3, 0, 5, 15", "3, 9, 1, 7, 6, 31"),
        );
        apply_comment_edit(&mut w, &wb, &set("C4", false))?;
        assert!(w.xml(V)?.contains("3, 9, 1, 7, 6, 31"));
        assert!(!w.xml(V)?.contains("x:Visible"));
        apply_comment_edit(&mut w, &wb, &delete("B2"))?;
        let wb = reopen(&w)?;
        assert_eq!(wb.comments(1)?, [note("C4", false)]);
        let mut w = WorkingParts::new(&wb.package);
        apply_comment_edit(&mut w, &wb, &delete("C4"))?;
        assert!(!w.has(C) && !w.has(V));
        assert!(w.all_rels(S)?.is_empty());
        assert!(!w.xml(S)?.contains("legacyDrawing"));
        assert!(!w.xml(CT)?.contains("comments1.xml"));
        assert!(reopen(&w)?.comments(1)?.is_empty());
        Ok(())
    }

    #[test]
    fn deleting_last_note_keeps_controls_and_header_drawing() -> Result {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        let header = add_rel(&mut w, S, VML_REL, "xl/header.vml")?;
        w.put("xl/header.vml", "<xml/>");
        w.put(
            S,
            ensure_worksheet_rel_ns(&w.xml(S)?, false).replace(
                "</worksheet>",
                &format!(r#"<legacyDrawingHF r:id="{header}"/></worksheet>"#),
            ),
        );
        apply_comment_edit(&mut w, &wb, &set("C4", false))?;
        let button = r#"<v:shape id="b"><x:ClientData ObjectType="Button"><x:Row>3</x:Row><x:Column>2</x:Column></x:ClientData></v:shape>"#;
        w.put(V, w.xml(V)?.replace("</xml>", &format!("{button}</xml>")));
        apply_comment_edit(&mut w, &wb, &set("C4", true))?;
        apply_comment_edit(&mut w, &wb, &delete("C4"))?;
        assert!(!w.has(C));
        assert!(w.xml(V)?.contains(button));
        assert!(!w.xml(V)?.contains("ObjectType=\"Note\""));
        assert!(w.xml(S)?.contains("<legacyDrawing "));
        assert_eq!(related(&w, S, VML_REL)?.as_deref(), Some(V));
        assert_eq!(w.xml("xl/header.vml")?, "<xml/>");
        assert_eq!(w.all_rels(S)?.len(), 2);
        Ok(())
    }

    #[test]
    fn minimal_vml_and_rich_text_with_aliases() -> Result {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        apply_comment_edit(&mut w, &wb, &set("C4", false))?;
        w.put(C,format!(r#"<s:comments xmlns:s="{MAIN}"><s:authors><s:author>_x0041_</s:author></s:authors>
            <s:commentList><s:comment ref="C4" authorId="0" custom="1"><s:text><s:r><s:t>one &amp; </s:t></s:r><s:r><s:t>two_x000A_</s:t></s:r></s:text><s:extLst/></s:comment></s:commentList></s:comments>"#));
        w.put(V,format!(r#"<xml xmlns:y="{EXCEL}"><y:Row>3</y:Row><y:Column>2</y:Column><y:Anchor>2,0,3,0,5,0,7,0</y:Anchor></xml>"#));
        let notes = reopen(&w)?.comments(1)?;
        assert_eq!(notes[0].author, "A");
        assert_eq!(notes[0].text, "one & two\n");
        apply_comment_edit(&mut w, &wb, &set("C4", true))?;
        assert_eq!(reopen(&w)?.comments(1)?, [note("C4", true)]);
        assert!(w.xml(C)?.contains("custom=\"1\"") && w.xml(C)?.contains("<s:extLst/>"));
        assert!(w.xml(V)?.contains("2,0,3,0,5,0,7,0"));
        apply_comment_edit(&mut w, &wb, &delete("C4"))?;
        assert!(!w.has(V));
        Ok(())
    }

    #[test]
    fn threads_edit_reply_resolve_reopen_and_gc_keep_people() -> Result {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        let id = apply_comment_edit(&mut w, &wb, &start())?[0].id.clone();
        let reply = ReplyThread {
            sheet_id: 1,
            parent_id: id.clone(),
            person: person(),
            text: "reply".into(),
            date_time: DT.into(),
        };
        let reply_id = apply_comment_edit(&mut w, &wb, &reply)?[0].id.clone();
        assert!(guid(&id) && guid(&reply_id) && id != reply_id);
        let opened = reopen(&w)?;
        let people = opened.persons()?;
        assert_eq!(people.len(), 1);
        assert!(guid(&people[0].id));
        assert_eq!(people[0].display_name, person().display_name);
        let threads = opened.threaded_comments(1)?;
        assert_eq!(threads[0].text, "<Hello & everyone>");
        assert_eq!(threads[1].parent_id.as_ref(), Some(&id));
        assert_eq!(threads[1].person_id, people[0].id);
        assert!(w
            .xml(CT)?
            .contains("application/vnd.ms-excel.threadedcomments+xml"));
        assert!(w.xml(CT)?.contains("application/vnd.ms-excel.person+xml"));
        assert_eq!(w.rels(S)?[0].rel_type, format!("{MS}/{THREAD}"));
        apply_comment_edit(
            &mut w,
            &wb,
            &EditThread {
                sheet_id: 1,
                id: id.clone(),
                text: "new & text".into(),
            },
        )?;
        for resolved in [true, false] {
            apply_comment_edit(
                &mut w,
                &wb,
                &SetThreadResolved {
                    sheet_id: 1,
                    id: id.clone(),
                    resolved,
                },
            )?;
            let list = reopen(&w)?.threaded_comments(1)?;
            assert_eq!(list[0].done, resolved);
            assert_eq!(list[0].text, "new & text");
            assert_eq!(list[0].date_time, DT);
            assert_eq!(list[0].id, id);
            assert_eq!(list[1], threads[1]);
        }
        apply_comment_edit(&mut w, &wb, &DeleteThread { sheet_id: 1, id })?;
        assert!(!w.has(T) && w.has(P));
        assert!(!w.xml(CT)?.contains("threadedcomments+xml"));
        assert!(w.all_rels(S)?.is_empty());
        assert_eq!(reopen(&w)?.persons()?, people);
        Ok(())
    }

    #[test]
    fn duplicate_threads_remap_only_verified_compatibility_notes() -> Result {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        let id = apply_comment_edit(&mut w, &wb, &start())?[0].id.clone();
        let reply = ReplyThread {
            sheet_id: 1,
            parent_id: id.clone(),
            person: person(),
            text: "reply".into(),
            date_time: DT.into(),
        };
        let reply_id = apply_comment_edit(&mut w, &wb, &reply)?[0].id.clone();
        apply_comment_edit(&mut w, &wb, &set("C4", false))?;
        let compat = format!(
            r#"<comments xmlns="{MAIN}" xmlns:rev="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"><authors><author>tc={id}</author><author>A</author></authors><commentList>
        <comment authorId="0" ref="C4" rev:uid="{id}"><text><t>placeholder</t></text></comment>
        <comment authorId="1" ref="C4"><text><t>real</t></text></comment>
        <comment authorId="0" ref="C4" rev:uid="{reply_id}"><text><t>different uid</t></text></comment>
        <comment authorId="0" ref="A3"><text><t>different ref</t></text></comment>
        </commentList></comments>"#
        );
        w.put(C, compat.clone());
        let notes = reopen(&w)?.comments(1)?;
        assert_eq!(
            notes.iter().map(|n| n.text.as_str()).collect::<Vec<_>>(),
            ["real", "different uid", "different ref"]
        );
        let x = w.xml(T)?;
        let (copy, legacy) = remap_duplicated_threaded_comments(&x, Some(&compat))?;
        assert_ne!(remap_duplicated_threaded_comments(&x, None)?.0, copy);
        let list = read_threads(&copy, &namespaced_elements(&copy)?)?;
        assert_ne!(list[0].id, id);
        assert_ne!(list[1].id, reply_id);
        assert_eq!(list[1].parent_id.as_ref(), Some(&list[0].id));
        assert_eq!(list[0].person_id, reopen(&w)?.persons()?[0].id);
        let legacy = legacy.unwrap();
        assert!(legacy.contains(&format!("tc={}", list[0].id)));
        assert!(legacy.contains(&format!("rev:uid=\"{}\"", list[0].id)));
        assert!(legacy.contains(&format!("rev:uid=\"{reply_id}\"")));
        w.put(C, legacy);
        w.put(T, copy);
        assert_eq!(reopen(&w)?.comments(1)?, notes);
        apply_comment_edit(
            &mut w,
            &wb,
            &DeleteThread {
                sheet_id: 1,
                id: list[0].id.clone(),
            },
        )?;
        assert!(!w.xml(C)?.contains("placeholder"));
        assert_eq!(reopen(&w)?.comments(1)?, notes);
        Ok(())
    }

    #[test]
    fn threaded_aliases_ignore_foreign_elements() -> Result {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        let id = apply_comment_edit(&mut w, &wb, &start())?[0].id.clone();
        let person_id = reopen(&w)?.persons()?[0].id.clone();
        w.put(T,format!(r#"<m:ThreadedComments xmlns:m="{THREADED}"><threadedComment/><m:threadedComment ref="C4" id="{id}" personId="{person_id}" dT="{DT}" done="1"><m:text/><m:extLst/></m:threadedComment></m:ThreadedComments>"#));
        w.put(P,format!(r#"<m:personList xmlns:m="{THREADED}"><person/><m:person id="{person_id}" displayName="Sam"/></m:personList>"#));
        apply_comment_edit(
            &mut w,
            &wb,
            &EditThread {
                sheet_id: 1,
                id,
                text: "edited".into(),
            },
        )?;
        let opened = reopen(&w)?;
        assert_eq!(opened.persons()?[0].display_name, "Sam");
        let list = opened.threaded_comments(1)?;
        assert_eq!(list.len(), 1);
        assert!(list[0].done);
        assert_eq!(list[0].text, "edited");
        assert!(w.xml(T)?.contains("<m:extLst/>"));
        Ok(())
    }

    #[test]
    fn shared_external_links_split_and_gc_including_internal_replacement() -> Result {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        apply_comment_edit(&mut w, &wb, &start())?;
        let rp = rels_path_for(S);
        w.put(&rp, format!("\u{feff}{}", w.xml(&rp)?));
        apply_link_edit(&mut w, &wb, &upsert("A1:C3", Some(URL)))?;
        assert_eq!(w.all_rels(S)?[1].id, "rId2");
        assert_eq!(w.all_rels(S)?[1].target_mode.as_deref(), Some("External"));
        let sheet = w
            .xml(S)?
            .replace("xmlns:r=", "xmlns:h=")
            .replace("r:id=", "h:id=")
            .replace("<hyperlinks>", "<hyperlinks custom='container'>")
            .replace("<hyperlink ", "<hyperlink custom='yes' ");
        w.put(S, sheet);
        subtract_range_from_hyperlinks(&mut w, S, range("B2"))?;
        let links = reopen(&w)?.hyperlinks(1)?;
        assert_eq!(
            links
                .iter()
                .map(|l| range_text(l.range))
                .collect::<Vec<_>>(),
            ["A1:C1", "A2", "C2", "A3:C3"]
        );
        assert_eq!(w.xml(S)?.matches("custom='yes'").count(), 4);
        for l in links {
            assert_eq!(l.target.as_deref(), Some(URL));
            assert_eq!(l.display.as_deref(), Some("A & B"));
            assert_eq!(l.tooltip.as_deref(), Some("\"_x0041_\""));
            assert_eq!(l.rel_id.as_deref(), Some("rId2"));
        }
        apply_link_edit(
            &mut w,
            &wb,
            &LinkEdit::Delete {
                sheet_id: 1,
                range: range("A1:C2"),
            },
        )?;
        assert_eq!(w.all_rels(S)?.len(), 2);
        apply_link_edit(&mut w, &wb, &upsert("A3:C3", None))?;
        assert!(w.xml(S)?.contains("custom='container'"));
        assert_eq!(w.all_rels(S)?.len(), 1);
        let links = reopen(&w)?.hyperlinks(1)?;
        assert_eq!(links.len(), 1);
        assert!(links[0].rel_id.is_none() && links[0].target.is_none());
        assert_eq!(links[0].location.as_deref(), Some("'Sheet 1'!D4"));
        subtract_range_from_hyperlinks(&mut w, S, range("A1:C3"))?;
        assert!(!w.xml(S)?.contains("hyperlinks"));
        assert!(reopen(&w)?.hyperlinks(1)?.is_empty());
        Ok(())
    }

    #[test]
    fn separate_sheets_share_only_people_and_keep_independent_protection() -> Result {
        let base = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&base.package);
        crate::struct_edit::apply_sheet_edit(
            &mut w,
            &SheetEdit::Add {
                name: "Other".into(),
                after_sheet_id: Some(1),
                sheet_id: Some(7),
            },
            false,
        )?;
        let wb = reopen(&w)?;
        let mut w = WorkingParts::new(&wb.package);
        let mut ids = vec![];
        let protection = SheetProtection {
            protected: true,
            objects: true,
            ..Default::default()
        };
        for sheet_id in [1, 7] {
            let thread = StartThread {
                sheet_id,
                coord: range("C4").start,
                person: person(),
                text: "same".into(),
                date_time: DT.into(),
            };
            ids.push(apply_comment_edit(&mut w, &wb, &thread)?[0].id.clone());
            apply_comment_edit(
                &mut w,
                &wb,
                &SetNote {
                    sheet_id,
                    note: note("A1", false),
                },
            )?;
            apply_protection_edit(
                &mut w,
                &wb,
                &SetSheet {
                    sheet_id,
                    protection,
                },
                false,
            )?;
        }
        assert_ne!(ids[0], ids[1]);
        assert!(w.has("xl/comments2.xml") && w.has("xl/drawings/vmlDrawing2.vml"));
        apply_protection_edit(&mut w, &wb, &ClearSheet { sheet_id: 1 }, true)?;
        apply_comment_edit(
            &mut w,
            &wb,
            &DeleteThread {
                sheet_id: 1,
                id: ids[0].clone(),
            },
        )?;
        apply_comment_edit(&mut w, &wb, &delete("A1"))?;
        let wb = reopen(&w)?;
        assert_eq!(wb.sheet_protection("Other")?, protection);
        assert!(!wb.sheet_protection("Sheet1")?.protected);
        assert_eq!(wb.comments(7)?, [note("A1", false)]);
        assert_eq!(wb.persons()?.len(), 1);
        let remaining = wb.threaded_comments(7)?;
        assert_eq!(remaining[0].id, ids[1]);
        assert_eq!(remaining[0].person_id, wb.persons()?[0].id);
        Ok(())
    }

    #[test]
    fn strict_prefixed_sheet_allocates_around_existing_external_links() -> Result {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        w.put(
            S,
            format!(r#"<m:worksheet xmlns:m="{STRICT}"><m:sheetData/><m:extLst/></m:worksheet>"#),
        );
        apply_link_edit(&mut w, &wb, &upsert("F2", Some(URL)))?;
        apply_comment_edit(&mut w, &wb, &set("C4", true))?;
        let xml = w.xml(S)?;
        assert!(xml.contains(&format!("xmlns:r=\"{}\"", reader::STRICT_REL)));
        assert!(xml.contains("<m:hyperlinks><m:hyperlink "));
        assert!(xml.contains("<m:legacyDrawing r:id=\"rId3\"/><m:extLst/>"));
        assert!(w
            .rels(S)?
            .iter()
            .all(|r| r.rel_type.starts_with(reader::STRICT_REL)));
        let wb = reopen(&w)?;
        assert_eq!(wb.comments(1)?, [note("C4", true)]);
        assert_eq!(wb.hyperlinks(1)?[0].target.as_deref(), Some(URL));
        Ok(())
    }

    #[test]
    fn protection_flags_order_passwords_and_scoped_force() -> Result {
        let wb = XlsxWorkbook::create_blank()?;
        let mut w = WorkingParts::new(&wb.package);
        let book = &wb.workbook_part;
        w.put(
            book,
            w.xml(book)?
                .replace("<bookViews>", "<workbookPr/><bookViews>"),
        );
        w.put(
            S,
            w.xml(S)?
                .replace("</worksheet>", "<sheetCalcPr/><pageMargins/></worksheet>"),
        );
        let sheet = SheetProtection {
            protected: true,
            objects: true,
            select_locked_cells: true,
            format_columns: true,
            insert_rows: true,
            delete_columns: true,
            auto_filter: true,
            ..Default::default()
        };
        let workbook = WorkbookProtection {
            lock_structure: true,
            lock_windows: false,
        };
        let edits = [
            SetSheet {
                sheet_id: 1,
                protection: sheet,
            },
            SetWorkbook {
                protection: workbook,
            },
        ];
        for e in &edits {
            apply_protection_edit(&mut w, &wb, e, false)?;
        }
        assert!(w.xml(book)?.contains("<workbookPr/><workbookProtection "));
        assert!(w.xml(book)?.contains("/><bookViews>"));
        assert!(w.xml(S)?.contains("<sheetCalcPr/><sheetProtection "));
        assert!(w.xml(S)?.contains("/><pageMargins/>"));
        let password="algorithmName='SHA-512' hashValue='hash' saltValue='salt' spinCount='100' custom='unchanged'";
        let book_pw="workbookPassword='ABCD' workbookHashValue='hash' workbookSaltValue='salt' workbookAlgorithmName='SHA-512' lockRevision='1'";
        w.put(
            S,
            w.xml(S)?
                .replace(
                    "<sheetProtection ",
                    &format!("<sheetProtection {password} "),
                )
                .replace("formatCells=\"0\"", "formatCells=\"1\""),
        );
        w.put(
            book,
            w.xml(book)?
                .replace(
                    "<workbookProtection ",
                    &format!("<workbookProtection {book_pw} "),
                )
                .replace("lockWindows=\"0\"", "lockWindows=\"1\""),
        );
        let locked = w.parts.clone();
        for e in &edits {
            assert!(apply_protection_edit(&mut w, &wb, e, false).is_err());
        }
        assert_eq!(w.parts, locked);
        for e in &edits {
            apply_protection_edit(&mut w, &wb, e, true)?;
        }
        assert!(w.xml(S)?.contains(password));
        assert!(w.xml(book)?.contains(book_pw));
        let opened = reopen(&w)?;
        assert_eq!(opened.sheet_protection("Sheet1")?, sheet);
        assert_eq!(opened.workbook_protection(), workbook);
        let clear = ClearSheet { sheet_id: 1 };
        let untouched = w.parts.clone();
        assert!(matches!(
            apply_protection_edit(&mut w, &wb, &clear, false),
            Err(XlsxError::ProtectedSheet { .. })
        ));
        assert!(matches!(
            apply_protection_edit(&mut w, &wb, &ClearWorkbook, false),
            Err(XlsxError::ProtectedWorkbook)
        ));
        assert_eq!(w.parts, untouched);
        apply_protection_edit(&mut w, &wb, &clear, true)?;
        assert!(!w.xml(S)?.contains("sheetProtection"));
        assert!(w.xml(book)?.contains(book_pw));
        apply_protection_edit(&mut w, &wb, &ClearWorkbook, true)?;
        assert!(!w.xml(book)?.contains("workbookProtection"));
        assert_eq!(
            reopen(&w)?.workbook_protection(),
            WorkbookProtection::default()
        );
        Ok(())
    }
}
