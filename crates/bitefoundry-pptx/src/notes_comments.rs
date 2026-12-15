//! Speaker notes and native legacy / Microsoft 365 comment threads.
use crate::{overlay::CONTENT_TYPES, slide_ops::*, text, types::*, xml_util::*, WorkingParts};
use bitefoundry_opc::resolve_rel_target;
use std::{
    collections::{BTreeMap, BTreeSet},
    time::{SystemTime, UNIX_EPOCH},
};
use CommentFormat::*;

fn main_part(w: &WorkingParts<'_>) -> Result<String> {
    Ok(related(w, "", REL_OFFICE_DOCUMENT)?.unwrap_or_else(|| "ppt/presentation.xml".into()))
}
fn body_shape(root: &Element) -> Option<&Element> {
    nodes(root).find(|s| {
        s.is(NS_PML, "sp")
            && s.p("nvSpPr")
                .and_then(|n| n.p("nvPr"))
                .and_then(|n| n.p("ph"))
                .and_then(|n| n.attr("type"))
                == Some("body")
    })
}
pub fn read_notes(w: &WorkingParts<'_>, slide: &str) -> Result<Option<NotesData>> {
    let Some(path) = related(w, slide, REL_NOTES_SLIDE)? else {
        return Ok(None);
    };
    let root = parse(&w.read_utf8(&path)?)?;
    Ok(Some(NotesData {
        master_part: related(w, &path, REL_NOTES_MASTER)?,
        body: body_shape(&root)
            .and_then(|s| s.p("txBody"))
            .map(|tx| text::parse_text_body(tx, &path, &w.read_rels(&path)?, &w.slide_ids()?))
            .transpose()?
            .unwrap_or_default(),
        part_path: path,
    }))
}
// PowerPoint rejects presentations where the slide and notes masters share a theme part.
pub(crate) fn copy_notes_theme(w: &mut WorkingParts<'_>, master: &str, source: &str) -> Result<()> {
    let theme = w.next_part_path("ppt/theme/theme", "xml");
    w.stage(&theme, w.read(source)?);
    copy_rels(w, source, &theme, &BTreeMap::new())?;
    w.ensure_ct_override(
        &theme,
        "application/vnd.openxmlformats-officedocument.theme+xml",
    )?;
    link(w, master, REL_THEME, &theme)?;
    Ok(())
}

fn notes_placeholder(kind: &str, id: u32, geometry: &str, body: &str) -> String {
    let idx = if kind == "sldImg" { 2 } else { 3 };
    format!(
        r#"<p:sp xmlns:p="{NS_PML}" xmlns:a="{NS_DML}" xmlns:r="{NS_REL}"><p:nvSpPr><p:cNvPr id="{id}" name="{kind} {id}"/><p:cNvSpPr/><p:nvPr><p:ph type="{kind}" idx="{idx}"/></p:nvPr></p:nvSpPr><p:spPr>{geometry}</p:spPr>{body}</p:sp>"#
    )
}

fn notes_master(w: &mut WorkingParts<'_>) -> Result<String> {
    let main = main_part(w)?;
    if let Some(part) = related(w, &main, REL_NOTES_MASTER)? {
        return Ok(part);
    }
    let master = w.next_part_path("ppt/notesMasters/notesMaster", "xml");
    let rid = link(w, &main, REL_NOTES_MASTER, &master)?;
    let xml = w.read_utf8(&main)?;
    let root = parse(&xml)?;
    let entry = format!(
        r#"<p:notesMasterIdLst xmlns:p="{NS_PML}" xmlns:r="{NS_REL}"><p:notesMasterId r:id="{rid}"/></p:notesMasterIdLst>"#
    );
    let edit = if let Some(list) = root.p("notesMasterIdLst") {
        (list.range(), entry)
    } else {
        insert(
            &xml,
            &root,
            root.children
                .iter()
                .find(|n| !n.is(NS_PML, "sldMasterIdLst")),
            entry,
        )
    };
    w.stage(&main, splice(&xml, vec![edit])?);
    let mut attrs = BTreeMap::new();
    if let Some(src) = related(w, &main, REL_SLIDE_MASTER)? {
        let xml = w.read_utf8(&src)?;
        if let Some(n) = parse(&xml)?.p("clrMap") {
            attrs = n.attrs.clone();
        }
        if let Some(theme) = related(w, &src, REL_THEME)? {
            copy_notes_theme(w, &master, &theme)?;
        }
    }
    let mut map = String::from("<p:clrMap");
    for key in [
        "bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5",
        "accent6", "hlink", "folHlink",
    ] {
        let default = match key {
            "bg1" => "lt1",
            "tx1" => "dk1",
            "bg2" => "lt2",
            "tx2" => "dk2",
            _ => key,
        };
        map += &text::attr(key, Some(attrs.get(key).map_or(default, String::as_str)));
    }
    map += "/>";
    let img = notes_placeholder(
        "sldImg",
        4,
        r#"<a:xfrm><a:off x="1143000" y="685800"/><a:ext cx="4572000" cy="2571750"/></a:xfrm>"#,
        "",
    );
    let body = notes_placeholder(
        "body",
        5,
        r#"<a:xfrm><a:off x="685800" y="3429000"/><a:ext cx="5486400" cy="4114800"/></a:xfrm>"#,
        "<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>",
    );
    w.stage(&master,format!(r#"<p:notesMaster xmlns:p="{NS_PML}" xmlns:a="{NS_DML}"><p:cSld><p:spTree>{TREE}{img}{body}</p:spTree></p:cSld>{map}<p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:notesStyle></p:notesMaster>"#));
    w.ensure_ct_override(
        &master,
        "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
    )?;
    Ok(master)
}
pub fn set_notes(w: &mut WorkingParts<'_>, slide: &str, text: &TextBody) -> Result<()> {
    let ids = w.slide_ids()?;
    let path = match related(w, slide, REL_NOTES_SLIDE)? {
        Some(path) => path,
        None => {
            let path = w.next_part_path(NOTES, "xml");
            let master = notes_master(w)?;
            link(w, slide, REL_NOTES_SLIDE, &path)?;
            link(w, &path, REL_SLIDE, slide)?;
            link(w, &path, REL_NOTES_MASTER, &master)?;
            let img = notes_placeholder("sldImg", 2, "", "");
            w.stage(&path,format!(r#"<p:notes xmlns:p="{NS_PML}" xmlns:a="{NS_DML}"><p:cSld><p:spTree>{TREE}{img}</p:spTree></p:cSld></p:notes>"#));
            w.ensure_ct_override(&path, NOTES_CT)?;
            path
        }
    };
    let xml = w.read_utf8(&path)?;
    let root = parse(&xml)?;
    let change = if let Some(shape) = body_shape(&root) {
        text::text_change(w, &path, &xml, shape, text, &ids)?
    } else {
        let tree = root
            .p("cSld")
            .and_then(|n| n.p("spTree"))
            .ok_or_else(|| PptxError::NotFound("notes spTree".into()))?;
        let id = crate::shapes::next_shape_id(tree);
        let tx = text::render_text_body_with_rels(w, &path, "p:txBody", text, None, &ids)?;
        append(&xml, tree, notes_placeholder("body", id, "", &tx))
    };
    text::stage_text_edit(w, &path, &xml, splice(&xml, vec![change])?)
}
pub fn clear_notes(w: &mut WorkingParts<'_>, slide: &str) -> Result<()> {
    if let Some(path) = related(w, slide, REL_NOTES_SLIDE)? {
        let xml = w.read_utf8(&path)?;
        let root = parse(&xml)?;
        if body_shape(&root).is_some() {
            set_notes(w, slide, &TextBody::default())?
        }
    }
    Ok(())
}

const PC: &str = "http://schemas.microsoft.com/office/powerpoint/2013/main/command";
const AC: &str = "http://schemas.microsoft.com/office/drawing/2013/main/command";
const COMMENT_EXT: &str = "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}";
fn parts(w: &WorkingParts<'_>, slide: &str) -> Result<Vec<(CommentFormat, String)>> {
    let mut parts = vec![];
    let rels = w.read_rels(slide)?;
    let rels: Vec<_> = rels
        .iter()
        .filter(|r| {
            !r.is_external()
                && matches!(
                    r.rel_type.as_str(),
                    REL_COMMENTS_MODERN | REL_COMMENTS_LEGACY
                )
        })
        .collect();
    if rels.is_empty() {
        return Ok(parts);
    }
    let types = parse(&w.read_utf8(CONTENT_TYPES)?)?;
    for r in rels {
        let path = resolve_rel_target(slide, &r.target)?;
        let ct = types
            .children
            .iter()
            .find(|n| {
                n.attr("PartName")
                    .is_some_and(|p| p.trim_start_matches('/').eq_ignore_ascii_case(&path))
            })
            .and_then(|n| n.attr("ContentType"));
        let format = match ct {
            Some(MODERN_CT) => Modern365,
            Some(LEGACY_CT) => Legacy,
            _ if r.rel_type == REL_COMMENTS_MODERN => Modern365,
            _ => Legacy,
        };
        parts.push((format, path))
    }
    Ok(parts)
}
fn author_rel(f: CommentFormat) -> &'static str {
    if f == Legacy {
        REL_COMMENT_AUTHORS_LEGACY
    } else {
        REL_AUTHORS_MODERN
    }
}
fn author_list(w: &WorkingParts<'_>, main: &str, f: CommentFormat) -> Result<(String, String)> {
    if let Some(p) = related(w, main, author_rel(f))? {
        let xml = w.read_utf8(&p)?;
        return Ok((p, xml));
    }
    Ok(if f == Legacy {
        (
            "ppt/commentAuthors.xml".into(),
            format!(r#"<p:cmAuthorLst xmlns:p="{NS_PML}"/>"#),
        )
    } else {
        (
            "ppt/authors.xml".into(),
            format!(r#"<p188:authorLst xmlns:p188="{NS_P188}"/>"#),
        )
    })
}
fn anchor(n: &Element) -> CommentAnchor {
    if n.child(PC, "sldMkLst").is_some() {
        return CommentAnchor::Slide;
    }
    if let Some(list) = n.child(AC, "txMkLst").or_else(|| n.child(AC, "deMkLst")) {
        if let Some(shape_id) = list
            .children
            .iter()
            .rev()
            .filter(|n| n.uri == AC)
            .find_map(|n| n.num("id"))
        {
            if let Some(tx) = list.child(AC, "txMk") {
                let start: u32 = tx.num("cp").unwrap_or_default();
                return CommentAnchor::TextRange {
                    shape_id,
                    start,
                    end: start.saturating_add(tx.num("len").unwrap_or_default()),
                };
            }
            return CommentAnchor::Shape(shape_id);
        }
    }
    if let Some(pos) = n.p("pos").or_else(|| n.child(NS_P188, "pos")) {
        return CommentAnchor::Pos(
            pos.num("x").unwrap_or_default(),
            pos.num("y").unwrap_or_default(),
        );
    }
    CommentAnchor::Unknown
}
fn comment_id(n: &Element) -> String {
    if n.uri == NS_PML {
        format!(
            "{}:{}",
            n.attr("authorId").unwrap_or_default(),
            n.attr("idx").unwrap_or_default()
        )
    } else {
        n.attr("id").unwrap_or_default().into()
    }
}
fn entry(n: &Element, f: CommentFormat, authors: &BTreeMap<String, String>) -> CommentEntry {
    let author_id = n.attr("authorId").unwrap_or_default().to_owned();
    let text = if f == Legacy {
        n.p("text").map(|n| n.text.clone()).unwrap_or_default()
    } else {
        n.child(NS_P188, "txBody")
            .into_iter()
            .flat_map(|t| &t.children)
            .filter(|p| p.is(NS_DML, "p"))
            .map(|p| {
                nodes(p)
                    .filter(|t| t.is(NS_DML, "t"))
                    .map(|t| t.text.as_str())
                    .collect::<String>()
            })
            .collect::<Vec<_>>()
            .join("\n")
    };
    CommentEntry {
        id: comment_id(n),
        format: f,
        author: authors.get(&author_id).cloned().unwrap_or_default(),
        author_id,
        text,
        anchor: anchor(n),
        created: n
            .attr(if f == Legacy { "dt" } else { "created" })
            .map(Into::into),
        resolved: n
            .is(NS_P188, "cm")
            .then_some(matches!(n.attr("status"), Some("resolved" | "closed"))),
        replies: n
            .child(NS_P188, "replyLst")
            .into_iter()
            .flat_map(|l| &l.children)
            .filter(|r| r.is(NS_P188, "reply"))
            .map(|r| entry(r, f, authors))
            .collect(),
    }
}
pub fn read_comments(w: &WorkingParts<'_>, slide: &str) -> Result<Vec<CommentEntry>> {
    let main = main_part(w)?;
    let mut out = vec![];
    for (f, path) in parts(w, slide)? {
        let authors = parse(&author_list(w, &main, f)?.1)?
            .children
            .iter()
            .filter_map(|a| Some((a.attr("id")?.into(), a.attr("name")?.into())))
            .collect();
        let root = parse(&w.read_utf8(&path)?)?;
        out.extend(
            root.children
                .iter()
                .filter(|n| n.is(&root.uri, "cm"))
                .map(|n| entry(n, f, &authors)),
        );
    }
    Ok(out)
}
fn next_legacy_index(w: &WorkingParts<'_>, main: &str, id: &str, last: u32) -> Result<u32> {
    let mut max = last;
    for (_, _, slide) in slides(w, main)? {
        for (format, path) in parts(w, &slide)? {
            if format == Legacy {
                for cm in parse(&w.read_utf8(&path)?)?.children {
                    if cm.is(NS_PML, "cm") && cm.attr("authorId") == Some(id) {
                        max = max.max(cm.num("idx").unwrap_or(0));
                    }
                }
            }
        }
    }
    max.checked_add(1)
        .ok_or_else(|| PptxError::InvalidPptx("legacy author index exhausted".into()))
}

fn advance_legacy_author(
    w: &mut WorkingParts<'_>,
    main: &str,
    path: &str,
    xml: &str,
    a: &Element,
) -> Result<u32> {
    let id = a.attr("id").unwrap_or_default();
    let idx = next_legacy_index(w, main, id, a.num("lastIdx").unwrap_or(0))?;
    let open = patch_attr(a.open(xml), "lastIdx", Some(&idx.to_string()))?;
    w.stage(path, splice(xml, vec![(a.span.start..a.body, open)])?);
    Ok(idx)
}

fn author(
    w: &mut WorkingParts<'_>,
    main: &str,
    f: CommentFormat,
    name: &str,
) -> Result<(String, u32)> {
    let (path, xml) = author_list(w, main, f)?;
    let root = parse(&xml)?;
    let mut used: BTreeSet<_> = root
        .children
        .iter()
        .filter_map(|a| a.attr("id").map(str::to_owned))
        .collect();
    if let Some(a) = root.children.iter().find(|a| a.attr("name") == Some(name)) {
        let id = a.attr("id").unwrap_or_default().to_owned();
        let idx = if f == Legacy {
            advance_legacy_author(w, main, &path, &xml, a)?
        } else {
            0
        };
        return Ok((id, idx));
    }
    let (id, index, change) = {
        let name = xml_escape_attr(name);
        if f == Legacy {
            let id = (0..)
                .map(|n| n.to_string())
                .find(|n| !used.contains(n))
                .unwrap();
            let idx = next_legacy_index(w, main, &id, 0)?;
            let el = format!(
                r#"<p:cmAuthor xmlns:p="{NS_PML}" id="{id}" name="{name}" initials="" lastIdx="{idx}" clrIdx="0"/>"#
            );
            (id, idx, append(&xml, &root, el))
        } else {
            let id = next_guid(&name, &mut used);
            let el = format!(
                r#"<p188:author xmlns:p188="{NS_P188}" id="{id}" name="{name}" userId="{id}" providerId="None"/>"#
            );
            (id, 0, append(&xml, &root, el))
        }
    };
    w.stage(&path, splice(&xml, vec![change])?);
    if related(w, main, author_rel(f))?.is_none() {
        link(w, main, author_rel(f), &path)?;
    }
    w.ensure_ct_override(
        &path,
        if f == Legacy {
            "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"
        } else {
            "application/vnd.ms-powerpoint.authors+xml"
        },
    )?;
    Ok((id, index))
}
fn now_utc() -> String {
    let now = SystemTime::now().duration_since(UNIX_EPOCH);
    let secs = now.map_or(0, |d| d.as_secs());
    // days since 1970-01-01 to a civil date (Howard Hinnant's `civil_from_days`)
    let (z, rem) = (secs / 86_400 + 719_468, secs % 86_400);
    let (era, doe) = (z / 146_097, z % 146_097);
    let yoe = (doe - doe / 1_460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let (day, month) = (doy - (153 * mp + 2) / 5 + 1, (mp + 2) % 12 + 1);
    let year = yoe + era * 400 + u64::from(month <= 2);
    let (h, m, s) = (rem / 3_600, rem % 3_600 / 60, rem % 60);
    format!("{year:04}-{month:02}-{day:02}T{h:02}:{m:02}:{s:02}Z")
}
fn anchor_xml(a: &CommentAnchor, slide: u32) -> String {
    let base = format!(r#"<pc:docMk/><pc:sldMk sldId="{slide}"/>"#);
    match a {
        CommentAnchor::Slide => format!("<pc:sldMkLst>{base}</pc:sldMkLst>"),
        CommentAnchor::Shape(id) => {
            format!(r#"<ac:deMkLst>{base}<ac:spMk id="{id}"/></ac:deMkLst>"#)
        }
        CommentAnchor::TextRange {
            shape_id,
            start,
            end,
        } => format!(
            r#"<ac:txMkLst>{base}<ac:spMk id="{shape_id}"/><ac:txMk cp="{start}" len="{}"/></ac:txMkLst>"#,
            end.saturating_sub(*start)
        ),
        CommentAnchor::Pos(x, y) => format!(r#"<p188:unknownAnchor/><p188:pos x="{x}" y="{y}"/>"#),
        CommentAnchor::Unknown => "<p188:unknownAnchor/>".into(),
    }
}
/// One `a:p` per line of a comment, each run starting with `rpr`.
fn paragraphs(text: &str, xmlns: &str, rpr: &str) -> String {
    text.replace("\r\n", "\n")
        .split(['\r', '\n'])
        .map(|line| {
            format!(
                r#"<a:p{xmlns}><a:r>{rpr}<a:t xml:space="preserve">{}</a:t></a:r></a:p>"#,
                xml_escape_text(line)
            )
        })
        .collect()
}
fn modern(
    root: &Element,
    tag: &str,
    path: &str,
    author: &str,
    anchor: &str,
    text: &str,
) -> (String, String) {
    let mut used = nodes(root)
        .filter_map(|n| n.attr("id").map(str::to_owned))
        .collect();
    let id = next_guid(&format!("{path}:{author}:{text}"), &mut used);
    let author = xml_escape_attr(author);
    let status = if tag == "cm" {
        r#" status="active""#
    } else {
        ""
    };
    let paragraphs = paragraphs(text, "", "");
    let xml = format!(
        r#"<p188:{tag} xmlns:p188="{NS_P188}" xmlns:pc="{PC}" xmlns:ac="{AC}" xmlns:a="{NS_DML}" id="{id}" authorId="{author}" created="{}"{status}>{anchor}<p188:txBody><a:bodyPr/><a:lstStyle/>{paragraphs}</p188:txBody></p188:{tag}>"#,
        now_utc()
    );
    (id, xml)
}
pub fn add_comment(
    w: &mut WorkingParts<'_>,
    slide: &str,
    name: &str,
    text: &str,
    anchor: &CommentAnchor,
) -> Result<String> {
    validate_xml10_str(name)?;
    validate_xml10_str(text)?;
    let main = main_part(w)?;
    let all = slides(w, &main)?;
    let id = all
        .iter()
        .find(|s| s.2.eq_ignore_ascii_case(slide))
        .ok_or_else(|| PptxError::NotFound(slide.into()))?
        .0;
    let mut modern_deck = related(w, &main, REL_AUTHORS_MODERN)?.is_some();
    let mut legacy = false;
    for (_, _, part) in &all {
        if modern_deck {
            break;
        }
        for (f, _) in parts(w, part)? {
            modern_deck |= f == Modern365;
            legacy |= f == Legacy
        }
    }
    let f = if legacy && !modern_deck {
        Legacy
    } else {
        Modern365
    };
    let path = if let Some((_, path)) = parts(w, slide)?.into_iter().find(|p| p.0 == f) {
        path
    } else {
        let path = w.next_part_path(COMMENTS, "xml");
        if f == Legacy {
            link(w, slide, REL_COMMENTS_LEGACY, &path)?;
            w.stage(&path, format!(r#"<p:cmLst xmlns:p="{NS_PML}"/>"#));
            w.ensure_ct_override(&path, LEGACY_CT)?;
        } else {
            let rid = link(w, slide, REL_COMMENTS_MODERN, &path)?;
            let xml = w.read_utf8(slide)?;
            let edit = extension(
                &xml,
                &parse(&xml)?,
                COMMENT_EXT,
                format!(
                    r#"<p188:commentRel xmlns:p188="{NS_P188}" xmlns:r="{NS_REL}" r:id="{rid}"/>"#
                ),
            );
            w.stage(slide, splice(&xml, vec![edit])?);
            w.stage(&path, format!(r#"<p188:cmLst xmlns:p188="{NS_P188}"/>"#));
            w.ensure_ct_override(&path, MODERN_CT)?;
        }
        path
    };
    let xml = w.read_utf8(&path)?;
    let root = parse(&xml)?;
    let (author, idx) = author(w, &main, f, name)?;
    let (cid, value) = if f == Legacy {
        let (x, y) = match *anchor {
            CommentAnchor::Pos(x, y) => (x, y),
            _ => (0, 0),
        };
        (
            format!("{author}:{idx}"),
            format!(
                r#"<p:cm xmlns:p="{NS_PML}" authorId="{}" idx="{idx}" dt="{}"><p:pos x="{x}" y="{y}"/><p:text>{}</p:text></p:cm>"#,
                xml_escape_attr(&author),
                now_utc(),
                xml_escape_text(text)
            ),
        )
    } else {
        modern(&root, "cm", &path, &author, &anchor_xml(anchor, id), text)
    };
    w.stage(&path, splice(&xml, vec![append(&xml, &root, value)])?);
    Ok(cid)
}
/// `legacy`: whether the edit also applies to legacy comments.
fn edit_comment(
    w: &mut WorkingParts<'_>,
    slide: &str,
    id: &str,
    legacy: bool,
    edit: impl FnOnce(&mut WorkingParts<'_>, &str, &str, &Element, &Element) -> Result<Change>,
) -> Result<()> {
    for (f, path) in parts(w, slide)? {
        let xml = w.read_utf8(&path)?;
        let root = parse(&xml)?;
        if let Some(cm) = nodes(&root)
            .find(|n| (n.is(&root.uri, "cm") || n.is(NS_P188, "reply")) && comment_id(n) == id)
        {
            if f == Legacy && !legacy {
                return Err(PptxError::Unsupported(
                    "legacy comments have no replies or status".into(),
                ));
            }
            let change = edit(w, &path, &xml, &root, cm)?;
            w.stage(&path, splice(&xml, vec![change])?);
            return Ok(());
        };
    }
    Err(PptxError::NotFound(id.into()))
}
pub fn delete_comment(w: &mut WorkingParts<'_>, slide: &str, id: &str) -> Result<()> {
    edit_comment(w, slide, id, true, |_, _, _, _, n| {
        Ok((n.range(), String::new()))
    })
}
pub fn resolve_comment(
    w: &mut WorkingParts<'_>,
    slide: &str,
    id: &str,
    resolved: bool,
) -> Result<()> {
    edit_comment(w, slide, id, false, |_, _, xml, _, n| {
        if n.is(NS_P188, "reply") {
            return Err(PptxError::Unsupported("replies have no status".into()));
        }
        Ok((
            n.span.start..n.body,
            patch_attr(
                n.open(xml),
                "status",
                Some(if resolved { "resolved" } else { "active" }),
            )?,
        ))
    })
}
pub fn reply_comment(
    w: &mut WorkingParts<'_>,
    slide: &str,
    id: &str,
    name: &str,
    text: &str,
) -> Result<String> {
    validate_xml10_str(name)?;
    validate_xml10_str(text)?;
    let main = main_part(w)?;
    let mut rid = String::new();
    edit_comment(w, slide, id, false, |w, path, xml, root, n| {
        if n.name == "reply" {
            return Err(PptxError::Unsupported("nested reply".into()));
        }
        let (a, _) = author(w, &main, Modern365, name)?;
        let (id, value) = modern(root, "reply", path, &a, "", text);
        rid = id;
        Ok(if let Some(list) = n.child(NS_P188, "replyLst") {
            append(xml, list, value)
        } else {
            insert(
                xml,
                n,
                n.child(NS_P188, "txBody")
                    .or_else(|| n.child(NS_P188, "extLst")),
                format!(r#"<p188:replyLst xmlns:p188="{NS_P188}">{value}</p188:replyLst>"#),
            )
        })
    })?;
    Ok(rid)
}
pub(crate) fn clone_comments(
    w: &mut WorkingParts<'_>,
    main: &str,
    path: &str,
    dest: &str,
    id: u32,
) -> Result<()> {
    let xml = w.read_utf8(path)?;
    let root = scan(&xml, None)?;
    let mut used = nodes(&root)
        .filter_map(|n| n.attr("id").map(str::to_owned))
        .collect();
    let mut edits = vec![];
    for n in nodes(&root) {
        let (key, value) = if n.is(NS_P188, "cm") || n.is(NS_P188, "reply") {
            (
                "id",
                next_guid(&format!("{dest}:{}", comment_id(n)), &mut used),
            )
        } else if n.is(PC, "sldMk") {
            ("sldId", id.to_string())
        } else if n.is(NS_PML, "cm") {
            let (authors, source) = author_list(w, main, Legacy)?;
            let list = parse(&source)?;
            let Some(a) = list
                .children
                .iter()
                .find(|a| a.attr("id") == n.attr("authorId"))
            else {
                continue;
            };
            (
                "idx",
                advance_legacy_author(w, main, &authors, &source, a)?.to_string(),
            )
        } else {
            continue;
        };
        edits.push((
            n.span.start..n.body,
            patch_attr(n.open(&xml), key, Some(&value))?,
        ));
    }
    w.stage(dest, splice(&xml, edits)?);
    Ok(())
}

/// [PptxEdit::EditComment]: replace the text of a legacy comment, or of a
/// modern comment or reply. Only `p:text`, or the paragraphs of
/// `p188:txBody`, change; new runs keep the first old run's `a:rPr`.
pub fn edit_comment_text(
    w: &mut WorkingParts<'_>,
    slide: &str,
    id: &str,
    text: &str,
) -> Result<()> {
    validate_xml10_str(text)?;
    edit_comment(w, slide, id, true, |_, _, xml, _, n| {
        if n.uri == NS_PML {
            let value = xml_escape_text(text).into_owned();
            return Ok(match n.p("text") {
                Some(t) if t.open(xml).ends_with("/>") => insert(xml, t, None, value),
                Some(t) => (t.body..t.close, value),
                None => insert(
                    xml,
                    n,
                    n.p("extLst"),
                    format!(r#"<p:text xmlns:p="{NS_PML}">{value}</p:text>"#),
                ),
            });
        }
        let Some(body) = n.child(NS_P188, "txBody") else {
            let value = paragraphs(text, "", "");
            return Ok(insert(
                xml,
                n,
                n.child(NS_P188, "extLst"),
                format!(
                    r#"<p188:txBody xmlns:p188="{NS_P188}" xmlns:a="{NS_DML}"><a:bodyPr/><a:lstStyle/>{value}</p188:txBody>"#
                ),
            ));
        };
        let old: Vec<_> = body.children.iter().filter(|p| p.is(NS_DML, "p")).collect();
        let rpr = old
            .first()
            .and_then(|p| p.children.iter().find(|r| r.is(NS_DML, "r")))
            .and_then(|r| r.a("rPr"))
            .map_or("", |r| &xml[r.range()]);
        let bound = body.namespaces.get("a").map(String::as_str) == Some(NS_DML);
        let xmlns = if bound {
            String::new()
        } else {
            format!(r#" xmlns:a="{NS_DML}""#)
        };
        let value = paragraphs(text, &xmlns, rpr);
        Ok(match (old.first(), old.last()) {
            (Some(a), Some(b)) => (a.span.start..b.span.end, value),
            _ => insert(xml, body, None, value),
        })
    })
}
