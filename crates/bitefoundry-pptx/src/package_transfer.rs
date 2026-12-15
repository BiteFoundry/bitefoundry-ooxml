//! Copying slides and shapes between packages with every part they reach.
//!
//! A snapshot is a standalone `.pptx`, so it opens as a deck and inserts like a merge.
use crate::{
    notes_comments::clone_comments,
    shapes,
    slide_ops::{self, append, insert, nodes, related, Change},
    xml_util::*,
    EditOptions, EditReplay, EmbeddedFont, EmbeddedFontFace, PackagePatch, PptxDeck, PptxError,
    Result, SlideInfo, WorkingParts,
};
use bitefoundry_opc::{rels_path_for, resolve_rel_target, OpcError, Relationship};
use std::collections::{BTreeMap, BTreeSet};

const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
/// Slide masters and layouts share one ID space from here; slides stay below it.
const MASTER_IDS: u32 = 2_147_483_648;
const SHOW_LINK: &str = "ppaction://customshow?id=";

/// Insert `slide_ids` from `source` (all slides when empty) at `index`, or at the end.
///
/// Each slide brings the layout, master, theme, media, charts, workbooks, diagrams, notes and
/// comments it uses. Jumps to slides left behind are dropped. [EditReplay::notes] lists the
/// new slide IDs in order, as `slide N`.
pub fn merge_deck(
    target: &PptxDeck,
    source: &PptxDeck,
    slide_ids: &[u32],
    index: Option<usize>,
    opts: &EditOptions,
) -> Result<(PackagePatch, EditReplay)> {
    let mut picked: Vec<&SlideInfo> = Vec::new();
    for id in slide_ids {
        let slide = source
            .slides()
            .iter()
            .find(|s| s.slide_id == *id)
            .ok_or_else(|| PptxError::NotFound(format!("slide {id}")))?;
        if !picked.iter().any(|s| s.slide_id == *id) {
            picked.push(slide);
        }
    }
    if slide_ids.is_empty() {
        picked = source.slides().iter().collect();
    }
    let main = target.main_part();
    let mut t = Transfer::new(source, begin(target, opts)?, main)?;
    let count = slide_ops::slides(&t.w, main)?.len();
    let index = index.unwrap_or(count);
    if index > count {
        return Err(PptxError::NotFound(format!("slide index {index}")));
    }
    for s in &picked {
        let dest = t.alloc(&s.part_path);
        t.slides.insert(s.part_path.to_ascii_lowercase(), dest);
        t.layouts
            .extend(s.layout_part.as_ref().map(|l| l.to_ascii_lowercase()));
    }
    t.plan_shows()?;
    let parts = picked
        .iter()
        .map(|s| t.copy(&s.part_path))
        .collect::<Result<Vec<_>>>()?;
    let ids = t.register(index, &parts)?;
    t.fix_comments(&parts, &ids)?;
    slide_ops::refresh_slide_number_fields(&mut t.w, main)?;
    let notes = ids.iter().map(|id| format!("slide {id}")).collect();
    finish(target, t.w, opts, notes)
}

/// One standalone `.pptx` per group of slide IDs, holding those slides in that order.
///
/// Everything else in the package stays; what only the other slides used is dropped.
pub fn split_deck(deck: &PptxDeck, groups: &[Vec<u32>]) -> Result<Vec<Vec<u8>>> {
    groups
        .iter()
        .map(|ids| save(deck, keep(deck, ids)?))
        .collect()
}

pub fn extract_slide_snapshot(deck: &PptxDeck, slide_id: u32) -> Result<Vec<u8>> {
    Ok(split_deck(deck, &[vec![slide_id]])?.remove(0))
}

/// [merge_deck] of every slide in a snapshot.
pub fn insert_slide_snapshot(
    target: &PptxDeck,
    snapshot: &[u8],
    index: Option<usize>,
    opts: &EditOptions,
) -> Result<(PackagePatch, EditReplay)> {
    let source = PptxDeck::from_bytes(snapshot.to_vec(), target.cfg)?;
    merge_deck(target, &source, &[], index, opts)
}

/// A one-slide snapshot holding the shapes, with their charts, SmartArt and media.
///
/// `shape_ids` name top-level shapes; a group brings its children.
pub fn extract_shape_snapshot(
    deck: &PptxDeck,
    slide_id: u32,
    shape_ids: &[u32],
) -> Result<Vec<u8>> {
    let mut w = keep(deck, &[slide_id])?;
    let part = deck.slide_part(slide_id)?;
    let root = parse(&w.read_utf8(part)?)?;
    let top: Vec<u32> = tree(&root)?
        .children
        .iter()
        .filter(|s| {
            s.uri == NS_PML
                && matches!(
                    s.name.as_str(),
                    "sp" | "pic" | "grpSp" | "cxnSp" | "graphicFrame"
                )
        })
        .filter_map(|s| s.children.iter().find_map(|nv| nv.p("cNvPr"))?.num("id"))
        .collect();
    if let Some(id) = shape_ids.iter().find(|id| !top.contains(id)) {
        return Err(PptxError::NotFound(format!("shape {id}")));
    }
    for id in top.iter().filter(|id| !shape_ids.contains(id)) {
        let gone = shapes::delete_shape(&mut w, part, *id)?;
        slide_ops::prune_timing_for_shapes(&mut w, part, &gone)?;
    }
    save(deck, w)
}

/// Append the shapes of a [extract_shape_snapshot] to `slide_id`, with every part they use.
///
/// Shapes get fresh IDs and relationships; connections to shapes left behind are dropped.
/// [EditReplay::notes] lists the new top-level shape IDs as `shape N`.
pub fn insert_shape_snapshot(
    target: &PptxDeck,
    slide_id: u32,
    snapshot: &[u8],
    opts: &EditOptions,
) -> Result<(PackagePatch, EditReplay)> {
    let source = PptxDeck::from_bytes(snapshot.to_vec(), target.cfg)?;
    let from = &source
        .slides()
        .first()
        .ok_or_else(|| PptxError::NotFound("snapshot slide".into()))?
        .part_path;
    let main = target.main_part();
    let mut t = Transfer::new(&source, begin(target, opts)?, main)?;
    let part = slide_ops::slides(&t.w, main)?
        .into_iter()
        .find(|s| s.0 == slide_id)
        .ok_or_else(|| PptxError::NotFound(format!("slide {slide_id}")))?
        .2;
    // Jumps to the snapshot's own slide land on the target slide.
    t.slides.insert(from.to_ascii_lowercase(), part.clone());
    let xml = t.src.read_utf8(from)?;
    let root = scan(&xml, None)?;
    let picked: Vec<&Element> = tree(&root)?
        .children
        .iter()
        .filter(|n| {
            !(n.uri == NS_PML && matches!(n.name.as_str(), "nvGrpSpPr" | "grpSpPr" | "extLst"))
        })
        .collect();
    let added = paste(&mut t, from, &xml, &picked, &part, |_, _| false)?;
    let notes = added.iter().map(|id| format!("shape {id}")).collect();
    finish(target, t.w, opts, notes)
}

/// Copies of the top-level shapes `shape_ids` of `slide_id`, appended to the same slide
/// (Ctrl+D). The copies get fresh shape IDs and share the slide's media, external links and
/// slide jumps; charts, workbooks, SmartArt, embedded objects and other parts the copies could
/// edit are copied with them. Connections between copied shapes follow them, others are
/// dropped. Comments and animations stay with the originals. [EditReplay::notes] lists the new
/// shape IDs as `shape N`. A shape kept in markup other than `sp`, `pic`, `grpSp`, `cxnSp`
/// or `graphicFrame` is [PptxError::Unsupported]; [extract_shape_snapshot] copies it.
pub fn duplicate_shapes(
    deck: &PptxDeck,
    slide_id: u32,
    shape_ids: &[u32],
    opts: &EditOptions,
) -> Result<(PackagePatch, EditReplay)> {
    let w = begin(deck, opts)?;
    if shape_ids.is_empty() {
        return Ok(Default::default());
    }
    let part = deck.slide_part(slide_id)?.to_owned();
    let mut t = Transfer::new(deck, w, deck.main_part())?;
    for s in deck.slides() {
        t.slides
            .insert(s.part_path.to_ascii_lowercase(), s.part_path.clone());
    }
    t.shows = deck
        .custom_shows()
        .iter()
        .map(|s| (s.id, Some(s.id)))
        .collect();
    let xml = t.src.read_utf8(&part)?;
    let root = scan(&xml, None)?;
    let (mut picked, mut found) = (vec![], vec![]);
    for n in &tree(&root)?.children {
        let id = nodes(n)
            .find(|c| c.is(NS_PML, "cNvPr"))
            .and_then(|c| c.num::<u32>("id"))
            .filter(|id| shape_ids.contains(id));
        let Some(id) = id.filter(|_| !matches!(n.name.as_str(), "nvGrpSpPr" | "grpSpPr")) else {
            continue;
        };
        let kinds = ["sp", "pic", "grpSp", "cxnSp", "graphicFrame"];
        if n.uri != NS_PML || !kinds.contains(&n.name.as_str()) {
            return Err(PptxError::Unsupported(format!("duplicating <{}>", n.name)));
        }
        picked.push(n);
        found.push(id);
    }
    if let Some(id) = shape_ids.iter().find(|id| !found.contains(id)) {
        return Err(PptxError::NotFound(format!("shape {id}")));
    }
    let slides: BTreeSet<String> = t.slides.keys().cloned().collect();
    // Media and slides are read-only from a shape, so the copies may share them.
    let reuse = |r: &Relationship, path: Option<&str>| {
        let Some(path) = path.map(str::to_ascii_lowercase) else {
            return true;
        };
        let kind = r.rel_type.as_str();
        let media = ["/image", "/audio", "/video", "/media"];
        ((kind == REL_SLIDE || kind == REL_HYPERLINK) && slides.contains(&path))
            || (media.iter().any(|m| kind.ends_with(m))
                && !path.ends_with(".xml")
                && !path.ends_with(".rels"))
    };
    let added = paste(&mut t, &part, &xml, &picked, &part, reuse)?;
    let notes = added.iter().map(|id| format!("shape {id}")).collect();
    finish(deck, t.w, opts, notes)
}

/// Append `picked`, top-level elements of `xml` on source part `from`, to `part` with fresh
/// shape IDs; return the new top-level IDs. A relationship `reuse` accepts, given its resolved
/// target (None when external), keeps its ID; the others are followed with their parts.
fn paste(
    t: &mut Transfer<'_, '_>,
    from: &str,
    xml: &str,
    picked: &[&Element],
    part: &str,
    reuse: impl Fn(&Relationship, Option<&str>) -> bool,
) -> Result<Vec<u32>> {
    let rels = t.src.read_rels(from)?;
    let mut used: BTreeSet<String> = picked
        .iter()
        .flat_map(|s| nodes(s))
        .flat_map(rel_attrs)
        .map(|(_, id)| id.to_owned())
        .collect();
    // A SmartArt data model names its drawing by the slide's relationship ID.
    let mut models = vec![];
    let data_rels: Vec<&Relationship> = rels
        .iter()
        .filter(|r| {
            used.contains(&r.id) && !r.is_external() && r.rel_type.ends_with("/diagramData")
        })
        .collect();
    for r in data_rels {
        let data = resolve_rel_target(from, &r.target)?;
        if t.src.has_part(&data) {
            let text = t.src.read_utf8(&data)?;
            let model = scan(&text, None)?;
            let id = nodes(&model)
                .find(|n| n.name == "dataModelExt")
                .and_then(|n| n.attr("relId"))
                .map(str::to_owned);
            if let Some(id) = id {
                used.insert(id.clone());
                models.push((data, id));
            }
        }
    }
    let mut ids = BTreeMap::new();
    for r in rels.iter().filter(|r| used.contains(&r.id)) {
        let path = (!r.is_external())
            .then(|| resolve_rel_target(from, &r.target))
            .transpose()?;
        let new = match path {
            _ if reuse(r, path.as_deref()) => Some(r.id.clone()),
            None => Some(t.w.ensure_rel(part, &r.rel_type, &r.target, true)?),
            Some(path) => match t.follow(part, r, &path)? {
                Some(to) => Some(t.w.ensure_rel(part, &r.rel_type, &to, false)?),
                None => None,
            },
        };
        ids.insert(r.id.clone(), new);
    }
    for (data, old) in &models {
        let (Some(dest), Some(Some(new))) =
            (t.copies.get(&data.to_ascii_lowercase()), ids.get(old))
        else {
            continue;
        };
        let model = t.w.read_utf8(dest)?;
        let mut edits = vec![];
        for n in nodes(&scan(&model, None)?).filter(|n| n.name == "dataModelExt") {
            edits.push((
                n.span.start..n.body,
                patch_attr(n.open(&model), "relId", Some(new))?,
            ));
        }
        t.w.stage(dest, splice(&model, edits)?);
    }

    let dest_xml = t.w.read_utf8(part)?;
    let dest_root = scan(&dest_xml, None)?;
    let dest_tree = tree(&dest_root)?;
    let mut next = shapes::next_shape_id(&dest_root);
    let mut shape_ids = BTreeMap::new();
    for n in picked
        .iter()
        .flat_map(|s| nodes(s))
        .filter(|n| n.is(NS_PML, "cNvPr"))
    {
        if let Some(id) = n.num::<u32>("id") {
            shape_ids.entry(id).or_insert_with(|| {
                next += 1;
                next - 1
            });
        }
    }
    let mut out = String::new();
    let mut added: Vec<u32> = vec![];
    for s in picked {
        let mut edits: Vec<Change> = vec![];
        edit_tree(
            s,
            &mut |n| {
                let mut open = n.open(xml).to_owned();
                for (key, id) in rel_attrs(n) {
                    match ids.get(id) {
                        Some(Some(new)) => open = patch_attr(&open, key, Some(new))?,
                        Some(None) => return Ok(Some(String::new())),
                        None => {}
                    }
                }
                let cxn = n.uri == NS_DML && matches!(n.name.as_str(), "stCxn" | "endCxn");
                if n.is(NS_PML, "cNvPr") || cxn {
                    match n.num("id").and_then(|id: u32| shape_ids.get(&id)) {
                        Some(new) => open = patch_attr(&open, "id", Some(&new.to_string()))?,
                        None if cxn => return Ok(Some(String::new())),
                        None => {}
                    }
                }
                Ok((open != n.open(xml)).then_some(open))
            },
            &mut edits,
        )?;
        let start = s.span.start;
        let text = splice(
            &xml[s.range()],
            edits
                .into_iter()
                .map(|(r, v)| (r.start - start..r.end - start, v))
                .collect(),
        )?;
        if text.is_empty() {
            continue;
        }
        out += &moved(&text, s, s.open(xml), dest_tree);
        added.extend(
            nodes(s)
                .find(|n| n.is(NS_PML, "cNvPr"))
                .and_then(|n| n.num::<u32>("id"))
                .and_then(|id| shape_ids.get(&id))
                .copied(),
        );
    }
    let change = append(&dest_xml, dest_tree, out);
    t.w.stage(part, splice(&dest_xml, vec![change])?);
    Ok(added)
}

/// `p:embeddedFontLst` with the font parts it names.
pub fn embedded_fonts(deck: &PptxDeck) -> Result<Vec<EmbeddedFont>> {
    let main = deck.main_part();
    let w = deck.working_parts();
    let rels = w.read_rels(main)?;
    let root = parse(&w.read_utf8(main)?)?;
    let list = root
        .p("embeddedFontLst")
        .into_iter()
        .flat_map(|l| &l.children);
    list.filter(|n| n.is(NS_PML, "embeddedFont"))
        .map(|font| {
            let mut faces = vec![];
            for style in ["regular", "bold", "italic", "boldItalic"] {
                let Some(id) = font.p(style).and_then(|n| n.attr_ns(NS_REL, "id")) else {
                    continue;
                };
                if let Some(r) = rels.iter().find(|r| r.id == id && !r.is_external()) {
                    faces.push(EmbeddedFontFace {
                        style: style.into(),
                        part_path: resolve_rel_target(main, &r.target)?,
                    });
                }
            }
            Ok(EmbeddedFont {
                typeface: font
                    .p("font")
                    .and_then(|f| f.attr("typeface"))
                    .unwrap_or_default()
                    .into(),
                faces,
            })
        })
        .collect()
}

/// One embedded face as stored. PowerPoint writes `application/x-fontdata`; an obfuscated
/// font (`application/vnd.openxmlformats-officedocument.obfuscatedFont`) is masked with the
/// GUID its file is named after.
#[derive(Debug, Clone, PartialEq)]
pub struct EmbeddedFontData {
    pub content_type: Option<String>,
    pub font_key: Option<String>,
    pub bytes: Vec<u8>,
}

pub fn embedded_font_data(deck: &PptxDeck, face: &EmbeddedFontFace) -> Result<EmbeddedFontData> {
    let w = deck.working_parts();
    let file = face.part_path.rsplit('/').next().unwrap_or_default();
    let stem = file.split('.').next().unwrap_or_default();
    let guid = stem.trim_start_matches('{').trim_end_matches('}');
    let font_key = (guid.len() == 36
        && guid.char_indices().all(|(i, c)| {
            if matches!(i, 8 | 13 | 18 | 23) {
                c == '-'
            } else {
                c.is_ascii_hexdigit()
            }
        }))
    .then(|| stem.to_owned());
    Ok(EmbeddedFontData {
        content_type: w.content_type(&face.part_path)?.map(|(ct, _)| ct),
        font_key,
        bytes: w.read(&face.part_path)?,
    })
}

/// The batch [PptxDeck::apply_edits] would start: signatures and modify protection need consent.
fn begin<'a>(target: &'a PptxDeck, opts: &EditOptions) -> Result<WorkingParts<'a>> {
    if target.is_digitally_signed() && !opts.strip_signatures {
        return Err(
            OpcError::DigitallySigned("save a separate copy with strip_signatures".into()).into(),
        );
    }
    let mut w = target.working_parts();
    if let Some(protection) = &target.summary().protection {
        if !opts.force_unprotect {
            return Err(PptxError::Protected);
        }
        let mut xml = w.read_utf8(target.main_part())?;
        let span = protection.xml_span;
        xml.replace_range(span.start..span.end, "");
        w.stage(target.main_part(), xml);
    }
    Ok(w)
}

fn finish(
    deck: &PptxDeck,
    mut w: WorkingParts<'_>,
    opts: &EditOptions,
    notes: Vec<String>,
) -> Result<(PackagePatch, EditReplay)> {
    crate::template::instantiate_fast(
        &mut w,
        deck.main_part(),
        opts.strip_macros,
        deck.index.presentation_ct.as_deref(),
        deck.has_vba_macros(),
    )?;
    let (patch, mut replay) = w.into_patch_and_replay(opts.strip_signatures)?;
    replay.notes = notes;
    Ok((patch, replay))
}

/// The deck with only `ids`, in that order. Deleting a slide drops what only it used.
fn keep<'a>(deck: &'a PptxDeck, ids: &[u32]) -> Result<WorkingParts<'a>> {
    for id in ids {
        deck.slide_part(*id)?;
    }
    let mut w = deck.working_parts();
    let main = deck.main_part();
    for s in deck.slides().iter().filter(|s| !ids.contains(&s.slide_id)) {
        slide_ops::delete_slide(&mut w, main, s.slide_id)?;
    }
    for (index, id) in ids.iter().enumerate() {
        slide_ops::reorder_slide(&mut w, main, *id, index)?;
    }
    Ok(w)
}

/// A new package, so the source's signatures could no longer verify.
fn save(deck: &PptxDeck, w: WorkingParts<'_>) -> Result<Vec<u8>> {
    deck.save_patched_to_bytes(&w.into_patch_and_replay(true)?.0)
}

/// One copy from `source` into `w`. Each source part is copied once and keeps its
/// relationship IDs: it gets a fresh `.rels`, so they cannot collide.
struct Transfer<'s, 'd> {
    source: &'s PptxDeck,
    src: WorkingParts<'s>,
    w: WorkingParts<'d>,
    main: String,
    /// Lowercase source part to destination part.
    copies: BTreeMap<String, String>,
    /// Transferred slides, named before anything is copied so jumps between them survive.
    slides: BTreeMap<String, String>,
    source_slides: BTreeSet<String>,
    /// Source layouts the transferred slides use. A copied master keeps only these.
    layouts: BTreeSet<String>,
    notes_master: Option<String>,
    added_notes_master: Option<String>,
    masters: Vec<String>,
    /// Copied comment parts with their destination slides.
    comments: Vec<(String, String)>,
    /// Source custom show IDs to new ones; None for shows left behind.
    shows: BTreeMap<u32, Option<u32>>,
    authors: BTreeMap<(bool, String), Option<String>>,
}

impl<'s, 'd> Transfer<'s, 'd> {
    fn new(source: &'s PptxDeck, w: WorkingParts<'d>, main: &str) -> Result<Self> {
        Ok(Self {
            source,
            src: source.working_parts(),
            notes_master: related(&w, main, REL_NOTES_MASTER)?,
            w,
            main: main.into(),
            copies: BTreeMap::new(),
            slides: BTreeMap::new(),
            source_slides: source
                .slides()
                .iter()
                .map(|s| s.part_path.to_ascii_lowercase())
                .collect(),
            layouts: BTreeSet::new(),
            added_notes_master: None,
            masters: vec![],
            comments: vec![],
            shows: BTreeMap::new(),
            authors: BTreeMap::new(),
        })
    }

    /// A free destination name with the source part's folder, stem and extension.
    fn alloc(&mut self, part: &str) -> String {
        let (dir, file) = part.rsplit_once('/').unwrap_or(("", part));
        let (name, ext) = file
            .rsplit_once('.')
            .map_or((file, String::new()), |(n, e)| (n, format!(".{e}")));
        let stem = name.trim_end_matches(|c: char| c.is_ascii_digit());
        let dir = if dir.is_empty() {
            String::new()
        } else {
            format!("{dir}/")
        };
        let dest = (1..)
            .map(|n| format!("{dir}{stem}{n}{ext}"))
            .find(|p| !self.w.has_part(p))
            .unwrap();
        self.w.stage(&dest, Vec::new());
        dest
    }

    fn copy(&mut self, part: &str) -> Result<String> {
        let key = part.to_ascii_lowercase();
        if let Some(done) = self.copies.get(&key) {
            return Ok(done.clone());
        }
        let dest = match self.slides.get(&key) {
            Some(slide) => slide.clone(),
            None => self.alloc(part),
        };
        self.copies.insert(key, dest.clone());
        let mut dropped = BTreeSet::new();
        let mut rels = String::new();
        for r in self.src.read_rels(part)? {
            let mut target = r.target.clone();
            if !r.is_external() {
                match self.follow(&dest, &r, &resolve_rel_target(part, &r.target)?)? {
                    Some(to) => target = to,
                    None => {
                        dropped.insert(r.id);
                        continue;
                    }
                }
            }
            let mode = r.target_mode.as_ref().map_or_else(String::new, |m| {
                format!(r#" TargetMode="{}""#, xml_escape_attr(m))
            });
            rels += &format!(
                r#"<Relationship Id="{}" Type="{}" Target="{}"{mode}/>"#,
                xml_escape_attr(&r.id),
                xml_escape_attr(&r.rel_type),
                xml_escape_attr(&target)
            );
        }
        if self.src.has_part(&rels_path_for(part)) {
            self.w.stage(
                &rels_path_for(&dest),
                format!(r#"<Relationships xmlns="{RELS_NS}">{rels}</Relationships>"#),
            );
        }
        let data = self.src.read(part)?;
        let data = self.rewrite(part, &data, &dropped)?.unwrap_or(data);
        self.w.stage(&dest, data);
        let ext = dest.rsplit_once('.').map_or("", |(_, e)| e);
        match self.src.content_type(part)? {
            Some((ct, true)) => self.w.ensure_ct_override(&dest, &ct)?,
            Some((ct, false)) => self.w.ensure_ct_for_part(&dest, ext, &ct)?,
            None => {}
        }
        Ok(dest)
    }

    /// The new target of a relationship from `owner`, a destination part, or None to drop it.
    fn follow(&mut self, owner: &str, rel: &Relationship, path: &str) -> Result<Option<String>> {
        let key = path.to_ascii_lowercase();
        let kind = rel.rel_type.as_str();
        let to =
            if kind == REL_SLIDE || (kind == REL_HYPERLINK && self.source_slides.contains(&key)) {
                self.slides.get(&key).cloned()
            } else if kind == REL_SLIDE_LAYOUT && !self.layouts.contains(&key) {
                None
            } else if !self.src.has_part(path) {
                return Ok(Some(rel.target.clone()));
            } else if kind == REL_NOTES_MASTER && self.notes_master.is_some() {
                self.notes_master.clone()
            } else {
                let fresh = !self.copies.contains_key(&key);
                let dest = self.copy(path)?;
                if fresh {
                    match kind {
                        REL_SLIDE_MASTER => self.masters.push(dest.clone()),
                        REL_NOTES_MASTER => {
                            self.notes_master = Some(dest.clone());
                            self.added_notes_master = Some(dest.clone());
                        }
                        REL_COMMENTS_LEGACY | REL_COMMENTS_MODERN => {
                            self.comments.push((dest.clone(), owner.into()))
                        }
                        _ => {}
                    }
                }
                Some(dest)
            };
        Ok(to.map(|to| relative(owner, &to)))
    }

    /// Drop markup that uses a `dropped` relationship or a custom show left behind, and
    /// renumber custom show links. None when nothing changes.
    fn rewrite(
        &self,
        part: &str,
        data: &[u8],
        dropped: &BTreeSet<String>,
    ) -> Result<Option<Vec<u8>>> {
        let link = SHOW_LINK.as_bytes();
        if dropped.is_empty() && !data.windows(link.len()).any(|w| w == link) {
            return Ok(None);
        }
        let xml = self.src.read_utf8(part)?;
        let mut edits = vec![];
        edit_tree(
            &scan(&xml, None)?,
            &mut |n| {
                if rel_attrs(n).any(|(_, id)| dropped.contains(id)) {
                    return Ok(Some(String::new()));
                }
                let Some(rest) = n.attr("action").and_then(|a| a.strip_prefix(SHOW_LINK)) else {
                    return Ok(None);
                };
                let end = rest
                    .find(|c: char| !c.is_ascii_digit())
                    .unwrap_or(rest.len());
                let show = rest[..end]
                    .parse()
                    .ok()
                    .and_then(|id: u32| self.shows.get(&id));
                Ok(Some(match show.copied().flatten() {
                    Some(new) => {
                        let action = format!("{SHOW_LINK}{new}{}", &rest[end..]);
                        patch_attr(n.open(&xml), "action", Some(&action))?
                    }
                    None => String::new(),
                }))
            },
            &mut edits,
        )?;
        Ok(Some(splice(&xml, edits)?.into_bytes()))
    }

    /// Custom shows of the source: ID, name and slide parts.
    fn source_shows(&self) -> Vec<(u32, &'s str, Vec<&'s str>)> {
        let slides = self.source.slides();
        self.source
            .custom_shows()
            .iter()
            .map(|show| {
                let parts = show
                    .slide_rel_ids
                    .iter()
                    .filter_map(|rid| slides.iter().find(|s| &s.rel_id == rid))
                    .map(|s| s.part_path.as_str())
                    .collect();
                (show.id, show.name.as_str(), parts)
            })
            .collect()
    }

    /// A source custom show with a transferred slide comes along under a fresh ID.
    fn plan_shows(&mut self) -> Result<()> {
        let root = parse(&self.w.read_utf8(&self.main)?)?;
        let mut taken: BTreeSet<u32> = list(&root, "custShowLst", "custShow")
            .filter_map(|s| s.num("id"))
            .collect();
        for (id, _, parts) in self.source_shows() {
            let kept = parts
                .iter()
                .any(|p| self.slides.contains_key(&p.to_ascii_lowercase()));
            self.shows.insert(id, kept.then(|| take(&mut taken, 0)));
        }
        Ok(())
    }

    /// List the copied slides at `index`, the copied masters and notes master, with fresh IDs.
    fn register(&mut self, index: usize, slides: &[String]) -> Result<Vec<u32>> {
        let main = self.main.clone();
        let slide_rels = slides
            .iter()
            .map(|p| link(&mut self.w, &main, REL_SLIDE, p))
            .collect::<Result<Vec<_>>>()?;
        let masters = self.masters.clone();
        let master_rels = masters
            .iter()
            .map(|p| link(&mut self.w, &main, REL_SLIDE_MASTER, p))
            .collect::<Result<Vec<_>>>()?;
        let notes_rel = match self.added_notes_master.clone() {
            Some(p) => Some(link(&mut self.w, &main, REL_NOTES_MASTER, &p)?),
            None => None,
        };
        let xml = self.w.read_utf8(&main)?;
        let root = parse(&xml)?;
        let mut edits = vec![];

        let mut used: BTreeSet<u32> = list(&root, "sldMasterIdLst", "sldMasterId")
            .filter_map(|n| n.num("id"))
            .collect();
        for r in self.w.read_rels(&main)? {
            let part = resolve_rel_target(&main, &r.target)?;
            if r.rel_type == REL_SLIDE_MASTER && !masters.contains(&part) && self.w.has_part(&part)
            {
                let master = parse(&self.w.read_utf8(&part)?)?;
                used.extend(
                    list(&master, "sldLayoutIdLst", "sldLayoutId")
                        .filter_map(|n| n.num::<u32>("id")),
                );
            }
        }
        let mut items = String::new();
        for (part, rid) in masters.iter().zip(&master_rels) {
            let id = take(&mut used, MASTER_IDS);
            items += &format!(
                r#"<p:sldMasterId xmlns:p="{NS_PML}" xmlns:r="{NS_REL}" id="{id}" r:id="{rid}"/>"#
            );
            let master = self.w.read_utf8(part)?;
            let mut changes = vec![];
            for n in list(&parse(&master)?, "sldLayoutIdLst", "sldLayoutId") {
                let id = take(&mut used, MASTER_IDS).to_string();
                changes.push((
                    n.span.start..n.body,
                    patch_attr(n.open(&master), "id", Some(&id))?,
                ));
            }
            self.w.stage(part, splice(&master, changes)?);
        }
        if !items.is_empty() {
            edits.push(match root.p("sldMasterIdLst") {
                Some(l) => append(&xml, l, items),
                None => insert(
                    &xml,
                    &root,
                    root.children.first(),
                    format!(r#"<p:sldMasterIdLst xmlns:p="{NS_PML}">{items}</p:sldMasterIdLst>"#),
                ),
            });
        }
        if let Some(rid) = notes_rel {
            let value = format!(
                r#"<p:notesMasterIdLst xmlns:p="{NS_PML}" xmlns:r="{NS_REL}"><p:notesMasterId r:id="{rid}"/></p:notesMasterIdLst>"#
            );
            let before = root.children.iter().find(|c| c.name != "sldMasterIdLst");
            edits.push(insert(&xml, &root, before, value));
        }

        let items: Vec<&Element> = list(&root, "sldIdLst", "sldId").collect();
        let mut taken: BTreeSet<u32> = items.iter().filter_map(|n| n.num("id")).collect();
        let ids = slide_rels
            .iter()
            .map(|_| {
                let id = slide_ops::next_slide_id(&taken)?;
                taken.insert(id);
                Ok(id)
            })
            .collect::<Result<Vec<u32>>>()?;
        if !ids.is_empty() {
            let value: String = ids
                .iter()
                .zip(&slide_rels)
                .map(|(id, rid)| {
                    format!(
                        r#"<p:sldId xmlns:p="{NS_PML}" xmlns:r="{NS_REL}" id="{id}" r:id="{rid}"/>"#
                    )
                })
                .collect();
            edits.push(match root.p("sldIdLst") {
                Some(l) => insert(&xml, l, items.get(index).copied(), value),
                None => insert(
                    &xml,
                    &root,
                    root.children.iter().find(|c| {
                        !matches!(
                            c.name.as_str(),
                            "sldMasterIdLst" | "notesMasterIdLst" | "handoutMasterIdLst"
                        )
                    }),
                    format!(r#"<p:sldIdLst xmlns:p="{NS_PML}">{value}</p:sldIdLst>"#),
                ),
            });
            let at = |i: Option<usize>| i.and_then(|i| items.get(i)).and_then(|n| n.num("id"));
            edits.extend(sections(
                &xml,
                &root,
                &ids,
                at(index.checked_sub(1)),
                at(Some(index)),
            ));
        }

        let mut shows = String::new();
        for (id, name, parts) in self.source_shows() {
            let Some(Some(new)) = self.shows.get(&id) else {
                continue;
            };
            let mut sld = String::new();
            for p in parts {
                let dest = self.slides.get(&p.to_ascii_lowercase());
                if let Some(i) = slides.iter().position(|s| Some(s) == dest) {
                    sld += &format!(r#"<p:sld r:id="{}"/>"#, slide_rels[i]);
                }
            }
            shows += &format!(
                r#"<p:custShow xmlns:p="{NS_PML}" xmlns:r="{NS_REL}" name="{}" id="{new}"><p:sldLst>{sld}</p:sldLst></p:custShow>"#,
                xml_escape_attr(name)
            );
        }
        if !shows.is_empty() {
            edits.push(match root.p("custShowLst") {
                Some(l) => append(&xml, l, shows),
                None => insert(
                    &xml,
                    &root,
                    root.children.iter().find(|c| {
                        matches!(
                            c.name.as_str(),
                            "photoAlbum"
                                | "custDataLst"
                                | "kinsoku"
                                | "defaultTextStyle"
                                | "modifyVerifier"
                                | "extLst"
                        )
                    }),
                    format!(r#"<p:custShowLst xmlns:p="{NS_PML}">{shows}</p:custShowLst>"#),
                ),
            });
        }
        self.w.stage(&main, splice(&xml, edits)?);
        Ok(ids)
    }

    /// Point copied comments at destination authors, then renumber them for their new slides.
    fn fix_comments(&mut self, slides: &[String], ids: &[u32]) -> Result<()> {
        for (part, slide) in std::mem::take(&mut self.comments) {
            let Some(i) = slides.iter().position(|s| *s == slide) else {
                continue;
            };
            let xml = self.w.read_utf8(&part)?;
            let root = scan(&xml, None)?;
            let legacy = root.uri == NS_PML;
            let mut edits = vec![];
            for n in nodes(&root) {
                if let Some(id) = n.attr("authorId") {
                    if let Some(to) = self.author(legacy, id)? {
                        edits.push((
                            n.span.start..n.body,
                            patch_attr(n.open(&xml), "authorId", Some(&to))?,
                        ));
                    }
                }
            }
            self.w.stage(&part, splice(&xml, edits)?);
            clone_comments(&mut self.w, &self.main, &part, &part, ids[i])?;
        }
        Ok(())
    }

    /// The destination ID for source comment author `id`: the author with the same name
    /// (or modern GUID), or a copy of the source author.
    fn author(&mut self, legacy: bool, id: &str) -> Result<Option<String>> {
        let key = (legacy, id.to_owned());
        if let Some(done) = self.authors.get(&key) {
            return Ok(done.clone());
        }
        let kind = if legacy {
            REL_COMMENT_AUTHORS_LEGACY
        } else {
            REL_AUTHORS_MODERN
        };
        let mut found = None;
        if let Some(from) = related(&self.src, self.source.main_part(), kind)? {
            let src = self.src.read_utf8(&from)?;
            let source = scan(&src, None)?;
            if let Some(a) = source.children.iter().find(|a| a.attr("id") == Some(id)) {
                let path = match related(&self.w, &self.main, kind)? {
                    Some(path) => path,
                    None => {
                        let path = if self.w.has_part(&from) {
                            self.alloc(&from)
                        } else {
                            from.clone()
                        };
                        let open = source
                            .open(&src)
                            .trim_end_matches('>')
                            .trim_end_matches('/');
                        self.w.stage(&path, format!("{open}/>"));
                        let main = self.main.clone();
                        link(&mut self.w, &main, kind, &path)?;
                        if let Some((ct, _)) = self.src.content_type(&from)? {
                            self.w.ensure_ct_override(&path, &ct)?;
                        }
                        path
                    }
                };
                let xml = self.w.read_utf8(&path)?;
                let list = scan(&xml, None)?;
                let name = a.attr("name");
                let same = list.children.iter().find(|d| {
                    (!legacy && d.attr("id") == Some(id))
                        || (name.is_some() && d.attr("name") == name)
                });
                found = Some(match same {
                    Some(d) => d.attr("id").unwrap_or_default().to_owned(),
                    None => {
                        let new = if legacy {
                            (0u32..)
                                .map(|n| n.to_string())
                                .find(|n| list.children.iter().all(|d| d.attr("id") != Some(n)))
                                .unwrap()
                        } else {
                            id.to_owned()
                        };
                        let text =
                            patch_attr(a.open(&src), "id", Some(&new))? + &src[a.body..a.span.end];
                        let change = append(&xml, &list, moved(&text, a, a.open(&src), &list));
                        self.w.stage(&path, splice(&xml, vec![change])?);
                        new
                    }
                });
            }
        }
        self.authors.insert(key, found.clone());
        Ok(found)
    }
}

/// Edits from `f` over `n` and its descendants. `f` gives None to keep an element, an empty
/// string to remove it with its content, or a replacement opening tag.
fn edit_tree(
    n: &Element,
    f: &mut impl FnMut(&Element) -> Result<Option<String>>,
    out: &mut Vec<Change>,
) -> Result<()> {
    match f(n)? {
        Some(s) if s.is_empty() => {
            out.push((n.range(), s));
            return Ok(());
        }
        Some(open) => out.push((n.span.start..n.body, open)),
        None => {}
    }
    for c in &n.children {
        edit_tree(c, f, out)?;
    }
    Ok(())
}

/// Attributes in the relationships namespace, such as `r:id`, `r:embed` and `r:dm`.
fn rel_attrs(n: &Element) -> impl Iterator<Item = (&str, &str)> + '_ {
    n.attrs.iter().filter_map(|(key, value)| {
        let (prefix, _) = key.split_once(':')?;
        (n.namespaces.get(prefix)? == NS_REL).then_some((key.as_str(), value.as_str()))
    })
}

/// `text`, the markup of `n` with opening tag `open` in its source, declaring the
/// namespace bindings it inherited there that `parent` lacks.
fn moved(text: &str, n: &Element, open: &str, parent: &Element) -> String {
    let mut decls = String::new();
    for (prefix, uri) in n.namespaces.iter() {
        let attr = if prefix.is_empty() {
            "xmlns".to_owned()
        } else {
            format!("xmlns:{prefix}")
        };
        if parent.namespaces.get(prefix) != Some(uri) && !open.contains(&format!("{attr}=")) {
            decls += &format!(r#" {attr}="{}""#, xml_escape_attr(uri));
        }
    }
    let at = text
        .find(|c: char| c.is_ascii_whitespace() || c == '/' || c == '>')
        .unwrap_or(text.len());
    format!("{}{decls}{}", &text[..at], &text[at..])
}

/// A relationship target from `from` to `to`, relative to `from`'s folder.
fn relative(from: &str, to: &str) -> String {
    let dir: Vec<&str> = from
        .rsplit_once('/')
        .map_or(vec![], |(d, _)| d.split('/').collect());
    let to: Vec<&str> = to.split('/').collect();
    let common = dir
        .iter()
        .zip(&to[..to.len() - 1])
        .take_while(|(a, b)| a.eq_ignore_ascii_case(b))
        .count();
    "../".repeat(dir.len() - common) + &to[common..].join("/")
}

fn link(w: &mut WorkingParts<'_>, main: &str, kind: &str, part: &str) -> Result<String> {
    w.ensure_rel(main, kind, &relative(main, part), false)
}

fn list<'a>(root: &'a Element, container: &str, tag: &'a str) -> impl Iterator<Item = &'a Element> {
    root.p(container)
        .into_iter()
        .flat_map(|n| &n.children)
        .filter(move |n| n.is(NS_PML, tag))
}

fn take(used: &mut BTreeSet<u32>, start: u32) -> u32 {
    let id = (start..).find(|n| !used.contains(n)).unwrap();
    used.insert(id);
    id
}

fn tree(root: &Element) -> Result<&Element> {
    root.p("cSld")
        .and_then(|s| s.p("spTree"))
        .ok_or_else(|| PptxError::InvalidPptx("missing spTree".into()))
}

/// New slides join the section of the slide before them, or of the one after at the front.
fn sections(
    xml: &str,
    root: &Element,
    ids: &[u32],
    prev: Option<u32>,
    next: Option<u32>,
) -> Option<Change> {
    let lst = nodes(root).find(|n| n.is(NS_P14, "sectionLst"))?;
    let value: String = ids
        .iter()
        .map(|id| format!(r#"<p14:sldId xmlns:p14="{NS_P14}" id="{id}"/>"#))
        .collect();
    let find = |id: Option<u32>| {
        nodes(lst).find(|n| id.is_some() && n.is(NS_P14, "sldId") && n.num("id") == id)
    };
    if let Some(n) = find(prev) {
        return Some((n.span.end..n.span.end, value));
    }
    if let Some(n) = find(next) {
        return Some((n.span.start..n.span.start, value));
    }
    let section = lst.child(NS_P14, "section")?;
    Some(match section.child(NS_P14, "sldIdLst") {
        Some(l) => append(xml, l, value),
        None => append(
            xml,
            section,
            format!(r#"<p14:sldIdLst xmlns:p14="{NS_P14}">{value}</p14:sldIdLst>"#),
        ),
    })
}

#[test]
fn relative_targets() {
    assert_eq!(
        relative("ppt/slides/slide1.xml", "ppt/media/image1.png"),
        "../media/image1.png"
    );
    assert_eq!(
        relative("ppt/presentation.xml", "ppt/slides/slide2.xml"),
        "slides/slide2.xml"
    );
    assert_eq!(
        relative("ppt/charts/chart1.xml", "ppt/charts/style1.xml"),
        "style1.xml"
    );
    assert_eq!(
        relative("ppt/slides/slide1.xml", "docProps/x.xml"),
        "../../docProps/x.xml"
    );
}
