//! Read-through package view for a single edit batch.
use crate::{EditReplay, PartDelta, PptxError, Result};
use bitefoundry_opc::{self as opc, rels_path_for, OpcPackage, PackagePatch, Relationship};
use std::collections::{BTreeMap, BTreeSet, HashMap, VecDeque};
use std::sync::{Arc, Mutex};

pub const CONTENT_TYPES: &str = "[Content_Types].xml";
pub const EMPTY_RELS: &str =
    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#;

/// Bytes of untouched base parts, shared by a deck and every view derived from it.
const PART_CACHE_BYTES: usize = 32 * 1024 * 1024;

#[derive(Clone)]
struct CachedPart {
    bytes: Arc<[u8]>,
    /// Passed the DOCTYPE and UTF-8 checks of [WorkingParts::read_utf8].
    utf8_xml_ok: bool,
}

#[derive(Default)]
pub(crate) struct PartCache {
    parts: HashMap<String, CachedPart>,
    order: VecDeque<String>,
    size: usize,
    pub(crate) hits: u64,
    pub(crate) inflates: u64,
}
impl PartCache {
    fn lookup(&mut self, name: &str) -> Option<CachedPart> {
        let hit = self.parts.get(name).cloned();
        if hit.is_some() {
            self.hits += 1;
        } else {
            self.inflates += 1;
        }
        hit
    }
    fn store(&mut self, name: &str, part: CachedPart) {
        if let Some(old) = self.parts.get_mut(name) {
            old.utf8_xml_ok |= part.utf8_xml_ok;
            return;
        }
        let len = part.bytes.len();
        if len > PART_CACHE_BYTES {
            return;
        }
        while self.size + len > PART_CACHE_BYTES {
            let Some(old) = self.order.pop_front() else {
                break;
            };
            self.size -= self.parts.remove(&old).map_or(0, |p| p.bytes.len());
        }
        self.size += len;
        self.order.push_back(name.to_owned());
        self.parts.insert(name.to_owned(), part);
    }
}

pub struct WorkingParts<'a> {
    pkg: &'a OpcPackage,
    /// The shared cache and the lowercase parts it must not serve (edited in memory).
    cache: Option<(&'a Mutex<PartCache>, &'a BTreeSet<String>)>,
    pending: BTreeMap<String, Option<Vec<u8>>>,
    /// Stages and removals so far, and each pending part's count at its last one.
    puts: u64,
    stamps: BTreeMap<String, u64>,
    /// What the batch's [crate::PptxEdit::AddPart]s created and no edit deleted since.
    pub(crate) added: opc::AddedParts,
}
impl opc::PartView for WorkingParts<'_> {
    fn stored_name(&self, name: &str) -> Option<String> {
        self.has_part(name).then(|| self.key(name).to_owned())
    }
    fn part_bytes(&self, name: &str) -> std::result::Result<Vec<u8>, opc::OpcError> {
        self.read(name).map_err(|e| opc::OpcError::Raw {
            part: name.into(),
            message: e.to_string(),
        })
    }
}
impl<'a> WorkingParts<'a> {
    pub fn new(pkg: &'a OpcPackage) -> Self {
        Self {
            pkg,
            cache: None,
            pending: BTreeMap::new(),
            puts: 0,
            stamps: BTreeMap::new(),
            added: Default::default(),
        }
    }
    pub(crate) fn with_cache(
        pkg: &'a OpcPackage,
        cache: &'a Mutex<PartCache>,
        overlay: &'a BTreeSet<String>,
    ) -> Self {
        Self {
            cache: Some((cache, overlay)),
            ..Self::new(pkg)
        }
    }
    pub(crate) fn pkg(&self) -> &'a OpcPackage {
        self.pkg
    }
    /// Grows each time `part` is staged or removed; 0 while it never was.
    pub(crate) fn stamp(&self, part: &str) -> u64 {
        self.stamps.get(self.key(part)).copied().unwrap_or(0)
    }
    /// A base part, through the shared cache when this view has one and `key` is not
    /// edited in memory. `xml` checks it as [WorkingParts::read_utf8] does.
    pub(crate) fn read_base(&self, key: &str, xml: bool) -> Result<Arc<[u8]>> {
        let check = |bytes: &[u8]| -> Result<()> {
            opc::reject_doctype(key, bytes)?;
            std::str::from_utf8(bytes)
                .map_err(|e| PptxError::InvalidPptx(format!("{key}: {e}")))?;
            Ok(())
        };
        let cache = self
            .cache
            .filter(|(_, overlay)| !overlay.contains(&key.to_ascii_lowercase()));
        let Some((cache, _)) = cache else {
            let bytes = self.pkg.read_part(key)?;
            if xml {
                check(&bytes)?;
            }
            return Ok(bytes.into());
        };
        let lock = || cache.lock().unwrap_or_else(|e| e.into_inner());
        let hit = lock().lookup(key);
        let (bytes, ok) = match &hit {
            Some(part) => (Arc::clone(&part.bytes), part.utf8_xml_ok),
            None => (Arc::from(self.pkg.read_part(key)?), false),
        };
        let checked = xml && !ok;
        if checked {
            check(&bytes)?;
        }
        if hit.is_none() || checked {
            let part = CachedPart {
                bytes: Arc::clone(&bytes),
                utf8_xml_ok: checked,
            };
            lock().store(key, part);
        }
        Ok(bytes)
    }
    fn key<'b>(&'b self, name: &'b str) -> &'b str {
        self.pkg
            .find_part_ci(name)
            .or_else(|| {
                self.pending
                    .keys()
                    .find(|n| n.eq_ignore_ascii_case(name))
                    .map(String::as_str)
            })
            .unwrap_or(name)
    }
    pub fn read(&self, name: &str) -> Result<Vec<u8>> {
        let key = self.key(name);
        match self.pending.get(key) {
            Some(v) => v.clone().ok_or_else(|| PptxError::NotFound(name.into())),
            None => Ok(self.read_base(key, false)?.to_vec()),
        }
    }
    pub fn read_utf8(&self, name: &str) -> Result<String> {
        let key = self.key(name);
        let bytes = match self.pending.get(key) {
            Some(_) => {
                let bytes = self.read(name)?;
                opc::reject_doctype(name, &bytes)?;
                bytes
            }
            None => self.read_base(key, true)?.to_vec(),
        };
        String::from_utf8(bytes).map_err(|e| PptxError::InvalidPptx(format!("{name}: {e}")))
    }
    pub fn has_part(&self, name: &str) -> bool {
        let key = self.key(name);
        self.pending
            .get(key)
            .map_or_else(|| self.pkg.has_part(key), Option::is_some)
    }
    pub fn part_names(&self) -> BTreeSet<String> {
        let mut names: BTreeSet<_> = self.pkg.entry_names().iter().cloned().collect();
        for (name, data) in &self.pending {
            if data.is_some() {
                names.insert(name.clone());
            } else {
                names.remove(name);
            }
        }
        names
    }
    pub fn stage(&mut self, part: &str, data: impl Into<Vec<u8>>) {
        self.put(part, Some(data.into()));
    }
    pub fn remove(&mut self, part: &str) {
        self.put(part, None);
    }
    fn put(&mut self, part: &str, data: Option<Vec<u8>>) {
        let key = self.key(part).to_owned();
        if data.is_none() {
            self.added.part_removed(&key);
        }
        self.puts += 1;
        self.stamps.insert(key.clone(), self.puts);
        self.pending.insert(key, data);
    }
    pub(crate) fn slide_ids(&self) -> Result<BTreeMap<String, u32>> {
        let main = crate::slide_ops::related(self, "", crate::xml_util::REL_OFFICE_DOCUMENT)?
            .unwrap_or_else(|| "ppt/presentation.xml".into());
        Ok(crate::slide_ops::slides(self, &main)?
            .into_iter()
            .map(|(id, _, part)| (part, id))
            .collect())
    }
    pub fn read_rels(&self, source: &str) -> Result<Vec<Relationship>> {
        let path = rels_path_for(source);
        if !self.has_part(&path) {
            return Ok(Vec::new());
        }
        Ok(opc::parse_relationships(&path, &self.read(&path)?)?)
    }
    /// Target is relative to source, absolute within the package, or an external URL.
    pub fn ensure_rel(
        &mut self,
        source: &str,
        kind: &str,
        target: &str,
        external: bool,
    ) -> Result<String> {
        let rels = self.read_rels(source)?;
        let resolved = (!external)
            .then(|| opc::resolve_rel_target(source, target))
            .transpose()?;
        for r in rels
            .iter()
            .filter(|r| r.rel_type == kind && r.is_external() == external)
        {
            if r.target == target
                || resolved.as_ref().is_some_and(|path| {
                    opc::resolve_rel_target(source, &r.target)
                        .is_ok_and(|p| p.eq_ignore_ascii_case(path))
                })
            {
                return Ok(r.id.clone());
            }
        }
        opc::validate_xml10_str(target)?;
        let path = rels_path_for(source);
        let xml = if self.has_part(&path) {
            self.read(&path)?
        } else {
            EMPTY_RELS.into()
        };
        let id = opc::next_rel_id(&rels);
        let add = if external {
            opc::add_external_relationship
        } else {
            opc::add_relationship
        };
        self.stage(&path, add(&xml, &id, kind, target)?);
        Ok(id)
    }
    pub fn remove_rel(&mut self, source: &str, id: &str) -> Result<()> {
        let path = rels_path_for(source);
        if self.has_part(&path) {
            if let Some(xml) = opc::remove_relationship_by_id(&self.read(&path)?, id)? {
                self.stage(&path, xml);
            }
        }
        Ok(())
    }
    pub fn ensure_ct_override(&mut self, part: &str, mime: &str) -> Result<()> {
        // Changing only ContentType keeps extension attributes, order and quotes.
        let mut xml = self.read_utf8(CONTENT_TYPES)?;
        let root = crate::xml_util::parse(&xml)?;
        if let Some(node) = root.children.iter().find(|n| {
            n.is(&root.uri, "Override")
                && n.attr("PartName").is_some_and(|p| {
                    p.trim_start_matches('/')
                        .eq_ignore_ascii_case(part.trim_start_matches('/'))
                })
        }) {
            if node.attr("ContentType") != Some(mime) {
                let tag = crate::xml_util::patch_attr(node.open(&xml), "ContentType", Some(mime))?;
                xml.replace_range(node.span.start..node.body, &tag);
                self.stage(CONTENT_TYPES, xml);
            }
        } else if let Some(data) = opc::ensure_content_type_override(xml.as_bytes(), part, mime)? {
            self.stage(CONTENT_TYPES, data);
        }
        Ok(())
    }
    pub fn ensure_ct_default(&mut self, ext: &str, mime: &str) -> Result<()> {
        match opc::ensure_content_type_default(&self.read(CONTENT_TYPES)?, ext, mime)? {
            opc::ContentTypeUpdate::Updated(xml) => self.stage(CONTENT_TYPES, xml),
            opc::ContentTypeUpdate::Unchanged => {}
            opc::ContentTypeUpdate::Conflict { existing } => {
                return Err(PptxError::InvalidPptx(format!(
                    "{ext} already mapped to {existing}"
                )))
            }
        }
        Ok(())
    }
    pub fn ensure_ct_for_part(&mut self, part: &str, ext: &str, mime: &str) -> Result<()> {
        match opc::ensure_content_type_default(&self.read(CONTENT_TYPES)?, ext, mime)? {
            opc::ContentTypeUpdate::Updated(xml) => self.stage(CONTENT_TYPES, xml),
            opc::ContentTypeUpdate::Unchanged => {}
            opc::ContentTypeUpdate::Conflict { .. } => self.ensure_ct_override(part, mime)?,
        }
        Ok(())
    }
    /// The part's content type, and whether an Override rather than its extension's Default
    /// gives it.
    pub fn content_type(&self, part: &str) -> Result<Option<(String, bool)>> {
        let types = crate::xml_util::parse(&self.read_utf8(CONTENT_TYPES)?)?;
        Ok(content_type_in(&types, part))
    }
    pub fn remove_ct_override(&mut self, part: &str) -> Result<()> {
        if let Some(xml) = opc::remove_content_type_override(&self.read(CONTENT_TYPES)?, part)? {
            self.stage(CONTENT_TYPES, xml);
        }
        Ok(())
    }
    pub fn next_part_path(&self, prefix: &str, ext: &str) -> String {
        (1..)
            .map(|n| format!("{prefix}{n}.{}", ext.trim_start_matches('.')))
            .find(|p| !self.has_part(p))
            .unwrap()
    }
    pub fn into_patch_and_replay(
        mut self,
        strip_signatures: bool,
    ) -> Result<(PackagePatch, EditReplay)> {
        let mut patch = PackagePatch {
            strip_signatures,
            ..Default::default()
        };
        let mut replay = EditReplay::default();
        let pending = std::mem::take(&mut self.pending);
        // Before is the package's part, never a value staged earlier in this batch.
        let before = |part: &str| -> Result<Option<Vec<u8>>> {
            self.pkg
                .has_part(part)
                .then(|| Ok(self.read_base(part, false)?.to_vec()))
                .transpose()
        };
        for (part, after) in pending {
            let before = before(&part)?;
            if before == after {
                continue;
            }
            match &after {
                Some(data) if before.is_some() => patch.replace(&part, data.clone()),
                Some(data) => patch.add(&part, data.clone()),
                None => patch.remove(&part),
            };
            replay.deltas.push(PartDelta {
                part,
                before,
                after,
            });
        }
        // OPC owns signature graph traversal. Include its implicit edits in undo.
        if strip_signatures && self.pkg.is_digitally_signed()?.is_some() {
            let effective = self.pkg.resolve_effective_patch(&patch)?;
            // Refuse here what saving would refuse, without building a ZIP.
            self.pkg.apply_patch_in_memory(&effective)?;
            let removed = effective.removed.iter().map(|p| (p, None));
            let written = effective.modified.iter().chain(&effective.added);
            for (part, after) in removed.chain(written.map(|(p, d)| (p, Some(d)))) {
                replay.deltas.retain(|d| d.part != *part);
                let before = before(part)?;
                if before.as_ref() != after {
                    replay.deltas.push(PartDelta {
                        part: part.clone(),
                        before,
                        after: after.cloned(),
                    });
                }
            }
        }
        Ok((patch, replay))
    }
}

/// The content type `types` (a parsed `[Content_Types].xml`) gives `part`, and whether an
/// Override rather than its extension's Default gives it.
pub(crate) fn content_type_in(
    types: &crate::xml_util::Element,
    part: &str,
) -> Option<(String, bool)> {
    let part = part.trim_start_matches('/');
    let find = |kind: &str, key: &str, value: &str| {
        types
            .children
            .iter()
            .find(|n| {
                n.name == kind
                    && n.attr(key)
                        .is_some_and(|v| v.trim_start_matches('/').eq_ignore_ascii_case(value))
            })
            .and_then(|n| n.attr("ContentType"))
            .map(str::to_owned)
    };
    let ext = part.rsplit('/').next().and_then(|f| f.rsplit_once('.'));
    find("Override", "PartName", part)
        .map(|ct| (ct, true))
        .or_else(|| Some((find("Default", "Extension", ext?.1)?, false)))
}
