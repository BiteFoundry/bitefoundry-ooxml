//! Read-through package view for a single edit batch.
use crate::{EditReplay, OpcConfig, PartDelta, PptxError, Result};
use bitefoundry_opc::{self as opc, rels_path_for, OpcPackage, PackagePatch, Relationship};
use std::collections::{BTreeMap, BTreeSet};

pub const CONTENT_TYPES: &str = "[Content_Types].xml";
pub const EMPTY_RELS: &str =
    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#;

pub struct WorkingParts<'a> {
    pkg: &'a OpcPackage,
    cfg: OpcConfig,
    pending: BTreeMap<String, Option<Vec<u8>>>,
}
impl<'a> WorkingParts<'a> {
    pub fn new(pkg: &'a OpcPackage) -> Self {
        Self::with_config(pkg, OpcConfig::default())
    }
    pub(crate) fn with_config(pkg: &'a OpcPackage, cfg: OpcConfig) -> Self {
        Self {
            pkg,
            cfg,
            pending: BTreeMap::new(),
        }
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
            None => Ok(self.pkg.read_part(key)?),
        }
    }
    pub fn read_utf8(&self, name: &str) -> Result<String> {
        let bytes = self.read(name)?;
        opc::reject_doctype(name, &bytes)?;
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
        let key = self.key(part).to_owned();
        self.pending.insert(key, Some(data.into()));
    }
    pub fn remove(&mut self, part: &str) {
        let key = self.key(part).to_owned();
        self.pending.insert(key, None);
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
        Ok(find("Override", "PartName", part)
            .map(|ct| (ct, true))
            .or_else(|| Some((find("Default", "Extension", ext?.1)?, false))))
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
        self,
        strip_signatures: bool,
    ) -> Result<(PackagePatch, EditReplay)> {
        let mut patch = PackagePatch {
            strip_signatures,
            ..Default::default()
        };
        let mut replay = EditReplay::default();
        for (part, after) in self.pending {
            let before = self
                .pkg
                .has_part(&part)
                .then(|| self.pkg.read_part(&part))
                .transpose()?;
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
            let saved = OpcPackage::from_bytes(self.pkg.save_patched_to_bytes(&patch)?, self.cfg)?;
            // OPC drops the signature parts and updates root rels and overrides.
            // Leave unrelated media and explicitly staged changes alone.
            for part in self.pkg.entry_names() {
                let removed = !saved.has_part(part);
                if !removed
                    && !part.eq_ignore_ascii_case(CONTENT_TYPES)
                    && !part.eq_ignore_ascii_case("_rels/.rels")
                {
                    continue;
                }
                replay.deltas.retain(|d| d.part != *part);
                let after = (!removed).then(|| saved.read_part(part)).transpose()?;
                let before = Some(self.pkg.read_part(part)?);
                if before != after {
                    replay.deltas.push(PartDelta {
                        part: part.clone(),
                        before,
                        after,
                    });
                }
            }
        }
        Ok((patch, replay))
    }
}
