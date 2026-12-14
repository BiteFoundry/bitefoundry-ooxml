//! Lossless PresentationML editing. Open an immutable deck, prepare a batch with
//! [PptxDeck::apply_edits], then save its patch or keep the replay for undo.
pub mod blank;
pub mod charts;
pub mod fill;
pub mod inherit;
pub mod media;
pub mod notes_comments;
pub mod overlay;
pub mod sanitize;
pub mod shapes;
pub mod slide_ops;
pub mod tables;
pub mod template;
pub mod text;
pub mod theme;
pub mod types;
pub mod xml_util;

use bitefoundry_opc::{self as opc, OpcError};
pub use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
pub use blank::blank_presentation_bytes;
pub use inherit::{Background, Inheritance, SlideInheritance};
pub use overlay::WorkingParts;
use std::path::{Path, PathBuf};
pub use theme::{ColorMap, Theme};
pub use types::*;
use xml_util::{REL_CORE, REL_OFFICE_DOCUMENT};

#[cfg(feature = "tui")]
pub mod tui;

pub struct PptxDeck {
    package: OpcPackage,
    source: Option<PathBuf>,
    main_part: String,
    index: inherit::Index,
}
impl PptxDeck {
    pub fn open(path: impl AsRef<Path>) -> Result<Self> {
        Self::open_with_config(path, OpcConfig::default())
    }
    pub fn open_with_config(path: impl AsRef<Path>, cfg: OpcConfig) -> Result<Self> {
        let path = path.as_ref();
        let pkg = OpcPackage::open_with_config(path, cfg)?;
        Self::load(pkg, Some(path.canonicalize().map_err(OpcError::from)?))
    }
    pub fn from_bytes(bytes: Vec<u8>, cfg: OpcConfig) -> Result<Self> {
        Self::load(OpcPackage::from_bytes(bytes, cfg)?, None)
    }
    pub fn blank() -> Result<Self> {
        Self::from_bytes(blank_presentation_bytes()?, OpcConfig::default())
    }
    fn load(package: OpcPackage, source: Option<PathBuf>) -> Result<Self> {
        let target = opc::related_part(&package, "", REL_OFFICE_DOCUMENT)?
            .unwrap_or_else(|| "ppt/presentation.xml".into());
        let main_part = package
            .find_part_ci(&target)
            .ok_or(PptxError::NotFound(target))?
            .to_owned();
        let index = inherit::index(&package, &main_part)?;
        Ok(Self {
            package,
            source,
            main_part,
            index,
        })
    }
    pub fn package(&self) -> &OpcPackage {
        &self.package
    }
    pub fn main_part(&self) -> &str {
        &self.main_part
    }
    pub fn is_digitally_signed(&self) -> bool {
        self.summary().digitally_signed
    }
    pub fn has_vba_macros(&self) -> bool {
        self.summary().has_vba_macros
    }
    pub fn core_properties(&self) -> Result<Option<CoreProperties>> {
        Ok(opc::read_core_properties(&self.package)?)
    }
    pub fn summary(&self) -> &PresentationSummary {
        &self.index.summary
    }
    pub fn slides(&self) -> &[SlideInfo] {
        &self.index.slides
    }
    pub fn sections(&self) -> &[SectionInfo] {
        &self.index.sections
    }
    pub fn custom_shows(&self) -> &[CustomShowInfo] {
        &self.index.shows
    }
    pub fn masters(&self) -> &[MasterInfo] {
        &self.index.masters
    }
    pub fn layouts(&self) -> &[LayoutInfo] {
        &self.index.layouts
    }

    pub fn slide_resolved(&self, slide_id: u32) -> Result<SlideInheritance> {
        self.resolve_slide_inheritance(slide_id)
    }
    pub fn notes(&self, _slide_id: u32) -> Result<Option<NotesData>> {
        Err(PptxError::Unsupported("notes".into()))
    }
    pub fn comments(&self, _slide_id: u32) -> Result<Vec<CommentEntry>> {
        Err(PptxError::Unsupported("comments".into()))
    }
    pub fn charts(&self, _slide_id: u32) -> Result<Vec<ChartSummary>> {
        Err(PptxError::Unsupported("charts".into()))
    }
    pub fn tables(&self, _slide_id: u32) -> Result<Vec<(u32, TableData)>> {
        Err(PptxError::Unsupported("tables".into()))
    }

    fn set_core(&self, w: &mut WorkingParts<'_>, props: &CoreProperties) -> Result<()> {
        let related = opc::related_part(&self.package, "", REL_CORE)?;
        let path = related.as_deref().unwrap_or("docProps/core.xml");
        let xml = if w.has_part(path) {
            opc::patch_core_properties_xml(&w.read_utf8(path)?, props)?
        } else {
            opc::create_core_properties_xml(props)?
        };
        w.stage(path, xml);
        if related.is_none() {
            w.ensure_rel("", REL_CORE, path, false)?;
        }
        w.ensure_ct_override(path, blank::CORE_CT)?;
        Ok(())
    }
    pub fn apply_edits(
        &self,
        edits: &[PptxEdit],
        opts: &EditOptions,
    ) -> Result<(PackagePatch, EditReplay)> {
        if self.is_digitally_signed() && !opts.strip_signatures {
            return Err(OpcError::DigitallySigned(
                "save a separate copy with strip_signatures".into(),
            )
            .into());
        }
        let mut w = WorkingParts::new(&self.package);
        if let Some(protection) = &self.summary().protection {
            if opts.force_unprotect {
                let mut xml = w.read_utf8(&self.main_part)?;
                let span = protection.xml_span;
                xml.replace_range(span.start..span.end, "");
                w.stage(&self.main_part, xml);
            } else if !edits.is_empty() || opts.strip_macros {
                return Err(PptxError::Protected);
            }
        }
        for edit in edits {
            match edit {
                PptxEdit::SetCoreProperties(props) => self.set_core(&mut w, props)?,
                _ => {
                    return Err(PptxError::Unsupported(
                        "presentation edit other than SetCoreProperties".into(),
                    ))
                }
            }
        }
        template::instantiate(&mut w, &self.main_part, opts.strip_macros)?;
        w.into_patch_and_replay(opts.strip_signatures)
    }
    pub fn save_patched_to_bytes(&self, patch: &PackagePatch) -> Result<Vec<u8>> {
        Ok(self.package.save_patched_to_bytes(patch)?)
    }
    pub fn save_patched(&self, dst: impl AsRef<Path>, patch: &PackagePatch) -> Result<()> {
        let dst = dst.as_ref();
        if self.is_digitally_signed() && dst.exists() {
            let same = match &self.source {
                Some(path) => dst.canonicalize().map_err(OpcError::from)? == *path,
                None => std::fs::read(dst).map_err(OpcError::from)? == self.package.source_bytes(),
            };
            if same {
                return Err(PptxError::SignedOriginalOverwrite);
            }
        }
        let ext = dst
            .extension()
            .and_then(|s| s.to_str())
            .unwrap_or_default()
            .to_ascii_lowercase();
        if self.has_vba_macros() && matches!(ext.as_str(), "pptx" | "potx" | "ppsx") {
            for r in WorkingParts::new(&self.package).read_rels(&self.main_part)? {
                if !r.is_external() && r.rel_type.ends_with("/vbaProject") {
                    let project = opc::resolve_rel_target(&self.main_part, &r.target)?;
                    if !patch
                        .removed
                        .iter()
                        .any(|p| p.eq_ignore_ascii_case(&project))
                    {
                        return Err(PptxError::MacroLossRequiresConsent);
                    }
                }
            }
        }
        Ok(self.package.save_patched(dst, patch)?)
    }
}
