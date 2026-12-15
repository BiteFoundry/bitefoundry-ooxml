//! Lossless PresentationML editing. Open an immutable deck, prepare a batch with
//! [PptxDeck::apply_edits], then save its patch or keep the replay for undo.
pub mod blank;
pub mod charts;
pub mod diff;
pub mod fill;
pub mod inherit;
pub mod media;
pub mod notes_comments;
pub mod overlay;
pub mod package_transfer;
pub mod sanitize;
pub mod shapes;
pub mod slide_ops;
pub(crate) mod table_styles_catalog;
pub mod tables;
pub mod template;
pub mod text;
pub mod theme;
pub mod types;
pub mod xml_util;

use bitefoundry_opc::{self as opc, OpcError};
pub use bitefoundry_opc::{OpcConfig, OpcPackage, PackagePatch};
pub use blank::{blank_presentation_bytes, builtin_themes};
pub use diff::{
    CommentChange, CommentDiff, DeckChanges, NotesChange, PropertyChange, ShapeChange, ShapeDiff,
    SlideChanges, SlideStatus, ValueChange,
};
pub use inherit::{Background, Inheritance, SlideInheritance, SlideVisibility};
pub use overlay::WorkingParts;
pub use package_transfer::EmbeddedFontData;
pub use shapes::set_slide_background_ref;
use std::path::{Path, PathBuf};
pub use tables::resolve_table_background;
pub use theme::{ColorMap, Theme};
pub use types::*;
use xml_util::{REL_CORE, REL_OFFICE_DOCUMENT, REL_TABLE_STYLES};

#[cfg(feature = "tui")]
pub mod tui;

pub struct PptxDeck {
    package: OpcPackage,
    cfg: OpcConfig,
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
        Self::load(pkg, Some(path.canonicalize().map_err(OpcError::from)?), cfg)
    }
    pub fn from_bytes(bytes: Vec<u8>, cfg: OpcConfig) -> Result<Self> {
        Self::load(OpcPackage::from_bytes(bytes, cfg)?, None, cfg)
    }
    pub fn blank() -> Result<Self> {
        Self::from_bytes(blank_presentation_bytes()?, OpcConfig::default())
    }
    fn load(package: OpcPackage, source: Option<PathBuf>, cfg: OpcConfig) -> Result<Self> {
        let target = opc::related_part(&package, "", REL_OFFICE_DOCUMENT)?
            .unwrap_or_else(|| "ppt/presentation.xml".into());
        let main_part = package
            .find_part_ci(&target)
            .ok_or(PptxError::NotFound(target))?
            .to_owned();
        let index = inherit::index(&package, &main_part)?;
        Ok(Self {
            package,
            cfg,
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
    fn slide_part(&self, slide_id: u32) -> Result<&str> {
        self.slides()
            .iter()
            .find(|s| s.slide_id == slide_id)
            .map(|s| s.part_path.as_str())
            .ok_or_else(|| PptxError::NotFound(format!("slide {slide_id}")))
    }

    fn working_parts(&self) -> WorkingParts<'_> {
        WorkingParts::with_config(&self.package, self.cfg)
    }
    fn slide_ids(&self) -> std::collections::BTreeMap<String, u32> {
        self.slides()
            .iter()
            .map(|s| (s.part_path.clone(), s.slide_id))
            .collect()
    }

    pub fn master_layout_shapes(&self, slide_id: u32) -> Result<Vec<MasterLayoutShape>> {
        let slide = self.slide_resolved(slide_id)?.slide;
        let mut result = Vec::new();
        let visible = slide.visibility;
        let master = slide.master_part.filter(|_| visible.show_master_sp);
        let layout = slide.layout_part.filter(|_| visible.show_layout_sp);
        let w = self.working_parts();
        let ids = self.slide_ids();
        for owner_part in master.into_iter().chain(layout) {
            let inheritance = self.resolve_owner(&owner_part)?;
            for shape in shapes::read_shapes(&w, &owner_part, &inheritance, &ids)? {
                if shape.placeholder.is_none() {
                    result.push(MasterLayoutShape {
                        owner_part: owner_part.clone(),
                        shape,
                    });
                }
            }
        }
        Ok(result)
    }

    pub fn shapes(&self, slide_id: u32) -> Result<Vec<ShapeNode>> {
        let inheritance = self.resolve_slide_inheritance(slide_id)?.slide;
        let ids = self.slide_ids();
        shapes::read_shapes(
            &self.working_parts(),
            &inheritance.part_path,
            &inheritance,
            &ids,
        )
    }
    pub fn notes(&self, slide_id: u32) -> Result<Option<NotesData>> {
        notes_comments::read_notes(&self.working_parts(), self.slide_part(slide_id)?)
    }
    pub fn comments(&self, slide_id: u32) -> Result<Vec<CommentEntry>> {
        notes_comments::read_comments(&self.working_parts(), self.slide_part(slide_id)?)
    }
    pub fn charts(&self, slide_id: u32) -> Result<Vec<ChartSummary>> {
        charts::read_charts(&self.working_parts(), self.slide_part(slide_id)?)
    }
    pub fn tables(&self, slide_id: u32) -> Result<Vec<(u32, TableData)>> {
        tables::read_tables(&self.working_parts(), self.slide_part(slide_id)?)
    }
    pub fn slide_transition(&self, slide_id: u32) -> Result<Option<TransitionSpec>> {
        slide_ops::read_transition(&self.working_parts(), self.slide_part(slide_id)?)
    }
    pub fn slide_animations(&self, slide_id: u32) -> Result<Vec<AnimationNode>> {
        slide_ops::read_animations(&self.working_parts(), self.slide_part(slide_id)?)
    }
    /// The slide's header and footer, or the deck's defaults for None.
    pub fn header_footer(&self, slide_id: Option<u32>) -> Result<HeaderFooterSpec> {
        let slide = slide_id.map(|id| self.slide_part(id)).transpose()?;
        inherit::read_header_footer(&self.working_parts(), &self.main_part, slide)
    }
    /// [PptxDeck::custom_shows] with slide IDs instead of relationship IDs.
    pub fn custom_shows_full(&self) -> Result<Vec<CustomShowSpec>> {
        slide_ops::read_custom_shows(&self.working_parts(), &self.main_part, self.custom_shows())
    }
    /// See [package_transfer::merge_deck].
    pub fn merge_from(
        &self,
        source: &PptxDeck,
        slide_ids: &[u32],
        index: Option<usize>,
        opts: &EditOptions,
    ) -> Result<(PackagePatch, EditReplay)> {
        package_transfer::merge_deck(self, source, slide_ids, index, opts)
    }
    /// See [package_transfer::split_deck].
    pub fn split_slides(&self, groups: &[Vec<u32>]) -> Result<Vec<Vec<u8>>> {
        package_transfer::split_deck(self, groups)
    }
    pub fn diff_against(&self, target: &PptxDeck) -> Result<DeckDiff> {
        diff::diff_decks(self, target)
    }
    /// See [diff::compare_decks].
    pub fn compare_against(&self, target: &PptxDeck) -> Result<DeckChanges> {
        diff::compare_decks(self, target)
    }
    pub fn embedded_fonts(&self) -> Result<Vec<EmbeddedFont>> {
        package_transfer::embedded_fonts(self)
    }
    pub fn embedded_font_data(&self, face: &EmbeddedFontFace) -> Result<EmbeddedFontData> {
        package_transfer::embedded_font_data(self, face)
    }
    pub fn table_styles(&self) -> Result<Option<tables::TableStyleSet>> {
        opc::related_part(&self.package, &self.main_part, REL_TABLE_STYLES)?
            .map(|part| tables::parse_table_styles(&self.package.read_part_xml_utf8(&part)?))
            .transpose()
    }

    fn set_core(w: &mut WorkingParts<'_>, props: &CoreProperties) -> Result<()> {
        let related = slide_ops::related(w, "", REL_CORE)?;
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
        let mut w = self.working_parts();
        if let Some(protection) = &self.summary().protection {
            if opts.force_unprotect {
                let mut xml = w.read_utf8(&self.main_part)?;
                let span = protection.xml_span;
                xml.replace_range(span.start..span.end, "");
                w.stage(&self.main_part, xml);
            } else if !edits.is_empty() || opts.strip_macros {
                return Err(PptxError::Protected);
            } else {
                return w.into_patch_and_replay(opts.strip_signatures);
            }
        }
        for edit in edits {
            self.apply_edit(&mut w, edit)?;
        }
        template::instantiate(&mut w, &self.main_part, opts.strip_macros)?;
        w.into_patch_and_replay(opts.strip_signatures)
    }

    fn apply_edit(&self, w: &mut WorkingParts<'_>, edit: &PptxEdit) -> Result<()> {
        use PptxEdit::*;
        let main = &self.main_part;
        // Earlier edits can add, delete or reuse a slide ID in this batch.
        let resolve = |slides: &[(u32, String, String)], id: u32| {
            slides
                .iter()
                .find(|s| s.0 == id)
                .map(|s| s.2.clone())
                .ok_or_else(|| PptxError::NotFound(format!("slide {id}")))
        };
        let slide = |id: &u32| resolve(&slide_ops::slides(w, main)?, *id);
        match edit {
            SetCoreProperties(props) => Self::set_core(w, props)?,
            AddSlide { index, layout_part } => {
                slide_ops::add_slide(w, main, *index, layout_part)?;
            }
            DuplicateSlide { slide_id, index } => {
                slide_ops::duplicate_slide(w, main, *slide_id, *index)?;
            }
            DeleteSlide { slide_id } => slide_ops::delete_slide(w, main, *slide_id)?,
            ReorderSlide { slide_id, index } => {
                slide_ops::reorder_slide(w, main, *slide_id, *index)?
            }
            SetSlideHidden { slide_id, hidden } => {
                slide_ops::set_slide_hidden(w, &slide(slide_id)?, *hidden)?
            }
            SetSlideBackground { slide_id, fill } => {
                shapes::set_slide_background(w, &slide(slide_id)?, fill)?
            }
            SetSlideBackgroundRef {
                slide_id,
                idx,
                color,
            } => shapes::set_slide_background_ref(w, &slide(slide_id)?, *idx, color)?,
            SetSlideLayout {
                slide_id,
                layout_part,
            } => slide_ops::set_slide_layout(w, &slide(slide_id)?, layout_part)?,
            SetTransition {
                slide_id,
                transition,
            } => slide_ops::set_transition(w, &slide(slide_id)?, transition.as_ref())?,
            AddShape { slide_id, shape } => {
                shapes::add_shape(w, &slide(slide_id)?, shape)?;
            }
            UpdateShape { slide_id, shape } => shapes::update_shape(w, &slide(slide_id)?, shape)?,
            MoveResizeRotateShape {
                slide_id,
                shape_id,
                xfrm,
            } => shapes::move_resize_rotate_shape(w, &slide(slide_id)?, *shape_id, xfrm)?,
            ReorderShapeZ {
                slide_id,
                shape_id,
                index,
            } => shapes::reorder_shape_z(w, &slide(slide_id)?, *shape_id, *index)?,
            DeleteShape { slide_id, shape_id } => {
                let part = slide(slide_id)?;
                let ids = shapes::delete_shape(w, &part, *shape_id)?;
                slide_ops::prune_timing_for_shapes(w, &part, &ids)?;
            }
            GroupShapes {
                slide_id,
                shape_ids,
            } => {
                shapes::group_shapes(w, &slide(slide_id)?, shape_ids)?;
            }
            UngroupShapes { slide_id, shape_id } => {
                shapes::ungroup_shapes(w, &slide(slide_id)?, *shape_id)?;
            }
            SetText {
                slide_id,
                shape_id,
                text,
            } => text::set_shape_text(w, &slide(slide_id)?, *shape_id, text)?,
            SetTable {
                slide_id,
                shape_id,
                xfrm,
                table,
            } => {
                tables::set_table(w, &slide(slide_id)?, *shape_id, *xfrm, table)?;
            }
            UpsertChart {
                slide_id,
                shape_id,
                xfrm,
                payload,
            } => {
                if payload.kind == Some(ChartKind::Unsupported) {
                    return Err(PptxError::Unsupported("chart family".into()));
                }
                charts::upsert_chart(w, &slide(slide_id)?, *shape_id, *xfrm, payload)?;
            }
            DeleteChart { slide_id, shape_id } => {
                let part = slide(slide_id)?;
                charts::delete_chart(w, &part, *shape_id)?;
                slide_ops::prune_timing_for_shapes(w, &part, &[*shape_id])?;
            }
            AddPicture {
                slide_id,
                bytes,
                svg_bytes,
                xfrm,
                alt_title,
                alt_desc,
                crop,
                effects,
            } => {
                shapes::add_picture_with(
                    w,
                    &slide(slide_id)?,
                    bytes,
                    svg_bytes.as_deref(),
                    xfrm,
                    alt_title.as_deref(),
                    alt_desc.as_deref(),
                    crop.as_ref(),
                    effects,
                )?;
            }
            UpdatePicture {
                slide_id,
                shape_id,
                bytes,
                svg_bytes,
                crop,
                alt_title,
                alt_desc,
                effects,
            } => shapes::update_picture_with(
                w,
                &slide(slide_id)?,
                *shape_id,
                bytes.as_deref(),
                svg_bytes.as_deref(),
                crop.as_ref(),
                alt_title.as_deref(),
                alt_desc.as_deref(),
                effects.as_ref(),
            )?,
            AddConnector { slide_id, shape } => {
                shapes::add_connector(w, &slide(slide_id)?, shape)?;
            }
            UpdateConnector { slide_id, shape } => {
                shapes::update_connector(w, &slide(slide_id)?, shape)?
            }
            SetNotes { slide_id, body } => notes_comments::set_notes(w, &slide(slide_id)?, body)?,
            ClearNotes { slide_id } => notes_comments::clear_notes(w, &slide(slide_id)?)?,
            AddComment {
                slide_id,
                author,
                text,
                anchor,
            } => {
                notes_comments::add_comment(w, &slide(slide_id)?, author, text, anchor)?;
            }
            ReplyComment {
                slide_id,
                id,
                author,
                text,
            } => {
                notes_comments::reply_comment(w, &slide(slide_id)?, id, author, text)?;
            }
            ResolveComment {
                slide_id,
                id,
                resolved,
            } => notes_comments::resolve_comment(w, &slide(slide_id)?, id, *resolved)?,
            DeleteComment { slide_id, id } => {
                notes_comments::delete_comment(w, &slide(slide_id)?, id)?
            }
            SetHyperlink {
                slide_id,
                shape_id,
                paragraph,
                run,
                action,
            } => {
                let slides = slide_ops::slides(w, main)?;
                text::set_run_hyperlink(
                    w,
                    &resolve(&slides, *slide_id)?,
                    *shape_id,
                    *paragraph,
                    *run,
                    action.as_ref(),
                    |id| resolve(&slides, id),
                )?;
            }
            UpsertSection(section) => slide_ops::upsert_section(w, main, section)?,
            DeleteSection { id } => slide_ops::delete_section(w, main, id)?,
            ApplyTheme {
                master_part,
                theme_xml,
            } => slide_ops::apply_theme(w, master_part, theme_xml)?,
            ReplaceText { find, replace } => {
                fill::replace_text(w, main, find, replace)?;
            }
            FillTemplate { values } => {
                fill::fill_template(w, main, values)?;
            }
            Sanitize {
                doc_props,
                thumbnail,
                comments,
                notes,
                hidden_slides,
            } => sanitize::sanitize(
                w,
                main,
                *doc_props,
                *thumbnail,
                *comments,
                *notes,
                *hidden_slides,
            )?,
            SetSlideSize(size) => inherit::set_slide_size(w, main, size)?,
            SetHeaderFooter { slide_id, spec } => {
                let part = slide_id.as_ref().map(slide).transpose()?;
                inherit::set_header_footer(w, main, part.as_deref(), spec)?
            }
            UpsertAnimation {
                slide_id,
                animation,
            } => slide_ops::upsert_animation(w, &slide(slide_id)?, animation)?,
            DeleteAnimation { slide_id, ctn_id } => {
                slide_ops::delete_animation(w, &slide(slide_id)?, *ctn_id)?
            }
            ReorderAnimation {
                slide_id,
                ctn_id,
                order,
            } => slide_ops::reorder_animation(w, &slide(slide_id)?, *ctn_id, *order)?,
            AddMedia {
                slide_id,
                xfrm,
                media,
            } => {
                shapes::add_media_shape(w, &slide(slide_id)?, xfrm, media)?;
            }
            UpdateMasterLayout {
                part,
                name,
                background,
                shapes: layout_shapes,
            } => inherit::update_master_layout(
                w,
                part,
                name.as_deref(),
                background.as_ref(),
                layout_shapes,
            )?,
            EditComment { slide_id, id, text } => {
                notes_comments::edit_comment_text(w, &slide(slide_id)?, id, text)?
            }
            UpsertCustomShow(show) => slide_ops::upsert_custom_show(w, main, show)?,
            DeleteCustomShow { id } => slide_ops::delete_custom_show(w, main, *id)?,
            UpdateSmartArtText {
                slide_id,
                shape_id,
                model_id,
                text,
            } => shapes::update_smart_art_text(w, &slide(slide_id)?, *shape_id, model_id, text)?,
            SetShapeLock {
                slide_id,
                shape_id,
                lock,
            } => shapes::set_shape_lock(w, &slide(slide_id)?, *shape_id, lock)?,
            SetThemeVariant {
                master_part,
                colors,
                fonts,
            } => theme::set_theme_variant(w, master_part, colors, fonts)?,
        }
        Ok(())
    }
    pub fn save_patched_to_bytes(&self, patch: &PackagePatch) -> Result<Vec<u8>> {
        Ok(self.package.save_patched_to_bytes(patch)?)
    }
    pub fn save_patched(&self, dst: impl AsRef<Path>, patch: &PackagePatch) -> Result<()> {
        let dst = dst.as_ref();
        if self.is_digitally_signed() && dst.exists() {
            let same = match &self.source {
                Some(path) => dst.canonicalize().map_err(OpcError::from)? == *path,
                None => {
                    std::fs::metadata(dst).map_err(OpcError::from)?.len()
                        == self.package.source_bytes().len() as u64
                        && std::fs::read(dst).map_err(OpcError::from)?
                            == self.package.source_bytes()
                }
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
        if matches!(ext.as_str(), "pptx" | "potx" | "ppsx") {
            let mut w = self.working_parts();
            for (path, data) in &patch.modified {
                if path.eq_ignore_ascii_case(overlay::CONTENT_TYPES) {
                    w.stage(path, data.as_slice());
                }
            }
            if template::presentation_content_type(&w, &self.main_part)?.as_deref()
                == Some(blank::PPTM_CT)
            {
                return Err(PptxError::MacroLossRequiresConsent);
            }
            for r in w.read_rels(&self.main_part)? {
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
