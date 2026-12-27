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
mod raw;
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

use bitefoundry_opc::{self as opc, rels_path_for, OpcError};
pub use bitefoundry_opc::{
    AddPart, AddedPart, OpcConfig, OpcPackage, PackagePatch, RawAction, RawSet, RawXml,
    ValidationIssue, ValidationReport,
};
pub use blank::{blank_presentation_bytes, builtin_themes};
pub use diff::{
    CommentChange, CommentDiff, DeckChanges, NotesChange, PropertyChange, ShapeChange, ShapeDiff,
    SlideChanges, SlideStatus, ValueChange,
};
pub use inherit::{Background, Inheritance, SlideInheritance, SlideVisibility};
pub use overlay::WorkingParts;
pub use package_transfer::EmbeddedFontData;
pub use raw::validate;
pub use shapes::set_slide_background_ref;
use std::cell::OnceCell;
use std::collections::BTreeSet;
use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex};
pub use tables::resolve_table_background;
pub use theme::{ColorMap, Theme};
pub use types::*;
use xml_util::{REL_CORE, REL_OFFICE_DOCUMENT, REL_TABLE_STYLES};

#[cfg(feature = "tui")]
pub mod tui;

#[derive(Clone)]
pub struct PptxDeck {
    package: OpcPackage,
    cfg: OpcConfig,
    source: Option<PathBuf>,
    main_part: String,
    index: inherit::Index,
    /// Untouched base parts, shared with every clone and in-memory edit of this deck.
    base_cache: Arc<Mutex<overlay::PartCache>>,
    /// Lowercase parts edited in memory since loading; the cache never serves them.
    overlay_parts: Arc<BTreeSet<String>>,
    /// Signed when loaded, so its source file stays protected after stripping in memory.
    originally_signed: bool,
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
        let base_cache = Arc::default();
        let overlay_parts = Arc::default();
        let w = WorkingParts::with_cache(&package, &base_cache, &overlay_parts);
        let (main_part, index) = Self::build_index(&w)?;
        Ok(Self {
            originally_signed: index.summary.digitally_signed,
            package,
            cfg,
            source,
            main_part,
            index,
            base_cache,
            overlay_parts,
        })
    }
    fn build_index(w: &WorkingParts<'_>) -> Result<(String, inherit::Index)> {
        let target = slide_ops::related(w, "", REL_OFFICE_DOCUMENT)?
            .unwrap_or_else(|| "ppt/presentation.xml".into());
        let main_part = w
            .pkg()
            .find_part_ci(&target)
            .ok_or(PptxError::NotFound(target))?
            .to_owned();
        let index = inherit::index(w, &main_part)?;
        Ok((main_part, index))
    }
    /// This deck with `patch` applied in memory. Its untouched parts stay shared with this
    /// deck, and an edit of one slide's XML refreshes only that slide's title and visibility.
    pub fn apply_patch_in_memory(&self, patch: &PackagePatch) -> Result<Self> {
        let effective = self.package.resolve_effective_patch(patch)?;
        let effective = effective.as_ref();
        let package = self.package.apply_patch_in_memory(effective)?;
        if package.revision() == self.package.revision() {
            return Ok(self.clone());
        }
        let mut overlay = (*self.overlay_parts).clone();
        let touched = effective.modified.keys().chain(&effective.removed);
        overlay.extend(
            touched
                .chain(effective.added.keys())
                .map(|p| p.to_ascii_lowercase()),
        );
        let overlay_parts = Arc::new(overlay);
        let (main_part, index) = match self.single_slide_edit(effective)? {
            Some(part) => {
                let slide = xml_util::parse(&package.read_part_xml_utf8(part)?)?;
                let mut index = self.index.clone();
                for s in index.slides.iter_mut().filter(|s| s.part_path == *part) {
                    s.hidden = !slide.flag("show").unwrap_or(true);
                    s.title = inherit::title(&slide);
                }
                (self.main_part.clone(), index)
            }
            None => Self::build_index(&WorkingParts::with_cache(
                &package,
                &self.base_cache,
                &overlay_parts,
            ))?,
        };
        Ok(Self {
            package,
            cfg: self.cfg,
            source: self.source.clone(),
            main_part,
            index,
            base_cache: Arc::clone(&self.base_cache),
            overlay_parts,
            originally_signed: self.originally_signed,
        })
    }
    /// The slide part when `patch` only rewrites the XML of slides, which changes only their
    /// titles and visibility in the index.
    fn single_slide_edit<'p>(&self, patch: &'p PackagePatch) -> Result<Option<&'p str>> {
        let mut parts = patch.modified.keys();
        let (Some(part), None) = (parts.next(), parts.next()) else {
            return Ok(None);
        };
        let same = |p: &str| part.eq_ignore_ascii_case(p);
        let lower = part.to_ascii_lowercase();
        if !patch.removed.is_empty()
            || !patch.added.is_empty()
            || !self.slides().iter().any(|s| s.part_path == *part)
            || same("_rels/.rels")
            || same(&self.main_part)
            || lower.starts_with("_xmlsignatures/")
            || lower.ends_with(".rels")
            || self.masters().iter().any(|m| same(&m.part_path))
            || self.layouts().iter().any(|l| same(&l.part_path))
        {
            return Ok(None);
        }
        for r in self.working_parts().read_rels(&self.main_part)? {
            if !r.is_external()
                && r.rel_type.ends_with("/vbaProject")
                && same(&opc::resolve_rel_target(&self.main_part, &r.target)?)
            {
                return Ok(None);
            }
        }
        Ok(Some(part))
    }
    /// A part as this deck reads it; untouched base parts come from the shared cache.
    pub fn read_part_cached(&self, name: &str) -> Result<Arc<[u8]>> {
        let w = self.working_parts();
        let key = w.pkg().find_part_ci(name).unwrap_or(name);
        w.read_base(key, false)
    }
    /// Shared base-part cache hits and inflations, for benchmarks.
    #[doc(hidden)]
    pub fn base_read_counts(&self) -> (u64, u64) {
        let cache = self.base_cache.lock().unwrap_or_else(|e| e.into_inner());
        (cache.hits, cache.inflates)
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
        WorkingParts::with_cache(&self.package, &self.base_cache, &self.overlay_parts)
    }
    fn slide_ids(&self) -> std::collections::BTreeMap<String, u32> {
        self.slides()
            .iter()
            .map(|s| (s.part_path.clone(), s.slide_id))
            .collect()
    }

    pub fn master_layout_shapes(&self, slide_id: u32) -> Result<Vec<MasterLayoutShape>> {
        let slide = self.resolve_slide_only_inheritance(slide_id)?;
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
        Ok(self.shapes_with_inheritance(slide_id)?.0)
    }
    /// [PptxDeck::shapes] with the slide's inheritance, without resolving its notes page.
    pub fn shapes_with_inheritance(&self, slide_id: u32) -> Result<(Vec<ShapeNode>, Inheritance)> {
        let inheritance = self.resolve_slide_only_inheritance(slide_id)?;
        let shapes = shapes::read_shapes(
            &self.working_parts(),
            &inheritance.part_path,
            &inheritance,
            &self.slide_ids(),
        )?;
        Ok((shapes, inheritance))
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
    /// The XML of any part, or the elements an XPath selects in it; see [opc::raw_xml].
    pub fn raw_xml(
        &self,
        part_path: &str,
        xpath: Option<&str>,
        offset: Option<usize>,
        limit: Option<usize>,
    ) -> Result<RawXml> {
        let package = &self.package;
        Ok(opc::raw_xml(package, part_path, xpath, offset, limit)?)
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
    /// See [package_transfer::duplicate_shapes].
    pub fn duplicate_shapes(
        &self,
        slide_id: u32,
        shape_ids: &[u32],
        opts: &EditOptions,
    ) -> Result<(PackagePatch, EditReplay)> {
        package_transfer::duplicate_shapes(self, slide_id, shape_ids, opts)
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
        // Earlier edits can add, delete or reuse a slide ID in this batch: the list holds
        // until the main part, its relationships or the package relationships change.
        let mut slides = (None, OnceCell::new());
        for (index, edit) in edits.iter().enumerate() {
            let stamps = Some(self.slide_stamps(&w));
            if stamps != slides.0 {
                slides = (stamps, OnceCell::new());
            }
            match edit {
                PptxEdit::RawSet(op) => {
                    raw::raw_set(&mut w, &self.main_part, index, op, opts.strip_macros)?
                }
                PptxEdit::AddPart(op) => raw::add_part(&mut w, index, op)?,
                _ => self.apply_edit(&mut w, edit, &slides.1)?,
            }
        }
        if edits.iter().any(|e| matches!(e, PptxEdit::RawSet(_))) {
            // every slide the raw edits list has to be there in the end
            slide_ops::slides(&w, &self.main_part)?;
        }
        template::instantiate_fast(
            &mut w,
            &self.main_part,
            opts.strip_macros,
            self.index.presentation_ct.as_deref(),
            self.has_vba_macros(),
        )?;
        let added_parts = w.added.live(&w)?;
        let (patch, replay) = w.into_patch_and_replay(opts.strip_signatures)?;
        Ok((
            patch,
            EditReplay {
                added_parts,
                ..replay
            },
        ))
    }
    fn slide_stamps(&self, w: &WorkingParts<'_>) -> [u64; 3] {
        let main = &self.main_part;
        [main.clone(), rels_path_for(main), "_rels/.rels".into()].map(|p| w.stamp(&p))
    }
    /// Slide ID, relationship ID and part of each slide in `w`, kept in `cache`.
    fn batch_slides<'c>(
        &self,
        w: &WorkingParts<'_>,
        cache: &'c OnceCell<Vec<(u32, String, String)>>,
    ) -> Result<&'c [(u32, String, String)]> {
        if let Some(slides) = cache.get() {
            return Ok(slides);
        }
        let slides = if self.slide_stamps(w) == [0; 3] {
            let info = self.slides().iter();
            info.map(|s| (s.slide_id, s.rel_id.clone(), s.part_path.clone()))
                .collect()
        } else {
            slide_ops::slides(w, &self.main_part)?
        };
        Ok(cache.get_or_init(|| slides))
    }

    fn apply_edit(
        &self,
        w: &mut WorkingParts<'_>,
        edit: &PptxEdit,
        slides: &OnceCell<Vec<(u32, String, String)>>,
    ) -> Result<()> {
        use PptxEdit::*;
        let main = &self.main_part;
        let resolve = |slides: &[(u32, String, String)], id: u32| {
            slides
                .iter()
                .find(|s| s.0 == id)
                .map(|s| s.2.clone())
                .ok_or_else(|| PptxError::NotFound(format!("slide {id}")))
        };
        let slide = |id: &u32| resolve(self.batch_slides(w, slides)?, *id);
        match edit {
            // they need the batch around them: see [PptxDeck::apply_edits]
            RawSet(_) | AddPart(_) => {}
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
                let slides = self.batch_slides(w, slides)?;
                text::set_run_hyperlink(
                    w,
                    &resolve(slides, *slide_id)?,
                    *shape_id,
                    *paragraph,
                    *run,
                    action.as_ref(),
                    |id| resolve(slides, id),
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
        if (self.originally_signed || self.is_digitally_signed()) && dst.exists() {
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

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{charts::upsert_chart, notes_comments::add_comment, shapes::add_picture};
    use xml_util::*;

    const SLIDE: &str = "ppt/slides/slide1.xml";
    const MAIN: &str = "ppt/presentation.xml";
    const SIG: &str =
        "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature";

    fn saved(d: &PptxDeck, patch: &PackagePatch) -> PptxDeck {
        PptxDeck::from_bytes(
            d.save_patched_to_bytes(patch).unwrap(),
            OpcConfig::default(),
        )
        .unwrap()
    }
    fn build(d: &PptxDeck, f: impl FnOnce(&mut WorkingParts<'_>) -> Result<()>) -> PptxDeck {
        let mut w = d.working_parts();
        f(&mut w).unwrap();
        saved(d, &w.into_patch_and_replay(false).unwrap().0)
    }
    fn patch_of(d: &PptxDeck, f: impl FnOnce(&mut WorkingParts<'_>) -> Result<()>) -> PackagePatch {
        let mut w = d.working_parts();
        f(&mut w).unwrap();
        w.into_patch_and_replay(false).unwrap().0
    }
    fn rewrite(w: &mut WorkingParts<'_>, part: &str, from: &str, to: &str) -> Result<()> {
        let xml = w.read_utf8(part)?;
        assert!(xml.contains(from), "{part} lacks {from}");
        w.stage(part, xml.replacen(from, to, 1));
        Ok(())
    }
    fn add_xml(w: &mut WorkingParts<'_>, part: &str, xml: &str) -> Result<()> {
        rewrite(w, part, "</p:spTree>", &format!("{xml}</p:spTree>"))
    }
    fn sp(id: u32, inner: &str) -> String {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Shape {id}">{inner}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{id}0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Shape {id}</a:t></a:r></a:p></p:txBody></p:sp>"#
        )
    }
    fn cxn(id: u32, from: u32, to: u32) -> String {
        format!(
            r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{id}" name="Connector {id}"/><p:cNvCxnSpPr><a:stCxn id="{from}" idx="3"/><a:endCxn id="{to}" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#
        )
    }
    /// The patch that takes a package across \`replay\`, backwards for undo.
    fn replay_patch(replay: &EditReplay, undo: bool) -> PackagePatch {
        let mut p = PackagePatch::default();
        for d in &replay.deltas {
            let (from, to) = if undo {
                (&d.after, &d.before)
            } else {
                (&d.before, &d.after)
            };
            match (from, to) {
                (Some(_), Some(to)) => p.replace(&d.part, to.clone()),
                (None, Some(to)) => p.add(&d.part, to.clone()),
                (Some(_), None) => p.remove(&d.part),
                (None, None) => &mut p,
            };
        }
        p
    }
    fn same_index(a: &PptxDeck, b: &PptxDeck) {
        assert_eq!(a.slides(), b.slides());
        assert_eq!(a.summary(), b.summary());
        assert_eq!(a.sections(), b.sections());
        assert_eq!(a.custom_shows(), b.custom_shows());
        assert_eq!(a.masters(), b.masters());
        assert_eq!(a.layouts(), b.layouts());
        assert_eq!(a.index.presentation_ct, b.index.presentation_ct);
    }
    fn hits(d: &PptxDeck) -> u64 {
        d.base_read_counts().0
    }
    fn is_signed_error<T>(r: Result<T>) -> bool {
        matches!(r, Err(PptxError::Opc(m)) if m.starts_with("package is digitally signed"))
    }
    fn signed_bytes() -> Vec<u8> {
        let d = PptxDeck::blank().unwrap();
        let mut w = d.working_parts();
        // A signature origin outside _xmlsignatures/, found only through its relationship.
        let origin = "sig/origin.sigs";
        w.ensure_rel("", &format!("{SIG}/origin"), origin, false)
            .unwrap();
        w.stage(origin, Vec::new());
        w.ensure_ct_override(
            origin,
            "application/vnd.openxmlformats-package.digital-signature-origin",
        )
        .unwrap();
        w.ensure_rel(origin, &format!("{SIG}/signature"), "sig1.xml", false)
            .unwrap();
        w.stage("sig/sig1.xml", "<Signature/>");
        w.ensure_ct_override(
            "sig/sig1.xml",
            "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml",
        )
        .unwrap();
        d.save_patched_to_bytes(&w.into_patch_and_replay(false).unwrap().0)
            .unwrap()
    }
    fn temp_dir(name: &str) -> PathBuf {
        let nanos = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .unwrap()
            .as_nanos();
        let dir = std::env::temp_dir().join(format!("pptx-{name}-{}-{nanos}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        dir
    }

    #[test]
    fn deck_is_clone_send_sync() {
        fn shared<T: Clone + Send + Sync>() {}
        shared::<PptxDeck>();
    }

    #[test]
    fn base_parts_inflate_once_across_clones_and_in_memory_edits() -> Result<()> {
        let d = build(&PptxDeck::blank()?, |w| add_xml(w, SLIDE, &sp(2, "")));
        let first = d.shapes(256)?;
        let inflates = d.base_read_counts().1;
        assert_eq!(d.shapes(256)?, first);
        assert_eq!(d.clone().shapes(256)?, first);
        let old = d.read_part_cached(SLIDE)?;
        let next = d.apply_patch_in_memory(&patch_of(&d, |w| add_xml(w, SLIDE, &sp(3, ""))))?;
        assert_eq!(next.shapes(256)?.len(), 2);
        assert_eq!(next.shapes(256)?.len(), 2);
        assert_ne!(next.read_part_cached(SLIDE)?, old);
        // The older deck still reads its own slide.
        assert_eq!(d.read_part_cached(SLIDE)?, old);
        assert_eq!(d.shapes(256)?, first);
        assert_eq!(d.base_read_counts().1, inflates);
        assert_eq!(next.base_read_counts(), d.base_read_counts());
        Ok(())
    }

    #[test]
    fn raw_cached_reads_are_not_marked_as_checked_xml() -> Result<()> {
        let mut patch = PackagePatch::default();
        let bad = [0xff, b'<', b'a', b'/', b'>'];
        patch.add("ppt/bad.dat", bad.to_vec());
        patch.add("ppt/dtd.dat", b"<!DOCTYPE a><a/>".to_vec());
        let d = saved(&PptxDeck::blank()?, &patch);
        for (part, bytes) in [
            ("ppt/bad.dat", &bad[..]),
            ("ppt/dtd.dat", b"<!DOCTYPE a><a/>"),
        ] {
            assert_eq!(&*d.read_part_cached(part)?, bytes);
            let w = d.working_parts();
            assert!(w.read_utf8(part).is_err());
            assert!(w.read_utf8(part).is_err(), "{part} passed on a cache hit");
            assert_eq!(w.read(part)?, bytes);
        }
        Ok(())
    }

    #[test]
    fn in_memory_edits_index_like_a_reload() -> Result<()> {
        use PptxEdit::*;
        let blank = PptxDeck::blank()?;
        let layout = blank.slides()[0].layout_part.clone().unwrap();
        let section = SectionInfo {
            id: "{11111111-2222-3333-4444-555555555555}".into(),
            name: "Intro".into(),
            slide_ids: vec![256, 257],
        };
        let edits = [
            AddSlide {
                index: 1,
                layout_part: layout.clone(),
            },
            UpsertSection(section),
        ];
        let d = saved(
            &blank,
            &blank.apply_edits(&edits, &EditOptions::default())?.0,
        );
        let title = r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>Old</a:t></a:r></a:p></p:txBody></p:sp>"#;
        let d = build(&d, |w| add_xml(w, SLIDE, title));
        assert_eq!(d.slides()[0].title.as_deref(), Some("Old"));

        // One slide's XML: only its title and visibility change, from that part alone.
        let patch = patch_of(&d, |w| {
            rewrite(w, SLIDE, "Old", "New")?;
            rewrite(w, SLIDE, "<p:sld ", r#"<p:sld show="0" "#)
        });
        let before = hits(&d);
        let fast = d.apply_patch_in_memory(&patch)?;
        assert!(hits(&d) - before <= 1, "rebuilt the index");
        assert_eq!(fast.slides()[0].title.as_deref(), Some("New"));
        assert!(fast.slides()[0].hidden);
        same_index(&fast, &saved(&d, &patch));
        // The fast index chains with a full one.
        let more = fast.apply_edits(&[DeleteSlide { slide_id: 257 }], &Default::default())?;
        same_index(
            &fast.apply_patch_in_memory(&more.0)?,
            &saved(&saved(&d, &patch), &more.0),
        );

        let full = [
            patch_of(&d, |w| {
                rewrite(w, MAIN, r#"cx="12192000""#, r#"cx="9144000""#)
            }),
            patch_of(&d, |w| {
                rewrite(
                    w,
                    "ppt/slides/_rels/slide1.xml.rels",
                    "slideLayout1",
                    "slideLayout2",
                )
            }),
            patch_of(&d, |w| {
                rewrite(
                    w,
                    "_rels/.rels",
                    "</Relationships>",
                    r#"<Relationship Id="rId99" Type="http://example.com/x" Target="docProps/core.xml"/></Relationships>"#,
                )
            }),
            d.apply_edits(
                &[AddSlide {
                    index: 0,
                    layout_part: layout,
                }],
                &Default::default(),
            )?
            .0,
            d.apply_edits(&[DeleteSlide { slide_id: 256 }], &Default::default())?
                .0,
        ];
        for patch in full {
            let before = hits(&d);
            let next = d.apply_patch_in_memory(&patch)?;
            assert!(hits(&d) - before > 1, "kept the old index");
            same_index(&next, &saved(&d, &patch));
        }
        Ok(())
    }

    #[test]
    fn stripping_signatures_in_memory_keeps_undo_and_the_original_file() -> Result<()> {
        let dir = temp_dir("signed");
        let (path, copy) = (dir.join("signed.pptx"), dir.join("copy.pptx"));
        let bytes = signed_bytes();
        std::fs::write(&path, &bytes).unwrap();
        let d = PptxDeck::open(&path)?;
        assert!(d.is_digitally_signed());
        let hide = [PptxEdit::SetSlideHidden {
            slide_id: 256,
            hidden: true,
        }];
        assert!(is_signed_error(d.apply_edits(&hide, &Default::default())));
        let strip = EditOptions {
            strip_signatures: true,
            ..Default::default()
        };
        let (patch, replay) = d.apply_edits(&hide, &strip)?;
        for part in [
            "sig/origin.sigs",
            "sig/sig1.xml",
            "sig/_rels/origin.sigs.rels",
        ] {
            assert!(
                replay
                    .deltas
                    .iter()
                    .any(|x| x.part == part && x.after.is_none()),
                "{part} kept"
            );
        }
        for part in ["_rels/.rels", overlay::CONTENT_TYPES, SLIDE] {
            assert!(
                replay
                    .deltas
                    .iter()
                    .any(|x| x.part == part && x.after.is_some()),
                "{part} unchanged"
            );
        }
        let stripped = d.apply_patch_in_memory(&patch)?;
        assert!(!stripped.is_digitally_signed() && stripped.slides()[0].hidden);
        assert_eq!(
            stripped.save_patched(&path, &PackagePatch::default()),
            Err(PptxError::SignedOriginalOverwrite)
        );
        // Undo brings the signature back, so redo needs consent again.
        let undone = stripped.apply_patch_in_memory(&replay_patch(&replay, true))?;
        assert!(undone.is_digitally_signed() && !undone.slides()[0].hidden);
        let redo = replay_patch(&replay, false);
        assert!(is_signed_error(undone.apply_patch_in_memory(&redo)));
        let redone = undone.apply_patch_in_memory(&PackagePatch {
            strip_signatures: true,
            ..redo
        })?;
        assert!(!redone.is_digitally_signed());
        redone.save_patched(&copy, &PackagePatch::default())?;
        assert_eq!(std::fs::read(&path).unwrap(), bytes);
        let reopened = PptxDeck::open(&copy)?;
        assert!(!reopened.is_digitally_signed() && reopened.slides()[0].hidden);
        for f in [path, copy] {
            std::fs::remove_file(f).unwrap();
        }
        std::fs::remove_dir(dir).unwrap();
        Ok(())
    }

    #[test]
    fn batch_edits_see_slides_added_and_removed_earlier_in_the_batch() -> Result<()> {
        use PptxEdit::*;
        let d = PptxDeck::blank()?;
        let layout_part = d.slides()[0].layout_part.clone().unwrap();
        let add = AddSlide {
            index: 1,
            layout_part,
        };
        let hide = |slide_id, hidden| SetSlideHidden { slide_id, hidden };
        let sanitize = Sanitize {
            doc_props: false,
            thumbnail: false,
            comments: false,
            notes: false,
            hidden_slides: true,
        };
        let run = |edits: &[PptxEdit]| -> Result<Vec<(u32, bool)>> {
            let (patch, _) = d.apply_edits(edits, &Default::default())?;
            let out = d.apply_patch_in_memory(&patch)?;
            Ok(out
                .slides()
                .iter()
                .map(|s| (s.slide_id, s.hidden))
                .collect())
        };
        assert_eq!(
            run(&[add.clone(), hide(257, true)])?,
            [(256, false), (257, true)]
        );
        let duplicate = DuplicateSlide {
            slide_id: 256,
            index: 1,
        };
        assert_eq!(
            run(&[duplicate, hide(257, true)])?,
            [(256, false), (257, true)]
        );
        let cleaned = [add.clone(), hide(257, true), sanitize.clone()];
        assert_eq!(run(&cleaned)?, [(256, false)]);
        let late = run(&[add, hide(257, true), sanitize, hide(257, false)]);
        assert!(matches!(late, Err(PptxError::NotFound(_))), "{late:?}");
        Ok(())
    }

    #[test]
    fn shapes_with_inheritance_matches_shapes_and_slide_resolution() -> Result<()> {
        let d = build(&PptxDeck::blank()?, |w| add_xml(w, SLIDE, &sp(2, "")));
        let (shapes, inheritance) = d.shapes_with_inheritance(256)?;
        assert_eq!(shapes, d.shapes(256)?);
        assert_eq!(inheritance, d.slide_resolved(256)?.slide);
        Ok(())
    }

    #[test]
    fn connector_sync_skips_slides_without_connectors() -> Result<()> {
        let x = Transform2D::default();
        assert_eq!(
            shapes::sync_attached_connectors("<p:sld/>", 2, &x)?,
            "<p:sld/>"
        );
        Ok(())
    }

    fn workbook(tag: &str) -> Vec<u8> {
        let pkg = OpcPackage::create(&[
            (overlay::CONTENT_TYPES, br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#),
            ("xl/workbook.xml", format!("<workbook>{tag}</workbook>").as_bytes()),
        ])
        .unwrap();
        let mut w = WorkingParts::new(&pkg);
        w.ensure_rel("", REL_OFFICE_DOCUMENT, "xl/workbook.xml", false)
            .unwrap();
        pkg.save_patched_to_bytes(&w.into_patch_and_replay(false).unwrap().0)
            .unwrap()
    }
    fn chart_payload(tag: &str) -> ChartEditPayload {
        ChartEditPayload {
            series: Some(vec![ChartSeriesData {
                name: tag.into(),
                categories: vec!["Jan".into()],
                values: vec![Some(1.)],
                ..Default::default()
            }]),
            workbook_bytes: Some(workbook(tag)),
            ..Default::default()
        }
    }
    /// Slide 256: a linked text box (2), a picture, a group (22 holding 20 and 21), shapes 30
    /// and 31 joined by connector 32, connector 33 from 30 to 40, and a chart; a comment on 2
    /// and an animation of 2.
    fn shapes_deck() -> (PptxDeck, u32, u32) {
        let mut ids = (0, 0);
        let d = build(&PptxDeck::blank().unwrap(), |w| {
            let link = w.ensure_rel(SLIDE, REL_HYPERLINK, "https://example.com/", true)?;
            add_xml(
                w,
                SLIDE,
                &sp(2, &format!(r#"<a:hlinkClick r:id="{link}"/>"#)),
            )?;
            let x = Transform2D {
                ext_cx: 100,
                ext_cy: 100,
                ..Default::default()
            };
            ids.0 = add_picture(
                w,
                SLIDE,
                b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\0\x02\0\0\0\x03a",
                &x,
                None,
            )?;
            let group = format!(
                r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="22" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{}{}</p:grpSp>"#,
                sp(20, ""),
                sp(21, "")
            );
            let links = [
                sp(30, ""),
                sp(31, ""),
                sp(40, ""),
                cxn(32, 30, 31),
                cxn(33, 30, 40),
            ]
            .concat();
            add_xml(w, SLIDE, &(group + &links))?;
            ids.1 = upsert_chart(w, SLIDE, None, None, &chart_payload("A"))?;
            add_comment(w, SLIDE, "Ann", "Look", &CommentAnchor::Shape(2))?;
            rewrite(
                w,
                SLIDE,
                "</p:sld>",
                r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot"><p:childTnLst><p:set><p:cBhvr><p:cTn id="2" dur="1"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing></p:sld>"#,
            )
        });
        (d, ids.0, ids.1)
    }
    fn element(root: &Element, id: u32) -> &Element {
        slide_ops::nodes(root)
            .find(|n| {
                n.children
                    .iter()
                    .find_map(|nv| nv.p("cNvPr"))
                    .and_then(|c| c.num::<u32>("id"))
                    == Some(id)
            })
            .unwrap()
    }
    fn attr_of(root: &Element, id: u32, name: &str, key: &str) -> Option<String> {
        slide_ops::nodes(element(root, id))
            .find(|n| n.name == name)
            .and_then(|n| n.attr(key).map(Into::into))
    }

    #[test]
    fn duplicate_shapes_shares_media_and_copies_what_the_copy_can_edit() -> Result<()> {
        let (d, pic, chart) = shapes_deck();
        let old = |d: &PptxDeck| d.working_parts().part_names();
        let picked = [2, pic, 22, 30, 31, 32, 33, chart];
        let (patch, replay) = d.duplicate_shapes(256, &picked, &EditOptions::default())?;
        let new: Vec<u32> = replay
            .notes
            .iter()
            .map(|n| n.strip_prefix("shape ").unwrap().parse().unwrap())
            .collect();
        assert_eq!(new.len(), picked.len());
        let to = |id: u32| new[picked.iter().position(|p| *p == id).unwrap()];
        let out = d.apply_patch_in_memory(&patch)?;
        let xml = out.working_parts().read_utf8(SLIDE)?;
        let root = scan(&xml, None)?;
        let all: Vec<u32> = slide_ops::nodes(&root)
            .filter(|n| n.is(NS_PML, "cNvPr"))
            .filter_map(|n| n.num("id"))
            .collect();
        let unique: BTreeSet<u32> = all.iter().copied().collect();
        assert_eq!((all.len(), unique.len()), (22, 22), "{all:?}");

        // External links and media keep their relationship; the image is not copied.
        let rid = |id| attr_of(&root, id, "hlinkClick", "r:id");
        assert_eq!(rid(to(2)), rid(2));
        let embed = |id| attr_of(&root, id, "blip", "r:embed");
        assert!(embed(pic).is_some() && embed(to(pic)) == embed(pic));
        let media = |names: BTreeSet<String>| {
            names
                .into_iter()
                .filter(|p| p.starts_with("ppt/media/"))
                .count()
        };
        assert_eq!(media(old(&out)), media(old(&d)));
        // Connections inside the copy follow it; one to shape 40, left behind, is dropped.
        let end = |id, side| attr_of(&root, id, side, "id");
        assert_eq!(end(to(32), "stCxn"), Some(to(30).to_string()));
        assert_eq!(end(to(32), "endCxn"), Some(to(31).to_string()));
        assert_eq!(end(to(33), "stCxn"), Some(to(30).to_string()));
        assert_eq!(end(to(33), "endCxn"), None);
        assert_eq!(end(33, "endCxn"), Some("40".into()));
        // Comments and animations stay with the original shapes.
        assert_eq!(out.comments(256)?, d.comments(256)?);
        assert_eq!(xml.matches("spid=").count(), 1);
        assert!(xml.contains(r#"spid="2""#));

        // The chart and its workbook are the copy's own.
        let charts = out.charts(256)?;
        let find = |id| charts.iter().find(|c| c.shape_id == id).unwrap().clone();
        let (a, b) = (find(chart), find(to(chart)));
        assert_ne!(a.part_path, b.part_path);
        assert_ne!(a.workbook_part, b.workbook_part);
        let edit = PptxEdit::UpsertChart {
            slide_id: 256,
            shape_id: Some(b.shape_id),
            xfrm: None,
            payload: Box::new(chart_payload("B")),
        };
        let changed =
            out.apply_patch_in_memory(&out.apply_edits(&[edit], &Default::default())?.0)?;
        let bytes = |d: &PptxDeck, part: &str| d.read_part_cached(part).unwrap();
        let book = |c: &ChartSummary| c.workbook_part.clone().unwrap();
        assert_eq!(bytes(&changed, &a.part_path), bytes(&d, &a.part_path));
        assert_eq!(bytes(&changed, &book(&a)), bytes(&d, &book(&a)));
        assert_ne!(bytes(&changed, &book(&b)), bytes(&out, &book(&b)));

        // One undo step restores the slide; the patch saves and reloads.
        let undone = out.apply_patch_in_memory(&replay_patch(&replay, true))?;
        assert_eq!(old(&undone), old(&d));
        assert_eq!(bytes(&undone, SLIDE), bytes(&d, SLIDE));
        assert_eq!(saved(&d, &patch).shapes(256)?, out.shapes(256)?);
        Ok(())
    }

    #[test]
    fn duplicate_shapes_checks_policy_and_markup() -> Result<()> {
        let (d, _, _) = shapes_deck();
        let none = EditOptions::default();
        assert!(matches!(
            d.duplicate_shapes(256, &[99], &none),
            Err(PptxError::NotFound(_))
        ));
        assert!(matches!(
            d.duplicate_shapes(256, &[1], &none),
            Err(PptxError::NotFound(_))
        ));
        let (patch, replay) = d.duplicate_shapes(256, &[], &none)?;
        assert!(patch.modified.is_empty() && replay.deltas.is_empty());
        let alt = format!(
            r#"<mc:AlternateContent xmlns:mc="{NS_MC}"><mc:Choice Requires="p"><p:sp><p:nvSpPr><p:cNvPr id="50" name="Alt"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></mc:Choice></mc:AlternateContent>"#
        );
        let wrapped = build(&d, |w| add_xml(w, SLIDE, &alt));
        let refused = wrapped.duplicate_shapes(256, &[50], &none);
        assert!(
            matches!(refused, Err(PptxError::Unsupported(_))),
            "{refused:?}"
        );

        let protected = build(&d, |w| {
            rewrite(
                w,
                MAIN,
                "</p:presentation>",
                r#"<p:modifyVerifier cryptProviderType="rsaAES" spinCount="1"/></p:presentation>"#,
            )
        });
        for ids in [&[2][..], &[]] {
            let refused = protected.duplicate_shapes(256, ids, &none);
            assert_eq!(refused.err(), Some(PptxError::Protected));
        }
        let unlocked = EditOptions {
            force_unprotect: true,
            ..none
        };
        assert!(protected.duplicate_shapes(256, &[2], &unlocked).is_ok());
        let signed = PptxDeck::from_bytes(signed_bytes(), OpcConfig::default())?;
        assert!(is_signed_error(signed.duplicate_shapes(256, &[], &none)));
        Ok(())
    }
}
