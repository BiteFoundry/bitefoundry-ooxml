//! Lossless pure-Rust ISO/IEC 29500 (`.docx` / `.docm`) document reader, revision & comment
//! extractor, boundary-safe split-run `fill` patcher, surgical structural/content editor, and
//! optional `ratatui 0.30` viewer (`tui`).

pub mod blank;
mod chart_insert;
mod charts;
pub mod comments;
pub mod compare;
mod core_props;
pub mod edit;
pub mod export_rtf;
pub mod fields;
pub mod fill;
pub mod floating;
pub mod headers_footers;
mod layout_fields;
pub mod markdown;
pub mod markdown_io;
pub mod math;
pub mod merge;
pub mod notes;
pub mod numbering;
mod orphan_gc;
pub mod page_setup;
mod para_box;
mod para_id;
pub mod protection;
mod raw;
pub mod reader;
pub mod revisions;
mod sanitize;
pub mod sdt;
mod styles_edit;
pub mod symbols;
pub mod table_ops;
pub mod table_styles;
mod template;
mod theme;
pub mod toc;
pub mod types;
pub mod watermark;

#[cfg(feature = "tui")]
pub mod tui;

pub use bitefoundry_opc::{
    AddPart, AddedPart, OpcConfig, RawAction, RawSet, RawXml, ValidationIssue, ValidationReport,
};
pub use fields::{FieldItem, FieldKind};
pub use layout_fields::{
    LayoutFieldValues, LayoutRefreshOutcome, PreservedToc, PreservedTocReason, StoryPageValues,
    UnsupportedSwitches,
};
pub use markdown_io::{
    CleanMarkdownOptions, MarkdownBuildOptions, MarkdownDoc, MarkdownRevisionView, MdBlock,
    MdFootnote, MdInline, MdListItem,
};
pub use math::{latex_to_omml, nodes_to_latex, nodes_to_omml, omml_to_latex, parse_latex};
pub use merge::{MergeOptions, MergeOutcome};
pub use raw::validate;
pub use sanitize::{SanitizeOptions, SanitizeOutcome};
pub use symbols::map_sym;
pub use table_ops::{resolve_table_footprints, CellFootprint};
pub use toc::{TocEntryInput, TocInfo};
pub use types::{
    BodyBlock, BookmarkItem, BorderSpec, CellBorders, CellFormat, CellMargins, CellVAlign,
    ChartDetails, ChartKind, ChartPlot, ChartPlotSeries, ChartSeries, ChartSeriesInput,
    ChartSummary, ColumnSpec, CommentItem, CompareOutcome, CoreProperties, DiffEntry, DiffKind,
    DocDefaults, DocDiff, DocEdit, DocGrid, DocOutline, DocStats, DocTarget, DocumentProtection,
    DocxError, EditOptions, EditOutcome, FillChange, FillOutcome, FloatingAnchor, FloatingWrap,
    GetContent, HeaderFooterAction, HeaderFooterKind, HeaderFooterRef, HeaderFooterSlot,
    HeadingItem, InlineSegment, InsertChartSeries, InsertChartSpec, LineNumberRestart,
    LineNumbering, ListKind, ListMarker, ListSpec, MathEquation, MathNode, NoteItem, NoteKind,
    PageBorderDisplay, PageBorderOffset, PageBorderZOrder, PageBorders, PageFieldKind, PageMargins,
    PageNumberStyle, PageVerticalAlign, ParagraphAlign, ParagraphBorders, ParagraphData,
    ParagraphIndent, ParagraphMarkStyle, ParagraphSpacing, PropChange, ProtectionKind, RawImage,
    RevisionItem, RevisionKind, RowFormat, RowHeight, RowHeightRule, SdtControl, SdtInsertKind,
    SdtKind, SdtLock, SdtOption, SdtValue, SectionBreakType, SectionColumns, SectionSetup,
    StoryRoot, StoryTarget, StyleLink, StyleParaProps, StyleRunPatch, StyleSummary, StyledRunInput,
    SymbolItem, TabAlign, TabLeader, TabStop, TableCellData, TableCellResolvedStyle, TableCellStep,
    TableData, TableFormat, TableLook, TableRowData, TableWidth, TextDirection, TextboxBranch,
    TextboxItem, VMerge, VertAlign, WatermarkAction, WatermarkSpec, WrapSide,
};

/// Most grid columns of a table row the Markdown and RTF exports write; cells past it are left out.
pub const MAX_TABLE_COLS: usize = 1024;

use bitefoundry_opc::{OpcPackage, PackagePatch};
use std::collections::{BTreeMap, HashMap, HashSet};
use std::path::{Path, PathBuf};
use std::sync::{Arc, OnceLock};

/// An opened `.docx` / `.docm` document backed by a lossless [`OpcPackage`].
#[derive(Clone)]
pub struct DocxDocument {
    pub(crate) package: OpcPackage,
    pub(crate) source_path: Option<PathBuf>,
    pub(crate) main_part: String,
    pub(crate) outline: DocOutline,
    pub(crate) blocks: Vec<BodyBlock>,
    pub(crate) revisions: Vec<RevisionItem>,
    pub(crate) comments: Vec<CommentItem>,
    pub(crate) page_background: Option<String>,
    pub(crate) sections: Vec<SectionSetup>,
    pub(crate) even_and_odd_headers: bool,
    pub(crate) default_tab_stop: u32,
    pub(crate) notes: Vec<NoteItem>,
    pub(crate) styles: Vec<StyleSummary>,
    pub(crate) char_styles: Vec<StyleSummary>,
    pub(crate) doc_defaults: DocDefaults,
    pub(crate) fields: Vec<FieldItem>,
    pub(crate) bookmarks: Vec<BookmarkItem>,
    pub(crate) sdts: Vec<SdtControl>,
    /// Paragraph path to the index of its leading checkbox in sdts.
    pub(crate) leading_checkboxes: HashMap<String, usize>,
    pub(crate) watermark: Option<WatermarkSpec>,
    pub(crate) no_column_balance: bool,
    pub(crate) column_breaks: Vec<(String, usize)>,
    pub(crate) floating_anchors: Vec<FloatingAnchor>,
    pub(crate) textboxes: Vec<TextboxItem>,
    pub(crate) equations: Vec<MathEquation>,
    pub(crate) symbols: Vec<SymbolItem>,
    pub(crate) charts: Vec<ChartSummary>,
    /// the styles part as edits read it
    pub(crate) parsed_styles: Arc<reader::Styles>,
    /// largest revision/bookmark `w:id` and `wp:docPr` id of the main part, once an edit read them
    pub(crate) base_max_ids: OnceLock<(u64, u64)>,
}

/// [`DocxDocument::prepare_saved_edits`]: the saved document, its bytes, the outcome, and whether
/// the edits changed nothing.
type SavedEdits = (DocxDocument, Arc<[u8]>, EditOutcome, bool);

/// Opaque handle to a validated [`DocxDocument`] package state for in-memory undo/redo.
#[derive(Clone)]
pub struct DocxSnapshot {
    package: OpcPackage,
    source_path: Option<PathBuf>,
}

impl std::fmt::Debug for DocxSnapshot {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("DocxSnapshot")
            .field("revision", &self.package.revision())
            .field("has_overlay", &self.package.has_overlay())
            .field("has_source_path", &self.source_path.is_some())
            .finish()
    }
}

/// Two snapshots are equal when they hold the same package view and source path.
impl PartialEq for DocxSnapshot {
    fn eq(&self, other: &Self) -> bool {
        self.package.revision() == other.package.revision() && self.source_path == other.source_path
    }
}

impl Eq for DocxSnapshot {}

impl DocxDocument {
    /// Opens a document at `path` with [`OpcConfig::default`].
    pub fn open(path: impl AsRef<Path>) -> Result<Self, DocxError> {
        Self::open_with_config(path, OpcConfig::default())
    }

    /// Opens a document at `path` with explicit OPC limits.
    pub fn open_with_config(path: impl AsRef<Path>, cfg: OpcConfig) -> Result<Self, DocxError> {
        let path = path.as_ref();
        let package = OpcPackage::open_with_config(path, cfg)?;
        reader::load_document(package, Some(path.to_path_buf()))
    }

    /// Opens a document from in-memory bytes.
    ///
    /// Note: documents opened via `from_bytes` have no source path, so [`Self::fill_save`]
    /// cannot perform same-file overwrite detection against an original disk path.
    pub fn from_bytes(bytes: Vec<u8>, cfg: OpcConfig) -> Result<Self, DocxError> {
        let package = OpcPackage::from_bytes(bytes, cfg)?;
        reader::load_document(package, None)
    }

    /// Creates a minimal Word-compliant blank `.docx` document in memory.
    pub fn create_blank() -> Result<Self, DocxError> {
        blank::create_blank()
    }

    /// Original compressed `.docx` package bytes held in memory, unchanged by
    /// [`Self::apply_edits_in_memory`] and [`Self::update_fields_in_memory`]; use
    /// [`Self::to_zip_bytes`] for the edited package.
    pub fn source_bytes(&self) -> &[u8] {
        self.package.source_bytes()
    }

    /// Whether edits were applied in memory since the package was opened.
    pub fn has_overlay(&self) -> bool {
        self.package.has_overlay()
    }

    /// This document as package bytes: [`Self::source_bytes`] when nothing was applied in memory,
    /// otherwise the edited package, which is refused while it is digitally signed.
    pub fn to_zip_bytes(&self) -> Result<Vec<u8>, DocxError> {
        Ok(self.package.to_zip_bytes()?)
    }

    /// A cheap handle to this document's package state and source path for undo/redo.
    pub fn snapshot(&self) -> DocxSnapshot {
        DocxSnapshot {
            package: self.package.clone(),
            source_path: self.source_path.clone(),
        }
    }

    /// Reopens the document `snap` was taken from, keeping its source path and OPC limits.
    pub fn from_snapshot(snap: &DocxSnapshot) -> Result<Self, DocxError> {
        reader::load_document(snap.package.clone(), snap.source_path.clone())
    }

    /// Identifies the current bytes of part `name`; see [`OpcPackage::part_revision`].
    pub fn part_revision(&self, name: &str) -> Option<u64> {
        self.package.part_revision(name)
    }

    /// Reads raw bytes of an internal OPC part (e.g. `"word/media/image1.png"`).
    pub fn read_part_bytes(&self, part: &str) -> Result<Vec<u8>, DocxError> {
        Ok(self.package.read_part(part)?)
    }

    /// The XML of any part, or the elements an XPath selects in it; see
    /// [`bitefoundry_opc::raw_xml`].
    pub fn raw_xml(
        &self,
        part_path: &str,
        xpath: Option<&str>,
        offset: Option<usize>,
        limit: Option<usize>,
    ) -> Result<RawXml, DocxError> {
        let package = &self.package;
        Ok(bitefoundry_opc::raw_xml(
            package, part_path, xpath, offset, limit,
        )?)
    }

    /// Main WordprocessingML part path resolved from `_rels/.rels` (e.g. `"word/document.xml"`).
    pub fn main_part(&self) -> &str {
        &self.main_part
    }

    /// Document outline and element counts computed at open time.
    pub fn outline(&self) -> &DocOutline {
        &self.outline
    }

    /// Visible word, character, Hangul, paragraph and table counts across the body and tables.
    pub fn stats(&self) -> DocStats {
        reader::compute_stats(&self.blocks)
    }

    /// The core properties part the package root relates to, read on each call. All `None` when the package has no such part (a
    /// sanitized document has none) or the part is not well-formed XML.
    pub fn core_properties(&self) -> CoreProperties {
        reader::core_properties(&self.package).unwrap_or_default()
    }

    /// Top-level `<w:body>` blocks (paragraphs and tables in document order).
    pub fn blocks(&self) -> &[BodyBlock] {
        &self.blocks
    }

    /// Resolves one semantic target inside `<w:body>`.
    pub fn get(&self, target: &DocTarget) -> Result<GetContent, DocxError> {
        reader::get_target(&self.blocks, target)
    }

    /// The present positional path of `target`: `/body/p[@paraId=1A2B3C4D]` (any case, the id
    /// quoted or not) becomes `/body/p[7]` or `/body/tbl[1]/tr[2]/tc[1]/p[1]`, and what follows
    /// the step, as in `/body/p[@paraId=1A2B3C4D]/sdt[1]`, is kept. Any other target comes back as
    /// it is. Every edit resolves its own targets this way, on the document as the edits before
    /// it left it. Only the body is looked in: a path such as `/hdr/p[@paraId=1A2B3C4D]` does not
    /// say which header, so it is for the edits of a [`DocEdit::EditHeaderFooter`] or
    /// [`DocEdit::EditNoteStory`], which do.
    pub fn resolve_para_id(&self, target: &str) -> Result<String, DocxError> {
        para_id::resolve(target, "/body", || {
            let mut found = Vec::new();
            reader::visit(&self.blocks, &mut |p| {
                found.extend(p.para_id.clone().map(|id| (p.path.clone(), id)));
            });
            Ok(found)
        })
    }

    /// The direct formatting of the table at `table_path` and of its rows and cells that
    /// [`TableData`] does not carry (look, shading, alignment, indent, margins, layout, row
    /// heights, text direction, no-wrap), read from the main part on each call.
    pub fn table_format(&self, table_path: &str) -> Result<TableFormat, DocxError> {
        let xml = self.package.read_part_xml_utf8(&self.main_part)?;
        table_ops::table_format(&xml, &self.main_part, table_path)
    }

    /// [`Self::table_format`] of every table of the body, nested ones included, by table path,
    /// read in one pass over the main part.
    pub fn all_table_formats(&self) -> Result<HashMap<String, TableFormat>, DocxError> {
        if self.outline.table_count == 0 {
            return Ok(HashMap::new());
        }
        let xml = self.package.read_part_xml_utf8(&self.main_part)?;
        table_ops::all_table_formats(&xml, &self.main_part)
    }

    /// All tracked changes discovered in `<w:body>` (paragraphs and tables).
    pub fn revisions(&self) -> &[RevisionItem] {
        &self.revisions
    }

    /// All comments discovered in the document's comments part, with body anchors resolved.
    pub fn comments(&self) -> &[CommentItem] {
        &self.comments
    }

    /// Document sections in document order (always at least one section).
    pub fn sections(&self) -> &[SectionSetup] {
        &self.sections
    }

    /// The document's explicit page background color, excluding automatic color.
    pub fn page_background(&self) -> Option<&str> {
        self.page_background.as_deref()
    }

    /// Effective page setup of the final document section.
    pub fn page_setup(&self) -> &SectionSetup {
        self.sections
            .last()
            .expect("DocxDocument always contains at least one section")
    }

    /// Whether `<w:evenAndOddHeaders/>` is enabled in `word/settings.xml`.
    pub fn even_and_odd_headers(&self) -> bool {
        self.even_and_odd_headers
    }

    /// Distance between the automatic tab stops that follow a paragraph's custom ones
    /// (`<w:defaultTabStop>` of the settings part), in twips; 720 when the document sets none.
    pub fn default_tab_stop_twips(&self) -> u32 {
        self.default_tab_stop
    }

    /// The document's `<w:documentProtection>`; `None` when its settings part has none.
    pub fn protection(&self) -> Option<&DocumentProtection> {
        self.outline.protection.as_ref()
    }

    /// Whether `<w:trackRevisions/>` is on in the settings part: Word then records every change
    /// made in it. Read on each call.
    pub fn track_revisions(&self) -> bool {
        protection::parse_track_revisions(&self.package, &self.main_part).unwrap_or(false)
    }

    /// All user footnotes and endnotes with reference-order display labels.
    pub fn notes(&self) -> &[NoteItem] {
        &self.notes
    }

    /// Every paragraph style of the styles part, in the order it defines them (custom and
    /// localized styles included), each with its resolved look.
    pub fn styles(&self) -> &[StyleSummary] {
        &self.styles
    }

    /// Every character style of the styles part, in the order it defines them, each with the
    /// look of a run of that style in a paragraph of the default style.
    pub fn char_styles(&self) -> &[StyleSummary] {
        &self.char_styles
    }

    /// Direct run properties only. An existing style with no settings returns an empty patch.
    pub fn style_own_run_props(&self, style_id: &str, is_character: bool) -> Option<StyleRunPatch> {
        let part = reader::related_part(&self.package, &self.main_part, "/styles").ok()??;
        let xml = self.package.read_part_xml_utf8(&part).ok()?;
        styles_edit::own_run_props(&xml, &part, style_id, is_character).ok()
    }

    /// The fonts, size, color, paragraph spacing and alignment `<w:docDefaults>` sets.
    pub fn doc_defaults(&self) -> &DocDefaults {
        &self.doc_defaults
    }

    /// Every field of the main part and of each distinct header and footer part the sections
    /// refer to: simple and complex, nested and spanning paragraphs, in document order.
    pub fn fields(&self) -> &[FieldItem] {
        &self.fields
    }

    /// Bookmarks in the main part, distinct headers and footers, and user notes.
    pub fn bookmarks(&self) -> &[BookmarkItem] {
        &self.bookmarks
    }

    /// Refresh editable DATE and text REF caches in the main part, headers and footers,
    /// returning the package and number of fields updated. REF reads main-part bookmarks
    /// after DATE refresh. Locked fields and results containing objects are preserved.
    pub fn update_fields_bytes(&self, opts: &EditOptions) -> Result<(Vec<u8>, usize), DocxError> {
        let (patch, count) = fields::update_patch(self, opts)?;
        Ok((self.package.save_patched_to_bytes(&patch)?, count))
    }

    /// [`Self::update_fields_bytes`] applied in memory, returning the updated document (with the
    /// same source path and OPC limits) and the number of fields updated.
    pub fn update_fields_in_memory(&self, opts: &EditOptions) -> Result<(Self, usize), DocxError> {
        let (patch, count) = fields::update_patch(self, opts)?;
        let package = self.package.apply_patch_in_memory(&patch)?;
        Ok((
            reader::load_document(package, self.source_path.clone())?,
            count,
        ))
    }

    /// Write [`Self::update_fields_bytes`] atomically to `dst` and return the update count.
    pub fn update_fields_save(
        &self,
        dst: impl AsRef<Path>,
        opts: &EditOptions,
    ) -> Result<usize, DocxError> {
        let (patch, count) = fields::update_patch(self, opts)?;
        self.package.save_patched(dst.as_ref(), &patch)?;
        Ok(count)
    }

    /// Writes what a layout pass found into the stored field results: SEQ numbers, then DATE and
    /// REF, then the page numbers of `values`, then the table of contents. A field that is
    /// locked (w:fldLock) or overlaps a content control locked against content changes keeps
    /// its XML; w:dirty comes off only the fields that were updated.
    pub fn refresh_layout_fields_bytes(
        &self,
        values: &LayoutFieldValues,
        opts: &EditOptions,
    ) -> Result<(Vec<u8>, LayoutRefreshOutcome), DocxError> {
        let (patch, outcome) = layout_fields::build_patch(self, values, opts)?;
        Ok((self.package.save_patched_to_bytes(&patch)?, outcome))
    }

    /// [`Self::refresh_layout_fields_bytes`] applied in memory, returning the updated document
    /// (with the same source path and OPC limits).
    pub fn refresh_layout_fields_in_memory(
        &self,
        values: &LayoutFieldValues,
        opts: &EditOptions,
    ) -> Result<(Self, LayoutRefreshOutcome), DocxError> {
        let (patch, outcome) = layout_fields::build_patch(self, values, opts)?;
        let package = self.package.apply_patch_in_memory(&patch)?;
        let doc = reader::load_document(package, self.source_path.clone())?;
        Ok((doc, outcome))
    }

    /// Every content control (`<w:sdt>`) of the main part, in document order, each under a path
    /// of its own (`/body/sdt[1]`, `/body/p[2]/sdt[1]`). A block-level control is transparent to
    /// paragraph and table paths: what it holds counts as `/body/p[N]` and `/body/tbl[T]`.
    /// [`DocEdit::SetSdtValue`] sets the value of one.
    pub fn sdts(&self) -> &[SdtControl] {
        &self.sdts
    }

    /// The text watermark of the first header that has one; `None` when no header does.
    pub fn watermark(&self) -> Option<&WatermarkSpec> {
        self.watermark.as_ref()
    }

    /// Whether `<w:compat><w:noColumnBalance/>` is on in `word/settings.xml`: the columns of a
    /// continuous section are then filled one after the other instead of being evened out.
    pub fn no_column_balance(&self) -> bool {
        self.no_column_balance
    }

    /// Every column break (`<w:br w:type="column"/>`) of the body and its tables, in document
    /// order: the path of its paragraph and the character offset, in that paragraph's `text`,
    /// of the line feed the break reads as.
    pub fn column_breaks(&self) -> &[(String, usize)] {
        &self.column_breaks
    }

    /// The offsets [`Self::column_breaks`] has for the paragraph at `path`.
    pub fn paragraph_column_breaks(&self, path: &str) -> Vec<usize> {
        let of_path = self.column_breaks.iter().filter(|b| b.0 == path);
        of_path.map(|b| b.1).collect()
    }

    /// [`Self::paragraph_column_breaks`] under its other name.
    pub fn column_break_offsets(&self, path: &str) -> Vec<usize> {
        self.paragraph_column_breaks(path)
    }

    /// Every floating drawing (`<wp:anchor>`) of the main part, in document order, under a path
    /// of its own (`/body/p[2]/anchor[1]`); of a drawing written twice in
    /// `<mc:AlternateContent>` only the choice counts.
    pub fn floating_anchors(&self) -> &[FloatingAnchor] {
        &self.floating_anchors
    }

    /// Every text box of the main part, in document order, under a path of its own
    /// (`/body/p[2]/txbx[1]`). One written as DrawingML and again as its VML fallback is one
    /// item. [`DocEdit::SetTextboxText`] replaces the text of one.
    pub fn textboxes(&self) -> &[TextboxItem] {
        &self.textboxes
    }

    /// Every equation (`<m:oMath>`) in a paragraph of the body or of a table cell, in document
    /// order, under a path of its own (`/body/p[2]/math[1]`), as a tree and as LaTeX.
    /// [`DocEdit::SetEquation`] replaces one, [`DocEdit::InsertEquation`] adds one.
    pub fn equations(&self) -> &[MathEquation] {
        &self.equations
    }

    /// Every symbol-font character (`<w:sym>`) of the body and its tables, in document order.
    /// One whose font and code [`map_sym`] knows also reads as its Unicode character in the
    /// text of its paragraph.
    pub fn symbols(&self) -> &[SymbolItem] {
        &self.symbols
    }

    /// Every DrawingML chart in a paragraph of the body or of a table cell, in document order,
    /// under a path of its own (`/body/p[2]/chart[1]`), with the type, title, categories and
    /// series its chart part caches.
    pub fn charts(&self) -> &[ChartSummary] {
        &self.charts
    }

    /// The charts of [`Self::charts`] and those inside `<mc:AlternateContent>` in document order,
    /// each with its exact kind (3D and ChartEx included), axis titles, legend, data labels and
    /// numeric values. Reads the chart parts on every call.
    pub fn chart_details(&self) -> Result<Vec<ChartDetails>, DocxError> {
        charts::details(self)
    }

    /// The pictures of the main part and of each distinct header and footer as their drawings
    /// describe them: raw `descr`, placement and size. Reads the parts on every call.
    pub fn raw_images(&self) -> Result<Vec<RawImage>, DocxError> {
        let mut out = Vec::new();
        for (part, root, prefix) in fields::stories(&self.package, &self.main_part, &self.sections)
        {
            let walk = reader::walk_story(&self.package, &part, root, prefix, &self.parsed_styles)?;
            out.extend(walk.images.into_iter().map(|image| RawImage {
                story: part.clone(),
                ..image
            }));
        }
        Ok(out)
    }

    /// Every style of the styles part in the order it defines them, with `basedOn` as written:
    /// links to missing styles and cycles show as they are.
    pub fn style_graph(&self) -> Result<Vec<StyleLink>, DocxError> {
        reader::style_links(&self.package, &self.main_part)
    }

    /// Formats a timestamp with a Word date picture; see [`fields::evaluate_date`].
    pub fn evaluate_date(format: Option<&str>, rfc3339_utc: &str) -> Result<String, DocxError> {
        fields::evaluate_date(format, rfc3339_utc)
    }

    /// The visible text inside the bookmark named `bookmark` in the main part, which is what a
    /// `REF` field to it shows; `None` when there is no such bookmark.
    pub fn evaluate_ref(&self, bookmark: &str) -> Option<String> {
        fields::evaluate_ref(self, bookmark)
    }

    /// A page number in a `<w:pgNumType w:fmt>` format; see [`fields::format_page_number`].
    pub fn format_page_number(page: u32, fmt: Option<&str>) -> String {
        fields::format_page_number(page, fmt)
    }

    /// Merges one record: `{{key}}` placeholders (across split runs) and `MERGEFIELD` results
    /// in the body, tables and every distinct header and footer are replaced by the values of
    /// `vars`, returning the merged bytes. Nothing is produced when the record lacks a value the
    /// document asks for (unless `opts.strict_missing` is off) or protection refuses.
    pub fn merge_record_bytes(
        &self,
        vars: &BTreeMap<String, String>,
        opts: &MergeOptions,
    ) -> Result<(Vec<u8>, MergeOutcome), DocxError> {
        merge::merge_bytes(self, vars, opts)
    }

    /// Runs every check [`Self::merge_record_bytes`] runs (protection, the record's values,
    /// missing values, and the OPC signature, part and package checks of the merged package)
    /// without producing anything.
    pub fn merge_record_validate(
        &self,
        vars: &BTreeMap<String, String>,
        opts: &MergeOptions,
    ) -> Result<MergeOutcome, DocxError> {
        Ok(merge::merge_in_memory(self, vars, opts)?.1)
    }

    /// [`Self::merge_record_bytes`] applied in memory: the merged document, with this
    /// document's OPC limits and no source path (it is a new document, not this one).
    pub fn merge_record_in_memory(
        &self,
        vars: &BTreeMap<String, String>,
        opts: &MergeOptions,
    ) -> Result<(Self, MergeOutcome), DocxError> {
        let (package, outcome) = merge::merge_in_memory(self, vars, opts)?;
        Ok((reader::load_document(package, None)?, outcome))
    }

    /// [`Self::merge_record_bytes`] written atomically to `dst`, which must not be the file this
    /// document was opened from. On any failure `dst` is left untouched.
    pub fn merge_record_save(
        &self,
        dst: impl AsRef<Path>,
        vars: &BTreeMap<String, String>,
        opts: &MergeOptions,
    ) -> Result<MergeOutcome, DocxError> {
        merge::merge_save(self, dst.as_ref(), vars, opts)
    }

    /// The first table-of-contents field of the main part; `None` when it has none.
    pub fn inspect_toc(&self) -> Option<TocInfo> {
        toc::inspect(self)
    }

    /// Replaces the cached entries of the existing table of contents with `entries`, returning
    /// the patched bytes and the number of entries written. The field's switches, a content
    /// control around it and everything outside it stay as they are; a document with no TOC
    /// field is refused.
    pub fn update_toc_bytes(
        &self,
        entries: &[TocEntryInput],
        opts: &EditOptions,
    ) -> Result<(Vec<u8>, usize), DocxError> {
        toc::update_bytes(self, entries, opts)
    }

    /// [`Self::update_toc_bytes`] applied in memory, returning the updated document (with the
    /// same source path and OPC limits) and the number of entries written.
    pub fn update_toc_in_memory(
        &self,
        entries: &[TocEntryInput],
        opts: &EditOptions,
    ) -> Result<(Self, usize), DocxError> {
        let patch = toc::build_patch(self, entries, opts)?;
        let package = self.package.apply_patch_in_memory(&patch)?;
        Ok((
            reader::load_document(package, self.source_path.clone())?,
            entries.len(),
        ))
    }

    /// [`Self::update_toc_bytes`] written atomically to `dst` (which may be the source file).
    /// On any failure `dst` is left untouched.
    pub fn update_toc_save(
        &self,
        dst: impl AsRef<Path>,
        entries: &[TocEntryInput],
        opts: &EditOptions,
    ) -> Result<usize, DocxError> {
        toc::update_save(self, dst.as_ref(), entries, opts)
    }

    /// Replaces `{{key}}` placeholders across plain split `<w:r>` runs inside body and table-cell
    /// paragraphs, returning patched `.docx`/`.docm` bytes and replacement summary.
    pub fn fill_bytes(
        &self,
        vars: &BTreeMap<String, String>,
    ) -> Result<(Vec<u8>, FillOutcome), DocxError> {
        fill::fill_bytes(self, vars, &EditOptions::default())
    }

    /// [`Self::fill_bytes`] under explicit options: `force_unprotect` fills a protected document
    /// and removes its protection from the output, `strip_signatures` removes digital signatures.
    pub fn fill_bytes_with_options(
        &self,
        vars: &BTreeMap<String, String>,
        opts: &EditOptions,
    ) -> Result<(Vec<u8>, FillOutcome), DocxError> {
        fill::fill_bytes(self, vars, opts)
    }

    /// Replaces `{{key}}` placeholders and atomically writes the patched copy to `dst`.
    ///
    /// When opened from disk via [`Self::open`] / [`Self::open_with_config`], refuses if `dst`
    /// resolves to the same underlying file as the source template.
    pub fn fill_save(
        &self,
        dst: impl AsRef<Path>,
        vars: &BTreeMap<String, String>,
    ) -> Result<FillOutcome, DocxError> {
        fill::fill_save(self, dst.as_ref(), vars, &EditOptions::default())
    }

    /// [`Self::fill_save`] under explicit options (see [`Self::fill_bytes_with_options`]).
    pub fn fill_save_with_options(
        &self,
        dst: impl AsRef<Path>,
        vars: &BTreeMap<String, String>,
        opts: &EditOptions,
    ) -> Result<FillOutcome, DocxError> {
        fill::fill_save(self, dst.as_ref(), vars, opts)
    }

    /// Applies an ordered batch of [`DocEdit`] operations, returning patched `.docx`/`.docm`
    /// bytes without touching disk.
    pub fn apply_edits_bytes(
        &self,
        edits: &[DocEdit],
        opts: &EditOptions,
    ) -> Result<(Vec<u8>, EditOutcome), DocxError> {
        edit::apply_edits_bytes(self, edits, opts)
    }

    /// [`Self::apply_edits_bytes`] applied in memory: the returned document reads the edited
    /// parts without building a ZIP, keeps the source path and OPC limits, and `self` is unchanged.
    pub fn apply_edits_in_memory(
        &self,
        edits: &[DocEdit],
        opts: &EditOptions,
    ) -> Result<(Self, EditOutcome), DocxError> {
        let (doc, outcome, _) = self.apply_edits_in_memory_detail(edits, opts)?;
        Ok((doc, outcome))
    }

    /// [`Self::apply_edits_in_memory`], also telling whether the edits changed only existing
    /// header and footer parts, so that only those were read again: the body, its notes and
    /// everything else the returned document holds are `self`'s.
    pub fn apply_edits_in_memory_detail(
        &self,
        edits: &[DocEdit],
        opts: &EditOptions,
    ) -> Result<(Self, EditOutcome, bool), DocxError> {
        let (patch, outcome) = edit::build_patch(self, edits, opts, true)?;
        let package = self.package.apply_patch_in_memory(&patch)?;
        let source_path = self.source_path.clone();
        let (doc, hf_only) = self.after_patch(package, &patch, &outcome, source_path)?;
        Ok((doc, outcome, hf_only))
    }

    /// [`Self::apply_edits_save`] without the write: the document as saved to `dst` (no overlay,
    /// `dst` as its source path), the bytes to write there, and whether the edits changed nothing
    /// in the package.
    pub fn prepare_saved_edits(
        &self,
        dst: &Path,
        edits: &[DocEdit],
        opts: &EditOptions,
    ) -> Result<SavedEdits, DocxError> {
        let (patch, outcome) = edit::build_patch(self, edits, opts, true)?;
        let patch_empty = patch == PackagePatch::default();
        let package = self.package.apply_patch_in_memory(&patch)?;
        let (package, bytes) = package.to_saved_package()?;
        let (doc, _) = self.after_patch(package, &patch, &outcome, Some(dst.to_owned()))?;
        Ok((doc, bytes, outcome, patch_empty))
    }

    /// This document once `patch` made `package` of it: what `self` read is kept when the patch
    /// changed nothing, headers and footers alone are read again when it changed only existing
    /// header and footer parts (the `true`), and the whole package is read otherwise.
    fn after_patch(
        &self,
        package: OpcPackage,
        patch: &PackagePatch,
        outcome: &EditOutcome,
        source_path: Option<PathBuf>,
    ) -> Result<(Self, bool), DocxError> {
        let refs = self.sections.iter();
        let refs = refs.flat_map(|s| s.header_refs.iter().chain(&s.footer_refs));
        let hf: HashSet<&str> = refs.map(|r| r.part_path.as_str()).collect();
        let hf_only = !patch.modified.is_empty()
            && patch.modified.keys().all(|p| hf.contains(p.as_str()))
            && patch.added.is_empty()
            && patch.removed.is_empty()
            && !patch.strip_signatures;
        if outcome.signature_stripped || !(hf_only || *patch == PackagePatch::default()) {
            return Ok((reader::load_document(package, source_path)?, false));
        }
        let mut doc = Self {
            package,
            source_path,
            ..self.clone()
        };
        if hf_only {
            reader::reload_headers_footers(&mut doc, |part| patch.modified.contains_key(part))?;
        }
        Ok((doc, hf_only))
    }

    /// Applies an ordered batch of [`DocEdit`] operations and atomically writes the result to
    /// `dst` (may overwrite `self.source_path`). On any failure, `dst` is left untouched.
    pub fn apply_edits_save(
        &self,
        dst: impl AsRef<Path>,
        edits: &[DocEdit],
        opts: &EditOptions,
    ) -> Result<EditOutcome, DocxError> {
        edit::apply_edits_save(self, dst.as_ref(), edits, opts)
    }

    /// Instantiates this template (`.dotx` / `.dotm`) as a new document, returning its bytes:
    /// `keep_macros` gives a macro-enabled `.docm`, otherwise a `.docx` with the VBA project and
    /// the parts it owns removed. Document protection is carried over unless
    /// `opts.force_unprotect`; a signed template is refused unless `opts.strip_signatures`.
    pub fn instantiate_template_bytes(
        &self,
        keep_macros: bool,
        opts: &EditOptions,
    ) -> Result<Vec<u8>, DocxError> {
        template::instantiate_bytes(self, keep_macros, opts)
    }

    /// [`Self::instantiate_template_bytes`] applied in memory: the new document, with this
    /// template's OPC limits and no source path (saving it never overwrites the template).
    pub fn instantiate_template_in_memory(
        &self,
        keep_macros: bool,
        opts: &EditOptions,
    ) -> Result<Self, DocxError> {
        let patch = template::build_patch(self, keep_macros, opts)?;
        reader::load_document(self.package.apply_patch_in_memory(&patch)?, None)
    }

    /// [`Self::instantiate_template_bytes`] written to `dst`, which must not exist yet (an
    /// existing file is never overwritten). A `.docm` destination keeps macros; any other
    /// extension strips them.
    pub fn instantiate_template_save(
        &self,
        dst: impl AsRef<Path>,
        opts: &EditOptions,
    ) -> Result<(), DocxError> {
        template::instantiate_save(self, dst.as_ref(), opts)
    }

    /// A sanitized copy as bytes: document properties, comments, hidden text and revision save
    /// ids removed and every tracked change accepted, as `opts` asks. Refuses a signed document
    /// unless `opts.strip_signatures`, a protected one unless `opts.force_unprotect` or the
    /// protection allows everything asked for, and a document with a revision it cannot accept.
    pub fn sanitize_bytes(
        &self,
        opts: &SanitizeOptions,
    ) -> Result<(Vec<u8>, SanitizeOutcome), DocxError> {
        sanitize::sanitize_bytes(self, opts)
    }

    /// [`Self::sanitize_bytes`] written atomically to `dst`, which must not be the file this
    /// document was opened from. On any failure `dst` is left untouched.
    pub fn sanitize_save(
        &self,
        dst: impl AsRef<Path>,
        opts: &SanitizeOptions,
    ) -> Result<SanitizeOutcome, DocxError> {
        sanitize::sanitize_save(self, dst.as_ref(), opts)
    }

    /// Renders `target` (`/body`, `/body/p[N]`, `/body/tbl[T]`, ...) as compact agent-friendly
    /// annotated Markdown.
    pub fn to_annotated_markdown(&self, target: &DocTarget) -> Result<String, DocxError> {
        markdown::to_annotated_markdown(self, target)
    }

    /// The body as clean GFM Markdown: no path anchors and no comments. Headings, emphasis,
    /// inline code, links, nested lists, block quotes, pipe tables, images and footnotes are
    /// rendered; `opts.revisions` picks which side of each tracked change is shown.
    pub fn to_clean_markdown(&self, opts: &CleanMarkdownOptions) -> String {
        markdown_io::to_clean_markdown(self, opts)
    }

    /// Builds a new `.docx` from a Markdown tree and returns its bytes.
    pub fn from_markdown_doc_bytes(md: &MarkdownDoc) -> Result<Vec<u8>, DocxError> {
        Self::from_markdown_doc_bytes_with_options(md, &MarkdownBuildOptions::default())
    }

    /// [`Self::from_markdown_doc_bytes`] under explicit options.
    pub fn from_markdown_doc_bytes_with_options(
        md: &MarkdownDoc,
        opts: &MarkdownBuildOptions,
    ) -> Result<Vec<u8>, DocxError> {
        markdown_io::from_markdown_doc_bytes(md, *opts)
    }

    /// [`Self::from_markdown_doc_bytes`] opened as a document.
    pub fn from_markdown_doc(md: &MarkdownDoc) -> Result<DocxDocument, DocxError> {
        markdown_io::from_markdown_doc(md)
    }

    /// [`Self::from_markdown_doc_bytes`] written atomically to `dst`, replacing a file there.
    pub fn from_markdown_doc_save(
        md: &MarkdownDoc,
        dst: impl AsRef<Path>,
    ) -> Result<(), DocxError> {
        markdown_io::from_markdown_doc_save(md, dst.as_ref())
    }

    /// The document as RTF 1.9.1 in pure ASCII (every non-ASCII character is a signed UTF-16
    /// escape): body, tables, page setup, default header and footer, footnotes and endnotes,
    /// with tracked changes as accepted. Pictures are left out.
    pub fn to_rtf(&self) -> Result<String, DocxError> {
        Ok(export_rtf::to_rtf(self))
    }

    /// [`Self::to_rtf`] written atomically to `dst`, which must not be the file this document
    /// was opened from.
    pub fn export_rtf_save(&self, dst: impl AsRef<Path>) -> Result<(), DocxError> {
        export_rtf::export_rtf_save(self, dst.as_ref())
    }

    /// Computes structural paragraph and table-cell differences from `self` (old) to `other` (new).
    pub fn diff(&self, other: &DocxDocument) -> DocDiff {
        compare::diff_documents(self, other)
    }

    /// Builds a Word-compatible redline `.docx` (in memory) comparing `self` (original) to
    /// `revised`.
    pub fn compare_bytes(
        &self,
        revised: &DocxDocument,
        opts: &EditOptions,
    ) -> Result<(Vec<u8>, CompareOutcome), DocxError> {
        compare::compare_bytes(self, revised, opts)
    }

    /// Builds a Word-compatible redline `.docx` comparing `self` (original) to `revised` and
    /// writes it atomically to `dst`, refusing to overwrite either input file in place.
    pub fn compare_save(
        &self,
        revised: &DocxDocument,
        dst: impl AsRef<Path>,
        opts: &EditOptions,
    ) -> Result<CompareOutcome, DocxError> {
        compare::compare_save(self, revised, dst.as_ref(), opts)
    }
}
