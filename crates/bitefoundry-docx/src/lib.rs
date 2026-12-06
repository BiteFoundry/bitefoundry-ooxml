//! Lossless pure-Rust ISO/IEC 29500 (`.docx` / `.docm`) document reader, revision & comment
//! extractor, boundary-safe split-run `fill` patcher, surgical structural/content editor, and
//! optional `ratatui 0.30` viewer (`tui`).

pub mod blank;
pub mod edit;
pub mod fill;
pub mod reader;
pub mod types;

#[cfg(feature = "tui")]
pub mod tui;

pub use types::{
    BodyBlock, CommentItem, DocEdit, DocOutline, DocStats, DocTarget, DocxError, EditOptions,
    EditOutcome, FillChange, FillOutcome, GetContent, HeadingItem, InlineSegment, ParagraphAlign,
    ParagraphData, ParagraphIndent, ParagraphSpacing, RevisionItem, RevisionKind, StyledRunInput,
    TableCellData, TableCellStep, TableData, TableRowData, VMerge, VertAlign,
};

use bitefoundry_opc::{OpcConfig, OpcPackage};
use std::collections::BTreeMap;
use std::path::{Path, PathBuf};

/// An opened `.docx` / `.docm` document backed by a lossless [`OpcPackage`].
pub struct DocxDocument {
    pub(crate) package: OpcPackage,
    pub(crate) source_path: Option<PathBuf>,
    pub(crate) main_part: String,
    pub(crate) outline: DocOutline,
    pub(crate) blocks: Vec<BodyBlock>,
    pub(crate) revisions: Vec<RevisionItem>,
    pub(crate) comments: Vec<CommentItem>,
}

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

    /// Reads raw bytes of an internal OPC part (e.g. `"word/media/image1.png"`).
    pub fn read_part_bytes(&self, part: &str) -> Result<Vec<u8>, DocxError> {
        Ok(self.package.read_part(part)?)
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

    /// Top-level `<w:body>` blocks (paragraphs and tables in document order).
    pub fn blocks(&self) -> &[BodyBlock] {
        &self.blocks
    }

    /// Resolves one semantic target inside `<w:body>`.
    pub fn get(&self, target: &DocTarget) -> Result<GetContent, DocxError> {
        reader::get_target(&self.blocks, target)
    }

    /// All tracked changes discovered in `<w:body>` (paragraphs and tables).
    pub fn revisions(&self) -> &[RevisionItem] {
        &self.revisions
    }

    /// All comments discovered in the document's comments part, with body anchors resolved.
    pub fn comments(&self) -> &[CommentItem] {
        &self.comments
    }

    /// Replaces `{{key}}` placeholders across plain split `<w:r>` runs inside body and table-cell
    /// paragraphs, returning patched `.docx`/`.docm` bytes and replacement summary.
    pub fn fill_bytes(
        &self,
        vars: &BTreeMap<String, String>,
    ) -> Result<(Vec<u8>, FillOutcome), DocxError> {
        fill::fill_bytes(self, vars)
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
        fill::fill_save(self, dst.as_ref(), vars)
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
}
