//! Copying slides and shapes between packages with every part they reach.
//!
//! A snapshot is a standalone `.pptx`, so it opens as a deck and inserts like a merge.
use crate::{EditOptions, EditReplay, EmbeddedFont, PackagePatch, PptxDeck, PptxError, Result};

/// Insert `slide_ids` from `source` (all slides when empty) at `index`, or at the end.
pub fn merge_deck(
    _target: &PptxDeck,
    _source: &PptxDeck,
    _slide_ids: &[u32],
    _index: Option<usize>,
    _opts: &EditOptions,
) -> Result<(PackagePatch, EditReplay)> {
    Err(PptxError::Unsupported("deck merge".into()))
}

/// One standalone `.pptx` per group of slide IDs.
pub fn split_deck(_deck: &PptxDeck, _groups: &[Vec<u32>]) -> Result<Vec<Vec<u8>>> {
    Err(PptxError::Unsupported("deck split".into()))
}

pub fn extract_slide_snapshot(_deck: &PptxDeck, _slide_id: u32) -> Result<Vec<u8>> {
    Err(PptxError::Unsupported("slide snapshot".into()))
}

pub fn insert_slide_snapshot(
    _target: &PptxDeck,
    _snapshot: &[u8],
    _index: Option<usize>,
    _opts: &EditOptions,
) -> Result<(PackagePatch, EditReplay)> {
    Err(PptxError::Unsupported("slide snapshot".into()))
}

/// A one-slide snapshot holding the shapes, with their charts, SmartArt and media.
pub fn extract_shape_snapshot(
    _deck: &PptxDeck,
    _slide_id: u32,
    _shape_ids: &[u32],
) -> Result<Vec<u8>> {
    Err(PptxError::Unsupported("shape snapshot".into()))
}

pub fn insert_shape_snapshot(
    _target: &PptxDeck,
    _slide_id: u32,
    _snapshot: &[u8],
    _opts: &EditOptions,
) -> Result<(PackagePatch, EditReplay)> {
    Err(PptxError::Unsupported("shape snapshot".into()))
}

/// `p:embeddedFontLst` with the font parts it names.
pub fn embedded_fonts(_deck: &PptxDeck) -> Result<Vec<EmbeddedFont>> {
    Err(PptxError::Unsupported("embedded font read".into()))
}
