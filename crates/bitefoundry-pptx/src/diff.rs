//! Structural comparison of two decks.
use crate::{DeckDiff, PptxDeck, PptxError, Result};

pub fn diff_decks(_base: &PptxDeck, _target: &PptxDeck) -> Result<DeckDiff> {
    Err(PptxError::Unsupported("deck diff".into()))
}
