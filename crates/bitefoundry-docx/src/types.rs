use bitefoundry_opc::OpcError;
use std::fmt;
use std::path::PathBuf;

/// One `tbl[T]/tr[R]/tc[C]` descent step inside a semantic `.docx` body path (all 1-based).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableCellStep {
    pub table: usize,
    pub row: usize,
    pub col: usize,
}

/// Parsed semantic address inside `<w:body>` (all indices 1-based over direct same-kind children).
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum DocTarget {
    /// `/body`
    Body,
    /// `/body/p[N]`
    Paragraph(usize),
    /// `/body/.../tbl[T]` (`prefix` is empty for top-level `/body/tbl[T]`)
    Table {
        prefix: Vec<TableCellStep>,
        table: usize,
    },
    /// `/body/tbl[T]/tr[R]/tc[C]` (repeated for nested tables)
    Cell { steps: Vec<TableCellStep> },
    /// `/body/tbl[T]/tr[R]/tc[C]/p[P]` (repeated for nested tables)
    CellParagraph {
        steps: Vec<TableCellStep>,
        paragraph: usize,
    },
}

fn parse_indexed(seg: &str, name: &str) -> Option<usize> {
    let rest = seg.strip_prefix(name)?.strip_prefix('[')?;
    let digits = rest.strip_suffix(']')?;
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let idx: usize = digits.parse().ok()?;
    (idx >= 1).then_some(idx)
}

impl DocTarget {
    /// Parses `/body`, `/body/p[N]`, `/body/tbl[T]`, `/body/tbl[T]/tr[R]/tc[C]`,
    /// `/body/tbl[T]/tr[R]/tc[C]/p[P]`, and nested `tbl/tr/tc` chains.
    pub fn parse(input: &str) -> Result<Self, DocxError> {
        let trimmed = input.trim();
        let rest = trimmed
            .strip_prefix("/body")
            .ok_or_else(|| DocxError::InvalidPath(input.to_string()))?;
        if rest.is_empty() {
            return Ok(Self::Body);
        }
        let segs: Vec<&str> = rest
            .strip_prefix('/')
            .ok_or_else(|| DocxError::InvalidPath(input.to_string()))?
            .split('/')
            .collect();
        if segs.is_empty() || segs.iter().any(|s| s.is_empty()) {
            return Err(DocxError::InvalidPath(input.to_string()));
        }
        if segs.len() == 1 {
            if let Some(p) = parse_indexed(segs[0], "p") {
                return Ok(Self::Paragraph(p));
            }
            if let Some(t) = parse_indexed(segs[0], "tbl") {
                return Ok(Self::Table {
                    prefix: Vec::new(),
                    table: t,
                });
            }
            return Err(DocxError::InvalidPath(input.to_string()));
        }

        let mut steps = Vec::new();
        let mut i = 0;
        while i < segs.len() {
            if let Some(t) = parse_indexed(segs[i], "tbl") {
                if i + 1 == segs.len() {
                    return Ok(Self::Table {
                        prefix: steps,
                        table: t,
                    });
                }
                if i + 2 >= segs.len() {
                    return Err(DocxError::InvalidPath(input.to_string()));
                }
                let r = parse_indexed(segs[i + 1], "tr")
                    .ok_or_else(|| DocxError::InvalidPath(input.to_string()))?;
                let c = parse_indexed(segs[i + 2], "tc")
                    .ok_or_else(|| DocxError::InvalidPath(input.to_string()))?;
                steps.push(TableCellStep {
                    table: t,
                    row: r,
                    col: c,
                });
                i += 3;
                if i == segs.len() {
                    return Ok(Self::Cell { steps });
                }
                if i + 1 == segs.len() {
                    if let Some(p) = parse_indexed(segs[i], "p") {
                        return Ok(Self::CellParagraph {
                            steps,
                            paragraph: p,
                        });
                    }
                }
            } else {
                return Err(DocxError::InvalidPath(input.to_string()));
            }
        }
        Err(DocxError::InvalidPath(input.to_string()))
    }

    /// Formats back to canonical semantic path string.
    pub fn to_path_string(&self) -> String {
        fn fmt_steps(steps: &[TableCellStep]) -> String {
            let mut out = String::from("/body");
            for s in steps {
                out.push_str(&format!("/tbl[{}]/tr[{}]/tc[{}]", s.table, s.row, s.col));
            }
            out
        }
        match self {
            Self::Body => "/body".to_string(),
            Self::Paragraph(p) => format!("/body/p[{p}]"),
            Self::Table { prefix, table } => format!("{}/tbl[{table}]", fmt_steps(prefix)),
            Self::Cell { steps } => fmt_steps(steps),
            Self::CellParagraph { steps, paragraph } => {
                format!("{}/p[{paragraph}]", fmt_steps(steps))
            }
        }
    }
}

impl fmt::Display for DocTarget {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.to_path_string())
    }
}

/// One heading discovered in `<w:body>`.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct HeadingItem {
    pub path: String,
    pub level: u8,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub style: Option<String>,
    pub text: String,
}

/// Top-level document outline & summary.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct DocOutline {
    pub headings: Vec<HeadingItem>,
    /// Total paragraphs across `<w:body>` and all table cells.
    pub paragraph_count: usize,
    /// Direct top-level `<w:p>` children of `<w:body>`.
    pub body_paragraph_count: usize,
    /// Top-level `<w:tbl>` children of `<w:body>`.
    pub table_count: usize,
    pub revision_count: usize,
    pub comment_count: usize,
    pub digitally_signed: bool,
}

/// Inline content segment inside a paragraph.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "kind", rename_all = "snake_case"))]
pub enum InlineSegment {
    Text {
        text: String,
        bold: bool,
        italic: bool,
        underline: bool,
        strike: bool,
    },
    Inserted {
        id: String,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        author: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        date: Option<String>,
        text: String,
    },
    Deleted {
        id: String,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        author: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        date: Option<String>,
        text: String,
    },
    Tab,
    LineBreak,
}

/// Parsed paragraph with current visible text and inline attribution segments.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ParagraphData {
    pub path: String,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub style: Option<String>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub heading_level: Option<u8>,
    /// Current visible text (plain + inserted + moveTo; excludes deleted & moveFrom).
    pub text: String,
    pub segments: Vec<InlineSegment>,
    pub bookmark_names: Vec<String>,
    pub comment_ids: Vec<String>,
}

/// One physical `<w:tc>` cell holding paragraphs and nested tables in document order.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableCellData {
    pub path: String,
    pub blocks: Vec<BodyBlock>,
}

/// One `<w:tr>` row in a table.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableRowData {
    pub cells: Vec<TableCellData>,
}

/// One `<w:tbl>` table.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableData {
    pub path: String,
    pub rows: Vec<TableRowData>,
}

/// Structural block in `<w:body>` or `<w:tc>`.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "kind", rename_all = "snake_case"))]
pub enum BodyBlock {
    Paragraph(ParagraphData),
    Table(TableData),
}

/// Result returned by [`crate::DocxDocument::get`].
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "kind", rename_all = "snake_case"))]
pub enum GetContent {
    Body { blocks: Vec<BodyBlock> },
    Paragraph(ParagraphData),
    Table(TableData),
    Cell(TableCellData),
}

/// Tracked-change kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum RevisionKind {
    Insert,
    Delete,
    /// `<w:pPr><w:rPr><w:del/></w:rPr></w:pPr>` paragraph-mark deletion.
    ParagraphMarkDelete,
}

/// One tracked change found in `<w:body>`.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct RevisionItem {
    pub id: String,
    pub kind: RevisionKind,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub author: Option<String>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub date: Option<String>,
    pub path: String,
    pub text: String,
}

/// One comment parsed from the document's comments part (`v0.1.0` core fields).
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CommentItem {
    pub id: String,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub author: Option<String>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub date: Option<String>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub initials: Option<String>,
    pub text: String,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub anchor_path: Option<String>,
}

/// One placeholder replacement performed by `fill`.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct FillChange {
    pub token: String,
    pub path: String,
}

/// Outcome returned by [`crate::DocxDocument::fill_bytes`] and [`crate::DocxDocument::fill_save`].
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct FillOutcome {
    pub replacements: Vec<FillChange>,
    pub unmatched_keys: Vec<String>,
}

/// Errors produced by `bitefoundry-docx`.
#[derive(Debug)]
pub enum DocxError {
    Opc(OpcError),
    InvalidPath(String),
    TargetNotFound(String),
    SameSourceAndOutput(PathBuf),
    TokenCrossesBoundary {
        token: String,
        path: String,
        /// 0-based byte offset of the token's first character in the original main XML part.
        byte_offset: usize,
        boundary: String,
    },
    InvalidFillKey(String),
    InvalidFillValue {
        key: String,
        detail: String,
    },
    Xml {
        part: String,
        message: String,
    },
}

impl fmt::Display for DocxError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Opc(e) => write!(f, "{e}"),
            Self::InvalidPath(p) => write!(f, "invalid document path: {p:?}"),
            Self::TargetNotFound(p) => write!(f, "document target not found: {p}"),
            Self::SameSourceAndOutput(p) => write!(
                f,
                "refusing to overwrite template in place ({}); pass a different -o output path",
                p.display()
            ),
            Self::TokenCrossesBoundary {
                token,
                path,
                byte_offset,
                boundary,
            } => write!(
                f,
                "{path}: token {token:?} at byte {byte_offset} crosses protected boundary {boundary}; nothing written"
            ),
            Self::InvalidFillKey(k) => write!(f, "invalid template key {k:?}"),
            Self::InvalidFillValue { key, detail } => {
                write!(f, "invalid value for template key {key:?}: {detail}")
            }
            Self::Xml { part, message } => write!(f, "{part}: {message}"),
        }
    }
}

impl std::error::Error for DocxError {}

impl From<OpcError> for DocxError {
    fn from(e: OpcError) -> Self {
        Self::Opc(e)
    }
}
