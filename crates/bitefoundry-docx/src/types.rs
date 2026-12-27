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

/// A header, footer or individual note addressed by a story edit.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum StoryRoot {
    Header,
    Footer,
    Footnote,
    Endnote,
}

impl StoryRoot {
    fn prefix(self) -> &'static str {
        match self {
            Self::Header => "/hdr",
            Self::Footer => "/ftr",
            Self::Footnote => "/footnote",
            Self::Endnote => "/endnote",
        }
    }
}

/// A location relative to one story. All indices are one-based.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum StoryTarget {
    Root,
    Paragraph(usize),
    Table {
        prefix: Vec<TableCellStep>,
        table: usize,
    },
    Cell {
        steps: Vec<TableCellStep>,
    },
    CellParagraph {
        steps: Vec<TableCellStep>,
        paragraph: usize,
    },
}

/// Semantic address inside the body or one story (all indices one-based).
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
    Story {
        root: StoryRoot,
        target: StoryTarget,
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

impl StoryTarget {
    fn parse(rest: &str, input: &str) -> Result<Self, DocxError> {
        if rest.is_empty() {
            return Ok(Self::Root);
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
}

impl DocTarget {
    /// Parses a body or story path, including nested table cells. A `p[@paraId=...]` step depends
    /// on the document: resolve it first with [`crate::DocxDocument::resolve_para_id`].
    pub fn parse(input: &str) -> Result<Self, DocxError> {
        let trimmed = input.trim();
        for root in [
            StoryRoot::Header,
            StoryRoot::Footer,
            StoryRoot::Footnote,
            StoryRoot::Endnote,
        ] {
            if let Some(rest) = trimmed.strip_prefix(root.prefix()) {
                return Ok(Self::Story {
                    root,
                    target: StoryTarget::parse(rest, input)?,
                });
            }
        }
        let rest = trimmed
            .strip_prefix("/body")
            .ok_or_else(|| DocxError::InvalidPath(input.into()))?;
        Ok(match StoryTarget::parse(rest, input)? {
            StoryTarget::Root => Self::Body,
            StoryTarget::Paragraph(p) => Self::Paragraph(p),
            StoryTarget::Table { prefix, table } => Self::Table { prefix, table },
            StoryTarget::Cell { steps } => Self::Cell { steps },
            StoryTarget::CellParagraph { steps, paragraph } => {
                Self::CellParagraph { steps, paragraph }
            }
        })
    }

    /// Formats back to canonical semantic path string.
    pub fn to_path_string(&self) -> String {
        let root = match self {
            Self::Story { root, .. } => root.prefix(),
            _ => "/body",
        };
        let fmt_steps = |steps: &[TableCellStep]| {
            let mut out = root.to_string();
            for s in steps {
                out.push_str(&format!("/tbl[{}]/tr[{}]/tc[{}]", s.table, s.row, s.col));
            }
            out
        };
        match self {
            Self::Body
            | Self::Story {
                target: StoryTarget::Root,
                ..
            } => root.into(),
            Self::Paragraph(p)
            | Self::Story {
                target: StoryTarget::Paragraph(p),
                ..
            } => format!("{root}/p[{p}]"),
            Self::Table { prefix, table }
            | Self::Story {
                target: StoryTarget::Table { prefix, table },
                ..
            } => format!("{}/tbl[{table}]", fmt_steps(prefix)),
            Self::Cell { steps }
            | Self::Story {
                target: StoryTarget::Cell { steps },
                ..
            } => fmt_steps(steps),
            Self::CellParagraph { steps, paragraph }
            | Self::Story {
                target: StoryTarget::CellParagraph { steps, paragraph },
                ..
            } => format!("{}/p[{paragraph}]", fmt_steps(steps)),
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

/// One paragraph style of the styles part, with what a paragraph of that style looks like once
/// its `basedOn` chain, the document defaults and the theme are applied.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct StyleSummary {
    /// `w:styleId`, the value a paragraph's `<w:pStyle>` refers to.
    pub id: String,
    /// `<w:name>` (the id when the style has none); localized documents keep English names
    /// such as `heading 1` under ids such as `1`.
    pub name: String,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub heading_level: Option<u8>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub font: Option<String>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub font_size_half_pt: Option<u16>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub color: Option<String>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub bold: bool,
    #[cfg_attr(feature = "serde", serde(default))]
    pub italic: bool,
    /// `None` when neither the style, its `basedOn` chain nor the document defaults set one.
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub align: Option<ParagraphAlign>,
    /// The style paragraphs without a `<w:pStyle>` use.
    #[cfg_attr(feature = "serde", serde(default))]
    pub is_default: bool,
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
    /// `<w:documentProtection>` of the settings part; `None` when the element is absent.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub protection: Option<DocumentProtection>,
}

/// Editing restriction of `<w:documentProtection w:edit="...">`.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum ProtectionKind {
    /// `w:edit="none"` or no `w:edit`: no editing restriction (formatting may still be locked).
    #[default]
    None,
    ReadOnly,
    Comments,
    TrackedChanges,
    Forms,
}

/// A document's `<w:documentProtection>` as Word applies it.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct DocumentProtection {
    pub kind: ProtectionKind,
    /// `false` only for an explicit `w:enforcement` of `0`, `false` or `off`: Word enforces an
    /// element that omits the attribute (MS-OI29500 §2.1.402).
    pub enforced: bool,
    /// `w:formatting`: direct formatting changes are restricted.
    pub formatting: bool,
}

/// Paragraph horizontal alignment (`<w:pPr><w:jc w:val="..."/>`).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum ParagraphAlign {
    #[default]
    Left,
    Center,
    Right,
    Justify,
}

/// Vertical cell merge state (`<w:tcPr><w:vMerge .../>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum VMerge {
    Restart,
    Continue,
}

/// Vertical run alignment (`<w:rPr><w:vertAlign w:val="..."/>`).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum VertAlign {
    #[default]
    Baseline,
    Superscript,
    Subscript,
}

/// Authorable built-in list templates for [`ListSpec`].
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum ListKind {
    #[default]
    Bullet,
    Decimal,
    Ganada,
    /// `a.`, `b.`, ... on every level; the six kinds after it number every level alike too.
    LowerLetter,
    UpperLetter,
    LowerRoman,
    UpperRoman,
    /// `ㄱ.`, `ㄴ.`, ...
    Chosung,
    /// `일.`, `이.`, ...
    KoreanCounting,
    /// `①`, `②`, ... with no period after the number.
    DecimalEnclosedCircle,
}

/// Resolved list membership & computed marker for a paragraph (`word/numbering.xml`).
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ListMarker {
    pub num_id: i32,
    pub ilvl: u8,
    pub marker: String,
    pub ordered: bool,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub left_twips: Option<i32>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub hanging_twips: Option<i32>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub first_line_twips: Option<i32>,
}

/// Specification for assigning or continuing a list on a paragraph via [`DocEdit::SetParagraphList`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ListSpec {
    #[cfg_attr(feature = "serde", serde(default))]
    pub kind: ListKind,
    #[cfg_attr(feature = "serde", serde(default))]
    pub level: u8,
    /// When `Some`, continue that existing `w:numId` instance; when `None`, allocate a new list instance.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub num_id: Option<i32>,
    /// Restarts the numbering of `level` at this value: the paragraph goes into a new list
    /// instance (`<w:num>` with a `<w:startOverride>`) of the definition `num_id` uses, or of
    /// a new `kind` list when `num_id` is `None`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub start_override: Option<i32>,
}

/// Table cell vertical alignment (`<w:tcPr><w:vAlign w:val="..."/>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum CellVAlign {
    Top,
    Center,
    Bottom,
}

/// Which conditional formats of its table style a table shows (`<w:tblLook>`).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct TableLook {
    pub first_row: bool,
    pub last_row: bool,
    pub first_column: bool,
    pub last_column: bool,
    pub no_h_band: bool,
    pub no_v_band: bool,
}

/// Cell margins in twips (`<w:tblCellMar>` of a table, `<w:tcMar>` of one cell). In an edit a
/// side that is `None` stays as it is.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CellMargins {
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub top: Option<u32>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub bottom: Option<u32>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub left: Option<u32>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub right: Option<u32>,
}

/// How a row's height is meant (`<w:trHeight w:hRule>`).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum RowHeightRule {
    #[default]
    Auto,
    AtLeast,
    Exact,
}

/// A row's height (`<w:trPr><w:trHeight>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct RowHeight {
    pub val_twips: u32,
    #[cfg_attr(feature = "serde", serde(default))]
    pub rule: RowHeightRule,
}

/// The direction text runs in a cell (`<w:tcPr><w:textDirection>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum TextDirection {
    /// Left to right, lines top to bottom.
    LrTb,
    /// Top to bottom, lines right to left.
    TbRl,
    /// Bottom to top, lines left to right.
    BtLr,
}

/// The direct formatting of one cell that [`TableCellData`] does not carry.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CellFormat {
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub width: Option<TableWidth>,
    pub margins: Option<CellMargins>,
    pub text_direction: Option<TextDirection>,
    pub no_wrap: bool,
}

/// The direct formatting of one row that [`TableRowData`] does not carry.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct RowFormat {
    pub height: Option<RowHeight>,
    pub cells: Vec<CellFormat>,
}

/// The direct formatting of a table that [`TableData`] does not carry, read by
/// [`crate::DocxDocument::table_format`]; rows and cells are the physical ones, in order.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableFormat {
    pub look: Option<TableLook>,
    /// Background fill (`<w:tblPr><w:shd w:fill>`, 6-hex RGB).
    pub shading: Option<String>,
    pub align: Option<ParagraphAlign>,
    pub indent_dxa: Option<i32>,
    pub cell_margins: Option<CellMargins>,
    /// `<w:tblLayout w:type="fixed"/>`.
    pub layout_fixed: bool,
    pub rows: Vec<RowFormat>,
}

/// One OOXML border edge (`<w:top>`, `<w:bottom>`, `<w:left>`, `<w:right>`, `<w:insideH>`, `<w:insideV>`).
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct BorderSpec {
    /// OOXML border style, e.g. `"single"`, `"double"`, `"dashed"`, `"dotted"`, `"none"`.
    pub style: String,
    /// Width in eighths of a point (`w:sz`, e.g. `4` = 0.5pt, `8` = 1pt).
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub size_eighths_pt: Option<u32>,
    /// 6-hex RGB color (`RRGGBB`) or `"auto"`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub color: Option<String>,
}

/// Cell or table border set (`<w:tcBorders>` / `<w:tblBorders>`).
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CellBorders {
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub top: Option<BorderSpec>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub bottom: Option<BorderSpec>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub left: Option<BorderSpec>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub right: Option<BorderSpec>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub inside_h: Option<BorderSpec>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub inside_v: Option<BorderSpec>,
}

/// Explicit tri-state property mutation (unambiguous on JSON wire vs `Option<Option<T>>`).
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(
    feature = "serde",
    serde(tag = "op", content = "value", rename_all = "snake_case")
)]
pub enum PropChange<T> {
    #[default]
    Keep,
    Set(T),
    Clear,
}

impl<T> PropChange<T> {
    pub fn is_keep(&self) -> bool {
        matches!(self, PropChange::Keep)
    }
}

#[cfg(feature = "serde")]
fn is_none<T>(value: &Option<T>) -> bool {
    value.is_none()
}

#[cfg(feature = "serde")]
fn is_false(flag: &bool) -> bool {
    !*flag
}

#[cfg(feature = "serde")]
fn is_zero(n: &usize) -> bool {
    *n == 0
}

#[cfg(feature = "serde")]
fn is_true(flag: &bool) -> bool {
    *flag
}

/// How text lines up at a tab stop (`<w:tab w:val>`); `Clear` removes the stop a style gives at
/// that position.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum TabAlign {
    Left,
    Center,
    Right,
    Decimal,
    Clear,
}

/// What fills the gap before a tab stop (`<w:tab w:leader>`).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum TabLeader {
    #[default]
    None,
    Dot,
    Hyphen,
    Underscore,
}

/// One custom tab stop (`<w:tab>`).
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TabStop {
    /// Distance from the paragraph's leading text margin (`w:pos`), in twips.
    pub pos_twips: i32,
    pub align: TabAlign,
    #[cfg_attr(feature = "serde", serde(default))]
    pub leader: TabLeader,
}

/// Paragraph border set (`<w:pBdr>`); `between` is the line between two paragraphs with the
/// same borders.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct ParagraphBorders {
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub top: Option<BorderSpec>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub bottom: Option<BorderSpec>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub left: Option<BorderSpec>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub right: Option<BorderSpec>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub between: Option<BorderSpec>,
}

/// Summary returned by [`crate::DocxDocument::compare_bytes`] and [`crate::DocxDocument::compare_save`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CompareOutcome {
    pub insertions: usize,
    pub deletions: usize,
    pub modified_paragraphs: usize,
    #[cfg_attr(feature = "serde", serde(default))]
    pub skipped_table_paths: Vec<String>,
}

/// Structural diff entry kind between two documents.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum DiffKind {
    Inserted,
    Deleted,
    Modified,
}

/// One changed paragraph or table cell between two documents.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct DiffEntry {
    pub kind: DiffKind,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub old_path: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub new_path: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub old_text: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub new_text: Option<String>,
}

/// Structural diff returned by [`crate::DocxDocument::diff`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct DocDiff {
    pub entries: Vec<DiffEntry>,
}

impl DocDiff {
    pub fn inserted(&self) -> usize {
        self.entries
            .iter()
            .filter(|e| e.kind == DiffKind::Inserted)
            .count()
    }

    pub fn deleted(&self) -> usize {
        self.entries
            .iter()
            .filter(|e| e.kind == DiffKind::Deleted)
            .count()
    }

    pub fn modified(&self) -> usize {
        self.entries
            .iter()
            .filter(|e| e.kind == DiffKind::Modified)
            .count()
    }
}

/// Paragraph spacing (`<w:pPr><w:spacing .../>`) in twips (1 pt = 20 twips) and 240ths of a line.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ParagraphSpacing {
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub before_twips: Option<u32>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub after_twips: Option<u32>,
    /// Line spacing value (`240` = 1.0x, `360` = 1.5x, `480` = 2.0x when `line_rule` is `"auto"` or absent).
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub line: Option<u32>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub line_rule: Option<String>,
}

/// Paragraph indentation (`<w:pPr><w:ind .../>`) in twips (1 pt = 20 twips).
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ParagraphIndent {
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub left_twips: Option<i32>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub right_twips: Option<i32>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub first_line_twips: Option<u32>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub hanging_twips: Option<u32>,
}

/// Visible text and structure counts computed across body paragraphs and table cells.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct DocStats {
    pub paragraphs: usize,
    pub words: usize,
    pub chars_with_spaces: usize,
    pub chars_without_spaces: usize,
    pub hangul_chars: usize,
    pub tables: usize,
}

/// The fields of the package's core properties part; `None` for one that is absent or blank.
/// `created` and `modified` are W3CDTF dates such as `2026-12-12T09:00:00Z`.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CoreProperties {
    pub title: Option<String>,
    pub creator: Option<String>,
    pub subject: Option<String>,
    pub description: Option<String>,
    pub keywords: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub last_modified_by: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub category: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub content_status: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub created: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub modified: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub revision: Option<String>,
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
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        font: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        font_size_half_pt: Option<u16>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        color: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        highlight: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        vert_align: Option<VertAlign>,
        /// External URL or `#bookmark` anchor when this run is inside a `<w:hyperlink>`.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        hyperlink: Option<String>,
        /// Run background fill (`w:rPr/w:shd`, 6-hex RGB); not the same thing as `highlight`.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        shading: Option<String>,
        /// `<w:caps/>`: shown in capitals; the text keeps the characters as typed.
        #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
        caps: bool,
        /// `<w:smallCaps/>`: shown in small capitals; the text keeps the characters as typed.
        #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
        small_caps: bool,
        /// Character style of the run (`<w:rStyle>`), by `w:styleId`. `None` leaves the run's
        /// character style as it is.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        char_style: Option<String>,
        /// `w:val` of `<w:u>` (`single`, `double`, `dotted`, `dash`, `wave`, `thick`, `words`, ...) of
        /// an underlined run; `none` switches underlining off. `None` with `underline` on keeps the
        /// underline the run has, or writes `single`.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        underline_style: Option<String>,
        /// `<w:dstrike/>`, apart from `strike`: `Some(true)` sets it, `Some(false)` takes it away,
        /// `None` leaves it as it is.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        double_strike: Option<bool>,
        /// Character spacing (`<w:spacing w:val>`) in twips, negative for condensed text. `None`
        /// leaves it as it is.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        letter_spacing_twips: Option<i32>,
        /// East Asian font (`w:rFonts/@w:eastAsia`) where it is not `font`. `None` leaves it as it
        /// is, unless `font` is set, which then names the East Asian font too.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        east_asia_font: Option<String>,
    },
    Inserted {
        id: String,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        author: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        date: Option<String>,
        text: String,
        #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
        font: Option<String>,
        #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
        east_asia_font: Option<String>,
        #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
        font_size_half_pt: Option<u16>,
        #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
        bold: bool,
        #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
        italic: bool,
    },
    Deleted {
        id: String,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        author: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        date: Option<String>,
        text: String,
    },
    Image {
        rel_id: String,
        /// 0-based `<w:drawing>` occurrence index within this paragraph.
        drawing_index: usize,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        part_path: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        name: Option<String>,
        width_emu: u64,
        height_emu: u64,
    },
    Tab,
    LineBreak,
    /// Inline hard page break (`<w:br w:type="page"/>`).
    PageBreak,
    /// Dynamic Word page field (`PAGE`, `NUMPAGES`, `SECTIONPAGES`).
    PageField {
        field: PageFieldKind,
    },
    /// Footnote or endnote reference marker in body text.
    NoteRef {
        note_kind: NoteKind,
        id: i32,
        /// 1-based reference-order display label (e.g. `"1"`, `"i"`).
        display_mark: String,
    },
}

/// Section break kind (`<w:sectPr><w:type w:val="..."/>`).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum SectionBreakType {
    #[default]
    NextPage,
    Continuous,
    OddPage,
    EvenPage,
    NextColumn,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum PageBorderOffset {
    Page,
    #[default]
    Text,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum PageBorderDisplay {
    #[default]
    AllPages,
    FirstPage,
    NotFirstPage,
}

#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum PageBorderZOrder {
    #[default]
    Front,
    Back,
}

/// Document page borders. With all sides omitted, only the border attributes and
/// supplied spacing change. Supplying sides replaces the side set.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(
    feature = "serde",
    derive(serde::Serialize, serde::Deserialize),
    serde(default)
)]
pub struct PageBorders {
    pub offset_from: PageBorderOffset,
    pub display: PageBorderDisplay,
    pub z_order: PageBorderZOrder,
    /// Common distance in points (0..=31). None preserves each side's own spacing.
    pub space_pt: Option<u8>,
    pub top: Option<BorderSpec>,
    pub left: Option<BorderSpec>,
    pub bottom: Option<BorderSpec>,
    pub right: Option<BorderSpec>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum PageVerticalAlign {
    Top,
    Center,
    Both,
    Bottom,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum LineNumberRestart {
    NewPage,
    NewSection,
    Continuous,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(
    feature = "serde",
    derive(serde::Serialize, serde::Deserialize),
    serde(default)
)]
pub struct LineNumbering {
    /// Number every Nth line (1..=100).
    pub count_by: Option<u16>,
    /// First line number (1..=32768), one-based in this API.
    pub start: Option<u16>,
    pub distance_twips: Option<u32>,
    pub restart: Option<LineNumberRestart>,
}

/// Seven-attribute OOXML page margins (`<w:pgMar>`), in twips (`1 pt = 20 twips`, `1 in = 1440 twips`).
///
/// `top_twips` and `bottom_twips` are signed per ECMA-376 (`ST_SignedTwipsMeasure`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct PageMargins {
    pub top_twips: i32,
    pub bottom_twips: i32,
    pub left_twips: u32,
    pub right_twips: u32,
    pub header_twips: u32,
    pub footer_twips: u32,
    pub gutter_twips: u32,
}

impl Default for PageMargins {
    fn default() -> Self {
        Self {
            top_twips: 1440,
            bottom_twips: 1440,
            left_twips: 1440,
            right_twips: 1440,
            header_twips: 720,
            footer_twips: 720,
            gutter_twips: 0,
        }
    }
}

/// Header vs footer story kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum HeaderFooterKind {
    Header,
    Footer,
}

/// Header/footer page slot (`w:type` on `<w:headerReference>` / `<w:footerReference>`).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum HeaderFooterSlot {
    #[default]
    Default,
    First,
    Even,
}

/// Dynamic page-numbering field kind (`PAGE`, `NUMPAGES`, `SECTIONPAGES`).
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum PageFieldKind {
    Page,
    NumPages,
    SectionPages,
}

/// Authoring preset for inserting page numbers into a header or footer.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum PageNumberStyle {
    /// Centered `PAGE` field.
    PlainCenter,
    /// `Page <PAGE> of <NUMPAGES>`.
    PageOfTotal,
}

/// Resolved header or footer part attached to one section.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct HeaderFooterRef {
    pub kind: HeaderFooterKind,
    pub slot: HeaderFooterSlot,
    pub rel_id: String,
    pub part_path: String,
    pub blocks: Vec<BodyBlock>,
    /// Formats keyed by table path within this part.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "std::collections::BTreeMap::is_empty")
    )]
    pub table_formats: std::collections::BTreeMap<String, TableFormat>,
    /// The first text watermark the part draws.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub watermark: Option<WatermarkSpec>,
}

/// Mutation to apply to a section's header or footer slot.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "mode", rename_all = "snake_case"))]
pub enum HeaderFooterAction {
    Set {
        #[cfg_attr(feature = "serde", serde(default))]
        text_runs: Vec<StyledRunInput>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        align: Option<ParagraphAlign>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        page_numbers: Option<PageNumberStyle>,
    },
    /// Clears the slot (writing an explicitly blank part in inheriting sections so prior sections
    /// do not leak through).
    Clear,
    /// Removes the section's reference so it inherits from the previous section.
    Inherit,
}

/// Section line grid, with pitch in twips.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct DocGrid {
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub grid_type: Option<String>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub line_pitch: Option<i32>,
}

/// Parsed `<w:sectPr>` page geometry, numbering, and header/footer references for one section.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SectionSetup {
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub doc_grid: Option<DocGrid>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
    pub split_pg_break_and_para_mark: bool,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
    pub adjust_line_height_in_table: bool,
    #[cfg_attr(feature = "serde", serde(default))]
    pub break_type: SectionBreakType,
    pub width_twips: u32,
    pub height_twips: u32,
    #[cfg_attr(feature = "serde", serde(default))]
    pub landscape: bool,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub paper_code: Option<i32>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub margins: PageMargins,
    #[cfg_attr(feature = "serde", serde(default))]
    pub different_first_page: bool,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub page_num_start: Option<u32>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub page_num_fmt: Option<String>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub header_refs: Vec<HeaderFooterRef>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub footer_refs: Vec<HeaderFooterRef>,
    /// Paragraph path that carries this `<w:sectPr>` for non-final sections (`None` for the final
    /// direct `<w:body><w:sectPr>`).
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub end_para_path: Option<String>,
    /// Text columns (`<w:cols>`); a single column when the section has none.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "SectionColumns::is_default")
    )]
    pub columns: SectionColumns,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub page_borders: Option<PageBorders>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub vertical_align: Option<PageVerticalAlign>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub line_numbering: Option<LineNumbering>,
}

impl Default for SectionSetup {
    fn default() -> Self {
        Self {
            break_type: SectionBreakType::NextPage,
            doc_grid: None,
            split_pg_break_and_para_mark: false,
            adjust_line_height_in_table: false,
            width_twips: 11906,
            height_twips: 16838,
            landscape: false,
            paper_code: None,
            margins: PageMargins::default(),
            different_first_page: false,
            page_num_start: None,
            page_num_fmt: None,
            header_refs: Vec::new(),
            footer_refs: Vec::new(),
            end_para_path: None,
            page_borders: None,
            vertical_align: None,
            line_numbering: None,
            columns: SectionColumns::default(),
        }
    }
}

/// One column of a section with columns of unequal width (<w:col>).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct ColumnSpec {
    pub width_twips: u32,
    /// Gap between this column and the next one.
    pub space_twips: u32,
}

/// Text columns of a section (<w:cols>).
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct SectionColumns {
    pub num: u16,
    /// Whether the columns share the width evenly; cols gives each width when they do not.
    pub equal_width: bool,
    /// Gap between columns of equal width.
    pub space_twips: u32,
    /// Whether a vertical line is drawn between columns.
    pub sep: bool,
    /// The <w:col> children, in order; they only take effect when equal_width is off.
    pub cols: Vec<ColumnSpec>,
}

impl Default for SectionColumns {
    fn default() -> Self {
        Self {
            num: 1,
            equal_width: true,
            space_twips: 720,
            sep: false,
            cols: Vec::new(),
        }
    }
}

impl SectionColumns {
    /// Whether this is the single column a section without <w:cols> has.
    pub fn is_default(&self) -> bool {
        *self == Self::default()
    }

    /// (width, gap after it) of every column across content_width_twips, the page width less
    /// its left and right margins. The last column has no gap, and widths never add up to more
    /// than the content width.
    pub fn effective_column_widths_twips(&self, content_width_twips: u32) -> Vec<(u32, u32)> {
        if self.equal_width || self.cols.is_empty() {
            let n = u32::from(self.num.max(1));
            let gaps = self
                .space_twips
                .saturating_mul(n - 1)
                .min(content_width_twips);
            let gap = gaps.checked_div(n - 1).unwrap_or(0);
            let width = (content_width_twips - gaps) / n;
            return (0..n)
                .map(|i| (width, if i + 1 < n { gap } else { 0 }))
                .collect();
        }
        let count = match usize::from(self.num) {
            0 => self.cols.len(),
            n => n.min(self.cols.len()),
        };
        let mut left = content_width_twips;
        let mut out = Vec::with_capacity(count);
        for (i, col) in self.cols[..count].iter().enumerate() {
            let width = col.width_twips.min(left);
            left -= width;
            let gap = match i + 1 < count {
                true => col.space_twips.min(left),
                false => 0,
            };
            left -= gap;
            out.push((width, gap));
        }
        out
    }
}

/// Which side of a floating drawing text flows past (<wp:wrapSquare wrapText>).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum WrapSide {
    #[default]
    BothSides,
    Left,
    Right,
    Largest,
}

/// How text flows around a floating drawing.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum FloatingWrap {
    /// <wp:wrapNone>: the drawing lies over or behind the text.
    None,
    /// <wp:wrapTopAndBottom>: no text beside the drawing.
    TopAndBottom,
    /// <wp:wrapSquare>: text flows around the bounding box.
    Square { side: WrapSide },
    /// Text flows along the outside of the wrap polygon.
    Tight { side: WrapSide },
    /// Text can also flow inside the wrap polygon.
    Through { side: WrapSide },
    /// Like `None`, with the new text box placed behind the text.
    BehindText,
    /// Another wrap element by its local name, kept as written.
    Other(String),
}

impl Default for FloatingWrap {
    fn default() -> Self {
        Self::Square {
            side: WrapSide::BothSides,
        }
    }
}

/// A floating drawing (<w:drawing><wp:anchor>) of the main part.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct FloatingAnchor {
    /// Path of the anchor, e.g. /body/p[2]/anchor[1].
    pub target: String,
    /// Path of the paragraph that holds it.
    pub anchor_path: String,
    /// 0-based <w:drawing> index in that paragraph as [InlineSegment::Image] and
    /// [DocEdit::ResizeImage] count it; drawings inside <mc:AlternateContent> are not counted.
    pub drawing_index: usize,
    /// Whether the drawing lies behind the text.
    pub behind_doc: bool,
    /// What the horizontal position is relative to: column, margin, page, character, ...
    pub relative_h: String,
    pub pos_h_emu: i64,
    /// left, center, right, inside or outside, when the position is an alignment.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub align_h: Option<String>,
    /// What the vertical position is relative to: paragraph, margin, page, line, ...
    pub relative_v: String,
    pub pos_v_emu: i64,
    /// top, center, bottom, inside or outside, when the position is an alignment.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub align_v: Option<String>,
    pub width_emu: u64,
    pub height_emu: u64,
    /// Distance kept between the drawing and the text around it.
    pub dist_t_emu: u64,
    pub dist_b_emu: u64,
    pub dist_l_emu: u64,
    pub dist_r_emu: u64,
    pub wrap: FloatingWrap,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub image_rel_id: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub image_part_path: Option<String>,
    /// [TextboxItem::target] of the text box this anchor holds.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub textbox_target: Option<String>,
}

/// The markup a text box is read from.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum TextboxBranch {
    /// DrawingML (<wps:txbx>), in <mc:Choice> or on its own.
    Choice,
    /// VML (<v:textbox>), in <mc:Fallback> or in a <w:pict> of its own.
    Fallback,
}

/// A text box of the main part. One that is written twice, in <mc:Choice> and in
/// <mc:Fallback>, is one item.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TextboxItem {
    /// Path of the text box, e.g. /body/p[2]/txbx[1].
    pub target: String,
    /// Path of the paragraph that holds it.
    pub anchor_path: String,
    /// Whether it is written as DrawingML.
    pub has_choice: bool,
    /// Whether it is written as VML.
    pub has_fallback: bool,
    /// The branch paragraphs is read from: the choice when there is one.
    pub active_branch: TextboxBranch,
    /// Visible text of each paragraph.
    pub paragraphs: Vec<String>,
    /// Fill color as 6-hex RGB.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub fill_color: Option<String>,
    /// Outline color as 6-hex RGB.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub border_color: Option<String>,
}

/// One piece of an equation, as [`crate::math`] reads OMML and LaTeX.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum MathNode {
    /// Text: variables, digits, operators and symbols as their Unicode characters.
    Run(String),
    /// A fraction (`<m:f>`).
    Frac {
        num: Vec<MathNode>,
        den: Vec<MathNode>,
    },
    /// A superscript (`<m:sSup>`).
    Sup {
        base: Vec<MathNode>,
        sup: Vec<MathNode>,
    },
    /// A subscript (`<m:sSub>`).
    Sub {
        base: Vec<MathNode>,
        sub: Vec<MathNode>,
    },
    /// A subscript and a superscript on one base (`<m:sSubSup>`).
    SubSup {
        base: Vec<MathNode>,
        sub: Vec<MathNode>,
        sup: Vec<MathNode>,
    },
    /// A root (`<m:rad>`); `degree` is `None` for a square root.
    Sqrt {
        degree: Option<Vec<MathNode>>,
        body: Vec<MathNode>,
    },
    /// An n-ary operator (`<m:nary>`) such as a sum or an integral: `op` is its character, `sub`
    /// and `sup` its limits, `body` what it is applied to.
    Nary {
        op: String,
        sub: Option<Vec<MathNode>>,
        sup: Option<Vec<MathNode>>,
        body: Vec<MathNode>,
    },
    /// Delimiters around `inner` (`<m:d>`); an empty string is a side with no delimiter.
    Delim {
        open: String,
        close: String,
        inner: Vec<MathNode>,
    },
    /// A matrix (`<m:m>`): rows of cells.
    Matrix { rows: Vec<Vec<Vec<MathNode>>> },
    /// The text of an OMML construct outside this set (an accent, a function, a limit).
    Raw(String),
}

/// An equation (`<m:oMath>`) in a paragraph of the body or of a table cell.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct MathEquation {
    /// Path of the equation, e.g. `/body/p[2]/math[1]`; counted from 1 in its paragraph.
    pub target: String,
    /// Path of the paragraph that holds it.
    pub para_path: String,
    /// Its position among the equations of that paragraph, from 0.
    pub index: usize,
    /// Whether it is set on a line of its own (it sits in an `<m:oMathPara>`).
    pub display: bool,
    /// `nodes` as LaTeX.
    pub latex: String,
    pub nodes: Vec<MathNode>,
}

/// A symbol-font character (`<w:sym>`) in a paragraph of the body or of a table cell.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SymbolItem {
    /// Path of the paragraph that holds it.
    pub para_path: String,
    /// Its `w:font`.
    pub font: String,
    /// Its `w:char`, as written.
    pub char_hex: String,
    /// The Unicode character it shows, which the paragraph's text then has in its place;
    /// `None` when [`crate::symbols::map_sym`] has none, and the text leaves it out.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub unicode: Option<char>,
}

/// A DrawingML chart (`<c:chart>` in a `<w:drawing>`) in a paragraph of the body or of a table
/// cell, as its chart part's cached data describes it.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartSummary {
    /// Path of the chart, e.g. `/body/p[2]/chart[1]`; counted from 1 in its paragraph.
    pub target: String,
    /// Path of the paragraph that holds it.
    pub para_path: String,
    /// The plots of its plot area: `bar` (horizontal) or `column` for a bar chart, else the
    /// element name without `Chart` (`line`, `pie`, `ofPie`, `line3D`, `scatter`), several
    /// kinds joined with `+` (`column+line`). Empty when the chart part cannot be read.
    pub chart_type: String,
    /// The chart's own title, never an axis title.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub title: Option<String>,
    /// Extent of the drawing, in EMU.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub width_emu: Option<i64>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub height_emu: Option<i64>,
    /// Cached category labels of the first series that has any (the X values of a scatter or
    /// bubble chart; the innermost level of multi-level categories), each at its point index.
    pub categories: Vec<String>,
    pub series: Vec<ChartSeries>,
    /// The chart part, e.g. `word/charts/chart1.xml`; `None` when the drawing's relationship
    /// does not resolve.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub part_path: Option<String>,
    /// The workbook embedded in the package that the chart part's `<c:externalData>` names, e.g.
    /// `word/embeddings/Microsoft_Excel_Worksheet1.xlsx`; `None` when there is none or it is linked.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub embedded_xlsx_path: Option<String>,
}

/// One series of a [`ChartSummary`].
#[derive(Debug, Clone, PartialEq, Eq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartSeries {
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub name: Option<String>,
    /// Cached values as written (the Y values of a scatter or bubble chart), each at its point
    /// index; an empty string where a point is missing.
    pub values: Vec<String>,
}

/// Data for one existing series in plot order. An omitted name preserves the current one.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartSeriesInput {
    pub name: Option<String>,
    /// Cached values (Y coordinates for scatter charts). Empty strings leave gaps.
    pub values: Vec<String>,
}

/// The 2D chart families [`DocEdit::InsertChart`] writes and [`ChartPlot::kind_2d`] recognizes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum ChartKind {
    /// Horizontal bars.
    Bar,
    /// Vertical bars.
    #[default]
    #[cfg_attr(feature = "serde", serde(rename = "column", alias = "col"))]
    Col,
    Line,
    Area,
    Pie,
    Scatter,
}

impl ChartKind {
    pub const ALL: [Self; 6] = [
        Self::Bar,
        Self::Col,
        Self::Line,
        Self::Area,
        Self::Pie,
        Self::Scatter,
    ];

    /// `bar`, `column`, `line`, `area`, `pie` or `scatter`.
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Bar => "bar",
            Self::Col => "column",
            Self::Line => "line",
            Self::Area => "area",
            Self::Pie => "pie",
            Self::Scatter => "scatter",
        }
    }
}

/// The chart [`DocEdit::InsertChart`] adds.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct InsertChartSpec {
    pub kind: ChartKind,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub title: Option<String>,
    /// At least one.
    pub series: Vec<InsertChartSeries>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub show_legend: bool,
    /// Title of the category axis (the X axis of a scatter chart; the vertical one of a `bar`
    /// chart). A pie chart has no axes.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub x_axis_title: Option<String>,
    /// Title of the value axis.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub y_axis_title: Option<String>,
    /// Show each point's value next to it.
    #[cfg_attr(feature = "serde", serde(default))]
    pub show_data_labels: bool,
    /// Defaults to 6 inches (5486400).
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub width_emu: Option<u64>,
    /// Defaults to 3.5 inches (3200400).
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub height_emu: Option<u64>,
}

/// One series of an [`InsertChartSpec`]. Numbers are decimal text, as in [`ChartSeriesInput`];
/// an empty string leaves a gap.
#[derive(Debug, Clone, PartialEq, Eq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct InsertChartSeries {
    pub name: String,
    /// One label for each value, or none to number the points. Not for a scatter chart.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Vec::is_empty")
    )]
    pub categories: Vec<String>,
    /// Scatter charts only: one X for each value, or none to number the points.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Vec::is_empty")
    )]
    pub x_values: Vec<String>,
    /// The values (Y coordinates of a scatter chart).
    pub values: Vec<String>,
}

/// What it takes to draw or audit a chart, from [`crate::DocxDocument::chart_details`]. Unlike
/// [`ChartSummary`] it names 3D and ChartEx charts as what they are.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartDetails {
    /// [`ChartSummary::target`] of the same chart; `None` for one inside
    /// `<mc:AlternateContent>`, which no edit addresses and [`crate::DocxDocument::charts`] omits.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub target: Option<String>,
    pub para_path: String,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub part_path: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub title: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub width_emu: Option<i64>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub height_emu: Option<i64>,
    /// In drawing order; empty when the chart part cannot be read.
    pub plots: Vec<ChartPlot>,
    /// Title of the category axis (X axis of a scatter chart).
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub x_axis_title: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub y_axis_title: Option<String>,
    /// Legend position as written (`r`, `l`, `t`, `b`, `tr`); `None` without a legend.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub legend: Option<String>,
    /// An Office 2016 chart (`cx:chartSpace`: waterfall, treemap, funnel, ...).
    pub is_chart_ex: bool,
    /// The chart is the choice of an `<mc:AlternateContent>`: a viewer that does not know it
    /// shows only the `<mc:Fallback>`.
    pub is_fallback_only: bool,
}

/// One plot of a [`ChartDetails`]; a combined chart has several.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartPlot {
    /// `bar` (horizontal) or `column` for a 2D bar chart, else the element name without
    /// `Chart` (`line`, `doughnut`, `bar3D`, `line3D`, `pie3D`), or the ChartEx layout id
    /// (`waterfall`).
    pub kind: String,
    /// `clustered`, `stacked`, `percentStacked` or `standard`, when written.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub grouping: Option<String>,
    pub series: Vec<ChartPlotSeries>,
}

impl ChartPlot {
    /// The 2D family of the plot; `None` for 3D, ChartEx and any other kind.
    pub fn kind_2d(&self) -> Option<ChartKind> {
        ChartKind::ALL.into_iter().find(|k| k.as_str() == self.kind)
    }
}

/// One series of a [`ChartPlot`], from the chart part's caches; `None` is a gap.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartPlotSeries {
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub name: Option<String>,
    /// Labels as written; the X values of a scatter chart too.
    pub categories: Vec<String>,
    /// X values of a scatter or bubble chart.
    pub x_values: Vec<Option<f64>>,
    pub values: Vec<Option<f64>>,
    /// Whether the series, or else its plot, shows data labels.
    pub data_labels: bool,
}

/// A picture of the main part or of a header or footer as its drawing describes it, from
/// [`crate::DocxDocument::raw_images`].
#[derive(Debug, Clone, PartialEq, Eq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct RawImage {
    /// Part the drawing is in, e.g. `word/document.xml`.
    pub story: String,
    pub para_path: String,
    /// 0-based drawing in its paragraph, as [`InlineSegment::Image`] counts it.
    pub drawing_index: usize,
    /// The image part; `None` when it is linked or its relationship does not resolve.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub target_path: Option<String>,
    /// `descr` of the drawing exactly as written, never its name; `None` when absent.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub descr: Option<String>,
    /// `<wp:inline>`, not a floating `<wp:anchor>`.
    pub is_inline: bool,
    pub width_emu: u64,
    pub height_emu: u64,
    /// Effective line spacing rule of the paragraph: `auto`, `exact` or `atLeast`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub line_rule: Option<String>,
    /// Effective line spacing: twips under `exact` and `atLeast`, 240ths of a line under `auto`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub line: Option<u32>,
}

/// One `<w:style>` as the styles part links it, from [`crate::DocxDocument::style_graph`].
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct StyleLink {
    pub style_id: String,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub name: Option<String>,
    /// `basedOn` as written, whether or not such a style exists.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub based_on: Option<String>,
    /// `paragraph`, `character`, `table` or `numbering`.
    pub kind: String,
}

/// Footnote vs endnote kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum NoteKind {
    Footnote,
    Endnote,
}

/// A named range in a story. A marker outside a paragraph has no paragraph path.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct BookmarkItem {
    pub id: String,
    pub name: String,
    /// OPC part containing the markers.
    pub story: String,
    pub note_kind: Option<NoteKind>,
    pub note_id: Option<i32>,
    pub start_path: Option<String>,
    pub end_path: Option<String>,
    /// Visible text, with a line feed between paragraphs.
    pub text: String,
    /// Visible characters (Unicode scalars) before the start marker in the paragraph at
    /// `start_path`: text, tabs, line breaks and cached field results, but not inline page
    /// breaks, deleted text or field instructions. `None` outside a paragraph.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub start_char: Option<usize>,
    /// Inline page breaks (`<w:br w:type="page"/>`) before the start marker in that paragraph.
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_zero"))]
    pub page_breaks_before: usize,
}

/// One user footnote or endnote parsed from `word/footnotes.xml` / `word/endnotes.xml`.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct NoteItem {
    pub kind: NoteKind,
    pub id: i32,
    /// 1-based reference-order display label (e.g. `"1"`, `"2"`).
    pub display_mark: String,
    pub text: String,
    pub blocks: Vec<BodyBlock>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub anchor_path: Option<String>,
}

/// Rendering-only resolved table cell style derived from `word/styles.xml` (`tblStylePr` +
/// `tblLook` + `cnfStyle`) merged with direct cell formatting.
///
/// Never copied into editable `StyledRunInput` or emitted as diff edits.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableCellResolvedStyle {
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub cell_margins: Option<CellMargins>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub align: Option<ParagraphAlign>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub spacing: Option<ParagraphSpacing>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub indent: Option<ParagraphIndent>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub before_lines: Option<i32>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub after_lines: Option<i32>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub contextual_spacing: Option<bool>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub snap_to_grid: Option<bool>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub shading: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub borders: Option<CellBorders>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub v_align: Option<CellVAlign>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub bold: Option<bool>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub italic: Option<bool>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub color: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub font: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub font_size_half_pt: Option<u16>,
}

/// Resolved formatting of the paragraph mark, independent of text runs.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ParagraphMarkStyle {
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub font: Option<String>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub east_asia_font: Option<String>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub size_half_pt: Option<u16>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
    pub bold: bool,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
    pub italic: bool,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub color: Option<String>,
}

/// Parsed paragraph with current visible text and inline attribution segments.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ParagraphData {
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub para_mark_style: Option<Box<ParagraphMarkStyle>>,
    /// Space before the paragraph in hundredths of a line.
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub before_lines: Option<i32>,
    /// Space after the paragraph in hundredths of a line.
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub after_lines: Option<i32>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub contextual_spacing: Option<bool>,
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_none"))]
    pub snap_to_grid: Option<bool>,
    pub path: String,
    /// The paragraph's own `w14:paraId` in upper case, an address that edits elsewhere do not
    /// move: `/body/p[@paraId=1A2B3C4D]`. `None` when it has none.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub para_id: Option<String>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub style: Option<String>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub heading_level: Option<u8>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub align: ParagraphAlign,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub spacing: Option<ParagraphSpacing>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub indent: Option<ParagraphIndent>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub list: Option<ListMarker>,
    /// Custom tab stops by position, after the style chain and the paragraph's own `<w:tabs>`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Vec::is_empty")
    )]
    pub tabs: Vec<TabStop>,
    /// Border sides that draw a line, after the style chain and the paragraph's own `<w:pBdr>`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub borders: Option<ParagraphBorders>,
    /// Background fill (`w:pPr/w:shd`, 6-hex RGB) with theme fills and the style chain resolved.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub shading: Option<String>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub page_break_before: bool,
    /// Stays on the page of the paragraph after it (`<w:keepNext/>`), style chain resolved.
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
    pub keep_next: bool,
    /// Never splits across pages (`<w:keepLines/>`), style chain resolved.
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
    pub keep_lines: bool,
    /// Never leaves a single line at a page end or start (`<w:widowControl/>`); on unless the
    /// paragraph, its style chain or the document defaults turn it off.
    #[cfg_attr(
        feature = "serde",
        serde(default = "default_true", skip_serializing_if = "is_true")
    )]
    pub widow_control: bool,
    #[cfg_attr(feature = "serde", serde(default))]
    pub has_revisions: bool,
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
    #[cfg_attr(feature = "serde", serde(default = "default_grid_span"))]
    pub grid_span: u16,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub v_merge: Option<VMerge>,
    /// Cell background fill (`w:shd w:fill`, 6-hex RGB).
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub shading: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub v_align: Option<CellVAlign>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub borders: Option<CellBorders>,
    /// Rendering-only style resolved from table style (`tblLook`/`cnfStyle`) + direct cell props.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub resolved_style: Option<Box<TableCellResolvedStyle>>,
}

#[cfg(feature = "serde")]
fn default_grid_span() -> u16 {
    1
}

/// One `<w:tr>` row in a table.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableRowData {
    pub cells: Vec<TableCellData>,
    /// Leading skipped grid columns (`<w:trPr><w:gridBefore w:val="..."/>`).
    #[cfg_attr(feature = "serde", serde(default))]
    pub grid_before: u16,
    /// Repeating table header row (`<w:trPr><w:tblHeader/>`).
    #[cfg_attr(feature = "serde", serde(default))]
    pub tbl_header: bool,
    /// The row never splits across pages (`<w:trPr><w:cantSplit/>`).
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
    pub cant_split: bool,
    /// The row is a pending tracked deletion (`<w:trPr><w:del/>`).
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
    pub deleted: bool,
}

/// A table's preferred width (`<w:tblW>`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum TableWidth {
    /// Twentieths of a point.
    Dxa(u32),
    /// Fiftieths of a percent of the text width: 5000 is 100%.
    Pct(u32),
}

/// One `<w:tbl>` table.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableData {
    pub path: String,
    pub rows: Vec<TableRowData>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub grid_cols_dxa: Vec<u32>,
    /// Preferred width (`<w:tblW>`); `None` when automatic or absent.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub width: Option<TableWidth>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub style: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub borders: Option<CellBorders>,
}

/// Structural block in `<w:body>` or `<w:tc>`.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "kind", rename_all = "snake_case"))]
#[cfg_attr(
    target_pointer_width = "64",
    expect(
        clippy::large_enum_variant,
        reason = "Keep the public paragraph payload by value"
    )
)]
pub enum BodyBlock {
    Paragraph(ParagraphData),
    Table(TableData),
}

/// Result returned by [`crate::DocxDocument::get`].
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "kind", rename_all = "snake_case"))]
#[cfg_attr(
    target_pointer_width = "64",
    expect(
        clippy::large_enum_variant,
        reason = "Keep the public paragraph payload by value"
    )
)]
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
    /// `<w:pPr><w:rPr><w:ins/></w:rPr></w:pPr>` paragraph-mark insertion.
    ParagraphMarkInsert,
    /// `<w:moveFrom>` moved-out source span.
    MoveFrom,
    /// `<w:moveTo>` moved-in destination span.
    MoveTo,
    /// `<w:rPrChange>` run formatting change.
    RunPropsChange,
    /// `<w:pPrChange>` paragraph formatting change.
    ParagraphPropsChange,
    /// `<w:trPr><w:ins/></w:trPr>` tracked inserted table row.
    TableRowInsert,
    /// `<w:trPr><w:del/></w:trPr>` tracked deleted table row.
    TableRowDelete,
    /// `<w:tblPrChange>` table property change.
    TablePropsChange,
    /// `<w:trPrChange>` table row property change.
    TableRowPropsChange,
    /// `<w:tcPrChange>` table cell property change.
    TableCellPropsChange,
    /// `<w:sectPrChange>` section property change.
    SectionPropsChange,
    /// `<w:tblGridChange>` table grid change.
    TableGridChange,
    /// `<w:tblPrExChange>` change of a row's table property exceptions.
    TablePropsExChange,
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
    /// Parent comment id when this comment is a threaded reply (`commentsExtended.xml`).
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub parent_id: Option<String>,
    /// Resolved state (`w15:done` in `commentsExtended.xml`).
    #[cfg_attr(feature = "serde", serde(default))]
    pub resolved: bool,
    /// Visible document text between `<w:commentRangeStart>` and `<w:commentRangeEnd>`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub quoted_text: Option<String>,
    /// Unicode scalar offset of `<w:commentRangeStart>` in the text of `anchor_path`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub start_char: Option<usize>,
    /// Paragraph that holds `<w:commentRangeEnd>`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub end_path: Option<String>,
    /// Unicode scalar offset of `<w:commentRangeEnd>` in the text of `end_path`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub end_char: Option<usize>,
    /// `w14:paraId` of the comment's last paragraph.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub para_id: Option<String>,
    /// `w16cid:durableId` that `commentsIds.xml` gives the comment.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub durable_id: Option<String>,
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

/// Styled run input used by [`DocEdit`] paragraph mutations.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct StyledRunInput {
    pub text: String,
    #[cfg_attr(feature = "serde", serde(default))]
    pub bold: bool,
    #[cfg_attr(feature = "serde", serde(default))]
    pub italic: bool,
    #[cfg_attr(feature = "serde", serde(default))]
    pub underline: bool,
    #[cfg_attr(feature = "serde", serde(default))]
    pub strike: bool,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub font: Option<String>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub font_size_half_pt: Option<u16>,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub color: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub highlight: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub vert_align: Option<VertAlign>,
    /// External URL or `#bookmark` anchor when emitted as a `<w:hyperlink>`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub hyperlink: Option<String>,
    /// Run background fill (`w:rPr/w:shd`, 6-hex RGB); not the same thing as `highlight`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub shading: Option<String>,
    /// `<w:caps/>`: shown in capitals; the text keeps the characters as typed.
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
    pub caps: bool,
    /// `<w:smallCaps/>`: shown in small capitals; the text keeps the characters as typed.
    #[cfg_attr(feature = "serde", serde(default, skip_serializing_if = "is_false"))]
    pub small_caps: bool,
    /// Character style of the run (`<w:rStyle>`), by `w:styleId`. `None` leaves the run's
    /// character style as it is.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub char_style: Option<String>,
    /// `w:val` of `<w:u>` (`single`, `double`, `dotted`, `dash`, `wave`, `thick`, `words`, ...) of
    /// an underlined run; `none` switches underlining off. `None` with `underline` on keeps the
    /// underline the run has, or writes `single`.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub underline_style: Option<String>,
    /// `<w:dstrike/>`, apart from `strike`: `Some(true)` sets it, `Some(false)` takes it away,
    /// `None` leaves it as it is.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub double_strike: Option<bool>,
    /// Character spacing (`<w:spacing w:val>`) in twips, negative for condensed text. `None`
    /// leaves it as it is.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub letter_spacing_twips: Option<i32>,
    /// East Asian font (`w:rFonts/@w:eastAsia`) where it is not `font`. `None` leaves it as it
    /// is, unless `font` is set, which then names the East Asian font too.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub east_asia_font: Option<String>,
}

/// Direct run formatting of a style. In [`DocEdit::PatchStyleRun`], `None` keeps
/// the existing setting or inheritance and `Some(false)` writes an explicit off.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct StyleRunPatch {
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub bold: Option<bool>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub italic: Option<bool>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub underline: Option<bool>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub strikethrough: Option<bool>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub font: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub east_asia_font: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub font_size_half_pt: Option<u16>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub color: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub highlight: Option<String>,
}

/// Paragraph formatting of a style, for [`DocEdit::UpsertStyle`]; a `None` field is left as the
/// style has it.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct StyleParaProps {
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub align: Option<ParagraphAlign>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub spacing: Option<ParagraphSpacing>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub indent: Option<ParagraphIndent>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub keep_next: Option<bool>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub keep_lines: Option<bool>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub page_break_before: Option<bool>,
    /// Outline level 1..=9 (`<w:outlineLvl>` 0..=8): paragraphs of the style are headings.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub heading_level: Option<u8>,
}

/// What `<w:docDefaults>` of the styles part gives every paragraph and run that sets nothing
/// else; `None` for what it leaves unset.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct DocDefaults {
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub font: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub east_asia_font: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub font_size_half_pt: Option<u16>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub color: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub spacing: Option<ParagraphSpacing>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub align: Option<ParagraphAlign>,
}

/// One structural or content edit in a [`crate::DocxDocument::apply_edits_bytes`] batch.
///
/// Every semantic path (`path`, `after_path`, `table_path`) is resolved against the document
/// state immediately *before* that specific operation executes.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "op", rename_all = "snake_case"))]
pub enum DocEdit {
    /// Change one element of any part's XML. Refused on a protected document.
    RawSet(bitefoundry_opc::RawSet),
    /// Add a part and its relationship, whose id later [`DocEdit::RawSet`]s can write.
    AddPart(bitefoundry_opc::AddPart),
    /// Edit one slot in isolation. An omitted section selects the final section.
    EditHeaderFooter {
        section_index: Option<usize>,
        kind: HeaderFooterKind,
        slot: HeaderFooterSlot,
        edits: Vec<DocEdit>,
    },
    /// Edit an existing user note using note-relative paths.
    EditNoteStory {
        kind: NoteKind,
        id: i32,
        edits: Vec<DocEdit>,
    },
    SetParagraph {
        path: String,
        runs: Vec<StyledRunInput>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        align: Option<ParagraphAlign>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        spacing: Option<ParagraphSpacing>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        indent: Option<ParagraphIndent>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        page_break_before: Option<bool>,
        /// When `true`, `<w:hyperlink>` runs are editable and `StyledRunInput.hyperlink` is emitted.
        /// When `false` (default), existing `<w:hyperlink>` elements stay locked for backwards compatibility.
        #[cfg_attr(feature = "serde", serde(default))]
        edit_hyperlinks: bool,
        /// When `true`, untouched text spans keep their original raw `<w:rPr>` verbatim.
        #[cfg_attr(feature = "serde", serde(default))]
        preserve_base_style: bool,
    },
    /// Mutates paragraph properties without modifying or flattening existing runs.
    SetParagraphProps {
        path: String,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        align: Option<ParagraphAlign>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        spacing: Option<ParagraphSpacing>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        indent: Option<ParagraphIndent>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        page_break_before: Option<bool>,
        /// `<w:keepNext>`, `<w:keepLines>` and `<w:widowControl>`: `true` writes the element,
        /// `false` writes it with `w:val="0"` (which also overrides a style), `None` leaves it.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        keep_next: Option<bool>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        keep_lines: Option<bool>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        widow_control: Option<bool>,
        /// The paragraph's own `<w:tabs>`. A `TabAlign::Clear` stop cancels a stop its style gives.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "PropChange::is_keep")
        )]
        tabs: PropChange<Vec<TabStop>>,
        /// The paragraph's own `<w:pBdr>` sides. A side of style `"none"` cancels one its style gives.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "PropChange::is_keep")
        )]
        borders: PropChange<Box<ParagraphBorders>>,
        /// The paragraph's own `<w:shd>` fill, 6-hex RGB.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "PropChange::is_keep")
        )]
        shading: PropChange<String>,
    },
    /// Assigns, updates, or clears list membership (`<w:numPr>` + `word/numbering.xml`).
    /// Gives a body or table-cell paragraph the paragraph style `style_id` and nothing else: its
    /// runs stay byte for byte. `style_id` is a `w:styleId` of the document, or the name of one
    /// of its styles (`Heading 1`), or a built-in (`Normal`, `Heading1`..`Heading6`, `Title`,
    /// `Subtitle`, `Quote`) that is added to the styles part when the document lacks it. A
    /// direct `<w:outlineLvl>` left on the paragraph is removed, so the style alone decides
    /// whether it is a heading.
    SetParagraphStyle {
        path: String,
        style_id: String,
    },
    SetParagraphList {
        path: String,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        list: Option<ListSpec>,
    },
    InsertParagraphAfter {
        /// `None` inserts at the start of `<w:body>`.
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        after_path: Option<String>,
        runs: Vec<StyledRunInput>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        heading_level: Option<u8>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        align: Option<ParagraphAlign>,
        /// Paragraph style of the new paragraph, resolved as in [`DocEdit::SetParagraphStyle`].
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        style_id: Option<String>,
        /// List membership of the new paragraph, as in [`DocEdit::SetParagraphList`].
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        list: Option<ListSpec>,
    },
    /// Replaces text inside paragraphs, across runs. The new text looks like the text it replaces
    /// (its first character); every other run, bookmark and comment stays as it is. A match is
    /// looked for within one paragraph at a time. The edit is refused when a match to replace
    /// reaches into a field or an inline content control, or lies in a locked one, and when only
    /// part of it is in a hyperlink.
    ReplaceText {
        /// A paragraph, table or cell path; `None` is the whole body (or the edited story).
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        scope_path: Option<String>,
        find: String,
        /// With `regex`, `$1` and `${name}` stand for the groups of the match and `$$` for `$`.
        replace: String,
        #[cfg_attr(feature = "serde", serde(default))]
        regex: bool,
        #[cfg_attr(feature = "serde", serde(default = "default_true"))]
        case_sensitive: bool,
        /// Which match in document order, from 0; one that does not exist is an error. `None`
        /// replaces every match and changes nothing when there is none.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        match_index: Option<usize>,
    },
    /// Formats characters of one paragraph: the matches of `find`, or `start_char..end_char`.
    /// What `style` leaves `None` stays as it is. Refused where [`DocEdit::ReplaceText`] is, except
    /// that it may cross the edge of a hyperlink. `regex`, `case_sensitive` and `match_index` go
    /// with `find` only.
    FormatSpan {
        target: String,
        style: StyleRunPatch,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        find: Option<String>,
        #[cfg_attr(feature = "serde", serde(default))]
        regex: bool,
        #[cfg_attr(feature = "serde", serde(default = "default_true"))]
        case_sensitive: bool,
        /// As in [`DocEdit::ReplaceText`].
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        match_index: Option<usize>,
        /// Offsets into [`ParagraphData::text`] in Unicode scalar values, from 0; the end is
        /// excluded. Both or neither.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        start_char: Option<usize>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        end_char: Option<usize>,
    },
    /// Removes the paragraph. A section break it holds moves to the paragraph right before it;
    /// when no paragraph comes right before it the edit is refused.
    DeleteParagraph {
        path: String,
    },
    /// Removes the whole table at `path` (`/body/tbl[N]`, or a nested table path); a body or cell
    /// it leaves without a paragraph gets an empty one. With tracking on the table stays and each
    /// of its rows becomes a tracked deletion (`<w:trPr><w:del/>`); accepting them removes it.
    DeleteTable {
        path: String,
    },
    InsertTable {
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        after_path: Option<String>,
        rows: usize,
        cols: usize,
    },
    /// Adds a row that looks like the row before it (the first row when it goes first). A cell
    /// above one that continues a vertical merge continues it too. With tracking on the row is a
    /// tracked insertion (`<w:trPr><w:ins/>`) and the cell texts are inserted runs.
    TableAddRow {
        table_path: String,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        at_row: Option<usize>,
        #[cfg_attr(feature = "serde", serde(default))]
        cells: Vec<String>,
    },
    TableDeleteRow {
        table_path: String,
        row: usize,
    },
    /// Adds a grid column before the 1-based grid column `at_col` (after the last one when
    /// `None`). A cell that spans across that place gets wider, a row that skips it
    /// (`<w:gridBefore>` / `<w:gridAfter>`) skips one column more, every other row gets a cell
    /// that looks like its left neighbour. The table keeps its width: all columns share it
    /// evenly. Never recorded as a tracked change; legacy `<w:hMerge>` tables are refused with
    /// [`DocxError::MergedTableUnsupported`].
    TableAddCol {
        table_path: String,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        at_col: Option<usize>,
    },
    /// Deletes the 1-based grid column `col`: a cell that spans it gets narrower, a row that
    /// skips it skips one column less, a cell that is only in it goes, and so does a row left
    /// without cells. Deleting the only column deletes the table. The columns left share the
    /// table's width evenly. Never recorded as a tracked change; legacy `<w:hMerge>` tables are
    /// refused with [`DocxError::MergedTableUnsupported`].
    TableDeleteCol {
        table_path: String,
        col: usize,
    },
    InsertImage {
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        after_path: Option<String>,
        image_bytes: Vec<u8>,
        extension: String,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        width_emu: Option<u64>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        height_emu: Option<u64>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        alt_name: Option<String>,
    },
    /// Inserts a picture before a Unicode scalar offset in the paragraph, or at its end.
    InsertInlineImage {
        path: String,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        at_char: Option<usize>,
        image_bytes: Vec<u8>,
        extension: String,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        width_emu: Option<u64>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        height_emu: Option<u64>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        alt_name: Option<String>,
    },
    /// Replaces the first embedded image in a zero-based drawing, retaining size and crop.
    ReplaceImage {
        path: String,
        drawing_index: usize,
        image_bytes: Vec<u8>,
        extension: String,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        alt_name: Option<String>,
    },
    DeleteImage {
        path: String,
        /// 0-based `<w:drawing>` occurrence index inside `path`.
        drawing_index: usize,
    },
    /// Styles one physical table cell (`w:shd`, `w:vAlign`, `w:tcBorders`, `w:tcMar`,
    /// `w:textDirection`, `w:noWrap`). `margins` sets the sides it names and keeps the others.
    TableStyleCell {
        cell_path: String,
        #[cfg_attr(feature = "serde", serde(default))]
        shading: PropChange<String>,
        #[cfg_attr(feature = "serde", serde(default))]
        v_align: PropChange<CellVAlign>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        borders: Option<Box<CellBorders>>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        margins: Option<PropChange<CellMargins>>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        text_direction: Option<PropChange<TextDirection>>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        no_wrap: Option<bool>,
    },
    /// Merges a rectangular 1-based inclusive grid region `(start_row..=end_row, start_col..=end_col)`.
    TableMergeCells {
        table_path: String,
        start_row: usize,
        start_col: usize,
        end_row: usize,
        end_col: usize,
    },
    /// Splits the merged cell covering 1-based grid coordinate `(row, col)` back into 1x1 cells.
    TableSplitCell {
        table_path: String,
        row: usize,
        col: usize,
    },
    /// Sets the table's preferred width (`<w:tblW>`) and, with `col_widths_dxa` (one width per
    /// grid column), fixed column widths: `<w:tblGrid>`, every cell's `<w:tcW>` and
    /// `<w:tblLayout w:type="fixed"/>`; the table is then as wide as its columns unless `width`
    /// says otherwise.
    SetTableLayout {
        table_path: String,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        width: Option<TableWidth>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        col_widths_dxa: Option<Vec<u32>>,
    },
    /// Sets `<w:cantSplit>` and `<w:tblHeader>` of the 1-based `row`: `true` writes the element,
    /// `false` writes it with `w:val="0"`, `None` leaves it.
    SetTableRowProps {
        table_path: String,
        row: usize,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        cant_split: Option<bool>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        tbl_header: Option<bool>,
        /// `<w:trHeight>`.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        height: Option<PropChange<RowHeight>>,
    },
    /// Sets direct table properties (`<w:tblPr>`); `None` leaves a property as it is. `borders`
    /// and `cell_margins` set the edges and sides they name and keep the others. A table aligns
    /// left, center or right. Not recorded as a tracked change.
    SetTableProps {
        table_path: String,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        tbl_style: Option<PropChange<String>>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        tbl_look: Option<TableLook>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        borders: Option<PropChange<Box<CellBorders>>>,
        /// Background fill, 6-hex RGB.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        shading: Option<PropChange<String>>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        align: Option<PropChange<ParagraphAlign>>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        indent_dxa: Option<PropChange<i32>>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        cell_margins: Option<PropChange<CellMargins>>,
        /// `true` writes `<w:tblLayout w:type="fixed"/>`, `false` `autofit`.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        layout_fixed: Option<bool>,
    },
    AcceptRevision {
        id: String,
    },
    RejectRevision {
        id: String,
    },
    AcceptAllRevisions,
    RejectAllRevisions,
    /// Bookmark a half-open Unicode scalar range. Omitted offsets mean paragraph
    /// start and end. Equal offsets in the same paragraph make a point bookmark.
    AddBookmark {
        name: String,
        start_path: String,
        start_char: Option<usize>,
        end_path: Option<String>,
        end_char: Option<usize>,
    },
    /// Remove just the two markers in the active story.
    DeleteBookmark {
        name: String,
    },
    /// Insert a complex field at a Unicode scalar offset (default paragraph end).
    /// With no cached result the field is marked dirty for the viewer.
    InsertField {
        path: String,
        at_char: Option<usize>,
        instruction: String,
        cached_result: Option<String>,
    },
    /// Anchors a new comment to a half-open Unicode scalar range in accepted text.
    AddComment {
        start_path: String,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        start_char: Option<usize>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        end_path: Option<String>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        end_char: Option<usize>,
        text: String,
    },
    ReplyComment {
        parent_id: String,
        text: String,
    },
    ResolveComment {
        id: String,
        resolved: bool,
    },
    DeleteComment {
        id: String,
    },
    /// Replaces the text of comment `id` (one paragraph per line). Its id, author, thread and
    /// resolved state stay; its date changes only when [`EditOptions::timestamp_utc`] is set.
    EditComment {
        id: String,
        text: String,
    },
    /// Makes the package's core properties exactly these: a `Some` field is written, a `None`
    /// field is removed. Properties this type does not model stay as they are, and a package
    /// without a core properties part gets one.
    SetCoreProperties(CoreProperties),
    /// Turns `<w:trackRevisions/>` of the settings part on or off. On a document under enforced
    /// protection this needs [`EditOptions::force_unprotect`].
    SetTrackRevisions {
        enabled: bool,
    },
    /// Writes a passwordless `<w:documentProtection>` in place of the document's own, or removes
    /// it (`None`). On a document under enforced protection this needs
    /// [`EditOptions::force_unprotect`], and the protection given here is what the output has.
    SetDocumentProtection {
        #[cfg_attr(feature = "serde", serde(default))]
        protection: Option<DocumentProtection>,
    },
    /// Resizes `<wp:extent>` and `<pic:spPr><a:xfrm><a:ext>` of an existing inline drawing.
    ResizeImage {
        path: String,
        /// 0-based `<w:drawing>` occurrence index inside `path`.
        drawing_index: usize,
        width_emu: u64,
        height_emu: u64,
    },
    /// Split after a body paragraph. The new break type starts the following section.
    InsertSectionBreak {
        after_path: String,
        break_type: SectionBreakType,
    },
    /// Merge a non-final section (zero-based) into the following section.
    DeleteSectionBreak {
        section_index: usize,
    },
    /// Change one section (the final one by default) and/or the document-wide background.
    SetPageDecorations {
        #[cfg_attr(feature = "serde", serde(default))]
        section_index: Option<usize>,
        #[cfg_attr(feature = "serde", serde(default))]
        page_borders: PropChange<PageBorders>,
        #[cfg_attr(feature = "serde", serde(default))]
        page_background: PropChange<String>,
        #[cfg_attr(feature = "serde", serde(default))]
        vertical_align: PropChange<PageVerticalAlign>,
        #[cfg_attr(feature = "serde", serde(default))]
        line_numbering: PropChange<LineNumbering>,
    },
    /// Surgically patches page size, margins, title-page, or page numbering on a section.
    SetPageSetup {
        /// 0-based section index; `None` targets the final direct `<w:body><w:sectPr>`.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        section_index: Option<usize>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        width_twips: Option<u32>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        height_twips: Option<u32>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        landscape: Option<bool>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        margin_top_twips: Option<i32>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        margin_bottom_twips: Option<i32>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        margin_left_twips: Option<u32>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        margin_right_twips: Option<u32>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        margin_header_twips: Option<u32>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        margin_footer_twips: Option<u32>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        margin_gutter_twips: Option<u32>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        different_first_page: Option<bool>,
        #[cfg_attr(feature = "serde", serde(default))]
        page_num_start: PropChange<u32>,
        #[cfg_attr(feature = "serde", serde(default))]
        page_num_fmt: PropChange<String>,
    },
    /// Sets, clears, or inherits a section's header or footer slot.
    SetHeaderFooter {
        /// 0-based section index; `None` targets the final direct `<w:body><w:sectPr>`.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        section_index: Option<usize>,
        kind: HeaderFooterKind,
        #[cfg_attr(feature = "serde", serde(default))]
        slot: HeaderFooterSlot,
        action: HeaderFooterAction,
    },
    /// Inserts a footnote or endnote reference in `path` and adds its note body.
    AddNote {
        kind: NoteKind,
        path: String,
        /// 0-based Unicode scalar offset inside `path` (`None` appends at paragraph end).
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        at_char: Option<usize>,
        text: String,
    },
    /// Replaces the text body of an existing footnote or endnote.
    EditNote {
        kind: NoteKind,
        id: i32,
        text: String,
    },
    /// Deletes an existing footnote or endnote and its body reference(s).
    DeleteNote {
        kind: NoteKind,
        id: i32,
    },
    /// Sets the value of a content control. `selector` is the control's path
    /// (`/body/sdt[1]`, `/body/p[2]/sdt[1]`), `id:<w:id>` or `tag:<w:tag>`. A control locked
    /// against content changes is refused. A control bound to custom XML also gets the value
    /// written into its store, whose bound element its XPath has to name with at most a `[1]`
    /// index per step; a store or element that cannot be found refuses the batch.
    SetSdtValue {
        selector: String,
        value: SdtValue,
    },
    /// Deletes a content control, named as for [`DocEdit::SetSdtValue`]. With `keep_content`
    /// what it holds stays in its place; otherwise that goes too. Refused for a control locked
    /// against deletion, one locked against content changes unless its content is kept, one
    /// inside a control locked against content changes, and, without `keep_content`, one
    /// holding a control locked against deletion or a section break, or one around table rows
    /// or cells.
    DeleteSdt {
        selector: String,
        #[cfg_attr(feature = "serde", serde(default))]
        keep_content: bool,
    },
    /// Sets or clears the text watermark of a section's headers, leaving everything else in
    /// them as it is. `None` targets every section.
    SetWatermark {
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        section_index: Option<usize>,
        action: WatermarkAction,
    },
    /// Sets the text columns of a section (`None`: the final one). `num` is 1 to 12; with
    /// `equal_width` off, `cols` gives the width of each of the `num` columns.
    SetSectionColumns {
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        section_index: Option<usize>,
        columns: SectionColumns,
    },
    /// Replaces the text of the text box at `target` (`/body/p[2]/txbx[1]`) with `paragraphs`,
    /// in its DrawingML and its VML copy alike. The new paragraphs take the paragraph and run
    /// formatting of the first one there was; the shape around the text stays as written.
    SetTextboxText {
        target: String,
        paragraphs: Vec<String>,
    },
    /// Appends a floating DrawingML text box to a body or table-cell paragraph.
    InsertTextbox {
        path: String,
        paragraphs: Vec<String>,
        width_emu: u64,
        height_emu: u64,
        /// Horizontal offset from the column, vertical offset from the paragraph.
        x_emu: i64,
        y_emu: i64,
        #[cfg_attr(feature = "serde", serde(default))]
        wrap: FloatingWrap,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        fill_color: Option<String>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        border_color: Option<String>,
    },
    /// Removes the addressed text box, including its paired VML shape if present.
    DeleteTextbox {
        target: String,
    },
    /// Updates the chart at [`ChartSummary::target`]. Categories and series replace the
    /// displayed caches, keeping formulas and the number of series. Word's Edit Data can
    /// refresh these from the original workbook unless you also supply a matching XLSX.
    /// `embedded_xlsx_bytes` replaces the entire embedded workbook independently of the caches.
    UpdateChart {
        target: String,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        title: Option<String>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        categories: Option<Vec<String>>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        series: Option<Vec<ChartSeriesInput>>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        embedded_xlsx_bytes: Option<Vec<u8>>,
    },
    /// Inserts an in-line 2D chart with its data in an embedded workbook. `target` is the path of
    /// a body or cell paragraph, `position` a Unicode scalar offset in it (default: its end).
    /// Refused inside a field and inside a content control locked against content changes.
    InsertChart {
        target: String,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        position: Option<usize>,
        spec: InsertChartSpec,
    },
    /// Removes the drawing at [`ChartSummary::target`] and its unshared chart parts.
    DeleteChart {
        target: String,
    },
    /// Adds an equation, written in the LaTeX subset of [`crate::math`], at the end of the
    /// paragraph at `path`: in line with the text, or with `display` on a line of its own.
    InsertEquation {
        path: String,
        latex: String,
        #[cfg_attr(feature = "serde", serde(default))]
        display: bool,
    },
    /// Replaces the equation at `target` (`/body/p[2]/math[1]`) with `latex`. Everything
    /// around it stays as written.
    SetEquation {
        target: String,
        latex: String,
    },
    /// Removes the equation and its display wrapper if nothing else uses it.
    DeleteEquation {
        target: String,
    },
    /// Adds a paragraph holding an empty table-of-contents field for heading levels
    /// `min_level` to `max_level` (1 to 9); [`crate::DocxDocument::update_toc_bytes`] fills it.
    /// `after_path` is as in [`DocEdit::InsertParagraphAfter`]. A document that already has a
    /// TOC field is refused.
    InsertToc {
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        after_path: Option<String>,
        #[cfg_attr(feature = "serde", serde(default = "default_toc_min"))]
        min_level: u8,
        #[cfg_attr(feature = "serde", serde(default = "default_toc_max"))]
        max_level: u8,
        /// Whether entries link to their headings (`h`).
        #[cfg_attr(feature = "serde", serde(default = "default_true"))]
        use_hyperlinks: bool,
    },
    /// Adds a content control among the runs of a paragraph: the paragraph at `in_paragraph`,
    /// before character `at_char` (`None`: at its end), or else a new paragraph placed by
    /// `after_path` as in [`DocEdit::InsertParagraphAfter`]. `value` is set as
    /// [`DocEdit::SetSdtValue`] would; without one the control shows `placeholder`. The path of
    /// the new control (`/body/p[2]/sdt[1]`) is reported in `created_paths`.
    InsertSdt {
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        after_path: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        in_paragraph: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        at_char: Option<usize>,
        kind: SdtInsertKind,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        alias: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        tag: Option<String>,
        #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
        placeholder: Option<String>,
        #[cfg_attr(feature = "serde", serde(default))]
        lock: SdtLock,
        #[cfg_attr(feature = "serde", serde(default))]
        value: Option<SdtValue>,
    },
    /// Adds the paragraph style `style_id` (a character style with `is_character`) to the styles
    /// part, or changes the one it has: what is `None` stays as the style has it, and so does
    /// every child this edit has no field for. `name` of a new style defaults to its id.
    /// `is_default: Some(true)` makes it the default style of its type and takes that mark off
    /// the style that had it. Of `run_props` the text and hyperlink are ignored; its on/off
    /// fields are written as given. Edits after this one in the batch see the style.
    UpsertStyle {
        style_id: String,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        name: Option<String>,
        #[cfg_attr(feature = "serde", serde(default))]
        is_character: bool,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        based_on: Option<String>,
        /// Style of the paragraph that follows one of this style; paragraph styles only.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        next: Option<String>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        is_default: Option<bool>,
        /// `<w:qFormat/>`: shown in the style gallery.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        quick_format: Option<bool>,
        /// Paragraph styles only.
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        para_props: Option<Box<StyleParaProps>>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        run_props: Option<Box<StyledRunInput>>,
    },
    /// Updates only the supplied run properties of an existing paragraph or character style.
    PatchStyleRun {
        style_id: String,
        #[cfg_attr(feature = "serde", serde(default))]
        is_character: bool,
        props: Box<StyleRunPatch>,
    },
    /// Sets document defaults (`<w:docDefaults>`, the first child of the styles part): what is
    /// `None` stays as it is. `font` names the Latin font and `east_asia_font` the East Asian
    /// one, each in place of the theme font of its script.
    SetDocDefaults {
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        font: Option<String>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        east_asia_font: Option<String>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        font_size_half_pt: Option<u16>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        color: Option<String>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        spacing: Option<ParagraphSpacing>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        align: Option<ParagraphAlign>,
    },
}

#[cfg(feature = "serde")]
fn default_toc_min() -> u8 {
    1
}

#[cfg(feature = "serde")]
fn default_toc_max() -> u8 {
    3
}

#[cfg(feature = "serde")]
fn default_true() -> bool {
    true
}

/// The kind of content control [`DocEdit::InsertSdt`] makes.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(tag = "kind", rename_all = "snake_case"))]
pub enum SdtInsertKind {
    Checkbox,
    /// A drop-down list, or with `combo_box` a combo box, which also takes text not on its list.
    Dropdown {
        #[cfg_attr(feature = "serde", serde(default))]
        options: Vec<SdtOption>,
        #[cfg_attr(feature = "serde", serde(default))]
        combo_box: bool,
    },
    /// `format` is the `<w:dateFormat>` picture; `yyyy-MM-dd` without one.
    Date {
        #[cfg_attr(feature = "serde", serde(default))]
        format: Option<String>,
    },
    PlainText,
    RichText,
}

/// What kind of content control a `<w:sdt>` is, with the state that kind keeps.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum SdtKind {
    /// `<w14:checkbox>`, with the characters it shows when checked and when not.
    Checkbox {
        checked: bool,
        checked_char: String,
        unchecked_char: String,
    },
    /// `<w:dropDownList>` or `<w:comboBox>`.
    Dropdown {
        options: Vec<SdtOption>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        selected_value: Option<String>,
    },
    /// `<w:date>`, with its `w:fullDate` and its `<w:dateFormat>` picture.
    Date {
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        full_date: Option<String>,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        format: Option<String>,
    },
    PlainText,
    RichText,
    /// Any other kind, by the name of its `<w:sdtPr>` element (`picture`, `docPartObj`, ...).
    Other(String),
}

/// One `<w:listItem>` of a drop-down list or combo box.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SdtOption {
    pub display_text: String,
    pub value: String,
}

/// `<w:lock>` of a content control.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum SdtLock {
    #[default]
    Unlocked,
    /// The content cannot be changed.
    ContentLocked,
    /// The control cannot be deleted; its content can be changed.
    SdtLocked,
    /// Neither.
    SdtContentLocked,
}

/// A content control (`<w:sdt>`) of the main part.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SdtControl {
    /// The control's own path: `/body/sdt[1]`, `/body/p[2]/sdt[1]`,
    /// `/body/tbl[1]/tr[1]/tc[1]/sdt[1]`. Controls are counted apart from paragraphs and tables;
    /// the paragraphs and tables a block-level control holds keep their own paths.
    pub target: String,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub id: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub tag: Option<String>,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub alias: Option<String>,
    pub kind: SdtKind,
    /// The text the control shows now.
    pub text: String,
    #[cfg_attr(feature = "serde", serde(default))]
    pub lock: SdtLock,
    /// `<w:showingPlcHdr/>`: the text is the prompt, not a value.
    #[cfg_attr(feature = "serde", serde(default))]
    pub showing_placeholder: bool,
    /// `<w:dataBinding>`: the value lives in a custom XML part.
    #[cfg_attr(feature = "serde", serde(default))]
    pub data_bound: bool,
    /// 0-based index of the section the control is in.
    #[cfg_attr(feature = "serde", serde(default))]
    pub section_index: usize,
}

/// The value [`DocEdit::SetSdtValue`] gives a content control.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum SdtValue {
    Checkbox(bool),
    /// A list item, by its value or its display text; a combo box also takes other text.
    Dropdown(String),
    /// `full_date` is `YYYY-MM-DD` or `YYYY-MM-DDTHH:MM:SSZ`; without `display_text` the
    /// control shows the date in its own `<w:dateFormat>`.
    Date {
        full_date: String,
        #[cfg_attr(
            feature = "serde",
            serde(default, skip_serializing_if = "Option::is_none")
        )]
        display_text: Option<String>,
    },
    Text(String),
}

/// A text watermark behind the pages of a section.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct WatermarkSpec {
    pub text: String,
    /// `None` writes Malgun Gothic for Korean text and Calibri otherwise.
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub font: Option<String>,
    /// 6 hex digits; `None` writes `C0C0C0`.
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub color: Option<String>,
    /// Across the page from bottom left to top right, instead of level.
    pub diagonal: bool,
    pub semitransparent: bool,
}

impl Default for WatermarkSpec {
    fn default() -> Self {
        Self {
            text: String::new(),
            font: None,
            color: None,
            diagonal: true,
            semitransparent: true,
        }
    }
}

/// What [`DocEdit::SetWatermark`] does to a section's watermark.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(rename_all = "snake_case"))]
pub enum WatermarkAction {
    Set(WatermarkSpec),
    Clear,
}

/// Options controlling tracked-change attribution and signature handling during edits.
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
#[cfg_attr(feature = "serde", serde(default))]
pub struct EditOptions {
    pub author: String,
    #[cfg_attr(feature = "serde", serde(skip_serializing_if = "Option::is_none"))]
    pub timestamp_utc: Option<String>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub strip_signatures: bool,
    /// When `true`, record all paragraph edits/inserts/deletes as OOXML Track Changes
    /// (`<w:ins>`/`<w:del>`), even on paragraphs that had no prior revisions.
    #[cfg_attr(feature = "serde", serde(default))]
    pub track_all_changes: bool,
    /// When `true`, edits ignore the document's `<w:documentProtection>` and the output has it
    /// removed, unless the batch holds a [`DocEdit::SetDocumentProtection`]. Independent of `strip_signatures`: a signed document is still refused without it.
    #[cfg_attr(feature = "serde", serde(default))]
    pub force_unprotect: bool,
}

impl Default for EditOptions {
    fn default() -> Self {
        Self {
            author: "user".to_string(),
            timestamp_utc: None,
            strip_signatures: false,
            track_all_changes: false,
            force_unprotect: false,
        }
    }
}

/// Summary returned by [`crate::DocxDocument::apply_edits_bytes`] and `apply_edits_save`.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct EditOutcome {
    pub applied: usize,
    pub tracked_revisions_added: usize,
    pub signature_stripped: bool,
    pub created_paths: Vec<String>,
    /// The paragraphs edits inserted, in the order of the edits, as `/body/p[@paraId=1A2B3C4D]`
    /// (`/hdr/p[...]` and so on in a story). Unlike `created_paths` these stay right when a later
    /// edit moves the paragraph. The
    /// paragraphs in the cells a table edit adds get no id.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Vec::is_empty")
    )]
    pub created_para_id_paths: Vec<String>,
    /// Count of unsupported body revisions remaining after each bulk accept or reject, summed
    /// across the batch. Examples include `w:cellIns`, `w:cellDel`, `w:cellMerge` and `w:numberingChange`.
    #[cfg_attr(feature = "serde", serde(default))]
    pub skipped_revisions: usize,
    /// What each [`DocEdit::AddPart`] created, in the order of the edits, as long as no later edit
    /// deleted it again.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Vec::is_empty")
    )]
    pub added_parts: Vec<bitefoundry_opc::AddedPart>,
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
    MergedTableUnsupported {
        path: String,
        detail: String,
    },
    InvalidImage(String),
    InvalidEdit(String),
    /// The document's enforced `<w:documentProtection>` does not allow the requested change.
    ProtectedDocument {
        kind: ProtectionKind,
        detail: String,
    },
    Xml {
        part: String,
        message: String,
    },
    /// The document holds something this library cannot change correctly.
    Unsupported(String),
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
            Self::MergedTableUnsupported { path, detail } => {
                write!(f, "{path}: merged table operation not supported ({detail})")
            }
            Self::InvalidImage(msg) => write!(f, "invalid image: {msg}"),
            Self::InvalidEdit(msg) => write!(f, "invalid edit: {msg}"),
            Self::ProtectedDocument { kind, detail } => {
                let restriction = match kind {
                    ProtectionKind::None => "formatting restricted",
                    ProtectionKind::ReadOnly => "read-only",
                    ProtectionKind::Comments => "comments only",
                    ProtectionKind::TrackedChanges => "tracked changes only",
                    ProtectionKind::Forms => "form fields only",
                };
                write!(
                    f,
                    "document is protected ({restriction}): {detail}; nothing written. To edit anyway, remove the protection explicitly with --force-unprotect (force_unprotect: true)"
                )
            }
            Self::Xml { part, message } => write!(f, "{part}: {message}"),
            Self::Unsupported(msg) => write!(f, "unsupported: {msg}; nothing written"),
        }
    }
}

impl std::error::Error for DocxError {}

impl From<OpcError> for DocxError {
    fn from(e: OpcError) -> Self {
        Self::Opc(e)
    }
}
