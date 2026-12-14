//! Public deck model. Positions and distances are EMU unless otherwise named.
//! Percentage values use DrawingML units (100000 = 100%).
pub use bitefoundry_opc::CoreProperties;
use std::{collections::BTreeMap, fmt};

pub type Result<T> = std::result::Result<T, PptxError>;
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum PptxError {
    Opc(String),
    InvalidPptx(String),
    NotFound(String),
    Unsupported(String),
    SignedOriginalOverwrite,
    MacroLossRequiresConsent,
    Protected,
    ChartExternalData(String),
}
impl From<bitefoundry_opc::OpcError> for PptxError {
    fn from(err: bitefoundry_opc::OpcError) -> Self {
        Self::Opc(err.to_string())
    }
}
impl fmt::Display for PptxError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Opc(s) => f.write_str(s),
            Self::InvalidPptx(s) => write!(f, "invalid presentation: {s}"),
            Self::NotFound(s) => write!(f, "not found: {s}"),
            Self::Unsupported(s) => write!(f, "unsupported: {s}"),
            Self::SignedOriginalOverwrite => {
                f.write_str("save the unsigned copy to a different file")
            }
            Self::MacroLossRequiresConsent => {
                f.write_str("save as .pptm or explicitly strip macros")
            }
            Self::Protected => f.write_str("presentation is protected against editing"),
            Self::ChartExternalData(s) => write!(f, "chart external data: {s}"),
        }
    }
}
impl std::error::Error for PptxError {}

#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct PresentationSummary {
    pub slide_size: SlideSize,
    pub notes_size: SlideSize,
    pub slide_count: usize,
    pub master_count: usize,
    pub layout_count: usize,
    pub notes_master_parts: Vec<String>,
    pub protection: Option<ModifyProtectionInfo>,
    pub digitally_signed: bool,
    pub has_vba_macros: bool,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SlideSize {
    pub cx_emu: i64,
    pub cy_emu: i64,
    pub kind: Option<String>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SlideInfo {
    pub slide_id: u32,
    pub rel_id: String,
    pub part_path: String,
    /// Zero-based presentation order. Edits use the stable slide_id.
    pub index: usize,
    pub hidden: bool,
    pub layout_part: Option<String>,
    pub layout_name: Option<String>,
    pub notes_part: Option<String>,
    pub section: Option<String>,
    pub title: Option<String>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SectionInfo {
    pub id: String,
    pub name: String,
    pub slide_ids: Vec<u32>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CustomShowInfo {
    pub id: u32,
    pub name: String,
    pub slide_rel_ids: Vec<String>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct MasterInfo {
    pub id: u32,
    pub rel_id: String,
    pub part_path: String,
    pub name: Option<String>,
    pub theme_part: Option<String>,
    pub layout_parts: Vec<String>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct LayoutInfo {
    pub id: u32,
    pub rel_id: String,
    pub part_path: String,
    pub master_part: String,
    pub name: Option<String>,
    pub kind: Option<String>,
    pub placeholders: Vec<PlaceholderInfo>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ModifyProtectionInfo {
    pub attributes: BTreeMap<String, String>,
    pub xml_span: XmlSpan,
}
#[derive(Debug, Clone, PartialEq, Default, Copy, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct Transform2D {
    pub off_x: i64,
    pub off_y: i64,
    pub ext_cx: i64,
    pub ext_cy: i64,
    pub rot_60k: i32,
    pub flip_h: bool,
    pub flip_v: bool,
}
#[derive(Debug, Clone, PartialEq, Default, Copy, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct GroupChildFrame {
    pub ch_off_x: i64,
    pub ch_off_y: i64,
    pub ch_ext_cx: i64,
    pub ch_ext_cy: i64,
}
#[derive(Debug, Clone, PartialEq, Default, Copy, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct XmlSpan {
    pub start: usize,
    pub end: usize,
}
#[derive(Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct PlaceholderRef {
    pub kind: String,
    pub idx: Option<u32>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct PlaceholderInfo {
    pub shape_id: u32,
    pub part_path: String,
    pub xml_span: XmlSpan,
    pub placeholder: PlaceholderRef,
    pub raw_xfrm: Option<Transform2D>,
    pub effective_xfrm: Option<Transform2D>,
    pub layout: Option<PlaceholderRef>,
    pub master: Option<PlaceholderRef>,
    pub styles: TextStyleCascade,
}
#[derive(Debug, Clone, PartialEq, Default, Copy, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct RgbaColor {
    pub r: u8,
    pub g: u8,
    pub b: u8,
    pub a: u8,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ColorTransform {
    LumMod(i32),
    LumOff(i32),
    Tint(i32),
    Shade(i32),
    SatMod(i32),
    SatOff(i32),
    Alpha(i32),
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ColorSpec {
    Srgb([u8; 3], Vec<ColorTransform>),
    Scheme(String, Vec<ColorTransform>),
    Sys(String, Option<[u8; 3]>, Vec<ColorTransform>),
    Preset(String, Vec<ColorTransform>),
    Hsl(i32, i32, i32, Vec<ColorTransform>),
    ScRgb(i32, i32, i32, Vec<ColorTransform>),
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum FillSpec {
    None,
    Solid(ColorSpec),
    Gradient {
        stops: Vec<(i32, ColorSpec)>,
        angle_60k: Option<i32>,
        path: Option<String>,
    },
    Blip {
        rel_id: String,
        crop: Option<CropRect>,
    },
    Pattern {
        preset: String,
        fg: Option<ColorSpec>,
        bg: Option<ColorSpec>,
    },
    #[default]
    Inherit,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct LineSpec {
    pub width_emu: Option<i64>,
    pub fill: FillSpec,
    pub dash: Option<String>,
    pub cap: Option<String>,
    pub head: Option<LineEndSpec>,
    pub tail: Option<LineEndSpec>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct LineEndSpec {
    pub kind: String,
    pub width: Option<String>,
    pub length: Option<String>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ShadowSpec {
    pub color: ColorSpec,
    pub blur_emu: i64,
    pub distance_emu: i64,
    pub direction_60k: i32,
}
#[derive(Debug, Clone, PartialEq, Default, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CropRect {
    pub left: i32,
    pub top: i32,
    pub right: i32,
    pub bottom: i32,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ShapeGeom {
    Preset {
        name: String,
        av_lst: Vec<(String, String)>,
    },
    Custom {
        paths: Vec<String>,
    },
}

#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum AutofitMode {
    None,
    Normal {
        font_scale_pct: i32,
        ln_spc_reduction_pct: i32,
    },
    Shape,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum TextAnchor {
    Top,
    Center,
    Bottom,
    Justified,
    Distributed,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TextBodyProps {
    pub left_inset: Option<i64>,
    pub right_inset: Option<i64>,
    pub top_inset: Option<i64>,
    pub bottom_inset: Option<i64>,
    pub anchor: Option<TextAnchor>,
    pub wrap: Option<bool>,
    pub autofit: Option<AutofitMode>,
    pub vertical: Option<String>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum BulletSpec {
    None,
    Char(String),
    AutoNum { scheme: String, start_at: u32 },
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum TextAlign {
    Left,
    Center,
    Right,
    Justified,
    Distributed,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum TextSpacing {
    Points(i32),
    Percent(i32),
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TextStyle {
    pub align: Option<TextAlign>,
    pub bullet: Option<BulletSpec>,
    pub bullet_font: Option<String>,
    pub margin_left: Option<i64>,
    pub indent: Option<i64>,
    pub line_spacing: Option<TextSpacing>,
    pub space_before: Option<TextSpacing>,
    pub space_after: Option<TextSpacing>,
    pub size_100pt: Option<u32>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<String>,
    pub strike: Option<String>,
    pub latin: Option<String>,
    pub ea: Option<String>,
    pub cs: Option<String>,
    pub lang: Option<String>,
    pub fill: Option<FillSpec>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TextStyleCascade {
    pub levels: [TextStyle; 9],
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TextBody {
    pub props: TextBodyProps,
    pub paragraphs: Vec<TextParagraph>,
    pub xml_span: Option<XmlSpan>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TextParagraph {
    pub level: u8,
    pub style: TextStyle,
    pub runs: Vec<TextRun>,
    pub xml_span: Option<XmlSpan>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TextRun {
    pub text: String,
    pub style: TextStyle,
    pub hyperlink: Option<HyperlinkAction>,
    pub line_break: bool,
    pub field_type: Option<String>,
    pub xml_span: Option<XmlSpan>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum HyperlinkAction {
    External(String),
    SlideJump {
        rel_id: String,
        target_slide_id: u32,
    },
    Builtin(String),
}

#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct MasterLayoutShape {
    pub owner_part: String,
    pub shape: ShapeNode,
}

#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ShapeNode {
    pub id: u32,
    pub name: String,
    pub alt_title: Option<String>,
    pub alt_desc: Option<String>,
    pub placeholder: Option<PlaceholderRef>,
    pub raw_xfrm: Option<Transform2D>,
    pub effective_xfrm: Option<Transform2D>,
    pub xml_span: XmlSpan,
    pub kind: ShapeKind,
}
pub type Connection = (u32, u32);
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ShapeKind {
    Shape {
        geom: Option<ShapeGeom>,
        fill: FillSpec,
        line: Option<Box<LineSpec>>,
        shadow: Option<ShadowSpec>,
        text: Option<Box<TextBody>>,
    },
    Picture {
        rel_id: String,
        part_path: String,
        svg_part_path: Option<String>,
        crop: Option<CropRect>,
        geom: Option<ShapeGeom>,
        line: Option<Box<LineSpec>>,
    },
    Connector {
        geom: Option<ShapeGeom>,
        line: Option<Box<LineSpec>>,
        start_cxn: Option<Connection>,
        end_cxn: Option<Connection>,
    },
    Group {
        child_frame: GroupChildFrame,
        children: Vec<ShapeNode>,
    },
    GraphicFrame(GraphicFrameKind),
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum GraphicFrameKind {
    Table(TableData),
    Chart(ChartSummary),
    SmartArt {
        rel_ids: Vec<String>,
        fallback_drawing: Option<String>,
    },
    Ole {
        prog_id: String,
    },
    Unknown {
        uri: String,
    },
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableData {
    pub rows: Vec<TableRow>,
    pub cols_emu: Vec<i64>,
    pub style_id: Option<String>,
    pub band_row: bool,
    pub band_col: bool,
    pub first_row: bool,
    pub first_col: bool,
    pub last_row: bool,
    pub last_col: bool,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableRow {
    pub height_emu: i64,
    pub cells: Vec<TableCell>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TableCell {
    pub grid_span: u32,
    pub row_span: u32,
    pub h_merge: bool,
    pub v_merge: bool,
    pub text: TextBody,
    pub fill: FillSpec,
    pub borders: BTreeMap<String, LineSpec>,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ChartKind {
    Col,
    Bar,
    Line,
    Area,
    Pie,
    Doughnut,
    Scatter,
    Unsupported,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ChartGrouping {
    Standard,
    Clustered,
    Stacked,
    PercentStacked,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartSeriesData {
    pub name: String,
    pub categories: Vec<String>,
    pub values: Vec<Option<f64>>,
    pub x_values: Vec<Option<f64>>,
    pub color: Option<ColorSpec>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartSummary {
    pub shape_id: u32,
    pub rel_id: String,
    pub part_path: String,
    pub kind: ChartKind,
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Option::is_none")
    )]
    pub raw_family: Option<String>,
    pub grouping: Option<ChartGrouping>,
    pub title: Option<String>,
    pub series: Vec<ChartSeriesData>,
    pub workbook_part: Option<String>,
    pub external_data: bool,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartEditPayload {
    pub kind: Option<ChartKind>,
    pub grouping: Option<ChartGrouping>,
    pub title: Option<String>,
    pub style: Option<u32>,
    /// Omit for title or style only.
    pub series: Option<Vec<ChartSeriesData>>,
    pub workbook_bytes: Option<Vec<u8>>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct NotesData {
    pub part_path: String,
    pub body: TextBody,
    pub master_part: Option<String>,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum CommentFormat {
    Legacy,
    Modern365,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum CommentAnchor {
    Slide,
    Shape(u32),
    TextRange { shape_id: u32, start: u32, end: u32 },
    Pos(i64, i64),
    Unknown,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CommentEntry {
    pub id: String,
    pub format: CommentFormat,
    pub author_id: String,
    pub author: String,
    pub created: Option<String>,
    pub text: String,
    pub anchor: CommentAnchor,
    pub resolved: Option<bool>,
    pub replies: Vec<CommentEntry>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TransitionSpec {
    pub kind: String,
    pub direction: Option<String>,
    pub speed: Option<String>,
    pub duration_ms: Option<u32>,
    pub advance_ms: Option<u32>,
    pub advance_on_click: Option<bool>,
}
#[derive(Debug, Clone, PartialEq, Default, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct EditOptions {
    pub strip_signatures: bool,
    pub strip_macros: bool,
    pub force_unprotect: bool,
}

#[cfg(feature = "serde")]
#[derive(serde::Serialize, serde::Deserialize)]
#[serde(remote = "CoreProperties")]
struct CoreFields {
    title: Option<String>,
    subject: Option<String>,
    creator: Option<String>,
    keywords: Option<String>,
    description: Option<String>,
    last_modified_by: Option<String>,
    revision: Option<String>,
    created: Option<String>,
    modified: Option<String>,
    category: Option<String>,
    content_status: Option<String>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum PptxEdit {
    SetCoreProperties(#[cfg_attr(feature = "serde", serde(with = "CoreFields"))] CoreProperties),
    AddSlide {
        index: usize,
        layout_part: String,
    },
    DuplicateSlide {
        slide_id: u32,
        index: usize,
    },
    DeleteSlide {
        slide_id: u32,
    },
    ReorderSlide {
        slide_id: u32,
        index: usize,
    },
    SetSlideHidden {
        slide_id: u32,
        hidden: bool,
    },
    SetSlideBackground {
        slide_id: u32,
        fill: FillSpec,
    },
    SetSlideLayout {
        slide_id: u32,
        layout_part: String,
    },
    SetTransition {
        slide_id: u32,
        transition: Option<TransitionSpec>,
    },
    AddShape {
        slide_id: u32,
        shape: Box<ShapeNode>,
    },
    UpdateShape {
        slide_id: u32,
        shape: Box<ShapeNode>,
    },
    MoveResizeRotateShape {
        slide_id: u32,
        shape_id: u32,
        xfrm: Transform2D,
    },
    ReorderShapeZ {
        slide_id: u32,
        shape_id: u32,
        index: usize,
    },
    DeleteShape {
        slide_id: u32,
        shape_id: u32,
    },
    GroupShapes {
        slide_id: u32,
        shape_ids: Vec<u32>,
    },
    UngroupShapes {
        slide_id: u32,
        shape_id: u32,
    },
    SetText {
        slide_id: u32,
        shape_id: u32,
        text: TextBody,
    },
    SetTable {
        slide_id: u32,
        shape_id: Option<u32>,
        xfrm: Option<Transform2D>,
        table: TableData,
    },
    UpsertChart {
        slide_id: u32,
        shape_id: Option<u32>,
        xfrm: Option<Transform2D>,
        payload: ChartEditPayload,
    },
    DeleteChart {
        slide_id: u32,
        shape_id: u32,
    },
    AddPicture {
        slide_id: u32,
        bytes: Vec<u8>,
        xfrm: Transform2D,
        alt_desc: Option<String>,
    },
    UpdatePicture {
        slide_id: u32,
        shape_id: u32,
        bytes: Option<Vec<u8>>,
        crop: Option<CropRect>,
    },
    AddConnector {
        slide_id: u32,
        shape: Box<ShapeNode>,
    },
    UpdateConnector {
        slide_id: u32,
        shape: Box<ShapeNode>,
    },
    SetNotes {
        slide_id: u32,
        body: TextBody,
    },
    ClearNotes {
        slide_id: u32,
    },
    AddComment {
        slide_id: u32,
        author: String,
        text: String,
        anchor: CommentAnchor,
    },
    ReplyComment {
        slide_id: u32,
        id: String,
        author: String,
        text: String,
    },
    ResolveComment {
        slide_id: u32,
        id: String,
        resolved: bool,
    },
    DeleteComment {
        slide_id: u32,
        id: String,
    },
    SetHyperlink {
        slide_id: u32,
        shape_id: u32,
        paragraph: usize,
        run: usize,
        action: Option<HyperlinkAction>,
    },
    UpsertSection(SectionInfo),
    DeleteSection {
        id: String,
    },
    ApplyTheme {
        master_part: String,
        theme_xml: String,
    },
    ReplaceText {
        find: String,
        replace: String,
    },
    FillTemplate {
        values: BTreeMap<String, String>,
    },
    Sanitize {
        doc_props: bool,
        thumbnail: bool,
        comments: bool,
        notes: bool,
        hidden_slides: bool,
    },
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct PartDelta {
    pub part: String,
    pub before: Option<Vec<u8>>,
    pub after: Option<Vec<u8>>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct EditReplay {
    pub deltas: Vec<PartDelta>,
    pub notes: Vec<String>,
}
