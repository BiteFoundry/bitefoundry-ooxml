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
    Hue(i32),
    HueMod(i32),
    HueOff(i32),
    AlphaMod(i32),
    AlphaOff(i32),
    Red(i32),
    RedMod(i32),
    RedOff(i32),
    Green(i32),
    GreenMod(i32),
    GreenOff(i32),
    Blue(i32),
    BlueMod(i32),
    BlueOff(i32),
    Comp,
    Inv,
    Gray,
    Gamma,
    InvGamma,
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
    /// `a:grpFill`: use the parent group's fill.
    Group,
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
    pub join: Option<LineJoin>,
    pub compound: Option<LineCompound>,
    pub align: Option<LineAlign>,
    /// `a:custDash` dash and space lengths, in 1000ths of a percent of the width.
    #[cfg_attr(feature = "serde", serde(default))]
    pub cust_dash: Vec<(u32, u32)>,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum LineJoin {
    Round,
    Bevel,
    /// Miter limit in 1000ths of a percent.
    Miter(Option<i32>),
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum LineCompound {
    Single,
    Double,
    ThickThin,
    ThinThick,
    Triple,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum LineAlign {
    Center,
    Inset,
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
/// `a:effectLst`. Shadows keep [ShadowSpec]; unmodeled effects stay in the XML.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct EffectSpec {
    pub outer_shadow: Option<ShadowSpec>,
    pub inner_shadow: Option<ShadowSpec>,
    pub glow: Option<GlowSpec>,
    pub soft_edge_emu: Option<i64>,
    pub reflection: Option<ReflectionSpec>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct GlowSpec {
    pub color: ColorSpec,
    pub radius_emu: i64,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ReflectionSpec {
    pub blur_emu: i64,
    pub distance_emu: i64,
    pub direction_60k: i32,
    /// Start and end opacity in 1000ths of a percent.
    pub start_alpha: Option<i32>,
    pub end_alpha: Option<i32>,
    /// End position in 1000ths of a percent.
    pub end_pos: Option<i32>,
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
        av_lst: Vec<GeomGuide>,
        gd_lst: Vec<GeomGuide>,
        text_rect: Option<CustomTextRect>,
        paths: Vec<CustomPath>,
    },
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct GeomGuide {
    pub name: String,
    pub fmla: String,
}
/// `a:rect` edges, each a guide name or a coordinate.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CustomTextRect {
    pub l: String,
    pub t: String,
    pub r: String,
    pub b: String,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CustomPath {
    pub w: Option<i64>,
    pub h: Option<i64>,
    /// `fill` mode: none, norm, lighten, lightenLess, darken or darkenLess.
    pub fill: Option<String>,
    pub stroke: Option<bool>,
    /// The path commands (`a:moveTo`, `a:lnTo`, ...) as source XML, prefixed `a:`.
    pub xml_cmds: String,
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
    pub num_col: Option<u32>,
    pub spc_col_emu: Option<i64>,
    pub rot_60k: Option<i32>,
    pub upright: Option<bool>,
    pub anchor_ctr: Option<bool>,
    /// `a:prstTxWarp` preset, e.g. textArchUp.
    pub wordart_warp: Option<String>,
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
    pub mar_r_emu: Option<i64>,
    pub rtl: Option<bool>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub tab_stops: Vec<TabStop>,
    pub bu_clr: Option<ColorSpec>,
    /// Bullet size relative to the text, in 1000ths of a percent.
    pub bu_sz_pct: Option<i32>,
    /// Bullet size in 100ths of a point.
    pub bu_sz_pts: Option<i32>,
    /// Image part of an `a:buBlip` bullet.
    pub bu_blip_part: Option<String>,
    /// Superscript or subscript offset in 1000ths of a percent.
    pub baseline_pct: Option<i32>,
    pub cap: Option<TextCap>,
    pub spc_100pt: Option<i32>,
    pub kern_100pt: Option<i32>,
    pub highlight: Option<ColorSpec>,
    pub outline: Option<Box<LineSpec>>,
    pub effects: Option<Box<EffectSpec>>,
    pub sym_font: Option<String>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct TabStop {
    pub pos_emu: i64,
    pub align: Option<TabAlign>,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum TabAlign {
    Left,
    Center,
    Right,
    Decimal,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum TextCap {
    None,
    Small,
    All,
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
    pub end_para_rpr: Option<Box<TextStyle>>,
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
    pub field: Option<FieldKind>,
    pub equation: Option<Box<OmmlNode>>,
    pub xml_span: Option<XmlSpan>,
}
/// Typed `a:fld`. [TextRun::field_type] keeps the raw type.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum FieldKind {
    SlideNum,
    /// The datetime variant, e.g. datetime1.
    DateTime(String),
    Footer,
    Header,
}
/// Office Math (`m:oMath`) structure. The run text keeps the linear fallback.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum OmmlNode {
    Fraction {
        num: Box<OmmlNode>,
        den: Box<OmmlNode>,
    },
    Sup {
        base: Box<OmmlNode>,
        sup: Box<OmmlNode>,
    },
    Sub {
        base: Box<OmmlNode>,
        sub: Box<OmmlNode>,
    },
    SubSup {
        base: Box<OmmlNode>,
        sub: Box<OmmlNode>,
        sup: Box<OmmlNode>,
    },
    Radical {
        degree: Option<Box<OmmlNode>>,
        base: Box<OmmlNode>,
    },
    Delim {
        open: String,
        close: String,
        items: Vec<OmmlNode>,
    },
    Matrix(Vec<Vec<OmmlNode>>),
    Nary {
        op: String,
        sub: Option<Box<OmmlNode>>,
        sup: Option<Box<OmmlNode>>,
        base: Box<OmmlNode>,
    },
    Run(String),
    Seq(Vec<OmmlNode>),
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
    /// `p:style` theme references, kept unresolved.
    #[cfg_attr(feature = "serde", serde(default))]
    pub style: Option<ShapeStyleRef>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub locks: ShapeLock,
    pub kind: ShapeKind,
}
pub type Connection = (u32, u32);
/// A theme style matrix reference (`a:lnRef`, `a:fillRef`, `a:effectRef`).
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct StyleMatrixRef {
    pub idx: u32,
    pub color: Option<ColorSpec>,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum FontCollection {
    Major,
    Minor,
    None,
}
/// `a:fontRef`, whose idx names a theme font collection.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct FontStyleRef {
    pub idx: FontCollection,
    pub color: Option<ColorSpec>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ShapeStyleRef {
    pub ln_ref: StyleMatrixRef,
    pub fill_ref: StyleMatrixRef,
    pub effect_ref: StyleMatrixRef,
    pub font_ref: FontStyleRef,
}
#[derive(Debug, Clone, PartialEq, Default, Copy, Eq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ShapeLock {
    pub no_move: bool,
    pub no_resize: bool,
    pub no_select: bool,
    pub no_rot: bool,
    pub no_change_aspect: bool,
}
/// `a:blip` effects and `a:blipFill` placement of a picture.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct PictureEffects {
    /// Opacity in 1000ths of a percent.
    pub alpha_mod_fix: Option<i32>,
    pub lum_bright: Option<i32>,
    pub lum_contrast: Option<i32>,
    pub grayscale: bool,
    pub duotone: Option<(ColorSpec, ColorSpec)>,
    pub tile: Option<BlipTile>,
    /// `a:stretch/a:fillRect` insets.
    pub fill_rect: Option<CropRect>,
    /// Linked (external) image relationship id.
    pub r_link: Option<String>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct BlipTile {
    pub tx_emu: i64,
    pub ty_emu: i64,
    /// Scale in 1000ths of a percent.
    pub sx: i32,
    pub sy: i32,
    pub flip: Option<String>,
    pub align: Option<String>,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum MediaKind {
    Audio,
    Video,
}
/// Audio or video on a picture shape (`a:audioFile`, `a:videoFile`, `p14:media`).
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct MediaNode {
    pub kind: MediaKind,
    pub media_part_path: Option<String>,
    /// The poster frame image, the picture's own image when read from a slide.
    pub poster_part_path: Option<String>,
    pub name: Option<String>,
    pub mime: Option<String>,
}
/// One ink trace, in EMU relative to the content part frame.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct InkStroke {
    pub points: Vec<(i64, i64)>,
    pub color: Option<ColorSpec>,
    pub width_emu: Option<i64>,
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ShapeKind {
    Shape {
        geom: Option<ShapeGeom>,
        fill: FillSpec,
        line: Option<Box<LineSpec>>,
        #[cfg_attr(feature = "serde", serde(default))]
        effects: EffectSpec,
        text: Option<Box<TextBody>>,
    },
    Picture {
        rel_id: String,
        part_path: String,
        svg_part_path: Option<String>,
        crop: Option<CropRect>,
        geom: Option<ShapeGeom>,
        line: Option<Box<LineSpec>>,
        #[cfg_attr(feature = "serde", serde(default))]
        effects: PictureEffects,
        #[cfg_attr(feature = "serde", serde(default))]
        media: Option<MediaNode>,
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
    /// `p:contentPart` ink.
    Ink {
        part_path: Option<String>,
        strokes: Vec<InkStroke>,
    },
}
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum GraphicFrameKind {
    Table(TableData),
    Chart(Box<ChartSummary>),
    SmartArt {
        rel_ids: Vec<String>,
        fallback_drawing: Option<String>,
        /// Text nodes from the data model part.
        #[cfg_attr(feature = "serde", serde(default))]
        nodes: Vec<SmartArtNode>,
        /// Shapes of the drawing part PowerPoint renders.
        #[cfg_attr(feature = "serde", serde(default))]
        fallback_shapes: Vec<ShapeNode>,
    },
    Ole(OleNode),
    Unknown {
        uri: String,
    },
}
/// A `dgm:pt` with text. parent_id follows `dgm:cxn` parent-of links.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SmartArtNode {
    pub model_id: String,
    pub parent_id: Option<String>,
    pub text: String,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct OleNode {
    pub prog_id: Option<String>,
    /// The `p:pic` PowerPoint shows for the object.
    pub preview_pic: Option<Box<ShapeNode>>,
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
    pub tbl_bg: Option<FillSpec>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub rtl: bool,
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
    pub mar_l_emu: Option<i64>,
    pub mar_r_emu: Option<i64>,
    pub mar_t_emu: Option<i64>,
    pub mar_b_emu: Option<i64>,
    pub anchor: Option<TextAnchor>,
    pub anchor_ctr: Option<bool>,
    pub vert: Option<String>,
    pub diag_tl_br: Option<LineSpec>,
    pub diag_bl_tr: Option<LineSpec>,
}
#[derive(Debug, Clone, PartialEq, Copy, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ChartKind {
    Col,
    Bar,
    Line,
    Area,
    Pie,
    Doughnut,
    Scatter,
    Bubble,
    Radar,
    Stock,
    OfPie,
    Bar3D,
    Line3D,
    Area3D,
    Pie3D,
    Waterfall,
    Treemap,
    Sunburst,
    Funnel,
    Histogram,
    BoxWhisker,
    #[default]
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
    #[cfg_attr(feature = "serde", serde(default))]
    pub bubble_sizes: Vec<Option<f64>>,
    /// Outer levels of a multi-level category axis; `categories` is the innermost.
    #[cfg_attr(feature = "serde", serde(default))]
    pub multi_level_categories: Vec<Vec<String>>,
    /// `c:dPt` colors by point index.
    #[cfg_attr(feature = "serde", serde(default))]
    pub point_colors: Vec<(usize, ColorSpec)>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub secondary_axis: bool,
}
#[derive(Debug, Clone, PartialEq, Default)]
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
    /// Every chart family in the plot area, for combo charts.
    #[cfg_attr(feature = "serde", serde(default))]
    pub plots: Vec<ChartPlot>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub axes: Vec<ChartAxisSpec>,
    pub legend: Option<ChartLegendSpec>,
    pub data_labels: Option<ChartDataLabelSpec>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub trendlines: Vec<ChartTrendlineSpec>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub error_bars: Vec<ChartErrorBarSpec>,
    pub pie_opts: Option<ChartPieOpts>,
    pub line_scatter_opts: Option<ChartLineScatterOpts>,
    pub bar_opts: Option<ChartBarOpts>,
    /// Chart space and plot area fills.
    pub fill: Option<FillSpec>,
    pub plot_fill: Option<FillSpec>,
    /// A `cx:chartSpace` part.
    #[cfg_attr(feature = "serde", serde(default))]
    pub chart_ex: bool,
}
/// One chart family of the plot area.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartPlot {
    pub kind: ChartKind,
    pub grouping: Option<ChartGrouping>,
    /// Indexes into the chart's series.
    pub series: Vec<usize>,
    pub axis_ids: Vec<u32>,
}
#[derive(Debug, Clone, PartialEq, Copy, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum ChartAxisKind {
    #[default]
    Category,
    Value,
    Date,
    Series,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartAxisSpec {
    pub id: u32,
    pub kind: ChartAxisKind,
    /// b, l, r or t.
    pub position: Option<String>,
    pub title: Option<String>,
    pub min: Option<f64>,
    pub max: Option<f64>,
    pub major_unit: Option<f64>,
    pub log_base: Option<f64>,
    pub reversed: bool,
    pub num_fmt: Option<String>,
    pub major_gridlines: bool,
    pub cross_axis_id: Option<u32>,
    pub delete: bool,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartLegendSpec {
    /// b, l, r, t or tr.
    pub position: Option<String>,
    pub overlay: bool,
    pub delete: bool,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartDataLabelSpec {
    pub show_value: bool,
    pub show_category: bool,
    pub show_series: bool,
    pub show_percent: bool,
    pub position: Option<String>,
    pub num_fmt: Option<String>,
    pub delete: bool,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartTrendlineSpec {
    pub series: usize,
    /// exp, linear, log, movingAvg, poly or power.
    pub kind: String,
    pub order: Option<u32>,
    pub period: Option<u32>,
    pub forward: Option<f64>,
    pub backward: Option<f64>,
    pub display_equation: bool,
    pub display_r_squared: bool,
    pub name: Option<String>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartErrorBarSpec {
    pub series: usize,
    /// x or y.
    pub direction: Option<String>,
    /// both, minus or plus.
    pub bar_type: String,
    /// cust, fixedVal, percentage, stdDev or stdErr.
    pub value_type: String,
    pub value: Option<f64>,
    pub no_end_cap: bool,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartPieOpts {
    pub first_slice_angle: Option<u32>,
    pub hole_size_pct: Option<u32>,
    pub explosion_pct: Option<u32>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartLineScatterOpts {
    pub scatter_style: Option<String>,
    pub marker: Option<String>,
    pub smooth: Option<bool>,
    /// gap, span or zero.
    pub disp_blanks_as: Option<String>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct ChartBarOpts {
    pub gap_width_pct: Option<u32>,
    pub overlap_pct: Option<i32>,
    pub invert_if_negative: Option<bool>,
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
    // The fields below mirror ChartSummary. An empty list or None keeps the
    // chart's current value; set `delete` on an axis, legend or labels to remove it.
    #[cfg_attr(feature = "serde", serde(default))]
    pub plots: Vec<ChartPlot>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub axes: Vec<ChartAxisSpec>,
    pub legend: Option<ChartLegendSpec>,
    pub data_labels: Option<ChartDataLabelSpec>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub trendlines: Vec<ChartTrendlineSpec>,
    #[cfg_attr(feature = "serde", serde(default))]
    pub error_bars: Vec<ChartErrorBarSpec>,
    pub pie_opts: Option<ChartPieOpts>,
    pub line_scatter_opts: Option<ChartLineScatterOpts>,
    pub bar_opts: Option<ChartBarOpts>,
    pub fill: Option<FillSpec>,
    pub plot_fill: Option<FillSpec>,
    /// Write a new chart as `cx:chartSpace`.
    #[cfg_attr(feature = "serde", serde(default))]
    pub chart_ex: bool,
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
    /// Embedded `p:sndAc` start sound part.
    pub sound_part: Option<String>,
    /// Morph `option`: byObject, byWord or byChar.
    pub morph_option: Option<String>,
}
/// `p:hf` flags with the text of the placeholders they control.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct HeaderFooterSpec {
    pub sld_num: bool,
    pub dt: bool,
    pub ftr: bool,
    pub hdr: bool,
    pub dt_text: Option<String>,
    pub ftr_text: Option<String>,
    pub hdr_text: Option<String>,
    /// `p:presentation/@firstSlideNum`.
    pub first_slide_num: Option<u32>,
}
#[derive(Debug, Clone, PartialEq, Copy, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum AnimationClass {
    #[default]
    Entrance,
    Emphasis,
    Exit,
    MotionPath,
}
#[derive(Debug, Clone, PartialEq, Copy, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum AnimationTrigger {
    #[default]
    OnClick,
    WithPrev,
    AfterPrev,
}
/// One effect of the main sequence in `p:timing`.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct AnimationNode {
    /// The effect's `p:cTn` id, stable across edits. Upsert with 0 to add.
    pub ctn_id: u32,
    pub parent_ctn_id: Option<u32>,
    /// Zero-based position in the main sequence.
    pub order: usize,
    pub target_shape_id: u32,
    pub class: AnimationClass,
    pub preset_id: u32,
    pub preset_subtype: u32,
    pub trigger: AnimationTrigger,
    pub duration_ms: u32,
    pub delay_ms: u32,
    /// `p:animMotion/@path`.
    pub motion_path: Option<String>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct CustomShowSpec {
    pub id: u32,
    pub name: String,
    pub slide_ids: Vec<u32>,
}
#[derive(Debug, Clone, PartialEq, Copy)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub enum DiffKind {
    Added,
    Removed,
    Changed,
}
/// Slides match by stable id; the other ids are shape ids.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct SlideDiff {
    pub base_slide_id: Option<u32>,
    pub target_slide_id: Option<u32>,
    pub kind: DiffKind,
    pub moved: bool,
    pub shapes_added: Vec<u32>,
    pub shapes_removed: Vec<u32>,
    pub shapes_changed: Vec<u32>,
    pub notes_changed: bool,
    pub comments_changed: bool,
}
/// Changed slides only; identical slides are left out.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct DeckDiff {
    pub slides: Vec<SlideDiff>,
    pub core_properties_changed: bool,
    pub slide_size_changed: bool,
}
/// `p:embeddedFont` with its font parts.
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct EmbeddedFont {
    pub typeface: String,
    pub faces: Vec<EmbeddedFontFace>,
}
#[derive(Debug, Clone, PartialEq, Default)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct EmbeddedFontFace {
    /// regular, bold, italic or boldItalic.
    pub style: String,
    pub part_path: String,
}
/// Audio or video for [PptxEdit::AddMedia]. `poster` is the image shown on
/// the slide; the engine stores both as given.
#[derive(Debug, Clone, PartialEq)]
#[cfg_attr(feature = "serde", derive(serde::Serialize, serde::Deserialize))]
pub struct MediaInput {
    pub kind: MediaKind,
    pub bytes: Vec<u8>,
    pub mime: Option<String>,
    pub poster: Vec<u8>,
    pub name: Option<String>,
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
    /// Change one element of any part's XML. Taking a slide out of the deck needs DeleteSlide.
    RawSet(bitefoundry_opc::RawSet),
    /// Add a part and its relationship, whose id later RawSet edits can write.
    AddPart(bitefoundry_opc::AddPart),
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
    /// `p:bgRef`: the theme's background style `idx` (1001 and up) drawn in `color`.
    SetSlideBackgroundRef {
        slide_id: u32,
        idx: u32,
        color: ColorSpec,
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
        payload: Box<ChartEditPayload>,
    },
    DeleteChart {
        slide_id: u32,
        shape_id: u32,
    },
    /// `bytes` is the raster image. With `svg_bytes`, it is the PNG fallback
    /// the caller rendered from the SVG.
    AddPicture {
        slide_id: u32,
        bytes: Vec<u8>,
        svg_bytes: Option<Vec<u8>>,
        xfrm: Transform2D,
        alt_title: Option<String>,
        alt_desc: Option<String>,
        crop: Option<CropRect>,
        #[cfg_attr(feature = "serde", serde(default))]
        effects: PictureEffects,
    },
    /// None keeps the current value.
    UpdatePicture {
        slide_id: u32,
        shape_id: u32,
        bytes: Option<Vec<u8>>,
        svg_bytes: Option<Vec<u8>>,
        crop: Option<CropRect>,
        alt_title: Option<String>,
        alt_desc: Option<String>,
        effects: Option<PictureEffects>,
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
    SetSlideSize(SlideSize),
    /// None applies to every slide and to the masters and layouts.
    SetHeaderFooter {
        slide_id: Option<u32>,
        spec: HeaderFooterSpec,
    },
    UpsertAnimation {
        slide_id: u32,
        animation: AnimationNode,
    },
    DeleteAnimation {
        slide_id: u32,
        ctn_id: u32,
    },
    ReorderAnimation {
        slide_id: u32,
        ctn_id: u32,
        order: usize,
    },
    AddMedia {
        slide_id: u32,
        xfrm: Transform2D,
        media: MediaInput,
    },
    /// Edit a slide master or layout part. Shapes replace the shape with the
    /// same id, or are added.
    UpdateMasterLayout {
        part: String,
        name: Option<String>,
        background: Option<FillSpec>,
        shapes: Vec<ShapeNode>,
    },
    EditComment {
        slide_id: u32,
        id: String,
        text: String,
    },
    UpsertCustomShow(CustomShowSpec),
    DeleteCustomShow {
        id: u32,
    },
    UpdateSmartArtText {
        slide_id: u32,
        shape_id: u32,
        model_id: String,
        text: String,
    },
    SetShapeLock {
        slide_id: u32,
        shape_id: u32,
        lock: ShapeLock,
    },
    /// Theme colors by slot (accent1, dk1, ...) and fonts by token (+mj-lt,
    /// +mn-ea, ...), as in [crate::Theme]. Slots left out keep their value.
    SetThemeVariant {
        master_part: String,
        colors: BTreeMap<String, ColorSpec>,
        fonts: BTreeMap<String, String>,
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
    /// What each [PptxEdit::AddPart] created, in the order of the edits, as long as no later edit
    /// deleted it again.
    #[cfg_attr(
        feature = "serde",
        serde(default, skip_serializing_if = "Vec::is_empty")
    )]
    pub added_parts: Vec<bitefoundry_opc::AddedPart>,
}
