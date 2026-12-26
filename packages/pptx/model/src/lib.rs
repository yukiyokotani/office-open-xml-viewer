//! Format-owned presentation wire models and pure transform helpers.
//!
//! Shared by presentation input producers without depending on the OOXML
//! parser, archive construction, or a WASM runtime.

use ooxml_common::blip::{BlipEffect, Duotone, SrcRect};
use ooxml_common::drawing::{DrawingGroupSpec, DrawingGroupTransform, DrawingRect};
use ooxml_common::math::MathNode;
use ooxml_common::text::SpaceLine;
use serde::{Deserialize, Serialize};
use std::collections::BTreeMap;

// Chart data-model structs now live in `ooxml_common::chart` (the Rust mirror
// of core's TS `ChartModel`). The parser builds a `ChartModel` and emits it as
// the single nested `chart` field of `ChartElement` — the pptx JSON shape the
// TS renderer consumes without a per-field adapter. Both the classic chart
// (`parse_chart_part`) and chartEx (`parse_chartex_part`) structure parses now
// live in `ooxml_common::chart`, so this crate only needs `ChartModel` as the
// nested payload of `ChartElement`; the pptx adapters delegate the rest.
pub use ooxml_common::chart::ChartModel;

/// A gradient color stop. The owned type + `<a:gs>` parse now live in
/// `ooxml_common::fill` (shared DrawingML fill grammar); re-exported here under
/// the former name so `Fill::Gradient { stops: Vec<GradStop> }` and its
/// byte-identical `{"position":..,"color":".."}` JSON are unchanged.
pub use ooxml_common::fill::GradStop;

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct Presentation {
    pub slide_width: i64,
    pub slide_height: i64,
    pub slides: Vec<Slide>,
    /// Default text color from theme dk1 (hex 6 chars, e.g. "383838").
    pub default_text_color: Option<String>,
    /// Theme major (heading) font resolved name (e.g. "Aptos Display", "Nunito Sans").
    pub major_font: Option<String>,
    /// Theme minor (body) font resolved name (e.g. "Aptos", "Nunito Sans").
    pub minor_font: Option<String>,
    /// Theme hyperlink colour (hex 6 chars). Used by the renderer to colour
    /// hyperlink runs whose rPr does not specify an explicit colour.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hlink_color: Option<String>,
    /// Theme followed-hyperlink colour (hex 6 chars). Reserved for visited-link
    /// styling — emitted so the renderer can colour visited hyperlinks once
    /// click history is wired up.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fol_hlink_color: Option<String>,
}

/// Part-local renderer defaults after theme and color-map inheritance.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct SlideTheme {
    pub default_text_color: Option<String>,
    pub major_font: Option<String>,
    pub minor_font: Option<String>,
    pub hlink_color: Option<String>,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct Slide {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub theme: Option<SlideTheme>,
    pub index: usize,
    /// 1-based slide number (index + 1); used for slidenum field rendering
    pub slide_number: usize,
    /// The slide's normalized OPC part name (e.g. `ppt/slides/slide3.xml`),
    /// resolved through `presentation.xml.rels` in `sldIdLst` order. An internal
    /// hyperlink slide jump (`<a:hlinkClick action="ppaction://hlinksldjump">`,
    /// ECMA-376 §21.1.2.3.5) resolves its rel Target to this same part name, so
    /// the TS side can build a `partName → index` map and turn the click into a
    /// slide index. `None` (and omitted from JSON) only for a placeholder slide
    /// whose part path wasn't recorded; every healthy slide carries it.
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub part_name: Option<String>,
    pub background: Option<Fill>,
    pub elements: Vec<SlideElement>,
    /// Provenance for each rendered element, index-aligned with `elements`.
    pub element_sources: Vec<SlideElementSource>,
    /// `ppt/notesSlides/notesSlideN.xml` plain text — the speaker-notes pane
    /// content as a single string (paragraphs joined with '\n'). `None` when
    /// the slide has no notes part. Renderer ignores this; surfaced for tools.
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub notes: Option<String>,
    /// Classic ECMA-376 comments and modern threaded comments related from this
    /// slide. The part target is relationship-defined and need not use the
    /// conventional `ppt/comments/` directory.
    #[serde(skip_serializing_if = "Vec::is_empty", default)]
    pub comments: Vec<PptxComment>,
    /// `<p:sld show="0">` — slide is hidden in the slide show (§19.3.1.38).
    /// Omitted from JSON when false so existing snapshots are unchanged.
    #[serde(skip_serializing_if = "std::ops::Not::not", default)]
    pub hidden: bool,
    /// RB7 partial degradation: when this slide's part (`ppt/slides/slideN.xml`
    /// or a dependency it needs) could not be parsed, the deck still opens with
    /// the OTHER slides intact and this one becomes a placeholder carrying the
    /// part-tagged error (e.g. `"ppt/slides/slide3.xml: <detail>"`). `None` (and
    /// omitted from JSON) for every healthy slide, so existing snapshots are
    /// byte-for-byte unchanged. The renderer paints a visible error placeholder.
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub parse_error: Option<String>,
}

#[derive(Serialize, Deserialize, Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub enum SlideElementOrigin {
    Master,
    Layout,
    Slide,
}

#[derive(Serialize, Deserialize, Debug, Clone, Copy, PartialEq, Eq)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct SlideElementSource {
    pub origin: SlideElementOrigin,
}

/// Explicit target carried by a PowerPoint modern comment. [MS-PPTX]
/// §2.16.3.3 requires one anchor group; drawing and text anchors use the
/// content-moniker lists from [MS-ODRAWXML] §2.29.3.20/21.
#[derive(Serialize, Deserialize, Debug, Clone, PartialEq, Eq)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(tag = "type", rename_all = "camelCase")]
pub enum PptxCommentAnchor {
    Slide,
    DrawingElement {
        #[serde(skip_serializing_if = "Option::is_none")]
        #[serde(rename = "elementId")]
        element_id: Option<String>,
        #[serde(skip_serializing_if = "Option::is_none")]
        #[serde(rename = "creationId")]
        creation_id: Option<String>,
    },
    TextRange {
        #[serde(skip_serializing_if = "Option::is_none")]
        #[serde(rename = "elementId")]
        element_id: Option<String>,
        #[serde(skip_serializing_if = "Option::is_none")]
        start: Option<i32>,
        #[serde(skip_serializing_if = "Option::is_none")]
        length: Option<i32>,
    },
    Unknown,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct PptxComment {
    /// `<cm @authorId>` — author-list identifier. Required by ECMA-376
    /// §19.4.1, but optional here so a malformed comment can still degrade to
    /// its text instead of poisoning the slide.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub author_id: Option<u32>,
    /// Modern `p188:cm@authorId` ([MS-PPTX] §2.16). Kept separate from the
    /// classic decimal `authorId` so adding modern comments does not change the
    /// existing public field's type.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub modern_author_id: Option<String>,
    /// Modern `p188:cm@id`. Classic identity remains `(authorId, idx)`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    /// `<cm @idx>` — identifier unique among this author's comments.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub index: Option<u32>,
    /// Resolved author name from `ppt/commentAuthors.xml` (`<cmAuthor @id>`
    /// matches `<cm @authorId>`). `None` when authors file is missing or
    /// authorId is out of range.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub author: Option<String>,
    /// `<cm @dt>` — ISO-8601 date string when the comment was authored.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub date: Option<String>,
    /// `<p:pos @x/@y>` comment anchor on the slide surface, in EMU
    /// (ECMA-376 §19.4.5). Each coordinate remains independently optional for
    /// malformed input; the standard requires both.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub x: Option<i64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub y: Option<i64>,
    /// Modern comment targets. Multiple drawing/text moniker lists mean one
    /// comment can explicitly target multiple slide elements.
    #[serde(skip_serializing_if = "Vec::is_empty", default)]
    pub anchors: Vec<PptxCommentAnchor>,
    /// Modern `p188:cm@status`; omitted for classic comments. The schema
    /// defaults a missing value to `active`, so the parser resolves that value.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub status: Option<String>,
    /// Plain-text body from classic `<p:text>` or modern `<p188:txBody>`.
    pub text: String,
    /// Modern threaded replies in authored order.
    #[serde(skip_serializing_if = "Vec::is_empty", default)]
    pub replies: Vec<PptxCommentReply>,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct PptxCommentReply {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub author_id: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub author: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub date: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub status: Option<String>,
    pub text: String,
}

// serde-facing parser output enum; the variant sizes follow the OOXML element
// model. Boxing the large Shape variant would change the JSON serialization
// shape only cosmetically while complicating 30+ construction/match sites, for
// no real benefit on this parse-once-then-serialize type.
#[allow(clippy::large_enum_variant)]
// `Clone` lets `build_master_bundle` pre-extract the master's decorative shapes
// once (per cached master) and hand each slide its own owned copy, instead of
// re-parsing the master XML and re-walking its spTree for every slide (D4). The
// derive is otherwise inert on this parse-once-then-serialize type.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(tag = "type", rename_all = "camelCase")]
pub enum SlideElement {
    Shape(ShapeElement),
    Picture(PictureElement),
    Table(TableElement),
    Chart(ChartElement),
    Media(MediaElement),
}

/// A chart graphic frame on a slide. The chart payload itself is the shared
/// [`ChartModel`]; only the frame geometry (`x`/`y`/`width`/`height`, in EMU)
/// and the `type` discriminant are pptx-specific.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct ChartElement {
    /// `<p:nvGraphicFramePr><p:cNvPr @id>` for the chart frame.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    // Shared, so that copying an element does not compile a deep copy of the
    // whole chart model into the WASM.
    pub chart: std::sync::Arc<ChartModel>,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct TableElement {
    /// Part 3 §9.3: whole-branch recovery also applies to equations in table cells.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub math_fallback: Option<EquationBranchFallback>,
    /// ECMA-376 §20.1.4.2.25 `tblBg`: painted once below cell fills so
    /// transparent bands reveal the theme background rather than the slide.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background: Option<Fill>,
    /// `<p:nvGraphicFramePr><p:cNvPr @id>` for the table frame.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    /// Column widths in EMU
    pub cols: Vec<i64>,
    pub rows: Vec<TableRow>,
    /// `<a:tblPr rtl="1">` (ECMA-376 §21.1.3.13): right-to-left table —
    /// column 0 renders at the right edge. Skipped when false/absent.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub rtl: bool,
    /// How the renderer sizes the rows (TableRowHeightRule). A producer whose
    /// row heights are not DrawingML `a:tr@h` minima sets FixedUnlessSlack. A
    /// rule set by the source option that claimed the input wins over this
    /// field. Skipped when ContentGrows (the default).
    #[serde(default, skip_serializing_if = "TableRowHeightRule::is_content_grows")]
    pub row_height_rule: TableRowHeightRule,
}

/// Row sizing of a table.
///
/// `ContentGrows` (the default): each row is max(its `a:tr@h`, the height its
/// cells' text needs), PowerPoint's rule; the graphic-frame height takes no
/// part. A merged cell's deficit goes to the last row it spans.
///
/// `FixedUnlessSlack`, for producers whose row heights are fixed or minimum
/// heights of their own model: a positive row grows to its cells' text only
/// when the graphic frame is taller than the sum of the row heights; a
/// zero-height row always takes its content height. A merged cell is sized
/// when the frame has that slack or when any row it spans has zero height,
/// and its deficit is then spread evenly over all the rows it spans,
/// positive rows included, so a merge over a zero-height row can grow
/// positive rows without frame slack. The rows are then stretched, in
/// proportion to their heights, to a frame taller than they are.
/// In a cell whose rows are all positive,
/// when its text is measured as flat text (the supported rotated and
/// stacked `vert` tokens are measured by their box width instead) and shape
/// autofit (spAutoFit) is off, a line without explicit line spacing is
/// measured by its text size rather than its line box; with spAutoFit the
/// line keeps its line box and may take the resolved font's design box.
///
/// Cells whose text is not effectively horizontal (rotated, stacked or
/// unknown `vert`), warped (`prstTxWarp` other than textNoShape) or
/// holding an equation object follow `FixedUnlessSlack` in every table,
/// and shrink-to-fit cells never grow a row. PowerPoint ignores
/// `numCol` in a table cell: a cell set in several columns is sized and
/// painted as one column at its full width (public corpus pptx-021
/// slide 8 and a PowerPoint for Mac control). That column layout follows
/// source admission, not the row rule: it applies to this package's PPTX
/// parser input, `fixedUnlessSlack` tables included, while a model from
/// any other source keeps its cells' columns under either rule, and a cell
/// that keeps more than one column follows `FixedUnlessSlack` for row
/// sizing in every table.
///
/// Precedence: a model source option may set a rule for every table of its
/// slides (the `odp` option sets `FixedUnlessSlack`). That rule wins over the
/// table's own `row_height_rule`, an explicit `ContentGrows` included; the Node
/// session writes the winning rule into each table of the model it returns.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub enum TableRowHeightRule {
    #[default]
    ContentGrows,
    FixedUnlessSlack,
}

impl TableRowHeightRule {
    pub fn is_content_grows(&self) -> bool {
        *self == TableRowHeightRule::ContentGrows
    }
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct TableRow {
    /// Row height in EMU
    pub height: i64,
    pub cells: Vec<TableCell>,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct TableCell {
    pub text_body: Option<TextBody>,
    /// ECMA-376 §21.1.3.17/§20.1.10.69: cell-owned horizontal clipping.
    /// The schema default is clip; keep the cell choice separate from bodyPr.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub horz_overflow: Option<String>,
    pub fill: Option<Fill>,
    /// Whether `tcPr` authored a fill choice, including explicit `noFill`.
    /// Kept parser-internal so table styles cannot overwrite direct formatting.
    #[serde(skip)]
    pub has_direct_fill: bool,
    /// Default run text colour inherited from the table style (`<a:tcTxStyle>`),
    /// used when a run carries no explicit colour. Hex, no `#`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_color: Option<String>,
    pub border_l: Option<Stroke>,
    pub border_r: Option<Stroke>,
    pub border_t: Option<Stroke>,
    pub border_b: Option<Stroke>,
    /// Direct border presence is distinct from its rendered `Option<Stroke>`:
    /// `<a:lnL><a:noFill/></a:lnL>` is authored and must suppress a style line.
    #[serde(skip)]
    pub has_direct_border_l: bool,
    #[serde(skip)]
    pub has_direct_border_r: bool,
    #[serde(skip)]
    pub has_direct_border_t: bool,
    #[serde(skip)]
    pub has_direct_border_b: bool,
    #[serde(skip)]
    pub has_direct_diagonal_tl: bool,
    #[serde(skip)]
    pub has_direct_diagonal_tr: bool,
    /// Diagonal from top-left to bottom-right (tl2br)
    #[serde(skip_serializing_if = "Option::is_none")]
    pub diagonal_tl: Option<Stroke>,
    /// Diagonal from top-right to bottom-left (tr2bl)
    #[serde(skip_serializing_if = "Option::is_none")]
    pub diagonal_tr: Option<Stroke>,
    /// Column span (gridSpan attribute)
    pub grid_span: u32,
    /// Row span
    pub row_span: u32,
    /// Horizontal merge continuation (cell has no content, covered by left neighbour)
    pub h_merge: bool,
    /// Vertical merge continuation
    pub v_merge: bool,
}

/// Explicit text frame for a shape, sourced from a SmartArt drawing's
/// `<dsp:txXfrm>` (Microsoft diagram drawing extension). Coordinates are
/// absolute EMU in the same space as the shape's `x/y/width/height`, so the
/// group-transform / graphicFrame-offset passes adjust them in lock-step.
/// When present the renderer lays text out in this rectangle instead of the
/// preset/ellipse-derived text rectangle — PowerPoint stores the actual text
/// region here (e.g. an arrow's label sits past an overlapping circle node,
/// a roundRect's label avoids an overlapping bottom badge).
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct TextRect {
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
}

/// DrawingML 3D rotation in sphere coordinates — ECMA-376 §20.1.5.11
/// (`CT_SphereCoords`). All three angles are stored in **degrees** (the XML
/// carries 60000ths of a degree; we divide once here). Per the spec, `lat` and
/// `lon` are latitude/longitude and `rev` is the revolution about the resulting
/// view axis.
#[derive(Serialize, Deserialize, Debug, Clone, Copy)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct Rot3d {
    /// Latitude — rotation about the horizontal (X) axis, degrees.
    pub lat: f64,
    /// Longitude — rotation about the vertical (Y) axis, degrees.
    pub lon: f64,
    /// Revolution — in-plane rotation about the view (Z) axis, degrees.
    pub rev: f64,
}

/// `<a:camera>` — ECMA-376 §20.1.5.5 (`CT_Camera`). Defines the camera that
/// views the 3D scene. `prst` selects one of the 62 preset cameras
/// (§20.1.10.47); `fov`/`zoom` optionally override the preset.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct Camera3d {
    /// Preset camera name (`ST_PresetCameraType`), e.g. "perspectiveRelaxed".
    pub prst: String,
    /// Field-of-view override in **degrees** (60000ths in XML). None = use the
    /// preset's default FOV. Only meaningful for perspective presets.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fov: Option<f64>,
    /// Zoom factor as a unit ratio (1.0 = 100%). XML carries an
    /// `ST_PositivePercentage` (e.g. 100000 = 100%); we divide by 100000.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub zoom: Option<f64>,
    /// Camera rotation override (`<a:rot>`). None = use the preset's base
    /// orientation unchanged.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub rot: Option<Rot3d>,
}

/// `<a:lightRig>` — ECMA-376 §20.1.5.9 (`CT_LightRig`). Parsed for Phase B
/// (lighting/bevel shading); the Phase A camera renderer ignores it.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct LightRig {
    /// Light-rig preset (`ST_LightRigType`), e.g. "threePt".
    pub rig: String,
    /// Light direction (`ST_LightRigDirection`): tl/t/tr/l/r/bl/b/br.
    pub dir: String,
    /// Optional rotation override of the rig.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub rot: Option<Rot3d>,
}

/// `<a:scene3d>` — ECMA-376 §20.1.4.1.41 (`CT_Scene3D`). Holds the camera and
/// light rig for a shape's 3D scene.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct Scene3d {
    pub camera: Camera3d,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub light_rig: Option<LightRig>,
}

/// `<a:bevel>` — ECMA-376 §20.1.5.3 (`CT_Bevel`). Lengths in EMU; `w`/`h`
/// default to 76200 EMU and `prst` to "circle" per the schema.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct Bevel3d {
    /// Bevel width in EMU.
    pub w: i64,
    /// Bevel height in EMU.
    pub h: i64,
    /// Bevel preset name (`ST_BevelPresetType`).
    pub prst: String,
}

/// `<a:sp3d>` — ECMA-376 §20.1.5.12 (`CT_Shape3D`). Parsed in full but **not
/// rendered in Phase A** (camera-only). The contour/extrusion/bevel surfaces
/// are Phase B; the renderer reads only `scene3d` for the perspective
/// projection.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct Sp3d {
    /// Z position of the shape's front face in EMU (default 0).
    #[serde(skip_serializing_if = "is_zero_i64")]
    #[serde(default)]
    pub z: i64,
    /// Extrusion (depth) height in EMU (default 0).
    #[serde(skip_serializing_if = "is_zero_i64")]
    #[serde(default)]
    pub extrusion_h: i64,
    /// Contour (outline) width in EMU (default 0).
    #[serde(skip_serializing_if = "is_zero_i64")]
    #[serde(default)]
    pub contour_w: i64,
    /// Contour colour (`<a:contourClr>` child, ECMA-376 §20.1.5.12). Resolved
    /// hex (e.g. "969696"). `None` when absent (the schema default is to reuse
    /// the shape's line/fill colour, which the renderer does not approximate).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub contour_clr: Option<String>,
    /// Extrusion side-wall colour (`<a:extrusionClr>` child).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub extrusion_clr: Option<String>,
    /// Preset surface material (`ST_PresetMaterialType`), default "warmMatte".
    pub prst_material: String,
    /// Top bevel.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bevel_t: Option<Bevel3d>,
    /// Bottom bevel.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bevel_b: Option<Bevel3d>,
}

/// One equation MCE branch's emitted element range and parsed preview.
/// Counts are relative to a text-bearing anchor in the flattened spTree stream.
/// Recovery replaces the complete branch, independently of the anchor kind.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct EquationBranchFallback {
    pub elements: Vec<SlideElement>,
    pub before: usize,
    pub after: usize,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct ShapeElement {
    /// Part 3 §9.3: retained equation preview for a runtime conversion failure.
    /// The live Choice is authoritative while its equations render successfully.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub math_fallback: Option<EquationBranchFallback>,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    /// OOXML preset name (e.g. "rect", "ellipse") or "custGeom" when custom paths are used.
    pub geometry: String,
    pub fill: Option<Fill>,
    pub stroke: Option<Stroke>,
    pub text_body: Option<TextBody>,
    /// Default text color from p:style > fontRef (hex). Overrides renderer default
    /// when present; individual run colors still take precedence.
    pub default_text_color: Option<String>,
    /// Custom geometry paths. They are the outline also beside a preset name
    /// in `geometry`, which then only gives the text rectangle.
    /// Outer vec: one entry per <a:path>; inner vec: path commands with coords in [0,1].
    pub cust_geom: Option<Vec<Vec<PathCmd>>>,
    /// Per-path paint of `cust_geom` (ECMA-376 20.1.9.15 `a:path@fill` and
    /// `@stroke`), one entry per path. Absent when every path uses the
    /// defaults (`norm` fill, stroked), so ordinary geometry serializes
    /// unchanged.
    #[serde(skip_serializing_if = "Option::is_none")]
    #[serde(default)]
    pub cust_geom_paint: Option<Vec<PathPaint>>,
    /// Text rectangle of `cust_geom` (ECMA-376 §20.1.9.22 `a:rect`) as
    /// `[left, top, right, bottom]` fractions of the shape frame, its guide
    /// references resolved against the shape's guides. Absent when the rect
    /// is the whole frame, so ordinary custom geometry serializes unchanged.
    #[serde(skip_serializing_if = "Option::is_none")]
    #[serde(default)]
    pub cust_geom_text_rect: Option<[f64; 4]>,
    /// First adjustment value from prstGeom avLst (e.g. trapezoid inset).
    /// Value is in OOXML units (0–100000 range).
    pub adj: Option<f64>,
    /// Second adjustment value from prstGeom avLst (e.g. arrow-head width).
    pub adj2: Option<f64>,
    /// Third adjustment value from prstGeom avLst (e.g. callout tip x).
    pub adj3: Option<f64>,
    /// Fourth adjustment value from prstGeom avLst (e.g. callout tip y).
    pub adj4: Option<f64>,
    /// Fifth-through-eighth adjustment values (needed by callouts like
    /// accentBorderCallout3 whose polyline uses up to 8 adj values).
    pub adj5: Option<f64>,
    pub adj6: Option<f64>,
    pub adj7: Option<f64>,
    pub adj8: Option<f64>,
    /// Drop shadow from spPr > effectLst > outerShdw (None if not present).
    pub shadow: Option<Shadow>,
    /// Inner (inset) shadow from spPr > effectLst > innerShdw.
    /// ECMA-376 §20.1.8.21 (CT_InnerShadowEffect).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inner_shadow: Option<Shadow>,
    /// Coloured glow halo from spPr > effectLst > glow.
    /// ECMA-376 §20.1.8.17 (CT_GlowEffect).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub glow: Option<Glow>,
    /// Soft (feathered) edge from spPr > effectLst > softEdge.
    /// ECMA-376 §20.1.8.31 (CT_SoftEdgesEffect).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub soft_edge: Option<SoftEdge>,
    /// Mirrored reflection from spPr > effectLst > reflection.
    /// ECMA-376 §20.1.8.27 (CT_ReflectionEffect).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub reflection: Option<Reflection>,
    /// `<p:nvSpPr><p:cNvPr @id>` — DrawingML cNvPr `id` attribute. Stable
    /// per-slide identifier surfaced for tools that need to reference a shape
    /// (MCP, scripted edits). Renderer ignores it.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    /// `<p:nvSpPr><p:cNvPr @name>` — author-visible name (e.g. "Title 1",
    /// "Rectangle 5"). Useful for tools that want a human-readable handle.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    /// Shape-level hyperlink resolved from `<p:nvSpPr><p:cNvPr><a:hlinkClick @r:id>`
    /// via slide _rels (ECMA-376 §21.1.2.3.5). For an EXTERNAL link this is the
    /// URL; for an INTERNAL slide-jump it is the resolved internal part name.
    /// None when the shape has no hlinkClick. Clicking anywhere on the shape
    /// activates it (distinct from a text-run hyperlink).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink: Option<String>,
    /// Raw `<a:hlinkClick @action>` on the shape's cNvPr (e.g.
    /// "ppaction://hlinksldjump"), marking an internal action. See
    /// `TextRunData::hyperlink_action`. None when absent.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink_action: Option<String>,
    /// `<p:nvSpPr><p:nvPr><p:ph @type>` — placeholder semantic type
    /// ("title" / "ctrTitle" / "body" / "subTitle" / "ftr" / "sldNum" /
    /// "dt" / "obj" / "pic" / etc., ECMA-376 §19.7.10). `None` for
    /// non-placeholder shapes.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub placeholder_type: Option<String>,
    /// `<p:ph @idx>` — placeholder index used by the slide-layout chain to
    /// disambiguate multiple body / picture placeholders on a layout.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub placeholder_idx: Option<u32>,
    /// Explicit text rectangle from a SmartArt `<dsp:txXfrm>`. `None` for
    /// ordinary shapes (renderer falls back to the preset text rectangle).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_rect: Option<TextRect>,
    /// `<p:spPr><a:scene3d>` (ECMA-376 §20.1.4.1.41 / §20.1.5.5) — 3D camera
    /// scene. When the camera is non-identity the renderer projects the shape's
    /// 2D drawing through the camera homography (Phase A).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub scene3d: Option<Scene3d>,
    /// `<p:spPr><a:sp3d>` (ECMA-376 §20.1.5.12) — 3D shape properties
    /// (bevel/contour/extrusion). Parsed but not rendered in Phase A.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sp3d: Option<Sp3d>,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct PictureElement {
    /// The source drawing node's `<p:cNvPr @id>`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    /// Embedded zip path of the raster image from the blip's own `r:embed`
    /// (e.g. "ppt/media/image1.png"). The renderer fetches the bytes lazily by
    /// path (see `extract_image`) instead of inlining base64. When the picture
    /// is a pure SVG with no raster `r:embed` (only the svgBlip extension
    /// below), this falls back to the SVG part's path so the element is always
    /// drawable; `mime_type` is then `image/svg+xml` and `svg_image_path` holds
    /// the same path.
    pub image_path: String,
    /// MIME type of the blip at `image_path` (e.g. `image/png`), derived from
    /// the part extension via `ooxml_common::blip::mime_from_ext`.
    pub mime_type: String,
    /// Microsoft 2016 SVG extension (`<a:blip><a:extLst><a:ext
    /// uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed>`):
    /// the `r:embed` points at the `.svg` part that is the *original* vector
    /// image, while `image_path` (the blip's own `r:embed`) is the PNG fallback
    /// PowerPoint rasterizes for compatibility. The zip path of that `.svg`
    /// part; the renderer prefers the vector original and falls back to the
    /// raster on a decode failure. None when the picture has no svgBlip
    /// extension (the common case). Its MIME is always `image/svg+xml` and is
    /// owned by the SVG decoder.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub svg_image_path: Option<String>,
    /// Intrinsic pixel width of the raster blip, read from the PNG IHDR at parse
    /// time. None for non-PNG payloads (unchanged from the prior
    /// `png_size_from_data_url` semantics). Consumed by the ink-fallback sizing.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub intrinsic_width_px: Option<u32>,
    /// Intrinsic pixel height of the raster blip (PNG IHDR). None for non-PNG.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub intrinsic_height_px: Option<u32>,
    /// Border line from `<p:pic><p:spPr><a:ln>` (ECMA-376 §20.1.2.2.24
    /// CT_LineProperties; §19.3.1.37 routes a `p:pic`'s spPr through
    /// CT_ShapeProperties, so a picture carries the same line as a shape). Same
    /// model as `ShapeElement.stroke`. `None` when there is no `<a:ln>` or it
    /// resolves to `<a:noFill/>` (border explicitly suppressed).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stroke: Option<Stroke>,
    /// `<p:spPr>` fill (ECMA-376 §19.3.1.37 routes a `p:pic`'s spPr through
    /// CT_ShapeProperties): painted inside the picture silhouette BEHIND the
    /// blip, so it shows through transparent pixels. `None` when the spPr has
    /// no fill element.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill: Option<Fill>,
    /// `<p:spPr><a:prstGeom prst="…">` preset name (e.g. "roundRect",
    /// "ellipse"). ECMA-376 §20.1.9.18: a picture's preset geometry is its clip
    /// silhouette and the path its border / contour hug. None = plain rectangle
    /// (prst="rect" or no prstGeom). custGeom takes priority when present.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub prst_geom: Option<String>,
    /// Adjust guides from the prstGeom `<a:avLst>` (1/1000-of-a-percent OOXML
    /// units, in `gd@name` declaration order). Index 0 = adj/adj1, 1 = adj2, …
    /// Empty / None → the preset's own declared defaults apply. Carried generically
    /// so any of the 186 presets (not just roundRect) can be reconstructed.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub prst_adjust: Option<Vec<i64>>,
    /// ECMA-376 §20.1.8.55 a:srcRect — source image crop in 1/100000 fractions of
    /// source width/height. Only serialized when any edge is non-zero.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub src_rect: Option<SrcRect>,
    /// Legacy picture opacity. Parsed alphaModFix lives in blip_effects; this
    /// remains empty to avoid modulating later color/alpha replacements twice.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub alpha: Option<f64>,
    /// ECMA-376 §20.1.8.23 `<a:duotone>` recolour effect, resolved to its two
    /// endpoint colours (through the slide's theme palette). `None` = no duotone
    /// (the common case). When set, the renderer remaps the decoded raster along
    /// the `clr1`→`clr2` luminance ramp at decode time (see the shared core
    /// `applyDuotone`), matching PowerPoint's recolour.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub duotone: Option<Duotone>,
    /// CT_Blip pixel effects (ECMA-376 §20.1.8.13: grayscl, biLevel,
    /// clrChange) in document order, with a `Duotone` entry marking where the
    /// `duotone` above applies. Empty (the common case, and any picture with at
    /// most a duotone) keeps the duotone-only decode path.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub blip_effects: Vec<BlipEffect>,
    /// `<p:spPr><a:custGeom>` — custom geometry path used as a clip on the
    /// blitted image. Same shape model as `ShapeElement.cust_geom` (one or more
    /// `<a:path>` whose coordinates are normalized into [0,1] of the bbox).
    /// None when the picture is a plain rectangle.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cust_geom: Option<Vec<Vec<PathCmd>>>,
    /// Drop shadow from spPr > effectLst > outerShdw. ECMA-376 §20.1.8.45.
    /// `p:spPr` is CT_ShapeProperties for pictures too (§19.3.1.37), so the
    /// same effects a shape carries apply to images.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub shadow: Option<Shadow>,
    /// Inner (inset) shadow from spPr > effectLst > innerShdw. §20.1.8.40.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub inner_shadow: Option<Shadow>,
    /// Coloured glow halo from spPr > effectLst > glow. §20.1.8.32.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub glow: Option<Glow>,
    /// Soft (feathered) edge from spPr > effectLst > softEdge. §20.1.8.53.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub soft_edge: Option<SoftEdge>,
    /// Mirrored reflection from spPr > effectLst > reflection. §20.1.8.50.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub reflection: Option<Reflection>,
    /// `<p:spPr><a:scene3d>` (ECMA-376 §20.1.4.1.41 / §20.1.5.5). A `p:pic`'s
    /// `spPr` is `CT_ShapeProperties` (§19.3.1.37), so 3D scenes apply to images
    /// too. When non-identity, the renderer projects the picture through the
    /// camera homography (Phase A).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub scene3d: Option<Scene3d>,
    /// `<p:spPr><a:sp3d>` (ECMA-376 §20.1.5.12). Parsed but not rendered in
    /// Phase A.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sp3d: Option<Sp3d>,
    /// Text of a `p:sp` whose spPr fill is `a:blipFill` (ECMA-376 §20.1.8.14).
    /// The picture above paints the image; this shape carries the same
    /// element's `p:txBody`, laid out in the text frame the `p:sp` defines
    /// (geometry text rectangle, bodyPr insets, autofit, vert, rotation and
    /// placeholder text inheritance). It has no fill, outline, effects or
    /// bevel of its own: those belong to the picture. `None` for a `p:pic`
    /// and for a picture-filled `p:sp` without text.
    /// Serialized as a shape element, with its `"type": "shape"` tag, so the
    /// TypeScript `ShapeElement` consumers read it like any slide shape.
    #[serde(
        default,
        skip_serializing_if = "Option::is_none",
        serialize_with = "serialize_tagged_shape"
    )]
    #[cfg_attr(feature = "schema", schemars(with = "Option<TaggedShapeElement>"))]
    pub text_shape: Option<Box<ShapeElement>>,
}

/// ECMA-376 §19.3.1.17/18 a:audioFile / a:videoFile and the
/// p14:media extension (embed attribute).
/// Represents a p:pic that acts as an audio/video placeholder.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct MediaElement {
    /// `<p:nvPicPr><p:cNvPr @id>` for the media frame.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub id: Option<String>,
    pub x: i64,
    pub y: i64,
    pub width: i64,
    pub height: i64,
    pub rotation: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    /// "audio" or "video"
    pub media_kind: String,
    /// Zip path of the poster image (e.g. "ppt/media/image2.png"). Empty when
    /// the media element has no blipFill poster. Fetched lazily through the
    /// same getMedia API as `media_path` so large posters don't bloat the
    /// parse output's JSON.
    pub poster_path: String,
    /// Poster image MIME type (derived from extension). Empty when no poster.
    pub poster_mime_type: String,
    /// Path inside the pptx zip (e.g. "ppt/media/media2.mp4"). The renderer
    /// uses this with a separate getMedia API to pull bytes lazily, avoiding
    /// the cost of base64-encoding large videos into the parse result.
    pub media_path: String,
    /// Media MIME type (e.g. "audio/mpeg", "video/mp4")
    pub mime_type: String,
}

pub use ooxml_common::fill::{FillRect, TileInfo};

pub use ooxml_common::effect::{Glow, Reflection, Shadow, SoftEdge};

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(tag = "fillType", rename_all = "camelCase")]
pub enum Fill {
    Solid {
        color: String,
    },
    None,
    #[serde(rename_all = "camelCase")]
    Gradient {
        stops: Vec<GradStop>,
        /// degrees, 0 = left→right, 90 = top→bottom
        angle: f64,
        /// "linear" | "radial"
        grad_type: String,
        #[serde(skip_serializing_if = "Option::is_none")]
        scaled: Option<bool>,
        #[serde(skip_serializing_if = "Option::is_none")]
        path: Option<String>,
        #[serde(skip_serializing_if = "Option::is_none")]
        fill_to_rect: Option<FillRect>,
        #[serde(skip_serializing_if = "Option::is_none")]
        tile_rect: Option<FillRect>,
        #[serde(skip_serializing_if = "Option::is_none")]
        flip: Option<String>,
        #[serde(skip_serializing_if = "Option::is_none")]
        rot_with_shape: Option<bool>,
    },
    /// Preset pattern fill — ECMA-376 §20.1.8.40 / §20.1.10.59 (ST_PresetPatternVal).
    #[serde(rename_all = "camelCase")]
    Pattern {
        /// Foreground colour (hex). Used for the "1" pixels of the pattern bitmap.
        fg: String,
        /// Background colour (hex). Used for the "0" pixels.
        bg: String,
        /// Preset value: pct5/pct10/.../horz/vert/cross/diagCross/lgGrid/smGrid etc.
        preset: String,
    },
    /// Image fill — ECMA-376 §20.1.8.14 `a:blipFill`. The referenced blip is
    /// resolved to its embedded zip path + mime at parse time; the renderer
    /// fetches the bytes lazily by path (see `extract_image`) instead of
    /// inlining base64. Both fill-modes are modelled as authored: `stretch`
    /// (§20.1.8.56) records `<a:stretch>` presence and its `fill_rect`; `tile`
    /// (§20.1.8.58) carries a `tile` descriptor. A schema-invalid pair keeps
    /// both (see `parse_blip_fill`).
    #[serde(rename_all = "camelCase")]
    Image {
        /// Embedded zip path of the blip (e.g. "ppt/media/image1.png").
        image_path: String,
        /// MIME type of the blip at `image_path` (e.g. `image/png`).
        mime_type: String,
        #[serde(skip_serializing_if = "Option::is_none")]
        svg_image_path: Option<String>,
        /// The resolution that sizes a tile, stated by a reader
        /// where it is not the picture's own; never `a:blipFill@dpi`.
        #[serde(skip_serializing_if = "Option::is_none")]
        dpi: Option<u32>,
        #[serde(skip_serializing_if = "Option::is_none")]
        rot_with_shape: Option<bool>,
        /// `<a:srcRect>` (§20.1.8.55) source-image crop. Unlike `fill_rect`,
        /// this applies before either stretch or tile placement.
        #[serde(skip_serializing_if = "Option::is_none")]
        src_rect: Option<SrcRect>,
        /// `<a:stretch><a:fillRect>` (§20.1.8.30 CT_RelativeRect). Edge insets
        /// as fractions of the fill region; negative values overscan past the
        /// bounding box. `None` when stretch has no fillRect (= full box) or
        /// the fill-mode is `tile`.
        #[serde(skip_serializing_if = "Option::is_none")]
        fill_rect: Option<FillRect>,
        /// Presence of `<a:stretch>`. False for an omitted fill mode, which
        /// has no schema default; true beside `tile` for a conflicting pair.
        #[serde(skip_serializing_if = "std::ops::Not::not")]
        stretch: bool,
        /// `<a:tile>` (§20.1.8.58). `Some` only when the blipFill is tiled;
        /// `fill_rect` is then `None`.
        #[serde(skip_serializing_if = "Option::is_none")]
        tile: Option<TileInfo>,
        /// Legacy image-fill opacity. Parsed alphaModFix is baked once by
        /// blip_effects; this stays empty for parsed DrawingML.
        #[serde(skip_serializing_if = "Option::is_none")]
        alpha: Option<f64>,
        /// ECMA-376 §20.1.8.23 `<a:duotone>` recolour effect, resolved to its two
        /// endpoint colours through the slide theme (PowerPoint linear tint).
        /// `None` = no duotone. When present the renderer maps the blip's
        /// luminance ramp between the two colours (core `applyDuotone`), matching
        /// how a `<p:pic>` duotone recolours — a shared blip effect that a
        /// picture FILL (§20.1.8.14) may carry just as a picture element can.
        #[serde(skip_serializing_if = "Option::is_none")]
        duotone: Option<Duotone>,
        /// CT_Blip pixel effects in document order (see
        /// `PictureElement::blip_effects`).
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        blip_effects: Vec<BlipEffect>,
    },
}

/// Arrow end descriptor for headEnd / tailEnd on a line.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct ArrowEnd {
    /// OOXML type: "none" | "triangle" | "stealth" | "diamond" | "oval" | "arrow"
    #[serde(rename = "type")]
    pub kind: String,
    /// Width multiplier: "sm" | "med" | "lg"
    pub w: String,
    /// Length multiplier: "sm" | "med" | "lg"
    pub len: String,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct StrokeDashSegment {
    /// Dash length as a multiplier of the rendered line width.
    pub dash: f64,
    /// Gap length as a multiplier of the rendered line width.
    pub space: f64,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct Stroke {
    pub color: String,
    pub width: i64,
    /// Non-solid line paint. Solid lines keep using `color` to preserve the
    /// compact historical wire shape; gradient/pattern lines retain their
    /// authored fill here.
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub fill: Option<Fill>,
    /// OOXML prstDash value: "dash", "dot", "dashDot", "lgDash", "lgDashDot", "sysDash", "sysDot", etc.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub dash_style: Option<String>,
    /// DrawingML custom dash pairs, normalized from percentage to line-width
    /// multipliers. Present values take precedence over `dash_style`.
    #[serde(skip_serializing_if = "Vec::is_empty", default)]
    pub custom_dash: Vec<StrokeDashSegment>,
    /// DrawingML cap normalized to the Canvas vocabulary.
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub line_cap: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub line_join: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub miter_limit: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none", default)]
    pub alignment: Option<String>,
    /// Arrow at the start of the line (headEnd)
    #[serde(skip_serializing_if = "Option::is_none")]
    pub head_end: Option<ArrowEnd>,
    /// Arrow at the end of the line (tailEnd)
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tail_end: Option<ArrowEnd>,
    /// ECMA-376 §20.1.8.42 ST_CompoundLine — "sng" (default) | "dbl" |
    /// "thinThick" | "thickThin" | "tri". None = single line.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cmpd: Option<String>,
}

/// Paint flags of one custGeom path (ECMA-376 20.1.9.15).
#[derive(Serialize, Deserialize, Debug, Clone, PartialEq)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct PathPaint {
    /// ST_PathFillMode (20.1.10.37): `none`, `lighten`, `lightenLess`,
    /// `darken` or `darkenLess`; `None` is `norm`.
    pub fill: Option<String>,
    /// Whether the path is stroked.
    pub stroke: bool,
    /// Canvas fill rule of the path's subpaths: `evenodd` for sources that
    /// fill poly-polygons alternately (OpenDocument shapes, as LibreOffice
    /// draws them); `None` is DrawingML's nonzero.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub fill_rule: Option<String>,
}

/// A single path command inside a custGeom pathLst.
/// Coordinates are normalised to [0.0, 1.0] relative to the path's w/h,
/// so the renderer can map them directly to shape-local pixel coordinates.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(tag = "cmd", rename_all = "camelCase")]
pub enum PathCmd {
    MoveTo {
        x: f64,
        y: f64,
    },
    LineTo {
        x: f64,
        y: f64,
    },
    /// Cubic Bézier: two control points + endpoint
    CubicBezTo {
        x1: f64,
        y1: f64,
        x2: f64,
        y2: f64,
        x: f64,
        y: f64,
    },
    /// Quadratic Bézier: one control point plus endpoint (§20.1.9.21).
    QuadBezTo {
        x1: f64,
        y1: f64,
        x: f64,
        y: f64,
    },
    /// Elliptical arc (all angles in degrees)
    ///
    /// The enum-level `#[serde(tag = ..., rename_all = "camelCase")]` renames the
    /// variant *tag* (`ArcTo` → `arcTo`) but NOT the variant's struct fields, so
    /// a per-variant `rename_all` is required for the multi-word fields. Without
    /// it the JSON carried `st_ang`/`sw_ang`, while the TS `PathCmd`
    /// (core/src/types/common.ts) reads `stAng`/`swAng` — the mismatch left the
    /// angles `undefined`, producing `NaN` coordinates and a missing arc. This
    /// mirrors the per-variant `rename_all` already used by `Fill`, `Bullet`,
    /// and `TextRun`.
    #[serde(rename_all = "camelCase")]
    ArcTo {
        wr: f64,
        hr: f64,
        st_ang: f64,
        sw_ang: f64,
    },
    Close,
}

/// `<a:bodyPr><a:prstTxWarp prst="…">` — WordArt text warp (ECMA-376
/// §20.1.9.19, `ST_TextShapeType`). The preset name (e.g. `"textArchUp"`,
/// `"textWave1"`) selects one of the 40 `presetTextWarpDefinitions.xml`
/// envelopes; `adj` carries the `<a:avLst>` guide values (thousandths of a
/// percent, OOXML convention) in `adj1`, `adj2`, … order. An empty `adj` means
/// the preset's declared defaults apply. Absent (`None`) → no warp.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct TextWarp {
    /// The `prst` attribute, e.g. `"textArchUp"`. Renderer lower-cases it to key
    /// the shared warp-preset table.
    pub preset: String,
    /// `<a:avLst>` adjust values in declaration order (adj1, adj2, …). Empty when
    /// the author supplied no `<a:gd>` overrides, so the preset defaults apply.
    #[serde(skip_serializing_if = "Vec::is_empty", default)]
    pub adj: Vec<i64>,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct TextBody {
    pub vertical_anchor: String,
    pub paragraphs: Vec<Paragraph>,
    pub default_font_size: Option<f64>,
    /// Inherited bold from layout/master lstStyle defRPr (None = not inherited)
    pub default_bold: Option<bool>,
    /// Inherited italic from layout/master lstStyle defRPr (None = not inherited)
    pub default_italic: Option<bool>,
    /// Text insets in EMU. Defaults: lIns=rIns=91440, tIns=bIns=45720
    pub l_ins: i64,
    pub r_ins: i64,
    pub t_ins: i64,
    pub b_ins: i64,
    /// Whether text wraps inside the bounding box ("square") or not ("none")
    pub wrap: String,
    /// Text direction from bodyPr vert attribute: "horz" | "vert" | "vert270" | "eaVert" etc.
    pub vert: String,
    /// Auto-fit mode from bodyPr: "sp" = spAutoFit (shape grows), "norm" = normAutoFit (font shrinks), "none" = noAutofit
    pub auto_fit: String,
    /// `<a:normAutofit fontScale>` (ECMA-376 §21.1.2.1.3) — PowerPoint's stored
    /// pre-computed font-shrink ratio as a fraction (62500 → 0.625). None when
    /// absent; the renderer then re-derives the scale itself.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_scale: Option<f64>,
    /// `<a:normAutofit lnSpcReduction>` — stored line-spacing reduction fraction
    /// (20000 → 0.20). None when absent.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub ln_spc_reduction: Option<f64>,
    /// `<a:bodyPr numCol>` (ECMA-376 §20.1.10.34 / §21.1.2.1.1) — number of
    /// text columns inside the shape. Default 1. PowerPoint distributes
    /// paragraphs across columns left-to-right, top-to-bottom.
    #[serde(skip_serializing_if = "is_one")]
    #[serde(default = "one_u32")]
    pub num_col: u32,
    /// `<a:bodyPr spcCol>` — gap between columns in EMU. Default 0.
    /// Only meaningful when `num_col > 1`.
    #[serde(skip_serializing_if = "is_zero_i64")]
    #[serde(default)]
    pub spc_col: i64,
    /// `<a:bodyPr rtlCol>` (ECMA-376 §21.1.2.1.1) — when true the columns of a
    /// multi-column text body are laid out right-to-left. Default false. Only
    /// meaningful when `num_col > 1`.
    #[serde(skip_serializing_if = "is_false")]
    #[serde(default)]
    pub rtl_col: bool,
    /// `<a:bodyPr spcFirstLastPara>` (ECMA-376 §21.1.2.1.1) — whether the
    /// space before of the first paragraph and the space after of the last
    /// paragraph are respected. Default false: both edges are suppressed.
    #[serde(skip_serializing_if = "is_false")]
    #[serde(default)]
    pub spc_first_last_para: bool,
    /// `<a:bodyPr anchorCtr>` (ECMA-376 §21.1.2.1.1) — centre the text block
    /// perpendicular to the anchor. Default false.
    #[serde(skip_serializing_if = "is_false")]
    #[serde(default)]
    pub anchor_ctr: bool,
    /// Effective `<a:bodyPr compatLnSpc>` (ECMA-376 §21.1.2.1.1) after the
    /// slide → layout → master placeholder cascade. None when no level
    /// authors it. Only `Some(false)` changes layout (see the renderer's
    /// PowerPoint line model): PowerPoint renders an omitted value and `1`
    /// identically.
    #[serde(skip_serializing_if = "Option::is_none")]
    #[serde(default)]
    pub compat_ln_spc: Option<bool>,
    /// `<a:bodyPr><a:prstTxWarp>` — WordArt text warp (ECMA-376 §20.1.9.19).
    /// None when the body has no warp (the common case), so existing text bodies
    /// serialize byte-identically. When present the renderer maps each glyph
    /// through the preset's envelope instead of laying the text out flat.
    #[serde(skip_serializing_if = "Option::is_none")]
    #[serde(default)]
    pub text_warp: Option<TextWarp>,
    /// Shrink on overflow without a stored scale (ODF 1.3 Part 3 §20.358
    /// `style:shrink-to-fit`): the renderer derives the largest font scale
    /// at which the text fits the frame, as LibreOffice Impress does. DrawingML
    /// sources never set it (PowerPoint applies only a stored `fontScale`).
    #[serde(skip_serializing_if = "is_false")]
    #[serde(default)]
    pub shrink_on_overflow: bool,
}

pub fn one_u32() -> u32 {
    1
}

pub fn is_one(n: &u32) -> bool {
    *n == 1
}

pub fn is_zero_i64(n: &i64) -> bool {
    *n == 0
}

pub fn is_false(b: &bool) -> bool {
    !*b
}

/// Bullet / list-item marker for a paragraph
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(tag = "type", rename_all = "camelCase")]
pub enum Bullet {
    /// Explicitly no bullet (buNone)
    None,
    /// No bullet element present – inherit from layout/master
    Inherit,
    /// Character bullet (buChar)
    #[serde(rename_all = "camelCase")]
    Char {
        #[serde(rename = "char")]
        ch: String,
        color: Option<String>,
        /// Size as % of text size (100.0 = same size)
        size_pct: Option<f64>,
        /// `<a:buSzPts>` (ECMA-376 §21.1.2.4.10) — an ABSOLUTE marker size in
        /// points (18.0 = 18pt), independent of the run size. Mutually exclusive
        /// with `size_pct` (both are the one `EG_TextBulletSize` choice). Omitted
        /// from the JSON when absent (serde skip), so existing bullets that carry
        /// no `buSzPts` serialize byte-identically.
        #[serde(skip_serializing_if = "Option::is_none")]
        #[serde(default)]
        size_pts: Option<f64>,
        font_family: Option<String>,
    },
    /// Auto-numbered bullet (buAutoNum)
    #[serde(rename_all = "camelCase")]
    AutoNum {
        num_type: String,
        start_at: Option<u32>,
        /// `<a:buClr>` (ECMA-376 §21.1.2.4.4) — the marker colour. `None` means
        /// no explicit buClr, so the renderer falls back to the buClrTx default
        /// (§21.1.2.4.5 — the first run's colour). Always serialized (like the
        /// `Char` variant's `color`) so the TS side sees a stable `color` key.
        color: Option<String>,
        /// `<a:buSzPct>` as a percentage of the first run's text size.
        size_pct: Option<f64>,
        /// `<a:buSzPts>` as an absolute marker size in points.
        #[serde(skip_serializing_if = "Option::is_none")]
        #[serde(default)]
        size_pts: Option<f64>,
        /// Explicit `<a:buFont typeface>`; None means follow the first run.
        font_family: Option<String>,
    },
    /// Picture bullet (buBlip) — ECMA-376 §21.1.2.4.2 `<a:buBlip><a:blip
    /// r:embed="rIdN"/></a:buBlip>`. The `r:embed` is resolved to the blip's
    /// embedded **zip path** (e.g. "ppt/media/image1.png") + mime at parse time,
    /// exactly like `Fill::Image`; the renderer fetches the bytes lazily by path.
    /// `size_pct` carries `<a:buSzPct>` (§21.1.2.4.9) as a fraction of 100 (e.g.
    /// 80.0 = 80% of the text size); None means the spec default of 100%.
    #[serde(rename_all = "camelCase")]
    Blip {
        /// Embedded zip path of the bullet image (e.g. "ppt/media/image1.png").
        image_path: String,
        /// MIME type of the blip at `image_path` (e.g. `image/png`).
        mime_type: String,
        /// `<a:buSzPct val>` as a percentage (100.0 = same size as text). None
        /// when no explicit `<a:buSzPct>` is present (renderer uses 100%).
        size_pct: Option<f64>,
        /// `<a:buSzPts val>` (ECMA-376 §21.1.2.4.10) — an ABSOLUTE marker size in
        /// points, independent of the text size. Mutually exclusive with
        /// `size_pct`. Omitted from the JSON when absent (serde skip).
        #[serde(skip_serializing_if = "Option::is_none")]
        #[serde(default)]
        size_pts: Option<f64>,
    },
}

/// A tab stop defined in a paragraph's pPr > tabLst.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct TabStop {
    /// Position in EMU from the left edge of the text area (after lIns)
    pub pos: i64,
    /// Alignment: "l" | "r" | "ctr" | "dec"
    pub algn: String,
}

/// Inline MCE recovery retains one alternative for the complete selected run
/// range [start, end), not one copy per equation (ECMA-376 Part 3 §§9.3–9.4).
/// Requires-based selection is normative; conversion-failure recovery is library
/// policy. Only the authored fallback's plain text is retained here.
/// Nested alternatives are emitted inner first, so equal ranges end with the
/// outermost alternative.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct InlineEquationFallback {
    pub start: usize,
    pub end: usize,
    pub text: String,
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct Paragraph {
    pub alignment: String,
    /// Left margin in EMU
    pub mar_l: i64,
    /// Right margin in EMU
    pub mar_r: i64,
    /// First-line indent in EMU (negative = hanging indent for bullets)
    pub indent: i64,
    /// `<a:spcBef><a:spcPts val>` (ECMA-376 §21.1.2.2.10, §21.1.2.3.12) in
    /// hundredths of a point. Mutually exclusive with `space_before_pct`.
    pub space_before: Option<i64>,
    /// `<a:spcAft><a:spcPts val>` (ECMA-376 §21.1.2.2.9) in hundredths of a
    /// point. Mutually exclusive with `space_after_pct`.
    pub space_after: Option<i64>,
    /// `<a:spcBef><a:spcPct val>` (ECMA-376 §21.1.2.2.10, §21.1.2.3.11) in
    /// thousandths of a percent (100000 = one line) of the text size of the
    /// line it precedes. The spacing choice is exclusive: at most one of
    /// `space_before` / `space_before_pct` is set.
    #[serde(skip_serializing_if = "Option::is_none")]
    #[serde(default)]
    pub space_before_pct: Option<f64>,
    /// `<a:spcAft><a:spcPct val>` (ECMA-376 §21.1.2.2.9, §21.1.2.3.11), in
    /// the same unit, of the text size of the paragraph's last line.
    #[serde(skip_serializing_if = "Option::is_none")]
    #[serde(default)]
    pub space_after_pct: Option<f64>,
    pub space_line: Option<SpaceLine>,
    /// List nesting level (0–8)
    pub lvl: u32,
    pub bullet: Bullet,
    /// Paragraph-level default run properties (from pPr > defRPr)
    pub def_font_size: Option<f64>,
    pub def_color: Option<String>,
    pub def_bold: Option<bool>,
    pub def_italic: Option<bool>,
    pub def_font_family: Option<String>,
    /// Stops from the nearest authored tabLst in the paragraph's style cascade.
    pub tab_stops: Vec<TabStop>,
    /// Resolved defTabSz (ECMA-376 §21.1.2.2.7), in EMU. Zero disables the
    /// grid. None uses PowerPoint's 1-inch (914400 EMU) default.
    #[serde(skip_serializing_if = "Option::is_none")]
    #[serde(default)]
    pub def_tab_sz: Option<i64>,
    /// ECMA-376 §21.1.2.2.7 `<a:pPr rtl="1">` — right-to-left paragraph.
    /// When true and no explicit `algn`, the default alignment flips from
    /// "l" to "r". Carried through so the renderer can also flow runs RTL
    /// when bidi shaping is added.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub rtl: bool,
    /// ECMA-376 §21.1.2.2.7 `<a:pPr eaLnBrk>` — whether an East Asian word may
    /// be broken at a line wrap. xsd:boolean, default true when the attribute is
    /// omitted. true → CJK may break at character boundaries (kinsoku rules);
    /// false → an East Asian word must NOT be split mid-character. Resolved
    /// through the paragraph → body/list-style → layout/master cascade, mirroring
    /// `alignment`, so the renderer receives the effective value.
    pub ea_ln_brk: bool,
    /// ECMA-376 §21.1.2.2.7 `<a:pPr fontAlgn>` after the paragraph →
    /// body lstStyle → layout/master cascade (the same tiers as `ea_ln_brk`).
    /// Only `"t"`, `"ctr"` and `"b"` are emitted: an omitted value, `"auto"`
    /// and `"base"` lay out identically in PowerPoint (#1619 controls), so the
    /// renderer treats `None` as baseline alignment.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_algn: Option<String>,
    pub runs: Vec<TextRun>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub math_fallbacks: Vec<InlineEquationFallback>,
    /// Formatting at the insertion point after the last character.  It is
    /// never merged into existing a:r/a:fld runs (ECMA-376 §21.1.2.2.2).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub end_run_properties: Option<Box<TextRunData>>,
}

// serde-facing parser output enum; same rationale as SlideElement — the Text
// variant is the common case and boxing it would add an allocation per run with
// no meaningful gain on this parse-once-then-serialize type.
#[allow(clippy::large_enum_variant)]
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(tag = "type", rename_all = "camelCase")]
pub enum TextRun {
    Text(TextRunData),
    /// CT_TextLineBreak.rPr formats the break's line box.  It is separate from
    /// endParaRPr, which describes the trailing insertion point.
    #[serde(rename_all = "camelCase")]
    Break {
        #[serde(skip_serializing_if = "Option::is_none")]
        font_size: Option<f64>,
        #[serde(skip_serializing_if = "Option::is_none")]
        font_family: Option<String>,
        #[serde(skip_serializing_if = "Option::is_none")]
        bold: Option<bool>,
        #[serde(skip_serializing_if = "Option::is_none")]
        italic: Option<bool>,
        #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
        character_attributes: BTreeMap<String, String>,
        #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
        character_child_attributes: BTreeMap<String, BTreeMap<String, String>>,
    },
    /// An OMML equation embedded in the paragraph (ECMA-376 §22.1). PowerPoint
    /// stores these as `a14:m` inside `mc:AlternateContent`. `display` is true
    /// for an equation alone on its line, false for one beside text.
    #[serde(rename_all = "camelCase")]
    Math {
        /// Legacy per-equation preview; newly parsed inline MCE alternatives use
        /// Paragraph.math_fallbacks to preserve the complete branch boundary.
        #[serde(default, skip_serializing_if = "Option::is_none")]
        fallback_text: Option<String>,
        nodes: Vec<MathNode>,
        display: bool,
        /// §22.1.2.88 `m:jc` of the display equation; private wire.
        #[serde(rename = "__jc", default, skip_serializing_if = "Option::is_none")]
        jc: Option<String>,
        /// Not the first equation of its `m:oMathPara`, so a line starts here;
        /// private wire.
        #[serde(
            rename = "__continues",
            default,
            skip_serializing_if = "std::ops::Not::not"
        )]
        continues: bool,
        /// Paragraph default run size (pt) if declared; None → renderer inherits.
        #[serde(skip_serializing_if = "Option::is_none")]
        font_size: Option<f64>,
        /// Equation run colour (hex, no '#') from the math run's rPr solidFill;
        /// None → renderer uses the paragraph/body default colour.
        #[serde(skip_serializing_if = "Option::is_none")]
        color: Option<String>,
    },
}

#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct TextRunData {
    pub text: String,
    /// None = not set (inherit from paragraph/body/layout defaults); Some(true/false) = explicit
    pub bold: Option<bool>,
    /// None = not set; Some(true/false) = explicit
    pub italic: Option<bool>,
    pub underline: bool,
    /// OOXML rPr @u value when explicit and != "sng" — e.g. "dbl", "dotted",
    /// "dash", "wavy", "heavy", "dotDash", … None means either no underline
    /// or the default single-line style (rPr @u = "sng" or unset truthy).
    /// ECMA-376 §21.1.2.3.9 (`rPr@u`); ST_TextUnderlineType §20.1.10.82.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub underline_style: Option<String>,
    /// Solid underline colour from rPr > uFill > solidFill. None also covers
    /// patterned uFill and uFillTx, which follows the glyph paint.
    /// ECMA-376 §21.1.2.3.12 (CT_TextUnderlineFillGroupWrapper).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub underline_color: Option<String>,
    /// Explicit rPr > uFill paint. uFillTx and absence follow the glyph fill.
    /// ECMA-376 §21.1.2.3.12–13 (EG_TextUnderlineFill).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub underline_fill: Option<Fill>,
    /// a:uLn line style, separately inherited from a:uFill and glyph fill.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub underline_line: Option<TextOutline>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub underline_line_no_fill: bool,
    /// true when strike == "sngStrike" or "dblStrike"
    pub strikethrough: bool,
    /// true only when strike == "dblStrike" (renderer draws two parallel lines)
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub strike_double: bool,
    pub font_size: Option<f64>,
    pub color: Option<String>,
    /// ECMA-376 §21.1.2.3.9 permits a DrawingML fill choice.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub pattern_fill: Option<Fill>,
    /// Complete inherited DrawingML glyph fill choice.  The canvas currently
    /// paints solid/pattern/noFill; retaining the authored gradient/blip/group
    /// choice prevents the parser from silently losing the style cascade.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub glyph_fill: Option<Fill>,
    /// Explicit noFill suppresses glyphs while retaining advance.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub no_fill: bool,
    pub font_family: Option<String>,
    /// East Asian face after the ea cascade and the theme script font of the
    /// run language (issue #1627). None = the slot has no face: the renderer
    /// applies PowerPoint's application default, not the Latin face.
    /// ECMA-376 §21.1.2.3.3 (CT_TextFont, ea variant).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_family_ea: Option<String>,
    /// Complex-script face from a:cs, after the run-property cascade.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_family_cs: Option<String>,
    /// Symbol font family from rPr > sym (resolved through the theme).
    /// Renderer uses this for symbol-range PUA glyphs (U+F0xx).
    /// ECMA-376 §21.1.2.3.10 (CT_TextFont, sym variant).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_family_sym: Option<String>,
    /// Cascaded run language (`rPr@lang`, ECMA-376 §21.1.2.3.9) after list
    /// styles, paragraph defaults and the run. It selected the theme script
    /// fonts already resolved into the three face slots (issue #1627).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub lang: Option<String>,
    /// Cascaded alternate language (`rPr@altLang`).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub alt_lang: Option<String>,
    /// Baseline shift in thousandths of a point. Positive = superscript, negative = subscript.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub baseline: Option<i32>,
    /// Capitalisation from `rPr@cap` — ECMA-376 §21.1.2.3.9;
    /// ST_TextCapsType §20.1.10.64.
    /// "none" | "small" | "all". None = inherit / no transform.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub caps: Option<String>,
    /// Letter spacing in points after normalizing DrawingML `rPr@spc` from
    /// unitless hundredths of a point or `ST_UniversalMeasure` (ECMA-376
    /// §21.1.2.3.9; ST_TextPoint §20.1.10.74). Positive = looser, negative = tighter.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub letter_spacing: Option<f64>,
    /// Set for OOXML field elements (e.g. "slidenum" for slide number fields)
    pub field_type: Option<String>,
    /// Hyperlink target resolved from rPr > hlinkClick @r:id via slide _rels.
    /// For an EXTERNAL link this is the URL; for an INTERNAL slide-jump it is the
    /// resolved internal part name (e.g. "../slides/slide3.xml", TargetMode=Internal).
    /// None for runs without a:hlinkClick. ECMA-376 §21.1.2.3.5 (CT_Hyperlink).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink: Option<String>,
    /// Office hlinkClr="tx" extension on hlinkClick: retain the authored text
    /// fill after applying a hyperlink. Without it PowerPoint uses link colour.
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    pub hyperlink_uses_text_fill: bool,
    /// Raw `<a:hlinkClick @action>` string (e.g. "ppaction://hlinksldjump")
    /// when present. Its presence marks the link as an INTERNAL PowerPoint
    /// action (slide jump / first / last / ...) rather than an external URL;
    /// `hyperlink` then holds the resolved internal part name for a slide jump.
    /// None when the hlinkClick has no @action. ECMA-376 §21.1.2.3.5.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink_action: Option<String>,
    /// Mouse-over hyperlink target from the inherited hlinkMouseOver child.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink_mouse_over: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hyperlink_mouse_over_action: Option<String>,
    /// ECMA-376 §20.1.8.45 (CT_OuterShadowEffect) — drop shadow on this run's
    /// glyphs from `<a:rPr><a:effectLst><a:outerShdw>`. Distinct from the
    /// shape-level shadow on `spPr`. None = no shadow on the run.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub shadow: Option<Shadow>,
    /// ECMA-376 §20.1.8.50 (CT_ReflectionEffect) — mirrored reflection of this
    /// run's glyphs from `<a:rPr><a:effectLst><a:reflection>`.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub reflection: Option<Reflection>,
    /// ECMA-376 §20.1.2.2.24 (CT_TextOutlineEffect) — text glyph outline from
    /// `<a:rPr><a:ln w="EMU"><a:solidFill>...`. None = no outline; renderer
    /// just fillText. When set the renderer also strokeText with the given
    /// width (EMU) and colour.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub outline: Option<TextOutline>,
    /// ECMA-376 §21.1.2.3.4 — text highlight (marker) colour from
    /// `<a:rPr><a:highlight>`. The DrawingML highlight is a full CT_Color (any
    /// srgbClr / schemeClr / sysClr / prstClr + transforms), NOT the fixed
    /// 16-name enum WordprocessingML uses — so it resolves through the same
    /// colour pipeline as solidFill. Resolved hex without `#` (6-char opaque,
    /// or 8-char RRGGBBAA when an alpha transform applies). None = no
    /// highlight; renderer draws no background box.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub highlight: Option<String>,
    /// Resolved CT_TextCharacterProperties attributes (editing diagnostics
    /// dirty/err excluded).  The parser retains attributes not yet consumed by
    /// canvas so every run and field has the same effective inheritance state.
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub character_attributes: BTreeMap<String, String>,
    /// Direct CT_TextCharacterProperties child attributes, with the nearest
    /// schema choice selected and same-child attributes merged individually.
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub character_child_attributes: BTreeMap<String, BTreeMap<String, String>>,
}

/// Run-level text outline (`<a:rPr><a:ln>`). The width is the OOXML EMU
/// value (`w` attribute, 12700 EMU = 1 pt); the renderer converts to px.
#[derive(Serialize, Deserialize, Debug, Clone)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct TextOutline {
    /// Outline width in EMU.
    pub width: i64,
    /// Resolved hex colour (no `#`). None = inherit from text fill.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub color: Option<String>,
    /// Authored a:ln fill. Kept separately from `color` so gradient and
    /// pattern strokes retain their complete DrawingML paint.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill: Option<Fill>,
}

#[derive(Clone, Debug, Default, Serialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
pub struct Transform {
    pub x: i64,
    pub y: i64,
    pub cx: i64,
    pub cy: i64,
    /// Degrees, clockwise
    pub rot: f64,
    pub flip_h: bool,
    pub flip_v: bool,
}

#[derive(Clone, Debug, Default)]
pub struct GroupTransform {
    pub x: i64,
    pub y: i64,
    pub cx: i64,
    pub cy: i64,
    pub ch_x: i64,
    pub ch_y: i64,
    pub ch_cx: i64,
    pub ch_cy: i64,
    pub flip_h: bool,
    pub flip_v: bool,
    /// Group rotation in degrees, clockwise
    pub rot: f64,
}

impl GroupTransform {
    pub fn apply_to_transform(&self, t: Transform) -> Transform {
        let mapped = DrawingGroupTransform::from_group(DrawingGroupSpec {
            off_x: self.x as f64,
            off_y: self.y as f64,
            ext_x: self.cx as f64,
            ext_y: self.cy as f64,
            child_off_x: self.ch_x as f64,
            child_off_y: self.ch_y as f64,
            child_ext_x: self.ch_cx as f64,
            child_ext_y: self.ch_cy as f64,
            rotation_degrees: self.rot,
            flip_h: self.flip_h,
            flip_v: self.flip_v,
        })
        .apply_rect(DrawingRect {
            x: t.x as f64,
            y: t.y as f64,
            width: t.cx as f64,
            height: t.cy as f64,
            rotation_degrees: t.rot,
            flip_h: t.flip_h,
            flip_v: t.flip_v,
        });
        Transform {
            x: mapped.x.round() as i64,
            y: mapped.y.round() as i64,
            cx: mapped.width.round() as i64,
            cy: mapped.height.round() as i64,
            rot: mapped.rotation_degrees,
            flip_h: mapped.flip_h,
            flip_v: mapped.flip_v,
        }
    }
}

/// Wire schema of a nested shape written by `serialize_tagged_shape`.
#[cfg(feature = "schema")]
#[derive(schemars::JsonSchema)]
#[allow(dead_code)]
struct TaggedShapeElement {
    r#type: ShapeElementTag,
    #[serde(flatten)]
    shape: ShapeElement,
}

#[cfg(feature = "schema")]
#[derive(schemars::JsonSchema)]
#[serde(rename_all = "camelCase")]
#[allow(dead_code)]
enum ShapeElementTag {
    Shape,
}

/// Serialize a nested shape with the `SlideElement` tag (`"type": "shape"`)
/// that every top-level shape carries.
fn serialize_tagged_shape<S: serde::Serializer>(
    shape: &Option<Box<ShapeElement>>,
    serializer: S,
) -> Result<S::Ok, S::Error> {
    #[derive(Serialize)]
    struct Tagged<'a> {
        #[serde(rename = "type")]
        kind: &'static str,
        #[serde(flatten)]
        shape: &'a ShapeElement,
    }
    match shape {
        Some(shape) => serializer.serialize_some(&Tagged {
            kind: "shape",
            shape,
        }),
        None => serializer.serialize_none(),
    }
}

pub fn apply_group_transform_to_element(el: &mut SlideElement, gt: &GroupTransform) {
    match el {
        SlideElement::Shape(s) => {
            if let Some(fallback) = &mut s.math_fallback {
                for element in &mut fallback.elements {
                    apply_group_transform_to_element(element, gt);
                }
            }
            let t = Transform {
                x: s.x,
                y: s.y,
                cx: s.width,
                cy: s.height,
                rot: s.rotation,
                flip_h: s.flip_h,
                flip_v: s.flip_v,
            };
            let nt = gt.apply_to_transform(t);
            s.x = nt.x;
            s.y = nt.y;
            s.width = nt.cx;
            s.height = nt.cy;
            s.rotation = nt.rot;
            s.flip_h = nt.flip_h;
            s.flip_v = nt.flip_v;
            // Transform the explicit text frame in lock-step. It is axis-aligned
            // in local coords; pass rot=0/flip=false so it only translates+scales
            // (SmartArt drawings that carry txXfrm are not nested in rotated groups).
            if let Some(tr) = &mut s.text_rect {
                let tt = Transform {
                    x: tr.x,
                    y: tr.y,
                    cx: tr.width,
                    cy: tr.height,
                    rot: 0.0,
                    flip_h: false,
                    flip_v: false,
                };
                let ntt = gt.apply_to_transform(tt);
                tr.x = ntt.x;
                tr.y = ntt.y;
                tr.width = ntt.cx;
                tr.height = ntt.cy;
            }
        }
        SlideElement::Picture(p) => {
            let t = Transform {
                x: p.x,
                y: p.y,
                cx: p.width,
                cy: p.height,
                rot: p.rotation,
                flip_h: p.flip_h,
                flip_v: p.flip_v,
            };
            let nt = gt.apply_to_transform(t);
            p.x = nt.x;
            p.y = nt.y;
            p.width = nt.cx;
            p.height = nt.cy;
            p.rotation = nt.rot;
            p.flip_h = nt.flip_h;
            p.flip_v = nt.flip_v;
            // The text of a picture-filled p:sp shares the picture's frame:
            // map it through the same group transform as a shape.
            if let Some(text) = p.text_shape.take() {
                let mut text = SlideElement::Shape(*text);
                apply_group_transform_to_element(&mut text, gt);
                if let SlideElement::Shape(text) = text {
                    p.text_shape = Some(Box::new(text));
                }
            }
        }
        SlideElement::Table(tbl) => {
            if let Some(fallback) = &mut tbl.math_fallback {
                for element in &mut fallback.elements {
                    apply_group_transform_to_element(element, gt);
                }
            }
            // If the table has no xfrm (zero dimensions), it fills the group's child space.
            let (ex, ey, ecx, ecy) = if tbl.width == 0 && tbl.height == 0 {
                (gt.ch_x, gt.ch_y, gt.ch_cx, gt.ch_cy)
            } else {
                (tbl.x, tbl.y, tbl.width, tbl.height)
            };
            let t = Transform {
                x: ex,
                y: ey,
                cx: ecx,
                cy: ecy,
                rot: tbl.rotation,
                flip_h: tbl.flip_h,
                flip_v: tbl.flip_v,
            };
            let nt = gt.apply_to_transform(t);
            tbl.x = nt.x;
            tbl.y = nt.y;
            tbl.width = nt.cx;
            tbl.height = nt.cy;
            tbl.rotation = nt.rot;
            tbl.flip_h = nt.flip_h;
            tbl.flip_v = nt.flip_v;
        }
        SlideElement::Chart(chart) => {
            // If the chart graphicFrame has no xfrm (zero dimensions), it fills the group's child space.
            let (ex, ey, ecx, ecy) = if chart.width == 0 && chart.height == 0 {
                (gt.ch_x, gt.ch_y, gt.ch_cx, gt.ch_cy)
            } else {
                (chart.x, chart.y, chart.width, chart.height)
            };
            let t = Transform {
                x: ex,
                y: ey,
                cx: ecx,
                cy: ecy,
                rot: chart.rotation,
                flip_h: chart.flip_h,
                flip_v: chart.flip_v,
            };
            let nt = gt.apply_to_transform(t);
            chart.x = nt.x;
            chart.y = nt.y;
            chart.width = nt.cx;
            chart.height = nt.cy;
            chart.rotation = nt.rot;
            chart.flip_h = nt.flip_h;
            chart.flip_v = nt.flip_v;
        }
        SlideElement::Media(m) => {
            let t = Transform {
                x: m.x,
                y: m.y,
                cx: m.width,
                cy: m.height,
                rot: m.rotation,
                flip_h: m.flip_h,
                flip_v: m.flip_v,
            };
            let nt = gt.apply_to_transform(t);
            m.x = nt.x;
            m.y = nt.y;
            m.width = nt.cx;
            m.height = nt.cy;
            m.rotation = nt.rot;
            m.flip_h = nt.flip_h;
            m.flip_v = nt.flip_v;
        }
    }
}

#[derive(Serialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct PresentationBootstrap {
    pub slide_count: usize,
    pub slide_width: i64,
    pub slide_height: i64,
    pub default_text_color: Option<String>,
    pub major_font: Option<String>,
    pub minor_font: Option<String>,
    pub hlink_color: Option<String>,
    pub fol_hlink_color: Option<String>,
    pub embedded_fonts: Vec<PptxEmbeddedFontRef>,
    pub slides: Vec<BootstrapSlide>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct PptxEmbeddedFontRef {
    pub font_name: String,
    pub style: EmbeddedFontStyle,
    pub part_path: String,
    pub content_type: String,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub enum EmbeddedFontStyle {
    Regular,
    Bold,
    Italic,
    BoldItalic,
}

#[derive(Serialize)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct BootstrapSlide {
    pub index: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub part_name: Option<String>,
}
