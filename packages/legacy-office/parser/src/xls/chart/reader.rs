//! Bounded reader for one BIFF8 chart substream (MS-XLS 2.1.7.20.1). It keeps
//! the records the projection needs in typed form and never interprets
//! formulas: series content comes from the chart data cache (2.2.3.2).
use super::super::shapes::txo_content;
use super::super::{u16_at, u32_at, unsupported, Record};
use super::checksum;
use std::collections::BTreeMap;

const MAX_SERIES: usize = 255;
const MAX_POINTS: usize = 32_000;
const MAX_DEPTH: usize = 32;
const MAX_TEXT_BYTES: usize = 1 << 20;
const MAX_XML_BYTES: usize = 1 << 20;

/// Record identifiers (MS-XLS 2.3).
mod id {
    pub const BOF: u16 = 0x0809;
    pub const EOF: u16 = 0x000a;
    pub const CONTINUE: u16 = 0x003c;
    pub const MSO_DRAWING: u16 = 0x00ec;
    pub const TXO: u16 = 0x01b6;
    pub const CHART: u16 = 0x1002;
    pub const SERIES: u16 = 0x1003;
    pub const DATA_FORMAT: u16 = 0x1006;
    pub const LINE_FORMAT: u16 = 0x1007;
    pub const MARKER_FORMAT: u16 = 0x1009;
    pub const AREA_FORMAT: u16 = 0x100a;
    pub const PIE_FORMAT: u16 = 0x100b;
    pub const ATTACHED_LABEL: u16 = 0x100c;
    pub const SERIES_TEXT: u16 = 0x100d;
    pub const FONT: u16 = 0x0031;
    pub const FONT_X: u16 = 0x1026;
    pub const AL_RUNS: u16 = 0x1050;
    pub const DEFAULT_TEXT: u16 = 0x1024;
    pub const CHART_FORMAT: u16 = 0x1014;
    pub const LEGEND: u16 = 0x1015;
    pub const BAR: u16 = 0x1017;
    pub const LINE: u16 = 0x1018;
    pub const PIE: u16 = 0x1019;
    pub const AREA: u16 = 0x101a;
    pub const SCATTER: u16 = 0x101b;
    pub const CRT_LINE: u16 = 0x101c;
    pub const AXIS: u16 = 0x101d;
    pub const TICK: u16 = 0x101e;
    pub const VALUE_RANGE: u16 = 0x101f;
    pub const CAT_SER_RANGE: u16 = 0x1020;
    pub const AXIS_LINE: u16 = 0x1021;
    pub const IFMT_RECORD: u16 = 0x104e;
    pub const TEXT: u16 = 0x1025;
    pub const OBJECT_LINK: u16 = 0x1027;
    pub const FRAME: u16 = 0x1032;
    pub const POS: u16 = 0x104f;
    pub const BEGIN: u16 = 0x1033;
    pub const END: u16 = 0x1034;
    pub const PLOT_AREA: u16 = 0x1035;
    pub const DROP_BAR: u16 = 0x103d;
    pub const CHART3D: u16 = 0x103a;
    pub const CHART3D_BAR_SHAPE: u16 = 0x105f;
    pub const RADAR: u16 = 0x103e;
    pub const SURF: u16 = 0x103f;
    pub const RADAR_AREA: u16 = 0x1040;
    pub const AXIS_PARENT: u16 = 0x1041;
    pub const SHT_PROPS: u16 = 0x1044;
    pub const SER_TO_CRT: u16 = 0x1045;
    pub const SER_PARENT: u16 = 0x104a;
    pub const BRAI: u16 = 0x1051;
    pub const SER_FMT: u16 = 0x105d;
    pub const BOP_POP: u16 = 0x1061;
    pub const AXC_EXT: u16 = 0x1062;
    pub const SI_INDEX: u16 = 0x1065;
    pub const GEL_FRAME: u16 = 0x1066;
    pub const BLANK: u16 = 0x0201;
    pub const NUMBER: u16 = 0x0203;
    pub const LABEL: u16 = 0x0204;
    pub const BOOL_ERR: u16 = 0x0205;
    pub const CAT_LAB: u16 = 0x0856;
    pub const DATA_LAB_EXT_CONTENTS: u16 = 0x086b;
    pub const CRT_LAYOUT12: u16 = 0x089d;
    pub const CRT_LAYOUT12A: u16 = 0x08a7;
    pub const CRT_ML_FRT: u16 = 0x089e;
    pub const SHAPE_PROPS_STREAM: u16 = 0x08a4;
    pub const CONTINUE_FRT12: u16 = 0x087f;
}

/// Scatter (MS-XLS 2.4.243) of a bubble chart group.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct Bubbles {
    pub size_ratio: u16,
    /// wBubbleSize: 1 the area, 2 the width.
    pub represents: u16,
    pub show_negative: bool,
}

/// Chart group type from the CRT rule (2.1.7.20.1).
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum GroupKind {
    Bar {
        horizontal: bool,
        stacked: bool,
        percent: bool,
        gap: u16,
        /// As c:overlap counts: pcOverlap (MS-XLS 2.4.15) with the other sign.
        overlap: i16,
    },
    Line {
        stacked: bool,
        percent: bool,
    },
    Area {
        stacked: bool,
        percent: bool,
    },
    Pie {
        start_angle: u16,
        hole: u16,
    },
    Scatter {
        bubbles: Option<Bubbles>,
    },
    Radar {
        filled: bool,
    },
    Surface {
        wireframe: bool,
    },
    OfPie,
}

#[derive(Debug, Clone)]
pub(crate) struct Group {
    pub kind: GroupKind,
    /// Zero-based AxisParent ordinal (0 primary, 1 secondary).
    pub axis_group: usize,
    pub varied_colors: bool,
    pub three_d: Option<ThreeD>,
    pub legend: Option<Legend>,
    /// Group-level default series format (SS in the CRT rule).
    pub default_format: Option<Format>,
    /// Number formats of the group's default data label texts, by DefaultText
    /// id: 0 for labels without a value or percentage, 1 for labels with one.
    pub label_formats: [Option<NumberFormat>; 2],
    /// CrtLine.id 1: the high-low lines.
    pub high_low_lines: Option<Format>,
    /// DropBar.pcGap and the format of the up bars, then of the down bars.
    pub drop_bars: Vec<(u16, Format)>,
}

/// MS-XLS 2.4.46 Chart3d. Keep automatic-height provenance rather than
/// treating the stored resolved height as an authored scene ratio.
#[derive(Debug, Clone, Copy)]
pub(crate) struct ThreeD {
    pub rotation_y: u16,
    pub rotation_x: i16,
    pub perspective: u16,
    pub height: u16,
    pub depth: u16,
    pub gap: u16,
    pub flags: u16,
}

impl ThreeD {
    /// The chain of View 3-D properties (CrtMlFrt, 2.4.70, with xmltkParent
    /// 0x0037). For horizontal bars Chart3d holds only right-angle axes turned
    /// by 0 to 44 degrees; Excel stores any other view here. MS-XLS 2.5.326 has
    /// XmlTkRAngAxOffFrt repeat fPerspective = 1, but the files Excel writes
    /// have it beside fPerspective = 0, which it overrides.
    /// XmlTkHeightPercent only repeats an automatic pcHeight.
    fn apply_overrides(&mut self, data: &[u8]) {
        for (tag, value) in chain_tokens(data, 0x37) {
            let signed = value as i32;
            match tag {
                0x4d if value <= 200 => self.perspective = value as u16,
                0x4e if (-90..=90).contains(&signed) => self.rotation_x = signed as i16,
                0x4f if value <= 360 => self.rotation_y = value as u16,
                0x50 if value != 0 => self.flags |= 1,
                _ => {}
            }
        }
    }
}

fn three_d(data: &[u8]) -> Result<ThreeD, String> {
    if data.len() != 14 {
        return Err(unsupported("invalid BIFF Chart3d size"));
    }
    let view = ThreeD {
        rotation_y: u16_at(data, 0)?,
        rotation_x: u16_at(data, 2)? as i16,
        perspective: u16_at(data, 4)?,
        height: u16_at(data, 6)?,
        depth: u16_at(data, 8)?,
        gap: u16_at(data, 10)?,
        flags: u16_at(data, 12)?,
    };
    if view.rotation_y > 360
        || !(-90..=90).contains(&view.rotation_x)
        || view.perspective >= 200
        || !(1..=2000).contains(&view.depth)
        || view.gap > 500
    {
        return Err(unsupported("invalid BIFF Chart3d view"));
    }
    Ok(view)
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct Legend {
    /// 0 bottom, 1 corner, 2 top, 3 right, 4 left, from CrtLayout12 (2.4.66).
    /// Without it the byte of Legend (2.4.152) that MS-XLS calls unused: Excel
    /// writes 7 there for every legend.
    pub position: u8,
    /// The checksum of CrtLayout12 over the records of the legend read so far.
    checksum: u32,
    /// The rectangle of a moved or resized legend.
    pub layout: Option<Layout>,
}

/// The rectangle of CrtLayout12 (2.4.66) or CrtLayout12A (2.4.67): x, y, dx and
/// dy with a CrtLayout12Mode (2.5.62) for each, as in the manual layout of
/// DrawingML: 0 automatic, 1 a factor, 2 an edge.
#[derive(Debug, Clone, Copy)]
pub(crate) struct Layout {
    pub modes: [u16; 4],
    pub values: [f64; 4],
}

impl Layout {
    /// `None` where everything is automatic.
    fn read(data: &[u8]) -> Option<Self> {
        let modes = [0, 2, 4, 6].map(|at| u16_at(data, at).unwrap_or(0));
        let mut values = [0.0; 4];
        for (at, value) in values.iter_mut().enumerate() {
            *value = f64_at(data, 8 + 8 * at).ok()?;
        }
        let valid = modes.iter().all(|mode| *mode <= 2) && values.iter().all(|v| v.is_finite());
        (valid && modes != [0; 4]).then_some(Self { modes, values })
    }
}

impl Format {
    /// The format of a line that shares its block with others.
    pub fn of_line(line: [u8; 12], xml: Option<&String>) -> Self {
        Self {
            line: Some(line),
            shape_xml: xml.map(|xml| (0, xml.clone())).into_iter().collect(),
            ..Self::default()
        }
    }
}

/// One chart element's formatting (FRAME / SS / AXS record sets).
#[derive(Debug, Clone, Default)]
pub(crate) struct Format {
    pub line: Option<[u8; 12]>,
    pub area: Option<[u8; 16]>,
    pub marker: Option<[u8; 20]>,
    pub gel_frame: Option<Vec<u8>>,
    /// Verified ShapePropsStream XML per wObjContext.
    pub shape_xml: BTreeMap<u16, String>,
    pub explosion: Option<u16>,
    pub smooth: bool,
    /// MS-XLS 2.4.47; meaningful only in an SS belonging to a 3-D bar group.
    pub three_d_shape: Option<&'static str>,
    /// MS-XLS 2.4.251; meaningful only for a bubble group.
    pub bubble_3d: Option<bool>,
    /// AttachedLabel (2.4.5) flags of a series or point data label.
    pub data_labels: Option<u16>,
}

/// BRAI (MS-XLS 2.4.29) fUnlinkedIfmt and ifmt. A linked part takes the
/// number format of its source cells; its ifmt is not a reliable copy of it
/// (Excel leaves ids there that no FORMAT record defines).
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct NumberFormat {
    pub unlinked: bool,
    pub ifmt: u16,
}

#[derive(Debug, Clone, Default)]
pub(crate) struct Series {
    pub name: Option<String>,
    pub group: u16,
    /// Series (2.4.252) sdtX: the categories or horizontal values are text.
    /// Only bubbles use it: the values come from the cached cells whatever
    /// their type.
    pub text_categories: bool,
    pub series_format: Option<Format>,
    /// DataFormat.iss (2.4.74) of the series, the number of its automatic color.
    /// The specification calls it the plot order, but Excel plots the series in
    /// the order of the file: in four workbooks that also exist as XLSX, iss is
    /// `c:idx` and the place in the file is `c:order`.
    pub color_index: Option<u16>,
    pub point_formats: BTreeMap<u16, Format>,
    pub trend_or_error: bool,
    /// BRAI (2.4.29) worksheet references by id (0 name, 1 values,
    /// 2 categories, 3 bubble sizes): the ChartParsedFormula rgce bytes.
    pub references: [Option<Vec<u8>>; 4],
    /// Number formats of the same parts.
    pub number_formats: [Option<NumberFormat>; 4],
}

#[derive(Debug, Clone, Default)]
pub(crate) struct Axis {
    /// Axis.wType: 0 category, 1 value, 2 series.
    pub kind: u16,
    pub axis_group: usize,
    pub min: Option<f64>,
    pub max: Option<f64>,
    pub major: Option<f64>,
    pub minor: Option<f64>,
    pub log: bool,
    pub reversed: bool,
    /// fMaxCross of CatSerRange or ValueRange: the other axis of the group
    /// stands at the last category or at the greatest value.
    pub max_cross: bool,
    /// LineFormat of the major and of the minor gridlines, where the axis has
    /// them (AxisLine.id 1 and 2). Their shape XML is in `format`, by the same id.
    pub gridlines: [Option<[u8; 12]>; 2],
    /// FontX.iFont of the axis labels (AXS rule).
    pub font: Option<u16>,
    /// IFmtRecord.ifmt of the axis labels (AXS rule). Excel leaves the record
    /// out of an axis whose number format is linked to the source: seen in
    /// files it wrote with default line chart axes, of dates and of numbers.
    pub ifmt: Option<u16>,
    pub ticks: Option<AxisTicks>,
    pub tick_label_skip: Option<u32>,
    pub tick_mark_skip: Option<u32>,
    /// CatLab.cAutoCatLabelReal: the label interval is automatic, whatever
    /// CatSerRange.catLabel holds.
    pub auto_label_skip: bool,
    /// AxcExt.fDateAxis: a date axis, not a category axis.
    pub date_axis: bool,
    pub dates: DateUnits,
    /// AxcExt.fAutoDate: Excel chooses between the two by the data.
    pub auto_date: bool,
    /// XmlTkNoMultiLvlLbl: the categories are shown without their levels.
    pub no_multi_level: bool,
    pub format: Format,
}

/// What an AxcExt record states for a date axis, `None` for automatic.
///
/// The bounds have flags for that, but Excel leaves fAutoMajor, fAutoMinor and
/// fAutoBase at 0 for automatic units too and stores the value of the moment of
/// saving. It tells them by a token in the CrtMlFrt of the axis: a control of
/// the same interval, once automatic and once fixed, differs in nothing else.
#[derive(Debug, Clone, Copy, Default)]
pub(crate) struct DateUnits {
    /// Dates in units of `base`, automatic or not.
    pub min: Option<u16>,
    pub max: Option<u16>,
    /// Count and DateUnit (2.5.66).
    pub major: Option<(u16, u16)>,
    pub minor: Option<(u16, u16)>,
    pub base: Option<u16>,
    /// AxcExt.duBase, whether automatic or not.
    pub stored_base: u16,
}

impl DateUnits {
    /// AxcExt (2.4.9).
    fn read(data: &[u8]) -> Option<Self> {
        let at = |field: usize| u16_at(data, field * 2).ok();
        let flags = at(8)?;
        let fixed = |flag: u16| flags & flag == 0;
        Some(Self {
            min: at(0).filter(|_| fixed(1)),
            max: at(1).filter(|_| fixed(2)),
            major: at(2).zip(at(3)).filter(|_| fixed(4)),
            minor: at(4).zip(at(5)).filter(|_| fixed(8)),
            base: at(6).filter(|_| fixed(0x20)),
            stored_base: at(6)?,
        })
    }
}

/// The tags of the tokens in a chain with the given xmltkParent (CrtMlFrt,
/// 2.4.70), and each value: a DWORD in full, of the others the first byte.
fn chain_tokens(data: &[u8], parent: u8) -> Vec<(u16, u32)> {
    let mut tokens = Vec::new();
    // FrtHeader, cb, recordVersion and unused, xmltkParent.
    if data.get(18..20) != Some(&[parent, 0][..]) {
        return tokens;
    }
    let mut at = 20usize;
    while let (Some(&[kind, _, low, high]), Some(value)) = (
        data.get(at..).and_then(|rest| rest.first_chunk::<4>()),
        data.get(at.saturating_add(4)..),
    ) {
        // XmlTkHeader.drType: Boolean, double, DWORD, string or token.
        let length = match kind {
            2 | 6 => 2,
            3 => 12,
            4 => 4,
            5 => match value.first_chunk::<4>() {
                Some(count) => (u32::from_le_bytes(*count) as usize)
                    .saturating_mul(2)
                    .saturating_add(4),
                None => break,
            },
            _ => break,
        };
        let number = match (value.get(..length), kind) {
            (Some(&[a, b, c, d]), 4) => u32::from_le_bytes([a, b, c, d]),
            (Some(&[first, ..]), _) => first.into(),
            _ => break,
        };
        tokens.push((u16::from_le_bytes([low, high]), number));
        at = at.saturating_add(4).saturating_add(length);
    }
    tokens
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct AxisTicks {
    pub major: &'static str,
    pub minor: &'static str,
    pub labels: &'static str,
}

fn axis_ticks(data: &[u8]) -> Result<AxisTicks, String> {
    // MS-XLS 2.4.327 Tick: the three location enums are independent. They
    // map directly to DrawingML ST_TickMark / ST_TickLblPos; an absent Tick
    // is distinct from an authored "none". Other Tick attributes (label
    // color/rotation/background) remain outside this projection.
    if data.len() != 30 {
        return Err(unsupported("invalid BIFF axis Tick size"));
    }
    let mark = |value: u8| {
        ["none", "in", "out", "cross"]
            .get(usize::from(value))
            .copied()
            .ok_or_else(|| unsupported("invalid BIFF axis tick mark location"))
    };
    let labels = ["none", "low", "high", "nextTo"]
        .get(usize::from(data[2]))
        .copied()
        .ok_or_else(|| unsupported("invalid BIFF axis tick label location"))?;
    Ok(AxisTicks {
        major: mark(data[0])?,
        minor: mark(data[1])?,
        labels,
    })
}

#[derive(Debug, Clone)]
pub(crate) enum Cached {
    Number(f64),
    Text(String),
}

/// The Text of a data label.
#[derive(Debug, Clone, Default)]
pub(crate) struct LabelText {
    pub format: Option<NumberFormat>,
    pub font: Option<u16>,
    /// Text.dlp as ST_DLblPos, `None` for the default of the chart type.
    pub position: Option<&'static str>,
    /// DataLabExtContents.rgchSep, `None` for the automatic separator.
    pub separator: Option<String>,
    pub frame: Option<Format>,
}

/// A text shape on a chart: its corners in 1/4000 of the chart area
/// (OfficeArtClientAnchorChart, 2.5.194; Excel writes negative ones for a
/// shape that begins outside) and its TxO (2.4.329).
#[derive(Debug, Clone)]
pub(crate) struct TextBox {
    pub corners: [i32; 4],
    /// dxTextLeft, dyTextTop, dxTextRight, dyTextBottom and WrapText of the
    /// shape (MS-ODRAW 2.3.21), where stated.
    pub text_properties: [Option<u32>; 5],
    /// TxO.grbit: hAlignment and vAlignment.
    pub alignment: u16,
    pub text: Vec<u16>,
    /// FormatRun (2.5.132): the first character of a run and its FontIndex.
    pub runs: Vec<(u16, u16)>,
}

type ChartShape = ([i32; 4], [Option<u32>; 5]);

/// The place and the text properties of the last shape of an MsoDrawing
/// record in a chart. Shapes in a group have no client anchor.
fn chart_shape(mut bytes: &[u8]) -> Option<ChartShape> {
    let mut corners = None;
    let mut properties = [None; 5];
    while bytes.len() >= 8 {
        let options = u16_at(bytes, 0).ok()?;
        let kind = u16_at(bytes, 2).ok()?;
        let length = u32_at(bytes, 4).ok()? as usize;
        bytes = &bytes[8..];
        if options & 0xf == 0xf {
            if kind == 0xf004 {
                (corners, properties) = (None, [None; 5]);
            }
            continue;
        }
        let (data, rest) = bytes.split_at(length.min(bytes.len()));
        if kind == 0xf00b {
            for property in data.as_chunks::<6>().0.iter().take(options as usize >> 4) {
                let slot = usize::from(u16_at(property, 0).ok()?).wrapping_sub(0x81);
                if let Some(slot) = properties.get_mut(slot) {
                    *slot = u32_at(property, 2).ok();
                }
            }
        } else if kind == 0xf010 && data.len() == 18 {
            corners = Some([2, 6, 10, 14].map(|at| u32_at(data, at).unwrap_or(0) as i32));
        }
        bytes = rest;
    }
    Some((corners?, properties))
}

/// Text.dlp (MS-XLS 2.4.324). 0 is the default of the chart type. 0xA is a
/// label moved by the user from there, by an offset that is not read.
fn label_position(data: &[u8]) -> Option<&'static str> {
    Some(match data.get(28)? & 0xf {
        1 => "outEnd",
        2 => "inEnd",
        3 => "ctr",
        4 => "inBase",
        5 => "t",
        6 => "b",
        7 => "l",
        8 => "r",
        9 => "bestFit",
        _ => return None,
    })
}

#[derive(Debug, Default)]
pub(crate) struct RawChart {
    pub series: Vec<Series>,
    pub groups: Vec<Group>,
    pub axes: Vec<Axis>,
    pub title: Option<String>,
    /// The formatting runs of the title: first UTF-16 unit and font index.
    pub title_runs: Vec<(u16, u16)>,
    /// The place of a moved title: CrtLayout12 of its Text.
    pub title_layout: Option<Layout>,
    pub axis_titles: BTreeMap<(usize, u16), String>,
    /// The place and Text.trot (2.4.324) of an axis title.
    pub axis_title_places: BTreeMap<(usize, u16), (Option<Layout>, u16)>,
    /// FontX.iFont of the axis titles, by axis group and ObjectLink like them.
    pub axis_title_fonts: BTreeMap<(usize, u16), u16>,
    /// The frames of the chart title, of the axis titles and of the legend.
    pub title_frame: Option<Format>,
    pub axis_title_frames: BTreeMap<(usize, u16), Format>,
    pub legend_frame: Option<Format>,
    /// The text shapes drawn on the chart.
    pub text_boxes: Vec<TextBox>,
    /// Data label texts by (series, point), point 0xffff for the whole series
    /// (ObjectLink wLinkObj 4).
    pub label_texts: BTreeMap<(u16, u16), LabelText>,
    pub chart_format: Option<Format>,
    pub plot_format: Option<Format>,
    pub plot_visible_only: bool,
    /// The authored rectangle of the plot area, and whether it is the inner one.
    pub plot_layout: Option<(bool, Layout)>,
    /// FontX.iFont of the chart title, legend and chart-wide default text.
    pub title_font: Option<u16>,
    pub legend_font: Option<u16>,
    pub default_font: Option<u16>,
    /// Font records in this chart substream (after FrtFontList, 2.4.123).
    pub local_fonts: Vec<Vec<u8>>,
    /// numIndex (1 values, 2 categories, 3 bubble sizes) -> (series, point).
    pub cache: BTreeMap<u16, BTreeMap<(u16, u16), Cached>>,
}

#[derive(Clone, Copy, PartialEq)]
enum Owner {
    Chart,
    Frame,
    Series(usize),
    DataFormat,
    Text,
    Legend,
    AxisParent,
    Axis,
    ChartFormat,
    DropBar,
    Other,
}

struct Block {
    owner: Owner,
    format: Format,
    /// Raw records of this block for the checksum (kind, data).
    records: Vec<(u16, Vec<u8>)>,
    data_format: Option<(u16, u16, u16)>,
    text_link: Option<u16>,
    runs: Vec<(u16, u16)>,
    /// ObjectLink wLinkVar1 and wLinkVar2.
    link_target: Option<(u16, u16)>,
    number_format: Option<NumberFormat>,
    label_position: Option<&'static str>,
    label_separator: Option<String>,
    text: Option<String>,
    /// The checksum of CrtLayout12 (2.4.66) for a Text. While one opens, its
    /// parent holds the part of the Text record.
    text_checksum: u32,
    /// Text.trot, held by the parent likewise.
    text_rotation: u16,
    layout: Option<Layout>,
    group: Option<Group>,
    axis: Option<Axis>,
    legend: Option<Legend>,
    font: Option<u16>,
    /// The Frame of a Text or Legend.
    frame: Option<Format>,
    /// DefaultText.id when the record precedes this Text.
    default_text: Option<u16>,
}

impl Block {
    fn new(owner: Owner) -> Self {
        Self {
            owner,
            format: Format::default(),
            records: Vec::new(),
            data_format: None,
            text_link: None,
            runs: Vec::new(),
            link_target: None,
            number_format: None,
            label_position: None,
            label_separator: None,
            text: None,
            text_checksum: 0,
            text_rotation: 0,
            layout: None,
            group: None,
            axis: None,
            legend: None,
            font: None,
            frame: None,
            default_text: None,
        }
    }
}

fn short_string(bytes: &[u8]) -> Result<String, String> {
    // ShortXLUnicodeString (2.5.240): cch (1 byte), fHighByte, characters.
    let count = usize::from(
        *bytes
            .first()
            .ok_or_else(|| unsupported("truncated chart text"))?,
    );
    let high = bytes
        .get(1)
        .ok_or_else(|| unsupported("truncated chart text"))?
        & 1
        != 0;
    characters(bytes.get(2..).unwrap_or_default(), count, high)
}

fn long_string(bytes: &[u8]) -> Result<String, String> {
    // XLUnicodeString (2.5.294): cch (2 bytes), fHighByte, characters.
    let count = usize::from(u16_at(bytes, 0)?);
    let high = bytes
        .get(2)
        .ok_or_else(|| unsupported("truncated chart label"))?
        & 1
        != 0;
    characters(bytes.get(3..).unwrap_or_default(), count, high)
}

fn characters(bytes: &[u8], count: usize, high: bool) -> Result<String, String> {
    if high {
        let units: Vec<u16> = bytes
            .get(..count * 2)
            .ok_or_else(|| unsupported("truncated chart text characters"))?
            .as_chunks::<2>()
            .0
            .iter()
            .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
            .collect();
        Ok(String::from_utf16_lossy(&units))
    } else {
        Ok(bytes
            .get(..count)
            .ok_or_else(|| unsupported("truncated chart text characters"))?
            .iter()
            .map(|&byte| char::from(byte))
            .collect())
    }
}

/// CrtLayout12 (2.4.66) of a legend. A program that does not know the record
/// leaves it behind when it moves the legend; the checksum is wrong then, and
/// the record has to be ignored. The text of the specification gives the size as
/// pixels of the chart area. In the files of Excel the sum is right with the
/// size in Pos.
fn read_legend_layout(data: &[u8], legend: &mut Legend) {
    let Some((head, rectangle)) = data.split_at_checked(18) else {
        return;
    };
    if head[12..16] != legend.checksum.to_le_bytes() {
        return;
    }
    legend.position = (head[16] >> 1) & 0xf;
    legend.layout = Layout::read(rectangle);
    // Excel does not lower the plot for a legend moved from the corner.
    if legend.position == 1 && legend.layout.is_some() {
        legend.position = 3;
    }
}

fn f64_at(bytes: &[u8], offset: usize) -> Result<f64, String> {
    Ok(f64::from_le_bytes(
        bytes
            .get(offset..offset + 8)
            .ok_or_else(|| unsupported("truncated chart number"))?
            .try_into()
            .expect("slice length checked"),
    ))
}

/// Read one chart substream: `records` starts at its BOF (dt 0x0020) and ends
/// at the matching EOF.
pub(crate) fn read(
    records: &[Record<'_>],
    budget: &std::cell::Cell<usize>,
) -> Result<RawChart, String> {
    let first = records
        .first()
        .ok_or_else(|| unsupported("empty chart substream"))?;
    if first.kind != id::BOF || u16_at(first.data, 2)? != 0x0020 {
        return Err(unsupported(
            "chart substream does not start with a chart BOF",
        ));
    }
    let mut chart = RawChart::default();
    let mut stack: Vec<Block> = Vec::new();
    let mut pending: Option<Owner> = None;
    let mut axis_parent = 0usize;
    let mut plot_checksum = 1u32;
    let mut axis_parent_seen = false;
    let mut cache_index: Option<u16> = None;
    let mut default_text = None;
    let mut text_position = None;
    let mut text_bytes = 0usize;
    let mut shape = None;
    let mut index = 1usize;
    while index < records.len() {
        let record = records[index];
        index += 1;
        match record.kind {
            id::EOF => return Ok(chart),
            id::BOF => return Err(unsupported("nested BIFF substream inside a chart")),
            // The client textbox of a shape is a record of its own, without
            // an anchor, and the TxO follows it.
            id::MSO_DRAWING => shape = chart_shape(record.data).or(shape),
            id::TXO => {
                // A shape that cannot be read does not take the chart along.
                let content = shape
                    .take()
                    .and_then(|shape| Some((shape, txo_content(records, index - 1).ok()?)));
                if let Some(((corners, text_properties), (text, runs))) = content {
                    text_bytes = text_bytes.saturating_add(text.len() * 2 + runs.len());
                    if text_bytes > MAX_TEXT_BYTES {
                        return Err(crate::rejection::resource("chart text budget exceeded"));
                    }
                    // Without the TxOLastRun, which ends the text.
                    let runs = runs.as_chunks::<8>().0.iter().rev().skip(1).rev();
                    if !text.is_empty() {
                        chart.text_boxes.push(TextBox {
                            corners,
                            text_properties,
                            alignment: u16_at(record.data, 0)?,
                            text,
                            runs: runs
                                .map(|run| Ok((u16_at(run, 0)?, u16_at(run, 2)?)))
                                .collect::<Result<_, String>>()?,
                        });
                    }
                }
            }
            id::BEGIN => {
                if stack.len() >= MAX_DEPTH {
                    return Err(crate::rejection::resource(
                        "chart record nesting depth exceeded",
                    ));
                }
                let owner = pending.take().unwrap_or(Owner::Other);
                let mut block = Block::new(owner);
                if owner == Owner::Text {
                    block.default_text = std::mem::take(&mut default_text);
                    block.label_position = std::mem::take(&mut text_position);
                }
                // The record that opens a block was read into its parent; move
                // the element it describes into the new block.
                if let Some(parent) = stack.last_mut() {
                    match owner {
                        Owner::DataFormat => block.data_format = parent.data_format,
                        Owner::ChartFormat => block.group = parent.group.take(),
                        Owner::Axis => block.axis = parent.axis.take(),
                        Owner::Legend => block.legend = parent.legend.take(),
                        Owner::Text => {
                            block.text_checksum = parent.text_checksum;
                            block.text_rotation = parent.text_rotation;
                        }
                        _ => {}
                    }
                }
                // Carry the record that opened the block into its checksum set.
                stack.push(block);
                continue;
            }
            id::END => {
                let block = stack
                    .pop()
                    .ok_or_else(|| unsupported("unbalanced chart End"))?;
                finish_block(block, &mut chart, &mut stack, axis_parent)?;
                continue;
            }
            _ => {}
        }
        if let Some(block) = stack.last_mut() {
            if matches!(
                record.kind,
                id::LINE_FORMAT
                    | id::AREA_FORMAT
                    | id::MARKER_FORMAT
                    | id::GEL_FRAME
                    | id::AXIS_LINE
                    | id::CRT_LINE
                    | id::SHAPE_PROPS_STREAM
                    | id::CONTINUE
            ) {
                block.records.push((record.kind, record.data.to_vec()));
            }
        }
        match record.kind {
            id::CHART => pending = Some(Owner::Chart),
            id::FRAME => {
                pending = Some(Owner::Frame);
                // Frame.fAutoSize.
                if let Some(legend) = stack.last_mut().and_then(|b| b.legend.as_mut()) {
                    legend.checksum ^= u32::from(u16_at(record.data, 2).unwrap_or(0) & 1);
                }
            }
            id::POS => {
                let sides = record
                    .data
                    .get(4..20)
                    .unwrap_or_default()
                    .as_chunks::<4>()
                    .0;
                let sum = |sides: &[[u8; 4]]| {
                    sides
                        .iter()
                        .fold(0, |sum, side| sum ^ u32::from_le_bytes(*side))
                };
                match stack.last_mut() {
                    Some(Block {
                        legend: Some(legend),
                        ..
                    }) => legend.checksum ^= sum(sides),
                    // 2.4.66: of an attached label x1, y1 and whether it was moved.
                    Some(text) if text.owner == Owner::Text => {
                        text.text_checksum ^= sum(sides.get(..2).unwrap_or_default());
                    }
                    _ => {}
                }
            }
            id::CRT_LAYOUT12 => {
                if let Some(legend) = stack.last_mut().and_then(|b| b.legend.as_mut()) {
                    read_legend_layout(record.data, legend);
                } else if let (Some(text), Some((head, rectangle))) =
                    (stack.last_mut(), record.data.split_at_checked(18))
                {
                    if head[12..16] == text.text_checksum.to_le_bytes() {
                        text.layout = Layout::read(rectangle);
                    }
                }
            }
            id::CRT_LAYOUT12A => {
                // 2.4.67: FrtHeader, dwCheckSum, fLayoutTargetInner, a rectangle
                // in SPRC for older programs, and the layout.
                if let Some((head, rectangle)) = record.data.split_at_checked(26) {
                    if head[12..16] == plot_checksum.to_le_bytes() {
                        chart.plot_layout =
                            Layout::read(rectangle).map(|layout| (head[16] & 1 != 0, layout));
                    }
                }
            }
            id::PLOT_AREA => {
                // The following FRAME belongs to the plot area (2.1.7.20.1 AXES).
                if let Some(block) = stack.last_mut() {
                    block.text_link = Some(0xfffe);
                }
            }
            id::SERIES => {
                if chart.series.len() >= MAX_SERIES {
                    return Err(crate::rejection::resource("too many chart series"));
                }
                chart.series.push(Series {
                    text_categories: u16_at(record.data, 0)? == 3,
                    ..Series::default()
                });
                pending = Some(Owner::Series(chart.series.len() - 1));
            }
            id::DATA_FORMAT => {
                let point = u16_at(record.data, 0)?;
                let series = u16_at(record.data, 2)?;
                let color_index = u16_at(record.data, 4)?;
                if let Some(block) = stack.last_mut() {
                    block.data_format = Some((point, series, color_index));
                }
                pending = Some(Owner::DataFormat);
            }
            id::TEXT => {
                // 2.4.324: dlp, 0xA for a text that was moved.
                let moved = u16_at(record.data, 28).is_ok_and(|flags| flags & 0xf == 0xa);
                if let Some(block) = stack.last_mut() {
                    block.text_checksum = u32::from(moved);
                    block.text_rotation = u16_at(record.data, 30).unwrap_or(0);
                }
                text_position = label_position(record.data);
                pending = Some(Owner::Text);
            }
            id::DEFAULT_TEXT => default_text = Some(u16_at(record.data, 0)?),
            id::FONT => {
                // MS-XLS 2.4.123 FontX indexes chart-local FONT records in
                // authored order. Charge actual retained bytes to the shared
                // workbook model budget; dropping a FONT changes that index.
                let bytes = record.data.len() + std::mem::size_of::<Vec<u8>>();
                let left = budget.get().checked_sub(bytes).ok_or_else(|| {
                    crate::rejection::resource("XLS chart font retention budget exceeded")
                })?;
                let allocation = || crate::rejection::resource("XLS chart font allocation failed");
                chart.local_fonts.try_reserve(1).map_err(|_| allocation())?;
                let mut font = Vec::new();
                font.try_reserve_exact(record.data.len())
                    .map_err(|_| allocation())?;
                font.extend_from_slice(record.data);
                budget.set(left);
                chart.local_fonts.push(font);
            }
            id::FONT_X => {
                let font = u16_at(record.data, 0)?;
                if let Some(block) = stack.last_mut() {
                    block.font = Some(font);
                    if let Some(axis) = block.axis.as_mut() {
                        axis.font = Some(font);
                    }
                }
            }
            // AlRuns: cRuns, then each FormatRun with the character it starts at
            // and its font. The first one stands for the text in place of FontX.
            id::AL_RUNS => {
                if let Some(block) = stack.last_mut() {
                    block.runs = record
                        .data
                        .get(2..)
                        .unwrap_or_default()
                        .as_chunks::<4>()
                        .0
                        .iter()
                        .map(|run| {
                            (
                                u16::from_le_bytes([run[0], run[1]]),
                                u16::from_le_bytes([run[2], run[3]]),
                            )
                        })
                        .collect();
                    if let Some(&(_, font)) = block.runs.first() {
                        block.font = Some(font);
                    }
                }
            }
            id::LEGEND => {
                let position = *record.data.get(16).unwrap_or(&7);
                if let Some(block) = stack.last_mut() {
                    // fAutoPosX and fAutoPosY.
                    let flags = u16_at(record.data, 18).unwrap_or(0);
                    block.legend = Some(Legend {
                        position,
                        checksum: u32::from(((flags >> 2) ^ (flags >> 3)) & 1),
                        layout: None,
                    });
                }
                pending = Some(Owner::Legend);
            }
            id::AXIS_PARENT => {
                if axis_parent_seen {
                    axis_parent += 1;
                }
                axis_parent_seen = true;
                pending = Some(Owner::AxisParent);
            }
            id::AXIS => {
                let kind = u16_at(record.data, 0)?;
                if let Some(block) = stack.last_mut() {
                    block.axis = Some(Axis {
                        kind,
                        axis_group: axis_parent,
                        ..Axis::default()
                    });
                }
                pending = Some(Owner::Axis);
            }
            id::CHART_FORMAT => {
                let flags = u16_at(record.data, 16)?;
                if let Some(block) = stack.last_mut() {
                    block.group = Some(Group {
                        kind: GroupKind::Line {
                            stacked: false,
                            percent: false,
                        },
                        axis_group: axis_parent,
                        varied_colors: flags & 1 != 0,
                        three_d: None,
                        legend: None,
                        default_format: None,
                        label_formats: [None; 2],
                        high_low_lines: None,
                        drop_bars: Vec::new(),
                    });
                }
                pending = Some(Owner::ChartFormat);
            }
            id::DROP_BAR => {
                let gap = u16_at(record.data, 0)?;
                let group = stack.last_mut().and_then(|b| b.group.as_mut());
                if let Some(group) = group.filter(|group| group.drop_bars.len() < 2) {
                    group.drop_bars.push((gap, Format::default()));
                    pending = Some(Owner::DropBar);
                }
            }
            id::BAR
            | id::LINE
            | id::PIE
            | id::AREA
            | id::SCATTER
            | id::RADAR
            | id::RADAR_AREA
            | id::SURF
            | id::BOP_POP => {
                let kind = group_kind(record)?;
                if let Some(group) = stack
                    .last_mut()
                    .filter(|b| b.owner == Owner::ChartFormat)
                    .and_then(|b| b.group.as_mut())
                {
                    group.kind = kind;
                }
            }
            id::CHART3D => {
                let view = three_d(record.data)?;
                if let Some(group) = stack
                    .last_mut()
                    .filter(|b| b.owner == Owner::ChartFormat)
                    .and_then(|b| b.group.as_mut())
                {
                    group.three_d = Some(view);
                }
            }
            id::CHART3D_BAR_SHAPE => {
                // Riser selects rectangular/elliptical base, taper selects
                // straight/point/to-maximum solids (MS-XLS 2.4.47).
                let shape = match record.data {
                    [0, 0] => "box",
                    [1, 0] => "cylinder",
                    [1, 1] => "cone",
                    [1, 2] => "coneToMax",
                    [0, 1] => "pyramid",
                    [0, 2] => "pyramidToMax",
                    _ => return Err(unsupported("invalid BIFF Chart3DBarShape")),
                };
                if let Some(block) = stack.last_mut() {
                    block.format.three_d_shape = Some(shape);
                }
            }
            id::SHT_PROPS => {
                let flags = u16_at(record.data, 0)?;
                chart.plot_visible_only = flags & 2 != 0;
                // The checksum of CrtLayout12A: 1 where fManPlotArea and
                // fAlwaysAutoPlotArea are equal.
                plot_checksum = u32::from((flags >> 3) & 1 == (flags >> 4) & 1);
            }
            id::SERIES_TEXT => {
                let text = short_string(record.data.get(2..).unwrap_or_default())?;
                text_bytes = text_bytes.saturating_add(text.len());
                if text_bytes > MAX_TEXT_BYTES {
                    return Err(crate::rejection::resource("chart text budget exceeded"));
                }
                if let Some(block) = stack.last_mut() {
                    block.text = Some(text);
                }
            }
            id::DATA_LAB_EXT_CONTENTS => {
                // rgchSep (2.4.76). An empty one has no flag byte, and Excel
                // then joins the parts as for an automatic separator. One that
                // cannot be read is automatic, too: it only adds to the label.
                let separator = record.data.get(14..).unwrap_or_default();
                let text = long_string(separator).unwrap_or_default();
                text_bytes = text_bytes.saturating_add(text.len());
                if text_bytes > MAX_TEXT_BYTES {
                    return Err(crate::rejection::resource("chart text budget exceeded"));
                }
                if let Some(block) = stack.last_mut() {
                    block.label_separator = Some(text).filter(|text| !text.is_empty());
                }
            }
            id::OBJECT_LINK => {
                let link = u16_at(record.data, 0)?;
                if let Some(block) = stack.last_mut() {
                    block.text_link = Some(link);
                    if link == 4 {
                        block.link_target =
                            Some((u16_at(record.data, 2)?, u16_at(record.data, 4)?));
                    }
                }
            }
            id::SER_TO_CRT => {
                let group = u16_at(record.data, 0)?;
                if let Some(Owner::Series(series)) = stack.last().map(|b| b.owner) {
                    chart.series[series].group = group;
                }
            }
            id::BRAI => {
                let part = usize::from(*record.data.first().unwrap_or(&0xff));
                let kind = *record.data.get(1).unwrap_or(&0);
                if let (Some(block), Some(&[flags, _, low, high])) =
                    (stack.last_mut(), record.data.get(2..6))
                {
                    let number_format = Some(NumberFormat {
                        unlinked: flags & 1 != 0,
                        ifmt: u16::from_le_bytes([low, high]),
                    });
                    match block.owner {
                        Owner::Series(series) if part < 4 => {
                            chart.series[series].number_formats[part] = number_format;
                        }
                        Owner::Text => block.number_format = number_format,
                        _ => {}
                    }
                }
                if let (Some(Owner::Series(series)), true) =
                    (stack.last().map(|b| b.owner), part < 4 && kind == 2)
                {
                    let length = usize::from(u16_at(record.data, 6)?);
                    let rgce = record
                        .data
                        .get(8..8 + length)
                        .ok_or_else(|| unsupported("truncated chart series reference"))?;
                    chart.series[series].references[part] = Some(rgce.to_vec());
                }
            }
            id::SER_PARENT => {
                if let Some(Owner::Series(series)) = stack.last().map(|b| b.owner) {
                    chart.series[series].trend_or_error = true;
                }
            }
            id::LINE_FORMAT => set_fixed(&mut stack, record, |f, v| f.line = Some(v))?,
            id::AREA_FORMAT => set_fixed(&mut stack, record, |f, v| f.area = Some(v))?,
            id::MARKER_FORMAT => set_fixed(&mut stack, record, |f, v| f.marker = Some(v))?,
            id::ATTACHED_LABEL => {
                let flags = u16_at(record.data, 0)?;
                if let Some(block) = stack.last_mut() {
                    block.format.data_labels = Some(flags);
                }
            }
            id::PIE_FORMAT => {
                let value = u16_at(record.data, 0)?;
                if let Some(block) = stack.last_mut() {
                    block.format.explosion = Some(value);
                }
            }
            id::SER_FMT => {
                let flags = u16_at(record.data, 0)?;
                if let Some(block) = stack.last_mut() {
                    block.format.smooth = flags & 1 != 0;
                    block.format.bubble_3d = Some(flags & 2 != 0);
                }
            }
            id::GEL_FRAME => {
                let mut bytes = record.data.to_vec();
                while records.get(index).is_some_and(|r| r.kind == id::CONTINUE) {
                    bytes.extend_from_slice(records[index].data);
                    if let Some(block) = stack.last_mut() {
                        block
                            .records
                            .push((id::CONTINUE, records[index].data.to_vec()));
                    }
                    index += 1;
                }
                if let Some(block) = stack.last_mut() {
                    block.format.gel_frame = Some(bytes);
                }
            }
            id::SHAPE_PROPS_STREAM => {
                // Verified at End, where all related formatting records are known.
                let mut data = record.data.to_vec();
                while records
                    .get(index)
                    .is_some_and(|r| r.kind == id::CONTINUE_FRT12)
                {
                    data.extend_from_slice(records[index].data.get(12..).unwrap_or_default());
                    index += 1;
                }
                if data.len() > MAX_XML_BYTES {
                    return Err(crate::rejection::resource(
                        "chart shape XML budget exceeded",
                    ));
                }
                if let Some(block) = stack.last_mut() {
                    if let Some(last) = block.records.last_mut() {
                        last.1 = data;
                    }
                }
            }
            id::CAT_SER_RANGE => {
                // MS-XLS 2.4.39 CatSerRange, of a category or a series axis
                // (2.1.7.20.1). The catCross and fBetween of a category axis
                // are not projected.
                match stack.last_mut().and_then(|b| b.axis.as_mut()) {
                    Some(axis) if axis.kind == 2 => {
                        if record.data.len() != 8 {
                            return Err(unsupported("invalid BIFF series CatSerRange size"));
                        }
                        let label = u16_at(record.data, 2)?;
                        let mark = u16_at(record.data, 4)?;
                        if !(1..=31999).contains(&label) || !(1..=31999).contains(&mark) {
                            return Err(unsupported("invalid BIFF series axis skip interval"));
                        }
                        axis.reversed = u16_at(record.data, 6)? & 4 != 0;
                        axis.tick_label_skip = Some(u32::from(label));
                        axis.tick_mark_skip = Some(u32::from(mark));
                    }
                    // An interval outside the record's range is left out, not
                    // rejected: without it every label is drawn.
                    Some(axis) if axis.kind == 0 && record.data.len() == 8 => {
                        let skip = |offset| {
                            let skip = u16_at(record.data, offset).ok();
                            skip.filter(|skip| (1..=31999).contains(skip))
                                .map(u32::from)
                        };
                        axis.tick_label_skip = skip(2);
                        axis.tick_mark_skip = skip(4);
                        let flags = u16_at(record.data, 6)?;
                        axis.max_cross = flags & 2 != 0;
                        axis.reversed = flags & 4 != 0;
                    }
                    _ => {}
                }
            }
            id::AXC_EXT => {
                // MS-XLS 2.4.9: the flags follow eight 2-byte fields.
                if let Some(axis) = stack.last_mut().and_then(|b| b.axis.as_mut()) {
                    let flags = u16_at(record.data, 16).unwrap_or(0);
                    axis.date_axis = flags & 0x10 != 0;
                    axis.auto_date = flags & 0x80 != 0;
                    axis.dates = DateUnits::read(record.data).unwrap_or_default();
                }
            }
            id::CAT_LAB => {
                // MS-XLS 2.4.38: FrtHeaderOld, wOffset, at, cAutoCatLabelReal.
                if let Some(axis) = stack.last_mut().and_then(|b| b.axis.as_mut()) {
                    axis.auto_label_skip = u16_at(record.data, 8).is_ok_and(|flags| flags & 1 != 0);
                }
            }
            id::CRT_ML_FRT => {
                // It follows the AxcExt of its axis.
                if let Some(axis) = stack.last_mut().and_then(|b| b.axis.as_mut()) {
                    for (tag, value) in chain_tokens(record.data, 0x04) {
                        match tag {
                            // XmlTkNoMultiLvlLbl, a Boolean.
                            0x2e => axis.no_multi_level = value != 0,
                            // XmlTkMajorUnitFrt, XmlTkMinorUnitFrt and
                            // XmlTkBaseTimeUnitFrt: see `DateUnits`.
                            0x53 => axis.dates.major = None,
                            0x54 => axis.dates.minor = None,
                            0x5f => axis.dates.base = None,
                            _ => {}
                        }
                    }
                }
                // It follows the Chart3d of its chart group.
                if let Some(view) = stack
                    .last_mut()
                    .and_then(|b| b.group.as_mut())
                    .and_then(|group| group.three_d.as_mut())
                {
                    view.apply_overrides(record.data);
                }
            }
            id::VALUE_RANGE => {
                let flags = u16_at(record.data, 40)?;
                let pick = |bit: u16, offset: usize| -> Result<Option<f64>, String> {
                    (flags & bit == 0)
                        .then(|| f64_at(record.data, offset))
                        .transpose()
                };
                let (min, max, major, minor) =
                    (pick(1, 0)?, pick(2, 8)?, pick(4, 16)?, pick(8, 24)?);
                // MS-XLS 2.4.341 ValueRange requires nonnegative intervals and
                // numMajor >= numMinor. Its Xnum (2.5.342) excludes NaN,
                // infinity, denormals and negative zero. Automatic fields are
                // unused and deliberately not validated. Zero remains authored;
                // the shared renderer's positive-unit policy handles its scale.
                let valid_unit = |v: f64| !v.is_sign_negative() && (v == 0.0 || v.is_normal());
                if major.is_some_and(|v| !valid_unit(v))
                    || minor.is_some_and(|v| !valid_unit(v))
                    || major.zip(minor).is_some_and(|(a, b)| a < b)
                {
                    return Err(unsupported("invalid explicit chart axis interval"));
                }
                if let Some(axis) = stack.last_mut().and_then(|b| b.axis.as_mut()) {
                    axis.min = min;
                    axis.max = max;
                    axis.major = major;
                    axis.minor = minor;
                    axis.log = flags & 0x20 != 0;
                    axis.reversed = flags & 0x40 != 0;
                    axis.max_cross = flags & 0x80 != 0;
                }
            }
            id::IFMT_RECORD => {
                let ifmt = u16_at(record.data, 0)?;
                if let Some(axis) = stack.last_mut().and_then(|b| b.axis.as_mut()) {
                    axis.ifmt = Some(ifmt);
                }
            }
            id::TICK => {
                let ticks = axis_ticks(record.data)?;
                if let Some(axis) = stack.last_mut().and_then(|b| b.axis.as_mut()) {
                    axis.ticks = Some(ticks);
                }
            }
            id::SI_INDEX => cache_index = Some(u16_at(record.data, 0)?),
            id::NUMBER | id::LABEL | id::BOOL_ERR | id::BLANK => {
                let Some(numindex) = cache_index else {
                    continue;
                };
                let point = u16_at(record.data, 0)?;
                let series = u16_at(record.data, 2)?;
                if usize::from(point) >= MAX_POINTS || usize::from(series) >= MAX_SERIES {
                    // These caps also bound retained series/cache entries above;
                    // crossing them is resource policy, not an unknown BIFF type.
                    return Err(crate::rejection::resource(
                        "chart data cache index budget exceeded",
                    ));
                }
                let value = match record.kind {
                    id::NUMBER => Some(Cached::Number(f64_at(record.data, 6)?)),
                    id::LABEL => {
                        let text = long_string(record.data.get(6..).unwrap_or_default())?;
                        text_bytes = text_bytes.saturating_add(text.len());
                        if text_bytes > MAX_TEXT_BYTES {
                            return Err(crate::rejection::resource("chart text budget exceeded"));
                        }
                        Some(Cached::Text(text))
                    }
                    _ => None,
                };
                if let Some(value) = value {
                    chart
                        .cache
                        .entry(numindex)
                        .or_default()
                        .insert((series, point), value);
                }
            }
            _ => {}
        }
    }
    Err(unsupported("chart substream has no EOF"))
}

fn set_fixed<const N: usize>(
    stack: &mut [Block],
    record: Record<'_>,
    assign: impl FnOnce(&mut Format, [u8; N]),
) -> Result<(), String> {
    let bytes: [u8; N] = record
        .data
        .get(..N)
        .ok_or_else(|| unsupported("truncated chart format record"))?
        .try_into()
        .expect("slice length checked");
    if let Some(block) = stack.last_mut() {
        // AXS records AxisLine+LineFormat pairs; keep the axis line (id 0)
        // apart from the gridlines (1, 2) and the walls (3).
        if block.owner == Owner::Axis && N == 12 {
            let id = block
                .records
                .iter()
                .rev()
                .find(|(kind, _)| *kind == id::AXIS_LINE)
                .and_then(|(_, data)| data.get(..2))
                .map_or(0, |b| u16::from_le_bytes([b[0], b[1]]));
            if id != 0 {
                let axis = block.axis.as_mut();
                if let Some(line) = axis.and_then(|a| a.gridlines.get_mut(usize::from(id) - 1)) {
                    *line = record
                        .data
                        .get(..12)
                        .and_then(|bytes| bytes.try_into().ok());
                }
                return Ok(());
            }
        }
        assign(&mut block.format, bytes);
    }
    Ok(())
}

fn group_kind(record: Record<'_>) -> Result<GroupKind, String> {
    let data = record.data;
    Ok(match record.kind {
        id::BAR => {
            let flags = u16_at(data, 4)?;
            GroupKind::Bar {
                overlap: (u16_at(data, 0)? as i16).saturating_neg(),
                gap: u16_at(data, 2)?,
                horizontal: flags & 1 != 0,
                stacked: flags & 2 != 0,
                percent: flags & 4 != 0,
            }
        }
        id::LINE => {
            let flags = u16_at(data, 0)?;
            GroupKind::Line {
                stacked: flags & 1 != 0,
                percent: flags & 2 != 0,
            }
        }
        id::AREA => {
            let flags = u16_at(data, 0)?;
            GroupKind::Area {
                stacked: flags & 1 != 0,
                percent: flags & 2 != 0,
            }
        }
        id::PIE => GroupKind::Pie {
            start_angle: u16_at(data, 0)?,
            hole: u16_at(data, 2)?,
        },
        id::SCATTER => {
            let flags = u16_at(data, 4)?;
            let bubbles = Bubbles {
                size_ratio: u16_at(data, 0)?,
                represents: u16_at(data, 2)?,
                show_negative: flags & 2 != 0,
            };
            GroupKind::Scatter {
                bubbles: (flags & 1 != 0).then_some(bubbles),
            }
        }
        id::RADAR => GroupKind::Radar { filled: false },
        id::RADAR_AREA => GroupKind::Radar { filled: true },
        id::SURF => GroupKind::Surface {
            wireframe: u16_at(data, 0)? & 1 == 0,
        },
        _ => GroupKind::OfPie,
    })
}

fn finish_block(
    mut block: Block,
    chart: &mut RawChart,
    stack: &mut [Block],
    axis_parent: usize,
) -> Result<(), String> {
    verify_shape_xml(&mut block)?;
    match block.owner {
        Owner::Chart => {}
        Owner::Frame => {
            // The frame after PlotArea belongs to the plot area; the first
            // frame directly inside Chart is the chart area (2.1.7.20.1).
            let parent = stack.last_mut();
            match parent {
                Some(parent) if parent.text_link == Some(0xfffe) => {
                    parent.text_link = None;
                    chart.plot_format = Some(block.format);
                }
                Some(parent) if parent.owner == Owner::Chart && chart.chart_format.is_none() => {
                    chart.chart_format = Some(block.format);
                }
                Some(parent) if matches!(parent.owner, Owner::Text | Owner::Legend) => {
                    parent.frame = Some(block.format);
                }
                _ => {}
            }
        }
        Owner::Series(index) => {
            chart.series[index].name = block.text.take();
        }
        Owner::DataFormat => {
            if let Some((point, series, color_index)) = block.data_format {
                match stack.last().map(|b| b.owner) {
                    Some(Owner::Series(index)) => {
                        let target = &mut chart.series[index];
                        if point == 0xffff {
                            target.series_format = Some(block.format);
                            target.color_index = Some(color_index);
                        } else {
                            target.point_formats.insert(point, block.format);
                        }
                    }
                    Some(Owner::ChartFormat) => {
                        if let Some(group) = stack.last_mut().and_then(|b| b.group.as_mut()) {
                            if point == 0xffff && series == 0 {
                                group.default_format = Some(block.format);
                            }
                        }
                    }
                    _ => {}
                }
            }
        }
        Owner::Text => {
            if block.default_text.is_some() && chart.default_font.is_none() {
                chart.default_font = block.font;
            }
            if stack
                .last()
                .is_some_and(|parent| parent.owner == Owner::Legend)
            {
                chart.legend_font = block.font;
            }
            // A DefaultText's Text formats its chart group's labels, by id 0 or
            // 1 there (CRT rule). Excel gives it an ObjectLink to series 0,
            // point 0, which names no label of its own.
            if let Some(id) = block.default_text {
                let group = stack.last_mut().and_then(|parent| parent.group.as_mut());
                if let Some(slot) =
                    group.and_then(|group| group.label_formats.get_mut(usize::from(id)))
                {
                    *slot = block.number_format;
                }
            } else if let Some(target) = block.link_target {
                chart.label_texts.insert(
                    target,
                    LabelText {
                        format: block.number_format,
                        font: block.font,
                        position: block.label_position,
                        separator: block.label_separator.take(),
                        frame: block.frame.take(),
                    },
                );
            }
            if block.text_link == Some(1) {
                chart.title_font = block.font;
                chart.title_runs = std::mem::take(&mut block.runs);
                chart.title_layout = block.layout;
                chart.title_frame = block.frame.take();
            }
            if let (Some(link), Some(text)) = (block.text_link, block.text.take()) {
                match link {
                    1 => chart.title = Some(text),
                    2 | 3 | 7 => {
                        if let Some(font) = block.font {
                            chart.axis_title_fonts.insert((axis_parent, link), font);
                        }
                        if let Some(frame) = block.frame.take() {
                            chart.axis_title_frames.insert((axis_parent, link), frame);
                        }
                        let place = (block.layout, block.text_rotation);
                        chart.axis_title_places.insert((axis_parent, link), place);
                        chart.axis_titles.insert((axis_parent, link), text);
                    }
                    _ => {}
                }
            }
        }
        Owner::Legend => {
            if let Some(group) = stack.last_mut().and_then(|parent| parent.group.as_mut()) {
                group.legend = block.legend;
                chart.legend_frame = block.frame;
            }
        }
        Owner::Axis => {
            if let Some(mut axis) = block.axis.take() {
                axis.format = block.format;
                chart.axes.push(axis);
            }
        }
        Owner::DropBar => {
            let group = stack.last_mut().and_then(|parent| parent.group.as_mut());
            if let Some(bars) = group.and_then(|group| group.drop_bars.last_mut()) {
                bars.1 = block.format;
            }
        }
        Owner::ChartFormat => {
            if let Some(mut group) = block.group.take() {
                let mut kinds = block.records.iter();
                group.high_low_lines = kinds
                    .by_ref()
                    .find(|(kind, data)| *kind == id::CRT_LINE && data.starts_with(&[1, 0]))
                    .and_then(|_| kinds.next())
                    .filter(|(kind, _)| *kind == id::LINE_FORMAT)
                    .and_then(|(_, data)| data.get(..12)?.try_into().ok())
                    .map(|line| Format::of_line(line, block.format.shape_xml.get(&1)));
                chart.groups.push(group);
            }
        }
        Owner::AxisParent | Owner::Other => {}
    }
    Ok(())
}

/// The color of a solid GelFrame fill (MS-ODRAW 2.3.7.1 and 2.3.7.2), of which
/// AreaFormat holds the nearest palette color.
pub(super) fn solid_gel_fill(gel_frame: &[u8]) -> Option<String> {
    let properties = gel_properties(gel_frame).ok()?;
    let value = |opid| properties.get(&opid).map(|p| p.0);
    let [red, green, blue, flags] = value(0x181)?.to_le_bytes();
    // fPaletteIndex, fSchemeIndex and fSysIndex: no RGB value.
    (value(0x180).unwrap_or(0) == 0 && flags & 0x19 == 0)
        .then(|| format!("{red:02X}{green:02X}{blue:02X}"))
}

/// Keep ShapePropsStream XML only when its checksum matches the related
/// BIFF formatting records (MS-XLS 2.4.258); otherwise the BIFF records win.
fn verify_shape_xml(block: &mut Block) -> Result<(), String> {
    let owner = block.owner;
    let parent_format = &mut block.format;
    let records = &block.records;
    let area = records
        .iter()
        .find(|(k, _)| *k == id::AREA_FORMAT)
        .map(|r| r.1.as_slice());
    let marker = records
        .iter()
        .find(|(k, _)| *k == id::MARKER_FORMAT)
        .map(|r| r.1.as_slice());
    let gel = records
        .iter()
        .find(|(k, _)| *k == id::GEL_FRAME)
        .map(|r| r.1.as_slice());
    let mut lines = BTreeMap::new();
    let mut current = 0u16;
    for (kind, data) in records {
        if matches!(*kind, id::AXIS_LINE | id::CRT_LINE) {
            current = u16_at(data, 0)?;
        }
        if *kind == id::LINE_FORMAT {
            lines.entry(current).or_insert(data.as_slice());
        }
    }
    let gel_bytes = gel.map(|first| {
        let mut bytes = first.to_vec();
        let start = records
            .iter()
            .position(|(k, _)| *k == id::GEL_FRAME)
            .unwrap_or(0);
        for (kind, data) in &records[start + 1..] {
            if *kind != id::CONTINUE {
                break;
            }
            bytes.extend_from_slice(data);
        }
        bytes
    });
    for (kind, data) in records {
        if *kind != id::SHAPE_PROPS_STREAM || data.len() < 24 {
            continue;
        }
        let context = u16_at(data, 12)?;
        let stored = u32_at(data, 16)?;
        let length = u32_at(data, 20)? as usize;
        // An input u32: unchecked, it can wrap a 32-bit `usize` (wasm32).
        let Some(xml) = 24usize
            .checked_add(length)
            .and_then(|end| data.get(24..end))
        else {
            continue;
        };
        let area_auto = area.map(|a| a.get(10).is_some_and(|flags| flags & 1 != 0));
        let mut input = Vec::new();
        let include_line = match owner {
            Owner::DataFormat => context == 0,
            _ => true,
        };
        let line_key = if matches!(owner, Owner::Axis | Owner::ChartFormat) {
            context
        } else {
            0
        };
        if include_line {
            if let Some(line) = lines
                .get(&line_key)
                .and_then(|l| checksum::line_properties(l))
            {
                input.extend_from_slice(&line);
            }
        }
        let fill_scope = match owner {
            Owner::Axis => context == 3,
            Owner::DataFormat | Owner::Frame | Owner::DropBar | Owner::Other => true,
            _ => false,
        };
        if fill_scope && area_auto == Some(false) {
            if let Some(gel) = gel_bytes.as_deref() {
                fill_style(gel, &mut input)?;
            } else if let Some(area) = area {
                let colors = if owner == Owner::DataFormat && context == 1 {
                    marker.unwrap_or(area)
                } else {
                    area
                };
                if let Some(interior) = checksum::interior_properties(colors, area) {
                    input.extend_from_slice(&interior);
                }
            }
        } else if owner == Owner::DataFormat && context == 1 && gel_bytes.is_none() {
            if let (Some(marker), Some(area)) = (marker, area) {
                if let Some(interior) = checksum::interior_properties(marker, area) {
                    input.extend_from_slice(&interior);
                }
            }
        }
        if checksum::crc(&input) == stored {
            if let Ok(text) = std::str::from_utf8(xml) {
                parent_format.shape_xml.insert(context, text.to_owned());
            }
        }
    }
    Ok(())
}

type GelProperties = BTreeMap<u16, (u32, Option<Vec<u8>>)>;

fn gel_properties(gel_frame: &[u8]) -> Result<GelProperties, String> {
    let mut work = 1_000_000usize;
    let mut properties = GelProperties::new();
    let mut position = 0usize;
    while position < gel_frame.len() {
        let (record, end) =
            crate::officeart::record_with_end(gel_frame, position, &mut work, "chart GelFrame")?;
        let visit = |property: crate::officeart::properties::Property<'_>| {
            properties.insert(
                property.opid & 0x3fff,
                (property.value, property.complex.map(<[u8]>::to_vec)),
            );
            Ok(())
        };
        match record.kind {
            0xf00b => crate::officeart::properties::visit(record, &mut work, visit)?,
            0xf122 => crate::officeart::properties::visit_tertiary(record, &mut work, visit)?,
            _ => {}
        }
        position = end;
    }
    Ok(properties)
}

fn fill_style(gel_frame: &[u8], output: &mut Vec<u8>) -> Result<(), String> {
    let properties = gel_properties(gel_frame)?;
    checksum::fill_style_properties(
        |opid| {
            properties
                .get(&opid)
                .map(|(value, complex)| checksum::FillProperty {
                    value: *value,
                    complex: complex.as_deref(),
                })
        },
        properties.get(&0x1bf).map(|p| p.0),
        output,
    );
    Ok(())
}
