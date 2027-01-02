//! RawChart -> shared ChartModel. Colors come from verified ShapePropsStream
//! XML when present (MS-XLS 2.4.258), otherwise from the BIFF records: a
//! non-automatic AreaFormat/LineFormat uses its palette index, because Excel
//! ignores their rgb fields on load (MS-XLS 2.4.3 footnotes <23>/<24>).
//! Automatic formatting is left unset so the shared renderer applies its
//! ordinary automatic series colors.
use super::reader::{
    solid_gel_fill, Axis, Cached, DateUnits, Format, Group, GroupKind, Layout, NumberFormat,
    RawChart, Series,
};
use ooxml_common::chart::{
    builtin_number_format_code, vary_pattern_set, ChartAxisNumberFormat, ChartDataLabelOverride,
    ChartDataPointOverride, ChartDecorationLineStyle, ChartExElementStyle, ChartLabelBox,
    ChartLineGroupDecorations, ChartManualLayout, ChartModel, ChartPlotGroup, ChartSeries,
    ChartStockBarPaint, ChartStockUpDownBarStyle, ChartTextBox, ChartTextParagraph, ChartTextRun,
    ChartThreeD, ChartThreeDSeriesAxis, LegendManualLayout, SecondaryValueAxis,
};
use ooxml_common::color::{parse_color_node, ThemeResolver, TintMode};

pub(crate) type PointFormats<'a> = dyn Fn(&[u8], usize) -> Vec<Option<(f64, u16)>> + 'a;

pub(crate) struct Palette<'a> {
    /// Global Font record by FontX one-based index (2.4.123).
    pub global_font: &'a dyn Fn(u16) -> Option<super::super::styles::ChartFont>,
    /// Decode a chart-local Font record.
    pub decode_font: &'a dyn Fn(&[u8]) -> Option<super::super::styles::ChartFont>,
    pub global_font_count: usize,
    /// Resolved palette color for an Icv (MS-XLS 2.5.161), "#RRGGBB" or "RRGGBB".
    pub icv: &'a dyn Fn(u16) -> Option<String>,
    /// Theme colors in clrScheme order: dk1, lt1, dk2, lt2, accent1-6, hlink, folHlink.
    pub theme: [Option<String>; 12],
    /// Date1904 (2.4.77): the workbook counts its dates from 1904.
    pub date1904: bool,
    /// The workbook's FORMAT record string for an IFmt.
    pub format_record: &'a dyn Fn(u16) -> Option<String>,
    /// IFmt of the first cell a BRAI reference (rgce) names, when the
    /// workbook holds that cell's sheet.
    pub source_format: &'a dyn Fn(&[u8]) -> Option<u16>,
    /// The number and IFmt of each cell a BRAI reference names, up to a number
    /// of cells; `None` for a cell without a number.
    pub point_formats: &'a PointFormats<'a>,
    /// Whether the sheet of a BRAI reference hides a row (`true`) or a column.
    pub hides: &'a dyn Fn(&[u8], bool, u16) -> bool,
}

impl ThemeResolver for Palette<'_> {
    fn resolve_scheme_color(&self, name: &str) -> Option<String> {
        let slot = match ooxml_common::color::default_scheme_slot(name) {
            "dk1" => 0,
            "lt1" => 1,
            "dk2" => 2,
            "lt2" => 3,
            "accent1" => 4,
            "accent2" => 5,
            "accent3" => 6,
            "accent4" => 7,
            "accent5" => 8,
            "accent6" => 9,
            "hlink" => 10,
            "folHlink" => 11,
            _ => return None,
        };
        self.theme[slot]
            .as_deref()
            .map(|hex| hex.trim_start_matches('#').to_owned())
    }
}

impl Palette<'_> {
    /// FontX.iFont (2.4.123): 0 is the chart default font, indices up to the
    /// global count are one-based global Font records, later indices address
    /// this chart's own Font records.
    fn font(&self, raw: &RawChart, index: u16) -> Option<super::super::styles::ChartFont> {
        let index = if index == 0 { raw.default_font? } else { index };
        if index == 0 {
            return None;
        }
        if usize::from(index) <= self.global_font_count {
            (self.global_font)(index)
        } else {
            let local = usize::from(index) - self.global_font_count - 1;
            raw.local_fonts
                .get(local)
                .and_then(|data| (self.decode_font)(data))
        }
    }

    /// The format code of an IFmt; `None` for an id nothing defines.
    fn format_code(&self, ifmt: u16) -> Option<String> {
        (self.format_record)(ifmt)
            .or_else(|| builtin_number_format_code(ifmt.into()).map(str::to_owned))
    }

    /// The IFmt a series part is displayed with. A linked part takes the
    /// format of its first source cell, as Excel does for XLSX charts; the
    /// stored ifmt stands in when the source is not in this workbook.
    fn part_format(&self, series: &super::reader::Series, part: usize) -> Option<u16> {
        let stored = series.number_formats[part]?;
        if !stored.unlinked {
            let source = series.references[part].as_deref();
            if let Some(ifmt) = source.and_then(self.source_format) {
                return Some(ifmt);
            }
        }
        Some(stored.ifmt)
    }

    /// The format codes of the category cells whose format differs from
    /// `first`, that of the whole linked part. In Excel's PDF of the control
    /// `xls-stored-format` each category label has the date format of its own
    /// cell, in no case that of the first cell or the stored ifmt.
    /// `numbers` holds the numeric categories. A data cache is not known to
    /// have a point for every cell (rows can be hidden), so a cell counts only
    /// where it holds the number of its point. A skipped cell that holds the
    /// same number as the point is not told apart.
    fn category_formats(
        &self,
        series: &super::reader::Series,
        first: Option<u16>,
        numbers: &[Option<f64>],
        budget: &std::cell::Cell<usize>,
    ) -> Result<Option<Vec<Option<String>>>, String> {
        let source = series.references[2].as_deref();
        let (
            Some(source),
            Some(NumberFormat {
                unlinked: false, ..
            }),
        ) = (source, series.number_formats[2])
        else {
            return Ok(None);
        };
        // The formats are read into a list of the points before the codes are.
        let slots =
            std::mem::size_of::<Option<(f64, u16)>>() + std::mem::size_of::<Option<String>>();
        charge(
            budget,
            numbers
                .len()
                .checked_mul(slots)
                .ok_or("XLS chart allocation overflow")?,
        )?;
        let cells = (self.point_formats)(source, numbers.len());
        let own = |(cell, number): (&Option<(f64, u16)>, &Option<f64>)| {
            cell.filter(|(value, ifmt)| Some(*value) == *number && Some(*ifmt) != first)
                .map(|(_, ifmt)| ifmt)
        };
        if !cells.iter().zip(numbers).any(|point| own(point).is_some()) {
            return Ok(None);
        }
        let mut codes = Vec::with_capacity(numbers.len());
        for point in cells.iter().zip(numbers) {
            let code = own(point).map(|ifmt| self.format_code(ifmt).unwrap_or("General".into()));
            charge(budget, code.as_ref().map_or(0, String::len))?;
            codes.push(code);
        }
        Ok(Some(codes))
    }

    /// Format code of a data label, `None` for the renderer's default. A
    /// linked label shows its value in the format of the values; a linked
    /// percentage is a share of the total and has the default 0% instead.
    fn label_code(
        &self,
        format: Option<NumberFormat>,
        values: Option<&str>,
        percent: bool,
    ) -> Option<String> {
        format
            .filter(|format| format.unlinked)
            .and_then(|format| self.format_code(format.ifmt))
            .or_else(|| values.filter(|_| !percent).map(str::to_owned))
    }

    /// Color of automatic object `index` of `count`: theme accentN (N = i mod 6 + 1),
    /// darker or lighter in each set of six as in the numeric chart styles.
    fn accent(&self, index: usize, count: usize) -> Option<String> {
        self.theme[4 + index % 6].as_deref().map(|hex| {
            let accent = hex.trim_start_matches('#').to_uppercase();
            vary_pattern_set(&accent, index, count, TintMode::PowerPointLinear)
        })
    }
}

struct Paint {
    fill: Option<String>,
    fill_hidden: bool,
    line: Option<String>,
    line_hidden: bool,
    line_width_emu: Option<u32>,
    /// ST_PresetLineDash of the line.
    line_dash: Option<String>,
}

/// The shared chart model carries RRGGBB without a leading '#'.
fn hex(value: String) -> String {
    value.trim_start_matches('#').to_uppercase()
}

fn child<'a, 'input>(
    parent: roxmltree::Node<'a, 'input>,
    name: &str,
) -> Option<roxmltree::Node<'a, 'input>> {
    parent
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == name)
}

/// Shape XML (DrawingML spPr) fill/line, resolved with the workbook theme.
/// A verified but empty stream is an empty spPr: automatic formatting, which
/// supersedes the BIFF records (ShapePropsStream is their superset, 2.4.258).
/// Excel then draws the chart-style automatic colors, as for XLSX.
fn xml_paint(xml: &str, palette: &Palette<'_>) -> Option<Paint> {
    if xml.trim().is_empty() {
        return Some(Paint {
            fill: None,
            fill_hidden: false,
            line: None,
            line_hidden: false,
            line_width_emu: None,
            line_dash: None,
        });
    }
    let document = ooxml_common::depth::parse_guarded(xml).ok()?;
    let root = document.root_element();
    if root.tag_name().name() != "spPr" {
        return None;
    }
    let fill = child(root, "solidFill")
        .and_then(|node| parse_color_node(node, palette, TintMode::PowerPointLinear))
        .map(hex);
    let fill_hidden = child(root, "noFill").is_some();
    let line_node = child(root, "ln");
    let line = line_node
        .and_then(|ln| child(ln, "solidFill"))
        .and_then(|node| parse_color_node(node, palette, TintMode::PowerPointLinear))
        .map(hex);
    let line_hidden = line_node.and_then(|ln| child(ln, "noFill")).is_some();
    let line_width_emu = line_node
        .and_then(|ln| ln.attribute("w"))
        .and_then(|w| w.parse().ok());
    let line_dash = line_node
        .and_then(|ln| child(ln, "prstDash"))
        .and_then(|dash| dash.attribute("val"))
        .map(str::to_owned);
    Some(Paint {
        fill,
        fill_hidden,
        line,
        line_hidden,
        line_width_emu,
        line_dash,
    })
}

fn biff_paint(format: &Format, palette: &Palette<'_>) -> Paint {
    let u16_at = |bytes: &[u8], at: usize| u16::from_le_bytes([bytes[at], bytes[at + 1]]);
    let (mut fill, mut fill_hidden) = (None, false);
    if let Some(area) = format.area {
        let automatic = u16_at(&area, 10) & 1 != 0;
        let pattern = u16_at(&area, 8);
        if !automatic {
            if pattern == 0 {
                fill_hidden = true;
            } else {
                fill = (palette.icv)(u16_at(&area, 12)).map(hex);
            }
        }
    }
    let (mut line, mut line_hidden) = (None, false);
    let (line_width_emu, mut line_dash) = (None, None);
    if let Some(format) = format.line {
        let automatic = u16_at(&format, 8) & 1 != 0;
        let pattern = u16_at(&format, 4);
        if !automatic {
            if pattern == 5 {
                line_hidden = true;
            } else {
                line = (palette.icv)(u16_at(&format, 10)).map(hex);
                // Excel writes these beside the same values of prstDash. The
                // other styles are not known to have a counterpart.
                line_dash = match pattern {
                    1 => Some("dash".into()),
                    2 => Some("dot".into()),
                    3 => Some("dashDot".into()),
                    4 => Some("lgDashDotDot".into()),
                    _ => None,
                };
                // LineFormat.we (2.4.156) names hairline/narrow/medium/wide
                // weights without a normative length; leave the width to the
                // renderer rather than inventing point values.
            }
        }
    }
    Paint {
        fill,
        fill_hidden,
        line,
        line_hidden,
        line_width_emu,
        line_dash,
    }
}

/// The lines of a text with their formatted runs. A run is its first UTF-16
/// unit and its font.
fn text_lines(
    text: &[u16],
    runs: &[(u16, u16)],
    raw: &RawChart,
    palette: &Palette<'_>,
    budget: &std::cell::Cell<usize>,
) -> Result<Vec<Vec<ChartTextRun>>, String> {
    let mut lines = Vec::new();
    let mut open = Vec::new();
    let starts = runs.iter().map(|run| usize::from(run.0));
    let ends = starts.skip(1).chain([text.len()]);
    for (&(start, font), end) in runs.iter().zip(ends) {
        let Some(text) = text.get(usize::from(start)..end) else {
            continue;
        };
        let font = palette.font(raw, font);
        let text = String::from_utf16_lossy(text);
        for (line, text) in text.split(['\n', '\r']).enumerate() {
            if line > 0 {
                lines.push(std::mem::take(&mut open));
            }
            let name = font.as_ref().map(|font| font.name.clone());
            charge(
                budget,
                std::mem::size_of::<ChartTextRun>()
                    + text.len()
                    + name.as_ref().map_or(0, String::len),
            )?;
            open.push(ChartTextRun {
                text: text.to_owned(),
                font_size_hpt: font.as_ref().map(|font| i32::from(font.size_twips) * 5),
                bold: font.as_ref().map(|font| font.bold),
                italic: font.as_ref().map(|font| font.italic),
                color: font.as_ref().and_then(|font| font.color.clone()).map(hex),
                color_paint_authored: None,
                color_hidden: None,
                font_face: name,
                language: None,
                baseline: None,
                letter_spacing: None,
                paragraph_align: None,
            });
        }
    }
    lines.push(open);
    Ok(lines)
}

/// The runs of a chart title in more than one font.
fn title_runs(
    raw: &RawChart,
    palette: &Palette<'_>,
    budget: &std::cell::Cell<usize>,
) -> Result<Option<Vec<ChartTextRun>>, String> {
    let Some(title) = raw.title.as_ref() else {
        return Ok(None);
    };
    let text: Vec<u16> = title.encode_utf16().collect();
    // Excel ends the list with a run at the end of the text.
    let mut runs = raw.title_runs.clone();
    runs.retain(|run| usize::from(run.0) < text.len());
    let starts = runs.first().is_some_and(|run| run.0 == 0);
    if !starts || runs.iter().all(|run| run.1 == runs[0].1) {
        return Ok(None);
    }
    let line_break = || ChartTextRun {
        text: "\n".into(),
        font_size_hpt: None,
        bold: None,
        italic: None,
        color: None,
        color_paint_authored: None,
        color_hidden: None,
        font_face: None,
        language: None,
        baseline: None,
        letter_spacing: None,
        paragraph_align: None,
    };
    let mut joined = Vec::new();
    for (index, line) in text_lines(&text, &runs, raw, palette, budget)?
        .into_iter()
        .enumerate()
    {
        if index > 0 {
            joined.push(line_break());
        }
        joined.extend(line.into_iter().filter(|run| !run.text.is_empty()));
    }
    Ok(Some(joined))
}

/// A text shape drawn on the chart. Its lines are paragraphs, as in the shapes
/// of a sheet.
fn text_box(
    shape: &super::reader::TextBox,
    raw: &RawChart,
    palette: &Palette<'_>,
    budget: &std::cell::Cell<usize>,
) -> Result<ChartTextBox, String> {
    let [left, top, right, bottom] = shape.corners.map(|at| f64::from(at) / 4000.0);
    let align = match (shape.alignment >> 1) & 7 {
        2 => "ctr",
        3 => "r",
        4 => "just",
        7 => "dist",
        _ => "l",
    };
    let paragraphs = text_lines(&shape.text, &shape.runs, raw, palette, budget)?
        .into_iter()
        .map(|runs| ChartTextParagraph {
            runs,
            align: Some(align.into()),
        })
        .collect();
    // The defaults of MS-ODRAW 2.3.21: 0.1 and 0.05 inches.
    let inset = |index: usize, default| {
        shape.text_properties[index].map_or(default, |value| i64::from(value as i32))
    };
    Ok(ChartTextBox {
        x: left,
        y: top,
        w: right - left,
        h: bottom - top,
        paragraphs,
        vertical_anchor: match (shape.alignment >> 4) & 7 {
            2 => Some("ctr".into()),
            3 => Some("b".into()),
            _ => None,
        },
        wrap: (shape.text_properties[4] == Some(2)).then(|| "none".into()),
        l_ins: inset(0, 91_440),
        t_ins: inset(1, 45_720),
        r_ins: inset(2, 91_440),
        b_ins: inset(3, 45_720),
    })
}

/// The place of an axis title and its turn as `a:bodyPr@rot`. Text.trot (MS-XLS
/// 2.4.324) counts the degrees counterclockwise up to 90, and from 91 those above
/// 90 clockwise. 255 is stacked text.
fn axis_title_place(raw: &RawChart, key: (usize, u16)) -> (Option<ChartManualLayout>, Option<i32>) {
    let Some((layout, turn)) = raw.axis_title_places.get(&key) else {
        return (None, None);
    };
    let degrees = match i32::from(*turn) {
        turn @ 0..=90 => Some(-turn),
        turn @ 91..=180 => Some(turn - 90),
        _ => None,
    };
    let layout = layout.as_ref().map(manual_layout);
    (layout, degrees.map(|degrees| degrees * 60_000))
}

/// The frame around a title. An automatic paint has none.
fn frame_style(frame: Option<&Format>, palette: &Palette<'_>) -> Option<ChartExElementStyle> {
    let paint = paint(frame?, palette);
    let line = paint.line.is_some();
    (line || paint.fill.is_some()).then(|| ChartExElementStyle {
        fill_paint_authored: paint.fill.is_some().then_some(true),
        fill_colors: paint.fill.map(|color| vec![Some(color)]),
        line_paint_authored: line.then_some(true),
        line_colors: paint.line.map(|color| vec![Some(color)]),
        line_width_emu: paint.line_width_emu,
        line_dash: paint.line_dash,
        ..ChartExElementStyle::default()
    })
}

/// The frame around a data label, likewise.
fn label_box(frame: Option<&Format>, palette: &Palette<'_>) -> Option<ChartLabelBox> {
    let paint = paint(frame?, palette);
    (paint.line.is_some() || paint.fill.is_some()).then(|| ChartLabelBox {
        fill: paint.fill,
        border_color: paint.line,
        border_width_emu: paint.line_width_emu,
        border_dash: paint.line_dash,
        ..ChartLabelBox::default()
    })
}

fn paint(format: &Format, palette: &Palette<'_>) -> Paint {
    match format
        .shape_xml
        .get(&0)
        .and_then(|xml| xml_paint(xml, palette))
    {
        Some(xml) => xml,
        None => biff_paint(format, palette),
    }
}

/// The width of an automatic line, or of one whose shape XML states no width, by
/// the weight that LineFormat records (2.4.156). Excel's PDFs show 0.75 pt for
/// "hairline" and 1 pt for "narrow"; no file shows the other weights.
fn recorded_width(format: &Format) -> Option<u32> {
    match format.line?[6..8] {
        [0xff, 0xff] => Some(9525),
        [0, 0] => Some(12700),
        _ => None,
    }
}

/// The line of an axis. In Excel's PDFs an automatic one (an empty
/// ShapePropsStream) is the text color at 75 %, the automatic axis line of
/// Office 2007 in DrawingML, and an automatic LineFormat alone is black.
fn axis_line(axis: &Axis, palette: &Palette<'_>) -> Paint {
    let mut line = paint(&axis.format, palette);
    if line.line_hidden || axis.format.line.is_none() {
        return line;
    }
    let styled = axis.format.shape_xml.contains_key(&0);
    if line.line.is_none() {
        line.line = if styled {
            const AUTOMATIC: &str = concat!(
                r#"<a:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ln>"#,
                r#"<a:solidFill><a:schemeClr val="tx1"><a:tint val="75000"/></a:schemeClr>"#,
                "</a:solidFill></a:ln></a:spPr>",
            );
            xml_paint(AUTOMATIC, palette).and_then(|paint| paint.line)
        } else {
            Some("000000".into())
        };
    }
    if styled {
        line.line_width_emu = line.line_width_emu.or_else(|| recorded_width(&axis.format));
    }
    line
}

/// The major (0) or minor (1) gridlines of an axis, as in DrawingML: an axis
/// without them has none, and automatic ones carry no paint.
fn gridlines(axis: &Axis, minor: usize, palette: &Palette<'_>) -> Option<Paint> {
    let xml = axis.format.shape_xml.get(&(minor as u16 + 1));
    let mut paint = paint(&Format::of_line(axis.gridlines[minor]?, xml), palette);
    if paint.line.is_none() && !paint.line_hidden {
        // A stream without a line is automatic; the record then holds the
        // colour Excel resolved for it.
        let record = biff_paint(&Format::of_line(axis.gridlines[minor]?, None), palette);
        paint.line = record.line;
        paint.line_width_emu = recorded_width(&Format::of_line(axis.gridlines[minor]?, None));
    }
    (!paint.line_hidden).then_some(paint)
}

/// The gridlines of the primary axes. The category axis slots hold the X axis of
/// a scatter chart.
fn axis_gridlines(model: &mut ChartModel, raw: &RawChart, palette: &Palette<'_>) {
    for axis in raw.axes.iter().filter(|a| a.axis_group == 0) {
        for minor in [0, 1] {
            let paint = gridlines(axis, minor, palette);
            let shown = Some(paint.is_some());
            let (color, width, dash) = paint.map_or((None, None, None), |paint| {
                (paint.line, paint.line_width_emu, paint.line_dash)
            });
            match (axis.kind, minor) {
                (0, 0) => {
                    model.cat_axis_major_gridlines = shown;
                    model.cat_axis_gridline_color = color;
                    model.cat_axis_gridline_width_emu = width;
                    model.cat_axis_gridline_dash = dash;
                }
                (0, _) => {
                    model.cat_axis_minor_gridlines = shown;
                    model.cat_axis_minor_gridline_color = color;
                    model.cat_axis_minor_gridline_width_emu = width;
                    model.cat_axis_minor_gridline_dash = dash;
                }
                (1, 0) => {
                    model.val_axis_major_gridlines = shown;
                    model.val_axis_gridline_color = color;
                    model.val_axis_gridline_width_emu = width;
                    model.val_axis_gridline_dash = dash;
                }
                (1, _) => {
                    model.val_axis_minor_gridlines = shown;
                    model.val_axis_minor_gridline_color = color;
                    model.val_axis_minor_gridline_width_emu = width;
                    model.val_axis_minor_gridline_dash = dash;
                }
                _ => {}
            }
        }
    }
}

/// The paint of high-low lines, up bars and down bars. Unlike other elements,
/// automatic ones (an empty or missing shape XML) are drawn as their BIFF records
/// say: Excel's PDFs show the color of GelFrame, and the `recorded_width`. A line
/// that the shape XML does not state is an automatic one, too.
fn decoration_paint(format: &Format, palette: &Palette<'_>) -> Paint {
    let mut paint = biff_paint(format, palette);
    if paint.fill.is_some() {
        let gel = format.gel_frame.as_deref();
        paint.fill = gel.and_then(solid_gel_fill).or(paint.fill);
    }
    if paint.line.is_some() {
        paint.line_width_emu = recorded_width(format);
    }
    let xml = format.shape_xml.get(&0);
    let xml = xml.filter(|xml| !xml.trim().is_empty());
    match xml.and_then(|xml| xml_paint(xml, palette)) {
        Some(stated) if stated.line.is_some() || stated.line_hidden => stated,
        Some(stated) => Paint {
            fill: stated.fill,
            fill_hidden: stated.fill_hidden,
            line_width_emu: stated.line_width_emu.or(paint.line_width_emu),
            line_dash: stated.line_dash.or(paint.line_dash),
            ..paint
        },
        None => paint,
    }
}

fn is_line(group: &Group) -> bool {
    matches!(group.kind, GroupKind::Line { .. })
}

/// The high-low lines and the up and down bars of a line chart group. A stock
/// chart is such a group in BIFF.
fn line_group_decorations(
    group: &Group,
    group_index: u32,
    palette: &Palette<'_>,
) -> Option<ChartLineGroupDecorations> {
    let hi_low_lines = group.high_low_lines.as_ref().map(|format| {
        let paint = decoration_paint(format, palette);
        ChartDecorationLineStyle {
            color: paint.line,
            width_emu: paint.line_width_emu,
            dash: paint.line_dash,
            hidden: paint.line_hidden.then_some(true),
            ..Default::default()
        }
    });
    let bar = |format: &Format| {
        let paint = decoration_paint(format, palette);
        ChartStockBarPaint {
            fill_color: paint.fill,
            fill_hidden: paint.fill_hidden.then_some(true),
            line_color: paint.line,
            line_width_emu: paint.line_width_emu,
            line_dash: paint.line_dash,
            line_hidden: paint.line_hidden.then_some(true),
            ..Default::default()
        }
    };
    let up_down_bars = match group.drop_bars.as_slice() {
        [(gap, up), (_, down)] => Some(ChartStockUpDownBarStyle {
            gap_width_percent: f64::from(*gap),
            up: bar(up),
            down: bar(down),
        }),
        _ => None,
    };
    (hi_low_lines.is_some() || up_down_bars.is_some()).then_some(ChartLineGroupDecorations {
        group_index,
        drop_lines: None,
        hi_low_lines,
        up_down_bars,
    })
}

/// A date axis (AxcExt.fDateAxis) as DrawingML has it. The renderer chooses the
/// automatic units, which have no value here.
fn date_axis_units(model: &mut ChartModel, dates: &DateUnits, date1904: bool) {
    let name = |unit: u16| ["days", "months", "years"].get(usize::from(unit)).copied();
    let step = |unit: Option<(u16, u16)>| {
        let (count, unit) = unit.filter(|(count, _)| *count > 0)?;
        Some((f64::from(count), name(unit)?.to_string()))
    };
    // The bounds count days or months. Excel stores January 2020 as the month
    // 1440. No file shows how it counts years, or months of the 1904 system.
    let bound = |value: Option<u16>| match dates.stored_base {
        0 => value.map(f64::from),
        1 if !date1904 => value.map(first_day_of_month),
        _ => None,
    };
    (model.cat_axis_min, model.cat_axis_max) = (bound(dates.min), bound(dates.max));
    model.cat_axis_is_date = Some(true);
    model.cat_axis_base_time_unit = dates.base.and_then(name).map(str::to_owned);
    (model.cat_axis_major_unit, model.cat_axis_major_time_unit) = step(dates.major).unzip();
    (model.cat_axis_minor_unit, model.cat_axis_minor_time_unit) = step(dates.minor).unzip();
}

/// The serial of the first day of a month counted from January 1900.
fn first_day_of_month(month: u16) -> f64 {
    let (year, month) = (1900 + u32::from(month / 12), usize::from(month % 12));
    // 1900 counts as a leap year in the serials of Excel.
    let leap = |year: u32| {
        year.is_multiple_of(4) && (!year.is_multiple_of(100) || year.is_multiple_of(400))
            || year == 1900
    };
    let days = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334][month];
    let before: u32 = (1900..year).map(|year| 365 + u32::from(leap(year))).sum();
    f64::from(1 + before + days + u32::from(leap(year) && month > 1))
}

/// The line of the value axis of a radar chart, which stands on every spoke. The
/// shared renderer takes a value axis without a color for the automatic one of
/// Office 2007 and later, which has no line. In BIFF that is an empty
/// ShapePropsStream; an automatic LineFormat alone is a black line.
fn radar_axis(model: &mut ChartModel, raw: &RawChart, palette: &Palette<'_>) {
    let mut axes = raw.axes.iter();
    if let Some(axis) = axes.find(|a| a.axis_group == 0 && a.kind == 1) {
        let line = paint(&axis.format, palette);
        let biff = !axis.format.shape_xml.contains_key(&0);
        model.val_axis_line_hidden = line.line_hidden;
        model.val_axis_line_color = line.line.or_else(|| biff.then(|| "000000".into()));
        model.val_axis_line_width_emu = line.line_width_emu;
    }
}

/// A bound or interval of the value axis of a chart group.
///
/// MS-XLS Bar/Line/Area f100 (2.4.15 / 2.4.155 / 2.4.2) declares percentage
/// stacking. Office BIFF percent-stacked bar output stores a 50%-step ValueRange
/// interval as 50 percentage points, while the canonical OOXML model stores 0.5;
/// ValueRange (2.4.341) itself does not spell out this format-unit distinction.
/// All f100 families share that percentage axis. Convert bounds and both authored
/// intervals together to ratios; the shared renderer performs the inverse x100
/// conversion. Select by the authored group, never by the scalar's magnitude.
fn axis_value(kind: GroupKind, value: f64) -> f64 {
    match kind {
        GroupKind::Bar {
            stacked: true,
            percent: true,
            ..
        }
        | GroupKind::Line {
            stacked: true,
            percent: true,
        }
        | GroupKind::Area {
            stacked: true,
            percent: true,
        } => value / 100.0,
        _ => value,
    }
}

/// Whether the axis was deleted. Excel then keeps its records and states an axis
/// line that is not displayed (LineFormat, MS-XLS 2.4.156: fAxisOn 0, lns 5);
/// for an axis that only has no line it sets fAxisOn.
fn axis_deleted(axis: &Axis) -> bool {
    axis.format
        .line
        .is_some_and(|line| line[4..6] == [5, 0] && line[8] & 4 == 0)
}

/// The modes of a layout (MS-XLS 2.5.62) as c:xMode and its like have them. An
/// automatic part is a factor of 0, or has no value: see `layout_values`.
fn layout_modes(layout: &Layout) -> [String; 4] {
    layout
        .modes
        .map(|mode| if mode == 2 { "edge" } else { "factor" }.into())
}

fn layout_values(layout: &Layout) -> [Option<f64>; 4] {
    std::array::from_fn(|at| (layout.modes[at] != 0).then_some(layout.values[at]))
}

fn manual_layout(layout: &Layout) -> ChartManualLayout {
    let [x_mode, y_mode, w_mode, h_mode] = layout_modes(layout);
    let [x, y, w, h] = layout_values(layout);
    ChartManualLayout {
        x_mode,
        y_mode,
        w_mode,
        h_mode,
        layout_target: None,
        x: x.unwrap_or(0.0),
        y: y.unwrap_or(0.0),
        w,
        h,
    }
}

type AxisFormat = (Option<String>, Option<ChartAxisNumberFormat>);

/// An axis of the second group (AxisParent.iax 1): the value axis, or the
/// category axis or X axis (`axis.kind` 0).
fn secondary_axis(
    raw: &RawChart,
    axis: &Axis,
    kind: GroupKind,
    (format_code, number_format): AxisFormat,
    palette: &Palette<'_>,
) -> SecondaryValueAxis {
    let value = |value: Option<f64>| value.map(|value| axis_value(kind, value));
    let max = |axis: &Axis| axis.max_cross.then(|| "max".to_owned());
    let mut axes = raw.axes.iter();
    // A deleted value axis states no crossing: Excel then stands the columns on
    // the bottom, where a deleted category axis alone leaves them hanging.
    let crossed = axes.find(|a| {
        a.axis_group == 1 && a.kind == 1 - axis.kind && !(a.kind == 1 && axis_deleted(a))
    });
    let line = axis_line(axis, palette);
    let font = axis.font.and_then(|index| palette.font(raw, index));
    let [major, minor] = [0, 1].map(|index| gridlines(axis, index, palette));
    let mut model = SecondaryValueAxis {
        min: value(axis.min),
        max: value(axis.max),
        major_unit: value(axis.major),
        minor_unit: value(axis.minor),
        orientation: axis.reversed.then(|| "maxMin".into()),
        crosses: crossed.and_then(max),
        // Titles of the value axis and of the category axis: ObjectLink 2 and 3.
        title: raw.axis_titles.get(&(1, 3 - axis.kind)).cloned(),
        hidden: axis_deleted(axis),
        format_code,
        number_format,
        date_axis: axis.date_axis.then_some(true),
        tick_label_skip: axis.tick_label_skip.filter(|_| !axis.auto_label_skip),
        tick_mark_skip: axis.tick_mark_skip,
        major_tick_mark: axis.ticks.map_or("out", |ticks| ticks.major).into(),
        minor_tick_mark: axis.ticks.map(|ticks| ticks.minor.into()),
        tick_label_pos: axis.ticks.map(|ticks| ticks.labels.into()),
        line_paint_authored: (line.line_hidden || line.line.is_some()).then_some(true),
        line_color: line.line,
        line_width_emu: line.line_width_emu,
        line_dash: line.line_dash,
        line_hidden: line.line_hidden,
        major_gridlines: major.is_some(),
        minor_gridlines: minor.is_some(),
        ..Default::default()
    };
    if let Some(paint) = major {
        model.major_gridline_color = paint.line;
        model.major_gridline_width_emu = paint.line_width_emu;
        model.major_gridline_dash = paint.line_dash;
    }
    if let Some(paint) = minor {
        model.minor_gridline_color = paint.line;
        model.minor_gridline_width_emu = paint.line_width_emu;
        model.minor_gridline_dash = paint.line_dash;
    }
    if let Some(font) = font {
        model.font_size_hpt = Some(i32::from(font.size_twips) * 5);
        model.font_bold = Some(font.bold);
        model.font_italic = Some(font.italic);
        model.font_color = font.color.map(hex);
        model.font_face = Some(font.name);
    }
    let link = 3 - axis.kind;
    let title_font = raw.axis_title_fonts.get(&(1, link)).copied();
    if let Some(font) = title_font.and_then(|index| palette.font(raw, index)) {
        model.title_font_size_hpt = Some(i32::from(font.size_twips) * 5);
        model.title_font_bold = Some(font.bold);
        model.title_font_italic = Some(font.italic);
        model.title_font_color = font.color.map(hex);
        model.title_font_face = Some(font.name);
    }
    model.title_style = frame_style(raw.axis_title_frames.get(&(1, link)), palette);
    (model.title_manual_layout, model.title_rotation) = axis_title_place(raw, (1, link));
    model
}

fn number_text(value: f64) -> String {
    if value.fract() == 0.0 && value.abs() < 1e15 {
        format!("{}", value as i64)
    } else {
        format!("{value}")
    }
}

fn series_type(kind: GroupKind) -> &'static str {
    match kind {
        GroupKind::Bar { .. } => "bar",
        GroupKind::Line { .. } => "line",
        GroupKind::Area { .. } => "area",
        GroupKind::Pie { hole, .. } if hole > 0 => "doughnut",
        GroupKind::Pie { .. } | GroupKind::OfPie => "pie",
        GroupKind::Scatter { .. } => "scatter",
        GroupKind::Radar { .. } => "radar",
        GroupKind::Surface { .. } => "surface",
    }
}

fn chart_type(kind: GroupKind) -> String {
    match kind {
        GroupKind::Bar {
            horizontal,
            stacked,
            percent,
            ..
        } => ooxml_common::chart::canonical_chart_type(
            "bar",
            if horizontal { "bar" } else { "col" },
            grouping(stacked, percent),
        ),
        GroupKind::Line { stacked, percent } => {
            ooxml_common::chart::canonical_chart_type("line", "", grouping(stacked, percent))
        }
        GroupKind::Area { stacked, percent } => {
            ooxml_common::chart::canonical_chart_type("area", "", grouping(stacked, percent))
        }
        GroupKind::Pie { hole, .. } if hole > 0 => "doughnut".into(),
        GroupKind::Pie { .. } => "pie".into(),
        GroupKind::OfPie => "ofPie".into(),
        GroupKind::Scatter { bubbles: Some(_) } => "bubble".into(),
        GroupKind::Scatter { bubbles: None } => "scatter".into(),
        GroupKind::Radar { .. } => "radar".into(),
        GroupKind::Surface { .. } => "surface".into(),
    }
}

fn grouping(stacked: bool, percent: bool) -> &'static str {
    match (stacked, percent) {
        (true, true) => "percentStacked",
        (true, false) => "stacked",
        _ => "clustered",
    }
}

/// MarkerFormat.imk (MS-XLS 2.4.160) -> ST_MarkerStyle. The short and long
/// bar markers are the "dot" and "dash" styles of the same Office marker set.
fn marker_symbol(imk: u16) -> Option<&'static str> {
    Some(match imk {
        0 => "none",
        1 => "square",
        2 => "diamond",
        3 => "triangle",
        4 => "x",
        5 => "star",
        6 => "dot",
        7 => "dash",
        8 => "circle",
        9 => "plus",
        _ => return None,
    })
}

struct Marker {
    symbol: Option<&'static str>,
    size_pt: Option<f64>,
    fill: Option<String>,
    line: Option<String>,
    line_width_emu: u32,
}

fn marker(format: &Format, palette: &Palette<'_>) -> Option<Marker> {
    let data = format.marker?;
    let u16_at = |at: usize| u16::from_le_bytes([data[at], data[at + 1]]);
    let flags = u16_at(10);
    if flags & 1 != 0 {
        // fAuto: automatic marker formatting.
        return None;
    }
    let xml = format
        .shape_xml
        .get(&1)
        .and_then(|xml| xml_paint(xml, palette));
    let line_width_emu = xml.as_ref().and_then(|paint| paint.line_width_emu);
    let (fill, line) = match xml {
        Some(paint) => (paint.fill, paint.line),
        None => (
            (flags & 0x10 == 0)
                .then(|| (palette.icv)(u16_at(14)).map(hex))
                .flatten(),
            (flags & 0x20 == 0)
                .then(|| (palette.icv)(u16_at(12)).map(hex))
                .flatten(),
        ),
    };
    let size = u32::from_le_bytes([data[16], data[17], data[18], data[19]]);
    Some(Marker {
        symbol: marker_symbol(u16_at(8)),
        // miSize is in twips (1/20 point).
        size_pt: (size > 0).then(|| f64::from(size) / 20.0),
        fill,
        line,
        // MarkerFormat has no width; Excel's PDFs stroke every symbol with 1 pt.
        line_width_emu: line_width_emu.unwrap_or(12_700),
    })
}

/// AttachedLabel (MS-XLS 2.4.5) flags -> series data labels.
fn data_labels(flags: u16) -> Option<ooxml_common::chart::ChartSeriesDataLabels> {
    let labels = ooxml_common::chart::ChartSeriesDataLabels {
        show_val: flags & 0x01 != 0,
        show_percent: flags & 0x02 != 0 || flags & 0x04 != 0,
        show_cat_name: flags & 0x10 != 0 || flags & 0x04 != 0,
        show_bubble_size: flags & 0x20 != 0,
        show_ser_name: flags & 0x40 != 0,
        ..Default::default()
    };
    (labels.show_val
        || labels.show_percent
        || labels.show_cat_name
        || labels.show_bubble_size
        || labels.show_ser_name)
        .then_some(labels)
}

/// The chart model leaves a General format out, as for XLSX. FORMAT records
/// of other producers spell the keyword "GENERAL".
fn drop_general(code: Option<String>) -> Option<String> {
    code.filter(|code| !code.is_empty() && !code.eq_ignore_ascii_case("General"))
}

/// Resolves a BRAI worksheet reference (rgce) to its cells in order.
pub(crate) type References<'a> = dyn Fn(&[u8]) -> Result<Option<Vec<Option<Cached>>>, String> + 'a;

/// Project a raw chart. Returns `None` when there is no drawable series.
/// The chart data cache is authoritative when present (MS-XLS 2.2.3.2);
/// otherwise series parts are read from the referenced worksheet cells.
#[cfg(test)]
type UnboundedReferences = dyn Fn(&[u8]) -> Option<Vec<Option<Cached>>>;

#[cfg(test)]
pub(crate) fn project(
    raw: &RawChart,
    palette: &Palette<'_>,
    references: &UnboundedReferences,
) -> Option<ChartModel> {
    project_bounded(
        raw,
        palette,
        &|bytes| Ok(references(bytes)),
        &std::cell::Cell::new(usize::MAX),
    )
    .unwrap()
}

fn charge(budget: &std::cell::Cell<usize>, bytes: usize) -> Result<(), String> {
    let left = budget
        .get()
        .checked_sub(bytes)
        .ok_or_else(|| crate::rejection::resource("XLS chart model retention budget exceeded"))?;
    budget.set(left);
    Ok(())
}

fn category_text(value: Option<Cached>, budget: &std::cell::Cell<usize>) -> Result<String, String> {
    Ok(match value {
        Some(Cached::Text(text)) => text,
        Some(Cached::Number(number)) => {
            let text = number_text(number);
            charge(budget, text.len())?;
            text
        }
        None => String::new(),
    })
}

/// Workbook aggregate admission includes typed slots, reference/cache copies,
/// and generated categories before each potentially amplified allocation.
pub(crate) fn project_bounded(
    raw: &RawChart,
    palette: &Palette<'_>,
    references: &References<'_>,
    budget: &std::cell::Cell<usize>,
) -> Result<Option<ChartModel>, String> {
    let Some(primary) = raw.groups.first() else {
        return Ok(None);
    };
    let values = raw.cache.get(&1);
    let categories = raw.cache.get(&2);
    let bubbles = raw.cache.get(&3);
    let point_count = |cache: Option<&std::collections::BTreeMap<(u16, u16), Cached>>,
                       series: u16| {
        cache.map_or(0, |cache| {
            cache
                .range((series, 0)..=(series, u16::MAX))
                .map(|((_, point), _)| usize::from(*point) + 1)
                .max()
                .unwrap_or(0)
        })
    };
    let mut model = ChartModel {
        // Labels beyond the axis range are hidden as in files of Office 2007;
        // no Excel export of an .xls file covers it.
        show_data_labels_over_max: Some(false),
        chart_type: chart_type(primary.kind),
        title: raw.title.clone(),
        title_present: raw.title.is_some(),
        cat_axis_cross_between: "between".into(),
        val_axis_major_tick_mark: "out".into(),
        cat_axis_major_tick_mark: "out".into(),
        plot_visible_only: Some(raw.plot_visible_only),
        ..ChartModel::default()
    };
    if let Some(view) = primary.three_d {
        let pie = matches!(primary.kind, GroupKind::Pie { .. });
        // MS-XLS 2.4.46 -> ECMA-376 CT_View3D/CT_Bar3DChart. f3DScaling
        // makes pcHeight automatic; copying its resolved number to an authored
        // hPercent changes the scene aspect ratio. BIFF pie pcHeight instead
        // specifies thickness, not OOXML's default-thickness multiplier, so
        // keep the shared painter's automatic pie thickness until that unit
        // conversion is supported. fWalls2D has no shared scene-model slot;
        // `ThreeD::apply_overrides` has read the view overrides of CrtMlFrt.
        let authored_height = !pie && view.flags & 4 == 0;
        let bar_grouping = match primary.kind {
            GroupKind::Bar {
                stacked: true,
                percent: true,
                ..
            } => Some("percentStacked"),
            GroupKind::Bar { stacked: true, .. } => Some("stacked"),
            GroupKind::Bar { .. } if view.flags & 2 != 0 => Some("clustered"),
            GroupKind::Bar { .. } => Some("standard"),
            _ => None,
        };
        model.three_d = Some(ChartThreeD {
            view_3d_present: Some(true),
            rotation_x: Some(i32::from(view.rotation_x)),
            rotation_x_authored: Some(true),
            rotation_y: Some(u32::from(view.rotation_y)),
            rotation_y_authored: Some(true),
            height_percent: authored_height.then_some(f64::from(view.height)),
            height_percent_authored: Some(authored_height),
            depth_percent: Some(f64::from(view.depth)),
            depth_percent_authored: Some(true),
            perspective: (!pie).then_some(u32::from(view.perspective)),
            perspective_authored: Some(!pie),
            right_angle_axes: Some(view.flags & 1 == 0),
            right_angle_axes_authored: Some(true),
            gap_depth_percent: (!pie).then_some(f64::from(view.gap)),
            gap_depth_percent_authored: Some(!pie),
            bar_grouping: bar_grouping.map(str::to_string),
            shape: matches!(primary.kind, GroupKind::Bar { .. }).then(|| {
                primary
                    .default_format
                    .as_ref()
                    .and_then(|f| f.three_d_shape)
                    .unwrap_or("box")
                    .into()
            }),
            ..ChartThreeD::default()
        });
    }
    if let GroupKind::Scatter {
        bubbles: Some(bubbles),
    } = primary.kind
    {
        model.bubble_scale = Some(bubbles.size_ratio.into()).filter(|ratio| *ratio <= 300);
        model.bubble_size_represents = match bubbles.represents {
            1 => Some("area".into()),
            2 => Some("w".into()),
            _ => None,
        };
        model.show_negative_bubbles = Some(bubbles.show_negative);
    }
    if let GroupKind::Surface { wireframe } = primary.kind {
        // Surf.fFillSurface (MS-XLS 2.4.272) is independent of Chart3d.
        // The shared Surface painter currently remains planar even with a
        // retained 3-D view; projected Surface geometry is a renderer gap.
        model.surface_wireframe = Some(wireframe);
    }
    let mut series_models = Vec::new();
    // Per axis group, by the kind of the axis.
    let mut axis_formats: [Option<[AxisFormat; 2]>; 2] = [None, None];
    let single_level = raw
        .axes
        .iter()
        .any(|axis| axis.kind == 0 && axis.axis_group == 0 && axis.no_multi_level);
    // The number that Excel stores for an automatic color, else the place in the file.
    let color_number =
        |index: usize, series: &Series| series.color_index.map_or(index, usize::from);
    let automatic_colors = raw
        .series
        .iter()
        .enumerate()
        .filter(|(_, series)| !series.trend_or_error)
        .map(|(index, series)| color_number(index, series) + 1)
        .max()
        .unwrap_or(0);
    let only_series = raw
        .series
        .iter()
        .filter(|series| !series.trend_or_error)
        .count()
        == 1;
    // ChartFormat.fVaried colors the points of pies and of the only series of
    // the chart, never an area (Excel exports of these cases).
    let varied = |group: usize| {
        raw.groups.get(group).is_some_and(|format| {
            format.varied_colors
                && match format.kind {
                    GroupKind::Pie { .. } | GroupKind::OfPie => true,
                    GroupKind::Area { .. }
                    | GroupKind::Surface { .. }
                    | GroupKind::Radar { filled: true } => false,
                    _ => only_series,
                }
        })
    };
    for (index, series) in raw.series.iter().enumerate() {
        if series.trend_or_error {
            continue;
        }
        let key = index as u16;
        let group = raw.groups.get(usize::from(series.group)).unwrap_or(primary);
        let varied_points = varied(usize::from(series.group));
        let part = |numindex: u16,
                    cache: Option<&std::collections::BTreeMap<(u16, u16), Cached>>|
         -> Result<Vec<Option<Cached>>, String> {
            let count = point_count(cache, key);
            if count > 0 {
                charge(
                    budget,
                    count
                        .checked_mul(std::mem::size_of::<Option<Cached>>())
                        .ok_or("XLS chart allocation overflow")?,
                )?;
                let mut values = Vec::with_capacity(count);
                for point in 0..count {
                    let value = cache.and_then(|c| c.get(&(key, point as u16)));
                    if let Some(Cached::Text(text)) = value {
                        charge(budget, text.len())?;
                    }
                    values.push(value.cloned());
                }
                return Ok(values);
            }
            match series.references[usize::from(numindex)].as_deref() {
                Some(bytes) => Ok(references(bytes)?.unwrap_or_default()),
                None => Ok(Vec::new()),
            }
        };
        let cached_values = values;
        let values = part(1, values)?;
        charge(
            budget,
            values
                .len()
                .checked_mul(std::mem::size_of::<Option<f64>>())
                .ok_or("XLS chart allocation overflow")?,
        )?;
        let series_values = values
            .into_iter()
            .map(|value| match value {
                Some(Cached::Number(number)) => Some(number),
                _ => None,
            })
            .collect::<Vec<_>>();
        let count = series_values.len();
        // The cache of a range with several levels holds their joined texts, so
        // the levels come from the cells where they are in this workbook. An
        // axis without levels shows the joined texts, one under the other.
        // Excel leaves hidden cells out of the cache, also the text of a level
        // that covers visible ones (control `xls-attack-r2`, charts 1, 3 and 5).
        let joined = single_level && point_count(categories, key) > 0;
        let visible_only = raw.plot_visible_only && point_count(cached_values, key) > 0;
        let mut levels = match series.references[2].as_deref() {
            Some(source) if !joined && !matches!(group.kind, GroupKind::Scatter { .. }) => {
                super::level_references(
                    source,
                    series.references[1].as_deref(),
                    count,
                    count.max(point_count(categories, key)),
                    |row, index| visible_only && (palette.hides)(source, row, index),
                )
            }
            _ => None,
        }
        .map(|(sources, points)| -> Result<_, String> {
            let cells = sources.iter().map(|source| {
                let all = references(source)?;
                Ok(all.map(|mut all| {
                    let points = points.iter();
                    points.map(|&at| all.get_mut(at)?.take()).collect()
                }))
            });
            Ok((
                cells.collect::<Result<Option<Vec<Vec<_>>>, String>>()?,
                sources,
            ))
        })
        .transpose()?
        .and_then(|(cells, sources)| Some((cells?, sources)));
        // A joined text has a line for each cell with a value, the innermost
        // level first; a number stands there in the format of its cell.
        for point in 0..count {
            let text = categories.and_then(|cache| cache.get(&(key, point as u16)));
            let (Some((cells, _)), Some(Cached::Text(text))) = (levels.as_mut(), text) else {
                continue;
            };
            let inside_out = cells.iter_mut().rev();
            let filled: Vec<_> = inside_out
                .filter_map(|level| level.get_mut(point)?.as_mut())
                .collect();
            if text.split('\n').count() != filled.len() {
                continue;
            }
            for (cell, line) in filled.into_iter().zip(text.split('\n')) {
                if matches!(cell, Cached::Number(_)) {
                    charge(budget, line.len())?;
                    *cell = Cached::Text(line.into());
                }
            }
        }
        let inner = levels.as_mut().and_then(|(cells, sources)| {
            let mut series = series.clone();
            series.references[2] = sources.pop();
            Some((cells.pop()?, series))
        });
        // The innermost level stands for the categories from here on.
        let (categories, series) = match &inner {
            Some((cells, series)) => (cells.clone(), series),
            None => (part(2, categories)?, series),
        };
        let mut outer_levels = Vec::new();
        for level in levels
            .into_iter()
            .flat_map(|(cells, _)| cells.into_iter().rev())
        {
            let mut labels = Vec::with_capacity(level.len());
            for cell in level {
                labels.push(category_text(cell, budget)?);
            }
            outer_levels.push(labels);
        }
        let category_count = if categories.is_empty() {
            count
        } else {
            categories.len()
        };
        charge(
            budget,
            category_count
                .checked_mul(std::mem::size_of::<String>())
                .ok_or("XLS chart allocation overflow")?,
        )?;
        // A number format does not apply to text: categories that are all text
        // stay as they are even where they read as numbers ("0012"), whatever
        // the format of their cells. Generated ordinals are numbers.
        let numeric_categories = categories.is_empty()
            || categories
                .iter()
                .any(|value| matches!(value, Some(Cached::Number(_))));
        let category_numbers = categories
            .iter()
            .map(|value| match value {
                Some(Cached::Number(number)) => Some(*number),
                _ => None,
            })
            .collect::<Vec<_>>();
        let mut series_categories = Vec::with_capacity(category_count);
        if categories.is_empty() {
            for point in 1..=count {
                let text = point.to_string();
                charge(budget, text.len())?;
                series_categories.push(text);
            }
        } else {
            for value in categories {
                series_categories.push(category_text(value, budget)?);
            }
        }
        let series_paint = series
            .series_format
            .as_ref()
            .or(group.default_format.as_ref())
            .map(|format| paint(format, palette));
        let mut model_series = ChartSeries {
            name: series.name.clone().unwrap_or_default(),
            values: series_values,
            series_type: Some(series_type(group.kind).into()),
            use_secondary_axis: (group.axis_group == 1).then_some(true),
            categories: Some(series_categories),
            category_outer_levels: (!outer_levels.is_empty()).then_some(outer_levels),
            ..ChartSeries::default()
        };
        model_series.line_group_index = is_line(group).then(|| {
            let before = raw.groups.iter().take(usize::from(series.group));
            before.filter(|group| is_line(group)).count() as u32
        });
        model_series.val_format_code = drop_general(
            palette
                .part_format(series, 1)
                .and_then(|ifmt| palette.format_code(ifmt)),
        );
        if numeric_categories {
            let ifmt = palette.part_format(series, 2);
            model_series.cat_format_code =
                drop_general(ifmt.and_then(|ifmt| palette.format_code(ifmt)));
            model_series.cat_format_builtin_id = ifmt.map(u32::from);
            // The X values of a scatter chart are no category labels, and every
            // label of a date axis (AxcExt.fDateAxis) has the format of the whole
            // source. Where that is General no control shows the labels, and the
            // cells keep their own formats.
            let date_axis = model_series.cat_format_code.is_some()
                && raw.axes.iter().any(|axis| {
                    axis.kind == 0 && axis.axis_group == group.axis_group && axis.date_axis
                });
            if !date_axis && !matches!(group.kind, GroupKind::Scatter { .. }) {
                model_series.cat_format_codes =
                    palette.category_formats(series, ifmt, &category_numbers, budget)?;
            }
        }
        if let Some(formats @ None) = axis_formats.get_mut(group.axis_group) {
            let axis_ifmt = |kind| {
                raw.axes
                    .iter()
                    .find(|axis| axis.kind == kind && axis.axis_group == group.axis_group)
                    .map(|axis| axis.ifmt)
            };
            let axis_format = |kind, source: &Option<String>| match axis_ifmt(kind) {
                Some(Some(ifmt)) => {
                    let code = palette.format_code(ifmt);
                    let authored = code.clone().map(|authored_code| ChartAxisNumberFormat {
                        authored_code,
                        source_linked: Some(false),
                    });
                    (drop_general(code), authored)
                }
                // No IFmtRecord: linked to the first series of the axis.
                Some(None) => {
                    let authored = ChartAxisNumberFormat {
                        authored_code: "General".into(),
                        source_linked: Some(true),
                    };
                    (source.clone(), Some(authored))
                }
                None => (None, None),
            };
            let numbers = numeric_categories || matches!(group.kind, GroupKind::Scatter { .. });
            let categories = numbers.then(|| axis_format(0, &model_series.cat_format_code));
            // The axis of a percent-stacked group shows shares of the total,
            // not the values, so it does not take the values' format.
            let values = model_series.val_format_code.clone().filter(|_| {
                !matches!(
                    group.kind,
                    GroupKind::Bar { percent: true, .. }
                        | GroupKind::Line { percent: true, .. }
                        | GroupKind::Area { percent: true, .. }
                )
            });
            *formats = Some([categories.unwrap_or_default(), axis_format(1, &values)]);
        }
        if group.three_d.is_some() && matches!(group.kind, GroupKind::Bar { .. }) {
            model_series.three_d_shape = series
                .series_format
                .as_ref()
                .and_then(|format| format.three_d_shape)
                .map(str::to_string);
        }
        if matches!(group.kind, GroupKind::Scatter { bubbles: Some(_) }) {
            model_series.bubble_x_source_is_string = Some(series.text_categories);
            // SerFmt belongs to the series/point SS. Bubble's shading is a
            // marker effect, not Chart3d camera projection (MS-XLS 2.4.251).
            model_series.bubble_3d = series
                .series_format
                .as_ref()
                .and_then(|format| format.bubble_3d);
            model_series.bubble_3d_group_default = group
                .default_format
                .as_ref()
                .and_then(|format| format.bubble_3d);
        }
        // Line-drawn groups take the series color from its line (the fill
        // only paints markers or areas); filled groups use the fill.
        let line_drawn = matches!(
            group.kind,
            GroupKind::Line { .. }
                | GroupKind::Scatter { bubbles: None }
                | GroupKind::Radar { filled: false }
        );
        if let Some(paint) = series_paint {
            model_series.color = if line_drawn {
                paint.line.clone().or(paint.fill)
            } else {
                paint.fill
            };
            model_series.line_color = paint.line;
            model_series.line_width_emu = paint.line_width_emu;
            if paint.line_hidden {
                model_series.line_hidden = Some(true);
            }
            // Where a color alone would let the automatic fill through.
            if paint.fill_hidden && !line_drawn {
                model_series.chartex_style = Some(ChartExElementStyle {
                    fill_hidden: Some(true),
                    fill_paint_authored: Some(true),
                    ..ChartExElementStyle::default()
                });
            }
        }
        // Automatic series formatting uses the theme accents by the series' own number,
        // matching the XLSX parser's automatic series color.
        if model_series.color.is_none() && !varied_points {
            model_series.color = palette.accent(color_number(index, series), automatic_colors);
        }
        // MarkerFormat (2.4.160) belongs to line, radar and scatter groups.
        // Excel writes one of type "none" for a bubble series, too.
        let bubble_group = matches!(group.kind, GroupKind::Scatter { bubbles: Some(_) });
        if let Some(marker) = series
            .series_format
            .as_ref()
            .filter(|_| !bubble_group)
            .and_then(|f| marker(f, palette))
        {
            model_series.show_marker = Some(marker.symbol != Some("none"));
            model_series.marker_symbol = marker.symbol.map(str::to_owned);
            model_series.marker_size = marker.size_pt;
            model_series.marker_fill = marker.fill;
            model_series.marker_line = marker.line;
            model_series.marker_line_width_emu = Some(marker.line_width_emu);
        }
        if let Some(mut labels) = series
            .series_format
            .as_ref()
            .and_then(|f| f.data_labels)
            .and_then(data_labels)
        {
            // A point's own label text wins over the series' text, and that
            // over the chart group's default text.
            let sizes = (labels.show_bubble_size && !labels.show_val)
                .then(|| palette.part_format(series, 3))
                .map(|ifmt| drop_general(ifmt.and_then(|ifmt| palette.format_code(ifmt))));
            let values = match &sizes {
                Some(sizes) => sizes.as_deref(),
                None => model_series.val_format_code.as_deref(),
            };
            let percent = labels.show_percent;
            let default = usize::from(labels.show_val || percent);
            let text = raw.label_texts.get(&(key, u16::MAX)).cloned();
            let text = text.unwrap_or_default();
            labels.format_code = palette.label_code(
                text.format.or(group.label_formats[default]),
                values,
                percent,
            );
            labels.position = text.position.map(str::to_owned);
            labels.separator = text.separator;
            labels.label_box = label_box(text.frame.as_ref(), palette);
            let label_font = |font: Option<u16>| {
                let font = font.and_then(|index| palette.font(raw, index));
                charge(budget, font.as_ref().map_or(0, |font| font.name.len()))?;
                Ok::<_, String>(font)
            };
            if let Some(font) = label_font(text.font)? {
                labels.font_size_hpt = Some(i32::from(font.size_twips) * 5);
                labels.font_bold = Some(font.bold);
                labels.font_italic = Some(font.italic);
                labels.font_color = font.color.map(hex);
                labels.font_face = Some(font.name);
            }
            let series_font = text.font;
            let mut overrides = Vec::new();
            for (&(_, point), text) in raw.label_texts.range((key, 0)..(key, u16::MAX)) {
                let code = match text.format {
                    Some(format) => palette.label_code(Some(format), values, percent),
                    None => labels.format_code.clone(),
                };
                // An override replaces the series' code, so the default it
                // restores is spelled out. It has one code for the value
                // and the percentage, so a label of both keeps the series'.
                let code = match (code, percent) {
                    (code, _) if code == labels.format_code => None,
                    (None, false) => Some("General".into()),
                    (None, true) if labels.show_val => None,
                    (None, true) => Some("0%".into()),
                    (code, _) => code,
                };
                let position = text.position.map(str::to_owned);
                let font = label_font(text.font.filter(|_| text.font != series_font))?;
                let separator = text.separator.clone();
                let separator = separator.filter(|text| labels.separator.as_ref() != Some(text));
                if code.is_none()
                    && font.is_none()
                    && separator.is_none()
                    && text.frame.is_none()
                    && (position.is_none() || position == labels.position)
                {
                    continue;
                }
                // Any number of labels can name one FORMAT record.
                charge(
                    budget,
                    std::mem::size_of::<ChartDataLabelOverride>()
                        + code.as_ref().map_or(0, String::len),
                )?;
                let mut label = ChartDataLabelOverride {
                    idx: point.into(),
                    format_code: code,
                    position,
                    separator,
                    label_box: label_box(text.frame.as_ref(), palette),
                    ..ChartDataLabelOverride::default()
                };
                if let Some(font) = font {
                    label.font_size_hpt = Some(i32::from(font.size_twips) * 5);
                    label.font_bold = Some(font.bold);
                    label.font_italic = Some(font.italic);
                    label.font_color = font.color.map(hex);
                    label.font_face = Some(font.name);
                }
                overrides.push(label);
            }
            if !overrides.is_empty() {
                model_series.data_label_overrides = Some(overrides);
            }
            model_series.series_data_labels = Some(labels);
        }
        if let Some(format) = series.series_format.as_ref() {
            // AreaFormat.fInvertNeg (2.4.3) swaps the foreground and
            // background colors for negative values, so a solid negative
            // point is filled with icvBack.
            if let Some(area) = format
                .area
                .filter(|area| u16::from_le_bytes([area[10], area[11]]) & 2 != 0)
            {
                model_series.invert_if_negative = Some(true);
                if let Some(color) = (palette.icv)(u16::from_le_bytes([area[14], area[15]])) {
                    model_series.inverted_fill =
                        Some(ooxml_common::chart::ChartStyleFill::Solid { color: hex(color) });
                }
                // Excel's PDF outlines the inverted columns of a series with an
                // automatic line in black.
                if model_series.line_color.is_none() && model_series.line_hidden.is_none() {
                    model_series.inverted_line_color = Some("000000".into());
                    model_series.inverted_line_width_emu = Some(9525);
                }
            }
            model_series.explosion = format.explosion.map(u32::from);
            if format.smooth {
                model_series.smooth = Some(true);
            }
        }
        if !series.point_formats.is_empty() || varied_points {
            let points = count.max(
                series
                    .point_formats
                    .keys()
                    .map(|p| usize::from(*p) + 1)
                    .max()
                    .unwrap_or(0),
            );
            charge(
                budget,
                points
                    .checked_mul(std::mem::size_of::<Option<String>>())
                    .ok_or("XLS chart allocation overflow")?,
            )?;
            // A point stated without a fill, which its color cannot tell.
            let empty = |point: usize| {
                let format = series.point_formats.get(&(point as u16))?;
                let paint = paint(format, palette);
                (paint.fill_hidden && !line_drawn).then_some(paint)
            };
            let overrides = (0..points)
                .filter_map(|point| {
                    let paint = empty(point)?;
                    Some(ChartDataPointOverride {
                        idx: point as u32,
                        fill_hidden: Some(true),
                        chartex_style: Some(ChartExElementStyle {
                            fill_hidden: Some(true),
                            fill_paint_authored: Some(true),
                            ..ChartExElementStyle::default()
                        }),
                        line_color: paint.line,
                        line_width_emu: paint.line_width_emu,
                        line_dash: paint.line_dash,
                        line_hidden: paint.line_hidden.then_some(true),
                        ..ChartDataPointOverride::default()
                    })
                })
                .collect::<Vec<_>>();
            if !overrides.is_empty() {
                model_series.data_point_overrides = Some(overrides);
            }
            let colors = (0..points)
                .map(|point| {
                    if empty(point).is_some() {
                        return None;
                    }
                    series
                        .point_formats
                        .get(&(point as u16))
                        .and_then(|format| paint(format, palette).fill)
                        .or_else(|| {
                            varied_points
                                .then(|| palette.accent(point, points))
                                .flatten()
                        })
                })
                .collect::<Vec<_>>();
            if colors.iter().any(Option::is_some) {
                model_series.data_point_colors = Some(colors);
            }
        }
        let sizes = part(3, bubbles)?;
        charge(
            budget,
            sizes
                .len()
                .checked_mul(std::mem::size_of::<Option<f64>>())
                .ok_or("XLS chart allocation overflow")?,
        )?;
        let sizes = sizes
            .into_iter()
            .map(|value| match value {
                Some(Cached::Number(number)) => Some(number),
                _ => None,
            })
            .collect::<Vec<_>>();
        if sizes.iter().any(Option::is_some) {
            model_series.bubble_sizes = Some(sizes);
        }
        use ooxml_common::chart::RetainedBytes;
        charge(
            budget,
            std::mem::size_of::<ChartSeries>()
                .saturating_add(usize::try_from(model_series.heap_bytes()).unwrap_or(usize::MAX)),
        )?;
        series_models.push(model_series);
    }
    if series_models.is_empty() {
        // A chart with no Series record at all is authored empty: Excel draws
        // its chart area (see ChartModel::authored_without_series). Series
        // that exist but resolve to nothing are not projected.
        if raw.series.iter().any(|series| !series.trend_or_error) {
            return Ok(None);
        }
        model.authored_without_series = true;
    }
    model.categories = series_models
        .first()
        .and_then(|series| series.categories.clone())
        .unwrap_or_default();
    // As in DrawingML: the levels of the first series, the innermost first.
    model.category_levels = series_models.first().and_then(|series| {
        let outer = series.category_outer_levels.as_ref()?;
        let mut levels = vec![series.categories.clone()?];
        levels.extend(outer.iter().cloned());
        Some(levels)
    });
    model.series = series_models;
    model.vary_colors = match primary.kind {
        GroupKind::Pie { .. } | GroupKind::OfPie => Some(primary.varied_colors),
        _ => (raw.groups.len() == 1 && varied(0)).then_some(true),
    };
    // MS-XLS 2.4.198 Pie: anStart and pcDonut. A 3-D pie turns with its view.
    if let GroupKind::Pie { start_angle, hole } = primary.kind {
        model.first_slice_angle = primary.three_d.is_none().then(|| start_angle.into());
        model.hole_size = (hole > 0).then(|| hole.into());
    }
    let [primary_formats, secondary_formats] = axis_formats.map(Option::unwrap_or_default);
    let [categories, values] = primary_formats;
    (model.cat_axis_format_code, model.cat_axis_number_format) = categories;
    (model.val_axis_format_code, model.val_axis_number_format) = values;
    if let Some(group) = raw.groups.iter().find(|group| group.axis_group == 1) {
        let mut axes = raw.axes.iter().filter(|axis| axis.axis_group == 1);
        let [categories, values] = secondary_formats;
        let axis = |axis: &Axis, format| secondary_axis(raw, axis, group.kind, format, palette);
        model.secondary_cat_axis = axes
            .clone()
            .find(|a| a.kind == 0)
            .map(|a| axis(a, categories));
        model.secondary_val_axis = axes.find(|a| a.kind == 1).map(|a| axis(a, values));
    }
    // A BIFF 3-D chart has one axis/chart group (MS-XLS 2.2.3.5). Preserve
    // its ownership metadata just as the XLSX parser does, without changing
    // the existing projection/dispatch of ordinary 2-D combination charts.
    // A lone bubble group states its kind and its varied colors here, too.
    let bubbles = matches!(primary.kind, GroupKind::Scatter { bubbles: Some(_) });
    if raw.groups.len() == 1 && (primary.three_d.is_some() || bubbles) {
        let no_axes = matches!(primary.kind, GroupKind::Pie { .. });
        let axis = if no_axes { "none" } else { "primary" };
        let (grouping, direction, gap, overlap) = match primary.kind {
            GroupKind::Bar {
                horizontal,
                gap,
                overlap,
                ..
            } => (
                model
                    .three_d
                    .as_ref()
                    .and_then(|view| view.bar_grouping.clone()),
                Some(if horizontal { "bar" } else { "col" }.into()),
                Some(i32::from(gap)),
                Some(i32::from(overlap)),
            ),
            GroupKind::Line { stacked, percent } | GroupKind::Area { stacked, percent } => (
                Some(
                    if stacked {
                        grouping(stacked, percent)
                    } else {
                        "standard"
                    }
                    .into(),
                ),
                None,
                None,
                None,
            ),
            _ => (None, None, None, None),
        };
        model.plot_groups = Some(vec![ChartPlotGroup {
            kind: match primary.kind {
                GroupKind::Bar { .. } => "bar3D",
                GroupKind::Line { .. } => "line3D",
                GroupKind::Area { .. } => "area3D",
                GroupKind::Pie { .. } => "pie3D",
                GroupKind::Scatter { .. } => "bubble",
                _ => "surface",
            }
            .into(),
            series_start: 0,
            series_count: model.series.len(),
            category_axis: axis.into(),
            value_axis: axis.into(),
            series_axis: if raw.axes.iter().any(|a| a.kind == 2 && a.axis_group == 0) {
                "primary"
            } else {
                "none"
            }
            .into(),
            axis_ids: None,
            grouping,
            bar_direction: direction,
            scatter_style: None,
            radar_style: None,
            vary_colors: Some(primary.varied_colors),
            gap_width: gap,
            overlap,
            bubble_scale: None,
            bubble_size_represents: None,
            show_negative_bubbles: None,
        }]);
    }
    if let Some((gap, overlap)) = raw.groups.iter().find_map(|group| match group.kind {
        GroupKind::Bar { gap, overlap, .. } => Some((gap, overlap)),
        _ => None,
    }) {
        model.bar_gap_width = Some(gap.into());
        model.bar_overlap = Some(overlap.into());
    }
    if let Some(legend) = raw.groups.iter().find_map(|g| g.legend) {
        model.show_legend = true;
        model.legend_pos = Some(
            match legend.position {
                0 => "b",
                1 => "tr",
                2 => "t",
                4 => "l",
                _ => "r",
            }
            .into(),
        );
        model.legend_manual_layout = legend.layout.map(|layout| {
            let [x_mode, y_mode, w_mode, h_mode] = layout_modes(&layout);
            let [x, y, w, h] = layout_values(&layout);
            LegendManualLayout {
                x_mode,
                y_mode,
                w_mode,
                h_mode,
                x: x.unwrap_or(0.0),
                y: y.unwrap_or(0.0),
                w,
                h,
            }
        });
    }
    model.title_manual_layout = raw.title_layout.map(|layout| manual_layout(&layout));
    model.plot_area_manual_layout = raw.plot_layout.map(|(inner, layout)| ChartManualLayout {
        layout_target: Some(if inner { "inner" } else { "outer" }.into()),
        ..manual_layout(&layout)
    });
    if let Some(axis) = raw.axes.iter().find(|a| a.kind == 1 && a.axis_group == 0) {
        let canonical_value = |value| axis_value(primary.kind, value);
        model.val_min = axis.min.map(canonical_value);
        model.val_max = axis.max.map(canonical_value);
        // MS-XLS 2.4.341 ValueRange: fAutoMajor/fAutoMinor suppress the
        // stored intervals, and fReversed changes the value-axis direction.
        // These are existing shared renderer semantics, not Office tuning.
        model.val_axis_major_unit = axis.major.map(canonical_value);
        model.val_axis_minor_unit = axis.minor.map(canonical_value);
        model.val_axis_orientation = axis.reversed.then(|| "maxMin".into());
    }
    // AxcExt.fAutoDate (MS-XLS 2.4.9) is c:auto (ECMA-376 21.2.2.7): the type of
    // the axis follows the data. That the labels then have the formats that
    // Office gives them in DrawingML is taken from there; no XLS control shows it.
    model.cat_axis_auto_type = raw
        .axes
        .iter()
        .any(|a| a.kind == 0 && a.axis_group == 0 && a.auto_date && !a.date_axis)
        .then_some(true);
    // MS-XLS 2.4.39 CatSerRange, also of a date axis, or 2.4.341 ValueRange of the
    // X axis of a scatter or bubble chart. The two belong together: a
    // reversed axis takes the value axis to the other side unless it stands at
    // the last category.
    if let Some(axis) = raw.axes.iter().find(|a| a.kind == 0 && a.axis_group == 0) {
        model.cat_axis_orientation = axis.reversed.then(|| "maxMin".into());
        model.val_axis_crosses = axis.max_cross.then(|| "max".into());
        model.cat_axis_no_multi_level_labels = axis.no_multi_level.then_some(true);
    }
    // As in DrawingML, only a category axis has label and tick mark skips, and
    // only a date axis has units and bounds in dates.
    if let Some(axis) = raw
        .axes
        .iter()
        .find(|a| a.kind == 0 && a.axis_group == 0 && !a.date_axis)
    {
        model.cat_axis_tick_label_skip = axis.tick_label_skip.filter(|_| !axis.auto_label_skip);
        model.cat_axis_tick_mark_skip = axis.tick_mark_skip;
    } else if let Some(axis) = raw.axes.iter().find(|a| a.kind == 0 && a.axis_group == 0) {
        date_axis_units(&mut model, &axis.dates, palette.date1904);
    }
    let deleted = |kind| {
        let mut axes = raw.axes.iter().filter(|axis| axis.axis_group == 0);
        axes.any(|axis| axis.kind == kind && axis_deleted(axis))
    };
    (model.cat_axis_hidden, model.val_axis_hidden) = (deleted(0), deleted(1));
    // MS-XLS 2.4.327: authored Tick locations belong to their enclosing axis,
    // not to the chart or the other axis group. Preserve them in the existing
    // primary-axis renderer slots; a secondary/series axis cannot overwrite
    // those slots. When Tick is absent, retain the existing model defaults.
    for axis in raw.axes.iter().filter(|a| a.axis_group == 0) {
        let Some(ticks) = axis.ticks else { continue };
        match axis.kind {
            0 => {
                model.cat_axis_major_tick_mark = ticks.major.into();
                model.cat_axis_minor_tick_mark = Some(ticks.minor.into());
                model.cat_axis_tick_label_pos = Some(ticks.labels.into());
            }
            1 => {
                model.val_axis_major_tick_mark = ticks.major.into();
                model.val_axis_minor_tick_mark = Some(ticks.minor.into());
                model.val_axis_tick_label_pos = Some(ticks.labels.into());
            }
            _ => {}
        }
    }
    axis_gridlines(&mut model, raw, palette);
    let line_groups = raw.groups.iter().filter(|group| is_line(group));
    let decorations: Vec<_> = (0u32..)
        .zip(line_groups)
        .filter_map(|(index, group)| line_group_decorations(group, index, palette))
        .collect();
    if !decorations.is_empty() {
        model.line_group_decorations = Some(decorations);
    }
    if matches!(primary.kind, GroupKind::Radar { .. }) {
        radar_axis(&mut model, raw, palette);
    } else {
        for axis in raw.axes.iter().filter(|a| a.axis_group == 0) {
            let line = axis_line(axis, palette);
            match axis.kind {
                0 => {
                    model.cat_axis_line_hidden = line.line_hidden;
                    model.cat_axis_line_color = line.line;
                    model.cat_axis_line_width_emu = line.line_width_emu;
                    model.cat_axis_line_dash = line.line_dash;
                }
                1 => {
                    model.val_axis_line_hidden = line.line_hidden;
                    model.val_axis_line_color = line.line;
                    model.val_axis_line_width_emu = line.line_width_emu;
                    model.val_axis_line_dash = line.line_dash;
                }
                _ => {}
            }
        }
    }
    // Font records carry twips; the shared model uses hundredths of a point.
    let hpt = |twips: u16| i32::from(twips) * 5;
    let color = |font: &super::super::styles::ChartFont| font.color.clone().map(hex);
    if let Some(view) = model.three_d.as_mut() {
        if let Some(axis) = raw.axes.iter().find(|a| a.kind == 2 && a.axis_group == 0) {
            let font = axis.font.and_then(|i| palette.font(raw, i));
            let axis_paint = paint(&axis.format, palette);
            let line_authored = axis_paint.line_hidden || axis_paint.line.is_some();
            // Excel keeps the title of a deleted axis.
            let title = raw.axis_titles.get(&(0, 7)).cloned();
            let (title_manual_layout, title_rotation) = axis_title_place(raw, (0, 7));
            let deleted = axis_deleted(axis);
            let ticks = axis.ticks.filter(|_| !deleted);
            let absent = if deleted { "none" } else { "out" };
            let title_font = raw.axis_title_fonts.get(&(0, 7)).copied();
            let title_font = title_font.and_then(|index| palette.font(raw, index));
            view.series_axis = Some(ChartThreeDSeriesAxis {
                hidden: deleted && title.is_none(),
                title,
                orientation: axis.reversed.then(|| "maxMin".into()),
                tick_label_pos: ticks
                    .map(|t| t.labels.into())
                    .or_else(|| deleted.then(|| "none".into())),
                tick_label_skip: axis.tick_label_skip,
                tick_mark_skip: axis.tick_mark_skip,
                major_tick_mark: ticks.map_or(absent, |t| t.major).into(),
                minor_tick_mark: ticks.map(|t| t.minor.into()),
                font_size_hpt: font.as_ref().map(|f| hpt(f.size_twips)),
                font_bold: font.as_ref().map(|f| f.bold),
                font_italic: font.as_ref().map(|f| f.italic),
                font_color: font.as_ref().and_then(color),
                font_face: font.map(|f| f.name),
                title_font_size_hpt: title_font.as_ref().map(|f| hpt(f.size_twips)),
                title_font_bold: title_font.as_ref().map(|f| f.bold),
                title_font_italic: title_font.as_ref().map(|f| f.italic),
                title_font_color: title_font.as_ref().and_then(color),
                title_font_face: title_font.map(|f| f.name),
                title_style: frame_style(raw.axis_title_frames.get(&(0, 7)), palette),
                title_manual_layout,
                title_rotation,
                line_color: axis_paint.line,
                line_hidden: axis_paint.line_hidden,
                line_width_emu: axis_paint.line_width_emu,
                line_paint_authored: line_authored.then_some(true),
                ..ChartThreeDSeriesAxis::default()
            });
        }
    }
    if let Some(font) = raw.title_font.and_then(|i| palette.font(raw, i)) {
        model.title_font_size_hpt = Some(hpt(font.size_twips));
        model.title_font_bold = Some(font.bold);
        model.title_font_italic = Some(font.italic);
        model.title_font_color = color(&font);
        model.title_font_face = Some(font.name.clone());
    }
    model.title_rich_runs = title_runs(raw, palette, budget)?;
    if let Some(font) = raw.legend_font.and_then(|i| palette.font(raw, i)) {
        model.legend_font_size_hpt = Some(hpt(font.size_twips));
        model.legend_font_bold = Some(font.bold);
        model.legend_font_color = color(&font);
        model.legend_font_face = Some(font.name.clone());
    }
    for axis in raw.axes.iter().filter(|a| a.axis_group == 0) {
        let Some(font) = axis.font.and_then(|i| palette.font(raw, i)) else {
            continue;
        };
        let (size, bold, italic, font_color, face) = (
            Some(hpt(font.size_twips)),
            Some(font.bold),
            Some(font.italic),
            color(&font),
            Some(font.name.clone()),
        );
        if axis.kind == 1 {
            model.val_axis_font_size_hpt = size;
            model.val_axis_font_bold = bold;
            model.val_axis_font_italic = italic;
            model.val_axis_font_color = font_color;
            model.val_axis_font_face = face;
        } else if axis.kind == 0 {
            model.cat_axis_font_size_hpt = size;
            model.cat_axis_font_bold = bold;
            model.cat_axis_font_italic = italic;
            model.cat_axis_font_color = font_color;
            model.cat_axis_font_face = face;
        }
    }
    (
        model.val_axis_title_manual_layout,
        model.val_axis_title_rotation,
    ) = axis_title_place(raw, (0, 2));
    (
        model.cat_axis_title_manual_layout,
        model.cat_axis_title_rotation,
    ) = axis_title_place(raw, (0, 3));
    model.val_axis_title = raw.axis_titles.get(&(0, 2)).cloned();
    model.cat_axis_title = raw.axis_titles.get(&(0, 3)).cloned();
    let title_font = |link: u16| {
        let index = raw.axis_title_fonts.get(&(0, link)).copied()?;
        palette.font(raw, index)
    };
    if let Some(font) = title_font(2) {
        model.val_axis_title_font_size_hpt = Some(hpt(font.size_twips));
        model.val_axis_title_font_bold = Some(font.bold);
        model.val_axis_title_font_italic = Some(font.italic);
        model.val_axis_title_font_color = color(&font);
        model.val_axis_title_font_face = Some(font.name);
    }
    if let Some(font) = title_font(3) {
        model.cat_axis_title_font_size_hpt = Some(hpt(font.size_twips));
        model.cat_axis_title_font_bold = Some(font.bold);
        model.cat_axis_title_font_italic = Some(font.italic);
        model.cat_axis_title_font_color = color(&font);
        model.cat_axis_title_font_face = Some(font.name);
    }
    if !raw.text_boxes.is_empty() {
        let boxes: Result<_, String> = raw
            .text_boxes
            .iter()
            .map(|shape| text_box(shape, raw, palette, budget))
            .collect();
        model.chart_text_boxes = Some(boxes?);
    }
    model.title_style = frame_style(raw.title_frame.as_ref(), palette);
    model.val_axis_title_style = frame_style(raw.axis_title_frames.get(&(0, 2)), palette);
    model.cat_axis_title_style = frame_style(raw.axis_title_frames.get(&(0, 3)), palette);
    if let Some(frame) = raw.legend_frame.as_ref() {
        let area = paint(frame, palette);
        model.legend_fill_color = area.fill;
        model.legend_fill_hidden = area.fill_hidden.then_some(true);
        model.legend_line_color = area.line;
        model.legend_line_width_emu = area.line_width_emu;
        model.legend_line_dash = area.line_dash;
        model.legend_line_hidden = area.line_hidden.then_some(true);
    }
    if let Some(format) = raw.chart_format.as_ref() {
        // An empty verified ShapePropsStream on the chart area is automatic
        // formatting, and Excel writes that automatic chart area into the
        // BIFF records it keeps for older readers (a solid 0x808080 hairline
        // over a white AreaFormat). The shared chart model has no automatic
        // chart-area outline, so the chart area takes those BIFF records:
        // Excel's PDFs of such XLS files (21 corpus charts, all authored in
        // XLSX without a chartSpace spPr) draw that gray outline, where the
        // automatic projection drew none. Series keep their automatic
        // colours: Excel's PDFs draw theme accents there, not the BIFF
        // palette colours written beside an empty stream.
        let empty_stream = format
            .shape_xml
            .get(&0)
            .is_some_and(|xml| xml.trim().is_empty());
        let area = if empty_stream {
            biff_paint(format, palette)
        } else {
            paint(format, palette)
        };
        model.chart_bg = area.fill;
        if area.fill_hidden {
            model.chart_fill_hidden = Some(true);
        }
        model.chart_border_color = area.line;
        model.chart_border_width_emu = area.line_width_emu;
        if area.line_hidden {
            model.chart_border_hidden = Some(true);
        }
    }
    if let Some(format) = raw.plot_format.as_ref() {
        let area = paint(format, palette);
        model.plot_area_bg = area.fill;
        if area.fill_hidden {
            model.plot_area_fill_hidden = Some(true);
        }
        model.plot_area_line_color = area.line;
        model.plot_area_line_width_emu = area.line_width_emu;
        if area.line_hidden {
            model.plot_area_line_hidden = Some(true);
        }
    }
    // Resource policy counts both admitted expansion work and the complete
    // retained chart, including authored empty charts, titles and axes.
    // This aggregate quota is independent of Office rendering semantics.
    use ooxml_common::chart::RetainedBytes;
    charge(
        budget,
        std::mem::size_of::<ChartModel>()
            .saturating_add(usize::try_from(model.heap_bytes()).unwrap_or(usize::MAX)),
    )?;
    Ok(Some(model))
}
