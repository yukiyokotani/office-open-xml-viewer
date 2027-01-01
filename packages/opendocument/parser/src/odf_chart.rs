//! ODF charts (Part 3 §11 `chart:chart`, in an embedded object's
//! `content.xml`) as the shared OOXML chart model
//! (`ooxml_common::chart::ChartModel`) that the XLSX, PPTX and DOCX renderers
//! draw.
//!
//! Shared by the spreadsheet and presentation readers. A caller passes the
//! object's package directory (the `draw:object` `xlink:href` without `./`,
//! e.g. `Object 1`) and, for a spreadsheet, a [`RangeResolver`] over its
//! tables. Data comes from the cell ranges each series names
//! (`chart:values-cell-range-address`, `chart:categories`,
//! `chart:domain`); a range on the chart's own `local-table` (internal data,
//! as in presentations) and any range the resolver cannot read are taken
//! from that local table, which LibreOffice always writes as the chart's
//! data cache.
//!
//! ```ignore
//! let chart = odf_chart::read_chart_object(&package, "Object 1", None)?;
//! ```

use crate::budget::{self, Scope};
use crate::odf_props::{
    self, get, get_element, hex_color, length_pt, percent, Style, StyleStore, NS_CHART,
};
use crate::ods_number::{DataStyles, FormatCode};
use crate::package::OdfPackage;
use crate::xml::{self, NS_OFFICE, NS_TABLE, NS_TEXT};
use ooxml_common::chart::{
    canonical_chart_type, ChartBarGroupDecorations, ChartDataPointOverride,
    ChartDecorationLineStyle, ChartErrBars, ChartManualLayout, ChartModel, ChartPlotGroup,
    ChartSeries, ChartSeriesDataLabels, ChartStockBarPaint, ChartStockUpDownBarStyle, ChartThreeD,
    ChartTrendline, SecondaryValueAxis,
};
use std::collections::HashMap;

/// LibreOffice's chart extensions.
const NS_CHARTOOO: &str = "http://openoffice.org/2010/chart";

/// Implementation bounds on one chart: series, points per range or series.
/// A chart over either rejects the document. Memory and work are bounded
/// by the governor ([`crate::budget`]) the chart is read under.
const MAX_SERIES: usize = 4096;
const MAX_POINTS: usize = 1_048_576;

/// The rejection of a chart over a bound.
fn chart_limit(what: &str) -> String {
    crate::error::resource(what)
}

/// Reject a range of `count` points when it is over the bound on the points
/// of one range; resolvers call it before they walk a range.
pub fn check_points(count: u64) -> Result<(), String> {
    if count > MAX_POINTS as u64 {
        return Err(chart_limit("chart point"));
    }
    Ok(())
}

/// LibreOffice's default series palette (used for series without a fill).
const DEFAULT_COLORS: [&str; 12] = [
    "004586", "FF420E", "FFD320", "579D1C", "7E0021", "83CAFF", "314004", "AECF00", "4B1F6F",
    "FF950E", "C5000B", "0084D1",
];

/// One cell of a range, as a chart reads it.
#[derive(Clone, Debug, PartialEq)]
pub enum CellData {
    Empty,
    Number(f64),
    Text(String),
}

/// One cell of a range outside the chart, with whether its row or column is
/// hidden (§20.26 `chart:include-hidden-cells`).
#[derive(Clone, Debug, PartialEq)]
pub struct SourceCell {
    pub data: CellData,
    pub hidden: bool,
}

/// Cell ranges outside the chart (a spreadsheet's tables).
pub trait RangeResolver {
    /// The cells of an ODF range address (`Sheet1.A1:Sheet1.A9`) in row-major
    /// order, or `None` when the address names no readable range. The
    /// resolver rejects a range over the point bound ([`check_points`])
    /// and walks its cells through [`crate::budget::each`].
    fn cells(&self, address: &str) -> Result<Option<Vec<SourceCell>>, String>;
    /// Whether the resolver's dates are serials of the 1904 date system
    /// (§19.636 `table:null-date`); the chart's own dates follow it.
    fn date1904(&self) -> bool {
        false
    }
    /// The number format of the first cell of a range, as a format code and
    /// its section divisors; `None` for General or an unreadable range.
    fn format(&self, _address: &str) -> Option<FormatCode> {
        None
    }
}

/// One point of a resolved range: its value, its display text, and whether
/// its source cell is hidden.
#[derive(Clone)]
struct Point {
    cell: CellData,
    text: String,
    hidden: bool,
}

impl Point {
    /// A cell of the chart's own table (never hidden).
    fn local((cell, text): (CellData, String)) -> Self {
        Self {
            cell,
            text,
            hidden: false,
        }
    }

    fn number(&self) -> Option<f64> {
        match self.cell {
            CellData::Number(n) => Some(n),
            _ => None,
        }
    }
}

/// A chart's tabular data (the deprecated whole-range form, §19.597.6 /
/// §20.54): its category labels and, per series, a label and its points.
struct Tabular {
    categories: Vec<Point>,
    series: Vec<(Option<String>, Vec<Point>)>,
}

/// The hidden flags of `points` when any is hidden (the chart model keeps
/// none otherwise).
fn hidden_flags(points: &[Point]) -> Option<Vec<bool>> {
    points
        .iter()
        .any(|p| p.hidden)
        .then(|| points.iter().map(|p| p.hidden).collect())
}

/// The package directory of a chart object reference (`./Object 1/` →
/// `Object 1`): the key under which a reader may share one object's read.
pub fn object_dir(reference: &str) -> &str {
    reference.trim_start_matches("./").trim_end_matches('/')
}

/// Read the chart object stored under `object_dir` (`Object 1`). `Ok(None)`
/// when the object is not a chart (another embedded document type). Inside
/// a reader's governed scope the chart is part of that read; on its own it
/// is governed by a scope of its own.
pub fn read_chart_object(
    package: &OdfPackage,
    object_dir: &str,
    resolver: Option<&dyn RangeResolver>,
) -> Result<Option<ChartModel>, String> {
    let dir = self::object_dir(object_dir);
    let content_path = format!("{dir}/content.xml");
    if !package.contains(&content_path) {
        return Ok(None);
    }
    let content = package.read_text(&content_path)?;
    let styles_path = format!("{dir}/styles.xml");
    let styles = if package.contains(&styles_path) {
        Some(package.read_text(&styles_path)?)
    } else {
        None
    };
    read_chart_document(&content, styles.as_deref(), resolver)
}

/// Read a chart from the object's `content.xml` (and `styles.xml`) text.
pub fn read_chart_document(
    content: &str,
    styles: Option<&str>,
    resolver: Option<&dyn RangeResolver>,
) -> Result<Option<ChartModel>, String> {
    let content_doc = xml::parse(content)?;
    let styles_doc = match styles {
        Some(text) => Some(xml::parse(text)?),
        None => None,
    };
    let scope = Scope::enter(budget::MAX_MODEL_BYTES);
    let chart = read_chart(
        content_doc.root_element(),
        styles_doc.as_ref().map(|doc| doc.root_element()),
        resolver,
    )?;
    scope.finish()?;
    Ok(chart)
}

fn read_chart(
    root: roxmltree::Node<'_, '_>,
    styles_root: Option<roxmltree::Node<'_, '_>>,
    resolver: Option<&dyn RangeResolver>,
) -> Result<Option<ChartModel>, String> {
    crate::odf_text::check_style_values(root)?;
    if let Some(styles_root) = styles_root {
        crate::odf_text::check_style_values(styles_root)?;
    }
    let mut store = StyleStore::default();
    let mut data = DataStyles::default();
    let mut faces = HashMap::new();
    if let Some(styles_root) = styles_root {
        odf_props::font_faces(styles_root, &mut faces)?;
        for child in styles_root.children().filter(|n| n.is_element()) {
            if xml::is(child, NS_OFFICE, "styles") {
                store.add(child, false)?;
                data.add(child)?;
            }
        }
    }
    odf_props::font_faces(root, &mut faces)?;
    for child in root
        .children()
        .filter(|n| xml::is(*n, NS_OFFICE, "automatic-styles"))
    {
        store.add(child, true)?;
        data.add(child)?;
    }
    store.check_chains()?;
    data.check()?;
    let Some(chart) = root
        .children()
        .find(|n| xml::is(*n, NS_OFFICE, "body"))
        .and_then(|b| b.children().find(|n| xml::is(*n, NS_OFFICE, "chart")))
        .and_then(|c| c.children().find(|n| xml::is(*n, NS_CHART, "chart")))
    else {
        return Ok(None);
    };
    let date1904 = resolver.is_some_and(|resolver| resolver.date1904());
    let local = LocalTable::read(chart, date1904)?;
    let reader = Reader {
        store: &store,
        faces: &faces,
        local,
        date1904,
        resolver,
        dashes: styles_root.map(stroke_dashes).unwrap_or_default(),
    };
    reader.chart(chart, &mut data).map(Some)
}

struct Reader<'a> {
    store: &'a StyleStore,
    faces: &'a HashMap<String, String>,
    local: LocalTable,
    date1904: bool,
    resolver: Option<&'a dyn RangeResolver>,
    /// `draw:stroke-dash` definitions (§16.41) as DrawingML presets.
    dashes: HashMap<String, &'static str>,
}

/// The chart's `local-table` (§11.1 data table): a grid with the header
/// row and column included, plus each cell's `svg:desc` source range. Row
/// and column repeats (§19.675 / §19.680) are kept as runs, never expanded:
/// the table costs what its XML holds, whatever its repeat counts.
#[derive(Default)]
struct LocalTable {
    rows: Vec<RowRun>,
    /// Source range address → (column, first data row).
    sources: HashMap<String, (usize, usize)>,
    /// Whether the table marks its first row / column as labels
    /// (`table:table-header-rows` / `table:table-header-columns`).
    header_row: bool,
    header_column: bool,
}

/// Grid rows up to `end` (exclusive) that repeat one authored row.
struct RowRun {
    end: usize,
    cells: Vec<CellRun>,
}

/// Grid columns up to `end` (exclusive) that repeat one authored cell.
struct CellRun {
    end: usize,
    value: CellData,
    text: String,
    /// The labels of a category with several levels, outermost first, which
    /// LibreOffice writes as a list after the joined text.
    levels: Vec<String>,
}

/// A table repeat count (§19.675 / §19.680, a positive integer; absent or
/// unreadable is 1; one beyond the implementation bound rejects).
fn repeat_count(node: roxmltree::Node<'_, '_>, name: &str) -> Result<usize, String> {
    xml::count_attribute(node, NS_TABLE, name).map(|n| n as usize)
}

impl LocalTable {
    /// Read the grid; covered cells keep their grid positions (empty).
    fn read(chart: roxmltree::Node<'_, '_>, date1904: bool) -> Result<Self, String> {
        let mut table = Self::default();
        let Some(node) = chart.children().find(|n| xml::is(*n, NS_TABLE, "table")) else {
            return Ok(table);
        };
        table.header_row = node
            .children()
            .any(|n| xml::is(n, NS_TABLE, "table-header-rows"));
        table.header_column = node
            .children()
            .any(|n| xml::is(n, NS_TABLE, "table-header-columns"));
        let mut next_row = 0usize;
        for row in node
            .descendants()
            .filter(|n| xml::is(*n, NS_TABLE, "table-row"))
        {
            budget::tick(1)?;
            let row_repeat = repeat_count(row, "number-rows-repeated")?;
            let mut cells: Vec<CellRun> = Vec::new();
            let mut next_col = 0usize;
            for cell in row.children().filter(|n| {
                xml::is(*n, NS_TABLE, "table-cell") || xml::is(*n, NS_TABLE, "covered-table-cell")
            }) {
                budget::tick(1)?;
                let repeat = repeat_count(cell, "number-columns-repeated")?;
                let covered = xml::is(cell, NS_TABLE, "covered-table-cell");
                // §19.383 `office:string-value` holds a string cell's value
                // when it differs from (or stands in for) its paragraphs.
                let text = if covered {
                    String::new()
                } else if let Some(value) = cell
                    .attribute((NS_OFFICE, "string-value"))
                    .filter(|_| cell.attribute((NS_OFFICE, "value-type")) == Some("string"))
                {
                    value.to_string()
                } else {
                    crate::odf_text::paragraph_text(cell)?
                };
                let value = match cell.attribute((NS_OFFICE, "value-type")) {
                    _ if covered => CellData::Empty,
                    Some("float") | Some("percentage") | Some("currency") => cell
                        .attribute((NS_OFFICE, "value"))
                        .and_then(|v| v.parse::<f64>().ok())
                        .map_or(CellData::Empty, CellData::Number),
                    // Dates, times and booleans are numbers to a chart, as
                    // they are in a worksheet (§19.385).
                    Some("date") => cell
                        .attribute((NS_OFFICE, "date-value"))
                        .and_then(|v| crate::odf_text::date_serial(v, date1904))
                        .map_or(CellData::Empty, CellData::Number),
                    Some("time") => cell
                        .attribute((NS_OFFICE, "time-value"))
                        .and_then(crate::odf_text::duration_days)
                        .map_or(CellData::Empty, CellData::Number),
                    Some("boolean") => match cell.attribute((NS_OFFICE, "boolean-value")) {
                        Some("true") | Some("1") => CellData::Number(1.0),
                        Some(_) => CellData::Number(0.0),
                        None => CellData::Empty,
                    },
                    Some("string") => CellData::Text(text.clone()),
                    _ if !text.is_empty() => CellData::Text(text.clone()),
                    _ => CellData::Empty,
                };
                let desc = cell
                    .descendants()
                    .find(|n| xml::is(*n, crate::xml::NS_SVG, "desc"))
                    .and_then(|n| n.text());
                if let Some(desc) = desc {
                    for range in crate::odf_text::split_addresses(desc) {
                        budget::tick(1)?;
                        table
                            .sources
                            .insert(range.to_string(), (next_col, next_row));
                    }
                }
                next_col = next_col.saturating_add(repeat);
                let mut levels = Vec::new();
                for item in cell
                    .children()
                    .filter(|n| xml::is(*n, NS_TEXT, "list"))
                    .flat_map(|list| list.children())
                    .filter(|n| xml::is(*n, NS_TEXT, "list-item"))
                {
                    budget::tick(1)?;
                    levels.push(crate::odf_text::paragraph_text(item)?);
                }
                cells.push(CellRun {
                    end: next_col,
                    value,
                    text,
                    levels,
                });
            }
            // An empty row still occupies its grid rows.
            next_row = next_row.saturating_add(row_repeat);
            table.rows.push(RowRun {
                end: next_row,
                cells,
            });
        }
        Ok(table)
    }

    fn get(&self, row: usize, col: usize) -> Option<&CellRun> {
        let row = self
            .rows
            .get(self.rows.partition_point(|run| run.end <= row))?;
        row.cells
            .get(row.cells.partition_point(|run| run.end <= col))
    }

    /// A cell copied out of the table (empty outside it).
    fn copy(&self, row: usize, col: usize) -> (CellData, String) {
        match self.get(row, col) {
            Some(cell) => (cell.value.clone(), cell.text.clone()),
            None => (CellData::Empty, String::new()),
        }
    }

    /// The grid's size (rows, columns).
    fn size(&self) -> (usize, usize) {
        (
            self.rows.last().map_or(0, |run| run.end),
            self.rows
                .iter()
                .filter_map(|run| run.cells.last())
                .map(|cell| cell.end)
                .max()
                .unwrap_or(0),
        )
    }

    /// The local-table cells of a range on `local-table` (A1 = top-left).
    fn range(&self, address: &str) -> Result<Option<Vec<(CellData, String)>>, String> {
        let Some((sheet, (r1, c1), (r2, c2))) = crate::odf_text::parse_range(address) else {
            return Ok(None);
        };
        if sheet.as_deref().is_some_and(|s| s != "local-table") {
            return Ok(None);
        }
        check_points((u64::from(r2 - r1) + 1).saturating_mul(u64::from(c2 - c1) + 1))?;
        let mut out = Vec::new();
        for row in budget::each(r1, r2) {
            let row = row?;
            for col in budget::each(c1, c2) {
                out.push(self.copy(row as usize - 1, col? as usize - 1));
            }
        }
        Ok(Some(out))
    }

    /// The levels of categories that have several, innermost first as in the
    /// chart model. An empty outer label continues the one before it.
    fn levels(&self, address: &str) -> Result<Option<Vec<Vec<String>>>, String> {
        let Some((_, (r1, c1), (r2, _))) = crate::odf_text::parse_range(address) else {
            return Ok(None);
        };
        let (col, row) = match self.sources.get(address) {
            Some(place) => *place,
            None => (c1 as usize - 1, r1 as usize - 1),
        };
        let depth = self.get(row, col).map_or(0, |cell| cell.levels.len());
        if depth < 2 {
            return Ok(None);
        }
        check_points((u64::from(r2 - r1) + 1).saturating_mul(depth as u64))?;
        let mut out = vec![Vec::new(); depth];
        for i in budget::each(0, r2 - r1) {
            let cell = self.get(row.saturating_add(i? as usize), col);
            for (level, labels) in out.iter_mut().rev().enumerate() {
                budget::tick(1)?;
                labels.push(
                    cell.and_then(|cell| cell.levels.get(level))
                        .cloned()
                        .unwrap_or_default(),
                );
            }
        }
        Ok(Some(out))
    }

    /// Cached cells of an external source range, via the `svg:desc`
    /// annotations LibreOffice writes on the first cell of each column.
    fn cached(&self, address: &str) -> Result<Option<Vec<(CellData, String)>>, String> {
        let Some(&(col, row)) = self.sources.get(address) else {
            return Ok(None);
        };
        let Some((_, (r1, c1), (r2, c2))) = crate::odf_text::parse_range(address) else {
            return Ok(None);
        };
        let count = (r2 - r1).max(c2 - c1);
        check_points(u64::from(count) + 1)?;
        let horizontal = r1 == r2 && c2 > c1;
        let mut out = Vec::new();
        for i in budget::each(0, count) {
            let i = i? as usize;
            let (r, c) = if horizontal {
                (row, col.saturating_add(i))
            } else {
                (row.saturating_add(i), col)
            };
            out.push(self.copy(r, c));
        }
        Ok(Some(out))
    }
}

fn number_text(value: f64) -> String {
    if value.fract() == 0.0 && value.abs() < 1e15 {
        format!("{}", value as i64)
    } else {
        let text = format!("{value}");
        text
    }
}

fn hpt(pt: f64) -> i32 {
    (pt * 100.0).round() as i32
}

fn emu(pt: f64) -> u32 {
    (pt * 12_700.0).round().max(0.0) as u32
}

/// Text properties of a chart element style.
#[derive(Default)]
struct TextFont {
    size: Option<i32>,
    bold: Option<bool>,
    italic: Option<bool>,
    color: Option<String>,
    face: Option<String>,
}

/// Fill and stroke of a chart element style (§20.130, §20.164).
struct Paint {
    fill: Option<String>,
    fill_hidden: bool,
    line: Option<String>,
    line_hidden: bool,
    line_width: Option<u32>,
    dash: Option<&'static str>,
}

impl Reader<'_> {
    fn chain(&self, node: roxmltree::Node<'_, '_>) -> Vec<&Style> {
        self.store
            .chain("chart", node.attribute((NS_CHART, "style-name")))
    }

    fn font(&self, chain: &[&Style]) -> TextFont {
        TextFont {
            size: get(chain, "text:fo:font-size").and_then(length_pt).map(hpt),
            bold: get(chain, "text:fo:font-weight")
                .map(|w| w == "bold" || w.parse::<u32>().is_ok_and(|v| v >= 600)),
            italic: get(chain, "text:fo:font-style").map(|s| s == "italic" || s == "oblique"),
            color: get(chain, "text:fo:color").and_then(hex_color),
            face: get(chain, "text:style:font-name")
                .map(|name| {
                    self.faces
                        .get(name)
                        .cloned()
                        .unwrap_or_else(|| name.to_string())
                })
                .or_else(|| get(chain, "text:fo:font-family").map(odf_props::unquote_family)),
        }
    }

    /// The font of a title: its own with that of its first span. It is
    /// regular where neither names a weight, as `fo:font-weight` has no other
    /// default; the shared model takes a title without one for a bold title
    /// (the OOXML default).
    fn title_font(&self, title: roxmltree::Node<'_, '_>) -> TextFont {
        let span = title
            .descendants()
            .find(|n| xml::is(*n, NS_TEXT, "span"))
            .and_then(|s| s.attribute((NS_TEXT, "style-name")))
            .map(|name| self.font(&self.store.chain("text", Some(name))));
        let mut font = merge_font(self.font(&self.chain(title)), span);
        font.bold.get_or_insert(false);
        font
    }

    fn paint(&self, chain: &[&Style]) -> Paint {
        let fill_kind = get(chain, "graphic:draw:fill");
        let stroke = get(chain, "graphic:draw:stroke");
        Paint {
            // §20.152 `draw:opacity` and §20.409 `svg:stroke-opacity` are
            // the alpha of the colours (`RRGGBBAA`).
            fill: if fill_kind == Some("none") {
                None
            } else {
                get(chain, "graphic:draw:fill-color")
                    .and_then(hex_color)
                    .map(|colour| with_opacity(colour, get(chain, "graphic:draw:opacity")))
            },
            fill_hidden: fill_kind == Some("none"),
            line: if stroke == Some("none") {
                None
            } else {
                // LibreOffice leaves out the colour of a black line.
                get(chain, "graphic:svg:stroke-color")
                    .and_then(hex_color)
                    .or_else(|| stroke.map(|_| "000000".to_string()))
                    .map(|colour| with_opacity(colour, get(chain, "graphic:svg:stroke-opacity")))
            },
            line_hidden: stroke == Some("none"),
            line_width: get(chain, "graphic:svg:stroke-width")
                .and_then(length_pt)
                .map(emu),
            dash: (stroke == Some("dash")).then(|| {
                get(chain, "graphic:draw:stroke-dash")
                    .and_then(|name| self.dashes.get(name).copied())
                    .unwrap_or("dash")
            }),
        }
    }

    /// The paint of a series or a point. A series drawn as a line takes its
    /// fill colour where it names no stroke colour, as in LibreOffice.
    fn series_paint(&self, chain: &[&Style], line_drawn: bool) -> Paint {
        let mut paint = self.paint(chain);
        if line_drawn && !paint.line_hidden && get(chain, "graphic:svg:stroke-color").is_none() {
            paint.line = paint.fill.clone();
        }
        paint
    }

    /// The text of a title-like element (`text:p` children).
    fn text(node: roxmltree::Node<'_, '_>) -> Result<String, String> {
        crate::odf_text::collapsed_paragraph_text(node)
    }

    /// Resolve a range: the resolver, else the local table. A range over
    /// [`MAX_POINTS`] rejects the document.
    fn range(&self, address: &str) -> Result<Vec<Point>, String> {
        // Several space-separated ranges are concatenated (§18.3.5).
        let mut out: Vec<Point> = Vec::new();
        let local = |cells: Option<Vec<(CellData, String)>>| {
            cells.map(|cells| cells.into_iter().map(Point::local).collect::<Vec<_>>())
        };
        for part in crate::odf_text::split_addresses(address) {
            budget::tick(1)?;
            let local_first =
                part.starts_with("local-table.") || part.starts_with("'local-table'.");
            let resolved = if local_first {
                local(self.local.range(part)?)
            } else {
                let cells = match self.resolver {
                    Some(resolver) => resolver.cells(part)?,
                    None => None,
                };
                match cells {
                    Some(cells) => {
                        let cached = self.local.cached(part)?;
                        let mut resolved = Vec::new();
                        for (i, source) in cells.into_iter().enumerate() {
                            budget::tick(1)?;
                            // Display text from the cache when the source
                            // value is a number (formatted categories).
                            let text = match &source.data {
                                CellData::Text(t) => t.clone(),
                                CellData::Number(n) => cached
                                    .as_ref()
                                    .and_then(|c| c.get(i))
                                    .map(|(_, t)| t.clone())
                                    .filter(|t| !t.is_empty())
                                    .unwrap_or_else(|| number_text(*n)),
                                CellData::Empty => String::new(),
                            };
                            resolved.push(Point {
                                cell: source.data,
                                text,
                                hidden: source.hidden,
                            });
                        }
                        Some(resolved)
                    }
                    None => match self.local.cached(part)? {
                        Some(cached) => local(Some(cached)),
                        None => local(self.local.range(part)?),
                    },
                }
            };
            out.extend(resolved.unwrap_or_default());
            if out.len() > MAX_POINTS {
                return Err(chart_limit("chart point"));
            }
        }
        Ok(out)
    }

    /// The chart's tabular data, for series that name no range of their own:
    /// the plot area's `table:cell-range-address` (§19.597.6, deprecated)
    /// with its `chart:data-source-has-labels` (§19.17), else the chart's
    /// own table with its header row and column. Series are its columns,
    /// or its rows for `chart:series-source="rows"` (§20.54).
    fn tabular(
        &self,
        plot: roxmltree::Node<'_, '_>,
        plot_chain: &[&Style],
    ) -> Result<Option<Tabular>, String> {
        let (grid, rows, columns, label_row, label_column) =
            match plot.attribute((NS_TABLE, "cell-range-address")) {
                Some(address) => {
                    // One rectangle: a list of ranges has no single grid.
                    let parts = crate::odf_text::split_addresses(address);
                    let [part] = parts.as_slice() else {
                        return Ok(None);
                    };
                    let Some((_, (r1, c1), (r2, c2))) = crate::odf_text::parse_range(part) else {
                        return Ok(None);
                    };
                    let (rows, columns) = ((r2 - r1) as usize + 1, (c2 - c1) as usize + 1);
                    let grid = self.range(part)?;
                    if grid.len() != rows.saturating_mul(columns) {
                        return Ok(None);
                    }
                    let labels = plot
                        .attribute((NS_CHART, "data-source-has-labels"))
                        .unwrap_or("none");
                    (
                        grid,
                        rows,
                        columns,
                        matches!(labels, "row" | "both"),
                        matches!(labels, "column" | "both"),
                    )
                }
                None => {
                    let (rows, columns) = self.local.size();
                    check_points((rows as u64).saturating_mul(columns as u64))?;
                    let mut grid = Vec::new();
                    for row in budget::each(0, rows.saturating_sub(1) as u32) {
                        let row = row? as usize;
                        for column in budget::each(0, columns.saturating_sub(1) as u32) {
                            grid.push(Point::local(self.local.copy(row, column? as usize)));
                        }
                    }
                    if rows == 0 || columns == 0 {
                        return Ok(None);
                    }
                    (
                        grid,
                        rows,
                        columns,
                        self.local.header_row,
                        self.local.header_column,
                    )
                }
            };
        // Read as series in columns: for series in rows the grid is
        // transposed, and so are its label row and column.
        let by_rows = get(plot_chain, "chart:chart:series-source") == Some("rows");
        let (points, count, label_points, label_series) = if by_rows {
            (columns, rows, label_row, label_column)
        } else {
            (rows, columns, label_column, label_row)
        };
        let at = |point: usize, series: usize| -> &Point {
            if by_rows {
                &grid[series * columns + point]
            } else {
                &grid[point * columns + series]
            }
        };
        let first_point = usize::from(label_series);
        let first_series = usize::from(label_points);
        let mut tabular = Tabular {
            categories: Vec::new(),
            series: Vec::new(),
        };
        if label_points {
            for point in first_point..points {
                budget::tick(1)?;
                tabular.categories.push(at(point, 0).clone());
            }
        }
        for series in first_series..count {
            let mut values = Vec::new();
            for point in first_point..points {
                budget::tick(1)?;
                values.push(at(point, series).clone());
            }
            tabular
                .series
                .push((label_series.then(|| at(0, series).text.clone()), values));
        }
        Ok(Some(tabular))
    }

    /// The number format of the cells a range names (its first cell): what
    /// `chart:link-data-style-to-source` links an axis or a label to
    /// (§20.35).
    fn source_format(&self, address: Option<&str>) -> Option<FormatCode> {
        let first = crate::odf_text::split_addresses(address?)
            .into_iter()
            .next()?;
        self.resolver?.format(first)
    }

    /// The local name of a namespace-qualified chart class token
    /// (§19.15.1 `chart:class`, §19.12 series class): its prefix is
    /// resolved through the element's namespace bindings, and only a token
    /// in the chart namespace names a chart class.
    fn class_token<'n>(node: roxmltree::Node<'n, '_>, value: &'n str) -> Option<&'n str> {
        let (prefix, local) = value.trim().split_once(':')?;
        (node.lookup_namespace_uri(Some(prefix)) == Some(NS_CHART)).then_some(local)
    }

    fn chart(
        &self,
        chart: roxmltree::Node<'_, '_>,
        data: &mut DataStyles,
    ) -> Result<ChartModel, String> {
        let class = chart
            .attribute((NS_CHART, "class"))
            .and_then(|value| Self::class_token(chart, value))
            .unwrap_or("bar");
        let plot = chart
            .children()
            .find(|n| xml::is(*n, NS_CHART, "plot-area"));
        let plot_chain = plot.map(|p| self.chain(p)).unwrap_or_default();
        let flag = |key: &str| get(&plot_chain, &format!("chart:chart:{key}")) == Some("true");
        let horizontal = flag("vertical");
        let grouping = if flag("percentage") {
            "percentStacked"
        } else if flag("stacked") {
            "stacked"
        } else {
            "clustered"
        };
        let family = |class: &str| -> &'static str {
            match class {
                "bar" | "gantt" => "bar",
                "line" => "line",
                "area" => "area",
                "circle" => "pie",
                "ring" => "doughnut",
                "scatter" => "scatter",
                "bubble" => "bubble",
                "radar" | "filled-radar" => "radar",
                "stock" => "stock",
                "surface" => "surface",
                _ => "bar",
            }
        };
        let primary = family(class);
        let chart_type = match primary {
            "bar" | "line" | "area" => canonical_chart_type(
                primary,
                if horizontal { "bar" } else { "col" },
                if primary == "bar" {
                    grouping
                } else if grouping == "clustered" {
                    "standard"
                } else {
                    grouping
                },
            ),
            other => other.to_string(),
        };
        let mut model = ChartModel {
            chart_type,
            date1904: self.date1904,
            cat_axis_cross_between: if matches!(primary, "bar") {
                "between".into()
            } else {
                "midCat".into()
            },
            val_axis_major_tick_mark: "out".into(),
            cat_axis_major_tick_mark: "out".into(),
            // §20.26 `chart:include-hidden-cells`: hidden cells are plotted
            // unless the plot area says otherwise.
            plot_visible_only: Some(
                get(&plot_chain, "chart:chart:include-hidden-cells") == Some("false"),
            ),
            ..ChartModel::default()
        };
        if matches!(primary, "line" | "area") && grouping != "clustered" {
            // Category axis crossing for stacked line/area is unchanged.
        }
        if primary == "radar" {
            model.radar_style = Some(
                if class == "filled-radar" {
                    "filled"
                } else {
                    "marker"
                }
                .into(),
            );
        }
        if primary == "scatter" {
            model.scatter_style = Some(
                if get(&plot_chain, "chart:chart:lines") == Some("false") {
                    "marker"
                } else {
                    "lineMarker"
                }
                .into(),
            );
        }
        if flag("three-dimensional") {
            model.three_d = Some(ChartThreeD {
                view_3d_present: Some(true),
                // `chart:deep`: the series stand one behind another.
                bar_grouping: (primary == "bar" && grouping == "clustered" && flag("deep"))
                    .then(|| "standard".into()),
                ..ChartThreeD::default()
            });
        }
        model.disp_blanks_as = match get(&plot_chain, "chart:chart:treat-empty-cells") {
            Some("use-zero") => Some("zero".into()),
            Some("ignore") => Some("span".into()),
            Some("leave-gap") => Some("gap".into()),
            _ => None,
        };
        // Chart area (§11.1 chart:chart style).
        let area_chain = self.chain(chart);
        let area = self.paint(&area_chain);
        model.chart_bg = area.fill;
        // LibreOffice leaves out its default fill, which is white.
        if get(&area_chain, "graphic:draw:fill").is_none() {
            model.chart_bg.get_or_insert_with(|| "FFFFFF".into());
        }
        model.chart_fill_hidden = area.fill_hidden.then_some(true);
        model.chart_border_color = area.line;
        model.chart_border_width_emu = area.line_width;
        model.chart_border_hidden = area.line_hidden.then_some(true);
        // Title.
        if let Some(title) = chart.children().find(|n| xml::is(*n, NS_CHART, "title")) {
            let text = Self::text(title)?;
            let font = self.title_font(title);
            model.title_present = true;
            model.title = Some(text);
            model.title_font_size_hpt = font.size;
            model.title_font_bold = font.bold;
            model.title_font_italic = font.italic;
            model.title_font_color = font.color;
            model.title_font_face = font.face;
        }
        // Legend.
        if let Some(legend) = chart.children().find(|n| xml::is(*n, NS_CHART, "legend")) {
            model.show_legend = true;
            model.legend_pos = Some(
                match legend.attribute((NS_CHART, "legend-position")) {
                    Some("start") => "l",
                    Some("top") => "t",
                    Some("bottom") => "b",
                    Some("top-end") => "tr",
                    Some("top-start") => "t",
                    Some("bottom-start") | Some("bottom-end") => "b",
                    _ => "r",
                }
                .into(),
            );
            let chain = self.chain(legend);
            let font = self.font(&chain);
            model.legend_font_size_hpt = font.size;
            model.legend_font_bold = font.bold;
            model.legend_font_italic = font.italic;
            model.legend_font_color = font.color;
            model.legend_font_face = font.face;
            let paint = self.paint(&chain);
            model.legend_fill_color = paint.fill;
            model.legend_fill_hidden = paint.fill_hidden.then_some(true);
            model.legend_line_color = paint.line;
            model.legend_line_hidden = paint.line_hidden.then_some(true);
        }
        let Some(plot) = plot else {
            model.authored_without_series = true;
            return Ok(model);
        };
        // Plot area background is the wall (§11.6).
        if let Some(wall) = plot.children().find(|n| xml::is(*n, NS_CHART, "wall")) {
            let paint = self.paint(&self.chain(wall));
            model.plot_area_bg = paint.fill;
            model.plot_area_fill_hidden = paint.fill_hidden.then_some(true);
            model.plot_area_line_color = paint.line;
            model.plot_area_line_width_emu = paint.line_width;
            model.plot_area_line_hidden = paint.line_hidden.then_some(true);
        }
        // Pie geometry: angle offset (§20.17 chart:angle-offset, degrees
        // counter-clockwise from 3 o'clock) as the first-slice angle
        // (degrees clockwise from 12 o'clock).
        if matches!(primary, "pie" | "doughnut") {
            let offset = get(&plot_chain, "chart:chart:angle-offset")
                .and_then(|v| v.parse::<f64>().ok())
                .unwrap_or(90.0);
            model.first_slice_angle = Some(((90.0 - offset).rem_euclid(360.0)).round() as u32);
            if primary == "doughnut" {
                model.hole_size = get(&plot_chain, "chart:chart:hole-size")
                    .or_else(|| get(&plot_chain, "chart:loext:hole-size"))
                    .and_then(percent)
                    .map(|v| (v * 100.0).round() as u32);
            }
        }
        model.plot_area_manual_layout = plot_layout(chart, plot, &plot_chain);
        let secondary_y = self.axes(plot, primary, &mut model, data)?;
        // §19.15 chart:circle and chart:ring: counter-clockwise unless the y axis is
        // reversed. LibreOffice writes its own pies so.
        if matches!(primary, "pie" | "doughnut") && model.val_axis_orientation.is_none() {
            model.counter_clockwise = Some(true);
        }
        self.series(
            plot,
            &plot_chain,
            (class, primary),
            secondary_y,
            &mut model,
            data,
        )?;
        Ok(model)
    }

    /// The range whose cells `axis` plots. An x axis plots its categories,
    /// or the x values of a scatter or bubble chart; a y axis the values of
    /// the first series drawn against it, or the y values of a bubble chart.
    /// §11.13: the one domain of a scatter series is its x values; a bubble
    /// series has its y values then its x values, and its values range is
    /// the bubble sizes.
    fn axis_source<'n>(
        plot: roxmltree::Node<'n, '_>,
        axis: roxmltree::Node<'n, '_>,
        primary: &str,
    ) -> Result<Option<&'n str>, String> {
        let x = axis.attribute((NS_CHART, "dimension")) == Some("x");
        let name = axis.attribute((NS_CHART, "name")).unwrap_or("");
        if x {
            if let Some(categories) = axis
                .children()
                .find(|n| xml::is(*n, NS_CHART, "categories"))
                .and_then(|c| c.attribute((NS_TABLE, "cell-range-address")))
            {
                return Ok(Some(categories));
            }
        }
        // Which domain of a series the axis plots; `None` for its values.
        let domain = match (primary, x) {
            ("bubble", true) => Some(1),
            ("bubble", false) | (_, true) => Some(0),
            (_, false) => None,
        };
        // A series without a domain takes it from the series before it
        // (§11.13), whichever axis that one is drawn against.
        let mut inherited = None;
        for series in plot.children() {
            budget::tick(1)?;
            if !xml::is(series, NS_CHART, "series") {
                continue;
            }
            let attached = x
                || series
                    .attribute((NS_CHART, "attached-axis"))
                    .is_none_or(|attached| attached == name);
            let Some(index) = domain else {
                if attached {
                    return Ok(series.attribute((NS_CHART, "values-cell-range-address")));
                }
                continue;
            };
            let own = series
                .children()
                .filter(|n| xml::is(*n, NS_CHART, "domain"))
                .filter_map(|d| d.attribute((NS_TABLE, "cell-range-address")))
                .nth(index);
            inherited = own.or(inherited);
            if attached && inherited.is_some() {
                return Ok(inherited);
            }
        }
        Ok(None)
    }

    /// Read the axes. The first axis of a dimension is its primary axis and
    /// the next y axis the secondary one, whatever they are named (§19.24
    /// `chart:name` is a free name; LibreOffice's `primary-y` /
    /// `secondary-y` are one choice). Returns the secondary y axis' name,
    /// which series attach to (§19.13).
    fn axes<'n>(
        &self,
        plot: roxmltree::Node<'n, '_>,
        primary: &str,
        model: &mut ChartModel,
        data: &mut DataStyles,
    ) -> Result<Option<&'n str>, String> {
        let mut seen: Vec<&str> = Vec::new();
        let mut secondary_y = None;
        for axis in plot.children().filter(|n| xml::is(*n, NS_CHART, "axis")) {
            budget::tick(1)?;
            let dimension = axis.attribute((NS_CHART, "dimension")).unwrap_or("");
            let name = axis.attribute((NS_CHART, "name")).unwrap_or("");
            let chain = self.chain(axis);
            let prop = |key: &str| get(&chain, &format!("chart:chart:{key}"));
            let number = |key: &str| prop(key).and_then(|v| v.parse::<f64>().ok());
            let font = self.font(&chain);
            let paint = self.paint(&chain);
            let visible = prop("visible") != Some("false");
            // chart:axis-position: where the axis crosses the other one.
            let at_end = prop("axis-position") == Some("end");
            // §20.5 chart:axis-label-position: outside the coordinate system
            // at its start or its end instead of beside the axis line.
            let label_position = if prop("display-label") == Some("false") {
                Some("none".to_string())
            } else {
                match prop("axis-label-position") {
                    Some("outside-start") => Some("low".into()),
                    Some("outside-end") => Some("high".into()),
                    _ => None,
                }
            };
            let tick = |inner: &str, outer: &str| -> String {
                match (prop(inner) == Some("true"), prop(outer) == Some("true")) {
                    (true, true) => "cross",
                    (true, false) => "in",
                    (false, true) => "out",
                    (false, false) => "none",
                }
                .into()
            };
            let major_tick = tick("tick-marks-major-inner", "tick-marks-major-outer");
            let minor_tick = tick("tick-marks-minor-inner", "tick-marks-minor-outer");
            let title = match axis.children().find(|n| xml::is(*n, NS_CHART, "title")) {
                Some(t) => Some((Self::text(t)?, self.title_font(t))),
                None => None,
            };
            let grid = |class: &str| {
                axis.children()
                    .find(|n| {
                        xml::is(*n, NS_CHART, "grid")
                            && n.attribute((NS_CHART, "class")).unwrap_or("major") == class
                    })
                    .map(|g| self.paint(&self.chain(g)))
            };
            // LibreOffice leaves out the colour of a black axis, also where the
            // style names no `draw:stroke`; without one the shared model draws
            // the automatic grey line of Office.
            let line =
                (!paint.line_hidden).then(|| paint.line.clone().unwrap_or_else(|| "000000".into()));
            let dash = |paint: &Paint| paint.dash.map(str::to_string);
            // §20.35: an axis linked to its source shows the number format
            // of the cells it plots.
            let format_code = if prop("link-data-style-to-source") == Some("true") {
                let source = Self::axis_source(plot, axis, primary)?;
                self.source_format(source)
            } else {
                chain
                    .iter()
                    .find_map(|s| s.data_style.as_deref())
                    .and_then(|name| data.code(name))
                    .filter(|(format, _)| !format.is_general())
                    .map(|(format, _)| format)
            };
            let (format_code, format_divisors, format_locales) = format_code
                .map(FormatCode::chart_format)
                .unwrap_or_default();
            // 0 for the dimension's first axis, 1 for its second.
            let order = seen.iter().filter(|d| **d == dimension).count();
            if seen.len() < 16 {
                seen.push(dimension);
            }
            if dimension == "y" && order == 1 {
                secondary_y = Some(name);
            }
            match (dimension, order == 1) {
                // Further axes of a dimension have no place in the model.
                _ if order > 1 => {}
                ("x", false) => {
                    model.cat_axis_hidden = !visible;
                    // LibreOffice puts the categories of a line or an area
                    // between the tick marks where the first tick stands half
                    // a category before them (it writes `loext:major-origin`).
                    // So it does with those of a stock chart, but not with dates.
                    if get(&chain, "chart:loext:major-origin") == Some("0.5")
                        || primary == "stock"
                            && axis.attribute((NS_CHARTOOO, "axis-type")) == Some("text")
                    {
                        model.cat_axis_cross_between = "between".into();
                    }
                    model.cat_axis_line_hidden = paint.line_hidden;
                    model.cat_axis_line_color = line;
                    model.cat_axis_line_width_emu = paint.line_width;
                    model.cat_axis_line_dash = dash(&paint);
                    model.cat_axis_major_tick_mark = major_tick;
                    model.cat_axis_minor_tick_mark = Some(minor_tick);
                    model.cat_axis_tick_label_pos = label_position;
                    model.cat_axis_font_size_hpt = font.size;
                    model.cat_axis_font_bold = font.bold;
                    model.cat_axis_font_italic = font.italic;
                    model.cat_axis_font_color = font.color;
                    model.cat_axis_font_face = font.face;
                    model.cat_axis_orientation =
                        (prop("reverse-direction") == Some("true")).then(|| "maxMin".into());
                    model.cat_axis_min = number("minimum");
                    model.cat_axis_max = number("maximum");
                    model.cat_axis_major_unit = number("interval-major");
                    model.cat_axis_log_base = (prop("logarithmic") == Some("true")).then_some(10.0);
                    model.cat_axis_format_code = format_code;
                    model.cat_axis_format_divisors = format_divisors;
                    model.cat_axis_format_locales = format_locales;
                    if let Some(rotation) = get(&chain, "chart:style:rotation-angle")
                        .and_then(|v| v.parse::<f64>().ok())
                        .filter(|r| *r != 0.0)
                    {
                        model.cat_axis_label_rotation = Some((-rotation * 60_000.0).round() as i32);
                    }
                    if let Some((text, font)) = title {
                        model.cat_axis_title = Some(text);
                        model.cat_axis_title_font_size_hpt = font.size;
                        model.cat_axis_title_font_bold = font.bold;
                        model.cat_axis_title_font_color = font.color;
                    }
                    if let Some(grid) = grid("major") {
                        model.cat_axis_major_gridlines = Some(true);
                        model.cat_axis_gridline_dash = dash(&grid);
                        model.cat_axis_gridline_color = grid.line;
                        model.cat_axis_gridline_width_emu = grid.line_width;
                    }
                    if let Some(grid) = grid("minor") {
                        model.cat_axis_minor_gridlines = Some(true);
                        model.cat_axis_minor_gridline_dash = dash(&grid);
                        model.cat_axis_minor_gridline_width_emu = grid.line_width;
                        model.cat_axis_minor_gridline_color = grid.line;
                    }
                }
                ("y", false) => {
                    model.val_axis_hidden = !visible;
                    model.val_axis_line_hidden = paint.line_hidden;
                    model.val_axis_line_color = line;
                    model.val_axis_line_width_emu = paint.line_width;
                    model.val_axis_line_dash = dash(&paint);
                    model.val_axis_major_tick_mark = major_tick;
                    model.val_axis_minor_tick_mark = Some(minor_tick);
                    model.val_axis_tick_label_pos = label_position;
                    model.val_axis_font_size_hpt = font.size;
                    model.val_axis_font_bold = font.bold;
                    model.val_axis_font_italic = font.italic;
                    model.val_axis_font_color = font.color;
                    model.val_axis_font_face = font.face;
                    model.val_axis_orientation =
                        (prop("reverse-direction") == Some("true")).then(|| "maxMin".into());
                    model.val_min = number("minimum");
                    model.val_max = number("maximum");
                    model.val_axis_major_unit = number("interval-major");
                    if let (Some(major), Some(divisor)) =
                        (number("interval-major"), number("interval-minor-divisor"))
                    {
                        if divisor > 0.0 {
                            model.val_axis_minor_unit = Some(major / divisor);
                        }
                    }
                    model.val_axis_log_base = (prop("logarithmic") == Some("true")).then_some(10.0);
                    model.val_axis_format_code = format_code;
                    model.val_axis_format_divisors = format_divisors;
                    model.val_axis_format_locales = format_locales;
                    model.bar_gap_width = number("gap-width").map(|v| v.round() as i32);
                    model.bar_overlap = number("overlap").map(|v| v.round() as i32);
                    if let Some((text, font)) = title {
                        model.val_axis_title = Some(text);
                        model.val_axis_title_font_size_hpt = font.size;
                        model.val_axis_title_font_bold = font.bold;
                        model.val_axis_title_font_color = font.color;
                    }
                    if let Some(grid) = grid("major") {
                        model.val_axis_major_gridlines = Some(true);
                        model.val_axis_gridline_dash = dash(&grid);
                        model.val_axis_gridline_color = grid.line;
                        model.val_axis_gridline_width_emu = grid.line_width;
                    } else {
                        model.val_axis_major_gridlines = Some(false);
                    }
                    if let Some(grid) = grid("minor") {
                        model.val_axis_minor_gridlines = Some(true);
                        model.val_axis_minor_gridline_dash = dash(&grid);
                        model.val_axis_minor_gridline_width_emu = grid.line_width;
                        model.val_axis_minor_gridline_color = grid.line;
                    }
                }
                // A second x axis beside the first one repeats its categories
                // there (LibreOffice prints the labels twice on one spot).
                ("x", true) if !visible || !at_end => {}
                (_, true) => {
                    let (title, title_font) = title.unzip();
                    let title_font = title_font.unwrap_or_default();
                    let (major, minor) = (grid("major"), grid("minor"));
                    let second = SecondaryValueAxis {
                        hidden: !visible,
                        major_tick_mark: major_tick,
                        minor_tick_mark: Some(minor_tick),
                        minor_gridlines: minor.is_some(),
                        minor_gridline_dash: minor.as_ref().and_then(dash),
                        minor_gridline_width_emu: minor.as_ref().and_then(|g| g.line_width),
                        minor_gridline_color: minor.and_then(|g| g.line),
                        major_gridlines: major.is_some(),
                        major_gridline_dash: major.as_ref().and_then(dash),
                        major_gridline_width_emu: major.as_ref().and_then(|g| g.line_width),
                        major_gridline_color: major.and_then(|g| g.line),
                        line_hidden: paint.line_hidden,
                        line_width_emu: paint.line_width,
                        line_dash: dash(&paint),
                        min: number("minimum"),
                        max: number("maximum"),
                        major_unit: number("interval-major"),
                        title,
                        title_font_size_hpt: title_font.size,
                        title_font_bold: title_font.bold,
                        title_font_italic: title_font.italic,
                        title_font_color: title_font.color,
                        title_font_face: title_font.face,
                        font_color: font.color,
                        font_size_hpt: font.size,
                        font_bold: font.bold,
                        line_color: line,
                        format_code,
                        format_divisors,
                        format_locales,
                        orientation: (prop("reverse-direction") == Some("true"))
                            .then(|| "maxMin".into()),
                        log_base: (prop("logarithmic") == Some("true")).then_some(10.0),
                        tick_label_pos: label_position,
                        crosses: at_end.then(|| "max".into()),
                        ..SecondaryValueAxis::default()
                    };
                    if dimension == "x" {
                        model.secondary_cat_axis = Some(second);
                    } else {
                        model.secondary_val_axis = Some(second);
                    }
                }
                _ => {}
            }
        }
        // The model takes a hidden value axis for a deleted one, whose group
        // shares the scale of the other axis. In LibreOffice that holds for an
        // invisible second axis; beside a visible one the first keeps its scale
        // and its gridlines, so it is an axis without line, ticks and labels.
        let second = model.secondary_val_axis.as_ref();
        if model.val_axis_hidden && second.is_some_and(|axis| !axis.hidden) {
            model.val_axis_hidden = false;
            model.val_axis_line_hidden = true;
            model.val_axis_major_tick_mark = "none".into();
            model.val_axis_minor_tick_mark = Some("none".into());
            model.val_axis_tick_label_pos = Some("none".into());
        }
        Ok(secondary_y)
    }

    fn series(
        &self,
        plot: roxmltree::Node<'_, '_>,
        plot_chain: &[&Style],
        (class, primary): (&str, &str),
        secondary_y: Option<&str>,
        model: &mut ChartModel,
        data: &mut DataStyles,
    ) -> Result<(), String> {
        let nodes: Vec<_> = plot
            .children()
            .filter(|n| xml::is(*n, NS_CHART, "series"))
            .collect();
        if nodes.len() > MAX_SERIES {
            return Err(chart_limit("chart series"));
        }
        // Series that name no values range take the chart's tabular data in
        // order (§19.597.6: the range of a series has priority).
        let mut tabular = if nodes.iter().all(|n| {
            n.attribute((NS_CHART, "values-cell-range-address"))
                .is_some()
        }) && !nodes.is_empty()
        {
            None
        } else {
            self.tabular(plot, plot_chain)?
        };
        if tabular
            .as_ref()
            .is_some_and(|t| t.series.len() > MAX_SERIES)
        {
            return Err(chart_limit("chart series"));
        }
        let category_address = plot
            .descendants()
            .find(|n| xml::is(*n, NS_CHART, "categories"))
            .and_then(|c| c.attribute((NS_TABLE, "cell-range-address")));
        model.category_levels = match category_address {
            Some(address) => self.local.levels(address)?,
            None => None,
        };
        let category_points = match category_address {
            // The range has a cell for each level of a category.
            _ if model.category_levels.is_some() => Vec::new(),
            Some(address) => self.range(address)?,
            None => tabular
                .as_mut()
                .map(|t| std::mem::take(&mut t.categories))
                .unwrap_or_default(),
        };
        model.category_source_hidden = hidden_flags(&category_points);
        let categories: Vec<String> = match &model.category_levels {
            Some(levels) => levels[0].clone(),
            None => category_points.into_iter().map(|p| p.text).collect(),
        };
        let mut series_models = Vec::new();
        let mut series_offsets = Vec::new();
        let three_d = model.three_d.is_some();
        // §11.13: a series without the domains its class needs uses the
        // ones the previous series of the same class defined. Kept per
        // class as (y values, x values); shared, never copied.
        let mut domains_of: HashMap<&str, (Option<Domain>, Option<Domain>)> = HashMap::new();
        for (index, node) in nodes.iter().enumerate() {
            budget::tick(1)?;
            let node = *node;
            let series_class = node
                .attribute((NS_CHART, "class"))
                .and_then(|value| Self::class_token(node, value))
                .unwrap_or(class);
            let kind = match series_class {
                "bar" | "gantt" => "bar",
                "line" => "line",
                "area" => "area",
                "circle" => "pie",
                "ring" => "doughnut",
                "scatter" => "scatter",
                "bubble" => "bubble",
                "radar" | "filled-radar" => "radar",
                "stock" => "stock",
                _ => primary,
            };
            let own_values = node.attribute((NS_CHART, "values-cell-range-address"));
            // Only a series without a range of its own is a column of the
            // tabular data (and takes that column's label).
            let from_table = tabular
                .as_mut()
                .filter(|_| own_values.is_none())
                .and_then(|t| t.series.get_mut(index))
                .map(std::mem::take);
            let (table_label, table_points) = from_table.unwrap_or_default();
            let value_points = match own_values {
                Some(address) => self.range(address)?,
                None => table_points,
            };
            let values: Vec<Option<f64>> = value_points.iter().map(Point::number).collect();
            let name = match node.attribute((NS_CHART, "label-cell-address")) {
                Some(address) => self
                    .range(address)?
                    .into_iter()
                    .map(|p| p.text)
                    .collect::<Vec<_>>()
                    .join(" "),
                // A name without a cell: LibreOffice writes it, as a quoted
                // string, in `loext:label-string`.
                None => node
                    .attribute((xml::NS_LOEXT, "label-string"))
                    .map(|text| {
                        text.strip_prefix('"')
                            .and_then(|text| text.strip_suffix('"'))
                            .unwrap_or(text)
                            .replace("\"\"", "\"")
                    })
                    .or(table_label)
                    .unwrap_or_else(|| format!("Series{}", index + 1)),
            };
            let mut own_domains = Vec::new();
            for address in node
                .children()
                .filter(|n| xml::is(*n, NS_CHART, "domain"))
                .filter_map(|d| d.attribute((NS_TABLE, "cell-range-address")))
            {
                budget::tick(1)?;
                own_domains.push(Domain::new(self.range(address)?));
            }
            // §11.13: a scatter series has one domain, its x values; a
            // bubble series two, its y values then its x values.
            let (y_domain, x_domain) = match kind {
                "scatter" | "bubble" => {
                    let mut own = own_domains.into_iter();
                    let known = domains_of.entry(kind).or_default();
                    if kind == "bubble" {
                        if let Some(y) = own.next() {
                            known.0 = Some(y);
                        }
                    }
                    if let Some(x) = own.next() {
                        known.1 = Some(x);
                    }
                    known.clone()
                }
                _ => (None, None),
            };
            let chain = self.chain(node);
            let line_drawn = matches!(kind, "line" | "scatter")
                || kind == "radar" && series_class != "filled-radar";
            let mut paint = self.series_paint(&chain, line_drawn);
            // The line of a 3-D chart is a band: LibreOffice paints it with the
            // fill, and writes no stroke.
            if three_d && kind == "line" && paint.fill.is_some() {
                paint = Paint {
                    line: paint.fill.clone(),
                    line_hidden: false,
                    line_width: None,
                    dash: None,
                    ..paint
                };
            }
            // The colour of LibreOffice for a style that names none.
            let styled = node.attribute((NS_CHART, "style-name")).is_some();
            if line_drawn && styled && !paint.line_hidden {
                paint.line.get_or_insert_with(|| "99CCFF".into());
            }
            let palette = DEFAULT_COLORS[index % DEFAULT_COLORS.len()].to_string();
            let mut series = ChartSeries {
                name,
                series_type: Some(
                    match kind {
                        "doughnut" => "doughnut",
                        other => other,
                    }
                    .to_string(),
                ),
                // §19.13: the series is drawn against the axis it names.
                use_secondary_axis: node
                    .attribute((NS_CHART, "attached-axis"))
                    .is_some_and(|axis| Some(axis) == secondary_y)
                    .then_some(true),
                ..ChartSeries::default()
            };
            series.color = if line_drawn {
                paint.line.clone().or(paint.fill.clone())
            } else {
                paint.fill.clone()
            }
            .or(Some(palette));
            // LibreOffice outlines a bar, a slice or an area in black unless its
            // style says otherwise.
            let outline = (!line_drawn && kind != "bubble" && !paint.line_hidden)
                .then(|| "000000".to_string());
            series.line_color = paint.line.clone().or(outline);
            series.line_width_emu = paint.line_width;
            if paint.line_hidden && line_drawn {
                series.line_hidden = Some(true);
            }
            // A classic series' own fill and line travel in its element
            // style, as the DrawingML parser carries the series `c:spPr`:
            // `draw:fill="none"` / `draw:stroke="none"` paint nothing.
            let filled_series = !line_drawn || kind == "scatter";
            if paint.dash.is_some() || paint.line_hidden || paint.fill_hidden && filled_series {
                series.chartex_style = Some(ooxml_common::chart::ChartExElementStyle {
                    shape_properties_present: Some(true),
                    line_dash: paint.dash.map(str::to_string),
                    line_dash_authored: paint.dash.map(|_| true),
                    fill_hidden: (paint.fill_hidden && filled_series).then_some(true),
                    fill_paint_authored: paint.fill.as_ref().map(|_| true),
                    fill_colors: paint.fill.clone().map(|c| vec![Some(c)]),
                    line_hidden: paint.line_hidden.then_some(true),
                    line_paint_authored: paint.line.as_ref().map(|_| true),
                    line_colors: paint.line.clone().map(|c| vec![Some(c)]),
                    line_width_emu: paint.line_width,
                    ..Default::default()
                });
            }
            if paint.fill_hidden && !line_drawn {
                series.color = paint.line.clone();
            }
            if paint.line_hidden {
                series.line_hidden = Some(true);
            }
            // Scatter and bubble coordinates are the domains' numbers. The
            // model carries x values as text the renderer parses, so each is
            // written from the cell's value, never from its formatted text
            // (`1,000`, `50%`).
            // A point is hidden when any cell it is drawn from is (§20.26).
            let mut hidden: Vec<bool> = value_points.iter().map(|p| p.hidden).collect();
            let mut hide_with = |domain: &Domain| {
                for (at, point) in domain.0.iter().enumerate() {
                    match hidden.get_mut(at) {
                        Some(flag) => *flag |= point.hidden,
                        None => hidden.push(point.hidden),
                    }
                }
            };
            match kind {
                "scatter" => {
                    if let Some(x) = &x_domain {
                        series.categories = Some(x.coordinates()?);
                        hide_with(x);
                    }
                    series.values = values;
                }
                "bubble" => {
                    // §19.12: values are the bubble sizes.
                    series.bubble_sizes = Some(values);
                    if let Some(y) = &y_domain {
                        series.values = y.numbers()?;
                        hide_with(y);
                    }
                    if let Some(x) = &x_domain {
                        series.categories = Some(x.coordinates()?);
                        hide_with(x);
                    }
                }
                _ => {
                    series.values = values;
                    if !categories.is_empty() {
                        // Each series holds its own copy of the categories.
                        let mut copy = Vec::new();
                        for category in &categories {
                            budget::tick(1)?;
                            copy.push(category.clone());
                        }
                        series.categories = Some(copy);
                    }
                }
            }
            if hidden.iter().any(|flag| *flag) {
                series.source_hidden = Some(hidden);
            }
            // Markers (§20.53 chart:symbol-type).
            match get(&chain, "chart:chart:symbol-type") {
                Some("none") => series.show_marker = Some(false),
                Some("named-symbol") => {
                    series.show_marker = Some(true);
                    series.marker_symbol = get(&chain, "chart:chart:symbol-name").map(|s| {
                        match s {
                            "square" => "square",
                            "diamond" => "diamond",
                            "arrow-down" | "arrow-up" | "arrow-left" | "arrow-right" => "triangle",
                            "circle" => "circle",
                            // Five points; the `star` of the model is the asterisk of Office.
                            "star" => "star5",
                            "x" => "x",
                            "plus" => "plus",
                            "asterisk" => "star",
                            "horizontal-bar" => "dash",
                            "vertical-bar" => "dash",
                            _ => "square",
                        }
                        .to_string()
                    });
                    series.marker_fill = paint.fill.clone();
                    series.marker_line = paint.line.clone();
                }
                _ => {}
            }
            if let Some(size) = get(&chain, "chart:chart:symbol-width").and_then(length_pt) {
                series.marker_size = Some(size);
            }
            series.smooth = smooth(kind, &chain, (primary, plot_chain));
            let offset = pie_offset(&chain).unwrap_or(0.0);
            let mut offsets = Vec::new();
            budget::tick(1)?;
            // LibreOffice gives the series of a ring the class of a pie.
            let label_kind = if primary == "doughnut" { primary } else { kind };
            if let Some(labels) = self.data_labels(label_kind, &chain, data, own_values) {
                series.series_data_labels = Some(labels);
            }
            // Data points (§11.13): per-point styles and repeats.
            let mut point_colors: Vec<Option<String>> = Vec::new();
            let mut any_point = false;
            for point in node
                .children()
                .filter(|n| xml::is(*n, NS_CHART, "data-point"))
            {
                // §19.21 chart:repeated: the point style covers that many
                // points; more points than a series holds reject.
                budget::tick(1)?;
                let repeat = xml::count_attribute(point, NS_CHART, "repeated")?;
                if point_colors.len().saturating_add(repeat as usize) > MAX_POINTS {
                    return Err(chart_limit("chart point"));
                }
                let chain = self.chain(point);
                let point_offset = pie_offset(&chain).unwrap_or(offset);
                let color = point.attribute((NS_CHART, "style-name")).and_then(|_| {
                    let p = self.series_paint(&chain, line_drawn);
                    if line_drawn {
                        p.line.or(p.fill)
                    } else {
                        p.fill
                    }
                });
                any_point |= color.is_some();
                for item in budget::each(1, repeat) {
                    item?;
                    point_colors.push(color.clone());
                    offsets.push(point_offset);
                }
            }
            // An area is one shape in the colour of its series.
            if any_point && kind != "area" {
                // A 3-D chart draws the fill of this style before the colours of
                // the points. The colour of the series stays in `color`.
                if let Some(style) = series.chartex_style.as_mut().filter(|_| three_d) {
                    style.fill_paint_authored = None;
                    style.fill_colors = None;
                }
                series.data_point_colors = Some(point_colors);
            }
            // §11.17 chart:error-indicator, one for each dimension.
            let mut error_bars = Vec::new();
            for bar in node
                .children()
                .filter(|n| xml::is(*n, NS_CHART, "error-indicator"))
                .take(2)
            {
                error_bars.extend(self.error_bars(bar, &series)?);
            }
            if !error_bars.is_empty() {
                series.err_bars = Some(error_bars);
            }
            // Regression curves (§11.16) as trendlines. LibreOffice ends an
            // extended one at the plot and keeps the categories; the shared
            // renderer would add categories for it.
            let room = match (kind, model.cat_axis_cross_between.as_str()) {
                ("scatter", _) => f64::INFINITY,
                (_, "between") => 0.5,
                _ => 0.0,
            };
            let trendlines: Vec<ChartTrendline> = node
                .children()
                .filter(|n| xml::is(*n, NS_CHART, "regression-curve"))
                // LibreOffice draws none for bubbles, though it keeps them.
                .filter(|_| kind != "bubble")
                .filter_map(|curve| {
                    let chain = self.chain(curve);
                    let kind = match get(&chain, "chart:chart:regression-type")? {
                        "linear" => "linear",
                        "logarithmic" => "log",
                        "exponential" => "exp",
                        "power" => "power",
                        "polynomial" => "poly",
                        "moving-average" => "movingAvg",
                        _ => return None,
                    };
                    let paint = self.paint(&chain);
                    let label = curve.children().find(|n| xml::is(*n, NS_CHART, "equation"));
                    let equation = |name: &str| {
                        label.and_then(|n| n.attribute((NS_CHART, name))) == Some("true")
                    };
                    let font = label.map(|n| self.font(&self.chain(n))).unwrap_or_default();
                    let extended = |side: &str| {
                        get(
                            &chain,
                            &format!("chart:loext:regression-extrapolate-{side}"),
                        )
                        .and_then(|v| v.parse::<f64>().ok())
                        .map(|periods| periods.min(room))
                    };
                    let count = |name: &str| {
                        get(&chain, &format!("chart:chart:regression-{name}"))
                            .or_else(|| get(&chain, &format!("chart:loext:regression-{name}")))
                            .and_then(|v| v.trim().parse::<u32>().ok())
                    };
                    Some(ChartTrendline {
                        trendline_type: kind.into(),
                        order: count("max-degree"),
                        period: count("period"),
                        forward: extended("forward"),
                        backward: extended("backward"),
                        disp_eq: equation("display-equation").then_some(true),
                        disp_r_sqr: equation("display-r-square").then_some(true),
                        label_font_size_hpt: font.size,
                        label_font_bold: font.bold,
                        label_font_color: font.color,
                        label_font_face: font.face,
                        line_color: paint.line,
                        line_width_emu: paint.line_width,
                        line_dash: paint.dash.map(str::to_string),
                        line_hidden: paint.line_hidden.then_some(true),
                        ..ChartTrendline::default()
                    })
                })
                .collect();
            if !trendlines.is_empty() {
                series.trend_lines = Some(trendlines);
            }
            series_offsets.push((offset, offsets));
            series_models.push(series);
        }
        if matches!(primary, "pie" | "doughnut") {
            pull_out(
                &mut series_models,
                &series_offsets,
                primary == "doughnut",
                model.cat_axis_orientation.is_some(),
                three_d,
            )?;
        }
        // A chart without `chart:series` elements plots every series of its
        // tabular data, in the chart's class and the default colours.
        if nodes.is_empty() {
            for (index, (label, points)) in tabular
                .map(|t| t.series)
                .unwrap_or_default()
                .into_iter()
                .enumerate()
            {
                budget::tick(1)?;
                let mut copy = Vec::new();
                for category in &categories {
                    budget::tick(1)?;
                    copy.push(category.clone());
                }
                series_models.push(ChartSeries {
                    name: label.unwrap_or_else(|| format!("Series{}", index + 1)),
                    series_type: Some(primary.to_string()),
                    color: Some(DEFAULT_COLORS[index % DEFAULT_COLORS.len()].to_string()),
                    values: points.iter().map(Point::number).collect(),
                    source_hidden: hidden_flags(&points),
                    smooth: smooth(primary, &[], (primary, plot_chain)),
                    categories: (!copy.is_empty()).then_some(copy),
                    ..ChartSeries::default()
                });
            }
        }
        if series_models.is_empty() {
            model.authored_without_series = true;
        }
        // Varying colors per point (§20.10 chart:varying-color… LibreOffice
        // writes the pie slices as styled data points).
        model.categories = if categories.is_empty() {
            series_models
                .first()
                .and_then(|s| s.categories.clone())
                .unwrap_or_else(|| {
                    // At most `MAX_POINTS` values per series.
                    let count = series_models
                        .iter()
                        .map(|s| s.values.len())
                        .max()
                        .unwrap_or(0);
                    (1..=count).map(|i| i.to_string()).collect()
                })
        } else {
            categories
        };
        // LibreOffice paints the first of several areas in front; ODF states no
        // order (its PDFs of area charts, alone and beside columns and lines).
        let areas = series_models
            .iter()
            .filter(|s| s.series_type.as_deref() == Some("area"))
            .count();
        // Areas are stacked in an area chart that starts with one (`plot_groups`).
        let area_first = series_models
            .first()
            .is_some_and(|s| s.series_type.as_deref() == Some("area"));
        let stacked_areas = model.chart_type.ends_with("Pct")
            || primary == "area" && area_first && model.chart_type.starts_with("stacked");
        if areas > 1 && !stacked_areas && model.three_d.is_none() {
            model.first_area_in_front = Some(true);
        }
        // Combinations are carried per series (`series_type`,
        // `use_secondary_axis`), which the renderer's classic path draws on
        // the shared category axis, and per group where that path would leave
        // series or an axis out.
        let line_axis = line_on_second_categories(model, &series_models);
        if !line_axis {
            model.secondary_cat_axis = None;
        } else if let Some(axis) = &mut model.secondary_val_axis {
            // One row of categories for both: the points stand over the columns.
            axis.cross_between = Some(model.cat_axis_cross_between.clone());
        }
        if model.three_d.is_none()
            && (line_axis
                || bars_on_two_scales(model, &series_models)
                || !fits_one_group(primary, &series_models))
        {
            model.plot_groups = Some(plot_groups(model, &mut series_models));
        }
        if primary == "stock" {
            model.stock_hi_low_lines = Some(true);
            let paint = |name: &str| {
                let node = plot.children().find(|n| xml::is(*n, NS_CHART, name));
                self.paint(&node.map(|n| self.chain(n)).unwrap_or_default())
            };
            // `chart:stock-range-line`, black like every line of
            // LibreOffice that names no colour.
            let range = paint("stock-range-line");
            model.stock_hi_low_line_style = Some(ChartDecorationLineStyle {
                hidden: range.line_hidden.then_some(true),
                color: range.line.or(Some("000000".into())),
                width_emu: range.line_width,
                dash: range.dash.map(str::to_string),
                ..Default::default()
            });
            if get(plot_chain, "chart:chart:japanese-candle-stick") == Some("true") {
                model.stock_up_down_bars = Some(true);
                // The bars of a gain and of a loss, white and black where the
                // chart does not say (LibreOffice 26.8).
                let bar = |name: &str, fill: &str| {
                    let paint = paint(name);
                    ChartStockBarPaint {
                        fill_hidden: paint.fill_hidden.then_some(true),
                        fill_color: paint.fill.or(Some(fill.into())),
                        line_hidden: paint.line_hidden.then_some(true),
                        line_color: paint.line.or(Some("000000".into())),
                        line_width_emu: paint.line_width,
                        line_dash: paint.dash.map(str::to_string),
                        ..Default::default()
                    }
                };
                model.stock_up_down_bar_style = Some(ChartStockUpDownBarStyle {
                    gap_width_percent: 150.0,
                    up: bar("stock-gain-marker", "FFFFFF"),
                    down: bar("stock-loss-marker", "000000"),
                });
            }
        }
        if primary == "doughnut" {
            // LibreOffice draws the hole as wide as a ring (its PDF of one to four
            // rings); a series without values keeps its place.
            let widths = series_models.len() + 1;
            let hole = (100.0 / widths as f64).round() as u32;
            model.hole_size.get_or_insert(hole);
        }
        if get(plot_chain, "chart:chart:connect-bars") == Some("true")
            && matches!(
                model.chart_type.as_str(),
                "stackedBar" | "stackedBarPct" | "stackedBarH" | "stackedBarHPct"
            )
        {
            // LibreOffice 26.8 draws these lines in the default of its lines,
            // whatever stroke the series states; 24.2 takes that stroke.
            model.bar_group_decorations = Some(vec![ChartBarGroupDecorations {
                group_index: 0,
                series_lines: Some(vec![ChartDecorationLineStyle {
                    color: Some("3465A4".into()),
                    width_emu: Some(0),
                    ..Default::default()
                }]),
            }]);
        }
        if primary == "bubble" {
            // The legend of LibreOffice names the series; OOXML's default for a
            // single one is a colour and an entry for each bubble.
            model.vary_colors = Some(false);
        }
        // `show_data_labels` stays false: it is the fallback of every series
        // without labels, and ODF states labels per series.
        // ODF has no such attribute. Beyond the end of the axis LibreOffice
        // labels a bar where it is cut off, but no point of a line or an area.
        model.show_data_labels_over_max = series_models
            .iter()
            .any(|series| series.series_type.as_deref() != Some("bar"))
            .then_some(false);
        model.series = series_models;
        Ok(())
    }

    /// The error bars of a `chart:error-indicator` (§11.17) of `series`.
    fn error_bars(
        &self,
        node: roxmltree::Node<'_, '_>,
        series: &ChartSeries,
    ) -> Result<Option<ChartErrBars>, String> {
        let chain = self.chain(node);
        let prop = |key: &str| get(&chain, &format!("chart:chart:error-{key}"));
        let number = |key: &str| prop(key).and_then(|v| v.parse::<f64>().ok());
        let bar_type = match (
            prop("upper-indicator") == Some("true"),
            prop("lower-indicator") == Some("true"),
        ) {
            (true, true) => "both",
            (true, false) => "plus",
            (false, true) => "minus",
            (false, false) => return Ok(None),
        };
        let x = node.attribute((NS_CHART, "dimension")) == Some("x");
        let values: Vec<Option<f64>> = if x {
            let texts = series.categories.iter().flatten();
            texts.map(|text| text.parse().ok()).collect()
        } else {
            series.values.clone()
        };
        let known = || values.iter().flatten().copied();
        let count = known().count().max(1) as f64;
        let mean = || known().sum::<f64>() / count;
        // Of the whole population, as in LibreOffice.
        let variance = || {
            let mean = mean();
            known().map(|v| (v - mean).powi(2)).sum::<f64>() / count
        };
        let all = |amount: Option<f64>| vec![amount; values.len()];
        // §20.14 chart:error-category.
        let (plus, minus) = match prop("category") {
            // LibreOffice writes and reads the amount above a point as the
            // lower limit, and the one below it as the upper limit.
            Some("constant") => (all(number("lower-limit")), all(number("upper-limit"))),
            // About the mean instead of the point, as in LibreOffice.
            Some("standard-deviation") => {
                let (mean, deviation) = (mean(), variance().sqrt());
                let side = |sign: f64| {
                    let amount = |v: &Option<f64>| v.map(|v| (mean - v) * sign + deviation);
                    values.iter().map(amount).collect()
                };
                (side(1.0), side(-1.0))
            }
            Some("cell-range") => {
                let read = |key: &str| match prop(key) {
                    Some(address) => self
                        .range(address)
                        .map(|points| points.iter().map(Point::number).collect()),
                    None => Ok(Vec::new()),
                };
                (read("upper-range")?, read("lower-range")?)
            }
            Some(category) => {
                let amounts = match category {
                    "percentage" => {
                        let part = number("percentage").unwrap_or(0.0) / 100.0;
                        values.iter().map(|v| v.map(|v| v.abs() * part)).collect()
                    }
                    "error-margin" => {
                        let part = number("margin").unwrap_or(0.0) / 100.0;
                        all(known().reduce(f64::max).map(|largest| largest * part))
                    }
                    "variance" => all(Some(variance())),
                    "standard-error" => all(Some((variance() / count).sqrt())),
                    _ => return Ok(None),
                };
                (amounts.clone(), amounts)
            }
            None => return Ok(None),
        };
        let paint = self.paint(&chain);
        Ok(Some(ChartErrBars {
            style: None,
            dir: if x { "x" } else { "y" }.into(),
            bar_type: bar_type.into(),
            plus,
            minus,
            no_end_cap: false,
            color: paint.line,
            line_width_emu: paint.line_width,
            dash: paint.dash.map(str::to_string),
            hidden: paint.line_hidden.then_some(true),
            line_paint_authored: None,
        }))
    }

    /// Series data labels (§20.32-§20.36 chart:data-label-*).
    fn data_labels(
        &self,
        kind: &str,
        chain: &[&Style],
        data: &mut DataStyles,
        values_address: Option<&str>,
    ) -> Option<ChartSeriesDataLabels> {
        let number = get(chain, "chart:chart:data-label-number");
        let show_val = matches!(number, Some("value") | Some("value-and-percentage"));
        let show_percent = matches!(number, Some("percentage") | Some("value-and-percentage"));
        let show_cat_name = get(chain, "chart:chart:data-label-text") == Some("true");
        let show_ser_name = get(chain, "chart:chart:data-label-series") == Some("true");
        if !(show_val || show_percent || show_cat_name || show_ser_name) {
            return None;
        }
        let font = self.font(chain);
        let separator = get_element(chain, "chart:chart:label-separator")
            .and_then(|e| e.get("#text"))
            .cloned()
            // ODF names no default; LibreOffice writes a space.
            .or_else(|| Some(" ".to_owned()));
        let format_code = if get(chain, "chart:chart:link-data-style-to-source") == Some("true") {
            self.source_format(values_address)
        } else {
            chain
                .iter()
                .find_map(|s| s.data_style.as_deref())
                .and_then(|name| data.code(name))
                .filter(|(format, _)| !format.is_general())
                .map(|(format, _)| format)
        };
        let (format_code, format_divisors, format_locales) = format_code
            .map(FormatCode::chart_format)
            .unwrap_or_default();
        // §19.511: the percentage of a label has its own data style, never
        // the value's; without one LibreOffice shows whole percents.
        let (percent_format_code, percent_format_divisors, percent_format_locales) = if show_percent
        {
            chain
                .iter()
                .find_map(|s| s.percentage_data_style.as_deref())
                .and_then(|name| data.code(name))
                .map_or_else(
                    || FormatCode::plain("0%"),
                    |(mut format, _)| {
                        if format.is_unscaled_general() {
                            format.code = "0%".into();
                        }
                        format
                    },
                )
                .chart_format()
        } else {
            Default::default()
        };
        let position = get(chain, "chart:chart:label-position");
        // ODF states only whether the text wraps (§20.230). The width is that of
        // LibreOffice, whose default is not to wrap: four fifths of the radius of
        // a pie for a label inside its slice, a third of the shorter side of any
        // other chart. Its PDFs of 229 pies with centred labels break as this
        // says, but for a few numbers with a unit in parts of the word. Outside
        // the pie it takes a fifth of the chart's width, the limit of Office. An
        // automatic place can be either, and that fifth fits more of 229 PDFs.
        let inside = kind == "doughnut" || matches!(position, Some("center" | "inside"));
        let width_share = match get(chain, "graphic:fo:wrap-option") {
            Some("wrap") if inside && matches!(kind, "pie" | "doughnut") => Some(0.8),
            Some("wrap") if kind == "pie" => None,
            Some("wrap") => Some(1.0 / 3.0),
            _ => Some(0.0),
        };
        Some(ChartSeriesDataLabels {
            show_val,
            show_percent,
            show_cat_name,
            show_ser_name,
            // LibreOffice draws the key beside a text only, never alone.
            show_legend_key: get(chain, "chart:chart:data-label-symbol") == Some("true"),
            // The labels of a ring stand on it, whatever the position says.
            position: position
                .filter(|_| kind != "doughnut")
                .map(|p| {
                    match p {
                        "outside" => "outEnd",
                        "inside" => "inEnd",
                        "center" => "ctr",
                        "top" => "t",
                        "bottom" => "b",
                        "left" => "l",
                        "right" => "r",
                        "near-origin" => "inBase",
                        _ => "bestFit",
                    }
                    .to_string()
                })
                .or_else(|| (kind == "doughnut").then(|| "ctr".into())),
            font_color: font.color,
            font_size_hpt: font.size,
            font_bold: font.bold,
            font_italic: font.italic,
            font_face: font.face,
            separator,
            category_first: true,
            width_share,
            format_code,
            format_divisors,
            format_locales,
            percent_format_code,
            percent_format_divisors,
            percent_format_locales,
            ..ChartSeriesDataLabels::default()
        })
    }
}

/// The position of a plot area that is not placed automatically (§20.3
/// `chart:auto-position`, true by default only without a position), as parts
/// of the chart's size. The position of `chart:plot-area` includes the axis
/// labels; LibreOffice adds the area inside the axes as `coordinate-region`,
/// in the namespace of charts or in that of its extensions.
fn plot_layout(
    chart: roxmltree::Node<'_, '_>,
    plot: roxmltree::Node<'_, '_>,
    plot_chain: &[&Style],
) -> Option<ChartManualLayout> {
    if get(plot_chain, "chart:chart:auto-position") == Some("true") {
        return None;
    }
    let region = plot.children().find(|n| {
        xml::is(*n, NS_CHART, "coordinate-region") || xml::is(*n, NS_CHARTOOO, "coordinate-region")
    });
    let area = region.unwrap_or(plot);
    let part = |place: &str, size: &str| {
        let length = |node: roxmltree::Node<'_, '_>, name: &str| {
            node.attribute((xml::NS_SVG, name)).and_then(length_pt)
        };
        let whole = length(chart, size).filter(|whole| *whole > 0.0)?;
        Some((length(area, place)? / whole, length(area, size)? / whole))
    };
    let (x, w) = part("x", "width")?;
    let (y, h) = part("y", "height")?;
    Some(ChartManualLayout {
        x_mode: "edge".into(),
        y_mode: "edge".into(),
        w_mode: "factor".into(),
        h_mode: "factor".into(),
        layout_target: Some(if region.is_some() { "inner" } else { "outer" }.into()),
        x,
        y,
        w: Some(w),
        h: Some(h),
    })
}

/// §20.27 chart:pie-offset, a percentage of the radius.
fn pie_offset(chain: &[&Style]) -> Option<f64> {
    get(chain, "chart:chart:pie-offset")
        .and_then(|v| v.parse::<f64>().ok())
        .filter(|v| v.is_finite() && *v >= 0.0)
}

/// Pulls out the slices as LibreOffice does (its PDF of 20 pies and rings with
/// offsets): the largest offset of the first series, its own or of a point with a
/// value, shrinks the circle, whether or not a slice has it, and only the outermost
/// ring moves. The offsets of a later series do not shrink it, as long as the ring
/// stays inside the frame. An offset counts in widths of a ring, and the hole is as
/// wide as a ring. The renderer shrinks the circle by the offset of a series and
/// never by that of a point (Office), so every series gets the largest one, and the
/// points theirs; a 3-D pie reads the offsets of the points alone.
fn pull_out(
    series: &mut [ChartSeries],
    offsets: &[(f64, Vec<f64>)],
    rings: bool,
    reversed: bool,
    three_d: bool,
) -> Result<(), String> {
    let largest = |(series, (own, points)): (&ChartSeries, &(f64, Vec<f64>))| {
        let drawn = points.iter().take(series.values.len());
        drawn.fold(*own, |a, b| a.max(*b))
    };
    if series.iter().zip(offsets).all(|s| largest(s) == 0.0) {
        return Ok(());
    }
    let shrink = largest((&series[0], &offsets[0]));
    let widths = if rings { offsets.len() + 1 } else { 1 } as f64;
    let share = |offset: f64| (offset / widths).round() as u32;
    let outermost = if rings && !reversed {
        offsets.len() - 1
    } else {
        0
    };
    for (index, (series, (own, points))) in series.iter_mut().zip(offsets).enumerate() {
        series.explosion = Some(share(shrink));
        let mut overrides = Vec::new();
        for idx in 0..series.values.len() {
            budget::tick(1)?;
            let offset = points.get(idx).copied().unwrap_or(*own);
            let explosion = share(if index == outermost { offset } else { 0.0 });
            if three_d || Some(explosion) != series.explosion {
                overrides.push(ChartDataPointOverride {
                    idx: idx as u32,
                    explosion: Some(explosion),
                    ..Default::default()
                });
            }
        }
        if !overrides.is_empty() {
            series.data_point_overrides = Some(overrides);
        }
    }
    Ok(())
}

/// `colour` with the alpha of an opacity percentage, when it is not opaque.
fn with_opacity(colour: String, opacity: Option<&str>) -> String {
    match opacity.and_then(percent).filter(|v| v.is_finite()) {
        Some(opacity) => crate::odf_fill::with_alpha(&colour, opacity),
        None => colour,
    }
}

/// The points of one `chart:domain` range, shared by the series that use it.
#[derive(Clone)]
struct Domain(std::rc::Rc<Vec<Point>>);

impl Domain {
    fn new(points: Vec<Point>) -> Self {
        Self(std::rc::Rc::new(points))
    }

    /// The domain as values (a cell without a number is no value).
    fn numbers(&self) -> Result<Vec<Option<f64>>, String> {
        let mut out = Vec::new();
        for point in self.0.iter() {
            budget::tick(1)?;
            out.push(point.number());
        }
        Ok(out)
    }

    /// The domain as the coordinate texts the chart model carries: a number
    /// in the shortest form that parses back to it, a text cell as written
    /// (the renderer plots text-backed x values by position).
    fn coordinates(&self) -> Result<Vec<String>, String> {
        let mut out = Vec::new();
        for point in self.0.iter() {
            budget::tick(1)?;
            out.push(match &point.cell {
                CellData::Number(n) => number_text(*n),
                CellData::Text(text) => text.clone(),
                CellData::Empty => String::new(),
            });
        }
        Ok(out)
    }
}

fn merge_font(base: TextFont, over: Option<TextFont>) -> TextFont {
    match over {
        None => base,
        Some(o) => TextFont {
            size: o.size.or(base.size),
            bold: o.bold.or(base.bold),
            italic: o.italic.or(base.italic),
            color: o.color.or(base.color),
            face: o.face.or(base.face),
        },
    }
}

/// `draw:stroke-dash` (§16.41): dot runs and distance relative to the line
/// width, matched to the DrawingML preset with the same pattern (§20.1.10.48).
fn stroke_dashes(root: roxmltree::Node<'_, '_>) -> HashMap<String, &'static str> {
    let draw = crate::xml::NS_DRAW;
    let mut out = HashMap::new();
    // One pass over the styles document the scope already walked.
    for node in root
        .descendants()
        .filter(|n| xml::is(*n, draw, "stroke-dash"))
    {
        let Some(name) = node.attribute((draw, "name")) else {
            continue;
        };
        let preset = crate::odf_props::dash_preset(node, 0.75);
        out.insert(name.to_string(), preset);
    }
    out
}

/// Whether the line of a series is a curve: §20.27 `chart:interpolation`, "for
/// line and scatter charts", on the style of the series or of the plot area.
///
/// The value of the plot area counts when the chart itself is one of the two:
/// LibreOffice writes it for a bar chart with a line series too, and draws that
/// line straight. The standard does not say which value wins when both exist;
/// the series does here, by analogy with `chart:class` (§19.15). The `step-*`
/// values are not drawn as steps yet: straight lines join their points.
///
/// A scatter series needs the value for a straight line too: without one the
/// shared renderer draws a curve, as Office does for a missing `c:smooth`.
fn smooth(kind: &str, series: &[&Style], (class, plot): (&str, &[&Style])) -> Option<bool> {
    let key = "chart:chart:interpolation";
    let plot = if matches!(class, "line" | "scatter") {
        plot
    } else {
        &[]
    };
    let interpolation = get(series, key).or_else(|| get(plot, key));
    let curve = matches!(interpolation, Some("cubic-spline" | "b-spline"));
    match kind {
        "scatter" => Some(curve),
        "line" => curve.then_some(true),
        _ => None,
    }
}

/// Whether the renderer draws every series of a chart without plot groups: the
/// column painter takes areas and lines too, the line painter lines only, the
/// area painter lines and the areas before them.
fn fits_one_group(primary: &str, series: &[ChartSeries]) -> bool {
    let is = |s: &ChartSeries, kind: &str| s.series_type.as_deref() == Some(kind);
    // The x values of every series are on the one x axis, also where its
    // y values are on the secondary one.
    if series.iter().all(|s| is(s, "scatter") || is(s, "bubble")) {
        return series.iter().all(|s| s.use_secondary_axis != Some(true));
    }
    if !series
        .iter()
        .all(|s| is(s, "bar") || is(s, "line") || is(s, "area"))
    {
        return true;
    }
    match primary {
        "line" => series.iter().all(|s| is(s, "line")),
        "area" => series
            .iter()
            .skip_while(|s| is(s, "area"))
            .all(|s| is(s, "line")),
        _ => true,
    }
}

fn is_kind(series: &ChartSeries, kind: &str) -> bool {
    series.series_type.as_deref() == Some(kind)
}

fn on_second_axis(series: &ChartSeries) -> bool {
    series.use_secondary_axis == Some(true)
}

/// Whether the bars of a plot run across the page (`chart:vertical`).
fn bars_run_across(model: &ChartModel) -> bool {
    model.chart_type.contains("BarH")
}

/// Whether horizontal bars stand on two value axes with a scale each: the
/// renderer draws the second scale of such bars from plot groups only. Bars on
/// a hidden second axis share the first one's.
fn bars_on_two_scales(model: &ChartModel, series: &[ChartSeries]) -> bool {
    bars_run_across(model)
        && model.secondary_val_axis.as_ref().is_some_and(|a| !a.hidden)
        && series.iter().all(|s| is_kind(s, "bar"))
        && series.iter().any(on_second_axis)
        && !series.iter().all(on_second_axis)
}

/// Whether the second category axis is drawn: for one run of lines on the
/// second value axis over columns on the first, the mix compared with
/// LibreOffice's PDF. Columns and areas on the second axis pair keep the first
/// row only. LibreOffice runs the line with a reversed first axis; the renderer
/// would leave it in file order over the turned columns. With a reversed value
/// axis the renderer puts both rows on one side.
fn line_on_second_categories(model: &ChartModel, series: &[ChartSeries]) -> bool {
    let reversed = |axis: &SecondaryValueAxis| axis.orientation.is_some();
    let runs = series
        .chunk_by(|a, b| on_second_axis(a) == on_second_axis(b))
        .filter(|run| on_second_axis(&run[0]))
        .count();
    model.three_d.is_none()
        && !bars_run_across(model)
        && model.cat_axis_orientation.is_none()
        && model.val_axis_orientation.is_none()
        && !model.secondary_val_axis.as_ref().is_some_and(reversed)
        && model
            .secondary_cat_axis
            .as_ref()
            .is_some_and(|a| !reversed(a))
        && runs == 1
        && !series.iter().all(on_second_axis)
        && series
            .iter()
            .all(|s| is_kind(s, if on_second_axis(s) { "line" } else { "bar" }))
}

/// One plot group for each run of series of one class on one value axis.
/// LibreOffice stacks the series of the first one's class only (its PDFs of
/// stacked mixed charts).
fn plot_groups(model: &ChartModel, series: &mut [ChartSeries]) -> Vec<ChartPlotGroup> {
    let first = series.first().and_then(|s| s.series_type.clone());
    let percent = model.chart_type.ends_with("Pct");
    let stacked = model.chart_type.starts_with("stacked");
    // Set for a line on it only (`line_on_second_categories`).
    let second_categories = model.secondary_cat_axis.is_some();
    let direction = if bars_run_across(model) { "bar" } else { "col" };
    let mut groups: Vec<ChartPlotGroup> = Vec::new();
    for (index, series) in series.iter_mut().enumerate() {
        let kind = series.series_type.clone().unwrap_or_default();
        let axis = if series.use_secondary_axis == Some(true) {
            "secondary"
        } else {
            "primary"
        };
        let bar = kind == "bar";
        let grouping = if percent {
            "percentStacked"
        } else if stacked && Some(&kind) == first.as_ref() {
            "stacked"
        } else if bar {
            "clustered"
        } else {
            "standard"
        };
        if bar {
            series.bar_group_grouping = Some(grouping.into());
            series.bar_group_gap_width = model.bar_gap_width;
            series.bar_group_overlap = model.bar_overlap;
        }
        match groups.last_mut() {
            Some(group) if group.kind == kind && group.value_axis == axis => {
                group.series_count += 1;
            }
            _ => groups.push(ChartPlotGroup {
                vary_colors: (kind == "bubble").then_some(false),
                kind,
                series_start: index,
                series_count: 1,
                category_axis: if second_categories { axis } else { "primary" }.into(),
                value_axis: axis.into(),
                series_axis: "none".into(),
                axis_ids: None,
                grouping: Some(grouping.into()),
                bar_direction: bar.then(|| direction.into()),
                scatter_style: None,
                radar_style: None,
                gap_width: None,
                overlap: None,
                bubble_scale: None,
                bubble_size_represents: None,
                show_negative_bubbles: None,
            }),
        }
    }
    groups
}

#[cfg(test)]
mod tests {
    use super::*;

    const NS: &str = concat!(
        r##"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "##,
        r##"xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" "##,
        r##"xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" "##,
        r##"xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "##,
        r##"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "##,
        r##"xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" "##,
        r##"xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" "##,
        r##"xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" "##,
        r##"xmlns:chartooo="http://openoffice.org/2010/chart" "##,
        r##"xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0""##
    );

    fn chart(body: &str, styles: &str) -> String {
        format!(
            r##"<office:document-content {NS} office:version="1.3"><office:automatic-styles>{styles}</office:automatic-styles><office:body><office:chart>{body}</office:chart></office:body></office:document-content>"##
        )
    }

    const LOCAL: &str = concat!(
        r##"<table:table table:name="local-table"><table:table-header-rows><table:table-row>"##,
        r##"<table:table-cell><text:p/></table:table-cell>"##,
        r##"<table:table-cell office:value-type="string"><text:p>Sales</text:p></table:table-cell>"##,
        r##"<table:table-cell office:value-type="string"><text:p>Cost</text:p></table:table-cell>"##,
        r##"</table:table-row></table:table-header-rows><table:table-rows>"##,
        r##"<table:table-row><table:table-cell office:value-type="string"><text:p>Q1</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="10"><text:p>10</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="4"><text:p>4</text:p></table:table-cell></table:table-row>"##,
        r##"<table:table-row><table:table-cell office:value-type="string"><text:p>Q2</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="12"><text:p>12</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell></table:table-row>"##,
        r##"</table:table-rows></table:table>"##
    );

    #[test]
    fn internal_data_bar_line_combination() {
        let body = format!(
            r##"<chart:chart chart:class="chart:bar"><chart:title><text:p>Revenue</text:p></chart:title><chart:legend chart:legend-position="bottom"/><chart:plot-area chart:style-name="pa"><chart:axis chart:dimension="x" chart:name="primary-x"><chart:categories table:cell-range-address="local-table.A2:.A3"/></chart:axis><chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="ay"><chart:grid chart:class="major"/></chart:axis><chart:series chart:style-name="s1" chart:values-cell-range-address="local-table.B2:.B3" chart:label-cell-address="local-table.B1"/><chart:series chart:class="chart:line" chart:style-name="s2" chart:values-cell-range-address="local-table.C2:.C3" chart:label-cell-address="local-table.C1"/></chart:plot-area>{LOCAL}</chart:chart>"##
        );
        let styles = concat!(
            r##"<style:style style:name="pa" style:family="chart"><style:chart-properties chart:stacked="true"/></style:style>"##,
            r##"<style:style style:name="ay" style:family="chart"><style:chart-properties chart:minimum="0" chart:maximum="20" chart:gap-width="50"/></style:style>"##,
            r##"<style:style style:name="s1" style:family="chart"><style:chart-properties chart:data-label-number="value" chart:label-position="outside"/><style:graphic-properties draw:fill-color="#4472c4"/></style:style>"##,
            r##"<style:style style:name="s2" style:family="chart"><style:graphic-properties svg:stroke-color="#ed7d31"/></style:style>"##,
        );
        let model = read_chart_document(&chart(&body, styles), None, None)
            .unwrap()
            .unwrap();
        assert_eq!(model.chart_type, "stackedBar");
        assert_eq!(model.title.as_deref(), Some("Revenue"));
        assert_eq!(model.legend_pos.as_deref(), Some("b"));
        assert_eq!(model.categories, ["Q1", "Q2"]);
        assert_eq!(model.series.len(), 2);
        assert_eq!(model.series[0].name, "Sales");
        assert_eq!(model.series[0].values, [Some(10.0), Some(12.0)]);
        assert_eq!(model.series[0].color.as_deref(), Some("4472C4"));
        assert_eq!(model.series[1].series_type.as_deref(), Some("line"));
        assert_eq!(model.series[1].color.as_deref(), Some("ED7D31"));
        assert_eq!((model.val_min, model.val_max), (Some(0.0), Some(20.0)));
        assert_eq!(model.bar_gap_width, Some(50));
        assert_eq!(model.val_axis_major_gridlines, Some(true));
        let labels = model.series[0].series_data_labels.as_ref().unwrap();
        assert!(labels.show_val);
        assert_eq!(labels.position.as_deref(), Some("outEnd"));
        // The line has no labels of its own and must not inherit those of the bars.
        assert!(model.series[1].series_data_labels.is_none());
        assert!(!model.show_data_labels);
        assert!(model.plot_groups.is_none());
    }

    /// The chart of a plot area's children over [`LOCAL`], with the
    /// attributes of the chart and of its plot area.
    fn plotted(chart_attributes: &str, plot: &str, children: &str, styles: &str) -> ChartModel {
        let body = format!(
            r##"<chart:chart {chart_attributes}><chart:plot-area {plot}>{children}</chart:plot-area>{LOCAL}</chart:chart>"##
        );
        read_chart_document(&chart(&body, styles), None, None)
            .unwrap()
            .unwrap()
    }

    const SALES: &str = r##"<chart:series chart:values-cell-range-address="local-table.B2:.B3"/>"##;

    #[test]
    fn categories_stand_between_the_ticks_from_half_a_category() {
        let between = |origin: &str| {
            let styles = format!(
                r##"<style:style style:name="ax" style:family="chart"><style:chart-properties {origin}/></style:style>"##
            );
            let axis = r##"<chart:axis chart:dimension="x" chart:style-name="ax"/>"##;
            plotted(
                r##"chart:class="chart:line""##,
                "",
                &format!("{axis}{SALES}"),
                &styles,
            )
            .cat_axis_cross_between
        };
        assert_eq!(between(r##"loext:major-origin="0.5""##), "between");
        assert_eq!(between(r##"loext:major-origin="0""##), "midCat");
        assert_eq!(between(""), "midCat");
    }

    #[test]
    fn a_series_name_without_a_cell_is_read() {
        let series = r##"<chart:series chart:values-cell-range-address="local-table.B2:.B3" loext:label-string="&quot;Monthly &quot;&quot;Net&quot;&quot; Revenue&quot;"/>"##;
        let model = plotted(r##"chart:class="chart:bar""##, "", series, "");
        assert_eq!(model.series[0].name, "Monthly \"Net\" Revenue");
    }

    /// LibreOffice draws the lines of such series and points in their fill
    /// colour, and light blue where the series has none.
    #[test]
    fn a_line_without_a_stroke_colour_takes_the_fill_colour() {
        let styles = r##"<style:style style:name="f" style:family="chart"><style:graphic-properties draw:stroke="solid" draw:fill-color="#ff0000"/></style:style><style:style style:name="n" style:family="chart"><style:graphic-properties draw:stroke="solid"/></style:style>"##;
        let series = r##"<chart:series chart:style-name="f" chart:values-cell-range-address="local-table.B2:.B3"><chart:data-point chart:style-name="f"/></chart:series><chart:series chart:style-name="n" chart:values-cell-range-address="local-table.B2:.B3"/>"##;
        for (class, first, second) in [
            ("line", "FF0000", "99CCFF"),
            ("radar", "FF0000", "99CCFF"),
            ("bar", "000000", "000000"),
        ] {
            let class = format!(r##"chart:class="chart:{class}""##);
            let model = plotted(&class, "", series, styles);
            assert_eq!(model.series[0].color.as_deref(), Some("FF0000"));
            assert_eq!(model.series[0].line_color.as_deref(), Some(first));
            let points = model.series[0].data_point_colors.as_ref().unwrap();
            assert_eq!(points[0].as_deref(), Some("FF0000"));
            assert_eq!(model.series[1].line_color.as_deref(), Some(second));
        }
    }

    #[test]
    fn the_title_of_a_second_axis_keeps_its_font() {
        let styles = r##"<style:style style:name="t" style:family="chart"><style:text-properties fo:font-size="9pt" fo:font-style="italic" fo:color="#ff0000" fo:font-family="F"/></style:style>"##;
        let axes = r##"<chart:axis chart:dimension="y"/><chart:axis chart:dimension="y"><chart:title chart:style-name="t"><text:p>T</text:p></chart:title></chart:axis>"##;
        let class = r##"chart:class="chart:bar""##;
        let model = plotted(class, "", &format!("{axes}{SALES}"), styles);
        let axis = model.secondary_val_axis.unwrap();
        assert_eq!(axis.title.as_deref(), Some("T"));
        assert_eq!(axis.title_font_size_hpt, Some(900));
        assert_eq!(axis.title_font_bold, Some(false));
        assert_eq!(axis.title_font_italic, Some(true));
        assert_eq!(axis.title_font_color.as_deref(), Some("FF0000"));
        assert_eq!(axis.title_font_face.as_deref(), Some("F"));
    }

    /// What LibreOffice leaves out: a white chart area, a black line, a
    /// regular title.
    #[test]
    fn omitted_chart_properties_take_the_defaults_of_libreoffice() {
        let read = |properties: &str, weight: &str| {
            let body = format!(
                r##"<chart:chart chart:class="chart:bar" chart:style-name="c"><chart:title chart:style-name="t"><text:p>T</text:p></chart:title><chart:plot-area>{SALES}</chart:plot-area>{LOCAL}</chart:chart>"##
            );
            let styles = format!(
                r##"<style:style style:name="c" style:family="chart"><style:graphic-properties {properties}/></style:style><style:style style:name="t" style:family="chart"><style:text-properties {weight}/></style:style>"##
            );
            read_chart_document(&chart(&body, &styles), None, None)
                .unwrap()
                .unwrap()
        };
        let model = read(r##"draw:stroke="solid""##, "");
        assert_eq!(model.chart_bg.as_deref(), Some("FFFFFF"));
        assert_eq!(model.chart_border_color.as_deref(), Some("000000"));
        assert_eq!(model.title_font_bold, Some(false));
        let model = read(r##"draw:fill="none""##, r##"fo:font-weight="bold""##);
        assert_eq!(model.chart_bg, None);
        assert_eq!(model.chart_border_color, None);
        assert_eq!(model.title_font_bold, Some(true));
    }

    #[test]
    fn filled_series_without_a_line_style_are_outlined_in_black() {
        let read = |class: &str, properties: &str| {
            let styles = format!(
                r##"<style:style style:name="S" style:family="chart"><style:graphic-properties {properties}/></style:style>"##
            );
            let series = SALES.replace("<chart:series", r##"<chart:series chart:style-name="S""##);
            let class = format!(r##"chart:class="chart:{class}""##);
            plotted(&class, "", &series, &styles).series[0]
                .line_color
                .clone()
        };
        for class in ["bar", "circle", "area"] {
            assert_eq!(read(class, "").as_deref(), Some("000000"), "{class}");
            assert_eq!(read(class, r##"draw:stroke="none""##), None, "{class}");
        }
        let blue = r##"draw:stroke="solid" svg:stroke-color="#0000ff""##;
        assert_eq!(read("bar", blue).as_deref(), Some("0000FF"));
        assert_eq!(read("line", "").as_deref(), Some("99CCFF"));
        assert_eq!(read("bubble", ""), None);
    }

    #[test]
    fn an_axis_title_takes_the_font_of_its_span() {
        let styles = r##"<style:style style:name="t" style:family="chart"><style:text-properties fo:font-size="9pt"/></style:style><style:style style:name="s" style:family="text"><style:text-properties fo:font-size="20pt"/></style:style>"##;
        let axis = r##"<chart:axis chart:dimension="x"><chart:title chart:style-name="t"><text:p><text:span text:style-name="s">T</text:span></text:p></chart:title></chart:axis>"##;
        let model = plotted(
            r##"chart:class="chart:bar""##,
            "",
            &format!("{axis}{SALES}"),
            styles,
        );
        assert_eq!(model.cat_axis_title_font_size_hpt, Some(2000));
        assert_eq!(model.cat_axis_title_font_bold, Some(false));
    }

    /// `chart:deep`: LibreOffice draws the bars of the series behind each
    /// other; stacked bars and flat charts have no such place.
    #[test]
    fn a_deep_bar_chart_places_its_series_behind_each_other() {
        let read = |class: &str, properties: &str| {
            let styles = format!(
                r##"<style:style style:name="P" style:family="chart"><style:chart-properties {properties}/></style:style>"##
            );
            let class = format!(r##"chart:class="chart:{class}""##);
            plotted(&class, r##"chart:style-name="P""##, SALES, &styles)
                .three_d
                .map(|view| view.bar_grouping)
        };
        let deep = r##"chart:three-dimensional="true" chart:deep="true""##;
        assert_eq!(read("bar", deep), Some(Some("standard".into())));
        assert_eq!(read("area", deep), Some(None));
        assert_eq!(
            read("bar", r##"chart:three-dimensional="true""##),
            Some(None)
        );
        let stacked = format!(r##"{deep} chart:stacked="true""##);
        assert_eq!(read("bar", &stacked), Some(None));
        assert_eq!(read("bar", r##"chart:deep="true""##), None);
    }

    #[test]
    fn axis_labels_stand_outside_the_plot_where_asked() {
        let styles = r##"<style:style style:name="s" style:family="chart"><style:chart-properties chart:axis-label-position="outside-start"/></style:style><style:style style:name="e" style:family="chart"><style:chart-properties chart:axis-label-position="outside-end"/></style:style>"##;
        let axes = r##"<chart:axis chart:dimension="x" chart:style-name="s"/><chart:axis chart:dimension="y" chart:style-name="e"/><chart:axis chart:dimension="y" chart:style-name="s"/>"##;
        let model = plotted(
            r##"chart:class="chart:bar""##,
            "",
            &format!("{axes}{SALES}"),
            styles,
        );
        assert_eq!(model.cat_axis_tick_label_pos.as_deref(), Some("low"));
        assert_eq!(model.val_axis_tick_label_pos.as_deref(), Some("high"));
        let second = model.secondary_val_axis.unwrap();
        assert_eq!(second.tick_label_pos.as_deref(), Some("low"));
    }

    #[test]
    fn a_placed_plot_area_keeps_its_position() {
        let place = r##"svg:x="1cm" svg:y="1cm" svg:width="8cm" svg:height="4cm""##;
        let size = r##"chart:class="chart:bar" svg:width="10cm" svg:height="5cm""##;
        let read = |plot: &str, region: &str, styles: &str| {
            plotted(size, plot, &format!("{region}{SALES}"), styles)
                .plot_area_manual_layout
                .map(|l| {
                    let parts = [l.x, l.y, l.w.unwrap(), l.h.unwrap()];
                    let percents = parts.map(|part| (part * 100.0).round() as u32);
                    (l.layout_target.unwrap(), percents)
                })
        };
        assert_eq!(
            read(place, "", ""),
            Some(("outer".into(), [10, 20, 80, 80]))
        );
        let region = r##"<chartooo:coordinate-region svg:x="2cm" svg:y="1cm" svg:width="5cm" svg:height="3cm"/>"##;
        assert_eq!(
            read(place, region, ""),
            Some(("inner".into(), [20, 20, 50, 60]))
        );
        let automatic = r##"<style:style style:name="p" style:family="chart"><style:chart-properties chart:auto-position="true"/></style:style>"##;
        let plot = format!(r##"{place} chart:style-name="p""##);
        assert_eq!(read(&plot, region, automatic), None);
        assert_eq!(read("", "", ""), None);
    }

    #[test]
    fn categories_of_several_levels_are_read_from_their_list() {
        let row = |outer: &str, inner: &str| {
            format!(
                r##"<table:table-row><table:table-cell office:value-type="string"><text:p>{outer} {inner}</text:p><text:list><text:list-item><text:p>{outer}</text:p></text:list-item><text:list-item><text:p>{inner}</text:p></text:list-item></text:list></table:table-cell><table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row>"##
            )
        };
        let rows = row("A", "x") + &row("", "y") + &row("B", "x");
        let body = format!(
            r##"<chart:chart chart:class="chart:bar"><chart:plot-area><chart:axis chart:dimension="x"><chart:categories table:cell-range-address="Data.A2:Data.B4"/></chart:axis><chart:series chart:values-cell-range-address="Data.C2:Data.C4"/></chart:plot-area><table:table table:name="local-table"><table:table-header-rows><table:table-row><table:table-cell/><table:table-cell/></table:table-row></table:table-header-rows><table:table-rows>{rows}</table:table-rows></table:table></chart:chart>"##
        )
        .replacen(
            "</text:list></table:table-cell>",
            "</text:list><draw:g><svg:desc>Data.A2:Data.B4</svg:desc></draw:g></table:table-cell>",
            1,
        );
        let model = read_chart_document(&chart(&body, ""), None, None)
            .unwrap()
            .unwrap();
        assert_eq!(model.categories, ["x", "y", "x"]);
        assert_eq!(
            model.category_levels.unwrap(),
            [vec!["x", "y", "x"], vec!["A", "", "B"]]
        );
    }

    #[test]
    fn error_indicators_become_error_bars() {
        let read = |properties: &str| {
            let styles = format!(
                r##"<style:style style:name="e" style:family="chart"><style:chart-properties {properties}/><style:graphic-properties draw:stroke="solid" svg:stroke-color="#404040"/></style:style>"##
            );
            let series = r##"<chart:series chart:values-cell-range-address="local-table.B2:.B3"><chart:error-indicator chart:dimension="y" chart:style-name="e"/></chart:series>"##;
            plotted(r##"chart:class="chart:bar""##, "", series, &styles)
                .series
                .remove(0)
                .err_bars
                .map(|mut bars| bars.remove(0))
        };
        let both = r##"chart:error-upper-indicator="true" chart:error-lower-indicator="true" chart:error-"##;
        // The values are 10 and 12.
        for (category, amounts) in [
            (
                r##"category="percentage" chart:error-percentage="50""##,
                [5.0, 6.0],
            ),
            (
                r##"category="error-margin" chart:error-margin="50""##,
                [6.0, 6.0],
            ),
            (r##"category="variance""##, [1.0, 1.0]),
            (
                r##"category="cell-range" chart:error-upper-range="local-table.C2:.C3" chart:error-lower-range="local-table.C2:.C3""##,
                [4.0, 5.0],
            ),
        ] {
            let bars = read(&format!("{both}{category}")).unwrap();
            let amounts = amounts.map(Some).to_vec();
            assert_eq!(
                (&bars.plus, &bars.minus),
                (&amounts, &amounts),
                "{category}"
            );
            assert_eq!((bars.dir.as_str(), bars.bar_type.as_str()), ("y", "both"));
            assert_eq!(bars.color.as_deref(), Some("404040"));
        }
        let upper = read(
            r##"chart:error-upper-indicator="true" chart:error-category="constant" chart:error-upper-limit="3" chart:error-lower-limit="2""##,
        )
        .unwrap();
        assert_eq!(
            (upper.bar_type.as_str(), upper.plus),
            ("plus", vec![Some(2.0); 2])
        );
        // One deviation about the mean, 11.
        let about = read(&format!(r##"{both}category="standard-deviation""##)).unwrap();
        assert_eq!(about.plus, [Some(2.0), Some(0.0)]);
        assert_eq!(about.minus, [Some(0.0), Some(2.0)]);
        assert!(read(r##"chart:error-category="percentage""##).is_none());
    }

    #[test]
    fn regression_curves_keep_their_line_and_equation() {
        let read = |class: &str| {
            let styles = r##"<style:style style:name="r" style:family="chart"><style:chart-properties chart:regression-type="linear" loext:regression-extrapolate-forward="1"/><style:graphic-properties svg:stroke-width="1pt" svg:stroke-color="#ff0000"/></style:style>"##;
            let series = r##"<chart:series chart:values-cell-range-address="local-table.B2:.B3"><chart:regression-curve chart:style-name="r"><chart:equation chart:display-equation="true" chart:display-r-square="false"/></chart:regression-curve></chart:series>"##;
            plotted(&format!(r##"chart:class="{class}""##), "", series, styles)
                .series
                .remove(0)
                .trend_lines
        };
        // The line keeps to the half category beside the last bar.
        assert_eq!(read("chart:scatter").unwrap()[0].forward, Some(1.0));
        assert_eq!(read("chart:line").unwrap()[0].forward, Some(0.0));
        let line = read("chart:bar").unwrap().remove(0);
        assert_eq!(line.line_color.as_deref(), Some("FF0000"));
        assert_eq!(line.line_width_emu, Some(12_700));
        assert_eq!((line.disp_eq, line.disp_r_sqr), (Some(true), None));
        assert_eq!(line.forward, Some(0.5));
        assert!(read("chart:bubble").is_none());
    }

    fn line_series(values: &str, local: &str) -> String {
        format!(
            r##"<chart:chart chart:class="chart:line"><chart:plot-area><chart:series chart:values-cell-range-address="{values}"/></chart:plot-area>{local}</chart:chart>"##
        )
    }

    #[test]
    fn local_tables_keep_row_and_column_repeats_as_runs() {
        let local = concat!(
            r##"<table:table table:name="local-table"><table:table-rows>"##,
            r##"<table:table-row table:number-rows-repeated="2"><table:table-cell table:number-columns-repeated="2" office:value-type="float" office:value="1"/></table:table-row>"##,
            r##"<table:table-row><table:covered-table-cell/><table:covered-table-cell/><table:table-cell office:value-type="float" office:value="2"/></table:table-row>"##,
            r##"</table:table-rows></table:table>"##
        );
        let model = read_chart_document(
            &chart(&line_series("local-table.B1:.B3", local), ""),
            None,
            None,
        )
        .unwrap()
        .unwrap();
        // The repeated row is two rows; a covered cell keeps its position.
        assert_eq!(model.series[0].values, [Some(1.0), Some(1.0), None]);
        let model = read_chart_document(
            &chart(&line_series("local-table.C3", local), ""),
            None,
            None,
        )
        .unwrap()
        .unwrap();
        assert_eq!(model.series[0].values, [Some(2.0)]);
        // Repeats are runs: a table of 2^64 cells costs its two elements.
        let wide = r##"<table:table table:name="local-table"><table:table-rows><table:table-row table:number-rows-repeated="4294967295"><table:table-cell table:number-columns-repeated="4294967295" office:value-type="float" office:value="7"/></table:table-row></table:table-rows></table:table>"##;
        let model = read_chart_document(
            &chart(&line_series("local-table.XFD1048575:.XFD1048576", wide), ""),
            None,
            None,
        )
        .unwrap()
        .unwrap();
        assert_eq!(model.series[0].values, [Some(7.0), Some(7.0)]);
    }

    #[test]
    fn cached_and_repeated_data_are_bounded() {
        // A cached source range far past the point bound.
        let cached = r##"<table:table table:name="local-table"><table:table-rows><table:table-row><table:table-cell office:value-type="float" office:value="1"><draw:g><svg:desc>Missing.A1:Missing.A1000000000</svg:desc></draw:g></table:table-cell></table:table-row></table:table-rows></table:table>"##;
        assert_eq!(
            read_chart_document(
                &chart(&line_series("Missing.A1:Missing.A1000000000", cached), ""),
                None,
                None
            )
            .err(),
            Some(chart_limit("chart point"))
        );
        // A 64 KiB string repeated over 1024 columns: reading the range
        // copies 64 MiB, past the limit of the read it is part of.
        let text = "x".repeat(64 * 1024);
        let strings = format!(
            r##"<table:table table:name="local-table"><table:table-rows><table:table-row><table:table-cell table:number-columns-repeated="1024" office:value-type="string"><text:p>{text}</text:p></table:table-cell></table:table-row></table:table-rows></table:table>"##
        );
        {
            let _scope = Scope::enter(16 << 20);
            assert_eq!(
                read_chart_document(
                    &chart(&line_series("local-table.A1:.AMJ1", &strings), ""),
                    None,
                    None
                )
                .err(),
                Some(chart_limit("model size"))
            );
        }
        // Too many points in a series' styles.
        let points = format!(
            r##"<chart:chart chart:class="chart:bar"><chart:plot-area><chart:series><chart:data-point chart:repeated="{}"/></chart:series></chart:plot-area></chart:chart>"##,
            MAX_POINTS + 1
        );
        assert_eq!(
            read_chart_document(&chart(&points, ""), None, None).err(),
            Some(chart_limit("chart point"))
        );
    }

    #[test]
    fn series_the_class_of_the_chart_leaves_out_get_plot_groups() {
        let read = |class: &str, props: &str, series: &str| {
            let mut body = format!(
                r##"<chart:chart chart:class="chart:{class}"><chart:plot-area chart:style-name="P"><chart:axis chart:dimension="y" chart:name="y1"/><chart:axis chart:dimension="y" chart:name="y2"/>"##
            );
            for series in series.split(' ') {
                let (kind, axis) = match series.strip_suffix('2') {
                    Some(kind) => (kind, "y2"),
                    None => (series, "y1"),
                };
                body += &format!(
                    r##"<chart:series chart:class="chart:{kind}" chart:attached-axis="{axis}" chart:values-cell-range-address="local-table.B2:.B3"/>"##
                );
            }
            body += &format!("</chart:plot-area>{LOCAL}</chart:chart>");
            let styles = format!(
                r##"<style:style style:name="P" style:family="chart"><style:chart-properties {props}/></style:style>"##
            );
            read_chart_document(&chart(&body, &styles), None, None)
                .unwrap()
                .unwrap()
        };
        let groups = |class: &str, props: &str, series: &str| {
            let groups = read(class, props, series).plot_groups?;
            let text = groups.iter().map(|g| {
                format!(
                    "{}@{}+{} {} {}",
                    g.kind,
                    g.series_start,
                    g.series_count,
                    g.value_axis,
                    g.grouping.as_deref().unwrap_or("")
                )
            });
            Some(text.collect::<Vec<_>>().join(", "))
        };
        // Every series of these is drawn without groups.
        for (class, series) in [
            ("line", "line line2"),
            ("area", "area area2"),
            ("area", "area area line"),
            ("bar", "bar area line area2"),
            ("circle", "circle bar"),
        ] {
            assert_eq!(groups(class, "", series), None, "{class}: {series}");
        }
        let three_d = r##"chart:three-dimensional="true""##;
        assert_eq!(groups("line", three_d, "line area"), None);
        assert_eq!(
            groups("line", "", "line area area2").unwrap(),
            "line@0+1 primary standard, area@1+1 primary standard, area@2+1 secondary standard"
        );
        assert_eq!(
            groups("area", "", "area line area").unwrap(),
            "area@0+1 primary standard, line@1+1 primary standard, area@2+1 primary standard"
        );
        // Only the class of the first series is stacked.
        let stacked = r##"chart:stacked="true""##;
        assert_eq!(
            groups("area", stacked, "area area bar bar line").unwrap(),
            "area@0+2 primary stacked, bar@2+2 primary clustered, line@4+1 primary standard"
        );
        assert_eq!(
            groups("area", stacked, "line area area").unwrap(),
            "line@0+1 primary stacked, area@1+2 primary standard"
        );
        let model = read("area", stacked, "area bar");
        assert_eq!(
            model.series[1].bar_group_grouping.as_deref(),
            Some("clustered")
        );
        let percentage = r##"chart:percentage="true""##;
        assert_eq!(
            groups("line", percentage, "line bar").unwrap(),
            "line@0+1 primary percentStacked, bar@1+1 primary percentStacked"
        );
    }

    #[test]
    fn the_first_of_several_areas_is_in_front_unless_they_are_stacked() {
        let read = |class: &str, props: &str, series: &str| {
            let mut body = format!(
                r##"<chart:chart chart:class="chart:{class}"><chart:plot-area chart:style-name="P">"##
            );
            for kind in series.split(' ') {
                body += &format!(
                    r##"<chart:series chart:class="chart:{kind}" chart:values-cell-range-address="local-table.B2:.B3"/>"##
                );
            }
            body += &format!("</chart:plot-area>{LOCAL}</chart:chart>");
            let styles = format!(
                r##"<style:style style:name="P" style:family="chart"><style:chart-properties {props}/></style:style>"##
            );
            read_chart_document(&chart(&body, &styles), None, None)
                .unwrap()
                .unwrap()
                .first_area_in_front
        };
        let stacked = r##"chart:stacked="true""##;
        let percentage = r##"chart:percentage="true""##;
        let three_d = r##"chart:three-dimensional="true""##;
        assert_eq!(read("area", "", "area area"), Some(true));
        assert_eq!(read("bar", "", "bar area line area"), Some(true));
        assert_eq!(read("bar", stacked, "bar area area"), Some(true));
        assert_eq!(read("area", stacked, "area area"), None);
        assert_eq!(read("area", stacked, "line area area"), Some(true));
        assert_eq!(read("area", percentage, "area area"), None);
        assert_eq!(read("area", three_d, "area area"), None);
        assert_eq!(read("area", "", "area line"), None);
        assert_eq!(read("line", "", "line line"), None);
    }

    #[test]
    fn chart_classes_resolve_their_namespace_prefix() {
        let body = format!(
            r##"<chart:chart xmlns:c="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" xmlns:x="urn:other" chart:class="c:line"><chart:plot-area><chart:series chart:class="x:area" chart:values-cell-range-address="local-table.B2:.B3"/><chart:series chart:class="c:area" chart:values-cell-range-address="local-table.C2:.C3"/></chart:plot-area>{LOCAL}</chart:chart>"##
        );
        let model = read_chart_document(&chart(&body, ""), None, None)
            .unwrap()
            .unwrap();
        assert!(model.chart_type.starts_with("line"), "{}", model.chart_type);
        // A token outside the chart namespace is no class: the chart's own.
        assert_eq!(model.series[0].series_type.as_deref(), Some("line"));
        assert_eq!(model.series[1].series_type.as_deref(), Some("area"));
    }

    struct Fixed;
    impl RangeResolver for Fixed {
        fn cells(&self, address: &str) -> Result<Option<Vec<SourceCell>>, String> {
            let visible = |cells: Vec<CellData>| {
                Some(
                    cells
                        .into_iter()
                        .map(|data| SourceCell {
                            data,
                            hidden: false,
                        })
                        .collect::<Vec<_>>(),
                )
            };
            // `H` holds two rows, the second hidden.
            if address == "Sheet1.H2:Sheet1.H3" {
                return Ok(Some(vec![
                    SourceCell {
                        data: CellData::Number(5.0),
                        hidden: false,
                    },
                    SourceCell {
                        data: CellData::Number(6.0),
                        hidden: true,
                    },
                ]));
            }
            Ok(match address {
                "Sheet1.A2:Sheet1.A3" => {
                    visible(vec![CellData::Number(45292.0), CellData::Number(45323.0)])
                }
                "Sheet1.B2:Sheet1.B3" => {
                    visible(vec![CellData::Number(1.0), CellData::Number(2.0)])
                }
                "Sheet1.B1" => visible(vec![CellData::Text("Units".into())]),
                "Sheet1.P2:Sheet1.P3" => {
                    visible(vec![CellData::Number(0.5), CellData::Number(0.25)])
                }
                "Sheet1.X2:Sheet1.X3" => {
                    visible(vec![CellData::Number(1000.0), CellData::Number(0.5)])
                }
                "Sheet1.Y2:Sheet1.Y3" => {
                    visible(vec![CellData::Number(3.0), CellData::Number(4.0)])
                }
                _ => None,
            })
        }
    }

    #[test]
    fn a_chart_without_series_ranges_plots_its_tabular_data() {
        // The deprecated source-range form: a plot-area range with labels
        // in its first row and column, and no `chart:series`.
        let body = |source: &str| {
            format!(
                r##"<chart:chart chart:class="chart:bar"><chart:plot-area table:cell-range-address="local-table.A1:.C3" chart:data-source-has-labels="both" {source}/>{LOCAL}</chart:chart>"##
            )
        };
        let model = read_chart_document(&chart(&body(""), ""), None, None)
            .unwrap()
            .unwrap();
        assert_eq!(model.categories, ["Q1", "Q2"]);
        let read = |model: &ChartModel| {
            model
                .series
                .iter()
                .map(|s| (s.name.clone(), s.values.clone()))
                .collect::<Vec<_>>()
        };
        assert_eq!(
            read(&model),
            [
                ("Sales".to_string(), vec![Some(10.0), Some(12.0)]),
                ("Cost".to_string(), vec![Some(4.0), Some(5.0)]),
            ]
        );
        assert!(!model.authored_without_series);
        // Series in rows (§20.54).
        let rows = r##"<style:style style:name="pa" style:family="chart"><style:chart-properties chart:series-source="rows"/></style:style>"##;
        let model =
            read_chart_document(&chart(&body(r#"chart:style-name="pa""#), rows), None, None)
                .unwrap()
                .unwrap();
        assert_eq!(model.categories, ["Sales", "Cost"]);
        assert_eq!(
            read(&model),
            [
                ("Q1".to_string(), vec![Some(10.0), Some(4.0)]),
                ("Q2".to_string(), vec![Some(12.0), Some(5.0)]),
            ]
        );
        // Series elements without ranges take the chart table's columns
        // (its header row and column are its labels).
        let local = LOCAL.replace(
            r##"<table:table table:name="local-table">"##,
            r##"<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns>"##,
        );
        let old = format!(
            r##"<chart:chart chart:class="chart:line"><chart:plot-area><chart:series/><chart:series chart:values-cell-range-address="local-table.B2:.B3"/></chart:plot-area>{local}</chart:chart>"##
        );
        let model = read_chart_document(&chart(&old, ""), None, None)
            .unwrap()
            .unwrap();
        assert_eq!(model.categories, ["Q1", "Q2"]);
        assert_eq!(
            read(&model),
            [
                ("Sales".to_string(), vec![Some(10.0), Some(12.0)]),
                ("Series2".to_string(), vec![Some(10.0), Some(12.0)]),
            ]
        );
    }

    #[test]
    fn linked_formats_come_from_the_source_cells() {
        struct Percent;
        impl RangeResolver for Percent {
            fn cells(&self, address: &str) -> Result<Option<Vec<SourceCell>>, String> {
                Fixed.cells(address)
            }
            fn format(&self, address: &str) -> Option<FormatCode> {
                (address == "Sheet1.P2:Sheet1.P3").then(|| FormatCode::plain("0%"))
            }
        }
        let styles = concat!(
            r##"<number:number-style xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" style:name="N2"><number:number number:decimal-places="2" number:min-integer-digits="1"/></number:number-style>"##,
            r##"<style:style style:name="linked" style:family="chart" style:data-style-name="N2"><style:chart-properties chart:link-data-style-to-source="true" chart:data-label-number="value"/></style:style>"##,
            r##"<style:style style:name="own" style:family="chart" style:data-style-name="N2"><style:chart-properties chart:link-data-style-to-source="false"/></style:style>"##,
        );
        let body = |axis: &str| {
            format!(
                r##"<chart:chart chart:class="chart:bar"><chart:plot-area><chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="{axis}"/><chart:series chart:style-name="linked" chart:values-cell-range-address="Sheet1.P2:Sheet1.P3"/></chart:plot-area></chart:chart>"##
            )
        };
        let model = read_chart_document(&chart(&body("linked"), styles), None, Some(&Percent))
            .unwrap()
            .unwrap();
        // §20.35: the axis and the labels show the cells' percentage format,
        // not the style's own.
        assert_eq!(model.val_axis_format_code.as_deref(), Some("0%"));
        let labels = model.series[0].series_data_labels.as_ref().unwrap();
        assert_eq!(labels.format_code.as_deref(), Some("0%"));
        // No percentage is shown, so there is no percentage format.
        assert_eq!(labels.percent_format_code, None);
        let model = read_chart_document(&chart(&body("own"), styles), None, Some(&Percent))
            .unwrap()
            .unwrap();
        assert_eq!(model.val_axis_format_code.as_deref(), Some("0.00"));
    }

    #[test]
    fn linked_axes_take_the_formats_of_the_ranges_they_plot() {
        // The format of a range is its address, so the test reads which
        // range each axis took.
        struct Named;
        impl RangeResolver for Named {
            fn cells(&self, address: &str) -> Result<Option<Vec<SourceCell>>, String> {
                Fixed.cells(address)
            }
            fn format(&self, address: &str) -> Option<FormatCode> {
                Some(FormatCode::plain(address))
            }
        }
        let styles = r##"<style:style style:name="linked" style:family="chart"><style:chart-properties chart:link-data-style-to-source="true"/></style:style>"##;
        let body = |class: &str| {
            format!(
                concat!(
                    r##"<chart:chart chart:class="chart:{class}"><chart:plot-area>"##,
                    r##"<chart:axis chart:dimension="x" chart:name="primary-x" chart:style-name="linked"/>"##,
                    r##"<chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="linked"/>"##,
                    r##"<chart:series chart:values-cell-range-address="S.C1:S.C2">"##,
                    r##"<chart:domain table:cell-range-address="S.A1:S.A2"/><chart:domain table:cell-range-address="S.B1:S.B2"/>"##,
                    r##"</chart:series></chart:plot-area></chart:chart>"##
                ),
                class = class
            )
        };
        let axes = |class: &str| {
            let model = read_chart_document(&chart(&body(class), styles), None, Some(&Named))
                .unwrap()
                .unwrap();
            (
                model.cat_axis_format_code.unwrap_or_default(),
                model.val_axis_format_code.unwrap_or_default(),
            )
        };
        // §11.13: a scatter series' domain is its x values, and its values
        // its y values; a bubble series has its y values then its x values
        // as domains, and its values are the sizes.
        assert_eq!(axes("scatter"), ("S.A1:S.A2".into(), "S.C1:S.C2".into()));
        assert_eq!(axes("bubble"), ("S.B1:S.B2".into(), "S.A1:S.A2".into()));
        // A series drawn against the secondary axis without domains of its
        // own plots the domains of the series before it.
        let two = concat!(
            r##"<chart:chart chart:class="chart:bubble"><chart:plot-area>"##,
            r##"<chart:axis chart:dimension="y" chart:name="primary-y"/>"##,
            r##"<chart:axis chart:dimension="y" chart:name="secondary-y" chart:style-name="linked"/>"##,
            r##"<chart:series chart:attached-axis="primary-y" chart:values-cell-range-address="S.C1:S.C2">"##,
            r##"<chart:domain table:cell-range-address="S.A1:S.A2"/><chart:domain table:cell-range-address="S.B1:S.B2"/>"##,
            r##"</chart:series>"##,
            r##"<chart:series chart:attached-axis="secondary-y" chart:values-cell-range-address="S.D1:S.D2"/>"##,
            r##"</chart:plot-area></chart:chart>"##
        );
        let model = read_chart_document(&chart(two, styles), None, Some(&Named))
            .unwrap()
            .unwrap();
        assert_eq!(
            model
                .secondary_val_axis
                .and_then(|axis| axis.format_code)
                .as_deref(),
            Some("S.A1:S.A2")
        );
    }

    #[test]
    fn percentage_labels_and_translucent_colours() {
        let styles = concat!(
            r##"<number:number-style xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" style:name="N2"><number:number number:decimal-places="2" number:min-integer-digits="1"/></number:number-style>"##,
            r##"<number:percentage-style xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" style:name="N11"><number:number number:decimal-places="2" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>"##,
            r##"<style:style style:name="own" style:family="chart" style:data-style-name="N2" style:percentage-data-style-name="N11"><style:chart-properties chart:data-label-number="value-and-percentage"/><style:graphic-properties draw:fill="solid" draw:fill-color="#ff0000" draw:opacity="50%" draw:stroke="solid" svg:stroke-color="#0000ff" svg:stroke-opacity="0%"/></style:style>"##,
            r##"<style:style style:name="plain" style:family="chart" style:data-style-name="N2"><style:chart-properties chart:data-label-number="value-and-percentage"/></style:style>"##,
        );
        let body = |style: &str| {
            format!(
                r##"<chart:chart chart:class="chart:circle"><chart:plot-area><chart:series chart:style-name="{style}" chart:values-cell-range-address="Sheet1.P2:Sheet1.P3"/></chart:plot-area></chart:chart>"##
            )
        };
        let read = |style: &str| {
            read_chart_document(&chart(&body(style), styles), None, Some(&Fixed))
                .unwrap()
                .unwrap()
        };
        // §19.511: the percentage has its own data style.
        let model = read("own");
        let labels = model.series[0].series_data_labels.as_ref().unwrap();
        assert_eq!(labels.format_code.as_deref(), Some("0.00"));
        assert_eq!(labels.percent_format_code.as_deref(), Some("0.00%"));
        // §20.152, §20.409: opacity is the alpha of the colours.
        assert_eq!(model.series[0].color.as_deref(), Some("FF000080"));
        // Without a percentage style the percentage is not the value's
        // format: whole percents, as LibreOffice shows.
        let model = read("plain");
        let labels = model.series[0].series_data_labels.as_ref().unwrap();
        assert_eq!(labels.percent_format_code.as_deref(), Some("0%"));
        assert_eq!(labels.separator.as_deref(), Some(" "));
        assert!(labels.category_first);
    }

    #[test]
    fn wrapped_labels_state_the_width_of_libreoffice() {
        let share = |class: &str, label: &str, wrap: &str| {
            let styles = format!(
                r##"<style:style style:name="s" style:family="chart"><style:chart-properties chart:data-label-number="value" {label}/><style:graphic-properties {wrap}/></style:style>"##
            );
            let body = format!(
                r##"<chart:chart chart:class="chart:{class}"><chart:plot-area><chart:series chart:style-name="s" chart:values-cell-range-address="S.B1:S.B2"/></chart:plot-area></chart:chart>"##
            );
            let model = read_chart_document(&chart(&body, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap();
            model.series[0]
                .series_data_labels
                .as_ref()
                .unwrap()
                .width_share
        };
        let [center, inside, outside] = [
            r#"chart:label-position="center""#,
            r#"chart:label-position="inside""#,
            r#"chart:label-position="outside""#,
        ];
        let wrap = r#"fo:wrap-option="wrap""#;
        assert_eq!(share("circle", center, wrap), Some(0.8));
        assert_eq!(share("circle", inside, wrap), Some(0.8));
        assert_eq!(share("ring", "", wrap), Some(0.8));
        assert_eq!(share("bar", outside, wrap), Some(1.0 / 3.0));
        // The fifth of the chart's width, as in Office.
        assert_eq!(share("circle", outside, wrap), None);
        assert_eq!(share("circle", "", wrap), None);
        for alone in [r#"fo:wrap-option="no-wrap""#, ""] {
            assert_eq!(share("circle", outside, alone), Some(0.0));
            assert_eq!(share("bar", center, alone), Some(0.0));
        }
    }

    /// A chart of `kinds` (`line2` is a line on the second value axis), whose
    /// second x and y axes have the given chart properties.
    fn two_axis_pairs(plot: &str, kinds: &str, x2: &str, y2: &str) -> ChartModel {
        let series: String = kinds
            .split(' ')
            .map(|kind| {
                let class = kind.trim_end_matches('2');
                let axis = if class == kind { "y1" } else { "y2" };
                format!(
                    r##"<chart:series chart:class="chart:{class}" chart:attached-axis="{axis}" chart:values-cell-range-address="S.B1:S.B2"/>"##
                )
            })
            .collect();
        let body = format!(
            r##"<chart:chart chart:class="chart:bar"><chart:plot-area chart:style-name="plot"><chart:axis chart:dimension="x" chart:name="x1"/><chart:axis chart:dimension="x" chart:name="x2" chart:style-name="x2"><chart:title><text:p>Top</text:p></chart:title></chart:axis><chart:axis chart:dimension="y" chart:name="y1"/><chart:axis chart:dimension="y" chart:name="y2" chart:style-name="y2"/>{series}</chart:plot-area></chart:chart>"##
        );
        let styles: String = [("plot", plot), ("x2", x2), ("y2", y2)]
            .iter()
            .map(|(name, properties)| {
                format!(
                    r##"<style:style style:name="{name}" style:family="chart"><style:chart-properties {properties}/></style:style>"##
                )
            })
            .collect();
        read_chart_document(&chart(&body, &styles), None, Some(&Fixed))
            .unwrap()
            .unwrap()
    }

    fn group_axes(model: &ChartModel) -> Vec<String> {
        let groups = model.plot_groups.iter().flatten();
        groups
            .map(|g| {
                let direction = g.bar_direction.as_deref().unwrap_or("-");
                format!(
                    "{}@{}+{} {direction} {} {}",
                    g.kind, g.series_start, g.series_count, g.category_axis, g.value_axis
                )
            })
            .collect()
    }

    const END: &str = r##"chart:axis-position="end""##;

    #[test]
    fn horizontal_bars_keep_both_value_scales() {
        let across = r##"chart:vertical="true""##;
        // As LibreOffice writes a chart of two axis pairs from PowerPoint: the
        // second value axis at the top, here reversed, the second categories
        // hidden or on the first ones.
        let y2 =
            r##"chart:axis-position="end" chart:reverse-direction="true" chart:maximum="240""##;
        for x2 in [r##"chart:visible="false""##, r##"chart:axis-position="0""##] {
            let model = two_axis_pairs(across, "bar bar bar2", x2, y2);
            assert_eq!(
                group_axes(&model),
                [
                    "bar@0+2 bar primary primary",
                    "bar@2+1 bar primary secondary"
                ]
            );
            let axis = model.secondary_val_axis.unwrap();
            assert_eq!(axis.crosses.as_deref(), Some("max"));
            assert_eq!(axis.orientation.as_deref(), Some("maxMin"));
            assert_eq!(axis.max, Some(240.0));
            assert!(model.secondary_cat_axis.is_none());
        }
        // One scale, another class or columns: the classic path draws them.
        let hidden = r##"chart:axis-position="end" chart:visible="false""##;
        for (plot, kinds, y2) in [
            (across, "bar bar", END),
            (across, "bar bar2", hidden),
            (across, "bar line2", END),
            ("", "bar bar2", END),
        ] {
            let model = two_axis_pairs(plot, kinds, "", y2);
            assert_eq!(group_axes(&model), [""; 0], "{plot} {kinds}");
        }
    }

    #[test]
    fn a_line_over_columns_has_its_own_category_axis() {
        let model = two_axis_pairs("", "bar line2 line2", END, END);
        assert_eq!(
            group_axes(&model),
            [
                "bar@0+1 col primary primary",
                "line@1+2 - secondary secondary"
            ]
        );
        let axis = model.secondary_cat_axis.unwrap();
        assert_eq!(axis.title.as_deref(), Some("Top"));
        assert_eq!(axis.crosses.as_deref(), Some("max"));
        // The points stand over the columns, not on the edges of the plot.
        assert_eq!(
            model.secondary_val_axis.unwrap().cross_between.as_deref(),
            Some("between")
        );
        // The first axis reversed: the line follows it in LibreOffice.
        let (mut column, mut line) = (ChartSeries::default(), ChartSeries::default());
        column.series_type = Some("bar".into());
        line.series_type = Some("line".into());
        line.use_secondary_axis = Some(true);
        let series = [column, line];
        let mut turned = ChartModel {
            secondary_cat_axis: Some(SecondaryValueAxis::default()),
            ..ChartModel::default()
        };
        assert!(line_on_second_categories(&turned, &series));
        turned.cat_axis_orientation = Some("maxMin".into());
        assert!(!line_on_second_categories(&turned, &series));
        // A reversed value axis: LibreOffice keeps a row on each side.
        turned.cat_axis_orientation = None;
        turned.val_axis_orientation = Some("maxMin".into());
        assert!(!line_on_second_categories(&turned, &series));
        let y2 = r##"chart:axis-position="end" chart:reverse-direction="true""##;
        let model = two_axis_pairs("", "bar line2", END, y2);
        assert!(model.secondary_cat_axis.is_none());
        // Nothing of it where the axis is hidden, stands on the first one or is
        // reversed, or for another mix.
        let reversed = r##"chart:axis-position="end" chart:reverse-direction="true""##;
        let hidden = r##"chart:axis-position="end" chart:visible="false""##;
        for (plot, kinds, x2) in [
            ("", "bar line2", hidden),
            ("", "bar line2", r##"chart:axis-position="0""##),
            ("", "bar line2", reversed),
            ("", "bar line", END),
            ("", "bar bar2", END),
            ("", "line line2", END),
            ("", "bar area2", END),
            ("", "line2 bar line2", END),
            (r##"chart:vertical="true""##, "bar line2", END),
            (r##"chart:three-dimensional="true""##, "bar line2", END),
        ] {
            let model = two_axis_pairs(plot, kinds, x2, END);
            assert!(model.secondary_cat_axis.is_none(), "{plot} {kinds} {x2}");
            assert_eq!(group_axes(&model), [""; 0], "{plot} {kinds} {x2}");
        }
    }

    #[test]
    fn hidden_cells_axis_names_and_attribute_strings() {
        // Two y axes with free names: the second is the secondary axis and
        // the series attached to it uses it. The local label cell holds its
        // text in `office:string-value`.
        let local = concat!(
            r##"<table:table table:name="local-table"><table:table-rows>"##,
            r##"<table:table-row><table:table-cell office:value-type="string" office:string-value="North"/></table:table-row>"##,
            r##"<table:table-row><table:table-cell office:value-type="date" office:date-value="1900-03-01"/><table:table-cell office:value-type="time" office:time-value="PT12H"/><table:table-cell office:value-type="boolean" office:boolean-value="true"/></table:table-row>"##,
            r##"</table:table-rows></table:table>"##
        );
        // Local dates, times and booleans are numbers.
        let typed = format!(
            r##"<chart:chart chart:class="chart:line"><chart:plot-area><chart:series chart:values-cell-range-address="local-table.A2:.C2"/></chart:plot-area>{local}</chart:chart>"##
        );
        let model = read_chart_document(&chart(&typed, ""), None, None)
            .unwrap()
            .unwrap();
        assert_eq!(model.series[0].values, [Some(61.0), Some(0.5), Some(1.0)]);
        let body = |plot_style: &str| {
            format!(
                r##"<chart:chart chart:class="chart:bar"><chart:plot-area {plot_style}><chart:axis chart:dimension="x" chart:name="bottom"/><chart:axis chart:dimension="y" chart:name="left" chart:style-name="left"/><chart:axis chart:dimension="y" chart:name="right" chart:style-name="right"/><chart:series chart:values-cell-range-address="Sheet1.B2:Sheet1.B3" chart:label-cell-address="local-table.A1"/><chart:series chart:attached-axis="right" chart:values-cell-range-address="Sheet1.H2:Sheet1.H3"/></chart:plot-area>{local}</chart:chart>"##
            )
        };
        let styles = concat!(
            r##"<style:style style:name="left" style:family="chart"><style:chart-properties chart:minimum="1"/></style:style>"##,
            r##"<style:style style:name="right" style:family="chart"><style:chart-properties chart:minimum="2"/></style:style>"##,
            r##"<style:style style:name="hide" style:family="chart"><style:chart-properties chart:include-hidden-cells="false"/></style:style>"##,
        );
        let model = read_chart_document(&chart(&body(""), styles), None, Some(&Fixed))
            .unwrap()
            .unwrap();
        assert_eq!(model.val_min, Some(1.0));
        assert_eq!(
            model.secondary_val_axis.as_ref().and_then(|axis| axis.min),
            Some(2.0)
        );
        assert_eq!(model.series[0].name, "North");
        assert_eq!(model.series[0].use_secondary_axis, None);
        assert_eq!(model.series[1].use_secondary_axis, Some(true));
        // §20.26: hidden cells are plotted by default; the model still
        // says which points they are.
        assert_eq!(model.plot_visible_only, Some(false));
        assert_eq!(model.series[0].source_hidden, None);
        assert_eq!(model.series[1].source_hidden, Some(vec![false, true]));
        let model = read_chart_document(
            &chart(&body(r#"chart:style-name="hide""#), styles),
            None,
            Some(&Fixed),
        )
        .unwrap()
        .unwrap();
        assert_eq!(model.plot_visible_only, Some(true));
    }

    #[test]
    fn sheet_ranges_with_cached_display_text_and_pie_geometry() {
        let local = concat!(
            r##"<table:table table:name="local-table"><table:table-rows>"##,
            r##"<table:table-row><table:table-cell office:value-type="string"><text:p>Jan 24</text:p><draw:g><svg:desc>Sheet1.A2:Sheet1.A3</svg:desc></draw:g></table:table-cell></table:table-row>"##,
            r##"<table:table-row><table:table-cell office:value-type="string"><text:p>Feb 24</text:p></table:table-cell></table:table-row>"##,
            r##"</table:table-rows></table:table>"##
        );
        let body = format!(
            r##"<chart:chart chart:class="chart:circle"><chart:plot-area chart:style-name="pa"><chart:axis chart:dimension="x" chart:name="primary-x"><chart:categories table:cell-range-address="Sheet1.A2:Sheet1.A3"/></chart:axis><chart:series chart:values-cell-range-address="Sheet1.B2:Sheet1.B3" chart:label-cell-address="Sheet1.B1"><chart:data-point chart:style-name="p1"/><chart:data-point chart:style-name="p2"/></chart:series></chart:plot-area>{local}</chart:chart>"##
        );
        let styles = concat!(
            r##"<style:style style:name="pa" style:family="chart"><style:chart-properties chart:angle-offset="0"/></style:style>"##,
            r##"<style:style style:name="p1" style:family="chart"><style:graphic-properties draw:fill-color="#ff0000"/></style:style>"##,
            r##"<style:style style:name="p2" style:family="chart"><style:graphic-properties draw:fill-color="#00ff00"/></style:style>"##,
        );
        let model = read_chart_document(&chart(&body, styles), None, Some(&Fixed))
            .unwrap()
            .unwrap();
        assert_eq!(model.chart_type, "pie");
        assert_eq!(model.categories, ["Jan 24", "Feb 24"]);
        assert_eq!(model.series[0].name, "Units");
        assert_eq!(model.first_slice_angle, Some(90));
        assert_eq!(
            model.series[0].data_point_colors,
            Some(vec![Some("FF0000".into()), Some("00FF00".into())])
        );
    }

    #[test]
    fn pulled_out_slices_shrink_the_circle_by_the_largest_offset() {
        let styles: String = ["0", "10", "25", "50"]
            .map(|v| {
                format!(
                    r##"<style:style style:name="o{v}" style:family="chart"><style:chart-properties chart:pie-offset="{v}"/></style:style>"##
                )
            })
            .concat()
            + r##"<style:style style:name="rev" style:family="chart"><style:chart-properties chart:reverse-direction="true"/></style:style><style:style style:name="3d" style:family="chart"><style:chart-properties chart:three-dimensional="true"/></style:style>"##;
        // `plot` styles the plot area and its x axis.
        // Per series: its explosion and those of the points that differ.
        let read = |class: &str, plot: &str, series: &[(&str, &[&str])]| {
            let style = |name: &str| match name {
                "" => String::new(),
                name => format!(r#" chart:style-name="{name}""#),
            };
            let series: String = series
                .iter()
                .map(|(own, points)| {
                    let points: String = points
                        .iter()
                        .map(|p| format!("<chart:data-point{}/>", style(p)))
                        .collect();
                    format!(
                        r##"<chart:series{} chart:values-cell-range-address="Sheet1.B2:Sheet1.B3">{points}</chart:series>"##,
                        style(own)
                    )
                })
                .collect();
            let body = format!(
                r##"<chart:chart chart:class="chart:{class}"><chart:plot-area{0}><chart:axis chart:dimension="x" chart:name="primary-x"{0}/>{series}</chart:plot-area></chart:chart>"##,
                style(plot)
            );
            let model = read_chart_document(&chart(&body, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap();
            model
                .series
                .iter()
                .map(|s| {
                    let points = s.data_point_overrides.iter().flatten();
                    (
                        s.explosion,
                        points.map(|p| (p.idx, p.explosion.unwrap())).collect(),
                    )
                })
                .collect::<Vec<(Option<u32>, Vec<(u32, u32)>)>>()
        };
        assert_eq!(read("circle", "", &[("", &["", ""])]), [(None, vec![])]);
        assert_eq!(read("circle", "", &[("o10", &[])]), [(Some(10), vec![])]);
        assert_eq!(
            read("circle", "", &[("", &["o25", ""])]),
            [(Some(25), vec![(1, 0)])]
        );
        // The offset of a point replaces that of its series.
        assert_eq!(
            read("circle", "", &[("o10", &["o0", "o50"])]),
            [(Some(50), vec![(0, 0)])]
        );
        // A point behind the last value has no slice.
        assert_eq!(
            read("circle", "", &[("", &["o10", "", "o50"])]),
            [(Some(10), vec![(1, 0)])]
        );
        // A 3-D pie reads the offsets of the points alone.
        assert_eq!(
            read("circle", "3d", &[("o10", &["", "o50"])]),
            [(Some(50), vec![(0, 10), (1, 50)])]
        );
        // One ring is half the radius wide, one of two a third. The last
        // series is the outermost ring, the first on a reversed axis.
        assert_eq!(read("ring", "", &[("o50", &[])]), [(Some(25), vec![])]);
        let still = |e| (Some(e), if e == 0 { vec![] } else { vec![(0, 0), (1, 0)] });
        let first: [(&str, &[&str]); 2] = [("o50", &[]), ("", &[])];
        assert_eq!(read("ring", "", &first), [still(17), still(17)]);
        assert_eq!(read("ring", "rev", &first), [(Some(17), vec![]), still(17)]);
        // The offsets of a later series do not shrink the circle.
        let last: [(&str, &[&str]); 2] = [("", &[]), ("", &["", "o50"])];
        assert_eq!(
            read("ring", "", &last),
            [still(0), (Some(0), vec![(1, 17)])]
        );
        assert_eq!(read("ring", "rev", &last), [still(0), still(0)]);
    }

    #[test]
    fn pies_run_counter_clockwise_unless_the_y_axis_is_reversed() {
        let read = |class: &str, axis: &str, reversed: bool| {
            let body = format!(
                r##"<chart:chart chart:class="chart:{class}"><chart:plot-area>{axis}<chart:series chart:values-cell-range-address="Sheet1.B2:Sheet1.B3"/></chart:plot-area></chart:chart>"##
            );
            let styles = format!(
                r##"<style:style style:name="A" style:family="chart"><style:chart-properties chart:reverse-direction="{reversed}"/></style:style>"##
            );
            let model = read_chart_document(&chart(&body, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap();
            (model.counter_clockwise, model.first_slice_angle)
        };
        let y = r##"<chart:axis chart:dimension="y" chart:style-name="A"/>"##;
        let x = r##"<chart:axis chart:dimension="x" chart:style-name="A"/>"##;
        for class in ["circle", "ring"] {
            assert_eq!(read(class, y, true), (None, Some(0)));
            assert_eq!(read(class, y, false), (Some(true), Some(0)));
            assert_eq!(read(class, x, true), (Some(true), Some(0)));
            assert_eq!(read(class, "", false), (Some(true), Some(0)));
        }
        assert_eq!(read("bar", y, false), (None, None));
    }

    #[test]
    fn the_hole_of_a_ring_chart_is_as_wide_as_a_ring() {
        let hole = |rings: usize, own: &str| {
            let series =
                r##"<chart:series chart:values-cell-range-address="Sheet1.B2:Sheet1.B3"/>"##
                    .repeat(rings);
            let body = format!(
                r##"<chart:chart chart:class="chart:ring"><chart:plot-area chart:style-name="P">{series}</chart:plot-area></chart:chart>"##
            );
            let styles = format!(
                r##"<style:style style:name="P" style:family="chart"><style:chart-properties {own}/></style:style>"##
            );
            read_chart_document(&chart(&body, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap()
                .hole_size
        };
        assert_eq!(
            [1, 2, 3].map(|n| hole(n, "")),
            [Some(50), Some(33), Some(25)]
        );
        assert_eq!(hole(2, r#"chart:hole-size="70%""#), Some(70));
    }

    #[test]
    fn points_of_a_3d_chart_keep_their_colours() {
        for (three_d, fill) in [("true", None), ("false", Some(vec![Some("0000FF".into())]))] {
            let styles = format!(
                r##"<style:style style:name="P" style:family="chart"><style:chart-properties chart:three-dimensional="{three_d}"/></style:style><style:style style:name="S" style:family="chart"><style:graphic-properties draw:stroke="none" draw:fill-color="#0000ff"/></style:style><style:style style:name="p" style:family="chart"><style:graphic-properties draw:fill-color="#ff0000"/></style:style>"##
            );
            let body = r##"<chart:chart chart:class="chart:circle"><chart:plot-area chart:style-name="P"><chart:series chart:style-name="S" chart:values-cell-range-address="Sheet1.B2:Sheet1.B3"><chart:data-point chart:style-name="p"/><chart:data-point/></chart:series></chart:plot-area></chart:chart>"##;
            let model = read_chart_document(&chart(body, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap();
            let series = &model.series[0];
            let style = series.chartex_style.as_ref().unwrap();
            assert_eq!(style.fill_colors, fill);
            assert_eq!(style.line_hidden, Some(true));
            assert_eq!(series.color.as_deref(), Some("0000FF"));
            assert_eq!(
                series.data_point_colors,
                Some(vec![Some("FF0000".into()), None])
            );
            // An area has no points to colour, and keeps its own fill.
            let area = body.replace("chart:circle", "chart:area");
            let model = read_chart_document(&chart(&area, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap();
            assert_eq!(model.series[0].data_point_colors, None);
        }
    }

    #[test]
    fn a_stock_chart_has_its_range_line_and_its_markers() {
        let read = |candle: &str, range: &str, markers: &str| {
            let styles = format!(
                r##"<style:style style:name="P" style:family="chart"><style:chart-properties chart:japanese-candle-stick="{candle}"/></style:style><style:style style:name="g" style:family="chart"><style:graphic-properties draw:fill-color="#00ff00"/></style:style><style:style style:name="l" style:family="chart"><style:graphic-properties svg:stroke-color="#b3b3b3" draw:fill-color="#ff0000"/></style:style><style:style style:name="r" style:family="chart"><style:graphic-properties {range}/></style:style>"##
            );
            let body = format!(
                r##"<chart:chart chart:class="chart:stock"><chart:plot-area chart:style-name="P"><chart:axis chart:dimension="x" xmlns:co="http://openoffice.org/2010/chart" co:axis-type="text"/><chart:series chart:values-cell-range-address="Sheet1.B2:Sheet1.B3"/>{markers}<chart:stock-range-line chart:style-name="r"/></chart:plot-area></chart:chart>"##
            );
            read_chart_document(&chart(&body, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap()
        };
        let both = r#"<chart:stock-gain-marker chart:style-name="g"/><chart:stock-loss-marker chart:style-name="l"/>"#;
        let model = read("false", r#"svg:stroke-width="1pt""#, both);
        let range = model.stock_hi_low_line_style.unwrap();
        assert_eq!(range.color.as_deref(), Some("000000"));
        assert_eq!((range.width_emu, range.hidden), (Some(12_700), None));
        assert_eq!(model.cat_axis_cross_between, "between");
        assert!(model.stock_up_down_bar_style.is_none());
        let model = read("true", r#"draw:stroke="none""#, both);
        assert_eq!(model.stock_hi_low_line_style.unwrap().hidden, Some(true));
        let bars = model.stock_up_down_bar_style.unwrap();
        assert_eq!(bars.up.fill_color.as_deref(), Some("00FF00"));
        assert_eq!(bars.up.line_color.as_deref(), Some("000000"));
        assert_eq!(bars.down.fill_color.as_deref(), Some("FF0000"));
        assert_eq!(bars.down.line_color.as_deref(), Some("B3B3B3"));
        let bars = read("true", "", "").stock_up_down_bar_style.unwrap();
        assert_eq!(bars.up.fill_color.as_deref(), Some("FFFFFF"));
        assert_eq!(bars.down.fill_color.as_deref(), Some("000000"));
    }

    #[test]
    fn connected_bars_have_lines_when_they_are_stacked() {
        let lines = |own: &str| {
            let styles = format!(
                r##"<style:style style:name="P" style:family="chart"><style:chart-properties chart:connect-bars="true" {own}/></style:style><style:style style:name="S" style:family="chart"><style:graphic-properties draw:stroke="solid" svg:stroke-color="#ff0000"/></style:style>"##
            );
            let body = r##"<chart:chart chart:class="chart:bar"><chart:plot-area chart:style-name="P"><chart:series chart:style-name="S" chart:values-cell-range-address="Sheet1.B2:Sheet1.B3"/></chart:plot-area></chart:chart>"##;
            read_chart_document(&chart(body, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap()
                .bar_group_decorations
                .map(|groups| groups[0].series_lines.as_ref().unwrap()[0].color.clone())
        };
        let drawn = Some(Some("3465A4".to_string()));
        assert_eq!(lines(""), None);
        assert_eq!(lines(r#"chart:stacked="true""#), drawn);
        assert_eq!(
            lines(r#"chart:percentage="true" chart:vertical="true""#),
            drawn
        );
    }

    #[test]
    fn scatter_series_on_the_secondary_axis_keep_the_x_axis() {
        let axes = |axis: &str| {
            let body = format!(
                r##"<chart:chart chart:class="chart:scatter"><chart:plot-area><chart:axis chart:dimension="x" chart:name="primary-x"/><chart:axis chart:dimension="y" chart:name="primary-y"/><chart:axis chart:dimension="y" chart:name="secondary-y"/><chart:series chart:attached-axis="primary-y" chart:values-cell-range-address="Sheet1.B2:Sheet1.B3"/><chart:series chart:attached-axis="{axis}" chart:values-cell-range-address="Sheet1.Y2:Sheet1.Y3"/></chart:plot-area></chart:chart>"##
            );
            let model = read_chart_document(&chart(&body, ""), None, Some(&Fixed))
                .unwrap()
                .unwrap();
            let groups = model.plot_groups.unwrap_or_default().into_iter();
            groups
                .map(|g| (g.kind, g.category_axis, g.value_axis))
                .collect::<Vec<_>>()
        };
        assert_eq!(axes("primary-y"), []);
        let group = |axis: &str| ("scatter".into(), "primary".into(), axis.into());
        assert_eq!(axes("secondary-y"), [group("primary"), group("secondary")]);
    }

    #[test]
    fn a_3d_line_has_the_colour_of_its_fill() {
        for (three_d, hidden) in [("true", None), ("false", Some(true))] {
            let styles = format!(
                r##"<style:style style:name="P" style:family="chart"><style:chart-properties chart:three-dimensional="{three_d}"/></style:style><style:style style:name="S" style:family="chart"><style:graphic-properties draw:stroke="none" draw:fill-color="#0000ff"/></style:style>"##
            );
            let body = r##"<chart:chart chart:class="chart:line"><chart:plot-area chart:style-name="P"><chart:series chart:style-name="S" chart:values-cell-range-address="Sheet1.B2:Sheet1.B3"/></chart:plot-area></chart:chart>"##;
            let model = read_chart_document(&chart(body, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap();
            let series = &model.series[0];
            assert_eq!(series.line_hidden, hidden);
            assert_eq!(series.color.as_deref(), Some("0000FF"));
            assert_eq!(
                series.line_color.as_deref(),
                hidden.is_none().then_some("0000FF")
            );
        }
    }

    #[test]
    fn labels_have_their_keys_and_bars_theirs_beyond_the_axis() {
        let read = |classes: [&str; 2], number: &str, symbol: &str| {
            let [a, b] = classes;
            let body = format!(
                r##"<chart:chart chart:class="chart:bar"><chart:plot-area><chart:axis chart:dimension="x" chart:name="primary-x"/><chart:axis chart:dimension="y" chart:name="primary-y"/><chart:series chart:class="chart:{a}" chart:style-name="S" chart:values-cell-range-address="local-table.B2:.B3"/><chart:series chart:class="chart:{b}" chart:values-cell-range-address="local-table.C2:.C3"/></chart:plot-area>{LOCAL}</chart:chart>"##
            );
            let styles = format!(
                r##"<style:style style:name="S" style:family="chart"><style:chart-properties chart:data-label-number="{number}" chart:data-label-symbol="{symbol}"/></style:style>"##
            );
            read_chart_document(&chart(&body, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap()
        };
        let key = |model: &ChartModel| {
            let labels = model.series[0].series_data_labels.as_ref();
            labels.map(|labels| labels.show_legend_key)
        };
        let bars = read(["bar", "bar"], "value", "true");
        assert_eq!(key(&bars), Some(true));
        assert_eq!(bars.show_data_labels_over_max, None);
        let mixed = read(["bar", "line"], "value", "false");
        assert_eq!(key(&mixed), Some(false));
        assert_eq!(mixed.show_data_labels_over_max, Some(false));
        assert_eq!(key(&read(["bar", "bar"], "none", "true")), None);
    }

    #[test]
    fn labels_of_a_ring_stand_on_it() {
        let styles = r##"<style:style style:name="S" style:family="chart"><style:chart-properties chart:data-label-number="value" chart:label-position="avoid-overlap"/></style:style>"##;
        for (class, position) in [("ring", "ctr"), ("circle", "bestFit")] {
            let body = format!(
                r##"<chart:chart chart:class="chart:{class}"><chart:plot-area><chart:series chart:class="chart:circle" chart:style-name="S"/></chart:plot-area></chart:chart>"##
            );
            let model = read_chart_document(&chart(&body, styles), None, None)
                .unwrap()
                .unwrap();
            let labels = model.series[0].series_data_labels.as_ref().unwrap();
            assert_eq!(labels.position.as_deref(), Some(position));
        }
    }

    #[test]
    fn per_series_label_styles_are_held_per_series() {
        // One shared style with a 64 KiB label separator, used by 300
        // series: every series holds its own copy.
        let separator = "s".repeat(64 * 1024);
        let styles = format!(
            r##"<style:style style:name="S" style:family="chart"><style:chart-properties chart:data-label-number="value"><chart:label-separator><text:p>{separator}</text:p></chart:label-separator></style:chart-properties></style:style>"##
        );
        let series = |count: usize| {
            let series: String = (0..count)
                .map(|_| r##"<chart:series chart:style-name="S"/>"##)
                .collect();
            chart(
                &format!(
                    r##"<chart:chart chart:class="chart:bar"><chart:plot-area>{series}</chart:plot-area></chart:chart>"##
                ),
                &styles,
            )
        };
        let model = read_chart_document(&series(2), None, None)
            .unwrap()
            .unwrap();
        assert_eq!(
            model.series[1]
                .series_data_labels
                .as_ref()
                .and_then(|l| l.separator.as_deref())
                .map(str::len),
            Some(64 * 1024)
        );
        let _scope = Scope::enter(8 << 20);
        assert_eq!(
            read_chart_document(&series(300), None, None).err(),
            Some(chart_limit("model size"))
        );
    }

    #[test]
    fn only_spline_interpolations_are_curves() {
        // On the plot area, on the series, and whether the line is a curve.
        for (plot, series, curve) in [
            ("", "", false),
            ("", "none", false),
            ("", "cubic-spline", true),
            ("", "b-spline", true),
            ("", "step-start", false),
            ("", "step-end", false),
            ("", "step-center-x", false),
            ("", "step-center-y", false),
            ("cubic-spline", "", true),
            ("step-start", "", false),
            ("cubic-spline", "none", false),
            ("none", "cubic-spline", true),
        ] {
            let style = |name: &str, value: &str| {
                let value = match value {
                    "" => String::new(),
                    _ => format!(r##" chart:interpolation="{value}""##),
                };
                format!(
                    r##"<style:style style:name="{name}" style:family="chart"><style:chart-properties{value}/></style:style>"##
                )
            };
            let styles = style("p", plot) + &style("s", series);
            for (class, smooth) in [
                ("line", curve.then_some(true)),
                ("scatter", Some(curve)),
                ("area", None),
            ] {
                let body = format!(
                    r##"<chart:chart chart:class="chart:{class}"><chart:plot-area chart:style-name="p"><chart:series chart:style-name="s" chart:values-cell-range-address="local-table.B2:.B3"/></chart:plot-area>{LOCAL}</chart:chart>"##
                );
                let model = read_chart_document(&chart(&body, &styles), None, Some(&Fixed))
                    .unwrap()
                    .unwrap();
                assert_eq!(
                    model.series[0].smooth, smooth,
                    "{class}, {plot} on the plot area, {series} on the series"
                );
            }
            // A line series in a bar chart: the plot area has no say.
            let body = format!(
                r##"<chart:chart chart:class="chart:bar"><chart:plot-area chart:style-name="p"><chart:series chart:class="chart:line" chart:style-name="s" chart:values-cell-range-address="local-table.B2:.B3"/></chart:plot-area>{LOCAL}</chart:chart>"##
            );
            let model = read_chart_document(&chart(&body, &styles), None, Some(&Fixed))
                .unwrap()
                .unwrap();
            let own = matches!(series, "cubic-spline" | "b-spline");
            assert_eq!(
                model.series[0].smooth,
                own.then_some(true),
                "{plot}, {series}"
            );
        }
    }

    #[test]
    fn a_hidden_first_value_axis_beside_a_visible_one_keeps_its_scale() {
        // LibreOffice exports of bars with a line on a second axis.
        let styles = r##"<style:style style:name="hidden" style:family="chart"><style:chart-properties chart:visible="false" chart:display-label="true" chart:tick-marks-major-outer="true"/></style:style>"##;
        let model = |hidden: [bool; 2]| {
            let [first, second] = hidden.map(|on| {
                if on {
                    " chart:style-name=\"hidden\""
                } else {
                    ""
                }
            });
            let body = format!(
                r##"<chart:chart chart:class="chart:bar"><chart:plot-area><chart:axis chart:dimension="y" chart:name="primary-y"{first}/><chart:axis chart:dimension="y" chart:name="secondary-y"{second}/><chart:series chart:values-cell-range-address="S.C1:S.C2"/><chart:series chart:attached-axis="secondary-y" chart:values-cell-range-address="S.D1:S.D2"/></chart:plot-area></chart:chart>"##
            );
            read_chart_document(&chart(&body, styles), None, Some(&Fixed))
                .unwrap()
                .unwrap()
        };
        let first = model([true, false]);
        assert!(!first.val_axis_hidden && first.val_axis_line_hidden);
        assert_eq!(first.val_axis_tick_label_pos.as_deref(), Some("none"));
        assert_eq!(first.val_axis_major_tick_mark, "none");
        // With the second axis invisible both groups share one scale.
        assert!(model([true, true]).val_axis_hidden);
        assert!(!model([false, true]).val_axis_hidden);
        assert!(model([false, true]).secondary_val_axis.unwrap().hidden);
    }

    #[test]
    fn an_axis_line_without_a_color_is_black() {
        for class in ["radar", "filled-radar", "line", "bar"] {
            let body = format!(
                r##"<chart:chart chart:class="chart:{class}"><chart:plot-area><chart:axis chart:dimension="y"/><chart:series chart:values-cell-range-address="local-table.B2:.B3"/></chart:plot-area>{LOCAL}</chart:chart>"##
            );
            let model = read_chart_document(&chart(&body, ""), None, Some(&Fixed))
                .unwrap()
                .unwrap();
            assert_eq!(
                model.val_axis_line_color.as_deref(),
                Some("000000"),
                "{class}"
            );
            assert!(!model.val_axis_line_hidden);
        }
    }

    #[test]
    fn axes_and_grids_keep_their_line_styles() {
        let axis = |dimension: &str, name: &str| {
            format!(
                r##"<chart:axis chart:dimension="{dimension}" chart:name="{name}" chart:style-name="a"><chart:grid chart:style-name="g" chart:class="major"/><chart:grid chart:style-name="g" chart:class="minor"/></chart:axis>"##
            )
        };
        let body = format!(
            r##"<chart:chart chart:class="chart:bar"><chart:plot-area>{}{}{}<chart:series chart:values-cell-range-address="local-table.B2:.B3"/><chart:series chart:attached-axis="secondary-y" chart:values-cell-range-address="local-table.C2:.C3"/></chart:plot-area>{LOCAL}</chart:chart>"##,
            axis("x", "primary-x"),
            axis("y", "primary-y"),
            axis("y", "secondary-y"),
        );
        // The dash is not defined, which reads as the preset "dash".
        let styles = concat!(
            r##"<style:style style:name="a" style:family="chart"><style:chart-properties chart:display-label="true" chart:tick-marks-minor-outer="true"/><style:graphic-properties svg:stroke-width="0.035cm"/></style:style>"##,
            r##"<style:style style:name="g" style:family="chart"><style:graphic-properties draw:stroke="dash" draw:stroke-dash="d" svg:stroke-width="0.026cm" svg:stroke-color="#cccccc"/></style:style>"##
        );
        let model = read_chart_document(&chart(&body, styles), None, Some(&Fixed))
            .unwrap()
            .unwrap();
        let second = model.secondary_val_axis.as_ref().unwrap();
        for color in [
            &model.cat_axis_line_color,
            &model.val_axis_line_color,
            &second.line_color,
        ] {
            assert_eq!(color.as_deref(), Some("000000"));
        }
        assert_eq!(second.minor_tick_mark, model.val_axis_minor_tick_mark);
        assert_eq!(second.line_width_emu, model.val_axis_line_width_emu);
        for (color, width, dash) in [
            (
                &model.cat_axis_gridline_color,
                model.cat_axis_gridline_width_emu,
                &model.cat_axis_gridline_dash,
            ),
            (
                &model.val_axis_gridline_color,
                model.val_axis_gridline_width_emu,
                &model.val_axis_gridline_dash,
            ),
            (
                &second.major_gridline_color,
                second.major_gridline_width_emu,
                &second.major_gridline_dash,
            ),
            (
                &model.cat_axis_minor_gridline_color,
                model.cat_axis_minor_gridline_width_emu,
                &model.cat_axis_minor_gridline_dash,
            ),
            (
                &model.val_axis_minor_gridline_color,
                model.val_axis_minor_gridline_width_emu,
                &model.val_axis_minor_gridline_dash,
            ),
            (
                &second.minor_gridline_color,
                second.minor_gridline_width_emu,
                &second.minor_gridline_dash,
            ),
        ] {
            assert_eq!(color.as_deref(), Some("CCCCCC"));
            assert!(width.is_some());
            assert_eq!(dash.as_deref(), Some("dash"));
        }
    }

    #[test]
    fn scatter_and_bubble_coordinates_are_numbers_and_domains_are_inherited() {
        // The x cells display as "1,000" and "50%"; the chart's cache holds
        // those texts for the source range.
        let local = concat!(
            r##"<table:table table:name="local-table"><table:table-rows>"##,
            r##"<table:table-row><table:table-cell office:value-type="string"><text:p>1,000</text:p><draw:g><svg:desc>Sheet1.X2:Sheet1.X3</svg:desc></draw:g></table:table-cell></table:table-row>"##,
            r##"<table:table-row><table:table-cell office:value-type="string"><text:p>50%</text:p></table:table-cell></table:table-row>"##,
            r##"</table:table-rows></table:table>"##
        );
        let scatter = format!(
            r##"<chart:chart chart:class="chart:scatter"><chart:plot-area><chart:series chart:values-cell-range-address="Sheet1.B2:Sheet1.B3"><chart:domain table:cell-range-address="Sheet1.X2:Sheet1.X3"/></chart:series><chart:series chart:values-cell-range-address="Sheet1.Y2:Sheet1.Y3"/></chart:plot-area>{local}</chart:chart>"##
        );
        let model = read_chart_document(&chart(&scatter, ""), None, Some(&Fixed))
            .unwrap()
            .unwrap();
        let x = Some(vec!["1000".to_string(), "0.5".to_string()]);
        assert_eq!(model.series[0].categories, x);
        // §11.13: the second series uses the first one's x values.
        assert_eq!(model.series[1].categories, x);
        assert_eq!(model.series[1].values, [Some(3.0), Some(4.0)]);
        // A bubble series' first domain is y, its second x; a later series
        // with only its y domain keeps the x values.
        let bubble = format!(
            r##"<chart:chart chart:class="chart:bubble"><chart:plot-area><chart:series chart:values-cell-range-address="Sheet1.B2:Sheet1.B3"><chart:domain table:cell-range-address="Sheet1.Y2:Sheet1.Y3"/><chart:domain table:cell-range-address="Sheet1.X2:Sheet1.X3"/></chart:series><chart:series chart:values-cell-range-address="Sheet1.Y2:Sheet1.Y3"><chart:domain table:cell-range-address="Sheet1.B2:Sheet1.B3"/></chart:series><chart:series chart:values-cell-range-address="Sheet1.B2:Sheet1.B3"/></chart:plot-area>{local}</chart:chart>"##
        );
        let model = read_chart_document(&chart(&bubble, ""), None, Some(&Fixed))
            .unwrap()
            .unwrap();
        assert_eq!(model.vary_colors, Some(false));
        assert_eq!(model.series[0].values, [Some(3.0), Some(4.0)]);
        assert_eq!(
            model.series[0].bubble_sizes,
            Some(vec![Some(1.0), Some(2.0)])
        );
        assert_eq!(model.series[1].values, [Some(1.0), Some(2.0)]);
        assert_eq!(model.series[1].categories, x);
        assert_eq!(model.series[2].values, [Some(1.0), Some(2.0)]);
        assert_eq!(model.series[2].categories, x);
    }

    #[test]
    fn chart_repeat_counts_past_the_bound_reject() {
        let rows = r##"<table:table table:name="local-table"><table:table-rows><table:table-row table:number-rows-repeated="4294967296"><table:table-cell/></table:table-row></table:table-rows></table:table>"##;
        assert_eq!(
            read_chart_document(&chart(&line_series("local-table.A1", rows), ""), None, None).err(),
            Some(crate::error::resource("repeat count"))
        );
        let points = r##"<chart:chart chart:class="chart:bar"><chart:plot-area><chart:series><chart:data-point chart:repeated="18446744073709551616"/></chart:series></chart:plot-area></chart:chart>"##;
        assert_eq!(
            read_chart_document(&chart(points, ""), None, None).err(),
            Some(crate::error::resource("repeat count"))
        );
    }

    #[test]
    fn number_style_metadata_reaches_chart_axes_and_labels() {
        let number = r##"xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0""##;
        let styles = format!(
            concat!(
                r##"<number:number-style {number} style:name="N10" number:language="fr"><number:number number:decimal-places="0" number:min-integer-digits="1" number:display-factor="10"/></number:number-style>"##,
                r##"<number:number-style {number} style:name="GK" number:language="de" number:country="DE"><number:number number:display-factor="1000"/></number:number-style>"##,
                r##"<style:style style:name="ay" style:family="chart" style:data-style-name="N10"><style:chart-properties chart:link-data-style-to-source="false"/></style:style>"##,
                r##"<style:style style:name="s1" style:family="chart" style:data-style-name="GK"><style:chart-properties chart:data-label-number="value" chart:link-data-style-to-source="false"/></style:style>"##,
            ),
            number = number
        );
        let body = format!(
            r##"<chart:chart chart:class="chart:bar"><chart:plot-area><chart:axis chart:dimension="x" chart:name="primary-x"><chart:categories table:cell-range-address="local-table.A2:.A3"/></chart:axis><chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="ay"/><chart:series chart:style-name="s1" chart:values-cell-range-address="local-table.B2:.B3"/></chart:plot-area>{LOCAL}</chart:chart>"##
        );
        let model = read_chart_document(&chart(&body, &styles), None, None)
            .unwrap()
            .unwrap();
        // Any factor, not only powers of 1000, divides as in cells.
        assert_eq!(model.val_axis_format_code.as_deref(), Some("0"));
        assert_eq!(model.val_axis_format_divisors, Some(vec![10.0]));
        assert_eq!(model.val_axis_format_locales, [Some("fr".into())]);
        // A General code keeps its factor.
        let labels = model.series[0].series_data_labels.as_ref().unwrap();
        assert_eq!(labels.format_code.as_deref(), Some("General"));
        assert_eq!(labels.format_divisors, Some(vec![1000.0]));
        assert_eq!(labels.format_locales, [Some("de-DE".into())]);
    }
}
