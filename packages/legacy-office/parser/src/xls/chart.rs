//! BIFF8 charts -> the shared chart model, without generating SpreadsheetML.
//! MS-XLS 2.1.7.20.1 (chart sheet substream), 2.1.7.20.6 (charts embedded
//! after their Obj record), 2.2.3 (chart concepts) and 2.4.258
//! (ShapePropsStream). Series content is read from the chart data cache
//! (2.2.3.2), the same authoritative source the XLSX path renders.
mod checksum;
mod project;
mod reader;
#[cfg(test)]
pub(super) mod tests;

use super::drawing_anchors::{self, CellCorner};
use super::{rich, styles, theme, u16_at, unsupported, CellValue, Record, SheetData};
use std::collections::BTreeMap;

pub(crate) use project::Palette;

/// Parse one chart substream (`records` from its BOF through its EOF).
/// `Ok(None)` means the chart has no drawable series.
pub(crate) fn parse(
    records: &[Record<'_>],
    palette: &Palette<'_>,
    references: &project::References<'_>,
    budget: &std::cell::Cell<usize>,
) -> Result<Option<ooxml_common::chart::ChartModel>, String> {
    let raw = reader::read(records, budget)?;
    project::project_bounded(&raw, palette, references, budget)
}

const MAX_REFERENCED_CELLS: usize = 32_000;

/// Workbook-global reference resolution for chart series parts: EXTERNSHEET
/// XTI entries (MS-XLS 2.4.105/2.5.172) that point at the workbook's own
/// SupBook (2.4.271, cch 0x0401) and single-sheet tab ranges.
struct Cells<'a> {
    /// XTI index -> projected worksheet index.
    sheets_by_xti: Vec<Option<usize>>,
    sheets: &'a [(String, SheetData)],
    shared: &'a [rich::Text],
    budget: &'a std::cell::Cell<usize>,
    budget_exceeded: std::cell::Cell<bool>,
}

impl<'a> Cells<'a> {
    fn new(
        records: &[Record<'_>],
        tab_sheets: &BTreeMap<usize, usize>,
        sheets: &'a [(String, SheetData)],
        shared: &'a [rich::Text],
        budget: &'a std::cell::Cell<usize>,
    ) -> Self {
        let mut supbooks = Vec::new();
        let mut sheets_by_xti = Vec::new();
        for record in records.iter().take_while(|r| r.kind != super::EOF) {
            match record.kind {
                0x01ae => supbooks.push(u16_at(record.data, 2).is_ok_and(|cch| cch == 0x0401)),
                0x0017 => {
                    let count = u16_at(record.data, 0).map_or(0, usize::from);
                    for index in 0..count {
                        let at = 2 + index * 6;
                        let entry = (
                            u16_at(record.data, at),
                            u16_at(record.data, at + 2),
                            u16_at(record.data, at + 4),
                        );
                        sheets_by_xti.push(match entry {
                            (Ok(book), Ok(first), Ok(last)) if first == last => supbooks
                                .get(usize::from(book))
                                .copied()
                                .unwrap_or(false)
                                .then(|| tab_sheets.get(&usize::from(first)).copied())
                                .flatten(),
                            _ => None,
                        });
                    }
                }
                _ => {}
            }
        }
        Self {
            sheets_by_xti,
            sheets,
            shared,
            budget,
            budget_exceeded: std::cell::Cell::new(false),
        }
    }

    fn cell(&self, sheet: usize, row: u16, column: u16) -> Option<reader::Cached> {
        match self.sheets[sheet].1.rows.get(&row)?.get(&column)? {
            CellValue::Number(number) => Some(reader::Cached::Number(*number)),
            CellValue::Text(text) => self.copy_text(text),
            CellValue::SharedString(index) => self.copy_text(&self.shared.get(*index)?.text),
            _ => None,
        }
    }

    fn copy_text(&self, text: &str) -> Option<reader::Cached> {
        // Count every reference before expanding one SST string into many
        // categories, including repeats across charts in this workbook.
        let Some(left) = self
            .budget
            .get()
            .checked_sub(text.len() + std::mem::size_of::<reader::Cached>())
        else {
            self.budget_exceeded.set(true);
            return None;
        };
        self.budget.set(left);
        Some(reader::Cached::Text(text.to_owned()))
    }

    /// ChartParsedFormula (2.5.49) limited to 3-D cell references, areas and
    /// their unions (ptgRef3d 2.5.198.85, ptgArea3d 2.5.198.28, ptgUnion,
    /// ptgParen). Any other token leaves the part unresolved.
    fn resolve(&self, rgce: &[u8]) -> Result<Option<Vec<Option<reader::Cached>>>, String> {
        let result = self.resolve_optional(rgce);
        if self.budget_exceeded.get() {
            return Err(crate::rejection::resource(
                "XLS chart reference retention budget exceeded",
            ));
        }
        Ok(result)
    }

    /// The XF index of the first cell of a reference `resolve` reads. A cell
    /// without a record counts as XF 0: Excel then draws the value axis as
    /// General (control `xls-stored-format`, cases 3a and 3b), not in the
    /// stored ifmt. A format of the row or column is not looked up; what Excel
    /// makes of one for a value axis was not observed.
    fn first_cell_xf(&self, rgce: &[u8]) -> Option<u16> {
        let (xti, rows, columns, _) = reference_token(rgce)?;
        let sheet = (*self.sheets_by_xti.get(usize::from(xti))?)?;
        let styles = &self.sheets[sheet].1.cell_styles;
        Some(styles.get(&(rows.0, columns.0)).copied().unwrap_or(0))
    }

    /// Whether the sheet of a reference hides a row, or else a column.
    fn hides(&self, rgce: &[u8], row: bool, index: u16) -> bool {
        let sheet = reference_token(rgce)
            .and_then(|(xti, ..)| *self.sheets_by_xti.get(usize::from(xti))?);
        sheet.is_some_and(|sheet| {
            let geometry = &self.sheets[sheet].1.geometry;
            if row {
                geometry.hides_row(index)
            } else {
                geometry.hides_column(index)
            }
        })
    }

    /// The number and XF index of up to `limit` cells of a reference, in the
    /// order in which `resolve` reads them; `None` for any other cell.
    fn number_xfs(&self, rgce: &[u8], limit: usize) -> Vec<Option<(f64, u16)>> {
        let mut output = Vec::new();
        let mut at = 0usize;
        while at < rgce.len() {
            if matches!(rgce[at], 0x10 | 0x15) {
                at += 1;
                continue;
            }
            let Some((xti, rows, columns, size)) = reference_token(&rgce[at..]) else {
                break;
            };
            let Some(&Some(sheet)) = self.sheets_by_xti.get(usize::from(xti)) else {
                break;
            };
            if rows.0 > rows.1 || columns.0 > columns.1 {
                break;
            }
            let SheetData {
                rows: cells,
                cell_styles,
                ..
            } = &self.sheets[sheet].1;
            for row in rows.0..=rows.1 {
                for column in columns.0..=columns.1 {
                    if output.len() >= limit {
                        return output;
                    }
                    let value = cells.get(&row).and_then(|cells| cells.get(&column));
                    let xf = cell_styles.get(&(row, column));
                    output.push(match (value, xf) {
                        (Some(CellValue::Number(number)), Some(&xf)) => Some((*number, xf)),
                        _ => None,
                    });
                }
            }
            at += size;
        }
        output
    }

    fn resolve_optional(&self, rgce: &[u8]) -> Option<Vec<Option<reader::Cached>>> {
        let mut output = Vec::new();
        let mut at = 0usize;
        while at < rgce.len() {
            if matches!(rgce[at], 0x10 | 0x15) {
                at += 1;
                continue;
            }
            let (xti, rows, columns, size) = reference_token(&rgce[at..])?;
            let sheet = (*self.sheets_by_xti.get(usize::from(xti))?)?;
            if rows.0 > rows.1 || columns.0 > columns.1 {
                return None;
            }
            for row in rows.0..=rows.1 {
                for column in columns.0..=columns.1 {
                    if output.len() >= MAX_REFERENCED_CELLS {
                        // Resource policy must not turn authored references into
                        // an unresolved formula and hence empty/generated data.
                        self.budget_exceeded.set(true);
                        return None;
                    }
                    let left = self
                        .budget
                        .get()
                        .checked_sub(std::mem::size_of::<Option<reader::Cached>>());
                    let Some(left) = left else {
                        self.budget_exceeded.set(true);
                        return None;
                    };
                    self.budget.set(left);
                    let cell = self.cell(sheet, row, column);
                    if self.budget_exceeded.get() {
                        return None;
                    }
                    output.push(cell);
                }
            }
            at += size;
        }
        Some(output)
    }
}

type Span = (u16, u16);

/// The leading ptgRef3d or ptgArea3d of a chart formula: XTI index, rows,
/// columns and token size.
fn reference_token(rgce: &[u8]) -> Option<(u16, Span, Span, usize)> {
    let word = |at| u16_at(rgce, at).ok();
    match rgce.first()? {
        0x3a | 0x5a | 0x7a => {
            let (row, column) = (word(3)?, word(5)? & 0x3fff);
            Some((word(1)?, (row, row), (column, column), 7))
        }
        0x3b | 0x5b | 0x7b => Some((
            word(1)?,
            (word(3)?, word(5)?),
            (word(7)? & 0x3fff, word(9)? & 0x3fff),
            11,
        )),
        _ => None,
    }
}

/// One reference for each level of a category range of several columns, or of
/// several rows where the values stand in a row; the outermost level comes
/// first. With them the cells of the first `limit` points in each: the rows, or
/// else the columns, that `hides` names have no point. `None` for a range of
/// one level, and for one with too many cells to read before the last point.
fn level_references(
    categories: &[u8],
    values: Option<&[u8]>,
    points: usize,
    limit: usize,
    hides: impl Fn(bool, u16) -> bool,
) -> Option<(Vec<Vec<u8>>, Vec<usize>)> {
    let (_, rows, columns, size) = reference_token(categories)?;
    if size != categories.len() || rows.0 >= rows.1 || columns.0 >= columns.1 {
        return None;
    }
    let extent = |(first, last): Span| usize::from(last - first) + 1;
    let in_rows = match values.and_then(reference_token) {
        Some((_, rows, columns, _)) if rows.0 < rows.1 || columns.0 < columns.1 => rows.0 == rows.1,
        _ => extent(columns) == points && extent(rows) != points,
    };
    let (levels, at) = if in_rows { (rows, 3) } else { (columns, 7) };
    let along = if in_rows { columns } else { rows };
    let cells: Vec<usize> = (along.0..=along.1)
        .filter(|&index| !hides(!in_rows, index))
        .map(|index| usize::from(index - along.0))
        .take(limit)
        .collect();
    let last = *cells.last()?;
    if last >= MAX_REFERENCED_CELLS {
        return None;
    }
    let one = |level: u16| {
        let mut reference = categories.to_vec();
        if !in_rows {
            // A range may go on to the end of the sheet.
            reference[5..7].copy_from_slice(&(rows.0 + last as u16).to_le_bytes());
        }
        for at in [at, at + 2] {
            // The upper bits of a column say that it is relative.
            let flags = if in_rows { 0 } else { reference[at + 1] & 0xc0 };
            reference[at..at + 2].copy_from_slice(&level.to_le_bytes());
            reference[at + 1] |= flags;
        }
        reference
    };
    Some(((levels.0..=levels.1).map(one).collect(), cells))
}

struct PreparedChart {
    from: CellCorner,
    to: CellCorner,
    order: u64,
    model: ooxml_common::chart::ChartModel,
}

/// The palette and cell references every chart of the workbook resolves
/// through.
fn with_context<R>(
    records: &[Record<'_>],
    tabs: &[usize],
    styles: &styles::Styles<'_>,
    sheets: &[(String, SheetData)],
    shared: &[rich::Text],
    budget: &std::cell::Cell<usize>,
    body: impl FnOnce(&Palette<'_>, &project::References<'_>) -> R,
) -> Result<R, String> {
    let sheet_ids: BTreeMap<_, _> = tabs.iter().enumerate().map(|(i, &tab)| (tab, i)).collect();
    let cells = Cells::new(records, &sheet_ids, sheets, shared, budget);
    let references = |rgce: &[u8]| cells.resolve(rgce);
    let theme = theme::Colors::parse(records)?;
    let color = |icv: u16| styles.chart_color(icv);
    let global_font = |index: u16| styles.global_font(index);
    let decode_font = |data: &[u8]| styles.chart_font(data);
    let format_record = |ifmt: u16| styles.format_code(ifmt);
    let source_format = |rgce: &[u8]| {
        let xf = cells.first_cell_xf(rgce)?;
        Some(styles.cell_number_format(xf).unwrap_or(0))
    };
    let point_formats = |rgce: &[u8], limit: usize| {
        let format = |(number, xf)| (number, styles.cell_number_format(xf).unwrap_or(0));
        let points = cells.number_xfs(rgce, limit).into_iter();
        points.map(|point| point.map(format)).collect()
    };
    let hides = |rgce: &[u8], row: bool, index: u16| cells.hides(rgce, row, index);
    let palette = Palette {
        date1904: records
            .iter()
            .any(|r| r.kind == 0x0022 && r.data.starts_with(&[1, 0])),
        hides: &hides,
        format_record: &format_record,
        source_format: &source_format,
        point_formats: &point_formats,
        global_font: &global_font,
        decode_font: &decode_font,
        global_font_count: styles.font_count(),
        icv: &color,
        theme: std::array::from_fn(|index| {
            theme
                .argb(index as u32)
                .map(|[_, r, g, b]| format!("{r:02X}{g:02X}{b:02X}"))
        }),
    };
    let result = body(&palette, &references);
    if cells.budget_exceeded.get() {
        return Err(crate::rejection::resource(
            "XLS chart reference retention budget exceeded",
        ));
    }
    Ok(result)
}

/// A chart substream's model on the heap. A chart model is tens of
/// kilobytes, so the values the projection moves it through stay in this
/// frame instead of accumulating in a caller that reads several charts.
#[inline(never)]
fn drawable(
    records: &[Record<'_>],
    palette: &Palette<'_>,
    references: &project::References<'_>,
    budget: &std::cell::Cell<usize>,
) -> Result<Box<ooxml_common::chart::ChartModel>, String> {
    match parse(records, palette, references, budget)? {
        Some(model) => Ok(Box::new(model)),
        None => Err(unsupported(
            "BIFF chart without drawable series is not projected",
        )),
    }
}

/// A chart sheet's chart (MS-XLS 2.1.7.20.1 chart sheet substream) and the
/// chart area rectangle from its Chart record (2.4.39: x, y, dx, dy as
/// FixedPoint points), in EMU.
pub(crate) struct ChartSheet {
    pub model: Box<ooxml_common::chart::ChartModel>,
    pub x_emu: i64,
    pub y_emu: i64,
    pub width_emu: i64,
    pub height_emu: i64,
    /// Charts embedded in the chart sheet (chart objects drawn over its
    /// chart), in document order.
    pub embedded: Vec<EmbeddedChart>,
}

/// A chart object of a chart sheet with its rectangle in the sheet's EMU
/// space (MS-XLS 2.5.191 OfficeArtClientAnchorChart, in 1/4000 of the chart
/// area the Chart record states).
pub(crate) struct EmbeddedChart {
    pub model: Box<ooxml_common::chart::ChartModel>,
    pub x_emu: i64,
    pub y_emu: i64,
    pub width_emu: i64,
    pub height_emu: i64,
}

/// Parse the chart sheet whose BOF (dt 0x0020) is `records[start]`.
pub(super) fn chart_sheet(
    records: &[Record<'_>],
    start: usize,
    tabs: &[usize],
    styles: &styles::Styles<'_>,
    sheets: &[(String, SheetData)],
    shared: &[rich::Text],
    budget: &std::cell::Cell<usize>,
) -> Result<ChartSheet, String> {
    let bof = records
        .get(start)
        .ok_or_else(|| unsupported("XLS chart sheet outside the record stream"))?;
    if bof.kind != super::BOF || u16_at(bof.data, 2)? != 0x0020 {
        return Err(unsupported(
            "XLS chart sheet does not start with a chart BOF",
        ));
    }
    let mut depth = 0usize;
    let mut end = None;
    let mut area = None;
    for (index, record) in records.iter().enumerate().skip(start) {
        match record.kind {
            super::BOF => depth += 1,
            super::EOF => {
                depth -= 1;
                if depth == 0 {
                    end = Some(index);
                    break;
                }
            }
            // The chart sheet's own Chart record (not one of a nested
            // substream).
            0x1002 if depth == 1 && area.is_none() => {
                let value = |at| {
                    super::u32_at(record.data, at).map(|v| i64::from(v as i32) * 12_700 / 65_536)
                };
                area = Some((value(0)?, value(4)?, value(8)?, value(12)?));
            }
            _ => {}
        }
    }
    let end = end.ok_or_else(|| unsupported("XLS chart sheet lacks its EOF"))?;
    let (x_emu, y_emu, width_emu, height_emu) =
        area.ok_or_else(|| unsupported("XLS chart sheet lacks its Chart record"))?;
    if width_emu <= 0 || height_emu <= 0 {
        return Err(unsupported("empty XLS chart sheet chart area"));
    }
    // A chart object placed on the chart sheet is an Obj followed by its own
    // chart substream (MS-XLS 2.1.7.20.1: OBJECTS inside the chart sheet
    // substream). The sheet's own chart is the records outside those
    // substreams; each embedded chart is drawn over it at its anchor.
    let substream = &records[start..=end];
    let objects = drawing_anchors::chart_sheet_charts(substream, start)?;
    let mut own = Vec::new();
    let mut depth = 0usize;
    let mut nested = 0usize;
    for record in substream {
        if record.kind == super::BOF {
            depth += 1;
            nested += usize::from(depth == 2);
        }
        if depth == 1 {
            own.push(*record);
        }
        if record.kind == super::EOF {
            depth -= 1;
        }
    }
    if nested != objects.len() {
        return Err(crate::rejection::corrupt(
            "nested BIFF substream inside a chart",
        ));
    }
    let (model, embedded) = with_context(
        records,
        tabs,
        styles,
        sheets,
        shared,
        budget,
        |palette, references| {
            let model = drawable(&own, palette, references, budget)?;
            let mut embedded = Vec::with_capacity(objects.len());
            for &([left, top, right, bottom], (first, last), hidden) in &objects {
                let chart = records
                    .get(first..=last)
                    .ok_or_else(|| unsupported("BIFF chart substream out of range"))?;
                let model = drawable(chart, palette, references, budget)?;
                // MS-ODRAW 2.3.4.44 fHidden: the object is read like any
                // other and not displayed.
                if hidden {
                    continue;
                }
                if right <= left || bottom <= top {
                    return Err(crate::rejection::corrupt("empty BIFF chart object anchor"));
                }
                // Widened before any arithmetic: the anchor is four i32.
                let scale = |value: i64, extent: i64| value.saturating_mul(extent) / 4000;
                let (left, top, right, bottom) = (
                    i64::from(left),
                    i64::from(top),
                    i64::from(right),
                    i64::from(bottom),
                );
                embedded.push(EmbeddedChart {
                    model,
                    x_emu: x_emu.saturating_add(scale(left, width_emu)),
                    y_emu: y_emu.saturating_add(scale(top, height_emu)),
                    width_emu: scale(right - left, width_emu),
                    height_emu: scale(bottom - top, height_emu),
                });
            }
            Ok::<_, String>((model, embedded))
        },
    )??;
    Ok(ChartSheet {
        model,
        x_emu,
        y_emu,
        width_emu,
        height_emu,
        embedded,
    })
}

/// Embedded worksheet charts, parsed once and anchored after the Normal-font
/// maximum digit width is measured (column widths depend on it).
#[derive(Default)]
pub(super) struct Charts {
    sheets: BTreeMap<usize, Vec<PreparedChart>>,
}

impl Charts {
    pub(super) fn prepare(
        records: &[Record<'_>],
        tabs: &[usize],
        styles: &styles::Styles<'_>,
        sheets: &[(String, SheetData)],
        shared: &[rich::Text],
        budget: &std::cell::Cell<usize>,
    ) -> Result<Self, String> {
        let sheet_ids: BTreeMap<_, _> = tabs.iter().enumerate().map(|(i, &tab)| (tab, i)).collect();
        let anchors = drawing_anchors::projectable(records)?;
        // Theme bytes are owned by an actual projected chart. Unrelated,
        // unused theme payloads must not expand or reject a cell-only sheet.
        // Once chart-owned, malformed theme data propagates without fallback.
        if !anchors
            .iter()
            .any(|anchor| anchor.chart.is_some() && sheet_ids.contains_key(&anchor.sheet))
        {
            return Ok(Self::default());
        }
        with_context(
            records,
            tabs,
            styles,
            sheets,
            shared,
            budget,
            |palette, references| {
                Self::prepare_anchors(records, anchors, &sheet_ids, palette, references, budget)
            },
        )?
    }

    fn prepare_anchors(
        records: &[Record<'_>],
        anchors: Vec<drawing_anchors::DrawingAnchor>,
        sheet_ids: &BTreeMap<usize, usize>,
        palette: &Palette<'_>,
        references: &project::References<'_>,
        budget: &std::cell::Cell<usize>,
    ) -> Result<Self, String> {
        let mut charts = Self::default();
        for anchor in anchors {
            let (Some((start, end)), Some(&sheet)) = (anchor.chart, sheet_ids.get(&anchor.sheet))
            else {
                continue;
            };
            let substream = records
                .get(start..=end)
                .ok_or_else(|| unsupported("BIFF chart substream out of range"))?;
            // A chart without Series records projects as an authored empty
            // chart; series that exist but cannot be resolved are rejected.
            let model = parse(substream, palette, references, budget)?.ok_or_else(|| {
                unsupported("BIFF chart without drawable series is not projected")
            })?;
            charts.sheets.entry(sheet).or_default().push(PreparedChart {
                from: anchor.from,
                to: anchor.to,
                order: anchor.order,
                model,
            });
        }
        Ok(charts)
    }

    pub(super) fn is_empty(&self) -> bool {
        self.sheets.is_empty()
    }

    /// Resolve MS-XLS 2.5.193 cell fractions to DrawingML cell offsets.
    pub(super) fn resolve(
        self,
        sheets: &[(String, SheetData)],
        mdw: f64,
        warnings: &mut Vec<String>,
    ) -> BTreeMap<usize, Vec<xlsx_model::ChartAnchor>> {
        let mut output = BTreeMap::new();
        let mut omitted = false;
        for (index, charts) in self.sheets {
            let sheet = &sheets[index].1;
            if !sheet.geometry.has_sheet_defaults() || sheet.views.displays_formulas() {
                omitted = true;
                continue;
            }
            let max_row = charts
                .iter()
                .map(|c| c.from.row.max(c.to.row))
                .max()
                .unwrap_or(0);
            let max_col = charts
                .iter()
                .map(|c| c.from.column.max(c.to.column))
                .max()
                .unwrap_or(0);
            let columns = super::pictures::prefix(max_col, |c| sheet.geometry.column_emu(c, mdw));
            let rows = super::pictures::prefix(max_row, |r| sheet.geometry.row_emu(r));
            let locate = |corner: CellCorner| -> Option<(u32, i64, u32, i64)> {
                let column = usize::from(corner.column);
                let row = usize::from(corner.row);
                let x = columns[column]?;
                let y = rows[row]?;
                let dx = (columns[column + 1]? - x) * f64::from(corner.dx) / 1024.0;
                let dy = (rows[row + 1]? - y) * f64::from(corner.dy) / 256.0;
                Some((
                    u32::from(corner.column),
                    dx.round() as i64,
                    u32::from(corner.row),
                    dy.round() as i64,
                ))
            };
            let mut anchors = Vec::new();
            for chart in charts {
                let (Some(from), Some(to)) = (locate(chart.from), locate(chart.to)) else {
                    omitted = true;
                    continue;
                };
                anchors.push(xlsx_model::ChartAnchor {
                    // OfficeArt document order, shared with pictures and shapes.
                    z_order: chart.order,
                    from_col: from.0,
                    from_col_off: from.1,
                    from_row: from.2,
                    from_row_off: from.3,
                    to_col: to.0,
                    to_col_off: to.1,
                    to_row: to.2,
                    to_row_off: to.3,
                    chart: chart.model,
                });
            }
            if !anchors.is_empty() {
                output.insert(index, anchors);
            }
        }
        if omitted {
            warnings.push("legacy-xls:unresolved-chart-geometry-omitted".into());
        }
        output
    }
}
