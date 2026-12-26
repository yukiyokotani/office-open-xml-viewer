//! Tables (ODF Part 3 §9.1; table, column, row and cell properties
//! §17.15-§17.18), measured against LibreOffice 26.8 PDF export.
//!
//! A table maps to a fixed-layout DOCX table with the authored column grid.
//! LibreOffice collapses borders: each cell edge is drawn once, centred on
//! the column edge, a cell's text starts at its edge plus its padding, and
//! the table's top and bottom borders lie inside the table. Spanned cells
//! (`table:number-columns-spanned`, `-rows-spanned`) become DOCX grid spans
//! and vertical merges; covered cells (§9.1.5) are the merged positions.

use super::*;
use docx_model::{
    BorderSpec, CellBorders, DocTableCell, DocTableRow, TableBorders,
    TableCellLayoutAcquisitionWire, TableGridAcquisitionWire, TableGridColumnAcquisitionWire,
    TableLayoutAcquisitionWire, TableLayoutKindAcquisitionWire, TableMarginAcquisitionWire,
    TableWidthAcquisitionWire,
};

/// Implementation bounds on one table's grid.
const MAX_COLUMNS: usize = 1024;
const MAX_ROWS: usize = 100_000;

/// LibreOffice's fit of absolute column widths `a` (twips) to a left-aligned
/// table `total` twips wide (`SwXMLTableContext::MakeTable_`, LibreOffice
/// 26.8): a shortfall is shared in proportion to the widths; an excess
/// gives every column MINLAY (23) and shares the rest in proportion to the
/// full widths; the last column takes what remains.
pub(super) fn redistribute(a: &[i64], total: i64) -> Vec<i64> {
    // Computed in i128 and saturated back: authored widths and indents are
    // unbounded lengths, so the products can pass i64.
    const MINLAY: i128 = 23;
    let clamp = |v: i128| v.clamp(i128::from(i64::MIN), i128::from(i64::MAX)) as i64;
    let wide: Vec<i128> = a.iter().map(|v| i128::from(*v)).collect();
    let total = i128::from(total);
    let sum: i128 = wide.iter().sum::<i128>().max(1);
    let (base, spare): (Vec<i128>, i128) = if sum < total {
        (wide.clone(), total - sum)
    } else {
        (vec![MINLAY; a.len()], total - MINLAY * a.len() as i128)
    };
    let mut out = base.clone();
    let mut last = base[a.len() - 1] + spare;
    for i in 0..a.len() - 1 {
        let extra = wide[i] * spare / sum;
        out[i] += extra;
        last -= extra;
    }
    out[a.len() - 1] = last;
    out.into_iter().map(clamp).collect()
}

fn twips(points: f64) -> String {
    ((points * 20.0).round() as i64).to_string()
}

fn dxa(points: f64) -> TableWidthAcquisitionWire {
    TableWidthAcquisitionWire {
        kind: Some("dxa".into()),
        value: Some(twips(points)),
    }
}

/// A cell border (§20.183) in DOCX terms. LibreOffice holds border widths in
/// whole twips, rounded half up (measured: 0.02 pt draws nothing). An ODF
/// width is the whole border; the model states one line of it
/// ([`border_band`]), so a double border keeps its sum as two equal lines and
/// a gap of the same width.
fn cell_border(value: &str, line_width: Option<&str>) -> Option<BorderSpec> {
    let spec = parse_border(value, line_width)?;
    let twips = (spec.width * 20.0 + 0.5).floor();
    if twips <= 0.0 {
        return None;
    }
    Some(BorderSpec {
        width: twips / 20.0 / if spec.style == "double" { 3.0 } else { 1.0 },
        color: spec.color,
        style: spec.style.to_string(),
    })
}

/// The room a table border takes, all its lines and gaps
/// (`word-table-compound-border-band` in the DOCX layout).
fn border_band(border: &BorderSpec) -> f64 {
    border.width * if border.style == "double" { 3.0 } else { 1.0 }
}

/// A grid column (§9.1.6): its authored width or share and its default cell
/// style (§19.619).
#[derive(Clone, Copy, Default)]
struct Column<'a> {
    absolute: Option<f64>,
    share: Option<f64>,
    default_cell_style: Option<&'a str>,
}

/// A `table:table-row` and its `table:number-rows-repeated` count.
struct RowRun<'a> {
    node: roxmltree::Node<'a, 'a>,
    header: bool,
    repeat: usize,
}

/// A spanned cell still covering later rows.
#[derive(Clone)]
struct VerticalSpan {
    remaining: u32,
    columns: u32,
    borders: CellBorders,
    background: Option<String>,
    width: f64,
}

impl<'a> Reader<'a> {
    /// One property group of a table-family style, following its parents
    /// (§16.2).
    fn table_group(
        &mut self,
        family: Family,
        name: Option<&str>,
        group: Group,
    ) -> Result<Cascade<'a>, String> {
        let mut chain = self.table_chain(family, &[name])?;
        if let Some(default) = self.sheet.default_style(family) {
            chain.push(default);
        }
        Cascade::build(chain, group)
    }

    /// The §16.2 search order of table-family styles, without the family's
    /// default style: each named style's chain in turn (for a cell: its own
    /// style, its row's default cell style, then its column's, §19.619).
    fn table_chain(
        &mut self,
        family: Family,
        names: &[Option<&str>],
    ) -> Result<Vec<StyleRef<'a>>, String> {
        let mut chain: Vec<StyleRef<'a>> = Vec::new();
        for name in names.iter().flatten() {
            if let Some(style) = self.find_style(family, name) {
                chain.extend(self.style_chain(style)?.iter().copied());
                if chain.len() > MAX_SEARCH_ORDER {
                    return Err(resource("style search order"));
                }
            }
        }
        Ok(chain)
    }

    /// A `table:table` (§9.1.2).
    pub(super) fn table(&mut self, node: roxmltree::Node<'a, 'a>) -> Result<(), String> {
        self.enter()?;
        let result = self.table_inner(node);
        self.leave();
        result
    }

    fn table_inner(&mut self, node: roxmltree::Node<'a, 'a>) -> Result<(), String> {
        let properties = self.table_group(
            Family::Table,
            node.attribute((NS_TABLE, "style-name")),
            "table-properties",
        )?;
        let get = |ns: &str, name: &str| properties.get(ns, name);
        let length = |ns: &str, name: &str| get(ns, name).and_then(|v| length_pt(v).ok());
        let text_width = self.text_width - self.section_indent.0 - self.section_indent.1;
        let margin_left = length(NS_FO, "margin-left").unwrap_or(0.0);
        let margin_right = length(NS_FO, "margin-right").unwrap_or(0.0);
        let top = length(NS_FO, "margin-top").unwrap_or(0.0);
        let bottom = length(NS_FO, "margin-bottom").unwrap_or(0.0);
        // §20.234 table:align: "margins" fills the area between the margins.
        let align = get(NS_TABLE, "align").unwrap_or("margins");
        let authored_width = length(NS_STYLE, "width");
        let relative = get(NS_STYLE, "rel-width").and_then(|v| percent(v).ok());
        let table_width = match align {
            "margins" => text_width - margin_left - margin_right,
            _ => match (relative, authored_width) {
                (Some(r), _) => r * text_width,
                (None, Some(w)) => w,
                (None, None) => text_width - margin_left - margin_right,
            },
        }
        .max(1.0);
        let jc = match align {
            "center" => "center",
            "right" => "right",
            _ => "left",
        };
        let table_background = get(NS_FO, "background-color")
            .filter(|v| *v != "transparent")
            .and_then(|v| hex_color(v).ok());

        // Columns (§9.1.6), possibly grouped (§9.1.10-§9.1.12), and rows
        // (§9.1.3), possibly grouped or repeated as headers.
        let mut columns: Vec<Column<'a>> = Vec::new();
        let mut rows: Vec<RowRun<'a>> = Vec::new();
        let mut row_count = 0usize;
        self.collect_table(node, &mut columns, &mut rows, &mut row_count, false)?;
        if rows.is_empty() {
            return Ok(());
        }
        // Rows may hold more cells than the declared columns: the grid is
        // as wide as the widest row, within the column bound.
        // A cell's column span counts too (its covered cells may be left
        // out), so no span is ever cut at the grid's edge.
        let mut needed = 0usize;
        for run in &rows {
            let mut width = 0usize;
            let mut extent = 0usize;
            for cell in run.node.kids().filter(|n| is_cell(*n)) {
                budget::tick(1)?;
                width += cell_repeat(cell)?;
                if xml::is(cell, NS_TABLE, "table-cell") {
                    extent = extent.max(width - 1 + column_span(cell)?);
                }
                if width.max(extent) > MAX_COLUMNS {
                    return Err(resource("table column"));
                }
            }
            needed = needed.max(width).max(extent);
        }
        while columns.len() < needed {
            budget::tick(1)?;
            columns.push(Column::default());
        }
        if columns.is_empty() {
            return Ok(());
        }
        let col_widths = column_widths(&columns, table_width, jc);
        let total: f64 = col_widths.iter().sum();
        let table_width = if total > 0.0 { total } else { table_width };

        let mut vertical: Vec<Option<VerticalSpan>> = vec![None; col_widths.len()];
        let mut doc_rows = Vec::new();
        // A repeated row is built once per repetition (each copy owns its
        // notes, bookmarks and occurrence ids); the repetitions stream from
        // the row element, never expanded ahead of construction.
        for run in rows {
            // The row's cell elements, found once for all its repetitions
            // (other children are never visited again).
            let mut cells: Vec<roxmltree::Node<'a, 'a>> = Vec::new();
            for cell in run.node.kids().filter(|n| is_cell(*n)) {
                budget::tick(1)?;
                cells.push(cell);
            }
            let row_bytes = if run.repeat > 1 {
                source_bytes(run.node)?
            } else {
                0
            };
            for repetition in 0..run.repeat {
                // Every pass after the first reads the row's source again.
                if repetition > 0 {
                    rescan(row_bytes)?;
                }
                self.table_row(
                    run.node,
                    &cells,
                    run.header,
                    &col_widths,
                    &columns,
                    &mut vertical,
                    table_background.as_deref(),
                    &mut doc_rows,
                )?;
            }
        }
        self.finish_table(
            node,
            doc_rows,
            col_widths,
            table_width,
            row_count,
            jc,
            margin_left,
            (top, bottom),
            &properties,
        )
    }

    /// One table row (§9.1.3): its cells streamed from the row element, a
    /// step for each built cell, and none read past the table's last
    /// column.
    #[allow(clippy::too_many_arguments)]
    fn table_row(
        &mut self,
        row: roxmltree::Node<'a, 'a>,
        cell_nodes: &[roxmltree::Node<'a, 'a>],
        header: bool,
        col_widths: &[f64],
        columns: &[Column<'a>],
        vertical: &mut [Option<VerticalSpan>],
        table_background: Option<&str>,
        doc_rows: &mut Vec<DocTableRow>,
    ) -> Result<(), String> {
        {
            let row_default = row.attribute((NS_TABLE, "default-cell-style-name"));
            let row_properties = self.table_group(
                Family::TableRow,
                row.attribute((NS_TABLE, "style-name")),
                "table-row-properties",
            )?;
            let row_get = |name: (&str, &str)| row_properties.get(name.0, name.1);
            let (row_height, rule) = match (
                row_get((NS_STYLE, "row-height")).and_then(|v| length_pt(v).ok()),
                row_get((NS_STYLE, "min-row-height")).and_then(|v| length_pt(v).ok()),
            ) {
                (Some(height), _) if height > 0.0 => (Some(height), "exact"),
                (_, Some(height)) if height > 0.0 => (Some(height), "atLeast"),
                _ => (None, "auto"),
            };
            let row_background = row_get((NS_FO, "background-color"))
                .filter(|v| *v != "transparent")
                .and_then(|v| hex_color(v).ok())
                .or_else(|| table_background.map(str::to_string));
            let cant_split = row_get((NS_FO, "keep-together")) == Some("always");
            let mut cells: Vec<DocTableCell> = Vec::new();
            let mut column = 0usize;
            let mut skip = 0u32;
            'cells: for &cell in cell_nodes {
                let covered = xml::is(cell, NS_TABLE, "covered-table-cell");
                let repeat = cell_repeat(cell)?;
                let cell_bytes = if repeat > 1 && !covered {
                    source_bytes(cell)?
                } else {
                    0
                };
                for repetition in 0..repeat {
                    if column >= col_widths.len() {
                        break 'cells;
                    }
                    // A repeated cell reads its source again.
                    budget::tick(1)?;
                    if repetition > 0 {
                        rescan(cell_bytes)?;
                    }
                    if covered {
                        if skip > 0 {
                            skip -= 1;
                            column += 1;
                            continue;
                        }
                        self.count_paragraph()?;
                        if let Some(span) = vertical[column].as_mut().filter(|s| s.remaining > 0) {
                            span.remaining -= 1;
                            let continuation = DocTableCell {
                                content: vec![CellElement::Paragraph(Box::default())],
                                col_span: span.columns,
                                v_merge: Some(false),
                                borders: span.borders.clone(),
                                background: span.background.clone(),
                                v_align: "top".into(),
                                width_pt: Some(span.width),
                                ..DocTableCell::default()
                            };
                            skip = span.columns - 1;
                            cells.push(continuation);
                            column += 1;
                            continue;
                        }
                        // A covered cell outside any span: an empty cell.
                        cells.push(DocTableCell {
                            content: vec![CellElement::Paragraph(Box::default())],
                            col_span: 1,
                            v_align: "top".into(),
                            width_pt: Some(col_widths[column]),
                            ..DocTableCell::default()
                        });
                        column += 1;
                        continue;
                    }
                    // Spans (§19.678, §19.679). A row span past the table's
                    // last row ends there, as the table does.
                    // (The grid holds every span: see `needed`.)
                    let span_columns = column_span(cell)?.min(col_widths.len() - column);
                    let span_rows = xml::bounded_count(
                        cell.attribute((NS_TABLE, "number-rows-spanned")),
                        MAX_ROWS as u64,
                        "table row",
                    )?
                    .map_or(1, |span| span as u32)
                    .max(1);
                    let width: f64 = col_widths[column..column + span_columns].iter().sum();
                    // §16.2 for a cell: its own style, then the row's default
                    // cell style, then the column's (§19.619).
                    let styles = [
                        cell.attribute((NS_TABLE, "style-name")),
                        row_default,
                        columns.get(column).and_then(|c| c.default_cell_style),
                    ];
                    let mut doc_cell =
                        self.table_cell(cell, &styles, width, row_background.as_deref())?;
                    doc_cell.col_span = span_columns as u32;
                    if span_rows > 1 {
                        doc_cell.v_merge = Some(true);
                        vertical[column] = Some(VerticalSpan {
                            remaining: span_rows - 1,
                            columns: span_columns as u32,
                            borders: doc_cell.borders.clone(),
                            background: doc_cell.background.clone(),
                            width,
                        });
                    } else {
                        vertical[column] = None;
                    }
                    skip = span_columns as u32 - 1;
                    cells.push(doc_cell);
                    column += 1;
                }
            }
            // Missing cells at the row's end.
            while column < col_widths.len() {
                budget::tick(1)?;
                if skip > 0 {
                    skip -= 1;
                    column += 1;
                    continue;
                }
                self.count_paragraph()?;
                cells.push(DocTableCell {
                    content: vec![CellElement::Paragraph(Box::default())],
                    col_span: 1,
                    v_align: "top".into(),
                    width_pt: Some(col_widths[column]),
                    ..DocTableCell::default()
                });
                column += 1;
            }
            budget::tick(1)?;
            doc_rows.push(DocTableRow {
                cells,
                row_height,
                row_height_rule: rule.into(),
                is_header: header,
                cant_split,
                // LibreOffice cuts rows at a page its own way (see the flag).
                cuts_in_place: true,
                ..DocTableRow::default()
            });
        }
        Ok(())
    }

    /// The built rows as a DOCX table block, with the table's page style.
    #[allow(clippy::too_many_arguments)]
    fn finish_table(
        &mut self,
        node: roxmltree::Node<'a, 'a>,
        mut doc_rows: Vec<DocTableRow>,
        col_widths: Vec<f64>,
        table_width: f64,
        row_count: usize,
        jc: &'static str,
        margin_left: f64,
        (top, bottom): (f64, f64),
        properties: &Cascade<'a>,
    ) -> Result<(), String> {
        let get = |ns: &str, name: &str| properties.get(ns, name);
        // Where a page break falls between two rows, LibreOffice draws their
        // shared edge again above the row continuing on the next page, and
        // below the row ending the page only where that row has a bottom
        // rule of its own (measured). The lower cell carries the wider rule,
        // as the DOCX layout repeats a row's top rule there; without a break
        // the layout draws the shared edge once at the wider width either
        // way.
        for index in 1..doc_rows.len() {
            budget::tick(1)?;
            let (above, below) = doc_rows.split_at_mut(index);
            if above[index - 1].cells.len() != below[0].cells.len() {
                continue;
            }
            for (upper, lower) in above[index - 1].cells.iter().zip(&mut below[0].cells) {
                let width = |side: &Option<BorderSpec>| side.as_ref().map_or(0.0, border_band);
                if width(&upper.borders.bottom) > width(&lower.borders.top) {
                    lower.borders.top = upper.borders.bottom.clone();
                }
            }
        }
        self.next_table += 1;
        let tbl_ind = match jc {
            "left" => Some(margin_left + self.section_indent.0),
            _ => None,
        };
        let table = DocTable {
            col_widths: col_widths.clone(),
            rows: doc_rows,
            borders: TableBorders::default(),
            jc: jc.into(),
            tbl_ind,
            layout: Some("fixed".into()),
            width_pt: Some(table_width),
            table_layout: self.table_acquisition(&col_widths, table_width, row_count),
            ..DocTable::default()
        };
        // A break before the document's first block moves nothing: the block
        // already starts a page (as LibreOffice lays it out).
        let break_before = get(NS_FO, "break-before") == Some("page")
            && self.story == Story::Body
            && self.has_body_content();
        let break_after = get(NS_FO, "break-after") == Some("page") && self.story == Story::Body;
        // A page style named on the table starts a page with it.
        if self.story == Story::Body {
            if let Some(master) = node
                .attribute((NS_TABLE, "style-name"))
                .and_then(|name| self.find_style(Family::Table, name))
                .and_then(|style| {
                    style
                        .style()
                        .attributes
                        .get(&(NS_STYLE.to_string(), "master-page-name".to_string()))
                })
                .filter(|name| !name.is_empty() && self.pages.has_master(name))
            {
                let page_start = page_start(properties)?;
                if self.has_body_content() {
                    let kind = self.pages.start_kind(master);
                    self.current_master = master.to_string();
                    self.start_section(page::SectionStart {
                        master: master.to_string(),
                        kind,
                        columns: self.pages.columns(master),
                        page_start,
                        block: 0,
                    })?;
                } else {
                    // The first block names the initial page style.
                    self.current_master = master.to_string();
                    if let Some(first) = self.sections.last_mut() {
                        first.master = master.to_string();
                        first.columns = self.pages.columns(master);
                        first.page_start = page_start;
                    }
                }
                self.apply_page_geometry();
            }
        }
        self.blocks.push(Block::Table(Box::new(TableBlock {
            table,
            top,
            bottom,
            page_break_before: break_before,
            page_break_after: break_after,
        })));
        Ok(())
    }

    /// A table of one cell holding `content`, `width` wide and at least
    /// `height` high, with the padding (top, left, bottom, right), border and
    /// fill of the frame it stands for.
    pub(super) fn frame_table(
        &mut self,
        content: Vec<BodyElement>,
        width: f64,
        height: f64,
        padding: [f64; 4],
        border: Option<BorderSpecOdf>,
        background: Option<String>,
    ) -> DocTable {
        self.next_table += 1;
        let side = border.map(|border| BorderSpec {
            width: border.width / if border.style == "double" { 3.0 } else { 1.0 },
            color: border.color,
            style: border.style.to_string(),
        });
        let [top, left, bottom, right] = padding;
        let cell = DocTableCell {
            content: self.finish_cell(content),
            col_span: 1,
            borders: CellBorders {
                top: side.clone(),
                left: side.clone(),
                bottom: side.clone(),
                right: side,
                ..CellBorders::default()
            },
            background,
            v_align: "top".into(),
            width_pt: Some(width),
            margin_top: Some(top),
            margin_left: Some(left),
            margin_bottom: Some(bottom),
            margin_right: Some(right),
            table_cell_layout: TableCellLayoutAcquisitionWire {
                preferred_width: Some(dxa(width)),
                margins: Some(TableMarginAcquisitionWire {
                    top: Some(dxa(top)),
                    left: Some(dxa(left)),
                    bottom: Some(dxa(bottom)),
                    right: Some(dxa(right)),
                    start: None,
                    end: None,
                }),
            },
            ..DocTableCell::default()
        };
        DocTable {
            col_widths: vec![width],
            rows: vec![DocTableRow {
                cells: vec![cell],
                row_height: (height > 0.0).then_some(height),
                row_height_rule: if height > 0.0 { "atLeast" } else { "auto" }.into(),
                cuts_in_place: true,
                ..DocTableRow::default()
            }],
            layout: Some("fixed".into()),
            width_pt: Some(width),
            table_layout: self.table_acquisition(&[width], width, 1),
            ..DocTable::default()
        }
    }

    /// The layout facts of the table numbered last.
    fn table_acquisition(
        &self,
        col_widths: &[f64],
        table_width: f64,
        row_count: usize,
    ) -> TableLayoutAcquisitionWire {
        TableLayoutAcquisitionWire {
            ordinary_flow: true,
            outer_edge_indent: true,
            logical_sequence_id: format!("odt/table/{}", self.next_table),
            logical_total_rows: row_count,
            grid: TableGridAcquisitionWire {
                authored: true,
                columns: col_widths
                    .iter()
                    .map(|w| TableGridColumnAcquisitionWire {
                        width: Some(twips(*w)),
                    })
                    .collect(),
                required_column_count: col_widths.len() as u32,
            },
            preferred_width: Some(dxa(table_width)),
            layout: Some(TableLayoutKindAcquisitionWire {
                kind: Some("fixed".into()),
            }),
            ..TableLayoutAcquisitionWire::default()
        }
    }

    /// Columns and rows of a table, flattening column and row groups. A
    /// repeated row is kept once with its count (`row_count` totals them
    /// against the row bound); nesting is bounded by the block depth.
    fn collect_table(
        &mut self,
        node: roxmltree::Node<'a, 'a>,
        columns: &mut Vec<Column<'a>>,
        rows: &mut Vec<RowRun<'a>>,
        row_count: &mut usize,
        header: bool,
    ) -> Result<(), String> {
        self.enter()?;
        let result = self.collect_table_inner(node, columns, rows, row_count, header);
        self.leave();
        result
    }

    fn collect_table_inner(
        &mut self,
        node: roxmltree::Node<'a, 'a>,
        columns: &mut Vec<Column<'a>>,
        rows: &mut Vec<RowRun<'a>>,
        row_count: &mut usize,
        header: bool,
    ) -> Result<(), String> {
        for child in node.kids().filter(|n| n.is_element()) {
            budget::tick(1)?;
            match (child.tag_name().namespace(), child.tag_name().name()) {
                (Some(NS_TABLE), "table-column") => {
                    let repeat = cell_repeat(child)?;
                    let properties = self.table_group(
                        Family::TableColumn,
                        child.attribute((NS_TABLE, "style-name")),
                        "table-column-properties",
                    )?;
                    let absolute = properties
                        .get(NS_STYLE, "column-width")
                        .and_then(|v| length_pt(v).ok());
                    let share = properties
                        .get(NS_STYLE, "rel-column-width")
                        .and_then(|v| v.trim_end_matches('*').parse::<f64>().ok())
                        .filter(|v| *v > 0.0);
                    if columns.len() + repeat > MAX_COLUMNS {
                        return Err(resource("table column"));
                    }
                    let column = Column {
                        absolute,
                        share,
                        default_cell_style: child.attribute((NS_TABLE, "default-cell-style-name")),
                    };
                    for _ in 0..repeat {
                        budget::tick(1)?;
                        columns.push(column);
                    }
                }
                (
                    Some(NS_TABLE),
                    "table-columns" | "table-header-columns" | "table-column-group",
                ) => self.collect_table(child, columns, rows, row_count, header)?,
                (Some(NS_TABLE), "table-header-rows") => {
                    self.collect_table(child, columns, rows, row_count, true)?
                }
                (Some(NS_TABLE), "table-rows" | "table-row-group") => {
                    self.collect_table(child, columns, rows, row_count, header)?
                }
                (Some(NS_TABLE), "table-row") => {
                    let repeat = xml::bounded_count(
                        child.attribute((NS_TABLE, "number-rows-repeated")),
                        MAX_ROWS as u64,
                        "table row",
                    )?
                    .map_or(1, |repeat| (repeat as usize).max(1));
                    *row_count += repeat;
                    if *row_count > MAX_ROWS {
                        return Err(resource("table row"));
                    }
                    rows.push(RowRun {
                        node: child,
                        header,
                        repeat,
                    });
                }
                _ => {}
            }
        }
        Ok(())
    }

    /// One `table:table-cell` (§9.1.4) and its content.
    fn table_cell(
        &mut self,
        node: roxmltree::Node<'a, 'a>,
        styles: &[Option<&str>],
        width: f64,
        row_background: Option<&str>,
    ) -> Result<DocTableCell, String> {
        // §16.2 for a cell: its own style, the row's default cell style,
        // the column's, then the family's default style. The cell's
        // paragraphs continue their own search in the first three.
        // (LibreOffice 26.8, measured: it applies the cell's own style to
        // its paragraphs, colour, size and alignment, but not the row's or
        // the column's default cell style; the specification's search is
        // followed.)
        let container = self.table_chain(Family::TableCell, styles)?;
        let mut chain = container.clone();
        if let Some(default) = self.sheet.default_style(Family::TableCell) {
            chain.push(default);
        }
        let properties = Cascade::build(chain, "table-cell-properties")?;
        let get = |ns: &str, name: &str| properties.get(ns, name);
        let padding_all = get(NS_FO, "padding").and_then(|v| length_pt(v).ok());
        let padding = |side: &str| {
            get(NS_FO, &format!("padding-{side}"))
                .and_then(|v| length_pt(v).ok())
                .or(padding_all)
                .unwrap_or(0.0)
                .max(0.0)
        };
        let margins = [
            padding("top"),
            padding("left"),
            padding("bottom"),
            padding("right"),
        ];
        let border_all = get(NS_FO, "border");
        let line_all = get(NS_STYLE, "border-line-width");
        let side = |name: &str| {
            get(NS_FO, &format!("border-{name}"))
                .or(border_all)
                .and_then(|value| {
                    cell_border(
                        value,
                        get(NS_STYLE, &format!("border-line-width-{name}")).or(line_all),
                    )
                })
        };
        let background = get(NS_FO, "background-color")
            .filter(|v| *v != "transparent")
            .and_then(|v| hex_color(v).ok())
            .or_else(|| row_background.map(str::to_string));
        let v_align = match get(NS_STYLE, "vertical-align") {
            Some("middle") => "center",
            Some("bottom") => "bottom",
            _ => "top",
        };
        let text_direction = match (
            get(NS_STYLE, "writing-mode"),
            get(NS_STYLE, "rotation-angle"),
        ) {
            (Some("tb-rl" | "tb"), _) => Some("tbRl".to_string()),
            (_, Some("90" | "90deg")) => Some("btLr".to_string()),
            (_, Some("270" | "270deg")) => Some("tbRl".to_string()),
            _ => None,
        };
        // The cell's content in its own story.
        let inner = (width - margins[1] - margins[3]).max(1.0);
        // The renderer resolves automatic text over a cell's own background.
        let saved_backdrop = self.backdrop.clone();
        if background.is_some() {
            self.backdrop = None;
        }
        let elements = self.contained_story_in(
            node,
            inner,
            container.into(),
            !self.settings.no_cell_end_margin,
        );
        self.backdrop = saved_backdrop;
        let mut content = self.finish_cell(elements?);
        for element in &mut content {
            if let CellElement::Paragraph(paragraph) = element {
                // LibreOffice cuts a cell paragraph at a page without its
                // widow/orphan or keep-together controls (measured).
                paragraph.widow_control = false;
                paragraph.keep_lines = false;
            }
        }
        if content.is_empty() {
            self.count_paragraph()?;
            content.push(CellElement::Paragraph(Box::default()));
        }
        let margin_wire = TableMarginAcquisitionWire {
            top: Some(dxa(margins[0])),
            left: Some(dxa(margins[1])),
            bottom: Some(dxa(margins[2])),
            right: Some(dxa(margins[3])),
            start: None,
            end: None,
        };
        Ok(DocTableCell {
            content,
            col_span: 1,
            borders: CellBorders {
                top: side("top"),
                left: side("left"),
                bottom: side("bottom"),
                right: side("right"),
                ..CellBorders::default()
            },
            background,
            v_align: v_align.into(),
            width_pt: Some(width),
            margin_top: Some(margins[0]),
            margin_left: Some(margins[1]),
            margin_bottom: Some(margins[2]),
            margin_right: Some(margins[3]),
            table_cell_layout: TableCellLayoutAcquisitionWire {
                preferred_width: Some(dxa(width)),
                margins: Some(margin_wire),
            },
            text_direction,
            ..DocTableCell::default()
        })
    }
}

/// A table cell element, covered or not.
fn is_cell(node: roxmltree::Node<'_, '_>) -> bool {
    xml::is(node, NS_TABLE, "table-cell") || xml::is(node, NS_TABLE, "covered-table-cell")
}

/// `table:number-columns-spanned` of a cell (§19.678; default 1): a span
/// over the column bound rejects.
fn column_span(cell: roxmltree::Node<'_, '_>) -> Result<usize, String> {
    Ok(xml::bounded_count(
        cell.attribute((NS_TABLE, "number-columns-spanned")),
        MAX_COLUMNS as u64,
        "table column",
    )?
    .map_or(1, |span| (span as usize).max(1)))
}

/// `table:number-columns-repeated` of a cell or column (§19.675; default
/// 1): a count over the column bound rejects.
fn cell_repeat(node: roxmltree::Node<'_, '_>) -> Result<usize, String> {
    Ok(xml::bounded_count(
        node.attribute((NS_TABLE, "number-columns-repeated")),
        MAX_COLUMNS as u64,
        "table column",
    )?
    .map_or(1, |repeat| (repeat as usize).max(1)))
}

/// Column widths (pt) for a table `width` wide (LibreOffice's column import,
/// sw/source/filter/xml/xmltbli.cxx `MakeTable_`, measured): relative
/// weights divide the width; absolute widths read in whole twips are kept
/// where they add up to the table, else a left-aligned table redistributes
/// the difference (`redistribute`) and other alignments scale them.
fn column_widths(columns: &[Column<'_>], width: f64, jc: &str) -> Vec<f64> {
    let columns: Vec<(Option<f64>, Option<f64>)> =
        columns.iter().map(|c| (c.absolute, c.share)).collect();
    let columns = columns.as_slice();
    let count = columns.len();
    if columns.iter().all(|c| c.1.is_some()) {
        let total: f64 = columns.iter().map(|c| c.1.unwrap_or(1.0)).sum();
        return columns
            .iter()
            .map(|c| c.1.unwrap_or(1.0) / total * width)
            .collect();
    }
    if columns.iter().all(|c| c.0.is_some()) {
        let widths: Vec<i64> = columns
            .iter()
            .map(|c| ((c.0.unwrap_or(0.0) * 20.0 + 0.5).floor() as i64).max(1))
            .collect();
        let total = (width * 20.0 + 0.5).floor() as i64;
        let sum: i64 = widths.iter().sum();
        let widths = if sum == total {
            widths
        } else if jc == "left" && total >= 23 * count as i64 {
            redistribute(&widths, total)
        } else {
            let scale = total as f64 / sum.max(1) as f64;
            widths
                .iter()
                .map(|w| (*w as f64 * scale).round() as i64)
                .collect()
        };
        return widths.iter().map(|w| *w as f64 / 20.0).collect();
    }
    // Mixed or missing widths: known absolute widths kept, the rest share
    // what remains equally.
    let known: f64 = columns.iter().filter_map(|c| c.0).sum();
    let unknown = columns.iter().filter(|c| c.0.is_none()).count();
    let share = if unknown > 0 {
        ((width - known) / unknown as f64).max(width / count as f64 / 4.0)
    } else {
        0.0
    };
    columns.iter().map(|c| c.0.unwrap_or(share)).collect()
}
