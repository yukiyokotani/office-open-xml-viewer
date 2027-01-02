//! One sheet from its part to the finished `Worksheet`: part kind, limits and the
//! related parts joined after the row stream.

use crate::chart::{load_drawing_charts, ChartReferenceContext};
use crate::comments::load_sheet_comments;
use crate::drawing::{for_each_sheet_drawing, load_sheet_images};
use crate::formula_sources::name_formula_sheets;
use crate::header_footer::load_header_footer_resources;
use crate::ole_object::load_sheet_ole_images;
use crate::package::XlsxZip;
use crate::pivot::load_sheet_pivots;
use crate::shape::load_sheet_shape_groups;
use crate::shared_strings::mark_rows_run_colors;
use crate::slicer::load_sheet_slicers;
use crate::sparkline::load_sheet_sparklines;
use crate::table::load_sheet_tables;
use crate::types::*;
use crate::workbook::{
    parse_defined_names_for_sheet, resolve_sheet_part_kind, resolve_sheet_path, SheetPartKind,
    WorkbookShared,
};
use crate::worksheet::{
    load_hyperlinks, parse_projected_worksheet, stream_sheet_data_from_archive, HyperlinkRids,
};
use crate::worksheet_reference::{
    ReferenceIndexLimit, ReferenceUsage, ReusableReferenceSources, WorksheetCellLookup,
    WorksheetReferenceSession,
};
use ooxml_common::depth::parse_guarded;
use ooxml_common::json_measurement::{measure_json, serialize_json_with_policy_limit};
use ooxml_common::ns::is_x_ns;
use ooxml_common::resource::HardResourceLimitKind;
use ooxml_common::retained_package::{read_zip_string, FormatPackage};

#[derive(Default)]
pub(crate) struct WorksheetModelUsage {
    pub(crate) rows: u64,
    pub(crate) cells: u64,
    pub(crate) owned_utf8_bytes: u64,
}

pub(crate) fn serialize_worksheet_bounded(
    archive: &mut XlsxZip,
    part: &str,
    worksheet: &Worksheet,
) -> Result<Vec<u8>, String> {
    // maxJsonBytes charges the exact UTF-8 bytes that serde_json emits for the
    // worksheet graph. It does not promise byte parity with JS number
    // formatting. The limit is per-archive and adjustable, so a breach reports
    // configurable:true.
    let max_json_bytes = archive.worksheet_policy().max_json_bytes();
    let reporter = archive.operation()?.limit_reporter()?;
    serialize_json_with_policy_limit(
        worksheet,
        Some(&reporter),
        HardResourceLimitKind::WorksheetJsonBytes,
        Some(part),
        max_json_bytes,
        "worksheet JSON exceeds its configured limit",
    )
}

pub(crate) fn row_cell_content_utf8_bytes(
    rows: &[Row],
    shared_strings: &[SharedString],
) -> Result<u64, String> {
    rows.iter().try_fold(0u64, |row_total, row| {
        row.cells.iter().try_fold(row_total, |cell_total, cell| {
            let formula_bytes = cell
                .formula
                .as_ref()
                .map_or(0, |formula| formula.len() as u64);
            let value_bytes = match &cell.value {
                CellValue::Shared { si } => {
                    let shared = shared_strings.get(*si);
                    let shared_bytes = match shared {
                        Some(value) => measure_json(value)?.string_value_utf8_bytes,
                        None => 0,
                    };
                    // A shared reference becomes a materialized Text value. The
                    // `text` discriminator is therefore retained per cell too.
                    shared_bytes.checked_add(4)
                }
                value => measure_json(value)
                    .map(|measurement| measurement.string_value_utf8_bytes)?
                    .checked_add(0),
            }
            .ok_or_else(|| "worksheet cell string measurement overflow".to_string())?;
            cell_total
                .checked_add(formula_bytes)
                .and_then(|total| total.checked_add(value_bytes))
                .ok_or_else(|| "worksheet cell string measurement overflow".to_string())
        })
    })
}

pub(crate) fn parse_sheet_with(
    archive: &mut XlsxZip,
    shared: &WorkbookShared,
    sheet_index: u32,
    name: &str,
) -> Result<Vec<u8>, String> {
    let (worksheet, part) = parse_sheet_model_with(archive, shared, sheet_index, name)?;
    serialize_worksheet_bounded(archive, &part, &worksheet)
}

pub(crate) fn parse_sheet_model_with(
    archive: &mut XlsxZip,
    shared: &WorkbookShared,
    sheet_index: u32,
    name: &str,
) -> Result<(Worksheet, String), String> {
    // `workbook.xml.rels` is mandatory for a sheet parse (the original
    // the historical worksheet path read it with `?`). `WorkbookShared` caches it leniently for
    // the `parse_xlsx` path, so on the (defensive) missing-rels case re-read it
    // here to surface the identical "entry not found" error the old code raised.
    if shared.rels_xml.is_empty() {
        read_zip_string(archive, "xl/_rels/workbook.xml.rels")?;
    }
    let rels_doc = parse_guarded(&shared.rels_xml).map_err(|e| e.to_string())?;

    let sheet_meta = shared
        .sheets
        .get(sheet_index as usize)
        .ok_or_else(|| format!("sheet index {} out of range", sheet_index))?;

    let sheet_path = resolve_sheet_path(&rels_doc, &sheet_meta.r_id)
        .ok_or_else(|| format!("rId {} not found in rels", sheet_meta.r_id))?;
    let sheet_part_kind = resolve_sheet_part_kind(&rels_doc, &sheet_meta.r_id);

    let theme_colors = shared.theme_colors.as_ref();
    let sheet_part = format!("xl/{}", sheet_path);
    // RB7 partial degradation: the sheet's own XML read + parse are the two
    // failure points that concern ONE sheet (the workbook-level parts above are
    // shared, cached, and already lenient). If either fails, don't abort the
    // whole workbook — return an empty placeholder sheet whose `parse_error`
    // names the offending part, so the OTHER sheets stay openable. Everything
    // after (images / charts / comments / …) is already lenient (returns empty
    // on error), so it stays outside this guard.
    let sheet_read_parse = match sheet_part_kind {
        SheetPartKind::ChartSheet => parse_chart_sheet_shell(archive, &sheet_part, name),
        SheetPartKind::DialogSheet => parse_dialog_sheet_shell(archive, &sheet_part, name),
        SheetPartKind::Worksheet => {
            stream_sheet_data_from_archive(archive, &sheet_part, shared, sheet_index)
                .and_then(|streamed| parse_projected_worksheet(streamed, theme_colors, name))
        }
    };
    let parsed = match sheet_read_parse {
        Ok(parsed) => parsed,
        Err(detail) => {
            let ws = Worksheet::placeholder(name, format!("{sheet_part}: {detail}"));
            return Ok((ws, sheet_part));
        }
    };
    // Dialog sheets are legacy form definitions, not worksheet grids. Their
    // DrawingML/control relationships are not displayable as worksheet content,
    // so do not spend bounded package resources materializing content the
    // renderer intentionally replaces with an informational surface.
    if sheet_part_kind == SheetPartKind::DialogSheet {
        return Ok((parsed.0, sheet_part));
    }
    let worksheet = finalize_projected_sheet(
        archive,
        shared,
        sheet_index,
        name,
        &sheet_path,
        parsed,
        CurrentSheetLookup::BuildFromMaterializedRows,
    )?;
    Ok((worksheet, sheet_part))
}

pub(crate) fn parse_chart_sheet_shell(
    archive: &mut XlsxZip,
    sheet_part: &str,
    name: &str,
) -> Result<(Worksheet, HyperlinkRids, String), String> {
    let xml = read_zip_string(archive, sheet_part)?;
    let document = parse_guarded(&xml).map_err(|error| error.to_string())?;
    let root = document.root_element();
    if root.tag_name().name() != "chartsheet" || !is_x_ns(root.tag_name().namespace()) {
        return Err("expected SpreadsheetML chartsheet root".to_string());
    }
    let mut worksheet = Worksheet::chart_sheet(name);
    worksheet.print_settings = crate::print_settings::parse_print_settings(root);
    Ok((worksheet, Vec::new(), xml))
}

pub(crate) fn parse_dialog_sheet_shell(
    archive: &mut XlsxZip,
    sheet_part: &str,
    name: &str,
) -> Result<(Worksheet, HyperlinkRids, String), String> {
    let xml = read_zip_string(archive, sheet_part)?;
    let document = parse_guarded(&xml).map_err(|error| error.to_string())?;
    let root = document.root_element();
    if root.tag_name().name() != "dialogsheet" || !is_x_ns(root.tag_name().namespace()) {
        return Err("expected SpreadsheetML dialogsheet root".to_string());
    }
    Ok((Worksheet::dialog_sheet(name), Vec::new(), xml))
}

pub(crate) enum CurrentSheetLookup {
    BuildFromMaterializedRows,
    Seed(Option<WorksheetCellLookup>),
    LimitExceeded(ReferenceIndexLimit),
}

pub(crate) fn finalize_projected_sheet(
    archive: &mut XlsxZip,
    shared: &WorkbookShared,
    sheet_index: u32,
    name: &str,
    sheet_path: &str,
    parsed: (Worksheet, HyperlinkRids, String),
    current_lookup: CurrentSheetLookup,
) -> Result<Worksheet, String> {
    let (mut worksheet, _, _) = finalize_projected_sheet_reusing(
        archive,
        shared,
        sheet_index,
        name,
        sheet_path,
        parsed,
        current_lookup,
        None,
    )?;
    name_formula_sheets(shared, name, &mut worksheet);
    Ok(worksheet)
}

/// The cell-independent parts of a worksheet that the cursor preview has
/// already finalized. Each is a function of the package, the sheet path, the
/// theme and the parsed sheet shell only, so the terminal product of the same
/// cursor reuses them instead of reading and parsing the same drawing,
/// comment, table, slicer and pivot parts a second time. Charts are reused
/// while none of them looked at the current sheet, whose cells the preview does
/// not have. Otherwise they, and always the sparklines, are rebuilt with the
/// complete current-sheet lookup. Their other-sheet indexes and chart
/// source-style answers do not depend on the current sheet, so the rebuild
/// reuses them instead of parsing every source sheet a second time (#2138).
pub(crate) struct FinalizedSheetParts {
    hyperlink_rids: HyperlinkRids,
    sheet_shell_xml: String,
    images: Vec<ImageAnchor>,
    pub(crate) shape_groups: Vec<ShapeAnchor>,
    pub(crate) hyperlinks: Vec<Hyperlink>,
    pub(crate) comments: Vec<XlsxComment>,
    comment_refs: Vec<String>,
    tables: Vec<TableInfo>,
    active_filters: Option<Vec<CellRange>>,
    slicers: Vec<SlicerAnchor>,
    pivot_tables: Vec<PivotTableMetadata>,
    pivot_diagnostics: Vec<PivotDiagnostic>,
    header_footer: Option<HeaderFooter>,
    /// The charts and what resolving their references consumed.
    pub(crate) charts: Option<(Vec<ChartAnchor>, ReferenceUsage)>,
    pub(crate) reference_sources: ReusableReferenceSources,
}

impl FinalizedSheetParts {
    /// Move the reusable parts out of a finalized worksheet. `chart_usage` is
    /// that finalization's report on its charts.
    pub(crate) fn take_from(
        worksheet: &mut Worksheet,
        hyperlink_rids: HyperlinkRids,
        sheet_shell_xml: String,
        chart_usage: Option<ReferenceUsage>,
        reference_sources: ReusableReferenceSources,
    ) -> Self {
        Self {
            hyperlink_rids,
            sheet_shell_xml,
            images: std::mem::take(&mut worksheet.images),
            shape_groups: std::mem::take(&mut worksheet.shape_groups),
            hyperlinks: std::mem::take(&mut worksheet.hyperlinks),
            comments: std::mem::take(&mut worksheet.comments),
            comment_refs: std::mem::take(&mut worksheet.comment_refs),
            tables: std::mem::take(&mut worksheet.tables),
            active_filters: std::mem::take(&mut worksheet.active_filters),
            slicers: std::mem::take(&mut worksheet.slicers),
            pivot_tables: std::mem::take(&mut worksheet.pivot_tables),
            pivot_diagnostics: std::mem::take(&mut worksheet.pivot_diagnostics),
            header_footer: worksheet
                .print_settings
                .as_mut()
                .and_then(|print| print.header_footer.take()),
            charts: chart_usage.map(|usage| (std::mem::take(&mut worksheet.charts), usage)),
            reference_sources,
        }
    }
}

/// Finalize a projected sheet, reusing `reuse` when it was finalized from the
/// same sheet shell. Also returns what the charts consumed if they do not depend
/// on the current sheet's cells, and the reference sources a later finalization
/// of this sheet may reuse.
#[allow(clippy::too_many_arguments)]
pub(crate) fn finalize_projected_sheet_reusing(
    archive: &mut XlsxZip,
    shared: &WorkbookShared,
    sheet_index: u32,
    name: &str,
    sheet_path: &str,
    parsed: (Worksheet, HyperlinkRids, String),
    current_lookup: CurrentSheetLookup,
    reuse: Option<FinalizedSheetParts>,
) -> Result<(Worksheet, Option<ReferenceUsage>, ReusableReferenceSources), String> {
    let wb_doc = parse_guarded(&shared.workbook_xml).map_err(|e| e.to_string())?;
    let rels_doc = parse_guarded(&shared.rels_xml).map_err(|e| e.to_string())?;
    let theme_colors = shared.theme_colors.as_ref();
    let (mut ws, hyperlink_rids, sheet_shell_xml) = parsed;
    let mut reuse = reuse.filter(|parts| {
        parts.hyperlink_rids == hyperlink_rids && parts.sheet_shell_xml == sheet_shell_xml
    });

    // The picture, chart and shape loaders share one read and parse of each
    // drawing part. Reused parts may leave no loader that needs them.
    let needs_drawings = reuse.as_ref().is_none_or(|parts| parts.charts.is_none());
    let mut reference_session = WorksheetReferenceSession::default();
    if let Some(parts) = reuse.as_mut() {
        reference_session.adopt_reusable_sources(std::mem::take(&mut parts.reference_sources));
    }
    let materialized_rows = match current_lookup {
        CurrentSheetLookup::BuildFromMaterializedRows => Some(ws.rows.as_slice()),
        CurrentSheetLookup::Seed(lookup) => {
            reference_session.seed_current_sheet(name, lookup);
            None
        }
        CurrentSheetLookup::LimitExceeded(failure) => {
            reference_session.seed_current_sheet_failure(name, failure);
            None
        }
    };
    let defined_names = parse_defined_names_for_sheet(&wb_doc, sheet_index);
    let (mut charts, reused_usage) = reuse
        .as_mut()
        .and_then(|parts| parts.charts.take())
        .unwrap_or_default();
    reference_session.consume_usage(reused_usage);
    if needs_drawings {
        for_each_sheet_drawing(archive, sheet_path, |archive, drawing| {
            let drawings = std::slice::from_ref(drawing);
            if reuse.is_none() {
                ws.images
                    .extend(load_sheet_images(archive, drawings, theme_colors));
            }
            charts.extend(load_drawing_charts(
                archive,
                drawings,
                Some(ChartReferenceContext {
                    materialized_rows,
                    materialized_col_hidden: Some(&ws.col_hidden),
                    sheet_name: name,
                    sheets: &shared.sheets,
                    workbook_rels: &rels_doc,
                    shared_strings: shared.shared_strings.as_ref(),
                    defined_names: &defined_names,
                    number_formats: &shared.chart_number_formats,
                    session: &mut reference_session,
                }),
                theme_colors,
                (
                    shared.theme_fonts.0.as_deref(),
                    shared.theme_fonts.1.as_deref(),
                ),
                shared
                    .theme_format_scheme_present
                    .then_some(shared.theme_format_scheme.as_ref()),
                shared.theme_chart_images.as_ref(),
            ));
            if reuse.is_none() {
                ws.shape_groups.extend(load_sheet_shape_groups(
                    archive,
                    drawings,
                    theme_colors,
                    shared.theme_format_scheme.as_ref(),
                    (
                        shared.theme_fonts.0.as_deref(),
                        shared.theme_fonts.1.as_deref(),
                    ),
                ));
            }
        });
    }
    // Excel reads every chart in the date system of its workbook and ignores
    // `<c:date1904>` (ECMA-376 §21.2.2.38). Its PDF export of 16 line charts
    // shows this for an absent, bare, 0 and 1 element, cell references and
    // literal data, in a 1900 and a 1904 workbook, on category axes. Value axes,
    // data labels and ChartEx parts, which have no such element, are inferred.
    for anchor in &mut charts {
        anchor.chart.date1904 = shared.date1904;
    }
    ws.charts = charts;
    let chart_usage = reference_session.usage_without_sheet(name);
    if let Some(parts) = reuse {
        ws.images = parts.images;
        ws.shape_groups = parts.shape_groups;
        ws.hyperlinks = parts.hyperlinks;
        ws.comments = parts.comments;
        ws.comment_refs = parts.comment_refs;
        ws.defined_names = defined_names;
        ws.tables = parts.tables;
        ws.active_filters = parts.active_filters;
        ws.slicers = parts.slicers;
        ws.pivot_tables = parts.pivot_tables;
        ws.pivot_diagnostics = parts.pivot_diagnostics;
        if let Some(print) = ws.print_settings.as_mut() {
            print.header_footer = parts.header_footer;
        }
    } else {
        // OLE previews (§18.3.1.60) follow drawing images in the wire order.
        ws.images
            .extend(load_sheet_ole_images(archive, sheet_path, &sheet_shell_xml));
        ws.hyperlinks = load_hyperlinks(archive, sheet_path, hyperlink_rids);
        ws.comments = load_sheet_comments(archive, sheet_path, &shared.rels_xml);
        ws.comment_refs = ws.comments.iter().map(|c| c.cell_ref.clone()).collect();
        ws.defined_names = defined_names;
        let known = ws.active_filters.is_some();
        let mut filters = ws.active_filters.take().unwrap_or_default();
        ws.tables = load_sheet_tables(archive, sheet_path, theme_colors, &mut filters);
        ws.active_filters = (known || !filters.is_empty()).then_some(filters);
        ws.slicers = load_sheet_slicers(archive, sheet_path, theme_colors);
        (ws.pivot_tables, ws.pivot_diagnostics) =
            load_sheet_pivots(archive, sheet_path, theme_colors);
        if let Some(settings) = ws
            .print_settings
            .as_mut()
            .and_then(|print| print.header_footer.as_mut())
        {
            load_header_footer_resources(
                archive,
                sheet_path,
                &sheet_shell_xml,
                theme_colors,
                settings,
            );
        }
    }
    let sparkline_groups = load_sheet_sparklines(
        archive,
        &sheet_shell_xml,
        materialized_rows,
        name,
        &shared.sheets,
        &rels_doc,
        theme_colors,
        shared.shared_strings.as_ref(),
        &mut reference_session,
    );
    ws.sparkline_groups = sparkline_groups;
    mark_rows_run_colors(&mut ws.rows, shared.normal_font_color.as_ref());
    ws.default_font_family = shared.default_font.0.clone();
    ws.default_font_size = shared.default_font.1;
    ws.default_font_bold = shared.default_font.2.then_some(true);
    ws.default_font_italic = shared.default_font.3.then_some(true);
    ws.default_font_family_class = shared.default_font.4.family;
    ws.default_font_charset = shared.default_font.4.charset;
    ws.default_font_scheme = shared.default_font.4.scheme.clone();
    ws.normal_font_size = shared.normal_font_size;
    ws.theme_japanese_major_font = shared.theme_japanese_fonts.0.clone();
    ws.theme_japanese_minor_font = shared.theme_japanese_fonts.1.clone();
    // Denormalize the workbook-wide date system onto this sheet so the cell
    // formatter can resolve serial dates without a workbook back-reference
    // (ECMA-376 §18.2.28 / §18.17.4.1).
    ws.date1904 = shared.date1904;

    let reference_sources = reference_session.take_reusable_sources(name);
    Ok((ws, chart_usage, reference_sources))
}

#[cfg(test)]
mod chartsheet_tests {
    use super::*;
    use crate::archive::XlsxArchive;
    use crate::parse_sheet_native;
    use std::io::{Cursor, Write};
    use zip::write::SimpleFileOptions;

    fn chartsheet_bytes() -> Vec<u8> {
        chartsheet_bytes_with("", "")
    }

    fn chartsheet_bytes_with(workbook_pr: &str, chart_date_system: &str) -> Vec<u8> {
        let workbook = format!(
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{workbook_pr}<sheets><sheet name="Map" sheetId="1" r:id="rSheet"/></sheets></workbook>"#
        );
        let chart = format!(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{chart_date_system}<c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:cat><c:strLit><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#
        );
        let mut bytes = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(Cursor::new(&mut bytes));
            let options = SimpleFileOptions::default();
            let files = [
                ("xl/workbook.xml", workbook.as_str()),
                (
                    "xl/_rels/workbook.xml.rels",
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rSheet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>"#,
                ),
                (
                    "xl/chartsheets/sheet1.xml",
                    r#"<chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0"/></sheetViews><pageSetup paperSize="9" orientation="landscape"/><drawing r:id="rDrawing"/></chartsheet>"#,
                ),
                (
                    "xl/chartsheets/_rels/sheet1.xml.rels",
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
                ),
                (
                    "xl/drawings/drawing1.xml",
                    r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="5334000" cy="3302000"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="Map"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="5334000" cy="3302000"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rChart"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#,
                ),
                (
                    "xl/drawings/_rels/drawing1.xml.rels",
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#,
                ),
                ("xl/charts/chart1.xml", chart.as_str()),
            ];
            for (path, content) in files {
                zip.start_file(path, options).unwrap();
                zip.write_all(content.as_bytes()).unwrap();
            }
            crate::write_test_content_types(&mut zip);
            zip.finish().unwrap();
        }
        bytes
    }

    /// Excel control: the workbook decides the date system of its charts,
    /// whatever the chart part says.
    #[test]
    fn charts_take_the_date_system_of_the_workbook() {
        for (workbook_pr, expected) in [
            ("", false),
            (r#"<workbookPr date1904="0"/>"#, false),
            (r#"<workbookPr date1904="1"/>"#, true),
        ] {
            for element in [
                "",
                "<c:date1904/>",
                r#"<c:date1904 val="0"/>"#,
                r#"<c:date1904 val="1"/>"#,
            ] {
                let json =
                    parse_sheet_native(&chartsheet_bytes_with(workbook_pr, element), 0, "Map")
                        .expect("chart sheet");
                let sheet: serde_json::Value = serde_json::from_str(&json).unwrap();
                let chart = &sheet["charts"][0]["chart"];
                assert!(chart.is_object(), "{json}");
                assert_eq!(
                    chart["date1904"].as_bool().unwrap_or(false),
                    expected,
                    "workbook {workbook_pr:?}, chart {element:?}",
                );
            }
        }
    }

    #[test]
    fn charts_of_office_2007_hide_labels_above_the_maximum_by_default() {
        let read = |bytes: &[u8]| {
            let json = parse_sheet_native(bytes, 0, "Map").expect("chart sheet");
            let sheet: serde_json::Value = serde_json::from_str(&json).unwrap();
            let chart = &sheet["charts"][0]["chart"];
            assert!(chart.is_object(), "{json}");
            chart["showDataLabelsOverMax"].as_bool()
        };
        let mut bytes = chartsheet_bytes_with("", "");
        assert_eq!(read(&bytes), None);
        let mut zip = zip::ZipWriter::new_append(Cursor::new(&mut bytes)).unwrap();
        zip.start_file("docProps/app.xml", SimpleFileOptions::default())
            .unwrap();
        zip.write_all(br#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application><AppVersion>12.0000</AppVersion></Properties>"#)
            .unwrap();
        zip.finish().unwrap();
        assert_eq!(read(&bytes), Some(false));
    }

    fn chartsheet_archive() -> XlsxZip {
        XlsxZip::new(Cursor::new(chartsheet_bytes())).expect("chartsheet zip opens")
    }

    /// A chartsheet has no CT_Worksheet/sheetData. It must still finalize its
    /// drawing relationships and expose the absolute-anchored chart instead of
    /// degrading to an empty worksheet parse-error placeholder.
    #[test]
    fn chart_sheet_without_sheet_data_reaches_its_absolute_chart() {
        let mut archive = chartsheet_archive();
        let shared = WorkbookShared::load(&mut archive).expect("shared workbook parts");
        let bytes =
            parse_sheet_with(&mut archive, &shared, 0, "Map").expect("chartsheet materializes");
        let value: serde_json::Value = serde_json::from_slice(&bytes).unwrap();
        assert_eq!(
            value.get("isChartSheet").and_then(|v| v.as_bool()),
            Some(true)
        );
        assert!(value.get("parseError").is_none());
        assert_eq!(
            value.get("charts").and_then(|v| v.as_array()).map(Vec::len),
            Some(1),
        );
    }

    /// The browser viewer opens worksheets through the resumable cursor API,
    /// not `parse_sheet_with`. A chartsheet is already fully materialized after
    /// its drawing relationships are resolved, so the first pull must return a
    /// terminal worksheet model instead of trying to stream CT_Worksheet rows.
    #[test]
    fn chart_sheet_production_cursor_returns_terminal_model() {
        let mut archive = XlsxArchive::new(chartsheet_bytes(), None, None, None).unwrap();
        archive.open_sheet_cursor(0, "Map").unwrap();

        let bytes = archive.pull_sheet_cursor_inner(1).unwrap();
        let value: serde_json::Value = serde_json::from_slice(&bytes).unwrap();
        assert_eq!(value.get("kind").and_then(|v| v.as_str()), Some("finished"));
        let worksheet = value.get("worksheet").expect("terminal worksheet model");
        assert_eq!(
            worksheet.get("isChartSheet").and_then(|v| v.as_bool()),
            Some(true)
        );
        assert!(worksheet.get("parseError").is_none());
        assert_eq!(
            worksheet
                .get("charts")
                .and_then(|v| v.as_array())
                .map(Vec::len),
            Some(1),
        );
        assert_eq!(
            worksheet.get("printSettings"),
            Some(&serde_json::json!({
                "pageSetup": { "paperSize": 9, "orientation": "landscape" }
            })),
        );
    }
}

#[cfg(test)]
mod dialogsheet_tests {
    use super::*;
    use crate::archive::XlsxArchive;
    use std::io::{Cursor, Write};
    use zip::write::SimpleFileOptions;

    const TRANSITIONAL_RELATIONSHIPS: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const STRICT_RELATIONSHIPS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";

    fn dialogsheet_bytes(relationship_base: &str, sheet_xml: &str) -> Vec<u8> {
        let mut bytes = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(Cursor::new(&mut bytes));
            let options = SimpleFileOptions::default();
            let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Dialog" sheetId="1" r:id="rSheet"/></sheets></workbook>"#;
            let relationships = format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rSheet" Type="{relationship_base}/dialogsheet" Target="dialogsheets/sheet1.xml"/></Relationships>"#,
            );
            for (path, content) in [
                ("xl/workbook.xml", workbook),
                ("xl/_rels/workbook.xml.rels", relationships.as_str()),
                ("xl/dialogsheets/sheet1.xml", sheet_xml),
            ] {
                zip.start_file(path, options).unwrap();
                zip.write_all(content.as_bytes()).unwrap();
            }
            crate::write_test_content_types(&mut zip);
            zip.finish().unwrap();
        }
        bytes
    }

    fn valid_dialogsheet_xml() -> &'static str {
        r#"<dialogsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"/></sheetViews></dialogsheet>"#
    }

    fn assert_dialogsheet_model(worksheet: &serde_json::Value) {
        assert_eq!(
            worksheet
                .get("isDialogSheet")
                .and_then(|value| value.as_bool()),
            Some(true)
        );
        assert_eq!(
            worksheet
                .get("rows")
                .and_then(|value| value.as_array())
                .map(Vec::len),
            Some(0)
        );
        assert!(
            worksheet.get("parseError").is_none(),
            "a valid dialogsheet is not a broken worksheet: {worksheet}"
        );
    }

    /// ECMA-376 Part 1 §12.3.7 / §18.3.1.34 defines a Dialogsheet as a
    /// distinct Workbook target whose root is `dialogsheet`, not `worksheet`.
    #[test]
    fn dialog_sheet_is_a_normal_row_free_model() {
        let mut archive = XlsxZip::new(Cursor::new(dialogsheet_bytes(
            TRANSITIONAL_RELATIONSHIPS,
            valid_dialogsheet_xml(),
        )))
        .expect("dialogsheet zip opens");
        let shared = WorkbookShared::load(&mut archive).expect("shared workbook parts");
        let bytes =
            parse_sheet_with(&mut archive, &shared, 0, "Dialog").expect("dialogsheet materializes");
        let worksheet: serde_json::Value = serde_json::from_slice(&bytes).unwrap();
        assert_dialogsheet_model(&worksheet);
    }

    /// The browser viewer uses the resumable cursor path. It must produce the
    /// same non-error terminal model as the monolithic/native path.
    #[test]
    fn dialog_sheet_production_cursor_returns_terminal_model() {
        let mut archive = XlsxArchive::new(
            dialogsheet_bytes(TRANSITIONAL_RELATIONSHIPS, valid_dialogsheet_xml()),
            None,
            None,
            None,
        )
        .unwrap();
        archive.open_sheet_cursor(0, "Dialog").unwrap();

        let bytes = archive.pull_sheet_cursor_inner(1).unwrap();
        let value: serde_json::Value = serde_json::from_slice(&bytes).unwrap();
        assert_eq!(
            value.get("kind").and_then(|item| item.as_str()),
            Some("finished")
        );
        assert_dialogsheet_model(value.get("worksheet").expect("terminal worksheet model"));
    }

    /// Strict packages use the purl relationship base but the same part/root
    /// contract. Exact recognition must cover both conformance classes.
    #[test]
    fn strict_dialog_sheet_relationship_is_recognized() {
        let mut archive = XlsxArchive::new(
            dialogsheet_bytes(STRICT_RELATIONSHIPS, valid_dialogsheet_xml()),
            None,
            None,
            None,
        )
        .unwrap();
        archive.open_sheet_cursor(0, "Dialog").unwrap();

        let bytes = archive.pull_sheet_cursor_inner(1).unwrap();
        let value: serde_json::Value = serde_json::from_slice(&bytes).unwrap();
        assert_dialogsheet_model(value.get("worksheet").expect("terminal worksheet model"));
    }

    /// Relationship type determines the part kind, but the corresponding root
    /// still has to satisfy the Dialogsheet host schema.
    #[test]
    fn dialog_sheet_relationship_with_wrong_root_remains_a_parse_error() {
        let bytes = dialogsheet_bytes(
            TRANSITIONAL_RELATIONSHIPS,
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#,
        );
        let mut archive = XlsxArchive::new(bytes, None, None, None).unwrap();
        archive.open_sheet_cursor(0, "Dialog").unwrap();

        let bytes = archive.pull_sheet_cursor_inner(1).unwrap();
        let value: serde_json::Value = serde_json::from_slice(&bytes).unwrap();
        let worksheet = value.get("worksheet").expect("terminal worksheet model");
        assert!(worksheet.get("isDialogSheet").is_none());
        assert!(worksheet["parseError"]
            .as_str()
            .is_some_and(|error| error.contains("expected SpreadsheetML dialogsheet root")));
    }

    #[test]
    fn dialog_sheet_root_in_a_foreign_namespace_remains_a_parse_error() {
        let bytes = dialogsheet_bytes(
            TRANSITIONAL_RELATIONSHIPS,
            r#"<dialogsheet xmlns="urn:foreign"><sheetViews/></dialogsheet>"#,
        );
        let mut archive = XlsxArchive::new(bytes, None, None, None).unwrap();
        archive.open_sheet_cursor(0, "Dialog").unwrap();

        let bytes = archive.pull_sheet_cursor_inner(1).unwrap();
        let value: serde_json::Value = serde_json::from_slice(&bytes).unwrap();
        let worksheet = value.get("worksheet").expect("terminal worksheet model");
        assert!(worksheet.get("isDialogSheet").is_none());
        assert!(worksheet["parseError"]
            .as_str()
            .is_some_and(|error| error.contains("expected SpreadsheetML dialogsheet root")));
    }

    #[test]
    fn foreign_relationship_suffix_is_not_a_dialog_sheet() {
        let bytes = dialogsheet_bytes("urn:foreign", valid_dialogsheet_xml());
        let mut archive = XlsxArchive::new(bytes, None, None, None).unwrap();
        archive.open_sheet_cursor(0, "Dialog").unwrap();

        let mut value: serde_json::Value =
            serde_json::from_slice(&archive.pull_sheet_cursor_inner(1).unwrap()).unwrap();
        if value["kind"] == "preview" {
            value = serde_json::from_slice(&archive.pull_sheet_cursor_inner(1).unwrap()).unwrap();
        }
        let worksheet = value.get("worksheet").expect("terminal worksheet model");
        assert!(worksheet.get("isDialogSheet").is_none());
        assert!(worksheet["parseError"]
            .as_str()
            .is_some_and(|error| error.contains("MCE-processed worksheet root")));
    }

    #[test]
    fn strict_chart_sheet_relationship_keeps_the_chart_part_kind() {
        let relationships = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rSheet" Type="{STRICT_RELATIONSHIPS}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>"#,
        );
        let document = parse_guarded(&relationships).unwrap();
        assert_eq!(
            resolve_sheet_part_kind(&document, "rSheet"),
            SheetPartKind::ChartSheet
        );
    }
}
