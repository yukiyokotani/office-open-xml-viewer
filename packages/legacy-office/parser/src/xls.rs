//! BIFF8 (`.xls`) direct renderer-model reader.
//!
//! The owned parse projects worksheet names and visibility, scalar/string/
//! boolean/error values with their formula text, merged-cell ranges, BIFF8
//! cell styles, shared-string character formatting, geometry, views,
//! conditional formatting, tables, hyperlinks, filters, validation, defined
//! names, PivotTable layout, charts, pictures and shapes into the XLSX
//! renderer model (see `direct`). Formula token programs, external links and
//! macros are never evaluated or copied. A macro sheet is projected as the
//! grid Excel shows for it and a dialog sheet as the model's dialog sheet.
//! Anchored drawings require host-measured Normal-font metrics.
//! See [MS-XLS] 2.4 for record structures and 2.5.293 for BIFF8
//! Unicode strings. FILEPASS and pre-BIFF8 workbooks fail closed.

use std::collections::{BTreeMap, HashSet};

use crate::cfb::CompoundFile;

mod cell_formulas;
mod chart;
mod comments;
mod conditional;
pub(crate) mod direct;
#[cfg(all(test, not(target_arch = "wasm32")))]
mod direct_corpus_tests;
#[cfg(all(test, not(target_arch = "wasm32")))]
mod direct_styles_tests;
pub(crate) mod direct_wire;
pub(crate) mod drawing_anchors;
mod drawing_media;
mod filters;
mod geometry;
mod hyperlinks;
mod names;
mod pictures;
mod pivots;
mod print;
mod rich;
mod shapes;
mod styles;
mod tables;
mod theme;
mod validation;
mod views;

const BOF: u16 = 0x0809;
const EOF: u16 = 0x000a;
const FILEPASS: u16 = 0x002f;
const BOUNDSHEET8: u16 = 0x0085;
const SST: u16 = 0x00fc;
const CONTINUE: u16 = 0x003c;
const NUMBER: u16 = 0x0203;
const RK: u16 = 0x027e;
const MULRK: u16 = 0x00bd;
const LABELSST: u16 = 0x00fd;
const LABEL: u16 = 0x0204;
const BOOLERR: u16 = 0x0205;
const FORMULA: u16 = 0x0006;
const STRING: u16 = 0x0207;
const MERGEDCELLS: u16 = 0x00e5;
const BIFF8: u16 = 0x0600;
const WORKBOOK_GLOBALS: u16 = 0x0005;
const WORKSHEET: u16 = 0x0010;
/// MS-XLS 2.4.21 BOF dt of a macro sheet substream.
const MACRO_SHEET: u16 = 0x0040;
const MAX_RECORDS: usize = 2_000_000;
const MAX_SHEETS: usize = 65_536;
const MAX_CELLS: usize = 10_000_000;
/// Resource policy for the PhoneticInfo ranges of one sheet. One record
/// holds at most 1027.
const MAX_PHONETIC_RANGES: usize = 16_384;

#[cfg(all(feature = "inspection", not(target_arch = "wasm32")))]
pub(crate) fn inspect_images(cfb: &CompoundFile<'_>) -> Result<Vec<drawing_media::Media>, String> {
    let workbook = cfb
        .stream("Workbook")
        .or_else(|_| cfb.stream("Book"))
        .map_err(unsupported)?;
    drawing_media::images(&records(&workbook)?)
}

#[cfg(all(feature = "inspection", not(target_arch = "wasm32")))]
pub(crate) fn inspect_anchors(
    cfb: &CompoundFile<'_>,
) -> Result<Vec<drawing_anchors::DrawingAnchor>, String> {
    let workbook = cfb
        .stream("Workbook")
        .or_else(|_| cfb.stream("Book"))
        .map_err(unsupported)?;
    drawing_anchors::workbook(&records(&workbook)?)
}

#[cfg(all(feature = "inspection", not(target_arch = "wasm32")))]
pub(crate) fn inspect_pictures(
    cfb: &CompoundFile<'_>,
) -> Result<crate::XlsPictureInspection, String> {
    let workbook = cfb
        .stream("Workbook")
        .or_else(|_| cfb.stream("Book"))
        .map_err(unsupported)?;
    let records = records(&workbook)?;
    let mut anchors = drawing_anchors::workbook(&records)?;
    let indices = anchors
        .iter()
        .filter_map(|a| a.picture.map(|p| p.store_index))
        .collect();
    let images = drawing_media::selected(
        &records,
        &indices,
        crate::officeart::raster::Raster::ExcelAdvertised,
    )?;
    let supported: HashSet<u32> = images.iter().map(|i| i.0).collect();
    anchors.retain(|a| {
        a.picture
            .is_some_and(|p| supported.contains(&p.store_index))
    });
    Ok(crate::XlsPictureInspection { anchors, images })
}

#[derive(Debug, Clone)]
struct BoundSheet {
    offset: usize,
    name: String,
    sheet_type: u8,
    visibility: SheetVisibility,
}

#[derive(Debug, Clone, Copy, Default)]
enum SheetVisibility {
    #[default]
    Visible,
    Hidden,
    VeryHidden,
}

#[derive(Debug, Clone)]
enum CellValue {
    Blank,
    Number(f64),
    Text(String),
    SharedString(usize),
    Bool(bool),
    Error(String),
}

#[derive(Default)]
struct SheetData {
    visibility: SheetVisibility,
    rows: BTreeMap<u16, BTreeMap<u16, CellValue>>,
    cell_styles: BTreeMap<(u16, u16), u16>,
    geometry: geometry::Geometry,
    print: print::PrintSettings,
    views: views::SheetViews,
    merged: Vec<(u16, u16, u16, u16)>,
    custom_views_omitted: bool,
    /// MS-XLS 2.4.56 CondFmt, 2.4.42 CF, 2.4.57 CondFmt12, 2.4.43 CF12 and
    /// 2.4.44 CFEx records of the worksheet substream, in stream order.
    conditional_records: conditional::Records,
    /// Their XLSX-model projection.
    conditional_formats: Vec<xlsx_model::ConditionalFormat>,
    /// A chart sheet's chart; such a sheet has no cells.
    chart_sheet: Option<chart::ChartSheet>,
    /// The sheet is a dialog sheet: MS-XLS 2.4.351 WsBool fDialog, and (once
    /// the drawings are read) a dialog frame object on it.
    dialog: bool,
    /// MS-XLS 2.4.179 Note records (cell comments), in order.
    notes: comments::Notes,
    /// Their XLSX-model projection.
    comments: Vec<xlsx_model::XlsxComment>,
    /// MS-XLS 2.4.113 FeatHdr11, 2.4.114 Feature11, 2.4.115 Feature12 and
    /// 2.4.157 List12 records (tables), in stream order.
    table_records: tables::Records,
    /// Their XLSX-model projection.
    tables: Vec<xlsx_model::TableInfo>,
    /// MS-XLS 2.4.259 SheetExt (tab color), if present.
    sheet_ext: Option<Vec<u8>>,
    /// Its resolved tab color.
    tab_color: Option<String>,
    /// MS-XLS 2.4.140 HLink and 2.4.141 HLinkTooltip records, in order.
    hyperlink_records: tables::Records,
    /// Their XLSX-model projection.
    hyperlinks: Vec<xlsx_model::Hyperlink>,
    /// MS-XLS 2.4.8 AutoFilterInfo: the sheet has an AutoFilter over this
    /// many columns.
    autofilter_info: Option<u16>,
    /// AutoFilter criteria (2.4.6 AutoFilter, 2.4.7 AutoFilter12, 2.4.117
    /// FilterMode) are present.
    autofilter_criteria: bool,
    /// Its `_FilterDatabase` range.
    auto_filter: Option<xlsx_model::CellRange>,
    /// MS-XLS 2.4.96 DVal and 2.4.95 Dv records, in order.
    validation_records: tables::Records,
    /// Their XLSX-model projection.
    data_validations: Vec<xlsx_model::DataValidation>,
    /// Defined names visible on this sheet.
    defined_names: Vec<xlsx_model::DefinedName>,
    /// The cell ranges whose phonetic strings are visible (MS-XLS 2.4.192
    /// PhoneticInfo sqref): zero-based first row, last row, first column,
    /// last column.
    phonetic_ranges: Vec<[u16; 4]>,
    /// FORMULA, SHRFMLA, ARRAY and TABLE records, in order.
    formula_records: tables::Records,
    /// Formula text by cell.
    formulas: BTreeMap<(u16, u16), String>,
    /// PivotTable view records (see `pivots::RECORDS`) with their Continue
    /// records, in order.
    pivot_records: tables::Records,
    /// Their XLSX-model projection.
    pivot_tables: Vec<xlsx_model::PivotTableMetadata>,
}

/// Owned parse result: no CFB/BIFF slices survive preparation. This boundary
/// permits host font measurement without retaining or parsing the source again.
pub(crate) struct PreparedXls {
    sheets: Vec<(String, SheetData)>,
    styles: styles::ResolvedStyleSheet,
    shared_strings: Vec<rich::Text>,
    date1904: bool,
    warnings: Vec<String>,
    pub(crate) font: Option<styles::NormalFont>,
    pictures: pictures::Pictures,
    charts: chart::Charts,
    shapes: shapes::Shapes,
}

/// Read the root `Workbook` (or BIFF5-era `Book`) stream through the scoped
/// CFB directory and prepare its owned renderer-model inputs.
fn prepare(cfb: &CompoundFile<'_>) -> Result<PreparedXls, String> {
    const MAX_DIRECT_WORKBOOK_BYTES: usize = 256 * 1024 * 1024;
    let streams = cfb.scoped_streams().map_err(unsupported)?;
    let workbook = match streams.optional_stream(&["Workbook"], MAX_DIRECT_WORKBOOK_BYTES) {
        Ok(Some(value)) => value,
        Ok(None) => streams
            .stream(&["Book"], MAX_DIRECT_WORKBOOK_BYTES)
            .map_err(unsupported)?,
        Err(error) => return Err(unsupported(error)),
    };
    prepare_workbook(&workbook)
}

fn prepare_workbook(workbook: &[u8]) -> Result<PreparedXls, String> {
    let records = records(workbook)?;
    validate_direct_retention(&records)?;
    let first = records
        .first()
        .ok_or_else(|| unsupported("empty BIFF workbook"))?;
    if first.kind != BOF
        || u16_at(first.data, 0)? != BIFF8
        || u16_at(first.data, 2)? != WORKBOOK_GLOBALS
    {
        return Err(unsupported("only BIFF8 workbook globals are supported"));
    }
    if records.iter().any(|record| record.kind == FILEPASS) {
        return Err(crate::rejection::encryption(
            "encrypted BIFF workbooks are not supported",
        ));
    }

    let styles = styles::Styles::parse(&records)?;
    // Phonetic strings are read only for a workbook that shows one: most
    // East Asian workbooks store them without displaying any.
    let phonetic = {
        // As the worksheet reader, which passes over the records of a saved
        // custom view (UserSViewBegin to UserSViewEnd).
        let mut custom_view = false;
        records.iter().any(|record| {
            match record.kind {
                0x01aa => custom_view = true,
                0x01ab => custom_view = false,
                _ => {}
            }
            !custom_view
                && record.kind == 0x00ef
                && u16_at(record.data, 4).is_ok_and(|count| count != 0)
        })
    };
    let mut date1904 = false;
    let mut window_count = 0;
    let mut sheets = Vec::new();
    let mut shared_strings = Vec::new();
    let mut saw_sst = false;
    for (index, record) in records.iter().enumerate() {
        if record.kind == EOF {
            break;
        }
        match record.kind {
            views::WINDOW1 => views::read_window(record.data, &mut window_count)?,
            0x0022 => date1904 = u16_at(record.data, 0)? != 0,
            BOUNDSHEET8 => {
                if sheets.len() >= MAX_SHEETS {
                    return Err(crate::rejection::resource("too many BIFF worksheets"));
                }
                sheets.push(parse_bound_sheet(record.data)?);
            }
            SST => {
                if saw_sst {
                    return Err(unsupported("multiple BIFF shared string tables"));
                }
                let mut fragments = vec![record.data];
                let mut continued = index + 1;
                while let Some(next) = records.get(continued) {
                    if next.kind != CONTINUE {
                        break;
                    }
                    fragments.push(next.data);
                    continued += 1;
                }
                shared_strings = parse_sst_elements(&fragments, phonetic)?;
                saw_sst = true;
            }
            _ => {}
        }
    }
    if sheets.is_empty() {
        return Err(unsupported("BIFF workbook contains no sheets"));
    }

    let mut sheet_offsets = HashSet::with_capacity(sheets.len());
    if sheets
        .iter()
        .any(|sheet| !sheet_offsets.insert(sheet.offset))
    {
        return Err(unsupported("duplicate BIFF worksheet offsets"));
    }

    // Validate global rich-text references before allocating worksheet cells,
    // so model projection never meets an unresolvable run font.
    let mut resolved_styles = styles.resolve()?;
    for text in &shared_strings {
        text.validate_fonts(&resolved_styles)?;
    }

    let mut converted = Vec::new();
    let mut pending_chart_sheets = Vec::new();
    let mut skipped_non_worksheets = false;
    let mut incomplete_print_margins = false;
    let mut custom_views_omitted = false;
    let mut tabs = Vec::new();
    let mut conditional_theme = None;
    let mut dxfs = Vec::new();
    let mut table_styles = None;
    let mut filter_databases = None;
    let mut defined_names = None;
    let mut name_retention_budget = rich::MAX_MODEL_BYTES;
    let has_names = records
        .iter()
        .take_while(|record| record.kind != EOF)
        .any(|record| record.kind == 0x0018);
    for (tab, sheet) in sheets.into_iter().enumerate() {
        if sheet.sheet_type != 0 {
            // MS-XLS 2.4.28 BoundSheet8.dt: 1 macro sheet, 2 chart sheet, 6 VB
            // module. A VB module has no sheet content to display. Chart
            // sheets are projected (their charts are parsed once all
            // worksheets they reference are read). A macro sheet is a grid of
            // cells like a worksheet and keeps its tab (below).
            if sheet.sheet_type == 2 {
                pending_chart_sheets.push((converted.len(), sheet.offset));
                converted.push((
                    sheet.name,
                    SheetData {
                        visibility: sheet.visibility,
                        ..SheetData::default()
                    },
                ));
                tabs.push(tab);
                continue;
            }
            if sheet.sheet_type == 6 {
                skipped_non_worksheets = true;
                continue;
            }
            if sheet.sheet_type != 1 {
                return Err(crate::rejection::corrupt("unknown XLS sheet type"));
            }
        }
        let macro_sheet = sheet.sheet_type == 1;
        let mut data = parse_sheet(&records, &sheet, &shared_strings)?;
        if let Some(ext) = data.sheet_ext.as_deref() {
            if conditional_theme.is_none() {
                conditional_theme = Some((
                    theme::Colors::parse(&records)?,
                    conditional::Externs::parse(&records)?,
                ));
            }
            let (theme, _) = conditional_theme.as_ref().expect("parsed theme");
            data.tab_color = tab_color(ext, &styles, theme)?;
        }
        for (kind, record) in data.hyperlink_records.iter() {
            if kind == 0x01b8 {
                data.hyperlinks.push(hyperlinks::hlink(record)?);
            } else {
                hyperlinks::tooltip(record)?;
            }
        }
        if !data.formula_records.is_empty() {
            if conditional_theme.is_none() {
                conditional_theme = Some((
                    theme::Colors::parse(&records)?,
                    conditional::Externs::parse(&records)?,
                ));
            }
            let (_, externs) = conditional_theme.as_ref().expect("parsed theme");
            data.formulas =
                cell_formulas::project(data.formula_records.iter(), externs, macro_sheet)?;
        }
        if macro_sheet {
            show_macro_formulas(&mut data);
        }
        if has_names {
            if conditional_theme.is_none() {
                conditional_theme = Some((
                    theme::Colors::parse(&records)?,
                    conditional::Externs::parse(&records)?,
                ));
            }
            if defined_names.is_none() {
                let (_, externs) = conditional_theme.as_ref().expect("parsed theme");
                defined_names = Some(names::Names::parse(&records, externs)?);
            }
            data.defined_names = defined_names
                .as_ref()
                .expect("parsed names")
                .for_sheet(tab, &mut name_retention_budget)?;
        }
        if !data.validation_records.is_empty() {
            if conditional_theme.is_none() {
                conditional_theme = Some((
                    theme::Colors::parse(&records)?,
                    conditional::Externs::parse(&records)?,
                ));
            }
            let (_, externs) = conditional_theme.as_ref().expect("parsed theme");
            data.data_validations = validation::project(data.validation_records.iter(), externs)?;
        }
        if let Some(columns) = data.autofilter_info {
            if filter_databases.is_none() {
                filter_databases = Some(filters::Databases::parse(&records)?);
            }
            let range = filter_databases
                .as_ref()
                .expect("parsed filter databases")
                .range(tab)
                .ok_or_else(|| unsupported("BIFF AutoFilter lacks its filter database"))?;
            filters::check(range, columns, data.autofilter_criteria)?;
            data.auto_filter = Some(xlsx_model::CellRange { ..*range });
        }
        if !data.table_records.is_empty() {
            if conditional_theme.is_none() {
                conditional_theme = Some((
                    theme::Colors::parse(&records)?,
                    conditional::Externs::parse(&records)?,
                ));
            }
            if table_styles.is_none() {
                table_styles = Some(tables::Styles::parse(&records)?);
            }
            let (theme, _) = conditional_theme.as_ref().expect("parsed theme");
            let context = tables::Context {
                styles: &styles,
                theme,
            };
            data.tables = tables::project(
                &data.table_records,
                table_styles.as_mut().expect("parsed table styles"),
                &context,
                &mut dxfs,
            )?;
        }
        if !data.pivot_records.is_empty() {
            if conditional_theme.is_none() {
                conditional_theme = Some((
                    theme::Colors::parse(&records)?,
                    conditional::Externs::parse(&records)?,
                ));
            }
            if table_styles.is_none() {
                table_styles = Some(tables::Styles::parse(&records)?);
            }
            let (theme, _) = conditional_theme.as_ref().expect("parsed theme");
            let context = tables::Context {
                styles: &styles,
                theme,
            };
            data.pivot_tables = pivots::project(
                &data.pivot_records,
                table_styles.as_ref().expect("parsed table styles"),
                &context,
            )?;
        }
        if !data.conditional_records.is_empty() {
            if conditional_theme.is_none() {
                conditional_theme = Some((
                    theme::Colors::parse(&records)?,
                    conditional::Externs::parse(&records)?,
                ));
            }
            let (theme, externs) = conditional_theme.as_ref().expect("parsed theme");
            let context = conditional::Context {
                styles: &styles,
                theme,
                externs,
            };
            data.conditional_formats =
                conditional::project(&data.conditional_records, &context, &mut dxfs)?;
        }
        data.views.validate_count(window_count)?;
        for index in data.cell_styles.values() {
            styles.validate_xf(*index)?;
        }
        data.geometry.validate_styles(&styles)?;
        incomplete_print_margins |= data.print.incomplete_margins();
        custom_views_omitted |= data.custom_views_omitted;
        converted.push((sheet.name, data));
        tabs.push(tab);
    }
    if converted.is_empty() {
        return Err(unsupported(
            "BIFF workbook contains no supported worksheets",
        ));
    }
    resolved_styles.set_dxfs(dxfs);
    // Pictures, charts, shapes and conditional formatting are projected or
    // the workbook is rejected (below). External links are never evaluated;
    // their cached cell values are shown. Formula text is carried with the
    // cached results, as the XLSX model does. Print areas and titles are
    // defined names; page setup, headers and footers (including 2.4.136
    // HeaderFooter) only affect printing, which neither the XLSX model nor
    // its viewer has. Phonetic strings (ExtRst) display in the cells of the
    // PhoneticInfo ranges (see `direct`).
    let mut warnings: Vec<String> = Vec::new();
    // XFExt colors, indentation and gradient fills are projected; StyleExt
    // (2.4.270) only extends the cell-style gallery entries, which cells
    // reach through their XFs. Anything else fails closed.
    if styles.extensions_unrepresented() {
        return Err(unsupported(
            "XLS extended cell formatting is not representable",
        ));
    }
    if incomplete_print_margins {
        warnings.push("legacy-xls:incomplete-print-margins-omitted".into());
    }
    if custom_views_omitted {
        warnings.push("legacy-xls:saved-custom-views-omitted".into());
    }
    if skipped_non_worksheets {
        warnings.push("legacy-xls:non-worksheet-tabs-omitted".into());
    }
    // A worksheet that only carries the flag, without a dialog frame (Obj
    // ot 15), is projected as the grid it stores.
    if converted.iter().any(|(_, sheet)| sheet.dialog) {
        let frames: std::collections::BTreeSet<usize> = drawing_anchors::strict(&records)?
            .into_iter()
            .filter(|anchor| anchor.object_type == 15)
            .map(|anchor| anchor.sheet)
            .collect();
        for (tab, (_, sheet)) in tabs.iter().zip(&mut converted) {
            sheet.dialog &= frames.contains(tab);
        }
    }
    let filters: BTreeMap<usize, &xlsx_model::CellRange> = tabs
        .iter()
        .zip(&converted)
        .filter_map(|(&tab, (_, sheet))| sheet.auto_filter.as_ref().map(|range| (tab, range)))
        .collect();
    // The objects of a dialog sheet are its dialog frame and controls. The
    // model's dialog sheet (ECMA-376 18.3.1.34) has no drawing layer, so no
    // drawing of such a tab is prepared: its entry names no BoundSheet.
    let drawing_tabs: Vec<usize> = tabs
        .iter()
        .zip(&converted)
        .map(|(&tab, (_, sheet))| if sheet.dialog { usize::MAX } else { tab })
        .collect();
    let comment_texts = validate_direct_drawings(&records, &tabs, &drawing_tabs, &filters)?;
    let mut comment_budget = rich::MAX_MODEL_BYTES;
    for (&tab, (_, sheet)) in drawing_tabs.iter().zip(&mut converted) {
        if !sheet.notes.is_empty() {
            sheet.comments = comments::project(
                &sheet.notes,
                &records,
                |object| comment_texts.get(&(tab, object)).copied(),
                &mut comment_budget,
            )?;
        }
    }
    // Rectangles, text boxes, freeforms and their groups.
    let mut shapes = shapes::Shapes::prepare(&records, &drawing_tabs, &styles)?;
    let grouped_pictures = shapes.picture_indices();
    // Excel displays GDI+ metafiles with their short end-of-file record, so
    // their rasters are admitted as Excel draws them.
    let pictures = pictures::Pictures::prepare(
        &records,
        &drawing_tabs,
        crate::officeart::raster::Raster::ExcelMetafiles,
        &grouped_pictures,
    )
    .map_err(|error| format!("{error} (XLS picture)"))?;
    if pictures.has_unsupported_images() {
        return Err(unsupported("BIFF picture BLIP is not a supported image"));
    }
    let chart_reference_budget = std::cell::Cell::new(rich::MAX_MODEL_BYTES);
    let charts = chart::Charts::prepare(
        &records,
        &tabs,
        &styles,
        &converted,
        &shared_strings,
        &chart_reference_budget,
    )?;
    shapes.attach_images(&pictures)?;
    let mut chart_sheets = Vec::with_capacity(pending_chart_sheets.len());
    for &(index, offset) in &pending_chart_sheets {
        let start = records
            .binary_search_by_key(&offset, |record| record.offset)
            .map_err(|_| unsupported("BOUNDSHEET8 points outside the BIFF record stream"))?;
        chart_sheets.push((
            index,
            chart::chart_sheet(
                &records,
                start,
                &tabs,
                &styles,
                &converted,
                &shared_strings,
                &chart_reference_budget,
            )?,
        ));
    }
    for (index, chart_sheet) in chart_sheets {
        converted[index].1.chart_sheet = Some(chart_sheet);
    }
    let font = if !pictures.is_empty() || !charts.is_empty() || !shapes.is_empty() {
        styles.normal_font()
    } else {
        None
    };
    Ok(PreparedXls {
        sheets: converted,
        styles: resolved_styles,
        shared_strings,
        date1904,
        warnings,
        font,
        pictures,
        charts,
        shapes,
    })
}

/// Every sheet-anchored drawing object on a projected worksheet is an
/// embedded chart (MS-XLS 2.4.181 ot 5 with its chart substream), a picture
/// (ot 8 with a BLIP reference), a shape (line, rectangle, oval, arc, text
/// box, polygon or OfficeArt shape: `shapes`), a group (ot 0) of shapes and
/// pictures, a cell comment (ot 25, see `comments`), or a form control or a
/// picture that names no BLIP, which are not drawn. A grouped chart, a chart
/// without its data, or any other picture without a BLIP reference is
/// rejected with the reason. `shapes` reads each shape's properties.
///
/// Returns the stream offset of each comment object's TxO, by BoundSheet tab
/// and object identifier.
///
/// `sheets` are the tabs of every projected sheet and `tabs` those whose
/// drawings are drawn (a dialog sheet's are not, but their records are
/// still read).
fn validate_direct_drawings(
    records: &[Record<'_>],
    sheets: &[usize],
    tabs: &[usize],
    filters: &BTreeMap<usize, &xlsx_model::CellRange>,
) -> Result<BTreeMap<(usize, u16), usize>, String> {
    let projected: std::collections::BTreeSet<_> = tabs.iter().copied().collect();
    let mut comment_texts = BTreeMap::new();
    let mut default_blip: Option<bool> = None;
    for anchor in drawing_anchors::strict(records)? {
        // A form control is not drawn, but the TxO of its caption is part
        // of the sheet's records and must be one.
        if sheets.contains(&anchor.sheet) {
            let controls = std::iter::once((anchor.object_type, anchor.shape.as_ref())).chain(
                anchor
                    .members
                    .iter()
                    .map(|member| (member.object_type, member.shape.as_ref())),
            );
            for (kind, shape) in controls {
                if let Some(text) = shape
                    .filter(|_| shapes::form_control(kind))
                    .and_then(|shape| shape.text)
                {
                    shapes::txo_text(records, text)?;
                }
            }
        }
        if !projected.contains(&anchor.sheet) {
            continue;
        }
        // An AutoFilter's own column buttons (see `filters`): drawn by the
        // worksheet renderer from the projected range.
        if anchor.object_type == 20
            && anchor.object_flags & 0x100 != 0
            && filters.get(&anchor.sheet).is_some_and(|range| {
                filters::owns_button(range, anchor.from.column, anchor.from.row)
            })
        {
            continue;
        }
        // Read only when a picture names no BLIP of its own.
        let blank = anchor.blank_picture || anchor.members.iter().any(|m| m.blank_picture);
        let default_blip = match default_blip {
            Some(names) => names,
            None if blank => *default_blip.insert(shapes::default_names_blip(records)?),
            None => false,
        };
        admit_direct_object(&anchor, default_blip)?;
        if anchor.object_type == 25 {
            if let Some(text) = anchor.shape.as_ref().and_then(|shape| shape.text) {
                // Read whether or not a Note names the object.
                shapes::txo_text(records, text)?;
                comment_texts.insert((anchor.sheet, anchor.object_id), text);
            }
        }
    }
    Ok(comment_texts)
}

/// `default_blip`: the drawing group's defaults name a BLIP, which a picture
/// without its own `pib` takes (MS-ODRAW 2.3: an absent property has the
/// value of the defaults). Such a picture is not blank.
fn admit_direct_object(
    anchor: &drawing_anchors::DrawingAnchor,
    default_blip: bool,
) -> Result<(), String> {
    {
        match anchor.object_type {
            5 if anchor.chart.is_some() => {}
            5 => return Err(unsupported("BIFF chart object without its chart substream")),
            8 if anchor.picture.is_some() => {}
            // A picture object whose shape names no BLIP (`pib`, MS-ODRAW
            // 2.3.23.5): Excel draws nothing for it. `pictures` keeps only
            // anchors with a picture, so it produces no output.
            8 if anchor.blank_picture && !default_blip => {
                crate::rejection::skipped("BIFF picture object without a BLIP reference")
            }
            8 => return Err(unsupported("BIFF picture object without a BLIP reference")),
            kind if shapes::shape_object(kind) => {}
            0 => {
                for member in &anchor.members {
                    if shapes::form_control(member.object_type) {
                        crate::rejection::skipped("BIFF drawing object type is not projected");
                    } else if member.object_type == 8 && member.blank_picture && !default_blip {
                        crate::rejection::skipped("BIFF picture object without a BLIP reference");
                    } else if !shapes::shape_object(member.object_type)
                        && !(member.object_type == 8 && member.picture.is_some())
                    {
                        return Err(unsupported(format!(
                            "grouped BIFF drawing object type {} is not projected",
                            member.object_type
                        )));
                    }
                }
            }
            // A cell comment: its Note is the model's comment.
            25 => {}
            // A form control has no counterpart in the model.
            kind if shapes::form_control(kind) => {
                crate::rejection::skipped("BIFF drawing object type is not projected");
            }
            kind => {
                return Err(unsupported(format!(
                    "BIFF drawing object type {kind} is not projected"
                )))
            }
        }
    }
    Ok(())
}

#[cfg(test)]
mod direct_drawing_tests {
    use super::drawing_anchors::{CellCorner, DrawingAnchor};

    #[test]
    fn direct_objects_are_charts_with_data_or_referenced_pictures() {
        let corner = CellCorner {
            column: 0,
            row: 0,
            dx: 0,
            dy: 0,
        };
        let anchor = |object_type, chart, picture| DrawingAnchor {
            sheet: 0,
            shape_id: 1,
            shape_flags: 0,
            object_id: 1,
            object_type,
            object_flags: 0,
            group_depth: 1,
            order: 1,
            shape: None,
            members: Vec::new(),
            behavior: 0,
            from: corner,
            to: corner,
            picture,
            blank_picture: false,
            chart,
        };
        let picture = || {
            Some(super::drawing_anchors::PictureReference {
                store_index: 1,
                crop: [0; 4],
                rotation: 0,
                clipboard_format: 0,
                auto_picture: false,
            })
        };
        use crate::rejection::{take_best_effort, BestEffort};
        take_best_effort();
        assert!(super::admit_direct_object(&anchor(5, Some((1, 2)), None), false).is_ok());
        assert!(super::admit_direct_object(&anchor(8, None, picture()), false).is_ok());
        // A comment object is its cell's note, not a drawing; lines, ovals,
        // arcs and OfficeArt shapes are shapes.
        for kind in [25, 1, 2, 3, 4, 6, 9, 30] {
            assert!(super::admit_direct_object(&anchor(kind, None, None), false).is_ok());
        }
        assert!(take_best_effort().is_empty());
        // A form control is not drawn.
        for kind in [7, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20] {
            assert!(super::admit_direct_object(&anchor(kind, None, None), false).is_ok());
            assert_eq!(
                take_best_effort(),
                [(
                    BestEffort::Skipped,
                    "BIFF drawing object type is not projected"
                )]
            );
        }
        // A picture object that names no BLIP is not drawn, as in Excel;
        // any other picture without a reference still rejects.
        let mut blank = anchor(8, None, None);
        blank.blank_picture = true;
        // Defaults that name a BLIP give it a picture: not blank.
        assert!(super::admit_direct_object(&blank, true)
            .unwrap_err()
            .contains("without a BLIP reference"));
        assert!(super::admit_direct_object(&blank, false).is_ok());
        assert_eq!(
            take_best_effort(),
            [(
                BestEffort::Skipped,
                "BIFF picture object without a BLIP reference"
            )]
        );
        for (kind, chart, expected) in [
            (5, None, "without its chart substream"),
            (8, None, "without a BLIP reference"),
            (10, None, "type 10 is not projected"),
        ] {
            let error = super::admit_direct_object(&anchor(kind, chart, None), false).unwrap_err();
            assert!(error.contains(expected), "{expected}: {error}");
        }
        // Group members: shapes and pictures are drawn, a form control is
        // not, a chart cannot be grouped.
        let member = |object_type, picture| super::drawing_anchors::GroupMember {
            order: 2,
            shape_id: 2,
            shape_flags: 0xa02,
            object_id: 2,
            object_type,
            anchor: [0, 0, 1, 1],
            groups: Vec::new(),
            shape: None,
            picture,
            blank_picture: false,
        };
        let mut group = anchor(0, None, None);
        group.members = vec![member(3, None), member(8, picture()), member(11, None)];
        assert!(super::admit_direct_object(&group, false).is_ok());
        assert_eq!(
            take_best_effort(),
            [(
                BestEffort::Skipped,
                "BIFF drawing object type is not projected"
            )]
        );
        group.members = vec![member(8, None)];
        assert!(super::admit_direct_object(&group, false)
            .unwrap_err()
            .contains("grouped BIFF drawing object type 8"));
        group.members[0].blank_picture = true;
        assert!(super::admit_direct_object(&group, true)
            .unwrap_err()
            .contains("grouped BIFF drawing object type 8"));
        assert!(super::admit_direct_object(&group, false).is_ok());
        assert_eq!(
            take_best_effort(),
            [(
                BestEffort::Skipped,
                "BIFF picture object without a BLIP reference"
            )]
        );
        group.members = vec![member(5, None)];
        assert!(super::admit_direct_object(&group, false)
            .unwrap_err()
            .contains("grouped BIFF drawing object type 5"));
    }
}

/// MS-XLS 2.4.259 SheetExt: icvPlain (0x7F = no color), refined by the
/// SheetExtOptional CFColor when its icvPlain12 agrees with icvPlain.
fn tab_color(
    data: &[u8],
    styles: &styles::Styles<'_>,
    theme: &theme::Colors,
) -> Result<Option<String>, String> {
    let size = u32_at(data, 12)?;
    if u16_at(data, 0)? != 0x0862 || !matches!((size, data.len()), (20, 20) | (40, 40)) {
        return Err(unsupported("invalid BIFF sheet extension"));
    }
    let icv = (u32_at(data, 16)? & 0x7f) as u16;
    if icv == 0x7f {
        return Ok(None);
    }
    if size == 40 && (u32_at(data, 20)? & 0x7f) as u16 == icv {
        return conditional::cf_color(data, 24, styles, theme).map(Some);
    }
    Ok(Some(styles.chart_color(icv).ok_or_else(|| {
        unsupported("invalid BIFF sheet tab color")
    })?))
}

fn validate_direct_retention(records: &[Record<'_>]) -> Result<(), String> {
    const MAX_DIRECT_NEUTRAL_BYTES: usize = 256 * 1024 * 1024;
    const MAX_DIRECT_CELLS: usize = 1_000_000;
    const MAX_DIRECT_ROWS: usize = 1_000_000;
    let mut cells = 0usize;
    let mut rows = 0usize;
    let mut decoded_text_bytes = 0usize;
    for record in records {
        match record.kind {
            NUMBER | RK | LABELSST | LABEL | BOOLERR | FORMULA | 0x0201 => {
                cells = cells.saturating_add(1)
            }
            MULRK => cells = cells.saturating_add(record.data.len().saturating_sub(6) / 6),
            0x00be => cells = cells.saturating_add(record.data.len().saturating_sub(6) / 2),
            0x0208 => rows = rows.saturating_add(1),
            _ => {}
        }
        let chars = match record.kind {
            LABEL => record.data.get(6..8),
            STRING => record.data.get(..2),
            _ => None,
        };
        if let Some(chars) = chars {
            let units = usize::from(u16::from_le_bytes([chars[0], chars[1]]));
            decoded_text_bytes = decoded_text_bytes.saturating_add(units.saturating_mul(3));
        }
    }
    let possible_rows = rows.saturating_add(cells);
    if cells > MAX_DIRECT_CELLS || possible_rows > MAX_DIRECT_ROWS {
        return Err(crate::rejection::resource(
            "XLS direct neutral entry-count limit exceeded",
        ));
    }
    // Logical payload accounting only; allocator bookkeeping is intentionally
    // excluded and independently bounded by the entry-count limits above.
    // UTF-16 source units may expand to three UTF-8 bytes; count that decoded
    // upper bound separately before allocating LABEL/formula STRING values.
    let cell_bytes = std::mem::size_of::<u16>()
        + std::mem::size_of::<CellValue>()
        + std::mem::size_of::<((u16, u16), u16)>();
    let row_bytes = std::mem::size_of::<u16>() + std::mem::size_of::<BTreeMap<u16, CellValue>>();
    let retained = cells
        .checked_mul(cell_bytes)
        .and_then(|value| value.checked_add(possible_rows.checked_mul(row_bytes)?))
        .and_then(|value| value.checked_add(decoded_text_bytes))
        .ok_or_else(|| crate::rejection::resource("XLS direct neutral retention size overflow"))?;
    if retained > MAX_DIRECT_NEUTRAL_BYTES {
        return Err(crate::rejection::resource(
            "XLS direct neutral retention budget exceeded",
        ));
    }
    Ok(())
}

#[derive(Clone, Copy)]
struct Record<'a> {
    kind: u16,
    offset: usize,
    data: &'a [u8],
}

fn records(bytes: &[u8]) -> Result<Vec<Record<'_>>, String> {
    let mut output = Vec::new();
    let mut offset = 0usize;
    while offset < bytes.len() {
        if output.len() >= MAX_RECORDS {
            return Err(crate::rejection::resource("too many BIFF records"));
        }
        if bytes.len() - offset < 4 {
            return if bytes[offset..].iter().all(|byte| *byte == 0) {
                Ok(output)
            } else {
                Err(unsupported("truncated BIFF record header"))
            };
        }
        let kind = u16_at(bytes, offset)?;
        let size = u16_at(bytes, offset + 2)? as usize;
        if kind == 0 && size == 0 {
            return if bytes[offset..].iter().all(|byte| *byte == 0) {
                Ok(output)
            } else {
                Err(unsupported("unexpected zero BIFF record"))
            };
        }
        let end = offset
            .checked_add(4 + size)
            .ok_or_else(|| unsupported("BIFF record range overflow"))?;
        let data = bytes
            .get(offset + 4..end)
            .ok_or_else(|| unsupported("truncated BIFF record"))?;
        output.push(Record { kind, offset, data });
        offset = end;
    }
    Ok(output)
}

fn parse_bound_sheet(data: &[u8]) -> Result<BoundSheet, String> {
    if data.len() < 8 {
        return Err(unsupported("truncated BOUNDSHEET8 record"));
    }
    let offset = usize::try_from(u32_at(data, 0)?)
        .map_err(|_| unsupported("BIFF sheet offset is too large"))?;
    let sheet_type = data[5];
    // MS-XLS 2.4.28: hsState occupies two bits; the other six MUST be ignored.
    let visibility = match data[4] & 3 {
        0 => SheetVisibility::Visible,
        1 => SheetVisibility::Hidden,
        2 => SheetVisibility::VeryHidden,
        _ => return Err(unsupported("invalid BIFF sheet visibility")),
    };
    let chars = data[6] as usize;
    let high_byte = (data[7] & 0x01) != 0;
    let name = decode_biff_chars(data, 8, chars, high_byte)?.0;
    if name.is_empty() {
        return Err(unsupported("empty BIFF sheet name"));
    }
    Ok(BoundSheet {
        offset,
        name,
        sheet_type,
        visibility,
    })
}

#[cfg(test)]
fn parse_sst(fragments: &[&[u8]]) -> Result<Vec<String>, String> {
    Ok(parse_sst_elements(fragments, false)?
        .into_iter()
        .map(|s| s.text)
        .collect())
}

/// `phonetic` reads each string's ExtRst (its phonetic string); otherwise
/// that data is passed over.
fn parse_sst_elements(fragments: &[&[u8]], phonetic: bool) -> Result<Vec<rich::Text>, String> {
    let total_bytes = fragments.iter().try_fold(0usize, |total, fragment| {
        total
            .checked_add(fragment.len())
            .ok_or_else(|| unsupported("BIFF shared string table size overflow"))
    })?;
    let mut cursor = SstCursor::new(fragments);
    let counts = cursor.read_fixed(8, "truncated SST record")?;
    let unique = usize::try_from(u32_at(counts, 4)?)
        .map_err(|_| unsupported("BIFF shared string count is too large"))?;
    // Resource policy, separate from BIFF's cell/record limits. Retain only the
    // neutral text/run table here; model expansion is charged at projection.
    if unique > 1_000_000 || unique > total_bytes.saturating_sub(8) / 3 {
        return Err(crate::rejection::resource("too many BIFF shared strings"));
    }
    let mut retention_budget = rich::MAX_MODEL_BYTES;
    retention_budget = retention_budget
        .checked_sub(
            unique
                .checked_mul(std::mem::size_of::<rich::Text>())
                .ok_or_else(|| {
                    crate::rejection::resource("BIFF shared string retention size overflow")
                })?,
        )
        .ok_or_else(|| {
            crate::rejection::resource("BIFF shared string retention budget exceeded")
        })?;
    let mut strings = Vec::new();
    strings.try_reserve_exact(unique).map_err(|_| {
        crate::rejection::resource("BIFF shared string retention allocation failed")
    })?;
    let extra_slots = strings.capacity().saturating_sub(unique);
    retention_budget = retention_budget
        .checked_sub(
            extra_slots
                .checked_mul(std::mem::size_of::<rich::Text>())
                .ok_or_else(|| {
                    crate::rejection::resource("BIFF shared string retention size overflow")
                })?,
        )
        .ok_or_else(|| {
            crate::rejection::resource("BIFF shared string retention budget exceeded")
        })?;
    let mut run_budget = 1_000_000usize;
    for _ in 0..unique {
        let header = cursor.read_fixed(3, "split or truncated BIFF string header")?;
        let header_fragment = cursor.fragment;
        let chars = u16_at(header, 0)? as usize;
        let flags = header[2];
        let rich_runs = if (flags & 0x08) != 0 {
            let count = cursor.read_fixed(2, "split or truncated BIFF rich string header")?;
            u16_at(count, 0)? as usize
        } else {
            0
        };
        let ext_size = if (flags & 0x04) != 0 {
            let count = cursor.read_fixed(4, "split or truncated BIFF extended string header")?;
            usize::try_from(u32_at(count, 0)?)
                .map_err(|_| unsupported("BIFF extended string data is too large"))?
        } else {
            0
        };
        if cursor.fragment != header_fragment || ext_size > i32::MAX as usize {
            return Err(unsupported(
                "split BIFF string header or negative extension size",
            ));
        }
        run_budget = run_budget
            .checked_sub(rich_runs)
            .ok_or_else(|| crate::rejection::resource("BIFF rich-text run budget exceeded"))?;
        let units = cursor.read_characters(chars, (flags & 0x01) != 0)?;
        let mut runs = Vec::with_capacity(rich_runs);
        for _ in 0..rich_runs {
            // Unlike continued character data, formatting bytes have no
            // compression option. Keep the variable-field cursor separate.
            let bytes = cursor.read_variable_four()?;
            runs.push((u16_at(&bytes, 0)?, u16_at(&bytes, 2)?));
        }
        let value = rich::Text::new(&units, &runs)?;
        let value = if phonetic && ext_size != 0 {
            // The extension is part of the SST the fragments hold, which
            // bounds this buffer.
            if ext_size > total_bytes {
                return Err(unsupported("truncated BIFF rich or extended string data"));
            }
            value.with_phonetic(&units, &cursor.read_variable(ext_size)?)?
        } else {
            cursor.skip_variable(ext_size)?;
            value
        };
        retention_budget = retention_budget
            .checked_sub(value.retained_bytes()?)
            .ok_or_else(|| {
                crate::rejection::resource("BIFF shared string retention budget exceeded")
            })?;
        strings.push(value);
    }
    Ok(strings)
}

struct SstCursor<'a, 'b> {
    fragments: &'a [&'b [u8]],
    fragment: usize,
    offset: usize,
}

impl<'a, 'b> SstCursor<'a, 'b> {
    fn new(fragments: &'a [&'b [u8]]) -> Self {
        Self {
            fragments,
            fragment: 0,
            offset: 0,
        }
    }

    /// SST non-variable fields cannot straddle BIFF record boundaries.
    fn read_fixed(&mut self, count: usize, message: &str) -> Result<&'b [u8], String> {
        self.advance_empty_fragments();
        let fragment = self
            .fragments
            .get(self.fragment)
            .ok_or_else(|| unsupported(message))?;
        let end = self
            .offset
            .checked_add(count)
            .ok_or_else(|| unsupported("BIFF shared string offset overflow"))?;
        let bytes = fragment
            .get(self.offset..end)
            .ok_or_else(|| unsupported(message))?;
        self.offset = end;
        Ok(bytes)
    }

    /// [MS-XLS] 2.5.293 permits the character array to cross CONTINUE records.
    /// Each continued character fragment starts with its own compression flag.
    fn read_characters(
        &mut self,
        mut remaining: usize,
        mut high_byte: bool,
    ) -> Result<Vec<u16>, String> {
        let mut output = Vec::with_capacity(remaining);
        while remaining > 0 {
            if self.current_fragment_exhausted() {
                self.fragment += 1;
                self.offset = 0;
                let option = *self
                    .fragments
                    .get(self.fragment)
                    .and_then(|fragment| fragment.first())
                    .ok_or_else(|| unsupported("truncated continued BIFF string"))?;
                if option > 1 {
                    return Err(unsupported(
                        "invalid continued BIFF string compression flag",
                    ));
                }
                high_byte = option == 1;
                self.offset = 1;
            }

            let fragment = self
                .fragments
                .get(self.fragment)
                .ok_or_else(|| unsupported("truncated continued BIFF string"))?;
            let width = if high_byte { 2 } else { 1 };
            let available_bytes = fragment.len() - self.offset;
            if high_byte && remaining > available_bytes / 2 && !available_bytes.is_multiple_of(2) {
                return Err(unsupported(
                    "continued BIFF Unicode string splits a double-byte character",
                ));
            }
            let take = remaining.min(available_bytes / width);
            if take == 0 {
                return Err(unsupported("empty continued BIFF string fragment"));
            }
            let byte_count = take * width;
            let bytes = &fragment[self.offset..self.offset + byte_count];
            if high_byte {
                let units = bytes
                    .as_chunks::<2>()
                    .0
                    .iter()
                    .map(|chunk| u16::from_le_bytes([chunk[0], chunk[1]]));
                output.extend(units);
            } else {
                output.extend(bytes.iter().map(|byte| u16::from(*byte)));
            }
            self.offset += byte_count;
            remaining -= take;
        }
        Ok(output)
    }

    fn read_variable_four(&mut self) -> Result<[u8; 4], String> {
        let mut result = [0; 4];
        for byte in &mut result {
            *byte = self.read_fixed(1, "truncated BIFF format run")?[0];
        }
        Ok(result)
    }

    /// The next `remaining` bytes of a variable field, which may cross
    /// CONTINUE records without a compression flag.
    fn read_variable(&mut self, mut remaining: usize) -> Result<Vec<u8>, String> {
        let mut output = Vec::with_capacity(remaining);
        while remaining > 0 {
            self.advance_empty_fragments();
            let fragment = self
                .fragments
                .get(self.fragment)
                .ok_or_else(|| unsupported("truncated BIFF rich or extended string data"))?;
            let take = remaining.min(fragment.len() - self.offset);
            output.extend_from_slice(&fragment[self.offset..self.offset + take]);
            self.offset += take;
            remaining -= take;
        }
        Ok(output)
    }

    fn skip_variable(&mut self, mut remaining: usize) -> Result<(), String> {
        while remaining > 0 {
            self.advance_empty_fragments();
            let fragment = self
                .fragments
                .get(self.fragment)
                .ok_or_else(|| unsupported("truncated BIFF rich or extended string data"))?;
            let take = remaining.min(fragment.len() - self.offset);
            self.offset += take;
            remaining -= take;
        }
        Ok(())
    }

    fn advance_empty_fragments(&mut self) {
        while self.current_fragment_exhausted() && self.fragment < self.fragments.len() {
            self.fragment += 1;
            self.offset = 0;
        }
    }

    fn current_fragment_exhausted(&self) -> bool {
        self.fragments
            .get(self.fragment)
            .is_none_or(|fragment| self.offset == fragment.len())
    }
}

fn parse_biff_string(data: &[u8]) -> Result<(String, usize), String> {
    let chars = u16_at(data, 0)? as usize;
    let flags = *data
        .get(2)
        .ok_or_else(|| unsupported("truncated BIFF string flags"))?;
    let high_byte = (flags & 0x01) != 0;
    let rich_runs = if (flags & 0x08) != 0 {
        u16_at(data, 3)? as usize
    } else {
        0
    };
    let ext_size_offset = 3 + usize::from((flags & 0x08) != 0) * 2;
    let ext_size = if (flags & 0x04) != 0 {
        usize::try_from(u32_at(data, ext_size_offset)?)
            .map_err(|_| unsupported("BIFF extended string data is too large"))?
    } else {
        0
    };
    let chars_offset = ext_size_offset + usize::from((flags & 0x04) != 0) * 4;
    let (value, char_bytes) = decode_biff_chars(data, chars_offset, chars, high_byte)?;
    let consumed = chars_offset
        .checked_add(char_bytes)
        .and_then(|value| value.checked_add(rich_runs * 4))
        .and_then(|value| value.checked_add(ext_size))
        .ok_or_else(|| unsupported("BIFF string size overflow"))?;
    if consumed > data.len() {
        return Err(unsupported("truncated BIFF rich or extended string data"));
    }
    Ok((value, consumed))
}

fn decode_biff_chars(
    data: &[u8],
    offset: usize,
    chars: usize,
    high_byte: bool,
) -> Result<(String, usize), String> {
    let byte_count = chars
        .checked_mul(if high_byte { 2 } else { 1 })
        .ok_or_else(|| unsupported("BIFF string size overflow"))?;
    let bytes = data
        .get(offset..offset + byte_count)
        .ok_or_else(|| unsupported("truncated BIFF string"))?;
    let value = if high_byte {
        let units = bytes
            .as_chunks::<2>()
            .0
            .iter()
            .map(|chunk| u16::from_le_bytes([chunk[0], chunk[1]]));
        char::decode_utf16(units)
            .map(|value| value.unwrap_or('\u{fffd}'))
            .collect()
    } else {
        bytes.iter().map(|byte| char::from(*byte)).collect()
    };
    Ok((value, byte_count))
}

/// A macro sheet (MS-XLS 2.1.7.20.3) is a grid whose window shows formulas
/// (2.4.346 Window2 fDspFmlaRt), as Excel creates it. Excel draws and prints
/// each formula cell of such a sheet as `=` and its formula text; the model
/// has no formula view, so those cells carry that text as their value. A
/// member of a shared or array formula other than its anchor has no formula
/// text of its own (see `cell_formulas`) and keeps its cached value.
fn show_macro_formulas(data: &mut SheetData) {
    if !data.views.displays_formulas() {
        return;
    }
    for (&(row, column), text) in &data.formulas {
        if let Some(value) = data.rows.get_mut(&row).and_then(|row| row.get_mut(&column)) {
            *value = CellValue::Text(format!("={text}"));
        }
    }
}

fn parse_sheet(
    all_records: &[Record<'_>],
    sheet: &BoundSheet,
    shared_strings: &[rich::Text],
) -> Result<SheetData, String> {
    let start_index = all_records
        .binary_search_by_key(&sheet.offset, |record| record.offset)
        .map_err(|_| unsupported("BOUNDSHEET8 points outside the BIFF record stream"))?;
    let bof = all_records[start_index];
    let expected = if sheet.sheet_type == 1 {
        MACRO_SHEET
    } else {
        WORKSHEET
    };
    if bof.kind != BOF || u16_at(bof.data, 0)? != BIFF8 || u16_at(bof.data, 2)? != expected {
        return Err(unsupported(
            "BOUNDSHEET8 does not point to a BIFF8 worksheet",
        ));
    }
    let mut output = SheetData {
        visibility: sheet.visibility,
        ..SheetData::default()
    };
    let mut cell_count = 0usize;
    let mut pending_formula_string = None;
    let mut nested_substreams = 0usize;
    let mut found_eof = false;
    let mut custom_view = false;
    let mut previous_kind = 0u16;
    let mut pivot_continues = false;
    let mut filter_continues = 0u64;
    for record in &all_records[start_index + 1..] {
        let prior_kind = std::mem::replace(&mut previous_kind, record.kind);
        // AutoFilter12 (2.4.7): one ContinueFrt12 follows per criterion and
        // per date grouping.
        if filter_continues != 0 {
            // ContinueFrt12 (2.4.62): its FrtRefHeader, then the item.
            if record.kind != 0x087f || record.data.len() <= 12 || u16_at(record.data, 0)? != 0x087f
            {
                return Err(crate::rejection::corrupt("invalid BIFF AutoFilter record"));
            }
            filter_continues -= 1;
        }
        // PIVOTIVD, PIVOTPI and PIVOTLI (2.1.7.20.5) continue their record.
        let pivot_continue = record.kind == CONTINUE && pivot_continues;
        pivot_continues = pivots::continued(record.kind) || pivot_continue;
        // [MS-XLS] 2.1.7: an embedded chart has its own BOF/EOF
        // substream. Its records are not worksheet cells or geometry.
        if matches!(record.kind, BOF | EOF) && pending_formula_string.is_some() {
            return Err(unsupported(
                "BIFF formula string result lacks its STRING record",
            ));
        }
        if record.kind == BOF {
            nested_substreams += 1;
            continue;
        }
        if record.kind == EOF {
            if nested_substreams != 0 {
                nested_substreams -= 1;
                continue;
            }
            found_eof = true;
            break;
        }
        if nested_substreams != 0 {
            continue;
        }
        // [MS-XLS] 2.1.7.20.6 CUSTOMVIEW: its print settings belong
        // to a saved view, not the currently displayed worksheet.
        if record.kind == 0x01aa {
            if custom_view {
                return Err(unsupported("nested BIFF custom view"));
            }
            custom_view = true;
            output.custom_views_omitted = true;
            continue;
        }
        if record.kind == 0x01ab {
            if !custom_view {
                return Err(unsupported("orphan BIFF custom view end"));
            }
            custom_view = false;
            continue;
        }
        if custom_view {
            continue;
        }
        // [MS-XLS] 2.1.7.20.6: FORMULA = [Uncalced] Formula [Array / Table /
        // ShrFmla / SUB] [String *Continue] -- the cached string result may
        // follow the formula's Array, Table or ShrFmla record.
        let formula_part = prior_kind == FORMULA && matches!(record.kind, 0x0221 | 0x0236 | 0x04bc);
        if record.kind != STRING && !formula_part && pending_formula_string.is_some() {
            return Err(unsupported(
                "BIFF formula string result lacks its STRING record",
            ));
        }
        if matches!(
            record.kind,
            NUMBER | RK | LABELSST | LABEL | BOOLERR | FORMULA | 0x0201
        ) {
            let position = cell_position(record.data)?;
            output.cell_styles.insert(position, u16_at(record.data, 4)?);
        }
        output.geometry.read(record)?;
        output.print.read(record)?;
        output.views.read(record)?;
        if record.kind == 0x0208 {
            output.rows.entry(u16_at(record.data, 0)?).or_default();
        }
        match record.kind {
            0x0201 => {
                let (row, column) = cell_position(record.data)?;
                insert_cell(&mut output, row, column, CellValue::Blank, &mut cell_count)?;
            }
            0x00be => parse_mul_blank(record.data, &mut output, &mut cell_count)?,
            NUMBER => {
                let (row, column) = cell_position(record.data)?;
                insert_cell(
                    &mut output,
                    row,
                    column,
                    CellValue::Number(f64_at(record.data, 6)?),
                    &mut cell_count,
                )?;
            }
            RK => {
                let (row, column) = cell_position(record.data)?;
                insert_cell(
                    &mut output,
                    row,
                    column,
                    CellValue::Number(decode_rk(u32_at(record.data, 6)?)),
                    &mut cell_count,
                )?;
            }
            MULRK => parse_mul_rk(record.data, &mut output, &mut cell_count)?,
            LABELSST => {
                let (row, column) = cell_position(record.data)?;
                let index = usize::try_from(u32_at(record.data, 6)?)
                    .map_err(|_| unsupported("BIFF shared string index is too large"))?;
                shared_strings
                    .get(index)
                    .ok_or_else(|| unsupported("BIFF shared string index is out of range"))?;
                insert_cell(
                    &mut output,
                    row,
                    column,
                    CellValue::SharedString(index),
                    &mut cell_count,
                )?;
            }
            LABEL => {
                let (row, column) = cell_position(record.data)?;
                let (value, _) = parse_biff_string(
                    record
                        .data
                        .get(6..)
                        .ok_or_else(|| unsupported("truncated LABEL record"))?,
                )?;
                insert_cell(
                    &mut output,
                    row,
                    column,
                    CellValue::Text(value),
                    &mut cell_count,
                )?;
            }
            BOOLERR => {
                let (row, column) = cell_position(record.data)?;
                let value = *record
                    .data
                    .get(6)
                    .ok_or_else(|| unsupported("truncated BOOLERR record"))?;
                let is_error = *record
                    .data
                    .get(7)
                    .ok_or_else(|| unsupported("truncated BOOLERR record"))?
                    != 0;
                let value = if is_error {
                    CellValue::Error(bes_error_text(value).into())
                } else {
                    CellValue::Bool(value != 0)
                };
                insert_cell(&mut output, row, column, value, &mut cell_count)?;
            }
            FORMULA => {
                output.formula_records.push(record.kind, record.data)?;
                let (row, column) = cell_position(record.data)?;
                match formula_cached_value(record.data)? {
                    FormulaResult::Value(value) => {
                        insert_cell(&mut output, row, column, value, &mut cell_count)?;
                    }
                    FormulaResult::String => pending_formula_string = Some((row, column)),
                    FormulaResult::Empty => {
                        insert_cell(&mut output, row, column, CellValue::Blank, &mut cell_count)?;
                    }
                }
            }
            STRING => {
                if let Some((row, column)) = pending_formula_string.take() {
                    let (value, _) = parse_biff_string(record.data)?;
                    insert_cell(
                        &mut output,
                        row,
                        column,
                        CellValue::Text(value),
                        &mut cell_count,
                    )?;
                }
            }
            MERGEDCELLS => parse_merged_cells(record.data, &mut output.merged)?,
            0x01b0 | 0x01b1 | 0x0879 | 0x087a | 0x087b => {
                output.conditional_records.push(record.kind, record.data)?
            }
            0x01b8 | 0x0800 => output.hyperlink_records.push(record.kind, record.data)?,
            0x009d => output.autofilter_info = Some(u16_at(record.data, 0)?),
            // FilterMode (2.4.117, empty), AutoFilter (2.4.6: iEntry, flags
            // and two 10-byte DOPERs) and AutoFilter12 (2.4.7, after its
            // FrtRefHeader): their criteria are not drawn, their framing is
            // still checked.
            0x009b | 0x009e | 0x087e => {
                let framed = match record.kind {
                    0x009b => record.data.is_empty(),
                    0x009e => filters::criteria_framed(record.data),
                    // FrtRefHeader, then the fixed fields through guidSview
                    // and rgb: nothing for criteria (ft 0), a DXFN12NoCB
                    // for a cell or font color (1, 2), an AF12CellIcon (3).
                    _ => {
                        record.data.len() >= 60
                            && u16_at(record.data, 0)? == 0x087e
                            && match u32_at(record.data, 18)? {
                                0 => true,
                                // At least the DXFN header (flags).
                                1 | 2 => record.data.len() >= 66,
                                3 => record.data.len() >= 68,
                                _ => false,
                            }
                    }
                };
                if !framed {
                    return Err(crate::rejection::corrupt("invalid BIFF AutoFilter record"));
                }
                if record.kind == 0x087e && u32_at(record.data, 18)? == 0 {
                    // cCriteria and cDateGroupings (ignored unless ft is
                    // zero), after iEntry, fHideArrow, ft and cft.
                    filter_continues =
                        u64::from(u32_at(record.data, 26)?) + u64::from(u32_at(record.data, 30)?);
                }
                output.autofilter_criteria = true;
            }
            0x04bc | 0x0221 | 0x0236 => output.formula_records.push(record.kind, record.data)?,
            // PhoneticInfo: phs (the default format of new phonetic
            // strings), then the SqRef of the cells that show theirs. ROW and
            // COLINFO fPhonetic only say that some cell of the row shows one
            // and what a new cell of the column does.
            0x00ef => {
                let count = usize::from(u16_at(record.data, 4)?);
                if record.data.len() != 6 + count * 8 {
                    return Err(crate::rejection::corrupt("invalid BIFF phonetic ranges"));
                }
                for index in 0..count {
                    let at = 6 + index * 8;
                    let range = [
                        u16_at(record.data, at)?,
                        u16_at(record.data, at + 2)?,
                        u16_at(record.data, at + 4)?,
                        u16_at(record.data, at + 6)?,
                    ];
                    if range[0] > range[1] || range[2] > range[3] || range[3] > 255 {
                        return Err(crate::rejection::corrupt("invalid BIFF phonetic ranges"));
                    }
                    if output.phonetic_ranges.len() >= MAX_PHONETIC_RANGES {
                        return Err(crate::rejection::resource("too many BIFF phonetic ranges"));
                    }
                    output.phonetic_ranges.push(range);
                }
            }
            0x01b2 | 0x01be => output.validation_records.push(record.kind, record.data)?,
            0x0081 => output.dialog = u16_at(record.data, 0)? & 0x0010 != 0,
            0x001c => output.notes.push(record.data)?,
            0x0862 => {
                if output.sheet_ext.replace(record.data.to_vec()).is_some() {
                    return Err(unsupported("duplicate BIFF sheet extension"));
                }
            }
            0x0871 | 0x0872 | 0x0877 | 0x0878 => {
                output.table_records.push(record.kind, record.data)?
            }
            // ContinueFrt11 (2.4.60) of a table record is not reassembled.
            0x0875 => return Err(unsupported("continued XLS table record")),
            kind if pivots::RECORDS.contains(&kind) || pivot_continue => {
                output.pivot_records.push(kind, record.data)?
            }
            // A continued conditional formatting record is not reassembled.
            CONTINUE
                if !output.conditional_records.is_empty()
                    && matches!(prior_kind, 0x01b0 | 0x01b1 | 0x0879 | 0x087a | 0x087b) =>
            {
                return Err(unsupported("continued XLS conditional formatting record"));
            }
            FILEPASS => return Err(crate::rejection::encryption("encrypted BIFF worksheet")),
            _ => {}
        }
    }
    if !found_eof || custom_view {
        return Err(unsupported("unterminated BIFF worksheet substream"));
    }
    Ok(output)
}

fn insert_cell(
    sheet: &mut SheetData,
    row: u16,
    column: u16,
    value: CellValue,
    count: &mut usize,
) -> Result<(), String> {
    if column > 255 {
        return Err(unsupported("BIFF cell column exceeds the BIFF8 limit"));
    }
    let row_values = sheet.rows.entry(row).or_default();
    if row_values.insert(column, value).is_none() {
        *count += 1;
        if *count > MAX_CELLS {
            return Err(crate::rejection::resource("too many BIFF worksheet cells"));
        }
    }
    Ok(())
}

fn parse_mul_rk(data: &[u8], sheet: &mut SheetData, count: &mut usize) -> Result<(), String> {
    if data.len() < 12 || !(data.len() - 6).is_multiple_of(6) {
        return Err(unsupported("invalid MULRK record"));
    }
    let row = u16_at(data, 0)?;
    let first_column = u16_at(data, 2)?;
    let last_column = u16_at(data, data.len() - 2)?;
    let values = (data.len() - 6) / 6;
    if last_column < first_column || usize::from(last_column - first_column) + 1 != values {
        return Err(unsupported("inconsistent MULRK column range"));
    }
    for index in 0..values {
        let column = first_column
            .checked_add(index as u16)
            .ok_or_else(|| unsupported("MULRK column overflow"))?;
        let raw = u32_at(data, 6 + index * 6)?;
        sheet
            .cell_styles
            .insert((row, column), u16_at(data, 4 + index * 6)?);
        insert_cell(sheet, row, column, CellValue::Number(decode_rk(raw)), count)?;
    }
    Ok(())
}

fn parse_mul_blank(data: &[u8], sheet: &mut SheetData, count: &mut usize) -> Result<(), String> {
    if data.len() < 8 || !data.len().is_multiple_of(2) {
        return Err(unsupported("invalid MULBLANK record"));
    }
    let row = u16_at(data, 0)?;
    let first = u16_at(data, 2)?;
    let last = u16_at(data, data.len() - 2)?;
    if last < first || last > 255 || usize::from(last - first) + 1 != (data.len() - 6) / 2 {
        return Err(unsupported("invalid MULBLANK column range"));
    }
    for column in first..=last {
        sheet.cell_styles.insert(
            (row, column),
            u16_at(data, 4 + usize::from(column - first) * 2)?,
        );
        insert_cell(sheet, row, column, CellValue::Blank, count)?;
    }
    Ok(())
}

fn parse_merged_cells(data: &[u8], output: &mut Vec<(u16, u16, u16, u16)>) -> Result<(), String> {
    let count = u16_at(data, 0)? as usize;
    let required = 2usize
        .checked_add(count * 8)
        .ok_or_else(|| unsupported("MERGEDCELLS size overflow"))?;
    if required > data.len() {
        return Err(unsupported("invalid or excessive MERGEDCELLS record"));
    }
    if output.len() + count > MAX_CELLS {
        return Err(crate::rejection::resource(
            "MERGEDCELLS retention budget exceeded",
        ));
    }
    for index in 0..count {
        let offset = 2 + index * 8;
        let first_row = u16_at(data, offset)?;
        let last_row = u16_at(data, offset + 2)?;
        let first_column = u16_at(data, offset + 4)?;
        let last_column = u16_at(data, offset + 6)?;
        if first_row > last_row || first_column > last_column || last_column > 255 {
            return Err(unsupported("invalid BIFF merged-cell range"));
        }
        output.push((first_row, last_row, first_column, last_column));
    }
    Ok(())
}

enum FormulaResult {
    Value(CellValue),
    String,
    Empty,
}

fn formula_cached_value(data: &[u8]) -> Result<FormulaResult, String> {
    let raw = data
        .get(6..14)
        .ok_or_else(|| unsupported("truncated FORMULA result"))?;
    if raw[6] == 0xff && raw[7] == 0xff {
        return Ok(match raw[0] {
            0 => FormulaResult::String,
            1 => FormulaResult::Value(CellValue::Bool(raw[2] != 0)),
            2 => FormulaResult::Value(CellValue::Error(berr_text(raw[2]).into())),
            3 => FormulaResult::Empty,
            _ => return Err(unsupported("invalid FORMULA cached result type")),
        });
    }
    Ok(FormulaResult::Value(CellValue::Number(f64::from_le_bytes(
        raw.try_into().expect("eight-byte slice"),
    ))))
}

fn cell_position(data: &[u8]) -> Result<(u16, u16), String> {
    let row = u16_at(data, 0)?;
    let column = u16_at(data, 2)?;
    if column > 255 {
        return Err(unsupported("BIFF cell column exceeds the BIFF8 limit"));
    }
    Ok((row, column))
}

fn decode_rk(raw: u32) -> f64 {
    let mut value = if (raw & 0x02) != 0 {
        ((raw as i32) >> 2) as f64
    } else {
        f64::from_bits(u64::from(raw & 0xffff_fffc) << 32)
    };
    if (raw & 0x01) != 0 {
        value /= 100.0;
    }
    value
}

/// BOOLERR error text: the [MS-XLS] 2.5.10 Bes error table, which is the
/// BErr table plus 0x2B #GETTING_DATA.
fn bes_error_text(code: u8) -> &'static str {
    match code {
        0x2b => "#GETTING_DATA",
        code => berr_text(code),
    }
}

/// Cached FORMULA error text: [MS-XLS] 2.5.133 FormulaValue byte3 is a BErr
/// (2.5.198.2), whose table has no 0x2B, unlike Bes.
fn berr_text(code: u8) -> &'static str {
    match code {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0f => "#VALUE!",
        0x17 => "#REF!",
        0x1d => "#NAME?",
        0x24 => "#NUM!",
        0x2a => "#N/A",
        // Library policy, not specified behavior: a code outside the table
        // is invalid and is still shown as #VALUE!.
        _ => "#VALUE!",
    }
}

fn unsupported(message: impl Into<String>) -> String {
    crate::rejection::unsupported(message)
}

/// `offset..offset + N` of an input-derived offset, which may lie near
/// `usize::MAX` (a 32-bit `u32` offset on wasm32, or a caller's sum).
fn field(bytes: &[u8], offset: usize, size: usize) -> Option<&[u8]> {
    bytes.get(offset..offset.checked_add(size)?)
}

fn u16_at(bytes: &[u8], offset: usize) -> Result<u16, String> {
    let raw = field(bytes, offset, 2).ok_or_else(|| unsupported("truncated BIFF integer"))?;
    Ok(u16::from_le_bytes([raw[0], raw[1]]))
}

fn u32_at(bytes: &[u8], offset: usize) -> Result<u32, String> {
    let raw = field(bytes, offset, 4).ok_or_else(|| unsupported("truncated BIFF integer"))?;
    Ok(u32::from_le_bytes(raw.try_into().expect("four-byte slice")))
}

fn f64_at(bytes: &[u8], offset: usize) -> Result<f64, String> {
    let raw = field(bytes, offset, 8).ok_or_else(|| unsupported("truncated BIFF number"))?;
    Ok(f64::from_le_bytes(
        raw.try_into().expect("eight-byte slice"),
    ))
}

#[cfg(test)]
mod tests {
    use super::{decode_rk, parse_biff_string, parse_sst, records};

    #[test]
    fn integer_readers_reject_offsets_at_the_usize_limit() {
        use super::{f64_at, u16_at, u32_at};
        let bytes = [0u8; 8];
        for offset in [usize::MAX, usize::MAX - 1, usize::MAX - 7] {
            assert_eq!(
                u16_at(&bytes, offset).unwrap_err(),
                "UNSUPPORTED:truncated BIFF integer"
            );
            assert_eq!(
                u32_at(&bytes, offset).unwrap_err(),
                "UNSUPPORTED:truncated BIFF integer"
            );
            assert_eq!(
                f64_at(&bytes, offset).unwrap_err(),
                "UNSUPPORTED:truncated BIFF number"
            );
        }
        assert_eq!(u16_at(&bytes, 6), Ok(0));
        assert_eq!(u32_at(&bytes, 4), Ok(0));
        assert_eq!(f64_at(&bytes, 0), Ok(0.0));
    }

    #[test]
    fn worksheet_window_flags_survive_without_modifying_cells() {
        use super::*;
        let bof = [0, 6, 0x10, 0];
        let mut window = [0u8; 18];
        window[..2].copy_from_slice(&0x0040u16.to_le_bytes());
        let records = [
            Record {
                kind: BOF,
                offset: 0,
                data: &bof,
            },
            Record {
                kind: 0x023e,
                offset: 8,
                data: &window,
            },
            Record {
                kind: EOF,
                offset: 30,
                data: &[],
            },
        ];
        let bound = BoundSheet {
            offset: 0,
            name: "A".into(),
            sheet_type: 0,
            visibility: SheetVisibility::Visible,
        };
        let sheet = parse_sheet(&records, &bound, &[]).unwrap();
        assert!(sheet.rows.is_empty() && sheet.cell_styles.is_empty());
        let mut model = xlsx_model::Worksheet::placeholder("A", "test".into());
        sheet.views.project(&mut model);
        assert!(!model.show_gridlines);
        assert!(!model.show_zeros);
        assert!(model.right_to_left);
    }

    #[test]
    fn formula_string_results_follow_shared_formula_records() {
        use super::*;
        let bof = [0, 6, 0x10, 0];
        // Row 0, column 0, XF 15; cached string result; PtgExp to itself.
        let mut formula = vec![0, 0, 0, 0, 15, 0, 0, 0, 0, 0, 0, 0, 0xff, 0xff];
        formula.extend([8, 0, 0, 0, 0, 0, 5, 0, 1, 0, 0, 0, 0]);
        let shared = [0u8; 10];
        let string = [2, 0, 0, b'o', b'k'];
        let record = |kind, offset, data| Record { kind, offset, data };
        let bound = BoundSheet {
            offset: 0,
            name: "A".into(),
            sheet_type: 0,
            visibility: SheetVisibility::Visible,
        };
        let records = [
            record(BOF, 0, &bof[..]),
            record(FORMULA, 10, &formula),
            record(0x04bc, 50, &shared),
            record(STRING, 70, &string),
            record(EOF, 80, &[]),
        ];
        let sheet = parse_sheet(&records, &bound, &[]).unwrap();
        assert!(matches!(
            sheet.rows.get(&0).and_then(|row| row.get(&0)),
            Some(CellValue::Text(text)) if text == "ok"
        ));
        // A string result without its STRING record is malformed.
        let records = [
            record(BOF, 0, &bof[..]),
            record(FORMULA, 10, &formula),
            record(0x04bc, 50, &shared),
            record(EOF, 80, &[]),
        ];
        assert!(parse_sheet(&records, &bound, &[]).is_err());
    }

    #[test]
    fn boolerr_bes_and_formula_berr_cached_errors_keep_their_text() {
        use super::*;
        let bof = [0, 6, 0x10, 0];
        // BOOLERR: row, column, XF 15, bBoolErr, fError.
        let getting_data = [0, 0, 0, 0, 15, 0, 0x2b, 1];
        let num = [0, 0, 1, 0, 15, 0, 0x24, 1];
        let boolean = [0, 0, 2, 0, 15, 0, 1, 0];
        // FORMULA whose rgce is the constant PtgInt 5, but whose cached
        // FormulaValue is the BErr #DIV/0!: the cached result is kept, not
        // recalculated.
        let mut formula = vec![0, 0, 3, 0, 15, 0, 2, 0, 0x07, 0, 0, 0, 0xff, 0xff];
        formula.extend([0, 0, 0, 0, 0, 0, 3, 0, 0x1e, 5, 0]);
        // 0x2B is valid Bes but invalid BErr. Preserve the existing library
        // fallback for this malformed FORMULA rather than widening its table.
        let mut invalid_formula = formula.clone();
        invalid_formula[2] = 4;
        invalid_formula[8] = 0x2b;
        let record = |kind, offset, data| Record { kind, offset, data };
        let records = [
            record(BOF, 0, &bof[..]),
            record(BOOLERR, 10, &getting_data[..]),
            record(BOOLERR, 20, &num[..]),
            record(BOOLERR, 30, &boolean[..]),
            record(FORMULA, 40, &formula),
            record(FORMULA, 70, &invalid_formula),
            record(EOF, 100, &[]),
        ];
        let bound = BoundSheet {
            offset: 0,
            name: "A".into(),
            sheet_type: 0,
            visibility: SheetVisibility::Visible,
        };
        let sheet = parse_sheet(&records, &bound, &[]).unwrap();
        let row = sheet.rows.get(&0).unwrap();
        let error = |column: u16| match row.get(&column) {
            Some(CellValue::Error(text)) => text.as_str(),
            other => panic!("expected a cached error, got {other:?}"),
        };
        assert_eq!(error(0), "#GETTING_DATA");
        assert_eq!(error(1), "#NUM!");
        assert!(matches!(row.get(&2), Some(CellValue::Bool(true))));
        assert_eq!(error(3), "#DIV/0!");
        assert_eq!(error(4), "#VALUE!");
    }

    #[test]
    fn sheet_visibility_uses_only_the_two_defined_bits() {
        for flags in 0..=u8::MAX {
            let parsed = super::parse_bound_sheet(&[0, 0, 0, 0, flags, 0, 1, 0, b'A']);
            if flags & 3 == 3 {
                assert!(parsed
                    .unwrap_err()
                    .contains("invalid BIFF sheet visibility"));
            } else {
                let visibility = parsed.unwrap().visibility;
                assert!(match flags & 3 {
                    0 => matches!(visibility, super::SheetVisibility::Visible),
                    1 => matches!(visibility, super::SheetVisibility::Hidden),
                    _ => matches!(visibility, super::SheetVisibility::VeryHidden),
                });
            }
        }
    }

    #[test]
    fn saved_custom_view_cannot_override_the_current_print_settings() {
        use super::*;
        let bof = [0, 6, 0x10, 0];
        let records = [
            Record {
                kind: BOF,
                offset: 0,
                data: &bof,
            },
            Record {
                kind: 0x14,
                offset: 8,
                data: &[],
            },
            Record {
                kind: 0x1aa,
                offset: 12,
                data: &[0; 64],
            },
            // A Header whose text exceeds 255 characters is invalid for the
            // current settings; inside the saved view it is never read.
            Record {
                kind: 0x14,
                offset: 80,
                data: &[0, 1, 0],
            },
            Record {
                kind: 0x1ab,
                offset: 88,
                data: &[0; 2],
            },
            Record {
                kind: EOF,
                offset: 94,
                data: &[],
            },
        ];
        let sheet = BoundSheet {
            offset: 0,
            name: "Sheet".into(),
            sheet_type: 0,
            visibility: SheetVisibility::Visible,
        };
        let output = parse_sheet(&records, &sheet, &[]).unwrap();
        assert!(output.custom_views_omitted);
        assert!(parse_sheet(&records[..4], &sheet, &[]).is_err());
        let mut current = records.to_vec();
        current.remove(2);
        current.remove(3);
        assert!(parse_sheet(&current, &sheet, &[]).is_err());
    }

    #[test]
    fn worksheet_ignores_cells_in_nested_chart_substreams() {
        use super::*;
        let bof = [0, 6, 0x10, 0];
        let chart_bof = [0, 6, 0x20, 0];
        let number = [0u8; 14];
        let records = [
            Record {
                kind: BOF,
                offset: 0,
                data: &bof,
            },
            Record {
                kind: BOF,
                offset: 8,
                data: &chart_bof,
            },
            Record {
                kind: NUMBER,
                offset: 16,
                data: &number,
            },
            Record {
                kind: EOF,
                offset: 34,
                data: &[],
            },
            Record {
                kind: EOF,
                offset: 38,
                data: &[],
            },
        ];
        let sheet = BoundSheet {
            offset: 0,
            name: "S".into(),
            sheet_type: 0,
            visibility: SheetVisibility::Visible,
        };
        assert!(parse_sheet(&records, &sheet, &[]).unwrap().rows.is_empty());
        assert!(parse_sheet(&records[..4], &sheet, &[]).is_err());
    }

    #[test]
    fn decodes_biff8_unicode_strings() {
        let mut raw = vec![3, 0, 1];
        for unit in "日本語".encode_utf16() {
            raw.extend_from_slice(&unit.to_le_bytes());
        }
        assert_eq!(parse_biff_string(&raw).unwrap().0, "日本語");
    }

    #[test]
    fn decodes_integer_and_scaled_rk_values() {
        assert_eq!(decode_rk((42u32 << 2) | 2), 42.0);
        assert_eq!(decode_rk((1234u32 << 2) | 3), 12.34);
    }

    #[test]
    fn rejects_impossible_shared_string_counts_before_allocation() {
        let mut raw = vec![0; 8];
        raw[4..8].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(parse_sst(&[&raw]).is_err());
    }

    #[test]
    fn decodes_sst_text_across_continue_records() {
        let mut sst = Vec::new();
        sst.extend_from_slice(&1u32.to_le_bytes());
        sst.extend_from_slice(&1u32.to_le_bytes());
        sst.extend_from_slice(&4u16.to_le_bytes());
        sst.push(0);
        sst.extend_from_slice(b"ab");
        let continued = [1, 0x2d, 0x4e, 0x87, 0x65];

        assert_eq!(
            parse_sst(&[&sst, &continued]).unwrap(),
            ["ab\u{4e2d}\u{6587}"]
        );
    }

    #[test]
    fn decodes_unicode_sst_text_after_switching_to_compressed_continue() {
        let mut sst = Vec::new();
        sst.extend_from_slice(&1u32.to_le_bytes());
        sst.extend_from_slice(&1u32.to_le_bytes());
        sst.extend_from_slice(&4u16.to_le_bytes());
        sst.push(1);
        for value in ['日', '本'] {
            sst.extend_from_slice(&(value as u16).to_le_bytes());
        }
        let continued = [0, b'a', b'b'];

        assert_eq!(parse_sst(&[&sst, &continued]).unwrap(), ["日本ab"]);
    }

    #[test]
    fn rejects_sst_string_headers_split_across_continue_records() {
        let mut sst = Vec::new();
        sst.extend_from_slice(&1u32.to_le_bytes());
        sst.extend_from_slice(&1u32.to_le_bytes());
        sst.extend_from_slice(&1u16.to_le_bytes());
        let continued = [0, b'a'];

        assert!(parse_sst(&[&sst, &continued]).is_err());
    }

    #[test]
    fn stops_unicode_text_before_the_next_sst_string_header() {
        let mut sst = Vec::new();
        sst.extend_from_slice(&2u32.to_le_bytes());
        sst.extend_from_slice(&2u32.to_le_bytes());
        for value in ['\u{4e2d}', '\u{6587}'] {
            sst.extend_from_slice(&1u16.to_le_bytes());
            sst.push(1);
            sst.extend_from_slice(&(value as u16).to_le_bytes());
        }

        assert_eq!(parse_sst(&[&sst]).unwrap(), ["\u{4e2d}", "\u{6587}"]);
    }

    #[test]
    fn rejects_zero_records_that_hide_nonzero_trailing_data() {
        assert!(records(&[0, 0, 0, 0, 1]).is_err());
        assert!(records(&[0; 5]).unwrap().is_empty());
    }
}
