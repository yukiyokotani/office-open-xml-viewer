//! `XlsxArchive`, the stateful WASM handle over one opened workbook, and its
//! worksheet cursor session.

use crate::formula_sources::{
    name_formula_sheets, read_formula_cells, FormulaCellsRequest, NO_ROOM,
};
use crate::header_footer::header_footer_pictures;
use crate::package::XlsxZip;
use crate::shared_strings::mark_rows_run_colors;
use crate::sheet::{
    finalize_projected_sheet, finalize_projected_sheet_reusing, parse_chart_sheet_shell,
    parse_dialog_sheet_shell, CurrentSheetLookup, FinalizedSheetParts,
};
use crate::styles::parse_styles;
use crate::to_markdown_from_archive;
use crate::types::*;
use crate::workbook::{
    parse_xlsx_inner_with, resolve_sheet_part_kind, resolve_sheet_path, SheetPartKind,
    WorkbookShared,
};
use crate::worksheet::parse_projected_worksheet_tail;
use crate::worksheet_cursor::{
    WorksheetCursor, WorksheetCursorPull, WORKSHEET_CURSOR_TARGET_PROJECTED_BYTES,
};
use crate::worksheet_reference::{
    extend_lookup_transactionally, rows_index_growth, ReferenceIndexLimit,
    WorksheetCellLookupBuilder,
};
use crate::worksheet_resource_policy::WorksheetResourcePolicy;
use ooxml_common::depth::parse_guarded;
use ooxml_common::json_measurement::{measure_json, serialize_json, serialize_json_with_limit};
use ooxml_common::package_session::PackageLimitReporter;
use ooxml_common::resource::{
    HardResourceLimitKind, ResourceUsage, HARD_MAX_XLSX_WORKSHEET_JSON_BYTES,
};
use ooxml_common::retained_package::{read_zip_bytes, FormatPackage};
use std::rc::Rc;
use wasm_bindgen::prelude::*;

/// A stateful handle over an opened xlsx archive.
///
/// The retained package session eliminates repeated archive and shared-part work:
///
/// 1. **Buffer copy + central-directory scan** (like docx / pptx): `new` moves
///    the WASM-owned bytes into one package session and indexes the ZIP once;
///    the workbook index, worksheet cursors, and image reads reuse that session.
/// 2. **Shared-part reuse (D3)**: the handle parses `xl/workbook.xml`,
///    `xl/sharedStrings.xml`, and the theme once, then each worksheet cursor reads
///    only that sheet's XML and drawings.
///
/// The package session and every cached part are fully owned (no borrow into the
/// input), which is what lets them live in a `#[wasm_bindgen]` struct. Limits and
/// poison state are retained by that same session across public operations.
#[wasm_bindgen]
pub struct XlsxArchive {
    /// The admitted OPC package. Construction fails closed when the input is not
    /// a ZIP, not an OPC package, or lacks `xl/workbook.xml`
    /// (`ooxml_common::opc`), so every method operates on a real workbook.
    archive: XlsxZip,
    /// Workbook-level parts parsed once and reused across sheet switches. Loaded
    /// lazily on the first workbook-index or worksheet operation.
    shared: Option<WorkbookShared>,
    /// At most one worksheet decoder can hold the package operation lease.
    /// The cursor owns its entry stream; it does not borrow `archive`.
    active_worksheet: Option<ActiveWorksheetCursor>,
    last_cursor_pull_terminal: bool,
    terminal_awaiting_ack: bool,
    last_cursor_usage: Option<ResourceUsage>,
    /// `[Content_Types].xml`, read once on the first `is_picture_part` call.
    content_types: Option<ooxml_common::content_types::ImagePartTypes>,
}

struct ActiveWorksheetCursor {
    source: ActiveWorksheetSource,
    preview: Option<Vec<u8>>,
    /// Parts the preview finalized; the terminal product reuses them.
    preview_parts: Option<FinalizedSheetParts>,
    sheet_index: u32,
    name: String,
    sheet_path: String,
    reference_index: Option<WorksheetCellLookupBuilder>,
    // Building this optional cache may stop without losing streamed rows. Keep
    // the refusal so a later chart/sparkline that needs it fails closed instead
    // of treating an incomplete index as an unavailable or empty source.
    reference_index_failure: Option<ReferenceIndexLimit>,
}

impl ActiveWorksheetCursor {
    /// The terminal product is prepared. Whatever the preview left for the
    /// terminal finalization (including retained source indexes) is no
    /// longer needed while the product awaits acknowledgement.
    fn prepare_terminal(&mut self) {
        self.source = ActiveWorksheetSource::Prepared;
        self.preview_parts = None;
    }
}

fn serialize_cursor_preview(
    worksheet: Option<&Worksheet>,
    reason: Option<&'static str>,
    max_row: u32,
    max_col: u32,
    reporter: &PackageLimitReporter,
    part: &str,
) -> Result<Vec<u8>, String> {
    #[derive(serde::Serialize)]
    #[serde(rename_all = "camelCase")]
    struct Preview<'a> {
        kind: &'static str,
        worksheet: Option<&'a Worksheet>,
        reason: Option<&'static str>,
        max_row: u32,
        max_col: u32,
    }
    serialize_json_with_limit(
        &Preview {
            kind: "preview",
            worksheet,
            reason,
            max_row,
            max_col,
        },
        Some(reporter),
        HardResourceLimitKind::WorksheetJsonBytes,
        Some(part),
        reporter.limit(
            HardResourceLimitKind::WorksheetJsonBytes,
            HARD_MAX_XLSX_WORKSHEET_JSON_BYTES,
        ),
        "worksheet preview JSON exceeds its hard ceiling",
    )
}

/// ECMA-376 §18.3.1.99 places mergeCells, conditionalFormatting, drawings and
/// extensions after sheetData. A metadata-only pass reaches these before any
/// bounded row pull. Cross-row or ancillary content stays on the full-model
/// path until its dependencies can be proven independent of unloaded cells.
fn cursor_preview_blocker(
    has_row_outline: bool,
    ordered_rows: bool,
    worksheet: &Worksheet,
) -> Result<Option<&'static str>, String> {
    if !ordered_rows {
        return Ok(Some("unordered-rows"));
    }
    // Outline levels anywhere on the sheet set the viewer's gutter width and
    // therefore shift even the first viewport; row bands are not complete
    // until the terminal model exists.
    if has_row_outline || !worksheet.col_outline_levels.is_empty() {
        return Ok(Some("outline"));
    }
    Ok(None)
}

fn build_cursor_preview(
    zip: &mut XlsxZip,
    shared: &WorkbookShared,
    sheet_index: u32,
    name: &str,
    sheet_path: &str,
    part: &str,
) -> Result<(Vec<u8>, Option<FinalizedSheetParts>), String> {
    let scanned = zip.scan_worksheet_preview(
        part,
        Rc::clone(&shared.shared_strings),
        Rc::clone(&shared.theme_colors),
    )?;
    let max_row = scanned.max_row;
    let max_col = scanned.max_col;
    let has_row_outline = scanned.has_row_outline;
    let ordered_rows = scanned.ordered_rows;
    let reporter = zip.active_operation()?.limit_reporter()?;
    let Some(tail) = scanned.tail else {
        return serialize_cursor_preview(None, Some("metadata-unavailable"), 0, 0, &reporter, part)
            .map(|bytes| (bytes, None));
    };
    let parsed = parse_projected_worksheet_tail(tail, shared.theme_colors.as_ref(), name)?;
    if let Some(reason) = cursor_preview_blocker(has_row_outline, ordered_rows, &parsed.0)? {
        return serialize_cursor_preview(None, Some(reason), max_row, max_col, &reporter, part)
            .map(|bytes| (bytes, None));
    }
    let (hyperlink_rids, sheet_shell_xml) = (parsed.1.clone(), parsed.2.clone());
    let (mut worksheet, chart_usage, reference_sources) = finalize_projected_sheet_reusing(
        zip,
        shared,
        sheet_index,
        name,
        sheet_path,
        parsed,
        CurrentSheetLookup::Seed(None),
        None,
    )?;
    let bytes =
        serialize_cursor_preview(Some(&worksheet), None, max_row, max_col, &reporter, part)?;
    let parts = FinalizedSheetParts::take_from(
        &mut worksheet,
        hyperlink_rids,
        sheet_shell_xml,
        chart_usage,
        reference_sources,
    );
    Ok((bytes, Some(parts)))
}

enum ActiveWorksheetSource {
    Streaming(Box<WorksheetCursor>),
    Ready(Box<Worksheet>),
    /// A metadata scan crossed a package limit. The first pull reports the
    /// latched error, preserving the cursor-open contract.
    Poisoned(String),
    /// A sheet part that could not be opened; pulled as a part-tagged placeholder.
    DeferredFailure(String),
    Prepared,
}

fn serialize_cursor_finished(
    mut worksheet: Worksheet,
    limit_reporter: Option<&PackageLimitReporter>,
    part: Option<&str>,
) -> Result<Vec<u8>, String> {
    #[derive(serde::Serialize)]
    struct Finished {
        kind: &'static str,
        worksheet: Worksheet,
    }
    let limit = HardResourceLimitKind::WorksheetJsonBytes.limit(HARD_MAX_XLSX_WORKSHEET_JSON_BYTES);
    // A worksheet never fails for what its formulas name of others;
    // the envelope takes less than 64 bytes.
    if !worksheet.formula_sheets.is_empty() && measure_json(&worksheet)?.json_bytes + 64 > limit {
        worksheet.formula_sheets.clear();
    }
    let finished = Finished {
        kind: "finished",
        worksheet,
    };
    serialize_json_with_limit(
        &finished,
        limit_reporter,
        HardResourceLimitKind::WorksheetJsonBytes,
        part,
        limit,
        "worksheet JSON exceeds its hard ceiling",
    )
}
// The cursor preview and finished envelopes above deliberately keep the
// independent hard 64 MiB transport/shell cap (configurable:false). They measure
// envelope bytes, not the worksheet graph, so the adjustable maxJsonBytes policy
// is never passed to them.

impl XlsxArchive {
    pub fn new(
        data: Vec<u8>,
        max_archive_entry_bytes: Option<u64>,
        max_total_inflated_bytes: Option<u64>,
        max_archive_entries: Option<u64>,
    ) -> Result<Self, JsValue> {
        Self::new_with_internal_limit_scale(
            data,
            max_archive_entry_bytes,
            max_total_inflated_bytes,
            max_archive_entries,
            None,
        )
    }
}

#[wasm_bindgen]
impl XlsxArchive {
    /// Copy `data` into WASM once and open the ZIP central directory once.
    /// Resource limits are retained and applied on every subsequent parse
    /// method. Shared workbook parts are parsed lazily on the first
    /// `parse`/`parse_sheet`.
    ///
    /// `data` is taken by value (`Vec<u8>`): wasm-bindgen copies the JS `Uint8Array`
    /// once into a WASM-owned buffer and hands that allocation to Rust as this
    /// `Vec`, which `Cursor` then takes by value — a single copy across the
    /// JS→WASM boundary. Taking `&[u8]` would force a second `to_vec()` copy so
    /// the `Cursor` could own its backing store, transiently doubling WASM
    /// linear memory to ~2x the file size during construction.
    #[wasm_bindgen(constructor)]
    pub fn new_with_internal_limit_scale(
        data: Vec<u8>,
        max_archive_entry_bytes: Option<u64>,
        max_total_inflated_bytes: Option<u64>,
        max_archive_entries: Option<u64>,
        internal_limit_scale: Option<u32>,
    ) -> Result<XlsxArchive, JsValue> {
        console_error_panic_hook::set_once();
        let archive = XlsxZip::open_package(
            data,
            max_archive_entry_bytes,
            max_total_inflated_bytes,
            max_archive_entries,
            internal_limit_scale,
        )
        .map_err(|error| JsValue::from_str(&error))?;
        Ok(XlsxArchive {
            archive,
            shared: None,
            active_worksheet: None,
            last_cursor_pull_terminal: false,
            terminal_awaiting_ack: false,
            last_cursor_usage: None,
            content_types: None,
        })
    }

    /// Configure the per-archive worksheet limits once. This must happen after
    /// construction and before any parse or cursor operation. Later calls are
    /// refused. The constructor and the ZIP scalar limits do not change.
    pub fn set_worksheet_limits(
        &mut self,
        max_rows: u64,
        max_cells: u64,
        max_owned_utf8_bytes: u64,
        max_json_bytes: u64,
    ) -> Result<(), JsValue> {
        let policy =
            WorksheetResourcePolicy::new(max_rows, max_cells, max_owned_utf8_bytes, max_json_bytes)
                .map_err(|error| JsValue::from_str(&error))?;
        self.archive
            .configure_worksheet_policy(policy)
            .map_err(|error| JsValue::from_str(&error))
    }

    /// Parse (once) and return the workbook-level shared parts, caching them for
    /// reuse. Borrows `self` split so the cached `shared` and the `archive` can be
    /// used together by callers.
    fn ensure_shared(&mut self) -> Result<(), String> {
        if self.shared.is_none() {
            let shared = WorkbookShared::load(&mut self.archive)?;
            self.shared = Some(shared);
        }
        Ok(())
    }

    /// Parse the workbook index (sheet list + styles + shared strings) and return
    /// it as UTF-8 JSON bytes. Byte-for-byte identical to `parse_xlsx`.
    pub fn parse(&mut self) -> Result<Vec<u8>, JsValue> {
        self.archive
            .begin_operation("parse")
            .map_err(|error| JsValue::from_str(&error))?;
        let result = (|| -> Result<Vec<u8>, String> {
            // Scope every shared-part parse as well as serialization: optional
            // part fallback cannot clear a proven depth/resource crossing.
            let _resource_scope = self.archive.operation()?.resource_scope()?;
            let styles = if let Some(shared) = &self.shared {
                // A sheet cursor may have initialized only the lightweight style
                // projection. Parse the full style model only when the caller
                // later asks for the workbook index, and move it directly into
                // the serialized result.
                let theme_colors = Rc::clone(&shared.theme_colors);
                parse_styles(&mut self.archive, theme_colors.as_ref()).map(|parsed| parsed.styles)
            } else {
                let (shared, styles) = WorkbookShared::load_with_styles(&mut self.archive)?;
                self.shared = Some(shared);
                styles
            };
            let shared = self.shared.as_ref().expect("shared loaded above");
            let workbook = parse_xlsx_inner_with(&mut self.archive, shared, styles)?;
            serialize_json(&workbook).map_err(|error| format!("serialize error: {error}"))
        })();
        let zip = &mut self.archive;
        let result = zip.settle_operation(result);
        if result.is_err() && zip.assert_healthy().is_err() {
            self.shared = None;
        }
        result.map_err(|error| JsValue::from_str(&error))
    }

    /// Fail cached worker operations after this package session was poisoned.
    pub fn assert_healthy(&self) -> Result<(), JsValue> {
        self.archive
            .assert_healthy()
            .map_err(|error| JsValue::from_str(&error))
    }

    /// Session-wide archive accounting after workbook bootstrap or any later
    /// operation. This is diagnostic data, not an allocator-memory estimate.
    pub fn resource_usage(&self) -> Result<Vec<u8>, JsValue> {
        let usage = self.archive.usage();
        serialize_json(&usage)
            .map_err(|error| JsValue::from_str(&format!("serialize error: {error}")))
    }

    /// Open the resumable production worksheet pipeline. Only one cursor may
    /// hold the archive's decoder lease at a time.
    pub fn open_sheet_cursor(&mut self, sheet_index: u32, name: &str) -> Result<(), JsValue> {
        self.open_sheet_cursor_inner(sheet_index, name)
            .map_err(|error| JsValue::from_str(&error))
    }

    fn open_sheet_cursor_inner(&mut self, sheet_index: u32, name: &str) -> Result<(), String> {
        if self.active_worksheet.is_some() {
            return Err("worksheet cursor is already open".to_string());
        }
        self.last_cursor_pull_terminal = false;
        self.terminal_awaiting_ack = false;
        self.last_cursor_usage = None;
        self.archive.begin_operation("worksheet-cursor")?;
        let result = (|| -> Result<ActiveWorksheetCursor, String> {
            let _resource_scope = self.archive.operation()?.resource_scope()?;
            self.ensure_shared()?;
            let shared = self.shared.as_ref().expect("shared loaded above");
            let rels_doc = parse_guarded(&shared.rels_xml).map_err(|error| error.to_string())?;
            let sheet = shared
                .sheets
                .get(sheet_index as usize)
                .ok_or_else(|| format!("sheet index {sheet_index} out of range"))?;
            let sheet_path = resolve_sheet_path(&rels_doc, &sheet.r_id)
                .ok_or_else(|| format!("rId {} not found in rels", sheet.r_id))?;
            let part = format!("xl/{sheet_path}");
            let zip = &mut self.archive;
            let sheet_part_kind = resolve_sheet_part_kind(&rels_doc, &sheet.r_id);
            let mut preview = None;
            let mut preview_parts = None;
            let source = match sheet_part_kind {
                SheetPartKind::ChartSheet => {
                    match parse_chart_sheet_shell(zip, &part, name).and_then(|parsed| {
                        finalize_projected_sheet(
                            zip,
                            shared,
                            sheet_index,
                            name,
                            &sheet_path,
                            parsed,
                            CurrentSheetLookup::BuildFromMaterializedRows,
                        )
                    }) {
                        Ok(worksheet) => ActiveWorksheetSource::Ready(Box::new(worksheet)),
                        Err(error) => {
                            zip.assert_healthy()?;
                            ActiveWorksheetSource::DeferredFailure(error)
                        }
                    }
                }
                SheetPartKind::DialogSheet => match parse_dialog_sheet_shell(zip, &part, name) {
                    Ok((worksheet, _, _)) => ActiveWorksheetSource::Ready(Box::new(worksheet)),
                    Err(error) => {
                        zip.assert_healthy()?;
                        ActiveWorksheetSource::DeferredFailure(error)
                    }
                },
                SheetPartKind::Worksheet => {
                    let preview_result =
                        build_cursor_preview(zip, shared, sheet_index, name, &sheet_path, &part);
                    match preview_result {
                        Ok((bytes, parts)) => {
                            preview = Some(bytes);
                            preview_parts = parts;
                        }
                        Err(_) if zip.assert_healthy().is_ok() => {
                            let reporter = zip.active_operation()?.limit_reporter()?;
                            preview = Some(serialize_cursor_preview(
                                None,
                                Some("metadata-unavailable"),
                                0,
                                0,
                                &reporter,
                                &part,
                            )?);
                        }
                        Err(_) => {}
                    }
                    if let Err(resource_error) = zip.assert_healthy() {
                        ActiveWorksheetSource::Poisoned(resource_error)
                    } else {
                        let cursor_result = zip.open_worksheet_cursor(&part, shared, sheet_index);
                        match cursor_result {
                            Ok(cursor) => ActiveWorksheetSource::Streaming(Box::new(cursor)),
                            Err(error) => {
                                zip.assert_healthy()?;
                                ActiveWorksheetSource::DeferredFailure(error)
                            }
                        }
                    }
                }
            };
            Ok(ActiveWorksheetCursor {
                source,
                preview,
                preview_parts,
                sheet_index,
                name: name.to_string(),
                sheet_path,
                reference_index: (sheet_part_kind == SheetPartKind::Worksheet)
                    .then(WorksheetCellLookupBuilder::bounded),
                reference_index_failure: None,
            })
        })();
        let result = self.archive.assert_healthy().and(result);
        match result {
            Ok(cursor) => {
                self.active_worksheet = Some(cursor);
                Ok(())
            }
            Err(error) => {
                self.archive.cancel_operation();
                Err(error)
            }
        }
    }

    /// Pull rows or the terminal row-free worksheet product as UTF-8 JSON.
    /// The worker adapter applies hard serialized-byte credit to these bytes.
    pub fn pull_sheet_cursor(&mut self, row_credit: usize) -> Result<Vec<u8>, JsValue> {
        self.pull_sheet_cursor_inner(row_credit)
            .map_err(|error| JsValue::from_str(&error))
    }

    pub(crate) fn pull_sheet_cursor_inner(&mut self, row_credit: usize) -> Result<Vec<u8>, String> {
        let _resource_scope = self.archive.operation()?.resource_scope()?;
        let result = self.pull_sheet_cursor_scoped(row_credit);
        if let Err(error) = self.archive.assert_healthy() {
            self.active_worksheet.take();
            self.archive.cancel_operation();
            return Err(error);
        }
        result
    }

    fn pull_sheet_cursor_scoped(&mut self, row_credit: usize) -> Result<Vec<u8>, String> {
        if self.terminal_awaiting_ack {
            return Err(
                "worksheet terminal product must be acknowledged before pulling".to_string(),
            );
        }
        self.last_cursor_pull_terminal = false;
        if let Some(preview) = self
            .active_worksheet
            .as_mut()
            .and_then(|active| active.preview.take())
        {
            return Ok(preview);
        }
        if let Some(error) =
            self.active_worksheet
                .as_ref()
                .and_then(|active| match &active.source {
                    ActiveWorksheetSource::Poisoned(error) => Some(error.clone()),
                    _ => None,
                })
        {
            self.active_worksheet.take();
            self.archive.cancel_operation();
            return Err(error);
        }
        let deferred = match &self
            .active_worksheet
            .as_ref()
            .ok_or_else(|| "worksheet cursor is not open".to_string())?
            .source
        {
            ActiveWorksheetSource::DeferredFailure(error) => Some(error.clone()),
            ActiveWorksheetSource::Streaming(_) | ActiveWorksheetSource::Ready(_) => None,
            ActiveWorksheetSource::Poisoned(_) => unreachable!("poison handled above"),
            ActiveWorksheetSource::Prepared => {
                return Err("worksheet terminal product is prepared".to_string());
            }
        };
        if let Some(error) = deferred {
            let active = self
                .active_worksheet
                .as_ref()
                .expect("cursor checked above");
            let part = format!("xl/{}", active.sheet_path);
            let worksheet = Worksheet::placeholder(&active.name, format!("{part}: {error}"));
            let reporter = self.archive.active_operation()?.limit_reporter()?;
            let bytes = serialize_cursor_finished(worksheet, Some(&reporter), Some(&part))?;
            self.active_worksheet
                .as_mut()
                .expect("cursor checked above")
                .prepare_terminal();
            self.last_cursor_pull_terminal = true;
            self.terminal_awaiting_ack = true;
            return Ok(bytes);
        }
        let ready = {
            let active = self
                .active_worksheet
                .as_mut()
                .ok_or_else(|| "worksheet cursor is not open".to_string())?;
            match std::mem::replace(&mut active.source, ActiveWorksheetSource::Prepared) {
                ActiveWorksheetSource::Ready(worksheet) => Some(worksheet),
                other => {
                    active.source = other;
                    None
                }
            }
        };
        if let Some(worksheet) = ready {
            let active = self
                .active_worksheet
                .as_ref()
                .expect("cursor checked above");
            let part = format!("xl/{}", active.sheet_path);
            let reporter = self.archive.active_operation()?.limit_reporter()?;
            let bytes = serialize_cursor_finished(*worksheet, Some(&reporter), Some(&part))?;
            self.last_cursor_pull_terminal = true;
            self.terminal_awaiting_ack = true;
            return Ok(bytes);
        }
        let shared_strings = Rc::clone(
            &self
                .shared
                .as_ref()
                .ok_or_else(|| "worksheet cursor shared state is missing".to_string())?
                .shared_strings,
        );
        let normal_font_color = self
            .shared
            .as_ref()
            .ok_or_else(|| "worksheet cursor shared state is missing".to_string())?
            .normal_font_color
            .clone();
        let source = &mut self
            .active_worksheet
            .as_mut()
            .ok_or_else(|| "worksheet cursor is not open".to_string())?
            .source;
        let pull = match source {
            ActiveWorksheetSource::Streaming(cursor) => {
                cursor.pull(row_credit, WORKSHEET_CURSOR_TARGET_PROJECTED_BYTES)
            }
            _ => unreachable!("source checked above"),
        };
        match pull {
            Ok(WorksheetCursorPull::Rows { mut rows, .. }) => {
                mark_rows_run_colors(&mut rows, normal_font_color.as_ref());
                let active = self
                    .active_worksheet
                    .as_mut()
                    .expect("cursor checked above");
                if let Some(parts) = active.preview_parts.as_mut() {
                    if parts.reference_sources.retains_indexes() {
                        parts.reference_sources.reserve_for_current_index(
                            active.reference_index.as_ref(),
                            rows_index_growth(&rows, shared_strings.as_ref()),
                        );
                    }
                }
                if let Some(failure) = extend_lookup_transactionally(
                    &mut active.reference_index,
                    &rows,
                    shared_strings.as_ref(),
                ) {
                    active.reference_index_failure = Some(failure);
                }
                #[derive(serde::Serialize)]
                struct Rows<'a> {
                    kind: &'static str,
                    rows: &'a [Row],
                }
                serialize_json(&Rows {
                    kind: "rows",
                    rows: &rows,
                })
                .map_err(|error| format!("serialize error: {error}"))
            }
            Ok(WorksheetCursorPull::Finished(tail)) => {
                let active = self
                    .active_worksheet
                    .as_mut()
                    .expect("cursor checked above");
                let result = (|| -> Result<Vec<u8>, String> {
                    let shared = self.shared.as_ref().expect("shared loaded above");
                    let parsed = parse_projected_worksheet_tail(
                        tail,
                        shared.theme_colors.as_ref(),
                        &active.name,
                    )?;
                    let current_index = if let Some(failure) = active.reference_index_failure {
                        CurrentSheetLookup::LimitExceeded(failure)
                    } else if let Some(mut builder) = active.reference_index.take() {
                        if let Some(parts) = active.preview_parts.as_mut() {
                            let hidden_columns = parsed
                                .0
                                .col_hidden
                                .values()
                                .filter(|hidden| **hidden)
                                .count();
                            parts
                                .reference_sources
                                .reserve_for_current_index(Some(&builder), (hidden_columns, 0));
                        }
                        if builder.mark_hidden_columns(&parsed.0.col_hidden).is_none() {
                            CurrentSheetLookup::LimitExceeded(
                                builder
                                    .limit_failure()
                                    .expect("bounded builder records its refusal"),
                            )
                        } else {
                            CurrentSheetLookup::Seed(Some(builder.finish()))
                        }
                    } else {
                        CurrentSheetLookup::Seed(None)
                    };
                    let zip = &mut self.archive;
                    let (mut worksheet, _, _) = finalize_projected_sheet_reusing(
                        zip,
                        shared,
                        active.sheet_index,
                        &active.name,
                        &active.sheet_path,
                        parsed,
                        current_index,
                        active.preview_parts.take(),
                    )?;
                    // A preview paints no formula rule, so only this lists them.
                    name_formula_sheets(shared, &active.name, &mut worksheet);
                    // Ancillary parsers intentionally degrade malformed parts to
                    // placeholders, but a resource-limit violation is terminal
                    // for the package operation and must never be downgraded.
                    zip.assert_healthy()?;
                    let reporter = zip.active_operation()?.limit_reporter()?;
                    let part = format!("xl/{}", active.sheet_path);
                    serialize_cursor_finished(worksheet, Some(&reporter), Some(&part))
                })();
                let bytes = match result {
                    Ok(bytes) => bytes,
                    Err(error) => {
                        let zip = &mut self.archive;
                        if let Err(resource_error) = zip.assert_healthy() {
                            self.active_worksheet.take();
                            zip.cancel_operation();
                            return Err(resource_error);
                        }
                        let active = self
                            .active_worksheet
                            .as_ref()
                            .expect("cursor checked above");
                        let part = format!("xl/{}", active.sheet_path);
                        let reporter = self.archive.active_operation()?.limit_reporter()?;
                        serialize_cursor_finished(
                            Worksheet::placeholder(&active.name, format!("{part}: {error}")),
                            Some(&reporter),
                            Some(&part),
                        )?
                    }
                };
                self.active_worksheet
                    .as_mut()
                    .expect("cursor checked above")
                    .prepare_terminal();
                self.last_cursor_pull_terminal = true;
                self.terminal_awaiting_ack = true;
                Ok(bytes)
            }
            Err(error) => {
                let zip = &mut self.archive;
                if let Err(resource_error) = zip.assert_healthy() {
                    self.active_worksheet.take();
                    zip.cancel_operation();
                    return Err(resource_error);
                }
                let active = self
                    .active_worksheet
                    .as_ref()
                    .expect("cursor checked above");
                let part = format!("xl/{}", active.sheet_path);
                let reporter = self.archive.active_operation()?.limit_reporter()?;
                let bytes = serialize_cursor_finished(
                    Worksheet::placeholder(&active.name, format!("{part}: {error}")),
                    Some(&reporter),
                    Some(&part),
                )?;
                self.active_worksheet
                    .as_mut()
                    .expect("cursor checked above")
                    .prepare_terminal();
                self.last_cursor_pull_terminal = true;
                self.terminal_awaiting_ack = true;
                Ok(bytes)
            }
        }
    }

    /// Whether the immediately preceding successful pull produced the terminal
    /// row-free worksheet product.
    pub fn sheet_cursor_pull_finished(&self) -> bool {
        self.last_cursor_pull_terminal
    }

    /// Current operation accounting checkpoint for the shared pull protocol.
    pub fn sheet_cursor_resource_usage(&self) -> Result<Vec<u8>, JsValue> {
        let usage = self
            .archive
            .operation_usage()
            .or(self.last_cursor_usage)
            .ok_or_else(|| JsValue::from_str("worksheet cursor usage is unavailable"))?;
        serialize_json(&usage)
            .map_err(|error| JsValue::from_str(&format!("serialize error: {error}")))
    }

    /// Commit a prepared terminal product. The worker calls this only from the
    /// shared pull host's acknowledgement of the final sequence.
    pub fn acknowledge_sheet_cursor_terminal(&mut self) -> Result<(), JsValue> {
        self.acknowledge_sheet_cursor_terminal_inner()
            .map_err(|error| JsValue::from_str(&error))
    }

    fn acknowledge_sheet_cursor_terminal_inner(&mut self) -> Result<(), String> {
        if !self.terminal_awaiting_ack {
            return Err("worksheet terminal product is not awaiting acknowledgement".to_string());
        }
        let zip = &mut self.archive;
        self.last_cursor_usage = zip.operation_usage();
        let result = zip.finish_operation();
        if let Err(resource_error) = zip.assert_healthy() {
            zip.cancel_operation();
            self.active_worksheet.take();
            self.terminal_awaiting_ack = false;
            return Err(resource_error);
        }
        result?;
        self.active_worksheet.take();
        self.terminal_awaiting_ack = false;
        Ok(())
    }

    /// Cancel an open cursor and release its decoder lease. Idempotent.
    pub fn cancel_sheet_cursor(&mut self) {
        if let Some(mut active) = self.active_worksheet.take() {
            if let ActiveWorksheetSource::Streaming(cursor) = &mut active.source {
                cursor.cancel();
            }
        }
        self.terminal_awaiting_ack = false;
        self.last_cursor_pull_terminal = false;
        self.last_cursor_usage = self.archive.operation_usage().or(self.last_cursor_usage);
        self.archive.cancel_operation();
    }

    /// Close an open cursor and release its decoder lease. Idempotent.
    pub fn close_sheet_cursor(&mut self) {
        if self.terminal_awaiting_ack {
            self.cancel_sheet_cursor();
        } else if let Some(mut active) = self.active_worksheet.take() {
            if let ActiveWorksheetSource::Streaming(cursor) = &mut active.source {
                cursor.close();
            }
            self.last_cursor_usage = self.archive.operation_usage().or(self.last_cursor_usage);
            self.archive.cancel_operation();
            self.last_cursor_pull_terminal = false;
        }
    }

    /// Extract raw bytes for one embedded image entry (e.g.
    /// "xl/media/image1.png") from the retained archive. Twin of the free
    /// `extract_image`, but reads through the already-open archive.
    pub fn extract_image(&mut self, path: &str) -> Result<Vec<u8>, JsValue> {
        let result = if self.active_worksheet.is_some() {
            // A provisional viewport may need a DrawingML blip while the
            // worksheet cursor owns its operation. Charge it to that same
            // operation, then let terminal ACK commit the combined usage.
            read_zip_bytes(&mut self.archive, path)
        } else {
            self.archive
                .run_operation("extract-image", |zip| read_zip_bytes(zip, path))
        };
        result.map_err(|error| JsValue::from_str(&error))
    }

    /// The cached values of a sheet that the conditional-formatting formulas of
    /// another one need (`FormulaCellsRequest`), as JSON. `ranges` has four numbers
    /// for each area.
    pub fn formula_cells(
        &mut self,
        name: &str,
        ranges: &[u32],
        all: bool,
        cells: usize,
        text_bytes: usize,
    ) -> Result<Vec<u8>, JsValue> {
        self.read_formula_cells(&FormulaCellsRequest {
            name,
            ranges: ranges.as_chunks().0,
            all,
            cells,
            text_bytes,
        })
        .map_err(|error| JsValue::from_str(&error))
    }

    fn read_formula_cells(&mut self, request: &FormulaCellsRequest) -> Result<Vec<u8>, String> {
        let shared = &mut self.shared;
        let mut read = |zip: &mut XlsxZip| {
            if shared.is_none() {
                *shared = Some(WorkbookShared::load(zip)?);
            }
            let shared = shared.as_ref().expect("shared loaded above");
            let cells = read_formula_cells(zip, shared, request);
            zip.assert_healthy()?;
            Ok(serialize_json_with_limit(
                &cells,
                None,
                HardResourceLimitKind::WorksheetJsonBytes,
                None,
                HARD_MAX_XLSX_WORKSHEET_JSON_BYTES,
                "",
            )
            .unwrap_or_else(|_| NO_ROOM.into()))
        };
        if self.active_worksheet.is_some() {
            // As in `extract_image`: charge the active cursor's operation.
            read(&mut self.archive)
        } else {
            self.archive.run_operation("formula-cells", read)
        }
    }

    /// The pictures of the headers and footers of a sheet, as JSON pairs of a shape id
    /// and a picture (see `header_footer_pictures`). `part` is the `__picturesPart` of
    /// its settings. Only an archive that had crossed a limit before gives an error.
    pub fn header_footer_pictures(&mut self, part: &str) -> Result<Vec<u8>, JsValue> {
        self.read_header_footer_pictures(part)
            .map_err(|error| JsValue::from_str(&error))
    }

    fn read_header_footer_pictures(&mut self, part: &str) -> Result<Vec<u8>, String> {
        let read = |zip: &mut XlsxZip| {
            serialize_json(&header_footer_pictures(zip, part)).map_err(|e| e.to_string())
        };
        if self.active_worksheet.is_some() {
            // As in `extract_image`: charge the active cursor's operation.
            read(&mut self.archive)
        } else {
            self.archive.run_operation("header-footer-pictures", read)
        }
    }

    /// Whether `path` names a picture part: a part whose OPC content type
    /// (ECMA-376 Part 2 §10.1.2.2, Override before Default) is an `image/*`
    /// media type. Node `getImage()` serves only these, so a caller cannot
    /// read XML or other non-picture parts through it. The Media Types stream
    /// is read and charged to the session once.
    pub fn is_picture_part(&mut self, path: &str) -> Result<bool, JsValue> {
        self.picture_part(path)
            .map_err(|error| JsValue::from_str(&error))
    }

    fn picture_part(&mut self, path: &str) -> Result<bool, String> {
        if self.content_types.is_none() {
            // Parse inside the operation's resource scope so a depth/node
            // crossing latches and fails the session instead of reading as an
            // empty table; malformed XML alone serves no picture.
            let load = |archive: &mut XlsxZip| -> Result<_, String> {
                let _resource_scope = archive.operation()?.resource_scope()?;
                let bytes = read_zip_bytes(archive, ooxml_common::opc::CONTENT_TYPES_ITEM)?;
                let types = ooxml_common::content_types::ImagePartTypes::new(
                    ooxml_common::content_types::PackageContentTypes::parse(
                        &String::from_utf8_lossy(&bytes),
                    )
                    .unwrap_or_default(),
                );
                archive.assert_healthy()?;
                Ok(types)
            };
            let types = if self.active_worksheet.is_some() {
                // As in `extract_image`: charge the active cursor's operation.
                load(&mut self.archive)
            } else {
                self.archive.run_operation("content-types", load)
            }?;
            self.content_types = Some(types);
        }
        Ok(self
            .content_types
            .as_ref()
            .is_some_and(|types| types.is_image_part(path)))
    }

    /// GitHub-flavoured markdown projection of the retained archive. Mirrors the
    /// free `xlsx_to_markdown`.
    pub fn to_markdown(&mut self) -> Result<String, JsValue> {
        self.archive
            .run_operation("markdown", to_markdown_from_archive)
            .map_err(|error| JsValue::from_str(&error))
    }
}

#[cfg(test)]
mod package_streaming_integration_tests {
    use super::*;
    use crate::sheet::parse_sheet_with;
    use std::io::Cursor;
    use std::io::Write;
    use zip::write::SimpleFileOptions;

    pub(super) fn forged_worksheet_package() -> Vec<u8> {
        const SHEET_PART: &str = "xl/worksheets/sheet1.xml";
        let padding = "x".repeat(2 * 1024);
        let worksheet = format!(
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{padding}</t></is></c></row></sheetData></worksheet>"#
        );
        let workbook = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rSheet1"/></sheets></workbook>"#;
        let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rSheet1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            let options =
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
            for (path, body) in [
                (SHEET_PART, worksheet.as_bytes()),
                ("xl/workbook.xml", workbook.as_bytes()),
                ("xl/_rels/workbook.xml.rels", rels.as_bytes()),
            ] {
                writer.start_file(path, options).unwrap();
                writer.write_all(body).unwrap();
            }
            crate::write_test_content_types(&mut writer);
            writer.finish().unwrap();
        }

        // The worksheet is the first local and central entry. Forge both
        // uncompressed-size declarations to one byte while leaving its stored
        // payload and compressed size intact.
        bytes[22..26].copy_from_slice(&1u32.to_le_bytes());
        let central = bytes
            .windows(4)
            .position(|window| window == 0x0201_4b50u32.to_le_bytes())
            .expect("worksheet central-directory header");
        bytes[central + 24..central + 28].copy_from_slice(&1u32.to_le_bytes());
        bytes
    }

    #[test]
    fn production_worksheet_stream_restores_canonical_actual_overrun_and_poisons_session() {
        const LIMIT: u64 = 1024;
        let mut archive =
            XlsxZip::open_container(forged_worksheet_package(), Some(LIMIT), Some(16 * 1024))
                .expect("forged declarations pass metadata preflight");

        let first = archive
            .run_operation("parse-sheet", |archive| {
                let shared = WorkbookShared::load(archive)?;
                parse_sheet_with(archive, &shared, 0, "Sheet1")
            })
            .expect_err("actual worksheet output must cross the configured limit");
        assert!(first.starts_with("OOXML_RESOURCE_LIMIT:"), "{first}");
        let details: serde_json::Value = serde_json::from_str(
            first
                .strip_prefix("OOXML_RESOURCE_LIMIT:")
                .expect("canonical envelope prefix"),
        )
        .expect("resource envelope is JSON");
        let violation = &details["details"]["violation"];
        assert_eq!(violation["operation"], "parse-sheet");
        assert_eq!(violation["part"], "xl/worksheets/sheet1.xml");
        assert_eq!(violation["metric"], "actual-inflated-bytes");
        assert_eq!(violation["limit"], LIMIT);
        assert_eq!(violation["observed"], LIMIT + 1);

        let later = archive
            .run_operation("parse", |_| Ok(()))
            .expect_err("poisoned package rejects later operations");
        assert_eq!(later, first);
    }
}

#[cfg(test)]
mod rb7_partial_degradation_tests;

#[cfg(test)]
mod picture_part_tests {
    use super::*;
    use std::io::{Cursor, Write};

    fn workbook_with_content_types(types: &str) -> Vec<u8> {
        let mut bytes = Vec::new();
        {
            let mut zip = zip::ZipWriter::new(Cursor::new(&mut bytes));
            let options = zip::write::SimpleFileOptions::default();
            for (path, body) in [
                ("[Content_Types].xml", types.as_bytes()),
                (
                    "xl/workbook.xml",
                    br#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets/></workbook>"#.as_slice(),
                ),
                ("xl/media/image1.png", b"png".as_slice()),
            ] {
                zip.start_file(path, options).unwrap();
                zip.write_all(body).unwrap();
            }
            zip.finish().unwrap();
        }
        bytes
    }

    #[test]
    fn picture_parts_follow_declared_image_content_types() {
        let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="xml" ContentType="application/xml"/></Types>"#;
        let mut archive =
            XlsxArchive::new(workbook_with_content_types(types), None, None, None).unwrap();
        assert_eq!(archive.picture_part("xl/media/image1.png"), Ok(true));
        assert_eq!(archive.picture_part("xl/workbook.xml"), Ok(false));
        assert!(archive.archive.assert_healthy().is_ok());
    }

    #[test]
    fn over_deep_content_types_fail_the_session_instead_of_serving_nothing() {
        let types = format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{}{}</Types>"#,
            "<x>".repeat(4096),
            "</x>".repeat(4096),
        );
        let mut archive =
            XlsxArchive::new(workbook_with_content_types(&types), None, None, None).unwrap();
        assert!(archive.picture_part("xl/media/image1.png").is_err());
        assert!(archive.archive.assert_healthy().is_err());
    }
}
