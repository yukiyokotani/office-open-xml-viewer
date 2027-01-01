use wasm_bindgen::prelude::*;

use ooxml_common::json_measurement::{serialize_json, serialize_json_string};
use ooxml_common::resource::HardResourceLimitKind;
pub(crate) use ooxml_common::retained_package::{read_zip_string, FormatPackage};
#[cfg(test)]
use ooxml_common::spreadsheet_color::resolve_color_attrs;

mod archive;
mod cell_ref;
mod chart;
mod chart_compatibility;
mod color;
mod comments;
mod conditional_format;
mod drawing;
#[cfg(test)]
mod finite_worksheet_policy_tests;
mod formula_sources;
mod markdown;
mod package;
mod pivot;
#[cfg(test)]
mod pivot_metadata_tests;
mod rels;
mod shared_formula;
mod shared_strings;
mod sheet;
mod slicer;
mod sparkline;
mod styles;
mod table;
mod types;
mod workbook;
mod worksheet;
mod worksheet_cursor;
mod worksheet_plain_rows;
mod worksheet_projector;
mod worksheet_reference;
mod worksheet_resource_policy;
#[cfg(test)]
mod xstring_tests;

pub use archive::XlsxArchive;
use cell_ref::*;
use color::*;
use drawing::*;
use package::*;
use rels::*;
use sheet::*;
pub use types::*;
use workbook::*;
use worksheet::*;
#[cfg(test)]
use worksheet_projector::stream_worksheet_rows;
#[cfg(test)]
use worksheet_reference::extract_reference_cells;
pub use worksheet_resource_policy::WorksheetResourcePolicy;

/// Parse a xlsx archive's workbook index and return it as UTF-8 JSON **bytes**.
///
/// Returning `Vec<u8>` (a fresh copy on the JS side) instead of `String` keeps
/// the model out of the JsString/UTF-16 representation: the worker forwards the
/// resulting `ArrayBuffer` to the main thread as a transferable and the main
/// thread does a single `TextDecoder.decode` + `JSON.parse`, collapsing three
/// serializations (Rust String → JsString → structured clone) into one decode.
#[wasm_bindgen]
pub fn parse_xlsx(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<Vec<u8>, JsValue> {
    console_error_panic_hook::set_once();
    parse_xlsx_inner_with_limits(data, max_archive_entry_bytes, max_total_inflated_bytes)
        .and_then(|wb| serialize_json(&wb).map_err(|e| format!("serialize error: {e}")))
        .map_err(|error| JsValue::from_str(&error))
}

// ===========================
//  Native (non-WASM) API
// ===========================

/// Returns workbook overview (sheet names and metadata) as JSON.
/// Native equivalent of `parse_xlsx` for use from the MCP server.
pub fn parse_workbook_native(data: &[u8]) -> Result<String, String> {
    parse_workbook_model_native(data)
        .and_then(|wb| serialize_json_string(&wb).map_err(|e| e.to_string()))
}

/// Native typed workbook overview through the same parse and resource limits.
pub fn parse_workbook_model_native(data: &[u8]) -> Result<xlsx_model::Workbook, String> {
    parse_xlsx_inner(data).map(|parsed| parsed.workbook)
}

/// Parse the workbook and project every sheet to GitHub-flavoured markdown:
/// `## SheetName` headings followed by a pipe table per sheet. Merged-cell
/// continuation cells are rendered as empty; the display value comes from the
/// WASM-callable markdown projection (mirrors `to_markdown_native`).
#[wasm_bindgen]
pub fn xlsx_to_markdown(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<String, JsValue> {
    console_error_panic_hook::set_once();
    to_markdown_impl_with_limits(data, max_archive_entry_bytes, max_total_inflated_bytes)
        .map_err(|error| JsValue::from_str(&error))
}

/// Extract raw bytes for a single embedded image entry (e.g.
/// "xl/media/image1.png") from an xlsx zip archive. Thin `wasm_bindgen` wrapper
/// over the shared [`ooxml_common::zip::extract_zip_entry`] reader; used by the
/// main thread to lazily materialize image blobs on demand.
#[wasm_bindgen]
pub fn extract_image(
    data: &[u8],
    path: &str,
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<Vec<u8>, JsValue> {
    ooxml_common::zip::extract_zip_entry(
        data,
        path,
        ooxml_common::resource::OoxmlFormat::Xlsx,
        max_archive_entry_bytes,
        max_total_inflated_bytes,
    )
    .map_err(|e| JsValue::from_str(&e))
}

/// cached `<v>` so formula formulas show their results, not the formula text.
/// Designed for AI agents that need to read the spreadsheet content
/// efficiently — drops styling, formatting, charts, sparklines, drawings.
pub fn to_markdown_native(data: &[u8]) -> Result<String, String> {
    to_markdown_impl(data)
}

/// Shared implementation between `to_markdown_native` (mcp-server) and
/// `xlsx_to_markdown` (browser / Node WASM).
fn to_markdown_impl(data: &[u8]) -> Result<String, String> {
    to_markdown_impl_with_limits(data, None, None)
}

fn to_markdown_impl_with_limits(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<String, String> {
    let mut archive = XlsxZip::open_package(
        data.to_vec(),
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        None,
        None,
    )?;
    archive.run_operation("markdown", to_markdown_from_archive)
}

/// Render every sheet of an opened archive to markdown. Shared by the free
/// `xlsx_to_markdown` / `to_markdown_native` and `XlsxArchive::to_markdown`;
/// loads the workbook-level [`WorkbookShared`] parts once and renders each sheet
/// through the same `parse_sheet_with` pipeline as the JSON path (so markdown and
/// JSON never diverge on cell values).
fn to_markdown_from_archive(archive: &mut XlsxZip) -> Result<String, String> {
    let shared = WorkbookShared::load(archive)?;
    let mut out = String::new();
    let mut review_comments = String::new();
    let mut has_comments = false;
    for (idx, sheet_meta) in shared.sheets.iter().enumerate() {
        let sheet_json =
            parse_sheet_with(archive, &shared, idx as u32, &sheet_meta.name).map_err(|error| {
                format!(
                    "sheet '{}' (#{}) parse failed: {}",
                    sheet_meta.name, idx, error
                )
            })?;
        let sheet: serde_json::Value =
            serde_json::from_slice(&sheet_json).map_err(|e| e.to_string())?;
        // Comments are retained for the end of the document, so they share
        // the budget every later table is checked against.
        let table_budget = xlsx_markdown_limit().saturating_sub(review_comments.len() as u64);
        let rendered =
            markdown::render_sheet(&sheet, &shared.shared_strings, &mut out, table_budget);
        if let Err(observed) = rendered {
            let projected = observed.saturating_add(review_comments.len() as u64);
            return Err(markdown_limit_error(archive, projected));
        }
        // Comments are appended after every table; charge them to the same
        // budget as they are written, so they cannot accumulate past it.
        let comment_budget = xlsx_markdown_limit().saturating_sub(out.len() as u64);
        if let Err(observed) = markdown::render_sheet_comments(
            &sheet,
            &mut review_comments,
            &mut has_comments,
            comment_budget,
        ) {
            let projected = (out.len() as u64).saturating_add(observed);
            return Err(markdown_limit_error(archive, projected));
        }
    }
    let total = (out.len() as u64).saturating_add(review_comments.len() as u64);
    if total > xlsx_markdown_limit() {
        return Err(markdown_limit_error(archive, total));
    }
    out.push_str(&review_comments);
    Ok(out)
}

/// Markdown output ceiling, matching the DOCX and PPTX markdown hard ceilings.
/// Implementation resource policy: a projection larger than this fails with a
/// typed `xlsx-markdown:bytes` violation instead of exhausting WASM memory.
fn xlsx_markdown_limit() -> u64 {
    HardResourceLimitKind::XlsxMarkdownBytes
        .limit(ooxml_common::resource::HARD_MAX_PPTX_MARKDOWN_BYTES)
}

fn markdown_limit_error(archive: &mut XlsxZip, observed: u64) -> String {
    let reported = archive
        .operation()
        .and_then(|operation| operation.limit_reporter())
        .and_then(|reporter| {
            reporter.observe_hard_limit(
                HardResourceLimitKind::XlsxMarkdownBytes,
                None,
                xlsx_markdown_limit(),
                observed,
            )
        });
    match reported {
        Err(error) => error,
        Ok(()) => {
            format!(
                "xlsx markdown projection exceeds {} bytes ({observed})",
                xlsx_markdown_limit()
            )
        }
    }
}

/// Parses a single worksheet by 0-based index and returns it as JSON.
/// Native equivalent of `parse_sheet` for use from the MCP server. Shares the
/// exact per-sheet pipeline (`WorkbookShared::load` + `parse_sheet_with`) with
/// the WASM `parse_sheet`, then decodes the JSON bytes to a `String` — so the
/// native and WASM paths can never drift.
pub fn parse_sheet_native(data: &[u8], sheet_index: u32, name: &str) -> Result<String, String> {
    let mut archive = XlsxZip::open_package(data.to_vec(), None, None, None, None)?;
    parse_sheet_native_in(&mut archive, sheet_index, name)
}

/// Same as `parse_sheet_native`, but with an explicit per-archive worksheet
/// policy. The policy is configured after admission and before the operation.
pub fn parse_sheet_native_with_worksheet_limits(
    data: &[u8],
    sheet_index: u32,
    name: &str,
    policy: WorksheetResourcePolicy,
) -> Result<String, String> {
    let mut archive = XlsxZip::open_package(data.to_vec(), None, None, None, None)?;
    archive.configure_worksheet_policy(policy)?;
    parse_sheet_native_in(&mut archive, sheet_index, name)
}

fn parse_sheet_native_in(
    archive: &mut XlsxZip,
    sheet_index: u32,
    name: &str,
) -> Result<String, String> {
    archive.run_operation("parse-sheet", |archive| {
        let shared = WorkbookShared::load(archive)?;
        let json = parse_sheet_with(archive, &shared, sheet_index, name)?;
        String::from_utf8(json).map_err(|error| error.to_string())
    })
}

/// Native typed worksheet through the same parse operation and bounded JSON
/// projection check as `parse_sheet_native`.
pub fn parse_sheet_model_native(
    data: &[u8],
    sheet_index: u32,
    name: &str,
) -> Result<xlsx_model::Worksheet, String> {
    let mut archive = XlsxZip::open_package(data.to_vec(), None, None, None, None)?;
    parse_sheet_model_native_in(&mut archive, sheet_index, name)
}

/// Same as `parse_sheet_model_native`, but with an explicit per-archive
/// worksheet policy.
pub fn parse_sheet_model_native_with_worksheet_limits(
    data: &[u8],
    sheet_index: u32,
    name: &str,
    policy: WorksheetResourcePolicy,
) -> Result<xlsx_model::Worksheet, String> {
    let mut archive = XlsxZip::open_package(data.to_vec(), None, None, None, None)?;
    archive.configure_worksheet_policy(policy)?;
    parse_sheet_model_native_in(&mut archive, sheet_index, name)
}

fn parse_sheet_model_native_in(
    archive: &mut XlsxZip,
    sheet_index: u32,
    name: &str,
) -> Result<xlsx_model::Worksheet, String> {
    archive.run_operation("parse-sheet", |archive| {
        let shared = WorkbookShared::load(archive)?;
        let (mut worksheet, part) = parse_sheet_model_with(archive, &shared, sheet_index, name)?;
        // Only the renderer evaluates the formulas that need them.
        worksheet.formula_sheets.clear();
        serialize_worksheet_bounded(archive, &part, &worksheet)?;
        Ok(worksheet)
    })
}

#[cfg(test)]
mod color_tint_tests {
    use super::resolve_color_attrs;

    #[test]
    fn explicit_rgb_uses_the_same_sml_luminance_tint_as_theme_colors() {
        for (tint, expected) in [
            ("-1", "#000000"),
            ("-0.5", "#404040"),
            ("0", "#808080"),
            ("0.5", "#C0C0C0"),
            ("1", "#FFFFFF"),
        ] {
            for rgb in ["FF808080", "808080"] {
                assert_eq!(
                    resolve_color_attrs(Some(rgb), None, Some(tint), None, &[]).as_deref(),
                    Some(expected)
                );
            }
        }
    }

    #[test]
    fn indexed_colors_also_receive_tint_after_resolving_the_palette() {
        assert_eq!(
            resolve_color_attrs(None, None, Some("1"), Some("0"), &[]).as_deref(),
            Some("#FFFFFF")
        );
        assert_eq!(
            resolve_color_attrs(None, None, Some("-1"), Some("1"), &[]).as_deref(),
            Some("#000000")
        );
    }

    #[test]
    fn rgb_tint_reaches_fonts_pattern_fills_borders_and_differential_styles() {
        let source = r##"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <fonts><font><color rgb="FF808080" tint="-0.5"/></font></fonts>
            <fills><fill><patternFill patternType="solid"><fgColor rgb="FF808080" tint="0.5"/><bgColor indexed="0" tint="1"/></patternFill></fill></fills>
            <borders><border><bottom style="thin"><color rgb="FF808080" tint="-0.5"/></bottom></border></borders>
            <dxfs><dxf><font><color rgb="FF808080" tint="0.5"/></font><fill><patternFill patternType="solid"><fgColor rgb="FF808080" tint="-0.5"/></patternFill></fill><border><bottom style="thin"><color rgb="FF808080" tint="0.5"/></bottom></border></dxf></dxfs>
        </styleSheet>"##;
        let doc = roxmltree::Document::parse(source).unwrap();
        assert_eq!(
            super::styles::parse_fonts(&doc, &[])[0].color.as_deref(),
            Some("#404040")
        );
        let fills = super::styles::parse_fills(&doc, &[]);
        assert_eq!(fills[0].fg_color.as_deref(), Some("#C0C0C0"));
        assert_eq!(fills[0].bg_color.as_deref(), Some("#FFFFFF"));
        assert_eq!(
            super::styles::parse_borders(&doc, &[])[0]
                .bottom
                .as_ref()
                .unwrap()
                .color
                .as_deref(),
            Some("#404040")
        );
        let dxf = super::styles::parse_dxfs(&doc, &[]).remove(0);
        assert_eq!(dxf.font.unwrap().color.as_deref(), Some("#C0C0C0"));
        assert_eq!(dxf.fill.unwrap().fg_color.as_deref(), Some("#404040"));
        assert_eq!(
            dxf.border.unwrap().bottom.unwrap().color.as_deref(),
            Some("#C0C0C0")
        );
        assert_eq!(
            super::extract_tab_color_from_head(
                r#"<worksheet><sheetPr><tabColor rgb="FF808080" tint="0.5"/></sheetPr><sheetData>"#,
                &[]
            )
            .as_deref(),
            Some("#C0C0C0")
        );
    }

    #[test]
    fn source_kind_does_not_change_hue_preserving_tint_and_invalid_metadata_is_not_clamped() {
        let theme = vec!["#4472C4".to_owned(); 12];
        for tint in [
            "-1", "-0.75", "-0.5", "-0.25", "-0.00001", "0", "0.00001", "0.25", "0.5", "0.75", "1",
        ] {
            assert_eq!(
                resolve_color_attrs(Some("FF4472C4"), None, Some(tint), None, &[]),
                resolve_color_attrs(None, Some("4"), Some(tint), None, &theme)
            );
        }
        for tint in ["NaN", "inf", "-inf", "1.01", "-1.01", "invalid"] {
            assert_eq!(
                resolve_color_attrs(Some("FF4472C4"), None, Some(tint), None, &[]).as_deref(),
                Some("#4472C4")
            );
            assert_eq!(
                resolve_color_attrs(None, Some("4"), Some(tint), None, &theme).as_deref(),
                Some("#4472C4")
            );
        }
        assert_eq!(
            resolve_color_attrs(Some("FF808080"), None, Some(" 0.5 "), None, &[]).as_deref(),
            Some("#C0C0C0")
        );
        // Malformed non-hex RGB is not a color (#1957), whatever its length.
        assert!(resolve_color_attrs(Some("あ12345"), None, Some("0.5"), None, &[]).is_none());
        assert!(resolve_color_attrs(Some("あ123"), None, Some("0.5"), None, &[]).is_none());
    }
}

#[cfg(test)]
mod extract_image_tests {
    use super::extract_image;

    #[test]
    fn extract_image_reads_entry() {
        use std::io::{Cursor, Write};
        let mut buf = Vec::new();
        {
            let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
            let o = zip::write::SimpleFileOptions::default();
            w.start_file("xl/media/i.png", o).unwrap();
            w.write_all(b"X").unwrap();
            crate::write_test_content_types(&mut w);
            w.finish().unwrap();
        }
        assert_eq!(
            extract_image(&buf, "xl/media/i.png", None, None).unwrap(),
            b"X"
        );
        // ECMA-376 Part 2 §6.2.2.3 part-name equivalence (shared package
        // lookup): ASCII case and percent-encoded unreserved characters.
        for spelling in ["XL/Media/I.PNG", "xl/%6Dedia/%69.png"] {
            assert_eq!(extract_image(&buf, spelling, None, None).unwrap(), b"X");
        }
    }
}
