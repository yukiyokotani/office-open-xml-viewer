use ooxml_common::json_measurement::{serialize_json, serialize_json_string};
use ooxml_common::retained_package::FormatPackage;
use wasm_bindgen::prelude::*;

mod archive;
mod chart;
mod chart_compatibility;
mod comments;
mod embedded_fonts;
mod fill;
#[cfg(test)]
mod lib_tests;
mod limits;
mod line_style;
mod markdown;
mod master;
mod media;
mod non_visual;
mod ole_preview;
mod package;
mod picture;
mod presentation;
mod rels;
// Theme font tokens resolved per run language (issue #1627).
mod script_font;
mod shape;
mod slide;
mod smartart;
mod smartart_fallback;
mod standalone;
mod table;
mod table_style;
mod table_style_presets;
mod text;
mod theme;
mod types;

pub use archive::PptxArchive;
use fill::*;
use limits::*;
use master::*;
use package::*;
use presentation::*;
use rels::*;
use shape::*;
use smartart::*;
pub use standalone::{parse_standalone_shape_part, StandaloneShape};
use table_style::*;
use theme::*;
pub(crate) use types::*;

// ===========================
//  Public WASM entry points
// ===========================

/// Parse a pptx archive and return the model as UTF-8 JSON **bytes**.
///
/// Returning `Vec<u8>` (a fresh copy on the JS side) instead of `String` keeps
/// the model out of the JsString/UTF-16 representation: the worker forwards the
/// resulting `ArrayBuffer` to the main thread as a transferable and the main
/// thread does a single `TextDecoder.decode` + `JSON.parse`, collapsing three
/// serializations (Rust String → JsString → structured clone) into one decode.
#[cfg_attr(feature = "wasm-entry", wasm_bindgen)]
pub fn parse_pptx(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<Vec<u8>, JsValue> {
    console_error_panic_hook::set_once();
    let presentation = parse_presentation_from_bytes_with_limits(
        data,
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        "parse",
    )
    .map_err(pptx_parser_js_error)?;
    serialize_json(&presentation).map_err(|e| JsValue::from_str(&format!("serialize error: {e}")))
}

/// WASM-callable markdown projection. Shares the body of `to_markdown_native`
/// so the browser / Node WASM path and the native mcp-server path stay in
/// lock-step. See `to_markdown_native` for the design rationale.
#[cfg_attr(feature = "wasm-entry", wasm_bindgen)]
pub fn pptx_to_markdown(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<String, JsValue> {
    console_error_panic_hook::set_once();
    render_markdown_from_bytes_with_limits(data, max_archive_entry_bytes, max_total_inflated_bytes)
        .map_err(pptx_parser_js_error)
}

/// Native equivalent of `parse_pptx` for use from the MCP server.
pub fn parse_pptx_native(data: &[u8]) -> Result<String, String> {
    let presentation = parse_pptx_model_native(data)?;
    serialize_json_string(&presentation).map_err(|e| e.to_string())
}

/// Native typed equivalent of `parse_pptx_native` with identical limits.
pub fn parse_pptx_model_native(data: &[u8]) -> Result<pptx_model::Presentation, String> {
    parse_presentation_from_bytes(data).map_err(|e| e.to_string())
}

/// Parse a pptx and produce a best-effort, text-focused GitHub-flavoured
/// markdown projection. Explicit headings, bullets, tables, charts, and notes
/// are retained where available; review comments are collected separately.
/// Geometry, inferred shape relationships, fills, strokes, effects, and theme
/// inheritance details are intentionally discarded.
pub fn to_markdown_native(data: &[u8]) -> Result<String, String> {
    render_markdown_from_bytes_with_limits(data, None, None)
}

fn pptx_parser_js_error(error: String) -> JsValue {
    if error.starts_with("OOXML_RESOURCE_LIMIT:") || ooxml_common::opc::is_not_ooxml_error(&error) {
        JsValue::from_str(&error)
    } else {
        JsValue::from_str(&format!("pptx-parser error: {error}"))
    }
}

/// Extract raw bytes for a single entry (e.g. "ppt/media/media2.mp4") from a
/// pptx zip archive. Used by the main thread to materialize media blobs for
/// interactive playback without re-parsing the whole file.
#[cfg_attr(feature = "wasm-entry", wasm_bindgen)]
pub fn extract_media(
    data: &[u8],
    path: &str,
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<Vec<u8>, JsValue> {
    PptxZip::extract_entry(
        data,
        path,
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        "extract-media",
    )
    .map_err(|e| JsValue::from_str(&e))
}

/// Extract raw bytes for a single embedded image entry (e.g.
/// "ppt/media/image1.png") from a pptx zip archive. Used by the main thread to
/// lazily materialize image blobs on demand through a bounded package operation.
#[cfg_attr(feature = "wasm-entry", wasm_bindgen)]
pub fn extract_image(
    data: &[u8],
    path: &str,
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<Vec<u8>, JsValue> {
    PptxZip::extract_entry(
        data,
        path,
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        "extract-image",
    )
    .map_err(|e| JsValue::from_str(&e))
}

/// Extract one font part referenced by `p:embeddedFontLst`.
#[cfg_attr(feature = "wasm-entry", wasm_bindgen)]
pub fn extract_font(
    data: &[u8],
    path: &str,
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<Vec<u8>, JsValue> {
    let zip = PptxZip::open_container(
        data.to_vec(),
        max_archive_entry_bytes,
        max_total_inflated_bytes,
    )
    .map_err(|e| JsValue::from_str(&e))?;
    zip.read_font_part(path).map_err(|e| JsValue::from_str(&e))
}

// ===========================
//  XML helpers (roxmltree)
// ===========================

pub(crate) use ooxml_common::xml_node::{attr, attr_f64, attr_i64, child};

pub(crate) fn children_vec<'a, 'i>(
    node: roxmltree::Node<'a, 'i>,
    local: &str,
) -> Vec<roxmltree::Node<'a, 'i>> {
    node.children()
        .filter(|n| n.is_element() && n.tag_name().name() == local)
        .collect()
}
