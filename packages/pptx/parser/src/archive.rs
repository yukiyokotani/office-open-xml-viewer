//! `PptxArchive`, the stateful WASM handle over one opened presentation, and its
//! slide session.

use crate::limits::{note_bootstrap_output_slide_retained, pptx_internal_limits};
use crate::package::PptxZip;
use crate::pptx_parser_js_error;
use crate::presentation::{
    bootstrap_presentation, produce_slide_unit, produce_slide_unit_with_journal,
    render_markdown_from_shared, serialize_slide_json, PresentationShared,
};
use crate::rels::resolve_path;
use crate::types::*;
use ooxml_common::json_measurement::{measure_json, serialize_json, serialize_json_with_limit};
use ooxml_common::pull::insufficient_credit_error;
use ooxml_common::resource::{HardResourceLimitKind, ResourceUsage};
use ooxml_common::retained_package::FormatPackage;
use wasm_bindgen::prelude::*;

/// A stateful handle over an opened pptx archive.
///
/// The free functions in `lib.rs` (`parse_pptx` / `pptx_to_markdown` / `extract_media`
/// / `extract_image` / `extract_font`) each re-copy the whole file into WASM and re-scan the ZIP
/// central directory on every call. A `PptxArchive` copies the bytes into WASM
/// **once** (in `new`) and keeps the opened [`PptxZip`] session alive, so a `parse`
/// followed by any number of `extract_media` / `extract_image` calls (the
/// viewer's parse-then-lazily-load-media pattern) pays the copy + open cost a
/// single time. The session owns the source bytes, validated central-directory
/// index, resource governor, and first package-wide poison error.
#[cfg_attr(feature = "wasm-entry", wasm_bindgen)]
pub struct PptxArchive {
    /// The admitted OPC package. Construction fails closed when the input is not
    /// a ZIP, not an OPC package, or lacks `ppt/presentation.xml`
    /// (`ooxml_common::opc`), so every method operates on a real presentation.
    pub(crate) archive: PptxZip,
    pub(crate) presentation: Option<PresentationShared>,
    pub(crate) prepared_slide: Option<PreparedSlide>,
    last_slide_usage: Option<ResourceUsage>,
}

pub(crate) struct PreparedSlide {
    index: u32,
    operation_id: u32,
    generation: u32,
    pub(crate) bytes: Option<Vec<u8>>,
    byte_length: usize,
    pub(crate) journal: Option<SlideCacheJournal>,
}

#[derive(Default)]
pub(crate) struct SlideCacheJournal {
    pub(crate) inserted_master_keys: Vec<String>,
    pub(crate) inserted_layout_keys: Vec<String>,
    pub(crate) inserted_layout_source_keys: Vec<String>,
    had_comment_authors: bool,
    had_modern_comment_authors: bool,
    had_no_master_bundle: bool,
    pub(crate) projected_entries: u64,
    pub(crate) projected_bytes: u64,
}

impl SlideCacheJournal {
    fn begin(shared: &PresentationShared) -> Self {
        Self {
            had_comment_authors: shared.comment_authors.is_some(),
            had_modern_comment_authors: shared.modern_comment_authors.is_some(),
            had_no_master_bundle: shared.no_master_bundle.is_some(),
            ..Self::default()
        }
    }

    fn rollback(self, shared: &mut PresentationShared) {
        for key in self.inserted_master_keys {
            shared.master_cache.remove(&key);
        }
        for key in self.inserted_layout_keys {
            shared.layout_cache.remove(&key);
        }
        for key in self.inserted_layout_source_keys {
            shared.layout_source_cache.remove(&key);
        }
        if !self.had_comment_authors {
            shared.comment_authors = None;
        }
        if !self.had_modern_comment_authors {
            shared.modern_comment_authors = None;
        }
        if !self.had_no_master_bundle {
            shared.no_master_bundle = None;
        }
    }

    fn commit(self, shared: &mut PresentationShared) {
        shared.cache_usage.entries = shared
            .cache_usage
            .entries
            .checked_add(self.projected_entries)
            .expect("preflighted PPTX cache entry accounting");
        shared.cache_usage.projected_bytes = shared
            .cache_usage
            .projected_bytes
            .checked_add(self.projected_bytes)
            .expect("preflighted PPTX cache byte accounting");
    }
}

#[derive(Default)]
pub(crate) struct SharedCacheUsage {
    pub(crate) entries: u64,
    pub(crate) projected_bytes: u64,
}

pub(crate) fn observe_shared_cache_candidate<T: serde::Serialize>(
    reporter: &ooxml_common::package_session::PackageLimitReporter,
    part: Option<&str>,
    value: &T,
    usage: &mut SharedCacheUsage,
    journal: Option<&mut SlideCacheJournal>,
) -> Result<(), String> {
    // Include the cache identity as well as the owned value. Entry-count caps
    // cover map/node overhead; this projection covers retained key/value data.
    let candidate = measure_json(&(part, value))?.json_bytes;
    let limits = pptx_internal_limits();
    reporter.observe_hard_limit(
        HardResourceLimitKind::PptxSharedDependencyProjectionBytes,
        part,
        reporter.limit(
            HardResourceLimitKind::PptxSharedDependencyProjectionBytes,
            limits.shared_dependency_projection_bytes,
        ),
        candidate,
    )?;

    let pending_entries = journal.as_ref().map_or(0, |entry| entry.projected_entries);
    let pending_bytes = journal.as_ref().map_or(0, |entry| entry.projected_bytes);
    let projected_entries = usage
        .entries
        .checked_add(pending_entries)
        .and_then(|value| value.checked_add(1))
        .unwrap_or(u64::MAX);
    let projected_bytes = usage
        .projected_bytes
        .checked_add(pending_bytes)
        .and_then(|value| value.checked_add(candidate))
        .unwrap_or(u64::MAX);
    reporter.observe_hard_limit(
        HardResourceLimitKind::PptxSharedCacheEntries,
        part,
        reporter.limit(
            HardResourceLimitKind::PptxSharedCacheEntries,
            limits.shared_cache_entries,
        ),
        projected_entries,
    )?;
    reporter.observe_hard_limit(
        HardResourceLimitKind::PptxSharedCacheProjectionBytes,
        part,
        reporter.limit(
            HardResourceLimitKind::PptxSharedCacheProjectionBytes,
            limits.shared_cache_projection_bytes,
        ),
        projected_bytes,
    )?;

    if let Some(journal) = journal {
        journal.projected_entries += 1;
        journal.projected_bytes += candidate;
    } else {
        usage.entries = projected_entries;
        usage.projected_bytes = projected_bytes;
    }
    Ok(())
}

#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
struct PresentationBootstrapProjection<'a> {
    slide_count: usize,
    slide_width: i64,
    slide_height: i64,
    default_text_color: Option<&'a str>,
    major_font: Option<&'a str>,
    minor_font: Option<&'a str>,
    hlink_color: Option<&'a str>,
    fol_hlink_color: Option<&'a str>,
    embedded_fonts: &'a [PptxEmbeddedFontRef],
    slides: &'a [BootstrapSlideProjection<'a>],
}

#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
struct BootstrapSlideProjection<'a> {
    index: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    slide_id: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    part_name: Option<&'a str>,
}

pub(crate) fn serialize_presentation_bootstrap(
    shared: &PresentationShared,
    reporter: &ooxml_common::package_session::PackageLimitReporter,
) -> Result<Vec<u8>, String> {
    let limits = pptx_internal_limits();
    let empty_slides: [BootstrapSlideProjection<'_>; 0] = [];
    let base = PresentationBootstrapProjection {
        slide_count: shared.slide_descriptors.len(),
        slide_width: shared.slide_width,
        slide_height: shared.slide_height,
        default_text_color: shared.theme.get("dk1").map(String::as_str),
        major_font: shared.theme.get("+mj-lt").map(String::as_str),
        minor_font: shared.theme.get("+mn-lt").map(String::as_str),
        hlink_color: shared.theme.get("hlink").map(String::as_str),
        fol_hlink_color: shared.theme.get("folHlink").map(String::as_str),
        embedded_fonts: &shared.embedded_fonts,
        slides: &empty_slides,
    };
    let mut projected_json_bytes = measure_json(&base)?.json_bytes;
    reporter.observe_hard_limit(
        HardResourceLimitKind::PptxBootstrapJsonBytes,
        Some("ppt/presentation.xml"),
        reporter.limit(
            HardResourceLimitKind::PptxBootstrapJsonBytes,
            limits.bootstrap_json_bytes,
        ),
        projected_json_bytes,
    )?;

    let mut slides = Vec::with_capacity(shared.slide_descriptors.len());
    for descriptor in &shared.slide_descriptors {
        // `resolve_path` owns at most one candidate here. The exact candidate
        // projection is admitted before it is pushed into the retained output,
        // preventing repeated relationship targets from multiplying unchecked.
        let part_name = descriptor
            .relationship_id
            .as_ref()
            .and_then(|id| shared.pres_rels.get(id))
            .map(|target| resolve_path("ppt/presentation.xml", target));
        let candidate = BootstrapSlideProjection {
            index: descriptor.index,
            slide_id: descriptor.slide_id,
            part_name: part_name.as_deref(),
        };
        let candidate_bytes = measure_json(&candidate)?.json_bytes;
        let comma = u64::from(!slides.is_empty());
        let next_projection = projected_json_bytes
            .saturating_add(comma)
            .saturating_add(candidate_bytes);
        reporter.observe_hard_limit(
            HardResourceLimitKind::PptxBootstrapJsonBytes,
            Some("ppt/presentation.xml"),
            reporter.limit(
                HardResourceLimitKind::PptxBootstrapJsonBytes,
                limits.bootstrap_json_bytes,
            ),
            next_projection,
        )?;
        slides.push(BootstrapSlide {
            index: descriptor.index,
            slide_id: descriptor.slide_id,
            part_name,
        });
        note_bootstrap_output_slide_retained();
        projected_json_bytes = next_projection;
    }

    let bootstrap = PresentationBootstrap {
        slide_count: shared.slide_descriptors.len(),
        slide_width: shared.slide_width,
        slide_height: shared.slide_height,
        default_text_color: shared.theme.get("dk1").cloned(),
        major_font: shared.theme.get("+mj-lt").cloned(),
        minor_font: shared.theme.get("+mn-lt").cloned(),
        hlink_color: shared.theme.get("hlink").cloned(),
        fol_hlink_color: shared.theme.get("folHlink").cloned(),
        embedded_fonts: shared.embedded_fonts.clone(),
        slides,
    };
    let bytes = serialize_json_with_limit(
        &bootstrap,
        Some(reporter),
        HardResourceLimitKind::PptxBootstrapJsonBytes,
        Some("ppt/presentation.xml"),
        reporter.limit(
            HardResourceLimitKind::PptxBootstrapJsonBytes,
            limits.bootstrap_json_bytes,
        ),
        "presentation bootstrap JSON exceeds its hard ceiling",
    )?;
    debug_assert_eq!(bytes.len() as u64, projected_json_bytes);
    Ok(bytes)
}

impl PptxArchive {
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

#[cfg_attr(feature = "wasm-entry", wasm_bindgen)]
impl PptxArchive {
    pub(crate) fn ensure_presentation(&mut self) -> Result<(), String> {
        if self.presentation.is_none() {
            self.presentation =
                Some(bootstrap_presentation(&mut self.archive).map_err(|e| e.to_string())?);
        }
        Ok(())
    }

    /// Copy `data` into WASM once and open the ZIP central directory once.
    /// Resource limits are retained by the package session and applied to every
    /// subsequent logical operation.
    ///
    /// `data` is taken by value (`Vec<u8>`): wasm-bindgen copies the JS `Uint8Array`
    /// once into a WASM-owned buffer and hands that allocation to Rust as this
    /// `Vec`, which `Cursor` then takes by value — a single copy across the
    /// JS→WASM boundary. Taking `&[u8]` would force a second `to_vec()` copy so
    /// the `Cursor` could own its backing store, transiently doubling WASM
    /// linear memory to ~2x the file size during construction.
    #[cfg_attr(feature = "wasm-entry", wasm_bindgen(constructor))]
    pub fn new_with_internal_limit_scale(
        data: Vec<u8>,
        max_archive_entry_bytes: Option<u64>,
        max_total_inflated_bytes: Option<u64>,
        max_archive_entries: Option<u64>,
        internal_limit_scale: Option<u32>,
    ) -> Result<PptxArchive, JsValue> {
        console_error_panic_hook::set_once();
        let archive = PptxZip::open_package(
            data,
            max_archive_entry_bytes,
            max_total_inflated_bytes,
            max_archive_entries,
            internal_limit_scale,
        )
        .map_err(|error| JsValue::from_str(&error))?;
        Ok(PptxArchive {
            archive,
            presentation: None,
            prepared_slide: None,
            last_slide_usage: None,
        })
    }

    /// Parse the retained archive and return the model as UTF-8 JSON bytes.
    /// Byte-for-byte identical to `parse_pptx` on the same file.
    pub fn parse(&mut self) -> Result<Vec<u8>, JsValue> {
        self.parse_inner().map_err(pptx_parser_js_error)
    }

    pub(crate) fn parse_inner(&mut self) -> Result<Vec<u8>, String> {
        if self.prepared_slide.is_some() {
            return Err("a slide unit is awaiting acknowledgement".to_string());
        }
        self.archive.begin_operation("parse")?;
        let result = (|| -> Result<Presentation, String> {
            self.ensure_presentation()?;
            let mut shared = self.presentation.take().expect("presentation loaded above");
            let zip = &mut self.archive;
            let mut slides = Vec::with_capacity(shared.slide_descriptors.len());
            for index in 0..shared.slide_descriptors.len() {
                slides
                    .push(produce_slide_unit(index, &mut shared, zip).map_err(|e| e.to_string())?);
            }
            shared.finish(slides).map_err(|e| e.to_string())
        })();
        let presentation = self.archive.settle_operation(result)?;
        serialize_json(&presentation).map_err(|e| format!("serialize error: {e}"))
    }

    /// Open presentation metadata without parsing any slide parts. Hidden state,
    /// notes, and comments remain slide-local because PresentationML stores them
    /// in `p:sld` and slide relationships (ECMA-376 Part 1 §§19.2-19.3).
    pub fn presentation_bootstrap(&mut self) -> Result<Vec<u8>, JsValue> {
        self.presentation_bootstrap_inner()
            .map_err(|error| JsValue::from_str(&error))
    }

    pub(crate) fn presentation_bootstrap_inner(&mut self) -> Result<Vec<u8>, String> {
        if self.prepared_slide.is_some() {
            return Err("a slide unit is awaiting acknowledgement".to_string());
        }
        self.archive.begin_operation("presentation-bootstrap")?;
        let result = (|| -> Result<Vec<u8>, String> {
            self.ensure_presentation()?;
            let reporter = self.archive.operation()?.limit_reporter()?;
            let shared = self
                .presentation
                .as_ref()
                .expect("presentation loaded above");
            serialize_presentation_bootstrap(shared, &reporter)
        })();
        self.archive.settle_operation(result)
    }

    /// Prepare or replay one complete random-access slide. The unit is never
    /// split: insufficient byte credit returns an error while retaining the
    /// exact prepared bytes for a later retry.
    pub fn pull_slide(
        &mut self,
        slide_index: u32,
        operation_id: u32,
        generation: u32,
        byte_credit: u32,
    ) -> Result<Vec<u8>, JsValue> {
        self.pull_slide_inner(slide_index, operation_id, generation, byte_credit as usize)
            .map_err(|error| JsValue::from_str(&error))
    }

    pub(crate) fn pull_slide_inner(
        &mut self,
        slide_index: u32,
        operation_id: u32,
        generation: u32,
        byte_credit: usize,
    ) -> Result<Vec<u8>, String> {
        if operation_id == 0 || generation == 0 || byte_credit == 0 {
            return Err("operation id, generation, and byte credit must be positive".to_string());
        }
        if self.prepared_slide.is_some() {
            if let Err(error) = self.archive.assert_healthy() {
                self.cancel_slide();
                return Err(error);
            }
            let prepared = self.prepared_slide.as_ref().expect("checked above");
            if (prepared.index, prepared.operation_id, prepared.generation)
                != (slide_index, operation_id, generation)
            {
                return Err("another slide unit is awaiting acknowledgement".to_string());
            }
            if prepared.bytes.is_none() {
                return Err("slide unit must be acknowledged before another pull".to_string());
            }
            if prepared.byte_length > byte_credit {
                return Err(insufficient_credit_error(prepared.byte_length, byte_credit));
            }
            return Ok(self
                .prepared_slide
                .as_mut()
                .expect("prepared checked above")
                .bytes
                .take()
                .expect("prepared bytes checked above"));
        }
        // Bootstrap is a separate committed package operation. A canceled slide
        // can therefore roll back only slide-local cache insertions without
        // discarding presentation metadata or retaining uncommitted reads.
        if self.presentation.is_none() {
            self.archive.begin_operation("presentation-bootstrap")?;
            let bootstrap = self.ensure_presentation();
            self.archive.settle_operation(bootstrap)?;
        }
        self.archive.begin_operation("slide-cursor")?;
        let mut journal = SlideCacheJournal::begin(
            self.presentation
                .as_ref()
                .expect("presentation bootstrapped above"),
        );
        let result = (|| -> Result<Vec<u8>, String> {
            self.ensure_presentation()?;
            let shared = self
                .presentation
                .as_mut()
                .expect("presentation loaded above");
            let zip = &mut self.archive;
            let produced = produce_slide_unit_with_journal(
                slide_index as usize,
                shared,
                zip,
                Some(&mut journal),
                serialize_slide_json,
            )
            .map_err(|error| error.to_string())?;
            zip.assert_healthy()?;
            Ok(produced.output)
        })();
        let bytes = match result {
            Ok(bytes) => bytes,
            Err(error) => {
                let zip = &mut self.archive;
                zip.cancel_operation();
                journal.rollback(
                    self.presentation
                        .as_mut()
                        .expect("presentation bootstrapped above"),
                );
                return Err(zip.assert_healthy().err().unwrap_or(error));
            }
        };
        let byte_length = bytes.len();
        self.prepared_slide = Some(PreparedSlide {
            index: slide_index,
            operation_id,
            generation,
            bytes: Some(bytes),
            byte_length,
            journal: Some(journal),
        });
        self.pull_slide_inner(slide_index, operation_id, generation, byte_credit)
    }

    pub fn acknowledge_slide(&mut self, operation_id: u32, generation: u32) -> Result<(), JsValue> {
        self.acknowledge_slide_inner(operation_id, generation)
            .map_err(|error| JsValue::from_str(&error))
    }

    pub(crate) fn acknowledge_slide_inner(
        &mut self,
        operation_id: u32,
        generation: u32,
    ) -> Result<(), String> {
        let prepared = self
            .prepared_slide
            .as_ref()
            .ok_or_else(|| "no slide unit is awaiting acknowledgement".to_string())?;
        if (prepared.operation_id, prepared.generation) != (operation_id, generation) {
            return Err("slide acknowledgement identity is stale or invalid".to_string());
        }
        if prepared.bytes.is_some() {
            return Err("slide unit cannot be acknowledged before delivery".to_string());
        }
        if let Err(error) = self.archive.assert_healthy() {
            self.cancel_slide();
            return Err(error);
        }
        let zip = &mut self.archive;
        self.last_slide_usage = zip.operation_usage();
        if let Err(error) = zip.finish_operation() {
            self.cancel_slide();
            return Err(error);
        }
        let prepared = self
            .prepared_slide
            .take()
            .expect("prepared slide was validated above");
        if let (Some(journal), Some(shared)) = (prepared.journal, self.presentation.as_mut()) {
            journal.commit(shared);
        }
        Ok(())
    }

    pub fn cancel_slide(&mut self) {
        if let Some(prepared) = self.prepared_slide.take() {
            if let (Some(journal), Some(shared)) = (prepared.journal, self.presentation.as_mut()) {
                journal.rollback(shared);
            }
        }
        self.last_slide_usage = self.archive.operation_usage();
        self.archive.cancel_operation();
    }

    pub fn close_presentation_session(&mut self) {
        self.cancel_slide();
        self.presentation.take();
    }

    pub fn slide_cursor_resource_usage(&self) -> Result<Vec<u8>, JsValue> {
        let usage = self
            .archive
            .operation_usage()
            .or(self.last_slide_usage)
            .ok_or_else(|| JsValue::from_str("slide cursor usage is unavailable"))?;
        serialize_json(&usage)
            .map_err(|error| JsValue::from_str(&format!("serialize error: {error}")))
    }

    /// Session-wide archive accounting after bootstrap, slide parsing, or any
    /// later lazy image/media extraction. Diagnostic only: this is not an
    /// allocator-memory estimate.
    pub fn resource_usage(&self) -> Result<Vec<u8>, JsValue> {
        let usage = self.archive.usage();
        serialize_json(&usage)
            .map_err(|error| JsValue::from_str(&format!("serialize error: {error}")))
    }

    /// Fail cached worker operations after this package session was poisoned.
    pub fn assert_healthy(&self) -> Result<(), JsValue> {
        self.archive
            .assert_healthy()
            .map_err(|e| JsValue::from_str(&e))
    }

    /// Extract raw bytes for one media entry (e.g. "ppt/media/media2.mp4") from
    /// the retained archive. Twin of the free `extract_media`, but reads through
    /// the already-open archive instead of re-opening it.
    pub fn extract_media(&mut self, path: &str) -> Result<Vec<u8>, JsValue> {
        self.archive
            .read_part_in_independent_operation("extract-media", path)
            .map_err(|e| JsValue::from_str(&e))
    }

    /// Extract raw bytes for one embedded image entry (e.g.
    /// "ppt/media/image1.png") from the retained archive. Twin of the free
    /// `extract_image`.
    pub fn extract_image(&mut self, path: &str) -> Result<Vec<u8>, JsValue> {
        self.archive
            .read_part_in_independent_operation("extract-image", path)
            .map_err(|e| JsValue::from_str(&e))
    }

    /// Extract raw bytes for one font part retained by `p:embeddedFontLst`.
    pub fn extract_font(&mut self, path: &str) -> Result<Vec<u8>, JsValue> {
        self.archive
            .read_font_part(path)
            .map_err(|e| JsValue::from_str(&e))
    }

    /// GitHub-flavoured markdown projection of the retained archive. Mirrors the
    /// free `pptx_to_markdown`.
    pub fn to_markdown(&mut self) -> Result<String, JsValue> {
        self.render_markdown_inner().map_err(pptx_parser_js_error)
    }

    pub(crate) fn render_markdown_inner(&mut self) -> Result<String, String> {
        if self.prepared_slide.is_some() {
            return Err("a slide unit is awaiting acknowledgement".to_string());
        }
        self.archive.begin_operation("markdown")?;
        let result = (|| -> Result<String, String> {
            self.ensure_presentation()?;
            let mut shared = self.presentation.take().expect("presentation loaded above");
            let rendered = render_markdown_from_shared(&mut shared, &mut self.archive);
            self.presentation = Some(shared);
            rendered
        })();
        self.archive.settle_operation(result)
    }
}
