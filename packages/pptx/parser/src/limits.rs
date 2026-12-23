//! Resource limits of the PPTX parser and the test-only counters and overrides.

use ooxml_common::resource::{
    HARD_MAX_PPTX_BOOTSTRAP_JSON_BYTES, HARD_MAX_PPTX_BOOTSTRAP_PROJECTION_BYTES,
    HARD_MAX_PPTX_BOOTSTRAP_SLIDES, HARD_MAX_PPTX_MARKDOWN_BYTES,
    HARD_MAX_PPTX_MATERIALIZED_SLIDE_JSON_BYTES, HARD_MAX_PPTX_SHARED_CACHE_ENTRIES,
    HARD_MAX_PPTX_SHARED_CACHE_PROJECTION_BYTES, HARD_MAX_PPTX_SHARED_DEPENDENCY_PROJECTION_BYTES,
    HARD_MAX_PPTX_SHARED_DEPENDENCY_XML_BYTES, HARD_MAX_PPTX_SLIDE_JSON_BYTES,
    HARD_MAX_PPTX_SLIDE_XML_BYTES, HARD_MAX_PPTX_SLIDE_XML_DOM_COMPLEXITY,
    HARD_MAX_XML_DOM_COMPLEXITY,
};

// Test-only counter for `roxmltree::Document::parse` calls on the D4 hot paths
// (slide master build, layout, slide XML + decorations). It exists ONLY under
// `cfg(test)` — `note_layout_master_parse()` compiles to nothing in release, so
// this is zero-cost for shipped builds. A regression test uses it to assert that
// a deck whose slides share one layout + one master parses each of those parts a
// bounded number of times (see `parse_count_scales_with_distinct_parts`),
// guarding against re-introducing the per-slide re-parses this change removed.
#[cfg(test)]
thread_local! {
    pub(crate) static LAYOUT_MASTER_PARSE_COUNT: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static COMMENT_AUTHORS_LOAD_COUNT: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
    pub(crate) static PPTX_SLIDE_JSON_LIMIT_OVERRIDE: std::cell::Cell<Option<u64>> = const { std::cell::Cell::new(None) };
    pub(crate) static PPTX_SLIDE_XML_LIMIT_OVERRIDE: std::cell::Cell<Option<u64>> = const { std::cell::Cell::new(None) };
    pub(crate) static PPTX_INTERNAL_LIMITS_OVERRIDE: std::cell::Cell<Option<PptxInternalLimits>> = const { std::cell::Cell::new(None) };
    pub(crate) static BOOTSTRAP_OUTPUT_SLIDES_RETAINED: std::cell::Cell<u64> = const { std::cell::Cell::new(0) };
}

/// Non-configurable browser-safety candidates. Every value comes from the one
/// generated policy source and awaits M7 corpus calibration. JSON projections
/// are deterministic structural proxies, not exact heap accounting; JS-side
/// caches and the WASM allocator high-water mark remain later milestones.
#[derive(Clone, Copy)]
pub(crate) struct PptxInternalLimits {
    pub(crate) shared_dependency_xml_bytes: u64,
    pub(crate) xml_dom_complexity: u64,
    pub(crate) slide_xml_dom_complexity: u64,
    pub(crate) shared_dependency_projection_bytes: u64,
    pub(crate) shared_cache_entries: u64,
    pub(crate) shared_cache_projection_bytes: u64,
    pub(crate) bootstrap_slides: u64,
    pub(crate) bootstrap_projection_bytes: u64,
    pub(crate) bootstrap_json_bytes: u64,
    pub(crate) markdown_bytes: u64,
    pub(crate) materialized_slide_json_bytes: u64,
}

impl Default for PptxInternalLimits {
    fn default() -> Self {
        Self {
            shared_dependency_xml_bytes: HARD_MAX_PPTX_SHARED_DEPENDENCY_XML_BYTES,
            xml_dom_complexity: HARD_MAX_XML_DOM_COMPLEXITY,
            slide_xml_dom_complexity: HARD_MAX_PPTX_SLIDE_XML_DOM_COMPLEXITY,
            shared_dependency_projection_bytes: HARD_MAX_PPTX_SHARED_DEPENDENCY_PROJECTION_BYTES,
            shared_cache_entries: HARD_MAX_PPTX_SHARED_CACHE_ENTRIES,
            shared_cache_projection_bytes: HARD_MAX_PPTX_SHARED_CACHE_PROJECTION_BYTES,
            bootstrap_slides: HARD_MAX_PPTX_BOOTSTRAP_SLIDES,
            bootstrap_projection_bytes: HARD_MAX_PPTX_BOOTSTRAP_PROJECTION_BYTES,
            bootstrap_json_bytes: HARD_MAX_PPTX_BOOTSTRAP_JSON_BYTES,
            markdown_bytes: HARD_MAX_PPTX_MARKDOWN_BYTES,
            materialized_slide_json_bytes: HARD_MAX_PPTX_MATERIALIZED_SLIDE_JSON_BYTES,
        }
    }
}

pub(crate) fn pptx_internal_limits() -> PptxInternalLimits {
    #[cfg(test)]
    if let Some(limits) = PPTX_INTERNAL_LIMITS_OVERRIDE.with(std::cell::Cell::get) {
        return limits;
    }
    PptxInternalLimits::default()
}

pub(crate) fn pptx_slide_json_limit() -> u64 {
    #[cfg(test)]
    if let Some(limit) = PPTX_SLIDE_JSON_LIMIT_OVERRIDE.with(std::cell::Cell::get) {
        return limit;
    }
    HARD_MAX_PPTX_SLIDE_JSON_BYTES
}

pub(crate) fn pptx_slide_xml_limit() -> u64 {
    #[cfg(test)]
    if let Some(limit) = PPTX_SLIDE_XML_LIMIT_OVERRIDE.with(std::cell::Cell::get) {
        return limit;
    }
    HARD_MAX_PPTX_SLIDE_XML_BYTES
}

/// Increment the D4 parse counter (no-op unless `cfg(test)`). Call immediately
/// before parsing a slide-master / layout / slide XML on the pagination path.
#[inline(always)]
pub(crate) fn note_layout_master_parse() {
    #[cfg(test)]
    LAYOUT_MASTER_PARSE_COUNT.with(|c| c.set(c.get() + 1));
}

#[inline(always)]
pub(crate) fn note_comment_authors_load() {
    #[cfg(test)]
    COMMENT_AUTHORS_LOAD_COUNT.with(|c| c.set(c.get() + 1));
}

#[inline(always)]
pub(crate) fn note_bootstrap_output_slide_retained() {
    #[cfg(test)]
    BOOTSTRAP_OUTPUT_SLIDES_RETAINED.with(|count| count.set(count.get() + 1));
}
