//! Presentation part: the shared bootstrap and the per-slide production from it.

use crate::archive::{observe_shared_cache_candidate, SharedCacheUsage, SlideCacheJournal};
use crate::comments::{
    CLASSIC_COMMENT_AUTHOR_RELATIONSHIP_TYPES, MODERN_COMMENT_AUTHOR_RELATIONSHIP_TYPES,
};
use crate::embedded_fonts::parse_embedded_font_refs;
use crate::fill::parse_background;
use crate::limits::{note_layout_master_parse, pptx_internal_limits, pptx_slide_json_limit};
use crate::markdown::{render_review_comments_md, render_slide_md};
use crate::master::{
    build_master_bundle, default_text_level_bullets, default_text_level_colors,
    default_text_level_run_properties, parse_layout, parse_master_level_bullets,
    parse_master_level_colors, parse_master_level_run_properties, parse_master_txstyle_color,
    DefaultTextLevels, EffectiveMaster, MasterStyleTier, ParsedLayout, ParsedMaster,
};
use crate::package::{parse_preflighted_pptx_xml, read_primary_slide_xml, read_zip_str, PptxZip};
use crate::rels::{
    attr_r, find_internal_rel_target_by_types, find_rel_target_by_type, parse_rels, resolve_path,
};
use crate::slide::{broken_slide, parse_slide};
use crate::smartart::build_smartart_drawings;
use crate::text::{LevelBullets, LevelColors};
use crate::theme::{
    apply_clr_map, apply_theme_override, load_theme_override, parse_clr_map_ovr, parse_theme_part,
    PptxTheme,
};
use crate::types::*;
use ooxml_common::json_measurement::{measure_json, serialize_json_with_limit};
use ooxml_common::markdown::MarkdownWriter;
use ooxml_common::package_session::PackageLimitReporter;
use ooxml_common::rels::relationship_part_path;
use ooxml_common::resource::HardResourceLimitKind;
use ooxml_common::retained_package::FormatPackage;
use ooxml_common::xml_node::{attr_i64, child};
use std::collections::HashMap;
use std::rc::Rc;

/// Parse a presentation from raw archive bytes. Thin wrapper that opens a fresh
/// owned [`PptxZip`] (copying `data`) and delegates to [`parse_presentation`].
/// Kept so the free `parse_pptx` / `pptx_to_markdown` WASM entry points and the
/// native `parse_pptx_native` path keep their `&[u8]` signature; the stateful
/// `PptxArchive` handle calls [`parse_presentation`] directly on its retained
/// archive to avoid re-opening it per call.
///
/// Input that is not a PresentationML package is rejected by
/// [`FormatPackage::open_package`].
pub(crate) fn parse_presentation_from_bytes(
    data: &[u8],
) -> Result<Presentation, Box<dyn std::error::Error>> {
    parse_presentation_from_bytes_with_limits(data, None, None, "parse").map_err(Into::into)
}

pub(crate) fn parse_presentation_from_bytes_with_limits(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
    operation: &str,
) -> Result<Presentation, String> {
    let mut zip = PptxZip::open_package(
        data.to_vec(),
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        None,
        None,
    )?;
    zip.run_operation(operation, |zip| {
        parse_presentation(zip).map_err(|e| e.to_string())
    })
}

/// Open one package operation and project slides sequentially. Only the shared
/// PresentationML bootstrap, one canonical `Slide`, and the bounded markdown
/// result coexist; no full `Presentation` is materialized on this path.
pub(crate) fn render_markdown_from_bytes_with_limits(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
) -> Result<String, String> {
    let mut zip = PptxZip::open_package(
        data.to_vec(),
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        None,
        None,
    )?;
    zip.run_operation("markdown", |zip| {
        let mut shared = bootstrap_presentation(zip).map_err(|error| error.to_string())?;
        render_markdown_from_shared(&mut shared, zip)
    })
}

pub(crate) fn render_markdown_from_shared(
    shared: &mut PresentationShared,
    zip: &mut PptxZip,
) -> Result<String, String> {
    let reporter = zip.operation()?.limit_reporter()?;
    let limit = reporter.limit(
        HardResourceLimitKind::PptxMarkdownBytes,
        pptx_internal_limits().markdown_bytes,
    );
    let mut output = MarkdownWriter::new(limit);
    let mut review_comments = output.sharing_budget();
    let mut has_comments = false;
    for index in 0..shared.slide_descriptors.len() {
        if index > 0 {
            output.push_str("\n---\n\n");
            reporter.observe_hard_limit(
                HardResourceLimitKind::PptxMarkdownBytes,
                None,
                limit,
                output.observed(),
            )?;
        }
        let produced =
            produce_slide_unit_with_journal(index, shared, zip, None, measure_slide_json)
                .map_err(|error| error.to_string())?;
        render_slide_md(&produced.slide, &mut output);
        render_review_comments_md(
            produced.slide.slide_number,
            &produced.slide.comments,
            &mut review_comments,
            &mut has_comments,
        );
        reporter.observe_hard_limit(
            HardResourceLimitKind::PptxMarkdownBytes,
            None,
            limit,
            output.observed(),
        )?;
    }
    let mut rendered = output.into_string();
    rendered.push_str(&review_comments.into_string());
    zip.assert_healthy()?;
    Ok(rendered)
}

fn parse_presentation(zip: &mut PptxZip) -> Result<Presentation, Box<dyn std::error::Error>> {
    let mut shared = bootstrap_presentation(zip)?;
    let mut slides = Vec::with_capacity(shared.slide_descriptors.len());
    for index in 0..shared.slide_descriptors.len() {
        slides.push(produce_slide_unit(index, &mut shared, zip)?);
    }
    shared.finish(slides)
}

#[cfg(test)]
pub(crate) fn serialize_slide_unit_with_limit(
    slide: &Slide,
    reporter: &PackageLimitReporter,
    limit: u64,
) -> Result<Vec<u8>, String> {
    serialize_json_with_limit(
        slide,
        Some(reporter),
        HardResourceLimitKind::PptxSlideJsonBytes,
        slide.part_name.as_deref(),
        limit,
        "slide JSON exceeds its hard ceiling",
    )
}

#[cfg(test)]
pub(crate) fn observe_primary_slide_xml(
    reporter: &PackageLimitReporter,
    part: &str,
    observed: u64,
    limit: u64,
) -> Result<(), String> {
    reporter.observe_hard_limit(
        HardResourceLimitKind::PptxSlideXmlBytes,
        Some(part),
        limit,
        observed,
    )
}

#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize)]
pub(crate) struct SlideDescriptor {
    pub(crate) index: usize,
    pub(crate) slide_id: Option<u32>,
    pub(crate) relationship_id: Option<String>,
}

#[derive(serde::Serialize)]
pub(crate) struct LayoutSource {
    xml: Option<String>,
    rels: HashMap<String, String>,
    smartart_drawings: HashMap<String, String>,
    dir: String,
    master_path: Option<String>,
    theme_override_xml: Option<String>,
}

/// Owned presentation-wide bootstrap state. XML trees are intentionally not
/// retained: shared package parts are stored as owned strings or parsed models
/// so individual slides can be produced in any order without self-references.
pub(crate) struct PresentationShared {
    pub(crate) slide_width: i64,
    pub(crate) slide_height: i64,
    pub(crate) slide_descriptors: Vec<SlideDescriptor>,
    pub(crate) pres_rels: HashMap<String, String>,
    pub(crate) embedded_fonts: Vec<PptxEmbeddedFontRef>,
    pub(crate) theme: PptxTheme,
    pub(crate) comment_authors: Option<HashMap<String, String>>,
    pub(crate) comment_authors_path: Option<String>,
    pub(crate) modern_comment_authors: Option<HashMap<String, String>>,
    pub(crate) modern_comment_authors_path: Option<String>,
    pub(crate) pres_master_path: Option<String>,
    /// The presentation `<p:defaultTextStyle>` as a standalone XML fragment
    /// (see `default_text_style_fragment`); every master bundle reads it.
    pub(crate) default_text_style: Option<String>,
    pub(crate) master_cache: HashMap<String, ParsedMaster>,
    pub(crate) no_master_bundle: Option<ParsedMaster>,
    pub(crate) layout_cache: HashMap<String, ParsedLayout>,
    pub(crate) layout_source_cache: HashMap<String, Rc<LayoutSource>>,
    pub(crate) cache_usage: SharedCacheUsage,
    materialized_slide_json_bytes: u64,
}

impl PresentationShared {
    pub(crate) fn finish(
        &self,
        slides: Vec<Slide>,
    ) -> Result<Presentation, Box<dyn std::error::Error>> {
        let default_text_color = self.theme.get("dk1").cloned();
        let major_font = self.theme.get("+mj-lt").cloned();
        let minor_font = self.theme.get("+mn-lt").cloned();
        let hlink_color = self.theme.get("hlink").cloned();
        let fol_hlink_color = self.theme.get("folHlink").cloned();
        Ok(Presentation {
            slide_width: self.slide_width,
            slide_height: self.slide_height,
            slides,
            default_text_color,
            major_font,
            minor_font,
            hlink_color,
            fol_hlink_color,
        })
    }
}

/// Copy `<p:defaultTextStyle>` (ECMA-376 §19.2.1.8) out of presentation.xml as
/// a standalone document so master bundles, which are built lazily after the
/// presentation DOM is dropped, can read it with the list-style readers. The
/// element's in-scope namespace declarations are re-declared on a wrapper.
pub(crate) fn default_text_style_fragment(
    pres_xml: &str,
    pres_root: roxmltree::Node<'_, '_>,
) -> Option<String> {
    let node = child(pres_root, "defaultTextStyle")?;
    let body = pres_xml.get(node.range())?;
    let mut out = String::from("<wrapper");
    for ns in node.namespaces() {
        match ns.name() {
            Some(prefix) => out.push_str(&format!(
                " xmlns:{prefix}=\"{}\"",
                escape_xml_attr(ns.uri())
            )),
            None => out.push_str(&format!(" xmlns=\"{}\"", escape_xml_attr(ns.uri()))),
        }
    }
    out.push('>');
    out.push_str(body);
    out.push_str("</wrapper>");
    Some(out)
}

fn escape_xml_attr(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('"', "&quot;")
        .replace('<', "&lt;")
}

pub(crate) fn bootstrap_presentation(
    zip: &mut PptxZip,
) -> Result<PresentationShared, Box<dyn std::error::Error>> {
    let _resource_scope = zip.operation()?.resource_scope()?;
    // --- presentation.xml ---
    let pres_xml = read_zip_str(zip, "ppt/presentation.xml")?;
    let pres_doc = parse_preflighted_pptx_xml(&pres_xml)?;
    let pres_root = pres_doc.root_element();

    let sld_sz = child(pres_root, "sldSz");
    // An extent that is not positive counts as absent: a slide needs an area.
    let extent = |name| {
        sld_sz
            .and_then(|n| attr_i64(&n, name))
            .filter(|extent| *extent > 0)
    };
    let slide_width = extent("cx").unwrap_or(9_144_000);
    let slide_height = extent("cy").unwrap_or(6_858_000);

    // Ordered slide relationship identities. Keep one slot per `p:sldId`
    // even when the required `r:id` is malformed or missing, so partial
    // degradation cannot shift slide indices or internal-jump targets.
    let reporter = zip.operation()?.limit_reporter()?;
    let bootstrap_limits = pptx_internal_limits();
    let mut slide_descriptors = Vec::new();
    if let Some(list) = child(pres_root, "sldIdLst") {
        for node in list
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "sldId")
        {
            let observed = u64::try_from(slide_descriptors.len())
                .unwrap_or(u64::MAX)
                .saturating_add(1);
            reporter.observe_hard_limit(
                HardResourceLimitKind::PptxBootstrapSlides,
                Some("ppt/presentation.xml"),
                HardResourceLimitKind::PptxBootstrapSlides.limit(bootstrap_limits.bootstrap_slides),
                observed,
            )?;
            let index = slide_descriptors.len();
            slide_descriptors.push(SlideDescriptor {
                index,
                slide_id: node.attribute("id").and_then(|id| id.parse().ok()),
                relationship_id: attr_r(&node, "id"),
            });
        }
    }

    // --- ppt/_rels/presentation.xml.rels ---
    let pres_rels_xml = read_zip_str(zip, "ppt/_rels/presentation.xml.rels")?;
    let pres_rels = parse_rels(&pres_rels_xml);
    let embedded_fonts = parse_embedded_font_refs(pres_root, &pres_rels_xml, zip);

    // --- Presentation-level theme colors ---
    // Used for the deck-wide defaults on `Presentation` (default text color,
    // major/minor fonts, hyperlink colors) and as the fallback theme for any
    // master that declares no /theme relationship of its own.
    let theme_path = find_rel_target_by_type(&pres_rels_xml, "/theme")
        .map(|target| resolve_path("ppt/presentation.xml", &target));
    let theme = theme_path
        .as_deref()
        .map(|path| parse_theme_part(path, zip))
        .unwrap_or_default();

    // --- Presentation-level fallback master ---
    // The first slide master referenced by the presentation. Used for slides
    // whose layout→master→theme chain can't be resolved (simple/old decks), so
    // their behavior is unchanged from before per-slide resolution existed.
    let pres_master_path: Option<String> = find_rel_target_by_type(&pres_rels_xml, "/slideMaster")
        .map(|t| resolve_path("ppt/presentation.xml", &t));
    let comment_authors_path = find_internal_rel_target_by_types(
        &pres_rels_xml,
        CLASSIC_COMMENT_AUTHOR_RELATIONSHIP_TYPES,
    )
    .map(|target| resolve_path("ppt/presentation.xml", &target));
    let modern_comment_authors_path =
        find_internal_rel_target_by_types(&pres_rels_xml, MODERN_COMMENT_AUTHOR_RELATIONSHIP_TYPES)
            .map(|target| resolve_path("ppt/presentation.xml", &target));
    let default_text_style = default_text_style_fragment(&pres_xml, pres_root);

    // This is a serialization-shaped projection of retained bootstrap state,
    // measured by a streaming writer without allocating a JSON buffer. It is a
    // deterministic safety proxy, not a claim about Rust allocator heap bytes.
    let bootstrap_projection = measure_json(&(
        slide_width,
        slide_height,
        &slide_descriptors,
        &pres_rels,
        &embedded_fonts,
        &theme,
        &pres_master_path,
        &comment_authors_path,
        &modern_comment_authors_path,
        &default_text_style,
    ))?
    .json_bytes;
    reporter.observe_hard_limit(
        HardResourceLimitKind::PptxBootstrapProjectionBytes,
        Some("ppt/presentation.xml"),
        HardResourceLimitKind::PptxBootstrapProjectionBytes
            .limit(bootstrap_limits.bootstrap_projection_bytes),
        bootstrap_projection,
    )?;

    // Shared dependencies are loaded on the first slide that actually needs
    // them. Bootstrap therefore retains only compact presentation metadata and
    // never eagerly materializes the fallback master/theme inheritance bundle.
    let master_cache: HashMap<String, ParsedMaster> = HashMap::new();
    let no_master_bundle: Option<ParsedMaster> = None;

    // Cache of the layout single-pass extraction (`ParsedLayout`) keyed by layout
    // ZIP path (D4), mirroring `master_cache`. Slides sharing a layout reuse its
    // resolved placeholders + layout background + showMasterSp instead of
    // re-parsing the layout XML four times per slide. Only NO-override slides
    // populate/read the cache: the entry is resolved against the master's baked
    // theme, and a slide's layout→master chain is 1:1 (a layout names exactly one
    // master), so every no-override slide on a given layout shares that theme. A
    // slide with a `<p:clrMapOvr>` builds a fresh `ParsedLayout` against its
    // override theme instead (kept out of the cache).
    let layout_cache: HashMap<String, ParsedLayout> = HashMap::new();

    // Raw layout sources are independently cached by part path. This prevents
    // slides sharing a layout from re-inflating its XML and relationships while
    // still letting clrMapOvr slides derive a fresh ParsedLayout from the same
    // owned source.
    let layout_source_cache: HashMap<String, Rc<LayoutSource>> = HashMap::new();
    zip.assert_healthy()?;
    Ok(PresentationShared {
        slide_width,
        slide_height,
        slide_descriptors,
        pres_rels,
        embedded_fonts,
        theme,
        comment_authors: None,
        comment_authors_path,
        modern_comment_authors: None,
        modern_comment_authors_path,
        pres_master_path,
        default_text_style,
        master_cache,
        no_master_bundle,
        layout_cache,
        layout_source_cache,
        cache_usage: SharedCacheUsage::default(),
        materialized_slide_json_bytes: 0,
    })
}

/// Per-slide owned input, dropped after one model unit is produced.
struct SlideRaw {
    index: usize,
    slide_path: String,
    slide_part: String,
    slide_xml: Result<String, String>,
    slide_rels_xml: String,
    slide_rels: HashMap<String, String>,
    smartart_drawings: HashMap<String, String>,
    layout_path: Option<String>,
    layout_source: Option<Rc<LayoutSource>>,
}

/// Produce exactly one slide model for an ordered presentation descriptor.
/// All public legacy parse paths drain this function in descriptor order.
pub(crate) fn produce_slide_unit(
    index: usize,
    shared: &mut PresentationShared,
    zip: &mut PptxZip,
) -> Result<Slide, Box<dyn std::error::Error>> {
    let produced = produce_slide_unit_with_journal(index, shared, zip, None, measure_slide_json)?;
    let projected = shared
        .materialized_slide_json_bytes
        .saturating_add(produced.output);
    let reporter = zip.operation()?.limit_reporter()?;
    reporter.observe_hard_limit(
        HardResourceLimitKind::PptxMaterializedSlideJsonBytes,
        produced.slide.part_name.as_deref(),
        reporter.limit(
            HardResourceLimitKind::PptxMaterializedSlideJsonBytes,
            pptx_internal_limits().materialized_slide_json_bytes,
        ),
        projected,
    )?;
    shared.materialized_slide_json_bytes = projected;
    Ok(produced.slide)
}

pub(crate) struct ProducedSlide<T> {
    slide: Slide,
    pub(crate) output: T,
}

fn measure_slide_json(slide: &Slide, reporter: &PackageLimitReporter) -> Result<u64, String> {
    let json_bytes = measure_json(slide)?.json_bytes;
    reporter.observe_hard_limit(
        HardResourceLimitKind::PptxSlideJsonBytes,
        slide.part_name.as_deref(),
        reporter.limit(
            HardResourceLimitKind::PptxSlideJsonBytes,
            pptx_slide_json_limit(),
        ),
        json_bytes,
    )?;
    Ok(json_bytes)
}

pub(crate) fn serialize_slide_json(
    slide: &Slide,
    reporter: &PackageLimitReporter,
) -> Result<Vec<u8>, String> {
    serialize_json_with_limit(
        slide,
        Some(reporter),
        HardResourceLimitKind::PptxSlideJsonBytes,
        slide.part_name.as_deref(),
        reporter.limit(
            HardResourceLimitKind::PptxSlideJsonBytes,
            pptx_slide_json_limit(),
        ),
        "slide JSON exceeds its hard ceiling",
    )
}

/// The one canonical slide producer. Cursor callers provide a mutation journal
/// so only cache entries inserted by the unacknowledged slide can be rolled
/// back; legacy drains pass `None` and pay no journaling overhead.
pub(crate) fn produce_slide_unit_with_journal<T>(
    index: usize,
    shared: &mut PresentationShared,
    zip: &mut PptxZip,
    mut journal: Option<&mut SlideCacheJournal>,
    finish_output: impl FnOnce(&Slide, &PackageLimitReporter) -> Result<T, String>,
) -> Result<ProducedSlide<T>, Box<dyn std::error::Error>> {
    let _resource_scope = zip.operation()?.resource_scope()?;
    let descriptor = shared
        .slide_descriptors
        .get(index)
        .ok_or_else(|| format!("slide index {index} is out of bounds"))?
        .clone();
    debug_assert_eq!(descriptor.index, index);
    let PresentationShared {
        pres_rels,
        theme,
        comment_authors,
        comment_authors_path,
        modern_comment_authors,
        modern_comment_authors_path,
        pres_master_path,
        default_text_style,
        master_cache,
        no_master_bundle,
        layout_cache,
        layout_source_cache,
        cache_usage,
        ..
    } = shared;
    let slide_id = descriptor.slide_id;
    let mut slide = 'produce: {
        let idx = index;
        let r_id = &descriptor.relationship_id;
        let Some(r_id) = r_id.as_deref() else {
            let part = format!("ppt/presentation.xml#sldId[{idx}]/@r:id");
            break 'produce broken_slide(idx, &part, "required slide relationship id is missing");
        };
        let rel_target = match pres_rels.get(r_id) {
            Some(t) => t.clone(),
            None => {
                let part = format!("ppt/presentation.xml#sldId[{idx}]/@r:id={r_id}");
                break 'produce broken_slide(idx, &part, "slide relationship target is missing");
            }
        };
        // Resolve via `resolve_path` (not `format!("ppt/{rel_target}")`) so a
        // package-root-absolute slide Target — e.g. `/ppt/slides/slide1.xml`
        // (leading slash, OPC / ECMA-376 Part 2 §9.3) — resolves correctly
        // instead of producing `ppt//ppt/slides/slide1.xml`. Relative targets
        // (the common `slides/slide1.xml`) are unaffected. Same fix class as
        // the chart-rel resolution above.
        let slide_path = resolve_path("ppt/presentation.xml", &rel_target);
        let slide_part = slide_path.clone();
        let rels_path = relationship_part_path(&slide_path);

        // RB7: a slide part that can't be read no longer aborts the whole deck.
        // Record the failure and let the build loop emit a placeholder for THIS
        // slide while the others parse normally.
        // This ceiling measures ONLY the primary slide-part XML bytes.
        // The bounded reader rejects limit+1 before UTF-8/DOM/model work; layout,
        // master, chart, notes, comments, and relationship inputs use the shared
        // dependency XML and DOM-complexity ceilings. Ordinary read/CRC/UTF-8
        // failures still become this slide's placeholder, while resource poison
        // returns immediately and cannot be downgraded.
        let slide_xml = match read_primary_slide_xml(zip, &slide_path) {
            Ok(xml) => Ok(xml),
            Err(error) => {
                zip.assert_healthy()?;
                Err(error)
            }
        };
        let slide_rels_xml = read_zip_str(zip, &rels_path).unwrap_or_default();
        let slide_rels = parse_rels(&slide_rels_xml);
        let smartart_drawings = build_smartart_drawings(&slide_rels_xml, &slide_part, zip);

        // Layout XML
        let layout_path = find_rel_target_by_type(&slide_rels_xml, "/slideLayout")
            .map(|target| resolve_path(&slide_path, &target));

        if let Some(path) = layout_path.as_deref() {
            if !layout_source_cache.contains_key(path) {
                let xml = read_zip_str(zip, path).ok();
                let dir = path.to_owned();
                // Needed both for images inside the layout and for the
                // layout→slideMaster chain (ECMA-376 §19.3.1.43).
                let rels_path = relationship_part_path(path);
                let rels_xml = read_zip_str(zip, &rels_path).unwrap_or_default();
                let rels = parse_rels(&rels_xml);
                let master_path = find_rel_target_by_type(&rels_xml, "/slideMaster")
                    .map(|target| resolve_path(path, &target));
                let theme_override_xml = load_theme_override(path, &rels_xml, zip);
                let smartart_drawings = build_smartart_drawings(&rels_xml, path, zip);
                let source = LayoutSource {
                    theme_override_xml,
                    xml,
                    rels,
                    smartart_drawings,
                    dir,
                    master_path,
                };
                let reporter = zip.operation()?.limit_reporter()?;
                observe_shared_cache_candidate(
                    &reporter,
                    Some(path),
                    &source,
                    cache_usage,
                    journal.as_deref_mut(),
                )?;
                layout_source_cache.insert(path.to_owned(), Rc::new(source));
                if let Some(journal) = journal.as_deref_mut() {
                    journal.inserted_layout_source_keys.push(path.to_owned());
                }
            }
        }
        let layout_source = layout_path
            .as_deref()
            .and_then(|path| layout_source_cache.get(path).cloned());

        let raw = SlideRaw {
            index: idx,
            slide_path,
            slide_part,
            slide_xml,
            slide_rels_xml,
            slide_rels,
            smartart_drawings,
            layout_path,
            layout_source,
        };

        let empty_layout_rels = HashMap::new();
        let (layout_xml, layout_rels, layout_smartart_drawings, layout_part, master_path) =
            match raw.layout_source.as_deref() {
                Some(source) => (
                    source.xml.as_deref(),
                    &source.rels,
                    &source.smartart_drawings,
                    source.dir.as_str(),
                    source.master_path.as_deref(),
                ),
                None => (
                    None,
                    &empty_layout_rels,
                    &empty_layout_rels,
                    "ppt/slideLayouts/slideLayout.xml",
                    None,
                ),
            };

        // RB7: a slide part that couldn't be READ (recorded above) degrades to a
        // placeholder now, before any master/layout resolution touches it.
        let slide_xml = match &raw.slide_xml {
            Ok(xml) => xml.as_str(),
            Err(detail) => {
                break 'produce broken_slide(raw.index, &raw.slide_path, detail);
            }
        };
        // Resolve this slide's ParsedMaster: build (and cache) one for the
        // slide's own master when the layout→master chain resolved; otherwise
        // use the presentation-level fallback bundle. Building is keyed by
        // master path so slides sharing a master don't recompute.
        let resolved_master_path = master_path
            .filter(|path| !path.is_empty())
            .or(pres_master_path.as_deref());
        let bundle: &ParsedMaster = match resolved_master_path {
            Some(master_path) => {
                if !master_cache.contains_key(master_path) {
                    let candidate = build_master_bundle(
                        master_path,
                        theme,
                        None,
                        default_text_style.as_deref(),
                        zip,
                    );
                    zip.assert_healthy()?;
                    let reporter = zip.operation()?.limit_reporter()?;
                    observe_shared_cache_candidate(
                        &reporter,
                        Some(master_path),
                        &candidate,
                        cache_usage,
                        journal.as_deref_mut(),
                    )?;
                    master_cache.insert(master_path.to_owned(), candidate);
                    if let Some(journal) = journal.as_deref_mut() {
                        journal.inserted_master_keys.push(master_path.to_owned());
                    }
                }
                &master_cache[master_path]
            }
            None => {
                if no_master_bundle.is_none() {
                    let candidate =
                        build_master_bundle("", theme, None, default_text_style.as_deref(), zip);
                    zip.assert_healthy()?;
                    let reporter = zip.operation()?.limit_reporter()?;
                    observe_shared_cache_candidate(
                        &reporter,
                        Some("ppt/presentation.xml#fallback-master"),
                        &candidate,
                        cache_usage,
                        journal.as_deref_mut(),
                    )?;
                    *no_master_bundle = Some(candidate);
                }
                no_master_bundle
                    .as_ref()
                    .expect("fallback master initialized above")
            }
        };

        // §14.2.8 / §20.1.6.12: layout schemes inherit the master;
        // slide schemes replace the layout's present schemes. Rebuild all
        // theme-dependent inheritance, including fonts and matrix recipes.
        // Keep this slide-owned bundle outside the shared master/layout caches.
        let slide_override = load_theme_override(&raw.slide_part, &raw.slide_rels_xml, zip);
        let layout_override = raw
            .layout_source
            .as_ref()
            .and_then(|source| source.theme_override_xml.as_deref());
        let override_bundle = if layout_override.is_some() || slide_override.is_some() {
            let mut effective_theme = bundle.theme.clone();
            if let Some(xml) = layout_override {
                apply_theme_override(&mut effective_theme, xml);
            }
            if let Some(xml) = slide_override.as_deref() {
                apply_theme_override(&mut effective_theme, xml);
            }
            Some(build_master_bundle(
                resolved_master_path.unwrap_or(""),
                theme,
                Some(&effective_theme),
                default_text_style.as_deref(),
                zip,
            ))
        } else {
            None
        };
        let bundle = override_bundle.as_ref().unwrap_or(bundle);

        // Per-slide color-mapping override (ECMA-376 §19.3.1.7 clrMapOvr).
        // Precedence: the slide's own `<a:overrideClrMapping>` wins; else the
        // layout's; else inherit the master (`None`). `<a:masterClrMapping/>`
        // and an absent `<p:clrMapOvr>` both yield `None` at their level, so a
        // slide that explicitly inherits still falls through to the layout's
        // override — matching the slide→layout→master mapping chain.
        //
        // Why `<a:masterClrMapping/>` means "inherit (the layout)", NOT "bypass the
        // layout and use the master directly": §20.1.6.6 says masterClrMapping uses
        // "the color mapping defined in the master", and §19.3.1.7 likewise "the
        // color scheme defined by the master is used". Read in isolation that sounds
        // like a slide-level bypass — but Annex L.3.2.5 ("Slide Layouts") defines a
        // layout's Color Map Override as one that "overrides the inherited color
        // mapping from the slide master but IS INHERITED BY ALL PRESENTATION SLIDES
        // that utilize this layout." So once a layout overrides the master mapping,
        // the layout's mapping *is* the effective parent mapping the slide inherits;
        // "the master's mapping" for a slide on that layout already means the layout-
        // overridden one. PowerPoint additionally serializes `<a:masterClrMapping/>`
        // on ordinary non-overriding slides, so reading it as a layout bypass would
        // break layout-override inheritance for the common case. Hence both
        // masterClrMapping and an absent clrMapOvr resolve to `None` here and fall
        // through to the layout's override (then the master).
        let clr_map_ovr: Option<HashMap<String, String>> =
            parse_clr_map_ovr(slide_xml).or_else(|| layout_xml.and_then(parse_clr_map_ovr));
        // When an override applies, recompute the master's THEME-DEPENDENT fields
        // against the slide's effective mapping. §20.1.6.8 says the override is
        // used "in place of" the master's mapping for the whole slide, so master-
        // INHERITED scheme colors (the master `<p:bg>`, master txStyles placeholder
        // colors, master bullet colors) must flip together with the slide's own
        // shapes — not just the slide's effective `theme`.
        //
        // The effective theme is the master-baked theme with the override re-applied.
        // This is correct because `bake_clr_map` left the raw scheme slots
        // (dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink) intact, so the override's slot
        // values resolve against the original palette (§20.1.6.8). The override
        // REPLACES the master's logical→slot mapping, not the master's already-baked
        // logical hexes (we re-apply over the raw slots).
        //
        // Documented limitation: if the master's clrMap non-identically remapped an
        // accent SLOT (e.g. accent1="accent2") AND an override targets that same
        // accent, the raw accent slot is still its own scheme value (bake only writes
        // logical keys), so the override resolves it from the intact scheme — correct.
        // The only unrecoverable case would be a master that *overwrote a raw slot key
        // itself*, which `bake_clr_map` never does.
        //
        // Built fully here (in `parse_presentation`, where `zip` is available — the
        // master `<p:bg>` may reference a blip) BEFORE `parse_slide`; `EffectiveMaster`
        // owns its data and holds no `zip` borrow, so the mutable borrow taken to
        // resolve `master_bg` ends before `parse_slide(zip)` is called.
        let effective_master: Option<EffectiveMaster> = clr_map_ovr.map(|ovr| {
            let mut theme = bundle.theme.clone();
            apply_clr_map(&mut theme, Some(&ovr));
            // Re-run the master's theme-dependent extractions (mirrors
            // build_master_bundle) against the effective override theme so master-
            // INHERITED scheme colors (the `<p:bg>` schemeClr, txStyles placeholder
            // colors, per-level bullet colors) flip with the override. Parse the
            // master XML ONCE here and share the root across all three re-resolutions
            // (previously each re-parsed the same string — 3 parses per override slide).
            let master_doc = bundle.master_xml.as_deref().and_then(|xml| {
                note_layout_master_parse();
                parse_preflighted_pptx_xml(xml).ok()
            });
            let master_root = master_doc.as_ref().map(|d| d.root_element());
            let master_bg: Option<Fill> = master_root.and_then(|root| {
                let c_sld = child(root, "cSld")?;
                let mut resolve = |rid: &str| -> Option<String> {
                    let target = bundle.master_rels.get(rid)?;
                    let path = resolve_path(&bundle.master_part, target);
                    // Existence check only — central-directory lookup, no inflate
                    // (former `read_zip_bytes` decompressed the entry to discard it).
                    zip.index_for_name(&path)?;
                    Some(path)
                };
                parse_background(c_sld, &theme, &mut resolve)
            });
            let master_color = master_root
                .map(|root| parse_master_txstyle_color(root, &theme))
                .unwrap_or_default();
            let master_level_colors = master_root
                .map(|root| parse_master_level_colors(root, &theme))
                .unwrap_or_default();
            let master_level_run_properties = master_root
                .map(|root| {
                    parse_master_level_run_properties(
                        root,
                        &theme,
                        &bundle.master_rels,
                        &bundle.master_part,
                    )
                })
                .unwrap_or_default();
            let master_level_bullets = master_root
                .map(|root| {
                    parse_master_level_bullets(
                        root,
                        &theme,
                        &bundle.master_rels,
                        &bundle.master_part,
                        zip,
                    )
                })
                .unwrap_or_default();
            let dts_doc = default_text_style
                .as_deref()
                .and_then(|xml| parse_preflighted_pptx_xml(xml).ok());
            let dts = dts_doc.as_ref().and_then(|doc| {
                doc.descendants()
                    .find(|n| n.is_element() && n.tag_name().name() == "defaultTextStyle")
            });
            let master_styles = master_root
                .map(|root| {
                    MasterStyleTier::parse(
                        root,
                        &theme,
                        &bundle.master_rels,
                        &bundle.master_part,
                        dts,
                        zip,
                    )
                })
                .unwrap_or_default();
            let default_text = DefaultTextLevels {
                colors: default_text_level_colors(dts, &theme),
                run_properties: default_text_level_run_properties(dts, &theme),
                bullets: default_text_level_bullets(dts, &theme),
                ..bundle.default_text.clone()
            };
            EffectiveMaster {
                theme,
                master_bg,
                master_color,
                master_level_colors,
                master_level_run_properties,
                master_level_bullets,
                master_styles,
                default_text,
            }
        });

        // Resolve this slide's `ParsedLayout` (placeholders + layout bg +
        // showMasterSp), parsing the layout XML once. Only the `theme` and the
        // master bullet colors that `parse_layout` consumes are theme-dependent;
        // a clrMapOvr slide passes the OVERRIDE-adjusted pair so its layout colors
        // flip with the override (mirrors the master theme-dependent recompute
        // above), everything else is the frozen bundle maps.
        let (layout_theme, layout_master_colors, layout_master_bullets): (
            &PptxTheme,
            &HashMap<String, LevelColors>,
            &HashMap<String, LevelBullets>,
        ) = match effective_master.as_ref() {
            Some(e) => (&e.theme, &e.master_level_colors, &e.master_level_bullets),
            None => (
                &bundle.theme,
                &bundle.master_level_colors,
                &bundle.master_level_bullets,
            ),
        };
        let layout_master_run_properties = effective_master
            .as_ref()
            .map(|e| &e.master_level_run_properties)
            .unwrap_or(&bundle.master_level_run_properties);
        let layout_master_styles = effective_master
            .as_ref()
            .map(|e| &e.master_styles)
            .unwrap_or(&bundle.master_styles);
        let layout_default_text = effective_master
            .as_ref()
            .map(|e| &e.default_text)
            .unwrap_or(&bundle.default_text);
        // Build a `ParsedLayout` from a layout XML string with the resolved
        // theme/bullets and this bundle's remaining (theme-independent) maps.
        let build_parsed_layout = |lx: &str, zip: &mut PptxZip| -> ParsedLayout {
            let mut layout = parse_layout(
                lx,
                &bundle.master_level_faces,
                layout_default_text,
                layout_master_styles,
                &bundle.master_level_font_sizes,
                layout_master_colors,
                layout_master_run_properties,
                &bundle.master_level_indents,
                &bundle.master_level_tabs,
                layout_master_bullets,
                &bundle.master_anchors,
                &bundle.master_body_pr,
                &bundle.master_transforms,
                &bundle.master_level_paragraphs,
                layout_theme,
                layout_part,
                layout_rels,
                zip,
            );
            layout.placeholders.master_geometry = bundle.master_geometry.clone();
            layout
        };

        // No-override slide WITH a layout path → cache by layout path (its entry
        // is resolved against the master-baked theme, which every no-override
        // slide on this layout shares). Otherwise build a fresh, uncached one
        // (override slide, or the rare no-layout-path case).
        let fresh_layout: Option<ParsedLayout> = match (
            effective_master.is_none() && override_bundle.is_none(),
            layout_xml,
            raw.layout_path.as_deref(),
        ) {
            (true, Some(lx), Some(lp)) => {
                if !layout_cache.contains_key(lp) {
                    let pl = build_parsed_layout(lx, zip);
                    zip.assert_healthy()?;
                    let reporter = zip.operation()?.limit_reporter()?;
                    observe_shared_cache_candidate(
                        &reporter,
                        Some(lp),
                        &pl,
                        cache_usage,
                        journal.as_deref_mut(),
                    )?;
                    layout_cache.insert(lp.to_owned(), pl);
                    if let Some(journal) = journal.as_deref_mut() {
                        journal.inserted_layout_keys.push(lp.to_owned());
                    }
                }
                None // borrowed from the cache below
            }
            (_, Some(lx), _) => Some(build_parsed_layout(lx, zip)),
            (_, None, _) => Some(ParsedLayout::without_layout(
                layout_default_text,
                layout_master_styles,
            )),
        };
        let parsed_layout: &ParsedLayout = match &fresh_layout {
            Some(pl) => pl,
            // Cached (no-override) path: `layout_path` is guaranteed present
            // because that is the only arm that leaves `fresh_layout` as `None`.
            // ast-grep-ignore: no-unwrap-in-parser-production
            None => &layout_cache[raw.layout_path.as_deref().unwrap()],
        };

        // RB7: a slide that reads but fails to PARSE (bad shape geometry, a
        // dependency it needs that can't be read, etc.) degrades to a placeholder
        // carrying the part-tagged error, so one broken slide never takes the
        // whole presentation down. Healthy slides are byte-for-byte unchanged.
        let had_comment_authors = comment_authors.is_some();
        let had_modern_comment_authors = modern_comment_authors.is_some();
        let slide = match parse_slide(
            slide_xml,
            &raw.slide_part,
            &raw.slide_rels_xml,
            parsed_layout,
            layout_xml,
            layout_rels,
            layout_part,
            layout_smartart_drawings,
            bundle,
            effective_master.as_ref(),
            raw.index,
            &raw.slide_rels,
            &raw.smartart_drawings,
            comment_authors,
            comment_authors_path.as_deref(),
            modern_comment_authors,
            modern_comment_authors_path.as_deref(),
            zip,
        ) {
            Ok(slide) => slide,
            Err(e) => broken_slide(raw.index, &raw.slide_path, &e.to_string()),
        };
        zip.assert_healthy()?;
        if !had_comment_authors {
            if let Some(authors) = comment_authors.as_ref() {
                let reporter = zip.operation()?.limit_reporter()?;
                observe_shared_cache_candidate(
                    &reporter,
                    comment_authors_path.as_deref(),
                    authors,
                    cache_usage,
                    journal.as_deref_mut(),
                )?;
            }
        }
        if !had_modern_comment_authors {
            if let Some(authors) = modern_comment_authors.as_ref() {
                let reporter = zip.operation()?.limit_reporter()?;
                observe_shared_cache_candidate(
                    &reporter,
                    modern_comment_authors_path.as_deref(),
                    authors,
                    cache_usage,
                    journal,
                )?;
            }
        }
        // Stamp the resolved slide part path (e.g. `ppt/slides/slide3.xml`) so
        // the TS side can map an internal hyperlink slide jump to this index.
        // The build loop owns `raw.slide_path`; keying by it here (rather than
        // threading it through `parse_slide`) keeps that function's signature
        // untouched. `broken_slide` already set it, so re-stamping is a no-op there.
        let mut slide = slide;
        slide.part_name = Some(raw.slide_path.clone());
        break 'produce slide;
    };

    slide.slide_id = slide_id;

    // Package-wide resource poison always outranks the compatibility
    // placeholder paths above. Check immediately before emitting the unit so a
    // failed `.ok()` / `unwrap_or_default()` read can never become a Slide.
    zip.assert_healthy()?;
    let reporter = zip.operation()?.limit_reporter()?;
    let output = finish_output(&slide, &reporter)?;
    Ok(ProducedSlide { slide, output })
}
