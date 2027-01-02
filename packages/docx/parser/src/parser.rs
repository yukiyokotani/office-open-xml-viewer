use ooxml_common::blip::{
    blip_embed_rid, mime_from_ext, parse_blip_duotone, parse_blip_effects, parse_src_rect,
    svg_blip_rid, BlipEffect, Duotone,
};
use ooxml_common::depth::{parse_guarded, DepthGuard};
use ooxml_common::drawing::{parse_xsd_bool, DrawingGroupSpec, DrawingGroupTransform, DrawingRect};
use ooxml_common::fill::{parse_fill_rect, parse_tile};
use ooxml_common::ns::{attr_ns, is_w_ns, is_wp_ns, math, relationships, wordprocessingml};
use ooxml_common::package_session::PackageEntryStream;
use ooxml_common::rels::{
    parse_raw_targets as parse_rels, parse_rels as parse_opc_rels, relationship_part_path,
    resolve_part_name, RelTarget, TargetMode,
};
use ooxml_common::resource::OoxmlFormat;
use ooxml_common::retained_package::{
    read_zip_bytes, read_zip_string, FormatPackage, RetainedPackage,
};
use ooxml_common::vml::parse_vml_fraction;
use ooxml_common::xml_node::child as vml_direct_child;
use ooxml_common::xml_node::{attr_flag, parse_st_on_off as parse_on_off};
// Production parses go through `ooxml_common::depth::parse_guarded` (depth-guarded
// before retaining a DOM). The `XmlDoc` alias survives only for
// the in-module unit tests, which parse trusted, hand-written fixtures directly.
use crate::chartex_choice::{self, Verdict, CHARTEX_NS, CHARTEX_REL};
#[cfg(test)]
use roxmltree::Document as XmlDoc;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::io::BufReader;
use std::rc::Rc;
use std::sync::Arc;

use crate::break_line_source::BreakLineSource;
use crate::chart_compatibility::apply_word_classic_chart_space_frame;
use crate::document_projector::{DocumentBodyPlan, DocumentBodyProjector};
use crate::final_view::{source_element, BlockElements, BodyBlocks, RevisionView};
use crate::move_ranges::{is_paired_move, with_paired_moves, MoveRanges, PairedMoves};
use crate::numbering::{
    validate_level_definitions, validate_paragraph_ilvls, LevelDef, NumberingMap, ResolvedLabel,
    WORD_ILVL_ERROR_PREFIX,
};
use crate::ref_bookmark_flow::{
    apply_matching_leading_break, LeadingBreakCollector, RefInstructionCollector,
};
use crate::styles::{
    apply_direct_para, apply_indents, apply_para, apply_run, merge_cond_layers, merge_raw_borders,
    merge_tab_stops, merge_table_margin_layer, parse_para_fmt, parse_run_fmt, CondFmt, EdgeBorder,
    ParaFmt, RawTblBorders, RunFmt, StyleMap, UNDECLARED_FONT,
};
use crate::types::*;
use crate::xml_util::*;
use docx_model::origins::{FinalViewPlaces, OriginIndex, ParagraphOrigin, RunOrigin, SourcePart};
use docx_model::paragraph_breaks::{
    remove_rendered_page_hints, split_para_on_page_breaks, ParaPiece,
};
pub(crate) use docx_model::StreamedDocumentUnit;

#[cfg(test)]
#[path = "parser/fail_closed_tests.rs"]
mod fail_closed_tests;
#[cfg(test)]
#[path = "parser/relationship_target_tests.rs"]
mod relationship_target_tests;
#[cfg(test)]
#[path = "parser/word_ilvl_integration_tests.rs"]
mod word_ilvl_integration_tests;

mod anchors;
mod body_cursor;
mod charts;
mod diagnostics;
mod drawing;
mod drawing_color;
mod drawing_group;
mod drawing_paint;
mod fields;
mod font_table;
mod notes;
mod numbering_marker;
mod omml;
mod page_background;
mod page_breaks;
mod paragraph;
mod paragraph_content;
mod paragraph_indents;
mod parts;
mod picture;
mod review;
mod run;
mod run_typography;
mod sections;
mod settings;
mod shape;
mod shape_text;
mod story;
mod table_sequences;
mod tables;
mod theme;
mod vml_anchor;
mod vml_fill;
#[path = "parser/vml_geometry.rs"]
mod vml_geometry;
#[path = "parser/vml_group.rs"]
mod vml_group;
mod vml_image;
mod vml_picture;
mod vml_shape;
mod vml_shape_type;
mod vml_style;
mod vml_text_style;

use anchors::*;
use body_cursor::*;
use charts::*;
use diagnostics::*;
use drawing::*;
use drawing_color::*;
use drawing_group::*;
use drawing_paint::*;
use fields::*;
use font_table::*;
use notes::*;
use numbering_marker::*;
use omml::*;
use page_breaks::*;
use paragraph::*;
use paragraph_content::*;
use paragraph_indents::*;
use parts::*;
use picture::*;
use review::*;
use run::*;
use run_typography::*;
use sections::*;
use settings::*;
use shape::*;
use shape_text::*;
use story::*;
use table_sequences::*;
use tables::*;
use theme::*;
use vml_anchor::*;
use vml_picture::*;
use vml_shape::*;
use vml_shape_type::*;
use vml_style::*;

#[cfg(test)]
pub(crate) use body_cursor::parse_streamed;
pub(crate) use body_cursor::{parse_streamed_compatible, DocxViewsCursor, StreamedUnit};
pub(crate) use drawing::{docx_understands_drawing_ns, story_bounded_descendants};
pub(crate) use review::W15_NS;

const DEFAULT_FONT_SIZE: f64 = 10.0; // pt fallback

/// DOCX-local adapter over one owned, validated package session. Every public
/// call owns one explicit operation. Focused parser tests lazily receive a
/// compatibility operation while using the same bounded decoder path.
pub(crate) struct Zip {
    package: RetainedPackage,
}

impl Zip {
    #[cfg(test)]
    pub(crate) fn new(source: std::io::Cursor<Vec<u8>>) -> Result<Self, String> {
        open_zip(source.into_inner())
    }
}

impl FormatPackage for Zip {
    const FORMAT: OoxmlFormat = OoxmlFormat::Docx;
    #[cfg(test)]
    const COMPATIBILITY_OPERATION: Option<&'static str> = Some("docx-parser-compat");
    #[cfg(not(test))]
    const COMPATIBILITY_OPERATION: Option<&'static str> = None;

    fn from_retained(package: RetainedPackage) -> Self {
        Self { package }
    }

    fn retained(&self) -> &RetainedPackage {
        &self.package
    }

    fn retained_mut(&mut self) -> &mut RetainedPackage {
        &mut self.package
    }
}

fn open_document_body_blocks(
    zip: &mut Zip,
    environment: &DocumentParseEnvironment,
) -> Result<BodyBlocks<BufReader<PackageEntryStream>>, String> {
    let operation = zip.operation()?;
    let reporter = operation.limit_reporter()?;
    let stream = operation.open_entry(DOCUMENT_PART)?;
    Ok(BodyBlocks::new(
        DocumentBodyProjector::new(
            BufReader::new(stream),
            Some(reporter),
            Rc::clone(&environment.renderable_chartex_rids),
        ),
        &environment.revision_view,
    ))
}

/// Open a docx ZIP container without OPC admission.
#[cfg(test)]
pub(crate) fn open_zip(data: Vec<u8>) -> Result<Zip, String> {
    Zip::open_container(data, None, None)
}

/// Test fixtures build packages through the public admission boundary, so each
/// synthetic ZIP must carry the OPC Media Types stream.
#[cfg(test)]
pub(crate) fn write_test_content_types<W: std::io::Write + std::io::Seek>(
    writer: &mut zip::ZipWriter<W>,
) {
    use std::io::Write;
    writer
        .start_file(
            ooxml_common::opc::CONTENT_TYPES_ITEM,
            zip::write::SimpleFileOptions::default(),
        )
        .expect("test fixture writes to an in-memory ZIP");
    writer
        .write_all(
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#,
        )
        .expect("test fixture writes to an in-memory ZIP");
}

/// Parse a docx from raw archive bytes. Thin wrapper that opens a fresh
/// [`Zip`] (owning a copy of `data`) and delegates to [`parse`]. Kept so the
/// free `parse_docx` WASM entry point and the native `parse_docx_native` path
/// keep their `&[u8]` signature; the stateful `DocxArchive` handle calls
/// [`parse`] directly on its retained archive to avoid re-opening it per call.
///
/// Input that is not a WordprocessingML package is rejected by
/// [`FormatPackage::open_package`].
#[cfg(any(test, not(target_arch = "wasm32")))]
pub fn parse_from_bytes(data: &[u8]) -> Result<Document, String> {
    parse_from_bytes_with_limits(data, None, None, "parse")
}

#[cfg(any(test, not(target_arch = "wasm32")))]
pub(crate) fn parse_from_bytes_with_limits(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
    operation: &str,
) -> Result<Document, String> {
    let mut zip = Zip::open_package(
        data.to_vec(),
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        None,
        None,
    )?;
    zip.run_operation(operation, parse)
}

pub(crate) fn parse_from_bytes_streamed_with_limits(
    data: &[u8],
    max_archive_entry_bytes: Option<u64>,
    max_total_inflated_bytes: Option<u64>,
    operation: &str,
) -> Result<Document, String> {
    let mut zip = Zip::open_package(
        data.to_vec(),
        max_archive_entry_bytes,
        max_total_inflated_bytes,
        None,
        None,
    )?;
    zip.run_operation(operation, parse_streamed_compatible)
}

struct DocumentParseEnvironment {
    doc_id: Option<String>,
    style_references: Vec<String>,
    rels_xml: String,
    rel_map: HashMap<String, String>,
    /// `word/_rels/document.xml.rels` with TargetMode retained, for resolving
    /// the parts the main document part references.
    relationships: BTreeMap<String, RelTarget>,
    style_map: StyleMap,
    num_map: NumberingMap,
    theme: ThemeColors,
    media_map: HashMap<String, String>,
    chart_map: ChartMap,
    renderable_chartex_rids: Rc<HashSet<String>>,
    document_settings: Option<crate::types::DocumentSettings>,
    page_layout_settings: Option<crate::types::PageLayoutSettingsWire>,
    note_layout_settings: Option<crate::types::NoteLayoutSettingsWire>,
    special_note_references: SpecialNoteReferences,
    even_and_odd_headers: bool,
    /// ECMA-376 §17.15.1.26 `w:displayBackgroundShape` (CT_OnOff; absent is
    /// off): whether the §17.2.1 document background is shown.
    display_background_shape: bool,
    /// §17.15.1.20 theme colour mapping for WordprocessingML colour references.
    color_scheme_mapping: page_background::ColorSchemeMapping,
    /// The acquired §17.2.1 background, set by the document-part pass.
    page_background: Option<PageBackgroundWire>,
    word_ilvl_error: Option<String>,
    /// The view of tracked changes this parse builds (`final_view`).
    revision_view: Rc<RevisionView>,
}

/// Every referenced story uses the same paragraph number parser. Validate its
/// selected MC content before any story loader can turn a bad lexical value
/// into the level-0 fallback. A textbox is nested inside one of those parts.
///
/// The same read tells whether a header or footer has a STYLEREF field
/// (`style_references`).
fn validate_referenced_story_ilvls(
    zip: &mut Zip,
    rels_xml: &str,
    names_styles: &mut bool,
) -> Option<String> {
    let mut visited = HashSet::new();
    let mut error = None;
    for rel in parse_opc_rels(rels_xml).into_values() {
        if rel.mode != TargetMode::Internal
            || !rel
                .relationship_type
                .as_deref()
                .is_some_and(is_story_relationship_type)
        {
            continue;
        }
        let Some(path) = rel.resolve_part(DOCUMENT_PART) else {
            continue;
        };
        if !visited.insert(path.clone()) {
            continue;
        }
        let Ok(xml) = read_zip_string(zip, &path) else {
            continue;
        };
        *names_styles |= rel
            .relationship_type
            .as_deref()
            .is_some_and(|kind| kind.ends_with("/header") || kind.ends_with("/footer"))
            && crate::style_references::in_story(&xml);
        if error.is_some() || !xml.contains("ilvl") {
            continue;
        }
        error = parse_guarded(&xml)
            .ok()
            .and_then(|document| validate_paragraph_ilvls(document.root_element()).err());
    }
    error
}

/// Load document-wide package dependencies once. Both the compatibility
/// materializer and the bounded body cursor consume this exact environment, so
/// styles, numbering, theme, relationships, and settings cannot drift between
/// the two acquisition paths.
fn load_document_parse_environment(zip: &mut Zip) -> DocumentParseEnvironment {
    let rels_xml = read_zip_string(zip, "word/_rels/document.xml.rels").unwrap_or_default();
    let rel_map = parse_rels(&rels_xml);
    let relationships = parse_opc_rels(&rels_xml);

    // Styles are referenced from the document relationships (Target may be
    // "styles.xml" or "styles2.xml"). Fall back to "word/styles.xml" for old files.
    let styles_path =
        find_rel_part(&rels_xml, "styles").unwrap_or_else(|| Some("word/styles.xml".to_string()));
    let styles_xml = read_part_string(zip, styles_path.as_deref()).unwrap_or_default();
    let mut names_styles = false;
    let story_error = validate_referenced_story_ilvls(zip, &rels_xml, &mut names_styles);
    let mut style_references = Vec::new();
    let mut word_ilvl_error = parse_guarded(&styles_xml).ok().and_then(|document| {
        if names_styles {
            style_references = crate::style_references::styles(document.root_element());
        }
        validate_paragraph_ilvls(document.root_element()).err()
    });
    let mut style_map = StyleMap::parse_part(
        &styles_xml,
        styles_path.as_deref().unwrap_or("word/styles.xml"),
    );

    let numbering_path = find_rel_part(&rels_xml, "numbering")
        .unwrap_or_else(|| Some("word/numbering.xml".to_string()));
    // The numbering part has its OWN relationships (Part 2 §6.5.2.3), needed to
    // resolve `<w:numPicBullet>` image r:ids (§17.9.26). Resolve them the same
    // way headers/footers do their per-part media, so a non-default numbering
    // target (e.g. "numbering2.xml") still finds its sibling rels.
    let numbering_media_map = numbering_path
        .as_deref()
        .map(|path| load_part_media_map(zip, path))
        .unwrap_or_default();
    let numbering_xml = read_part_string(zip, numbering_path.as_deref()).unwrap_or_default();
    if word_ilvl_error.is_none() {
        word_ilvl_error = parse_guarded(&numbering_xml).ok().and_then(|document| {
            validate_level_definitions(document.root_element())
                .and_then(|()| validate_paragraph_ilvls(document.root_element()))
                .err()
        });
    }
    word_ilvl_error = word_ilvl_error.or(story_error);
    let mut num_map = NumberingMap::parse(&numbering_xml, &numbering_media_map);
    style_map.referenced = !style_references.is_empty();
    num_map.records_references = style_map.referenced;
    // Picture bullets are sized from their picture's natural size
    // (`picture_bullet`); read each distinct media part once.
    let mut natural_sizes: HashMap<String, Option<(f64, f64)>> = HashMap::new();
    num_map.resolve_picture_bullet_natural_sizes(|path| {
        *natural_sizes.entry(path.to_string()).or_insert_with(|| {
            read_zip_bytes(zip, path)
                .ok()
                .and_then(|bytes| crate::picture_bullet::natural_size_pt(&bytes))
        })
    });
    // §17.9.23 — fold each `<w:lvl><w:pStyle>` backlink into its style's
    // numbering level, now that both parts exist (see the method doc).
    style_map.resolve_numbering_level_backlinks(&num_map);

    // Theme is referenced by a relationship with Type ending in "/theme" — resolve
    // it against the main part and parse the clrScheme.
    let theme_relationship = find_rel_part(&rels_xml, "theme");
    let mut theme = match &theme_relationship {
        Some(path) => read_part_string(zip, path.as_deref())
            .map(|xml| ThemeColors::parse(&xml))
            .unwrap_or_else(|_| ThemeColors {
                format_scheme_present: true,
                ..ThemeColors::default()
            }),
        None => ThemeColors::default(),
    };
    if let Some(Some(theme_path)) = theme_relationship.as_ref() {
        let rels_path = relationship_part_path(theme_path);
        if let Ok(theme_rels_xml) = read_zip_string(zip, &rels_path) {
            theme.chart_images.insert_part_relationships(
                ooxml_common::chart::ChartImageSource::Theme,
                theme_path,
                &theme_rels_xml,
            );
        }
    }

    // §17.15.1.88 w:themeFontLang — when the theme leaves a cs typeface empty,
    // the settings' bidi language decides the actual complex-script face.
    let settings_path = find_rel_part(&rels_xml, "settings")
        .unwrap_or_else(|| Some("word/settings.xml".to_string()));
    let mut doc_id = None;
    let mut document_settings: Option<crate::types::DocumentSettings> = None;
    let mut page_layout_settings: Option<crate::types::PageLayoutSettingsWire> = None;
    let mut note_layout_settings: Option<crate::types::NoteLayoutSettingsWire> = None;
    let mut special_note_references = SpecialNoteReferences::default();
    // §17.10.1 even/odd headers is a settings.xml flag (not a sectPr property), so
    // capture it here and stamp it onto the section below.
    let mut even_and_odd_headers = false;
    let mut display_background_shape = false;
    let mut color_scheme_mapping = page_background::ColorSchemeMapping::default();
    if let Ok(settings_xml) = read_part_string(zip, settings_path.as_deref()) {
        if let Some(langs) = parse_theme_font_langs(&settings_xml) {
            theme.apply_theme_font_langs(&langs);
        }
        document_settings = parse_document_settings(&settings_xml);
        page_layout_settings = parse_page_layout_settings(&settings_xml);
        (note_layout_settings, special_note_references) = parse_note_layout_settings(&settings_xml);
        even_and_odd_headers = parse_even_and_odd_headers(&settings_xml);
        if let Ok(settings) = parse_guarded(&settings_xml) {
            let root = settings.root_element();
            doc_id = parse_doc_id(root);
            display_background_shape = bool_prop(root, "displayBackgroundShape").unwrap_or(false);
            color_scheme_mapping = page_background::ColorSchemeMapping::parse(root);
            style_map.math_settings = crate::math::MathSettings::read(root);
            style_map.keeps_space_of_same_style_in_tables =
                keeps_space_of_same_style_in_tables(root, document_settings.as_ref());
        }
    }

    style_map.zero_frame_y_is_inline = document_settings
        .as_ref()
        .and_then(|settings| settings.compatibility_mode)
        .is_none_or(|mode| mode < 15);

    // §17.7.2 docDefaults East Asian language: it selects the kinsoku tables
    // the renderer applies (§17.3.1.16 names the language's default sets).
    if let Some(language) = style_map.doc_default_east_asia_language() {
        document_settings
            .get_or_insert_with(Default::default)
            .east_asia_language = Some(language.to_string());
    }

    // ECMA-376 §17.7.2 — record the document default run fonts on the theme so
    // text-box paragraphs (extract_simple_paragraph_text) can inherit them when a
    // run sets no explicit ascii/eastAsia typeface, exactly like body runs do via
    // their base_run. `resolve_para(None, None)` is the docDefaults + default
    // paragraph style ("Normal") chain — the same baseline the body resolves.
    {
        let (_def_para, def_run) = style_map.resolve_para(None, None);
        theme.set_default_run_fonts(def_run.font_family_ascii, def_run.font_family_east_asia);
    }
    let theme = theme;

    let media_map = load_media_map(zip, &relationships, DOCUMENT_PART);

    // ECMA-376 §21.2 — pre-resolve every chart part referenced from the document
    // relationships into the shared `ChartModel`, keyed by the SAME rId a
    // `<c:chart r:id>` in a `<w:drawing>` uses. Mirrors `load_media_map`: the
    // model is resolved here (needs `zip` + the theme, neither of which is
    // threaded through the run walk) and looked up by rId during drawing parse.
    let chart_map = load_chart_map(zip, &relationships, DOCUMENT_PART, &theme);

    DocumentParseEnvironment {
        doc_id,
        rels_xml,
        rel_map,
        relationships,
        style_map,
        num_map,
        theme,
        media_map,
        renderable_chartex_rids: Rc::clone(&chart_map.renderable_chartex_rids),
        chart_map,
        document_settings,
        page_layout_settings,
        note_layout_settings,
        special_note_references,
        even_and_odd_headers,
        display_background_shape,
        color_scheme_mapping,
        page_background: None,
        style_references,
        word_ilvl_error,
        revision_view: Rc::new(RevisionView::markup()),
    }
}

impl DocumentParseEnvironment {
    /// Acquire the §17.2.1 document background from its element. Runs once,
    /// after settings, theme and document relationships are loaded.
    fn acquire_page_background(
        &mut self,
        node: roxmltree::Node,
        diagnostics: &mut Vec<ParseDiagnostic>,
    ) {
        self.page_background = page_background::parse_page_background(
            node,
            self.display_background_shape,
            page_background::PageBackgroundContext {
                mapping: &self.color_scheme_mapping,
                theme: &self.theme,
                style_map: &self.style_map,
                num_map: &mut self.num_map,
                media_map: &self.media_map,
                chart_map: &self.chart_map,
                rel_map: &self.rel_map,
            },
            diagnostics,
        );
    }
}

pub fn parse(zip: &mut Zip) -> Result<Document, String> {
    parse_markup_view(zip).map(|(document, _)| document)
}

/// The document as shown without tracked changes, for a text projection.
pub(crate) fn parse_final_view(zip: &mut Zip) -> Result<Document, String> {
    let (markup, needs_final_view) = parse_markup_view(zip)?;
    if !needs_final_view {
        return Ok(markup);
    }
    let failed = |failure: DocumentCursorFailure| failure.error;
    let mut cursor =
        DocxBodyCursor::start_final_view(zip, SourceBlocks::default()).map_err(failed)?;
    drain_cursor(zip, &mut cursor).map_err(failed)
}

/// The markup view, and whether the final view is a model of its own.
fn parse_markup_view(zip: &mut Zip) -> Result<(Document, bool), String> {
    let mut environment = load_document_parse_environment(zip);
    if let Some(error) = environment.word_ilvl_error.take() {
        return Err(error);
    }
    let rel_map = &environment.rel_map;
    let relationships = &environment.relationships;
    let style_map = &environment.style_map;
    let num_map = &mut environment.num_map;
    let theme = &environment.theme;
    let media_map = &environment.media_map;
    let chart_map = &environment.chart_map;
    let even_and_odd_headers = environment.even_and_odd_headers;

    // RB7 partial degradation: `word/document.xml` is the body part. When it
    // can't be read (missing / zip error) or parsed (malformed / a `<w:body>`
    // that isn't there), don't fail the whole `parse()` with an opaque error —
    // return a Document that still "opens" as a placeholder (empty body, the
    // theme-derived fonts we can compute without the body) carrying a part-tagged
    // `parse_error`, so the viewer shows a visible "this document is corrupt"
    // page instead of nothing. A healthy document.xml takes the normal path and
    // is byte-for-byte unchanged (`parse_error` stays `None`).
    let doc_xml = match read_zip_string(zip, "word/document.xml") {
        Ok(xml) => xml,
        Err(e) => {
            return Ok((
                degraded_document(theme, format!("word/document.xml: {e}")),
                false,
            ))
        }
    };
    // Bound lexical nesting before the recursive DOM parser. A crossing latches
    // a resource failure even for malformed XML; only in-budget content errors
    // follow the established degradation path.
    let xml_doc = match parse_guarded(&doc_xml) {
        Ok(doc) => doc,
        Err(e) => {
            return Ok((
                degraded_document(theme, format!("word/document.xml: {e}")),
                false,
            ))
        }
    };
    validate_paragraph_ilvls(xml_doc.root_element())?;
    let revision_view = Rc::clone(&environment.revision_view);
    revision_view.observe_block(
        BlockElements::of(doc_xml.as_bytes()),
        xml_doc.root_element(),
    );
    // ECMA-376 Part 3 §9.1 requires a MustUnderstand mismatch to be signaled
    // but does not mandate the mechanism. Library policy, not an Office
    // observation: a mismatch on the processed MCE path means the part cannot
    // be read as authored, so it is a parse failure of that part, listed in
    // `partFailures`. This is the one rule for every such mismatch: the
    // streamed body projector (the production path) fails `word/document.xml`
    // for any namespace, and the XLSX worksheet projector fails its sheet the
    // same way. It is not an omission warning: the renderable ChartEx set comes
    // from the package, never from a caller's chart-module opt-out. Native and
    // streamed parsing agree here rather than substituting a picture or
    // dropping the run. `run_operation` still lets a poisoned resource session
    // win.
    if let Err(error) = chartex_choice::validate_selected_chartex_must_understand(
        xml_doc.root_element(),
        &chart_map.renderable_chartex_rids,
    ) {
        return Ok((
            degraded_document(theme, format!("word/document.xml: {error}")),
            false,
        ));
    }

    let body_node = match xml_doc
        .root_element()
        .descendants()
        .find(|n| n.tag_name().name() == "body")
    {
        Some(n) => n,
        None => {
            return Ok((
                degraded_document(theme, "word/document.xml: no <w:body> element".to_string()),
                false,
            ))
        }
    };

    let sect_pr = body_node
        .children()
        .rfind(|n| n.is_element())
        .filter(|n| n.tag_name().name() == "sectPr");

    let (mut section, _body_refs) = parse_section(sect_pr, rel_map);
    // §17.10.1 — the even/odd-headers toggle lives in settings.xml,
    // not the sectPr; apply the document-wide flag captured above.
    section.even_and_odd_headers = even_and_odd_headers;

    // ECMA-376 §17.10.1 — header/footer references inherit across sections, but
    // each section keeps its OWN effective set (a "first" footer declared on the
    // title section must not be overwritten by a later section's "first" footer).
    // Resolve every section's inherited reference snapshot in document order, then
    // load each from the package. The body-level (last) sectPr's snapshot drives
    // `Document.headers/footers`; every non-final section's snapshot is stamped on
    // its `SectionBreak` marker (in `parse_body_elements`) so the renderer can pick
    // the active section's header/footer per page. (The previous single global
    // accumulation collapsed all sections into one set, dropping section 0's
    // first-page footer — e.g. sample-13's "DOI: …" line — and its titlePg flag.)
    let section_snapshots = resolve_section_refs(body_node, rel_map);
    let body_level_sect_id = sect_pr.map(|n| n.id());

    // Load each section's snapshot into a per-node resolved set. The body-level
    // sectPr's resolved set is held out for Document.headers/footers.
    let mut section_hf: HashMap<roxmltree::NodeId, ResolvedSectionHf> = HashMap::new();
    let mut body_headers = HeadersFooters::default();
    let mut body_footers = HeadersFooters::default();
    let mut story_diagnostics = Vec::new();
    let mut parsed_parts = HeaderFooterParts::default();
    for (node_id, refs, title_page) in &section_snapshots {
        let delta = section_character_grid_delta_pt(body_node.document().get_node(*node_id));
        let (headers, footers) = with_character_grid_delta(delta, || {
            let headers = load_header_footer_set(
                zip,
                relationships,
                &environment.revision_view,
                &refs.headers,
                "hdr",
                style_map,
                num_map,
                theme,
                &mut parsed_parts,
                &mut story_diagnostics,
            );
            let footers = load_header_footer_set(
                zip,
                relationships,
                &environment.revision_view,
                &refs.footers,
                "ftr",
                style_map,
                num_map,
                theme,
                &mut parsed_parts,
                &mut story_diagnostics,
            );
            (headers, footers)
        });
        if Some(*node_id) == body_level_sect_id {
            body_headers = headers;
            body_footers = footers;
        } else {
            section_hf.insert(
                *node_id,
                ResolvedSectionHf {
                    headers,
                    footers,
                    title_page: *title_page,
                },
            );
        }
    }

    // The sectPr of every body section, in body order (one scan for the
    // character grids below and the note numbering after the body).
    let body_section_properties: Vec<_> = body_children_with_cover_breaks(body_node)
        .into_iter()
        .filter_map(|(block, _)| body_block_section_properties(block))
        .collect();
    let section_character_deltas = body_section_properties
        .iter()
        .map(|sect_pr| section_character_grid_delta_pt(Some(*sect_pr)))
        .collect();
    let (body, diagnostics) = parse_body_elements_with_diagnostics(
        body_node,
        style_map,
        num_map,
        media_map,
        chart_map,
        rel_map,
        theme,
        &section_hf,
        StoryFlow::MainBody {
            split_pg_break_and_para_mark: environment
                .document_settings
                .as_ref()
                .and_then(|settings| settings.split_pg_break_and_para_mark)
                == Some(true),
            lone_break_split_mark: lone_break_split_mark(environment.document_settings.as_ref()),
            white_paper: page_background_is_white_paper(
                environment.display_background_shape,
                xml_doc.root_element().children().find(|node| {
                    is_w_ns(node.tag_name().namespace()) && node.tag_name().name() == "background"
                }),
            ),
        },
        section_character_deltas,
    );
    // Match the cursor's acquisition order: section stories precede the
    // §17.2.1 background, which precedes body facts; notes are acquired in
    // finish_document after both.
    if let Some(background) = xml_doc
        .root_element()
        .children()
        .find(|node| is_w_ns(node.tag_name().namespace()) && node.tag_name().name() == "background")
    {
        environment.acquire_page_background(background, &mut story_diagnostics);
    }
    story_diagnostics.extend(diagnostics);
    let diagnostics = story_diagnostics;
    let final_section_ordinal = body
        .iter()
        .filter(|element| matches!(element, BodyElement::SectionBreak { .. }))
        .count();
    section.section_placement = Some(Box::new(section_placement_wire(
        sect_pr,
        format!("section:{final_section_ordinal}"),
    )));

    // Track-changes events live inline in the body XML; do a second pass to
    // surface them as a flat list with author/date metadata. The body parse
    // above already merged the run text transparently — this gives consumers
    // (MCP / agents) the revision metadata without disturbing rendering.
    let revisions = collect_revisions(body_node);
    let mut environment = environment;
    attach_section_note_numbering(
        &mut environment.note_layout_settings,
        body_section_properties
            .into_iter()
            .map(section_note_numbering_wire)
            .collect(),
    );

    let document = finish_document(
        zip,
        environment,
        section,
        body,
        body_headers,
        body_footers,
        revisions,
        diagnostics,
    )?;
    Ok((document, revision_view.needs_final_view()))
}

#[allow(clippy::too_many_arguments)]
fn finish_document(
    zip: &mut Zip,
    environment: DocumentParseEnvironment,
    section: SectionProps,
    body: Vec<BodyElement>,
    headers: HeadersFooters,
    footers: HeadersFooters,
    revisions: Vec<crate::types::DocxRevision>,
    diagnostics: Vec<ParseDiagnostic>,
) -> Result<Document, String> {
    // Notes, comments and separator stories are parsed here, after the body:
    // their character-unit indents (`resolve_character_unit_indents`) use the
    // final section's character grid.
    let delta = character_grid_delta_pt(
        section.doc_grid_type.as_deref(),
        section.doc_grid_char_space,
    );
    with_character_grid_delta(delta, || {
        finish_document_in_final_section(
            zip,
            environment,
            section,
            body,
            headers,
            footers,
            revisions,
            diagnostics,
        )
    })
}

#[allow(clippy::too_many_arguments)]
fn finish_document_in_final_section(
    zip: &mut Zip,
    mut environment: DocumentParseEnvironment,
    section: SectionProps,
    body: Vec<BodyElement>,
    headers: HeadersFooters,
    footers: HeadersFooters,
    revisions: Vec<crate::types::DocxRevision>,
    mut diagnostics: Vec<ParseDiagnostic>,
) -> Result<Document, String> {
    let major_font = environment.theme.theme_font("major", "latin");
    let minor_font = environment.theme.theme_font("minor", "latin");
    // ECMA-376 §17.6.5 defines the document-grid character pitch relative to
    // the Normal style's resolved run size. Capture it before the style graph
    // is consumed so layout never has to infer it from body content.
    let normal_style_font_size_pt = environment
        .style_map
        .resolve_normal_paragraph_style()
        .1
        .font_size
        .unwrap_or(DEFAULT_FONT_SIZE);
    let default_paragraph_style_id = default_paragraph_style_id(&environment.style_map);

    // ECMA-376 §17.8.3.10: font family classification from fontTable.xml.
    // Resolve via relationship (Type ending in "/fontTable"); fall back to
    // "word/fontTable.xml" for documents that omit the relationship.
    let font_table_path = find_rel_part(&environment.rels_xml, "fontTable")
        .unwrap_or_else(|| Some("word/fontTable.xml".to_string()));
    let font_table_xml = read_part_string(zip, font_table_path.as_deref()).unwrap_or_default();
    let (
        mut font_family_classes,
        font_family_pitches,
        font_family_charsets,
        mut font_family_panoses,
        font_family_code_pages,
        font_family_alt_names,
    ) = parse_font_table(&font_table_xml);
    if environment
        .style_map
        .doc_default_east_asia_font()
        .is_some_and(|font| {
            is_east_asian_font(font, &font_family_charsets, &font_family_code_pages)
        })
    {
        environment
            .document_settings
            .get_or_insert_with(Default::default)
            .east_asian_default_font = true;
    }
    // The font of undeclared slots may be missing from the font table, as the
    // document does not name it; its fallback is a serif font all the same.
    if environment.style_map.has_undeclared_font() {
        font_family_classes
            .entry(UNDECLARED_FONT.to_string())
            .or_insert_with(|| "roman".to_string());
    }
    environment
        .theme
        .fill_missing_panoses(&mut font_family_panoses);
    // ECMA-376 §17.8.3.3-.6 — embedded fonts. The `<w:embed*>` r:ids resolve
    // through the fontTable part's OWN relationships (Part 2 §6.5.2.3).
    let embedded_fonts = font_table_path
        .as_deref()
        .map(|path| {
            let font_rels_xml =
                read_zip_string(zip, &relationship_part_path(path)).unwrap_or_default();
            let mut fonts =
                parse_embedded_fonts(&font_table_xml, &parse_opc_rels(&font_rels_xml), path);
            // Like `load_media_map`, publish only parts that exist (under their
            // stored ZIP item name), so a target naming no package part and a
            // missing part yield the same model.
            fonts.retain_mut(|font| match zip.entry_name(&font.part_path) {
                Some(stored) => {
                    font.part_path = stored;
                    true
                }
                None => false,
            });
            fonts
        })
        .unwrap_or_default();

    let comments =
        find_internal_rel_target_by_types(&environment.rels_xml, COMMENTS_RELATIONSHIP_TYPES)
            .and_then(|target| resolve_part_name(DOCUMENT_PART, &target))
            .and_then(|p| read_zip_string(zip, &p).ok())
            .map(|xml| {
                // [MS-DOCX] §2.5.3.1 — reply threading and resolved state live in
                // the separate word/commentsExtended.xml part. Its relationship
                // has one Microsoft-defined exact Type. OPC external relationships
                // never identify package parts. A missing part simply leaves every
                // comment an unresolved top-level entry.
                let extended = find_internal_rel_target_by_types(
                    &environment.rels_xml,
                    COMMENTS_EXTENDED_RELATIONSHIP_TYPES,
                )
                .and_then(|target| resolve_part_name(DOCUMENT_PART, &target))
                .and_then(|p| read_zip_string(zip, &p).ok())
                .map(|extended_xml| parse_comments_extended(&extended_xml))
                .unwrap_or_default();
                parse_comments_with_extended(&xml, &extended)
            })
            .unwrap_or_default();
    let footnotes_path =
        find_internal_rel_target_by_types(&environment.rels_xml, FOOTNOTES_RELATIONSHIP_TYPES)
            .and_then(|target| resolve_part_name(DOCUMENT_PART, &target));
    let (footnotes, mut footnote_stories) = footnotes_path
        .map(|path| {
            parse_notes(
                zip,
                &path,
                "footnote",
                &environment.revision_view,
                &environment.style_map,
                &mut environment.num_map,
                &environment.theme,
                &environment.special_note_references.footnotes,
                &mut diagnostics,
            )
        })
        .unwrap_or_default();
    let endnotes_path =
        find_internal_rel_target_by_types(&environment.rels_xml, ENDNOTES_RELATIONSHIP_TYPES)
            .and_then(|target| resolve_part_name(DOCUMENT_PART, &target));
    let (endnotes, mut endnote_stories) = endnotes_path
        .map(|path| {
            parse_notes(
                zip,
                &path,
                "endnote",
                &environment.revision_view,
                &environment.style_map,
                &mut environment.num_map,
                &environment.theme,
                &environment.special_note_references.endnotes,
                &mut diagnostics,
            )
        })
        .unwrap_or_default();
    let mut note_shapes = std::mem::take(&mut footnote_stories.note_shapes);
    note_shapes.append(&mut endnote_stories.note_shapes);
    if !note_shapes.is_empty() {
        // word-note-vml-host-paragraph: one empty paragraph in the Normal
        // style at the end of the main story hosts the shapes of the
        // referenced notes, which normalization selects once the whole body
        // is known. The style is explicit, so another default paragraph
        // style does not apply.
        let style = environment
            .style_map
            .normal_paragraph_style_id()
            .map(|id| {
                format!(
                    r#"<w:pPr><w:pStyle w:val="{}"/></w:pPr>"#,
                    id.replace('&', "&amp;")
                        .replace('"', "&quot;")
                        .replace('<', "&lt;")
                )
            })
            .unwrap_or_default();
        if let Ok(doc) = parse_guarded(&format!(
            r#"<w:p xmlns:w="{}">{style}</w:p>"#,
            ooxml_common::ns::wordprocessingml::TRANSITIONAL
        )) {
            let mut host = parse_paragraph_with_diagnostics(
                doc.root_element(),
                &environment.style_map,
                &mut environment.num_map,
                &environment.media_map,
                &environment.chart_map,
                &environment.rel_map,
                &environment.theme,
                None,
                &mut FieldState::default(),
                &mut Vec::new(),
                false,
                false,
            );
            host.runs = Vec::new();
            // The moved anchor characters take the host paragraph's mark
            // formatting, not their note run's.
            let (_, mark) = environment.style_map.resolve_normal_paragraph_style();
            for group in &mut note_shapes {
                for run in &mut group.runs {
                    if let DocRun::AnchorHost(anchor) = run {
                        anchor.font_size = host.default_font_size.unwrap_or(DEFAULT_FONT_SIZE);
                        anchor.font_family = host.default_font_family.clone();
                        anchor.font_family_east_asia = None;
                        anchor.bold = mark.bold.unwrap_or(false);
                        anchor.italic = mark.italic.unwrap_or(false);
                    }
                }
            }
            let settings = environment
                .note_layout_settings
                .get_or_insert_with(Default::default);
            settings.note_shape_host_paragraph = Some(Box::new(host));
            settings.note_shapes = note_shapes;
        }
    }
    // A retained paragraph always has its mark, so marks decide presence.
    if footnote_stories.separator.is_some()
        || endnote_stories.separator.is_some()
        || footnote_stories.continuation_separator.is_some()
        || endnote_stories.continuation_separator.is_some()
    {
        let settings = environment
            .note_layout_settings
            .get_or_insert_with(Default::default);
        settings.footnote_separator = footnote_stories.separator;
        settings.endnote_separator = endnote_stories.separator;
        settings.endnote_continuation_separator = endnote_stories.continuation_separator;
        settings.footnote_continuation_separator = footnote_stories.continuation_separator;
        settings.footnote_continuation_uses_separator =
            footnote_stories.footnote_continuation_uses_separator;
        settings.footnote_separator_story = footnote_stories.separator_story;
        settings.footnote_continuation_separator_story =
            footnote_stories.continuation_separator_story;
        settings.endnote_separator_story = endnote_stories.separator_story;
        settings.endnote_continuation_separator_story =
            endnote_stories.continuation_separator_story;
    }
    // Only footnotes print a continuation notice here: the endnote flow does
    // not reserve one (an endnote notice story is not represented).
    if let Some(story) = footnote_stories.continuation_notice_story.take() {
        environment
            .note_layout_settings
            .get_or_insert_with(Default::default)
            .footnote_continuation_notice_story = Some(story);
    }

    Ok(Document {
        doc_id: environment.doc_id,
        section,
        body,
        headers,
        footers,
        major_font,
        minor_font,
        font_family_classes,
        font_family_pitches,
        font_family_charsets,
        font_family_panoses,
        font_family_code_pages,
        font_family_alt_names,
        embedded_fonts,
        revisions,
        comments,
        footnotes,
        endnotes,
        settings: environment.document_settings,
        document_typography_settings: Some(crate::types::DocumentTypographySettingsWire {
            normal_style_font_size_pt,
            default_paragraph_style_id: Some(default_paragraph_style_id),
        }),
        page_layout_settings: environment.page_layout_settings,
        note_layout_settings: environment.note_layout_settings,
        diagnostics,
        // Healthy document: no degradation (RB7). Only `degraded_document` sets this.
        parse_error: None,
        // WordprocessingML has no physical-page anchor (a producer-only wire).
        page_objects: Vec::new(),
        page_background: environment.page_background,
        style_references: environment.style_references,
    })
}

/// RB7: a placeholder Document for the case where `word/document.xml` (the body
/// part) can't be read or parsed. Keeps the theme-derived fonts (computable
/// without the body) so a placeholder page still renders in the document's
/// typeface, and carries the part-tagged error. Everything else defaults.
fn degraded_document(theme: &ThemeColors, parse_error: String) -> Document {
    Document {
        major_font: theme.theme_font("major", "latin"),
        minor_font: theme.theme_font("minor", "latin"),
        parse_error: Some(parse_error),
        // The body (and its sectPr) is unreadable, so the placeholder page uses
        // the ECMA-376 §17.6.13/§17.6.11 defaults a section without pgSz/pgMar
        // gets. A derived default is a 0×0 page, which the error page rejects.
        section: parse_section(None, &HashMap::new()).0,
        ..Document::default()
    }
}
