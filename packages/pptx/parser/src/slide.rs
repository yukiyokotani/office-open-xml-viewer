//! One slide part to the `Slide` model.

use crate::comments::load_pptx_comments;
use crate::fill::parse_background;
use crate::limits::{note_layout_master_parse, pptx_internal_limits};
use crate::master::{
    read_show_master_sp, EffectiveMaster, LayoutPlaceholders, MasterStyleTier, ParsedLayout,
    ParsedMaster,
};
use crate::package::{
    parse_preflighted_pptx_xml, parse_preflighted_pptx_xml_with_limit, read_zip_str, PptxZip,
};
use crate::rels::resolve_path;
use crate::shape::{extract_decorative_shapes, parse_sp_tree_node};
use crate::theme::PptxTheme;
use crate::types::*;
use ooxml_common::resource::HardResourceLimitKind;
use ooxml_common::retained_package::FormatPackage;
use ooxml_common::xml_node::child;
use std::collections::HashMap;

// ===========================
//  Slide parser
// ===========================

/// `<p:sld show="0">` / `show="false"` marks a slide hidden in the slide show
/// (ECMA-376 §19.3.1.38 `sld` / `CT_Slide` — `show`, xsd:boolean, default true).
/// Absent or any truthy value ⇒ shown. NB: this matches the FALSY literals —
/// the inverse of the codebase's usual `== "1" || == "true"` truthy check —
/// because `show` defaults to true, so a slide is hidden only on explicit false.
pub(crate) fn slide_is_hidden(root: roxmltree::Node) -> bool {
    matches!(root.attribute("show"), Some("0") | Some("false"))
}

// Threads the full master+layout inheritance context (per-type font sizes,
// bullets, anchors, transforms, alignments, spacing, bold/italic/caps/color
// maps) plus zip/theme into one slide parse; this is the inheritance chain
// ECMA-376 requires, not an arbitrary parameter bag.
#[allow(clippy::too_many_arguments)]
pub(crate) fn parse_slide(
    xml: &str,
    slide_part: &str,
    slide_rels_xml: &str,
    // The layout's single-pass extraction (placeholders + layout bg + layout
    // showMasterSp), built/cached by the caller against this slide's effective
    // theme (D4). `layout_xml` is still passed for the per-slide DECORATIVE walk
    // only (its shapes bind to the slide's own smartart + theme + zip, so they
    // can't live in the cached `ParsedLayout`).
    parsed_layout: &ParsedLayout,
    layout_xml: Option<&str>,
    layout_rels: &HashMap<String, String>,
    layout_part: &str,
    bundle: &ParsedMaster,
    eff: Option<&EffectiveMaster>,
    index: usize,
    rels: &HashMap<String, String>,
    smartart_drawings: &HashMap<String, String>,
    comment_authors: &mut Option<HashMap<String, String>>,
    comment_authors_path: Option<&str>,
    modern_comment_authors: &mut Option<HashMap<String, String>>,
    modern_comment_authors_path: Option<&str>,
    zip: &mut PptxZip,
) -> Result<Slide, Box<dyn std::error::Error>> {
    // Destructure the per-slide master bundle into the local names the rest of
    // this function uses. `theme` here is the slide's effective theme (the
    // master's own theme with its <p:clrMap> baked in), so scheme colors
    // resolve against the right palette per slide.
    // Only the fields this function still consumes directly are bound; the
    // master INHERITANCE maps (font sizes, level sizes/indents/bullets, anchors,
    // transforms, alignments, ea-ln-brk, spacing) now feed `parse_layout` in the
    // caller, which produced the `ParsedLayout` passed in. `theme` here is the
    // slide's effective theme (master clrMap baked in) so scheme colors resolve
    // against the right palette per slide.
    let ParsedMaster {
        theme,
        master_xml,
        master_rels,
        master_part,
        master_smartart_drawings,
        master_bg,
        master_decorative,
        master_bold,
        master_italic,
        master_caps,
        master_reflection,
        master_color,
        ..
    } = bundle;
    // When the slide/layout carries a `<p:clrMapOvr><a:overrideClrMapping>`
    // (ECMA-376 §19.3.1.7), the caller recomputed the master's theme-dependent
    // fields against the slide's effective mapping (`EffectiveMaster`); use them
    // in place of the master's frozen values so that BOTH the slide's own scheme
    // colors AND master-inherited ones (the master `<p:bg>`, master txStyles
    // placeholder colors) resolve against the override mapping (§20.1.6.8).
    // Otherwise fall back to the master bundle's values. (Master bullet colors
    // flow through `parsed_layout`, already override-adjusted by the caller.)
    let theme: &PptxTheme = eff.map(|e| &e.theme).unwrap_or(theme);
    let master_xml: Option<&str> = master_xml.as_deref();
    let master_part: &str = master_part.as_str();
    let master_bg: Option<Fill> = match eff {
        Some(e) => e.master_bg.clone(),
        None => master_bg.clone(),
    };
    let master_color: &HashMap<String, String> =
        eff.map(|e| &e.master_color).unwrap_or(master_color);

    // The layout placeholder inheritance was resolved once in `parse_layout`
    // (cached across slides sharing this layout, or rebuilt for a clrMapOvr
    // slide) against this slide's effective theme. Clone it so the per-slide
    // master txStyles fallbacks below can be layered on without mutating the
    // shared/cached instance.
    let mut lph = parsed_layout.placeholders.clone();
    // Fall back to master txStyles defRPr @b/@i when the layout did not specify
    // bold/italic for a placeholder type. Without this, e.g. the master titleStyle's
    // b="1" is not applied to ctrTitle / title placeholders.
    for (t, b) in master_bold.iter() {
        lph.by_type_bold.entry(t.clone()).or_insert(*b);
    }
    for (t, i) in master_italic.iter() {
        lph.by_type_italic.entry(t.clone()).or_insert(*i);
    }
    for (t, c) in master_caps.iter() {
        lph.by_type_caps.entry(t.clone()).or_insert(c.clone());
    }
    for (t, reflection) in master_reflection.iter() {
        lph.by_type_reflection
            .entry(t.clone())
            .or_insert_with(|| reflection.clone());
    }
    for (idx, slot) in lph.by_idx_defaults.iter_mut() {
        let Some(t) = lph.by_idx_placeholder_type.get(idx) else {
            continue;
        };
        slot.bold = slot
            .bold
            .or_else(|| MasterStyleTier::get(master_bold, t).copied());
        slot.italic = slot
            .italic
            .or_else(|| MasterStyleTier::get(master_italic, t).copied());
        if slot.caps.is_none() {
            slot.caps = MasterStyleTier::get(master_caps, t).cloned();
        }
        if slot.reflection.is_none() {
            slot.reflection = MasterStyleTier::get(master_reflection, t).cloned();
        }
    }
    for (t, c) in master_color.iter() {
        lph.by_type_master_color
            .entry(t.clone())
            .or_insert(c.clone());
    }

    note_layout_master_parse();
    // Lexical depth is bounded before the recursive DOM parser runs. A crossing
    // poisons the operation even when the part also has a content error.
    let doc = parse_preflighted_pptx_xml_with_limit(
        xml,
        HardResourceLimitKind::XmlDomComplexity
            .limit(pptx_internal_limits().slide_xml_dom_complexity),
    )?;
    let root = doc.root_element(); // <p:sld>
    let hidden = slide_is_hidden(root);
    let c_sld = child(root, "cSld");

    // Background chain: slide → layout → master. Each level resolves a blip
    // background (§20.1.8.14) against its own rels + part directory, so the
    // closures are run sequentially (one mutable borrow of `zip` at a time).
    let mut background: Option<Fill> = None;

    // Slide-level bg (rels and relative Targets are scoped to the actual slide
    // source part; ECMA-376 Part 2 §6.5.2.3).
    if let Some(n) = c_sld {
        let mut resolve = |rid: &str| -> Option<String> {
            let target = rels.get(rid)?;
            let path = resolve_path(slide_part, target);
            // Resolve to the zip path; verify the part exists so a dangling
            // rId still yields None (the bg chain then falls through to the
            // next level), preserving the prior data-URL behaviour.
            // `index_for_name` reads the central directory only (no inflate),
            // unlike the former `read_zip_bytes` which decompressed to discard.
            zip.index_for_name(&path)?;
            Some(path)
        };
        background = parse_background(n, theme, &mut resolve);
    }

    // Layout-level bg: resolved once in `parse_layout` (against this slide's
    // effective theme) and applied only when the slide's own bg chain is empty.
    if background.is_none() {
        background = parsed_layout.background.clone();
    }

    // Master-level bg (resolved by the caller before parse_slide; already a Fill).
    let background = background.or(master_bg);

    let sp_tree = c_sld
        .and_then(|n| child(n, "spTree"))
        .ok_or("missing spTree")?;

    let mut elements = Vec::new();
    let mut element_sources = Vec::new();

    // ── showMasterSp resolution (ECMA-376 §19.3.1.38 sld / §19.3.1.39
    // sldLayout, AG_ChildSlide, default true) ─────────────────────────────
    // Master decorative shapes are composited beneath the slide only when both
    // the slide and its layout permit it. Either one setting showMasterSp="0"
    // suppresses the master's spTree decorations (the slide flag is honored for
    // the slide itself; the layout flag — read once in `parse_layout` — for
    // shapes inherited through it).
    let slide_show_master_sp = read_show_master_sp(root);
    let show_master_sp = slide_show_master_sp && parsed_layout.show_master_sp;

    // ── Master non-placeholder shapes (rendered BELOW layout & slide) ─────
    // The slide master's spTree may carry decorative pictures/shapes (logos,
    // bands) that are not placeholder anchors. PowerPoint composites them at
    // the very bottom, beneath the layout's decorations and the slide content.
    // Gated by showMasterSp (above). Placeholders are skipped — only the
    // master's decorative content is drawn here.
    //
    // These were pre-extracted once per cached master in `build_master_bundle`
    // (resolved against the master's baked theme), so the common no-override
    // slide clones them instead of re-parsing the master XML + re-walking its
    // spTree. A slide with a `<p:clrMapOvr>` (`eff.is_some()`) must re-resolve
    // them against its override theme, so it re-extracts from the master XML —
    // exactly what the old unconditional inline walk did, now only on the rare
    // override path. `elements` is still empty here, so ordering (master
    // decorations first) is unchanged either way.
    if show_master_sp {
        let start = elements.len();
        if eff.is_some() {
            if let Some(mxml) = master_xml {
                note_layout_master_parse();
                if let Ok(mdoc) = parse_preflighted_pptx_xml(mxml) {
                    extract_decorative_shapes(
                        mdoc.root_element(),
                        master_part,
                        master_rels,
                        master_smartart_drawings,
                        theme,
                        &lph.default_text,
                        zip,
                        &mut elements,
                    );
                }
            }
        } else {
            elements.extend(master_decorative.iter().cloned());
        }
        element_sources.extend((start..elements.len()).map(|_| SlideElementSource {
            origin: SlideElementOrigin::Master,
        }));
    }

    // ── Layout non-placeholder shapes (rendered BEFORE slide shapes) ──────
    // These are decorative background elements defined in the slide layout
    // (e.g. coloured bands, logos) that are not placeholder anchors. For a
    // slide the attribute is PowerPoint's Hide Background Graphics: PowerPoint
    // PDF exports then paint neither the master's shapes nor the layout's,
    // although §19.3.1.38 names only the master slide. The layout's own flag
    // (§19.3.1.39) still hides the master's shapes alone.
    if slide_show_master_sp {
        if let Some(lxml) = layout_xml {
            note_layout_master_parse();
            if let Ok(ldoc) = parse_preflighted_pptx_xml(lxml) {
                let lroot = ldoc.root_element();
                if let Some(lsp_tree) = child(lroot, "cSld").and_then(|n| child(n, "spTree")) {
                    // Layout decorations are ordinary shapes: they take no
                    // placeholder inheritance, only the defaultTextStyle levels.
                    let empty_lph = LayoutPlaceholders {
                        default_text: lph.default_text.clone(),
                        ..LayoutPlaceholders::default()
                    };
                    for node in lsp_tree.children().filter(|n| n.is_element()) {
                        let start = elements.len();
                        parse_sp_tree_node(
                            node,
                            &empty_lph,
                            layout_part,
                            layout_rels,
                            smartart_drawings,
                            zip,
                            theme,
                            &mut elements,
                            true, // skip placeholder shapes
                            None, // no inherited group fill at top level
                            ooxml_common::depth::DepthGuard::root(),
                        );
                        element_sources.extend((start..elements.len()).map(|_| {
                            SlideElementSource {
                                origin: SlideElementOrigin::Layout,
                            }
                        }));
                    }
                }
            }
        }
    }

    // ── Slide shapes ─────────────────────────────────────────────────────
    for node in sp_tree.children().filter(|n| n.is_element()) {
        let start = elements.len();
        parse_sp_tree_node(
            node,
            &lph,
            slide_part,
            rels,
            smartart_drawings,
            zip,
            theme,
            &mut elements,
            false,
            None,
            ooxml_common::depth::DepthGuard::root(),
        );
        element_sources.extend((start..elements.len()).map(|_| SlideElementSource {
            origin: SlideElementOrigin::Slide,
        }));
    }

    debug_assert_eq!(elements.len(), element_sources.len());

    // ── Notes slide & comments (Phase 2 surfacing only — no rendering) ────
    let notes = load_notes_slide(zip, slide_part, rels);
    let comments = load_pptx_comments(
        zip,
        slide_part,
        slide_rels_xml,
        comment_authors,
        comment_authors_path,
        modern_comment_authors,
        modern_comment_authors_path,
    );

    Ok(Slide {
        theme: (!theme.is_empty()).then(|| SlideTheme {
            default_text_color: theme.get("dk1").cloned(),
            major_font: theme.get("+mj-lt").cloned(),
            minor_font: theme.get("+mn-lt").cloned(),
            hlink_color: theme.get("hlink").cloned(),
        }),
        index,
        slide_number: index + 1,
        // Stamped by the build loop, which owns the resolved slide part path.
        part_name: None,
        background,
        elements,
        element_sources,
        notes,
        comments,
        hidden,
        parse_error: None,
    })
}

/// RB7: a placeholder for a slide whose part failed to parse. The deck keeps its
/// other slides; this one renders as a visible error box. `part` is the ZIP path
/// (e.g. `ppt/slides/slide3.xml`) so the message pinpoints which slide broke.
pub(crate) fn broken_slide(index: usize, part: &str, detail: &str) -> Slide {
    Slide {
        theme: None,
        index,
        slide_number: index + 1,
        // `part` IS the slide part path here (broken_slide is called with it), so
        // the slide→index map still resolves an internal jump to a broken slide.
        part_name: Some(part.to_string()),
        background: None,
        elements: Vec::new(),
        element_sources: Vec::new(),
        notes: None,
        comments: Vec::new(),
        hidden: false,
        parse_error: Some(format!("{part}: {detail}")),
    }
}

/// Resolve the slide's `notesSlide` relationship, read the notes part, and
/// return its plain text (paragraphs joined by '\n'). Returns `None` when
/// the slide has no notes part or the part can't be read.
fn load_notes_slide(
    zip: &mut PptxZip,
    slide_part: &str,
    rels: &HashMap<String, String>,
) -> Option<String> {
    // Notes are projected to plain text only (no color/font/format model).
    // Their §14.2.8 theme override therefore has no observable style to resolve.
    // rels here is the slide's _rels map (rId → Target) parsed by the caller.
    // The relationship Type ends with "/notesSlide". The cleanest way to find
    // the right entry is to look at every value in the map and pick the one
    // pointing at "../notesSlides/...".
    let target = rels.values().find(|t| t.contains("notesSlides/"))?;
    let path = if target.starts_with('/') {
        target.trim_start_matches('/').to_string()
    } else {
        resolve_path(slide_part, target)
    };
    let xml = read_zip_str(zip, &path).ok()?;
    let doc = parse_preflighted_pptx_xml(&xml).ok()?;
    let mut buf = String::new();
    let mut prev_was_text = false;
    for n in doc.descendants() {
        if !n.is_element() {
            continue;
        }
        let name = n.tag_name().name();
        if name == "p" && prev_was_text {
            buf.push('\n');
            prev_was_text = false;
        }
        if name == "t" {
            if let Some(s) = n.text() {
                buf.push_str(s);
                prev_was_text = true;
            }
        }
    }
    let trimmed = buf.trim();
    if trimmed.is_empty() {
        None
    } else {
        Some(trimmed.to_string())
    }
}
