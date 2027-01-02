//! DrawingML containers (`wp:inline`, `wp:anchor`) in runs: which payload a
//! container holds, its extent, and the runs it becomes.
use super::*;

#[derive(Debug, Clone, Copy, Eq, PartialEq)]
pub(super) enum DrawingExtent {
    Missing,
    Invalid,
    Valid { cx: i64, cy: i64 },
}

/// Parse the exact `wp:extent` contract used by both drawing acquisition and
/// parser diagnostics. ECMA-376 `CT_PositiveSize2D` requires both attributes;
/// `ST_PositiveCoordinate` derives from `xsd:long`, whose whitespace facet
/// collapses leading/trailing XML whitespace, and is bounded to
/// `0..=27273042316900`. Keeping one decision function prevents diagnostics
/// from claiming that a drawing was omitted when the parser actually retained
/// it (or missing an omission the parser actually made).
///
/// `wp:extent` is a direct child of `wp:inline` (§20.4.2.8) / `wp:anchor`
/// (§20.4.2.3). Only that child is consulted: a drawing nested in the
/// container's text box story carries its own extent, and a container without
/// one takes the missing-extent path instead of borrowing the nested size.
pub(super) fn drawing_extent(container: roxmltree::Node) -> DrawingExtent {
    let Some(extent) = container.children().find(|node| {
        node.is_element()
            && is_wp_ns(node.tag_name().namespace())
            && node.tag_name().name() == "extent"
    }) else {
        return DrawingExtent::Missing;
    };
    let Some((cx, cy)) = extent.attribute("cx").zip(extent.attribute("cy")) else {
        return DrawingExtent::Missing;
    };
    let parse = |value: &str| {
        value
            .trim_matches(|character| matches!(character, '\t' | '\n' | '\r' | ' '))
            .parse::<i64>()
            .ok()
            .filter(|coordinate| (0..=MAX_POSITIVE_COORDINATE).contains(coordinate))
    };
    match (parse(cx), parse(cy)) {
        (Some(cx), Some(cy)) => DrawingExtent::Valid { cx, cy },
        _ => DrawingExtent::Invalid,
    }
}

/// Pre-order descendants of `root` (including `root`) that belong to the same
/// DrawingML object rather than to a text box story inside it. A
/// `w:txbxContent` (ECMA-376 Part 4 §14.9.1.1; reached through `wps:txbx` or a
/// group child's `wps:txbx`, [MS-ODRAWXML]) is a separate WordprocessingML story whose runs
/// may hold their own `w:drawing`s; its subtree is skipped so lookups for the
/// enclosing drawing's payload (`wpg:wgp`, `wps:wsp`, `c:chart`, `a:blip`, …)
/// never resolve to a nested drawing's payload. The story element itself is
/// yielded, so callers can still see that a text box exists.
pub(crate) fn story_bounded_descendants<'a, 'input: 'a>(
    root: roxmltree::Node<'a, 'input>,
) -> impl Iterator<Item = roxmltree::Node<'a, 'input>> {
    let mut next = Some(root);
    std::iter::from_fn(move || {
        let current = next?;
        let enters_story =
            current != root && current.is_element() && current.tag_name().name() == "txbxContent";
        next = current.first_child().filter(|_| !enters_story).or_else(|| {
            let mut node = current;
            loop {
                if node == root {
                    return None;
                }
                if let Some(sibling) = node.next_sibling() {
                    return Some(sibling);
                }
                node = node.parent()?;
            }
        });
        Some(current)
    })
}

/// The drawing's own `a:graphicData`: `wp:inline`/`wp:anchor` → direct
/// `a:graphic` (§20.4.2.8 / §20.4.2.3) → direct `a:graphicData`
/// (§20.1.2.2.16 / §20.1.2.2.17).
pub(super) fn drawing_graphic_data<'a, 'input>(
    container: roxmltree::Node<'a, 'input>,
) -> Option<roxmltree::Node<'a, 'input>> {
    container
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == "graphic")?
        .children()
        .find(|node| node.is_element() && node.tag_name().name() == "graphicData")
}

/// Every node of the drawing's own payload: its `a:graphicData` subtree
/// without any text box story nested inside it. All payload-kind lookups
/// (group, shape, chart, picture) of one drawing go through this, so the
/// acquisition path and its diagnostics classify the same payload.
pub(super) fn drawing_payload_nodes<'a, 'input: 'a>(
    container: roxmltree::Node<'a, 'input>,
) -> impl Iterator<Item = roxmltree::Node<'a, 'input>> {
    drawing_graphic_data(container)
        .into_iter()
        .flat_map(story_bounded_descendants)
}

pub(super) fn drawing_extent_points(container: roxmltree::Node) -> Option<(f64, f64)> {
    match drawing_extent(container) {
        DrawingExtent::Valid { cx, cy } => Some((cx as f64 / 12700.0, cy as f64 / 12700.0)),
        DrawingExtent::Missing | DrawingExtent::Invalid => None,
    }
}

/// True when a WordprocessingML drawing container (`<wp:inline>` /
/// `<wp:anchor>`) carries a `<wp:docPr hidden="1">`. `docPr` is the
/// DrawingML `CT_NonVisualDrawingProps` (ECMA-376 §20.4.2.5, the `cNvPr`
/// equivalent for a Word drawing), whose `hidden` (`xsd:boolean`, default
/// `false`) marks the whole drawing as not-to-be-rendered. Only the container's
/// *direct* `docPr` child is inspected. A hidden drawing emits nothing (image
/// and shape alike) — the minimal skip; the surrounding text-wrap path operates
/// on emitted runs, so suppressing the drawing also removes its wrap band,
/// matching how pptx/xlsx drop a hidden shape entirely.
pub(super) fn drawing_container_hidden(container: roxmltree::Node) -> bool {
    container
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "docPr")
        .map(ooxml_common::drawing::nv_props_hidden)
        .unwrap_or(false)
}

/// True when a group member — a `<wps:wsp>` shape, a `<pic:pic>` picture, or a
/// nested `<wpg:grpSp>` — carries a `hidden="1"` on its OWN non-visual
/// properties (`wps:cNvPr` / `pic:cNvPr` / `wpg:cNvPr` inside its `nv*Pr`
/// wrapper; ECMA-376 §20.1.2.2.8). Only the node's direct wrapper is inspected,
/// never a descendant, so a group's own props are not confused with a nested
/// member's. A hidden member is not rendered (a hidden `grpSp` elides its
/// subtree). The top-level `<wp:docPr>` covers the whole drawing; this covers
/// individual members of a `<wpg:wgp>` graphics group.
pub(super) fn group_member_hidden(node: roxmltree::Node) -> bool {
    for wrapper in &["nvSpPr", "nvPicPr", "nvGrpSpPr", "nvCxnSpPr"] {
        if let Some(nv) = node
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == *wrapper)
        {
            if let Some(cnv) = nv
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "cNvPr")
            {
                return ooxml_common::drawing::nv_props_hidden(cnv);
            }
        }
    }
    false
}

/// The consumer's "application configuration" (ECMA-376 Part 3 §9.1): the set of
/// namespace URIs this docx parser understands well enough to render the drawing
/// content a run-level `<mc:Choice>` gates on. A `<mc:Choice Requires="…">` is
/// selected only when EVERY namespace it lists is in this set (§9.3).
///
/// These are the DrawingML / WordprocessingML drawing-extension namespaces whose
/// `<w:drawing>` payload `parse_inline_drawing` can turn into renderable runs:
/// the 2014 ChartEx payload namespace and the 2010 wordprocessing drawing /
/// shape / group extensions
/// (shapes + groups are parsed by local name in the
/// anchor/inline paths; the positioning extension is honored by
/// `find_position_node`). A `Requires` naming anything outside this set (a future
/// or app-specific extension we cannot draw) is NOT understood, so its Choice is
/// skipped and the `<mc:Fallback>` — typically a rendered picture or legacy VML —
/// is processed instead (issue #747).
///
/// The contract is strictly "understood = renderable": claiming a namespace we
/// cannot draw makes MCE select its Choice, drop the Fallback, and emit nothing
/// — losing content Word shows. Notably `wpc` (wordprocessingCanvas,
/// `http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas`) is
/// deliberately ABSENT: the parser has no `<wpc:wpc>` drawing-canvas handler, so
/// a `<mc:Choice Requires="wpc">` must NOT be selected — the Fallback (Word
/// writes a rendered picture / legacy VML twin) is the only branch we can draw.
/// Add it here only together with an actual canvas handler.
pub(crate) fn docx_understands_drawing_ns(ns: &str) -> bool {
    matches!(
        ns,
        CHARTEX_NS
        // Microsoft 2010 WordprocessingML drawing extensions.
        | "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
        | "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        | "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
    )
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_inline_drawing(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    node: roxmltree::Node,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    depth: DepthGuard,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
    // Applied to each container's runs: every floating container is its own
    // anchor occurrence and owns its own host metrics.
    finish_container: &dyn Fn(&mut Vec<DocRun>),
) -> Vec<DocRun> {
    let mut runs = Vec::new();
    for container in drawing_own_containers(node) {
        let mut container_runs = parse_drawing_container(
            style_map, num_map, container, media_map, chart_map, rel_map, theme, depth,
        );
        collect_drawing_extent_diagnostic(
            container,
            media_map,
            chart_map,
            &container_runs,
            diagnostics,
        );
        apply_inline_effect_extent(container, &mut container_runs);
        finish_container(&mut container_runs);
        runs.extend(container_runs);
    }
    runs
}

fn unresolved_drawing_resource_kind(
    container: roxmltree::Node,
) -> Option<UnavailableDrawingResourceKind> {
    // A group or WordprocessingShape owns child transforms and may mix several
    // payloads. This first slice retains only one picture/chart whose wp:extent
    // is the complete outer geometry. Only the drawing's own payload counts: a
    // drawing nested in a text box story is classified by its own parse.
    if drawing_payload_nodes(container).any(|node| matches!(node.tag_name().name(), "wgp" | "wsp"))
    {
        return None;
    }
    let chart = drawing_graphic_data(container).is_some_and(|graphic_data| {
        graphic_data.attribute("uri").is_some_and(|uri| {
            uri.contains("drawingml/2006/chart")
                || uri.contains("chartex")
                || uri.contains("chartEx")
        }) && story_bounded_descendants(graphic_data).any(|node| node.tag_name().name() == "chart")
    });
    if chart {
        return Some(UnavailableDrawingResourceKind::Chart);
    }
    drawing_payload_nodes(container)
        .any(|node| node.tag_name().name() == "blip")
        .then_some(UnavailableDrawingResourceKind::Image)
}

fn unavailable_drawing_run(
    container: roxmltree::Node,
    anchor_acquisition: Option<AnchorAcquisitionWire>,
) -> Option<DocRun> {
    let resource_kind = unresolved_drawing_resource_kind(container)?;
    let (width_pt, height_pt) = drawing_extent_points(container)?;
    // A picture placeholder keeps the picture's own orientation, which shapes
    // its line footprint exactly as for the available picture.
    let (rotation, flip_h, flip_v) = match resource_kind {
        UnavailableDrawingResourceKind::Image => picture_orientation(
            drawing_payload_nodes(container).find(|n| n.tag_name().name() == "pic"),
        ),
        UnavailableDrawingResourceKind::Chart => (0.0, false, false),
    };
    Some(DocRun::UnavailableDrawing(Box::new(
        UnavailableDrawingRun {
            inline_effect_extent: None,
            resource_kind,
            width_pt,
            height_pt,
            rotation,
            flip_h,
            flip_v,
            inline_position: None,
            inline_object_font_facts: None,
            anchor_acquisition,
        },
    )))
}

/// The `wpg:wgp` payload an inline drawing renders as a group
/// ([MS-ODRAWXML] §2.16.3.2): the direct child of the drawing's own
/// `a:graphicData` with the WordprocessingGroup `uri`. The inline group path
/// sizes the group from `wp:extent`, so the extent diagnostic shares this
/// selection.
pub(super) fn inline_group_payload<'a, 'input>(
    container: roxmltree::Node<'a, 'input>,
) -> Option<roxmltree::Node<'a, 'input>> {
    const WPG: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
    drawing_graphic_data(container)
        .filter(|data| data.attribute("uri") == Some(WPG))?
        .children()
        .find(|n| {
            n.is_element() && n.tag_name().name() == "wgp" && n.tag_name().namespace() == Some(WPG)
        })
}

/// The direct `wps:wsp` payload an inline drawing renders as a shape: the
/// direct child of the drawing's own WordprocessingShape `a:graphicData`.
/// Like the inline group, it is sized from `wp:extent`.
pub(super) fn inline_wps_payload<'a, 'input>(
    container: roxmltree::Node<'a, 'input>,
) -> Option<roxmltree::Node<'a, 'input>> {
    drawing_graphic_data(container)
        .filter(|graphic_data| {
            graphic_data
                .attribute("uri")
                .is_some_and(|uri| uri.contains("wordprocessingShape"))
        })?
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "wsp")
}

/// The `w:drawing`'s own `wp:inline` / `wp:anchor` containers, in document
/// order. ECMA-376 §17.3.3.9 / wml.xsd `CT_Drawing`: an unbounded choice of
/// `wp:anchor` / `wp:inline` children. An `mc:AlternateContent` is replaced by
/// its selected branch (Part 3 §9.3, same application configuration as the
/// streamed projector). Foreign-namespace wrapper elements (e.g. an
/// `mc:ProcessContent` wrapper) are searched through; the native paths do not
/// apply `mc:Ignorable` removal elsewhere either. An understood element that is
/// not a container is not part of `CT_Drawing` and is skipped. A container's own subtree —
/// including drawings nested in its text box story — is never searched, so
/// each node outside the containers is visited once.
pub(super) fn drawing_own_containers<'a, 'i>(
    drawing: roxmltree::Node<'a, 'i>,
) -> Vec<roxmltree::Node<'a, 'i>> {
    let mut containers = Vec::new();
    // Elements still to visit, in reverse document order.
    let mut pending: Vec<_> = drawing.children().filter(|n| n.is_element()).collect();
    pending.reverse();
    while let Some(node) = pending.pop() {
        let namespace = node.tag_name().namespace();
        let local = node.tag_name().name();
        let parent = if is_wp_ns(namespace) && matches!(local, "inline" | "anchor") {
            containers.push(node);
            continue;
        } else if namespace == Some(ooxml_common::bounded_xml::MCE_NS) {
            if local != "AlternateContent" {
                continue;
            }
            match ooxml_common::mce::select_alternate_content(
                node,
                &crate::document_projector::docx_understands_namespace,
            ) {
                Some(branch) => branch,
                None => continue,
            }
        } else if namespace.is_some_and(|namespace| {
            !crate::document_projector::docx_understands_namespace(namespace)
        }) {
            // A foreign element can only be a markup-compatibility wrapper.
            node
        } else {
            // An understood non-container element is not part of CT_Drawing;
            // its content is not this drawing's.
            continue;
        };
        let start = pending.len();
        pending.extend(parent.children().filter(|n| n.is_element()));
        pending[start..].reverse();
    }
    containers
}

/// Parse every container the drawing owns without diagnostics; see
/// [`drawing_own_containers`].
#[cfg(test)]
#[allow(clippy::too_many_arguments)]
pub(super) fn parse_inline_drawing_impl(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    node: roxmltree::Node,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    depth: DepthGuard,
) -> Vec<DocRun> {
    let mut runs = Vec::new();
    for container in drawing_own_containers(node) {
        let mut container_runs = parse_drawing_container(
            style_map, num_map, container, media_map, chart_map, rel_map, theme, depth,
        );
        apply_inline_effect_extent(container, &mut container_runs);
        runs.extend(container_runs);
    }
    runs
}

/// ECMA-376 §20.4.2.6: a `wp:inline` container's `wp:effectExtent` is extra
/// extent the line reserves around the object (Word issue #2063 controls:
/// pictures and shapes alike). Recorded on the container's inline picture and
/// inline shape runs; anchors keep it in their wrap facts.
fn apply_inline_effect_extent(container: roxmltree::Node, runs: &mut [DocRun]) {
    if !drawing_container_flows_inline(container) {
        return;
    }
    let Some(node) = container
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "effectExtent")
    else {
        return;
    };
    // ST_Coordinate: signed EMU or a universal measure.
    let edge = |name: &str| {
        node.attribute(name)
            .and_then(ooxml_common::units::coordinate_to_emu)
            .map(|emu| emu as f64 / 12700.0)
            .filter(|pt| pt.is_finite())
            .unwrap_or(0.0)
    };
    let extent = [edge("l"), edge("t"), edge("r"), edge("b")];
    if extent.iter().all(|v| *v == 0.0) {
        return;
    }
    for run in runs.iter_mut() {
        match run {
            DocRun::Image(image) if !image.anchor => image.inline_effect_extent = Some(extent),
            DocRun::Shape(shape) if shape.inline => shape.inline_effect_extent = Some(extent),
            DocRun::Chart(chart) if !chart.anchor => chart.inline_effect_extent = Some(extent),
            DocRun::UnavailableDrawing(drawing) if drawing.anchor_acquisition.is_none() => {
                drawing.inline_effect_extent = Some(extent)
            }
            _ => {}
        }
    }
}

/// Whether a `wp:inline` / `wp:anchor` drawing container lays out as an
/// inline object (ECMA-376 §20.4.2.8). A `wp:anchor` (§20.4.2.3) inside a text
/// box story (`w:txbxContent`, Part 4 §14.9.1.1, reached through `wps:txbx` or
/// `v:textbox`) or a footnote/endnote story (`w:footnote` / `w:endnote`,
/// §17.11.10 / §17.11.2) is laid out inline as well, as a `wp:inline` of the
/// same `wp:extent` (word-story-anchor-inline).
pub(super) fn drawing_container_flows_inline(container: roxmltree::Node) -> bool {
    match container.tag_name().name() {
        "inline" => true,
        "anchor" => container.ancestors().skip(1).any(|node| {
            node.is_element()
                && matches!(
                    node.tag_name().name(),
                    "txbxContent" | "footnote" | "endnote"
                )
                && is_w_ns(node.tag_name().namespace())
        }),
        _ => false,
    }
}

/// One `wp:inline` / `wp:anchor` container of a `w:drawing`.
#[allow(clippy::too_many_arguments)]
fn parse_drawing_container(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    drawing_container: roxmltree::Node,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    theme: &ThemeColors,
    depth: DepthGuard,
) -> Vec<DocRun> {
    let is_anchor = !drawing_container_flows_inline(drawing_container);

    if !is_anchor {
        let container = drawing_container;
        // §20.4.2.5 — a `<wp:docPr hidden="1">` inline drawing is not rendered.
        if drawing_container_hidden(container) {
            return vec![];
        }
        // ECMA-376 §21.2 — a chart drawing. The `<a:graphicData>` container carries
        // the chart namespace `uri`, and its `<c:chart r:id>` names the chart part's
        // relationship. When both resolve, emit a `ChartRun` from the pre-parsed
        // `chart_map` (keyed by the SAME rId), sized from `<wp:extent>` exactly like
        // an inline image. A non-chart graphicData falls through to the blip path.
        //
        // A modern chartEx chart (Microsoft 2014 chartex extension — waterfall,
        // boxWhisker, treemap, sunburst, …) is wired identically: Word emits
        // `<a:graphicData uri="http://schemas.microsoft.com/office/drawing/
        // 2014/chartex">` wrapping the SAME `<c:chart r:id>` child (the
        // transitional `c:` local name, not `cx:` — only the graphicData `uri`
        // and the target part's own root namespace distinguish it), typically
        // inside `<mc:AlternateContent><mc:Choice Requires="cx">` with a
        // rendered-image `<mc:Fallback>`. `chart_map` already holds its
        // `ChartModel` (via `load_chart_map` → `parse_docx_chart`, which
        // dispatches on the part's root namespace), so accepting the chartex
        // uri here — matching pptx's `uri.contains("chartex")` check in
        // `shape.rs` — is the only change needed to stop silently dropping it.
        if let Some(graphic_data) = drawing_graphic_data(container) {
            let is_chart = graphic_data.attribute("uri").is_some_and(|uri| {
                uri.contains("drawingml/2006/chart")
                    || uri.contains("chartex")
                    || uri.contains("chartEx")
            });
            if is_chart {
                if let Some(chart_node) =
                    story_bounded_descendants(graphic_data).find(|n| n.tag_name().name() == "chart")
                {
                    let rid = attr_ns(
                        &chart_node,
                        relationships::TRANSITIONAL,
                        relationships::STRICT,
                        "id",
                    );
                    // Require a parseable `<wp:extent>` (cx/cy EMU → pt), matching
                    // the inline-image contract. Charge and clone only when the
                    // drawing will retain the ChartEx model.
                    if let Some((width_pt, height_pt)) = drawing_extent_points(container) {
                        if let Some(chart) = rid.and_then(|rid| chart_map.clone_for_drawing(rid)) {
                            return vec![DocRun::Chart(Box::new(ChartRun {
                                inline_effect_extent: None,
                                chart,
                                width_pt,
                                height_pt,
                                anchor: false,
                                anchor_x_pt: 0.0,
                                anchor_y_pt: 0.0,
                                anchor_x_from_margin: false,
                                anchor_y_from_para: false,
                                // Inline: anchor-only fields absent.
                                wrap_mode: None,
                                dist_top: 0.0,
                                dist_bottom: 0.0,
                                dist_left: 0.0,
                                dist_right: 0.0,
                                wrap_side: None,
                                allow_overlap: true,
                                anchor_x_align: None,
                                anchor_y_align: None,
                                anchor_x_relative_from: None,
                                anchor_y_relative_from: None,
                                anchor_acquisition: None,
                                inline_position: None,
                            }))];
                        }
                    }
                }
            }
        }
        // ECMA-376 §20.4.2.8 wp:inline retains one flow object. [MS-ODRAWXML]
        // §2.16.3.2 CT_WordprocessingGroup allows interleaved WPS shapes,
        // pictures and nested groups; their positioned children reuse one
        // retained story rather than each advancing the line pen. graphicFrame
        // and contentPart group children are not yet supported by these readers.
        if let Some(wgp) = inline_group_payload(container) {
            if let Some((width_pt, height_pt)) = drawing_extent_points(container) {
                let metadata = anchor_group_metadata_index(wgp);
                let anchor = AnchorMeta::default();
                let mut children: Vec<DocRun> = parse_wgp_images_with_metadata(
                    wgp, media_map, theme, 0.0, true, 0.0, true, &anchor, &metadata,
                )
                .into_iter()
                .map(|image| DocRun::Image(Box::new(image)))
                .collect();
                children.extend(
                    parse_wgp_shapes_with_metadata(
                        style_map, num_map, wgp, theme, media_map, chart_map, rel_map, depth, 0.0,
                        true, 0.0, true, &anchor, 0, &metadata,
                    )
                    .into_iter()
                    .map(|shape| DocRun::Shape(Box::new(shape))),
                );
                // The two walkers return different kinds separately. Restore
                // authored paint order before discarding floating-group facts.
                children.sort_by_key(|child| {
                    let acquisition = match child {
                        DocRun::Shape(shape) => &shape.anchor_acquisition,
                        DocRun::Image(image) => &image.anchor_acquisition,
                        _ => unreachable!("WPG walkers emit shapes and images"),
                    };
                    acquisition
                        .as_ref()
                        .and_then(|a| a.group.as_ref())
                        .map_or(usize::MAX, |group| group.source_index)
                });
                let spec = group_xfrm(wgp).map(read_group_xfrm);
                let frame = GroupTransform::from_group(DrawingGroupSpec {
                    off_x: 0.0,
                    off_y: 0.0,
                    ext_x: width_pt,
                    ext_y: height_pt,
                    child_off_x: spec.map_or(0.0, |s| s.off_x / 12700.0),
                    child_off_y: spec.map_or(0.0, |s| s.off_y / 12700.0),
                    child_ext_x: spec
                        .filter(|s| s.ext_x > 0.0)
                        .map_or(width_pt, |s| s.ext_x / 12700.0),
                    child_ext_y: spec
                        .filter(|s| s.ext_y > 0.0)
                        .map_or(height_pt, |s| s.ext_y / 12700.0),
                    rotation_degrees: 0.0,
                    flip_h: false,
                    flip_v: false,
                });
                for (source_index, child) in children.iter_mut().enumerate() {
                    let (x, y, w, h, rotation, flip_h, flip_v) = match child {
                        DocRun::Shape(shape) => {
                            shape.anchor_acquisition = None;
                            shape.z_order = source_index as u32;
                            shape.anchor_x_relative_from = Some("column".into());
                            shape.anchor_y_relative_from = Some("paragraph".into());
                            shape.group_width_pt = None;
                            shape.group_height_pt = None;
                            (
                                &mut shape.anchor_x_pt,
                                &mut shape.anchor_y_pt,
                                &mut shape.width_pt,
                                &mut shape.height_pt,
                                &mut shape.rotation,
                                &mut shape.flip_h,
                                &mut shape.flip_v,
                            )
                        }
                        DocRun::Image(image) => {
                            image.anchor_acquisition = None;
                            image.anchor_x_relative_from = Some("column".into());
                            image.anchor_y_relative_from = Some("paragraph".into());
                            (
                                &mut image.anchor_x_pt,
                                &mut image.anchor_y_pt,
                                &mut image.width_pt,
                                &mut image.height_pt,
                                &mut image.rotation,
                                &mut image.flip_h,
                                &mut image.flip_v,
                            )
                        }
                        _ => unreachable!("WPG walkers emit shapes and images"),
                    };
                    // Walkers already applied the authored group hierarchy. This
                    // wp:extent frame is only a coordinate-space adapter, not
                    // another authored group (Annex L §L.4.7.4).
                    let rect = frame.apply_rect(DrawingRect {
                        x: *x,
                        y: *y,
                        width: *w,
                        height: *h,
                        rotation_degrees: *rotation,
                        flip_h: *flip_h,
                        flip_v: *flip_v,
                    });
                    *x = rect.x;
                    *y = rect.y;
                    *w = rect.width;
                    *h = rect.height;
                    *rotation = rect.rotation_degrees;
                    *flip_h = rect.flip_h;
                    *flip_v = rect.flip_v;
                }
                if !children.is_empty() {
                    let group_rotation = group_xfrm(wgp)
                        .and_then(|xfrm| xfrm.attribute("rot"))
                        .and_then(|rot| rot.parse::<i64>().ok())
                        .map(|rot| rot as f64 / 60000.0)
                        .filter(|degrees| *degrees != 0.0);
                    return vec![DocRun::Shape(Box::new(ShapeRun {
                        inline: true,
                        inline_object_origin: Some(InlineObjectOrigin::DrawingMl),
                        inline_group_rotation: group_rotation,
                        width_pt,
                        height_pt,
                        text_box_content: vec![TextBoxBlockWire::Body(BodyElement::Paragraph(
                            Box::new(DocParagraph {
                                alignment: "left".into(),
                                runs: children,
                                ..DocParagraph::default()
                            }),
                        ))],
                        ..ShapeRun::default()
                    }))];
                }
            }
            return vec![];
        }
        // ECMA-376 §20.4.2.8: wp:inline contains an arbitrary DrawingML
        // graphic, not only a picture. Word emits WPS text panels as a direct
        // `<wps:wsp>` payload (for example section-label rectangles). Parse it
        // through the same shape grammar as an anchored WPS object, but keep it
        // in paragraph flow: no anchor-acquisition wire, wrap metadata, or page
        // positioning. Inline placement is resolved later from the paragraph
        // pen, so anchor-relative flags remain false just like an inline image.
        let direct_wps_payload = inline_wps_payload(container);
        if let (Some(wsp), Some((width_pt, height_pt))) =
            (direct_wps_payload, drawing_extent_points(container))
        {
            if let Some(mut shape) = parse_wsp_shape(
                style_map,
                num_map,
                wsp,
                theme,
                media_map,
                chart_map,
                rel_map,
                depth,
                0.0,
                false,
                0.0,
                false,
                &AnchorMeta::default(),
                None,
                None,
                0,
            ) {
                // §20.4.2.7: wp:extent is the final outer size of the inline
                // object. The WPS a:xfrm remains the shape's internal geometry;
                // it must not dictate paragraph advance or final paint bounds.
                shape.width_pt = width_pt;
                shape.height_pt = height_pt;
                shape.inline = true;
                shape.inline_object_origin = Some(InlineObjectOrigin::DrawingMl);
                return vec![DocRun::Shape(Box::new(shape))];
            }
        }
        // Resolve the picture's blip + `<wp:extent>` natural size. The Microsoft
        // 2016 SVG extension is handled inside `resolve_inline_blip` →
        // `resolve_blip_urls` (prefer the vector original, keep the raster as a
        // fallback so an svg-only picture is never dropped). The whole element is
        // dropped only if NEITHER a blip nor a parseable extent resolves.
        let InlineBlip {
            image_path,
            mime_type,
            svg_image_path,
            src_rect,
            duotone,
            blip_effects,
            alpha,
            width_pt,
            height_pt,
            rotation,
            flip_h,
            flip_v,
            outline,
            geometry,
        } = match resolve_inline_blip(container, media_map, theme) {
            Some(b) => b,
            None => {
                return unavailable_drawing_run(container, None)
                    .into_iter()
                    .collect()
            }
        };
        return vec![DocRun::Image(Box::new(ImageRun {
            inline_object_font_facts: None,
            inline_position: None,
            inline_object_origin: Some(InlineObjectOrigin::DrawingMl),
            inline_effect_extent: None,
            image_path,
            mime_type,
            svg_image_path,
            src_rect,
            width_pt,
            height_pt,
            rotation,
            flip_h,
            flip_v,
            anchor: false,
            anchor_x_pt: 0.0,
            anchor_y_pt: 0.0,
            anchor_x_from_margin: false,
            anchor_y_from_para: false,
            color_replace_from: None,
            duotone,
            blip_effects,
            alpha,
            wrap_mode: None,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
            wrap_side: None,
            // Inline image: not a float, so the overlap constraint is moot.
            // Carry the spec no-constraint value (true).
            allow_overlap: true,
            // Inline images have no wp:align (positionH/V is anchor-only).
            anchor_x_align: None,
            anchor_y_align: None,
            // Inline images have no positionH/V at all; relativeFrom is
            // anchor-only (ECMA-376 §20.4.3.2/§20.4.3.5).
            anchor_x_relative_from: None,
            anchor_y_relative_from: None,
            anchor_acquisition: None,
            list_label: None,
            outline,
            geometry,
        }))];
    }

    // ── Anchor image/shape ─────────────────────────────────
    let container = drawing_container;
    // §20.4.2.5 — a `<wp:docPr hidden="1">` anchored drawing is not rendered.
    // Suppressing it also drops its wrap band (the minimal skip; matching how a
    // hidden pptx/xlsx shape simply does not exist).
    if drawing_container_hidden(container) {
        return vec![];
    }

    // Parse positionH / positionV with relativeFrom
    let (pos_x, x_from_margin, x_align) = parse_anchor_pos_h(&container);
    let (pos_y, y_from_para, y_align) = parse_anchor_pos_v(&container);
    let (pct_h, pct_v, rel_h, rel_v) = parse_anchor_pct_pos(&container);
    let (size_w_pct, size_h_pct, size_w_rel, size_h_rel) = parse_anchor_size_rel(&container);
    let anchor_meta = parse_anchor_wrap(&container);
    let anchor_acquisition = parse_anchor_acquisition_wire(&container);
    // ECMA-376 §20.4.2.3 wp:anchor/@relativeHeight — stacking order among
    // floating drawings. Word emits large values here for front-layer shapes;
    // lower values paint first, higher values paint on top.
    let anchor_z_order = container
        .attribute("relativeHeight")
        .and_then(|v| v.parse::<u32>().ok())
        .unwrap_or(0);

    // behindDoc="1" flag — renderer uses this to draw shapes before text
    let behind_doc = attr_flag(&container, "behindDoc").unwrap_or(false);

    let apply_pos_meta = |shp: &mut ShapeRun| {
        shp.anchor_x_align = x_align.clone();
        shp.anchor_y_align = y_align.clone();
        shp.pct_pos_h = pct_h;
        shp.pct_pos_v = pct_v;
        shp.anchor_x_relative_from = rel_h.clone();
        shp.anchor_y_relative_from = rel_v.clone();
        shp.width_pct = size_w_pct;
        shp.height_pct = size_h_pct;
        shp.width_relative_from = size_w_rel.clone();
        shp.height_relative_from = size_h_rel.clone();
        // Float-wrap metadata so an anchored wrap-shape reserves the same
        // exclusion band an anchored image would (ECMA-376 §20.4.2.16/.17). The
        // wrap_mode itself is already set from `anchor_meta` inside
        // parse_wsp_shape; here we carry the dist* padding and wrapText side that
        // the renderer needs to build the FloatRect (and to displace the shape
        // around blocking floats), exactly mirroring the ImageRun path.
        shp.dist_top = anchor_meta.dist_top;
        shp.dist_bottom = anchor_meta.dist_bottom;
        shp.dist_left = anchor_meta.dist_left;
        shp.dist_right = anchor_meta.dist_right;
        shp.wrap_side = anchor_meta.wrap_side.clone();
    };

    // ECMA-376 §20.4.2.3 (`<wp:anchor>`) + §21.2 (chart) — a floating chart.
    // Wired identically to the inline chart path above (`<a:graphicData
    // uri=".../chart">` wrapping a `<c:chart r:id>` child; the modern chartex
    // uri `.../2014/chartex` is accepted the same way), only the enclosing
    // container is `<wp:anchor>`. Detect it BEFORE the wgp/wsp/blip fallbacks —
    // a chart graphicData has no `<a:blip>`, so without this it would fall all
    // the way through to `resolve_inline_blip` and silently drop (issue #752).
    // The ChartRun carries the full position and wrap metadata parsed above,
    // exactly like the anchor ImageRun path, so the renderer can position the
    // chart and reserve its text-wrap exclusion band with picture parity.
    if let Some(graphic_data) = drawing_graphic_data(container) {
        let is_chart = graphic_data.attribute("uri").is_some_and(|uri| {
            uri.contains("drawingml/2006/chart")
                || uri.contains("chartex")
                || uri.contains("chartEx")
        });
        if is_chart {
            if let Some(chart_node) =
                story_bounded_descendants(graphic_data).find(|n| n.tag_name().name() == "chart")
            {
                let rid = attr_ns(
                    &chart_node,
                    relationships::TRANSITIONAL,
                    relationships::STRICT,
                    "id",
                );
                // Same `<wp:extent>` (cx/cy EMU → pt) contract as the inline
                // chart path. Charge and clone only when the drawing retains it.
                if let Some((width_pt, height_pt)) = drawing_extent_points(container) {
                    if let Some(chart) = rid.and_then(|rid| chart_map.clone_for_drawing(rid)) {
                        return vec![DocRun::Chart(Box::new(ChartRun {
                            inline_effect_extent: None,
                            chart,
                            width_pt,
                            height_pt,
                            anchor: true,
                            anchor_x_pt: pos_x,
                            anchor_y_pt: pos_y,
                            anchor_x_from_margin: x_from_margin,
                            anchor_y_from_para: y_from_para,
                            wrap_mode: anchor_meta.wrap_mode.clone(),
                            dist_top: anchor_meta.dist_top,
                            dist_bottom: anchor_meta.dist_bottom,
                            dist_left: anchor_meta.dist_left,
                            dist_right: anchor_meta.dist_right,
                            wrap_side: anchor_meta.wrap_side.clone(),
                            allow_overlap: anchor_meta.allow_overlap,
                            anchor_x_align: x_align.clone(),
                            anchor_y_align: y_align.clone(),
                            anchor_x_relative_from: rel_h.clone(),
                            anchor_y_relative_from: rel_v.clone(),
                            anchor_acquisition: Some(anchor_acquisition.clone()),
                            inline_position: None,
                        }))];
                    }
                }
            }
        }
    }

    // Check for wgp (Word Graphics Group) — expands to multiple per-element
    // entries. Only this drawing's own payload is searched: a group inside a
    // text box story belongs to the nested drawing (ECMA-376 §20.1.2.2.17).
    if let Some(wgp) = drawing_payload_nodes(container).find(|n| n.tag_name().name() == "wgp") {
        let mut out: Vec<DocRun> = Vec::new();
        let group_metadata = anchor_group_metadata_index(wgp);
        let mut images = parse_wgp_images_with_metadata(
            wgp,
            media_map,
            theme,
            pos_x,
            x_from_margin,
            pos_y,
            y_from_para,
            &anchor_meta,
            &group_metadata,
        );
        let mut shapes = parse_wgp_shapes_with_metadata(
            style_map,
            num_map,
            wgp,
            theme,
            media_map,
            chart_map,
            rel_map,
            depth,
            pos_x,
            x_from_margin,
            pos_y,
            y_from_para,
            &anchor_meta,
            anchor_z_order,
            &group_metadata,
        );
        for mut img in images.drain(..) {
            let group = img.anchor_acquisition.take().and_then(|facts| facts.group);
            let mut facts = anchor_acquisition.clone();
            facts.group = group;
            img.anchor_acquisition = Some(facts);
            out.push(DocRun::Image(Box::new(img)));
        }
        for mut shp in shapes.drain(..) {
            shp.behind_doc = behind_doc;
            apply_pos_meta(&mut shp);
            let group = shp.anchor_acquisition.take().and_then(|facts| facts.group);
            let mut facts = anchor_acquisition.clone();
            facts.group = group;
            shp.anchor_acquisition = Some(facts);
            out.push(DocRun::Shape(Box::new(shp)));
        }
        return out;
    }

    // wps:wsp directly under the anchor (no wgp wrapper)
    if let Some(wsp) = drawing_payload_nodes(container).find(|n| n.tag_name().name() == "wsp") {
        if let Some(mut shp) = parse_wsp_shape(
            style_map,
            num_map,
            wsp,
            theme,
            media_map,
            chart_map,
            rel_map,
            depth,
            pos_x,
            x_from_margin,
            pos_y,
            y_from_para,
            &anchor_meta,
            None,
            None,
            anchor_z_order,
        ) {
            shp.behind_doc = behind_doc;
            apply_pos_meta(&mut shp);
            shp.anchor_acquisition = Some(anchor_acquisition.clone());
            return vec![DocRun::Shape(Box::new(shp))];
        }
    }

    // Regular single-blip anchor. The wgp/wsp branches above returned early, so
    // the anchor holds exactly one picture; resolve its blip + `<wp:extent>`
    // natural size (SVG-extension handling and the drop-if-unresolvable contract
    // live in `resolve_inline_blip`).
    let InlineBlip {
        image_path,
        mime_type,
        svg_image_path,
        src_rect,
        duotone,
        blip_effects,
        alpha,
        width_pt,
        height_pt,
        rotation,
        flip_h,
        flip_v,
        outline,
        geometry,
    } = match resolve_inline_blip(container, media_map, theme) {
        Some(b) => b,
        None => {
            return unavailable_drawing_run(container, Some(anchor_acquisition))
                .into_iter()
                .collect()
        }
    };
    vec![DocRun::Image(Box::new(ImageRun {
        inline_object_font_facts: None,
        inline_position: None,
        inline_object_origin: None,
        inline_effect_extent: None,
        image_path,
        mime_type,
        svg_image_path,
        src_rect,
        width_pt,
        height_pt,
        rotation,
        flip_h,
        flip_v,
        anchor: true,
        anchor_x_pt: pos_x,
        anchor_y_pt: pos_y,
        anchor_x_from_margin: x_from_margin,
        anchor_y_from_para: y_from_para,
        color_replace_from: None,
        duotone,
        blip_effects,
        alpha,
        wrap_mode: anchor_meta.wrap_mode.clone(),
        dist_top: anchor_meta.dist_top,
        dist_bottom: anchor_meta.dist_bottom,
        dist_left: anchor_meta.dist_left,
        dist_right: anchor_meta.dist_right,
        wrap_side: anchor_meta.wrap_side.clone(),
        allow_overlap: anchor_meta.allow_overlap,
        // ECMA-376 §20.4.3.1 wp:align (positionH/V). Mirrors the ShapeRun
        // `apply_pos_meta` path so a `<wp:align>center</wp:align>` anchor image
        // is centered within its relativeFrom container instead of pinned to
        // the discarded posOffset. `None` falls back to the offset path.
        anchor_x_align: x_align.clone(),
        anchor_y_align: y_align.clone(),
        // ECMA-376 §20.4.3.2 `<wp:positionH/@relativeFrom>` / §20.4.3.5
        // `<wp:positionV/@relativeFrom>` — the raw container string
        // ("page" | "margin" | "topMargin" | "leftMargin" | "paragraph" …).
        // Mirrors `apply_pos_meta` for ShapeRun. The renderer routes this
        // through `xContainer` / `yContainer` so e.g. `relativeFrom="margin"`
        // + `align="top"` pins the image to the body's top content margin
        // instead of the page top. `None` falls back to the legacy
        // `anchor_*_from_*` boolean hints.
        anchor_x_relative_from: rel_h.clone(),
        anchor_y_relative_from: rel_v.clone(),
        anchor_acquisition: Some(anchor_acquisition),
        list_label: None,
        outline,
        geometry,
    }))]
}

// ===== ECMA-376 §20.4.3.2 / §20.4.3.5 — wp:positionH/V @relativeFrom on
// anchor images =====
//
// Pins that the parser threads the raw `<wp:positionH>` / `<wp:positionV>`
// `@relativeFrom` string ("page", "margin", "topMargin", "leftMargin", …) into
// `ImageRun::anchor_x_relative_from` / `anchor_y_relative_from`. The renderer
// then routes this through `xContainer` / `yContainer` so e.g.
// `relativeFrom="margin"` + `<wp:align>top</wp:align>` pins the image to the
// body's top content margin instead of the page top (the sample-11 "image
// arrow overflows into the top page margin" bug).
//
// `parse_inline_drawing` is private; build the smallest XML that reaches it
// through `parse()`, matching the pattern used by the svg_blip end-to-end
// tests in picture.rs.
#[cfg(test)]
mod anchor_image_relative_from_tests {
    use super::*;
    use std::io::Cursor;

    fn parse_inline_drawing(
        style_map: &StyleMap,
        node: roxmltree::Node,
        media_map: &HashMap<String, String>,
        chart_map: &ChartMap,
        theme: &ThemeColors,
    ) -> Vec<DocRun> {
        let mut num_map = NumberingMap::default();
        let mut diagnostics = Vec::new();
        super::parse_inline_drawing(
            style_map,
            &mut num_map,
            node,
            media_map,
            chart_map,
            &HashMap::new(),
            theme,
            DepthGuard::root(),
            &mut diagnostics,
            &|_| {},
        )
    }

    // Tiny valid PNG (1x1) so resolve_inline_blip's extent+blip contract holds.
    const PNG_1X1: &[u8] = &[
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F,
        0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00,
        0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49,
        0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];

    fn build_docx(body_inner: &str) -> Vec<u8> {
        use zip::write::SimpleFileOptions;
        let document_xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body_inner}</w:body></w:document>"#
        );
        let rels_xml = r#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdPng" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>"#;
        let mut buf = Vec::new();
        {
            let mut zw = zip::ZipWriter::new(Cursor::new(&mut buf));
            crate::parser::write_test_content_types(&mut zw);
            let opts = SimpleFileOptions::default();
            let mut put = |name: &str, bytes: &[u8]| {
                use std::io::Write;
                zw.start_file(name, opts).unwrap();
                zw.write_all(bytes).unwrap();
            };
            put("word/document.xml", document_xml.as_bytes());
            put("word/_rels/document.xml.rels", rels_xml.as_bytes());
            put("word/media/image1.png", PNG_1X1);
            zw.finish().unwrap();
        }
        buf
    }

    fn build_docx_without_media(body_inner: &str) -> Vec<u8> {
        use zip::write::SimpleFileOptions;
        let document_xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body_inner}</w:body></w:document>"#
        );
        let rels_xml = r#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdPng" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/missing.png"/>
</Relationships>"#;
        let mut buf = Vec::new();
        {
            let mut zw = zip::ZipWriter::new(Cursor::new(&mut buf));
            crate::parser::write_test_content_types(&mut zw);
            let opts = SimpleFileOptions::default();
            let mut put = |name: &str, bytes: &[u8]| {
                use std::io::Write;
                zw.start_file(name, opts).unwrap();
                zw.write_all(bytes).unwrap();
            };
            put("word/document.xml", document_xml.as_bytes());
            put("word/_rels/document.xml.rels", rels_xml.as_bytes());
            zw.finish().unwrap();
        }
        buf
    }

    fn first_image(doc: &Document) -> &ImageRun {
        doc.body
            .iter()
            .find_map(|el| match el {
                BodyElement::Paragraph(p) => p.runs.iter().find_map(|r| match r {
                    DocRun::Image(im) => Some(im),
                    _ => None,
                }),
                _ => None,
            })
            .expect("expected one anchor image")
    }

    fn first_shape(doc: &Document) -> &ShapeRun {
        doc.body
            .iter()
            .find_map(|el| match el {
                BodyElement::Paragraph(p) => p.runs.iter().find_map(|r| match r {
                    DocRun::Shape(s) => Some(s.as_ref()),
                    _ => None,
                }),
                _ => None,
            })
            .expect("expected one anchor shape")
    }

    fn first_anchor_host(doc: &Document) -> &AnchorHostMetrics {
        doc.body
            .iter()
            .find_map(|el| match el {
                BodyElement::Paragraph(p) => p.runs.iter().find_map(|r| match r {
                    DocRun::AnchorHost(host) => Some(host),
                    _ => None,
                }),
                _ => None,
            })
            .expect("expected one anchor host")
    }

    fn first_unavailable_drawing(doc: &Document) -> &UnavailableDrawingRun {
        doc.body
            .iter()
            .find_map(|el| match el {
                BodyElement::Paragraph(p) => p.runs.iter().find_map(|run| match run {
                    DocRun::UnavailableDrawing(drawing) => Some(drawing.as_ref()),
                    _ => None,
                }),
                _ => None,
            })
            .expect("expected one unavailable drawing")
    }

    fn nested_drawing_container(anchor: bool, outer: bool, payload: &str) -> String {
        let (cx, cy, id) = if outer {
            (2540000, 1270000, 1)
        } else {
            (254000, 127000, 2)
        };
        let extent = format!(r#"<wp:extent cx="{cx}" cy="{cy}"/>"#);
        let graphic = format!(
            r#"<wp:docPr id="{id}" name="Drawing {id}"/><wp:cNvGraphicFramePr/><a:graphic>{payload}</a:graphic>"#
        );
        if anchor {
            let (x, y, wrap) = if outer {
                (889000, 1016000, r#"<wp:wrapSquare wrapText="bothSides"/>"#)
            } else {
                (381000, 508000, "<wp:wrapNone/>")
            };
            format!(
                r#"<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{id}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
              <wp:simplePos x="0" y="0"/>
              <wp:positionH relativeFrom="page"><wp:posOffset>{x}</wp:posOffset></wp:positionH>
              <wp:positionV relativeFrom="page"><wp:posOffset>{y}</wp:posOffset></wp:positionV>
              {extent}{wrap}{graphic}</wp:anchor>"#
            )
        } else {
            format!("<wp:inline>{extent}{graphic}</wp:inline>")
        }
    }

    fn nested_drawing_body(outer_anchor: bool, inner_anchor: bool) -> String {
        let image = nested_drawing_container(
            inner_anchor,
            false,
            r#"
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
            <pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="Inner image"/><pic:cNvPicPr/></pic:nvPicPr>
              <pic:blipFill><a:blip r:embed="rIdPng"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
              <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
            </pic:pic>
          </a:graphicData>"#,
        );
        let shape = nested_drawing_container(
            outer_anchor,
            true,
            &format!(
                r#"
          <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:wsp><wps:cNvSpPr txBox="1"/>
              <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>
              <wps:txbx><w:txbxContent><w:p>
                <w:r><w:t>Before image</w:t></w:r><w:r><w:drawing>{image}</w:drawing></w:r><w:r><w:t>After image</w:t></w:r>
              </w:p></w:txbxContent></wps:txbx><wps:bodyPr><a:noAutofit/></wps:bodyPr>
            </wps:wsp>
          </a:graphicData>"#
            ),
        );
        format!(
            r#"<w:p><w:r><w:drawing
          xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
          xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          {shape}</w:drawing></w:r></w:p>"#
        )
    }

    fn assert_nested_drawing(outer_anchor: bool, inner_anchor: bool) {
        let doc = parse_from_bytes(&build_docx(&nested_drawing_body(
            outer_anchor,
            inner_anchor,
        )))
        .expect("nested drawing document parses");
        let [BodyElement::Paragraph(host)] = doc.body.as_slice() else {
            panic!("expected one drawing paragraph");
        };
        let drawings: Vec<_> = host
            .runs
            .iter()
            .filter(|run| !matches!(run, DocRun::AnchorHost(_)))
            .collect();
        let [DocRun::Shape(shape)] = drawings.as_slice() else {
            panic!("expected outer textbox, got {drawings:?}");
        };
        assert_eq!(shape.inline, !outer_anchor);
        assert_eq!((shape.width_pt, shape.height_pt), (200.0, 100.0));
        if outer_anchor {
            assert_eq!((shape.anchor_x_pt, shape.anchor_y_pt), (70.0, 80.0));
            assert_eq!(shape.wrap_mode.as_deref(), Some("square"));
            assert_eq!(shape.anchor_x_relative_from.as_deref(), Some("page"));
            assert_eq!(shape.anchor_y_relative_from.as_deref(), Some("page"));
        } else {
            assert!(shape.anchor_acquisition.is_none());
        }
        let [TextBoxBlockWire::Body(BodyElement::Paragraph(paragraph))] =
            shape.text_box_content.as_slice()
        else {
            panic!("expected retained textbox paragraph");
        };
        let content: Vec<_> = paragraph
            .runs
            .iter()
            .filter(|run| !matches!(run, DocRun::AnchorHost(_)))
            .collect();
        let [DocRun::Text(before), DocRun::Image(image), DocRun::Text(after)] = content.as_slice()
        else {
            panic!("expected text, one image, text; got {content:?}");
        };
        assert_eq!(before.text, "Before image");
        assert_eq!(after.text, "After image");
        assert_eq!(image.image_path, "word/media/image1.png");
        assert_eq!((image.width_pt, image.height_pt), (20.0, 10.0));
        // word-story-anchor-inline: an anchored picture in the text box
        // story is the story's inline object, whatever its own container.
        assert!(!image.anchor);
        assert!(image.anchor_acquisition.is_none());
        assert_eq!(
            image.inline_object_origin,
            Some(InlineObjectOrigin::DrawingMl)
        );
    }

    #[test]
    fn inline_textbox_lays_nested_anchor_inline() {
        assert_nested_drawing(false, true);
    }

    #[test]
    fn nested_images_keep_their_own_inline_and_anchor_geometry() {
        for (outer_anchor, inner_anchor) in [(false, false), (true, false), (true, true)] {
            assert_nested_drawing(outer_anchor, inner_anchor);
        }
    }

    #[test]
    fn malformed_drawing_does_not_promote_a_nested_positioning_container() {
        for anchor in [false, true] {
            // Deliberately invalid CT_Drawing: a wrapper replaces its direct container.
            let body = nested_drawing_body(anchor, false);
            let tag = if anchor { "anchor" } else { "inline" };
            let body = body
                .replacen(&format!("<wp:{tag}"), &format!("<w:wrapper><wp:{tag}"), 1)
                .replace(
                    &format!("</wp:{tag}></w:drawing></w:r></w:p>"),
                    &format!("</wp:{tag}></w:wrapper></w:drawing></w:r></w:p>"),
                );
            let doc = parse_from_bytes(&build_docx(&body)).expect("malformed drawing is tolerated");
            let [BodyElement::Paragraph(paragraph)] = doc.body.as_slice() else {
                panic!("expected one paragraph");
            };
            assert!(
                paragraph.runs.is_empty(),
                "nested container must not become an outer drawing"
            );
        }
    }

    /// Body XML for an anchor image with the given `<wp:positionH>` and
    /// `<wp:positionV>` children (relativeFrom + align). Mirrors the shape
    /// produced by Word for the sample-11 left/right page arrows: `wrap=none`,
    /// `<wp:align>top</wp:align>`, `relativeFrom="margin"`.
    fn anchor_body(position_h: &str, position_v: &str) -> String {
        format!(
            r#"<w:p><w:r><w:drawing>
  <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             behindDoc="0" distT="0" distB="0" distL="0" distR="0"
             allowOverlap="1" relativeHeight="1">
    {position_h}
    {position_v}
    <wp:extent cx="304800" cy="304800"/>
    <wp:wrapNone/>
    <wp:docPr id="1" name="img"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill><a:blip r:embed="rIdPng"/></pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:anchor>
</w:drawing></w:r></w:p>"#
        )
    }

    /// ECMA-376 §20.4.3.5 — `<wp:positionV relativeFrom="margin"><wp:align>top
    /// </wp:align></wp:positionV>` must reach `ImageRun.anchor_y_relative_from`
    /// as the raw "margin" string AND `anchor_y_align="top"`. Without this the
    /// renderer falls back to relativeFrom=None ⇒ page band, and a "top" image
    /// lands at Y=0 (inside the page top margin) instead of Y=marginTop.
    #[test]
    fn anchor_position_v_margin_top_preserves_relative_from_margin() {
        let body = anchor_body(
            r#"<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>"#,
            r#"<wp:positionV relativeFrom="margin"><wp:align>top</wp:align></wp:positionV>"#,
        );
        let data = build_docx(&body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let img = first_image(&doc);
        assert_eq!(
            img.anchor_y_relative_from.as_deref(),
            Some("margin"),
            "raw positionV relativeFrom must reach ImageRun"
        );
        assert_eq!(img.anchor_y_align.as_deref(), Some("top"));
    }

    /// ECMA-376 §20.4.3.2 — same wiring on the horizontal axis. Mirror sanity.
    #[test]
    fn anchor_position_h_margin_left_preserves_relative_from_margin() {
        let body = anchor_body(
            r#"<wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>"#,
            r#"<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>"#,
        );
        let data = build_docx(&body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let img = first_image(&doc);
        assert_eq!(img.anchor_x_relative_from.as_deref(), Some("margin"));
        assert_eq!(img.anchor_x_align.as_deref(), Some("left"));
    }

    /// `relativeFrom="page"` must round-trip unchanged (the renderer relies on
    /// the distinction between "page" and "margin" to pick the container).
    #[test]
    fn anchor_position_relative_from_page_is_preserved() {
        let body = anchor_body(
            r#"<wp:positionH relativeFrom="page"><wp:align>center</wp:align></wp:positionH>"#,
            r#"<wp:positionV relativeFrom="page"><wp:align>center</wp:align></wp:positionV>"#,
        );
        let data = build_docx(&body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let img = first_image(&doc);
        assert_eq!(img.anchor_x_relative_from.as_deref(), Some("page"));
        assert_eq!(img.anchor_y_relative_from.as_deref(), Some("page"));
    }

    /// ECMA-376 §20.4.2.3 `wp:anchor/@relativeHeight` carries the drawing's
    /// stacking order. sample-33's board-plan paragraph contains several
    /// independent anchors where a later low-relativeHeight rectangle must paint
    /// below earlier high-relativeHeight marks.
    #[test]
    fn anchor_relative_height_surfaces_as_shape_z_order() {
        let body = r#"<w:p><w:r><w:drawing>
  <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
             behindDoc="0" relativeHeight="251651072">
    <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
    <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
    <wp:extent cx="127000" cy="127000"/>
    <wp:wrapNone/>
    <wp:docPr id="1" name="shape"/>
    <a:graphic><a:graphicData>
      <wps:wsp>
        <wps:spPr>
          <a:xfrm><a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm>
          <a:prstGeom prst="rect"/>
        </wps:spPr>
      </wps:wsp>
    </a:graphicData></a:graphic>
  </wp:anchor>
</w:drawing></w:r></w:p>"#;
        let data = build_docx(body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let shape = first_shape(&doc);
        assert_eq!(shape.z_order, 251651072);
        let private = shape
            .anchor_acquisition
            .as_ref()
            .expect("shape anchor facts");
        assert_eq!(private.behavior.relative_height, Some(251651072));
        assert_eq!(private.behavior.behind_doc, Some(false));
    }

    #[test]
    fn anchored_shape_serializes_independent_host_run_metrics() {
        let body = r#"<w:p><w:r>
  <w:rPr>
    <w:rFonts w:ascii="Arial" w:eastAsia="Yu Mincho"/>
    <w:b/><w:i/><w:sz w:val="40"/>
  </w:rPr>
  <w:drawing>
    <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
               xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
               behindDoc="0" relativeHeight="1">
      <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
      <wp:extent cx="127000" cy="127000"/>
      <wp:wrapNone/>
      <wp:docPr id="1" name="shape"/>
      <a:graphic><a:graphicData><wps:wsp><wps:spPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm>
        <a:prstGeom prst="rect"/>
      </wps:spPr></wps:wsp></a:graphicData></a:graphic>
    </wp:anchor>
  </w:drawing>
</w:r></w:p>"#;
        let data = build_docx(body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let json = serde_json::to_value(first_anchor_host(&doc)).expect("host serializes");

        assert_eq!(json["fontSize"], 20.0);
        assert_eq!(json["fontFamily"], "Arial");
        assert_eq!(json["fontFamilyEastAsia"], "Yu Mincho");
        assert_eq!(json["bold"], true);
        assert_eq!(json["italic"], true);
    }

    #[test]
    fn anchored_picture_gets_one_independent_host_run() {
        let body = anchor_body(
            r#"<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>"#,
            r#"<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>"#,
        );
        let doc = parse_from_bytes(&build_docx(&body)).expect("parse must succeed");
        let paragraph = doc
            .body
            .iter()
            .find_map(|el| match el {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .expect("paragraph");

        assert_eq!(
            paragraph
                .runs
                .iter()
                .filter(|r| matches!(r, DocRun::AnchorHost(_)))
                .count(),
            1
        );
        assert_eq!(
            first_anchor_host(&doc).anchor_occurrence_id.as_deref(),
            first_image(&doc)
                .anchor_acquisition
                .as_ref()
                .map(|facts| facts.occurrence_id.as_str()),
            "host and payload must share one structural anchor identity",
        );
        assert_eq!(
            paragraph
                .runs
                .iter()
                .filter(|r| matches!(r, DocRun::Image(_)))
                .count(),
            1
        );
    }

    #[test]
    fn unavailable_inline_picture_keeps_its_run_position() {
        // WORD_INLINE_OBJECT_POSITION: the placeholder takes the hosting run's
        // §17.3.2.24 position exactly as the available picture would.
        let body = r#"<w:p><w:r><w:rPr><w:position w:val="-10"/></w:rPr><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <wp:extent cx="304800" cy="304800"/>
    <wp:docPr id="1" name="img"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill><a:blip r:embed="rIdPng"/></pic:blipFill>
        <pic:spPr><a:xfrm rot="5400000" flipH="1"><a:off x="0" y="0"/><a:ext cx="304800" cy="304800"/></a:xfrm></pic:spPr>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#;
        let doc = parse_from_bytes(&build_docx_without_media(body))
            .expect("a dangling inline image relationship must not abort parsing");
        let drawing = first_unavailable_drawing(&doc);
        assert!(drawing.anchor_acquisition.is_none());
        assert_eq!(drawing.inline_position, Some(-5.0));
        // ...and the run's font facts that size an available picture's leading,
        // and the picture's own orientation.
        assert!(drawing.inline_object_font_facts.is_some());
        assert_eq!(
            (drawing.rotation, drawing.flip_h, drawing.flip_v),
            (90.0, true, false)
        );
    }

    #[test]
    fn unavailable_inline_chart_keeps_its_run_position() {
        // WORD_INLINE_OBJECT_EXACT_LINE: an inline chart moves with its
        // hosting run's §17.3.2.24 position like a picture, and so does its
        // placeholder.
        let body = r#"<w:p><w:r><w:rPr><w:position w:val="10"/></w:rPr><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <wp:extent cx="508000" cy="203200"/>
    <wp:docPr id="1" name="chart"/>
    <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
      <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdMissing"/>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#;
        let doc = parse_from_bytes(&build_docx_without_media(body))
            .expect("a dangling chart relationship must not abort parsing");
        let drawing = first_unavailable_drawing(&doc);
        assert_eq!(drawing.resource_kind, UnavailableDrawingResourceKind::Chart);
        assert_eq!(drawing.inline_position, Some(5.0));
    }

    #[test]
    fn unavailable_anchored_picture_keeps_anchor_host_and_acquisition_geometry() {
        let body = anchor_body(
            r#"<wp:positionH relativeFrom="page"><wp:posOffset>12700</wp:posOffset></wp:positionH>"#,
            r#"<wp:positionV relativeFrom="paragraph"><wp:posOffset>25400</wp:posOffset></wp:positionV>"#,
        );
        let doc = parse_from_bytes(&build_docx_without_media(&body))
            .expect("a dangling anchored image relationship must not abort parsing");
        let drawing = first_unavailable_drawing(&doc);
        let acquisition = drawing
            .anchor_acquisition
            .as_ref()
            .expect("anchored unavailable drawing must retain acquisition facts");
        let host = first_anchor_host(&doc);

        assert_eq!(drawing.resource_kind, UnavailableDrawingResourceKind::Image);
        assert!((drawing.width_pt - 24.0).abs() < 1e-6);
        assert!((drawing.height_pt - 24.0).abs() < 1e-6);
        assert_eq!(
            acquisition.horizontal.relative_from.as_deref(),
            Some("page")
        );
        assert_eq!(
            acquisition.vertical.relative_from.as_deref(),
            Some("paragraph")
        );
        assert_eq!(acquisition.extent.width_pt, Some(24.0));
        assert_eq!(acquisition.extent.height_pt, Some(24.0));
        assert_eq!(
            host.anchor_occurrence_id.as_deref(),
            Some(acquisition.occurrence_id.as_str())
        );
    }

    #[test]
    fn inline_effect_extent_is_recorded_on_inline_shapes_only() {
        for (container, expected) in [("inline", Some([0.5, 1.0, 1.5, 2.0])), ("anchor", None)] {
            let position = if container == "anchor" {
                r#"<wp:simplePos x="0" y="0"/>
                   <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
                   <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>"#
            } else {
                ""
            };
            let body = format!(
                r#"<w:p><w:r><w:drawing>
                  <wp:{container} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                    {position}<wp:extent cx="254000" cy="508000"/>
                    <wp:effectExtent l="6350" t="12700" r="19050" b="25400"/>
                    <wp:docPr id="1" name="Text box"/>
                    <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                      <wps:wsp><wps:spPr>
                        <a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="508000"/></a:xfrm>
                        <a:prstGeom prst="rect"/></wps:spPr>
                        <wps:txbx><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></wps:txbx>
                        <wps:bodyPr/>
                      </wps:wsp>
                    </a:graphicData></a:graphic>
                  </wp:{container}>
                </w:drawing></w:r></w:p>"#
            );
            let doc = parse_from_bytes(&build_docx_without_media(&body)).expect("WPS paragraph");
            let BodyElement::Paragraph(paragraph) = &doc.body[0] else {
                panic!("expected WPS paragraph");
            };
            let shape = paragraph
                .runs
                .iter()
                .find_map(|run| match run {
                    DocRun::Shape(shape) => Some(shape),
                    _ => None,
                })
                .expect("one shape");
            assert_eq!(shape.inline_effect_extent, expected, "{container}");
            assert_eq!(
                shape.inline_object_origin,
                (container == "inline").then_some(InlineObjectOrigin::DrawingMl)
            );
        }
    }

    /// word-story-anchor-inline: a `wp:anchor` inside a text box story
    /// (DrawingML or VML text box) is parsed as an inline object of its run;
    /// the same anchor in the body keeps its floating acquisition.
    #[test]
    fn grouped_vml_text_box_keeps_its_story_picture() {
        const NS: &str = r#"xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
        let picture = r#"<w:r><w:pict><v:shape id="vi" style="width:40pt;height:20pt"><v:imagedata r:id="rIdPng"/></v:shape></w:pict></w:r>"#;
        let text_box = format!(
            r#"<v:shape id="vtb" style="position:absolute;left:0;top:0;width:468;height:200"><v:textbox inset="0,0,0,0"><w:txbxContent><w:p>{picture}<w:r><w:t>G</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape>"#
        );
        let standalone = format!(
            r#"<w:p {NS}><w:r><w:pict>{}</w:pict></w:r></w:p>"#,
            text_box.replace(
                "left:0;top:0;width:468;height:200",
                "position:absolute;width:468pt;height:200pt"
            )
        );
        let grouped = format!(
            r#"<w:p {NS}><w:r><w:pict><v:group id="g" style="position:absolute;width:468pt;height:200pt" coordsize="468,200">{text_box}</v:group></w:pict></w:r></w:p>"#
        );
        for body in [standalone, grouped] {
            let doc = parse_from_bytes(&build_docx(&body)).expect("text box parses");
            let json = serde_json::to_string(&doc.body).unwrap();
            assert!(
                json.contains("word/media/"),
                "the story picture survives: {body}"
            );
            assert!(json.contains(r#""text":"G""#), "{body}");
        }
    }

    /// Inline, anchored and grouped pictures all carry their outline and
    /// geometry.
    #[test]
    fn every_drawingml_picture_carries_its_outline() {
        let picture = r#"<pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="p"/><pic:cNvPicPr/></pic:nvPicPr>
            <pic:blipFill><a:blip r:embed="rIdPng"/></pic:blipFill>
            <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="254000"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 8594"/></a:avLst></a:prstGeom>
            <a:ln><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln></pic:spPr></pic:pic>"#;
        let group = format!(
            r#"<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="254000"/><a:chOff x="0" y="0"/><a:chExt cx="508000" cy="254000"/></a:xfrm></wpg:grpSpPr>{picture}</wpg:wgp>"#
        );
        let extent = r#"<wp:extent cx="508000" cy="254000"/>"#;
        let anchor = r#"<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>"#;
        for (container, position, payload) in [
            ("inline", "", picture),
            ("anchor", anchor, picture),
            ("anchor", anchor, group.as_str()),
        ] {
            let body = format!(
                r#"<w:p><w:r><w:drawing><wp:{container} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">{position}{extent}<wp:wrapNone/><wp:docPr id="7" name="d"/><a:graphic><a:graphicData uri="u">{payload}</a:graphicData></a:graphic></wp:{container}></w:drawing></w:r></w:p>"#
            );
            let doc = parse_from_bytes(&build_docx(&body)).expect("the picture parses");
            let json = serde_json::to_string(&doc.body).unwrap();
            assert!(
                json.contains(r#""__outline":{"stroke":"00FF00","strokeWidth":0.75}"#),
                "{container}: {json}"
            );
            assert!(
                json.contains(
                    r#""__geometry":{"presetGeometry":"roundRect","adjValues":[8594.0]}"#
                ),
                "{container}: {json}"
            );
        }
    }

    #[test]
    fn text_box_story_anchors_flow_inline() {
        const NS: &str = r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            xmlns:v="urn:schemas-microsoft-com:vml""#;
        let anchored = |payload: &str, uri: &str| {
            format!(
                r#"<w:r><w:rPr><w:sz w:val="30"/></w:rPr><w:drawing><wp:anchor {NS} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">
                  <wp:simplePos x="0" y="0"/>
                  <wp:positionH relativeFrom="page"><wp:posOffset>3810000</wp:posOffset></wp:positionH>
                  <wp:positionV relativeFrom="page"><wp:posOffset>3810000</wp:posOffset></wp:positionV>
                  <wp:extent cx="508000" cy="254000"/><wp:effectExtent l="0" t="12700" r="0" b="0"/>
                  <wp:wrapSquare wrapText="bothSides"/><wp:docPr id="7" name="d"/>
                  <a:graphic><a:graphicData uri="{uri}">{payload}</a:graphicData></a:graphic>
                </wp:anchor></w:drawing></w:r>"#
            )
        };
        let picture = anchored(
            r#"<pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="p"/><pic:cNvPicPr/></pic:nvPicPr>
               <pic:blipFill><a:blip r:embed="rIdPng"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
               <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic>"#,
            "http://schemas.openxmlformats.org/drawingml/2006/picture",
        );
        let rectangle = anchored(
            r#"<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="254000"/></a:xfrm>
               <a:prstGeom prst="rect"/></wps:spPr><wps:bodyPr/></wps:wsp>"#,
            "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
        );
        let story = format!(r#"<w:p>{picture}{rectangle}<w:r><w:t>Ab</w:t></w:r></w:p>"#);
        let vml_picture = r#"<w:r><w:pict><v:shape id="vi" style="position:absolute;margin-left:300pt;width:40pt;height:20pt"><v:imagedata r:id="rIdPng"/></v:shape></w:pict></w:r>"#;
        let drawingml_box = anchored(
            &format!(
                r#"<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="254000"/></a:xfrm>
                   <a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>{story}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"#
            ),
            "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
        );
        let vml_box = format!(
            r#"<w:r><w:pict><v:shape {NS} id="vtb" style="position:absolute;margin-top:30pt;width:468pt;height:200pt">
               <v:textbox inset="0,0,0,0"><w:txbxContent>{story}<w:p>{vml_picture}<w:r><w:t>V</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>"#
        );
        let body = format!(r#"{story}<w:p>{drawingml_box}</w:p><w:p {NS}>{vml_box}</w:p>"#)
            .replace("<w:p>", &format!("<w:p {NS}>"));
        let doc = parse_from_bytes(&build_docx(&body)).expect("text box anchors parse");
        let paragraph_runs = |element: &BodyElement| match element {
            BodyElement::Paragraph(paragraph) => paragraph.runs.clone(),
            _ => panic!("expected a paragraph"),
        };
        // Body control: the same anchors float.
        let body_runs = paragraph_runs(&doc.body[0]);
        assert!(matches!(body_runs[0], DocRun::AnchorHost(_)));
        assert!(body_runs
            .iter()
            .any(|run| matches!(run, DocRun::Image(image) if image.anchor)));
        assert!(body_runs
            .iter()
            .any(|run| matches!(run, DocRun::Shape(shape) if !shape.inline)));
        for (index, label) in [(1, "DrawingML text box"), (2, "VML text box")] {
            let host = paragraph_runs(&doc.body[index]);
            let text_box = host
                .iter()
                .find_map(|run| match run {
                    DocRun::Shape(shape) if !shape.text_box_content.is_empty() => Some(shape),
                    _ => None,
                })
                .unwrap_or_else(|| panic!("{label}: text box shape"));
            let TextBoxBlockWire::Body(BodyElement::Paragraph(paragraph)) =
                &text_box.text_box_content[0]
            else {
                panic!("{label}: story paragraph");
            };
            assert!(
                !paragraph
                    .runs
                    .iter()
                    .any(|run| matches!(run, DocRun::AnchorHost(_))),
                "{label}: no floating host character"
            );
            let image = paragraph
                .runs
                .iter()
                .find_map(|run| match run {
                    DocRun::Image(image) => Some(image),
                    _ => None,
                })
                .unwrap_or_else(|| panic!("{label}: picture"));
            assert!(!image.anchor, "{label}: picture flows inline");
            assert!(image.anchor_acquisition.is_none(), "{label}");
            assert_eq!(
                image.inline_object_origin,
                Some(InlineObjectOrigin::DrawingMl)
            );
            assert_eq!(
                image.inline_effect_extent,
                Some([0.0, 1.0, 0.0, 0.0]),
                "{label}"
            );
            assert_eq!((image.width_pt, image.height_pt), (40.0, 20.0));
            assert_eq!(
                image
                    .inline_object_font_facts
                    .as_ref()
                    .and_then(|facts| facts.font_size),
                Some(15.0),
                "{label}: the hosting run sizes the inline object's line"
            );
            let shape = paragraph
                .runs
                .iter()
                .find_map(|run| match run {
                    DocRun::Shape(shape) => Some(shape),
                    _ => None,
                })
                .unwrap_or_else(|| panic!("{label}: rectangle"));
            assert!(shape.inline, "{label}: rectangle flows inline");
            assert!(shape.anchor_acquisition.is_none(), "{label}");
            assert_eq!((shape.width_pt, shape.height_pt), (40.0, 20.0));
        }
        // A VML picture inside the VML text box belongs to the story: the
        // text box keeps its text and the picture stays one of its runs.
        let host = paragraph_runs(&doc.body[2]);
        let text_box = host
            .iter()
            .find_map(|run| match run {
                DocRun::Shape(shape) if !shape.text_box_content.is_empty() => Some(shape),
                _ => None,
            })
            .expect("VML text box survives its nested picture");
        assert!(!host.iter().any(|run| matches!(run, DocRun::Image(_))));
        let TextBoxBlockWire::Body(BodyElement::Paragraph(last)) =
            text_box.text_box_content.last().unwrap()
        else {
            panic!("VML picture paragraph");
        };
        assert!(last.runs.iter().any(|run| matches!(run, DocRun::Image(_))));
        assert!(last
            .runs
            .iter()
            .any(|run| matches!(run, DocRun::Text(text) if text.text == "V")));
    }

    #[test]
    fn inline_vml_font_facts_follow_applied_style_then_drawing_run() {
        // §17.7.2: the paragraph mark's direct size does not replace the
        // formatting inherited by its drawing run. Direct run rPr wins next.
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults>
          <w:style w:type="paragraph" w:styleId="Other"><w:name w:val="Other"/><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="40"/></w:rPr></w:style>
        </w:styles>"#,
        );
        for (direct, expected_size, expected_face) in [
            ("", 20.0, "Arial"),
            (
                r#"<w:rPr><w:rFonts w:ascii="Courier New"/><w:sz w:val="60"/></w:rPr>"#,
                30.0,
                "Courier New",
            ),
        ] {
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml"><w:body>
              <w:p><w:pPr><w:pStyle w:val="Other"/><w:rPr><w:sz w:val="20"/></w:rPr></w:pPr>
                <w:r>{direct}<w:pict><v:shape style="width:80pt;height:40pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>
              </w:p></w:body></w:document>"#
            );
            let xml = XmlDoc::parse(&xml).unwrap();
            let body = xml
                .root_element()
                .children()
                .find(|n| n.has_tag_name((W_NS, "body")))
                .unwrap();
            let elements = parse_body_elements(
                body,
                &styles,
                &mut NumberingMap::default(),
                &HashMap::new(),
                &ChartMap::default(),
                &HashMap::new(),
                &ThemeColors::default(),
                &HashMap::new(),
            );
            let wire = serde_json::to_value(&elements).unwrap();
            let facts = &wire[0]["runs"][0]["__inlineObjectFontFacts"];
            assert_eq!(facts["fontSize"].as_f64(), Some(expected_size), "{wire}");
            assert_eq!(facts["fontFamily"].as_str(), Some(expected_face));
        }
    }

    #[test]
    fn inline_object_run_facts_carry_the_run_position() {
        // ECMA-376 §17.3.2.24: the hosting run's raise/lower travels with an
        // inline object (VML picture here); an unpositioned run carries none.
        let styles = StyleMap::parse(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#,
        );
        for (rpr, expected) in [
            (r#"<w:rPr><w:position w:val="-30"/></w:rPr>"#, Some(-15.0)),
            (r#"<w:rPr><w:position w:val="0"/></w:rPr>"#, None),
            ("", None),
        ] {
            let xml = format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>
              <w:p><w:r>{rpr}<w:pict><v:shape style="width:40pt;height:16pt"><v:imagedata r:id="rId1"/></v:shape></w:pict></w:r></w:p></w:body></w:document>"#
            );
            let xml = XmlDoc::parse(&xml).unwrap();
            let body = xml
                .root_element()
                .children()
                .find(|n| n.has_tag_name((W_NS, "body")))
                .unwrap();
            let mut media = HashMap::new();
            media.insert("rId1".to_string(), "word/media/image1.png".to_string());
            let elements = parse_body_elements(
                body,
                &styles,
                &mut NumberingMap::default(),
                &media,
                &ChartMap::default(),
                &HashMap::new(),
                &ThemeColors::default(),
                &HashMap::new(),
            );
            let wire = serde_json::to_value(&elements).unwrap();
            let run = wire[0]["runs"]
                .as_array()
                .unwrap()
                .iter()
                .find(|run| run["type"] == "image")
                .unwrap_or_else(|| panic!("{wire}"));
            assert_eq!(run["__inlinePosition"].as_f64(), expected, "{wire}");
        }
    }

    #[test]
    fn inline_minimum_origin_excludes_relative_vml_and_wordart() {
        for (position, payload, expected) in [
            (
                "",
                "<v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox>",
                true,
            ),
            (
                "position:relative;",
                "<v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox>",
                false,
            ),
            ("", r#"<v:textpath string="WordArt"/>"#, false),
            (
                "",
                r#"<v:textpath on="t" string="WordArt"/><v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox>"#,
                false,
            ),
            (
                "",
                r#"<v:textbox><x:txbxContent xmlns:x="urn:foreign"><w:p/></x:txbxContent></v:textbox>"#,
                false,
            ),
        ] {
            let body = format!(
                r#"<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="{position}width:80pt;height:8pt">{payload}</v:shape></w:pict></w:r></w:p>"#
            );
            let doc = parse_from_bytes(&build_docx_without_media(&body)).unwrap();
            let BodyElement::Paragraph(paragraph) = &doc.body[0] else {
                panic!("paragraph")
            };
            let shape = paragraph
                .runs
                .iter()
                .find_map(|run| match run {
                    DocRun::Shape(shape) => Some(shape),
                    _ => None,
                })
                .expect("in-flow VML shape");
            assert_eq!(
                shape.inline_object_origin,
                expected.then_some(InlineObjectOrigin::VmlStaticTextbox)
            );
        }
    }

    #[test]
    fn wps_textbox_anchor_host_is_only_added_for_floating_shapes() {
        for (container, expected_hosts) in [("inline", 0), ("anchor", 1)] {
            let position = if container == "anchor" {
                r#"<wp:simplePos x="0" y="0"/>
                   <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
                   <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>"#
            } else {
                ""
            };
            let body = format!(
                r#"<w:p><w:r><w:rPr><w:rFonts w:ascii="Courier New"/><w:sz w:val="60"/></w:rPr><w:drawing>
                  <wp:{container} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                    {position}<wp:extent cx="254000" cy="508000"/>
                    <wp:docPr id="1" name="Text box"/>
                    <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                      <wps:wsp><wps:spPr>
                        <a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="508000"/></a:xfrm>
                        <a:prstGeom prst="rect"/></wps:spPr>
                        <wps:txbx><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></wps:txbx>
                        <wps:bodyPr/>
                      </wps:wsp>
                    </a:graphicData></a:graphic>
                  </wp:{container}>
                </w:drawing></w:r></w:p>"#
            );
            let doc = parse_from_bytes(&build_docx_without_media(&body)).expect("WPS paragraph");
            let BodyElement::Paragraph(paragraph) = &doc.body[0] else {
                panic!("expected WPS paragraph");
            };
            let shapes: Vec<_> = paragraph
                .runs
                .iter()
                .filter_map(|run| match run {
                    DocRun::Shape(shape) => Some(shape),
                    _ => None,
                })
                .collect();
            assert_eq!(shapes.len(), 1, "{container}");
            assert_eq!(shapes[0].inline, container == "inline");
            let wire = serde_json::to_value(shapes[0]).unwrap();
            if container == "inline" {
                assert_eq!(
                    wire["__inlineObjectFontFacts"]["fontSize"].as_f64(),
                    Some(30.0)
                );
                assert_eq!(
                    wire["__inlineObjectFontFacts"]["fontFamily"].as_str(),
                    Some("Courier New")
                );
            } else {
                assert!(wire.get("__inlineObjectFontFacts").is_none());
            }
            assert_eq!(shapes[0].text_blocks[0].text, "Box");
            assert_eq!(
                paragraph
                    .runs
                    .iter()
                    .filter(|run| matches!(run, DocRun::AnchorHost(_)))
                    .count(),
                expected_hosts,
                "{container} text box host count"
            );
        }
    }

    #[test]
    fn grouped_shapes_share_one_independent_host_run() {
        let metrics = AnchorHostMetrics {
            font_size: 12.0,
            font_family: Some("Arial".to_string()),
            font_family_east_asia: None,
            bold: false,
            italic: false,
            anchor_occurrence_id: None,
            list_label: None,
        };
        // A parsed wpg group expands into multiple Shape runs before the host
        // character is attached. The enclosing w:r contributes only once.
        let mut runs = vec![DocRun::Shape(Box::default()), DocRun::Shape(Box::default())];
        prepend_anchor_host_metrics(&mut runs, &metrics);

        assert_eq!(
            runs.iter()
                .filter(|r| matches!(r, DocRun::AnchorHost(_)))
                .count(),
            1
        );
        assert_eq!(
            runs.iter()
                .filter(|r| matches!(r, DocRun::Shape(_)))
                .count(),
            2
        );
    }

    #[test]
    fn grouped_payloads_share_outer_identity_but_keep_xml_child_order() {
        let body = r#"<w:p><w:r><w:drawing>
          <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
            xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
            simplePos="0" behindDoc="0" relativeHeight="9" allowOverlap="1" layoutInCell="1">
            <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
            <wp:extent cx="381000" cy="127000"/><wp:wrapNone/>
            <a:graphic><a:graphicData><wpg:wgp><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="381000" cy="127000"/><a:chOff x="0" y="0"/><a:chExt cx="381000" cy="127000"/></a:xfrm></wpg:grpSpPr>
              <wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr></wps:wsp>
              <pic:pic><pic:spPr><a:xfrm><a:off x="127000" y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm></pic:spPr><pic:blipFill><a:blip r:embed="rIdPng"/></pic:blipFill></pic:pic>
              <wps:wsp><wps:spPr><a:xfrm><a:off x="254000" y="0"/><a:ext cx="127000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr></wps:wsp>
            </wpg:wgp></a:graphicData></a:graphic>
          </wp:anchor>
        </w:drawing></w:r></w:p>"#;
        ANCHOR_GROUP_METADATA_INDEX_BUILDS.with(|count| count.set(0));
        let doc = parse_from_bytes(&build_docx(body)).expect("parse group");
        ANCHOR_GROUP_METADATA_INDEX_BUILDS.with(|count| {
            assert_eq!(
                count.get(),
                1,
                "one wgp must build one shared metadata index"
            )
        });
        let paragraph = doc
            .body
            .iter()
            .find_map(|element| match element {
                BodyElement::Paragraph(paragraph) => Some(paragraph),
                _ => None,
            })
            .unwrap();
        let mut payloads: Vec<_> = paragraph
            .runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Image(image) => image.anchor_acquisition.as_ref(),
                DocRun::Shape(shape) => shape.anchor_acquisition.as_ref(),
                _ => None,
            })
            .collect();
        assert_eq!(payloads.len(), 3);
        let outer_id = payloads[0].occurrence_id.clone();
        assert!(payloads.iter().all(|facts| facts.occurrence_id == outer_id));
        assert_eq!(
            first_anchor_host(&doc).anchor_occurrence_id.as_deref(),
            Some(outer_id.as_str())
        );
        let mut source_indices: Vec<_> = payloads
            .drain(..)
            .map(|facts| facts.group.as_ref().unwrap().source_index)
            .collect();
        source_indices.sort_unstable();
        assert_eq!(source_indices, vec![0, 1, 2]);
    }

    /// ECMA-376 §20.4.2.3/§20.4.3.5 — a standalone `wps:wsp` inside
    /// `<wp:anchor>` is positioned by the anchor's `<wp:positionH/V>`. The
    /// shape's own `<a:xfrm><a:off>` is its DrawingML transform, not an extra
    /// paragraph-relative anchor offset. sample-33 callouts carry
    /// `positionV relativeFrom="paragraph" posOffset="20320"` (1.6pt) and an
    /// `a:xfrm/off@y` around 398pt; adding both drops the callout to the bottom
    /// of the page instead of beside its anchor paragraph.
    #[test]
    fn standalone_wps_anchor_uses_wp_position_not_shape_xfrm_offset() {
        let body = r#"<w:p><w:r><w:drawing>
  <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
             behindDoc="0" relativeHeight="1">
    <wp:positionH relativeFrom="column"><wp:posOffset>25400</wp:posOffset></wp:positionH>
    <wp:positionV relativeFrom="paragraph"><wp:posOffset>20320</wp:posOffset></wp:positionV>
    <wp:extent cx="1270000" cy="635000"/>
    <wp:wrapNone/>
    <wp:docPr id="1" name="callout"/>
    <a:graphic><a:graphicData>
      <wps:wsp>
        <wps:spPr>
          <a:xfrm><a:off x="3171825" y="5057775"/><a:ext cx="1270000" cy="635000"/></a:xfrm>
          <a:prstGeom prst="accentBorderCallout2"/>
        </wps:spPr>
      </wps:wsp>
    </a:graphicData></a:graphic>
  </wp:anchor>
</w:drawing></w:r></w:p>"#;
        let data = build_docx(body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let shape = first_shape(&doc);
        assert!(
            (shape.anchor_x_pt - 2.0).abs() < 1e-6,
            "anchor_x_pt={}",
            shape.anchor_x_pt
        );
        assert!(
            (shape.anchor_y_pt - 1.6).abs() < 1e-6,
            "anchor_y_pt={}",
            shape.anchor_y_pt
        );
        assert!(
            shape.anchor_y_from_para,
            "positionV relativeFrom=paragraph must survive"
        );
    }

    /// Inline images carry no positionH/V at all — both relativeFrom fields
    /// must be `None` so the renderer doesn't accidentally re-resolve the
    /// container for an inline image.
    #[test]
    fn inline_image_has_no_relative_from() {
        let body = r#"<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <wp:extent cx="304800" cy="304800"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill><a:blip r:embed="rIdPng"/></pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#;
        let data = build_docx(body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let img = first_image(&doc);
        assert!(img.anchor_x_relative_from.is_none());
        assert!(img.anchor_y_relative_from.is_none());
    }

    fn count_drawing_runs(doc: &Document) -> usize {
        doc.body
            .iter()
            .filter_map(|el| match el {
                BodyElement::Paragraph(p) => Some(
                    p.runs
                        .iter()
                        .filter(|r| matches!(r, DocRun::Image(_) | DocRun::Shape(_)))
                        .count(),
                ),
                _ => None,
            })
            .sum()
    }

    /// §20.4.2.5 — an inline drawing whose `<wp:docPr hidden="1">` is set is not
    /// rendered. `hidden="0"` / absent keeps the image.
    #[test]
    fn inline_drawing_hidden_docpr_is_skipped() {
        let inline = |doc_pr: &str| {
            format!(
                r#"<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <wp:extent cx="304800" cy="304800"/>
    {doc_pr}
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill><a:blip r:embed="rIdPng"/></pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#
            )
        };
        // hidden → dropped.
        for dp in [
            r#"<wp:docPr id="1" name="img" hidden="1"/>"#,
            r#"<wp:docPr id="1" name="img" hidden="true"/>"#,
        ] {
            let doc = parse_from_bytes(&build_docx(&inline(dp))).expect("parse ok");
            assert_eq!(
                count_drawing_runs(&doc),
                0,
                "hidden inline not skipped: {dp}"
            );
        }
        // visible → kept.
        for dp in [
            r#"<wp:docPr id="1" name="img"/>"#,
            r#"<wp:docPr id="1" name="img" hidden="0"/>"#,
            r#"<wp:docPr id="1" name="img" hidden="false"/>"#,
        ] {
            let doc = parse_from_bytes(&build_docx(&inline(dp))).expect("parse ok");
            assert_eq!(count_drawing_runs(&doc), 1, "visible inline dropped: {dp}");
        }
    }

    /// ECMA-376 §21.2 — an inline `<w:drawing>` whose `<a:graphicData uri>` is the
    /// chart namespace and whose `<c:chart r:id>` resolves in the pre-built
    /// `chart_map` emits a `DocRun::Chart`, sized from `<wp:extent>` (EMU → pt),
    /// instead of an image. A `<c:chart>` whose rId is absent from the map keeps
    /// its authored extent as an unavailable chart placeholder.
    #[test]
    fn inline_chart_drawing_emits_chart_run() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:r><w:drawing>
            <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                       xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <wp:extent cx="5029200" cy="2743200"/>
              <wp:docPr id="1" name="Chart 1"/>
              <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                <c:chart r:id="rIdChart"/>
              </a:graphicData></a:graphic>
            </wp:inline>
          </w:drawing></w:r>
        </w:p>"#;
        let doc = XmlDoc::parse(xml).unwrap();
        let drawing = doc
            .descendants()
            .find(|n| n.tag_name().name() == "drawing")
            .unwrap();
        let style_map = StyleMap::parse("");
        let media: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();

        // A minimal but valid chart model registered under the drawing's rId.
        let model = parse_docx_chart(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <c:chart><c:plotArea><c:barChart>
                <c:barDir val="col"/><c:grouping val="clustered"/>
                <c:ser><c:idx val="0"/><c:order val="0"/>
                  <c:val><c:numRef><c:numCache><c:ptCount val="1"/>
                    <c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>
                </c:ser><c:axId val="1"/><c:axId val="2"/>
              </c:barChart></c:plotArea></c:chart></c:chartSpace>"#,
            None,
            &theme,
        )
        .expect("model");
        let mut chart_map: ChartMap = ChartMap::default();
        chart_map.insert("rIdChart".to_string(), model.into());

        let runs = parse_inline_drawing(&style_map, drawing, &media, &chart_map, &theme);
        assert_eq!(runs.len(), 1, "one chart run expected");
        match &runs[0] {
            DocRun::Chart(c) => {
                assert!(!c.anchor);
                assert_eq!(c.chart.chart_type, "clusteredBar");
                // 5029200 EMU / 12700 = 396pt; 2743200 / 12700 = 216pt.
                assert!((c.width_pt - 396.0).abs() < 1e-6, "width_pt={}", c.width_pt);
                assert!(
                    (c.height_pt - 216.0).abs() < 1e-6,
                    "height_pt={}",
                    c.height_pt
                );
            }
            other => panic!("expected DocRun::Chart, got {other:?}"),
        }

        // Unresolvable rId (empty map) retains layout without inventing a chart
        // model or image fallback.
        let empty: ChartMap = ChartMap::default();
        let unavailable = parse_inline_drawing(&style_map, drawing, &media, &empty, &theme);
        assert_eq!(unavailable.len(), 1);
        match &unavailable[0] {
            DocRun::UnavailableDrawing(run) => {
                assert_eq!(run.resource_kind, UnavailableDrawingResourceKind::Chart);
                assert!((run.width_pt - 396.0).abs() < 1e-6);
                assert!((run.height_pt - 216.0).abs() < 1e-6);
                assert!(run.anchor_acquisition.is_none());
            }
            other => panic!("expected unavailable chart geometry, got {other:?}"),
        }
    }

    /// CH14 — the inline-drawing chart gate accepts the chartex
    /// `<a:graphicData uri>` (Microsoft 2014 extension) alongside the legacy
    /// DrawingML chart uri. Mirrors Word's actual sample-24 wire format
    /// exactly: `<a:graphicData uri=".../2014/chartex">` still wraps a
    /// `<c:chart r:id>` child (the transitional `c:` local name, NOT `cx:`),
    /// resolved through the SAME `chart_map` a legacy chart drawing uses.
    /// Before this fix the uri gate only matched `drawingml/2006/chart`, so
    /// this drawing fell all the way through to the blip/picture path and (no
    /// blip present) emitted nothing.
    #[test]
    fn inline_chartex_drawing_emits_chart_run() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:r><w:drawing>
            <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                       xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <wp:extent cx="5486400" cy="3200400"/>
              <wp:docPr id="3" name="Chart 3"/>
              <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex">
                <c:chart r:id="rIdChartEx"/>
              </a:graphicData></a:graphic>
            </wp:inline>
          </w:drawing></w:r>
        </w:p>"#;
        let doc = XmlDoc::parse(xml).unwrap();
        let drawing = doc
            .descendants()
            .find(|n| n.tag_name().name() == "drawing")
            .unwrap();
        let style_map = StyleMap::parse("");
        let media: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();

        let model = parse_docx_chart(
            r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
              <cx:chartData><cx:data id="0">
                <cx:numDim type="val"><cx:lvl ptCount="1"><cx:pt idx="0">1</cx:pt></cx:lvl></cx:numDim>
              </cx:data></cx:chartData>
              <cx:chart><cx:plotArea><cx:plotAreaRegion>
                <cx:series layoutId="sunburst"/>
              </cx:plotAreaRegion></cx:plotArea></cx:chart>
            </cx:chartSpace>"#,
            None,
            &theme,
        )
        .expect("chartex model");
        let mut chart_map: ChartMap = ChartMap::default();
        chart_map.insert("rIdChartEx".to_string(), model.into());

        let runs = parse_inline_drawing(&style_map, drawing, &media, &chart_map, &theme);
        assert_eq!(runs.len(), 1, "one chartex chart run expected");
        match &runs[0] {
            DocRun::Chart(c) => {
                assert!(!c.anchor);
                assert_eq!(c.chart.chart_type, "sunburst");
                // 5486400 EMU / 12700 = 432pt; 3200400 / 12700 = 252pt.
                assert!((c.width_pt - 432.0).abs() < 1e-6, "width_pt={}", c.width_pt);
                assert!(
                    (c.height_pt - 252.0).abs() < 1e-6,
                    "height_pt={}",
                    c.height_pt
                );
            }
            other => panic!("expected DocRun::Chart, got {other:?}"),
        }
    }

    /// ECMA-376 §20.4.2.3 (`<wp:anchor>`) + §21.2 (chart) — a floating chart is
    /// wired exactly like an inline chart (`<a:graphicData uri=".../chart">`
    /// wrapping `<c:chart r:id>`), only the enclosing `<wp:inline>` is a
    /// `<wp:anchor>` carrying `<wp:positionH>`/`<wp:positionV>`. Before this fix
    /// the anchor branch of `parse_inline_drawing` had no chart detection (only
    /// wgp/wsp/blip), so a floating chart fell through to `resolve_inline_blip`
    /// (no blip present) and emitted nothing. It must now emit a `ChartRun` with
    /// `anchor == true` and the parsed anchor offsets — mirroring the anchor
    /// ImageRun path — so the renderer can draw it at absolute page coordinates.
    /// The legacy `<a:graphicData uri=".../2006/chart">` and the modern chartex
    /// uri are both accepted (same gate as the inline path).
    #[test]
    fn anchor_chart_drawing_emits_anchor_chart_run() {
        // pos H/V posOffset in EMU: 914400 EMU = 72pt, 457200 EMU = 36pt.
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:r><w:drawing>
            <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                       xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                       behindDoc="0" distT="0" distB="0" distL="0" distR="0"
                       allowOverlap="1" relativeHeight="1">
              <wp:positionH relativeFrom="column"><wp:posOffset>914400</wp:posOffset></wp:positionH>
              <wp:positionV relativeFrom="paragraph"><wp:posOffset>457200</wp:posOffset></wp:positionV>
              <wp:extent cx="5029200" cy="2743200"/>
              <wp:wrapNone/>
              <wp:docPr id="1" name="Chart 1"/>
              <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                <c:chart r:id="rIdChart"/>
              </a:graphicData></a:graphic>
            </wp:anchor>
          </w:drawing></w:r>
        </w:p>"#;
        let doc = XmlDoc::parse(xml).unwrap();
        let drawing = doc
            .descendants()
            .find(|n| n.tag_name().name() == "drawing")
            .unwrap();
        let style_map = StyleMap::parse("");
        let media: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();

        let model = parse_docx_chart(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <c:chart><c:plotArea><c:barChart>
                <c:barDir val="col"/><c:grouping val="clustered"/>
                <c:ser><c:idx val="0"/><c:order val="0"/>
                  <c:val><c:numRef><c:numCache><c:ptCount val="1"/>
                    <c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>
                </c:ser><c:axId val="1"/><c:axId val="2"/>
              </c:barChart></c:plotArea></c:chart></c:chartSpace>"#,
            None,
            &theme,
        )
        .expect("model");
        let mut chart_map: ChartMap = ChartMap::default();
        chart_map.insert("rIdChart".to_string(), model.into());

        let mut runs = parse_inline_drawing(&style_map, drawing, &media, &chart_map, &theme);
        prepend_anchor_host_metrics(
            &mut runs,
            &AnchorHostMetrics {
                font_size: 11.0,
                font_family: Some("Arial".to_string()),
                font_family_east_asia: None,
                bold: false,
                italic: false,
                anchor_occurrence_id: None,
                list_label: None,
            },
        );
        assert_eq!(runs.len(), 2, "one host plus one anchored chart expected");
        assert!(matches!(&runs[0], DocRun::AnchorHost(host) if host.font_size == 11.0));
        match &runs[1] {
            DocRun::Chart(c) => {
                assert!(c.anchor, "anchored chart must carry anchor == true");
                assert_eq!(c.chart.chart_type, "clusteredBar");
                assert!((c.width_pt - 396.0).abs() < 1e-6, "width_pt={}", c.width_pt);
                assert!(
                    (c.height_pt - 216.0).abs() < 1e-6,
                    "height_pt={}",
                    c.height_pt
                );
                assert!(
                    (c.anchor_x_pt - 72.0).abs() < 1e-6,
                    "anchor_x_pt={}",
                    c.anchor_x_pt
                );
                assert!(
                    (c.anchor_y_pt - 36.0).abs() < 1e-6,
                    "anchor_y_pt={}",
                    c.anchor_y_pt
                );
            }
            other => panic!("expected DocRun::Chart, got {other:?}"),
        }

        // Unresolvable rId keeps one host and the authored anchor geometry
        // without inventing a chart model or image fallback.
        let empty: ChartMap = ChartMap::default();
        let mut unavailable = parse_inline_drawing(&style_map, drawing, &media, &empty, &theme);
        prepend_anchor_host_metrics(
            &mut unavailable,
            &AnchorHostMetrics {
                font_size: 11.0,
                font_family: None,
                font_family_east_asia: None,
                bold: false,
                italic: false,
                anchor_occurrence_id: None,
                list_label: None,
            },
        );
        assert_eq!(unavailable.len(), 2);
        assert!(matches!(&unavailable[0], DocRun::AnchorHost(_)));
        match &unavailable[1] {
            DocRun::UnavailableDrawing(run) => {
                assert_eq!(run.resource_kind, UnavailableDrawingResourceKind::Chart);
                assert!((run.width_pt - 396.0).abs() < 1e-6);
                assert!((run.height_pt - 216.0).abs() < 1e-6);
                assert!(run.anchor_acquisition.is_some());
            }
            other => panic!("expected unavailable anchored chart geometry, got {other:?}"),
        }
    }

    /// ECMA-376 §20.4.2.3 and §20.4.2.16: anchored charts carry the same
    /// positioning and text-wrap metadata as anchored pictures. In particular,
    /// `<wp:align>` must not collapse to a zero offset without preserving the
    /// alignment, and wrapSquare must retain its exclusion distances and side.
    #[test]
    fn anchor_chart_drawing_emits_full_anchor_wrap_metadata() {
        let xml = r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:r><w:drawing>
            <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                       xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                       behindDoc="0" distT="91440" distB="45720" distL="114300" distR="114300"
                       locked="0" layoutInCell="1" allowOverlap="0" relativeHeight="1">
              <wp:simplePos x="0" y="0"/>
              <wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>
              <wp:positionV relativeFrom="paragraph"><wp:posOffset>457200</wp:posOffset></wp:positionV>
              <wp:extent cx="5029200" cy="2743200"/>
              <wp:wrapSquare wrapText="left"/>
              <wp:docPr id="1" name="Chart 1"/>
              <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                <c:chart r:id="rIdChart"/>
              </a:graphicData></a:graphic>
            </wp:anchor>
          </w:drawing></w:r>
        </w:p>"#;
        let doc = XmlDoc::parse(xml).unwrap();
        let drawing = doc
            .descendants()
            .find(|n| n.tag_name().name() == "drawing")
            .unwrap();
        let style_map = StyleMap::parse("");
        let media: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();

        let model = parse_docx_chart(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <c:chart><c:plotArea><c:barChart>
                <c:barDir val="col"/><c:grouping val="clustered"/>
                <c:ser><c:idx val="0"/><c:order val="0"/>
                  <c:val><c:numRef><c:numCache><c:ptCount val="1"/>
                    <c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>
                </c:ser><c:axId val="1"/><c:axId val="2"/>
              </c:barChart></c:plotArea></c:chart></c:chartSpace>"#,
            None,
            &theme,
        )
        .expect("model");
        let mut chart_map: ChartMap = ChartMap::default();
        chart_map.insert("rIdChart".to_string(), model.into());

        let runs = parse_inline_drawing(&style_map, drawing, &media, &chart_map, &theme);
        assert_eq!(runs.len(), 1, "one anchored chart run expected");
        match &runs[0] {
            DocRun::Chart(c) => {
                assert_eq!(c.wrap_mode.as_deref(), Some("square"));
                assert_eq!(c.wrap_side.as_deref(), Some("left"));
                assert!((c.dist_top - 7.2).abs() < 1e-6, "dist_top={}", c.dist_top);
                assert!(
                    (c.dist_bottom - 3.6).abs() < 1e-6,
                    "dist_bottom={}",
                    c.dist_bottom
                );
                assert!(
                    (c.dist_left - 9.0).abs() < 1e-6,
                    "dist_left={}",
                    c.dist_left
                );
                assert!(
                    (c.dist_right - 9.0).abs() < 1e-6,
                    "dist_right={}",
                    c.dist_right
                );
                assert!(!c.allow_overlap);
                assert_eq!(c.anchor_x_align.as_deref(), Some("right"));
                assert_eq!(c.anchor_y_align, None);
                assert_eq!(c.anchor_x_relative_from.as_deref(), Some("margin"));
                assert_eq!(c.anchor_y_relative_from.as_deref(), Some("paragraph"));
                let private = c.anchor_acquisition.as_ref().expect("chart anchor facts");
                assert_eq!(private.wrap.kind, AnchorWrapKindWire::Square);
                assert_eq!(private.behavior.allow_overlap, Some(false));
                assert_eq!(private.behavior.layout_in_cell, Some(true));
            }
            other => panic!("expected DocRun::Chart, got {other:?}"),
        }
    }

    /// Parse a `<w:p>` whose namespaces + chart_map are supplied by the caller,
    /// so an MCE `<mc:AlternateContent>` test can bind arbitrary `Requires`
    /// prefixes and register a chart model for a chartex Choice. Returns the
    /// paragraph's runs.
    fn parse_p_with_charts(inner: &str, chart_map: &ChartMap) -> Vec<DocRun> {
        let xml = format!(
            r#"<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                    xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                    xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                    xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"
                    xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
                    xmlns:unknownns="http://example.com/an/extension/we/do/not/understand">{inner}</w:p>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let style_map = StyleMap::parse("");
        let mut num_map = NumberingMap::default();
        // rId9 → media path so the Fallback picture resolves to an image run.
        let mut media: HashMap<String, String> = HashMap::new();
        media.insert("rId9".to_string(), "word/media/image1.png".to_string());
        let rels: HashMap<String, String> = HashMap::new();
        let theme = ThemeColors::default();
        let mut field = FieldState::default();
        let p = parse_paragraph(
            doc.root_element(),
            &style_map,
            &mut num_map,
            &media,
            chart_map,
            &rels,
            &theme,
            None,
            &mut field,
        );
        p.runs
    }

    fn chartex_model_map() -> ChartMap {
        let theme = ThemeColors::default();
        let model = parse_docx_chart(
            r#"<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
              <cx:chartData><cx:data id="0">
                <cx:numDim type="val"><cx:lvl ptCount="1"><cx:pt idx="0">1</cx:pt></cx:lvl></cx:numDim>
              </cx:data></cx:chartData>
              <cx:chart><cx:plotArea><cx:plotAreaRegion>
                <cx:series layoutId="sunburst"/>
              </cx:plotAreaRegion></cx:plotArea></cx:chart>
            </cx:chartSpace>"#,
            None,
            &theme,
        )
        .expect("chartex model");
        let mut m: ChartMap = ChartMap::default();
        m.insert("rId8".to_string(), model.into());
        Rc::make_mut(&mut m.renderable_chartex_rids).insert("rId8".to_string());
        m
    }

    /// ECMA-376 Part 3 §9.3 — a `<mc:Choice>` is selected only when EVERY
    /// namespace in its `Requires` is understood by the consumer; otherwise the
    /// `<mc:Fallback>` is selected. This mirrors sample-24's exact Word wire
    /// format: `<mc:Choice Requires="cx">` (chartex) wrapping a chart, with a
    /// rendered-PNG `<mc:Fallback>`. Because the parser understands chartex, the
    /// Choice wins and the Fallback picture is dropped (no double emit). The
    /// inline-drawing chart gate then turns the Choice into a ChartRun.
    #[test]
    fn mce_understood_choice_selected_fallback_picture_dropped() {
        let chart_map = chartex_model_map();
        let runs = parse_p_with_charts(
            r#"<w:r><mc:AlternateContent>
                 <mc:Choice Requires="cx"><w:drawing>
                   <wp:inline><wp:extent cx="5486400" cy="3200400"/>
                     <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex">
                       <c:chart r:id="rId8"/>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Choice>
                 <mc:Fallback><w:drawing>
                   <wp:inline><wp:extent cx="5486400" cy="3200400"/>
                     <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                       <pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Fallback>
               </mc:AlternateContent></w:r>"#,
            &chart_map,
        );
        let charts = runs
            .iter()
            .filter(|r| matches!(r, DocRun::Chart(_)))
            .count();
        let images = runs
            .iter()
            .filter(|r| matches!(r, DocRun::Image(_)))
            .count();
        assert_eq!(charts, 1, "understood cx Choice must emit its chart");
        assert_eq!(
            images, 0,
            "Fallback picture must be dropped (Choice selected)"
        );
    }

    /// ECMA-376 Part 3 §9.3 — when NO `<mc:Choice>`'s `Requires` namespaces are
    /// understood, the consumer selects the `<mc:Fallback>`. Before this fix the
    /// parser always processed the FIRST Choice and never the Fallback, so a
    /// picture living only in the Fallback (behind an un-understood Choice) was
    /// silently dropped. Here the sole Choice requires a namespace the parser
    /// does not understand, and the Fallback holds an inline picture — which
    /// must now surface as an image run.
    #[test]
    fn mce_unknown_choice_falls_back_to_picture() {
        let chart_map: ChartMap = ChartMap::default();
        let runs = parse_p_with_charts(
            r#"<w:r><mc:AlternateContent>
                 <mc:Choice Requires="unknownns"><w:drawing>
                   <wp:inline><wp:extent cx="914400" cy="914400"/>
                     <a:graphic><a:graphicData uri="http://example.com/an/extension/we/do/not/understand">
                       <unknownns:thing/>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Choice>
                 <mc:Fallback><w:drawing>
                   <wp:inline><wp:extent cx="914400" cy="914400"/>
                     <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                       <pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Fallback>
               </mc:AlternateContent></w:r>"#,
            &chart_map,
        );
        let images = runs
            .iter()
            .filter(|r| matches!(r, DocRun::Image(_)))
            .count();
        assert_eq!(
            images, 1,
            "un-understood Choice → Fallback picture must be emitted (got {images} images)"
        );
    }

    /// ECMA-376 Part 3 §9.3 + the "understood = renderable" contract — `wpc`
    /// (wordprocessingCanvas) is a real Word extension the parser has NO handler
    /// for: were it claimed as understood, the Choice would be selected, its
    /// `<wpc:wpc>` canvas would parse to nothing (no chart / image / shape run),
    /// AND the Fallback picture would be dropped — losing content Word shows.
    /// `wpc` must therefore stay out of `docx_understands_drawing_ns` until a
    /// canvas handler exists, so a `Requires="wpc"` document renders its
    /// Fallback picture.
    #[test]
    fn mce_wpc_canvas_choice_falls_back_to_picture() {
        let chart_map: ChartMap = ChartMap::default();
        let runs = parse_p_with_charts(
            r#"<w:r><mc:AlternateContent>
                 <mc:Choice Requires="wpc"><w:drawing>
                   <wp:inline><wp:extent cx="914400" cy="914400"/>
                     <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas">
                       <wpc:wpc><wpc:bg/><wpc:whole/></wpc:wpc>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Choice>
                 <mc:Fallback><w:drawing>
                   <wp:inline><wp:extent cx="914400" cy="914400"/>
                     <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                       <pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Fallback>
               </mc:AlternateContent></w:r>"#,
            &chart_map,
        );
        let images = runs
            .iter()
            .filter(|r| matches!(r, DocRun::Image(_)))
            .count();
        assert_eq!(
            images, 1,
            "wpc canvas Choice (no handler) → Fallback picture must be emitted"
        );
    }

    /// ECMA-376 Part 3 §9.3(2) — Choice ordering: the FIRST Choice whose
    /// `Requires` namespaces are all understood is selected; earlier Choices
    /// requiring un-understood namespaces are skipped (they do not "consume" the
    /// selection). Here Choice #1 requires an unknown extension and Choice #2
    /// requires chartex — #2 must be selected and its chart emitted, and the
    /// Fallback picture dropped.
    #[test]
    fn mce_second_choice_selected_when_first_not_understood() {
        let chart_map = chartex_model_map();
        let runs = parse_p_with_charts(
            r#"<w:r><mc:AlternateContent>
                 <mc:Choice Requires="unknownns"><w:drawing>
                   <wp:inline><wp:extent cx="914400" cy="914400"/>
                     <a:graphic><a:graphicData uri="http://example.com/an/extension/we/do/not/understand">
                       <unknownns:thing/>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Choice>
                 <mc:Choice Requires="cx"><w:drawing>
                   <wp:inline><wp:extent cx="5486400" cy="3200400"/>
                     <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex">
                       <c:chart r:id="rId8"/>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Choice>
                 <mc:Fallback><w:drawing>
                   <wp:inline><wp:extent cx="914400" cy="914400"/>
                     <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                       <pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Fallback>
               </mc:AlternateContent></w:r>"#,
            &chart_map,
        );
        let charts = runs
            .iter()
            .filter(|r| matches!(r, DocRun::Chart(_)))
            .count();
        let images = runs
            .iter()
            .filter(|r| matches!(r, DocRun::Image(_)))
            .count();
        assert_eq!(
            charts, 1,
            "second (understood) Choice must be selected over the first (unknown) one"
        );
        assert_eq!(
            images, 0,
            "Fallback must be dropped once a later Choice is selected"
        );
    }

    /// ECMA-376 Part 3 §7.6 requires `Requires` to list ≥1 prefix; a missing or
    /// whitespace-only `Requires` is non-conformant and can never satisfy
    /// §9.3(1) ("each of the namespaces … is included"). Such a Choice must not
    /// be selected — the Fallback picture is processed instead. (Selecting a
    /// malformed Choice would be the old always-first-Choice behavior.)
    #[test]
    fn mce_missing_or_blank_requires_falls_back() {
        let chart_map: ChartMap = ChartMap::default();
        // Case 1: Requires attribute entirely absent.
        let runs_missing = parse_p_with_charts(
            r#"<w:r><mc:AlternateContent>
                 <mc:Choice><w:drawing>
                   <wp:inline><wp:extent cx="914400" cy="914400"/>
                     <a:graphic><a:graphicData uri="http://example.com/an/extension/we/do/not/understand">
                       <unknownns:thing/>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Choice>
                 <mc:Fallback><w:drawing>
                   <wp:inline><wp:extent cx="914400" cy="914400"/>
                     <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                       <pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Fallback>
               </mc:AlternateContent></w:r>"#,
            &chart_map,
        );
        let images_missing = runs_missing
            .iter()
            .filter(|r| matches!(r, DocRun::Image(_)))
            .count();
        assert_eq!(
            images_missing, 1,
            "Choice without Requires must not be selected → Fallback picture"
        );

        // Case 2: Requires present but whitespace-only (empty prefix list).
        let runs_blank = parse_p_with_charts(
            r#"<w:r><mc:AlternateContent>
                 <mc:Choice Requires="   "><w:drawing>
                   <wp:inline><wp:extent cx="914400" cy="914400"/>
                     <a:graphic><a:graphicData uri="http://example.com/an/extension/we/do/not/understand">
                       <unknownns:thing/>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Choice>
                 <mc:Fallback><w:drawing>
                   <wp:inline><wp:extent cx="914400" cy="914400"/>
                     <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                       <pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill></pic:pic>
                     </a:graphicData></a:graphic>
                   </wp:inline></w:drawing></mc:Fallback>
               </mc:AlternateContent></w:r>"#,
            &chart_map,
        );
        let images_blank = runs_blank
            .iter()
            .filter(|r| matches!(r, DocRun::Image(_)))
            .count();
        assert_eq!(
            images_blank, 1,
            "Choice with whitespace-only Requires must not be selected → Fallback picture"
        );
    }

    /// §20.4.2.5 — an anchored drawing whose `<wp:docPr hidden="1">` is set is
    /// not rendered (and thus reserves no wrap band).
    #[test]
    fn anchor_drawing_hidden_docpr_is_skipped() {
        let anchor = |doc_pr: &str| {
            format!(
                r#"<w:p><w:r><w:drawing>
  <wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             behindDoc="0" distT="0" distB="0" distL="0" distR="0" allowOverlap="1" relativeHeight="1">
    <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
    <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
    <wp:extent cx="304800" cy="304800"/>
    <wp:wrapNone/>
    {doc_pr}
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill><a:blip r:embed="rIdPng"/></pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:anchor>
</w:drawing></w:r></w:p>"#
            )
        };
        let hidden = parse_from_bytes(&build_docx(&anchor(
            r#"<wp:docPr id="1" name="img" hidden="1"/>"#,
        )))
        .expect("parse ok");
        assert_eq!(count_drawing_runs(&hidden), 0, "hidden anchor not skipped");
        let visible =
            parse_from_bytes(&build_docx(&anchor(r#"<wp:docPr id="1" name="img"/>"#))).expect("ok");
        assert_eq!(count_drawing_runs(&visible), 1, "visible anchor dropped");
    }
}

/// ECMA-376 §20.1.2.2.16/§20.1.2.2.17: a drawing's payload is its own
/// `a:graphic/a:graphicData`; §20.4.2.3/§20.4.2.8: its `wp:extent` is a direct
/// child of its own `wp:anchor`/`wp:inline`. A text box story
/// (`wps:txbx/w:txbxContent`) inside that payload is a separate story whose
/// runs own their drawings, so none of the containing drawing's lookups may
/// resolve into it (#1778, #1779).
#[cfg(test)]
mod nested_story_payload_tests {
    use super::*;

    const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
      xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
      xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
      xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
      xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
      xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup""#;

    #[derive(Clone, Copy, Debug)]
    enum Payload {
        Group,
        Picture,
        Chart,
    }

    fn container(floating: bool, extent: &str) -> (String, &'static str) {
        if floating {
            (
                format!(
                    r#"<wp:anchor behindDoc="0" relativeHeight="1"><wp:simplePos x="0" y="0"/>
                    <wp:positionH relativeFrom="column"><wp:posOffset>127000</wp:posOffset></wp:positionH>
                    <wp:positionV relativeFrom="paragraph"><wp:posOffset>254000</wp:posOffset></wp:positionV>{extent}"#
                ),
                r#"<wp:wrapSquare wrapText="bothSides"/></wp:anchor>"#,
            )
        } else {
            (format!("<wp:inline>{extent}"), "</wp:inline>")
        }
    }

    fn pic(id: u32) -> String {
        format!(
            r#"<pic:pic><pic:nvPicPr><pic:cNvPr id="{id}" name="P{id}"/><pic:cNvPicPr/></pic:nvPicPr>
            <pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill>
            <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="317500"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic>"#
        )
    }

    fn graphic_data(payload: Payload) -> String {
        match payload {
            Payload::Group => format!(
                r#"<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
                <wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="317500"/>
                <a:chOff x="0" y="0"/><a:chExt cx="635000" cy="317500"/></a:xfrm></wpg:grpSpPr>
                <wps:wsp><wps:cNvPr id="11" name="GroupRect"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="317500" cy="317500"/></a:xfrm>
                <a:prstGeom prst="rect"/></wps:spPr><wps:bodyPr/></wps:wsp>{}</wpg:wgp></a:graphicData>"#,
                pic(12)
            ),
            Payload::Picture => format!(
                r#"<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">{}</a:graphicData>"#,
                pic(13)
            ),
            Payload::Chart => {
                r#"<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                <c:chart r:id="rIdChart"/></a:graphicData>"#
                    .into()
            }
        }
    }

    /// Nested drawing, 50pt x 25pt.
    fn nested(payload: Payload, floating: bool) -> String {
        let (open, close) = container(floating, r#"<wp:extent cx="635000" cy="317500"/>"#);
        format!(
            r#"<w:drawing>{open}<wp:docPr id="2" name="Inner"/><a:graphic>{}</a:graphic>{close}</w:drawing>"#,
            graphic_data(payload)
        )
    }

    /// Text box (xfrm 300pt x 100pt) whose story is BEFORE, `inner`, AFTER.
    fn text_box(floating: bool, extent: &str, inner: &str) -> String {
        let (open, close) = container(floating, extent);
        format!(
            r#"<w:drawing {NS}>{open}<wp:docPr id="1" name="Outer"/>
            <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3810000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr>
            <wps:txbx><w:txbxContent><w:p><w:r><w:t>BEFORE</w:t></w:r><w:r>{inner}</w:r><w:r><w:t>AFTER</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/>
            </wps:wsp></a:graphicData></a:graphic>{close}</w:drawing>"#
        )
    }

    fn chart_map() -> ChartMap {
        let model = parse_docx_chart(
            r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <c:chart><c:plotArea><c:barChart>
                <c:barDir val="col"/><c:grouping val="clustered"/>
                <c:ser><c:idx val="0"/><c:order val="0"/>
                  <c:val><c:numRef><c:numCache><c:ptCount val="1"/>
                    <c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val>
                </c:ser><c:axId val="1"/><c:axId val="2"/>
              </c:barChart></c:plotArea></c:chart></c:chartSpace>"#,
            None,
            &ThemeColors::default(),
        )
        .expect("chart model");
        let mut chart_map = ChartMap::default();
        chart_map.insert("rIdChart".to_string(), model.into());
        chart_map
    }

    fn parse(xml: &str) -> (Vec<DocRun>, Vec<&'static str>) {
        let doc = roxmltree::Document::parse(xml).expect("drawing fixture");
        let media = HashMap::from([("rIdImg".into(), "word/media/inner.png".into())]);
        let mut diagnostics = Vec::new();
        let runs = parse_inline_drawing(
            &StyleMap::default(),
            &mut NumberingMap::default(),
            doc.root_element(),
            &media,
            &chart_map(),
            &HashMap::new(),
            &ThemeColors::default(),
            DepthGuard::root(),
            &mut diagnostics,
            &|_| {},
        );
        (runs, diagnostics.iter().map(|d| d.code).collect())
    }

    fn story_runs(outer: &ShapeRun) -> &[DocRun] {
        let Some(TextBoxBlockWire::Body(BodyElement::Paragraph(story))) =
            outer.text_box_content.first()
        else {
            panic!("text box story missing")
        };
        &story.runs
    }

    /// #1778: the outer text box keeps its own payload for every outer
    /// container and nested payload kind; the nested drawing stays in the story.
    #[test]
    fn nested_story_drawing_does_not_replace_containing_text_box() {
        let outer_extent = r#"<wp:extent cx="3810000" cy="1270000"/>"#;
        for outer_floating in [false, true] {
            for payload in [Payload::Group, Payload::Picture, Payload::Chart] {
                for inner_floating in [false, true] {
                    let case = format!(
                        "outer floating={outer_floating}, nested {payload:?} floating={inner_floating}"
                    );
                    let (runs, diagnostics) = parse(&text_box(
                        outer_floating,
                        outer_extent,
                        &nested(payload, inner_floating),
                    ));
                    let [DocRun::Shape(outer)] = runs.as_slice() else {
                        panic!("{case}: outer text box must survive alone, got {runs:?}")
                    };
                    assert!(diagnostics.is_empty(), "{case}: {diagnostics:?}");
                    assert_eq!(outer.inline, !outer_floating, "{case}");
                    assert_eq!((outer.width_pt, outer.height_pt), (300.0, 100.0), "{case}");
                    let story = story_runs(outer);
                    let texts: Vec<&str> = story
                        .iter()
                        .filter_map(|run| match run {
                            DocRun::Text(text) => Some(text.text.as_str()),
                            _ => None,
                        })
                        .collect();
                    assert_eq!(texts, vec!["BEFORE", "AFTER"], "{case}");
                    let nested_survives = story.iter().any(|run| match (payload, run) {
                        (Payload::Group, DocRun::Shape(shape)) => {
                            inner_floating || !shape.text_box_content.is_empty()
                        }
                        (Payload::Picture, DocRun::Image(image)) => {
                            (image.width_pt, image.height_pt) == (50.0, 25.0)
                        }
                        (Payload::Chart, DocRun::Chart(chart)) => {
                            (chart.width_pt, chart.height_pt) == (50.0, 25.0)
                        }
                        _ => false,
                    });
                    assert!(nested_survives, "{case}: nested payload missing: {story:?}");
                }
            }
        }
    }

    /// #1778: a group indexes only its own `pic`/`wsp` sources; a picture in a
    /// group child's text box story belongs to the nested drawing.
    #[test]
    fn group_source_count_excludes_nested_story_drawings() {
        let story_shape = format!(
            r#"<wps:wsp><wps:cNvPr id="21" name="StoryRect"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="317500" cy="317500"/></a:xfrm>
            <a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r>{}</w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"#,
            nested(Payload::Picture, false)
        );
        let (open, close) = container(true, r#"<wp:extent cx="635000" cy="317500"/>"#);
        let xml = format!(
            r#"<w:drawing {NS}>{open}<wp:docPr id="1" name="Group"/><a:graphic>
            <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
            <wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="317500"/>
            <a:chOff x="0" y="0"/><a:chExt cx="635000" cy="317500"/></a:xfrm></wpg:grpSpPr>{story_shape}{}</wpg:wgp>
            </a:graphicData></a:graphic>{close}</w:drawing>"#,
            pic(22)
        );
        let (runs, _) = parse(&xml);
        let mut sources: Vec<(usize, usize)> = runs
            .iter()
            .map(|run| {
                let acquisition = match run {
                    DocRun::Shape(shape) => shape.anchor_acquisition.as_ref(),
                    DocRun::Image(image) => image.anchor_acquisition.as_ref(),
                    other => panic!("unexpected group child {other:?}"),
                };
                let group = acquisition
                    .and_then(|a| a.group.as_ref())
                    .expect("group facts");
                (group.source_index, group.source_count)
            })
            .collect();
        sources.sort_unstable();
        assert_eq!(sources, vec![(0, 2), (1, 2)]);
    }

    /// Fallbacks resolve only the drawing's own content: neither a shape that
    /// fails to parse nor a text box paragraph picks up a picture or text that
    /// belongs to a nested story or to the containing drawing.
    #[test]
    fn fallbacks_stay_within_their_own_drawing() {
        let outer_extent = r#"<wp:extent cx="3810000" cy="1270000"/>"#;
        // The outer wsp has no a:xfrm, so parse_wsp_shape rejects it; the
        // nested picture must not be promoted to the outer drawing.
        let rejected = text_box(true, outer_extent, &nested(Payload::Picture, false)).replace(
            r#"<a:xfrm><a:off x="0" y="0"/><a:ext cx="3810000" cy="1270000"/></a:xfrm>"#,
            "",
        );
        let (runs, _) = parse(&rejected);
        assert!(
            !runs.iter().any(|run| matches!(run, DocRun::Image(_))),
            "nested picture promoted: {runs:?}"
        );

        let story_image = |inner: &str| {
            let (runs, _) = parse(&text_box(true, outer_extent, inner));
            let [DocRun::Shape(outer)] = runs.as_slice() else {
                panic!("outer text box missing: {runs:?}")
            };
            outer
                .text_blocks
                .first()
                .and_then(|block| block.image_path.clone())
        };
        // A paragraph whose only drawing is a text box: the picture inside that
        // text box's own story is not this paragraph's picture.
        let inner_text_box = text_box(
            false,
            r#"<wp:extent cx="635000" cy="317500"/>"#,
            &nested(Payload::Picture, false),
        )
        .replacen(&format!("<w:drawing {NS}>"), "<w:drawing>", 1);
        assert_eq!(story_image(&inner_text_box), None);
        let (runs, _) = parse(&text_box(
            true,
            outer_extent,
            &format!("<w:t>X</w:t>{inner_text_box}<w:t>Y</w:t>"),
        ));
        let [DocRun::Shape(outer)] = runs.as_slice() else {
            panic!("outer text box missing: {runs:?}")
        };
        let legacy_text: Vec<&str> = outer.text_blocks.iter().map(|b| b.text.as_str()).collect();
        assert_eq!(
            legacy_text,
            vec!["BEFOREXYAFTER"],
            "nested story text leaked"
        );
        // A blip without its own wp container never resolves against the
        // containing drawing (here given its own picture fill).
        let orphan = format!(
            r#"<w:drawing><a:graphic>{}</a:graphic></w:drawing>"#,
            graphic_data(Payload::Picture)
        );
        let (runs, _) = parse(&text_box(true, outer_extent, &orphan).replace(
            r#"<a:prstGeom prst="rect"/></wps:spPr>"#,
            r#"<a:prstGeom prst="rect"/><a:blipFill><a:blip r:embed="rIdImg"/></a:blipFill></wps:spPr>"#,
        ));
        let [DocRun::Shape(outer)] = runs.as_slice() else {
            panic!("outer text box missing: {runs:?}")
        };
        assert_eq!(
            outer.text_blocks.first().and_then(|b| b.image_path.clone()),
            None
        );
        // Control: a paragraph's own picture still resolves.
        assert_eq!(
            story_image(&nested(Payload::Picture, false)).as_deref(),
            Some("word/media/inner.png")
        );
    }

    /// The legacy text box text walk skips every nested story under a run: a
    /// VML `v:textbox` (both `mc:AlternateContent` branches carry the same
    /// story) and one inside a ruby base.
    #[test]
    fn legacy_story_text_skips_nested_stories() {
        let text_of = |paragraph_body: &str| {
            let xml = format!(
                r#"<w:p {NS} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                  xmlns:v="urn:schemas-microsoft-com:vml">{paragraph_body}</w:p>"#
            );
            let doc = roxmltree::Document::parse(&xml).expect("paragraph fixture");
            super::extract_simple_paragraph_text(
                &StyleMap::default(),
                &mut NumberingMap::default(),
                doc.root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
            )
            .map(|block| block.text)
        };
        let story = "<w:txbxContent><w:p><w:r><w:t>IN</w:t></w:r></w:p></w:txbxContent>";
        let alternate = format!(
            r#"<w:r><w:t>A</w:t></w:r><w:r><mc:AlternateContent>
            <mc:Choice Requires="wps"><w:drawing><wps:txbx>{story}</wps:txbx></w:drawing></mc:Choice>
            <mc:Fallback><w:pict><v:shape><v:textbox>{story}</v:textbox></v:shape></w:pict></mc:Fallback>
            </mc:AlternateContent></w:r><w:r><w:t>B</w:t></w:r>"#
        );
        assert_eq!(text_of(&alternate).as_deref(), Some("AB"));
        let ruby = format!(
            r#"<w:r><w:ruby><w:rt><w:r><w:t>k</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>K</w:t>
            <w:pict><v:shape><v:textbox>{story}</v:textbox></v:shape></w:pict></w:r></w:rubyBase></w:ruby></w:r>"#
        );
        assert_eq!(text_of(&ruby).as_deref(), Some("K"));
    }

    /// #1779: an outer drawing without its own `wp:extent` does not borrow a
    /// nested drawing's extent. The inline text box (sized from `wp:extent`)
    /// is omitted with the missing-extent diagnostic; the anchored one is sized
    /// from its own `a:xfrm` and is unaffected.
    #[test]
    fn missing_outer_extent_does_not_borrow_nested_extent() {
        for payload in [Payload::Group, Payload::Picture, Payload::Chart] {
            let inner = nested(payload, false);
            let (runs, diagnostics) = parse(&text_box(false, "", &inner));
            assert!(
                runs.is_empty(),
                "{payload:?}: inline text box kept: {runs:?}"
            );
            assert_eq!(
                diagnostics,
                vec![PARSE_DIAGNOSTIC_CODE_MISSING_DRAWING_EXTENT]
            );

            let (runs, diagnostics) = parse(&text_box(true, "", &inner));
            let [DocRun::Shape(outer)] = runs.as_slice() else {
                panic!("{payload:?}: anchored text box missing: {runs:?}")
            };
            assert_eq!((outer.width_pt, outer.height_pt), (300.0, 100.0));
            assert!(diagnostics.is_empty(), "{payload:?}: {diagnostics:?}");
        }
    }
}
