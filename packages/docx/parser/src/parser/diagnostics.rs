//! Parse diagnostics of the document part.
use super::*;

pub(super) const DOCUMENT_PART: &str = "word/document.xml";

pub(super) const MAX_POSITIVE_COORDINATE: i64 = 27_273_042_316_900;

#[derive(Debug, Clone, Copy, Eq, PartialEq)]
pub(super) struct PendingParseDiagnostic {
    pub(super) code: &'static str,
    severity: DiagnosticSeverity,
}

pub(super) fn push_pending_parse_diagnostic(
    diagnostics: &mut Vec<PendingParseDiagnostic>,
    code: &'static str,
    severity: DiagnosticSeverity,
) {
    if diagnostics.iter().any(|diagnostic| diagnostic.code == code) {
        return;
    }
    diagnostics.push(PendingParseDiagnostic { code, severity });
}

pub(super) fn push_parse_diagnostic(
    diagnostics: &mut Vec<ParseDiagnostic>,
    code: &'static str,
    severity: DiagnosticSeverity,
    path: &[usize],
) {
    // The emitted-body cursor increases monotonically across commits, and each
    // pending set is already deduplicated by code. Therefore `(code, path)` is
    // unique by construction; a global linear scan here would turn N
    // diagnostic-bearing body children into O(N²) hostile-input work.
    diagnostics.push(ParseDiagnostic {
        code: code.to_string(),
        severity,
        part: DOCUMENT_PART.to_string(),
        path: path.to_vec(),
    });
}

pub(super) fn commit_pending_parse_diagnostics(
    pending: Vec<PendingParseDiagnostic>,
    path: &[usize],
    diagnostics: &mut Vec<ParseDiagnostic>,
) {
    for diagnostic in pending {
        push_parse_diagnostic(diagnostics, diagnostic.code, diagnostic.severity, path);
    }
}

fn is_supported_text_effect(value: &str) -> bool {
    matches!(
        value,
        "blinkBackground" | "lights" | "antsBlack" | "antsRed" | "shimmer" | "sparkle" | "none"
    )
}

pub(super) fn collect_text_effect_diagnostic(
    run_properties: Option<roxmltree::Node>,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) {
    let Some(effect) = run_properties.and_then(|properties| child_w(properties, "effect")) else {
        return;
    };
    match attr_w(effect, "val").as_deref() {
        Some("none") => {}
        Some(value) if is_supported_text_effect(value) => push_pending_parse_diagnostic(
            diagnostics,
            PARSE_DIAGNOSTIC_CODE_UNSUPPORTED_TEXT_EFFECT,
            PARSE_DIAGNOSTIC_SEVERITY_UNSUPPORTED_TEXT_EFFECT,
        ),
        _ => push_pending_parse_diagnostic(
            diagnostics,
            PARSE_DIAGNOSTIC_CODE_INVALID_TEXT_EFFECT_VALUE,
            PARSE_DIAGNOSTIC_SEVERITY_INVALID_TEXT_EFFECT_VALUE,
        ),
    }
}

/// Diagnose only extent decisions made by the real DrawingML acquisition path.
///
/// An anchored shape/group obtains its geometry from `a:xfrm`, so `wp:extent`
/// is not a retention precondition there. For a picture/chart, missing or
/// invalid extent is reported only when the other payload input resolves and
/// no run was emitted. An inline group/shape payload ([`inline_group_payload`],
/// [`inline_wps_payload`]) is never retained without a usable extent, so it is
/// reported whenever its extent is missing or invalid. A valid zero extent is
/// reported only when an Image/Chart run was actually retained. This keeps the
/// fixed "was omitted" messages factual.
pub(super) fn collect_drawing_extent_diagnostic(
    container: roxmltree::Node,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    runs: &[DocRun],
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) {
    if drawing_container_hidden(container) {
        return;
    }

    let retained_extent_consumer = runs.iter().any(|run| {
        matches!(
            run,
            DocRun::Image(_) | DocRun::Chart(_) | DocRun::UnavailableDrawing(_)
        )
    });
    // An inline group/shape payload is sized from `wp:extent` exactly like a
    // picture (§20.4.2.7), so a missing/invalid extent omits it too.
    let inline_extent_shape = drawing_container_flows_inline(container)
        && (inline_group_payload(container).is_some() || inline_wps_payload(container).is_some());
    if !retained_extent_consumer && !inline_extent_shape {
        // The anchored group/shape branches size from `a:xfrm` and never
        // consult `wp:extent`; do not blame extent if such a payload is present.
        if drawing_payload_nodes(container)
            .any(|node| matches!(node.tag_name().name(), "wgp" | "wsp"))
        {
            return;
        }
        let chart_resolves = drawing_graphic_data(container)
            .filter(|graphic_data| {
                graphic_data.attribute("uri").is_some_and(|uri| {
                    uri.contains("drawingml/2006/chart")
                        || uri.contains("chartex")
                        || uri.contains("chartEx")
                })
            })
            .and_then(|graphic_data| {
                story_bounded_descendants(graphic_data)
                    .find(|node| node.tag_name().name() == "chart")
            })
            .and_then(|chart| {
                attr_ns(
                    &chart,
                    relationships::TRANSITIONAL,
                    relationships::STRICT,
                    "id",
                )
            })
            .is_some_and(|rid| chart_map.contains_key(rid));
        let blip_resolves = drawing_payload_nodes(container)
            .find(|node| node.tag_name().name() == "blip")
            .and_then(|blip| resolve_blip_urls(blip, media_map))
            .is_some();
        if !chart_resolves && !blip_resolves {
            return;
        }
    }

    match drawing_extent(container) {
        DrawingExtent::Missing if !retained_extent_consumer => push_pending_parse_diagnostic(
            diagnostics,
            PARSE_DIAGNOSTIC_CODE_MISSING_DRAWING_EXTENT,
            PARSE_DIAGNOSTIC_SEVERITY_MISSING_DRAWING_EXTENT,
        ),
        DrawingExtent::Invalid if !retained_extent_consumer => push_pending_parse_diagnostic(
            diagnostics,
            PARSE_DIAGNOSTIC_CODE_INVALID_DRAWING_EXTENT,
            PARSE_DIAGNOSTIC_SEVERITY_INVALID_DRAWING_EXTENT,
        ),
        DrawingExtent::Valid { cx, cy } if retained_extent_consumer && (cx == 0 || cy == 0) => {
            push_pending_parse_diagnostic(
                diagnostics,
                PARSE_DIAGNOSTIC_CODE_DEGENERATE_DRAWING_EXTENT,
                PARSE_DIAGNOSTIC_SEVERITY_DEGENERATE_DRAWING_EXTENT,
            );
        }
        DrawingExtent::Missing | DrawingExtent::Invalid | DrawingExtent::Valid { .. } => {}
    }
}
