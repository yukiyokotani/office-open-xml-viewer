//! Lines of shapes, connectors and pictures: a local `<a:ln>` over the theme line that
//! `<a:lnRef>` names.

use crate::fill::{line_properties_to_stroke, parse_color_node};
use crate::theme::{PptxRawSchemeResolver, PptxSchemeResolver, PptxThemeSource};
use crate::types::*;
use crate::{attr, child};
use ooxml_common::line::{
    parse_line_properties, LineDash, LineEnd, LineJoin, LinePaint, LineProperties,
};
use std::collections::HashMap;

/// Merge an optional local `<a:ln>` over the inherited line style.
///
/// CT_LineProperties is field-wise: PowerPoint commonly writes a local line
/// containing only head/tail-end defaults while the paint and width remain in
/// `p:style/a:lnRef`. Treating the mere presence of that partial node as a
/// replacement drops the visible theme outline.
pub(crate) fn merge_local_stroke(
    ln_node: Option<roxmltree::Node<'_, '_>>,
    inherited: Option<Stroke>,
    theme: &HashMap<String, String>,
) -> Option<Stroke> {
    let Some(ln) = ln_node else {
        return inherited;
    };
    let properties = parse_line_properties(
        ln,
        &PptxSchemeResolver { theme },
        ooxml_common::color::TintMode::PowerPointLinear,
    );
    if matches!(properties.paint, Some(LinePaint::NoFill)) {
        return None;
    }

    let parsed = line_properties_to_stroke(&properties, None);
    let ln_width = properties.width;
    let has_dash = properties.dash.is_some();
    let ln_dash = preset_dash(&properties);
    let ln_custom_dash = custom_dash(&properties);
    let has_cap = properties.cap.is_some();
    let ln_cap = properties.cap.as_deref().and_then(canvas_line_cap);
    let has_head = properties.head_end.is_some();
    let ln_head = properties.head_end.as_ref().and_then(to_arrow_end);
    let has_tail = properties.tail_end.is_some();
    let ln_tail = properties.tail_end.as_ref().and_then(to_arrow_end);
    let has_cmpd = properties.compound.is_some();
    let ln_cmpd = properties.compound.clone().filter(|value| value != "sng");
    let has_join = properties.join.is_some();
    let (ln_join, ln_miter_limit) = line_join(&properties);
    let has_alignment = properties.alignment.is_some();
    let ln_alignment = properties
        .alignment
        .clone()
        .filter(|value| matches!(value.as_str(), "ctr" | "in"));

    match (parsed, inherited) {
        (Some(authored), base) => Some(Stroke {
            color: authored.color,
            width: ln_width.unwrap_or_else(|| base.as_ref().map(|s| s.width).unwrap_or(9525)),
            fill: authored.fill,
            dash_style: if has_dash {
                ln_dash
            } else {
                authored
                    .dash_style
                    .or_else(|| base.as_ref().and_then(|s| s.dash_style.clone()))
            },
            custom_dash: if has_dash {
                ln_custom_dash
            } else {
                base.as_ref()
                    .map(|stroke| stroke.custom_dash.clone())
                    .unwrap_or_default()
            },
            line_cap: if has_cap {
                ln_cap
            } else {
                authored
                    .line_cap
                    .or_else(|| base.as_ref().and_then(|s| s.line_cap.clone()))
            },
            line_join: if has_join {
                ln_join
            } else {
                base.as_ref().and_then(|stroke| stroke.line_join.clone())
            },
            miter_limit: if has_join {
                ln_miter_limit
            } else {
                base.as_ref().and_then(|stroke| stroke.miter_limit)
            },
            alignment: if has_alignment {
                ln_alignment
            } else {
                base.as_ref().and_then(|stroke| stroke.alignment.clone())
            },
            head_end: if has_head {
                ln_head
            } else {
                authored
                    .head_end
                    .or_else(|| base.as_ref().and_then(|s| s.head_end.clone()))
            },
            tail_end: if has_tail {
                ln_tail
            } else {
                authored
                    .tail_end
                    .or_else(|| base.as_ref().and_then(|s| s.tail_end.clone()))
            },
            cmpd: if has_cmpd {
                ln_cmpd
            } else {
                authored
                    .cmpd
                    .or_else(|| base.as_ref().and_then(|s| s.cmpd.clone()))
            },
        }),
        (None, Some(base)) => Some(Stroke {
            color: base.color,
            width: ln_width.unwrap_or(base.width),
            fill: base.fill,
            dash_style: if has_dash { ln_dash } else { base.dash_style },
            custom_dash: if has_dash {
                ln_custom_dash
            } else {
                base.custom_dash
            },
            line_cap: if has_cap { ln_cap } else { base.line_cap },
            line_join: if has_join { ln_join } else { base.line_join },
            miter_limit: if has_join {
                ln_miter_limit
            } else {
                base.miter_limit
            },
            alignment: if has_alignment {
                ln_alignment
            } else {
                base.alignment
            },
            head_end: if has_head { ln_head } else { base.head_end },
            tail_end: if has_tail { ln_tail } else { base.tail_end },
            cmpd: if has_cmpd { ln_cmpd } else { base.cmpd },
        }),
        (None, None) => None,
    }
}

/// Resolve `p:style/a:lnRef` into the inherited line component. The complete
/// theme line recipe will move to the shared format-scheme model; until then,
/// keeping this fallback in one place prevents shapes, connectors and pictures
/// from disagreeing about the same CT_ShapeStyle component.
pub(crate) fn parse_style_stroke(
    style_node: Option<roxmltree::Node<'_, '_>>,
    theme_source: &(impl PptxThemeSource + ?Sized),
) -> Option<Stroke> {
    let line_ref = style_node.and_then(|style| child(style, "lnRef"))?;
    resolve_style_line_ref(line_ref, theme_source)
}

pub(crate) fn resolve_style_line_ref(
    line_ref: roxmltree::Node<'_, '_>,
    theme_source: &(impl PptxThemeSource + ?Sized),
) -> Option<Stroke> {
    let theme = theme_source.colors();
    let index = attr(&line_ref, "idx")
        .and_then(|value| value.parse::<usize>().ok())
        .unwrap_or(1);
    let reference_color = parse_color_node(line_ref, theme);
    let reference_stroke = |color: String| Stroke {
        color,
        width: 9525,
        fill: None,
        dash_style: None,
        custom_dash: Vec::new(),
        line_cap: None,
        line_join: None,
        miter_limit: None,
        alignment: None,
        head_end: None,
        tail_end: None,
        cmpd: None,
    };
    let Some(format_scheme) = theme_source.format_scheme() else {
        return reference_color.map(reference_stroke);
    };
    let entry = match format_scheme.lookup_line_ref(index) {
        ooxml_common::theme::StyleMatrixLookup::NoStyle => return None,
        ooxml_common::theme::StyleMatrixLookup::Missing => {
            return reference_color.map(reference_stroke);
        }
        ooxml_common::theme::StyleMatrixLookup::Entry(entry) => entry,
    };
    let entry_xml = entry.to_xml().ok()?;
    let document = roxmltree::Document::parse(&entry_xml).ok()?;
    let line = document.root_element().children().find(|node| {
        node.is_element()
            && node.tag_name().name() == "ln"
            && ooxml_common::ns::is_a_ns(node.tag_name().namespace())
    })?;
    let base_resolver = PptxRawSchemeResolver { theme };
    let resolver = ooxml_common::color::StyleMatrixColorResolver::new(
        &base_resolver,
        reference_color.as_deref(),
    );
    let mut properties = parse_line_properties(
        line,
        &resolver,
        ooxml_common::color::TintMode::PowerPointLinear,
    );
    if properties.paint.is_none() {
        properties.paint = reference_color.map(|color| LinePaint::Solid { color: Some(color) });
    }
    line_properties_to_stroke(&properties, None)
}

pub(crate) fn style_line_ref_is_explicit_no_line(
    line_ref: roxmltree::Node<'_, '_>,
    theme_source: &(impl PptxThemeSource + ?Sized),
) -> bool {
    use ooxml_common::theme::StyleMatrixLookup;

    let index = attr(&line_ref, "idx")
        .and_then(|value| value.parse::<usize>().ok())
        .unwrap_or(0);
    if index == 0 {
        return true;
    }
    let Some(format_scheme) = theme_source.format_scheme() else {
        return false;
    };
    let StyleMatrixLookup::Entry(entry) = format_scheme.lookup_line_ref(index) else {
        return false;
    };
    let Ok(entry_xml) = entry.to_xml() else {
        return false;
    };
    let Ok(document) = roxmltree::Document::parse(&entry_xml) else {
        return false;
    };
    let Some(line) = document.root_element().children().find(|node| {
        node.is_element()
            && node.tag_name().name() == "ln"
            && ooxml_common::ns::is_a_ns(node.tag_name().namespace())
    }) else {
        return false;
    };
    let reference_color = parse_color_node(line_ref, theme_source.colors());
    let raw_resolver = PptxRawSchemeResolver {
        theme: theme_source.colors(),
    };
    let resolver = ooxml_common::color::StyleMatrixColorResolver::new(
        &raw_resolver,
        reference_color.as_deref(),
    );
    matches!(
        parse_line_properties(
            line,
            &resolver,
            ooxml_common::color::TintMode::PowerPointLinear,
        )
        .paint,
        Some(LinePaint::NoFill)
    )
}

fn canvas_line_cap(cap: &str) -> Option<String> {
    match cap {
        "rnd" => Some("round".to_owned()),
        "sq" => Some("square".to_owned()),
        "flat" => Some("butt".to_owned()),
        _ => None,
    }
}

fn preset_dash(line: &LineProperties) -> Option<String> {
    match line.dash.as_ref() {
        Some(LineDash::Preset(Some(value))) if value != "solid" => Some(value.clone()),
        _ => None,
    }
}

pub(crate) fn custom_dash(line: &LineProperties) -> Vec<StrokeDashSegment> {
    match line.dash.as_ref() {
        Some(LineDash::Custom(stops)) => stops
            .iter()
            .map(|stop| StrokeDashSegment {
                dash: stop.dash / 100_000.0,
                space: stop.space / 100_000.0,
            })
            .collect(),
        _ => Vec::new(),
    }
}

pub(crate) fn line_join(line: &LineProperties) -> (Option<String>, Option<f64>) {
    match line.join.as_ref() {
        Some(LineJoin::Round) => (Some("round".to_owned()), None),
        Some(LineJoin::Bevel) => (Some("bevel".to_owned()), None),
        Some(LineJoin::Miter { limit }) => (
            Some("miter".to_owned()),
            limit.map(|value| value as f64 / 100_000.0),
        ),
        None => (None, None),
    }
}

fn to_arrow_end(end: &LineEnd) -> Option<ArrowEnd> {
    let kind = end.kind.clone().unwrap_or_else(|| "none".to_owned());
    (kind != "none").then(|| ArrowEnd {
        kind,
        w: end.width.clone().unwrap_or_else(|| "med".to_owned()),
        len: end.length.clone().unwrap_or_else(|| "med".to_owned()),
    })
}
