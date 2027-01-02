//! DrawingML colours, fills and lines of worksheet drawings.

use crate::types::*;
use ooxml_common::theme::ThemeFormatScheme;

/// Resolves a `<a:schemeClr val>` name to its base theme hex (no `#`) the way
/// xlsx stores its palette, for the shared [`ooxml_common::color::parse_color_node`].
/// `theme_colors` is collected in OOXML clrScheme document order: dk1, lt1, dk2,
/// lt2, accent1..accent6, hlink, folHlink (see `parse_theme_colors`), each
/// `#RRGGBB`. The `#` is stripped here because the shared transform wants clean
/// hex; `parse_solid_fill` re-adds it for the returned color.
///
/// Shared with the chart parser (`chart::extract_solid_fill_in_drawingml`) so a
/// single positional-slot table serves every xlsx DrawingML color path — the
/// chart module previously carried a private copy with `bg2`/`tx2` mapped to the
/// wrong slots (§20.1.6.2).
pub(crate) struct XlsxSchemeResolver<'a> {
    pub(crate) theme_colors: &'a [String],
}

impl ooxml_common::color::ThemeResolver for XlsxSchemeResolver<'_> {
    fn resolve_scheme_color(&self, name: &str) -> Option<String> {
        // Positional index into the clrScheme-order palette. dk1/lt1 and dk2/lt2
        // are the light/dark logical pairs (the earlier local mapping had them
        // swapped, which darkened shapes that painted "lt1", the paper colour).
        let idx = match name {
            "dk1" | "tx1" => 0,
            "lt1" | "bg1" => 1,
            "dk2" | "tx2" => 2,
            "lt2" | "bg2" => 3,
            "accent1" => 4,
            "accent2" => 5,
            "accent3" => 6,
            "accent4" => 7,
            "accent5" => 8,
            "accent6" => 9,
            "hlink" => 10,
            "folHlink" => 11,
            _ => return None,
        };
        self.theme_colors
            .get(idx)
            .map(|hex| hex.trim_start_matches('#').to_owned())
    }
}

/// Resolve a DrawingML `<a:solidFill>` (or any color container) to `#RRGGBB`
/// (uppercase). Thin wrapper over the shared
/// [`ooxml_common::color::parse_color_node`]: the color grammar
/// (srgbClr/sysClr/prstClr/schemeClr + transforms lumMod/tint/…) lives there;
/// [`XlsxSchemeResolver`] supplies the positional theme-palette lookup. xlsx
/// re-applies its own `#`-prefix + uppercase convention on the shared output
/// (which is already uppercase, no `#`). Without the transforms an accent with
/// e.g. `lumMod 20% + lumOff 80%` (a light tint) would render at full strength.
pub(crate) fn parse_solid_fill(
    fill_node: &roxmltree::Node,
    theme_colors: &[String],
) -> Option<String> {
    ooxml_common::color::parse_color_node(
        *fill_node,
        &XlsxSchemeResolver { theme_colors },
        ooxml_common::color::TintMode::PowerPointLinear,
    )
    .map(|hex| format!("#{}", hex.to_uppercase()))
}

pub(crate) fn parse_xlsx_drawingml_fill(
    fill: roxmltree::Node,
    resolver: &dyn ooxml_common::color::ThemeResolver,
) -> Option<ShapeFill> {
    let tint_mode = ooxml_common::color::TintMode::PowerPointLinear;
    match fill.tag_name().name() {
        "solidFill" => {
            ooxml_common::color::parse_color_node(fill, resolver, tint_mode).map(|color| {
                ShapeFill::Solid {
                    color: format!("#{}", color.to_uppercase()),
                }
            })
        }
        "gradFill" => {
            let gradient = ooxml_common::fill::parse_grad_fill(fill, resolver, tint_mode)?;
            Some(ShapeFill::Gradient {
                stops: gradient.stops,
                angle: gradient.angle,
                grad_type: gradient.grad_type,
                scaled: gradient.scaled,
                path: gradient.path,
                fill_to_rect: gradient.fill_to_rect,
                tile_rect: gradient.tile_rect,
                flip: gradient.flip,
                rot_with_shape: gradient.rot_with_shape,
            })
        }
        "pattFill" => {
            let pattern = ooxml_common::fill::parse_patt_fill(fill, resolver, tint_mode);
            Some(ShapeFill::Pattern {
                fg: pattern.fg,
                bg: pattern.bg,
                preset: pattern.preset,
            })
        }
        "noFill" => None,
        _ => None,
    }
}

pub(crate) fn xlsx_fill_fallback_color(fill: &ShapeFill) -> Option<String> {
    match fill {
        ShapeFill::Solid { color } => Some(color.clone()),
        ShapeFill::Gradient { stops, .. } => stops
            .iter()
            .rev()
            .find(|stop| !stop.color.ends_with("00"))
            .or_else(|| stops.last())
            .map(|stop| format!("#{}", stop.color.to_uppercase())),
        ShapeFill::Pattern { fg, .. } => Some(format!("#{}", fg.to_uppercase())),
        // Not produced by the SpreadsheetML parser (OpenDocument fills).
        ShapeFill::Hatch { color, .. } => Some(color.clone()),
        ShapeFill::Image { .. } => None,
    }
}

pub(crate) fn resolve_xlsx_fill_ref(
    fill_ref: roxmltree::Node,
    theme_colors: &[String],
    format_scheme: &ThemeFormatScheme,
) -> Option<ShapeFill> {
    use ooxml_common::theme::StyleMatrixLookup;

    let index = fill_ref.attribute("idx")?.parse::<usize>().ok()?;
    let StyleMatrixLookup::Entry(entry) = format_scheme.lookup_fill_ref(index) else {
        return None;
    };
    let entry_xml = entry.to_xml().ok()?;
    let document = roxmltree::Document::parse(&entry_xml).ok()?;
    let fill = document
        .root_element()
        .children()
        .find(|node| node.is_element())?;
    let base_resolver = XlsxSchemeResolver { theme_colors };
    let reference_color = ooxml_common::color::parse_color_node(
        fill_ref,
        &base_resolver,
        ooxml_common::color::TintMode::PowerPointLinear,
    );
    let resolver = ooxml_common::color::StyleMatrixColorResolver::new(
        &base_resolver,
        reference_color.as_deref(),
    );
    parse_xlsx_drawingml_fill(fill, &resolver)
}

/// Resolve an XLSX shape's `a:lnRef` against the complete DrawingML format
/// scheme. ST_StyleMatrixColumnIndex is one-based and `0` means no style
/// (§20.1.10.57). The optional reference color substitutes `phClr`; fixed
/// colors in the recipe remain valid without it (§20.1.4.2.19).
pub(crate) fn resolve_xlsx_line_ref(
    line_ref: roxmltree::Node,
    theme_colors: &[String],
    format_scheme: &ThemeFormatScheme,
) -> Option<ooxml_common::line::LineProperties> {
    use ooxml_common::theme::StyleMatrixLookup;

    let index = line_ref.attribute("idx")?.parse::<usize>().ok()?;
    let StyleMatrixLookup::Entry(entry) = format_scheme.lookup_line_ref(index) else {
        return None;
    };
    let entry_xml = entry.to_xml().ok()?;
    let document = roxmltree::Document::parse(&entry_xml).ok()?;
    let line = document.root_element().children().find(|node| {
        node.is_element()
            && node.tag_name().name() == "ln"
            && ooxml_common::ns::is_a_ns(node.tag_name().namespace())
    })?;
    let base_resolver = XlsxSchemeResolver { theme_colors };
    let reference_color = ooxml_common::color::parse_color_node(
        line_ref,
        &base_resolver,
        ooxml_common::color::TintMode::PowerPointLinear,
    );
    let resolver = ooxml_common::color::StyleMatrixColorResolver::new(
        &base_resolver,
        reference_color.as_deref(),
    );
    let mut properties = ooxml_common::line::parse_line_properties(
        line,
        &resolver,
        ooxml_common::color::TintMode::PowerPointLinear,
    );
    if properties.paint.is_none() {
        properties.paint = reference_color
            .map(|color| ooxml_common::line::LinePaint::Solid { color: Some(color) });
    }
    Some(properties)
}

#[derive(Default)]
pub(crate) struct XlsxLineWireProperties {
    pub(crate) color: Option<String>,
    pub(crate) width: i64,
    pub(crate) fill: Option<ShapeStrokeFill>,
    pub(crate) dash_style: Option<String>,
    pub(crate) custom_dash: Vec<ShapeLineDashSegment>,
    pub(crate) line_cap: Option<String>,
    pub(crate) line_join: Option<String>,
    pub(crate) miter_limit: Option<f64>,
    pub(crate) alignment: Option<String>,
    pub(crate) cmpd: Option<String>,
    pub(crate) head_end: Option<ShapeLineEnd>,
    pub(crate) tail_end: Option<ShapeLineEnd>,
}

fn xlsx_line_end(end: &ooxml_common::line::LineEnd) -> Option<ShapeLineEnd> {
    let kind = end.kind.as_deref().unwrap_or("none");
    (kind != "none").then(|| ShapeLineEnd {
        r#type: kind.to_owned(),
        w: end.width.clone().unwrap_or_else(|| "med".to_owned()),
        len: end.length.clone().unwrap_or_else(|| "med".to_owned()),
    })
}

pub(crate) fn xlsx_line_wire_properties(
    line: &ooxml_common::line::LineProperties,
) -> XlsxLineWireProperties {
    let (color, fill) = match line.paint.as_ref() {
        Some(ooxml_common::line::LinePaint::Solid { color }) => (color.clone(), None),
        Some(ooxml_common::line::LinePaint::Gradient(Some(gradient))) => {
            let color = gradient
                .stops
                .iter()
                .rev()
                .find(|stop| !stop.color.ends_with("00"))
                .or_else(|| gradient.stops.last())
                .map(|stop| stop.color.clone());
            (
                color,
                Some(ShapeStrokeFill::Gradient {
                    stops: gradient.stops.clone(),
                    angle: gradient.angle,
                    grad_type: gradient.grad_type.clone(),
                    scaled: gradient.scaled,
                    path: gradient.path.clone(),
                    fill_to_rect: gradient.fill_to_rect.clone(),
                    tile_rect: gradient.tile_rect.clone(),
                    flip: gradient.flip.clone(),
                    rot_with_shape: gradient.rot_with_shape,
                }),
            )
        }
        Some(ooxml_common::line::LinePaint::Pattern(pattern)) => (
            Some(pattern.fg.clone()),
            Some(ShapeStrokeFill::Pattern {
                fg: pattern.fg.clone(),
                bg: pattern.bg.clone(),
                preset: pattern.preset.clone(),
            }),
        ),
        Some(ooxml_common::line::LinePaint::NoFill)
        | Some(ooxml_common::line::LinePaint::Gradient(None))
        | None => (None, None),
    };
    let color = color.map(|color| format!("#{}", color.trim_start_matches('#').to_uppercase()));
    let width = color
        .as_ref()
        .map(|_| line.width.unwrap_or(9525))
        .unwrap_or(0);
    let (dash_style, custom_dash) = match line.dash.as_ref() {
        Some(ooxml_common::line::LineDash::Preset(Some(value))) if value != "solid" => {
            (Some(value.clone()), Vec::new())
        }
        Some(ooxml_common::line::LineDash::Custom(stops)) => (
            None,
            stops
                .iter()
                .map(|stop| ShapeLineDashSegment {
                    dash: stop.dash / 100_000.0,
                    space: stop.space / 100_000.0,
                })
                .collect(),
        ),
        _ => (None, Vec::new()),
    };
    let line_cap = line.cap.as_deref().and_then(|cap| match cap {
        "rnd" => Some("round".to_owned()),
        "sq" => Some("square".to_owned()),
        "flat" => Some("butt".to_owned()),
        _ => None,
    });
    let (line_join, miter_limit) = match line.join.as_ref() {
        Some(ooxml_common::line::LineJoin::Round) => (Some("round".to_owned()), None),
        Some(ooxml_common::line::LineJoin::Bevel) => (Some("bevel".to_owned()), None),
        Some(ooxml_common::line::LineJoin::Miter { limit }) => (
            Some("miter".to_owned()),
            limit.map(|value| value as f64 / 100_000.0),
        ),
        None => (None, None),
    };
    XlsxLineWireProperties {
        color,
        width,
        fill,
        dash_style,
        custom_dash,
        line_cap,
        line_join,
        miter_limit,
        alignment: line
            .alignment
            .clone()
            .filter(|value| matches!(value.as_str(), "ctr" | "in")),
        cmpd: line
            .compound
            .clone()
            .filter(|value| value.as_str() != "sng"),
        head_end: line.head_end.as_ref().and_then(xlsx_line_end),
        tail_end: line.tail_end.as_ref().and_then(xlsx_line_end),
    }
}
