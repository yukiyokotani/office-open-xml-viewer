//! Fills, lines and geometry of DrawingML shapes, with their theme references.
use super::*;

/// Result of inspecting a shape's spPr for a direct fill.
///
/// ECMA-376 §20.1.8.44 (noFill): an explicit `<a:noFill/>` is a direct fill
/// property and therefore overrides the shape's style reference. We must
/// distinguish it from "no fill element present" (where the wps:style/fillRef
/// recipe applies). Collapsing both into `None` makes a no-fill shape pick up
/// the theme gradient referenced by fillRef, which is wrong.
pub(super) enum FillSpec {
    /// A direct solidFill/gradFill was present and resolved.
    Explicit(Box<ShapeFill>),
    /// An explicit `<a:noFill/>` — the shape is intentionally unfilled.
    NoFill,
    /// No direct fill element at all — defer to wps:style/fillRef.
    Absent,
}

/// Parse a shape's direct fill (solidFill / gradFill / noFill), reporting which
/// of the three states applies so the caller can decide whether to fall back to
/// the style's fillRef.
pub(super) fn parse_shape_fill(
    sp_pr: roxmltree::Node,
    theme: &ThemeColors,
    media_map: &HashMap<String, String>,
) -> FillSpec {
    for child in sp_pr.children().filter(|n| n.is_element()) {
        match child.tag_name().name() {
            "solidFill" => {
                return match resolve_color_element(child, theme) {
                    Some(c) => FillSpec::Explicit(Box::new(ShapeFill::Solid { color: c })),
                    // A solidFill whose color failed to resolve is still an
                    // explicit, direct fill declaration — do not fall back to
                    // the style reference.
                    None => FillSpec::NoFill,
                };
            }
            "gradFill" => {
                return match parse_grad_fill(child, theme) {
                    Some(f) => FillSpec::Explicit(Box::new(f)),
                    None => FillSpec::NoFill,
                };
            }
            "pattFill" => {
                let resolver = DocxSchemeResolver {
                    theme,
                    placeholder_color: None,
                };
                return match parse_docx_drawingml_fill(child, &resolver) {
                    Some(fill) => FillSpec::Explicit(Box::new(fill)),
                    None => FillSpec::NoFill,
                };
            }
            "blipFill" => {
                // §20.1.8.14: a direct picture fill is an authored fill even
                // when its relationship cannot be resolved. Never fall back to
                // wps:style/fillRef, which would replace the picture with an
                // unrelated theme paint.
                let Some(blip) = child
                    .children()
                    .find(|n| n.is_element() && n.tag_name().name() == "blip")
                else {
                    return FillSpec::NoFill;
                };
                let Some((image_path, mime_type, svg_image_path)) =
                    resolve_blip_urls(blip, media_map)
                else {
                    return FillSpec::NoFill;
                };
                let tile = child
                    .children()
                    .find(|n| n.is_element() && n.tag_name().name() == "tile")
                    .map(parse_tile)
                    .map(Box::new);
                let fill_rect = if tile.is_none() {
                    child
                        .children()
                        .find(|n| n.is_element() && n.tag_name().name() == "stretch")
                        .and_then(parse_fill_rect)
                } else {
                    None
                };
                return FillSpec::Explicit(Box::new(ShapeFill::Image {
                    vml: None,
                    // The dpi attribute stays unread: Office does not support it
                    // ([MS-OI29500] §21.3.2.2(a)); the picture's own sizes a tile.
                    image_path,
                    mime_type,
                    svg_image_path,
                    src_rect: parse_src_rect(child),
                    fill_rect,
                    tile,
                    // alphaModFix lives in the ordered chain (baked once).
                    alpha: None,
                    duotone: parse_blip_duotone_docx(child, theme),
                    blip_effects: parse_blip_effects_docx(child, theme, media_map),
                }));
            }
            "noFill" => return FillSpec::NoFill,
            _ => {}
        }
    }
    FillSpec::Absent
}

/// Resolve WPS `a:lnRef` through the complete DrawingML style-matrix entry.
/// `idx` is one-based and zero is the explicit no-style sentinel
/// (ECMA-376 §20.1.4.1.30, §20.1.10.57). The reference color substitutes
/// only `phClr`; a recipe with a concrete color remains valid when the optional
/// color child is absent.
fn resolve_wps_line_ref(
    line_ref: roxmltree::Node,
    theme: &ThemeColors,
) -> Option<ooxml_common::line::LineProperties> {
    use ooxml_common::theme::StyleMatrixLookup;

    let index = line_ref.attribute("idx")?.parse::<usize>().ok()?;
    let StyleMatrixLookup::Entry(entry) = theme.format_scheme.lookup_line_ref(index) else {
        return None;
    };
    let entry_xml = entry.to_xml().ok()?;
    let document = roxmltree::Document::parse(&entry_xml).ok()?;
    let line = document.root_element().children().find(|node| {
        node.is_element()
            && node.tag_name().name() == "ln"
            && ooxml_common::ns::is_a_ns(node.tag_name().namespace())
    })?;
    let reference_color = resolve_color_element(line_ref, theme);
    let base_resolver = DocxSchemeResolver {
        theme,
        placeholder_color: None,
    };
    let resolver = ooxml_common::color::StyleMatrixColorResolver::new(
        &base_resolver,
        reference_color.as_deref(),
    );
    let mut properties = ooxml_common::line::parse_line_properties(
        line,
        &resolver,
        ooxml_common::color::TintMode::WordLiteral,
    );
    if properties.paint.is_none() {
        properties.paint = reference_color
            .map(|color| ooxml_common::line::LinePaint::Solid { color: Some(color) });
    }
    Some(properties)
}

/// The `a:ln` of a `spPr`, completed by the theme line its `style` refers to.
pub(super) fn effective_drawing_line(
    sp_pr: roxmltree::Node,
    style_node: Option<roxmltree::Node>,
    theme: &ThemeColors,
) -> Option<ooxml_common::line::LineProperties> {
    let style_line = style_node
        .and_then(|st| {
            st.children()
                .find(|n| n.is_element() && n.tag_name().name() == "lnRef")
        })
        .and_then(|line_ref| resolve_wps_line_ref(line_ref, theme));
    let ln_node = sp_pr
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "ln");
    ln_node
        .map(|line| {
            let local = ooxml_common::line::parse_line_properties(
                line,
                &DocxSchemeResolver {
                    theme,
                    placeholder_color: None,
                },
                ooxml_common::color::TintMode::WordLiteral,
            );
            style_line
                .as_ref()
                .map_or_else(|| local.clone(), |style| local.with_fallback(style))
        })
        .or(style_line)
}

/// The paths of a `spPr` with `a:custGeom`, else its preset (a rectangle when it
/// states none) and adjustments.
pub(super) fn drawing_geometry(sp_pr: roxmltree::Node, cx: f64, cy: f64) -> DrawingGeometry {
    let child = |name: &str| {
        sp_pr
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == name)
    };
    if let Some(cg) = child("custGeom") {
        let (subpaths, paint) = parse_custom_geometry_with_paint(cg, cx, cy);
        return (subpaths, paint, None, Vec::new());
    }
    // The renderer reads the name and adjustments with the preset engine shared
    // with PPTX, which draws a preset it does not know as a rectangle.
    let prst_node = child("prstGeom");
    let prst = prst_node
        .and_then(|n| n.attribute("prst"))
        .unwrap_or("rect")
        .to_string();
    let adj_values = prst_node
        .map(ooxml_common::preset_geometry::parse_preset_adj)
        .unwrap_or_default();
    (Vec::new(), Vec::new(), Some(prst), adj_values)
}

type DrawingGeometry = (
    Vec<Vec<PathCmd>>,
    Vec<PathPaint>,
    Option<String>,
    Vec<Option<f64>>,
);

fn docx_line_end(end: &ooxml_common::line::LineEnd) -> Option<LineEnd> {
    let kind = end.kind.as_deref().unwrap_or("none");
    (kind != "none").then(|| LineEnd {
        r#type: kind.to_owned(),
        w: end.width.clone().unwrap_or_else(|| "med".to_owned()),
        len: end.length.clone().unwrap_or_else(|| "med".to_owned()),
    })
}

fn docx_line_dash(dash: &ooxml_common::line::LineDash) -> Option<String> {
    match dash {
        ooxml_common::line::LineDash::Preset(value) => value
            .as_ref()
            .filter(|value| value.as_str() != "solid")
            .cloned(),
        ooxml_common::line::LineDash::Custom(_) => None,
    }
}

#[derive(Default)]
pub(super) struct DocxLineWireProperties {
    pub(super) stroke: Option<String>,
    pub(super) width: f64,
    pub(super) fill: Option<ShapeStrokeFill>,
    pub(super) dash: Option<String>,
    pub(super) custom_dash: Vec<ShapeLineDashSegment>,
    pub(super) cap: Option<String>,
    pub(super) join: Option<String>,
    pub(super) miter_limit: Option<f64>,
    pub(super) alignment: Option<String>,
    pub(super) compound: Option<String>,
    pub(super) head_end: Option<LineEnd>,
    pub(super) tail_end: Option<LineEnd>,
}

pub(super) fn docx_line_wire_properties(
    line: &ooxml_common::line::LineProperties,
) -> DocxLineWireProperties {
    let (stroke, fill) = match line.paint.as_ref() {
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
                    stops: gradient
                        .stops
                        .iter()
                        .map(|stop| GradientStop {
                            position: stop.position,
                            color: stop.color.clone(),
                        })
                        .collect(),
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
    // An outline without paint keeps its authored width, which still moves the
    // insets of a text box; the default width belongs to a painted one.
    let width = line
        .width
        .unwrap_or(if stroke.is_some() { 9525 } else { 0 }) as f64
        / 12700.0;
    let cap = line.cap.as_deref().and_then(|cap| match cap {
        "rnd" => Some("round".to_owned()),
        "sq" => Some("square".to_owned()),
        "flat" => Some("butt".to_owned()),
        _ => None,
    });
    let (join, miter_limit) = match line.join.as_ref() {
        Some(ooxml_common::line::LineJoin::Round) => (Some("round".to_owned()), None),
        Some(ooxml_common::line::LineJoin::Bevel) => (Some("bevel".to_owned()), None),
        Some(ooxml_common::line::LineJoin::Miter { limit }) => (
            Some("miter".to_owned()),
            limit.map(|value| value as f64 / 100_000.0),
        ),
        None => (None, None),
    };
    let custom_dash = match line.dash.as_ref() {
        Some(ooxml_common::line::LineDash::Custom(stops)) => stops
            .iter()
            .map(|stop| ShapeLineDashSegment {
                // CT_DashStop values are percentages of the line width
                // (§20.1.8.17-.18); core uses the same relative unit.
                dash: stop.dash / 100_000.0,
                space: stop.space / 100_000.0,
            })
            .collect(),
        _ => Vec::new(),
    };
    DocxLineWireProperties {
        stroke,
        width,
        fill,
        dash: line.dash.as_ref().and_then(docx_line_dash),
        custom_dash,
        cap,
        join,
        miter_limit,
        alignment: line
            .alignment
            .clone()
            .filter(|value| matches!(value.as_str(), "ctr" | "in")),
        compound: line
            .compound
            .clone()
            .filter(|value| value.as_str() != "sng"),
        head_end: line.head_end.as_ref().and_then(docx_line_end),
        tail_end: line.tail_end.as_ref().and_then(docx_line_end),
    }
}

/// Resolve a wps:style/a:fillRef into a concrete ShapeFill using the theme's
/// fmtScheme/fillStyleLst (idx 1..) or bgFillStyleLst (idx 1000+). The fillRef
/// also carries an `EG_ColorChoice` child whose resolved color substitutes for
/// `phClr` placeholders in the recipe (ECMA-376 §20.1.4.1.7 / §20.1.4.1.30).
///
/// Resume / cover templates lean on this: their backgrounds are described
/// indirectly as `fillRef idx="1003"` with the actual color and gradient
/// parameters living in the theme part. Without this lookup, the shape ends
/// up with no fill and the cover panel renders blank.
pub(super) fn resolve_fill_ref(
    fill_ref: roxmltree::Node,
    theme: &ThemeColors,
) -> Option<ShapeFill> {
    use ooxml_common::theme::StyleMatrixLookup;

    let idx: usize = fill_ref.attribute("idx")?.parse().ok()?;
    // CT_StyleMatrixReference carries the full EG_ColorChoice, not only
    // schemeClr. Resolve srgbClr/sysClr/prstClr/etc. (and their transforms)
    // before substituting the result for the theme recipe's phClr.
    let placeholder_color = resolve_color_element(fill_ref, theme);
    let StyleMatrixLookup::Entry(entry) = theme.format_scheme.lookup_fill_ref(idx) else {
        return None;
    };
    let entry_xml = entry.to_xml().ok()?;
    let doc = parse_guarded(&entry_xml).ok()?;
    let fill = doc
        .root_element()
        .children()
        .find(|node| node.is_element())?;
    let base_resolver = DocxSchemeResolver {
        theme,
        placeholder_color: None,
    };
    let resolver = ooxml_common::color::StyleMatrixColorResolver::new(
        &base_resolver,
        placeholder_color.as_deref(),
    );
    parse_docx_drawingml_fill(fill, &resolver)
}

fn parse_grad_fill(node: roxmltree::Node, theme: &ThemeColors) -> Option<ShapeFill> {
    let resolver = DocxSchemeResolver {
        theme,
        placeholder_color: None,
    };
    ooxml_common::fill::parse_grad_fill(node, &resolver, ooxml_common::color::TintMode::WordLiteral)
        .map(docx_gradient_fill)
}

fn docx_gradient_fill(gradient: ooxml_common::fill::GradientFill) -> ShapeFill {
    ShapeFill::Gradient {
        stops: gradient
            .stops
            .into_iter()
            .map(|stop| GradientStop {
                position: stop.position,
                color: stop.color,
            })
            .collect(),
        angle: gradient.angle,
        grad_type: gradient.grad_type,
        scaled: gradient.scaled,
        path: gradient.path,
        fill_to_rect: gradient.fill_to_rect,
        tile_rect: gradient.tile_rect,
        flip: gradient.flip,
        rot_with_shape: gradient.rot_with_shape,
    }
}

fn parse_docx_drawingml_fill(
    fill: roxmltree::Node,
    resolver: &dyn ooxml_common::color::ThemeResolver,
) -> Option<ShapeFill> {
    let tint_mode = ooxml_common::color::TintMode::WordLiteral;
    match fill.tag_name().name() {
        "solidFill" => ooxml_common::color::parse_color_node(fill, resolver, tint_mode)
            .map(|color| ShapeFill::Solid { color }),
        "gradFill" => {
            ooxml_common::fill::parse_grad_fill(fill, resolver, tint_mode).map(docx_gradient_fill)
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
        // Theme-owned blip relationships require the theme part's relationship
        // table and therefore remain a host resource-resolution concern.
        _ => None,
    }
}

/// Parse <a:custGeom><a:pathLst><a:path w="W" h="H">...</a:path></a:pathLst>.
/// Path coords inside each <a:path> are absolute within W×H; normalize to [0,1].
#[cfg(test)]
fn parse_custom_geometry(
    cust_geom: roxmltree::Node,
    shape_width: f64,
    shape_height: f64,
) -> Vec<Vec<PathCmd>> {
    parse_custom_geometry_with_paint(cust_geom, shape_width, shape_height).0
}

/// [`parse_custom_geometry`] plus each kept path's ECMA-376 §20.1.9.15
/// `fill`/`stroke` flags, parallel to the subpaths. The paint list is empty
/// when every path uses the defaults.
fn parse_custom_geometry_with_paint(
    cust_geom: roxmltree::Node,
    shape_width: f64,
    shape_height: f64,
) -> (Vec<Vec<PathCmd>>, Vec<PathPaint>) {
    use ooxml_common::custom_geometry::{parse_custom_geometry as parse_shared, PathCommand};

    let (subpaths, paint): (Vec<_>, Vec<_>) = parse_shared(cust_geom, shape_width, shape_height)
        .paths
        .into_iter()
        .filter_map(|path| {
            let paint = PathPaint {
                fill_rule: None,
                fill: path.fill.clone(),
                stroke: path.stroke,
            };
            let commands: Vec<PathCmd> = path
                .commands
                .into_iter()
                .map(|command| match command {
                    PathCommand::MoveTo { x, y } => PathCmd::MoveTo {
                        x: x / path.width,
                        y: y / path.height,
                    },
                    PathCommand::LineTo { x, y } => PathCmd::LineTo {
                        x: x / path.width,
                        y: y / path.height,
                    },
                    PathCommand::CubicBezierTo {
                        x1,
                        y1,
                        x2,
                        y2,
                        x,
                        y,
                    } => PathCmd::CubicBezTo {
                        x1: x1 / path.width,
                        y1: y1 / path.height,
                        x2: x2 / path.width,
                        y2: y2 / path.height,
                        x: x / path.width,
                        y: y / path.height,
                    },
                    PathCommand::QuadraticBezierTo { x1, y1, x, y } => PathCmd::QuadBezTo {
                        x1: x1 / path.width,
                        y1: y1 / path.height,
                        x: x / path.width,
                        y: y / path.height,
                    },
                    PathCommand::ArcTo {
                        wr,
                        hr,
                        st_ang,
                        sw_ang,
                    } => PathCmd::ArcTo {
                        wr: wr / path.width,
                        hr: hr / path.height,
                        st_ang: st_ang / 60000.0,
                        sw_ang: sw_ang / 60000.0,
                    },
                    PathCommand::Close => PathCmd::Close,
                })
                .collect();
            (!commands.is_empty()).then_some((commands, paint))
        })
        .unzip();
    let paint = if paint.iter().all(|p| p.fill.is_none() && p.stroke) {
        Vec::new()
    } else {
        paint
    };
    (subpaths, paint)
}

#[cfg(test)]
mod custom_geometry_tests {
    use super::*;

    /// Regression for the `PathCmd::ArcTo` serde naming bug (mirrors pptx #489).
    /// The enum-level `#[serde(tag = "cmd", rename_all = "camelCase")]` renames
    /// only the variant tag, not the struct-variant fields, so `st_ang`/`sw_ang`
    /// serialized in snake_case. The TS `PathCmd` (packages/docx/src/types.ts)
    /// and core's `buildCustomPath` read `stAng`/`swAng`, so the angles came back
    /// `undefined` → `NaN` coordinates and the arc (plus everything after it)
    /// vanished. A non-degenerate arc (positive `wR`/`hR`) is essential: a
    /// degenerate arc short-circuits before the angles are read, which is why the
    /// existing degenerate-arc paths never surfaced this.
    #[test]
    fn arcto_serializes_angle_fields_as_camel_case() {
        // 90° arc: swAng = 90 * 60000 = 5400000 in OOXML 60000ths of a degree.
        let xml = r#"<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:pathLst>
    <a:path w="100" h="100">
      <a:moveTo><a:pt x="100" y="50"/></a:moveTo>
      <a:arcTo wR="50" hR="50" stAng="0" swAng="5400000"/>
    </a:path>
  </a:pathLst>
</a:custGeom>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let subpaths = parse_custom_geometry(doc.root_element(), 100.0, 100.0);
        let json = serde_json::to_string(&subpaths).expect("custGeom should serialize");

        // The two camelCase keys the TS renderer reads must be present…
        assert!(
            json.contains("\"stAng\""),
            "ArcTo must serialize stAng (camelCase); got: {json}"
        );
        assert!(
            json.contains("\"swAng\""),
            "ArcTo must serialize swAng (camelCase); got: {json}"
        );
        // …and the buggy snake_case keys must be gone.
        assert!(
            !json.contains("\"st_ang\""),
            "ArcTo must not emit snake_case st_ang; got: {json}"
        );
        assert!(
            !json.contains("\"sw_ang\""),
            "ArcTo must not emit snake_case sw_ang; got: {json}"
        );
    }

    /// ECMA-376 §20.1.9.15: per-path `fill`/`stroke` flags stay aligned with the
    /// kept subpaths (an empty path is dropped with its flags) and are omitted
    /// when every path uses the defaults.
    #[test]
    fn custom_geometry_keeps_per_path_fill_and_stroke_flags() {
        let parse = |paths: &str| {
            let xml = format!(
                r#"<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:pathLst>{paths}</a:pathLst></a:custGeom>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            parse_custom_geometry_with_paint(doc.root_element(), 10.0, 10.0)
        };
        let path = |attrs: &str| {
            format!(
                r#"<a:path w="10" h="10" {attrs}><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="10"/></a:lnTo></a:path>"#
            )
        };
        let (subpaths, paint) = parse(&format!(
            r#"{}<a:path w="10" h="10" fill="none"/>{}{}"#,
            path(r#"fill="none""#),
            path(r#"stroke="0""#),
            path(r#"fill="darken""#)
        ));
        assert_eq!(subpaths.len(), 3);
        assert_eq!(
            serde_json::to_value(&paint).unwrap(),
            serde_json::json!([{"fill": "none"}, {"stroke": false}, {"fill": "darken"}])
        );
        let (subpaths, paint) = parse(&format!("{}{}", path(""), path(r#"stroke="1""#)));
        assert_eq!(subpaths.len(), 2);
        assert!(paint.is_empty());
    }

    /// Value-level check that the parsed `ArcTo` carries the expected numbers:
    /// `wR`/`hR` normalised by the path's w/h and the angles converted from
    /// 60000ths of a degree. `PathCmd` derives `Serialize` only, so this asserts
    /// against the in-memory model rather than round-tripping through JSON.
    #[test]
    fn arcto_normalises_radii_and_converts_angles() {
        let xml = r#"<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:pathLst>
    <a:path w="200" h="100">
      <a:moveTo><a:pt x="200" y="50"/></a:moveTo>
      <a:arcTo wR="100" hR="50" stAng="2700000" swAng="-5400000"/>
    </a:path>
  </a:pathLst>
</a:custGeom>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let subpaths = parse_custom_geometry(doc.root_element(), 200.0, 100.0);
        let arc = subpaths[0]
            .iter()
            .find(|c| matches!(c, PathCmd::ArcTo { .. }))
            .expect("arc command should be present");
        match arc {
            PathCmd::ArcTo {
                wr,
                hr,
                st_ang,
                sw_ang,
            } => {
                // wR/hR normalised by path w/h; angles converted from 60000ths.
                assert!((wr - 0.5).abs() < 1e-9, "wr = {wr}"); // 100/200
                assert!((hr - 0.5).abs() < 1e-9, "hr = {hr}"); // 50/100
                assert!((st_ang - 45.0).abs() < 1e-9, "st_ang = {st_ang}"); // 2700000/60000
                assert!((sw_ang + 90.0).abs() < 1e-9, "sw_ang = {sw_ang}"); // -5400000/60000
            }
            _ => unreachable!(),
        }
    }

    #[test]
    fn custom_geometry_resolves_guides_and_quadratic_bezier() {
        let xml = r#"<a:custGeom xmlns:a="urn:a">
          <a:gdLst><a:gd name="half" fmla="*/ w 1 2"/></a:gdLst>
          <a:pathLst><a:path>
            <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
            <a:quadBezTo><a:pt x="half" y="b"/><a:pt x="r" y="0"/></a:quadBezTo>
          </a:path></a:pathLst>
        </a:custGeom>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let paths = parse_custom_geometry(doc.root_element(), 200.0, 100.0);
        assert!(matches!(
            paths[0][1],
            PathCmd::QuadBezTo { x1, y1, x, y }
                if (x1 - 0.5).abs() < 1e-9 && (y1 - 1.0).abs() < 1e-9
                    && (x - 1.0).abs() < 1e-9 && y.abs() < 1e-9
        ));
    }
}
