//! VML shapes of `w:pict` as shape runs (ECMA-376 Part 4 §19.1).
use super::*;

/// Parse a legacy VML `<w:pict>` text box (ECMA-376 Part 4 §14.1) into a
/// ShapeRun. Handles the common Word-emitted form:
///   <w:pict><v:shape type="#_x0000_t202"
///       style="…width:300pt;height:60pt…" fillcolor="#fdf2d0"
///       strokecolor="#c0a000">
///     <v:textbox><w:txbxContent>…</w:txbxContent></v:textbox>
///   </v:shape></w:pict>
/// Size comes from the CSS-like `style` attribute (width/height in pt), fill
/// and stroke from `fillcolor`/`strokecolor`. The shape is anchored to the
/// paragraph's leading (top-left) corner — VML `position:relative` text boxes
/// flow with their anchor paragraph, which Word places at the left margin just
/// below the preceding content.
///
/// Note: a bare `<w:pict>` carrying a `<v:imagedata>` (a non-OLE inline VML
/// picture) is resolved by `parse_vml_pict_image` BEFORE this function runs, so
/// an imagedata shape never reaches here — this path only builds fill/stroke/
/// text-box panels. The OLE-object case (`<w:object>` with a VML preview) is
/// handled separately; see `parse_object_ole_image`.
#[allow(clippy::too_many_arguments)]
pub(super) fn parse_vml_pict(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    pict: roxmltree::Node,
    theme: &ThemeColors,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    depth: DepthGuard,
) -> Option<ShapeRun> {
    // v:shape / v:rect / v:roundrect / v:line — any VML shape element with geometry. A
    // shape whose payload is a `<v:imagedata>` is a PICTURE, not a text/fill
    // panel (it is drawn by parse_vml_pict_image, or intentionally skipped when
    // its image can't be resolved); such a shape must not be turned into an
    // empty rectangle here, so it is excluded from the candidate set.
    let shape = pict.descendants().find(|n| {
        n.is_element()
            && matches!(
                n.tag_name().name(),
                "shape" | "rect" | "roundrect" | "oval" | "line" | "arc" | "curve" | "polyline"
            )
            && !n
                .children()
                .any(|c| c.is_element() && c.tag_name().name() == "imagedata")
    })?;

    with_vml_shape_type(pict, shape, |shape_type| {
        parse_vml_pict_shape(
            style_map, num_map, shape, shape_type, theme, media_map, chart_map, rel_map, depth,
        )
    })
}

#[allow(clippy::too_many_arguments)]
fn parse_vml_pict_shape(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    shape: roxmltree::Node,
    shape_type: Option<roxmltree::Node>,
    theme: &ThemeColors,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    depth: DepthGuard,
) -> Option<ShapeRun> {
    // A top-level shape whose authored CSS style is not position:absolute
    // flows in the line as an inline object (ECMA-376 Part 4 §14.1.2.19
    // style; Windows Word 16.0.20430 #1896 controls stack such WordArt shapes
    // line by line and seat one on a text baseline). position:relative keeps
    // that flow advance and offsets only the painted shape by left/top (CSS
    // relative positioning); a static shape ignores them. Group children keep
    // their group frame; a shape without a style keeps its placement.
    let inline = shape.attribute("style").and_then(|style| {
        let position = vml_css_str(style, "position");
        if position.is_some_and(|value| value.eq_ignore_ascii_case("absolute")) {
            return None;
        }
        if !position.is_some_and(|value| value.eq_ignore_ascii_case("relative")) {
            return Some((0.0, 0.0));
        }
        let coordinates = VmlStyleCoordinates::for_node(shape);
        Some((
            coordinates.css_length(style, "left").unwrap_or(0.0),
            coordinates.css_length(style, "top").unwrap_or(0.0),
        ))
    });
    parse_vml_shape(
        style_map,
        num_map,
        shape,
        shape_type,
        theme,
        media_map,
        chart_map,
        rel_map,
        (1.0, 1.0),
        depth,
    )
    .map(|mut run| {
        if let Some((offset_x_pt, offset_y_pt)) = inline {
            // Only this measured static textbox class has advance-only run
            // minimum ownership. Relative shapes, WordArt and other VML keep
            // their existing placement; origin is never guessed in layout.
            let static_textbox = run.text_path.is_none()
                && shape
                    .attribute("style")
                    .and_then(|style| vml_css_str(style, "position"))
                    .is_none_or(|position| position.eq_ignore_ascii_case("static"))
                && shape.descendants().any(|node| {
                    node.tag_name().name() == "txbxContent"
                        && is_w_ns(node.tag_name().namespace())
                        && node.parent().is_some_and(|parent| {
                            parent.has_tag_name(("urn:schemas-microsoft-com:vml", "textbox"))
                        })
                });
            if static_textbox {
                run.inline_object_origin = Some(InlineObjectOrigin::VmlStaticTextbox);
            }
            run.inline = true;
            run.inline_offset_x_pt = offset_x_pt;
            run.inline_offset_y_pt = offset_y_pt;
        } else if run.vml_horizontal_rule.take().is_some() {
            // Word inserts a horizontal rule only as an inline object; an
            // absolutely positioned `o:hr` has no rule layout here, so it
            // keeps its shape box and stays disclosed.
            run.text_box_content.push(TextBoxBlockWire::Unsupported {
                kind: "unsupportedTextBoxBlock".into(),
                q_name: "v:shape".into(),
                source_path: vec![run.text_box_content.len()],
            });
        }
        run
    })
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_vml_shape(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    shape: roxmltree::Node,
    shape_type: Option<roxmltree::Node>,
    theme: &ThemeColors,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    physical_scale: (f64, f64),
    depth: DepthGuard,
) -> Option<ShapeRun> {
    // CSS-like `style`: "position:relative;width:300pt;height:60pt;…".
    // A referenced shapetype carries the legacy conceptual shape id (`o:spt`);
    // map the interoperable subset onto the shared DrawingML preset engine.
    let style = shape.attribute("style").unwrap_or("");
    let coordinates = VmlStyleCoordinates::for_node(shape);
    let spt = shape
        .attributes()
        .find(|attr| attr.name() == "spt")
        .or_else(|| shape_type.and_then(|node| node.attributes().find(|attr| attr.name() == "spt")))
        .and_then(|attr| attr.value().parse::<u16>().ok());
    // Part 4 §§19.1.2.10/.11: picture decorations use the implied
    // rectangle, independent of an unavailable or custom host path.
    let is_picture = vml_image::present(shape, shape_type);
    let mut preset_geometry = if is_picture {
        Some("rect".into())
    } else {
        match shape.tag_name().name() {
            "line" => Some("line".to_string()),
            "rect" => Some("rect".to_string()),
            "roundrect" => Some("roundRect".to_string()),
            "oval" => Some("ellipse".to_string()),
            _ => spt
                .and_then(vml_shape_type_preset)
                .map(str::to_string)
                .or_else(|| spt.is_none().then(|| "rect".into())),
        }
    };
    // A path, which replaces the preset below, decides by its own sides.
    let mut is_rectangle = preset_geometry.as_deref() == Some("rect");
    let primitive = if !is_picture && matches!(shape.tag_name().name(), "curve" | "polyline") {
        Some(vml_geometry::primitive(shape)?)
    } else {
        None
    };
    let is_line_geometry = primitive.is_some()
        || preset_geometry.as_deref().is_some_and(|preset| {
            let preset = preset.to_ascii_lowercase();
            preset == "line" || preset.contains("connector")
        });

    let line_points = if !is_picture && shape.tag_name().name() == "line" {
        // Part 4 §19.1.2.12: absent endpoints are (0,0) and (10,10).
        // MS-OI29500 §2.1.1801(a) documents Office's different to default
        // (50pt,50pt); use the normative coordinates, without inferring an
        // Office compatibility rule from the presence of a VML group.
        Some((
            parse_vml_point_pt(shape.attribute("from").unwrap_or("0,0"))?,
            parse_vml_point_pt(shape.attribute("to").unwrap_or("10,10"))?,
        ))
    } else {
        None
    };
    let (width_pt, height_pt) = if let Some((_, (_, _, w, h))) = &primitive {
        (*w, *h)
    } else if let Some((from, to)) = line_points {
        ((to.0 - from.0).abs(), (to.1 - from.1).abs())
    } else {
        (
            coordinates.css_length(style, "width").unwrap_or(0.0),
            coordinates.css_length(style, "height").unwrap_or(0.0),
        )
    };
    // A horizontal rule with an `o:hrpct` length takes its width from layout;
    // Word writes such a rule with `width:0`. Only a preset box can be sized
    // later: a custom path's or a line's coordinates resolve against the
    // authored extent, so such a rule keeps its own width (as `o:hrpct="0"`).
    let resizable_box = !is_line_geometry
        && preset_geometry.is_some()
        && vml_geometry::path_source(shape, shape_type).is_none();
    let horizontal_rule =
        vml_geometry::horizontal_rule(shape, shape_type).map(|rule| VmlHorizontalRule {
            width_fraction: rule.width_fraction.filter(|_| resizable_box),
            ..rule
        });
    let layout_width = horizontal_rule
        .as_ref()
        .is_some_and(|rule| rule.width_fraction.is_some());
    if width_pt < 0.0
        || height_pt < 0.0
        || (is_line_geometry && width_pt == 0.0 && height_pt == 0.0)
        || (!is_line_geometry && ((width_pt == 0.0 && !layout_width) || height_pt == 0.0))
    {
        return None;
    }

    let mut resolved_fill = vml_fill::resolve(shape, shape_type, media_map);
    let mut resolved_stroke = resolve_vml_stroke(shape, shape_type);
    let mut geometry_unavailable = preset_geometry.is_none()
        && primitive.is_none()
        && shape.tag_name().name() != "arc"
        && vml_geometry::path_source(shape, shape_type).is_none();
    let geometry = if let Some((geometry, _)) = &primitive {
        Some(vml_geometry::Geometry {
            paths: geometry.paths.clone(),
            paint: geometry.paint.clone(),
        })
    } else if !is_picture && shape.tag_name().name() == "arc" {
        let acquired = vml_geometry::arc(shape);
        geometry_unavailable = acquired.is_none();
        acquired
    } else if !is_picture && vml_geometry::path_source(shape, shape_type).is_some() {
        let acquired = vml_geometry::acquire(
            shape,
            shape_type,
            width_pt * physical_scale.0,
            height_pt * physical_scale.1,
        );
        geometry_unavailable = acquired.is_none();
        is_rectangle = acquired
            .as_ref()
            .is_some_and(vml_geometry::Geometry::is_rectangle);
        acquired
    } else {
        None
    };
    let (subpaths, subpath_paint) = if let Some(geometry) = geometry {
        preset_geometry = None;
        (geometry.paths, geometry.paint)
    } else {
        if geometry_unavailable {
            preset_geometry = None;
        }
        (Vec::new(), Vec::new())
    };
    // CT_Path controls override shape and decoration properties (§19.1.2.14).
    if vml_geometry::path_attr(shape, shape_type, "fillok").and_then(parse_vml_true_false)
        == Some(false)
    {
        resolved_fill.fill = None;
        resolved_fill.incomplete = false;
    }
    if vml_geometry::path_attr(shape, shape_type, "strokeok").and_then(parse_vml_true_false)
        == Some(false)
    {
        resolved_stroke.color = None;
    }

    // Part 4 §19.1.2.14: an authored/custom path permits arrows only
    // when effective arrowok is true (default false), independently of the
    // stroke's start/end arrow settings. Primitive lines without a CT_Path
    // retain their native stroke arrows; no path override exists there.
    if !vml_geometry::arrows_enabled(shape, shape_type) {
        resolved_stroke.head_end = None;
        resolved_stroke.tail_end = None;
    }

    // ECMA-376 Part 4 §19.1.2.5 `<v:fill opacity>` — fill alpha (default opaque).
    let fill_opacity = resolved_fill.opacity;

    // §19.1.2.23 `<v:textpath>` — preserve WordArt text plus the resolved
    // CT_Path / CT_TextPath controls. `textpathok` and `on` decide whether the
    // path text is enabled; `fitshape` / `fitpath` decide fitting downstream.
    let text_path_node = shape
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "textpath");
    let inherited_text_path_node = shape_type.and_then(|node| {
        node.children()
            .find(|child| child.is_element() && child.tag_name().name() == "textpath")
    });
    let text_path_ok = shape
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "path")
        .and_then(|node| node.attribute("textpathok"))
        .and_then(parse_vml_true_false)
        .or_else(|| {
            shape_type
                .and_then(|node| {
                    node.children()
                        .find(|child| child.is_element() && child.tag_name().name() == "path")
                })
                .and_then(|node| node.attribute("textpathok"))
                .and_then(parse_vml_true_false)
        });
    let text_path = text_path_node
        .or(inherited_text_path_node)
        .and_then(|node| parse_vml_textpath(node, inherited_text_path_node, text_path_ok));

    // §19.1.2.19 style `rotation` — degrees clockwise (default 0).
    let rotation = vml_css_rotation_deg(style);

    // §19.1.2.19 style positioning. `mso-position-horizontal/vertical` give the
    // alignment (absolute|left|center|right|inside|outside); their `-relative`
    // companions give the container (margin|page|text|char|line). Map them onto
    // the shared anchor model the renderer already understands (align + relativeFrom).
    let anchor_x_align = parse_vml_anchor_x_align(style);
    let anchor_y_align = parse_vml_anchor_y_align(style);
    let anchor_x_relative_from = parse_vml_anchor_x_relative_from(style);
    let anchor_y_relative_from = parse_vml_anchor_y_relative_from(style);

    // §19.1.2.19 style `z-index` — a negative value places the shape BEHIND the
    // document text (a watermark), matching wp:anchor behindDoc semantics.
    let behind_doc = vml_css_length_pt(style, "z-index").is_some_and(|z| z < 0.0);
    let z_order = vml_word_z_order(style).1.unwrap_or(0);

    // Body blocks from <v:textbox><w:txbxContent>. VML and WPS share the same
    // CT_TxbxContent parser/wire; textPath still suppresses only the legacy
    // body-text paint projection, not preservation of authored content.
    let text_box_node = shape
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "textbox");
    let text_vert = vml_textbox_text_vert(text_box_node);
    let text_box_content_node = text_box_node.and_then(|text_box| {
        text_box
            .descendants()
            .find(|n| n.is_element() && n.tag_name().name() == "txbxContent")
    });
    let (mut text_box_content, parsed_legacy_blocks) = match text_box_content_node {
        Some(content) if text_path.is_some() => {
            // Before B2, a VML textPath suppressed txbxContent before parsing,
            // so its paragraphs did not advance document numbering. Preserve
            // that visible behavior while still acquiring the complete wire.
            let mut suppressed_num_map = num_map.clone();
            parse_text_box_content_at_depth(
                content,
                style_map,
                &mut suppressed_num_map,
                media_map,
                chart_map,
                rel_map,
                theme,
                depth,
            )
        }
        Some(content) => parse_text_box_content_at_depth(
            content, style_map, num_map, media_map, chart_map, rel_map, theme, depth,
        ),
        None => (Vec::new(), Vec::new()),
    };
    let stroke_image = resolved_stroke
        .color
        .as_ref()
        .and_then(|_| vml_fill::stroke_image(shape, shape_type, media_map));
    // Formula names such as emuwidth/pixelwidth use the same physical child
    // frame for text rectangles and visible paths, including scaled groups.
    let text_rects = vml_geometry::text_rects(
        shape,
        shape_type,
        width_pt * physical_scale.0,
        height_pt * physical_scale.1,
    );
    let edge_strokes = vml_geometry::edge_strokes(shape, shape_type, media_map);
    let missing_edge_pen = edge_strokes.iter().any(|edge| {
        let attr = |host| {
            vml_direct_child(host, "stroke")
                .and_then(|n| vml_direct_child(n, &edge.edge))
                .and_then(|n| n.attribute("filltype"))
        };
        matches!(
            attr(shape).or_else(|| shape_type.and_then(attr)),
            Some("tile" | "pattern" | "frame")
        ) && edge.image.is_none()
    });
    let missing_pen = resolved_stroke.color.is_some()
        && matches!(
            vml_decoration_attr(shape, shape_type, "stroke", "filltype"),
            Some("tile" | "pattern" | "frame")
        )
        && stroke_image.is_none();
    let malformed_text_rects =
        vml_geometry::path_attr(shape, shape_type, "textboxrect").is_some() && text_rects.is_none();
    let anchor = vml_css_str(style, "position")
        .is_some_and(|value| value.eq_ignore_ascii_case("absolute"))
        && vml_word_has_complete_anchor_reference(shape, style);
    // Only anchor acquisition consumes `wrapcoords`; a shape without complete
    // relative frames keeps its legacy placement, which applies no wrapping.
    let unacquired_wrap_polygon = !anchor
        && (shape.attribute("wrapcoords").is_some()
            || shape_type.is_some_and(|node| node.attribute("wrapcoords").is_some()));
    if geometry_unavailable
        || missing_pen
        || missing_edge_pen
        || malformed_text_rects
        || unacquired_wrap_polygon
        || resolved_fill.incomplete
        || vml_geometry::incomplete_leaf(shape, shape_type, true)
    {
        // Malformed path/formula input must not erase otherwise available text
        // or paint a substitute rectangle. Retain the story and disclose only
        // the unavailable geometry/decoration through its established marker.
        text_box_content.push(TextBoxBlockWire::Unsupported {
            kind: "unsupportedTextBoxBlock".into(),
            q_name: "v:shape".into(),
            source_path: vec![text_box_content.len()],
        });
    }
    let text_blocks = if text_path.is_some() {
        Vec::new()
    } else {
        parsed_legacy_blocks
    };

    // Primitive endpoints own their bounds; other numeric boxes use the same
    // combined offsets as retained Word anchors and nested VML groups.
    let anchor_x_pt = primitive
        .as_ref()
        .map(|(_, (x, _, _, _))| *x)
        .or_else(|| line_points.map(|(from, to)| from.0.min(to.0)))
        .unwrap_or_else(|| coordinates.offset(style, "left", "margin-left"));
    let anchor_y_pt = primitive
        .as_ref()
        .map(|(_, (_, y, _, _))| *y)
        .or_else(|| line_points.map(|(from, to)| from.1.min(to.1)))
        .unwrap_or_else(|| coordinates.offset(style, "top", "margin-top"));
    let style_flip = vml_css_str(style, "flip").unwrap_or_default();
    let flip_h = line_points.is_some_and(|(from, to)| from.0 > to.0) ^ style_flip.contains('x');
    let flip_v = line_points.is_some_and(|(from, to)| from.1 > to.1) ^ style_flip.contains('y');
    let adj_values = if shape.tag_name().name() == "roundrect" {
        // Part 4 §19.1.2.17: VML arcsize defaults to 20% of half the
        // smaller extent. DrawingML roundRect's adj is a fraction of that
        // extent, so the conversion is exactly one half of the VML fraction.
        let raw = shape.attribute("arcsize").unwrap_or("20%");
        let fraction = raw
            .strip_suffix('%')
            .and_then(|s| s.parse::<f64>().ok())
            .map(|n| n / 100.0)
            .or_else(|| parse_vml_fraction(raw))
            .unwrap_or(0.2);
        vec![Some(fraction * 50000.0)]
    } else {
        shape
            .attribute("adj")
            .or_else(|| shape_type.and_then(|node| node.attribute("adj")))
            .and_then(|value| value.split(',').next())
            .and_then(|value| value.trim().parse::<f64>().ok())
            .map(|value| vec![Some(value * 100000.0 / 21600.0)])
            .unwrap_or_default()
    };
    let anchor_acquisition =
        anchor.then(|| vml_word_anchor_acquisition(shape, shape_type, style, width_pt, height_pt));
    let [text_inset_l, text_inset_t, text_inset_r, text_inset_b] =
        vml_textbox_insets(text_box_node);

    Some(ShapeRun {
        inline: false,
        width_pt,
        height_pt,
        anchor_x_pt,
        anchor_y_pt,
        anchor_x_from_margin: true,
        // §19.1.2.19: mso-position-vertical-relative is `text` when it is
        // omitted, in front of and behind the text.
        anchor_y_from_para: true,
        anchor_x_align,
        anchor_y_align,
        anchor_x_relative_from,
        anchor_y_relative_from,
        behind_doc,
        z_order,
        subpaths,
        subpath_paint,
        preset_geometry,
        vml_shadow: vml_geometry::shadow(shape, shape_type),
        vml_skew: vml_geometry::skew(shape, shape_type),
        vml_edge_strokes: if vml_geometry::path_attr(shape, shape_type, "strokeok")
            .and_then(parse_vml_true_false)
            == Some(false)
        {
            Vec::new()
        } else {
            edge_strokes
        },
        adj_values,
        vml_concentric_gradient: vml_geometry::path_attr(shape, shape_type, "gradientshapeok")
            .and_then(parse_vml_true_false)
            == Some(true)
            && vml_fill::property(shape, shape_type, "type") == Some("gradientradial"),
        // Part 4 §19.1.2.21 color2: black source pixels use the alternate
        // colour; every coloured pixel uses the effective primary stroke colour.
        vml_stroke_pattern: (stroke_image.is_some()
            && vml_decoration_attr(shape, shape_type, "stroke", "filltype") == Some("pattern"))
        .then(|| Duotone {
            clr1: vml_decoration_attr(shape, shape_type, "stroke", "color2")
                .and_then(vml_color_hex6)
                .unwrap_or_else(|| "000000".into()),
            clr2: resolved_stroke.color.as_deref().unwrap_or("000000")[..6].to_string(),
        }),
        vml_stroke_fill: stroke_image,
        vml_text_rects: text_rects.unwrap_or_default(),
        vml_text_box: text_box_node.is_some(),
        // Part 4 §§19.1.2.19/.21/.14: the path veto wins over both
        // host and decoration requests; omission uses the centered pen.
        vml_inset_pen: {
            let layer = |host| {
                vml_direct_child(host, "stroke")
                    .and_then(|n| n.attribute("insetpen"))
                    .or_else(|| host.attribute("insetpen"))
                    .and_then(parse_vml_true_false)
            };
            layer(shape)
                .or_else(|| shape_type.and_then(layer))
                .unwrap_or(false)
                && vml_geometry::path_attr(shape, shape_type, "insetpenok")
                    .and_then(parse_vml_true_false)
                    != Some(false)
        },
        fill: resolved_fill.fill,
        fill_opacity,
        stroke: resolved_stroke.color,
        stroke_width: resolved_stroke.width_pt,
        stroke_dash: resolved_stroke.dash,
        stroke_cap: resolved_stroke.cap,
        // ECMA-376 Part 4 §19.1.2.21 specifies round when joinstyle is
        // omitted. Word does so for every outline but a rectangle's, whose
        // corners it keeps sharp, with or without a shape type number. A
        // rectangle that is one path of several is round like the others.
        stroke_join: Some(
            vml_decoration_attr(shape, shape_type, "stroke", "joinstyle")
                .unwrap_or(if is_rectangle { "miter" } else { "round" })
                .to_string(),
        ),
        // Part 4 §19.1.2.21: VML's miter limit defaults to eight.
        stroke_miter_limit: Some(
            vml_decoration_attr(shape, shape_type, "stroke", "miterlimit")
                .and_then(|s| s.parse().ok())
                .unwrap_or(8.0),
        ),
        stroke_compound: vml_decoration_attr(shape, shape_type, "stroke", "linestyle")
            .and_then(|s| match s {
                "single" => Some("sng"),
                "thinThin" => Some("dbl"),
                "thinThick" => Some("thinThick"),
                "thickThin" => Some("thickThin"),
                "thickBetweenThin" => Some("tri"),
                _ => None,
            })
            .map(str::to_string),
        head_end: resolved_stroke.head_end,
        tail_end: resolved_stroke.tail_end,
        rotation,
        flip_h,
        flip_v,
        text_path,
        text_blocks,
        text_box_content,
        text_anchor: None,
        text_vert,
        // Part 4 §19.1.2.19 style `mso-wrap-style`: the wrapping of the text
        // in the shape, square by default; `none` is the VML spelling of
        // DrawingML bodyPr wrap="none" (§20.1.10.85) and shares its layout.
        text_wrap: (text_box_node.is_some()
            && vml_css_str(style, "mso-wrap-style")
                .is_some_and(|value| value.eq_ignore_ascii_case("none")))
        .then(|| "none".to_string()),
        text_inset_l,
        text_inset_t,
        text_inset_r,
        text_inset_b,
        anchor_acquisition,
        vml_horizontal_rule: horizontal_rule,
        ..Default::default()
    })
}

/// Legacy VML `<w:pict>` picture and text-watermark fixtures (ECMA-376 Part 4,
/// §19.1.2 VML Reference). Covers a bare `<w:pict>` carrying a
/// `<v:shape><v:imagedata>` (a non-OLE inline VML image) and a
/// `<v:textpath>` text watermark, which Word emits in a header.
#[cfg(test)]
mod vml_pict_tests {
    use super::*;

    const VML_NS: &str = concat!(
        r#" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#,
        r#" xmlns:v="urn:schemas-microsoft-com:vml""#,
        r#" xmlns:o="urn:schemas-microsoft-com:office:office""#,
        r#" xmlns:w10="urn:schemas-microsoft-com:office:word""#,
        r#" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#
    );

    /// Parse a `<w:document>` fixture and return every DocRun across its
    /// paragraphs, in document order.
    fn all_runs(body_xml: &str, media: &HashMap<String, String>) -> Vec<DocRun> {
        let doc = roxmltree::Document::parse(body_xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let mut num_map = NumberingMap::default();
        parse_body_elements(
            body,
            &StyleMap::default(),
            &mut num_map,
            media,
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        )
        .into_iter()
        .filter_map(|e| match e {
            BodyElement::Paragraph(p) => Some(p),
            _ => None,
        })
        .flat_map(|p| p.runs.into_iter())
        .collect()
    }

    fn image_runs(body_xml: &str, media: &HashMap<String, String>) -> Vec<ImageRun> {
        all_runs(body_xml, media)
            .into_iter()
            .filter_map(|r| match r {
                DocRun::Image(img) => Some(*img),
                _ => None,
            })
            .collect()
    }

    fn shape_runs(body_xml: &str, media: &HashMap<String, String>) -> Vec<ShapeRun> {
        all_runs(body_xml, media)
            .into_iter()
            .filter_map(|r| match r {
                DocRun::Shape(s) => Some(*s),
                _ => None,
            })
            .collect()
    }

    /// VML §19.1.2.19 absolute text boxes carry their authored offsets in the
    /// CSS-like `margin-left` / `margin-top` declarations. A stroke is enabled
    /// by default unless `stroked="f"`; when no `strokecolor` is authored VML's
    /// default is black. Word also emits numeric relative dash patterns on the
    /// child `<v:stroke>` element.
    #[test]
    fn textbox_preserves_offsets_and_default_stroke() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shape type="#_x0000_t202"
                  style="position:absolute;margin-left:18.25pt;margin-top:-14.25pt;width:444.7pt;height:38.7pt;mso-width-relative:margin"
                  filled="f" strokeweight="1.5pt">
                  <v:stroke dashstyle="0 2" endcap="round"/>
                  <v:textbox><w:txbxContent><w:p><w:r><w:t>notice</w:t></w:r></w:p></w:txbxContent></v:textbox>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(shapes.len(), 1);
        let shape = &shapes[0];
        assert!((shape.anchor_x_pt - 18.25).abs() < 1e-6);
        assert!((shape.anchor_y_pt + 14.25).abs() < 1e-6);
        assert_eq!(shape.stroke.as_deref(), Some("000000"));
        assert!((shape.stroke_width - 1.5).abs() < 1e-6);
        assert_eq!(shape.stroke_dash.as_deref(), Some("0 2"));
        assert_eq!(shape.stroke_cap.as_deref(), Some("round"));
    }

    #[test]
    fn inline_vml_textbox_has_no_anchor_host() {
        let body = format!(
            r##"<w:document{ns}><w:body><w:p><w:r><w:pict>
              <v:shape type="#_x0000_t202" style="width:20pt;height:40pt">
                <v:textbox><w:txbxContent><w:p><w:r><w:t>Box</w:t></w:r></w:p></w:txbxContent></v:textbox>
              </v:shape>
            </w:pict></w:r></w:p></w:body></w:document>"##,
            ns = VML_NS,
        );
        let runs = all_runs(&body, &HashMap::new());
        let [DocRun::Shape(shape)] = runs.as_slice() else {
            panic!("inline VML text box must have no anchor host: {runs:?}");
        };
        assert!(shape.inline);
        assert_eq!(shape.text_blocks[0].text, "Box");
    }

    /// Part 4 §19.1.2.19: `mso-wrap-style` in a VML shape style is the
    /// wrapping of the text in the shape, carried as the DrawingML bodyPr
    /// wrap value; square (the default) leaves it unset.
    #[test]
    fn vml_textbox_mso_wrap_style_none_sets_text_wrap() {
        let shape_for = |wrap: &str| {
            let body = format!(
                r##"<w:document{ns}><w:body>
                  <w:p><w:r><w:pict>
                    <v:shape id="box" type="#_x0000_t202"
                      style="position:absolute;margin-left:10pt;margin-top:10pt;width:40pt;height:20pt{wrap}">
                      <v:textbox><w:txbxContent><w:p><w:r><w:t>Unwrapped line</w:t></w:r></w:p></w:txbxContent></v:textbox>
                    </v:shape>
                  </w:pict></w:r></w:p>
                </w:body></w:document>"##,
                ns = VML_NS,
            );
            let runs = all_runs(&body, &HashMap::new());
            runs.into_iter()
                .find_map(|run| match run {
                    DocRun::Shape(shape) => Some(shape),
                    _ => None,
                })
                .expect("VML text box shape")
        };
        assert_eq!(
            shape_for(";mso-wrap-style:none").text_wrap.as_deref(),
            Some("none")
        );
        assert_eq!(shape_for(";mso-wrap-style:square").text_wrap, None);
        assert_eq!(shape_for("").text_wrap, None);
    }

    /// Part 4 §19.3.2.6: a floating VML object with square wrapping reserves
    /// its rectangular extents from surrounding WordprocessingML text. The
    /// complete anchor facts must be retained for text-box shapes just as they
    /// are for VML imagedata pictures; otherwise layout paints the box but never
    /// registers its wrap exclusion.
    #[test]
    fn absolute_vml_textbox_retains_square_wrap_anchor_acquisition() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shape id="contact" type="#_x0000_t202"
                  style="position:absolute;margin-left:388.05pt;margin-top:362.9pt;width:155.9pt;height:400pt;mso-position-horizontal:absolute;mso-position-horizontal-relative:page;mso-position-vertical:absolute;mso-position-vertical-relative:page;mso-wrap-style:square">
                  <v:textbox><w:txbxContent><w:p><w:r><w:t>Contact</w:t></w:r></w:p></w:txbxContent></v:textbox>
                  <w10:wrap type="square" anchorx="page" anchory="page"/>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );

        let runs = all_runs(&body, &HashMap::new());
        let [DocRun::AnchorHost(host), DocRun::Shape(shape)] = runs.as_slice() else {
            panic!("floating VML text box must retain one anchor host: {runs:?}");
        };
        assert!(shape.vml_text_box, "a v:textbox body is marked as VML");
        let acquisition = shape
            .anchor_acquisition
            .as_ref()
            .expect("absolute VML text box anchor acquisition");
        assert_eq!(
            host.anchor_occurrence_id.as_deref(),
            Some(acquisition.occurrence_id.as_str()),
        );
        assert_eq!(
            acquisition.horizontal.relative_from.as_deref(),
            Some("page")
        );
        assert_eq!(acquisition.vertical.relative_from.as_deref(), Some("page"));
        assert!(matches!(
            acquisition.horizontal.choice,
            AnchorAxisChoiceWire::Offset { value_pt } if (value_pt - 388.05).abs() < 1e-6
        ));
        assert!(matches!(
            acquisition.vertical.choice,
            AnchorAxisChoiceWire::Offset { value_pt } if (value_pt - 362.9).abs() < 1e-6
        ));
        assert_eq!(acquisition.wrap.kind, AnchorWrapKindWire::Square);
        assert_eq!(acquisition.wrap.side.as_deref(), Some("bothSides"));
        assert_eq!(acquisition.wrap.distances.left_pt, Some(9.0));
        assert_eq!(acquisition.wrap.distances.right_pt, Some(9.0));
        assert_eq!(acquisition.behavior.allow_overlap, Some(true));
    }

    /// MS-OE376 §2.1.1692(i-j) requires Word to persist both relative
    /// coordinate spaces. Some binary-origin compatibility documents omit
    /// them; retained layout must not invent those facts because the legacy
    /// anchor-line interpretation is observably different.
    #[test]
    fn absolute_vml_textbox_without_relative_spaces_stays_on_legacy_path() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shape id="legacy" type="#_x0000_t202"
                  style="position:absolute;margin-left:6in;margin-top:-41.2pt;width:91pt;height:75.5pt">
                  <v:textbox><w:txbxContent><w:p><w:r><w:t>Logo</w:t></w:r></w:p></w:txbxContent></v:textbox>
                  <w10:wrap type="square"/>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );

        let runs = all_runs(&body, &HashMap::new());
        let [DocRun::Shape(shape)] = runs.as_slice() else {
            panic!("incomplete VML coordinates must stay on the legacy path: {runs:?}");
        };
        assert!(shape.anchor_acquisition.is_none());
    }

    /// Part 4 §19.1.2.19/§19.1.2.21: the shape instance overrides its
    /// referenced shapetype, while the instance's child stroke overrides the
    /// instance attributes. Stroke weight defaults to 0.75pt and a unitless value
    /// is expressed in EMU.
    #[test]
    fn vml_stroke_cascade_and_units_follow_part4() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shapetype id="base" o:spt="86" stroked="f" strokecolor="#ff0000"
                  strokeweight="25400" adj="1000">
                  <v:stroke color="#00ff00" dashstyle="shortdot"/>
                </v:shapetype>
                <v:shape type="#base" stroked="t" strokecolor="#0000ff" adj="2000"
                  style="width:20pt;height:30pt">
                  <v:stroke on="t" color="#112233" weight="12700" dashstyle="longdashdotdot"/>
                </v:shape>
              </w:pict></w:r></w:p>
              <w:p><w:r><w:pict>
                <v:rect style="width:20pt;height:30pt" stroked="t">
                  <v:stroke on="f" color="#abcdef"/>
                </v:rect>
              </w:pict></w:r></w:p>
              <w:p><w:r><w:pict>
                <v:rect style="width:20pt;height:30pt"/>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(shapes.len(), 3);

        assert_eq!(shapes[0].stroke.as_deref(), Some("112233"));
        assert!((shapes[0].stroke_width - 1.0).abs() < 1e-6);
        assert_eq!(shapes[0].stroke_dash.as_deref(), Some("lgDashDotDot"));
        assert_eq!(
            shapes[0].adj_values,
            vec![Some(2000.0 * 100000.0 / 21600.0)]
        );

        assert_eq!(shapes[1].stroke, None);
        assert_eq!(shapes[1].stroke_width, 0.0);

        assert_eq!(shapes[2].stroke.as_deref(), Some("000000"));
        assert!((shapes[2].stroke_width - 0.75).abs() < 1e-6);
        // An outline that states no join is round, a rectangle's sharp.
        assert_eq!(shapes[0].stroke_join.as_deref(), Some("round"));
        assert_eq!(shapes[2].stroke_join.as_deref(), Some("miter"));
        assert_eq!(shapes[2].stroke_miter_limit, Some(8.0));
    }

    #[test]
    fn vml_outline_without_a_joinstyle_is_sharp_on_rectangles_only() {
        let shape = |id: &str, spt: &str, path: &str, stroke: &str| {
            format!(
                r##"<w:p><w:r><w:pict>
                  <v:shapetype id="{id}" coordsize="21600,21600" {spt} path="{path}">{stroke}</v:shapetype>
                  <v:shape type="#{id}" style="width:20pt;height:30pt"/>
                </w:pict></w:r></w:p>"##
            )
        };
        let rectangle = "m,l,21600r21600,l21600,xe";
        let triangle = "m10800,l,21600r21600,xe";
        let diamond = "m10800,l21600,10800,10800,21600,,10800xe";
        let two_rectangles = "m,l,21600r21600,l21600,xem2700,l2700,21600r2700,l5400,xe";
        let body = format!(
            "<w:document{VML_NS}><w:body>{}{}{}{}{}{}{}{}</w:body></w:document>",
            shape("a", r#"o:spt="202""#, rectangle, ""),
            shape("b", r#"o:spt="5""#, triangle, ""),
            shape("c", "", triangle, ""),
            shape(
                "d",
                r#"o:spt="5""#,
                triangle,
                r#"<v:stroke joinstyle="miter"/>"#
            ),
            shape("e", "", "m,l21600,r,21600l,21600xe", ""),
            shape("f", r#"o:spt="109""#, rectangle, ""),
            shape("g", "", diamond, ""),
            shape("h", r#"o:spt="112""#, two_rectangles, ""),
        );
        let joins: Vec<_> = shape_runs(&body, &HashMap::new())
            .into_iter()
            .map(|shape| shape.stroke_join.unwrap())
            .collect();
        assert_eq!(
            joins,
            ["miter", "round", "round", "miter", "miter", "miter", "round", "round"]
        );
    }

    #[test]
    fn vml_fill_cascade_and_default_follow_part4() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shapetype id="inherited" fillcolor="#ff0000"/>
                <v:rect type="#inherited" style="width:20pt;height:30pt"/>
              </w:pict></w:r></w:p>
              <w:p><w:r><w:pict>
                <v:shapetype id="typedChild"><v:fill color="#00ff00"/></v:shapetype>
                <v:rect type="#typedChild" fillcolor="#0000ff" style="width:20pt;height:30pt"/>
              </w:pict></w:r></w:p>
              <w:p><w:r><w:pict>
                <v:rect fillcolor="#0000ff" style="width:20pt;height:30pt">
                  <v:fill color="#112233" opacity="0.5"/>
                </v:rect>
              </w:pict></w:r></w:p>
              <w:p><w:r><w:pict>
                <v:rect filled="t" style="width:20pt;height:30pt"><v:fill on="f"/></v:rect>
              </w:pict></w:r></w:p>
              <w:p><w:r><w:pict><v:rect style="width:20pt;height:30pt"/></w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(shapes.len(), 5);
        fn color(shape: &ShapeRun) -> Option<&str> {
            match shape.fill.as_ref() {
                Some(ShapeFill::Solid { color }) => Some(color.as_str()),
                _ => None,
            }
        }
        assert_eq!(color(&shapes[0]), Some("ff0000"));
        assert_eq!(color(&shapes[1]), Some("0000ff"));
        assert_eq!(color(&shapes[2]), Some("112233"));
        assert!((shapes[2].fill_opacity.unwrap_or(0.0) - 0.5).abs() < 1e-6);
        assert!(shapes[3].fill.is_none());
        assert_eq!(color(&shapes[4]), Some("FFFFFF"));
    }

    /// VML §19.1.2.12 `<v:line>` stores its geometry in `from` / `to`
    /// rather than CSS width/height. Word uses these legacy line elements for
    /// form connectors; `<v:stroke endarrow="block">` decorates the `to` end.
    #[test]
    fn line_preserves_endpoints_and_block_arrow() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:line style="position:absolute;mso-position-horizontal-relative:text;mso-position-vertical-relative:text" from="44pt,6.5pt"
                  to="142pt,6.5pt" strokeweight="1.5pt">
                  <v:stroke endarrow="block"/>
                </v:line>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(shapes.len(), 1);
        let shape = &shapes[0];
        assert_eq!(shape.preset_geometry.as_deref(), Some("line"));
        assert!((shape.anchor_x_pt - 44.0).abs() < 1e-6);
        assert!((shape.anchor_y_pt - 6.5).abs() < 1e-6);
        assert!((shape.width_pt - 98.0).abs() < 1e-6);
        assert!(shape.height_pt.abs() < 1e-6);
        assert_eq!(shape.stroke.as_deref(), Some("000000"));
        assert!((shape.stroke_width - 1.5).abs() < 1e-6);
        assert_eq!(shape.anchor_x_relative_from.as_deref(), Some("column"));
        assert_eq!(shape.anchor_y_relative_from.as_deref(), Some("paragraph"));
        assert_eq!(
            shape.tail_end.as_ref().map(|end| end.r#type.as_str()),
            Some("triangle")
        );
    }

    /// [MS-OE376] §3.9.5 maps VML shape type 86 to Right Bracket. Reusing
    /// the shared DrawingML preset lets DOCX and PPTX render the same geometry.
    #[test]
    fn legacy_shape_type_86_maps_to_right_bracket_preset() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shapetype id="_x0000_t86" o:spt="86" filled="f"/>
                <v:shape type="#_x0000_t86"
                  style="position:absolute;margin-left:133.5pt;margin-top:10.3pt;width:13.35pt;height:15.1pt"
                  filled="f"/>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(shapes.len(), 1);
        assert_eq!(shapes[0].preset_geometry.as_deref(), Some("rightBracket"));
    }

    /// §19.1.2.11 imagedata — a bare `<w:pict>` (no `<w:object>` wrapper) whose
    /// `<v:shape>` carries a `<v:imagedata r:id>` is a non-OLE inline VML image.
    /// It must surface as an inline `ImageRun` sized from the shape's CSS `style`
    /// (width/height in pt, §19.1.2.19 style), resolved through the media map.
    #[test]
    fn bare_pict_imagedata_emits_inline_image() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shape id="s1" type="#_x0000_t75" style="width:120pt;height:90pt">
                  <v:imagedata r:id="rIdImg" o:title="logo"/>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let mut media = HashMap::new();
        media.insert("rIdImg".to_string(), "word/media/image1.png".to_string());

        let imgs = image_runs(&body, &media);
        assert_eq!(imgs.len(), 1, "one inline image from the bare pict");
        assert_eq!(imgs[0].image_path, "word/media/image1.png");
        assert!(!imgs[0].anchor, "an inline (position-static) VML image");
        assert!(
            (imgs[0].width_pt - 120.0).abs() < 1e-6,
            "w {}",
            imgs[0].width_pt
        );
        assert!(
            (imgs[0].height_pt - 90.0).abs() < 1e-6,
            "h {}",
            imgs[0].height_pt
        );
        // It must NOT also produce a text-box ShapeRun (the previous behaviour
        // treated any pict shape as a panel).
        assert!(
            shape_runs(&body, &media).is_empty(),
            "an imagedata pict is an image, not a shape panel"
        );
    }

    /// VML §19.1.2.19: `position:absolute` plus page-relative positioning makes
    /// a bare imagedata picture a floating page anchor, not an inline glyph.
    /// Scanned-page DOCX files commonly use this form with a full-page image at
    /// margin-left/top zero.
    #[test]
    fn absolute_page_relative_pict_imagedata_emits_anchored_image() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shape id="s1" type="#_x0000_t75"
                  style="position:absolute;margin-left:0;margin-top:0;width:596.15pt;height:842.05pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page">
                  <v:imagedata r:id="rIdImg"/>
                  <w10:wrap anchorx="page" anchory="page"/>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let media = HashMap::from([(
            "rIdImg".to_string(),
            "word/media/scanned-page.png".to_string(),
        )]);

        let imgs = image_runs(&body, &media);
        assert_eq!(imgs.len(), 1);
        let image = &imgs[0];
        assert!(image.anchor);
        assert_eq!(image.anchor_x_pt, 0.0);
        assert_eq!(image.anchor_y_pt, 0.0);
        assert!(!image.anchor_x_from_margin);
        assert!(!image.anchor_y_from_para);
        assert_eq!(image.anchor_x_relative_from.as_deref(), Some("page"));
        assert_eq!(image.anchor_y_relative_from.as_deref(), Some("page"));
        let acquisition = image
            .anchor_acquisition
            .as_ref()
            .expect("absolute VML picture retains an anchor acquisition");
        assert_eq!(
            acquisition.horizontal.relative_from.as_deref(),
            Some("page")
        );
        assert_eq!(acquisition.vertical.relative_from.as_deref(), Some("page"));
        assert!(matches!(
            acquisition.horizontal.choice,
            AnchorAxisChoiceWire::Offset { value_pt: 0.0 }
        ));
        assert!(matches!(
            acquisition.vertical.choice,
            AnchorAxisChoiceWire::Offset { value_pt: 0.0 }
        ));
        assert_eq!(acquisition.behavior.behind_doc, Some(false));
        assert_eq!(acquisition.wrap.kind, AnchorWrapKindWire::None);
        assert_eq!(acquisition.wrap.distances.left_pt, Some(9.0));
        assert_eq!(acquisition.wrap.distances.right_pt, Some(9.0));
        assert_eq!(acquisition.wrap.distances.top_pt, Some(0.0));
        assert_eq!(acquisition.wrap.distances.bottom_pt, Some(0.0));

        let runs = all_runs(&body, &media);
        let [DocRun::AnchorHost(host), DocRun::Image(_)] = runs.as_slice() else {
            panic!("floating VML image must have one retained anchor host: {runs:?}");
        };
        assert_eq!(
            host.anchor_occurrence_id.as_deref(),
            Some(acquisition.occurrence_id.as_str()),
        );
    }

    /// A `<w10:wrap>` that only names the position frames does not wrap, also
    /// where `mso-wrap-style` says how the text inside the shape wraps.
    #[test]
    fn vml_wrap_without_type_wraps_no_text() {
        let kind_for = |style: &str, wrap: &str| {
            let xml = format!(
                r##"<v:shape xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="urn:schemas-microsoft-com:office:word" style="position:absolute{style}">{wrap}</v:shape>"##
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let shape = doc.root_element();
            vml_word_anchor_wrap(shape, None, shape.attribute("style").unwrap()).kind
        };
        let untyped = r#"<w10:wrap anchorx="page" anchory="page"/>"#;
        assert_eq!(kind_for("", untyped), AnchorWrapKindWire::None);
        assert_eq!(
            kind_for(";mso-wrap-style:square", untyped),
            AnchorWrapKindWire::None
        );
        assert_eq!(
            kind_for("", r#"<w10:wrap type="square" anchorx="page"/>"#),
            AnchorWrapKindWire::Square
        );
    }

    #[test]
    fn absolute_vml_image_preserves_character_line_and_signed_layer_facts() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shape id="s1" type="#_x0000_t75"
                  style="position:absolute;left:2pt;margin-left:3pt;top:5pt;margin-top:7pt;width:40pt;height:20pt;z-index:4;z-index:-5;mso-position-horizontal:absolute;mso-position-horizontal-relative:page;mso-position-horizontal-relative:char;mso-position-vertical:absolute;mso-position-vertical-relative:margin;mso-position-vertical-relative:line;mso-wrap-style:square;mso-wrap-style:none;mso-wrap-distance-left:2pt;mso-wrap-distance-right:3pt;mso-wrap-distance-top:4pt;mso-wrap-distance-bottom:5pt">
                  <v:imagedata r:id="rIdImg"/>
                  <w10:wrap anchorx="char" anchory="line"/>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let media = HashMap::from([("rIdImg".to_string(), "word/media/floating.png".to_string())]);

        let images = image_runs(&body, &media);
        let acquisition = images[0]
            .anchor_acquisition
            .as_ref()
            .expect("VML absolute picture acquisition");
        assert_eq!(
            acquisition.horizontal.relative_from.as_deref(),
            Some("character")
        );
        assert_eq!(acquisition.vertical.relative_from.as_deref(), Some("line"));
        assert!(matches!(
            acquisition.horizontal.choice,
            AnchorAxisChoiceWire::Offset { value_pt } if (value_pt - 5.0).abs() < 1e-6
        ));
        assert!(matches!(
            acquisition.vertical.choice,
            AnchorAxisChoiceWire::Offset { value_pt } if (value_pt - 12.0).abs() < 1e-6
        ));
        assert_eq!(acquisition.behavior.behind_doc, Some(true));
        assert_eq!(
            acquisition.behavior.relative_height,
            Some((i64::from(-5) - i64::from(i32::MIN)) as u32),
        );
        assert_eq!(acquisition.wrap.kind, AnchorWrapKindWire::None);
        assert_eq!(acquisition.wrap.distances.left_pt, Some(2.0));
        assert_eq!(acquisition.wrap.distances.right_pt, Some(3.0));
        assert_eq!(acquisition.wrap.distances.top_pt, Some(4.0));
        assert_eq!(acquisition.wrap.distances.bottom_pt, Some(5.0));
    }

    #[test]
    fn absolute_vml_image_combines_offsets_without_position_override() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shape id="s1" type="#_x0000_t75"
                  style="position:absolute;left:2pt;margin-left:3pt;top:5pt;margin-top:7pt;width:40pt;height:20pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page;mso-wrap-style:square">
                  <v:imagedata r:id="rIdImg"/>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let media = HashMap::from([("rIdImg".to_string(), "word/media/floating.png".to_string())]);
        let images = image_runs(&body, &media);
        let acquisition = images[0]
            .anchor_acquisition
            .as_ref()
            .expect("VML absolute picture acquisition");

        assert!(matches!(
            acquisition.horizontal.choice,
            AnchorAxisChoiceWire::Offset { value_pt: 5.0 }
        ));
        assert!(matches!(
            acquisition.vertical.choice,
            AnchorAxisChoiceWire::Offset { value_pt: 12.0 }
        ));
        assert_eq!(acquisition.wrap.kind, AnchorWrapKindWire::None);
        assert_eq!(
            acquisition.wrap.authored_kinds,
            vec!["vml:wrap-omitted".to_string()]
        );
    }

    /// A bare `<w:pict>` imagedata with a dangling `r:id` (not in the media map)
    /// emits nothing — the part cannot be located, so it is skipped rather than
    /// producing a path-less image.
    #[test]
    fn bare_pict_imagedata_dangling_rid_emits_nothing() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shape id="s1" type="#_x0000_t75" style="width:120pt;height:90pt">
                  <v:imagedata r:id="rIdMissing"/>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let media = HashMap::new();
        assert!(image_runs(&body, &media).is_empty());
        assert!(shape_runs(&body, &media).is_empty());
    }

    /// A `<v:imagedata>` living inside a `<v:group>` uses the GROUP's coordinate
    /// system (`coordsize`), not points, for the shape's width/height. Resolving
    /// that requires the full VML group transform, which is a separate feature —
    /// so a grouped imagedata is left unresolved here (no mis-sized image) rather
    /// than treating the group-unit dimensions as points. (sample-1's header
    /// background is exactly this grouped form.)
    #[test]
    fn grouped_pict_imagedata_is_not_mis_sized() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:group id="g1" style="position:absolute;width:612pt;height:792pt"
                         coordsize="77724,100584">
                  <v:shape id="s1" type="#_x0000_t75" style="width:77724;height:100584">
                    <v:imagedata r:id="rIdBg" o:title="background"/>
                  </v:shape>
                </v:group>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let mut media = HashMap::new();
        media.insert("rIdBg".to_string(), "word/media/image50.png".to_string());
        // No image run with a 77724pt width (the group-unit value taken as pt).
        let imgs = image_runs(&body, &media);
        assert!(
            imgs.iter().all(|i| i.width_pt < 5000.0),
            "a grouped imagedata must not be sized from group units as pt: {:?}",
            imgs.iter().map(|i| i.width_pt).collect::<Vec<_>>()
        );
    }

    /// §19.1.2.23 textpath — Word's canonical text watermark: a
    /// `PowerPlusWaterMarkObject` `<v:shape type="#_x0000_t136">` positioned
    /// absolute + centred in the margin box, rotated, `stroked="f"`, with a
    /// `<v:fill opacity>` and a `<v:textpath string="…" style="font-family:…">`.
    /// It must surface as a ShapeRun carrying the text_path (string + font),
    /// rotation (§19.1.2.19), fill colour, and fill_opacity (§19.1.2.5) — the
    /// retained acquisition uses the resolved text-path controls to decide
    /// whether and how the authored text is fitted.
    #[test]
    fn watermark_textpath_shape_carries_text_rotation_and_opacity() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136"
                  style="position:absolute;margin-left:0;margin-top:0;width:415pt;height:207.5pt;rotation:315;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin"
                  fillcolor="silver" stroked="f">
                  <v:fill opacity=".5"/>
                  <v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt"
                    string="DRAFT"/>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(shapes.len(), 1, "one watermark shape");
        let s = &shapes[0];
        let tp = s.text_path.as_ref().expect("text_path must be present");
        assert_eq!(tp.string, "DRAFT");
        assert_eq!(
            tp.font_family.as_deref(),
            Some("Calibri"),
            "quotes stripped"
        );
        assert!((s.width_pt - 415.0).abs() < 1e-6, "w {}", s.width_pt);
        assert!((s.height_pt - 207.5).abs() < 1e-6, "h {}", s.height_pt);
        // rotation:315 deg (clockwise) from the shape style.
        assert!((s.rotation - 315.0).abs() < 1e-6, "rotation {}", s.rotation);
        // fillcolor silver → hex, opacity .5.
        match &s.fill {
            Some(ShapeFill::Solid { color }) => assert_eq!(color, "c0c0c0", "silver → c0c0c0"),
            other => panic!("expected silver solid fill, got {other:?}"),
        }
        assert!(
            (s.fill_opacity.unwrap() - 0.5).abs() < 1e-6,
            "opacity {:?}",
            s.fill_opacity
        );
        // It is a WordArt text path, not a text-box panel.
        assert!(s.text_blocks.is_empty(), "no txbx body text");
        // stroked="f" ⇒ no stroke.
        assert_eq!(s.stroke_width, 0.0, "stroked=f ⇒ no stroke");
        // Centred in the margin box (§19.1.2.19 mso-position-*).
        assert_eq!(s.anchor_x_align.as_deref(), Some("center"));
        assert_eq!(s.anchor_y_align.as_deref(), Some("center"));
        assert_eq!(s.anchor_x_relative_from.as_deref(), Some("margin"));
        assert_eq!(s.anchor_y_relative_from.as_deref(), Some("margin"));
        // Negative z-index ⇒ behind the body text.
        assert!(s.behind_doc, "negative z-index ⇒ behindDoc");
    }

    #[test]
    fn image_pattern_on_vml_textpath_retains_the_image_brush() {
        let body = format!(
            r##"<w:document{ns}><w:body><w:p><w:r><w:pict>
              <v:shape id="PowerPlusWaterMarkObject1"
                style="position:absolute;width:420pt;height:250pt;rotation:315;z-index:-251657216"
                fillcolor="#D21D54" stroked="f">
                <v:fill type="pattern" color="#D21D54" color2="#12CED4" r:id="rIdPattern"/>
                <v:path textpathok="t"/>
                <v:textpath on="t" fitshape="t" string="PATTERN WATERMARK"/>
              </v:shape>
            </w:pict></w:r></w:p></w:body></w:document>"##,
            ns = VML_NS,
        );
        let mut media = HashMap::new();
        media.insert(
            "rIdPattern".to_string(),
            "word/media/pattern.png".to_string(),
        );
        let shapes = shape_runs(&body, &media);
        assert_eq!(shapes.len(), 1);
        assert!(shapes[0].text_path.is_some());
        match &shapes[0].fill {
            Some(ShapeFill::Image {
                duotone: Some(colors),
                ..
            }) => assert_eq!(
                (colors.clr1.as_str(), colors.clr2.as_str()),
                ("12ced4", "d21d54")
            ),
            other => panic!("expected patterned textpath ink, got {other:?}"),
        }
    }

    /// Word writes a shape type once, in the first w:pict that uses it; a
    /// later shape in another w:pict references it by id. Such shapes are
    /// inline objects when their style is not position:absolute.
    #[test]
    fn later_pict_resolves_an_earlier_shapetype_and_flows_inline() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" path="m@7,l@8,m@5,21600l@6,21600e">
                  <v:path textpathok="t"/><v:textpath on="t" fitshape="t"/>
                </v:shapetype>
                <v:shape id="a" type="#_x0000_t136" style="width:144pt;height:36pt" fillcolor="red" stroked="f">
                  <v:textpath string="ONE"/></v:shape>
              </w:pict></w:r></w:p>
              <w:p><w:r><w:pict>
                <v:shape id="b" type="#_x0000_t136" style="width:144pt;height:36pt" fillcolor="blue" stroked="f">
                  <v:textpath string="TWO"/></v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(shapes.len(), 2);
        assert!(shapes.iter().all(|shape| shape.text_path.is_some()));
        assert!(shapes.iter().all(|shape| shape.inline));
    }

    #[test]
    fn rotation_reads_degrees_and_fixed_degrees() {
        for (style, degrees) in [
            ("rotation:45", 45.0),
            ("rotation:-90", -90.0),
            ("rotation:4751360fd", 72.5),
            ("rotation:-2949120fd", -45.0),
            ("rotation:fd", 0.0),
            ("width:4pt", 0.0),
        ] {
            assert_eq!(vml_css_rotation_deg(style), degrees, "{style}");
        }
    }

    #[test]
    fn color_forms_of_office_are_read() {
        for (value, expected) in [
            ("#ffc", Some("ffffcc")),
            ("#F30 [2]", Some("ff3300")),
            ("#4f81bd [3204]", Some("4f81bd")),
            ("rgb(95,39,38)", Some("5f2726")),
            ("rgb(95, 39, 38) [5]", Some("5f2726")),
            ("rgb(95,39)", None),
            ("Red", Some("ff0000")),
            ("black [3213]", Some("000000")),
            ("darkSeaGreen", Some("8fbc8f")),
            ("window", Some("ffffff")),
            ("buttonFace [67]", Some("f0f0f0")),
            ("infoBackground", Some("ffffe1")),
            ("#ff", None),
        ] {
            assert_eq!(vml_color_hex6(value).as_deref(), expected, "{value}");
        }
    }

    /// ECMA-376 Part 4 §19.1.2.19: an omitted vertical frame is `text`, also for
    /// a shape behind the text.
    #[test]
    fn vml_shape_without_a_vertical_frame_counts_from_its_paragraph() {
        for z_index in [5, -5] {
            let shapes = shape_runs(
                &format!(
                    r#"<w:document{ns}><w:body><w:p><w:r><w:pict><v:rect style="position:absolute;margin-top:12pt;width:10pt;height:10pt;z-index:{z_index}"/></w:pict></w:r></w:p></w:body></w:document>"#,
                    ns = VML_NS
                ),
                &HashMap::new(),
            );
            assert_eq!(shapes[0].behind_doc, z_index < 0);
            assert!(shapes[0].anchor_y_from_para);
        }
    }

    /// Older Word files state no `mso-position-*-relative`; the z-index of such
    /// a shape still orders it among all anchors of the page.
    #[test]
    fn a_shape_without_relative_frames_keeps_its_z_index() {
        let body = format!(
            r##"<w:document{ns}><w:body><w:p><w:r><w:pict>
              <v:rect id="a" style="position:absolute;margin-left:5pt;margin-top:5pt;width:40pt;height:20pt;z-index:251666432"/>
            </w:pict></w:r><w:r><w:pict>
              <v:rect id="b" style="position:absolute;margin-left:5pt;margin-top:5pt;width:40pt;height:20pt;z-index:-251658240"/>
            </w:pict></w:r></w:p></w:body></w:document>"##,
            ns = VML_NS,
        );
        let shapes = shape_runs(&body, &HashMap::new());
        let stacking = shapes
            .iter()
            .map(|shape| {
                (
                    shape.anchor_acquisition.is_none(),
                    shape.behind_doc,
                    shape.z_order,
                )
            })
            .collect::<Vec<_>>();
        assert_eq!(
            stacking,
            [(true, false, 251_666_432), (true, true, 1_895_825_408)]
        );
    }

    fn vml_docx(document_xml: &str) -> Vec<u8> {
        use std::io::Write;
        use zip::write::SimpleFileOptions;
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut writer);
            writer
                .start_file("word/document.xml", SimpleFileOptions::default())
                .unwrap();
            writer.write_all(document_xml.as_bytes()).unwrap();
            writer.finish().unwrap();
        }
        bytes
    }

    fn streamed_shapes(body: &[BodyElement]) -> Vec<&ShapeRun> {
        body.iter()
            .filter_map(|element| match element {
                BodyElement::Paragraph(paragraph) => Some(paragraph.runs.iter()),
                _ => None,
            })
            .flatten()
            .filter_map(|run| match run {
                DocRun::Shape(shape) => Some(shape.as_ref()),
                _ => None,
            })
            .collect()
    }

    fn two_block_wordart(fill: &str) -> String {
        format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" fillcolor="{fill}" path="m@7,l@8,m@5,21600l@6,21600e">
                  <v:path textpathok="t"/><v:textpath on="t" fitshape="t"/>
                </v:shapetype>
              </w:pict></w:r></w:p>
              <w:p><w:r><w:pict>
                <v:shape id="b" type="#_x0000_t136" style="width:144pt;height:36pt" stroked="f">
                  <v:textpath string="TWO"/></v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        )
    }

    /// The shape types of one streamed document never reach another cursor,
    /// even when the cursors' pulls interleave; a definition-only w:pict
    /// still defines its shape type for later blocks.
    #[test]
    fn interleaved_streamed_cursors_keep_their_own_shapetypes() {
        let mut first = open_zip(vml_docx(&two_block_wordart("#FF0000"))).unwrap();
        let mut second = open_zip(vml_docx(&two_block_wordart("#0000FF"))).unwrap();
        let mut first_cursor = DocxBodyCursor::start(&mut first).ok().unwrap();
        let mut first_body = Vec::new();
        if let StreamedDocumentUnit::Body { body } = first_cursor.next_unit(&mut first).unwrap() {
            first_body.extend(body);
        }
        let mut second_cursor = DocxBodyCursor::start(&mut second).ok().unwrap();
        let mut second_body = Vec::new();
        while let StreamedDocumentUnit::Body { body } =
            second_cursor.next_unit(&mut second).unwrap()
        {
            second_body.extend(body);
        }
        while let StreamedDocumentUnit::Body { body } = first_cursor.next_unit(&mut first).unwrap()
        {
            first_body.extend(body);
        }
        let first_shapes = streamed_shapes(&first_body);
        let second_shapes = streamed_shapes(&second_body);
        assert_eq!(first_shapes.len(), 1);
        assert_eq!(second_shapes.len(), 1);
        fn solid(shape: &ShapeRun) -> Option<String> {
            match shape.fill.as_ref() {
                Some(ShapeFill::Solid { color }) => Some(color.to_ascii_lowercase()),
                _ => None,
            }
        }
        assert_eq!(solid(first_shapes[0]).as_deref(), Some("ff0000"));
        assert_eq!(solid(second_shapes[0]).as_deref(), Some("0000ff"));
    }

    /// A recorded shape type keeps the namespace bindings in scope at its
    /// definition, including prefixes bound on an ancestor element.
    #[test]
    fn recorded_shapetype_keeps_inherited_namespace_prefixes() {
        let document = r##"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:vv="urn:schemas-microsoft-com:vml" xmlns:oo="urn:schemas-microsoft-com:office:office"><w:body>
              <w:p><w:r><w:pict>
                <vv:shapetype id="_x0000_t136" coordsize="21600,21600" oo:spt="136" path="m@7,l@8,m@5,21600l@6,21600e">
                  <vv:path textpathok="t"/><vv:textpath on="t" fitshape="t"/>
                </vv:shapetype>
              </w:pict></w:r></w:p>
              <w:p><w:r><w:pict>
                <vv:shape id="b" type="#_x0000_t136" style="width:144pt;height:36pt" fillcolor="blue" stroked="f">
                  <vv:textpath string="TWO"/></vv:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##;
        let document = parse_streamed(&mut open_zip(vml_docx(document)).unwrap()).unwrap();
        let shapes = streamed_shapes(&document.body);
        assert_eq!(shapes.len(), 1);
        assert!(shapes[0].text_path.is_some());
    }

    /// A shape type resolves only from a definition that precedes the shape
    /// (or shares its w:pict), in the streamed and whole-story paths alike.
    #[test]
    fn shapetype_defined_after_its_shape_does_not_resolve() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:rect id="a" type="#later" style="width:20pt;height:30pt"/>
              </w:pict></w:r><w:r><w:pict>
                <v:shapetype id="later" fillcolor="#ff0000"/>
                <v:rect id="b" type="#later" style="width:20pt;height:30pt"/>
              </w:pict></w:r></w:p>
              <w:p><w:r><w:pict>
                <v:rect id="c" type="#later" style="width:20pt;height:30pt"/>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        fn red(shape: &ShapeRun) -> bool {
            matches!(shape.fill.as_ref(), Some(ShapeFill::Solid { color }) if color == "ff0000")
        }
        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(
            shapes.iter().map(red).collect::<Vec<_>>(),
            [false, true, true]
        );
        let document = parse_streamed(&mut open_zip(vml_docx(&body)).unwrap()).unwrap();
        let streamed = streamed_shapes(&document.body);
        assert_eq!(
            streamed.iter().map(|shape| red(shape)).collect::<Vec<_>>(),
            [false, true, true]
        );
    }

    /// The per-definition byte bound covers the re-declared namespaces, so a
    /// tiny shape type under a huge inherited namespace is not recorded.
    #[test]
    fn recorded_shapetype_bound_counts_inherited_namespaces() {
        let uri = format!("urn:{}", "x".repeat(70 * 1024));
        let document = format!(
            r##"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:big="{uri}"><w:body>
              <w:p><w:r><w:pict><v:shapetype id="t" fillcolor="#ff0000"/></w:pict></w:r></w:p>
              <w:p><w:r><w:pict><v:rect type="#t" style="width:20pt;height:30pt"/></w:pict></w:r></w:p>
            </w:body></w:document>"##
        );
        let mut index = VmlShapeTypeIndex::default();
        let parsed = roxmltree::Document::parse(&document).unwrap();
        index.index(parsed.root_element());
        assert!(index.types.is_empty());
        assert_eq!(index.bytes, 0);
        let small = document.replace(&uri, "urn:small");
        let parsed = roxmltree::Document::parse(&small).unwrap();
        index.index(parsed.root_element());
        assert_eq!(index.types.len(), 1);
        assert_eq!(index.bytes, index.types["t"].xml.len());
    }

    /// CSS relative positioning keeps the inline flow advance and offsets the
    /// painted shape by left/top; a static shape ignores both.
    #[test]
    fn relative_inline_vml_shape_keeps_its_paint_offset() {
        let body = format!(
            r##"<w:document{ns}><w:body><w:p>
              <w:r><w:pict><v:rect style="position:relative;left:20pt;top:10pt;margin-left:5pt;width:30pt;height:12pt"/></w:pict></w:r>
              <w:r><w:pict><v:rect style="left:20pt;top:10pt;width:30pt;height:12pt"/></w:pict></w:r>
            </w:p></w:body></w:document>"##,
            ns = VML_NS,
        );
        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(shapes.len(), 2);
        assert!(shapes.iter().all(|shape| shape.inline));
        let offset = |shape: &ShapeRun| (shape.inline_offset_x_pt, shape.inline_offset_y_pt);
        assert_eq!(offset(&shapes[0]), (20.0, 10.0));
        assert_eq!(offset(&shapes[1]), (0.0, 0.0));
    }

    /// Part 4 §19.1.2 `o:hr`: an inline rule is acquired with its length
    /// ([MS-OI29500] §2.1.1790: hrpct in tenths of a percent, default 1000, 0 = own
    /// width) and ST_HrAlign alignment instead of the unsupported marker; an
    /// absolutely positioned rule stays disclosed.
    #[test]
    fn inline_vml_horizontal_rule_is_acquired() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict><v:rect style="width:0;height:1.5pt" o:hralign="center" o:hrstd="t" o:hr="t" fillcolor="#a0a0a0" stroked="f"/></w:pict></w:r></w:p>
              <w:p><w:r><w:pict><v:rect style="width:0;height:3pt" o:hrpct="500" o:hralign="right" o:hrstd="t" o:hrnoshade="t" o:hr="t" fillcolor="#12bfd8" stroked="f"/></w:pict></w:r></w:p>
              <w:p><w:r><w:pict><v:rect style="width:120pt;height:2pt" o:hrpct="0" o:hr="t" stroked="f"/></w:pict></w:r></w:p>
              <w:p><w:r><w:pict><v:rect style="width:0;height:2pt" o:hrpct="1500" o:hralign="middle" o:hr="t"/></w:pict></w:r></w:p>
              <w:p><w:r><w:pict><v:rect style="position:absolute;width:100pt;height:2pt" o:hr="t"/></w:pict></w:r></w:p>
              <w:p><w:r><w:pict><v:shape style="width:50pt;height:2pt" coordsize="10,10" path="m,l10,,10,10,,10xe" o:hrpct="500" o:hr="t"/></w:pict></w:r></w:p>
              <w:p><w:r><w:pict><v:rect xmlns:z="urn:example:foreign" style="width:100pt;height:2pt" z:hr="t" z:hrpct="500"/></w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );
        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(shapes.len(), 7);
        let rule = |shape: &ShapeRun| {
            shape
                .vml_horizontal_rule
                .as_ref()
                .map(|rule| (rule.width_fraction, rule.align.clone()))
        };
        assert!(shapes[..4]
            .iter()
            .all(|shape| shape.inline && shape.text_box_content.is_empty()));
        assert_eq!(rule(&shapes[0]), Some((Some(1.0), "center".into())));
        assert_eq!(shapes[0].height_pt, 1.5);
        assert!(matches!(
            shapes[0].fill.as_ref(),
            Some(ShapeFill::Solid { color }) if color.eq_ignore_ascii_case("a0a0a0")
        ));
        assert_eq!(rule(&shapes[1]), Some((Some(0.5), "right".into())));
        assert_eq!(rule(&shapes[2]), Some((None, "left".into())));
        assert_eq!(shapes[2].width_pt, 120.0);
        assert_eq!(rule(&shapes[3]), Some((Some(1.0), "left".into())));
        assert_eq!(rule(&shapes[4]), None);
        assert!(!shapes[4].inline);
        assert_eq!(shapes[4].text_box_content.len(), 1);
        // A custom path resolves against its authored extent: own width.
        assert_eq!(rule(&shapes[5]), Some((None, "left".into())));
        assert_eq!(shapes[5].width_pt, 50.0);
        // o:hrnoshade is kept; it defaults to false (a shaded rule).
        let no_shade =
            |shape: &ShapeRun| shape.vml_horizontal_rule.as_ref().map(|rule| rule.no_shade);
        assert_eq!(no_shade(&shapes[0]), Some(false));
        assert_eq!(no_shade(&shapes[1]), Some(true));
        // Only the Office namespace makes a rule; a foreign `hr` stays an
        // unknown attribute and is disclosed as before.
        assert_eq!(rule(&shapes[6]), None);
        assert_eq!(shapes[6].text_box_content.len(), 1);
    }

    /// ECMA-376 Part 4's transitional VML schema places `textpathok` on
    /// `<v:path>` (CT_Path) and the remaining WordArt switches on
    /// `<v:textpath>` (CT_TextPath). Word's built-in text-path shape types put
    /// those facts on the referenced `<v:shapetype>` while the shape instance
    /// supplies the string and font style. Preserve the fully resolved facts;
    /// an instance attribute wins over its shape-type default.
    #[test]
    fn textpath_inherits_wordart_facts_from_real_shapetype() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136"
                  adj="10800" path="m@7,l@8,m@5,21600l@6,21600e">
                  <v:path textpathok="t" o:connecttype="custom"/>
                  <v:textpath on="t" fitshape="t" fitpath="f" trim="t" xscale="f"/>
                </v:shapetype>
                <v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136"
                  style="position:absolute;width:415pt;height:207.5pt" stroked="f">
                  <v:textpath trim="f"
                    style="font-family:&quot;Calibri&quot;;font-size:1pt"
                    string="DRAFT"/>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );

        let shapes = shape_runs(&body, &HashMap::new());
        assert_eq!(shapes.len(), 1);
        let wire = serde_json::to_value(
            shapes[0]
                .text_path
                .as_ref()
                .expect("text path must be parsed"),
        )
        .expect("text path serializes");

        assert_eq!(wire["textPathOk"], true);
        assert_eq!(wire["on"], true);
        assert_eq!(wire["fitShape"], true);
        assert_eq!(wire["fitPath"], false);
        assert_eq!(wire["trim"], false, "shape instance overrides shapetype");
        assert_eq!(wire["xScale"], false);
        assert_eq!(wire["fontSizePt"], 1.0);
    }

    /// CT_Path / CT_TextPath boolean controls default to false. Emit those
    /// defaults explicitly so parser-originated text paths retain provenance;
    /// an object constructed only through the stable public model has no such
    /// private wire keys.
    #[test]
    fn textpath_serializes_explicit_false_control_defaults() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:pict>
                <v:shape style="width:120pt;height:40pt" stroked="f">
                  <v:textpath style="font-family:Arial;font-size:14pt" string="NOTICE"/>
                </v:shape>
              </w:pict></w:r></w:p>
            </w:body></w:document>"##,
            ns = VML_NS,
        );

        let shapes = shape_runs(&body, &HashMap::new());
        let wire = serde_json::to_value(
            shapes[0]
                .text_path
                .as_ref()
                .expect("text path must be parsed"),
        )
        .expect("text path serializes");

        for key in ["textPathOk", "on", "fitShape", "fitPath", "trim", "xScale"] {
            assert_eq!(wire[key], false, "{key} must materialize its false default");
        }
        assert_eq!(wire["fontSizePt"], 14.0, "font size is authored input");
    }

    #[test]
    fn textpath_font_declarations_expand_before_template_cascade() {
        let parse = |template: &str, instance: &str| {
            let xml = format!(
                r#"<root><textpath style="{template}"/><textpath style="{instance}" string="Fjp"/></root>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let mut children = doc.root_element().children().filter(|n| n.is_element());
            let inherited = children.next().unwrap();
            parse_vml_textpath(children.next().unwrap(), Some(inherited), Some(true)).unwrap()
        };
        let inherited = "font-family:Arial;font-size:12pt;font-weight:bold;font-style:italic";
        for style in [
            "font:normal normal normal 24pt 'Times New Roman'",
            "font:24pt &quot;Times New Roman&quot;",
            "font-weight:bold;font-style:italic;font-size:8pt;font:24pt/1.2 'Times New Roman'",
            "font:italic bold 8pt Arial;font:24pt / 28pt Times New Roman",
        ] {
            let text = parse(inherited, style);
            assert_eq!(
                text.font_family.as_deref(),
                Some("Times New Roman"),
                "{style}"
            );
            assert_eq!(text.vml.font_size_pt, Some(24.0), "{style}");
            assert!(!text.bold && !text.italic, "shorthand resets both: {style}");
        }
        let text = parse(
            "font:italic bold 24pt 'Times New Roman'",
            "font-weight:normal",
        );
        assert_eq!(text.font_family.as_deref(), Some("Times New Roman"));
        assert_eq!(text.vml.font_size_pt, Some(24.0));
        assert!(
            !text.bold && text.italic,
            "only the authored longhand overrides"
        );
        let text = parse(inherited, "font:24pt Arial;font-family:'Times New Roman';font-size:18pt;font-weight:bold;font-style:oblique");
        assert_eq!(text.font_family.as_deref(), Some("Times New Roman"));
        assert_eq!(text.vml.font_size_pt, Some(18.0));
        assert!(
            text.bold && text.italic,
            "later longhands win over shorthand"
        );
        let text = parse("", "font:italic bold medium Arial");
        assert_eq!(text.font_family.as_deref(), Some("Arial"));
        assert!(
            text.bold && text.italic,
            "keep existing fitted-font facts even without a point metric"
        );
    }

    /// §19.1.2.5 opacity — the "52429f" form (1/65536-ths, trailing `f`) decodes
    /// to 0.8; an absent `<v:fill opacity>` ⇒ fully opaque (`fill_opacity` =
    /// None). Also checks an unquoted `font-family`.
    #[test]
    fn watermark_opacity_fraction_form_decodes() {
        let mk = |fill: &str| {
            format!(
                r##"<w:document{ns}><w:body>
                  <w:p><w:r><w:pict>
                    <v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136"
                      style="position:absolute;width:400pt;height:200pt" fillcolor="red" stroked="f">
                      {fill}
                      <v:textpath style="font-family:Arial" string="CONFIDENTIAL"/>
                    </v:shape>
                  </w:pict></w:r></w:p>
                </w:body></w:document>"##,
                ns = VML_NS,
                fill = fill,
            )
        };
        let f_form = shape_runs(&mk(r#"<v:fill opacity="52429f"/>"#), &HashMap::new());
        assert!(
            (f_form[0].fill_opacity.unwrap() - 0.8).abs() < 1e-3,
            "52429f → 0.8, got {:?}",
            f_form[0].fill_opacity
        );
        let no_fill = shape_runs(&mk(""), &HashMap::new());
        assert!(
            no_fill[0].fill_opacity.is_none(),
            "no <v:fill opacity> ⇒ opaque (None)"
        );
        assert_eq!(
            no_fill[0]
                .text_path
                .as_ref()
                .unwrap()
                .font_family
                .as_deref(),
            Some("Arial")
        );
    }
}
