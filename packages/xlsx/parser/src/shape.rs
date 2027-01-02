//! Worksheet shapes, connectors and groups (`xdr:sp`, `xdr:cxnSp`, `xdr:grpSp`).

use crate::drawing::{
    absolute_anchor_rect, build_drawing_rid_urls, drawing_anchor_tag, parse_xdr_col, parse_xdr_row,
    parse_xfrm, selected_anchor_content, xdr_node_hidden, ParsedSheetDrawing,
};
use crate::drawing_style::{
    parse_solid_fill, parse_xlsx_drawingml_fill, resolve_xlsx_fill_ref, resolve_xlsx_line_ref,
    xlsx_fill_fallback_color, xlsx_line_wire_properties, XlsxSchemeResolver,
};
use crate::shape_text::{parse_tx_body, ThemeLatinFonts};
use crate::types::*;
use ooxml_common::blip::{
    blip_embed_rid, mime_from_ext, parse_blip_duotone, parse_blip_effects, parse_src_rect,
    svg_blip_rid,
};
#[cfg(test)]
use ooxml_common::depth::parse_guarded;
use ooxml_common::depth::DepthGuard;
use ooxml_common::drawing::{
    anchor_holds_turned_box, DrawingGroupSpec, DrawingGroupTransform, DrawingRect,
};
use ooxml_common::ns::is_xdr_ns;
use ooxml_common::theme::ThemeFormatScheme;
use ooxml_common::xml_node::child as xml_child;
use std::collections::HashMap;

/// Adapt the shared DrawingML `a:custGeom` grammar to XLSX's existing raw
/// path-coordinate wire model.
fn parse_custom_paths(
    cust_geom: roxmltree::Node<'_, '_>,
    shape_width: f64,
    shape_height: f64,
) -> Vec<PathInfo> {
    use ooxml_common::custom_geometry::{parse_custom_geometry, PathCommand};

    parse_custom_geometry(cust_geom, shape_width, shape_height)
        .paths
        .into_iter()
        .map(|path| {
            let commands = path
                .commands
                .into_iter()
                .map(|command| match command {
                    PathCommand::MoveTo { x, y } => PathCmd::MoveTo { x, y },
                    PathCommand::LineTo { x, y } => PathCmd::LineTo { x, y },
                    PathCommand::CubicBezierTo {
                        x1,
                        y1,
                        x2,
                        y2,
                        x,
                        y,
                    } => PathCmd::CubicBezTo {
                        x1,
                        y1,
                        x2,
                        y2,
                        x3: x,
                        y3: y,
                    },
                    PathCommand::QuadraticBezierTo { x1, y1, x, y } => PathCmd::QuadBezTo {
                        x1,
                        y1,
                        x2: x,
                        y2: y,
                    },
                    PathCommand::ArcTo {
                        wr,
                        hr,
                        st_ang,
                        sw_ang,
                    } => PathCmd::ArcTo {
                        wr,
                        hr,
                        st_ang,
                        sw_ang,
                    },
                    PathCommand::Close => PathCmd::Close,
                })
                .collect();
            PathInfo {
                w: path.width,
                h: path.height,
                fill: path.fill,
                stroke: path.stroke,
                even_odd: false,
                commands,
            }
        })
        .collect()
}

pub(crate) fn parse_sp_geom(
    sp_pr: &roxmltree::Node,
    shape_width: f64,
    shape_height: f64,
) -> Option<ShapeGeom> {
    for c in sp_pr.children().filter(|n| n.is_element()) {
        match c.tag_name().name() {
            "prstGeom" => {
                return Some(ShapeGeom::Preset {
                    name: c.attribute("prst").unwrap_or("rect").to_string(),
                    adj: ooxml_common::preset_geometry::parse_preset_adj(c),
                });
            }
            "custGeom" => {
                let paths = parse_custom_paths(c, shape_width, shape_height);
                return Some(ShapeGeom::Custom { paths });
            }
            _ => {}
        }
    }
    None
}

// ─── Shape group parsing ────────────────────────────────────────────────────
//
// ECMA-376 §20.5.2.17 `<xdr:grpSp>` / §20.1.9 DrawingML shapes. Each
// top-level grpSp inside a twoCellAnchor has its own coordinate system:
//   - grpSpPr/xfrm/off,ext     : group's position/size in parent coords
//   - grpSpPr/xfrm/chOff,chExt : origin/extent of the group's child coords
//
// A child sp at child coord (cx, cy) maps to parent coord:
//   parent.x = off.x + (cx - chOff.x) / chExt.cx * ext.cx
//
// For rendering, we chain these transforms down to the top-level grpSp and
// then normalize each leaf shape's rect into [0,1] of the top-level ext.

/// Recursively walk an `xdr:grpSp` / `xdr:sp` tree, chaining coordinate
/// transforms, and push leaf shapes (normalized to [0,1] of `root_ext`) into
/// `out`.
// The arguments are the running coordinate-transform state threaded through the
// recursion (root offset/extent, accumulated scale/translation, theme + rels);
// bundling them into a struct would only move the same fields elsewhere without
// improving clarity.
//
// `depth` bounds the nested-`<xdr:grpSp>` recursion so a hand-crafted, thousands-
// deep group nest cannot overflow the fixed WASM stack and trap the parse. Past
// the shared limit the group's children are dropped and the rest of the drawing
// still parses (graceful degradation). See `ooxml_common::depth`.
#[allow(clippy::too_many_arguments)]
pub(crate) fn collect_shapes(
    node: &roxmltree::Node,
    root_off_x: f64,
    root_off_y: f64,
    root_ext_x: f64,
    root_ext_y: f64,
    // cumulative Annex L transform from current local coords into root coords
    transform: DrawingGroupTransform,
    theme_colors: &[String],
    theme_format_scheme: &ThemeFormatScheme,
    theme_fonts: ThemeLatinFonts<'_>,
    rid_urls: &HashMap<String, String>,
    out: &mut Vec<ShapeInfo>,
    depth: DepthGuard,
) {
    for child in node.children().filter(|n| n.is_element()) {
        let tag = child.tag_name().name();
        // §20.1.2.2.8 — a shape/pic/group whose own `<xdr:cNvPr hidden="1">`
        // marks it hidden is not rendered. Skipping a `grpSp` here elides its
        // whole subtree (the recursion below never runs for it).
        if matches!(tag, "sp" | "pic" | "grpSp" | "cxnSp") && xdr_node_hidden(&child) {
            continue;
        }
        if tag == "grpSp" {
            // Stop recursion at the existing ceiling. descend() latches a
            // typed resource failure, so the package rejects this projection.
            let Some(child_depth) = depth.descend() else {
                continue;
            };
            // Nested grpSp: compose the transform by the group's own xfrm.
            let grp_sp_pr = child
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "grpSpPr");
            let xfrm = grp_sp_pr
                .and_then(|n| {
                    n.children()
                        .find(|c| c.is_element() && c.tag_name().name() == "xfrm")
                })
                .as_ref()
                .and_then(parse_xfrm);
            let child_transform = if let Some(x) = xfrm {
                // Without chOff/chExt, DrawingML defines no distinct child
                // coordinate system; using ext as chExt keeps scale at 1 while
                // still applying the group's offset.
                let child_ext_x = if x.has_ch { x.ch_ext_x } else { x.ext_x };
                let child_ext_y = if x.has_ch { x.ch_ext_y } else { x.ext_y };
                let child_off_x = if x.has_ch { x.ch_off_x } else { 0.0 };
                let child_off_y = if x.has_ch { x.ch_off_y } else { 0.0 };
                transform.compose_group(DrawingGroupSpec {
                    off_x: x.off_x,
                    off_y: x.off_y,
                    ext_x: x.ext_x,
                    ext_y: x.ext_y,
                    child_off_x,
                    child_off_y,
                    child_ext_x,
                    child_ext_y,
                    rotation_degrees: x.rot,
                    flip_h: x.flip_h,
                    flip_v: x.flip_v,
                })
            } else {
                transform
            };
            collect_shapes(
                &child,
                root_off_x,
                root_off_y,
                root_ext_x,
                root_ext_y,
                child_transform,
                theme_colors,
                theme_format_scheme,
                theme_fonts,
                rid_urls,
                out,
                child_depth,
            );
        } else if tag == "sp" || tag == "cxnSp" {
            // `<xdr:cxnSp>` (ECMA-376 Part 1 §20.5.2.13) carries the same
            // `<xdr:spPr>` (§20.5.2.30) / `<xdr:style>` children as `<xdr:sp>`
            // (§20.5.2.29); only its non-visual block differs
            // (`<xdr:nvCxnSpPr>` §20.5.2.19 with `<xdr:cNvCxnSpPr>` §20.5.2.4,
            // whose connection sites are not needed to paint). So a connector
            // is a shape whose preset is a line or a bent/curved connector and
            // whose `<a:ln>` may carry head/tail ends (§20.1.8.38 / §20.1.8.57).
            let sp_pr = child
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "spPr");
            let Some(sp_pr) = sp_pr else {
                continue;
            };
            let xfrm_node = sp_pr
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "xfrm");
            let Some(xfrm_n) = xfrm_node else {
                continue;
            };
            let Some(xfrm) = parse_xfrm(&xfrm_n) else {
                continue;
            };
            // Shape rect in root coords. Use the cross-format DrawingML mapper
            // so a quarter-turned leaf under non-uniform group scale keeps its
            // transformed centre and swaps the applicable scale axes.
            let root_rect = transform.apply_rect(DrawingRect {
                x: xfrm.off_x,
                y: xfrm.off_y,
                width: xfrm.ext_x,
                height: xfrm.ext_y,
                rotation_degrees: xfrm.rot,
                flip_h: xfrm.flip_h,
                flip_v: xfrm.flip_v,
            });
            let root_x = root_rect.x;
            let root_y = root_rect.y;
            let root_w = root_rect.width;
            let root_h = root_rect.height;

            // Normalize to [0,1] of root ext
            if root_ext_x == 0.0 || root_ext_y == 0.0 {
                continue;
            }
            let nx = (root_x - root_off_x) / root_ext_x;
            let ny = (root_y - root_off_y) / root_ext_y;
            let nw = root_w / root_ext_x;
            let nh = root_h / root_ext_y;

            let geom = parse_sp_geom(&sp_pr, xfrm.ext_x, xfrm.ext_y);
            let Some(geom) = geom else {
                continue;
            };

            // Fill
            let mut fill: Option<ShapeFill> = None;
            let mut has_direct_fill = false;
            let mut has_no_fill = false;
            let fill_resolver = XlsxSchemeResolver { theme_colors };
            for c in sp_pr.children().filter(|n| n.is_element()) {
                match c.tag_name().name() {
                    "solidFill" | "gradFill" | "pattFill" => {
                        has_direct_fill = true;
                        fill = parse_xlsx_drawingml_fill(c, &fill_resolver);
                    }
                    "noFill" => {
                        has_direct_fill = true;
                        has_no_fill = true;
                        fill = None;
                    }
                    _ => {}
                }
            }

            // <xdr:style> drives fallbacks: <a:fillRef> supplies a fill when
            // <xdr:spPr> didn't, and <a:fontRef> supplies the run-default text
            // color (ECMA-376 §20.5.2.30 `<xdr:style>`). Real-world text boxes
            // saved by Excel often leave `<xdr:spPr>` without `<a:solidFill>`
            // and rely on the style's fillRef + fontRef pair (e.g. accent1
            // background + lt1 white text). We resolve scheme colors here
            // against the workbook theme and apply them as fallbacks.
            let style_node = child
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "style");
            let style_fill = style_node
                .as_ref()
                .and_then(|s| {
                    s.children()
                        .find(|n| n.is_element() && n.tag_name().name() == "fillRef")
                })
                .and_then(|n| resolve_xlsx_fill_ref(n, theme_colors, theme_format_scheme));
            let font_ref = style_node.and_then(|s| xml_child(s, "fontRef"));
            let style_text_color = font_ref.and_then(|n| parse_solid_fill(&n, theme_colors));
            // It also names the theme face of runs without `<a:latin>`
            // (§20.1.4.1.17). Excel's own text boxes state only this one; a
            // shape without a style takes the minor face too.
            let style_face = match font_ref.and_then(|n| n.attribute("idx")) {
                Some("major") => theme_fonts.0,
                _ => theme_fonts.1,
            };
            if !has_direct_fill && !has_no_fill {
                fill = style_fill;
            }
            let fill_color = fill.as_ref().and_then(xlsx_fill_fallback_color);

            // CT_ShapeStyle supplies a complete line recipe. CT_LineProperties
            // is a component-wise cascade: local `a:ln@w`, paint, dash, cap,
            // join and ends each override only the corresponding theme value
            // (ECMA-376 §20.1.4.2.19, §20.1.2.2.24). This matters even for
            // XLSX's current solid-stroke wire: a local width must not discard
            // the inherited paint, and a fixed theme color needs no lnRef child.
            let style_line = style_node
                .as_ref()
                .and_then(|style| {
                    style
                        .children()
                        .find(|n| n.is_element() && n.tag_name().name() == "lnRef")
                })
                .and_then(|line_ref| {
                    resolve_xlsx_line_ref(line_ref, theme_colors, theme_format_scheme)
                });
            let local_line = sp_pr
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "ln")
                .map(|line| {
                    ooxml_common::line::parse_line_properties(
                        line,
                        &XlsxSchemeResolver { theme_colors },
                        ooxml_common::color::TintMode::PowerPointLinear,
                    )
                });
            let effective_line = match (local_line, style_line) {
                (Some(local), Some(style)) => Some(local.with_fallback(&style)),
                (Some(local), None) => Some(local),
                (None, style) => style,
            };
            let stroke = effective_line
                .as_ref()
                .map(xlsx_line_wire_properties)
                .unwrap_or_default();

            // Text body (txBox shapes carry visible text inside
            // `<xdr:txBody>`; non-textbox shapes may also have one).
            let mut text = child
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "txBody")
                .and_then(|tb| parse_tx_body(&tb, theme_colors, theme_fonts));
            for run in text
                .iter_mut()
                .flat_map(|t| &mut t.paragraphs)
                .flat_map(|p| &mut p.runs)
            {
                if let ShapeTextRun::Text { font_face, .. } = run {
                    if font_face.is_none() {
                        *font_face = style_face.map(String::from);
                    }
                }
                if let ShapeTextRun::Text { color, .. } | ShapeTextRun::Math { color, .. } = run {
                    if color.is_none() {
                        color.clone_from(&style_text_color);
                    }
                }
            }

            out.push(ShapeInfo {
                z_order: child.range().start as u64,
                is_connector: tag == "cxnSp",
                x: nx,
                y: ny,
                w: nw,
                h: nh,
                rot: root_rect.rotation_degrees,
                flip_h: root_rect.flip_h,
                flip_v: root_rect.flip_v,
                fill_color,
                fill,
                stroke_color: stroke.color,
                stroke_width: stroke.width,
                stroke_fill: stroke.fill,
                stroke_dash_style: stroke.dash_style,
                stroke_custom_dash: stroke.custom_dash,
                stroke_line_cap: stroke.line_cap,
                stroke_line_join: stroke.line_join,
                stroke_miter_limit: stroke.miter_limit,
                stroke_alignment: stroke.alignment,
                stroke_cmpd: stroke.cmpd,
                stroke_head_end: stroke.head_end,
                stroke_tail_end: stroke.tail_end,
                geom,
                text,
            });
        } else if tag == "pic" {
            // `<xdr:pic>` leaf inside a group (ECMA-376 §20.5.2.17). The image
            // binary is resolved via the drawing's .rels file; `rid_urls` maps
            // each r:id to its zip path inside the package.
            let sp_pr = child
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "spPr");
            let Some(sp_pr) = sp_pr else {
                continue;
            };
            let xfrm_node = sp_pr
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "xfrm");
            let Some(xfrm_n) = xfrm_node else {
                continue;
            };
            let Some(xfrm) = parse_xfrm(&xfrm_n) else {
                continue;
            };
            // Resolve `<a:blip>`. The raster fallback rides in `r:embed`; the
            // vector original (Microsoft 2016 svgBlip extension, MS-ODRAWXML) is
            // nested in `<a:blip><a:extLst>`. `rid_urls` maps every media rId
            // (raster *and* svg) to its zip path inside the package.
            let blip = child
                .descendants()
                .find(|n| n.is_element() && n.tag_name().name() == "blip");
            let pic_rid = blip.as_ref().and_then(blip_embed_rid);
            let svg_rid = blip.and_then(svg_blip_rid);

            let svg_image_path = svg_rid.as_deref().and_then(|r| rid_urls.get(r)).cloned();
            let raster_path = pic_rid.as_deref().and_then(|r| rid_urls.get(r)).cloned();

            // `<a:srcRect>` crop, `<a:alphaModFix>` opacity and `<a:duotone>`
            // recolour all live in the leaf's `<xdr:blipFill>` (§20.1.8.55 /
            // §20.1.8.6 / §20.1.8.23).
            let leaf_blip_fill = child
                .descendants()
                .find(|n| n.is_element() && n.tag_name().name() == "blipFill");
            let src_rect = leaf_blip_fill.and_then(parse_src_rect);
            // alphaModFix is part of the ordered effect chain (see the
            // top-level picture path); `alpha` stays empty for parsed leaves.
            let alpha = None;
            let duotone = leaf_blip_fill.and_then(|bf| {
                parse_blip_duotone(
                    bf,
                    &XlsxSchemeResolver { theme_colors },
                    ooxml_common::color::TintMode::PowerPointLinear,
                )
            });
            let mut blip_effects = leaf_blip_fill
                .map(|bf| {
                    parse_blip_effects(
                        bf,
                        &XlsxSchemeResolver { theme_colors },
                        ooxml_common::color::TintMode::PowerPointLinear,
                    )
                })
                .unwrap_or_default();
            ooxml_common::blip::resolve_blip_effect_images(&mut blip_effects, &mut |rid| {
                rid_urls.get(rid).cloned()
            });

            // Prefer the raster as `image_path`; fall back to the SVG when no
            // raster is embedded so an svg-only leaf is never dropped. Drop only
            // when neither resolves. ECMA-376 §20.1.8.13 + MS-ODRAWXML svgBlip.
            let image_path = match (raster_path, svg_image_path.as_ref()) {
                (Some(raster), _) => raster,
                (None, Some(svg)) => svg.clone(),
                (None, None) => continue,
            };
            let mime_type = mime_from_ext(&image_path).to_string();

            let root_rect = transform.apply_rect(DrawingRect {
                x: xfrm.off_x,
                y: xfrm.off_y,
                width: xfrm.ext_x,
                height: xfrm.ext_y,
                rotation_degrees: xfrm.rot,
                flip_h: xfrm.flip_h,
                flip_v: xfrm.flip_v,
            });
            let root_x = root_rect.x;
            let root_y = root_rect.y;
            let root_w = root_rect.width;
            let root_h = root_rect.height;
            if root_ext_x == 0.0 || root_ext_y == 0.0 {
                continue;
            }
            let nx = (root_x - root_off_x) / root_ext_x;
            let ny = (root_y - root_off_y) / root_ext_y;
            let nw = root_w / root_ext_x;
            let nh = root_h / root_ext_y;
            if nw <= 0.0 || nh <= 0.0 {
                continue;
            }

            out.push(ShapeInfo {
                z_order: child.range().start as u64,
                is_connector: false,
                x: nx,
                y: ny,
                w: nw,
                h: nh,
                rot: root_rect.rotation_degrees,
                flip_h: root_rect.flip_h,
                flip_v: root_rect.flip_v,
                fill_color: None,
                fill: None,
                stroke_color: None,
                stroke_width: 0,
                stroke_fill: None,
                stroke_dash_style: None,
                stroke_custom_dash: Vec::new(),
                stroke_line_cap: None,
                stroke_line_join: None,
                stroke_miter_limit: None,
                stroke_alignment: None,
                stroke_cmpd: None,
                stroke_head_end: None,
                stroke_tail_end: None,
                geom: ShapeGeom::Image {
                    image_path,
                    mime_type,
                    svg_image_path,
                    src_rect,
                    alpha,
                    duotone,
                    blip_effects,
                },
                text: None,
            });
        }
        // Ignore `xdr:cxnSp` / text-only elements for this minimal pass.
    }
}

#[cfg(test)]
pub(crate) fn parse_shape_anchors(
    drawing_xml: &str,
    theme_colors: &[String],
    theme_format_scheme: &ThemeFormatScheme,
    theme_fonts: ThemeLatinFonts<'_>,
    rid_urls: &HashMap<String, String>,
) -> Vec<ShapeAnchor> {
    let Ok(doc) = parse_guarded(drawing_xml) else {
        return Vec::new();
    };
    parse_shape_doc_anchors(
        &doc,
        theme_colors,
        theme_format_scheme,
        theme_fonts,
        rid_urls,
    )
}

/// [`parse_shape_anchors`] over an already parsed drawing part.
fn parse_shape_doc_anchors(
    doc: &roxmltree::Document<'_>,
    theme_colors: &[String],
    theme_format_scheme: &ThemeFormatScheme,
    theme_fonts: ThemeLatinFonts<'_>,
    rid_urls: &HashMap<String, String>,
) -> Vec<ShapeAnchor> {
    let mut anchors: Vec<ShapeAnchor> = Vec::new();

    for anchor in doc.descendants() {
        // ECMA-376 §20.5.2: a drawing shape is anchored with `twoCellAnchor`
        // (from+to), `oneCellAnchor` (from + a saved `<ext>` size; Excel's
        // equation text boxes) or `absoluteAnchor` (a position on the sheet +
        // `<ext>`).
        let Some(xml_anchor_tag) = drawing_anchor_tag(anchor) else {
            continue;
        };
        let one_cell = xml_anchor_tag == DrawingAnchorTag::OneCellAnchor;

        // Parse from/to anchor rect (shared between grpSp and stand-alone sp paths)
        let (mut from_col, mut from_col_off, mut from_row, mut from_row_off) =
            (0u32, 0i64, 0u32, 0i64);
        let (mut to_col, mut to_col_off, mut to_row, mut to_row_off) = (0u32, 0i64, 0u32, 0i64);
        // ECMA-376 §20.5.2.33 `twoCellAnchor@editAs` (normative fact). A
        // `oneCellAnchor` (§20.5.2.24) has no `<to>` and no `editAs`. Its size
        // is the anchor-level `<xdr:ext>`, which need not equal the child xfrm
        // ext. The parser keeps its established compatibility value
        // `editAs="oneCell"` for untagged consumers. Tagged consumers size from
        // `anchor_ext_*` (recorded below) and never from the child ext.
        let edit_as = if one_cell {
            Some("oneCell".to_string())
        } else {
            anchor.attribute("editAs").map(|s| s.to_string())
        };
        let native_ext_cx: i64;
        let native_ext_cy: i64;
        let turned_box: bool;
        let mut anchor_ext_cx: Option<i64> = None;
        let mut anchor_ext_cy: Option<i64> = None;
        if xml_anchor_tag == DrawingAnchorTag::AbsoluteAnchor {
            (from_col_off, from_row_off, to_col_off, to_row_off) = absolute_anchor_rect(anchor);
        }
        for c in anchor.children() {
            if !c.is_element() {
                continue;
            }
            // §20.5.2.24 anchor-level `<xdr:ext>` of a oneCellAnchor, recorded
            // raw with no reconciliation against the child xfrm.
            if one_cell && c.tag_name().name() == "ext" && is_xdr_ns(c.tag_name().namespace()) {
                anchor_ext_cx = c.attribute("cx").and_then(|v| v.trim().parse().ok());
                anchor_ext_cy = c.attribute("cy").and_then(|v| v.trim().parse().ok());
                continue;
            }
            if c.tag_name().name() == "from" || c.tag_name().name() == "to" {
                let is_from = c.tag_name().name() == "from";
                let mut col: u32 = 0;
                let mut col_off: i64 = 0;
                let mut row: u32 = 0;
                let mut row_off: i64 = 0;
                for cc in c.children() {
                    match (cc.tag_name().name(), cc.text()) {
                        ("col", Some(t)) => col = parse_xdr_col(t),
                        ("colOff", Some(t)) => col_off = t.trim().parse().unwrap_or(0),
                        ("row", Some(t)) => row = parse_xdr_row(t),
                        ("rowOff", Some(t)) => row_off = t.trim().parse().unwrap_or(0),
                        _ => {}
                    }
                }
                if is_from {
                    from_col = col;
                    from_col_off = col_off;
                    from_row = row;
                    from_row_off = row_off;
                } else {
                    to_col = col;
                    to_col_off = col_off;
                    to_row = row;
                    to_row_off = row_off;
                }
            }
        }

        // Excel wraps a modern shape in an anchor-level `<mc:AlternateContent>`
        // (`<mc:Choice Requires="…">` = the live shape, `<mc:Fallback>` = a
        // legacy fallback). Per ECMA-376 Part 3 §9.3, unwrap the first understood
        // Choice or fall through to the Fallback so the grpSp/sp/pic lookups below
        // see the selected shape. (Equations inside the shape text body are handled
        // separately by `push_math_runs_shape`; this is the shape-level wrapper.)
        let content = selected_anchor_content(anchor);

        // Two top-level layouts ECMA-376 allows under <xdr:twoCellAnchor>:
        //   (a) <xdr:grpSp> wrapping a tree of nested groups + leaves; and
        //   (b) a single <xdr:sp> / <xdr:pic> directly under the anchor
        //       (no grouping wrapper). The grpSp path uses the group's xfrm
        //       to define the anchor's drawing-coord system; the stand-alone
        //       path treats the shape as filling 100 % of the anchor rect.
        let mut shapes: Vec<ShapeInfo> = Vec::new();
        if let Some(grp) = content
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "grpSp")
        {
            // §20.1.2.2.8 — a hidden top-level group elides its whole subtree.
            if xdr_node_hidden(&grp) {
                continue;
            }
            let grp_sp_pr = grp
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "grpSpPr");
            let xfrm = grp_sp_pr
                .and_then(|n| {
                    n.children()
                        .find(|c| c.is_element() && c.tag_name().name() == "xfrm")
                })
                .as_ref()
                .and_then(parse_xfrm);
            let Some(root) = xfrm else {
                continue;
            };
            if !root.has_ch || root.ch_ext_x == 0.0 || root.ch_ext_y == 0.0 {
                continue;
            }

            // Preserve the raw top-level grpSp transform extent. Tagged anchor
            // placement is resolved separately from its markers / anchor ext;
            // untagged legacy models retain the existing native-size policy.
            native_ext_cx = root.ext_x as i64;
            native_ext_cy = root.ext_y as i64;
            turned_box = anchor_holds_turned_box(root.rot, root.flip_h, root.flip_v);

            // Map child coords → root coords through the same shared DrawingML
            // transform contract used by DOCX and PPTX.
            let root_transform = DrawingGroupTransform::from_group(DrawingGroupSpec {
                off_x: root.off_x,
                off_y: root.off_y,
                ext_x: root.ext_x,
                ext_y: root.ext_y,
                child_off_x: root.ch_off_x,
                child_off_y: root.ch_off_y,
                child_ext_x: root.ch_ext_x,
                child_ext_y: root.ch_ext_y,
                rotation_degrees: root.rot,
                flip_h: root.flip_h,
                flip_v: root.flip_v,
            });

            collect_shapes(
                &grp,
                root.off_x,
                root.off_y,
                root.ext_x,
                root.ext_y,
                root_transform,
                theme_colors,
                theme_format_scheme,
                theme_fonts,
                rid_urls,
                &mut shapes,
                DepthGuard::root(),
            );
        } else if let Some(sp) = content.children().find(|n| {
            if !n.is_element() {
                return false;
            }
            let t = n.tag_name().name();
            // A standalone `<xdr:sp>` always renders through the shape path. A
            // `<xdr:pic>` directly under a cell anchor, however, is ALSO a plain
            // image anchor that `parse_drawing_anchors` already emits into
            // `ws.images` — WITH its `<a:srcRect>` crop, svgBlip vector original,
            // and anchor size. Capturing it here too would draw the picture a
            // second time (the sample-27 regression), so it is owned solely by
            // `ws.images`, including a one-cell or absolute picture selected by MCE.
            // Group image leaves remain owned by collect_shapes below.
            t == "sp" || t == "cxnSp"
        }) {
            // §20.1.2.2.8 — a hidden stand-alone shape/pic is not rendered.
            if xdr_node_hidden(&sp) {
                continue;
            }
            // Stand-alone sp/pic: the shape's own xfrm gives its absolute EMU
            // rect, but for our rendering pipeline the anchor's from/to
            // already defines the on-sheet rect, and the leaf occupies it
            // 100 %. Build a synthetic root coord-system whose origin matches
            // the shape's xfrm so collect_shapes normalizes the leaf to (0,0)
            // (1,1).
            let sp_pr = sp
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "spPr");
            let Some(sp_pr_node) = sp_pr else {
                continue;
            };
            let xfrm_node = sp_pr_node
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "xfrm");
            let Some(xfrm_n) = xfrm_node else {
                continue;
            };
            let Some(xfrm) = parse_xfrm(&xfrm_n) else {
                continue;
            };
            // §20.1.7.3 `ext`: cx / cy are ST_PositiveCoordinate, so 0 is
            // valid on either axis. A straight horizontal / vertical line has
            // one zero axis; a shape whose stored transform is all zeros has
            // two. Neither is a missing extent: the cell anchor (§20.5.2.33
            // from/to, §20.5.2.24 ext) gives the frame, and a zero axis spans
            // it, as the leaf spans it on every axis. The renderer's zero-area
            // guard still paints only stroked presets on an anchor with no
            // area. A zero axis beside a negative (invalid) one is dropped,
            // and a negative extent keeps the pre-existing behaviour below.
            let (zero_x, zero_y) = (xfrm.ext_x == 0.0, xfrm.ext_y == 0.0);
            if (zero_x || zero_y) && (xfrm.ext_x < 0.0 || xfrm.ext_y < 0.0) {
                continue;
            }
            native_ext_cx = xfrm.ext_x as i64;
            native_ext_cy = xfrm.ext_y as i64;
            turned_box = anchor_holds_turned_box(xfrm.rot, xfrm.flip_h, xfrm.flip_v);
            // Normalize against the shape's own extent; a zero axis has no
            // extent to divide by, so use a unit one there (only there: a
            // negative extent still normalizes to the full anchor as before).
            collect_shapes(
                &content,
                xfrm.off_x,
                xfrm.off_y,
                if zero_x { 1.0 } else { xfrm.ext_x },
                if zero_y { 1.0 } else { xfrm.ext_y },
                DrawingGroupTransform::IDENTITY,
                theme_colors,
                theme_format_scheme,
                theme_fonts,
                rid_urls,
                &mut shapes,
                DepthGuard::root(),
            );
            // The anchor rect carries the shape's real size, so a zero-extent
            // axis spans the whole anchor on that axis (the line itself).
            for shape in shapes.iter_mut() {
                if zero_x {
                    shape.x = 0.0;
                    shape.w = 1.0;
                }
                if zero_y {
                    shape.y = 0.0;
                    shape.h = 1.0;
                }
            }
        } else {
            continue;
        }

        if shapes.is_empty() {
            continue;
        }

        anchors.push(ShapeAnchor {
            from_col,
            from_col_off,
            from_row,
            from_row_off,
            to_col,
            to_col_off,
            to_row,
            to_row_off,
            edit_as,
            native_ext_cx,
            native_ext_cy,
            anchor_tag: Some(xml_anchor_tag),
            anchor_ext_cx,
            anchor_ext_cy,
            turned_box,
            shapes,
        });
    }
    anchors
}

pub(crate) fn load_sheet_shape_groups(
    archive: &mut crate::XlsxZip,
    drawings: &[ParsedSheetDrawing<'_>],
    theme_colors: &[String],
    theme_format_scheme: &ThemeFormatScheme,
    theme_fonts: ThemeLatinFonts<'_>,
) -> Vec<ShapeAnchor> {
    let mut all: Vec<ShapeAnchor> = Vec::new();
    for drawing in drawings {
        if !drawing.read {
            continue;
        }
        let rid_urls = build_drawing_rid_urls(archive, drawing.path);
        if let Some(doc) = &drawing.doc {
            all.extend(parse_shape_doc_anchors(
                doc,
                theme_colors,
                theme_format_scheme,
                theme_fonts,
                &rid_urls,
            ));
        }
    }
    all
}

#[cfg(test)]
mod style_lnref_tests {
    use super::*;

    const NS: &str = r#"xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;

    /// dk1, lt1, dk2, lt2, accent1 — enough slots for schemeClr accent1 (idx 4).
    fn theme() -> Vec<String> {
        ["#000000", "#FFFFFF", "#222222", "#EEEEEE", "#4472C4"]
            .iter()
            .map(|s| s.to_string())
            .collect()
    }

    fn format_scheme() -> ThemeFormatScheme {
        ThemeFormatScheme::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:themeElements><a:fmtScheme name="s"><a:lnStyleLst>
                <a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
                <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
                <a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
              </a:lnStyleLst></a:fmtScheme></a:themeElements>
            </a:theme>"#,
        )
    }

    fn shape_of(sp_pr_inner: &str, style: &str) -> (Option<String>, i64) {
        let shape = shape_info_with_scheme(sp_pr_inner, style, &format_scheme());
        (shape.stroke_color, shape.stroke_width)
    }

    fn shape_of_with_scheme(
        sp_pr_inner: &str,
        style: &str,
        scheme: &ThemeFormatScheme,
    ) -> (Option<String>, i64) {
        let shape = shape_info_with_scheme(sp_pr_inner, style, scheme);
        (shape.stroke_color, shape.stroke_width)
    }

    fn shape_info_with_scheme(
        sp_pr_inner: &str,
        style: &str,
        scheme: &ThemeFormatScheme,
    ) -> ShapeInfo {
        let xml = format!(
            r#"<xdr:wsDr {NS}><xdr:twoCellAnchor>
              <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
              <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
              <xdr:sp>
                <xdr:nvSpPr><xdr:cNvPr id="2" name="P"/><xdr:cNvSpPr/></xdr:nvSpPr>
                <xdr:spPr>
                  <a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                  <a:prstGeom prst="parallelogram"><a:avLst/></a:prstGeom>
                  {sp_pr_inner}
                </xdr:spPr>
                {style}
              </xdr:sp>
              <xdr:clientData/>
            </xdr:twoCellAnchor></xdr:wsDr>"#
        );
        let mut anchors =
            parse_shape_anchors(&xml, &theme(), scheme, (None, None), &HashMap::new());
        assert_eq!(anchors.len(), 1, "one anchor expected");
        anchors.remove(0).shapes.remove(0)
    }

    /// §20.1.4.2.19 — with no explicit `<a:ln>`, the outline comes from the
    /// theme style matrix: lnRef idx picks the lnStyleLst width, the lnRef's
    /// child scheme colour substitutes phClr.
    #[test]
    fn lnref_supplies_stroke_when_sppr_has_no_ln() {
        let (color, width) = shape_of(
            "",
            r#"<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef></xdr:style>"#,
        );
        assert_eq!(color.as_deref(), Some("#4472C4"));
        assert_eq!(width, 12_700);
    }

    #[test]
    fn lnref_without_color_child_uses_fixed_theme_line_color() {
        let scheme = ThemeFormatScheme::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:themeElements><a:fmtScheme name="s"><a:lnStyleLst>
                <a:ln w="25400" cap="rnd" cmpd="dbl">
                  <a:solidFill><a:srgbClr val="112233"/></a:solidFill>
                  <a:prstDash val="dash"/><a:round/>
                  <a:tailEnd type="triangle"/>
                </a:ln>
              </a:lnStyleLst></a:fmtScheme></a:themeElements>
            </a:theme>"#,
        );
        let (color, width) =
            shape_of_with_scheme("", r#"<xdr:style><a:lnRef idx="1"/></xdr:style>"#, &scheme);
        assert_eq!(color.as_deref(), Some("#112233"));
        assert_eq!(width, 25_400);
    }

    #[test]
    fn local_width_overrides_theme_without_discarding_its_paint() {
        let (color, width) = shape_of(
            r#"<a:ln w="28575"/>"#,
            r#"<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef></xdr:style>"#,
        );
        assert_eq!(color.as_deref(), Some("#4472C4"));
        assert_eq!(width, 28_575);
    }

    #[test]
    fn complete_line_properties_map_to_the_additive_shape_wire() {
        let xml = r#"<a:ln xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          w="25400" cap="rnd" cmpd="dbl" algn="in">
          <a:gradFill><a:gsLst>
            <a:gs pos="0"><a:srgbClr val="112233"/></a:gs>
            <a:gs pos="100000"><a:srgbClr val="AABBCC"/></a:gs>
          </a:gsLst><a:lin ang="5400000"/></a:gradFill>
          <a:custDash><a:ds d="125000" sp="75000"/></a:custDash>
          <a:miter lim="800000"/>
          <a:headEnd type="triangle" w="lg" len="sm"/>
        </a:ln>"#;
        let document = roxmltree::Document::parse(xml).unwrap();
        let line = ooxml_common::line::parse_line_properties(
            document.root_element(),
            &XlsxSchemeResolver {
                theme_colors: &theme(),
            },
            ooxml_common::color::TintMode::PowerPointLinear,
        );
        let wire = xlsx_line_wire_properties(&line);

        assert_eq!(wire.color.as_deref(), Some("#AABBCC"));
        assert_eq!(wire.width, 25_400);
        assert!(matches!(wire.fill, Some(ShapeStrokeFill::Gradient { .. })));
        assert_eq!(wire.custom_dash.len(), 1);
        assert_eq!(wire.line_cap.as_deref(), Some("round"));
        assert_eq!(wire.line_join.as_deref(), Some("miter"));
        assert_eq!(wire.miter_limit, Some(8.0));
        assert_eq!(wire.alignment.as_deref(), Some("in"));
        assert_eq!(wire.cmpd.as_deref(), Some("dbl"));
        assert_eq!(
            wire.head_end.as_ref().map(|end| end.r#type.as_str()),
            Some("triangle")
        );
    }

    /// An explicit `<a:ln><a:noFill/>` is a hard "no outline" and must beat
    /// the theme lnRef fallback.
    #[test]
    fn explicit_nofill_ln_beats_lnref() {
        let (color, width) = shape_of(
            r#"<a:ln><a:noFill/></a:ln>"#,
            r#"<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef></xdr:style>"#,
        );
        assert!(color.is_none());
        assert_eq!(width, 0);
    }

    /// An explicit `<a:ln>` with its own fill/width wins over lnRef.
    #[test]
    fn explicit_ln_beats_lnref() {
        let (color, width) = shape_of(
            r#"<a:ln w="28575"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln>"#,
            r#"<xdr:style><a:lnRef idx="3"><a:schemeClr val="accent1"/></a:lnRef></xdr:style>"#,
        );
        assert_eq!(color.as_deref(), Some("#00FF00"));
        assert_eq!(width, 28_575);
    }

    /// A missing style-matrix entry is not an authored line recipe. It remains
    /// distinct from the CT_LineProperties defaults of a selected entry.
    #[test]
    fn lnref_out_of_range_does_not_fabricate_a_line() {
        let (color, width) = shape_of(
            "",
            r#"<xdr:style><a:lnRef idx="9"><a:schemeClr val="accent1"/></a:lnRef></xdr:style>"#,
        );
        assert_eq!(color, None);
        assert_eq!(width, 0);
    }

    /// §20.1.4.2.19 + ST_StyleMatrixColumnIndex (§20.1.10.57): the style-matrix
    /// lists (`lnStyleLst` etc.) are 1-based, so `<a:lnRef idx="0">` references
    /// NO entry — it is the well-known DrawingML encoding for "no line". Excel /
    /// PowerPoint write exactly this when the user sets the shape outline to
    /// "No Line" (e.g. an inserted equation text box in sample-28, which carries
    /// `<a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef>`). The child
    /// colour is only the phClr substitution that WOULD apply if a line style
    /// were selected; with idx=0 no style is selected, so no outline is drawn.
    /// Must yield no stroke — matching pptx's `line_style.rs` (idx==0 → None). Before
    /// the fix xlsx read the colour and drew a spurious 0.75 pt black border.
    #[test]
    fn lnref_idx_zero_is_no_line() {
        let (color, width) = shape_of(
            "",
            r#"<xdr:style><a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef></xdr:style>"#,
        );
        assert!(color.is_none(), "lnRef idx=0 → no outline");
        assert_eq!(width, 0);
    }

    #[test]
    fn direct_gradient_fill_preserves_shared_geometry() {
        let shape = shape_info_with_scheme(
            r#"<a:gradFill flip="y" rotWithShape="0"><a:gsLst>
                 <a:gs pos="0"><a:srgbClr val="112233"/></a:gs>
                 <a:gs pos="100000"><a:srgbClr val="AABBCC"/></a:gs>
               </a:gsLst><a:path path="circle"><a:fillToRect l="25000"/></a:path>
               <a:tileRect t="50000"/></a:gradFill>"#,
            "",
            &format_scheme(),
        );

        let Some(ShapeFill::Gradient {
            path,
            fill_to_rect,
            tile_rect,
            flip,
            rot_with_shape,
            ..
        }) = shape.fill
        else {
            panic!("expected gradient fill");
        };
        assert_eq!(path.as_deref(), Some("circle"));
        assert_eq!(fill_to_rect.as_ref().map(|rect| rect.l), Some(0.25));
        assert_eq!(tile_rect.as_ref().map(|rect| rect.t), Some(0.5));
        assert_eq!(flip.as_deref(), Some("y"));
        assert_eq!(rot_with_shape, Some(false));
    }

    #[test]
    fn fillref_resolves_pattern_recipe_instead_of_flattening_reference_color() {
        let scheme = ThemeFormatScheme::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:themeElements><a:fmtScheme name="s"><a:fillStyleLst>
                <a:pattFill prst="diagCross">
                  <a:fgClr><a:schemeClr val="phClr"/></a:fgClr>
                  <a:bgClr><a:srgbClr val="F0E0D0"/></a:bgClr>
                </a:pattFill>
              </a:fillStyleLst></a:fmtScheme></a:themeElements>
            </a:theme>"#,
        );
        let shape = shape_info_with_scheme(
            "",
            r#"<xdr:style><a:fillRef idx="1"><a:srgbClr val="102030"/></a:fillRef></xdr:style>"#,
            &scheme,
        );

        assert!(matches!(
            shape.fill,
            Some(ShapeFill::Pattern { fg, bg, preset })
                if fg == "102030" && bg == "F0E0D0" && preset == "diagCross"
        ));
    }

    /// A standalone `<xdr:pic>` directly under a `twoCellAnchor` or
    /// `oneCellAnchor` is a plain image anchor owned by `ws.images`
    /// (parse_drawing_anchors, WITH its `<a:srcRect>` crop).
    /// `parse_shape_anchors` must NOT also capture it — otherwise the renderer
    /// draws the picture twice (the sample-27 double-draw regression).
    #[test]
    fn standalone_pic_is_not_a_shape_anchor() {
        for (open, close) in [
            (
                r#"<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
              <xdr:to><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"#,
                "</xdr:twoCellAnchor>",
            ),
            (
                r#"<xdr:oneCellAnchor><xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
              <xdr:ext cx="2905125" cy="2181225"/>"#,
                "</xdr:oneCellAnchor>",
            ),
        ] {
            let xml = format!(
                r#"<xdr:wsDr {NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{open}
              <xdr:pic>
                <xdr:nvPicPr><xdr:cNvPr id="2" name="P"/><xdr:cNvPicPr/></xdr:nvPicPr>
                <xdr:blipFill><a:blip r:embed="rId1"/><a:srcRect l="32560" r="3829"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
                <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2905125" cy="2181225"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
              </xdr:pic>
              <xdr:clientData/>
            {close}</xdr:wsDr>"#
            );
            let mut rids = HashMap::new();
            rids.insert("rId1".to_string(), "xl/media/image1.png".to_string());
            let anchors = parse_shape_anchors(
                &xml,
                &theme(),
                &ThemeFormatScheme::default(),
                (None, None),
                &rids,
            );
            assert!(
                anchors.is_empty(),
                "a cell-anchor pic belongs to ws.images, not ws.shape_groups: {anchors:?}"
            );
        }
    }

    /// A standalone `<xdr:sp>` under the same anchor IS a shape anchor — only the
    /// `pic` is deduped, never a real shape.
    #[test]
    fn standalone_sp_is_still_a_shape_anchor() {
        let (color, _width) = shape_of(
            r#"<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>"#,
            "",
        );
        assert_eq!(color.as_deref(), Some("#FF0000"), "sp still captured");
    }

    /// §20.1.4.1.17: runs without `<a:latin>` take the theme face that
    /// `<a:fontRef>` names; without a style, the minor one.
    #[test]
    fn a_run_without_a_face_takes_the_theme_face_of_the_shape_style() {
        let face_of = |style: &str, latin: &str| {
            let xml = format!(
                r#"<xdr:wsDr {NS}><xdr:oneCellAnchor>
                  <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                  <xdr:ext cx="914400" cy="457200"/>
                  <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr>
                    <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
                    {style}
                    <xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr>{latin}</a:rPr><a:t>x</a:t></a:r></a:p></xdr:txBody>
                  </xdr:sp><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>"#
            );
            let fonts = (Some("Cambria"), Some("Calibri"));
            let scheme = ThemeFormatScheme::default();
            let anchors = parse_shape_anchors(&xml, &theme(), &scheme, fonts, &HashMap::new());
            let text = anchors[0].shapes[0].text.as_ref().expect("text");
            match &text.paragraphs[0].runs[0] {
                ShapeTextRun::Text { font_face, .. } => font_face.clone(),
                _ => panic!("expected a text run"),
            }
        };
        let style = |idx: &str| format!(r#"<xdr:style><a:fontRef idx="{idx}"/></xdr:style>"#);
        assert_eq!(face_of(&style("minor"), "").as_deref(), Some("Calibri"));
        assert_eq!(face_of(&style("major"), "").as_deref(), Some("Cambria"));
        assert_eq!(face_of("", "").as_deref(), Some("Calibri"));
        let own = r#"<a:latin typeface="Arial"/>"#;
        assert_eq!(face_of(&style("minor"), own).as_deref(), Some("Arial"));
        // The theme aliases name a face too, whatever the style says.
        let alias = r#"<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/>"#;
        assert_eq!(face_of(&style("major"), alias).as_deref(), Some("Calibri"));
        let alias = r#"<a:latin typeface="+mj-lt"/>"#;
        assert_eq!(face_of(&style("minor"), alias).as_deref(), Some("Cambria"));
        let empty = r#"<a:latin typeface=""/>"#;
        assert_eq!(face_of(&style("major"), empty).as_deref(), Some("Cambria"));
    }

    /// ECMA-376 §20.5.2.24: a true `oneCellAnchor` records its anchor-level
    /// `<xdr:ext>` separately from the shape's raw `<a:xfrm><a:ext>`.
    #[test]
    fn onecellanchor_records_anchor_ext_separately_from_child_ext() {
        let xml = format!(
            r#"<xdr:wsDr {NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:oneCellAnchor>
              <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
              <xdr:ext cx="1828800" cy="685800"/>
              <xdr:sp>
                <xdr:nvSpPr><xdr:cNvPr id="2" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr>
                <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
              </xdr:sp>
              <xdr:clientData/>
            </xdr:oneCellAnchor></xdr:wsDr>"#
        );
        let anchors = parse_shape_anchors(
            &xml,
            &theme(),
            &ThemeFormatScheme::default(),
            (None, None),
            &HashMap::new(),
        );
        assert_eq!(anchors.len(), 1);
        let a = &anchors[0];
        assert_eq!(a.anchor_tag, Some(DrawingAnchorTag::OneCellAnchor));
        assert_eq!(
            (a.anchor_ext_cx, a.anchor_ext_cy),
            (Some(1828800), Some(685800))
        );
        // Raw child extent is unchanged, not rewritten to the anchor ext.
        assert_eq!((a.native_ext_cx, a.native_ext_cy), (914400, 457200));
        let json = serde_json::to_string(a).unwrap();
        assert!(json.contains("\"anchorTag\":\"oneCellAnchor\""), "{json}");
        assert!(json.contains("\"anchorExtCx\":1828800"), "{json}");
        assert!(json.contains("\"anchorExtCy\":685800"), "{json}");
    }

    /// ECMA-376 §20.5.2.1: an `absoluteAnchor` shape stands at `xdr:pos` on the
    /// sheet with the `xdr:ext` size, whatever its own xfrm says.
    #[test]
    fn absoluteanchor_shape_and_group_stand_at_pos_with_ext() {
        let sp = |id: u32| {
            format!(
                r#"<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="{id}" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr>
                <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>"#
            )
        };
        let absolute = |content: &str| {
            format!(
                r#"<xdr:absoluteAnchor><xdr:pos x="1000" y="-2000"/><xdr:ext cx="30000" cy="40000"/>{content}<xdr:clientData/></xdr:absoluteAnchor>"#
            )
        };
        let group = format!(
            r#"<xdr:grpSp><xdr:nvGrpSpPr/><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="457200"/></a:xfrm></xdr:grpSpPr>{}</xdr:grpSp>"#,
            sp(3)
        );
        let xml = format!(
            r#"<xdr:wsDr {NS}>{}{}</xdr:wsDr>"#,
            absolute(&sp(2)),
            absolute(&group)
        );
        let anchors = parse_shape_anchors(
            &xml,
            &theme(),
            &ThemeFormatScheme::default(),
            (None, None),
            &HashMap::new(),
        );
        assert_eq!(anchors.len(), 2);
        for a in &anchors {
            assert_eq!(a.anchor_tag, Some(DrawingAnchorTag::AbsoluteAnchor));
            assert_eq!(
                (a.from_col, a.from_col_off, a.from_row, a.from_row_off),
                (0, 1000, 0, -2000)
            );
            assert_eq!(
                (a.to_col, a.to_col_off, a.to_row, a.to_row_off),
                (0, 31000, 0, 38000)
            );
            assert_eq!((a.shapes[0].w, a.shapes[0].h), (1.0, 1.0));
        }
        let json = serde_json::to_string(&anchors[0]).unwrap();
        assert!(json.contains("\"anchorTag\":\"absoluteAnchor\""), "{json}");
    }

    /// The turn of the anchored object itself decides, not that of a child.
    #[test]
    fn a_quarter_turned_object_marks_its_anchor() {
        let sp = |xfrm: &str| {
            format!(
                r#"<xdr:sp><xdr:nvSpPr/><xdr:spPr><a:xfrm {xfrm}><a:off x="0" y="0"/><a:ext cx="100" cy="300"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>"#
            )
        };
        let group = |xfrm: &str, child: &str| {
            format!(
                r#"<xdr:grpSp><xdr:nvGrpSpPr/><xdr:grpSpPr><a:xfrm {xfrm}><a:off x="0" y="0"/><a:ext cx="100" cy="300"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="300"/></a:xfrm></xdr:grpSpPr>{}</xdr:grpSp>"#,
                sp(child)
            )
        };
        let quarter = r#"rot="5400000""#;
        for (content, turned) in [
            (sp(""), false),
            (sp(quarter), true),
            (sp(r#"rot="2700000" flipH="1""#), false),
            (group(quarter, ""), true),
            (group("", quarter), false),
        ] {
            let xml = format!(
                r#"<xdr:wsDr {NS}><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="300" cy="100"/>{content}<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#
            );
            let anchors = parse_shape_anchors(
                &xml,
                &theme(),
                &ThemeFormatScheme::default(),
                (None, None),
                &HashMap::new(),
            );
            assert_eq!(anchors[0].turned_box, turned, "{content}");
            let json = serde_json::to_string(&anchors[0]).unwrap();
            assert_eq!(json.contains("\"__turnedBox\":true"), turned, "{json}");
        }
    }

    /// A twoCellAnchor `sp` is tagged from the actual XML element, carries no
    /// anchor-level ext, and keeps its raw xfrm ext. (The twoCellAnchor `pic`
    /// dedupe is covered by `standalone_twocellanchor_pic_is_not_a_shape_anchor`.)
    #[test]
    fn twocellanchor_sp_is_tagged_without_anchor_ext() {
        let xml = format!(
            r#"<xdr:wsDr {NS}><xdr:twoCellAnchor editAs="oneCell">
              <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
              <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
              <xdr:sp>
                <xdr:nvSpPr><xdr:cNvPr id="3" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr>
                <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
              </xdr:sp>
              <xdr:clientData/>
            </xdr:twoCellAnchor></xdr:wsDr>"#
        );
        let anchors = parse_shape_anchors(
            &xml,
            &theme(),
            &ThemeFormatScheme::default(),
            (None, None),
            &HashMap::new(),
        );
        assert_eq!(anchors.len(), 1);
        let a = &anchors[0];
        assert_eq!(a.anchor_tag, Some(DrawingAnchorTag::TwoCellAnchor));
        assert_eq!(a.edit_as.as_deref(), Some("oneCell"));
        assert_eq!((a.anchor_ext_cx, a.anchor_ext_cy), (None, None));
        assert_eq!((a.native_ext_cx, a.native_ext_cy), (952500, 476250));
        let json = serde_json::to_string(a).unwrap();
        assert!(json.contains("\"anchorTag\":\"twoCellAnchor\""), "{json}");
        assert!(!json.contains("anchorExtCx"), "{json}");
    }
}

/// §20.1.2.2.8 — an `<xdr:cNvPr hidden="1">` drawing object is not rendered.
/// Covers shapes (parse_shape_anchors), grouped shapes (collect_shapes) and
/// pictures (parse_drawing_anchors).
#[cfg(test)]
mod hidden_tests {
    use super::*;

    const NS: &str = r#"xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;

    fn theme() -> Vec<String> {
        ["#000000", "#FFFFFF", "#222222", "#EEEEEE", "#4472C4"]
            .iter()
            .map(|s| s.to_string())
            .collect()
    }

    fn sp_anchor(hidden_attr: &str) -> String {
        format!(
            r#"<xdr:wsDr {NS}><xdr:twoCellAnchor>
              <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
              <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
              <xdr:sp>
                <xdr:nvSpPr><xdr:cNvPr id="2" name="P"{hidden}/><xdr:cNvSpPr/></xdr:nvSpPr>
                <xdr:spPr>
                  <a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  <a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>
                </xdr:spPr>
              </xdr:sp>
              <xdr:clientData/>
            </xdr:twoCellAnchor></xdr:wsDr>"#,
            NS = NS,
            hidden = hidden_attr,
        )
    }

    #[test]
    fn hidden_standalone_shape_is_not_emitted() {
        for attr in [r#" hidden="1""#, r#" hidden="true""#] {
            let anchors = parse_shape_anchors(
                &sp_anchor(attr),
                &theme(),
                &ThemeFormatScheme::default(),
                (None, None),
                &HashMap::new(),
            );
            assert!(anchors.is_empty(), "hidden sp emitted (attr={attr})");
        }
    }

    #[test]
    fn visible_standalone_shape_is_emitted() {
        for attr in ["", r#" hidden="0""#, r#" hidden="false""#] {
            let anchors = parse_shape_anchors(
                &sp_anchor(attr),
                &theme(),
                &ThemeFormatScheme::default(),
                (None, None),
                &HashMap::new(),
            );
            assert_eq!(anchors.len(), 1, "visible sp dropped (attr={attr})");
        }
    }

    // ── MCE AlternateContent selection (ECMA-376 Part 3 §9.3) ───────────────

    /// A `<xdr:sp>` with the given solid `fill` colour — used to tell which MCE
    /// branch the shape-unwrap site selected.
    fn filled_sp(fill: &str) -> String {
        format!(
            r#"<xdr:sp>
                 <xdr:nvSpPr><xdr:cNvPr id="2" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr>
                 <xdr:spPr>
                   <a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                   <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                   <a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>
                 </xdr:spPr>
               </xdr:sp>"#
        )
    }

    /// A `<xdr:twoCellAnchor>` whose `<mc:AlternateContent>` Choice (behind
    /// `requires`) carries a red-filled shape and whose Fallback carries a
    /// blue-filled one. The fill colour of the emitted shape reveals the branch.
    fn alt_content_shape_anchor(requires: &str) -> String {
        format!(
            r#"<xdr:wsDr {NS}
                 xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                 xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
                 xmlns:unk="http://example.com/an/extension/we/do/not/understand">
              <xdr:twoCellAnchor>
                <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                <mc:AlternateContent>
                  <mc:Choice Requires="{requires}">{choice}</mc:Choice>
                  <mc:Fallback>{fallback}</mc:Fallback>
                </mc:AlternateContent>
                <xdr:clientData/>
              </xdr:twoCellAnchor></xdr:wsDr>"#,
            NS = NS,
            requires = requires,
            choice = filled_sp("FF0000"),
            fallback = filled_sp("0000FF"),
        )
    }

    /// ECMA-376 Part 3 §9.3(1) — the anchor-level shape wrapper: a Choice whose
    /// `Requires` names an un-understood namespace must not be selected even
    /// though its shape would render; the `<mc:Fallback>` shape is drawn instead.
    /// The old code always unwrapped to the Choice.
    #[test]
    fn mce_shape_unhandled_choice_selects_fallback() {
        let anchors = parse_shape_anchors(
            &alt_content_shape_anchor("unk"),
            &theme(),
            &ThemeFormatScheme::default(),
            (None, None),
            &HashMap::new(),
        );
        assert_eq!(anchors.len(), 1, "one anchor");
        assert_eq!(anchors[0].shapes.len(), 1, "one shape");
        assert_eq!(
            anchors[0].shapes[0].fill_color.as_deref(),
            Some("#0000FF"),
            "un-understood Choice must yield the Fallback (blue) shape, not the Choice (red)"
        );
    }

    /// §9.3(1) — `a14` (drawing 2010) IS understood; the real
    /// `<mc:Choice Requires="a14">` that Excel wraps ordinary shapes in
    /// (sample-1 / sample-28) is selected, the Fallback dropped. Guards those
    /// slides against a regression.
    #[test]
    fn mce_shape_understood_a14_choice_selected() {
        let anchors = parse_shape_anchors(
            &alt_content_shape_anchor("a14"),
            &theme(),
            &ThemeFormatScheme::default(),
            (None, None),
            &HashMap::new(),
        );
        assert_eq!(anchors.len(), 1, "one anchor");
        assert_eq!(anchors[0].shapes.len(), 1, "one shape");
        assert_eq!(
            anchors[0].shapes[0].fill_color.as_deref(),
            Some("#FF0000"),
            "understood a14 Choice must be selected (red), Fallback dropped"
        );
    }

    #[test]
    fn hidden_group_elides_children() {
        // A visible group with one hidden and one visible child leaf emits only
        // the visible child. A fully hidden group emits nothing.
        let group = |grp_hidden: &str, child_hidden: &str| {
            format!(
                r#"<xdr:wsDr {NS}><xdr:twoCellAnchor>
                  <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                  <xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
                  <xdr:grpSp>
                    <xdr:nvGrpSpPr><xdr:cNvPr id="2" name="G"{grp_hidden}/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
                    <xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="1828800"/>
                      <a:chOff x="0" y="0"/><a:chExt cx="1828800" cy="1828800"/></a:xfrm></xdr:grpSpPr>
                    <xdr:sp>
                      <xdr:nvSpPr><xdr:cNvPr id="3" name="C1"{child_hidden}/><xdr:cNvSpPr/></xdr:nvSpPr>
                      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>
                        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                        <a:ln w="6350"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln></xdr:spPr></xdr:sp>
                    <xdr:sp>
                      <xdr:nvSpPr><xdr:cNvPr id="4" name="C2"/><xdr:cNvSpPr/></xdr:nvSpPr>
                      <xdr:spPr><a:xfrm><a:off x="457200" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>
                        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                        <a:ln w="6350"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></xdr:spPr></xdr:sp>
                  </xdr:grpSp>
                  <xdr:clientData/>
                </xdr:twoCellAnchor></xdr:wsDr>"#,
                NS = NS,
                grp_hidden = grp_hidden,
                child_hidden = child_hidden,
            )
        };

        // Visible group, one hidden child → only the visible child leaf remains.
        let a = parse_shape_anchors(
            &group("", r#" hidden="1""#),
            &theme(),
            &ThemeFormatScheme::default(),
            (None, None),
            &HashMap::new(),
        );
        assert_eq!(a.len(), 1);
        assert_eq!(a[0].shapes.len(), 1, "hidden child leaked");

        // Hidden group → no anchor at all.
        let b = parse_shape_anchors(
            &group(r#" hidden="1""#, ""),
            &theme(),
            &ThemeFormatScheme::default(),
            (None, None),
            &HashMap::new(),
        );
        assert!(b.is_empty(), "hidden group leaked");
    }

    // ── Group-shape recursion depth guard (RB2) ────────────────────────────

    /// A twoCellAnchor holding `<xdr:grpSp>` nested `levels` deep, with one leaf
    /// `<xdr:sp>` at the bottom. Each `<xdr:grpSp>` is a real `collect_shapes`
    /// recursion.
    fn nested_group_anchor(levels: usize) -> String {
        let leaf = concat!(
            r#"<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="99" name="Leaf"/><xdr:cNvSpPr/></xdr:nvSpPr>"#,
            r#"<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>"#,
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
            r#"<a:ln w="6350"><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:ln></xdr:spPr></xdr:sp>"#,
        );
        let open = concat!(
            r#"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>"#,
            r#"<xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="1828800"/>"#,
            r#"<a:chOff x="0" y="0"/><a:chExt cx="1828800" cy="1828800"/></a:xfrm></xdr:grpSpPr>"#,
        );
        let mut inner = leaf.to_string();
        for _ in 0..levels {
            inner = format!("{open}{inner}</xdr:grpSp>");
        }
        format!(
            r#"<xdr:wsDr {NS}><xdr:twoCellAnchor>
              <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
              <xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
              {inner}
              <xdr:clientData/>
            </xdr:twoCellAnchor></xdr:wsDr>"#,
            NS = NS,
        )
    }

    fn anchors_deep(levels: usize) -> Vec<ShapeAnchor> {
        // Exercise the recursive drawing-group walker with native stack headroom;
        // trusted fixtures bypass the separate production XML depth policy.
        std::thread::Builder::new()
            .stack_size(256 * 1024 * 1024)
            .spawn(move || {
                parse_shape_anchors(
                    &nested_group_anchor(levels),
                    &theme(),
                    &ThemeFormatScheme::default(),
                    (None, None),
                    &HashMap::new(),
                )
            })
            .unwrap()
            .join()
            .unwrap()
    }

    #[test]
    fn group_depth_crossing_is_a_typed_resource_failure() {
        std::thread::Builder::new()
            .stack_size(32 * 1024 * 1024)
            .spawn(|| {
                let governor = ooxml_common::resource::ResourceGovernor::from_wasm(
                    ooxml_common::resource::OoxmlFormat::Xlsx,
                    None,
                    None,
                    None,
                );
                let _scope = governor.scope("group-depth-test");
                let _provisional = parse_shape_anchors(
                    &nested_group_anchor(66),
                    &theme(),
                    &ThemeFormatScheme::default(),
                    (None, None),
                    &HashMap::new(),
                );
                let error = governor
                    .first_error()
                    .expect("group depth must fail closed");
                assert!(error.starts_with("OOXML_RESOURCE_LIMIT:"), "{error}");
                assert!(error.contains("\"limit\":64"), "{error}");
            })
            .unwrap()
            .join()
            .unwrap();
    }

    #[test]
    fn deeply_nested_groups_do_not_trap() {
        // ~2 000 nested groups is ~30× the depth limit; pre-guard this recurses
        // 2 000 frames and traps on the WASM stack. The guard caps the descent so
        // parsing RETURNS instead of aborting. A group deeper than the limit drops
        // its subtree (the single leaf below it does not survive) — the assertion
        // is that we reach here with a bounded result and no trap.
        let anchors = anchors_deep(2_000);
        let leaves: usize = anchors.iter().map(|a| a.shapes.len()).sum();
        assert!(leaves <= 1, "guard should bound the collected leaves");
    }

    #[test]
    fn shallow_nested_groups_keep_their_leaf() {
        // A modest nest (well under the limit) parses in full: the leaf survives.
        let anchors = anchors_deep(10);
        assert_eq!(anchors.len(), 1, "expected the one anchor");
        assert_eq!(
            anchors[0].shapes.len(),
            1,
            "leaf under a shallow group nest must survive"
        );
    }

    // Extreme XML depth is rejected before retaining a DOM or entering the
    // recursive OOXML walker. Streaming validation fits the default test stack.
    #[test]
    fn deeply_nested_drawing_xml_is_rejected_not_trapped() {
        let mut xml = format!(r#"<xdr:wsDr {NS}>"#, NS = NS);
        // Approximately twenty times the production XML depth ceiling.
        for _ in 0..5_000 {
            xml.push_str("<xdr:grpSp>");
        }
        for _ in 0..5_000 {
            xml.push_str("</xdr:grpSp>");
        }
        xml.push_str("</xdr:wsDr>");

        // Must return (not trap); the rejected part yields no anchors.
        let anchors = parse_shape_anchors(
            &xml,
            &theme(),
            &ThemeFormatScheme::default(),
            (None, None),
            &HashMap::new(),
        );
        assert!(
            anchors.is_empty(),
            "an over-deep drawing XML must be rejected, yielding no anchors"
        );
    }
}

#[cfg(test)]
mod geom_tests {
    use super::*;

    const NS: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;

    fn geom_of(sp_pr_xml: &str) -> ShapeGeom {
        let doc = roxmltree::Document::parse(sp_pr_xml).unwrap();
        parse_sp_geom(&doc.root_element(), 100.0, 100.0).expect("sp_pr has geometry")
    }

    #[test]
    fn custom_geometry_resolves_guides_and_preserves_quadratic_bezier() {
        let geom = geom_of(&format!(
            r#"<a:spPr {NS}><a:custGeom>
          <a:gdLst><a:gd name="half" fmla="*/ w 1 2"/></a:gdLst>
          <a:pathLst><a:path>
            <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
            <a:quadBezTo><a:pt x="half" y="b"/><a:pt x="r" y="0"/></a:quadBezTo>
          </a:path></a:pathLst>
        </a:custGeom></a:spPr>"#
        ));
        let ShapeGeom::Custom { paths } = geom else {
            panic!("expected custom geometry")
        };
        assert_eq!(paths[0].w, 100.0);
        assert_eq!(paths[0].h, 100.0);
        assert!(matches!(
            paths[0].commands[1],
            PathCmd::QuadBezTo { x1, y1, x2, y2 }
                if (x1 - 50.0).abs() < 1e-9 && (y1 - 100.0).abs() < 1e-9
                    && (x2 - 100.0).abs() < 1e-9 && y2.abs() < 1e-9
        ));

        let xml = format!(
            r#"<a:spPr {NS}><a:custGeom><a:pathLst><a:path w="100" h="100">
          <a:moveTo><a:pt x="0" y="ss"/></a:moveTo>
          <a:lnTo><a:pt x="0" y="h"/></a:lnTo>
        </a:path></a:pathLst></a:custGeom></a:spPr>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let Some(ShapeGeom::Custom { paths }) = parse_sp_geom(&doc.root_element(), 0.0, 100.0)
        else {
            panic!("expected zero-axis custom geometry");
        };
        assert!(matches!(
            paths[0].commands[0],
            PathCmd::MoveTo { x: 0.0, y: 0.0 }
        ));
        assert!(matches!(
            paths[0].commands[1],
            PathCmd::LineTo { x: 0.0, y: 100.0 }
        ));
    }

    /// `<a:gd name="adj" fmla="val X"/>` is read into the first adjust slot.
    #[test]
    fn preset_reads_single_named_adj() {
        let geom = geom_of(&format!(
            r#"<a:spPr {NS}><a:prstGeom prst="parallelogram">
                 <a:avLst><a:gd name="adj" fmla="val 41667"/></a:avLst>
               </a:prstGeom></a:spPr>"#
        ));
        match geom {
            ShapeGeom::Preset { name, adj } => {
                assert_eq!(name, "parallelogram");
                assert_eq!(adj, vec![Some(41667.0)]);
            }
            other => panic!("expected Preset, got {other:?}"),
        }
    }
}

#[cfg(test)]
mod custom_path_arc_tests {
    use super::*;

    const NS: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;

    /// ECMA-376 §20.1.9.15: `a:path@fill` and `@stroke` are carried per path;
    /// the defaults (`norm`, stroked) are omitted from the wire model.
    #[test]
    fn custom_paths_carry_fill_mode_and_stroke_flag() {
        let xml = format!(
            r#"<a:custGeom {NS}><a:pathLst>
                 <a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo></a:path>
                 <a:path w="10" h="10" fill="none"><a:moveTo><a:pt x="0" y="0"/></a:moveTo></a:path>
                 <a:path w="10" h="10" fill="darkenLess" stroke="0"><a:moveTo><a:pt x="0" y="0"/></a:moveTo></a:path>
               </a:pathLst></a:custGeom>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let json: Vec<_> = parse_custom_paths(doc.root_element(), 10.0, 10.0)
            .iter()
            .map(|path| {
                let value = serde_json::to_value(path).unwrap();
                (value.get("fill").cloned(), value.get("stroke").cloned())
            })
            .collect();
        assert_eq!(
            json,
            vec![
                (None, None),
                (Some(serde_json::json!("none")), None),
                (
                    Some(serde_json::json!("darkenLess")),
                    Some(serde_json::json!(false))
                ),
            ]
        );
    }

    /// `PathCmd`'s enum-level `rename_all = "camelCase"` (tag = "op") renames
    /// only the variant tags, not the fields. Without a per-variant
    /// `rename_all`, `ArcTo { st_ang, sw_ang }` serialized as snake_case keys
    /// `st_ang`/`sw_ang`, which the TS renderer never reads — it reads
    /// `cmd.stAng`/`cmd.swAng` (`render/shape-path.ts`), so the values came back
    /// `undefined` → `NaN` and the arc failed to draw. Same root cause as the
    /// pptx fix in PR #489. This guards the JSON keys the renderer relies on.
    #[test]
    fn arc_to_serializes_angle_fields_as_camelcase() {
        // Non-degenerate arc (wR/hR > 0) — the renderer's degenerate-arc guard
        // (`if (rx <= 0 || ry <= 0) break;`) short-circuits before the angles
        // are read, so only non-degenerate arcs surface the missing keys.
        let xml = format!(
            r#"<a:custGeom {NS}><a:pathLst><a:path w="100" h="100">
                 <a:moveTo><a:pt x="0" y="50"/></a:moveTo>
                 <a:arcTo wR="50" hR="50" stAng="0" swAng="5400000"/>
               </a:path></a:pathLst></a:custGeom>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let path = parse_custom_paths(doc.root_element(), 100.0, 100.0)
            .into_iter()
            .next()
            .expect("custom geometry contains one path");

        // The parser keeps angles as raw 60000ths of a degree (the xlsx
        // convention — the TS renderer divides by 60000). swAng = 5_400_000 =
        // 90°. wR/hR stay in path-coord units.
        let arc = path
            .commands
            .iter()
            .find(|c| matches!(c, PathCmd::ArcTo { .. }))
            .expect("path contains an arcTo command");
        match arc {
            PathCmd::ArcTo {
                wr,
                hr,
                st_ang,
                sw_ang,
            } => {
                assert_eq!(*wr, 50.0);
                assert_eq!(*hr, 50.0);
                assert_eq!(*st_ang, 0.0);
                assert_eq!(
                    *sw_ang, 5_400_000.0,
                    "raw 60000ths preserved (renderer divides by 60000)"
                );
            }
            other => panic!("expected ArcTo, got {other:?}"),
        }

        let value = serde_json::to_value(arc).expect("arcTo serializes");
        let obj = value
            .as_object()
            .expect("arcTo serializes to a JSON object");

        // Tag key is "op" (not "cmd"), variant tag is camelCase "arcTo".
        assert_eq!(
            obj.get("op").and_then(|v| v.as_str()),
            Some("arcTo"),
            "variant tag serializes under key \"op\" as camelCase \"arcTo\""
        );

        // The angle fields must be camelCase — the TS renderer reads
        // cmd.stAng / cmd.swAng. snake_case keys here regress the bug.
        assert!(
            obj.contains_key("stAng"),
            "stAng must be camelCase, got keys: {:?}",
            obj.keys().collect::<Vec<_>>()
        );
        assert!(
            obj.contains_key("swAng"),
            "swAng must be camelCase, got keys: {:?}",
            obj.keys().collect::<Vec<_>>()
        );
        assert!(
            !obj.contains_key("st_ang") && !obj.contains_key("sw_ang"),
            "snake_case angle keys must not appear (regresses the NaN bug)"
        );
        assert_eq!(obj.get("swAng").and_then(|v| v.as_f64()), Some(5_400_000.0));
    }
}

#[cfg(test)]
mod group_transform_contract_tests {
    use super::*;

    #[test]
    fn quarter_turned_leaf_uses_shared_non_uniform_group_mapping() {
        let xml = r#"<xdr:grpSp xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                                  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <xdr:sp>
            <xdr:spPr>
              <a:xfrm rot="5400000">
                <a:off x="0" y="50800"/>
                <a:ext cx="127000" cy="25400"/>
              </a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </xdr:spPr>
          </xdr:sp>
        </xdr:grpSp>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut shapes = Vec::new();
        collect_shapes(
            &doc.root_element(),
            0.0,
            0.0,
            127_000.0,
            254_000.0,
            DrawingGroupTransform::from_group(DrawingGroupSpec {
                off_x: 0.0,
                off_y: 0.0,
                ext_x: 127_000.0,
                ext_y: 254_000.0,
                child_off_x: 0.0,
                child_off_y: 0.0,
                child_ext_x: 127_000.0,
                child_ext_y: 127_000.0,
                rotation_degrees: 0.0,
                flip_h: false,
                flip_v: false,
            }),
            &[],
            &ThemeFormatScheme::default(),
            (None, None),
            &HashMap::new(),
            &mut shapes,
            DepthGuard::root(),
        );

        assert_eq!(shapes.len(), 1);
        let shape = &shapes[0];
        assert!((shape.x + 0.5).abs() < 1e-9);
        assert!((shape.y - 0.45).abs() < 1e-9);
        assert!((shape.w - 2.0).abs() < 1e-9);
        assert!((shape.h - 0.1).abs() < 1e-9);
        assert_eq!(shape.rot, 90.0);
    }

    #[test]
    fn xfrm_preserves_group_rotation_and_flip_for_shared_mapping() {
        let doc = roxmltree::Document::parse(
            r#"<a:xfrm xmlns:a="urn:a" rot="5400000" flipH="1">
                 <a:off x="0" y="0"/><a:ext cx="200" cy="100"/>
                 <a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/>
               </a:xfrm>"#,
        )
        .unwrap();
        let group = parse_xfrm(&doc.root_element()).unwrap();
        let transform = DrawingGroupTransform::from_group(DrawingGroupSpec {
            off_x: group.off_x,
            off_y: group.off_y,
            ext_x: group.ext_x,
            ext_y: group.ext_y,
            child_off_x: group.ch_off_x,
            child_off_y: group.ch_off_y,
            child_ext_x: group.ch_ext_x,
            child_ext_y: group.ch_ext_y,
            rotation_degrees: group.rot,
            flip_h: group.flip_h,
            flip_v: group.flip_v,
        });
        let mapped = transform.apply_rect(DrawingRect {
            x: 10.0,
            y: 20.0,
            width: 20.0,
            height: 10.0,
            rotation_degrees: 15.0,
            flip_h: false,
            flip_v: true,
        });

        assert!((mapped.x - 105.0).abs() < 1e-9);
        assert!((mapped.y - 105.0).abs() < 1e-9);
        assert!((mapped.width - 40.0).abs() < 1e-9);
        assert!((mapped.height - 10.0).abs() < 1e-9);
        assert!((mapped.rotation_degrees - 75.0).abs() < 1e-9);
        assert!(mapped.flip_h);
        assert!(mapped.flip_v);
    }
}

/// ECMA-376 Part 1 §20.5.2.13 `<xdr:cxnSp>`: a connector is drawn like a
/// shape, with its geometry from `<xdr:spPr>` (§20.5.2.30) and optional
/// `<a:headEnd>` / `<a:tailEnd>` line ends (§20.1.8.38 / §20.1.8.57) on its
/// `<a:ln>`. A stand-alone line keeps a zero `<a:ext>` axis (§20.1.7.3).
#[cfg(test)]
mod connector_tests {
    use super::*;

    const NS: &str = r#"xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;

    fn connector(ext: &str, flip: &str, ln: &str) -> String {
        format!(
            r#"<xdr:wsDr {NS}><xdr:twoCellAnchor>
              <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
              <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
              <xdr:cxnSp macro="">
                <xdr:nvCxnSpPr><xdr:cNvPr id="3" name="C"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
                <xdr:spPr>
                  <a:xfrm{flip}><a:off x="0" y="0"/><a:ext {ext}/></a:xfrm>
                  <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
                  {ln}
                </xdr:spPr>
              </xdr:cxnSp>
              <xdr:clientData/>
            </xdr:twoCellAnchor></xdr:wsDr>"#
        )
    }

    fn parse(xml: &str) -> Vec<ShapeAnchor> {
        parse_shape_anchors(
            xml,
            &[],
            &ThemeFormatScheme::default(),
            (None, None),
            &HashMap::new(),
        )
    }

    /// A stand-alone `<xdr:sp>` with preset `prst` and extent `ext`.
    fn shape(prst: &str, ext: &str) -> String {
        format!(
            r#"<xdr:wsDr {NS}><xdr:twoCellAnchor>
              <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
              <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
              <xdr:sp macro="" textlink="">
                <xdr:nvSpPr><xdr:cNvPr id="2" name="S"/><xdr:cNvSpPr/></xdr:nvSpPr>
                <xdr:spPr>
                  <a:xfrm><a:off x="100" y="200"/><a:ext {ext}/></a:xfrm>
                  <a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>
                  <a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>
                </xdr:spPr>
              </xdr:sp>
              <xdr:clientData/>
            </xdr:twoCellAnchor></xdr:wsDr>"#
        )
    }

    fn frame(anchors: &[ShapeAnchor]) -> (f64, f64, f64, f64) {
        let s = &anchors[0].shapes[0];
        (s.x, s.y, s.w, s.h)
    }

    #[test]
    fn standalone_sp_line_with_one_zero_axis_spans_its_anchor() {
        // §20.1.7.3: cx / cy are ST_PositiveCoordinate, so a flat line is
        // valid for an `xdr:sp` as much as for an `xdr:cxnSp`.
        assert_eq!(
            frame(&parse(&shape("line", r#"cx="914400" cy="0""#))),
            (0.0, 0.0, 1.0, 1.0)
        );
        assert_eq!(
            frame(&parse(&shape("line", r#"cx="0" cy="914400""#))),
            (0.0, 0.0, 1.0, 1.0)
        );
    }

    #[test]
    fn standalone_sp_with_an_all_zero_transform_spans_its_anchor() {
        // An all-zero stored `<a:xfrm>` (valid per §20.1.7.3) leaves the frame
        // to the two-cell anchor (§20.5.2.33), as for a picture.
        let anchors = parse(&shape("rect", r#"cx="0" cy="0""#));
        assert_eq!(frame(&anchors), (0.0, 0.0, 1.0, 1.0));
        assert_eq!((anchors[0].from_col, anchors[0].to_col), (1, 4));
    }

    #[test]
    fn shape_with_a_zero_axis_beside_a_negative_one_is_dropped() {
        for ext in [r#"cx="-914400" cy="0""#, r#"cx="0" cy="-914400""#] {
            assert!(parse(&shape("line", ext)).is_empty(), "{ext}");
        }
    }

    #[test]
    fn negative_extent_still_fills_its_anchor() {
        // Out-of-schema negative extents keep normalizing to the whole anchor
        // (only a zero axis gets the unit replacement extent).
        for ext in [
            r#"cx="-914400" cy="190500""#,
            r#"cx="914400" cy="-190500""#,
            r#"cx="-914400" cy="-190500""#,
        ] {
            let (x, y, w, h) = frame(&parse(&shape("rect", ext)));
            assert_eq!((x.abs(), y.abs(), w, h), (0.0, 0.0, 1.0, 1.0), "{ext}");
        }
    }

    #[test]
    fn standalone_connector_keeps_geometry_stroke_and_line_ends() {
        let xml = connector(
            r#"cx="2743200" cy="0""#,
            r#" flipH="1""#,
            r#"<a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:tailEnd type="triangle"/></a:ln>"#,
        );
        let anchors = parse(&xml);
        assert_eq!(anchors.len(), 1, "cxnSp dropped");
        let shape = &anchors[0].shapes[0];
        assert!(shape.is_connector);
        assert!(
            matches!(&shape.geom, ShapeGeom::Preset { name, .. } if name == "straightConnector1")
        );
        assert_eq!(shape.stroke_color.as_deref(), Some("#FF0000"));
        assert!(shape.flip_h);
        assert!(shape.stroke_tail_end.is_some() && shape.stroke_head_end.is_none());
        // Zero-height connector: the line spans the anchor on its flat axis.
        assert_eq!((shape.x, shape.w, shape.y, shape.h), (0.0, 1.0, 0.0, 1.0));
    }

    #[test]
    fn connector_hidden_is_dropped_and_zero_extent_spans_its_anchor() {
        // An all-zero transform spans the anchor (here a flat row-1 span).
        let none = connector(r#"cx="0" cy="0""#, "", "");
        assert_eq!(frame(&parse(&none)), (0.0, 0.0, 1.0, 1.0));
        let hidden = connector(r#"cx="914400" cy="0""#, "", "")
            .replace(r#"name="C""#, r#"name="C" hidden="1""#);
        assert!(parse(&hidden).is_empty());
    }

    #[test]
    fn connector_inside_a_group_is_emitted() {
        let xml = format!(
            r#"<xdr:wsDr {NS}><xdr:twoCellAnchor>
              <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
              <xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
              <xdr:grpSp>
                <xdr:nvGrpSpPr><xdr:cNvPr id="2" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
                <xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/>
                  <a:chOff x="0" y="0"/><a:chExt cx="1000000" cy="1000000"/></a:xfrm></xdr:grpSpPr>
                <xdr:cxnSp macro="">
                  <xdr:nvCxnSpPr><xdr:cNvPr id="3" name="C"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>
                  <xdr:spPr><a:xfrm><a:off x="250000" y="500000"/><a:ext cx="500000" cy="0"/></a:xfrm>
                    <a:prstGeom prst="line"><a:avLst/></a:prstGeom>
                    <a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln></xdr:spPr>
                </xdr:cxnSp>
              </xdr:grpSp>
              <xdr:clientData/>
            </xdr:twoCellAnchor></xdr:wsDr>"#
        );
        let anchors = parse(&xml);
        let shape = &anchors[0].shapes[0];
        assert_eq!((shape.x, shape.y, shape.w, shape.h), (0.25, 0.5, 0.5, 0.0));
    }
}
