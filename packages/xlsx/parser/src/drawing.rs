use crate::drawing_style::XlsxSchemeResolver;
use crate::types::*;
use crate::{parse_rels_map, read_zip_string, resolve_zip_path};
// Shared DrawingML blip helpers (ECMA-376 §20.1.8.13 + Microsoft 2016 SVG
// extension, MS-ODRAWXML). `mime_from_ext` is the single source of truth for
// `.svg ⇒ image/svg+xml`; `svg_blip_rid` resolves the vector original nested in
// a blip's `<a:extLst>`. Replaces xlsx's former local `mime_from_ext` (a strict
// subset that lacked the `svg` arm and so dropped SVG parts).
use ooxml_common::blip::{
    blip_embed_rid, mime_from_ext, parse_blip_duotone, parse_blip_effects, parse_src_rect,
    svg_blip_rid,
};
use ooxml_common::depth::parse_guarded;
use ooxml_common::drawing::anchor_holds_turned_box;
use ooxml_common::ns::{is_a_ns, is_xdr_ns};
use ooxml_common::retained_package::FormatPackage;
use ooxml_common::xml_node::attr_flag;
use std::collections::HashMap;
// `Cursor` is only used to build in-memory archives in this module's tests; the
// production archive type is `crate::XlsxZip`.
#[cfg(test)]
use std::io::Cursor;

pub(crate) fn parse_xdr_col(value: &str) -> u32 {
    parse_xdr_index(value)
}

pub(crate) fn parse_xdr_row(value: &str) -> u32 {
    parse_xdr_index(value)
}

/// ST_ColID / ST_RowID are non-negative `xsd:int` values. They are not bounded
/// by the worksheet grid in the DrawingML schema, so preserve every conforming
/// off-grid marker as an acquisition fact. Geometry code performs O(log k)
/// culling without materializing intervening cells. Invalid lexical/range
/// values retain the parser's established zero fallback.
fn parse_xdr_index(value: &str) -> u32 {
    value
        .trim()
        .parse::<i32>()
        .ok()
        .filter(|value| *value >= 0)
        .map(|value| value as u32)
        .unwrap_or(0)
}

/// ECMA-376 Part 3 §9.3 "given application configuration" for the xlsx parser:
/// the Microsoft chartEx extension (the 2014 payload namespace and supported
/// MCE capability namespaces), the 2010 drawing extensions (a14 — wraps
/// ordinary shapes/charts and OMML `a14:m` equations), and the 2009/9
/// spreadsheet extensions (x14 — slicers and the OLE `objectPr` image preview).
/// All have real render paths here.
pub(crate) fn xlsx_understands_ns(ns: &str) -> bool {
    matches!(
        ns,
        "http://schemas.microsoft.com/office/drawing/2014/chartex"
            | "http://schemas.microsoft.com/office/drawing/2010/main"
            | "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    ) || ooxml_common::chart::is_chartex_capability_namespace(ns)
}

/// True when an `<xdr:sp>` / `<xdr:pic>` / `<xdr:grpSp>` (or `<xdr:cxnSp>`)
/// node's own `<xdr:cNvPr hidden="1">` marks it hidden (ECMA-376 §20.1.2.2.8
/// `CT_NonVisualDrawingProps@hidden`, `xsd:boolean`, default `false`). Only the
/// node's direct non-visual-properties wrapper is inspected, never a
/// descendant, so a group's own props are not confused with a nested shape's.
/// A hidden drawing object is not rendered — skipped at parse time.
pub(crate) fn xdr_node_hidden(node: &roxmltree::Node) -> bool {
    for wrapper in &[
        "nvSpPr",
        "nvPicPr",
        "nvGrpSpPr",
        "nvCxnSpPr",
        "nvGraphicFramePr",
    ] {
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

fn resolve_drawing_media_path(
    drawing_rels: &HashMap<String, String>,
    drawing_path: &str,
    archive: &mut crate::XlsxZip,
    rid: &str,
) -> Option<String> {
    let target = drawing_rels.get(rid)?;
    let media_path = resolve_zip_path(drawing_path, target);
    // Confirm the entry resolves before emitting its path. `index_for_name`
    // reads only the central directory and does not inflate the media payload.
    archive.index_for_name(&media_path)?;
    Some(media_path)
}

/// The kind of a DrawingML anchor element (ECMA-376 §20.5.2), or `None` for
/// any other node.
pub(crate) fn drawing_anchor_tag(node: roxmltree::Node<'_, '_>) -> Option<DrawingAnchorTag> {
    let tag = match node.tag_name().name() {
        "twoCellAnchor" => DrawingAnchorTag::TwoCellAnchor,
        "oneCellAnchor" => DrawingAnchorTag::OneCellAnchor,
        "absoluteAnchor" => DrawingAnchorTag::AbsoluteAnchor,
        _ => return None,
    };
    is_xdr_ns(node.tag_name().namespace()).then_some(tag)
}

/// The rectangle of an `<xdr:absoluteAnchor>` (ECMA-376 §20.5.2.1: `<xdr:pos>`
/// §20.5.2.26 and `<xdr:ext>`) as `(x, y, right, bottom)` EMU from the sheet's
/// top-left corner. The anchor models store it as offsets of both markers from
/// cell A1, whose corner no column or row change moves. A missing or
/// unparsable attribute is 0.
pub(crate) fn absolute_anchor_rect(anchor: roxmltree::Node<'_, '_>) -> (i64, i64, i64, i64) {
    let read = |element: &str, attribute: &str| -> i64 {
        anchor
            .children()
            .find(|n| n.tag_name().name() == element && is_xdr_ns(n.tag_name().namespace()))
            .and_then(|n| n.attribute(attribute))
            .and_then(|v| v.trim().parse().ok())
            .unwrap_or(0)
    };
    let (x, y) = (read("pos", "x"), read("pos", "y"));
    let (cx, cy) = (read("ext", "cx"), read("ext", "cy"));
    (x, y, x.saturating_add(cx), y.saturating_add(cy))
}

// ECMA-376 Part 3 §§9.3–9.4: the selected branch replaces its wrapper.
// Both picture and shape acquisition must use the same namespace capability policy.
pub(crate) fn selected_anchor_content<'a, 'input>(
    anchor: roxmltree::Node<'a, 'input>,
) -> roxmltree::Node<'a, 'input> {
    anchor
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "AlternateContent")
        .and_then(|ac| ooxml_common::mce::select_alternate_content(ac, &xlsx_understands_ns))
        .unwrap_or(anchor)
}

/// Parse `twoCellAnchor`, `oneCellAnchor` and `absoluteAnchor` pictures from a drawing
/// XML and resolve embedded pictures into data URLs. `drawing_path` is the OPC
/// source part.
#[cfg(test)]
pub(crate) fn parse_drawing_anchors(
    drawing_xml: &str,
    drawing_rels: &HashMap<String, String>,
    drawing_path: &str,
    archive: &mut crate::XlsxZip,
    // Positional clrScheme palette, for resolving a picture's `<a:duotone>`
    // effect colours (§20.1.8.23).
    theme_colors: &[String],
) -> Vec<ImageAnchor> {
    let Ok(doc) = parse_guarded(drawing_xml) else {
        return Vec::new();
    };
    parse_drawing_doc_anchors(&doc, drawing_rels, drawing_path, archive, theme_colors)
}

/// [`parse_drawing_anchors`] over an already parsed drawing part.
fn parse_drawing_doc_anchors(
    doc: &roxmltree::Document<'_>,
    drawing_rels: &HashMap<String, String>,
    drawing_path: &str,
    archive: &mut crate::XlsxZip,
    theme_colors: &[String],
) -> Vec<ImageAnchor> {
    let mut anchors: Vec<ImageAnchor> = Vec::new();

    for anchor in doc.descendants() {
        // ECMA-376 §20.5.2: a picture is anchored with `twoCellAnchor`
        // (from+to), `oneCellAnchor` (from + an anchor-level `<xdr:ext>` size)
        // or `absoluteAnchor` (a position on the sheet + `<xdr:ext>`).
        let Some(tag) = drawing_anchor_tag(anchor) else {
            continue;
        };
        let one_cell = tag == DrawingAnchorTag::OneCellAnchor;
        let (mut from_col, mut from_col_off, mut from_row, mut from_row_off) =
            (0u32, 0i64, 0u32, 0i64);
        let (mut to_col, mut to_col_off, mut to_row, mut to_row_off) = (0u32, 0i64, 0u32, 0i64);
        let mut anchor_ext_cx: Option<i64> = None;
        let mut anchor_ext_cy: Option<i64> = None;
        let mut pic_rid: Option<String> = None;
        // Microsoft 2016 SVG extension (MS-ODRAWXML): the blip's vector original,
        // nested in `<a:blip><a:extLst>`. The raster `r:embed` (pic_rid) is only a
        // fallback for SVG-incapable clients.
        let mut svg_rid: Option<String> = None;
        let mut native_ext_cx: i64 = 0;
        let mut native_ext_cy: i64 = 0;
        let mut rotation = None;
        let mut flip_h = None;
        let mut flip_v = None;
        // ECMA-376 §20.1.8.55 `<a:srcRect>` source-image crop (None ⇒ uncropped).
        let mut src_rect: Option<SrcRect> = None;
        // ECMA-376 §20.1.8.6 `<a:alphaModFix>` opacity (None ⇒ opaque) and
        // §20.1.8.23 `<a:duotone>` recolour (None ⇒ no effect).
        // Parsed pictures leave `alpha` empty: alphaModFix lives in the
        // ordered `blip_effects` chain and is baked there exactly once.
        let alpha: Option<f64> = None;
        let mut duotone: Option<Duotone> = None;
        let mut blip_effects = Vec::new();
        // ECMA-376 §20.5.2.33 `twoCellAnchor@editAs` (normative fact): "twoCell"
        // (default), "oneCell", "absolute". It governs how later band edits
        // move/resize the picture (§20.5.3.2). The initial display rect of a
        // tagged twoCellAnchor is from/to (renderer resolver policy). A
        // `oneCellAnchor` (§20.5.2.24) has no `to` and no `editAs`; like shapes,
        // it keeps the compatibility value `editAs="oneCell"` for untagged
        // consumers, while tagged consumers size from `anchor_ext_*`.
        let edit_as = if one_cell {
            Some("oneCell".to_string())
        } else {
            anchor.attribute("editAs").map(|s| s.to_string())
        };

        // One-cell and absolute pictures have one owner even after MCE branch
        // substitution. Anchor markers/ext stay on the original anchor; selected
        // pic content needs no child xfrm. Two-cell MCE handling is unchanged here.
        let content = if tag == DrawingAnchorTag::TwoCellAnchor {
            anchor
        } else {
            selected_anchor_content(anchor)
        };
        if tag == DrawingAnchorTag::AbsoluteAnchor {
            (from_col_off, from_row_off, to_col_off, to_row_off) = absolute_anchor_rect(anchor);
        }
        for child in anchor
            .children()
            .chain(content.children().filter(|_| content != anchor))
        {
            if !child.is_element() {
                continue;
            }
            match child.tag_name().name() {
                // §20.5.2.24 anchor-level `<xdr:ext>` of a oneCellAnchor, recorded
                // raw with no reconciliation against the picture's xfrm.
                "ext" if one_cell && is_xdr_ns(child.tag_name().namespace()) => {
                    anchor_ext_cx = child.attribute("cx").and_then(|v| v.trim().parse().ok());
                    anchor_ext_cy = child.attribute("cy").and_then(|v| v.trim().parse().ok());
                }
                "from" | "to" => {
                    let is_from = child.tag_name().name() == "from";
                    let mut col: u32 = 0;
                    let mut col_off: i64 = 0;
                    let mut row: u32 = 0;
                    let mut row_off: i64 = 0;
                    for c in child.children() {
                        match (c.tag_name().name(), c.text()) {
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
                "pic" => {
                    // §20.1.2.2.8 — a `<xdr:cNvPr hidden="1">` picture is not
                    // rendered. Skip the whole anchor (a cell anchor holds a
                    // single drawing object).
                    if xdr_node_hidden(&child) {
                        continue;
                    }
                    // <xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic>
                    let blip_fill = child.children().find(|n| {
                        n.tag_name().name() == "blipFill" && is_xdr_ns(n.tag_name().namespace())
                    });
                    if let Some(bf) = blip_fill {
                        let blip = bf.children().find(|n| {
                            n.tag_name().name() == "blip" && is_a_ns(n.tag_name().namespace())
                        });
                        if let Some(b) = blip {
                            // Raster fallback (`<a:blip r:embed>`); tolerate the
                            // literal `r:embed` form via the shared helper.
                            pic_rid = blip_embed_rid(&b);
                            // Vector original (`<asvg:svgBlip r:embed>` inside the
                            // blip's `<a:extLst>`), matched by namespace-local name.
                            svg_rid = svg_blip_rid(b);
                        }
                        // `<a:srcRect>` is a sibling of `<a:blip>` inside blipFill.
                        src_rect = parse_src_rect(bf);
                        // Ordered CT_Blip effects (§20.1.8.13), shared with
                        // DOCX/PPTX: alphaModFix (§20.1.8.6) at its authored
                        // position and each duotone (§20.1.8.23) with its own
                        // palette. A lone duotone keeps the legacy `duotone`
                        // fast path (the shared parser then returns no list).
                        // Colours resolve through the sheet's theme palette.
                        duotone = parse_blip_duotone(
                            bf,
                            &XlsxSchemeResolver { theme_colors },
                            ooxml_common::color::TintMode::PowerPointLinear,
                        );
                        blip_effects = parse_blip_effects(
                            bf,
                            &XlsxSchemeResolver { theme_colors },
                            ooxml_common::color::TintMode::PowerPointLinear,
                        );
                    }
                    // <xdr:pic><xdr:spPr><a:xfrm><a:ext cx cy>: the picture's raw
                    // child transform extent, recorded unchanged. Sizing from it
                    // is untagged-model compatibility policy only.
                    if let Some(sp_pr) = child.children().find(|n| {
                        n.tag_name().name() == "spPr" && is_xdr_ns(n.tag_name().namespace())
                    }) {
                        if let Some(xfrm_n) = sp_pr.children().find(|n| {
                            n.tag_name().name() == "xfrm" && is_a_ns(n.tag_name().namespace())
                        }) {
                            // CT_Transform2D permits xfrm without an ext. The
                            // anchor still supplies the destination bounds, so
                            // preserve its independent transform attributes.
                            rotation = xfrm_n
                                .attribute("rot")
                                .and_then(|value| value.parse::<i32>().ok())
                                .filter(|value| *value != 0)
                                .map(|value| value as f64 / 60000.0);
                            flip_h = (attr_flag(&xfrm_n, "flipH") == Some(true)).then_some(true);
                            flip_v = (attr_flag(&xfrm_n, "flipV") == Some(true)).then_some(true);
                            if let Some(xfrm) = parse_xfrm(&xfrm_n) {
                                native_ext_cx = xfrm.ext_x as i64;
                                native_ext_cy = xfrm.ext_y as i64;
                            }
                        }
                    }
                }
                _ => {}
            }
        }

        // Vector original first (so an svg-only picture is never dropped); raster
        // fallback second. Verify each selected target exists without inflating
        // it; the renderer fetches the bytes lazily via `extract_image`.
        let svg_image_path = svg_rid
            .as_deref()
            .and_then(|rid| resolve_drawing_media_path(drawing_rels, drawing_path, archive, rid));
        let raster_path = pic_rid
            .as_deref()
            .and_then(|rid| resolve_drawing_media_path(drawing_rels, drawing_path, archive, rid));

        // A picture needs at least one drawable source. Prefer the raster as
        // `image_path` (Excel's compatibility fallback); when no raster is
        // embedded, fall back to the SVG itself so the element is always
        // drawable. Drop only when neither resolves. ECMA-376 §20.1.8.13 +
        // MS-ODRAWXML svgBlip.
        let image_path = match (raster_path, svg_image_path.as_ref()) {
            (Some(raster), _) => raster,
            (None, Some(svg)) => svg.clone(),
            (None, None) => continue,
        };
        let mime_type = mime_from_ext(&image_path).to_string();
        // Nested CT_Blip image fills (fillOverlay/fill) carry relationship ids;
        // resolve them against this drawing part, never send an id as a path.
        ooxml_common::blip::resolve_blip_effect_images(&mut blip_effects, &mut |rid| {
            resolve_drawing_media_path(drawing_rels, drawing_path, archive, rid)
        });

        anchors.push(ImageAnchor {
            z_order: anchor
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "pic")
                .map(|n| n.range().start as u64)
                .unwrap_or(anchor.range().start as u64),
            from_col,
            from_col_off,
            from_row,
            from_row_off,
            to_col,
            to_col_off,
            to_row,
            to_row_off,
            edit_as,
            // Normative fact: the XML element this picture was anchored with.
            anchor_tag: Some(tag),
            anchor_ext_cx,
            anchor_ext_cy,
            turned_box: anchor_holds_turned_box(
                rotation.unwrap_or(0.0),
                flip_h.is_some(),
                flip_v.is_some(),
            ),
            native_ext_cx,
            native_ext_cy,
            rotation,
            flip_h,
            flip_v,
            image_path,
            mime_type,
            svg_image_path,
            src_rect,
            alpha,
            duotone,
            blip_effects,
        });
    }
    anchors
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

#[derive(Clone, Copy)]
pub(crate) struct Xfrm {
    pub(crate) off_x: f64,
    pub(crate) off_y: f64,
    pub(crate) ext_x: f64,
    pub(crate) ext_y: f64,
    pub(crate) ch_off_x: f64,
    pub(crate) ch_off_y: f64,
    pub(crate) ch_ext_x: f64,
    pub(crate) ch_ext_y: f64,
    pub(crate) has_ch: bool,
    pub(crate) rot: f64,
    pub(crate) flip_h: bool,
    pub(crate) flip_v: bool,
}

pub(crate) fn parse_xfrm(xfrm_node: &roxmltree::Node) -> Option<Xfrm> {
    let mut off = (0.0_f64, 0.0_f64);
    let mut ext = (0.0_f64, 0.0_f64);
    let mut ch_off = (0.0_f64, 0.0_f64);
    let mut ch_ext = (0.0_f64, 0.0_f64);
    let mut has_ext = false;
    let mut has_ch = false;
    for c in xfrm_node.children() {
        match c.tag_name().name() {
            "off" => {
                off.0 = c.attribute("x").and_then(|s| s.parse().ok()).unwrap_or(0.0);
                off.1 = c.attribute("y").and_then(|s| s.parse().ok()).unwrap_or(0.0);
            }
            "ext" => {
                ext.0 = c
                    .attribute("cx")
                    .and_then(|s| s.parse().ok())
                    .unwrap_or(0.0);
                ext.1 = c
                    .attribute("cy")
                    .and_then(|s| s.parse().ok())
                    .unwrap_or(0.0);
                has_ext = true;
            }
            "chOff" => {
                ch_off.0 = c.attribute("x").and_then(|s| s.parse().ok()).unwrap_or(0.0);
                ch_off.1 = c.attribute("y").and_then(|s| s.parse().ok()).unwrap_or(0.0);
                has_ch = true;
            }
            "chExt" => {
                ch_ext.0 = c
                    .attribute("cx")
                    .and_then(|s| s.parse().ok())
                    .unwrap_or(0.0);
                ch_ext.1 = c
                    .attribute("cy")
                    .and_then(|s| s.parse().ok())
                    .unwrap_or(0.0);
                has_ch = true;
            }
            _ => {}
        }
    }
    if !has_ext {
        return None;
    }
    Some(Xfrm {
        off_x: off.0,
        off_y: off.1,
        ext_x: ext.0,
        ext_y: ext.1,
        ch_off_x: ch_off.0,
        ch_off_y: ch_off.1,
        ch_ext_x: if ch_ext.0 == 0.0 { ext.0 } else { ch_ext.0 },
        ch_ext_y: if ch_ext.1 == 0.0 { ext.1 } else { ch_ext.1 },
        has_ch,
        rot: xfrm_node
            .attribute("rot")
            .and_then(|value| value.parse::<f64>().ok())
            .unwrap_or(0.0)
            / 60000.0,
        flip_h: attr_flag(xfrm_node, "flipH") == Some(true),
        flip_v: attr_flag(xfrm_node, "flipV") == Some(true),
    })
}

/// Build a `HashMap<rId, zip-path>` for every image (png/jpg/…) target in
/// a drawing's `.rels` file. Used by `collect_shapes` to resolve `<xdr:pic>`
/// leaves inside a group. Mirrors the logic in `parse_drawing_anchors`; the
/// renderer fetches each referenced image's bytes lazily via `extract_image`,
/// so this maps to zip paths rather than inlining base64.
pub(crate) fn build_drawing_rid_urls(
    archive: &mut crate::XlsxZip,
    drawing_path: &str,
) -> HashMap<String, String> {
    let Some((drawing_dir, drawing_file)) = drawing_path.rsplit_once('/') else {
        return HashMap::new();
    };
    let rels_path = format!("{}/_rels/{}.rels", drawing_dir, drawing_file);
    let rels = read_zip_string(archive, &rels_path)
        .ok()
        .map(|xml| parse_rels_map(&xml))
        .unwrap_or_default();

    let mut result: HashMap<String, String> = HashMap::new();
    for (rid, target) in rels {
        let lower = target.to_lowercase();
        // `.svg` is included so the Microsoft svgBlip extension's vector original
        // is collected (it was previously excluded, dropping svg-only pictures).
        if !(lower.ends_with(".png")
            || lower.ends_with(".jpg")
            || lower.ends_with(".jpeg")
            || lower.ends_with(".gif")
            || lower.ends_with(".bmp")
            || lower.ends_with(".webp")
            || lower.ends_with(".svg"))
        {
            continue;
        }
        let media_path = resolve_zip_path(drawing_path, &target);
        // Only emit the path when the entry actually resolves (preserves the
        // previous behavior of dropping rIds whose bytes are missing).
        // `index_for_name` checks the central directory only — no inflate, unlike
        // the former `read_zip_bytes` which decompressed the entry to discard it.
        if archive.index_for_name(&media_path).is_some() {
            result.insert(rid, media_path);
        }
    }
    result
}

/// Given a sheet path (e.g. "worksheets/sheet1.xml"), locate and parse
/// its drawing(s), and return all image anchors found.
pub(crate) fn load_sheet_images(
    archive: &mut crate::XlsxZip,
    drawings: &[ParsedSheetDrawing<'_>],
    // Positional clrScheme palette, for resolving a picture's `<a:duotone>`
    // effect colours (§20.1.8.23) via the shared DrawingML colour grammar.
    theme_colors: &[String],
) -> Vec<ImageAnchor> {
    let mut all_anchors: Vec<ImageAnchor> = Vec::new();
    for drawing in drawings {
        if !drawing.read {
            continue;
        }
        // Drawing rels:  xl/drawings/_rels/drawing1.xml.rels
        let Some((drawing_dir, drawing_file)) = drawing.path.rsplit_once('/') else {
            continue;
        };
        let drawing_rels_path = format!("{}/_rels/{}.rels", drawing_dir, drawing_file);
        let drawing_rels = read_zip_string(archive, &drawing_rels_path)
            .ok()
            .map(|xml| parse_rels_map(&xml))
            .unwrap_or_default();

        if let Some(doc) = &drawing.doc {
            let mut anchors =
                parse_drawing_doc_anchors(doc, &drawing_rels, drawing.path, archive, theme_colors);
            all_anchors.append(&mut anchors);
        }
    }
    all_anchors
}

/// One relationship's drawing, parsed once and borrowed by all three loaders.
pub(crate) struct ParsedSheetDrawing<'a> {
    pub(crate) path: &'a str,
    /// Whether the part was read. A loader skips an unread part.
    pub(crate) read: bool,
    /// `None` when the part was unread or is not well-formed XML.
    pub(crate) doc: Option<roxmltree::Document<'a>>,
}

impl<'a> ParsedSheetDrawing<'a> {
    fn new(path: &'a str, xml: Option<&'a str>) -> Self {
        let doc = xml.and_then(|xml| parse_guarded(xml).ok());
        #[cfg(test)]
        if doc.is_some() {
            drawing_lifetime_tests::record_parse();
        }
        Self {
            path,
            read: xml.is_some(),
            doc,
        }
    }
}

#[cfg(test)]
impl Drop for ParsedSheetDrawing<'_> {
    fn drop(&mut self) {
        if self.doc.is_some() {
            drawing_lifetime_tests::record_drop();
        }
    }
}

/// Visit `/drawing` relationships in order, sharing one read and DOM parse
/// between the picture, chart and shape loaders for each relationship.
///
/// Library resource policy: release the XML and DOM before reading the next
/// target, including repeated targets. ZIP inflation accounting counts distinct
/// entries, so it cannot bound copies retained per relationship. Only owned
/// loader output may outlive the callback; never cache drawing XML or DOMs.
pub(crate) fn for_each_sheet_drawing(
    archive: &mut crate::XlsxZip,
    sheet_path: &str,
    mut visit: impl FnMut(&mut crate::XlsxZip, &ParsedSheetDrawing<'_>),
) {
    for path in sheet_drawing_paths(archive, sheet_path) {
        let xml = read_zip_string(archive, &path).ok();
        let drawing = ParsedSheetDrawing::new(&path, xml.as_deref());
        visit(archive, &drawing);
    }
}

/// Collect only paths, preserving relationship order and duplicate targets
/// (ECMA-376 Part 2, CT_Relationships / CT_Relationship@Target).
fn sheet_drawing_paths(archive: &mut crate::XlsxZip, sheet_path: &str) -> Vec<String> {
    // sheet rels path:  xl/worksheets/_rels/sheet1.xml.rels
    let Some((sheet_dir, sheet_file)) = sheet_path.rsplit_once('/') else {
        return Vec::new();
    };
    let sheet_rels_path = format!("xl/{}/_rels/{}.rels", sheet_dir, sheet_file);
    let Ok(sheet_rels_xml) = read_zip_string(archive, &sheet_rels_path) else {
        return Vec::new();
    };
    let Ok(rels_doc) = parse_guarded(&sheet_rels_xml) else {
        return Vec::new();
    };
    let mut drawing_targets: Vec<String> = Vec::new();
    for rel in rels_doc
        .root_element()
        .children()
        .filter(|n| n.is_element())
    {
        if rel.attribute("Type").unwrap_or("").ends_with("/drawing") {
            if let Some(t) = rel.attribute("Target") {
                drawing_targets.push(t.to_string());
            }
        }
    }
    drawing_targets
        .into_iter()
        .map(|target| {
            // sheet_dir is "worksheets", target typically "../drawings/drawing1.xml"
            // → "xl/drawings/drawing1.xml"
            resolve_zip_path(&format!("xl/{sheet_path}"), &target)
        })
        .collect()
}

#[cfg(test)]
mod marker_tests {
    use super::*;

    #[test]
    fn drawing_marker_indices_preserve_conforming_off_grid_xsd_int_values() {
        assert_eq!(parse_xdr_col("16384"), 16_384);
        assert_eq!(parse_xdr_row("1048576"), 1_048_576);
        assert_eq!(parse_xdr_col(&i32::MAX.to_string()), i32::MAX as u32);
        assert_eq!(parse_xdr_row("-1"), 0);
        assert_eq!(parse_xdr_col("2147483648"), 0);
    }
}

#[cfg(test)]
mod drawing_lifetime_tests {
    use ooxml_common::retained_package::FormatPackage;
    use std::{cell::Cell, io::Write};

    // Track the actual parsed-drawing owners, rather than callback entry/exit:
    // collecting DOMs before invoking a per-drawing callback must fail too.
    thread_local! {
        static COUNTS: Cell<(usize, usize, usize)> = const { Cell::new((0, 0, 0)) };
    }

    pub(super) fn record_parse() {
        COUNTS.with(|counts| {
            let (live, peak, parsed) = counts.get();
            counts.set((live + 1, peak.max(live + 1), parsed + 1));
        });
    }

    pub(super) fn record_drop() {
        COUNTS.with(|counts| {
            let (live, peak, parsed) = counts.get();
            counts.set((live - 1, peak, parsed));
        });
    }

    fn workbook(relationships: usize) -> Vec<u8> {
        let rels = (0..relationships)
            .map(|i| format!(r#"<Relationship Id="r{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>"#))
            .collect::<String>();
        let rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>"#
        );
        let drawing = format!(
            r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><!--{}--></xdr:wsDr>"#,
            "x".repeat(16 * 1024)
        );
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for (path, body) in [
            (
                "xl/workbook.xml",
                r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rSheet"/></sheets></workbook>"#,
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rSheet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
            ),
            (
                "xl/worksheets/sheet1.xml",
                r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#,
            ),
            ("xl/worksheets/_rels/sheet1.xml.rels", &rels),
            ("xl/drawings/drawing1.xml", &drawing),
        ] {
            writer
                .start_file(path, zip::write::SimpleFileOptions::default())
                .unwrap();
            writer.write_all(body.as_bytes()).unwrap();
        }
        crate::write_test_content_types(&mut writer);
        writer.finish().unwrap().into_inner()
    }

    #[test]
    fn repeated_drawing_target_keeps_only_one_dom_live_per_finalization() {
        let expected = crate::parse_sheet_native(&workbook(1), 0, "Sheet1").unwrap();
        let data = workbook(96);
        let mut zip = zip::ZipArchive::new(std::io::Cursor::new(&data)).unwrap();
        let distinct_bytes: u64 = (0..zip.len())
            .map(|i| zip.by_index(i).unwrap().size())
            .sum();
        // Repeat relationships must remain legal within a distinct-entry ZIP
        // budget. Bound the lifetime, without changing inflation accounting.
        let mut archive =
            crate::XlsxZip::open_package(data, None, Some(distinct_bytes), None, None).unwrap();
        COUNTS.with(|counts| counts.set((0, 0, 0)));
        let actual = crate::parse_sheet_native_in(&mut archive, 0, "Sheet1").unwrap();
        assert_eq!(actual, expected, "empty drawings preserve exact JSON");
        COUNTS.with(|counts| {
            let (live, peak, parsed) = counts.get();
            assert_eq!(live, 0, "no drawing DOM survives finalization");
            assert_eq!(parsed, 96, "parse once per relationship, without caching");
            assert_eq!(peak, 1, "release each drawing before parsing the next");
        });
    }
}

#[cfg(test)]
mod blip_svg_tests {
    // Microsoft 2016 SVG extension (MS-ODRAWXML) on a `<xdr:pic>` blip: the real
    // vector image rides in `<a:blip><a:extLst><a:ext
    // uri="{96DAC541-…}"><asvg:svgBlip r:embed>`, while `<a:blip r:embed>` is a
    // PNG/JPEG *fallback* (which may be absent for a pure-SVG insert). The parser
    // must keep emitting the raster fallback as `image_path` (regression-safe)
    // while additionally surfacing the SVG body in `svg_image_path`, and must
    // never drop a picture that carries only the svgBlip. The model now carries
    // zip paths + mime (no inlined base64); the renderer fetches bytes lazily via
    // `extract_image`. Mirrors the pptx/docx parser tests.
    use super::*;
    use crate::shape::parse_shape_anchors;
    use ooxml_common::theme::ThemeFormatScheme;

    // 1×1 transparent PNG (smallest valid PNG).
    const PNG_1X1: &[u8] = &[
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F,
        0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x62, 0x00,
        0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49,
        0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];
    const SVG: &[u8] =
        br##"<svg xmlns="http://www.w3.org/2000/svg" width="2" height="2"><rect width="2" height="2" fill="#0a0"/></svg>"##;

    /// Build a tiny zip with the two media parts a `<xdr:pic>` blip references
    /// (a PNG fallback and an SVG body) under `xl/media/`, so
    /// `parse_drawing_anchors` can be driven with a hand-rolled rels map.
    fn build_media_zip(png: &[u8], svg: &[u8]) -> Vec<u8> {
        use std::io::Write;
        use zip::write::SimpleFileOptions;
        let mut buf = Vec::new();
        {
            let cursor = Cursor::new(&mut buf);
            let mut zw = zip::ZipWriter::new(cursor);
            let opts = SimpleFileOptions::default();
            zw.start_file("xl/media/image1.png", opts).unwrap();
            zw.write_all(png).unwrap();
            zw.start_file("xl/media/image2.svg", opts).unwrap();
            zw.write_all(svg).unwrap();
            zw.finish().unwrap();
        }
        buf
    }

    /// `<xdr:wsDr>` wrapping a single `twoCellAnchor` picture whose `<a:blip>`
    /// inner XML is supplied by the caller (so each test varies only the blip).
    fn drawing_xml(blip_inner: &str) -> String {
        format!(
            r#"<xdr:wsDr
  xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">
  <xdr:twoCellAnchor editAs="oneCell">
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="2" name="P"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill>{blip_inner}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="300000" cy="300000"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>"#
        )
    }

    fn parse_one(blip_inner: &str, rels: &HashMap<String, String>) -> ImageAnchor {
        let xml = drawing_xml(blip_inner);
        let data = build_media_zip(PNG_1X1, SVG);
        let cursor = Cursor::new(data.clone());
        let mut archive = crate::XlsxZip::new(cursor).unwrap();
        let anchors =
            parse_drawing_anchors(&xml, rels, "xl/drawings/drawing1.xml", &mut archive, &[]);
        assert_eq!(anchors.len(), 1, "exactly one picture anchor expected");
        anchors.into_iter().next().unwrap()
    }

    #[test]
    fn a_quarter_turned_picture_marks_its_anchor() {
        let rels = HashMap::from([("rId1".to_string(), "../media/image1.png".to_string())]);
        let xml = drawing_xml(r#"<a:blip r:embed="rId1"/>"#);
        assert!(!parse_one(r#"<a:blip r:embed="rId1"/>"#, &rels).turned_box);
        let xml = xml.replace("<a:xfrm>", r#"<a:xfrm rot="16200000">"#);
        let mut archive = crate::XlsxZip::new(Cursor::new(build_media_zip(PNG_1X1, SVG))).unwrap();
        let anchors =
            parse_drawing_anchors(&xml, &rels, "xl/drawings/drawing1.xml", &mut archive, &[]);
        assert!(anchors[0].turned_box);
        assert_eq!(anchors[0].rotation, Some(270.0));
    }

    /// §20.5.2.24 — a picture anchored with `<xdr:oneCellAnchor>` is emitted,
    /// tagged, and sized from the anchor-level `<xdr:ext>`. Its `<xdr:spPr>`
    /// need not carry an `<a:xfrm>` (CT_ShapeProperties makes it optional).
    #[test]
    fn one_cell_anchor_picture_is_emitted_with_anchor_extent() {
        let mut rels = HashMap::new();
        rels.insert("rId1".to_string(), "../media/image1.png".to_string());
        let xml = r#"<xdr:wsDr
  xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>19050</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>9525</xdr:rowOff></xdr:from>
    <xdr:ext cx="1066800" cy="752475"/>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="2" name="P"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
</xdr:wsDr>"#;
        let data = build_media_zip(PNG_1X1, SVG);
        let mut archive = crate::XlsxZip::new(Cursor::new(data)).unwrap();
        let anchors =
            parse_drawing_anchors(xml, &rels, "xl/drawings/drawing1.xml", &mut archive, &[]);
        assert_eq!(anchors.len(), 1);
        let a = &anchors[0];
        assert_eq!(a.anchor_tag, Some(DrawingAnchorTag::OneCellAnchor));
        assert_eq!(
            (a.anchor_ext_cx, a.anchor_ext_cy),
            (Some(1066800), Some(752475))
        );
        assert_eq!(
            (a.from_col, a.from_col_off, a.from_row, a.from_row_off),
            (0, 19050, 1, 9525)
        );
        assert_eq!(a.edit_as.as_deref(), Some("oneCell"));
        assert_eq!(a.image_path, "xl/media/image1.png");
    }

    /// Part 3 §9.3 substitutes the selected MCE branch before §20.5.2.24.
    /// A selected picture has the same optional child xfrm as a direct picture.
    /// §20.5.2.1: a picture in an `absoluteAnchor` takes its position and size.
    #[test]
    fn absolute_anchor_picture_is_emitted_at_pos_with_ext() {
        let png = [0x89u8, 0x50, 0x4e, 0x47];
        let rels = HashMap::from([("rId1".to_string(), "../media/image1.png".to_string())]);
        let mut archive = crate::XlsxZip::new(Cursor::new(build_media_zip(&png, &png))).unwrap();
        let xml = r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:absoluteAnchor><xdr:pos x="1000" y="2000"/><xdr:ext cx="30000" cy="40000"/><xdr:pic><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#;
        let anchors =
            parse_drawing_anchors(xml, &rels, "xl/drawings/drawing1.xml", &mut archive, &[]);
        assert_eq!(anchors.len(), 1);
        let a = &anchors[0];
        assert_eq!(a.anchor_tag, Some(DrawingAnchorTag::AbsoluteAnchor));
        assert_eq!(
            (a.from_col_off, a.from_row_off, a.to_col_off, a.to_row_off),
            (1000, 2000, 31000, 42000)
        );
    }

    #[test]
    fn one_cell_anchor_selected_mce_picture_without_child_transform() {
        let pic = r#"<xdr:pic>
          <xdr:nvPicPr><xdr:cNvPr id="2" name="P"/><xdr:cNvPicPr/></xdr:nvPicPr>
          <xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
          <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
        </xdr:pic>"#;
        // An unsupported Choice must select this ordinary picture in Fallback.
        let xml = format!(
            r#"<xdr:wsDr
              xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
              xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
              xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
              xmlns:unknown="urn:public-unsupported-extension">
              <xdr:oneCellAnchor>
                <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                <xdr:ext cx="1066800" cy="752475"/>
                <mc:AlternateContent><mc:Choice Requires="unknown"/>
                  <mc:Fallback>{pic}</mc:Fallback></mc:AlternateContent>
                <xdr:clientData/>
              </xdr:oneCellAnchor></xdr:wsDr>"#
        );
        let rels = HashMap::from([("rId1".to_string(), "../media/image1.png".to_string())]);
        let data = build_media_zip(PNG_1X1, SVG);
        let mut archive = crate::XlsxZip::new(Cursor::new(data)).unwrap();
        let images =
            parse_drawing_anchors(&xml, &rels, "xl/drawings/drawing1.xml", &mut archive, &[]);
        let rid_urls = HashMap::from([("rId1".to_string(), "xl/media/image1.png".to_string())]);
        let shapes = parse_shape_anchors(
            &xml,
            &[],
            &ThemeFormatScheme::default(),
            (None, None),
            &rid_urls,
        );
        assert_eq!(
            images.len(),
            1,
            "the selected MCE picture must not disappear"
        );
        assert!(shapes.is_empty(), "the picture has one acquisition owner");
        let value = serde_json::to_value(&images[0]).unwrap();
        assert_eq!(value["anchorExtCx"].as_i64(), Some(1066800));
        assert_eq!(value["anchorExtCy"].as_i64(), Some(752475));
    }

    /// §20.1.2.2.8 — a `<xdr:pic>` whose `<xdr:cNvPr hidden="1">` marks it hidden
    /// is not emitted as an image anchor. A visible pic still resolves.
    #[test]
    fn hidden_picture_is_not_emitted() {
        let mut rels = HashMap::new();
        rels.insert("rId1".to_string(), "../media/image1.png".to_string());
        let data = build_media_zip(PNG_1X1, SVG);
        for (hidden_attr, expect_len) in [(r#" hidden="1""#, 0usize), ("", 1usize)] {
            let xml = format!(
                r#"<xdr:wsDr
  xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor editAs="oneCell">
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="2" name="P"{hidden}/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="300000" cy="300000"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>"#,
                hidden = hidden_attr,
            );
            let mut archive = crate::XlsxZip::new(Cursor::new(data.clone())).unwrap();
            let anchors =
                parse_drawing_anchors(&xml, &rels, "xl/drawings/drawing1.xml", &mut archive, &[]);
            assert_eq!(anchors.len(), expect_len, "hidden={hidden_attr}");
        }
    }

    /// A `<xdr:pic>` carrying a PNG fallback blip plus an `asvg:svgBlip` extension
    /// must keep the PNG on `image_path` and surface the SVG on `svg_image_path`,
    /// both as zip paths with mime derived from the extension (no base64). The
    /// svgBlip uses a different prefix (asvg:) on purpose — matching is by
    /// namespace-local name, so the prefix must not matter.
    #[test]
    fn picture_with_svg_blip_extension_emits_both_paths() {
        let blip = r#"<a:blip r:embed="rIdPng">
          <a:extLst>
            <a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">
              <asvg:svgBlip r:embed="rIdSvg"/>
            </a:ext>
          </a:extLst>
        </a:blip>"#;
        let mut rels = HashMap::new();
        rels.insert("rIdPng".to_string(), "../media/image1.png".to_string());
        rels.insert("rIdSvg".to_string(), "../media/image2.svg".to_string());

        let anchor = parse_one(blip, &rels);

        // PNG fallback preserved on image_path (regression-safe). No base64.
        assert_eq!(anchor.image_path, "xl/media/image1.png");
        assert_eq!(anchor.mime_type, "image/png");
        assert!(
            !anchor.image_path.contains(";base64,"),
            "image_path must be a zip path, not a data URL"
        );
        // The SVG part is surfaced separately as a zip path.
        assert_eq!(
            anchor.svg_image_path.as_deref(),
            Some("xl/media/image2.svg")
        );
        // native ext is retained alongside the new path refs.
        assert_eq!(anchor.native_ext_cx, 300000);
        assert_eq!(anchor.native_ext_cy, 300000);
    }

    /// End-to-end wiring guard: a `<xdr:pic>` whose `<xdr:blipFill>` carries an
    /// `<a:srcRect>` sibling of the blip must surface the crop on the parsed
    /// `ImageAnchor.src_rect` (sample-27's horizontal crop). Catches a regression
    /// that drops the `parse_src_rect(bf)` wiring from the pic branch.
    #[test]
    fn picture_with_src_rect_surfaces_crop() {
        let blip = r#"<a:blip r:embed="rIdPng"/><a:srcRect l="32560" r="3829"/>"#;
        let mut rels = HashMap::new();
        rels.insert("rIdPng".to_string(), "../media/image1.png".to_string());

        let anchor = parse_one(blip, &rels);

        let sr = anchor
            .src_rect
            .as_ref()
            .expect("srcRect surfaced on the anchor");
        assert!((sr.l - 0.3256).abs() < 1e-9);
        assert!((sr.r - 0.03829).abs() < 1e-9);
        assert_eq!(sr.t, 0.0);
        assert_eq!(sr.b, 0.0);

        // It serializes as camelCase `srcRect` so the TS renderer can read it.
        let json = serde_json::to_string(&anchor).unwrap();
        assert!(json.contains("\"srcRect\""), "emits srcRect: {json}");
    }

    /// Part 1 §20.1.7.6 (`xfrm`, CT_Transform2D) and §20.1.10.3 ST_Angle: `rot` uses
    /// signed 60000ths of a degree while flips are independent booleans. The
    /// transform remains meaningful when optional `ext` is absent because the
    /// spreadsheet anchor supplies the painted rectangle.
    #[test]
    fn picture_xfrm_preserves_rotation_and_flips_without_extent() {
        let mut rels = HashMap::new();
        rels.insert("rIdPng".to_string(), "../media/image1.png".to_string());
        let xml = drawing_xml(r#"<a:blip r:embed="rIdPng"/>"#).replace(
            "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"300000\" cy=\"300000\"/></a:xfrm>",
            "<a:xfrm rot=\"-5400000\" flipH=\"true\" flipV=\"1\"><a:off x=\"0\" y=\"0\"/></a:xfrm>",
        );
        let data = build_media_zip(PNG_1X1, SVG);
        let mut archive = crate::XlsxZip::new(Cursor::new(data)).unwrap();
        let anchor =
            parse_drawing_anchors(&xml, &rels, "xl/drawings/drawing1.xml", &mut archive, &[])
                .into_iter()
                .next()
                .unwrap();

        assert_eq!(anchor.native_ext_cx, 0);
        assert_eq!(anchor.native_ext_cy, 0);
        assert_eq!(anchor.rotation, Some(-90.0));
        assert_eq!(anchor.flip_h, Some(true));
        assert_eq!(anchor.flip_v, Some(true));
    }

    #[test]
    fn picture_xfrm_omits_identity_and_rejects_non_integer_rotation() {
        let mut rels = HashMap::new();
        rels.insert("rIdPng".to_string(), "../media/image1.png".to_string());
        for rot in ["0", "NaN", "inf", "5400000.5", "2147483648"] {
            let xml = drawing_xml(r#"<a:blip r:embed="rIdPng"/>"#).replace(
                "<a:xfrm>",
                &format!("<a:xfrm rot=\"{rot}\" flipH=\"false\" flipV=\"0\">"),
            );
            let data = build_media_zip(PNG_1X1, SVG);
            let mut archive = crate::XlsxZip::new(Cursor::new(data)).unwrap();
            let anchor =
                parse_drawing_anchors(&xml, &rels, "xl/drawings/drawing1.xml", &mut archive, &[])
                    .into_iter()
                    .next()
                    .unwrap();
            assert_eq!(anchor.rotation, None, "rot={rot}");
            assert_eq!(anchor.flip_h, None);
            assert_eq!(anchor.flip_v, None);
            let json = serde_json::to_string(&anchor).unwrap();
            assert!(!json.contains("rotation"), "rot={rot}: {json}");
            assert!(!json.contains("flipH"), "rot={rot}: {json}");
            assert!(!json.contains("flipV"), "rot={rot}: {json}");
        }
    }

    /// An uncropped `<xdr:pic>` (no `<a:srcRect>`) leaves `src_rect == None`, and
    /// the serialized JSON omits the key entirely (skip_serializing_if), so the
    /// common case stays on the cheap full-blip draw path.
    #[test]
    fn picture_without_src_rect_omits_crop() {
        let blip = r#"<a:blip r:embed="rIdPng"/>"#;
        let mut rels = HashMap::new();
        rels.insert("rIdPng".to_string(), "../media/image1.png".to_string());

        let anchor = parse_one(blip, &rels);

        assert!(anchor.src_rect.is_none());
        let json = serde_json::to_string(&anchor).unwrap();
        assert!(
            !json.contains("srcRect"),
            "omits srcRect when absent: {json}"
        );
    }

    /// A `<xdr:pic>` whose `<a:blip>` carries ONLY the `asvg:svgBlip` extension —
    /// no raster `r:embed` fallback (an icon inserted as a pure SVG) — must still
    /// parse. Previously the media filter excluded `.svg` and the resolution
    /// required a raster embed, so the whole picture was silently dropped.
    #[test]
    fn picture_with_only_svg_blip_and_no_raster_embed_still_parses() {
        let blip = r#"<a:blip>
          <a:extLst>
            <a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">
              <asvg:svgBlip r:embed="rIdSvg"/>
            </a:ext>
          </a:extLst>
        </a:blip>"#;
        let mut rels = HashMap::new();
        rels.insert("rIdSvg".to_string(), "../media/image2.svg".to_string());

        let anchor = parse_one(blip, &rels);

        // With no raster embed, image_path falls back to the SVG path itself so
        // the element is always drawable …
        assert_eq!(
            anchor.image_path, "xl/media/image2.svg",
            "image_path must fall back to the SVG path when no raster is embedded"
        );
        assert_eq!(
            anchor.mime_type, "image/svg+xml",
            "mime must follow the fallback SVG path's extension"
        );
        // … and svg_image_path carries the same vector source.
        assert_eq!(
            anchor.svg_image_path.as_deref(),
            Some("xl/media/image2.svg"),
            "svg_image_path must be Some for a pure-SVG picture"
        );
    }

    /// A plain `<xdr:pic>` with no svgBlip extension must leave `svg_image_path`
    /// as None (and still emit the PNG `image_path`) — guards against the new
    /// branch firing spuriously.
    #[test]
    fn picture_without_svg_blip_has_no_svg_path() {
        let blip = r#"<a:blip r:embed="rIdPng"/>"#;
        let mut rels = HashMap::new();
        rels.insert("rIdPng".to_string(), "../media/image1.png".to_string());

        let anchor = parse_one(blip, &rels);
        assert_eq!(anchor.image_path, "xl/media/image1.png");
        assert_eq!(anchor.mime_type, "image/png");
        assert!(
            anchor.svg_image_path.is_none(),
            "svg_image_path must be None without an svgBlip extension"
        );
    }

    /// Struct-serialize guard: `ImageAnchor` serializes the new camelCase path
    /// refs (`imagePath`/`mimeType`/`svgImagePath`) and retains
    /// `nativeExtCx`/`nativeExtCy`, and never emits the old `dataUrl` /
    /// `;base64,` form. Fixture-free so it always runs in CI.
    #[test]
    fn image_anchor_serializes_path_refs_not_data_url() {
        let anchor = ImageAnchor {
            z_order: 42,
            from_col: 1,
            from_col_off: 0,
            from_row: 1,
            from_row_off: 0,
            to_col: 3,
            to_col_off: 0,
            to_row: 5,
            to_row_off: 0,
            edit_as: Some("oneCell".to_string()),
            anchor_tag: Some(DrawingAnchorTag::TwoCellAnchor),
            anchor_ext_cx: None,
            anchor_ext_cy: None,
            turned_box: false,
            native_ext_cx: 300000,
            native_ext_cy: 200000,
            rotation: None,
            flip_h: None,
            flip_v: None,
            image_path: "xl/media/image1.png".to_string(),
            mime_type: "image/png".to_string(),
            svg_image_path: Some("xl/media/image2.svg".to_string()),
            src_rect: None,
            alpha: None,
            duotone: None,
            blip_effects: Vec::new(),
        };
        let json = serde_json::to_string(&anchor).unwrap();
        assert!(json.contains("\"imagePath\":\"xl/media/image1.png\""));
        assert!(json.contains("\"mimeType\":\"image/png\""));
        assert!(json.contains("\"svgImagePath\":\"xl/media/image2.svg\""));
        assert!(json.contains("\"nativeExtCx\":300000"));
        assert!(json.contains("\"nativeExtCy\":200000"));
        assert!(json.contains("\"anchorTag\":\"twoCellAnchor\""), "{json}");
        // Untagged models keep the legacy JSON unchanged (field omitted).
        let untagged = ImageAnchor {
            anchor_tag: None,
            anchor_ext_cx: None,
            anchor_ext_cy: None,
            turned_box: false,
            ..anchor.clone()
        };
        assert!(!serde_json::to_string(&untagged)
            .unwrap()
            .contains("anchorTag"));
        assert!(!json.contains("dataUrl"), "must not emit dataUrl: {json}");
        assert!(!json.contains(";base64,"), "must not inline base64: {json}");
    }

    /// Struct-serialize guard for the group-leaf `ShapeGeom::Image` variant:
    /// same camelCase path refs, no `dataUrl` / base64.
    #[test]
    fn shape_geom_image_serializes_path_refs_not_data_url() {
        let geom = ShapeGeom::Image {
            image_path: "xl/media/image1.png".to_string(),
            mime_type: "image/png".to_string(),
            svg_image_path: None,
            src_rect: None,
            alpha: None,
            duotone: None,
            blip_effects: Vec::new(),
        };
        let json = serde_json::to_string(&geom).unwrap();
        assert!(json.contains("\"type\":\"image\""));
        assert!(json.contains("\"imagePath\":\"xl/media/image1.png\""));
        assert!(json.contains("\"mimeType\":\"image/png\""));
        assert!(!json.contains("dataUrl"), "must not emit dataUrl: {json}");
        assert!(!json.contains(";base64,"), "must not inline base64: {json}");
    }
}

#[cfg(test)]
mod src_rect_tests {
    use super::*;

    const NS: &str = r#"xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;

    /// sample-27: `<a:srcRect l="32560" r="3829"/>` ⇒ left 0.3256, right 0.03829,
    /// top/bottom 0 (absent edges default 0). Edge attrs are ST_Percentage in
    /// 1000ths of a percent, so the fraction is the raw value / 100000.
    #[test]
    fn parses_horizontal_crop_fractions() {
        let xml = format!(
            r#"<xdr:blipFill {NS}>
              <a:blip r:embed="rId1"/>
              <a:srcRect l="32560" r="3829"/>
              <a:stretch><a:fillRect/></a:stretch>
            </xdr:blipFill>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let sr = parse_src_rect(doc.root_element()).expect("srcRect present");
        assert!((sr.l - 0.3256).abs() < 1e-9, "l = l_attr / 100000");
        assert!((sr.r - 0.03829).abs() < 1e-9, "r = r_attr / 100000");
        assert_eq!(sr.t, 0.0, "absent top defaults to 0");
        assert_eq!(sr.b, 0.0, "absent bottom defaults to 0");
    }

    /// No `<a:srcRect>` ⇒ None (uncropped picture, the common case).
    #[test]
    fn absent_src_rect_is_none() {
        let xml = format!(
            r#"<xdr:blipFill {NS}><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        assert!(parse_src_rect(doc.root_element()).is_none());
    }

    /// An all-zero `<a:srcRect>` ⇒ None: an explicit no-op crop must not push the
    /// renderer onto the 9-arg sub-rect path (which would be an identity draw).
    #[test]
    fn all_zero_src_rect_is_none() {
        let xml = format!(
            r#"<xdr:blipFill {NS}><a:blip r:embed="rId1"/><a:srcRect l="0" t="0" r="0" b="0"/></xdr:blipFill>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        assert!(parse_src_rect(doc.root_element()).is_none());
    }
}

/// ISO/IEC 29500 Strict-conformance fixture (`fix(xlsx): accept Strict
/// namespace URIs across the parser` routed `parse_drawing_anchors`'s
/// `xdr:`/`a:` element matching through `is_xdr_ns`/`is_a_ns`, and the blip's
/// `r:embed` through the shared `blip_embed_rid`/`attr_ns` helpers). Before
/// that conversion `<xdr:twoCellAnchor>` was found via a hardcoded
/// Transitional URI, so a Strict `xl/drawings/drawing1.xml` — declaring
/// `xdr:`/`a:`/`r:` under the `http://purl.oclc.org/ooxml/…` URIs — resolved
/// to zero anchors; this pins that a picture's `r:embed` blip still resolves
/// to its media part.
#[cfg(test)]
mod strict_namespace_tests {
    use super::*;
    use std::io::Write;
    use zip::write::SimpleFileOptions;

    const XDR_NS_STRICT: &str = "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing";
    const A_NS_STRICT: &str = "http://purl.oclc.org/ooxml/drawingml/main";
    const R_NS_STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";

    // 1×1 transparent PNG (smallest valid PNG), same fixture as `blip_svg_tests`.
    const PNG_1X1: &[u8] = &[
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F,
        0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x62, 0x00,
        0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49,
        0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];

    fn build_media_zip(png: &[u8]) -> Vec<u8> {
        let mut buf = Vec::new();
        {
            let cursor = Cursor::new(&mut buf);
            let mut zw = zip::ZipWriter::new(cursor);
            let opts = SimpleFileOptions::default();
            zw.start_file("xl/media/image1.png", opts).unwrap();
            zw.write_all(png).unwrap();
            zw.finish().unwrap();
        }
        buf
    }

    #[test]
    fn strict_drawing_anchor_resolves_blip_embed() {
        let xml = format!(
            r#"<xdr:wsDr xmlns:xdr="{xdr}" xmlns:a="{a}" xmlns:r="{r}">
  <xdr:twoCellAnchor editAs="oneCell">
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="2" name="P"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rIdPng"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="300000" cy="300000"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>"#,
            xdr = XDR_NS_STRICT,
            a = A_NS_STRICT,
            r = R_NS_STRICT,
        );

        let mut rels = HashMap::new();
        rels.insert("rIdPng".to_string(), "../media/image1.png".to_string());

        let data = build_media_zip(PNG_1X1);
        let mut archive = crate::XlsxZip::new(Cursor::new(data)).unwrap();
        let anchors =
            parse_drawing_anchors(&xml, &rels, "xl/drawings/drawing1.xml", &mut archive, &[]);

        assert_eq!(
            anchors.len(),
            1,
            "Strict xdr:twoCellAnchor must be found via is_xdr_ns"
        );
        assert_eq!(anchors[0].image_path, "xl/media/image1.png");
        assert_eq!(anchors[0].mime_type, "image/png");
    }
}
