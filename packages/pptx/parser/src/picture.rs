//! Pictures (`<p:pic>`) and the picture fills of shapes: source, geometry, line and effects.

use crate::fill::{
    parse_cust_geom, parse_effect_lst, parse_fill, parse_scene3d, parse_sp3d,
    parse_style_matrix_effects, parse_xfrm, EffectLst,
};
use crate::line_style::{merge_local_stroke, parse_style_stroke};
use crate::master::LayoutPlaceholders;
use crate::media::parse_media;
use crate::theme::{PptxSchemeResolver, PptxThemeSource};
use crate::types::*;
use crate::{attr, attr_r, child, read_zip_head, resolve_path, PptxZip};
use ooxml_common::blip::{mime_from_ext, parse_blip_duotone, parse_src_rect, svg_blip_rid};
use ooxml_common::drawing::own_cnv_pr;
use ooxml_common::preset_geometry::{adjust_guides, guide_operand};
use ooxml_common::retained_package::FormatPackage;
use std::collections::HashMap;

/// The DrawingML shape-property components that affect a picture's composed
/// bitmap/border silhouette. `p:pic` and a `p:sp` painted by `a:blipFill` both
/// use `CT_ShapeProperties`; keeping their component cascade in one resolver
/// prevents the alternate picture construction paths from silently dropping
/// style-matrix or placeholder-inherited effects.
#[derive(Default, Clone, serde::Serialize)]
pub(crate) struct PictureShapeProperties {
    pub(crate) stroke: Option<Stroke>,
    pub(crate) shadow: Option<Shadow>,
    pub(crate) inner_shadow: Option<Shadow>,
    pub(crate) glow: Option<Glow>,
    pub(crate) soft_edge: Option<SoftEdge>,
    pub(crate) reflection: Option<Reflection>,
    pub(crate) scene3d: Option<Scene3d>,
    pub(crate) sp3d: Option<Sp3d>,
}

impl PictureShapeProperties {
    pub(crate) fn is_empty(&self) -> bool {
        self.stroke.is_none()
            && self.shadow.is_none()
            && self.inner_shadow.is_none()
            && self.glow.is_none()
            && self.soft_edge.is_none()
            && self.reflection.is_none()
            && self.scene3d.is_none()
            && self.sp3d.is_none()
    }
}

/// Resolve the component cascade for a picture-like shape.
///
/// ECMA-376 Part 1, Annex L.3.2.3 defines the slide/layout placeholder
/// inheritance tier. CT_ShapeStyle's `lnRef`/`effectRef` supplies the next
/// tier, and local CT_ShapeProperties components override it. In particular,
/// MS-OI29500 §20.1.2.2.37(b) specifies that an authored local effect component
/// replaces the referenced style component rather than merging its children.
pub(crate) fn resolve_picture_shape_properties(
    sp_pr: Option<roxmltree::Node<'_, '_>>,
    style_node: Option<roxmltree::Node<'_, '_>>,
    inherited: Option<PictureShapeProperties>,
    theme_source: &(impl PptxThemeSource + ?Sized),
) -> PictureShapeProperties {
    let theme = theme_source.colors();
    let inherited = inherited.unwrap_or_default();

    // An explicit lnRef (including idx=0) replaces the placeholder tier.
    // Without an lnRef, the layout placeholder remains the inherited base.
    let style_stroke = if style_node.and_then(|style| child(style, "lnRef")).is_some() {
        parse_style_stroke(style_node, theme_source)
    } else {
        inherited.stroke
    };
    let mut stroke = merge_local_stroke(
        sp_pr.and_then(|node| child(node, "ln")),
        style_stroke,
        theme,
    );
    // PowerPoint ignores a:ln@algn here: the outline of a flat p:pic lies
    // outside the picture, that of a p:sp filled with a picture is centred on
    // its edge. A picture element's `ctr` therefore marks the p:sp.
    if let Some(stroke) = &mut stroke {
        let filled_shape = sp_pr
            .and_then(|node| node.parent())
            .is_some_and(|node| node.tag_name().name() == "sp");
        stroke.alignment = filled_shape.then(|| "ctr".to_owned());
    }

    let effect_ref = style_node.and_then(|style| child(style, "effectRef"));
    let style_effects = effect_ref
        .map(|node| parse_style_matrix_effects(node, theme))
        .unwrap_or_default();
    let local_effect_node =
        sp_pr.and_then(|node| child(node, "effectLst").or_else(|| child(node, "effectDag")));
    let effects = if local_effect_node.is_some() {
        parse_effect_lst(local_effect_node, theme)
    } else if effect_ref.is_some() {
        style_effects.effects
    } else {
        EffectLst {
            shadow: inherited.shadow,
            inner_shadow: inherited.inner_shadow,
            glow: inherited.glow,
            soft_edge: inherited.soft_edge,
            reflection: inherited.reflection,
            ..EffectLst::default()
        }
    };

    // An explicit effectRef replaces the inherited CT_EffectStyleItem as a
    // whole.  Its absence may inherit layout 3-D; its presence with idx=0 or
    // an item without scene3d/sp3d must clear the older layout components just
    // as it clears/replaces the raster effects above.
    let inherited_scene3d = if effect_ref.is_some() {
        None
    } else {
        inherited.scene3d
    };
    let inherited_sp3d = if effect_ref.is_some() {
        None
    } else {
        inherited.sp3d
    };

    PictureShapeProperties {
        stroke,
        shadow: effects.shadow,
        inner_shadow: effects.inner_shadow,
        glow: effects.glow,
        soft_edge: effects.soft_edge,
        reflection: effects.reflection,
        scene3d: sp_pr
            .and_then(parse_scene3d)
            .or(style_effects.scene3d)
            .or(inherited_scene3d),
        sp3d: sp_pr
            .and_then(|node| parse_sp3d(node, theme))
            .or(style_effects.sp3d)
            .or(inherited_sp3d),
    }
}

/// Whether a shape's `a:blipFill` repeats its picture: `a:tile`
/// (ECMA-376 §20.1.8.58), or no fill mode at all. §20.1.8.14 gives the omitted
/// choice no meaning; PowerPoint paints it as a tile with the default
/// placement (tests/corpus pptx-025, shapes D and F, Windows and Mac PDFs).
pub(crate) fn blip_fill_repeats(blip_fill: roxmltree::Node<'_, '_>) -> bool {
    child(blip_fill, "tile").is_some() || child(blip_fill, "stretch").is_none()
}

pub(crate) fn parse_repeated_blip_fill(
    blip_fill: roxmltree::Node<'_, '_>,
    theme: &HashMap<String, String>,
    source_part: &str,
    rels: &HashMap<String, String>,
    zip: &mut PptxZip,
) -> Option<Fill> {
    if !blip_fill_repeats(blip_fill) {
        return None;
    }
    let mut fill = crate::fill::parse_blip_fill(blip_fill, theme, &mut |id| {
        let path = resolve_path(source_part, rels.get(id)?);
        read_zip_head(zip, &path, 1).ok()?;
        Some(path)
    })?;
    if let Fill::Image { tile, .. } = &mut fill {
        tile.get_or_insert_with(|| TileInfo {
            tx: None,
            ty: None,
            sx: None,
            sy: None,
            flip: None,
            algn: None,
        });
    }
    Some(fill)
}

/// Preset clip geometry for a picture body (§20.1.9.18 — the preset geometry of
/// a `<p:pic>` acts as its clip silhouette and the path its border / contour
/// hug). Returns the prstGeom `prst` name plus every `<a:avLst><a:gd>` adjust
/// value in declaration order (1/1000-of-a-percent OOXML units), so any of the
/// 186 presets — roundRect, ellipse, and the rest — can be reconstructed by the
/// shared preset-geometry engine on the TS side. The preset's own declared
/// defaults fill in any omitted guide, so the `adj` Vec may be shorter than the
/// preset's adjust count (the engine substitutes defaults per index).
///
/// `prst="rect"` returns None: a plain rectangle needs no clip path (the bitmap
/// already fills the bbox), matching the previous behaviour.
pub(crate) fn parse_pic_prst_geom(
    sp_pr: roxmltree::Node<'_, '_>,
) -> (Option<String>, Option<Vec<i64>>) {
    let pg = match child(sp_pr, "prstGeom") {
        Some(n) => n,
        None => return (None, None),
    };
    let prst = match attr(&pg, "prst") {
        Some(p) if p != "rect" => p,
        _ => return (None, None),
    };
    // A picture reads its guides by position, whatever their names, without
    // trimming the operand. A guide that is not `val <integer>` is skipped, so
    // later ones move up.
    let adjust: Vec<i64> = adjust_guides(pg)
        .filter_map(|gd| guide_operand(gd)?.parse().ok())
        .collect();
    let adjust = if adjust.is_empty() {
        None
    } else {
        Some(adjust)
    };
    (Some(prst), adjust)
}

/// Microsoft 2016 SVG extension on an `<a:blip>` (ECMA-376 §20.1.8.14 carries
/// the core blip fill; the SVG body is a Microsoft extension). When a `<a:blip>`
/// has `<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">` with an
/// `<asvg:svgBlip r:embed="…">`, resolve that rId to the `.svg` part and return
/// it as a `data:image/svg+xml;base64,…` URL. Returns None when there is no
/// svgBlip, the rId is unresolvable, or the part is missing.
///
/// Matching is by namespace-local element name (`svgBlip`), so the `asvg:`
/// prefix (or any other) is irrelevant.
/// Resolve the Microsoft 2016 `asvg:svgBlip` extension on a `<a:blip>` to the
/// embedded **zip path** of the `.svg` part (e.g. "ppt/media/image2.svg"). The
/// renderer fetches the bytes lazily by path. The part's existence is verified
/// so a dangling rId yields None (no SVG twin), matching the prior behaviour.
pub(crate) fn svg_blip_path(
    blip: roxmltree::Node<'_, '_>,
    slide_part: &str,
    rels: &HashMap<String, String>,
    zip: &mut PptxZip,
) -> Option<String> {
    let svg_rid = svg_blip_rid(blip)?;
    let svg_target = rels.get(&svg_rid)?;
    let svg_path = resolve_path(slide_part, svg_target);
    // Existence check only — `index_for_name` reads the central directory
    // without inflating, unlike the former `read_zip_bytes` which decompressed
    // the whole SVG part just to discard the bytes.
    zip.index_for_name(&svg_path)?;
    Some(svg_path)
}

/// Resolved drawable source of a `<*:blipFill><a:blip>` — the winning image
/// part plus, when present, the Microsoft-2016 SVG twin surfaced separately so
/// the renderer can prefer the vector original.
pub(crate) struct BlipSource {
    /// Zip path of the raster (preferred) or, when no raster is embedded, of the
    /// SVG part itself, so the element is always drawable.
    pub image_path: String,
    /// MIME of whichever source wins (`image/svg+xml` for the SVG-only case).
    pub mime_type: String,
    /// Intrinsic PNG size for ink-fallback centering (`None` for non-PNG).
    pub intrinsic_width_px: Option<u32>,
    pub intrinsic_height_px: Option<u32>,
    /// The SVG twin's zip path when the blip carries an `asvg:svgBlip`.
    pub svg_image_path: Option<String>,
}

/// Resolve a `<a:blip>`'s drawable source from its parent `blip_fill` node.
///
/// Microsoft 2016 SVG extension: the real vector image rides inside
/// `<a:blip><a:extLst>`, while `<a:blip r:embed>` carries a raster (PNG/JPEG)
/// *fallback* for SVG-incapable clients. Resolve the SVG first so a picture that
/// carries ONLY the svgBlip — with no raster `r:embed`, e.g. an icon inserted as
/// a pure SVG — still parses instead of being dropped. The raster is optional; a
/// pure-SVG picture omits it. A picture needs at least one drawable source: the
/// raster is preferred as `image_path` (the renderer's srcRect / SVG-decode-
/// failure fallback path); when no raster is embedded, fall back to the SVG part
/// itself. Returns `None` when neither source resolves.
///
/// Shared by `parse_picture` and `parse_ole_preview_picture` so the ordinary and
/// OLE-preview picture paths resolve blips identically.
pub(crate) fn parse_picture_blip_effects(
    blip_fill: roxmltree::Node<'_, '_>,
    resolver: &dyn ooxml_common::color::ThemeResolver,
    tint_mode: ooxml_common::color::TintMode,
    part: &str,
    rels: &HashMap<String, String>,
) -> Vec<ooxml_common::blip::BlipEffect> {
    let mut effects = ooxml_common::blip::parse_blip_effects(blip_fill, resolver, tint_mode);
    ooxml_common::blip::resolve_blip_effect_images(&mut effects, &mut |rid| {
        rels.get(rid).map(|target| resolve_path(part, target))
    });
    effects
}

pub(crate) fn resolve_blip_source(
    blip_fill: roxmltree::Node<'_, '_>,
    slide_part: &str,
    rels: &HashMap<String, String>,
    zip: &mut PptxZip,
) -> Option<BlipSource> {
    let blip = child(blip_fill, "blip")?;

    let svg_image_path = svg_blip_path(blip, slide_part, rels, zip);

    // Raster blip (`<a:blip r:embed>` → zip path + intrinsic PNG size).
    let raster: Option<(String, Option<(u32, u32)>)> = (|| {
        let r_id = attr_r(&blip, "embed")?;
        let rel_target = rels.get(&r_id)?;
        let path = resolve_path(slide_part, rel_target);
        // PNG dimensions live in the first 24 bytes. Do not inflate a potentially
        // huge image merely to discover its intrinsic size.
        let image_bytes = read_zip_head(zip, &path, 24).ok()?;
        // Intrinsic PNG size for the ink-fallback centering (None for non-PNG,
        // unchanged from the former png_size_from_data_url semantics).
        let size = png_size_from_bytes(&image_bytes);
        Some((path, size))
    })();

    let (image_path, mime_type, intrinsic_width_px, intrinsic_height_px) =
        match (raster, svg_image_path.as_ref()) {
            (Some((path, size)), _) => {
                let mime = mime_from_ext(&path).to_owned();
                let (w, h) = match size {
                    Some((w, h)) => (Some(w), Some(h)),
                    None => (None, None),
                };
                (path, mime, w, h)
            }
            (None, Some(svg)) => (svg.clone(), "image/svg+xml".to_owned(), None, None),
            (None, None) => return None,
        };

    Some(BlipSource {
        image_path,
        mime_type,
        intrinsic_width_px,
        intrinsic_height_px,
        svg_image_path,
    })
}

type PictureGeometry = (Option<String>, Option<Vec<i64>>, Option<Vec<Vec<PathCmd>>>);

/// Clip geometry (`prstGeom` name, its adjustments, `custGeom` paths) of a
/// picture of extent `t`. A placeholder that authors neither takes the
/// matching layout placeholder's, as a `p:sp` placeholder does; those paths
/// are fractions of the frame, so they follow the slide's own transform.
pub(crate) fn picture_geometry(
    sp_pr: Option<roxmltree::Node<'_, '_>>,
    t: &Transform,
    slot: Option<PlaceholderSlot<'_>>,
) -> PictureGeometry {
    if let Some(node) = sp_pr {
        // ECMA-376 §20.1.9.8: the bitmap is clipped to a custom path (e.g. a
        // laptop silhouette) that the renderer turns into a Path2D.
        if let Some(geometry) = child(node, "custGeom") {
            let paths = parse_cust_geom(geometry, t.cx as f64, t.cy as f64);
            return (None, None, Some(paths));
        }
        if child(node, "prstGeom").is_some() {
            let (preset, adjust) = parse_pic_prst_geom(node);
            return (preset, adjust, None);
        }
    }
    let Some(shape) = slot.and_then(|s| s.layout.lookup_geometry(s.ph_type, s.ph_idx)) else {
        return (None, None, None);
    };
    if shape.cust_geom.is_some() || shape.geometry == "rect" {
        return (None, None, shape.cust_geom);
    }
    let adjust: Vec<i64> = shape
        .adjustments
        .iter()
        .map_while(|value| value.map(|v| v as i64))
        .collect();
    let adjust = (!adjust.is_empty()).then_some(adjust);
    (Some(shape.geometry), adjust, None)
}

/// The layout slot a placeholder picture inherits from.
#[derive(Clone, Copy)]
pub(crate) struct PlaceholderSlot<'a> {
    layout: &'a LayoutPlaceholders,
    ph_type: &'a str,
    ph_idx: Option<u32>,
}

pub(crate) fn parse_picture(
    pic_node: roxmltree::Node<'_, '_>,
    slide_part: &str,
    rels: &HashMap<String, String>,
    theme_source: &(impl PptxThemeSource + ?Sized),
    zip: &mut PptxZip,
) -> Option<PictureElement> {
    parse_picture_in_slot(pic_node, None, slide_part, rels, theme_source, zip)
}

fn parse_picture_in_slot(
    pic_node: roxmltree::Node<'_, '_>,
    slot: Option<PlaceholderSlot<'_>>,
    slide_part: &str,
    rels: &HashMap<String, String>,
    theme_source: &(impl PptxThemeSource + ?Sized),
    zip: &mut PptxZip,
) -> Option<PictureElement> {
    let theme = theme_source.colors();
    let sp_pr = child(pic_node, "spPr")?;
    let xfrm_node = child(sp_pr, "xfrm")?;
    let t = parse_xfrm(xfrm_node);

    if t.cx == 0 || t.cy == 0 {
        return None; // pictures always need explicit dimensions
    }

    let blip_fill = child(pic_node, "blipFill")?;
    // Resolve the drawable blip source (raster preferred, SVG twin surfaced).
    let BlipSource {
        image_path,
        mime_type,
        intrinsic_width_px,
        intrinsic_height_px,
        svg_image_path,
    } = resolve_blip_source(blip_fill, slide_part, rels, zip)?;

    let (prst_geom, prst_adjust, cust_geom) = picture_geometry(Some(sp_pr), &t, slot);

    let style_node = child(pic_node, "style");
    let PictureShapeProperties {
        stroke,
        shadow,
        inner_shadow,
        glow,
        soft_edge,
        reflection,
        scene3d,
        sp3d,
    } = resolve_picture_shape_properties(
        Some(sp_pr),
        style_node,
        slot.and_then(|s| s.layout.lookup_picture_properties(s.ph_type, s.ph_idx)),
        theme_source,
    );

    Some(PictureElement {
        id: own_cnv_pr(pic_node).and_then(|node| attr(&node, "id")),
        x: t.x,
        y: t.y,
        width: t.cx,
        height: t.cy,
        rotation: t.rot,
        flip_h: t.flip_h,
        flip_v: t.flip_v,
        image_path,
        mime_type,
        svg_image_path,
        intrinsic_width_px,
        intrinsic_height_px,
        stroke,
        fill: parse_fill(sp_pr, theme),
        prst_geom,
        prst_adjust,
        src_rect: parse_src_rect(blip_fill),
        fill_margin: None,
        alpha: None, /* alpha is baked by the ordered blip chain */
        // §20.1.8.23 `<a:duotone>` recolour, resolved through the slide's theme
        // palette with PowerPoint's linear tint. `None` ⇒ no effect.
        duotone: parse_blip_duotone(
            blip_fill,
            &PptxSchemeResolver { theme },
            ooxml_common::color::TintMode::PowerPointLinear,
        ),
        blip_effects: parse_picture_blip_effects(
            blip_fill,
            &PptxSchemeResolver { theme },
            ooxml_common::color::TintMode::PowerPointLinear,
            slide_part,
            rels,
        ),
        cust_geom,
        shadow,
        inner_shadow,
        glow,
        soft_edge,
        reflection,
        scene3d,
        sp3d,
        text_shape: None,
    })
}

/// Build a `PictureElement` for an OLE preview `<p:pic>` that carries NO
/// `<a:xfrm>` (so `parse_picture` returns None). The enclosing graphicFrame's
/// `Transform` supplies placement and size. Only the blip resolution is
/// borrowed from the ordinary picture path; every drawing decoration
/// (custGeom, effects, srcRect …) that requires an spPr xfrm is irrelevant for
/// an unstyled preview, so we keep them at their neutral defaults.
pub(crate) fn parse_ole_preview_picture(
    pic_node: roxmltree::Node<'_, '_>,
    gf: &Transform,
    slide_part: &str,
    rels: &HashMap<String, String>,
    theme: &HashMap<String, String>,
    zip: &mut PptxZip,
) -> Option<PictureElement> {
    if gf.cx == 0 || gf.cy == 0 {
        return None; // no drawable box
    }
    let blip_fill = child(pic_node, "blipFill")?;
    // Same blip resolution as the ordinary picture path (raster preferred, SVG
    // twin surfaced), shared via `resolve_blip_source`.
    let BlipSource {
        image_path,
        mime_type,
        intrinsic_width_px,
        intrinsic_height_px,
        svg_image_path,
    } = resolve_blip_source(blip_fill, slide_part, rels, zip)?;

    Some(PictureElement {
        id: own_cnv_pr(pic_node).and_then(|node| attr(&node, "id")),
        x: gf.x,
        y: gf.y,
        width: gf.cx,
        height: gf.cy,
        rotation: gf.rot,
        flip_h: gf.flip_h,
        flip_v: gf.flip_v,
        image_path,
        mime_type,
        svg_image_path,
        intrinsic_width_px,
        intrinsic_height_px,
        stroke: None,
        fill: None,
        prst_geom: None,
        prst_adjust: None,
        src_rect: parse_src_rect(blip_fill),
        fill_margin: None,
        alpha: None, /* alpha is baked by the ordered blip chain */
        duotone: parse_blip_duotone(
            blip_fill,
            &PptxSchemeResolver { theme },
            ooxml_common::color::TintMode::PowerPointLinear,
        ),
        blip_effects: parse_picture_blip_effects(
            blip_fill,
            &PptxSchemeResolver { theme },
            ooxml_common::color::TintMode::PowerPointLinear,
            slide_part,
            rels,
        ),
        cust_geom: None,
        shadow: None,
        inner_shadow: None,
        glow: None,
        soft_edge: None,
        reflection: None,
        scene3d: None,
        sp3d: None,
        text_shape: None,
    })
}

/// Decode (width, height) from raw PNG bytes by reading the IHDR chunk. Returns
/// None for non-PNG payloads or malformed data (unchanged semantics from the
/// former `png_size_from_data_url`, only the input is now raw bytes instead of
/// a base64 data URL).
pub(crate) fn png_size_from_bytes(bytes: &[u8]) -> Option<(u32, u32)> {
    if bytes.len() < 24 || &bytes[0..8] != b"\x89PNG\r\n\x1a\n" {
        return None;
    }
    let w = u32::from_be_bytes([bytes[16], bytes[17], bytes[18], bytes[19]]);
    let h = u32::from_be_bytes([bytes[20], bytes[21], bytes[22], bytes[23]]);
    Some((w, h))
}

// Keep picture and shape temporaries out of the recursive shape-tree frame.
#[inline(never)]
pub(crate) fn parse_pic_node(
    node: roxmltree::Node<'_, '_>,
    lph: &LayoutPlaceholders,
    slide_part: &str,
    rels: &HashMap<String, String>,
    zip: &mut PptxZip,
    theme_source: &(impl PptxThemeSource + ?Sized),
    out: &mut Vec<SlideElement>,
) {
    let theme = theme_source.colors();
    if let Some(media) = parse_media(node, slide_part, rels) {
        out.push(SlideElement::Media(media));
        return;
    }
    let ph_node = node
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "ph");
    let ph_type = ph_node
        .and_then(|ph| attr(&ph, "type"))
        .unwrap_or_else(|| "body".to_owned());
    let ph_idx = ph_node
        .and_then(|ph| attr(&ph, "idx"))
        .and_then(|s| s.parse::<u32>().ok())
        .filter(|idx| *idx != u32::MAX);
    let slot = ph_node.map(|_| PlaceholderSlot {
        layout: lph,
        ph_type: &ph_type,
        ph_idx,
    });
    if let Some(pic) = parse_picture_in_slot(node, slot, slide_part, rels, theme_source, zip) {
        out.push(SlideElement::Picture(pic));
    } else {
        // Placeholder pic: no xfrm in spPr — position comes from layout by_idx
        if let Some(idx) = ph_idx {
            if let Some(t) = lph.by_idx.get(&idx) {
                let blip_fill = child(node, "blipFill");
                let blip = blip_fill.and_then(|bf| child(bf, "blip"));
                let r_id = blip.and_then(|b| attr_r(&b, "embed"));
                if let Some(rid) = r_id {
                    if let Some(rel_target) = rels.get(&rid) {
                        let image_path = resolve_path(slide_part, rel_target);
                        if let Ok(image_bytes) = read_zip_head(zip, &image_path, 24) {
                            let mime_type = mime_from_ext(&image_path).to_owned();
                            let (intrinsic_width_px, intrinsic_height_px) =
                                match png_size_from_bytes(&image_bytes) {
                                    Some((w, h)) => (Some(w), Some(h)),
                                    None => (None, None),
                                };
                            // Microsoft 2016 SVG extension on the placeholder
                            // p:pic's blip — prefer the vector original.
                            let svg_image_path =
                                blip.and_then(|b| svg_blip_path(b, slide_part, rels, zip));
                            let PictureShapeProperties {
                                stroke,
                                shadow,
                                inner_shadow,
                                glow,
                                soft_edge,
                                reflection,
                                scene3d,
                                sp3d,
                            } = resolve_picture_shape_properties(
                                child(node, "spPr"),
                                child(node, "style"),
                                lph.lookup_picture_properties(&ph_type, Some(idx)),
                                theme_source,
                            );
                            let (prst_geom, prst_adjust, cust_geom) =
                                picture_geometry(child(node, "spPr"), t, slot);
                            out.push(SlideElement::Picture(PictureElement {
                                id: own_cnv_pr(node).and_then(|cnv| attr(&cnv, "id")),
                                x: t.x,
                                y: t.y,
                                width: t.cx,
                                height: t.cy,
                                rotation: t.rot,
                                flip_h: t.flip_h,
                                flip_v: t.flip_v,
                                image_path,
                                mime_type,
                                svg_image_path,
                                intrinsic_width_px,
                                intrinsic_height_px,
                                stroke,
                                fill: child(node, "spPr").and_then(|sp| parse_fill(sp, theme)),
                                prst_geom,
                                prst_adjust,
                                src_rect: blip_fill.and_then(parse_src_rect),
                                fill_margin: None,
                                alpha: None, /* alpha is baked by the ordered blip chain */
                                duotone: blip_fill.and_then(|bf| {
                                    parse_blip_duotone(
                                        bf,
                                        &PptxSchemeResolver { theme },
                                        ooxml_common::color::TintMode::PowerPointLinear,
                                    )
                                }),
                                blip_effects: blip_fill
                                    .map(|bf| {
                                        parse_picture_blip_effects(
                                            bf,
                                            &PptxSchemeResolver { theme },
                                            ooxml_common::color::TintMode::PowerPointLinear,
                                            slide_part,
                                            rels,
                                        )
                                    })
                                    .unwrap_or_default(),
                                cust_geom,
                                shadow,
                                inner_shadow,
                                glow,
                                soft_edge,
                                reflection,
                                scene3d,
                                sp3d,
                                text_shape: None,
                            }));
                        }
                    }
                }
            }
        }
    }
}

#[cfg(test)]
mod picture_property_resolution_tests {
    use super::*;
    use crate::master::InheritedShapeGeometry;
    use crate::master::{InheritedBlipFill, LayoutPlaceholders};
    use crate::shape::{parse_shape, parse_sp_tree_node};
    use crate::theme::PptxTheme;
    use ooxml_common::depth::DepthGuard;
    use std::io::{Cursor, Write};

    fn tiny_png() -> Vec<u8> {
        let mut bytes = Vec::new();
        bytes.extend_from_slice(b"\x89PNG\r\n\x1a\n");
        bytes.extend_from_slice(&[0, 0, 0, 13]);
        bytes.extend_from_slice(b"IHDR");
        bytes.extend_from_slice(&2u32.to_be_bytes());
        bytes.extend_from_slice(&2u32.to_be_bytes());
        bytes.extend_from_slice(&[8, 6, 0, 0, 0]);
        bytes.extend_from_slice(&[0, 0, 0, 0]);
        bytes
    }

    fn image_zip() -> PptxZip {
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            writer
                .start_file(
                    "ppt/media/image1.png",
                    zip::write::SimpleFileOptions::default(),
                )
                .unwrap();
            writer.write_all(&tiny_png()).unwrap();
            writer.finish().unwrap();
        }
        PptxZip::new(Cursor::new(bytes)).unwrap()
    }

    fn svg_only_image_zip() -> PptxZip {
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            writer
                .start_file(
                    "ppt/media/image2.svg",
                    zip::write::SimpleFileOptions::default(),
                )
                .unwrap();
            writer
                .write_all(br#"<svg xmlns="http://www.w3.org/2000/svg" width="2" height="2"><rect width="2" height="2" fill="none" stroke="none"/></svg>"#)
                .unwrap();
            writer.finish().unwrap();
        }
        PptxZip::new(Cursor::new(bytes)).unwrap()
    }

    fn theme_with_picture_style() -> crate::theme::PptxTheme {
        crate::theme::PptxTheme::from_xml(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:themeElements>
                <a:clrScheme name="Test"><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1></a:clrScheme>
                <a:fmtScheme name="Test">
                  <a:fillStyleLst/>
                  <a:lnStyleLst><a:ln w="22222"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
                  <a:effectStyleLst><a:effectStyle>
                    <a:effectLst><a:outerShdw blurRad="100" dist="200" dir="0"><a:srgbClr val="112233"/></a:outerShdw></a:effectLst>
                    <a:scene3d><a:camera prst="isometricLeftUp"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>
                    <a:sp3d prstMaterial="matte"/>
                  </a:effectStyle></a:effectStyleLst>
                  <a:bgFillStyleLst/>
                </a:fmtScheme>
              </a:themeElements>
            </a:theme>"#,
        )
    }

    fn run_tree_child(
        xml: &str,
        placeholders: &LayoutPlaceholders,
        theme: &(impl PptxThemeSource + ?Sized),
        zip: &mut PptxZip,
    ) -> PictureElement {
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut out = Vec::new();
        let rels = HashMap::from([("rIdImg".to_owned(), "../media/image1.png".to_owned())]);
        parse_sp_tree_node(
            doc.root_element(),
            placeholders,
            "ppt/slides/slide1.xml",
            &rels,
            &HashMap::new(),
            zip,
            theme,
            &mut out,
            false,
            None,
            DepthGuard::root(),
        );
        let SlideElement::Picture(picture) = out.pop().expect("picture output") else {
            panic!("expected PictureElement")
        };
        picture
    }

    fn assert_theme_properties(picture: &PictureElement) {
        assert_eq!(
            picture.stroke.as_ref().map(|stroke| stroke.width),
            Some(22_222)
        );
        assert_eq!(picture.shadow.as_ref().map(|shadow| shadow.dist), Some(200));
        assert_eq!(
            picture
                .scene3d
                .as_ref()
                .map(|scene| scene.camera.prst.as_str()),
            Some("isometricLeftUp")
        );
        assert_eq!(
            picture
                .sp3d
                .as_ref()
                .map(|surface| surface.prst_material.as_str()),
            Some("matte")
        );
    }

    #[test]
    fn normal_picture_and_blip_filled_shape_share_style_component_resolution() {
        let theme = theme_with_picture_style();
        let mut zip = image_zip();
        let ordinary = run_tree_child(
            r#"<p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <p:nvPicPr><p:cNvPr id="1" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
              <p:blipFill><a:blip r:embed="rIdImg"/></p:blipFill>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm></p:spPr>
              <p:style><a:lnRef idx="1"><a:srgbClr val="FFFFFF"/></a:lnRef>
                <a:effectRef idx="1"><a:srgbClr val="FFFFFF"/></a:effectRef></p:style>
            </p:pic>"#,
            &LayoutPlaceholders::default(),
            &theme,
            &mut zip,
        );
        assert_eq!(ordinary.id.as_deref(), Some("1"));
        assert_theme_properties(&ordinary);

        let mut zip = image_zip();
        let blip_shape = run_tree_child(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                           xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <p:nvSpPr><p:cNvPr id="2" name="Blip shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>
                <a:blipFill><a:blip r:embed="rIdImg"/><a:stretch/></a:blipFill></p:spPr>
              <p:style><a:lnRef idx="1"><a:srgbClr val="FFFFFF"/></a:lnRef>
                <a:effectRef idx="1"><a:srgbClr val="FFFFFF"/></a:effectRef></p:style>
            </p:sp>"#,
            &LayoutPlaceholders::default(),
            &theme,
            &mut zip,
        );
        assert_eq!(blip_shape.id.as_deref(), Some("2"));
        assert_theme_properties(&blip_shape);
    }

    /// Issue #2619: a `p:sp` painted by `a:blipFill` stays a picture (image,
    /// geometry clip, outline as before) and carries its text as a shape in
    /// the p:sp's own text frame, without a fill, outline or effects of its own.
    #[test]
    fn blip_filled_shape_keeps_its_text_in_a_text_shape() {
        let xml = r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <p:nvSpPr><p:cNvPr id="7" name="Card"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm rot="600000"><a:off x="100" y="200"/><a:ext cx="3000" cy="2000"/></a:xfrm>
            <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
            <a:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>
            <a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>
            <a:effectLst><a:glow rad="63500"><a:srgbClr val="00FF00"/></a:glow></a:effectLst></p:spPr>
          <p:txBody><a:bodyPr lIns="45720" anchor="ctr"><a:noAutofit/></a:bodyPr>
            <a:p><a:r><a:rPr lang="en-US"/><a:t>MARKER</a:t></a:r></a:p></p:txBody>
        </p:sp>"#;
        let mut zip = image_zip();
        let picture = run_tree_child(
            xml,
            &LayoutPlaceholders::default(),
            &PptxTheme::default(),
            &mut zip,
        );
        assert_eq!(picture.prst_geom.as_deref(), Some("roundRect"));
        assert!(picture.stroke.is_some());
        assert!(picture.glow.is_some());
        let text = picture.text_shape.expect("the p:sp text");
        assert_eq!(
            (text.x, text.y, text.width, text.height),
            (100, 200, 3000, 2000)
        );
        assert_eq!(text.rotation, 10.0);
        assert_eq!(text.geometry, "roundRect");
        assert_eq!(text.id.as_deref(), Some("7"));
        assert!(text.fill.is_none() && text.stroke.is_none() && text.glow.is_none());
        let body = text.text_body.expect("text body");
        assert_eq!(body.l_ins, 45720);
        assert_eq!(body.vertical_anchor, "ctr");
        assert!(matches!(
            &body.paragraphs[0].runs[0],
            TextRun::Text(run) if run.text == "MARKER"
        ));
    }

    /// ECMA-376 §20.1.8.58 `a:tile`, and a blipFill without a fill mode, which
    /// PowerPoint paints alike: an ordinary shape with a repeated image fill.
    #[test]
    fn tiled_blip_fill_stays_a_shape_fill() {
        for (mode, scale) in [
            (r#"<a:tile sx="50000" sy="50000" algn="tl"/>"#, Some(0.5)),
            ("", None),
        ] {
            let xml = format!(
                r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:nvSpPr><p:cNvPr id="7" name="Tiled"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3000" cy="2000"/></a:xfrm>
                    <a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>
                    <a:blipFill><a:blip r:embed="rIdImg"/>{mode}</a:blipFill></p:spPr>
                </p:sp>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let rels = HashMap::from([("rIdImg".to_owned(), "../media/image1.png".to_owned())]);
            let mut out = Vec::new();
            parse_sp_tree_node(
                doc.root_element(),
                &LayoutPlaceholders::default(),
                "ppt/slides/slide1.xml",
                &rels,
                &HashMap::new(),
                &mut image_zip(),
                &PptxTheme::default(),
                &mut out,
                false,
                None,
                DepthGuard::root(),
            );
            let Some(SlideElement::Shape(shape)) = out.pop() else {
                panic!("a tiled fill is not a picture: {mode}")
            };
            assert_eq!(shape.geometry, "ellipse");
            let Some(Fill::Image {
                image_path,
                tile: Some(tile),
                stretch: false,
                ..
            }) = shape.fill
            else {
                panic!("tiled image fill: {mode}")
            };
            assert_eq!(image_path, "ppt/media/image1.png");
            assert_eq!(tile.sx, scale);
        }
    }

    /// A picture placeholder without a geometry of its own is clipped to its
    /// layout slot's, with or without its own transform; its own prstGeom
    /// (`rect` too) replaces it.
    #[test]
    fn placeholder_picture_inherits_the_layout_geometry() {
        let mut placeholders = LayoutPlaceholders::default();
        placeholders.by_idx.insert(
            4,
            Transform {
                cx: 4000,
                cy: 3000,
                ..Default::default()
            },
        );
        let mut adjustments = [None; 8];
        adjustments[0] = Some(25000.0);
        placeholders.by_idx_geometry.insert(
            4,
            InheritedShapeGeometry {
                geometry: "roundRect".to_owned(),
                cust_geom: None,
                cust_geom_paint: None,
                cust_geom_text_rect: None,
                adjustments,
            },
        );
        let xfrm = r#"<a:xfrm><a:off x="1" y="2"/><a:ext cx="1000" cy="1000"/></a:xfrm>"#;
        let rect = format!(r#"{xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#);
        for (sp_pr, expected) in [
            ("", Some("roundRect")),
            (xfrm, Some("roundRect")),
            (&rect, None),
        ] {
            let xml = format!(
                r#"<p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:nvPicPr><p:cNvPr id="3" name="Picture"/><p:cNvPicPr/><p:nvPr><p:ph type="pic" idx="4"/></p:nvPr></p:nvPicPr>
                  <p:blipFill><a:blip r:embed="rIdImg"/><a:stretch/></p:blipFill><p:spPr>{sp_pr}</p:spPr>
                </p:pic>"#
            );
            let picture =
                run_tree_child(&xml, &placeholders, &PptxTheme::default(), &mut image_zip());
            assert_eq!(picture.prst_geom.as_deref(), expected, "{sp_pr}");
            assert_eq!(
                picture.prst_adjust,
                expected.map(|_| vec![25000]),
                "{sp_pr}"
            );
        }
    }

    /// A placeholder painted by its layout slot's picture keeps its own text,
    /// placed in the picture's (inherited) frame.
    #[test]
    fn placeholder_with_an_inherited_picture_keeps_its_text() {
        let mut placeholders = LayoutPlaceholders::default();
        placeholders.by_idx.insert(
            4,
            Transform {
                x: 500,
                y: 600,
                cx: 4000,
                cy: 3000,
                ..Default::default()
            },
        );
        placeholders.by_idx_blip_fill.insert(
            4,
            InheritedBlipFill {
                image_path: "ppt/media/image1.png".to_owned(),
                mime_type: "image/png".to_owned(),
                src_rect: None,
                fill_margin: None,
                alpha: None,
                duotone: None,
                blip_effects: Vec::new(),
            },
        );
        let xml = r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="4"/></p:nvPr></p:nvSpPr>
          <p:spPr/>
          <p:txBody><a:bodyPr/><a:p><a:r><a:t>MARKER</a:t></a:r></a:p></p:txBody>
        </p:sp>"#;
        let mut zip = image_zip();
        let picture = run_tree_child(xml, &placeholders, &PptxTheme::default(), &mut zip);
        assert_eq!(picture.image_path, "ppt/media/image1.png");
        let text = picture.text_shape.expect("the placeholder text");
        assert_eq!(
            (text.x, text.y, text.width, text.height),
            (500, 600, 4000, 3000)
        );
        assert_eq!(text.placeholder_idx, Some(4));
        assert!(text.fill.is_none());
    }

    /// Only the outline of a p:sp filled with a picture is centred, whatever
    /// a:ln@algn says.
    #[test]
    fn a_picture_outline_is_centred_for_a_filled_shape_only() {
        let blip = r#"<a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch>"#;
        for algn in ["", r#" algn="ctr""#, r#" algn="in""#] {
            let sp_pr = |fill: &str| {
                format!(
                    r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>{fill}<a:ln w="12700"{algn}><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></p:spPr>"#
                )
            };
            let ns = r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
            let shape = format!(
                r#"<p:sp {ns}><p:nvSpPr><p:cNvPr id="3" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>{}</p:sp>"#,
                sp_pr(&format!("<a:blipFill>{blip}</a:blipFill>"))
            );
            let picture = format!(
                r#"<p:pic {ns}><p:nvPicPr><p:cNvPr id="4" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>{blip}</p:blipFill>{}</p:pic>"#,
                sp_pr("")
            );
            for (xml, expected) in [(shape, Some("ctr")), (picture, None)] {
                let element = run_tree_child(
                    &xml,
                    &LayoutPlaceholders::default(),
                    &PptxTheme::default(),
                    &mut image_zip(),
                );
                let stroke = element.stroke.expect("the outline");
                assert_eq!(stroke.alignment.as_deref(), expected, "{algn}");
            }
        }
    }

    /// The text frame follows the group transform that maps the picture.
    #[test]
    fn picture_filled_shape_text_in_a_group_takes_the_group_transform() {
        let xml = r#"<p:grpSp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <p:nvGrpSpPr><p:cNvPr id="2" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr><a:xfrm><a:off x="3000000" y="2000000"/><a:ext cx="2000000" cy="2000000"/>
            <a:chOff x="0" y="0"/><a:chExt cx="1000000" cy="1000000"/></a:xfrm></p:grpSpPr>
          <p:sp><p:nvSpPr><p:cNvPr id="3" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm>
              <a:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>
            <p:txBody><a:bodyPr/><a:p><a:r><a:t>Caption</a:t></a:r></a:p></p:txBody></p:sp>
        </p:grpSp>"#;
        let mut zip = image_zip();
        let picture = run_tree_child(
            xml,
            &LayoutPlaceholders::default(),
            &PptxTheme::default(),
            &mut zip,
        );
        assert_eq!(
            (picture.x, picture.y, picture.width, picture.height),
            (3_000_000, 2_000_000, 2_000_000, 2_000_000)
        );
        let text = picture.text_shape.expect("the p:sp text");
        assert_eq!(
            (text.x, text.y, text.width, text.height),
            (3_000_000, 2_000_000, 2_000_000, 2_000_000)
        );
    }

    /// The picture of a stretched fill reaches beyond the shape by its
    /// `a:fillRect` (§20.1.8.30): the picture element shows the rest of it.
    #[test]
    fn picture_filled_shape_keeps_the_part_its_fill_rect_leaves() {
        let xml = r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <p:nvSpPr><p:cNvPr id="3" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>
            <a:blipFill><a:blip r:embed="rIdImg"/><a:srcRect/><a:stretch><a:fillRect l="-100000"/></a:stretch></a:blipFill></p:spPr></p:sp>"#;
        let mut zip = image_zip();
        let picture = run_tree_child(
            xml,
            &LayoutPlaceholders::default(),
            &PptxTheme::default(),
            &mut zip,
        );
        let src = picture.src_rect.expect("the source part");
        assert_eq!((src.l, src.t, src.r, src.b), (0.5, 0.0, 0.0, 0.0));
        assert!(picture.fill_margin.is_none());
    }

    /// An inset beside a cropped edge is a margin, not the cropped part.
    #[test]
    fn picture_filled_shape_keeps_the_margin_beside_its_crop() {
        let xml = r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <p:nvSpPr><p:cNvPr id="3" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>
            <a:blipFill><a:blip r:embed="rIdImg"/><a:srcRect l="50000"/><a:stretch><a:fillRect l="25000"/></a:stretch></a:blipFill></p:spPr></p:sp>"#;
        let mut zip = image_zip();
        let picture = run_tree_child(
            xml,
            &LayoutPlaceholders::default(),
            &PptxTheme::default(),
            &mut zip,
        );
        let margin = picture.fill_margin.expect("the left margin");
        assert_eq!(
            (margin.l, margin.t, margin.r, margin.b),
            (0.25, 0.0, 0.0, 0.0)
        );
    }

    /// The nested text shape is serialized with the `SlideElement` tag, as the
    /// TypeScript consumers of `ShapeElement` require.
    #[test]
    fn picture_filled_shape_text_serializes_as_a_tagged_shape() {
        let xml = r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <p:nvSpPr><p:cNvPr id="3" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>
            <a:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>
          <p:txBody><a:bodyPr/><a:p><a:r><a:t>Caption</a:t></a:r></a:p></p:txBody></p:sp>"#;
        let mut zip = image_zip();
        let picture = run_tree_child(
            xml,
            &LayoutPlaceholders::default(),
            &PptxTheme::default(),
            &mut zip,
        );
        let json = serde_json::to_value(SlideElement::Picture(picture)).unwrap();
        assert_eq!(json["type"], "picture");
        assert_eq!(json["textShape"]["type"], "shape");
        assert_eq!(json["textShape"]["width"], 1000);
    }

    /// The markdown projection keeps the text of a picture-filled p:sp.
    #[test]
    fn picture_filled_shape_text_is_in_the_markdown_projection() {
        let xml = r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <p:nvSpPr><p:cNvPr id="3" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>
            <a:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>
          <p:txBody><a:bodyPr/><a:p><a:r><a:t>Caption</a:t></a:r></a:p></p:txBody></p:sp>"#;
        let mut zip = image_zip();
        let picture = run_tree_child(
            xml,
            &LayoutPlaceholders::default(),
            &PptxTheme::default(),
            &mut zip,
        );
        let mut out = ooxml_common::markdown::MarkdownWriter::new(u64::MAX);
        crate::markdown::render_element_md(&SlideElement::Picture(picture), &mut out);
        assert!(out.into_string().contains("Caption"));
    }

    /// ECMA-376 §20.1.9.22: a custGeom `a:rect` is in the coordinate space of
    /// the shape as drawn. A slide placeholder that inherits a 4-inch layout
    /// geometry but sets its own 2-inch `a:xfrm` resolves the layout's literal
    /// `r="1828800"` (2 in) against 2 in: the whole frame, not half of it.
    #[test]
    fn inherited_custom_text_rect_resolves_against_the_slide_extent() {
        let layout = r#"<p:spPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="t" r="1828800" b="b"/><a:pathLst><a:path w="1" h="1"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="1" y="1"/></a:lnTo></a:path></a:pathLst></a:custGeom></p:spPr>"#;
        let layout_doc = roxmltree::Document::parse(layout).unwrap();
        let mut lph = LayoutPlaceholders::default();
        lph.by_idx_geometry.insert(
            1,
            InheritedShapeGeometry::from_sp_pr(layout_doc.root_element(), 3657600.0, 914400.0)
                .unwrap(),
        );
        let slide_shape = |cx: i64| {
            let xml = format!(
                r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="914400"/></a:xfrm></p:spPr>
              <p:txBody><a:bodyPr/><a:p><a:r><a:t>Body</a:t></a:r></a:p></p:txBody></p:sp>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            parse_shape(
                doc.root_element(),
                &lph,
                &PptxTheme::default(),
                &HashMap::new(),
                "ppt/slides/slide1.xml",
                None,
                &mut image_zip(),
            )
            .unwrap()
        };
        let resized = slide_shape(1828800);
        assert_eq!(resized.geometry, "custGeom");
        assert_eq!(resized.cust_geom_text_rect, None);
        assert_eq!(
            slide_shape(3657600).cust_geom_text_rect,
            Some([0.0, 0.0, 0.5, 1.0])
        );
    }

    /// The text frame inputs of the caption (geometry, adjustments, custom
    /// paths and text rectangle) are those of an ordinary `p:sp` with the same
    /// geometry, for a custGeom whose `a:rect` (§20.1.9.22) is the lower-right
    /// quarter and for a preset with its own text rectangle (§20.1.9.21).
    #[test]
    fn picture_filled_shape_text_frame_inputs_match_an_ordinary_shape() {
        let cust = r#"<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="hc" t="vc" r="r" b="b"/><a:pathLst><a:path w="3000" h="2000"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="3000" y="0"/></a:lnTo><a:lnTo><a:pt x="3000" y="2000"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>"#;
        let arrow = r#"<a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 30000"/><a:gd name="adj2" fmla="val 70000"/></a:avLst></a:prstGeom>"#;
        let blip = r#"<a:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>"#;
        for geometry in [cust, arrow] {
            let xml = format!(
                r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <p:nvSpPr><p:cNvPr id="3" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="1000" y="2000"/><a:ext cx="3000" cy="2000"/></a:xfrm>{geometry}{blip}</p:spPr>
              <p:txBody><a:bodyPr/><a:p><a:r><a:t>Caption</a:t></a:r></a:p></p:txBody></p:sp>"#
            );
            let picture = run_tree_child(
                &xml,
                &LayoutPlaceholders::default(),
                &PptxTheme::default(),
                &mut image_zip(),
            );
            let text = picture.text_shape.expect("plain 2-D text is admitted");
            let ordinary_xml = xml.replace(blip, "<a:noFill/>");
            let doc = roxmltree::Document::parse(&ordinary_xml).unwrap();
            let ordinary = parse_shape(
                doc.root_element(),
                &LayoutPlaceholders::default(),
                &PptxTheme::default(),
                &HashMap::new(),
                "ppt/slides/slide1.xml",
                None,
                &mut image_zip(),
            )
            .unwrap();
            let frame = |shape: &ShapeElement| {
                serde_json::json!({
                    "geometry": shape.geometry,
                    "adj": shape.adj,
                    "adj2": shape.adj2,
                    "custGeom": shape.cust_geom,
                    "custGeomTextRect": shape.cust_geom_text_rect,
                    "textRect": shape.text_rect,
                    "box": [shape.x, shape.y, shape.width, shape.height],
                    "textBody": shape.text_body,
                })
            };
            assert_eq!(frame(&text), frame(&ordinary));
            if geometry == cust {
                assert_eq!(text.cust_geom_text_rect, Some([0.5, 0.5, 1.0, 1.0]));
            }
        }
    }

    /// A title placeholder painted by a picture fill keeps its text as the
    /// slide heading, and the body skips it as for any title.
    #[test]
    fn picture_filled_title_is_the_markdown_heading() {
        for ph in ["title", "ctrTitle"] {
            let xml = format!(
                r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <p:nvSpPr><p:cNvPr id="3" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="{ph}"/></p:nvPr></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>
                <a:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>
              <p:txBody><a:bodyPr/><a:p><a:r><a:t>Picture title</a:t></a:r></a:p></p:txBody></p:sp>"#
            );
            let picture = run_tree_child(
                &xml,
                &LayoutPlaceholders::default(),
                &PptxTheme::default(),
                &mut image_zip(),
            );
            let elements = [SlideElement::Picture(picture)];
            assert_eq!(
                crate::markdown::elements_title_md(&elements).as_deref(),
                Some("Picture title"),
                "{ph}"
            );
            let mut out = ooxml_common::markdown::MarkdownWriter::new(u64::MAX);
            crate::markdown::render_element_md(&elements[0], &mut out);
            assert!(!out.into_string().contains("Picture title"), "{ph}");
        }
    }

    /// A picture inherited from a layout slot takes that slot's camera; with a
    /// camera the text is declined and the picture is as without text.
    #[test]
    fn picture_filled_placeholder_with_an_inherited_camera_declines_its_text() {
        let property_xml = roxmltree::Document::parse(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:spPr><a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="2700000" rev="0"/></a:camera>
                <a:lightRig rig="threePt" dir="t"/></a:scene3d></p:spPr>
            </p:sp>"#,
        )
        .unwrap();
        let properties = resolve_picture_shape_properties(
            child(property_xml.root_element(), "spPr"),
            None,
            None,
            &HashMap::new(),
        );
        let mut placeholders = LayoutPlaceholders::default();
        placeholders.by_idx.insert(
            10,
            Transform {
                cx: 4000,
                cy: 3000,
                ..Default::default()
            },
        );
        placeholders.by_idx_blip_fill.insert(
            10,
            InheritedBlipFill {
                image_path: "ppt/media/image1.png".to_owned(),
                mime_type: "image/png".to_owned(),
                src_rect: None,
                fill_margin: None,
                alpha: None,
                duotone: None,
                blip_effects: Vec::new(),
            },
        );
        placeholders
            .by_idx_picture_properties
            .insert(10, properties);
        let xml = r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
          <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="10"/></p:nvPr></p:nvSpPr>
          <p:spPr/>
          <p:txBody><a:bodyPr/><a:p><a:r><a:t>Caption</a:t></a:r></a:p></p:txBody>
        </p:sp>"#;
        let mut zip = image_zip();
        let picture = run_tree_child(xml, &placeholders, &PptxTheme::default(), &mut zip);
        let camera = |scene: Option<&Scene3d>| {
            scene.map(|scene| {
                (
                    scene.camera.prst.clone(),
                    scene.camera.rot.as_ref().map(|rot| rot.lon),
                )
            })
        };
        assert_eq!(
            camera(picture.scene3d.as_ref()),
            Some(("orthographicFront".to_owned(), Some(45.0)))
        );
        assert_declined(xml, &placeholders);
    }

    /// The picture a declined text leaves: no text shape, and the element is
    /// the one the same `p:sp` without text gives (the picture as on main).
    fn assert_declined(xml: &str, placeholders: &LayoutPlaceholders) {
        let start = xml.find("<p:txBody>").expect("a text body");
        let end = xml.find("</p:txBody>").expect("a text body") + "</p:txBody>".len();
        let textless = format!(
            "{}<p:txBody><a:bodyPr/><a:p/></p:txBody>{}",
            &xml[..start],
            &xml[end..]
        );
        let picture = run_tree_child(xml, placeholders, &PptxTheme::default(), &mut image_zip());
        assert!(picture.text_shape.is_none());
        let plain = run_tree_child(
            &textless,
            placeholders,
            &PptxTheme::default(),
            &mut image_zip(),
        );
        assert_eq!(
            serde_json::to_value(SlideElement::Picture(picture)).unwrap(),
            serde_json::to_value(SlideElement::Picture(plain)).unwrap()
        );
    }

    fn picture_filled_card(sp_pr_extra: &str, xfrm_attrs: &str, body: &str) -> String {
        format!(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
          <p:nvSpPr><p:cNvPr id="3" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm{xfrm_attrs}><a:off x="1000" y="2000"/><a:ext cx="3000" cy="2000"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            <a:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>{sp_pr_extra}</p:spPr>
          <p:txBody><a:bodyPr/>{body}</p:txBody>
        </p:sp>"#
        )
    }

    const CAPTION: &str = "<a:p><a:r><a:rPr lang=\"en-US\"/><a:t>Caption</a:t></a:r></a:p>";
    const CAMERA: &str = r#"<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="2700000" rev="0"/></a:camera><a:lightRig rig="threePt" dir="t"/></a:scene3d>"#;

    /// Equations, picture bullets (own, list style or inherited) and 3-D
    /// cameras (own, or with a flip) decline the text.
    #[test]
    fn picture_filled_shape_text_declines_math_picture_bullets_and_cameras() {
        let none = LayoutPlaceholders::default();
        let math = "<a:p><a:r><a:t>Area </a:t></a:r><a14:m><m:oMathPara><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara></a14:m></a:p>";
        assert_declined(&picture_filled_card("", "", math), &none);
        let bare_math =
            "<a:p><a:r><a:t>Area </a:t></a:r><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a:p>";
        assert_declined(&picture_filled_card("", "", bare_math), &none);
        let own_bullet = r#"<a:p><a:pPr marL="342900" indent="-342900"><a:buBlip><a:blip r:embed="rIdImg"/></a:buBlip></a:pPr><a:r><a:t>Item</a:t></a:r></a:p>"#;
        assert_declined(&picture_filled_card("", "", own_bullet), &none);
        let list_style_bullet = r#"<a:lstStyle><a:lvl1pPr><a:buBlip><a:blip r:embed="rIdImg"/></a:buBlip></a:lvl1pPr></a:lstStyle><a:p><a:r><a:t>Item</a:t></a:r></a:p>"#;
        assert_declined(&picture_filled_card("", "", list_style_bullet), &none);
        assert_declined(&picture_filled_card(CAMERA, "", CAPTION), &none);
        assert_declined(
            &picture_filled_card(CAMERA, r#" flipH="1""#, CAPTION),
            &none,
        );
        assert_declined(
            &picture_filled_card(CAMERA, r#" flipH="1" rot="1200000""#, CAPTION),
            &none,
        );
    }

    /// A picture bullet the placeholder's list levels supply declines the text.
    #[test]
    fn picture_filled_placeholder_with_an_inherited_picture_bullet_declines_its_text() {
        let mut placeholders = LayoutPlaceholders::default();
        let mut levels: crate::text::LevelBullets = Default::default();
        levels[0].marker = Some(crate::text::BuMarker::Blip {
            image_path: "ppt/media/image1.png".to_owned(),
            mime_type: "image/png".to_owned(),
        });
        placeholders.by_idx_level_bullets.insert(10, levels);
        let xml = r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="10"/></p:nvPr></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="1000" y="2000"/><a:ext cx="3000" cy="2000"/></a:xfrm>
            <a:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>
          <p:txBody><a:bodyPr/><a:p><a:r><a:t>Item</a:t></a:r></a:p></p:txBody>
        </p:sp>"#;
        // The cascade resolves the inherited marker onto the paragraph.
        let mut zip = image_zip();
        let doc = roxmltree::Document::parse(xml).unwrap();
        let rels = HashMap::from([("rIdImg".to_owned(), "../media/image1.png".to_owned())]);
        let shape = parse_shape(
            doc.root_element(),
            &placeholders,
            &PptxTheme::default(),
            &rels,
            "ppt/slides/slide1.xml",
            None,
            &mut zip,
        )
        .unwrap();
        assert!(matches!(
            shape.text_body.as_ref().unwrap().paragraphs[0].bullet,
            Bullet::Blip { .. }
        ));
        assert_declined(xml, &placeholders);
    }

    /// Flip and rotation without a camera are plain 2-D text: the caption is
    /// the text of an ordinary shape with the same xfrm.
    #[test]
    fn picture_filled_shape_text_with_flip_and_rotation_matches_an_ordinary_shape() {
        let xml = picture_filled_card("", r#" flipH="1" rot="1200000""#, CAPTION);
        let picture = run_tree_child(
            &xml,
            &LayoutPlaceholders::default(),
            &PptxTheme::default(),
            &mut image_zip(),
        );
        let text = picture.text_shape.expect("plain 2-D text is admitted");
        let ordinary_xml = xml.replace(
            r#"<a:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>"#,
            "<a:noFill/>",
        );
        let doc = roxmltree::Document::parse(&ordinary_xml).unwrap();
        let ordinary = parse_shape(
            doc.root_element(),
            &LayoutPlaceholders::default(),
            &PptxTheme::default(),
            &HashMap::new(),
            "ppt/slides/slide1.xml",
            None,
            &mut image_zip(),
        )
        .unwrap();
        assert_eq!(
            (
                text.x,
                text.y,
                text.width,
                text.height,
                text.rotation,
                text.flip_h,
                text.flip_v
            ),
            (
                ordinary.x,
                ordinary.y,
                ordinary.width,
                ordinary.height,
                ordinary.rotation,
                ordinary.flip_h,
                ordinary.flip_v
            )
        );
        assert_eq!((text.rotation, text.flip_h), (20.0, true));
        assert_eq!(
            serde_json::to_value(&text.text_body).unwrap(),
            serde_json::to_value(&ordinary.text_body).unwrap()
        );
        assert_eq!(text.geometry, ordinary.geometry);
    }

    /// Without text the picture is exactly the picture it was.
    #[test]
    fn blip_filled_shape_without_text_has_no_text_shape() {
        let xml = r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <p:nvSpPr><p:cNvPr id="7" name="Card"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3000" cy="2000"/></a:xfrm>
            <a:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>
          <p:txBody><a:bodyPr/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>
        </p:sp>"#;
        let mut zip = image_zip();
        let picture = run_tree_child(
            xml,
            &LayoutPlaceholders::default(),
            &PptxTheme::default(),
            &mut zip,
        );
        assert!(picture.text_shape.is_none());
    }

    #[test]
    fn blip_filled_shape_uses_svg_when_the_raster_fallback_part_is_missing() {
        let doc = roxmltree::Document::parse(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                           xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                           xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">
              <p:nvSpPr><p:cNvPr id="7" name="SVG shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>
                <a:blipFill><a:blip r:embed="rIdMissingRaster"><a:extLst>
                  <a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">
                    <asvg:svgBlip r:embed="rIdSvg"/>
                  </a:ext>
                </a:extLst></a:blip><a:stretch/></a:blipFill></p:spPr>
              <p:style><a:fillRef idx="1"><a:srgbClr val="000000"/></a:fillRef></p:style>
            </p:sp>"#,
        )
        .unwrap();
        let rels = HashMap::from([
            (
                "rIdMissingRaster".to_owned(),
                "../media/missing.png".to_owned(),
            ),
            ("rIdSvg".to_owned(), "../media/image2.svg".to_owned()),
        ]);
        let mut zip = svg_only_image_zip();
        let mut out = Vec::new();

        parse_sp_tree_node(
            doc.root_element(),
            &LayoutPlaceholders::default(),
            "ppt/slides/slide1.xml",
            &rels,
            &HashMap::new(),
            &mut zip,
            &PptxTheme::default(),
            &mut out,
            false,
            None,
            DepthGuard::root(),
        );

        let SlideElement::Picture(picture) = out.pop().expect("picture output") else {
            panic!("the surviving SVG must not fall through to the black shape-style fill")
        };
        assert_eq!(picture.image_path, "ppt/media/image2.svg");
        assert_eq!(picture.mime_type, "image/svg+xml");
        assert_eq!(
            picture.svg_image_path.as_deref(),
            Some("ppt/media/image2.svg")
        );
        assert!(picture.stroke.is_none());
    }

    #[test]
    fn unresolved_blip_filled_shape_does_not_fall_back_to_the_style_fill() {
        let doc = roxmltree::Document::parse(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                           xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <p:nvSpPr><p:cNvPr id="8" name="Missing image"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>
                <a:blipFill><a:blip r:embed="rIdMissing"/></a:blipFill></p:spPr>
              <p:style><a:fillRef idx="1"><a:srgbClr val="000000"/></a:fillRef></p:style>
            </p:sp>"#,
        )
        .unwrap();
        let rels = HashMap::from([("rIdMissing".to_owned(), "../media/missing.png".to_owned())]);
        let mut zip = svg_only_image_zip();
        let mut out = Vec::new();

        parse_sp_tree_node(
            doc.root_element(),
            &LayoutPlaceholders::default(),
            "ppt/slides/slide1.xml",
            &rels,
            &HashMap::new(),
            &mut zip,
            &PptxTheme::default(),
            &mut out,
            false,
            None,
            DepthGuard::root(),
        );

        let SlideElement::Shape(shape) = out.pop().expect("shape output") else {
            panic!("an unresolved image fill must preserve the non-image shape properties")
        };
        assert!(matches!(shape.fill, Some(Fill::None)));
        assert!(shape.stroke.is_none());
    }

    #[test]
    fn inherited_blip_shape_and_transformless_picture_retain_layout_effects() {
        let property_xml = roxmltree::Document::parse(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:spPr><a:ln w="33333"><a:solidFill><a:srgbClr val="445566"/></a:solidFill></a:ln>
                <a:effectLst><a:outerShdw blurRad="500" dist="700" dir="0"><a:srgbClr val="112233"/></a:outerShdw></a:effectLst>
                <a:scene3d><a:camera prst="perspectiveFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>
                <a:sp3d prstMaterial="plastic"/>
              </p:spPr>
            </p:sp>"#,
        )
        .unwrap();
        let properties = resolve_picture_shape_properties(
            child(property_xml.root_element(), "spPr"),
            None,
            None,
            &HashMap::new(),
        );
        let transform = Transform {
            cx: 1000,
            cy: 1000,
            ..Default::default()
        };
        let inherited_blip = InheritedBlipFill {
            image_path: "ppt/media/image1.png".to_owned(),
            mime_type: "image/png".to_owned(),
            src_rect: None,
            fill_margin: None,
            alpha: None,
            duotone: None,
            blip_effects: Vec::new(),
        };
        let mut placeholders = LayoutPlaceholders::default();
        placeholders.by_idx.insert(9, transform);
        placeholders.by_idx_blip_fill.insert(9, inherited_blip);
        placeholders.by_idx_picture_properties.insert(9, properties);

        let assert_inherited = |picture: &PictureElement| {
            assert_eq!(
                picture.stroke.as_ref().map(|stroke| stroke.width),
                Some(33_333)
            );
            assert_eq!(picture.shadow.as_ref().map(|shadow| shadow.dist), Some(700));
            assert_eq!(
                picture
                    .scene3d
                    .as_ref()
                    .map(|scene| scene.camera.prst.as_str()),
                Some("perspectiveFront")
            );
            assert_eq!(
                picture
                    .sp3d
                    .as_ref()
                    .map(|surface| surface.prst_material.as_str()),
                Some("plastic")
            );
        };

        let mut zip = image_zip();
        let inherited_shape = run_tree_child(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                           xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:nvSpPr><p:cNvPr id="3" name="Inherited"/><p:cNvSpPr/><p:nvPr><p:ph type="pic" idx="9"/></p:nvPr></p:nvSpPr>
              <p:spPr/>
            </p:sp>"#,
            &placeholders,
            &HashMap::new(),
            &mut zip,
        );
        assert_inherited(&inherited_shape);

        let mut zip = image_zip();
        let placeholder_picture = run_tree_child(
            r#"<p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <p:nvPicPr><p:cNvPr id="4" name="Placeholder"/><p:cNvPicPr/><p:nvPr><p:ph type="pic" idx="9"/></p:nvPr></p:nvPicPr>
              <p:blipFill><a:blip r:embed="rIdImg"/></p:blipFill><p:spPr/>
            </p:pic>"#,
            &placeholders,
            &HashMap::new(),
            &mut zip,
        );
        assert_inherited(&placeholder_picture);
    }

    #[test]
    fn explicit_effect_ref_clears_inherited_3d_components() {
        let inherited_xml = roxmltree::Document::parse(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:spPr><a:scene3d><a:camera prst="perspectiveFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>
                <a:sp3d prstMaterial="plastic"/></p:spPr>
            </p:sp>"#,
        )
        .unwrap();
        let inherited = resolve_picture_shape_properties(
            child(inherited_xml.root_element(), "spPr"),
            None,
            None,
            &HashMap::new(),
        );
        let slide_xml = roxmltree::Document::parse(
            r#"<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:spPr/><p:style><a:effectRef idx="0"/></p:style>
            </p:sp>"#,
        )
        .unwrap();
        let resolved = resolve_picture_shape_properties(
            child(slide_xml.root_element(), "spPr"),
            child(slide_xml.root_element(), "style"),
            Some(inherited),
            &HashMap::new(),
        );
        assert!(resolved.scene3d.is_none());
        assert!(resolved.sp3d.is_none());
    }
}
