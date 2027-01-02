//! DrawingML group shapes (`wpg:wgp`): child transforms, pictures and shapes.
use super::*;

/// Expand a wp:wgp group into individual ImageRun entries.
/// Each pic child gets page-relative coordinates: group anchor origin + child offset within group.
#[allow(clippy::too_many_arguments)]
#[cfg(test)]
fn parse_wgp_images(
    wgp: roxmltree::Node,
    media_map: &HashMap<String, String>,
    theme: &ThemeColors,
    anchor_pos_x: f64,
    x_from_margin: bool,
    anchor_pos_y: f64,
    y_from_para: bool,
    anchor_meta: &AnchorMeta,
) -> Vec<ImageRun> {
    let group_metadata = anchor_group_metadata_index(wgp);
    parse_wgp_images_with_metadata(
        wgp,
        media_map,
        theme,
        anchor_pos_x,
        x_from_margin,
        anchor_pos_y,
        y_from_para,
        anchor_meta,
        &group_metadata,
        DepthGuard::root(),
    )
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_wgp_images_with_metadata(
    wgp: roxmltree::Node,
    media_map: &HashMap<String, String>,
    theme: &ThemeColors,
    anchor_pos_x: f64,
    x_from_margin: bool,
    anchor_pos_y: f64,
    y_from_para: bool,
    anchor_meta: &AnchorMeta,
    group_metadata: &AnchorGroupMetadataIndex,
    depth: DepthGuard,
) -> Vec<ImageRun> {
    // Pictures inside a wpg group live in the group's child coordinate space and
    // must be mapped to page space through the cumulative transform of every
    // group on the path from the wgp down to the pic (ECMA-376 §20.1.7.5/.6),
    // exactly like parse_wgp_shapes. The base transform is the outermost wgp's
    // own grpSpPr/xfrm (chOff/chExt → off/ext); nested wpg:grpSp groups compose
    // their transforms on top as we descend. (The old code applied only each
    // pic's own offset, ignoring both the group's scale/offset and any nested
    // grpSp transform, mis-placing/mis-sizing grouped pictures.)
    let base = match group_xfrm(wgp) {
        Some(x) => compose_group_xfrm(GroupTransform::IDENTITY, x),
        None => GroupTransform::IDENTITY,
    };
    let mut results = Vec::new();
    walk_group_images(
        wgp,
        base,
        media_map,
        theme,
        anchor_pos_x,
        x_from_margin,
        anchor_pos_y,
        y_from_para,
        anchor_meta,
        group_metadata,
        depth,
        &mut results,
    );
    results
}

/// Recursively walk the element children of a group (`wpg:wgp` or nested
/// `wpg:grpSp`), composing each nested grpSp's transform into `xform` before
/// descending, and emit an `ImageRun` for every `pic:pic` using the cumulative
/// transform. Mirror image of `walk_group_children` (shapes); pre-order
/// preserves document order.
#[allow(clippy::too_many_arguments)]
fn walk_group_images(
    group: roxmltree::Node,
    xform: GroupTransform,
    media_map: &HashMap<String, String>,
    theme: &ThemeColors,
    anchor_pos_x: f64,
    x_from_margin: bool,
    anchor_pos_y: f64,
    y_from_para: bool,
    anchor_meta: &AnchorMeta,
    group_metadata: &AnchorGroupMetadataIndex,
    depth: DepthGuard,
    results: &mut Vec<ImageRun>,
) {
    for child in group.children().filter(|n| n.is_element()) {
        // §20.1.2.2.8 — skip a hidden group member (pic / nested grpSp).
        if matches!(child.tag_name().name(), "pic" | "grpSp")
            && ooxml_common::drawing::drawing_node_hidden(child)
        {
            continue;
        }
        match child.tag_name().name() {
            "pic" => {
                if let Some(img) = parse_group_pic(
                    child,
                    xform,
                    media_map,
                    theme,
                    anchor_pos_x,
                    x_from_margin,
                    anchor_pos_y,
                    y_from_para,
                    anchor_meta,
                    group_metadata.get(&child.range().start),
                ) {
                    results.push(img);
                }
            }
            "grpSp" => {
                let Some(depth) = depth.descend() else {
                    return;
                };
                let child_xform = match group_xfrm(child) {
                    Some(x) => compose_group_xfrm(xform, x),
                    None => xform,
                };
                walk_group_images(
                    child,
                    child_xform,
                    media_map,
                    theme,
                    anchor_pos_x,
                    x_from_margin,
                    anchor_pos_y,
                    y_from_para,
                    anchor_meta,
                    group_metadata,
                    depth,
                    results,
                );
            }
            _ => {}
        }
    }
}

/// Build an `ImageRun` for a single `pic:pic` inside a group, mapping its
/// spPr/xfrm off (position) and ext (size) from the immediate group's child
/// coordinate space to page space via the cumulative transform `xform`. The
/// position/size math matches `parse_wsp_shape`:
///   width_pt    = cx * scale_x / EMU_PER_PT
///   anchor_x_pt = anchor_pos_x + xform.off_x_pt + ox * scale_x / EMU_PER_PT
#[allow(clippy::too_many_arguments)]
fn parse_group_pic(
    pic: roxmltree::Node,
    xform: GroupTransform,
    media_map: &HashMap<String, String>,
    theme: &ThemeColors,
    anchor_pos_x: f64,
    x_from_margin: bool,
    anchor_pos_y: f64,
    y_from_para: bool,
    anchor_meta: &AnchorMeta,
    group_metadata: Option<&AnchorGroupMetadata>,
) -> Option<ImageRun> {
    // Position and size come from the pic's spPr > a:xfrm (child-coord EMU).
    let sp_pr = pic.children().find(|n| n.tag_name().name() == "spPr")?;
    let xfrm = sp_pr.children().find(|n| n.tag_name().name() == "xfrm")?;
    let off = xfrm.children().find(|n| n.tag_name().name() == "off")?;
    let ext = xfrm.children().find(|n| n.tag_name().name() == "ext")?;
    let ox = off
        .attribute("x")
        .and_then(|v| v.parse::<f64>().ok())
        .unwrap_or(0.0);
    let oy = off
        .attribute("y")
        .and_then(|v| v.parse::<f64>().ok())
        .unwrap_or(0.0);
    let cx = ext
        .attribute("cx")
        .and_then(|v| v.parse::<f64>().ok())
        .unwrap_or(0.0);
    let cy = ext
        .attribute("cy")
        .and_then(|v| v.parse::<f64>().ok())
        .unwrap_or(0.0);
    let leaf_rotation = xfrm
        .attribute("rot")
        .and_then(|value| value.parse::<f64>().ok())
        .unwrap_or(0.0)
        / 60000.0;
    let leaf_flip_h = attr_flag(&xfrm, "flipH") == Some(true);
    let leaf_flip_v = attr_flag(&xfrm, "flipV") == Some(true);
    let mapped = xform.apply_rect(DrawingRect {
        x: ox,
        y: oy,
        width: cx,
        height: cy,
        rotation_degrees: leaf_rotation,
        flip_h: leaf_flip_h,
        flip_v: leaf_flip_v,
    });

    if cx <= 0.0 || cy <= 0.0 {
        return None;
    }

    // Find the blip inside this pic.
    let blip = pic.descendants().find(|n| n.tag_name().name() == "blip")?;
    // Microsoft 2016 SVG extension (see parse_inline_drawing): prefer the vector
    // original, keep the raster as the `image_path` fallback, and never drop an
    // svg-only picture.
    let (image_path, mime_type, svg_image_path) = resolve_blip_urls(blip, media_map)?;
    // ECMA-376 §20.1.8.55 — source-rectangle crop (sibling of <a:blip> under
    // <pic:blipFill>), shared with the inline/anchor paths.
    // The shared parsers take the `<*:blipFill>` (the blip's parent).
    let src_rect = blip.parent().and_then(parse_src_rect);
    // §20.1.8.23 duotone recolour, resolved through the document theme.
    let duotone = blip
        .parent()
        .and_then(|bf| parse_blip_duotone_docx(bf, theme));
    let blip_effects = blip
        .parent()
        .map(|bf| parse_blip_effects_docx(bf, theme, media_map))
        .unwrap_or_default();
    // §20.1.8.6 alphaModFix opacity (fraction, or None when opaque).
    let alpha = None; // Ordered blip effects bake alpha exactly once.

    // Parse a:clrChange if present — used to make a specific color transparent.
    // clrFrom specifies the source color; clrTo with alpha=0 means replace with transparent.
    let color_replace_from = blip
        .children()
        .find(|n| n.tag_name().name() == "clrChange")
        .and_then(|cc| cc.children().find(|n| n.tag_name().name() == "clrFrom"))
        .and_then(|cf| cf.children().find(|n| n.tag_name().name() == "srgbClr"))
        .and_then(|clr| clr.attribute("val").map(|v| v.to_uppercase()));

    Some(ImageRun {
        inline_object_font_facts: None,
        inline_position: None,
        inline_object_origin: None,
        inline_effect_extent: None,
        image_path,
        mime_type,
        svg_image_path,
        src_rect,
        width_pt: mapped.width / 12700.0,
        height_pt: mapped.height / 12700.0,
        rotation: mapped.rotation_degrees,
        flip_h: mapped.flip_h,
        flip_v: mapped.flip_v,
        anchor: true,
        // Map the pic offset through the group chain, then add the page-space
        // anchor offset of the whole group.
        anchor_x_pt: anchor_pos_x + mapped.x / 12700.0,
        anchor_y_pt: anchor_pos_y + mapped.y / 12700.0,
        anchor_x_from_margin: x_from_margin,
        anchor_y_from_para: y_from_para,
        color_replace_from,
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
        // wgp child images are positioned by the group transform chain:
        // anchor_x_pt / anchor_y_pt already carry the full page-absolute
        // position (group page offset + the child's scaled in-group offset).
        // The wgp ShapeRun path differs — it leaves the within-group offset in
        // anchor_x_pt and lets resolveShapeBox center the GROUP via
        // groupWidthPt — but ImageRun carries no group dimensions, so honoring
        // align here would double-count the offset. Leave align unset; group
        // align (if any) is already baked into anchor_x_pt by parse_wgp_images.
        anchor_x_align: None,
        anchor_y_align: None,
        // For wgp child images, relativeFrom is similarly baked into the
        // already-page-absolute anchor_*_pt by the group transform chain.
        // Leave None so the renderer doesn't double-resolve the container.
        anchor_x_relative_from: None,
        anchor_y_relative_from: None,
        anchor_acquisition: group_metadata.map(|metadata| AnchorAcquisitionWire {
            group: Some(parse_anchor_group_wire(metadata, mapped)),
            ..Default::default()
        }),
        list_label: None,
        outline: picture_outline(pic, theme),
        geometry: picture_geometry(pic),
    })
}

/// Cumulative child-coord-space → page-space affine transform built up while
/// descending a `wpg:wgp` / nested `wpg:grpSp` tree. A child point `local`
/// (EMU, in the immediate group's child coordinate system) maps to page EMU as
/// `page = off_emu + local * scale` (independent per axis; OOXML group
/// transforms have no skew). ECMA-376 §20.1.7.5 (`a:grpSpPr` group transform)
/// and §20.1.7.6 (`a:xfrm` child offset/extent) define this scale/offset, and
/// nested groups compose their transforms multiplicatively.
pub(super) type GroupTransform = DrawingGroupTransform;

/// Parse the host element's `a:xfrm` and delegate the DrawingML composition
/// contract to `ooxml-common`, shared with the PPTX and XLSX adapters.
fn compose_group_xfrm(parent: GroupTransform, xfrm: roxmltree::Node) -> GroupTransform {
    parent.compose_group(read_group_xfrm(xfrm))
}

/// Read off/ext/chOff/chExt (EMU) from a group `a:xfrm`. Returns
/// (off_x, off_y, ext_cx, ext_cy, ch_off_x, ch_off_y, ch_ext_cx, ch_ext_cy).
pub(super) fn read_group_xfrm(xfrm: roxmltree::Node) -> DrawingGroupSpec {
    let attr = |node: Option<roxmltree::Node>, name: &str| {
        node.and_then(|n| n.attribute(name).and_then(|v| v.parse::<f64>().ok()))
            .unwrap_or(0.0)
    };
    let off = xfrm
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "off");
    let ext = xfrm
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "ext");
    let ch_off = xfrm
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "chOff");
    let ch_ext = xfrm
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "chExt");
    DrawingGroupSpec {
        off_x: attr(off, "x"),
        off_y: attr(off, "y"),
        ext_x: attr(ext, "cx"),
        ext_y: attr(ext, "cy"),
        child_off_x: attr(ch_off, "x"),
        child_off_y: attr(ch_off, "y"),
        child_ext_x: attr(ch_ext, "cx"),
        child_ext_y: attr(ch_ext, "cy"),
        rotation_degrees: xfrm
            .attribute("rot")
            .and_then(|value| value.parse::<f64>().ok())
            .unwrap_or(0.0)
            / 60000.0,
        flip_h: attr_flag(&xfrm, "flipH") == Some(true),
        flip_v: attr_flag(&xfrm, "flipV") == Some(true),
    }
}

/// Locate a group's `grpSpPr > xfrm` (the group's own transform), if present.
/// Applies to both `wpg:wgp` and nested `wpg:grpSp`, which carry their
/// transform in a direct `grpSpPr` child.
pub(super) fn group_xfrm<'a, 'i>(
    group: roxmltree::Node<'a, 'i>,
) -> Option<roxmltree::Node<'a, 'i>> {
    group
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "grpSpPr")
        .and_then(|gsp| {
            gsp.children()
                .find(|n| n.is_element() && n.tag_name().name() == "xfrm")
        })
}

/// Expand the wps:wsp shapes of a `wpg:wgp` into ShapeRun entries, composing
/// nested `wpg:grpSp` group transforms recursively (ECMA-376 §20.1.7.5/.6).
/// Each grpSp scales and offsets its children relative to its parent group, so
/// the cumulative child→page transform must be the product of every group on
/// the path from the wgp down to the wsp — not just the outermost grpSpPr.
#[allow(clippy::too_many_arguments)]
#[cfg(test)]
fn parse_wgp_shapes(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    wgp: roxmltree::Node,
    theme: &ThemeColors,
    media_map: &HashMap<String, String>,
    anchor_pos_x: f64,
    x_from_margin: bool,
    anchor_pos_y: f64,
    y_from_para: bool,
    anchor_meta: &AnchorMeta,
    anchor_z_order: u32,
) -> Vec<ShapeRun> {
    let group_metadata = anchor_group_metadata_index(wgp);
    let chart_map = ChartMap::default();
    let rel_map = HashMap::new();
    parse_wgp_shapes_with_metadata(
        style_map,
        num_map,
        wgp,
        theme,
        media_map,
        &chart_map,
        &rel_map,
        DepthGuard::root(),
        anchor_pos_x,
        x_from_margin,
        anchor_pos_y,
        y_from_para,
        anchor_meta,
        anchor_z_order,
        &group_metadata,
    )
}

#[allow(clippy::too_many_arguments)]
pub(super) fn parse_wgp_shapes_with_metadata(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    wgp: roxmltree::Node,
    theme: &ThemeColors,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    depth: DepthGuard,
    anchor_pos_x: f64,
    x_from_margin: bool,
    anchor_pos_y: f64,
    y_from_para: bool,
    anchor_meta: &AnchorMeta,
    anchor_z_order: u32,
    group_metadata: &AnchorGroupMetadataIndex,
) -> Vec<ShapeRun> {
    // Base transform = the outermost wgp grpSpPr/xfrm (chOff/chExt → off/ext).
    let base = match group_xfrm(wgp) {
        Some(x) => compose_group_xfrm(GroupTransform::IDENTITY, x),
        None => GroupTransform::IDENTITY,
    };

    // Outer group dimensions in pt — passed to EVERY child (nested or not) so
    // the renderer resolves align/pctPos against the whole group's bounding
    // box. Falls back to the child-coord-space ext when the group omits an
    // outer ext (rare). This is the outermost wgp's box and is invariant to
    // nesting depth.
    let (group_w_pt, group_h_pt) = match group_xfrm(wgp) {
        Some(x) => {
            let spec = read_group_xfrm(x);
            (
                (if spec.ext_x > 0.0 {
                    spec.ext_x
                } else {
                    spec.child_ext_x
                }) / 12700.0,
                (if spec.ext_y > 0.0 {
                    spec.ext_y
                } else {
                    spec.child_ext_y
                }) / 12700.0,
            )
        }
        None => (0.0, 0.0),
    };

    let mut results = Vec::new();
    let mut z_order: u32 = 0;
    walk_group_children(
        style_map,
        num_map,
        wgp,
        base,
        theme,
        media_map,
        chart_map,
        rel_map,
        depth,
        anchor_pos_x,
        x_from_margin,
        anchor_pos_y,
        y_from_para,
        anchor_meta,
        group_w_pt,
        group_h_pt,
        anchor_z_order,
        group_metadata,
        &mut z_order,
        &mut results,
    );
    results
}

/// Recursively walk the element children of a group (`wpg:wgp` or nested
/// `wpg:grpSp`), composing each nested grpSp's transform into `xform` before
/// descending. `wps:wsp` children are emitted as ShapeRun using the cumulative
/// transform; `z_order` increments in document (pre-order) order so the
/// resulting z-index matches a flat descendant walk.
#[allow(clippy::too_many_arguments)]
fn walk_group_children(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    group: roxmltree::Node,
    xform: GroupTransform,
    theme: &ThemeColors,
    media_map: &HashMap<String, String>,
    chart_map: &ChartMap,
    rel_map: &HashMap<String, String>,
    depth: DepthGuard,
    anchor_pos_x: f64,
    x_from_margin: bool,
    anchor_pos_y: f64,
    y_from_para: bool,
    anchor_meta: &AnchorMeta,
    group_w_pt: f64,
    group_h_pt: f64,
    anchor_z_order: u32,
    group_metadata: &AnchorGroupMetadataIndex,
    z_order: &mut u32,
    results: &mut Vec<ShapeRun>,
) {
    for child in group.children().filter(|n| n.is_element()) {
        // §20.1.2.2.8 — skip a group member (wsp / nested grpSp) whose own
        // cNvPr is hidden. A hidden grpSp elides its whole subtree.
        if matches!(child.tag_name().name(), "wsp" | "grpSp")
            && ooxml_common::drawing::drawing_node_hidden(child)
        {
            continue;
        }
        match child.tag_name().name() {
            "wsp" => {
                let idx = *z_order;
                *z_order += 1;
                if let Some(mut shape) = parse_wsp_shape(
                    style_map,
                    num_map,
                    child,
                    theme,
                    media_map,
                    chart_map,
                    rel_map,
                    depth,
                    anchor_pos_x,
                    x_from_margin,
                    anchor_pos_y,
                    y_from_para,
                    anchor_meta,
                    Some(xform),
                    group_metadata.get(&child.range().start),
                    anchor_z_order.saturating_add(idx),
                ) {
                    shape.group_width_pt = Some(group_w_pt);
                    shape.group_height_pt = Some(group_h_pt);
                    results.push(shape);
                }
            }
            "grpSp" => {
                let Some(depth) = depth.descend() else {
                    return;
                };
                // Compose this nested group's transform, then recurse.
                let child_xform = match group_xfrm(child) {
                    Some(x) => compose_group_xfrm(xform, x),
                    None => xform,
                };
                walk_group_children(
                    style_map,
                    num_map,
                    child,
                    child_xform,
                    theme,
                    media_map,
                    chart_map,
                    rel_map,
                    depth,
                    anchor_pos_x,
                    x_from_margin,
                    anchor_pos_y,
                    y_from_para,
                    anchor_meta,
                    group_w_pt,
                    group_h_pt,
                    anchor_z_order,
                    group_metadata,
                    z_order,
                    results,
                );
            }
            _ => {}
        }
    }
}

#[cfg(test)]
mod wgp_image_tests {
    use super::*;
    use crate::xml_util::R_NS;

    // ECMA-376 §20.1.7.5/.6 — a picture nested inside a wpg:grpSp must be mapped
    // to page space through the *composed* group transforms (each grpSp's
    // off/ext/chOff/chExt scales and offsets its children). The old parser
    // applied only the pic's own offset, ignoring the group's scale/offset and
    // any nested grpSp transform.
    #[test]
    fn nested_group_pic_composes_transform() {
        // Outer wgp: identity (off 0, ext == chExt). Inner grpSp: offset
        // (69850, 295275) EMU and 2× scale (ext 2000 over chExt 1000). Pic at
        // child-coord off (100000, 200000) EMU, ext (127000, 254000).
        let xml = format!(
            r#"<wpg:wgp xmlns:wpg="urn:wpg" xmlns:a="urn:a" xmlns:pic="urn:pic" xmlns:r="{r}">
                 <wpg:grpSpPr><a:xfrm>
                   <a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/>
                   <a:chOff x="0" y="0"/><a:chExt cx="1000" cy="1000"/>
                 </a:xfrm></wpg:grpSpPr>
                 <wpg:grpSp>
                   <wpg:grpSpPr><a:xfrm>
                     <a:off x="69850" y="295275"/><a:ext cx="2000" cy="2000"/>
                     <a:chOff x="0" y="0"/><a:chExt cx="1000" cy="1000"/>
                   </a:xfrm></wpg:grpSpPr>
                   <pic:pic>
                     <pic:spPr><a:xfrm>
                       <a:off x="100000" y="200000"/><a:ext cx="127000" cy="254000"/>
                     </a:xfrm></pic:spPr>
                     <pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill>
                   </pic:pic>
                 </wpg:grpSp>
               </wpg:wgp>"#,
            r = R_NS
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut media = HashMap::new();
        media.insert("rId1".to_string(), "word/media/image1.png".to_string());
        let meta = AnchorMeta::default();
        let theme = ThemeColors::default();
        let imgs = parse_wgp_images(
            doc.root_element(),
            &media,
            &theme,
            0.0,   // anchor_pos_x
            false, // x_from_margin
            0.0,   // anchor_pos_y
            false, // y_from_para
            &meta,
        );
        assert_eq!(imgs.len(), 1);
        let img = &imgs[0];
        // size = pic ext × inner scale(2): 127000*2/12700 = 20pt, 254000*2/12700 = 40pt.
        assert!(
            (img.width_pt - 20.0).abs() < 1e-6,
            "width_pt = {}",
            img.width_pt
        );
        assert!(
            (img.height_pt - 40.0).abs() < 1e-6,
            "height_pt = {}",
            img.height_pt
        );
        // pos = group off + pic off × scale, all /12700:
        //   x = (69850 + 100000*2)/12700 = 269850/12700 ≈ 21.2480
        //   y = (295275 + 200000*2)/12700 = 695275/12700 ≈ 54.7461
        // Pre-fix (buggy) values were x = 100000/12700 ≈ 7.874, width = 10pt.
        assert!(
            (img.anchor_x_pt - 21.248_031).abs() < 1e-3,
            "anchor_x_pt = {}",
            img.anchor_x_pt
        );
        assert!(
            (img.anchor_y_pt - 54.746_063).abs() < 1e-3,
            "anchor_y_pt = {}",
            img.anchor_y_pt
        );
        let child = &img
            .anchor_acquisition
            .as_ref()
            .expect("group acquisition")
            .group
            .as_ref()
            .expect("group metadata")
            .resolved_child_frame;
        assert!((child.offset_x_pt - img.anchor_x_pt).abs() < 1e-6);
        assert!((child.offset_y_pt - img.anchor_y_pt).abs() < 1e-6);
        assert!((child.width_pt - img.width_pt).abs() < 1e-6);
        assert!((child.height_pt - img.height_pt).abs() < 1e-6);
    }
}

#[cfg(test)]
mod wgp_shape_transform_tests {
    use super::*;

    /// Word applies a non-uniform group scale after an exact child quarter turn,
    /// so the parent scale axes exchange against the child's unrotated frame.
    /// The full group transform still maps the child's original centre.
    #[test]
    fn quarter_turned_child_composes_non_uniform_group_scale_about_its_center() {
        let xml = r#"
          <wpg:wgp xmlns:wpg="urn:wpg" xmlns:wps="urn:wps" xmlns:a="urn:a">
            <wpg:grpSpPr><a:xfrm>
              <a:off x="0" y="0"/><a:ext cx="127000" cy="254000"/>
              <a:chOff x="0" y="0"/><a:chExt cx="127000" cy="127000"/>
            </a:xfrm></wpg:grpSpPr>
            <wps:wsp>
              <wps:spPr>
                <a:xfrm rot="5400000">
                  <a:off x="0" y="50800"/><a:ext cx="127000" cy="25400"/>
                </a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                <a:noFill/><a:ln><a:noFill/></a:ln>
              </wps:spPr>
            </wps:wsp>
          </wpg:wgp>
        "#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut num_map = NumberingMap::default();
        let shapes = parse_wgp_shapes(
            &StyleMap::default(),
            &mut num_map,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
            0.0,
            false,
            0.0,
            true,
            &AnchorMeta::default(),
            0,
        );
        assert_eq!(shapes.len(), 1);
        let shape = &shapes[0];
        assert!((shape.rotation - 90.0).abs() < 1e-6);
        assert!(
            (shape.width_pt - 20.0).abs() < 1e-6,
            "width={}",
            shape.width_pt
        );
        assert!(
            (shape.height_pt - 2.0).abs() < 1e-6,
            "height={}",
            shape.height_pt
        );
        assert!(
            (shape.anchor_y_pt - 9.0).abs() < 1e-6,
            "y={}",
            shape.anchor_y_pt
        );
        assert!(!shape.flip_h);
        assert!(!shape.flip_v);
        let child = &shape
            .anchor_acquisition
            .as_ref()
            .expect("group acquisition")
            .group
            .as_ref()
            .expect("group metadata")
            .resolved_child_frame;
        assert!((child.offset_x_pt - shape.anchor_x_pt).abs() < 1e-6);
        assert!((child.offset_y_pt - shape.anchor_y_pt).abs() < 1e-6);
        assert!((child.width_pt - shape.width_pt).abs() < 1e-6);
        assert!((child.height_pt - shape.height_pt).abs() < 1e-6);
        assert!((child.rotation_deg - shape.rotation).abs() < 1e-6);
    }

    #[test]
    fn rotated_flipped_group_composes_shape_per_annex_l() {
        let xml = r#"
          <wpg:wgp xmlns:wpg="urn:wpg" xmlns:wps="urn:wps" xmlns:a="urn:a">
            <wpg:grpSpPr><a:xfrm rot="5400000" flipH="1">
              <a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/>
              <a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="1270000"/>
            </a:xfrm></wpg:grpSpPr>
            <wps:wsp><wps:spPr>
              <a:xfrm rot="900000" flipV="1">
                <a:off x="127000" y="254000"/><a:ext cx="254000" cy="127000"/>
              </a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
              <a:noFill/><a:ln><a:noFill/></a:ln>
            </wps:spPr></wps:wsp>
          </wpg:wgp>
        "#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let mut num_map = NumberingMap::default();
        let shapes = parse_wgp_shapes(
            &StyleMap::default(),
            &mut num_map,
            doc.root_element(),
            &ThemeColors::default(),
            &HashMap::new(),
            0.0,
            false,
            0.0,
            true,
            &AnchorMeta::default(),
            0,
        );
        let shape = &shapes[0];
        assert!((shape.anchor_x_pt - 105.0).abs() < 1e-6);
        assert!((shape.anchor_y_pt - 105.0).abs() < 1e-6);
        assert!((shape.width_pt - 40.0).abs() < 1e-6);
        assert!((shape.height_pt - 10.0).abs() < 1e-6);
        assert!((shape.rotation - 75.0).abs() < 1e-6);
        assert!(shape.flip_h);
        assert!(shape.flip_v);
    }

    #[test]
    fn rotated_flipped_group_composes_picture_per_annex_l() {
        let xml = r#"
          <wpg:wgp xmlns:wpg="urn:wpg" xmlns:pic="urn:pic" xmlns:a="urn:a"
                   xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
            <wpg:grpSpPr><a:xfrm rot="5400000" flipH="1">
              <a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/>
              <a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="1270000"/>
            </a:xfrm></wpg:grpSpPr>
            <pic:pic>
              <pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill>
              <pic:spPr><a:xfrm rot="900000" flipV="1">
                <a:off x="127000" y="254000"/><a:ext cx="254000" cy="127000"/>
              </a:xfrm></pic:spPr>
            </pic:pic>
          </wpg:wgp>
        "#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let media = HashMap::from([("rId1".to_string(), "word/media/image1.png".to_string())]);
        let images = parse_wgp_images(
            doc.root_element(),
            &media,
            &ThemeColors::default(),
            0.0,
            false,
            0.0,
            true,
            &AnchorMeta::default(),
        );
        let image = &images[0];
        assert!((image.anchor_x_pt - 105.0).abs() < 1e-6);
        assert!((image.anchor_y_pt - 105.0).abs() < 1e-6);
        assert!((image.width_pt - 40.0).abs() < 1e-6);
        assert!((image.height_pt - 10.0).abs() < 1e-6);
        assert!((image.rotation - 75.0).abs() < 1e-6);
        assert!(image.flip_h);
        assert!(image.flip_v);
    }
}
