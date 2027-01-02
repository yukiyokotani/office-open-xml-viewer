//! WordprocessingML shapes (`wps:wsp`) as shape runs.
use super::*;

/// Parse a single wps:wsp into ShapeRun. `group_transform` is the cumulative
/// Annex L DrawingML group hierarchy. For a standalone wsp pass `None`: the enclosing wp:anchor
/// positionH/V already places the DrawingML object, while the shape's
/// a:xfrm/off is its local DrawingML transform.
// Carries the accumulated anchor/group coordinate transform (offsets, scale,
// relative-from flags, z-order) needed to place a wsp shape in page space;
// these are interdependent transform parameters, not an arbitrary bag.
#[allow(clippy::too_many_arguments)]
pub(super) fn parse_wsp_shape(
    style_map: &StyleMap,
    num_map: &mut NumberingMap,
    wsp: roxmltree::Node,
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
    group_transform: Option<GroupTransform>,
    group_metadata: Option<&AnchorGroupMetadata>,
    z_order: u32,
) -> Option<ShapeRun> {
    let sp_pr = wsp
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "spPr")?;
    let xfrm = sp_pr
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "xfrm")?;
    let off = xfrm
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "off")?;
    let ext = xfrm
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "ext")?;
    let ox = off.attribute("x").and_then(|v| v.parse::<f64>().ok())?;
    let oy = off.attribute("y").and_then(|v| v.parse::<f64>().ok())?;
    let cx = ext.attribute("cx").and_then(|v| v.parse::<f64>().ok())?;
    let cy = ext.attribute("cy").and_then(|v| v.parse::<f64>().ok())?;

    let cust_geom = sp_pr
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "custGeom");
    // Line/connector presets (ECMA-376 §20.1.9.18 prstGeom; preset geometries
    // `line`, `straightConnector1`, `bent*Connector*`, `curved*Connector*`)
    // legitimately have a degenerate bounding box: an axis-aligned connector
    // has cx==0 (vertical) or cy==0 (horizontal). Such a shape must NOT be
    // discarded — it is the line itself. ECMA-376 §20.1.7.3 ext uses
    // ST_PositiveCoordinate (minInclusive=0), and §20.1.9.15 path has a separate
    // coordinate space. Custom strokes remain visible with one zero axis.
    // Rejecting both-zero custom boxes and zero-area non-line presets remains
    // library policy, not a prohibition imposed by the extent schema.
    let prst_lower = sp_pr
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "prstGeom")
        .and_then(|n| n.attribute("prst"))
        .map(|p| p.to_ascii_lowercase());
    let is_line_geom = matches!(
        prst_lower.as_deref(),
        Some(p) if p == "line"
            || p.starts_with("straightconnector")
            || p.starts_with("bentconnector")
            || p.starts_with("curvedconnector")
    );
    if !cx.is_finite() || !cy.is_finite() || cx < 0.0 || cy < 0.0 {
        return None;
    }
    if !is_line_geom
        && (cx == 0.0 || cy == 0.0)
        && (cust_geom.is_none() || (cx == 0.0 && cy == 0.0))
    {
        return None;
    }
    let rotation = xfrm
        .attribute("rot")
        .and_then(|v| v.parse::<f64>().ok())
        .map(|r| r / 60000.0) // OOXML rotation: 60000ths of a degree
        .unwrap_or(0.0);
    // §20.1.7.6 a:xfrm flipH/flipV — "1"/"true" mirror the shape.
    let flip_h = attr_flag(&xfrm, "flipH") == Some(true);
    let flip_v = attr_flag(&xfrm, "flipV") == Some(true);

    // Annex L §L.4.7.4–§L.4.7.6: the group hierarchy gives the child its size,
    // rotation and flips, and maps its centre.
    let (width_pt, height_pt, local_x_pt, local_y_pt, rotation, flip_h, flip_v) =
        if let Some(transform) = group_transform {
            let mapped = transform.apply_rect(DrawingRect {
                x: ox,
                y: oy,
                width: cx,
                height: cy,
                rotation_degrees: rotation,
                flip_h,
                flip_v,
            });
            (
                mapped.width / 12700.0,
                mapped.height / 12700.0,
                mapped.x / 12700.0,
                mapped.y / 12700.0,
                mapped.rotation_degrees,
                mapped.flip_h,
                mapped.flip_v,
            )
        } else {
            (
                cx / 12700.0,
                cy / 12700.0,
                0.0,
                0.0,
                rotation,
                flip_h,
                flip_v,
            )
        };
    let anchor_x_pt = anchor_pos_x + local_x_pt;
    let anchor_y_pt = anchor_pos_y + local_y_pt;

    let (subpaths, subpath_paint, preset_geometry, adj_values) = drawing_geometry(sp_pr, cx, cy);
    if subpaths.is_empty() && preset_geometry.is_none() {
        return None;
    }

    // Direct fills on spPr take priority over wps:style/fillRef. ECMA-376
    // §20.1.4.1.30: when *no* direct fill is set, the shape's appearance comes
    // from the theme's fillStyleLst / bgFillStyleLst entry referenced by idx,
    // recolored using the schemeClr embedded in the fillRef. But §20.1.8.44:
    // an explicit `<a:noFill/>` is itself a direct fill property and overrides
    // the style reference, so only fall back to fillRef when the fill is Absent.
    let style_node = wsp
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "style");

    let fill = match parse_shape_fill(sp_pr, theme, media_map) {
        FillSpec::Explicit(f) => Some(*f),
        FillSpec::NoFill => None,
        FillSpec::Absent => style_node
            .and_then(|st| {
                st.children()
                    .find(|n| n.is_element() && n.tag_name().name() == "fillRef")
            })
            .and_then(|fr| resolve_fill_ref(fr, theme)),
    };
    let effective_line = effective_drawing_line(sp_pr, style_node, theme);
    let line_wire = effective_line
        .as_ref()
        .map(docx_line_wire_properties)
        .unwrap_or_default();

    // ECMA-376 §20.1.4.1.17 `<wps:style><a:fontRef>` → the shape's DEFAULT text
    // color. A `<wps:txbx>` run that sets no explicit `<w:color>` inherits this
    // (Word draws sample-28's white cover banner text from a `<a:fontRef
    // idx="minor"><a:schemeClr val="lt1"/></a:fontRef>` — the runs carry no color
    // of their own). Mirrors pptx's `default_text_color` from the placeholder
    // fontRef (shape.rs). `<a:fontRef>` is a plain color container (its child is a
    // `<a:schemeClr>`/`<a:srgbClr>`), so it resolves through the SAME shared
    // DrawingML color grammar the fill/stroke use (`resolve_color_element` →
    // `ooxml_common::color::parse_color_node` with Word's slot lookup + literal
    // tint), including any lumMod/lumOff/shade transforms on the inner color.
    // The `@idx` (major/minor/none) font-face selection is intentionally ignored
    // here — this axis carries only the color (fonts resolve via rFonts/docDefaults).
    let default_text_color = style_node
        .and_then(|st| {
            st.children()
                .find(|n| n.is_element() && n.tag_name().name() == "fontRef")
        })
        .and_then(|fr| resolve_color_element(fr, theme));

    // Shape body text: <wps:txbx><w:txbxContent>...</w:txbxContent></wps:txbx>
    // and the bodyPr (insets / vertical anchor).
    let ShapeTextBody {
        legacy_blocks: text_blocks,
        content: text_box_content,
        anchor: text_anchor,
        autofit: text_autofit,
        vert: text_vert,
        wrap: text_wrap,
        horz_overflow: text_horz_overflow,
        vert_overflow: text_vert_overflow,
        inset_l: text_inset_l,
        inset_t: text_inset_t,
        inset_r: text_inset_r,
        inset_b: text_inset_b,
    } = parse_shape_text_body(
        style_map, num_map, wsp, theme, media_map, chart_map, rel_map, depth,
    );

    let mut shape = ShapeRun {
        inline: false,
        width_pt,
        height_pt,
        anchor_x_pt,
        anchor_y_pt,
        anchor_x_from_margin: x_from_margin,
        anchor_y_from_para: y_from_para,
        behind_doc: false,
        z_order,
        subpaths,
        subpath_paint,
        preset_geometry,
        adj_values,
        fill,
        stroke: line_wire.stroke,
        stroke_width: line_wire.width,
        stroke_fill: line_wire.fill,
        stroke_dash: line_wire.dash,
        stroke_custom_dash: line_wire.custom_dash,
        stroke_cap: line_wire.cap,
        stroke_join: line_wire.join,
        stroke_miter_limit: line_wire.miter_limit,
        stroke_alignment: line_wire.alignment,
        stroke_compound: line_wire.compound,
        head_end: line_wire.head_end,
        tail_end: line_wire.tail_end,
        rotation,
        flip_h,
        flip_v,
        wrap_mode: anchor_meta.wrap_mode.clone(),
        text_blocks,
        text_box_content,
        default_text_color,
        text_anchor,
        text_autofit,
        text_wrap,
        text_horz_overflow,
        text_vert_overflow,
        text_vert,
        text_upright: wsp
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "bodyPr")
            .and_then(|n| n.attribute("upright"))
            .and_then(parse_xsd_bool),
        text_inset_l,
        text_inset_t,
        text_inset_r,
        text_inset_b,
        ..Default::default()
    };
    if let Some(metadata) = group_metadata {
        shape.anchor_acquisition = Some(AnchorAcquisitionWire {
            group: Some(parse_anchor_group_wire(
                metadata,
                DrawingRect {
                    x: local_x_pt * 12700.0,
                    y: local_y_pt * 12700.0,
                    width: width_pt * 12700.0,
                    height: height_pt * 12700.0,
                    rotation_degrees: rotation,
                    flip_h,
                    flip_v,
                },
            )),
            ..Default::default()
        });
    }
    Some(shape)
}

// ECMA-376 §20.1.9.18 `<a:prstGeom>` — DOCX shapes use the same DrawingML
// preset geometry catalog as PPTX/XLSX. Adjustment guides must be carried in
// adj1..adj8 order, with omitted named guides preserved as holes, so core's
// shared preset renderer can apply the preset defaults per index.
#[cfg(test)]
mod shape_preset_geometry_tests {
    use super::*;

    fn shape_with_prst_geom(prst_geom: &str) -> ShapeRun {
        shape_with_sppr_and_style(prst_geom, "", &ThemeColors::default())
    }

    fn theme_with_ln_styles() -> ThemeColors {
        ThemeColors::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <a:themeElements>
                   <a:clrScheme name="t">
                     <a:dk1><a:srgbClr val="000000"/></a:dk1>
                     <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                     <a:dk2><a:srgbClr val="111111"/></a:dk2>
                     <a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>
                     <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
                   </a:clrScheme>
                   <a:fmtScheme name="s">
                     <a:fillStyleLst/>
                     <a:lnStyleLst>
                       <a:ln w="9525"/>
                       <a:ln w="25400"/>
                     </a:lnStyleLst>
                     <a:effectStyleLst/>
                     <a:bgFillStyleLst/>
                   </a:fmtScheme>
                 </a:themeElements>
               </a:theme>"#,
        )
    }

    fn theme_with_placeholder_fill() -> ThemeColors {
        ThemeColors::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <a:themeElements>
                   <a:clrScheme name="t">
                     <a:dk1><a:srgbClr val="000000"/></a:dk1>
                     <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                   </a:clrScheme>
                   <a:fmtScheme name="s">
                     <a:fillStyleLst>
                       <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
                     </a:fillStyleLst>
                     <a:lnStyleLst/>
                     <a:effectStyleLst/>
                     <a:bgFillStyleLst/>
                   </a:fmtScheme>
                 </a:themeElements>
               </a:theme>"#,
        )
    }

    fn theme_with_complete_line_style() -> ThemeColors {
        ThemeColors::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <a:themeElements>
                   <a:clrScheme name="t">
                     <a:dk1><a:srgbClr val="000000"/></a:dk1>
                     <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                   </a:clrScheme>
                   <a:fmtScheme name="s">
                     <a:fillStyleLst/>
                     <a:lnStyleLst>
                       <a:ln w="25400" cap="rnd" cmpd="dbl" algn="in">
                         <a:solidFill><a:srgbClr val="112233"/></a:solidFill>
                         <a:prstDash val="lgDashDot"/>
                         <a:miter lim="800000"/>
                         <a:tailEnd type="triangle" w="lg" len="sm"/>
                       </a:ln>
                     </a:lnStyleLst>
                     <a:effectStyleLst/>
                     <a:bgFillStyleLst/>
                   </a:fmtScheme>
                 </a:themeElements>
               </a:theme>"#,
        )
    }

    fn theme_with_concrete_fills() -> ThemeColors {
        ThemeColors::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <a:themeElements>
                   <a:clrScheme name="t">
                     <a:dk1><a:srgbClr val="000000"/></a:dk1>
                     <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                   </a:clrScheme>
                   <a:fmtScheme name="s">
                     <a:fillStyleLst>
                       <a:solidFill><a:srgbClr val="112233"/></a:solidFill>
                       <a:gradFill><a:gsLst>
                         <a:gs pos="0"><a:srgbClr val="123456"/></a:gs>
                         <a:gs pos="100000"><a:srgbClr val="ABCDEF"/></a:gs>
                       </a:gsLst><a:lin ang="5400000"/></a:gradFill>
                       <a:pattFill prst="diagCross">
                         <a:fgClr><a:srgbClr val="102030"/></a:fgClr>
                         <a:bgClr><a:srgbClr val="F0E0D0"/></a:bgClr>
                       </a:pattFill>
                     </a:fillStyleLst>
                     <a:lnStyleLst/>
                     <a:effectStyleLst/>
                     <a:bgFillStyleLst/>
                   </a:fmtScheme>
                 </a:themeElements>
               </a:theme>"#,
        )
    }

    fn theme_with_transformed_placeholder_fill() -> ThemeColors {
        ThemeColors::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <a:themeElements>
                   <a:clrScheme name="t">
                     <a:dk1><a:srgbClr val="000000"/></a:dk1>
                     <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                   </a:clrScheme>
                   <a:fmtScheme name="s">
                     <a:fillStyleLst>
                       <a:solidFill><a:schemeClr val="phClr"><a:lumOff val="50000"/></a:schemeClr></a:solidFill>
                     </a:fillStyleLst>
                     <a:lnStyleLst/>
                     <a:effectStyleLst/>
                     <a:bgFillStyleLst/>
                   </a:fmtScheme>
                 </a:themeElements>
               </a:theme>"#,
        )
    }

    fn shape_with_sppr_and_style(sp_pr_body: &str, style: &str, theme: &ThemeColors) -> ShapeRun {
        let xml = format!(
            r#"<wps:wsp
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>
                   {sp_pr_body}</wps:spPr>
                 {style}
               </wps:wsp>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut num_map = NumberingMap::default();
        parse_wsp_shape(
            &StyleMap::default(),
            &mut num_map,
            doc.root_element(),
            theme,
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::root(),
            0.0,
            true,
            0.0,
            true,
            &AnchorMeta::default(),
            None,
            None,
            0,
        )
        .expect("shape parses")
    }

    #[test]
    fn callout_adjust_values_keep_adj1_to_adj6() {
        let shape = shape_with_prst_geom(
            r#"<a:prstGeom prst="accentBorderCallout2"><a:avLst>
                 <a:gd name="adj1" fmla="val 18750"/>
                 <a:gd name="adj2" fmla="val -2129"/>
                 <a:gd name="adj3" fmla="val 47825"/>
                 <a:gd name="adj4" fmla="val -10565"/>
                 <a:gd name="adj5" fmla="val 117684"/>
                 <a:gd name="adj6" fmla="val -34190"/>
               </a:avLst></a:prstGeom>"#,
        );

        assert_eq!(
            shape.preset_geometry.as_deref(),
            Some("accentBorderCallout2")
        );
        assert_eq!(
            shape.adj_values,
            vec![
                Some(18750.0),
                Some(-2129.0),
                Some(47825.0),
                Some(-10565.0),
                Some(117684.0),
                Some(-34190.0),
            ]
        );
    }

    #[test]
    fn direct_line_without_fill_inherits_lnref_color_and_keeps_arrow() {
        let theme = theme_with_ln_styles();
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="accentBorderCallout2"><a:avLst/></a:prstGeom>
               <a:ln w="19050"><a:tailEnd type="triangle" w="med" len="med"/></a:ln>"#,
            r#"<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef></wps:style>"#,
            &theme,
        );

        assert_eq!(shape.stroke.as_deref(), Some("4472C4"));
        assert!((shape.stroke_width - 1.5).abs() < 1e-6);
        assert_eq!(
            shape.tail_end.as_ref().map(|e| e.r#type.as_str()),
            Some("triangle")
        );
    }

    #[test]
    fn lnref_without_direct_line_supplies_theme_width() {
        let theme = theme_with_ln_styles();
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
            r#"<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef></wps:style>"#,
            &theme,
        );

        assert_eq!(shape.stroke.as_deref(), Some("4472C4"));
        assert!((shape.stroke_width - 2.0).abs() < 1e-6);
    }

    #[test]
    fn lnref_without_color_uses_fixed_theme_line_and_inherits_supported_properties() {
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
            r#"<wps:style><a:lnRef idx="1"/></wps:style>"#,
            &theme_with_complete_line_style(),
        );

        assert_eq!(shape.stroke.as_deref(), Some("112233"));
        assert!((shape.stroke_width - 2.0).abs() < 1e-6);
        assert_eq!(shape.stroke_dash.as_deref(), Some("lgDashDot"));
        assert_eq!(shape.stroke_cap.as_deref(), Some("round"));
        assert_eq!(shape.stroke_join.as_deref(), Some("miter"));
        assert_eq!(shape.stroke_miter_limit, Some(8.0));
        assert_eq!(shape.stroke_alignment.as_deref(), Some("in"));
        assert_eq!(shape.stroke_compound.as_deref(), Some("dbl"));
        assert_eq!(
            shape.tail_end.as_ref().map(|end| (
                end.r#type.as_str(),
                end.w.as_str(),
                end.len.as_str()
            )),
            Some(("triangle", "lg", "sm")),
        );
    }

    #[test]
    fn local_line_width_overrides_theme_without_discarding_theme_paint_or_dash() {
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
               <a:ln w="38100"><a:custDash><a:ds d="125000" sp="75000"/></a:custDash></a:ln>"#,
            r#"<wps:style><a:lnRef idx="1"/></wps:style>"#,
            &theme_with_complete_line_style(),
        );

        assert_eq!(shape.stroke.as_deref(), Some("112233"));
        assert!((shape.stroke_width - 3.0).abs() < 1e-6);
        assert_eq!(shape.stroke_dash, None);
        assert_eq!(shape.stroke_custom_dash.len(), 1);
        assert!((shape.stroke_custom_dash[0].dash - 1.25).abs() < 1e-6);
        assert!((shape.stroke_custom_dash[0].space - 0.75).abs() < 1e-6);
        assert_eq!(shape.stroke_cap.as_deref(), Some("round"));
        assert_eq!(shape.stroke_join.as_deref(), Some("miter"));
    }

    #[test]
    fn lnref_idx_zero_is_no_style_even_when_it_has_a_color_child() {
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
            r#"<wps:style><a:lnRef idx="0"><a:srgbClr val="FF0000"/></a:lnRef></wps:style>"#,
            &theme_with_complete_line_style(),
        );

        assert_eq!(shape.stroke, None);
        assert_eq!(shape.stroke_width, 0.0);
    }

    /// §20.1.2.2.24, §20.1.4.1.30: the painted outline of a picture, its own or
    /// that of the theme; `algn` has no effect on it.
    #[test]
    fn picture_outline_takes_the_painted_line_of_the_picture() {
        let outline = |line: &str, style: &str| {
            let xml = format!(
                r#"<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <pic:spPr><a:prstGeom prst="rect"/>{line}</pic:spPr>{style}</pic:pic>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            picture_outline(doc.root_element(), &theme_with_complete_line_style())
                .map(|line| serde_json::to_value(line).unwrap())
        };
        let styled =
            r#"<pic:style><a:lnRef idx="1"><a:srgbClr val="FF0000"/></a:lnRef></pic:style>"#;
        assert_eq!(
            outline(
                r#"<a:ln w="19050" algn="in"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:prstDash val="lgDash"/><a:round/></a:ln>"#,
                ""
            ),
            Some(serde_json::json!({
                "stroke": "FF0000", "strokeWidth": 1.5, "strokeDash": "lgDash", "strokeJoin": "round"
            }))
        );
        assert_eq!(outline("", styled).unwrap()["strokeWidth"], 2.0);
        for (line, style) in [
            ("", ""),
            (r#"<a:ln w="19050"/>"#, ""),
            (r#"<a:ln><a:noFill/></a:ln>"#, styled),
        ] {
            assert_eq!(outline(line, style), None, "{line}");
        }
    }

    /// §20.1.9: a picture is cut by its preset or its own paths; its box and a
    /// geometry that is absent cut nothing.
    #[test]
    fn picture_geometry_is_absent_for_a_whole_box() {
        let geometry = |xml: &str| {
            let xml = format!(
                r#"<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="200" cy="100"/></a:xfrm>{xml}</pic:spPr></pic:pic>"#
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            picture_geometry(doc.root_element()).map(|cut| serde_json::to_value(cut).unwrap())
        };
        assert_eq!(geometry(""), None);
        assert_eq!(geometry(r#"<a:prstGeom prst="rect"/>"#), None);
        assert_eq!(
            geometry(r#"<a:prstGeom prst="ellipse"/>"#),
            Some(serde_json::json!({ "presetGeometry": "ellipse" }))
        );
        let custom = geometry(
            r#"<a:custGeom><a:pathLst><a:path w="10" h="10"><a:moveTo><a:pt x="5" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="10"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>"#,
        )
        .unwrap();
        assert_eq!(custom["subpaths"][0][1]["y"], 1.0);
    }

    #[test]
    fn unpainted_outline_keeps_its_authored_or_style_width() {
        let width = |line: &str, style: &str| {
            let shape = shape_with_sppr_and_style(
                &format!(r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{line}"#),
                style,
                &theme_with_complete_line_style(),
            );
            (shape.stroke, shape.stroke_width)
        };
        let styled =
            r#"<wps:style><a:lnRef idx="1"><a:srgbClr val="FF0000"/></a:lnRef></wps:style>"#;
        assert_eq!(
            width(r#"<a:ln w="6350"><a:noFill/></a:ln>"#, ""),
            (None, 0.5)
        );
        assert_eq!(width(r#"<a:ln w="6350"/>"#, ""), (None, 0.5));
        assert_eq!(width(r#"<a:ln><a:noFill/></a:ln>"#, ""), (None, 0.0));
        let style_width = width("", styled).1;
        assert!(style_width > 0.0);
        assert_eq!(
            width(r#"<a:ln><a:noFill/></a:ln>"#, styled),
            (None, style_width)
        );
    }

    #[test]
    fn local_gradient_line_paint_is_preserved_for_core_stroke_rendering() {
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
               <a:ln w="12700"><a:gradFill><a:gsLst>
                 <a:gs pos="0"><a:srgbClr val="112233"/></a:gs>
                 <a:gs pos="100000"><a:srgbClr val="AABBCC"/></a:gs>
               </a:gsLst><a:lin ang="5400000"/></a:gradFill></a:ln>"#,
            "",
            &ThemeColors::default(),
        );

        assert_eq!(shape.stroke.as_deref(), Some("AABBCC"));
        assert!(matches!(
            shape.stroke_fill,
            Some(ShapeStrokeFill::Gradient { .. })
        ));
    }

    #[test]
    fn fillref_srgb_color_substitutes_theme_placeholder_color() {
        let theme = theme_with_placeholder_fill();
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
            r#"<wps:style><a:fillRef idx="1"><a:srgbClr val="EBF3FB"/></a:fillRef></wps:style>"#,
            &theme,
        );

        assert_eq!(
            shape.fill.as_ref().and_then(|fill| match fill {
                ShapeFill::Solid { color } => Some(color.as_str()),
                _ => None,
            }),
            Some("EBF3FB"),
            "fillRef accepts the full EG_ColorChoice, not only schemeClr",
        );
    }

    #[test]
    fn fillref_without_optional_color_keeps_concrete_solid_recipe() {
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
            r#"<wps:style><a:fillRef idx="1"/></wps:style>"#,
            &theme_with_concrete_fills(),
        );

        assert_eq!(
            shape.fill.as_ref().and_then(|fill| match fill {
                ShapeFill::Solid { color } => Some(color.as_str()),
                _ => None,
            }),
            Some("112233"),
            "CT_StyleMatrixReference permits an omitted EG_ColorChoice",
        );
    }

    #[test]
    fn fillref_without_optional_color_keeps_concrete_gradient_recipe() {
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
            r#"<wps:style><a:fillRef idx="2"/></wps:style>"#,
            &theme_with_concrete_fills(),
        );

        let ShapeFill::Gradient {
            stops,
            angle,
            grad_type,
            ..
        } = shape
            .fill
            .as_ref()
            .expect("concrete gradient recipe resolves")
        else {
            panic!("expected gradient fill");
        };
        assert_eq!(
            stops
                .iter()
                .map(|stop| (stop.position, stop.color.as_str()))
                .collect::<Vec<_>>(),
            vec![(0.0, "123456"), (1.0, "ABCDEF")],
        );
        assert_eq!(*angle, 90.0);
        assert_eq!(grad_type, "linear");
    }

    #[test]
    fn fillref_preserves_pattern_recipe() {
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
            r#"<wps:style><a:fillRef idx="3"/></wps:style>"#,
            &theme_with_concrete_fills(),
        );

        assert!(matches!(
            shape.fill.as_ref(),
            Some(ShapeFill::Pattern { fg, bg, preset })
                if fg == "102030" && bg == "F0E0D0" && preset == "diagCross"
        ));
    }

    #[test]
    fn direct_gradient_preserves_path_focus_tile_and_rotation() {
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
               <a:gradFill flip="x" rotWithShape="0"><a:gsLst>
                 <a:gs pos="0"><a:srgbClr val="123456"/></a:gs>
                 <a:gs pos="100000"><a:srgbClr val="ABCDEF"/></a:gs>
               </a:gsLst><a:path path="rect"><a:fillToRect l="25000"/></a:path>
               <a:tileRect l="50000"/></a:gradFill>"#,
            "",
            &ThemeColors::default(),
        );

        let Some(ShapeFill::Gradient {
            path,
            fill_to_rect,
            tile_rect,
            flip,
            rot_with_shape,
            ..
        }) = shape.fill.as_ref()
        else {
            panic!("expected gradient fill");
        };
        assert_eq!(path.as_deref(), Some("rect"));
        assert_eq!(fill_to_rect.as_ref().map(|rect| rect.l), Some(0.25));
        assert_eq!(tile_rect.as_ref().map(|rect| rect.l), Some(0.5));
        assert_eq!(flip.as_deref(), Some("x"));
        assert_eq!(*rot_with_shape, Some(false));
    }

    #[test]
    fn fillref_and_placeholder_recipe_apply_both_color_transforms() {
        let shape = shape_with_sppr_and_style(
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>"#,
            r#"<wps:style><a:fillRef idx="1"><a:srgbClr val="808080"><a:lumMod val="50000"/></a:srgbClr></a:fillRef></wps:style>"#,
            &theme_with_transformed_placeholder_fill(),
        );

        assert_eq!(
            shape.fill.as_ref().and_then(|fill| match fill {
                ShapeFill::Solid { color } => Some(color.as_str()),
                _ => None,
            }),
            Some("C0C0C0"),
            "the fillRef transform resolves first, then the phClr recipe transform",
        );
    }
}

// ECMA-376 §20.4.2.8 permits any DrawingML graphic payload inside wp:inline;
// WPS text boxes are therefore inline layout objects, not picture-only data.
// Their direct fill is independently governed by §20.1.8.14 blipFill.
#[cfg(test)]
mod inline_wps_shape_tests {
    use super::*;

    fn inline_shape_runs(sp_pr_fill: &str, media_map: &HashMap<String, String>) -> Vec<DocRun> {
        let xml = format!(
            r#"<w:drawing
                 xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                 <wp:inline>
                   <wp:extent cx="2540000" cy="635000"/>
                   <wp:docPr id="1" name="Inline text box"/>
                   <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                     <wps:wsp>
                       <wps:spPr>
                         <a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="317500"/></a:xfrm>
                         <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                         {sp_pr_fill}
                       </wps:spPr>
                       <wps:txbx><w:txbxContent><w:p><w:r><w:t>Typical Application</w:t></w:r></w:p></w:txbxContent></wps:txbx>
                       <wps:bodyPr anchor="ctr"><a:noAutofit/></wps:bodyPr>
                     </wps:wsp>
                   </a:graphicData></a:graphic>
                 </wp:inline>
               </w:drawing>"#,
        );
        let doc = roxmltree::Document::parse(&xml).expect("inline WPS fixture");
        parse_inline_drawing_impl(
            &StyleMap::default(),
            &mut NumberingMap::default(),
            doc.root_element(),
            media_map,
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            DepthGuard::root(),
        )
    }

    #[test]
    fn wp_inline_wps_text_box_is_retained_as_an_inline_shape() {
        let runs = inline_shape_runs(
            r#"<a:solidFill><a:srgbClr val="009989"/></a:solidFill>"#,
            &HashMap::new(),
        );
        let [DocRun::Shape(shape)] = runs.as_slice() else {
            panic!("expected one inline WPS ShapeRun, got {runs:?}");
        };

        assert_eq!(shape.width_pt, 200.0);
        assert_eq!(shape.height_pt, 50.0);
        assert!(
            shape.inline,
            "wp:inline WPS must participate in paragraph flow"
        );
        assert!(!shape.anchor_x_from_margin);
        assert!(!shape.anchor_y_from_para);
        assert_eq!(
            shape.fill.as_ref().and_then(|fill| match fill {
                ShapeFill::Solid { color } => Some(color.as_str()),
                _ => None,
            }),
            Some("009989")
        );
        assert_eq!(shape.text_blocks[0].text, "Typical Application");
        assert!(
            shape.anchor_acquisition.is_none(),
            "wp:inline must not acquire floating-anchor semantics"
        );
    }

    #[test]
    fn wps_blip_fill_is_preserved_and_blocks_theme_fill_fallback() {
        let media = HashMap::from([(
            "rIdOverlay".to_string(),
            "word/media/overlay.png".to_string(),
        )]);
        let runs = inline_shape_runs(
            r#"<a:blipFill>
                 <a:blip r:embed="rIdOverlay"><a:alphaModFix amt="75000"/></a:blip>
                 <a:srcRect l="12500" b="25000"/>
                 <a:stretch><a:fillRect l="10000" r="-7574"/></a:stretch>
               </a:blipFill>"#,
            &media,
        );
        let [DocRun::Shape(shape)] = runs.as_slice() else {
            panic!("expected one image-filled WPS ShapeRun, got {runs:?}");
        };
        let json = serde_json::to_value(shape.fill.as_ref().expect("direct image fill"))
            .expect("image fill serializes");
        assert_eq!(json["fillType"], "image");
        assert_eq!(json["imagePath"], "word/media/overlay.png");
        assert_eq!(json["mimeType"], "image/png");
        assert_eq!(json["srcRect"]["l"], 0.125);
        assert_eq!(json["srcRect"]["b"], 0.25);
        assert_eq!(json["fillRect"]["l"], 0.1);
        assert_eq!(json["fillRect"]["r"], -0.07574);
        // alphaModFix is an ordered effect, never also paint-time alpha.
        assert!(json.get("alpha").is_none());
        assert_eq!(
            json["blipEffects"],
            serde_json::json!([{"type": "alphaModFix", "amt": 0.75}])
        );
    }

    #[test]
    fn wps_tiled_blip_fill_retains_authored_tile_without_stretch() {
        let media = HashMap::from([(
            "rIdOverlay".to_string(),
            "word/media/overlay.png".to_string(),
        )]);
        let runs = inline_shape_runs(
            r#"<a:blipFill dpi="192">
                 <a:blip r:embed="rIdOverlay"/>
                 <a:tile tx="12700" ty="-25400" sx="50000" sy="75000" flip="xy" algn="ctr"/>
               </a:blipFill>"#,
            &media,
        );
        let [DocRun::Shape(shape)] = runs.as_slice() else {
            panic!("expected one tiled WPS ShapeRun, got {runs:?}");
        };
        let json = serde_json::to_value(shape.fill.as_ref().expect("direct tiled fill"))
            .expect("tiled fill serializes");
        assert!(json.get("fillRect").is_none());
        assert_eq!(json["tile"]["tx"], 12_700);
        assert_eq!(json["tile"]["ty"], -25_400);
        assert_eq!(json["tile"]["sx"], 0.5);
        assert_eq!(json["tile"]["sy"], 0.75);
        assert_eq!(json["tile"]["flip"], "xy");
        assert_eq!(json["tile"]["algn"], "ctr");
        // Word sizes the tile by the picture's own resolution.
        assert!(!json.to_string().contains("192"));
    }

    #[test]
    fn parse_wsp_shape_retains_zero_axis_custom_paths_only_with_valid_extent() {
        let parse_shape = |cx: &str, cy: &str, guide: bool| {
            let path_x = if cx == "0" { 0 } else { 381000 };
            let path_y = if guide {
                "ss".to_string()
            } else {
                (if cy == "0" { 0 } else { 381000 }).to_string()
            };
            let xml = format!(
                r#"<wps:wsp
                     xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                     xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                     <wps:spPr>
                       <a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>
                       <a:custGeom><a:pathLst><a:path w="381000" h="381000">
                         <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
                         <a:lnTo><a:pt x="{path_x}" y="{path_y}"/></a:lnTo>
                       </a:path></a:pathLst></a:custGeom>
                       <a:noFill/><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>
                     </wps:spPr>
                   </wps:wsp>"#,
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            parse_wsp_shape(
                &StyleMap::default(),
                &mut NumberingMap::default(),
                doc.root_element(),
                &ThemeColors::default(),
                &HashMap::new(),
                &ChartMap::default(),
                &HashMap::new(),
                DepthGuard::root(),
                0.0,
                true,
                0.0,
                true,
                &AnchorMeta::default(),
                None,
                None,
                0,
            )
        };

        for (cx, cy, endpoint) in [("381000", "0", (1.0, 0.0)), ("0", "381000", (0.0, 1.0))] {
            let shape = parse_shape(cx, cy, false).expect("single zero-axis custom path parses");
            assert_eq!(
                (shape.width_pt, shape.height_pt),
                (
                    cx.parse::<f64>().unwrap() / 12700.0,
                    cy.parse::<f64>().unwrap() / 12700.0
                )
            );
            assert_eq!(shape.stroke_width, 1.0);
            let PathCmd::LineTo { x, y } = shape.subpaths[0][1] else {
                panic!("expected custom line endpoint")
            };
            assert!(x.is_finite() && y.is_finite());
            assert_eq!((x, y), endpoint);
        }
        assert!(
            parse_shape("0", "0", false).is_none(),
            "both-zero custom extent remains rejected"
        );
        assert!(
            parse_shape("-381000", "381000", false).is_none(),
            "negative extent remains rejected"
        );
        for (cx, cy) in [("NaN", "0"), ("inf", "0"), ("0", "NaN"), ("0", "inf")] {
            assert!(
                parse_shape(cx, cy, false).is_none(),
                "non-finite extent is rejected"
            );
        }
        let guided = parse_shape("0", "381000", true).expect("zero-axis guided path parses");
        assert!(
            matches!(guided.subpaths[0][1], PathCmd::LineTo { x: 0.0, y: 0.0 }),
            "ss is min(shape width, shape height), including a zero shape axis"
        );
    }

    #[test]
    fn wp_inline_group_keeps_rotated_children_in_one_flow_object() {
        let xml = r#"<w:drawing
          xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
          xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
          xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wp:inline><wp:extent cx="2540000" cy="635000"/>
            <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
              <wpg:wgp>
                <wpg:grpSpPr><a:xfrm><a:off x="127000" y="254000"/><a:ext cx="1270000" cy="317500"/><a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="317500"/></a:xfrm></wpg:grpSpPr>
                <wps:wsp><wps:spPr><a:xfrm rot="-5400000"><a:off x="254000" y="127000"/><a:ext cx="254000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>
                  <wps:txbx><w:txbxContent><w:p><w:r><w:t>ALPHA</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/>
                </wps:wsp>
                <wps:wsp><wps:spPr><a:xfrm rot="-5400000"><a:off x="635000" y="127000"/><a:ext cx="254000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>
                  <wps:txbx><w:txbxContent><w:p><w:r><w:t>BETA</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr upright="true"/>
                </wps:wsp>
                <pic:pic><pic:blipFill><a:blip r:embed="rIdOverlay"/></pic:blipFill>
                  <pic:spPr><a:xfrm><a:off x="1016000" y="127000"/><a:ext cx="127000" cy="127000"/></a:xfrm></pic:spPr>
                </pic:pic>
              </wpg:wgp>
            </a:graphicData></a:graphic>
          </wp:inline>
        </w:drawing>"#;
        let doc = roxmltree::Document::parse(xml).expect("inline WPG fixture");
        let runs = parse_inline_drawing_impl(
            &StyleMap::default(),
            &mut NumberingMap::default(),
            doc.root_element(),
            &HashMap::from([("rIdOverlay".into(), "word/media/overlay.png".into())]),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            DepthGuard::root(),
        );
        let [DocRun::Shape(group)] = runs.as_slice() else {
            panic!("expected one inline group flow object, got {runs:?}");
        };
        assert!(group.inline);
        assert_eq!(
            group.inline_object_origin,
            Some(InlineObjectOrigin::DrawingMl)
        );
        assert_eq!((group.width_pt, group.height_pt), (200.0, 50.0));
        let [TextBoxBlockWire::Body(BodyElement::Paragraph(paragraph))] =
            group.text_box_content.as_slice()
        else {
            panic!("expected a retained child drawing story");
        };
        assert_eq!(paragraph.runs.len(), 3);
        let DocRun::Image(image) = &paragraph.runs[2] else {
            panic!("expected retained group image");
        };
        assert!(image.anchor);
        assert!(image.anchor_acquisition.is_none());
        assert_eq!(image.image_path, "word/media/overlay.png");
        assert_eq!((image.anchor_x_pt, image.anchor_y_pt), (160.0, 20.0));
        assert_eq!((image.width_pt, image.height_pt), (20.0, 20.0));
        let children: Vec<_> = paragraph
            .runs
            .iter()
            .take(2)
            .enumerate()
            .map(|(source_index, run)| {
                let DocRun::Shape(shape) = run else {
                    panic!("expected group shape")
                };
                assert!(!shape.inline, "children must not advance the paragraph pen");
                assert_eq!(
                    shape.z_order, source_index as u32,
                    "source order owns inline group painting"
                );
                assert!(shape.anchor_acquisition.is_none());
                assert_eq!(shape.rotation, -90.0);
                assert_eq!(
                    shape.text_upright,
                    (shape.text_blocks[0].text == "BETA").then_some(true)
                );
                assert_eq!((shape.width_pt, shape.height_pt), (40.0, 20.0));
                (
                    shape.text_blocks[0].text.as_str(),
                    shape.anchor_x_pt,
                    shape.anchor_y_pt,
                )
            })
            .collect();
        assert_eq!(children, vec![("ALPHA", 40.0, 20.0), ("BETA", 100.0, 20.0)]);

        // The wp:extent frame is twice as wide as the group: it stretches the
        // turned box of a nested child as an enclosing group would.
        let nested_xml = xml
            .replace("<wp:extent cx=\"2540000\" cy=\"635000\"/>", "<wp:extent cx=\"2540000\" cy=\"317500\"/>")
            .replace("<wps:wsp>", "<wpg:grpSp><wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"1270000\" cy=\"317500\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"1270000\" cy=\"317500\"/></a:xfrm></wpg:grpSpPr><wps:wsp>")
            .replace("</wps:wsp>", "</wps:wsp></wpg:grpSp>");
        let nested_doc = roxmltree::Document::parse(&nested_xml).unwrap();
        let nested_runs = parse_inline_drawing_impl(
            &StyleMap::default(),
            &mut NumberingMap::default(),
            nested_doc.root_element(),
            &HashMap::from([("rIdOverlay".into(), "word/media/overlay.png".into())]),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            DepthGuard::root(),
        );
        let [DocRun::Shape(nested_group)] = nested_runs.as_slice() else {
            panic!("group missing")
        };
        let TextBoxBlockWire::Body(BodyElement::Paragraph(nested_paragraph)) =
            &nested_group.text_box_content[0]
        else {
            panic!("story missing")
        };
        let DocRun::Shape(nested_leaf) = &nested_paragraph.runs[0] else {
            panic!("leaf missing")
        };
        assert_eq!((nested_leaf.width_pt, nested_leaf.height_pt), (20.0, 20.0));

        let outer_xml = format!(
            r#"<w:drawing
          xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
          xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wp:inline><wp:extent cx="3810000" cy="1270000"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
          <wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3810000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr>
          <wps:txbx><w:txbxContent><w:p><w:r><w:t>OUTER</w:t></w:r><w:r>{xml}</w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/>
          </wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>"#
        );
        let outer_doc = roxmltree::Document::parse(&outer_xml).unwrap();
        let outer_runs = parse_inline_drawing_impl(
            &StyleMap::default(),
            &mut NumberingMap::default(),
            outer_doc.root_element(),
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            DepthGuard::root(),
        );
        let [DocRun::Shape(outer)] = outer_runs.as_slice() else {
            panic!("outer shape missing")
        };
        assert_eq!(
            (outer.width_pt, outer.height_pt),
            (300.0, 100.0),
            "a nested drawing cannot replace its containing inline shape"
        );
        assert!(outer.text_blocks[0].text.starts_with("OUTER"));
    }

    /// word-story-vml-page-position: an absolute VML shape in a text box or
    /// note story is placed from the page origin; text box text/line frames
    /// that wrap keep the top-margin floor; note shapes do not wrap.
    #[test]
    fn story_vml_shapes_take_page_positions() {
        const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="urn:schemas-microsoft-com:office:word""#;
        let rect = |frames: &str, wrap: &str| {
            format!(
                r#"<w:r><w:pict><v:rect style="position:absolute;margin-left:300pt;margin-top:0;width:40pt;height:20pt;{frames}" fillcolor="black" stroked="f"><w10:wrap type="{wrap}"/></v:rect></w:pict></w:r>"#
            )
        };
        let text = "mso-position-horizontal-relative:text;mso-position-vertical-relative:text";
        let margin =
            "mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin";
        for (host, frames, wrap, floor, note) in [
            ("txbx", text, "square", true, false),
            ("txbx", margin, "square", false, false),
            ("txbx", text, "none", false, false),
            ("footnote", text, "square", false, true),
            ("endnote", text, "topAndBottom", false, true),
            ("body", text, "square", false, false),
        ] {
            let run = rect(frames, wrap);
            let xml = match host {
                "txbx" => format!(
                    r#"<w:root {NS}><w:txbxContent><w:p>{run}</w:p></w:txbxContent></w:root>"#
                ),
                "body" => format!(r#"<w:root {NS}><w:p>{run}</w:p></w:root>"#),
                note => format!(
                    r#"<w:root {NS}><w:{note} w:id="1"><w:p>{run}</w:p></w:{note}></w:root>"#
                ),
            };
            let doc = roxmltree::Document::parse(&xml).expect("fixture");
            let shape = doc
                .descendants()
                .find(|node| node.tag_name().name() == "rect")
                .expect("rect");
            let acquisition = vml_word_anchor_acquisition(
                shape,
                None,
                shape.attribute("style").unwrap(),
                40.0,
                20.0,
            );
            let case = format!("{host} {frames} {wrap}");
            let expected_frames = if host == "body" {
                (Some("column"), Some("paragraph"))
            } else {
                (Some("page"), Some("page"))
            };
            assert_eq!(
                (
                    acquisition.horizontal.relative_from.as_deref(),
                    acquisition.vertical.relative_from.as_deref()
                ),
                expected_frames,
                "{case}"
            );
            assert!(
                matches!(
                    acquisition.horizontal.choice,
                    AnchorAxisChoiceWire::Offset { value_pt } if value_pt == 300.0
                ),
                "{case}"
            );
            if host != "body" {
                assert!(
                    matches!(
                        acquisition.vertical.choice,
                        AnchorAxisChoiceWire::Offset { value_pt } if value_pt == 0.0
                    ),
                    "{case}"
                );
            }
            assert_eq!(acquisition.story_top_margin_floor, floor, "{case}");
            // The VML provenance word-layout-in-cell-reference-box excludes.
            assert!(acquisition.vml, "{case}");
            assert_eq!(
                matches!(acquisition.wrap.kind, AnchorWrapKindWire::None),
                note || wrap == "none",
                "{case}"
            );
        }
    }

    /// word-story-vml-page-position: alignment and percentage positions keep
    /// their authored frames; a vertical alignment against the text frame
    /// takes the page top.
    #[test]
    fn story_vml_alignment_keeps_its_frames() {
        const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:v="urn:schemas-microsoft-com:vml" xmlns:w10="urn:schemas-microsoft-com:office:word""#;
        let acquire = |host: &str, position: &str| {
            let run = format!(
                r#"<w:r><w:pict><v:rect style="position:absolute;margin-left:300pt;margin-top:50pt;width:40pt;height:20pt;{position}" fillcolor="black" stroked="f"><w10:wrap type="none"/></v:rect></w:pict></w:r>"#
            );
            let xml = if host == "txbx" {
                format!(r#"<w:root {NS}><w:txbxContent><w:p>{run}</w:p></w:txbxContent></w:root>"#)
            } else {
                format!(
                    r#"<w:root {NS}><w:footnote w:id="1"><w:p>{run}</w:p></w:footnote></w:root>"#
                )
            };
            let doc = roxmltree::Document::parse(&xml).expect("fixture");
            let shape = doc
                .descendants()
                .find(|node| node.tag_name().name() == "rect")
                .unwrap();
            vml_word_anchor_acquisition(shape, None, shape.attribute("style").unwrap(), 40.0, 20.0)
        };
        for host in ["txbx", "footnote"] {
            let aligned = acquire(host, "mso-position-horizontal:center;mso-position-vertical:bottom;mso-position-horizontal-relative:margin;mso-position-vertical-relative:page");
            assert_eq!(aligned.horizontal.relative_from.as_deref(), Some("margin"));
            assert!(
                matches!(&aligned.horizontal.choice, AnchorAxisChoiceWire::Align { value } if value == "center")
            );
            assert_eq!(aligned.vertical.relative_from.as_deref(), Some("page"));
            assert!(
                matches!(&aligned.vertical.choice, AnchorAxisChoiceWire::Align { value } if value == "bottom")
            );
            let percent = acquire(host, "mso-left-percent:500;mso-top-percent:200;mso-position-horizontal-relative:page;mso-position-vertical-relative:margin");
            assert!(matches!(
                percent.horizontal.choice,
                AnchorAxisChoiceWire::Percent { .. }
            ));
            assert_eq!(percent.vertical.relative_from.as_deref(), Some("margin"));
            let text = acquire(host, "mso-position-horizontal:center;mso-position-vertical:bottom;mso-position-horizontal-relative:text;mso-position-vertical-relative:text");
            assert_eq!(text.horizontal.relative_from.as_deref(), Some("column"));
            assert_eq!(text.vertical.relative_from.as_deref(), Some("page"));
            assert!(
                matches!(text.vertical.choice, AnchorAxisChoiceWire::Offset { value_pt } if value_pt == 0.0)
            );
            // Numeric offsets keep the page origin.
            let numeric = acquire(
                host,
                "mso-position-horizontal-relative:margin;mso-position-vertical-relative:margin",
            );
            assert_eq!(numeric.vertical.relative_from.as_deref(), Some("page"));
            assert!(
                matches!(numeric.vertical.choice, AnchorAxisChoiceWire::Offset { value_pt } if value_pt == 50.0)
            );
        }
    }

    /// word-story-anchor-inline: an anchored picture in a footnote or endnote
    /// story is the story's inline object; outside those stories (a header
    /// here) the anchor keeps floating.
    #[test]
    fn note_story_anchors_flow_inline() {
        const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
        let drawing = r#"<w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
            <wp:simplePos x="0" y="0"/>
            <wp:positionH relativeFrom="column"><wp:posOffset>3810000</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
            <wp:extent cx="508000" cy="254000"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="d"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr>
              <pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill>
              <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="508000" cy="254000"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic>
            </a:graphicData></a:graphic></wp:anchor></w:drawing>"#;
        let media = HashMap::from([("rIdImg".into(), "word/media/p.png".into())]);
        for (root, story, inline) in [
            ("footnotes", "footnote", true),
            ("endnotes", "endnote", true),
            ("hdr", "p", false),
        ] {
            let xml = if story == "p" {
                format!(r#"<w:{root} {NS}><w:p><w:r>{drawing}</w:r></w:p></w:{root}>"#)
            } else {
                format!(
                    r#"<w:{root} {NS}><w:{story} w:id="1"><w:p><w:r>{drawing}</w:r></w:p></w:{story}></w:{root}>"#
                )
            };
            let doc = roxmltree::Document::parse(&xml).expect("story fixture");
            let node = doc
                .descendants()
                .find(|node| node.has_tag_name((W_NS, "drawing")))
                .expect("drawing");
            let runs = parse_inline_drawing_impl(
                &StyleMap::default(),
                &mut NumberingMap::default(),
                node,
                &media,
                &ChartMap::default(),
                &HashMap::new(),
                &ThemeColors::default(),
                DepthGuard::root(),
            );
            let [DocRun::Image(image)] = runs.as_slice() else {
                panic!("{root}: one picture, got {runs:?}")
            };
            assert_eq!(image.anchor, !inline, "{root}");
            assert_eq!(image.anchor_acquisition.is_none(), inline, "{root}");
            assert_eq!((image.width_pt, image.height_pt), (40.0, 20.0), "{root}");
        }
    }

    /// ECMA-376 §17.3.3.9 / §20.4.2.3 / §20.4.2.8 — `wp:inline` and `wp:anchor`
    /// are children of `w:drawing`. A drawing nested in a text box story owns
    /// its own container, so it must not decide whether the containing drawing
    /// is inline or floating, nor supply the containing drawing's geometry.
    #[test]
    fn nested_drawing_container_does_not_classify_containing_drawing() {
        const NS: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
          xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#;
        // Picture 50pt x 25pt.
        fn image(floating: bool) -> String {
            let (open, close) = container(floating);
            format!(
                r#"<w:drawing>{open}<wp:extent cx="635000" cy="317500"/><wp:docPr id="2" name="Inner"/>
                <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill>
                <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="635000" cy="317500"/></a:xfrm></pic:spPr></pic:pic>
                </a:graphicData></a:graphic>{close}</w:drawing>"#
            )
        }
        fn container(floating: bool) -> (&'static str, &'static str) {
            if floating {
                (
                    r#"<wp:anchor behindDoc="0" relativeHeight="1"><wp:simplePos x="0" y="0"/>
                    <wp:positionH relativeFrom="column"><wp:posOffset>127000</wp:posOffset></wp:positionH>
                    <wp:positionV relativeFrom="paragraph"><wp:posOffset>254000</wp:posOffset></wp:positionV>"#,
                    r#"<wp:wrapSquare wrapText="bothSides"/></wp:anchor>"#,
                )
            } else {
                ("<wp:inline>", "</wp:inline>")
            }
        }
        // Text box 300pt x 100pt whose story is BEFORE, nested picture, AFTER.
        let text_box = |outer_floating: bool, inner_floating: bool| {
            let (open, close) = container(outer_floating);
            let inner = image(inner_floating);
            format!(
                r#"<w:drawing {NS}>{open}<wp:extent cx="3810000" cy="1270000"/><wp:docPr id="1" name="Outer"/>
                <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                <wps:wsp><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3810000" cy="1270000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr>
                <wps:txbx><w:txbxContent><w:p><w:r><w:t>BEFORE</w:t></w:r><w:r>{inner}</w:r><w:r><w:t>AFTER</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/>
                </wps:wsp></a:graphicData></a:graphic>{close}</w:drawing>"#
            )
        };
        let media = HashMap::from([("rIdImg".into(), "word/media/inner.png".into())]);
        let parse = |xml: &str| {
            let doc = roxmltree::Document::parse(xml).expect("drawing fixture");
            parse_inline_drawing_impl(
                &StyleMap::default(),
                &mut NumberingMap::default(),
                doc.root_element(),
                &media,
                &ChartMap::default(),
                &HashMap::new(),
                &ThemeColors::default(),
                DepthGuard::root(),
            )
        };

        for outer_floating in [false, true] {
            for inner_floating in [false, true] {
                let case =
                    format!("outer floating={outer_floating}, inner floating={inner_floating}");
                let runs = parse(&text_box(outer_floating, inner_floating));
                let [DocRun::Shape(outer)] = runs.as_slice() else {
                    panic!("{case}: outer text box must survive, got {runs:?}")
                };
                assert_eq!(outer.inline, !outer_floating, "{case}: outer container");
                assert_eq!((outer.width_pt, outer.height_pt), (300.0, 100.0), "{case}");
                if outer_floating {
                    assert_eq!(
                        (outer.anchor_x_pt, outer.anchor_y_pt),
                        (10.0, 20.0),
                        "{case}"
                    );
                }
                let TextBoxBlockWire::Body(BodyElement::Paragraph(story)) =
                    &outer.text_box_content[0]
                else {
                    panic!("{case}: story missing")
                };
                let texts: Vec<&str> = story
                    .runs
                    .iter()
                    .filter_map(|run| match run {
                        DocRun::Text(text) => Some(text.text.as_str()),
                        _ => None,
                    })
                    .collect();
                assert_eq!(texts, vec!["BEFORE", "AFTER"], "{case}: surrounding text");
                let images: Vec<&ImageRun> = story
                    .runs
                    .iter()
                    .filter_map(|run| match run {
                        DocRun::Image(image) => Some(image.as_ref()),
                        _ => None,
                    })
                    .collect();
                let [inner] = images.as_slice() else {
                    panic!("{case}: nested picture missing")
                };
                // word-story-anchor-inline: a text box story lays either
                // container out inline.
                assert!(!inner.anchor, "{case}: inner container");
                assert_eq!((inner.width_pt, inner.height_pt), (50.0, 25.0), "{case}");
            }
        }

        // Ordinary pictures keep their own classification.
        for floating in [false, true] {
            let runs =
                parse(&image(floating).replacen("<w:drawing>", &format!("<w:drawing {NS}>"), 1));
            let [DocRun::Image(picture)] = runs.as_slice() else {
                panic!("plain picture missing (floating={floating})")
            };
            assert_eq!(picture.anchor, floating);
            assert_eq!((picture.width_pt, picture.height_pt), (50.0, 25.0));
        }

        // ECMA-376 Part 3 §9.3–9.4: an `mc:AlternateContent` child of
        // `w:drawing` is replaced by its selected branch, whose container is
        // then the drawing's own.
        const MC: &str = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:unk="urn:unknown""#;
        let wrap = |drawing: String, choice_requires: &str, fallback: Option<String>| {
            let (open_tag, rest) = drawing.split_once('>').expect("drawing start tag");
            let body = rest.strip_suffix("</w:drawing>").expect("drawing end tag");
            let fallback = fallback
                .map(|fallback| {
                    let (_, fallback_rest) = fallback.split_once('>').unwrap();
                    format!(
                        "<mc:Fallback>{}</mc:Fallback>",
                        fallback_rest.strip_suffix("</w:drawing>").unwrap()
                    )
                })
                .unwrap_or_default();
            format!(
                r#"{open_tag} {MC}><mc:AlternateContent><mc:Choice Requires="{choice_requires}">{body}</mc:Choice>{fallback}</mc:AlternateContent></w:drawing>"#
            )
        };
        for floating in [false, true] {
            let plain = image(floating).replacen("<w:drawing>", &format!("<w:drawing {NS}>"), 1);
            let runs = parse(&wrap(plain.clone(), "wp", None));
            let [DocRun::Image(picture)] = runs.as_slice() else {
                panic!("MCE-wrapped picture missing (floating={floating}): {runs:?}")
            };
            assert_eq!(picture.anchor, floating);
            // An unsupported Choice selects the Fallback's container.
            let runs = parse(&wrap(plain.clone(), "unk", Some(image(!floating))));
            let [DocRun::Image(picture)] = runs.as_slice() else {
                panic!("MCE fallback picture missing (floating={floating}): {runs:?}")
            };
            assert_eq!(picture.anchor, !floating, "Fallback owns the container");
        }
        // An `mc:ProcessContent` wrapper (Part 3 §9.2) is searched through, so
        // its container is the drawing's own.
        for floating in [false, true] {
            let (open_tag, rest) = image(floating)
                .replacen("<w:drawing>", &format!("<w:drawing {NS}>"), 1)
                .split_once('>')
                .map(|(open_tag, rest)| (open_tag.to_string(), rest.to_string()))
                .unwrap();
            let body = rest.strip_suffix("</w:drawing>").unwrap();
            let xml = format!(
                r#"{open_tag} {MC} mc:Ignorable="unk" mc:ProcessContent="unk:wrap"><unk:wrap>{body}</unk:wrap></w:drawing>"#
            );
            let runs = parse(&xml);
            let [DocRun::Image(picture)] = runs.as_slice() else {
                panic!("ProcessContent-wrapped picture missing (floating={floating}): {runs:?}")
            };
            assert_eq!(picture.anchor, floating);
        }
        // CT_Drawing is an unbounded choice of wp:anchor / wp:inline: every
        // container is acquired in document order, and a hidden one does not
        // suppress its visible siblings.
        let containers = |first_hidden: bool| {
            let first = image(false).replacen(
                r#"name="Inner"/>"#,
                if first_hidden {
                    r#"name="Inner" hidden="1"/>"#
                } else {
                    r#"name="Inner"/>"#
                },
                1,
            );
            let (_, first_rest) = first.split_once('>').unwrap();
            let (_, second_rest) = image(true)
                .split_once('>')
                .map(|(a, b)| (a.to_string(), b.to_string()))
                .unwrap();
            format!(
                "<w:drawing {NS}>{}{}",
                first_rest.strip_suffix("</w:drawing>").unwrap(),
                second_rest
            )
        };
        let runs = parse(&containers(true));
        let [DocRun::Image(visible)] = runs.as_slice() else {
            panic!("visible sibling container missing: {runs:?}")
        };
        assert!(visible.anchor);
        let runs = parse(&containers(false));
        let anchors: Vec<bool> = runs
            .iter()
            .map(|run| match run {
                DocRun::Image(picture) => picture.anchor,
                other => panic!("unexpected run {other:?}"),
            })
            .collect();
        assert_eq!(
            anchors,
            vec![false, true],
            "both containers, document order"
        );

        // Each floating container is its own anchor occurrence and receives its
        // own host metrics, immediately before its runs.
        let metrics = AnchorHostMetrics {
            font_size: 11.0,
            font_family: None,
            font_family_east_asia: None,
            bold: false,
            italic: false,
            anchor_occurrence_id: None,
            list_label: None,
        };
        for first_floating in [false, true] {
            let first = image(first_floating);
            let (_, first_rest) = first.split_once('>').unwrap();
            let second = image(true);
            let (_, second_rest) = second.split_once('>').unwrap();
            let xml = format!(
                "<w:drawing {NS}>{}{second_rest}",
                first_rest.strip_suffix("</w:drawing>").unwrap()
            );
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let runs = parse_inline_drawing(
                &StyleMap::default(),
                &mut NumberingMap::default(),
                doc.root_element(),
                &media,
                &ChartMap::default(),
                &HashMap::new(),
                &ThemeColors::default(),
                DepthGuard::root(),
                &mut Vec::new(),
                &|runs| prepend_anchor_host_metrics(runs, &metrics),
            );
            let mut hosts = Vec::new();
            let mut pending_host = None;
            for run in &runs {
                match run {
                    DocRun::AnchorHost(host) => {
                        assert!(pending_host.is_none(), "one host per occurrence");
                        pending_host = Some(host.anchor_occurrence_id.clone());
                    }
                    DocRun::Image(picture) if picture.anchor => {
                        let id = picture
                            .anchor_acquisition
                            .as_ref()
                            .map(|facts| facts.occurrence_id.clone());
                        assert!(id.is_some());
                        assert_eq!(
                            pending_host.take(),
                            Some(id.clone()),
                            "host precedes its own occurrence"
                        );
                        hosts.push(id);
                    }
                    DocRun::Image(_) => {
                        assert!(pending_host.is_none(), "inline picture has no host")
                    }
                    other => panic!("unexpected run {other:?}"),
                }
            }
            let expected = if first_floating { 2 } else { 1 };
            assert_eq!(hosts.len(), expected, "first floating={first_floating}");
            if first_floating {
                assert_ne!(hosts[0], hosts[1], "distinct occurrences");
            }
        }

        // Nested wrappers and alternate content are searched through in
        // document order.
        let depth_xml = {
            let plain = image(false);
            let (_, rest) = plain.split_once('>').unwrap();
            let body = rest.strip_suffix("</w:drawing>").unwrap();
            let levels = 200;
            format!(
                r#"<w:drawing {NS} {MC} mc:Ignorable="unk" mc:ProcessContent="unk:wrap">{}<mc:AlternateContent><mc:Choice Requires="wp">{body}</mc:Choice></mc:AlternateContent>{}</w:drawing>"#,
                "<unk:wrap>".repeat(levels),
                "</unk:wrap>".repeat(levels)
            )
        };
        let runs = parse(&depth_xml);
        assert!(matches!(runs.as_slice(), [DocRun::Image(picture)] if !picture.anchor));

        // The wrapped outer text box still ignores its nested picture's anchor.
        let runs = parse(&wrap(text_box(false, true), "wp", None));
        let [DocRun::Shape(outer)] = runs.as_slice() else {
            panic!("MCE-wrapped text box missing: {runs:?}")
        };
        assert!(outer.inline);
        assert_eq!((outer.width_pt, outer.height_pt), (300.0, 100.0));
    }
}

// ECMA-376 §20.1.4.1.17 `<wps:style><a:fontRef>` — the shape's DEFAULT text
// color. A `<wps:txbx>` run that sets no `<w:color>` of its own inherits this
// (sample-28's white Arabic cover banner: the runs carry no color, so Word draws
// them in the fontRef's `lt1` = white). Mirrors pptx's placeholder fontRef color
// (shape.rs). These tests pin the parser's `ShapeRun.default_text_color`.
#[cfg(test)]
mod shape_fontref_color_tests {
    use super::*;

    /// A theme whose `lt1`/`dk1`/`accent1` slots are known, matching sample-28's
    /// scheme (`lt1 = window/FFFFFF`, `dk1 = windowText/000000`).
    fn theme() -> ThemeColors {
        ThemeColors::parse(
            r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <a:themeElements><a:clrScheme name="t">
                   <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
                   <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
                   <a:dk2><a:srgbClr val="44546A"/></a:dk2>
                   <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
                   <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
                 </a:clrScheme></a:themeElements>
               </a:theme>"#,
        )
    }

    /// Build a minimal `<wps:wsp>` with the given `<wps:style>` fragment and a
    /// one-run text box, then parse it into a `ShapeRun` via `parse_wsp_shape`.
    fn shape_with_style(style: &str) -> ShapeRun {
        let xml = format!(
            r#"<wps:wsp
                 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
                 xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                 <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="1270000"/></a:xfrm>
                   <a:prstGeom prst="rect"/></wps:spPr>
                 {style}
                 <wps:txbx><w:txbxContent><w:p><w:r><w:t>الملاحق</w:t></w:r></w:p></w:txbxContent></wps:txbx>
               </wps:wsp>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let mut num_map = NumberingMap::default();
        parse_wsp_shape(
            &StyleMap::default(),
            &mut num_map,
            doc.root_element(),
            &theme(),
            &HashMap::new(),
            &ChartMap::default(),
            &HashMap::new(),
            DepthGuard::root(),
            0.0,
            true,
            0.0,
            true,
            &AnchorMeta::default(),
            None,
            None,
            0,
        )
        .expect("shape parses")
    }

    /// sample-28's cover banner: `<a:fontRef idx="minor"><a:schemeClr val="lt1"/>`
    /// resolves `lt1` → window → FFFFFF (white). The `@idx` is ignored (color axis
    /// only). This is the value that gives a color-less run its white text.
    #[test]
    fn fontref_scheme_color_resolves_shape_default_text_color() {
        let shape = shape_with_style(
            r#"<wps:style><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style>"#,
        );
        assert_eq!(
            shape.default_text_color.as_deref(),
            Some("FFFFFF"),
            "fontRef schemeClr lt1 → white"
        );
    }

    /// A `<a:fontRef>` with an explicit srgbClr resolves that hex directly, and a
    /// `<a:lumMod>`/`<a:lumOff>` transform on the inner scheme color is honored —
    /// the same DrawingML grammar the fill/stroke path uses.
    #[test]
    fn fontref_srgb_and_scheme_transform() {
        let srgb = shape_with_style(
            r#"<wps:style><a:fontRef idx="major"><a:srgbClr val="C0504D"/></a:fontRef></wps:style>"#,
        );
        assert_eq!(srgb.default_text_color.as_deref(), Some("C0504D"));

        // accent1 (4472C4) with lumMod 50% darkens it; assert it resolves to SOME
        // color that is not the untransformed base (the transform is applied, not
        // dropped). The exact hex is owned by the shared color grammar.
        let transformed = shape_with_style(
            r#"<wps:style><a:fontRef idx="minor"><a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr></a:fontRef></wps:style>"#,
        );
        let c = transformed
            .default_text_color
            .as_deref()
            .expect("transformed accent1 resolves");
        assert_ne!(c, "4472C4", "lumMod transform must alter the base accent1");
    }

    /// No `<wps:style>` (or a style with no `<a:fontRef>`) ⇒ `default_text_color`
    /// stays None, so a color-less run keeps falling back to the document/theme
    /// default (black). This is the no-regression case for the many existing text
    /// boxes that carry run colors or rely on the black default.
    #[test]
    fn absent_fontref_leaves_default_text_color_none() {
        let no_style = shape_with_style("");
        assert_eq!(no_style.default_text_color, None, "no <wps:style> ⇒ None");

        let style_without_fontref = shape_with_style(
            r#"<wps:style><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef></wps:style>"#,
        );
        assert_eq!(
            style_without_fontref.default_text_color, None,
            "style with no <a:fontRef> ⇒ None"
        );
    }
}
