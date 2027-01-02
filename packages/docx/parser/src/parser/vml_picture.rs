//! VML pictures (`v:imagedata`) and the previews of OLE objects.
use super::*;

// Part 4 §19.1.2.11 crop insets; shared with the PPTX/XLSX VML OLE previews.
fn vml_image_crop(node: roxmltree::Node) -> Option<SrcRect> {
    ooxml_common::vml::imagedata_crop(node)
}

/// VML `id` is an object identifier. Only relationship-namespace id/pict
/// (or Office relid) reference an image; the generic namespace fallback would
/// let editor metadata shadow an inherited resource (Part 4 §19.1.2.5/.11).
pub(super) fn vml_image_relationship<'a>(node: roxmltree::Node<'a, '_>) -> Option<&'a str> {
    node.attribute((relationships::TRANSITIONAL, "id"))
        .or_else(|| node.attribute((relationships::STRICT, "id")))
        .or_else(|| node.attribute((relationships::TRANSITIONAL, "pict")))
        .or_else(|| node.attribute((relationships::STRICT, "pict")))
        .or_else(|| node.attribute((relationships::TRANSITIONAL, "href")))
        .or_else(|| node.attribute((relationships::STRICT, "href")))
        .or_else(|| {
            node.attributes()
                .find(|a| a.name() == "relid")
                .map(|a| a.value())
        })
}

pub(super) fn vml_image_source(
    node: roxmltree::Node,
    media_map: &HashMap<String, String>,
) -> Option<String> {
    if let Some(rid) = vml_image_relationship(node) {
        return media_map.get(rid).cloned();
    }
    // VML src is a URI rather than a relationship ID. Resolve package-relative
    // sources against this story's base; missing bytes use normal lazy resource
    // diagnostics. External URIs have no package part and remain unavailable.
    let path = ooxml_common::rels::resolve_part_name(
        media_map
            .get("\0vml-source-part")
            .map(String::as_str)
            .unwrap_or("word/document.xml"),
        node.attribute("src")?,
    )?;
    let key = ooxml_common::rels::part_name_equivalence_key(&path);
    Some(
        media_map
            .get(&format!("\0vml-part:{key}"))
            .cloned()
            .unwrap_or(path),
    )
}

pub(super) fn vml_image_run(
    shape: roxmltree::Node,
    definition: Option<roxmltree::Node>,
    image_path: String,
    width_pt: f64,
    height_pt: f64,
    imagedata: roxmltree::Node,
) -> ImageRun {
    let style = shape.attribute("style").unwrap_or("");
    // ECMA-376 Part 4 §19.1.2.19: an absolute VML image has its own
    // positioning and z-index even when it previews an embedded OLE object.
    let anchor =
        vml_css_str(style, "position").is_some_and(|value| value.eq_ignore_ascii_case("absolute"));
    let anchor_x_pt = if anchor {
        vml_numeric_offset_pt(style, "left", "margin-left")
    } else {
        0.0
    };
    let anchor_y_pt = if anchor {
        vml_numeric_offset_pt(style, "top", "margin-top")
    } else {
        0.0
    };
    let anchor_x_align = anchor.then(|| parse_vml_anchor_x_align(style)).flatten();
    let anchor_y_align = anchor.then(|| parse_vml_anchor_y_align(style)).flatten();
    let anchor_x_relative_from = anchor
        .then(|| parse_vml_anchor_x_relative_from(style))
        .flatten();
    let anchor_y_relative_from = anchor
        .then(|| parse_vml_anchor_y_relative_from(style))
        .flatten();
    let anchor_x_from_margin = anchor && anchor_x_relative_from.as_deref() != Some("page");
    let anchor_y_from_para = anchor
        && matches!(
            anchor_y_relative_from.as_deref(),
            None | Some("paragraph") | Some("line") | Some("character")
        );
    let anchor_acquisition =
        anchor.then(|| vml_word_anchor_acquisition(shape, definition, style, width_pt, height_pt));

    let mut picture = ImageRun {
        inline_object_font_facts: None,
        inline_position: None,
        inline_object_origin: None,
        inline_effect_extent: None,
        mime_type: mime_from_ext(&image_path).to_string(),
        image_path,
        svg_image_path: None,
        src_rect: vml_image_crop(imagedata),
        width_pt,
        height_pt,
        rotation: vml_css_rotation_deg(style),
        flip_h: vml_css_str(style, "flip").is_some_and(|value| value.contains('x')),
        flip_v: vml_css_str(style, "flip").is_some_and(|value| value.contains('y')),
        anchor,
        anchor_x_pt,
        anchor_y_pt,
        anchor_x_from_margin,
        anchor_y_from_para,
        color_replace_from: None,
        duotone: None,
        blip_effects: Vec::new(),
        alpha: None,
        wrap_mode: None,
        dist_top: 0.0,
        dist_bottom: 0.0,
        dist_left: 0.0,
        dist_right: 0.0,
        wrap_side: None,
        allow_overlap: true,
        anchor_x_align,
        anchor_y_align,
        anchor_x_relative_from,
        anchor_y_relative_from,
        anchor_acquisition,
        list_label: None,
        outline: None,
        geometry: None,
    };
    // Every VML picture path shares the effective imagedata effects.
    vml_image::apply_effects(&mut picture, shape, definition);
    picture
}

/// Standalone VML pictures (inline or anchored picts in any story, and OLE
/// previews) disclose imagedata effects `vml_image::incomplete` leaves
/// unapplied, through the same diagnostic as grouped VML leaves.
fn disclose_incomplete_vml_picture(
    shape: roxmltree::Node,
    definition: Option<roxmltree::Node>,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) {
    if vml_image::incomplete(shape, definition) {
        push_pending_parse_diagnostic(
            diagnostics,
            PARSE_DIAGNOSTIC_CODE_UNSUPPORTED_VML_CONTENT,
            PARSE_DIAGNOSTIC_SEVERITY_UNSUPPORTED_VML_CONTENT,
        );
    }
}

/// Parse a bare legacy VML `<w:pict>` picture — a `<v:shape>` (or
/// `<v:rect>`/`<v:roundrect>`/`<v:oval>`) carrying a `<v:imagedata r:id>`
/// (ECMA-376 Part 4 §19.1.2.11 imagedata) with NO surrounding `<w:object>`. This
/// is the non-OLE inline VML image form (e.g. a header picture Word emits as VML
/// rather than DrawingML). The rId maps to an embedded part via the media map,
/// and the draw size comes from the shape's CSS `style` width/height in pt
/// (§19.1.2.19). The result is an inline `ImageRun`, feeding the same image
/// pipeline as a DrawingML `<a:blip>` picture.
///
/// Returns `None` (leaving the pict to the text-box path) when:
///   - no shape carries a `<v:imagedata r:id>` (it is a filled/text panel), or
///   - the relevant shape is inside a `<v:group>` — a grouped shape's
///     width/height are expressed in the GROUP's coordinate system
///     (`coordsize`), not points, so treating them as pt would badly mis-size
///     the image. Resolving the group transform (child offset × group scale) is
///     handled by `vml_group` before this ungrouped-picture reader, or
///   - the rId does not resolve, or the shape has no positive pt dimensions.
pub(super) fn parse_vml_pict_image(
    pict: roxmltree::Node,
    media_map: &HashMap<String, String>,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) -> Option<ImageRun> {
    let is_shape = |n: &roxmltree::Node| {
        n.is_element() && matches!(n.tag_name().name(), "shape" | "rect" | "roundrect" | "oval")
    };
    // The first shape carrying an <v:imagedata r:id>, that is NOT nested in a
    // <v:group> (grouped geometry is in group units, handled elsewhere).
    // A picture inside the pict's own text box story belongs to that story's
    // run, not to this pict (whose shape is then the text box).
    // Only a group inside this pict counts: a text box story's own pict
    // inside an outer group is a pict of its own.
    let shape = story_bounded_descendants(pict).find(|n| {
        is_shape(n)
            && n.children()
                .any(|c| c.is_element() && c.tag_name().name() == "imagedata")
            && !n
                .ancestors()
                .take_while(|a| *a != pict)
                .any(|a| a.is_element() && a.tag_name().name() == "group")
    })?;

    let imagedata = shape
        .children()
        .find(|c| c.is_element() && c.tag_name().name() == "imagedata")?;
    let image_path = vml_image_source(imagedata, media_map)?;

    let style = shape.attribute("style").unwrap_or("");
    let width_pt = vml_css_length_pt(style, "width").unwrap_or(0.0);
    let height_pt = vml_css_length_pt(style, "height").unwrap_or(0.0);
    if width_pt <= 0.0 || height_pt <= 0.0 {
        return None;
    }

    Some(with_vml_shape_type(pict, shape, |definition| {
        disclose_incomplete_vml_picture(shape, definition, diagnostics);
        vml_image_run(
            shape, definition, image_path, width_pt, height_pt, imagedata,
        )
    }))
}

/// Extract the preview image from an embedded OLE object (`<w:object>`,
/// §17.3.3.19 CT_Object). Word represents the object's on-page appearance as a
/// legacy VML `<v:shape>` (or `<v:rect>`/`<v:roundrect>`/`<v:oval>`) carrying a
/// `<v:imagedata r:id>` — the rId of a rasterized preview part (usually
/// EMF/WMF). Resolve that part through the media map and return an `ImageRun`
/// with the VML shape's positioning and size, falling back to the
/// object's `w:dxaOrig`/`w:dyaOrig` (twentieths of a point) when the shape
/// omits explicit dimensions. Returns `None` when there is no drawable
/// `<v:imagedata>` (an icon-only or link-only object), preserving the prior
/// silent-skip rather than emitting a zero-sized or path-less image.
///
/// Note: CT_Object (§17.3.3.19) may hold a modern `<w:drawing>` as its first
/// child instead of (or beside) the VML fallback. The `object` run dispatcher
/// takes that drawing first (delegating to `parse_inline_drawing`); this
/// function is only reached when there is NO `<w:drawing>` child, so it handles
/// the pure legacy-VML preview form.
pub(super) fn parse_object_ole_image(
    object: roxmltree::Node,
    media_map: &HashMap<String, String>,
    diagnostics: &mut Vec<PendingParseDiagnostic>,
) -> Option<ImageRun> {
    // The preview lives in the first VML shape's `<v:imagedata r:id>`.
    let imagedata = object
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "imagedata")?;
    let rid = attr_ns(
        &imagedata,
        relationships::TRANSITIONAL,
        relationships::STRICT,
        "id",
    )?;
    let image_path = media_map.get(rid)?.clone();

    // Size: prefer the VML shape's CSS `style` width/height (pt); else the
    // object's `w:dxaOrig`/`w:dyaOrig` (1/20 pt). VML CSS lengths default to pt.
    let shape = object.descendants().find(|n| {
        n.is_element() && matches!(n.tag_name().name(), "shape" | "rect" | "roundrect" | "oval")
    })?;
    let style = shape.attribute("style").unwrap_or("");
    let dxa_pt = |name: &str| -> Option<f64> {
        attr_ns(
            &object,
            wordprocessingml::TRANSITIONAL,
            wordprocessingml::STRICT,
            name,
        )
        .and_then(|v| v.trim().parse::<f64>().ok())
        .map(|twentieths| twentieths / 20.0)
    };
    let width_pt = vml_css_length_pt(style, "width")
        .or_else(|| dxa_pt("dxaOrig"))
        .unwrap_or(0.0);
    let height_pt = vml_css_length_pt(style, "height")
        .or_else(|| dxa_pt("dyaOrig"))
        .unwrap_or(0.0);
    if width_pt <= 0.0 || height_pt <= 0.0 {
        return None;
    }

    Some(with_vml_shape_type(object, shape, |definition| {
        disclose_incomplete_vml_picture(shape, definition, diagnostics);
        vml_image_run(
            shape, definition, image_path, width_pt, height_pt, imagedata,
        )
    }))
}

#[cfg(test)]
mod ole_object_tests {
    use super::*;

    const OLE_NS: &str = concat!(
        r#" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#,
        r#" xmlns:v="urn:schemas-microsoft-com:vml""#,
        r#" xmlns:o="urn:schemas-microsoft-com:office:office""#,
        r#" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#
    );

    fn image_runs(body_xml: &str, media: &HashMap<String, String>) -> Vec<ImageRun> {
        let doc = roxmltree::Document::parse(body_xml).unwrap();
        let body = doc
            .root_element()
            .descendants()
            .find(|n| n.tag_name().name() == "body")
            .unwrap();
        let mut num_map = NumberingMap::default();
        let elems = parse_body_elements(
            body,
            &StyleMap::default(),
            &mut num_map,
            media,
            &ChartMap::default(),
            &HashMap::new(),
            &ThemeColors::default(),
            &HashMap::new(),
        );
        elems
            .into_iter()
            .filter_map(|e| match e {
                BodyElement::Paragraph(p) => Some(p),
                _ => None,
            })
            .flat_map(|p| p.runs.into_iter())
            .filter_map(|r| match r {
                DocRun::Image(img) => Some(*img),
                _ => None,
            })
            .collect()
    }

    /// A `<w:object>` (§17.3.3.19) wraps a legacy VML `<v:shape>` whose
    /// `<v:imagedata r:id>` is the OLE preview image. It must surface as an
    /// inline ImageRun sized from the shape's CSS `style` (pt), resolved through
    /// the media map — not be silently dropped.
    #[test]
    fn object_vml_imagedata_emits_inline_image() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:object w:dxaOrig="3000" w:dyaOrig="1500">
                <v:shape id="_x0000_i1026" type="#_x0000_t75" style="width:150pt;height:75pt" o:ole="">
                  <v:imagedata r:id="rIdPrev" o:title=""/>
                </v:shape>
                <o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1026"
                  DrawAspect="Content" ObjectID="_1234" r:id="rIdData"/>
              </w:object></w:r></w:p>
            </w:body></w:document>"##,
            ns = OLE_NS,
        );
        let mut media = HashMap::new();
        media.insert("rIdPrev".to_string(), "word/media/image1.emf".to_string());

        let imgs = image_runs(&body, &media);
        assert_eq!(imgs.len(), 1, "one preview image from the OLE object");
        assert_eq!(imgs[0].image_path, "word/media/image1.emf");
        assert!(!imgs[0].anchor, "OLE preview is inline");
        assert!(
            (imgs[0].width_pt - 150.0).abs() < 1e-6,
            "width from style width:150pt, got {}",
            imgs[0].width_pt
        );
        assert!(
            (imgs[0].height_pt - 75.0).abs() < 1e-6,
            "height from style height:75pt, got {}",
            imgs[0].height_pt
        );
    }

    #[test]
    fn absolute_ole_preview_retains_vml_position_and_stacking() {
        // ECMA-376 Part 4 §19.1.2.19: the VML preview of an OLE object is a
        // floating shape when position:absolute, including its z-index.
        let body = format!(
            r##"<w:document{ns}><w:body><w:p><w:r><w:object>
                <v:shape id="preview" style="position:absolute;margin-left:25.25pt;margin-top:15.55pt;width:161.25pt;height:17.25pt;z-index:251670528;mso-position-horizontal-relative:text;mso-position-vertical-relative:text">
                  <v:imagedata r:id="rIdPrev"/>
                </v:shape>
                <o:OLEObject Type="Embed" ProgID="Package" ShapeID="preview" r:id="rIdData"/>
              </w:object></w:r></w:p></w:body></w:document>"##,
            ns = OLE_NS,
        );
        let mut media = HashMap::new();
        media.insert("rIdPrev".to_string(), "word/media/preview.wmf".to_string());
        let imgs = image_runs(&body, &media);
        assert_eq!(imgs.len(), 1);
        assert!(imgs[0].anchor);
        assert_eq!(imgs[0].anchor_x_pt, 25.25);
        assert_eq!(imgs[0].anchor_y_pt, 15.55);
        assert_eq!(imgs[0].anchor_x_relative_from.as_deref(), Some("column"));
        assert_eq!(imgs[0].anchor_y_relative_from.as_deref(), Some("paragraph"));
        let acquisition = imgs[0].anchor_acquisition.as_ref().expect("VML anchor");
        assert_eq!(acquisition.behavior.relative_height, Some(251670528));
        assert!(vml_word_z_order("z-index:251668000").1 < Some(251669000));
    }

    /// In front of the text `z-index` and `relativeHeight` count alike; behind
    /// it VML shapes stand above DrawingML ones and keep their own order.
    #[test]
    fn vml_z_index_shares_the_numbering_of_relative_height_in_front() {
        let order = |z_index: i32| vml_word_z_order(&format!("z-index:{z_index}"));
        assert_eq!(
            (order(251_659_264).0, order(251_659_264).1),
            (false, Some(251_659_264))
        );
        assert!(order(-251_658_240).0 && order(-251_658_240).1 > Some(0x1E00_0000));
        assert!(order(-251_658_240).1 < order(-251_657_216).1);
    }

    /// When the `<v:shape>` carries no CSS `style` dimensions, the size falls
    /// back to `<w:object w:dxaOrig / w:dyaOrig>` (twentieths of a point,
    /// §17.3.3.19), so the image is never zero-sized.
    #[test]
    fn object_falls_back_to_dxa_orig_size() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:object w:dxaOrig="2880" w:dyaOrig="1440">
                <v:shape id="s2" type="#_x0000_t75">
                  <v:imagedata r:id="rIdPrev" o:title=""/>
                </v:shape>
                <o:OLEObject Type="Embed" ProgID="Equation.3" ShapeID="s2" r:id="rIdData"/>
              </w:object></w:r></w:p>
            </w:body></w:document>"##,
            ns = OLE_NS,
        );
        let mut media = HashMap::new();
        media.insert("rIdPrev".to_string(), "word/media/image2.wmf".to_string());

        let imgs = image_runs(&body, &media);
        assert_eq!(imgs.len(), 1);
        // 2880 twentieths / 20 = 144pt, 1440 / 20 = 72pt.
        assert!(
            (imgs[0].width_pt - 144.0).abs() < 1e-6,
            "dxaOrig 2880 → 144pt, got {}",
            imgs[0].width_pt
        );
        assert!(
            (imgs[0].height_pt - 72.0).abs() < 1e-6,
            "dyaOrig 1440 → 72pt, got {}",
            imgs[0].height_pt
        );
    }

    /// A `<w:object>` whose shape has no `<v:imagedata>` (unresolvable preview)
    /// emits nothing, preserving the prior silent-skip.
    #[test]
    fn object_without_imagedata_emits_nothing() {
        let body = format!(
            r#"<w:document{ns}><w:body>
              <w:p><w:r><w:object w:dxaOrig="100" w:dyaOrig="100">
                <v:shape id="s3" style="width:50pt;height:50pt"/>
                <o:OLEObject Type="Embed" ProgID="Package" ShapeID="s3" r:id="rIdData"/>
              </w:object></w:r></w:p>
            </w:body></w:document>"#,
            ns = OLE_NS,
        );
        let imgs = image_runs(&body, &HashMap::new());
        assert!(imgs.is_empty(), "no imagedata ⇒ no image run");
    }

    /// A `<w:object>` whose `<v:imagedata r:id>` is present but whose rId is not
    /// in the media map (a dangling relationship) emits nothing — the preview
    /// part cannot be located, so the object is silently skipped rather than
    /// producing a path-less image.
    #[test]
    fn object_with_dangling_imagedata_rid_emits_nothing() {
        let body = format!(
            r##"<w:document{ns}><w:body>
              <w:p><w:r><w:object w:dxaOrig="2000" w:dyaOrig="1000">
                <v:shape id="s4" type="#_x0000_t75" style="width:100pt;height:50pt">
                  <v:imagedata r:id="rIdMissing" o:title=""/>
                </v:shape>
                <o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="s4" r:id="rIdData"/>
              </w:object></w:r></w:p>
            </w:body></w:document>"##,
            ns = OLE_NS,
        );
        // media map deliberately lacks "rIdMissing".
        let mut media = HashMap::new();
        media.insert("rIdOther".to_string(), "word/media/image9.emf".to_string());

        let imgs = image_runs(&body, &media);
        assert!(
            imgs.is_empty(),
            "a dangling v:imagedata rId ⇒ no image run, got {}",
            imgs.len()
        );
    }

    /// §17.3.3.19 CT_Object — the FIRST child may be a modern `<w:drawing>` (the
    /// DrawingML static representation), per the schema
    /// `sequence(drawing?, choice(control|objectLink|objectEmbed|movie)?)`. When
    /// present, the object's on-page appearance is that inline picture, so it
    /// must be delegated to the DrawingML picture path (`parse_inline_drawing`) —
    /// not the VML `<v:imagedata>` fallback. This exercises a `<w:object>` whose
    /// first child is a `<w:drawing><wp:inline>` blip picture.
    #[test]
    fn object_with_drawing_first_child_emits_inline_picture() {
        let body = format!(
            r##"<w:document{ns}
                xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <w:body>
              <w:p><w:r><w:object w:dxaOrig="3000" w:dyaOrig="1500">
                <w:drawing>
                  <wp:inline>
                    <wp:extent cx="1905000" cy="952500"/>
                    <a:graphic><a:graphicData
                        uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                      <pic:pic><pic:blipFill>
                        <a:blip r:embed="rIdDraw"/>
                      </pic:blipFill></pic:pic>
                    </a:graphicData></a:graphic>
                  </wp:inline>
                </w:drawing>
                <o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" r:id="rIdData"/>
              </w:object></w:r></w:p>
            </w:body></w:document>"##,
            ns = OLE_NS,
        );
        let mut media = HashMap::new();
        media.insert("rIdDraw".to_string(), "word/media/image1.png".to_string());

        let imgs = image_runs(&body, &media);
        assert_eq!(imgs.len(), 1, "the modern <w:drawing> child is the picture");
        assert_eq!(imgs[0].image_path, "word/media/image1.png");
        // 1905000 EMU / 12700 = 150pt, 952500 / 12700 = 75pt (from <wp:extent>,
        // NOT the object's dxaOrig — the drawing carries its own natural size).
        assert!(
            (imgs[0].width_pt - 150.0).abs() < 1e-6,
            "width from wp:extent, got {}",
            imgs[0].width_pt
        );
        assert!(
            (imgs[0].height_pt - 75.0).abs() < 1e-6,
            "height from wp:extent, got {}",
            imgs[0].height_pt
        );
    }

    /// A `<w:object>` that carries BOTH a modern `<w:drawing>` first child AND a
    /// legacy VML `<v:imagedata>` fallback (Word's back-compat output) must NOT
    /// double-emit — the `<w:drawing>` wins and the VML fallback is skipped, so
    /// exactly one image run surfaces.
    #[test]
    fn object_with_drawing_and_vml_fallback_does_not_double_emit() {
        let body = format!(
            r##"<w:document{ns}
                xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <w:body>
              <w:p><w:r><w:object w:dxaOrig="3000" w:dyaOrig="1500">
                <w:drawing>
                  <wp:inline>
                    <wp:extent cx="1905000" cy="952500"/>
                    <a:graphic><a:graphicData
                        uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                      <pic:pic><pic:blipFill>
                        <a:blip r:embed="rIdDraw"/>
                      </pic:blipFill></pic:pic>
                    </a:graphicData></a:graphic>
                  </wp:inline>
                </w:drawing>
                <v:shape id="s5" type="#_x0000_t75" style="width:150pt;height:75pt">
                  <v:imagedata r:id="rIdPrev" o:title=""/>
                </v:shape>
                <o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="s5" r:id="rIdData"/>
              </w:object></w:r></w:p>
            </w:body></w:document>"##,
            ns = OLE_NS,
        );
        let mut media = HashMap::new();
        media.insert("rIdDraw".to_string(), "word/media/image1.png".to_string());
        media.insert("rIdPrev".to_string(), "word/media/image2.emf".to_string());

        let imgs = image_runs(&body, &media);
        assert_eq!(
            imgs.len(),
            1,
            "the <w:drawing> child wins; the VML fallback must not also emit"
        );
        assert_eq!(imgs[0].image_path, "word/media/image1.png");
    }
}
