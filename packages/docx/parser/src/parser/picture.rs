//! Pictures: the media a blip names, its effects, crop and outline.
use super::*;

/// Resolve a DrawingML `<a:blip>`'s drawable source(s) against the document's
/// media map (rId → embedded **zip path**). Returns
/// `(image_path, mime, svg_image_path)`:
///
/// - `svg_image_path` is the Microsoft 2016 SVG extension target
///   (`<a:extLst><asvg:svgBlip r:embed>`, MS-ODRAWXML) when present, else `None`.
///   Its MIME is always `image/svg+xml` and is owned by the SVG decoder, so it
///   is not surfaced here.
/// - `image_path`/`mime` is the raster fallback (`<a:blip r:embed>`) when
///   present, else it falls back to the SVG part itself so an svg-only picture
///   (no raster `r:embed`, e.g. an icon inserted as a pure SVG) is still
///   drawable.
///
/// MIME is derived from the path's extension via `mime_from_ext` (the single
/// source of truth — `.svg` ⇒ `image/svg+xml`). Returns `None` only when NEITHER
/// source resolves (the element is then dropped, matching the previous
/// raster-only behavior). `blip_embed_rid` / `svg_blip_rid` come from
/// `ooxml_common::blip`, shared with pptx/xlsx.
pub(super) fn resolve_blip_urls(
    blip: roxmltree::Node,
    media_map: &HashMap<String, String>,
) -> Option<(String, String, Option<String>)> {
    let svg_image_path = svg_blip_rid(blip).and_then(|rid| media_map.get(&rid).cloned());
    let raster_path = blip_embed_rid(&blip).and_then(|rid| media_map.get(&rid).cloned());
    let image_path = match (raster_path, svg_image_path.as_ref()) {
        (Some(raster), _) => raster,
        (None, Some(svg)) => svg.clone(),
        (None, None) => return None,
    };
    let mime = mime_from_ext(&image_path).to_string();
    Some((image_path, mime, svg_image_path))
}

/// A resolved inline/anchored picture: the drawable source(s) plus the natural
/// draw size read from `<wp:extent>` (ECMA-376 §20.4.2.7), in points.
pub(super) struct InlineBlip {
    pub(super) image_path: String,
    pub(super) mime_type: String,
    pub(super) svg_image_path: Option<String>,
    /// ECMA-376 §20.1.8.55 `<a:srcRect>` crop (signed fractions), or `None`.
    pub(super) src_rect: Option<SrcRect>,
    /// ECMA-376 §20.1.8.23 `<a:duotone>` recolour resolved through the theme,
    /// or `None`.
    pub(super) duotone: Option<Duotone>,
    pub(super) blip_effects: Vec<BlipEffect>,
    /// ECMA-376 §20.1.8.6 `<a:alphaModFix@amt>` opacity fraction (0.0–1.0), or
    /// `None` when opaque.
    pub(super) alpha: Option<f64>,
    pub(super) width_pt: f64,
    pub(super) height_pt: f64,
    pub(super) rotation: f64,
    pub(super) flip_h: bool,
    pub(super) flip_v: bool,
    pub(super) outline: Option<Box<PictureOutline>>,
    pub(super) geometry: Option<Box<PictureGeometry>>,
}

/// Resolve a single picture drawing: the first `<a:blip>` of the container's
/// own payload ([`drawing_payload_nodes`], via [`resolve_blip_urls`]) together
/// with the container's own `<wp:extent>` `cx`/`cy` (EMU → pt at 12700
/// EMU/pt). `container` is the `<wp:inline>` / `<wp:anchor>` of one drawing;
/// pictures inside a text box story nested in it belong to their own drawings.
///
/// Returns `None` unless BOTH a drawable blip AND a parseable extent (cx and cy
/// present) are found — the strict "drawable image with a known size" contract
/// the body inline/anchor paths have always required (they previously dropped a
/// picture lacking either). The txbx path is held to the same contract (it
/// formerly defaulted a missing extent to 0pt, which never occurs in practice —
/// `<wp:extent>` is schema-required — and produced an invisible image).
///
/// Single-blip only: callers that handle composite drawings (`wgp`/`wsp`) must
/// branch on those FIRST and reach this helper only for a regular single picture
/// (so the first payload blip unambiguously belongs to that picture).
pub(super) fn resolve_inline_blip(
    container: roxmltree::Node,
    media_map: &HashMap<String, String>,
    theme: &ThemeColors,
) -> Option<InlineBlip> {
    let blip = drawing_payload_nodes(container).find(|n| n.tag_name().name() == "blip")?;
    let (image_path, mime_type, svg_image_path) = resolve_blip_urls(blip, media_map)?;
    // The shared parsers take the `<*:blipFill>` (the blip's parent).
    let blip_fill = blip.parent();
    let src_rect = blip_fill.and_then(parse_src_rect);
    // §20.1.8.23 duotone recolour, resolved through the document theme.
    let duotone = blip_fill.and_then(|bf| parse_blip_duotone_docx(bf, theme));
    let blip_effects = blip_fill
        .map(|bf| parse_blip_effects_docx(bf, theme, media_map))
        .unwrap_or_default();
    // §20.1.8.6 alphaModFix opacity (fraction, or None when opaque).
    let alpha = None; // Ordered blip effects bake alpha exactly once.
    let (width_pt, height_pt) = drawing_extent_points(container)?;
    // ECMA-376 §20.2.2.6 pic:spPr / §20.1.7.6 a:xfrm supplies the
    // picture's orientation. wp:extent owns layout size, while these facts
    // own paint and rotWithShape=false inside the recursive blip evaluator.
    // Restrict lookup to this blip's picture, never a nested text-box drawing.
    let picture = blip_fill.and_then(|fill| fill.parent());
    let (rotation, flip_h, flip_v) = picture_orientation(picture);
    Some(InlineBlip {
        image_path,
        mime_type,
        svg_image_path,
        src_rect,
        duotone,
        blip_effects,
        alpha,
        width_pt,
        height_pt,
        rotation,
        flip_h,
        flip_v,
        outline: picture.and_then(|pic| picture_outline(pic, theme)),
        geometry: picture.and_then(picture_geometry),
    })
}

/// The first picture of a text box paragraph `<w:p>`: the first `<a:blip>` in
/// the paragraph's own story, resolved against the drawing that owns it (its
/// nearest `wp:inline`/`wp:anchor` ancestor inside the paragraph), so blip and
/// `wp:extent` always come from the same drawing. Text box stories nested
/// inside that paragraph's drawings are not part of this paragraph, and a blip
/// without its own container never resolves against the drawing that owns the
/// paragraph's story.
pub(super) fn resolve_story_paragraph_blip(
    paragraph: roxmltree::Node,
    media_map: &HashMap<String, String>,
    theme: &ThemeColors,
) -> Option<InlineBlip> {
    let blip = story_bounded_descendants(paragraph).find(|n| n.tag_name().name() == "blip")?;
    let container = blip
        .ancestors()
        .take_while(|node| *node != paragraph)
        .find(|node| {
            node.is_element()
                && is_wp_ns(node.tag_name().namespace())
                && matches!(node.tag_name().name(), "inline" | "anchor")
        })?;
    resolve_inline_blip(container, media_map, theme)
}

/// ECMA-376 §20.2.2.6 pic:spPr / §20.1.7.6 a:xfrm of a picture: its rotation
/// (degrees) and flips. Restricted to this picture, never a nested drawing.
pub(super) fn picture_orientation(picture: Option<roxmltree::Node>) -> (f64, bool, bool) {
    let xfrm = picture
        .and_then(|picture| {
            picture
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "spPr")
        })
        .and_then(|properties| {
            properties
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "xfrm")
        });
    let rotation = xfrm
        .and_then(|n| n.attribute("rot"))
        .and_then(|v| v.parse::<i32>().ok())
        .unwrap_or(0) as f64
        / 60000.0;
    let flip_h = xfrm.is_some_and(|n| attr_flag(&n, "flipH") == Some(true));
    let flip_v = xfrm.is_some_and(|n| attr_flag(&n, "flipV") == Some(true));
    (rotation, flip_h, flip_v)
}

/// The geometry that cuts a `pic:pic`, or `None` for its whole box.
pub(super) fn picture_geometry(pic: roxmltree::Node) -> Option<Box<PictureGeometry>> {
    let sp_pr = pic
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "spPr")?;
    let size = |name: &str| {
        sp_pr
            .descendants()
            .find(|n| n.is_element() && n.tag_name().name() == "ext" && n.has_attribute("cx"))
            .and_then(|ext| ext.attribute(name)?.parse::<f64>().ok())
            .unwrap_or(0.0)
    };
    let (subpaths, subpath_paint, preset_geometry, adj_values) =
        drawing_geometry(sp_pr, size("cx"), size("cy"));
    if subpaths.is_empty() && preset_geometry.as_deref().is_none_or(|name| name == "rect") {
        return None;
    }
    Some(Box::new(PictureGeometry {
        subpaths,
        subpath_paint,
        preset_geometry,
        adj_values,
    }))
}

/// The painted outline of a `pic:pic`. Word draws it outside the picture and
/// ignores `a:ln@algn`.
pub(super) fn picture_outline(
    pic: roxmltree::Node,
    theme: &ThemeColors,
) -> Option<Box<PictureOutline>> {
    let child = |name: &str| {
        pic.children()
            .find(|n| n.is_element() && n.tag_name().name() == name)
    };
    let line = effective_drawing_line(child("spPr")?, child("style"), theme)?;
    let wire = docx_line_wire_properties(&line);
    Some(Box::new(PictureOutline {
        stroke: wire.stroke?,
        stroke_width: wire.width,
        stroke_fill: wire.fill,
        stroke_dash: wire.dash,
        stroke_custom_dash: wire.custom_dash,
        stroke_cap: wire.cap,
        stroke_join: wire.join,
        stroke_miter_limit: wire.miter_limit,
    }))
}

/// Parse a `<*:blipFill>`'s ECMA-376 §20.1.8.23 `<a:duotone>` effect, resolving
/// its two `EG_ColorChoice` endpoints through the shared parser with Word's
/// theme-slot lookup ([`DocxSchemeResolver`], no phClr substitution) and Word's
/// literal tint — the SAME colour grammar every other docx path uses. `None`
/// when there is no duotone (the common case). Shared across the inline/anchor
/// and group picture paths.
pub(super) fn parse_blip_duotone_docx(
    blip_fill: roxmltree::Node,
    theme: &ThemeColors,
) -> Option<Duotone> {
    parse_blip_duotone(
        blip_fill,
        &DocxSchemeResolver {
            theme,
            placeholder_color: None,
        },
        ooxml_common::color::TintMode::WordLiteral,
    )
}

pub(super) fn parse_blip_effects_docx(
    blip_fill: roxmltree::Node,
    theme: &ThemeColors,
    media_map: &HashMap<String, String>,
) -> Vec<BlipEffect> {
    let mut effects = parse_blip_effects(
        blip_fill,
        &DocxSchemeResolver {
            theme,
            placeholder_color: None,
        },
        ooxml_common::color::TintMode::WordLiteral,
    );
    ooxml_common::blip::resolve_blip_effect_images(&mut effects, &mut |rid| {
        media_map.get(rid).cloned()
    });
    effects
}

// ── Microsoft `asvg:svgBlip` extension (MS-ODRAWXML) ──────────────────────
//
// Mirrors pptx's svg-blip parser tests, adapted to docx's blip resolution
// (`resolve_blip_urls` against a media map of rId → zip path) and to the
// inline-drawing parse entry. Covers: raster + svgBlip both present, svgBlip
// only (no raster `r:embed`, must still parse), and a plain raster blip
// (svg_image_path stays None). The end-to-end test also exercises the
// `load_media_map` mime fix (`.svg` ⇒ image/svg+xml, previously image/png).
#[cfg(test)]
mod svg_blip_tests {
    use super::*;
    use std::io::Cursor;

    const SVG: &[u8] = br##"<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24"><path d="M0 0h24v24H0z" fill="#0a0"/></svg>"##;

    /// 1×1 transparent PNG (smallest valid PNG), for the raster-fallback cases.
    const PNG_1X1: &[u8] = &[
        0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F,
        0x15, 0xC4, 0x89, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x62, 0x00,
        0x01, 0x00, 0x00, 0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49,
        0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
    ];

    /// Parse a standalone `<a:blip>` document into its root element so
    /// `resolve_blip_urls` can be driven directly with a hand-built media map.
    fn blip_doc(blip_xml: &str) -> XmlDoc<'_> {
        XmlDoc::parse(blip_xml).unwrap()
    }

    /// A blip carrying a PNG fallback plus an `asvg:svgBlip` extension must
    /// surface the SVG on `svg_image_path` while keeping the PNG as `image_path`.
    /// The svgBlip uses a different prefix (asvg:) on purpose — matching is by
    /// namespace-local name, so the prefix must not matter. The media map now
    /// holds zip paths (not data URLs); mime is derived from the extension.
    #[test]
    fn resolve_blip_urls_prefers_svg_keeps_raster_fallback() {
        let doc = blip_doc(
            r#"<a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdPng">
                 <a:extLst>
                   <a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rIdSvg"/></a:ext>
                 </a:extLst>
               </a:blip>"#,
        );
        let mut media_map = HashMap::new();
        media_map.insert("rIdPng".to_string(), "word/media/image1.png".to_string());
        media_map.insert("rIdSvg".to_string(), "word/media/image2.svg".to_string());

        let (image_path, mime, svg_image_path) =
            resolve_blip_urls(doc.root_element(), &media_map).expect("both paths resolve");
        // PNG fallback preserved on image_path (regression-safe). No base64.
        assert_eq!(image_path, "word/media/image1.png");
        assert_eq!(mime, "image/png");
        assert!(
            !image_path.contains(";base64,"),
            "image_path must be a zip path, not a data URL"
        );
        // The SVG part is surfaced separately as a zip path.
        assert_eq!(svg_image_path.as_deref(), Some("word/media/image2.svg"));
    }

    /// A blip whose only image is the `asvg:svgBlip` extension — no raster
    /// `r:embed` fallback at all (an icon inserted as a pure SVG, as in pptx
    /// sample-12) — must still resolve: `svg_image_path` carries the SVG path and
    /// `image_path` falls back to the same SVG so the element is never dropped.
    #[test]
    fn resolve_blip_urls_svg_only_falls_back_image_path_to_svg() {
        let doc = blip_doc(
            r#"<a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                 xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">
                 <a:extLst>
                   <a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rIdSvg"/></a:ext>
                 </a:extLst>
               </a:blip>"#,
        );
        let mut media_map = HashMap::new();
        media_map.insert("rIdSvg".to_string(), "word/media/image2.svg".to_string());

        let (image_path, mime, svg_image_path) = resolve_blip_urls(doc.root_element(), &media_map)
            .expect("svgBlip-only blip must still resolve");
        assert_eq!(
            svg_image_path.as_deref(),
            Some("word/media/image2.svg"),
            "svg_image_path must be the SVG path"
        );
        assert_eq!(
            image_path, "word/media/image2.svg",
            "image_path must fall back to the SVG path when no raster blip is embedded"
        );
        assert_eq!(
            mime, "image/svg+xml",
            "mime must follow the fallback SVG path's extension"
        );
    }

    /// A plain raster blip (no svgBlip extension) must leave `svg_image_path`
    /// None and keep the raster on `image_path` — guards the new branch against
    /// firing spuriously.
    #[test]
    fn resolve_blip_urls_plain_raster_has_no_svg() {
        let doc = blip_doc(
            r#"<a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdPng"/>"#,
        );
        let mut media_map = HashMap::new();
        media_map.insert("rIdPng".to_string(), "word/media/image1.png".to_string());
        let (image_path, mime, svg_image_path) =
            resolve_blip_urls(doc.root_element(), &media_map).expect("raster resolves");
        assert_eq!(image_path, "word/media/image1.png");
        assert_eq!(mime, "image/png");
        assert!(
            svg_image_path.is_none(),
            "svg_image_path must be None without an svgBlip extension"
        );
    }

    /// A blip with neither a raster `r:embed` nor a resolvable svgBlip drops
    /// the element (returns None), matching the prior raster-only behavior.
    #[test]
    fn resolve_blip_urls_none_when_nothing_resolves() {
        let doc = blip_doc(
            r#"<a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rIdMissing"/>"#,
        );
        assert!(resolve_blip_urls(doc.root_element(), &HashMap::new()).is_none());
    }

    /// Struct-serialize contract: `ImageRun` emits camelCase `imagePath` /
    /// `mimeType` / `svgImagePath` and NEVER a `dataUrl` or a
    /// `;base64,` payload. This is the CI-meaningful assertion for the path swap.
    #[test]
    fn image_run_serializes_path_fields_not_data_url() {
        let run = ImageRun {
            inline_object_font_facts: None,
            inline_position: None,
            inline_object_origin: None,
            inline_effect_extent: None,
            image_path: "word/media/image1.png".to_string(),
            mime_type: "image/png".to_string(),
            svg_image_path: Some("word/media/image2.svg".to_string()),
            src_rect: None,
            width_pt: 24.0,
            height_pt: 24.0,
            rotation: 0.0,
            flip_h: false,
            flip_v: false,
            anchor: false,
            anchor_x_pt: 0.0,
            anchor_y_pt: 0.0,
            anchor_x_from_margin: false,
            anchor_y_from_para: false,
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
            anchor_x_align: None,
            anchor_y_align: None,
            anchor_x_relative_from: None,
            anchor_y_relative_from: None,
            anchor_acquisition: None,
            list_label: None,
            outline: None,
            geometry: None,
        };
        let json = serde_json::to_string(&run).expect("serialize");
        assert!(
            json.contains("\"imagePath\":\"word/media/image1.png\""),
            "{json}"
        );
        assert!(json.contains("\"mimeType\":\"image/png\""), "{json}");
        assert!(
            json.contains("\"svgImagePath\":\"word/media/image2.svg\""),
            "{json}"
        );
        assert!(!json.contains("dataUrl"), "must not emit dataUrl: {json}");
        assert!(!json.contains(";base64,"), "must not inline base64: {json}");
    }

    /// Build a minimal `.docx` zip with the given `word/document.xml` body, a
    /// rels part mapping the two media rIds, and the PNG + SVG media parts.
    fn build_docx_with_media(body_inner: &str) -> Vec<u8> {
        use zip::write::SimpleFileOptions;
        let document_xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body_inner}</w:body></w:document>"#
        );
        let rels_xml = r#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdPng" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rIdSvg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.svg"/>
</Relationships>"#;
        let mut buf = Vec::new();
        {
            let mut zw = zip::ZipWriter::new(Cursor::new(&mut buf));
            crate::parser::write_test_content_types(&mut zw);
            let opts = SimpleFileOptions::default();
            let mut put = |name: &str, bytes: &[u8]| {
                use std::io::Write;
                zw.start_file(name, opts).unwrap();
                zw.write_all(bytes).unwrap();
            };
            put("word/document.xml", document_xml.as_bytes());
            put("word/_rels/document.xml.rels", rels_xml.as_bytes());
            put("word/media/image1.png", PNG_1X1);
            put("word/media/image2.svg", SVG);
            zw.finish().unwrap();
        }
        buf
    }

    /// ECMA-376 Part 1 §17.16.5.51: a REF result represents its bookmark's
    /// content. Word controls with and without `\\h` show that an authored page
    /// break at the start of a bookmarked range precedes the cached result,
    /// while a text-only range does not add a break. The cached text must still
    /// match the range; an unrelated/stale result cannot safely borrow its flow.
    #[test]
    fn ref_bookmark_limits_publish_a_diagnostic_in_both_parser_entry_points() {
        let instruction = " ".repeat(256) + "REF Anchor";
        let body = format!(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText>{instruction}</w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Cached result</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#
        );
        let data = build_docx_with_media(&body);
        for streamed in [false, true] {
            let doc = if streamed {
                parse_from_bytes_streamed_with_limits(&data, None, None, "ref-budget-test")
            } else {
                parse_from_bytes(&data)
            }
            .unwrap();
            assert!(doc
                .diagnostics
                .iter()
                .any(|d| d.code == PARSE_DIAGNOSTIC_CODE_REF_BOOKMARK_RESOURCE_LIMIT));
            assert!(doc.body.iter().any(|b| matches!(b, BodyElement::Paragraph(p)
                if p.runs.iter().any(|r| matches!(r, DocRun::Text(t) if t.text == "Cached result")))));
        }
    }

    #[test]
    fn ref_bookmark_limits_in_header_and_note_stories_reach_both_document_entry_points() {
        use std::io::Write;
        use zip::write::SimpleFileOptions;
        let instruction = " ".repeat(256) + "REF Anchor";
        let field = format!(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText>{instruction}</w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Cached</w:t></w:r>
          <w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#
        );
        let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let document = format!(
            r#"<w:document xmlns:w="{w}" xmlns:r="{r}"><w:body>
          <w:p><w:r><w:footnoteReference w:id="1"/></w:r>
          <w:r><w:rPr><w:effect w:val="shimmer"/></w:rPr><w:t>Body</w:t></w:r></w:p>
          <w:sectPr><w:headerReference w:type="default" r:id="hdr"/></w:sectPr>
        </w:body></w:document>"#
        );
        let rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="hdr" Type="{r}/header" Target="header.xml"/>
          <Relationship Id="notes" Type="{r}/footnotes" Target="footnotes.xml"/>
        </Relationships>"#
        );
        let header = format!(r#"<w:hdr xmlns:w="{w}">{field}</w:hdr>"#);
        let notes = format!(
            r#"<w:footnotes xmlns:w="{w}"><w:footnote w:id="1">{field}</w:footnote></w:footnotes>"#
        );
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            write_test_content_types(&mut writer);
            for (path, xml) in [
                ("word/document.xml", document),
                ("word/_rels/document.xml.rels", rels),
                ("word/header.xml", header),
                ("word/footnotes.xml", notes),
            ] {
                writer
                    .start_file(path, SimpleFileOptions::default())
                    .unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
        }
        let mut previous_diagnostics = None;
        for streamed in [false, true] {
            let doc = if streamed {
                parse_from_bytes_streamed_with_limits(&bytes, None, None, "story-ref-budget-test")
            } else {
                parse_from_bytes(&bytes)
            }
            .unwrap();
            let diagnostics: Vec<_> = doc
                .diagnostics
                .iter()
                .filter(|d| d.code == PARSE_DIAGNOSTIC_CODE_REF_BOOKMARK_RESOURCE_LIMIT)
                .collect();
            assert_eq!(diagnostics.len(), 2, "header and note, streamed={streamed}");
            assert!(diagnostics.iter().all(|d| d.path.is_empty()));
            let wire = serde_json::to_value(&doc.diagnostics).unwrap();
            if let Some(previous) = previous_diagnostics {
                assert_eq!(previous, wire);
            }
            previous_diagnostics = Some(wire);
        }
    }

    #[test]
    fn unacquired_vml_groups_in_stories_reach_both_document_entry_points() {
        use std::io::Write;
        use zip::write::SimpleFileOptions;
        let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let namespaces = format!(r#"xmlns:w="{w}" xmlns:v="urn:schemas-microsoft-com:vml""#);
        let group = r#"<w:p><w:r><w:pict><v:group style="width:auto;height:20pt"><v:rect style="width:100;height:100"/></v:group></w:pict></w:r></w:p>"#;
        let document = format!(
            r#"<w:document xmlns:w="{w}" xmlns:r="{r}"><w:body>
            <w:p><w:r><w:t>Body</w:t><w:footnoteReference w:id="1"/><w:endnoteReference w:id="1"/></w:r></w:p>
            <w:sectPr><w:headerReference w:type="default" r:id="header"/><w:footerReference w:type="default" r:id="footer"/></w:sectPr>
            </w:body></w:document>"#
        );
        let mut parts = vec![("word/document.xml".to_string(), document)];
        let mut rels = String::new();
        for (part, root, content) in [
            ("header", "hdr", group.to_string()),
            ("footer", "ftr", group.to_string()),
            (
                "footnotes",
                "footnotes",
                format!(r#"<w:footnote w:id="1">{group}</w:footnote>"#),
            ),
            (
                "endnotes",
                "endnotes",
                format!(r#"<w:endnote w:id="1">{group}</w:endnote>"#),
            ),
        ] {
            rels.push_str(&format!(
                r#"<Relationship Id="{part}" Type="{r}/{part}" Target="{part}.xml"/>"#
            ));
            parts.push((
                format!("word/{part}.xml"),
                format!("<w:{root} {namespaces}>{content}</w:{root}>"),
            ));
        }
        parts.push(("word/_rels/document.xml.rels".to_string(), format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>"#)));
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            write_test_content_types(&mut writer);
            for (path, xml) in parts {
                writer
                    .start_file(path, SimpleFileOptions::default())
                    .unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
        }
        for streamed in [false, true] {
            let doc = if streamed {
                parse_from_bytes_streamed_with_limits(&bytes, None, None, "story-vml-test")
            } else {
                parse_from_bytes(&bytes)
            }
            .unwrap();
            assert_eq!(
                doc.diagnostics.len(),
                4,
                "one per story, streamed={streamed}"
            );
            assert!(doc.diagnostics.iter().all(|diagnostic| diagnostic.code
                == PARSE_DIAGNOSTIC_CODE_UNSUPPORTED_VML_CONTENT
                && diagnostic.part == DOCUMENT_PART
                && diagnostic.path.is_empty()));
        }
    }

    #[test]
    fn ref_cached_result_preserves_a_matching_bookmark_leading_page_break() {
        fn body(target: &str, cached: &str) -> String {
            format!(
                r#"<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText xml:space="preserve"> REF Anchor \h </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>{cached}</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
  <w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>
<w:p><w:r><w:br w:type="page"/></w:r></w:p>
{target}"#,
            )
        }
        let text_target = r#"<w:p><w:bookmarkStart w:id="1" w:name="Anchor"/>
  <w:r><w:t>Result</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#;
        let break_target = r#"<w:p><w:bookmarkStart w:id="1" w:name="Anchor"/>
  <w:r><w:br w:type="page"/></w:r></w:p>
<w:p><w:bookmarkStart w:id="2" w:name="Other"/><w:r><w:lastRenderedPageBreak/><w:t>Result</w:t></w:r>
  <w:bookmarkEnd w:id="1"/><w:bookmarkEnd w:id="2"/></w:p>"#;
        let table_target = r#"<w:p><w:bookmarkStart w:id="1" w:name="Anchor"/>
  <w:r><w:br w:type="page"/></w:r></w:p>
<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Intervening table</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
<w:p><w:r><w:t>Result</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#;
        let kinds = |target: &str, cached: &str, streamed: bool| {
            let data = build_docx_with_media(&body(target, cached));
            let doc = if streamed {
                parse_from_bytes_streamed_with_limits(&data, None, None, "ref-test")
            } else {
                parse_from_bytes(&data)
            }
            .expect("valid synthetic document");
            doc.body
                .iter()
                .filter_map(|part| match part {
                    BodyElement::PageBreak { .. } => Some("break"),
                    BodyElement::Paragraph(p) => {
                        let text = p
                            .runs
                            .iter()
                            .filter_map(|run| match run {
                                DocRun::Text(text) => Some(text.text.as_str()),
                                _ => None,
                            })
                            .collect::<String>();
                        if text.contains("Before") && text.contains(cached) {
                            Some("unsplit-ref")
                        } else if text.contains("Before") {
                            Some("prefix")
                        } else if text.contains(" after") {
                            Some("result-tail")
                        } else if text == "Result" {
                            Some("target")
                        } else {
                            None
                        }
                    }
                    _ => None,
                })
                .collect::<Vec<_>>()
        };
        for streamed in [false, true] {
            assert_eq!(
                kinds(text_target, "Result", streamed),
                ["unsplit-ref", "break", "target"]
            );
            assert_eq!(
                kinds(break_target, "Result", streamed),
                ["prefix", "break", "result-tail", "break", "break", "target"]
            );
            assert_eq!(
                kinds(break_target, "Stale", streamed),
                ["unsplit-ref", "break", "break", "target"]
            );
            assert_eq!(
                kinds(table_target, "Result", streamed),
                ["unsplit-ref", "break", "break", "target"]
            );

            for (instruction, expected_breaks) in [
                ("REF Anchor", 3),
                ("REF Anchor \\p", 2),
                ("REF Anchor \\n", 2),
                ("REF Anchor \\* MERGEFORMAT", 2),
                ("REF \"Anchor Other\" \\h", 2),
            ] {
                let xml = body(break_target, "Result").replace("REF Anchor \\h", instruction);
                let data = build_docx_with_media(&xml);
                let doc = if streamed {
                    parse_from_bytes_streamed_with_limits(&data, None, None, "ref-switch-test")
                } else {
                    parse_from_bytes(&data)
                }
                .expect("valid synthetic document");
                assert_eq!(
                    doc.body
                        .iter()
                        .filter(|part| matches!(part, BodyElement::PageBreak { .. }))
                        .count(),
                    expected_breaks,
                    "instruction {instruction}"
                );
            }
        }
    }

    #[test]
    fn ref_leading_break_applies_to_separate_fields_but_not_nested_results() {
        let field = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText> REF Anchor </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>Result</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        let target = r#"<w:p><w:bookmarkStart w:id="1" w:name="Anchor"/>
  <w:r><w:br w:type="page"/></w:r></w:p>
<w:p><w:r><w:t>Result</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#;
        let separate = format!(
            r#"<w:p><w:r><w:t>A </w:t></w:r>{field}<w:r><w:t> B </w:t></w:r>{field}</w:p>{target}"#
        );
        let nested = format!(
            r#"<w:p><w:r><w:t>A </w:t></w:r>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText> REF Anchor </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText> HYPERLINK x </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>Result</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>{target}"#
        );
        let break_count = |body: &str| {
            let doc = parse_from_bytes_streamed_with_limits(
                &build_docx_with_media(body),
                None,
                None,
                "ref-test",
            )
            .expect("valid synthetic document");
            doc.body
                .iter()
                .filter(|part| matches!(part, BodyElement::PageBreak { .. }))
                .count()
        };
        assert_eq!(break_count(&separate), 3);
        assert_eq!(break_count(&nested), 1);

        // The break stands before the field's result, so a heading before a
        // style separator (§17.3.2.36) ends one run further on.
        let mark = r#"<w:pPr><w:outlineLvl w:val="0"/><w:rPr><w:specVanish/></w:rPr></w:pPr>"#;
        let heading = format!(
            r#"<w:p>{mark}<w:r><w:t>A </w:t></w:r>{field}<w:r><w:t> B</w:t></w:r></w:p>
<w:p><w:r><w:t>Text</w:t></w:r></w:p>{target}"#
        );
        let doc = parse_from_bytes_streamed_with_limits(
            &build_docx_with_media(&heading),
            None,
            None,
            "ref-test",
        )
        .expect("valid synthetic document");
        let ends: Vec<Vec<usize>> = doc
            .body
            .iter()
            .filter_map(|part| match part {
                BodyElement::Paragraph(p) => p.heading_parts.as_ref(),
                _ => None,
            })
            .map(|parts| parts.iter().map(|part| part.end).collect())
            .collect();
        assert_eq!(ends, [[1, 1], [2, 3]]);
    }

    /// End-to-end through `parse()`: an inline `<w:drawing>` whose `<a:blip>`
    /// carries ONLY an `asvg:svgBlip` (no raster `r:embed`) must still produce
    /// an `ImageRun`, with the SVG path on both `svg_image_path` and (as the
    /// fallback) `image_path`. Also pins the `load_media_map` mime fix: the
    /// `.svg` part is labeled `image/svg+xml`, not `image/png`.
    #[test]
    fn inline_drawing_with_svg_blip_and_no_raster_still_parses() {
        let body = r#"<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">
    <wp:extent cx="304800" cy="304800"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill>
          <a:blip>
            <a:extLst>
              <a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rIdSvg"/></a:ext>
            </a:extLst>
          </a:blip>
        </pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#;
        let data = build_docx_with_media(body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let img = doc
            .body
            .iter()
            .find_map(|el| match el {
                BodyElement::Paragraph(p) => p.runs.iter().find_map(|r| match r {
                    DocRun::Image(im) => Some(im),
                    _ => None,
                }),
                _ => None,
            })
            .expect("an inline svg-only image must parse");

        let svg_path = img
            .svg_image_path
            .as_deref()
            .expect("svg_image_path must be Some for an svgBlip-only picture");
        assert_eq!(svg_path, "word/media/image2.svg");
        assert_eq!(
            img.image_path, "word/media/image2.svg",
            "image_path must fall back to the SVG path when no raster blip is embedded"
        );
        assert_eq!(img.mime_type, "image/svg+xml");
        // 304800 EMU / 12700 = 24pt.
        assert!((img.width_pt - 24.0).abs() < 1e-6);
    }

    /// A dangling image relationship is unavailable paint, not absent layout.
    /// The authored `wp:extent` still owns inline advance and line height, so the
    /// parser retains a private unavailable-drawing record rather than deleting
    /// the run and collapsing surrounding flow.
    #[test]
    fn missing_media_part_retains_inline_drawing_geometry() {
        use zip::write::SimpleFileOptions;
        let document_xml = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
  <w:p><w:r><w:drawing>
    <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
               xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
      <wp:extent cx="304800" cy="304800"/>
      <a:graphic><a:graphicData>
        <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
          <pic:blipFill><a:blip r:embed="rIdPng"/></pic:blipFill>
        </pic:pic>
      </a:graphicData></a:graphic>
    </wp:inline>
  </w:drawing></w:r></w:p>
</w:body></w:document>"#;
        // The rels declare media/image1.png, but the archive below deliberately
        // omits that part.
        let rels_xml = r#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdPng" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
</Relationships>"#;
        let mut buf = Vec::new();
        {
            let mut zw = zip::ZipWriter::new(Cursor::new(&mut buf));
            crate::parser::write_test_content_types(&mut zw);
            let opts = SimpleFileOptions::default();
            let mut put = |name: &str, bytes: &[u8]| {
                use std::io::Write;
                zw.start_file(name, opts).unwrap();
                zw.write_all(bytes).unwrap();
            };
            put("word/document.xml", document_xml.as_bytes());
            put("word/_rels/document.xml.rels", rels_xml.as_bytes());
            // NOTE: word/media/image1.png is intentionally NOT written.
            zw.finish().unwrap();
        }
        let doc =
            parse_from_bytes(&buf).expect("parse must succeed even with a dangling image rId");
        let unavailable = doc
            .body
            .iter()
            .find_map(|el| match el {
                BodyElement::Paragraph(p) => p.runs.iter().find_map(|run| match run {
                    DocRun::UnavailableDrawing(run) => Some(run),
                    _ => None,
                }),
                _ => None,
            })
            .expect("a dangling image relationship must retain its authored geometry");
        assert_eq!(
            unavailable.resource_kind,
            UnavailableDrawingResourceKind::Image
        );
        assert!((unavailable.width_pt - 24.0).abs() < 1e-6);
        assert!((unavailable.height_pt - 24.0).abs() < 1e-6);
        assert!(unavailable.anchor_acquisition.is_none());
        let json = doc
            .body
            .iter()
            .find_map(|element| match element {
                BodyElement::Paragraph(paragraph) => paragraph.runs.iter().find_map(|run| {
                    matches!(run, DocRun::UnavailableDrawing(_))
                        .then(|| serde_json::to_value(run).expect("run serializes"))
                }),
                _ => None,
            })
            .expect("unavailable run JSON");
        assert_eq!(json["type"], "unavailableDrawing");
        assert_eq!(json["resourceKind"], "image");
        assert_eq!(json["widthPt"], 24.0);
        assert_eq!(json["heightPt"], 24.0);
        assert!(json.get("imagePath").is_none());
        assert!(json.get("__anchorAcquisition").is_none());
    }

    /// `load_media_map` must normalize `..` segments in a relationship Target
    /// (ECMA-376 Part 2 §9.3). A media ref that walks up out of a nested part's
    /// directory — e.g. `../media/footnote.png` resolved against
    /// `word/charts/` — must become the canonical part name
    /// `word/media/footnote.png`, so the existence check finds the entry and the
    /// rId is mapped. Before the shared `ooxml_common::rels::resolve_target`
    /// migration, docx concatenated `base_dir + target` verbatim, leaving the
    /// unresolved `word/charts/../media/footnote.png`; whether that matched a
    /// zip entry was left to the zip lib's leniency. This pins the fix.
    #[test]
    fn load_media_map_normalizes_dotdot_target() {
        use zip::write::SimpleFileOptions;
        let mut buf = Vec::new();
        {
            let mut zw = zip::ZipWriter::new(Cursor::new(&mut buf));
            crate::parser::write_test_content_types(&mut zw);
            let opts = SimpleFileOptions::default();
            let mut put = |name: &str, bytes: &[u8]| {
                use std::io::Write;
                zw.start_file(name, opts).unwrap();
                zw.write_all(bytes).unwrap();
            };
            // The media part lives at the canonical (normalized) name.
            put("word/media/footnote.png", PNG_1X1);
            zw.finish().unwrap();
        }
        let mut zip = Zip::new(Cursor::new(buf)).unwrap();

        // A part at word/charts/chart1.xml references the media one directory up.
        let relationships = parse_opc_rels(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                 <Relationship Id="rIdImg" Target="../media/footnote.png"/>
               </Relationships>"#,
        );
        let media_map = load_media_map(&mut zip, &relationships, "word/charts/chart1.xml");

        assert_eq!(
            media_map.get("rIdImg").map(String::as_str),
            Some("word/media/footnote.png"),
            "`..` must be normalized so the resolved path is the canonical part name"
        );
    }

    /// End-to-end: an inline `<a:blip r:embed>` with a raster fallback AND an
    /// svgBlip extension keeps the PNG path on `image_path` and the SVG path on
    /// `svg_image_path` (the renderer prefers the vector, falling back on decode
    /// failure).
    #[test]
    fn inline_drawing_with_raster_and_svg_blip_emits_both() {
        let body = r#"<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
             xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">
    <wp:extent cx="304800" cy="304800"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill>
          <a:blip r:embed="rIdPng">
            <a:extLst>
              <a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rIdSvg"/></a:ext>
            </a:extLst>
          </a:blip>
        </pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#;
        let data = build_docx_with_media(body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let img = doc
            .body
            .iter()
            .find_map(|el| match el {
                BodyElement::Paragraph(p) => p.runs.iter().find_map(|r| match r {
                    DocRun::Image(im) => Some(im),
                    _ => None,
                }),
                _ => None,
            })
            .expect("an inline image must parse");
        assert_eq!(
            img.image_path, "word/media/image1.png",
            "image_path must be the PNG fallback when a raster r:embed is present"
        );
        assert_eq!(img.mime_type, "image/png");
        assert_eq!(
            img.svg_image_path.as_deref(),
            Some("word/media/image2.svg"),
            "svg_image_path must carry the vector original"
        );
    }

    /// Find the single `ImageRun` produced by parsing a body built with
    /// `build_docx_with_media` (scoped to this test module).
    fn only_image(doc: &Document) -> &ImageRun {
        doc.body
            .iter()
            .find_map(|el| match el {
                BodyElement::Paragraph(p) => p.runs.iter().find_map(|r| match r {
                    DocRun::Image(im) => Some(im),
                    _ => None,
                }),
                _ => None,
            })
            .expect("expected one inline image")
    }

    /// ECMA-376 §20.1.8.55 — an inline picture whose `<pic:blipFill>` carries a
    /// non-zero `<a:srcRect>` populates `ImageRun.src_rect` with the four insets
    /// converted from ST_Percentage (1000ths of a percent) to signed fractions.
    /// Mirrors sample-13 Fig.2's left-slice crop `l="8827" t="5949" r="64210"
    /// b="65916"` ⇒ 0.08827 / 0.05949 / 0.64210 / 0.65916.
    #[test]
    fn inline_drawing_src_rect_populates_fractions() {
        let body = r#"<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <wp:extent cx="304800" cy="304800"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill>
          <a:blip r:embed="rIdPng"/>
          <a:srcRect l="8827" t="5949" r="64210" b="65916"/>
          <a:stretch><a:fillRect/></a:stretch>
        </pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#;
        let data = build_docx_with_media(body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let img = only_image(&doc);
        let sr = img
            .src_rect
            .as_ref()
            .expect("a non-zero <a:srcRect> must populate src_rect");
        assert!((sr.l - 0.08827).abs() < 1e-9, "l={}", sr.l);
        assert!((sr.t - 0.05949).abs() < 1e-9, "t={}", sr.t);
        assert!((sr.r - 0.64210).abs() < 1e-9, "r={}", sr.r);
        assert!((sr.b - 0.65916).abs() < 1e-9, "b={}", sr.b);
    }

    /// An absent `<a:srcRect>` (and the explicit all-zero `<a:srcRect/>` Word
    /// emits for an uncropped picture) both leave `src_rect` as `None` — the
    /// renderer then draws the full bitmap.
    #[test]
    fn inline_drawing_no_or_zero_src_rect_is_none() {
        for srcrect in [
            "",
            "<a:srcRect/>",
            r#"<a:srcRect l="0" t="0" r="0" b="0"/>"#,
        ] {
            let body = format!(
                r#"<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <wp:extent cx="304800" cy="304800"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill><a:blip r:embed="rIdPng"/>{srcrect}<a:stretch/></pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#
            );
            let data = build_docx_with_media(&body);
            let doc = parse_from_bytes(&data).expect("parse must succeed");
            let img = only_image(&doc);
            assert!(
                img.src_rect.is_none(),
                "srcRect={srcrect:?} must yield None, got {:?}",
                img.src_rect
            );
        }
    }

    /// ECMA-376 §20.1.8.23 — an inline picture whose `<a:blip>` carries a
    /// `<a:duotone>` (a CT_Blip effect child, per the XSD sequence) populates
    /// `ImageRun.duotone` with the two resolved endpoints. `clr1` is the dark
    /// endpoint, `clr2` the light endpoint; both resolve through the shared
    /// DrawingML colour grammar (here plain srgbClr, so no theme is needed).
    #[test]
    fn inline_drawing_duotone_populates_endpoints() {
        let body = r#"<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <wp:extent cx="304800" cy="304800"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill>
          <a:blip r:embed="rIdPng">
            <a:duotone>
              <a:prstClr val="black"/>
              <a:srgbClr val="DAB6BA"/>
            </a:duotone>
          </a:blip>
          <a:stretch><a:fillRect/></a:stretch>
        </pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#;
        let data = build_docx_with_media(body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let img = only_image(&doc);
        let duo = img
            .duotone
            .as_ref()
            .expect("a <a:duotone> must populate the duotone field");
        assert_eq!(duo.clr1, "000000", "clr1 = black prstClr (dark endpoint)");
        assert_eq!(duo.clr2, "DAB6BA", "clr2 = srgbClr (light endpoint)");
    }

    #[test]
    fn picture_brightness_and_contrast_survive_parsing() {
        for container in ["inline", "anchor"] {
            let body = format!(
                r#"<w:p><w:r><w:drawing>
              <wp:{container} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                relativeHeight="0" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                <wp:simplePos x="0" y="0"/>
                <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
                <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
                <wp:extent cx="304800" cy="304800"/><wp:wrapNone/>
                <a:graphic><a:graphicData>
                  <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
                    <pic:blipFill><a:blip r:embed="rIdPng">
                      <a:lum bright="90000" contrast="0"/>
                      <a:duotone><a:srgbClr val="000000"/><a:srgbClr val="FFFFFF"/></a:duotone>
                      <a:lum bright="0" contrast="-50000"/>
                    </a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
                    <pic:spPr><a:xfrm rot="5400000" flipH="1" flipV="true"/></pic:spPr>
                  </pic:pic>
                </a:graphicData></a:graphic>
              </wp:{container}>
            </w:drawing></w:r></w:p>"#
            );
            let doc = parse_from_bytes(&build_docx_with_media(&body)).expect("parse must succeed");
            let image = serde_json::to_value(only_image(&doc)).unwrap();
            assert_eq!(
                image["rotation"], 90.0,
                "{container} must retain the host orientation for recursive effects"
            );
            assert_eq!(image["flipH"], true);
            assert_eq!(image["flipV"], true);
            assert_eq!(
                image["blipEffects"],
                serde_json::json!([
                    {"type": "luminance", "bright": 0.9, "contrast": 0.0},
                    {"type": "duotone", "clr1":"000000", "clr2":"FFFFFF"},
                    {"type": "luminance", "bright": 0.0, "contrast": -0.5}
                ]),
                "{container}"
            );
        }
    }

    /// Issue #2175: Word's Watermark dialog writes Washout on a standalone VML
    /// picture as gain/blacklevel. It must reach the same `<a:lum>` correction
    /// Word writes for Washout on a DrawingML picture.
    #[test]
    fn vml_picture_watermark_washout_is_a_luminance_correction() {
        let body = r#"<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
            <v:shape style="position:absolute;width:200pt;height:100pt;z-index:-1">
              <v:imagedata r:id="rIdPng" gain="19661f" blacklevel="22938f"/>
            </v:shape></w:pict></w:r></w:p>"#;
        let doc = parse_from_bytes(&build_docx_with_media(body)).expect("parse must succeed");
        let image = only_image(&doc);
        let [BlipEffect::Luminance { bright, contrast }] = image.blip_effects.as_slice() else {
            panic!(
                "expected one luminance effect, got {:?}",
                image.blip_effects
            );
        };
        assert!((bright - 0.7).abs() < 1e-4, "bright {bright}");
        assert!((contrast + 0.7).abs() < 1e-4, "contrast {contrast}");
    }

    /// Standalone VML pictures disclose effects they leave unapplied, in every
    /// story and for OLE previews: Washout with grayscale has no measured
    /// order, so grayscale draws, Washout is withheld, and that is disclosed.
    #[test]
    fn standalone_vml_pictures_disclose_withheld_effects_in_every_path() {
        use std::io::Write;
        use zip::write::SimpleFileOptions;
        let w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        let r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let ns = format!(r#"xmlns:w="{w}" xmlns:r="{r}" xmlns:v="urn:schemas-microsoft-com:vml""#);
        let effects = r#"gain="19661f" blacklevel="22938f" grayscale="t""#;
        let pict = format!(
            r#"<w:p><w:r><w:pict><v:shape style="width:20pt;height:10pt"><v:imagedata src="media/a.png" {effects}/></v:shape></w:pict></w:r></w:p>"#
        );
        let object = format!(
            r#"<w:p><w:r><w:object w:dxaOrig="400" w:dyaOrig="200"><v:shape style="width:20pt;height:10pt"><v:imagedata r:id="img" {effects}/></v:shape></w:object></w:r></w:p>"#
        );
        let document = format!(
            r#"<w:document {ns}><w:body>{pict}{object}
            <w:sectPr><w:headerReference w:type="default" r:id="header"/><w:footerReference w:type="default" r:id="footer"/></w:sectPr>
            </w:body></w:document>"#
        );
        let parts = [
            ("word/document.xml".to_string(), document),
            (
                "word/header.xml".to_string(),
                format!("<w:hdr {ns}>{pict}</w:hdr>"),
            ),
            (
                "word/footer.xml".to_string(),
                format!("<w:ftr {ns}>{pict}</w:ftr>"),
            ),
            ("word/media/a.png".to_string(), "png".to_string()),
            (
                "word/_rels/document.xml.rels".to_string(),
                format!(
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="header" Type="{r}/header" Target="header.xml"/><Relationship Id="footer" Type="{r}/footer" Target="footer.xml"/><Relationship Id="img" Type="{r}/image" Target="media/a.png"/></Relationships>"#
                ),
            ),
        ];
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(Cursor::new(&mut bytes));
            write_test_content_types(&mut writer);
            for (path, xml) in parts {
                writer
                    .start_file(path, SimpleFileOptions::default())
                    .unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
        }
        for streamed in [false, true] {
            let doc = if streamed {
                parse_from_bytes_streamed_with_limits(&bytes, None, None, "standalone-vml-test")
            } else {
                parse_from_bytes(&bytes)
            }
            .unwrap();
            let images: Vec<&ImageRun> = doc
                .body
                .iter()
                .filter_map(|el| match el {
                    BodyElement::Paragraph(p) => Some(p.runs.iter()),
                    _ => None,
                })
                .flatten()
                .filter_map(|run| match run {
                    DocRun::Image(image) => Some(image.as_ref()),
                    _ => None,
                })
                .collect();
            assert_eq!(images.len(), 2, "pict and OLE preview, streamed={streamed}");
            assert!(images
                .iter()
                .all(|image| image.duotone.is_some() && image.blip_effects.is_empty()));
            assert_eq!(
                doc.diagnostics
                    .iter()
                    .filter(|d| d.code == PARSE_DIAGNOSTIC_CODE_UNSUPPORTED_VML_CONTENT)
                    .count(),
                4,
                "body pict, body OLE preview, header, footer; streamed={streamed}"
            );
        }
    }

    /// A picture without a `<a:duotone>` leaves `duotone` None — guards the new
    /// branch from firing spuriously, so non-duotone pictures stay unchanged.
    #[test]
    fn inline_drawing_no_duotone_is_none() {
        let body = r#"<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <wp:extent cx="304800" cy="304800"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill><a:blip r:embed="rIdPng"/><a:stretch/></pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#;
        let data = build_docx_with_media(body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let img = only_image(&doc);
        assert!(img.duotone.is_none(), "duotone must be None when absent");
    }

    /// ECMA-376 §20.1.8.6 — an inline picture whose `<a:blip>` carries an
    /// `<a:alphaModFix amt="…">` populates `ImageRun.alpha` with the fraction
    /// `amt/100000`. `amt=60000` ⇒ 0.60. An opaque (or absent) blip leaves it
    /// None so the renderer keeps its full-opacity fast path.
    #[test]
    fn inline_drawing_alpha_mod_fix_populates_alpha() {
        let body = r#"<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <wp:extent cx="304800" cy="304800"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill>
          <a:blip r:embed="rIdPng"><a:alphaModFix amt="60000"/></a:blip>
          <a:stretch><a:fillRect/></a:stretch>
        </pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#;
        let data = build_docx_with_media(body);
        let doc = parse_from_bytes(&data).expect("parse must succeed");
        let img = only_image(&doc);
        assert!(
            img.alpha.is_none(),
            "ordered alpha must not also be painted globally"
        );
        assert_eq!(img.blip_effects, vec![BlipEffect::AlphaModFix { amt: 0.6 }]);
    }

    /// A picture without an `<a:alphaModFix>` (and one at 100%) leaves `alpha`
    /// None — the opaque fast path stays unchanged.
    #[test]
    fn inline_drawing_no_or_opaque_alpha_is_none() {
        for amf in ["", r#"<a:alphaModFix amt="100000"/>"#] {
            let body = format!(
                r#"<w:p><w:r><w:drawing>
  <wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
             xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
    <wp:extent cx="304800" cy="304800"/>
    <a:graphic><a:graphicData>
      <pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
        <pic:blipFill><a:blip r:embed="rIdPng">{amf}</a:blip><a:stretch/></pic:blipFill>
      </pic:pic>
    </a:graphicData></a:graphic>
  </wp:inline>
</w:drawing></w:r></w:p>"#
            );
            let data = build_docx_with_media(&body);
            let doc = parse_from_bytes(&data).expect("parse must succeed");
            let img = only_image(&doc);
            assert!(
                img.alpha.is_none(),
                "amf={amf:?} must yield None, got {:?}",
                img.alpha
            );
        }
    }
}
