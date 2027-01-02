//! Preview pictures of OLE objects that only the VML drawing part of the slide holds.

use crate::picture::png_size_from_bytes;
use crate::types::*;
use crate::{read_zip_head, read_zip_str, PptxZip};
use ooxml_common::blip::mime_from_ext;
use ooxml_common::retained_package::FormatPackage;
use std::collections::HashMap;

/// Relationship types of the VML Drawing part (ECMA-376 Part 1 §15.2.20),
/// Transitional and Strict.
const VML_DRAWING_REL_TYPES: &[&str] = &[
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/vmlDrawing",
];

/// The OLE previews of one legacy VML drawing part, shared by every host part
/// (slide, layout, master) whose `vmlDrawing` relationship names that part.
///
/// Filtered when built: only a `v:shape` with an `o:spid` whose `<v:imagedata>`
/// relationship is an internal image relationship naming an *existing* package
/// entry with an image media type contributes an entry. External, non-image and
/// dangling relationships are dropped before anything is stored. Each entry
/// holds the SPID, the crop, and the operation-wide interned name of the image
/// entry, so no relationship target and no per-shape or per-index path string
/// is retained.
#[derive(Debug, Default)]
pub(crate) struct VmlOlePreviewIndex {
    entries: HashMap<String, (std::rc::Rc<str>, Option<ooxml_common::blip::SrcRect>)>,
}

/// Per-operation OLE preview state on `PptxZip`.
///
/// Identity is the *stored* ZIP entry name returned by the package lookup
/// (`PackageSession::entry_name`), so names that are equivalent under ECMA-376
/// Part 2 §6.2.2.3 (ASCII case folding, percent-encoding) share one entry:
/// - `entries` interns each existing entry name used here (VML parts and
///   preview images) once per operation, so each entry has at most one
///   `Rc<str>`;
/// - `by_vml_part` holds one index per distinct VML entry, shared by every host
///   that uses it, so each VML part is read and parsed once per operation;
/// - `host` is a single slot mapping the host part being walked to its VML
///   entry.
#[derive(Debug, Default)]
pub(crate) struct VmlOlePreviewCache {
    entries: std::collections::HashSet<std::rc::Rc<str>>,
    by_vml_part: HashMap<std::rc::Rc<str>, std::rc::Rc<VmlOlePreviewIndex>>,
    host: Option<(String, Option<std::rc::Rc<str>>)>,
}

impl VmlOlePreviewCache {
    pub(crate) fn clear(&mut self) {
        self.entries.clear();
        self.by_vml_part.clear();
        self.host = None;
    }

    /// The single shared allocation for a stored entry name.
    fn intern(&mut self, stored: String) -> std::rc::Rc<str> {
        if let Some(existing) = self.entries.get(stored.as_str()) {
            return existing.clone();
        }
        let interned: std::rc::Rc<str> = std::rc::Rc::from(stored);
        self.entries.insert(interned.clone());
        interned
    }
}

#[cfg(test)]
thread_local! {
    /// Test probe: how many VML OLE preview indexes were built.
    static VML_OLE_INDEX_BUILDS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// The stored entry name of the VML drawing part that `host`'s implicit
/// `vmlDrawing` relationship names (Part 1 §15.2.20), if it exists.
fn host_vml_part(host: &str, zip: &mut PptxZip) -> Option<String> {
    let rels_xml = read_zip_str(zip, &ooxml_common::rels::relationship_part_path(host)).ok()?;
    let rels_doc = crate::parse_preflighted_pptx_xml(&rels_xml).ok()?;
    let target =
        ooxml_common::rels::find_internal_rel_target_by_types(&rels_doc, VML_DRAWING_REL_TYPES)?;
    zip.entry_name(&ooxml_common::rels::resolve_part_name(host, &target)?)
}

/// Build the filtered preview index of one VML entry (see
/// [`VmlOlePreviewIndex`]). An unreadable or malformed part yields an empty
/// index, which is cached like a full one. Image entry names are interned in
/// `zip.ole_vml_previews`.
fn build_vml_ole_preview_index(vml_path: &str, zip: &mut PptxZip) -> VmlOlePreviewIndex {
    #[cfg(test)]
    VML_OLE_INDEX_BUILDS.with(|count| count.set(count.get() + 1));
    let mut index = VmlOlePreviewIndex::default();
    let Ok(vml_xml) = read_zip_str(zip, vml_path) else {
        return index;
    };
    let Ok(vml_doc) = crate::parse_preflighted_pptx_xml(&vml_xml) else {
        return index;
    };
    // The VML part's own rels, keeping TargetMode and Type for the filter.
    let vml_rels = read_zip_str(zip, &ooxml_common::rels::relationship_part_path(vml_path))
        .ok()
        .and_then(|xml| {
            crate::parse_preflighted_pptx_xml(&xml)
                .ok()
                .map(|doc| ooxml_common::rels::parse_rels_document(&doc))
        })
        .unwrap_or_default();
    // rId → interned existing image entry (None: filtered out). Transient.
    let mut by_rel: HashMap<&str, Option<std::rc::Rc<str>>> = HashMap::new();
    for shape in vml_doc
        .descendants()
        .filter(|n| n.is_element() && n.tag_name().name() == "shape")
    {
        let Some(spid) = shape.attribute((ooxml_common::vml::OFFICE_NS, "spid")) else {
            continue;
        };
        if index.entries.contains_key(spid) {
            continue; // the first shape with a given spid wins, as a lookup would
        }
        let Some(imagedata) = shape
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "imagedata")
        else {
            continue;
        };
        let Some(rid) = ooxml_common::vml::imagedata_rel_id(imagedata) else {
            continue;
        };
        let path = match by_rel.get(rid) {
            Some(path) => path.clone(),
            None => {
                let path = (|| {
                    let path = ooxml_common::vml::image_rel_part(vml_rels.get(rid)?, vml_path)?;
                    // Only a genuine, existing image part enters the picture
                    // pipeline (the preview is typically EMF/WMF/PNG). The
                    // lookup reads the central directory only.
                    let stored = zip.entry_name(&path)?;
                    if !mime_from_ext(&stored).starts_with("image/") {
                        return None;
                    }
                    Some(zip.ole_vml_previews.intern(stored))
                })();
                by_rel.insert(rid, path.clone());
                path
            }
        };
        let Some(path) = path else {
            continue;
        };
        index.entries.insert(
            spid.to_owned(),
            (path, ooxml_common::vml::imagedata_crop(imagedata)),
        );
    }
    index
}

/// Build the preview picture of a spid-only `<p:oleObj>` from the legacy VML
/// drawing of `part` (a slide, layout or master — each may carry its own
/// implicit `vmlDrawing` relationship, Part 1 §15.2.20). The `v:shape` whose
/// `o:spid` equals `spid` names its picture through `<v:imagedata o:relid>`,
/// resolved against the VML part's own rels: only an internal image
/// relationship naming an existing package entry qualifies. The graphicFrame
/// `<p:xfrm>` is authoritative for placement, exactly as for the `<p:pic>`
/// preview; the imagedata crop insets become the picture's source rectangle.
///
/// The host → VML mapping is re-derived only when the host part changes, and
/// each VML entry is indexed once per operation and shared by all hosts.
pub(crate) fn vml_ole_preview_picture(
    spid: &str,
    gf: &Transform,
    part: &str,
    zip: &mut PptxZip,
) -> Option<PictureElement> {
    if gf.cx == 0 || gf.cy == 0 {
        return None;
    }
    let vml_part = match &zip.ole_vml_previews.host {
        Some((host, vml_part)) if host == part => vml_part.clone(),
        _ => {
            let vml_part =
                host_vml_part(part, zip).map(|stored| zip.ole_vml_previews.intern(stored));
            zip.ole_vml_previews.host = Some((part.to_owned(), vml_part.clone()));
            vml_part
        }
    }?;
    let index = match zip.ole_vml_previews.by_vml_part.get(&vml_part) {
        Some(index) => index.clone(),
        None => {
            let index = std::rc::Rc::new(build_vml_ole_preview_index(&vml_part, zip));
            zip.ole_vml_previews
                .by_vml_part
                .insert(vml_part, index.clone());
            index
        }
    };
    let (path, src_rect) = index.entries.get(spid)?;
    let src_rect = *src_rect;
    let image_path = path.to_string();
    let mime_type = mime_from_ext(&image_path).to_owned();
    // The same bounded 24-byte header probe as the `<p:pic>` path.
    let head = read_zip_head(zip, &image_path, 24).ok()?;
    let size = png_size_from_bytes(&head);
    Some(PictureElement {
        id: None,
        x: gf.x,
        y: gf.y,
        width: gf.cx,
        height: gf.cy,
        rotation: gf.rot,
        flip_h: gf.flip_h,
        flip_v: gf.flip_v,
        image_path,
        mime_type,
        svg_image_path: None,
        intrinsic_width_px: size.map(|(w, _)| w),
        intrinsic_height_px: size.map(|(_, h)| h),
        stroke: None,
        fill: None,
        prst_geom: None,
        prst_adjust: None,
        src_rect,
        alpha: None,
        duotone: None,
        blip_effects: Vec::new(),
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

#[cfg(test)]
mod ole_tests {
    use super::*;
    use crate::master::LayoutPlaceholders;
    use crate::shape::parse_sp_tree_node;
    use ooxml_common::depth::DepthGuard;
    use std::io::{Cursor, Write};

    /// A 2×2 PNG so `png_size_from_bytes` returns Some((2, 2)) and
    /// `read_zip_bytes` succeeds. Only the 8-byte signature + IHDR are read.
    fn tiny_png() -> Vec<u8> {
        let mut b = Vec::new();
        b.extend_from_slice(b"\x89PNG\r\n\x1a\n"); // signature
        b.extend_from_slice(&[0, 0, 0, 13]); // IHDR length
        b.extend_from_slice(b"IHDR");
        b.extend_from_slice(&2u32.to_be_bytes()); // width
        b.extend_from_slice(&2u32.to_be_bytes()); // height
        b.extend_from_slice(&[8, 6, 0, 0, 0]); // bit depth / colour type / etc.
        b.extend_from_slice(&[0, 0, 0, 0]); // fake CRC (unread)
        b
    }

    fn zip_with(parts: &[(&str, &[u8])]) -> PptxZip {
        let mut buf = Vec::new();
        {
            let mut w = zip::ZipWriter::new(Cursor::new(&mut buf));
            let o = zip::write::SimpleFileOptions::default();
            for (path, bytes) in parts {
                w.start_file(*path, o).unwrap();
                w.write_all(bytes).unwrap();
            }
            w.finish().unwrap();
        }
        PptxZip::new(Cursor::new(buf)).unwrap()
    }

    const OLE_URI: &str = "http://schemas.openxmlformats.org/presentationml/2006/ole";

    fn ns() -> &'static str {
        concat!(
            r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" "#,
            r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
            r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
            r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006""#
        )
    }

    fn run(xml: &str, zip: &mut PptxZip, rels: &HashMap<String, String>) -> Vec<SlideElement> {
        let doc = roxmltree::Document::parse(xml).unwrap();
        let lph = LayoutPlaceholders::default();
        let theme = HashMap::new();
        let smart = HashMap::new();
        let mut out = Vec::new();
        parse_sp_tree_node(
            doc.root_element(),
            &lph,
            "ppt/slides/slide1.xml",
            rels,
            &smart,
            zip,
            &theme,
            &mut out,
            false,
            None,
            DepthGuard::root(),
        );
        out
    }

    // ── MCE AlternateContent selection (ECMA-376 Part 3 §9.3) ───────────────
    //
    // A `<p:pic>` whose `<a:blip r:embed>` names `embed`, sized so
    // `parse_picture` yields a `SlideElement::Picture` with `image_path`
    // `ppt/media/<embed>.png`. Used to tell which MCE branch was selected.
    fn mce_pic(embed: &str) -> String {
        format!(
            r#"<p:pic>
                 <p:nvPicPr><p:cNvPr id="7" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                 <p:blipFill><a:blip r:embed="{embed}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                 <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                   <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
               </p:pic>"#
        )
    }

    /// `<mc:AlternateContent>` whose Choice carries `mce_pic("choice")` behind the
    /// given `requires` prefix, and whose Fallback carries `mce_pic("fallback")`.
    /// The `unk`/`a14`/`p14` prefixes are declared so `Requires` resolves. Returns
    /// the single emitted picture's `image_path` (or a marker string).
    fn mce_selected_pic_path(requires: &str, choice_inner: &str) -> Vec<SlideElement> {
        mce_run(&mce_xml(requires, choice_inner))
    }

    fn mce_run(xml: &str) -> Vec<SlideElement> {
        let mut rels = HashMap::new();
        rels.insert("rIdChoice".to_string(), "../media/choice.png".to_string());
        rels.insert(
            "rIdFallback".to_string(),
            "../media/fallback.png".to_string(),
        );
        let mut zip = zip_with(&[
            ("ppt/media/choice.png", &tiny_png()),
            ("ppt/media/fallback.png", &tiny_png()),
        ]);
        run(xml, &mut zip, &rels)
    }

    fn mce_xml(requires: &str, choice_inner: &str) -> String {
        format!(
            r#"<mc:AlternateContent {ns}
                 xmlns:unk="http://example.com/an/extension/we/do/not/understand"
                 xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
                 xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"
                 xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
                 <mc:Choice Requires="{requires}">{choice_inner}</mc:Choice>
                 <mc:Fallback>{fallback}</mc:Fallback>
               </mc:AlternateContent>"#,
            ns = ns(),
            requires = requires,
            choice_inner = choice_inner,
            fallback = mce_pic("rIdFallback"),
        )
    }

    #[test]
    fn equation_mce_retains_picture_preview_and_complete_choice_range() {
        let shape = r#"<p:sp xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
          <p:nvSpPr><p:cNvPr id="8" name="Equation"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
          <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m></a:p></p:txBody>
        </p:sp>"#;
        let selected = format!("{}{}{}", mce_pic("rIdChoice"), shape, shape);
        let out = mce_selected_pic_path("a14", &selected);
        assert_eq!(out.len(), 3);
        let SlideElement::Shape(shape) = &out[1] else {
            panic!("equation")
        };
        let fallback = shape.math_fallback.as_ref().expect("retained preview");
        assert_eq!((fallback.before, fallback.after), (1, 1));
        assert_eq!(only_pic_path(&fallback.elements), "ppt/media/fallback.png");
    }

    #[test]
    fn equation_table_mce_retains_complete_preview_for_table_only_and_mixed_branches() {
        let table = r#"<p:graphicFrame xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
          <p:nvGraphicFramePr><p:cNvPr id="9" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
          <p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
          <a:tblPr/><a:tblGrid><a:gridCol w="914400"/></a:tblGrid><a:tr h="914400"><a:tc>
          <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m></a:p></a:txBody>
          <a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic>
        </p:graphicFrame>"#;
        let text_shape = r#"<p:sp><p:nvSpPr><p:cNvPr id="10" name="Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>
          <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Text</a:t></a:r></a:p></p:txBody></p:sp>"#;
        for mixed in [false, true] {
            let choice = if mixed {
                format!("{}{}{}", text_shape, table, mce_pic("rIdChoice"))
            } else {
                table.to_string()
            };
            let out = mce_selected_pic_path("a14", &choice);
            let owner = usize::from(mixed);
            let SlideElement::Table(table) = &out[owner] else {
                panic!("equation table")
            };
            assert!(table.rows[0].cells[0]
                .text_body
                .as_ref()
                .unwrap()
                .paragraphs[0]
                .runs
                .iter()
                .any(|run| matches!(run, TextRun::Math { .. })));
            let value = serde_json::to_value(&out[owner]).unwrap();
            let preview = &value["mathFallback"];
            assert_eq!(preview["before"], owner);
            assert_eq!(preview["after"], owner);
            assert_eq!(
                preview["elements"][0]["imagePath"],
                "ppt/media/fallback.png"
            );
            // Recovery content follows its owning group just like the live table.
            let out = mce_run(&format!(
                r#"<p:grpSp {}><p:grpSpPr><a:xfrm>
                     <a:off x="100" y="200"/><a:ext cx="1828800" cy="1828800"/>
                     <a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/>
                   </a:xfrm></p:grpSpPr>{}</p:grpSp>"#,
                ns(),
                mce_xml("a14", &choice),
            ));
            let transformed = serde_json::to_value(&out[owner]).unwrap();
            let picture = &transformed["mathFallback"]["elements"][0];
            assert_eq!(picture["x"], 100);
            assert_eq!(picture["y"], 200);
            assert_eq!(picture["width"], 1828800);
        }
    }

    #[test]
    fn nested_groups_are_placed_from_the_outermost_inwards() {
        // A group stretched to twice its width holds a group turned 45 degrees
        // that holds a picture turned 45 degrees. Each is stretched across its
        // own turned box, so the picture gets the width of the outer stretch.
        let group = |xfrm: &str, inner: &str| {
            format!(
                r#"<p:grpSp {}><p:grpSpPr>{xfrm}</p:grpSpPr>{inner}</p:grpSp>"#,
                ns()
            )
        };
        let picture = mce_pic("rIdChoice");
        let (head, tail) = picture.split_once("<a:xfrm>").expect("picture placement");
        let (_, tail) = tail.split_once("</a:xfrm>").unwrap();
        let picture = format!(
            r#"{head}<a:xfrm rot="2700000"><a:off x="6000" y="12000"/><a:ext cx="32000" cy="10000"/></a:xfrm>{tail}"#
        );
        let out = mce_run(&group(
            r#"<a:xfrm><a:off x="0" y="0"/><a:ext cx="100000" cy="50000"/><a:chOff x="-25000" y="-25000"/><a:chExt cx="50000" cy="50000"/></a:xfrm>"#,
            &group(
                r#"<a:xfrm rot="2700000"><a:off x="-20000" y="-20000"/><a:ext cx="40000" cy="40000"/><a:chOff x="0" y="0"/><a:chExt cx="40000" cy="40000"/></a:xfrm>"#,
                &picture,
            ),
        ));
        let [SlideElement::Picture(picture)] = out.as_slice() else {
            panic!("one picture")
        };
        assert_eq!((picture.width, picture.height), (64_000, 10_000));
        // Centre 5657, -2828 from the middle of the outer group.
        assert_eq!((picture.x, picture.y), (23_657, 17_172));
        assert_eq!(picture.rotation, 90.0);
    }

    fn only_pic_path(out: &[SlideElement]) -> String {
        let pics: Vec<&String> = out
            .iter()
            .filter_map(|e| match e {
                SlideElement::Picture(p) => Some(&p.image_path),
                _ => None,
            })
            .collect();
        assert_eq!(pics.len(), 1, "expected exactly one Picture, got {out:?}");
        pics[0].clone()
    }

    /// ECMA-376 Part 3 §9.3(1) — a `<mc:Choice>` is selected only when EVERY
    /// namespace in its `Requires` is understood. `unk` is a namespace the pptx
    /// shape walker has no handler for; although the Choice's `<p:pic>` WOULD
    /// render, the consumer must NOT select an un-understood Choice — it selects
    /// the `<mc:Fallback>` instead. The old output-emptiness heuristic wrongly
    /// kept the Choice because its picture produced output; this pins §9.3.
    #[test]
    fn mce_unhandled_choice_selects_fallback_picture() {
        let out = mce_selected_pic_path("unk", &mce_pic("rIdChoice"));
        assert_eq!(
            only_pic_path(&out),
            "ppt/media/fallback.png",
            "un-understood Choice must yield the Fallback picture, not the Choice's"
        );
    }

    /// §9.3(1) — the drawing-2010 (`a14`) namespace IS understood by the pptx
    /// shape walker (Word/PowerPoint wrap ordinary `<p:sp>`/`<p:pic>` carrying an
    /// a14 extension in `<mc:Choice Requires="a14">`, e.g. sample-8's 115 such
    /// choices). The understood Choice must be selected and its picture kept, the
    /// Fallback dropped — guarding against a regression on those real slides.
    #[test]
    fn mce_understood_a14_choice_selected_over_fallback() {
        let out = mce_selected_pic_path("a14", &mce_pic("rIdChoice"));
        assert_eq!(
            only_pic_path(&out),
            "ppt/media/choice.png",
            "understood a14 Choice must be selected, Fallback dropped"
        );
    }

    /// §9.3 + the "understood = renderable" contract — `p14`
    /// (PowerPoint-2010, ink `<p:contentPart>`) is NOT rendered by the shape
    /// walker, so a `Requires="p14"` Choice must not be selected: the Fallback
    /// preview picture is drawn instead. (Matches sample-3's ink slides.)
    #[test]
    fn mce_ink_p14_contentpart_choice_falls_back_to_picture() {
        let out = mce_selected_pic_path("p14", r#"<p:contentPart r:id="rIdInk"/>"#);
        assert_eq!(
            only_pic_path(&out),
            "ppt/media/fallback.png",
            "un-rendered ink Choice must yield the Fallback picture"
        );
    }

    /// ECMA-376 §21.1.2.3.5 — a `<p:cNvPr><a:hlinkClick @r:id>` on a shape makes
    /// the whole shape an EXTERNAL click target; r:id resolves via slide rels.
    #[test]
    fn shape_cnv_hlink_click_external_resolves_url() {
        let mut rels = HashMap::new();
        rels.insert("rId9".to_string(), "https://example.com/".to_string());
        let mut zip = zip_with(&[]);
        let xml = format!(
            r#"<p:sp {ns}>
                <p:nvSpPr>
                  <p:cNvPr id="3" name="Rect"><a:hlinkClick r:id="rId9"/></p:cNvPr>
                  <p:cNvSpPr/><p:nvPr/>
                </p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
               </p:sp>"#,
            ns = ns()
        );
        let out = run(&xml, &mut zip, &rels);
        let shape = match &out[0] {
            SlideElement::Shape(s) => s,
            _ => panic!("expected a shape element"),
        };
        assert_eq!(shape.hyperlink.as_deref(), Some("https://example.com/"));
        assert!(shape.hyperlink_action.is_none());
    }

    /// A `<a:hlinkClick action="ppaction://hlinksldjump" r:id>` on a shape is an
    /// INTERNAL slide jump: `hyperlink` is the resolved internal slide part and
    /// `hyperlink_action` carries the raw ppaction verb. ECMA-376 §21.1.2.3.5.
    #[test]
    fn shape_cnv_hlink_click_internal_slidejump() {
        let mut rels = HashMap::new();
        rels.insert("rId3".to_string(), "../slides/slide3.xml".to_string());
        let mut zip = zip_with(&[]);
        let xml = format!(
            r#"<p:sp {ns}>
                <p:nvSpPr>
                  <p:cNvPr id="4" name="Btn"><a:hlinkClick action="ppaction://hlinksldjump" r:id="rId3"/></p:cNvPr>
                  <p:cNvSpPr/><p:nvPr/>
                </p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
               </p:sp>"#,
            ns = ns()
        );
        let out = run(&xml, &mut zip, &rels);
        let shape = match &out[0] {
            SlideElement::Shape(s) => s,
            _ => panic!("expected a shape element"),
        };
        assert_eq!(shape.hyperlink.as_deref(), Some("../slides/slide3.xml"));
        assert_eq!(
            shape.hyperlink_action.as_deref(),
            Some("ppaction://hlinksldjump")
        );
    }

    /// A shape with no cNvPr hlinkClick has both hyperlink fields None.
    #[test]
    fn shape_cnv_without_hlink_click_is_none() {
        let rels = HashMap::new();
        let mut zip = zip_with(&[]);
        let xml = format!(
            r#"<p:sp {ns}>
                <p:nvSpPr><p:cNvPr id="5" name="Plain"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                  <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
               </p:sp>"#,
            ns = ns()
        );
        let out = run(&xml, &mut zip, &rels);
        let shape = match &out[0] {
            SlideElement::Shape(s) => s,
            _ => panic!("expected a shape element"),
        };
        assert!(shape.hyperlink.is_none());
        assert!(shape.hyperlink_action.is_none());
    }

    /// PowerPoint's canonical OLE output: `mc:Choice Requires="v"` holds a
    /// spid-only `<p:oleObj>` (no `<p:pic>` — spid and pic are mutually exclusive,
    /// ECMA-376 Part 3 §B.1) and `mc:Fallback` holds the drawable pic-carrying
    /// oleObj. Because we do not understand the `v` (VML) namespace, MCE §9.3 says
    /// to render the Fallback. Selecting the first oleObj that actually has a
    /// `<p:pic>` must emit exactly ONE preview picture from the Fallback, even
    /// though the Choice's spid-only oleObj comes first in document order.
    #[test]
    fn ole_object_canonical_choice_spid_fallback_pic_emits_single_picture() {
        let mut rels = HashMap::new();
        rels.insert("rIdImg".to_string(), "../media/oleImage1.png".to_string());
        let mut zip = zip_with(&[("ppt/media/oleImage1.png", &tiny_png())]);

        // Choice: spid-only oleObj (VML shape reference, no drawable pic).
        let choice = r#"<p:oleObj spid="_x0000_s1026" r:id="rIdOle" progId="Excel.Sheet.12"><p:embed/></p:oleObj>"#;
        // Fallback: the pic-carrying oleObj we can actually render.
        let fallback = r#"<p:oleObj r:id="rIdOle" progId="Excel.Sheet.12"><p:embed/>
                 <p:pic>
                  <p:nvPicPr><p:cNvPr id="5" name="Object"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                  <p:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                  <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                   <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                 </p:pic>
                </p:oleObj>"#;
        let xml = format!(
            r#"<p:graphicFrame {ns}>
              <p:xfrm><a:off x="1000000" y="2000000"/><a:ext cx="1828800" cy="914400"/></p:xfrm>
              <a:graphic><a:graphicData uri="{uri}">
                <mc:AlternateContent>
                  <mc:Choice Requires="v">{choice}</mc:Choice>
                  <mc:Fallback>{fallback}</mc:Fallback>
                </mc:AlternateContent>
              </a:graphicData></a:graphic>
            </p:graphicFrame>"#,
            ns = ns(),
            uri = OLE_URI,
            choice = choice,
            fallback = fallback,
        );

        let out = run(&xml, &mut zip, &rels);
        let pics: Vec<_> = out
            .iter()
            .filter(|e| matches!(e, SlideElement::Picture(_)))
            .collect();
        assert_eq!(
            pics.len(),
            1,
            "canonical Choice(spid)/Fallback(pic) must yield exactly one preview picture, got {}",
            pics.len()
        );
        // Position must be the graphicFrame's (the inner pic xfrm is 0,0-relative).
        if let SlideElement::Picture(p) = pics[0] {
            assert_eq!((p.x, p.y), (1_000_000, 2_000_000));
            assert_eq!((p.width, p.height), (1_828_800, 914_400));
        }
    }

    /// A constructed case where BOTH Choice and Fallback carry a pic-bearing
    /// oleObj (not PowerPoint's real output, but a robustness guard): selecting
    /// the *first* pic-carrying oleObj must still emit exactly ONE picture, never
    /// a double-draw from the second.
    #[test]
    fn ole_object_both_branches_have_pic_emits_single_picture() {
        let mut rels = HashMap::new();
        rels.insert("rIdImg".to_string(), "../media/oleImage1.png".to_string());
        let mut zip = zip_with(&[("ppt/media/oleImage1.png", &tiny_png())]);

        let pic = |embed: &str| {
            format!(
                r#"<p:oleObj r:id="rIdOle" progId="Excel.Sheet.12"><p:embed/>
                 <p:pic>
                  <p:nvPicPr><p:cNvPr id="5" name="Object"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                  <p:blipFill><a:blip r:embed="{embed}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
                  <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                   <a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                 </p:pic>
                </p:oleObj>"#
            )
        };
        let xml = format!(
            r#"<p:graphicFrame {ns}>
              <p:xfrm><a:off x="1000000" y="2000000"/><a:ext cx="1828800" cy="914400"/></p:xfrm>
              <a:graphic><a:graphicData uri="{uri}">
                <mc:AlternateContent>
                  <mc:Choice Requires="v">{choice}</mc:Choice>
                  <mc:Fallback>{fallback}</mc:Fallback>
                </mc:AlternateContent>
              </a:graphicData></a:graphic>
            </p:graphicFrame>"#,
            ns = ns(),
            uri = OLE_URI,
            choice = pic("rIdImg"),
            fallback = pic("rIdImg"),
        );

        let out = run(&xml, &mut zip, &rels);
        let pics: Vec<_> = out
            .iter()
            .filter(|e| matches!(e, SlideElement::Picture(_)))
            .collect();
        assert_eq!(
            pics.len(),
            1,
            "two pic-carrying oleObjs must still yield exactly one preview picture, got {}",
            pics.len()
        );
    }

    /// A direct (un-wrapped) `<p:oleObj>` whose inner `<p:pic>` has NO xfrm must
    /// still emit a picture, positioned/sized by the graphicFrame xfrm.
    #[test]
    fn ole_object_without_pic_xfrm_uses_graphicframe_xfrm() {
        let mut rels = HashMap::new();
        rels.insert("rIdImg".to_string(), "../media/oleImage2.png".to_string());
        let mut zip = zip_with(&[("ppt/media/oleImage2.png", &tiny_png())]);

        let xml = format!(
            r#"<p:graphicFrame {ns}>
              <p:xfrm><a:off x="500000" y="600000"/><a:ext cx="2743200" cy="1371600"/></p:xfrm>
              <a:graphic><a:graphicData uri="{uri}">
                <p:oleObj r:id="rIdOle" progId="Excel.Sheet.12"><p:embed/>
                 <p:pic>
                  <p:nvPicPr><p:cNvPr id="6" name="Object"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
                  <p:blipFill><a:blip r:embed="rIdImg"/></p:blipFill>
                  <p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                 </p:pic>
                </p:oleObj>
              </a:graphicData></a:graphic>
            </p:graphicFrame>"#,
            ns = ns(),
            uri = OLE_URI,
        );

        let out = run(&xml, &mut zip, &rels);
        let SlideElement::Picture(p) = out
            .iter()
            .find(|e| matches!(e, SlideElement::Picture(_)))
            .expect("a picture must be emitted from a pic without its own xfrm")
        else {
            unreachable!()
        };
        assert_eq!((p.x, p.y), (500_000, 600_000));
        assert_eq!((p.width, p.height), (2_743_200, 1_371_600));
    }

    /// A `<p:oleObj>` with NO `<p:pic>` (icon-only / link form) emits nothing —
    /// preserving the prior silent-skip behaviour rather than drawing a blank.
    #[test]
    fn ole_object_without_pic_emits_nothing() {
        let rels = HashMap::new();
        let mut zip = zip_with(&[]);
        let xml = format!(
            r#"<p:graphicFrame {ns}>
              <p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm>
              <a:graphic><a:graphicData uri="{uri}">
                <p:oleObj r:id="rIdOle" progId="Equation.3" showAsIcon="1"><p:embed/></p:oleObj>
              </a:graphicData></a:graphic>
            </p:graphicFrame>"#,
            ns = ns(),
            uri = OLE_URI,
        );
        let out = run(&xml, &mut zip, &rels);
        assert!(
            out.is_empty(),
            "an oleObj with no preview pic must emit nothing, got {} element(s)",
            out.len()
        );
    }

    /// Issue #2176: a deck PowerPoint converted from binary .ppt writes a bare
    /// `<p:oleObj spid>` with no `<p:pic>` and no MCE Fallback. The preview is
    /// the `<v:imagedata o:relid>` of the VML shape whose `o:spid` matches,
    /// resolved through the VML part's own rels. Placement comes from the
    /// graphicFrame; imagedata crop becomes the source rectangle. The same
    /// structure works from a layout (any part with a vmlDrawing relationship).
    #[test]
    fn spid_only_ole_object_draws_vml_preview_from_slide_and_layout() {
        const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let vml = r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
            <v:shape id="Object_x0020_2" o:spid="_x0000_s1025" type="#_x0000_t75"><v:imagedata o:relid="rId2"/></v:shape>
            <v:shape id="Object_x0020_3" o:spid="_x0000_s1026" type="#_x0000_t75">
              <v:imagedata o:relid="rId1" cropleft="10%" o:title=""/></v:shape></xml>"##;
        let vml_rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rId1" Type="{R}/image" Target="../media/image1.png"/>
              <Relationship Id="rId2" Type="{R}/image" Target="../media/other.png"/></Relationships>"#
        );
        let part_rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rIdOle" Type="{R}/oleObject" Target="../embeddings/oleObject1.bin"/>
              <Relationship Id="rIdVml" Type="{R}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>"#
        );
        let png = tiny_png();
        let xml = format!(
            r#"<p:graphicFrame {ns}>
              <p:nvGraphicFramePr><p:cNvPr id="7" name="Object 3"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
              <p:xfrm><a:off x="4500000" y="500000"/><a:ext cx="2540000" cy="1524000"/></p:xfrm>
              <a:graphic><a:graphicData uri="{uri}">
                <p:oleObj spid="_x0000_s1026" name="Equation" r:id="rIdOle" progId="Equation.3"><p:embed/></p:oleObj>
              </a:graphicData></a:graphic>
            </p:graphicFrame>"#,
            ns = ns(),
            uri = OLE_URI,
        );
        for part in ["ppt/slides/slide1.xml", "ppt/slideLayouts/slideLayout1.xml"] {
            let (dir, file) = part.rsplit_once('/').unwrap();
            let rels_path = format!("{dir}/_rels/{file}.rels");
            let mut zip = zip_with(&[
                (rels_path.as_str(), part_rels.as_bytes()),
                ("ppt/drawings/vmlDrawing1.vml", vml.as_bytes()),
                (
                    "ppt/drawings/_rels/vmlDrawing1.vml.rels",
                    vml_rels.as_bytes(),
                ),
                ("ppt/media/image1.png", &png),
                ("ppt/media/other.png", &png),
            ]);
            let doc = roxmltree::Document::parse(&xml).unwrap();
            let mut out = Vec::new();
            parse_sp_tree_node(
                doc.root_element(),
                &LayoutPlaceholders::default(),
                part,
                &HashMap::new(),
                &HashMap::new(),
                &mut zip,
                &HashMap::new(),
                &mut out,
                false,
                None,
                DepthGuard::root(),
            );
            let [SlideElement::Picture(p)] = out.as_slice() else {
                panic!(
                    "{part}: expected exactly one preview picture, got {}",
                    out.len()
                );
            };
            assert_eq!(p.image_path, "ppt/media/image1.png", "{part}");
            assert_eq!(p.mime_type, "image/png");
            assert_eq!(p.id.as_deref(), Some("7"));
            assert_eq!(
                (p.x, p.y, p.width, p.height),
                (4_500_000, 500_000, 2_540_000, 1_524_000)
            );
            assert_eq!(
                (p.intrinsic_width_px, p.intrinsic_height_px),
                (Some(2), Some(2))
            );
            assert_eq!(p.src_rect.map(|r| r.l), Some(0.1));
        }

        // Without a vmlDrawing relationship the object still emits nothing.
        let mut zip = zip_with(&[(
            "ppt/slides/_rels/slide1.xml.rels",
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#,
        )]);
        assert!(run(&xml, &mut zip, &HashMap::new()).is_empty());
    }

    const RELS_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
    const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// A spid-only OLE graphicFrame (the #2176 shape) with the given cNvPr id.
    fn spid_frame(id: usize, spid: &str) -> String {
        format!(
            r#"<p:graphicFrame {ns}>
              <p:nvGraphicFramePr><p:cNvPr id="{id}" name="Object {id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
              <p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm>
              <a:graphic><a:graphicData uri="{uri}">
                <p:oleObj spid="{spid}" r:id="rIdOle" progId="Equation.3"><p:embed/></p:oleObj>
              </a:graphicData></a:graphic>
            </p:graphicFrame>"#,
            ns = ns(),
            uri = OLE_URI,
        )
    }

    /// Slide 1 with a vmlDrawing whose shapes `_x0000_s1025..` (count `shapes`)
    /// all use `rId1`, described by `vml_rel` in the VML part's rels.
    fn vml_zip(shapes: usize, vml_rel: &str) -> PptxZip {
        let mut vml = String::from(
            r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">"#,
        );
        for n in 0..shapes {
            vml.push_str(&format!(
                r#"<v:shape o:spid="_x0000_s{}"><v:imagedata o:relid="rId1"/></v:shape>"#,
                1025 + n
            ));
        }
        vml.push_str("</xml>");
        let slide_rels = format!(
            r#"<Relationships xmlns="{RELS_NS}"><Relationship Id="rIdVml" Type="{REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>"#
        );
        let vml_rels = format!(r#"<Relationships xmlns="{RELS_NS}">{vml_rel}</Relationships>"#);
        let png = tiny_png();
        zip_with(&[
            ("ppt/slides/_rels/slide1.xml.rels", slide_rels.as_bytes()),
            ("ppt/drawings/vmlDrawing1.vml", vml.as_bytes()),
            (
                "ppt/drawings/_rels/vmlDrawing1.vml.rels",
                vml_rels.as_bytes(),
            ),
            ("ppt/media/image1.png", &png),
        ])
    }

    fn index_builds() -> usize {
        VML_OLE_INDEX_BUILDS.with(|count| count.get())
    }

    /// Parse every child of one host document, as a slide's spTree walk does:
    /// all frames share the same host part XML.
    fn run_tree(frames: &str, zip: &mut PptxZip) -> Vec<SlideElement> {
        let xml = format!(r#"<p:spTree {ns}>{frames}</p:spTree>"#, ns = ns());
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let lph = LayoutPlaceholders::default();
        let mut out = Vec::new();
        for node in doc.root_element().children().filter(|n| n.is_element()) {
            parse_sp_tree_node(
                node,
                &lph,
                "ppt/slides/slide1.xml",
                &HashMap::new(),
                &HashMap::new(),
                zip,
                &HashMap::new(),
                &mut out,
                false,
                None,
                DepthGuard::root(),
            );
        }
        out
    }

    /// Review finding: the VML drawing of a part is read and parsed ONCE for
    /// any number of spid-only objects (no O(N²) re-reads that would also
    /// evade the distinct-bytes budget), and a failed lookup is cached too.
    #[test]
    fn vml_ole_preview_index_is_built_once_per_part() {
        const N: usize = 40;
        let mut zip = vml_zip(
            N,
            &format!(
                r#"<Relationship Id="rId1" Type="{REL}/image" Target="../media/image1.png"/>"#
            ),
        );
        let before = index_builds();
        let frames: String = (0..N)
            .map(|n| spid_frame(n + 2, &format!("_x0000_s{}", 1025 + n)))
            .collect();
        assert_eq!(
            run_tree(&frames, &mut zip).len(),
            N,
            "every object draws its preview"
        );
        assert_eq!(
            index_builds() - before,
            1,
            "one index build for {N} objects"
        );

        // A host without a vmlDrawing caches that fact in the host slot: no
        // index is built and its rels are not re-read per object.
        let mut zip = zip_with(&[(
            "ppt/slides/_rels/slide1.xml.rels",
            format!(r#"<Relationships xmlns="{RELS_NS}"/>"#).as_bytes(),
        )]);
        let before = index_builds();
        let frames: String = (0..N).map(|n| spid_frame(n + 2, "_x0000_s1025")).collect();
        assert!(run_tree(&frames, &mut zip).is_empty());
        assert_eq!(index_builds() - before, 0);
        assert!(matches!(
            &zip.ole_vml_previews.host,
            Some((host, None)) if host == "ppt/slides/slide1.xml"
        ));
    }

    /// Review finding: index memory must not amplify one long path per shape.
    /// A drawing of many shapes that all point at one long image path keeps a
    /// single path allocation, shared by every entry.
    #[test]
    fn vml_ole_preview_index_shares_one_path_allocation() {
        const SHAPES: usize = 5_000;
        let long_name = "x".repeat(8 * 1024);
        let target = format!("../media/{long_name}.png");
        let image_part = format!("ppt/media/{long_name}.png");
        let mut vml = String::from(
            r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">"#,
        );
        for n in 0..SHAPES {
            vml.push_str(&format!(
                r#"<v:shape o:spid="_x0000_s{}"><v:imagedata o:relid="rId1"/></v:shape>"#,
                1025 + n
            ));
        }
        vml.push_str("</xml>");
        let slide_rels = format!(
            r#"<Relationships xmlns="{RELS_NS}"><Relationship Id="rIdVml" Type="{REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>"#
        );
        let vml_rels = format!(
            r#"<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/image" Target="{target}"/></Relationships>"#
        );
        let png = tiny_png();
        let mut zip = zip_with(&[
            ("ppt/slides/_rels/slide1.xml.rels", slide_rels.as_bytes()),
            ("ppt/drawings/vmlDrawing1.vml", vml.as_bytes()),
            (
                "ppt/drawings/_rels/vmlDrawing1.vml.rels",
                vml_rels.as_bytes(),
            ),
            (image_part.as_str(), &png),
        ]);
        // The slide references three of the 5,000 shapes (one twice).
        let frames = [
            spid_frame(2, "_x0000_s1025"),
            spid_frame(3, "_x0000_s3000"),
            spid_frame(4, "_x0000_s6024"),
            spid_frame(5, "_x0000_s3000"),
        ]
        .concat();
        let out = run_tree(&frames, &mut zip);
        assert_eq!(out.len(), 4);
        for element in &out {
            let SlideElement::Picture(p) = element else {
                panic!("expected a preview picture")
            };
            assert_eq!(p.image_path, image_part);
        }
        let index = zip
            .ole_vml_previews
            .by_vml_part
            .get("ppt/drawings/vmlDrawing1.vml")
            .expect("index cached for the VML part");
        // Entries are linear in the VML shapes; the long path is one
        // allocation shared by all of them.
        assert_eq!(index.entries.len(), SHAPES);
        let first = &index.entries["_x0000_s1025"].0;
        assert!(index
            .entries
            .values()
            .all(|(path, _)| std::rc::Rc::ptr_eq(path, first)));
    }

    /// Review finding (round 3): resolved paths carried the VML part's
    /// directory, so many distinct relationships under a long directory
    /// amplified memory. A relationship survives only if it names an existing
    /// package entry, and paths are interned per entry, so retained path bytes
    /// are bounded by the package's own entry names.
    #[test]
    fn vml_ole_preview_index_drops_dangling_rels_under_long_directory() {
        const RELS: usize = 2_000;
        let dir = format!("ppt/{}", "d".repeat(8 * 1024));
        let vml_part = format!("{dir}/vmlDrawing1.vml");
        let mut vml = String::from(
            r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">"#,
        );
        let mut vml_rels = format!(r#"<Relationships xmlns="{RELS_NS}">"#);
        for n in 0..RELS {
            vml.push_str(&format!(
                r#"<v:shape o:spid="_x0000_s{}"><v:imagedata o:relid="rId{n}"/></v:shape>"#,
                1025 + n
            ));
            vml_rels.push_str(&format!(
                r#"<Relationship Id="rId{n}" Type="{REL}/image" Target="img{n}.png"/>"#
            ));
        }
        vml.push_str("</xml>");
        vml_rels.push_str("</Relationships>");
        let slide_rels = format!(
            r#"<Relationships xmlns="{RELS_NS}"><Relationship Id="rIdVml" Type="{REL}/vmlDrawing" Target="/{vml_part}"/></Relationships>"#
        );
        let vml_rels_part = format!("{dir}/_rels/vmlDrawing1.vml.rels");
        let present = format!("{dir}/img0.png");
        let png = tiny_png();
        let mut zip = zip_with(&[
            ("ppt/slides/_rels/slide1.xml.rels", slide_rels.as_bytes()),
            (vml_part.as_str(), vml.as_bytes()),
            (vml_rels_part.as_str(), vml_rels.as_bytes()),
            (present.as_str(), &png),
        ]);
        // Two referenced objects: rId0's image exists, rId1's does not.
        let frames = [spid_frame(2, "_x0000_s1025"), spid_frame(3, "_x0000_s1026")].concat();
        let out = run_tree(&frames, &mut zip);
        let [SlideElement::Picture(p)] = out.as_slice() else {
            panic!(
                "only the preview whose part exists is drawn, got {}",
                out.len()
            )
        };
        assert_eq!(p.image_path, present);

        let index = zip
            .ole_vml_previews
            .by_vml_part
            .get(vml_part.as_str())
            .unwrap();
        // Dangling relationships (no package entry) are dropped when the index
        // is built; only the one existing image survives, and no target or
        // per-relationship resolved path is retained.
        assert_eq!(index.entries.len(), 1);
        assert_eq!(&*index.entries["_x0000_s1025"].0, present);
    }

    /// Review finding (round 4): many host parts sharing one VML part must not
    /// each retain a copy of it, and an External relationship with a huge
    /// target must be dropped before anything is stored. 200 slides share one
    /// drawing whose only relationship is External with a 1 MiB target: the
    /// drawing is parsed once, nothing is drawn, and the shared index is empty.
    #[test]
    fn vml_ole_preview_hosts_share_one_filtered_index() {
        const HOSTS: usize = 200;
        let long_target = format!("https://example.invalid/{}", "t".repeat(1024 * 1024));
        let vml = r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape o:spid="_x0000_s1025"><v:imagedata o:relid="rId1"/></v:shape></xml>"#;
        let vml_rels = format!(
            r#"<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/image" Target="{long_target}" TargetMode="External"/></Relationships>"#
        );
        let host_rels = format!(
            r#"<Relationships xmlns="{RELS_NS}"><Relationship Id="rIdVml" Type="{REL}/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>"#
        );
        let host_rels_paths: Vec<String> = (1..=HOSTS)
            .map(|n| format!("ppt/slides/_rels/slide{n}.xml.rels"))
            .collect();
        let mut parts: Vec<(&str, &[u8])> = host_rels_paths
            .iter()
            .map(|path| (path.as_str(), host_rels.as_bytes()))
            .collect();
        parts.push(("ppt/drawings/vmlDrawing1.vml", vml.as_bytes()));
        parts.push((
            "ppt/drawings/_rels/vmlDrawing1.vml.rels",
            vml_rels.as_bytes(),
        ));
        let mut zip = zip_with(&parts);
        let frame = spid_frame(2, "_x0000_s1025");
        let doc = roxmltree::Document::parse(&frame).unwrap();
        let before = index_builds();
        for n in 1..=HOSTS {
            let mut out = Vec::new();
            parse_sp_tree_node(
                doc.root_element(),
                &LayoutPlaceholders::default(),
                &format!("ppt/slides/slide{n}.xml"),
                &HashMap::new(),
                &HashMap::new(),
                &mut zip,
                &HashMap::new(),
                &mut out,
                false,
                None,
                DepthGuard::root(),
            );
            assert!(out.is_empty(), "an External preview is never drawn");
        }
        assert_eq!(index_builds() - before, 1, "one parse for {HOSTS} hosts");
        assert_eq!(zip.ole_vml_previews.by_vml_part.len(), 1);
        assert!(
            zip.ole_vml_previews.by_vml_part["ppt/drawings/vmlDrawing1.vml"]
                .entries
                .is_empty()
        );
    }

    /// Parse one spid-only frame as a shape of host part `host`.
    fn run_host(host: &str, spid: &str, zip: &mut PptxZip) -> Vec<SlideElement> {
        let frame = spid_frame(2, spid);
        let doc = roxmltree::Document::parse(&frame).unwrap();
        let mut out = Vec::new();
        parse_sp_tree_node(
            doc.root_element(),
            &LayoutPlaceholders::default(),
            host,
            &HashMap::new(),
            &HashMap::new(),
            zip,
            &HashMap::new(),
            &mut out,
            false,
            None,
            DepthGuard::root(),
        );
        out
    }

    /// Review finding (round 5): the cache is keyed by ZIP entry identity, not
    /// by the spelling of the resolved name. Hosts whose rels name the same
    /// VML part with case-variant spellings (equivalent under Part 2
    /// §6.2.2.3) share one index and one parse.
    #[test]
    fn vml_ole_preview_case_variant_vml_aliases_build_one_index() {
        let vml = r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape o:spid="_x0000_s1025"><v:imagedata o:relid="rId1"/></v:shape></xml>"#;
        let vml_rels = format!(
            r#"<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/image" Target="../media/image1.png"/></Relationships>"#
        );
        let host_rels = |target: &str| {
            format!(
                r#"<Relationships xmlns="{RELS_NS}"><Relationship Id="rIdVml" Type="{REL}/vmlDrawing" Target="{target}"/></Relationships>"#
            )
        };
        let spellings = [
            "../drawings/vmlDrawing1.vml",
            "../drawings/VMLDRAWING1.vml",
            "../Drawings/vmldrawing1.VML",
        ];
        let rels: Vec<String> = spellings.iter().map(|t| host_rels(t)).collect();
        let rels_paths: Vec<String> = (1..=spellings.len())
            .map(|n| format!("ppt/slides/_rels/slide{n}.xml.rels"))
            .collect();
        let png = tiny_png();
        let mut parts: Vec<(&str, &[u8])> = rels_paths
            .iter()
            .zip(&rels)
            .map(|(path, xml)| (path.as_str(), xml.as_bytes()))
            .collect();
        parts.push(("ppt/drawings/vmlDrawing1.vml", vml.as_bytes()));
        parts.push((
            "ppt/drawings/_rels/vmlDrawing1.vml.rels",
            vml_rels.as_bytes(),
        ));
        parts.push(("ppt/media/image1.png", &png));
        let mut zip = zip_with(&parts);
        let before = index_builds();
        for n in 1..=spellings.len() {
            let out = run_host(
                &format!("ppt/slides/slide{n}.xml"),
                "_x0000_s1025",
                &mut zip,
            );
            assert_eq!(out.len(), 1, "slide{n} draws its preview");
        }
        assert_eq!(index_builds() - before, 1, "one parse for all spellings");
        assert_eq!(zip.ole_vml_previews.by_vml_part.len(), 1);
        assert!(zip
            .ole_vml_previews
            .by_vml_part
            .contains_key("ppt/drawings/vmlDrawing1.vml"));
    }

    /// Review finding (round 5): image entry names are interned once per
    /// operation by entry identity, so many VML parts that reference the same
    /// image under a long directory (with differing spellings) keep one path
    /// allocation for it, not one per VML index.
    #[test]
    fn vml_ole_preview_many_vml_parts_share_one_image_allocation() {
        const VMLS: usize = 50;
        let dir = format!("ppt/{}", "m".repeat(4 * 1024));
        let image = format!("{dir}/image1.png");
        let png = tiny_png();
        let mut owned: Vec<(String, String)> = Vec::new();
        for n in 1..=VMLS {
            // Alternate the spelling of the shared image target.
            let target = if n % 2 == 0 {
                format!("/{image}")
            } else {
                format!("/{}", image.to_ascii_uppercase())
            };
            owned.push((
                format!("ppt/slides/_rels/slide{n}.xml.rels"),
                format!(
                    r#"<Relationships xmlns="{RELS_NS}"><Relationship Id="rIdVml" Type="{REL}/vmlDrawing" Target="../drawings/vmlDrawing{n}.vml"/></Relationships>"#
                ),
            ));
            owned.push((
                format!("ppt/drawings/vmlDrawing{n}.vml"),
                r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape o:spid="_x0000_s1025"><v:imagedata o:relid="rId1"/></v:shape></xml>"#.to_string(),
            ));
            owned.push((
                format!("ppt/drawings/_rels/vmlDrawing{n}.vml.rels"),
                format!(
                    r#"<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{REL}/image" Target="{target}"/></Relationships>"#
                ),
            ));
        }
        let mut parts: Vec<(&str, &[u8])> = owned
            .iter()
            .map(|(path, xml)| (path.as_str(), xml.as_bytes()))
            .collect();
        parts.push((image.as_str(), &png));
        let mut zip = zip_with(&parts);
        for n in 1..=VMLS {
            let out = run_host(
                &format!("ppt/slides/slide{n}.xml"),
                "_x0000_s1025",
                &mut zip,
            );
            let [SlideElement::Picture(p)] = out.as_slice() else {
                panic!("slide{n}: expected one preview")
            };
            assert_eq!(p.image_path, image, "the stored entry name is used");
        }
        let cache = &zip.ole_vml_previews;
        assert_eq!(cache.by_vml_part.len(), VMLS);
        let first = cache.by_vml_part.values().next().unwrap().entries["_x0000_s1025"]
            .0
            .clone();
        assert!(cache
            .by_vml_part
            .values()
            .all(|index| std::rc::Rc::ptr_eq(&index.entries["_x0000_s1025"].0, &first)));
        // One interned name per VML entry plus one for the shared image.
        assert_eq!(cache.entries.len(), VMLS + 1);
    }

    /// Review finding: the VML rels keep TargetMode and Type. An External
    /// relationship whose Target looks like `../media/image1.png` must not
    /// resolve to that unrelated package image, and a non-image relationship
    /// never names a preview. Both relationship namespaces' image types work.
    #[test]
    fn vml_ole_preview_requires_internal_image_relationship() {
        let draws = |vml_rel: String| {
            let mut zip = vml_zip(1, &vml_rel);
            !run(&spid_frame(2, "_x0000_s1025"), &mut zip, &HashMap::new()).is_empty()
        };
        assert!(draws(format!(
            r#"<Relationship Id="rId1" Type="{REL}/image" Target="../media/image1.png"/>"#
        )));
        assert!(draws(
            r#"<Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/image" Target="../media/image1.png"/>"#
                .to_string()
        ));
        assert!(!draws(format!(
            r#"<Relationship Id="rId1" Type="{REL}/image" Target="../media/image1.png" TargetMode="External"/>"#
        )));
        assert!(!draws(format!(
            r#"<Relationship Id="rId1" Type="{REL}/oleObject" Target="../media/image1.png"/>"#
        )));
    }
}
