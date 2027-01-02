//! Preview pictures of embedded OLE objects, DrawingML and VML.

use crate::drawing::{parse_xdr_col, parse_xdr_row, xlsx_understands_ns};
use crate::types::*;
use crate::{parse_rels_map, read_zip_string, resolve_zip_path};
use ooxml_common::blip::mime_from_ext;
use ooxml_common::depth::parse_guarded;
use ooxml_common::ns::{attr_ns, relationships};
use ooxml_common::retained_package::FormatPackage;
use ooxml_common::units::EMU_PER_PX_96DPI;
use std::collections::HashMap;

fn vml_xdr_index(value: i64) -> u32 {
    i32::try_from(value)
        .ok()
        .filter(|value| *value >= 0)
        .map(|value| value as u32)
        .unwrap_or(0)
}

/// The two-cell `<from>`/`<to>` marker rect of an OLE-object anchor, in the same
/// units the renderer's `ImageAnchor` uses (col/row indices + EMU offsets).
struct AnchorRect {
    from_col: u32,
    from_col_off: i64,
    from_row: u32,
    from_row_off: i64,
    to_col: u32,
    to_col_off: i64,
    to_row: u32,
    to_row_off: i64,
}

/// Parse a `<objectPr><anchor>` (or drawing-style) two-cell marker: `<from>`/
/// `<to>` each carrying `col`/`colOff`/`row`/`rowOff` (CT_Marker, EMU offsets),
/// matched by local name so namespace prefixes don't matter.
fn parse_two_cell_marker(anchor: &roxmltree::Node) -> AnchorRect {
    let (mut from_col, mut from_col_off, mut from_row, mut from_row_off) = (0u32, 0i64, 0u32, 0i64);
    let (mut to_col, mut to_col_off, mut to_row, mut to_row_off) = (0u32, 0i64, 0u32, 0i64);
    for marker in anchor.children().filter(|n| n.is_element()) {
        let is_from = match marker.tag_name().name() {
            "from" => true,
            "to" => false,
            _ => continue,
        };
        let (mut col, mut col_off, mut row, mut row_off) = (0u32, 0i64, 0u32, 0i64);
        for c in marker.children() {
            match (c.tag_name().name(), c.text()) {
                ("col", Some(t)) => col = parse_xdr_col(t),
                ("colOff", Some(t)) => col_off = t.trim().parse().unwrap_or(0),
                ("row", Some(t)) => row = parse_xdr_row(t),
                ("rowOff", Some(t)) => row_off = t.trim().parse().unwrap_or(0),
                _ => {}
            }
        }
        if is_from {
            (from_col, from_col_off, from_row, from_row_off) = (col, col_off, row, row_off);
        } else {
            (to_col, to_col_off, to_row, to_row_off) = (col, col_off, row, row_off);
        }
    }
    AnchorRect {
        from_col,
        from_col_off,
        from_row,
        from_row_off,
        to_col,
        to_col_off,
        to_row,
        to_row_off,
    }
}

/// Parse a legacy VML `<x:ClientData><x:Anchor>` into the two-cell rect. The
/// element's text is an 8-value CSV (`[MS-OI29500] 2.1.639 / VML §14.2`):
/// `LeftCol, LeftOffsetPx, TopRow, TopOffsetPx, RightCol, RightOffsetPx,
/// BottomRow, BottomOffsetPx`. Columns/rows are 0-based cell indices; the four
/// offsets are **pixels** and are converted to EMU via [`EMU_PER_PX_96DPI`].
/// The multiplication saturates instead of wrapping/panicking so a
/// pathologically large offset in a malformed or hostile CSV clamps to
/// `i64::MAX` rather than overflowing.
/// Returns `None` when the CSV is malformed (< 8 numeric fields).
fn parse_vml_client_anchor(client_data: &roxmltree::Node) -> Option<AnchorRect> {
    let anchor = client_data
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "Anchor")?;
    let text = anchor.text()?;
    let vals: Vec<i64> = text
        .split(',')
        .filter_map(|s| s.trim().parse::<i64>().ok())
        .collect();
    if vals.len() < 8 {
        return None;
    }
    Some(AnchorRect {
        from_col: vml_xdr_index(vals[0]),
        from_col_off: vals[1].saturating_mul(EMU_PER_PX_96DPI),
        from_row: vml_xdr_index(vals[2]),
        from_row_off: vals[3].saturating_mul(EMU_PER_PX_96DPI),
        to_col: vml_xdr_index(vals[4]),
        to_col_off: vals[5].saturating_mul(EMU_PER_PX_96DPI),
        to_row: vml_xdr_index(vals[6]),
        to_row_off: vals[7].saturating_mul(EMU_PER_PX_96DPI),
    })
}

/// Locate the OLE preview part inside a parsed legacy VML drawing, keyed by
/// `oleObject@shapeId`. Excel connects the worksheet's `<oleObject shapeId="N">`
/// to a VML `<v:shape id="_x0000_s{N}">`; that shape's `<v:imagedata>` carries
/// the preview image rId (`o:relid`, or `r:id`) which resolves through the *VML
/// part's own* rels (`xl/drawings/_rels/vmlDrawingK.vml.rels`), NOT the sheet
/// rels. Returns the resolved image zip path + the shape's `<x:ClientData>`
/// (for the `<x:Anchor>` fallback) when the preview resolves to an image part.
///
/// Comment (note) shapes in the same VML are `type="#_x0000_t202"` /
/// `ObjectType="Note"` and carry no `<v:imagedata>`; they never match a
/// `shapeId` used by `<oleObject>` and are additionally filtered by the
/// imagedata requirement, so a comments-only VML yields nothing here.
fn vml_ole_preview<'a>(
    vml_doc: &'a roxmltree::Document<'a>,
    vml_rels: &HashMap<String, String>,
    vml_path: &str,
    shape_id: &str,
    archive: &mut crate::XlsxZip,
) -> Option<(String, roxmltree::Node<'a, 'a>)> {
    let target_id = format!("_x0000_s{shape_id}");
    let shape = vml_doc.descendants().find(|n| {
        n.is_element()
            && n.tag_name().name() == "shape"
            && n.attribute("id") == Some(&target_id[..])
    })?;
    let imagedata = shape
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "imagedata")?;
    // VML `<v:imagedata>` names the preview via `o:relid` (Excel's usual form)
    // or `r:id`; both resolve through the VML part's own rels. The trailing
    // bare-`id` fallback is XLSX's historical behaviour and is kept as-is.
    let rid =
        ooxml_common::vml::imagedata_rel_id(imagedata).or_else(|| imagedata.attribute("id"))?;
    let target = vml_rels.get(rid)?;
    let media_path = resolve_zip_path(vml_path, target);
    archive.index_for_name(&media_path)?;
    // Preview parts are metafiles/bitmaps (EMF/WMF/PNG…); require an image MIME
    // so a mis-typed rels target can never feed non-image bytes to the renderer.
    if !mime_from_ext(&media_path).starts_with("image/") {
        return None;
    }
    let client_data = shape
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "ClientData")?;
    Some((media_path, client_data))
}

/// Resolve the sheet's legacy VML drawing part (`<legacyDrawing r:id>`,
/// §18.3.1.55 → the sheet rels `vmlDrawing` relationship), read it, and return
/// its XML + its own rels map. Read once per sheet and only when there is at
/// least one `<oleObject>` to place (so a comments-only sheet pays no extra zip
/// read). `None` when there is no legacyDrawing, the part is missing, or it
/// fails to parse. Whether the VML part carries a `<?xml?>` declaration varies
/// by producer; either way it is well-formed XML, so roxmltree parses it as-is
/// (the declaration-less case is verified against real Excel output — see the
/// `roxmltree_parses_declarationless_vml` test); no preprocessing is needed.
fn load_legacy_vml_drawing(
    doc: &roxmltree::Document,
    sheet_rels: &HashMap<String, String>,
    sheet_path: &str,
    archive: &mut crate::XlsxZip,
) -> Option<(String, HashMap<String, String>, String)> {
    let legacy = doc
        .descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "legacyDrawing")?;
    let rid = attr_ns(
        &legacy,
        relationships::TRANSITIONAL,
        relationships::STRICT,
        "id",
    )?;
    let target = sheet_rels.get(rid)?;
    let vml_path = resolve_zip_path(sheet_path, target); // e.g. xl/drawings/vmlDrawing1.vml
    let vml_xml = read_zip_string(archive, &vml_path).ok()?;
    // Directory + file split for the VML part's own rels.
    let (vml_part, vml_file) = vml_path.rsplit_once('/')?;
    let vml_rels_path = format!("{vml_part}/_rels/{vml_file}.rels");
    let vml_rels = read_zip_string(archive, &vml_rels_path)
        .ok()
        .map(|xml| parse_rels_map(&xml))
        .unwrap_or_default();
    Some((vml_xml, vml_rels, vml_path))
}

/// Parse worksheet `<oleObjects>` (the collection element, ECMA-376
/// §18.3.1.60) into preview `ImageAnchor`s. An embedded OLE object we can't run
/// still needs a visible on-sheet representation.
///
/// **Where the preview image lives.** Real Excel output stores the on-sheet
/// preview (typically an EMF metafile) in a legacy VML drawing, NOT in
/// `objectPr@r:id`. Each `<oleObject shapeId="N">` is connected to a VML
/// `<v:shape id="_x0000_s{N}"><v:imagedata o:relid>` in the sheet's
/// `vmlDrawingK.vml` (reached via `<legacyDrawing r:id>` §18.3.1.55), whose rId
/// resolves through the *VML part's* own rels — exactly like Word's
/// `<w:object><v:shape><v:imagedata>` path (see docx `parse_object_ole_image`).
/// The parts differ (Word's OLE VML lives inline in the document; Excel's lives
/// in a standalone vmlDrawing keyed by shapeId), so the code is not shared; only
/// the CSS-dimension/VML grammar is conceptually common.
///
/// **Preview-source priority.** For each object:
///   1. If `objectPr@r:id` (§18.3.1.56) resolves to a genuine **image** part,
///      use it. The spec text says this relationship targets the *object data*
///      part, and real Excel does point it at a `.bin`, but a spec-faithful
///      producer *could* emit an image here, so we honour that first and gate it
///      by an `image/*` MIME check (a `.bin` ⇒ `application/octet-stream` is
///      rejected, never fed to the renderer).
///   2. Otherwise fall back to the **vmlDrawing** preview keyed by
///      `oleObject@shapeId` (the real-Excel path).
///
/// An object that resolves neither is skipped (icon-only / data-only /
/// link-only), matching the prior silent-skip.
///
/// **Anchor priority.** When present, the `<objectPr><anchor>` two-cell markers
/// (EMU, exact) win. Otherwise the VML `<x:ClientData><x:Anchor>` 8-value
/// pixel CSV is converted to a two-cell rect. An object with neither is skipped.
///
/// `<oleObject>` is commonly wrapped in `mc:AlternateContent`; we skip any
/// oleObject nested in an `mc:Fallback` so each object contributes exactly one
/// anchor (no double-draw).
///
/// The vmlDrawing is loaded once per sheet and only when at least one
/// `<oleObject>` exists (a comments-only sheet — whose VML holds only
/// `type="#_x0000_t202"` / `ObjectType="Note"` shapes — pays no extra zip read).
pub(crate) fn parse_ole_object_anchors(
    sheet_xml: &str,
    sheet_rels: &HashMap<String, String>,
    sheet_path: &str,
    archive: &mut crate::XlsxZip,
) -> Vec<ImageAnchor> {
    let Ok(doc) = parse_guarded(sheet_xml) else {
        return Vec::new();
    };

    // Collect the ECMA-376 Part 3 §9.3-selected oleObjects up front so we can
    // decide whether to read the vmlDrawing at all.
    let ole_objects: Vec<roxmltree::Node> = doc
        .descendants()
        .filter(|n| n.is_element() && n.tag_name().name() == "oleObject")
        .filter(|n| ole_object_in_selected_mce_branch(*n))
        .collect();
    if ole_objects.is_empty() {
        return Vec::new();
    }

    // Lazily load the sheet's legacy VML drawing (once) — only reached because
    // there is at least one oleObject to place. `vml` owns the XML string; the
    // parsed document borrows from it, so both live to the end of the function.
    let vml = load_legacy_vml_drawing(&doc, sheet_rels, sheet_path, archive);
    let vml_parsed = vml
        .as_ref()
        .and_then(|(xml, rels, dir)| parse_guarded(xml).ok().map(|d| (d, rels, dir)));

    let mut anchors: Vec<ImageAnchor> = Vec::new();
    for ole in ole_objects {
        // (1) Spec-faithful producer path: an image-typed `objectPr@r:id`.
        let object_pr = ole
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "objectPr");
        let object_pr_preview = object_pr.and_then(|pr| {
            let rid = attr_ns(
                &pr,
                relationships::TRANSITIONAL,
                relationships::STRICT,
                "id",
            )?;
            let target = sheet_rels.get(rid)?;
            let media_path = resolve_zip_path(sheet_path, target);
            archive.index_for_name(&media_path)?;
            // §18.3.1.56: this relationship nominally targets the object *data*
            // part. Only genuine image parts enter the picture pipeline; a
            // non-image target (`.bin` ⇒ application/octet-stream) is rejected.
            if !mime_from_ext(&media_path).starts_with("image/") {
                return None;
            }
            Some(media_path)
        });

        // (2) Real-Excel path: the vmlDrawing preview keyed by `shapeId`.
        let shape_id = ole.attribute("shapeId");
        let vml_preview = match (&object_pr_preview, shape_id, &vml_parsed) {
            // objectPr already resolved an image — no need to touch the VML.
            (Some(_), _, _) => None,
            (None, Some(sid), Some((vml_doc, vml_rels, vml_part))) => {
                vml_ole_preview(vml_doc, vml_rels, vml_part, sid, archive)
            }
            _ => None,
        };

        let image_path = match (&object_pr_preview, &vml_preview) {
            (Some(p), _) => p.clone(),
            (None, Some((p, _))) => p.clone(),
            (None, None) => continue,
        };
        let mime_type = mime_from_ext(&image_path).to_string();

        // Anchor: `<objectPr><anchor>` (EMU) wins; else the VML `<x:Anchor>`
        // pixel CSV. Skip when neither places the object.
        let rect = object_pr
            .and_then(|pr| {
                pr.children()
                    .find(|n| n.is_element() && n.tag_name().name() == "anchor")
            })
            .map(|a| parse_two_cell_marker(&a))
            .or_else(|| {
                vml_preview
                    .as_ref()
                    .and_then(|(_, client_data)| parse_vml_client_anchor(client_data))
            });
        let Some(rect) = rect else {
            continue;
        };

        anchors.push(ImageAnchor {
            z_order: ole.range().start as u64,
            from_col: rect.from_col,
            from_col_off: rect.from_col_off,
            from_row: rect.from_row,
            from_row_off: rect.from_row_off,
            to_col: rect.to_col,
            to_col_off: rect.to_col_off,
            to_row: rect.to_row,
            to_row_off: rect.to_row_off,
            // OLE previews always place via the two-cell rect. This "twoCell" is
            // a convenience default in the ST_EditAs value space (§20.5.3.3), not
            // a faithful conversion of the anchor's own moveWithCells/
            // sizeWithCells booleans (CT_ObjectAnchor); those live in a different
            // value space and are not mapped here.
            edit_as: Some("twoCell".to_string()),
            // A CT_ObjectAnchor marker, not an xdr anchor element: untagged.
            anchor_tag: None,
            anchor_ext_cx: None,
            anchor_ext_cy: None,
            turned_box: false,
            native_ext_cx: 0,
            native_ext_cy: 0,
            rotation: None,
            flip_h: None,
            flip_v: None,
            image_path,
            mime_type,
            svg_image_path: None,
            src_rect: None,
            // OLE object previews carry no blip effects.
            alpha: None,
            duotone: None,
            blip_effects: Vec::new(),
        });
    }
    anchors
}

/// True when `ole` (an `<oleObject>`) is not wrapped in `<mc:AlternateContent>`,
/// or lies inside the Choice/Fallback branch that ECMA-376 Part 3 §9.3 selects.
/// Replaces the old blanket "skip anything under a Fallback" rule so an
/// un-understood Choice correctly yields the Fallback's oleObject (issue #787).
fn ole_object_in_selected_mce_branch(ole: roxmltree::Node) -> bool {
    let Some(ac) = ole
        .ancestors()
        .find(|a| a.is_element() && a.tag_name().name() == "AlternateContent")
    else {
        return true; // bare oleObject, not under MCE
    };
    let branch = ole
        .ancestors()
        .find(|a| a.is_element() && matches!(a.tag_name().name(), "Choice" | "Fallback"));
    match (
        ooxml_common::mce::select_alternate_content(ac, &xlsx_understands_ns),
        branch,
    ) {
        (Some(sel), Some(b)) => sel == b,
        _ => false,
    }
}

/// Load a sheet's OLE-object preview images (the `<oleObjects>` collection,
/// §18.3.1.60) as `ImageAnchor`s,
/// wiring the worksheet XML + its rels. Sibling of `load_sheet_images`; the
/// caller appends the result to `ws.images` so previews draw through the same
/// pipeline as ordinary pictures.
pub(crate) fn load_sheet_ole_images(
    archive: &mut crate::XlsxZip,
    sheet_path: &str, // e.g. "worksheets/sheet1.xml"
    sheet_xml: &str,
) -> Vec<ImageAnchor> {
    let Some((sheet_dir, sheet_file)) = sheet_path.rsplit_once('/') else {
        return Vec::new();
    };
    let sheet_rels_path = format!("xl/{}/_rels/{}.rels", sheet_dir, sheet_file);
    let sheet_rels = read_zip_string(archive, &sheet_rels_path)
        .ok()
        .map(|xml| parse_rels_map(&xml))
        .unwrap_or_default();
    if sheet_rels.is_empty() {
        return Vec::new();
    }
    let source_part = format!("xl/{sheet_path}");
    parse_ole_object_anchors(sheet_xml, &sheet_rels, &source_part, archive)
}

#[cfg(test)]
mod ole_object_tests {
    use super::*;
    use std::io::{Cursor, Write};

    // A minimal EMF-signature blob is unnecessary here — `parse_ole_object_anchors`
    // only needs the media part to EXIST in the archive (index_for_name), the
    // renderer decodes lazily. Any bytes suffice.
    fn archive_with(parts: &[(&str, &[u8])]) -> crate::XlsxZip {
        use zip::write::SimpleFileOptions;
        let mut buf = Vec::new();
        {
            let mut zw = zip::ZipWriter::new(Cursor::new(&mut buf));
            let o = SimpleFileOptions::default();
            for (path, bytes) in parts {
                zw.start_file(*path, o).unwrap();
                zw.write_all(bytes).unwrap();
            }
            zw.finish().unwrap();
        }
        crate::XlsxZip::new(Cursor::new(buf)).unwrap()
    }

    const OLE_NS: &str = concat!(
        r#"xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" "#,
        r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
        r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
        // x14 (spreadsheet 2009/9) is the namespace Excel binds on the real
        // `<mc:Choice Requires="x14">` around an OLE object; unk is a namespace
        // no parser understands. Declaring both lets `select_alternate_content`
        // resolve the Requires prefixes to URIs.
        r#"xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" "#,
        r#"xmlns:unk="http://example.com/an/extension/we/do/not/understand""#,
    );

    /// A `<mc:AlternateContent>` OLE wrapper whose Choice (behind `requires`) and
    /// Fallback each carry an `<oleObject>` with a resolvable image `objectPr`
    /// preview — `rIdChoice` → choice.emf, `rIdFallback` → fallback.emf. Returns
    /// the emitted anchors so a test can assert WHICH branch was selected.
    fn ole_alt_content_anchors(requires: &str) -> Vec<ImageAnchor> {
        let object = |rid_prev: &str| {
            format!(
                r#"<oleObject progId="Excel.Sheet.12" shapeId="1025" r:id="rIdData">
                     <objectPr defaultSize="0" r:id="{rid_prev}">
                       <anchor moveWithCells="1">
                         <from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></from>
                         <to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>0</xdr:rowOff></to>
                       </anchor>
                     </objectPr>
                   </oleObject>"#
            )
        };
        let sheet_xml = format!(
            r#"<worksheet {ns}><sheetData/>
              <oleObjects>
                <mc:AlternateContent>
                  <mc:Choice Requires="{requires}">{choice}</mc:Choice>
                  <mc:Fallback>{fallback}</mc:Fallback>
                </mc:AlternateContent>
              </oleObjects>
            </worksheet>"#,
            ns = OLE_NS,
            requires = requires,
            choice = object("rIdChoice"),
            fallback = object("rIdFallback"),
        );
        let mut rels = HashMap::new();
        rels.insert("rIdChoice".to_string(), "../media/choice.emf".to_string());
        rels.insert(
            "rIdFallback".to_string(),
            "../media/fallback.emf".to_string(),
        );
        let mut archive = archive_with(&[
            ("xl/media/choice.emf", b"emf-c"),
            ("xl/media/fallback.emf", b"emf-f"),
        ]);
        parse_ole_object_anchors(&sheet_xml, &rels, "xl/worksheets/sheet1.xml", &mut archive)
    }

    /// ECMA-376 Part 3 §9.3(1) — an `<oleObject>` Choice whose `Requires` names a
    /// namespace the parser does NOT understand must not be selected, even though
    /// its `objectPr` preview resolves; the `<mc:Fallback>`'s (equally drawable)
    /// oleObject is selected instead. The old collector always took the
    /// non-Fallback twin, silently dropping a renderable Fallback.
    #[test]
    fn ole_unhandled_choice_selects_fallback_preview() {
        let anchors = ole_alt_content_anchors("unk");
        assert_eq!(anchors.len(), 1, "exactly one preview anchor");
        assert_eq!(
            anchors[0].image_path, "xl/media/fallback.emf",
            "un-understood Choice must yield the Fallback preview, not the Choice's"
        );
    }

    /// §9.3(1) — the `x14` namespace IS understood by the xlsx parser (it drives
    /// slicers and the OLE `objectPr` preview), so a real
    /// `<mc:Choice Requires="x14">` is selected and the Fallback dropped. Guards
    /// against a regression on Excel's canonical OLE output.
    #[test]
    fn ole_understood_x14_choice_selected_over_fallback() {
        let anchors = ole_alt_content_anchors("x14");
        assert_eq!(anchors.len(), 1, "exactly one preview anchor");
        assert_eq!(
            anchors[0].image_path, "xl/media/choice.emf",
            "understood x14 Choice must be selected, Fallback dropped"
        );
    }

    /// A worksheet `<oleObjects>` wrapped in `mc:AlternateContent` where the
    /// Choice carries `<oleObject><objectPr r:id><anchor><from>/<to>>` and the
    /// Fallback carries a bare `<oleObject>` (no objectPr). Exactly ONE preview
    /// ImageAnchor must be emitted — the Choice's — never a second from Fallback.
    #[test]
    fn ole_object_emits_single_preview_anchor_from_choice() {
        let sheet_xml = format!(
            r#"<worksheet {ns}><sheetData/>
              <oleObjects>
                <mc:AlternateContent>
                  <mc:Choice Requires="x14">
                    <oleObject progId="Excel.Sheet.12" shapeId="1025" r:id="rIdData">
                      <objectPr defaultSize="0" r:id="rIdPrev">
                        <anchor moveWithCells="1">
                          <from><xdr:col>1</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>20</xdr:rowOff></from>
                          <to><xdr:col>4</xdr:col><xdr:colOff>30</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>40</xdr:rowOff></to>
                        </anchor>
                      </objectPr>
                    </oleObject>
                  </mc:Choice>
                  <mc:Fallback>
                    <oleObject progId="Excel.Sheet.12" shapeId="1025" r:id="rIdData"/>
                  </mc:Fallback>
                </mc:AlternateContent>
              </oleObjects>
            </worksheet>"#,
            ns = OLE_NS,
        );
        let mut rels = HashMap::new();
        rels.insert("rIdPrev".to_string(), "../media/image1.emf".to_string());
        let mut archive = archive_with(&[("xl/media/image1.emf", b"emfbytes")]);

        let anchors =
            parse_ole_object_anchors(&sheet_xml, &rels, "xl/worksheets/sheet1.xml", &mut archive);
        assert_eq!(
            anchors.len(),
            1,
            "Choice+Fallback must yield exactly one preview anchor, got {}",
            anchors.len()
        );
        let a = &anchors[0];
        assert_eq!(a.image_path, "xl/media/image1.emf");
        assert_eq!(a.mime_type, "image/emf");
        assert_eq!((a.from_col, a.from_row), (1, 2));
        assert_eq!((a.from_col_off, a.from_row_off), (10, 20));
        assert_eq!((a.to_col, a.to_row), (4, 7));
        assert_eq!((a.to_col_off, a.to_row_off), (30, 40));
    }

    /// A bare `<oleObjects>` (not wrapped in AlternateContent) with a single
    /// `<oleObject>` whose `objectPr@r:id` resolves is emitted directly.
    #[test]
    fn unwrapped_ole_object_emits_anchor() {
        let sheet_xml = format!(
            r#"<worksheet {ns}><sheetData/>
              <oleObjects>
                <oleObject progId="Equation.3" shapeId="2" r:id="rIdData">
                  <objectPr r:id="rIdPrev">
                    <anchor>
                      <from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></from>
                      <to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></to>
                    </anchor>
                  </objectPr>
                </oleObject>
              </oleObjects>
            </worksheet>"#,
            ns = OLE_NS,
        );
        let mut rels = HashMap::new();
        rels.insert("rIdPrev".to_string(), "../media/image2.wmf".to_string());
        let mut archive = archive_with(&[("xl/media/image2.wmf", b"wmf")]);

        let anchors =
            parse_ole_object_anchors(&sheet_xml, &rels, "xl/worksheets/sheet1.xml", &mut archive);
        assert_eq!(anchors.len(), 1);
        assert_eq!(anchors[0].image_path, "xl/media/image2.wmf");
        assert_eq!(anchors[0].mime_type, "image/wmf");
    }

    /// An `<oleObject>` whose `<objectPr>` is absent, or whose `r:id` doesn't
    /// resolve, is skipped (no zero-sized / path-less anchor).
    #[test]
    fn ole_object_without_objectpr_or_resolvable_rid_is_skipped() {
        let sheet_xml = format!(
            r#"<worksheet {ns}><sheetData/>
              <oleObjects>
                <oleObject shapeId="3" r:id="rIdData"/>
                <oleObject shapeId="4" r:id="rIdData2">
                  <objectPr r:id="rIdMissing">
                    <anchor><from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></from>
                    <to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></to></anchor>
                  </objectPr>
                </oleObject>
              </oleObjects>
            </worksheet>"#,
            ns = OLE_NS,
        );
        let rels = HashMap::new(); // rIdMissing not present
        let mut archive = archive_with(&[]);
        let anchors =
            parse_ole_object_anchors(&sheet_xml, &rels, "xl/worksheets/sheet1.xml", &mut archive);
        assert!(anchors.is_empty(), "no resolvable preview ⇒ no anchor");
    }

    /// Defensive guard (§18.3.1.56): when `objectPr@r:id` resolves to the object
    /// *data* part (a `.bin` ⇒ `application/octet-stream`) rather than an image,
    /// it must be skipped so object data never enters the picture pipeline.
    #[test]
    fn ole_object_pointing_at_bin_data_part_is_skipped() {
        let sheet_xml = format!(
            r#"<worksheet {ns}><sheetData/>
              <oleObjects>
                <oleObject progId="Excel.Sheet.12" shapeId="5" r:id="rIdData">
                  <objectPr r:id="rIdBin">
                    <anchor>
                      <from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></from>
                      <to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></to>
                    </anchor>
                  </objectPr>
                </oleObject>
              </oleObjects>
            </worksheet>"#,
            ns = OLE_NS,
        );
        let mut rels = HashMap::new();
        // objectPr@r:id points at the embedded object data (.bin), which is what
        // the ECMA-376 §18.3.1.56 text actually says this relationship targets.
        rels.insert(
            "rIdBin".to_string(),
            "../embeddings/oleObject1.bin".to_string(),
        );
        let mut archive = archive_with(&[("xl/embeddings/oleObject1.bin", b"\x00\x01datablob")]);

        let anchors =
            parse_ole_object_anchors(&sheet_xml, &rels, "xl/worksheets/sheet1.xml", &mut archive);
        assert!(
            anchors.is_empty(),
            "a .bin (non-image) objectPr target must be skipped, got {} anchor(s)",
            anchors.len()
        );
    }

    // ─── vmlDrawing preview path (real Excel output) ────────────────────────

    /// A standalone legacy VML drawing part, root `<xml>` (no `<?xml?>`
    /// declaration — exactly how Excel writes it). `shapes` is the raw inner
    /// markup for the `<v:shape>`s under the root.
    fn vml_part(shapes: &str) -> String {
        format!(
            concat!(
                r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" "#,
                r#"xmlns:o="urn:schemas-microsoft-com:office:office" "#,
                r#"xmlns:x="urn:schemas-microsoft-com:office:excel" "#,
                r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{}</xml>"#
            ),
            shapes
        )
    }

    fn rels_part(pairs: &[(&str, &str)]) -> String {
        let mut s = String::from(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        );
        for (id, target) in pairs {
            s.push_str(&format!(
                r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{target}"/>"#
            ));
        }
        s.push_str("</Relationships>");
        s
    }

    /// Canonical Excel structure: `<oleObject shapeId>` (no image-typed
    /// objectPr) + `<legacyDrawing r:id>` → vmlDrawing part → VML rels → EMF.
    /// The `<v:imagedata o:relid>` preview must surface as one ImageAnchor.
    #[test]
    fn vml_drawing_preview_keyed_by_shape_id_emits_anchor() {
        let sheet_xml = format!(
            r#"<worksheet {ns}><sheetData/>
              <oleObjects>
                <oleObject progId="Package" shapeId="1025" r:id="rIdData">
                  <objectPr defaultSize="0" r:id="rIdData"/>
                </oleObject>
              </oleObjects>
              <legacyDrawing r:id="rIdVml"/>
            </worksheet>"#,
            ns = OLE_NS,
        );
        // Sheet rels: the objectPr@r:id points at object DATA (.bin, rejected),
        // the legacyDrawing points at the vmlDrawing part.
        let mut sheet_rels = HashMap::new();
        sheet_rels.insert(
            "rIdData".to_string(),
            "../embeddings/oleObject1.bin".to_string(),
        );
        sheet_rels.insert(
            "rIdVml".to_string(),
            "../drawings/vmlDrawing1.vml".to_string(),
        );

        let vml = vml_part(
            r##"<v:shape id="_x0000_s1025" type="#_x0000_t75" style='width:96pt;height:48pt'>
                 <v:imagedata o:relid="rIdImg" o:title=""/>
                 <x:ClientData ObjectType="Pict">
                   <x:Anchor>1, 5, 2, 6, 4, 7, 7, 8</x:Anchor>
                 </x:ClientData>
               </v:shape>"##,
        );
        let vml_rels = rels_part(&[("rIdImg", "../media/image1.emf")]);
        let mut archive = archive_with(&[
            ("xl/embeddings/oleObject1.bin", b"\x00datablob"),
            ("xl/drawings/vmlDrawing1.vml", vml.as_bytes()),
            (
                "xl/drawings/_rels/vmlDrawing1.vml.rels",
                vml_rels.as_bytes(),
            ),
            ("xl/media/image1.emf", b"emfbytes"),
        ]);

        let anchors = parse_ole_object_anchors(
            &sheet_xml,
            &sheet_rels,
            "xl/worksheets/sheet1.xml",
            &mut archive,
        );
        assert_eq!(anchors.len(), 1, "one vmlDrawing preview anchor expected");
        let a = &anchors[0];
        assert_eq!(a.image_path, "xl/media/image1.emf");
        assert_eq!(a.mime_type, "image/emf");
        // x:Anchor CSV: L=1,LOff=5,T=2,TOff=6,R=4,ROff=7,B=7,BOff=8 (px→EMU ×9525)
        assert_eq!((a.from_col, a.from_row), (1, 2));
        assert_eq!(
            (a.from_col_off, a.from_row_off),
            (5 * 9525, 6 * 9525),
            "x:Anchor px offsets convert to EMU via ×9525"
        );
        assert_eq!((a.to_col, a.to_row), (4, 7));
        assert_eq!((a.to_col_off, a.to_row_off), (7 * 9525, 8 * 9525));
    }

    /// A pathologically large `<x:Anchor>` pixel offset (e.g. a malformed or
    /// hostile CSV) must saturate the px→EMU conversion rather than panic
    /// (debug overflow check) or silently wrap (release build).
    #[test]
    fn vml_client_anchor_px_to_emu_saturates_on_overflow() {
        let xml = format!(
            r#"<x:ClientData xmlns:x="urn:schemas-microsoft-com:office:excel" ObjectType="Pict">
                 <x:Anchor>0, {big}, 0, 0, 1, 0, 1, 0</x:Anchor>
               </x:ClientData>"#,
            big = i64::MAX
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let anchor = parse_vml_client_anchor(&doc.root_element())
            .expect("8 numeric fields must parse even when one overflows on conversion");
        assert_eq!(
            anchor.from_col_off,
            i64::MAX,
            "saturating_mul must clamp to i64::MAX instead of panicking or wrapping"
        );
        // The other (well-behaved) offsets are unaffected.
        assert_eq!(anchor.to_col_off, 0);
    }

    #[test]
    fn drawing_marker_indices_preserve_conforming_off_grid_xsd_int_values() {
        assert_eq!(parse_xdr_col("16384"), 16_384);
        assert_eq!(parse_xdr_row("1048576"), 1_048_576);
        assert_eq!(parse_xdr_col(&i32::MAX.to_string()), i32::MAX as u32);
        assert_eq!(parse_xdr_row("-1"), 0);
        assert_eq!(parse_xdr_col("2147483648"), 0);
    }

    #[test]
    fn vml_anchor_preserves_conforming_off_grid_indices_without_wrapping() {
        let xml = r#"<x:ClientData xmlns:x="urn:schemas-microsoft-com:office:excel" ObjectType="Pict">
          <x:Anchor>16384, 0, 1048576, 0, 20000, 0, 2000000, 0</x:Anchor>
        </x:ClientData>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let anchor = parse_vml_client_anchor(&doc.root_element()).unwrap();
        assert_eq!((anchor.from_col, anchor.from_row), (16_384, 1_048_576));
        assert_eq!((anchor.to_col, anchor.to_row), (20_000, 2_000_000));
    }

    /// The `<objectPr><anchor>` two-cell markers (EMU, exact) win over the VML
    /// `<x:Anchor>` pixel CSV when both are present, but the preview IMAGE still
    /// comes from the vmlDrawing (objectPr@r:id is object data).
    #[test]
    fn objectpr_anchor_wins_over_vml_anchor() {
        let sheet_xml = format!(
            r#"<worksheet {ns}><sheetData/>
              <oleObjects>
                <oleObject shapeId="1026" r:id="rIdData">
                  <objectPr r:id="rIdData">
                    <anchor>
                      <from><xdr:col>3</xdr:col><xdr:colOff>111</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>222</xdr:rowOff></from>
                      <to><xdr:col>8</xdr:col><xdr:colOff>333</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>444</xdr:rowOff></to>
                    </anchor>
                  </objectPr>
                </oleObject>
              </oleObjects>
              <legacyDrawing r:id="rIdVml"/>
            </worksheet>"#,
            ns = OLE_NS,
        );
        let mut sheet_rels = HashMap::new();
        sheet_rels.insert(
            "rIdData".to_string(),
            "../embeddings/oleObject1.bin".to_string(),
        );
        sheet_rels.insert(
            "rIdVml".to_string(),
            "../drawings/vmlDrawing1.vml".to_string(),
        );
        let vml = vml_part(
            r##"<v:shape id="_x0000_s1026" type="#_x0000_t75">
                 <v:imagedata o:relid="rIdImg"/>
                 <x:ClientData ObjectType="Pict"><x:Anchor>0, 0, 0, 0, 1, 0, 1, 0</x:Anchor></x:ClientData>
               </v:shape>"##,
        );
        let vml_rels = rels_part(&[("rIdImg", "../media/image1.wmf")]);
        let mut archive = archive_with(&[
            ("xl/embeddings/oleObject1.bin", b"data"),
            ("xl/drawings/vmlDrawing1.vml", vml.as_bytes()),
            (
                "xl/drawings/_rels/vmlDrawing1.vml.rels",
                vml_rels.as_bytes(),
            ),
            ("xl/media/image1.wmf", b"wmf"),
        ]);
        let anchors = parse_ole_object_anchors(
            &sheet_xml,
            &sheet_rels,
            "xl/worksheets/sheet1.xml",
            &mut archive,
        );
        assert_eq!(anchors.len(), 1);
        let a = &anchors[0];
        assert_eq!(a.image_path, "xl/media/image1.wmf");
        // objectPr EMU anchor wins — NOT the VML pixel CSV.
        assert_eq!(
            (a.from_col, a.from_col_off, a.from_row, a.from_row_off),
            (3, 111, 3, 222)
        );
        assert_eq!(
            (a.to_col, a.to_col_off, a.to_row, a.to_row_off),
            (8, 333, 9, 444)
        );
    }

    /// A comments-only vmlDrawing (`type="#_x0000_t202"` / `ObjectType="Note"`,
    /// no `<v:imagedata>`) whose shapeId never matches an oleObject must emit
    /// nothing. Guards against the note VML being mistaken for a preview.
    #[test]
    fn comment_only_vml_emits_nothing() {
        let sheet_xml = format!(
            r#"<worksheet {ns}><sheetData/>
              <oleObjects>
                <oleObject shapeId="1025" r:id="rIdData">
                  <objectPr r:id="rIdData"/>
                </oleObject>
              </oleObjects>
              <legacyDrawing r:id="rIdVml"/>
            </worksheet>"#,
            ns = OLE_NS,
        );
        let mut sheet_rels = HashMap::new();
        sheet_rels.insert(
            "rIdData".to_string(),
            "../embeddings/oleObject1.bin".to_string(),
        );
        sheet_rels.insert(
            "rIdVml".to_string(),
            "../drawings/vmlDrawing1.vml".to_string(),
        );
        // A Note shape with a DIFFERENT shapeId (6146) and no imagedata.
        let vml = vml_part(
            r##"<v:shape id="_x0000_s6146" type="#_x0000_t202" style='visibility:hidden'>
                 <v:textbox><div></div></v:textbox>
                 <x:ClientData ObjectType="Note"><x:Anchor>11, 15, 4, 7, 22, 11, 7, 15</x:Anchor></x:ClientData>
               </v:shape>"##,
        );
        let mut archive = archive_with(&[
            ("xl/embeddings/oleObject1.bin", b"data"),
            ("xl/drawings/vmlDrawing1.vml", vml.as_bytes()),
        ]);
        let anchors = parse_ole_object_anchors(
            &sheet_xml,
            &sheet_rels,
            "xl/worksheets/sheet1.xml",
            &mut archive,
        );
        assert!(
            anchors.is_empty(),
            "note VML must not be picked up as an OLE preview, got {}",
            anchors.len()
        );
    }

    /// shapeId mismatch, missing imagedata, and a missing VML rels part each
    /// skip cleanly (no anchor, no panic).
    #[test]
    fn vml_preview_skips_on_mismatch_or_missing_rels() {
        // Case A: shapeId in the sheet (999) does not match the VML shape (1025).
        let sheet = |sid: &str| {
            format!(
                r#"<worksheet {ns}><sheetData/>
                  <oleObjects><oleObject shapeId="{sid}" r:id="rIdData"><objectPr r:id="rIdData"/></oleObject></oleObjects>
                  <legacyDrawing r:id="rIdVml"/>
                </worksheet>"#,
                ns = OLE_NS,
                sid = sid,
            )
        };
        let mut sheet_rels = HashMap::new();
        sheet_rels.insert(
            "rIdData".to_string(),
            "../embeddings/oleObject1.bin".to_string(),
        );
        sheet_rels.insert(
            "rIdVml".to_string(),
            "../drawings/vmlDrawing1.vml".to_string(),
        );
        let vml_ok = vml_part(
            r##"<v:shape id="_x0000_s1025" type="#_x0000_t75"><v:imagedata o:relid="rIdImg"/>
                 <x:ClientData ObjectType="Pict"><x:Anchor>0,0,0,0,1,0,1,0</x:Anchor></x:ClientData></v:shape>"##,
        );
        let vml_rels = rels_part(&[("rIdImg", "../media/image1.emf")]);

        // A: mismatch → nothing.
        let mut arch_a = archive_with(&[
            ("xl/embeddings/oleObject1.bin", b"d"),
            ("xl/drawings/vmlDrawing1.vml", vml_ok.as_bytes()),
            (
                "xl/drawings/_rels/vmlDrawing1.vml.rels",
                vml_rels.as_bytes(),
            ),
            ("xl/media/image1.emf", b"emf"),
        ]);
        assert!(
            parse_ole_object_anchors(
                &sheet("999"),
                &sheet_rels,
                "xl/worksheets/sheet1.xml",
                &mut arch_a
            )
            .is_empty(),
            "shapeId mismatch ⇒ no anchor"
        );

        // B: matching shape but NO imagedata → nothing.
        let vml_no_img = vml_part(
            r##"<v:shape id="_x0000_s1025" type="#_x0000_t75"><x:ClientData ObjectType="Pict"><x:Anchor>0,0,0,0,1,0,1,0</x:Anchor></x:ClientData></v:shape>"##,
        );
        let mut arch_b = archive_with(&[
            ("xl/embeddings/oleObject1.bin", b"d"),
            ("xl/drawings/vmlDrawing1.vml", vml_no_img.as_bytes()),
            (
                "xl/drawings/_rels/vmlDrawing1.vml.rels",
                vml_rels.as_bytes(),
            ),
            ("xl/media/image1.emf", b"emf"),
        ]);
        assert!(
            parse_ole_object_anchors(
                &sheet("1025"),
                &sheet_rels,
                "xl/worksheets/sheet1.xml",
                &mut arch_b
            )
            .is_empty(),
            "no imagedata ⇒ no anchor"
        );

        // C: imagedata present but the VML rels part is absent → relid unresolved.
        let mut arch_c = archive_with(&[
            ("xl/embeddings/oleObject1.bin", b"d"),
            ("xl/drawings/vmlDrawing1.vml", vml_ok.as_bytes()),
            ("xl/media/image1.emf", b"emf"),
        ]);
        assert!(
            parse_ole_object_anchors(
                &sheet("1025"),
                &sheet_rels,
                "xl/worksheets/sheet1.xml",
                &mut arch_c
            )
            .is_empty(),
            "missing vmlDrawing rels ⇒ relid unresolved ⇒ no anchor"
        );
    }

    /// Declaration-less VML (root `<xml>`, no `<?xml?>`), as some producers
    /// write it, must parse with roxmltree without any preprocessing. This is
    /// the invariant `load_legacy_vml_drawing` relies on.
    #[test]
    fn roxmltree_parses_declarationless_vml() {
        let vml = vml_part(
            r##"<v:shape id="_x0000_s1025" type="#_x0000_t75"><v:imagedata o:relid="rIdImg"/></v:shape>"##,
        );
        assert!(
            !vml.starts_with("<?xml"),
            "fixture must have no XML declaration"
        );
        let doc = roxmltree::Document::parse(&vml).expect("declaration-less VML must parse");
        assert_eq!(doc.root_element().tag_name().name(), "xml");
    }
}
