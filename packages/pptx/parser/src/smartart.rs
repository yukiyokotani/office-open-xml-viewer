//! SmartArt: pairs a diagram data part with its cached drawing part.

use crate::package::{parse_preflighted_pptx_xml, read_zip_str, PptxZip};
use crate::rels::resolve_path;
use ooxml_common::xml_node::attr;
use std::collections::HashMap;

/// Pair each SmartArt diagramData part with its prebaked diagramDrawing part and
/// load the drawing XML from the zip. Returns `dm_rid → drawing_xml_content`,
/// keyed by the diagramData relationship Id (i.e. the value of the slide's
/// `<dgm:relIds r:dm>` — §21.4.2.22), which is what the shape walker looks up.
///
/// **Canonical path (ECMA-376 §21.4.2.22 + MS-ODRAWXML `dsp:dataModelExt`).**
/// The link from a data model to its cached drawing is explicit, not positional:
///
/// 1. `<dgm:relIds r:dm="rId2">` on the slide points at the data part (e.g.
///    `../diagrams/data1.xml`) via the containing part's rels.
/// 2. The data part carries `<dsp:dataModelExt relId="rId6" .../>` in its
///    `<a:extLst>`; `relId` names the diagramDrawing relationship.
/// 3. That relationship (`rId6 → ../diagrams/drawing1.xml`) is resolved in the
///    same rels file — Office authors the 2007 `diagramDrawing` relationship on
///    the referencing part, not the data part (real PowerPoint output has no
///    `ppt/diagrams/_rels/dataN.xml.rels`).
///
/// So a data part's `dataModelExt relId` is the authority for which drawing part
/// belongs to it, even if the file-number suffixes disagree.
///
/// **Fallback.** For a malformed/older file whose data part lacks a
/// `dataModelExt` (or whose `relId` doesn't resolve), fall back to matching the
/// file-number suffix (`data1.xml ↔ drawing1.xml`). This is a heuristic kept
/// only for compatibility; the spec-driven relId path above is primary.
pub(crate) fn build_smartart_drawings(
    rels_xml: &str,
    source_part: &str,
    zip: &mut PptxZip,
) -> HashMap<String, String> {
    let mut result: HashMap<String, String> = HashMap::new();
    let doc = match parse_preflighted_pptx_xml(rels_xml) {
        Ok(d) => d,
        Err(_) => return result,
    };
    // Index every relationship as rId → (type-suffix-relevant target). We need
    // both the diagramData rels (to key the result and load the data part) and a
    // rId → target lookup for the drawing relId the data part names.
    let mut rid_target: HashMap<String, String> = HashMap::new();
    let mut data_rels: Vec<(String, String)> = Vec::new();
    let mut drawing_targets: Vec<String> = Vec::new();
    for rel in doc.root_element().children().filter(|n| n.is_element()) {
        let rel_type = attr(&rel, "Type").unwrap_or_default();
        let (Some(rid), Some(target)) = (attr(&rel, "Id"), attr(&rel, "Target")) else {
            continue;
        };
        rid_target.insert(rid.clone(), target.clone());
        if rel_type.ends_with("/diagramData") {
            data_rels.push((rid, target));
        } else if rel_type.ends_with("/diagramDrawing") {
            drawing_targets.push(target);
        }
    }

    for (dm_rid, data_target) in data_rels {
        // 1) Canonical: read the data part's dataModelExt relId, resolve it in
        //    this same rels map.
        let drawing_target = smartart_drawing_relid(&data_target, source_part, zip)
            .and_then(|drawing_rid| rid_target.get(&drawing_rid).cloned())
            // 2) Fallback: file-number-suffix match (heuristic, compat only).
            .or_else(|| {
                trailing_num(&data_target).and_then(|num| {
                    drawing_targets
                        .iter()
                        .find(|t| trailing_num(t) == Some(num))
                        .cloned()
                })
            });
        if let Some(dt) = drawing_target {
            let drawing_path = resolve_path(source_part, &dt);
            if let Ok(xml) = read_zip_str(zip, &drawing_path) {
                result.insert(dm_rid, xml);
            }
        }
    }
    result
}

/// Read a SmartArt data part and return the `relId` its `<dsp:dataModelExt>`
/// names for the cached drawing part (MS-ODRAWXML; the `dsp` namespace is
/// `.../office/drawing/2008/diagram`). Returns `None` when the data part can't
/// be read or carries no `dataModelExt@relId`.
fn smartart_drawing_relid(
    data_target: &str,
    source_part: &str,
    zip: &mut PptxZip,
) -> Option<String> {
    let data_path = resolve_path(source_part, data_target);
    let xml = read_zip_str(zip, &data_path).ok()?;
    let doc = parse_preflighted_pptx_xml(&xml).ok()?;
    doc.descendants()
        .find(|n| n.is_element() && n.tag_name().name() == "dataModelExt")
        .and_then(|n| n.attribute("relId"))
        .map(str::to_owned)
}

/// Trailing decimal suffix of a part's file stem (`.../drawing12.xml` → 12).
/// Used only by the compatibility fallback in [`build_smartart_drawings`].
fn trailing_num(target: &str) -> Option<u32> {
    let file = target.rsplit('/').next().unwrap_or("");
    let stem = file.split('.').next().unwrap_or("");
    let digits: String = stem
        .chars()
        .rev()
        .take_while(|c| c.is_ascii_digit())
        .collect();
    digits.chars().rev().collect::<String>().parse().ok()
}
