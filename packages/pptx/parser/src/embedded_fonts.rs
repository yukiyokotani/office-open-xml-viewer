//! Embedded font references of the presentation part.

use crate::limits::pptx_internal_limits;
use crate::package::{read_zip_str, PptxZip};
use crate::rels::{attr_r, resolve_path};
use crate::types::*;
use ooxml_common::content_types::PackageContentTypes;
use ooxml_common::ns::is_p_ns;
use ooxml_common::rels::{parse_rels as parse_opc_rels, TargetMode};
use ooxml_common::resource::HardResourceLimitKind;
use ooxml_common::retained_package::FormatPackage;
use ooxml_common::xml_node::attr;

const FONT_RELATIONSHIP_TYPES: &[&str] = &[
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/font",
];
const PPTX_FONT_CONTENT_TYPES: &[&str] = &["application/x-font-ttf", "application/x-fontdata"];

/// Project `p:embeddedFontLst` into compact, extraction-safe references.
///
/// ECMA-376 Part 1 §19.2.1.9-.10 associates a `p:font@typeface` (whose schema
/// type is DrawingML `a:CT_TextFont`) with up to
/// four style slots whose `r:id` resolves through presentation relationships.
/// Part 1 §15.2.13 permits raw sfnt (`application/x-font-ttf`) and EOT
/// (`application/x-fontdata`) Font parts. External, wrong-type, missing and
/// unsupported relationships are ignored so malformed optional font metadata
/// never prevents the presentation itself from opening.
pub(crate) fn parse_embedded_font_refs(
    pres_root: roxmltree::Node<'_, '_>,
    rels_xml: &str,
    zip: &mut PptxZip,
) -> Vec<PptxEmbeddedFontRef> {
    let Some(list) = pres_root.children().find(|node| {
        node.is_element()
            && node.tag_name().name() == "embeddedFontLst"
            && is_p_ns(node.tag_name().namespace())
    }) else {
        return Vec::new();
    };
    let relationships = parse_opc_rels(rels_xml);
    let content_types_node_limit = u32::try_from(
        HardResourceLimitKind::XmlDomComplexity.limit(pptx_internal_limits().xml_dom_complexity),
    )
    .unwrap_or(u32::MAX);
    let content_types = read_zip_str(zip, "[Content_Types].xml")
        .ok()
        .and_then(|xml| PackageContentTypes::parse_with_node_limit(&xml, content_types_node_limit))
        .unwrap_or_default();

    let mut refs = Vec::new();
    for entry in list.children().filter(|node| {
        node.is_element()
            && node.tag_name().name() == "embeddedFont"
            && is_p_ns(node.tag_name().namespace())
    }) {
        let Some(font_name) = entry
            .children()
            .find(|node| {
                node.is_element()
                    && node.tag_name().name() == "font"
                    && is_p_ns(node.tag_name().namespace())
            })
            .and_then(|font| attr(&font, "typeface"))
            .filter(|name| !name.trim().is_empty())
        else {
            continue;
        };

        for (element_name, style) in [
            ("regular", EmbeddedFontStyle::Regular),
            ("bold", EmbeddedFontStyle::Bold),
            ("italic", EmbeddedFontStyle::Italic),
            ("boldItalic", EmbeddedFontStyle::BoldItalic),
        ] {
            let Some(relationship_id) = entry
                .children()
                .find(|node| {
                    node.is_element()
                        && node.tag_name().name() == element_name
                        && is_p_ns(node.tag_name().namespace())
                })
                .and_then(|slot| attr_r(&slot, "id"))
            else {
                continue;
            };
            let Some(relationship) = relationships.get(&relationship_id) else {
                continue;
            };
            if relationship.mode == TargetMode::External
                || !relationship
                    .relationship_type
                    .as_deref()
                    .is_some_and(|rel_type| FONT_RELATIONSHIP_TYPES.contains(&rel_type))
            {
                continue;
            }
            let part_path = resolve_path("ppt/presentation.xml", &relationship.target);
            let Some(content_type) = content_types.for_part(&part_path) else {
                continue;
            };
            if !PPTX_FONT_CONTENT_TYPES.contains(&content_type)
                || zip.index_for_name(&part_path).is_none()
            {
                continue;
            }
            refs.push(PptxEmbeddedFontRef {
                font_name: font_name.clone(),
                style,
                part_path,
                content_type: content_type.to_owned(),
            });
        }
    }
    refs
}
