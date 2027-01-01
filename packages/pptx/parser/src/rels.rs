//! Relationship lookups of the PPTX parser, under its own XML node ceiling.

use crate::package::parse_preflighted_pptx_xml;
use ooxml_common::ns::is_r_ns;
use ooxml_common::xml_node::attr;
use std::collections::HashMap;

/// Attribute in the r: (relationships) namespace — e.g. r:id, r:embed. Accepts
/// both the Transitional and Strict (ISO/IEC 29500) relationships URIs.
pub(crate) fn attr_r(node: &roxmltree::Node<'_, '_>, local: &str) -> Option<String> {
    node.attributes()
        .find(|a| a.name() == local && is_r_ns(a.namespace()))
        .map(|a| a.value().to_owned())
}

// ===========================
//  Relationships helpers
// ===========================

/// id → raw target used by the PPTX parser's existing relationship consumers.
/// The XML has already passed the typed lexical preflight at package read time;
/// parse it through the PPTX-local node ceiling rather than the unbounded shared
/// compatibility helper.
pub(crate) fn parse_rels(xml: &str) -> HashMap<String, String> {
    let Ok(doc) = parse_preflighted_pptx_xml(xml) else {
        return HashMap::new();
    };
    ooxml_common::rels::parse_rels_document(&doc)
        .into_iter()
        .map(|(id, relationship)| (id, relationship.target))
        .collect()
}

/// Find the Target of the first relationship whose Type ends with `type_suffix`.
// Relationship Type is matched by suffix (`ends_with`), so the Strict purl.oclc.org
// prefix still matches — do not change this to an exact-match comparison, or
// Strict documents will silently stop resolving.
pub(crate) fn find_rel_target_by_type(rels_xml: &str, type_suffix: &str) -> Option<String> {
    let doc = parse_preflighted_pptx_xml(rels_xml).ok()?;
    for rel in doc.root_element().children().filter(|n| n.is_element()) {
        if let Some(rel_type) = attr(&rel, "Type") {
            if rel_type.ends_with(type_suffix) {
                return attr(&rel, "Target");
            }
        }
    }
    None
}

/// Resolve an internal package part by one of the exact relationship Type URIs.
/// ECMA-376 Part 2 §9.3: omitted TargetMode is Internal; External targets do not
/// identify parts in the package.
pub(crate) fn find_internal_rel_target_by_types(
    rels_xml: &str,
    relationship_types: &[&str],
) -> Option<String> {
    let doc = parse_preflighted_pptx_xml(rels_xml).ok()?;
    ooxml_common::rels::find_internal_rel_target_by_types(&doc, relationship_types)
}

/// Resolve an internal relationship target against its source part.
///
/// ECMA-376 Part 2 §6.4.1 applies RFC 3986 resolution before validating and
/// normalizing the result as an OPC part name. An invalid target becomes the
/// empty lookup key, so callers follow their existing missing-part path.
pub(crate) fn resolve_path(source_part: &str, target: &str) -> String {
    ooxml_common::rels::resolve_part_name(source_part, target).unwrap_or_default()
}
