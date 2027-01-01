//! Relationship lookups of the XLSX parser.

use ooxml_common::depth::parse_guarded;
use std::collections::HashMap;

/// Parse a .rels file into rId → Target map.
/// id → target map for a `.rels` part. Thin adapter over
/// [`ooxml_common::rels::parse_rels`] that flattens each `RelTarget` to its raw
/// target string (both Internal part names and External hyperlink URLs are kept
/// verbatim; part-name resolution happens later via [`resolve_zip_path`]),
/// preserving this parser's `HashMap<rId, Target>` shape.
pub(crate) fn parse_rels_map(xml: &str) -> HashMap<String, String> {
    ooxml_common::rels::parse_rels(xml)
        .into_iter()
        .map(|(id, rel)| (id, rel.target))
        .collect()
}

/// Internal package-part target of the first relationship whose type ends in
/// `type_suffix`. Unlike hyperlink-oriented callers, workbook-owned resources
/// such as the theme must never treat an external URI as a ZIP part name.
pub(crate) fn find_internal_rel_target_by_type(
    rels_xml: &str,
    type_suffix: &str,
) -> Option<String> {
    let doc = parse_guarded(rels_xml).ok()?;
    for rel in doc.root_element().children().filter(|n| n.is_element()) {
        if rel
            .attribute("Type")
            .is_some_and(|rel_type| rel_type.ends_with(type_suffix))
            && !rel
                .attribute("TargetMode")
                .is_some_and(|mode| mode.eq_ignore_ascii_case("External"))
        {
            return rel.attribute("Target").map(str::to_owned);
        }
    }
    None
}

/// Resolve an internal relationship target against its source part.
///
/// ECMA-376 Part 2 §6.4.1 applies RFC 3986 resolution before validating and
/// normalizing the result as an OPC part name. An invalid target becomes the
/// empty lookup key, so callers follow their existing missing-part path.
pub(crate) fn resolve_zip_path(source_part: &str, target: &str) -> String {
    ooxml_common::rels::resolve_part_name(source_part, target).unwrap_or_default()
}

#[cfg(test)]
mod resolve_zip_path_tests {
    use super::resolve_zip_path;

    /// A relative Target resolves against the base directory, honoring `..`.
    #[test]
    fn relative_target_resolves_against_base() {
        assert_eq!(
            resolve_zip_path("xl/worksheets/sheet1.xml", "../drawings/drawing1.xml"),
            "xl/drawings/drawing1.xml"
        );
        assert_eq!(
            resolve_zip_path("xl/drawings/drawing1.xml", "../media/image1.png"),
            "xl/media/image1.png"
        );
    }

    /// An absolute Target (leading "/", as openpyxl writes for drawings) is
    /// package-root-relative and ignores the base directory.
    #[test]
    fn absolute_target_ignores_base() {
        assert_eq!(
            resolve_zip_path("xl/worksheets/sheet1.xml", "/xl/drawings/drawing1.xml"),
            "xl/drawings/drawing1.xml"
        );
        assert_eq!(
            resolve_zip_path("xl/drawings/drawing1.xml", "/xl/charts/chart1.xml"),
            "xl/charts/chart1.xml"
        );
    }

    #[test]
    fn opc_forms_and_external_mode_are_preserved() {
        assert_eq!(
            resolve_zip_path("xl/worksheets/sheet1.xml", "./drawing.xml"),
            "xl/worksheets/drawing.xml"
        );
        assert_eq!(
            resolve_zip_path("xl/worksheets/sheet1.xml", "../media/%69mage.png"),
            "xl/media/image.png"
        );
        assert_eq!(
            resolve_zip_path("xl/worksheets/sheet1.xml", "../media/%ZZ.png"),
            ""
        );
        let external = ooxml_common::rels::RelTarget {
            target: "https://example.invalid/image.png".to_owned(),
            relationship_type: None,
            mode: ooxml_common::rels::TargetMode::External,
        };
        assert_eq!(external.resolve_part("xl/worksheets/sheet1.xml"), None);
    }
}
