//! Relationship lookups of the XLSX parser.

use ooxml_common::depth::parse_guarded;
pub(crate) use ooxml_common::rels::{
    parse_raw_targets as parse_rels_map, resolve_part_lookup_key as resolve_zip_path,
};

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
