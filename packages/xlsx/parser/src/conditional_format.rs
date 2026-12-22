//! Links between standard conditional-format rules and their x14 extension.

use ooxml_common::ns::is_x_ns;

pub(crate) const X14_CF_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
pub(crate) const XM_CF_NS: &str = "http://schemas.microsoft.com/office/excel/2006/main";

pub(crate) fn cf_ns_element(node: roxmltree::Node<'_, '_>, ns: &str, name: &str) -> bool {
    node.is_element() && node.tag_name().namespace() == Some(ns) && node.tag_name().name() == name
}

/// MS-XLSX 2.6.27: no-priority dataBar extensions link by GUID; a priority
/// rule is standalone and its id is ignored. A malformed/duplicate GUID never
/// selects arbitrary extension decoration (bounded fail-closed library policy).
pub(crate) fn cf_guid(text: &str) -> Option<String> {
    let text = text.trim();
    let bytes = text.as_bytes();
    if bytes.len() != 38 || bytes[0] != b'{' || bytes[37] != b'}' {
        return None;
    }
    for (i, &ch) in bytes[1..37].iter().enumerate() {
        if [8, 13, 18, 23].contains(&i) {
            if ch != b'-' {
                return None;
            }
        } else if !ch.is_ascii_hexdigit() {
            return None;
        }
    }
    Some(text.to_ascii_lowercase())
}

/// Return at most two actual standard-rule link identities; retaining any
/// larger list is unnecessary because multiple links are already ambiguous.
pub(crate) fn standard_cf_link(rule: roxmltree::Node<'_, '_>) -> (Option<String>, bool) {
    let mut ids = rule
        .children()
        .filter(|n| {
            n.is_element() && is_x_ns(n.tag_name().namespace()) && n.tag_name().name() == "extLst"
        })
        .flat_map(|n| {
            n.children().filter(|e| {
                e.is_element() && is_x_ns(e.tag_name().namespace()) && e.tag_name().name() == "ext"
            })
        })
        .flat_map(|n| n.children().filter(|e| cf_ns_element(*e, X14_CF_NS, "id")));
    // Count actual QName elements BEFORE GUID decoding. Filtering invalid
    // text first would turn valid+invalid into a single link, or invalid-only
    // into absent linkage and silently apply stale standard thresholds.
    // Refusal is library admission policy, not an Office linkage rule.
    let first = ids.next();
    let multiple = ids.next().is_some();
    let link = first.and_then(|n| n.text().and_then(cf_guid));
    let refused = multiple || (first.is_some() && link.is_none());
    (link, refused)
}

/// Only the worksheet extension container owns x14 CF facts; an unrelated
/// namespace or same-named nested element is not another formula ingress.
pub(crate) fn x14_cf_containers<'a, 'input>(
    root: roxmltree::Node<'a, 'input>,
) -> Vec<roxmltree::Node<'a, 'input>> {
    root.children()
        .filter(|n| {
            n.is_element() && is_x_ns(n.tag_name().namespace()) && n.tag_name().name() == "extLst"
        })
        .flat_map(|n| {
            n.children().filter(|e| {
                e.is_element() && is_x_ns(e.tag_name().namespace()) && e.tag_name().name() == "ext"
            })
        })
        .flat_map(|n| {
            n.children()
                .filter(|e| cf_ns_element(*e, X14_CF_NS, "conditionalFormattings"))
        })
        .flat_map(|n| {
            n.children()
                .filter(|e| cf_ns_element(*e, X14_CF_NS, "conditionalFormatting"))
        })
        .collect()
}

pub(crate) struct X14DataBarFacts {
    pub(crate) gradient: Option<bool>,
    pub(crate) activity_formula: Option<String>,
    pub(crate) cfvos: Vec<(String, Option<String>)>,
    pub(crate) malformed: bool,
}

pub(crate) fn x14_formula_phases(rule: roxmltree::Node<'_, '_>, kind: &str) -> u8 {
    let direct_formula = rule.children().any(|n| cf_ns_element(n, XM_CF_NS, "f"));
    let threshold = rule
        .children()
        .filter(|n| {
            cf_ns_element(*n, X14_CF_NS, "dataBar")
                || cf_ns_element(*n, X14_CF_NS, "colorScale")
                || cf_ns_element(*n, X14_CF_NS, "iconSet")
        })
        .flat_map(|n| {
            n.children()
                .filter(|v| cf_ns_element(*v, X14_CF_NS, "cfvo"))
        })
        .any(|v| {
            v.attribute("type") == Some("formula")
                || v.children().any(|f| cf_ns_element(f, XM_CF_NS, "f"))
        });
    let direct = if direct_formula {
        match kind {
            "expression" => 1,
            "cellIs" => 2,
            "colorScale" | "dataBar" | "iconSet" => 4,
            // Location provenance only: a direct formula of another
            // unimplemented non-scale kind is reported, never evaluated.
            _ => 1,
        }
    } else {
        0
    };
    direct | if threshold { 8 } else { 0 }
}
