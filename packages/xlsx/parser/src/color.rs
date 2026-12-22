//! SpreadsheetML color elements resolved against the workbook theme.

use ooxml_common::spreadsheet_color::resolve_color_attrs;

pub(crate) fn parse_color(node: &roxmltree::Node, theme_colors: &[String]) -> Option<String> {
    resolve_color_attrs(
        node.attribute("rgb"),
        node.attribute("theme"),
        node.attribute("tint"),
        node.attribute("indexed"),
        theme_colors,
    )
}

pub(crate) fn resolve_fill_color(
    fill_node: &roxmltree::Node,
    theme_colors: &[String],
) -> Option<String> {
    // Accept either a `<a:solidFill>` directly or a `<c:spPr>` whose first
    // fill-ish child is `<a:solidFill>`. Looking at *direct* children (not
    // descendants) is intentional — chart series often carry label/axis text
    // colors under `c:dLbls`/`c:txPr` which must NOT be misread as fill.
    let solid = if fill_node.tag_name().name() == "solidFill" {
        Some(*fill_node)
    } else {
        fill_node
            .children()
            .find(|n| n.is_element() && n.tag_name().name() == "solidFill")
    }?;
    for n in solid.children().filter(|n| n.is_element()) {
        let tag = n.tag_name().name();
        if tag == "srgbClr" {
            if let Some(v) = n.attribute("val") {
                return Some(v.to_lowercase());
            }
        }
        if tag == "schemeClr" {
            if let Some(v) = n.attribute("val") {
                // ooxml_common::color::SCHEME_DEFAULT_SLOTS is the canonical
                // logical→slot-NAME table (§19.3.1.6). xlsx instead maps the
                // logical/slot name straight to a numeric INDEX into the theme
                // color Vec (raw clrScheme order: dk1=0, lt1=1, dk2=2, lt2=3,
                // accent1..6=4..9, hlink=10, folHlink=11). Routing through the
                // shared name→name table would add an indirection without
                // changing the result, so this stays local. (Note: the cell
                // @theme path below applies the §22.1.2.7 dk1↔lt1 / dk2↔lt2
                // index swap; this drawing path indexes the array directly.)
                let idx = match v {
                    "dk1" | "tx1" => Some(0),
                    "lt1" | "bg1" => Some(1),
                    "dk2" | "tx2" => Some(2),
                    "lt2" | "bg2" => Some(3),
                    "accent1" => Some(4),
                    "accent2" => Some(5),
                    "accent3" => Some(6),
                    "accent4" => Some(7),
                    "accent5" => Some(8),
                    "accent6" => Some(9),
                    "hlink" => Some(10),
                    "folHlink" => Some(11),
                    _ => None,
                };
                if let Some(i) = idx {
                    if let Some(c) = theme_colors.get(i) {
                        return Some(c.trim_start_matches('#').to_lowercase());
                    }
                }
            }
        }
    }
    None
}
