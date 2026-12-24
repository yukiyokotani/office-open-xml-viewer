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
