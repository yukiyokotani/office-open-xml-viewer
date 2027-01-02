//! How a sheet is printed: `pageSetup`, `pageSetUpPr@fitToPage`, `pageMargins`,
//! `printOptions`, the page breaks and `headerFooter` (ECMA-376 §18.3.1).

use crate::types::{
    HeaderFooter, PageBreak, PageMargins, PageOrder, PageOrientation, PageSetup, PrintOptions,
    PrintSettings,
};
use ooxml_common::ns::is_x_ns;
use ooxml_common::xstring::xstring;
use roxmltree::Node;

const LAST_ROW: u32 = 1_048_575;
const LAST_COLUMN: u32 = 16_383;

/// Read the children of a `worksheet` or `chartsheet` root. Only they count: a
/// `customSheetView` holds elements of the same names for its own view.
///
/// An attribute that is absent, malformed or out of range is `None`; the model
/// documents the schema default, which a consumer applies.
pub(crate) fn parse_print_settings(root: Node) -> Option<PrintSettings> {
    let mut settings = PrintSettings::default();
    for node in root.children().filter(is_sheet_element) {
        match node.tag_name().name() {
            "sheetPr" => {
                settings.fit_to_page = node
                    .children()
                    .filter(is_sheet_element)
                    .find(|child| child.tag_name().name() == "pageSetUpPr")
                    .and_then(|child| boolean(child, "fitToPage"));
            }
            "printOptions" => {
                settings.print_options = Some(PrintOptions {
                    grid_lines: boolean(node, "gridLines"),
                    headings: boolean(node, "headings"),
                    horizontal_centered: boolean(node, "horizontalCentered"),
                    vertical_centered: boolean(node, "verticalCentered"),
                });
            }
            "pageMargins" => {
                settings.page_margins = Some(PageMargins {
                    left: inches(node, "left"),
                    right: inches(node, "right"),
                    top: inches(node, "top"),
                    bottom: inches(node, "bottom"),
                    header: inches(node, "header"),
                    footer: inches(node, "footer"),
                });
            }
            "pageSetup" => {
                settings.page_setup = Some(PageSetup {
                    paper_size: unsigned(node, "paperSize"),
                    paper_width: measure(node, "paperWidth"),
                    paper_height: measure(node, "paperHeight"),
                    orientation: match value(node, "orientation") {
                        Some("default") => Some(PageOrientation::Default),
                        Some("portrait") => Some(PageOrientation::Portrait),
                        Some("landscape") => Some(PageOrientation::Landscape),
                        _ => None,
                    },
                    scale: unsigned(node, "scale").filter(|scale| (10..=400).contains(scale)),
                    fit_to_width: unsigned(node, "fitToWidth"),
                    fit_to_height: unsigned(node, "fitToHeight"),
                    page_order: match value(node, "pageOrder") {
                        Some("downThenOver") => Some(PageOrder::DownThenOver),
                        Some("overThenDown") => Some(PageOrder::OverThenDown),
                        _ => None,
                    },
                    first_page_number: unsigned(node, "firstPageNumber"),
                    use_first_page_number: boolean(node, "useFirstPageNumber"),
                });
            }
            "headerFooter" => {
                let text = |name: &str| {
                    node.children()
                        .filter(is_sheet_element)
                        .find(|child| child.tag_name().name() == name)
                        .and_then(|child| child.text())
                        .map(xstring)
                };
                settings.header_footer = Some(HeaderFooter {
                    odd_header: text("oddHeader"),
                    odd_footer: text("oddFooter"),
                    even_header: text("evenHeader"),
                    even_footer: text("evenFooter"),
                    first_header: text("firstHeader"),
                    first_footer: text("firstFooter"),
                    different_first: boolean(node, "differentFirst"),
                    different_odd_even: boolean(node, "differentOddEven"),
                    scale_with_doc: boolean(node, "scaleWithDoc"),
                    align_with_margins: boolean(node, "alignWithMargins"),
                    // See load_header_footer_resources.
                    theme_colors: Default::default(),
                    pictures: Default::default(),
                });
            }
            "rowBreaks" => settings.row_breaks = breaks(node, LAST_ROW, LAST_COLUMN),
            "colBreaks" => settings.col_breaks = breaks(node, LAST_COLUMN, LAST_ROW),
            _ => {}
        }
    }
    // Not by comparison with the default: that takes the code to compare every field.
    let PrintSettings {
        fit_to_page,
        print_options,
        page_margins,
        page_setup,
        row_breaks,
        col_breaks,
        header_footer,
    } = &settings;
    let empty = fit_to_page.is_none()
        && print_options.is_none()
        && page_margins.is_none()
        && page_setup.is_none()
        && row_breaks.is_empty()
        && col_breaks.is_empty()
        && header_footer.is_none();
    (!empty).then_some(settings)
}

fn is_sheet_element(node: &Node) -> bool {
    node.is_element() && is_x_ns(node.tag_name().namespace())
}

/// `CT_Break` entries. One whose `id` is no row or column of the grid breaks
/// nothing and is left out. No list is longer than the axis that it divides.
fn breaks(list: Node, last_id: u32, last_cross: u32) -> Vec<PageBreak> {
    let cross = |node, name| unsigned(node, name).filter(|index| *index <= last_cross);
    list.children()
        .filter(is_sheet_element)
        .filter(|node| node.tag_name().name() == "brk")
        .filter_map(|node| {
            Some(PageBreak {
                id: unsigned(node, "id").filter(|id| (1..=last_id).contains(id))?,
                min: cross(node, "min"),
                max: cross(node, "max"),
                man: boolean(node, "man"),
            })
        })
        .take(last_id as usize)
        .collect()
}

/// The attribute without the white space that XML Schema collapses.
fn value<'a>(node: Node<'a, '_>, name: &str) -> Option<&'a str> {
    node.attribute(name)
        .map(|value| value.trim_matches([' ', '\t', '\r', '\n']))
}

fn boolean(node: Node, name: &str) -> Option<bool> {
    match value(node, name)? {
        "1" | "true" => Some(true),
        "0" | "false" => Some(false),
        _ => None,
    }
}

fn unsigned(node: Node, name: &str) -> Option<u32> {
    value(node, name)?.parse().ok()
}

fn inches(node: Node, name: &str) -> Option<f64> {
    value(node, name)?
        .parse::<f64>()
        .ok()
        .filter(|inches| inches.is_finite() && *inches >= 0.0)
}

/// `ST_PositiveUniversalMeasure` (§22.9.2.12): a number and its unit. No
/// paper has the size zero.
fn measure(node: Node, name: &str) -> Option<String> {
    let value = value(node, name)?;
    let number = ["mm", "cm", "in", "pt", "pc", "pi"]
        .iter()
        .find_map(|unit| value.strip_suffix(unit))?;
    let (whole, fraction) = number.split_once('.').unwrap_or((number, "0"));
    let digits = |part: &str| !part.is_empty() && part.bytes().all(|byte| byte.is_ascii_digit());
    (digits(whole) && digits(fraction) && number.bytes().any(|byte| matches!(byte, b'1'..=b'9')))
        .then(|| value.to_string())
}

#[cfg(test)]
mod tests;
