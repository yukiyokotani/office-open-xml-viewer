//! Non-visual drawing properties (`<p:cNvPr>`) of a tree node.

use crate::{attr, attr_r, child};
use ooxml_common::drawing::own_cnv_pr;
use std::collections::HashMap;

/// Non-visual drawing props pulled from a shape's own `<p:cNvPr>`.
#[derive(Default)]
pub(crate) struct CNvPrInfo {
    pub(crate) id: Option<String>,
    pub(crate) name: Option<String>,
    /// Shape-level hyperlink target resolved via `rels` (URL for external,
    /// internal part name for a slide jump). ECMA-376 §21.1.2.3.5.
    pub(crate) hyperlink: Option<String>,
    /// Raw `<a:hlinkClick @action>` (e.g. "ppaction://hlinksldjump").
    pub(crate) hyperlink_action: Option<String>,
}

/// Pull `id` / `name` / shape-level `hlinkClick` from a node's own
/// `<p:nvSpPr><p:cNvPr>` (or `nvCxnSpPr` etc.). Returns defaults when the
/// wrapper is missing — every field is optional in the JSON output.
///
/// ECMA-376 §21.1.2.3.5: a `<p:cNvPr>` may carry an `<a:hlinkClick @r:id
/// [@action]>`, making the whole shape a click target. `@r:id` resolves via the
/// slide `rels`; `@action` (when a "ppaction://..." verb) marks an internal
/// navigation, mirroring the text-run hyperlink parse in `parse_run`.
pub(crate) fn read_cnv_pr(
    sp_node: roxmltree::Node<'_, '_>,
    rels: &HashMap<String, String>,
) -> CNvPrInfo {
    if let Some(cnv) = own_cnv_pr(sp_node) {
        let hlink_click = child(cnv, "hlinkClick");
        return CNvPrInfo {
            id: attr(&cnv, "id"),
            name: attr(&cnv, "name").filter(|s| !s.is_empty()),
            hyperlink: hlink_click
                .and_then(|h| attr_r(&h, "id"))
                .and_then(|rid| rels.get(&rid).cloned())
                .filter(|s| !s.is_empty()),
            hyperlink_action: hlink_click
                .and_then(|h| attr(&h, "action"))
                .filter(|s| !s.is_empty()),
        };
    }
    CNvPrInfo::default()
}
