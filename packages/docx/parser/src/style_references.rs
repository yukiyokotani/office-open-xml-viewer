//! What a STYLEREF field (ECMA-376 Part 1 §17.16.5.59) in a header or footer
//! needs of the document. The field shows text of the page it stands on, so
//! layout resolves it; the parser only names the styles and marks their text,
//! and does neither in a document without such a field.

use crate::types::DocRun;
use crate::xml_util::{attr_w, child_w, children_w};

/// `Document::style_references` of the styles part.
pub(crate) fn styles(styles_xml: &str) -> Vec<[String; 3]> {
    let Ok(document) = ooxml_common::depth::parse_guarded(styles_xml) else {
        return Vec::new();
    };
    let mut styles = Vec::new();
    for style in children_w(document.root_element(), "style") {
        let value = |name| {
            child_w(style, name)
                .and_then(|node| attr_w(node, "val"))
                .unwrap_or_default()
        };
        styles.push([
            attr_w(style, "type").unwrap_or_default(),
            attr_w(style, "styleId").unwrap_or_default(),
            value("name") + "," + &value("aliases"),
        ]);
    }
    styles
}

pub(crate) fn mark_character_style(run: roxmltree::Node, runs: &mut [DocRun]) {
    let style = child_w(run, "rPr")
        .and_then(|properties| child_w(properties, "rStyle"))
        .and_then(|style| attr_w(style, "val"));
    for run in runs {
        if let DocRun::Text(text) = run {
            text.character_style_id = style.clone();
        }
    }
}
