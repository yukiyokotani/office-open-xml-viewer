//! What a STYLEREF field (ECMA-376 Part 1 §17.16.5.59) in a header or footer
//! needs of the document. The field shows text of the page it stands on, so
//! layout resolves it; the parser only names the styles and marks their text,
//! and does neither in a document without such a field.

use crate::types::DocRun;
use crate::xml_util::{attr_w, child_w, children_w};

const NAME: &str = "STYLEREF";

/// Field names have no case (§17.16.1).
pub(crate) fn is_field(instruction: &str) -> bool {
    instruction
        .trim_start()
        .get(..NAME.len())
        .is_some_and(|name| name.eq_ignore_ascii_case(NAME))
}

/// Whether the XML of a header or footer may hold the field: in one piece, or
/// in an instruction that Word has divided over runs (§17.16.23).
pub(crate) fn in_story(xml: &str) -> bool {
    let named = |text: &str| {
        text.as_bytes()
            .windows(NAME.len())
            .any(|name| name.eq_ignore_ascii_case(NAME.as_bytes()))
    };
    named(xml) || {
        // The text after each tag; that after an end tag is empty.
        let instructions = xml.split("instrText").skip(1).filter_map(|piece| {
            let text = &piece[piece.find('>')? + 1..];
            text.split('<').next()
        });
        named(&instructions.collect::<String>())
    }
}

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

#[cfg(test)]
mod tests {
    use super::{in_story, is_field};

    #[test]
    fn finds_the_field_in_any_case_and_in_divided_instructions() {
        assert!(is_field("  StyleRef 1"));
        assert!(!is_field("PAGE") && !is_field("\u{3042}\u{3042}\u{3042}"));
        assert!(in_story(r#"<w:fldSimple w:instr="styleref 1"/>"#));
        assert!(in_story(
            "<w:instrText> STY</w:instrText></w:r><w:r><w:instrText xml:space=\"preserve\">LEREF 1</w:instrText>"
        ));
        assert!(!in_story(
            "<w:instrText> PAGE </w:instrText><w:t>STYLE</w:t><w:t>REF</w:t>"
        ));
    }
}
