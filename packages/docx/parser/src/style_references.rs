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

/// Whether the XML of a header or footer may hold the field: in the
/// instruction of a w:fldSimple, or in one that Word has divided over runs
/// (§17.16.23).
pub(crate) fn in_story(xml: &str) -> bool {
    let mut instructions = String::new();
    // The first piece is empty, as XML starts with a tag.
    for piece in xml.split("instr") {
        let attribute = piece.split('<').next().unwrap_or_default();
        // The text after an end tag is empty.
        let text = attribute.strip_prefix("Text");
        instructions += text
            .and_then(|text| text.split_once('>'))
            .map_or(attribute, |(_, text)| text);
    }
    instructions.to_ascii_uppercase().contains(NAME)
}

/// `Document::style_references` of the styles part.
pub(crate) fn styles(styles: roxmltree::Node) -> Vec<String> {
    let mut found = Vec::new();
    for style in children_w(styles, "style") {
        let mut facts = attr_w(style, "type").unwrap_or_default();
        facts += "\n";
        facts += &attr_w(style, "styleId").unwrap_or_default();
        for name in ["name", "aliases"] {
            facts += "\n";
            if let Some(value) = child_w(style, name).and_then(|node| attr_w(node, "val")) {
                facts += &value;
            }
        }
        found.push(facts);
    }
    found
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
