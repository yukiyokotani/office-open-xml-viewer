//! Bookmarks that start beside a block instead of in a paragraph (ECMA-376
//! Part 1 §17.13.6.2): between the blocks of the body or a cell, the cells of
//! a row, or the rows of a table. The next paragraph names them
//! (`DocParagraph::bookmarks_before`); layout reads their page from it.

use crate::types::{BodyElement, CellElement, DocParagraph};
use crate::xml_util::attr_w;
use ooxml_common::ns::is_w_ns;

/// Gives the names found between two blocks of a story to the first paragraph
/// of the later one. A block without a paragraph leaves them for the next. A
/// block that opens with a break ends them: they stand on the page before it,
/// where no paragraph can name them.
pub(crate) fn attach(names: &mut Vec<String>, blocks: &mut [BodyElement]) {
    if names.is_empty() {
        return;
    }
    if matches!(
        blocks.first(),
        Some(
            BodyElement::ColumnBreak { .. }
                | BodyElement::PageBreak {
                    page_break_before: None,
                    ..
                }
        )
    ) {
        return names.clear();
    }
    for block in blocks {
        match block {
            BodyElement::Paragraph(paragraph) => return give(names, paragraph),
            BodyElement::Table(table) => {
                for row in &mut table.rows {
                    for cell in &mut row.cells {
                        for element in &mut cell.content {
                            if let CellElement::Paragraph(paragraph) = element {
                                return give(names, paragraph);
                            }
                        }
                    }
                }
            }
            _ => {}
        }
    }
}

fn give(names: &mut Vec<String>, paragraph: &mut DocParagraph) {
    names.append(&mut paragraph.bookmarks_before);
    std::mem::swap(names, &mut paragraph.bookmarks_before);
}

/// The names between a paragraph of a table cell and the block before it, up
/// to the start of the outermost table; what stands before that is `attach`'s.
pub(crate) fn before_cell_paragraph(paragraph: roxmltree::Node) -> Vec<String> {
    let mut names = Vec::new();
    let mut node = paragraph;
    loop {
        while let Some(sibling) = node.prev_sibling() {
            node = sibling;
            if !is_w_ns(node.tag_name().namespace()) {
                continue;
            }
            match node.tag_name().name() {
                "bookmarkStart" => {
                    if let Some(name) = attr_w(node, "name") {
                        names.insert(0, name);
                    }
                }
                "p" | "tbl" | "tr" | "tc" | "sdt" => return names,
                _ => {}
            }
        }
        node = match node.parent() {
            Some(parent)
                if parent.tag_name().name() != "tbl"
                    || parent.ancestors().any(|n| n.tag_name().name() == "tc") =>
            {
                parent
            }
            _ => return names,
        };
    }
}
