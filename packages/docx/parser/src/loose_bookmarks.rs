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
    let paragraph = blocks.iter_mut().find_map(|block| match block {
        BodyElement::Paragraph(paragraph) => Some(&mut **paragraph),
        BodyElement::Table(table) => {
            let mut cells = table.rows.iter_mut().flat_map(|row| &mut row.cells);
            cells.find_map(|cell| first_paragraph(&mut cell.content))
        }
        _ => None,
    });
    if let Some(paragraph) = paragraph {
        let own = std::mem::take(&mut paragraph.bookmarks_before);
        paragraph.bookmarks_before = std::mem::take(names);
        paragraph.bookmarks_before.extend(own);
    }
}

fn first_paragraph(content: &mut [CellElement]) -> Option<&mut DocParagraph> {
    content.iter_mut().find_map(|element| match element {
        CellElement::Paragraph(paragraph) => Some(&mut **paragraph),
        CellElement::Table(_) => None,
    })
}

/// The names between a paragraph of a table cell and the block before it, up
/// to the start of the outermost table; what stands before that is `attach`'s.
pub(crate) fn before_cell_paragraph(paragraph: roxmltree::Node) -> Vec<String> {
    let mut names = Vec::new();
    let mut node = paragraph;
    loop {
        for sibling in node.prev_siblings().skip(1).filter(|n| n.is_element()) {
            if !is_w_ns(sibling.tag_name().namespace()) {
                continue;
            }
            match sibling.tag_name().name() {
                "bookmarkStart" => names.extend(attr_w(sibling, "name")),
                "p" | "tbl" | "tr" | "tc" | "sdt" => {
                    names.reverse();
                    return names;
                }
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
            _ => break,
        };
    }
    names.reverse();
    names
}
