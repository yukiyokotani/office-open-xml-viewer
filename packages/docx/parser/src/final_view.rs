//! The final view of tracked deletions that remove a paragraph mark or a row.
//!
//! ECMA-376 §17.13.5.15 (`w:del` in the paragraph mark's `w:rPr`): once the
//! deletion applies, "the contents of this paragraph are combined with the
//! following paragraph". §17.13.5.12 (`w:trPr/w:del`): the row is deleted.
//! Word's view without markup shows the document that way, so the final view
//! is a document of its own: other blocks, other list numbers, other sections.
//! A deleted run needs none of this; layout omits it by its revision kind.
//!
//! The rule is applied once, to the XML of each story, before any property is
//! resolved. The ordinary parser then gives the joined paragraph its style
//! cascade, its list number and its section, and every consumer of the final
//! view reads one model. The markup view keeps the source as written. A
//! document without such a deletion has one model for both views and pays one
//! substring search per body block and story part (`has_structural_deletion`).
//!
//! What the specification leaves open is WORD_FINAL_VIEW_BOUNDARY, measured
//! on plain PDF exports of Word for Windows (compatibility modes 14 and 15):
//! - A moved-away mark (`w:moveFrom`) joins as a deleted one does, with or
//!   without a move range.
//! - The next paragraph gives all paragraph properties. A run keeps its direct
//!   formatting and its character style and takes the next paragraph's style.
//! - Before a table the kept text stays a line outside the table. It has the
//!   properties of the first cell's first paragraph, no list number and no
//!   space after.
//! - At the end of a cell a paragraph remains, even for wholly deleted text.
//!   It has the document defaults' paragraph properties and the run formatting
//!   of the default paragraph style.
//! - At the end of any other story kept text is a paragraph of the default
//!   style without its space after, which shows where the body starts below a
//!   header; wholly deleted paragraphs leave nothing.
//! - A table without a remaining row is absent, and what stood on both sides
//!   of it becomes adjacent.
//!
//! Library policy where Word gives no usable answer: a story never becomes
//! empty, and neither does the last section; kept text at the end of a note
//! keeps its own properties (Word runs it into the next note's text).

use std::cell::Cell;
use std::collections::VecDeque;
use std::io::BufRead;

use ooxml_common::depth::parse_guarded;
use ooxml_common::ns::is_w_ns;
use roxmltree::Node;

use crate::break_line_source::BreakLineSource;
use crate::document_projector::{DocumentBodyPlan, DocumentBodyProjector, ProjectedBodyBlock};
use crate::xml_util::{attr_w, child_w, children_w_flat};
use ooxml_common::ns::wordprocessingml::TRANSITIONAL as W_NS;

/// Style id of the paragraph that ends a cell whose own last mark is deleted
/// (`StyleMap::add_final_view_cell_end_style`). The space keeps it apart from
/// every authored id that Word writes.
pub(crate) const CELL_END_STYLE_ID: &str = "final view cell end";

/// `w:pPr` of a paragraph in the default style without a space after.
const NO_SPACE_AFTER: &str = r#"<w:pPr><w:spacing w:after="0" w:afterAutospacing="0"/></w:pPr>"#;

/// Which view of the tracked changes a parse of the package builds.
pub(crate) enum RevisionView {
    /// The source as written; records whether the final view differs from it.
    Markup {
        structural_deletion: Cell<bool>,
    },
    Final,
}

impl RevisionView {
    pub(crate) fn markup() -> Self {
        Self::Markup {
            structural_deletion: Cell::new(false),
        }
    }

    pub(crate) fn is_final(&self) -> bool {
        matches!(self, Self::Final)
    }

    /// Whether this markup parse met a deletion that the final view resolves.
    pub(crate) fn needs_final_view(&self) -> bool {
        matches!(self, Self::Markup { structural_deletion } if structural_deletion.get())
    }

    /// Observe one body block, already parsed from `xml`.
    pub(crate) fn observe_block(&self, xml: &str, root: Node) {
        if let Self::Markup {
            structural_deletion,
        } = self
        {
            if !structural_deletion.get() && may_delete_structure(xml) {
                structural_deletion.set(has_structural_deletion(root));
            }
        }
    }

    /// The text of a story part (header, footer or notes) in this view.
    pub(crate) fn story_part(&self, xml: String) -> String {
        if !may_delete_structure(&xml) {
            return xml;
        }
        // The caller parses the part itself and reports its errors.
        let Ok(document) = parse_guarded(&xml) else {
            return xml;
        };
        let root = document.root_element();
        match self {
            Self::Markup {
                structural_deletion,
            } => {
                if !structural_deletion.get() && has_structural_deletion(root) {
                    structural_deletion.set(true);
                }
            }
            Self::Final => {
                let mut out = String::with_capacity(xml.len());
                Source { xml: &xml }.story_part(root, &mut out);
                return out;
            }
        }
        drop(document);
        xml
    }
}

/// Whether `xml` can hold a deletion mark at all, for any prefix: an element
/// named `del` or `moveFrom`.
fn may_delete_structure(xml: &str) -> bool {
    xml.contains(":del") || xml.contains("moveFrom") || xml.contains("<del")
}

fn named(node: Node, name: &str) -> bool {
    node.is_element() && is_w_ns(node.tag_name().namespace()) && node.tag_name().name() == name
}

/// Whether the paragraph's own mark is deleted or moved away.
fn mark_is_deleted(paragraph: Node) -> bool {
    child_w(paragraph, "pPr")
        .and_then(|properties| child_w(properties, "rPr"))
        .is_some_and(|mark| child_w(mark, "del").is_some() || child_w(mark, "moveFrom").is_some())
}

fn row_is_deleted(row: Node) -> bool {
    child_w(row, "trPr").is_some_and(|properties| child_w(properties, "del").is_some())
}

fn has_structural_deletion(root: Node) -> bool {
    root.descendants().any(|node| {
        (named(node, "p") && mark_is_deleted(node)) || (named(node, "tr") && row_is_deleted(node))
    })
}

/// Whether the final view shows anything of a paragraph child. Fields count by
/// their result, anchors of comments and bookmarks do not.
fn is_shown(node: Node) -> bool {
    if !node.is_element() {
        return false;
    }
    if !is_w_ns(node.tag_name().namespace()) {
        return true;
    }
    match node.tag_name().name() {
        "del"
        | "moveFrom"
        | "pPr"
        | "rPr"
        | "sdtPr"
        | "sdtEndPr"
        | "smartTagPr"
        | "customXmlPr"
        | "proofErr"
        | "bookmarkStart"
        | "bookmarkEnd"
        | "commentRangeStart"
        | "commentRangeEnd"
        | "commentReference"
        | "annotationRef"
        | "permStart"
        | "permEnd"
        | "moveFromRangeStart"
        | "moveFromRangeEnd"
        | "moveToRangeStart"
        | "moveToRangeEnd"
        | "lastRenderedPageBreak"
        | "fldChar"
        | "instrText"
        | "delInstrText"
        | "delText" => false,
        "t" => node.text().is_some_and(|text| !text.is_empty()),
        "r" | "ins" | "moveTo" | "hyperlink" | "smartTag" | "sdt" | "sdtContent" | "customXml"
        | "fldSimple" | "dir" | "bdo" => node.children().any(is_shown),
        _ => true,
    }
}

/// How a story treats a paragraph that has no following one to join.
#[derive(Clone, Copy, PartialEq)]
enum StoryEnd {
    /// Body, header, footer and text box.
    Ordinary,
    Cell,
    Note,
}

/// Paragraphs with a deleted mark, waiting for the paragraph they join.
#[derive(Default)]
struct Pending {
    /// Their content without `w:pPr`; each element names its namespaces.
    content: String,
    shown: bool,
    /// The last such paragraph's `w:pPr`.
    properties: String,
    /// Set by a paragraph, not by content carried over a table.
    paragraph: bool,
}

/// The state of one story while its blocks pass in document order.
struct Story {
    end: StoryEnd,
    pending: Pending,
    /// Whether any paragraph or table has been written.
    has_block: bool,
    /// Whether the last block written ended a section.
    after_section: bool,
    /// The first written paragraph's `w:pPr` (of a first table: its first
    /// cell's), read when this story is a cell before which kept text stands.
    first_properties: Option<String>,
}

impl Story {
    fn new(end: StoryEnd) -> Self {
        Self {
            end,
            pending: Pending::default(),
            has_block: false,
            after_section: false,
            first_properties: None,
        }
    }

    fn wrote_paragraph(&mut self, properties: impl FnOnce() -> String) {
        self.has_block = true;
        self.after_section = false;
        if self.first_properties.is_none() {
            self.first_properties = Some(properties());
        }
    }

    /// Write what is left when no further block follows.
    fn finish(&mut self, out: &mut String) {
        let pending = std::mem::take(&mut self.pending);
        let empty = !self.has_block || self.after_section;
        let needs = match self.end {
            StoryEnd::Cell => pending.paragraph,
            _ => pending.shown || (empty && pending.paragraph),
        };
        if !needs {
            return;
        }
        let properties = match self.end {
            StoryEnd::Ordinary => NO_SPACE_AFTER.to_string(),
            StoryEnd::Cell => {
                format!(r#"<w:pPr><w:pStyle w:val="{CELL_END_STYLE_ID}"/></w:pPr>"#)
            }
            StoryEnd::Note => pending.properties,
        };
        push_paragraph(out, &properties, &pending.content);
        self.wrote_paragraph(|| properties);
    }
}

fn push_paragraph(out: &mut String, properties: &str, content: &str) {
    out.push_str(&format!(r#"<w:p xmlns:w="{W_NS}">"#));
    out.push_str(properties);
    out.push_str(content);
    out.push_str("</w:p>");
}

fn escape_attribute(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('"', "&quot;")
}

/// `source` of `element` with the namespaces in scope there written on it, so
/// that it means the same inside a paragraph of another block. `source` starts
/// with the element's own start tag.
fn push_self_contained(out: &mut String, element: Node, source: &str) {
    let name_end = source
        .find(|c: char| c.is_ascii_whitespace() || c == '/' || c == '>')
        .unwrap_or(source.len());
    out.push_str(&source[..name_end]);
    let tag = start_tag(source);
    for namespace in element.namespaces() {
        let attribute = match namespace.name() {
            Some("xml") => continue,
            Some(prefix) => format!("xmlns:{prefix}"),
            None => "xmlns".to_string(),
        };
        let declared = tag.match_indices(attribute.as_str()).any(|(at, _)| {
            tag[..at].ends_with(|c: char| c.is_ascii_whitespace())
                && tag[at + attribute.len()..].trim_start().starts_with('=')
        });
        if !declared {
            out.push_str(&format!(
                r#" {attribute}="{}""#,
                escape_attribute(namespace.uri())
            ));
        }
    }
    out.push_str(&source[name_end..]);
}

/// The start tag that opens `source`, `>` included.
fn start_tag(source: &str) -> &str {
    let mut quote = None;
    for (index, byte) in source.bytes().enumerate() {
        match (quote, byte) {
            (None, b'"' | b'\'') => quote = Some(byte),
            (Some(open), byte) if byte == open => quote = None,
            (None, b'>') => return &source[..=index],
            _ => {}
        }
    }
    source
}

/// Rewrites elements of one parsed XML text.
struct Source<'a> {
    xml: &'a str,
}

impl Source<'_> {
    fn raw(&self, node: Node) -> &str {
        &self.xml[node.range()]
    }

    /// The element's start tag (never self-closing) and its end tag.
    fn tags(&self, node: Node) -> (String, String) {
        let source = self.raw(node);
        let tag = start_tag(source);
        let name_end = tag[1..]
            .find(|c: char| c.is_ascii_whitespace() || c == '/' || c == '>')
            .map_or(tag.len(), |end| end + 1);
        let open = match tag.strip_suffix("/>") {
            Some(open) => format!("{open}>"),
            None => tag.to_string(),
        };
        (open, format!("</{}>", &tag[1..name_end]))
    }

    /// Copy `node`, applying `child` to each of its children.
    fn rewrite(&self, node: Node, out: &mut String, mut child: impl FnMut(Node, &mut String)) {
        let (open, close) = self.tags(node);
        out.push_str(&open);
        for item in node.children() {
            child(item, out);
        }
        out.push_str(&close);
    }

    /// A header, footer or notes part.
    fn story_part(&self, root: Node, out: &mut String) {
        if named(root, "hdr") || named(root, "ftr") {
            let mut story = Story::new(StoryEnd::Ordinary);
            self.story(root, &mut story, out);
        } else {
            self.nested(root, out);
        }
    }

    /// `node` as one whole story.
    fn story(&self, node: Node, story: &mut Story, out: &mut String) {
        let (open, close) = self.tags(node);
        out.push_str(&open);
        for child in node.children() {
            self.block(child, story, out);
        }
        story.finish(out);
        out.push_str(&close);
    }

    /// An element that is no block: copied, with the stories in it resolved.
    fn nested(&self, node: Node, out: &mut String) {
        if !node.is_element() || !may_delete_structure(self.raw(node)) {
            out.push_str(self.raw(node));
            return;
        }
        let end = match node.tag_name().name() {
            _ if !is_w_ns(node.tag_name().namespace()) => None,
            "txbxContent" => Some(StoryEnd::Ordinary),
            "footnote" | "endnote" => Some(StoryEnd::Note),
            _ => None,
        };
        match end {
            Some(end) => self.story(node, &mut Story::new(end), out),
            None => self.rewrite(node, out, |child, out| self.nested(child, out)),
        }
    }

    /// One child of a story, or of a wrapper around blocks.
    fn block(&self, node: Node, story: &mut Story, out: &mut String) {
        if named(node, "p") {
            self.paragraph(node, story, out);
        } else if named(node, "tbl") {
            self.table(node, story, out);
        } else if ["sdt", "sdtContent", "customXml"]
            .iter()
            .any(|name| named(node, name))
        {
            self.rewrite(node, out, |child, out| self.block(child, story, out));
        } else {
            self.nested(node, out);
        }
    }

    fn paragraph(&self, node: Node, story: &mut Story, out: &mut String) {
        let properties = child_w(node, "pPr");
        if mark_is_deleted(node) {
            let pending = &mut story.pending;
            for child in node.children().filter(Node::is_element) {
                if Some(child) == properties {
                    continue;
                }
                let mut content = String::new();
                self.nested(child, &mut content);
                push_self_contained(&mut pending.content, child, &content);
                pending.shown |= is_shown(child);
            }
            pending.properties = self.properties(properties);
            pending.paragraph = true;
            return;
        }
        let pending = std::mem::take(&mut story.pending);
        if pending.content.is_empty() {
            self.nested(node, out);
        } else {
            let (open, close) = self.tags(node);
            out.push_str(&open);
            if let Some(properties) = properties {
                out.push_str(self.raw(properties));
            }
            out.push_str(&pending.content);
            for child in node.children().filter(|child| Some(*child) != properties) {
                self.nested(child, out);
            }
            out.push_str(&close);
        }
        story.wrote_paragraph(|| self.properties(properties));
        story.after_section =
            properties.is_some_and(|properties| child_w(properties, "sectPr").is_some());
    }

    fn properties(&self, properties: Option<Node>) -> String {
        let mut out = String::new();
        if let Some(properties) = properties {
            push_self_contained(&mut out, properties, self.raw(properties));
        }
        out
    }

    fn table(&self, node: Node, story: &mut Story, out: &mut String) {
        let mut table = String::new();
        let mut first_cell = None;
        if may_delete_structure(self.raw(node)) {
            let mut rows = 0usize;
            self.rewrite(node, &mut table, |child, out| {
                self.row_level(child, &mut rows, &mut first_cell, out)
            });
            if rows == 0 && !children_w_flat(node, "tr").is_empty() {
                return;
            }
        } else {
            table.push_str(self.raw(node));
            first_cell = node
                .descendants()
                .find(|candidate| named(*candidate, "p"))
                .map(|paragraph| self.properties(child_w(paragraph, "pPr")));
        }
        // Content that shows nothing waits for the paragraph after the table,
        // so that no field or range loses one of its ends.
        if story.pending.shown {
            let pending = std::mem::take(&mut story.pending);
            let properties = properties_before_table(first_cell.as_deref().unwrap_or_default());
            push_paragraph(out, &properties, &pending.content);
            story.wrote_paragraph(|| properties);
        }
        story.pending.paragraph = false;
        out.push_str(&table);
        story.wrote_paragraph(|| first_cell.unwrap_or_default());
    }

    /// A child of a table, or of a wrapper around rows.
    fn row_level(
        &self,
        node: Node,
        rows: &mut usize,
        first_cell: &mut Option<String>,
        out: &mut String,
    ) {
        if named(node, "tr") {
            if !row_is_deleted(node) {
                *rows += 1;
                self.rewrite(node, out, |child, out| {
                    self.cell_level(child, first_cell, out)
                });
            }
        } else if ["sdt", "sdtContent", "customXml"]
            .iter()
            .any(|name| named(node, name))
        {
            self.rewrite(node, out, |child, out| {
                self.row_level(child, rows, first_cell, out)
            });
        } else {
            self.nested(node, out);
        }
    }

    /// A child of a row, or of a wrapper around cells.
    fn cell_level(&self, node: Node, first_cell: &mut Option<String>, out: &mut String) {
        if named(node, "tc") {
            let mut story = Story::new(StoryEnd::Cell);
            self.story(node, &mut story, out);
            if first_cell.is_none() {
                *first_cell = Some(story.first_properties.unwrap_or_default());
            }
        } else if ["sdt", "sdtContent", "customXml"]
            .iter()
            .any(|name| named(node, name))
        {
            self.rewrite(node, out, |child, out| {
                self.cell_level(child, first_cell, out)
            });
        } else {
            self.nested(node, out);
        }
    }
}

/// The properties of kept text before a table: those of the table's first
/// paragraph (`source`, its `w:pPr` or nothing) without a list number, a
/// section or a space after.
fn properties_before_table(source: &str) -> String {
    if source.is_empty() {
        return NO_SPACE_AFTER.to_string();
    }
    let Ok(document) = parse_guarded(source) else {
        return NO_SPACE_AFTER.to_string();
    };
    let root = document.root_element();
    let text = Source { xml: source };
    let spacing = child_w(root, "spacing");
    let mut spacing_xml = r#"<w:spacing w:after="0" w:afterAutospacing="0""#.to_string();
    for name in [
        "before",
        "beforeLines",
        "beforeAutospacing",
        "line",
        "lineRule",
    ] {
        if let Some(value) = spacing.and_then(|spacing| attr_w(spacing, name)) {
            spacing_xml.push_str(&format!(r#" w:{name}="{}""#, escape_attribute(&value)));
        }
    }
    spacing_xml.push_str("/>");
    let mut out = format!(r#"<w:pPr xmlns:w="{W_NS}">"#);
    let keep = |out: &mut String, child: Node| {
        push_self_contained(out, child, text.raw(child));
    };
    for child in root.children().filter(Node::is_element) {
        match child.tag_name().name() {
            // §17.9.18: numId 0 removes a number the style gives.
            "numPr" | "sectPr" | "spacing" | "pPrChange" => {}
            _ => keep(&mut out, child),
        }
    }
    out.push_str(r#"<w:numPr><w:numId w:val="0"/></w:numPr>"#);
    out.push_str(&spacing_xml);
    out.push_str("</w:pPr>");
    out
}

/// The body blocks of one pass over `word/document.xml`, in the view the pass
/// builds. In the markup view it is the projector itself.
pub(crate) struct BodyBlocks<R: BufRead> {
    pub(crate) projector: DocumentBodyProjector<R>,
    resolved: Option<ResolvedBlocks>,
}

struct ResolvedBlocks {
    story: Story,
    ready: VecDeque<ProjectedBodyBlock>,
    /// The number of blocks written up to and with each source block.
    written_after: Vec<usize>,
    written: usize,
    source_finished: bool,
    dropped_sections: Vec<String>,
}

impl<R: BufRead> BodyBlocks<R> {
    pub(crate) fn new(projector: DocumentBodyProjector<R>, view: &RevisionView) -> Self {
        Self {
            projector,
            resolved: view.is_final().then(|| ResolvedBlocks {
                story: Story::new(StoryEnd::Ordinary),
                ready: VecDeque::new(),
                written_after: Vec::new(),
                written: 0,
                source_finished: false,
                dropped_sections: Vec::new(),
            }),
        }
    }

    pub(crate) fn with_break_line_classification(mut self) -> Self {
        self.projector = self.projector.with_break_line_classification();
        self
    }

    pub(crate) fn next_block(&mut self) -> Result<Option<ProjectedBodyBlock>, String> {
        let Some(resolved) = self.resolved.as_mut() else {
            return self.projector.next_block();
        };
        loop {
            if let Some(block) = resolved.ready.pop_front() {
                return Ok(Some(block));
            }
            if resolved.source_finished {
                return Ok(None);
            }
            match self.projector.next_block()? {
                Some(block) => resolved.accept(block)?,
                None => {
                    resolved.source_finished = true;
                    resolved.finish(0)?;
                }
            }
        }
    }

    /// The `w:sectPr` of every paragraph joined since the last call. Its break
    /// is gone, but a later section without its own header or footer still
    /// inherits the ones it names (§17.10.1), as in the markup view.
    pub(crate) fn take_dropped_sections(&mut self) -> Vec<String> {
        self.resolved
            .as_mut()
            .map(|resolved| std::mem::take(&mut resolved.dropped_sections))
            .unwrap_or_default()
    }

    pub(crate) fn plan(&self) -> Result<DocumentBodyPlan, String> {
        let plan = self.projector.plan()?;
        let Some(resolved) = self.resolved.as_ref() else {
            return Ok(plan);
        };
        // A Cover Pages block ends with the last block that is left of it.
        let mut cover_break_after = vec![false; resolved.written];
        for (written, cover_ends) in resolved.written_after.iter().zip(plan.cover_break_after) {
            if cover_ends && *written > 0 {
                cover_break_after[*written - 1] = true;
            }
        }
        Ok(DocumentBodyPlan { cover_break_after })
    }
}

impl ResolvedBlocks {
    fn accept(&mut self, block: ProjectedBodyBlock) -> Result<(), String> {
        let xml = std::str::from_utf8(&block.xml)
            .map_err(|error| format!("projected block is not UTF-8: {error}"))?;
        let may_delete = may_delete_structure(xml);
        let waits = !self.story.pending.content.is_empty() || self.story.pending.paragraph;
        if !may_delete && !waits {
            if block.local_name != "sectPr" {
                self.story.has_block = true;
                self.story.after_section = block.local_name == "p" && xml.contains("sectPr");
            }
            self.push(block);
            self.written_after.push(self.written);
            return Ok(());
        }
        let document = parse_guarded(xml).map_err(|error| format!("projected block: {error}"))?;
        let root = document.root_element();
        if block.local_name == "sectPr" {
            self.finish(block.source_offset)?;
            drop(document);
            self.push(block);
            self.written_after.push(self.written);
            return Ok(());
        }
        if block.local_name == "p" && mark_is_deleted(root) {
            if let Some(section) =
                child_w(root, "pPr").and_then(|properties| child_w(properties, "sectPr"))
            {
                let mut out = String::new();
                push_self_contained(&mut out, section, &xml[section.range()]);
                self.dropped_sections.push(out);
            }
        }
        let mut out = String::new();
        Source { xml }.block(root, &mut self.story, &mut out);
        if out == xml {
            drop(document);
            self.push(block);
        } else {
            drop(document);
            self.push_xml(&out, block.source_offset)?;
        }
        self.written_after.push(self.written);
        Ok(())
    }

    fn finish(&mut self, source_offset: usize) -> Result<(), String> {
        let mut out = String::new();
        self.story.finish(&mut out);
        self.push_xml(&out, source_offset)
    }

    /// Split written blocks into units of their own. The raw source scans of
    /// `break_line_source` say nothing about a joined paragraph.
    fn push_xml(&mut self, xml: &str, source_offset: usize) -> Result<(), String> {
        if xml.is_empty() {
            return Ok(());
        }
        let wrapped = format!("<blocks>{xml}</blocks>");
        let document =
            parse_guarded(&wrapped).map_err(|error| format!("final view block: {error}"))?;
        for node in document.root_element().children().filter(Node::is_element) {
            self.push(ProjectedBodyBlock {
                ordinal: 0,
                source_offset,
                local_name: node.tag_name().name().to_string(),
                xml: wrapped[node.range()].as_bytes().to_vec(),
                break_line_source: BreakLineSource::Unmeasured,
                bare_tail: false,
            });
        }
        Ok(())
    }

    fn push(&mut self, mut block: ProjectedBodyBlock) {
        block.ordinal = self.written;
        self.written += 1;
        self.ready.push_back(block);
    }
}
