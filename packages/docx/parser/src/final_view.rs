//! The final view of tracked deletions that remove a paragraph mark or a row.
//!
//! ECMA-376 §17.13.5.15 (`w:del` in the paragraph mark's `w:rPr`): once the
//! deletion applies, "the contents of this paragraph are combined with the
//! following paragraph". §17.13.5.12 (`w:trPr/w:del`): the row is deleted.
//! Word's view without markup shows the document that way, so the final view
//! is a document of its own: other blocks, other list numbers, other sections.
//! A deleted run needs none of this; layout omits it by its revision kind. A
//! deleted page or column break does, because the parser splits its paragraph.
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
//! - Before a paragraph that starts a page (`w:pageBreakBefore`) the kept text
//!   stays on the page before, as a paragraph with that paragraph's properties.
//!   Library policy: without its list number, as before a table.
//! - A cell always keeps its last paragraph, with the run formatting of its
//!   own mark. It joins across the cell's end: in a row's last cell it has the
//!   document defaults' paragraph properties and the run formatting of the
//!   default paragraph style; in any other cell it has the properties of the
//!   next cell's first paragraph. Library policy: without its list number, as
//!   before a table.
//! - At the end of any other story kept text is a paragraph of the default
//!   style without its space after, which shows where the body starts below a
//!   header; wholly deleted paragraphs leave nothing.
//! - A table without a remaining row is absent, and what stood on both sides
//!   of it becomes adjacent.
//!
//! One measured detail is left out: Word adds up the space on both sides of a
//! table that disappeared; layout takes the larger.
//!
//! What the final view drops still marks a place: deletions, bookmarks and
//! comment ranges of a dropped row or paragraph move to the paragraph that
//! follows (at the end of a story, the one before), so that a revision, a
//! comment or a reference to it can be located. They show nothing there.
//! Of deleted text one character stays for that (`Source::place`).
//!
//! Library policy where Word gives no usable answer: a story never becomes
//! empty, and neither does the last section; kept text at the end of a note
//! keeps its own properties (Word runs it into the next note's text).

use std::cell::Cell;
use std::collections::{HashMap, HashSet, VecDeque};
use std::io::BufRead;

use ooxml_common::depth::parse_guarded;
use ooxml_common::ns::is_w_ns;
use roxmltree::{Node, NodeId};

use crate::break_line_source::BreakLineSource;
use crate::document_projector::{DocumentBodyPlan, DocumentBodyProjector, ProjectedBodyBlock};
use crate::styles::{apply_para, parse_para_fmt, StyleMap};
use crate::xml_util::{attr_w, bool_prop, child_w, children_w_flat};
use ooxml_common::ns::wordprocessingml::TRANSITIONAL as W_NS;

/// Style id of the paragraph that ends a cell whose own last mark is deleted
/// (`StyleMap::add_final_view_cell_end_style`). The space keeps it apart from
/// every authored id that Word writes.
pub(crate) const CELL_END_STYLE_ID: &str = "final view cell end";

/// `w:pPr` of a paragraph in the default style without a space after.
const NO_SPACE_AFTER: &str = r#"<w:pPr><w:spacing w:after="0" w:afterAutospacing="0"/></w:pPr>"#;

/// A list id without a definition: no number, also where the style gives one.
/// `numId` 0 would drop the indents of the style too (`parser/paragraph.rs`, the
/// de-listed paragraph), which Word keeps here.
const NO_NUMBER: &str = r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="4294967295"/></w:numPr>"#;

/// Paragraph styles whose resolved properties have `w:pageBreakBefore`.
#[derive(Clone, Debug, Default)]
pub(crate) struct PageBreakStyles {
    pub(crate) ids: HashSet<String>,
    /// Whether a paragraph without a style has it.
    pub(crate) default: bool,
}

impl PageBreakStyles {
    /// Whether a paragraph with these `w:pPr` starts a page.
    fn break_before(&self, properties: Option<Node>) -> bool {
        let direct = properties.and_then(|properties| bool_prop(properties, "pageBreakBefore"));
        direct.unwrap_or_else(|| {
            let style = properties
                .and_then(|properties| child_w(properties, "pStyle"))
                .and_then(|style| attr_w(style, "val"));
            style.map_or(self.default, |id| self.ids.contains(&id))
        })
    }
}

/// Which view of the tracked changes a parse of the package builds.
pub(crate) enum RevisionView {
    /// The source as written; records whether the final view differs from it.
    Markup { structural_deletion: Cell<bool> },
    /// The paragraph styles with a page break before the paragraph.
    Final { page_break_styles: PageBreakStyles },
}

impl RevisionView {
    pub(crate) fn markup() -> Self {
        Self::Markup {
            structural_deletion: Cell::new(false),
        }
    }

    pub(crate) fn is_final(&self) -> bool {
        matches!(self, Self::Final { .. })
    }

    /// Whether this markup parse met a deletion that the final view resolves.
    pub(crate) fn needs_final_view(&self) -> bool {
        matches!(self, Self::Markup { structural_deletion } if structural_deletion.get())
    }

    /// Observe one body block, already parsed from `xml`.
    pub(crate) fn observe_block(&self, elements: BlockElements, root: Node) {
        if let Self::Markup {
            structural_deletion,
        } = self
        {
            if !structural_deletion.get() && elements.hold(BlockElements::DELETION) {
                structural_deletion.set(has_structural_deletion(root));
            }
        }
    }

    /// The text of a story part (header, footer or notes) in this view.
    /// `part`: a number other than 0 that it has in both views.
    pub(crate) fn story_part(&self, xml: String, part: u32) -> String {
        if !may_delete_structure(&xml) {
            return xml;
        }
        // The caller parses the part itself and reports its errors.
        let Ok(document) = parse_guarded(&xml) else {
            return xml;
        };
        if !has_structural_deletion(document.root_element()) {
            drop(document);
            return xml;
        }
        let xml = SourceNames::of_part(part).name(&xml);
        match self {
            Self::Markup {
                structural_deletion,
            } => structural_deletion.set(true),
            Self::Final { .. } => {
                if let Ok(document) = parse_guarded(&xml) {
                    let mut out = String::with_capacity(xml.len());
                    Source { xml: &xml }.story_part(document.root_element(), &mut out);
                    return out;
                }
            }
        }
        xml
    }
}

/// The attribute that names a source element for `docx_model::origins`, in the
/// namespace of the prefix `xml`: that prefix is always bound, and a document
/// can have no such attribute of its own (Namespaces in XML 1.0 §3).
const SOURCE_NAME: &str = "_source";

/// The number of a source element, where its story has such numbers.
pub(crate) fn source_element(node: Node) -> Option<u64> {
    node.attribute((roxmltree::NS_XML_URI, SOURCE_NAME))?
        .parse()
        .ok()
}

/// Numbers the source elements that the places of content are made of:
/// paragraphs, sections and what gives runs. Both views read the same text, so
/// an element has the same number in both, and the number stays with it
/// wherever `Source` copies its start tag to.
pub(crate) struct SourceNames {
    last: u64,
}

impl SourceNames {
    /// The body is part 0.
    pub(crate) fn of_part(part: u32) -> Self {
        Self {
            last: u64::from(part) << 32,
        }
    }

    /// `xml` with a number on each of these elements. Names count without
    /// their prefix: on an element of another vocabulary it says nothing.
    pub(crate) fn name(&mut self, xml: &str) -> String {
        let mut out = String::with_capacity(xml.len() + xml.len() / 4);
        let mut rest = xml;
        while let Some(open) = rest.find('<') {
            let tag = &rest[open + 1..];
            let skipped = [("!--", "-->"), ("![CDATA[", "]]>")]
                .iter()
                .find(|(start, _)| tag.starts_with(start))
                .map(|(_, end)| tag.find(end).unwrap_or(tag.len()));
            let end = skipped.unwrap_or_else(|| {
                tag.find(|c: char| c.is_ascii_whitespace() || matches!(c, '>' | '/'))
                    .unwrap_or(tag.len())
            });
            let end = open + 1 + end;
            out.push_str(&rest[..end]);
            let name = rest[open + 1..end].rsplit(':').next().unwrap_or_default();
            if skipped.is_none()
                && matches!(
                    name,
                    "p" | "r" | "sectPr" | "fldSimple" | "oMath" | "oMathPara"
                )
            {
                self.last += 1;
                out.push_str(&format!(r#" xml:{SOURCE_NAME}="{}""#, self.last));
            }
            rest = &rest[end..];
        }
        out.push_str(rest);
        out
    }
}

#[cfg(test)]
thread_local! {
    /// How often `BlockElements::of` walked a text.
    pub(crate) static ELEMENT_WALKS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// Which of the elements that decide how a body block is read the block holds,
/// whatever their namespace. The questions are asked of every block in every
/// pass; the projector answers them from the names it reads anyway, so that no
/// pass searches the text of a block.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct BlockElements(u8);

impl BlockElements {
    /// `del` or `moveFrom`, the marks of a deletion.
    pub(crate) const DELETION: Self = Self(1);
    /// `moveFrom`, `moveTo` and their range marks.
    pub(crate) const MOVE: Self = Self(1 << 1);
    /// `fldChar`, `instrText` or `delInstrText`.
    pub(crate) const COMPLEX_FIELD: Self = Self(1 << 2);
    pub(crate) const SIMPLE_FIELD: Self = Self(1 << 3);
    pub(crate) const SECTION: Self = Self(1 << 4);
    pub(crate) const TEXT_BOX: Self = Self(1 << 5);
    pub(crate) const SHAPE_TYPE: Self = Self(1 << 6);
    /// `specVanish`, the mark of a style separator.
    pub(crate) const STYLE_SEPARATOR: Self = Self(1 << 7);

    pub(crate) fn named(local_name: &str) -> Self {
        match local_name {
            "del" => Self::DELETION,
            "fldChar" | "instrText" | "delInstrText" => Self::COMPLEX_FIELD,
            "fldSimple" => Self::SIMPLE_FIELD,
            "sectPr" => Self::SECTION,
            "txbxContent" => Self::TEXT_BOX,
            "shapetype" => Self::SHAPE_TYPE,
            "specVanish" => Self::STYLE_SEPARATOR,
            "moveFrom" => Self::DELETION.union(Self::MOVE),
            _ if local_name.starts_with("moveFrom") || local_name.starts_with("moveTo") => {
                Self::MOVE
            }
            _ => Self::default(),
        }
    }

    /// The elements of `xml`, a block that was written rather than read, from
    /// one walk over its start tags.
    pub(crate) fn of(xml: &[u8]) -> Self {
        #[cfg(test)]
        ELEMENT_WALKS.with(|walks| walks.set(walks.get() + 1));
        Self::in_tags(xml)
    }

    pub(crate) fn in_tags(xml: &[u8]) -> Self {
        xml.split(|byte| *byte == b'<')
            .skip(1)
            .filter_map(|tag| {
                let name = tag
                    .split(|byte| matches!(byte, b'>' | b'/' | b' ' | b'\t' | b'\r' | b'\n'))
                    .next()?;
                std::str::from_utf8(name.rsplit(|byte| *byte == b':').next()?).ok()
            })
            .fold(Self::default(), |found, name| {
                found.union(Self::named(name))
            })
    }

    pub(crate) const fn union(self, other: Self) -> Self {
        Self(self.0 | other.0)
    }

    /// Whether the block holds an element of `any`.
    pub(crate) fn hold(self, any: Self) -> bool {
        self.0 & any.0 != 0
    }
}

/// Whether `xml` can hold a deletion mark at all, for any prefix.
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

/// A page or column break, which splits its paragraph into blocks.
fn splits_blocks(node: Node) -> bool {
    named(node, "br") && matches!(attr_w(node, "type").as_deref(), Some("page" | "column"))
}

fn is_deleted_content(node: Node) -> bool {
    named(node, "del") || named(node, "moveFrom")
}

/// A child of a deleted run that is formatting or plain text.
fn is_text(node: Node) -> bool {
    [
        "rPr",
        "t",
        "delText",
        "tab",
        "br",
        "cr",
        "noBreakHyphen",
        "softHyphen",
        "lastRenderedPageBreak",
    ]
    .iter()
    .any(|name| named(node, name))
}

fn has_structural_deletion(root: Node) -> bool {
    root.descendants().any(|node| {
        (named(node, "p") && mark_is_deleted(node))
            || (named(node, "tr") && row_is_deleted(node))
            || (is_deleted_content(node) && node.descendants().any(splits_blocks))
    })
}

/// Whether a paragraph child of a dropped row only marks a place.
fn marks_a_place(node: Node) -> bool {
    is_deleted_content(node)
        || [
            "bookmarkStart",
            "bookmarkEnd",
            "commentRangeStart",
            "commentRangeEnd",
        ]
        .iter()
        .any(|name| named(node, name))
        || (named(node, "r") && child_w(node, "commentReference").is_some())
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
enum StoryEnd {
    /// Body, header, footer and text box.
    Ordinary,
    /// The `w:pPr` of the next cell's first paragraph; none in a last cell.
    Cell(Option<String>),
    Note,
}

/// The namespaces in scope at an element, by prefix.
type Scope = Vec<(Option<String>, String)>;

fn scope_of(element: Node) -> Scope {
    element
        .namespaces()
        .filter(|namespace| namespace.name() != Some("xml"))
        .map(|namespace| {
            (
                namespace.name().map(str::to_string),
                namespace.uri().to_string(),
            )
        })
        .collect()
}

fn lookup<'a>(scope: &'a Scope, prefix: Option<&str>) -> Option<&'a str> {
    scope
        .iter()
        .find(|(name, _)| name.as_deref() == prefix)
        .map(|(_, uri)| uri.as_str())
}

/// Elements that move to another paragraph. One scope serves all of them;
/// written on every element, the namespaces of a Word document would weigh far
/// more than the elements.
#[derive(Default)]
struct Moved {
    xml: String,
    scope: Scope,
}

impl Moved {
    fn is_empty(&self) -> bool {
        self.xml.is_empty()
    }

    fn push(&mut self, element: Node, source: &str) {
        if self.xml.is_empty() {
            self.scope = scope_of(element);
        }
        let same = element
            .namespaces()
            .filter(|namespace| namespace.name() != Some("xml"))
            .map(|namespace| (namespace.name(), namespace.uri()))
            .eq(self
                .scope
                .iter()
                .map(|(name, uri)| (name.as_deref(), uri.as_str())));
        if same {
            self.xml.push_str(source);
        } else {
            push_self_contained(&mut self.xml, element, source);
        }
    }

    fn append(&mut self, other: Moved) {
        if self.xml.is_empty() {
            *self = other;
        } else if self.scope == other.scope {
            self.xml.push_str(&other.xml);
        } else {
            self.xml.push_str(&other.into_children(&Scope::new(), None));
        }
    }

    /// The elements as children of an element with `scope`. Prefixes that are
    /// free there go to `declarations`, for that element's start tag; without
    /// one, each element declares its own namespaces.
    fn into_children(self, scope: &Scope, declarations: Option<&mut String>) -> String {
        let free = |prefix: &Option<String>| {
            declarations.is_some() && prefix.is_some() && lookup(scope, prefix.as_deref()).is_none()
        };
        let fits = lookup(scope, None) == lookup(&self.scope, None)
            && self
                .scope
                .iter()
                .all(|(prefix, uri)| free(prefix) || lookup(scope, prefix.as_deref()) == Some(uri));
        if fits {
            if let Some(declarations) = declarations {
                for (prefix, uri) in &self.scope {
                    if lookup(scope, prefix.as_deref()).is_none() {
                        push_declaration(declarations, prefix.as_deref(), uri);
                    }
                }
            }
            return self.xml;
        }
        let mut wrapped = String::from("<moved");
        for (prefix, uri) in &self.scope {
            push_declaration(&mut wrapped, prefix.as_deref(), uri);
        }
        wrapped.push('>');
        wrapped.push_str(&self.xml);
        wrapped.push_str("</moved>");
        let mut out = String::new();
        if let Ok(document) = parse_guarded(&wrapped) {
            for child in document.root_element().children() {
                push_self_contained(&mut out, child, &wrapped[child.range()]);
            }
        }
        out
    }
}

fn push_declaration(out: &mut String, prefix: Option<&str>, uri: &str) {
    let uri = escape_attribute(uri);
    match prefix {
        Some(prefix) => out.push_str(&format!(r#" xmlns:{prefix}="{uri}""#)),
        None => out.push_str(&format!(r#" xmlns="{uri}""#)),
    }
}

/// Paragraphs with a deleted mark, waiting for the paragraph they join.
#[derive(Default)]
struct Pending {
    /// Their content without `w:pPr`.
    content: Moved,
    shown: bool,
    /// The last such paragraph's `w:pPr`.
    properties: String,
    /// Its number (`source_element`), or that of the last one before a table.
    source: Option<u64>,
    /// Set by a paragraph, not by content carried over a table.
    paragraph: bool,
}

/// Whether `node` is a wrapper around blocks, rows or cells.
fn wraps_blocks(node: Node) -> bool {
    ["sdt", "sdtContent", "customXml"]
        .iter()
        .any(|name| named(node, name))
}

/// The cells of a row, or of a wrapper in it.
fn cells_of<'a, 'input>(node: Node<'a, 'input>, cells: &mut Vec<Node<'a, 'input>>) {
    for child in node.children() {
        if named(child, "tc") {
            cells.push(child);
        } else if wraps_blocks(child) {
            cells_of(child, cells);
        }
    }
}

/// The state of one story while its blocks pass in document order.
struct Story {
    end: StoryEnd,
    pending: Pending,
    /// Whether any paragraph or table has been written.
    has_block: bool,
    /// Whether the last block written ended a section.
    after_section: bool,
    /// The `w:sectPr` of the paragraphs joined.
    dropped_sections: Vec<String>,
    /// The first written paragraph's `w:pPr` (of a first table: its first
    /// cell's), read when this story is a cell before which kept text stands.
    first_properties: Option<String>,
    /// The page-breaking styles; only the body itself has pages to break.
    page_break_styles: Option<PageBreakStyles>,
}

impl Story {
    fn new(end: StoryEnd) -> Self {
        Self {
            end,
            pending: Pending::default(),
            has_block: false,
            after_section: false,
            dropped_sections: Vec::new(),
            first_properties: None,
            page_break_styles: None,
        }
    }

    fn wrote_paragraph(&mut self, properties: impl FnOnce() -> String) {
        self.has_block = true;
        self.after_section = false;
        if self.first_properties.is_none() {
            self.first_properties = Some(properties());
        }
    }

    /// Write what is left when no further block follows. `out` ends with the
    /// last block written; `scope`: the namespaces known at its last paragraph.
    fn finish(&mut self, out: &mut String, scope: &Scope) {
        let pending = std::mem::take(&mut self.pending);
        let empty = !self.has_block || self.after_section;
        let needs = match self.end {
            StoryEnd::Cell(_) => pending.paragraph,
            _ => pending.shown || (empty && pending.paragraph),
        };
        if !needs {
            if self.has_block && !pending.content.is_empty() {
                append_to_last_paragraph(out, pending.content.into_children(scope, None));
            }
            return;
        }
        let properties = match &self.end {
            StoryEnd::Ordinary => NO_SPACE_AFTER.to_string(),
            StoryEnd::Cell(next) => cell_end_properties(next.as_deref(), &pending.properties),
            StoryEnd::Note => pending.properties,
        };
        push_paragraph(out, &properties, pending.source, pending.content);
        self.wrote_paragraph(|| properties);
    }
}

/// `source`: the source paragraph whose mark this one ends with.
fn push_paragraph(out: &mut String, properties: &str, source: Option<u64>, content: Moved) {
    let source = source.map_or(String::new(), |source| {
        format!(r#" xml:{SOURCE_NAME}="{source}""#)
    });
    let scope = vec![(Some("w".to_string()), W_NS.to_string())];
    let mut declarations = String::new();
    let content = content.into_children(&scope, Some(&mut declarations));
    out.push_str(&format!(
        r#"<w:p{source} xmlns:w="{W_NS}"{declarations}>{properties}{content}</w:p>"#
    ));
}

/// Add `content` at the end of the paragraph that ends `out`: the last block,
/// or the last paragraph of the last cell where that is a table (every cell
/// ends with a paragraph, §17.4.65).
fn append_to_last_paragraph(out: &mut String, content: String) {
    let mut end = out.trim_end().len();
    while let Some(start) = out[..end].rfind('<') {
        let tag = &out[start..end];
        let name = tag
            .trim_start_matches(['<', '/'])
            .split(|c: char| c.is_ascii_whitespace() || c == '/' || c == '>')
            .next()
            .unwrap_or_default();
        let closes = tag.starts_with("</");
        match name.rsplit(':').next() {
            Some("p") if closes => return out.insert_str(start, &content),
            Some("p") => {
                if let Some(open) = tag.strip_suffix("/>") {
                    let grown = format!("{open}>{content}</{name}>");
                    out.replace_range(start..end, &grown);
                }
                return;
            }
            Some("tc" | "tr" | "tbl" | "sdtContent" | "sdt" | "customXml") if closes => {}
            _ if tag.ends_with("/>") => {}
            _ => return,
        }
        end = out[..start].trim_end().len();
    }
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
        story.finish(out, &Scope::new());
        out.push_str(&close);
    }

    /// An element that is no block: copied, with the stories in it resolved.
    fn nested(&self, node: Node, out: &mut String) {
        if !node.is_element() || !may_delete_structure(self.raw(node)) {
            out.push_str(self.raw(node));
            return;
        }
        if is_deleted_content(node) && node.descendants().any(splits_blocks) {
            self.without_breaks(node, out);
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

    /// An element that moves to another paragraph. The text of a deletion is
    /// not shown there, so one run with one character keeps its place: the
    /// deletions of thousands of paragraphs in a row become runs of one.
    fn place(&self, node: Node, out: &mut String) {
        if named(node, "ins") || named(node, "moveTo") {
            return self.rewrite(node, out, |child, out| self.place(child, out));
        }
        let mut content = node.descendants().filter(Node::is_element);
        let is_text = is_deleted_content(node)
            && node
                .children()
                .filter(Node::is_element)
                .all(|run| named(run, "r") && run.children().filter(Node::is_element).all(is_text))
            && content.any(|node| node.text().is_some_and(|text| !text.is_empty()));
        if !is_text {
            return self.nested(node, out);
        }
        let (open, close) = self.tags(node);
        let prefix = close[2..]
            .rsplit_once(':')
            .map_or(String::new(), |(prefix, _)| format!("{prefix}:"));
        out.push_str(&format!(
            "{open}<{prefix}r><{prefix}delText> </{prefix}delText></{prefix}r>{close}"
        ));
    }

    fn without_breaks(&self, node: Node, out: &mut String) {
        if splits_blocks(node) {
            return;
        }
        if node.has_children() {
            self.rewrite(node, out, |child, out| self.without_breaks(child, out));
        } else {
            out.push_str(self.raw(node));
        }
    }

    /// One child of a story, or of a wrapper around blocks.
    fn block(&self, node: Node, story: &mut Story, out: &mut String) {
        if named(node, "p") {
            self.paragraph(node, story, out);
        } else if named(node, "tbl") {
            self.table(node, story, out);
        } else if wraps_blocks(node) {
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
                self.place(child, &mut content);
                pending.content.push(child, &content);
                pending.shown |= is_shown(child);
            }
            pending.properties = self.properties(properties);
            pending.source = source_element(node);
            pending.paragraph = true;
            if let Some(section) = properties.and_then(|properties| child_w(properties, "sectPr")) {
                let mut own = String::new();
                push_self_contained(&mut own, section, self.raw(section));
                story.dropped_sections.push(own);
            }
            return;
        }
        let mut pending = std::mem::take(&mut story.pending);
        let breaks_page = story
            .page_break_styles
            .as_ref()
            .is_some_and(|styles| pending.shown && styles.break_before(properties));
        if breaks_page {
            let kept = properties_before_page_break(&self.properties(properties));
            push_paragraph(
                out,
                &kept,
                pending.source,
                std::mem::take(&mut pending.content),
            );
            story.wrote_paragraph(|| kept);
        }
        if pending.content.is_empty() {
            self.nested(node, out);
        } else {
            let (open, close) = self.tags(node);
            let mut declarations = String::new();
            let content = pending
                .content
                .into_children(&scope_of(node), Some(&mut declarations));
            out.push_str(&open[..open.len() - 1]);
            out.push_str(&declarations);
            out.push('>');
            if let Some(properties) = properties {
                out.push_str(self.raw(properties));
            }
            out.push_str(&content);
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
        let mut dropped = Moved::default();
        if may_delete_structure(self.raw(node)) {
            let mut rows = 0usize;
            self.rewrite(node, &mut table, |child, out| {
                self.row_level(child, &mut rows, &mut first_cell, &mut dropped, out)
            });
            if rows == 0 && !children_w_flat(node, "tr").is_empty() {
                story.pending.content.append(dropped);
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
            push_paragraph(out, &properties, pending.source, pending.content);
            story.wrote_paragraph(|| properties);
        }
        story.pending.paragraph = false;
        story.pending.content.append(dropped);
        out.push_str(&table);
        story.wrote_paragraph(|| first_cell.unwrap_or_default());
    }

    /// A child of a table, or of a wrapper around rows.
    fn row_level(
        &self,
        node: Node,
        rows: &mut usize,
        first_cell: &mut Option<String>,
        dropped: &mut Moved,
        out: &mut String,
    ) {
        if named(node, "tr") {
            if row_is_deleted(node) {
                let places = node
                    .descendants()
                    .filter(|child| child.parent().is_some_and(|parent| named(parent, "p")));
                for place in places.filter(|child| marks_a_place(*child)) {
                    let mut content = String::new();
                    self.place(place, &mut content);
                    dropped.push(place, &content);
                }
            } else {
                *rows += 1;
                // From the last cell on: the end of a cell reads the next one.
                let mut next = None;
                let mut sources = Vec::new();
                cells_of(node, &mut sources);
                let mut cells = HashMap::new();
                for cell in sources.into_iter().rev() {
                    let mut story = Story::new(StoryEnd::Cell(next));
                    let mut written = String::new();
                    self.story(cell, &mut story, &mut written);
                    next = Some(story.first_properties.unwrap_or_default());
                    cells.insert(cell.id(), written);
                }
                if first_cell.is_none() {
                    *first_cell = next;
                }
                self.rewrite(node, out, |child, out| self.cell_level(child, &cells, out));
            }
        } else if wraps_blocks(node) {
            self.rewrite(node, out, |child, out| {
                self.row_level(child, rows, first_cell, dropped, out)
            });
        } else {
            self.nested(node, out);
        }
    }

    /// A child of a row, or of a wrapper around cells. `cells`: the row's
    /// cells as written.
    fn cell_level(&self, node: Node, cells: &HashMap<NodeId, String>, out: &mut String) {
        if let Some(written) = cells.get(&node.id()) {
            out.push_str(written);
        } else if wraps_blocks(node) {
            self.rewrite(node, out, |child, out| self.cell_level(child, cells, out));
        } else {
            self.nested(node, out);
        }
    }
}

/// The children of the property element `source` (or nothing) without `dropped`.
fn push_properties(out: &mut String, source: &str, dropped: &[&str]) {
    if let Ok(document) = parse_guarded(source) {
        for child in document.root_element().children().filter(Node::is_element) {
            if !dropped.contains(&child.tag_name().name()) {
                push_self_contained(out, child, &source[child.range()]);
            }
        }
    }
}

/// The properties of the paragraph a cell keeps at its end. `next`: the
/// `w:pPr` (or nothing) it joins in the next cell; `own`: its own, which
/// gives the formatting of its mark.
fn cell_end_properties(next: Option<&str>, own: &str) -> String {
    let mut out = format!(r#"<w:pPr xmlns:w="{W_NS}">"#);
    match next {
        None => out.push_str(&format!(r#"<w:pStyle w:val="{CELL_END_STYLE_ID}"/>"#)),
        Some(next) => {
            push_properties(&mut out, next, &["numPr", "sectPr", "pPrChange", "rPr"]);
            out.push_str(NO_NUMBER);
        }
    }
    out.push_str("<w:rPr>");
    if let Ok(document) = parse_guarded(own) {
        if let Some(mark) = child_w(document.root_element(), "rPr") {
            let mut source = String::new();
            push_self_contained(&mut source, mark, &own[mark.range()]);
            let changes = ["del", "ins", "moveFrom", "moveTo", "rPrChange"];
            push_properties(&mut out, &source, &changes);
        }
    }
    out.push_str("</w:rPr></w:pPr>");
    out
}

/// The properties of kept text before a table: those of the table's first
/// paragraph (`source`, its `w:pPr` or nothing) without a list number, a
/// section or a space after.
fn properties_before_table(source: &str) -> String {
    let mut out = format!(r#"<w:pPr xmlns:w="{W_NS}">"#);
    push_properties(
        &mut out,
        source,
        &["numPr", "sectPr", "spacing", "pPrChange"],
    );
    out.push_str(NO_NUMBER);
    out.push_str(r#"<w:spacing w:after="0" w:afterAutospacing="0""#);
    if let Ok(document) = parse_guarded(source) {
        let spacing = child_w(document.root_element(), "spacing");
        for name in [
            "before",
            "beforeLines",
            "beforeAutospacing",
            "line",
            "lineRule",
        ] {
            if let Some(value) = spacing.and_then(|spacing| attr_w(spacing, name)) {
                out.push_str(&format!(r#" w:{name}="{}""#, escape_attribute(&value)));
            }
        }
    }
    out.push_str("/></w:pPr>");
    out
}

/// The properties of kept text that stays on the page before a page break:
/// those of the paragraph after the break (`source`, its `w:pPr` or nothing).
fn properties_before_page_break(source: &str) -> String {
    let mut out = format!(r#"<w:pPr xmlns:w="{W_NS}">"#);
    push_properties(
        &mut out,
        source,
        &["numPr", "sectPr", "pageBreakBefore", "pPrChange"],
    );
    out.push_str(NO_NUMBER);
    out.push_str(r#"<w:pageBreakBefore w:val="0"/></w:pPr>"#);
    out
}

/// The body blocks of one pass over `word/document.xml`, in the view the pass
/// builds. In the markup view it is the projector itself.
pub(crate) struct BodyBlocks<R: BufRead> {
    pub(crate) projector: DocumentBodyProjector<R>,
    names: Option<SourceNames>,
    resolved: Option<ResolvedBlocks>,
    /// A block read after a paragraph that it does not join.
    held: Option<ProjectedBodyBlock>,
    /// The projector's ordinals of the paragraphs that hold the next one.
    separated: Vec<usize>,
}

/// How a paragraph takes part in style separators.
#[derive(Default)]
struct SeparatorRole {
    /// It ends in one, a mark that never ends it for display (§17.3.2.36
    /// `w:specVanish`; Word writes it directly), and is not framed.
    ends_in_separator: bool,
    /// It can run on after one. A paragraph that starts a page or is framed
    /// cannot: the joined paragraph would lose that.
    runs_on: bool,
}

/// The role of the block. A paragraph that ends a section or has a deleted
/// mark has none.
fn separator_role(block: &ProjectedBodyBlock, styles: &StyleMap, after: bool) -> SeparatorRole {
    let none = SeparatorRole::default();
    let separator = block.elements.hold(BlockElements::STYLE_SEPARATOR);
    if block.local_name != "p"
        || !(separator || after)
        || block.elements.hold(BlockElements::SECTION)
    {
        return none;
    }
    let Ok(xml) = std::str::from_utf8(&block.xml) else {
        return none;
    };
    let Ok(document) = parse_guarded(xml) else {
        return none;
    };
    let paragraph = document.root_element();
    if mark_is_deleted(paragraph) {
        return none;
    }
    let properties = child_w(paragraph, "pPr");
    let ends_in_separator = separator
        && properties
            .and_then(|properties| child_w(properties, "rPr"))
            .and_then(|mark| bool_prop(mark, "specVanish"))
            == Some(true);
    if !(ends_in_separator || after) {
        return none;
    }
    let style = properties
        .and_then(|properties| child_w(properties, "pStyle"))
        .and_then(|style| attr_w(style, "val"));
    let mut resolved = styles.resolve_para(style.as_deref(), None).0;
    if let Some(properties) = properties {
        apply_para(&mut resolved, &parse_para_fmt(properties));
    }
    let framed = resolved.frame_pr.is_some();
    SeparatorRole {
        ends_in_separator: ends_in_separator && !framed,
        runs_on: !framed && resolved.page_break_before != Some(true),
    }
}

struct ResolvedBlocks {
    story: Story,
    ready: VecDeque<ProjectedBodyBlock>,
    /// The number of blocks written up to and with each source block.
    written_after: Vec<usize>,
    written: usize,
    source_finished: bool,
    /// Each with the number of blocks written before it.
    dropped_sections: Vec<(usize, String)>,
    /// Those of the source blocks since the last written one.
    loose_bookmarks: Vec<String>,
}

impl<R: BufRead> BodyBlocks<R> {
    pub(crate) fn new(projector: DocumentBodyProjector<R>, view: &RevisionView) -> Self {
        let page_break_styles = match view {
            RevisionView::Markup { .. } => None,
            RevisionView::Final { page_break_styles } => Some(page_break_styles),
        };
        Self {
            projector,
            names: None,
            held: None,
            separated: Vec::new(),
            resolved: page_break_styles.map(|styles| ResolvedBlocks {
                story: Story {
                    page_break_styles: Some(styles.clone()),
                    ..Story::new(StoryEnd::Ordinary)
                },
                ready: VecDeque::new(),
                written_after: Vec::new(),
                written: 0,
                source_finished: false,
                dropped_sections: Vec::new(),
                loose_bookmarks: Vec::new(),
            }),
        }
    }

    pub(crate) fn with_break_line_classification(mut self) -> Self {
        self.projector = self.projector.with_break_line_classification();
        self
    }

    /// Number the source elements (`SourceNames`).
    pub(crate) fn with_source_names(mut self) -> Self {
        self.names = Some(SourceNames::of_part(0));
        self
    }

    /// The next block of the projector, named.
    fn read_block(&mut self) -> Result<Option<ProjectedBodyBlock>, String> {
        let mut block = self.projector.next_block()?;
        if let (Some(names), Some(block)) = (&mut self.names, &mut block) {
            let xml = std::str::from_utf8(&block.xml)
                .map_err(|error| format!("projected block is not UTF-8: {error}"))?;
            block.xml = names.name(xml).into_bytes();
        }
        Ok(block)
    }

    /// The next block of the source. A paragraph that ends in a style
    /// separator holds the paragraphs that run on after it as its last
    /// children, for the parser to make one of them
    /// (`join_separated_paragraph`).
    fn next_source_block(
        &mut self,
        styles: &StyleMap,
    ) -> Result<Option<ProjectedBodyBlock>, String> {
        let block = match self.held.take() {
            Some(block) => Some(block),
            None => self.read_block()?,
        };
        let Some(mut block) = block else {
            return Ok(None);
        };
        let mut last = block.ordinal;
        let mut separated = separator_role(&block, styles, false).ends_in_separator;
        while separated {
            let Some(next) = self.read_block()? else {
                break;
            };
            let role = separator_role(&next, styles, true);
            let end = block.xml.iter().rposition(|byte| *byte == b'<');
            let (true, Some(end)) = (role.runs_on, end) else {
                self.held = Some(next);
                break;
            };
            self.separated.push(last);
            last = next.ordinal;
            block.elements = block.elements.union(next.elements);
            block.xml.splice(end..end, next.xml);
            block.loose_bookmarks.extend(next.loose_bookmarks);
            block.break_line_source = BreakLineSource::Unmeasured;
            block.bare_tail = false;
            separated = role.ends_in_separator;
        }
        let before = self.separated.partition_point(|at| *at < block.ordinal);
        block.ordinal -= before;
        block.source_ordinal = block.source_ordinal.map(|_| block.ordinal);
        Ok(Some(block))
    }

    pub(crate) fn next_block(
        &mut self,
        styles: &StyleMap,
    ) -> Result<Option<ProjectedBodyBlock>, String> {
        let block = self.take_next_block(styles)?;
        #[cfg(test)]
        block.iter().for_each(ProjectedBodyBlock::assert_elements);
        Ok(block)
    }

    fn take_next_block(&mut self, styles: &StyleMap) -> Result<Option<ProjectedBodyBlock>, String> {
        loop {
            // The last block waits: the end of the body may add to it.
            if let Some(resolved) = self.resolved.as_mut() {
                if resolved.source_finished || resolved.ready.len() > 1 {
                    return Ok(resolved.ready.pop_front());
                }
            }
            let block = self.next_source_block(styles)?;
            let Some(resolved) = self.resolved.as_mut() else {
                return Ok(block);
            };
            match block {
                Some(block) => resolved.accept(block)?,
                None => {
                    resolved.source_finished = true;
                    resolved.finish(0)?;
                }
            }
        }
    }

    /// The `w:sectPr` of every paragraph joined before the block just returned
    /// and not taken yet. Its break is gone, but a later section without its
    /// own header or footer still inherits the ones it names (§17.10.1), as in
    /// the markup view.
    pub(crate) fn take_dropped_sections(&mut self) -> Vec<String> {
        let Some(resolved) = self.resolved.as_mut() else {
            return Vec::new();
        };
        let returned = resolved.written - resolved.ready.len();
        let passed = resolved
            .dropped_sections
            .partition_point(|(before, _)| *before < returned);
        resolved
            .dropped_sections
            .drain(..passed)
            .map(|(_, section)| section)
            .collect()
    }

    pub(crate) fn plan(&self) -> Result<DocumentBodyPlan, String> {
        let mut plan = self.projector.plan()?;
        // A joined paragraph ends where its last one does.
        for at in self.separated.iter().rev() {
            plan.cover_break_after.remove(*at);
        }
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
    fn accept(&mut self, mut block: ProjectedBodyBlock) -> Result<(), String> {
        self.loose_bookmarks.append(&mut block.loose_bookmarks);
        let xml = std::str::from_utf8(&block.xml)
            .map_err(|error| format!("projected block is not UTF-8: {error}"))?;
        let may_delete = block.elements.hold(BlockElements::DELETION);
        let waits = !self.story.pending.content.is_empty() || self.story.pending.paragraph;
        if !may_delete && !waits {
            if block.local_name != "sectPr" {
                self.story.has_block = true;
                self.story.after_section =
                    block.local_name == "p" && block.elements.hold(BlockElements::SECTION);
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
        let mut out = String::new();
        Source { xml }.block(root, &mut self.story, &mut out);
        let before = self.written;
        let sections = self.story.dropped_sections.drain(..);
        self.dropped_sections
            .extend(sections.map(|section| (before, section)));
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
        let mut last = self.ready.pop_back();
        if let Some(block) = &last {
            out = String::from_utf8(block.xml.clone())
                .map_err(|error| format!("projected block is not UTF-8: {error}"))?;
        }
        let written = out.len();
        let mut scope = Scope::new();
        if !self.story.pending.content.is_empty() {
            // `out` is empty where the body has no block before its end. The
            // last paragraph is not one of a text box in it.
            if let Ok(document) = parse_guarded(&out) {
                let mut paragraphs = document.descendants().filter(|node| {
                    named(*node, "p") && !node.ancestors().skip(1).any(|parent| named(parent, "p"))
                });
                scope = paragraphs.next_back().map(scope_of).unwrap_or_default();
            }
        }
        self.story.finish(&mut out, &scope);
        if let Some(block) = last.as_mut() {
            // Either the paragraph grew or a new one follows it.
            if !out.as_bytes().starts_with(&block.xml) {
                block.xml = std::mem::take(&mut out).into_bytes();
                block.elements = BlockElements::of(&block.xml);
                block.source_ordinal = None;
                block.break_line_source = BreakLineSource::Unmeasured;
                block.bare_tail = false;
            } else {
                out.drain(..written);
            }
        }
        self.ready.extend(last);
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
            let xml = wrapped[node.range()].as_bytes().to_vec();
            self.push(ProjectedBodyBlock {
                ordinal: 0,
                source_offset,
                source_ordinal: None,
                local_name: node.tag_name().name().to_string(),
                elements: BlockElements::of(&xml),
                xml,
                break_line_source: BreakLineSource::Unmeasured,
                bare_tail: false,
                loose_bookmarks: Vec::new(),
            });
        }
        Ok(())
    }

    fn push(&mut self, mut block: ProjectedBodyBlock) {
        block.ordinal = self.written;
        block.loose_bookmarks = std::mem::take(&mut self.loose_bookmarks);
        self.written += 1;
        self.ready.push_back(block);
    }
}

#[cfg(test)]
mod tests {
    use super::{BlockElements, ELEMENT_WALKS};
    use crate::parser::{open_zip, parse_final_view, DocxViewsCursor, StreamedUnit};
    use serde_json::Value;

    #[test]
    fn blocks_read_from_the_source_are_not_walked_for_their_elements() {
        let walks = |count: u32| {
            let body: String = (0..count).map(|i| p(i, "", &run("text"))).collect();
            ELEMENT_WALKS.with(|walks| walks.set(0));
            views(&body);
            ELEMENT_WALKS.with(std::cell::Cell::get)
        };
        assert_eq!(walks(80), walks(40));
    }

    #[test]
    fn block_elements_are_found_by_local_name_in_start_tags_only() {
        let of = |xml: &str| BlockElements::of(xml.as_bytes());
        for (xml, element) in [
            ("<w:p><w:del w:id='1'/></w:p>", BlockElements::DELETION),
            ("<p><del>", BlockElements::DELETION),
            ("<x:moveFrom\n/>", BlockElements::DELETION),
            ("<x:moveFrom/>", BlockElements::MOVE),
            ("<w:moveToRangeStart w:id='1'/>", BlockElements::MOVE),
            ("<w:fldChar/>", BlockElements::COMPLEX_FIELD),
            ("<w:instrText>", BlockElements::COMPLEX_FIELD),
            ("<w:delInstrText>", BlockElements::COMPLEX_FIELD),
            ("<w:fldSimple w:instr='a:b'>", BlockElements::SIMPLE_FIELD),
            ("<w:pPr><w:sectPr/></w:pPr>", BlockElements::SECTION),
            ("<w:txbxContent>", BlockElements::TEXT_BOX),
            ("<v:shapetype id='a'/>", BlockElements::SHAPE_TYPE),
            ("<w:specVanish/>", BlockElements::STYLE_SEPARATOR),
        ] {
            assert!(of(xml).hold(element), "{xml}");
        }
        assert!(!of("<w:moveFromRangeStart/>").hold(BlockElements::DELETION));
        let none = "<w:p a:del='sectPr'><w:delText>w:del fldChar sectPr</w:delText></w:p><";
        assert_eq!(of(none), BlockElements::default());
        assert_eq!(of("<"), BlockElements::default());
    }

    const DEL: &str = r#"<w:rPr><w:del w:id="1" w:author="A"/></w:rPr>"#;
    const STYLES: &str = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:pPr><w:ind w:left="200"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="B"><w:basedOn w:val="Normal"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="S"><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="400"/></w:pPr></w:style></w:styles>"#;
    const NUMBERING: &str = r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>"#;
    const LIST: &str = r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>"#;

    fn run(text: &str) -> String {
        format!("<w:r><w:t>{text}</w:t></w:r>")
    }

    fn deleted(text: &str) -> String {
        format!(r#"<w:del w:id="2" w:author="A"><w:r><w:delText>{text}</w:delText></w:r></w:del>"#)
    }

    /// A paragraph with a left indent, which tells whose properties it has.
    fn p(indent: u32, properties: &str, content: &str) -> String {
        format!(
            r#"<w:p><w:pPr>{properties_before}<w:ind w:left="{indent}"/>{properties_after}</w:pPr>{content}</w:p>"#,
            properties_before = if properties == DEL { "" } else { properties },
            properties_after = if properties == DEL { DEL } else { "" },
        )
    }

    /// A wholly deleted paragraph.
    fn gone(text: &str) -> String {
        p(9000, DEL, &deleted(text))
    }

    fn row(properties: &str, content: &str) -> String {
        format!("<w:tr>{properties}<w:tc>{content}</w:tc></w:tr>")
    }

    fn table(rows: &str) -> String {
        format!(r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>{rows}</w:tbl>"#)
    }

    const DELETED_ROW: &str = r#"<w:trPr><w:del w:id="3" w:author="A"/></w:trPr>"#;

    struct Views {
        markup: Value,
        finished: Option<Value>,
        /// What stands elsewhere in the markup view (`docx_model::origins`).
        places: Value,
        /// The final view's blocks sent as references.
        unchanged: usize,
        markdown: String,
    }

    fn package(body: &str, parts: &[(&str, &str, &str)]) -> Vec<u8> {
        use std::io::Write;
        let mut bytes = Vec::new();
        let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut bytes));
        crate::parser::write_test_content_types(&mut writer);
        let mut relationships = String::new();
        let mut put = |name: &str, content: &str| {
            writer
                .start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            writer.write_all(content.as_bytes()).unwrap();
        };
        let all = [
            ("styles", "styles", STYLES),
            ("numbering", "numbering", NUMBERING),
        ];
        for (kind, name, content) in all.iter().chain(parts) {
            relationships.push_str(&format!(r#"<Relationship Id="r_{name}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{name}.xml"/>"#));
            put(&format!("word/{name}.xml"), content);
        }
        put(
            "word/document.xml",
            &format!(
                r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}</w:body></w:document>"#
            ),
        );
        put(
            "word/_rels/document.xml.rels",
            &format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>"#
            ),
        );
        writer.finish().unwrap();
        bytes
    }

    /// The final view without what the markup view's passes found.
    fn parsed_again(bytes: Vec<u8>) -> Value {
        let mut document = parse_final_view(&mut open_zip(bytes).unwrap()).unwrap();
        document.revisions = Vec::new();
        document.diagnostics = Vec::new();
        without_offsets(serde_json::to_value(document).unwrap())
    }

    /// A nested table's sequence and an anchor are named by their offsets in the
    /// text they were read from, which is longer where the source elements have
    /// numbers.
    fn without_offsets(mut value: Value) -> Value {
        match &mut value {
            Value::Object(fields) => {
                for name in ["logicalSequenceId", "__anchorOccurrenceId", "occurrenceId"] {
                    fields.remove(name);
                }
                for field in fields.values_mut() {
                    *field = without_offsets(field.take());
                }
            }
            Value::Array(items) => {
                for item in items {
                    *item = without_offsets(item.take());
                }
            }
            _ => {}
        }
        value
    }

    fn views_with(body: &str, parts: &[(&str, &str, &str)], room: u64) -> Views {
        let bytes = package(body, parts);
        let mut zip = open_zip(bytes.clone()).unwrap();
        let mut cursor = DocxViewsCursor::start(&mut zip)
            .map_err(|_| "start")
            .unwrap();
        let (mut markup, mut finished) = (Vec::new(), Vec::new());
        let mut finished_document = None;
        let mut places = Value::Null;
        let mut unchanged = 0;
        let markup = loop {
            let unit = match cursor.next_unit(&mut zip, room).unwrap() {
                StreamedUnit::Unit(unit) => serde_json::to_value(unit).unwrap(),
                StreamedUnit::Serialized { json, .. } => serde_json::from_slice(&json).unwrap(),
            };
            let body = || unit["body"].as_array().unwrap().iter().cloned();
            match unit["kind"].as_str().unwrap() {
                "body" => markup.extend(body()),
                "finalViewBody" => finished.extend(body()),
                "finalViewUnchanged" => {
                    let number = |name: &str| unit[name].as_u64().unwrap() as usize;
                    let start = number("start");
                    unchanged += number("count");
                    finished.extend_from_slice(&markup[start..start + number("count")]);
                }
                "finalViewComplete" => {
                    let mut document = unit["document"].clone();
                    document["body"] = std::mem::take(&mut finished).into();
                    finished_document = Some(document);
                    places = unit["places"].clone();
                }
                "complete" => {
                    let mut document = unit["document"].clone();
                    document["body"] = markup.into();
                    break document;
                }
                kind => panic!("{kind}"),
            }
        };
        if let Some(finished) = &finished_document {
            let finished = without_offsets(finished.clone());
            assert_eq!(finished, parsed_again(bytes.clone()));
        }
        let markdown = crate::render_markdown_from_zip(&mut open_zip(bytes).unwrap()).unwrap();
        Views {
            markup,
            finished: finished_document,
            places,
            unchanged,
            markdown,
        }
    }

    fn views(body: &str) -> Views {
        views_with(body, &[], u64::MAX)
    }

    /// `indent:number text` of each paragraph, `[rows]` of each table. Runs of
    /// a deletion, which layout omits, are left out.
    fn outline(blocks: &Value) -> Vec<String> {
        blocks
            .as_array()
            .unwrap()
            .iter()
            .map(|block| match block["type"].as_str().unwrap() {
                "paragraph" => {
                    let text: String = block["runs"]
                        .as_array()
                        .unwrap()
                        .iter()
                        .filter(|run| run["revision"]["kind"] != "deletion")
                        .filter_map(|run| run["text"].as_str())
                        .collect();
                    let number = block["numbering"]["text"].as_str().unwrap_or_default();
                    format!("{}:{number} {text}", block["indentLeft"])
                }
                "table" => {
                    let rows: Vec<String> = block["rows"]
                        .as_array()
                        .unwrap()
                        .iter()
                        .flat_map(|row| row["cells"].as_array().unwrap())
                        .map(|cell| outline(&cell["content"]).join(","))
                        .collect();
                    format!("[{}]", rows.join("|"))
                }
                kind => kind.to_string(),
            })
            .collect()
    }

    fn final_outline(body: &str) -> Vec<String> {
        outline(&views(body).finished.expect("a final view")["body"])
    }

    #[test]
    fn a_document_without_structural_deletion_has_one_model() {
        // A deleted run and a mark that stays need no second model.
        let body = p(100, "", &(run("a") + &deleted("b"))) + &p(200, "", &run("c"));
        assert!(views(&body).finished.is_none());
    }

    /// §17.3.2.36 and word-style-separator-paragraph.
    #[test]
    fn a_style_separator_makes_one_paragraph_of_two() {
        let mark = r#"<w:rPr><w:vanish/><w:specVanish/></w:rPr>"#;
        let head = format!(
            r#"<w:p><w:pPr><w:keepNext/>{LIST}<w:spacing w:before="100" w:after="200"/><w:ind w:left="300"/><w:jc w:val="both"/><w:outlineLvl w:val="1"/>{mark}</w:pPr>{}</w:p>"#,
            run("Head.")
        );
        let rest = format!(
            r#"<w:p><w:pPr><w:spacing w:before="400" w:after="60" w:line="480" w:lineRule="auto"/><w:ind w:left="900"/></w:pPr>{}</w:p>"#,
            run(" Text") + &deleted("x")
        );
        let after = p(500, "", &run("after"));
        let one = views(&(head.clone() + &rest + &after));
        let body = &one.markup["body"];
        assert_eq!(outline(body), ["15.0:1. Head. Text", "25.0: after"]);
        let joined = &body[0];
        assert_eq!(joined["spaceBefore"], 5.0);
        assert_eq!(joined["spaceAfter"], 3.0);
        assert_eq!(joined["lineSpacing"]["value"], 2.0);
        assert_eq!(joined["alignment"], "justify");
        assert_eq!(
            joined["__headingParts"],
            serde_json::json!([{ "end": 1, "level": 1 }, { "end": 3 }])
        );
        assert!(joined.get("keepNext").is_none());
        assert!(joined.get("markVanish").is_none());
        assert_eq!(joined["__runRevisions"][2]["kind"], "deletion");
        assert_eq!(one.markdown.trim(), "## Head.\n\nText\n\nafter");
        // Nothing to join: a table, or the end of the body.
        let cells = table(&row("", &p(200, "", &run("b"))));
        assert_eq!(
            outline(&views(&(head.clone() + &cells)).markup["body"]),
            ["15.0:1. Head.", "[10.0: b]"]
        );
        assert_eq!(outline(&views(&head).markup["body"]), ["15.0:1. Head."]);
        // The blocks after a joined one keep their place, in both views.
        let changed = p(100, DEL, &run("x")) + &p(200, "", &run("y"));
        let two = views(&(head + &rest + &after + &changed + &after));
        assert_eq!(
            outline(&two.finished.unwrap()["body"]),
            [
                "15.0:1. Head. Text",
                "25.0: after",
                "10.0: xy",
                "25.0: after"
            ]
        );
    }

    /// Three headings on one line keep their levels, and a number behind a
    /// separator is not shown; a paragraph with a page break before or a frame
    /// starts its own.
    #[test]
    fn style_separators_chain_and_leave_out_what_one_paragraph_cannot_hold() {
        let head = |indent: u32, level: u32, extra: &str, text: &str| {
            format!(
                r#"<w:p><w:pPr>{extra}<w:ind w:left="{indent}"/><w:outlineLvl w:val="{level}"/><w:rPr><w:specVanish/></w:rPr></w:pPr>{}</w:p>"#,
                run(text)
            )
        };
        let after = p(500, "", &run("after"));
        let chain = head(100, 0, "", "One.")
            + &head(200, 1, "", " Two.")
            + &p(300, "", &run(" Text"))
            + &after;
        let joined = views(&chain);
        assert_eq!(
            outline(&joined.markup["body"]),
            ["5.0: One. Two. Text", "25.0: after"]
        );
        assert_eq!(
            joined.markup["body"][0]["__headingParts"],
            serde_json::json!([
                { "end": 1, "level": 0 }, { "end": 2, "level": 1 }, { "end": 3 }
            ])
        );
        assert_eq!(joined.markdown.trim(), "# One.\n\n## Two.\n\nText\n\nafter");
        let alone = |extra: &str| {
            let body = head(100, 0, "", "One.") + &head(200, 1, extra, "Two.") + &after;
            outline(&views(&body).markup["body"])
        };
        assert_eq!(
            alone("<w:pageBreakBefore/>"),
            ["5.0: One.", "10.0: Two.after"]
        );
        assert_eq!(
            alone(r#"<w:framePr w:w="900"/>"#),
            ["5.0: One.", "10.0: Two.", "25.0: after"]
        );
        assert_eq!(alone(LIST), ["5.0: One.Two.after"]);
        let framed = head(100, 0, r#"<w:framePr w:w="900"/>"#, "One.") + &after;
        assert_eq!(
            outline(&views(&framed).markup["body"]),
            ["5.0: One.", "25.0: after"]
        );
    }

    #[test]
    fn a_deleted_mark_joins_the_next_paragraph_and_takes_its_properties() {
        let body = p(100, DEL, &run("a")) + &p(200, DEL, &run("b")) + &p(300, "", &run("c"));
        let views = views(&body);
        assert_eq!(outline(&views.finished.unwrap()["body"]), ["15.0: abc"]);
        assert_eq!(
            outline(&views.markup["body"]),
            ["5.0: a", "10.0: b", "15.0: c"]
        );
        assert_eq!(views.markdown.trim(), "abc");
    }

    #[test]
    fn a_block_that_no_deletion_changes_is_sent_as_a_reference() {
        let item =
            |mark: &str, text: &str| format!("<w:p><w:pPr>{LIST}{mark}</w:pPr>{}</w:p>", run(text));
        let plain = p(100, "", &run("a")) + &table(&row("", &p(100, "", &run("b"))));
        let field = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p><w:p><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>"#;
        let ends =
            r#"<w:p><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
        let changed = item(DEL, "x") + &p(200, "", &run("y"));
        for (body, unchanged) in [
            (plain.clone() + &item("", "1") + &changed + &plain, 5),
            // The labels after a deleted one are others.
            (
                item("", "1") + &changed + &item("", "2") + &item("", "3"),
                1,
            ),
            // Blocks in an open field.
            (
                field.to_string() + &p(0, "", &run("z")) + ends + &changed + &plain,
                2,
            ),
        ] {
            assert_eq!(views(&body).unchanged, unchanged, "{body}");
        }
    }

    #[test]
    fn kept_text_stays_before_a_page_break() {
        let breaks = "<w:pageBreakBefore/>";
        let next = |properties: &str| p(100, DEL, &run("a")) + &p(200, properties, &run("b"));
        let pages = |body: &str| {
            let blocks = views(body).finished.unwrap()["body"].clone();
            let starts = |block: &Value| block["pageBreakBefore"] == true;
            let blocks = blocks.as_array().unwrap();
            blocks.iter().map(starts).collect::<Vec<_>>()
        };
        let list = format!("{LIST}{breaks}");
        for (properties, number) in [
            (breaks, ""),
            (r#"<w:pStyle w:val="B"/>"#, ""),
            (&list, "1."),
        ] {
            let body = next(properties);
            let expected = ["10.0: a".to_string(), format!("10.0:{number} b")];
            assert_eq!(final_outline(&body), expected);
            assert_eq!(pages(&body), [false, true]);
        }
        let off = r#"<w:pStyle w:val="B"/><w:pageBreakBefore w:val="0"/>"#;
        assert_eq!(final_outline(&next(off)), ["10.0: ab"]);
        // Nothing shown is kept, and a cell has no pages.
        let nothing = gone("a") + &p(200, breaks, &run("b"));
        assert_eq!(final_outline(&nothing), ["10.0: b"]);
        let cell = table(&row("", &next(breaks))) + "<w:p/>";
        assert_eq!(final_outline(&cell), ["[10.0: ab]", "10.0: "]);
    }

    #[test]
    fn a_moved_away_mark_joins_and_a_kept_mark_keeps_its_empty_paragraph() {
        let moved = r#"<w:p><w:pPr><w:rPr><w:moveFrom w:id="1" w:author="A"/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>"#;
        let body = moved.to_string() + &p(100, "", &run("b")) + &p(200, "", &deleted("c"));
        assert_eq!(final_outline(&body), ["5.0: ab", "10.0: "]);
    }

    #[test]
    fn deleted_list_items_do_not_count_in_the_final_view_only() {
        let item =
            |mark: &str, content: &str| format!("<w:p><w:pPr>{LIST}{mark}</w:pPr>{content}</w:p>");
        let body: String = (0..60)
            .map(|_| item(DEL, &deleted("x")))
            .collect::<String>()
            + &item("", &run("kept"));
        let views = views(&body);
        let blocks = views.finished.unwrap()["body"].clone();
        assert_eq!(blocks.as_array().unwrap().len(), 1);
        assert_eq!(blocks[0]["numbering"]["text"], "1.");
        assert_eq!(views.markup["body"][60]["numbering"]["text"], "61.");
        assert_eq!(views.markup["revisions"].as_array().unwrap().len(), 120);
    }

    #[test]
    fn a_section_break_on_a_deleted_mark_disappears() {
        let section = r#"<w:sectPr><w:pgSz w:w="4000" w:h="4000"/></w:sectPr>"#;
        let body = format!(
            r#"<w:p><w:pPr>{DEL}{section}</w:pPr>{}</w:p>{}<w:sectPr><w:pgSz w:w="6000" w:h="6000"/></w:sectPr>"#,
            run("a"),
            p(100, "", &run("b"))
        );
        let views = views(&body);
        assert_eq!(outline(&views.finished.unwrap()["body"]), ["5.0: ab"]);
        assert_eq!(outline(&views.markup["body"]).len(), 3);
    }

    #[test]
    fn kept_text_before_a_table_takes_the_first_cell_paragraph_without_its_number() {
        let first = format!(
            r#"<w:p><w:pPr>{LIST}<w:spacing w:before="40" w:after="60"/><w:ind w:left="300"/></w:pPr>{}</w:p>"#,
            run("cell")
        );
        let body = p(100, DEL, &run("a")) + &table(&row("", &first)) + &p(200, "", &run("b"));
        let blocks = views(&body).finished.unwrap()["body"].clone();
        assert_eq!(outline(&blocks), ["15.0: a", "[15.0:1. cell]", "10.0: b"]);
        assert_eq!(blocks[0]["spaceBefore"], 2.0);
        assert_eq!(blocks[0]["spaceAfter"], 0.0);
        let body = gone("a") + &table(&row("", &first)) + &p(200, "", &run("b"));
        assert_eq!(final_outline(&body), ["[15.0:1. cell]", "10.0: b"]);
    }

    #[test]
    fn a_cell_keeps_a_paragraph_without_the_default_style_properties() {
        let body = table(
            &(row("", &(p(100, "", &run("a")) + &gone("b"))) + &row("", &p(100, DEL, &run("c")))),
        ) + &p(200, "", "");
        assert_eq!(final_outline(&body), ["[5.0: a,0.0: |0.0: c]", "10.0: "]);
    }

    #[test]
    fn the_body_end_keeps_text_in_the_default_style_and_drops_deleted_paragraphs() {
        assert_eq!(
            final_outline(&(p(100, "", &run("a")) + &gone("b"))),
            ["5.0: a"]
        );
        assert_eq!(
            final_outline(&(p(100, "", &run("a")) + &p(300, DEL, &run("b")))),
            ["5.0: a", "10.0: b"]
        );
        // Library policy: the story does not become empty.
        assert_eq!(final_outline(&gone("a")), ["10.0: "]);
    }

    #[test]
    fn a_deleted_page_break_does_not_split_its_paragraph() {
        let deleted_break =
            r#"<w:del w:id="2" w:author="A"><w:r><w:br w:type="page"/></w:r></w:del>"#;
        let body = p(100, "", &(run("a") + deleted_break + &run("b")));
        let views = views(&body);
        assert_eq!(outline(&views.finished.unwrap()["body"]), ["5.0: ab"]);
        assert_eq!(
            outline(&views.markup["body"]),
            ["5.0: a", "pageBreak", "5.0: b"]
        );
    }

    #[test]
    fn deletions_of_dropped_rows_and_last_paragraphs_keep_a_place() {
        let deletions = |block: &Value| {
            block["runs"]
                .as_array()
                .unwrap()
                .iter()
                .filter(|run| run["revision"]["kind"] == "deletion")
                .map(|run| run["text"].as_str().unwrap().to_string())
                .collect::<Vec<_>>()
        };
        let body = table(&row(
            DELETED_ROW,
            &p(100, DEL, &(deleted("x") + &run("live"))),
        )) + &p(200, "", &run("a"))
            + &gone("y")
            + "<w:sectPr/>";
        let blocks = views(&body).finished.unwrap()["body"].clone();
        assert_eq!(outline(&blocks), ["10.0: a"]);
        assert_eq!(deletions(&blocks[0]), [" ", " "]);
    }

    #[test]
    fn kept_text_before_a_table_keeps_the_indent_of_the_style_of_its_cell() {
        let body = p(300, DEL, &run("t")) + &table(&row("", "<w:p/>"));
        assert_eq!(final_outline(&body), ["10.0: t", "[10.0: ]"]);
    }

    #[test]
    fn deleted_rows_and_a_table_without_rows_disappear() {
        let kept = row("", &p(100, "", &run("a")));
        let lost = row(DELETED_ROW, &p(100, "", &run("b")));
        let end = p(200, "", "");
        let views = views(&(table(&(kept.clone() + &lost)) + &end));
        assert_eq!(
            outline(&views.finished.unwrap()["body"]),
            ["[5.0: a]", "10.0: "]
        );
        assert_eq!(
            outline(&views.markup["body"]),
            ["[5.0: a|5.0: b]", "10.0: "]
        );
        let body = p(100, DEL, &run("x")) + &table(&lost) + &p(200, "", &run("y"));
        assert_eq!(final_outline(&body), ["10.0: xy"]);
    }

    #[test]
    fn headers_and_notes_are_resolved_too() {
        const NS: &str =
            r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
        let header = format!(
            "<w:hdr {NS}>{}{}</w:hdr>",
            gone("x"),
            p(100, DEL, &run("h"))
        );
        let notes = format!(
            r#"<w:footnotes {NS}><w:footnote w:id="1">{}{}</w:footnote></w:footnotes>"#,
            p(100, DEL, &run("n")),
            gone("x")
        );
        let body = format!(
            r#"{}<w:sectPr><w:headerReference w:type="default" r:id="r_header1"/></w:sectPr>"#,
            p(100, "", r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#)
        );
        let views = views_with(
            &body,
            &[
                ("header", "header1", &header),
                ("footnotes", "footnotes", &notes),
            ],
            u64::MAX,
        );
        let finished = views.finished.unwrap();
        let header = &finished["headers"]["default"]["body"];
        assert_eq!(outline(header), ["10.0: h"]);
        assert_eq!(header[0]["spaceAfter"], 0.0);
        assert_eq!(
            finished["footnotes"][0]["content"]
                .as_array()
                .unwrap()
                .len(),
            1
        );
        assert_eq!(
            views.markup["footnotes"][0]["content"]
                .as_array()
                .unwrap()
                .len(),
            2
        );
    }

    #[test]
    fn a_dropped_section_gives_its_header_to_later_sections_only() {
        const NS: &str =
            r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;
        let header = format!("<w:hdr {NS}>{}</w:hdr>", p(100, "", &run("h")));
        let section = |references: &str| format!("<w:sectPr>{references}</w:sectPr>");
        let ends = |mark: &str, references: &str| {
            format!("<w:p><w:pPr>{mark}{}</w:pPr></w:p>", section(references))
        };
        let body = ends("", "")
            + &ends(
                DEL,
                r#"<w:headerReference w:type="default" r:id="r_header1"/>"#,
            )
            + &ends("", "")
            + &section("");
        let finished = views_with(&body, &[("header", "header1", &header)], u64::MAX)
            .finished
            .unwrap();
        let headers: Vec<bool> = finished["body"]
            .as_array()
            .unwrap()
            .iter()
            .filter(|block| block["type"] == "sectionBreak")
            .map(|block| block["headers"]["default"].is_object())
            .collect();
        assert_eq!(headers, [false, true]);
    }

    #[test]
    fn the_end_of_a_cell_joins_the_next_cell_of_its_row() {
        let sized = |indent: u32, size: u32, content: &str| {
            format!(
                r#"<w:p><w:pPr>{LIST}<w:ind w:left="{indent}"/><w:rPr><w:del w:id="1" w:author="A"/><w:sz w:val="{size}"/></w:rPr></w:pPr>{content}</w:p>"#
            )
        };
        let cells = |contents: &[String]| {
            let cells: String = contents
                .iter()
                .map(|content| format!("<w:tc>{content}</w:tc>"))
                .collect();
            let finished = views(&table(&format!("<w:tr>{cells}</w:tr>")))
                .finished
                .unwrap();
            let cells = finished["body"][0]["rows"][0]["cells"]
                .as_array()
                .unwrap()
                .clone();
            cells
                .iter()
                .map(|cell| {
                    let last = cell["content"].as_array().unwrap().last().unwrap();
                    assert!(last["numbering"].is_null());
                    (
                        last["indentLeft"].as_f64().unwrap(),
                        last["defaultFontSize"].as_f64(),
                    )
                })
                .collect::<Vec<_>>()
        };
        let next = p(700, "", &run("n"));
        let nested = table(&row("", &next));
        // The next cell's first paragraph, also inside a nested table.
        let two = sized(400, 36, &deleted("x")) + &sized(500, 44, &run("kept"));
        for second in [next.clone(), nested + &p(100, "", "")] {
            assert_eq!(cells(&[two.clone(), second])[0], (35.0, Some(22.0)));
        }
        // A next cell without a kept mark passes the join on.
        let gone = sized(400, 36, &deleted("x"));
        let passed = cells(&[gone.clone(), gone.clone(), next]);
        assert_eq!([passed[0].0, passed[1].0], [35.0, 35.0]);
        // The indent of the default style stays.
        assert_eq!(cells(&[gone.clone(), "<w:p/>".to_string()])[0].0, 10.0);
        // The end of the row: the document defaults.
        assert_eq!(cells(&[gone.clone(), gone]), [(0.0, Some(18.0)); 2]);
    }

    #[test]
    fn a_dropped_section_in_a_content_control_gives_its_header_too() {
        let header = r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p/></w:hdr>"#;
        let body = format!(
            r#"<w:sdt><w:sdtContent><w:p><w:pPr>{DEL}<w:sectPr><w:headerReference w:type="default" r:id="r_header1"/></w:sectPr></w:pPr></w:p>{}</w:sdtContent></w:sdt><w:sectPr/>"#,
            p(100, "", &run("a"))
        );
        let finished = views_with(&body, &[("header", "header1", header)], u64::MAX)
            .finished
            .unwrap();
        assert!(finished["headers"]["default"].is_object());
    }

    #[test]
    fn a_document_too_large_for_two_models_keeps_one() {
        let body = gone("a") + &p(100, "", &run("b"));
        let whole = serde_json::to_string(&views(&body).markup).unwrap().len() as u64;
        for room in [0, whole / 2] {
            let views = views_with(&body, &[], room);
            assert!(views.finished.is_none());
            assert_eq!(outline(&views.markup["body"]).len(), 2);
        }
    }

    #[test]
    fn what_a_dropped_end_marks_moves_to_the_paragraph_before_it() {
        let end = p(100, DEL, &deleted("gone"));
        for before in [
            table(&row("", &p(100, "", &run("a")))),
            table(&row("", "<w:p/>")),
            "<w:p/>".to_string(),
            format!(
                "<w:sdt><w:sdtContent>{}</w:sdtContent></w:sdt>",
                p(100, "", &run("a"))
            ),
        ] {
            let finished = views(&(before + &end)).finished.unwrap();
            let body = finished["body"].as_array().unwrap();
            assert_eq!(body.len(), 1);
            assert!(body[0].to_string().contains("deletion"), "{}", body[0]);
        }
    }

    #[test]
    fn moved_content_does_not_repeat_the_namespaces_of_its_block() {
        use super::*;
        let final_view = || RevisionView::Final {
            page_break_styles: PageBreakStyles::default(),
        };
        let namespaces: String = (0..30)
            .map(|n| format!(r#" xmlns:n{n}="urn:n{n}""#))
            .collect();
        let xml = format!(
            r#"<w:hdr xmlns:w="{W_NS}"{namespaces}>{}{}</w:hdr>"#,
            gone("x").repeat(50),
            p(100, "", &run("b"))
        );
        let out = final_view().story_part(xml.clone(), 1);
        assert!(out.len() < xml.len());
    }

    #[test]
    fn joined_content_keeps_the_namespaces_of_its_own_block() {
        let body = format!(
            r#"<w:p xmlns:q="urn:q"><w:pPr>{DEL}</w:pPr><w:r q:a="1"><w:t>a</w:t></w:r></w:p>{}"#,
            p(100, "", &run("b"))
        );
        assert_eq!(final_outline(&body), ["5.0: ab"]);
    }

    /// The places of the final view's body, one paragraph per line.
    fn body_places(body: &str) -> Vec<String> {
        let places = views(body).places;
        let stories = places["stories"].as_array();
        stories
            .into_iter()
            .flatten()
            .filter(|story| story["story"] == "body")
            .flat_map(|story| story["paragraphs"].as_array().unwrap())
            .map(Value::to_string)
            .collect()
    }

    #[test]
    fn the_places_of_the_final_view_are_where_its_content_was_authored() {
        // The coalesced text belongs to both of its runs, and the next run is
        // the one after them.
        let hyphen = "<w:r><w:noBreakHyphen/><w:t>123</w:t></w:r>";
        let body = [
            p(0, DEL, &run("ABC")),
            p(100, "", &(hyphen.to_string() + &run("next"))),
        ]
        .concat();
        assert_eq!(
            body_places(&body),
            ["[[0],[1],[[0,0,[[0],0]],[0,3,[[1],0]]]]"]
        );
        // The first of two equal rows stays, and it is the first.
        let row = |properties: &str| {
            format!(
                r#"<w:tr>{properties}<w:tc>{}</w:tc></w:tr>"#,
                p(0, "", &run("Yes"))
            )
        };
        let gone_row = row(r#"<w:trPr><w:del w:id="3" w:author="A"/></w:trPr>"#);
        let table = |rows: &str| format!("<w:tbl><w:tblPr/><w:tblGrid/>{rows}</w:tbl>");
        assert_eq!(
            body_places(&table(&(row("") + &gone_row))),
            Vec::<String>::new()
        );
        assert_eq!(
            body_places(&table(&(gone_row + &row("")))),
            ["[[0,0,0,0],[0,1,0,0],[[0,0,[[0,1,0,0],0]]]]"]
        );
        // The markup view drops a blank run before a break: no place for it.
        let leading = format!(
            r#"<w:r><w:tab/></w:r><w:del w:id="4" w:author="A"><w:r><w:br w:type="page"/></w:r></w:del>{}"#,
            run("Name")
        );
        assert_eq!(
            body_places(&p(100, "", &leading)),
            ["[[0],[1],[[0,0,null],[1,0,[[1],0]]]]"]
        );
    }

    const PAGE_BREAK: &str = r#"<w:r><w:br w:type="page"/></w:r>"#;

    #[test]
    fn the_places_of_a_line_with_a_style_separator_are_those_of_its_paragraphs() {
        let head = |content: &str| {
            format!(r#"<w:p><w:pPr><w:rPr><w:specVanish/></w:rPr></w:pPr>{content}</w:p>"#)
        };
        // The part behind the page break is a block of its own, in both views.
        let gone_break = format!(r#"<w:del w:id="4" w:author="A">{PAGE_BREAK}</w:del>"#);
        let broken = run("b") + &gone_break + &run("c");
        assert_eq!(
            body_places(&(p(0, DEL, &run("x")) + &head(&run("a")) + &p(0, "", &broken))),
            ["[[0],[3],[[0,0,[[0],0]],[1,0,[[1],0]],[3,0,[[3],0]]]]"]
        );
        assert_eq!(
            body_places(&(p(0, DEL, &run("x")) + &head("") + &p(0, "", &run("b")))),
            ["[[0],[1],[[0,0,[[0],0]],[1,0,[[1],0]]]]"]
        );
    }

    #[test]
    fn a_text_box_that_stays_before_the_last_page_break_keeps_its_place() {
        let text_box = format!(
            r#"<w:r><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="9" cy="9"/><wp:wrapNone/><wp:docPr id="1" name="b"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>{}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#,
            p(0, DEL, &run("in")) + &p(0, "", &run("box"))
        );
        let views = views(&p(0, "", &(run("a") + PAGE_BREAK + &text_box)));
        let stories = views.places["stories"].as_array().unwrap();
        let of_box = stories.iter().find(|story| story["story"] == "textbox");
        assert_eq!(
            of_box.unwrap()["paragraphs"].to_string(),
            "[[[0],[1],[[0,0,[[0],0]],[1,0,[[1],0]]]]]"
        );
    }

    #[test]
    fn a_section_after_a_deleted_one_keeps_its_place() {
        let section = r#"<w:sectPr><w:cols w:space="720"/></w:sectPr>"#;
        let gone_section = format!(
            r#"<w:p><w:pPr>{section}{DEL}</w:pPr>{}</w:p>"#,
            deleted("b")
        );
        let kept = |text: &str| p(0, section, &run(text));
        let end = p(0, "", &run("end")) + section;
        let sections = |body: String| views(&body).places["sections"].to_string();
        assert_eq!(
            sections([kept("a"), gone_section.clone(), end.clone()].concat()),
            "[]"
        );
        assert_eq!(
            sections([kept("a"), gone_section, kept("c"), end].concat()),
            "[[3,5]]"
        );
    }

    #[test]
    fn a_document_without_such_a_deletion_names_no_source() {
        let bytes = package(&(p(0, "", &run("a")) + &p(0, "", &deleted("b"))), &[]);
        let mut zip = open_zip(bytes).unwrap();
        let mut cursor = DocxViewsCursor::start(&mut zip)
            .map_err(|_| "start")
            .unwrap();
        let unit = cursor.next_unit(&mut zip, u64::MAX).unwrap();
        let StreamedUnit::Unit(docx_model::StreamedDocumentUnit::Body { body }) = unit else {
            panic!("a body unit");
        };
        assert!(matches!(&body[0], docx_model::BodyElement::Paragraph(p) if p.origin.is_none()));
    }

    #[test]
    fn a_document_may_have_an_attribute_of_any_name() {
        let name = super::SOURCE_NAME;
        let own = format!(r#"<w:p {name}="7">"#);
        let body = (p(0, DEL, &run("a")) + &p(0, "", &run("b"))).replace("<w:p>", &own);
        assert!(body.contains(&own));
        let mut zip = open_zip(package(&body, &[])).unwrap();
        let mut cursor = DocxViewsCursor::start(&mut zip)
            .map_err(|_| "start")
            .unwrap();
        cursor.next_unit(&mut zip, u64::MAX).unwrap();
    }

    #[test]
    fn source_elements_are_numbered_by_name() {
        let mut names = super::SourceNames::of_part(2);
        let named = names.name(r#"<w:p a="<"/><!-- <w:p> --><w:pPr/><p><w:r>x</w:r></p>"#);
        let first = 2u64 << 32;
        assert_eq!(
            named,
            format!(
                r#"<w:p xml:_source="{}" a="<"/><!-- <w:p> --><w:pPr/><p xml:_source="{}"><w:r xml:_source="{}">x</w:r></p>"#,
                first + 1,
                first + 2,
                first + 3
            )
        );
    }
}
