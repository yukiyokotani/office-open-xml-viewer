//! OpenDocument text (ODT) → DOCX `Document`.
//!
//! The reader renders every ODF 1.3 text feature it meets by mapping it into
//! the DOCX document model, following the specification (Part 3) and, where
//! the specification leaves a choice or LibreOffice reads it differently,
//! LibreOffice as the reference consumer. It rejects only input that is
//! corrupt, encrypted, unsafe or beyond the resource limits; a feature
//! the DOCX model cannot express exactly is mapped to its nearest DOCX
//! equivalent rather than refused (each such approximation is noted beside
//! its mapping).
//!
//! Module map: `odt_text` (inline content, white space and character
//! properties), `odt_page` (page layouts, master pages, headers and footers,
//! sections), `odt_list` (lists and heading numbering), `odt_table`
//! (tables), `odt_draw` (frames, pictures, text boxes and shapes),
//! `odt_geometry` (custom-shape geometry) and `odt_image` (picture sniffing).
//!
//! Resources are governed by [`crate::budget`], not by this reader: the
//! allocator measures every byte the read holds or copies, so nothing here
//! estimates or charges a size. The reader's part is the two rules of that
//! module: every loop whose trip count comes from the file (repeated rows
//! and cells, `text:s` runs) is walked item by item with a step each and
//! never allocated ahead, and every walk over XML nodes takes a step per
//! node. Source that is read again (a repeated row, a shared definition)
//! takes steps for its size ([`rescan`]). Counts written in the file go
//! through [`xml::bounded_count`]: one over its bound rejects, none is
//! clipped.

use crate::budget;
use crate::error::{invalid, resource};
use crate::iri;
use crate::package::OdfPackage;
use crate::script::ScriptClass;
use crate::style::{
    Cascade, Family, Group, Scope, Style, StyleRef, StyleSheet, LOEXT_GRAPHIC, PARAGRAPH, TEXT,
};
use crate::xml::{
    self, Stepped, NS_DRAW, NS_DRAWOOO, NS_FO, NS_LOEXT, NS_OFFICE, NS_STYLE, NS_SVG, NS_TABLE,
    NS_TEXT, NS_XLINK,
};
use docx_model::owned_cursor::OwnedDocumentResource;
use docx_model::{
    BodyElement, BreakType, CellElement, DocParagraph, DocRun, DocTable, Document,
    DocumentSettings, DocxNote, HeadersFooters, LineSpacing, ParaBorderEdge, ParagraphBorders,
    RunFontFacts, TabStop, TextRun,
};
use std::cell::RefCell;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::rc::Rc;

#[path = "odt_draw.rs"]
mod draw;
#[path = "odt_geometry.rs"]
mod geometry;
#[path = "odt_image.rs"]
mod image;
#[path = "odt_list.rs"]
mod list;
#[path = "odt_marks.rs"]
mod marks;
#[path = "odt_math.rs"]
mod math;
#[path = "odt_page.rs"]
mod page;
#[path = "odt_table.rs"]
mod table;
#[path = "odt_text.rs"]
mod text;

use text::{FontFaces, Inline, TextContext};

/// Media types an ODT source claims (Part 2 §3.3; templates share the model).
pub const MEDIA_TYPES: [&str; 2] = [
    "application/vnd.oasis.opendocument.text",
    "application/vnd.oasis.opendocument.text-template",
];

/// Implementation bound on nested inline elements walked recursively.
const MAX_INLINE_DEPTH: usize = 32;
/// Implementation bound on nested block containers (sections, lists, tables,
/// frames, notes).
const MAX_BLOCK_DEPTH: usize = 32;
/// Implementation bound on paragraphs.
const MAX_PARAGRAPHS: usize = 1_000_000;
/// Implementation bound on the characters of one paragraph (after `text:s`
/// expansion). It bounds the transient token buffer of §6.1.2 normalization
/// independently of the document-wide text budget.
const MAX_PARAGRAPH_CHARS: usize = 1_000_000;
/// Implementation bound on distinct span contexts in one paragraph.
const MAX_PARAGRAPH_CONTEXTS: usize = 65_536;
/// Implementation bound on the §16.2 search order of one span: its own style
/// chain and those of the enclosing spans and paragraph.
const MAX_SEARCH_ORDER: usize = 256;
/// Implementation bound on `text:anchor-page-number`: the DOCX layout's own
/// page bound, since the document is extended to the highest anchored page.
const MAX_ANCHOR_PAGE: u32 = 10_000;
/// The reader's memory and work bounds are the shared governor's
/// ([`crate::budget`]): measured by the allocator, checked at every step.
pub use crate::budget::MAX_MODEL_BYTES;

/// The admitted document and the package files its runs reference by key.
pub fn read(package: &OdfPackage) -> Result<(Document, Vec<OwnedDocumentResource>), String> {
    read_within(package, MAX_MODEL_BYTES)
}

/// [`read`] holding at most `limit` bytes beyond the parsed package
/// documents.
pub(crate) fn read_within(
    package: &OdfPackage,
    limit: usize,
) -> Result<(Document, Vec<OwnedDocumentResource>), String> {
    read_measured(package, limit).0
}

/// What a read returns: the document and its package resources.
pub type Read = Result<(Document, Vec<OwnedDocumentResource>), String>;

/// [`read`] under `limit`, with what the read held at its peak (bytes) and
/// the steps it took (allocations and ticks): the two quantities the
/// governor bounds, for tests and local inspection.
///
/// The package's XML parts are read and parsed first; everything after
/// runs inside one governed [`budget::Scope`], so the returned document,
/// and whatever was held while it was built, was measured against `limit`.
pub fn read_measured(package: &OdfPackage, limit: usize) -> (Read, usize, u64) {
    let texts = (|| {
        let content = package.read_text("content.xml")?;
        // ODF requires styles.xml in a package (Part 3 §3.1.3); a package
        // without it is read with no common styles.
        let styles = if package.contains("styles.xml") {
            package.read_text("styles.xml")?
        } else {
            String::from(
                r#"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"/>"#,
            )
        };
        let settings = if package.contains("settings.xml") {
            Some(package.read_text("settings.xml")?)
        } else {
            None
        };
        Ok::<_, String>((content, styles, settings))
    })();
    let (content_text, styles_text, settings_text) = match texts {
        Ok(texts) => texts,
        Err(error) => return (Err(error), 0, 0),
    };
    let parsed = (|| {
        Ok::<_, String>((
            xml::parse(&styles_text)?,
            xml::parse(&content_text)?,
            match &settings_text {
                Some(text) => Some(xml::parse(text)?),
                None => None,
            },
        ))
    })();
    let (styles_doc, content_doc, settings_doc) = match parsed {
        Ok(parsed) => parsed,
        Err(error) => return (Err(error), 0, 0),
    };
    let scope = budget::Scope::enter(limit);
    let document = read_documents(
        package,
        styles_doc.root_element(),
        content_doc.root_element(),
        settings_doc.as_ref().map(|doc| doc.root_element()),
    );
    let (peak, work) = (budget::peak_bytes(), budget::work());
    let document = document.and_then(|document| scope.finish().map(|()| document));
    (document, peak, work)
}

fn read_documents<'a>(
    package: &'a OdfPackage,
    styles_root: roxmltree::Node<'a, 'a>,
    content_root: roxmltree::Node<'a, 'a>,
    settings_root: Option<roxmltree::Node<'a, 'a>>,
) -> Read {
    if !xml::is(styles_root, NS_OFFICE, "document-styles")
        || !xml::is(content_root, NS_OFFICE, "document-content")
    {
        return Err(invalid("styles.xml or content.xml has an unexpected root"));
    }
    // Style values (names, families, lengths) are bounded before any style
    // resolves: a reader may then treat one as a small constant.
    crate::style::check_values(styles_root)?;
    crate::style::check_values(content_root)?;
    let version = content_root.attribute((NS_OFFICE, "version"));

    let mut sheet = StyleSheet::default();
    let mut fonts = FontFaces::default();
    for (root, scope) in [(styles_root, Scope::Styles), (content_root, Scope::Content)] {
        for child in root.kids().filter(|n| n.is_element()) {
            match (child.tag_name().namespace(), child.tag_name().name()) {
                (Some(NS_OFFICE), "font-face-decls") => fonts.add(child, package)?,
                (Some(NS_OFFICE), "styles") => {
                    sheet.add_common(child)?;
                    sheet.add_outline(child)?;
                }
                (Some(NS_OFFICE), "automatic-styles") => sheet.add_automatic(scope, child)?,
                _ => {}
            }
        }
    }
    let settings = match settings_root {
        Some(root) => text::read_settings(root)?,
        None => text::LayoutFlags::default(),
    };
    let common_styles = styles_root
        .kids()
        .find(|n| xml::is(*n, NS_OFFICE, "styles"));
    let pages = page::Pages::read(styles_root)?;
    let body = content_root
        .kids()
        .find(|n| xml::is(*n, NS_OFFICE, "body"))
        .and_then(|b| b.kids().find(|n| xml::is(*n, NS_OFFICE, "text")))
        .ok_or_else(|| invalid("content.xml has no office:text body"))?;

    let default_tab_stop = sheet
        .default_style(Family::Paragraph)
        .map(|style| Cascade::build(vec![style], PARAGRAPH))
        .transpose()?
        .and_then(|cascade| cascade.get(NS_STYLE, "tab-stop-distance"))
        .and_then(|value| length_pt(value).ok())
        .filter(|value| *value > 0.0);
    let notes = page::NotesConfiguration::read(common_styles)?;
    let line_numbering = page::line_numbering(common_styles);
    let changes = text::TrackedChanges::read(body)?;
    let defs = draw::Definitions::read(common_styles)?;
    // The default paragraph font size, resolved once (section grids read
    // it per section).
    let default_font_size = match sheet.default_style(Family::Paragraph) {
        Some(style) => text::paragraph_font_size(&Cascade::build(vec![style], TEXT)?),
        None => 12.0,
    };

    let initial = pages.initial_master(body);
    let geometry = pages.geometry(initial);
    let mut reader = Reader {
        package,
        sheet: &sheet,
        fonts: &fonts,
        pages: &pages,
        notes_config: &notes,
        changes: &changes,
        defs: &defs,
        scope: Scope::Content,
        settings,
        images: Vec::new(),
        image_types: HashMap::new(),
        lists: list::Lists::default(),
        list_paragraph: None,
        text_width: geometry.text_width,
        default_font_size,
        page_writing: (pages.plain_horizontal(initial), pages.horizontal(initial)),
        text_height: geometry.text_height,
        page_left_margin: geometry.left,
        page_right_margin: geometry.right,
        story: Story::Body,
        blocks: Vec::new(),
        pending_anchors: Vec::new(),
        breaking_frames: Vec::new(),
        section_indent: (0.0, 0.0),
        current_master: initial.to_string(),
        sections: Vec::new(),
        area: 0,
        next_area: 0,
        depth: 0,
        footnotes: Vec::new(),
        endnotes: Vec::new(),
        next_note: 0,
        next_occurrence: 0,
        next_table: 0,
        headers: HashMap::new(),
        used_faces: RefCell::new(HashSet::new()),
        chains: HashMap::new(),
        container: Rc::from(Vec::new()),
        paragraph_count: 0,
        intrinsic: HashMap::new(),
        page_objects: BTreeMap::new(),
        group_anchor: None,
        backdrop: None,
        group_depth: 0,
        page_object_nodes: HashSet::new(),
        rejected_images: HashSet::new(),
        section_markers: 0,
        region_cache: HashMap::new(),
        level_cache: HashMap::new(),
        contextual_spacing_defined: version != Some("1.2"),
    };
    // The first section: the initial master page, with its page layout's
    // columns (§17.12) like every later page-style section.
    let first = page::SectionStart {
        master: initial.to_string(),
        kind: "nextPage",
        columns: pages.columns(initial),
        page_start: None,
        block: 0,
    };
    reader.sections.push(first);
    reader.walk_blocks(body)?;
    let blocks = std::mem::take(&mut reader.blocks);
    let (body, section_marks) = reader.finish_body(blocks)?;
    let mut document = reader.assemble(body, section_marks, line_numbering)?;

    let used = text::used_font_table(&reader.used_faces.borrow());
    document.font_family_classes = text::metadata(&used, |face| face.generic);
    document.font_family_pitches = text::metadata(&used, |face| face.pitch);
    document.font_family_charsets = text::metadata(&used, |face| face.charset);
    document.settings = Some(DocumentSettings {
        default_tab_stop,
        // DoNotJustifyLinesWithManualBreak leaves a justified line ended by a
        // manual break unjustified, as DOCX doNotExpandShiftReturn does
        // (§17.15.3.5).
        do_not_expand_shift_return: reader.settings.no_justify_breaks.then_some(true),
        // LibreOffice gives each column its own footnote area: a note sits
        // under the column holding its reference and continues at the top of
        // the next column's area.
        footnote_column_bands: true,
        // LibreOffice grows a header or footer to its whole content; Word's
        // 40% displayed extent does not apply.
        whole_header_footer_stories: true,
        // style:page-usage selects a physical side even after a page-number restart.
        physical_section_parity: true,
        // LibreOffice counts grid cells for a snapped line from the face's
        // own box, without Word's Far East 1.3 x usWin rule (measured:
        // MS Mincho and Meiryo grid controls; unsnapped lines keep 1.3),
        // and admits a snapped line at the page bottom only when its whole
        // cells fit (rr3 family D: 文 stays at 16.4pt left, moves at 16.35pt).
        plain_font_line_boxes: true,
        // LibreOffice sets an unsnapped line from each face's own normal
        // line (hhea, or OS/2 typo with USE_TYPO_METRICS) with the face's
        // whole line gap below the baseline, never Word's Far East 1.3 x
        // usWin box, and keeps a proportional line on a page when its
        // natural line fits, the extra space hanging below the margin
        // (odt-font-line-box and odt-proportional-line-page-fit controls).
        libre_office_line_boxes: true,
        // settings.xml MsWordCompGridMetrics (documents imported from Word)
        // grows a Far East face's line by 27% above its ascent, and
        // AddExternalLeading false drops the faces' line gap
        // (LIBREOFFICE_FONT_LINE_BOX).
        libre_office_ms_word_grid_metrics: reader.settings.word_grid_metrics,
        libre_office_no_external_leading: reader.settings.no_external_leading,
        // AdjustTableLineHeightsToGridHeight: a page's line grid reaches the
        // lines in table cells, as adjustLineHeightInTable does (§17.15.3.1).
        adjust_line_height_in_table: Some(!reader.settings.no_table_grid),
        // fo:keep-together on a row maps to cantSplit; what Word does with
        // such a row past the page, and with header rows above it, was
        // measured in Word documents only.
        plain_table_row_pagination: true,
        // LIBREOFFICE_BREAKING_FRAME.
        page_tables_pass_margin: reader.settings.frames_pass_margin,
        ..DocumentSettings::default()
    });
    document.footnotes = std::mem::take(&mut reader.footnotes);
    document.endnotes = std::mem::take(&mut reader.endnotes);
    document.note_layout_settings = notes.wire(&pages, &reader.current_master);
    // Page objects: one story per drawing, carried by an empty host
    // paragraph (objects are independent of each other, so the layout
    // resolves each in constant work).
    let page_objects = std::mem::take(&mut reader.page_objects);
    for (page, runs) in page_objects {
        for run in runs {
            budget::tick(1)?;
            document.page_objects.push(docx_model::PageObjectStory {
                page,
                body: vec![BodyElement::Paragraph(Box::new(anchor_paragraph(vec![
                    run,
                ])))],
            });
        }
    }
    let images = std::mem::take(&mut reader.images);
    Ok((document, images))
}

/// Which story the reader is filling: the body owns sections and page
/// breaks; other stories (headers, notes, cells, text boxes) flow inside a
/// container.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Story {
    Body,
    Contained,
}

/// One collected paragraph before inter-paragraph spacing is resolved.
struct Collected {
    paragraph: DocParagraph,
    top: f64,
    bottom: f64,
    contextual: bool,
    /// The named (common) style compared by contextual spacing, by identity
    /// (common styles are unique per family and name).
    named_style: Option<*const Style>,
    /// The content area (body, `text:section`, cell, frame) holding the
    /// paragraph: §20.255 suppresses spacing only within one content area.
    area: u32,
    page_break_after: bool,
    column_break_after: bool,
    /// Breaking frames anchored to the paragraph (`Reader::breaking_frame`):
    /// a DOCX floating table precedes the paragraph it is anchored to.
    floating: Vec<DocTable>,
}

/// A table with the vertical margins it keeps outside its rows (§20.204 et
/// al. on `style:table-properties`).
struct TableBlock {
    table: DocTable,
    top: f64,
    bottom: f64,
    page_break_before: bool,
    page_break_after: bool,
}

enum Block {
    Paragraph(Box<Collected>),
    Table(Box<TableBlock>),
    ColumnBreak,
    /// The start of a new DOCX section (index into `Reader::sections`).
    Section(usize),
}

struct Reader<'a> {
    package: &'a OdfPackage,
    sheet: &'a StyleSheet,
    fonts: &'a FontFaces,
    pages: &'a page::Pages<'a, 'a>,
    notes_config: &'a page::NotesConfiguration,
    changes: &'a text::TrackedChanges<'a, 'a>,
    defs: &'a draw::Definitions<'a>,
    /// Automatic styles of content.xml for body content, of styles.xml for
    /// master-page content (§3.15).
    scope: Scope,
    settings: text::LayoutFlags,
    /// Package files referenced by runs, keyed by their package path, and
    /// each one's media type.
    images: Vec<OwnedDocumentResource>,
    image_types: HashMap<String, &'static str>,
    lists: list::Lists,
    list_paragraph: Option<list::ListParagraph<'a>>,
    /// The current page's text area (pt) and side margins.
    text_width: f64,
    text_height: f64,
    page_left_margin: f64,
    page_right_margin: f64,
    story: Story,
    blocks: Vec<Block>,
    /// Page-anchored frames waiting for the next paragraph to carry them.
    pending_anchors: Vec<DocRun>,
    /// Breaking frames waiting for the paragraph that anchors them.
    breaking_frames: Vec<DocTable>,
    /// Indents of the enclosing `text:section`s (§20.204 on section
    /// properties), added to their paragraphs.
    section_indent: (f64, f64),
    current_master: String,
    sections: Vec<page::SectionStart>,
    area: u32,
    next_area: u32,
    depth: usize,
    footnotes: Vec<DocxNote>,
    endnotes: Vec<DocxNote>,
    next_note: u32,
    next_occurrence: u32,
    next_table: u32,
    /// Built header and footer stories per master page.
    headers: HashMap<String, Rc<page::MasterStories>>,
    used_faces: RefCell<HashSet<text::Face>>,
    /// Each applied style's parent chain, by style identity.
    chains: HashMap<*const Style, Rc<[StyleRef<'a>]>>,
    /// The styles a paragraph's property search continues in after its own
    /// style chain (§16.2): the table-cell style of the cell holding it,
    /// then the row's and the column's default cell styles (§19.619), or
    /// the graphic style of the drawing shape holding it.
    container: Rc<[StyleRef<'a>]>,
    paragraph_count: usize,
    default_font_size: f64,
    /// The current page style's writing: horizontal without a grid, and
    /// horizontal (resolved when the page style changes).
    page_writing: (bool, bool),
    /// Package files that are not pictures (read once, never again).
    rejected_images: HashSet<String>,
    /// Section markers among the current story's blocks.
    section_markers: usize,
    /// Resolved list levels by scope, list style and level.
    level_cache: HashMap<(Scope, String, u32), list::Level<'a>>,
    /// Each master page's own region stories, built once.
    region_cache: HashMap<String, Rc<page::MasterStories>>,
    /// The anchor of the enclosing drawing group (its members take it).
    group_anchor: Option<Rc<draw::GroupAnchor<'a>>>,
    /// The colour behind the text of the enclosing shape or frame
    /// (`backdrop_of`), where its paragraphs have none of their own.
    backdrop: Option<String>,
    /// Drawing groups enclosing the current drawing: their members are not
    /// anchored objects of their own (never page objects).
    group_depth: usize,
    /// Drawing elements already made page objects (by document and node).
    page_object_nodes: HashSet<(usize, roxmltree::NodeId)>,
    /// Drawings anchored to an explicit physical page, by page (1-based).
    page_objects: BTreeMap<u32, Vec<DocRun>>,
    /// Each retained picture's intrinsic size by key (scanned once).
    intrinsic: HashMap<String, Option<(f64, f64)>>,
    contextual_spacing_defined: bool,
}

impl<'a> Reader<'a> {
    fn enter(&mut self) -> Result<(), String> {
        self.depth += 1;
        if self.depth > MAX_BLOCK_DEPTH {
            return Err(resource("content nesting"));
        }
        Ok(())
    }

    fn leave(&mut self) {
        self.depth -= 1;
    }

    /// Block content (§5): paragraphs, headings, lists, tables, sections,
    /// indexes and frames anchored to the page.
    fn walk_blocks(&mut self, parent: roxmltree::Node<'a, 'a>) -> Result<(), String> {
        self.enter()?;
        for node in parent.kids().filter(|n| n.is_element()) {
            budget::tick(1)?;
            self.block(node)?;
        }
        self.leave();
        Ok(())
    }

    fn block(&mut self, node: roxmltree::Node<'a, 'a>) -> Result<(), String> {
        match (node.tag_name().namespace(), node.tag_name().name()) {
            (Some(NS_TEXT), "p") => self.paragraph(node, None)?,
            (Some(NS_TEXT), "h") => self.heading(node, outline_level(node))?,
            (Some(NS_TEXT), "list") => self.list(node, None)?,
            (Some(NS_TEXT), "numbered-paragraph") => self.numbered_paragraph(node)?,
            (Some(NS_TABLE), "table") => self.table(node)?,
            (Some(NS_TEXT), "section") => self.section(node)?,
            // Indexes (§8): the index body holds the generated entries as
            // ordinary paragraphs (and its title as a section-like block).
            (
                Some(NS_TEXT),
                "table-of-content" | "illustration-index" | "table-index" | "object-index"
                | "user-index" | "alphabetical-index" | "bibliography",
            ) => {
                if let Some(index_body) = node.kids().find(|n| xml::is(*n, NS_TEXT, "index-body")) {
                    self.index_body(index_body)?;
                }
            }
            (Some(NS_TEXT), "index-title") => self.index_body(node)?,
            // Frames anchored to the page or paragraph at body level
            // (§9.3, `text:anchor-type="page"`): carried by the next
            // paragraph.
            (Some(NS_DRAW), _) => {
                if let Some(run) = self.drawing(node, None)? {
                    self.pending_anchors.push(run);
                }
            }
            // A producer hint (§5.6), declarations without rendering, forms
            // (controls are drawn by their draw:control shapes) and the
            // tracked-change log (read up front).
            _ => {}
        }
        Ok(())
    }

    fn index_body(&mut self, node: roxmltree::Node<'a, 'a>) -> Result<(), String> {
        self.walk_blocks(node)
    }

    /// `text:numbered-paragraph` (§5.3.6): one numbered paragraph outside a
    /// list element, numbered as a list item of its list at its level.
    fn numbered_paragraph(&mut self, node: roxmltree::Node<'a, 'a>) -> Result<(), String> {
        let Some(child) = node
            .kids()
            .find(|n| xml::is(*n, NS_TEXT, "p") || xml::is(*n, NS_TEXT, "h"))
        else {
            return Ok(());
        };
        self.numbered(node, child)
    }

    /// A heading (§5.1.2), numbered by the outline style (§16.36) unless it
    /// is a list header or sits in a list.
    fn heading(&mut self, node: roxmltree::Node<'a, 'a>, level: u32) -> Result<(), String> {
        if self.list_paragraph.is_none()
            && node.attribute((NS_TEXT, "is-list-header")) != Some("true")
        {
            // A paragraph style naming a list style (§19.509
            // style:list-style-name) overrides the outline numbering: an
            // empty name removes it (LibreOffice).
            let (chain, own) = self.paragraph_chain(node.attribute((NS_TEXT, "style-name")))?;
            let link = chain[..own].iter().find_map(|style| {
                style
                    .style()
                    .attributes
                    .get(&(NS_STYLE.to_string(), "list-style-name".to_string()))
            });
            match link.map(String::as_str) {
                Some("") => {}
                Some(name) if self.find_list_style(name).is_some() => {
                    self.list_paragraph = self.styled_list_paragraph(node, name, level)?;
                }
                _ => self.list_paragraph = self.outline_paragraph(node, level)?,
            }
        }
        self.paragraph(node, Some(level))
    }

    /// `text:section` (§5.4): columns and indents for its content, or no
    /// content when it is hidden.
    fn section(&mut self, node: roxmltree::Node<'a, 'a>) -> Result<(), String> {
        if node.attribute((NS_TEXT, "display")) == Some("none")
            || node.attribute((NS_TEXT, "display")) == Some("condition")
                && node.attribute((NS_TEXT, "condition")).is_some()
        {
            return Ok(());
        }
        // The section style with its parents and the family's default
        // style (§16.2).
        let mut chain = match node
            .attribute((NS_TEXT, "style-name"))
            .and_then(|name| self.find_style(Family::Section, name))
        {
            Some(style) => self.style_chain(style)?.to_vec(),
            None => Vec::new(),
        };
        if let Some(default) = self.sheet.default_style(Family::Section) {
            chain.push(default);
        }
        let properties = Cascade::build(chain, "section-properties")?;
        let indent = {
            let get = |name: &str| {
                properties
                    .get(NS_FO, name)
                    .and_then(|v| length_pt(v).ok())
                    .unwrap_or(0.0)
            };
            (get("margin-left"), get("margin-right"))
        };
        let columns = match properties
            .element("columns")
            .and_then(|elements| elements.first())
        {
            Some(columns) => page::columns(columns, self.text_width - indent.0 - indent.1)?,
            None => None,
        };
        let enclosing_indent = self.section_indent;
        self.section_indent = (enclosing_indent.0 + indent.0, enclosing_indent.1 + indent.1);
        // A section with its own columns is a continuous DOCX section; the
        // content after it continues in the enclosing columns.
        // A style that writes a single column sets it over enclosing columns
        // too (§17.12).
        let enclosing_columns = self.sections.last().and_then(|s| s.columns.clone());
        let sectioned = self.story == Story::Body
            && (columns.is_some()
                || (enclosing_columns.is_some() && properties.element("columns").is_some()));
        if sectioned {
            self.start_section(page::SectionStart {
                master: self.current_master.clone(),
                kind: "continuous",
                columns: columns.clone(),
                page_start: None,
                block: 0,
            })?;
        }
        let enclosing_area = self.area;
        self.next_area += 1;
        self.area = self.next_area;
        self.walk_blocks(node)?;
        self.area = enclosing_area;
        self.section_indent = enclosing_indent;
        // §20.336 text:dont-balance-text-columns: an unbalanced section that
        // ends the document stays the last DOCX section, which the layout
        // does not balance (a continuous section after it would).
        let mut unbalanced_end = properties.get(NS_TEXT, "dont-balance-text-columns")
            == Some("true")
            && node.parent().is_some_and(|p| xml::is(p, NS_OFFICE, "text"));
        if unbalanced_end {
            for sibling in node.next_siblings().skip(1) {
                budget::tick(1)?;
                if sibling.is_element() {
                    unbalanced_end = false;
                    break;
                }
            }
        }
        if sectioned && !unbalanced_end {
            self.start_section(page::SectionStart {
                master: self.current_master.clone(),
                kind: "continuous",
                columns: enclosing_columns,
                page_start: None,
                block: 0,
            })?;
        }
        Ok(())
    }

    /// Records a section start. Every section later becomes a DOCX section
    /// break whose properties, columns and header/footer stories are copies.
    fn start_section(&mut self, mut start: page::SectionStart) -> Result<(), String> {
        budget::tick(1)?;
        start.block = self.blocks.len();
        self.sections.push(start);
        self.blocks.push(Block::Section(self.sections.len() - 1));
        self.section_markers += 1;
        Ok(())
    }

    /// Read `node`'s block content into a separate story (frame, note,
    /// header), returning its body elements.
    fn contained_story(
        &mut self,
        node: roxmltree::Node<'a, 'a>,
        width: f64,
    ) -> Result<Vec<BodyElement>, String> {
        self.contained_story_in(node, width, Rc::from(Vec::new()), false)
    }

    /// [`Self::contained_story`] for a story whose paragraphs continue
    /// their property search in `container` (a table cell's or a drawing
    /// shape's styles, §16.2). `end_margin` keeps the last paragraph's bottom
    /// margin, which LibreOffice drops in frames and notes.
    fn contained_story_in(
        &mut self,
        node: roxmltree::Node<'a, 'a>,
        width: f64,
        container: Rc<[StyleRef<'a>]>,
        end_margin: bool,
    ) -> Result<Vec<BodyElement>, String> {
        let saved_container = std::mem::replace(&mut self.container, container);
        let saved_blocks = std::mem::take(&mut self.blocks);
        let saved_markers = std::mem::replace(&mut self.section_markers, 0);
        let saved_story = std::mem::replace(&mut self.story, Story::Contained);
        let saved_width = std::mem::replace(&mut self.text_width, width.max(1.0));
        let saved_indent = std::mem::replace(&mut self.section_indent, (0.0, 0.0));
        let saved_anchors = std::mem::take(&mut self.pending_anchors);
        let saved_frames = std::mem::take(&mut self.breaking_frames);
        // A contained story (a text box in a group) anchors on its own.
        let saved_group_anchor = self.group_anchor.take();
        let saved_group_depth = std::mem::replace(&mut self.group_depth, 0);
        let saved_list = self.list_paragraph.take();
        let enclosing_area = self.area;
        self.next_area += 1;
        self.area = self.next_area;
        let walked = self.walk_blocks(node);
        self.container = saved_container;
        self.area = enclosing_area;
        let blocks = std::mem::replace(&mut self.blocks, saved_blocks);
        self.section_markers = saved_markers;
        self.story = saved_story;
        self.breaking_frames = saved_frames;
        self.group_anchor = saved_group_anchor;
        self.group_depth = saved_group_depth;
        self.text_width = saved_width;
        self.section_indent = saved_indent;
        // Frames anchored inside the story without a following paragraph.
        let orphans = std::mem::replace(&mut self.pending_anchors, saved_anchors);
        self.list_paragraph = saved_list;
        walked?;
        let mut elements = self.finish_story(blocks, end_margin)?;
        if !orphans.is_empty() {
            elements.push(BodyElement::Paragraph(Box::new(anchor_paragraph(orphans))));
        }
        Ok(elements)
    }

    /// A paragraph or heading (§5.1).
    fn paragraph(
        &mut self,
        node: roxmltree::Node<'a, 'a>,
        outline_level: Option<u32>,
    ) -> Result<(), String> {
        self.count_paragraph()?;
        let list = self.list_paragraph.take();
        // §7.7.11, §19.821: hidden-paragraph fields hide their whole
        // paragraph.
        if text::hidden_by_field(node)? {
            return Ok(());
        }
        let (chain, own) = self.paragraph_chain(node.attribute((NS_TEXT, "style-name")))?;
        // The paragraph's own named style and page style: never those of
        // the cell or shape its search continues in.
        let named_style = chain[..own]
            .iter()
            .find(|s| !s.style().automatic)
            .map(|s| s.style() as *const Style);
        let properties = Cascade::build(chain.clone(), PARAGRAPH)?;

        // §19.501: a paragraph whose style names a master page starts a page
        // with that page style (a page number restarts the count there).
        let master = chain[..own].iter().find_map(|s| {
            s.style()
                .attributes
                .get(&(NS_STYLE.to_string(), "master-page-name".to_string()))
                .map(String::as_str)
        });
        let mut page_break_before = false;
        if let Some(master) = master.filter(|name| !name.is_empty()) {
            if self.story == Story::Body && self.pages.has_master(master) {
                let page_start = page_start(&properties)?;
                if self.has_body_content() {
                    let kind = self.pages.start_kind(master);
                    self.current_master = master.to_string();
                    self.start_section(page::SectionStart {
                        master: master.to_string(),
                        kind,
                        columns: self.pages.columns(master),
                        page_start,
                        block: 0,
                    })?;
                } else {
                    // The first paragraph names the initial page style.
                    self.current_master = master.to_string();
                    if let Some(first) = self.sections.last_mut() {
                        first.master = master.to_string();
                        first.columns = self.pages.columns(master);
                        first.page_start = page_start;
                    }
                }
                self.apply_page_geometry();
            } else if self.story == Story::Body {
                page_break_before = self.has_body_content();
            }
        }

        let mut collected = self.paragraph_properties(&chain, &properties)?;
        if collected.contextual && !self.contextual_spacing_defined {
            collected.contextual = false;
        }
        collected.named_style = named_style;
        collected.area = self.area;
        collected.paragraph.page_break_before |= page_break_before;
        collected.paragraph.outline_level = outline_level.map(|level| level.saturating_sub(1));
        collected.paragraph.indent_left += self.section_indent.0;
        collected.paragraph.indent_right += self.section_indent.1;
        if let Some(list) = &list {
            self.list_geometry(list, &chain, &properties, &mut collected.paragraph)?;
        }
        if collected.paragraph.tab_stops.is_empty() {
            collected.paragraph.tab_stops =
                self.tab_stops(&properties, collected.paragraph.indent_left)?;
        }

        // The paragraph's own text properties describe its mark (empty
        // paragraph height) and the text outside spans.
        let mut inline = Inline::new(chain.into());
        // The paragraph mark's formatting: LibreOffice's paragraph-marker
        // character style (`loext:marker-style-name`) over the paragraph's.
        let mark_context = match node
            .attribute((NS_LOEXT, "marker-style-name"))
            .and_then(|name| self.find_style(Family::Text, name))
        {
            Some(style) => {
                let styles = self.style_chain(style)?;
                inline.contexts.push(TextContext {
                    styles,
                    parent: Some(0),
                    link: None,
                    field_in: None,
                });
                (inline.contexts.len() - 1) as u32
            }
            None => 0,
        };
        let mark = self.run_properties(&inline.contexts, mark_context, ScriptClass::Latin)?;
        let mark_asian = self.run_properties(&inline.contexts, mark_context, ScriptClass::Asian)?;
        let mut mark_facts = mark.font_facts();
        mark_facts.font_family_east_asia = Some(mark_asian.family.to_string());
        collected.paragraph.paragraph_mark_font_facts = Some(mark_facts);
        collected.paragraph.default_font_size = Some(mark.size);
        collected.paragraph.default_font_family = Some(mark.family.to_string());
        collected.paragraph.default_font_family_east_asia = Some(mark_asian.family.to_string());
        if mark.hidden {
            collected.paragraph.mark_vanish = true;
        }

        self.inline(node, 0, &mut inline, 0)?;
        collected.floating = std::mem::take(&mut self.breaking_frames);
        self.emit_runs(&mut inline, &mut collected.paragraph)?;
        // An empty line of a page with a line grid (LayoutFlags::
        // asian_empty_lines): its height is that of the Asian text.
        let grid_page = self.page_writing.1 && !self.page_writing.0;
        if self.settings.asian_empty_lines && grid_page && collected.paragraph.runs.is_empty() {
            let family = mark_asian.family.to_string();
            collected.paragraph.default_font_size = Some(mark_asian.size);
            collected.paragraph.default_font_family = Some(family);
            collected.paragraph.paragraph_mark_font_facts = Some(mark_asian.font_facts());
        }
        let mut drop_cap = self.drop_cap(
            &properties,
            inline.contexts[0].styles.clone(),
            &mut collected.paragraph,
        )?;
        // The drop cap takes the source characters first; a mark that begins
        // the paragraph then begins the cap, which is shaped from there.
        match drop_cap.as_mut() {
            Some(cap) => dotted_circle_base(&mut cap.runs),
            None => dotted_circle_base(&mut collected.paragraph.runs),
        }
        // A paragraph that shows nothing and whose mark is hidden is no line of
        // its own (LibreOffice counts it in the list and draws no label).
        let shown =
            !mark.hidden || !collected.paragraph.runs.is_empty() || !collected.floating.is_empty();
        if let Some(label) = list.and_then(|list| list.label).filter(|_| shown) {
            self.list_label(label, &mut inline.contexts, &mut collected.paragraph)?;
        }
        // Anchored frames whose anchor is this paragraph's page or an
        // earlier block.
        if !self.pending_anchors.is_empty() {
            let anchors = std::mem::take(&mut self.pending_anchors);
            // Each anchor gains a host run copying the mark's faces.
            let host = mark.text_run();
            let mut hosted: Vec<DocRun> = Vec::new();
            for run in anchors {
                budget::tick(1)?;
                hosted.extend(text::with_anchor_host(run, &host));
            }
            collected.paragraph.runs.splice(0..0, hosted);
        }
        let shading = collected.paragraph.shading.as_ref();
        if let Some(ground) = shading.or(self.backdrop.as_ref()) {
            // §20.395 automatic colour (also an unset colour) over the
            // paragraph background, else over the fill of the shape or
            // frame, resolved as LibreOffice paints it.
            let resolved = text::libreoffice_automatic_color(ground);
            let cap = drop_cap.iter_mut().flat_map(|cap| &mut cap.runs);
            for run in collected.paragraph.runs.iter_mut().chain(cap) {
                match run {
                    DocRun::Text(text) if text.color.is_none() && text.background.is_none() => {
                        text.color = Some(resolved.to_string());
                        text.color_auto = false;
                    }
                    DocRun::Field(field) if field.color.is_none() && field.background.is_none() => {
                        field.color = Some(resolved.to_string());
                    }
                    _ => {}
                }
            }
        }
        if let Some(cap) = drop_cap {
            // The cap's framed paragraph precedes its paragraph without
            // spacing of its own (DOCX drop caps, §17.3.1.11).
            let cap = Collected {
                paragraph: cap,
                top: collected.top,
                bottom: 0.0,
                contextual: false,
                named_style: None,
                area: collected.area,
                page_break_after: false,
                column_break_after: false,
                floating: std::mem::take(&mut collected.floating),
            };
            collected.top = 0.0;
            collected.paragraph.page_break_before = false;
            self.blocks.push(Block::Paragraph(Box::new(cap)));
        }
        self.blocks.push(Block::Paragraph(Box::new(collected)));
        Ok(())
    }

    /// `style:drop-cap` (§17.9): the paragraph's first characters (or first
    /// word) set over `style:lines` lines, as a DOCX drop-cap frame
    /// (§17.3.1.11 `w:framePr w:dropCap="drop"`). The cap's size spans the
    /// lines at the paragraph's nominal line height (1.15 em; the reader has
    /// no font metrics), and `style:distance` separates it from the text.
    fn drop_cap(
        &mut self,
        properties: &Cascade<'a>,
        paragraph_chain: Rc<[StyleRef<'a>]>,
        paragraph: &mut DocParagraph,
    ) -> Result<Option<DocParagraph>, String> {
        let Some(cap) = properties.element("drop-cap").and_then(|e| e.first()) else {
            return Ok(None);
        };
        let attribute = |name: &str| {
            cap.attributes
                .get(&(NS_STYLE.to_string(), name.to_string()))
                .map(String::as_str)
        };
        let lines = attribute("lines").and_then(unsigned).unwrap_or(1);
        let lines = u32::try_from(lines).map_err(|_| resource("drop cap line"))?;
        if lines < 2 {
            return Ok(None);
        }
        let first_text: String = paragraph
            .runs
            .iter()
            .take_while(|run| matches!(run, DocRun::Text(text) if text.list_label.is_none()))
            .filter_map(|run| match run {
                DocRun::Text(text) => Some(text.text.as_str()),
                _ => None,
            })
            .collect();
        let count = match attribute("length") {
            Some("word") => first_text
                .chars()
                .take_while(|c| !c.is_whitespace())
                .count(),
            // (A length past the text is the whole text.)
            Some(value) => {
                unsigned(value).map_or(1, |length| usize::try_from(length).unwrap_or(usize::MAX))
            }
            None => 1,
        }
        .min(first_text.chars().count());
        if count == 0 {
            return Ok(None);
        }
        // Take the first `count` characters from the leading text runs.
        // The whole leading runs move out in one drain; at most one more run
        // splits.
        let mut remaining = count;
        let mut whole = 0;
        for run in &paragraph.runs {
            let DocRun::Text(text) = run else {
                break;
            };
            let chars = text.text.chars().count();
            if remaining == 0 || chars > remaining {
                break;
            }
            remaining -= chars;
            whole += 1;
        }
        let mut cap_runs: Vec<DocRun> = paragraph.runs.drain(..whole).collect();
        if remaining > 0 {
            if let Some(DocRun::Text(text)) = paragraph.runs.first_mut() {
                // The run splits in two: the text moves, the second run's
                // properties are a copy.
                let original = std::mem::take(&mut text.text);
                let split: String = original.chars().take(remaining).collect();
                let rest: String = original.chars().skip(remaining).collect();
                drop(original);
                let mut head = text.as_ref().clone();
                head.text = split;
                text.text = rest;
                cap_runs.push(DocRun::Text(Box::new(head)));
            }
        }
        let size = paragraph.default_font_size.unwrap_or(12.0);
        let line = paragraph
            .line_spacing
            .as_ref()
            .map_or(size * 1.15, |spacing| match spacing.rule.as_str() {
                "auto" => size * 1.15 * spacing.value,
                _ => spacing.value,
            });
        let cap_size = line * f64::from(lines) / 1.15;
        // A character style for the cap (§19.494 style:style-name).
        let styled = attribute("style-name")
            .and_then(|name| self.find_style(Family::Text, name))
            .map(|style| self.style_chain(style))
            .transpose()?;
        // The cap style's properties over the paragraph's (§16.2), resolved
        // once per script class of the cap runs (§20.358: a run holds
        // characters of one class).
        let contexts = styled.map(|chain| {
            vec![
                TextContext {
                    styles: paragraph_chain,
                    parent: None,
                    link: None,
                    field_in: None,
                },
                TextContext {
                    styles: chain,
                    parent: Some(0),
                    link: None,
                    field_in: None,
                },
            ]
        });
        let mut by_class: Vec<(ScriptClass, text::RunProperties)> = Vec::new();
        for run in &mut cap_runs {
            if let DocRun::Text(text) = run {
                budget::tick(1)?;
                if let Some(contexts) = &contexts {
                    let class = if text.cs == Some(true) {
                        ScriptClass::Complex
                    } else {
                        text.text
                            .chars()
                            .find_map(crate::script::table_22)
                            .unwrap_or(ScriptClass::Latin)
                    };
                    let index = match by_class.iter().position(|(known, _)| *known == class) {
                        Some(index) => index,
                        None => {
                            by_class.push((class, self.run_properties(contexts, 1, class)?));
                            by_class.len() - 1
                        }
                    };
                    let mut replacement = by_class[index].1.text_run();
                    replacement.text = std::mem::take(&mut text.text);
                    **text = replacement;
                }
                text.font_size = cap_size;
                text.font_size_cs = Some(cap_size);
            }
        }
        let distance = attribute("distance")
            .and_then(|v| length_pt(v).ok())
            .unwrap_or(0.0);
        Ok(Some(DocParagraph {
            alignment: "left".into(),
            indent_left: paragraph.indent_left,
            runs: cap_runs,
            default_font_size: Some(cap_size),
            frame_pr: Some(Box::new(docx_model::FramePr {
                drop_cap: "drop".into(),
                lines,
                wrap: "around".into(),
                h_anchor: "text".into(),
                v_anchor: "text".into(),
                h_rule: "auto".into(),
                h_space: distance,
                ..docx_model::FramePr::default()
            })),
            ..DocParagraph::default()
        }))
    }

    /// Whether the body already holds content before the current block (a
    /// page style named on the first paragraph starts no new page).
    /// Whether the current story holds a block other than a section marker
    /// (O(1): the markers in it are counted as they are pushed).
    fn has_body_content(&self) -> bool {
        self.blocks.len() > self.section_markers
    }

    /// The width of every text column at the current block, or None where the
    /// columns differ: the column a block falls in is known to the layout only.
    fn column_width(&self) -> Option<f64> {
        let columns = self.sections.last().and_then(|s| s.columns.as_ref());
        match columns.map(|columns| columns.cols.as_slice()) {
            None | Some([]) => Some(self.text_width),
            Some([first, rest @ ..]) => rest
                .iter()
                .all(|column| (column.width_pt - first.width_pt).abs() < 0.05)
                .then_some(first.width_pt),
        }
    }

    /// Text area of the current master page.
    fn apply_page_geometry(&mut self) {
        let geometry = self.pages.geometry(&self.current_master);
        self.text_width = geometry.text_width;
        self.text_height = geometry.text_height;
        self.page_left_margin = geometry.left;
        self.page_right_margin = geometry.right;
        self.page_writing = (
            self.pages.plain_horizontal(&self.current_master),
            self.pages.horizontal(&self.current_master),
        );
    }

    /// Every style lookup by name goes through these.
    fn find_style(&self, family: Family, name: &str) -> Option<StyleRef<'a>> {
        self.sheet.find(self.scope, family, name)
    }

    fn find_common_style(&self, family: Family, name: &str) -> Option<StyleRef<'a>> {
        self.sheet.find_common(family, name)
    }

    fn find_list_style(&self, name: &str) -> Option<&'a crate::style::ListStyle> {
        self.sheet.find_list(self.scope, name)
    }

    /// A drawing definition by kind and name. A definition is shared, so
    /// each use reads its source again: every use takes steps for it.
    fn definition(
        &self,
        kind: &'static str,
        name: &str,
    ) -> Result<Option<roxmltree::Node<'a, 'a>>, String> {
        let Some((node, bytes)) = self.defs.get(kind, name) else {
            return Ok(None);
        };
        rescan(bytes)?;
        Ok(Some(node))
    }

    /// The §16.2 search order of a paragraph: its style's chain, the styles
    /// of the cell or shape holding it (`container`), then the paragraph
    /// default style. Also returns the length of the paragraph's own chain.
    fn paragraph_chain(
        &mut self,
        name: Option<&str>,
    ) -> Result<(Vec<StyleRef<'a>>, usize), String> {
        let mut chain: Vec<StyleRef<'a>> =
            match name.and_then(|name| self.find_style(Family::Paragraph, name)) {
                Some(style) => self.style_chain(style)?.to_vec(),
                None => Vec::new(),
            };
        let own = chain.len();
        chain.extend(self.container.iter().copied());
        if chain.len() > MAX_SEARCH_ORDER {
            return Err(resource("style search order"));
        }
        if let Some(default) = self.sheet.default_style(Family::Paragraph) {
            chain.push(default);
        }
        Ok((chain, own))
    }

    /// A style's parent chain, built once per style.
    fn style_chain(&mut self, style: StyleRef<'a>) -> Result<Rc<[StyleRef<'a>]>, String> {
        let key: *const Style = style.style();
        if let Some(chain) = self.chains.get(&key) {
            return Ok(chain.clone());
        }
        // A cyclic or too deep parent chain reads as the style alone
        // (LibreOffice ignores the broken link).
        let chain: Rc<[StyleRef<'a>]> = match self.sheet.chain(style) {
            Ok(chain) => chain.into(),
            Err(error) if crate::error::is_invalid(&error) => vec![style].into(),
            Err(error) => return Err(error),
        };
        self.chains.insert(key, chain.clone());
        Ok(chain)
    }

    /// Paragraph properties (§17.6) mapped onto the DOCX paragraph.
    fn paragraph_properties(
        &mut self,
        chain: &[StyleRef<'a>],
        cascade: &Cascade<'a>,
    ) -> Result<Collected, String> {
        let length = |name: &str| -> f64 {
            cascade
                .get(NS_FO, name)
                .and_then(|value| length_pt(value).ok())
                .unwrap_or(0.0)
        };
        // The paragraph's font size, for the properties measured in it.
        let font_size = text::paragraph_font_size(&Cascade::build(chain.to_vec(), TEXT)?);
        let rtl = matches!(cascade.get(NS_STYLE, "writing-mode"), Some("rl-tb" | "rl"));
        // DOCX alignment is logical in a right-to-left paragraph (left is the
        // start edge); ODF's start/end are logical, left/right physical
        // (XSL §7.15.9).
        let alignment = match cascade.get(NS_FO, "text-align") {
            None | Some("start") => "left",
            Some("end") => "right",
            Some("left") => {
                if rtl {
                    "right"
                } else {
                    "left"
                }
            }
            Some("right") => {
                if rtl {
                    "left"
                } else {
                    "right"
                }
            }
            Some("center") => "center",
            // §20.216 fo:text-align-last: a justified last line too.
            Some("justify") if cascade.get(NS_FO, "text-align-last") == Some("justify") => {
                "distribute"
            }
            Some("justify") => "both",
            Some(_) => "left",
        };
        // Line height controls (§20.204 fo:line-height, §20.317
        // style:line-height-at-least, §20.318 style:line-spacing).
        let line_spacing = match (
            cascade.get(NS_FO, "line-height"),
            cascade.get(NS_STYLE, "line-height-at-least"),
            cascade.get(NS_STYLE, "line-spacing"),
        ) {
            (Some(value), _, _) if value.ends_with('%') => {
                // LibreOffice scales the natural line height by the
                // percentage (DOCX "auto" with the same multiple), where ODF
                // 1.4 defines it on the font size: the LibreOffice reading
                // (user-approved compatibility rule, 2026-10-31).
                percent(value)
                    .ok()
                    .filter(|v| *v > 0.0)
                    .map(|multiple| LineSpacing {
                        value: multiple,
                        rule: "auto".into(),
                        explicit: true,
                    })
            }
            (Some("normal"), _, _) | (None, None, None) => None,
            (Some(value), _, _) => {
                length_pt(value)
                    .ok()
                    .filter(|v| *v > 0.0)
                    .map(|value| LineSpacing {
                        value,
                        rule: "exact".into(),
                        explicit: true,
                    })
            }
            (None, Some(value), _) => {
                length_pt(value)
                    .ok()
                    .filter(|v| *v > 0.0)
                    .map(|value| LineSpacing {
                        value,
                        rule: "atLeast".into(),
                        explicit: true,
                    })
            }
            // Leading (extra space between lines) has no DOCX rule; it is
            // approximated as a proportional height over a 1.15 natural line
            // of the paragraph's font (not measured).
            (None, None, Some(value)) => {
                length_pt(value)
                    .ok()
                    .filter(|v| *v != 0.0)
                    .and_then(|lead| {
                        let size = font_size;
                        let natural = size * 1.15;
                        ((natural + lead) / natural > 0.0).then(|| LineSpacing {
                            value: (natural + lead) / natural,
                            rule: "auto".into(),
                            explicit: true,
                        })
                    })
            }
        };
        let count =
            |name: &str| -> u64 { cascade.get(NS_FO, name).and_then(unsigned).unwrap_or(0) };
        // DOCX widow control is two lines; any ODF widow or orphan count of
        // two or more turns it on.
        let widow_control = count("widows") >= 2 || count("orphans") >= 2;
        let breaking = |name: &str| cascade.get(NS_FO, name);
        let mut indent_left = length("margin-left");
        let mut indent_right = length("margin-right");
        let mut indent_first = length("text-indent");
        // §20.256 style:auto-text-indent: a first-line indent of one em
        // (LibreOffice uses the font size).
        if cascade.get(NS_STYLE, "auto-text-indent") == Some("true") {
            indent_first = font_size;
        }
        let mut top = length("margin-top");
        let mut bottom = length("margin-bottom");
        // Relative margins (percentages of the parent style's) are resolved
        // against the parent value in the chain.
        let automatic_indent = cascade.get(NS_STYLE, "auto-text-indent") == Some("true");
        for (name, value) in [
            ("margin-left", &mut indent_left),
            ("margin-right", &mut indent_right),
            ("text-indent", &mut indent_first),
            ("margin-top", &mut top),
            ("margin-bottom", &mut bottom),
        ] {
            // (§20.256: an automatic indent leaves fo:text-indent unused.)
            if name == "text-indent" && automatic_indent {
                continue;
            }
            if let Some(relative) = cascade.get(NS_FO, name).filter(|v| v.ends_with('%')) {
                *value = relative_length(chain, PARAGRAPH, NS_FO, name, relative);
            }
        }
        let shading = paragraph_fill(cascade, &Cascade::build(chain.to_vec(), LOEXT_GRAPHIC)?);
        // Borders and padding (§20.183, §20.217): a bordered side keeps its
        // padding as the border's distance from the text; LibreOffice also
        // insets an unbordered side's text by its padding, which DOCX
        // expresses as indent (left/right) or spacing (top/bottom).
        let edges = border_edges(cascade);
        let padding = padding_values(cascade);
        let mut borders = ParagraphBorders::default();
        let mut any_border = false;
        for (side, edge) in edges.into_iter().enumerate() {
            match edge {
                Some(mut edge) => {
                    any_border = true;
                    edge.space = padding[side];
                    // LibreOffice measures the paragraph indents to the
                    // border's outside; DOCX to the text.
                    match side {
                        1 => indent_left += padding[1] + edge.width,
                        3 => indent_right += padding[3] + edge.width,
                        _ => {}
                    }
                    match side {
                        0 => borders.top = Some(edge),
                        1 => borders.left = Some(edge),
                        2 => borders.bottom = Some(edge),
                        _ => borders.right = Some(edge),
                    }
                }
                None => match side {
                    0 => top += padding[0],
                    1 => indent_left += padding[1],
                    2 => bottom += padding[2],
                    _ => indent_right += padding[3],
                },
            }
        }
        // style:join-border (default true) draws one box around consecutive
        // paragraphs with equal borders, without a line between them, as the
        // DOCX layout does for identical borders. Boxes that are not joined
        // keep a line between them.
        if any_border
            && borders.top.is_some()
            && borders.bottom.is_some()
            && cascade.get(NS_STYLE, "join-border") == Some("false")
        {
            borders.between = borders.bottom.clone();
        }
        let autospace = cascade.get(NS_STYLE, "text-autospace").map(|v| v != "none");
        // Justified lines that may compress their spaces: LibreOffice's
        // JustifyLinesWithShrinking, or a minimum word spacing below 100%
        // (`loext:word-spacing-minimum`), as Word's mode-15 justification.
        let justified_compression = self.settings.shrink
            || cascade
                .get(NS_LOEXT, "word-spacing-minimum")
                .and_then(|v| percent(v).ok())
                .is_some_and(|v| v < 1.0);
        // LibreOffice's placement of fixed and minimum lines, within its
        // measured scope: horizontal pages without a layout grid, and
        // paragraphs that do not snap to a page's grid. Vertical pages and
        // snapping paragraphs keep the DOCX placement, which the corpus
        // matches better there.
        // A proportional line below 100% is placed as a fixed line of its
        // own height (SwTextFormatter::CalcRealHeight: the ascent becomes
        // four fifths of the shrunk line; 80% control lines in Hiragino
        // Sans and Liberation Serif).
        let line_extra_above = line_spacing.as_ref().is_some_and(|spacing| {
            matches!(spacing.rule.as_str(), "exact" | "atLeast")
                || (spacing.rule == "auto" && spacing.value < 1.0)
        }) && (self.page_writing.0
            || (self.page_writing.1
                && cascade.get(NS_STYLE, "snap-to-layout-grid") == Some("false")));
        let paragraph = DocParagraph {
            alignment: alignment.into(),
            indent_left,
            indent_right,
            indent_first,
            line_spacing,
            keep_next: cascade.get(NS_FO, "keep-with-next") == Some("always"),
            keep_lines: cascade.get(NS_FO, "keep-together") == Some("always"),
            widow_control,
            page_break_before: breaking("break-before") == Some("page")
                && self.story == Story::Body,
            shading,
            borders: any_border.then_some(borders),
            bidi: rtl.then_some(true),
            justified_compression: justified_compression
                && matches!(alignment, "both" | "distribute"),
            // LibreOffice places a minimum line's extra height above the
            // text and a fixed line's baseline at four fifths of its height
            // (SwTextFormatter::CalcRealHeight; rr3 fixed-line controls).
            line_extra_above,
            // LibreOffice applies paragraph indents from the edge of the
            // area beside a wrapped float (measured: a hanging list item
            // beside a left float starts its label at the float's edge plus
            // the first-line position).
            indents_from_floats: true,
            // §20.302 style:punctuation-wrap hanging, §20.296 style:line-break
            // strict, §20.346 style:text-autospace.
            overflow_punct: cascade.get(NS_STYLE, "punctuation-wrap") != Some("simple"),
            kinsoku: cascade.get(NS_STYLE, "line-break").map(|v| v == "strict"),
            auto_space_de: autospace,
            auto_space_dn: autospace,
            snap_to_grid: cascade
                .get(NS_STYLE, "snap-to-layout-grid")
                .map(|v| v == "true"),
            ..DocParagraph::default()
        };
        if breaking("break-before") == Some("column") && self.story == Story::Body {
            self.blocks.push(Block::ColumnBreak);
        }
        Ok(Collected {
            paragraph,
            top,
            bottom,
            contextual: cascade.get(NS_STYLE, "contextual-spacing") == Some("true"),
            named_style: None,
            area: 0,
            page_break_after: breaking("break-after") == Some("page") && self.story == Story::Body,
            column_break_after: breaking("break-after") == Some("column")
                && self.story == Story::Body,
            floating: Vec::new(),
        })
    }

    /// Custom tab stops (§17.8 `style:tab-stops`), positioned from the text
    /// area: LibreOffice measures them from the paragraph indent unless
    /// TabsRelativeToIndent is off (Word-derived documents).
    fn tab_stops(
        &mut self,
        cascade: &Cascade<'a>,
        indent_left: f64,
    ) -> Result<Vec<TabStop>, String> {
        let Some(elements) = cascade.element("tab-stops") else {
            return Ok(Vec::new());
        };
        let origin = if self.settings.tabs_relative.unwrap_or(true) {
            indent_left
        } else {
            0.0
        };
        let mut stops = Vec::new();
        for stop in elements.iter().flat_map(|e| &e.children) {
            let attribute = |ns: &str, name: &str| {
                stop.attributes
                    .get(&(ns.to_string(), name.to_string()))
                    .map(String::as_str)
            };
            let Some(position) = attribute(NS_STYLE, "position").and_then(|v| length_pt(v).ok())
            else {
                continue;
            };
            let alignment = match attribute(NS_STYLE, "type") {
                Some("center") => "center",
                Some("right") => "right",
                Some("char") => "decimal",
                _ => "left",
            };
            let leader_text = attribute(NS_STYLE, "leader-text");
            let leader = match (attribute(NS_STYLE, "leader-style"), leader_text) {
                (_, Some(".")) | (Some("dotted"), _) => "dot",
                (_, Some("-")) | (Some("dash" | "long-dash"), _) => "hyphen",
                (_, Some("_")) | (Some("solid"), _) => "underscore",
                (_, Some("·")) | (Some("dot-dash" | "dot-dot-dash"), _) => "middleDot",
                _ => "none",
            };
            budget::tick(1)?;
            stops.push(TabStop {
                pos: origin + position,
                alignment: alignment.into(),
                leader: leader.into(),
            });
        }
        stops.sort_by(|a, b| a.pos.total_cmp(&b.pos));
        Ok(stops)
    }

    /// `chars` more characters in the paragraph being read, against the
    /// per-paragraph bound.
    fn admit_chars(&self, chars: usize, inline: &Inline<'a>) -> Result<(), String> {
        if inline.tokens.len().saturating_add(chars) > MAX_PARAGRAPH_CHARS {
            return Err(resource("paragraph character"));
        }
        Ok(())
    }

    /// A package file linked from content (Part 2 §3.7, relative to the
    /// package root where content.xml and styles.xml sit): its package path,
    /// which keys the retained resource, and its sniffed media type. Links
    /// outside the package or to missing files yield `None` (nothing to
    /// draw); each file is retained once.
    fn package_image(&mut self, href: &str) -> Result<Option<(String, &'static str)>, String> {
        let path = match iri::resolve("content.xml", href) {
            Some(iri::Target::Package {
                path,
                fragment: None,
            }) if !path.is_empty() && !path.ends_with('/') => path,
            _ => return Ok(None),
        };
        if let Some(mime_type) = self.image_types.get(&path) {
            return Ok(Some((path, mime_type)));
        }
        if !self.package.contains(&path) || self.rejected_images.contains(&path) {
            return Ok(None);
        }
        let bytes = self
            .package
            .session()
            .run_operation("odf-image", |operation| operation.read_bytes(&path))?;
        budget::tick(1)?;
        let Some((bytes, mime_type)) = picture(bytes) else {
            self.rejected_images.insert(path);
            return Ok(None);
        };
        self.image_types.insert(path.clone(), mime_type);
        self.intrinsic
            .insert(path.clone(), image::intrinsic_size(&bytes));
        self.images.push(OwnedDocumentResource {
            key: path.clone(),
            mime_type: mime_type.to_string(),
            bytes,
        });
        Ok(Some((path, mime_type)))
    }

    /// Embedded picture data (`office:binary-data`, base64), retained under a
    /// synthetic key.
    fn binary_image(&mut self, data: &str) -> Result<Option<(String, &'static str)>, String> {
        budget::tick(1)?;
        let Some(bytes) = image::base64(data) else {
            return Ok(None);
        };
        let Some((bytes, mime_type)) = picture(bytes) else {
            return Ok(None);
        };
        let key = format!("odt-binary/{}", self.images.len());
        self.image_types.insert(key.clone(), mime_type);
        self.intrinsic
            .insert(key.clone(), image::intrinsic_size(&bytes));
        self.images.push(OwnedDocumentResource {
            key: key.clone(),
            mime_type: mime_type.to_string(),
            bytes,
        });
        Ok(Some((key, mime_type)))
    }

    /// A retained picture's intrinsic size (scanned once, when the picture
    /// is retained).
    fn intrinsic_size(&self, key: &str) -> Option<(f64, f64)> {
        self.intrinsic.get(key).copied().flatten()
    }

    /// One paragraph against the document-wide paragraph bound.
    fn count_paragraph(&mut self) -> Result<(), String> {
        self.paragraph_count += 1;
        if self.paragraph_count > MAX_PARAGRAPHS {
            return Err(resource("paragraph count"));
        }
        budget::tick(1)
    }

    fn occurrence(&mut self, prefix: &str) -> String {
        self.next_occurrence += 1;
        format!("odt/{prefix}/{}", self.next_occurrence)
    }

    /// Paragraph gaps (measured against LibreOffice): the previous block's
    /// bottom margin and the next one's top margin add, or the larger one
    /// applies (settings.xml AddParaTableSpacing). `style:contextual-spacing`
    /// works between paragraphs of one named style in one content area: on
    /// both it removes the gap, on the first alone its bottom margin, and on
    /// the second alone its top margin, but only where the larger margin
    /// applies. The gap is emitted as the next paragraph's space before with
    /// space after 0, so the DOCX max(after, before) rule reproduces it; a
    /// gap above a table goes to the preceding paragraph's space after, as does
    /// the last paragraph's own bottom margin where `end_margin` keeps it.
    fn finish_blocks(
        &mut self,
        blocks: Vec<Block>,
        end_margin: bool,
    ) -> Result<Vec<Finished>, String> {
        let larger = self.settings.larger_margin;
        let gap = |bottom: f64, top: f64| {
            if larger {
                bottom.max(top)
            } else {
                bottom + top
            }
        };
        let mut out: Vec<Finished> = Vec::with_capacity(blocks.len());
        // The previous flow block's bottom margin and contextual identity.
        let mut previous: Option<(f64, bool, Option<*const Style>, u32)> = None;
        let mut break_pending = false;
        let mut column_pending = false;
        for block in blocks {
            match block {
                Block::Paragraph(collected) => {
                    let mut collected = *collected;
                    let mut paragraph = std::mem::take(&mut collected.paragraph);
                    paragraph.page_break_before |= break_pending;
                    let restart = paragraph.page_break_before || column_pending;
                    paragraph.space_before = match previous {
                        None => collected.top,
                        Some(_) if restart => collected.top,
                        Some((bottom, contextual, named, area)) => {
                            let same = area == collected.area
                                && named.is_some()
                                && named == collected.named_style;
                            match (same && contextual, same && collected.contextual) {
                                (true, true) => 0.0,
                                (true, false) => collected.top,
                                (false, true) if larger => bottom,
                                _ => gap(bottom, collected.top),
                            }
                        }
                    };
                    // Spacing taller than the page body pushes the paragraph
                    // past any page in LibreOffice too; it is capped so the
                    // paragraph's first line (about 1.5 em) still fits a
                    // page, which the DOCX pagination requires.
                    let line = paragraph.default_font_size.unwrap_or(12.0) * 1.5;
                    paragraph.space_before = paragraph
                        .space_before
                        .min((self.text_height - line).max(0.0));
                    paragraph.space_after = 0.0;
                    paragraph.contextual_spacing = false;
                    if let (false, false, Some((bottom, ..))) =
                        (collected.floating.is_empty(), restart, previous)
                    {
                        // A frame is placed below the bottom margin above it,
                        // not below the top margin of its own paragraph. No
                        // spaces fold across the table, so the gap is split
                        // and the paragraph itself stays.
                        if let Some(Finished::Element(BodyElement::Paragraph(p))) = out.last_mut() {
                            p.space_after = bottom.min(paragraph.space_before);
                            paragraph.space_before -= p.space_after;
                        }
                    }
                    break_pending = collected.page_break_after;
                    column_pending = false;
                    previous = Some((
                        collected.bottom,
                        collected.contextual,
                        collected.named_style,
                        collected.area,
                    ));
                    if !collected.floating.is_empty() && paragraph.page_break_before {
                        // The break comes before the frame, as the property
                        // it is: a page that starts there satisfies it.
                        paragraph.page_break_before = false;
                        let mut start = page_break();
                        if let BodyElement::PageBreak {
                            page_break_before, ..
                        } = &mut start
                        {
                            *page_break_before = Some(true);
                        }
                        out.push(Finished::Element(start));
                    }
                    out.extend(
                        collected
                            .floating
                            .into_iter()
                            .map(|table| Finished::Element(BodyElement::Table(Box::new(table)))),
                    );
                    out.push(Finished::Element(BodyElement::Paragraph(Box::new(
                        paragraph,
                    ))));
                    if collected.column_break_after {
                        out.push(Finished::Element(BodyElement::ColumnBreak {
                            leading_line: None,
                        }));
                        column_pending = true;
                    }
                }
                Block::Table(table) => {
                    let TableBlock {
                        table,
                        top,
                        bottom,
                        page_break_before,
                        page_break_after,
                    } = *table;
                    if page_break_before || break_pending {
                        out.push(Finished::Element(page_break()));
                    } else if let Some((bottom_before, ..)) = previous {
                        // The gap above the table: carried by the preceding
                        // paragraph's space after.
                        if let Some(Finished::Element(BodyElement::Paragraph(p))) = out
                            .iter_mut()
                            .rev()
                            .find(|f| !matches!(f, Finished::Section(_)))
                        {
                            p.space_after = gap(bottom_before, top);
                        }
                    }
                    break_pending = page_break_after;
                    column_pending = false;
                    previous = Some((bottom, false, None, self.area));
                    out.push(Finished::Element(BodyElement::Table(Box::new(table))));
                }
                Block::ColumnBreak => {
                    out.push(Finished::Element(BodyElement::ColumnBreak {
                        leading_line: None,
                    }));
                    column_pending = true;
                }
                Block::Section(index) => out.push(Finished::Section(index)),
            }
        }
        if end_margin {
            if let (Some((bottom, ..)), Some(Finished::Element(BodyElement::Paragraph(p)))) =
                (previous, out.last_mut())
            {
                p.space_after = bottom;
            }
        }
        if break_pending && self.story == Story::Body {
            out.push(Finished::Element(page_break()));
        }
        Ok(out)
    }

    /// A contained story's elements (section marks do not occur there).
    fn finish_story(
        &mut self,
        blocks: Vec<Block>,
        end_margin: bool,
    ) -> Result<Vec<BodyElement>, String> {
        Ok(self
            .finish_blocks(blocks, end_margin)?
            .into_iter()
            .filter_map(|finished| match finished {
                Finished::Element(element) => Some(element),
                Finished::Section(_) => None,
            })
            .collect())
    }

    /// Cell content: paragraphs and nested tables.
    fn finish_cell(&mut self, elements: Vec<BodyElement>) -> Vec<CellElement> {
        elements
            .into_iter()
            .filter_map(|element| match element {
                BodyElement::Paragraph(p) => Some(CellElement::Paragraph(p)),
                BodyElement::Table(t) => Some(CellElement::Table(t)),
                _ => None,
            })
            .collect()
    }

    fn finish_body(
        &mut self,
        blocks: Vec<Block>,
    ) -> Result<(Vec<BodyElement>, SectionMarks), String> {
        let finished = self.finish_blocks(blocks, false)?;
        let mut body = Vec::with_capacity(finished.len());
        // (body index before which a section starts, section index)
        let mut marks = Vec::new();
        for item in finished {
            match item {
                Finished::Element(element) => body.push(element),
                Finished::Section(index) => marks.push((body.len(), index)),
            }
        }
        if !self.pending_anchors.is_empty() {
            let runs = std::mem::take(&mut self.pending_anchors);
            body.push(BodyElement::Paragraph(Box::new(anchor_paragraph(runs))));
        }
        Ok((body, marks))
    }
}

/// (body index before which a section starts, section index).
type SectionMarks = Vec<(usize, usize)>;

enum Finished {
    Element(BodyElement),
    Section(usize),
}

fn page_break() -> BodyElement {
    BodyElement::PageBreak {
        origin: None,
        parity: None,
        same_paragraph_as_previous: None,
        page_break_before: None,
        break_line: None,
        break_line_split_mark: None,
    }
}

/// An empty paragraph carrying drawings left without a following paragraph.
fn anchor_paragraph(runs: Vec<DocRun>) -> DocParagraph {
    let host = TextRun {
        font_size: 12.0,
        ..TextRun::default()
    };
    DocParagraph {
        alignment: "left".into(),
        runs: runs
            .into_iter()
            .flat_map(|run| text::with_anchor_host(run, &host))
            .collect(),
        ..DocParagraph::default()
    }
}

/// A relative length (`NN%`) resolved against the nearest absolute value of
/// the same attribute further up the chain (§20.204: percentages refer to
/// the parent style's value).
fn relative_length(
    chain: &[StyleRef<'_>],
    group: Group,
    namespace: &str,
    name: &str,
    relative: &str,
) -> f64 {
    let key = (namespace.to_string(), name.to_string());
    let mut factor = percent(relative).unwrap_or(1.0);
    let mut seen_first = false;
    for style in chain {
        let Some(value) = style.group(group).and_then(|g| g.attributes.get(&key)) else {
            continue;
        };
        if !seen_first {
            seen_first = true;
            continue;
        }
        if value.ends_with('%') {
            factor *= percent(value).unwrap_or(1.0);
            continue;
        }
        return length_pt(value).unwrap_or(0.0) * factor;
    }
    0.0
}

/// A paragraph's background (§20.175 fo:background-color, or LibreOffice's
/// area fill `loext:graphic-properties`, whose solid colour wins when both
/// are written; a gradient or bitmap fill draws its first colour).
fn paragraph_fill(paragraph: &Cascade<'_>, fill: &Cascade<'_>) -> Option<String> {
    match fill.get(NS_DRAW, "fill") {
        Some("none") => return None,
        Some("solid") => {
            if let Some(color) = fill
                .get(NS_DRAW, "fill-color")
                .and_then(|c| hex_color(c).ok())
            {
                return Some(color);
            }
        }
        Some("gradient" | "hatch" | "bitmap") => {
            if let Some(color) = fill
                .get(NS_DRAW, "fill-color")
                .and_then(|c| hex_color(c).ok())
            {
                return Some(color);
            }
        }
        _ => {}
    }
    match paragraph.get(NS_FO, "background-color") {
        None | Some("transparent") => None,
        Some(value) => hex_color(value).ok(),
    }
}

/// The four sides' borders (top, left, bottom, right) of a property group:
/// `fo:border` and its side-specific forms (§20.183), side wins.
fn border_edges(cascade: &Cascade<'_>) -> [Option<ParaBorderEdge>; 4] {
    let all = cascade.get(NS_FO, "border");
    let widths = cascade.get(NS_STYLE, "border-line-width");
    ["top", "left", "bottom", "right"].map(|side| {
        let value = cascade.get(NS_FO, &format!("border-{side}")).or(all)?;
        let width = cascade
            .get(NS_STYLE, &format!("border-line-width-{side}"))
            .or(widths);
        let spec = parse_border(value, width)?;
        Some(ParaBorderEdge {
            style: spec.style.to_string(),
            color: spec.color,
            width: spec.width,
            space: 0.0,
        })
    })
}

/// `fo:padding` and its sides (§20.217), side wins.
fn padding_values(cascade: &Cascade<'_>) -> [f64; 4] {
    let all = cascade.get(NS_FO, "padding");
    ["top", "left", "bottom", "right"].map(|side| {
        cascade
            .get(NS_FO, &format!("padding-{side}"))
            .or(all)
            .and_then(|v| length_pt(v).ok())
            .unwrap_or(0.0)
            .max(0.0)
    })
}

/// A parsed border: DOCX style name, colour and width (pt).
pub(crate) struct BorderSpecOdf {
    pub style: &'static str,
    pub color: Option<String>,
    pub width: f64,
}

/// `fo:border` (§20.183, XSL `border`): "none", or a width, a style and a
/// colour in any order. A double line's total width is the inner, gap and
/// outer widths of `style:border-line-width` (§20.185) when given.
pub(crate) fn parse_border(value: &str, line_width: Option<&str>) -> Option<BorderSpecOdf> {
    let value = value.trim();
    if value.is_empty() || value == "none" || value == "hidden" {
        return None;
    }
    let mut width = None;
    let mut style = None;
    let mut color = None;
    for part in value.split_whitespace() {
        if let Ok(length) = length_pt(part) {
            width = Some(length);
        } else if part.starts_with('#') {
            color = hex_color(part).ok();
        } else if let Some(keyword) = crate::odf_props::border_width_keyword(part) {
            // The keyword widths every reader shares.
            width = Some(keyword);
        } else {
            match part {
                "none" | "hidden" => return None,
                "solid" | "double" | "dotted" | "dashed" | "groove" | "ridge" | "inset"
                | "outset" | "dash-dot" | "dash-dot-dot" | "fine-dashed" | "double-thin" => {
                    style = Some(part)
                }
                _ => {}
            }
        }
    }
    let mut width = width.unwrap_or(0.75);
    // §20.185: the component widths describe a double line only.
    if let Some(parts) = line_width.filter(|_| matches!(style, Some("double" | "double-thin"))) {
        let sum: f64 = parts
            .split_whitespace()
            .filter_map(|p| length_pt(p).ok())
            .sum();
        if sum > 0.0 {
            width = sum;
        }
    }
    if width <= 0.0 {
        return None;
    }
    let style = match style.unwrap_or("solid") {
        "double" | "double-thin" => "double",
        "dotted" => "dotted",
        "dashed" | "fine-dashed" => "dashed",
        "dash-dot" => "dotDash",
        "dash-dot-dot" => "dotDotDash",
        "groove" => "threeDEngrave",
        "ridge" => "threeDEmboss",
        "inset" => "inset",
        "outset" => "outset",
        _ => "single",
    };
    Some(BorderSpecOdf {
        style,
        color,
        width,
    })
}

/// ODF lengths (Part 3 §18.3.18): cm, mm, in, pt, pc, px (1/96 in), and the
/// LibreOffice twip unit "twip"? (not ODF; not accepted).
pub fn length_pt(value: &str) -> Result<f64, String> {
    let value = value.trim();
    let split = value
        .find(|c: char| c.is_ascii_alphabetic())
        .ok_or_else(|| invalid("a length has no unit"))?;
    let (number, unit) = value.split_at(split);
    let number: f64 = number
        .trim()
        .parse()
        .map_err(|_| invalid("a length is not a number"))?;
    let factor = match unit {
        "pt" => 1.0,
        "cm" => 72.0 / 2.54,
        "mm" => 72.0 / 25.4,
        "in" | "inch" => 72.0,
        "pc" => 12.0,
        "px" => 0.75,
        _ => return Err(invalid("a length has an unknown unit")),
    };
    let points = number * factor;
    if !points.is_finite() || points.abs() > 1.0e6 {
        return Err(invalid("a length is out of range"));
    }
    Ok(points)
}

fn percent(value: &str) -> Result<f64, String> {
    let number = value
        .trim()
        .strip_suffix('%')
        .ok_or_else(|| invalid("a percentage has no %"))?;
    let number: f64 = number
        .trim()
        .parse()
        .map_err(|_| invalid("a percentage is not a number"))?;
    if !number.is_finite() || !(-100_000.0..=100_000.0).contains(&number) {
        return Err(invalid("a percentage is out of range"));
    }
    Ok(number / 100.0)
}

fn hex_color(value: &str) -> Result<String, String> {
    let hex = value
        .trim()
        .strip_prefix('#')
        .filter(|h| h.len() == 6 && h.chars().all(|c| c.is_ascii_hexdigit()))
        .ok_or_else(|| invalid("a colour is not #rrggbb"))?;
    Ok(hex.to_ascii_lowercase())
}

/// Facts of a run's font for an object placed in its line.
fn font_facts_of(run: &TextRun) -> RunFontFacts {
    RunFontFacts {
        vanish: None,
        font_family: run.font_family.clone(),
        font_family_high_ansi: run.font_family_high_ansi.clone(),
        font_family_east_asia: run.font_family_east_asia.clone(),
        font_family_cs: run.font_family_cs.clone(),
        font_size: Some(run.font_size),
        font_size_cs: run.font_size_cs,
        bold: run.bold,
        italic: run.italic,
        ..RunFontFacts::default()
    }
}

/// A combining mark that begins a paragraph's text has no base character.
/// LibreOffice shapes each paragraph as text that begins there, so HarfBuzz
/// gives such a mark a dotted circle (U+25CC) as its base, drawn and advanced
/// like any character (hb-ot-shape.cc, hb_insert_dotted_circle). A mark later
/// in the paragraph keeps the character before it as its base, a space, tab,
/// line break, no-break space or punctuation included, and takes no
/// advance. Measured in LibreOffice 26.8 (30 pt Liberation Serif): U+0301,
/// U+0301 U+0308, U+05B4, U+0E31, U+20DD and U+FE0F at the paragraph start
/// draw a dotted circle (`Z` after U+0301 at 37.9 pt from 20.1 pt); after a
/// space, tab, `text:s`, line break, U+00A0, `-`, U+2014 or a digit, and
/// after U+200D at the start, they do not. HarfBuzz inserts the circle only
/// when the face has a U+25CC glyph; the reader cannot see the faces, so it
/// always inserts it (font demand loads a face that draws it).
fn dotted_circle_base(runs: &mut [DocRun]) {
    for run in runs.iter_mut() {
        match run {
            DocRun::Text(text) if text.text.is_empty() => continue,
            DocRun::Text(text) => {
                if text.text.chars().next().is_some_and(marks::is_mark) {
                    text.text.insert(0, '\u{25CC}');
                }
                return;
            }
            _ => return,
        }
    }
}

#[cfg(test)]
#[path = "odt_tests.rs"]
mod tests;

/// The source size of a subtree: one unit per node plus its name, attribute
/// and text bytes (what processing it again reads).
fn source_bytes(node: roxmltree::Node<'_, '_>) -> Result<usize, String> {
    let mut sum = 0usize;
    for n in node.subtree() {
        budget::tick(1)?;
        let own = 1
            + n.tag_name().name().len()
            + n.text().map_or(0, str::len)
            + n.attributes()
                .map(|a| a.name().len() + a.value().len() + 1)
                .sum::<usize>();
        sum = sum.saturating_add(own);
    }
    Ok(sum)
}

/// §20.328 style:page-number of a paragraph or table style that starts a
/// page style: a number restarts the page count there ("auto" continues
/// it).
fn page_start(properties: &Cascade<'_>) -> Result<Option<i64>, String> {
    Ok(xml::bounded_count(
        properties.get(NS_STYLE, "page-number"),
        i32::MAX as u64,
        "page number",
    )?
    .map(|start| start as i64))
}

/// A non-negative integer of any length, saturating: for values that are
/// compared or clamped to a range the document itself gives (a level, a
/// length within a text), where a larger number means the same as the
/// largest. Counts that size something go through [`xml::bounded_count`].
fn unsigned(value: &str) -> Option<u64> {
    let value = value.trim();
    let digits = value.strip_prefix('+').unwrap_or(value);
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    Some(digits.parse().unwrap_or(u64::MAX))
}

/// `text:outline-level` of a heading (§19.844; default 1), within the ten
/// levels LibreOffice and the DOCX model have.
fn outline_level(node: roxmltree::Node<'_, '_>) -> u32 {
    node.attribute((NS_TEXT, "outline-level"))
        .and_then(unsigned)
        .map_or(1, |level| level.clamp(1, 10) as u32)
}

/// The character data of a subtree, a step per node.
fn text_content(node: roxmltree::Node<'_, '_>) -> Result<String, String> {
    let mut out = String::new();
    for descendant in node.subtree() {
        budget::tick(1)?;
        if descendant.is_text() {
            out.push_str(descendant.text().unwrap_or(""));
        }
    }
    Ok(out)
}

/// Steps for reading `bytes` of source again (a repeated row or cell, a
/// shared definition): one, plus one per 64 bytes.
fn rescan(bytes: usize) -> Result<(), String> {
    budget::tick(1 + bytes / 64)
}

/// Picture bytes in a format the renderer draws, with their media type. A
/// StarView metafile (LibreOffice's object replacement format) is converted
/// to SVG.
fn picture(bytes: Vec<u8>) -> Option<(Vec<u8>, &'static str)> {
    if let Some(mime_type) = image::sniff(&bytes) {
        return Some((bytes, mime_type));
    }
    crate::svm::to_svg(&bytes, usize::MAX).map(|converted| (converted.svg, "image/svg+xml"))
}
