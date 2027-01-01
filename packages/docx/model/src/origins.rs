//! Where the content of a final view stands in the document as written.
//!
//! A tracked deletion that removes a paragraph mark, a row or a break gives
//! the view without markup blocks of its own. Which paragraph and run of the
//! markup view each of its paragraphs and runs was authored as is known only
//! where the two views are built from one source, never from their content: a
//! document repeats itself, and joined text is written anew. So the producer
//! names the source elements, and the names never leave the producer:
//! - each source element has a number that is the same in both views
//!   (`SourcePart::element`: the DOCX parser numbers the elements of a story;
//!   another producer may take any number that is stable, such as a position);
//! - [`DocParagraph::origin`] and `SectionPlacementWire::origin` name the
//!   elements that a paragraph, its runs and a section break come from;
//! - [`OriginIndex`] reads them off the markup view, then answers for the
//!   final view with [`FinalViewPlaces`], which is what the receiver gets.
//!
//! Content without a name has no counterpart, and the answer says so.
//! Producers record names only in a story with such a deletion. A story
//! without them is the same in both views.

use crate::{
    BodyElement, CellElement, DocParagraph, DocRun, Document, HeadersFooters, TextBoxBlockWire,
};
use serde::Serialize;
use std::collections::HashMap;
use std::hash::{DefaultHasher, Hash, Hasher};

/// One output of a source element: a `w:r` can give several runs.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct SourcePart {
    pub element: u64,
    pub output: u32,
}

/// From UTF-16 offset `offset` of run `run` on, up to the next entry, the
/// content of a paragraph is `source`; without one it is in no other view.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RunOrigin {
    pub run: u32,
    pub offset: u32,
    pub source: Option<SourcePart>,
}

#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct ParagraphOrigin {
    /// The paragraph whose mark this one ends with.
    pub element: u64,
    /// At least one entry per run, in order.
    pub runs: Vec<RunOrigin>,
}

impl ParagraphOrigin {
    /// Follow the runs to their new indices; `None` drops a run.
    pub fn renumber(&mut self, index: impl Fn(usize) -> Option<usize>) {
        self.runs
            .retain_mut(|origin| match index(origin.run as usize) {
                Some(run) => {
                    origin.run = run as u32;
                    true
                }
                None => false,
            });
    }

    /// Record the runs that one source element added to a paragraph that had
    /// `runs_before` runs. `appended`: the offset in the run before them from
    /// which on its text is the element's first output.
    pub fn record(
        runs: &mut Vec<RunOrigin>,
        element: Option<u64>,
        appended: Option<u32>,
        runs_before: usize,
        runs_after: usize,
    ) {
        let mut output = 0;
        let mut push = |run: usize, offset| {
            runs.push(RunOrigin {
                run: run as u32,
                offset,
                source: element.map(|element| SourcePart { element, output }),
            });
            output += 1;
        };
        if let Some(offset) = appended {
            push(runs_before - 1, offset);
        }
        for run in runs_before..runs_after {
            push(run, 0);
        }
    }
}

/// `[run, offset, place]`: from this offset of this run of the final view's
/// paragraph on, its runs are those of `place`, a paragraph's path and run in
/// the markup view's story, one for one; without a place, in no other view.
type RunPlaces = (u32, u32, Option<(Vec<u32>, u32)>);

/// `[path, own, runs]`: a paragraph of the final view, the paragraph of the
/// markup view that has its mark, and the places of its runs.
type ParagraphPlaces = (Vec<u32>, Option<Vec<u32>>, Vec<RunPlaces>);

/// The places of the paragraphs of one story, as layout names the story.
#[derive(Serialize, Debug)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct StoryPlaces {
    pub story: &'static str,
    pub story_instance: String,
    pub paragraphs: Vec<ParagraphPlaces>,
}

/// What stands at another place in the markup view than in the final view.
/// Paths are those of the same story there: a section's headers and footers
/// follow its break, the story of a text box follows the box.
#[derive(Serialize, Debug, Default)]
#[cfg_attr(feature = "schema", derive(schemars::JsonSchema))]
#[serde(rename_all = "camelCase")]
pub struct FinalViewPlaces {
    /// `[final view, markup view]`: body index of a section break.
    pub sections: Vec<(usize, usize)>,
    pub stories: Vec<StoryPlaces>,
    /// `[note, run, run there]`: a run of the shapes that a note, named
    /// `<kind>:<id>`, gives up to the body (`NoteShapeGroupWire`), which
    /// layout places; `None` where the markup view has no such run. The story
    /// of a box among them is named after the note.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub note_shapes: Vec<(String, u32, Option<u32>)>,
}

impl FinalViewPlaces {
    pub fn is_empty(&self) -> bool {
        self.sections.is_empty() && self.stories.is_empty() && self.note_shapes.is_empty()
    }
}

/// A story while its blocks are visited.
struct Container {
    story: &'static str,
    instance: String,
    /// Which numbers of source elements it has: a producer may number the
    /// stories of each kind from the start.
    space: u8,
    /// The same in both views; `None` for a box that only one view has.
    key: Option<u64>,
}

const BODY: u8 = 0;
const PAGE: u8 = 2;
const FOOTNOTE: u8 = 4;
const ENDNOTE: u8 = 6;

impl Container {
    fn root(story: &'static str, instance: &str, space: u8) -> Self {
        Self {
            story,
            instance: instance.to_string(),
            space,
            key: Some(0),
        }
    }

    /// The box in run `run` of the paragraph at `path`. `source`: where the
    /// run was authored. A paragraph without names is the same in both views,
    /// so its path names the box.
    fn text_box(&self, source: Option<Option<SourcePart>>, path: &[u32], run: usize) -> Self {
        let mut hash = DefaultHasher::new();
        let known = match source {
            Some(own) => own.map(|part| part.hash(&mut hash)),
            None => self.key.map(|key| (key, path, run).hash(&mut hash)),
        };
        let path = path.iter().map(u32::to_string).collect::<Vec<_>>();
        Self {
            story: "textbox",
            instance: format!("{}:{}:{}.{run}", self.story, self.instance, path.join(".")),
            space: self.space | 1,
            key: known.map(|()| hash.finish() | 1),
        }
    }
}

enum Item<'a> {
    Paragraph(&'a DocParagraph),
    Section(u64),
    /// A run of the shapes of a note, at `[run]`.
    NoteShape(SourcePart),
    /// The same without a place.
    UnnamedNoteShape,
}

type Visit<'v> = dyn FnMut(&Container, &[u32], Item) + 'v;

fn visit_blocks<'a>(
    blocks: impl Iterator<Item = Option<&'a BodyElement>>,
    first: usize,
    container: &Container,
    visit: &mut Visit,
) {
    for (at, block) in blocks.enumerate() {
        let path = [(first + at) as u32];
        match block {
            Some(BodyElement::Paragraph(paragraph)) => {
                visit_paragraph(paragraph, container, &path, visit)
            }
            Some(BodyElement::Table(table)) => visit_table(table, container, &path, visit),
            Some(BodyElement::SectionBreak {
                headers,
                footers,
                section_placement,
                ..
            }) => {
                visit(container, &path, Item::Section(section_placement.origin));
                let section = format!("section:{}:", path[0]);
                visit_page_stories("header", headers, &section, visit);
                visit_page_stories("footer", footers, &section, visit);
            }
            _ => {}
        }
    }
}

fn visit_page_stories(
    story: &'static str,
    stories: &HeadersFooters,
    prefix: &str,
    visit: &mut Visit,
) {
    for (kind, source) in [
        ("default", &stories.default),
        ("first", &stories.first),
        ("even", &stories.even),
    ] {
        if let Some(source) = source {
            let container = Container::root(story, &format!("{prefix}{kind}"), PAGE);
            visit_blocks(source.body.iter().map(Some), 0, &container, visit);
        }
    }
}

fn visit_table(table: &crate::DocTable, container: &Container, path: &[u32], visit: &mut Visit) {
    for (row, cells) in table.rows.iter().enumerate() {
        for (cell, content) in cells.cells.iter().enumerate() {
            for (at, block) in content.content.iter().enumerate() {
                let path = [path, &[row as u32, cell as u32, at as u32]].concat();
                match block {
                    CellElement::Paragraph(paragraph) => {
                        visit_paragraph(paragraph, container, &path, visit)
                    }
                    CellElement::Table(table) => visit_table(table, container, &path, visit),
                }
            }
        }
    }
}

fn visit_paragraph(
    paragraph: &DocParagraph,
    container: &Container,
    path: &[u32],
    visit: &mut Visit,
) {
    visit(container, path, Item::Paragraph(paragraph));
    for (run, content) in paragraph.runs.iter().enumerate() {
        let source = || {
            paragraph.origin.as_ref().map(|origin| {
                let own = origin.runs.iter().find(|own| own.run as usize == run);
                own.and_then(|own| own.source)
            })
        };
        visit_text_box(content, || container.text_box(source(), path, run), visit);
    }
}

fn visit_text_box(run: &DocRun, container: impl FnOnce() -> Container, visit: &mut Visit) {
    if let DocRun::Shape(shape) = run {
        if !shape.text_box_content.is_empty() {
            let blocks = shape.text_box_content.iter().map(|block| match block {
                TextBoxBlockWire::Body(block) => Some(block),
                TextBoxBlockWire::Unsupported { .. } => None,
            });
            visit_blocks(blocks, 0, &container(), visit);
        }
    }
}

/// The stories of a document other than its body.
fn visit_document(document: &Document, visit: &mut Visit) {
    visit_page_stories("header", &document.headers, "", visit);
    visit_page_stories("footer", &document.footers, "", visit);
    for (story, notes, space) in [
        ("footnote", &document.footnotes, FOOTNOTE),
        ("endnote", &document.endnotes, ENDNOTE),
    ] {
        for note in notes {
            let container = Container::root(story, &note.id, space);
            visit_blocks(note.content.iter().map(Some), 0, &container, visit);
        }
    }
    let settings = document.note_layout_settings.as_ref();
    for group in settings.iter().flat_map(|settings| &settings.note_shapes) {
        let space = if group.kind == "footnote" {
            FOOTNOTE
        } else {
            ENDNOTE
        };
        let note = format!("{}:{}", group.kind, group.id);
        let container = Container::root("noteShapes", &note, space);
        for (run, content) in group.runs.iter().enumerate() {
            let source = group.origins.as_ref().map(|origins| origins[run]);
            if let Some(own) = source {
                let item = own.map_or(Item::UnnamedNoteShape, Item::NoteShape);
                visit(&container, &[run as u32], item);
            }
            visit_text_box(content, || container.text_box(source, &[], run), visit);
        }
    }
}

/// Tells blocks with the same content apart by where they were authored.
#[cfg(feature = "owned-source-cursor")]
pub(crate) fn hash_origins(block: &BodyElement, hash: &mut impl Hasher) {
    let container = Container::root("body", "body", BODY);
    visit_blocks(
        std::iter::once(Some(block)),
        0,
        &container,
        &mut |_, _, item| match item {
            Item::Section(element) => element.hash(hash),
            Item::NoteShape(_) | Item::UnnamedNoteShape => {}
            Item::Paragraph(paragraph) => {
                if let Some(origin) = &paragraph.origin {
                    origin.element.hash(hash);
                    for run in &origin.runs {
                        (run.run, run.offset, run.source).hash(hash);
                    }
                }
            }
        },
    );
}

struct Place {
    container: u64,
    path: Vec<u32>,
}

/// The places of the markup view's source elements.
#[derive(Default)]
pub struct OriginIndex {
    /// The last piece of each paragraph that a break splits.
    paragraphs: HashMap<(u8, u64), Place>,
    runs: HashMap<(u8, SourcePart), (std::rc::Rc<Place>, u32)>,
    sections: HashMap<u64, usize>,
}

impl OriginIndex {
    /// Read the blocks of the markup view's body from index `first` on.
    pub fn read_body(&mut self, body: &[BodyElement], first: usize) {
        let container = Container::root("body", "body", BODY);
        visit_blocks(body.iter().map(Some), first, &container, &mut self.reader());
    }

    pub fn read_document(&mut self, document: &Document) {
        visit_document(document, &mut self.reader());
    }

    fn reader(&mut self) -> impl FnMut(&Container, &[u32], Item) + '_ {
        |container, path, item| {
            let place = || Place {
                container: container.key.unwrap_or_default(),
                path: path.to_vec(),
            };
            match item {
                Item::Section(0) | Item::UnnamedNoteShape => {}
                Item::NoteShape(source) => {
                    let known = (std::rc::Rc::new(place()), path[0]);
                    self.runs.insert((container.space, source), known);
                }
                Item::Section(element) => {
                    self.sections.insert(element, path[0] as usize);
                }
                Item::Paragraph(paragraph) => {
                    let Some(origin) = &paragraph.origin else {
                        return;
                    };
                    let shared = std::rc::Rc::new(place());
                    for run in &origin.runs {
                        if let Some(source) = run.source {
                            self.runs
                                .insert((container.space, source), (shared.clone(), run.run));
                        }
                    }
                    self.paragraphs
                        .insert((container.space, origin.element), place());
                }
            }
        }
    }

    /// Add the places of the final view's own body blocks from `first` on.
    pub fn locate_body(&self, body: &[BodyElement], first: usize, places: &mut FinalViewPlaces) {
        let container = Container::root("body", "body", BODY);
        let mut locate = self.locator(places);
        visit_blocks(body.iter().map(Some), first, &container, &mut locate);
    }

    pub fn locate_document(&self, document: &Document, places: &mut FinalViewPlaces) {
        visit_document(document, &mut self.locator(places));
    }

    fn locator<'a>(
        &'a self,
        places: &'a mut FinalViewPlaces,
    ) -> impl FnMut(&Container, &[u32], Item) + 'a {
        move |container, path, item| {
            let (own, runs) = match item {
                Item::NoteShape(_) | Item::UnnamedNoteShape => {
                    let place = match item {
                        Item::NoteShape(source) => self.runs.get(&(container.space, source)),
                        _ => None,
                    };
                    let run = place.map(|(_, run)| *run);
                    if run != Some(path[0]) {
                        let note = container.instance.clone();
                        places.note_shapes.push((note, path[0], run));
                    }
                    return;
                }
                Item::Section(element) => {
                    if let Some(index) = self.sections.get(&element) {
                        if *index != path[0] as usize {
                            places.sections.push((path[0] as usize, *index));
                        }
                    }
                    return;
                }
                Item::Paragraph(paragraph) => {
                    let Some(origin) = &paragraph.origin else {
                        return;
                    };
                    let own = self.paragraphs.get(&(container.space, origin.element));
                    let own = own.filter(|place| Some(place.container) == container.key);
                    (
                        own.map(|place| place.path.clone()),
                        self.run_places(container, &origin.runs),
                    )
                }
            };
            let stays = |run: &RunPlaces| matches!(run, (0, 0, Some((place, 0))) if place == path);
            if own.as_deref() == Some(path)
                && (runs.is_empty() || matches!(&runs[..], [run] if stays(run)))
            {
                return;
            }
            let known = places.stories.last_mut().filter(|story| {
                story.story == container.story && story.story_instance == container.instance
            });
            let paragraph = (path.to_vec(), own, runs);
            match known {
                Some(story) => story.paragraphs.push(paragraph),
                None => places.stories.push(StoryPlaces {
                    story: container.story,
                    story_instance: container.instance.clone(),
                    paragraphs: vec![paragraph],
                }),
            }
        }
    }

    fn run_places(&self, container: &Container, origins: &[RunOrigin]) -> Vec<RunPlaces> {
        let mut places: Vec<RunPlaces> = Vec::new();
        for origin in origins {
            let source = origin.source;
            let place = source
                .and_then(|source| self.runs.get(&(container.space, source)))
                .filter(|(place, _)| Some(place.container) == container.key);
            let continues = match (places.last(), place) {
                (Some((from, _, Some((path, first)))), Some((place, run))) => {
                    *path == place.path && first + (origin.run - from) == *run
                }
                (Some((_, _, None)), None) => true,
                _ => false,
            };
            if !continues {
                let place = place.map(|(place, run)| (place.path.clone(), *run));
                places.push((origin.run, origin.offset, place));
            }
        }
        places
    }
}
