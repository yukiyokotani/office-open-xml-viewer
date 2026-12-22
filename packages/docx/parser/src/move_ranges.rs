//! Which `w:moveFrom` and `w:moveTo` containers of a story are half of a move.
//!
//! ECMA-376 §17.13.5.21-.28: a move container holds the moved content, and a
//! `w:moveFromRangeStart`/`End` or `w:moveToRangeStart`/`End` pair around it
//! names the move (`w:name`); the source and the destination of one move share
//! the name. Word shows a container as a move only when both ranges exist
//! (`word-track-change-decoration` in the renderer's compatibility rules), so
//! the renderer needs one fact per container: paired or not.
//!
//! Ranges cross paragraphs and tables and their markers also stand between
//! body blocks, so the fact is collected once per story, before its runs are
//! parsed, and looked up by the container's own `w:id` (§17.13.5 requires it
//! to be unique). Moves between stories are not paired: a text box is a story of
//! its own, not part of its host's.

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use ooxml_common::ns::is_w_ns;
use roxmltree::Node;

use crate::parser::story_bounded_descendants;
use crate::xml_util::attr_w;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Side {
    From,
    To,
}

#[derive(Debug)]
struct Range {
    side: Side,
    name: String,
    ended: bool,
}

#[derive(Debug, Default)]
pub(crate) struct MoveRanges {
    /// Every named range of the story.
    ranges: Vec<Range>,
    /// Per side, the index in `ranges` of each range not ended yet, by `w:id`.
    by_id: [HashMap<String, usize>; 2],
    /// Per side, the indices of the ranges started, outermost first. Ended ones
    /// are dropped when they come to the top.
    started: [Vec<usize>; 2],
    /// `w:id` of each move container inside a range, with that range's index.
    containers: Vec<(String, usize)>,
}

impl MoveRanges {
    /// Whether `observe` reads elements of this WordprocessingML name.
    pub(crate) fn reads(local_name: &str) -> bool {
        local_name.starts_with("moveFrom") || local_name.starts_with("moveTo")
    }

    /// Record one element, in document order.
    pub(crate) fn observe(&mut self, local_name: &str, id: Option<String>, name: Option<String>) {
        let (side, part) = if let Some(part) = local_name.strip_prefix("moveFrom") {
            (Side::From, part)
        } else if let Some(part) = local_name.strip_prefix("moveTo") {
            (Side::To, part)
        } else {
            return;
        };
        let Some(id) = id else { return };
        match part {
            "RangeStart" => {
                if let Some(name) = name {
                    self.by_id[side as usize].insert(id, self.ranges.len());
                    self.started[side as usize].push(self.ranges.len());
                    self.ranges.push(Range {
                        side,
                        name,
                        ended: false,
                    });
                }
            }
            "RangeEnd" => {
                if let Some(range) = self.by_id[side as usize].remove(&id) {
                    self.ranges[range].ended = true;
                }
            }
            "" => {
                let started = &mut self.started[side as usize];
                while started
                    .last()
                    .is_some_and(|range| self.ranges[*range].ended)
                {
                    started.pop();
                }
                if let Some(range) = started.last() {
                    self.containers.push((id, *range));
                }
            }
            _ => {}
        }
    }

    /// Record the elements of `root`, all or a block of a story, without those
    /// of the text boxes in it.
    pub(crate) fn observe_story(&mut self, root: Node) {
        for node in story_bounded_descendants(root).filter(Node::is_element) {
            let local_name = node.tag_name().name();
            if Self::reads(local_name) && is_w_ns(node.tag_name().namespace()) {
                self.observe(local_name, attr_w(node, "id"), attr_w(node, "name"));
            }
        }
    }

    /// The `w:id` of every container whose range has a counterpart.
    pub(crate) fn paired(&self) -> PairedMoves {
        let names = |side: Side| -> HashSet<&str> {
            self.ranges
                .iter()
                .filter(|range| range.side == side)
                .map(|range| range.name.as_str())
                .collect()
        };
        let (from, to) = (names(Side::From), names(Side::To));
        Rc::new(
            self.containers
                .iter()
                .filter(|(_, range)| {
                    let name = self.ranges[*range].name.as_str();
                    from.contains(name) && to.contains(name)
                })
                .map(|(id, _)| id.clone())
                .collect(),
        )
    }

    /// The paired containers of a story held as one element.
    pub(crate) fn paired_in(root: Node) -> PairedMoves {
        let mut ranges = Self::default();
        ranges.observe_story(root);
        ranges.paired()
    }
}

pub(crate) type PairedMoves = Rc<HashSet<String>>;

std::thread_local! {
    /// The paired containers of the story being parsed. Installed only for the
    /// duration of one parse, so interleaved document cursors never share it.
    static ACTIVE: RefCell<PairedMoves> = RefCell::default();
}

/// Run `parse` with `moves` as the paired containers of its story.
pub(crate) fn with_paired_moves<R>(moves: PairedMoves, parse: impl FnOnce() -> R) -> R {
    let previous = ACTIVE.with(|active| active.replace(moves));
    let result = parse();
    ACTIVE.with(|active| active.replace(previous));
    result
}

pub(crate) fn is_paired_move(id: Option<&str>) -> bool {
    id.is_some_and(|id| ACTIVE.with(|active| active.borrow().contains(id)))
}

#[cfg(test)]
mod tests {
    use crate::types::{BodyElement, DocParagraph, DocRun, Document};
    use std::io::Write;

    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const PR: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

    fn parse(body: &str, header: &str) -> Document {
        let mut bytes = Vec::new();
        {
            let mut writer = zip::ZipWriter::new(std::io::Cursor::new(&mut bytes));
            for (path, xml) in [
                (
                    "word/document.xml",
                    format!(
                        r#"<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr></w:body></w:document>"#
                    ),
                ),
                (
                    "word/_rels/document.xml.rels",
                    format!(
                        r#"<Relationships xmlns="{PR}"><Relationship Id="h" Type="{R}/header" Target="header1.xml"/></Relationships>"#
                    ),
                ),
                (
                    "word/header1.xml",
                    format!(r#"<w:hdr xmlns:w="{W}">{header}</w:hdr>"#),
                ),
            ] {
                writer
                    .start_file(path, zip::write::SimpleFileOptions::default())
                    .unwrap();
                writer.write_all(xml.as_bytes()).unwrap();
            }
            writer.finish().unwrap();
        }
        let mut package = crate::parser::open_zip(bytes).unwrap();
        crate::parser::parse_streamed(&mut package).unwrap()
    }

    fn container(kind: &str, id: u32, text: &str) -> String {
        format!(r#"<w:{kind} w:id="{id}" w:author="A"><w:r><w:t>{text}</w:t></w:r></w:{kind}>"#)
    }

    fn range(kind: &str, id: u32, name: &str, content: &str) -> String {
        format!(
            r#"<w:{kind}RangeStart w:id="{id}" w:author="A" w:name="{name}"/>{content}<w:{kind}RangeEnd w:id="{id}"/>"#
        )
    }

    fn paragraphs<'a>(body: &'a [BodyElement], out: &mut Vec<&'a DocParagraph>) {
        for element in body {
            match element {
                BodyElement::Paragraph(paragraph) => out.push(paragraph),
                BodyElement::Table(table) => {
                    for cell in table.rows.iter().flat_map(|row| &row.cells) {
                        for content in &cell.content {
                            if let crate::types::CellElement::Paragraph(paragraph) = content {
                                out.push(paragraph);
                            }
                        }
                    }
                }
                _ => {}
            }
        }
    }

    /// Text of every run, with whether its revision is half of a move.
    fn moves(body: &[BodyElement]) -> Vec<(String, bool)> {
        let mut found = Vec::new();
        paragraphs(body, &mut found);
        found
            .iter()
            .flat_map(|paragraph| &paragraph.runs)
            .filter_map(|run| match run {
                DocRun::Text(text) => Some((
                    text.text.clone(),
                    text.typography_acquisition
                        .as_ref()
                        .and_then(|wire| wire.revision.as_ref())
                        .is_some_and(|revision| revision.paired_move),
                )),
                _ => None,
            })
            .collect()
    }

    fn expect(document: &[BodyElement], expected: &[(&str, bool)]) {
        let expected: Vec<_> = expected
            .iter()
            .map(|(text, paired)| (text.to_string(), *paired))
            .collect();
        assert_eq!(moves(document), expected);
    }

    #[test]
    fn only_containers_whose_range_name_exists_on_both_sides_are_paired() {
        let p = |content: String| format!("<w:p>{content}</w:p>");
        let body = [
            p(range("moveFrom", 1, "m", &container("moveFrom", 2, "a"))
                + &range("moveTo", 3, "m", &container("moveTo", 4, "b"))),
            p(container("moveFrom", 5, "c") + &container("moveTo", 6, "d")),
            p(range("moveFrom", 7, "x", &container("moveFrom", 8, "e"))
                + &range("moveTo", 9, "y", &container("moveTo", 10, "f"))),
            p(range("moveFrom", 11, "s", &container("moveFrom", 12, "g"))),
            // The insertion inside a move target is no move container.
            p(range("moveFrom", 13, "v", &container("moveFrom", 14, "h"))
                + &range(
                    "moveTo",
                    15,
                    "v",
                    &(container("moveTo", 16, "i") + &container("ins", 17, "j")),
                )),
        ]
        .concat();
        expect(
            &parse(&body, "<w:p/>").body,
            &[
                ("a", true),
                ("b", true),
                ("c", false),
                ("d", false),
                ("e", false),
                ("f", false),
                ("g", false),
                ("h", true),
                ("i", true),
                ("j", false),
            ],
        );
    }

    #[test]
    fn a_range_pairs_across_blocks_with_its_markers_between_them() {
        let table = format!(
            "<w:tbl><w:tr><w:tc><w:p>{}</w:p></w:tc></w:tr></w:tbl>",
            container("moveTo", 6, "d")
        );
        let body = [
            range(
                "moveFrom",
                1,
                "m",
                &format!(
                    "<w:p>{}</w:p><w:p>{}</w:p>",
                    container("moveFrom", 2, "a"),
                    container("moveFrom", 3, "b")
                ),
            ),
            format!("<w:p>{}</w:p>", container("moveFrom", 4, "c")),
            range("moveTo", 5, "m", &table),
        ]
        .concat();
        expect(
            &parse(&body, "<w:p/>").body,
            &[("a", true), ("b", true), ("c", false), ("d", true)],
        );
    }

    #[test]
    fn a_header_pairs_its_own_ranges_only() {
        let half = format!(
            "<w:p>{}</w:p>",
            range("moveTo", 3, "m", &container("moveTo", 4, "b"))
        );
        let source = format!(
            "<w:p>{}</w:p>",
            range("moveFrom", 1, "m", &container("moveFrom", 2, "a"))
        );
        let split = parse(&source, &half);
        expect(&split.body, &[("a", false)]);
        expect(&split.headers.default.unwrap().body, &[("b", false)]);
        let whole = parse("<w:p/>", &(source + &half));
        expect(
            &whole.headers.default.unwrap().body,
            &[("a", true), ("b", true)],
        );
    }

    #[test]
    fn a_text_box_pairs_its_own_ranges_only_and_leaves_its_host_its_own() {
        let p = |content: &str| format!("<w:p>{content}</w:p>");
        let vml = |content: &str| {
            format!(
                r#"<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:90pt;height:40pt"><v:textbox><w:txbxContent>{content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"#
            )
        };
        let drawing = |content: &str| {
            format!(
                r#"<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="457200"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#
            )
        };
        // Text of every run in document order, with its paired-move fact.
        fn collect(value: &serde_json::Value, out: &mut Vec<(String, bool)>) {
            match value {
                serde_json::Value::Array(items) => {
                    items.iter().for_each(|item| collect(item, out));
                }
                serde_json::Value::Object(fields) => {
                    if fields.get("type").is_some_and(|kind| kind == "text") {
                        let text = fields["text"].as_str().unwrap().to_string();
                        out.push((text, value.to_string().contains(r#""pairedMove":true"#)));
                    }
                    for (name, field) in fields {
                        if name != "textBlocks" {
                            collect(field, out);
                        }
                    }
                }
                _ => {}
            }
        }
        let boxes: [&dyn Fn(&str) -> String; 2] = [&vml, &drawing];
        for (outer, inner) in [(0, 0), (0, 1), (1, 0), (1, 1)] {
            // Ranges of the host around a box, of the box around a box inside
            // it, and a source and a target of one name in different stories.
            // The boxes reuse the ids of the host.
            let nested = p(&(container("moveTo", 4, "nested")
                + &range("moveTo", 3, "outer", &container("moveTo", 6, "far"))));
            let outer_box =
                p(&range(
                    "moveFrom",
                    1,
                    "outer",
                    &(container("moveFrom", 2, "alone") + &boxes[inner](&nested)),
                )) + &p(
                    &(range("moveFrom", 5, "own", &container("moveFrom", 8, "from"))
                        + &range("moveTo", 7, "own", &container("moveTo", 9, "to"))
                        + &container("moveTo", 4, "boxed")),
                );
            let story = p(&range(
                "moveFrom",
                1,
                "m",
                &container("moveFrom", 2, "source"),
            )) + &p(&(range(
                "moveTo",
                3,
                "m",
                &format!(
                    r#"<w:moveTo w:id="4" w:author="A">{}<w:r><w:t>target</w:t></w:r></w:moveTo>"#,
                    boxes[outer](&outer_box)
                ),
            ) + &container("moveTo", 8, "after")));
            let expected = [
                ("source", true),
                ("alone", false),
                ("nested", false),
                ("far", false),
                ("from", true),
                ("to", true),
                ("boxed", false),
                ("target", true),
                ("after", false),
            ];
            let in_body = parse(&story, "<w:p/>");
            let in_header = parse("<w:p/>", &story);
            for body in [&in_body.body, &in_header.headers.default.unwrap().body] {
                let mut found = Vec::new();
                collect(&serde_json::to_value(body).unwrap(), &mut found);
                let found: Vec<_> = found
                    .iter()
                    .map(|(text, paired)| (text.as_str(), *paired))
                    .collect();
                assert_eq!(found, expected, "outer {outer}, inner {inner}");
            }
        }
    }

    #[test]
    fn deleted_text_keeps_the_author_of_the_insertion_around_it() {
        let document = parse(
            r#"<w:p><w:ins w:id="1" w:author="One"><w:r><w:t>i</w:t></w:r><w:del w:id="2" w:author="Two"><w:r><w:delText>d</w:delText></w:r></w:del></w:ins><w:del w:id="3" w:author="Two"><w:r><w:delText>e</w:delText></w:r></w:del></w:p>"#,
            "<w:p/>",
        );
        let mut found = Vec::new();
        paragraphs(&document.body, &mut found);
        let owners: Vec<_> = found[0]
            .runs
            .iter()
            .map(|run| {
                let DocRun::Text(text) = run else { panic!() };
                let revision = text.typography_acquisition.as_ref().unwrap();
                let revision = revision.revision.as_ref().unwrap();
                (
                    revision.kind.as_str(),
                    revision.author.as_deref(),
                    revision.inserted_by.as_deref(),
                )
            })
            .collect();
        assert_eq!(
            owners,
            [
                ("insertion", Some("One"), None),
                ("deletion", Some("Two"), Some("One")),
                ("deletion", Some("Two"), None),
            ]
        );
    }
}
