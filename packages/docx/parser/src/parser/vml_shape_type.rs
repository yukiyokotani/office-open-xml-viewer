//! `v:shapetype` definitions recorded per story for the shapes that name them.
use super::*;

/// A shape type is defined once per part and referenced by later shapes
/// (ECMA-376 Part 4 §14.1.2.20 shapetype; Word writes it in the first
/// w:pict that uses it): search this pict, then the definitions that
/// precede the shape in its story.
pub(super) fn with_vml_shape_type<R>(
    pict: roxmltree::Node,
    shape: roxmltree::Node,
    use_type: impl FnOnce(Option<roxmltree::Node>) -> R,
) -> R {
    let type_id = shape
        .attribute("type")
        .map(|value| value.trim_start_matches('#'));
    let is_type = |node: &roxmltree::Node| {
        node.is_element()
            && node.tag_name().name() == "shapetype"
            && type_id.is_some_and(|id| node.attribute("id") == Some(id))
    };
    with_recorded_vml_shape_type(
        type_id.and_then(|_| pict.descendants().find(is_type)),
        shape,
        use_type,
    )
}

/// Use `local_type` when the shape's own pict defines it; otherwise fall back
/// to the definition recorded earlier in the story.
pub(super) fn with_recorded_vml_shape_type<R>(
    local_type: Option<roxmltree::Node>,
    shape: roxmltree::Node,
    use_type: impl FnOnce(Option<roxmltree::Node>) -> R,
) -> R {
    if local_type.is_some() {
        return use_type(local_type);
    }
    let Some(type_id) = shape
        .attribute("type")
        .map(|value| value.trim_start_matches('#'))
    else {
        return use_type(None);
    };
    let recorded = preceding_vml_shape_type(type_id, shape.range().start);
    let recorded_doc = recorded.as_deref().and_then(|xml| parse_guarded(xml).ok());
    let definition = recorded_doc.as_ref().and_then(|doc| {
        doc.root_element().children().find(|node| {
            node.is_element()
                && node.tag_name().name() == "shapetype"
                && node.attribute("id") == Some(type_id)
        })
    });
    let Some(definition) = definition else {
        return use_type(None);
    };
    struct Restore(Option<(*const (), String)>);
    impl Drop for Restore {
        fn drop(&mut self) {
            let previous = self.0.take();
            let _ = RECORDED_VML_SHAPE_TYPE.try_with(|active| active.replace(previous));
        }
    }
    let _restore = Restore(RECORDED_VML_SHAPE_TYPE.with(|active| {
        active.replace(Some((
            std::ptr::from_ref(definition.document()).cast(),
            type_id.to_string(),
        )))
    }));
    use_type(Some(definition))
}

std::thread_local! {
    /// The transient document holding the recorded definition currently in
    /// use, and the index id it was recorded under, so inherited data parsed
    /// from it can be cached on the index entry (see
    /// `inherited_vml_wrap_polygon`).
    pub(super) static RECORDED_VML_SHAPE_TYPE: std::cell::RefCell<Option<(*const (), String)>> =
        const { std::cell::RefCell::new(None) };
}

/// VML shape types a story defines, by id (ECMA-376 Part 4 §14.1.2.20).
/// Each definition is kept as standalone XML that re-declares every namespace
/// in scope at its element, so it parses outside its source document.
#[derive(Default)]
pub(crate) struct VmlShapeTypeIndex {
    pub(super) types: HashMap<String, RecordedVmlShapeType>,
    pub(super) bytes: usize,
}

pub(super) struct RecordedVmlShapeType {
    pub(super) xml: String,
    /// Byte offset in the document being parsed; `None` once that document
    /// is an earlier streamed block.
    start: Option<usize>,
    /// The `wrapcoords` polygon shapes inherit from this definition, parsed
    /// on first use. Every referencing shape re-parses `xml` into a transient
    /// document, so a node-keyed memo cannot recognise the definition.
    pub(super) wrap_polygon: Option<AnchorPolygonWire>,
}

const VML_SHAPE_TYPE_ENTRY_LIMIT: usize = 256;

const VML_SHAPE_TYPE_BYTE_LIMIT: usize = 64 * 1024;

const VML_SHAPE_TYPE_TOTAL_BYTE_LIMIT: usize = 1024 * 1024;

impl VmlShapeTypeIndex {
    /// Record the definitions of `root`, one pass in document order. The
    /// first definition of an id wins; earlier documents' entries now precede
    /// every shape.
    pub(super) fn index(&mut self, root: roxmltree::Node) {
        for recorded in self.types.values_mut() {
            recorded.start = None;
        }
        let input = root.document().input_text();
        for node in root
            .descendants()
            .filter(|node| node.is_element() && node.tag_name().name() == "shapetype")
        {
            let Some(id) = node.attribute("id") else {
                continue;
            };
            let Some(source) = input.get(node.range()) else {
                continue;
            };
            if self.types.contains_key(id) || self.types.len() >= VML_SHAPE_TYPE_ENTRY_LIMIT {
                continue;
            }
            // Size the whole recorded entry, namespace declarations included,
            // before allocating it.
            let escaped_len = |uri: &str| {
                uri.len()
                    + uri.chars().fold(0, |extra, character| {
                        extra
                            + match character {
                                '&' => 4,
                                '<' => 3,
                                '"' => 5,
                                _ => 0,
                            }
                    })
            };
            let namespaces = || {
                node.namespaces()
                    .filter(|namespace| namespace.name() != Some("xml"))
            };
            let length = namespaces().fold(
                "<recorded>".len() + source.len() + "</recorded>".len(),
                |length, namespace| {
                    length.saturating_add(
                        " xmlns=\"\"".len()
                            + namespace.name().map_or(0, |prefix| prefix.len() + 1)
                            + escaped_len(namespace.uri()),
                    )
                },
            );
            if length > VML_SHAPE_TYPE_BYTE_LIMIT
                || self.bytes.saturating_add(length) > VML_SHAPE_TYPE_TOTAL_BYTE_LIMIT
            {
                continue;
            }
            let mut xml = String::with_capacity(length);
            xml.push_str("<recorded");
            for namespace in namespaces() {
                xml.push_str(" xmlns");
                if let Some(prefix) = namespace.name() {
                    xml.push(':');
                    xml.push_str(prefix);
                }
                xml.push_str("=\"");
                for character in namespace.uri().chars() {
                    match character {
                        '&' => xml.push_str("&amp;"),
                        '<' => xml.push_str("&lt;"),
                        '"' => xml.push_str("&quot;"),
                        _ => xml.push(character),
                    }
                }
                xml.push('"');
            }
            xml.push('>');
            xml.push_str(source);
            xml.push_str("</recorded>");
            debug_assert_eq!(xml.len(), length);
            self.bytes += xml.len();
            self.types.insert(
                id.to_string(),
                RecordedVmlShapeType {
                    xml,
                    start: Some(node.range().start),
                    wrap_polygon: None,
                },
            );
        }
    }
}

std::thread_local! {
    /// The index of the story being parsed. Installed only for the duration
    /// of one parse, so interleaved document cursors never share it.
    pub(super) static ACTIVE_VML_SHAPE_TYPES: std::cell::RefCell<Option<VmlShapeTypeIndex>> =
        const { std::cell::RefCell::new(None) };
}

pub(super) fn vml_shape_types_active() -> bool {
    ACTIVE_VML_SHAPE_TYPES.with(|active| active.borrow().is_some())
}

/// Index `root` into `index`, then run `parse` with it installed.
pub(super) fn with_vml_shape_types<R>(
    index: &mut VmlShapeTypeIndex,
    root: roxmltree::Node,
    parse: impl FnOnce() -> R,
) -> R {
    index.index(root);
    let previous =
        ACTIVE_VML_SHAPE_TYPES.with(|active| active.replace(Some(std::mem::take(index))));
    let result = parse();
    *index = ACTIVE_VML_SHAPE_TYPES
        .with(|active| active.replace(previous))
        .unwrap_or_default();
    result
}

/// Run `parse` for one outermost story held as one element, with its VML shape
/// types and its paired moves installed.
pub(super) fn with_story_facts<R>(story: roxmltree::Node, parse: impl FnOnce() -> R) -> R {
    with_paired_moves(MoveRanges::paired_in(story), || {
        with_vml_shape_types(&mut VmlShapeTypeIndex::default(), story, parse)
    })
}

fn preceding_vml_shape_type(id: &str, shape_start: usize) -> Option<String> {
    ACTIVE_VML_SHAPE_TYPES.with(|active| {
        active
            .borrow()
            .as_ref()?
            .types
            .get(id)
            .filter(|recorded| recorded.start.is_none_or(|start| start < shape_start))
            .map(|recorded| recorded.xml.clone())
    })
}

/// Map legacy VML conceptual shape ids ([MS-OE376] §3.9.5) onto the equivalent
/// DrawingML preset names consumed by the shared DOCX/PPTX geometry engine.
pub(super) fn vml_shape_type_preset(spt: u16) -> Option<&'static str> {
    match spt {
        1 => Some("rect"),
        2 => Some("roundRect"),
        3 => Some("ellipse"),
        20 => Some("line"),
        32 => Some("straightConnector1"),
        85 => Some("leftBracket"),
        86 => Some("rightBracket"),
        87 => Some("leftBrace"),
        88 => Some("rightBrace"),
        185 => Some("bracketPair"),
        186 => Some("bracePair"),
        202 => Some("rect"),
        _ => None,
    }
}
