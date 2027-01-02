//! Anchors of VML shapes: position, wrap and stacking in Word's terms.
use super::*;

pub(super) fn parse_vml_anchor_x_align(style: &str) -> Option<String> {
    match vml_css_str(style, "mso-position-horizontal")? {
        "center" => Some("center".to_string()),
        "left" | "inside" => Some("left".to_string()),
        "right" | "outside" => Some("right".to_string()),
        // "absolute" uses the numeric margin-left/left offset instead.
        _ => None,
    }
}

pub(super) fn parse_vml_anchor_y_align(style: &str) -> Option<String> {
    match vml_css_str(style, "mso-position-vertical")? {
        "center" => Some("center".to_string()),
        "top" | "inside" => Some("top".to_string()),
        "bottom" | "outside" => Some("bottom".to_string()),
        _ => None,
    }
}

/// VML's `text` horizontal base is the containing text column (including a
/// table cell's inner text box); vertically it is the anchor paragraph.
pub(super) fn parse_vml_anchor_x_relative_from(style: &str) -> Option<String> {
    match vml_css_str(style, "mso-position-horizontal-relative")? {
        "margin" => Some("margin".to_string()),
        "page" => Some("page".to_string()),
        "text" => Some("column".to_string()),
        "char" => Some("character".to_string()),
        _ => None,
    }
}

pub(super) fn parse_vml_anchor_y_relative_from(style: &str) -> Option<String> {
    match vml_css_str(style, "mso-position-vertical-relative")? {
        "margin" => Some("margin".to_string()),
        "page" => Some("page".to_string()),
        "text" => Some("paragraph".to_string()),
        "line" => Some("line".to_string()),
        _ => None,
    }
}

fn vml_word_anchor_reference(shape: roxmltree::Node, style: &str, axis: &str) -> AnchorAxisWire {
    let (style_property, wrap_attribute, default_reference) = if axis == "horizontal" {
        ("mso-position-horizontal-relative", "anchorx", "text")
    } else {
        ("mso-position-vertical-relative", "anchory", "text")
    };
    let wrap = shape
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "wrap");
    let authored_reference = vml_css_str(style, style_property)
        .or_else(|| wrap.and_then(|node| node.attribute(wrap_attribute)));
    // ECMA-376 Part 4 §19.1.2.19 defaults both relative properties to text.
    // MS-OE376 §2.1.1692(i-j) says Word writes them explicitly, but a conforming
    // consumer must still honor the standard default on other producers.
    let reference = authored_reference.unwrap_or(default_reference);
    let mapped = match (axis, reference) {
        ("horizontal", "margin") | ("vertical", "margin") => Some("margin"),
        ("horizontal", "page") | ("vertical", "page") => Some("page"),
        ("horizontal", "text") => Some("column"),
        ("horizontal", "char") => Some("character"),
        ("vertical", "text") => Some("paragraph"),
        ("vertical", "line") => Some("line"),
        _ => None,
    };

    AnchorAxisWire {
        relative_from: mapped.map(str::to_string),
        relative_from_status: if mapped.is_some() {
            AnchorValueStatusWire::Valid
        } else {
            AnchorValueStatusWire::Invalid
        },
        choice: AnchorAxisChoiceWire::Missing,
    }
}

/// Whether the VML object explicitly identifies both coordinate spaces needed
/// by retained layout. ECMA-376 Part 4 §19.1.2.19 defines `text` defaults, but
/// MS-OE376 §2.1.1692(i-j) records that Word requires both relative properties
/// to be authored. Older binary-origin documents can omit them anyway; those
/// shapes stay on the legacy compatibility path because manufacturing the
/// defaults changes their anchor-line behavior and pagination.
pub(super) fn vml_word_has_complete_anchor_reference(shape: roxmltree::Node, style: &str) -> bool {
    // A text box or note story places the shape from the page origin
    // (word-story-vml-page-position); its authored frames are not consulted.
    if vml_hosting_story(shape).is_some() {
        return true;
    }
    let wrap = shape
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "wrap");
    let has_axis = |style_property: &str, wrap_attribute: &str| {
        vml_css_str(style, style_property).is_some()
            || wrap
                .and_then(|node| node.attribute(wrap_attribute))
                .is_some()
    };
    has_axis("mso-position-horizontal-relative", "anchorx")
        && has_axis("mso-position-vertical-relative", "anchory")
}

// MS-OE376 §2.1.1692(ee-ff) documents Office combining
// left + margin-left and top + margin-top. Resolve both components before a
// group transform or page-anchor choice consumes them; zero does not cancel
// the other component. Primitive endpoint bounds are acquired separately.
pub(super) fn vml_numeric_offset_pt(
    style: &str,
    leading_property: &str,
    margin_property: &str,
) -> f64 {
    VmlStyleCoordinates::Points.offset(style, leading_property, margin_property)
}

fn vml_word_anchor_choice(style: &str, axis: &str) -> AnchorAxisChoiceWire {
    let (position_property, percent_property, leading_property, margin_property) =
        if axis == "horizontal" {
            (
                "mso-position-horizontal",
                "mso-left-percent",
                "left",
                "margin-left",
            )
        } else {
            (
                "mso-position-vertical",
                "mso-top-percent",
                "top",
                "margin-top",
            )
        };
    let authored_offset = || {
        // MS-OE376 §2.1.1692(r) is in tension with current Word output for the exact
        // `mso-position-*:absolute` token: Word retains the combined value as
        // the page/margin offset rather than moving the object to the relative
        // frame origin. Keep that compatibility interpretation restricted to
        // this numeric offset branch; align and percent values never enter it.
        vml_numeric_offset_pt(style, leading_property, margin_property)
    };
    if let Some(raw) = vml_css_str(style, position_property) {
        let aligned = match raw {
            "left" | "right" | "center" | "top" | "bottom" | "inside" | "outside" => {
                Some(raw.to_string())
            }
            "absolute" => {
                return AnchorAxisChoiceWire::Offset {
                    value_pt: authored_offset(),
                }
            }
            _ => return AnchorAxisChoiceWire::Invalid,
        };
        if let Some(value) = aligned {
            return AnchorAxisChoiceWire::Align { value };
        }
    } else if let Some(raw) = vml_css_str(style, percent_property) {
        // MS-OE376 §2.1.1692(x-y): units are tenths of a percent, so 1000 is
        // 100% of the selected relative frame.
        return raw
            .parse::<f64>()
            .ok()
            .filter(|value| (-10_000.0..=10_000.0).contains(value))
            .map(|value| AnchorAxisChoiceWire::Percent {
                fraction: value / 1000.0,
            })
            .unwrap_or(AnchorAxisChoiceWire::Invalid);
    }

    AnchorAxisChoiceWire::Offset {
        value_pt: authored_offset(),
    }
}

pub(super) fn vml_word_anchor_wrap(
    shape: roxmltree::Node,
    definition: Option<roxmltree::Node>,
    style: &str,
) -> AnchorWrapWire {
    let wrap = shape
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "wrap");
    // Part 4 §19.3.2.6: without `<w10:wrap>` no text wrapping is performed.
    // With the element but without `type`, which the specification leaves
    // open, neither (`word-vml-untyped-wrap-none` in the renderer
    // compatibility inventory). The style `mso-wrap-style` (§19.1.2.19) is
    // about the text inside the shape.
    let authored = wrap.and_then(|node| node.attribute("type"));
    let kind = match authored {
        None => AnchorWrapKindWire::None,
        Some("none") => AnchorWrapKindWire::None,
        Some("square") => AnchorWrapKindWire::Square,
        Some("tight") => AnchorWrapKindWire::Tight,
        Some("through") => AnchorWrapKindWire::Through,
        Some("topAndBottom") => AnchorWrapKindWire::TopAndBottom,
        _ => AnchorWrapKindWire::Invalid,
    };
    let side = wrap
        .and_then(|node| node.attribute("side"))
        .map(|side| if side == "both" { "bothSides" } else { side }.to_string())
        .or_else(|| {
            matches!(
                kind,
                AnchorWrapKindWire::Square
                    | AnchorWrapKindWire::Tight
                    | AnchorWrapKindWire::Through
            )
            .then(|| "bothSides".to_string())
        });
    let polygon = matches!(
        kind,
        AnchorWrapKindWire::Tight | AnchorWrapKindWire::Through
    )
    .then(|| {
        // `wrapcoords` is a CT_Shapetype core attribute too; the instance
        // overrides its template (Part 4 §§19.1.2.19-20).
        match (shape.attribute("wrapcoords"), definition) {
            (Some(own), _) => vml_word_wrap_polygon(Some(own)),
            (None, Some(definition)) if definition.attribute("wrapcoords").is_some() => {
                inherited_vml_wrap_polygon(definition)
            }
            (None, _) => vml_word_wrap_polygon(None),
        }
    });
    AnchorWrapWire {
        kind,
        authored_kinds: authored
            .map(|value| vec![format!("vml:{value}")])
            .unwrap_or_else(|| {
                vec![if wrap.is_some() {
                    "vml:type-omitted".to_string()
                } else {
                    "vml:wrap-omitted".to_string()
                }]
            }),
        side,
        distances: vml_word_wrap_distances(style),
        polygon,
        ..Default::default()
    }
}

/// Tight and through wrapping follow the shape's `wrapcoords` polygon
/// (ECMA-376 Part 4 §19.1.2.19). [MS-OE376] §2.1.1692(uu-vv), which
/// §§2.1.1710-.1711 apply to shape and shapetype: Word writes the
/// points space-delimited in the same 21600-unit square as DrawingML
/// `wp:wrapPolygon`; the standard's comma-delimited form is accepted too.
///
/// Part 4 gives the attribute no default value, and DrawingML has no
/// polygon-less tight wrap to borrow one from (CT_WrapTight requires
/// `wrapPolygon`). Library policy: when `wrapcoords` is absent or unusable
/// (a non-integer token, an odd coordinate count, or fewer than three points),
/// wrap tightly around the shape's whole bounding rectangle, i.e. the corners
/// of the same coordinate square. That keeps the object painted and its text
/// exclusion on the frame Word positions, rather than dropping the anchor.
pub(super) fn vml_word_wrap_polygon(wrapcoords: Option<&str>) -> AnchorPolygonWire {
    #[cfg(test)]
    WRAPCOORDS_SCANNED_BYTES
        .with(|scanned| scanned.set(scanned.get() + wrapcoords.map_or(0, str::len)));
    wrapcoords
        .and_then(vml_authored_wrap_polygon)
        .unwrap_or_else(|| {
            let mut frame = WrapPolygonBuilder::default();
            for (x, y) in [(0, 0), (0, 21600), (21600, 21600), (21600, 0), (0, 0)] {
                frame.push(Some(x), Some(y), None, None);
            }
            frame
        })
        .finish(false)
}

#[cfg(test)]
std::thread_local! {
    /// Total `wrapcoords` bytes handed to the parser on this thread.
    pub(super) static WRAPCOORDS_SCANNED_BYTES: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

std::thread_local! {
    /// Polygons of shapetypes in the pict whose groups are being acquired,
    /// keyed by node within that pict's document (see
    /// `with_vml_wrap_polygon_memo`).
    static VML_WRAP_POLYGON_MEMO: std::cell::RefCell<Option<VmlWrapPolygonMemo>> =
        const { std::cell::RefCell::new(None) };
}

struct VmlWrapPolygonMemo {
    /// Identity of a document that outlives the memo, so no other document
    /// can reuse its address while entries are live.
    document: *const (),
    polygons: HashMap<roxmltree::NodeId, AnchorPolygonWire>,
}

/// Run `parse` with a memo of inherited `wrapcoords` polygons for `pict`'s
/// document installed. Any number of sibling leaves may reference one local
/// shapetype; each then reuses one bounded parse instead of rescanning an
/// arbitrarily long attribute per reference.
pub(super) fn with_vml_wrap_polygon_memo<R>(pict: roxmltree::Node, parse: impl FnOnce() -> R) -> R {
    struct Restore(Option<VmlWrapPolygonMemo>);
    impl Drop for Restore {
        fn drop(&mut self) {
            let previous = self.0.take();
            let _ = VML_WRAP_POLYGON_MEMO.try_with(|memo| memo.replace(previous));
        }
    }
    let memo = VmlWrapPolygonMemo {
        document: std::ptr::from_ref(pict.document()).cast(),
        polygons: HashMap::new(),
    };
    let _restore = Restore(VML_WRAP_POLYGON_MEMO.with(|active| active.replace(Some(memo))));
    parse()
}

/// The wrap polygon a shape inherits from `definition`, parsed once per
/// definition: memoised by node when the definition belongs to the document
/// of the installed memo, and on the story's index entry when it is a
/// recorded definition re-parsed into a transient document.
fn inherited_vml_wrap_polygon(definition: roxmltree::Node) -> AnchorPolygonWire {
    let parse = || vml_word_wrap_polygon(definition.attribute("wrapcoords"));
    let document: *const () = std::ptr::from_ref(definition.document()).cast();
    let recorded_id = RECORDED_VML_SHAPE_TYPE.with(|active| {
        active
            .borrow()
            .as_ref()
            .filter(|(recorded, _)| std::ptr::eq(*recorded, document))
            .map(|(_, id)| id.clone())
    });
    if let Some(id) = recorded_id {
        let cached = ACTIVE_VML_SHAPE_TYPES.with(|active| {
            let mut active = active.borrow_mut();
            let recorded = active.as_mut()?.types.get_mut(&id)?;
            Some(recorded.wrap_polygon.get_or_insert_with(parse).clone())
        });
        return cached.unwrap_or_else(parse);
    }
    VML_WRAP_POLYGON_MEMO.with(|active| {
        let mut active = active.borrow_mut();
        match active.as_mut() {
            Some(memo)
                if std::ptr::eq(
                    memo.document,
                    std::ptr::from_ref(definition.document()).cast(),
                ) =>
            {
                memo.polygons
                    .entry(definition.id())
                    .or_insert_with(parse)
                    .clone()
            }
            _ => parse(),
        }
    })
}

/// The authored `wrapcoords` polygon, read token by token; `None` when it is
/// unusable (see `vml_word_wrap_polygon`).
fn vml_authored_wrap_polygon(raw: &str) -> Option<WrapPolygonBuilder> {
    let mut tokens = raw
        .split(|c: char| c == ',' || c.is_ascii_whitespace())
        .filter(|token| !token.is_empty());
    let mut polygon = WrapPolygonBuilder::default();
    while let Some(raw_x) = tokens.next() {
        let raw_y = tokens.next()?;
        let (x, y) = (raw_x.parse().ok()?, raw_y.parse().ok()?);
        polygon.push(Some(x), Some(y), Some(raw_x), Some(raw_y));
    }
    (polygon.point_count >= 3).then_some(polygon)
}

fn vml_word_wrap_distances(style: &str) -> AnchorEdgesWire {
    let edge = |property: &str, word_default_pt: f64| {
        let Some(raw) = vml_css_str(style, property) else {
            return (Some(word_default_pt), AnchorValueStatusWire::Valid);
        };
        match parse_vml_length_pt(raw).filter(|value| value.is_finite() && *value >= 0.0) {
            Some(value) => (Some(value), AnchorValueStatusWire::Valid),
            None => (None, AnchorValueStatusWire::Invalid),
        }
    };
    // ECMA-376 Part 4 §19.1.2 defines these four style properties.
    // MS-OE376 §2.1.1692(l-m,kk) permits Word's supported length units,
    // requires non-negative values, and changes missing left/right from the
    // standard's 0pt to 9pt. Missing top/bottom retain the standard 0pt.
    let (top_pt, top_status) = edge("mso-wrap-distance-top", 0.0);
    let (right_pt, right_status) = edge("mso-wrap-distance-right", 9.0);
    let (bottom_pt, bottom_status) = edge("mso-wrap-distance-bottom", 0.0);
    let (left_pt, left_status) = edge("mso-wrap-distance-left", 9.0);
    AnchorEdgesWire {
        top_pt,
        top_status,
        right_pt,
        right_status,
        bottom_pt,
        bottom_status,
        left_pt,
        left_status,
    }
}

pub(super) fn vml_word_z_order(style: &str) -> (bool, Option<u32>, AnchorValueStatusWire) {
    let raw = vml_css_str(style, "z-index").unwrap_or("0");
    let Some(signed) = raw.parse::<i32>().ok() else {
        // ECMA-376 permits `auto`, but MS-OE376 §2.1.1692(o) states that Word
        // does not. Do not invent an ordering for a value outside Word's model.
        return (false, None, AnchorValueStatusWire::Invalid);
    };
    // ECMA-376 Part 4 §19.1.2.19 defines signed VML z-index ordering;
    // DrawingML §20.4.2.3 defines unsigned relativeHeight separately. Word
    // stacks both alike by these numbers in front of the text. Behind it, z-index
    // is relativeHeight less 0x1E000000 where Word writes one shape in both
    // forms, but documents with few shapes show every VML shape over every
    // DrawingML one: bias the range to stand above it, in its own order.
    (
        signed < 0,
        Some(if signed < 0 {
            (i64::from(signed) - i64::from(i32::MIN)) as u32
        } else {
            signed as u32
        }),
        AnchorValueStatusWire::Valid,
    )
}

/// The story kind hosting a VML drawing, when it is not the main, header or
/// footer story: the nearest `w:txbxContent` (Part 4 §14.9.1.1) or `w:footnote` /
/// `w:endnote` (§17.11.10 / §17.11.2) ancestor.
#[derive(Clone, Copy, PartialEq, Eq)]
enum VmlHostingStory {
    TextBox,
    Note,
}

fn vml_hosting_story(node: roxmltree::Node) -> Option<VmlHostingStory> {
    node.ancestors().skip(1).find_map(|ancestor| {
        if !ancestor.is_element() || !is_w_ns(ancestor.tag_name().namespace()) {
            return None;
        }
        match ancestor.tag_name().name() {
            "txbxContent" => Some(VmlHostingStory::TextBox),
            "footnote" | "endnote" => Some(VmlHostingStory::Note),
            _ => None,
        }
    })
}

/// word-story-vml-page-position: an absolutely positioned VML shape of a
/// text box or note story is placed by its numeric offsets from the page
/// origin, whatever its `mso-position-*-relative` frames. An alignment or a
/// percentage position keeps its authored frame (page, margin, or the column
/// for a text frame); a vertical alignment or percentage against a text or
/// line frame places the shape at the page top. In a text box story a text-
/// or line-relative shape placed by numeric offsets that wraps text is held
/// at the top margin.
fn apply_vml_story_page_position(
    shape: roxmltree::Node,
    style: &str,
    acquisition: &mut AnchorAcquisitionWire,
) {
    let Some(story) = vml_hosting_story(shape) else {
        return;
    };
    let page = || AnchorAxisWire {
        relative_from: Some("page".to_string()),
        relative_from_status: AnchorValueStatusWire::Valid,
        choice: AnchorAxisChoiceWire::Missing,
    };
    let positioned = |axis: &AnchorAxisWire| {
        matches!(
            axis.choice,
            AnchorAxisChoiceWire::Align { .. } | AnchorAxisChoiceWire::Percent { .. }
        )
    };
    let vertical_numeric = !positioned(&acquisition.vertical);
    let floor = story == VmlHostingStory::TextBox
        && vertical_numeric
        && matches!(
            acquisition.vertical.relative_from.as_deref(),
            Some("paragraph" | "line")
        )
        && !matches!(acquisition.wrap.kind, AnchorWrapKindWire::None);
    if !positioned(&acquisition.horizontal) {
        acquisition.horizontal = AnchorAxisWire {
            choice: AnchorAxisChoiceWire::Offset {
                value_pt: vml_numeric_offset_pt(style, "left", "margin-left"),
            },
            ..page()
        };
    }
    if vertical_numeric {
        acquisition.vertical = AnchorAxisWire {
            choice: AnchorAxisChoiceWire::Offset {
                value_pt: vml_numeric_offset_pt(style, "top", "margin-top"),
            },
            ..page()
        };
    } else if matches!(
        acquisition.vertical.relative_from.as_deref(),
        Some("paragraph" | "line")
    ) {
        acquisition.vertical = AnchorAxisWire {
            choice: AnchorAxisChoiceWire::Offset { value_pt: 0.0 },
            ..page()
        };
    }
    acquisition.story_top_margin_floor = floor;
    acquisition.story_page_position = true;
    // The page origin is the frame, so a table cell of the story does not
    // stand in for it.
    acquisition.behavior.layout_in_cell = Some(false);
    if story == VmlHostingStory::Note {
        // Library policy: a note story is laid out before its page-final
        // position is known, so a page-positioned shape does not exclude
        // note lines (word-story-vml-page-position records the measured
        // wrap types; overlapping placements are outside it).
        acquisition.wrap.kind = AnchorWrapKindWire::None;
        acquisition.wrap.side = None;
        acquisition.wrap.polygon = None;
    }
}

pub(super) fn vml_word_anchor_acquisition(
    shape: roxmltree::Node,
    definition: Option<roxmltree::Node>,
    style: &str,
    width_pt: f64,
    height_pt: f64,
) -> AnchorAcquisitionWire {
    let mut acquisition =
        vml_word_anchor_acquisition_in_frames(shape, definition, style, width_pt, height_pt);
    apply_vml_story_page_position(shape, style, &mut acquisition);
    acquisition
}

fn vml_word_anchor_acquisition_in_frames(
    shape: roxmltree::Node,
    definition: Option<roxmltree::Node>,
    style: &str,
    width_pt: f64,
    height_pt: f64,
) -> AnchorAcquisitionWire {
    let mut horizontal = vml_word_anchor_reference(shape, style, "horizontal");
    horizontal.choice = vml_word_anchor_choice(style, "horizontal");
    let mut vertical = vml_word_anchor_reference(shape, style, "vertical");
    vertical.choice = vml_word_anchor_choice(style, "vertical");
    let (behind_doc, relative_height, relative_height_status) = vml_word_z_order(style);
    let office_bool = |name: &str| {
        shape
            .attributes()
            .find(|attribute| attribute.name() == name)
            .and_then(|attribute| parse_vml_true_false(attribute.value()))
    };
    let anchor_locked = shape
        .children()
        .any(|child| child.is_element() && child.tag_name().name() == "anchorlock");

    AnchorAcquisitionWire {
        occurrence_id: format!("vml-anchor-{}", shape.range().start),
        simple_position: AnchorSimplePositionWire {
            enabled: Some(false),
            status: AnchorValueStatusWire::Valid,
            ..Default::default()
        },
        horizontal,
        vertical,
        extent: AnchorExtentWire {
            width_pt: Some(width_pt),
            height_pt: Some(height_pt),
            width_status: AnchorValueStatusWire::Valid,
            height_status: AnchorValueStatusWire::Valid,
        },
        wrap: vml_word_anchor_wrap(shape, definition, style),
        behavior: AnchorBehaviorWire {
            behind_doc: Some(behind_doc),
            behind_doc_status: AnchorValueStatusWire::Valid,
            relative_height,
            relative_height_status,
            locked: Some(anchor_locked),
            locked_status: AnchorValueStatusWire::Valid,
            allow_overlap: Some(office_bool("allowoverlap").unwrap_or(true)),
            allow_overlap_status: AnchorValueStatusWire::Valid,
            // ECMA-376 Part 4 defaults allowincell=false; MS-OE376
            // §2.1.1692(aa-bb) records Word's effective default as true.
            layout_in_cell: Some(office_bool("allowincell").unwrap_or(true)),
            layout_in_cell_status: AnchorValueStatusWire::Valid,
        },
        vml: true,
        ..Default::default()
    }
}
