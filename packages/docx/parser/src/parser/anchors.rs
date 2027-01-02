//! Anchor positions, sizes and wraps of `wp:anchor` (ECMA-376 §20.4.2, §20.4.3).
use super::*;

fn anchor_emu_pt(value: Option<&str>) -> Option<f64> {
    value
        .and_then(|raw| raw.parse::<f64>().ok())
        .map(|emu| emu / 12700.0)
}

fn anchor_value_status<T>(raw: Option<&str>, parsed: Option<T>) -> AnchorValueStatusWire {
    match (raw, parsed.is_some()) {
        (None, _) => AnchorValueStatusWire::Missing,
        (Some(_), true) => AnchorValueStatusWire::Valid,
        (Some(_), false) => AnchorValueStatusWire::Invalid,
    }
}

fn anchor_edges(node: roxmltree::Node) -> AnchorEdgesWire {
    let top_raw = node.attribute("distT").or_else(|| node.attribute("t"));
    let right_raw = node.attribute("distR").or_else(|| node.attribute("r"));
    let bottom_raw = node.attribute("distB").or_else(|| node.attribute("b"));
    let left_raw = node.attribute("distL").or_else(|| node.attribute("l"));
    let top_pt = anchor_emu_pt(top_raw);
    let right_pt = anchor_emu_pt(right_raw);
    let bottom_pt = anchor_emu_pt(bottom_raw);
    let left_pt = anchor_emu_pt(left_raw);
    AnchorEdgesWire {
        top_pt,
        top_status: anchor_value_status(top_raw, top_pt),
        right_pt,
        right_status: anchor_value_status(right_raw, right_pt),
        bottom_pt,
        bottom_status: anchor_value_status(bottom_raw, bottom_pt),
        left_pt,
        left_status: anchor_value_status(left_raw, left_pt),
    }
}

fn parse_anchor_axis(container: &roxmltree::Node, name: &str) -> AnchorAxisWire {
    let Some(node) = find_position_node(container, name) else {
        return AnchorAxisWire::default();
    };
    let relative_from_raw = node.attribute("relativeFrom");
    let relative_from = relative_from_raw.map(str::to_string);
    let relative_from_valid = relative_from_raw.filter(|value| {
        if name == "positionH" {
            matches!(
                *value,
                "character"
                    | "column"
                    | "insideMargin"
                    | "leftMargin"
                    | "margin"
                    | "outsideMargin"
                    | "page"
                    | "rightMargin"
            )
        } else {
            matches!(
                *value,
                "bottomMargin"
                    | "insideMargin"
                    | "line"
                    | "margin"
                    | "outsideMargin"
                    | "page"
                    | "paragraph"
                    | "topMargin"
            )
        }
    });
    let percent_name = if name == "positionH" {
        "pctPosHOffset"
    } else {
        "pctPosVOffset"
    };
    let percent_node = node
        .descendants()
        .find(|child| child.is_element() && child.tag_name().name() == percent_name);
    let percent = percent_node
        .and_then(|child| child.text())
        .and_then(|raw| raw.trim().parse::<f64>().ok())
        .map(|value| value / 100_000.0);
    let align_node = node
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "align");
    let align = align_node
        .and_then(|child| child.text())
        .map(str::trim)
        .filter(|value| !value.is_empty())
        .filter(|value| {
            if name == "positionH" {
                matches!(*value, "center" | "inside" | "left" | "outside" | "right")
            } else {
                matches!(*value, "bottom" | "center" | "inside" | "outside" | "top")
            }
        })
        .map(str::to_string);
    let offset_node = node
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "posOffset");
    let offset = offset_node.and_then(|child| anchor_emu_pt(child.text()));
    let authored = usize::from(percent_node.is_some())
        + usize::from(align_node.is_some())
        + usize::from(offset_node.is_some());
    let choice = if authored != 1 {
        if authored == 0 {
            AnchorAxisChoiceWire::Missing
        } else {
            AnchorAxisChoiceWire::Invalid
        }
    } else if percent_node.is_some() {
        percent.map_or(AnchorAxisChoiceWire::Invalid, |fraction| {
            AnchorAxisChoiceWire::Percent { fraction }
        })
    } else if align_node.is_some() {
        align.map_or(AnchorAxisChoiceWire::Invalid, |value| {
            AnchorAxisChoiceWire::Align { value }
        })
    } else {
        offset.map_or(AnchorAxisChoiceWire::Invalid, |value_pt| {
            AnchorAxisChoiceWire::Offset { value_pt }
        })
    };
    AnchorAxisWire {
        relative_from,
        relative_from_status: anchor_value_status(relative_from_raw, relative_from_valid),
        choice,
    }
}

fn parse_effect_extent(node: roxmltree::Node) -> AnchorEdgesWire {
    anchor_edges(node)
}

fn parse_relative_size_axis(
    container: &roxmltree::Node,
    outer: &str,
    inner: &str,
) -> Option<AnchorRelativeSizeAxisWire> {
    let node = find_position_node(container, outer)?;
    let relative_from_raw = node.attribute("relativeFrom");
    let fraction_node = node
        .descendants()
        .find(|child| child.is_element() && child.tag_name().name() == inner);
    let raw_fraction = fraction_node.and_then(|child| child.text());
    let fraction = raw_fraction
        .and_then(|raw| raw.trim().parse::<f64>().ok())
        .map(|value| value / 100_000.0);
    let relative_from_valid = relative_from_raw.filter(|value| {
        if outer == "sizeRelH" {
            matches!(
                *value,
                "margin" | "page" | "leftMargin" | "rightMargin" | "insideMargin" | "outsideMargin"
            )
        } else {
            matches!(
                *value,
                "margin" | "page" | "topMargin" | "bottomMargin" | "insideMargin" | "outsideMargin"
            )
        }
    });
    Some(AnchorRelativeSizeAxisWire {
        relative_from: relative_from_raw.map(str::to_string),
        relative_from_status: anchor_value_status(relative_from_raw, relative_from_valid),
        fraction,
        fraction_status: match fraction_node {
            None => AnchorValueStatusWire::Missing,
            Some(_) if fraction.is_some() => AnchorValueStatusWire::Valid,
            Some(_) => AnchorValueStatusWire::Invalid,
        },
    })
}

fn parse_raw_transform(xfrm: roxmltree::Node) -> AnchorRawTransformWire {
    let parse = |node: Option<roxmltree::Node>, attr: &str| {
        node.and_then(|value| value.attribute(attr))
            .and_then(|raw| raw.parse::<f64>().ok())
    };
    let off = xfrm
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "off");
    let ext = xfrm
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "ext");
    let child_off = xfrm
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "chOff");
    let child_ext = xfrm
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "chExt");
    AnchorRawTransformWire {
        offset_x_emu: parse(off, "x"),
        offset_y_emu: parse(off, "y"),
        extent_width_emu: parse(ext, "cx"),
        extent_height_emu: parse(ext, "cy"),
        child_offset_x_emu: parse(child_off, "x"),
        child_offset_y_emu: parse(child_off, "y"),
        child_extent_width_emu: parse(child_ext, "cx"),
        child_extent_height_emu: parse(child_ext, "cy"),
        rotation_units: xfrm.attribute("rot").and_then(|raw| raw.parse().ok()),
        flip_h: xfrm.attribute("flipH").and_then(parse_on_off),
        flip_v: xfrm.attribute("flipV").and_then(parse_on_off),
    }
}

#[derive(Clone)]
pub(super) struct AnchorGroupMetadata {
    child_source_id: String,
    source_index: usize,
    source_count: usize,
    transform_chain: Vec<AnchorRawTransformWire>,
    child_transform: Option<AnchorRawTransformWire>,
}

pub(super) type AnchorGroupMetadataIndex = HashMap<usize, AnchorGroupMetadata>;

#[cfg(test)]
std::thread_local! {
    pub(super) static ANCHOR_GROUP_METADATA_INDEX_BUILDS: std::cell::Cell<usize> = const {
        std::cell::Cell::new(0)
    };
}

pub(super) fn anchor_group_metadata_index(wgp: roxmltree::Node) -> AnchorGroupMetadataIndex {
    #[cfg(test)]
    ANCHOR_GROUP_METADATA_INDEX_BUILDS.with(|count| count.set(count.get() + 1));
    // Count exactly the sources `visit` indexes (direct `pic`/`wsp` children of
    // the group and its nested `grpSp`s). A `pic`/`wsp` inside a child's text
    // box story belongs to a nested drawing, not to this group.
    fn count_sources(group: roxmltree::Node) -> usize {
        group
            .children()
            .filter(|node| node.is_element())
            .map(|child| match child.tag_name().name() {
                "pic" | "wsp" => 1,
                "grpSp" => count_sources(child),
                _ => 0,
            })
            .sum()
    }
    let source_count = count_sources(wgp);
    fn visit(
        group: roxmltree::Node,
        inherited_chain: &[AnchorRawTransformWire],
        source_count: usize,
        source_index: &mut usize,
        result: &mut AnchorGroupMetadataIndex,
    ) {
        let mut chain = inherited_chain.to_vec();
        if let Some(xfrm) = group_xfrm(group) {
            chain.push(parse_raw_transform(xfrm));
        }
        for child in group.children().filter(|node| node.is_element()) {
            match child.tag_name().name() {
                "pic" | "wsp" => {
                    let child_transform = child
                        .children()
                        .find(|node| node.is_element() && node.tag_name().name() == "spPr")
                        .and_then(|sp_pr| {
                            sp_pr
                                .children()
                                .find(|node| node.is_element() && node.tag_name().name() == "xfrm")
                        })
                        .map(parse_raw_transform);
                    result.insert(
                        child.range().start,
                        AnchorGroupMetadata {
                            child_source_id: format!("group-child-{}", child.range().start),
                            source_index: *source_index,
                            source_count,
                            transform_chain: chain.clone(),
                            child_transform,
                        },
                    );
                    *source_index += 1;
                }
                "grpSp" => visit(child, &chain, source_count, source_index, result),
                _ => {}
            }
        }
    }
    let mut result = HashMap::new();
    let mut source_index = 0;
    visit(wgp, &[], source_count, &mut source_index, &mut result);
    result
}

pub(super) fn parse_anchor_group_wire(
    metadata: &AnchorGroupMetadata,
    resolved_child_frame: DrawingRect,
) -> AnchorGroupWire {
    AnchorGroupWire {
        child_source_id: metadata.child_source_id.clone(),
        source_index: metadata.source_index,
        source_count: metadata.source_count,
        transform_chain: metadata.transform_chain.clone(),
        child_transform: metadata.child_transform.clone(),
        resolved_child_frame: AnchorResolvedChildFrameWire {
            offset_x_pt: resolved_child_frame.x / 12700.0,
            offset_y_pt: resolved_child_frame.y / 12700.0,
            width_pt: resolved_child_frame.width / 12700.0,
            height_pt: resolved_child_frame.height / 12700.0,
            rotation_deg: resolved_child_frame.rotation_degrees,
            flip_h: resolved_child_frame.flip_h,
            flip_v: resolved_child_frame.flip_v,
        },
    }
}

/// [MS-OI29500] §§2.1.1354/.1357 (DrawingML `wp:wrapPolygon`) and
/// [MS-OE376] §2.1.1692(uu) (VML `wrapcoords`; the shared VML attribute notes
/// that §§2.1.1710-.1711 apply to shape and shapetype) both place Word's wrap polygon
/// in one fixed 21600×21600 square mapped anisotropically onto the shape's
/// bounding rectangle with its origin at the top-left corner.
///
/// Neither schema bounds the vertex count, and retained layout compiles tight
/// and through polygons exactly; a self-intersecting polygon has up to
/// V(V-3)/2 crossings, so time and memory grow quadratically (measured worst
/// case for random 256-vertex contours: about 0.1s and 14MB). Library resource
/// governance, not an Office rule: a polygon above the budget wraps around its
/// own bounding rectangle, so the object still paints and excludes text from
/// the authored extent. An invalid polygon keeps only its invalid count, which
/// already rejects it.
const MAX_WRAP_POLYGON_POINTS: usize = 256;

/// Longest excerpt of an unparseable coordinate kept for diagnostics. Every
/// i64 fits in 20 bytes, so a valid coordinate never needs more.
const MAX_INVALID_WRAP_COORDINATE_TEXT_BYTES: usize = 32;

/// The retained text of one authored polygon coordinate. Rust's integer parser
/// accepts any number of leading zeros and a `+` sign, so a token's length does
/// not bound its value's size; a parsed coordinate keeps its canonical decimal
/// form (byte-identical to what Word writes), and an unparseable one, including
/// an i64 overflow, keeps a bounded leading excerpt so it stays distinguishable
/// from an absent attribute. Retained bytes per polygon are therefore
/// O(`MAX_WRAP_POLYGON_POINTS`) whatever the token lengths.
fn wrap_coordinate_text(raw: Option<&str>, value: Option<i64>) -> Option<String> {
    match (raw, value) {
        // No authored text (absent attribute, or a generated fallback vertex).
        (None, _) => None,
        (Some(_), Some(value)) => Some(value.to_string()),
        (Some(raw), None) => {
            let mut end = raw.len().min(MAX_INVALID_WRAP_COORDINATE_TEXT_BYTES);
            while !raw.is_char_boundary(end) {
                end -= 1;
            }
            Some(raw[..end].to_string())
        }
    }
}

/// One-pass wrap polygon accumulator. It keeps at most
/// `MAX_WRAP_POLYGON_POINTS` vertices and allocates their bounded coordinate
/// text only while they can still be retained, so memory stays bounded by the
/// budget and work stays linear in the authored list however long it is.
#[derive(Default)]
pub(super) struct WrapPolygonBuilder {
    points: Vec<AnchorPointWire>,
    pub(super) point_count: usize,
    invalid_point_count: usize,
    x_range: Option<(i64, i64)>,
    y_range: Option<(i64, i64)>,
}

impl WrapPolygonBuilder {
    pub(super) fn push(
        &mut self,
        x: Option<i64>,
        y: Option<i64>,
        raw_x: Option<&str>,
        raw_y: Option<&str>,
    ) {
        fn widen(range: &mut Option<(i64, i64)>, value: Option<i64>) {
            if let Some(value) = value {
                *range =
                    Some(range.map_or((value, value), |(lo, hi)| (lo.min(value), hi.max(value))));
            }
        }
        self.point_count += 1;
        if x.is_none() || y.is_none() {
            self.invalid_point_count += 1;
        }
        widen(&mut self.x_range, x);
        widen(&mut self.y_range, y);
        if self.point_count <= MAX_WRAP_POLYGON_POINTS {
            self.points.push(AnchorPointWire {
                x,
                y,
                raw_x: wrap_coordinate_text(raw_x, x),
                raw_y: wrap_coordinate_text(raw_y, y),
            });
        } else if self.point_count == MAX_WRAP_POLYGON_POINTS + 1 {
            self.points = Vec::new();
        }
    }

    pub(super) fn finish(self, edited: bool) -> AnchorPolygonWire {
        let points = if self.point_count > MAX_WRAP_POLYGON_POINTS {
            match (self.invalid_point_count, self.x_range, self.y_range) {
                (0, Some((x0, x1)), Some((y0, y1))) => [(x0, y0), (x0, y1), (x1, y1), (x1, y0)]
                    .into_iter()
                    .map(|(x, y)| AnchorPointWire {
                        x: Some(x),
                        y: Some(y),
                        raw_x: None,
                        raw_y: None,
                    })
                    .collect(),
                _ => Vec::new(),
            }
        } else {
            self.points
        };
        AnchorPolygonWire {
            edited,
            coordinate_space: AnchorPolygonSpaceWire {
                width: 21600,
                height: 21600,
            },
            points,
            invalid_point_count: self.invalid_point_count,
        }
    }
}

/// Private, lossless acquisition facts for retained layout. The public run
/// model intentionally remains unchanged. ECMA-376 Part 1 §§20.4.2.3,
/// 20.4.2.6 and 20.4.2.16 require anchor and child-wrap distances/effects to
/// remain distinct; [MS-OI29500] §§2.1.1354/.1357 define Word's polygon points
/// in a fixed 21600×21600 shape coordinate space.
pub(super) fn parse_anchor_acquisition_wire(container: &roxmltree::Node) -> AnchorAcquisitionWire {
    let simple = container
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "simplePos");
    let simple_attr = container.attribute("simplePos");
    let extent = container
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "extent");
    let parent_effect = container
        .children()
        .find(|child| child.is_element() && child.tag_name().name() == "effectExtent");
    let wrap_nodes: Vec<_> = container
        .children()
        .filter(|child| {
            child.is_element()
                && matches!(
                    child.tag_name().name(),
                    "wrapNone" | "wrapSquare" | "wrapTight" | "wrapThrough" | "wrapTopAndBottom"
                )
        })
        .collect();
    let authored_kinds = wrap_nodes
        .iter()
        .map(|node| node.tag_name().name().to_string())
        .collect::<Vec<_>>();
    let wrap = if wrap_nodes.len() == 1 {
        let node = wrap_nodes[0];
        let polygon_node = node
            .children()
            .find(|child| child.is_element() && child.tag_name().name() == "wrapPolygon");
        let polygon = polygon_node.map(|polygon| {
            let mut points = WrapPolygonBuilder::default();
            for point in polygon.children().filter(|point| {
                point.is_element() && matches!(point.tag_name().name(), "start" | "lineTo")
            }) {
                let (raw_x, raw_y) = (point.attribute("x"), point.attribute("y"));
                points.push(
                    raw_x.and_then(|raw| raw.parse::<i64>().ok()),
                    raw_y.and_then(|raw| raw.parse::<i64>().ok()),
                    raw_x,
                    raw_y,
                );
            }
            points.finish(
                polygon
                    .attribute("edited")
                    .and_then(parse_on_off)
                    .unwrap_or(false),
            )
        });
        AnchorWrapWire {
            kind: match node.tag_name().name() {
                "wrapNone" => AnchorWrapKindWire::None,
                "wrapSquare" => AnchorWrapKindWire::Square,
                "wrapTight" => AnchorWrapKindWire::Tight,
                "wrapThrough" => AnchorWrapKindWire::Through,
                "wrapTopAndBottom" => AnchorWrapKindWire::TopAndBottom,
                _ => unreachable!(),
            },
            authored_kinds,
            side: node.attribute("wrapText").map(str::to_string),
            distances: anchor_edges(node),
            effect_extent: node
                .children()
                .find(|child| child.is_element() && child.tag_name().name() == "effectExtent")
                .map(parse_effect_extent),
            polygon,
        }
    } else {
        AnchorWrapWire {
            kind: if wrap_nodes.is_empty() {
                AnchorWrapKindWire::Missing
            } else {
                AnchorWrapKindWire::Invalid
            },
            authored_kinds,
            ..Default::default()
        }
    };
    let simple_enabled = simple_attr.and_then(parse_xsd_bool);
    let simple_x_raw = simple.and_then(|node| node.attribute("x"));
    let simple_y_raw = simple.and_then(|node| node.attribute("y"));
    let simple_x = anchor_emu_pt(simple_x_raw);
    let simple_y = anchor_emu_pt(simple_y_raw);
    let extent_width_raw = extent.and_then(|node| node.attribute("cx"));
    let extent_height_raw = extent.and_then(|node| node.attribute("cy"));
    let extent_width = anchor_emu_pt(extent_width_raw);
    let extent_height = anchor_emu_pt(extent_height_raw);
    let behind_raw = container.attribute("behindDoc");
    let behind_doc = behind_raw.and_then(parse_xsd_bool);
    let relative_height_raw = container.attribute("relativeHeight");
    let relative_height = relative_height_raw.and_then(|raw| raw.parse().ok());
    let locked_raw = container.attribute("locked");
    let locked = locked_raw.and_then(parse_xsd_bool);
    let allow_overlap_raw = container.attribute("allowOverlap");
    let allow_overlap = allow_overlap_raw.and_then(parse_xsd_bool);
    let layout_in_cell_raw = container.attribute("layoutInCell");
    let layout_in_cell = layout_in_cell_raw.and_then(parse_xsd_bool);
    AnchorAcquisitionWire {
        occurrence_id: format!("wp-anchor-{}", container.range().start),
        simple_position: AnchorSimplePositionWire {
            enabled: simple_enabled,
            status: anchor_value_status(simple_attr, simple_enabled),
            x_pt: simple_x,
            x_status: anchor_value_status(simple_x_raw, simple_x),
            y_pt: simple_y,
            y_status: anchor_value_status(simple_y_raw, simple_y),
        },
        horizontal: parse_anchor_axis(container, "positionH"),
        vertical: parse_anchor_axis(container, "positionV"),
        extent: AnchorExtentWire {
            width_pt: extent_width,
            height_pt: extent_height,
            width_status: anchor_value_status(extent_width_raw, extent_width),
            height_status: anchor_value_status(extent_height_raw, extent_height),
        },
        parent_effect_extent: parent_effect.map(parse_effect_extent).unwrap_or_default(),
        anchor_distances: anchor_edges(*container),
        relative_size: AnchorRelativeSizeWire {
            horizontal: parse_relative_size_axis(container, "sizeRelH", "pctWidth"),
            vertical: parse_relative_size_axis(container, "sizeRelV", "pctHeight"),
        },
        wrap,
        behavior: AnchorBehaviorWire {
            behind_doc,
            behind_doc_status: anchor_value_status(behind_raw, behind_doc),
            relative_height,
            relative_height_status: anchor_value_status(relative_height_raw, relative_height),
            locked,
            locked_status: anchor_value_status(locked_raw, locked),
            allow_overlap,
            allow_overlap_status: anchor_value_status(allow_overlap_raw, allow_overlap),
            layout_in_cell,
            layout_in_cell_status: anchor_value_status(layout_in_cell_raw, layout_in_cell),
        },
        group: None,
        vml: false,
        story_top_margin_floor: false,
        story_page_position: false,
    }
}

#[derive(Clone)]
pub(super) struct AnchorMeta {
    pub(super) wrap_mode: Option<String>,
    pub(super) wrap_side: Option<String>,
    pub(super) dist_top: f64,
    pub(super) dist_bottom: f64,
    pub(super) dist_left: f64,
    pub(super) dist_right: f64,
    /// ECMA-376 §20.4.2.3 `wp:anchor/@allowOverlap` — whether this floating
    /// object may overlap other floating objects. CT_Anchor requires the
    /// attribute; this legacy public-model adapter uses true only as its
    /// compatibility fallback. The private acquisition wire separately retains
    /// missing/invalid/explicit values for diagnostics.
    pub(super) allow_overlap: bool,
}

impl Default for AnchorMeta {
    fn default() -> Self {
        AnchorMeta {
            wrap_mode: None,
            wrap_side: None,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
            // Legacy public-model compatibility fallback, not a schema default.
            allow_overlap: true,
        }
    }
}

/// Parse wrap element and dist* padding from a wp:anchor container.
pub(super) fn parse_anchor_wrap(container: &roxmltree::Node) -> AnchorMeta {
    let to_pt = |s: &str| s.parse::<f64>().ok().map(|v| v / 12700.0).unwrap_or(0.0);
    let dist_top = container.attribute("distT").map(to_pt).unwrap_or(0.0);
    let dist_bottom = container.attribute("distB").map(to_pt).unwrap_or(0.0);
    let dist_left = container.attribute("distL").map(to_pt).unwrap_or(0.0);
    let dist_right = container.attribute("distR").map(to_pt).unwrap_or(0.0);

    // ECMA-376 §20.4.2.3 `wp:anchor/@allowOverlap`: "1"/"true" ⇒ true,
    // "0"/"false" ⇒ false. Missing is malformed CT_Anchor; this old adapter
    // retains its prior true fallback while the private wire records missing.
    let allow_overlap = attr_flag(container, "allowOverlap").unwrap_or(true);

    let mut wrap_mode: Option<String> = None;
    let mut wrap_side: Option<String> = None;

    for child in container.children().filter(|n| n.is_element()) {
        let name = child.tag_name().name();
        match name {
            "wrapSquare" => {
                wrap_mode = Some("square".into());
                wrap_side = child.attribute("wrapText").map(|s| s.to_string());
                break;
            }
            "wrapTopAndBottom" => {
                wrap_mode = Some("topAndBottom".into());
                break;
            }
            "wrapNone" => {
                wrap_mode = Some("none".into());
                break;
            }
            "wrapTight" => {
                wrap_mode = Some("tight".into());
                wrap_side = child.attribute("wrapText").map(|s| s.to_string());
                break;
            }
            "wrapThrough" => {
                wrap_mode = Some("through".into());
                wrap_side = child.attribute("wrapText").map(|s| s.to_string());
                break;
            }
            _ => {}
        }
    }

    AnchorMeta {
        wrap_mode,
        wrap_side,
        dist_top,
        dist_bottom,
        dist_left,
        dist_right,
        allow_overlap,
    }
}

/// Parse positionH — returns (posOffset_pt, needs_margin_offset).
/// "column" and "margin" relative offsets both mean: add marginLeft in the renderer.
/// `<wp:positionH>` / `<wp:positionV>` may live directly under `<wp:anchor>`,
/// or be wrapped in `<mc:AlternateContent>` for Word 2010+ pct-based positioning.
/// In the common wrapped form an understood wp14 Choice holds percentage
/// positioning and Fallback holds posOffset. ECMA-376 Part 3 §9.3 selects the
/// first fully understood Choice, otherwise Fallback.
fn find_position_node<'a, 'i>(
    container: &roxmltree::Node<'a, 'i>,
    name: &str,
) -> Option<roxmltree::Node<'a, 'i>> {
    if let Some(n) = container.children().find(|n| n.tag_name().name() == name) {
        return Some(n);
    }
    for ac in container
        .children()
        .filter(|n| n.tag_name().name() == "AlternateContent")
    {
        // ECMA-376 Part 3 §9.3: resolve Requires by namespace URI and use the
        // fallback when no supported Choice exists. Reuse the common MCE seam
        // used by DOCX/PPTX/XLSX instead of treating the first Choice as live.
        if let Some(selected) =
            ooxml_common::mce::select_alternate_content(ac, &docx_understands_drawing_ns)
        {
            if let Some(n) = selected
                .descendants()
                .find(|n| n.is_element() && n.tag_name().name() == name)
            {
                return Some(n);
            }
        }
    }
    None
}

pub(super) fn parse_anchor_pos_h(container: &roxmltree::Node) -> (f64, bool, Option<String>) {
    let pos = match find_position_node(container, "positionH") {
        Some(p) => p,
        None => return (0.0, false, None),
    };
    let rel = pos.attribute("relativeFrom").unwrap_or("page");
    let offset = pos
        .children()
        .find(|n| n.tag_name().name() == "posOffset")
        .and_then(|n| n.text())
        .and_then(|t| t.parse::<f64>().ok())
        .map(|emu| emu / 12700.0)
        .unwrap_or(0.0);
    // ECMA-376 §20.4.3.1: <wp:align>left|center|right</wp:align> takes
    // precedence over posOffset when both are present.
    let align = pos
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "align")
        .and_then(|n| n.text())
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty());
    let from_margin = matches!(rel, "column" | "margin" | "leftMargin" | "insideMargin");
    (offset, from_margin, align)
}

/// Parse positionV — returns (posOffset_pt, is_paragraph_relative, align).
pub(super) fn parse_anchor_pos_v(container: &roxmltree::Node) -> (f64, bool, Option<String>) {
    let pos = match find_position_node(container, "positionV") {
        Some(p) => p,
        None => return (0.0, false, None),
    };
    let rel = pos.attribute("relativeFrom").unwrap_or("page");
    let offset = pos
        .children()
        .find(|n| n.tag_name().name() == "posOffset")
        .and_then(|n| n.text())
        .and_then(|t| t.parse::<f64>().ok())
        .map(|emu| emu / 12700.0)
        .unwrap_or(0.0);
    let align = pos
        .children()
        .find(|n| n.is_element() && n.tag_name().name() == "align")
        .and_then(|n| n.text())
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty());
    let from_para = matches!(rel, "paragraph" | "line");
    (offset, from_para, align)
}

/// Read ECMA-376 §20.4.2.7 wp14:pctPos{H,V}Offset and the positionH/V
/// relativeFrom strings. Both values are normalized into a fraction in
/// `[0, 1]`; the renderer multiplies them by the relative container's
/// dimension. The relativeFrom string is captured raw ("page", "margin",
/// "topMargin", "rightMargin", "insideMargin", "paragraph", "line", …)
/// so the renderer can pick the right container and edge.
pub(super) fn parse_anchor_pct_pos(
    container: &roxmltree::Node,
) -> (Option<f64>, Option<f64>, Option<String>, Option<String>) {
    let read_pct = |pos_node: roxmltree::Node| -> Option<f64> {
        // <wp14:pctPos*Offset> may be wrapped in <mc:AlternateContent>/<mc:Choice>
        // — search descendants under positionH/V to be safe.
        pos_node
            .descendants()
            .filter(|n| n.is_element())
            .find(|n| matches!(n.tag_name().name(), "pctPosHOffset" | "pctPosVOffset"))
            .and_then(|n| n.text())
            .and_then(|t| t.parse::<f64>().ok())
            .map(|v| v / 100_000.0)
    };
    let read_rel = |pos_node: roxmltree::Node| -> Option<String> {
        pos_node.attribute("relativeFrom").map(|s| s.to_string())
    };
    let h_node = find_position_node(container, "positionH");
    let v_node = find_position_node(container, "positionV");
    (
        h_node.and_then(read_pct),
        v_node.and_then(read_pct),
        h_node.and_then(read_rel),
        v_node.and_then(read_rel),
    )
}

/// Read ECMA-376 §20.4.2.18 wp14:sizeRelH / sizeRelV — width/height as a
/// fraction of the relativeFrom container. Returns
/// `(width_pct, height_pct, width_relative_from, height_relative_from)`.
/// `pct == 0` is treated as None (fall back to extent), matching Word.
pub(super) fn parse_anchor_size_rel(
    container: &roxmltree::Node,
) -> (Option<f64>, Option<f64>, Option<String>, Option<String>) {
    let read = |outer_tag: &str, inner_tag: &str| -> (Option<f64>, Option<String>) {
        let node = container
            .children()
            .find(|n| n.tag_name().name() == outer_tag);
        let pct = node
            .and_then(|n| {
                n.descendants()
                    .find(|c| c.is_element() && c.tag_name().name() == inner_tag)
                    .and_then(|c| c.text())
                    .and_then(|t| t.parse::<f64>().ok())
            })
            .map(|v| v / 100_000.0)
            .filter(|v| *v > 0.0);
        let rel = node.and_then(|n| n.attribute("relativeFrom").map(|s| s.to_string()));
        (pct, rel)
    };
    let (w_pct, w_rel) = read("sizeRelH", "pctWidth");
    let (h_pct, h_rel) = read("sizeRelV", "pctHeight");
    (w_pct, h_pct, w_rel, h_rel)
}

#[cfg(test)]
mod allow_overlap_tests {
    use super::*;

    fn meta(anchor_attrs: &str) -> AnchorMeta {
        let xml = format!(
            r#"<wp:anchor xmlns:wp="urn:wp" {attrs}>
                 <wp:wrapSquare wrapText="bothSides"/>
               </wp:anchor>"#,
            attrs = anchor_attrs
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        parse_anchor_wrap(&doc.root_element())
    }

    // Hand-built/legacy public model compatibility: a missing required
    // @allowOverlap keeps the historical no-constraint value. Private parser
    // acquisition tests above retain the missing status instead.
    #[test]
    fn legacy_adapter_missing_allow_overlap_falls_back_true() {
        assert!(meta("").allow_overlap);
    }

    // §20.4.2.3 — allowOverlap="0" / "false" forbids overlap (false).
    #[test]
    fn allow_overlap_false_is_false() {
        assert!(!meta(r#"allowOverlap="0""#).allow_overlap);
        assert!(!meta(r#"allowOverlap="false""#).allow_overlap);
    }

    // §20.4.2.3 — allowOverlap="1" / "true" permits overlap (true).
    #[test]
    fn allow_overlap_true_is_true() {
        assert!(meta(r#"allowOverlap="1""#).allow_overlap);
        assert!(meta(r#"allowOverlap="true""#).allow_overlap);
    }

    // Non-anchor helper paths use the same legacy no-constraint fallback.
    #[test]
    fn default_anchor_meta_allows_overlap() {
        assert!(AnchorMeta::default().allow_overlap);
    }
}

#[cfg(test)]
mod anchor_acquisition_wire_tests {
    use super::*;

    fn facts(xml: &str) -> AnchorAcquisitionWire {
        let doc = roxmltree::Document::parse(xml).expect("anchor XML");
        parse_anchor_acquisition_wire(&doc.root_element())
    }

    #[test]
    fn retains_normative_anchor_and_wrap_inputs_without_collapsing_sources() {
        let wire = facts(
            r#"<wp:anchor xmlns:wp="urn:wp" xmlns:wp14="urn:wp14"
                 simplePos="1" behindDoc="1" relativeHeight="42"
                 locked="0" allowOverlap="0" layoutInCell="1"
                 distT="12700" distR="25400" distB="38100" distL="50800">
                 <wp:simplePos x="6350" y="-12700"/>
                 <wp:positionH relativeFrom="margin"><wp:align>inside</wp:align></wp:positionH>
                 <wp:positionV relativeFrom="paragraph"><wp:posOffset>127000</wp:posOffset></wp:positionV>
                 <wp:extent cx="254000" cy="127000"/>
                 <wp:effectExtent l="1270" t="2540" r="3810" b="5080"/>
                 <wp:wrapThrough wrapText="largest" distL="6350" distR="7620">
                   <wp:wrapPolygon edited="1">
                     <wp:start x="0" y="0"/>
                     <wp:lineTo x="21600" y="0"/>
                     <wp:lineTo x="24000" y="21600"/>
                   </wp:wrapPolygon>
                 </wp:wrapThrough>
                 <wp14:sizeRelH relativeFrom="page"><wp14:pctWidth>0</wp14:pctWidth></wp14:sizeRelH>
                 <wp14:sizeRelV relativeFrom="margin"><wp14:pctHeight>50000</wp14:pctHeight></wp14:sizeRelV>
               </wp:anchor>"#,
        );

        assert!(wire.occurrence_id.starts_with("wp-anchor-"));
        assert!(!wire.vml);
        assert_eq!(wire.simple_position.enabled, Some(true));
        assert_eq!(wire.simple_position.x_pt, Some(0.5));
        assert_eq!(wire.simple_position.x_status, AnchorValueStatusWire::Valid);
        assert_eq!(wire.simple_position.y_pt, Some(-1.0));
        assert_eq!(wire.simple_position.y_status, AnchorValueStatusWire::Valid);
        assert_eq!(wire.horizontal.relative_from.as_deref(), Some("margin"));
        assert!(
            matches!(wire.horizontal.choice, AnchorAxisChoiceWire::Align { ref value } if value == "inside")
        );
        assert_eq!(wire.vertical.relative_from.as_deref(), Some("paragraph"));
        assert!(
            matches!(wire.vertical.choice, AnchorAxisChoiceWire::Offset { value_pt } if value_pt == 10.0)
        );
        assert_eq!(wire.extent.width_pt, Some(20.0));
        assert_eq!(wire.extent.height_pt, Some(10.0));
        assert_eq!(wire.parent_effect_extent.left_pt, Some(0.1));
        assert_eq!(wire.anchor_distances.top_pt, Some(1.0));
        assert_eq!(wire.anchor_distances.left_pt, Some(4.0));
        assert_eq!(wire.wrap.kind, AnchorWrapKindWire::Through);
        assert_eq!(wire.wrap.side.as_deref(), Some("largest"));
        assert_eq!(wire.wrap.distances.left_pt, Some(0.5));
        assert_eq!(wire.wrap.distances.right_pt, Some(0.6));
        assert_eq!(wire.wrap.polygon.as_ref().map(|p| p.edited), Some(true));
        assert_eq!(wire.wrap.polygon.as_ref().unwrap().points[2].x, Some(24000));
        assert_eq!(
            wire.relative_size.horizontal.as_ref().unwrap().fraction,
            Some(0.0)
        );
        assert_eq!(
            wire.relative_size.vertical.as_ref().unwrap().fraction,
            Some(0.5)
        );
        assert_eq!(wire.behavior.behind_doc, Some(true));
        assert_eq!(wire.behavior.relative_height, Some(42));
        assert_eq!(wire.behavior.locked, Some(false));
        assert_eq!(wire.behavior.locked_status, AnchorValueStatusWire::Valid);
        assert_eq!(wire.behavior.allow_overlap, Some(false));
        assert_eq!(
            wire.behavior.allow_overlap_status,
            AnchorValueStatusWire::Valid
        );
        assert_eq!(wire.behavior.layout_in_cell, Some(true));
    }

    #[test]
    fn serializes_axis_choice_payloads_with_the_camel_case_wire_contract() {
        let wire = facts(
            r#"<wp:anchor xmlns:wp="urn:wp">
                 <wp:positionH relativeFrom="page"><wp:posOffset>12700</wp:posOffset></wp:positionH>
                 <wp:positionV relativeFrom="page"><wp:posOffset>25400</wp:posOffset></wp:positionV>
                 <wp:extent cx="12700" cy="12700"/><wp:wrapNone/>
               </wp:anchor>"#,
        );

        let json = serde_json::to_value(&wire).expect("anchor acquisition wire serializes");
        assert_eq!(json["horizontal"]["choice"]["valuePt"], 1.0);
        assert!(json["horizontal"]["choice"].get("value_pt").is_none());
        assert_eq!(json["vertical"]["choice"]["valuePt"], 2.0);
        assert!(json["vertical"]["choice"].get("value_pt").is_none());
    }

    #[test]
    fn preserves_child_effect_extent_and_missing_required_behavior_presence() {
        let wire = facts(
            r#"<wp:anchor xmlns:wp="urn:wp">
                 <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
                 <wp:positionV relativeFrom="page"><wp:align>top</wp:align></wp:positionV>
                 <wp:extent cx="12700" cy="12700"/>
                 <wp:wrapSquare wrapText="bothSides" distT="12700">
                   <wp:effectExtent l="2540" t="3810" r="5080" b="6350"/>
                 </wp:wrapSquare>
               </wp:anchor>"#,
        );

        assert_eq!(
            wire.behavior.allow_overlap_status,
            AnchorValueStatusWire::Missing
        );
        assert_eq!(wire.behavior.allow_overlap, None);
        assert_eq!(wire.wrap.distances.top_pt, Some(1.0));
        assert_eq!(wire.wrap.effect_extent.as_ref().unwrap().left_pt, Some(0.2));
        assert_eq!(wire.parent_effect_extent.left_pt, None);
    }

    #[test]
    fn mce_uses_supported_choice_and_falls_back_from_unknown_requirements() {
        let wire = facts(
            r#"<wp:anchor xmlns:wp="urn:wp" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
                 xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                 xmlns:x="urn:unsupported">
                 <mc:AlternateContent>
                   <mc:Choice Requires="x"><wp:positionH relativeFrom="page"><wp:align>right</wp:align></wp:positionH></mc:Choice>
                   <mc:Fallback><wp:positionH relativeFrom="margin"><wp:posOffset>12700</wp:posOffset></wp:positionH></mc:Fallback>
                 </mc:AlternateContent>
                 <mc:AlternateContent>
                   <mc:Choice Requires="wp14"><wp:positionV relativeFrom="page"><wp14:pctPosVOffset>0</wp14:pctPosVOffset></wp:positionV></mc:Choice>
                   <mc:Fallback><wp:positionV relativeFrom="page"><wp:posOffset>25400</wp:posOffset></wp:positionV></mc:Fallback>
                 </mc:AlternateContent>
                 <wp:extent cx="12700" cy="12700"/><wp:wrapNone/>
               </wp:anchor>"#,
        );

        assert_eq!(wire.horizontal.relative_from.as_deref(), Some("margin"));
        assert!(
            matches!(wire.horizontal.choice, AnchorAxisChoiceWire::Offset { value_pt } if value_pt == 1.0)
        );
        assert!(
            matches!(wire.vertical.choice, AnchorAxisChoiceWire::Percent { fraction } if fraction == 0.0)
        );
    }

    #[test]
    fn malformed_choice_values_remain_diagnostic_instead_of_becoming_defaults() {
        let wire = facts(
            r#"<wp:anchor xmlns:wp="urn:wp" simplePos="maybe" behindDoc="bad"
                 relativeHeight="many" locked="perhaps" allowOverlap="sometimes" layoutInCell="perhaps">
                 <wp:simplePos x="0" y="0"/>
                 <wp:positionH><wp:align>left</wp:align><wp:posOffset>0</wp:posOffset></wp:positionH>
                 <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
                 <wp:extent cx="wide" cy="12700"/>
                 <wp:wrapSquare wrapText="bothSides"/><wp:wrapNone/>
               </wp:anchor>"#,
        );
        assert_eq!(wire.simple_position.status, AnchorValueStatusWire::Invalid);
        assert_eq!(wire.simple_position.enabled, None);
        assert!(matches!(
            wire.horizontal.choice,
            AnchorAxisChoiceWire::Invalid
        ));
        assert_eq!(
            wire.horizontal.relative_from_status,
            AnchorValueStatusWire::Missing
        );
        assert_eq!(wire.extent.width_status, AnchorValueStatusWire::Invalid);
        assert_eq!(wire.wrap.kind, AnchorWrapKindWire::Invalid);
        assert_eq!(wire.wrap.authored_kinds, vec!["wrapSquare", "wrapNone"]);
        assert_eq!(
            wire.behavior.behind_doc_status,
            AnchorValueStatusWire::Invalid
        );
        assert_eq!(
            wire.behavior.relative_height_status,
            AnchorValueStatusWire::Invalid
        );
        assert_eq!(wire.behavior.locked_status, AnchorValueStatusWire::Invalid);
        assert_eq!(
            wire.behavior.allow_overlap_status,
            AnchorValueStatusWire::Invalid
        );
        assert_eq!(
            wire.behavior.layout_in_cell_status,
            AnchorValueStatusWire::Invalid
        );
    }

    #[test]
    fn retains_presence_and_validity_for_every_required_anchor_behavior_attribute() {
        let missing = facts(
            r#"<wp:anchor xmlns:wp="urn:wp">
              <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
              <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
              <wp:extent cx="12700" cy="12700"/><wp:wrapNone/>
            </wp:anchor>"#,
        );
        assert_eq!(
            missing.behavior.behind_doc_status,
            AnchorValueStatusWire::Missing
        );
        assert_eq!(
            missing.behavior.relative_height_status,
            AnchorValueStatusWire::Missing
        );
        assert_eq!(
            missing.behavior.locked_status,
            AnchorValueStatusWire::Missing
        );
        assert_eq!(
            missing.behavior.layout_in_cell_status,
            AnchorValueStatusWire::Missing
        );
        assert_eq!(
            missing.behavior.allow_overlap_status,
            AnchorValueStatusWire::Missing
        );

        let invalid = facts(
            r#"<wp:anchor xmlns:wp="urn:wp" behindDoc="off" relativeHeight="-1"
                 locked="on" layoutInCell="off" allowOverlap="on">
              <wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>
              <wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>
              <wp:extent cx="12700" cy="12700"/><wp:wrapNone/>
            </wp:anchor>"#,
        );
        assert_eq!(
            invalid.behavior.behind_doc_status,
            AnchorValueStatusWire::Invalid
        );
        assert_eq!(
            invalid.behavior.relative_height_status,
            AnchorValueStatusWire::Invalid
        );
        assert_eq!(
            invalid.behavior.locked_status,
            AnchorValueStatusWire::Invalid
        );
        assert_eq!(
            invalid.behavior.layout_in_cell_status,
            AnchorValueStatusWire::Invalid
        );
        assert_eq!(
            invalid.behavior.allow_overlap_status,
            AnchorValueStatusWire::Invalid
        );
    }

    #[test]
    fn simple_position_coordinates_preserve_missing_and_invalid_independently() {
        let missing_x = facts(
            r#"<wp:anchor xmlns:wp="urn:wp" simplePos="1">
              <wp:simplePos y="0"/><wp:extent cx="12700" cy="12700"/><wp:wrapNone/>
            </wp:anchor>"#,
        );
        assert_eq!(
            missing_x.simple_position.x_status,
            AnchorValueStatusWire::Missing
        );
        assert_eq!(
            missing_x.simple_position.y_status,
            AnchorValueStatusWire::Valid
        );

        let invalid_y = facts(
            r#"<wp:anchor xmlns:wp="urn:wp" simplePos="1">
              <wp:simplePos x="0" y="not-a-coordinate"/>
              <wp:extent cx="12700" cy="12700"/><wp:wrapNone/>
            </wp:anchor>"#,
        );
        assert_eq!(
            invalid_y.simple_position.x_status,
            AnchorValueStatusWire::Valid
        );
        assert_eq!(
            invalid_y.simple_position.y_status,
            AnchorValueStatusWire::Invalid
        );
    }

    #[test]
    fn malformed_polygon_points_are_retained_with_raw_values() {
        let wire = facts(
            r#"<wp:anchor xmlns:wp="urn:wp"><wp:extent cx="12700" cy="12700"/>
              <wp:wrapTight wrapText="bothSides"><wp:wrapPolygon>
                <wp:start x="oops" y="0"/><wp:lineTo x="21600"/><wp:lineTo x="0" y="21600"/>
              </wp:wrapPolygon></wp:wrapTight></wp:anchor>"#,
        );
        let polygon = wire.wrap.polygon.unwrap();
        assert_eq!(polygon.points.len(), 3);
        assert_eq!(polygon.invalid_point_count, 2);
        assert_eq!(polygon.points[0].raw_x.as_deref(), Some("oops"));
        assert_eq!(polygon.points[0].x, None);
        assert_eq!(polygon.points[1].raw_y, None);
    }

    fn polygon_coords(polygon: &AnchorPolygonWire) -> Vec<(Option<i64>, Option<i64>)> {
        polygon
            .points
            .iter()
            .map(|point| (point.x, point.y))
            .collect()
    }

    fn drawing_polygon(points: &str) -> AnchorPolygonWire {
        facts(&format!(
            r#"<wp:anchor xmlns:wp="urn:wp"><wp:extent cx="12700" cy="12700"/>
              <wp:wrapTight wrapText="bothSides"><wp:wrapPolygon>{points}</wp:wrapPolygon>
              </wp:wrapTight></wp:anchor>"#
        ))
        .wrap
        .polygon
        .unwrap()
    }

    fn drawing_points(count: usize) -> String {
        (0..count)
            .map(|i| {
                let tag = if i == 0 { "start" } else { "lineTo" };
                format!(r#"<wp:{tag} x="{}" y="{}"/>"#, i % 300, 21600 - i % 500)
            })
            .collect()
    }

    const FRAME: [(Option<i64>, Option<i64>); 5] = [
        (Some(0), Some(0)),
        (Some(0), Some(21600)),
        (Some(21600), Some(21600)),
        (Some(21600), Some(0)),
        (Some(0), Some(0)),
    ];

    #[test]
    fn wrapcoords_over_budget_parse_in_bounded_memory() {
        let raw = format!(
            "0 0 0 21600 21600 21600 21600 0 {}",
            "0 0 ".repeat(2_000_000)
        );
        let mut polygon = None;
        let peak = crate::allocation_tests::peak(|| {
            polygon = Some(vml_word_wrap_polygon(Some(&raw)));
        });
        assert!(peak < 64 * 1024, "wrapcoords peak {peak} bytes");
        let polygon = polygon.unwrap();
        assert_eq!(polygon.invalid_point_count, 0);
        assert_eq!(&polygon_coords(&polygon), &FRAME[..4]);
        assert!(polygon
            .points
            .iter()
            .all(|p| p.raw_x.is_none() && p.raw_y.is_none()));
    }

    #[test]
    fn wrap_polygon_over_budget_acquires_in_bounded_memory() {
        let xml = format!(
            r#"<wp:anchor xmlns:wp="urn:wp"><wp:extent cx="12700" cy="12700"/>
              <wp:wrapTight wrapText="bothSides"><wp:wrapPolygon>{}</wp:wrapPolygon>
              </wp:wrapTight></wp:anchor>"#,
            drawing_points(300_000)
        );
        let doc = roxmltree::Document::parse_with_options(
            &xml,
            roxmltree::ParsingOptions {
                nodes_limit: u32::MAX,
                ..Default::default()
            },
        )
        .unwrap();
        let mut wire = None;
        let peak = crate::allocation_tests::peak(|| {
            wire = Some(parse_anchor_acquisition_wire(&doc.root_element()));
        });
        assert!(peak < 128 * 1024, "wrapPolygon peak {peak} bytes");
        let polygon = wire.unwrap().wrap.polygon.unwrap();
        assert_eq!(
            polygon_coords(&polygon),
            [
                (Some(0), Some(21101)),
                (Some(0), Some(21600)),
                (Some(299), Some(21600)),
                (Some(299), Some(21101)),
            ]
        );
    }

    /// Parse a body of `paragraphs` in which 100 tight-wrapped shapes reference
    /// shapetype `t`, check every shape acquires its polygon, and return the
    /// `wrapcoords` bytes scanned.
    fn parse_inherited_wrapcoords(paragraphs: &str) -> usize {
        use std::io::{Cursor, Write};
        let document = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word"><w:body>{paragraphs}<w:sectPr/></w:body></w:document>"#
        );
        let mut bytes = Vec::new();
        {
            let mut archive = zip::ZipWriter::new(Cursor::new(&mut bytes));
            crate::parser::write_test_content_types(&mut archive);
            archive
                .start_file(
                    "word/document.xml",
                    zip::write::SimpleFileOptions::default(),
                )
                .unwrap();
            archive.write_all(document.as_bytes()).unwrap();
            archive.finish().unwrap();
        }
        WRAPCOORDS_SCANNED_BYTES.with(|scanned| scanned.set(0));
        let mut json = String::new();
        let peak = crate::allocation_tests::peak(|| {
            json = crate::parse_docx_native(&bytes).unwrap();
        });
        let scanned = WRAPCOORDS_SCANNED_BYTES.with(std::cell::Cell::get);
        assert!(json.len() < 1024 * 1024, "JSON is {} bytes", json.len());
        assert!(peak < 32 * 1024 * 1024, "parse peak {peak} bytes");
        let model: serde_json::Value = serde_json::from_str(&json).unwrap();
        let mut polygons = Vec::new();
        let mut pending = vec![&model];
        while let Some(value) = pending.pop() {
            match value {
                serde_json::Value::Object(map) => {
                    if let Some(polygon) = map.get("polygon").filter(|p| p.is_object()) {
                        polygons.push(polygon.clone());
                    }
                    pending.extend(map.values());
                }
                serde_json::Value::Array(items) => pending.extend(items),
                _ => {}
            }
        }
        assert_eq!(polygons.len(), 100);
        assert!(polygons.iter().all(|polygon| polygon["points"]
            == serde_json::json!([
                { "x": 0, "y": 0, "rawX": "0", "rawY": "0" },
                { "x": 0, "y": 21600, "rawX": "0", "rawY": "21600" },
                { "x": 21600, "y": 21600, "rawX": "21600", "rawY": "21600" },
                { "x": 21600, "y": 0, "rawX": "21600", "rawY": "0" },
            ])));
        scanned
    }

    const INHERITING_SHAPE: &str = r##"<v:shape type="#t" style="position:absolute;margin-left:10pt;margin-top:10pt;width:100pt;height:100pt;mso-position-horizontal-relative:page;mso-position-vertical-relative:page"><w10:wrap type="tight"/></v:shape>"##;

    fn zero_padded_shapetype(zeros: usize) -> (String, String) {
        let wrapcoords = format!("{} 0 0 21600 21600 21600 21600 0", "0".repeat(zeros));
        let shapetype = format!(
            r#"<v:shapetype id="t" o:spt="1" coordsize="21600,21600" wrapcoords="{wrapcoords}"/>"#
        );
        (wrapcoords, shapetype)
    }

    #[test]
    fn inherited_zero_padded_wrapcoords_stay_bounded_per_shape() {
        let (wrapcoords, shapetype) = zero_padded_shapetype(1_000_000);
        let scanned = parse_inherited_wrapcoords(&format!(
            "<w:p><w:r><w:pict>{shapetype}{}<v:group/></w:pict></w:r></w:p>",
            INHERITING_SHAPE.repeat(100)
        ));
        // One local definition is parsed once, not once per referencing shape.
        assert_eq!(scanned, wrapcoords.len());
    }

    #[test]
    fn recorded_shapetype_wrapcoords_are_parsed_once_per_definition() {
        // Small enough for the story's shapetype index, which re-parses the
        // recorded definition for every referencing shape.
        let (wrapcoords, shapetype) = zero_padded_shapetype(60_000);
        let earlier = format!("<w:p><w:r><w:pict>{shapetype}</w:pict></w:r></w:p>");
        // Shapes beside a group in one later pict, and one shape per pict.
        for later in [
            format!(
                "<w:p><w:r><w:pict>{}<v:group/></w:pict></w:r></w:p>",
                INHERITING_SHAPE.repeat(100)
            ),
            format!("<w:p><w:r><w:pict>{INHERITING_SHAPE}</w:pict></w:r></w:p>").repeat(100),
        ] {
            let scanned = parse_inherited_wrapcoords(&format!("{earlier}{later}"));
            assert_eq!(scanned, wrapcoords.len());
        }
    }

    #[test]
    fn coordinate_text_is_canonical_or_a_bounded_invalid_excerpt() {
        let vml = vml_word_wrap_polygon(Some("+0 007 21600,0 0 21600"));
        assert_eq!(
            vml.points
                .iter()
                .map(|p| (p.raw_x.as_deref(), p.raw_y.as_deref()))
                .collect::<Vec<_>>(),
            [
                (Some("0"), Some("7")),
                (Some("21600"), Some("0")),
                (Some("0"), Some("21600"))
            ]
        );
        // An i64 overflow is unparseable, so VML keeps its frame fallback.
        let overflow = vml_word_wrap_polygon(Some("0 0 99999999999999999999 0 0 1"));
        assert_eq!(polygon_coords(&overflow), FRAME);
        let long_invalid = format!("{}x", "9".repeat(10_000));
        let drawing = drawing_polygon(&format!(
            r#"<wp:start x="{}" y="{long_invalid}"/><wp:lineTo x="99999999999999999999" y="{}é{long_invalid}"/><wp:lineTo x="1" y="2"/>"#,
            "0".repeat(10_000),
            "9".repeat(31)
        ));
        assert_eq!(drawing.invalid_point_count, 2);
        let texts: Vec<_> = drawing
            .points
            .iter()
            .map(|p| (p.x, p.raw_x.as_deref(), p.y, p.raw_y.as_deref()))
            .collect();
        assert_eq!(
            texts,
            [
                (Some(0), Some("0"), None, Some(&"9".repeat(32)[..])),
                (
                    None,
                    Some("99999999999999999999"),
                    None,
                    Some(&"9".repeat(31)[..])
                ),
                (Some(1), Some("1"), Some(2), Some("2")),
            ]
        );
    }

    #[test]
    fn wrapcoords_budget_boundary_and_malformed_lists() {
        let coords = |count: usize| {
            (0..count)
                .map(|i| format!("{} {}", i % 300, 21600 - i % 500))
                .collect::<Vec<_>>()
                .join(" ")
        };
        let at_limit = vml_word_wrap_polygon(Some(&coords(256)));
        assert_eq!(at_limit.points.len(), 256);
        assert_eq!(at_limit.points[255].x, Some(255));
        assert_eq!(at_limit.points[255].raw_y.as_deref(), Some("21345"));
        let over = vml_word_wrap_polygon(Some(&coords(257)));
        assert_eq!(
            polygon_coords(&over),
            [
                (Some(0), Some(21344)),
                (Some(0), Some(21600)),
                (Some(256), Some(21600)),
                (Some(256), Some(21344)),
            ]
        );
        let comma = vml_word_wrap_polygon(Some("0,0, 10,0 ,10,10"));
        assert_eq!(comma.points.len(), 3);
        assert_eq!(comma.points[2].raw_x.as_deref(), Some("10"));
        for malformed in [
            None,
            Some(""),
            Some("0 0 10 0"),
            Some("0 0 10 0 10"),
            Some("0 0 10 0 10 1.5"),
            Some("0 0 10 0 10 x"),
            Some(format!("{} 7", coords(300)).as_str()),
            Some(format!("{} 7 x", coords(300)).as_str()),
        ] {
            let polygon = vml_word_wrap_polygon(malformed);
            assert_eq!(polygon_coords(&polygon), FRAME, "{malformed:?}");
            assert!(polygon
                .points
                .iter()
                .all(|p| p.raw_x.is_none() && p.raw_y.is_none()));
            assert_eq!(polygon.invalid_point_count, 0);
        }
    }

    #[test]
    fn wrap_polygon_budget_boundary_keeps_invalid_counts() {
        let at_limit = drawing_polygon(&drawing_points(256));
        assert_eq!(at_limit.points.len(), 256);
        assert_eq!(at_limit.points[255].raw_x.as_deref(), Some("255"));
        let over = drawing_polygon(&drawing_points(257));
        assert_eq!(over.points.len(), 4);
        assert_eq!(over.points[2].x, Some(256));
        let invalid_at_limit =
            drawing_polygon(&format!(r#"{}<wp:lineTo x="1"/>"#, drawing_points(255)));
        assert_eq!(invalid_at_limit.points.len(), 256);
        assert_eq!(invalid_at_limit.invalid_point_count, 1);
        let invalid_over = drawing_polygon(&format!(
            r#"{}<wp:lineTo x="1" y="z"/><wp:lineTo y="2"/>"#,
            drawing_points(256)
        ));
        assert!(invalid_over.points.is_empty());
        assert_eq!(invalid_over.invalid_point_count, 2);
        let invalid_first_over = drawing_polygon(&format!(
            r#"<wp:start x="q" y="0"/>{}"#,
            drawing_points(256)
        ));
        assert!(invalid_first_over.points.is_empty());
        assert_eq!(invalid_first_over.invalid_point_count, 1);
    }

    #[test]
    fn unknown_axis_alignment_values_are_invalid() {
        let wire = facts(
            r#"<wp:anchor xmlns:wp="urn:wp">
              <wp:positionH relativeFrom="page"><wp:align>diagonal</wp:align></wp:positionH>
              <wp:positionV relativeFrom="page"><wp:align>sideways</wp:align></wp:positionV>
              <wp:extent cx="12700" cy="12700"/><wp:wrapNone/>
            </wp:anchor>"#,
        );
        assert!(matches!(
            wire.horizontal.choice,
            AnchorAxisChoiceWire::Invalid
        ));
        assert!(matches!(
            wire.vertical.choice,
            AnchorAxisChoiceWire::Invalid
        ));
    }

    #[test]
    fn group_relation_uses_xml_source_order_and_raw_transform_chain() {
        let xml = r#"<wpg:wgp xmlns:wpg="urn:wpg" xmlns:wps="urn:wps" xmlns:pic="urn:pic" xmlns:a="urn:a">
          <wpg:grpSpPr><a:xfrm rot="60000"><a:off x="10" y="20"/><a:ext cx="30" cy="40"/><a:chOff x="1" y="2"/><a:chExt cx="3" cy="4"/></a:xfrm></wpg:grpSpPr>
          <wps:wsp><wps:spPr><a:xfrm><a:off x="9" y="10"/><a:ext cx="11" cy="12"/></a:xfrm></wps:spPr></wps:wsp>
          <pic:pic><pic:spPr><a:xfrm flipV="1"><a:off x="90" y="100"/><a:ext cx="110" cy="120"/></a:xfrm></pic:spPr></pic:pic>
          <wps:wsp><wps:spPr><a:xfrm><a:off x="19" y="20"/><a:ext cx="21" cy="22"/></a:xfrm></wps:spPr></wps:wsp>
        </wpg:wgp>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let root = doc.root_element();
        let picture = root
            .descendants()
            .find(|node| node.tag_name().name() == "pic")
            .unwrap();
        let index = anchor_group_metadata_index(root);
        let group = parse_anchor_group_wire(
            index.get(&picture.range().start).unwrap(),
            DrawingRect {
                x: 12700.0,
                y: 25400.0,
                width: 38100.0,
                height: 50800.0,
                rotation_degrees: 12.0,
                flip_h: true,
                flip_v: false,
            },
        );
        assert_eq!(
            group.source_index, 1,
            "shape/image interleave must follow XML order"
        );
        assert_eq!(group.source_count, 3);
        assert!(group.child_source_id.starts_with("group-child-"));
        assert_eq!(group.transform_chain[0].offset_x_emu, Some(10.0));
        assert_eq!(
            group.child_transform.as_ref().unwrap().extent_width_emu,
            Some(110.0)
        );
        assert_eq!(group.child_transform.as_ref().unwrap().flip_v, Some(true));
        assert_eq!(group.resolved_child_frame.offset_x_pt, 1.0);
        assert_eq!(group.resolved_child_frame.offset_y_pt, 2.0);
        assert_eq!(group.resolved_child_frame.width_pt, 3.0);
        assert_eq!(group.resolved_child_frame.height_pt, 4.0);
        assert_eq!(group.resolved_child_frame.rotation_deg, 12.0);
        assert!(group.resolved_child_frame.flip_h);
    }
}
