//! Shared DrawingML non-visual-properties helpers (`cNvPr` / `docPr`).
//!
//! Every OOXML host embeds the same DrawingML non-visual drawing properties
//! (ECMA-376 §20.1.2.2.8 `CT_NonVisualDrawingProps`, exposed as `<*:cNvPr>` in
//! pptx/xlsx drawings and as `<wp:docPr>` on a WordprocessingML `<wp:inline>` /
//! `<wp:anchor>`). Its `hidden` attribute (`xsd:boolean`, default `false`)
//! marks a drawing object that must **not** be rendered. This predicate is the
//! single source of truth for reading that flag across the three parsers.

use roxmltree::Node;

/// Parse an `xsd:boolean` attribute value. Per the W3C XML Schema lexical
/// space, the four valid literals are `true` / `false` / `1` / `0`; any other
/// text is not a valid boolean and yields `None` (callers apply the schema
/// default themselves). Surrounding whitespace is tolerated.
pub fn parse_xsd_bool(value: &str) -> Option<bool> {
    match value.trim() {
        "true" | "1" => Some(true),
        "false" | "0" => Some(false),
        _ => None,
    }
}

/// True when a DrawingML non-visual-properties node
/// (`<*:cNvPr>` or `<wp:docPr>`) carries `hidden` set to a truthy
/// `xsd:boolean` (§20.1.2.2.8 / §20.4.2.5). Absent or `false`/`0` → not hidden
/// (the schema default). A hidden drawing object is not rendered.
pub fn nv_props_hidden(nv_props: Node) -> bool {
    nv_props
        .attribute("hidden")
        .and_then(parse_xsd_bool)
        .unwrap_or(false)
}

/// The `cNvPr` of a drawing-tree node (shape, connector, picture, graphic
/// frame or group), read from its own non-visual wrapper and never from a
/// descendant, so a group is not confused with one of its members.
pub fn own_cnv_pr<'a, 'i>(node: Node<'a, 'i>) -> Option<Node<'a, 'i>> {
    let child = |node: Node<'a, 'i>, name: &str| {
        node.children()
            .find(|n| n.is_element() && n.tag_name().name() == name)
    };
    [
        "nvSpPr",
        "nvCxnSpPr",
        "nvPicPr",
        "nvGraphicFramePr",
        "nvGrpSpPr",
    ]
    .iter()
    .find_map(|wrapper| child(child(node, wrapper)?, "cNvPr"))
}

/// True when a drawing-tree node's own `cNvPr` hides it (§20.1.2.2.8). Hidden
/// nodes are skipped at parse time; a hidden group elides its whole subtree.
pub fn drawing_node_hidden(node: Node) -> bool {
    own_cnv_pr(node).is_some_and(nv_props_hidden)
}

/// One DrawingML group-transform step (ECMA-376 §20.1.7.5 and Annex L
/// §L.4.7.4): child bounding box, parent bounding box, then flip and rotation.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct DrawingGroupSpec {
    pub off_x: f64,
    pub off_y: f64,
    pub ext_x: f64,
    pub ext_y: f64,
    pub child_off_x: f64,
    pub child_off_y: f64,
    pub child_ext_x: f64,
    pub child_ext_y: f64,
    pub rotation_degrees: f64,
    pub flip_h: bool,
    pub flip_v: bool,
}

/// Cumulative DrawingML group hierarchy, composed from the outermost group
/// inwards: scale/flip/rotation give the size and orientation of a child
/// (Annex L §L.4.7.4–§L.4.7.6, and `box_scale`), the matrix its centre.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct DrawingGroupTransform {
    pub scale_x: f64,
    pub scale_y: f64,
    pub rotation_degrees: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    m11: f64,
    m12: f64,
    m21: f64,
    m22: f64,
    tx: f64,
    ty: f64,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct DrawingRect {
    pub x: f64,
    pub y: f64,
    pub width: f64,
    pub height: f64,
    pub rotation_degrees: f64,
    pub flip_h: bool,
    pub flip_v: bool,
}

/// Compose the orientation terms from the Annex L transform matrices.
///
/// A reflection reverses rotation direction (`F × R(θ) = R(-θ) × F`), while
/// two reflections preserve it. The parent reflection must therefore be
/// applied to the child's authored rotation before the angles are combined.
fn compose_rotation(
    parent_rotation: f64,
    parent_flip_h: bool,
    parent_flip_v: bool,
    child_rotation: f64,
) -> f64 {
    let child_direction = if parent_flip_h ^ parent_flip_v {
        -1.0
    } else {
        1.0
    };
    parent_rotation + child_direction * child_rotation
}

/// Whether the spreadsheet anchor of an object with this `a:xfrm` rotation and
/// flips holds its box after a quarter turn: the object's own box then has the
/// same centre, with width and height exchanged.
///
/// ECMA-376 Part 1 does not say which box an anchor describes (20.5.2.1,
/// 20.5.2.24, 20.5.2.33).
/// Observed in Excel for Windows with 375 objects at 0 to 360 degrees, past a
/// full turn and negative: the range is [45, 135) and [225, 315), to 1/60000
/// degree. The angle counts reversed when exactly one
/// flip is set, so 45 degrees with one flip is outside and
/// 135 inside. It holds for shapes, pictures, connectors and groups, in all
/// three kinds of anchor and every `editAs`, and for shapes, pictures and
/// connectors saved as XLS. The size and place in `a:xfrm` have no influence.
/// A chart frame is not turned at all.
pub fn anchor_holds_turned_box(rotation_degrees: f64, flip_h: bool, flip_v: bool) -> bool {
    let stored = if flip_h != flip_v {
        -rotation_degrees
    } else {
        rotation_degrees
    };
    (45.0..135.0).contains(&stored.rem_euclid(180.0))
}

impl DrawingGroupTransform {
    pub const IDENTITY: Self = Self {
        scale_x: 1.0,
        scale_y: 1.0,
        rotation_degrees: 0.0,
        flip_h: false,
        flip_v: false,
        m11: 1.0,
        m12: 0.0,
        m21: 0.0,
        m22: 1.0,
        tx: 0.0,
        ty: 0.0,
    };

    pub fn from_group(spec: DrawingGroupSpec) -> Self {
        Self::IDENTITY.compose_group(spec)
    }

    /// The transform for the children of a group that lies in this one. The
    /// nested group is first placed as any other child, so its own turn decides
    /// which factors stretch its box; its children then follow that box.
    pub fn compose_group(self, spec: DrawingGroupSpec) -> Self {
        let (parent_x, parent_y) = self.box_scale(spec.rotation_degrees, spec.flip_h, spec.flip_v);
        let ratio = |ext: f64, child_ext: f64| {
            if child_ext != 0.0 {
                ext / child_ext
            } else {
                1.0
            }
        };
        let scale_x = parent_x * ratio(spec.ext_x, spec.child_ext_x);
        let scale_y = parent_y * ratio(spec.ext_y, spec.child_ext_y);
        let placed = self.apply_rect(DrawingRect {
            x: spec.off_x,
            y: spec.off_y,
            width: spec.ext_x,
            height: spec.ext_y,
            rotation_degrees: spec.rotation_degrees,
            flip_h: spec.flip_h,
            flip_v: spec.flip_v,
        });
        let (sin, cos) = placed.rotation_degrees.to_radians().sin_cos();
        let fx = if placed.flip_h { -1.0 } else { 1.0 };
        let fy = if placed.flip_v { -1.0 } else { 1.0 };
        let center_x = placed.x + placed.width / 2.0;
        let center_y = placed.y + placed.height / 2.0;
        let dx = placed.x - spec.child_off_x * scale_x - center_x;
        let dy = placed.y - spec.child_off_y * scale_y - center_y;
        Self {
            scale_x,
            scale_y,
            rotation_degrees: placed.rotation_degrees,
            flip_h: placed.flip_h,
            flip_v: placed.flip_v,
            m11: cos * fx * scale_x,
            m12: -sin * fy * scale_y,
            m21: sin * fx * scale_x,
            m22: cos * fy * scale_y,
            tx: center_x + cos * fx * dx - sin * fy * dy,
            ty: center_y + sin * fx * dx + cos * fy * dy,
        }
    }

    /// The factors for the width and height of a child with this rotation and
    /// these flips.
    ///
    /// ECMA-376 Part 1 Annex L.4.7.4 scales a child on its authored axes.
    /// Office stretches the box it stores instead, which is the turned one in
    /// the ranges of [`anchor_holds_turned_box`]: the width then takes the
    /// vertical factor. Observed in Office for Windows with 178 children
    /// of stretched, turned and nested groups (shapes, pictures, connectors and
    /// text boxes), the same in DOCX and PPTX; the text keeps its size.
    pub fn box_scale(self, rotation_degrees: f64, flip_h: bool, flip_v: bool) -> (f64, f64) {
        if anchor_holds_turned_box(rotation_degrees, flip_h, flip_v) {
            (self.scale_y, self.scale_x)
        } else {
            (self.scale_x, self.scale_y)
        }
    }

    pub fn map_point(self, x: f64, y: f64) -> (f64, f64) {
        (
            self.m11 * x + self.m12 * y + self.tx,
            self.m21 * x + self.m22 * y + self.ty,
        )
    }

    /// Place a child with its authored bounding box and own rotation/flip.
    pub fn apply_rect(self, rect: DrawingRect) -> DrawingRect {
        let (center_x, center_y) =
            self.map_point(rect.x + rect.width / 2.0, rect.y + rect.height / 2.0);
        let (scale_x, scale_y) = self.box_scale(rect.rotation_degrees, rect.flip_h, rect.flip_v);
        let mapped_width = rect.width * scale_x;
        let mapped_height = rect.height * scale_y;
        DrawingRect {
            x: center_x - mapped_width / 2.0,
            y: center_y - mapped_height / 2.0,
            width: mapped_width,
            height: mapped_height,
            rotation_degrees: compose_rotation(
                self.rotation_degrees,
                self.flip_h,
                self.flip_v,
                rect.rotation_degrees,
            ),
            flip_h: self.flip_h ^ rect.flip_h,
            flip_v: self.flip_v ^ rect.flip_v,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use roxmltree::Document;

    #[test]
    fn parse_xsd_bool_accepts_all_four_literals() {
        assert_eq!(parse_xsd_bool("true"), Some(true));
        assert_eq!(parse_xsd_bool("1"), Some(true));
        assert_eq!(parse_xsd_bool("false"), Some(false));
        assert_eq!(parse_xsd_bool("0"), Some(false));
        // Whitespace tolerated.
        assert_eq!(parse_xsd_bool("  1 "), Some(true));
        // Anything else is not a valid boolean.
        assert_eq!(parse_xsd_bool("yes"), None);
        assert_eq!(parse_xsd_bool(""), None);
        assert_eq!(parse_xsd_bool("TRUE"), None); // case-sensitive per XSD
    }

    fn node_from(xml: &str) -> Document<'_> {
        Document::parse(xml).unwrap()
    }

    #[test]
    fn nv_props_hidden_reads_boolean_default_false() {
        // hidden="1" and hidden="true" → hidden.
        for attr in ["1", "true"] {
            let xml = format!(r#"<cNvPr id="2" name="x" hidden="{attr}"/>"#);
            let doc = node_from(&xml);
            assert!(nv_props_hidden(doc.root_element()), "hidden={attr}");
        }
        // hidden="0" / "false" / absent → not hidden.
        for xml in [
            r#"<cNvPr id="2" name="x" hidden="0"/>"#,
            r#"<cNvPr id="2" name="x" hidden="false"/>"#,
            r#"<cNvPr id="2" name="x"/>"#,
        ] {
            let doc = node_from(xml);
            assert!(!nv_props_hidden(doc.root_element()), "xml={xml}");
        }
    }

    /// A group of `ext` about the origin, over the child space `child`.
    fn stretched(ext: [f64; 2], child: [f64; 4], rotation: f64, flip: &str) -> DrawingGroupSpec {
        DrawingGroupSpec {
            off_x: -ext[0] / 2.0,
            off_y: -ext[1] / 2.0,
            ext_x: ext[0],
            ext_y: ext[1],
            child_off_x: child[0],
            child_off_y: child[1],
            child_ext_x: child[2],
            child_ext_y: child[3],
            rotation_degrees: rotation,
            flip_h: flip.contains('H'),
            flip_v: flip.contains('V'),
        }
    }

    /// Cases of the DOCX and PPTX control: a 32 x 10 child in a 40 x 40 child
    /// space, as centre from the middle of the outermost group, width, height.
    fn assert_child(groups: &[DrawingGroupSpec], rotation: f64, flip: &str, expected: [f64; 4]) {
        let placed = groups
            .iter()
            .fold(DrawingGroupTransform::IDENTITY, |transform, group| {
                transform.compose_group(*group)
            })
            .apply_rect(DrawingRect {
                x: 6.0,
                y: 12.0,
                width: 32.0,
                height: 10.0,
                rotation_degrees: rotation,
                flip_h: flip.contains('H'),
                flip_v: flip.contains('V'),
            });
        let actual = [
            placed.x + placed.width / 2.0,
            placed.y + placed.height / 2.0,
            placed.width,
            placed.height,
        ];
        assert!(
            actual
                .iter()
                .zip(expected)
                .all(|(a, e)| (a - e).abs() < 1e-3),
            "{groups:?} > {rotation} {flip}: {actual:?}"
        );
    }

    const CHILD_SPACE: [f64; 4] = [0.0, 0.0, 40.0, 40.0];

    #[test]
    fn a_stretched_group_stretches_the_turned_box_near_quarter_turns() {
        let x2 = [stretched([80.0, 40.0], CHILD_SPACE, 0.0, "")];
        let along = [4.0, -3.0, 64.0, 10.0];
        let across = [4.0, -3.0, 32.0, 20.0];
        for (rotation, flip, expected) in [
            (0.0, "", along),
            (30.0, "", along),
            (44.99, "", along),
            (45.0, "", across),
            (90.0, "", across),
            (134.99, "", across),
            (135.0, "", along),
            (180.0, "", along),
            (225.0, "", across),
            (270.0, "", across),
            (315.0, "", along),
            (45.0, "H", along),
            (45.0, "HV", across),
            (135.0, "V", across),
        ] {
            assert_child(&x2, rotation, flip, expected);
        }
        let uneven = [stretched([68.0, 24.0], CHILD_SPACE, 0.0, "")];
        assert_child(&uneven, 135.0, "", [3.4, -1.8, 54.4, 6.0]);
        assert_child(&uneven, 225.0, "", [3.4, -1.8, 19.2, 17.0]);
        // The turn of the group itself does not count for its children.
        let turned = [stretched([80.0, 40.0], CHILD_SPACE, 45.0, "")];
        assert_child(&turned, 45.0, "", [4.9497, 0.707, 32.0, 20.0]);
    }

    #[test]
    fn a_nested_group_is_stretched_as_a_child_before_its_own_children() {
        let outer = stretched([100.0, 50.0], [-25.0, -25.0, 50.0, 50.0], 0.0, "");
        let inner = |rotation, flip| stretched([40.0, 40.0], CHILD_SPACE, rotation, flip);
        for (group, rotation, expected) in [
            (inner(30.0, ""), 30.0, [4.9641, -0.5981, 64.0, 10.0]),
            (inner(45.0, ""), 45.0, [5.6569, -2.8284, 64.0, 10.0]),
            (inner(90.0, ""), 90.0, [6.0, 2.0, 64.0, 10.0]),
            (inner(45.0, "H"), 0.0, [-0.707, -4.9497, 64.0, 10.0]),
        ] {
            assert_child(&[outer, group], rotation, "", expected);
        }
        let innermost = DrawingGroupSpec {
            off_x: 0.0,
            off_y: 0.0,
            ..inner(90.0, "")
        };
        let chain = [outer, inner(90.0, ""), innermost];
        assert_child(&chain, 0.0, "", [-4.0, 3.0, 64.0, 10.0]);
    }

    #[test]
    fn a_nested_group_without_an_extent_keeps_the_scale_of_its_parent() {
        let outer = stretched([80.0, 40.0], CHILD_SPACE, 0.0, "");
        let empty = stretched([0.0; 2], [0.0; 4], 0.0, "");
        let transform = DrawingGroupTransform::from_group(outer).compose_group(empty);
        assert_eq!((transform.scale_x, transform.scale_y), (2.0, 1.0));
        assert_eq!(transform.map_point(10.0, 10.0), (-20.0, -10.0));
    }

    #[test]
    fn nested_group_transform_composes_scale_and_translation() {
        let outer = DrawingGroupTransform::from_group(DrawingGroupSpec {
            off_x: 10.0,
            off_y: 20.0,
            ext_x: 200.0,
            ext_y: 300.0,
            child_off_x: 5.0,
            child_off_y: 10.0,
            child_ext_x: 100.0,
            child_ext_y: 100.0,
            rotation_degrees: 0.0,
            flip_h: false,
            flip_v: false,
        });
        let nested = outer.compose_group(DrawingGroupSpec {
            off_x: 30.0,
            off_y: 40.0,
            ext_x: 50.0,
            ext_y: 80.0,
            child_off_x: 10.0,
            child_off_y: 20.0,
            child_ext_x: 25.0,
            child_ext_y: 40.0,
            rotation_degrees: 0.0,
            flip_h: false,
            flip_v: false,
        });
        let point = nested.map_point(10.0, 20.0);

        assert!((point.0 - 60.0).abs() < 1e-6);
        assert!((point.1 - 110.0).abs() < 1e-6);
    }

    #[test]
    fn group_rotation_and_flip_map_center_and_compose_leaf_properties() {
        let transform = DrawingGroupTransform::from_group(DrawingGroupSpec {
            off_x: 0.0,
            off_y: 0.0,
            ext_x: 200.0,
            ext_y: 100.0,
            child_off_x: 0.0,
            child_off_y: 0.0,
            child_ext_x: 100.0,
            child_ext_y: 100.0,
            rotation_degrees: 90.0,
            flip_h: true,
            flip_v: false,
        });
        let mapped = transform.apply_rect(DrawingRect {
            x: 10.0,
            y: 20.0,
            width: 20.0,
            height: 10.0,
            rotation_degrees: 15.0,
            flip_h: false,
            flip_v: true,
        });

        assert!((mapped.x - 105.0).abs() < 1e-6);
        assert!((mapped.y - 105.0).abs() < 1e-6);
        assert!((mapped.width - 40.0).abs() < 1e-6);
        assert!((mapped.height - 10.0).abs() < 1e-6);
        assert!((mapped.rotation_degrees - 75.0).abs() < 1e-6);
        assert!(mapped.flip_h);
        assert!(mapped.flip_v);
    }

    #[test]
    fn reflected_group_reverses_nested_and_leaf_rotation_direction() {
        let reflected = DrawingGroupTransform::from_group(DrawingGroupSpec {
            off_x: 0.0,
            off_y: 0.0,
            ext_x: 100.0,
            ext_y: 100.0,
            child_off_x: 0.0,
            child_off_y: 0.0,
            child_ext_x: 100.0,
            child_ext_y: 100.0,
            rotation_degrees: 0.0,
            flip_h: true,
            flip_v: false,
        });
        let nested = reflected.compose_group(DrawingGroupSpec {
            off_x: 0.0,
            off_y: 0.0,
            ext_x: 100.0,
            ext_y: 100.0,
            child_off_x: 0.0,
            child_off_y: 0.0,
            child_ext_x: 100.0,
            child_ext_y: 100.0,
            rotation_degrees: 330.0,
            flip_h: false,
            flip_v: false,
        });
        let mapped = reflected.apply_rect(DrawingRect {
            x: 10.0,
            y: 20.0,
            width: 30.0,
            height: 40.0,
            rotation_degrees: 330.0,
            flip_h: true,
            flip_v: false,
        });

        assert!((nested.rotation_degrees + 330.0).abs() < 1e-6);
        assert!((mapped.rotation_degrees + 330.0).abs() < 1e-6);
        assert!(!mapped.flip_h);
        assert!(!mapped.flip_v);
    }

    /// The edges as Excel for Windows draws them.
    #[test]
    fn an_anchor_holds_the_turned_box_from_45_up_to_135_degrees() {
        let unit = 1.0 / 60000.0;
        for (degrees, turned) in [
            (0.0, false),
            (45.0 - unit, false),
            (45.0, true),
            (135.0 - unit, true),
            (135.0, false),
            (180.0, false),
            (225.0, true),
            (315.0 - unit, true),
            (315.0, false),
            (-45.0, false),
            (-90.0, true),
            (-135.0, true),
            (405.0, true),
            (495.0, false),
        ] {
            assert_eq!(
                anchor_holds_turned_box(degrees, false, false),
                turned,
                "{degrees}"
            );
            assert_eq!(
                anchor_holds_turned_box(degrees, true, true),
                turned,
                "{degrees}"
            );
        }
        // One flip reverses the angle, which moves the closed edge.
        for (degrees, turned) in [
            (45.0, false),
            (90.0, true),
            (135.0, true),
            (225.0, false),
            (315.0, true),
        ] {
            assert_eq!(
                anchor_holds_turned_box(degrees, true, false),
                turned,
                "{degrees}"
            );
            assert_eq!(
                anchor_holds_turned_box(degrees, false, true),
                turned,
                "{degrees}"
            );
        }
    }
}
