//! Anchored OfficeArt groups for the direct model (MS-ODRAW 2.2.16, 2.2.38,
//! 2.2.39 and 2.2.40; MS-DOC 2.9.253).
//!
//! The top-level group's SPA rectangle is its frame on the page. Its
//! OfficeArtFSPGR record defines the group coordinate system, in which each
//! member's OfficeArtChildAnchor is expressed; a nested group maps its own
//! OfficeArtFSPGR onto its child anchor in the parent's system. Mapping is the
//! linear rectangle-to-rectangle transform these records define.
//!
//! Rotation and flips (MS-ODRAW 2.3.18.5 defines only the clockwise angle
//! about the centre; 2.2.40 fFlipH/fFlipV) follow `super::oriented`, the
//! OfficeArt placement rule a PowerPoint control established, as far as
//! Word's own DOCX of the same drawings in the local corpus shows (the DOC
//! files having been saved by Word from those DOCX files):
//! - A member whose angle, normalised to [0, 360), lies in [45, 135) or
//!   [225, 315) stores its rotated bounds as its child anchor: Word's DOCX
//!   gives the same angle with width and height exchanged about the same
//!   centre (90 degrees, three members). Members at 44.25, 136.16, 224.39 and
//!   318.31 degrees store their unrotated box unchanged. Mapping the stored
//!   bounds through the group before the exchange reproduces the scale order
//!   that the DOCX reader applies to Word's exact quarter turns.
//! - A top-level group rotated by 180 degrees keeps its unrotated SPA frame
//!   and member coordinates (Word's DOCX: `rot="10800000"` on the group
//!   transform with the same extent); members turn about the group centre.
//!
//! A turned or flipped group turns and flips its members about the centre of
//! its own frame, outer groups after inner ones, as nested DrawingML group
//! transforms do (ECMA-376 Annex L.4.7.4-L.4.7.6). A nested group is a shape
//! of its parent's coordinate system: its rotated bounds are exchanged and
//! its members turn in the parent's units, before the ancestors scale the
//! result (the exchange after mapping above is Word's observed behaviour for
//! a member that is not a group). Word evidence covers the
//! cases above only: other group angles, flipped groups, turned nested
//! groups, turned and flipped members, turned pictures and turned text follow
//! the same rule without a Word control. Members that are straight
//! connectors keep their static path; endpoint rerouting is not
//! reconstructed.

use super::super::{u32_at, unsupported};
use super::{
    direct_alignment, oriented, records, shape, turned_content, Anchor, Content, Part, Placement,
    ResolvedDrawing, Store,
};
use crate::doc::pictures::Options as PictureOptions;
use crate::officeart::{properties, Record};

const MAX_MEMBERS: usize = 10_000;
const MAX_DEPTH: usize = 16;

/// One displayed group member, in source (paint) order.
pub(in crate::doc) struct Member {
    pub content: Content,
    /// Unrotated x, y, width, height in EMUs relative to the top-level group
    /// frame; `rotation` (degrees, clockwise) turns it about its centre.
    pub frame: [f64; 4],
    pub rotation: f64,
    pub flip: [bool; 2],
    pub spid: u32,
}

/// A turned or flipped group: its unrotated frame in the top-level frame, its
/// clockwise rotation in degrees, its flips, and the scale from the
/// coordinate system the group lies in (its parent's) to the top-level frame.
#[derive(Clone, Copy)]
struct Turn {
    frame: [f64; 4],
    rotation: f64,
    flip: [bool; 2],
    scale: [f64; 2],
}

impl Turn {
    /// `None` for a group that neither turns nor flips its members.
    fn new(frame: [f64; 4], rotation: f64, flip: [bool; 2], scale: [f64; 2]) -> Option<Self> {
        (rotation != 0.0 || flip != [false; 2]).then_some(Self {
            frame,
            rotation,
            flip,
            scale,
        })
    }

    /// Flip, then turn, `member` about the centre of the group frame. A
    /// single flip reverses the direction of the member's own rotation
    /// (F x R(a) = R(-a) x F).
    ///
    /// A nested group turns in its parent's coordinate system, before the
    /// ancestors scale it: with member frames already mapped to the
    /// top-level frame, the offset from the group centre is taken back to
    /// the parent's units, turned, and scaled again (S R F S^-1). Sizes
    /// scale on the authored axes (Annex L.4.7.6).
    fn apply(&self, member: &mut Member) {
        let [x, y, width, height] = member.frame;
        let [left, top, group_width, group_height] = self.frame;
        if self.rotation == 180.0 && self.flip == [false; 2] {
            // A half turn is the point reflection through the centre.
            member.frame = [
                left + (left + group_width) - x - width,
                top + (top + group_height) - y - height,
                width,
                height,
            ];
        } else {
            let centre = [left + group_width / 2.0, top + group_height / 2.0];
            // A degenerate axis has no offset to scale.
            let scale = self
                .scale
                .map(|scale| if scale > 0.0 { scale } else { 1.0 });
            let mut offset = [
                (x + width / 2.0 - centre[0]) / scale[0],
                (y + height / 2.0 - centre[1]) / scale[1],
            ];
            for (offset, flip) in offset.iter_mut().zip(self.flip) {
                if flip {
                    *offset = -*offset;
                }
            }
            // Exact for quarter turns; the y axis points down.
            let (sin, cos) = match self.rotation {
                0.0 => (0.0, 1.0),
                90.0 => (1.0, 0.0),
                180.0 => (0.0, -1.0),
                270.0 => (-1.0, 0.0),
                angle => angle.to_radians().sin_cos(),
            };
            member.frame = [
                centre[0] + (offset[0] * cos - offset[1] * sin) * scale[0] - width / 2.0,
                centre[1] + (offset[0] * sin + offset[1] * cos) * scale[1] - height / 2.0,
                width,
                height,
            ];
        }
        let direction = if self.flip[0] != self.flip[1] {
            -1.0
        } else {
            1.0
        };
        member.rotation = (self.rotation + direction * member.rotation).rem_euclid(360.0);
        member.flip = [
            member.flip[0] != self.flip[0],
            member.flip[1] != self.flip[1],
        ];
    }
}

/// The linear map from one group's coordinate system to the top-level frame.
#[derive(Clone, Copy)]
struct Map {
    origin: [f64; 2],
    scale: [f64; 2],
    offset: [f64; 2],
}

impl Map {
    fn new(system: [i32; 4], frame: [f64; 4]) -> Result<Self, String> {
        let [left, top, right, bottom] = system.map(f64::from);
        if right <= left || bottom <= top {
            return Err(unsupported("empty Word drawing group coordinate system"));
        }
        Ok(Self {
            origin: [left, top],
            scale: [frame[2] / (right - left), frame[3] / (bottom - top)],
            offset: [frame[0], frame[1]],
        })
    }

    fn rect(&self, rect: [i32; 4]) -> Result<[f64; 4], String> {
        self.frame(Self::local(rect)?)
    }

    /// A child anchor as x, y, width, height in the units it is stored in.
    fn local(rect: [i32; 4]) -> Result<[f64; 4], String> {
        let [left, top, right, bottom] = rect.map(f64::from);
        if right < left || bottom < top {
            return Err(unsupported("inverted Word drawing child anchor"));
        }
        Ok([left, top, right - left, bottom - top])
    }

    /// Map x, y, width, height of this coordinate system.
    fn frame(&self, [x, y, width, height]: [f64; 4]) -> Result<[f64; 4], String> {
        let frame = [
            self.offset[0] + (x - self.origin[0]) * self.scale[0],
            self.offset[1] + (y - self.origin[1]) * self.scale[1],
            width * self.scale[0],
            height * self.scale[1],
        ];
        if frame.iter().any(|value| !value.is_finite()) {
            return Err(unsupported("Word drawing child anchor exceeds its range"));
        }
        Ok(frame)
    }
}

fn rect(record: Record<'_>, name: &str) -> Result<[i32; 4], String> {
    if record.payload.len() != 16 {
        return Err(unsupported(format!("invalid Word drawing {name}")));
    }
    let mut values = [0; 4];
    for (index, value) in values.iter_mut().enumerate() {
        *value = u32_at(record.payload, index * 4)? as i32;
    }
    Ok(values)
}

/// The facts of one OfficeArtSpContainer header shared by groups and members.
struct Header<'a> {
    kind: u16,
    flags: u32,
    spid: u32,
    group_system: Option<[i32; 4]>,
    child_anchor: Option<[i32; 4]>,
    placement: Placement,
    picture: PictureOptions,
    record: Record<'a>,
    nested_solver: bool,
}

fn header<'a>(shape: Record<'a>, budget: &mut usize) -> Result<Header<'a>, String> {
    if shape.kind != 0xf004 || shape.version != 15 {
        return Err(unsupported("invalid Word drawing group member"));
    }
    let mut result = Header {
        kind: 0,
        flags: 0,
        spid: 0,
        group_system: None,
        child_anchor: None,
        placement: Placement::default(),
        picture: PictureOptions::default(),
        record: shape,
        nested_solver: false,
    };
    let mut seen = false;
    for record in records(shape.payload, budget)? {
        match record.kind {
            0xf00a => {
                if seen || record.version != 2 || record.payload.len() != 8 {
                    return Err(unsupported("invalid Word floating shape properties"));
                }
                seen = true;
                result.kind = record.instance;
                result.spid = u32_at(record.payload, 0)?;
                result.flags = u32_at(record.payload, 4)?;
            }
            0xf009 => result.group_system = Some(rect(record, "group coordinate system")?),
            0xf00f => result.child_anchor = Some(rect(record, "child anchor")?),
            0xf00b | 0xf122 => {
                result.picture.apply_indexed(record, budget)?;
                result.placement.apply(record, budget)?;
            }
            0xf005 => result.nested_solver = true,
            _ => {}
        }
    }
    if !seen {
        return Err(unsupported("Word drawing group member lacks its shape"));
    }
    Ok(result)
}

/// Classify a group shape's own properties. Groups have no geometry or
/// paint; only identification, editing, placement and zero relative-size
/// properties are accepted.
/// Returns the group's own stored rotation in degrees and, for an anchored
/// (`top_level`) group, its authored wrap contour (MS-ODRAW 2.3.4.7
/// pWrapPolygonVertices), which the caller projects for tight and through
/// wrapping. A nested group does not wrap text, so its contour stays
/// rejected. Also whether an anchored group is pseudo-inline (MS-ODRAW
/// 2.3.17.11 fPseudoInline, with its fUsefPseudoInline): a nested group
/// that claims it stays rejected.
fn group_properties<'a>(
    shape: Record<'a>,
    top_level: bool,
    budget: &mut usize,
) -> Result<(f64, Option<&'a [u8]>, bool), String> {
    let mut rotation = 0.0;
    let mut contour = None;
    let mut pseudo_inline = false;
    let mut visit = |property: properties::Property<'a>| -> Result<(), String> {
        let id = property.opid & 0x3fff;
        let value = property.value;
        match id {
            0x380 | 0x381 | 0x3a9 if property.complex.is_some() => Ok(()),
            0x383 if top_level && property.complex.is_some() => {
                contour = property.complex;
                Ok(())
            }
            0x4 => {
                rotation = f64::from(value as i32) / 65536.0;
                Ok(())
            }
            0x40..=0x7f | 0x384..=0x388 | 0x38f..=0x392 | 0x3aa | 0x3bf | 0x7c4 | 0x7c5 => Ok(()),
            0x7c0..=0x7c3 if value == 0 => Ok(()),
            0x7c2 | 0x7c3 if super::shape::no_relative_position(value) => Ok(()),
            // Diagram properties (MS-ODRAW 2.3.17): dgmt and its siblings
            // describe how an editor lays the group out as a diagram or a
            // drawing canvas. The members carry their own geometry.
            0x500..=0x53e => Ok(()),
            0x53f if value & 0x0001_0001 != 0x0001_0001 => Ok(()),
            0x53f if top_level => {
                pseudo_inline = true;
                Ok(())
            }
            _ => Err(unsupported(format!(
                "Word drawing group property {id:#06x}={value:#x} is not supported"
            ))),
        }
    };
    for record in records(shape.payload, budget)? {
        match record.kind {
            0xf00b => properties::visit(record, budget, &mut visit)?,
            0xf122 => properties::visit_tertiary(record, budget, &mut visit)?,
            _ => {}
        }
    }
    Ok((rotation, contour, pseudo_inline))
}

/// FSP flags of a group shape: fGroup, optionally fChild when nested, and
/// its flips. Patriarch, deleted, OLE, master-linked, connector and
/// background groups are rejected (MS-ODRAW 2.2.40).
fn check_group_flags(flags: u32, nested: bool) -> Result<(), String> {
    if flags & 0x1 == 0 || flags & 0x2 != u32::from(nested) << 1 {
        return Err(unsupported("invalid Word drawing group shape"));
    }
    if flags & 0x53c != 0 {
        return Err(unsupported(
            "Word drawing group has unsupported shape flags",
        ));
    }
    Ok(())
}

struct GroupRead {
    part: Part,
    nested_solver: bool,
    line_connector: bool,
    group_ids: Vec<u32>,
}

impl Store<'_> {
    pub(super) fn resolve_group(
        &mut self,
        part: Part,
        anchor: &Anchor,
        order: u32,
        group: Record<'_>,
    ) -> Result<Option<ResolvedDrawing>, String> {
        let children = records(group.payload, &mut self.budget)?;
        let head = header(children[0], &mut self.budget)?;
        check_group_flags(head.flags, false)?;
        if head.placement.script {
            self.omitted = true;
            return Ok(None);
        }
        if head.placement.hidden {
            // MS-ODRAW 2.3.4.44 fHidden, as for single drawings.
            return Ok(None);
        }
        let (stored, contour, pseudo_inline) =
            group_properties(head.record, true, &mut self.budget)?;
        let [left, top, right, bottom] = anchor.rect.map(i64::from);
        let extent = [(right - left) * 635, (bottom - top) * 635];
        if extent.iter().any(|value| *value <= 0) {
            return Err(unsupported("invalid Word drawing group extent"));
        }
        let system = head
            .group_system
            .ok_or_else(|| unsupported("Word drawing group lacks its coordinate system"))?;
        // The SPA rectangle is the group's anchor: its rotated bounds when
        // the group is turned towards a quarter turn (`super::oriented`).
        let flip = [head.flags & 0x40 != 0, head.flags & 0x80 != 0];
        let (frame, rotation) =
            oriented([0.0, 0.0, extent[0] as f64, extent[1] as f64], stored, flip);
        let map = Map::new(system, frame)?;
        let turns: Vec<Turn> = Turn::new(frame, rotation, flip, [1.0; 2])
            .into_iter()
            .collect();
        let align = if pseudo_inline {
            super::pseudo_inline_alignment(anchor, &head.placement, 0.0)?
        } else {
            direct_alignment(anchor, &head.placement)
        };
        let mut context = GroupRead {
            part,
            nested_solver: head.nested_solver,
            line_connector: false,
            group_ids: vec![head.spid],
        };
        let mut members = Vec::new();
        self.group_members(&children[1..], map, &turns, 0, &mut members, &mut context)?;
        if context.line_connector {
            let mut ids = std::collections::BTreeSet::new();
            if context.nested_solver
                || context
                    .group_ids
                    .iter()
                    .any(|spid| *spid == 0 || !ids.insert(*spid))
                || members
                    .iter()
                    .any(|member| member.spid == 0 || !ids.insert(member.spid))
            {
                return Err(unsupported(
                    "invalid Word line connector group ownership or solver scope",
                ));
            }
        }
        self.bind_group_ids(
            part,
            anchor.shape_id,
            context
                .group_ids
                .iter()
                .copied()
                .chain(members.iter().map(|member| member.spid)),
            context.line_connector,
        )?;
        // An authored contour shapes tight and through wrapping as for a
        // picture (MS-ODRAW 2.3.4.8). A group has no geoLeft..geoBottom, so
        // the default 0..21600 space spans its frame. A turned group or a
        // contour this reader does not decode stays rejected, as before.
        let wrap_polygon = match contour {
            Some(contour) if matches!(anchor.wrapping, 4 | 5) => {
                let polygon = (rotation == 0.0)
                    .then(|| {
                        super::ContourOptions {
                            vertices: Some(contour),
                            space: [None; 4],
                        }
                        .polygon(&mut self.budget)
                    })
                    .transpose()?
                    .flatten();
                Some(polygon.ok_or_else(|| {
                    unsupported("Word drawing group wrap contour is not supported")
                })?)
            }
            _ => None,
        };
        if members.is_empty() {
            return Ok(None);
        }
        let mut drawing = self.finish(
            anchor,
            &head.placement,
            order,
            extent,
            0,
            align,
            Content::Group(members),
        )?;
        drawing.wrap_polygon = wrap_polygon;
        // A pseudo-inline group flows in the line at its SPA extent, with its
        // turn, as a pseudo-inline shape does.
        drawing.inline = pseudo_inline;
        Ok(Some(drawing))
    }

    fn group_members(
        &mut self,
        children: &[Record<'_>],
        map: Map,
        turns: &[Turn],
        depth: usize,
        members: &mut Vec<Member>,
        context: &mut GroupRead,
    ) -> Result<(), String> {
        if depth > MAX_DEPTH {
            return Err(crate::rejection::resource(
                "Word drawing groups are nested too deeply",
            ));
        }
        for child in children {
            if members.len() >= MAX_MEMBERS {
                return Err(crate::rejection::resource(
                    "Word drawing group member budget exceeded",
                ));
            }
            match child.kind {
                0xf003 if child.version == 15 => {
                    let nested = records(child.payload, &mut self.budget)?;
                    let first = *nested
                        .first()
                        .ok_or_else(|| unsupported("empty Word drawing group"))?;
                    let head = header(first, &mut self.budget)?;
                    check_group_flags(head.flags, true)?;
                    if head.placement.script {
                        self.omitted = true;
                        continue;
                    }
                    if head.placement.hidden {
                        continue;
                    }
                    context.nested_solver |= head.nested_solver;
                    context.group_ids.push(head.spid);
                    let (stored, _, _) = group_properties(head.record, false, &mut self.budget)?;
                    let flip = [head.flags & 0x40 != 0, head.flags & 0x80 != 0];
                    // The group is a shape of its parent's coordinate system:
                    // its rotated bounds are exchanged there, before the
                    // ancestors scale the unrotated frame.
                    let (local, rotation) = oriented(
                        Map::local(head.child_anchor.ok_or_else(|| {
                            unsupported("nested Word drawing group lacks its child anchor")
                        })?)?,
                        stored,
                        flip,
                    );
                    let frame = map.frame(local)?;
                    let mut inner = turns.to_vec();
                    inner.extend(Turn::new(frame, rotation, flip, map.scale));
                    let system = head.group_system.ok_or_else(|| {
                        unsupported("Word drawing group lacks its coordinate system")
                    })?;
                    self.group_members(
                        &nested[1..],
                        Map::new(system, frame)?,
                        &inner,
                        depth + 1,
                        members,
                        context,
                    )?;
                }
                0xf004 => {
                    if let Some(mut member) = self.group_member(*child, map, context)? {
                        for turn in turns.iter().rev() {
                            turn.apply(&mut member);
                        }
                        turned_content(&member.content, member.rotation);
                        members.push(member);
                    }
                }
                _ => return Err(unsupported("invalid Word drawing group member")),
            }
        }
        Ok(())
    }

    fn group_member(
        &mut self,
        child: Record<'_>,
        map: Map,
        context: &mut GroupRead,
    ) -> Result<Option<Member>, String> {
        let head = header(child, &mut self.budget)?;
        if head.placement.script {
            self.omitted = true;
            return Ok(None);
        }
        if head.placement.hidden {
            return Ok(None);
        }
        let frame = map
            .rect(head.child_anchor.ok_or_else(|| {
                unsupported("Word drawing group member lacks its child anchor")
            })?)?;
        let extent = [frame[2].round() as i64, frame[3].round() as i64];
        let flip = [head.flags & 0x40 != 0, head.flags & 0x80 != 0];
        // A picture header belongs to the same acquired group scope as a shape.
        context.nested_solver |= head.nested_solver;
        let content = if head.kind == 75 {
            // A passive picture frame member (MS-ODRAW 2.2.40 fChild only).
            if head.flags & 0x13d != 0 || head.flags & 0x2 == 0 {
                return Err(unsupported(
                    "Word grouped picture has unsupported shape flags",
                ));
            }
            let Some(image_index) = head.picture.pib else {
                if head.flags & 0x10 == 0 {
                    // A picture frame without a picture: Word draws nothing.
                    crate::rejection::skipped("Word picture shape without a picture");
                } else {
                    self.omitted = true;
                }
                return Ok(None);
            };
            let Some(extension) = self.load_image(image_index)? else {
                self.omitted = true;
                return Ok(None);
            };
            if extent.iter().any(|value| *value <= 0) {
                return Err(unsupported("invalid Word grouped picture extent"));
            }
            let crop = head.picture.crop;
            if crop[0] + crop[1] >= 100000 || crop[2] + crop[3] >= 100000 {
                return Err(unsupported("empty Word grouped picture crop"));
            }
            Content::Picture {
                image_index,
                extension,
                crop,
            }
        } else {
            let facts = shape::Facts::read(
                head.kind,
                head.flags,
                true,
                head.record,
                extent,
                &mut self.budget,
            )?;
            self.check_line_connector(
                context.part,
                head.kind,
                head.flags,
                head.spid,
                head.nested_solver,
            )?;
            context.line_connector |= head.kind == 20 && head.flags & 0x100 != 0;
            if !self.load_fill_picture(&facts)? {
                self.omitted = true;
                return Ok(None);
            }
            Content::Shape(Box::new(facts))
        };
        if matches!(&content, Content::Shape(shape) if shape.relative_size != [None; 2]) {
            return Err(unsupported(
                "relative sizes of Word drawing group members are not supported",
            ));
        }
        // The picture reader holds the angle in 1/60000 degree.
        let stored = match &content {
            Content::Shape(shape) => shape.rotation,
            _ => head.picture.rotation as f64 / 60_000.0,
        };
        let (frame, rotation) = oriented(frame, stored, flip);
        Ok(Some(Member {
            content,
            frame,
            rotation,
            flip,
            spid: head.spid,
        }))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn group_depth_ceiling_is_resource_policy() {
        let word = vec![0; 0x232];
        let mut store = Store::read(&word, &[], 0).unwrap();
        let mut context = GroupRead {
            part: Part::Main,
            nested_solver: false,
            line_connector: false,
            group_ids: vec![],
        };
        let map = Map::new([0, 0, 1, 1], [0.0, 0.0, 1.0, 1.0]).unwrap();
        assert!(store
            .group_members(&[], map, &[], MAX_DEPTH, &mut vec![], &mut context)
            .is_ok());
        assert!(store
            .group_members(&[], map, &[], MAX_DEPTH + 1, &mut vec![], &mut context)
            .unwrap_err()
            .starts_with("LEGACY_RESOURCE_LIMIT:"));
    }

    #[test]
    fn a_nested_group_turns_before_its_ancestors_scale_it() {
        let member = |frame: [f64; 4]| Member {
            content: Content::Picture {
                image_index: 0,
                extension: "png",
                crop: [0; 4],
            },
            frame,
            rotation: 10.0,
            flip: [false; 2],
            spid: 1,
        };
        // An outer group maps 100 x 100 units to 200 x 100; a nested group
        // of that whole area turns 30 degrees. A member centred at (75, 50)
        // in the outer units turns to (71.65, 62.5) there, which is
        // (143.3, 62.5) in the frame.
        let turn = Turn::new([0.0, 0.0, 200.0, 100.0], 30.0, [false; 2], [2.0, 1.0]).unwrap();
        let mut turned = member([140.0, 45.0, 20.0, 10.0]);
        turn.apply(&mut turned);
        let centre = [
            turned.frame[0] + turned.frame[2] / 2.0,
            turned.frame[1] + turned.frame[3] / 2.0,
        ];
        assert!((centre[0] - (100.0 + 50.0 * 30f64.to_radians().cos())).abs() < 1e-9);
        assert!((centre[1] - 62.5).abs() < 1e-9);
        assert_eq!(
            (turned.frame[2], turned.frame[3], turned.rotation),
            (20.0, 10.0, 40.0)
        );
        // A quarter turn with a horizontal flip: the offset (50, 0) flips to
        // (-25, 0) in the parent's units and turns down to (0, -25).
        let turn = Turn::new([0.0, 0.0, 200.0, 100.0], 90.0, [true, false], [2.0, 1.0]).unwrap();
        let mut turned = member([140.0, 45.0, 20.0, 10.0]);
        turn.apply(&mut turned);
        assert_eq!(turned.frame, [90.0, 20.0, 20.0, 10.0]);
        assert_eq!((turned.rotation, turned.flip), (80.0, [true, false]));
    }

    #[test]
    fn a_quarter_turned_nested_group_is_unrotated_in_its_parents_units() {
        fn record(kind: u16, options: u16, body: &[u8]) -> Vec<u8> {
            [
                options.to_le_bytes().as_slice(),
                &kind.to_le_bytes(),
                &(body.len() as u32).to_le_bytes(),
                body,
            ]
            .concat()
        }
        let rect = |values: [i32; 4]| values.map(i32::to_le_bytes).concat();
        let shape = |kind: u16, spid: u32, flags: u32, rest: &[Vec<u8>]| {
            let fsp = [spid.to_le_bytes(), flags.to_le_bytes()].concat();
            record(
                0xf004,
                15,
                &[record(0xf00a, (kind << 4) | 2, &fsp), rest.concat()].concat(),
            )
        };
        // A nested group over [0, 0, 100, 100] of its parent, turned 90
        // degrees, with a 10 x 10 member centred at (75, 50) of its own
        // 100 x 100 system.
        let rotation = [
            0x4u16.to_le_bytes().as_slice(),
            &(90u32 << 16).to_le_bytes(),
        ]
        .concat();
        let nested = record(
            0xf003,
            15,
            &[
                shape(
                    0,
                    2,
                    0x203,
                    &[
                        record(0xf009, 1, &rect([0, 0, 100, 100])),
                        record(0xf00b, (1 << 4) | 3, &rotation),
                        record(0xf00f, 0, &rect([0, 0, 100, 100])),
                    ],
                ),
                shape(1, 3, 0xa02, &[record(0xf00f, 0, &rect([70, 45, 80, 55]))]),
            ]
            .concat(),
        );
        let (nested, _) = crate::officeart::record_with_end(&nested, 0, &mut 100, "test").unwrap();
        let word = vec![0; 0x232];
        let mut store = Store::read(&word, &[], 0).unwrap();
        let mut context = GroupRead {
            part: Part::Main,
            nested_solver: false,
            line_connector: false,
            group_ids: vec![],
        };
        // The parent maps its 100 x 100 units to 200 x 100: the member is
        // 20 x 10 there, and its centre turns from (75, 50) to (50, 75) of
        // the parent's units before that scale, which is (100, 75).
        let parent = Map::new([0, 0, 100, 100], [0.0, 0.0, 200.0, 100.0]).unwrap();
        let mut members = Vec::new();
        store
            .group_members(&[nested], parent, &[], 0, &mut members, &mut context)
            .unwrap();
        let [member] = members.as_slice() else {
            panic!("one member")
        };
        assert_eq!(member.frame, [90.0, 70.0, 20.0, 10.0]);
        assert_eq!((member.rotation, member.flip), (90.0, [false; 2]));
    }

    #[test]
    fn maps_child_anchors_through_nested_coordinate_systems() {
        let outer = Map::new([0, 0, 1000, 500], [0.0, 0.0, 2000.0, 2000.0]).unwrap();
        assert_eq!(
            outer.rect([100, 50, 600, 250]).unwrap(),
            [200.0, 200.0, 1000.0, 800.0]
        );
        // A nested group occupies [500, 0, 1000, 500] and defines -10..10.
        let frame = outer.rect([500, 0, 1000, 500]).unwrap();
        let nested = Map::new([-10, -10, 10, 10], frame).unwrap();
        assert_eq!(
            nested.rect([0, 0, 10, 10]).unwrap(),
            [1500.0, 1000.0, 500.0, 1000.0]
        );
        // Zero-width lines keep their axis; inverted anchors and empty systems fail.
        assert_eq!(outer.rect([10, 10, 10, 60]).unwrap()[2], 0.0);
        assert!(outer.rect([10, 10, 5, 60]).is_err());
        assert!(Map::new([5, 0, 5, 10], frame).is_err());
    }

    #[test]
    fn group_properties_report_rotation_and_reject_geometry_and_paint() {
        let table = |properties: &[(u16, u32)], complex: &[u8]| {
            let mut body = Vec::new();
            for (key, value) in properties {
                body.extend(key.to_le_bytes());
                body.extend(value.to_le_bytes());
            }
            body.extend(complex);
            let fopt = [
                ((properties.len() as u16) << 4 | 3)
                    .to_le_bytes()
                    .as_slice(),
                &0xf00bu16.to_le_bytes(),
                &(body.len() as u32).to_le_bytes(),
                &body,
            ]
            .concat();
            [
                15u16.to_le_bytes().as_slice(),
                &0xf004u16.to_le_bytes(),
                &(fopt.len() as u32).to_le_bytes(),
                &fopt,
            ]
            .concat()
        };
        let check = |properties: &[(u16, u32)]| {
            let bytes = table(properties, &[]);
            let (record, _) =
                crate::officeart::record_with_end(&bytes, 0, &mut 100, "test").unwrap();
            group_properties(record, true, &mut 100).map(|(rotation, _, _)| rotation)
        };
        assert!(check(&[(0x4, 0), (0x3bf, 0x220000), (0x390, 1), (0x7c4, 0)]).is_ok());
        assert_eq!(check(&[(0x4, 0x5a_0000)]), Ok(90.0));
        assert_eq!(check(&[(0x4, 0xffd3_0000)]), Ok(-45.0));
        // pctHorizPos/pctVertPos: the value of no relative position.
        assert!(check(&[(0x7c2, 0xffff_d8ef), (0x7c3, 0xffff_d8ef)]).is_ok());
        for property in [(0x181, 0), (0x145, 0), (0x7c1, 5), (0x7c2, 5)] {
            assert!(check(&[property]).is_err(), "{property:x?}");
        }
        // fPseudoInline with its fUsefPseudoInline marks an anchored group
        // pseudo-inline; a nested group keeps rejecting it.
        let pseudo = |value: u32, top_level: bool| {
            let bytes = table(&[(0x53f, value)], &[]);
            let (record, _) =
                crate::officeart::record_with_end(&bytes, 0, &mut 100, "test").unwrap();
            group_properties(record, top_level, &mut 100).map(|(_, _, inline)| inline)
        };
        assert_eq!(pseudo(0x10001, true), Ok(true));
        assert_eq!(pseudo(0x10000, true), Ok(false));
        assert_eq!(pseudo(0x1, true), Ok(false));
        assert!(pseudo(0x10001, false).is_err());
        // An anchored group reports its authored wrap contour; a nested
        // group, which wraps no text, keeps rejecting it, as does a
        // contour without complex data.
        let contour = [3u16, 3, 8]
            .iter()
            .flat_map(|value| value.to_le_bytes())
            .chain([0u8; 24])
            .collect::<Vec<_>>();
        let bytes = table(&[(0xc383, contour.len() as u32)], &contour);
        let (record, _) = crate::officeart::record_with_end(&bytes, 0, &mut 100, "test").unwrap();
        assert_eq!(
            group_properties(record, true, &mut 100).unwrap().1,
            Some(&contour[..])
        );
        assert!(group_properties(record, false, &mut 100).is_err());
        assert!(check(&[(0x383, 0)]).is_err());
    }

    #[test]
    fn group_shape_flags_admit_flips_and_reject_structural_bits() {
        assert!(check_group_flags(0x201, false).is_ok());
        assert!(check_group_flags(0x203, true).is_ok());
        assert!(check_group_flags(0x203, false).is_err());
        assert!(check_group_flags(0x201, true).is_err());
        assert!(check_group_flags(0x200, false).is_err());
        assert!(check_group_flags(0x2c1, false).is_ok());
        for flag in [0x4, 0x8, 0x10, 0x20, 0x100, 0x400] {
            assert!(check_group_flags(0x201 | flag, false).is_err(), "{flag:#x}");
        }
    }
}
