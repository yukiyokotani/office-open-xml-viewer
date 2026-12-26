//! Floating drawing anchors of the main and header documents, MS-DOC 2.8.27
//! and 2.9.253.
use super::pictures::Options as PictureOptions;
use super::{u16_at, u32_at, unsupported};
use crate::officeart::{
    raster::{read_store_entry_as, Image, Raster},
    record_with_end, Record,
};
use std::collections::{BTreeMap, BTreeSet};

mod direct;
mod group;
mod shape;
pub(in crate::doc) mod textbox;
pub(in crate::doc) use direct::DirectRun;

/// The drawing part that owns a PlcfSpa, its OfficeArtDgContainer and its
/// textbox story (MS-DOC 2.8.27, 2.9.171; MS-ODRAW 2.2.13).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(in crate::doc) enum Part {
    Main,
    Header,
}

impl Part {
    /// FibRgFcLcb97 fcPlcSpaMom / fcPlcSpaHdr.
    fn anchor_table(self) -> usize {
        match self {
            Self::Main => 0x1da,
            Self::Header => 0x1e2,
        }
    }
    /// OfficeArtWordDrawing.dgglbl: 0 main document, 1 header document.
    fn label(self) -> u8 {
        match self {
            Self::Main => 0,
            Self::Header => 1,
        }
    }
}

/// The anchors and top-level shape containers of one drawing part.
#[derive(Default)]
struct Drawings<'a> {
    anchors: Vec<Anchor>,
    /// spid -> registered shape.
    shapes: BTreeMap<u32, ContainerShape<'a>>,
    container: Option<Record<'a>>,
    nested_solver: bool,
    line_rules: Option<BTreeMap<u32, [u32; 2]>>,
    acquired_ids: BTreeMap<u32, Option<u32>>,
    new_line_acquired: bool,
    ambiguous_ids: bool,
}

pub(super) struct Store<'a> {
    /// Indexed by `Part as usize`: main document, header document.
    parts: [Drawings<'a>; 2],
    entries: Vec<Record<'a>>,
    word: &'a [u8],
    table: &'a [u8],
    /// The CLX that maps textbox stories; empty when none was supplied.
    clx: &'a [u8],
    group_read: bool,
    header_container: Option<Record<'a>>,
    textboxes: [Option<textbox::Textboxes<'a>>; 2],
    images: BTreeMap<usize, Option<Image<'a>>>,
    /// Whether PNG BLIPs holding TIFF data are admitted (direct model only).
    pub raster: Raster,
    budget: usize,
    remaining_bytes: usize,
    occurrences: u32,
    selected_images: std::collections::BTreeSet<usize>,
    pub omitted: bool,
}

impl<'a> Store<'a> {
    /// Read the main document's drawing part. Header drawings are loaded only
    /// on request, so this subset never assigns them to the main story.
    #[cfg(test)]
    pub fn read(word: &'a [u8], table: &'a [u8], main_units: usize) -> Result<Self, String> {
        Self::read_stories(word, table, &[], main_units)
    }

    /// Like `read`, retaining the CLX from which the direct model can later
    /// decode textbox stories on request.
    pub fn read_stories(
        word: &'a [u8],
        table: &'a [u8],
        clx: &'a [u8],
        main_units: usize,
    ) -> Result<Self, String> {
        let anchors = anchors_in(word, table, Part::Main, main_units)?;
        let mut result = Self {
            parts: [
                Drawings {
                    anchors,
                    ..Drawings::default()
                },
                Drawings::default(),
            ],
            entries: Vec::new(),
            word,
            table,
            clx,
            group_read: false,
            header_container: None,
            textboxes: [None, None],
            images: BTreeMap::new(),
            raster: Raster::Advertised,
            budget: 1_000_000,
            remaining_bytes: 128 * 1024 * 1024,
            occurrences: 0,
            selected_images: std::collections::BTreeSet::new(),
            omitted: false,
        };
        if result.parts[0].anchors.is_empty() {
            return Ok(result);
        }
        result.read_group()?;
        Ok(result)
    }

    /// Load the header document's anchors (PlcSpaHdr, CPs relative to the
    /// header document) and its own drawing container (dgglbl 1).
    fn load_header(&mut self, header_units: usize) -> Result<(), String> {
        let anchors = anchors_in(self.word, self.table, Part::Header, header_units)?;
        if anchors.is_empty() {
            return Ok(());
        }
        self.parts[1].anchors = anchors;
        self.read_group()?;
        if let Some(container) = self.header_container {
            let referenced = referenced_ids(&self.parts[1].anchors);
            self.parts[1].shapes = container_shapes(
                container,
                &referenced,
                &mut self.budget,
                &mut self.parts[1].nested_solver,
            )?;
            self.parts[1].container = Some(container);
        } else if !self.omitted {
            return Err(unsupported("Word header anchors lack their drawing"));
        }
        Ok(())
    }

    /// Load everything the direct model resolves beyond main-story anchors:
    /// header drawings and both textbox stories (MS-DOC 2.3.6-2.3.7).
    pub(in crate::doc) fn load_direct_parts(&mut self) -> Result<(), String> {
        let header_units = u32_at(self.word, 0x54)? as usize; // FibRgLw97.ccpHdd
        self.load_header(header_units)?;
        for part in [Part::Main, Part::Header] {
            self.textboxes[part as usize] =
                textbox::Textboxes::read(self.word, self.table, self.clx, part)?;
        }
        Ok(())
    }

    pub(in crate::doc) fn textbox(&self, part: Part) -> Option<&textbox::Textboxes<'a>> {
        self.textboxes[part as usize].as_ref()
    }

    fn read_group(&mut self) -> Result<(), String> {
        if self.group_read {
            return Ok(());
        }
        self.group_read = true;
        // MS-DOC 2.9.171: the OfficeArt delay stream is WordDocument, NOT Data.
        let offset = u32_at(self.word, 0x22a)? as usize;
        let length = u32_at(self.word, 0x22e)? as usize;
        if length == 0 {
            self.omitted = true;
            return Ok(());
        }
        let bytes = self
            .table
            .get(offset..)
            .and_then(|b| b.get(..length))
            .ok_or_else(|| unsupported("Word drawing group out of bounds"))?;
        let (group, mut position) =
            record_with_end(bytes, 0, &mut self.budget, "Word drawing group")?;
        if group.kind != 0xf000 || group.version != 15 {
            return Err(unsupported("invalid Word drawing group"));
        }
        let mut store_seen = false;
        for child in records(group.payload, &mut self.budget)? {
            if child.kind != 0xf001 {
                continue;
            }
            if store_seen || child.version != 15 {
                return Err(unsupported("invalid Word floating image store"));
            }
            store_seen = true;
            self.entries = records(child.payload, &mut self.budget)?;
            if self.entries.len() != usize::from(child.instance) {
                // MS-ODRAW 2.2.20: the instance repeats the number of the
                // framed entries. LibreOffice can state fewer when both the
                // header and the main document have pictures.
                crate::rejection::ignored_value("Word floating image store count mismatch");
            }
        }
        let mut seen = [false; 2];
        while position < bytes.len() {
            let label = bytes[position];
            let (drawing, end) =
                record_with_end(bytes, position + 1, &mut self.budget, "Word drawing")?;
            position = end;
            if label > 1 || drawing.kind != 0xf002 || drawing.version != 15 {
                return Err(unsupported("invalid Word drawing container"));
            }
            if seen[usize::from(label)] {
                return Err(unsupported("duplicate Word drawing container"));
            }
            seen[usize::from(label)] = true;
            if label == Part::Main.label() {
                let referenced = referenced_ids(&self.parts[0].anchors);
                self.parts[0].shapes = container_shapes(
                    drawing,
                    &referenced,
                    &mut self.budget,
                    &mut self.parts[0].nested_solver,
                )?;
                self.parts[0].container = Some(drawing);
            } else {
                // Never leak header drawings into the body; they are
                // resolved only against header anchors.
                self.header_container = Some(drawing);
            }
        }
        Ok(())
    }

    /// Associate IDs encountered during ordinary group acquisition with their
    /// owning anchor. No discovery traversal is added. Historical-only parts
    /// retain their permissive treatment of unused identity collisions; once
    /// the new line class uses solver targets, its whole acquired part must
    /// have unambiguous identities, including top-level anchor IDs.
    fn bind_group_ids(
        &mut self,
        part: Part,
        owner: u32,
        ids: impl Iterator<Item = u32>,
        new_line: bool,
    ) -> Result<(), String> {
        let drawing = &mut self.parts[part as usize];
        let mut local_ids = BTreeSet::new();
        for id in ids {
            let binding = drawing.acquired_ids.entry(id).or_insert(Some(owner));
            if !local_ids.insert(id)
                || *binding != Some(owner)
                || (id != owner
                    && drawing
                        .shapes
                        .get(&id)
                        .is_some_and(|shape| shape.0.is_some()))
            {
                *binding = None;
                drawing.ambiguous_ids = true;
            }
            drawing.ambiguous_ids |= id == 0;
        }
        drawing.new_line_acquired |= new_line;
        if drawing.new_line_acquired && drawing.ambiguous_ids {
            return Err(unsupported("ambiguous Word line connector shape ownership"));
        }
        Ok(())
    }

    /// Retain the authored static line; do not reconstruct endpoint routing.
    /// MS-ODRAW 2.2.36 permits consumers to ignore connector rules and ignores
    /// cptiA/B when spidA/B is zero. Our narrower policy admits new msosptLine
    /// connectors only when no endpoint binding is discarded. Established
    /// connector presets keep their existing contract. Parse the solver once,
    /// lazily, so scenes without an acquired new line retain their old budget
    /// and treatment of unregistered shapes. Solvers found in the patriarch or
    /// acquired line/group headers are rejected outside their Dg solver scope;
    /// this does not recursively validate unacquired shape contents.
    fn check_line_connector(
        &mut self,
        part: Part,
        kind: u16,
        flags: u32,
        spid: u32,
        nested_solver: bool,
    ) -> Result<(), String> {
        if kind != 20 || flags & 0x100 == 0 {
            return Ok(());
        }
        let drawing = &mut self.parts[part as usize];
        if drawing
            .acquired_ids
            .get(&spid)
            .is_some_and(|owner| owner.is_none())
        {
            return Err(unsupported("ambiguous Word line connector shape ownership"));
        }
        if spid == 0 || nested_solver || drawing.nested_solver {
            return Err(unsupported(
                "invalid Word line connector ownership or solver scope",
            ));
        }
        if drawing.line_rules.is_none() {
            let container = drawing
                .container
                .ok_or_else(|| unsupported("line connector lacks its drawing"))?;
            let mut rules = BTreeMap::new();
            let mut ids = BTreeSet::new();
            // MS-ODRAW 2.2.13 provides solvers1/solvers2; 2.2.18 declares
            // recInstance as the contained file-block count, not a zero instance.
            let mut solver_count = 0;
            for solver in records(container.payload, &mut self.budget)? {
                if solver.kind != 0xf005 {
                    continue;
                }
                solver_count += 1;
                if solver_count > 2 || solver.version != 15 {
                    return Err(unsupported("invalid Word line connector solver"));
                }
                let children = records(solver.payload, &mut self.budget)?;
                if usize::from(solver.instance) != children.len() {
                    return Err(unsupported("Word line connector solver count mismatch"));
                }
                for rule in children {
                    if rule.kind != 0xf012
                        || rule.version != 1
                        || rule.instance != 0
                        || rule.payload.len() != 24
                    {
                        return Err(unsupported("unsupported Word line connector solver rule"));
                    }
                    let id = u32_at(rule.payload, 0)?;
                    let target = u32_at(rule.payload, 12)?;
                    if target == 0
                        || !ids.insert(id)
                        || rules
                            .insert(target, [u32_at(rule.payload, 4)?, u32_at(rule.payload, 8)?])
                            .is_some()
                    {
                        return Err(unsupported(
                            "duplicate line connector rule or invalid target",
                        ));
                    }
                }
            }
            drawing.line_rules = Some(rules);
        }
        if drawing
            .line_rules
            .as_ref()
            .and_then(|rules| rules.get(&spid))
            .is_some_and(|endpoints| *endpoints != [0, 0])
        {
            return Err(unsupported("line connector has bound endpoints"));
        }
        Ok(())
    }

    fn resolve(&mut self, part: Part, cp: usize) -> Result<Option<ResolvedDrawing>, String> {
        let drawings = &self.parts[part as usize];
        let Ok(index) = drawings.anchors.binary_search_by_key(&cp, |a| a.cp) else {
            self.omitted = true;
            return Ok(None);
        };
        let anchor = drawings.anchors[index].clone();
        let anchor = &anchor;
        let Some(&(anchor_index, order, shape)) = drawings.shapes.get(&anchor.shape_id) else {
            self.omitted = true;
            return Ok(None);
        };
        if anchor_index.is_some_and(|anchor_index| anchor_index != index) {
            // The lid of the Spa names its shape (MS-DOC 2.9.253). The index
            // in the client anchor restates that; LibreOffice writes 0 for
            // every shape.
            crate::rejection::ignored_value("Word shape/anchor index mismatch");
        }
        if shape.kind == 0xf003 {
            // A top-level OfficeArt group, resolved in `group`.
            return self.resolve_group(part, anchor, order, shape);
        }
        let mut picture = PictureOptions::default();
        let mut contour_vertices = None;
        let mut placement = Placement::default();
        let mut flags = None;
        let mut kind = None;
        let mut nested_solver = false;
        for property in records(shape.payload, &mut self.budget)? {
            match property.kind {
                0xf00a => {
                    if flags.is_some() || property.version != 2 || property.payload.len() != 8 {
                        return Err(unsupported("invalid Word floating shape properties"));
                    }
                    flags = Some(u32_at(property.payload, 4)?);
                    kind = Some(property.instance);
                }
                0xf00b | 0xf122 => {
                    picture.apply_indexed(property, &mut self.budget)?;
                    if let Some(range) = picture.last_wrap_vertices.take() {
                        contour_vertices = range.map(|range| &property.payload[range]);
                    }
                    placement.apply(property, &mut self.budget)?;
                }
                0xf005 => nested_solver = true,
                _ => {}
            }
        }
        let flags = flags.unwrap_or(0);
        if placement.hidden && !placement.script {
            // MS-ODRAW 2.3.4.44 fHidden: the shape is prevented from
            // displaying, so the direct model projects nothing for it. Word's
            // PDF of a corpus document with hidden header lines agrees.
            return Ok(None);
        }
        let [left, top, right, bottom] = anchor.rect.map(i64::from);
        let extent = [(right - left) * 635, (bottom - top) * 635];
        let flip = [flags & 0x40 != 0, flags & 0x80 != 0];
        if kind != Some(75) {
            // Non-picture drawing shapes: every property is classified by
            // `shape`; unsupported sub-cases are rejected with their reason.
            if placement.hidden || placement.script {
                self.omitted = true;
                return Ok(None);
            }
            let kind = kind.ok_or_else(|| unsupported("Word drawing shape lacks its type"))?;
            let mut facts =
                shape::Facts::read(kind, flags, false, shape, extent, &mut self.budget)?;
            self.check_line_connector(part, kind, flags, anchor.shape_id, nested_solver)?;
            if kind == 20 && flags & 0x100 != 0 {
                self.bind_group_ids(
                    part,
                    anchor.shape_id,
                    std::iter::once(anchor.shape_id),
                    true,
                )?;
            }
            // The SPA rectangle is the shape's anchor (see `oriented`). The
            // shape is read again at its unrotated extent when the two
            // differ, as its adjust values depend on the extent.
            let (frame, rotation) = oriented(
                [0.0, 0.0, extent[0] as f64, extent[1] as f64],
                facts.rotation,
                flip,
            );
            let turned = [frame[2].round() as i64, frame[3].round() as i64];
            if turned != extent {
                facts = shape::Facts::read(kind, flags, false, shape, turned, &mut self.budget)?;
            }
            let extent = turned;
            let offset = [frame[0].round() as i64, frame[1].round() as i64];
            // A whole number of turns is +0.0, as before.
            let rotation = rotation + 0.0;
            if !self.load_fill_picture(&facts)? {
                self.omitted = true;
                return Ok(None);
            }
            if facts.pseudo_inline {
                let align = pseudo_inline_alignment(anchor, &placement, facts.rotation)?;
                let mut drawing = self.finish(
                    anchor,
                    &placement,
                    order,
                    extent,
                    flags,
                    align,
                    Content::Shape(Box::new(facts)),
                )?;
                // The inline shape keeps its unrotated extent and its turn.
                turned_content(&drawing.content, rotation);
                drawing.rotation = rotation;
                drawing.inline = true;
                return Ok(Some(drawing));
            }
            let align = direct_alignment(anchor, &placement);
            let content = Content::Shape(Box::new(facts));
            turned_content(&content, rotation);
            let mut drawing =
                self.finish(anchor, &placement, order, extent, flags, align, content)?;
            drawing.x_emu += offset[0];
            drawing.y_emu += offset[1];
            drawing.rotation = rotation;
            return Ok(Some(drawing));
        }
        // As for a pseudo-inline shape. LibreOffice writes every inline
        // picture of a document so; one away from its character floats.
        let in_line = picture
            .pseudo_inline
            .then(|| {
                let rotation = picture.rotation as f64 / 60_000.0;
                pseudo_inline_alignment(anchor, &placement, rotation).ok()
            })
            .flatten();
        let inline = in_line.is_some();
        let align = in_line.unwrap_or_else(|| direct_alignment(anchor, &placement));
        // An authored tight/through contour is projected as the drawing's
        // wrap polygon. The implicit full-envelope contour stands for an
        // absent one and for one this reader does not decode.
        let wrap_polygon = if matches!(anchor.wrapping, 4 | 5) && picture.authored_wrap_contour {
            ContourOptions {
                vertices: contour_vertices,
                space: picture.geo,
            }
            .polygon(&mut self.budget)?
        } else {
            None
        };
        if matches!(anchor.wrapping, 4 | 5)
            && picture.authored_wrap_contour
            && wrap_polygon.is_none()
        {
            crate::rejection::approximated("Word picture wrap contour is not decoded", ());
        }
        if kind != Some(75)
            // MS-ODRAW 2.2.40 identifies fOleShape (0x10) as shape
            // metadata, not permission to execute or inspect an OLE payload.
            // Its indexed passive BLIP still passes the ordinary validation
            // and resource budgets below. Retain every other structural gate.
            || flags & 0x10f != 0
            || placement.hidden
            || placement.script
        {
            self.omitted = true;
            return Ok(None);
        }
        let Some(image_index) = picture.pib else {
            if flags & 0x10 == 0 {
                // A picture frame without a picture: Word draws nothing
                // (Word control: an icon file Word could not store).
                crate::rejection::skipped("Word picture shape without a picture");
            } else {
                // An OLE object without its presentation picture.
                self.omitted = true;
            }
            return Ok(None);
        };
        let Some(extension) = self.load_image(image_index)? else {
            self.omitted = true;
            return Ok(None);
        };
        if extent.iter().any(|v| *v <= 0) {
            return Err(unsupported("invalid Word floating picture extent"));
        }
        if picture.crop[0] + picture.crop[1] >= 100000
            || picture.crop[2] + picture.crop[3] >= 100000
        {
            return Err(unsupported("empty Word floating picture crop"));
        }
        let content = Content::Picture {
            image_index,
            extension,
            crop: picture.crop,
        };
        // The picture reader holds the angle in 1/60000 degree.
        let (frame, rotation) = oriented(
            [0.0, 0.0, extent[0] as f64, extent[1] as f64],
            picture.rotation as f64 / 60_000.0,
            flip,
        );
        let extent = [frame[2].round() as i64, frame[3].round() as i64];
        let mut drawing = self.finish(anchor, &placement, order, extent, flags, align, content)?;
        drawing.inline = inline;
        drawing.wrap_polygon = wrap_polygon;
        drawing.x_emu += frame[0].round() as i64;
        drawing.y_emu += frame[1].round() as i64;
        // A whole number of turns is +0.0, as before.
        drawing.rotation = rotation + 0.0;
        Ok(Some(drawing))
    }

    /// Load a shape's picture, pattern or texture fill BLIP; `false` when it is not a supported
    /// passive image, which the caller reports as omitted content.
    fn load_fill_picture(&mut self, facts: &shape::Facts) -> Result<bool, String> {
        match facts
            .fill_picture
            .map(|(index, _)| index)
            .or(facts.fill_tile.as_ref().map(|tile| tile.blip))
        {
            Some(index) => Ok(self.load_image(index)?.is_some()),
            None => Ok(true),
        }
    }

    /// Decode an indexed delayed BLIP once (MS-DOC 2.9.171) under the store's
    /// media budget. `None` means the entry is not a supported passive image.
    fn load_image(&mut self, image_index: usize) -> Result<Option<&'static str>, String> {
        if !self.images.contains_key(&image_index) {
            let entry = *self
                .entries
                .get(image_index)
                .ok_or_else(|| unsupported("Word floating image index out of bounds"))?;
            let image = read_store_entry_as(
                entry,
                Some(self.word),
                &mut self.budget,
                self.remaining_bytes,
                self.raster,
            )?;
            if let Some(image) = &image {
                self.remaining_bytes = self
                    .remaining_bytes
                    .checked_sub(image.bytes.len())
                    .ok_or_else(|| {
                        crate::rejection::resource("Word floating media budget exceeded")
                    })?;
            }
            self.images.insert(image_index, image);
        }
        Ok(self.images[&image_index]
            .as_ref()
            .map(|image| image.extension))
    }

    #[allow(clippy::too_many_arguments)]
    fn finish(
        &mut self,
        anchor: &Anchor,
        placement: &Placement,
        order: u32,
        extent: [i64; 2],
        flags: u32,
        align: Alignment,
        content: Content,
    ) -> Result<ResolvedDrawing, String> {
        let [left, top, _, _] = anchor.rect.map(i64::from);
        i32::try_from(left * 635)
            .and_then(|_| i32::try_from(top * 635))
            .map_err(|_| unsupported("Word floating position exceeds DrawingML range"))?;
        if self.occurrences >= 100_000 {
            return Err(crate::rejection::resource(
                "Word floating occurrence budget exceeded",
            ));
        }
        self.occurrences += 1;
        Ok(ResolvedDrawing {
            content,
            inline: false,
            shape_id: anchor.shape_id,
            extent,
            flip: [flags & 0x40 != 0, flags & 0x80 != 0],
            rotation: 0.0,
            x_emu: left * 635,
            y_emu: top * 635,
            horizontal: align.frames[0],
            vertical: align.frames[1],
            align: align.values,
            wrapping: anchor.wrapping,
            side: anchor.side,
            behind: anchor.behind,
            locked: anchor.locked,
            distances: placement.distances,
            in_cell: placement.in_cell,
            overlap: placement.overlap,
            z_order: placement.z_order.unwrap_or(order),
            occurrence: self.occurrences,
            wrap_polygon: None,
        })
    }
}

enum Content {
    Picture {
        image_index: usize,
        extension: &'static str,
        crop: [i64; 4],
    },
    Shape(Box<shape::Facts>),
    /// Members of an OfficeArt group in source (paint) order.
    Group(Vec<group::Member>),
}

struct ResolvedDrawing {
    content: Content,
    /// Projected in paragraph flow instead of anchored (pseudo-inline).
    inline: bool,
    shape_id: u32,
    extent: [i64; 2],
    flip: [bool; 2],
    /// Clockwise rotation of a single drawing about its centre, in degrees;
    /// `extent` and the position are those of its unrotated frame.
    rotation: f64,
    x_emu: i64,
    y_emu: i64,
    horizontal: &'static str,
    vertical: &'static str,
    /// Horizontal/vertical `wp:align` values replacing the offsets when set.
    align: [Option<&'static str>; 2],
    wrapping: u8,
    side: &'static str,
    behind: bool,
    locked: bool,
    distances: [u32; 4],
    in_cell: bool,
    overlap: bool,
    z_order: u32,
    occurrence: u32,
    /// The authored tight/through contour of a picture (MS-ODRAW 2.3.4.7),
    /// in its shape coordinate space; `None` keeps the implicit envelope.
    wrap_polygon: Option<WrapPolygon>,
}

/// MS-ODRAW 2.3.4.8: the POINTs of pWrapPolygonVertices_complex, in the
/// shape coordinate space of geoLeft/geoTop/geoRight/geoBottom (2.3.6.1-4).
#[derive(Clone)]
struct WrapPolygon {
    space: [i32; 4],
    points: Vec<[i32; 2]>,
}

/// Contour facts read from a picture's options (pictures::Options).
struct ContourOptions<'a> {
    /// The pWrapPolygonVertices_complex array, when one is present.
    vertices: Option<&'a [u8]>,
    /// geoLeft, geoTop, geoRight and geoBottom, as authored.
    space: [Option<i32>; 4],
}

/// Wrap polygon vertex budget, the same library resource limit the DOCX
/// parser applies to wp:wrapPolygon (MAX_WRAP_POLYGON_POINTS): the wrap
/// compiler's work grows with the square of the vertex count. A longer
/// contour wraps around its own bounding rectangle, as there.
const MAX_WRAP_POLYGON_POINTS: usize = 256;

impl ContourOptions<'_> {
    /// The authored contour, or `None` for one this reader does not decode,
    /// whose picture then wraps around its bounding rectangle: MS-ODRAW
    /// 2.2.51's compact 0xFFF0 POINTs, as in custom geometry, are not
    /// guessed, and an array whose size disagrees with its header (including
    /// the header-exclusive size some writers store) is not reinterpreted.
    /// An empty or inverted coordinate space has no contour.
    /// Decoding charges one unit of the OfficeArt work budget per vertex.
    fn polygon(&self, budget: &mut usize) -> Result<Option<WrapPolygon>, String> {
        let Some(header) = self.vertices.and_then(|bytes| bytes.get(..6)) else {
            return Ok(None);
        };
        let bytes = self.vertices.unwrap_or_default();
        let count = usize::from(u16::from_le_bytes([header[0], header[1]]));
        let allocated = usize::from(u16::from_le_bytes([header[2], header[3]]));
        let size = u16::from_le_bytes([header[4], header[5]]);
        if size != 8 || allocated < count || bytes.len() != 6 + count * 8 {
            return Ok(None);
        }
        let [left, top, right, bottom] = [
            self.space[0].unwrap_or(0),
            self.space[1].unwrap_or(0),
            self.space[2].unwrap_or(21600),
            self.space[3].unwrap_or(21600),
        ];
        // A contour needs three vertices to enclose anything.
        if right <= left || bottom <= top || count < 3 {
            return Ok(None);
        }
        // A header shared by several sections decodes once per projection.
        *budget = budget
            .checked_sub(count)
            .ok_or_else(|| crate::rejection::resource("Word wrap polygon budget exceeded"))?;
        let vertices = bytes[6..].as_chunks::<8>().0.iter().map(|point| {
            [
                i32::from_le_bytes(point[..4].try_into().expect("four bytes")),
                i32::from_le_bytes(point[4..].try_into().expect("four bytes")),
            ]
        });
        let points = if count > MAX_WRAP_POLYGON_POINTS {
            let (mut low, mut high) = ([i32::MAX; 2], [i32::MIN; 2]);
            for point in vertices {
                for axis in 0..2 {
                    low[axis] = low[axis].min(point[axis]);
                    high[axis] = high[axis].max(point[axis]);
                }
            }
            vec![
                [low[0], low[1]],
                [low[0], high[1]],
                [high[0], high[1]],
                [high[0], low[1]],
            ]
        } else {
            vertices.collect()
        };
        Ok(Some(WrapPolygon {
            space: [left, top, right, bottom],
            points,
        }))
    }
}

/// The unrotated frame and the DrawingML rotation (degrees, clockwise, in
/// [0, 360)) of an OfficeArt shape from its stored anchor, stored rotation
/// (MS-ODRAW 2.3.18.5) and flips (2.2.40).
///
/// MS-ODRAW defines only the angle. Two further rules are Office behaviour,
/// established for the shared OfficeArt layer by a PowerPoint control (see
/// `ppt::drawing::direct_transform`: one polygon at 24 angles with all four
/// flip combinations, 120 transforms):
/// - an anchor whose angle, normalised to [0, 360), lies in [45, 135) or
///   [225, 315) holds the rotated bounds: width and height are exchanged
///   about the same centre;
/// - the stored angle is negated when exactly one flip is set, DrawingML
///   applying the flip before the rotation.
///
/// Word evidence: unflipped group members at seven angles on both sides of
/// the interval boundaries (see `group`). A turned top-level shape or
/// picture, whose anchor is the MS-DOC SPA rectangle, and a turned shape with
/// a flip have no Word control and follow the same rule.
pub(super) fn oriented(frame: [f64; 4], stored: f64, flip: [bool; 2]) -> ([f64; 4], f64) {
    let turn = stored.rem_euclid(360.0);
    let [x, y, width, height] = frame;
    let frame = if (45.0..135.0).contains(&turn) || (225.0..315.0).contains(&turn) {
        [
            x + (width - height) / 2.0,
            y + (height - width) / 2.0,
            height,
            width,
        ]
    } else {
        frame
    };
    // A whole number of turns keeps the value it had before flips were
    // read here (the sign of its zero included).
    let rotation = if flip[0] != flip[1] && turn != 0.0 {
        (-stored).rem_euclid(360.0)
    } else {
        turn
    };
    (frame, rotation)
}

/// How far the bounds of a turned drawing reach beyond its anchor rectangle
/// of `size` on each side of both axes; negative where they stay inside.
fn turned_margins(size: [f64; 2], rotation: f64) -> [f64; 2] {
    let (frame, _) = oriented([0.0, 0.0, size[0], size[1]], rotation, [false; 2]);
    let (sin, cos) = rotation.to_radians().sin_cos();
    let [width, height] = [frame[2], frame[3]];
    let bounds = [
        width * cos.abs() + height * sin.abs(),
        width * sin.abs() + height * cos.abs(),
    ];
    [0, 1].map(|axis| (bounds[axis] - size[axis]) / 2.0)
}

/// Content the DOCX shape model turns with its shape although no Word
/// control shows that Word does: shape text, and a picture, pattern or
/// texture fill that fUseShapeAnchor 0 keeps upright (MS-ODRAW 2.3.7.43).
fn turned_content(content: &Content, rotation: f64) {
    let Content::Shape(shape) = content else {
        return;
    };
    if rotation == 0.0 {
        return;
    }
    if shape.text.is_some() {
        crate::rejection::approximated("rotated Word drawing text is not supported", ());
    }
    if shape.fill_picture.is_some_and(|(_, rotates)| !rotates)
        || shape.fill_tile.as_ref().is_some_and(|tile| !tile.rotates)
    {
        crate::rejection::approximated(
            "upright picture fills in rotated Word shapes are not supported",
            (),
        );
    }
}

fn records<'a>(bytes: &'a [u8], budget: &mut usize) -> Result<Vec<Record<'a>>, String> {
    let mut position = 0;
    let mut result = Vec::new();
    while position < bytes.len() {
        let (record, end) = record_with_end(bytes, position, budget, "Word OfficeArt")?;
        position = end;
        result.push(record);
    }
    Ok(result)
}

/// A registered shape: its OfficeArtClientAnchor index, if it has one
/// ([MS-ODRAW] 2.2.14 makes the record optional), document order among
/// top-level shapes and groups, and the shape container.
type ContainerShape<'a> = (Option<usize>, u32, Record<'a>);

/// The shape identifiers a part's Spas name (MS-DOC 2.9.253 lid).
fn referenced_ids(anchors: &[Anchor]) -> std::collections::BTreeSet<u32> {
    anchors.iter().map(|anchor| anchor.shape_id).collect()
}

/// The anchored shapes and groups of one OfficeArtDgContainer's patriarch.
/// Groups are kept whole: their members use the group coordinate space.
fn container_shapes<'a>(
    drawing: Record<'a>,
    referenced: &std::collections::BTreeSet<u32>,
    budget: &mut usize,
    nested_solver: &mut bool,
) -> Result<BTreeMap<u32, ContainerShape<'a>>, String> {
    let mut shapes: BTreeMap<u32, ContainerShape<'a>> = BTreeMap::new();
    // Document order among anchored shapes, as before anchorless shapes were
    // registered: a shape without a client anchor takes the order of the
    // anchored shape before it, so an existing drawing's fallback z-order is
    // unchanged.
    let mut anchored = 0u32;
    for child in records(drawing.payload, budget)? {
        if child.kind != 0xf003 {
            continue;
        }
        if child.version != 15 {
            return Err(unsupported("invalid Word shape group"));
        }
        for shape in records(child.payload, budget)? {
            if shape.kind == 0xf005 {
                *nested_solver = true;
            }
            // A nested OfficeArtSpgrContainer is an anchored group: its first
            // OfficeArtSpContainer carries the group's FSP and client anchor
            // (MS-ODRAW 2.2.16). It is registered as a whole and resolved
            // only by the direct model.
            let (entry, header) = match shape.kind {
                0xf004 => (shape, shape),
                0xf003 if shape.version == 15 => {
                    // A malformed group stays unregistered: its anchor is
                    // then reported as omitted content, as before.
                    match records(shape.payload, budget)?.into_iter().next() {
                        Some(first) if first.kind == 0xf004 => (shape, first),
                        _ => continue,
                    }
                }
                _ => continue,
            };
            if header.version != 15 {
                return Err(unsupported("invalid Word floating shape container"));
            }
            let shape = entry;
            let mut id = None;
            let mut anchor_index = None;
            let mut patriarch = false;
            for property in records(header.payload, budget)? {
                match property.kind {
                    0xf00a if property.payload.len() == 8 => {
                        id = Some(u32_at(property.payload, 0)?);
                        // MS-ODRAW 2.2.40 fPatriarch: the drawing's root group,
                        // which no FSPA anchors.
                        patriarch = u32_at(property.payload, 4)? & 0x4 != 0;
                    }
                    0xf010 if property.payload.len() == 4 => {
                        anchor_index = usize::try_from(u32_at(property.payload, 0)? as i32).ok();
                    }
                    _ => {}
                }
            }
            // The Spa's lid binds an anchor to its shape (MS-DOC 2.9.253);
            // the optional client anchor only restates the binding.
            // A shape without one is registered only when a Spa names it, so
            // unreferenced shapes never count toward the shape limit.
            if let Some(id) =
                id.filter(|id| anchor_index.is_some() || (!patriarch && referenced.contains(id)))
            {
                // The limit counts anchored shapes, as before; anchorless
                // entries are bounded by the part's Spas.
                if anchor_index.is_some() && anchored >= 100_000 {
                    return Err(crate::rejection::resource(
                        "Word floating shape budget exceeded",
                    ));
                }
                match (anchor_index, shapes.get(&id)) {
                    // An anchored shape keeps main's duplicate rejection and
                    // displaces an anchorless shape with its identifier.
                    (Some(_), Some((Some(_), _, _))) => {
                        return Err(unsupported("duplicate Word floating shape identifier"));
                    }
                    (Some(_), _) => {
                        anchored += 1;
                        shapes.insert(id, (anchor_index, anchored, shape));
                    }
                    (None, Some(_)) => {}
                    (None, None) => {
                        shapes.insert(id, (None, anchored, shape));
                    }
                }
            }
        }
    }
    Ok(shapes)
}

struct Placement {
    horizontal: u32,
    vertical: u32,
    relative_horizontal: Option<u32>,
    relative_vertical: Option<u32>,
    distances: [u32; 4],
    in_cell: bool,
    overlap: bool,
    hidden: bool,
    script: bool,
    z_order: Option<u32>,
}
impl Default for Placement {
    fn default() -> Self {
        Self {
            horizontal: 0,
            vertical: 0,
            relative_horizontal: None,
            relative_vertical: None,
            distances: [114300, 0, 114300, 0],
            in_cell: true,
            overlap: true,
            hidden: false,
            script: false,
            z_order: None,
        }
    }
}
impl Placement {
    fn apply(&mut self, property: Record<'_>, budget: &mut usize) -> Result<(), String> {
        let count = usize::from(property.instance);
        *budget = budget
            .checked_sub(count)
            .ok_or_else(|| crate::rejection::resource("Word placement property budget exceeded"))?;
        let entries = property
            .payload
            .get(..count * 6)
            .ok_or_else(|| unsupported("truncated Word placement properties"))?;
        for p in entries.as_chunks::<6>().0 {
            let key = u16_at(p, 0)?;
            let value = u32_at(p, 2)?;
            match key {
                0x384..=0x387 => {
                    // Signed distances (2.3.4.9-2.3.4.12). Word wraps at the
                    // edges of a shape whose left and right ones are
                    // negative; above and below, zero is the default too.
                    let value = if value > i32::MAX as u32 { 0 } else { value };
                    self.distances[usize::from(key - 0x384)] = value;
                }
                0x38f => self.horizontal = value,
                0x390 => self.relative_horizontal = Some(value),
                0x391 => self.vertical = value,
                0x392 => self.relative_vertical = Some(value),
                0x3aa if value != 0 => self.z_order = Some(value),
                0x3bf => {
                    for (bit, target) in [
                        (15, &mut self.in_cell),
                        (9, &mut self.overlap),
                        (1, &mut self.hidden),
                        (7, &mut self.script),
                    ] {
                        if value & (1 << (bit + 16)) != 0 {
                            *target = value & (1 << bit) != 0;
                        }
                    }
                }
                _ => {}
            }
        }
        Ok(())
    }
}

/// The alignment of a pseudo-inline drawing, the drawing of a SHAPE field:
/// an absolutely positioned shape or group at the anchor character's origin
/// (posrelh/posrelv 3, character and line, with a zero SPA offset). Word's
/// own DOCX of the corpus documents writes each pseudo-inline shape as an
/// ordinary `wp:inline` WPS shape of the SPA size in the field's place, and
/// Word's PDFs draw pseudo-inline groups at that place too. LibreOffice
/// puts the bounds of a turned picture at the origin, which offsets its
/// anchor rectangle; Word keeps such a picture in its line. Any other offset,
/// an alignment or wrapping other than none has no such evidence.
fn pseudo_inline_alignment(
    anchor: &Anchor,
    placement: &Placement,
    rotation: f64,
) -> Result<Alignment, String> {
    let [left, top, right, bottom] = anchor.rect.map(f64::from);
    let margins = turned_margins([right - left, bottom - top], rotation);
    // The offsets are whole twips.
    let bounds_at_origin = (left - margins[0]).abs() < 1.0 && (top - margins[1]).abs() < 1.0;
    if placement.relative_horizontal != Some(3)
        || placement.relative_vertical != Some(3)
        || placement.horizontal != 0
        || placement.vertical != 0
        || (left != 0.0 || top != 0.0) && !bounds_at_origin
        || anchor.wrapping != 3
    {
        return Err(unsupported(
            "Word pseudo-inline drawing is not at its character origin",
        ));
    }
    Ok(Alignment {
        values: [None; 2],
        frames: [anchor.horizontal, anchor.vertical],
    })
}

/// MS-ODRAW posh/posv alignment (2.3.4.19/21) with its container.
pub(super) struct Alignment {
    /// Horizontal and vertical `wp:align` values replacing the SPA offsets.
    values: [Option<&'static str>; 2],
    /// The reference frame of each axis: the container of the alignment, or
    /// the SPA origin of an absolute position.
    frames: [&'static str; 2],
}

/// Resolve MS-ODRAW posh/posv alignment (2.3.4.19/21) for the direct model.
///
/// Both an alignment and an absolute distance (msophAbs, 2.3.4.19) refer to
/// the page element posrelh/posrelv names (2.3.4.20/22). Word writes them as
/// 0 margin, 1 page, 2 text, 3 character/line, one less than the published
/// enumeration (1-4); an absent value, or one outside the enumeration, is for
/// an alignment the documented msoprhText / msoprvText default
/// (column/paragraph), and for a distance the MS-DOC SPA origin (2.9.253
/// bx/by: margin, page, column/paragraph). An alignment outside its
/// enumeration leaves the absolute position.
///
/// Evidence: every shape with the property in the local private corpus has
/// bx = posrelh and by = posrelv under that numbering, or 2 for the character
/// and the line, which bx and by cannot name. LibreOffice writes bx = by = 2
/// for every shape and measures from the element of the property. A Word control with a
/// centred shape, posrelh 3 and a column SPA origin (bx cannot name a
/// character) is printed by Word centred on its anchor character, so the
/// property, not the SPA origin, names the container. The remaining
/// combinations (inside/outside, alignment within a paragraph or line) have
/// no Word control and are passed on as the DrawingML `wp:align` /
/// `relativeFrom` pair of the same names (ECMA-376 20.4.3.1-20.4.3.5).
fn direct_alignment(anchor: &Anchor, placement: &Placement) -> Alignment {
    let mut frames = [anchor.horizontal, anchor.vertical];
    let horizontal = match placement.horizontal {
        0 => None,
        1 => Some("left"),
        2 => Some("center"),
        3 => Some("right"),
        4 => Some("inside"),
        5 => Some("outside"),
        _ => crate::rejection::spec_default(
            "Word drawing uses page-parity or invalid horizontal alignment",
            None,
        ),
    };
    if horizontal.is_some() || matches!(placement.relative_horizontal, Some(0..=3)) {
        frames[0] = match placement.relative_horizontal.unwrap_or(2) {
            0 => "margin",
            1 => "page",
            2 => "column",
            3 => "character",
            _ => crate::rejection::spec_default(
                "Word aligned drawing disagrees with its horizontal SPA origin",
                "column",
            ),
        };
    }
    let vertical = match placement.vertical {
        0 => None,
        1 => Some("top"),
        2 => Some("center"),
        3 => Some("bottom"),
        4 => Some("inside"),
        5 => Some("outside"),
        _ => crate::rejection::spec_default(
            "Word drawing uses page-parity or invalid vertical alignment",
            None,
        ),
    };
    if vertical.is_some() || matches!(placement.relative_vertical, Some(0..=3)) {
        frames[1] = match placement.relative_vertical.unwrap_or(2) {
            0 => "margin",
            1 => "page",
            2 => "paragraph",
            3 => "line",
            _ => crate::rejection::spec_default(
                "Word aligned drawing disagrees with its vertical SPA origin",
                "paragraph",
            ),
        };
    }
    Alignment {
        values: [horizontal, vertical],
        frames,
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Anchor {
    pub cp: usize,
    pub shape_id: u32,
    pub rect: [i32; 4],
    pub horizontal: &'static str,
    pub vertical: &'static str,
    pub wrapping: u8,
    pub side: &'static str,
    pub behind: bool,
    pub locked: bool,
}

#[cfg(test)]
pub(super) fn anchors(word: &[u8], table: &[u8], main_units: usize) -> Result<Vec<Anchor>, String> {
    anchors_in(word, table, Part::Main, main_units)
}

fn anchors_in(
    word: &[u8],
    table: &[u8],
    part: Part,
    main_units: usize,
) -> Result<Vec<Anchor>, String> {
    // FibRgFcLcb97 fields 40/41: main and header shape PLCs. Each part's
    // anchors address only its own story; they are never reassigned.
    let fib = part.anchor_table();
    if word.len() < fib + 8 {
        return Ok(Vec::new());
    }
    let size = u32_at(word, fib + 4)? as usize;
    if size == 0 {
        return Ok(Vec::new());
    }
    if size < 4 || !(size - 4).is_multiple_of(30) {
        return Err(unsupported("invalid Word floating-anchor PLC size"));
    }
    let count = (size - 4) / 30;
    if count > 100_000 {
        return Err(crate::rejection::resource(
            "Word floating-anchor budget exceeded",
        ));
    }
    let offset = u32_at(word, fib)? as usize;
    let bytes = table
        .get(offset..)
        .and_then(|b| b.get(..size))
        .ok_or_else(|| unsupported("Word floating-anchor PLC out of bounds"))?;
    let mut result = Vec::with_capacity(count);
    let mut ids = std::collections::BTreeSet::new();
    for i in 0..count {
        let cp = u32_at(bytes, i * 4)? as usize;
        let next = u32_at(bytes, (i + 1) * 4)? as usize;
        if cp > main_units || cp >= next {
            return Err(unsupported("invalid Word floating-anchor CP order"));
        }
        let record = &bytes[(count + 1) * 4 + i * 26..][..26];
        let shape_id = u32_at(record, 0)?;
        if !ids.insert(shape_id) {
            return Err(unsupported(
                "duplicate Word floating-anchor shape identifier",
            ));
        }
        let flags = u16_at(record, 20)?;
        let horizontal = match (flags >> 1) & 3 {
            0 => "margin",
            1 => "page",
            2 => "column",
            _ => return Err(unsupported("invalid Word floating horizontal origin")),
        };
        let vertical = match (flags >> 3) & 3 {
            0 => "margin",
            1 => "page",
            2 => "paragraph",
            _ => return Err(unsupported("invalid Word floating vertical origin")),
        };
        let wrapping = match ((flags >> 5) & 15) as u8 {
            // MS-DOC 2.9.82 wr 0 wraps text around the object without naming
            // a contour; its nearest DrawingML wrap is square (wr 2).
            0 => crate::rejection::approximated("Word drawing uses an unsupported wrap contour", 2),
            wrapping @ 1..=5 => wrapping,
            _ => return Err(unsupported("invalid Word floating wrap mode")),
        };
        let side = if matches!(wrapping, 1 | 3) {
            "bothSides"
        } else {
            match (flags >> 9) & 15 {
                0 => "bothSides",
                1 => "left",
                2 => "right",
                3 => "largest",
                _ => return Err(unsupported("invalid Word floating wrap side")),
            }
        };
        result.push(Anchor {
            cp,
            shape_id,
            rect: [
                u32_at(record, 4)? as i32,
                u32_at(record, 8)? as i32,
                u32_at(record, 12)? as i32,
                u32_at(record, 16)? as i32,
            ],
            horizontal,
            vertical,
            wrapping,
            side,
            behind: wrapping == 3 && flags & 0x4000 != 0,
            locked: flags & 0x8000 != 0,
        });
    }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn record(kind: u16, options: u16, body: &[u8]) -> Vec<u8> {
        [
            options.to_le_bytes().as_slice(),
            &kind.to_le_bytes(),
            &(body.len() as u32).to_le_bytes(),
            body,
        ]
        .concat()
    }
    #[test]
    fn shapes_register_without_their_optional_client_anchor() {
        let shape = |id: u32, flags: u32, anchor: Option<u32>| {
            let mut body = record(0xf00a, 2, &[id.to_le_bytes(), flags.to_le_bytes()].concat());
            if let Some(anchor) = anchor {
                body.extend(record(0xf010, 0, &anchor.to_le_bytes()));
            }
            record(0xf004, 15, &body)
        };
        let drawing = record(
            0xf002,
            15,
            &record(
                0xf003,
                15,
                &[
                    // The patriarch (fGroup | fPatriarch) is no anchored shape.
                    shape(1024, 0x5, None),
                    shape(1025, 0xa00, Some(0)),
                    shape(1026, 0xa00, None),
                    // An invalid client anchor (-1) is read as none.
                    shape(1027, 0xa00, Some(u32::MAX)),
                ]
                .concat(),
            ),
        );
        let (drawing, _) = record_with_end(&drawing, 0, &mut 1000, "test").unwrap();
        let shapes =
            container_shapes(drawing, &[1025, 1026, 1027].into(), &mut 1000, &mut false).unwrap();
        let registered: Vec<_> = shapes
            .iter()
            .map(|(id, (anchor, order, _))| (*id, *anchor, *order))
            .collect();
        // Anchorless shapes take the order of the anchored shape before
        // them, leaving the anchored shapes' document order as before.
        assert_eq!(
            registered,
            [(1025, Some(0), 1), (1026, None, 1), (1027, None, 1)]
        );
        // A shape without a client anchor that no Spa names stays out of
        // the registry and the shape limit.
        let shapes = container_shapes(drawing, &[1025].into(), &mut 1000, &mut false).unwrap();
        assert_eq!(shapes.keys().copied().collect::<Vec<_>>(), [1025]);
        // An anchorless shape never makes an identifier a duplicate: the
        // anchored shape with it is registered as before.
        let drawing = record(
            0xf002,
            15,
            &record(
                0xf003,
                15,
                &[
                    shape(1026, 0xa00, None),
                    shape(1026, 0xa00, Some(0)),
                    shape(1026, 0xa00, None),
                ]
                .concat(),
            ),
        );
        let (drawing, _) = record_with_end(&drawing, 0, &mut 1000, "test").unwrap();
        let shapes =
            container_shapes(drawing, &[1025, 1026, 1027].into(), &mut 1000, &mut false).unwrap();
        assert_eq!(shapes[&1026].0, Some(0));
        assert_eq!(shapes[&1026].1, 1);
    }

    #[test]
    fn line_connectors_require_unbound_unique_solver_rules() {
        fn drawing(
            kind: u16,
            endpoints: [u32; 2],
            duplicate: bool,
            nested: bool,
            ignored_shape: bool,
        ) -> Vec<u8> {
            let line = record(
                0xf004,
                15,
                &[
                    record(
                        0xf00a,
                        (kind << 4) | 2,
                        &[7u32.to_le_bytes(), 0xb00u32.to_le_bytes()].concat(),
                    ),
                    record(0xf010, 0, &0u32.to_le_bytes()),
                ]
                .concat(),
            );
            // Unavailable endpoint shapes have ignored site indexes
            // (MS-ODRAW 2.2.36); a sentinel is not required.
            let rule = record(
                0xf012,
                1,
                &[
                    3u32.to_le_bytes(),
                    endpoints[0].to_le_bytes(),
                    endpoints[1].to_le_bytes(),
                    7u32.to_le_bytes(),
                    4u32.to_le_bytes(),
                    9u32.to_le_bytes(),
                ]
                .concat(),
            );
            let mut other = rule.clone();
            other[8..12].copy_from_slice(&4u32.to_le_bytes()); // ruid
            other[12..20].fill(0); // unavailable endpoints
            other[20..24].copy_from_slice(&8u32.to_le_bytes()); // spidC
                                                                // MS-ODRAW 2.2.18 recInstance counts file blocks, not zero.
            let solver = record(
                0xf005,
                (2 << 4) | 15,
                &[rule.clone(), if duplicate { rule } else { other }].concat(),
            );
            let other_shape = record(
                0xf004,
                15,
                &record(
                    0xf00a,
                    (32 << 4) | 2,
                    &[8u32.to_le_bytes(), 0xb00u32.to_le_bytes()].concat(),
                ),
            );
            let ignored = if ignored_shape {
                record(0xf004, 15, &record(0xf00a, (1 << 4) | 2, &[0; 4]))
            } else {
                Vec::new()
            };
            record(
                0xf002,
                15,
                &[
                    record(
                        0xf003,
                        15,
                        &[
                            line,
                            other_shape,
                            ignored,
                            if nested { solver.clone() } else { Vec::new() },
                        ]
                        .concat(),
                    ),
                    if nested { Vec::new() } else { solver },
                ]
                .concat(),
            )
        }
        fn resolve(bytes: Vec<u8>) -> Result<ResolvedDrawing, String> {
            let (mut word, mut table) = input((1 << 1) | (2 << 3) | (3 << 5));
            table[8..12].copy_from_slice(&7u32.to_le_bytes());
            // A horizontal authored line: a zero height must remain valid.
            table[24..28].copy_from_slice(&200i32.to_le_bytes());
            let art = [record(0xf000, 15, &[]), vec![0], bytes].concat();
            word[0x22a..0x22e].copy_from_slice(&(table.len() as u32).to_le_bytes());
            word[0x22e..0x232].copy_from_slice(&(art.len() as u32).to_le_bytes());
            table.extend(art);
            Store::read(&word, &table, 20)?
                .resolve(Part::Main, 12)?
                .ok_or_else(|| "line was omitted".into())
        }
        fn add_empty_solvers(bytes: Vec<u8>, count: usize) -> Vec<u8> {
            let (drawing, _) = record_with_end(&bytes, 0, &mut 1000, "test").unwrap();
            let mut payload = drawing.payload.to_vec();
            for _ in 0..count {
                payload.extend(record(0xf005, 15, &[]));
            }
            record(0xf002, 15, &payload)
        }
        let line = resolve(drawing(20, [0, 0], false, false, false)).unwrap();
        assert_eq!(line.extent, [254000, 0]);
        let Content::Shape(facts) = line.content else {
            panic!("line shape was not retained")
        };
        assert_eq!(facts.preset, Some("line"));
        assert!(facts.fill.is_none());
        assert!(facts.line.is_some());
        let mut wrong_count = drawing(20, [0, 0], false, false, false);
        let position = wrong_count
            .windows(8)
            .position(|header| header == [0x2f, 0, 0x05, 0xf0, 64, 0, 0, 0])
            .unwrap();
        wrong_count[position..position + 2].copy_from_slice(&15u16.to_le_bytes());
        assert!(resolve(wrong_count)
            .err()
            .unwrap()
            .contains("solver count mismatch"));
        // DgContainer provides solvers1 and solvers2 (MS-ODRAW 2.2.13).
        assert!(resolve(add_empty_solvers(
            drawing(20, [0, 0], false, false, false),
            1
        ))
        .is_ok());
        assert!(resolve(add_empty_solvers(
            drawing(20, [0, 0], false, false, false),
            2
        ))
        .err()
        .unwrap()
        .contains("invalid Word line connector solver"));

        assert!(resolve(drawing(20, [8, 0], false, false, false))
            .err()
            .unwrap()
            .contains("line connector has bound endpoints"));
        assert!(resolve(drawing(20, [0, 0], true, false, false))
            .err()
            .unwrap()
            .contains("duplicate line connector rule"));
        assert!(resolve(drawing(20, [0, 0], false, true, false))
            .err()
            .unwrap()
            .contains("solver scope"));
        // Established kind32 never invokes the new line solver policy or
        // reparses formerly ignored malformed, unanchored FSP contents.
        assert!(resolve(drawing(32, [8, 0], true, true, true)).is_ok());

        // Distinct anchored groups must not acquire the same child identity:
        // otherwise a cached solver target could describe two different lines.
        fn group(id: u32, anchor_index: u32) -> Vec<u8> {
            let head = record(
                0xf004,
                15,
                &[
                    record(
                        0xf00a,
                        2,
                        &[id.to_le_bytes(), 0x201u32.to_le_bytes()].concat(),
                    ),
                    record(
                        0xf009,
                        1,
                        &[0i32, 0, 100, 100]
                            .into_iter()
                            .flat_map(i32::to_le_bytes)
                            .collect::<Vec<_>>(),
                    ),
                    record(0xf010, 0, &anchor_index.to_le_bytes()),
                ]
                .concat(),
            );
            let line = record(
                0xf004,
                15,
                &[
                    record(
                        0xf00a,
                        (20 << 4) | 2,
                        &[7u32.to_le_bytes(), 0xb02u32.to_le_bytes()].concat(),
                    ),
                    record(
                        0xf00f,
                        0,
                        &[0i32, 0, 100, 0]
                            .into_iter()
                            .flat_map(i32::to_le_bytes)
                            .collect::<Vec<_>>(),
                    ),
                ]
                .concat(),
            );
            record(0xf003, 15, &[head, line].concat())
        }
        // Every acquired member contributes to a new line group's scope,
        // including a valid picture whose header is outside the Dg solver.
        fn mixed_picture_group(nested_solver: bool) -> Result<ResolvedDrawing, String> {
            let (mut word, mut table) = drawing_input(0xa00, 0);
            let start = u32_at(&word, 0x22a)? as usize;
            let (_, end) = record_with_end(&table[start..], 0, &mut 1000, "test")?;
            let dgg = table[start..start + end].to_vec();
            let picture = record(
                0xf004,
                15,
                &[
                    record(
                        0xf00a,
                        (75 << 4) | 2,
                        &[9u32.to_le_bytes(), 0xa02u32.to_le_bytes()].concat(),
                    ),
                    record(
                        0xf00b,
                        (1 << 4) | 3,
                        &[0x4104u16.to_le_bytes().as_slice(), &1u32.to_le_bytes()].concat(),
                    ),
                    record(
                        0xf00f,
                        0,
                        &[0i32, 0, 20, 20]
                            .into_iter()
                            .flat_map(i32::to_le_bytes)
                            .collect::<Vec<_>>(),
                    ),
                    if nested_solver {
                        record(
                            0xf005,
                            (1 << 4) | 15,
                            &record(
                                0xf012,
                                1,
                                &[77u32, 8, 0, 7, 0, 0]
                                    .into_iter()
                                    .flat_map(u32::to_le_bytes)
                                    .collect::<Vec<_>>(),
                            ),
                        )
                    } else {
                        Vec::new()
                    },
                ]
                .concat(),
            );
            let source_group = group(40, 0);
            let (source_group, _) = record_with_end(&source_group, 0, &mut 1000, "test")?;
            let mixed = record(0xf003, 15, &[source_group.payload, &picture].concat());
            let art = [
                dgg,
                vec![0],
                record(0xf002, 15, &record(0xf003, 15, &mixed)),
            ]
            .concat();
            table.truncate(start);
            table[8..12].copy_from_slice(&40u32.to_le_bytes());
            word[0x22e..0x232].copy_from_slice(&(art.len() as u32).to_le_bytes());
            table.extend(art);
            Store::read(&word, &table, 20)?
                .resolve(Part::Main, 12)?
                .ok_or_else(|| "mixed group was omitted".into())
        }
        let positive = mixed_picture_group(false).unwrap();
        let Content::Group(members) = positive.content else {
            panic!("mixed group was not retained")
        };
        assert_eq!(
            members.iter().map(|member| member.spid).collect::<Vec<_>>(),
            [7, 9]
        );
        assert!(
            matches!(&members[0].content, Content::Shape(facts) if facts.preset == Some("line"))
        );
        assert!(matches!(
            &members[1].content,
            Content::Picture { image_index: 0, .. }
        ));
        assert!(mixed_picture_group(true)
            .err()
            .expect("picture member solver scope must reject the complete group")
            .contains("solver scope"));

        let (mut word, one_anchor) = input((1 << 1) | (2 << 3) | (3 << 5));
        let mut a = one_anchor[8..].to_vec();
        a[..4].copy_from_slice(&40u32.to_le_bytes());
        let mut b = a.clone();
        b[..4].copy_from_slice(&41u32.to_le_bytes());
        let mut table = [
            12u32.to_le_bytes(),
            14u32.to_le_bytes(),
            30u32.to_le_bytes(),
        ]
        .concat();
        table.extend(a);
        table.extend(b);
        word[0x1de..0x1e2].copy_from_slice(&(table.len() as u32).to_le_bytes());
        let art = [
            record(0xf000, 15, &[]),
            vec![0],
            record(
                0xf002,
                15,
                &record(0xf003, 15, &[group(40, 0), group(41, 1)].concat()),
            ),
        ]
        .concat();
        word[0x22a..0x22e].copy_from_slice(&(table.len() as u32).to_le_bytes());
        word[0x22e..0x232].copy_from_slice(&(art.len() as u32).to_le_bytes());
        table.extend(art);
        let mut store = Store::read(&word, &table, 20).unwrap();
        assert!(store.resolve(Part::Main, 12).unwrap().is_some());
        assert!(store
            .resolve(Part::Main, 14)
            .err()
            .unwrap()
            .contains("ambiguous Word line connector shape ownership"));
    }

    fn drawing_input(shape_flags: u32, group_flags: u32) -> (Vec<u8>, Vec<u8>) {
        drawing_with_options(shape_flags, group_flags, &[])
    }
    fn drawing_with_options(
        shape_flags: u32,
        group_flags: u32,
        options: &[(u16, u32)],
    ) -> (Vec<u8>, Vec<u8>) {
        let mut png = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
        png.extend(2u32.to_be_bytes());
        png.extend(3u32.to_be_bytes());
        png.extend([8, 2, 0, 0, 0, 0, 0, 0, 0]);
        let blip = record(0xf01e, 0x6e0 << 4, &[vec![0; 17], png].concat());
        drawing_with_blip(shape_flags, group_flags, options, blip, 6)
    }
    fn drawing_with_blip(
        shape_flags: u32,
        group_flags: u32,
        options: &[(u16, u32)],
        blip: Vec<u8>,
        kind: u8,
    ) -> (Vec<u8>, Vec<u8>) {
        drawing_with_complex(shape_flags, group_flags, options, &[], blip, kind)
    }
    /// `complex` is the primary options' complex data, following the
    /// fixed entries in property order.
    fn drawing_with_complex(
        shape_flags: u32,
        group_flags: u32,
        options: &[(u16, u32)],
        complex: &[u8],
        blip: Vec<u8>,
        kind: u8,
    ) -> (Vec<u8>, Vec<u8>) {
        let (mut word, mut table) = input((1 << 1) | (1 << 3) | (2 << 5));
        word.resize(1024, 0);
        word.extend(&blip);
        let mut bse = vec![0; 36];
        bse[0] = kind;
        bse[1] = kind;
        bse[24] = 1;
        bse[20..24].copy_from_slice(&(blip.len() as u32).to_le_bytes());
        bse[28..32].copy_from_slice(&1024u32.to_le_bytes());
        let group = record(
            0xf000,
            15,
            &record(
                0xf001,
                31,
                &record(0xf007, (u16::from(kind) << 4) | 2, &bse),
            ),
        );
        let mut props = [
            0x4104u16.to_le_bytes().as_slice(),
            &1u32.to_le_bytes(),
            &0x3bfu16.to_le_bytes(),
            &group_flags.to_le_bytes(),
        ]
        .concat();
        for (key, value) in options {
            props.extend(key.to_le_bytes());
            props.extend(value.to_le_bytes());
        }
        props.extend(complex);
        let shape = record(
            0xf004,
            15,
            &[
                record(
                    0xf00a,
                    (75 << 4) | 2,
                    &[1027u32.to_le_bytes(), shape_flags.to_le_bytes()].concat(),
                ),
                record(0xf00b, (((2 + options.len()) as u16) << 4) | 3, &props),
                record(0xf010, 0, &0u32.to_le_bytes()),
            ]
            .concat(),
        );
        let art = [
            group,
            vec![0],
            record(0xf002, 15, &record(0xf003, 15, &shape)),
        ]
        .concat();
        word[0x22a..0x22e].copy_from_slice(&(table.len() as u32).to_le_bytes());
        word[0x22e..0x232].copy_from_slice(&(art.len() as u32).to_le_bytes());
        table.extend(art);
        (word, table)
    }

    /// The direct picture at CP 12, or None when nothing is projected.
    fn picture(store: &mut Store<'_>) -> Result<Option<direct::DirectFloatingPicture>, String> {
        store.direct_picture(12, &mut usize::MAX.clone())
    }

    fn resources(store: Store<'_>) -> Vec<super::super::pictures::DirectPictureResource> {
        let mut resources = Vec::new();
        store
            .append_direct_resources(&mut resources, &mut usize::MAX.clone())
            .unwrap();
        resources
    }

    #[test]
    fn delayed_metafiles_keep_owned_bytes_cached_across_floating_occurrences() {
        for (source, blip, mime) in [
            {
                let (s, b) = crate::officeart::emf_test_blip();
                (s, b, "image/emf")
            },
            {
                let (s, b) = crate::officeart::wmf_test_blip();
                (s, b, "image/wmf")
            },
        ] {
            let (word, table) = drawing_with_blip(0xa00, 0, &[], blip, 2);
            let mut store = Store::read(&word, &table, 20).unwrap();
            store.remaining_bytes = source.len();
            let first = picture(&mut store).unwrap().unwrap();
            assert_eq!(store.remaining_bytes, 0);
            // Shape records are still parsed per occurrence; image bytes are not.
            let second = picture(&mut store).unwrap().unwrap();
            assert_eq!(first.image.image_path, second.image.image_path);
            assert_eq!(first.image.mime_type, mime);
            let resources = resources(store);
            assert_eq!(resources.len(), 1);
            assert_eq!(resources[0].bytes, source);
        }
    }
    #[test]
    fn post_eof_wmf_retains_the_floating_picture_and_bounded_source() {
        let (mut source, _) = crate::officeart::wmf_test_blip();
        source.extend_from_slice(&[0, 0]);
        let words = (source.len() / 2) as u32;
        source[6..10].copy_from_slice(&words.to_le_bytes());
        let mut payload = vec![0; 50];
        payload[16..20].copy_from_slice(&(source.len() as u32).to_le_bytes());
        payload[44..48].copy_from_slice(&(source.len() as u32).to_le_bytes());
        payload[48] = 0xfe;
        payload[49] = 0xfe;
        payload.extend_from_slice(&source);
        let blip = record(0xf01b, 0x2160, &payload);
        for flags in [0xa00, 0xa10] {
            let (word, table) = drawing_with_blip(flags, 0, &[], blip.clone(), 2);
            let mut store = Store::read(&word, &table, 20).unwrap();
            // Shared WMF admission validates records through META_EOF and
            // retains the bounded original BLIP payload, including its tail.
            let projected = picture(&mut store).unwrap().unwrap();
            assert_eq!(projected.image.mime_type, "image/wmf");
            assert!(!store.omitted);
            let retained = resources(store);
            assert_eq!(retained.len(), 1);
            assert_eq!(retained[0].bytes, source);
        }
    }
    #[test]
    fn ole_shape_without_pib_is_omitted_without_residue() {
        let (word, mut table) = drawing_input(0xa10, 0);
        let key = 0x4104u16.to_le_bytes();
        let offset = table
            .windows(key.len())
            .position(|bytes| bytes == key)
            .expect("fixture contains pib property");
        table[offset..offset + 2].copy_from_slice(&0x4105u16.to_le_bytes());
        let mut store = Store::read(&word, &table, 20).unwrap();
        assert!(picture(&mut store).unwrap().is_none());
        assert!(store.omitted);
        assert!(resources(store).is_empty());
    }
    #[test]
    fn restated_shape_and_picture_numbers_do_not_reject_a_drawing() {
        let (word, table) = drawing_input(0xa00, 0);
        let expected = {
            let mut store = Store::read(&word, &table, 20).unwrap();
            picture(&mut store).unwrap().unwrap().image.width_pt
        };
        let patched = |header: &[u8], at: usize, value: &[u8]| {
            let mut table = table.clone();
            let offset = table
                .windows(header.len())
                .position(|bytes| bytes == header)
                .unwrap();
            table[offset + at..offset + at + value.len()].copy_from_slice(value);
            table
        };
        for table in [
            // OfficeArtClientAnchor naming another anchor.
            patched(&[0, 0, 0x10, 0xf0, 4, 0, 0, 0], 8, &7u32.to_le_bytes()),
            // OfficeArtBStoreContainer counting other pictures than it has.
            patched(&[31, 0, 1, 0xf0], 0, &47u16.to_le_bytes()),
        ] {
            let mut store = Store::read(&word, &table, 20).unwrap();
            let picture = picture(&mut store).unwrap().unwrap();
            assert_eq!(picture.image.width_pt, expected);
        }
    }
    #[test]
    fn delayed_pictures_use_word_stream_and_share_resources_across_occurrences() {
        let (word, table) = drawing_input(0xa00, 0);
        let mut store = Store::read(&word, &table, 20).unwrap();
        let first = picture(&mut store).unwrap().unwrap();
        let second = picture(&mut store).unwrap().unwrap();
        assert!(first.image.anchor);
        assert_eq!(first.image.anchor_x_pt, -5.0);
        assert_eq!((first.image.width_pt, first.image.height_pt), (20.0, 15.0));
        assert_ne!(first.occurrence_id, second.occurrence_id);
        assert_eq!(first.image.image_path, second.image.image_path);
        let resources = resources(store);
        assert_eq!(resources.len(), 1);
        assert!(resources[0].bytes.starts_with(b"\x89PNG"));
        let mut truncated = Store::read(&word[..1024], &table, 20).unwrap();
        assert!(picture(&mut truncated).is_err());
    }
    #[test]
    fn direct_model_projects_nothing_for_hidden_drawings() {
        // fHidden (use bit 17, value bit 1) prevents display; the BLIP is
        // never dereferenced. Script anchors remain an omission.
        let (word, table) = drawing_input(0xa00, 0x0002_0002);
        let mut store = Store::read(&word[..1024], &table, 20).unwrap();
        assert!(store
            .direct_picture(12, &mut usize::MAX.clone())
            .unwrap()
            .is_none());
        assert!(!store.omitted && store.images.is_empty());
        let (word, table) = drawing_input(0xa00, 0x0082_0082);
        let mut store = Store::read(&word[..1024], &table, 20).unwrap();
        assert!(store
            .direct_picture(12, &mut usize::MAX.clone())
            .unwrap()
            .is_none());
        assert!(store.omitted);
    }

    #[test]
    fn direct_alignment_is_placed_in_the_container_the_properties_name() {
        // The fixture's SPA origin is page/page.
        let aligned = |options: &[(u16, u32)]| {
            let (word, table) = drawing_with_options(0xa00, 0, options);
            let mut store = Store::read(&word, &table, 20).unwrap();
            let picture = store.direct_picture(12, &mut usize::MAX.clone());
            (picture, store.omitted)
        };
        for (posh, align) in [(1, "left"), (2, "center"), (3, "right")] {
            let (picture, omitted) = aligned(&[(0x38f, posh), (0x390, 1)]);
            let image = picture.unwrap().unwrap().image;
            assert!(!omitted);
            assert_eq!(image.anchor_x_align.as_deref(), Some(align));
            assert_eq!(image.anchor_x_relative_from.as_deref(), Some("page"));
            let facts = image.anchor_acquisition.unwrap();
            assert!(matches!(
                facts.horizontal.choice,
                docx_model::AnchorAxisChoiceWire::Align { ref value } if value == align
            ));
        }
        for (posv, align) in [(1, "top"), (2, "center"), (3, "bottom")] {
            let (picture, _) = aligned(&[(0x391, posv), (0x392, 1)]);
            let image = picture.unwrap().unwrap().image;
            assert_eq!(image.anchor_y_align.as_deref(), Some(align));
            assert_eq!(image.anchor_x_align, None);
        }
        // posrelh/posrelv name the container, also where the page/page SPA
        // origin differs: a Word control centres a shape with posrelh 3 on
        // its anchor character. An absent value is the text default.
        type Axes = (Option<&'static str>, &'static str);
        type Case = (&'static [(u16, u32)], Axes, Axes);
        let cases: [Case; 9] = [
            // An absolute distance refers to the same container.
            (
                &[(0x38f, 0), (0x390, 0), (0x392, 2)],
                (None, "margin"),
                (None, "paragraph"),
            ),
            (
                &[(0x38f, 2), (0x390, 0)],
                (Some("center"), "margin"),
                (None, "page"),
            ),
            (&[(0x38f, 2)], (Some("center"), "column"), (None, "page")),
            (
                &[(0x38f, 2), (0x390, 3)],
                (Some("center"), "character"),
                (None, "page"),
            ),
            (
                &[(0x38f, 4), (0x390, 1)],
                (Some("inside"), "page"),
                (None, "page"),
            ),
            (
                &[(0x391, 1), (0x392, 0)],
                (None, "page"),
                (Some("top"), "margin"),
            ),
            (
                &[(0x391, 5), (0x392, 1)],
                (None, "page"),
                (Some("outside"), "page"),
            ),
            (&[(0x391, 2)], (None, "page"), (Some("center"), "paragraph")),
            (
                &[(0x391, 3), (0x392, 3)],
                (None, "page"),
                (Some("bottom"), "line"),
            ),
        ];
        for (options, horizontal, vertical) in cases {
            let (picture, omitted) = aligned(options);
            let image = picture.unwrap().unwrap().image;
            assert!(!omitted, "{options:x?}");
            assert_eq!(
                (
                    image.anchor_x_align.as_deref(),
                    image.anchor_x_relative_from.as_deref()
                ),
                (horizontal.0, Some(horizontal.1)),
                "{options:x?}"
            );
            assert_eq!(
                (
                    image.anchor_y_align.as_deref(),
                    image.anchor_y_relative_from.as_deref()
                ),
                (vertical.0, Some(vertical.1)),
                "{options:x?}"
            );
        }
        assert!(crate::rejection::take_best_effort().is_empty());
        // An alignment outside the enumeration leaves the SPA position; a
        // container outside it is the text default.
        type Invalid = (&'static [(u16, u32)], [Axes; 2]);
        let invalid: [Invalid; 4] = [
            (&[(0x38f, 6)], [(None, "page"), (None, "page")]),
            (&[(0x391, 6)], [(None, "page"), (None, "page")]),
            (
                &[(0x38f, 1), (0x390, 4)],
                [(Some("left"), "column"), (None, "page")],
            ),
            (
                &[(0x391, 1), (0x392, 4)],
                [(None, "page"), (Some("top"), "paragraph")],
            ),
        ];
        for (options, [horizontal, vertical]) in invalid {
            let image = aligned(options).0.unwrap().unwrap().image;
            assert_eq!(
                (
                    image.anchor_x_align.as_deref(),
                    image.anchor_x_relative_from.as_deref()
                ),
                (horizontal.0, Some(horizontal.1)),
                "{options:x?}"
            );
            assert_eq!(
                (
                    image.anchor_y_align.as_deref(),
                    image.anchor_y_relative_from.as_deref()
                ),
                (vertical.0, Some(vertical.1)),
                "{options:x?}"
            );
            assert_eq!(
                crate::rejection::take_best_effort().len(),
                1,
                "{options:x?}"
            );
        }
    }

    #[test]
    fn direct_floating_passes_validated_metafiles_with_docx_media_types() {
        for ((source, blip), mime) in [
            (crate::officeart::emf_test_blip(), "image/emf"),
            (crate::officeart::wmf_test_blip(), "image/wmf"),
        ] {
            let (word, table) = drawing_with_blip(0xa00, 0, &[], blip, 2);
            let mut store = Store::read(&word, &table, 20).unwrap();
            let mut budget = usize::MAX;
            let picture = store.direct_picture(12, &mut budget).unwrap().unwrap();
            assert_eq!(picture.image.mime_type, mime);
            let mut resources = Vec::new();
            store
                .append_referenced_direct_resources(
                    &mut resources,
                    &[picture.image.image_path.as_str()],
                    &mut budget,
                )
                .unwrap();
            assert_eq!(resources[0].mime_type, mime);
            assert_eq!(resources[0].bytes, source);
        }
    }

    #[test]
    fn direct_floating_deduplicates_resources_and_admits_before_reserving() {
        let (word, table) = drawing_with_options(
            0xac0,
            0x8200_0000,
            &[
                (0x384, 12_700),
                (0x385, 25_400),
                (0x386, 38_100),
                (0x387, 50_800),
            ],
        );
        // A negative distance is none.
        for (key, side) in [(0x384, 0), (0x385, 1), (0x386, 2), (0x387, 3)] {
            let (word, table) = drawing_with_options(0xac0, 0, &[(key, -90_560i32 as u32)]);
            let mut store = Store::read(&word, &table, 20).unwrap();
            let run = store
                .direct_picture(12, &mut usize::MAX.clone())
                .unwrap()
                .unwrap()
                .image;
            let distances = [run.dist_left, run.dist_top, run.dist_right, run.dist_bottom];
            assert_eq!(distances[side], 0.0, "{key:#x}");
        }
        let mut store = Store::read(&word, &table, 20).unwrap();
        let mut budget = usize::MAX;
        let first = store.direct_picture(12, &mut budget).unwrap().unwrap();
        let second = store.direct_picture(12, &mut budget).unwrap().unwrap();
        assert_eq!(first.image.image_path, second.image.image_path);
        assert_ne!(first.occurrence_id, second.occurrence_id);
        assert_eq!(first.image.wrap_mode.as_deref(), Some("square"));
        assert_eq!(
            first
                .image
                .anchor_acquisition
                .as_ref()
                .unwrap()
                .wrap
                .authored_kinds,
            ["wrapSquare"]
        );
        let acquisition = first.image.anchor_acquisition.as_ref().unwrap();
        let expected_payload = std::mem::size_of::<docx_model::ImageRun>()
            + first.image.image_path.capacity()
            + first.image.mime_type.capacity()
            + first.image.wrap_mode.as_ref().unwrap().capacity()
            + first.image.wrap_side.as_ref().unwrap().capacity()
            + first
                .image
                .anchor_x_relative_from
                .as_ref()
                .unwrap()
                .capacity()
            + first
                .image
                .anchor_y_relative_from
                .as_ref()
                .unwrap()
                .capacity()
            + first.occurrence_id.capacity()
            + acquisition.occurrence_id.capacity()
            + acquisition
                .horizontal
                .relative_from
                .as_ref()
                .unwrap()
                .capacity()
            + acquisition
                .vertical
                .relative_from
                .as_ref()
                .unwrap()
                .capacity()
            + acquisition.wrap.side.as_ref().unwrap().capacity()
            + acquisition.wrap.authored_kinds.capacity() * std::mem::size_of::<String>()
            + acquisition.wrap.authored_kinds[0].capacity();
        let mut exact_store = Store::read(&word, &table, 20).unwrap();
        let mut short = expected_payload - 1;
        assert_eq!(
            exact_store.direct_picture(12, &mut short).unwrap_err(),
            "OUTPUT_TOO_LARGE"
        );

        let mut resources = Vec::new();
        let mut none = 0;
        assert_eq!(
            store
                .append_direct_resources(&mut resources, &mut none)
                .unwrap_err(),
            "OUTPUT_TOO_LARGE"
        );
        assert_eq!(resources.capacity(), 0);

        let mut store = Store::read(&word, &table, 20).unwrap();
        let mut budget = usize::MAX;
        store.direct_picture(12, &mut budget).unwrap().unwrap();
        store.direct_picture(12, &mut budget).unwrap().unwrap();
        let mut resources = Vec::new();
        store
            .append_direct_resources(&mut resources, &mut budget)
            .unwrap();
        assert_eq!(resources.len(), 1);
        assert!(resources[0].bytes.starts_with(b"\x89PNG"));

        for horizontal in 0u16..=2 {
            for vertical in 0u16..=2 {
                for wrapping in 0u16..=5 {
                    crate::rejection::take_best_effort();
                    let (word, mut table) = drawing_input(0xa00, 0);
                    let flags = (horizontal << 1) | (vertical << 3) | (wrapping << 5);
                    table[28..30].copy_from_slice(&flags.to_le_bytes());
                    let mut store = Store::read(&word, &table, 20).unwrap();
                    let mut budget = usize::MAX;
                    let image = store
                        .direct_picture(12, &mut budget)
                        .unwrap()
                        .unwrap()
                        .image;
                    assert_eq!(
                        image.anchor_x_relative_from.as_deref(),
                        Some(["margin", "page", "column"][horizontal as usize])
                    );
                    assert_eq!(
                        image.anchor_y_relative_from.as_deref(),
                        Some(["margin", "page", "paragraph"][vertical as usize])
                    );
                    assert_eq!(image.anchor_x_from_margin, horizontal != 1);
                    assert_eq!(image.anchor_y_from_para, vertical == 2);
                    // wr 0 (around) is projected as square; tight and
                    // through carry the full-envelope contour.
                    assert_eq!(
                        image.wrap_mode.as_deref(),
                        Some(
                            [
                                "square",
                                "topAndBottom",
                                "square",
                                "none",
                                "tight",
                                "through"
                            ][wrapping as usize]
                        )
                    );
                    assert_eq!(
                        crate::rejection::take_best_effort(),
                        if wrapping == 0 {
                            vec![(
                                crate::rejection::BestEffort::Approximated,
                                "Word drawing uses an unsupported wrap contour",
                            )]
                        } else {
                            Vec::new()
                        }
                    );
                    let wrap = &image.anchor_acquisition.as_ref().unwrap().wrap;
                    assert_eq!(
                        wrap.kind,
                        [
                            docx_model::AnchorWrapKindWire::Square,
                            docx_model::AnchorWrapKindWire::TopAndBottom,
                            docx_model::AnchorWrapKindWire::Square,
                            docx_model::AnchorWrapKindWire::None,
                            docx_model::AnchorWrapKindWire::Tight,
                            docx_model::AnchorWrapKindWire::Through,
                        ][wrapping as usize]
                    );
                    assert_eq!(image.wrap_side.is_some(), matches!(wrapping, 0 | 2 | 4 | 5));
                    if wrapping >= 4 {
                        let polygon = wrap.polygon.as_ref().unwrap();
                        assert_eq!(
                            (
                                polygon.coordinate_space.width,
                                polygon.coordinate_space.height
                            ),
                            (21600, 21600)
                        );
                        assert_eq!(
                            polygon
                                .points
                                .iter()
                                .map(|point| (point.x.unwrap(), point.y.unwrap()))
                                .collect::<Vec<_>>(),
                            [(0, 0), (0, 21600), (21600, 21600), (21600, 0), (0, 0)]
                        );
                    } else {
                        assert!(wrap.polygon.is_none());
                    }
                }
            }
        }
    }

    #[test]
    fn authored_wrap_contour_becomes_the_wrap_polygon() {
        let png = || {
            let mut png = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
            png.extend(2u32.to_be_bytes());
            png.extend(3u32.to_be_bytes());
            png.extend([8, 2, 0, 0, 0, 0, 0, 0, 0]);
            record(0xf01e, 0x6e0 << 4, &[vec![0; 17], png].concat())
        };
        let points = |size: u16, points: &[[i32; 2]]| {
            let mut bytes = [
                (points.len() as u16).to_le_bytes(),
                (points.len() as u16).to_le_bytes(),
                size.to_le_bytes(),
            ]
            .concat();
            for [x, y] in points {
                bytes.extend(x.to_le_bytes());
                bytes.extend(y.to_le_bytes());
            }
            bytes
        };
        let project = |options: &[(u16, u32)], complex: &[u8]| {
            let (word, mut table) = drawing_with_complex(0xa00, 0, options, complex, png(), 6);
            let flags = (1u16 << 1) | (1 << 3) | (4 << 5);
            table[28..30].copy_from_slice(&flags.to_le_bytes());
            let mut store = Store::read(&word, &table, 20).unwrap();
            let picture = store.direct_picture(12, &mut usize::MAX.clone()).unwrap();
            // None for the implicit contour of the frame.
            let polygon = picture.and_then(|picture| {
                let wrap = picture.image.anchor_acquisition.unwrap().wrap;
                let polygon = wrap.polygon.unwrap();
                if !polygon.edited {
                    return None;
                }
                assert_eq!(
                    (
                        polygon.coordinate_space.width,
                        polygon.coordinate_space.height
                    ),
                    (21600, 21600)
                );
                Some(
                    polygon
                        .points
                        .iter()
                        .map(|point| (point.x.unwrap(), point.y.unwrap()))
                        .collect::<Vec<_>>(),
                )
            });
            (polygon, store.omitted)
        };
        let contour = points(8, &[[-10, 0], [0, 200], [100, 200], [100, 0], [-10, 0]]);
        // MS-ODRAW 2.3.4.8: the vertices are in the default 21600 space.
        let (polygon, omitted) = project(&[(0xc383, contour.len() as u32)], &contour);
        assert_eq!(
            polygon.unwrap(),
            [(-10, 0), (0, 200), (100, 200), (100, 0), (-10, 0)]
        );
        assert!(!omitted);
        // An authored geoRight/geoBottom space (2.3.6.3-4) is rescaled.
        let (polygon, _) = project(
            &[(0x142, 200), (0x143, 400), (0xc383, contour.len() as u32)],
            &contour,
        );
        assert_eq!(
            polygon.unwrap(),
            [
                (-1080, 0),
                (0, 10800),
                (10800, 10800),
                (10800, 0),
                (-1080, 0)
            ]
        );
        // A nonzero geoLeft/geoTop translates as well as scales.
        let (polygon, _) = project(
            &[
                (0x140, (-100i32) as u32),
                (0x141, 100),
                (0x142, 100),
                (0x143, 300),
                (0xc383, contour.len() as u32),
            ],
            &contour,
        );
        assert_eq!(
            polygon.unwrap(),
            [
                (9720, -10800),
                (10800, 10800),
                (21600, 10800),
                (21600, -10800),
                (9720, -10800)
            ]
        );
        // Past the vertex budget the contour wraps around its bounds.
        let many: Vec<[i32; 2]> = (0..300).map(|i| [i, (i * 7) % 50]).collect();
        let long = points(8, &many);
        let (polygon, omitted) = project(&[(0xc383, long.len() as u32)], &long);
        assert_eq!(polygon.unwrap(), [(0, 0), (0, 49), (299, 49), (299, 0)]);
        assert!(!omitted);
        // Compact POINTs, fewer than three vertices, an empty array or one
        // whose size disagrees with its header are not guessed: the picture
        // keeps its implicit contour.
        let mut short = points(8, &[[0, 0], [1, 1], [2, 0]]);
        short[0] = 4;
        let mut compact = points(0xfff0, &[]);
        compact[..2].copy_from_slice(&3u16.to_le_bytes());
        compact[2..4].copy_from_slice(&3u16.to_le_bytes());
        compact.extend([0u8; 12]);
        for contour in [
            compact,
            points(8, &[[0, 0], [1, 1]]),
            points(8, &[]),
            short,
            Vec::new(),
        ] {
            let (polygon, omitted) = project(&[(0xc383, contour.len() as u32)], &contour);
            assert!(polygon.is_none() && !omitted, "{contour:?}");
        }
    }

    #[test]
    fn an_empty_authored_wrap_contour_leaves_tight_and_through_pictures_their_frame() {
        // A pWrapPolygonVertices without data has no contour to project.
        for wrapping in [2u16, 4, 5] {
            let (word, mut table) = drawing_with_options(0xa00, 0, &[(0xc383, 0)]);
            let flags = (1 << 1) | (1 << 3) | (wrapping << 5);
            table[28..30].copy_from_slice(&flags.to_le_bytes());
            let mut store = Store::read(&word, &table, 20).unwrap();
            let mut budget = usize::MAX;
            let picture = store.direct_picture(12, &mut budget).unwrap();
            assert!(picture.is_some() && !store.omitted, "{wrapping}");
        }
    }

    #[test]
    fn shared_resolution_rejects_position_overflow_before_occurrence() {
        let (word, table) = drawing_input(0xa00, 0);
        let anchor_offset = u32_at(&word, 0x1da).unwrap() as usize;
        let record = anchor_offset + 8;
        let mut table = table;
        table[record + 4..record + 8].copy_from_slice(&4_000_000i32.to_le_bytes());
        table[record + 12..record + 16].copy_from_slice(&4_000_400i32.to_le_bytes());
        let mut store = Store::read(&word, &table, 20).unwrap();
        let mut budget = usize::MAX;
        assert!(store
            .direct_picture(12, &mut budget)
            .unwrap_err()
            .contains("position"));
        assert_eq!(store.occurrences, 0);
    }
    #[test]
    fn ole_shapes_admit_only_their_validated_passive_blip() {
        let (png_word, png_table) = drawing_input(0xa10, 0);
        let (wmf_source, wmf_blip) = crate::officeart::wmf_test_blip();
        let (wmf_word, wmf_table) = drawing_with_blip(0xa10, 0, &[], wmf_blip, 2);
        for (word, table, expected) in [
            (png_word, png_table, None),
            (wmf_word, wmf_table, Some(wmf_source)),
        ] {
            let mut store = Store::read(&word, &table, 20).unwrap();
            let image = picture(&mut store).unwrap().unwrap().image;
            assert!(image.anchor);
            assert_eq!(image.anchor_x_relative_from.as_deref(), Some("page"));
            assert_eq!(image.anchor_y_relative_from.as_deref(), Some("page"));
            assert_eq!((image.width_pt, image.height_pt), (20.0, 15.0));
            assert_eq!(image.wrap_mode.as_deref(), Some("square"));
            assert_eq!(image.wrap_side.as_deref(), Some("bothSides"));
            assert!(!store.omitted);
            let resources = resources(store);
            assert_eq!(resources.len(), 1);
            if let Some(expected) = expected {
                assert_eq!(resources[0].bytes, expected);
            } else {
                assert!(resources[0].bytes.starts_with(b"\x89PNG"));
            }
        }
    }
    #[test]
    fn structural_hidden_and_script_flags_still_prevent_blip_access() {
        for flag in [0x01, 0x02, 0x04, 0x08, 0x100] {
            for ole in [0, 0x10] {
                let (word, table) = drawing_input(0xa00 | flag | ole, 0);
                let mut store = Store::read(&word[..1024], &table, 20).unwrap();
                assert!(picture(&mut store).unwrap().is_none());
                assert!(store.images.is_empty());
                assert!(store.omitted);
            }
        }
        // A hidden drawing projects nothing without an omission; a script
        // anchor stays an omission. Neither dereferences its BLIP.
        for (group, omitted) in [(0x00020002, false), (0x00800080, true)] {
            let (word, table) = drawing_input(0xa10, group);
            let mut store = Store::read(&word[..1024], &table, 20).unwrap();
            assert!(picture(&mut store).unwrap().is_none());
            assert!(store.images.is_empty());
            assert_eq!(store.omitted, omitted);
        }
    }
    #[test]
    fn turned_shapes_keep_their_unrotated_frame_anchored_and_inline() {
        // A 400 x 300 twip rectangle at the SPA origin, turned by `degrees`.
        let turned = |flags: u16, degrees: i32, options: &[(u16, u32)]| {
            let (mut word, mut table) = input(flags);
            for (at, value) in [(12, 0i32), (16, 0), (20, 400), (24, 300)] {
                table[at..at + 4].copy_from_slice(&value.to_le_bytes());
            }
            let mut props = Vec::new();
            for (key, value) in [&[(4u16, (degrees << 16) as u32)][..], options].concat() {
                props.extend(key.to_le_bytes());
                props.extend(value.to_le_bytes());
            }
            let shape = record(
                0xf004,
                15,
                &[
                    record(
                        0xf00a,
                        (1 << 4) | 2,
                        &[1027u32.to_le_bytes(), 0xa00u32.to_le_bytes()].concat(),
                    ),
                    record(0xf00b, (((1 + options.len()) as u16) << 4) | 3, &props),
                    record(0xf010, 0, &0u32.to_le_bytes()),
                ]
                .concat(),
            );
            let art = [
                record(0xf000, 15, &[]),
                vec![0],
                record(0xf002, 15, &record(0xf003, 15, &shape)),
            ]
            .concat();
            word[0x22a..0x22e].copy_from_slice(&(table.len() as u32).to_le_bytes());
            word[0x22e..0x232].copy_from_slice(&(art.len() as u32).to_le_bytes());
            table.extend(art);
            let mut store = Store::read(&word, &table, 20).unwrap();
            let mut drawing = store
                .direct_drawing(Part::Main, 12, &mut usize::MAX.clone())
                .unwrap()
                .unwrap();
            let direct::DirectRun::Shape(shape) = drawing.runs.pop().unwrap() else {
                panic!("a shape")
            };
            (drawing.inline, shape.shape)
        };
        // Anchored to the page: the 15 x 20 pt unrotated frame about the
        // centre of the 20 x 15 pt anchor.
        let (inline, shape) = turned((1 << 1) | (1 << 3) | (3 << 5), 90, &[]);
        assert!(!inline && !shape.inline);
        assert_eq!(
            (shape.width_pt, shape.height_pt, shape.rotation),
            (15.0, 20.0, 90.0)
        );
        assert_eq!((shape.anchor_x_pt, shape.anchor_y_pt), (2.5, -2.5));
        // A pseudo-inline shape takes part in line flow at the same extent
        // and keeps its turn.
        let (inline, shape) = turned(
            (2 << 1) | (2 << 3) | (3 << 5),
            90,
            &[(0x390, 3), (0x392, 3), (0x53f, 0x10001)],
        );
        assert!(inline && shape.inline);
        assert_eq!(
            (shape.width_pt, shape.height_pt, shape.rotation),
            (15.0, 20.0, 90.0)
        );
        // A whole number of turns stays +0.0 in the model.
        let (_, shape) = turned((1 << 1) | (1 << 3) | (3 << 5), -360, &[]);
        assert_eq!(
            (shape.width_pt, shape.height_pt, shape.rotation),
            (20.0, 15.0, 0.0)
        );
        assert!(shape.rotation.is_sign_positive());
        assert!(crate::rejection::take_best_effort().is_empty());
    }

    #[test]
    fn a_whole_number_of_turns_keeps_its_stored_zero_under_a_flip() {
        // Group members were projected with `stored.rem_euclid(360)` before
        // flips reversed the angle: a whole turn keeps that value, sign of
        // zero included, with or without a single flip.
        let frame = [0.0, 0.0, 2.0, 1.0];
        for flip in [[false, false], [true, false], [false, true]] {
            let (unrotated, rotation) = oriented(frame, -360.0, flip);
            assert_eq!(unrotated, frame);
            assert_eq!(
                rotation.to_bits(),
                (-360f64).rem_euclid(360.0).to_bits(),
                "{flip:?}"
            );
        }
        assert_eq!(oriented(frame, 30.0, [true, false]).1, 330.0);
        assert_eq!(oriented(frame, 30.0, [true, true]).1, 30.0);
    }

    #[test]
    fn rotated_pictures_keep_their_angle_and_unrotated_frame() {
        // The fixture's SPA rectangle is the picture's anchor.
        let turned = |flags: u32, degrees: i32| {
            let (word, table) = drawing_with_options(flags, 0, &[(4, (degrees << 16) as u32)]);
            let mut store = Store::read(&word, &table, 20).unwrap();
            let image = picture(&mut store).unwrap().unwrap().image;
            assert!(!store.omitted);
            (
                [image.width_pt, image.height_pt],
                [image.anchor_x_pt, image.anchor_y_pt],
                image.rotation,
            )
        };
        let (size, origin, rotation) = turned(0xa00, 0);
        assert_eq!(rotation, 0.0);
        // A whole number of turns stays +0.0 in the model.
        let full = turned(0xa00, -360);
        assert_eq!(full, (size, origin, 0.0));
        assert!(full.2.is_sign_positive());
        // Below 45 degrees the anchor is the unrotated frame.
        assert_eq!(turned(0xa00, 30), (size, origin, 30.0));
        // From 45 degrees it is the rotated bounds: width and height are
        // exchanged about the same centre.
        let (turned_size, turned_origin, rotation) = turned(0xa00, 90);
        assert_eq!(rotation, 90.0);
        assert_eq!(turned_size, [size[1], size[0]]);
        for axis in 0..2 {
            let centre = origin[axis] + size[axis] / 2.0;
            assert!((turned_origin[axis] + turned_size[axis] / 2.0 - centre).abs() < 1e-4);
        }
        // A single flip reverses the stored angle.
        assert_eq!(turned(0xa40, 30).2, 330.0);
        assert_eq!(turned(0xac0, 30).2, 30.0);
    }
    #[test]
    fn a_pseudo_inline_picture_takes_part_in_line_flow() {
        // An anchor rectangle of 20 x 15 pt at the origin or 5 pt below it.
        let read = |[left, top]: [i32; 2], options: &[(u16, u32)]| {
            let (word, mut table) = drawing_with_options(0xa00, 0, options);
            for (index, value) in [left, top, left + 400, top + 300].into_iter().enumerate() {
                table[12 + index * 4..][..4].copy_from_slice(&value.to_le_bytes());
            }
            let flags = (2u16 << 1) | (2 << 3) | (3 << 5);
            table[28..30].copy_from_slice(&flags.to_le_bytes());
            let mut store = Store::read(&word, &table, 20).unwrap();
            let mut drawing = store
                .direct_drawing(Part::Main, 12, &mut usize::MAX.clone())
                .unwrap()
                .unwrap();
            let direct::DirectRun::Image(image) = drawing.runs.pop().unwrap() else {
                panic!("a picture")
            };
            (drawing.inline, image)
        };
        let at_character = [(0x390, 3), (0x392, 3), (0x53f, 0x10001)];
        let (inline, image) = read([0, 0], &at_character);
        assert!(inline && !image.anchor && image.anchor_acquisition.is_none());
        assert_eq!((image.width_pt, image.height_pt), (20.0, 15.0));
        // A turned one has its unrotated extent, as a DOCX inline has.
        let turned = [&[(4, 90 << 16)], &at_character[..]].concat();
        let (inline, image) = read([0, 0], &turned);
        assert!(inline);
        assert_eq!(
            (image.width_pt, image.height_pt, image.rotation),
            (15.0, 20.0, 90.0)
        );
        assert!(image.inline_object_origin.is_some());
        // The line of any other angle holds the turned bounds.
        let tilted = [&[(4, 30 << 16)], &at_character[..]].concat();
        let (inline, image) = read([0, 0], &tilted);
        assert!(inline);
        assert_eq!((image.width_pt, image.height_pt), (20.0, 15.0));
        let [left, top, right, bottom] = image.inline_effect_extent.unwrap();
        assert!((20.0 + left + right - 24.82).abs() < 0.01);
        assert!((15.0 + top + bottom - 22.99).abs() < 0.01);
        // LibreOffice puts those bounds at the character, not the rectangle.
        let (inline, offset) = read([48, 80], &tilted);
        assert!(inline);
        assert_eq!(offset.inline_effect_extent, image.inline_effect_extent);
        assert!(!read([48, 90], &tilted).0);
        // Without the property, or away from its character, it floats.
        let (inline, image) = read([0, 0], &at_character[..2]);
        assert!(!inline && image.anchor);
        let (inline, image) = read([0, 100], &at_character);
        assert!(!inline && image.anchor);
        assert_eq!(image.anchor_y_pt, 5.0);
    }
    #[test]
    fn enforces_media_occurrence_and_operation_budgets() {
        let (word, table) = drawing_input(0xa00, 0);
        let mut store = Store::read(&word, &table, 20).unwrap();
        store.remaining_bytes = 0;
        assert!(picture(&mut store).unwrap_err().contains("media budget"));
        assert!(resources(store).is_empty());

        let mut store = Store::read(&word, &table, 20).unwrap();
        store.occurrences = 100_000;
        assert!(picture(&mut store)
            .unwrap_err()
            .contains("occurrence budget"));

        let mut store = Store::read(&word, &table, 20).unwrap();
        store.budget = 0;
        assert!(picture(&mut store).is_err());
    }
    #[test]
    fn does_not_reassign_header_or_nested_group_drawings_to_main_story() {
        let (word, mut table) = drawing_input(0xa00, 0);
        let start = u32_at(&word, 0x22a).unwrap() as usize;
        let (_, group_end) = record_with_end(&table, start, &mut 100, "test").unwrap();
        table[group_end] = 1;
        let mut store = Store::read(&word, &table, 20).unwrap();
        assert!(picture(&mut store).unwrap().is_none());
        assert!(store.images.is_empty());

        table[group_end] = 0;
        // Replace the independent SpContainer tag with a nested SpgrContainer
        // lacking its group shape; it is never flattened into the story.
        let shape_start = group_end + 1 + 8 + 8;
        table[shape_start + 2..shape_start + 4].copy_from_slice(&0xf003u16.to_le_bytes());
        let mut store = Store::read(&word, &table, 20).unwrap();
        assert!(picture(&mut store).unwrap().is_none());
        assert!(store.images.is_empty());
    }
    #[test]
    fn placement_masks_honor_explicit_false_and_ignore_unused_bits() {
        let mut placement = Placement::default();
        let apply = |p: &mut Placement, value: u32| {
            let body = [0x3bfu16.to_le_bytes().as_slice(), &value.to_le_bytes()].concat();
            p.apply(
                Record {
                    version: 3,
                    instance: 1,
                    kind: 0xf00b,
                    payload: &body,
                },
                &mut 10,
            )
            .unwrap();
        };
        apply(&mut placement, 0x00020002);
        assert!(placement.hidden);
        apply(&mut placement, 0);
        assert!(placement.hidden);
        apply(&mut placement, 0x00020000);
        assert!(!placement.hidden);
        apply(&mut placement, 0x82008000);
        assert!(placement.in_cell);
        assert!(!placement.overlap);
    }
    fn input(flags: u16) -> (Vec<u8>, Vec<u8>) {
        let mut word = vec![0u8; 0x232];
        word[0x1de..0x1e2].copy_from_slice(&34u32.to_le_bytes());
        let mut table = [
            12u32.to_le_bytes(),
            30u32.to_le_bytes(),
            1027u32.to_le_bytes(),
            (-100i32).to_le_bytes(),
            200i32.to_le_bytes(),
            300i32.to_le_bytes(),
            500i32.to_le_bytes(),
        ]
        .concat();
        table.extend(flags.to_le_bytes());
        table.extend([0; 4]);
        (word, table)
    }
    #[test]
    fn preserves_signed_rectangle_origin_wrap_and_layer() {
        let (word, table) = input((1 << 1) | (2 << 3) | (3 << 5) | (1 << 14) | (1 << 15));
        let a = anchors(&word, &table, 20).unwrap();
        assert_eq!(a.len(), 1);
        assert_eq!(a[0].cp, 12);
        assert_eq!(a[0].shape_id, 1027);
        assert_eq!(a[0].rect, [-100, 200, 300, 500]);
        assert_eq!(a[0].horizontal, "page");
        assert_eq!(a[0].vertical, "paragraph");
        assert_eq!(a[0].wrapping, 3);
        assert!(a[0].behind);
        assert!(a[0].locked);
        // The final sentinel CP is undefined, apart from monotonicity. It may
        // exceed ccpText and must not be treated as a live anchor.
    }
    #[test]
    fn ignored_wrapping_fields_do_not_reject_top_bottom_anchors() {
        let (word, table) = input((1 << 5) | (15 << 9) | (1 << 14));
        let a = anchors(&word, &table, 20).unwrap();
        assert_eq!(a[0].side, "bothSides");
        assert!(!a[0].behind);
    }
    #[test]
    fn rejects_invalid_plc_size_origin_and_live_cp_but_allows_absent_table() {
        let (word, table) = input(3 << 1);
        assert!(anchors(&word, &table, 20).is_err());
        let (word, table) = input(0);
        assert!(anchors(&word, &table, 11).is_err());
        assert!(anchors(&word, &table[..table.len() - 1], 20).is_err());
        let mut word = word;
        word[0x1de..0x1e2].fill(0);
        assert!(anchors(&word, &[], 20).unwrap().is_empty());
    }
}
