//! Direct-model projection of already validated floating pictures and
//! drawing shapes of the main and header documents.

use super::{shape, unsupported, Content, Part, ResolvedDrawing, Store, WrapPolygon};
use crate::doc::pictures::DirectPictureResource;
use docx_model::{
    AnchorAcquisitionWire, AnchorAxisChoiceWire, AnchorAxisWire, AnchorBehaviorWire,
    AnchorEdgesWire, AnchorExtentWire, AnchorGroupWire, AnchorPointWire, AnchorPolygonSpaceWire,
    AnchorPolygonWire, AnchorResolvedChildFrameWire, AnchorSimplePositionWire,
    AnchorValueStatusWire, AnchorWrapKindWire, AnchorWrapWire, ImageRun, LineEnd, PathCmd,
    ShapeFill, ShapeRun,
};

#[cfg(test)]
#[derive(Debug)]
pub(in crate::doc) struct DirectFloatingPicture {
    pub image: ImageRun,
    pub occurrence_id: String,
}

#[derive(Debug)]
pub(in crate::doc) struct DirectFloatingShape {
    pub shape: ShapeRun,
    /// One-based FTXBXS index whose text fills `shape.text_box_content`.
    pub text: Option<usize>,
    /// The shape's spid, which the FTXBXS `lid` must name.
    pub spid: u32,
}

/// One drawing occurrence: a single picture or shape, or the members of a
/// group, all sharing one anchor host (as DOCX `wpg:wgp` members do).
#[derive(Debug)]
pub(in crate::doc) struct DirectFloating {
    /// An inline drawing has no anchor host.
    pub inline: bool,
    /// The extent (pt) of an inline group: its members are placed inside
    /// one inline container of that size, as a DOCX inline `wpg:wgp` is.
    pub inline_group: Option<[f64; 2]>,
    pub occurrence_id: String,
    pub runs: Vec<DirectRun>,
}

#[derive(Debug)]
pub(in crate::doc) enum DirectRun {
    Image(Box<ImageRun>),
    Shape(Box<DirectFloatingShape>),
}

/// Where one run sits inside its drawing frame: the whole frame for a single
/// drawing, or a mapped group member frame (x, y, width, height in EMUs).
struct Placed {
    frame: [f64; 4],
    rotation: f64,
    flip: [bool; 2],
    group: Option<(usize, usize)>,
}

fn wrap_mode(wrapping: u8) -> &'static str {
    match wrapping {
        1 => "topAndBottom",
        2 => "square",
        3 => "none",
        4 => "tight",
        5 => "through",
        _ => unreachable!("wrap modes are validated during anchor acquisition"),
    }
}

/// The contour of a tight (wr 4) or through (wr 5) drawing.
///
/// MS-ODRAW 2.3.4.7 pWrapPolygonVertices is the authored contour; a drawing
/// without it has no contour in MS-DOC or MS-ODRAW. Word PDFs of drawings
/// without vertices print tight and through identically, and differently
/// from square, with text clearing the whole drawing: the full object
/// envelope, the DrawingML default `wrapPolygon` of a rectangle in the fixed
/// 21600 space.
fn implicit_wrap_polygon() -> AnchorPolygonWire {
    AnchorPolygonWire {
        edited: false,
        coordinate_space: AnchorPolygonSpaceWire {
            width: 21600,
            height: 21600,
        },
        points: [(0, 0), (0, 21600), (21600, 21600), (21600, 0), (0, 0)]
            .into_iter()
            .map(|(x, y)| AnchorPointWire {
                x: Some(x),
                y: Some(y),
                raw_x: None,
                raw_y: None,
            })
            .collect(),
        invalid_point_count: 0,
    }
}

/// An authored contour (MS-ODRAW 2.3.4.8) rescaled from the shape's
/// geoLeft..geoRight / geoTop..geoBottom space to the fixed 21600 by 21600
/// space of wp:wrapPolygon (ECMA-376 20.4.2.16), whose points likewise span
/// the drawing's extent. Vertices outside the space are kept as authored.
fn authored_wrap_polygon(polygon: &WrapPolygon) -> AnchorPolygonWire {
    let [left, top, right, bottom] = polygon.space.map(i64::from);
    let scale = |value: i32, origin: i64, size: i64| {
        let scaled = (i64::from(value) - origin) * 21600;
        // Round half away from zero; size is positive.
        (scaled + scaled.signum() * size / 2) / size
    };
    AnchorPolygonWire {
        edited: true,
        coordinate_space: AnchorPolygonSpaceWire {
            width: 21600,
            height: 21600,
        },
        points: polygon
            .points
            .iter()
            .map(|&[x, y]| AnchorPointWire {
                x: Some(scale(x, left, right - left)),
                y: Some(scale(y, top, bottom - top)),
                raw_x: None,
                raw_y: None,
            })
            .collect(),
        invalid_point_count: 0,
    }
}

/// wrapText applies to square, tight and through wrapping (ECMA-376
/// 20.4.2.16-18).
fn has_wrap_side(wrapping: u8) -> bool {
    matches!(wrapping, 2 | 4 | 5)
}

impl Store<'_> {
    pub(in crate::doc) fn has_selected_direct_resources(&self) -> bool {
        !self.selected_images.is_empty()
    }

    /// Project the drawing anchored at `cp` of `part`'s story.
    pub(in crate::doc) fn direct_drawing(
        &mut self,
        part: Part,
        cp: usize,
        remaining_bytes: &mut usize,
    ) -> Result<Option<DirectFloating>, String> {
        let Some(facts) = self.resolve(part, cp)? else {
            return Ok(None);
        };
        let occurrence_id = format!("legacy-doc-float-{}", facts.occurrence);
        *remaining_bytes = remaining_bytes
            .checked_sub(occurrence_id.capacity())
            .ok_or("OUTPUT_TOO_LARGE")?;
        let whole = Placed {
            frame: [0.0, 0.0, facts.extent[0] as f64, facts.extent[1] as f64],
            rotation: facts.rotation,
            flip: facts.flip,
            group: None,
        };
        let mut runs = Vec::new();
        let push = |runs: &mut Vec<DirectRun>, run: DirectRun, remaining: &mut usize| {
            *remaining = remaining
                .checked_sub(std::mem::size_of::<DirectRun>())
                .ok_or("OUTPUT_TOO_LARGE")?;
            runs.push(run);
            Ok::<(), String>(())
        };
        match &facts.content {
            Content::Picture {
                image_index,
                extension,
                crop,
            } => {
                let image = self.direct_image(
                    &facts,
                    (*image_index, extension, *crop),
                    &whole,
                    &occurrence_id,
                    remaining_bytes,
                )?;
                push(
                    &mut runs,
                    DirectRun::Image(Box::new(image)),
                    remaining_bytes,
                )?;
            }
            Content::Shape(shape) => {
                let fill = self.direct_fill(shape)?;
                let shape = direct_shape(
                    fill,
                    &facts,
                    shape,
                    &whole,
                    facts.shape_id,
                    &occurrence_id,
                    remaining_bytes,
                )?;
                push(
                    &mut runs,
                    DirectRun::Shape(Box::new(shape)),
                    remaining_bytes,
                )?;
            }
            Content::Group(members) => {
                for (index, member) in members.iter().enumerate() {
                    let placed = Placed {
                        frame: member.frame,
                        rotation: member.rotation,
                        flip: member.flip,
                        group: Some((index, members.len())),
                    };
                    let run = match &member.content {
                        Content::Picture {
                            image_index,
                            extension,
                            crop,
                        } => DirectRun::Image(Box::new(self.direct_image(
                            &facts,
                            (*image_index, extension, *crop),
                            &placed,
                            &occurrence_id,
                            remaining_bytes,
                        )?)),
                        Content::Shape(shape) => DirectRun::Shape(Box::new(direct_shape(
                            self.direct_fill(shape)?,
                            &facts,
                            shape,
                            &placed,
                            member.spid,
                            &occurrence_id,
                            remaining_bytes,
                        )?)),
                        Content::Group(_) => unreachable!("groups are flattened"),
                    };
                    push(&mut runs, run, remaining_bytes)?;
                }
                if facts.inline {
                    // Members of an inline group sit in its container at
                    // their offsets within the group, from the container's
                    // origin, in source order (as the DOCX reader places
                    // the members of an inline `wpg:wgp`).
                    for (index, run) in runs.iter_mut().enumerate() {
                        let origin = [facts.x_emu as f64 / 12_700.0, facts.y_emu as f64 / 12_700.0];
                        match run {
                            DirectRun::Shape(shape) => {
                                let shape = &mut shape.shape;
                                shape.anchor_acquisition = None;
                                shape.z_order = index as u32;
                                shape.anchor_x_pt -= origin[0];
                                shape.anchor_y_pt -= origin[1];
                                shape.anchor_x_align = None;
                                shape.anchor_y_align = None;
                                shape.anchor_x_from_margin = true;
                                shape.anchor_y_from_para = true;
                                shape.anchor_x_relative_from = Some("column".into());
                                shape.anchor_y_relative_from = Some("paragraph".into());
                                shape.group_width_pt = None;
                                shape.group_height_pt = None;
                                // Members paint in one layer, in source order.
                                shape.behind_doc = false;
                            }
                            DirectRun::Image(image) => {
                                image.anchor_acquisition = None;
                                image.anchor_x_pt -= origin[0];
                                image.anchor_y_pt -= origin[1];
                                image.anchor_x_align = None;
                                image.anchor_y_align = None;
                                image.anchor_x_from_margin = true;
                                image.anchor_y_from_para = true;
                                image.anchor_x_relative_from = Some("column".into());
                                image.anchor_y_relative_from = Some("paragraph".into());
                            }
                        }
                    }
                }
            }
        }
        let inline_group =
            (facts.inline && matches!(facts.content, Content::Group(_))).then(|| {
                [
                    facts.extent[0] as f64 / 12_700.0,
                    facts.extent[1] as f64 / 12_700.0,
                ]
            });
        Ok(Some(DirectFloating {
            inline: facts.inline,
            inline_group,
            occurrence_id,
            runs,
        }))
    }

    #[cfg(test)]
    pub(in crate::doc) fn direct_picture(
        &mut self,
        cp: usize,
        remaining_bytes: &mut usize,
    ) -> Result<Option<DirectFloatingPicture>, String> {
        let Some(mut drawing) = self.direct_drawing(Part::Main, cp, remaining_bytes)? else {
            return Ok(None);
        };
        assert_eq!(drawing.runs.len(), 1);
        let DirectRun::Image(image) = drawing.runs.pop().unwrap() else {
            panic!("expected a picture");
        };
        Ok(Some(DirectFloatingPicture {
            image: *image,
            occurrence_id: drawing.occurrence_id,
        }))
    }

    /// The shape's paint as a DOCX fill: solid, a shade, a preset pattern, or
    /// the stretched or tiled picture of an msofillPicture or msofillTexture
    /// fill, sharing the floating picture resources (ECMA-376 20.1.8.14
    /// blipFill with a:stretch or a:tile).
    fn direct_fill(&mut self, shape: &shape::Facts) -> Result<Option<ShapeFill>, String> {
        if let Some((index, _)) = shape.fill_picture {
            let extension = self.images[&index]
                .as_ref()
                .expect("loaded picture fill")
                .extension;
            self.selected_images.insert(index);
            return Ok(Some(ShapeFill::Image {
                vml: None,
                image_path: format!("legacy-doc/float/{index}"),
                mime_type: mime(extension)?.to_string(),
                svg_image_path: None,
                src_rect: None,
                fill_rect: None,
                tile: None,
                alpha: None,
                duotone: None,
                blip_effects: Vec::new(),
            }));
        }
        if let Some(tile) = &shape.fill_tile {
            let image = self.images[&tile.blip].as_ref().expect("loaded tile fill");
            if let Some([foreground, background]) = &tile.pattern {
                // ECMA-376 20.1.8.47 pattFill: the preset with the cells of
                // the stored bitmap. A BLIP that is not a two-colour bitmap
                // leaves the foreground colour.
                let cells = (image.extension == "png")
                    .then(|| crate::officeart::pattern::cells(&image.bytes))
                    .flatten();
                return Ok(Some(match cells {
                    Some(cells) => ShapeFill::Pattern {
                        fg: foreground.clone(),
                        bg: background.clone(),
                        preset: crate::officeart::pattern::preset(cells).into(),
                    },
                    None => ShapeFill::Solid {
                        color: crate::rejection::approximated(
                            "Word non-solid drawing fills are not supported",
                            foreground.clone(),
                        ),
                    },
                }));
            }
            // ECMA-376 20.1.8.58 a:tile at the picture's own size from the
            // top-left corner of the shape.
            let extension = image.extension;
            self.selected_images.insert(tile.blip);
            return Ok(Some(ShapeFill::Image {
                vml: None,
                image_path: format!("legacy-doc/float/{}", tile.blip),
                mime_type: mime(extension)?.to_string(),
                svg_image_path: None,
                src_rect: None,
                fill_rect: None,
                tile: Some(Box::new(ooxml_common::fill::TileInfo {
                    tx: Some(0),
                    ty: Some(0),
                    sx: Some(1.0),
                    sy: Some(1.0),
                    flip: Some("none".into()),
                    algn: Some("tl".into()),
                })),
                alpha: (tile.alpha != 65536).then(|| f64::from(tile.alpha) / 65_536.0),
                duotone: None,
                blip_effects: Vec::new(),
            }));
        }
        if let Some(gradient) = &shape.gradient {
            return Ok(Some(ShapeFill::Gradient {
                stops: gradient
                    .stops
                    .iter()
                    .map(|(position, color)| docx_model::GradientStop {
                        position: *position,
                        color: color.clone(),
                    })
                    .collect(),
                angle: gradient.angle,
                grad_type: if gradient.radial.is_some() {
                    "radial"
                } else {
                    "linear"
                }
                .into(),
                scaled: Some(gradient.scaled),
                path: gradient.radial.map(|(path, _)| path.into()),
                fill_to_rect: gradient
                    .radial
                    .map(|(_, [l, t, r, b])| ooxml_common::fill::FillRect { l, t, r, b }),
                tile_rect: None,
                flip: None,
                rot_with_shape: Some(gradient.rotate_with_shape),
            }));
        }
        Ok(shape.fill.clone().map(|color| ShapeFill::Solid { color }))
    }

    fn direct_image(
        &mut self,
        facts: &ResolvedDrawing,
        (image_index, extension, crop): (usize, &str, [i64; 4]),
        placed: &Placed,
        occurrence_id: &str,
        remaining_bytes: &mut usize,
    ) -> Result<ImageRun, String> {
        let mime_type = mime(extension)?.to_string();
        let image_path = format!("legacy-doc/float/{image_index}");
        let acquisition = acquisition(facts, occurrence_id.into(), placed);
        let [top, bottom, left, right] = crop;
        let image = ImageRun {
            inline_object_font_facts: None,
            inline_position: None,
            inline_object_origin: None,
            inline_effect_extent: None,
            image_path,
            mime_type,
            svg_image_path: None,
            src_rect: (crop != [0; 4]).then_some(ooxml_common::blip::SrcRect {
                l: left as f64 / 100_000.0,
                t: top as f64 / 100_000.0,
                r: right as f64 / 100_000.0,
                b: bottom as f64 / 100_000.0,
            }),
            width_pt: placed.frame[2] / 12_700.0,
            height_pt: placed.frame[3] / 12_700.0,
            rotation: placed.rotation,
            flip_h: placed.flip[0],
            flip_v: placed.flip[1],
            anchor: true,
            anchor_x_pt: (facts.x_emu as f64 + placed.frame[0]) / 12_700.0,
            anchor_y_pt: (facts.y_emu as f64 + placed.frame[1]) / 12_700.0,
            anchor_x_from_margin: matches!(facts.horizontal, "margin" | "column" | "character"),
            anchor_y_from_para: matches!(facts.vertical, "paragraph" | "line"),
            color_replace_from: None,
            duotone: None,
            blip_effects: Vec::new(),
            alpha: None,
            wrap_mode: Some(wrap_mode(facts.wrapping).into()),
            dist_top: facts.distances[1] as f64 / 12_700.0,
            dist_bottom: facts.distances[3] as f64 / 12_700.0,
            dist_left: facts.distances[0] as f64 / 12_700.0,
            dist_right: facts.distances[2] as f64 / 12_700.0,
            wrap_side: has_wrap_side(facts.wrapping).then(|| facts.side.into()),
            allow_overlap: facts.overlap,
            anchor_x_align: facts.align[0].map(str::to_owned),
            anchor_y_align: facts.align[1].map(str::to_owned),
            anchor_x_relative_from: Some(facts.horizontal.into()),
            anchor_y_relative_from: Some(facts.vertical.into()),
            anchor_acquisition: Some(acquisition),
            list_label: None,
            outline: None,
            geometry: None,
        };
        let required = image_payload(&image)?;
        *remaining_bytes = remaining_bytes
            .checked_sub(required)
            .ok_or("OUTPUT_TOO_LARGE")?;
        self.selected_images.insert(image_index);
        Ok(if facts.inline && placed.group.is_none() {
            // As an inline shape (`direct_shape`).
            ImageRun {
                inline_object_origin: inline_origin(facts),
                inline_effect_extent: inline_turned_extent(
                    [image.width_pt, image.height_pt],
                    facts.rotation,
                ),
                anchor: false,
                anchor_x_pt: 0.0,
                anchor_y_pt: 0.0,
                anchor_x_from_margin: false,
                anchor_y_from_para: false,
                wrap_mode: None,
                dist_top: 0.0,
                dist_bottom: 0.0,
                dist_left: 0.0,
                dist_right: 0.0,
                wrap_side: None,
                allow_overlap: true,
                anchor_x_relative_from: None,
                anchor_y_relative_from: None,
                anchor_acquisition: None,
                ..image
            }
        } else {
            image
        })
    }

    pub(in crate::doc) fn append_referenced_direct_resources(
        self,
        resources: &mut Vec<DirectPictureResource>,
        references: &[&str],
        remaining_bytes: &mut usize,
    ) -> Result<(), String> {
        for reference in references {
            let Some(suffix) = reference.strip_prefix("legacy-doc/float/") else {
                continue;
            };
            let index = suffix
                .parse::<usize>()
                .map_err(|_| unsupported("invalid direct DOC floating picture resource key"))?;
            if format!("legacy-doc/float/{index}") != *reference
                || !self.selected_images.contains(&index)
                || self.images.get(&index).and_then(Option::as_ref).is_none()
            {
                return Err(unsupported("dangling direct DOC floating picture resource"));
            }
        }
        self.append_direct_resources_with(
            resources,
            |index| {
                let value = format!("legacy-doc/float/{index}");
                references.binary_search(&value.as_str()).is_ok()
            },
            remaining_bytes,
        )
    }

    #[cfg(test)]
    pub(in crate::doc) fn append_direct_resources(
        self,
        resources: &mut Vec<DirectPictureResource>,
        remaining_bytes: &mut usize,
    ) -> Result<(), String> {
        let selected = self.selected_images.clone();
        self.append_direct_resources_with(
            resources,
            |index| selected.contains(&index),
            remaining_bytes,
        )
    }

    fn append_direct_resources_with(
        self,
        resources: &mut Vec<DirectPictureResource>,
        selected: impl Fn(usize) -> bool,
        remaining_bytes: &mut usize,
    ) -> Result<(), String> {
        let count = self
            .selected_images
            .iter()
            .filter(|index| selected(**index))
            .count();
        let old_capacity = resources.capacity();
        let minimum_capacity = resources
            .len()
            .checked_add(count)
            .ok_or("OUTPUT_TOO_LARGE")?;
        let minimum_added = minimum_capacity.saturating_sub(old_capacity);
        let mut required = minimum_added
            .checked_mul(std::mem::size_of::<DirectPictureResource>())
            .ok_or("OUTPUT_TOO_LARGE")?;
        for index in self
            .selected_images
            .iter()
            .filter(|index| selected(**index))
        {
            let image = self.images[index]
                .as_ref()
                .expect("selected floating image");
            required = required
                .checked_add(format!("legacy-doc/float/{index}").capacity())
                .and_then(|v| {
                    v.checked_add(match &image.bytes {
                        std::borrow::Cow::Borrowed(bytes) => bytes.len(),
                        std::borrow::Cow::Owned(bytes) => bytes.capacity(),
                    })
                })
                .ok_or("OUTPUT_TOO_LARGE")?;
        }
        *remaining_bytes = remaining_bytes
            .checked_sub(required)
            .ok_or("OUTPUT_TOO_LARGE")?;
        resources
            .try_reserve_exact(count)
            .map_err(|_| "OUTPUT_TOO_LARGE".to_string())?;
        let added = resources.capacity().saturating_sub(old_capacity);
        *remaining_bytes = remaining_bytes
            .checked_sub(
                added
                    .saturating_sub(minimum_added)
                    .checked_mul(std::mem::size_of::<DirectPictureResource>())
                    .ok_or("OUTPUT_TOO_LARGE")?,
            )
            .ok_or("OUTPUT_TOO_LARGE")?;
        let Store {
            images,
            selected_images,
            ..
        } = self;
        for (index, image) in images {
            if !selected_images.contains(&index) || !selected(index) {
                continue;
            }
            let image = image.expect("selected floating image");
            let key = format!("legacy-doc/float/{index}");
            let bytes = match image.bytes {
                std::borrow::Cow::Owned(bytes) => bytes,
                std::borrow::Cow::Borrowed(source) => {
                    let mut bytes = Vec::new();
                    bytes
                        .try_reserve_exact(source.len())
                        .map_err(|_| "OUTPUT_TOO_LARGE")?;
                    *remaining_bytes = remaining_bytes
                        .checked_sub(bytes.capacity().saturating_sub(source.len()))
                        .ok_or("OUTPUT_TOO_LARGE")?;
                    bytes.extend_from_slice(source);
                    bytes
                }
            };
            resources.push(DirectPictureResource {
                key,
                mime_type: mime(image.extension)?,
                bytes,
            });
        }
        Ok(())
    }
}

/// What the outline of a shape adds to the box that text wraps around: left,
/// top, right and bottom, in EMU. MS-DOC and MS-ODRAW give the box and the
/// wrap distances and do not mention the outline.
///
/// Word lays out a DOC as if the outline were at least one pixel (1/96 inch)
/// wide and one pixel wider, and half of that lies outside the box; sideways
/// only whole pixels of it count. Word PDFs of 202 DOC text boxes: beside
/// outlines of 0.25 to 1.5, 2.25 and 3, 4.5, and 6 pt text starts 0.75, 1.5,
/// 2.25 and 3 pt further away than without an outline, and lines above and
/// below boxes of 0.5, 0.75, 1.5, 3 and 6 pt are narrowed as far away as
/// this gives, to 0.1 pt. A DOCX of the same boxes ignores the outline.
fn outline_clearance(width_emu: u32) -> [u32; 4] {
    const PIXEL: u32 = 9_525;
    let half = width_emu.max(PIXEL).saturating_add(PIXEL) / 2;
    let side = half / PIXEL * PIXEL;
    [side, half, side, half]
}

fn valid_edges(values: [u32; 4]) -> AnchorEdgesWire {
    let [left, top, right, bottom] = values.map(|v| v as f64 / 12_700.0);
    AnchorEdgesWire {
        top_pt: Some(top),
        top_status: AnchorValueStatusWire::Valid,
        right_pt: Some(right),
        right_status: AnchorValueStatusWire::Valid,
        bottom_pt: Some(bottom),
        bottom_status: AnchorValueStatusWire::Valid,
        left_pt: Some(left),
        left_status: AnchorValueStatusWire::Valid,
    }
}

fn acquisition(
    f: &ResolvedDrawing,
    occurrence_id: String,
    placed: &Placed,
) -> AnchorAcquisitionWire {
    let axis = |relative: &'static str, value: i64, align: Option<&'static str>| AnchorAxisWire {
        relative_from: Some(relative.into()),
        relative_from_status: AnchorValueStatusWire::Valid,
        choice: match align {
            Some(value) => AnchorAxisChoiceWire::Align {
                value: value.into(),
            },
            None => AnchorAxisChoiceWire::Offset {
                value_pt: value as f64 / 12_700.0,
            },
        },
    };
    AnchorAcquisitionWire {
        simple_position: AnchorSimplePositionWire {
            enabled: Some(false),
            status: AnchorValueStatusWire::Valid,
            x_pt: Some(0.0),
            x_status: AnchorValueStatusWire::Valid,
            y_pt: Some(0.0),
            y_status: AnchorValueStatusWire::Valid,
        },
        horizontal: axis(f.horizontal, f.x_emu, f.align[0]),
        vertical: axis(f.vertical, f.y_emu, f.align[1]),
        extent: AnchorExtentWire {
            width_pt: Some(f.extent[0] as f64 / 12_700.0),
            height_pt: Some(f.extent[1] as f64 / 12_700.0),
            width_status: AnchorValueStatusWire::Valid,
            height_status: AnchorValueStatusWire::Valid,
        },
        anchor_distances: valid_edges(f.distances),
        wrap: AnchorWrapWire {
            kind: match f.wrapping {
                1 => AnchorWrapKindWire::TopAndBottom,
                2 => AnchorWrapKindWire::Square,
                4 => AnchorWrapKindWire::Tight,
                5 => AnchorWrapKindWire::Through,
                _ => AnchorWrapKindWire::None,
            },
            authored_kinds: vec![match f.wrapping {
                1 => "wrapTopAndBottom",
                2 => "wrapSquare",
                4 => "wrapTight",
                5 => "wrapThrough",
                _ => "wrapNone",
            }
            .into()],
            side: has_wrap_side(f.wrapping).then(|| f.side.into()),
            polygon: matches!(f.wrapping, 4 | 5).then(|| {
                f.wrap_polygon
                    .as_ref()
                    .map_or_else(implicit_wrap_polygon, authored_wrap_polygon)
            }),
            ..AnchorWrapWire::default()
        },
        behavior: AnchorBehaviorWire {
            behind_doc: Some(f.behind),
            behind_doc_status: AnchorValueStatusWire::Valid,
            relative_height: Some(f.z_order),
            relative_height_status: AnchorValueStatusWire::Valid,
            locked: Some(f.locked),
            locked_status: AnchorValueStatusWire::Valid,
            allow_overlap: Some(f.overlap),
            allow_overlap_status: AnchorValueStatusWire::Valid,
            layout_in_cell: Some(f.in_cell),
            layout_in_cell_status: AnchorValueStatusWire::Valid,
        },
        // Group members share the group's anchor frame and extent; their
        // own frame is resolved relative to it (MS-ODRAW 2.2.38-2.2.39).
        group: placed.group.map(|(index, count)| AnchorGroupWire {
            child_source_id: format!("{occurrence_id}-member-{index}"),
            source_index: index,
            source_count: count,
            transform_chain: Vec::new(),
            child_transform: None,
            resolved_child_frame: AnchorResolvedChildFrameWire {
                offset_x_pt: placed.frame[0] / 12_700.0,
                offset_y_pt: placed.frame[1] / 12_700.0,
                width_pt: placed.frame[2] / 12_700.0,
                height_pt: placed.frame[3] / 12_700.0,
                rotation_deg: placed.rotation,
                flip_h: placed.flip[0],
                flip_v: placed.flip[1],
            },
        }),
        occurrence_id,
        ..AnchorAcquisitionWire::default()
    }
}

/// Checked sum of retained heap payload plus a fixed struct size.
struct Payload(usize);

impl Payload {
    fn add(&mut self, bytes: usize) -> Result<(), String> {
        self.0 = self.0.checked_add(bytes).ok_or("OUTPUT_TOO_LARGE")?;
        Ok(())
    }
    fn strings<'s>(
        &mut self,
        values: impl IntoIterator<Item = Option<&'s String>>,
    ) -> Result<(), String> {
        for value in values.into_iter().flatten() {
            self.add(value.capacity())?;
        }
        Ok(())
    }
    fn acquisition(&mut self, facts: &AnchorAcquisitionWire) -> Result<(), String> {
        self.add(facts.occurrence_id.capacity())?;
        fn align(axis: &AnchorAxisWire) -> Option<&String> {
            match &axis.choice {
                AnchorAxisChoiceWire::Align { value } => Some(value),
                _ => None,
            }
        }
        self.strings([
            facts.horizontal.relative_from.as_ref(),
            facts.vertical.relative_from.as_ref(),
            align(&facts.horizontal),
            align(&facts.vertical),
            facts.wrap.side.as_ref(),
        ])?;
        self.add(
            facts
                .wrap
                .authored_kinds
                .capacity()
                .checked_mul(std::mem::size_of::<String>())
                .ok_or("OUTPUT_TOO_LARGE")?,
        )?;
        self.strings(facts.wrap.authored_kinds.iter().map(Some))?;
        if let Some(polygon) = &facts.wrap.polygon {
            self.add(
                polygon
                    .points
                    .capacity()
                    .checked_mul(std::mem::size_of::<AnchorPointWire>())
                    .ok_or("OUTPUT_TOO_LARGE")?,
            )?;
        }
        if let Some(group) = &facts.group {
            self.add(group.child_source_id.capacity())?;
        }
        for axis in [
            &facts.relative_size.horizontal,
            &facts.relative_size.vertical,
        ]
        .into_iter()
        .flatten()
        {
            self.strings([axis.relative_from.as_ref()])?;
        }
        Ok(())
    }
}

fn image_payload(image: &ImageRun) -> Result<usize, String> {
    let mut total = Payload(std::mem::size_of::<ImageRun>());
    total.strings([
        Some(&image.image_path),
        Some(&image.mime_type),
        image.wrap_mode.as_ref(),
        image.wrap_side.as_ref(),
        image.anchor_x_align.as_ref(),
        image.anchor_y_align.as_ref(),
        image.anchor_x_relative_from.as_ref(),
        image.anchor_y_relative_from.as_ref(),
    ])?;
    total.acquisition(
        image
            .anchor_acquisition
            .as_ref()
            .expect("floating acquisition"),
    )?;
    Ok(total.0)
}

/// Project resolved drawing-shape facts onto the DOCX shape model: the same
/// anchor/wrap facts as pictures, an ECMA-376 preset outline, solid paint and
/// text box margins (ECMA-376 20.1.9.18, 20.1.8.54, 20.1.2.2.24 and
/// 20.4.2.3; bodyPr lIns/tIns/rIns/bIns and spAutoFit, 21.1.2.1.1-2).
fn direct_shape(
    fill: Option<ShapeFill>,
    facts: &ResolvedDrawing,
    shape: &shape::Facts,
    placed: &Placed,
    spid: u32,
    occurrence_id: &str,
    remaining_bytes: &mut usize,
) -> Result<DirectFloatingShape, String> {
    let mut acquisition = acquisition(facts, occurrence_id.into(), placed);
    // An outline outside the box widens the box the text wraps around, as
    // the effect extent of a DrawingML anchor does (ECMA-376 20.4.2.6).
    let mut clear = [0; 4];
    if shape.overhang != [0.0; 4] && placed.group.is_none() && placed.rotation == 0.0 {
        let [mut left, mut top, mut right, mut bottom] = shape.overhang;
        if placed.flip[0] {
            (left, right) = (right, left);
        }
        if placed.flip[1] {
            (top, bottom) = (bottom, top);
        }
        let [_, _, width, height] = placed.frame;
        clear = [left * width, top * height, right * width, bottom * height].map(|emu| emu as u32);
        acquisition.parent_effect_extent = valid_edges(clear);
    }
    if let (Some(line), None, true) = (
        &shape.line,
        placed.group,
        matches!(facts.wrapping, 1 | 2) && placed.rotation == 0.0,
    ) {
        for (edge, outline) in clear.iter_mut().zip(outline_clearance(line.width_emu)) {
            *edge = edge.saturating_add(outline);
        }
        acquisition.wrap.effect_extent = Some(valid_edges(clear));
    }
    let member = placed.group.map_or(0, |(index, _)| index as u32);
    let [relative_width, relative_height] = shape.relative_size;
    let axis = |size: Option<(f64, &'static str)>| {
        size.map(|(fraction, from)| docx_model::AnchorRelativeSizeAxisWire {
            relative_from: Some(from.into()),
            relative_from_status: AnchorValueStatusWire::Valid,
            fraction: Some(fraction),
            fraction_status: AnchorValueStatusWire::Valid,
        })
    };
    acquisition.relative_size = docx_model::AnchorRelativeSizeWire {
        horizontal: axis(relative_width),
        vertical: axis(relative_height),
    };
    let pt = |emu: u32| f64::from(emu) / 12_700.0;
    let line = shape.line.as_ref();
    let end = |end: Option<crate::officeart::stroke::LineEnd<'static>>| {
        end.map(|end| LineEnd {
            r#type: end.kind.into(),
            w: end.width.into(),
            len: end.length.into(),
        })
    };
    let text = shape.text.as_ref();
    let run = ShapeRun {
        inline: false,
        width_pt: placed.frame[2] / 12_700.0,
        height_pt: placed.frame[3] / 12_700.0,
        anchor_x_pt: (facts.x_emu as f64 + placed.frame[0]) / 12_700.0,
        anchor_y_pt: (facts.y_emu as f64 + placed.frame[1]) / 12_700.0,
        group_width_pt: placed.group.map(|_| facts.extent[0] as f64 / 12_700.0),
        group_height_pt: placed.group.map(|_| facts.extent[1] as f64 / 12_700.0),
        anchor_x_from_margin: matches!(facts.horizontal, "margin" | "column" | "character"),
        anchor_y_from_para: matches!(facts.vertical, "paragraph" | "line"),
        anchor_x_align: facts.align[0].map(str::to_owned),
        anchor_y_align: facts.align[1].map(str::to_owned),
        anchor_x_relative_from: Some(facts.horizontal.into()),
        anchor_y_relative_from: Some(facts.vertical.into()),
        width_pct: relative_width.map(|(fraction, _)| fraction),
        height_pct: relative_height.map(|(fraction, _)| fraction),
        width_relative_from: relative_width.map(|(_, from)| from.to_owned()),
        height_relative_from: relative_height.map(|(_, from)| from.to_owned()),
        behind_doc: facts.behind,
        // Members stack in source order above the group's own layer, as
        // DOCX group members do.
        z_order: facts.z_order.saturating_add(member),
        preset_geometry: shape.preset.map(str::to_owned),
        subpaths: shape.subpaths.clone(),
        subpath_paint: shape.path_paint.clone(),
        adj_values: shape.adjustments.clone(),
        fill,
        stroke: line.map(|line| line.color.clone()),
        stroke_width: line.map_or(0.0, |line| pt(line.width_emu)),
        stroke_dash: line.and_then(|line| line.dash).map(str::to_owned),
        stroke_cap: line.map(|line| line.cap.to_owned()),
        stroke_join: line.map(|line| line.join.to_owned()),
        stroke_miter_limit: line.and_then(|line| line.miter),
        vml_shadow: shape.shadow.clone(),
        stroke_compound: line.and_then(|line| line.compound).map(str::to_owned),
        head_end: line.and_then(|line| end(line.ends[0])),
        tail_end: line.and_then(|line| end(line.ends[1])),
        rotation: placed.rotation,
        flip_h: placed.flip[0],
        // The text of a vertically flipped shape follows the DrawingML rule
        // (word-flipped-shape-text); no control shows it for this format.
        flip_v: placed.flip[1],
        // MS-ODRAW 2.3.21.15 fFitShapeToText grows the shape to its text
        // (DrawingML spAutoFit). Otherwise the box is fixed and Word clips
        // overflowing text, as DrawingML noAutofit does: the Word PDF of a DOC
        // banner textbox omits the paragraph that overflows the shape.
        text_autofit: text.map(|text| if text.fit_shape { "sp" } else { "none" }.to_owned()),
        // WrapText msowrapNone is DrawingML bodyPr wrap="none" (ECMA-376
        // 21.1.2.1.1); square wrapping is that attribute's default.
        text_wrap: text.filter(|text| text.no_wrap).map(|_| "none".to_owned()),
        text_vert: text.and_then(|text| text.vertical).map(str::to_owned),
        text_inset_l: text.map_or(0.0, |text| pt(text.insets[0])),
        text_inset_t: text.map_or(0.0, |text| pt(text.insets[1])),
        text_inset_r: text.map_or(0.0, |text| pt(text.insets[2])),
        text_inset_b: text.map_or(0.0, |text| pt(text.insets[3])),
        wrap_mode: Some(wrap_mode(facts.wrapping).into()),
        dist_top: pt(facts.distances[1]),
        dist_bottom: pt(facts.distances[3]),
        dist_left: pt(facts.distances[0]),
        dist_right: pt(facts.distances[2]),
        wrap_side: has_wrap_side(facts.wrapping).then(|| facts.side.into()),
        anchor_acquisition: Some(acquisition),
        text_path: shape
            .geometry_text
            .as_ref()
            .map(|text| docx_model::TextPath {
                string: text.string.clone(),
                font_family: text.font.clone(),
                bold: text.bold,
                italic: text.italic,
                vml: docx_model::VmlTextPathFacts {
                    text_path_ok: Some(text.allowed),
                    on: Some(text.on),
                    fit_shape: Some(text.fit_shape),
                    fit_path: Some(text.fit_path),
                    trim: Some(text.trim),
                    x_scale: Some(text.x_scale),
                    font_size_pt: Some(text.size_pt),
                },
            }),
        ..ShapeRun::default()
    };
    let mut total = Payload(std::mem::size_of::<ShapeRun>());
    total.add(run.adj_values.capacity() * std::mem::size_of::<Option<f64>>())?;
    for path in &run.subpaths {
        total.add(
            std::mem::size_of::<Vec<PathCmd>>() + path.capacity() * std::mem::size_of::<PathCmd>(),
        )?;
    }
    for paint in &run.subpath_paint {
        total
            .add(std::mem::size_of_val(paint) + paint.fill.as_ref().map_or(0, String::capacity))?;
    }
    let ends = |end: &Option<LineEnd>| {
        end.as_ref().map_or(0, |end| {
            end.r#type.capacity() + end.w.capacity() + end.len.capacity()
        })
    };
    total.add(ends(&run.head_end) + ends(&run.tail_end))?;
    if let Some(ShapeFill::Image {
        mime_type, tile, ..
    }) = &run.fill
    {
        total.add(mime_type.capacity())?;
        if let Some(tile) = tile {
            total.add(
                std::mem::size_of::<ooxml_common::fill::TileInfo>()
                    + tile.flip.as_ref().map_or(0, String::capacity)
                    + tile.algn.as_ref().map_or(0, String::capacity),
            )?;
        }
    }
    if let Some(ShapeFill::Pattern { fg, bg, .. }) = &run.fill {
        total.add(fg.capacity() + bg.capacity())?;
    }
    if let Some(text) = &run.text_path {
        total
            .add(text.string.capacity() + text.font_family.as_ref().map_or(0, String::capacity))?;
    }
    if let Some(shadow) = &run.vml_shadow {
        total.add(shadow.kind.capacity() + shadow.color.capacity() + shadow.color2.capacity())?;
    }
    if let Some(ShapeFill::Gradient { path, .. }) = &run.fill {
        total.add(path.as_ref().map_or(0, String::capacity))?;
    }
    if let Some(ShapeFill::Gradient { stops, .. }) = &run.fill {
        total.add(stops.capacity() * std::mem::size_of::<docx_model::GradientStop>())?;
        for stop in stops {
            total.add(stop.color.capacity())?;
        }
    }
    total.strings([
        run.anchor_x_align.as_ref(),
        run.anchor_y_align.as_ref(),
        run.anchor_x_relative_from.as_ref(),
        run.anchor_y_relative_from.as_ref(),
        run.width_relative_from.as_ref(),
        run.height_relative_from.as_ref(),
        run.preset_geometry.as_ref(),
        run.fill.as_ref().map(|fill| match fill {
            ShapeFill::Solid { color } => color,
            ShapeFill::Image { image_path, .. } => image_path,
            ShapeFill::Gradient { grad_type, .. } => grad_type,
            ShapeFill::Pattern { preset, .. } => preset,
        }),
        run.stroke.as_ref(),
        run.stroke_dash.as_ref(),
        run.stroke_compound.as_ref(),
        run.stroke_cap.as_ref(),
        run.stroke_join.as_ref(),
        run.text_autofit.as_ref(),
        run.wrap_mode.as_ref(),
        run.wrap_side.as_ref(),
    ])?;
    total.acquisition(run.anchor_acquisition.as_ref().expect("shape acquisition"))?;
    *remaining_bytes = remaining_bytes
        .checked_sub(total.0)
        .ok_or("OUTPUT_TOO_LARGE")?;
    let run = if facts.inline && placed.group.is_none() {
        // ECMA-376 20.4.2.8 wp:inline: the shape takes part in line flow at
        // its extent, with no anchor, wrap or stacking facts.
        ShapeRun {
            inline: true,
            inline_object_origin: inline_origin(facts),
            inline_effect_extent: inline_turned_extent(
                [run.width_pt, run.height_pt],
                facts.rotation,
            ),
            anchor_x_pt: 0.0,
            anchor_y_pt: 0.0,
            anchor_x_from_margin: false,
            anchor_y_from_para: false,
            anchor_x_relative_from: None,
            anchor_y_relative_from: None,
            behind_doc: false,
            z_order: 0,
            wrap_mode: None,
            wrap_side: None,
            dist_top: 0.0,
            dist_bottom: 0.0,
            dist_left: 0.0,
            dist_right: 0.0,
            anchor_acquisition: None,
            ..run
        }
    } else {
        run
    };
    Ok(DirectFloatingShape {
        shape: run,
        text: text.map(|text| text.index),
        spid,
    })
}

/// The line box of a turned pseudo-inline drawing is its anchor rectangle,
/// which `oriented` exchanged for the unrotated frame. That is the box of a
/// turned `wp:inline`, as which Word's own DOCX writes such a drawing.
fn inline_origin(facts: &ResolvedDrawing) -> Option<docx_model::InlineObjectOrigin> {
    (facts.rotation != 0.0).then_some(docx_model::InlineObjectOrigin::DrawingMl)
}

/// The room (left, top, right, bottom) a turned pseudo-inline drawing takes in
/// its line beyond its line box. Word lays such a line out at the turned
/// bounds: its PDF of its own DOC with a picture turned by 30 degrees agrees
/// within 1.2 pt in width and 0.3 pt in height. The file states no room.
fn inline_turned_extent(unturned: [f64; 2], rotation: f64) -> Option<[f64; 4]> {
    let (line_box, _) = super::oriented([0.0, 0.0, unturned[0], unturned[1]], rotation, [false; 2]);
    let [x, y] = super::turned_margins([line_box[2], line_box[3]], rotation).map(|margin| {
        if margin < 0.001 {
            0.0
        } else {
            margin
        }
    });
    (x > 0.0 || y > 0.0).then_some([x, y, x, y])
}

/// The passive BLIP reader admits PNG/JPEG rasters and validated EMF/WMF
/// metafiles (MS-ODRAW 2.2.24-25/31). They use the same extension-to-MIME
/// mapping as DOCX media parts (`image/emf`, `image/wmf`), so the shared
/// content-sniffing metafile players render them; no DOC-specific paint path.
fn mime(extension: &str) -> Result<&'static str, String> {
    match extension {
        "png" | "jpg" | "gif" | "emf" | "wmf" | "tiff" => {
            Ok(ooxml_common::blip::mime_from_ext(extension))
        }
        _ => Err(unsupported(
            "direct DOC model supports only PNG/JPEG/GIF/TIFF/EMF/WMF floating pictures",
        )),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::officeart::raster::Image;
    use std::{borrow::Cow, collections::BTreeMap};

    fn selected_store() -> Store<'static> {
        Store {
            parts: Default::default(),
            entries: Vec::new(),
            word: &[],
            table: &[],
            clx: &[],
            group_read: false,
            header_container: None,
            textboxes: [None, None],
            images: BTreeMap::from([(
                7,
                Some(Image {
                    bytes: Cow::Borrowed(b"png"),
                    extension: "png",
                }),
            )]),
            raster: crate::officeart::raster::Raster::Advertised,
            budget: 0,
            remaining_bytes: 0,
            occurrences: 0,
            selected_images: std::collections::BTreeSet::from([7]),
            omitted: false,
        }
    }

    /// Word's PDFs of an arc and of type 42 callouts: the arc has its line on
    /// the curve only, and text keeps clear of the leader outside the box.
    #[test]
    fn paths_with_paint_and_leaders_outside_the_box_reach_the_model() {
        use shape::tests::{container, read};
        let drawing = ResolvedDrawing {
            content: Content::Group(Vec::new()),
            inline: false,
            shape_id: 1,
            extent: [127_000, 254_000],
            flip: [false; 2],
            rotation: 0.0,
            x_emu: 0,
            y_emu: 0,
            horizontal: "page",
            vertical: "paragraph",
            align: [None; 2],
            wrapping: 2,
            side: "bothSides",
            behind: false,
            locked: false,
            distances: [0; 4],
            in_cell: true,
            overlap: true,
            z_order: 0,
            occurrence: 0,
            wrap_polygon: None,
        };
        let project = |facts: &shape::Facts, rotation, flip, group| {
            let placed = Placed {
                frame: [0.0, 0.0, 127_000.0, 254_000.0],
                rotation,
                flip,
                group,
            };
            let mut budget = 1 << 20;
            direct_shape(None, &drawing, facts, &placed, 1, "s", &mut budget)
                .unwrap()
                .shape
        };
        let arc = read(19, 0xa00, &container(&[], &[], &[]), [127_000, 254_000]).unwrap();
        let shape = project(&arc, 0.0, [false; 2], None);
        let strokes: Vec<_> = shape
            .subpath_paint
            .iter()
            .map(|paint| paint.stroke)
            .collect();
        assert_eq!(strokes, [false, true]);

        // The tip is half a width right of the box and a quarter below it.
        let adjust = [(0x147, 32_400), (0x148, 27_000)];
        let callout = read(42, 0xa00, &container(&adjust, &[], &[]), [127_000, 254_000]).unwrap();
        let clear = |rotation, flip, group| {
            let edges = project(&callout, rotation, flip, group)
                .anchor_acquisition
                .unwrap()
                .parent_effect_extent;
            [edges.left_pt, edges.top_pt, edges.right_pt, edges.bottom_pt]
                .map(|edge| edge.unwrap_or(0.0).round())
        };
        let default_left = clear(0.0, [false; 2], None)[0];
        assert_eq!(clear(0.0, [false; 2], None), [default_left, 0.0, 5.0, 5.0]);
        assert_eq!(clear(0.0, [true; 2], None), [5.0, 5.0, default_left, 0.0]);
        assert_eq!(clear(90.0, [false; 2], None), [0.0; 4]);

        // The outline (0.75 pt by default) adds to the wrap box alone.
        let wrap = |facts: &shape::Facts, rotation| {
            let acquisition = project(facts, rotation, [false; 2], None).anchor_acquisition;
            let edges = acquisition.unwrap().wrap.effect_extent?;
            Some([
                edges.left_pt?,
                edges.top_pt?,
                edges.right_pt?,
                edges.bottom_pt?,
            ])
        };
        let outlined = read(1, 0xa00, &container(&[], &[], &[]), [127_000, 254_000]).unwrap();
        assert_eq!(wrap(&outlined, 0.0), Some([0.75; 4]));
        assert_eq!(wrap(&outlined, 90.0), None);
        let off = [(0x1ff, 0x0008_0000)];
        let bare = read(1, 0xa00, &container(&off, &[], &[]), [127_000, 254_000]).unwrap();
        assert!(bare.line.is_none());
        assert_eq!(wrap(&bare, 0.0), None);
        let sum = wrap(&callout, 0.0).unwrap();
        assert!((sum[3] - 5.75).abs() < 0.01, "{sum:?}");
    }

    /// Word's PDFs of DOC text boxes with outlines of 0 to 6 pt.
    #[test]
    fn an_outline_widens_the_box_that_text_wraps_around() {
        let points = |width_pt: f64| {
            outline_clearance((width_pt * 12_700.0) as u32).map(|emu| f64::from(emu) / 12_700.0)
        };
        for (width, side) in [
            (0.25, 0.75),
            (0.75, 0.75),
            (1.5, 0.75),
            (2.25, 1.5),
            (3.0, 1.5),
            (4.5, 2.25),
            (6.0, 3.0),
        ] {
            assert_eq!(points(width)[0], side, "{width}");
            assert_eq!(points(width)[2], side, "{width}");
        }
        for (width, above) in [(0.5, 0.75), (3.0, 1.875), (6.0, 3.375)] {
            assert!((points(width)[1] - above).abs() < 0.001, "{width}");
            assert!((points(width)[3] - above).abs() < 0.001, "{width}");
        }
    }

    #[test]
    fn floating_finalization_keeps_only_live_keys_and_rejects_dangling_keys() {
        let mut resources = Vec::new();
        let mut budget = 4096;
        let before = budget;
        selected_store()
            .append_referenced_direct_resources(&mut resources, &[], &mut budget)
            .unwrap();
        assert!(resources.is_empty());
        assert_eq!(budget, before);

        for key in ["legacy-doc/float/8", "legacy-doc/float/07"] {
            let mut resources = Vec::new();
            let mut budget = 4096;
            assert!(selected_store()
                .append_referenced_direct_resources(&mut resources, &[key], &mut budget)
                .is_err());
            assert!(resources.is_empty());
        }

        let mut resources = Vec::new();
        selected_store()
            .append_referenced_direct_resources(
                &mut resources,
                &["legacy-doc/float/7"],
                &mut budget,
            )
            .unwrap();
        assert_eq!(resources.len(), 1);
        assert_eq!(resources[0].key, "legacy-doc/float/7");
    }
}
