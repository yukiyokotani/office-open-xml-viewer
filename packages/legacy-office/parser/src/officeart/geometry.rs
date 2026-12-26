//! Explicit OfficeArt paths, independent of the source Office application.
//! MS-ODRAW 2.2.51/53-55, 2.3.6.1-9, 2.4.9/30-31, decoded into the path
//! commands of ECMA-376 20.1.9.6-8/13-16 custom geometry.
use super::unsupported;

#[derive(Clone, Copy)]
pub(crate) struct GeometryStorage<T> {
    bounds: [Option<i32>; 4],
    path: Option<u32>,
    vertices: Option<T>,
    segments: Option<T>,
}
pub(crate) type Geometry<'a> = GeometryStorage<&'a [u8]>;
#[cfg(any(test, feature = "direct-ppt"))]
pub(crate) type SpannedGeometry = GeometryStorage<super::ByteSpan>;

impl<T> Default for GeometryStorage<T> {
    fn default() -> Self {
        Self {
            bounds: [None; 4],
            path: None,
            vertices: None,
            segments: None,
        }
    }
}

impl<T: Default + Clone> GeometryStorage<T> {
    pub fn scalar(&mut self, id: u16, value: u32) -> Result<(), String> {
        match id {
            0x140..=0x143 => self.bounds[usize::from(id - 0x140)] = Some(value as i32),
            0x144 => self.path = Some(value),
            0x145 | 0x146 => {
                if value != 0 {
                    return Err(unsupported("nonzero scalar OfficeArt geometry array"));
                }
                if id == 0x145 {
                    self.vertices = Some(T::default());
                } else {
                    self.segments = Some(T::default());
                }
            }
            _ => {}
        }
        Ok(())
    }
    pub fn complex(&mut self, id: u16, data: T) {
        match id {
            0x145 => self.vertices = Some(data),
            0x146 => self.segments = Some(data),
            _ => {}
        }
    }
    /// OfficeArt property inheritance preserves explicit empty arrays as resets.
    /// Borrowed arrays never expand until a visible destination needs the path.
    #[cfg(any(test, feature = "direct-ppt"))]
    pub fn inherit(&self, parent: &Self) -> Self {
        Self {
            bounds: std::array::from_fn(|i| self.bounds[i].or(parent.bounds[i])),
            path: self.path.or(parent.path),
            vertices: self.vertices.as_ref().or(parent.vertices.as_ref()).cloned(),
            segments: self.segments.as_ref().or(parent.segments.as_ref()).cloned(),
        }
    }
}

#[cfg(any(test, feature = "direct-ppt"))]
impl SpannedGeometry {
    /// Materialize only borrowed views over the owning session's immutable
    /// backing. Bounds/inheritance/path decoding are shared with borrowed users;
    /// retaining or inheriting this metadata never copies or expands arrays.
    pub fn view<'a>(&self, backing: &'a [u8]) -> Result<Geometry<'a>, String> {
        Ok(Geometry {
            bounds: self.bounds,
            path: self.path,
            vertices: self
                .vertices
                .as_ref()
                .map(|span| span.view(backing))
                .transpose()?,
            segments: self
                .segments
                .as_ref()
                .map(|span| span.view(backing))
                .transpose()?,
        })
    }
}

impl Geometry<'_> {
    /// Borrow source arrays until a visible shape needs them. Expanded point and
    /// segment work is charged per occurrence, including repeated master layers.
    pub fn decode(&self, budget: &mut usize) -> Result<Option<Decoded>, String> {
        let Some(vertices) = self.vertices.filter(|v| !v.is_empty()) else {
            return Ok(None);
        };
        let (count, size, bytes) = array(vertices)?;
        // MS-ODRAW 2.2.51: an array of 0xFFF0 stores each element truncated.
        // For a POINT that is the low half of either coordinate, and the rest
        // is zero: PowerPoint stores a path that has a negative coordinate in
        // full.
        if !matches!(size, 4 | 8) || count == 0 {
            return Ok(None);
        }
        charge(budget, count)?;
        let bounds = [
            self.bounds[0].unwrap_or(0),
            self.bounds[1].unwrap_or(0),
            self.bounds[2].unwrap_or(21600),
            self.bounds[3].unwrap_or(21600),
        ]
        .map(i64::from);
        let dx = bounds[2] - bounds[0];
        let dy = bounds[3] - bounds[1];
        // LibreOffice declares a space without an extent for a shape without
        // a type. PowerPoint and Excel then measure the path in EMU: their
        // PDFs draw literal coordinates at that size. A path of guide
        // formulas, which LibreOffice states in hundreds or thousands of
        // units, is a speck below a point there; it is left out.
        let emu = dx == 0 && dy == 0;
        let mut points = Vec::with_capacity(count);
        let mut guided = Vec::new();
        let coordinate = |bytes: &[u8]| {
            let mut value = [0; 4];
            value[..bytes.len()].copy_from_slice(bytes);
            u32::from_le_bytes(value)
        };
        for point in bytes.chunks_exact(size) {
            let x = coordinate(&point[..size / 2]);
            let y = coordinate(&point[size / 2..]);
            if is_guide(x) || is_guide(y) {
                if !emu {
                    return Ok(None);
                }
                guided.push(points.len());
                points.push([0, 0]);
                continue;
            }
            let x = i64::from(x as i32) - bounds[0];
            let y = i64::from(y as i32) - bounds[1];
            // A degenerate axis is representable only when all its points are
            // constant. A unit path axis then maps every point to the same zero
            // coordinate; it is not an estimated width or visual scale factor.
            if !emu && ((dx == 0 && x != 0) || (dy == 0 && y != 0)) {
                return Ok(None);
            }
            points.push([
                x * if dx < 0 { -1 } else { 1 },
                y * if dy < 0 { -1 } else { 1 },
            ]);
        }
        let mut result = Decoded {
            width: if emu { 0 } else { dx.abs().max(1) },
            height: if emu { 0 } else { dy.abs().max(1) },
            paths: Vec::new(),
        };
        let mut reader = PathReader {
            points: &points,
            guided: &guided,
            start: 0,
            position: 0,
            current: Path::default(),
            open: false,
            result: &mut result,
        };
        let read = self.read_paths(&mut reader, budget);
        if emu {
            // An outline this reader does not follow is one of guide
            // formulas, such as an arc by two of them.
            if let Err(error) = &read {
                if error.starts_with(crate::rejection::RESOURCE_LIMIT) {
                    return Err(error.clone());
                }
            }
            if !matches!(read, Ok(true)) {
                result.paths.clear();
            }
        } else if !read? || result.paths.is_empty() {
            return Ok(None);
        }
        Ok(Some(result))
    }

    /// Read the segments over the points; `false` for one that is not
    /// followed.
    fn read_paths(
        &self,
        reader: &mut PathReader<'_, '_>,
        budget: &mut usize,
    ) -> Result<bool, String> {
        let segments = self
            .segments
            .filter(|s| !s.is_empty())
            .map(array)
            .transpose()?;
        if let Some((count, size, bytes)) = segments.filter(|(n, _, _)| *n != 0) {
            if size != 2 {
                return Ok(false);
            }
            charge(budget, count)?;
            for bytes in bytes.as_chunks::<2>().0 {
                let word = u16::from_le_bytes(*bytes);
                let count = usize::from(word & 0x1fff);
                match word >> 13 {
                    0 => reader.lines(count)?,
                    1 => reader.curves(count)?,
                    2 if count == 0 => reader.move_to()?,
                    3 if count == 1 => reader.close()?,
                    4 if count == 0 => reader.end(),
                    5 => match ((word >> 8) & 31, word & 255) {
                        (kind @ 3..=6, n) if n != 0 && n % 4 == 0 => {
                            reader.arcs(kind, usize::from(n) / 4)?
                        }
                        (10, 0) => reader.current.fill = false,
                        (11, 0) => reader.current.stroke = false,
                        // Other escapes are not guessed as lines.
                        _ => return Ok(false),
                    },
                    6 => return Ok(false),
                    _ => return Err(unsupported("invalid OfficeArt path segment")),
                }
            }
            if !reader.current.commands.is_empty() {
                return Err(unsupported("OfficeArt complex path lacks end marker"));
            }
        } else {
            match self.path.unwrap_or(1) {
                0..=3 => {
                    reader.move_to()?;
                    let count = reader.points.len() - 1;
                    if self.path.unwrap_or(1) < 2 {
                        reader.lines(count)?;
                    } else {
                        if !count.is_multiple_of(3) {
                            return Err(unsupported("incomplete OfficeArt cubic path"));
                        }
                        reader.curves(count / 3)?;
                    }
                    if self.path.unwrap_or(1) & 1 != 0 {
                        reader.close()?;
                    }
                    reader.end();
                }
                4 => return Err(unsupported("OfficeArt complex path lacks segments")),
                _ => return Err(unsupported("invalid OfficeArt shape path")),
            }
        }
        if reader.position != reader.points.len() {
            return Err(unsupported("unused OfficeArt path vertices"));
        }
        Ok(true)
    }
}

type Point = [i64; 2];
#[derive(Clone, Copy, Debug, PartialEq)]
pub(crate) enum DecodedCommand {
    Move(Point),
    Line(Point),
    Cubic([Point; 3]),
    /// An elliptical arc from the current point, in the angles of an
    /// ECMA-376 20.1.9.3 `arcTo` in degrees: clockwise for a positive sweep.
    Arc {
        wr: f64,
        hr: f64,
        start: f64,
        sweep: f64,
        end: Point,
    },
    Close,
}
struct Path {
    commands: Vec<DecodedCommand>,
    fill: bool,
    stroke: bool,
    has_open_subpath: bool,
    /// The fill flag as authored, before the open-path veto in `end`.
    authored_fill: bool,
}
impl Default for Path {
    fn default() -> Self {
        Self {
            commands: Vec::new(),
            fill: true,
            stroke: true,
            has_open_subpath: false,
            authored_fill: true,
        }
    }
}
pub(crate) struct Decoded {
    /// The extent of the geometry space; 0 for both axes when the paths are
    /// in EMU from the shape's corner. Such a result can have no path left.
    width: i64,
    height: i64,
    paths: Vec<Path>,
}

/// Decoded-path accessors for the direct-model projections.
#[cfg(any(
    test,
    feature = "direct-ppt",
    feature = "direct-doc",
    feature = "direct-xls"
))]
pub(crate) struct DecodedPath<'a> {
    path: &'a Path,
}

#[cfg(any(
    test,
    feature = "direct-ppt",
    feature = "direct-doc",
    feature = "direct-xls"
))]
impl Decoded {
    pub(crate) fn width(&self) -> i64 {
        self.width
    }

    /// The paths are in EMU from the shape's corner (see `width`).
    pub(crate) fn emu(&self) -> bool {
        self.width == 0
    }

    pub(crate) fn height(&self) -> i64 {
        self.height
    }

    pub(crate) fn paths(&self) -> impl ExactSizeIterator<Item = DecodedPath<'_>> {
        self.paths.iter().map(|path| DecodedPath { path })
    }
}

#[cfg(any(
    test,
    feature = "direct-ppt",
    feature = "direct-doc",
    feature = "direct-xls"
))]
impl DecodedPath<'_> {
    #[cfg(any(feature = "direct-ppt", feature = "direct-xls"))]
    pub(crate) fn fill(&self) -> bool {
        self.path.fill
    }

    #[cfg(any(feature = "direct-ppt", feature = "direct-xls"))]
    pub(crate) fn stroke(&self) -> bool {
        self.path.stroke
    }

    /// The fill flag as authored (segment escapes only), before the
    /// PowerPoint open-path veto applied by `fill`.
    #[cfg(any(feature = "direct-ppt", feature = "direct-xls"))]
    pub(crate) fn authored_fill(&self) -> bool {
        self.path.authored_fill
    }

    pub(crate) fn commands(&self) -> impl ExactSizeIterator<Item = DecodedCommand> + '_ {
        self.path.commands.iter().copied()
    }
}
struct PathReader<'a, 'b> {
    points: &'a [Point],
    /// Indices of the points that guide formulas place.
    guided: &'a [usize],
    /// The first point of the current path.
    start: usize,
    position: usize,
    current: Path,
    open: bool,
    result: &'b mut Decoded,
}
impl PathReader<'_, '_> {
    fn point(&mut self) -> Result<Point, String> {
        let point = *self
            .points
            .get(self.position)
            .ok_or_else(|| unsupported("OfficeArt path vertex underflow"))?;
        self.position += 1;
        Ok(point)
    }
    fn uses_guides(&self, points: std::ops::Range<usize>) -> bool {
        let first = self.guided.partition_point(|index| *index < points.start);
        self.guided
            .get(first)
            .is_some_and(|index| *index < points.end)
    }
    fn move_to(&mut self) -> Result<(), String> {
        self.current.has_open_subpath |= self.open;
        let point = self.point()?;
        self.current.commands.push(DecodedCommand::Move(point));
        self.open = true;
        Ok(())
    }
    fn lines(&mut self, count: usize) -> Result<(), String> {
        if !self.open {
            return Err(unsupported("OfficeArt line without current point"));
        }
        for _ in 0..count {
            let point = self.point()?;
            self.current.commands.push(DecodedCommand::Line(point));
        }
        Ok(())
    }
    fn curves(&mut self, count: usize) -> Result<(), String> {
        if !self.open {
            return Err(unsupported("OfficeArt curve without current point"));
        }
        for _ in 0..count {
            let points = [self.point()?, self.point()?, self.point()?];
            self.current.commands.push(DecodedCommand::Cubic(points));
        }
        Ok(())
    }
    /// MS-ODRAW 2.4.31 ArcTo (3), Arc (4), ClockwiseArcTo (5) and
    /// ClockwiseArc (6): the corners of the ellipse's box, then a point in the
    /// direction of the arc's start and one in that of its end.
    fn arcs(&mut self, kind: u16, count: usize) -> Result<(), String> {
        for _ in 0..count {
            let [tl, br, start, end] = [self.point()?, self.point()?, self.point()?, self.point()?];
            let (dx, dy) = (br[0] - tl[0], br[1] - tl[1]);
            if dx <= 0 || dy <= 0 {
                return Err(unsupported("OfficeArt arc without an ellipse"));
            }
            let (wr, hr) = (dx as f64 / 2.0, dy as f64 / 2.0);
            let (cx, cy) = (tl[0] as f64 + wr, tl[1] as f64 + hr);
            let near = |a: i64, b: f64, by: f64| (a as f64 - b).abs() <= by;
            // The stored points are whole units: one within half a unit of an
            // axis of the ellipse is on it.
            let angle = |[x, y]: Point| -> f64 {
                if near(x, cx, 0.5) && !near(y, cy, 0.5) {
                    if (y as f64) < cy {
                        270.0
                    } else {
                        90.0
                    }
                } else if near(y, cy, 0.5) && !near(x, cx, 0.5) {
                    if (x as f64) < cx {
                        180.0
                    } else {
                        0.0
                    }
                } else {
                    ((y as f64 - cy) / hr)
                        .atan2((x as f64 - cx) / wr)
                        .to_degrees()
                }
            };
            // The point of the ellipse in that direction, which Office stores.
            let on_ellipse = |point: Point, angle: f64| -> Point {
                let (sin, cos) = angle.to_radians().sin_cos();
                let (x, y) = (cx + wr * cos, cy + hr * sin);
                if near(point[0], x, 1.0) && near(point[1], y, 1.0) {
                    point
                } else {
                    [x.round() as i64, y.round() as i64]
                }
            };
            let (from, to) = (angle(start), angle(end));
            let (start, end) = (on_ellipse(start, from), on_ellipse(end, to));
            // One direction for both ends is the whole ellipse.
            let sweep = if kind >= 5 {
                360.0 - (from - to).rem_euclid(360.0)
            } else {
                (to - from).rem_euclid(360.0) - 360.0
            };
            let current = self
                .current
                .commands
                .iter()
                .rev()
                .find_map(|command| match command {
                    DecodedCommand::Move(p) | DecodedCommand::Line(p) => Some(*p),
                    DecodedCommand::Cubic(points) => Some(points[2]),
                    DecodedCommand::Arc { end, .. } => Some(*end),
                    DecodedCommand::Close => None,
                });
            if !self.open || matches!(kind, 4 | 6) {
                self.current.has_open_subpath |= self.open;
                self.current.commands.push(DecodedCommand::Move(start));
                self.open = true;
            } else if current != Some(start) {
                self.current.commands.push(DecodedCommand::Line(start));
            }
            self.current.commands.push(DecodedCommand::Arc {
                wr,
                hr,
                start: from,
                sweep,
                end,
            });
        }
        Ok(())
    }
    fn close(&mut self) -> Result<(), String> {
        if !self.open {
            return Err(unsupported("OfficeArt close without current subpath"));
        }
        self.current.commands.push(DecodedCommand::Close);
        self.open = false;
        Ok(())
    }
    fn end(&mut self) {
        let points = self.start..self.position;
        self.start = self.position;
        if self.uses_guides(points) {
            crate::rejection::skipped("OfficeArt path of guide formulas");
        } else if !self.current.commands.is_empty() {
            self.current.authored_fill = self.current.fill;
            self.current.fill &= !self.open && !self.current.has_open_subpath;
            self.result.paths.push(std::mem::take(&mut self.current));
        }
        self.current = Path::default();
        self.open = false;
    }
}
/// MS-ODRAW 2.3.6.6 pVertices: a coordinate of this range names a guide of pGuides.
fn is_guide(value: u32) -> bool {
    (0x8000_0000..=0x8000_007f).contains(&value)
}
fn charge(budget: &mut usize, count: usize) -> Result<(), String> {
    *budget = budget
        .checked_sub(count)
        .ok_or_else(|| crate::rejection::resource("OfficeArt geometry work budget exceeded"))?;
    Ok(())
}
fn array(bytes: &[u8]) -> Result<(usize, usize, &[u8]), String> {
    if bytes.len() < 6 {
        return Err(unsupported("truncated OfficeArt geometry array"));
    }
    let n = usize::from(u16::from_le_bytes(bytes[..2].try_into().unwrap()));
    let alloc = usize::from(u16::from_le_bytes(bytes[2..4].try_into().unwrap()));
    let size = u16::from_le_bytes(bytes[4..6].try_into().unwrap());
    let size = if size == 0xfff0 { 4 } else { usize::from(size) };
    if alloc < n || size == 0 || bytes.len() != 6 + n * size {
        return Err(unsupported("invalid OfficeArt geometry array dimensions"));
    }
    Ok((n, size, &bytes[6..]))
}
impl Decoded {
    /// The (authored fill, stroke) flags shared by every path, if they agree.
    /// A host whose application fills open paths (DrawingML closes them
    /// implicitly for fill) uses the authored fill, not the open-path veto.
    #[cfg(feature = "direct-doc")]
    pub fn uniform_authored_paint(&self) -> Option<(bool, bool)> {
        let first = self.paths.first()?;
        self.paths
            .iter()
            .all(|p| p.authored_fill == first.authored_fill && p.stroke == first.stroke)
            .then_some((first.authored_fill, first.stroke))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn spanned_geometry_reuses_decode_after_move_and_preserves_empty_reset() {
        let bytes = vertices(&[[10, 20], [30, 40]]);
        let mut parent = SpannedGeometry::default();
        parent.complex(
            0x145,
            super::super::ByteSpan::new(0..bytes.len(), bytes.len(), "geometry").unwrap(),
        );
        let moved = bytes;
        let mut inherited = SpannedGeometry::default().inherit(&parent);
        let mut work = 100;
        let decoded = inherited
            .view(&moved)
            .unwrap()
            .decode(&mut work)
            .unwrap()
            .unwrap();
        assert_eq!(work, 98);
        // The original decoder remains the sole geometry interpretation.
        let expected = geometry(&moved, None).decode(&mut 100).unwrap().unwrap();
        assert_eq!(describe(&decoded), describe(&expected));
        inherited.scalar(0x145, 0).unwrap();
        assert!(inherited
            .inherit(&parent)
            .view(&moved)
            .unwrap()
            .decode(&mut 0)
            .unwrap()
            .is_none());
        assert!(parent.view(&moved[..moved.len() - 1]).is_err());
    }
    fn array_bytes(size: u16, bytes: Vec<u8>) -> Vec<u8> {
        let n = (bytes.len() / usize::from(size)) as u16;
        [
            n.to_le_bytes().to_vec(),
            n.to_le_bytes().to_vec(),
            size.to_le_bytes().to_vec(),
            bytes,
        ]
        .concat()
    }
    fn vertices(points: &[[i32; 2]]) -> Vec<u8> {
        array_bytes(
            8,
            points
                .iter()
                .flatten()
                .flat_map(|v| v.to_le_bytes())
                .collect(),
        )
    }
    fn segments(words: &[u16]) -> Vec<u8> {
        array_bytes(2, words.iter().flat_map(|v| v.to_le_bytes()).collect())
    }
    fn geometry<'a>(v: &'a [u8], s: Option<&'a [u8]>) -> Geometry<'a> {
        Geometry {
            vertices: Some(v),
            segments: s,
            ..Geometry::default()
        }
    }
    /// The decoded path: `w=W h=H`, then per path its fill/stroke flags and
    /// commands (M/L move and line, C cubic, Z close) with their points.
    fn describe(d: &Decoded) -> String {
        let mut out = format!("w={} h={}", d.width, d.height);
        for path in &d.paths {
            out.push_str(&format!(" | fill={} stroke={}:", path.fill, path.stroke));
            for command in &path.commands {
                match command {
                    DecodedCommand::Move([x, y]) => out.push_str(&format!(" M({x},{y})")),
                    DecodedCommand::Line([x, y]) => out.push_str(&format!(" L({x},{y})")),
                    DecodedCommand::Cubic(points) => {
                        out.push_str(" C");
                        for [x, y] in points {
                            out.push_str(&format!("({x},{y})"));
                        }
                    }
                    DecodedCommand::Close => out.push_str(" Z"),
                    DecodedCommand::Arc {
                        wr,
                        hr,
                        start,
                        sweep,
                        ..
                    } => out.push_str(&format!(" A{wr},{hr},{start:.1},{sweep:.1}")),
                }
            }
        }
        out
    }

    /// (fill, stroke) of each decoded path.
    fn flags(d: &Decoded) -> Vec<(bool, bool)> {
        d.paths
            .iter()
            .map(|path| (path.fill, path.stroke))
            .collect()
    }
    #[test]
    fn explicit_cubic_geometry_translates_its_signed_coordinate_space() {
        let v = vertices(&[[-20, 10], [-10, 20], [30, 40], [60, 70], [-20, 10]]);
        let s = segments(&[0x4000, 0x2001, 1, 0x6001, 0x8000]);
        let mut g = geometry(&v, Some(&s));
        for (id, value) in [(0x140, -20i32), (0x141, 10), (0x142, 80), (0x143, 110)] {
            g.scalar(id, value as u32).unwrap();
        }
        // A nonempty segment list overrides shapePath, including an unused value.
        g.scalar(0x144, 99).unwrap();
        let d = g.decode(&mut 100).unwrap().unwrap();
        assert_eq!(
            describe(&d),
            "w=100 h=100 | fill=true stroke=true: M(0,0) C(10,10)(50,30)(80,60) L(0,0) Z"
        );
        assert_eq!(flags(&d), [(true, true)]);
    }
    #[test]
    fn absent_or_empty_segments_use_the_declared_polygon_or_curve_path() {
        let v = vertices(&[[0, 0], [1, 2], [3, 4], [5, 6]]);
        let empty = segments(&[]);
        for s in [None, Some(empty.as_slice())] {
            for path in 0..4 {
                let mut g = geometry(&v, s);
                g.scalar(0x144, path).unwrap();
                let d = g.decode(&mut 100).unwrap().unwrap();
                let out = describe(&d);
                assert_eq!(out.contains(" C("), path >= 2);
                assert_eq!(out.ends_with(" Z"), path & 1 != 0);
                assert_eq!(flags(&d), [(path & 1 != 0, true)]);
            }
        }
        let mut g = geometry(&v, None);
        g.scalar(0x144, 4).unwrap();
        assert!(g.decode(&mut 100).is_err());
    }
    #[test]
    fn paint_escapes_and_path_ends_preserve_separate_path_policy() {
        let v = vertices(&[[0, 0], [10, 0], [0, 0], [0, 10]]);
        let s = segments(&[
            0x4000, 1, 0x6001, 0xaa00, 0x8000, 0x4000, 1, 0x6001, 0xab00, 0x8000,
        ]);
        let d = geometry(&v, Some(&s)).decode(&mut 100).unwrap().unwrap();
        assert_eq!(flags(&d), [(false, true), (true, false)]);
    }
    #[test]
    fn rejects_truncated_arrays_and_inconsistent_allocation_headers() {
        let v = vertices(&[[0, 0], [1, 1]]);
        for n in 0..v.len() {
            if n == 0 {
                continue;
            }
            assert!(
                geometry(&v[..n], None).decode(&mut 100).is_err(),
                "length {n}"
            );
        }
        let mut bad = v.clone();
        bad[2..4].copy_from_slice(&1u16.to_le_bytes());
        assert!(geometry(&bad, None).decode(&mut 100).is_err());
        let mut bad = v.clone();
        bad[4..6].fill(0);
        assert!(geometry(&bad, None).decode(&mut 100).is_err());
        let mut bad = v.clone();
        bad.push(0);
        assert!(geometry(&bad, None).decode(&mut 100).is_err());
    }
    #[test]
    fn compact_points_store_the_low_half_of_each_coordinate() {
        let mut compact = array_bytes(4, vec![0, 0, 12, 0, 6, 0, 0x40, 0x9c]);
        compact[4..6].copy_from_slice(&0xfff0u16.to_le_bytes());
        let d = geometry(&compact, None).decode(&mut 100).unwrap().unwrap();
        assert_eq!(
            describe(&d),
            "w=21600 h=21600 | fill=true stroke=true: M(0,12) L(6,40000) Z"
        );
    }
    #[test]
    fn guides_are_not_guessed() {
        let guide = vertices(&[[i32::MIN, 0]]);
        assert!(geometry(&guide, None).decode(&mut 100).unwrap().is_none());
        let v = vertices(&[[0, 0]]);
        let arc = segments(&[0x4000, 0xa304, 0x8000]);
        assert!(geometry(&v, Some(&arc)).decode(&mut 100).is_err());
    }
    #[test]
    fn a_space_without_an_extent_is_in_emu_and_drops_guide_paths() {
        let v = vertices(&[[0, 0], [i32::MIN, 0], [0, 0], [900, 0], [900, 600]]);
        let s = segments(&[0x4000, 1, 0x6001, 0x8000, 0x4000, 2, 0x6001, 0xab00, 0x8000]);
        let mut g = geometry(&v, Some(&s));
        g.bounds = [Some(0); 4];
        let d = g.decode(&mut 100).unwrap().unwrap();
        assert!(d.emu());
        assert_eq!(
            describe(&d),
            "w=0 h=0 | fill=true stroke=false: M(0,0) L(900,0) L(900,600) Z"
        );
        // An arc by guide formulas.
        let v = vertices(&[[0, 0], [20, 20], [i32::MIN, 0], [i32::MIN, 1]]);
        let s = segments(&[0xa304, 0x6001, 0x8000]);
        let mut g = geometry(&v, Some(&s));
        assert!(!matches!(g.decode(&mut 100), Ok(Some(_))));
        g.bounds = [Some(0); 4];
        assert_eq!(g.decode(&mut 100).unwrap().unwrap().paths().len(), 0);
        assert!(g.decode(&mut 4).is_err());
        let guide = vertices(&[[0, 0], [5, i32::MIN + 0x7f]]);
        let mut g = geometry(&guide, None);
        g.bounds = [Some(0); 4];
        assert_eq!(g.decode(&mut 100).unwrap().unwrap().paths().len(), 0);
    }
    #[test]
    fn arc_escapes_follow_the_ellipse_of_their_box() {
        let draw = |points: &[[i32; 2]], words: &[u16]| {
            let (v, s) = (vertices(points), segments(words));
            let mut g = geometry(&v, Some(&s));
            g.scalar(0x142, 100).unwrap();
            g.scalar(0x143, 100).unwrap();
            let d = g.decode(&mut 100).unwrap().unwrap();
            let out = describe(&d);
            out.split_once(": ").unwrap().1.to_string()
        };
        let quarter = [[10, 0], [0, 0], [20, 20], [10, 0], [0, 10], [10, 0]];
        assert_eq!(
            draw(&quarter, &[0x4000, 0xa304, 1, 0x6001, 0x8000]),
            "M(10,0) A10,10,270.0,-90.0 L(10,0) Z"
        );
        // Clockwise the other way round, over a box of odd size.
        let odd = [[10, 0], [0, 0], [21, 21], [10, 0], [0, 10], [10, 0]];
        assert_eq!(
            draw(&odd, &[0x4000, 0xa504, 1, 0x6001, 0x8000]),
            "M(10,0) A10.5,10.5,270.0,270.0 L(10,0) Z"
        );
        // Ends off the axes; the start is a direction, not a point of the
        // ellipse, and a line leads to its place on it.
        let any = [[0, 0], [0, 0], [40, 20], [40, 20], [6, 3]];
        assert_eq!(
            draw(&any, &[0x4000, 0xa304, 0x8000]),
            "M(0,0) L(34,17) A20,10,45.0,-180.0"
        );
        // Arc and ClockwiseArc start a path of their own.
        assert_eq!(
            draw(&any, &[0x4000, 0xa604, 0x8000]),
            "M(0,0) M(34,17) A20,10,45.0,180.0"
        );
        // The whole ellipse.
        let whole = [[0, 0], [40, 20], [40, 10], [40, 10]];
        assert_eq!(
            draw(&whole, &[0xa504, 0x6001, 0x8000]),
            "M(40,10) A20,10,0.0,360.0 Z"
        );
    }
    #[test]
    fn rejects_vertex_underflow_unused_points_and_malformed_segment_state() {
        let v = vertices(&[[0, 0], [1, 1]]);
        for words in [
            &[0x4000, 0x2001, 0x8000][..],
            &[0x4000, 0x8000],
            &[1, 0x8000],
            &[0x4001, 1, 0x8000],
            &[0x4000, 1, 0x6000, 0x8000],
            &[0x4000, 1],
            &[0x4000, 1, 0x8001],
            &[0xe000],
        ] {
            let s = segments(words);
            assert!(
                geometry(&v, Some(&s)).decode(&mut 100).is_err(),
                "{words:?}"
            );
        }
    }
    #[test]
    fn degenerate_axes_and_reversed_bounds_are_exact_not_estimated() {
        let v = vertices(&[[10, 20], [10, 40]]);
        let mut g = geometry(&v, None);
        g.bounds = [Some(10), Some(40), Some(10), Some(20)];
        g.path = Some(0);
        let out = describe(&g.decode(&mut 100).unwrap().unwrap());
        assert!(out.starts_with("w=1 h=20"), "{out}");
        assert!(out.contains("(0,20)"), "{out}");
        assert!(out.contains("(0,0)"), "{out}");
        g.bounds[0] = Some(0);
        g.bounds[2] = Some(0);
        assert!(g.decode(&mut 100).unwrap().is_none());
    }
    #[test]
    fn scalar_array_reset_and_expansion_budgets_remain_bounded() {
        let v = vertices(&[[0, 0], [1, 1]]);
        let s = segments(&[0x4000, 1, 0x8000]);
        let mut g = geometry(&v, Some(&s));
        let mut budget = 4;
        assert!(g.decode(&mut budget).is_err());
        assert!(g.decode(&mut 5).unwrap().is_some());
        assert!(g.scalar(0x145, 4).is_err());
        g.scalar(0x145, 0).unwrap();
        assert!(g.decode(&mut 0).unwrap().is_none());
    }
    #[test]
    fn master_properties_inherit_without_copying_arrays_and_explicit_zero_resets() {
        let v = vertices(&[[10, 20], [30, 40]]);
        let mut parent = geometry(&v, None);
        parent.bounds = [Some(10), Some(20), Some(30), Some(40)];
        let mut child = Geometry::default();
        child.scalar(0x142, 50).unwrap();
        let inherited = child.inherit(&parent);
        assert_eq!(inherited.vertices.unwrap().as_ptr(), v.as_ptr());
        assert!(describe(&inherited.decode(&mut 100).unwrap().unwrap()).starts_with("w=40 h=20"));
        child.scalar(0x145, 0).unwrap();
        assert!(child.inherit(&parent).decode(&mut 0).unwrap().is_none());
    }
}
