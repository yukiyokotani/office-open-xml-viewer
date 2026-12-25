import type { ChartThreeD } from '../types/chart.js';

export interface ThreeDRect {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface ThreeDPoint {
  x: number;
  y: number;
}

export interface ThreeDScenePoint extends ThreeDPoint {
  depth: number;
}

export interface ThreeDCameraNormal {
  x: number;
  y: number;
  z: number;
}

export interface ThreeDBarClusterSlot {
  /** Offset from the start of one category interval. */
  offset: number;
  /** Marker width on the category axis. */
  size: number;
}

/**
 * Resolve one bar/column marker inside a 3-D category cluster.
 *
 * ECMA-376 §21.2.2.74/.75 define gapDepth and gapWidth around bar or
 * column *clusters*. Excel therefore places ordinary series beside each other
 * on the category axis and extrudes the complete cluster through one shared
 * depth interval. Stacked series reuse the complete category-axis footprint.
 */
export function planThreeDBarClusterSlot(
  categoryInterval: number,
  gapWidthPercent: number,
  seriesIndex: number,
  seriesCount: number,
  stacked: boolean,
): ThreeDBarClusterSlot {
  const interval = Number.isFinite(categoryInterval) && categoryInterval > 0
    ? categoryInterval : 0;
  const gap = Number.isFinite(gapWidthPercent)
    ? clamp(gapWidthPercent, 0, 500) : 150;
  const count = Math.max(1, Math.trunc(seriesCount));
  const index = clamp(Math.trunc(seriesIndex), 0, count - 1);
  // gapWidth is expressed as a percentage of one marker width, not of the
  // complete multi-series group. If marker width is M, one category interval
  // is `seriesCount * M + gapWidth * M` for clustered data, or
  // `M + gapWidth * M` for a stack.
  const markerCount = stacked ? 1 : count;
  const size = interval / (markerCount + gap / 100);
  const group = size * markerCount;
  return {
    offset: (interval - group) / 2 + (stacked ? 0 : index * size),
    size,
  };
}

/** Ring scale for `coneToMax` / `pyramidToMax`. Both ends of a stacked
 * segment use the same axis-coordinate function, so neighbouring segments
 * share one ring instead of restarting from a full-width base. */
export function threeDToMaxScale(
  coordinate: number,
  axisMin: number,
  axisMax: number,
): number {
  if (![coordinate, axisMin, axisMax].every(Number.isFinite)) return 1;
  const bound = coordinate >= 0 ? axisMax : axisMin;
  return 1 - Math.min(
    1,
    Math.abs(coordinate) / Math.max(Number.MIN_VALUE, Math.abs(bound)),
  );
}

/** Resolve pie3D `<c:view3D><c:hPercent>` as the Office-defined multiplier
 * of the radial family's default wall thickness (MS-OE376 §2.1.1501(b)).
 * Omission keeps automatic/default thickness. Public models created before
 * authored-provenance was exposed continue to treat a supplied value as
 * authored. */
export function pieThreeDThicknessMultiplier(view: ChartThreeD): number {
  const authored = view.heightPercentAuthored ?? view.heightPercent != null;
  if (!authored || view.heightPercent == null || !Number.isFinite(view.heightPercent)) return 1;
  if (view.heightPercent < 5 || view.heightPercent > 500) return 1;
  return view.heightPercent / 100;
}

export interface ChartThreeDSceneTopology {
  farX: 'min' | 'max';
  nearDepth: 0 | 1;
  farDepth: 0 | 1;
}

export interface ChartThreeDProjection {
  /** Authored 3-D scene box fitted into the available plot rectangle. */
  scene: ThreeDRect;
  /** Front plotting plane after reserving the projected depth vector. */
  front: ThreeDRect;
  /** Model-space scene depth before camera projection/refit. */
  modelDepth: number;
  project: (x: number, y: number, depth: number) => ThreeDPoint;
  /** Project model geometry outside the base 0..1 depth interval. Used only
   * for authored CT_Surface thickness; ordinary data geometry remains clipped
   * to the chart volume through {@link project}. */
  projectUnbounded: (x: number, y: number, depth: number) => ThreeDPoint;
  /** Camera-space depth used by the shared painter's far-to-near scene sort. */
  cameraDepth: (x: number, y: number, depth: number) => number;
  /** Reciprocal clip-space W used for perspective-correct interpolation of
   * camera depth across one projected face. Equals 1 in the affine limit. */
  cameraProjectionWeight: (x: number, y: number, depth: number) => number;
  /** True when an outward-wound scene face is visible to the camera. */
  cameraFacing: (points: readonly ThreeDScenePoint[]) => boolean;
  /** Unit outward normal transformed into camera space. Material lighting is
   * deliberately a later renderer stage and never changes this geometry. */
  cameraNormal: (points: readonly ThreeDScenePoint[]) => ThreeDCameraNormal | null;
  /** Far wall planes and near axis plane selected from the authored camera. */
  topology: ChartThreeDSceneTopology;
  seriesDepth: (seriesIndex: number, seriesCount: number, stacked?: boolean) => number;
  prismDepth: (seriesCount: number) => number;
  prismInterval: (
    seriesIndex: number,
    seriesCount: number,
    stacked?: boolean,
  ) => { near: number; far: number };
}

export interface ChartThreeDProjectionOptions {
  /** Depth of the box as a fraction of its width at depthPercent=100, see
   * {@link threeDBarDepthRatio}. */
  depthRatio?: number;
  /** {@link depthRatio} counts from the height, the category axis of bars. */
  depthOfHeight?: boolean;
  /** Factor on the height of the box, see {@link threeDSeriesAxisHeightFactor}. */
  heightFactor?: number;
  /** CSS pixels per point. */
  ptToPx?: number;
  /** Points of the solid that has to fit, as fractions of the box. The corners
   * of the box and of its walls without them. */
  fitPoints?: readonly ThreeDScenePoint[];
}

/** Depth of a 3-D bar chart as a fraction of its category axis. Markers are
 * square in plan, so the box is as deep as one marker with its gapDepth
 * (§21.2.2.74) is wide with its share of gapWidth (§21.2.2.75). `rows` is the
 * number of series one behind another, `side` that of markers side by side.
 * Checked in Excel PDFs of 1 to 12 categories, 1 to 5 series, both gaps from 0
 * to 500, for clustered, stacked and standard columns. */
export function threeDBarDepthRatio(
  categories: number, side: number, rows: number,
  gapWidthPercent: number, gapDepthPercent: number | null | undefined,
): number {
  const gapDepth = clamp(finiteOr(gapDepthPercent, 150), 0, 500) / 100;
  return rows * (1 + gapDepth) / (categories * (side + gapWidthPercent / 100));
}

/** Height factor of a chart with a series axis: the mean, rounded down, of its series
 * and of the category steps along the axis (one less than the categories where the
 * value axis crosses at a category), per category. It scales the automatic height as
 * well as hPercent. Measured in Excel PDFs of columns, lines, areas and surfaces with
 * 3 to 7 categories and 1 to 5 series. */
export function threeDSeriesAxisHeightFactor(categories: number, series: number, between: boolean): number {
  return Math.max(1, Math.floor((categories - (between ? 0 : 1) + series) / 2)) / categories;
}

export type ChartThreeDSurfaceKind = 'floor' | 'sideWall' | 'backWall';

export interface ChartThreeDSurfaceGeometry {
  /** Authored thickness in model-space chart units. */
  thickness: number;
  /** Plot-volume boundary face. */
  inner: ThreeDScenePoint[];
  /** Parallel exterior face. Equals `inner` when thickness is zero/invalid. */
  outer: ThreeDScenePoint[];
  /** One planar face at zero thickness, otherwise the closed six-face slab. */
  faces: ThreeDScenePoint[][];
  /** Projected plot-face width/height used by Office plain picture stacking. */
  pictureStackAspect: number | null;
  /** CSS-pixel metric represented by one normalized scene-depth unit. */
  modelDepth: number;
}

export interface ChartThreeDSurfaceGridSegment {
  /** Index into {@link ChartThreeDSurfaceGeometry.faces}. */
  faceIndex: number;
  scenePoints: [ThreeDScenePoint, ThreeDScenePoint];
}

const MAX_UNSIGNED_INT = 4_294_967_295;

/** ECMA-376 §21.2.2.206 states a percentage of the largest dimension of the plot
 *  volume; Excel takes the height, also of boxes wider or deeper than high. */
export function chartThreeDSurfaceThickness(boxHeight: number, percent: number | null | undefined): number {
  return percent != null && percent >= 0 && percent <= MAX_UNSIGNED_INT ? boxHeight * percent / 100 : 0;
}

/** Resolve one CT_Surface as a bounded slab outside the plot volume.
 * No screen-space offsets or family constants
 * are involved: all six faces pass through the shared camera. */
export function planChartThreeDSurfaceGeometry(
  projection: ChartThreeDProjection,
  kind: ChartThreeDSurfaceKind,
  thicknessPercent: number | null | undefined,
): ChartThreeDSurfaceGeometry {
  const { front } = projection;
  const xMin = front.x;
  const xMax = front.x + front.w;
  const sideX = projection.topology.farX === 'min' ? xMin : xMax;
  const floorY = front.y + front.h;
  const topY = floorY === front.y ? front.y + front.h : front.y;
  const { nearDepth, farDepth } = projection.topology;
  const stackReference = [
    projection.projectUnbounded(xMin, topY, farDepth),
    projection.projectUnbounded(xMax, topY, farDepth),
    projection.projectUnbounded(xMin, floorY, farDepth),
  ];
  // Office sizes one plain-stack repetition from the complete projected plot
  // volume width, then anchors that repetition on the selected floor/wall
  // face. The near depth edge can extend beyond the back-wall edge under
  // perspective, so measuring only the far face makes the repeated picture
  // too short and exposes source rows that Office clips above the wall.
  const projectedVolumeX = [xMin, xMax].flatMap(x =>
    [topY, floorY].flatMap(y =>
      [nearDepth, farDepth].map(depth => projection.projectUnbounded(x, y, depth).x)
    )
  );
  const stackReferenceWidth = Math.max(...projectedVolumeX) - Math.min(...projectedVolumeX);
  const stackReferenceHeight = Math.hypot(
    stackReference[0].x - stackReference[2].x,
    stackReference[0].y - stackReference[2].y,
  );
  const pictureStackAspect = stackReferenceWidth > 0 && stackReferenceHeight > 0
    ? stackReferenceWidth / stackReferenceHeight
    : null;
  const thickness = chartThreeDSurfaceThickness(front.h, thicknessPercent);
  let inner: ThreeDScenePoint[];
  let outer: ThreeDScenePoint[];
  if (kind === 'floor') {
    inner = [
      { x: xMin, y: floorY, depth: nearDepth },
      { x: xMax, y: floorY, depth: nearDepth },
      { x: xMax, y: floorY, depth: farDepth },
      { x: xMin, y: floorY, depth: farDepth },
    ];
    const outerY = floorY + (floorY === front.y ? -thickness : thickness);
    outer = inner.map(point => ({ ...point, y: outerY }));
  } else if (kind === 'sideWall') {
    inner = [
      { x: sideX, y: floorY, depth: nearDepth },
      { x: sideX, y: floorY, depth: farDepth },
      { x: sideX, y: topY, depth: farDepth },
      { x: sideX, y: topY, depth: nearDepth },
    ];
    const outerX = sideX + (sideX === xMin ? -thickness : thickness);
    outer = inner.map(point => ({ ...point, x: outerX }));
  } else {
    inner = [
      { x: xMin, y: floorY, depth: farDepth },
      { x: xMax, y: floorY, depth: farDepth },
      { x: xMax, y: topY, depth: farDepth },
      { x: xMin, y: topY, depth: farDepth },
    ];
    const depthOffset = projection.modelDepth > 0 ? thickness / projection.modelDepth : 0;
    const outerDepth = farDepth === 0 ? -depthOffset : 1 + depthOffset;
    outer = inner.map(point => ({ ...point, depth: outerDepth }));
  }
  if (!(thickness > 0)) {
    return {
      thickness: 0,
      inner,
      outer: [...inner],
      faces: [inner],
      pictureStackAspect,
      modelDepth: projection.modelDepth,
    };
  }
  const sides = inner.map((point, index) => [
    point,
    inner[(index + 1) % inner.length],
    outer[(index + 1) % outer.length],
    outer[index],
  ]);
  const rawFaces = [inner, outer, ...sides];
  const solidCenter = [...inner, ...outer].reduce(
    (sum, point) => ({
      x: sum.x + point.x / 8,
      y: sum.y + point.y / 8,
      depth: sum.depth + point.depth / 8,
    }),
    { x: 0, y: 0, depth: 0 },
  );
  const faces = rawFaces.map(face => {
    const [a, b, c] = face;
    const ab = { x: b.x - a.x, y: b.y - a.y, depth: b.depth - a.depth };
    const ac = { x: c.x - a.x, y: c.y - a.y, depth: c.depth - a.depth };
    const normal = {
      x: ab.y * ac.depth - ab.depth * ac.y,
      y: ab.depth * ac.x - ab.x * ac.depth,
      depth: ab.x * ac.y - ab.y * ac.x,
    };
    const centroid = face.reduce(
      (sum, point) => ({
        x: sum.x + point.x / face.length,
        y: sum.y + point.y / face.length,
        depth: sum.depth + point.depth / face.length,
      }),
      { x: 0, y: 0, depth: 0 },
    );
    const outward = {
      x: centroid.x - solidCenter.x,
      y: centroid.y - solidCenter.y,
      depth: centroid.depth - solidCenter.depth,
    };
    const dot = normal.x * outward.x + normal.y * outward.y + normal.depth * outward.depth;
    return dot < 0 ? [...face].reverse() : face;
  });
  return { thickness, inner, outer, faces, pictureStackAspect, modelDepth: projection.modelDepth };
}

/** Continue one grid rule over the planar face or every corresponding face of
 * a positive-thickness CT_Surface slab. The input fraction is expressed in
 * the owning plot-face x or y direction, so no screen-space fitting or camera
 * heuristic is involved. */
export function planChartThreeDSurfaceGridSegments(
  geometry: ChartThreeDSurfaceGeometry,
  kind: ChartThreeDSurfaceKind,
  coordinate: 'x' | 'y',
  fraction: number,
): ChartThreeDSurfaceGridSegment[] {
  if (!Number.isFinite(fraction) || fraction < 0 || fraction > 1) return [];
  if ((coordinate === 'x' && kind === 'sideWall')
    || (coordinate === 'y' && kind === 'floor')) return [];
  const interpolate = (start: ThreeDScenePoint, end: ThreeDScenePoint): ThreeDScenePoint => ({
    x: start.x + (end.x - start.x) * fraction,
    y: start.y + (end.y - start.y) * fraction,
    depth: start.depth + (end.depth - start.depth) * fraction,
  });
  let innerStart: ThreeDScenePoint;
  let innerEnd: ThreeDScenePoint;
  let outerStart: ThreeDScenePoint;
  let outerEnd: ThreeDScenePoint;
  let startFaceIndex: number;
  let endFaceIndex: number;
  if (coordinate === 'x') {
    innerStart = interpolate(geometry.inner[0], geometry.inner[1]);
    innerEnd = interpolate(geometry.inner[3], geometry.inner[2]);
    outerStart = interpolate(geometry.outer[0], geometry.outer[1]);
    outerEnd = interpolate(geometry.outer[3], geometry.outer[2]);
    startFaceIndex = 2;
    endFaceIndex = 4;
  } else {
    innerStart = interpolate(geometry.inner[0], geometry.inner[3]);
    innerEnd = interpolate(geometry.inner[1], geometry.inner[2]);
    outerStart = interpolate(geometry.outer[0], geometry.outer[3]);
    outerEnd = interpolate(geometry.outer[1], geometry.outer[2]);
    startFaceIndex = 5;
    endFaceIndex = 3;
  }
  const segments: ChartThreeDSurfaceGridSegment[] = [{
    faceIndex: 0,
    scenePoints: [innerStart, innerEnd],
  }];
  if (geometry.thickness > 0) {
    segments.push(
      { faceIndex: 1, scenePoints: [outerStart, outerEnd] },
      { faceIndex: startFaceIndex, scenePoints: [innerStart, outerStart] },
      { faceIndex: endFaceIndex, scenePoints: [innerEnd, outerEnd] },
    );
  }
  return segments;
}

const finiteOr = (value: number | null | undefined, fallback: number): number =>
  typeof value === 'number' && Number.isFinite(value) ? value : fallback;

const clamp = (value: number, min: number, max: number): number =>
  Math.min(max, Math.max(min, value));

/** Free share of the viewport on each side of the box in a perspective view, and
 * points of the unscaled box around an oblique one. Measured in Excel PDFs, the
 * first in 90 views of charts from 240 to 720 pt wide. */
const PERSPECTIVE_MARGIN = 0.014;
const OBLIQUE_EDGE_PT = 5.7;

/**
 * Resolve the 3-D view into one deterministic, bounded camera shared by all
 * 3-D painters.
 *
 * ECMA-376 defines the authored `view3D` fields but not how the box fills the
 * plot area. The rules below were measured in Excel PDFs of 160 charts with
 * all fields varied, and hold for every chart family:
 *
 * - The box is hPercent of its width high. Without hPercent it has the
 *   proportions of the viewport, which is the inner plot area.
 * - A perspective view is a pinhole camera whose vertical field of view is
 *   `perspective` in half degrees (§21.2.2.136) over the height of the viewport.
 *   It aims at the middle of the viewport and stands as near as the box allows
 *   without passing the margin on opposite sides.
 * - Right-angle axes (§21.2.2.155) are an oblique projection. The front of the
 *   box stays a rectangle, and depth moves it by the sines of the rotations.
 */
export function planChartThreeDProjection(
  view: ChartThreeD,
  plot: ThreeDRect,
  options: ChartThreeDProjectionOptions = {},
): ChartThreeDProjection | null {
  if (![plot.x, plot.y, plot.w, plot.h].every(Number.isFinite) || plot.w <= 0 || plot.h <= 0) {
    return null;
  }
  const rotationX = clamp(finiteOr(view.rotationX, 15), -90, 90);
  const rotationYRaw = clamp(finiteOr(view.rotationY, 20), 0, 360);
  const rotationY = ((rotationYRaw + 180) % 360) - 180;
  const depthPercent = clamp(finiteOr(view.depthPercent, 100), 20, 2000);
  const gapDepth = clamp(finiteOr(view.gapDepthPercent, 150), 0, 500);
  const heightPercentAuthored = view.heightPercentAuthored ?? view.heightPercent != null;
  const heightRatio = (heightPercentAuthored && view.heightPercent != null
    && Number.isFinite(view.heightPercent)
    ? clamp(view.heightPercent, 5, 500) / 100
    : plot.h / plot.w) * finiteOr(options.heightFactor, 1);
  // Only the proportions of the box matter, the camera fits its size.
  const sceneWidth = Math.min(plot.w, plot.h / heightRatio);
  const sceneHeight = sceneWidth * heightRatio;
  const scene: ThreeDRect = {
    x: plot.x + (plot.w - sceneWidth) / 2,
    y: plot.y + (plot.h - sceneHeight) / 2,
    w: sceneWidth,
    h: sceneHeight,
  };
  const radians = Math.PI / 180;
  // §21.2.2.41 defines depthPercent relative to the chart width.
  const depthMagnitude = (options.depthOfHeight ? scene.h : scene.w)
    * clamp(finiteOr(options.depthRatio, 0.1), 1e-4, 1e4)
    * (depthPercent / 100);
  const centreX = scene.x + scene.w / 2;
  const centreY = scene.y + scene.h / 2;
  const oblique = view.rightAngleAxes === true;
  const yaw = -rotationY * radians;
  const pitch = rotationX * radians;
  const cosYaw = Math.cos(yaw);
  const sinYaw = Math.sin(yaw);
  const cosPitch = Math.cos(pitch);
  const sinPitch = Math.sin(pitch);
  // A perspective of 0 is the limit of a far camera.
  const halfAngle = clamp(finiteOr(view.perspective, 30), 0.1, 240) * 0.25 * radians;

  const cameraPoint = (x: number, y: number, depth: number, clampDepth = true) => {
    const worldX = x - centreX;
    const worldY = centreY - y;
    // Increasing chart depth moves away from the viewer.
    const finiteDepth = Number.isFinite(depth) ? depth : 0;
    const worldZ = (0.5 - (clampDepth ? clamp(finiteDepth, 0, 1) : finiteDepth))
      * depthMagnitude;
    if (oblique) return {
      x: worldX + sinYaw * worldZ,
      y: worldY - sinPitch * worldZ,
      z: sinPitch * worldY - sinYaw * worldX + worldZ,
    };
    const yawX = cosYaw * worldX + sinYaw * worldZ;
    const yawZ = -sinYaw * worldX + cosYaw * worldZ;
    return {
      x: yawX,
      y: cosPitch * worldY - sinPitch * yawZ,
      z: sinPitch * worldY + cosPitch * yawZ,
    };
  };
  const cameraFaceNormal = (points: readonly ThreeDScenePoint[]) => {
    if (points.length < 3) return null;
    const cameraPoints = points.map(point => cameraPoint(point.x, point.y, point.depth, false));
    const a = cameraPoints[0];
    let unitNormal: ThreeDCameraNormal | null = null;
    // A clipped/sign-crossing solid can collapse one end of a quad to a
    // triangle while retaining its four-index topology. Do not classify that
    // valid face as edge-on merely because the first three stored vertices
    // contain the duplicated crossing point; find the first non-collinear fan
    // triangle, matching mesh winding normalization.
    for (let first = 1; first + 1 < cameraPoints.length && !unitNormal; first++) {
      for (let second = first + 1; second < cameraPoints.length; second++) {
        const b = cameraPoints[first];
        const c = cameraPoints[second];
        const ab = { x: b.x - a.x, y: b.y - a.y, z: b.z - a.z };
        const ac = { x: c.x - a.x, y: c.y - a.y, z: c.z - a.z };
        const normal = {
          x: ab.y * ac.z - ab.z * ac.y,
          y: ab.z * ac.x - ab.x * ac.z,
          z: ab.x * ac.y - ab.y * ac.x,
        };
        const length = Math.hypot(normal.x, normal.y, normal.z);
        if (length > Number.EPSILON) {
          unitNormal = {
            x: normal.x / length,
            y: normal.y / length,
            z: normal.z / length,
          };
          break;
        }
      }
    }
    if (!unitNormal) return null;
    return {
      normal: unitNormal,
      centroid: cameraPoints.reduce(
        (sum, point) => ({
          x: sum.x + point.x / cameraPoints.length,
          y: sum.y + point.y / cameraPoints.length,
          z: sum.z + point.z / cameraPoints.length,
        }),
        { x: 0, y: 0, z: 0 },
      ),
    };
  };
  // Excel PDFs at 90, 180 and 270 degrees, where neither side is farther, continue
  // the range above them.
  const turn = ((rotationY % 360) + 360) % 360;
  const farX: 'min' | 'max' = turn < 180 ? 'min' : 'max';
  const nearDepth: 0 | 1 = !oblique && turn >= 90 && turn < 270 ? 1 : 0;
  const farDepth: 0 | 1 = nearDepth === 0 ? 1 : 0;

  // Extent of the walls beyond the box, in fractions of it.
  const wall = (surface: ChartThreeD['floor']): number =>
    chartThreeDSurfaceThickness(scene.h, surface?.thicknessPercent);
  const sideWall = wall(view.sideWall) / scene.w;
  const backWall = wall(view.backWall) / depthMagnitude;
  const range = (before: number, after: number): number[] => [
    0, 1, ...(before > 0 ? [-before] : []), ...(after > 0 ? [1 + after] : []),
  ];
  const fitPoints = options.fitPoints ?? range(
    farX === 'min' ? sideWall : 0, farX === 'max' ? sideWall : 0,
  ).flatMap(x => range(0, wall(view.floor) / scene.h).flatMap(y => range(
    farDepth === 0 ? backWall : 0, farDepth === 1 ? backWall : 0,
  ).map(depth => ({ x, y, depth }))));
  const solid = fitPoints.map(point => cameraPoint(
    scene.x + point.x * scene.w, scene.y + point.y * scene.h, point.depth, false,
  ));

  // Half the viewport per unit of distance from the camera, without the margin.
  const slopeY = Math.tan(halfAngle);
  const slopeX = slopeY * plot.w / plot.h;
  let distance = 0;
  /** Camera position on one axis: where the lines of sight along both margins
   * touch the solid. */
  const aim = (axis: 'x' | 'y', slope: number): number => {
    const k = oblique ? 0 : slope * (1 - 2 * PERSPECTIVE_MARGIN);
    let above = -Infinity;
    let below = -Infinity;
    for (const point of solid) {
      above = Math.max(above, point.z * k + point[axis]);
      below = Math.max(below, point.z * k - point[axis]);
    }
    if (oblique) distance = Math.max(distance, (above + below
      + OBLIQUE_EDGE_PT * finiteOr(options.ptToPx, 1) * scene.w / plot.w) / (axis === 'x' ? plot.w : plot.h));
    else distance = Math.max(distance, (above + below) / (2 * k));
    return (above - below) / 2;
  };
  const cameraX = aim('x', slopeX);
  const cameraY = aim('y', slopeY);
  if (!(distance > 0) || !Number.isFinite(distance)) return null;
  const focal = plot.h / 2 / slopeY;
  const middleX = plot.x + plot.w / 2;
  const middleY = plot.y + plot.h / 2;
  /** Distance of a point from the camera, at least a trace of it. */
  const away = (z: number): number => Math.max(distance * 1e-9, distance - z);
  const projectCamera = (camera: { x: number; y: number; z: number }): ThreeDPoint => {
    const scale = oblique ? 1 / distance : focal / away(camera.z);
    return {
      x: middleX + (camera.x - cameraX) * scale,
      y: middleY - (camera.y - cameraY) * scale,
    };
  };
  const project = (x: number, y: number, depth: number): ThreeDPoint =>
    projectCamera(cameraPoint(x, y, depth));
  const projectUnbounded = (x: number, y: number, depth: number): ThreeDPoint =>
    projectCamera(cameraPoint(x, y, depth, false));
  // `front` is the logical z=0 data plane. Its visual position is obtained
  // only through project(); no Canvas-horizontal surrogate plane exists.
  const front: ThreeDRect = { ...scene };
  const prismDepth = (seriesCount: number): number => {
    const count = Math.max(1, Math.trunc(seriesCount));
    // ECMA-376 §21.2.2.74 gapDepth is the gap between adjacent 3-D series as
    // a percentage of marker depth. Each series owns one equal depth slot;
    // dividing the slot by (1 + gap ratio) preserves that authored ratio and
    // leaves the remainder as the inter-series/scene-edge spacing.
    return 1 / count / (1 + gapDepth / 100);
  };
  const seriesDepth = (seriesIndex: number, seriesCount: number, stacked = false): number => {
    if (stacked || seriesCount <= 1) return 0.5;
    const index = clamp(Math.trunc(seriesIndex), 0, Math.max(0, seriesCount - 1));
    return (index + 0.5) / seriesCount;
  };
  return {
    scene,
    front,
    modelDepth: depthMagnitude,
    project,
    projectUnbounded,
    cameraDepth(x, y, depth) {
      return cameraPoint(x, y, depth, false).z;
    },
    cameraProjectionWeight(x, y, depth) {
      return oblique ? 1 : 1 / away(cameraPoint(x, y, depth, false).z);
    },
    cameraFacing(points) {
      const face = cameraFaceNormal(points);
      if (!face) return false;
      const { normal, centroid } = face;
      const viewVector = oblique
        ? { x: 0, y: 0, z: 1 }
        : { x: cameraX - centroid.x, y: cameraY - centroid.y, z: distance - centroid.z };
      const dot = normal.x * viewVector.x + normal.y * viewVector.y + normal.z * viewVector.z;
      const magnitude = Math.hypot(viewVector.x, viewVector.y, viewVector.z);
      return magnitude > 0 && dot > magnitude * 1e-10;
    },
    cameraNormal(points) {
      const face = cameraFaceNormal(points);
      return face?.normal ?? null;
    },
    topology: { farX, nearDepth, farDepth },
    seriesDepth,
    prismDepth,
    prismInterval(seriesIndex, seriesCount, stacked = false) {
      const centre = seriesDepth(seriesIndex, seriesCount, stacked);
      const half = prismDepth(stacked ? 1 : seriesCount) / 2;
      // The slot centre is authored in [0,1]. Intersecting with the scene is a
      // defensive fallback only; ordinary n>=1/gap>=0 intervals remain equal.
      const near = clamp(centre - half, 0, 1);
      const far = clamp(centre + half, 0, 1);
      return { near, far };
    },
  };
}
