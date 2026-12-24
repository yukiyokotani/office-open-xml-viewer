export interface ProjectedScenePoint {
  readonly x: number;
  readonly y: number;
}

/** Minimal geometry needed to order projected planar faces. */
export interface ProjectedSceneFace {
  readonly points: readonly ProjectedScenePoint[];
  readonly cameraDepth: number;
  readonly cameraDepths?: readonly number[];
  readonly cameraWeights?: readonly number[];
}

/** Clip one straight chart segment in value-axis fraction space. This is the
 * correct model coordinate for both linear and logarithmic axes. */
export function clipAxisFractionSegment(
  startFraction: number,
  endFraction: number,
): { startT: number; endT: number } | null {
  if (![startFraction, endFraction].every(Number.isFinite)) return null;
  const delta = endFraction - startFraction;
  if (delta === 0) {
    return startFraction >= 0 && startFraction <= 1 ? { startT: 0, endT: 1 } : null;
  }
  const atMin = -startFraction / delta;
  const atMax = (1 - startFraction) / delta;
  const startT = Math.max(0, Math.min(atMin, atMax));
  const endT = Math.min(1, Math.max(atMin, atMax));
  return startT <= endT ? { startT, endT } : null;
}

export interface ClippedAxisBandSegment {
  readonly startT: number;
  readonly endT: number;
  readonly lowerStart: number;
  readonly lowerEnd: number;
  readonly upperStart: number;
  readonly upperEnd: number;
}

/** Clip the two linear boundaries of one area interval to the visible value
 * axis. Breakpoints are solved in fraction space, so logarithmic and reversed
 * axes use the same geometry and an entering surface begins at its real
 * category-coordinate intersection instead of being stretched to the whole
 * interval. */
export function clipAxisFractionBand(
  lower0: number,
  lower1: number,
  upper0: number,
  upper1: number,
): ClippedAxisBandSegment[] {
  if (![lower0, lower1, upper0, upper1].every(Number.isFinite)) return [];
  const breaks = [0, 1];
  const addCrossings = (start: number, end: number) => {
    const delta = end - start;
    if (delta === 0) return;
    for (const boundary of [0, 1]) {
      const t = (boundary - start) / delta;
      if (t > 0 && t < 1 && Number.isFinite(t)) breaks.push(t);
    }
  };
  addCrossings(lower0, lower1);
  addCrossings(upper0, upper1);
  breaks.sort((left, right) => left - right);
  const unique = breaks.filter((value, index) =>
    index === 0 || Math.abs(value - breaks[index - 1]) > 1e-12);
  const lerp = (start: number, end: number, t: number) => start + (end - start) * t;
  const clampFraction = (value: number) => Math.max(0, Math.min(1, value));
  const result: ClippedAxisBandSegment[] = [];
  for (let index = 0; index + 1 < unique.length; index++) {
    const startT = unique[index];
    const endT = unique[index + 1];
    const middle = (startT + endT) / 2;
    const lowerMiddle = clampFraction(lerp(lower0, lower1, middle));
    const upperMiddle = clampFraction(lerp(upper0, upper1, middle));
    if (Math.abs(upperMiddle - lowerMiddle) <= 1e-12) continue;
    result.push({
      startT,
      endT,
      lowerStart: clampFraction(lerp(lower0, lower1, startT)),
      lowerEnd: clampFraction(lerp(lower0, lower1, endT)),
      upperStart: clampFraction(lerp(upper0, upper1, startT)),
      upperEnd: clampFraction(lerp(upper0, upper1, endT)),
    });
  }
  return result;
}

interface Bounds {
  minX: number; maxX: number; minY: number; maxY: number;
  /** At least every tolerance of containsPoint, and any rounding in it. */
  margin: number;
}

const boundsOf = (points: readonly ProjectedScenePoint[]): Bounds => {
  let [minX, maxX, minY, maxY] = [Infinity, -Infinity, Infinity, -Infinity];
  for (const { x, y } of points) {
    minX = Math.min(minX, x);
    maxX = Math.max(maxX, x);
    minY = Math.min(minY, y);
    maxY = Math.max(maxY, y);
  }
  const margin = 1e-8 * Math.max(1, Math.abs(minX), Math.abs(maxX), Math.abs(minY), Math.abs(maxY));
  return { minX, maxX, minY, maxY, margin };
};

const containsPoint = (
  polygon: readonly ProjectedScenePoint[],
  bounds: Bounds,
  px: number,
  py: number,
): boolean => {
  // Beyond its bounds a polygon holds no point, on an edge or inside.
  if (px < bounds.minX - bounds.margin || px > bounds.maxX + bounds.margin
    || py < bounds.minY - bounds.margin || py > bounds.maxY + bounds.margin) return false;
  let inside = false;
  let b = polygon[polygon.length - 1];
  for (let index = 0; index < polygon.length; index++) {
    const a = polygon[index];
    const cross = (a.x - px) * (b.y - py) - (a.y - py) * (b.x - px);
    const scale = Math.max(1, Math.abs(a.x), Math.abs(a.y), Math.abs(b.x), Math.abs(b.y));
    if (Math.abs(cross) <= scale * 1e-9
      && px >= Math.min(a.x, b.x) - 1e-9
      && px <= Math.max(a.x, b.x) + 1e-9
      && py >= Math.min(a.y, b.y) - 1e-9
      && py <= Math.max(a.y, b.y) + 1e-9) return true;
    if ((a.y > py) !== (b.y > py)
      && px < (b.x - a.x) * (py - a.y) / (b.y - a.y) + a.x) inside = !inside;
    b = a;
  }
  return inside;
};

/**
 * Which of two faces is nearer where they overlap on screen: -1 when `first`
 * is the farther one, 1 when `second` is, 0 when they do not overlap or the
 * samples of their overlap disagree. The samples are the centre of the common
 * bounds, the vertices of either face inside the other and the crossings of
 * their edges, at most twelve distinct ones.
 */
function overlapRelation(
  first: ProjectedSceneFace,
  second: ProjectedSceneFace,
  firstBounds: Bounds,
  secondBounds: Bounds,
): number {
  const tolerance = 1e-8 * Math.max(1, Math.abs(first.cameraDepth), Math.abs(second.cameraDepth));
  const samples: number[] = [];
  let relation = 0;
  /** Compare the depths at a new sample; true when the samples disagree. */
  const disagrees = (x: number, y: number): boolean => {
    if (samples.length >= 24) return false;
    for (let index = 0; index < samples.length; index += 2) {
      const dx = samples[index] - x;
      const dy = samples[index + 1] - y;
      if (Math.abs(dx) < 1e-7 && Math.abs(dy) < 1e-7 && Math.hypot(dx, dy) < 1e-7) return false;
    }
    samples.push(x, y);
    const delta = interpolatedDepth(first, x, y) - interpolatedDepth(second, x, y);
    if (Math.abs(delta) <= tolerance) return false;
    const current = delta < 0 ? -1 : 1;
    if (relation !== 0 && relation !== current) return true;
    relation = current;
    return false;
  };
  const [a, b] = [first.points, second.points];
  const centerX = (Math.max(firstBounds.minX, secondBounds.minX)
    + Math.min(firstBounds.maxX, secondBounds.maxX)) / 2;
  const centerY = (Math.max(firstBounds.minY, secondBounds.minY)
    + Math.min(firstBounds.maxY, secondBounds.maxY)) / 2;
  if (containsPoint(a, firstBounds, centerX, centerY) && containsPoint(b, secondBounds, centerX, centerY)
    && disagrees(centerX, centerY)) return 0;
  for (const { x, y } of a) if (containsPoint(b, secondBounds, x, y) && disagrees(x, y)) return 0;
  for (const { x, y } of b) if (containsPoint(a, firstBounds, x, y) && disagrees(x, y)) return 0;
  for (let i = 0; i < a.length && samples.length < 24; i++) {
    const from = a[i];
    const to = a[i + 1 < a.length ? i + 1 : 0];
    const abX = to.x - from.x;
    const abY = to.y - from.y;
    for (let j = 0; j < b.length && samples.length < 24; j++) {
      const c = b[j];
      const d = b[j + 1 < b.length ? j + 1 : 0];
      const cdX = d.x - c.x;
      const cdY = d.y - c.y;
      const denominator = abX * cdY - abY * cdX;
      if (Math.abs(denominator) < 1e-12) continue;
      const acX = c.x - from.x;
      const acY = c.y - from.y;
      const t = (acX * cdY - acY * cdX) / denominator;
      if (t < -1e-9 || t > 1 + 1e-9) continue;
      const u = (acX * abY - acY * abX) / denominator;
      if (u < -1e-9 || u > 1 + 1e-9) continue;
      if (disagrees(from.x + abX * t, from.y + abY * t)) return 0;
    }
  }
  return relation;
}

function interpolatedDepth(face: ProjectedSceneFace, x: number, y: number): number {
  const { points, cameraDepths: depths } = face;
  if (!depths || depths.length !== points.length || points.length < 3) return face.cameraDepth;
  const weights = face.cameraWeights?.length === points.length ? face.cameraWeights : null;
  const a = points[0];
  for (let index = 1; index + 1 < points.length; index++) {
    const b = points[index];
    const c = points[index + 1];
    const denominator = (b.y - c.y) * (a.x - c.x) + (c.x - b.x) * (a.y - c.y);
    if (Math.abs(denominator) < 1e-12) continue;
    const l0 = ((b.y - c.y) * (x - c.x) + (c.x - b.x) * (y - c.y))
      / denominator;
    const l1 = ((c.y - a.y) * (x - c.x) + (a.x - c.x) * (y - c.y))
      / denominator;
    const l2 = 1 - l0 - l1;
    if (Math.min(l0, l1, l2) < -1e-7) continue;
    const w0 = weights ? weights[0] : 1;
    const w1 = weights ? weights[index] : 1;
    const w2 = weights ? weights[index + 1] : 1;
    const reciprocalW = l0 * w0 + l1 * w1 + l2 * w2;
    if (!(Math.abs(reciprocalW) > Number.EPSILON)) continue;
    return (l0 * depths[0] * w0
      + l1 * depths[index] * w1
      + l2 * depths[index + 1] * w2) / reciprocalW;
  }
  return face.cameraDepth;
}

/**
 * Order bounded projected faces from far to near.
 *
 * Average depth alone is wrong when two sloped faces overlap only near one
 * edge. We first build ordering constraints at their actual screen overlap,
 * using perspective-correct camera-depth interpolation, then perform a stable
 * topological sort. A sweep-line and hard comparison budget keep adversarial
 * public models bounded; the fallback is the previous stable average order.
 */
export function sortProjectedSceneFaces<T extends ProjectedSceneFace>(faces: readonly T[]): T[] {
  if (faces.length < 2) return [...faces];
  const averageOrder = [...faces.keys()].sort((a, b) =>
    faces[a].cameraDepth - faces[b].cameraDepth || a - b);
  const bounds = faces.map(face => boundsOf(face.points));
  const byMinX = [...faces.keys()].sort((a, b) => bounds[a].minX - bounds[b].minX || a - b);
  const outgoing: number[][] = faces.map(() => []);
  const indegree = new Uint32Array(faces.length);
  const active: number[] = [];
  let comparisons = 0;
  const MAX_COMPARISONS = 200_000;
  for (const index of byMinX) {
    const own = bounds[index];
    for (let cursor = active.length - 1; cursor >= 0; cursor--) {
      if (bounds[active[cursor]].maxX < own.minX - 1e-9) active.splice(cursor, 1);
    }
    for (const other of active) {
      if (++comparisons > MAX_COMPARISONS) return averageOrder.map(item => faces[item]);
      if (bounds[other].maxY < own.minY - 1e-9
        || own.maxY < bounds[other].minY - 1e-9) continue;
      // Each pair is compared once, so a constraint is never added twice.
      const relation = overlapRelation(faces[other], faces[index], bounds[other], own);
      if (relation === 0) continue;
      const far = relation < 0 ? other : index;
      const near = relation < 0 ? index : other;
      outgoing[far].push(near);
      indegree[near]++;
    }
    active.push(index);
  }
  const placed = new Uint8Array(faces.length);
  const result: T[] = [];
  let first = 0;
  while (result.length < faces.length) {
    while (placed[averageOrder[first]]) first++;
    let position = first;
    while (position < averageOrder.length
      && (placed[averageOrder[position]] || indegree[averageOrder[position]] !== 0)) position++;
    // Intersecting planes can create a painter-order cycle. Break it
    // deterministically at the farthest average face without unbounded work.
    const next = averageOrder[position < averageOrder.length ? position : first];
    placed[next] = 1;
    result.push(faces[next]);
    for (const target of outgoing[next]) indegree[target]--;
  }
  return result;
}
