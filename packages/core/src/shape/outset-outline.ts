export { buildPresetOwnOutline, hasPresetOwnOutline } from './preset-geometry/geometry';
import { flattenFillOutline, type FillOutline, type ShadeBox } from './path-gradient';

type Point = [number, number];

// Resource policy, not an OOXML rule: each point is held against each edge. Up
// to here that costs no more than the caller's other way, a clipped stroke.
const MAX_POINTS = 300;
/** The points on a round corner stand this far apart, in radians. */
const ROUND_STEP = Math.PI / 36;
/** 1 - cos of the largest turn that belongs to a curve, 10 degrees. */
const BEND = 0.015;

/** A fill outline of one closed line, with or without holes, as a tracer of the
 * closed line that runs `distance` outside it; a hole's line runs inside the
 * hole. Null for an outline of several faces, which may overlap, for one of
 * more points than are worth it, and for one with a hole too narrow for a line
 * `distance` inside it.
 *
 * Outer corners take `join`; mitres reach up to the canvas's default limit and
 * are cut beyond it. Stroke the line with mitres: the corner of a stroke on the
 * side of the outline is that of an inner corner, which a round or bevelled
 * join would leave open. The caller owns beginPath. */
export function outsetOutline(
  ctx: CanvasRenderingContext2D, outline: FillOutline, box: ShadeBox, distance: number,
): ((ctx: CanvasRenderingContext2D, distance: number, join: CanvasLineJoin) => void) | null {
  // The joins of flattened arcs leave edges of rounding size, whose direction
  // says nothing.
  const least = Math.hypot(box.w, box.h) * 1e-6;
  // More points on larger curves, whose chords would show.
  const detail = Math.min(3, Math.ceil(Math.sqrt(Math.max(box.w, box.h)) / 8));
  const polygons = flattenFillOutline(outline, ctx, box, detail)
    .map((polygon) => polygon.filter((p, i) => length(p, polygon[(i + 1) % polygon.length]) > least))
    .filter((polygon) => polygon.length > 2);
  const [first, ...holes] = polygons;
  if (!first || polygons.reduce((sum, polygon) => sum + polygon.length, 0) > MAX_POINTS) return null;
  const winding = area(first);
  if (holes.some((hole) => area(hole) * winding >= 0 || !hole.every((p) => contains(first, p)))) return null;
  // The filled area lies on the same side of every edge.
  const side = Math.sign(winding);
  if (holes.some((hole) => parallel(hole, side, distance, 'miter').length < 3)) return null;
  return (target, at, join) => {
    for (const polygon of polygons) {
      // Below a rounding error the line is the outline, whose own points
      // `clearOf` would drop.
      (at > least ? parallel(polygon, side, at, join) : polygon).forEach(([x, y], i) => (i ? target.lineTo(x, y) : target.moveTo(x, y)));
      target.closePath();
    }
  };
}

function parallel(polygon: readonly Point[], side: number, distance: number, join: CanvasLineJoin): Point[] {
  const count = polygon.length;
  // Unit normals of the edges, out of the filled area.
  const edges = polygon.map((p, i) => {
    const next = polygon[(i + 1) % count];
    const size = length(p, next);
    return { size, nx: side * (next[1] - p[1]) / size, ny: side * (p[0] - next[0]) / size };
  });
  let inward = false;
  const line = polygon.flatMap(([x, y], i): Point[] => {
    const a = edges[(i + count - 1) % count];
    const b = edges[i];
    // 1 + cos of the turn, or 2 / (mitre length per width)².
    const mitre = 1 + a.nx * b.nx + a.ny * b.ny;
    const outward = (a.nx * b.ny - a.ny * b.nx) * side >= -1e-9;
    if (!outward) inward = true;
    const along = distance * Math.sqrt(Math.max(0, 2 - mitre) / mitre);
    if (outward && join === 'round') {
      const from = Math.atan2(a.ny, a.nx);
      const turn = Math.atan2(a.nx * b.ny - a.ny * b.nx, a.nx * b.nx + a.ny * b.ny);
      const steps = Math.ceil(Math.abs(turn) / ROUND_STEP) || 1;
      return Array.from({ length: steps + 1 }, (_, k) => {
        const angle = from + turn * k / steps;
        return [x + distance * Math.cos(angle), y + distance * Math.sin(angle)];
      });
    }
    // The bends of a flattened curve are no corners to cut.
    return (outward ? mitre >= (join === 'bevel' ? 2 - BEND : 0.02) : along <= Math.min(a.size, b.size))
      ? [[x + distance * (a.nx + b.nx) / mitre, y + distance * (a.ny + b.ny) / mitre]]
      : [[x + distance * a.nx, y + distance * a.ny], [x + distance * b.nx, y + distance * b.ny]];
  });
  if (!inward) return line;
  // Inside a tight corner the line crosses itself: what runs nearer to the
  // outline than `distance` goes, and the ends meet where they cross.
  const kept = clearOf(polygon, line, distance * 0.999);
  const result: Point[] = [];
  const total = line.length;
  line.forEach((p, i) => {
    if (!kept[i]) return;
    result.push(p);
    let next = i + 1;
    while (!kept[next % total]) next++;
    if (next === i + 1) return;
    const meeting = crossing(p, line[(i + 1) % total], line[(next - 1) % total], line[next % total]);
    if (meeting) result.push(meeting);
  });
  return result;
}

/** Where the segments ab and cd cross. */
function crossing(a: Point, b: Point, c: Point, d: Point): Point | null {
  const [ux, uy, vx, vy] = [b[0] - a[0], b[1] - a[1], d[0] - c[0], d[1] - c[1]];
  const cross = ux * vy - uy * vx;
  const t = ((c[0] - a[0]) * vy - (c[1] - a[1]) * vx) / cross;
  const u = ((c[0] - a[0]) * uy - (c[1] - a[1]) * ux) / cross;
  return t >= 0 && t <= 1 && u >= 0 && u <= 1 ? [a[0] + t * ux, a[1] + t * uy] : null;
}

/** How many edges in a row share a box that rules them out for a point at once. */
const RUN = 8;

/** Which points are farther than `distance` from every edge of the polygon. */
function clearOf(polygon: readonly Point[], points: readonly Point[], distance: number): boolean[] {
  const count = polygon.length;
  const edges = new Float64Array(count * 5);
  polygon.forEach(([x, y], i) => {
    const next = polygon[(i + 1) % count];
    const ux = next[0] - x, uy = next[1] - y;
    edges.set([x, y, ux, uy, 1 / (ux * ux + uy * uy)], i * 5);
  });
  // Wider than `distance` by more than rounding, so that no box hides an edge.
  const reach = distance * 1.001;
  const boxes = new Float64Array(Math.ceil(count / RUN) * 4);
  for (let i = 0; i < count; i += RUN) {
    const run = Array.from({ length: Math.min(RUN, count - i) + 1 }, (_, k) => polygon[(i + k) % count]);
    const xs = run.map((p) => p[0]), ys = run.map((p) => p[1]);
    boxes.set([Math.min(...xs) - reach, Math.min(...ys) - reach, Math.max(...xs) + reach, Math.max(...ys) + reach],
      i / RUN * 4);
  }
  const least = distance * distance;
  return points.map(([x, y]) => {
    for (let box = 0; box < boxes.length; box += 4) {
      if (x < boxes[box] || y < boxes[box + 1] || x > boxes[box + 2] || y > boxes[box + 3]) continue;
      const end = Math.min(edges.length, (box / 4 + 1) * RUN * 5);
      for (let i = box / 4 * RUN * 5; i < end; i += 5) {
        const px = x - edges[i], py = y - edges[i + 1];
        const ux = edges[i + 2], uy = edges[i + 3];
        const t = Math.min(1, Math.max(0, (px * ux + py * uy) * edges[i + 4]));
        const dx = px - t * ux, dy = py - t * uy;
        if (dx * dx + dy * dy <= least) return false;
      }
    }
    return true;
  });
}

const length = (a: Point, b: Point): number => Math.hypot(b[0] - a[0], b[1] - a[1]);

/** Twice the signed area: positive for a clockwise line on the canvas. */
function area(polygon: readonly Point[]): number {
  return polygon.reduce((sum, [x, y], i) => {
    const [nextX, nextY] = polygon[(i + 1) % polygon.length];
    return sum + x * nextY - y * nextX;
  }, 0);
}

/** Even-odd test of a point against one closed polygon. */
function contains(polygon: readonly Point[], [x, y]: Point): boolean {
  let inside = false;
  polygon.forEach(([ax, ay], i) => {
    const [bx, by] = polygon[(i + 1) % polygon.length];
    if ((ay > y) !== (by > y) && x < ax + ((y - ay) * (bx - ax)) / (by - ay)) inside = !inside;
  });
  return inside;
}
