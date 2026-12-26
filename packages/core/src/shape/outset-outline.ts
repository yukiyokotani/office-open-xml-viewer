import { flattenFillOutline, type FillOutline, type ShadeBox } from './path-gradient';

type Point = [number, number];

/** Trace the closed line that runs `distance` outside a fill outline: a hole's
 * line runs inside the hole. Corners are mitred up to the canvas's default
 * limit and cut beyond it. A corner of a notch too narrow for its mitre is cut
 * too. The caller owns beginPath. */
export function traceOutsetOutline(
  ctx: CanvasRenderingContext2D, outline: FillOutline, box: ShadeBox, distance: number,
): void {
  // The joins of flattened arcs leave edges of rounding size, whose direction
  // says nothing.
  const least = Math.hypot(box.w, box.h) * 1e-6;
  const polygons = flattenFillOutline(outline, ctx, box, 4)
    .map((polygon) => polygon.filter(([x, y], i) => {
      const [nextX, nextY] = polygon[(i + 1) % polygon.length];
      return Math.hypot(nextX - x, nextY - y) > least;
    }))
    .filter((polygon) => polygon.length > 2);
  for (const polygon of polygons) {
    const count = polygon.length;
    let area = 0;
    polygon.forEach(([x, y], i) => {
      const [nextX, nextY] = polygon[(i + 1) % count];
      area += x * nextY - y * nextX;
    });
    const nested = polygons.filter((other) => other !== polygon && contains(other, polygon[0])).length;
    // Unit normals of the edges, out of the filled area.
    const side = (area > 0 ? 1 : -1) * (nested % 2 === 0 ? 1 : -1);
    const edges = polygon.map(([x, y], i) => {
      const [nextX, nextY] = polygon[(i + 1) % count];
      const length = Math.hypot(nextX - x, nextY - y);
      return { length, nx: side * (nextY - y) / length, ny: side * (x - nextX) / length };
    });
    let first = true;
    const point = (x: number, y: number): void => {
      if (first) ctx.moveTo(x, y);
      else ctx.lineTo(x, y);
      first = false;
    };
    polygon.forEach(([x, y], i) => {
      const a = edges[(i + count - 1) % count];
      const b = edges[i];
      // 1 + cos of the turn, or 2 / (mitre length per width)².
      const mitre = 1 + a.nx * b.nx + a.ny * b.ny;
      const outward = (a.nx * b.ny - a.ny * b.nx) * side >= 0;
      const along = distance * Math.sqrt(Math.max(0, 2 - mitre) / mitre);
      if (outward ? mitre >= 0.02 : along <= Math.min(a.length, b.length)) {
        point(x + distance * (a.nx + b.nx) / mitre, y + distance * (a.ny + b.ny) / mitre);
      } else {
        point(x + distance * a.nx, y + distance * a.ny);
        point(x + distance * b.nx, y + distance * b.ny);
      }
    });
    ctx.closePath();
  }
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
