/** Paths of custom geometry and the line-end anchors on them. */
import {
  type Stroke, buildPresetGeometryFillPath, getCustGeomEndpoints, traceTrimmedPath,
  type LineEndAnchors, type PathCmd as CorePathCmd,
} from '@silurus/ooxml-core';
import type { ShapeInfo, PathInfo } from '../types.js';

// XLSX custom coordinates remain path-local until this format boundary.
// Both ordinary painting and gradient outlines use the same arc/Bezier rules.
export function appendSpreadsheetCustomPath(
  ctx: PathSink, path: PathInfo,
  x: number, y: number, w: number, h: number,
): void {
  if (path.w <= 0 || path.h <= 0) return;
  const kx = w / path.w;
  const ky = h / path.h;
  // Track pen position for arcTo center computation.
  let penX = x, penY = y;
  // Track subpath start for close lineTo.
  let subX = x, subY = y;
  for (const cmd of path.commands) {
    switch (cmd.op) {
      case 'moveTo': {
        const px = x + cmd.x * kx, py = y + cmd.y * ky;
        ctx.moveTo(px, py);
        penX = subX = px; penY = subY = py;
        break;
      }
      case 'lineTo': {
        const px = x + cmd.x * kx, py = y + cmd.y * ky;
        ctx.lineTo(px, py);
        penX = px; penY = py;
        break;
      }
      case 'cubicBezTo': {
        const ex = x + cmd.x3 * kx, ey = y + cmd.y3 * ky;
        ctx.bezierCurveTo(
          x + cmd.x1 * kx, y + cmd.y1 * ky,
          x + cmd.x2 * kx, y + cmd.y2 * ky,
          ex, ey,
        );
        penX = ex; penY = ey;
        break;
      }
      case 'quadBezTo': {
        const ex = x + cmd.x2 * kx, ey = y + cmd.y2 * ky;
        ctx.quadraticCurveTo(x + cmd.x1 * kx, y + cmd.y1 * ky, ex, ey);
        penX = ex; penY = ey;
        break;
      }
      case 'arcTo': {
        // ECMA-376 §20.1.9.3: pen lies on ellipse at stAng;
        // derive center from pen + stAng, then sweep swAng.
        const rx = cmd.wr * kx, ry = cmd.hr * ky;
        if (rx <= 0 || ry <= 0) break;
        const stRad = (cmd.stAng / 60000) * (Math.PI / 180);
        const swRad = (cmd.swAng / 60000) * (Math.PI / 180);
        const cx = penX - Math.cos(stRad) * rx;
        const cy = penY - Math.sin(stRad) * ry;
        const endRad = stRad + swRad;
        ctx.ellipse(cx, cy, rx, ry, 0, stRad, endRad, swRad < 0);
        penX = cx + Math.cos(endRad) * rx;
        penY = cy + Math.sin(endRad) * ry;
        break;
      }
      case 'close':
        ctx.closePath();
        penX = subX; penY = subY;
        break;
    }
  }
}

export function appendSpreadsheetShapeOutline(
  ctx: CanvasRenderingContext2D, shape: ShapeInfo,
  x: number, y: number, w: number, h: number,
): void {
  if (shape.geom.type === 'custom') {
    for (const path of shape.geom.paths) {
      if (path.fill !== 'none') appendSpreadsheetCustomPath(ctx, path, x, y, w, h);
    }
  } else if (shape.geom.type !== 'preset'
    || !buildPresetGeometryFillPath(ctx, shape.geom.name, x, y, w, h, shape.geom.adj ?? [])) {
    ctx.rect(x, y, w, h);
  }
}

type PathSink = Parameters<typeof traceTrimmedPath>[0];

/** Split a command list into subpaths, each starting at its `moveTo`. */
function splitSubpaths(commands: CorePathCmd[]): CorePathCmd[][] {
  const out: CorePathCmd[][] = [];
  for (const cmd of commands) {
    if (cmd.cmd === 'moveTo' || out.length === 0) out.push([]);
    out[out.length - 1].push(cmd);
  }
  return out;
}

export const decoratedEnd = (end: Stroke['headEnd']): boolean => !!end && end.type !== 'none';

/** Head / tail anchors of custom-geometry paths drawn into (0,0)-(w,h): the
 *  shared core endpoint rule, fed with the subpaths of every path (split at
 *  each `moveTo`, so a closed subpath does not hide an open one's end),
 *  normalized to their path's own coordinate box (arc angles in degrees). */
export function customLineEndAnchors(paths: readonly PathInfo[], w: number, h: number): LineEndAnchors | null {
  if (paths.length === 0) return null;
  const normalized = paths.flatMap(path => splitSubpaths(path.commands.map((cmd): CorePathCmd => {
    const nx = (v: number) => v / path.w, ny = (v: number) => v / path.h;
    switch (cmd.op) {
      case 'moveTo': case 'lineTo': return { cmd: cmd.op, x: nx(cmd.x), y: ny(cmd.y) };
      case 'cubicBezTo': return { cmd: 'cubicBezTo', x1: nx(cmd.x1), y1: ny(cmd.y1), x2: nx(cmd.x2), y2: ny(cmd.y2), x: nx(cmd.x3), y: ny(cmd.y3) };
      case 'quadBezTo': return { cmd: 'quadBezTo', x1: nx(cmd.x1), y1: ny(cmd.y1), x: nx(cmd.x2), y: ny(cmd.y2) };
      case 'arcTo': return { cmd: 'arcTo', wr: nx(cmd.wr), hr: ny(cmd.hr), stAng: cmd.stAng / 60000, swAng: cmd.swAng / 60000 };
      case 'close': return { cmd: 'close' };
    }
  })));
  const ends = getCustGeomEndpoints(normalized);
  // A decoration belongs to its line: a path with `stroke="0"` (§20.1.9.15)
  // draws no line, so its end takes no decoration either.
  const start = paths[0].stroke === false ? null : ends.start;
  const end = paths[paths.length - 1].stroke === false ? null : ends.end;
  const anchor = (p: typeof start) => p && { x: p.x * w, y: p.y * h, angle: Math.atan2(p.dy * h, p.dx * w) };
  return start || end ? { start: anchor(start), end: anchor(end) } : null;
}
