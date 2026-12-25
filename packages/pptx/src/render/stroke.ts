/** Resolved fills and outline strokes, shared by shapes, pictures and tables. */
import type { Fill, Stroke } from '../types';
import {
  usesPathShade, currentStrokeBounds, buildCustomPath as buildCustomPathCore,
  resolveFill as resolveFillCore, applyStroke as applyStrokeCore, EMU_PER_PT as PT_TO_EMU,
} from '@silurus/ooxml-core';
import { emuToPx, hexToRgba } from './context.js';

/** Places and weights of {@link powerPointRamp}: a normal distribution's
 * cumulative weight (mean 0.5, deviation 0.25) over [0, 1]. The places close to
 * the ends keep a ramp from black within 1/255 of the curve. */
const RAMP: readonly (readonly [number, number])[] = [
  [0, 0], [1 / 256, 0.0009], [1 / 64, 0.0038], [1 / 32, 0.008], [1 / 12, 0.0262], [1 / 6, 0.0717], [1 / 4, 0.1424],
  [1 / 3, 0.2407], [5 / 12, 0.3632], [1 / 2, 0.5],
];
const ramps = new WeakMap<Fill, Fill>();

/**
 * PowerPoint does not blend a linear gradient of exactly two opaque stops at
 * 0 % and 100 % (ECMA-376 §20.1.8.33) evenly: its PDF exports sample a normal
 * cumulative weight applied at gamma 2.2 (within 0.82/255 over 410 exported
 * functions, #1599). Every other stop list is exported as linear segments and
 * is returned unchanged, as are path gradients and stops with alpha. Canvas
 * interpolates linearly, so the curve is given as more stops. Kept here:
 * Word and Excel are not measured.
 */
function powerPointRamp(fill: Fill | null): Fill | null {
  if (fill?.fillType !== 'gradient' || fill.gradType !== 'linear' || fill.stops.length !== 2) return fill;
  const [from, to] = fill.stops;
  if (from.position !== 0 || to.position !== 1 || from.color.length !== 6 || to.color.length !== 6) return fill;
  let ramp = ramps.get(fill);
  if (!ramp) {
    const light = (color: string) => [0, 2, 4].map((at) => (parseInt(color.slice(at, at + 2), 16) / 255) ** 2.2);
    const a = light(from.color);
    const b = light(to.color);
    const stop = (position: number, weight: number) => ({
      position,
      color: a.map((value, i) => Math.round(255 * (value + (b[i] - value) * weight) ** (1 / 2.2))
        .toString(16).padStart(2, '0')).join(''),
    });
    ramp = {
      ...fill,
      stops: [...RAMP.map(([place, weight]) => stop(place, weight)),
        ...RAMP.slice(0, -1).reverse().map(([place, weight]) => stop(1 - place, 1 - weight))],
    };
    ramps.set(fill, ramp);
  }
  return ramp;
}

/** Context-aware fill resolver that creates a CanvasGradient for gradient
 * fills and a CanvasPattern for preset pattern fills. */
export function resolveShapeFill(
  fill: Fill | null,
  ctx: CanvasRenderingContext2D,
  x: number, y: number, w: number, h: number,
  shapeRotationDeg = 0,
  patternPtToUserUnits = 4 / 3,
  outline?: import('@silurus/ooxml-core').FillOutline,
  paintBounds?: { x: number; y: number; w: number; h: number },
): string | CanvasGradient | CanvasPattern | null {
  return resolveFillCore(powerPointRamp(fill), ctx, x, y, w, h, shapeRotationDeg, patternPtToUserUnits, undefined, outline, paintBounds);
}

/**
 * Build a canvas path from custGeom path commands.
 * Coordinates are in [0,1] relative to the shape bounding box;
 * the renderer maps them to canvas pixels.
 * Tracks pen position so arcTo can compute the ellipse centre correctly.
 */
export const buildCustomPath = buildCustomPathCore;

/**
 * Re-stroke a straight connector under one of the ECMA-376 §20.1.8.42
 * compound-line styles. Each sub-line gets its own offset along the
 * perpendicular and its own thickness; widths are taken from Office's
 * usual interpretation:
 *
 *   dbl       → two equal-thickness lines, each w/3, gap w/3
 *   thinThick → thin (w/4) + gap (w/4) + thick (w/2)
 *   thickThin → thick (w/2) + gap (w/4) + thin (w/4)
 *   tri       → three lines: thin(w/5), thick(w/5*3 ≈ 3w/5), thin(w/5)
 *
 * The starting position of each sub-line is computed so the *outer envelope*
 * stays w wide — i.e. centred on the original geometry. The base stroke
 * already drew at the centre line; we erase it (destination-out) and then
 * paint the compound sub-lines on top so dash/headEnd remain consistent.
 */
export function drawCompoundLine(
  ctx: CanvasRenderingContext2D,
  start: { x: number; y: number },
  end: { x: number; y: number },
  stroke: Stroke,
  cmpd: string,
  scale: number,
  shapeRotationDeg: number,
): void {
  const totalW = Math.max(0.5, emuToPx(stroke.width, scale));
  const dx = end.x - start.x;
  const dy = end.y - start.y;
  const len = Math.hypot(dx, dy);
  if (len === 0) return;
  const px = -dy / len;
  const py = dx / len;

  // sub: relative position along the perpendicular axis (-1..1, with 0 being
  // the centre line) and width as a fraction of totalW.
  type Sub = { offset: number; widthFrac: number };
  let subs: Sub[];
  switch (cmpd) {
    case 'dbl':
      subs = [
        { offset: -1 / 3, widthFrac: 1 / 3 },
        { offset:  1 / 3, widthFrac: 1 / 3 },
      ];
      break;
    case 'thinThick':
      subs = [
        { offset: -3 / 8, widthFrac: 1 / 4 },
        { offset:  1 / 4, widthFrac: 1 / 2 },
      ];
      break;
    case 'thickThin':
      subs = [
        { offset: -1 / 4, widthFrac: 1 / 2 },
        { offset:  3 / 8, widthFrac: 1 / 4 },
      ];
      break;
    case 'tri':
      subs = [
        { offset: -2 / 5, widthFrac: 1 / 5 },
        { offset:  0,     widthFrac: 3 / 5 },
        { offset:  2 / 5, widthFrac: 1 / 5 },
      ];
      break;
    default:
      return;
  }

  ctx.save();
  // 1. Erase the centre line that was already drawn at full width.
  ctx.globalCompositeOperation = 'destination-out';
  ctx.strokeStyle = '#000';
  ctx.lineWidth = totalW + 0.5; // small overshoot to fully erase antialiasing fringe
  ctx.setLineDash([]);
  ctx.beginPath();
  ctx.moveTo(start.x, start.y); ctx.lineTo(end.x, end.y);
  ctx.stroke();

  // 2. Paint each sub-line.
  ctx.globalCompositeOperation = 'source-over';
  const strokePaint = stroke.fill
    ? resolveShapeFill(
        stroke.fill,
        ctx,
        Math.min(start.x, end.x),
        Math.min(start.y, end.y),
        Math.max(1, Math.abs(end.x - start.x)),
        Math.max(1, Math.abs(end.y - start.y)),
        shapeRotationDeg,
        scale * PT_TO_EMU,
      )
    : null;
  ctx.strokeStyle = strokePaint ?? hexToRgba(stroke.color);
  for (const sub of subs) {
    const ox = px * (totalW * sub.offset);
    const oy = py * (totalW * sub.offset);
    ctx.lineWidth = Math.max(0.5, totalW * sub.widthFrac);
    ctx.beginPath();
    ctx.moveTo(start.x + ox, start.y + oy);
    ctx.lineTo(end.x + ox, end.y + oy);
    if (stroke.fill && usesPathShade(stroke.fill)) {
      // Parallel compound segments have different offsets and widths. Resolve
      // after building each real segment, with the common authored shade frame.
      const paint = resolveShapeFill(stroke.fill, ctx,
        Math.min(start.x, end.x), Math.min(start.y, end.y),
        Math.max(1, Math.abs(end.x - start.x)), Math.max(1, Math.abs(end.y - start.y)),
        shapeRotationDeg, scale * PT_TO_EMU, undefined, currentStrokeBounds(ctx));
      if (paint) ctx.strokeStyle = paint;
    }
    ctx.stroke();
  }
  ctx.restore();
}

export function applyStroke(
  ctx: CanvasRenderingContext2D,
  stroke: Stroke | null,
  scale: number,
  bounds?: { x: number; y: number; w: number; h: number },
  shapeRotationDeg = 0,
) {
  // `scale` is EMU → px factor (canvasWidthPx / slideWidthEMU).
  applyStrokeCore(ctx, stroke, scale);
  if (stroke?.fill && bounds) {
    const paint = resolveShapeFill(
      stroke.fill,
      ctx,
      bounds.x,
      bounds.y,
      bounds.w,
      bounds.h,
      shapeRotationDeg,
      scale * PT_TO_EMU,
      undefined, currentStrokeBounds(ctx),
    );
    if (paint) ctx.strokeStyle = paint;
  }
}
