/** Resolved fills and outline strokes, shared by shapes, pictures and tables. */
import type { Fill, Stroke } from '../types';
import {
  usesPathShade, currentStrokeBounds, buildCustomPath as buildCustomPathCore,
  resolveFill as resolveFillCore, applyStroke as applyStrokeCore, EMU_PER_PT as PT_TO_EMU,
} from '@silurus/ooxml-core';
import { emuToPx, hexToRgba } from './context.js';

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
  return resolveFillCore(fill, ctx, x, y, w, h, shapeRotationDeg, patternPtToUserUnits, undefined, outline, paintBounds);
}

/**
 * The box a linear gradient line spans: PowerPoint's PDF exports run it over
 * the stroked outline (rectangles, ellipses, lines and bent connectors at 0°,
 * 45° and 90°), half the line width past the geometry. A horizontal or
 * vertical line ends flat, so it grows across itself only. Path shades and
 * tiled gradients keep the geometry's box.
 */
export function strokeFrame(
  stroke: Stroke, box: { x: number; y: number; w: number; h: number }, scale: number,
): { x: number; y: number; w: number; h: number } {
  if (stroke.fill?.fillType !== 'gradient' || stroke.fill.gradType !== 'linear'
    || Object.values(stroke.fill.tileRect ?? {}).some(Boolean)) return box;
  const half = emuToPx(stroke.width, scale) / 2;
  // The parser gives a connector without height 1 EMU.
  const flat = emuToPx(1, scale);
  const dx = box.w <= flat || box.h > flat ? half : 0;
  const dy = box.h <= flat || box.w > flat ? half : 0;
  return { x: box.x - dx, y: box.y - dy, w: box.w + 2 * dx, h: box.h + 2 * dy };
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
  const frame = strokeFrame(stroke, {
    x: Math.min(start.x, end.x), y: Math.min(start.y, end.y), w: Math.abs(dx), h: Math.abs(dy),
  }, scale);
  const strokePaint = stroke.fill
    ? resolveShapeFill(
        stroke.fill,
        ctx,
        frame.x,
        frame.y,
        Math.max(1, frame.w),
        Math.max(1, frame.h),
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
    const frame = strokeFrame(stroke, bounds, scale);
    const paint = resolveShapeFill(
      stroke.fill,
      ctx,
      frame.x,
      frame.y,
      frame.w,
      frame.h,
      shapeRotationDeg,
      scale * PT_TO_EMU,
      undefined, currentStrokeBounds(ctx),
    );
    if (paint) ctx.strokeStyle = paint;
  }
}
