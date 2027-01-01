import type { Stroke } from '../types/common';
import { drawingmlLineDashArray, shapeStrokeDashArray } from '../draw/dash';
import { canvasLineJoin } from '../draw/line-join';
export interface ResolvedStrokeGeometry {
  readonly lineWidth: number;
  readonly lineCap: 'butt' | 'round' | 'square';
  readonly lineJoin: 'round' | 'bevel' | 'miter';
  readonly miterLimit: number;
  readonly dash: readonly number[];
}
/** One shared owner for stroke-width/dash/cap normalization. */
export function resolveStrokeGeometry(stroke: Stroke | null, scale: number): ResolvedStrokeGeometry {
  if (!Number.isFinite(scale) || scale < 0) throw new RangeError('Invalid DrawingML stroke scale');
  if (!stroke) return Object.freeze({ lineWidth: 0, lineCap: 'butt', lineJoin: 'miter', miterLimit: 10, dash: Object.freeze([]) });
  if (!Number.isFinite(stroke.width)) throw new RangeError('Invalid DrawingML stroke width');
  const lw = Math.max(0.5, stroke.width * scale);
  const dash = stroke.customDash != null
    ? drawingmlLineDashArray(stroke.customDash, null, lw)
    : stroke.dashStyle ? shapeStrokeDashArray(stroke.dashStyle, lw, stroke.lineCap) : [];
  const requestedCap = stroke.lineCap ?? 'butt';
  const hasZeroDash = dash.some((length, index) => index % 2 === 0 && length === 0);
  const value = { lineWidth: lw, lineCap: requestedCap === 'butt' && hasZeroDash ? 'square' as const : requestedCap,
    // §20.1.8.43 gives a:miter@lim no default. Without it Office keeps a tip
    // of 5.8 times the width and cuts one of 9.6; its own files, VML and the
    // binary formats all say 8. A limit below 1, 0 included (CT_LineJoinMiterProperties
    // allows it), cuts every corner, as 1 does; the canvas takes no 0.
    lineJoin: canvasLineJoin(stroke.lineJoin), miterLimit: Math.max(1, stroke.miterLimit ?? 8), dash: Object.freeze(dash) };
  if (!Number.isFinite(value.lineWidth) || !Number.isFinite(value.miterLimit)
    || !value.dash.every((v) => Number.isFinite(v) && v >= 0)) throw new RangeError('Invalid resolved DrawingML stroke');
  return Object.freeze(value);
}
