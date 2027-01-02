import type { ChartAnchor, ImageAnchor, ShapeAnchor, ShapeInfo, Worksheet } from '../types.js';

/** One drawing of a worksheet; `index` is its place in the worksheet's list of
 * that kind (for a shape, of its group). */
export type AnchoredDrawing =
  | { kind: 'image'; index: number; anchor: ImageAnchor }
  | { kind: 'shape'; index: number; anchor: ShapeAnchor; shapeIndex: number; shape: ShapeInfo }
  | { kind: 'chart'; index: number; anchor: ChartAnchor };

/** The drawings of a worksheet from bottom to top, for paint and hit testing.
 *
 * ECMA-376 §20.5.2.35 defines the worksheet drawing as an ordered sequence;
 * later objects are visually above earlier objects. A grouped chart can contain
 * a chart frame followed by title/footer text boxes, so ordering by object type
 * (all shapes, then all charts) would put the chart background over those text
 * boxes. Parser-emitted `zOrder` values are byte positions in the selected
 * drawing-part XML and therefore preserve that authored order. Drawings without
 * one come last: images, then shapes, then charts. */
export function drawingsInPaintOrder(ws: Worksheet): AnchoredDrawing[] {
  const drawings: AnchoredDrawing[] = [];
  for (const [index, anchor] of (ws.images ?? []).entries()) drawings.push({ kind: 'image', index, anchor });
  for (const [index, anchor] of (ws.shapeGroups ?? []).entries()) {
    for (const [shapeIndex, shape] of anchor.shapes.entries()) {
      drawings.push({ kind: 'shape', index, anchor, shapeIndex, shape });
    }
  }
  for (const [index, anchor] of (ws.charts ?? []).entries()) drawings.push({ kind: 'chart', index, anchor });
  const zOrder = (drawing: AnchoredDrawing): number =>
    (drawing.kind === 'shape' ? drawing.shape : drawing.anchor).zOrder ?? Number.MAX_SAFE_INTEGER;
  return drawings.sort((a, b) => zOrder(a) - zOrder(b));
}
