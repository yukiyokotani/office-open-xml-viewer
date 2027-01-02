/** Sheet space to canvas space: column and row offsets and the right-to-left mirror. */
import type { GridAxisGeometry } from '../internal/grid-axis-geometry.js';

/**
 * Sheet-level right-to-left horizontal mirror (ECMA-376 §18.3.1.87
 * `<sheetView rightToLeft>`). The grid is always laid out left-to-right
 * internally; an RTL sheet is produced by mirroring every horizontal extent
 * about the canvas width. A left-anchored rect `[x, x + w]` maps to
 * `[canvasW - x - w, canvasW - x]`.
 *
 * Because the LTR layout puts the row-header strip at `[0, HEADER_W]` and the
 * cell area at `[HEADER_W, canvasW]`, mirroring moves the header strip to the
 * right edge and the cell area to `[0, canvasW - HEADER_W]`, matching Excel.
 *
 * This is the SINGLE source of truth for the RTL x transform. The Canvas
 * renderer, the selection overlay, and pointer hit-testing must all use it so
 * that a cell drawn at screen-x is the same cell a click at screen-x resolves
 * to, at every scroll offset. `canvasW` is the CSS-pixel width of the drawing
 * surface (`canvasArea.clientWidth`), identical to `ctx.canvas.width / dpr`.
 *
 * The transform is an involution: applying it to a screen point recovers the
 * logical-LTR point (`rtlMirrorX(rtlMirrorX(x, w, W), w, W) === x`), so the
 * same function serves both cell→px (draw) and px→cell (hit-test, with w = 0
 * for a point).
 */
export function rtlMirrorX(x: number, w: number, canvasW: number): number {
  return canvasW - x - w;
}

/** Map a logical-LTR anchored-object rectangle into sheet display space.
 * Sheet RTL mirrors placement only; the object contents and width stay intact. */
export function sheetAnchoredRectX(
  x: number,
  width: number,
  canvasWidth: number,
  rtl: boolean,
): number {
  return rtl ? rtlMirrorX(x, width, canvasWidth) : x;
}

/** Sum scaled column widths for cols 1..n-1 (sheet-space X of col n in scaled px). */
export function sheetXForCol(
  axis: GridAxisGeometry,
  col1: number, // 1-indexed column number
): number {
  return axis.offsetOf(col1);
}

/** Sum scaled row heights for rows 1..n-1 (sheet-space Y of row n in scaled px). */
export function sheetYForRow(
  axis: GridAxisGeometry,
  row1: number, // 1-indexed row number
): number {
  return axis.offsetOf(row1);
}
