import { overlayPercent } from '@silurus/ooxml-core';
import type { PptxTextRunInfo } from './renderer.js';
import { pptxRunFrameTransform } from './run-frame-transform.js';

export interface PptxRunFrame { div: HTMLDivElement; w: number; h: number; x: number; y: number }

/** Run frame shared by selection and find. Only `cellHorzOverflow` admits the
 * physical cell x clip, which the renderer emits for horizontal bodies alone;
 * other runs, including vertical table cells, keep the shape-frame overflow.
 *
 * A frame without width or height has no box to place its text in by
 * percentages. It gets one of a line's height around the same centre, which
 * `x` and `y` add to the text's place in the frame, and hides nothing.
 */
export function createPptxRunFrame(
  ownerDocument: Document, run: PptxTextRunInfo, cssWidth: number, cssHeight: number,
  pointerEvents: 'all' | 'none', shapeOverflow: 'visible' | 'hidden',
): PptxRunFrame {
  const frame = ownerDocument.createElement('div');
  const cell = run.cellHorzOverflow !== undefined;
  const w = run.shapeW > 0 ? run.shapeW : run.h;
  const h = run.shapeH > 0 ? run.shapeH : run.h;
  const x = (w - run.shapeW) / 2;
  const y = (h - run.shapeH) / 2;
  frame.style.cssText = `position:absolute;` +
    `left:${overlayPercent(run.shapeX - x, cssWidth)};top:${overlayPercent(run.shapeY - y, cssHeight)};` +
    `width:${overlayPercent(w, cssWidth)};height:${overlayPercent(h, cssHeight)};` +
    `pointer-events:${pointerEvents};overflow:${cell || x > 0 || y > 0 ? 'visible' : shapeOverflow};`;
  if (run.cellHorzOverflow === 'clip') {
    // CSS Overflow 3 §3.1: clip + visible retains single-axis clipping, whereas
    // hidden + visible would compute the other axis to auto.
    // https://www.w3.org/TR/css-overflow-3/#overflow-properties
    frame.style.overflowX = 'clip';
    frame.style.overflowY = 'visible';
  }
  const transform = pptxRunFrameTransform(run);
  if (transform) {
    frame.style.transformOrigin = 'center center';
    frame.style.transform = transform;
  }
  return { div: frame, w, h, x, y };
}
