/**
 * IX2 pptx find-highlight overlay.
 *
 * The highlight twin of {@link buildPptxTextLayer}: it draws a visible box per
 * matched run-slice, grouped into one positioned + rotated `<div>` per shape
 * frame exactly as the selection overlay groups its transparent spans, so a box
 * tracks the drawn (rotated) text. Riding the same shape-grouped DOM overlay
 * (rather than a canvas draw pass) means highlights rotate with their shape and
 * compose with the selection / hyperlink layer.
 *
 * A slice's horizontal extent within its run is the shared core
 * `sliceHorizontalExtent` of each part of one direction, measured against the run's font; the box's vertical
 * extent is the run's line box (`h`). Upright digits in vertical text take the
 * run's own advance (`w`) and share its line box instead. Boxes are placed in the shape's own
 * coordinate frame (`inShapeX`/`inShapeY`), so the shape div's `rotate()` lays
 * them along the glyphs. The active match uses a distinct emphasis colour.
 */
import {
  getDefaultBidiEngine,
  hasStrongRtl,
  sliceHorizontalExtent,
  overlayPercent,
  type FindHighlightColors,
  type MatchRunSlice,
} from '@silurus/ooxml-core';
import type { PptxTextRunInfo } from './renderer';
import type { InternalTextRunInfo } from './render/context.js';
import { pptxRunFrameKey, pptxRunFrameTransform } from './run-frame-transform.js';
import { createPptxRunFrame, type PptxRunFrame } from './run-frame-dom.js';

export interface PptxHighlightMatch {
  slices: MatchRunSlice[];
  active: boolean;
  /** The colour the match's term asked for, if any. */
  color?: string;
}

/** What the engine gives to letters without a level (BidiEngine). */
const REMOVED_LEVEL = 255;

/** Browser find-bar palette (translucent so glyphs stay legible). */
export const DEFAULT_FIND_HIGHLIGHT = 'rgba(255, 214, 0, 0.42)';
export const DEFAULT_FIND_ACTIVE_HIGHLIGHT = 'rgba(255, 140, 0, 0.55)';

/** Format-specific compatibility alias for the shared colour contract. */
export type PptxHighlightColors = FindHighlightColors;

/**
 * Populate a highlight overlay layer with a box per matched run-slice, grouped
 * by shape frame (with the shape's rotation) so each box lands on the drawn
 * glyphs.
 *
 * All coordinates are PERCENTAGES of `cssWidth`/`cssHeight`, and the container's
 * own size is left untouched (`width:100%;height:100%` from the caller), so the
 * highlights track the canvas's ACTUAL rendered box even when a consumer scales
 * the canvas down with external CSS — mirroring {@link buildPptxTextLayer}.
 *
 * @param layer     the overlay div (cleared here; sized `100%` by the caller).
 * @param runs      the slide's runs (same array the slide was rendered from).
 * @param matches   the slide's matches (run-slices + active flag).
 * @param cssWidth  the slide's intended CSS width (px, number) — the % denominator.
 * @param cssHeight the slide's intended CSS height (px, number) — the % denominator.
 * @param measureForFont returns a width-measurer primed with a run's font.
 * @param colors    optional colour overrides.
 */
export function buildPptxHighlightLayer(
  layer: HTMLDivElement,
  runs: PptxTextRunInfo[],
  matches: PptxHighlightMatch[],
  cssWidth: number,
  cssHeight: number,
  measureForFont: (font: string) => (s: string) => number,
  colors: PptxHighlightColors = {},
): void {
  layer.innerHTML = '';

  const matchColor = colors.match ?? DEFAULT_FIND_HIGHLIGHT;
  const activeColor = colors.active ?? DEFAULT_FIND_ACTIVE_HIGHLIGHT;

  // One positioned + rotated div per shape frame (keyed like the text layer), so
  // boxes inside it inherit the shape's rotation. Reused across matches/slices.
  // The frame is placed as a % of the slide box (so it tracks the scaled canvas)
  // with % width/height too, so the boxes inside (positioned as % of THIS frame)
  // scale with it under the shape's rotate().
  const ownerDocument = layer.ownerDocument ?? document;
  const shapeMap = new Map<string, PptxRunFrame>();
  const shapeDiv = (run: PptxTextRunInfo): PptxRunFrame => {
    const transform = pptxRunFrameTransform(run);
    const key = pptxRunFrameKey(run, transform);
    let entry = shapeMap.get(key);
    if (!entry) {
      const frame = createPptxRunFrame(ownerDocument, run, cssWidth, cssHeight, 'none');
      entry = frame;
      shapeMap.set(key, entry);
      layer.appendChild(frame.div);
    }
    return entry;
  };

  for (const match of matches) {
    const fill = match.active ? activeColor : match.color ?? matchColor;
    for (const slice of match.slices) {
      const run = runs[slice.runIndex];
      if (!run) continue;
      for (const rect of sliceRects(run, slice, measureForFont)) {
        const shape = shapeDiv(run);
        const box = ownerDocument.createElement('div');
        // Placed as a % of the shape frame (shapeW/shapeH), so the box scales with
        // the frame when the whole overlay is scaled down by external CSS.
        box.style.cssText =
          `position:absolute;` +
          `left:${overlayPercent(run.inShapeX + rect.x + shape.x, shape.w)};top:${overlayPercent(run.inShapeY + rect.y + shape.y, shape.h)};` +
          `width:${overlayPercent(rect.w, shape.w)};height:${overlayPercent(rect.h, shape.h)};` +
          `pointer-events:none;`;
        // Set as a property: a colour cannot add further declarations.
        box.style.background = fill;
        shape.div.appendChild(box);
      }
    }
  }
}

/** The extents of a slice along its run, in reading order. The run is drawn as
 * one text, in which the browser orders the letters by their own directions. */
function sliceExtents(
  run: PptxTextRunInfo, start: number, end: number, measure: (text: string) => number,
): { x: number; width: number }[] {
  const { text } = run;
  const rtl = (run as InternalTextRunInfo).__rtl === true;
  if (!rtl && !hasStrongRtl(text)) return [sliceHorizontalExtent(text, start, end, measure)];
  const engine = getDefaultBidiEngine();
  const { levels } = engine.computeLevels(text, rtl ? 'rtl' : 'ltr');
  // Controls, which have no level, go with the text before them.
  const parts: { start: number; end: number; level: number; x: number }[] = [];
  for (const [index, level] of levels.entries()) {
    const last = parts.at(-1);
    if (last && (level === last.level || level === REMOVED_LEVEL)) last.end++;
    else parts.push({ start: index, end: index + 1, level: level === REMOVED_LEVEL ? Number(rtl) : level, x: 0 });
  }
  let x = 0;
  for (const index of engine.reorderVisual(Uint8Array.from(parts, ({ level }) => level), 0, parts.length)) {
    parts[index].x = x;
    x += measure(text.slice(parts[index].start, parts[index].end));
  }
  const extents: { x: number; width: number }[] = [];
  for (const part of parts) {
    const from = Math.max(start, part.start);
    const to = Math.min(end, part.end);
    if (from >= to) continue;
    const own = text.slice(part.start, part.end);
    const extent = sliceHorizontalExtent(own, from - part.start, to - part.start, measure);
    extent.x = part.x + (part.level % 2 ? measure(own) - extent.x - extent.width : extent.x);
    const last = extents.at(-1);
    if (last && (Math.abs(last.x + last.width - extent.x) < 0.01 || Math.abs(extent.x + extent.width - last.x) < 0.01)) {
      last.x = Math.min(last.x, extent.x);
      last.width += extent.width;
    } else extents.push(extent);
  }
  return extents;
}

/** What a slice of `run` covers, from the run's own corner, in reading order:
 * one box, or several where the slice mixes directions; nothing when none of
 * it is visible. */
export function sliceRects(
  run: PptxTextRunInfo, { start, end }: Pick<MatchRunSlice, 'start' | 'end'>,
  measureForFont: (font: string) => (s: string) => number,
): { x: number; y: number; w: number; h: number }[] {
  const measure = measureForFont(run.font);
  return sliceExtents(run, start, end, measure).flatMap(({ x, width }) => {
    if (width <= 0) return [];
    let rect = { x, y: 0, w: width, h: run.h };
    if ((run as InternalTextRunInfo).__upright) {
      // Upright digits lie across the line: the first one above the second.
      const across = run.h / measure(run.text);
      rect = { x: 0, y: run.h - (x + width) * across, w: run.w, h: width * across };
    }
    if (run.cellHorzOverflow === 'clip') {
      // The frame clips at its sides (createPptxRunFrame).
      const left = Math.max(rect.x, -run.inShapeX);
      rect = { ...rect, x: left, w: Math.min(rect.x + rect.w, run.shapeW - run.inShapeX) - left };
    }
    return rect.w > 0 ? [rect] : [];
  });
}
