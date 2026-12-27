import type { LineBoundary } from '../line-layout.js';
import { hasEngineProvenance, sealEngineDerivedPlainData } from './plain-data.js';
import type { ParagraphBorderEdges } from './paragraph-border-adjacency.js';
import type { ParagraphLayout } from './types.js';

/** A paragraph of a table cell and the number of its lines above a page or
 * column cut. */
export interface CellParagraphCut {
  readonly paragraph: ParagraphLayout;
  readonly lineStart: number;
}

/** What laying out the rest of a cell paragraph needs of its acquisition. */
type CellParagraphAcquisition = Readonly<{
  lineEndBoundaries: readonly LineBoundary[];
  borderEdges?: ParagraphBorderEdges;
}>;

// Keyed by the lines: a layout is copied with other spacing or placement
// around the same lines. Entries end with the layout.
const acquisitions = new WeakMap<ParagraphLayout['lines'], CellParagraphAcquisition>();

export function rememberCellParagraphAcquisition(
  layout: ParagraphLayout, lineEndBoundaries: readonly LineBoundary[], borderEdges?: ParagraphBorderEdges,
): void {
  if (lineEndBoundaries.length !== layout.lines.length) return;
  acquisitions.set(layout.lines, { lineEndBoundaries, ...(borderEdges ? { borderEdges } : {}) });
}

export const cellParagraphAcquisition = (layout: ParagraphLayout): CellParagraphAcquisition | undefined =>
  acquisitions.get(layout.lines);

/** `slice` holds the lines of the paragraph from the cut on. */
export function rememberCellParagraphSlice(slice: ParagraphLayout, { paragraph, lineStart }: CellParagraphCut): void {
  const whole = acquisitions.get(paragraph.lines);
  if (whole) rememberCellParagraphAcquisition(slice, whole.lineEndBoundaries.slice(lineStart), whole.borderEdges);
}

/** Freezes a layout made of frozen parts of `sources`. A table snapshot then
 * shares its lines in place of copying them, which would lose their entry. */
export function derivedCellParagraph(layout: ParagraphLayout, sources: readonly ParagraphLayout[]): ParagraphLayout {
  return sources.every(hasEngineProvenance)
    ? sealEngineDerivedPlainData(layout, 'ParagraphLayout', sources, true) : Object.freeze(layout);
}

/** The latest rest of a cut paragraph: the passes of one page ask for it
 * again and compare it by identity. */
const joined = new WeakMap<ParagraphLayout, Readonly<{
  lineStart: number; restLines: ParagraphLayout['lines']; layout: ParagraphLayout;
}>>();

/** `rest`, laid out from the text after the cut, behind the lines above the
 * cut, which stand on earlier pages: line counts, cursors and widow control
 * go on in the paragraph as a whole, and a later cut finds its text too. */
export function joinCutParagraph({ paragraph, lineStart }: CellParagraphCut, rest: ParagraphLayout): ParagraphLayout {
  const known = joined.get(paragraph);
  if (known?.lineStart === lineStart && known.restLines === rest.lines) return known.layout;
  const above = acquisitions.get(paragraph.lines);
  const below = acquisitions.get(rest.lines);
  const layout = derivedCellParagraph(
    { ...rest, lines: [...paragraph.lines.slice(0, lineStart), ...rest.lines] }, [paragraph, rest],
  );
  if (above && below) {
    rememberCellParagraphAcquisition(
      layout,
      [...above.lineEndBoundaries.slice(0, lineStart), ...below.lineEndBoundaries],
      below.borderEdges,
    );
  }
  joined.set(paragraph, { lineStart, restLines: rest.lines, layout });
  return layout;
}
