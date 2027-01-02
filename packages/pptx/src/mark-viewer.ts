import { MarkControl, measureBoxes } from '@silurus/ooxml-core/internal/mark-control';
import type { MarkCursor } from '@silurus/ooxml-core/internal/find-controller';
import type { PptxFindController, PptxMatchLocation } from './find';
import { createPptxMarkLocator, markStart } from './mark-locator.js';
import type { PptxMarkAccess, PptxMarkHost } from './mark-session';
import type { PptxTextRunInfo } from './renderer';
import type { PptxPlace } from './types';

/** What the marks of both PPTX viewers need. This module is loaded with the
 * first ones. */
export function createPptxMarkControl(
  cursor: MarkCursor<PptxPlace, PptxMatchLocation, PptxTextRunInfo>, find: PptxFindController, host: PptxMarkHost, access: PptxMarkAccess,
): MarkControl<PptxPlace, PptxMatchLocation> {
  const locator = createPptxMarkLocator(find, host, access);
  return new MarkControl(cursor, {
    locate: locator.locate,
    location: (slide) => ({ slide }),
    more: locator.more,
    layout: locator.layout,
    // The slides with marks are known from looking them up.
    collect: async () => {},
    redraw: () => { if (host.presentation()) host.redraw(); },
    reveal: (at, current) => host.reveal(at, current, (runs, slices) =>
      markStart(runs, slices, (font) => host.measure(font), access.sliceRects)),
    clientRects: (units) => units.flatMap(({ unit, slices }) => {
      const layer = host.mounted().includes(unit) ? host.layer(unit) : undefined;
      const runs = cursor.drawnRuns(unit);
      const presentation = host.presentation();
      if (!layer || !runs || !presentation) return [];
      // Boxes are placed in shares of the slide, whatever its size.
      const width = find.runsWidth(runs) ?? presentation.slideWidth;
      return measureBoxes(layer, (into) => access.buildPptxHighlightLayer(
        into, runs, [{ slices, active: false }], width, width * presentation.slideHeight / presentation.slideWidth,
        (font) => host.measure(font)));
    }),
    report: (error) => host.errors.report(error),
  });
}
