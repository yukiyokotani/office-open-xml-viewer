import {
  createMarkSession, measureBoxes, type LocatedPlace,
} from '@silurus/ooxml-core/internal/find-controller';
import type { MarkSession } from '@silurus/ooxml-core';
import type { CanvasViewerErrorRouter } from '@silurus/ooxml-core/internal/canvas-viewer-mechanics';
import { buildPptxHighlightLayer, sliceRect } from './find-highlight-layer.js';
import type { PptxFindController, PptxMatchLocation } from './find';
import type { PptxMarkLocator } from './mark-locator';
import { textContainersOf } from './places.js';
import { findPlacedElements, slidesOf, type PptxPresentation } from './presentation';
import { subscribePptxLayout } from './presentation-layout-events.js';
import type { PptxPlace } from './types';

export interface PptxMarkHost {
  /** The presentation, unless the viewer is destroyed. */
  presentation(): PptxPresentation | null;
  errors: CanvasViewerErrorRouter;
  mounted(): number[];
  layer(slide: number): HTMLDivElement | null | undefined;
  /** Whether the viewer leaves the slide out now. */
  hidden(slide: number): boolean;
  measure(font: string): (text: string) => number;
  redraw(): void;
  reveal(at: LocatedPlace['units'][number], current: () => boolean): Promise<void>;
}

/** What mark-locator.ts uses of the viewer. That module is loaded with the first
 * marks; if it imported these itself, the bundler would take their modules out
 * of the entry's chunk into several shared ones. */
const markAccess = { findPlacedElements, sliceRect, slidesOf, subscribePptxLayout, textContainersOf };
export type PptxMarkAccess = typeof markAccess;

/** The mark sessions that both PPTX viewers create. */
export function createPptxMarkSession(
  find: PptxFindController, host: PptxMarkHost,
): MarkSession<PptxPlace, PptxMatchLocation> {
  let locator: PptxMarkLocator | undefined;
  return createMarkSession<PptxPlace, PptxMatchLocation>(find, {
    ready: () => host.presentation() !== null,
    locate: async (places, first) => {
      locator ??= (await import('./mark-locator.js')).createPptxMarkLocator(find, host, markAccess);
      return host.presentation() ? locator.locate(places, first) : [];
    },
    location: (slide) => ({ slide }),
    own: (wait) => host.errors.ownBackgroundLifecycle(wait),
    layout: (change) => locator!.layout(change),
    // The slides with marks are known from looking them up.
    collect: async () => {},
    redraw: () => { if (host.presentation()) host.redraw(); },
    reveal: (at, current) => host.reveal(at, current),
    clientRects: (units) => units.flatMap(({ unit, slices }) => {
      const layer = host.mounted().includes(unit) ? host.layer(unit) : undefined;
      const runs = find.slideRuns(unit);
      const presentation = host.presentation();
      if (!layer || !runs || !presentation) return [];
      // Boxes are placed in shares of the slide, whatever its size.
      const width = find.runsWidth(runs) ?? presentation.slideWidth;
      return measureBoxes(layer, (into) => buildPptxHighlightLayer(
        into, runs, [{ slices, active: false }], width, width * presentation.slideHeight / presentation.slideWidth,
        (font) => host.measure(font)));
    }),
    report: (error) => host.errors.report(error),
  });
}
