import { createMarkSession, type LocatedPlace } from '@silurus/ooxml-core/internal/find-controller';
import type { MarkSession } from '@silurus/ooxml-core';
import type { CanvasViewerErrorRouter } from '@silurus/ooxml-core/internal/canvas-viewer-mechanics';
import { buildPptxHighlightLayer, sliceRects } from './find-highlight-layer.js';
import type { PptxFindController, PptxMatchLocation } from './find';
import type { MarkStart } from './mark-locator';
import { textContainersOf } from './places.js';
import { findPlacedElements, slidesOf, type PptxPresentation } from './presentation';
import { subscribePptxLayout } from './presentation-layout-events.js';
import type { PptxTextRunInfo } from './renderer';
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
  reveal(at: LocatedPlace['units'][number], current: () => boolean, markStart: MarkStart): Promise<void>;
}

/** What mark-viewer.ts uses of the viewer. That module is loaded with the first
 * marks; if it imported these itself, the bundler would take their modules out
 * of the entry's chunk into several shared ones. */
const markAccess = {
  buildPptxHighlightLayer, findPlacedElements, sliceRects, slidesOf, subscribePptxLayout, textContainersOf,
};
export type PptxMarkAccess = typeof markAccess;

/** The mark sessions that both PPTX viewers create. */
export function createPptxMarkSession(
  find: PptxFindController, host: PptxMarkHost,
): MarkSession<PptxPlace, PptxMatchLocation> {
  return createMarkSession<PptxPlace, PptxMatchLocation, PptxTextRunInfo>(find, {
    ready: () => host.presentation() !== null,
    redraw: () => { if (host.presentation()) host.redraw(); },
    own: (wait) => host.errors.ownBackgroundLifecycle(wait),
    load: async (cursor) => (await import('./mark-viewer.js')).createPptxMarkControl(cursor, find, host, markAccess),
  });
}
