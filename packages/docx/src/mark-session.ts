import { createMarkSession, type LocatedPlace } from '@silurus/ooxml-core/internal/find-controller';
import { containerText, type MarkSession } from '@silurus/ooxml-core';
import type { CanvasViewerErrorRouter } from '@silurus/ooxml-core/internal/canvas-viewer-mechanics';
import type { DocxDocument } from './document';
import { buildDocxHighlightLayer } from './find-highlight-layer.js';
import type { DocxFindController, DocxMatchLocation } from './find';
import { documentLayoutRuntimeOf } from './layout/runtime-state.js';
import type { MarkStart } from './mark-viewer';
import { placeRunRect, runGlyphRects } from './overlay-geometry.js';
import type { DocxPlace, DocxTextRunInfo } from './types';

export interface DocxMarkHost {
  /** The document, unless the viewer is destroyed. */
  document(): DocxDocument | null;
  errors: CanvasViewerErrorRouter;
  mounted(): number[];
  layer(page: number): HTMLDivElement | null | undefined;
  /** The CSS size of the page that `runs` were collected at. */
  size(page: number, runs: readonly DocxTextRunInfo[]): { width: number; height: number };
  measure(font: string, lang?: string): (text: string) => number;
  redraw(): void;
  reveal(at: LocatedPlace['units'][number], current: () => boolean, markStart: MarkStart): Promise<void>;
}

/** What mark-viewer.ts uses of the viewer. That module is loaded with the first
 * marks; if it imported these itself, the bundler would take their modules out
 * of the entry's chunk into several shared ones. */
const markAccess = { buildDocxHighlightLayer, containerText, documentLayoutRuntimeOf, placeRunRect, runGlyphRects };
export type DocxMarkAccess = typeof markAccess;

/** The mark sessions that both DOCX viewers create. */
export function createDocxMarkSession(
  find: DocxFindController, host: DocxMarkHost,
): MarkSession<DocxPlace, DocxMatchLocation> {
  return createMarkSession<DocxPlace, DocxMatchLocation, DocxTextRunInfo>(find, {
    ready: () => host.document() !== null,
    redraw: () => { if (host.document()) host.redraw(); },
    own: (wait) => host.errors.ownBackgroundLifecycle(wait),
    load: async (cursor) => (await import('./mark-viewer.js')).createDocxMarkControl(cursor, find, host, markAccess),
  });
}
