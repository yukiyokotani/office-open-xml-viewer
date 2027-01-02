import {
  createMarkSession, measureBoxes, type LocatedPlace,
} from '@silurus/ooxml-core/internal/find-controller';
import type { MarkSession } from '@silurus/ooxml-core';
import type { CanvasViewerErrorRouter } from '@silurus/ooxml-core/internal/canvas-viewer-mechanics';
import type { DocxDocument } from './document';
import { buildDocxHighlightLayer } from './find-highlight-layer.js';
import type { DocxFindController, DocxMatchLocation } from './find';
import { documentLayoutRuntimeOf } from './layout/runtime-state.js';
import { placeRunRect, runGlyphRects } from './overlay-geometry.js';
import type { DocxPlace, DocxTextRunInfo } from './types';

interface DocxMarkHost {
  /** The document, unless the viewer is destroyed. */
  document(): DocxDocument | null;
  errors: CanvasViewerErrorRouter;
  mounted(): number[];
  layer(page: number): HTMLDivElement | null | undefined;
  /** The CSS size of the page that `runs` were collected at. */
  size(page: number, runs: readonly DocxTextRunInfo[]): { width: number; height: number };
  measure(font: string, lang?: string): (text: string) => number;
  redraw(): void;
  reveal(at: LocatedPlace['units'][number], current: () => boolean): Promise<void>;
}

/** The mark sessions that both DOCX viewers create. */
export function createDocxMarkSession(
  find: DocxFindController, host: DocxMarkHost,
): MarkSession<DocxPlace, DocxMatchLocation> {
  return createMarkSession<DocxPlace, DocxMatchLocation>(find, {
    ready: () => host.document() !== null,
    locate: (places) => documentLayoutRuntimeOf(host.document()!).locatePlaces!(places),
    location: (page) => ({ page }),
    own: (wait) => host.errors.ownBackgroundLifecycle(wait),
    layout: (change) => Promise.race([change, host.document()?.waitUntilLayoutComplete() ?? change]),
    async collect() {
      const document = host.document();
      if (find.anyEngaged && document) {
        await find.ensureRuns(host.mounted().filter((page) => page < document.pageCount));
      }
    },
    redraw: () => { if (host.document()) host.redraw(); },
    reveal: (at, current) => host.reveal(at, current),
    clientRects: (units) => units.flatMap(({ unit, slices }) => {
      const layer = host.mounted().includes(unit) ? host.layer(unit) : undefined;
      const runs = find.pageRuns(unit);
      if (!layer || !runs) return [];
      const { width, height } = host.size(unit, runs);
      return measureBoxes(layer, (into) => buildDocxHighlightLayer(
        into, runs, [{ slices, active: false }], width, height, (font, lang) => host.measure(font, lang)));
    }),
    report: (error) => host.errors.report(error),
  });
}

/** Where the marked text starts on its page, in the coordinates of `runs`. */
export function markStart(
  runs: readonly DocxTextRunInfo[], slices: LocatedPlace['units'][number]['slices'],
): { x: number; y: number } | undefined {
  for (const { runIndex, start, end } of slices) {
    const run = runs[runIndex];
    const rect = run && runGlyphRects(run, start, end)[0];
    if (rect) return placeRunRect(run, rect);
  }
  return undefined;
}
