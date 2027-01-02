import { MarkControl, measureBoxes, type LocatedPlace } from '@silurus/ooxml-core/internal/mark-control';
import type { MarkCursor } from '@silurus/ooxml-core/internal/find-controller';
import type { DocxFindController, DocxMatchLocation } from './find';
import type { DocxMarkAccess, DocxMarkHost } from './mark-session';
import type { DocxPlace, DocxTextRunInfo } from './types';

/** Where the marked text starts on its page, in the coordinates of `runs`. */
export type MarkStart = (
  runs: readonly DocxTextRunInfo[], slices: LocatedPlace['units'][number]['slices'],
) => { x: number; y: number } | undefined;

/** What the marks of both DOCX viewers need. This module is loaded with the
 * first ones. */
export function createDocxMarkControl(
  cursor: MarkCursor<DocxPlace, DocxMatchLocation, DocxTextRunInfo>, find: DocxFindController, host: DocxMarkHost, access: DocxMarkAccess,
): MarkControl<DocxPlace, DocxMatchLocation> {
  /** Where the marked text starts on its page. */
  const markStart: MarkStart = (runs, slices) => {
    for (const { runIndex, start, end } of slices) {
      const run = runs[runIndex];
      const rect = run && access.runGlyphRects(run, start, end)[0];
      if (rect) return access.placeRunRect(run, rect);
    }
    return undefined;
  };
  return new MarkControl(cursor, {
    locate: (places) => access.documentLayoutRuntimeOf(host.document()!).locatePlaces!(places, access.containerText),
    location: (page) => ({ page }),
    layout: (change) => Promise.race([change, host.document()?.waitUntilLayoutComplete() ?? change]),
    async collect() {
      const document = host.document();
      if (find.anyEngaged && document) {
        await find.ensureRuns(host.mounted().filter((page) => page < document.pageCount));
      }
    },
    redraw: () => { if (host.document()) host.redraw(); },
    reveal: (at, current) => host.reveal(at, current, markStart),
    clientRects: (units) => units.flatMap(({ unit, slices }) => {
      const layer = host.mounted().includes(unit) ? host.layer(unit) : undefined;
      const runs = cursor.drawnRuns(unit);
      if (!layer || !runs) return [];
      const { width, height } = host.size(unit, runs);
      return measureBoxes(layer, (into) => access.buildDocxHighlightLayer(
        into, runs, [{ slices, active: false }], width, height, (font, lang) => host.measure(font, lang)));
    }),
    report: (error) => host.errors.report(error),
  });
}
