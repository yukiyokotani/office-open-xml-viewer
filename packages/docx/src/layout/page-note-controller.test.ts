import { describe, expect, it } from 'vitest';
import { LayoutInvariantError } from './diagnostics.js';
import type { PageNoteFlow } from './page-note-area.js';
import { PageNoteController, PageNoteReplay } from './page-note-controller.js';

const area = (heightPt: number) => ({
  heightPt, remaining: [], chunks: [{ layout: { source: { storyInstance: 'n' } } }],
}) as unknown as PageNoteFlow;

describe('PageNoteController', () => {
  it('reports a balanced area that loses its reference as a layout that does not converge', () => {
    const controller = new PageNoteController([], 100, () => area(10), true);
    const replays = (step: () => void) => expect(step).toThrow(PageNoteReplay);
    replays(() => controller.discover(['n'], false));
    // The trial at full capacity holds the reference; the balanced layout of
    // the page does not reach it.
    replays(() => controller.committed(['n']));
    let failure: unknown;
    for (let step = 0; step < 200 && !failure; step += 1) {
      controller.resetActual();
      try { controller.beforePageClose(); } catch (error) { if (!(error instanceof PageNoteReplay)) failure = error; }
    }
    expect(failure).toBeInstanceOf(LayoutInvariantError);
    expect(failure).toMatchObject({ code: 'NON_CONVERGENCE' });
  });
});
