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
    replays(() => controller.committed(['n'], 90));
    let failure: unknown;
    for (let step = 0; step < 200 && !failure; step += 1) {
      controller.resetActual();
      try { controller.beforePageClose(); } catch (error) { if (!(error instanceof PageNoteReplay)) failure = error; }
    }
    expect(failure).toBeInstanceOf(LayoutInvariantError);
    expect(failure).toMatchObject({ code: 'NON_CONVERGENCE' });
  });

  it('keeps the area of the last trial where the balanced one loses its reference', () => {
    const controller = new PageNoteController([], 100, (_sources, _capacityPt, balanced) => area(balanced ? 8 : 10), true);
    const replays = (step: () => void) => expect(step).toThrow(PageNoteReplay);
    replays(() => controller.discover(['n'], false));
    replays(() => controller.committed(['n'], 90));
    expect(controller.area.heightPt).toBe(8);
    controller.resetActual();
    replays(() => controller.beforePageClose());
    expect(controller.area.heightPt).toBe(10);
    controller.resetActual();
    controller.committed(['n'], 90);
    controller.beforePageClose();
  });

  it('keeps the area of the last trial where the first line does not fit beside the balanced one', () => {
    const controller = new PageNoteController([], 100, (_sources, _capacityPt, balanced) => area(balanced ? 8 : 10), true);
    const replays = (step: () => void) => expect(step).toThrow(PageNoteReplay);
    replays(() => controller.discover(['n'], false));
    replays(() => controller.committed(['n'], 90));
    expect(controller.area.heightPt).toBe(8);
    controller.resetActual();
    // Cutting the balanced area would start the same search again without end.
    replays(() => controller.covered(['n']));
    expect(controller.area.heightPt).toBe(10);
    controller.resetActual();
    controller.committed(['n'], 90);
    controller.beforePageClose();
  });

  it('gives a reference its note again after the page has dropped the held one', () => {
    const controller = new PageNoteController([], 100, (sources) => ({
      heightPt: 10 * sources.length, remaining: [], chunks: sources.map(({ id }) => ({ layout: { source: { storyInstance: id } } })),
    }) as unknown as PageNoteFlow, true);
    const replays = (step: () => void) => expect(step).toThrow(PageNoteReplay);
    replays(() => controller.hold(['n'], 50));
    controller.resetActual();
    // The body of this pass ends before the reference.
    replays(() => controller.beforePageClose());
    expect(controller.area.chunks).toEqual([]);
    controller.resetActual();
    // The next one has it: without its note the reference would lose the text.
    replays(() => controller.committed(['n'], 50));
    expect(controller.area.chunks).toHaveLength(1);
    controller.resetActual();
    controller.committed(['n'], 50);
    controller.beforePageClose();
  });
});
