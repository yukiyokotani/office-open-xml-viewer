import { describe, it, expect, afterEach, vi } from 'vitest';
import { DocxViewer } from './viewer.js';
import { DocxScrollViewer } from './scroll-viewer.js';
import { DocxDocument } from './document.js';
import { installDom, makeEl, makeContainer, FakeDocxEngine, type FakeEl } from './scroll-viewer-test-dom.js';
import { drainPaginationAsync, PaginationSuspension } from './layout/pagination-scheduler.js';

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const SIZE = [{ widthPt: 100, heightPt: 200 }];

/**
 * #2544: while a viewer loads a replacement, the outgoing document stays
 * installed (the rollback for a failed load), but its main-mode background
 * pagination is held so it cannot share the page thread with the load. The hold
 * ends when the replacement settles, for every load, current or superseded.
 */

/** A fake engine carrying the real hold, plus a background drain behind it. */
function engineWithBackgroundLayout(totalSteps = Number.POSITIVE_INFINITY) {
  const engine = new FakeDocxEngine(2, SIZE);
  const suspension = new PaginationSuspension();
  (engine as unknown as { _layoutSuspension: PaginationSuspension })._layoutSuspension = suspension;
  const progress = { steps: 0 };
  let stop = false;
  function* background(): Generator<number, void, void> {
    while (!stop && progress.steps < totalSteps) {
      progress.steps++;
      yield progress.steps;
    }
  }
  const drain = drainPaginationAsync(background(), {
    sliceMs: 0,
    now: () => 1,
    yieldToHost: () => new Promise((resolve) => { setTimeout(resolve, 0); }),
    suspension,
  });
  return {
    engine,
    suspension,
    progress,
    completed: drain,
    finish: async () => { stop = true; await drain; },
  };
}

const settle = () => new Promise<void>((resolve) => { setTimeout(resolve, 0); });

function controllable() {
  let resolve!: (doc: DocxDocument) => void;
  let reject!: (error: Error) => void;
  const promise = new Promise<DocxDocument>((res, rej) => { resolve = res; reject = rej; });
  return { promise, resolve, reject };
}

type Viewer = { load(source: string): Promise<void>; destroy(): void };
const viewers: readonly (readonly [string, () => Viewer])[] = [
  ['DocxViewer', () => {
    installDom();
    return new DocxViewer(makeEl('canvas') as unknown as HTMLCanvasElement, { progressiveLayout: true });
  }],
  ['DocxScrollViewer', () => {
    installDom();
    const container = makeContainer(200, 400);
    const viewer = new DocxScrollViewer(container as unknown as HTMLElement, { gap: 10, progressiveLayout: true });
    const scrollHost = (container.children[0] as FakeEl).children[0] as FakeEl;
    scrollHost.clientHeight = 400;
    scrollHost.clientWidth = 200;
    return viewer;
  }],
];

describe.each(viewers)('%s reload holds the outgoing background layout (#2544)', (_name, create) => {
  it('makes no outgoing progress during the reload and resumes it after a failed one', async () => {
    const viewer = create();
    const first = engineWithBackgroundLayout();
    const reload = controllable();
    vi.spyOn(DocxDocument, 'load')
      .mockResolvedValueOnce(first.engine.asDoc())
      .mockImplementationOnce(() => reload.promise);
    await viewer.load('one.docx');

    const pending = viewer.load('bad.docx');
    await settle();
    expect(first.suspension.suspended).toBe(true);
    const heldAt = first.progress.steps;
    await settle();
    await settle();
    expect(first.progress.steps).toBe(heldAt);

    reload.reject(new Error('boom'));
    await expect(pending).rejects.toThrow('boom');
    expect(first.suspension.suspended).toBe(false);
    expect(first.engine.destroyed).toBe(false);
    await settle();
    await settle();
    expect(first.progress.steps).toBeGreaterThan(heldAt);
    await first.finish();
    viewer.destroy();
  });

  it('releases the hold once a successful replacement has destroyed the outgoing document', async () => {
    const viewer = create();
    const first = engineWithBackgroundLayout();
    const second = new FakeDocxEngine(2, SIZE);
    const reload = controllable();
    vi.spyOn(DocxDocument, 'load')
      .mockResolvedValueOnce(first.engine.asDoc())
      .mockImplementationOnce(() => reload.promise);
    await viewer.load('one.docx');

    const pending = viewer.load('two.docx');
    await settle();
    expect(first.suspension.suspended).toBe(true);
    reload.resolve(second.asDoc());
    await pending;
    expect(first.engine.destroyed).toBe(true);
    expect(first.suspension.suspended).toBe(false);
    await first.finish();
    viewer.destroy();
  });

  it('resumes and completes the outgoing layout when the newest reload fails while a superseded one is still pending', async () => {
    const viewer = create();
    const first = engineWithBackgroundLayout(40);
    // Never settles: an acquisition stuck on work that takes no abort signal.
    const stuck = new Promise<DocxDocument>(() => {});
    const latest = controllable();
    vi.spyOn(DocxDocument, 'load')
      .mockResolvedValueOnce(first.engine.asDoc())
      .mockImplementationOnce(() => stuck)
      .mockImplementationOnce(() => latest.promise);
    await viewer.load('one.docx');

    void viewer.load('stuck.docx');
    await settle();
    expect(first.suspension.suspended).toBe(true);
    const current = viewer.load('three.docx');
    await settle();
    const heldAt = first.progress.steps;
    expect(heldAt).toBeLessThan(40);

    latest.reject(new Error('boom'));
    await expect(current).rejects.toThrow('boom');
    expect(first.suspension.suspended).toBe(false);
    await first.completed;
    expect(first.progress.steps).toBe(40);
    expect(first.engine.destroyed).toBe(false);
    viewer.destroy();
  });

  it('keeps the hold through rapid reloads until the last one settles', async () => {
    const viewer = create();
    const first = engineWithBackgroundLayout();
    const superseded = controllable();
    const latest = controllable();
    vi.spyOn(DocxDocument, 'load')
      .mockResolvedValueOnce(first.engine.asDoc())
      .mockImplementationOnce(() => superseded.promise)
      .mockImplementationOnce(() => latest.promise);
    await viewer.load('one.docx');

    const stale = viewer.load('two.docx');
    const current = viewer.load('three.docx');
    // The superseded load settles first; the newer load still holds.
    superseded.reject(new Error('aborted'));
    await stale;
    expect(first.suspension.suspended).toBe(true);
    const heldAt = first.progress.steps;
    await settle();
    expect(first.progress.steps).toBe(heldAt);

    latest.reject(new Error('boom'));
    await expect(current).rejects.toThrow('boom');
    expect(first.suspension.suspended).toBe(false);
    expect(first.engine.destroyed).toBe(false);
    await first.finish();
    viewer.destroy();
  });
});

// A superseded acquisition may never settle: the scroll viewer must not keep
// its per-load record (controller and cleanup) past the load's abort.
describe('DocxScrollViewer per-load hold records', () => {
  const retained = (viewer: Viewer) =>
    (viewer as unknown as { _outgoingLayoutHolds: Map<unknown, unknown> })._outgoingLayoutHolds.size;

  it('retains no record of a stuck superseded reload, nor any after destroy()', async () => {
    const viewer = viewers[1]![1]();
    const first = engineWithBackgroundLayout();
    const latest = controllable();
    vi.spyOn(DocxDocument, 'load')
      .mockResolvedValueOnce(first.engine.asDoc())
      .mockImplementationOnce(() => new Promise<DocxDocument>(() => {}))
      .mockImplementationOnce(() => latest.promise);
    await viewer.load('one.docx');

    void viewer.load('stuck.docx');
    await settle();
    expect(retained(viewer)).toBe(1);
    const current = viewer.load('three.docx');
    await settle();
    // Only the newest load's record remains.
    expect(retained(viewer)).toBe(1);
    latest.reject(new Error('boom'));
    await expect(current).rejects.toThrow('boom');
    expect(retained(viewer)).toBe(0);

    // A load still pending at teardown leaves nothing behind either.
    vi.mocked(DocxDocument.load).mockImplementationOnce(() => new Promise<DocxDocument>(() => {}));
    void viewer.load('stuck-again.docx').catch(() => undefined);
    await settle();
    expect(retained(viewer)).toBe(1);
    expect(first.suspension.suspended).toBe(true);
    viewer.destroy();
    expect(retained(viewer)).toBe(0);
    expect(first.suspension.suspended).toBe(false);
    await first.finish();
  });
});
