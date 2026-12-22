import { afterEach, describe, expect, it, vi } from 'vitest';
import { DocxScrollViewer } from './scroll-viewer.js';
import type { CommentAnchorRange } from './comments.js';
import { DocxDocument } from './document.js';
import { publishDocxLayout } from './document-layout-events.js';
import {
  FakeDocxEngine,
  installDom,
  makeContainer,
  type FakeEl,
} from './scroll-viewer-test-dom.js';

// ─────────────────────────────────────────────────────────────────────────────
// Progressive layout hands the viewer a document whose page count GROWS: it
// mounts the provisional opening pages, then relays out when the authoritative
// layout lands. The virtualization math already takes the heights array fresh
// on every pass, so what needs pinning is the viewer's side of that contract —
// the scroll extent tracks the new page count, the mounted window is unchanged
// for pages the user is already looking at, and scroll position survives.
// ─────────────────────────────────────────────────────────────────────────────

const PAGE = [{ widthPt: 612, heightPt: 792 }];

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

function spacerOf(container: FakeEl): FakeEl {
  return container.children[0].children[0].children[0];
}

function scrollHostOf(container: FakeEl): FakeEl {
  return container.children[0].children[0];
}

async function settlePromises(): Promise<void> {
  await Promise.resolve();
  await Promise.resolve();
}

describe('DocxScrollViewer — growing page count', () => {
  it('admits the first non-empty prefix immediately', () => {
    installDom();
    const container = makeContainer(700, 500);
    const engine = new FakeDocxEngine(0, PAGE);
    const doc = engine.asDoc();
    const viewer = DocxScrollViewer.fromDocument(
      container as unknown as HTMLElement,
      doc,
    );
    expect(parseFloat(spacerOf(container).style.height || '0')).toBe(0);

    engine.setLayoutComplete(false);
    engine.setPageCount(3);
    publishDocxLayout(doc, { pageCount: 3, exact: false, complete: false });

    expect(parseFloat(spacerOf(container).style.height)).toBeGreaterThan(0);
    expect(scrollHostOf(container).children.some((child) =>
      child.children.some((nested) => nested.tag === 'canvas'))).toBe(true);
    viewer.destroy();
  });

  it('publishes background page growth without waiting for reader scroll', () => {
    installDom();
    const container = makeContainer(700, 500);
    const engine = new FakeDocxEngine(4, PAGE);
    const doc = engine.asDoc();
    const fires: Array<[number, number, boolean]> = [];
    const viewer = DocxScrollViewer.fromDocument(
      container as unknown as HTMLElement,
      doc,
      { onVisiblePageChange: (top, total, complete) => fires.push([top, total, complete]) },
    );
    const initialHeight = parseFloat(spacerOf(container).style.height);

    engine.setLayoutComplete(false);
    engine.setPageCount(8);
    publishDocxLayout(doc, { pageCount: 8, exact: false, complete: false });
    engine.setPageCount(16);
    publishDocxLayout(doc, { pageCount: 16, exact: false, complete: false });

    // The document, callback and native scroll extent all expose the newest
    // paintable prefix while the reader remains idle at the top.
    expect(viewer.pageCount).toBe(16);
    expect(parseFloat(spacerOf(container).style.height)).toBeGreaterThan(initialHeight);
    expect(fires.at(-1)).toEqual([0, 16, false]);
    viewer.destroy();
  });

  it('reveals a coalesced prefix when programmatic navigation targets it', () => {
    installDom();
    const container = makeContainer(700, 500);
    const engine = new FakeDocxEngine(4, PAGE);
    const doc = engine.asDoc();
    const viewer = DocxScrollViewer.fromDocument(
      container as unknown as HTMLElement,
      doc,
    );
    const initialHeight = parseFloat(spacerOf(container).style.height);

    engine.setLayoutComplete(false);
    engine.setPageCount(16);
    publishDocxLayout(doc, { pageCount: 16, exact: false, complete: false });
    viewer.scrollToPage(12);

    expect(parseFloat(spacerOf(container).style.height)).toBeGreaterThan(initialHeight);
    expect(viewer.topVisiblePage).toBe(12);
    viewer.destroy();
  });

  it('reveals growth immediately when the reader is already at the presented tail', () => {
    installDom();
    const container = makeContainer(700, 500);
    const engine = new FakeDocxEngine(4, PAGE);
    const doc = engine.asDoc();
    const viewer = DocxScrollViewer.fromDocument(
      container as unknown as HTMLElement,
      doc,
    );
    const initialHeight = parseFloat(spacerOf(container).style.height);
    const scrollHost = scrollHostOf(container);
    scrollHost.scrollTop = initialHeight - scrollHost.clientHeight;
    scrollHost.dispatch('scroll');

    engine.setLayoutComplete(false);
    engine.setPageCount(12);
    publishDocxLayout(doc, { pageCount: 12, exact: false, complete: false });

    // A wheel gesture at a native scroll maximum may not emit `scroll`, so the
    // publication itself must open the next prefix for a reader already there.
    expect(parseFloat(spacerOf(container).style.height)).toBeGreaterThan(initialHeight);
    viewer.destroy();
  });

  it('keeps the painted canvas visible until an authoritative main-mode refresh is ready', async () => {
    installDom();
    const container = makeContainer(700, 500);
    const engine = new FakeDocxEngine(2, PAGE, 'main', true);
    const doc = engine.asDoc();
    const viewer = DocxScrollViewer.fromDocument(
      container as unknown as HTMLElement,
      doc,
    );
    for (const call of [...engine.renderCalls]) call.resolve();
    await settlePromises();

    const scrollHost = scrollHostOf(container);
    const firstWrapper = scrollHost.children.find((child) =>
      child.children.some((nested) => nested.tag === 'canvas'))!;
    const oldCanvas = firstWrapper.children.find((child) => child.tag === 'canvas')!;
    const oldResizeCount = oldCanvas._deviceResizes.length;
    const initialHeight = parseFloat(spacerOf(container).style.height);
    engine.renderCalls.length = 0;

    engine.setPageCount(6);
    engine.setLayoutComplete(true);
    publishDocxLayout(doc, { pageCount: 6, exact: true, complete: true });

    const refresh = engine.renderCalls.find((call) => call.page === 0)!;
    expect(parseFloat(spacerOf(container).style.height)).toBeGreaterThan(initialHeight);
    expect(refresh.canvas).not.toBe(oldCanvas);
    expect(firstWrapper.children).toContain(oldCanvas);
    expect(oldCanvas._deviceResizes).toHaveLength(oldResizeCount);

    refresh.resolve();
    await settlePromises();
    expect(firstWrapper.children).not.toContain(oldCanvas);
    expect(firstWrapper.children).toContain(refresh.canvas);
    viewer.destroy();
  });

  it('extends the scroll region when layout completes', () => {
    installDom();
    const container = makeContainer(700, 500);
    // Two provisional pages, as a preview publishes.
    const engine = new FakeDocxEngine(2, PAGE);
    const viewer = DocxScrollViewer.fromDocument(
      container as unknown as HTMLElement,
      engine.asDoc(),
    );
    const provisionalHeight = parseFloat(spacerOf(container).style.height);
    expect(viewer.pageCount).toBe(2);
    expect(provisionalHeight).toBeGreaterThan(0);

    // The authoritative layout arrives.
    engine.setPageCount(80);
    viewer.relayout();

    expect(viewer.pageCount).toBe(80);
    const finalHeight = parseFloat(spacerOf(container).style.height);
    expect(finalHeight).toBeGreaterThan(provisionalHeight);
    viewer.destroy();
  });

  it('keeps the pages already on screen mounted across the handover', () => {
    installDom();
    const container = makeContainer(700, 500);
    const engine = new FakeDocxEngine(2, PAGE);
    const viewer = DocxScrollViewer.fromDocument(
      container as unknown as HTMLElement,
      engine.asDoc(),
    );
    const mountedBefore = viewer.topVisiblePage;
    expect(mountedBefore).toBe(0);

    engine.setPageCount(80);
    viewer.relayout();

    // Growing the document must not scroll the user somewhere else.
    expect(viewer.topVisiblePage).toBe(mountedBefore);
    viewer.destroy();
  });

  it('repaints pages atomically when the layout underneath them is replaced', () => {
    installDom();
    const container = makeContainer(700, 500);
    const engine = new FakeDocxEngine(2, PAGE);
    const viewer = DocxScrollViewer.fromDocument(
      container as unknown as HTMLElement,
      engine.asDoc(),
    );
    const paintedProvisionally = engine.renderCalls.length;
    expect(paintedProvisionally).toBeGreaterThan(0);

    // A plain relayout must NOT repaint: that guard is what keeps scrolling
    // cheap.
    viewer.relayout();
    expect(engine.renderCalls.length).toBe(paintedProvisionally);

    // Replacing the layout must, because a page's content can change without
    // its index changing (a footer's PAGE/NUMPAGES total, for one).
    engine.setPageCount(80);
    publishDocxLayout(engine.asDoc(), { pageCount: 80, exact: true, complete: true });
    expect(engine.renderCalls.length).toBeGreaterThan(paintedProvisionally);
    viewer.destroy();
  });

  it('reports a borrowed engine as fully laid out', async () => {
    // fromDocument borrows an already-loaded document, and an engine injected by
    // an integrator may predate these members entirely; neither may throw.
    installDom();
    const engine = new FakeDocxEngine(3, PAGE);
    const viewer = DocxScrollViewer.fromDocument(
      makeContainer(700, 500) as unknown as HTMLElement,
      engine.asDoc(),
    );
    expect(viewer.layoutComplete).toBe(true);
    await expect(viewer.waitUntilLayoutComplete()).resolves.toBeUndefined();
    viewer.destroy();
  });

  it('re-fires onVisiblePageChange when the total grows without the index moving', () => {
    installDom();
    const fires: Array<[number, number, boolean]> = [];
    const engine = new FakeDocxEngine(2, PAGE);
    const viewer = DocxScrollViewer.fromDocument(
      makeContainer(700, 500) as unknown as HTMLElement,
      engine.asDoc(),
      { onVisiblePageChange: (top, total, complete) => { fires.push([top, total, complete]); } },
    );
    expect(fires).toEqual([[0, 2, true]]);

    // The user has not scrolled — topIndex is still 0 — but the document grew.
    // An index-only latch would strand the indicator on the preview count.
    engine.setPageCount(80);
    viewer.relayout();
    expect(fires).toEqual([[0, 2, true], [0, 80, true]]);
    viewer.destroy();
  });

  it('re-fires when layout completes without changing the page count', () => {
    installDom();
    const fires: Array<[number, number, boolean]> = [];
    const engine = new FakeDocxEngine(4, PAGE);
    engine.setLayoutComplete(false);
    const doc = engine.asDoc();
    const viewer = DocxScrollViewer.fromDocument(
      makeContainer(700, 500) as unknown as HTMLElement,
      doc,
      { onVisiblePageChange: (top, total, complete) => fires.push([top, total, complete]) },
    );
    expect(fires).toEqual([[0, 4, false]]);

    engine.setLayoutComplete(true);
    publishDocxLayout(doc, { pageCount: 4, exact: true, complete: true });
    expect(fires).toEqual([[0, 4, false], [0, 4, true]]);
    viewer.destroy();
  });

  it('does not fire when neither the index nor the total changed', () => {
    installDom();
    const fires: Array<[number, number]> = [];
    const engine = new FakeDocxEngine(4, PAGE);
    const viewer = DocxScrollViewer.fromDocument(
      makeContainer(700, 500) as unknown as HTMLElement,
      engine.asDoc(),
      { onVisiblePageChange: (top, total) => { fires.push([top, total]); } },
    );
    const initial = fires.length;
    viewer.relayout();
    viewer.relayout();
    expect(fires.length).toBe(initial);
    viewer.destroy();
  });

  it('re-fires when the document shrinks', () => {
    // A tracked-changes view can have FEWER pages than the final view, so the
    // count moves down as well as up.
    installDom();
    const fires: Array<[number, number]> = [];
    const engine = new FakeDocxEngine(40, PAGE);
    const viewer = DocxScrollViewer.fromDocument(
      makeContainer(700, 500) as unknown as HTMLElement,
      engine.asDoc(),
      { onVisiblePageChange: (top, total) => { fires.push([top, total]); } },
    );
    fires.length = 0;
    engine.setPageCount(3);
    viewer.relayout();
    expect(fires).toEqual([[0, 3]]);
    viewer.destroy();
  });

  it('moves the document to the markup variant when tracked changes are toggled', async () => {
    installDom();
    const engine = new FakeDocxEngine(20, PAGE);
    const viewer = DocxScrollViewer.fromDocument(
      makeContainer(700, 500) as unknown as HTMLElement,
      engine.asDoc(),
    );
    expect(engine.layoutViews).toEqual([]);

    await viewer.setShowTrackedChanges(true);
    expect(engine.layoutViews).toEqual([
      { showTrackedChanges: true, currentDate: 0 },
    ]);
    viewer.destroy();
  });

  it('recycles out-of-range slots when the markup variant is shorter', async () => {
    // Hiding vs showing deletions changes the page count. Toggling to a SHORTER
    // variant while scrolled deep used to leave slots asking for pages that no
    // longer exist, which surfaced as a RangeError and a blank page.
    installDom();
    const engine = new FakeDocxEngine(60, PAGE);
    const container = makeContainer(700, 500);
    const viewer = DocxScrollViewer.fromDocument(
      container as unknown as HTMLElement,
      engine.asDoc(),
    );
    viewer.scrollToPage(50);
    expect(viewer.topVisiblePage).toBeGreaterThan(0);

    // The toggle shortens the document under the reader.
    engine.setPageCount(3);
    engine.renderCalls.length = 0;
    await viewer.setShowTrackedChanges(true);

    expect(viewer.pageCount).toBe(3);
    // Every page requested AFTER the toggle must exist in the shorter variant.
    expect(engine.renderCalls.length).toBeGreaterThan(0);
    for (const call of engine.renderCalls) {
      expect(call.page).toBeLessThan(3);
    }
    viewer.destroy();
  });

  it('does not mount the whole document just because it grew', () => {
    installDom();
    const container = makeContainer(700, 500);
    const engine = new FakeDocxEngine(2, PAGE);
    const viewer = DocxScrollViewer.fromDocument(
      container as unknown as HTMLElement,
      engine.asDoc(),
      { overscan: 1 },
    );
    engine.setPageCount(400);
    viewer.relayout();

    const scrollHost = container.children[0].children[0];
    const canvases = scrollHost.children.filter(
      (child: FakeEl) => child.children.some((nested: FakeEl) => nested.tag === 'canvas'),
    );
    // Virtualization still applies: a 400-page document mounts a viewport's
    // worth of slots, not 400.
    expect(canvases.length).toBeGreaterThan(0);
    expect(canvases.length).toBeLessThan(10);
    viewer.destroy();
  });

  it('does not start a deferred full-document find after clearFind()', async () => {
    installDom();
    const engine = new FakeDocxEngine(1, PAGE);
    engine.setLayoutComplete(false);
    const doc = engine.asDoc();
    const viewer = DocxScrollViewer.fromDocument(
      makeContainer(700, 500) as unknown as HTMLElement,
      doc,
    ) as DocxScrollViewer;
    const findController = (viewer as unknown as { _find: { find: unknown } })._find;
    const findSpy = vi.spyOn(findController as { find: (query: string) => Promise<unknown[]> }, 'find');

    const pending = viewer.findText('later');
    viewer.clearFind();
    engine.setPageCount(3);
    engine.setLayoutComplete(true);
    publishDocxLayout(doc, { pageCount: 3, exact: true, complete: true });

    await expect(pending).resolves.toEqual([]);
    expect(findSpy).not.toHaveBeenCalled();
    viewer.destroy();
  });
});

// A comment is published once its whole authored extent is laid out, so its
// first page can stand before the comment does.
describe.each(['main', 'worker'] as const)(
  'goToComment to a page that stands before its comment is laid out (%s mode)',
  (mode) => {
    const source = { story: 'body', storyInstance: 'body', path: [0] } as const;
    const anchorOf = (commentId: string): CommentAnchorRange => ({
      commentId, source, startRunIndex: 0, endRunIndex: 1,
      reference: { source, runIndex: 1, affinity: 'preceding' },
    });
    const run = { text: 'first', source, sourceRunIndex: 0, x: 20, y: 20, w: 80, h: 14, fontSize: 12, font: '12px sans-serif' };

    async function open(onError = vi.fn()) {
      installDom();
      const engine = new FakeDocxEngine(1, PAGE, mode);
      engine.setLayoutComplete(false);
      engine.comments = [{ id: 'a', author: 'Ada', text: 'First' }, { id: 'b', author: 'Ada', text: 'Second' }];
      const collect = vi.fn(async (page: number) => (page === 0 ? [run] : []));
      engine.collectPageRuns = collect;
      vi.spyOn(DocxDocument, 'load').mockResolvedValueOnce(engine.asDoc());
      const viewer = new DocxScrollViewer(makeContainer(700, 500) as unknown as HTMLElement, { mode, onError });
      await viewer.load('a.docx');
      return { engine, viewer, collect, onError };
    }
    /** The outcome of `navigation`; 'pending' until it settles. */
    function outcomeOf(navigation: Promise<boolean>): () => unknown {
      let outcome: unknown = 'pending';
      navigation.then((value) => { outcome = value; }, (error) => { outcome = error; });
      return () => outcome;
    }
    const macrotask = () => new Promise<void>((resolve) => { setTimeout(resolve); });
    function complete(engine: FakeDocxEngine, pageCount = 2): void {
      engine.setPageCount(pageCount);
      engine.setLayoutComplete(true);
      publishDocxLayout(engine.asDoc(), { pageCount, exact: true, complete: true });
    }

    it('waits for the comment and goes to it', async () => {
      const { engine, viewer } = await open();
      const outcome = outcomeOf(viewer.goToComment('a', { pageIndex: 0 }));
      await macrotask();
      expect(outcome()).toBe('pending');
      engine.commentAnchors = [anchorOf('a')];
      complete(engine);
      await macrotask();
      expect(outcome()).toBe(true);
      expect(viewer.getSelectionContext()).toMatchObject({ kind: 'comment', commentId: 'a', pageIndex: 0 });
      viewer.destroy();
    });

    it('reads the page again once layout completes: the comment may have moved onto it', async () => {
      const { engine, viewer, collect } = await open();
      engine.commentAnchors = [anchorOf('a')];
      collect.mockResolvedValueOnce([]);
      const outcome = outcomeOf(viewer.goToComment('a', { pageIndex: 0 }));
      await macrotask();
      expect(outcome()).toBe('pending');
      complete(engine);
      await macrotask();
      expect(outcome()).toBe(true);
      viewer.destroy();
    });

    it('goes at once to a comment the page already shows', async () => {
      const { engine, viewer } = await open();
      engine.commentAnchors = [anchorOf('a')];
      await expect(viewer.goToComment('a', { pageIndex: 0 })).resolves.toBe(true);
      viewer.destroy();
    });

    it.each([
      ['layout completes without the comment', [] as CommentAnchorRange[], 0, 2],
      ['the comment is laid out on another page only', [anchorOf('a')], 1, 2],
      ['the complete layout has no such page', [anchorOf('a')], 1, 1],
    ])('returns false once %s', async (_ending, anchors, pageIndex, finalPages) => {
      const { engine, viewer } = await open();
      engine.setPageCount(2);
      publishDocxLayout(engine.asDoc(), { pageCount: 2, exact: false, complete: false });
      engine.commentAnchors = anchors;
      const outcome = outcomeOf(viewer.goToComment('a', { pageIndex }));
      await macrotask();
      expect(outcome()).toBe('pending');
      complete(engine, finalPages);
      await macrotask();
      expect(outcome()).toBe(false);
      expect(viewer.getSelectionContext()).toBeNull();
      viewer.destroy();
    });

    it('lets a newer navigation win', async () => {
      const { engine, viewer } = await open();
      const older = viewer.goToComment('a', { pageIndex: 0 });
      await macrotask();
      const newer = viewer.goToComment('b', { pageIndex: 0 });
      engine.commentAnchors = [anchorOf('a'), anchorOf('b')];
      complete(engine);
      await expect(older).resolves.toBe(false);
      await expect(newer).resolves.toBe(true);
      expect(viewer.getSelectionContext()).toMatchObject({ commentId: 'b' });
      viewer.destroy();
    });

    it('rejects with the layout failure, reported to the caller only', async () => {
      const { engine, viewer, onError } = await open();
      const outcome = outcomeOf(viewer.goToComment('a', { pageIndex: 0 }));
      await macrotask();
      const failure = new Error('layout failed');
      engine.setLayoutFailure(failure);
      publishDocxLayout(engine.asDoc(), { pageCount: 1, exact: false, complete: false, error: failure });
      await macrotask();
      expect(outcome()).toBe(failure);
      expect(onError).not.toHaveBeenCalled();
      viewer.destroy();
    });

    // A torn-down document settles its layout as complete (document.ts), and
    // fails the page requests it still holds.
    it.each(['waits for layout', 'collects the page'] as const)(
      'settles when the document goes while it %s', async (phase) => {
        for (const ending of ['replaced', 'destroyed'] as const) {
          const { engine, viewer, collect } = await open();
          let failRequest: (() => void) | undefined;
          if (phase === 'collects the page') {
            engine.commentAnchors = [anchorOf('a')];
            collect.mockImplementationOnce(() => new Promise((_resolve, reject) => {
              failRequest = () => reject(new Error('Worker terminated'));
            }));
          }
          const outcome = outcomeOf(viewer.goToComment('a', { pageIndex: 0 }));
          await macrotask();
          expect(outcome()).toBe('pending');
          engine.destroy = () => {
            engine.setLayoutComplete(true);
            failRequest?.();
          };
          if (ending === 'replaced') {
            vi.spyOn(DocxDocument, 'load').mockResolvedValueOnce(new FakeDocxEngine(1, PAGE, mode).asDoc());
            await viewer.load('b.docx');
          } else viewer.destroy();
          await macrotask();
          if (ending === 'replaced') expect(outcome()).toBe(false);
          else expect(outcome()).toMatchObject({ message: 'DocxScrollViewer is destroyed' });
          viewer.destroy();
        }
      });
  },
);
