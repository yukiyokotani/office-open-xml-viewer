import { afterEach, describe, expect, it, vi } from 'vitest';
import type { LocatedPlace } from '@silurus/ooxml-core/internal/find-controller';
import { DocxDocument } from './document.js';
import { publishDocxLayout } from './document-layout-events.js';
import { documentLayoutRuntimeOf } from './layout/runtime-state.js';
import { DocxScrollViewer } from './scroll-viewer.js';
import { DocxViewer } from './viewer.js';
import { FakeDocxEngine, installDom, makeContainer, makeEl, type FakeEl } from './scroll-viewer-test-dom.js';
import type { DocxPlace } from './types.js';

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const findHighlightColors = { match: 'plain', active: 'active' };
const place = (paragraphId: string): DocxPlace => ({ paragraphId });
const at = (unit: number, start: number, end: number): LocatedPlace => ({
  status: 'shown', settled: true, units: [{ unit, slices: [{ runIndex: 0, start, end }] }],
});

describe.each(['page', 'scroll'] as const)('mark sessions in the %s viewer', (kind) => {
  /** A document of three pages whose places are those of `places`, by id. */
  async function open() {
    installDom();
    vi.stubGlobal('document', { createElement: (tag: string) => {
      const element = makeEl(tag);
      if (tag === 'canvas') {
        const context = element.getContext.bind(element);
        element.getContext = (type: string) => type === '2d'
          ? { font: '', measureText: (text: string) => ({ width: text.length * 7 }) } : context(type);
      }
      return element;
    } });
    const errors: unknown[] = [];
    const opts = { mode: 'main' as const, findHighlightColors, onError: (error: unknown) => { errors.push(error); } };
    const viewer = kind === 'page'
      ? new DocxViewer(makeEl('canvas') as unknown as HTMLCanvasElement, opts)
      : new DocxScrollViewer(makeContainer(200, 120) as unknown as HTMLElement, opts);
    const places = new Map<string, LocatedPlace>([
      ['a', at(0, 0, 5)], ['b', at(0, 6, 10)], ['far', at(2, 0, 5)],
      ['hidden', { status: 'not-drawn', settled: true, units: [] }],
      ['late', { status: 'not-drawn', settled: false, units: [] }],
    ]);
    let engine!: FakeDocxEngine;
    let locate = vi.fn();
    const load = async () => {
      engine = new FakeDocxEngine(3, [{ widthPt: 100, heightPt: 100 }]);
      engine.feedTextRuns = [{ text: 'alpha beta', x: 0, y: 0, w: 60, h: 12, fontSize: 12, font: '12px serif' }];
      locate = vi.fn(async (wanted: readonly DocxPlace[]) => wanted.map(({ paragraphId }) =>
        places.get(paragraphId!) ?? { status: 'not-found', settled: true, units: [] } as LocatedPlace));
      documentLayoutRuntimeOf(engine).locatePlaces = locate;
      vi.spyOn(DocxDocument, 'load').mockResolvedValue(engine.asDoc());
      await viewer.load('document.docx');
    };
    await load();
    const layer = (page = 0) => kind === 'page'
      ? (viewer as unknown as { _highlightLayer: FakeEl })._highlightLayer
      : (viewer as unknown as { _slots: Map<number, { highlightLayer: FakeEl }> })._slots.get(page)?.highlightLayer;
    return {
      viewer, places, load, errors,
      engine: () => engine,
      locate: () => locate,
      boxes: (page?: number) => (layer(page)?.children ?? []).map((box) => box.style.background),
      publish: (complete = true) => {
        publishDocxLayout(engine.asDoc(), { pageCount: 3, exact: complete, complete });
        return new Promise((resolve) => setTimeout(resolve));
      },
    };
  }

  it('paints the marks beside find and reports every one in the order given', async () => {
    const { viewer, boxes, locate } = await open();
    const session = viewer.createMarkSession();
    expect(locate()).not.toHaveBeenCalled();
    expect(await session.show([
      { place: place('b'), color: 'red' }, place('a'), { place: place('far'), color: null }, place('hidden'), place('none'),
    ])).toEqual([
      { markIndex: 0, place: place('b'), status: 'shown', location: { page: 0 } },
      { markIndex: 1, place: place('a'), status: 'shown', location: { page: 0 } },
      { markIndex: 2, place: place('far'), status: 'shown', location: { page: 2 } },
      { markIndex: 3, place: place('hidden'), status: 'not-drawn' },
      { markIndex: 4, place: place('none'), status: 'not-found' },
    ]);
    expect(boxes()).toEqual(['red', 'plain']);
    await viewer.findText('alpha beta');
    expect(boxes()).toEqual(['red', 'plain', 'plain']);
    expect(await session.show([])).toEqual([]);
    expect(boxes()).toEqual(['plain']);
  });

  it('shares one active match with find', async () => {
    const { viewer, boxes } = await open();
    const session = viewer.createMarkSession();
    await session.show([{ place: place('a'), color: 'red' }, place('b'), { place: place('a'), color: null }, place('hidden')]);
    await viewer.findText('alpha beta');
    expect(await session.reveal(0)).toMatchObject({ markIndex: 0, status: 'shown' });
    expect(boxes()).toEqual(['plain', 'plain', 'active']);
    expect(await session.reveal(3)).toMatchObject({ status: 'not-drawn' });
    expect(await session.reveal(7)).toBeNull();
    expect(boxes()).toEqual(['plain', 'plain', 'active']);
    await viewer.findNext();
    expect(boxes()).toEqual(['red', 'plain', 'active']);
    // A mark without a colour takes the place of the active match unpainted.
    await session.reveal(2);
    expect(boxes()).toEqual(['red', 'plain', 'plain']);
    await session.reveal(1);
    session.clear();
    expect(boxes()).toEqual(['plain']);
    expect(await session.reveal(0)).toBeNull();
  });

  it('brings a mark on another page into view', async () => {
    const { viewer, boxes } = await open();
    const session = viewer.createMarkSession();
    await session.show([place('far')]);
    expect(await session.reveal(0)).toMatchObject({ location: { page: 2 } });
    await vi.waitFor(() => expect(boxes(2)).toEqual(['active']));
  });

  it('keeps the marks over a new layout and drops them with the document', async () => {
    const { viewer, boxes, places, publish, load } = await open();
    const session = viewer.createMarkSession();
    await session.show([place('a'), place('b')]);
    await session.reveal(1);
    places.set('a', at(0, 6, 10));
    places.set('b', { status: 'not-found', settled: true, units: [] });
    await publish();
    await vi.waitFor(() => expect(boxes()).toEqual(['plain']));
    expect(await session.reveal(1)).toEqual({ markIndex: 1, place: place('b'), status: 'not-found' });
    await viewer.setShowTrackedChanges(true);
    await vi.waitFor(() => expect(boxes()).toEqual(['plain']));
    await load();
    expect(boxes()).toEqual([]);
    expect(await session.reveal(0)).toBeNull();
    expect(await session.show([place('a')])).toHaveLength(1);
    expect(boxes()).toEqual(['plain']);
  });

  it('paints and reveals a settled mark while the rest waits for the layout', async () => {
    const { viewer, boxes, places, publish, engine } = await open();
    engine().setLayoutComplete(false);
    const session = viewer.createMarkSession();
    let done = false;
    const pending = session.show([place('a'), place('late')]).finally(() => { done = true; });
    expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
    expect(boxes()).toEqual(['active']);
    let revealed: unknown;
    const waiting = session.reveal(1).then((match) => { revealed = match; });
    await publish(false);
    expect([done, revealed]).toEqual([false, undefined]);
    places.set('late', at(2, 0, 5));
    engine().setLayoutComplete(true);
    await publish();
    expect((await pending).map(({ status }) => status)).toEqual(['shown', 'shown']);
    await waiting;
    expect(revealed).toMatchObject({ location: { page: 2 } });
  });

  it('neither paints nor measures a mark that can still become ambiguous', async () => {
    const { viewer, boxes, places, publish, engine } = await open();
    engine().setLayoutComplete(false);
    places.set('late', { status: 'shown', settled: false, units: [] });
    const session = viewer.createMarkSession();
    const pending = session.show([place('late'), place('a')]);
    await vi.waitFor(() => expect(boxes()).toEqual(['plain']));
    expect(session.getClientRects(0)).toEqual([]);
    places.set('late', { status: 'ambiguous', settled: true, units: [] });
    engine().setLayoutComplete(true);
    await publish();
    expect((await pending).map(({ status }) => status)).toEqual(['ambiguous', 'shown']);
  });

  it('reports the boxes of a mark as a copy', async () => {
    const { viewer, places } = await open();
    const boxes = [{ index: 0, x: 0, y: 0, width: 0.5, height: 0.1 }, { index: 1, x: 0, y: 0, width: 0.2, height: 0.1 }];
    places.set('a', { ...at(0, 0, 5), boxes });
    const session = viewer.createMarkSession();
    const [match] = await session.show([place('a')]);
    expect(match.boxes).toEqual(boxes);
    (match.boxes![0] as { x: number }).x = 1;
    expect((await session.reveal(0))!.boxes).toEqual(boxes);
  });

  it('leaves the active match to the later call', async () => {
    const { viewer, boxes } = await open();
    const session = viewer.createMarkSession();
    const other = viewer.createMarkSession();
    await session.show([place('a'), place('far')]);
    await other.show([place('b')]);
    await viewer.findText('alpha beta');
    const overtaken = session.reveal(1);
    await viewer.findNext();
    expect(await overtaken).toBeNull();
    expect(boxes()).toEqual(['plain', 'plain', 'active']);
    const earlier = session.reveal(0);
    const later = other.reveal(0);
    expect(await later).toMatchObject({ status: 'shown' });
    expect([null, 'shown']).toContain((await earlier)?.status ?? null);
    expect(boxes()).toEqual(['plain', 'plain', 'active']);
    const next = viewer.findNext();
    expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
    await next;
    expect(boxes()).toEqual(['plain', 'plain', 'active']);
  });

  it('drops what was drawn when marks cannot be looked up', async () => {
    const { viewer, boxes, publish, locate } = await open();
    const session = viewer.createMarkSession();
    await session.show([place('a'), place('b')]);
    locate().mockImplementationOnce(() => new Promise(() => {}));
    await publish(false);
    locate().mockRejectedValueOnce(new Error('lookup'));
    await expect(session.show([place('a')])).rejects.toThrow('lookup');
    expect(boxes()).toEqual([]);
  });

  it('looks up again for a reveal after a failure that nobody waited for', async () => {
    const { viewer, publish, locate, errors } = await open();
    const session = viewer.createMarkSession();
    await session.show([place('a')]);
    locate().mockRejectedValueOnce(new Error('lookup'));
    await publish();
    expect(errors).toMatchObject([{ message: 'lookup' }]);
    expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
  });

  it('draws what other sessions do while marks are looked up again', async () => {
    const { viewer, boxes, publish, locate } = await open();
    const session = viewer.createMarkSession();
    const other = viewer.createMarkSession();
    await session.show([place('a')]);
    await other.show([{ place: place('b'), color: 'blue' }]);
    const answer = locate().getMockImplementation()!;
    locate().mockImplementation((wanted) => wanted[0].paragraphId === 'a' ? new Promise(() => {}) : answer(wanted));
    await publish(false);
    other.clear();
    expect(boxes()).not.toContain('blue');
    await other.show([{ place: place('b'), color: 'red' }]);
    expect(boxes()).toEqual(['plain', 'red']);
    session.clear();
    expect(boxes()).toEqual(['red']);
  });

  it('keeps the marks drawn until they are found in the new layout', async () => {
    const { viewer, boxes, publish, locate, engine } = await open();
    const session = viewer.createMarkSession();
    await session.show([place('a'), place('b')]);
    await session.reveal(0);
    const drawn = boxes();
    expect(drawn).toEqual(['plain', 'active']);
    let found!: () => void;
    const again = [at(0, 6, 10), { status: 'not-found', settled: true, units: [] }];
    const wait = () => locate().mockImplementationOnce(() => new Promise((resolve) => { found = () => resolve(again); }));
    wait();
    // As from another render.
    engine().feedTextRuns = structuredClone(engine().feedTextRuns);
    await publish(false);
    await publish(false);
    expect(boxes()).toEqual(drawn);
    viewer.clearFind();
    expect(boxes()).toEqual(drawn);
    found();
    locate().mockResolvedValueOnce(again);
    await publish(false);
    await vi.waitFor(() => expect(boxes()).toEqual(['active']));
    locate().mockRejectedValueOnce(new Error('lookup'));
    await publish();
    await vi.waitFor(() => expect(boxes()).toEqual([]));
  });

  it('does not keep them over a page with other text', async () => {
    const { viewer, boxes, publish, locate, engine } = await open();
    const session = viewer.createMarkSession();
    await session.show([place('a')]);
    locate().mockImplementation(() => new Promise(() => {}));
    engine().feedTextRuns = [{ text: 'other text', x: 0, y: 0, w: 60, h: 12, fontSize: 12, font: '12px serif' }];
    await publish(false);
    expect(boxes()).toEqual([]);
    engine().feedTextRuns = [{ text: 'alpha beta', x: 0, y: 30, w: 60, h: 12, fontSize: 12, font: '12px serif' }];
    await publish(false);
    expect(boxes()).toEqual([]);
  });

  it('lets a later call end a pending one', async () => {
    const { viewer, engine } = await open();
    engine().setLayoutComplete(false);
    const session = viewer.createMarkSession();
    const first = session.show([place('late')]);
    const overtaken = session.reveal(0);
    expect(session.reveal(0)).toBeInstanceOf(Promise);
    expect(await overtaken).toBeNull();
    const second = session.show([place('late')]);
    expect(await first).toEqual([]);
    const reveal = session.reveal(0);
    session.dispose();
    expect(await second).toEqual([]);
    expect(await reveal).toBeNull();
    expect(await session.show([place('a')])).toEqual([]);
    expect(session.getClientRects(0)).toEqual([]);
  });

  it('rejects with the failure of the layout, and once', async () => {
    const { viewer, engine, errors } = await open();
    engine().setLayoutComplete(false);
    const pending = viewer.createMarkSession().show([place('late')]);
    const error = new Error('layout');
    const rejected = expect(pending).rejects.toBe(error);
    await new Promise((resolve) => setTimeout(resolve));
    engine().setLayoutFailure(error);
    publishDocxLayout(engine().asDoc(), { pageCount: 3, exact: false, complete: false, error });
    await rejected;
    expect(errors).toEqual([]);
  });

  it('delivers a failure of the layout once while places are looked up', async () => {
    const { viewer, engine, errors, locate } = await open();
    engine().setLayoutComplete(false);
    let found!: () => void;
    const place0 = { status: 'not-drawn', settled: false, units: [] };
    locate().mockImplementation(() => new Promise((resolve) => { found = () => resolve([place0]); }));
    const error = new Error('layout');
    const fail = () => {
      engine().setLayoutFailure(error);
      publishDocxLayout(engine().asDoc(), { pageCount: 3, exact: false, complete: false, error });
    };
    const session = viewer.createMarkSession();
    const rejected = expect(session.show([place('late')])).rejects.toBe(error);
    fail();
    await new Promise((resolve) => setTimeout(resolve));
    found();
    await rejected;
    expect(errors).toEqual([]);
  });

  it('reports a failure of the layout that a replaced call leaves behind', async () => {
    const { viewer, engine, errors } = await open();
    engine().setLayoutComplete(false);
    const session = viewer.createMarkSession();
    const pending = session.show([place('late')]);
    const error = new Error('layout');
    engine().setLayoutFailure(error);
    publishDocxLayout(engine().asDoc(), { pageCount: 3, exact: false, complete: false, error });
    session.clear();
    expect(await pending).toEqual([]);
    expect(errors).toEqual([error]);
  });

  it('finds marks that it cannot paint, and looks again after a failed lookup', async () => {
    const { viewer, engine, errors, locate } = await open();
    const session = viewer.createMarkSession();
    const collect = vi.spyOn(engine(), 'collectPageRuns').mockRejectedValueOnce(new Error('runs'));
    expect(await session.show([place('a')])).toMatchObject([{ status: 'shown' }]);
    expect(errors).toMatchObject([{ message: 'runs' }]);
    collect.mockRestore();
    locate().mockRejectedValueOnce(new Error('lookup'));
    await expect(session.show([place('a')])).rejects.toThrow('lookup');
    expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
  });

  it('looks up once for all that wait for the same layout', async () => {
    const { viewer, engine, places, locate } = await open();
    engine().setLayoutComplete(false);
    const session = viewer.createMarkSession();
    const pending = session.show([place('late')]);
    const reveal = session.reveal(0);
    await new Promise((resolve) => setTimeout(resolve));
    places.set('late', at(0, 0, 5));
    const before = locate().mock.calls.length;
    engine().setLayoutComplete(true);
    expect(await reveal).toMatchObject({ status: 'shown' });
    expect(await pending).toMatchObject([{ status: 'shown' }]);
    expect(locate()).toHaveBeenCalledTimes(before + 1);
  });

  it('does not keep the runs of a layout that is gone', async () => {
    const { viewer, engine, publish } = await open();
    const session = viewer.createMarkSession();
    const old = [{ text: 'old', x: 0, y: 0, w: 60, h: 12, fontSize: 12, font: '12px serif' }];
    let late!: () => void;
    vi.spyOn(engine(), 'collectPageRuns').mockImplementationOnce(() => new Promise((resolve) => { late = () => resolve(old as never); }));
    void session.show([place('a')]);
    await vi.waitFor(() => expect(late).toBeDefined());
    await publish();
    late();
    await new Promise((resolve) => setTimeout(resolve));
    expect(await viewer.findText('old')).toEqual([]);
    expect(await viewer.findText('alpha')).not.toEqual([]);
  });

  it.runIf(kind === 'scroll')('neither scrolls nor fails for a reveal that was replaced', async () => {
    const { viewer, engine, load } = await open();
    const session = viewer.createMarkSession();
    await session.show([place('far')]);
    const scroll = (viewer as unknown as { _navigation: { scrollToPoint(): void } })._navigation;
    const scrolled = vi.spyOn(scroll, 'scrollToPoint');
    let settle!: { resolve(runs: never): void; reject(error: Error): void };
    const collect = () => vi.spyOn(engine(), 'collectPageRuns')
      .mockImplementationOnce(() => new Promise((resolve, reject) => { settle = { resolve, reject }; }));
    collect();
    const cleared = session.reveal(0);
    await vi.waitFor(() => expect(settle).toBeDefined());
    session.clear();
    settle.resolve(engine().feedTextRuns as never);
    expect(await cleared).toBeNull();
    await session.show([place('far')]);
    settle = undefined!;
    collect();
    const replaced = session.reveal(0);
    await vi.waitFor(() => expect(settle).toBeDefined());
    await load();
    settle.reject(new Error('Document destroyed'));
    expect(await replaced).toBeNull();
    expect(scrolled).not.toHaveBeenCalled();
  });

  it('ends with the viewer', async () => {
    const { viewer, engine } = await open();
    engine().setLayoutComplete(false);
    const session = viewer.createMarkSession();
    const pending = session.show([place('late')]);
    viewer.destroy();
    expect(await pending).toEqual([]);
    expect(await session.show([place('a')])).toEqual([]);
    expect(await session.reveal(0)).toBeNull();
  });
});
