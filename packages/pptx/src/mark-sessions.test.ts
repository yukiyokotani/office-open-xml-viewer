import { afterEach, describe, expect, it, vi } from 'vitest';
import { PptxPresentation } from './presentation.js';
import { PptxScrollViewer } from './scroll-viewer.js';
import { PptxViewer } from './viewer.js';
import { FakePptxEngine, installDom, makeContainer, makeEl, type FakeEl } from './scroll-viewer-test-dom.js';
import type { PptxPlace } from './types.js';

afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const findHighlightColors = { match: 'plain', active: 'active' };
/** The word `text` of the one shape on the slide `index`, which has the id 256 + `index`. */
const place = (index: number, text = 'alpha'): PptxPlace => ({ slideId: 256 + index, shapeId: '7', quote: { text } });
const tick = () => new Promise((resolve) => setTimeout(resolve));

describe.each([
  ['page', 'main'], ['page', 'worker'], ['scroll', 'main'], ['scroll', 'worker'],
] as const)('mark sessions in the %s viewer, %s mode', (kind, mode) => {
  /** A deck of four slides, each with a shape 7 of the text 'alpha beta' and a shape 8 without text. */
  async function open({ hidden = [] as number[], ids = [256, 257, 258, 259] as number[] | null, skip = false } = {}) {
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
    const opts = {
      mode, findHighlightColors, onError: (error: unknown) => { errors.push(error); },
      ...(skip ? { hiddenSlideMode: 'skip' as const } : {}),
    };
    const viewer = kind === 'page'
      ? new PptxViewer(makeEl('canvas') as unknown as HTMLCanvasElement, opts)
      : new PptxScrollViewer(makeContainer(200, 120) as unknown as HTMLElement, opts);
    let engine!: FakePptxEngine;
    const load = async () => {
      engine = new FakePptxEngine(4, 9525 * 200, 9525 * 120, mode);
      if (ids) engine.slideIds = ids;
      engine.hiddenSlides = new Set(hidden);
      engine.emptyShapes = ['8'];
      engine.feedTextRuns = [{
        text: 'alpha beta', inShapeX: 0, inShapeY: 0, w: 60, h: 12, fontSize: 12, font: '12px serif',
        shapeX: 0, shapeY: 0, shapeW: 100, shapeH: 50, rotation: 0, shapeId: '7', elementIndex: 0, origin: 'slide',
      }];
      vi.spyOn(PptxPresentation, 'load').mockResolvedValue(engine.asPres());
      await viewer.load('deck.pptx');
    };
    await load();
    const layer = (slide: number) => kind === 'page'
      ? (viewer as unknown as { currentSlide: number }).currentSlide === slide
        ? (viewer as unknown as { highlightLayer: FakeEl }).highlightLayer : undefined
      : (viewer as unknown as { _slots: Map<number, { highlightLayer: FakeEl }> })._slots.get(slide)?.highlightLayer;
    return {
      viewer, load, errors, engine: () => engine,
      boxes: (slide = 0) => (layer(slide)?.children ?? []).flatMap((shape) => shape.children.map((box) => box.style.background)),
    };
  }

  it('paints the marks beside find and reports every one in the order given', async () => {
    const { viewer, boxes, engine } = await open();
    const collected = vi.spyOn(engine(), 'collectSlideRuns');
    const session = viewer.createMarkSession();
    expect(collected).not.toHaveBeenCalled();
    const marks = [
      { place: place(0, 'beta'), color: 'red' }, place(0), { place: place(2), color: null }, { slideId: 256, shapeId: '8' },
      place(0, 'gamma'), { slideId: 300, shapeId: '7' }, { slideIndex: 1, shapeId: '7' }, { slideIndex: 4, shapeId: '7' },
      { slideIndex: -1, shapeId: '7' },
    ];
    expect((await session.show(marks)).map(({ markIndex, status, location }) => [markIndex, status, location?.slide])).toEqual([
      [0, 'shown', 0], [1, 'shown', 0], [2, 'shown', 2], [3, 'not-drawn', undefined], [4, 'not-found', undefined],
      [5, 'not-found', undefined], [6, 'shown', 1], [7, 'not-found', undefined], [8, 'not-found', undefined],
    ]);
    expect(boxes()).toEqual(['red', 'plain']);
    // Only the slides that the marks name are read.
    expect(collected.mock.calls.map(([slide]) => slide)).not.toContain(3);
    await viewer.findText('alpha beta');
    expect(boxes()).toEqual(['red', 'plain', 'plain']);
    expect(await session.show([])).toEqual([]);
    expect(boxes()).toEqual(['plain']);
  });

  it('shares one active match with find', async () => {
    const { viewer, boxes } = await open();
    const session = viewer.createMarkSession();
    await session.show([{ place: place(0), color: 'red' }, { slideId: 256, shapeId: '8' }]);
    await viewer.findText('alpha beta');
    expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
    expect(boxes()).toEqual(['plain', 'active']);
    expect(await session.reveal(1)).toMatchObject({ status: 'not-drawn' });
    expect(boxes()).toEqual(['plain', 'active']);
    await viewer.findNext();
    expect(boxes()).toEqual(['red', 'active']);
  });

  it('marks what find and another viewer name', async () => {
    const { viewer, boxes } = await open();
    const [, , third] = await viewer.findText('beta');
    expect(third.place).toEqual({ slideId: 258, shapeId: '7', quote: { text: 'beta', occurrence: 0, before: 'alpha ', after: '' } });
    viewer.clearFind();
    const session = viewer.createMarkSession();
    await session.show([third.place!]);
    expect(await session.reveal(0)).toMatchObject({ location: { slide: 2 } });
    await vi.waitFor(() => expect(boxes(2)).toEqual(['active']));
  });

  it('names a slide by its index only where the file has no ids', async () => {
    const { viewer } = await open({ ids: null });
    const [match] = await viewer.findText('beta');
    expect(match.place).toMatchObject({ slideIndex: 0, shapeId: '7' });
    const session = viewer.createMarkSession();
    expect(await session.show([match.place!, place(0)])).toMatchObject([{ status: 'shown' }, { status: 'not-found' }]);
  });

  it('finds the other places beside malformed ones', async () => {
    const { viewer } = await open();
    const malformed = [null, 5, {}, { slideId: 256 }, { slideId: {}, shapeId: '7' }, { slideId: 256, shapeId: null },
      { slideId: 256, shapeId: '7', cell: 5 }, { slideId: 256, shapeId: '7', cell: {} }, { slideId: 256, shapeId: '7', quote: 5 },
      { slideId: 256, shapeId: '7', quote: '' }, { slideId: 256, shapeId: '7', quote: { text: null } }] as unknown as PptxPlace[];
    const found = await viewer.createMarkSession().show([...malformed, place(0)]);
    expect(found.map(({ status }) => status)).toEqual([...malformed.map(() => 'not-found'), 'shown']);
  });

  it('draws nothing of what was cleared while another slide is rendered', async () => {
    const { viewer, boxes } = await open();
    if (!(viewer instanceof PptxViewer)) return;
    const layer = () => (viewer as unknown as { highlightLayer: FakeEl }).highlightLayer.children.length;
    const session = viewer.createMarkSession();
    for (const drop of [() => session.clear(), () => viewer.clearFind()]) {
      await viewer.goToSlide(0);
      await session.show([place(0)]);
      await viewer.findText('beta');
      expect(layer()).toBeGreaterThan(0);
      const moved = viewer.goToSlide(1);
      drop();
      expect(layer()).toBe(0);
      await moved;
      viewer.clearFind();
      session.clear();
      expect(boxes(1)).toEqual([]);
    }
    await viewer.goToSlide(0);
    await session.show([place(0)]);
    const moved = viewer.goToSlide(1);
    session.dispose();
    expect(layer()).toBe(0);
    await moved;
  });

  it('does not choose between slides with one id', async () => {
    const { viewer } = await open({ ids: [256, 257, 257, 258] });
    expect(await viewer.createMarkSession().show([place(1)])).toMatchObject([{ status: 'ambiguous' }]);
  });

  it('draws nothing on hidden slides that are left out, until they are shown', async () => {
    const { viewer, boxes } = await open({ hidden: [0, 2], skip: true });
    const session = viewer.createMarkSession();
    expect(await session.show([place(2), place(1), { slideId: 258, shapeId: '9' }]))
      .toMatchObject([{ status: 'not-drawn' }, { status: 'shown' }, { status: 'not-found' }]);
    expect(boxes(1)).toEqual(['plain']);
    await viewer.setHiddenSlideMode('show');
    expect(await session.reveal(0)).toMatchObject({ status: 'shown', location: { slide: 2 } });
    await vi.waitFor(() => expect(boxes(2)).toEqual(['active']));
    await viewer.setHiddenSlideMode('skip');
    expect(await session.reveal(0)).toMatchObject({ status: 'not-drawn' });
  });

  it('finds the marks of all slides again when the hidden slides change', async () => {
    const { viewer, boxes } = await open({ hidden: [2] });
    await viewer.createMarkSession().show([place(0), place(1), place(3)]);
    await viewer.setHiddenSlideMode('skip');
    await tick();
    for (const slide of [1, 3]) {
      if (viewer instanceof PptxViewer) await viewer.goToSlide(slide);
      else viewer.scrollToSlide(slide);
      await vi.waitFor(() => expect(boxes(slide)).toEqual(['plain']));
    }
  });

  it('shows the marks of a deck whose slides are all hidden', async () => {
    const { viewer } = await open({ hidden: [0, 1, 2, 3], skip: true });
    expect(await viewer.createMarkSession().show([place(0)])).toMatchObject([{ status: 'shown' }]);
  });

  it('drops the marks with the presentation', async () => {
    const { viewer, boxes, load } = await open();
    const session = viewer.createMarkSession();
    await session.show([place(0)]);
    await load();
    expect(boxes()).toEqual([]);
    expect(await session.reveal(0)).toBeNull();
    expect(await session.show([place(0)])).toMatchObject([{ status: 'shown' }]);
    expect(boxes()).toEqual(['plain']);
  });

  it('paints each slide as it is read, the visible one and the revealed one first', async () => {
    const { viewer, boxes, engine } = await open();
    const reads: { slide: number; done(): void }[] = [];
    vi.spyOn(engine(), 'collectSlideRuns').mockImplementation((slide) => new Promise((resolve) => {
      reads.push({ slide, done: () => resolve([...engine().feedTextRuns!]) });
    }));
    const next = async () => {
      await vi.waitFor(() => expect(reads).not.toEqual([]));
      reads[0].done();
      return reads.shift()!.slide;
    };
    const session = viewer.createMarkSession();
    const pending = session.show([place(3), place(2), place(1), place(0)]);
    expect(await next()).toBe(0);
    await vi.waitFor(() => expect(boxes()).toEqual(['plain']));
    await vi.waitFor(() => expect(reads).not.toEqual([]));
    const revealed = session.reveal(0);
    const order = [await next(), await next()];
    expect(order[1]).toBe(3);
    expect(await revealed).toMatchObject({ location: { slide: 3 } });
    await next();
    expect((await pending).map(({ status }) => status)).toEqual(['shown', 'shown', 'shown', 'shown']);
  });

  it('marks slides as they become ready', async () => {
    const { viewer, engine, boxes } = await open();
    engine().setLayoutProgress(2);
    const session = viewer.createMarkSession();
    let done = false;
    const pending = session.show([place(0), place(2), place(3)]).finally(() => { done = true; });
    expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
    expect(boxes()).toEqual(['active']);
    const revealed = session.reveal(1);
    await tick();
    engine().setLayoutProgress(3);
    expect(await revealed).toMatchObject({ location: { slide: 2 } });
    expect(done).toBe(false);
    engine().setLayoutProgress(4, true);
    expect(await pending).toMatchObject([{ status: 'shown' }, { status: 'shown' }, { status: 'shown' }]);
  });

  it('rejects with the failure of the layout, and once', async () => {
    const { viewer, engine, errors } = await open();
    engine().setLayoutProgress(2);
    const session = viewer.createMarkSession();
    const error = new Error('layout');
    const rejected = expect(session.show([place(0), place(3)])).rejects.toBe(error);
    await tick();
    engine().setLayoutProgress(2, false, error);
    await rejected;
    expect(errors).toEqual([]);
    expect(await session.reveal(0)).toMatchObject({ status: 'shown' });
  });

  it('ends with a later call and with the viewer', async () => {
    const { viewer, engine } = await open();
    engine().setLayoutProgress(2);
    const session = viewer.createMarkSession();
    const first = session.show([place(3)]);
    const second = session.show([place(3)]);
    expect(await first).toEqual([]);
    const reveal = session.reveal(0);
    viewer.destroy();
    expect(await second).toEqual([]);
    expect(await reveal).toBeNull();
    expect(await session.show([place(0)])).toEqual([]);
  });
});
