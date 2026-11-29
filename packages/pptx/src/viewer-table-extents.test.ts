import { afterEach, describe, expect, it, vi } from 'vitest';
import { PptxPresentation } from './presentation.js';
import { PptxViewer } from './viewer.js';
import { FakePptxEngine, installDom, makeBorrowedPptxScrollViewer, makeContainer, makeEl, type FakeEl } from './scroll-viewer-test-dom.js';
import type { TableExtents } from './table-hit-extents.js';

// Table hit extents travel with the render result: a viewer hit tests with
// the extents of the render it committed, and a stale render's extents never
// replace them (table-hit-extents.ts).
afterEach(() => {
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
});

const SLIDE_WIDTH = 9_144_000;
const SLIDE_HEIGHT = 6_858_000;
const flush = async () => { for (let i = 0; i < 20; i++) await Promise.resolve(); };
const extentsOf = (slide: number): TableExtents => new Map([[0, { height: 1000 + slide, width: 2000 }]]);

describe('PptxViewer table extents', () => {
  it.each(['main', 'worker'] as const)('defers hits until navigation commits (%s)', async (mode) => {
    installDom();
    const canvas = makeEl('canvas');
    canvas.clientWidth = 960;
    canvas.clientHeight = 720;
    const engine = new FakePptxEngine(2, SLIDE_WIDTH, SLIDE_HEIGHT, mode, true);
    engine.tableExtentsFor = extentsOf;
    vi.spyOn(PptxPresentation, 'load').mockResolvedValue(engine.asPres());
    const viewer = new PptxViewer(canvas as unknown as HTMLCanvasElement, { mode, enableElementSelection: true });
    const calls = mode === 'worker' ? engine.bitmapCalls : engine.renderCalls;
    const loading = viewer.load('deck.pptx');
    await flush();
    calls[0].resolve();
    await loading;

    const click = () => (canvas.parentElement as FakeEl).dispatch('click', {
      button: 0, clientX: 480, clientY: 360, defaultPrevented: false,
    });
    const navigation = viewer.goToSlide(1);
    click();
    expect(engine.elementContextCalls).toEqual([]);

    calls[1].resolve();
    await navigation;
    click();
    expect(engine.elementContextCalls[0]?.slideIndex).toBe(1);
    expect(engine.elementContextExtents).toEqual([extentsOf(1)]);
    viewer.destroy();
  });

  it.each(['main', 'worker'] as const)('hit tests with the committed render\'s extents, not a stale one (%s)', async (mode) => {
    installDom();
    const canvas = makeEl('canvas');
    canvas.clientWidth = 960;
    canvas.clientHeight = 720;
    const engine = new FakePptxEngine(2, SLIDE_WIDTH, SLIDE_HEIGHT, mode, true);
    engine.tableExtentsFor = extentsOf;
    vi.spyOn(PptxPresentation, 'load').mockResolvedValue(engine.asPres());
    const viewer = new PptxViewer(canvas as unknown as HTMLCanvasElement, { mode, enableElementSelection: true });
    const loading = viewer.load('deck.pptx');
    await flush();
    const calls = () => (mode === 'worker' ? engine.bitmapCalls : engine.renderCalls);
    // Slide 0's render is in flight; navigating away supersedes it.
    const first = calls()[0]!;
    const navigation = viewer.goToSlide(1);
    await flush();
    const second = calls()[calls().length - 1]!;
    expect(second.slide).toBe(1);
    second.resolve();
    await navigation;
    // The stale slide-0 render lands late and is discarded with its extents.
    first.resolve();
    await loading.catch(() => undefined);
    await flush();

    (canvas.parentElement as FakeEl).dispatch('click', { button: 0, clientX: 480, clientY: 360, defaultPrevented: false });
    await flush();
    expect(engine.elementContextExtents.at(-1)).toEqual(extentsOf(1));
    viewer.destroy();
  });
});

describe('PptxScrollViewer table extents', () => {
  it.each(['main', 'worker'] as const)('keeps each of nine mounted slides\' own extents (%s)', async (mode) => {
    installDom();
    // Tall enough that all twelve slides mount (more than the eight-slide
    // direct-render cache).
    const container = makeContainer(960, 12 * 800);
    const engine = new FakePptxEngine(12, SLIDE_WIDTH, SLIDE_HEIGHT, mode);
    engine.tableExtentsFor = extentsOf;
    const viewer = makeBorrowedPptxScrollViewer(container as unknown as HTMLElement, {
      presentation: engine.asPres(),
      mode,
      enableElementSelection: true,
    });
    const scrollHost = (container.children[0] as FakeEl).children[0] as FakeEl;
    scrollHost.clientHeight = 12 * 800;
    scrollHost.clientWidth = 960;
    viewer.relayout();
    await flush();
    const internals = viewer as unknown as {
      _scrollHost: FakeEl;
      _slots: Map<number, { canvas: FakeEl }>;
    };
    const mounted = [...internals._slots.keys()].sort((a, b) => a - b);
    expect(mounted.length).toBeGreaterThanOrEqual(9);
    for (const index of mounted) {
      const slot = internals._slots.get(index)!;
      slot.canvas.clientWidth = 960;
      slot.canvas.clientHeight = 720;
      internals._scrollHost.dispatch('click', {
        target: slot.canvas, button: 0, clientX: 480, clientY: 360, defaultPrevented: false,
      });
      await flush();
      expect(engine.elementContextExtents.at(-1), `slide ${index}`).toEqual(extentsOf(index));
    }
    viewer.destroy();
  });
});
