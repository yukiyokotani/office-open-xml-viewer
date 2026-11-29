import { afterEach, describe, expect, it, vi } from 'vitest';

// A table whose rows grow paints beyond its authored frame. Main-mode hit
// testing uses the extent the latest successful display render reported
// (TableHitExtents): published after the render, never by a failed render or
// by text collection, bounded, and cleared on destroy. An unrendered slide
// is hit by its authored frame.
const EMU = 12700;
type Opts = {
  onTableExtent?: (index: number, extent: { height: number; width: number }) => void;
  onPaintComplete?: () => void;
  onTextRun?: unknown;
};
const grid = (heightPt: number) => ({ height: heightPt * EMU, width: 100 * EMU });
const renderer = vi.hoisted(() => ({
  paint: async (_opts: Opts): Promise<void> => undefined,
}));
vi.mock('./renderer', async (importOriginal) => ({
  ...await importOriginal<typeof import('./renderer')>(),
  renderSlideWithEmbeddedFonts: async (...args: unknown[]) => renderer.paint(args[4] as Opts),
}));
vi.mock('./font-requests', async (importOriginal) => ({
  ...await importOriginal<typeof import('./font-requests')>(),
  pptxSlideOfficeFontRequests: () => [],
}));

const { PptxPresentation, viewerRenders } = await import('./presentation');
const { renderExtentsOf } = await import('./table-hit-extents');

class SilentWorker {
  postMessage(): void {}
  addEventListener(): void {}
  removeEventListener(): void {}
  terminate(): void {}
}

const G = globalThis as Record<string, unknown>;
const ORIGINAL = { Worker: G.Worker, location: G.location, OffscreenCanvas: G.OffscreenCanvas, document: G.document };
afterEach(() => {
  Object.assign(G, ORIGINAL);
  renderer.paint = async () => undefined;
  vi.restoreAllMocks();
});

type Internals = {
  _parse(): Promise<void>;
  _waitForSlide(): Promise<void>;
  _assertSlideIndex(): void;
  _officeRoutesForRequests(): Promise<{ routes: Map<string, string>; installed: Set<string> }>;
};

const table = {
  type: 'table', x: 0, y: 0, width: 100 * EMU, height: 20 * EMU, rotation: 0, flipH: false, flipV: false,
  cols: [100 * EMU], rows: [{ height: 20 * EMU, cells: [] }],
};

async function loadMain() {
  G.Worker = SilentWorker;
  G.location = { href: 'http://localhost/' };
  G.OffscreenCanvas = class { constructor(public width: number, public height: number) {} };
  const proto = PptxPresentation.prototype as unknown as Internals;
  vi.spyOn(proto, '_parse').mockImplementationOnce(async function (this: object) {
    Object.assign(this, {
      _preflight: {
        slideCount: 20, slideWidth: 914400, slideHeight: 914400,
        defaultTextColor: null, majorFont: null, minorFont: null,
        hlinkColor: null, folHlinkColor: null, embeddedFonts: [], slides: [],
        fontPreloadNames: [],
      },
      _slides: {
        withSlide: (_index: number, use: (slide: object) => unknown) => use({ elements: [table] }),
        clear: () => undefined,
      },
    });
  });
  vi.spyOn(proto, '_waitForSlide').mockResolvedValue(undefined);
  vi.spyOn(proto, '_assertSlideIndex').mockReturnValue(undefined);
  vi.spyOn(proto, '_officeRoutesForRequests').mockResolvedValue({ routes: new Map(), installed: new Set() });
  const presentation = await PptxPresentation.load(new ArrayBuffer(0), {});
  const canvas = { width: 0, height: 0 } as unknown as OffscreenCanvas;
  const render = (slide: number, heightPt: number | null) => {
    renderer.paint = async (opts) => {
      if (heightPt !== null) opts.onTableExtent?.(0, grid(heightPt));
      opts.onPaintComplete?.();
    };
    return presentation.renderSlide(canvas, slide, { width: 100, dpr: 1 });
  };
  const hits = async (slide: number, yPt: number) =>
    (await presentation.getElementContextAt(slide, { x: 10 * EMU, y: yPt * EMU }))?.elementType === 'table';
  return { presentation, canvas, render, hits };
}

describe('main-mode table hit testing', () => {
  it('uses the authored frame until a display render publishes the painted extent', async () => {
    const { presentation, canvas, render, hits } = await loadMain();
    expect(await hits(0, 22)).toBe(false);
    await render(0, 24);
    expect(await hits(0, 22)).toBe(true);
    // A direct render attaches nothing to the canvas it painted.
    expect(renderExtentsOf(canvas)).toBeUndefined();
    // The authored frame is still reported, with its authored pivot.
    expect((await presentation.getElementContextAt(0, { x: 10 * EMU, y: 22 * EMU }))?.bounds.height).toBe(20 * EMU);
    expect(await hits(0, 25)).toBe(false);
    // A later render with no grown table publishes that too.
    await render(0, null);
    expect(await hits(0, 22)).toBe(false);
    presentation.destroy();
  });

  it('publishes atomically: an in-flight render keeps, a failed render leaves, the previous snapshot', async () => {
    const { presentation, canvas, render, hits } = await loadMain();
    await render(0, 24);
    let finish!: () => void;
    renderer.paint = async (opts) => {
      opts.onTableExtent?.(0, grid(30));
      await new Promise<void>((resolve) => { finish = resolve; });
      opts.onPaintComplete?.();
    };
    const inFlight = presentation.renderSlide(canvas, 0, { width: 100, dpr: 1 });
    await new Promise((resolve) => setTimeout(resolve, 0));
    expect(await hits(0, 27)).toBe(false);
    expect(await hits(0, 22)).toBe(true);
    finish();
    await inFlight;
    expect(await hits(0, 27)).toBe(true);

    renderer.paint = async (opts) => {
      opts.onTableExtent?.(0, grid(40));
      throw new Error('paint failed');
    };
    await expect(presentation.renderSlide(canvas, 0, { width: 100, dpr: 1 })).rejects.toThrow('paint failed');
    expect(await hits(0, 35)).toBe(false);
    expect(await hits(0, 27)).toBe(true);
    presentation.destroy();
  });

  it('does not publish from text collection', async () => {
    const { presentation, render, hits } = await loadMain();
    await render(0, 24);
    renderer.paint = async (opts) => { opts.onTableExtent?.(0, grid(50)); opts.onPaintComplete?.(); };
    await presentation.collectSlideRuns(0, 100);
    expect(await hits(0, 45)).toBe(false);
    expect(await hits(0, 22)).toBe(true);
    presentation.destroy();
  });

  it('retains the most recently rendered slides only, and clears on destroy', async () => {
    const { presentation, render, hits } = await loadMain();
    for (let slide = 0; slide < 10; slide++) await render(slide, 24);
    const store = (presentation as unknown as { _tableHitExtentsStore: { size: number } })._tableHitExtentsStore;
    expect(store.size).toBe(8);
    expect(await hits(0, 22)).toBe(false);
    expect(await hits(1, 22)).toBe(false);
    expect(await hits(9, 22)).toBe(true);
    expect(await hits(2, 22)).toBe(true);
    presentation.destroy();
    expect(store.size).toBe(0);
  });

  it('does not commit a paint a newer render superseded', async () => {
    const { presentation, canvas, render, hits } = await loadMain();
    await render(0, 24);
    // The renderer returns early without completing its paint.
    renderer.paint = async (opts) => { opts.onTableExtent?.(0, grid(30)); };
    await presentation.renderSlide(canvas, 0, { width: 100, dpr: 1 });
    expect(await hits(0, 27)).toBe(false);
    expect(await hits(0, 22)).toBe(true);
    presentation.destroy();
  });

  it('commits nothing from a paint still in flight when the presentation is destroyed', async () => {
    const { presentation, canvas, render } = await loadMain();
    await render(0, 24);
    let finish!: () => void;
    renderer.paint = async (opts) => {
      opts.onTableExtent?.(0, grid(30));
      await new Promise<void>((resolve) => { finish = resolve; });
      opts.onPaintComplete?.();
    };
    const inFlight = presentation.renderSlide(canvas, 0, { width: 100, dpr: 1 }).catch(() => undefined);
    await new Promise((resolve) => setTimeout(resolve, 0));
    const store = (presentation as unknown as { _tableHitExtentsStore: { size: number } })._tableHitExtentsStore;
    presentation.destroy();
    finish();
    await inFlight;
    expect(store.size).toBe(0);
  });

  it('counts renders without extensions toward recency', async () => {
    const { presentation, render, hits } = await loadMain();
    await render(0, 24);
    for (let slide = 1; slide <= 8; slide++) await render(slide, null);
    expect(await hits(0, 22)).toBe(false);
    await render(9, 24);
    expect(await hits(9, 22)).toBe(true);
    presentation.destroy();
  });

  it('commits a bitmap render only once the bitmap is handed off', async () => {
    const { presentation, render, hits } = await loadMain();
    await render(0, 24);
    renderer.paint = async (opts) => { opts.onTableExtent?.(0, grid(30)); opts.onPaintComplete?.(); };
    // The OffscreenCanvas cannot hand its bitmap off: nothing is committed.
    G.OffscreenCanvas = class { transferToImageBitmap() { throw new Error('handoff failed'); } };
    await expect(presentation.renderSlideToBitmap(0, { width: 100, dpr: 1 })).rejects.toThrow('handoff failed');
    expect(await hits(0, 27)).toBe(false);
    // A handed-off direct bitmap publishes to the direct cache only: the
    // bitmap itself carries nothing (nothing outlives the bounded cache).
    const bitmap = { close() {} };
    G.OffscreenCanvas = class { transferToImageBitmap() { return bitmap; } };
    const result = await presentation.renderSlideToBitmap(0, { width: 100, dpr: 1 });
    expect(result).toBe(bitmap);
    expect(renderExtentsOf(result)).toBeUndefined();
    expect(await hits(0, 27)).toBe(true);
    presentation.destroy();
  });
  it('keeps a direct caller\'s extents when a viewer renders the same slide', async () => {
    const { presentation, canvas, render, hits } = await loadMain();
    await render(0, 24);
    // Viewer renders (which a viewer may later discard as superseded) keep
    // their extents with their result and leave the direct cache alone.
    renderer.paint = async (opts) => { opts.onTableExtent?.(0, grid(30)); opts.onPaintComplete?.(); };
    await viewerRenders.renderSlide(presentation, canvas, 0, { width: 100, dpr: 1 });
    expect(renderExtentsOf(canvas)).toEqual(new Map([[0, grid(30)]]));
    const bitmap = { close() {} };
    G.OffscreenCanvas = class { transferToImageBitmap() { return bitmap; } };
    const viewerBitmap = await viewerRenders.renderSlideToBitmap(presentation, 0, { width: 100, dpr: 1 });
    expect(renderExtentsOf(viewerBitmap)).toEqual(new Map([[0, grid(30)]]));
    expect(await hits(0, 27)).toBe(false);
    expect(await hits(0, 22)).toBe(true);
    presentation.destroy();
  });
  it('publishes a presentSlide\'s extents only once its handle was created', async () => {
    const { presentation, render, hits } = await loadMain();
    await render(0, 24);
    renderer.paint = async (opts) => { opts.onTableExtent?.(0, grid(30)); opts.onPaintComplete?.(); };
    const context2d = { drawImage() {} };
    G.document = { createElement: () => ({ width: 0, height: 0, getContext: () => context2d }) };
    const canvas = {
      width: 0, height: 0, offsetWidth: 100, style: {}, getContext: () => context2d,
      addEventListener() {}, removeEventListener() {},
    } as unknown as HTMLCanvasElement;
    const internals = presentation as unknown as { _preflight: { slides: unknown[] } };
    // The slide's media cannot be fetched: presentSlide rejects after its
    // base render, and the direct cache keeps the previous extents.
    internals._preflight.slides[0] = {
      mediaElements: [{ type: 'media', mediaPath: 'ppt/media/m.mp4', mimeType: 'video/mp4', mediaKind: 'video', x: 0, y: 0, width: 1, height: 1 }],
    };
    vi.spyOn(PptxPresentation.prototype, 'getMedia').mockRejectedValue(new Error('no media'));
    await expect(presentation.presentSlide(canvas, 0, { width: 100, dpr: 1 })).rejects.toThrow();
    expect(await hits(0, 27)).toBe(false);
    expect(await hits(0, 22)).toBe(true);
    // Without media the handle is created, and its base render publishes.
    internals._preflight.slides[0] = { mediaElements: [] };
    const handle = await presentation.presentSlide(canvas, 0, { width: 100, dpr: 1 });
    expect(await hits(0, 27)).toBe(true);
    handle.destroy();
    presentation.destroy();
  });

});

describe('worker-mode bitmap extents', () => {
  it('commits nothing when onTextRun rejects the replayed runs, and commits them otherwise', async () => {
    const proto = PptxPresentation.prototype as unknown as Internals;
    vi.spyOn(proto, '_assertSlideIndex').mockReturnValue(undefined);
    vi.spyOn(proto, '_waitForSlide').mockResolvedValue(undefined);
    const bitmap = { close: vi.fn() };
    const instance = Object.create(PptxPresentation.prototype) as Record<string, unknown>;
    Object.assign(instance, {
      _mode: 'worker', _resourceFailure: null, _destroyed: false,
      _preflight: { slideCount: 1, slideWidth: 914400, slideHeight: 914400, slides: [] },
      _errorPlaceholderText: () => undefined,
      _bridge: {
        request: async () => ({
          kind: 'slideRendered', id: 1, bitmap, runs: [{ text: 'r' }],
          tableExtents: [[0, grid(24)]],
        }),
      },
    });
    G.OffscreenCanvas = class {};
    const presentation = instance as unknown as { renderSlideToBitmap: (typeof PptxPresentation.prototype)["renderSlideToBitmap"] };
    const store = () => (instance as { _tableHitExtentsStore?: { get(i: number): unknown } })._tableHitExtentsStore;
    await expect(presentation.renderSlideToBitmap(0, {
      width: 100, dpr: 1, onTextRun: () => { throw new Error('runs rejected'); },
    })).rejects.toThrow('runs rejected');
    expect(bitmap.close).toHaveBeenCalled();
    expect(store()?.get(0)).toBeUndefined();
    const result = await presentation.renderSlideToBitmap(0, { width: 100, dpr: 1, onTextRun: () => undefined });
    expect(renderExtentsOf(result)).toBeUndefined();
    expect(store()?.get(0)).toEqual(new Map([[0, grid(24)]]));
  });
});
