import { afterEach, describe, expect, it, vi } from 'vitest';
import { WorkerBridge, type WorkerLike } from '@silurus/ooxml-core/worker';
import { PptxPresentation } from './presentation.js';
import type { RenderWorkerResponse } from './worker-protocol.js';

/**
 * Worker-mode slide painting must use a surface created by the caller and
 * transferred, exactly like the main-mode path paints into one created in the
 * caller. Run collection paints too, so it follows the same rule. The loopback
 * hands the posted object to the worker unchanged, standing in for the
 * transfer; the parser is stubbed so the real worker entries run without WASM.
 */

const mocks = vi.hoisted(() => ({
  render: vi.fn(async (..._args: unknown[]) => undefined),
  elements: [] as unknown[],
}));

class FakePptxArchive {
  constructor(_bytes: Uint8Array) {}
  presentation_bootstrap(): Uint8Array {
    return new TextEncoder().encode(JSON.stringify({
      slideCount: 1, slideWidth: 914400, slideHeight: 914400,
      defaultTextColor: null, majorFont: null, minorFont: null,
      hlinkColor: null, folHlinkColor: null, embeddedFonts: [],
      slides: [{ index: 0, partName: 'ppt/slides/slide1.xml' }],
    }));
  }
  pull_slide(): Uint8Array {
    return new TextEncoder().encode(JSON.stringify({
      index: 0, slideNumber: 1, partName: 'ppt/slides/slide1.xml',
      background: null, elements: mocks.elements, notes: null, hidden: false,
    }));
  }
  slide_cursor_resource_usage(): Uint8Array {
    return new TextEncoder().encode(JSON.stringify({
      archiveEntryCount: 1, declaredInflatedBytes: 1, distinctInflatedBytes: 1, operationInflatedBytes: 1,
    }));
  }
  acknowledge_slide(): void {}
  cancel_slide(): void {}
  close_presentation_session(): void {}
  assert_healthy(): void {}
  free(): void {}
}

vi.mock('./wasm/pptx_parser.js', () => ({
  default: async () => undefined, reinit: async () => undefined, PptxArchive: FakePptxArchive,
}));
vi.mock('./font-requests', async (load) => ({
  ...await load<typeof import('./font-requests')>(),
  pptxSlideOfficeFontRequests: () => [],
}));
vi.mock('./renderer', () => ({ renderSlideWithEmbeddedFonts: mocks.render, dropImageBitmapCache: vi.fn() }));

class FakeOffscreenCanvas {
  static created: FakeOffscreenCanvas[] = [];
  contextRequests = 0;
  readonly bitmap = { close: vi.fn() } as unknown as ImageBitmap;
  constructor(public width: number, public height: number) {
    FakeOffscreenCanvas.created.push(this);
  }
  getContext(): null { this.contextRequests += 1; return null; }
  transferToImageBitmap(): ImageBitmap { return this.bitmap; }
}

interface Posted { message: Record<string, unknown>; transfer: unknown[]; surfaces: unknown[] }

/** Host-side Worker whose messages reach the worker module's `self`. */
class LoopbackWorker implements WorkerLike {
  readonly posted: Posted[] = [];
  readonly received: unknown[] = [];
  private readonly listeners = new Set<(event: MessageEvent) => void>();
  constructor(private readonly scope: { onmessage: ((event: MessageEvent) => unknown) | null }) {}
  postMessage(message: unknown, transfer: Transferable[] = []): void {
    // Snapshot transferred surfaces at the moment of transfer.
    const surfaces = transfer.map((item) => item instanceof FakeOffscreenCanvas
      ? { width: item.width, height: item.height, contextRequests: item.contextRequests }
      : item);
    this.posted.push({ message: message as Record<string, unknown>, transfer, surfaces });
    void this.scope.onmessage?.({ data: message } as MessageEvent);
  }
  receive(data: unknown): void {
    this.received.push(data);
    for (const listener of this.listeners) listener({ data } as MessageEvent);
  }
  addEventListener(type: 'message' | 'messageerror' | 'error', listener: (event: never) => void): void {
    if (type === 'message') this.listeners.add(listener as (event: MessageEvent) => void);
  }
  removeEventListener(_type: 'message' | 'messageerror' | 'error', listener: (event: never) => void): void {
    this.listeners.delete(listener as (event: MessageEvent) => void);
  }
  terminate(): void {}
}

async function loadWorker(variant: 'parser' | 'model-source' | 'odp-source' = 'parser') {
  vi.resetModules();
  const scope = {
    onmessage: null as ((event: MessageEvent) => Promise<void>) | null,
    postMessage: (message: unknown) => worker.receive(message),
  };
  const worker = new LoopbackWorker(scope);
  vi.stubGlobal('self', scope);
  vi.stubGlobal('OffscreenCanvas', FakeOffscreenCanvas);
  await import('./render-worker.js');
  const dispatch = (data: unknown) => scope.onmessage!({ data } as MessageEvent);
  await dispatch({ kind: 'init', wasmUrl: 'x' });
  await dispatch({
    kind: 'parse', id: 100, buffer: new ArrayBuffer(1),
    resourcePolicy: { maxArchiveEntryBytes: null, maxTotalInflatedBytes: null, maxArchiveEntries: null , internalLimitScale: 1},
    ...(variant !== 'parser' ? {
      source: { protocol: 'ooxml-model-source-module/v2', target: 'pptx', moduleUrl: 'x', config: {} },
      sourceOwnerUrl: new URL('./test-support/worker-source-owner.ts', import.meta.url).href,
    } : {}),
    ...(variant === 'odp-source' ? { tableRowHeightRule: 'fixedUnlessSlack' } : {}),
  });
  expect(worker.received).toContainEqual(expect.objectContaining({ kind: 'presentationReady', id: 100 }));
  const bridge = new WorkerBridge<RenderWorkerResponse>(worker, {
    correlate: (response) => ('id' in response ? response.id : undefined),
  });
  const instance = Object.create(PptxPresentation.prototype) as Record<string, unknown>;
  Object.assign(instance, {
    _mode: 'worker', _bridge: bridge, _resourceFailure: null, _destroyed: false,
    _bootstrap: { slideCount: 1 }, _availableSlideCount: 1,
  });
  return { presentation: instance as unknown as PptxPresentation, worker, dispatch };
}

function expectCallerSurface(worker: LoopbackWorker, kind: string): FakeOffscreenCanvas {
  expect(FakeOffscreenCanvas.created).toHaveLength(1);
  const [canvas] = FakeOffscreenCanvas.created;
  const request = worker.posted.find((post) => post.message.kind === kind)!;
  expect(request.message.canvas).toBe(canvas);
  expect(request.transfer).toHaveLength(1);
  expect(request.transfer[0]).toBe(canvas);
  expect(request.surfaces).toEqual([{ width: 1, height: 1, contextRequests: 0 }]);
  expect(mocks.render).toHaveBeenCalledOnce();
  expect(mocks.render.mock.calls[0]![0]).toBe(canvas);
  return canvas!;
}

afterEach(() => {
  vi.unstubAllGlobals();
  mocks.render.mockReset();
  mocks.render.mockImplementation(async () => undefined);
  mocks.elements = [];
  FakeOffscreenCanvas.created = [];
});

describe('PPTX render worker bitmap surface', () => {
  it('paints renderSlideToBitmap into the contextless 1x1 canvas transferred from the caller', async () => {
    const { presentation, worker } = await loadWorker();

    const bitmap = await presentation.renderSlideToBitmap(0, { width: 320, dpr: 1 });

    expect(bitmap).toBe(expectCallerSurface(worker, 'renderSlide').bitmap);
  });

  it('paints collectSlideRuns into the contextless 1x1 canvas transferred from the caller', async () => {
    const { presentation, worker } = await loadWorker();
    mocks.render.mockImplementationOnce(async (...args: unknown[]) => {
      (args[5] as (run: unknown) => void)({ text: 'run' });
    });

    await expect(presentation.collectSlideRuns(0, 320)).resolves.toEqual([{ text: 'run' }]);

    expectCallerSurface(worker, 'collectRuns');
  });

  it('keeps a worker-local surface for requests that carry no canvas', async () => {
    const { worker, dispatch } = await loadWorker();

    await dispatch({ kind: 'renderSlide', id: 7, slideIndex: 0, width: 320, dpr: 1 });
    await dispatch({ kind: 'collectRuns', id: 8, slideIndex: 0, width: 320 });

    expect(FakeOffscreenCanvas.created).toHaveLength(2);
    expect(mocks.render.mock.calls[0]![0]).toBe(FakeOffscreenCanvas.created[0]);
    expect(mocks.render.mock.calls[1]![0]).toBe(FakeOffscreenCanvas.created[1]);
    expect(worker.received).toContainEqual(expect.objectContaining({
      kind: 'slideRendered', id: 7, bitmap: FakeOffscreenCanvas.created[0]!.bitmap,
    }));
    expect(worker.received).toContainEqual(expect.objectContaining({ kind: 'runsCollected', id: 8 }));
  });
});

describe('PPTX render worker table row sizing', () => {
  // The model-source loader sets the row sizing of a LoadOptions.odp parse;
  // the render worker carries it to every render, so the source's tables are
  // sized fixedUnlessSlack without a model field.
  it.each([['parser', false], ['model-source', false], ['odp-source', true]] as const)(
    'passes tableRowHeightRule for %s slides when painting and collecting runs', async (variant, expected) => {
      const { presentation } = await loadWorker(variant);

      await presentation.renderSlideToBitmap(0, { width: 320, dpr: 1 });
      await presentation.collectSlideRuns(0, 320);

      expect(mocks.render).toHaveBeenCalledTimes(2);
      for (const call of mocks.render.mock.calls) {
        expect((call[4] as { tableRowHeightRule?: string }).tableRowHeightRule === 'fixedUnlessSlack').toBe(expected);
      }
    },
  );
});

describe('PPTX render worker table cell text columns', () => {
  // One-column table cells are a PPTX parser rule; a model source's
  // (legacyPpt, odp) cells keep their authored columns.
  it.each([['parser', 'single'], ['model-source', undefined], ['odp-source', undefined]] as const)(
    'passes tableCellTextColumns for %s slides when painting and collecting runs', async (variant, expected) => {
      const { presentation } = await loadWorker(variant);

      await presentation.renderSlideToBitmap(0, { width: 320, dpr: 1 });
      await presentation.collectSlideRuns(0, 320);

      expect(mocks.render).toHaveBeenCalledTimes(2);
      for (const call of mocks.render.mock.calls) {
        expect((call[4] as { tableCellTextColumns?: string }).tableCellTextColumns).toBe(expected);
      }
    },
  );
});

describe('PPTX render worker lone-tab line break', () => {
  it.each([['parser', true], ['model-source', false], ['odp-source', false]] as const)(
    'passes loneTabAtLeftStop for %s slides when painting and collecting runs', async (variant, expected) => {
      const { presentation } = await loadWorker(variant);

      await presentation.renderSlideToBitmap(0, { width: 320, dpr: 1 });
      await presentation.collectSlideRuns(0, 320);

      expect(mocks.render).toHaveBeenCalledTimes(2);
      for (const call of mocks.render.mock.calls) {
        expect((call[4] as { loneTabAtLeftStop?: boolean }).loneTabAtLeftStop).toBe(expected);
      }
    },
  );
});

describe('PPTX render worker parsed text-colour chain', () => {
  // Issue #1989's hard black default needs the built-in parser's resolved
  // colour chain; a model source keeps the 0.89.7 fallback.
  it.each([['parser', true], ['model-source', false]] as const)(
    'passes parsedTextChain for %s slides when painting and collecting runs', async (variant, expected) => {
      const { presentation } = await loadWorker(variant);

      await presentation.renderSlideToBitmap(0, { width: 320, dpr: 1 });
      await presentation.collectSlideRuns(0, 320);

      expect(mocks.render).toHaveBeenCalledTimes(2);
      for (const call of mocks.render.mock.calls) {
        expect((call[4] as { parsedTextChain?: boolean }).parsedTextChain).toBe(expected);
      }
    },
  );
});

describe('PPTX render worker table hit testing', () => {
  // A table whose rows grow paints beyond its authored frame. The worker
  // keeps no hit state: a completed paint sends its table extents with its
  // bitmap, and a hit test uses the extents its request carries (those of
  // the render the caller shows), else the authored frames.
  const EMU = 12700;
  const table = {
    type: 'table', x: 0, y: 0, width: 100 * EMU, height: 20 * EMU, rotation: 0, flipH: false, flipV: false,
    cols: [100 * EMU], rows: [{ height: 20 * EMU, cells: [] }],
  };
  const grid = (heightPt: number) => ({ height: heightPt * EMU, width: 100 * EMU });
  const reporting = (heightPt: number, complete = true) =>
    async (...args: unknown[]): Promise<undefined> => {
      const opts = args[4] as {
        onTableExtent?: (index: number, extent: { height: number; width: number }) => void;
        onPaintComplete?: () => void;
      };
      opts.onTableExtent?.(0, grid(heightPt));
      if (complete) opts.onPaintComplete?.();
      return undefined;
    };
  let nextId = 100;
  const reply = (worker: LoopbackWorker, id: number) =>
    worker.received.find((message) => (message as { id?: number }).id === id) as Record<string, unknown>;
  const hits = async (
    dispatch: (data: unknown) => Promise<void>, worker: LoopbackWorker, yPt: number,
    tableExtents?: unknown,
  ) => {
    const id = nextId++;
    await dispatch({
      kind: 'hitTestElement', id, slideIndex: 0, point: { x: 10 * EMU, y: yPt * EMU }, options: {},
      ...(tableExtents ? { tableExtents } : {}),
    });
    return (reply(worker, id).context as { elementType: string } | null)?.elementType === 'table';
  };

  it('sends a completed paint\'s extents with its bitmap and hit tests by the request\'s', async () => {
    mocks.elements = [table];
    const { worker, dispatch } = await loadWorker();
    mocks.render.mockImplementation(reporting(24));
    await dispatch({ kind: 'renderSlide', id: 7, slideIndex: 0, width: 320, dpr: 1 });
    const extents = reply(worker, 7).tableExtents;
    expect(extents).toEqual([[0, grid(24)]]);
    // The worker keeps nothing: without the caller's extents the authored
    // frame answers; with them, the painted strip.
    expect(await hits(dispatch, worker, 22)).toBe(false);
    expect(await hits(dispatch, worker, 22, extents)).toBe(true);
    expect(await hits(dispatch, worker, 25, extents)).toBe(false);
  });

  it('sends no extents for an incomplete paint or a runs collection', async () => {
    mocks.elements = [table];
    const { worker, dispatch } = await loadWorker();
    mocks.render.mockImplementation(reporting(24, false));
    await dispatch({ kind: 'renderSlide', id: 7, slideIndex: 0, width: 320, dpr: 1 });
    expect(reply(worker, 7).tableExtents).toBeUndefined();
    mocks.render.mockImplementation(reporting(24));
    await dispatch({ kind: 'collectRuns', id: 8, slideIndex: 0, width: 320 });
    expect(reply(worker, 8).tableExtents).toBeUndefined();
  });
});

describe('PPTX collectSlideElements worker parity', () => {
  it('returns the contexts main mode builds from the same slide', async () => {
    const EMU = 12700;
    const frame = { rotation: 0, flipH: false, flipV: false };
    const picture = {
      type: 'picture', id: '4', x: 0, y: 0, width: 100 * EMU, height: 60 * EMU, ...frame,
      mimeType: 'image/png', dataUrl: '', imagePath: 'ppt/media/image1.png',
    };
    const turned = {
      type: 'shape', id: '5', name: 'Turned', x: 20 * EMU, y: 10 * EMU, width: 80 * EMU, height: 40 * EMU,
      rotation: 45, flipH: false, flipV: true, geometry: 'rect', fill: null, stroke: null, textBody: null,
      defaultTextColor: null, custGeom: null, adj: null, adj2: null, adj3: null, adj4: null, adj5: null,
      adj6: null, adj7: null, adj8: null, shadow: null,
    };
    mocks.elements = [picture, turned];
    const { presentation, worker } = await loadWorker();
    const fromWorker = await presentation.collectSlideElements(0, { maxTextCharacters: 2 });
    expect(worker.posted.find((post) => post.message.kind === 'collectElements')!.message.options)
      .toEqual({ maxTextCharacters: 2 });

    const main = Object.create(PptxPresentation.prototype) as Record<string, unknown>;
    Object.assign(main, {
      _mode: 'main', _resourceFailure: null, _destroyed: false, _preflight: { slideCount: 1 },
      _slides: { withSlide: async (_index: number, consume: (slide: unknown) => unknown) => consume({
        index: 0, slideNumber: 1, background: null, elements: mocks.elements,
      }) },
    });
    const fromMain = await (main as unknown as PptxPresentation).collectSlideElements(0, { maxTextCharacters: 2 });

    expect(fromMain.map(({ elementType, bounds }) => [elementType, bounds.rotation, bounds.flipV]))
      .toEqual([['picture', 0, false], ['shape', 45, true]]);
    expect(structuredClone(fromWorker)).toEqual(fromMain);
  });
});
