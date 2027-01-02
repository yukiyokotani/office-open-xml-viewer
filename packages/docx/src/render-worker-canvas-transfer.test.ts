import { afterEach, describe, expect, it, vi } from 'vitest';
import { WorkerBridge, deserializeWorkerError, type WorkerLike } from '@silurus/ooxml-core/worker';
import { acquireDocumentCanvasTargetContext } from './paint/canvas-document.js';
import { DocxDocument } from './document.js';
import { attachDocumentLayoutRuntime, documentLayoutRuntimeOf } from './layout/runtime-state.js';
import { buildPageLayers } from './layout/page-layers.js';
import { createPaintResourceRegistry } from './layout/paint-resources.js';
import type { DocumentLayout, DrawingLayout, ParagraphLayout, SourceRef } from './layout/types.js';
import type { RenderWorkerResponse } from './worker-protocol.js';

/**
 * Worker-mode bitmap rendering must paint into a surface created by the caller
 * and transferred, exactly like the main-mode path paints into one created in
 * the caller. The loopback hands the posted object to the worker unchanged,
 * standing in for the transfer; parsing and layout are stubbed so the real
 * worker entries can be driven without generated WASM.
 */

const mocks = vi.hoisted(() => ({
  render: vi.fn(async (..._args: unknown[]) => undefined),
  store: {},
  paginationFailure: undefined as 'before-publication' | 'after-publication' | 'abort' | undefined,
  registeredFonts: new Set<FontFace>(),
  nativeSentinels: [] as FontFace[] | null,
  /** When set, element queries in both realms read this layout and registry. */
  elementPage: undefined as {
    layout: import('./layout/types.js').DocumentLayout;
    registry: import('./layout/types.js').PaintResourceRegistry;
  } | undefined,
  elementSelections: [] as unknown[],
}));

class FakeDocxArchive {
  constructor(_bytes: Uint8Array) {}
  assert_healthy(): void {}
  resource_usage(): Uint8Array {
    return new TextEncoder().encode(JSON.stringify({
      archiveEntryCount: 1, declaredInflatedBytes: 1, distinctInflatedBytes: 1, operationInflatedBytes: 1,
    }));
  }
  free(): void {}
}

vi.mock('./wasm/docx_parser.js', () => ({
  default: async () => undefined, reinit: async () => undefined, DocxArchive: FakeDocxArchive,
}));
vi.mock('@silurus/ooxml-core', async (load) => ({
  ...await load<typeof import('@silurus/ooxml-core')>(),
  probeFontFamilyPresence: async () => ({ installed: new Set<string>(), checked: new Set<string>() }),
  releaseFontFaces: (faces: FontFace[]) => {
    for (const face of faces) mocks.registeredFonts.delete(face);
  },
  // Each parse registers its own sentinel faces in this realm.
  loadNativeRouteSentinels: async () => {
    if (mocks.nativeSentinels === null) return null;
    const face = {} as FontFace;
    mocks.registeredFonts.add(face);
    return [face];
  },
}));
vi.mock('./document-pull-worker.js', async (load) => ({
  ...await load<typeof import('./document-pull-worker.js')>(),
  DocumentPullWorker: class { open(): void {} async reset(): Promise<void> {} },
  createLocalDocumentPullTransport: () => ({}),
}));
vi.mock('./document-pull-client.js', async (load) => ({
  ...await load<typeof import('./document-pull-client.js')>(),
  materializeDocumentPullOwnedModelsSession: async () => ({ document: { body: [] }, ownedLayoutDocument: {} }),
}));
vi.mock('./vertical-render-capability.js', async (load) => ({
  ...await load<typeof import('./vertical-render-capability.js')>(),
  documentRenderCapabilities: () => ({ requiresDomVerticalGlyphLayout: false, carriesRunLanguage: false }),
}));
vi.mock('./layout-source-model-adapter.js', () => ({
  layoutSourceModelAdapterFromOwnedModel: () => ({
    document: { docId: '{DOC-ID}' }, source: { fatalParse: null, mathOccurrences: [], blocks: { sources: [] } },
  }),
}));
vi.mock('./font-plan.js', async (load) => ({
  ...await load<typeof import('./font-plan.js')>(),
  docxFontPresenceFamilies: () => [],
}));
vi.mock('./layout-runtime.js', async (load) => ({
  ...await load<typeof import('./layout-runtime.js')>(),
  createLayoutServices: () => ({}),
  nativeRouteLineRequests: () => [],
}));
vi.mock('./render-worker-layout.js', () => ({
  retainRenderWorkerDocumentLayout: () => ({
    defaultCurrentDateMs: 0, layoutServices: {},
    layoutVariants: { layoutFor: () => ({ pages: [] }) },
  }),
}));
vi.mock('./render-worker-metadata.js', () => ({
  projectRenderWorkerLayoutMeta: () => ({ pageCount: 1, pageSizes: [], bookmarkPages: [] }),
  renderWorkerLayoutMeta: () => ({ pageCount: 1, pageSizes: [], bookmarkPages: [] }),
}));
vi.mock('./render-worker-progressive.js', async () => ({
  paginateRenderWorkerDocumentProgressively: async (
    _doc: unknown, _source: unknown, sink: { publish(value: unknown): void },
  ) => {
    if (mocks.paginationFailure === 'abort') {
      const { PaginationAbortError } = await import('./layout/pagination-scheduler.js');
      throw new PaginationAbortError();
    }
    if (mocks.paginationFailure === 'before-publication') throw new Error('pagination failure');
    sink.publish({ pageCount: 1, unchangedPages: 0 });
    if (mocks.paginationFailure === 'after-publication') throw new Error('pagination failure');
    return 1;
  },
}));
vi.mock('./layout/runtime-state.js', async (load) => {
  const actual = await load<typeof import('./layout/runtime-state.js')>();
  return {
    ...actual,
    layoutSourceStoreOf: () => mocks.store,
    paintResourceRegistryOf: (owner: object) =>
      mocks.elementPage ? mocks.elementPage.registry : actual.paintResourceRegistryOf(owner),
  };
});
vi.mock('./layout/document-layout-variants.js', async (load) => {
  const actual = await load<typeof import('./layout/document-layout-variants.js')>();
  return {
    ...actual,
    selectDocumentLayoutPage: (...args: Parameters<typeof actual.selectDocumentLayoutPage>) => {
      if (!mocks.elementPage) return actual.selectDocumentLayoutPage(...args);
      mocks.elementSelections.push(args[1]);
      const layout = mocks.elementPage.layout;
      return { key: 'element-page', options: {} as never, layout, page: layout.pages[args[2]]! };
    },
  };
});
vi.mock('./text-run-projection.js', async (load) => ({
  ...await load<typeof import('./text-run-projection.js')>(),
  textRunsForSelectedPage: () => [],
}));
vi.mock('./renderer.js', async (load) => ({
  ...await load<typeof import('./renderer.js')>(),
  renderLayoutSourceToCanvas: mocks.render,
}));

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

async function loadWorker(parse = true) {
  vi.resetModules();
  const scope = {
    // A realm FontFaceSet; registrations themselves are mocked above.
    fonts: {} as FontFaceSet,
    onmessage: null as ((event: MessageEvent) => Promise<void>) | null,
    postMessage: (message: unknown) => worker.receive(message),
  };
  const worker = new LoopbackWorker(scope);
  vi.stubGlobal('self', scope);
  vi.stubGlobal('OffscreenCanvas', FakeOffscreenCanvas);
  await import('./render-worker.js');
  const dispatch = (data: unknown) => scope.onmessage!({ data } as MessageEvent);
  await dispatch({ type: 'init', wasmUrl: 'x' });
  if (parse) await dispatch({
    type: 'parse', id: 100, data: new ArrayBuffer(1), defaultCurrentDateMs: 0,
    resourcePolicy: { maxArchiveEntryBytes: null, maxTotalInflatedBytes: null, maxArchiveEntries: null , internalLimitScale: 1},
  });
  const bridge = new WorkerBridge<RenderWorkerResponse>(worker, {
    correlate: (response) => ('id' in response ? response.id : undefined),
    toError: (response) => 'type' in response && response.type === 'error' ? deserializeWorkerError(response) : undefined,
  });
  const document = Object.create(DocxDocument.prototype) as DocxDocument;
  Object.assign(document, { _mode: 'worker', _bridge: bridge });
  attachDocumentLayoutRuntime(document, 0);
  return { document, worker, dispatch };
}

afterEach(() => {
  vi.unstubAllGlobals();
  mocks.render.mockReset();
  mocks.paginationFailure = undefined;
  mocks.registeredFonts.clear();
  mocks.nativeSentinels = [];
  mocks.elementPage = undefined;
  mocks.elementSelections = [];
  FakeOffscreenCanvas.created = [];
});

describe('DOCX render worker bitmap surface', () => {
  it('passes the current parse request regional format to the painter', async () => {
    const parse = (id: number, extra: Record<string, unknown>) => ({
      type: 'parse', id, data: new ArrayBuffer(1), defaultCurrentDateMs: 0,
      resourcePolicy: { maxArchiveEntryBytes: null, maxTotalInflatedBytes: null, maxArchiveEntries: null , internalLimitScale: 1},
      ...extra,
    });
    // A page paint in the worker realm: the painter formats a built-in short
    // date (chart category and cell text) with the worker's document locale.
    const painted: Array<{ date: string }> = [];
    mocks.render.mockImplementation(async (_source, _canvas, _page, options) => {
      const core = await import('@silurus/ooxml-core');
      painted.push({ date: core.formatLocalizedExcelShortDate(45_659, false, (options as { regionalFormat: string }).regionalFormat) });
    });
    const { document, dispatch } = await loadWorker(false);
    await dispatch(parse(101, { regionalFormat: 'en-US' }));
    await document.renderPageToBitmap(0, { dpr: 1 });
    await dispatch(parse(102, { regionalFormat: 'fr-FR' }));
    await document.renderPageToBitmap(0, { dpr: 1 });
    expect(painted.map(entry => entry.date)).toEqual(['1/2/2025', '02/01/2025']);
  });

  it('retains ordinary progressive page reuse metadata after source dispatch is shared', async () => {
    const { worker, dispatch } = await loadWorker();
    await dispatch({
      type: 'parse', id: 101, data: new ArrayBuffer(1), defaultCurrentDateMs: 0,
      resourcePolicy: { maxArchiveEntryBytes: null, maxTotalInflatedBytes: null, maxArchiveEntries: null , internalLimitScale: 1},
      progressiveLayout: true,
    });
    expect(worker.received).toContainEqual(expect.objectContaining({
      type: 'layoutPartial', forId: 101,
      partial: expect.objectContaining({
        pageCount: 1, unchangedPages: 0, review: expect.objectContaining({ docId: '{DOC-ID}' }),
      }),
    }));
    expect(worker.received).toContainEqual(expect.objectContaining({
      type: 'parsedMeta', id: 101, unchangedPages: 1, meta: expect.objectContaining({ docId: '{DOC-ID}' }),
    }));
  });

  it('keeps published pages and their fonts usable after a late pagination failure until replacement', async () => {
    const { document, worker, dispatch } = await loadWorker(false);
    mocks.paginationFailure = 'after-publication';
    await dispatch({
      type: 'parse', id: 101, data: new ArrayBuffer(1), defaultCurrentDateMs: 0,
      resourcePolicy: { maxArchiveEntryBytes: null, maxTotalInflatedBytes: null, maxArchiveEntries: null , internalLimitScale: 1},
      progressiveLayout: true,
    });
    expect(worker.received).toContainEqual(expect.objectContaining({ type: 'layoutPartial', forId: 101 }));
    expect(worker.received).toContainEqual(expect.objectContaining({
      type: 'error', id: 101, message: 'pagination failure',
    }));
    mocks.render.mockImplementation(async () => {
      if (mocks.registeredFonts.size !== 1) throw new Error('Published fonts were released');
    });
    await expect(document.renderPageToBitmap(0, { dpr: 1 })).resolves.toBeDefined();

    const publishedFonts = [...mocks.registeredFonts];
    mocks.paginationFailure = undefined;
    await dispatch({
      type: 'parse', id: 102, data: new ArrayBuffer(1), defaultCurrentDateMs: 0,
      resourcePolicy: { maxArchiveEntryBytes: null, maxTotalInflatedBytes: null, maxArchiveEntries: null , internalLimitScale: 1},
    });
    expect(worker.received).toContainEqual(expect.objectContaining({ type: 'parsedMeta', id: 102 }));
    expect(publishedFonts.every((face) => !mocks.registeredFonts.has(face))).toBe(true);
    await expect(document.renderPageToBitmap(0, { dpr: 1 })).resolves.toBeDefined();
  });

  it('releases unpublished pages and fonts when pagination fails before publication', async () => {
    const { document, worker, dispatch } = await loadWorker(false);
    mocks.paginationFailure = 'before-publication';
    await dispatch({
      type: 'parse', id: 101, data: new ArrayBuffer(1), defaultCurrentDateMs: 0,
      resourcePolicy: { maxArchiveEntryBytes: null, maxTotalInflatedBytes: null, maxArchiveEntries: null , internalLimitScale: 1},
      progressiveLayout: true,
    });
    expect(worker.received).toContainEqual(expect.objectContaining({ type: 'error', id: 101 }));
    expect(worker.received).not.toContainEqual(expect.objectContaining({ type: 'layoutPartial', forId: 101 }));
    expect(mocks.registeredFonts.size).toBe(0);
    await expect(document.renderPageToBitmap(0, { dpr: 1 })).rejects.toThrow('Document not loaded');
  });

  it('continues on the main thread when this realm cannot register the route sentinels', async () => {
    // Main mode admits measured native-route lines with its own sentinels; a
    // worker that cannot register them must not lay the document out without
    // them, or the two modes would paginate differently.
    const { worker, dispatch } = await loadWorker(false);
    mocks.nativeSentinels = null;
    await dispatch({
      type: 'parse', id: 101, data: new ArrayBuffer(1), defaultCurrentDateMs: 0,
      resourcePolicy: { maxArchiveEntryBytes: null, maxTotalInflatedBytes: null, maxArchiveEntries: null , internalLimitScale: 1},
    });
    expect(worker.received).toContainEqual(expect.objectContaining({ type: 'mainThreadVerticalFallback', id: 101 }));
    expect(worker.received).not.toContainEqual(expect.objectContaining({ type: 'parsedMeta', id: 101 }));
  });

  it('suppresses ordinary progressive cancellation responses', async () => {
    const { worker, dispatch } = await loadWorker(false);
    mocks.paginationFailure = 'abort';
    await dispatch({
      type: 'parse', id: 101, data: new ArrayBuffer(1), defaultCurrentDateMs: 0,
      resourcePolicy: { maxArchiveEntryBytes: null, maxTotalInflatedBytes: null, maxArchiveEntries: null , internalLimitScale: 1},
      progressiveLayout: true,
    });
    expect(worker.received).not.toContainEqual(expect.objectContaining({ type: 'error', id: 101 }));
    expect(worker.received).not.toContainEqual(expect.objectContaining({ type: 'parsedMeta', id: 101 }));
  });

  it('rejects resource usage before an ordinary document is loaded', async () => {
    const { worker, dispatch } = await loadWorker(false);
    await dispatch({ type: 'resourceUsage', id: 101 });
    expect(worker.received).toContainEqual(expect.objectContaining({
      type: 'error', id: 101, message: 'No docx loaded',
    }));
  });

  it('paints renderPageToBitmap into the contextless 1x1 canvas transferred from the caller', async () => {
    const { document, worker } = await loadWorker();

    const bitmap = await document.renderPageToBitmap(0, { dpr: 1 });

    expect(FakeOffscreenCanvas.created).toHaveLength(1);
    const [canvas] = FakeOffscreenCanvas.created;
    const request = worker.posted.find((post) => post.message.type === 'renderPage')!;
    expect(request.message.canvas).toBe(canvas);
    expect(request.transfer).toHaveLength(1);
    expect(request.transfer[0]).toBe(canvas);
    expect(request.surfaces).toEqual([{ width: 1, height: 1, contextRequests: 0 }]);
    expect(mocks.render).toHaveBeenCalledExactlyOnceWith(mocks.store, canvas, 0, expect.anything());
    expect(bitmap).toBe(canvas!.bitmap);
  });

  it('keeps a worker-created context failure terminal on the ordinary worker error wire', async () => {
    const { worker, dispatch } = await loadWorker();
    mocks.render.mockImplementation(async (_source, canvas, _page, options) => {
      acquireDocumentCanvasTargetContext(canvas as OffscreenCanvas,
        (options as { callerOwnedCanvasTarget?: boolean }).callerOwnedCanvasTarget !== false);
    });
    await dispatch({ type: 'renderPage', id: 17, pageIndex: 0, opts: { dpr: 1 } });
    const failure = worker.received.find((value) => typeof value === 'object' && value !== null
      && 'type' in value && value.type === 'error' && 'id' in value && value.id === 17);
    expect(failure).toBeDefined();
    expect(failure).toHaveProperty('message', '2D canvas is unavailable for internally acquired DOCX paint surface');
    expect(failure).not.toHaveProperty('code', 'docx-caller-input');
    expect(worker.received).not.toContainEqual(expect.objectContaining({ type: 'pageRendered', id: 17 }));
    expect(FakeOffscreenCanvas.created[0]!.width).toBe(1);
    expect(FakeOffscreenCanvas.created[0]!.height).toBe(1);
  });
  it('keeps a worker-local surface for a request that carries no canvas', async () => {
    const { worker, dispatch } = await loadWorker();

    await dispatch({ type: 'renderPage', id: 7, pageIndex: 0, opts: { dpr: 1 } });

    expect(FakeOffscreenCanvas.created).toHaveLength(1);
    const [canvas] = FakeOffscreenCanvas.created;
    expect(mocks.render).toHaveBeenCalledExactlyOnceWith(mocks.store, canvas, 0, expect.anything());
    expect(worker.received).toContainEqual(expect.objectContaining({
      type: 'pageRendered', id: 7, bitmap: canvas!.bitmap,
    }));
  });
});

describe('DOCX collectPageElements worker parity', () => {
  const frame = { xPt: 10, yPt: 20, widthPt: 100, heightPt: 60 };
  const source = (path: readonly number[]): SourceRef => ({ story: 'body', storyInstance: 'body', path });
  const drawing = (id: string, order: number, resourceKind: 'image' | 'chart', resourceKey: string): DrawingLayout => ({
    kind: 'drawing', id, source: source([0, order]), flowDomainId: 'body', flowBounds: frame, inkBounds: frame,
    advancePt: 0, ordinaryFlow: false, commands: [{ kind: 'resource', resourceKey, resourceKind, rect: frame }],
    anchorLayer: {
      occurrenceId: `anchor:${id}`, behindDoc: false, relativeHeight: order + 1, sourceOrder: order,
      horizontalOwnership: 'host', verticalOwnership: 'host',
    },
  });
  // Two anchored drawings on one frame (the chart covers the picture) and a
  // turned inline picture.
  const root: ParagraphLayout = {
    kind: 'paragraph', id: 'paragraph', source: source([0]), flowDomainId: 'body', flowBounds: frame,
    inkBounds: frame, advancePt: 60, ordinaryFlow: true, spacing: { beforePt: 0, afterPt: 0 },
    contextualSpacing: false, borders: [], resources: [], textBoxes: [], events: [], exclusions: [],
    drawings: [drawing('picture', 0, 'image', 'image:1'), drawing('chart', 1, 'chart', 'chart:1')],
    lines: [{
      range: { start: 0, end: 1 }, bounds: frame, baselinePt: 80, advancePt: 60,
      placements: [{
        kind: 'resource', range: { start: 0, end: 1 }, sourceRunIndex: 2, resourceKey: 'image:1',
        resourceKind: 'image', bounds: frame, advancePt: 100, rotationDeg: 30,
      }],
    }],
  };
  const layout: DocumentLayout = {
    pages: [{
      pageIndex: 0,
      geometry: { xPt: 0, yPt: 0, widthPt: 600, heightPt: 800, contentTopPt: 0, contentBottomPt: 800 },
      flowDomains: [], section: {} as never, sectionOccurrenceId: 'section', parityBlank: false,
      bookmarkStarts: [], pageNumber: { displayNumber: 1, format: 'decimal', sectionOccurrenceId: 'section' },
      sectionRegions: [], columnSeparators: [], pageBorder: null,
      layers: buildPageLayers([{ layer: 'body', node: root }]), readingOrder: [root.id],
    }],
    diagnostics: [],
  };
  const registry = createPaintResourceRegistry([
    { kind: 'image', resourceKey: 'image:1', partPath: 'word/media/image1.png',
      mimeType: 'image/png', intrinsicSize: { widthPt: 100, heightPt: 60 } },
    { kind: 'chart', resourceKey: 'chart:1', intrinsicSize: { widthPt: 100, heightPt: 60 },
      model: { chartType: 'bar', title: 'Quarterly revenue', categories: ['Q1'],
        series: [{ name: 'Revenue', values: [10] }] } as never },
  ]);

  it('returns the same detached contexts in main-thread and worker modes', async () => {
    mocks.elementPage = { layout, registry };
    const main = Object.create(DocxDocument.prototype) as DocxDocument;
    Object.assign(main, { _mode: 'main', _document: null, _source: null, _meta: null });
    attachDocumentLayoutRuntime(main, 0);
    documentLayoutRuntimeOf(main).services = {} as never;
    const { document: worker, worker: loopback } = await loadWorker();
    // A reused render-options object: only the element-context fields post.
    const options = { maxTextCharacters: 4, currentDate: 5, showTrackedChanges: true,
      errorPlaceholder: () => ({}) } as never;

    const fromMain = await main.collectPageElements(0, options);
    const fromWorker = await worker.collectPageElements(0, options);
    const request = loopback.posted.find((post) => post.message.type === 'collectElements')!.message;
    expect(request.opts).toEqual({ maxTextCharacters: 4, currentDate: 5, showTrackedChanges: true });
    expect(() => structuredClone(request)).not.toThrow();
    expect(mocks.elementSelections).toEqual([
      { currentDate: 5, defaultCurrentDateMs: 0, showTrackedChanges: true },
      { currentDate: 5, defaultCurrentDateMs: 0, showTrackedChanges: true },
    ]);

    expect(fromMain.map(({ elementType }) => elementType)).toEqual(['image', 'image', 'chart']);
    expect(fromMain[2]).toMatchObject({ text: 'Char', truncated: true, maxTextCharacters: 4 });
    expect(structuredClone(fromWorker)).toEqual(fromMain);
    for (const context of fromMain) {
      expect(context.point).toEqual({
        xPt: context.bounds.xPt + context.bounds.widthPt / 2,
        yPt: context.bounds.yPt + context.bounds.heightPt / 2,
      });
    }
  });
});
