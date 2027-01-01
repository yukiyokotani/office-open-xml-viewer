import { beforeEach, describe, expect, it, vi } from 'vitest';
import type {
  ModelSourceModuleDescriptor,
  OpenedModelSourceModule,
  WasmParserHost,
} from '@silurus/ooxml-core';
import type { DocxDocumentModel } from './types.js';
import {
  createLocalDocumentPullTransport,
  DocumentPullWorker,
  MaterializedDocumentCursorArchive,
} from './document-pull-worker.js';
import { materializeDocumentPullOwnedModelsSession } from './document-pull-client.js';
import {
  WorkerDocumentSourceOwner,
  type DocxModelSourceArchive,
  type OoxmlWorkerDocumentArchive,
} from './internal/worker-document-source.js';

type Opened = OpenedModelSourceModule<DocxModelSourceArchive>;

const workerMocks = vi.hoisted(() => ({
  opens: [] as Array<(...args: unknown[]) => Promise<unknown>>,
  parserInit: vi.fn(),
  presence: vi.fn(async (): Promise<{ installed: Set<string>; checked: Set<string> }> => (
    { installed: new Set(), checked: new Set() }
  )),
  sentinels: vi.fn((): FontFace[] => []),
  releaseFaces: vi.fn(),
  paginate: vi.fn(async () => undefined),
  verticalFallback: vi.fn(() => false),
  carriesLanguage: vi.fn(() => false),
  // One model walk: both facts come from the same call.
  capabilities: vi.fn((_document?: unknown, _options?: unknown): { requiresDomVerticalGlyphLayout: boolean; carriesRunLanguage: boolean } => ({
    requiresDomVerticalGlyphLayout: workerMocks.verticalFallback(),
    carriesRunLanguage: workerMocks.carriesLanguage(),
  })),
  adaptedCapabilities: [] as unknown[],
  adapt: <F extends (...args: never[]) => unknown>(original: F) => ((...args: Parameters<F>) => {
    workerMocks.adaptedCapabilities.push(args[2]);
    return original(...args);
  }) as F,
  oracleAvailable: vi.fn(() => true),
  createServices: vi.fn((..._args: unknown[]) => ({})),
}));
vi.mock('@silurus/ooxml-core', async importOriginal => ({
  ...await importOriginal<typeof import('@silurus/ooxml-core')>(),
  probeFontFamilyPresence: workerMocks.presence,
  releaseFontFaces: workerMocks.releaseFaces,
  // A realm with a FontFaceSet registers the route sentinels per request.
  activeFontSet: () => ({}) as FontFaceSet,
  loadNativeRouteSentinels: async () => workerMocks.sentinels(),
  createNamedFamilyOracle: () => ({
    get available() { return workerMocks.oracleAvailable(); },
    sentinelsApply: true,
    draws: () => false,
    drawsCluster: () => false,
  }),
}));
vi.mock('@silurus/ooxml-core/internal/model-source', async importOriginal => ({
  ...await importOriginal<typeof import('@silurus/ooxml-core/internal/model-source')>(),
  openModelSourceModule: (...args: unknown[]) => workerMocks.opens.at(-1)!(...args),
}));
vi.mock('./wasm/docx_parser.js', () => ({
  default: workerMocks.parserInit, reinit: vi.fn(), DocxArchive: class {},
}));
vi.mock('./font-plan.js', async importOriginal => ({
  ...await importOriginal<typeof import('./font-plan.js')>(),
  docxFontPresenceFamilies: () => [],
}));
vi.mock('./embedded-fonts.js', () => ({
  loadEmbeddedFonts: async () => ({ faces: [], metrics: {}, routes: [] }),
}));
vi.mock('./renderer.js', () => ({ prepareMathRuns: vi.fn(), renderLayoutSourceToCanvas: vi.fn() }));
vi.mock('./vertical-render-capability.js', () => ({
  documentRenderCapabilities: workerMocks.capabilities,
}));
vi.mock('./layout-source-model-adapter.js', async importOriginal => {
  const original = await importOriginal<typeof import('./layout-source-model-adapter.js')>();
  return { ...original, layoutSourceModelAdapterFromOwnedModel: workerMocks.adapt(original.layoutSourceModelAdapterFromOwnedModel) };
});
vi.mock('./layout-runtime.js', () => ({
  createLayoutServices: (...args: unknown[]) => workerMocks.createServices(...args), nativeRouteLineRequests: () => [],
}));
vi.mock('./render-worker-layout.js', () => ({
  retainRenderWorkerDocumentLayout: () => ({
    defaultCurrentDateMs: 0, layoutServices: {},
    layoutVariants: { layoutFor: () => ({ pages: [] }) },
  }),
}));
vi.mock('./render-worker-progressive.js', () => ({
  paginateRenderWorkerDocumentProgressively: workerMocks.paginate,
}));
vi.mock('./render-worker-metadata.js', () => ({
  projectRenderWorkerLayoutMeta: () => ({ pageCount: 0, pageSizes: [], bookmarkPages: [] }),
  renderWorkerLayoutMeta: () => ({ pageCount: 0, pageSizes: [], bookmarkPages: [] }),
}));

const descriptor: ModelSourceModuleDescriptor = {
  protocol: 'ooxml-model-source-module/v2',
  target: 'docx',
  moduleUrl: 'https://example.test/source.mjs',
  config: {},
};

type Dispatch = (event: MessageEvent) => Promise<void>;

async function loadWorker(): Promise<{ dispatch: Dispatch; posts: ReturnType<typeof vi.fn> }> {
  vi.resetModules();
  const posts = vi.fn();
  Object.assign(globalThis, { self: { postMessage: posts, onmessage: null } });
  await import('./render-worker.js');
  const dispatch = (globalThis.self as unknown as { onmessage: Dispatch }).onmessage;
  return { dispatch, posts };
}

function posted(posts: ReturnType<typeof vi.fn>, type: string, id: number): Record<string, unknown>[] {
  return posts.mock.calls
    .map(([message]) => message as Record<string, unknown>)
    .filter((message) => message.type === type && (message.id ?? message.forId) === id);
}

beforeEach(() => {
  workerMocks.opens.length = 0;
  workerMocks.parserInit.mockClear();
  workerMocks.presence.mockReset();
  workerMocks.presence.mockResolvedValue({ installed: new Set(), checked: new Set() });
  workerMocks.sentinels.mockReset();
  workerMocks.sentinels.mockReturnValue([]);
  workerMocks.releaseFaces.mockClear();
  workerMocks.paginate.mockReset();
  workerMocks.paginate.mockResolvedValue(undefined);
  workerMocks.verticalFallback.mockReset();
  workerMocks.verticalFallback.mockReturnValue(false);
  workerMocks.carriesLanguage.mockReset();
  workerMocks.carriesLanguage.mockReturnValue(false);
  workerMocks.capabilities.mockClear();
  workerMocks.adaptedCapabilities.length = 0;
  workerMocks.oracleAvailable.mockReset();
  workerMocks.oracleAvailable.mockReturnValue(true);
  workerMocks.createServices.mockClear();
});

describe('DOCX render worker with a model source', () => {

  it('drains a model-source archive through the real pull consumer and keeps images readable', async () => {
    const source = modelSource({
      headers: { default: { body: [{ type: 'paragraph', runs: [] }] }, first: null, even: null },
    });
    const host = {
      archive: null, run: vi.fn(), disposeArchive: vi.fn(), ensureReady: vi.fn(), setWasmInput: vi.fn(),
    } as unknown as WasmParserHost<OoxmlWorkerDocumentArchive>;
    const owner = new WorkerDocumentSourceOwner(host, async () => source.opened);
    await owner.openModelSource(new Uint8Array([1, 2, 3]), descriptor);
    const pull = new DocumentPullWorker(() => owner.cursor(), operation => owner.execute(operation));
    const identity = { sessionId: 1, operationId: 1, generation: 1 };
    pull.open(identity);
    const pulled = await materializeDocumentPullOwnedModelsSession(
      createLocalDocumentPullTransport(pull), identity,
    );
    await pull.reset();

    expect(pulled.document.body.map(element => element.type)).toEqual(['pageBreak']);
    expect(pulled.document.headers.default?.body).toHaveLength(1);
    expect(owner.execute(archive => archive.extract_image('media/1'))).toEqual(new Uint8Array([1, 2, 3]));
    expect(host.ensureReady).not.toHaveBeenCalled();
    expect(host.run).not.toHaveBeenCalled();
    expect(source.close).not.toHaveBeenCalled();
  });

  it('parses without the OOXML runtime, applies the source view default and degrades missing capabilities', async () => {
    const { dispatch, posts } = await loadWorker();
    const source = modelSource({}, { showTrackedChanges: true });
    const open = vi.fn(async () => source.opened);
    workerMocks.opens.push(open);
    const transfer = [new ArrayBuffer(2)];

    // No `init` message: a model-source parse must not need the OOXML WASM input.
    await dispatch({ data: { ...parseRequest(11), sourceTransfer: transfer } } as MessageEvent);
    expect(open).toHaveBeenCalledExactlyOnceWith(
      descriptor, new Uint8Array(1), expect.any(Function), undefined, transfer,
      // The parse request's resource policy reaches the source module.
      { resourcePolicy: parseRequest(11).resourcePolicy },
    );
    expect(posted(posts, 'parsedMeta', 11)).toEqual([
      expect.objectContaining({ usage: undefined, showTrackedChanges: true }),
    ]);
    expect(workerMocks.parserInit).not.toHaveBeenCalled();

    await dispatch({ data: { type: 'extractImage', id: 12, path: 'media/1' } } as MessageEvent);
    expect(posts).toHaveBeenCalledWith(
      expect.objectContaining({ type: 'imageExtracted', id: 12 }), expect.any(Array),
    );
    await dispatch({ data: { type: 'resourceUsage', id: 13 } } as MessageEvent);
    expect(posted(posts, 'resourceUsage', 13)).toEqual([expect.objectContaining({ usage: undefined })]);
    await dispatch({ data: { type: 'toMarkdown', id: 14 } } as MessageEvent);
    expect(posted(posts, 'error', 14)).toEqual([expect.objectContaining({
      message: 'Markdown conversion is unsupported for this source',
    })]);
    expect(source.close).not.toHaveBeenCalled();
  });

  it('lets an explicit caller view beat the source view default in both published views', async () => {
    const { dispatch, posts } = await loadWorker();
    workerMocks.opens.push(async () => modelSource({}, { showTrackedChanges: true }).opened);
    workerMocks.paginate.mockImplementationOnce(async (...args: unknown[]) => {
      const sink = args[2] as { publish(publication: unknown): void };
      sink.publish({ pageCount: 1 });
    });
    await dispatch({
      data: { ...parseRequest(15), showTrackedChanges: false, progressiveLayout: true },
    } as MessageEvent);
    expect(posted(posts, 'layoutPartial', 15)).toEqual([
      expect.objectContaining({ showTrackedChanges: false }),
    ]);
    expect(posted(posts, 'parsedMeta', 15)).toEqual([
      expect.objectContaining({ showTrackedChanges: false }),
    ]);
  });

  it('forwards validated source view defaults with the main-thread vertical fallback', async () => {
    const { dispatch, posts } = await loadWorker();
    workerMocks.verticalFallback.mockReturnValue(true);
    workerMocks.opens.push(async () => modelSource({}, { showTrackedChanges: true }).opened);
    await dispatch({ data: parseRequest(16) } as MessageEvent);
    expect(posted(posts, 'mainThreadVerticalFallback', 16)).toEqual([
      expect.objectContaining({ viewDefaults: { showTrackedChanges: true } }),
    ]);
  });

  it.each([
    ['tagged, judging realm', true, true, 'lang', 'parsedMeta'],
    ['tagged, Canvas lang but sentinels not applied', true, false, 'lang', 'mainThreadVerticalFallback'],
    ['tagged, engine without Canvas lang (no realm applies tags)', true, false, 'no-lang', 'parsedMeta'],
    ['tagged, no measuring context', true, true, 'none', 'mainThreadVerticalFallback'],
    ['untagged, realm that cannot judge', false, false, 'lang', 'parsedMeta'],
  ] as const)('admits a run-language document to the worker only where it can judge it: %s', async (
    _label, tagged, available, offscreen, published,
  ) => {
    workerMocks.carriesLanguage.mockReturnValue(tagged);
    workerMocks.oracleAvailable.mockReturnValue(available);
    if (offscreen !== 'none') {
      const context = offscreen === 'lang' ? { lang: 'inherit' } : {};
      vi.stubGlobal('OffscreenCanvas', class { getContext() { return context; } });
    } else {
      vi.stubGlobal('OffscreenCanvas', undefined);
    }
    try {
      const { dispatch, posts } = await loadWorker();
      workerMocks.opens.push(async () => modelSource({}).opened);
      await dispatch({ data: parseRequest(30) } as MessageEvent);
      expect(posted(posts, published, 30)).toHaveLength(1);
      // One model walk serves admission and the layout source adapter.
      expect(workerMocks.capabilities).toHaveBeenCalledTimes(1);
      // Admission stops the walk at a vertical section, as before languages.
      expect(workerMocks.capabilities.mock.calls[0]?.[1]).toEqual({ stopOnVerticalLayout: true });
      if (published === 'parsedMeta') {
        expect(workerMocks.adaptedCapabilities).toEqual([
          { requiresDomVerticalGlyphLayout: false, carriesRunLanguage: tagged },
        ]);
      }
      // A tagged document laid out here uses the admission's context and
      // oracle in its text service (one capability, one fingerprint).
      if (tagged && published === 'parsedMeta') {
        const options = workerMocks.createServices.mock.calls.at(-1)?.[1] as Record<string, unknown>;
        expect(options.namedFamilyOracle).toBeDefined();
        expect(options.measureContext).toBeDefined();
      }
      // Untagged documents never consult the capability.
      if (!tagged) expect(workerMocks.oracleAvailable).not.toHaveBeenCalled();
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it.each([
    ['script class naming none', { type: 'text', text: 'a', langScriptClass: '', langEastAsia: 'ja-jp' }],
    ['automatic East Asian axis', { type: 'text', text: 'a', langEastAsia: 'ja-jp', langEastAsiaAutomatic: true }],
  ])('keeps a document whose only language facts shaping suppresses in the worker: %s', async (_label, run) => {
    const actual = await vi.importActual<typeof import('./vertical-render-capability.js')>('./vertical-render-capability.js');
    workerMocks.capabilities.mockImplementationOnce(
      actual.documentRenderCapabilities as unknown as (...args: unknown[]) => never,
    );
    workerMocks.oracleAvailable.mockReturnValue(false);
    vi.stubGlobal('OffscreenCanvas', class { getContext() { return { lang: 'inherit' }; } });
    try {
      const { dispatch, posts } = await loadWorker();
      workerMocks.opens.push(async () => modelSource({ body: [{ type: 'paragraph', runs: [run] }] }).opened);
      await dispatch({ data: parseRequest(31) } as MessageEvent);
      expect(posted(posts, 'parsedMeta', 31)).toHaveLength(1);
      expect(posted(posts, 'mainThreadVerticalFallback', 31)).toHaveLength(0);
      expect(workerMocks.oracleAvailable).not.toHaveBeenCalled();
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it.each([
    ['rule control', (run: object) => ({ rule: { mark: 'short', control: { run } }, paragraph: { paragraph: {}, contentMark: { run: { text: '' } } } }), true],
    ['content paragraph mark', (run: object) => ({ paragraph: { paragraph: {}, contentMark: { run } } }), true],
    ['untagged rule control', (run: object) => ({ rule: { mark: 'short', control: { run } }, paragraph: { paragraph: {}, contentMark: { run: { text: '' } } } }), false],
    ['untagged content paragraph mark', (run: object) => ({ paragraph: { paragraph: {}, contentMark: { run } } }), false],
  ] as const)('judges a reserved separator wire carrier before admission: %s', async (label, story, tagged) => {
    const actual = await vi.importActual<typeof import('./vertical-render-capability.js')>('./vertical-render-capability.js');
    workerMocks.capabilities.mockImplementationOnce(
      actual.documentRenderCapabilities as unknown as (...args: unknown[]) => never,
    );
    workerMocks.oracleAvailable.mockReturnValue(false);
    vi.stubGlobal('OffscreenCanvas', class { getContext() { return { lang: 'inherit' }; } });
    try {
      const { dispatch, posts } = await loadWorker();
      // The wire run is untagged (no `type`): acquisition tags it later.
      const run = tagged ? { text: '', fontSize: 10, lang: 'sr-rs' } : { text: '', fontSize: 10 };
      const kind = { separator: story(run), continuationSeparator: story(run), continuationNotice: story(run) };
      const separators = { footnote: kind };
      workerMocks.opens.push(async () => modelSource({
        __noteLayoutSettings: { reservedSeparators: separators },
      } as never).opened);
      await dispatch({ data: parseRequest(32) } as MessageEvent);
      expect(posted(posts, tagged ? 'mainThreadVerticalFallback' : 'parsedMeta', 32), label).toHaveLength(1);
      expect(posted(posts, tagged ? 'parsedMeta' : 'mainThreadVerticalFallback', 32)).toHaveLength(0);
      if (tagged) expect(workerMocks.oracleAvailable).toHaveBeenCalled();
      else expect(workerMocks.oracleAvailable).not.toHaveBeenCalled();
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('does not let a deferred old parse publish or close the newer source', async () => {
    const { dispatch, posts } = await loadWorker();
    let release!: () => void;
    const staleFace = {} as FontFace;
    workerMocks.sentinels.mockReturnValueOnce([staleFace]);
    const oldPresence = new Promise<{ installed: Set<string>; checked: Set<string> }>(resolve => {
      release = () => resolve({ installed: new Set(), checked: new Set() });
    });
    let metricCall = 0;
    workerMocks.presence.mockImplementation(() => metricCall++ === 0
      ? oldPresence
      : Promise.resolve({ installed: new Set(), checked: new Set() }));
    const old = modelSource(); const current = modelSource();
    workerMocks.opens.push(vi.fn().mockResolvedValueOnce(old.opened).mockResolvedValueOnce(current.opened));
    const stale = dispatch({ data: parseRequest(20) } as MessageEvent);
    await vi.waitFor(() => expect(metricCall).toBe(1));
    await dispatch({ data: parseRequest(21) } as MessageEvent);
    release();
    await stale;

    expect(posted(posts, 'parsedMeta', 21)).toHaveLength(1);
    expect(posted(posts, 'parsedMeta', 20)).toHaveLength(0);
    expect(posted(posts, 'error', 20)).toHaveLength(1);
    expect(old.close).toHaveBeenCalledOnce();
    expect(current.close).not.toHaveBeenCalled();
    expect(workerMocks.releaseFaces).toHaveBeenCalledWith([staleFace]);
  });

  it.each(['recycle', 'layout failure'])('releases both registrations of a shared sentinel on %s', async (ending) => {
    const { dispatch, posts } = await loadWorker();
    const face = {} as FontFace;
    workerMocks.sentinels.mockReturnValue([face]);
    const served = vi.spyOn(await import('./served-face-lines.js'), 'prepareServedFaceLines')
      .mockResolvedValueOnce({ faces: [face], faceLines: new Map(), familyLines: new Map() });
    try {
      if (ending === 'layout failure') workerMocks.createServices.mockImplementationOnce(() => { throw new Error('layout failed'); });
      workerMocks.opens.push(async () => modelSource().opened);
      await dispatch({ data: parseRequest(30) } as MessageEvent);
      expect(posted(posts, ending === 'recycle' ? 'parsedMeta' : 'error', 30)).toHaveLength(1);
      await dispatch({ data: { protocol: 'ooxml-worker-recycle', kind: 'recycle', recycleId: 1 } } as MessageEvent);
      const releases = workerMocks.releaseFaces.mock.calls.filter(([faces]) => faces.includes(face));
      expect(releases).toHaveLength(2);
    } finally {
      served.mockRestore();
    }
  });

  it('releases request fonts and closes the source when pagination fails', async () => {
    const { dispatch, posts } = await loadWorker();
    const face = {} as FontFace;
    workerMocks.sentinels.mockReturnValue([face]);
    workerMocks.paginate.mockRejectedValueOnce(new Error('pagination failed'));
    const source = modelSource();
    workerMocks.opens.push(async () => source.opened);
    await dispatch({ data: { ...parseRequest(30), progressiveLayout: true } } as MessageEvent);

    expect(posted(posts, 'error', 30)).toEqual([
      expect.objectContaining({ message: 'pagination failed' }),
    ]);
    expect(workerMocks.releaseFaces).toHaveBeenCalledWith([face]);
    expect(source.close).toHaveBeenCalledOnce();
  });
});

function modelSource(
  overrides: Partial<Record<keyof DocxDocumentModel, unknown>> = {},
  viewDefaults: Readonly<Record<string, boolean>> = {},
): { close: ReturnType<typeof vi.fn>; opened: Opened } {
  const model = {
    section: {}, body: [{ type: 'pageBreak' }],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    ...overrides,
  } as unknown as DocxDocumentModel;
  const archive = Object.assign(new MaterializedDocumentCursorArchive(model), {
    assert_healthy: vi.fn(),
    extract_image: vi.fn(() => new Uint8Array([1, 2, 3])),
  }) as unknown as DocxModelSourceArchive;
  const close = vi.fn();
  return { close, opened: { archive, viewDefaults, close } };
}

function parseRequest(id: number) {
  return {
    type: 'parse' as const, id, data: new ArrayBuffer(1), source: descriptor,
    sourceOwnerUrl: './internal/worker-document-source.js',
    resourcePolicy: {}, defaultCurrentDateMs: 0,
  };
}
