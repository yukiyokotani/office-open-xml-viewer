import { describe, it, expect, vi, afterEach } from 'vitest';

/** Which authored families the fake host has installed: the family presence
 * probe (core family-presence.ts) measures Canvas font boxes, which this
 * environment has none of, so installed-family exclusion asks this instead. */
const presence = vi.hoisted(() => ({ installed: (_family: string): boolean => true }));
vi.mock('@silurus/ooxml-core/internal/font-sources', async (load) => {
  const actual = await load<typeof import('@silurus/ooxml-core/internal/font-sources')>();
  class FakeHostExclusion extends actual.InstalledFamilyExclusion {
    constructor() {
      super(async (families) => {
        const keys = families.map((family) => family.trim().toLowerCase());
        return {
          installed: new Set(families.filter((family) => presence.installed(family))
            .map((family) => family.trim().toLowerCase())),
          checked: new Set(keys),
        };
      });
    }
  }
  return { ...actual, InstalledFamilyExclusion: FakeHostExclusion };
});
import { BoundedRawPartCache } from '@silurus/ooxml-core/internal/bounded-raw-part-cache';
import {
  WorkerBridge,
  getCachedBitmapByPath,
  getCachedDuotoneBitmapByPath,
  type WorkerLike,
  type OffscreenFactory,
} from '@silurus/ooxml-core';
import { fontFiles, OFFICE_FONT_SUBSTITUTIONS } from '@silurus/ooxml-core/internal/font-sources';
import type { ParsedWorkbook } from './types.js';
import { XlsxWorkbook, acquireXlsxWorksheetPreview, retainXlsxViewerFonts } from './workbook.js';

/**
 * `XlsxWorkbook.destroy()` tears the parser worker down via
 * `WorkerBridge.terminate()`. That must reject any request still in flight so a
 * `load()` / image extraction awaiting the worker cannot hang after the
 * workbook is disposed. Pinned with a real {@link WorkerBridge} over an
 * in-memory worker (the constructor opens a real Worker, so we build
 * off-prototype and inject the collaborators destroy() touches — the pattern
 * from `workbook.image.test.ts`).
 */

class SilentWorker implements WorkerLike {
  static instances: SilentWorker[] = [];
  constructor() {
    SilentWorker.instances.push(this);
  }
  postMessage(_message: unknown): void {}
  addEventListener(): void {}
  removeEventListener(): void {}
  terminated = false;
  terminate(): void {
    this.terminated = true;
  }
}

/** Flush pending microtasks so a drop's close-through-promise has run. */
const flush = () => new Promise((r) => setTimeout(r, 0));

interface DestroyProbe {
  destroy(): void;
}

// ── Fake FontFaceSet so destroy()'s font-source release is observable ───────
const G = globalThis as Record<string, unknown>;
const ORIG_FONTS = {
  document: G.document,
  self: G.self,
  fetch: G.fetch,
  FontFace: G.FontFace,
  Worker: G.Worker,
  location: G.location,
};
afterEach(() => {
  G.document = ORIG_FONTS.document;
  G.self = ORIG_FONTS.self;
  G.fetch = ORIG_FONTS.fetch;
  G.FontFace = ORIG_FONTS.FontFace;
  G.Worker = ORIG_FONTS.Worker;
  G.location = ORIG_FONTS.location;
  SilentWorker.instances = [];
  vi.restoreAllMocks();
});

interface FakeFace { family: string }
/** Faces load when `gate` resolves. With `missingLocal`, the host has no such
 * authored face (a predicate receives `local("Family")`), so a font source is
 * consulted. */
function installFontFaceSet(gate: Promise<void> = Promise.resolve(), missingLocal: boolean | ((source: string) => boolean) = false): { added: FakeFace[] } {
  const added: FakeFace[] = [];
  presence.installed = (family) => !(typeof missingLocal === 'function'
    ? missingLocal(`local("${family}")`) : missingLocal);
  class FakeFontFace {
    status: FontFaceLoadStatus = 'unloaded';
    weight = '400';
    style = 'normal';
    constructor(public family: string, public source: string, public descriptors?: object) {}
    async load(): Promise<FakeFontFace> {
      if (typeof this.source === 'string' && this.source.startsWith('local(')
        && (typeof missingLocal === 'function' ? missingLocal(this.source) : missingLocal)) {
        this.status = 'error';
        throw new Error('not installed');
      }
      await gate;
      this.status = 'loaded';
      return this;
    }
  }
  const set = {
    add: (f: FakeFace) => { added.push(f); },
    delete: (f: FakeFace) => { const i = added.indexOf(f); if (i >= 0) added.splice(i, 1); return i >= 0; },
    has: (f: FakeFace) => added.includes(f),
    [Symbol.iterator]() { return added[Symbol.iterator](); },
    ready: Promise.resolve(),
  };
  G.FontFace = FakeFontFace;
  G.document = { fonts: set };
  // Only the face file the library fetches itself is answered.
  G.fetch = vi.fn(async (url: string) => {
    if (!/\.woff2$/.test(url)) throw new Error('no network');
    return { ok: true, status: 200, url, arrayBuffer: async () => new Uint8Array(16).buffer };
  });
  delete G.self;
  return { added };
}
/** The faces other than the route sentinels every retained set registers for
 * the symbol-font oracle (core route-sentinels.ts); a set's release removes
 * those too, which the empty-set assertions check on `added` itself. */
function authoredFaces(added: readonly FakeFace[]): FakeFace[] {
  return added.filter((face) => !face.family.startsWith('__ooxml_route_sentinel_'));
}
/** An application font source serving Carlito for Calibri / Cambria. */
const FONTS = [fontFiles({
  faces: [{ family: 'Carlito', url: 'https://fonts.example/carlito.woff2' }],
  substitutions: OFFICE_FONT_SUBSTITUTIONS,
})];
const FONT_WORKBOOK = {
  styles: { fonts: [{ name: 'Calibri', bold: false, italic: false }], cellXfs: [], numFmts: [], dxfs: [] },
  sharedStrings: [],
} as unknown as ParsedWorkbook;
type FontSourceInternals = {
  prepareFontSources(workbook: ParsedWorkbook, fonts: typeof FONTS): Promise<void>;
};

describe('XlsxWorkbook.destroy() — rejects in-flight worker requests', () => {
  function makeWorkbook() {
    const worker = new SilentWorker();
    const bridge = new WorkerBridge<{ id?: number }>(worker, {
      correlate: (r) => r.id,
    });
    const instance = Object.create(XlsxWorkbook.prototype) as Record<string, unknown>;
    instance.bridge = bridge;
    // Fields destroy() clears after terminate(); undefined would throw.
    instance.sheetCache = new Map();
    instance.sheetCacheUsage = new Map();
    instance.sheetLeases = new Map();
    instance.evictingSheets = new Map();
    instance.sheetLoads = new Map();
    instance.rawParts = new BoundedRawPartCache({ maxEntries: 4, maxBytes: 1024 });
    instance.fontDeltas = [];
    instance.shapeLineFamilies = [];
    instance.retainedFontSets = new Map();
    instance.fontsDestroyed = false;
    instance._fetchImage = () => Promise.resolve(new Blob());
    return { wb: instance as unknown as DestroyProbe, bridge, worker };
  }

  it('rejects a pending request when destroy() terminates the worker', async () => {
    const { wb, bridge, worker } = makeWorkbook();
    const inFlight = bridge.request((id) => ({ id }));
    wb.destroy();
    expect(worker.terminated).toBe(true);
    await expect(inFlight).rejects.toThrow(/terminated/i);
  });

  it('observes the sheet completion when destroyed before a preview is ready', async () => {
    const { wb, worker } = makeWorkbook();
    const workbook = wb as XlsxWorkbook;
    Object.assign(workbook, {
      parsedWorkbook: { workbook: { sheets: [{ name: 'Sheet1' }] }, sharedStrings: [], styles: {} },
    });
    let opened!: () => void;
    const opening = new Promise<void>((resolve) => { opened = resolve; });
    vi.spyOn(worker, 'postMessage').mockImplementation((message) => {
      if ((message as { type?: string }).type === 'openSheetSession') opened();
    });
    const unhandled: unknown[] = [];
    const onUnhandled = (reason: unknown) => { unhandled.push(reason); };
    process.on('unhandledRejection', onUnhandled);
    try {
      const preview = acquireXlsxWorksheetPreview(workbook, 0);
      // Keep the real WorkerBridge request pending until teardown rejects it.
      await opening;
      workbook.destroy();
      await expect(preview).rejects.toThrow('XLSX workbook has been destroyed');
      await flush();
      expect(worker.terminated).toBe(true);
      expect(unhandled).toEqual([]);
    } finally {
      process.off('unhandledRejection', onUnhandled);
      workbook.destroy();
    }
  });

  it('is safe to call destroy() twice', () => {
    const { wb } = makeWorkbook();
    wb.destroy();
    expect(() => wb.destroy()).not.toThrow();
  });

  it('terminates the owned worker when a partially initialized load rejects', async () => {
    G.Worker = SilentWorker;
    G.location = { href: 'http://localhost/' };
    const failure = new Error('injected load failure');
    vi.spyOn(
      XlsxWorkbook.prototype as unknown as {
        _load(buffer: ArrayBuffer, opts: object): Promise<void>;
      },
      '_load',
    ).mockRejectedValueOnce(failure);

    await expect(XlsxWorkbook.load(new ArrayBuffer(0))).rejects.toBe(failure);
    expect(SilentWorker.instances).toHaveLength(1);
    expect(SilentWorker.instances[0].terminated).toBe(true);
  });

  it('preserves the load error and terminates directly when destroy throws', async () => {
    G.Worker = SilentWorker;
    G.location = { href: 'http://localhost/' };
    const failure = new Error('injected load failure');
    vi.spyOn(
      XlsxWorkbook.prototype as unknown as {
        _load(buffer: ArrayBuffer, opts: object): Promise<void>;
      },
      '_load',
    ).mockRejectedValueOnce(failure);
    vi.spyOn(XlsxWorkbook.prototype, 'destroy').mockImplementationOnce(() => {
      throw new Error('cleanup failure');
    });

    await expect(XlsxWorkbook.load(new ArrayBuffer(0))).rejects.toBe(failure);
    expect(SilentWorker.instances).toHaveLength(1);
    expect(SilentWorker.instances[0].terminated).toBe(true);
  });

  it('starts no worker when the WASM URL cannot be resolved', async () => {
    G.Worker = SilentWorker;
    G.location = { href: 'not a valid base URL' };

    await expect(
      XlsxWorkbook.load(new ArrayBuffer(0), { wasmUrl: 'relative.wasm' }),
    ).rejects.toThrow();
    // The WASM URL names the worker's recycling pool (core
    // recycling-pool.ts), so an unresolvable one fails before any worker
    // starts: nothing is left to terminate.
    expect(SilentWorker.instances).toHaveLength(0);
  });

  it('rejects invalid resource options before fetch or worker creation', async () => {
    G.Worker = SilentWorker;
    G.location = { href: 'http://localhost/' };
    const fetch = vi.fn();
    G.fetch = fetch;

    await expect(
      XlsxWorkbook.load('/workbook.xlsx', {
        resourceLimits: { maxTotalInflatedBytes: Number.POSITIVE_INFINITY },
      }),
    ).rejects.toThrow(/resourceLimits\.maxTotalInflatedBytes/);
    expect(fetch).not.toHaveBeenCalled();
    expect(SilentWorker.instances).toHaveLength(0);
  });

  // Wiring guard: destroy() must actually release the font-source faces
  // retained in the workbook's per-document FontFaceSet registry.
  it('destroy() releases the workbook’s font-source faces from the FontFaceSet', async () => {
    const { added } = installFontFaceSet(Promise.resolve(), true);
    const { wb } = makeWorkbook();
    const workbook = wb as unknown as XlsxWorkbook;
    await (workbook as unknown as FontSourceInternals).prepareFontSources(FONT_WORKBOOK, FONTS);
    await workbook[retainXlsxViewerFonts](G.document as Document);
    expect(authoredFaces(added)).toHaveLength(1);
    wb.destroy();
    expect(added).toHaveLength(0);
    expect((wb as unknown as { retainedFontSets: Map<unknown, unknown> }).retainedFontSets.size).toBe(0);
  });

  it('an in-flight destroy releases once and preserves another workbook\'s faces', async () => {
    let open!: () => void;
    const { added } = installFontFaceSet(new Promise<void>((resolve) => { open = resolve; }), true);
    const first = makeWorkbook().wb as unknown as XlsxWorkbook;
    const second = makeWorkbook().wb as unknown as XlsxWorkbook;
    await (first as unknown as FontSourceInternals).prepareFontSources(FONT_WORKBOOK, FONTS);
    await (second as unknown as FontSourceInternals).prepareFontSources(FONT_WORKBOOK, FONTS);
    const targetDocument = G.document as Document;

    const firstRetain = first[retainXlsxViewerFonts](targetDocument);
    const secondRetain = second[retainXlsxViewerFonts](targetDocument);
    // Destroy while the faces are still loading. Each workbook registers its
    // own face (under its private family); the destroyed one's goes.
    await vi.waitFor(() => expect(authoredFaces(added)).toHaveLength(2));
    first.destroy();
    open();
    const [releaseFirst] = await Promise.all([firstRetain, secondRetain]);
    releaseFirst(); // stale viewer completion after workbook teardown: no-op

    expect(authoredFaces(added)).toHaveLength(1);
    second.destroy();
    expect(added).toHaveLength(0);
  });

  it('releases every face of a load whose font-source demand breaches a ceiling', async () => {
    // Local Calibri is installed; 257 other authored families are not, which
    // breaches the 256-family font-source ceiling: the families beyond it
    // fail with a warning, and the load itself resolves.
    const { added } = installFontFaceSet(Promise.resolve(), (source) => !/calibri/i.test(source));
    const { wb } = makeWorkbook();
    const workbook = wb as unknown as XlsxWorkbook;
    const parsed = {
      ...FONT_WORKBOOK,
      styles: { ...FONT_WORKBOOK.styles, fonts: [
        { name: 'Calibri', bold: false, italic: false },
        ...Array.from({ length: 257 }, (_, index) => ({ name: `Absent ${index}`, bold: false, italic: false })),
      ] },
    } as unknown as ParsedWorkbook;
    const internals = workbook as unknown as FontSourceInternals & {
      retainFontsInSet(set: FontFaceSet): Promise<() => void>;
    };
    await internals.prepareFontSources(parsed, FONTS);
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    const release = await internals.retainFontsInSet((G.document as Document).fonts);
    expect(String(warn.mock.calls.at(-1)?.[0])).toContain('families over the limit: 1 [Absent 256] (Font source limit exceeded (families)');
    release();
    wb.destroy();
    expect(added).toHaveLength(0);
  });

  it('probes a sheet-only shape face without retaining a face for it', async () => {
    const { added } = installFontFaceSet();
    const { wb } = makeWorkbook();
    const workbook = wb as unknown as XlsxWorkbook;
    const targetDocument = G.document as Document;
    const internals = workbook as unknown as {
      shapeLineFamilies: string[];
      retainFontsInSet(set: FontFaceSet): Promise<() => void>;
      retainWorksheetShapeFonts(worksheet: object): Promise<void>;
    };
    // load() owns the document registry before any worksheet has a shape;
    // the viewer holds a separate reference to that same registry.
    await internals.retainFontsInSet(targetDocument.fonts);
    const releaseViewer = await workbook[retainXlsxViewerFonts](targetDocument);
    await internals.retainWorksheetShapeFonts({
      rows: [],
      shapeGroups: [{ shapes: [{ text: {
        anchor: 't', wrap: 'square', autoFit: 'none',
        paragraphs: [{ runs: [{ type: 'text', text: 'Heading',
          fontFace: 'Meiryo UI', fontFaceEa: 'Meiryo UI', bold: true, size: 25 }] }],
      } }] }],
    });
    // Presence is a probe, not a load: no face of the family is registered.
    expect(internals.shapeLineFamilies).toEqual(['Meiryo UI']);
    expect(authoredFaces(added)).toHaveLength(0);
    releaseViewer();
    wb.destroy();
    expect(added).toHaveLength(0);
    expect((internals as unknown as { retainedFontSets: Map<unknown, unknown> }).retainedFontSets.size).toBe(0);
  });

  it('registers nothing for a popup that closes during a shape-face probe', async () => {
    const { added } = installFontFaceSet();
    const { wb } = makeWorkbook();
    const set = (G.document as { fonts: FontFaceSet }).fonts;
    const loaded = { faces: [], installed: new Set<string>(), checked: new Set<string>() };
    let resolveInitial!: (value: typeof loaded) => void;
    const loading = new Promise<typeof loaded>((resolve) => { resolveInitial = resolve; });
    const retained = { refs: 1, loaded: null, loading, session: null, fontQueue: Promise.resolve() };
    const internals = wb as unknown as {
      retainedFontSets: Map<FontFaceSet, typeof retained>;
      retainWorksheetShapeFonts(worksheet: object): Promise<void>;
    };
    internals.retainedFontSets.set(set, retained);
    const load = internals.retainWorksheetShapeFonts({
      rows: [],
      shapeGroups: [{ shapes: [{ text: { paragraphs: [{ runs: [
        { type: 'text', text: 'x', fontFace: 'Calibri', bold: true, italic: false, size: 11 },
      ] }] } }] }],
    });
    // The popup closes while the initial font promise still holds the load.
    retained.refs = 0;
    internals.retainedFontSets.delete(set);
    resolveInitial(loaded);
    await load;
    expect(added).toHaveLength(0);
  });
});

/**
 * After #781 the decoded bitmaps are owned by the shared, per-`_fetchImage` core
 * decoded owner (base raster plus `<a:duotone>` derivatives), not by a
 * workbook-lifetime lookup map. Viewport lookup is frame-local. `destroy()` must
 * drop that shared owner so GPU-backed objects are released promptly. This is
 * the same teardown discipline #779 fixed, expressed through the shared cache
 * the way docx/pptx do.
 */
describe('XlsxWorkbook.destroy() — drops the shared image caches (GPU-leak guard)', () => {
  afterEach(() => vi.unstubAllGlobals());

  function makeWorkbook(fetchImage: (path: string, mime: string) => Promise<Blob>) {
    const worker = new SilentWorker();
    const bridge = new WorkerBridge<{ id?: number }>(worker, { correlate: (r) => r.id });
    const instance = Object.create(XlsxWorkbook.prototype) as Record<string, unknown>;
    instance.bridge = bridge;
    instance.sheetCache = new Map();
    instance.sheetCacheUsage = new Map();
    instance.sheetLeases = new Map();
    instance.evictingSheets = new Map();
    instance.sheetLoads = new Map();
    instance.rawParts = new BoundedRawPartCache({ maxEntries: 4, maxBytes: 1024 });
    instance.fontDeltas = [];
    instance.retainedFontSets = new Map();
    instance.fontsDestroyed = false;
    instance._fetchImage = fetchImage;
    return instance as unknown as DestroyProbe;
  }

  /** An offscreen surface for the duotone pixel pass in node (no OffscreenCanvas). */
  function recordingFactory(): OffscreenFactory {
    return ((w: number, h: number) => ({
      width: w,
      height: h,
      getContext: () => ({
        drawImage() {},
        getImageData(_x: number, _y: number, sw: number, sh: number) {
          const data = new Uint8ClampedArray(sw * sh * 4).fill(246);
          for (let i = 3; i < data.length; i += 4) data[i] = 255;
          return { data, width: sw, height: sh } as unknown as ImageData;
        },
        putImageData() {},
      }),
    })) as unknown as OffscreenFactory;
  }

  it('closes a base ImageBitmap decoded into the shared owner', async () => {
    const close = vi.fn();
    vi.stubGlobal(
      'createImageBitmap',
      vi.fn(async () => ({ width: 1, height: 1, close }) as unknown as ImageBitmap),
    );
    const fetchImage = vi.fn(async (path: string, mime: string) =>
      new Blob([new TextEncoder().encode(path)], { type: mime }),
    );
    const wb = makeWorkbook(fetchImage);
    // Warm the shared cache the same way prefetchImages does — keyed by _fetchImage.
    await getCachedBitmapByPath('xl/media/image1.png', 'image/png', fetchImage);
    wb.destroy();
    await flush(); // the drop closes through the settled promise (a microtask)

    expect(close).toHaveBeenCalledTimes(1); // dropBitmapCacheByPath closed it
  });

  it('closes a duotone recolour decoded into the shared duotone cache', async () => {
    const baseClose = vi.fn();
    const duoClose = vi.fn();
    vi.stubGlobal(
      'createImageBitmap',
      vi.fn(async (src: unknown) =>
        (src instanceof Blob
          ? { width: 4, height: 4, close: baseClose }
          : { width: 4, height: 4, close: duoClose }) as unknown as ImageBitmap,
      ),
    );
    const fetchImage = vi.fn(async (path: string, mime: string) =>
      new Blob([new TextEncoder().encode(path)], { type: mime }),
    );
    const wb = makeWorkbook(fetchImage);
    await getCachedDuotoneBitmapByPath(
      'xl/media/image1.png',
      'image/png',
      { clr1: '000000', clr2: 'FFF3F4' },
      fetchImage,
      { offscreenFactory: recordingFactory() },
    );

    wb.destroy();
    await flush();

    // dropDuotoneBitmapCache closed the recolour; dropBitmapCacheByPath the base.
    expect(duoClose).toHaveBeenCalledTimes(1);
    expect(baseClose).toHaveBeenCalledTimes(1);
  });

  it('is safe to destroy() twice (dropping an already-dropped shared cache is a no-op)', async () => {
    const close = vi.fn();
    vi.stubGlobal(
      'createImageBitmap',
      vi.fn(async () => ({ width: 1, height: 1, close }) as unknown as ImageBitmap),
    );
    const fetchImage = vi.fn(async (path: string, mime: string) =>
      new Blob([new TextEncoder().encode(path)], { type: mime }),
    );
    const wb = makeWorkbook(fetchImage);
    await getCachedBitmapByPath('xl/media/image1.png', 'image/png', fetchImage);

    wb.destroy();
    expect(() => wb.destroy()).not.toThrow();
    await flush();
    // The shared cache was forgotten on the first destroy(), so the second pass
    // has nothing to close — close() runs exactly once total.
    expect(close).toHaveBeenCalledTimes(1);
  });
});
