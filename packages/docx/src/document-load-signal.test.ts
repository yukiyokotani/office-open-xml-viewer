import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { inspect } from 'node:util';
import { countedSignal } from '@silurus/ooxml-core/testing';
import type { OoxmlResourceUsageSnapshot, WorkerLike } from '@silurus/ooxml-core';
import { DocxDocument, docxViewerLoadSignal, type LoadOptions } from './document.js';
import { PaginationAbortError } from './layout/pagination-scheduler.js';
import { layoutSourceStore } from './layout-source-model-adapter.js';
import { installStubCanvas, syntheticDocxModel } from './testing/synthetic-document.js';
import { installDeterministicPaginationHost } from './testing/deterministic-pagination-host.js';

// #2674: `DocxDocument.load(source, { signal })` (LoadSignalOptions). The
// caller's signal drives the viewer's internal load control; every abort
// rejects with the shared AbortError, and the signal is observed only until
// load() settles.

const messages: unknown[] = [];
let onPost: ((message: unknown) => void) | null = null;
let terminated = 0;

class SilentWorker implements WorkerLike {
  postMessage(message: unknown): void {
    messages.push(message);
    onPost?.(message);
  }
  addEventListener(): void {}
  removeEventListener(): void {}
  terminate(): void { terminated++; }
}

const globals = globalThis as Record<string, unknown>;
const originals = { Worker: globals.Worker, location: globals.location };

const USAGE: OoxmlResourceUsageSnapshot = {
  archiveEntryCount: 1,
  declaredInflatedBytes: 0,
  largestInflatedEntryBytes: 0,
  distinctInflatedBytes: 0,
  operationInflatedBytes: 0,
};

beforeAll(() => {
  installStubCanvas();
});

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  globals.Worker = originals.Worker;
  globals.location = originals.location;
  messages.length = 0;
  onPost = null;
  terminated = 0;
});

function installWorker(): void {
  globals.Worker = SilentWorker;
  globals.location = { href: 'http://localhost/' };
}

/** Stub the WASM parse with a synthetic document of `paragraphs` body entries. */
function installMainModeParse(paragraphs: number): void {
  installWorker();
  vi.spyOn(
    DocxDocument.prototype as unknown as { _parse(): Promise<void> },
    '_parse',
  ).mockImplementation(async function (this: DocxDocument) {
    const doc = this as unknown as { _document: unknown; _source: unknown; _meta: unknown };
    const model = syntheticDocxModel('plain', { paragraphs, wordsPerParagraph: 120 });
    doc._document = model;
    doc._source = layoutSourceStore(model);
    doc._meta = null;
  });
  vi.spyOn(
    DocxDocument.prototype as unknown as { _resourceUsage(): Promise<OoxmlResourceUsageSnapshot> },
    '_resourceUsage',
  ).mockResolvedValue(USAGE);
}

/** A load whose progressive layout completes while load() is pending: the
 * synthetic main-mode parse, or a worker parse whose authoritative metadata
 * arrives before any partial. */
function installCompletingParse(mode: 'main' | 'worker'): void {
  if (mode === 'main') {
    installMainModeParse(3);
    return;
  }
  installWorker();
  // installStubCanvas (beforeAll) provides OffscreenCanvas for worker mode.
  const page = { widthPt: 595, heightPt: 842 };
  vi.spyOn(
    DocxDocument.prototype as unknown as { _parse(...args: unknown[]): Promise<void> },
    '_parse',
  ).mockImplementation(async function (this: DocxDocument, ...args: unknown[]) {
    const progressive = args[6] as { firstPublication: { promise: Promise<void> } };
    const doc = this as unknown as { _progressive: unknown; _onAuthoritativeMeta(meta: unknown): void };
    doc._progressive = progressive;
    queueMicrotask(() => doc._onAuthoritativeMeta({
      pageCount: 1, revisions: [], comments: [], footnotes: [], endnotes: [], pageSizes: [page],
      bookmarkPages: [], commentAnchorRanges: [], revisionAnchorRanges: [],
    }));
    await progressive.firstPublication.promise;
  });
  vi.spyOn(
    DocxDocument.prototype as unknown as { _resourceUsage(): Promise<OoxmlResourceUsageSnapshot> },
    '_resourceUsage',
  ).mockResolvedValue(USAGE);
}

function expectLoadAbort(error: unknown): void {
  expect(error).toBeInstanceOf(Error);
  expect((error as Error).name).toBe('AbortError');
  expect((error as Error).message).toBe('DOCX document load was aborted');
  expect(error).not.toBeInstanceOf(PaginationAbortError);
}

describe('DocxDocument.load signal', () => {
  it('rejects an already-aborted signal before fetching or starting a worker', async () => {
    installWorker();
    const fetch = vi.fn();
    vi.stubGlobal('fetch', fetch);
    const controller = new AbortController();
    controller.abort(new Error('caller reason'));
    const error = await DocxDocument.load('http://localhost/a.docx', { signal: controller.signal })
      .catch((e: unknown) => e);
    expectLoadAbort(error);
    expect(fetch).not.toHaveBeenCalled();
    expect(messages).toEqual([]);
  });

  it('aborts the fetch and reports the shared AbortError, not the fetch rejection', async () => {
    installWorker();
    let fetchSignal: AbortSignal | undefined;
    vi.stubGlobal('fetch', vi.fn((_url: string, init?: RequestInit) => {
      fetchSignal = init?.signal ?? undefined;
      return new Promise((_resolve, reject) => {
        const onAbort = () => {
          fetchSignal?.removeEventListener('abort', onAbort);
          reject(new DOMException('fetch aborted', 'AbortError'));
        };
        fetchSignal?.addEventListener('abort', onAbort);
      });
    }));
    const { controller, live } = countedSignal();
    const loading = DocxDocument.load('http://localhost/a.docx', { signal: controller.signal });
    await Promise.resolve();
    expect(fetchSignal).toBe(controller.signal);
    controller.abort();
    expectLoadAbort(await loading.catch((e: unknown) => e));
    expect(messages).toEqual([]);
    expect(live()).toBe(0);
  });

  it('aborts a model-source fetch with the same AbortError', async () => {
    installWorker();
    let fetchSignal: AbortSignal | undefined;
    vi.stubGlobal('fetch', vi.fn((_url: string, init?: RequestInit) => {
      fetchSignal = init?.signal ?? undefined;
      return new Promise((_resolve, reject) => {
        const onAbort = () => {
          fetchSignal?.removeEventListener('abort', onAbort);
          reject(new DOMException('fetch aborted', 'AbortError'));
        };
        fetchSignal?.addEventListener('abort', onAbort);
      });
    }));
    const { controller, live } = countedSignal();
    // The source is never consulted: the fetch is aborted before selection.
    const loading = DocxDocument.load('http://localhost/a.doc', {
      signal: controller.signal,
      legacyDoc: {} as never,
    });
    await vi.waitFor(() => expect(fetchSignal).toBe(controller.signal));
    controller.abort();
    expectLoadAbort(await loading.catch((e: unknown) => e));
    expect(live()).toBe(0);
  });

  it('ends a pending worker parse by tearing the document down', async () => {
    installWorker();
    const { controller, live } = countedSignal();
    onPost = (message) => {
      if ((message as { type?: string }).type === 'parse') controller.abort();
    };
    const error = await DocxDocument.load(new ArrayBuffer(0), { signal: controller.signal })
      .catch((e: unknown) => e);
    expectLoadAbort(error);
    expect(messages.some((m) => (m as { type?: string }).type === 'parse')).toBe(true);
    expect(live()).toBe(0);
  });

  it('rejects a progressive load aborted before its first publication without layout callbacks', async () => {
    installMainModeParse(30);
    installDeterministicPaginationHost();
    const { controller, live } = countedSignal();
    const completions: unknown[] = [];
    const partials: unknown[] = [];
    let progressAfterAbort = 0;
    const error = await DocxDocument.load(new ArrayBuffer(0), {
      signal: controller.signal,
      progressiveLayout: true,
      onLayoutProgress: () => {
        if (controller.signal.aborted) progressAfterAbort++;
        else controller.abort();
      },
      onLayoutPartial: (partial) => partials.push(partial),
      onLayoutComplete: (e) => completions.push(e),
    }).catch((e: unknown) => e);
    expectLoadAbort(error);
    // Let any stray background work run before checking the callbacks.
    for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(progressAfterAbort).toBe(0);
    expect(partials).toEqual([]);
    expect(completions).toEqual([]);
    expect(live()).toBe(0);
  }, 300_000);

  it('ignores the signal once load() resolved, including progressive background layout', async () => {
    installMainModeParse(30);
    installDeterministicPaginationHost();
    const { controller, live } = countedSignal();
    const completions: unknown[] = [];
    const doc = await DocxDocument.load(new ArrayBuffer(0), {
      signal: controller.signal,
      progressiveLayout: true,
      onLayoutComplete: (e) => completions.push(e),
    });
    expect(live()).toBe(0);
    controller.abort();
    await doc.waitUntilLayoutComplete();
    expect(completions).toEqual([undefined]);
    expect(doc.layoutComplete).toBe(true);
    expect(doc.pageCount).toBeGreaterThan(0);
    doc.destroy();
  }, 300_000);

  it('rejects when a synchronous onResourceMetrics callback aborts at success', async () => {
    installMainModeParse(3);
    const controller = new AbortController();
    const destroy = vi.spyOn(DocxDocument.prototype, 'destroy');
    const error = await DocxDocument.load(new ArrayBuffer(0), {
      signal: controller.signal,
      onResourceMetrics: () => controller.abort(),
    }).catch((e: unknown) => e);
    expectLoadAbort(error);
    expect(destroy).toHaveBeenCalled();
  });

  it('settles exactly once against a late microtask abort from onResourceMetrics', async () => {
    // The listener goes only in the job that settles the caller's promise: an
    // abort that finds load() still pending rejects it; one that finds it
    // settled is ignored. Depth 3 is the review repro.
    for (let depth = 1; depth <= 6; depth++) {
      installMainModeParse(3);
      const { controller, live } = countedSignal();
      let pendingAtAbort: boolean | undefined;
      const abortLater = (n: number): void => queueMicrotask(() => {
        if (n > 1) { abortLater(n - 1); return; }
        pendingAtAbort = inspect(loading).includes('<pending>');
        controller.abort();
      });
      const loading = DocxDocument.load(new ArrayBuffer(0), {
        signal: controller.signal,
        onResourceMetrics: () => abortLater(depth),
      });
      const outcome = await loading.then(
        (engine) => { engine.destroy(); return 'fulfilled'; },
        (error: unknown) => { expectLoadAbort(error); return 'rejected'; },
      );
      await new Promise((resolve) => setTimeout(resolve, 0));
      expect(pendingAtAbort, `depth ${depth}`).toBeDefined();
      expect(outcome, `depth ${depth}`).toBe(pendingAtAbort ? 'rejected' : 'fulfilled');
      expect(live()).toBe(0);
      vi.restoreAllMocks();
    }
  });

  it('keeps the callback order of a load without a signal and holds completion only with one', async () => {
    const order = async (signal?: AbortSignal): Promise<string[]> => {
      installMainModeParse(3);
      const trace: string[] = [];
      const doc = await DocxDocument.load(new ArrayBuffer(0), {
        ...(signal ? { signal } : {}),
        progressiveLayout: true,
        onLayoutComplete: () => trace.push('complete'),
        onResourceMetrics: () => trace.push('metrics'),
      });
      trace.push('resolved');
      doc.destroy();
      vi.restoreAllMocks();
      return trace;
    };
    expect(await order()).toEqual(['complete', 'metrics', 'resolved']);
    expect(await order(new AbortController().signal)).toEqual(['metrics', 'complete', 'resolved']);
  });

  it('reports no completion for a progressive load aborted after its drain finished', async () => {
    // Three paragraphs publish nothing early: the drain finishes while load()
    // still waits, then the abort lands before load() returns.
    installMainModeParse(3);
    const controller = new AbortController();
    vi.spyOn(
      DocxDocument.prototype as unknown as { _resourceUsage(): Promise<OoxmlResourceUsageSnapshot> },
      '_resourceUsage',
    ).mockImplementation(async () => {
      controller.abort();
      return USAGE;
    });
    const completions: unknown[] = [];
    const error = await DocxDocument.load(new ArrayBuffer(0), {
      signal: controller.signal,
      progressiveLayout: true,
      onLayoutComplete: (e) => completions.push(e),
    }).catch((e: unknown) => e);
    expectLoadAbort(error);
    for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(completions).toEqual([]);
  });

  it('disposes the engine of an unclaimed model-source handoff aborted after it settled', async () => {
    installMainModeParse(3);
    const controller = new AbortController();
    const destroy = vi.spyOn(DocxDocument.prototype, 'destroy');
    const error = await DocxDocument.load(new ArrayBuffer(0), {
      signal: controller.signal,
      legacyDoc: { target: 'docx', claim: () => false, beginLoad: () => { throw new Error('unused'); } } as never,
      onResourceMetrics: () => queueMicrotask(() => controller.abort()),
    }).catch((e: unknown) => e);
    expectLoadAbort(error);
    // The late engine is destroyed once its acquisition finishes.
    await vi.waitFor(() => expect(destroy).toHaveBeenCalled());
  });

  it('settles at once on abort while the acquisition waits on work it cannot interrupt', async () => {
    installWorker();
    let entered!: () => void;
    const parsing = new Promise<void>((resolve) => { entered = resolve; });
    vi.spyOn(
      DocxDocument.prototype as unknown as { _parse(): Promise<void> },
      '_parse',
    ).mockImplementation(() => { entered(); return new Promise(() => {}); });
    const controller = new AbortController();
    const loading = DocxDocument.load(new ArrayBuffer(0), { signal: controller.signal });
    await parsing;
    controller.abort();
    expectLoadAbort(await loading.catch((e: unknown) => e));
  });

  it('keeps a viewer load on its own control and drops a stray signal', async () => {
    installMainModeParse(3);
    const stray = new AbortController();
    stray.abort();
    const doc = await DocxDocument.load(new ArrayBuffer(0), {
      signal: stray.signal,
      [docxViewerLoadSignal]: {
        signal: new AbortController().signal,
        requestedView: () => undefined,
        subscribeViewChange: () => () => undefined,
      },
    } as LoadOptions);
    expect(doc.pageCount).toBeGreaterThan(0);
    doc.destroy();
  });
});

describe('DocxDocument.load settle boundary', () => {
  it('rejects, never throws, for a failing option getter or an already-aborted signal', async () => {
    installWorker();
    const throwing = (signal: AbortSignal) => ({
      signal,
      get fonts(): never { throw new Error('getter failed'); },
    }) as unknown as LoadOptions;
    let loading: Promise<unknown> | undefined;
    expect(() => { loading = DocxDocument.load(new ArrayBuffer(0), throwing(new AbortController().signal)); }).not.toThrow();
    await expect(loading).rejects.toThrow('getter failed');
    const aborted = new AbortController();
    aborted.abort();
    expect(() => { loading = DocxDocument.load(new ArrayBuffer(0), throwing(aborted.signal)); }).not.toThrow();
    expectLoadAbort(await loading!.catch((e: unknown) => e));
    expect(messages).toEqual([]);
  });

  it('reports resource metrics before an aborted fetch rejects load(), and nothing after', async () => {
    installWorker();
    vi.stubGlobal('fetch', vi.fn((_url: string, init?: RequestInit) => new Promise((_resolve, reject) => {
      init?.signal?.addEventListener('abort', () => reject(new DOMException('fetch aborted', 'AbortError')), { once: true });
    })));
    const events: string[] = [];
    const controller = new AbortController();
    const loading = DocxDocument.load('http://localhost/a.docx', {
      signal: controller.signal,
      onResourceMetrics: (metrics) => events.push(`metrics:${metrics.status}`),
    });
    loading.catch((error: unknown) => events.push((error as Error).name));
    controller.abort();
    for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(events).toEqual(['metrics:error', 'AbortError']);
  });

  it('starts no worker once the abort lands during container resolution', async () => {
    installWorker();
    const controller = new AbortController();
    const loading = DocxDocument.load(new ArrayBuffer(0), { signal: controller.signal });
    controller.abort();
    expectLoadAbort(await loading.catch((e: unknown) => e));
    for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(messages).toEqual([]);
  });

  it('starts no worker when the abort lands while the render worker host loads', async () => {
    installWorker();
    const constructed = vi.fn();
    globals.Worker = class extends SilentWorker { constructor() { super(); constructed(); } };
    const controller = new AbortController();
    // load() resolves the WASM URL right before it imports the host.
    const wasmUrl = {
      toString: () => { queueMicrotask(() => controller.abort()); return 'http://localhost/parser.wasm'; },
    } as unknown as URL;
    expectLoadAbort(await DocxDocument.load(new ArrayBuffer(0), { signal: controller.signal, mode: 'worker', wasmUrl })
      .catch((e: unknown) => e));
    await vi.dynamicImportSettled();
    for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(constructed).not.toHaveBeenCalled();
  });

  it('observes an async onResourceMetrics that rejects, on success and on abort', async () => {
    const unhandled: unknown[] = [];
    const onUnhandled = (reason: unknown) => { unhandled.push(reason); };
    process.on('unhandledRejection', onUnhandled);
    try {
      installMainModeParse(3);
      const onResourceMetrics = async () => { throw new Error('metrics failed'); };
      const engine = await DocxDocument.load(new ArrayBuffer(0), { signal: new AbortController().signal, onResourceMetrics });
      engine.destroy();
      vi.stubGlobal('fetch', vi.fn(() => new Promise(() => {})));
      const controller = new AbortController();
      const loading = DocxDocument.load('http://localhost/a.docx', { signal: controller.signal, onResourceMetrics });
      controller.abort();
      expectLoadAbort(await loading.catch((e: unknown) => e));
      for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
      expect(unhandled).toEqual([]);
    } finally {
      process.off('unhandledRejection', onUnhandled);
    }
  });

  it('rejects an invalid onResourceMetrics before fetching, with or without a signal', async () => {
    installWorker();
    const fetch = vi.fn(() => new Promise(() => {}));
    vi.stubGlobal('fetch', fetch);
    for (const signal of [undefined, new AbortController().signal]) {
      const error = await DocxDocument.load('http://localhost/a.docx', {
        signal, onResourceMetrics: {} as never,
      }).catch((e: unknown) => e);
      expect(error).toBeInstanceOf(TypeError);
    }
    expect(fetch).not.toHaveBeenCalled();
  });

  it('delivers no layout progress after a partial callback aborted the load', async () => {
    installMainModeParse(60);
    installDeterministicPaginationHost();
    // The resource-usage probe stays pending, so the abort lands while load()
    // still waits and the background drain keeps running.
    vi.spyOn(
      DocxDocument.prototype as unknown as { _resourceUsage(): Promise<OoxmlResourceUsageSnapshot> },
      '_resourceUsage',
    ).mockImplementation(() => new Promise(() => {}));
    const controller = new AbortController();
    const events: string[] = [];
    const loading = DocxDocument.load(new ArrayBuffer(0), {
      signal: controller.signal,
      progressiveLayout: true,
      onLayoutProgress: () => events.push('progress'),
      // load() is rejected from here on (settleLoad rejects in the abort).
      onLayoutPartial: () => { events.push('partial'); controller.abort(); events.push('rejected'); },
      onResourceMetrics: (metrics) => events.push(`metrics:${metrics.status}`),
    });
    expectLoadAbort(await loading.catch((e: unknown) => e));
    for (let i = 0; i < 20; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(events).toContain('rejected');
    expect(events.slice(events.indexOf('rejected') + 1)).toEqual([]);
  }, 300_000);

  it('stops model-source selection when a claim() aborts the signal', async () => {
    installWorker();
    for (const claims of [false, true]) {
      const controller = new AbortController();
      const beginLoad = vi.fn(() => { throw new Error('unused'); });
      const nextClaim = vi.fn(() => false);
      const error = await DocxDocument.load(new ArrayBuffer(4), {
        signal: controller.signal,
        legacyDoc: { target: 'docx', claim: () => { controller.abort(); return claims; }, beginLoad } as never,
        odt: { target: 'docx', claim: nextClaim, beginLoad } as never,
      }).catch((e: unknown) => e);
      expectLoadAbort(error);
      expect(nextClaim).not.toHaveBeenCalled();
      expect(beginLoad).not.toHaveBeenCalled();
    }
  });

  it('fetches nothing when the abort lands while the model-source module loads', async () => {
    installWorker();
    const fetch = vi.fn(() => new Promise(() => {}));
    vi.stubGlobal('fetch', fetch);
    const controller = new AbortController();
    const loading = DocxDocument.load('http://localhost/a.docx', {
      signal: controller.signal,
      legacyDoc: { target: 'docx', claim: () => false, beginLoad: () => { throw new Error('unused'); } } as never,
    });
    controller.abort();
    expectLoadAbort(await loading.catch((e: unknown) => e));
    for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(fetch).not.toHaveBeenCalled();
  });

  it('rejects when the acquisition aborts the signal synchronously and never settles', async () => {
    installWorker();
    const { controller, live } = countedSignal();
    vi.stubGlobal('fetch', vi.fn(() => {
      controller.abort();
      return new Promise(() => {});
    }));
    expectLoadAbort(await DocxDocument.load('http://localhost/a.docx', { signal: controller.signal }).catch((e: unknown) => e));
    expect(live()).toBe(0);
  });

  for (const mode of ['main', 'worker'] as const) {
    it(`resolves before a held onLayoutComplete runs, so an abort there is ignored (${mode})`, async () => {
      installCompletingParse(mode);
      const destroy = vi.spyOn(DocxDocument.prototype, 'destroy');
      const { controller, live } = countedSignal();
      let pendingAtAbort: boolean | undefined;
      const loading: Promise<DocxDocument> = DocxDocument.load(new ArrayBuffer(0), {
        signal: controller.signal,
        mode,
        progressiveLayout: true,
        onLayoutComplete: () => {
          pendingAtAbort = inspect(loading).includes('<pending>');
          controller.abort();
        },
      });
      const engine = await loading;
      expect(pendingAtAbort).toBe(false);
      expect(destroy).not.toHaveBeenCalled();
      expect(live()).toBe(0);
      engine.destroy();
    });
  }
});

// An admitted model source is released when an abort rejects load(), not when
// the acquisition later ends; an abort inside beginLoad() starts no worker.
describe('DocxDocument.load model-source release on abort', () => {
  const descriptor = {
    protocol: 'ooxml-model-source-module/v2', target: 'docx',
    moduleUrl: 'https://example.test/source.mjs', config: {},
  };
  function claimingSource(beginLoad: () => void = () => {}) {
    const release = vi.fn();
    const source = {
      target: 'docx', claim: () => true,
      beginLoad: vi.fn(() => { beginLoad(); return { module: descriptor, release }; }),
    };
    return { source: source as never, release };
  }

  it('releases the source at the abort while the worker parse is pending', async () => {
    installWorker();
    const { controller, live } = countedSignal();
    const { source, release } = claimingSource();
    let releasedAtAbort: number | undefined;
    onPost = () => {
      if (releasedAtAbort !== undefined) return;
      controller.abort();
      releasedAtAbort = release.mock.calls.length;
    };
    expectLoadAbort(await DocxDocument.load(new ArrayBuffer(8), { signal: controller.signal, legacyDoc: source })
      .catch((e: unknown) => e));
    expect(releasedAtAbort).toBe(1);
    expect(release).toHaveBeenCalledOnce();
    expect(live()).toBe(0);
  });

  it.each([
    ['synchronously', (abort: () => void) => abort()],
    ['in a microtask, while the worker factory loads', (abort: () => void) => queueMicrotask(abort)],
  ])('starts no worker when beginLoad() aborts the signal %s', async (_when, schedule) => {
    installWorker();
    const { controller, live } = countedSignal();
    const { source, release } = claimingSource(() => schedule(() => controller.abort()));
    const constructed = vi.fn();
    globals.Worker = class extends SilentWorker { constructor() { super(); constructed(); } };
    expectLoadAbort(await DocxDocument.load(new ArrayBuffer(8), { signal: controller.signal, legacyDoc: source })
      .catch((e: unknown) => e));
    for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(constructed).not.toHaveBeenCalled();
    expect(messages).toEqual([]);
    expect(release).toHaveBeenCalledOnce();
    expect(live()).toBe(0);
  });
});
