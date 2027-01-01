import { afterEach, describe, expect, it, vi } from 'vitest';
import { inspect } from 'node:util';
import { countedSignal } from '@silurus/ooxml-core/testing';
import type { WorkerLike } from '@silurus/ooxml-core';
import { XlsxWorkbook, type LoadOptions } from './workbook.js';

// #2674: `XlsxWorkbook.load(source, { signal })` (LoadSignalOptions). XLSX has
// no progressive load, so the signal covers fetch, container and worker parse.

const messages: unknown[] = [];
let onPost: ((message: unknown) => void) | null = null;

class SilentWorker implements WorkerLike {
  postMessage(message: unknown): void {
    messages.push(message);
    onPost?.(message);
  }
  addEventListener(): void {}
  removeEventListener(): void {}
  terminate(): void {}
}

const G = globalThis as Record<string, unknown>;
const originals = { Worker: G.Worker, OffscreenCanvas: G.OffscreenCanvas, location: G.location };

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  G.Worker = originals.Worker;
  G.OffscreenCanvas = originals.OffscreenCanvas;
  G.location = originals.location;
  messages.length = 0;
  onPost = null;
});

function installWorker(): void {
  G.Worker = SilentWorker;
  G.OffscreenCanvas = class {};
  G.location = { href: 'http://localhost/' };
}

const isParse = (message: unknown) => (message as { type?: string }).type === 'parse';

function expectLoadAbort(error: unknown): void {
  expect(error).toBeInstanceOf(Error);
  expect((error as Error).name).toBe('AbortError');
  expect((error as Error).message).toBe('XLSX workbook load was aborted');
}

describe('XlsxWorkbook.load signal', () => {
  it('rejects an already-aborted signal before fetching or starting a worker', async () => {
    installWorker();
    const fetch = vi.fn();
    vi.stubGlobal('fetch', fetch);
    const controller = new AbortController();
    controller.abort(new Error('caller reason'));
    expectLoadAbort(await XlsxWorkbook.load('http://localhost/a.xlsx', { signal: controller.signal })
      .catch((e: unknown) => e));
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
    const loading = XlsxWorkbook.load('http://localhost/a.xlsx', { signal: controller.signal });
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
    const loading = XlsxWorkbook.load('http://localhost/a.xls', {
      signal: controller.signal,
      legacyXls: {} as never,
    });
    await vi.waitFor(() => expect(fetchSignal).toBe(controller.signal));
    controller.abort();
    expectLoadAbort(await loading.catch((e: unknown) => e));
    expect(live()).toBe(0);
  });

  it('ends a pending worker parse by tearing the workbook down', async () => {
    installWorker();
    const { controller, live } = countedSignal();
    onPost = (message) => { if (isParse(message)) controller.abort(); };
    expectLoadAbort(await XlsxWorkbook.load(new ArrayBuffer(0), { signal: controller.signal })
      .catch((e: unknown) => e));
    expect(messages.some(isParse)).toBe(true);
    expect(live()).toBe(0);
  });

  it('rejects when a synchronous onResourceMetrics callback aborts at success', async () => {
    installWorker();
    vi.spyOn(
      XlsxWorkbook.prototype as unknown as { _load(): Promise<void> },
      '_load',
    ).mockImplementation(async function (this: XlsxWorkbook) {
      (this as unknown as { parsedWorkbook: unknown }).parsedWorkbook = { workbook: { sheets: [{ name: 'Sheet1' }] } };
    });
    const destroy = vi.spyOn(XlsxWorkbook.prototype, 'destroy');
    const controller = new AbortController();
    expectLoadAbort(await XlsxWorkbook.load(new ArrayBuffer(0), {
      signal: controller.signal,
      onResourceMetrics: () => controller.abort(),
    }).catch((e: unknown) => e));
    expect(destroy).toHaveBeenCalled();
  });

  it('settles exactly once against a late microtask abort from onResourceMetrics', async () => {
    // The listener goes only in the job that settles the caller's promise: an
    // abort that finds load() still pending rejects it; one that finds it
    // settled is ignored. Depth 3 is the review repro.
    for (let depth = 1; depth <= 6; depth++) {
      installWorker();
      vi.spyOn(
        XlsxWorkbook.prototype as unknown as { _load(): Promise<void> },
        '_load',
      ).mockImplementation(async function (this: XlsxWorkbook) {
        (this as unknown as { parsedWorkbook: unknown }).parsedWorkbook = { workbook: { sheets: [{ name: 'Sheet1' }] } };
      });
      const { controller, live } = countedSignal();
      let pendingAtAbort: boolean | undefined;
      const abortLater = (n: number): void => queueMicrotask(() => {
        if (n > 1) { abortLater(n - 1); return; }
        pendingAtAbort = inspect(loading).includes('<pending>');
        controller.abort();
      });
      const loading = XlsxWorkbook.load(new ArrayBuffer(0), {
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

  it('disposes the engine of an unclaimed model-source handoff aborted after it settled', async () => {
    installWorker();
    vi.spyOn(
      XlsxWorkbook.prototype as unknown as { _load(): Promise<void> },
      '_load',
    ).mockImplementation(async function (this: XlsxWorkbook) {
      (this as unknown as { parsedWorkbook: unknown }).parsedWorkbook = { workbook: { sheets: [{ name: 'Sheet1' }] } };
    });
    const destroy = vi.spyOn(XlsxWorkbook.prototype, 'destroy');
    const controller = new AbortController();
    expectLoadAbort(await XlsxWorkbook.load(new ArrayBuffer(0), {
      signal: controller.signal,
      legacyXls: { target: 'xlsx', claim: () => false, beginLoad: () => { throw new Error('unused'); } } as never,
      onResourceMetrics: () => queueMicrotask(() => controller.abort()),
    }).catch((e: unknown) => e));
    // The late engine is destroyed once its acquisition finishes.
    await vi.waitFor(() => expect(destroy).toHaveBeenCalled());
  });

  it('settles at once on abort while the acquisition waits on work it cannot interrupt', async () => {
    installWorker();
    let entered!: () => void;
    const waiting = new Promise<void>((resolve) => { entered = resolve; });
    vi.spyOn(
      XlsxWorkbook.prototype as unknown as { _load(): Promise<void> },
      '_load',
    ).mockImplementation(() => { entered(); return new Promise(() => {}); });
    const controller = new AbortController();
    const loading = XlsxWorkbook.load(new ArrayBuffer(0), { signal: controller.signal });
    await waiting;
    controller.abort();
    expectLoadAbort(await loading.catch((e: unknown) => e));
  });

  it('ignores the signal once load() resolved and leaves no listener on it', async () => {
    installWorker();
    vi.spyOn(
      XlsxWorkbook.prototype as unknown as { _load(): Promise<void> },
      '_load',
    ).mockImplementation(async function (this: XlsxWorkbook) {
      (this as unknown as { parsedWorkbook: unknown }).parsedWorkbook = { workbook: { sheets: [{ name: 'Sheet1' }] } };
    });
    const { controller, live } = countedSignal();
    const workbook = await XlsxWorkbook.load(new ArrayBuffer(0), { signal: controller.signal });
    expect(live()).toBe(0);
    controller.abort();
    // Not torn down: the parsed metadata destroy() drops is still there.
    expect(workbook.sheetCount).toBe(1);
    workbook.destroy();
  });
});

describe('XlsxWorkbook.load settle boundary', () => {
  it('rejects, never throws, for a failing option getter or an already-aborted signal', async () => {
    installWorker();
    const throwing = (signal: AbortSignal) => ({
      signal,
      get fonts(): never { throw new Error('getter failed'); },
    }) as unknown as LoadOptions;
    let loading: Promise<unknown> | undefined;
    expect(() => { loading = XlsxWorkbook.load(new ArrayBuffer(0), throwing(new AbortController().signal)); }).not.toThrow();
    await expect(loading).rejects.toThrow('getter failed');
    const aborted = new AbortController();
    aborted.abort();
    expect(() => { loading = XlsxWorkbook.load(new ArrayBuffer(0), throwing(aborted.signal)); }).not.toThrow();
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
    const loading = XlsxWorkbook.load('http://localhost/a.xlsx', {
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
    const loading = XlsxWorkbook.load(new ArrayBuffer(0), { signal: controller.signal });
    controller.abort();
    expectLoadAbort(await loading.catch((e: unknown) => e));
    for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(messages).toEqual([]);
  });

  it('starts no worker when the abort lands while the render worker host loads', async () => {
    installWorker();
    const constructed = vi.fn();
    G.Worker = class extends SilentWorker { constructor() { super(); constructed(); } };
    const controller = new AbortController();
    // load() resolves the WASM URL right before it imports the host.
    const wasmUrl = {
      toString: () => { queueMicrotask(() => controller.abort()); return 'http://localhost/parser.wasm'; },
    } as unknown as URL;
    expectLoadAbort(await XlsxWorkbook.load(new ArrayBuffer(0), { signal: controller.signal, mode: 'worker', wasmUrl })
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
      installWorker();
      vi.spyOn(
        XlsxWorkbook.prototype as unknown as { _load(): Promise<void> },
        '_load',
      ).mockImplementation(async function (this: XlsxWorkbook) {
        (this as unknown as { parsedWorkbook: unknown }).parsedWorkbook = { workbook: { sheets: [{ name: 'Sheet1' }] } };
      });
      const onResourceMetrics = async () => { throw new Error('metrics failed'); };
      const engine = await XlsxWorkbook.load(new ArrayBuffer(0), { signal: new AbortController().signal, onResourceMetrics });
      engine.destroy();
      vi.stubGlobal('fetch', vi.fn(() => new Promise(() => {})));
      const controller = new AbortController();
      const loading = XlsxWorkbook.load('http://localhost/a.xlsx', { signal: controller.signal, onResourceMetrics });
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
      const error = await XlsxWorkbook.load('http://localhost/a.xlsx', {
        signal, onResourceMetrics: {} as never,
      }).catch((e: unknown) => e);
      expect(error).toBeInstanceOf(TypeError);
    }
    expect(fetch).not.toHaveBeenCalled();
  });

  it('calls fetch with the URL alone for a load without a signal', async () => {
    installWorker();
    const fetch = vi.fn((..._args: unknown[]) => Promise.reject(new Error('offline')));
    vi.stubGlobal('fetch', fetch);
    await XlsxWorkbook.load('http://localhost/a.xlsx').catch(() => undefined);
    expect(fetch.mock.calls).toEqual([['http://localhost/a.xlsx']]);
  });

  it('stops model-source selection when a claim() aborts the signal', async () => {
    installWorker();
    for (const claims of [false, true]) {
      const controller = new AbortController();
      const beginLoad = vi.fn(() => { throw new Error('unused'); });
      const nextClaim = vi.fn(() => false);
      const error = await XlsxWorkbook.load(new ArrayBuffer(4), {
        signal: controller.signal,
        legacyXls: { target: 'xlsx', claim: () => { controller.abort(); return claims; }, beginLoad } as never,
        ods: { target: 'xlsx', claim: nextClaim, beginLoad } as never,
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
    const loading = XlsxWorkbook.load('http://localhost/a.xlsx', {
      signal: controller.signal,
      legacyXls: { target: 'xlsx', claim: () => false, beginLoad: () => { throw new Error('unused'); } } as never,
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
    expectLoadAbort(await XlsxWorkbook.load('http://localhost/a.xlsx', { signal: controller.signal }).catch((e: unknown) => e));
    expect(live()).toBe(0);
  });
});

// An admitted model source is released when an abort rejects load(), not when
// the acquisition later ends; an abort inside beginLoad() starts no worker.
describe('XlsxWorkbook.load model-source release on abort', () => {
  const descriptor = {
    protocol: 'ooxml-model-source-module/v2', target: 'xlsx',
    moduleUrl: 'https://example.test/source.mjs', config: {},
  };
  function claimingSource(beginLoad: () => void = () => {}) {
    const release = vi.fn();
    const source = {
      target: 'xlsx', claim: () => true,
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
    expectLoadAbort(await XlsxWorkbook.load(new ArrayBuffer(8), { signal: controller.signal, legacyXls: source })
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
    G.Worker = class extends SilentWorker { constructor() { super(); constructed(); } };
    expectLoadAbort(await XlsxWorkbook.load(new ArrayBuffer(8), { signal: controller.signal, legacyXls: source })
      .catch((e: unknown) => e));
    for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(constructed).not.toHaveBeenCalled();
    expect(messages).toEqual([]);
    expect(release).toHaveBeenCalledOnce();
    expect(live()).toBe(0);
  });
});
