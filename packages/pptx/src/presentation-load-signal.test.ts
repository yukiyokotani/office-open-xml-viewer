import { afterEach, describe, expect, it, vi } from 'vitest';
import type { WorkerLike } from '@silurus/ooxml-core';
import { PptxPresentation } from './presentation.js';
import { loadEmbeddedFonts } from './embedded-fonts.js';

// #2674: `PptxPresentation.load(source, { signal })` (LoadSignalOptions), and
// the teardown it relies on: destroy() before a progressive load's first
// publication must settle that load instead of leaving it pending forever.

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

const isParse = (message: unknown) => (message as { kind?: string }).kind === 'parse';

/** A signal whose abort listeners are counted, so a test can prove load()
 * leaves none behind. */
function countedSignal(): { controller: AbortController; live: () => number } {
  const controller = new AbortController();
  const listeners = new Set<unknown>();
  const signal = controller.signal;
  const add = signal.addEventListener.bind(signal);
  const remove = signal.removeEventListener.bind(signal);
  signal.addEventListener = ((type: string, listener: EventListener, options?: AddEventListenerOptions) => {
    if (type === 'abort') listeners.add(listener);
    add(type, listener, options);
  }) as typeof signal.addEventListener;
  signal.removeEventListener = ((type: string, listener: EventListener, options?: EventListenerOptions) => {
    if (type === 'abort') listeners.delete(listener);
    remove(type, listener, options);
  }) as typeof signal.removeEventListener;
  return { controller, live: () => listeners.size };
}

function expectLoadAbort(error: unknown): void {
  expect(error).toBeInstanceOf(Error);
  expect((error as Error).name).toBe('AbortError');
  expect((error as Error).message).toBe('PPTX presentation load was aborted');
}

describe('PptxPresentation.load signal', () => {
  it('rejects an already-aborted signal before fetching or starting a worker', async () => {
    installWorker();
    const fetch = vi.fn();
    vi.stubGlobal('fetch', fetch);
    const controller = new AbortController();
    controller.abort(new Error('caller reason'));
    expectLoadAbort(await PptxPresentation.load('http://localhost/a.pptx', { signal: controller.signal })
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
    const loading = PptxPresentation.load('http://localhost/a.pptx', { signal: controller.signal });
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
    const loading = PptxPresentation.load('http://localhost/a.ppt', {
      signal: controller.signal,
      legacyPpt: {} as never,
    });
    await vi.waitFor(() => expect(fetchSignal).toBe(controller.signal));
    controller.abort();
    expectLoadAbort(await loading.catch((e: unknown) => e));
    expect(live()).toBe(0);
  });

  it('ends a pending worker parse by tearing the presentation down', async () => {
    installWorker();
    const { controller, live } = countedSignal();
    onPost = (message) => { if (isParse(message)) controller.abort(); };
    expectLoadAbort(await PptxPresentation.load(new ArrayBuffer(0), { signal: controller.signal })
      .catch((e: unknown) => e));
    expect(messages.some(isParse)).toBe(true);
    expect(live()).toBe(0);
  });

  it('rejects a progressive load aborted before its first publication without layout callbacks', async () => {
    installWorker();
    const { controller, live } = countedSignal();
    const callbacks: string[] = [];
    onPost = (message) => { if (isParse(message)) queueMicrotask(() => controller.abort()); };
    expectLoadAbort(await PptxPresentation.load(new ArrayBuffer(0), {
      signal: controller.signal,
      mode: 'worker',
      progressiveLayout: true,
      onLayoutProgress: () => callbacks.push('progress'),
      onLayoutPartial: () => callbacks.push('partial'),
      onLayoutComplete: () => callbacks.push('complete'),
    }).catch((e: unknown) => e));
    expect(messages.some(isParse)).toBe(true);
    for (let i = 0; i < 5; i++) await new Promise((resolve) => setTimeout(resolve, 0));
    expect(callbacks).toEqual([]);
    expect(live()).toBe(0);
  });

  it('rejects when a synchronous onResourceMetrics callback aborts at success', async () => {
    installWorker();
    vi.spyOn(
      PptxPresentation.prototype as unknown as { _parse(): Promise<void> },
      '_parse',
    ).mockImplementation(async function (this: PptxPresentation) {
      (this as unknown as { _preflight: unknown })._preflight = { slideCount: 1, slides: [] };
    });
    const destroy = vi.spyOn(PptxPresentation.prototype, 'destroy');
    const controller = new AbortController();
    expectLoadAbort(await PptxPresentation.load(new ArrayBuffer(0), {
      signal: controller.signal,
      onResourceMetrics: () => controller.abort(),
    }).catch((e: unknown) => e));
    expect(destroy).toHaveBeenCalled();
  });

  it('disposes the engine of an unclaimed model-source handoff aborted after it settled', async () => {
    installWorker();
    vi.spyOn(
      PptxPresentation.prototype as unknown as { _parse(): Promise<void> },
      '_parse',
    ).mockImplementation(async function (this: PptxPresentation) {
      (this as unknown as { _preflight: unknown })._preflight = { slideCount: 1, slides: [] };
    });
    const destroy = vi.spyOn(PptxPresentation.prototype, 'destroy');
    const controller = new AbortController();
    expectLoadAbort(await PptxPresentation.load(new ArrayBuffer(0), {
      signal: controller.signal,
      legacyPpt: { target: 'pptx', claim: () => false, beginLoad: () => { throw new Error('unused'); } } as never,
      onResourceMetrics: () => queueMicrotask(() => controller.abort()),
    }).catch((e: unknown) => e));
    expect(destroy).toHaveBeenCalled();
  });

  it('settles at once on abort while the acquisition waits on work it cannot interrupt', async () => {
    installWorker();
    let entered!: () => void;
    const waiting = new Promise<void>((resolve) => { entered = resolve; });
    vi.spyOn(
      PptxPresentation.prototype as unknown as { _parse(): Promise<void> },
      '_parse',
    ).mockImplementation(() => { entered(); return new Promise(() => {}); });
    const controller = new AbortController();
    const loading = PptxPresentation.load(new ArrayBuffer(0), { signal: controller.signal });
    await waiting;
    controller.abort();
    expectLoadAbort(await loading.catch((e: unknown) => e));
  });

  it('ignores the signal once load() resolved and leaves no listener on it', async () => {
    installWorker();
    vi.spyOn(
      PptxPresentation.prototype as unknown as { _parse(): Promise<void> },
      '_parse',
    ).mockImplementation(async function (this: PptxPresentation) {
      (this as unknown as { _preflight: unknown })._preflight = { slideCount: 1, slides: [] };
    });
    const { controller, live } = countedSignal();
    const presentation = await PptxPresentation.load(new ArrayBuffer(0), { signal: controller.signal });
    expect(live()).toBe(0);
    controller.abort();
    expect((presentation as unknown as { _destroyed: boolean })._destroyed).toBe(false);
    expect(presentation.slideCount).toBe(1);
    presentation.destroy();
  });
});

describe('PptxPresentation.destroy() during a progressive load', () => {
  it('rejects load() instead of leaving it awaiting the first publication', async () => {
    installWorker();
    // The worker never answers: without the teardown settling the first
    // publication, this load would stay pending forever.
    let loading: PptxPresentation | undefined;
    vi.spyOn(
      PptxPresentation.prototype as unknown as { _rearmProgressiveWatchdog(): void },
      '_rearmProgressiveWatchdog',
    ).mockImplementation(function (this: PptxPresentation) { loading = this; });
    const callbacks: string[] = [];
    const pending = PptxPresentation.load(new ArrayBuffer(0), {
      mode: 'worker',
      progressiveLayout: true,
      onLayoutComplete: () => callbacks.push('complete'),
    });
    await vi.waitFor(() => expect(loading).toBeDefined());
    loading!.destroy();
    const error = await pending.catch((e: unknown) => e);
    expect(error).toBeInstanceOf(Error);
    expect((error as Error).message).toBe('PPTX presentation was destroyed before load() settled');
    expect(callbacks).toEqual([]);
  });
});

describe('PptxPresentation embedded fonts after an abort', () => {
  it('releases a face whose load is still pending when the presentation is torn down', async () => {
    const fonts = new Set<unknown>();
    vi.stubGlobal('document', { fonts });
    vi.stubGlobal('FontFace', class {
      status = 'unloaded';
      constructor(public family: string) {}
      load(): Promise<this> { return new Promise(() => {}); }
    });
    const lifetime = new AbortController();
    const loading = loadEmbeddedFonts(
      [{ fontName: 'Embedded', style: 'regular', partPath: 'ppt/fonts/font1.fntdata', contentType: 'application/x-fontdata' }],
      async () => new Uint8Array([0, 1, 0, 0, 1, 2, 3, 4]),
      1,
      lifetime.signal,
    );
    await vi.waitFor(() => expect(fonts.size).toBe(1));
    lifetime.abort();
    await expect(loading).resolves.toMatchObject({ faces: [] });
    expect(fonts.size).toBe(0);
  });
});
