import { afterEach, describe, expect, it, vi } from 'vitest';
import { registerEmbeddedFonts } from './embedded.js';
import { FONT_LOAD_CEILING_MS, withFontCeiling } from './font-registry.js';
import { loadNativeRouteSentinels } from './route-sentinels.js';

// #2674: an engine load's abort (or destroy()) must end a pending FontFace
// load at once, balance the registry refs the wait held, and leave no ceiling
// timer behind.

/** A FontFaceSet stub and a FontFace whose load() never settles. */
function installPendingFonts(): Set<unknown> {
  const fonts = new Set<unknown>();
  vi.stubGlobal('document', { fonts });
  vi.stubGlobal('FontFace', class {
    status = 'unloaded';
    constructor(public family: string) {}
    load(): Promise<this> { return new Promise(() => {}); }
  });
  return fonts;
}

const BYTES = new Uint8Array([0, 1, 0, 0, 1, 2, 3, 4]);

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

describe('font load cancellation', () => {
  it('withFontCeiling resolves at once on abort and clears its timer', async () => {
    vi.useFakeTimers();
    const controller = new AbortController();
    const waiting = withFontCeiling(new Promise(() => {}), controller.signal);
    expect(vi.getTimerCount()).toBe(1);
    controller.abort();
    await expect(waiting).resolves.toBeUndefined();
    expect(vi.getTimerCount()).toBe(0);
  });

  it('withFontCeiling clears its timer when the load settles first', async () => {
    vi.useFakeTimers();
    await expect(withFontCeiling(Promise.resolve(7))).resolves.toBe(7);
    expect(vi.getTimerCount()).toBe(0);
    const late = withFontCeiling(new Promise(() => {}));
    await vi.advanceTimersByTimeAsync(FONT_LOAD_CEILING_MS);
    await expect(late).resolves.toBeUndefined();
  });

  it('registerEmbeddedFonts releases its pending faces on abort', async () => {
    const fonts = installPendingFonts();
    const controller = new AbortController();
    const registering = registerEmbeddedFonts(
      [{ family: 'Embedded', bytes: BYTES, odttf: false, weight: 'normal', style: 'normal' }],
      undefined,
      { signal: controller.signal },
    );
    await Promise.resolve();
    expect(fonts.size).toBe(1);
    controller.abort();
    await expect(registering).resolves.toEqual([]);
    expect(fonts.size).toBe(0);
  });

  it('registerEmbeddedFonts registers nothing for an aborted owner', async () => {
    const fonts = installPendingFonts();
    const controller = new AbortController();
    controller.abort();
    await expect(registerEmbeddedFonts(
      [{ family: 'Embedded', bytes: BYTES, odttf: false, weight: 'normal', style: 'normal' }],
      undefined,
      { signal: controller.signal },
    )).resolves.toEqual([]);
    expect(fonts.size).toBe(0);
  });

  it('loadNativeRouteSentinels releases the sentinels on abort', async () => {
    const fonts = installPendingFonts();
    const controller = new AbortController();
    const loading = loadNativeRouteSentinels(fonts as unknown as FontFaceSet, controller.signal);
    await Promise.resolve();
    expect(fonts.size).toBeGreaterThan(0);
    controller.abort();
    await expect(loading).resolves.toBeNull();
    expect(fonts.size).toBe(0);
  });
});
