import { afterEach, describe, expect, it, vi } from 'vitest';
import type { WorkerLike } from '@silurus/ooxml-core';
import {
  USE_GOOGLE_FONTS_DEPRECATION_MESSAGE,
  googleFonts,
  resetFontDeprecationWarningsForTests,
} from '@silurus/ooxml-core/internal/font-sources';
import { PptxPresentation } from './presentation';

/** `PptxPresentation.load` normalises the deprecated `useGoogleFonts` before
 * it reads any option (design §9.1), and a worker load posts the normalised
 * descriptors, never the key. `_parse` is stubbed to observe what crosses the
 * worker boundary and to end the load there. */

/** The removed option: absent from the types, still passed by untyped callers. */
const removed = (value: boolean): object => ({ useGoogleFonts: value });

class SilentWorker implements WorkerLike {
  postMessage(): void {}
  addEventListener(): void {}
  removeEventListener(): void {}
  terminate(): void {}
}

const G = globalThis as Record<string, unknown>;
const ORIGINAL = { Worker: G.Worker, OffscreenCanvas: G.OffscreenCanvas, location: G.location };
afterEach(() => {
  G.Worker = ORIGINAL.Worker;
  G.OffscreenCanvas = ORIGINAL.OffscreenCanvas;
  G.location = ORIGINAL.location;
  resetFontDeprecationWarningsForTests();
  vi.restoreAllMocks();
});

const stop = new Error('parse stub');
function stubParse() {
  G.Worker = SilentWorker;
  G.OffscreenCanvas = class {};
  G.location = { href: 'http://localhost/' };
  return vi.spyOn(
    PptxPresentation.prototype as unknown as { _parse(...args: unknown[]): Promise<void> },
    '_parse',
  ).mockRejectedValue(stop);
}

describe('PptxPresentation.load font options', () => {
  it('ignores useGoogleFonts: true (no sources passed on) and warns once', async () => {
    const parse = stubParse();
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    await expect(PptxPresentation.load(new ArrayBuffer(0), { mode: 'worker', ...removed(true) })).rejects.toBe(stop);
    await expect(PptxPresentation.load(new ArrayBuffer(0), { ...removed(true) })).rejects.toBe(stop);
    expect(parse.mock.calls.map((call) => call[2])).toEqual([undefined, undefined]);
    expect(warn.mock.calls.filter(([message]) => message === USE_GOOGLE_FONTS_DEPRECATION_MESSAGE)).toHaveLength(1);
  });

  it('passes application sources unchanged and nothing without sources', async () => {
    const parse = stubParse();
    const fonts = [googleFonts({ baseUrl: 'https://fonts.internal.example:8443' })];
    await expect(PptxPresentation.load(new ArrayBuffer(0), { mode: 'worker', fonts })).rejects.toBe(stop);
    await expect(PptxPresentation.load(new ArrayBuffer(0), { mode: 'worker' })).rejects.toBe(stop);
    await expect(PptxPresentation.load(new ArrayBuffer(0), { ...removed(false) })).rejects.toBe(stop);
    expect(parse.mock.calls.map((call) => call[2])).toEqual([fonts, undefined, undefined]);
  });

  it('lets fonts win over useGoogleFonts: true, with the warning and without throwing', async () => {
    const parse = stubParse();
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    const fonts = [googleFonts({ baseUrl: 'https://fonts.internal.example:8443' })];
    await expect(PptxPresentation.load(new ArrayBuffer(0), { mode: 'worker', ...removed(true), fonts })).rejects.toBe(stop);
    await expect(PptxPresentation.load(new ArrayBuffer(0), { mode: 'worker', ...removed(true), fonts: [] })).rejects.toBe(stop);
    expect(parse.mock.calls.map((call) => call[2])).toEqual([fonts, undefined]);
    expect(warn.mock.calls.filter(([message]) => message === USE_GOOGLE_FONTS_DEPRECATION_MESSAGE)).toHaveLength(1);
  });

  it('rejects malformed sources before any worker starts', async () => {
    const parse = stubParse();
    await expect(PptxPresentation.load(new ArrayBuffer(0), { fonts: [{ kind: 'font-css-api' }] as never }))
      .rejects.toThrow(TypeError);
    expect(parse).not.toHaveBeenCalled();
  });
});
