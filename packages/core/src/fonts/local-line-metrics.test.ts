import { describe, expect, it } from 'vitest';
import { measureFontFaceNormalLines } from './local-line-metrics.js';

// Boxes are given at a 2048px probe and scale with the requested size, like
// an engine without a size ceiling; `clampPx` emulates an engine that clamps.
// `heights` gives a family its own strut height (default `height`).
function environment(height = 2355, clampPx = Infinity, heights: Record<string, number> = {}) {
  let reads = 0;
  let removed = 0;
  let appended = 0;
  const px = (font: string) => Math.min(Number(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? 0), clampPx);
  const familyOf = (css: string) => /px ("[^"]*")/.exec(css)?.[1] ?? '';
  const probes: { style: { cssText: string }; append(): void; readonly offsetHeight: number }[] = [];
  const newProbe = () => {
    const probe = {
      style: { cssText: '' }, append() {},
      get offsetHeight() {
        reads++;
        return Math.round((heights[familyOf(probe.style.cssText).slice(1, -1)] ?? height) * px(probe.style.cssText) / 2048);
      },
    };
    probes.push(probe);
    return probe;
  };
  const host = {
    style: { cssText: '' },
    attachShadow: () => ({ append() {} }),
    remove() { removed++; },
  };
  const fonts = {} as FontFaceSet;
  // `family` emulates the computed font-family; an application stylesheet
  // overriding the strut would change it.
  const computed = { family: undefined as string | undefined };
  const document = {
    fonts,
    body: { append() { appended++; } },
    createElement: (tag: string) => tag === 'div' ? host : tag === 'br' ? {} : newProbe(),
    defaultView: {
      getComputedStyle: (element: { style: { cssText: string } }) => ({
        fontFamily: computed.family ?? familyOf(element.style.cssText),
      }),
    },
  } as unknown as Document;
  const context = {
    font: '12px serif',
    measureText() {
      const scale = px(this.font) / 2048;
      return { fontBoundingBoxAscent: 1825 * scale, fontBoundingBoxDescent: 443 * scale } as TextMetrics;
    },
  };
  return {
    document, fonts, context, computed, probe: { get style() { return probes[probes.length - 1]!.style; } },
    reads: () => reads, removed: () => removed, appended: () => appended,
  };
}

/** One face at its own tuple, measured alone. */
function measureFace(face: FontFace, env: ReturnType<typeof environment>, fonts: FontFaceSet = env.fonts, owner: Document | null = env.document) {
  return measureFontFaceNormalLines([{ face, weight: face.weight, style: face.style }], fonts, env.context, 2048, owner)[0]!;
}

describe('loaded-face normal line measurement', () => {
  it('measures the host line gap of a loaded face, using its exact paint alias', () => {
    const env = environment();
    const face = { family: 'isolated-face', weight: '400', style: 'normal', status: 'loaded' } as FontFace;
    expect(measureFace(face, env)).toEqual({ ascentRatio: 1825 / 2048, descentRatio: 443 / 2048, lineGapRatio: 87 / 2048 });
    // One linearity check: the requested em and half of it, in one host.
    expect(env.reads()).toBe(2);
    expect(env.removed()).toBe(1);
    expect(env.probe.style.cssText).toContain('"isolated-face"');
    expect(env.context.font).toBe('12px serif');
    // An equal alias in another registration must not reuse this resource's gap.
    const other = environment(2268);
    expect(measureFace({ ...face } as FontFace, other)?.lineGapRatio).toBe(0);
  });

  it('measures the family of a face whose name comes back quoted', () => {
    const heights = { 'Noto Sans JP': 2966 };
    const face = { family: 'Noto Sans JP', weight: '400', style: 'normal', status: 'loaded' } as FontFace;
    const bare = measureFace(face, environment(2355, Infinity, heights));
    expect(bare?.lineGapRatio).toBe((2966 - 1825 - 443) / 2048);
    for (const family of ['"Noto Sans JP"', "'Noto Sans JP'"]) {
      const env = environment(2355, Infinity, heights);
      expect(measureFace({ ...face, family } as FontFace, env)).toEqual(bare);
      expect(env.probe.style.cssText).toContain('px "Noto Sans JP"');
    }
  });

  it('normalizes by a linearly measured em when the engine clamps large sizes', () => {
    const face = { family: 'isolated-face', weight: '400', style: 'normal', status: 'loaded' } as FontFace;
    // A 2000px ceiling makes the 2048px box non-linear against 1024px; the
    // 1024px box is linear against 512px and supplies the host ratios.
    const env = environment(2355, 2000);
    const metric = measureFace(face, env);
    expect(metric?.ascentRatio).toBeCloseTo(1825 / 2048, 6);
    expect(metric?.descentRatio).toBeCloseTo(443 / 2048, 6);
    expect(metric?.lineGapRatio).toBeCloseTo((Math.round(2355 / 2) - 1825 / 2 - 443 / 2) / 1024, 6);
    // A ceiling below every tried size never scales linearly: decline.
    const tiny = environment(2355, 10);
    expect(measureFace({ ...face } as FontFace, tiny)).toBeNull();
  });

  it('measures a batch with one layout per linear-scale attempt and the per-face results', () => {
    const faces = ['gap-a', 'gap-b', 'gap-c'].map((family) => ({ family, weight: '400', style: 'normal', status: 'loaded' } as FontFace));
    const unloaded = { family: 'gap-unloaded', weight: '400', style: 'normal', status: 'unloaded' } as FontFace;
    const heights = { 'gap-a': 2355, 'gap-b': 2268, 'gap-c': 2500 };
    // A 2000px ceiling: every face needs a second attempt, so the batch takes
    // exactly two layouts whatever the number of requests.
    const env = environment(2355, 2000, heights);
    const requests = [...faces.flatMap((face) => [{ face, weight: 400, style: 'normal' }, { face, weight: 700, style: 'italic' }]),
      { face: unloaded, weight: 400, style: 'normal' }];
    const batch = measureFontFaceNormalLines(requests, env.fonts, env.context, 2048, env.document);
    expect(env.appended()).toBe(2);
    expect(env.removed()).toBe(2);
    expect(env.context.font).toBe('12px serif');
    // Each result is the one the request gets measured alone.
    requests.forEach(({ face, weight, style }, index) => {
      const alone = environment(2355, 2000, heights);
      expect(batch[index]).toEqual(measureFontFaceNormalLines([{ face, weight, style }], alone.fonts, alone.context, 2048, alone.document)[0]);
    });
    expect(batch[0]).not.toEqual(batch[2]);
    expect(batch[6]).toBeNull();
  });

  it('declines a strut whose computed family is not the measured face', () => {
    const face = { family: 'isolated-face', weight: '400', style: 'normal', status: 'loaded' } as FontFace;
    const env = environment();
    env.computed.family = 'Verdana';
    expect(measureFace(face, env)).toBeNull();
    expect(env.reads()).toBe(0);
  });

  it('declines unavailable, foreign-realm and invalid measurements', () => {
    const face = { family: 'isolated-face', weight: '400', style: 'normal', status: 'loaded' } as FontFace;
    const env = environment(Number.NaN);
    expect(measureFace(face, env)).toBeNull();
    expect(env.removed()).toBe(1);
    expect(measureFace(face, env, {} as FontFaceSet)).toBeNull();
    expect(measureFace(face, env, env.fonts, null)).toBeNull();
  });
});
