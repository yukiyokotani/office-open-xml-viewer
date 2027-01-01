import { afterEach, describe, expect, it, vi } from 'vitest';
import { createNamedFamilyOracle } from './native-route-line-metrics.js';
import { localFontMetricShare } from './local-line-metrics.js';
import type { ResolvedFontMetric } from './resource-metrics.js';
import type { CanvasFontRoute } from './canvas-route.js';
import { PROBE_EM, SENTINELS, SENTINEL_UPM } from './route-sentinels.js';

// A Canvas double that sets a text character by character: "Covering" draws
// all but the characters of `lacks`, which the sentinel at the end of the font
// list draws. `tall` characters have ink that could hide a sentinel's, and an
// engine draws `bypassed` ones with a face outside the list.
const COVERING = { width: 300, up: 100, down: 20 };
function realm(options: { lacks?: string; tall?: string; bypassed?: string } = {}) {
  const calls: string[] = [];
  const scale = PROBE_EM / SENTINEL_UPM;
  const create = () => {
    const context = {
      font: '10px serif',
      lang: 'inherit',
      measureText(text: string) {
        calls.push(text);
        const sentinel = SENTINELS.find(({ family }) => context.font.includes(family));
        let width = 0;
        let up = 0;
        let down = 0;
        for (const character of text) {
          const own = options.bypassed?.includes(character)
            || (context.font.includes('Covering') && !options.lacks?.includes(character));
          if (own) {
            width += COVERING.width;
            up = Math.max(up, options.tall?.includes(character) ? PROBE_EM * 20 : COVERING.up);
            down = Math.max(down, COVERING.down);
          } else if (sentinel) {
            width += sentinel.advance * scale;
            up = Math.max(up, sentinel.inkUp * scale);
            down = Math.max(down, sentinel.inkDown * scale);
          }
        }
        return { width, actualBoundingBoxLeft: 0, actualBoundingBoxRight: width, actualBoundingBoxAscent: up,
          actualBoundingBoxDescent: down, fontBoundingBoxAscent: (sentinel?.ascent ?? 0) * scale,
          fontBoundingBoxDescent: (sentinel?.descent ?? 0) * scale } as TextMetrics;
      },
    };
    return context;
  };
  return { calls, owner: create() as unknown as Record<string, unknown>,
    factory: () => ({ getContext: create }) as unknown as HTMLCanvasElement };
}

const LIST = '"Covering", serif';
const route = (familyList = LIST) => ({ familyList }) as CanvasFontRoute;
const faceMetric = () => ({
  family: 'Covering', requiresGlyphCoverage: true, nativeRoutePrimaryFamily: '"Covering"',
}) as ResolvedFontMetric;

afterEach(() => vi.unstubAllGlobals());

describe('the characters of a text judged together', () => {
  const oracleOf = (options: Parameters<typeof realm>[0]) => {
    const { calls, owner, factory } = realm(options);
    const oracle = createNamedFamilyOracle(owner, factory);
    expect(oracle.available).toBe(true);
    return { oracle, probes: (text: string) => {
      const before = calls.length;
      return { draws: oracle.draws(LIST, 400, 'normal', text), calls: calls.length - before };
    } };
  };

  it('measures one control and one route pair for a text the face draws', () => {
    const { probes } = oracleOf({});
    expect(probes('日本語のテキスト、abc')).toEqual({ draws: true, calls: 4 });
    expect(probes('本日のabc')).toEqual({ draws: true, calls: 0 });
    // New characters beside remembered ones.
    expect(probes('日本国民')).toEqual({ draws: true, calls: 4 });
    // More than one measurement's worth: 130 characters in three batches.
    const many = String.fromCodePoint(...Array.from({ length: 130 }, (_, index) => 0x5000 + index));
    expect(probes(many)).toEqual({ draws: true, calls: 12 });
  });

  it('finds the one character the face lacks', () => {
    const { oracle, probes } = oracleOf({ lacks: '本' });
    expect(probes('日本語').draws).toBe(false);
    const judged = [...'日本語'].map((cluster) => oracle.drawsCluster(LIST, 400, 'normal', cluster));
    expect(judged).toEqual([true, false, true]);
  });

  it('takes no proof from ink that could hide a sentinel, or from a character outside the list', () => {
    expect(oracleOf({ tall: '本' }).probes('日本語').draws).toBe(false);
    expect(oracleOf({ bypassed: '本' }).probes('日本語').draws).toBe(false);
  });

  it('leaves joining characters to their clusters', () => {
    const { calls, owner, factory } = realm();
    const oracle = createNamedFamilyOracle(owner, factory);
    expect(oracle.available).toBe(true);
    const before = calls.length;
    expect(oracle.draws(LIST, 400, 'normal', '日か\u3099本')).toBe(true);
    // か takes the mark after it, so it is never measured apart from it.
    expect(calls.slice(before)).toContain('か\u3099');
    expect(calls.slice(before)).not.toContain('日か本');
    expect(calls.slice(before)).toContain('日本');
  });
});

describe('the answers of a measured face', () => {
  const stub = (options: Parameters<typeof realm>[0]) => {
    const { calls, factory } = realm(options);
    vi.stubGlobal('OffscreenCanvas', class { getContext() { return factory().getContext('2d'); } });
    return calls;
  };

  it('serve every route of the metric, and no other metric', () => {
    const calls = stub({ lacks: '語' });
    const metric = faceMetric();
    expect(localFontMetricShare(metric, '東京', route())).toBe('whole');
    const before = calls.length;
    expect(localFontMetricShare(metric, '東京', route('"Covering", "Other", serif'))).toBe('whole');
    expect(localFontMetricShare(metric, '京東', route('"Covering", sans-serif'))).toBe('whole');
    expect(calls.length).toBe(before);
    expect(localFontMetricShare({ ...metric, weight: 700 }, '東京', route())).toBe('whole');
    expect(calls.length).toBeGreaterThan(before);
    expect(localFontMetricShare(metric, '東京語', route())).toBe('part');
    expect(localFontMetricShare(metric, '語', route())).toBe('none');
  });
});
