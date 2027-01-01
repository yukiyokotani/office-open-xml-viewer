import { describe, expect, it, vi } from 'vitest';
import { localFontMetricShare, type ResolvedFontMetric } from '@silurus/ooxml-core';
import { createFontResolver, nativeRouteMetricKey } from './layout/font-service.js';
import { selectResourceMetric } from './line-breaker/font-metrics.js';

// The painting face draws every character but U+FE59; the ownership proof
// itself (Canvas sentinels) is tested in core (named-family-oracle.test.ts).
vi.mock('@silurus/ooxml-core', async (original) => ({
  ...await original<typeof import('@silurus/ooxml-core')>(),
  localFontMetricShare: vi.fn(),
}));
const drawsAllBut = (missing: RegExp) => vi.mocked(localFontMetricShare).mockImplementation((_metric, text) => {
  const lacked = [...text].filter((char) => missing.test(char)).length;
  return lacked === 0 ? 'whole' : lacked < [...text].length ? 'part' : 'none';
});

const MEASURED: ResolvedFontMetric = Object.freeze({
  family: 'Painting Face', requestedFamily: 'Painting Face', weight: 400, style: 'normal',
  requiresGlyphCoverage: true, nativeRoutePrimaryFamily: '"Painting Face"',
  lineHeightRatio: 1.1, designAscentRatio: 0.9, designDescentRatio: 0.2, lineGapRatio: 0.1,
  normalAscentRatio: 0.8, normalDescentRatio: 0.2, normalLineGapRatio: 0.1,
});

function lineRatio(text: string, farEast: boolean): number | undefined {
  const request = { requestedFamily: 'Painting Face' };
  const list = createFontResolver([]).resolve(request).route.familyList;
  const resolver = createFontResolver([], {
    farEastFamilies: farEast ? ['Painting Face'] : [],
    nativeRouteMetrics: { [nativeRouteMetricKey(list, 400, 'normal')]: MEASURED },
  });
  return selectResourceMetric(new Map(), resolver.resolve(request), text)?.lineHeightRatio;
}

describe('WORD_MISSING_GLYPH_LINE', () => {
  it('keeps the line of the face that draws the rest of the span', () => {
    drawsAllBut(/\ufe59/u);
    expect(lineRatio('ああああ', true)).toBeCloseTo(1.3, 12);
    expect(lineRatio('ああ\ufe59ああ', true)).toBeCloseTo(1.3, 12);
    expect(lineRatio('word \ufe59 word', false)).toBeCloseTo(1.1, 12);
    // Nothing of the span is drawn by the face.
    expect(lineRatio('\ufe59', true)).toBeUndefined();
  });

  it('leaves East Asian text a Latin face lacks to the East Asian fallback line', () => {
    drawsAllBut(/[漢字]/u);
    expect(lineRatio('“漢字”', false)).toBeUndefined();
    expect(lineRatio('“漢字”', true)).toBeCloseTo(1.3, 12);
  });
});
