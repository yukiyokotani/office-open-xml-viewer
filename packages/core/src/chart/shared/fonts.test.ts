import { describe, expect, it } from 'vitest';
import { chartFaceList, chartFallbackFontStack, chartFontSubstitute } from './fonts.js';

describe('chart font substitutions', () => {
  it('inserts a loaded substitute after the authored face; the fallback names no family', () => {
    const chart = { fontSubstitutions: { calibri: 'Carlito', 'brand face': 'Brand Served' } };
    expect(chartFaceList('Brand Face', chart)).toBe('"Brand Face", "Brand Served"');
    expect(chartFaceList('Calibri', chart)).toBe('"Calibri", "Carlito"');
    expect(chartFallbackFontStack(chart)).toBe('sans-serif');
    expect(chartFallbackFontStack()).toBe('sans-serif');
  });

  it('never resolves a document face through the object prototype', () => {
    const chart = { fontSubstitutions: { calibri: 'Carlito' } };
    for (const face of ['constructor', 'toString', 'hasOwnProperty', '__proto__', 'valueOf']) {
      expect(chartFontSubstitute(chart, face)).toBeUndefined();
      expect(chartFaceList(face, chart)).toBe(`"${face}"`);
    }
  });

  it('ignores non-string values', () => {
    const chart = { fontSubstitutions: { odd: 42 } as unknown as Record<string, string> };
    expect(chartFontSubstitute(chart, 'Odd')).toBeUndefined();
  });
});
