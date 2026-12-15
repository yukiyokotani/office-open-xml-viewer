import { describe, expect, it } from 'vitest';
import { wordJustifiedPunctuationCompressionAdmits, wordJustifiedPunctuationOnDemand } from './layout/line-compatibility.js';
import { layoutStubParagraph } from './test-support/word-space-fit.test-support.js';

describe('WORD_MODE15_JUSTIFIED_PUNCTUATION_ON_DEMAND', () => {
  it('applies to mode-15 justified and distributed paragraphs only', () => {
    const mode15 = { characterSpacingKeepsPunctuationCells: true };
    expect(wordJustifiedPunctuationOnDemand(mode15, 'both')).toBe(true);
    expect(wordJustifiedPunctuationOnDemand(mode15, 'distribute')).toBe(true);
    expect(wordJustifiedPunctuationOnDemand(mode15, 'left')).toBe(false);
    expect(wordJustifiedPunctuationOnDemand({ characterSpacingKeepsPunctuationCells: false }, 'both')).toBe(false);
  });

  it('admits by the capacity, the candidate cell and the expansion ratio', () => {
    const base = { capacity: 20, marks: 4, cells: 20, cell: 10 };
    expect(wordJustifiedPunctuationCompressionAdmits({ ...base, overflow: 0 })).toBe(true);
    // (C/k)(N-2) <= 32 (p - C): 2 * 18 = 36 <= 32 * 2 = 64.
    expect(wordJustifiedPunctuationCompressionAdmits({ ...base, overflow: 8 })).toBe(true);
    // 2.25 * 18 = 40.5 > 32 * 1 = 32.
    expect(wordJustifiedPunctuationCompressionAdmits({ ...base, overflow: 9 })).toBe(false);
    // Over the marks' capacity, or a full candidate cell.
    expect(wordJustifiedPunctuationCompressionAdmits({ ...base, capacity: 5, overflow: 6 })).toBe(false);
    expect(wordJustifiedPunctuationCompressionAdmits({ ...base, capacity: 40, overflow: 10 })).toBe(false);
    expect(wordJustifiedPunctuationCompressionAdmits({ ...base, marks: 0, capacity: 0, overflow: 1 })).toBe(false);
    // A longer line admits less per mark.
    expect(wordJustifiedPunctuationCompressionAdmits({ ...base, cells: 40, overflow: 8 })).toBe(false);
  });


  describe('line breaking', () => {
    // The shared stub's bold BIZ UDGothic face carries hmtx advances and glyf
    // ink bounds for 甲 and 、 (a 1-em cell, half of it removable).
    const run = { ascii: 'BIZ UDGothic', eastAsia: 'BIZ UDGothic', sizePt: 10, bold: true } as const;
    const environment = { compatibilityMode: 15, characterSpacingControl: 'compressPunctuation' };
    const text = `${'甲'.repeat(4)}、${'甲'.repeat(4)}、${'甲'.repeat(12)}`;
    const layout = (bandPt: number, justification: 'both' | 'left') =>
      layoutStubParagraph({ runs: [{ ...run, text }], environment, bandPt, justification });
    const width = (line: ReturnType<typeof layout>[number]) => line.reduce((sum, segment) => sum + segment.width, 0);

    it('keeps the marks at their full cell on a line that fits', () => {
      const lines = layout(400, 'both');
      expect(lines).toHaveLength(1);
      // 22 full cells of 10pt: no mark is compressed in advance.
      expect(width(lines[0]!)).toBeCloseTo(220, 3);
    });

    it('compresses the marks when the rule admits the overflow', () => {
      // C = 1pt over 2 marks and 22 cells: (0.5)(20) = 10 <= 32 (10 - 1).
      const lines = layout(219, 'both');
      expect(lines).toHaveLength(1);
      expect(width(lines[0]!)).toBeCloseTo(219, 3);
    });

    it('wraps when the overflow exceeds the rule', () => {
      // C = 8pt: (4)(20) = 80 > 32 (10 - 8) = 64.
      const lines = layout(212, 'both');
      expect(lines.length).toBeGreaterThan(1);
      expect(width(lines[0]!)).toBeLessThanOrEqual(212 + 1e-6);
    });

    it('leaves left-aligned paragraphs to their full cells', () => {
      expect(layout(219, 'left').length).toBeGreaterThan(1);
    });
  });
});
