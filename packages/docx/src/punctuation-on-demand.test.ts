import { describe, expect, it } from 'vitest';
import { wordJustifiedPunctuationCompressionAdmits, wordJustifiedPunctuationOnDemand } from './layout/line-compatibility.js';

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

});
