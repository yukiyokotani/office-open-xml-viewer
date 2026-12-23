import { describe, expect, it } from 'vitest';
import { wordLineOverflowShares, wordJustifiedPunctuationCompressionAdmits, wordJustifiedPunctuationOnDemand } from './layout/line-compatibility.js';
import type { DocGridCtx, LayoutTextSeg } from './line-breaker/model.js';
import {
  latinWordContinuations,
  materializeOnDemandCompression,
  onDemandLineFacts,
  trailingLatinWordStart,
} from './line-breaker/punctuation-on-demand.js';
import { FONTS, layoutStubParagraph } from './test-support/word-space-fit.test-support.js';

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

    it('takes a trailing Latin word as one candidate cell', () => {
      // 15 cells of 10pt with one 、 (capacity 5pt), then the half-em digit
      // word 1111 (20pt). C = 4pt: N counts the word once, p is the whole
      // word: (4)(14) = 56 <= 32 (20 - 4). Per digit (N 19, p 5pt) the rule
      // would refuse: (4)(17) = 68 > 32 (5 - 4).
      const digits = `${'甲'.repeat(4)}、${'甲'.repeat(10)}1111${'甲'.repeat(6)}`;
      const lines = layoutStubParagraph({ runs: [{ ...run, text: digits }], environment, bandPt: 166, justification: 'both' });
      expect(lines[0]!.map((segment) => segment.text).join('')).toMatch(/1111$/);
      expect(width(lines[0]!)).toBeCloseTo(166, 3);
    });

    it('keeps the automatic gap before a trailing digit word inside its candidate cell', () => {
      // 62 cells, one 、 (capacity 5pt), the autoSpaceDN gap (2.5pt, a cell
      // and capacity of its own) and the digit word 1111 (20pt): N = 65 and
      // C = 7pt. With the gap in p the rule admits the word,
      // (7)(63) = 441 <= 32 (22.5 - 7) = 496; without it, it would refuse,
      // 441 > 32 (20 - 7) = 416. The grid controls with a digit unit and
      // autoSpace on match Word with the gap in p (rule description).
      const digits = `${'甲'.repeat(4)}、${'甲'.repeat(58)}1111${'甲'.repeat(6)}`;
      const lines = layoutStubParagraph({
        runs: [{ ...run, text: digits }], environment: { ...environment, autoSpaceDN: true }, bandPt: 645.5, justification: 'both',
      });
      expect(lines[0]!.map((segment) => segment.text).join('')).toMatch(/1111$/);
      expect(width(lines[0]!)).toBeCloseTo(645.5, 3);
    });

    describe('marks only this rule compresses', () => {
      // The fixture face has no such glyph: 一-em cells with the ink of a
      // centred dot and of an opening bracket.
      const face = FONTS['BIZ UDGothic|700']!;
      const em = face.unitsPerEm;
      Object.assign(face.advances, { '・': em, '（': em, '〉': em, '〗': em, '一': em });
      Object.assign(face.ink, { '・': [em * 0.4, em * 0.6], '（': [em * 0.6, em * 0.9],
        '〉': [em * 0.1, em * 0.4], '〗': [em * 0.1, em * 0.4], '一': [em * 0.05, em * 0.95] });
      const cells = (marks: Readonly<Record<number, string>>) =>
        Array.from({ length: 20 }, (_, index) => marks[index] ?? '甲').join('') + '甲'.repeat(6);
      const first = (marks: Readonly<Record<number, string>>, overflowPt: number, mode = 15, justification: 'both' | 'left' = 'both') =>
        layoutStubParagraph({
          runs: [{ ...run, text: cells(marks) }], bandPt: 200 - overflowPt, justification,
          environment: { compatibilityMode: mode, characterSpacingControl: 'compressPunctuation' },
        })[0]!.map((segment) => segment.text).join('').length;

      it.each(['・', '（', '〉'])('gives half a cell of one %s inside the line', (mark) => {
        expect(first({ 9: mark }, 5)).toBe(20);
        expect(first({ 9: mark }, 5.05)).toBe(19);
        expect(first({ 9: mark }, 1, 15, 'left')).toBe(19);
      });

      it('gives nothing of a 〗', () => {
        expect(first({ 9: '〗' }, 0.5)).toBe(19);
      });

      it('gives half as much of a ・ that starts the line, and nothing of a （', () => {
        expect(first({ 0: '・' }, 2.5)).toBe(20);
        expect(first({ 0: '・' }, 2.55)).toBe(19);
        expect(first({ 0: '（' }, 0.5)).toBe(19);
      });

      it('shares the overflow with the other marks of the line', () => {
        // Word: C up to 7.5pt for two marks, 8.5pt for four.
        const pairs: Readonly<Record<number, string>>[] = [{ 4: '・', 10: '、' }, { 9: '・', 10: '・' }, { 4: '（', 10: '・' }];
        for (const marks of pairs) {
          expect(first(marks, 7.5)).toBe(20);
          expect(first(marks, 8.5)).toBe(19);
        }
        expect(first({ 3: '・', 7: '・', 11: '・', 15: '・' }, 8.5)).toBe(20);
        expect(first({ 3: '・', 7: '・', 11: '・', 15: '・' }, 9)).toBe(19);
      });
    });

    it('leaves left-aligned paragraphs to their full cells', () => {
      expect(layout(219, 'left').length).toBeGreaterThan(1);
    });
  });

  describe('line facts', () => {
    const seg = (text: string, extra: Partial<LayoutTextSeg> = {}) =>
      ({ text, measuredWidth: 0, ...extra }) as unknown as LayoutTextSeg;
    const mark = (extra: Partial<LayoutTextSeg> = {}) =>
      seg('、', { punctuationCompressionCapacities: [{ end: 1, adjustmentPt: -5 }], ...extra });

    it('counts a Latin word as one cell and makes it the candidate cell', () => {
      expect(latinWordContinuations('甲1000×1414ab')).toBe(3 + 5);
      expect(trailingLatinWordStart('甲甲1000')).toBe(2);
      expect(trailingLatinWordStart('甲1000甲')).toBeUndefined();
      // 甲, 、 and the four-digit word: three cells.
      expect(onDemandLineFacts([seg('甲'), mark(), seg('1000')], 1, undefined).cells).toBe(3);
    });

    it('adds half of the linesAndChars delta to each mark', () => {
      const narrowed = { type: 'linesAndChars', charSpacePt: -0.8 } as DocGridCtx;
      const widened = { type: 'linesAndChars', charSpacePt: 1.6 } as DocGridCtx;
      expect(onDemandLineFacts([seg('甲'), mark()], 1, undefined).capacity).toBeCloseTo(5, 9);
      expect(onDemandLineFacts([seg('甲'), mark()], 1, narrowed).capacity).toBeCloseTo(4.6, 9);
      expect(onDemandLineFacts([seg('甲'), mark()], 1, widened).capacity).toBeCloseTo(5.8, 9);
    });

    it('counts an automatic East Asian/Latin gap as a cell the overflow may close', () => {
      const line = () => [seg('甲'), mark(), seg('1000', { autoSpaceBeforePt: 2.5, measuredWidth: 22.5 })];
      expect(onDemandLineFacts(line(), 1, undefined)).toEqual({ capacity: 7.5, marks: 1, cells: 4, gaps: 2.5 });
      // At a line start the gap does not exist.
      expect(onDemandLineFacts([seg('1000', { autoSpaceBeforePt: 2.5 })], 1, undefined).capacity).toBe(0);
      const items = line();
      expect(materializeOnDemandCompression(items, 3, 1, undefined).removedPx).toBeCloseTo(3, 9);
      expect(items[2]!.autoSpaceLeadingPx).toBeCloseTo(1.5, 9);
      expect(items[2]!.measuredWidth).toBeCloseTo(21.5, 9);
      expect(items[1]!.punctuationCompressions).toEqual([{ end: 1, adjustmentPt: -2 }]);
    });

    it('closes the blank before a mark, which moves over the segment before it', () => {
      const dot = (text: string, end: number) =>
        seg(text, { measuredWidth: 10 * text.length, punctuationCompressionCapacities: [{ end, adjustmentPt: -5, leadingShare: 0.5 }] });
      const inside = [dot('甲・甲', 2)];
      expect(materializeOnDemandCompression(inside, 3, 1, undefined).removedPx).toBeCloseTo(3, 9);
      expect(inside[0]!.punctuationCompressions).toEqual([{ end: 1, adjustmentPt: -1.5 }, { end: 2, adjustmentPt: -1.5 }]);
      const acrossSeam = [seg('甲', { measuredWidth: 10 }), dot('・', 1)];
      expect(onDemandLineFacts(acrossSeam, 1, undefined)).toEqual({ capacity: 5, marks: 1, cells: 2, gaps: 0 });
      materializeOnDemandCompression(acrossSeam, 3, 1, undefined);
      expect(acrossSeam.map((item) => [item.measuredWidth, item.leadingWordBoundaryPx, item.punctuationCompressions])).toEqual([
        [10, undefined, undefined], [7, -1.5, [{ end: 1, adjustmentPt: -1.5 }]]]);
      const lineStart = [dot('・', 1), seg('甲', { measuredWidth: 10 })];
      expect(onDemandLineFacts(lineStart, 1, undefined)).toEqual({ capacity: 2.5, marks: 0.5, cells: 2, gaps: 0 });
      expect(materializeOnDemandCompression(lineStart, 2.5, 1, undefined).removedPx).toBeCloseTo(2.5, 9);
      expect(lineStart[0]!.punctuationCompressions).toEqual([{ end: 1, adjustmentPt: -2.5 }]);
    });

    it.each([
      // overflow, then what the end mark, the spaces, the marks and the gaps give
      [0, 0, 0, 0, 0], [2, 5, 0, 0, 0], [5, 5, 0, 0, 0],
      [6, 0, 4, 2, 0], [14, 0, 4, 10, 0],
      [15, 5, 4, 6, 0], [19, 5, 4, 10, 0], [20, 5, 4, 10, 1], [40, 5, 4, 10, 2],
    ])('shares an overflow of %f', (overflow, endMark, spaces, marks, gaps) => {
      expect(wordLineOverflowShares(overflow, { endMark: 5, spaces: 4, marks: 10, gaps: 2 }, false))
        .toEqual({ endMark, spaces, marks, gaps });
    });

    it('takes the half of a last mark that may not hang first', () => {
      const room = { endMark: 5, spaces: 4, marks: 10, gaps: 2 };
      expect(wordLineOverflowShares(6, room, true)).toEqual({ endMark: 5, spaces: 1, marks: 0, gaps: 0 });
      expect(wordLineOverflowShares(14, room, true)).toEqual({ endMark: 5, spaces: 4, marks: 5, gaps: 0 });
    });

    it('takes from the last mark, the other marks and half of the gaps in turn before mode 15', () => {
      // WORD_LINE_END_PUNCTUATION_OVERHANG: 甲、1000、 with one gap of 2.5pt.
      const given = (overflowPx: number) => {
        const items = [seg('甲'), mark(), seg('1000', { autoSpaceBeforePt: 2.5 }), mark()];
        const removed = materializeOnDemandCompression(items, overflowPx, 1, undefined, undefined, true).removedPx;
        const compressed = (item: LayoutTextSeg) => item.punctuationCompressions?.[0]?.adjustmentPt ?? 0;
        return [compressed(items[3]!), compressed(items[1]!), items[2]!.autoSpaceLeadingPx, removed];
      };
      // The last mark gives its half cell or nothing: whole for a smaller
      // overflow, and nothing where the marks inside take all of it.
      expect(given(3)).toEqual([-5, 0, undefined, 5]);
      expect(given(8)).toEqual([-5, -3, undefined, 8]);
      expect(given(11)).toEqual([-5, -5, 1.5, 11]);
      expect(given(20)).toEqual([-5, -5, 1.25, 11.25]);
    });
  });
});
