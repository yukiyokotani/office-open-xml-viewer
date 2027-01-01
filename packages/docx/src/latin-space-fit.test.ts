import { describe, expect, it } from 'vitest';
import { createCanvasFontRoute } from '@silurus/ooxml-core';
import { DEFAULT_KINSOKU_RULES } from '@silurus/ooxml-core';
import { createFontResolver } from './layout/font-service.js';
import { createTextLayoutService } from './layout/text.js';
import {
  layoutLines, type LayoutImageSeg, type LayoutMathSeg, type LayoutSeg, type LayoutTabSeg, type LayoutTextSeg,
} from './line-layout.js';

const route = createCanvasFontRoute('Synthetic Latin', 'registered');

function context(pairs: Readonly<Record<string, number>> = {}): CanvasRenderingContext2D {
  return {
    font: '10px Synthetic Latin', letterSpacing: '0px', fontKerning: 'auto',
    measureText(text: string) {
      const width = [...text].reduce((sum, char, index, chars) =>
        sum + (char === ' ' ? 4 : 2) + (pairs[chars[index - 1] + char] ?? 0), 0);
      return { width, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
        actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

function word(text: string, ratio = 0.4, enabled = true): LayoutTextSeg {
  return {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 10, color: null, fontFamily: 'Synthetic Latin', fontRoute: route,
    vertAlign: null, measuredWidth: 0,
    latinSpaceFloorRatio: ratio / 2,
    latinSpaceCompressionEligible: enabled ? true : undefined,
  };
}

function lay(words: LayoutTextSeg[], width: number) {
  return layoutLines(context(), words, width, 0, 1);
}

describe('selected-face Latin inter-word space fit', () => {
  it('admits one and two-gap first-fit boundaries and conserves retained widths', () => {
    const one = lay([word('A '), word('B')], 6);
    expect(one).toHaveLength(1);
    expect((one[0]!.segments[0] as LayoutTextSeg).measuredWidth).toBe(4);
    expect(one[0]!.segments.reduce((sum, segment) => sum + segment.measuredWidth, 0)).toBe(6);

    const two = lay([word('A '), word('B '), word('C')], 10);
    expect(two).toHaveLength(1);
    expect(two[0]!.segments.map((segment) => segment.measuredWidth)).toEqual([4, 4, 2]);
    expect(two[0]!.segments.reduce((sum, segment) => sum + segment.measuredWidth, 0)).toBe(10);
    expect(lay([word('A '), word('B')], 5.9)).toHaveLength(2);
  });

  it('preserves natural spaces when compression is disabled or below the floor', () => {
    expect(lay([word('A ', 0.4, false), word('B', 0.4, false)], 6)).toHaveLength(2);
    expect(lay([word('A ', 1), word('B', 1)], 6)).toHaveLength(2);
  });

  it('gives way only for the word that crosses the line end', () => {
    // 2 px letters and 4 px spaces that give 2: `A B C D` is 20 px, ` E` 6 px,
    // and the four spaces have 8 px.
    const texts = (width: number, last: LayoutTextSeg[] = [word('E')]) =>
      lay([word('A '), word('B '), word('C '), word('D '), ...last], width)
        .map((line) => line.segments.map((segment) => 'text' in segment ? segment.text : '').join(''));
    expect(texts(20)).toEqual(['A B C D E']);
    expect(texts(19.9)).toEqual(['A B C D ', 'E']);
    // A word in two runs is one word.
    expect(texts(20, [word('E'), { ...word('F'), joinPrev: true }])).toEqual(['A B C D EF']);
    expect(texts(19.9, [word('E'), { ...word('F'), joinPrev: true }])).toEqual(['A B C D ', 'EF']);
    // The spaces before the word do not count, in one run or in two.
    expect(texts(22, [word(' '), word('E')])).toEqual(['A B C D  E']);
  });

  it('gives each space of a mixed-face line its own floor', () => {
    // Floors 2 and 3 leave the two 4 px spaces 2 and 1.
    const line = (width: number, second: Partial<LayoutTextSeg> = {}) => lay([word('A '),
      { ...word('B '), fontRoute: createCanvasFontRoute('Other', 'registered'), fontSize: 15, bold: true, ...second },
      word('C')], width);
    expect(line(11)).toHaveLength(1);
    expect(line(11)[0]!.segments.map((segment) => segment.measuredWidth)).toEqual([4, 5, 2]);
    // Both keep 0.75 of their room.
    expect(line(12.5)[0]!.segments.map((segment) => segment.measuredWidth)).toEqual([4.75, 5.75, 2]);
    expect(line(10.9)).toHaveLength(2);
    // A space without a floor gives nothing.
    expect(line(11, { latinSpaceCompressionEligible: undefined })).toHaveLength(2);
  });

  it('narrows every space of a run of spaces, in one run or in several', () => {
    expect(lay([word('A'), word(' '), word('B')], 6)).toHaveLength(1);
    // Two 4 px spaces give 2 each: 12 px of text fit in 8.
    for (const spaced of [[word('A  ')], [word('A '), word(' ')], [word('A'), word('  ')],
      [word('A '), { ...word(' '), color: 'FF0000', joinPrev: true as const }]]) {
      expect(lay([...spaced, word('B')], 8)).toHaveLength(1);
      expect(lay([...spaced, word('B')], 7.9)).toHaveLength(2);
    }
    // A gap of two spaces gives as much per space as one of a single space.
    const [line] = lay([word('A  '), word('B '), word('C')], 15);
    expect(line!.segments.map((segment) => segment.measuredWidth)).toEqual([8, 5, 2]);
  });

  it('gives nothing for the spaces that end the line', () => {
    // At 7, "A B" needs 1 of the first space, at 8 none; the spaces after it hang.
    for (const tail of [[word('B  ')], [word('B '), { ...word(' '), joinPrev: true as const }]]) for (const width of [7, 8, 9]) {
      const lines = lay([word('A '), ...tail, word('CCC')], width);
      expect(lines).toHaveLength(2);
      expect(lines[0]!.segments[0]!.measuredWidth).toBe(width === 7 ? 5 : 6);
      expect(lines[0]!.segments.slice(1).reduce((sum, segment) => sum + segment.measuredWidth, 0)).toBe(10);
    }
  });

  it('fits a word whose halves differ in face as one unit', () => {
    const half = { ...word('C'), fontRoute: createCanvasFontRoute('Other', 'registered'), joinPrev: true as const };
    const texts = (width: number) => lay([word('A '), word('B'), half], width)
      .map((line) => line.segments.map((segment) => (segment as LayoutTextSeg).text));
    expect(texts(8)).toEqual([['A ', 'B', 'C']]);
    expect(texts(7.9)).toEqual([['A '], ['B', 'C']]);
  });

  it('narrows the spaces of a justified line alike', () => {
    const justified = (width: number) => layoutLines(context(), ['A ', 'B ', 'C ', 'D'].map((text) => word(text)),
      width, 0, 1, [], undefined, {}, 0, undefined, undefined, 36, 0, false, true);
    expect(justified(16)[0]!.segments.map((segment) => segment.measuredWidth)).toEqual([4 + 2 / 3, 4 + 2 / 3, 4 + 2 / 3, 2]
      .map((width) => expect.closeTo(width, 9)));
    expect(justified(13.9)).toHaveLength(2);
  });

  it('moves an opener with the mixed-face unit that ends a space-fitted line', () => {
    // "A (" is admitted by narrowing its space; a unit of another face then
    // ends the line, and the opener (§17.3.1.16) moves down with it.
    const other = { ...word('B'), fontRoute: createCanvasFontRoute('Other', 'registered') };
    const lines = lay([word('A '), word('('), other], 7);
    expect(lines.map((line) => line.segments.map((segment) => (segment as LayoutTextSeg).text).join('')))
      .toEqual(['A ', '(B']);
    // The space gave up 1 for the opener only.
    expect(lines[0]!.segments[0]!.measuredWidth).toBe(6);
  });

  it('keeps on a retracted line the compression its last word needed', () => {
    // At 27, "bb" needs 1 of the three spaces before it and "(" 7 of four;
    // "(" then moves down with the unit of another face.
    const other = { ...word('Z'), fontRoute: createCanvasFontRoute('Other', 'registered') };
    const lines = lay([word('aa '), word('aa '), word('aa '), word('bb '), word('('), other], 27);
    expect(lines.map((line) => line.segments.map((segment) => (segment as LayoutTextSeg).text)))
      .toEqual([['aa ', 'aa ', 'aa ', 'bb '], ['(', 'Z']]);
    const widths = lines[0]!.segments.map((segment) => segment.measuredWidth);
    for (const width of widths.slice(0, 3)) expect(width).toBeCloseTo(8 - 1 / 3, 9);
    expect(widths[3]).toBe(8);
  });

  it('counts per gap the room a kerned pair with the next word leaves its space', () => {
    // xAvg/2 = 2: the space before a V kerned by 1.5 can give up 0.5, the
    // other 2. The pair of a V and its own space narrows the V.
    const pairs: Readonly<Record<string, number>> = { ' V': -1.5, 'V ': -1 };
    const measured = context(pairs);
    const textLayoutService = createTextLayoutService({ fonts: createFontResolver([]), measurer: {
      fingerprint: 'synthetic-pairs',
      measure: ({ text }) => ({ advancePt: measured.measureText(text).width, ascentPt: 8, descentPt: 2 }),
    } });
    const family = 'Synthetic Latin';
    const words = () => ['A ', 'V ', 'B'].map((text, index): LayoutTextSeg => ({
      ...word(text), script: 'ascii', textLayoutService, sourceRunIndex: 0,
      textShapeRequest: {
        text, fontSizePt: 10, kerning: true, substituteContext: { text: 'A V B', offset: index * 2 },
        fonts: { ascii: family, highAnsi: family, eastAsia: family, complexScript: family },
      },
    }));
    const widths = (width: number) => layoutLines(measured, words(), width, 0, 1)
      .map((line) => line.segments.map((segment) => segment.measuredWidth));
    // Natural: A 2 + 4, V -1.5 + 2 - 1 + 4, B 2.
    expect(widths(11.5)).toEqual([[6, 3.5, 2]]);
    // Full room 2.5. The space before the B gives way alone until both have
    // the same room left, then both give the same amount.
    expect(widths(9)).toEqual([[5.5, 1.5, 2]]);
    expect(widths(10.25)).toEqual([[6, 2.25, 2]]);
    expect(widths(9.25)).toEqual([[5.625, 1.625, 2]]);
    expect(widths(8.9)).toHaveLength(2);
  });

  it('lets the spaces take what a hanging final mark leaves', () => {
    const marked = (width: number, hang = true) => layoutLines(context(),
      ['A ', 'B, ', 'C'].map((text) => ({ ...word(text), script: 'ascii' as const })), width, 0, 1, [], undefined, {}, 0, DEFAULT_KINSOKU_RULES, undefined, 36, width, false, false, false,
      undefined, 'bounded', undefined, hang);
    const first = (width: number, hang?: boolean) => marked(width, hang)[0]!.segments
      .map((segment) => [(segment as LayoutTextSeg).text, segment.measuredWidth]);
    // A 2 + 4, B 2, mark 2: the space gives up to 2.
    expect(first(8)).toEqual([['A ', 4], ['B, ', 8]]);
    // From here the mark hangs and the space takes the rest.
    expect(first(7)).toEqual([['A ', 5], ['B, ', 8]]);
    expect(first(6)).toEqual([['A ', 4], ['B, ', 8]]);
    expect(first(5.9)).toEqual([['A ', 6]]);
    expect(first(7, false)).toEqual([['A ', 6]]);
  });

  it('keeps a mark that ends the paragraph inside beside spaces it may narrow', () => {
    const first = (texts: string[], width: number, ratio?: number, enabled?: boolean) => layoutLines(context(),
      texts.map((text) => text === '\n' ? { lineBreak: true as const, fontSize: 10, measuredWidth: 0 }
        : { ...word(text, ratio, enabled), script: 'ascii' as const }), width, 0, 1, [], undefined, {}, 0,
      DEFAULT_KINSOKU_RULES, undefined, 36, width, false, false, false, undefined, 'bounded', undefined, true)[0]!
      .segments.map((segment) => (segment as LayoutTextSeg).text);
    // A 2 + 4, B 2, mark 2: down to 8 the space takes the overflow.
    expect(first(['A ', 'B,'], 8)).toEqual(['A ', 'B,']);
    expect(first(['A ', 'B,'], 7)).toEqual(['A ']);
    expect(first(['A ', 'B, ', 'C'], 7)).toEqual(['A ', 'B, ']);
    // A space after the mark still ends the paragraph; a line break does not.
    expect(first(['A ', 'B, '], 7)).toEqual(['A ']);
    expect(first(['A ', 'B,', '\n'], 7)).toEqual(['A ', 'B,']);
    // The same where the space is at its floor.
    expect(first(['A ', 'B,'], 9, 1)).toEqual(['A ']);
    expect(first(['A ', 'B, ', 'C'], 9, 1)).toEqual(['A ', 'B, ']);
    // Without the rule the mark hangs there, and so does it beside no space.
    expect(first(['A ', 'B,'], 9, 1, false)).toEqual(['A ', 'B,']);
    expect(first(['BB,'], 5, 1)).toEqual(['BB,']);
  });

  it('cuts a word wider than its line without the space that ends it', () => {
    // 2 px letters and a 4 px space: `AAAA` is 8 px.
    const lines = (words: LayoutTextSeg[], width: number) => lay(words, width)
      .map((line) => line.segments.map((segment) => [(segment as LayoutTextSeg).text, segment.measuredWidth]));
    const sources = (...words: LayoutTextSeg[]) =>
      words.map((segment, segIndex) => ({ ...segment, src: { segIndex, charOffset: 0 } }));
    expect(lines(sources(word('AAAA '), word('B')), 7)).toEqual([[['AAA', 6]], [['A ', 5], ['B', 2]]]);
    expect(lines(sources(word('AAAA '), word('B')), 4)).toEqual([[['AA', 4]], [['AA ', 8]], [['B', 2]]]);
    // A word joined to the text before it is cut at another place.
    const joined = { ...word('AAA '), joinPrev: true, hardJoinPrev: true as const };
    expect(lines(sources(word('A'), joined, word('B')), 7)).toEqual([[['A', 2], ['AA', 4]], [['A ', 5], ['B', 2]]]);
    expect(lines(sources(word('A'), joined, word('B')), 4)).toEqual([[['A', 2], ['A', 2]], [['AA ', 8]], [['B', 2]]]);
    // So is one behind a space that may narrow.
    expect(lines(sources(word('C '), { ...joined, text: 'AAAAAA ' }, word('B')), 15))
      .toEqual([[['C ', 6], ['AAAA', 8]], [['AA ', 8], ['B', 2]]]);
    // The same facts of a line that mixes scripts (WORD_COMPRESSED_SPACE_LINE_FIT).
    const [cut] = lay(sources({ ...word('AAAA '), mixedSpaceAverageWidthRatio: 0.2 }), 7)[0]!.segments as LayoutTextSeg[];
    expect([cut!.text, cut!.mixedNaturalTrailingSpacePx, cut!.mixedNaturalTrailingSpaceCount]).toEqual(['AAA', undefined, undefined]);
  });

  describe('around other items', () => {
    const picture = {
      imagePath: 'p.png', mimeType: 'image/png', widthPt: 3, heightPt: 3, measuredWidth: 0, anchor: false,
    } as LayoutImageSeg;
    const formula: LayoutMathSeg = {
      math: true, mathResourceKey: 'm', display: false, fontSize: 10, color: null, fallbackText: 'xx',
      measuredWidth: 0, mathAscent: 0, mathDescent: 0,
    };
    const tab: LayoutTabSeg = { isTab: true, fontSize: 10, measuredWidth: 0 };
    /** The line `items` is `naturalPx` wide and gives up `roomPx`, no more. */
    const expectRoom = (items: () => LayoutSeg[], naturalPx: number, roomPx: number) => {
      const line = (widthPx: number) => layoutLines(context(), items(), widthPx, 0, 1);
      const [wide] = line(1000);
      expect(wide!.segments.reduce((sum, segment) => sum + segment.measuredWidth, 0)).toBeCloseTo(naturalPx, 6);
      const fitted = line(naturalPx - roomPx + 1e-6);
      expect(fitted).toHaveLength(1);
      expect(line(naturalPx - roomPx - 0.05)).toHaveLength(2);
      return fitted[0]!.segments.map((segment) => Math.round(segment.measuredWidth * 100) / 100);
    };
    const copy = (...items: LayoutSeg[]) => () => items.map((item) => ({ ...item }));

    it('narrows only the spaces after the last tab', () => {
      expect(expectRoom(copy(word('A '), word('B '), tab, word('C '), word('D '), word('E')), 50, 4))
        .toEqual([6, 6, 24, 4, 4, 2]);
      // The space after the tab keeps its width too.
      expect(expectRoom(copy(word('A '), tab, word(' '), word('C '), word('D')), 48, 2)).toEqual([6, 30, 4, 4, 2]);
    });

    it('keeps the spaces beside a picture or formula', () => {
      expect(expectRoom(copy(word('A '), picture, word(' '), word('B '), word('C '), word('D')), 27, 4)).toEqual([6, 3, 4, 4, 4, 2]);
      expect(expectRoom(copy(word('A'), picture, word(' '), word('B '), word('C')), 17, 2)).toEqual([2, 3, 4, 4, 2]);
      expect(expectRoom(copy(word('A '), formula, word(' '), word('B '), word('C')), 22, 2)).toEqual([6, 4, 4, 4, 2]);
    });

    it('keeps the spaces beside fitted text', () => {
      const fitted = (text: string) => ({ ...word(text), fitTextRegionIndex: 0, fitTextPerGapPx: 0 });
      expect(expectRoom(copy(word('A '), fitted('F'), word(' '), word('B '), word('C')), 20, 2)).toEqual([6, 2, 4, 4, 2]);
      expect(expectRoom(copy(word('A '), word('B '), fitted('F '), word('C')), 20, 2)).toEqual([4, 6, 6, 2]);
    });

    it('lets an anchor character pass on either side of a space', () => {
      const anchor = { ...word(''), metricOnly: true as const };
      expect(expectRoom(copy(anchor, word('A '), word('B')), 8, 2)).toEqual([0, 4, 2]);
      expect(expectRoom(copy(word('A '), anchor, word('B')), 8, 2)).toEqual([4, 0, 2]);
      expect(expectRoom(copy(word('A'), anchor, word(' '), word('B')), 8, 2)).toEqual([2, 0, 2, 2]);
    });

    it('narrows the spaces beside a right-to-left word', () => {
      const rtl = { ...word('F'), rtl: true, script: 'complexScript' as const,
        latinSpaceFloorRatio: undefined, latinSpaceCompressionEligible: undefined };
      expect(expectRoom(copy(word('A '), rtl, word(' '), word('B')), 14, 4)).toEqual([4, 2, 2, 2]);
    });

    it('gives a spaced, scaled or reduced space the floor of its own cell', () => {
      const room = (extra: Partial<LayoutTextSeg>, naturalPx: number, roomPx: number) =>
        expectRoom(copy({ ...word('A '), ...extra }, word('B')), naturalPx, roomPx);
      // Half the average cell: a quarter of the spacing goes with it, half of
      // it where balanceSingleByteDoubleByteWidth counts the spacing twice.
      room({ charSpacing: 1 }, 10, 2.75);
      room({ charSpacing: -1 }, 6, 1.25);
      room({ charSpacing: 1, balancedRunSpacingPt: 1 }, 10, 2.5);
      room({ charScale: 0.5 }, 5, 1);
      room({ vertAlign: 'super' }, 8, 2.7);
      room({ smallCaps: true }, 8, 2.4);
    });

    it('cuts such a word without the space that ends it', () => {
      const cut = (extra: Partial<LayoutTextSeg>, widthPx: number) =>
        layoutLines(context(), copy({ ...word('AAAA '), ...extra, src: { segIndex: 0, charOffset: 0 } })(), widthPx, 0, 1)
          .map((line) => line.segments.map((segment) => [(segment as LayoutTextSeg).text, segment.measuredWidth]));
      expect(cut({ charSpacing: 1 }, 11)).toEqual([[['AAA', 9]], [['A ', 8]]]);
      expect(cut({ charScale: 0.5 }, 3.5)).toEqual([[['AAA', 3]], [['A ', 3]]]);
      expect(cut({ vertAlign: 'super' }, 7)).toEqual([[['AAA', 6]], [['A ', 6]]]);
      expect(cut({ smallCaps: true }, 7)).toEqual([[['AAA', 6]], [['A ', 6]]]);
    });

    it('ends with East Asian text', () => {
      const lines = layoutLines(context(), [word('A '), word('B '), { ...word('甲'), script: 'eastAsia' as const }], 13, 0, 1);
      expect(lines[0]!.segments.map((segment) => segment.measuredWidth)).toEqual([6, 6]);
    });
  });

  it('keeps a linesAndChars grid pitch separate from the xAvg space floor', () => {
    const a = { ...word('A '), widthBalanceGridDeltaFactor: 0.5 as const };
    const b = { ...word('B'), widthBalanceGridDeltaFactor: 0.5 as const };
    const grid = { type: 'linesAndChars' as const, charSpacePt: -1, linePitchPt: 12 };
    const lines = layoutLines(context(), [a, b], 4.5, 0, 1, [], undefined, {}, 0,
      DEFAULT_KINSOKU_RULES, grid);
    expect(lines).toHaveLength(1);
    expect(lines[0]!.segments.map((segment) => segment.measuredWidth)).toEqual([3, 1.5]);
  });

  it('narrows the spaces on a linesAndChars grid as without one', () => {
    const grid = { type: 'linesAndChars' as const, charSpacePt: 0, linePitchPt: 18 };
    for (const [width, count] of [[10, 1], [9.9, 2]] as const) {
      const [plain, gridded] = [undefined, grid].map((grid) => layoutLines(context(), [word('A '), word('B '), word('C')],
        width, 0, 1, [], undefined, {}, 0, DEFAULT_KINSOKU_RULES, grid));
      expect(gridded).toHaveLength(count);
      expect(gridded!.map((line) => line.segments.map((segment) => segment.measuredWidth)))
        .toEqual(plain!.map((line) => line.segments.map((segment) => segment.measuredWidth)));
    }
  });
});
