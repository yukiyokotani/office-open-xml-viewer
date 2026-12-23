import { describe, expect, it } from 'vitest';
import { computeLineVisualOrder } from './bidi-line.js';
import { createFontResolver } from './layout/font-service.js';
import { createTextLayoutService } from './layout/text.js';
import { buildSegments, layoutLines, rtlNumbers, type LineLayoutEnvironment, type LayoutTextSeg } from './line-layout.js';
import type { DocRun } from './types.js';

// WORD_RTL_DIGITS: one Word control row per case, four faces in the four slots.
const text = createTextLayoutService({
  fonts: createFontResolver([]),
  measurer: { fingerprint: 'rtl-digits', measure: ({ text }) => ({ advancePt: [...text].length * 6, ascentPt: 9, descentPt: 2 }) },
});
const slots = { ascii: 'Ascii Face', highAnsi: 'Ansi Face', eastAsia: 'Asia Face', complexScript: 'Complex Face' };
const run = (content: string, extra: Record<string, unknown>) => ({
  type: 'text', text: content, fontFamily: slots.ascii, fontFamilyHighAnsi: slots.highAnsi,
  fontFamilyEastAsia: slots.eastAsia, fontFamilyCs: slots.complexScript, fontSize: 10, fontSizeCs: 20,
  bold: false, boldCs: true, italic: false, underline: false, strikethrough: false, color: null, isLink: false,
  background: null, vertAlign: null, hyperlink: null, ...extra,
}) as unknown as DocRun;
const paragraph = (runs: DocRun[], paragraphRtl: boolean) => buildSegments(runs, {
  pageIndex: 0, totalPages: 5, characterGridActive: false, paragraphRtl,
  layoutServices: { text } as LineLayoutEnvironment['layoutServices'],
}).filter((segment): segment is LayoutTextSeg => 'text' in segment);
const built = (content: string, extra: Record<string, unknown>) => paragraph([run(content, extra)], false);
const context = {
  font: '10px serif', letterSpacing: '0px', fontKerning: 'auto',
  measureText: (value: string) => ({ width: value.length * 6, fontBoundingBoxAscent: 9, fontBoundingBoxDescent: 2 }),
} as unknown as CanvasRenderingContext2D;
/** The text segments of a one-line paragraph, in logical order. */
const line = (runs: DocRun[], paragraphRtl: boolean): LayoutTextSeg[] => layoutLines(
  context, paragraph(runs, paragraphRtl), 1e4, 0, 1, [], undefined, {}, 0, undefined, undefined, undefined, 0,
  paragraphRtl, false, false, undefined, 'bounded', undefined, false, false, undefined, undefined, {},
)[0]!.segments as LayoutTextSeg[];
/** Its characters from left to right. */
const drawn = (runs: DocRun[], paragraphRtl: boolean): string => {
  const pieces = line(runs, paragraphRtl);
  const { order, rtl } = computeLineVisualOrder(pieces, paragraphRtl, 'word');
  return order.map((index) => rtl[index] ? [...pieces[index]!.text].reverse().join('') : pieces[index]!.text).join('');
};
const segments = (content: string, extra: Record<string, unknown>) => built(content, extra)
  .map((segment) => [segment.text, /"(\w+) Face"/u.exec(segment.fontRoute!.familyList)![1], segment.fontSize, segment.bold]);

describe('digits of right-to-left runs', () => {
  it('takes the ascii face in the complex-script size and weight for Arabic numbers', () => {
    for (const fontSlots of [undefined, { direct: slots, theme: {}, themePresent: {} }]) {
      expect(segments('1/2 (12.5)', { rtl: true, langBidi: 'ar-SA', fontSlots })).toEqual([
        ['1', 'Ascii', 20, true], ['/', 'Complex', 20, true], ['2', 'Ascii', 20, true], [' ', 'Complex', 20, true],
        ['(', 'Complex', 20, true], ['12.5', 'Ascii', 20, true], [')', 'Complex', 20, true],
      ]);
    }
  });

  it('leaves digits after a Latin letter in the complex-script face, across formatting seams', () => {
    expect(segments('a1 2ب3', { rtl: true }).map(([content, face]) => [content, face])).toEqual([
      ['a1 ', 'Complex'], ['2ب', 'Complex'], ['3', 'Ascii'],
    ]);
    const face = (runs: DocRun[]) => paragraph(runs, true).map((segment) => [segment.text, segment.digitsAsAN === true]);
    expect(face([run('abc ', { rtl: true }), run('12', { rtl: true, boldCs: false })])).toContainEqual(['12', false]);
    expect(face([run('abc ', { cs: true }), run('12', { rtl: true })])).toContainEqual(['12', true]);
  });

  const R = { rtl: true, langBidi: 'ar-SA' }, L = { langBidi: 'ar-SA' };
  const he = { rtl: true, langBidi: 'he-IL' };
  const PHONE = '\uf028', BOX = '\uf0a8', TICK = '\uf0fe';
  const sym = (extra: Record<string, unknown>) => ({ ...extra, symbolCharacter: true });
  // Word's order of glyphs and spaces, alike in both paragraph directions
  // unless a second one is given (left-to-right paragraph).
  it.each<[string, [string, Record<string, unknown>][], string, string?]>([
    ['a w:sym and a number', [[PHONE, sym(R)], [' 011 123-4567', R]], `4567-123 011 ${PHONE}`, `${PHONE}4567-123 011 `],
    ['w:sym boxes and ranges', [[BOX, sym(R)], [' 18-25 ', R], [TICK, sym(R)], [' 26-35', R]],
      `35-26 ${TICK} 25-18 ${BOX}`, `${BOX} 25-18 ${TICK}35-26 `],
    ['a w:sym between words', [['\u0633 12 ', R], [TICK, sym(R)], [' \u0633', R]], `\u0633 ${TICK} 12 \u0633`, ` 12 \u0633${TICK}\u0633 `],
    ['a w:sym beside a number without w:rtl', [[PHONE, sym(R)], [' 011-123', L]], `${PHONE} 011-123`],
    ['a w:sym between text without w:rtl', [['abc ', L], [PHONE, sym(R)], [' 12-34', L]], `abc ${PHONE} 12-34`],
    ['adjacent w:sym', [[BOX, sym(R)], [BOX, sym(R)], [TICK, sym(R)]], `${BOX}${BOX}${TICK}`],
    ['an unmarked w:sym', [[PHONE, sym(L)], [' 011-1234567', L]], `${PHONE} 011-1234567`],
    ['the same code in w:t', [[PHONE, R], [' 011-1234567', R]], `${PHONE} 011-1234567`],
    ['a date', [['\u0633 1/2/2020 \u0633', R]], '\u0633 2020/2/1 \u0633'],
    ['a Hebrew date', [['\u05e9 28-02-2026 \u05e9', he]], '\u05e9 28-02-2026 \u05e9'],
    ['numbers divided by spaces', [['\u05e9 050 123 4567 \u05e9', he]], '\u05e9 4567 123 050 \u05e9'],
    ['numbers divided by spaces at the end', [['\u05e9 050 123 4567', he]], '4567 123 050 \u05e9'],
    ['unmarked numbers at the end', [['\u05e9 050 123 4567', L]], '4567 123 050 \u05e9'],
    ['an unmarked date and time at the end', [['\u05e9 12.5.2024 10:30', L]], '10:30 12.5.2024 \u05e9'],
    ['numbers alone', [['050 123 4567', he]], '4567 123 050'],
    ['unmarked numbers alone', [['050 123 4567', L]], '050 123 4567'],
    ['Arabic-Indic numbers', [['\u0633 \u0660\u0665 \u0661\u0662 \u0633', R]], '\u0633 \u0661\u0662 \u0660\u0665 \u0633'],
    ['an Arabic-Indic date', [['\u0633 \u0661/\u0662', R]], '\u0662/\u0661 \u0633'],
    ['numbers and signs after a Latin letter', [['abc 10% -5 +5 \u0633', R]], '\u0633 abc 10% -5 +5'],
    ['a Latin word and a date formatted apart', [['abc ', R], ['1/2/2020', { ...R, boldCs: false }]], 'abc 1/2/2020'],
    ['Latin words between Hebrew ones', [['\u05e9 abc def \u05e9', L]], '\u05e9 abc def \u05e9'],
    ['a percentage in Hebrew', [['\u05e9 10% \u05e9', he]], '\u05e9 10% \u05e9'],
    ['marked text after an unmarked word', [['abc ', L], ['12', he]], '12abc ', 'abc 12'],
    ['a marked word after an unmarked one', [['abc ', L], ['def', R]], 'defabc ', 'abc def'],
    ['an unmarked word after a marked one', [['abc ', R], ['def', L]], 'def abc', ' abcdef'],
    ['the last space of a paragraph after a Latin word', [['\u0633', R], [' abc def ', L]], ' abc def \u0633', '\u0633 abc def '],
    ['the last space of a paragraph after a number', [['\u05e9 12 ', he]], ' 12 \u05e9', '12 \u05e9 '],
    ['marked words around an unmarked one', [['\u0633 abc ', R], ['def ', L], ['ghi \u0633', R]],
      '\u0633 ghidef  abc \u0633', ' abc \u0633def \u0633 ghi'],
  ])('places %s as Word does', (_name, runs, rtl, ltr = rtl) => {
    const content = runs.map(([content, extra]) => run(content, extra));
    expect(drawn(content, true)).toBe(rtl);
    expect(drawn(content, false)).toBe(ltr);
  });

  it('lets a page number follow the paragraph whatever its run marks', () => {
    const field = (fieldType: string, instruction: string) => ({ ...run('', R), type: 'field', fieldType, instruction, fallbackText: '9' }) as unknown as DocRun;
    const pages = [run('\u0633', R), field('page', 'PAGE'), run('/', R), field('numPages', 'NUMPAGES')];
    expect(drawn(pages, false)).toBe('\u06331/5');
    expect(drawn(pages, true)).toBe('5/1\u0633');
  });

  it('gives a number and the space that is drawn apart from it a segment each on the line only', () => {
    const texts = (content: string, extra: Record<string, unknown>) => [
      built(content, extra).map((segment) => segment.text), line([run(content, extra)], false).map((segment) => segment.text)];
    expect(texts('\u05e9 12 34 \u05e9', he)).toEqual([
      ['\u05e9 ', '12 ', '34 ', '\u05e9'], ['\u05e9 ', '12', ' ', '34', ' ', '\u05e9'],
    ]);
    expect(texts('abc 12 34 ', { rtl: true })).toEqual([['abc ', '12 ', '34 '], ['abc ', '12 ', '34', ' ']]);
  });

  it('breaks no line at the slash of a date', () => {
    const breaks = (content: string) => built(content, { rtl: true }).map((segment) => [segment.text, segment.joinPrev === true]);
    expect(breaks('\u0633 28/02/2026')).toEqual([
      ['\u0633 ', false], ['28', false], ['/', true], ['02', true], ['/', true], ['2026', true],
    ]);
  });

  it('keeps the complex-script face in Hebrew and in w:cs runs', () => {
    expect(segments('1/2', { rtl: true, langBidi: 'he-IL' })).toEqual([['1/2', 'Complex', 20, true]]);
    expect(segments('12', { cs: true, langBidi: 'ar-SA' })).toEqual([['12', 'Complex', 20, true]]);
    expect(segments('\u063312-34', { cs: true, langBidi: 'ar-SA' }).map(([content, face]) => [content, face])).toEqual([['\u063312-34', 'Complex']]);
  });

  it('reads digits by language', () => {
    expect(['he-IL', 'ar-SA', undefined, 'en-US', 'ae-AR'].map(rtlNumbers))
      .toEqual(['european', 'parted', 'parted', 'arabic', 'arabic']);
  });
});
