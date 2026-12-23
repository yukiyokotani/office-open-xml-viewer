import { describe, expect, it } from 'vitest';
import { computeLineVisualOrder } from './bidi-line.js';
import { createFontResolver } from './layout/font-service.js';
import { createTextLayoutService } from './layout/text.js';
import { buildSegments, isRtlBidiLang, type LineLayoutEnvironment, type LayoutTextSeg } from './line-layout.js';
import type { DocRun } from './types.js';

// WORD_RTL_DIGITS: one Word control row per case, four faces in the four slots.
const text = createTextLayoutService({
  fonts: createFontResolver([]),
  measurer: { fingerprint: 'rtl-digits', measure: ({ text }) => ({ advancePt: [...text].length * 6, ascentPt: 9, descentPt: 2 }) },
});
const slots = { ascii: 'Ascii Face', highAnsi: 'Ansi Face', eastAsia: 'Asia Face', complexScript: 'Complex Face' };
const built = (content: string, extra: Record<string, unknown>) => buildSegments([{
  type: 'text', text: content, fontFamily: slots.ascii, fontFamilyHighAnsi: slots.highAnsi,
  fontFamilyEastAsia: slots.eastAsia, fontFamilyCs: slots.complexScript, fontSize: 10, fontSizeCs: 20,
  bold: false, boldCs: true, italic: false, underline: false, strikethrough: false, color: null, isLink: false,
  background: null, vertAlign: null, hyperlink: null, ...extra,
} as unknown as DocRun], {
  pageIndex: 0, totalPages: 1, characterGridActive: false, paragraphRtl: false,
  layoutServices: { text } as LineLayoutEnvironment['layoutServices'],
}).filter((segment): segment is LayoutTextSeg => 'text' in segment);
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

  it('leaves digits after a Latin letter in the complex-script face', () => {
    expect(segments('a1 2ب3', { rtl: true }).map(([content, face]) => [content, face])).toEqual([
      ['a1 ', 'Complex'], ['2', 'Complex'], ['ب', 'Complex'], ['3', 'Ascii'],
    ]);
  });

  it('runs a date from right to left in Arabic and from left to right in Hebrew', () => {
    const visual = (digitsAsAN: boolean) => {
      const pieces = (digitsAsAN ? ['1', '/', '2', '/', '2020'] : ['1/2/2020']).map((content) => ({ text: content, rtl: true, digitsAsAN }));
      return computeLineVisualOrder(pieces, false).order.map((index) => pieces[index]!.text).join('');
    };
    expect(visual(true)).toBe('2020/2/1');
    expect(visual(false)).toBe('1/2/2020');
  });

  it('keeps the order of digits after a Latin letter', () => {
    const visual = (content: string, baseRtl: boolean) => {
      const pieces = built(content, { rtl: true });
      return computeLineVisualOrder(pieces, baseRtl).order.map((index) => pieces[index]!.text.trim()).join('|');
    };
    for (const date of ['1/2/2020', '28-02-2026', 'B-12/34', '1/a']) {
      expect(visual(`abc ${date} \u0633`, true)).toBe(`\u0633|abc|${date}`);
      expect(visual(`abc ${date} \u0633`, false)).toBe(`abc|${date}|\u0633`);
    }
    expect(visual('\u0633 28-02-2026', true)).toBe('2026|-|02|-|28|\u0633');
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
    expect(segments('\u063312-34', { cs: true, langBidi: 'ar-SA' }).map(([content, face]) => [content, face])).toEqual([
      ['\u0633', 'Complex'], ['12', 'Complex'], ['-', 'Complex'], ['34', 'Complex'],
    ]);
  });

  it('classes digits as Arabic numbers by language', () => {
    expect(isRtlBidiLang('he-IL', true)).toBe(false);
    expect(isRtlBidiLang('ar-SA', true)).toBe(true);
    expect(isRtlBidiLang('ae-AR', true)).toBe(true);
    expect(isRtlBidiLang(undefined, true)).toBe(true);
  });
});
