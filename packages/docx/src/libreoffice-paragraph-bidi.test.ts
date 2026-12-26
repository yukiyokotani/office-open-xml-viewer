import { describe, expect, it } from 'vitest';
import { getDefaultBidiEngine } from '@silurus/ooxml-core';
import { resolveLevelUnits } from './bidi-line.js';
import { complexSlotSlices, paragraphBidiText } from './line-breaker/complex-slots.js';
import { layoutBodyModel } from './test-support/document-layout.test-support.js';
import type { ParagraphLayout } from './layout/types.js';
import type { BodyElement, DocParagraph, DocSettings, SectionProps } from './types';

// LIBREOFFICE_PARAGRAPH_BIDI: a model source laid out as LibreOffice does
// names no direction of runs. The expected orders and font sizes are those of
// LibreOffice 26.8.2.2 for the same paragraphs with a 12 pt Western and a
// 16 pt complex font.

type Run = DocParagraph['runs'][number];

/** Advance 0.5 em a character. */
function linearCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = (): number => Number.parseFloat(/([\d.]+)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    measureText: (text: string) => ({
      width: [...text].length * px() * 0.5,
      fontBoundingBoxAscent: px() * 0.8, fontBoundingBoxDescent: px() * 0.2,
      actualBoundingBoxAscent: px() * 0.8, actualBoundingBoxDescent: px() * 0.2,
    } as TextMetrics),
  } as unknown as CanvasRenderingContext2D;
}

/** The runs of an OpenDocument paragraph: Hebrew and Arabic letters of the
 * complex class (16 pt), the rest Western (12 pt) with the complex font in its
 * complex-script slot. */
const COMPLEX = /([\u0590-\u06ff]+(?: +(?=[\u0590-\u06ff]))?)/u;
function runs(text: string): Run[] {
  return text.split(COMPLEX).filter(Boolean).map((part) => {
    const complex = COMPLEX.test(part);
    return {
      type: 'text', text: part, bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: complex ? 16 : 12, fontSizeCs: 16, fontFamily: complex ? 'C' : 'W', fontFamilyCs: 'C',
      boldCs: false, italicCs: false, ...(complex ? { cs: true } : {}),
      color: null, isLink: false, background: null, vertAlign: null, hyperlink: null,
    } as unknown as Run;
  });
}

/** Each line as drawn from left to right: the characters in visual order, a
 * mark showing where the font size changes to 16 pt ("[") and back ("]"). */
function lines(content: readonly Run[], bidi: boolean, width = 1000, settings: object = { __libreOfficeLineBoxes: true }): string[] {
  const section = {
    pageWidth: width, pageHeight: 400, marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
    headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
  } as SectionProps;
  const paragraph = {
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: content, bidi, defaultFontSize: 12, defaultFontFamily: 'W', widowControl: false,
  } as unknown as BodyElement;
  const layout = layoutBodyModel([paragraph], section, linearCtx(), {}, settings as DocSettings);
  return layout.pages[0]!.layers.body.filter((node): node is ParagraphLayout => node.kind === 'paragraph')
    .flatMap((node) => node.lines).map((line) => {
      let drawn = '';
      let large = false;
      const texts = line.placements.filter((placement) => placement.kind === 'text')
        .sort((a, b) => a.origin.xPt - b.origin.xPt);
      for (const { text, direction, fontSizePt } of texts as unknown as { text: string; direction?: string; fontSizePt: number }[]) {
        const visual = direction === 'rtl' ? [...text].reverse().join('') : text;
        if ((fontSizePt === 16) !== large && text.trim()) {
          drawn += large ? ']' : '[';
          large = !large;
        }
        drawn += visual;
      }
      return (drawn + (large ? ']' : '')).trim();
    });
}

/** The characters alone, without the marks of the font size. */
const bare = (line: string): string => line.replace(/[[\]]/gu, '');

describe('LIBREOFFICE_PARAGRAPH_BIDI', () => {
  it.each([
    // [text, right-to-left paragraph, drawn from left to right]
    ['אב, גד', true, '[דג ,בא]'],
    ['אב, גד', false, '[דג ,בא]'],
    ['אב.', true, '[.בא]'],
    ['אב.', false, '[בא].'],
    ['1. אב', true, '[בא .1]'],
    ['1. אב', false, '1. [בא]'],
    ['אב 1,234.5 גד', true, '[דג 1,234.5 בא]'],
  ] as const)('draws %s in a paragraph of its direction (rtl %s)', (text, bidi, expected) => {
    expect(lines(runs(text), bidi)).toEqual([expected]);
  });

  it('keeps brackets and marks at the Latin text they belong to', () => {
    expect(lines(runs('14 אב (XY, z) גד.'), true)[0]!.replace(/[[\]]/g, '')).toBe('.דג )XY, z( בא 14');
    expect(lines(runs('Say אב 12, then go.'), false)[0]!.replace(/[[\]]/g, '')).toBe('Say 12 בא, then go.');
  });

  it('resolves a line with the paragraph around it', () => {
    // The comma that ends the first line stands between Hebrew letters, and
    // the one that ends the English line between English ones.
    expect(lines(runs('אבגדה, וזחטי'), false, 60)[0]).toBe('[,הדגבא ]');
    expect(lines(runs('abcdefgh, ijklmnop'), true, 60)[0]).toBe('abcdefgh,');
  });

  it('orders numbers that wrap after right-to-left text as that text does', () => {
    // LibreOffice: the numbers "5.5 77" on a line of their own part keep the
    // order of the Hebrew text before them.
    expect(lines(runs('אבגד הוזחט יכלמנס 12 5.5 77, fa'), false, 172).map((line) => bare(line).trim()))
      .toEqual(['12 סנמלכי טחזוה דגבא', '77 5.5, fa']);
  });

  it('pairs brackets across lines', () => {
    // UAX #9 N0: the pair holds Latin and Hebrew text and takes the direction
    // of the paragraph, whichever part of it stands on a line.
    const text = 'שלום לכולם (abc def ghi jkl אבגד הוז) סוף';
    for (const [bidi, expected] of [
      [true, ['abc def ghi jkl( םלוכל םולש', 'ףוס )זוה דגבא']],
      [false, ['םלוכל םולש (abc def ghi jkl', 'זוה דגבא) ףוס']],
    ] as const) expect(lines(runs(text), bidi, 200).map((line) => bare(line).trim())).toEqual(expected);
  });

  it.each([true, false])('takes a word whose mark does not fit to the next line (rtl %s)', (bidi) => {
    expect(lines(runs('אבג 123) זח'), bidi, 56).map((line) => bare(line).trim())).toEqual(['גבא', 'חז )123']);
  });

  it('orders a field as one neutral character', () => {
    const field = (value: string): Run => ({ ...runs(value)[0]!, text: value, __fieldValue: true }) as unknown as Run;
    const page = { ...runs('1')[0]!, type: 'field', fieldType: 'other', fallbackText: '7', instruction: 'X' } as unknown as Run;
    const drawn = (content: readonly Run[], bidi: boolean): string => bare(lines(content, bidi)[0]!);
    expect(drawn([...runs('Page '), page], true)).toBe('7 Page');
    expect(drawn([...runs('Page '), page, ...runs(' of')], true)).toBe('Page 7 of');
    expect(drawn([...runs('Page '), page], false)).toBe('Page 7');
    expect(drawn(runs('Page 7'), true)).toBe('Page 7');
    expect(drawn([...runs('(c) MOJ '), field('2026')], true)).toBe('2026 MOJ )c(');
    expect(drawn([...runs('MOJ '), field('5 Dec 2026')], true)).toBe('Dec 2026 5 MOJ');
    expect(drawn([...runs('אב '), field('Smith 5, Jones'), ...runs(' גד')], false)).toBe('דג Smith 5, Jones בא');
    expect(drawn([field('Smith Jones'), ...runs(' (12)')], true)).toBe(')12( Smith Jones');
  });

  it.each([
    // [before, the runs of the field (one for each font), after, left to right, right to left]
    ['Author: ', ['כהן', ', ', 'דוד'], '', 'Author: [דוד ,ןהכ]', '[דוד ,ןהכ :]Author'],
    ['Author: ', ['כהן', ' (', 'דוד', '), 5'], ' x', 'Author: [)דוד( ןהכ, ]5 x', 'Author: [)דוד( ןהכ, 5 ]x'],
    ['', ['5 (Smith) ', 'כהן'], '', '5 (Smith) [ןהכ]', '[ןהכ )]Smith[( 5]'],
    ['', ['(', 'כהן', ') ', 'לוי'], '', '([יול )ןהכ]', '[יול )ןהכ(]'],
    ['ל', ['דוד כהן'], ' abc', '[לןהכ דוד ]abc', 'abc [ןהכ דודל]'],
    ['v', ['2.5'], ' אב', undefined, '[בא 2.5]v'],
  ] as const)('orders the text of a field in pieces: %s<%s>%s', (before, field, after, ltr, rtl) => {
    const content = [...runs(before), ...field.flatMap((part) => runs(part))
      .map((run) => ({ ...run, __fieldValue: true }) as unknown as Run), ...runs(after)];
    if (ltr !== undefined) expect(lines(content, false)).toEqual([ltr]);
    if (rtl !== undefined) expect(lines(content, true)).toEqual([rtl]);
  });

  it('orders a list label by itself', () => {
    const label = (text: string): Run => ({ ...runs(text)[0]!, text, __listLabel: 'start' }) as unknown as Run;
    for (const [bidi, expected] of [[true, '3 ,12 )a'], [false, 'a) 12, 3']] as const) {
      expect(bare(lines([label('a)'), label(' '), ...runs('12, 3')], bidi)[0]!)).toBe(expected);
    }
  });

  it('keeps a symbol in its own font', () => {
    // A bullet a word processor stores as a Symbol code (LibreOffice: OpenSymbol, 12 pt).
    const [bullet] = runs('\uf0b7');
    const symbol = { ...bullet!, fontFamily: 'Symbol' } as Run;
    expect(lines([symbol, ...runs(' אב')], true)).toEqual(['[בא ]•']);
  });

  it('leaves DOCX runs their own direction (WORD_RUN_DIRECTION_ISOLATE)', () => {
    expect(lines(runs('1. אב'), true, 1000, {})).toEqual(['1. [בא]']);
  });

  it('gives every line the levels it has in the whole paragraph', () => {
    const texts = ['אב, 12 (AB, c) גד. xy 5% אב', 'مرح، 12/5 (نص) AB 7. 3 نص', 'AB, 12 אב-3 cd, 4. אב!', '12, 34. (אב) [c]'];
    for (const text of texts) for (const baseRtl of [true, false]) {
      const bidi = paragraphBidiText([{ text }], baseRtl);
      const whole = getDefaultBidiEngine().computeLevels(text, baseRtl ? 'rtl' : 'ltr').levels;
      for (let from = 0; from < text.length; from += 1) for (let to = from + 1; to <= text.length; to += 1) {
        // A line ends at a space, and never between the parts of a number.
        if ((from > 0 && text[from - 1] !== ' ') || (to < text.length && text[to - 1] !== ' ')) continue;
        const pieces = complexSlotSlices({ bidi, start: from }, 0, text.slice(from, to))
          .map(({ text: piece, start }) => ({ text: piece, bidiSpan: { levels: bidi.levels, start } }));
        const levels = resolveLevelUnits(pieces, baseRtl, 'line-level')!
          .flatMap(({ startUTF16, endUTF16, level }) => Array<number>(endUTF16 - startUTF16).fill(level));
        const expected = [...whole.slice(from, to)];
        for (let at = expected.length - 1; at >= 0 && text[from + at] === ' '; at -= 1) expected[at] = baseRtl ? 1 : 0;
        expect(levels, `${text.slice(from, to)} of ${text}, ${baseRtl}`).toEqual(expected);
      }
    }
  });
});
