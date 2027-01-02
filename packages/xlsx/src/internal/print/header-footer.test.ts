import { describe, expect, it } from 'vitest';
import type { RunFont } from '../../types.js';
import {
  clockFacts, headerFooterOfPage, headerFooterSections, printedPageNumber, type HeaderFooterOptions, type PageFacts,
} from './header-footer.js';

const FACTS: PageFacts = {
  page: 1, pages: 12, sheet: 'Data & more', file: 'book.xlsx', path: '/tmp/', date: '2027-01-02', time: '08:30',
};
const OPTIONS: HeaderFooterOptions = { font: { name: 'Calibri', size: 11 } };
const sections = (text: string, facts: Partial<PageFacts> = {}, options: Partial<HeaderFooterOptions> = {}) =>
  headerFooterSections(text, { ...FACTS, ...facts }, { ...OPTIONS, ...options });
const texts = (text: string, facts?: Partial<PageFacts>) => {
  const { left, center, right } = sections(text, facts);
  return [left, center, right].map((runs) => runs.map((run) => run.text).join(''));
};
/** Each run of the left section with what differs from the plain format. */
const formats = (text: string, options?: Partial<HeaderFooterOptions>) =>
  sections(`&L${text}`, {}, options).left.map((run) => {
    const { bold, italic, underline, strike, name, size, ...rest } = run.font as RunFont;
    const on = Object.entries({ bold, italic, underline, strike }).filter(([, value]) => value);
    return [run.text, {
      ...Object.fromEntries(on), ...(name === 'Calibri' ? {} : { name }), ...(size === 11 ? {} : { size }),
      ...Object.fromEntries(Object.entries(rest).filter(([, value]) => value !== undefined)),
    }];
  });

describe('sections', () => {
  it('joins what belongs to one', () => {
    expect(texts('&LA&CD&RG&LB&CE&RH')).toEqual(['AB', 'DE', 'GH']);
    expect(texts('&Rright')).toEqual(['', '', 'right']);
    expect(texts('')).toEqual(['', '', '']);
  });
  it('puts a text before the first code in the centre', () => {
    expect(texts('mid&Lleft')).toEqual(['left', 'mid', '']);
  });
  it('begins each without a format', () => {
    const { left, right } = sections('&L&B&20&KFF0000a&Rb&Lc');
    expect(left.map(({ font }) => [font?.bold, font?.size, font?.color])).toEqual([[true, 20, 'FF0000'], [false, 11, undefined]]);
    expect(right[0].font).toMatchObject({ bold: false, size: 11 });
  });
});

describe('values', () => {
  it('stand for facts of the page', () => {
    expect(texts('&L&A|&Z&F&CPage &P of &N&R&D &T')).toEqual(
      ['Data & more|/tmp/book.xlsx', 'Page 1 of 12', '2027-01-02 08:30']);
    expect(texts('&LA&&B&&&A')[0]).toBe('A&B&Data & more');
  });
  it('take date and time from a clock that is given', () => {
    expect(clockFacts(new Date('2027-01-02T23:04:59+09:00'))).toEqual({ date: '2027-01-02', time: '14:04' });
  });
  it('offset the page number', () => {
    expect(texts('&L&P-5|&P+10|&P+|&P-&N|&P5|&P +3')[0]).toBe('-4|11|1+|1-12|15|1 +3');
    expect(texts('&L&N+2|&n-20')[0]).toBe('14|-8');
  });
  it('drops codes that mean nothing here and keeps the text', () => {
    expect(texts('&La&Hb&Oc&Qd&Kzz&"e&😀f&')[0]).toBe('abcdzzef');
  });
  it('mark the place of a picture', () => {
    expect(sections('&La&Gb').left.map(({ text, picture }) => [text, picture])).toEqual(
      [['a', undefined], ['', true], ['b', undefined]]);
  });
  it('end after 32,767 characters', () => {
    expect(texts(`&L${'a'.repeat(32_765)}b&Rc`)).toEqual(['a'.repeat(32_765), '', '']);
  });
  it('keeps line feeds', () => {
    expect(texts('&La\r\nb\nc\rd')[0]).toBe('a\nb\nc\nd');
  });
});

describe('formats', () => {
  it('take a font with its type', () => {
    expect(formats('&"Arial,Bold Italic"a&"-,Regular"b&"Times New Roman"c&"-,Gras"d&"A, B,Bold"e')).toEqual([
      ['a', { name: 'Arial', bold: true, italic: true }], ['b', { name: 'Arial' }], ['c', { name: 'Times New Roman' }],
      ['d', { name: 'Times New Roman' }], ['e', { name: 'A' }],
    ]);
  });
  it('take a size', () => {
    expect(formats('&8a&18 b&0c&410d')).toEqual([['a', { size: 8 }], [' b', { size: 18 }], ['c', { size: 18 }], ['d', { size: 18 }]]);
  });
  it('switch on and off', () => {
    expect(formats('&Ba&Ib&Bc&Id&Se&Sf')).toEqual([
      ['a', { bold: true }], ['b', { bold: true, italic: true }], ['c', { italic: true }], ['d', {}], ['e', { strike: true }], ['f', {}],
    ]);
  });
  it('end a double underline by either code', () => {
    const double = { underline: true, underlineStyle: 'double' };
    expect(formats('&Ua&Eb&Uc&Ed&Ee&Uf&Ug')).toEqual([
      ['a', { underline: true }], ['b', double], ['c', {}], ['d', double], ['e', {}], ['f', { underline: true }], ['g', {}],
    ]);
  });
  it('let superscript and subscript replace each other', () => {
    expect(formats('&Xa&Yb&Yc')).toEqual([['a', { vertAlign: 'superscript' }], ['b', { vertAlign: 'subscript' }], ['c', {}]]);
  });
  it('take a colour, also of the theme', () => {
    const themeColors = { '01+000': '#000000', '07-037': '#123456' };
    expect(formats('&K00FF7Fa&K01+000b&K07-037c', { themeColors })).toEqual([
      ['a', { color: '00FF7F' }], ['b', { color: '#000000' }], ['c', { color: '#123456' }],
    ]);
    expect(formats('&K00FF7Fa&K01+000b')[1]).toEqual(['b', {}]);
  });
});

describe('pages', () => {
  const settings = {
    oddHeader: 'odd', oddFooter: 'odd foot', evenHeader: 'even', firstHeader: 'first', firstFooter: 'first foot',
  };
  it('use the odd texts unless the sheet sets others apart', () => {
    expect([0, 1].map((page) => headerFooterOfPage(settings, page, page + 1).header)).toEqual(['odd', 'odd']);
    const apart = { ...settings, differentFirst: true, differentOddEven: true };
    expect([0, 1, 2].map((page) => headerFooterOfPage(apart, page, page + 1))).toEqual([
      { header: 'first', footer: 'first foot', pages: 'FIRST' }, { header: 'even', footer: undefined, pages: 'EVEN' },
      { header: 'odd', footer: 'odd foot', pages: '' },
    ]);
    // By the place in all that is printed: the second page of a sheet may be the third.
    expect([3, 4].map((sheetOfPaper) => headerFooterOfPage(apart, 1, sheetOfPaper).header)).toEqual(['odd', 'even']);
  });
  it('are numbered from the first number of the sheet if it is used', () => {
    expect(printedPageNumber({ firstPageNumber: 7 }, 2)).toBe(3);
    expect(printedPageNumber(undefined, 2, 5)).toBe(7);
    expect(printedPageNumber({ firstPageNumber: 7, useFirstPageNumber: true }, 2, 5)).toBe(9);
    expect(printedPageNumber({ firstPageNumber: 4294967294, useFirstPageNumber: true }, 1)).toBe(-1);
  });
});
