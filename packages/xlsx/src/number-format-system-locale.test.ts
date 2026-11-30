import { describe, it, expect } from 'vitest';
import { utcDateToExcelSerial } from '@silurus/ooxml-core';
import { formatCellValue, numberFormatPaintTexts } from './number-format.js';
import type { Cell, Styles } from './types.js';

// #2347: built-in 22 and the system date/time tags follow the regional
// format like built-in 14; en-US keeps today's output.

function stylesOf(numFmtId: number, formatCode?: string): Styles {
  return {
    fonts: [], fills: [], borders: [], dxfs: [],
    cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId, alignH: null, alignV: null, wrapText: false }],
    numFmts: formatCode === undefined ? [] : [{ numFmtId, formatCode }],
  };
}
const cell = (n: number): Cell => ({ row: 1, col: 1, value: { type: 'number', number: n }, styleIndex: 0 });
// 2026-11-25 13:05:00 and 2026-01-05 09:07:03.
const LATE = utcDateToExcelSerial(new Date(Date.UTC(2026, 10, 25, 13, 5, 0)));
const EARLY = utcDateToExcelSerial(new Date(Date.UTC(2026, 0, 5, 9, 7, 3)));
const LONG_DATE = '[$-F800]dddd, mmmm dd, yyyy';
const TIME = '[$-F400]h:mm:ss AM/PM';

describe('locale-sensitive system formats (#2347)', () => {
  it.each([
    ['en-US', '11/25/2026 13:05', 'Wednesday, November 25, 2026', '1:05:00 PM'],
    ['fr-FR', '25/11/2026 13:05', 'mercredi 25 novembre 2026', '13:05:00'],
    ['ja-JP', '2026/11/25 13:05', '2026年11月25日水曜日', '13:05:00'],
  ])('paints built-in 22, [$-F800] and [$-F400] for %s', (locale, builtin22, longDate, time) => {
    expect(formatCellValue(cell(LATE), stylesOf(22), null, false, locale)).toBe(builtin22);
    expect(formatCellValue(cell(LATE), stylesOf(170, LONG_DATE), null, false, locale)).toBe(longDate);
    expect(formatCellValue(cell(LATE), stylesOf(171, TIME), null, false, locale)).toBe(time);
  });

  it('keeps the authored en-US code for en-US, including padded days and 12-hour time', () => {
    expect(formatCellValue(cell(EARLY), stylesOf(22), null, false, 'en-US')).toBe('1/5/2026 9:07');
    expect(formatCellValue(cell(EARLY), stylesOf(170, LONG_DATE), null, false, 'en-US')).toBe('Monday, January 05, 2026');
    expect(formatCellValue(cell(EARLY), stylesOf(171, TIME), null, false, 'en-US')).toBe('9:07:03 AM');
  });

  it('reads the newer x-sysdate / x-systime tags and leaves other locale tags alone', () => {
    expect(formatCellValue(cell(LATE), stylesOf(170, '[$-x-sysdate]dddd, mmmm dd, yyyy'), null, false, 'fr-FR'))
      .toBe('mercredi 25 novembre 2026');
    expect(formatCellValue(cell(LATE), stylesOf(171, '[$-x-systime]h:mm:ss AM/PM'), null, false, 'fr-FR'))
      .toBe('13:05:00');
    expect(formatCellValue(cell(LATE), stylesOf(172, '[$-409]h:mm:ss AM/PM'), null, false, 'fr-FR'))
      .toBe('1:05:00 PM');
  });

  it('paints # for a serial outside the date range', () => {
    expect(formatCellValue(cell(-1), stylesOf(170, LONG_DATE), null, false, 'fr-FR')).toBe('#');
    expect(formatCellValue(cell(-1), stylesOf(22), null, false, 'fr-FR')).toBe('#');
  });

  it('demands the painted system texts, complete for a Gregorian ASCII-digit locale', () => {
    const fr = numberFormatPaintTexts(stylesOf(170, LONG_DATE), 'fr-FR');
    expect(fr.complete).toBe(true);
    const frText = fr.cellXfs[0]!.join('');
    for (const name of ['mercredi', 'dimanche', 'novembre', 'août']) expect(frText).toContain(name);
    const builtin = numberFormatPaintTexts(stylesOf(22), 'fr-FR');
    expect(builtin.complete).toBe(true);
    expect(builtin.cellXfs[0]!.join('')).toContain(':');
    // Native digits / another calendar: a sample, not a proof.
    expect(numberFormatPaintTexts(stylesOf(171, TIME), 'ar-EG').complete).toBe(false);
    expect(numberFormatPaintTexts(stylesOf(170, LONG_DATE), 'th-TH-u-ca-buddhist').complete).toBe(false);
    expect(numberFormatPaintTexts(stylesOf(22), 'ar-EG').complete).toBe(false);
  });

  it('ko-KR time demand includes its day periods', () => {
    const ko = numberFormatPaintTexts(stylesOf(171, TIME), 'ko-KR');
    expect(ko.complete).toBe(true);
    const text = ko.cellXfs[0]!.join('');
    expect(text).toContain('오전');
    expect(text).toContain('오후');
  });
});
