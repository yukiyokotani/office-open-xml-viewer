import { describe, it, expect } from 'vitest';
import { formatExcelDateTime } from './excel-number-format';
import { formatLocalizedExcelBuiltinDate, localizedExcelBuiltinDateTexts } from './chart/chart-number-format';
import { chartPaintTexts } from './fonts/chart-paint-texts';
import { utcDateToExcelSerial } from './excel-date';

// #2347: the shared date formatter (cells and chart labels in every format).
const SERIAL = utcDateToExcelSerial(new Date(Date.UTC(2026, 10, 25, 13, 5, 0)));

describe('system date/time sections and built-in 22 (#2347)', () => {
  it('formats [$-F800] / [$-F400] sections with the regional format', () => {
    expect(formatExcelDateTime(SERIAL, '[$-F800]dddd, mmmm dd, yyyy', false, 'de-DE')).toBe('Mittwoch, 25. November 2026');
    expect(formatExcelDateTime(SERIAL, '[$-F400]h:mm:ss AM/PM', false, 'de-DE')).toBe('13:05:00');
    // A full LCID with sort/calendar bits keeps the low-16-bit LANGID.
    expect(formatExcelDateTime(SERIAL, '[$-1F800]dddd, mmmm dd, yyyy', false, 'de-DE')).toBe('Mittwoch, 25. November 2026');
    expect(formatExcelDateTime(SERIAL, '[$-F800]dddd, mmmm dd, yyyy', false, 'en-US')).toBe('Wednesday, November 25, 2026');
    expect(formatExcelDateTime(SERIAL, '[$-F400]h:mm:ss AM/PM', false, 'en-US-u-hc-h23')).toBe('1:05:00 PM');
  });

  it('formats built-ins 14 and 22 and nothing else', () => {
    expect(formatLocalizedExcelBuiltinDate(14, SERIAL, false, 'fr-FR')).toBe('25/11/2026');
    expect(formatLocalizedExcelBuiltinDate(22, SERIAL, false, 'fr-FR')).toBe('25/11/2026 13:05');
    expect(formatLocalizedExcelBuiltinDate(22, SERIAL, false, 'en-US')).toBe('11/25/2026 13:05');
    expect(formatLocalizedExcelBuiltinDate(20, SERIAL, false, 'fr-FR')).toBeUndefined();
    expect(localizedExcelBuiltinDateTexts(20, 'fr-FR')).toBeUndefined();
  });

  it('chart font demand covers built-in 22 categories and system sections', () => {
    const texts = chartPaintTexts({ series: [{ catFormatBuiltinId: 22 }], catAxisFormatCode: '[$-F800]dddd, mmmm dd, yyyy' }, 'fr-FR');
    expect(texts).not.toBe('all');
    const joined = (texts as readonly string[]).join('');
    expect(joined).toContain(':');
    expect(joined).toContain('mercredi');
    expect(chartPaintTexts({ catAxisFormatCode: '[$-F400]h:mm:ss AM/PM' }, 'ar-EG')).toBe('all');
  });
});
