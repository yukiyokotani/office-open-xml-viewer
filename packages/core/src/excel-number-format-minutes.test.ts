import { describe, expect, it } from 'vitest';
import { formatExcelDateTime } from './excel-number-format';

describe('m as minutes (§18.8.30)', () => {
  // 2026-08-24 12:29:12
  const serial = 46258.52027777778;
  it.each([
    ['h"時"mm"分"', '12時29分'],
    ['h"時"mm"分"ss"秒"', '12時29分12秒'],
    ['mm"分"ss"秒"', '29分12秒'],
    ['h\\時m\\分', '12時29分'],
    ['[h]"時間"mm"分"', '1110204時間29分'],
    ['yyyy"年"m"月"d"日" h"時"mm"分"', '2026年8月24日 12時29分'],
    ['m"月"d"日"', '8月24日'],
    ['yyyy"s"mm"s"', '2026s08s'],
    // As Excel for Windows prints them.
    ['h d mm', '12 24 29'],
    ['h yyyy mm', '12 2026 29'],
    ['h AM/PM mm', '12 PM 29'],
    ['mm AM/PM ss', '29 PM 12'],
    ['ss:mm', '12:29'],
    ['h ss mm', '12 12 29'],
    ['h:mm mm', '12:29 08'],
    ['h mm ss mm', '12 29 12 08'],
    ['mm ss mm', '29 12 08'],
    ['m h:m', '8 12:29'],
    ['mm h', '08 12'],
    ['mm dd ss', '08 24 12'],
    ['mm yyyy ss', '08 2026 12'],
    ['[mm] mm', '66612269 08'],
    // The month of a source that names the field.
    ['h d.[MONTH2]', '12 24.08'],
    ['[MONTH] s', '8 12'],
  ])('%s', (section, text) => {
    expect(formatExcelDateTime(serial, section, false, 'ja-JP')).toBe(text);
  });

  it.each([
    ['h:mmm', '12:Aug'],
    ['h:mmmm', '12:August'],
    ['mmm:ss', 'Aug:12'],
    ['mmmm ss', 'August 12'],
  ])('a longer run names the month: %s', (section, text) => {
    expect(formatExcelDateTime(serial, section, false, 'en-US')).toBe(text);
  });
});
