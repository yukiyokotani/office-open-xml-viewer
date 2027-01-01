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
  ])('%s', (section, text) => {
    expect(formatExcelDateTime(serial, section, false, 'ja-JP')).toBe(text);
  });
});
