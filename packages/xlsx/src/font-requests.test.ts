import { expect, it } from 'vitest';
import { xlsxCjkFallback } from './font-requests.js';
import type { ParsedWorkbook } from './types.js';

it('resolves the workbook CJK fallback from style fonts and strong script evidence', () => {
  const wb = { styles: { fonts: [{ name: 'Calibri' }] }, sharedStrings: [{ text: '漢字' }] } as ParsedWorkbook;
  expect(xlsxCjkFallback(wb, 'sc')).toBe('sc');
  // A style font's recorded charset (§18.4.1; 128 = SHIFTJIS) is evidence;
  // its name is not.
  wb.styles.fonts[0].name = 'Meiryo';
  expect(xlsxCjkFallback(wb, 'sc')).toBe('sc');
  (wb.styles.fonts[0] as { charset?: number }).charset = 128;
  expect(xlsxCjkFallback(wb, 'sc')).toBe('jp');
  const kana = { styles: { fonts: [{ name: 'Calibri' }] }, sharedStrings: [{ text: '漢字かな' }] } as ParsedWorkbook;
  expect(xlsxCjkFallback(kana, 'sc')).toBe('jp');
});
