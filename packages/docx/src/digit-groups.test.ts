import { describe, it, expect } from 'vitest';
import { digitSlices } from './line-layout.js';
import type { RtlNumbers } from './line-breaker/text-runs.js';

// ECMA-376 RTL number handling relies on UAX#9. In an AN-classified Arabic run
// the renderer splits a token into European-digit groups + separators so the
// per-line bidi pass can reorder a date right-to-left (canvas only reorders
// EN-LTR within one fillText). A SINGLE common separator (CS) between two numbers
// joins them into one number (W4) and must NOT split — else a decimal is drawn
// reversed (sample-8: "1234.56" came out "56.1234").
const splitDigitGroups = (text: string, lastLetter?: 'L' | 'R' | 'AL', numbers: RtlNumbers = 'parted') =>
  digitSlices(text, { lastLetter }, () => numbers).map((slice) => slice.text);

describe('digitSlices — UAX#9 W4 keeps a CS-joined number whole', () => {
  it('keeps a decimal number as one left-to-right group', () => {
    expect(splitDigitGroups('1234.56')).toEqual(['1234.56']);
  });

  it('keeps thousands + decimal grouping whole', () => {
    expect(splitDigitGroups('1,234.56')).toEqual(['1,234.56']);
  });

  it('keeps a time (colon CS) whole', () => {
    expect(splitDigitGroups('12:34')).toEqual(['12:34']);
  });

  it('splits a slash date for RTL reorder, as Word does (WORD_RTL_DIGITS)', () => {
    expect(splitDigitGroups('1/2/2020')).toEqual(['1', '/', '2', '/', '2020']);
  });

  it('still splits a hyphen date (ES is not CS for AN digits) for RTL reorder', () => {
    expect(splitDigitGroups('28-02-2026')).toEqual(['28', '-', '02', '-', '2026']);
  });

  it('splits at a CS that is not flanked by digits on both sides', () => {
    // Trailing dot (sentence period after a number): not between two digits.
    expect(splitDigitGroups('1234.')).toEqual(['1234', '.']);
    // Leading separator.
    expect(splitDigitGroups('.5')).toEqual(['.', '5']);
  });

  it('leaves pure non-digit / pure-digit tokens untouched', () => {
    expect(splitDigitGroups('USD')).toEqual(['USD']);
    expect(splitDigitGroups('99')).toEqual(['99']);
    expect(splitDigitGroups('')).toEqual(['']);
  });

  it('keeps digits after a Latin letter with that letter (WORD_RTL_DIGITS)', () => {
    expect(splitDigitGroups('ISO27001/2013')).toEqual(['ISO27001/2013']);
    expect(splitDigitGroups('28-02-2026', 'L')).toEqual(['28-02-2026']);
    expect(splitDigitGroups('a1\u06282')).toEqual(['a1\u0628', '2']);
  });

  it('parts Arabic-Indic numbers at a slash, and joins at it under another language', () => {
    expect(splitDigitGroups('\u0661/\u0662')).toEqual(['\u0661', '/', '\u0662']);
    expect(splitDigitGroups('1/2/2020', undefined, 'arabic')).toEqual(['1/2/2020']);
    expect(splitDigitGroups('12-34', undefined, 'arabic')).toEqual(['12', '-', '34']);
    expect(splitDigitGroups('12-34', undefined, 'european')).toEqual(['12-34']);
  });

  it('parts at a slash formatted apart from its numbers, not beside a letter', () => {
    const arabic = (text: string) => digitSlices(text, {}, () => 'parted').map((slice) => slice.arabic);
    expect(arabic('/')).toEqual([true]);
    expect(arabic('\u0628/\u0628')).toEqual([false]);
  });
});
