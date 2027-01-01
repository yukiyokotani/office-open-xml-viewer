import { describe, it, expect, beforeEach, afterEach, vi } from 'vitest';
import { utcDateToExcelSerial } from '@silurus/ooxml-core';
import { cellDisplayTexts, fitGeneralNumber, formatCellValue, formatCellValueWithColor, formatGeneralNumber, indexStyleNumFmts, numberFormatPaintTexts } from './number-format.js';
import type { Cell, Styles } from './types.js';

/** Every text of a cell: its own and, for a General number, each shorter form. */
const displayForms = (...args: Parameters<typeof cellDisplayTexts>): string[] => {
  const display = cellDisplayTexts(...args);
  return [display.text, ...(display.alternates?.() ?? [])];
};

const FMT_ID = 164; // first free custom id

function styles(formatCode: string): Styles {
  return {
    fonts: [],
    fills: [],
    borders: [],
    cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: FMT_ID, alignH: null, alignV: null, wrapText: false }],
    numFmts: [{ numFmtId: FMT_ID, formatCode }],
    dxfs: [],
  };
}

function builtinStyles(numFmtId: number): Styles {
  return {
    fonts: [],
    fills: [],
    borders: [],
    cellXfs: [{
      fontId: 0,
      fillId: 0,
      borderId: 0,
      numFmtId,
      alignH: null,
      alignV: null,
      wrapText: false,
    }],
    numFmts: [],
    dxfs: [],
  };
}

function numCell(n: number): Cell {
  return { row: 1, col: 1, value: { type: 'number', number: n }, styleIndex: 0 };
}

/** Format a number with a custom format code, as Excel would render it. */
const fmt = (n: number, code: string) => formatCellValue(numCell(n), styles(code));

describe('number formats — integers & decimals', () => {
  it('plain integer', () => {
    expect(fmt(5, '0')).toBe('5');
    expect(fmt(5.6, '0')).toBe('6'); // rounds
  });
  it('fixed decimals', () => {
    expect(fmt(5, '0.00')).toBe('5.00');
    expect(fmt(5.125, '0.00')).toBe('5.13');
  });
  it('thousands separator', () => {
    expect(fmt(1234567, '#,##0')).toBe('1,234,567');
    expect(fmt(1234.5, '#,##0.0')).toBe('1,234.5');
  });
});

describe('number formats — percent', () => {
  it('scales by 100', () => {
    expect(fmt(0.5, '0%')).toBe('50%');
    expect(fmt(0.1234, '0.0%')).toBe('12.3%');
  });
});

describe('number formats — sign sections (§18.8.30)', () => {
  it('positive / negative / zero selection', () => {
    // positive;negative;zero
    expect(fmt(5, '0;(0);"-"')).toBe('5');
    expect(fmt(-5, '0;(0);"-"')).toBe('(5)');
    expect(fmt(0, '0;(0);"-"')).toBe('-');
  });
  it('negative falls back to positive section when absent', () => {
    expect(fmt(-5, '0.0')).toBe('-5.0');
  });
});

describe('number formats — literals', () => {
  it('keeps quoted literal text around the number', () => {
    expect(fmt(3, '0" units"')).toBe('3 units');
  });
});

describe('style numFmt lookup — linear search and the per-pass index agree', () => {
  const formatBoth = (s: Styles, n: number) => [
    formatCellValueWithColor(numCell(n), s).text,
    formatCellValueWithColor(numCell(n), s, null, false, indexStyleNumFmts(s.numFmts)).text,
  ];

  it('keeps the first <numFmt> when a stylesheet repeats an id', () => {
    const s = styles('0.0');
    s.numFmts.push({ numFmtId: FMT_ID, formatCode: '0.000' });
    expect(formatBoth(s, 1.5)).toEqual(['1.5', '1.5']);
  });

  it('never matches a NaN id, as strict equality does', () => {
    const s = styles('0.000');
    s.cellXfs[0].numFmtId = NaN;
    s.numFmts[0].numFmtId = NaN;
    expect(formatBoth(s, 1.5)).toEqual(['1.5', '1.5']);
  });

  it('keeps the linear search for a malformed collection', () => {
    const s = styles('0.0');
    (s.numFmts as unknown[]).push(null);
    expect(formatBoth(s, 1.5)).toEqual(['1.5', '1.5']);
  });
});

describe('General format code (§18.8.30 / LibreOffice custom numFmt)', () => {
  // LibreOffice Calc writes a custom numFmt (id ≥ 164) with formatCode="General"
  // for every saved workbook. "General" is the reserved General-format keyword,
  // so a cell must render its value — not the literal text "General" (issue #358).
  it('renders the number for a custom numFmt whose code is "General"', () => {
    expect(fmt(10, 'General')).toBe('10');
    expect(fmt(42, 'General')).toBe('42');
    expect(fmt(3.14, 'General')).toBe('3.14');
  });
  it('is case-insensitive and tolerates surrounding whitespace', () => {
    expect(fmt(10, 'general')).toBe('10');
    expect(fmt(10, 'GENERAL')).toBe('10');
    expect(fmt(10, ' General ')).toBe('10');
  });
});

describe('General format — 11-character cap (ECMA-376 §18.8.30)', () => {
  // §18.8.30 caps General at 11 characters, sign excluded, leading zeros and
  // the decimal separator included. The display works on 15 significant
  // digits, so binary floating point noise (0.1 + 0.2) never surfaces.
  it('rounds binary floating point noise away', () => {
    expect(fmt(0.1 + 0.2, 'General')).toBe('0.3');
    expect(fmt(-(0.1 + 0.2), 'General')).toBe('-0.3');
  });
  it('rounds a repeating decimal to 11 characters, counting the leading zero and point', () => {
    expect(fmt(1 / 3, 'General')).toBe('0.333333333');
    expect(fmt(-1 / 3, 'General')).toBe('-0.333333333');
  });
  it('leaves an 11-digit integer untouched', () => {
    expect(fmt(12345678901, 'General')).toBe('12345678901');
  });
  it('switches a 12-digit integer to Excel exponential notation', () => {
    // Mantissa capped at 6 significant digits (5 decimal places) once the
    // General format has already committed to scientific notation.
    expect(fmt(123456789012, 'General')).toBe('1.23457E+11');
  });
  it('rounds a many-decimal value to 11 characters', () => {
    expect(fmt(1234.5678901234, 'General')).toBe('1234.56789');
    expect(fmt(Math.PI, 'General')).toBe('3.141592654');
  });
  it('applies the same rounding to negative numbers, sign excluded from digit count', () => {
    expect(fmt(-0.30000000000000004, 'General')).toBe('-0.3');
  });
  it('renders negative zero as "0"', () => {
    expect(fmt(-0, 'General')).toBe('0');
  });
  it('switches a very small number to exponential once fixed-point would bury it past 11 significant digits', () => {
    expect(fmt(0.000000001234567890123, 'General')).toBe('1.23457E-09');
  });
  it('keeps a small-but-not-tiny decimal in fixed-point form', () => {
    expect(fmt(0.00001, 'General')).toBe('0.00001');
  });
  it('keeps a small value fixed while every significant digit fits the cap', () => {
    // §18.8.30 condition 4 switches only when fixed point loses digits.
    expect(fmt(0.000001, 'General')).toBe('0.000001');
    expect(fmt(0.000000001, 'General')).toBe('0.000000001');
    expect(fmt(0.0000123, 'General')).toBe('0.0000123');
  });
  it('switches a lossy small value to exponential when that shows more digits', () => {
    expect(fmt(0.0000123456789, 'General')).toBe('1.23457E-05');
    // Exponent -4: both forms show six digits, so fixed point stays.
    expect(fmt(0.000123456789012, 'General')).toBe('0.000123457');
  });
  it('trims trailing zeros from an exact decimal', () => {
    expect(fmt(100, 'General')).toBe('100');
    expect(fmt(0.5, 'General')).toBe('0.5');
  });
  it('handles the rounding-carry boundary: an 11-digit value that rounds up to a 12-digit exponent', () => {
    // 99999999999.6 rounds to 11 significant digits as 100000000000, whose
    // decimal exponent (11) crosses the fixed→exponential threshold. The
    // exponent must be derived from the *rounded* form (this is exactly the
    // non-obvious case the code comment cites), so it renders "1E+11" rather
    // than a spurious "99999999999" or "100000000000".
    expect(fmt(99999999999.6, 'General')).toBe('1E+11');
  });
});

describe('General format — fitting the available width (ECMA-376 §18.8.30, issue #2179)', () => {
  // A width given as a character count: every character one unit wide.
  const chars = (n: number) => (text: string) => text.length <= n;
  // Proportional widths in 1/1000 em of a Calibri-like face, so the point and
  // the sign are narrower than a digit.
  const widths: Record<string, number> = { '.': 252, '-': 306, '+': 498, E: 488 };
  const em = (max: number) => (text: string) =>
    [...text].reduce((sum, ch) => sum + (widths[ch] ?? 507), 0) <= max;

  it('shortens the issue values at an eight-character width', () => {
    const fit = chars(8);
    expect(formatGeneralNumber(Math.PI, fit)).toBe('3.141593');
    expect(formatGeneralNumber(1 / 3, fit)).toBe('0.333333');
    expect(formatGeneralNumber(0.000123456789012, fit)).toBe('0.000123');
    expect(formatGeneralNumber(123456789012345, fit)).toBe('1.23E+14');
  });
  it('drops decimals with rounding before the integer part has to go', () => {
    expect(formatGeneralNumber(123456789.123456, chars(9))).toBe('123456789');
    expect(formatGeneralNumber(123456789.987, chars(9))).toBe('123456790');
    expect(formatGeneralNumber(25.76, chars(2))).toBe('26');
    expect(formatGeneralNumber(9999.96, chars(6))).toBe('10000');
  });
  it('switches an integer wider than the column to exponential form', () => {
    expect(formatGeneralNumber(123456789, chars(8))).toBe('1.23E+08');
    expect(formatGeneralNumber(123456789, chars(7))).toBe('1.2E+08');
    expect(formatGeneralNumber(123456789, chars(5))).toBe('1E+08');
    expect(formatGeneralNumber(99999.6, chars(5))).toBe('1E+05');
  });
  it('switches a small number to exponential once fixed point would show fewer digits', () => {
    expect(formatGeneralNumber(0.0000123, chars(9))).toBe('0.0000123');
    expect(formatGeneralNumber(0.0000123, chars(8))).toBe('1.23E-05');
    expect(formatGeneralNumber(0.0000123, chars(6))).toBe('1E-05');
    // Exponent -4 at eight characters: both forms show three digits.
    expect(formatGeneralNumber(0.000123456, chars(8))).toBe('0.000123');
    // Not even one non-zero digit fits in fixed point, so exponential form.
    expect(formatGeneralNumber(0.000123, chars(5))).toBe('1E-04');
  });
  it('keeps the sign outside the cap but inside the width', () => {
    expect(formatGeneralNumber(-1 / 3)).toBe('-0.333333333');
    expect(formatGeneralNumber(-Math.PI, chars(8))).toBe('-3.14159');
    expect(formatGeneralNumber(-123456789012345, chars(8))).toBe('-1.2E+14');
  });
  it('returns null (a # fill) when not even the shortest form fits', () => {
    expect(formatGeneralNumber(123456789, chars(4))).toBe(null);
    expect(formatGeneralNumber(-0.6, chars(1))).toBe(null);
    expect(formatGeneralNumber(0, chars(0))).toBe(null);
    expect(formatGeneralNumber(7, chars(1))).toBe('7');
  });
  it('measures with proportional glyph widths', () => {
    // Nine digits (4563) do not fit 4400; "3.1415927" (8 digits + point) does.
    expect(formatGeneralNumber(Math.PI, em(4400))).toBe('3.1415927');
    // Each character budget has one General form: nine characters is
    // "123456789", so the narrower nine-character "1.235E+08" is never
    // offered and the eight-character form follows.
    expect(formatGeneralNumber(123456789.123456, em(4400))).toBe('1.23E+08');
    expect(formatGeneralNumber(123456789.123456, em(4600))).toBe('123456789');
  });
  it('shortens only General numbers and never hides a value', () => {
    const fit = chars(8);
    const general = formatCellValueWithColor(numCell(Math.PI), styles('General'));
    expect(fitGeneralNumber(numCell(Math.PI), general, fit)).toEqual({ text: '3.141593', general: true });
    const builtin = formatCellValueWithColor(numCell(Math.PI), builtinStyles(0));
    expect(fitGeneralNumber(numCell(Math.PI), builtin, fit)).toEqual({ text: '3.141593', general: true });
    // Explicit formats keep their text, too wide or not (Excel's "###" for them is not drawn).
    const fixed = formatCellValueWithColor(numCell(123456.789), styles('0.000'));
    expect(fitGeneralNumber(numCell(123456.789), fixed, fit)).toBe(fixed);
    const red = formatCellValueWithColor(numCell(123456.789), styles('[Red]0.000'));
    expect(fitGeneralNumber(numCell(123456.789), red, fit)).toBe(red);
    // When no form fits, the shortest one is kept instead of a "#" fill.
    const bigGeneral = formatCellValueWithColor(numCell(123456789), styles('General'));
    expect(fitGeneralNumber(numCell(123456789), bigGeneral, chars(4))).toEqual({ text: '1E+08', general: true });
    expect(fitGeneralNumber(numCell(-0.6), formatCellValueWithColor(numCell(-0.6), styles('General')), chars(1)))
      .toEqual({ text: '-1', general: true });
    expect(fitGeneralNumber(numCell(Math.PI), general, chars(1))).toEqual({ text: '3', general: true });
    const text: Cell = { row: 1, col: 1, value: { type: 'text', text: 'a long text value' }, styleIndex: 0 };
    const textFormatted = formatCellValueWithColor(text, styles('General'));
    expect(fitGeneralNumber(text, textFormatted, fit)).toBe(textFormatted);
  });
  // The texts Excel shows for one value along a ladder of column widths
  // (Range.Text of control workbooks, widest column first; issue #2592).
  it('ends the forms of a value below one in its rounded integer, as Excel does', () => {
    const forms = (n: number) => displayForms(numCell(n), styles('General'));
    expect(forms(0.000123456)).toEqual(['0.000123456', '0.00012346', '0.0001235', '0.000123', '0.00012', '0.0001', '1E-04', '0']);
    expect(forms(0.1)).toEqual(['0.1', '0']);
    expect(forms(1e-7)).toEqual(['0.0000001', '1E-07', '0']);
    // Values of one and more have no such form.
    expect(forms(12345.678)).toEqual(['12345.678', '12345.68', '12345.7', '12346']);
    expect(forms(99999.99)).toEqual(['99999.99', '100000', '1E+05']);
    expect(formatGeneralNumber(0.1, chars(1))).toBe('0');
    // Only positive values are measured: a negative one has no such form,
    // and nothing is shown for it where no other form fits.
    expect(forms(-0.1)).toEqual(['-0.1']);
    expect(forms(-0.000123456).at(-1)).toBe('-1E-04');
    expect(formatGeneralNumber(-0.1, chars(2), 'en-US')).toBeNull();
  });
  it('shows what a percent section multiplies out of range as it is', () => {
    const forms = (n: number, code: string) => displayForms(numCell(n), styles(code));
    expect(forms(1e307, 'General%')).toEqual(['Infinity%']);
    expect(forms(-1e307, '"x"General%')).toEqual(['-xInfinity%']);
    expect(forms(1e305, 'General%')).toEqual(['1E+307%']);
  });
  // An independent statement of the widest General form (ECMA-376 §18.8.30
  // at the 11-character cap), in integer arithmetic on the value's 15
  // significant digits.
  function referenceGeneral(n: number): string {
    if (n === 0) return '0';
    const [mantissa, exponent] = Math.abs(n).toExponential(14).split('e');
    const digits = BigInt(mantissa.replace('.', ''));
    const exp = Number(exponent);
    const fixed = (places: number): string => {
      // value × 10^places, rounded half up.
      const shift = exp - 14 + places;
      const scaled = shift >= 0 ? digits * 10n ** BigInt(shift) : (digits + 10n ** BigInt(-shift) / 2n) / 10n ** BigInt(-shift);
      const text = scaled.toString().padStart(places + 1, '0');
      const frac = places ? text.slice(-places).replace(/0+$/, '') : '';
      const int = text.slice(0, text.length - places);
      return frac ? `${int}.${frac}` : int;
    };
    const exponential = (): string => {
      for (let decimals = 5; ; decimals--) {
        const unit = 10n ** BigInt(14 - decimals);
        let rounded = (digits + unit / 2n) / unit;
        let shown = exp;
        if (rounded >= 10n ** BigInt(decimals + 1)) { rounded /= 10n; shown++; }
        const text = rounded.toString();
        const frac = text.slice(1).replace(/0+$/, '');
        const out = `${text[0]}${frac ? `.${frac}` : ''}E${shown < 0 ? '-' : '+'}${String(Math.abs(shown)).padStart(2, '0')}`;
        if (out.length <= 11) return out;
      }
    };
    const body = (): string => {
      if (exp >= 0) {
        for (let places = 10 - (exp + 1); places >= 0; places--) {
          const text = fixed(places);
          if (text.length <= 11) return text;
        }
        if (exp + 1 === 11 && fixed(0).length <= 11) return fixed(0);
        return exponential();
      }
      const text = fixed(9);
      if (/^[0.]*$/.test(text)) return exponential();
      // Fixed point while it shows every significant digit, or as many as
      // the exponential form would.
      const count = (shown: string) => shown.split('E')[0].replace('.', '').replace(/^0+/, '').length;
      const significant = digits.toString().replace(/0+$/, '').length;
      return count(text) >= significant || count(exponential()) <= count(text) ? text : exponential();
    };
    return (n < 0 ? '-' : '') + body();
  }
  it('gives a finite number its widest form whatever its size (random doubles and the extremes)', () => {
    const view = new DataView(new ArrayBuffer(8));
    let seed = 0x2592;
    const next = () => (seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0);
    const values = [
      Number.MAX_VALUE, -Number.MAX_VALUE, Number.MIN_VALUE, 2 ** 53, 2 ** 53 + 2, 1e21, 1e22, 1e-7, 9.99e-7,
      0.1 + 0.2, 99999999999.6, 9999999999.95, 9.999999999499995, 0.09999999999499995, 1.7976931348623157e306,
      123456789012, 12345678901, 0.000123456, 4.9e-324, 1e300, 999999999999999, 99999.99, 0.5, 5e-10,
    ];
    while (values.length < 20_000) {
      view.setUint32(0, next());
      view.setUint32(4, next());
      const value = view.getFloat64(0);
      if (Number.isFinite(value)) values.push(value);
      // Decimal values of a few digits at every magnitude as well.
      values.push(Number(`${(next() % 2 ? '' : '-')}${next() % 100000}e${(next() % 40) - 20}`) * (1 + (next() % 3) / 7));
    }
    const percent = styles('General%');
    for (const value of values) {
      expect(formatGeneralNumber(value, undefined, 'en-US'), String(value)).toBe(referenceGeneral(value));
      // A percent section shows the product, digit for digit.
      const product = value * 100;
      const shown = Number.isFinite(product) ? referenceGeneral(product) : `${product < 0 ? '-' : ''}Infinity`;
      expect(formatCellValue(numCell(value), percent), `${value}%`).toBe(`${shown}%`);
    }
  });
  it('writes the widest form of a number of binary noise from its 15 digits', () => {
    const forms = (n: number) => displayForms(numCell(n), styles('General'));
    expect(forms(150000 * 1.37 + 0.123)[0]).toBe('205500.123');
    expect(forms(0.1 + 0.2)).toEqual(['0.3', '0']);
    expect(forms(1 / 3)[0]).toBe('0.333333333');
    expect(forms(123456789012)[0]).toBe('1.23457E+11');
    expect(forms(12345678901)[0]).toBe('12345678901');
  });
  it('shortens a General section between its literals, as Excel does', () => {
    const forms = (n: number, code: string) => displayForms(numCell(n), styles(code));
    // After the rounded integer comes the exponential form of the same
    // length, which plain General does not have: Excel shows `USD 1E+04` at
    // the one column width that holds it and not `USD 12346`.
    expect(forms(12345.678, '"USD "General')).toEqual(['USD 12345.678', 'USD 12345.68', 'USD 12345.7', 'USD 12346', 'USD 1E+04']);
    expect(forms(12345.678, 'General')).not.toContain('1E+04');
    // The other compositions keep that order; the controls have no column
    // width between their last two forms.
    expect(forms(12345.678, 'General" k"')).toEqual(['12345.678 k', '12345.68 k', '12345.7 k', '12346 k', '1E+04 k']);
    // The minus of a lone section leads its literals in every form.
    expect(forms(-12345.678, '"USD "General'))
      .toEqual(['-USD 12345.678', '-USD 12345.68', '-USD 12345.7', '-USD 12346', '-USD 1E+04']);
    // A longer integer already ends in a shorter exponential form, once.
    expect(forms(123456.7, '"USD "General')).toEqual(['USD 123456.7', 'USD 123457', 'USD 1E+05']);
    expect(forms(1234.5, '"USD "General')).toEqual(['USD 1234.5', 'USD 1235']);
    // Five digits is the one length Excel was measured at. An integer of any
    // other length, and a percent section, have the forms of plain General
    // between their literals and no second form of the integer's length.
    for (const n of [1234567.8, 79312345.6, 123456789.4, 9876543210.5]) {
      const plain = forms(n, 'General');
      expect(forms(n, '"USD "General')).toEqual(plain.map((text) => `USD ${text}`));
      expect(forms(n, '@')).toEqual(plain);
    }
    expect(forms(79312345.6, '@')).not.toContain('7.93E+07');
    expect(forms(123.45678, 'General%')).toEqual(forms(12345.678, 'General').map((text) => `${text}%`));
    // The literals count against the width; colour, scale and sign carry over.
    const fit = (n: number, code: string, width: number) =>
      fitGeneralNumber(numCell(n), formatCellValueWithColor(numCell(n), styles(code)), chars(width));
    expect(fit(12345.678, '"USD "General', 11).text).toBe('USD 12345.7');
    expect(fit(123456789, '[Red]"USD "General', 9)).toMatchObject({ text: 'USD 1E+08', color: '#FF0000' });
    expect(fit(-0.5, '"x"General%', 5).text).toBe('-x50%');
    expect(fit(-12345.678, 'General;(General)', 7).text).toBe('(12346)');
  });
  it('shows a number under @ as General: an authored code, with literals, and built-in 49', () => {
    // The General forms, then `1E+04` (Range.Text at the narrowest width
    // that shows the value; plain General has `#` there).
    const shown = ['12345.678', '12345.68', '12345.7', '12346', '1E+04'];
    expect(displayForms(numCell(12345.678), styles('@'))).toEqual(shown);
    // The literals of a text section belong to text, not to a number.
    expect(displayForms(numCell(12345.678), styles('"ID "@'))).toEqual(shown);
    expect(displayForms(numCell(12345.678), builtinStyles(49))).toEqual(shown);
    // The width decides between the two five-character forms.
    const width = (text: string) => [...text].reduce((sum, ch) => sum + (ch === 'E' ? 6 : 7), 0);
    const fitted = (max: number) => fitGeneralNumber(numCell(12345.678),
      formatCellValueWithColor(numCell(12345.678), builtinStyles(49)), (text) => width(text) <= max).text;
    expect(fitted(35)).toBe('12346');
    expect(fitted(34)).toBe('1E+04');
    expect(displayForms(numCell(1234567890123), builtinStyles(49)))
      .toEqual(['1.23457E+12', '1.2346E+12', '1.235E+12', '1.23E+12', '1.2E+12', '1E+12']);
    // A stored text keeps every character, whatever the column width.
    const stored: Cell = { row: 1, col: 1, value: { type: 'text', text: '12345.678' }, styleIndex: 0 };
    expect(displayForms(stored, builtinStyles(49))).toEqual(['12345.678']);
  });
  it('lists every General form a cell can display, for find', () => {
    const forms = displayForms(numCell(Math.PI), styles('General'));
    expect(forms[0]).toBe('3.141592654');
    expect(forms).toContain('3.141593');
    expect(forms).toContain('3');
    expect(new Set(forms).size).toBe(forms.length);
    expect(displayForms(numCell(-123456789012345), styles('General'))).toContain('-1.23E+14');
    expect(displayForms(numCell(Math.PI), styles('0.00'))).toEqual(['3.14']);
  });
  it('lists the forms of the effective format, a conditional-format override included', () => {
    // Base format 0.00 shows 3.14; a matched rule selecting General paints a
    // width-fitted General form such as 3.14159.
    const viaCf = displayForms(numCell(Math.PI), styles('0.00'), { numFmtId: 0, formatCode: null });
    expect(viaCf[0]).toBe('3.141592654');
    expect(viaCf).toContain('3.14159');
    // And the other way round: a General base with a 0.00 override shows only 3.14.
    expect(displayForms(numCell(Math.PI), styles('General'), { numFmtId: 2, formatCode: '0.00' }))
      .toEqual(['3.14']);
  });
});

describe('non-numeric cells', () => {
  it('passes text through when no 4th section', () => {
    const cell: Cell = { row: 1, col: 1, value: { type: 'text', text: 'hello' }, styleIndex: 0 };
    expect(formatCellValue(cell, styles('0.00'))).toBe('hello');
  });
});

describe('date formats (Excel serial; 45292 = 2024-01-01)', () => {
  it('ISO and slash dates', () => {
    expect(fmt(45306, 'yyyy-mm-dd')).toBe('2024-01-15');
    expect(fmt(45306, 'm/d/yy')).toBe('1/15/24');
    expect(fmt(45306, 'mm/dd/yyyy')).toBe('01/15/2024');
  });
  it('day and month parts', () => {
    expect(fmt(45292, 'yyyy')).toBe('2024');
    expect(fmt(45292, 'd')).toBe('1');
    expect(fmt(45292, 'dd')).toBe('01');
  });

  it.each([
    ['[$-40C]mmmm', 'en-US', 'novembre'],
    ['[$-fr-FR]dddd', 'en-US', 'mercredi'],
    ['[$-48E]dddd', 'en-US', '星期三'],
    ['[$-C6B]mmmm', 'de-DE', 'Noviembre'],
    ['[$-10407]dddd', 'en-US', 'Mittwoch'],
    ['[$-de]dddd', 'en-US', 'Mittwoch'],
    ['[$-FFFF]dddd', 'de-DE', 'Mittwoch'],
    ['"[$-40C]"dddd', 'de-DE', '[$-40C]Mittwoch'],
    ['mmmm dddd', 'de-DE', 'November Mittwoch'],
    ['[$-411]ggge mmm mmmm mmmmm ddd dddd aaa aaaa', 'ja-JP', '令和8 Nov November N Wed Wednesday 水 水曜日'],
    ['[$-ja-JP]ggge dddd', 'en-US', '2026 水曜日'],
  ])('formats %s with regionalFormat %s', (code, locale, expected) => {
    expect(formatCellValue(numCell(46_351), styles(code), null, false, locale)).toBe(expected);
  });

  it('uses the short month name for a German LANGID', () => {
    expect(formatCellValue(numCell(46_096), styles('[$-407]mmm'), null, false, 'en-US')).toBe('Mär');
  });

  it.each(['en-US', 'en-GB'])('keeps the existing names for %s', locale => {
    expect(formatCellValue(numCell(46_266), styles('mmm mmmm mmmmm ddd dddd'), null, false, locale))
      .toBe('Sep September S Tue Tuesday');
  });

  it('paints and demands the first grapheme of a localized month', () => {
    const format = styles('[$-439]mmmmm');
    const painted = formatCellValue(numCell(46_096), format, null, false, 'en-US');
    expect(painted).toBe('मा');
    expect(numberFormatPaintTexts(format, 'en-US').cellXfs[0]).toContain(painted);
  });

  it('localizes built-in short-date format 14 to the application UI language', () => {
    vi.stubGlobal('navigator', { language: 'ja-JP' });
    try {
      expect(formatCellValue(numCell(45306), builtinStyles(14))).toBe('2024/1/15');
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('keeps built-in short-date format 14 in month/day/year order for en-US', () => {
    vi.stubGlobal('navigator', { language: 'en-US' });
    try {
      expect(formatCellValue(numCell(45306), builtinStyles(14))).toBe('1/15/2024');
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('paints the host locale decimal and group separators (#2346)', () => {
    // §18.8.30's `.` and `,` tokens paint the host locale's separators
    // (number-symbols.ts). fr-FR groups with U+202F (Intl/CLDR).
    vi.stubGlobal('navigator', { language: 'fr-FR' });
    try {
      expect(fmt(1234.5, '#,##0.00')).toBe('1\u202f234,50');
      expect(formatCellValue(numCell(0.5), styles('General'))).toBe('0,5');
      expect(formatCellValue(numCell(0.5), builtinStyles(0))).toBe('0,5');
      expect(fmt(0.125, '0.00%')).toBe('12,50%');
      expect(fmt(12345, '0.00E+00')).toBe('1,23E+04');
      // A quoted literal keeps its own characters.
      expect(fmt(2.5, '0.0" km."')).toBe('2,5 km.');
      expect(formatGeneralNumber(123456789012.5)).toBe('1,23457E+11');
      expect(formatCellValue(numCell(2.5), builtinStyles(49))).toBe('2,5');
      // [MS-OI29500] §2.1.712(b): fractional seconds use the same separator.
      expect(fmt(62.345 / 86400, 'mm:ss.00')).toBe('01:02,35');
      expect(fmt(62.345 / 86400, '[ss].00')).toBe('62,35');
    } finally {
      vi.unstubAllGlobals();
    }
    vi.stubGlobal('navigator', { language: 'de-DE' });
    try {
      expect(fmt(1234567.5, '#,##0.00')).toBe('1.234.567,50');
      // The rows of public corpus specimen xlsx-001 that a comma-decimal host
      // tells apart:
      // General, grouping with decimals, and a quoted literal dot.
      expect(formatCellValue(numCell(39.37007874), styles('General'))).toBe('39,37007874');
      expect(fmt(1609.344, '#,##0.000')).toBe('1.609,344');
      expect(fmt(3.785411784, '0.00" l."')).toBe('3,79 l.');
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('keeps the invariant separators for an en-US host', () => {
    vi.stubGlobal('navigator', { language: 'en-US' });
    try {
      expect(fmt(1234.5, '#,##0.00')).toBe('1,234.50');
      expect(formatCellValue(numCell(0.5), builtinStyles(0))).toBe('0.5');
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it('reuses the localized short-date formatter for cells in the same UI locale', () => {
    vi.stubGlobal('navigator', { language: 'ko-KR' });
    const NativeDateTimeFormat = Intl.DateTimeFormat;
    const formatter = vi.spyOn(Intl, 'DateTimeFormat').mockImplementation(
      function dateTimeFormat(locales, options) {
        return new NativeDateTimeFormat(locales, options);
      },
    );
    try {
      formatCellValue(numCell(45306), builtinStyles(14));
      formatCellValue(numCell(45307), builtinStyles(14));
      expect(formatter).toHaveBeenCalledTimes(1);
    } finally {
      formatter.mockRestore();
      vi.unstubAllGlobals();
    }
  });
});

describe('time-only formats (§18.8.30 h / s / AM/PM without a date part)', () => {
  it.each([45, 46, 47])('honors an authored date format over built-in %i', numFmtId => {
    const authored = builtinStyles(numFmtId);
    authored.numFmts = [{ numFmtId, formatCode: 'm"月"d"日"' }];
    expect(formatCellValue(numCell(45306), authored)).toBe('1月15日');
  });

  it.each([45, 46, 47])('honors a conditional date format over built-in %i', numFmtId => {
    expect(formatCellValue(numCell(45306), styles('d'), {
      numFmtId,
      formatCode: 'm"月"d"日"',
    })).toBe('1月15日');
  });

  it.each<[number, string]>([
    [45, '00:00'],
    [46, '18:00:00'],
    [47, '00:00.0'],
    [0, '0.75'],
  ])('does not inherit a base date code for conditional built-in %i', (numFmtId, expected) => {
    expect(formatCellValue(numCell(0.75), styles('d'), {
      numFmtId,
      formatCode: null,
    })).toBe(expected);
  });

  it('does not inherit a base text section for a matched conditional built-in General', () => {
    const text: Cell = { row: 1, col: 1, value: { type: 'text', text: 'hello' }, styleIndex: 0 };
    const base = styles('0;-0;0;"base "@');
    // Fixture sanity: without CF the base fourth section applies.
    expect(formatCellValue(text, base)).toBe('base hello');
    // A matched DXF numFmt id 0 with no code is General, which has no text section.
    expect(formatCellValue(text, base, { numFmtId: 0, formatCode: null })).toBe('hello');
  });

  it.each([
    { numFmtId: 45, formatCode: '0.00', expected: '0.12' },
    { numFmtId: 46, formatCode: 'General', expected: '0.1234567' },
    { numFmtId: 27, formatCode: '0.00', expected: '0.12' },
  ])('honors authored $formatCode over built-in $numFmtId', ({ numFmtId, formatCode, expected }) => {
    const authored = builtinStyles(numFmtId);
    authored.numFmts = [{ numFmtId, formatCode }];
    expect(formatCellValue(numCell(0.1234567), authored)).toBe(expected);
  });

  it('resolves built-in minute, elapsed-hour and fractional-second formats without numFmts', () => {
    expect(formatCellValue(numCell(0.75), builtinStyles(45))).toBe('00:00');
    expect(formatCellValue(numCell(45200.75), builtinStyles(46))).toBe('1084818:00:00');
    expect(formatCellValue(numCell(62.34 / 86400), builtinStyles(47))).toBe('01:02.3');
    expect(formatCellValue(numCell(59.96 / 86400), builtinStyles(47))).toBe('01:00.0');
    expect(formatCellValue(numCell(12345678901), builtinStyles(46))).toBe('296296293624:00:00');
  });

  it('formats fractional seconds from one rounded clock, while keeping literal zeros literal', () => {
    expect(fmt(62.345 / 86400, 'mm:ss.00')).toBe('01:02.35');
    expect(fmt(3599.9996 / 86400, '[h]:mm:ss.000')).toBe('1:00:00.000');
    expect(fmt(3735.8 / 86400, '[ss].00')).toBe('3735.80');
    expect(fmt(-59.996 / 86400, '[ss].00')).toBe('-60.00');
    expect(fmt(62.34 / 86400, 'mm:ss".0"')).toBe('01:02.0');
    expect(fmt(62.34 / 86400, 'mm:ss\\.0')).toBe('01:02.0');
  });

  it('formats the serial as a clock time instead of echoing the code', () => {
    expect(fmt(0.29166666666666669, 'h:mm;@')).toBe('7:00');
    expect(fmt(0.51041666666666663, 'h:mm:ss;@')).toBe('12:15:00');
    expect(fmt(0.75, 'h:mm AM/PM')).toBe('6:00 PM');
    expect(fmt(0.5, 's')).toBe('0');
  });

  it('rounds the float noise of a stored serial instead of truncating it', () => {
    // 8:00 is stored as 0.33333333333333331, a hair under 28 800 000 ms.
    expect(fmt(0.33333333333333331, 'h:mm;@')).toBe('8:00');
    expect(fmt(0.79166666666666663, 'hh:mm')).toBe('19:00');
  });

  it('keeps escaped, padded and quoted time letters literal in numeric formats', () => {
    expect(fmt(5, '0\\h')).toBe('5h');
    expect(fmt(5, '0_h')).toBe('5 ');
    expect(fmt(5, '0" hrs"')).toBe('5 hrs');
    // An escaped or padded quote is not a string delimiter.
    expect(fmt(5, '0\\""hours"\\"')).toBe('5"hours"');
    expect(fmt(5, '0_""hours"')).toBe('5 hours');
  });

  it('reads Japanese era codes as dates, scientific exponents as numbers', () => {
    expect(fmt(45292, '[$-411]ggge')).toBe('令和6');
    // ja-JP locale codes (§18.8.30): r → ee, rr → gggee.
    expect(fmt(45292, '[$-411]r')).toBe('06');
    expect(fmt(45292, '[$-411]rr')).toBe('令和06');
    expect(fmt(1234, '0.00E+00')).toBe('1.23E+03');
    // An E after a numeric placeholder stays on the numeric path, as before.
    expect(fmt(1234, '0.0E0')).toBe('1234.0E0');
  });

  it('ignores a quoted elapsed bracket', () => {
    expect(fmt(0.75, 'h:mm "[h]"')).toBe('18:00 [h]');
  });

  it('keeps a quoted AM/PM literal on the 24-hour clock', () => {
    expect(fmt(45292.54166666667, 'h:mm "AM/PM"')).toBe('13:00 AM/PM');
  });

  it('reads era codes as the Japanese era only under [$-411], as Excel does', () => {
    // Measured in Excel (ja-JP macOS): other LCIDs and no LCID render no era
    // name and the four-digit year for e / ee / r / rr.
    for (const code of ['[$-409]e', '[$-409]ee', '[$-409]rr', '[$-404]ggge', '[$-404]rr', 'ggge', 'ee', 'r']) {
      expect(fmt(45292, code), code).toBe('2024');
    }
    expect(fmt(45292, '[$-411]ggge"/"m"/"d')).toBe('令和6/1/1');
    expect(fmt(1, '[$-411]ggge"/"m"/"d')).toBe('明治33/1/1');
  });

  it('decides number vs time from the section the value selects', () => {
    expect(fmt(5, '0.00;h:mm')).toBe('5.00');
    expect(fmt(-0.5, '0.00;h:mm')).toBe('12:00');
    expect(fmt(100, '[>=1]0.00;h:mm')).toBe('100.00');
    expect(fmt(0, 'h:mm;h:mm;"zero"')).toBe('zero');
    expect(formatCellValueWithColor(numCell(0.5), styles('[Red]h:mm'))).toEqual({ text: '12:00', color: '#FF0000' });
  });

  it('never formats a number with the text section', () => {
    expect(fmt(-5, '0.00;@')).toBe('-5.00');
    expect(fmt(45292, '[<1]yyyy;[>9999999]yyyy;@')).toBe('#');
    expect(fmt(45292, '"@"0')).toBe('@45292');
  });

  it('keeps pad and fill operands out of section and bracket parsing', () => {
    expect(formatCellValueWithColor(numCell(45292), styles('yyyy_";0'))).toEqual({ text: '2024' });
    expect(formatCellValueWithColor(numCell(45292), styles('yyyy_""[Red]"'))).toEqual({ text: '2024[Red]' });
  });

  it('carries elapsed-time totals from the same rounded duration', () => {
    // 45292.33333333333 is a hair under 1 087 016 hours.
    expect(fmt(45292.33333333333, '[h]:mm')).toBe('1087016:00');
    expect(fmt(45292.33333333333, '[m]:ss')).toBe('65220960:00');
  });
});

describe('date formats — 1900 Lotus leap-year-bug compat (§18.17.4.1)', () => {
  // The cell formatter now delegates serial → date to the shared core
  // `excelSerialToUtcDate`, which shifts serials < 60 by +1 day to reproduce
  // Excel's phantom 1900-02-29. This changes output ONLY for serials ≤ 59.
  it('serial 1 renders 1900-01-01', () => {
    expect(fmt(1, 'yyyy-mm-dd')).toBe('1900-01-01');
  });
  it('serial 59 renders 1900-02-28 (was off-by-one before the compat fix)', () => {
    expect(fmt(59, 'yyyy-mm-dd')).toBe('1900-02-28');
  });
  it('serial 61 renders 1900-03-01 (day after the phantom leap day)', () => {
    expect(fmt(61, 'yyyy-mm-dd')).toBe('1900-03-01');
  });
  it('modern serials (≥ 60) are unchanged: 45292 → 2024-01-01', () => {
    expect(fmt(45292, 'yyyy-mm-dd')).toBe('2024-01-01');
  });
});

describe('date formats — 1904 date system (§18.2.28 / §18.17.4.1)', () => {
  // A 1904 (Mac-authored) workbook stores serials 1462 days lower than a 1900
  // workbook for the same calendar date. `formatCellValue`'s 4th arg carries
  // `<workbookPr date1904>` and shifts the epoch accordingly.
  const fmt1904 = (n: number, code: string) =>
    formatCellValue(numCell(n), styles(code), null, true);

  it('renders the same calendar date from the 1904-system serial (43830 → 2024-01-01)', () => {
    // 1900-system serial 45292 and 1904-system serial 43830 are both 2024-01-01.
    expect(fmt1904(43830, 'yyyy-mm-dd')).toBe('2024-01-01');
    // Without the date1904 flag the same serial reads 1462 days early.
    expect(fmt(43830, 'yyyy-mm-dd')).toBe('2019-12-31');
  });

  it('serial 0 is the 1904 base date 1904-01-01', () => {
    expect(fmt1904(0, 'yyyy-mm-dd')).toBe('1904-01-01');
  });

  it('serial 1 is 1904-01-02 (no 1900 leap-year bug in the 1904 system)', () => {
    expect(fmt1904(1, 'yyyy-mm-dd')).toBe('1904-01-02');
  });
});

describe('formula cells render their cached value, never a recalculation', () => {
  // Library policy (number-format.ts): cell formulas are never calculated. A
  // TODAY()/NOW() cell shows the cached `<v>` saved with the file, so it stays
  // consistent with every cell derived from it. The clock is frozen far from
  // the cached dates so a recalculation could not pass by coincidence.
  beforeEach(() => {
    vi.useFakeTimers();
    vi.setSystemTime(new Date('2031-07-20T12:00:00.000Z'));
  });

  afterEach(() => {
    vi.useRealTimers();
  });

  function formulaCell(formula: string, value: Cell['value']): Cell {
    return { row: 1, col: 1, value, styleIndex: 0, formula };
  }

  it('renders the cached TODAY() serial in the workbook date system', () => {
    // 1900-system serial 45306 = 2024-01-15; 1904-system serial 43830 = 2024-01-01.
    const cell1900 = formulaCell('TODAY()', { type: 'number', number: 45306 });
    expect(formatCellValue(cell1900, styles('yyyy-mm-dd'))).toBe('2024-01-15');
    const cell1904 = formulaCell('TODAY()', { type: 'number', number: 43830 });
    expect(formatCellValue(cell1904, styles('yyyy-mm-dd'), null, true)).toBe('2024-01-01');
  });

  it('renders the cached NOW() serial, including its time fraction', () => {
    const cell = formulaCell('NOW()', { type: 'number', number: 45306.75 });
    expect(formatCellValue(cell, styles('yyyy-mm-dd hh:mm'))).toBe('2024-01-15 18:00');
  });

  it('renders a TODAY() cell without a cached value like any other uncached formula', () => {
    const empty: Cell['value'] = { type: 'empty' };
    const uncachedSum = formatCellValue(formulaCell('SUM(A1:A2)', empty), styles('yyyy-mm-dd'));
    expect(uncachedSum).toBe('');
    expect(formatCellValue(formulaCell('TODAY()', empty), styles('yyyy-mm-dd'))).toBe(uncachedSum);
  });
});


describe('date serial range (#1710)', () => {
  it('returns a width-independent marker for invalid built-in and custom dates', () => {
    for (const id of [14, 15, 16, 17, 22]) {
      expect(formatCellValue(numCell(12345678901), builtinStyles(id)), `format ${id}`).toBe('#');
    }
    expect(fmt(2958466, 'yyyy-mm-dd')).toBe('#');
    expect(fmt(-1, 'h:mm:ss')).toBe('#');
    expect(formatCellValueWithColor(numCell(2958466), styles('[Red]yyyy-mm-dd')))
      .toEqual({ text: '#', color: '#FF0000', fill: true });
    expect(formatCellValue(numCell(12345678901), builtinStyles(0), { numFmtId: 14, formatCode: null })).toBe('#');
  });

  it('keeps time fractions, zero, the final day and the selected negative section', () => {
    expect(fmt(2958465.75, 'yyyy-mm-dd h:mm:ss')).toBe('9999-12-31 18:00:00');
    expect(fmt(0, 'h:mm:ss')).toBe('0:00:00');
    expect(fmt(0.5, 'h:mm:ss')).toBe('12:00:00');
    expect(formatCellValue(numCell(0), styles('yyyy-mm-dd'), null, true)).toBe('1904-01-01');
    expect(formatCellValue(numCell(2957003.75), styles('yyyy-mm-dd h:mm:ss'), null, true)).toBe('9999-12-31 18:00:00');
    expect(formatCellValue(numCell(2957004), styles('yyyy-mm-dd'), null, true)).toBe('#');
    expect(fmt(-1, 'yyyy-mm-dd;0.0')).toBe('1.0');
    expect(fmt(-0.5, '0;h:mm')).toBe('12:00');
    expect(fmt(12345678901, '[h]:mm')).toBe('296296293624:00');
    expect(formatCellValueWithColor(numCell(45200), styles('g"#"'))).toEqual({ text: '#' });
  });
});

it('keeps authored unknown bracket modifiers from changing number separators', () => {
  expect(formatCellValue(numCell(1.5), styles('[numlocale=de-DE]0.00'))).toBe('1.50');
});

// Excel reports the code `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)` for a cell
// of format 41 in a file without a numFmt; 43 is the same with decimals.
it('formats built-ins 41 and 43 without a code as accounting, not as General', () => {
  const shown = (id: number, n: number) => formatCellValueWithColor(numCell(n), builtinStyles(id));
  expect([12345, -12345, 0].map((n) => shown(41, n).text)).toEqual(['  12,345 ', '  (12,345)', '  - ']);
  expect([1234.5, -1234.5, 0].map((n) => shown(43, n).text)).toEqual(['  1,234.50 ', '  (1,234.50)', '  -   ']);
  expect(shown(41, 1).general).toBeUndefined();
  const text: Cell = { ...numCell(0), value: { type: 'text', text: 'a' } };
  expect(formatCellValueWithColor(text, builtinStyles(41))).toEqual({ text: 'a', pads: { start: '(', end: ')' } });
});

it('formats built-ins 5 to 8, 42 and 44 without a code as en-US currency', () => {
  const shown = (id: number, n: number) => formatCellValueWithColor(numCell(n), builtinStyles(id));
  expect([5, 6, 7, 8].map((id) => shown(id, 1234.5).text)).toEqual(['$1,235 ', '$1,235 ', '$1,234.50 ', '$1,234.50 ']);
  expect([5, 6, 7, 8].map((id) => shown(id, -1234.5).text)).toEqual(['($1,235)', '($1,235)', '($1,234.50)', '($1,234.50)']);
  expect([5, 6, 7, 8].map((id) => shown(id, -1).color !== undefined)).toEqual([false, true, false, true]);
  expect([1234.5, -1234.5, 0].map((n) => shown(42, n).text)).toEqual([' $ 1,235 ', ' $ (1,235)', ' $ - ']);
  expect([1234.5, -1234.5, 0].map((n) => shown(44, n).text)).toEqual([' $ 1,234.50 ', ' $ (1,234.50)', ' $ -   ']);
  // The regional format gives the separators, not another currency.
  expect(formatCellValue(numCell(1234.5), builtinStyles(7), null, false, 'de-DE')).toBe('$1.234,50 ');
});

it('formats built-ins 12 and 13 without a code as fractions', () => {
  expect([12, 13].map((id) => formatCellValue(numCell(5.25), builtinStyles(id)))).toEqual(['5 1/4', '5  1/4 ']);
});

it('lets the code of the file win over the built-in, and a differential id without one take it', () => {
  const authored = builtinStyles(44);
  authored.numFmts = [{ numFmtId: 44, formatCode: '0.0" EUR"' }];
  expect(formatCellValue(numCell(2), authored)).toBe('2.0 EUR');
  expect(formatCellValue(numCell(2), authored, { numFmtId: 7, formatCode: '' })).toBe('$2.00 ');
});

it('repeats a long text no further than a cell can hold', () => {
  const cell = { ...numCell(0), value: { type: 'text', text: 'x'.repeat(20_000) } } as Cell;
  expect(formatCellValue(cell, styles('@@'))).toBe('x'.repeat(40_000));
  expect(formatCellValue(cell, styles('@'.repeat(500)))).toBe('x'.repeat(40_000));
});

describe('ISO 8601 date cells (t="d", ECMA-376 §18.18.11)', () => {
  // Verifies the TypeScript formatting boundary for the Excel serials emitted
  // by the Rust `t="d"` parser (`packages/xlsx/parser/src/worksheet.rs`),
  // contrasting parsed numeric serials with unsupported text-fallback payloads.
  // True `.xlsx` -> WASM -> TS formatting requires rebuilding WASM via
  // `pnpm --filter @silurus/ooxml-xlsx wasm` (not loaded in this pure-TS unit
  // test).
  it('applies date number formats to serials produced by t="d" in both 1900 and 1904 systems', () => {
    const serial1900 = utcDateToExcelSerial(new Date('2026-11-01T00:00:00.000Z'), false);
    const serial1904 = utcDateToExcelSerial(new Date('2026-11-01T00:00:00.000Z'), true);
    expect(serial1900).toBe(46327);
    expect(serial1904).toBe(44865);

    // Parsed `t="d"` numeric serials format with `yyyy-mm-dd` instead of leaking
    // the raw ISO string (`2026-11-01T00:00:00.000Z`).
    expect(formatCellValue(numCell(serial1900), styles('yyyy-mm-dd'), null, false)).toBe('2026-11-01');
    expect(formatCellValue(numCell(serial1904), styles('yyyy-mm-dd'), null, true)).toBe('2026-11-01');

    const withTime = utcDateToExcelSerial(new Date('2026-11-01T12:30:45.000Z'), false);
    expect(formatCellValue(numCell(withTime), styles('yyyy-mm-dd hh:mm:ss'), null, false)).toBe('2026-11-01 12:30:45');

    // Unsupported `t="d"` payloads (e.g. timezone offsets) fall back to text and
    // pass through date-only formats unchanged.
    const fallbackText: Cell = {
      row: 1,
      col: 1,
      value: { type: 'text', text: '2026-11-01T00:00:00+08:00' },
      styleIndex: 0,
    };
    expect(formatCellValue(fallbackText, styles('yyyy-mm-dd'), null, false)).toBe('2026-11-01T00:00:00+08:00');
  });
});
