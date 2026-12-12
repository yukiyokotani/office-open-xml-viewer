import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { Styles, Worksheet, XlsxTextRunInfo } from './types.js';

/** Paints one number in a merged A1:C1 of `charWidth`-character columns and
 *  returns the texts drawn. The anchor is on screen, or scrolled out of view
 *  with the merge still visible (issue #2179). */
function paint(opts: {
  value: number | string; anchorOffscreen: boolean; charWidth: number; single?: boolean;
  indent?: number; alignH?: 'left' | 'center' | 'right' | 'fill' | 'distributed'; rtl?: boolean; rotation?: number;
  advance?: (glyph: string) => number; hashWidth?: number; verticalMerge?: boolean; onIcon?: () => void;
  onPaint?: (text: string, font: string, x: number, clipRight: number) => void;
  numFmtId?: number; icon?: boolean; wrap?: boolean; formatCode?: string; shrink?: boolean;
  onTextRun?: (run: XlsxTextRunInfo) => void;
  onHash?: (x: number, font: string, clipRight: number) => void;
  superscript?: boolean; subscript?: boolean; centerAcross?: boolean;
  onScale?: (x: number) => void;
  /** Blank side bearing of every text, inside its advance. */
  bearing?: number;
  /** A fixed row height in points, and the vertical alignment. */
  rowHeight?: number; alignV?: 'top' | 'center' | 'bottom';
  readingOrder?: number;
}): string[] {
  const texts: string[] = [];
  const noop = () => {};
  let clipRight = Infinity;
  const ctx = new Proxy({
    canvas: { width: 600, height: 300 },
    rect: (x: number, _y: number, w: number) => { clipRight = x + w; },
    measureText: (text: string) => {
      const advance = text === '#' && opts.hashWidth ? opts.hashWidth : String(ctx.font).includes('10px') ? 4 : 7;
      const width = opts.advance ? [...text].reduce((w, ch) => w + opts.advance!(ch), 0) : text.length * advance;
      return opts.bearing === undefined ? { width }
        : { width, actualBoundingBoxLeft: -opts.bearing, actualBoundingBoxRight: width - opts.bearing };
    },
    fill: () => opts.onIcon?.(),
    transform: (x: number) => opts.onScale?.(x),
    fillText: (text: string, x: number) => {
      if (/^#+$/u.test(text)) opts.onHash?.(x, ctx.font, clipRight);
      opts.onPaint?.(text, ctx.font, x, clipRight);
      texts.push(text);
    },
  } as Record<string | symbol, unknown>, {
    get: (target, key) => key in target ? target[key] : noop,
    set: (target, key, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const styles: Styles = {
    fonts: [{ name: 'Arial', size: 11, vertAlign: opts.superscript ? 'superscript' : opts.subscript ? 'subscript' : undefined, bold: false, italic: false, underline: false, strike: false, color: null }],
    fills: [], borders: [], dxfs: [],
    cellXfs: [{
      fontId: 0, fillId: 0, borderId: 0, numFmtId: opts.formatCode ? 164 : opts.numFmtId ?? 0, wrapText: opts.wrap === true,
      shrinkToFit: opts.shrink, indent: opts.indent, alignH: opts.centerAcross ? 'centerContinuous' : opts.alignH, alignV: opts.alignV, textRotation: opts.rotation, readingOrder: opts.readingOrder,
    }] as Styles['cellXfs'],
    numFmts: opts.formatCode ? [{ numFmtId: 164, formatCode: opts.formatCode }] : [],
  };
  const w = opts.charWidth;
  const ws = {
    name: 'General', rightToLeft: opts.rtl,
    rows: [{ index: 1, height: opts.rowHeight ?? null, cells: [
      { row: 1, col: 1, styleIndex: 0, value: typeof opts.value === 'string'
        ? { type: 'text', text: opts.value } : { type: 'number', number: opts.value } },
    ] }],
    colWidths: { 1: w, 2: w, 3: w }, rowHeights: opts.rowHeight ? { 1: opts.rowHeight } : {},
    defaultColWidth: w, defaultRowHeight: 15,
    mergeCells: opts.verticalMerge ? [{ top: 1, left: 1, bottom: 3, right: 1 }]
      : opts.single || opts.centerAcross ? [] : [{ top: 1, left: 1, bottom: 1, right: 3 }],
    freezeRows: 0, freezeCols: 0, images: [], charts: [],
    conditionalFormats: opts.icon ? [{
      sqref: [{ top: 0, left: 0, bottom: 10, right: 10 }],
      rules: [{
        type: 'iconSet', iconSet: '3Arrows', reverse: false, priority: 1,
        cfvos: [{ kind: 'percent', value: '0' }, { kind: 'percent', value: '33' }, { kind: 'percent', value: '67' }],
      }],
    }] : [],
  } as unknown as Worksheet;
  renderViewport(ctx, ws, styles, opts.verticalMerge
    ? { row: opts.anchorOffscreen ? 2 : 1, col: 1, rows: 2, cols: 1 }
    : opts.anchorOffscreen ? { row: 1, col: 2, rows: 1, cols: 2 }
    : { row: 1, col: 1, rows: 1, cols: 3 }, { onTextRun: opts.onTextRun });
  return texts;
}

const hashes = (texts: string[]) => texts.filter((text) => /^#+$/.test(text));
const both = [false, true];

/** One unmerged cell `px` pixels wide (an 8 px maximum digit width, 7 px
 *  character advances). */
const cell = (px: number, opts: Partial<Parameters<typeof paint>[0]> & { value: number | string }) =>
  paint({ single: true, anchorOffscreen: false, charWidth: px / 8, ...opts });

describe('a number that shows whole paints as before (issue #2592)', () => {
  it('keeps the single repeat character, padding and literals of a number that fits', () => {
    expect(cell(64, { value: 7, formatCode: '*x0' })).toContain('x7');
    expect(cell(64, { value: 7, formatCode: '0*x', alignH: 'left' })).toContain('7x');
    expect(cell(64, { value: 7, formatCode: '0_W' })).toContain('7 ');
    expect(cell(120, { value: 1234.5, formatCode: '_(* #,##0.00_);_(* \\(#,##0.00\\)' })).toContain('  1,234.50 ');
    expect(cell(64, { value: 7, formatCode: '"USD "0' })).toContain('USD 7');
  });

  // Round 5: a zero section of only a repeat character, wrapped or rotated.
  it.each([{ wrap: true }, { rotation: 45 }, { rotation: 255 }, {}])('keeps a lone repeat character with %j', layout => {
    expect(cell(64, { value: 0, formatCode: '0;0;*x', ...layout })).toContain('x');
  });

  // Round 5: stored text with underscore padding under horizontal Fill.
  it('repeats padded text across a Fill-aligned cell', () => {
    expect(cell(64, { value: '07', formatCode: '0;0;0;_W@', alignH: 'fill' })).toContain('07070707');
  });

  it('does not count blank space that the clip cuts off', () => {
    // `7 ` is 14 px against 13 px before the right anchor, its digit whole.
    expect(cell(16, { value: 7, formatCode: '_W0' })).toContain(' 7');
    expect(cell(16, { value: 7, formatCode: '0_W', alignH: 'left' })).toContain('7 ');
    expect(cell(12, { value: 7, formatCode: '_W0_W', alignH: 'center' })).toContain(' 7 ');
  });

  it('leaves text cells, sections of literals alone and blank results to the clip', () => {
    expect(cell(16, { value: 'abcdef' })).toContain('abcdef');
    expect(cell(16, { value: 5, formatCode: '"label 1"' })).toContain('label 1');
    expect(cell(16, { value: 0, formatCode: '0;0;"zero"' })).toContain('zero');
    // A zero under `# ?/?` is alignment spaces only, here past a 48 px indent.
    expect(hashes(cell(8, { value: 0, formatCode: '# ?/?', alignH: 'left', indent: 2 }))).toEqual([]);
    // A date is a number: its clipped month would read as another date.
    expect(hashes(cell(16, { value: 45292, formatCode: 'mmmm d' }))).toHaveLength(1);
  });

  it.each(both)('keeps rotated and shrink-to-fit numbers in the main loop (wrap: %s)', wrap => {
    expect(cell(16, { value: 123456, formatCode: '0', rotation: 45, wrap })).toContain('123456');
    expect(cell(16, { value: 123456, formatCode: '0', shrink: true })).toContain('123456');
  });

  it('keeps a number beside a conditional icon while the clip shows it whole', () => {
    // Round 1: a 16 px A1:A3 merge shows `1` on both merge paths.
    for (const anchorOffscreen of both) {
      const texts = paint({ value: 1, formatCode: '0', verticalMerge: true, icon: true, anchorOffscreen, charWidth: 2 });
      expect(texts).toContain('1');
      expect(hashes(texts)).toEqual([]);
    }
  });
});

describe('a number that its cell would clip (issue #2592)', () => {
  it.each(both)('paints hashes for an explicit format (anchor offscreen: %s)', anchorOffscreen => {
    const texts = paint({ value: 123456.789, anchorOffscreen, charWidth: 1, formatCode: '0.000' });
    expect(hashes(texts)).toHaveLength(1);
    expect(texts).not.toContain('123456.789');
  });

  it.each(both)('keeps a fitting signed decimal and marks a wider one (anchor offscreen: %s)', anchorOffscreen => {
    const opts = { anchorOffscreen, charWidth: 2, formatCode: '0.0' };
    // Three 16 px columns: six 7 px characters before the 3 px right inset.
    expect(paint({ ...opts, value: -123.4 })).toContain('-123.4');
    expect(hashes(paint({ ...opts, value: -12345.6 }))).toHaveLength(1);
  });

  it('judges the fit at the painted anchor of each alignment', () => {
    const opts = { value: 123, formatCode: '0', indent: 1 };
    // A right-aligned number ignores the indent: 21 px before the anchor.
    expect(cell(24, opts)).toContain('123');
    expect(hashes(cell(23, opts))).toHaveLength(1);
    // Left-aligned, the 24 px indent and the 3 px inset precede it.
    expect(cell(48, { ...opts, alignH: 'left' })).toContain('123');
    expect(hashes(cell(47, { ...opts, alignH: 'left' }))).toHaveLength(1);
    // Centred, the whole cell width shows it; half a pixel over each edge
    // loses no pixel.
    expect(cell(20, { ...opts, alignH: 'center' })).toContain('123');
    expect(hashes(cell(19, { ...opts, alignH: 'center' }))).toHaveLength(1);
  });

  it('uses the whole centre-across-selection range', () => {
    const opts = { anchorOffscreen: false, charWidth: 2, formatCode: '0.0', centerAcross: true };
    expect(paint({ ...opts, value: 1234.5 })).toContain('1234.5');
    expect(hashes(paint({ ...opts, value: 123456789 }))).toHaveLength(1);
  });

  // Round 4: a repeat character fills only spare width.
  it.each(both)('drops the repeat character before the number (anchor offscreen: %s)', anchorOffscreen => {
    const merged = { value: 7, verticalMerge: true, anchorOffscreen };
    // The clip takes the repeat character, not the number: nothing to refit.
    expect(paint({ ...merged, charWidth: 13 / 8, formatCode: '*x0' })).toContain('x7');
    expect(paint({ ...merged, charWidth: 13 / 8, formatCode: '0*x' })).toContain('7');
    expect(paint({ ...merged, charWidth: 13 / 8, alignH: 'left', formatCode: '0*x' })).toContain('7x');
    expect(paint({ ...merged, charWidth: 13 / 8, alignH: 'left', formatCode: '*x0' })).toContain('7');
    expect(hashes(paint({ ...merged, charWidth: 9 / 8, formatCode: '*x0' }))).toEqual(['#']);
  });

  it('drops every repeat character and keeps literal asterisks', () => {
    // 35 px of `x(7y)` from the right: 31 px cut only the repeat `x`, 26 px the sign.
    expect(cell(31, { value: -7, formatCode: '0;*x(0*y)' })).toContain('x(7y)');
    expect(cell(26, { value: -7, formatCode: '0;*x(0*y)' })).toContain('(7)');
    expect(cell(52, { value: 1234.5, formatCode: '"$"* #,##0' })).toContain('$ 1,235');
    expect(cell(45, { value: 1234.5, formatCode: '"$"* #,##0', alignH: 'left' })).toContain('$1,235');
    expect(cell(45, { value: 1234.5, formatCode: '"$"* #,##0' })).toContain('$ 1,235');
    expect(hashes(cell(13, { value: 7, formatCode: '"*x"0', alignH: 'left' }))).toEqual(['#']);
    expect(hashes(cell(13, { value: 7, formatCode: '\\*0', alignH: 'left' }))).toEqual(['#']);
  });

  // Round 6: the clip cuts ink, not the advance around it.
  it.each(['right', 'left'] as const)('keeps a %s-aligned number whose ink fits and whose advance does not', alignH => {
    // 35 px of advance, 2 px of it bearing on each side, against 33 px.
    const opts = { value: 12345, formatCode: '0', alignH, bearing: 2 };
    expect(cell(36, opts)).toContain('12345');
    expect(hashes(cell(36, { ...opts, bearing: 0 }))).toHaveLength(1);
    expect(hashes(cell(34, opts))).toHaveLength(1);
  });

  // Round 6: a row too short for the wrapped lines hides whole lines of digits.
  it.each(['top', 'center', 'bottom'] as const)('does not show some lines of a wrapped number in a short row (%s)', alignV => {
    const opts = { value: 12345, formatCode: '00" "000', wrap: true, alignV };
    expect(cell(29, { ...opts, rowHeight: 30 })).toEqual(expect.arrayContaining(['12 ', '345']));
    const texts = cell(29, { ...opts, rowHeight: 15 });
    expect(hashes(texts)).toHaveLength(1);
    expect(texts).not.toContain('345');
    // A hidden line of literals alone is left to the clip, like text.
    if (alignV === 'top') expect(cell(29, { ...opts, formatCode: '000" kg"', value: 345, rowHeight: 15 })).toContain('345');
  });

  // Round 7: an outline less than half a device pixel over the edge loses no pixel.
  it('keeps a number whose ink is under half a pixel over the clip', () => {
    const opts = { value: 12345, formatCode: '0', alignH: 'left' as const };
    expect(cell(36, { ...opts, bearing: 1.6 })).toContain('12345');
    expect(hashes(cell(36, { ...opts, bearing: 1.4 }))).toHaveLength(1);
  });

  // Round 7: right-to-left reading order puts trailing padding on the left.
  it('measures padding on the side the reading order paints it', () => {
    // `12345 ` is 42 px against 41 px before the right anchor.
    const opts = { value: 12345, formatCode: '0_W', alignH: 'right' as const };
    expect(cell(44, { ...opts, readingOrder: 2 })).toContain('12345 ');
    expect(hashes(cell(44, opts))).toHaveLength(1);
  });

  // Round 7: the super/subscript baseline shift and a line of the sign alone.
  it('counts the baseline shift and a sign line among the hidden lines', () => {
    const stacked = { value: 12345, formatCode: '00"\n"000', rowHeight: 21, alignV: 'center' as const };
    expect(cell(42, stacked)).toEqual(expect.arrayContaining(['12', '345']));
    const shifted = cell(42, { ...stacked, superscript: true });
    expect(hashes(shifted)).toHaveLength(1);
    expect(shifted).not.toContain('345');
    const sign = cell(50, { value: -12345, formatCode: '"\n"0', rowHeight: 15, alignV: 'bottom' });
    expect(hashes(sign)).toHaveLength(1);
    expect(sign).not.toContain('12345');
  });

  // Round 8: the formatter's token roles decide which stacked lines are the number.
  it('does not fit a line that holds only a label', () => {
    // `USDOLLARS` is 63 px in a 48 px cell: the clip cuts it like text, shown or not.
    const opts = { value: 12345, formatCode: '"USDOLLARS\n"0', rowHeight: 15 };
    expect(cell(48, { ...opts, alignV: 'bottom' })).toContain('12345');
    expect(hashes(cell(48, { ...opts, alignV: 'top' }))).toHaveLength(1);
    expect(cell(48, { ...opts, alignV: 'bottom', rowHeight: 30 })).toContain('12345');
  });

  // Round 9: quoted punctuation, emoji and date labels stay literal lines.
  it.each(['"US-DOLLARS\n"0', '"USD (gross)\n"0', '"💵 USDOLLARS\n"General', '"CLOSING DATE IN UTC\n"yyyy-mm-dd'])(
    'ignores the hidden label line of %j', formatCode => {
      // The label is wider than the cell and lies above the row; the value fits.
      const opts = { value: 46000, formatCode, rowHeight: 15 };
      const texts = cell(formatCode.includes('yyyy') ? 80 : 48, { ...opts, alignV: 'bottom' });
      expect(hashes(cell(formatCode.includes('yyyy') ? 80 : 48, { ...opts, alignV: 'top' }))).toHaveLength(1);
      expect(hashes(texts)).toHaveLength(0);
      expect(texts.some((text) => /^46000$|^2025-12-09$/u.test(text))).toBe(true);
    });

  it('ignores a hidden label line below the number', () => {
    const opts = { value: 12345, formatCode: '0"\nUSDOLLARS 💵"', rowHeight: 15 };
    expect(cell(48, { ...opts, alignV: 'top' })).toContain('12345');
    expect(hashes(cell(48, { ...opts, alignV: 'bottom' }))).toHaveLength(1);
  });

  it('checks the number alone on a line it shares with a label', () => {
    // The label leads the line; the digits are the 35 px at its right end.
    for (const formatCode of ['"💵 "0', '"USD "0', '"(a-b) "0']) {
      const opts = { value: 12345, formatCode };
      const width = formatCode.startsWith('"(') ? 55 : 48;
      expect(hashes(cell(width, opts))).toHaveLength(0);
      expect(hashes(cell(width, { ...opts, alignH: 'left' }))).toHaveLength(1);
      expect(hashes(cell(36, opts))).toHaveLength(1);
    }
    expect(hashes(cell(48, { value: 12345, formatCode: '0" kg"', alignH: 'left' }))).toHaveLength(0);
    expect(hashes(cell(48, { value: 12345, formatCode: '0" kg"' }))).toHaveLength(1);
  });

  // Round 10: only a bidi run analysis could place the number beside such a label.
  it.each(['"מחיר "0', '"سعر "0', '"\u200Ekg "0', '0" \u2067kg\u2069"'])('leaves a line with the bidi label %j to the clip', formatCode => {
    for (const readingOrder of [1, 2] as const) for (const alignH of ['left', 'right'] as const) {
      const texts = cell(48, { value: 12345, formatCode, alignH, readingOrder });
      expect(hashes(texts)).toHaveLength(0);
      expect(texts.some((text) => text.includes('12345'))).toBe(true);
    }
  });

  it('leaves a date section that emits no field to the clip', () => {
    for (const formatCode of ['g"CLOSING DATE IN UTC"', '"CLOSING DATE"', 'g"-"gg/']) {
      expect(hashes(cell(60, { value: 46000, formatCode }))).toHaveLength(0);
    }
    expect(hashes(cell(60, { value: 46000, formatCode: '"CLOSING "yyyy-mm-dd', alignH: 'left' }))).toHaveLength(1);
  });

  it('does not hide a sign that shares its line with a literal', () => {
    const opts = { formatCode: '"$\n"0', rowHeight: 15, alignV: 'bottom' as const };
    expect(cell(60, { ...opts, value: 12345 })).toContain('12345');
    const negative = cell(60, { ...opts, value: -12345 });
    expect(hashes(negative)).toHaveLength(1);
    expect(negative).not.toContain('12345');
    expect(cell(60, { ...opts, value: -12345, rowHeight: 30 })).toEqual(expect.arrayContaining(['-$', '12345']));
  });

  // Round 6: hashes report the value from either merge path.
  it.each(both)('reports the value behind hashes in a merge (anchor offscreen: %s)', anchorOffscreen => {
    const runs: XlsxTextRunInfo[] = [];
    const texts = paint({ value: 123456, formatCode: '0', verticalMerge: true, anchorOffscreen, charWidth: 3,
      onTextRun: (run) => runs.push(run) });
    expect(hashes(texts)).toHaveLength(1);
    expect(runs).toEqual([expect.objectContaining({ cellRef: 'A1', text: '123456', width: 24, height: 60 })]);
  });

  // Round 5: each drawn line is checked, and hashes keep the reported value.
  it('checks every line of a quoted line feed', () => {
    const runs: XlsxTextRunInfo[] = [];
    const opts = { value: 12345, formatCode: '"USD\n"0', onTextRun: (run: XlsxTextRunInfo) => runs.push(run) };
    expect(cell(38, opts)).toEqual(expect.arrayContaining(['USD', '12345']));
    const texts = cell(24, opts);
    expect(hashes(texts)).toHaveLength(1);
    expect(texts).not.toContain('12345');
    expect(runs.map(run => run.text)).toEqual(['USD\n12345', 'USD\n12345']);
    expect(runs[1]).toMatchObject({ cellRef: 'A1', width: 24 });
  });

  it('reports the formatted value and the cell bounds when hashes are painted', () => {
    const runs: XlsxTextRunInfo[] = [];
    const opts = { anchorOffscreen: false, charWidth: 2, formatCode: '0.000',
      onTextRun: (run: XlsxTextRunInfo) => runs.push(run) };
    expect(paint({ ...opts, value: 1 })).toContain('1.000');
    expect(hashes(paint({ ...opts, value: 123456.789 }))).toHaveLength(1);
    expect(runs).toHaveLength(2);
    expect(runs[0]).toMatchObject({ cellRef: 'A1', text: '1.000' });
    expect(runs[1]).toEqual({ ...runs[0], text: '123456.789' });
  });

  it.each(both)('checks a wrapped number line by line (anchor offscreen: %s)', anchorOffscreen => {
    const opts = { anchorOffscreen, charWidth: 1, wrap: true };
    // An unbreakable number wider than three 8 px columns.
    const texts = paint({ ...opts, value: 123456789 });
    expect(hashes(texts)).toHaveLength(1);
    expect(texts.join('')).not.toContain('123456789');
    expect(paint({ ...opts, value: 123 })).toContain('123');
    // Lines that each fit keep their wrapped layout.
    expect(paint({ ...opts, value: 12, formatCode: '"ab "0' })).toEqual(expect.arrayContaining(['ab', '12']));
  });

  it('measures a super/subscript number in the font each path paints it in', () => {
    for (const script of [{ superscript: true }, { subscript: true }]) {
      // Nine 4 px characters at the reduced size fit 48 px; the off-screen
      // pre-pass paints at full size, where no General form fits 21 px.
      expect(paint({ value: 123456789, formatCode: '0', charWidth: 2, anchorOffscreen: false, ...script })).toContain('123456789');
      expect(hashes(paint({ value: 123456789, formatCode: '0', charWidth: 2, anchorOffscreen: true, ...script }))).toHaveLength(1);
    }
  });

  it.each(both)('fits the plain line the off-screen pre-pass draws for rotated or shrunk text (shrink: %s)', shrink => {
    const opts = { value: 123456.789, formatCode: '0.000', anchorOffscreen: true, ...(shrink ? { shrink } : { rotation: 45 }) };
    expect(paint({ ...opts, charWidth: 4 })).toContain('123456.789');
    expect(hashes(paint({ ...opts, charWidth: 1 }))).toHaveLength(1);
  });
});

describe('General numbers that their cell would clip (issue #2592)', () => {
  // Rounds 2 and 3: an explicit `@`, built-in 49 and a malformed `General,`.
  it.each([{ formatCode: '@' }, { numFmtId: 49 }, { formatCode: 'General,' }])(
    'fits numeric %j and preserves stored text', format => {
      const opts = { ...format, value: 12345.678 };
      expect(cell(45, opts)).toContain('12346');
      expect(hashes(cell(37, opts))).toHaveLength(1);
      expect(cell(37, { ...opts, value: '00123.678' })).toContain('00123.678');
    },
  );

  it('keeps the text of built-in 49 while the cell shows it whole', () => {
    expect(cell(200, { value: 0.1 + 0.2, numFmtId: 49 })).toContain('0.30000000000000004');
    expect(cell(45, { value: 0.1 + 0.2, numFmtId: 49 })).toContain('0.3');
  });

  it.each(both)('fits the signed built-in text fallback in a merge (offscreen: %s)', anchorOffscreen => {
    const opts = { value: -12345.678, numFmtId: 49, anchorOffscreen, verticalMerge: true };
    expect(paint({ ...opts, charWidth: 45 / 8 })).toContain('-12346');
    expect(hashes(paint({ ...opts, charWidth: 44 / 8 }))).toHaveLength(1);
  });

  // Round 1: every candidate carries its literals to the aligned clip.
  it.each(['General" k"', 'General," k"'])('fits the complete suffix of %s before the right anchor', formatCode => {
    const opts = { value: 12.345678, formatCode };
    expect(cell(200, opts)).toContain('12.345678 k');
    // Six 7 px advances fit exactly before the 3 px right inset.
    expect(cell(45, opts)).toContain('12.3 k');
    expect(cell(44, opts)).toContain('12 k');
  });

  it('shortens the complete General section before showing overflow', () => {
    const opts = { value: 123456789.5, anchorOffscreen: false, formatCode: '"USD "General' };
    expect(paint({ ...opts, charWidth: 3 })).toContain('USD 1E+08');
    // The clip takes the label alone, as it does text.
    expect(paint({ ...opts, value: 123456789, charWidth: 3 })).toContain('USD 123456789');
    expect(hashes(paint({ ...opts, charWidth: 2 }))).toHaveLength(1);
  });

  it('paints hashes once the shortest General form is clipped', () => {
    // An 11 px column misses the 6 px text area but shows the digit whole
    // before the right anchor; a 9 px column clips it.
    expect(cell(11, { value: 7 })).toContain('7');
    expect(hashes(cell(9, { value: 7 }))).toEqual(['#']);
  });

  it.each(both)('fills with hashes when no General form fits (anchor offscreen: %s)', anchorOffscreen => {
    const texts = paint({ value: 123456789, anchorOffscreen, charWidth: 1 });
    expect(hashes(texts)).toHaveLength(1);
    expect(texts).not.toContain('1E+08');
  });
});

describe('General numbers in a merged cell (issue #2179)', () => {
  it.each(both)('shortens to the merged width (anchor offscreen: %s)', (anchorOffscreen) => {
    // Three 3-character columns leave room for nine 7 px characters.
    const narrow = paint({ value: Math.PI, anchorOffscreen, charWidth: 3 });
    expect(narrow).toContain('3.1415927');
    expect(narrow).not.toContain('3.141592654');
  });

  it('shortens identically whether the anchor is on screen or not, icon included', () => {
    for (const icon of [false, true]) {
      const shown = (anchorOffscreen: boolean) =>
        paint({ value: Math.PI, anchorOffscreen, charWidth: 3, icon }).filter((t) => t.startsWith('3'));
      expect(shown(true)).toEqual(shown(false));
    }
    // The icon reserves width, so the icon cell shows a shorter form.
    const plain = paint({ value: Math.PI, anchorOffscreen: true, charWidth: 3 }).find((t) => t.startsWith('3'));
    const iconed = paint({ value: Math.PI, anchorOffscreen: true, charWidth: 3, icon: true }).find((t) => t.startsWith('3'));
    expect((iconed ?? '').length).toBeLessThan((plain ?? '').length);
  });

  it.each(both)('keeps the shortest form while the cell shows it whole (anchor offscreen: %s)', (anchorOffscreen) => {
    // Three 13 px columns: 34 px of text area, 36 px before the right anchor.
    expect(paint({ value: 123456789, charWidth: 13 / 8, anchorOffscreen })).toContain('1E+08');
  });
});
