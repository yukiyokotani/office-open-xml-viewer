import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { Styles, Worksheet, XlsxTextRunInfo } from './types.js';

/** Paints one number in a merged A1:C1 of `charWidth`-character columns and
 *  returns the texts drawn. The anchor is on screen, or scrolled out of view
 *  with the merge still visible (issue #2179). */
function paint(opts: {
  value: number | string; anchorOffscreen: boolean; charWidth: number; single?: boolean;
  indent?: number; alignH?: 'left' | 'center' | 'distributed'; rtl?: boolean;
  hashWidth?: number; verticalMerge?: boolean; onIcon?: () => void;
  onPaint?: (text: string, font: string, x: number) => void;
  numFmtId?: number; icon?: boolean; wrap?: boolean; formatCode?: string; shrink?: boolean;
  onTextRun?: (run: XlsxTextRunInfo) => void;
  onHash?: (x: number, font: string, clipRight: number) => void;
  superscript?: boolean; subscript?: boolean; centerAcross?: boolean;
  onScale?: (x: number) => void;
}): string[] {
  const texts: string[] = [];
  const noop = () => {};
  let clipRight = Infinity;
  const ctx = new Proxy({
    canvas: { width: 600, height: 300 },
    rect: (x: number, _y: number, w: number) => { clipRight = x + w; },
    measureText: (text: string) => {
      const advance = text === '#' && opts.hashWidth ? opts.hashWidth : String(ctx.font).includes('10px') ? 4 : 7;
      return { width: text.length * advance };
    },
    fill: () => opts.onIcon?.(),
    transform: (x: number) => opts.onScale?.(x),
    fillText: (text: string, x: number) => {
      if (/^#+$/u.test(text)) opts.onHash?.(x, ctx.font, clipRight);
      opts.onPaint?.(text, ctx.font, x);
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
      shrinkToFit: opts.shrink, indent: opts.indent, alignH: opts.centerAcross ? 'centerContinuous' : opts.alignH,
    }] as Styles['cellXfs'],
    numFmts: opts.formatCode ? [{ numFmtId: 164, formatCode: opts.formatCode }] : [],
  };
  const w = opts.charWidth;
  const ws = {
    name: 'General', rightToLeft: opts.rtl,
    rows: [{ index: 1, height: null, cells: [
      { row: 1, col: 1, styleIndex: 0, value: typeof opts.value === 'string'
        ? { type: 'text', text: opts.value } : { type: 'number', number: opts.value } },
    ] }],
    colWidths: { 1: w, 2: w, 3: w }, rowHeights: {},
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

  it('fits against the painted anchor, ignoring an implicit right-aligned indent', () => {
    const opts = { value: 123, single: true, anchorOffscreen: false, indent: 1, charWidth: 3, formatCode: '0' };
    expect(paint(opts)).toContain('123');
    expect(hashes(paint({ ...opts, alignH: 'left', charWidth: 5 }))).toHaveLength(1);
    expect(paint({ ...opts, alignH: 'center', charWidth: 21 / 8 })).toContain('123');
    expect(hashes(paint({ ...opts, charWidth: 23 / 8 }))).toEqual(['##']);
  });

  it.each(['yyyy-mm-dd', 'General,'])('fills the cell when indent leaves no room for %s', formatCode => {
    const texts = paint({ value: 12345678901, single: true, anchorOffscreen: false,
      charWidth: 3, alignH: 'left', indent: 1, formatCode });
    expect(hashes(texts)).toEqual(['##']);
  });

  it('paints no digits or hashes over an icon consuming the entire cell', () => {
    const runs: XlsxTextRunInfo[] = [];
    const texts = paint({ value: 789, single: true, icon: true, anchorOffscreen: false, charWidth: 1,
      onTextRun: run => runs.push(run) });
    expect(hashes(texts)).toEqual([]);
    expect(texts).not.toContain('789');
    expect(runs).toMatchObject([{ text: '789', width: 8 }]);
  });

  it.each(both)('paints the icon that forces overflow in a 16px A1:A3 merge (anchor offscreen: %s)', anchorOffscreen => {
    const opts = { value: 1, formatCode: '0', verticalMerge: true, anchorOffscreen, charWidth: 2 };
    const runs: XlsxTextRunInfo[] = [];
    expect(hashes(paint({ ...opts, onTextRun: run => runs.push(run) }))).toEqual([]);
    expect(runs).toMatchObject([{ cellRef: 'A1', text: '1', width: 16 }]);
    let icons = 0;
    expect(hashes(paint({ ...opts, icon: true, onIcon: () => icons++ }))).toEqual(['#']);
    expect(icons).toBe(1);
  });

  it.each([{ formatCode: '@' }, { numFmtId: 49 }, { formatCode: 'General,' }])(
    'fits numeric %j up to the last pixel and preserves stored text', format => {
      const opts = { ...format, value: 12345.678, anchorOffscreen: false, single: true };
      expect(paint({ ...opts, charWidth: 45 / 8 })).toContain('12346');
      expect(paint({ ...opts, charWidth: 38 / 8 })).toContain('12346');
      expect(hashes(paint({ ...opts, charWidth: 37 / 8 }))).toHaveLength(1);
      expect(paint({ ...opts, charWidth: 37 / 8, value: '00123.678' })).toContain('00123.678');
    },
  );

  it.each(both)('fits the signed built-in text fallback in a merge (offscreen: %s)', anchorOffscreen => {
    const opts = { value: -12345.678, numFmtId: 49, anchorOffscreen, verticalMerge: true };
    expect(paint({ ...opts, charWidth: 45 / 8 })).toContain('-12346');
    expect(hashes(paint({ ...opts, charWidth: 44 / 8 }))).toHaveLength(1);
  });

  it.each(['General" k"', 'General," k"'])('fits the complete suffix of %s before the right anchor', formatCode => {
    const opts = { value: 12.345678, formatCode, anchorOffscreen: false, single: true };
    // Six 7px advances fit exactly before the 3px right inset.
    expect(paint({ ...opts, charWidth: 45 / 8 })).toContain('12.3 k');
    expect(paint({ ...opts, charWidth: 44 / 8 })).toContain('12 k');
  });

  it('uses the aligned clip for a digit that misses the General padding budget', () => {
    const opts = { value: 7, single: true, anchorOffscreen: false };
    // With an 8px MDW, an 11px column has 6px after both margins but
    // 8px before the right anchor. A 9px column clips the 7px digit.
    expect(paint({ ...opts, charWidth: 11 / 8 })).toContain('7');
    expect(hashes(paint({ ...opts, charWidth: 9 / 8 }))).toEqual(['#']);
  });

  it.each(both)('tries the narrowest exponent before hashes (anchor offscreen: %s)', (anchorOffscreen) => {
    // Three 13px columns give 34px padded or 36px up to the right anchor.
    expect(paint({ value: 123456789, charWidth: 13 / 8, anchorOffscreen })).toContain('1E+08');
  });

  it.each(both)('fits super/subscripts in their rounded paint font (anchor offscreen: %s)', anchorOffscreen => {
    for (const script of [{ superscript: true }, { subscript: true }]) {
      const fonts: string[] = [];
      const texts = paint({ value: 123456789, charWidth: 2, anchorOffscreen, ...script,
        onPaint: (text, font) => { if (text === '123456789') fonts.push(font); } });
      expect(texts).toContain('123456789');
      expect(fonts[0]).toContain('10px');
    }
  });

  it('keeps offscreen plain text paint at the original size after fitting', () => {
    const fonts: string[] = [];
    for (const superscript of both) {
      paint({ value: 'abc', charWidth: 3, anchorOffscreen: true, superscript,
        onPaint: (text, font) => { if (text === 'abc') fonts.push(font); } });
    }
    expect(fonts).toHaveLength(2);
    expect(fonts[1]).toBe(fonts[0]);
  });

  it.each(both)('fills with hashes when no General form fits (anchor offscreen: %s)', (anchorOffscreen) => {
    const texts = paint({ value: 123456789, anchorOffscreen, charWidth: 1 });
    expect(hashes(texts)).toHaveLength(1);
    expect(texts).not.toContain('1E+08');
  });

  it.each(both)('reports the value and the same anchor bounds for hashes (anchor offscreen: %s)', anchorOffscreen => {
    const runs: XlsxTextRunInfo[] = [];
    const opts = { anchorOffscreen, charWidth: 2, formatCode: '0.000',
      onTextRun: (run: XlsxTextRunInfo) => runs.push(run) };
    expect(paint({ ...opts, value: 1 })).toContain('1.000');
    expect(hashes(paint({ ...opts, value: 123456.789 }))).toHaveLength(1);
    expect(runs).toHaveLength(2);
    expect(runs[0]).toMatchObject({ cellRef: 'A1', text: '1.000' });
    expect(runs[1]).toEqual({ ...runs[0], text: '123456.789' });
  });

  it.each(both)('marks overflow instead of clipping leading digits of an explicit format (anchor offscreen: %s)', (anchorOffscreen) => {
    const texts = paint({ value: 123456.789, anchorOffscreen, charWidth: 1, formatCode: '0.000' });
    expect(hashes(texts)).toHaveLength(1);
    expect(texts).not.toContain('123456.789');
  });

  it.each(both)('keeps a fitting signed decimal and marks a wider one (anchor offscreen: %s)', (anchorOffscreen) => {
    const opts = { anchorOffscreen, charWidth: 2, formatCode: '0.0' };
    expect(paint({ ...opts, value: -12.3 })).toContain('-12.3');
    expect(hashes(paint({ ...opts, value: -12345.6 }))).toHaveLength(1);
  });

  it('preserves the sign and precision of a number that can use the opposite margin', () => {
    // Three 16px columns, six 7px characters plus a 3px inset.
    const opts = { anchorOffscreen: false, charWidth: 2, formatCode: '0.0' };
    expect(paint({ ...opts, value: -123.4 })).toContain('-123.4');
  });

  it('shortens the complete General section before showing overflow', () => {
    const opts = { value: 123456789, anchorOffscreen: false, formatCode: '"USD "General' };
    expect(paint({ ...opts, charWidth: 3 })).toContain('USD 1E+08');
    expect(hashes(paint({ ...opts, charWidth: 2 }))).toHaveLength(1);
    expect(hashes(paint({ ...opts, charWidth: 0.25 }))).toEqual(['#']);
  });

  it('keeps the overflow marker out of the conditional icon', () => {
    const xs: number[] = [];
    for (const icon of [false, true]) {
      paint({ value: 12345678, anchorOffscreen: false, charWidth: 2, icon, formatCode: '0.0', onHash: x => xs.push(x) });
    }
    expect(xs).toHaveLength(2);
    expect(xs[1]).toBeGreaterThan(xs[0]!);
  });

  it('stops the hash fill before the icon in an RTL selection', () => {
    const runs: XlsxTextRunInfo[] = [];
    let start = 0;
    const texts = paint({ value: 123456789, anchorOffscreen: false, charWidth: 2, formatCode: '0.0',
      rtl: true, centerAcross: true, icon: true, onHash: x => { start = x; }, onTextRun: run => runs.push(run) });
    expect(hashes(texts)).toEqual(['###']);
    expect(start + 3 * 7).toBeLessThanOrEqual(runs[0]!.x);
  });

  it('clips even one oversized hash before an interior icon', () => {
    const runs: XlsxTextRunInfo[] = [];
    let right = Infinity;
    const texts = paint({ value: 123456789, anchorOffscreen: false, charWidth: 2, formatCode: '0.0',
      rtl: true, centerAcross: true, icon: true, hashWidth: 48,
      onHash: (_x, _font, edge) => { right = edge; }, onTextRun: run => runs.push(run) });
    expect(hashes(texts)).toEqual(['#']);
    expect(right).toBe(runs[0]!.x);
  });

  it('starts distributed digits past the icon', () => {
    const runs: XlsxTextRunInfo[] = [];
    let start = 0;
    paint({ value: 12, anchorOffscreen: false, charWidth: 2, alignH: 'distributed', icon: true,
      onPaint: (text, _font, x) => { if (text === '12') start = x; }, onTextRun: run => runs.push(run) });
    expect(start).toBeGreaterThanOrEqual(runs[0]!.x + 2 + 11);
  });

  it('uses the whole center-across-selection span for the marker', () => {
    const texts = paint({ value: 123456789, anchorOffscreen: false, charWidth: 2, formatCode: '0.0', centerAcross: true });
    expect(hashes(texts)).toEqual(['######']);
  });

  it.each(both)('scales the full value around the right anchor (anchor offscreen: %s)', anchorOffscreen => {
    const scales: number[] = [];
    const texts = paint({ value: 12345.6, anchorOffscreen, charWidth: 2, formatCode: '0.0',
      shrink: true, indent: 1, onScale: scale => scales.push(scale) });
    expect(texts).toContain('12345.6');
    expect(scales).toEqual([45 / 49]);
  });

  it('uses the same superscript face for overflow markers after scrolling', () => {
    const fonts: string[] = [];
    for (const anchorOffscreen of both) {
      paint({ anchorOffscreen, charWidth: 1, formatCode: '0.0', value: 123456789,
        superscript: true, onHash: (_, font) => fonts.push(font) });
    }
    expect(fonts).toHaveLength(2);
    expect(fonts[0]).toBe(fonts[1]);
  });

  it.each(both)('leaves a wrapped cell to the wrap painter (anchor offscreen: %s)', (anchorOffscreen) => {
    const texts = paint({ value: 123456789, anchorOffscreen, charWidth: 1, wrap: true });
    expect(hashes(texts)).toHaveLength(0);
    expect(texts).not.toContain('1E+08');
    expect(texts.join('')).toContain('123456789');
  });
});
