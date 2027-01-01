import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { CellValue, Styles, Worksheet } from './types.js';

// Where the text of a cell is placed. The oracles are Windows Excel PDF
// exports of the control workbooks of issue #2592, restated with a synthetic
// font: every glyph is half an em, a space a quarter, and the descent a fifth.
// 11 pt is 14.67 px exact, so a space is 4 px and a digit 7; it paints at 15 px.

interface Painted { text: string; left: number; right: number; baseline: number; scaleX: number; scaleY: number }

const CELL_PX = 100;
const PAD = 3;

function paint(value: CellValue, xf: Record<string, unknown>, opts: {
  formatCode?: string; px?: number; cellScale?: number; size?: number; merged?: boolean; scrolled?: boolean;
} = {}): Painted {
  const drawn: Painted[] = [];
  const noop = () => {};
  let m = { a: 1, d: 1, e: 0, f: 0 };
  const saved: (typeof m)[] = [];
  const target: Record<string | symbol, unknown> = {
    canvas: { width: 2000, height: 600 },
    font: '10px sans-serif', textAlign: 'left', textBaseline: 'alphabetic',
    measureText(this: { font: string }, text: string) {
      const px = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? 10);
      const width = [...text].reduce((sum, ch) => sum + (ch === ' ' ? 0.25 : 0.5) * px, 0);
      return { width, fontBoundingBoxDescent: 0.2 * px };
    },
    save: () => { saved.push({ ...m }); },
    restore: () => { m = saved.pop() ?? { a: 1, d: 1, e: 0, f: 0 }; },
    transform: (a: number, _b: number, _c: number, d: number, e: number, f: number) => {
      m = { a: m.a * a, d: m.d * d, e: m.e + m.a * e, f: m.f + m.d * f };
    },
    fillText(this: { font: string; textAlign: string; textBaseline: string }, text: string, x: number, y: number) {
      const px = Number(/([\d.]+)px/.exec(this.font)?.[1] ?? 10);
      const width = [...text].reduce((sum, ch) => sum + (ch === ' ' ? 0.25 : 0.5) * px, 0);
      const start = this.textAlign === 'right' ? x - width : this.textAlign === 'center' ? x - width / 2 : x;
      const base = this.textBaseline === 'bottom' ? y - 0.2 * px : y;
      drawn.push({
        text, left: m.a * start + m.e, right: m.a * (start + width) + m.e, baseline: m.d * base + m.f,
        scaleX: m.a, scaleY: m.d,
      });
    },
  };
  target.measureText = (target.measureText as (text: string) => unknown).bind(target);
  target.fillText = (target.fillText as (...args: unknown[]) => void).bind(target);
  const ctx = new Proxy(target, {
    get: (t, key) => key in t ? t[key] : noop,
    set: (t, key, v) => { t[key] = v; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const font = (size: number) =>
    ({ name: 'Synthetic', size, bold: false, italic: false, underline: false, strike: false, color: null });
  const styles = {
    fonts: [font(11), font(opts.size ?? 11)], fills: [], borders: [], dxfs: [],
    cellXfs: [{ fontId: 1, fillId: 0, borderId: 0, numFmtId: opts.formatCode ? 164 : 0, alignH: null, ...xf }],
    numFmts: opts.formatCode ? [{ numFmtId: 164, formatCode: opts.formatCode }] : [],
  } as unknown as Styles;
  const width = (opts.px ?? CELL_PX) / 7;
  const ws = {
    name: 'Sheet1',
    rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex: 0, value }] }],
    colWidths: { 1: width, 2: width }, rowHeights: {},
    defaultColWidth: 8.43, defaultRowHeight: 15,
    // The Normal style has another font size than the first font.
    defaultFontFamily: 'Synthetic', defaultFontSize: 11, normalFontSize: 22,
    mergeCells: opts.merged ? [{ top: 1, left: 1, bottom: 1, right: 2 }] : [],
    freezeRows: 0, freezeCols: 0, images: [], charts: [], conditionalFormats: [],
  } as unknown as Worksheet;
  renderViewport(ctx, ws, styles, { row: 1, col: opts.scrolled ? 2 : 1, rows: 1, cols: 2 }, { cellScale: opts.cellScale });
  // The headers are painted after the cells; positions are taken from the
  // left edge of the first painted column.
  const headerW = 50 * (opts.cellScale ?? 1);
  const { left, right, ...rest } = drawn[0];
  return { ...rest, left: left - headerW, right: right - headerW };
}

const number = (value: number): CellValue => ({ type: 'number', number: value });
const text = (value: string): CellValue => ({ type: 'text', text: value });

describe('a number under a format with a text section alone', () => {
  it.each(['@', '"ID "@'])('starts at the left padding under %s, as the same string does', (formatCode) => {
    expect(paint(number(12345), {}, { formatCode }).left).toBeCloseTo(PAD, 6);
    expect(paint(text('12345'), {}, { formatCode: '@' }).left).toBeCloseTo(PAD, 6);
  });

  it('starts there under built-in format 49', () => {
    expect(paint(number(12345), { numFmtId: 49 }).left).toBeCloseTo(PAD, 6);
  });

  it('keeps an authored alignment, and the right edge under any other format', () => {
    expect(paint(number(12345), { alignH: 'right' }, { formatCode: '@' }).right).toBeCloseTo(CELL_PX - PAD, 6);
    expect(paint(number(12345), {}).right).toBeCloseTo(CELL_PX - PAD, 6);
    expect(paint(number(12345), {}, { formatCode: '0;-0;0;@' }).right).toBeCloseTo(CELL_PX - PAD, 6);
  });
});

describe('the indent of a cell (§18.8.1: three spaces of the first font a level)', () => {
  it.each([1, 2, 3])('moves a left-aligned value %i levels in from the left', (indent) => {
    expect(paint(text('ab'), { indent, alignH: 'left' }).left).toBeCloseTo(PAD + indent * 12, 6);
    expect(paint(text('ab'), { indent }).left).toBeCloseTo(PAD + indent * 12, 6);
  });

  it.each([1, 2, 3])('moves a right-aligned value, and a General number, %i levels in from the right', (indent) => {
    const right = CELL_PX - PAD - indent * 12;
    expect(paint(text('ab'), { indent, alignH: 'right' }).right).toBeCloseTo(right, 6);
    expect(paint(number(12), { indent, alignH: 'right' }).right).toBeCloseTo(right, 6);
    expect(paint(number(12), { indent }).right).toBeCloseTo(right, 6);
  });

  it('is measured in the first font, not that of the cell or the Normal style, and scales with the zoom', () => {
    expect(paint(text('ab'), { indent: 1, alignH: 'left' }, { size: 22 }).left).toBeCloseTo(PAD + 12, 6);
    expect(paint(text('ab'), { indent: 1, alignH: 'left' }, { cellScale: 2 }).left).toBeCloseTo(PAD + 24, 6);
  });

  it('takes its width from the text area of a number on either side', () => {
    // Five digits show from 40 px, and from 52 with one level.
    for (const alignH of ['left', 'right', null]) {
      expect(paint(number(12345), { indent: 1, alignH }, { formatCode: '0', px: 52 }).text).toBe('12345');
      expect(paint(number(12345), { indent: 1, alignH }, { formatCode: '0', px: 51 }).text).toMatch(/^#+$/);
    }
  });
});

describe('the "#" fill of a number', () => {
  it('is centred in the cell under every alignment and indent', () => {
    for (const xf of [{}, { alignH: 'left' }, { alignH: 'right' }, { alignH: 'center' },
      { alignH: 'left', indent: 3 }, { alignH: 'right', indent: 2 }]) {
      const fill = paint(number(1234567), xf, { formatCode: '0', px: 38 });
      expect(fill.text).toBe('####');
      expect((fill.left + fill.right) / 2).toBeCloseTo(19, 6);
    }
  });
});

describe('Shrink to fit', () => {
  const shrink = { shrinkToFit: true };

  it.each([['left', PAD], ['right', 47], ['center', 25]] as const)('lowers the text size in both axes at the %s anchor', (alignH, anchor) => {
    // 20 glyphs of 7.5 px in the 44 px between the paddings.
    const fitted = paint(text('x'.repeat(20)), { ...shrink, alignH }, { px: 50 });
    expect(fitted.scaleX).toBeCloseTo(44 / 150, 10);
    expect(fitted.scaleY).toBe(fitted.scaleX);
    const at = alignH === 'left' ? fitted.left : alignH === 'right' ? fitted.right : (fitted.left + fitted.right) / 2;
    expect(at).toBeCloseTo(anchor, 6);
  });

  it('keeps the baseline of a bottom-aligned line', () => {
    const full = paint(text('xx'), shrink, { px: 50 });
    const fitted = paint(text('x'.repeat(20)), shrink, { px: 50 });
    expect(full.scaleY).toBe(1);
    expect(fitted.baseline).toBeCloseTo(full.baseline, 6);
  });

  it('does not apply to a wrapped text (§18.8.1)', () => {
    expect(paint(text('xxxxx xxxxx xxxxx'), { ...shrink, wrapText: true }, { px: 50 }).scaleX).toBe(1);
  });

  it('applies to a merged cell whose anchor is scrolled out of view', () => {
    const value = text('x'.repeat(40));
    const seen = paint(value, shrink, { px: 50, merged: true });
    const scrolled = paint(value, shrink, { px: 50, merged: true, scrolled: true });
    expect(scrolled.scaleX).toBeCloseTo(seen.scaleX, 10);
    expect(scrolled.scaleY).toBeCloseTo(seen.scaleY, 10);
    expect(scrolled.left).toBeCloseTo(seen.left - 50, 6);
  });
});
