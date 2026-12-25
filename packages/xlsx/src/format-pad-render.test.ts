import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import { formatCellValueWithColor } from './number-format.js';
import type { Cell, Styles, Worksheet } from './types.js';

const ACCOUNTING = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)';
const styles = {
  fonts: [{ name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null }],
  fills: [], borders: [], dxfs: [],
  numFmts: [{ numFmtId: 164, formatCode: ACCOUNTING }],
  cellXfs: [0, 164].map(numFmtId => ({ fontId: 0, fillId: 0, borderId: 0, numFmtId, alignH: null })),
} as unknown as Styles;

/** Where a value is drawn, with glyphs of 7 px, `(` and `)` 10 and a space 4. */
function drawnAt(value: Cell['value'], styleIndex: number): number {
  const at: number[] = [];
  const width = (text: string) => [...text].reduce((sum, ch) => sum + (ch === ' ' ? 4 : '()'.includes(ch) ? 10 : 7), 0);
  const noop = () => {};
  const target: Record<string | symbol, unknown> = {
    canvas: { width: 300, height: 100 },
    measureText: (text: string) => ({ width: width(text) }),
    fillText: (text: string, x: number) => { if (/Total|234/.test(text)) at.push(x); },
  };
  const ctx = new Proxy(target, {
    get: (t, key) => key in t ? t[key] : noop,
    set: (t, key, v) => { t[key] = v; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderViewport(ctx, {
    name: 'Sheet1', rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex, value }] }],
    colWidths: { 1: 20 }, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [], conditionalFormats: [],
  } as unknown as Worksheet, styles, { row: 1, col: 1, rows: 1, cols: 1 });
  return at[0];
}

// ECMA-376 §18.8.30: `_x` leaves a space the width of `x`.
describe('number-format `_x` pads at the cell edge', () => {
  it('insets a text by the width of the pad character and keeps the string', () => {
    const value = { type: 'text' as const, text: 'Total' };
    expect(drawnAt(value, 1) - drawnAt(value, 0)).toBe(10);
    const formatted = formatCellValueWithColor({ row: 1, col: 1, styleIndex: 1, value } as Cell, styles);
    expect(formatted).toEqual({ text: 'Total', pads: { start: '(', end: ')' } });
  });

  it('reads no pad inside quotes', () => {
    const format = (value: Cell['value'], formatCode: string) => formatCellValueWithColor(
      { row: 1, col: 1, styleIndex: 1, value } as Cell,
      { ...styles, numFmts: [{ numFmtId: 164, formatCode }] } as Styles,
    );
    expect(format({ type: 'text', text: 'T' }, '@"a_"')).toEqual({ text: 'Ta_' });
    expect(format({ type: 'number', number: 5 }, '0"a_"')).toEqual({ text: '5a_' });
    expect(format({ type: 'text', text: 'T' }, '@"a"_)')).toEqual({ text: 'Ta', pads: { end: ')' } });
  });

  it('moves a number by what the pad has beyond the space in its text', () => {
    // `1,234 ` ends 10 - 4 px before where `(1,234)` ends: the digits line up.
    const positive = drawnAt({ type: 'number', number: 1234 }, 1);
    const negative = drawnAt({ type: 'number', number: -1234 }, 1);
    expect(negative - positive).toBe(6);
  });
});
