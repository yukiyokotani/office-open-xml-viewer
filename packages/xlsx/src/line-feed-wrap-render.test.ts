import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { CellValue, Styles, Worksheet } from './types.js';

// What Excel paints for a line feed with and without Wrap Text, and for a
// number in a wrapped cell (ECMA-376 §18.8.1 `wrapText`). The expectations
// are the PDF and Range.Text of control workbooks opened in Excel for
// Windows (issue #2592): a text cell "top<LF>bottom" and the number format
// "USD"<LF>0 in rows of one and of three lines, bottom and top aligned, and
// numbers whose format has a space in columns narrower than their text.

interface Drawn { text: string; x: number; y: number }

/** Paints one cell (A1) and returns the texts drawn in it, with the text
 *  `onTextRun` reports. Every character is 7 px wide. */
function paint(opts: {
  value: CellValue; wrap?: boolean; formatCode?: string; alignV?: 'top';
  /** Column width in characters and row height in points. */
  charWidth?: number; rowHeight?: number;
  /** Worksheet.paragraphBreaks: the line feeds are paragraph boundaries. */
  paragraphBreaks?: boolean;
}): { drawn: Drawn[]; reported: string[] } {
  const drawn: Drawn[] = [];
  const reported: string[] = [];
  const noop = () => {};
  const ctx = new Proxy({
    canvas: { width: 600, height: 300 },
    measureText: (text: string) => ({ width: [...text].length * 7 }),
    fillText: (text: string, x: number, y: number) => { drawn.push({ text, x, y }); },
  } as Record<string | symbol, unknown>, {
    get: (target, key) => key in target ? target[key] : noop,
    set: (target, key, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const styles: Styles = {
    fonts: [{ name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null }],
    fills: [], borders: [], dxfs: [],
    cellXfs: [{
      fontId: 0, fillId: 0, borderId: 0, numFmtId: opts.formatCode ? 164 : 0,
      wrapText: opts.wrap === true, alignH: null, alignV: opts.alignV ?? null,
    }] as Styles['cellXfs'],
    numFmts: opts.formatCode ? [{ numFmtId: 164, formatCode: opts.formatCode }] : [],
  };
  const ws = {
    name: 'Sheet1', paragraphBreaks: opts.paragraphBreaks,
    rows: [{ index: 1, height: opts.rowHeight ?? null, cells: [{ row: 1, col: 1, styleIndex: 0, value: opts.value }] }],
    colWidths: { 1: opts.charWidth ?? 30 }, rowHeights: opts.rowHeight ? { 1: opts.rowHeight } : {},
    defaultColWidth: 8.43, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [], conditionalFormats: [],
  } as unknown as Worksheet;
  renderViewport(ctx, ws, styles, { row: 1, col: 1, rows: 1, cols: 1 }, { onTextRun: (run) => reported.push(run.text) });
  // The column and row headers are drawn after the cell.
  expect(drawn.splice(-2).map((d) => d.text)).toEqual(['A', '1']);
  return { drawn, reported };
}

const texts = (drawn: Drawn[]) => drawn.map((d) => d.text);
const text = (value: string): CellValue => ({ type: 'text', text: value });
const number = (value: number): CellValue => ({ type: 'number', number: value });

describe('a line feed without Wrap Text', () => {
  it.each([
    ['a one-line row', {}],
    ['a three-line row', { rowHeight: 45 }],
    ['a three-line row, top aligned', { rowHeight: 45, alignV: 'top' as const }],
  ])('paints a text on one line, the line feed taking no room (%s)', (_, layout) => {
    const { drawn, reported } = paint({ value: text('top\nbottom'), ...layout });
    expect(texts(drawn)).toEqual(['topbottom']);
    // The value keeps its line feed (Range.Text).
    expect(reported).toEqual(['top\nbottom']);
  });

  it('paints the runs of a rich text on one line', () => {
    const bold = { bold: true, italic: false, underline: false, strike: false, size: 11, color: null, name: null };
    const { drawn } = paint({ value: { type: 'text', text: 'top\nbottom', runs: [{ text: 'top\n', font: bold }, { text: 'bottom' }] } });
    expect(texts(drawn)).toEqual(['top', 'bottom']);
    expect(drawn[1].y).toBe(drawn[0].y);
    // "bottom" starts where "top" ends.
    expect(drawn[1].x - drawn[0].x).toBe(3 * 7);
  });

  it.each([{}, { rowHeight: 45 }])('paints a number whose format has one on one line (%o)', (layout) => {
    const { drawn, reported } = paint({ value: number(12345), formatCode: '"USD"\n0', ...layout });
    expect(texts(drawn)).toEqual(['USD12345']);
    expect(reported).toEqual(['USD\n12345']);
  });
});

describe('a line feed that is a paragraph boundary (Worksheet.paragraphBreaks)', () => {
  it('starts a line without Wrap Text, and only it does', () => {
    // Three characters wide: with Wrap Text the words would wrap too.
    const { drawn } = paint({ value: text('one two\nthree four'), paragraphBreaks: true, charWidth: 3, rowHeight: 45 });
    expect(texts(drawn)).toEqual(['one two', 'three four']);
    expect(drawn[1].y).toBeGreaterThan(drawn[0].y);
  });

  it('leaves a value without one on its line', () => {
    expect(texts(paint({ value: text('one two'), paragraphBreaks: true, charWidth: 3 }).drawn)).toEqual(['one two']);
  });
});

describe('Wrap Text', () => {
  it('breaks a text at its line feed', () => {
    const { drawn } = paint({ value: text('top\nbottom'), wrap: true, rowHeight: 45 });
    expect(texts(drawn)).toEqual(['top', 'bottom']);
    expect(drawn[1].y).toBeGreaterThan(drawn[0].y);
  });

  it('breaks a number at the line feed of its format', () => {
    const { drawn } = paint({ value: number(12345), formatCode: '"USD"\n0', wrap: true, rowHeight: 45 });
    expect(texts(drawn)).toEqual(['USD', '12345']);
    expect(drawn[1].y).toBeGreaterThan(drawn[0].y);
  });

  it.each([
    ['00" "000', 12345, '12 345'],
    ['"Total amount: "0', 12345, 'Total amount: 12345'],
    ['dddd, mmmm dd, yyyy', 45000, 'Wednesday, March 15, 2023'],
  ])('does not break a number at a space: %s', (formatCode, value, shown) => {
    // Three characters wide: a text of these words would wrap.
    const { drawn } = paint({ value: number(value), formatCode, wrap: true, charWidth: 3, rowHeight: 45 });
    expect(texts(drawn)).toEqual([shown]);
    expect(texts(paint({ value: text(shown), wrap: true, charWidth: 3, rowHeight: 45 }).drawn).length).toBeGreaterThan(1);
  });

  it('shortens a General number as it does without Wrap Text', () => {
    const shown = (wrap: boolean) => texts(paint({ value: number(12345.678), wrap, charWidth: 7 }).drawn);
    expect(shown(true)).toEqual(shown(false));
    expect(shown(true)).not.toContain('12345.678');
  });
});
