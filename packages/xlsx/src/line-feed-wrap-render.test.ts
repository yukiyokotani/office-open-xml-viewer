import { describe, expect, it } from 'vitest';
import { HEADER_H, HEADER_W, renderViewport } from './renderer.js';
import type { CellValue, Styles, Worksheet } from './types.js';

// What Excel paints for a line feed with and without Wrap Text, and for a
// number in a wrapped cell (ECMA-376 §18.8.1 `wrapText`). The expectations
// are the PDF and Range.Text of control workbooks opened in Excel for
// Windows (issue #2592): a text cell "top<LF>bottom" and the number format
// "USD"<LF>0 in rows of one and of three lines, bottom and top aligned, and
// numbers whose format has a space in columns narrower than their text.
// The rows of those workbooks are 14.25 pt, one line of their Normal font.

interface Drawn { text: string; x: number; y: number; baseline: string }

/** Characters measured by the last {@link paint}. */
let measured = 0;

/** Paints one cell (A1) and returns the texts drawn in it, with the text
 *  `onTextRun` reports. Every character is 7 px wide. */
function paint(opts: {
  value: CellValue; wrap?: boolean; formatCode?: string; alignV?: 'top';
  /** Column width in characters and row height in points. */
  charWidth?: number; rowHeight?: number;
  /** A1 is merged over A1:C1 and scrolled out of view, the merge still visible. */
  anchorOffscreen?: boolean;
}): { drawn: Drawn[]; reported: string[] } {
  const drawn: Drawn[] = [];
  const reported: string[] = [];
  measured = 0;
  const noop = () => {};
  const ctx = new Proxy({
    canvas: { width: 600, height: 300 },
    measureText: (text: string) => {
      measured += text.length;
      return { width: [...text].length * 7 };
    },
    fillText(this: { textBaseline: string }, text: string, x: number, y: number) {
      drawn.push({ text, x, y, baseline: this.textBaseline });
    },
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
    name: 'Sheet1',
    rows: [{ index: 1, height: opts.rowHeight ?? null, cells: [{ row: 1, col: 1, styleIndex: 0, value: opts.value }] }],
    colWidths: { 1: opts.charWidth ?? 30 }, rowHeights: opts.rowHeight ? { 1: opts.rowHeight } : {},
    defaultColWidth: 8.43, defaultRowHeight: 14.25,
    mergeCells: opts.anchorOffscreen ? [{ top: 1, left: 1, bottom: 1, right: 3 }] : [],
    freezeRows: 0, freezeCols: 0, images: [], charts: [], conditionalFormats: [],
  } as unknown as Worksheet;
  renderViewport(ctx, ws, styles, { row: 1, col: opts.anchorOffscreen ? 2 : 1, rows: 1, cols: 1 },
    { onTextRun: (run) => reported.push(run.text) });
  // The column and row headers are drawn after the cell.
  expect(drawn.splice(-2).map((d) => d.text)).toEqual([opts.anchorOffscreen ? 'B' : 'A', '1']);
  return { drawn, reported };
}

/** Top and bottom of row 1 for a row height in points (96 px per 72 pt). */
const rowBox = (rowHeight: number) => ({ top: HEADER_H, bottom: HEADER_H + Math.round(rowHeight * 96 / 72) });
/** The texts whose line starts inside the row: what its clip leaves whole
 *  or cut at the bottom. A line above the row is hidden. */
const startingInRow = (drawn: Drawn[], rowHeight: number): string[] => {
  const { top, bottom } = rowBox(rowHeight);
  return drawn.filter((d) => d.baseline === 'top' ? d.y >= top && d.y < bottom : d.y > top && d.y <= bottom)
    .map((d) => d.text);
};

const texts = (drawn: Drawn[]) => drawn.map((d) => d.text);
const text = (value: string): CellValue => ({ type: 'text', text: value });
/** A text whose line feeds are the boundaries of its content (an
 *  OpenDocument cell of paragraphs and line breaks). */
const paragraphs = (value: string, runs?: Array<{ text: string; font?: object }>): CellValue =>
  ({ type: 'text', text: value, explicitBreaks: true, ...(runs ? { runs } : {}) }) as CellValue;
const BIG = { bold: false, italic: false, underline: false, strike: false, size: 22, color: null, name: null };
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

describe('a text of explicit breaks (the paragraphs of an OpenDocument cell)', () => {
  it('starts a line at each without Wrap Text, and nowhere else', () => {
    // Three characters wide: with Wrap Text the words would wrap too.
    const { drawn } = paint({ value: paragraphs('one two\nthree four'), charWidth: 3, rowHeight: 45 });
    expect(texts(drawn)).toEqual(['one two', 'three four']);
    expect(drawn[1].y).toBeGreaterThan(drawn[0].y);
    // The line feeds of a number format are not such breaks.
    expect(texts(paint({ value: number(12345), formatCode: '"USD"\n0', rowHeight: 45 }).drawn)).toEqual(['USD12345']);
  });

  it('keeps an empty line between two breaks, and after the last', () => {
    /** How far below "one" the line "two" starts. */
    const drop = (value: CellValue, alignV?: 'top') => {
      const { drawn } = paint({ value, alignV, rowHeight: 90 });
      const y = (line: string) => drawn.find((d) => d.text === line)!.y;
      return { drop: y('two') - y('one'), one: y('one') };
    };
    const pitch = drop(paragraphs('one\ntwo'), 'top').drop;
    expect(pitch).toBeGreaterThan(0);
    expect(drop(paragraphs('one\n\ntwo'), 'top').drop).toBe(2 * pitch);
    // Rich text likewise; a blank line is as tall as the text before it.
    expect(drop(paragraphs('one\n\ntwo', [{ text: 'one\n\n' }, { text: 'two' }]), 'top').drop).toBe(2 * pitch);
    // Bottom aligned, a trailing empty line lifts the text by one line.
    expect(drop(paragraphs('one\ntwo')).one - drop(paragraphs('one\ntwo\n')).one).toBe(pitch);
  });

  it('gives each line the height of its largest run', () => {
    const tops = (first: object | undefined) => paint({
      value: paragraphs('one\ntwo\nthree', [{ text: 'one\n', font: first }, { text: 'two\nthree' }]),
      alignV: 'top', rowHeight: 90,
    }).drawn.map((d) => d.y);
    const plain = tops(undefined);
    const mixed = tops(BIG);
    // The 22 pt first line pushes the second down; the third follows the
    // second at the ordinary pitch.
    expect(mixed[1] - mixed[0]).toBeGreaterThan(1.9 * (plain[1] - plain[0]));
    expect(mixed[2] - mixed[1]).toBe(plain[2] - plain[1]);
  });

  it.each([
    ['plain', paragraphs('one\ntwo')],
    ['rich', paragraphs('one\ntwo', [{ text: 'one\n', font: BIG }, { text: 'two' }])],
  ])('paints the same lines when its merged anchor is scrolled out of view (%s)', (_, value) => {
    const lines = (anchorOffscreen: boolean) =>
      paint({ value, rowHeight: 60, anchorOffscreen }).drawn.map((d) => [d.text, d.y, d.baseline]);
    expect(lines(true)).toEqual(lines(false));
    expect(lines(true).map(([line]) => line)).toEqual(['one', 'two']);
    // The lines keep their place in the merged area, left of the viewport.
    const x = (anchorOffscreen: boolean) => paint({ value, rowHeight: 60, anchorOffscreen }).drawn[0].x;
    expect(x(true)).toBeLessThan(HEADER_W);
    expect(x(false)).toBeGreaterThan(HEADER_W);
  });

  it('lays its lines out in work linear in their length', () => {
    // One paragraph of ideographs, each a place a wrapped line may break.
    const work = (length: number) => {
      paint({ value: paragraphs(`${'字'.repeat(length)}\n${'字'.repeat(length)}`), rowHeight: 45 });
      return measured;
    };
    // Fitting each line to an unbounded width measured every prefix of it:
    // two million characters for these four thousand.
    expect(work(2000)).toBeLessThan(10 * 4000);
  });
});

// Which lines of a block taller than its row Excel shows (control
// workbooks, issue #2592): it lays out a line for as long as the lines
// before it leave room, and aligns those.
describe('lines that do not fit their row', () => {
  const USD = { value: number(12345), formatCode: '"USD"\n0', wrap: true };

  it('keeps the first line of a wrapped number in a row of one line', () => {
    // The row is not grown for a number, so this is how the cell loads.
    const { drawn } = paint({ ...USD });
    expect(texts(drawn)).toEqual(['USD']);
    // It sits where the one line of an unwrapped cell does.
    const single = paint({ value: text('USD') }).drawn[0];
    expect([drawn[0].y, drawn[0].baseline]).toEqual([single.y, single.baseline]);
  });

  it('lays out the second line once the row is a pixel taller, which hides the first', () => {
    const { drawn } = paint({ ...USD, rowHeight: 15 });
    expect(texts(drawn)).toEqual(['USD', '12345']);
    expect(startingInRow(drawn, 15)).toEqual(['12345']);
  });

  it('shows the lines before the one that crosses the row end, bottom aligned', () => {
    // Five lines in a row with room for three: the fourth is laid out, the
    // fifth is not, and the first is above the row.
    const { drawn } = paint({ value: text('a\nb\nc\nd\ne'), wrap: true, rowHeight: 45 });
    expect(texts(drawn)).toEqual(['a', 'b', 'c', 'd']);
    expect(startingInRow(drawn, 45)).toEqual(['b', 'c', 'd']);
  });

  it('shows the first lines when top aligned', () => {
    const { drawn } = paint({ value: text('a\nb\nc\nd\ne'), wrap: true, alignV: 'top', rowHeight: 45 });
    expect(texts(drawn)).toEqual(['a', 'b', 'c', 'd']);
    expect(drawn[0].y).toBeGreaterThanOrEqual(rowBox(45).top);
    // The fourth starts in the row and is cut by its end.
    expect(startingInRow(drawn, 45)).toEqual(['a', 'b', 'c', 'd']);
    expect(drawn[3].y + 19).toBeGreaterThan(rowBox(45).bottom);
  });

  it('lays out every line of a block its row holds', () => {
    const { drawn } = paint({ value: text('a\nb\nc'), wrap: true, rowHeight: 45 });
    expect(startingInRow(drawn, 45)).toEqual(['a', 'b', 'c']);
  });

  it('applies to rich text', () => {
    const rich: CellValue = { type: 'text', text: 'a\nb\nc\nd\ne', runs: [{ text: 'a\nb\n' }, { text: 'c\nd\ne' }] };
    const { drawn } = paint({ value: rich, wrap: true, rowHeight: 45 });
    expect(startingInRow(drawn, 45)).toEqual(['b', 'c', 'd']);
    expect(texts(drawn)).not.toContain('e');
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
