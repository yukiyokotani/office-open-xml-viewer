import { describe, expect, it } from 'vitest';
import { applyAutoRowHeights } from './render/auto-row-height.js';
import { HEADER_H, HEADER_W, renderViewport } from './renderer.js';
import type { CellValue, Styles, Worksheet } from './types.js';

// What Excel paints for a line feed with and without Wrap Text, and for a
// number in a wrapped cell (ECMA-376 §18.8.1 `wrapText`). The expectations
// are the PDF and Range.Text of control workbooks opened in Excel for
// Windows (issue #2592): a text cell "top<LF>bottom" and the number format
// "USD"<LF>0 in rows of one and of three lines, bottom and top aligned, and
// numbers whose format has a space in columns narrower than their text.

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
  /** Zoom (1 = 100%). */
  cellScale?: number;
  /** Fit the height of the row to its content first, as loading a sheet does. */
  autoFit?: boolean;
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
  if (opts.autoFit) applyAutoRowHeights(ctx, ws, styles);
  renderViewport(ctx, ws, styles, { row: 1, col: opts.anchorOffscreen ? 2 : 1, rows: 1, cols: 1 },
    { onTextRun: (run) => reported.push(run.text), cellScale: opts.cellScale });
  // The column and row headers are drawn after the cell.
  expect(drawn.splice(-2).map((d) => d.text)).toEqual([opts.anchorOffscreen ? 'B' : 'A', '1']);
  return { drawn, reported };
}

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
    // The horizontal position of "bottom" is not asserted: Excel for Windows
    // left a gap of about 0.58 em after the line feed of a bold run (one
    // measured sample, close to the advance of the font's .notdef glyph),
    // while a plain text and a number format leave none. This renderer gives
    // the line feed no width; the gap is a known difference until measured
    // per font.
    expect(drawn[1].x).toBeGreaterThan(drawn[0].x);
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

  it.each([
    ['Thai', 'ภาษาไทย'],
    ['ideographs', '漢字'],
    ['words', 'word '],
  ])('lays the lines of rich text out in work linear in their length (%s)', (_, unit) => {
    // Two runs, the second in another size, each a long paragraph: text a
    // wrapped line breaks inside, by dictionary, by character or at spaces.
    const work = (repeats: number, autoFit: boolean) => {
      const line = unit.repeat(repeats);
      const value = paragraphs(`${line}\n${line}`, [{ text: `${line}\n` }, { text: line, font: BIG }]);
      paint({ value, ...(autoFit ? { autoFit: true } : { rowHeight: 45 }) });
      return { measured, characters: 2 * line.length };
    };
    for (const autoFit of [false, true]) {
      const small = work(500, autoFit);
      const large = work(1000, autoFit);
      // Fitting pieces of a line to an unbounded width measured its prefixes
      // again and again: millions of characters for these few thousand.
      expect(large.measured).toBeLessThan(10 * large.characters);
      expect(large.measured).toBeLessThan(2.5 * small.measured);
    }
  });

  it('paints the part of a run on a line in one piece', () => {
    // A kana with its combining voiced mark, a Thai word and Latin words:
    // split for wrapping, the mark would be painted apart from its base.
    const first = 'か\u3099き ภาษาไทย two words';
    const { drawn } = paint({
      value: paragraphs(`${first}\nは\u309aん`, [{ text: `${first}\nは` }, { text: '\u309aん', font: BIG }]),
      rowHeight: 90,
    });
    // The second line has the parts of two runs: a run is not joined to the next.
    expect(texts(drawn)).toEqual([first, 'は', '\u309aん']);
    expect(drawn[1].y).toBe(drawn[2].y);
    expect(drawn[1].y).toBeGreaterThan(drawn[0].y);
  });
});

// A block is laid out whole and aligned in its row; the row is fitted to
// the same lines when its height is automatic. (Which lines Excel shows of a
// block taller than its row is not decided here.)
describe('a block and the automatic height of its row', () => {
  const twelve = Array.from({ length: 12 }, (_, i) => `line ${i + 1}`);
  const cases: Array<[string, Parameters<typeof paint>[0]]> = [
    ['a wrapped text', { value: text(twelve.join('\n')), wrap: true }],
    ['a text of explicit breaks', { value: paragraphs(twelve.join('\n')) }],
    ['a wrapped rich text', {
      value: { type: 'text', text: twelve.join('\n'), runs: twelve.map((line, i) => ({ text: i ? `\n${line}` : line })) },
      wrap: true,
    }],
  ];

  /** The texts of each painted line, top to bottom. */
  const lines = (drawn: Drawn[]): string[] => {
    const byY = new Map<number, string>();
    for (const d of drawn) byY.set(d.y, (byY.get(d.y) ?? '') + d.text);
    return [...byY.entries()].sort((a, b) => a[0] - b[0]).map(([, line]) => line);
  };
  /** Bottom aligned: a block taller than its row starts above it. */
  const startsInRow = (drawn: Drawn[], cellScale: number): boolean =>
    Math.min(...drawn.map((d) => d.y)) >= Math.round(HEADER_H * cellScale);

  describe.each([1, 1.5, 2])('at a zoom of %s', (cellScale) => {
    it.each(cases)('shows every line of %s in the row fitted to it', (_name, cell) => {
      const { drawn } = paint({ ...cell, cellScale, autoFit: true });
      expect(lines(drawn)).toEqual(twelve);
      expect(startsInRow(drawn, cellScale)).toBe(true);
    });

    it.each(cases)('shows every line of %s in a row of the fitted height set by hand', (_name, cell) => {
      // 165 pt is the height the fit gives twelve 11 pt lines.
      const { drawn } = paint({ ...cell, cellScale, rowHeight: 165 });
      expect(lines(drawn)).toEqual(twelve);
      expect(startsInRow(drawn, cellScale)).toBe(true);
      // A row one line shorter does not hold the block.
      expect(startsInRow(paint({ ...cell, cellScale, rowHeight: 150 }).drawn, cellScale)).toBe(false);
    });

    it('lays out the same lines of a block taller than its row', () => {
      const { drawn } = paint({ value: text('a\nb\nc\nd\ne'), wrap: true, rowHeight: 45, cellScale });
      expect(lines(drawn)).toEqual(['a', 'b', 'c', 'd', 'e']);
      const top = Math.round(HEADER_H * cellScale);
      expect(drawn.filter((d) => d.y >= top).map((d) => d.text)).toEqual(['c', 'd', 'e']);
    });
  });

  it('fits the row of a wrapped number to the lines of its format', () => {
    const { drawn } = paint({ value: number(12345), formatCode: '"USD"\n0', wrap: true, autoFit: true });
    expect(texts(drawn)).toEqual(['USD', '12345']);
    expect(drawn[0].y).toBeGreaterThanOrEqual(HEADER_H);
    // A number without a line feed is one line however narrow its column:
    // too narrow for it, the row keeps the height of the one line of '#'.
    const narrow = paint({ value: number(12345), formatCode: '00" "000', wrap: true, charWidth: 3, autoFit: true }).drawn;
    const single = paint({ value: text('x'), wrap: true, autoFit: true }).drawn[0];
    expect(narrow.map((d) => [d.text, d.y, d.baseline])).toEqual([['##', single.y, single.baseline]]);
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
    // Three characters wide: a text of these words would wrap. The number is
    // tested as one line, so it does not fit and '#' fills the cell (Excel
    // shows each of these at the same widths with Wrap Text on and off).
    const { drawn, reported } = paint({ value: number(value), formatCode, wrap: true, charWidth: 3, rowHeight: 45 });
    expect(texts(drawn)).toEqual(['##']);
    expect(reported).toEqual([shown]);
    expect(texts(paint({ value: text(shown), wrap: true, charWidth: 3, rowHeight: 45 }).drawn).length).toBeGreaterThan(1);
    // Wide enough for the one line, it is that line.
    expect(texts(paint({ value: number(value), formatCode, wrap: true, charWidth: 30, rowHeight: 45 }).drawn)).toEqual([shown]);
  });

  it('shortens a General number as it does without Wrap Text', () => {
    const shown = (wrap: boolean) => texts(paint({ value: number(12345.678), wrap, charWidth: 7 }).drawn);
    expect(shown(true)).toEqual(shown(false));
    expect(shown(true)).not.toContain('12345.678');
  });
});

// `_x000D_`, `_x0009_` and the like in the file (ST_Xstring, §22.9.2.19):
// control workbook of issue #2985, Excel for Windows.
describe('a control character other than a line feed', () => {
  const value = 'a\r\nb\rc\td\u0007e\u0000';
  const rich = { type: 'text', text: value, runs: [{ text: 'a\r\nb\r' }, { text: '\t' }, { text: 'c\td\u0007e\u0000' }] } as CellValue;

  it('is not painted and takes no room, and stays in the value', () => {
    for (const [wrap, plain, runs] of [
      [false, ['abcde'], ['ab', 'cde']],
      [true, ['a', 'bcde'], ['a', 'b', 'cde']],
    ] as const) {
      const { drawn, reported } = paint({ value: text(value), wrap, rowHeight: 45 });
      expect(texts(drawn)).toEqual(plain);
      expect(reported).toEqual([value]);
      const painted = paint({ value: rich, wrap, rowHeight: 45 }).drawn;
      expect(texts(painted)).toEqual(runs);
      const [before, after] = painted.slice(-2);
      expect(after!.x - before!.x).toBe(7 * before!.text.length);
    }
  });

  it('starts no line and grows no row', () => {
    const bottom = (of: string) => paint({ value: text(of), wrap: true, autoFit: true }).drawn;
    expect(bottom('a\rb\tc')).toEqual(bottom('abc'));
    expect(bottom('a\r\nb')).toEqual(bottom('a\nb'));
  });
});
