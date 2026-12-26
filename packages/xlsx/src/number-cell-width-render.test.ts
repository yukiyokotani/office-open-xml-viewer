import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { CellValue, Styles, Worksheet } from './types.js';

// Which text a number cell shows at which column width. The oracles are
// Range.Text of control workbooks in Excel for Windows (issue #2592): ladders
// of column widths under 11 pt Calibri and Noto Sans normal fonts, and General
// ladders in a cell font of 8, 11 and 16 pt. They are restated here with a
// synthetic font so the thresholds are exact: a digit is half an em, which at
// 11 pt is 7.33 px exact (digit width 7, the column grid's) and 7.5 px as
// painted at 15 px.

const EM: Record<string, number> = { '.': 0.25, E: 0.46, '+': 0.46, '-': 0.3, ' ': 0.25 };
const advance = (text: string, px: number) => [...text].reduce((sum, ch) => sum + (EM[ch] ?? 0.5) * px, 0);

interface Painted { texts: string[]; scaleX: number[]; x: number[]; reported: string[]; fontReads: number }

/** Paints one cell (A1) in a column `px` wide at 100 % and returns the texts
 *  drawn in it, with the horizontal scale each was drawn at. */
function paint(opts: {
  value: CellValue; px: number; formatCode?: string; numFmtId?: number;
  size?: number; alignH?: string; shrink?: boolean; rotation?: number; wrap?: boolean; vertAlign?: 'superscript';
  cellScale?: number;
  /** A1 is merged over A1:B1; `px` is the width of each column. */
  merged?: boolean;
  /** The width of the viewport in CSS px, and its device pixel ratio. */
  canvasWidth?: number;
  dpr?: number;
  /** B1 is an empty cell of the same style, for center across selection. */
  across?: boolean;
  /** B1 holds the same value in the same style. */
  twice?: boolean;
  /** Receives every text the render measures. */
  measured?: string[];
}): Painted {
  const out: Painted = { texts: [], scaleX: [], x: [], reported: [], fontReads: 0 };
  const noop = () => {};
  let scale = 1;
  const saved: number[] = [];
  const target: Record<string | symbol, unknown> = {
    canvas: { width: (opts.canvasWidth ?? 2000) * (opts.dpr ?? 1), height: 600 * (opts.dpr ?? 1) },
    font: '10px sans-serif',
    measureText(text: string) {
      opts.measured?.push(text);
      return { width: advance(text, Number(/([\d.]+)px/.exec(String(target.font))?.[1] ?? 10)) };
    },
    save: () => { saved.push(scale); },
    restore: () => { scale = saved.pop() ?? 1; },
    transform: (a: number) => { scale *= a; },
    fillText: (text: string, x: number) => { out.texts.push(text); out.scaleX.push(scale); out.x.push(x); },
  };
  const ctx = new Proxy(target, {
    get: (target, key) => {
      if (key === 'font') out.fontReads++;
      return key in target ? target[key] : noop;
    },
    set: (target, key, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const font = (size: number, vertAlign?: string) =>
    ({ name: 'Synthetic', size, bold: false, italic: false, underline: false, strike: false, color: null, vertAlign });
  const numFmtId = opts.numFmtId ?? (opts.formatCode ? 164 : 0);
  const styles = {
    fonts: [font(11), font(opts.size ?? 11, opts.vertAlign)],
    fills: [], borders: [], dxfs: [],
    cellXfs: [{
      fontId: 1, fillId: 0, borderId: 0, numFmtId, alignH: opts.alignH ?? null,
      shrinkToFit: opts.shrink === true, textRotation: opts.rotation, wrapText: opts.wrap === true,
    }],
    numFmts: opts.formatCode ? [{ numFmtId: 164, formatCode: opts.formatCode }] : [],
  } as unknown as Styles;
  // The stored width of a column `px` wide under a digit width of 7.
  const width = opts.px / 7;
  const ws = {
    name: 'Sheet1',
    rows: [{ index: 1, height: null, cells: [
      { row: 1, col: 1, styleIndex: 0, value: opts.value },
      ...(opts.twice ? [{ row: 1, col: 2, styleIndex: 0, value: opts.value }] : []),
      ...(opts.across ? [{ row: 1, col: 2, styleIndex: 0, value: { type: 'empty' } }] : []),
    ] }],
    colWidths: { 1: width, 2: width }, rowHeights: {},
    defaultColWidth: 8.43, defaultRowHeight: 15,
    defaultFontFamily: 'Synthetic', defaultFontSize: 11,
    mergeCells: opts.merged ? [{ top: 1, left: 1, bottom: 1, right: 2 }] : [],
    freezeRows: 0, freezeCols: 0, images: [], charts: [], conditionalFormats: [],
  } as unknown as Worksheet;
  renderViewport(ctx, ws, styles, { row: 1, col: 1, rows: 1, cols: 2 },
    { cellScale: opts.cellScale, dpr: opts.dpr, onTextRun: (run) => out.reported.push(run.text) });
  // The column and row headers are drawn after the cells.
  // (A narrow canvas has no header of column B.)
  const expected = opts.canvasWidth === undefined ? ['A', 'B', '1'] : ['A', '1'];
  const headers = out.texts.splice(-expected.length);
  out.scaleX.splice(-expected.length);
  out.x.splice(-expected.length);
  expect(headers).toEqual(expected);
  return out;
}

const number = (value: number): CellValue => ({ type: 'number', number: value });
const shown = (opts: Parameters<typeof paint>[0]) => paint(opts).texts;

it('does not read the font back from the context for each number cell', () => {
  // A browser serializes the font on every read.
  for (const vertAlign of [undefined, 'superscript'] as const) {
    const opts = { value: number(12345), formatCode: '0', px: 60, vertAlign };
    expect(paint({ ...opts, twice: true }).fontReads).toBe(paint(opts).fontReads);
  }
});

describe('a number in a column sized to it', () => {
  it('shows five digits at five digit widths and the padding, and "#" one pixel below', () => {
    expect(shown({ value: number(12345), formatCode: '0', px: 40 })).toEqual(['12345']);
    expect(shown({ value: number(12345), formatCode: '0', px: 39 })).toEqual(['####']);
  });

  it('narrows the digits Canvas paints wider than the column grid counts them', () => {
    // 37.5 px of painted digits in the 36 px between the paddings.
    const fitted = paint({ value: number(12345), formatCode: '0', px: 40 });
    expect(fitted.scaleX[0]).toBeCloseTo(36 / 37.5, 10);
    expect(fitted.scaleX[0]).toBeGreaterThan(7 / 7.5);
    // With room to spare nothing is narrowed.
    expect(paint({ value: number(12345), formatCode: '0', px: 60 }).scaleX).toEqual([1]);
  });

  it.each(['left', 'right', 'center'])('decides the same under %s alignment', (alignH) => {
    expect(shown({ value: number(12345), formatCode: '0', px: 40, alignH })).toEqual(['12345']);
    expect(shown({ value: number(12345), formatCode: '0', px: 39, alignH })).toEqual(['####']);
  });

  it('counts the literals of the format', () => {
    // "USD " is 1.75 em: 26 px at the exact size, with five digits 61.
    expect(shown({ value: number(12345), formatCode: '"USD "0', px: 66 })).toEqual(['USD 12345']);
    expect(shown({ value: number(12345), formatCode: '"USD "0', px: 65 })).toEqual(['########']);
  });

  it('tests a date and a section of literals alone like any number', () => {
    expect(shown({ value: number(45000), formatCode: 'yyyy-mm-dd', px: 30 })).toEqual(['###']);
    expect(shown({ value: number(1), formatCode: '"overdue"', px: 30 })).toEqual(['###']);
    expect(shown({ value: number(1), formatCode: '"overdue"', px: 60 })).toEqual(['overdue']);
  });

  it('uses the merged width', () => {
    expect(shown({ value: number(12345), formatCode: '0', px: 20, merged: true })).toEqual(['12345']);
    expect(shown({ value: number(12345), formatCode: '0', px: 19, merged: true })).toEqual(['####']);
  });

  it('paints nothing when not one "#" fits', () => {
    expect(shown({ value: number(12345), formatCode: '0', px: 13 })).toEqual(['#']);
    expect(shown({ value: number(12345), formatCode: '0', px: 12 })).toEqual([]);
  });

  it('still reports the value of a cell filled with "#"', () => {
    expect(paint({ value: number(12345), formatCode: '0', px: 30 }).reported).toEqual(['12345']);
  });

  it('decides the same at another zoom', () => {
    for (const cellScale of [2, 3]) {
      expect(shown({ value: number(12345), formatCode: '0', px: 40, cellScale })).toEqual(['12345']);
      expect(shown({ value: number(12345), formatCode: '0', px: 39, cellScale })).toEqual(['####']);
      expect(shown({ value: number(12345.678), px: 54, cellScale })).toEqual(['12345.7']);
      expect(shown({ value: number(12345.678), px: 53, cellScale })).toEqual(['12346']);
    }
  });
});

describe('a General number', () => {
  it('takes a form by its character count: a decimal point counts as a digit', () => {
    // Seven characters at 7 x 7 + 5 px, though the advance of `12345.7` (six
    // digits and a narrow point) would fit from 51 px.
    expect(shown({ value: number(12345.678), px: 54 })).toEqual(['12345.7']);
    expect(shown({ value: number(12345.678), px: 53 })).toEqual(['12346']);
    expect(shown({ value: number(12345.678), px: 61 })).toEqual(['12345.68']);
    expect(shown({ value: number(12345.678), px: 68 })).toEqual(['12345.678']);
    expect(shown({ value: number(12345.678), px: 67 })).toEqual(['12345.68']);
  });

  it('counts the characters of an exponential form the same way', () => {
    expect(shown({ value: number(12345678.9), px: 54 })).toEqual(['1.2E+07']);
    expect(shown({ value: number(12345678.9), px: 53 })).toEqual(['1E+07']);
    expect(shown({ value: number(12345678.9), px: 61 })).toEqual(['12345679']);
  });

  it('moves every threshold of a negative number by the advance of its sign', () => {
    // The hyphen is 0.3 em: 4 px at the exact size, rounded.
    expect(shown({ value: number(-12345.678), px: 58 })).toEqual(['-12345.7']);
    expect(shown({ value: number(-12345.678), px: 57 })).toEqual(['-12346']);
  });

  it('moves them by the advance of the literals of its section', () => {
    expect(shown({ value: number(12345.678), formatCode: '"USD "General', px: 80 })).toEqual(['USD 12345.7']);
    expect(shown({ value: number(12345.678), formatCode: '"USD "General', px: 79 })).toEqual(['USD 12346']);
  });

  it('shows a five-character form wherever its advance fits', () => {
    // `E+` is narrower than two digits: `1E+05` fits one pixel below five digits.
    expect(shown({ value: number(123456.78), px: 39 })).toEqual(['1E+05']);
    expect(shown({ value: number(123456.78), px: 38 })).toEqual(['####']);
    // Plain General has no exponential form of the length of its integer;
    // a number under a text format does.
    expect(shown({ value: number(12345.678), px: 40 })).toEqual(['12346']);
    expect(shown({ value: number(12345.678), px: 39 })).toEqual(['####']);
    expect(shown({ value: number(12345.678), numFmtId: 49, px: 39 })).toEqual(['1E+04']);
  });

  it('shows the rounded 0 of a small value rather than "#"', () => {
    expect(shown({ value: number(0.000123456), px: 30 })).toEqual(['0']);
  });
});

describe('a number in a cell font other than the normal font', () => {
  // The column is seven characters of the 11 pt normal font: 54 px.
  it('budgets a smaller font by its own digit width', () => {
    // 8 pt: digit width 5, so nine characters fit where the normal font has seven.
    expect(shown({ value: number(12345.678), size: 8, px: 54 })).toEqual(['12345.678']);
    expect(shown({ value: number(12345.678), size: 8, px: 49 })).toEqual(['12345.678']);
    expect(shown({ value: number(12345.678), size: 8, px: 48 })).toEqual(['12345.68']);
  });

  it('budgets a larger font by its own digit width and padding', () => {
    // 16 pt: digit width 11 and 5 x 11 / 7 px of padding.
    expect(shown({ value: number(12345.678), size: 16, px: 54 })).toEqual(['####']);
    expect(shown({ value: number(12345.678), size: 16, px: 63 })).toEqual(['12346']);
    expect(shown({ value: number(12345.678), size: 16, px: 62 })).toEqual(['#####']);
    expect(shown({ value: number(12345.678), size: 16, px: 84 })).toEqual(['12346']);
    expect(shown({ value: number(12345.678), size: 16, px: 85 })).toEqual(['12345.7']);
  });

  it('does not narrow a font whose painted digits are narrower than counted', () => {
    // 16 pt paints at 21 px: 10.5 px a digit against a digit width of 11.
    expect(paint({ value: number(12345), formatCode: '0', size: 16, px: 63 }).scaleX).toEqual([1]);
  });

  it('measures a superscript cell at the size it paints', () => {
    // 0.65 x 11 pt: digit width 5, painted at 10 px.
    expect(shown({ value: number(12345), formatCode: '0', vertAlign: 'superscript', px: 29 })).toEqual(['12345']);
    expect(shown({ value: number(12345), formatCode: '0', vertAlign: 'superscript', px: 28 })[0]).toMatch(/^#+$/);
  });
});

describe('the repeat character and the line feed of a format', () => {
  // Excel shows 12 under `*x0` and `0*-` from the width of its two digits;
  // the repeat character appears only where there is room for it.
  it.each([['*x0', 'x12', 26], ['0*-', '12-', 23]])('does not count the repeat character of %s', (formatCode, repeated, px) => {
    expect(shown({ value: number(12), formatCode, px: 18 })).toEqual(['#']);
    expect(shown({ value: number(12), formatCode, px: 19 })).toEqual(['12']);
    expect(shown({ value: number(12), formatCode, px: px - 1 })).toEqual(['12']);
    expect(shown({ value: number(12), formatCode, px })).toEqual([repeated]);
  });

  it('omits the repeat character without joining the tokens beside it', () => {
    // Dropping `*-` from the code would leave `000`, `"a""b"0`: here the
    // tokens stay apart, and only the repeat character goes.
    expect(shown({ value: number(12), formatCode: '0*-00', px: 30 })).toEqual(['0-12']);
    expect(shown({ value: number(12), formatCode: '0*-00', px: 29 })).toEqual(['012']);
    expect(shown({ value: number(12), formatCode: '0*-00', px: 25 })).toEqual(['##']);
    expect(shown({ value: number(1234), formatCode: '#,##0*x" kg"', px: 200 })).toEqual(['1,234x kg']);
  });

  it('never shows the repeat character of a date section, and keeps its fields', () => {
    // `m*-mmmm`: a month number and a month name. Without the token between
    // them the code would read `mmmmm`, the initial of the month.
    expect(shown({ value: number(45292), formatCode: 'm*-mmmm', px: 200 })).toEqual(['1January']);
    expect(shown({ value: number(45292), formatCode: 'm*-mmmm', size: 16, px: 94 })).toEqual(['1January']);
    expect(shown({ value: number(45292), formatCode: 'm*-mmmm', size: 16, px: 93 })).toEqual(['#######']);
    expect(shown({ value: number(45292), formatCode: 'm*-mmmm', px: 30 })[0]).toMatch(/^#+$/);
  });

  it('counts the line feed of 00<LF>000 as a digit, though the value is one line', () => {
    // Five digits show from 40 px; with the line feed, from 47.
    expect(shown({ value: number(12345), formatCode: '00000', px: 40 })).toEqual(['12345']);
    expect(shown({ value: number(12345), formatCode: '00\n000', px: 46 })).toEqual(['#####']);
    expect(shown({ value: number(12345), formatCode: '00\n000', px: 47 })).toEqual(['12345']);
  });
});

describe('the marks of a "#" fill', () => {
  it('paints every mark the width test counted, narrowed into the cell', () => {
    // 8 pt: five marks of 5.33 px count in 27.4 px; painted they are 27.5 px
    // in the 27 px from the inset to one pixel from the edge.
    const filled = paint({ value: number(123456789), formatCode: '0', size: 8, px: 31 });
    expect(filled.texts).toEqual(['#####']);
    expect(filled.scaleX[0]).toBeCloseTo(27 / 27.5, 10);
  });

  it('keeps the count, the origin and the spacing of the marks where the canvas cuts the cell', () => {
    const cell = { value: number(123456789), formatCode: '0', size: 8, px: 31 };
    const whole = paint(cell);
    // The marks take 27 of the cell's 31 px, centred.
    const cellX = whole.x[0] - 2;
    // Whatever the device pixel ratio of the backing store.
    for (const dpr of [0.5, 0.8, 1, 1.25, 2]) {
      // A canvas that ends inside the trailing inset of the cell cuts no mark.
      for (const cut of [1, 2, 3]) {
        const cropped = paint({ ...cell, canvasWidth: cellX + 31 - cut, dpr });
        expect(cropped.texts, `${cut} px cut at ${dpr}`).toEqual(['#####']);
        expect(cropped.scaleX).toEqual(whole.scaleX);
        expect(cropped.x).toEqual(whole.x);
      }
      // One that ends inside the fourth mark (5.4 px each) leaves out the
      // fifth and moves nothing.
      const fourth = paint({ ...cell, canvasWidth: cellX + 2 + 20, dpr });
      expect(fourth.texts, `at ${dpr}`).toEqual(['####']);
      expect(fourth.scaleX).toEqual(whole.scaleX);
      expect(fourth.x).toEqual(whole.x);
    }
  });

  // A cell outside the width test (here: shrink to fit) has no count. Its
  // marks are painted as before the test existed: floor((cell width - 6) /
  // mark) of them, 3 px into the cell's own column; the viewport only bounds
  // which of them are drawn.
  describe('without a count', () => {
    const invalidDate = { value: number(-1), formatCode: 'yyyy-mm-dd', size: 8, shrink: true, px: 31 };

    it('fills the visible width of the cell where a wider backing store holds it', () => {
      const whole = paint(invalidDate);
      expect(whole.texts).toEqual(['####']);
      const cellX = whole.x[0] - 3;
      // A 70 px viewport at a device pixel ratio of 2: 140 px of backing
      // store, past the right edge of the cell.
      const cropped = paint({ ...invalidDate, canvasWidth: 70, dpr: 2 });
      expect(cellX + 31).toBeGreaterThan(70);
      expect(cropped.texts).toEqual(['####']);
      expect(cropped.x).toEqual(whole.x);
      expect(cropped.scaleX).toEqual([1]);
    });

    // Issue #2613: the viewport bounds the marks in CSS px, never in the
    // pixels of a backing store narrower than it.
    it('keeps the count and the origin of the marks at any device pixel ratio', () => {
      const whole = paint(invalidDate);
      const cellX = whole.x[0] - 3;
      for (const dpr of [0.5, 0.8, 1, 1.25, 2]) {
        // A viewport that ends inside the trailing padding cuts no mark (the
        // issue's 80 px viewport ends 1 px into it), one that ends inside the
        // fourth mark (5.33 px each) leaves out none before it.
        for (const cut of [1, 2, 3]) {
          const cropped = paint({ ...invalidDate, canvasWidth: cellX + 31 - cut, dpr });
          expect(cropped.texts, `${cut} px cut at ${dpr}`).toEqual(['####']);
          expect(cropped.x).toEqual(whole.x);
        }
        const fourth = paint({ ...invalidDate, canvasWidth: cellX + 3 + 18, dpr });
        expect(fourth.texts, `at ${dpr}`).toEqual(['####']);
        const third = paint({ ...invalidDate, canvasWidth: cellX + 3 + 12, dpr });
        expect(third.texts, `at ${dpr}`).toEqual(['###']);
        expect(third.x).toEqual(whole.x);
      }
    });

    it('stays in its own column under center across selection', () => {
      const alone = paint(invalidDate);
      const across = paint({ ...invalidDate, alignH: 'centerContinuous', across: true });
      expect(across.texts).toEqual(['####']);
      expect(across.x).toEqual(alone.x);
      expect(across.scaleX).toEqual([1]);
      // The selection is two columns: a counted fill takes both.
      const counted = paint({ ...invalidDate, shrink: false, alignH: 'centerContinuous', across: true });
      expect(counted.texts[0].length).toBeGreaterThan(4);
    });
  });

  it('paints the one mark a narrow column holds at 50 % zoom', () => {
    // 14 px at 100 % is 7 px: 4.5 px of text area, one mark of 3.67 px.
    expect(shown({ value: number(12345), formatCode: '0', px: 14, cellScale: 0.5 })).toEqual(['#']);
    expect(shown({ value: number(12345), formatCode: '0', px: 12, cellScale: 0.5 })).toEqual([]);
  });
});

describe('what the "#" fill leaves alone', () => {
  it('never fills a text', () => {
    expect(shown({ value: { type: 'text', text: '12345' }, px: 20 })).toEqual(['12345']);
  });

  it('never fills a shrink-to-fit cell', () => {
    expect(shown({ value: number(12345), formatCode: '0', px: 20, shrink: true })).toEqual(['12345']);
  });

  it('keeps rotated numbers as they were: their test is the row height, not implemented', () => {
    expect(shown({ value: number(12345), formatCode: '0', px: 20, rotation: 90 })).toEqual(['12345']);
  });

  it.each(['fill', 'justify', 'distributed'])('fits a number under %s alignment, which was not measured, as before', (alignH) => {
    expect(shown({ value: number(12345), formatCode: '0', px: 20, alignH })).toEqual(['12345']);
    // General goes by the painted advance against 5 px of padding, without
    // the character budget: `12345.68` is 56.25 px painted, over the 56 px
    // of a 61 px cell that hold it by the width test of the other alignments.
    expect(shown({ value: number(12345.678), px: 61, alignH })).toEqual(['12345.7']);
    expect(shown({ value: number(12345.678), px: 61 })).toEqual(['12345.68']);
    // Its shortest form stays where none fits, and nothing is narrowed.
    const narrow = paint({ value: number(123456789), px: 20, alignH });
    expect(narrow.texts).toEqual(['1E+08']);
    expect(narrow.scaleX).toEqual([1]);
  });

  it('tests a wrapped number as one line', () => {
    expect(shown({ value: number(12345), formatCode: '00" "000', px: 30, wrap: true })).toEqual(['###']);
  });
});

describe('the measuring of number cells', () => {
  /** The texts one render measures, less the digits and headers it always does. */
  const measured = (opts: Parameters<typeof paint>[0]) => {
    const texts: string[] = [];
    paint({ ...opts, measured: texts });
    return texts.filter((text) => /12|USD/.test(text));
  };

  it('measures no digits that have room to spare', () => {
    expect(measured({ value: number(12345), px: 200 })).toEqual([]);
    expect(measured({ value: number(12345), formatCode: '"USD "0', px: 200 })).toEqual(['USD ']);
  });

  it('measures the digits of a number near the width of its cell', () => {
    expect(measured({ value: number(12345), formatCode: '0', px: 45 })).toEqual(['12345']);
  });

  it('measures the pad of an accounting format once for the cells of a paint', () => {
    const pads = (twice: boolean) => {
      const measured: string[] = [];
      paint({ value: { type: 'text', text: 'ab' } as CellValue, px: 100, formatCode: '_(@_)', twice, measured });
      return measured.filter((text) => text === '(').length;
    };
    expect(pads(false)).toBe(1);
    expect(pads(true)).toBe(1);
  });

  it('measures the default font once for the grid and its cells', () => {
    const count = (size: number) => {
      const texts: string[] = [];
      paint({ value: number(12345), px: 200, size, measured: texts });
      return texts.filter((text) => text === '7').length;
    };
    // The grid's exact size and the painted one; another font adds its own.
    expect(count(11)).toBe(2);
    expect(count(20)).toBe(3);
  });
});
