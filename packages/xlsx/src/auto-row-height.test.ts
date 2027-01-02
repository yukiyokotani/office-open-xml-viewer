import {
  DEFAULT_XLSX_WORKSHEET_POLICY,
  normalizeXlsxWorksheetPolicy,
} from './internal/worksheet-policy.js';
import { bindWorksheetPolicy, getWorksheetPolicy } from './worksheet-policy-context.js';
import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  applyAutoRowHeights,
  invalidateAutoRowHeights,
  markAutoRowHeightsPrepared,
} from './render/auto-row-height.js';
import { bindXlsxCanvasFonts, getGridGeometryForWorksheet, rowHeightToPx } from './renderer.js';
import { worksheetWithAutoRowHeights } from './render-orchestrator.js';
import { GridGeometry } from './internal/grid-geometry.js';
import { setRowResizeRanges } from './internal/row-resize-overrides.js';
import type { CellFont, CellXf, Styles, Worksheet } from './types.js';

afterEach(() => vi.unstubAllGlobals());

function measurementContext(): CanvasRenderingContext2D {
  let font = '15px sans-serif';
  return {
    canvas: { width: 1, height: 1 },
    get font() { return font; },
    set font(value: string) { font = value; },
    measureText: (text: string) => ({ width: [...text].length * 7 }) as TextMetrics,
    save() {},
    restore() {},
  } as unknown as CanvasRenderingContext2D;
}

function countingMeasurementContext(): {
  ctx: CanvasRenderingContext2D;
  count: () => number;
} {
  let calls = 0;
  const ctx = measurementContext();
  ctx.measureText = (text: string) => {
    calls++;
    return { width: [...text].length * 7 } as TextMetrics;
  };
  return { ctx, count: () => calls };
}

const fonts: CellFont[] = [
  { bold: false, italic: false, underline: false, strike: false, size: 11, color: null, name: 'Calibri' },
  { bold: false, italic: false, underline: false, strike: false, size: 20, color: null, name: 'Calibri' },
  { bold: false, italic: false, underline: false, strike: false, size: 11, color: null, name: 'Meiryo' },
];

const xf = (fontId: number, over: Partial<CellXf> = {}): CellXf => ({
  fontId,
  fillId: 0,
  borderId: 0,
  numFmtId: 0,
  alignH: 'left',
  alignV: 'top',
  wrapText: false,
  ...over,
});

const styles: Styles = {
  fonts,
  fills: [],
  borders: [],
  cellXfs: [
    xf(0),
    xf(0, { wrapText: true }),
    xf(1),
    xf(0, { textRotation: 90 }),
    xf(2, { textRotation: 255 }),
    { ...xf(0, { wrapText: true }), numFmtId: 164 },
    { ...xf(0, { wrapText: true }), numFmtId: 165 },
    xf(1, { wrapText: true }),
  ],
  numFmts: [
    { numFmtId: 164, formatCode: '"one two three"' },
    { numFmtId: 165, formatCode: '"USD"\n0' },
  ],
  dxfs: [],
};

function worksheet(): Worksheet {
  return {
    name: 'auto height',
    rows: [
      {
        index: 1,
        height: null,
        cells: [{ row: 1, col: 1, styleIndex: 1, value: { type: 'text', text: 'abcdefghi klmnopqrst' } }],
      },
      {
        index: 2,
        height: 15,
        cells: [{ row: 2, col: 1, styleIndex: 1, value: { type: 'text', text: 'abcdefghi klmnopqrst' } }],
      },
      {
        index: 3,
        height: null,
        cells: [{ row: 3, col: 1, styleIndex: 1, value: { type: 'text', text: 'abcdefghi klmnopqrst' } }],
      },
      {
        index: 4,
        height: null,
        cells: [{ row: 4, col: 1, styleIndex: 2, value: { type: 'text', text: 'large' } }],
      },
      {
        index: 5,
        height: null,
        cells: [{ row: 5, col: 1, styleIndex: 3, value: { type: 'text', text: 'rotated text' } }],
      },
      {
        index: 6,
        height: null,
        cells: [{
          row: 6,
          col: 1,
          styleIndex: 1,
          value: {
            type: 'text',
            text: 'large rich tail',
            runs: [
              { text: 'large ', font: { ...fonts[1] } },
              { text: 'rich tail' },
            ],
          },
        }],
      },
    ],
    colWidths: { 1: 10 },
    rowHeights: { 2: 15 },
    defaultColWidth: 8.43,
    defaultRowHeight: 15,
    mergeCells: [{ top: 3, left: 1, bottom: 3, right: 2 }],
    freezeRows: 0,
    freezeCols: 0,
    conditionalFormats: [],
    images: [],
    charts: [],
  };
}

describe('XLSX automatic row height (ECMA-376 §18.3.1.73 / Office auto-fit)', () => {
  it.each(['projection', 'prepared'] as const)('keeps %s fitting on the worksheet language snapshot', (mode) => {
    // Two words fit on a line at the English width, one at the Japanese.
    const threeWords = (): Worksheet => {
      const sheet = worksheet();
      sheet.rows[0].cells[0].value = { type: 'text', text: 'abcd efgh ijkl' };
      return sheet;
    };
    const ws = threeWords();
    ws.themeJapaneseMinorFont = 'Meiryo';
    const themedStyles: Styles = {
      ...styles,
      fonts: styles.fonts.map((font) => ({ ...font, scheme: 'minor' })),
    };
    const ctx = measurementContext();
    ctx.measureText = (text: string) => ({
      width: [...text].length * (ctx.font.includes('"Meiryo"') ? 14 : 7),
    }) as TextMetrics;
    const fit = (sheet: Worksheet): Worksheet => {
      bindXlsxCanvasFonts(ctx, sheet);
      if (mode === 'projection') return worksheetWithAutoRowHeights(ctx, sheet, themedStyles);
      applyAutoRowHeights(ctx, sheet, themedStyles);
      return sheet;
    };
    vi.stubGlobal('navigator', { language: 'en-US' });
    const english = fit(ws);
    const englishHeight = english.rowHeights[1];
    for (const language of ['ja-JP', 'en-US']) {
      vi.stubGlobal('navigator', { language });
      expect(fit(ws)).toBe(english);
      expect(fit(ws).rowHeights[1]).toBe(englishHeight);
    }
    vi.stubGlobal('navigator', { language: 'ja-JP' });
    const fresh = threeWords();
    fresh.themeJapaneseMinorFont = ws.themeJapaneseMinorFont;
    expect(fit(fresh).rowHeights[1]).toBeGreaterThan(englishHeight);
    // A real size invalidation must still measure with the original language.
    invalidateAutoRowHeights(english);
    expect(fit(english).rowHeights[1]).toBe(englishHeight);
    expect(english.rowHeights[2]).toBe(15);
  });

  it('preserves compact manual row dimensions through auto-height clones and column refits', () => {
    const ws = worksheet();
    setRowResizeRanges(ws, [{ first: 1, last: 1048576, height: 63 }]);
    const projection = worksheetWithAutoRowHeights(measurementContext(), ws, styles);
    expect(getGridGeometryForWorksheet(projection).row.sizeOf(1)).toBe(84);
    expect(getGridGeometryForWorksheet(projection).row.sizeOf(1048576)).toBe(84);
    expect(ws.rowHeights).toEqual({ 2: 15 });
    invalidateAutoRowHeights(projection);
    projection.colWidths[1] = 30;
    GridGeometry.invalidate(projection);
    applyAutoRowHeights(measurementContext(), projection, styles);
    expect(getGridGeometryForWorksheet(projection).row.sizeOf(1)).toBe(84);
    expect(projection.rowHeights).toEqual({ 2: 15 });
  });
  it('fits wrapped, rich, large, and rotated text while preserving explicit and merged rows', () => {
    const ws = worksheet();
    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(true);

    // 19 glyphs × 7px wrap into two lines in the 74px content band:
    // 2 × 18px Calibri line boxes + 4px top/bottom inset = 40px = 30pt.
    expect(ws.rowHeights[1]).toBe(30);
    expect(ws.rowHeights[2]).toBe(15); // authored row@ht always wins
    expect(ws.rowHeights[3]).toBeUndefined(); // merged text counts as one line
    expect(ws.rowHeights[4]).toBeGreaterThan(15); // single large-font line
    expect(ws.rowHeights[5]).toBeGreaterThan(15); // rotated width becomes vertical extent
    expect(ws.rowHeights[6]).toBeGreaterThan(ws.rowHeights[1]); // rich max run metrics

    const rowAxis = getGridGeometryForWorksheet(ws).row;
    expect(rowAxis.sizeOf(1)).toBe(rowHeightToPx(30));
    expect(rowAxis.sizeOf(3)).toBe(rowHeightToPx(15));
    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(false);
  });

  it('keeps a wrap-enabled value that still fits one line at the default height', () => {
    const ws = worksheet();
    ws.rows = [{
      index: 1,
      height: null,
      cells: [{ row: 1, col: 1, styleIndex: 1, value: { type: 'text', text: 'short' } }],
    }];
    ws.rowHeights = {};

    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(false);
    expect(ws.rowHeights).toEqual({});
  });

  it('refits after a column-width change without replacing manual row overrides', () => {
    const ws = worksheet();
    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(true);
    expect(ws.rowHeights[1]).toBe(30);

    ws.colWidths[1] = 30;
    invalidateAutoRowHeights(ws, [2]);
    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(true);
    expect(ws.rowHeights[1]).toBeUndefined();
    expect(ws.rowHeights[2]).toBe(15);

    const manual = worksheet();
    applyAutoRowHeights(measurementContext(), manual, styles);
    const sameNumericHeight = manual.rowHeights[1];
    invalidateAutoRowHeights(manual, [1]);
    applyAutoRowHeights(measurementContext(), manual, styles);
    expect(manual.rowHeights[1]).toBe(sameNumericHeight);
  });

  it('does not measure ordinary default-height cells in a dense sheet', () => {
    const ws = worksheet();
    ws.rows = Array.from({ length: 1_000 }, (_, index) => ({
      index: index + 1,
      height: null,
      cells: [{
        row: index + 1,
        col: 1,
        styleIndex: 0,
        value: { type: 'number' as const, number: index },
      }],
    }));
    ws.rowHeights = {};
    ws.mergeCells = [];
    const measured = countingMeasurementContext();

    expect(applyAutoRowHeights(measured.ctx, ws, styles)).toBe(false);
    expect(measured.count()).toBe(0);
  });

  it('does not grow a Normal-font single line because the default row rounds down to 19px', () => {
    const ws = worksheet();
    ws.defaultRowHeight = 14.25;
    ws.defaultFontFamily = 'Calibri';
    ws.defaultFontSize = 11;
    ws.rows = [{
      index: 1,
      height: null,
      cells: [{ row: 1, col: 1, styleIndex: 0, value: { type: 'text', text: 'ordinary' } }],
    }];
    ws.rowHeights = {};
    ws.mergeCells = [];
    const measured = countingMeasurementContext();

    expect(rowHeightToPx(ws.defaultRowHeight)).toBe(19);
    expect(applyAutoRowHeights(measured.ctx, ws, styles)).toBe(false);
    expect(ws.rowHeights).toEqual({});
    expect(measured.count()).toBe(0);
  });

  it('gates automatic rows on the Normal font, not the larger default font', () => {
    // <fonts>[0] (column MDW) is 20pt while the Normal style is 11pt: a 20pt
    // cell still exceeds the Normal line box and must be measured.
    const ws = worksheet();
    ws.defaultFontFamily = 'Calibri';
    ws.defaultFontSize = 20;
    ws.normalFontSize = 11;
    ws.rows = [{
      index: 1,
      height: null,
      cells: [{ row: 1, col: 1, styleIndex: 2, value: { type: 'text', text: 'large' } }],
    }];
    ws.rowHeights = {};
    ws.mergeCells = [];

    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(true);
    expect(ws.rowHeights[1]).toBeGreaterThan(ws.defaultRowHeight);
  });

  it('uses the tallest rich run for an unwrapped automatic row', () => {
    const ws = worksheet();
    ws.rows = [{
      index: 1,
      height: null,
      cells: [{
        row: 1,
        col: 1,
        styleIndex: 0,
        value: {
          type: 'text',
          text: 'ordinary large',
          runs: [
            { text: 'ordinary ' },
            { text: 'large', font: { ...fonts[1] } },
          ],
        },
      }],
    }];
    ws.rowHeights = {};
    ws.mergeCells = [];

    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(true);
    expect(ws.rowHeights[1]).toBeGreaterThan(15);
  });

  // Windows Excel PDF: every cell of a merge in one row counts one horizontal
  // line of its font; no cell of a merge over several rows counts.
  describe('merged cells', () => {
    const wide = 'words that need several lines in one narrow column';
    const oneLine = (fontSize: number) => Math.ceil(rowHeightToPx(fontSize * 1.2) + 2);
    const fit = (cells: Worksheet['rows'][number]['cells'], merge: Worksheet['mergeCells'][number] | null) => {
      const ws = worksheet();
      ws.rows = [{ index: 1, height: null, cells }];
      ws.rowHeights = {};
      ws.mergeCells = merge ? [merge] : [];
      applyAutoRowHeights(measurementContext(), ws, styles);
      return getGridGeometryForWorksheet(ws).row.sizeOf(1);
    };
    const across = { top: 1, bottom: 1, left: 1, right: 4 };
    const down = { top: 1, bottom: 2, left: 1, right: 2 };
    const text = (styleIndex: number, value = 'Title') =>
      ({ row: 1, col: 1, styleIndex, value: { type: 'text' as const, text: value } });
    const blank = (col: number, styleIndex: number) =>
      ({ row: 1, col, styleIndex, value: { type: 'empty' as const } });

    it('fits a merge in one row to the size of its text, as an unmerged cell', () => {
      expect(fit([text(2)], across)).toBe(oneLine(20));
      expect(fit([text(2)], across)).toBe(fit([text(2)], null));
      expect(fit([text(2), blank(2, 0)], across)).toBe(oneLine(20));
    });

    it('counts empty merges and the format of covered cells', () => {
      expect(fit([blank(1, 2)], across)).toBe(oneLine(20));
      expect(fit([text(0), blank(2, 2)], across)).toBe(oneLine(20));
    });

    it('counts the largest run', () => {
      const rich = { ...text(0), value: { type: 'text' as const, text: 'ab', runs: [{ text: 'a' }, { text: 'b', font: { ...fonts[1] } }] } };
      expect(fit([rich], across)).toBe(oneLine(20));
    });

    it('counts the font of the cell where every run is smaller, merged or not', () => {
      const small = { ...text(2), value: { type: 'text' as const, text: 'ab', runs: [{ text: 'ab', font: { ...fonts[0] } }] } };
      expect(fit([small], across)).toBe(oneLine(20));
      expect(fit([small], null)).toBe(oneLine(20));
    });

    it('leaves out wrapped lines, rotation and stacking', () => {
      const normal = rowHeightToPx(15);
      for (const cell of [text(1, wide), text(1, 'a\nb'), text(3, wide), text(4, 'Stack')]) {
        expect(fit([cell], null)).toBeGreaterThan(normal);
        expect(fit([cell], across)).toBe(normal);
      }
    });

    it('leaves out every cell of a merge over several rows', () => {
      expect(fit([text(2), blank(2, 2)], down)).toBe(rowHeightToPx(15));
    });

    it('reads each merge a bounded number of times, not once per merged cell', () => {
      const count = 500;
      let reads = 0;
      const ws = worksheet();
      ws.rows = Array.from({ length: count }, (_, i) => ({
        index: i * 2 + 1, height: null, cells: [{ ...text(2), row: i * 2 + 1 }],
      }));
      ws.rowHeights = {};
      ws.mergeCells = Array.from({ length: count }, (_, i) => ({
        get top() { reads++; return i * 2 + 1; }, bottom: i * 2 + 2, left: 1, right: 1,
      }));
      expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(false);
      expect(reads).toBeLessThan(count * 50);
    });
  });

  // Windows Excel PDF: defaults of 12 and 24 pt with customHeight.
  it('fits a row element under a manually authored default, and leaves absent rows to it', () => {
    for (const [height, manual] of [[12, true], [30, true], [12, false]] as const) {
      const ws = worksheet();
      ws.defaultRowHeight = height;
      ws.defaultRowHeightCustom = manual;
      ws.rows = [
        { index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex: 0, value: { type: 'text', text: 'one line' } }] },
        { index: 2, height: null, cells: [] },
      ];
      ws.rowHeights = {};
      ws.mergeCells = [];

      expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(true);
      const { row } = getGridGeometryForWorksheet(ws);
      expect([1, 2, 3].map((index) => row.sizeOf(index))).toEqual([20, 20, rowHeightToPx(height)]);
    }
  });

  it('fits a row to the font of a cell without a value', () => {
    const ws = worksheet();
    ws.rows = [
      { index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex: 0, value: { type: 'empty' } }] },
      { index: 2, height: null, cells: [{ row: 2, col: 1, styleIndex: 2, value: { type: 'empty' } }] },
    ];
    ws.rowHeights = {};
    ws.mergeCells = [];

    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(true);
    expect(ws.rowHeights[1]).toBeUndefined();
    expect(ws.rowHeights[2]).toBeGreaterThan(15);
  });

  // The rule and what it was read from: see applyAutoRowHeights.
  it('fits a row to one line of the cells merged within it, and not to a merge over rows', () => {
    const title = { type: 'text' as const, text: 'one two three four five six' };
    const largeRun = { ...title, runs: [{ text: 'one ' }, { text: 'two three', font: { ...fonts[1] } }] };
    // The heights of rows 1 and 2: a value in A1, and B1 and A2 without one.
    const heights = (bottomOfMerge: number | null, a: number, b: number, value: typeof title = title) => {
      const ws = worksheet();
      ws.rows = [
        { index: 1, height: null, cells: [
          { row: 1, col: 1, styleIndex: a, value },
          { row: 1, col: 2, styleIndex: b, value: { type: 'empty' } },
        ] },
        { index: 2, height: null, cells: [{ row: 2, col: 1, styleIndex: a, value: { type: 'empty' } }] },
      ];
      ws.rowHeights = {};
      ws.mergeCells = bottomOfMerge === null ? [] : [{ top: 1, left: 1, bottom: bottomOfMerge, right: 2 }];
      applyAutoRowHeights(measurementContext(), ws, styles);
      return [ws.rowHeights[1], ws.rowHeights[2]];
    };
    const [oneLine] = heights(null, 2, 0);
    expect(oneLine).toBe(25.5); // 20pt: a line of 32px and the bottom inset
    expect(heights(1, 2, 0)[0]).toBe(oneLine);
    // Wrapped, the text has more lines, which count only where it is not merged.
    expect(heights(null, 7, 0)[0]).toBeGreaterThan(oneLine);
    expect(heights(1, 7, 0)[0]).toBe(oneLine);
    // A large run and a large covered cell count too.
    expect(heights(1, 0, 0, largeRun)[0]).toBe(oneLine);
    expect(heights(1, 0, 2)[0]).toBe(oneLine);
    expect(heights(2, 2, 2)).toEqual([undefined, undefined]);
  });

  it('preserves a row marked customHeight even when ht is absent', () => {
    const ws = worksheet();
    ws.rows = [{ ...ws.rows[0], customHeight: true }];
    ws.rowHeights = {};
    ws.mergeCells = [];

    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(false);
    expect(ws.rowHeights).toEqual({});
  });

  it('uses the same compact glyph slots as paint for stacked text', () => {
    const ws = worksheet();
    ws.rows = [{
      index: 1,
      height: null,
      cells: [{ row: 1, col: 1, styleIndex: 4, value: { type: 'text', text: '縦書' } }],
    }];
    ws.rowHeights = {};
    ws.mergeCells = [];

    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(true);
    expect(ws.rowHeights[1]).toBe(27);
  });

  // Row heights Excel for Windows gives rows without `ht` on load (control
  // workbooks, issue #2592): the lines of wrapped text grow a row, the width
  // of a number does not.
  it('grows a row for the lines paint lays out', () => {
    const grown = (
      styleIndex: number, value: Worksheet['rows'][number]['cells'][number]['value'], width = 30,
    ): boolean => {
      const ws = worksheet();
      ws.rows = [{ index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex, value }] }];
      ws.colWidths = { 1: width };
      ws.rowHeights = {};
      ws.mergeCells = [];
      applyAutoRowHeights(measurementContext(), ws, styles);
      return ws.rowHeights[1] !== undefined;
    };
    const text = { type: 'text' as const, text: 'top\nbottom' };
    // Without Wrap Text a line feed does not break the line.
    expect(grown(0, text)).toBe(false);
    expect(grown(1, text)).toBe(true);
    // Unless they are the boundaries of its content (an OpenDocument cell).
    expect(grown(0, { ...text, explicitBreaks: true })).toBe(true);
    // A number does not wrap: the spaces of its format in a narrow column
    // do not grow the row, Wrap Text on.
    const number = { type: 'number' as const, number: 12345 };
    expect(grown(5, number, 5)).toBe(false);
    // The line feed of its format is a line of paint and grows the row.
    // (Excel keeps that row one line high and shows one of the lines; which
    // one is not measured yet.)
    expect(grown(6, number)).toBe(true);
    expect(grown(1, { type: 'text', text: 'one two three' }, 5)).toBe(true);
  });

  it('sizes a row for an unwrapped text of very many runs', () => {
    // More runs than a call takes arguments.
    const ws = worksheet();
    const runs: Array<{ text: string; font?: typeof fonts[number] }> = Array.from({ length: 150_000 }, () => ({ text: 'x' }));
    // One larger run makes the row a candidate for growing.
    runs[75_000] = { text: 'x', font: { ...fonts[1] } };
    ws.rows = [{
      index: 1, height: null,
      cells: [{ row: 1, col: 1, styleIndex: 0, value: { type: 'text', text: 'x'.repeat(runs.length), runs } }],
    }];
    ws.rowHeights = {};
    ws.mergeCells = [];
    expect(applyAutoRowHeights(measurementContext(), ws, styles)).toBe(true);
    expect(ws.rowHeights[1]).toBeGreaterThan(15);
  });

  it('measures a wrapped General boolean with the inset paint uses', () => {
    // General centres booleans (§18.18.40); like paint, measurement keeps the
    // General indent inset, so an indented TRUE in a narrow wrapping column
    // fits exactly as the same General text does.
    const general = (value: Worksheet['rows'][number]['cells'][number]['value']): Worksheet => ({
      ...worksheet(),
      rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex: 0, value }] }],
      colWidths: { 1: 1.5 },
      rowHeights: {},
      mergeCells: [],
    });
    const generalStyles: Styles = {
      ...styles,
      cellXfs: [{ ...xf(0, { wrapText: true, indent: 1 }), alignH: null }],
    };
    const bool = general({ type: 'bool', bool: true });
    const text = general({ type: 'text', text: 'TRUE' });
    applyAutoRowHeights(measurementContext(), bool, generalStyles);
    applyAutoRowHeights(measurementContext(), text, generalStyles);
    expect(bool.rowHeights[1]).toBe(text.rowHeights[1]);
  });

  it('preserves the caller-authoritative MDW on a render-local auto-height projection', () => {
    const source = worksheet();
    source.rowHeights = {};
    source.mergeCells = [];
    GridGeometry.forWorksheet(source, 13);

    const projection = worksheetWithAutoRowHeights(measurementContext(), source, styles);

    expect(projection).not.toBe(source);
    expect(source.rowHeights).toEqual({});
    expect(projection.rowHeights[1]).toBeDefined();
    expect(getGridGeometryForWorksheet(projection).maximumDigitWidth).toBe(13);
  });

  it('does not rescan a worker projection whose viewer supplied derived row heights', () => {
    const workerProjection = worksheet();
    workerProjection.rowHeights = { 1: 30 };
    const measured = countingMeasurementContext();
    markAutoRowHeightsPrepared(workerProjection);

    const rendered = worksheetWithAutoRowHeights(measured.ctx, workerProjection, styles);

    expect(rendered).toBe(workerProjection);
    expect(rendered.rowHeights[1]).toBe(30);
    expect(measured.count()).toBe(0);
  });
});

it('does not reuse a render-local autoheight projection under an older worksheet policy', () => {
  const source = worksheet();
  source.mergeCells = [];
  const raised = normalizeXlsxWorksheetPolicy({ xlsxWorksheetLimits: { maxCells: 300_000 } });
  bindWorksheetPolicy(source, raised);
  const ctx = measurementContext();
  const first = worksheetWithAutoRowHeights(ctx, source, styles);
  expect(getWorksheetPolicy(first)).toBe(raised);
  expect(worksheetWithAutoRowHeights(ctx, source, styles)).toBe(first);
  bindWorksheetPolicy(source, DEFAULT_XLSX_WORKSHEET_POLICY);
  const lowered = worksheetWithAutoRowHeights(ctx, source, styles);
  expect(getWorksheetPolicy(lowered)).toBe(DEFAULT_XLSX_WORKSHEET_POLICY);
});
