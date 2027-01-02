import { describe, expect, it } from 'vitest';
import type { Cell, PrintSettings, Row, Styles, Worksheet } from '../../types.js';
import { GridGeometry } from '../grid-geometry.js';
import { DotAxis } from './dot-axis.js';
import { planPrint, printDigitWidth, printPage, type PrintMetrics, type PrintPlan } from './print-plan.js';
import { printNameRanges } from './print-names.js';

// Calibri 11. A default column has 64 px, round(64 * 47 / 7) = 430 dots, and a
// default row 15 pt = 125 dots. On A4 the margins leave 4961 - 840 = 4121 by
// 7016 - 900 = 6116 dots: 9 columns (3870; 10 are 4300) and 48 rows (6000).
const METRICS: PrintMetrics = { screenDigit: 7, printDigit: 47, screenDefaultRow: 15, printDefaultRow: 15 };
const COL = 430;
const ROW = 125;

const NO_BORDER = { left: null, right: null, top: null, bottom: null };
const xf = (fillId: number, borderId: number, fontId = 0) => ({
  fontId, fillId, borderId, numFmtId: 0, alignH: null, alignV: null, wrapText: false,
});
/** 0 plain, 1 filled, 2 bordered, 3 another font, 4 a gradient, 5 a diagonal, 6 an edge of style none */
const STYLES = {
  fonts: [], numFmts: [], dxfs: [],
  fills: [
    { patternType: 'none', fgColor: null, bgColor: null },
    { patternType: 'solid', fgColor: '#FF0000', bgColor: null },
    { patternType: 'none', fgColor: null, bgColor: null, gradient: { stops: [] } },
  ],
  borders: [NO_BORDER, { ...NO_BORDER, bottom: { style: 'thin', color: null } },
    { ...NO_BORDER, diagonalUp: { style: 'thin', color: null } }, { ...NO_BORDER, top: { style: 'none', color: null } }],
  cellXfs: [xf(0, 0), xf(1, 0), xf(0, 1), xf(0, 0, 1), xf(2, 0), xf(0, 2), xf(0, 3)],
} as unknown as Styles;

const EMPTY: Cell['value'] = { type: 'empty' };
const text = (value: string): Cell['value'] => ({ type: 'text', text: value });

function cell(row: number, col: number, value: Cell['value'] = text('x'), more: Partial<Cell> = {}): Row {
  return { index: row, height: null, cells: [{ row, col, value, ...more }] };
}

/** A sheet whose last printed cell is `lastRow`, `lastCol`. */
function sheet(lastRow: number, lastCol: number, more: Partial<Worksheet> = {}): Worksheet {
  return {
    name: 'S', rows: lastRow > 0 ? [cell(lastRow, lastCol)] : [], colWidths: {}, rowHeights: {},
    defaultColWidth: 9.140625, defaultRowHeight: 15, mergeCells: [], freezeRows: 0, freezeCols: 0,
    conditionalFormats: [], images: [], charts: [], printSettings: { pageSetup: { paperSize: 9 } }, ...more,
  };
}

const withSettings = (settings: PrintSettings) => ({ printSettings: { pageSetup: { paperSize: 9 }, ...settings } });
const names = (area?: string, titles?: string) => ({
  definedNames: [
    ...(area ? [{ name: '_xlnm.Print_Area', formula: area }] : []),
    ...(titles ? [{ name: '_xlnm.Print_Titles', formula: titles }] : []),
  ],
});
const plan = (worksheet: Worksheet, metrics: Partial<PrintMetrics> = {}) =>
  planPrint(worksheet, STYLES, { ...METRICS, ...metrics });
const starts = ({ ranges }: PrintPlan) => ranges.map(({ rowStarts, colStarts }) => [rowStarts, colStarts]);

describe('paper and margins', () => {
  const size = (pageSetup: PrintSettings['pageSetup']) => {
    const { paper } = plan(sheet(1, 1, { printSettings: pageSetup && { pageSetup } }));
    return [paper.width, paper.height];
  };
  it.each([
    ['no pageSetup', undefined, [4961, 7016]],
    ['no paperSize', {}, [5100, 6600]],
    ['A4', { paperSize: 9 }, [4961, 7016]],
    ['JIS B5', { paperSize: 13 }, [4299, 6071]],
    ['A3 transverse', { paperSize: 67 }, [7016, 9921]],
    ['an unknown number', { paperSize: 999 }, [5100, 6600]],
    ['landscape', { paperSize: 9, orientation: 'landscape' as const }, [7016, 4961]],
    ['a custom size', { paperSize: 9, paperWidth: '100mm', paperHeight: '100mm' }, [4961, 7016]],
  ])('%s', (_, setup, expected) => expect(size(setup)).toEqual(expected));

  it('takes 0.7 and 0.75 in for absent margins and does not scale them', () => {
    expect(plan(sheet(1, 1)).margins).toEqual({ left: 420, right: 420, top: 450, bottom: 450 });
    expect(plan(sheet(1, 1, { printSettings: { pageSetup: { scale: 50 }, pageMargins: { left: 1, top: 0 } } })).margins)
      .toEqual({ left: 600, right: 420, top: 0, bottom: 450 });
  });
});

describe('sizes', () => {
  it('rounds the digit at the whole pixel size of the font', () => {
    expect(printDigitWidth(1038 / 2048, 11)).toBe(47); // 92 px * 0.50684 = 46.6
  });
  it('turns pixels into dots by the digits', () => {
    const { colAxis } = plan(sheet(1, 3, { colWidths: { 2: 2, 3: 0 } }));
    expect([1, 2, 3].map((col) => colAxis.sizeOf(col))).toEqual([430, 94, 0]); // 64, 14 and 0 px
  });
  it('scales heights by the default rows, and asks for a height that is not stated', () => {
    const rows = [cell(1, 1), cell(2, 1), cell(3, 1), { ...cell(4, 1), hidden: true }];
    const { rowAxis } = plan(sheet(0, 0, { rows, rowHeights: { 1: 30 } }), {
      printDefaultRow: 14.4, rowHeight: ({ index }) => (index === 2 ? 20 : index === 4 ? 50 : undefined),
    });
    // 30, 20, 15 (default), 0 (hidden) and 15 pt, times 600 / 72 * 0.96
    expect([1, 2, 3, 4, 5].map((row) => rowAxis.sizeOf(row))).toEqual([240, 160, 120, 0, 120]);
  });
  it('drops less than 7/8 of a dot of a height', () => {
    // 8 dots a point: 144, 192 and 240 dots, less 1/10, 1/8 and 1/5 of a dot.
    const height = (points: number) =>
      plan(sheet(1, 1, { rowHeights: { 1: points } }), { printDefaultRow: 14.4 }).rowAxis.sizeOf(1);
    expect([18 - 0.1 / 8, 24 - 0.125 / 8, 30 - 0.2 / 8].map(height)).toEqual([144, 192, 239]);
  });
  it('rounds each row and column by itself at a scale', () => {
    const { rowAxis, colAxis, rowAxis: { offsetOf } } = plan(sheet(1, 1, withSettings({ pageSetup: { paperSize: 9, scale: 50 } })));
    expect([colAxis.sizeOf(1), rowAxis.sizeOf(1), offsetOf.call(rowAxis, 11)]).toEqual([215, 63, 630]);
  });
});

describe('automatic breaks', () => {
  it('fills pages with whole rows and columns', () => {
    const result = plan(sheet(100, 20));
    expect(starts(result)).toEqual([[[1, 49, 97], [1, 10, 19]]]);
    expect(result.pageCount).toBe(9);
  });
  it('fills columns up to 8 dots before the margin', () => {
    // 2 * 430 + 8 = 868 dots between the margins, then one less.
    const at = (width: number) => plan(sheet(1, 4, withSettings({
      pageMargins: { left: 0, right: (4961 - width) / 600 },
    }))).ranges[0].colStarts;
    expect(at(868)).toEqual([1, 3]);
    expect(at(867)).toEqual([1, 2, 3, 4]);
  });
  it('keeps the rows below the height', () => {
    const at = (height: number) => plan(sheet(4, 1, withSettings({
      pageMargins: { top: 0, bottom: (7016 - height) / 600 },
    }))).ranges[0].rowStarts;
    expect(at(251)).toEqual([1, 3]);
    expect(at(250)).toEqual([1, 2, 3, 4]);
  });
  it('puts at least one row on a page and lets hidden ones cost nothing', () => {
    // Row 2 is higher than the page. Hidden rows make no page of their own.
    const rowHeights = { 1: 0, 2: 800, 3: 0, 4: 800, 5: 0 };
    expect(starts(plan(sheet(5, 1, { rowHeights })))).toEqual([[[1, 4], [1]]]);
    expect(plan(sheet(0, 0, { rows: [cell(2, 1)], rowHeights: { 1: 0, 2: 0 } })).pageCount).toBe(0);
  });
});

describe('fitted scale', () => {
  const fitted = (setup: PrintSettings['pageSetup'], more: Partial<Worksheet> = {}) => plan(sheet(100, 20, {
    printSettings: { fitToPage: true, pageSetup: { paperSize: 9, ...setup } }, ...more,
  }));
  it.each([
    // 20 columns may have 205 dots each: round(430 * 0.47) = 202, 0.48 gives 206.
    // 100 rows may have 61 dots each: round(125 * 0.49) = 61, 0.50 gives 63.
    ['one page by default, without scale', { scale: 80 }, 47, 1],
    ['any number across', { fitToWidth: 0 }, 49, 2],
    ['any number down', { fitToHeight: 0 }, 47, 1],
    ['no limit', { fitToWidth: 0, fitToHeight: 0 }, 100, 9],
    ['two by two', { fitToWidth: 2, fitToHeight: 2 }, 95, 4],
    ['never above 100', { fitToWidth: 9, fitToHeight: 9 }, 100, 9],
  ])('%s', (_, setup, scale, pages) => {
    const result = fitted(setup);
    expect([result.scale, result.pageCount]).toEqual([scale, pages]);
  });
  it('stops at 10 per cent', () => {
    const result = fitted({ fitToWidth: 1, fitToHeight: 0 }, { rows: [cell(1, 200)] });
    expect([result.scale, result.ranges[0].colStarts.length]).toEqual([10, 3]); // 95 of 43 dots a page
  });
  it('ignores the scale option unless it fits, and the limits unless fitToPage', () => {
    expect(plan(sheet(100, 20, withSettings({ pageSetup: { paperSize: 9, scale: 80, fitToWidth: 1 } }))).scale).toBe(80);
  });
  it('takes one scale for all areas, each of which fits by itself', () => {
    const result = fitted({}, names('S!$A$1:$T$1,S!$A$1:$A$50'));
    expect([result.scale, result.pageCount]).toEqual([47, 2]);
  });
  it('counts the titles but not the headings', () => {
    // Column A beside B:T is 20 columns again; A and the area alone are 19.
    const area = names('S!$B$1:$T$1', 'S!$A:$A');
    expect(fitted({}, area).scale).toBe(47);
    expect(fitted({}, names('S!$B$1:$T$1')).scale).toBe(50); // 216 dots: 215, 0.51 gives 219
    // At 47 per cent the headings are in the way of the twentieth column: 81 dots
    // beside 20 * 202 = 4040 of 4113.
    const headed = fitted({}, { ...area, printSettings: {
      fitToPage: true, pageSetup: { paperSize: 9 }, printOptions: { headings: true },
    } });
    expect([headed.scale, headed.pageCount, headed.headingHeight, headed.ranges[0].headingWidth]).toEqual([47, 2, 59, 81]);
  });
});

describe('manual breaks', () => {
  const broken = (settings: PrintSettings, more: Partial<Worksheet> = {}) =>
    starts(plan(sheet(100, 5, { ...withSettings(settings), ...more })))[0];
  const all = { min: 0, max: 16383, man: true };
  it('breaks after the row and counts afresh from there', () => {
    expect(broken({ rowBreaks: [{ id: 10, ...all }] })[0]).toEqual([1, 11, 59]);
  });
  it('breaks after the column', () => {
    expect(broken({ colBreaks: [{ id: 2, max: 1048575, man: true }] })[1]).toEqual([1, 3]);
  });
  it('ignores breaks that are automatic, repeated, outside or at the end', () => {
    const rowBreaks = [{ id: 20, min: 0, max: 16383 }, { id: 30, ...all }, { id: 30, ...all }, { id: 100, ...all }, { id: 200, ...all }];
    expect(broken({ rowBreaks })[0]).toEqual([1, 31, 79]);
  });
  it('prints a blank page for hidden rows between two breaks', () => {
    const hidden = (first: number, last: number) =>
      ({ rowHeights: Object.fromEntries(Array.from({ length: last - first + 1 }, (_, i) => [first + i, 0])) });
    const at = (ids: number[], rows: Partial<Worksheet>) =>
      broken({ rowBreaks: ids.map((id) => ({ id, ...all })) }, rows)[0];
    expect(at([20, 40], hidden(21, 40))).toEqual([1, 21, 41, 89]);
    const result = plan(sheet(60, 1, {
      ...withSettings({ rowBreaks: [20, 40].map((id) => ({ id, ...all })) }), ...hidden(21, 40),
    }));
    expect(printPage(result, 1)).toMatchObject({ rows: { first: 21, last: 40 }, height: 0 });
    // A break among hidden rows breaks at the next row that shows.
    expect(at([30], hidden(21, 40))).toEqual([1, 31, 89]);
    // Hidden ones at an end of the range, or in a range without any other.
    const ends = { rowHeights: { ...hidden(1, 5).rowHeights, ...hidden(96, 100).rowHeights } };
    expect(at([5, 95], ends)).toEqual([6, 54]);
    expect(at([20, 40], hidden(1, 100))).toEqual([]);
    const colBreaks = [1, 2].map((id) => ({ id, max: 1048575, man: true }));
    expect(broken({ colBreaks }, { colWidths: { 2: 0 } })[1]).toEqual([1, 2, 3]);
  });
  it('counts a break whose span touches the range', () => {
    const at = (min: number, max: number) =>
      broken({ rowBreaks: [{ id: 10, min, max, man: true }] }, names('S!$C$1:$E$20'))[0];
    expect(at(0, 1)).toEqual([1]); // A:B
    expect(at(0, 2)).toEqual([1, 11]); // A:C
    expect(at(4, 9)).toEqual([1, 11]); // E:J
    expect(at(5, 9)).toEqual([1]); // F:J
  });
  it('drops them in a fitted direction and keeps them in the other', () => {
    const settings: PrintSettings = {
      fitToPage: true, pageSetup: { paperSize: 9, fitToWidth: 1, fitToHeight: 0 },
      rowBreaks: [{ id: 10, ...all }], colBreaks: [{ id: 2, max: 1048575, man: true }],
    };
    expect(broken(settings)).toEqual([[1, 11, 59], [1]]);
    settings.pageSetup = { paperSize: 9, fitToWidth: 0, fitToHeight: 9 };
    expect(broken(settings)).toEqual([[1, 49, 97], [1, 3]]);
  });
});

describe('print areas and titles', () => {
  it('prints each range on its own pages, in list order and in full', () => {
    const result = plan(sheet(3, 1, names("'a,b''!'!$C$60:$D$120,S!$A$1")));
    expect(result.ranges.map(({ rows, cols, pagesBefore }) => [rows, cols, pagesBefore])).toEqual([
      [{ first: 60, last: 120 }, { first: 3, last: 4 }, 0],
      [{ first: 1, last: 1 }, { first: 1, last: 1 }, 2],
    ]);
    expect(result.pageCount).toBe(3);
    expect([0, 1, 2].map((page) => printPage(result, page)).map(({ rows, cols }) => [rows.first, rows.last, cols.first]))
      .toEqual([[60, 107, 3], [108, 120, 3], [1, 1, 1]]);
  });
  it('cuts whole rows and columns to the used range', () => {
    const area = (value: string) => plan(sheet(30, 5, names(value))).ranges.map(({ rows, cols }) => [rows, cols]);
    expect(area('S!$B:$C')).toEqual([[{ first: 1, last: 30 }, { first: 2, last: 3 }]]);
    expect(area('S!$4:$50')).toEqual([[{ first: 4, last: 50 }, { first: 1, last: 5 }]]);
    expect(area('S!$A$1:$XFD$1048576')).toEqual([[{ first: 1, last: 30 }, { first: 1, last: 5 }]]);
  });
  it('repeats the titles that lie before the first own row, which take room', () => {
    // 48 rows a page, 2 of them titles from the second page on.
    const result = plan(sheet(100, 20, names(undefined, 'S!$A:$A,S!$1:$2')));
    expect(starts(result)).toEqual([[[1, 49, 95], [1, 10, 18]]]);
    expect(printPage(result, 0)).toMatchObject({ titleRows: undefined, titleCols: undefined });
    expect(printPage(result, 4)).toMatchObject({
      titleRows: { first: 1, last: 2 }, rows: { first: 49, last: 94 },
      titleCols: { first: 1, last: 1 }, cols: { first: 10, last: 17 },
      width: 9 * COL, height: 48 * ROW,
    });
  });
  it('repeats part of the titles where a page starts inside them', () => {
    const result = plan(sheet(6, 1, { ...names('S!$A$3:$A$6', 'S!$1:$4') }));
    expect(printPage(result, 0)).toMatchObject({
      titleRows: { first: 1, last: 2 }, rows: { first: 3, last: 6 }, height: 6 * ROW,
    });
    expect(printPage(plan(sheet(6, 1, names('S!$A$3:$A$6', 'S!$7:$8'))), 0).titleRows).toBeUndefined();
  });
  it('gives hidden titles no room', () => {
    const result = plan(sheet(100, 1, { ...names(undefined, 'S!$1:$2'), rowHeights: { 1: 0, 2: 0 } }));
    expect(starts(result)[0][0]).toEqual([1, 51, 99]);
  });
  it.each([
    ['S!$A$1', [{ rows: { first: 1, last: 1 }, cols: { first: 1, last: 1 } }]],
    ['S!$C$5:$A$2', [{ rows: { first: 2, last: 5 }, cols: { first: 1, last: 3 } }]],
    ['#REF!$A$1:$C$9', []],
    ['#REF!,S!$A$2', [{ rows: { first: 2, last: 2 }, cols: { first: 1, last: 1 } }]],
    ['OFFSET(S!$A$1,0,0,5,5)', []],
    ['S!$A', []], ['S!$A$1:$B', []], ['S!$XFE$1', []], ['', []],
  ])('reads the name %s', (formula, expected) => {
    expect(printNameRanges([{ name: '_xlnm.Print_Area', formula }], '_xlnm.Print_Area')).toEqual(expected);
  });
  it("prefers the sheet's own name to one of the workbook", () => {
    const own = ['S!$A$1', 'S!$A$2'].map((formula) => ({ name: '_xlnm.Print_Area', formula }));
    expect(printNameRanges(own, '_xlnm.Print_Area')[0].rows).toEqual({ first: 2, last: 2 });
  });
});

describe('used range', () => {
  const last = (more: Partial<Worksheet>, metrics: Partial<PrintMetrics> = {}) => {
    const range = plan(sheet(0, 0, more), metrics).ranges[0];
    return range ? [range.rows.last, range.cols.last] : null;
  };
  it.each([
    ['a value', cell(3, 2), [3, 2]],
    ['an empty string', cell(3, 2, text('')), [3, 2]],
    ['a formula without a value', cell(3, 2, EMPTY, { formula: 'A1' }), [3, 2]],
    ['a fill', cell(3, 2, EMPTY, { styleIndex: 1 }), [3, 2]],
    ['a border', cell(3, 2, EMPTY, { styleIndex: 2 }), [3, 2]],
    ['a diagonal border', cell(3, 2, EMPTY, { styleIndex: 5 }), [3, 2]],
    ['a border of style none', cell(3, 2, EMPTY, { styleIndex: 6 }), null],
    ['a gradient', cell(3, 2, EMPTY, { styleIndex: 4 }), [3, 2]],
    ['a font alone', cell(3, 2, EMPTY, { styleIndex: 3 }), null],
    ['an empty cell', cell(3, 2, EMPTY), null],
  ])('%s', (_, row, expected) => expect(last({ rows: [row] })).toEqual(expected));

  it('does not count heights, widths and column styles', () => {
    expect(last({ rowHeights: { 9: 40 }, colWidths: { 9: 40 }, colStyleRanges: [{ min: 1, max: 9, styleIndex: 1 }] })).toBeNull();
  });
  it('reaches as far as text and a merged cell with a value', () => {
    expect(last({ rows: [cell(3, 2)] }, { textReach: (column) => column + 4 })).toEqual([3, 6]);
    const mergeCells = [{ top: 3, left: 2, bottom: 5, right: 4 }];
    expect(last({ rows: [cell(3, 2)], mergeCells }, { textReach: (column) => column })).toEqual([5, 4]);
    expect(last({ rows: [cell(3, 2, EMPTY)], mergeCells })).toBeNull();
    expect(last({ rows: [cell(3, 2)], mergeCells: [{ top: 3, left: 2, bottom: 1048576, right: 4 }] })).toEqual([3, 4]);
  });
  it('reaches a sparkline in a cell without a value', () => {
    expect(last({ rows: [cell(1, 1)], sparklineGroups: [{ sparklines: [{ row: 2, col: 4, values: [1] }] }] as never })).toEqual([2, 4]);
  });
  it('reaches the end cell of a drawing even at offset 0', () => {
    const marks = { fromCol: 1, fromColOff: 0, fromRow: 1, fromRowOff: 0, toCol: 4, toColOff: 0, toRow: 6, toRowOff: 0 };
    const image = { ...marks, anchorTag: 'twoCellAnchor', nativeExtCx: 0, nativeExtCy: 0 } as Worksheet['images'][0];
    expect(last({ images: [image] })).toEqual([7, 5]);
    // On paper 140 px are 875 dots: from B2 in columns of 430 they end in D, 50 px in row 4.
    const sized = { ...image, toCol: 0, toRow: 0, anchorTag: 'oneCellAnchor', anchorExtCx: 140 * 9525, anchorExtCy: 50 * 9525 } as typeof image;
    expect(last({ images: [sized] })).toEqual([4, 4]);
    const chart = { ...marks, toCol: 1, toColOff: 140 * 9525, toRow: 1, toRowOff: 50 * 9525 } as Worksheet['charts'][0];
    expect(last({ charts: [chart] })).toEqual([4, 4]);
    // The end cell counts also if it is hidden, and nothing after it.
    const spanning = { ...marks, toColOff: 64 * 9525 } as Worksheet['charts'][0];
    const hidden = { colWidths: { 5: 0 }, rowHeights: { 7: 0, 8: 0 } };
    expect(last({ charts: [spanning], ...hidden })).toEqual([7, 5]);
    expect(last({ shapeGroups: [{ ...image, shapes: [] }] })).toEqual([7, 5]);
    expect(last({ slicers: [{ ...marks, caption: '', items: [] }] })).toEqual([7, 5]);
  });
  it('prints blank pages inside the range, none for an empty sheet and one for a print area', () => {
    expect(plan(sheet(0, 0, { rows: [cell(1, 1), cell(140, 1)] })).pageCount).toBe(3);
    expect(plan(sheet(0, 0)).pageCount).toBe(0);
    expect(plan(sheet(0, 0, names('S!$B$2:$C$3'))).pageCount).toBe(1);
    expect(plan(sheet(0, 0, names('S!$A:$C'))).pageCount).toBe(1);
  });
  it('gives a chart sheet no pages', () => {
    expect(plan(sheet(1, 1, { isChartSheet: true })).pageCount).toBe(0);
  });
  it('leaves the cached layout of the screen alone', () => {
    const worksheet = sheet(3, 3);
    const screen = GridGeometry.forWorksheet(worksheet, 8);
    plan(worksheet);
    expect(GridGeometry.forWorksheetMeasured(worksheet, () => 7)).toBe(screen);
  });
});

describe('pages', () => {
  const order = (pageOrder: 'downThenOver' | 'overThenDown') => {
    const result = plan(sheet(60, 12, withSettings({ pageSetup: { paperSize: 9, pageOrder } })));
    return Array.from({ length: result.pageCount }, (_, page) => {
      const { rows, cols } = printPage(result, page);
      return [rows.first, cols.first];
    });
  };
  it('go down first, or over first, within one range', () => {
    expect(order('downThenOver')).toEqual([[1, 1], [49, 1], [1, 10], [49, 10]]);
    expect(order('overThenDown')).toEqual([[1, 1], [1, 10], [49, 1], [49, 10]]);
  });
  it('do not exist outside the plan', () => {
    expect(() => printPage(plan(sheet(1, 1)), 1)).toThrow(RangeError);
    expect(() => printPage(plan(sheet(1, 1)), -1)).toThrow(RangeError);
    expect(() => printPage(plan(sheet(1, 1)), 0.5)).toThrow(RangeError);
  });
  it('centre the block', () => {
    const settings = withSettings({ printOptions: { horizontalCentered: true, verticalCentered: true } });
    // (4121 - 860 - 16) / 2 = 1622.5 and (6116 - 375 - 15) / 2 = 2863
    expect(printPage(plan(sheet(3, 2, settings)), 0)).toMatchObject({ x: 420 + 1622, y: 450 + 2863, width: 860, height: 375 });
    expect(printPage(plan(sheet(3, 2)), 0)).toMatchObject({ x: 420, y: 450 });
    // A column wider than the page starts at the margin.
    expect(printPage(plan(sheet(1, 1, { ...settings, colWidths: { 1: 200 } })), 0).x).toBe(420);
  });
  it('give the headings room', () => {
    const settings = withSettings({ printOptions: { headings: true } });
    // 3 * 47 + 32 = 173 dots, 4 digits 220; a default row above.
    const short = plan(sheet(999, 9, settings));
    expect([short.ranges[0].headingWidth, short.headingHeight]).toEqual([173, 125]);
    expect(starts(short)[0][0].slice(0, 2)).toEqual([1, 48]); // 47 rows
    expect(starts(short)[0][1]).toEqual([1]); // 173 + 3870 = 4043
    expect(plan(sheet(1000, 9, settings)).ranges[0].headingWidth).toBe(220);
    expect(printPage(short, 0)).toMatchObject({ width: 173 + 9 * COL, height: 48 * ROW });
    const half = plan(sheet(1, 1, { ...settings, printSettings: { pageSetup: { scale: 50 }, printOptions: { headings: true } } }));
    expect([half.ranges[0].headingWidth, half.headingHeight]).toEqual([87, 63]);
    // A sheet that hides its unstated rows still has a heading.
    expect(plan(sheet(1, 1, { ...settings, defaultRowHeight: 0, rowHeights: { 1: 15 } })).headingHeight).toBe(125);
  });
  it('start at the right margin in a right-to-left sheet', () => {
    const result = plan(sheet(1, 12, { rightToLeft: true }));
    expect(printPage(result, 0)).toMatchObject({ cols: { first: 1, last: 9 }, x: 4961 - 420 - 3870 });
    expect(printPage(result, 1)).toMatchObject({ cols: { first: 10, last: 12 }, x: 4961 - 420 - 1290 });
    const centred = plan(sheet(3, 2, { rightToLeft: true, ...withSettings({ printOptions: { horizontalCentered: true } }) }));
    expect(printPage(centred, 0).x).toBe(4961 - 420 - 1622 - 860);
  });
  it('carry the grid line option', () => {
    expect(plan(sheet(1, 1, withSettings({ printOptions: { gridLines: true } }))).gridLines).toBe(true);
    expect(plan(sheet(1, 1)).gridLines).toBe(false);
  });
});

describe('against a plain count, row by row', () => {
  /** A small generator with a fixed seed. */
  function random(seed: number): (below: number) => number {
    let state = seed;
    return (below) => { state = (state * 48271) % 2147483647; return state % below; };
  }
  const MARGIN_TO_MARGIN = 6116;

  /** Adds up row after row, as the rules say it. */
  function plainStarts(sizes: readonly number[], titles: number): number[] {
    const result: number[] = [];
    let index = 0;
    while (sizes.slice(index).some((size) => size > 0)) {
      result.push(index + 1);
      let sum = sizes.slice(0, Math.min(titles, index)).reduce((a, b) => a + b, 0);
      let shown = 0;
      while (index < sizes.length) {
        if (sizes[index] > 0 && shown > 0 && sum + sizes[index] >= MARGIN_TO_MARGIN) break;
        if (sizes[index] > 0) shown++;
        sum += sizes[index++];
      }
    }
    return result;
  }

  it('gives the same breaks and the same fitted scale as trying each', () => {
    const next = random(7);
    for (let round = 0; round < 60; round++) {
      const count = 20 + next(150);
      const points = Array.from({ length: count }, () => [0, 15, 15, 15, 30, 409, next(300)][next(7)]);
      const titles = next(4);
      const allowed = 1 + next(4);
      const more = {
        rowHeights: Object.fromEntries(points.map((height, index) => [index + 1, height])),
        ...names(undefined, titles ? `S!$1:$${titles}` : undefined),
      };
      const at = (scale: number) =>
        points.map((height) => Math.round((Math.floor((height * 600) / 72 + 1 / 8) * scale) / 100));
      expect(plan(sheet(count, 1, more)).ranges[0].rowStarts).toEqual(plainStarts(at(100), titles));
      let scale = 100;
      while (scale > 10 && plainStarts(at(scale), titles).length > allowed) scale--;
      expect(plan(sheet(count, 1, { ...more, printSettings: {
        fitToPage: true, pageSetup: { paperSize: 9, fitToWidth: 0, fitToHeight: allowed },
      } })).scale).toBe(scale);
    }
  });
});

describe('cost', () => {
  it('jumps over hidden rows up to the end of the sheet', () => {
    const result = plan(sheet(3, 1, { defaultRowHeight: 0, rowHeights: { 1: 15, 2: 15, 3: 15 }, ...names('S!$A$1:$A$1048575') }));
    expect(starts(result)).toEqual([[[1], [1]]]);
    expect(result.rowAxis.lastEndingBy(375)).toBe(1048576);
    expect(result.rowAxis.indexAt(375)).toBe(1048576);
  });
  it('follows the slices of a sheet with one far cell, not its pages or rows', () => {
    const result = plan(sheet(1048576, 16384));
    expect(result.ranges[0].rowStarts).toHaveLength(Math.ceil(1048576 / 48));
    expect(result.ranges[0].colStarts).toHaveLength(Math.ceil(16384 / 9));
    expect(result.pageCount).toBe(21846 * 1821);
    expect(printPage(result, result.pageCount - 1)).toMatchObject({
      rows: { first: 1048561, last: 1048576 }, cols: { first: 16381, last: 16384 },
    });
  });
  it('keeps one list of slices for areas that share their rows', () => {
    const colBreaks = [{ id: 1, min: 0, max: 99, man: true }];
    const areas = names('S!$A$1:$C$200,S!$D$1:$F$200,S!$A$101:$C$300');
    const { ranges } = plan(sheet(1, 1, { ...withSettings({ colBreaks }), ...areas }));
    expect(ranges[1].rowStarts).toBe(ranges[0].rowStarts);
    expect(ranges.map(({ colStarts }) => colStarts)).toEqual([[1, 2], [4], [1]]);
  });
  it('adds up stated and default sizes', () => {
    const axis = DotAxis.of(1048576, 2, Array.from({ length: 1000 }, (_, i) => [i + 1, 3] as const));
    expect([axis.offsetOf(1001), axis.offsetOf(1048577), axis.indexAt(3001)]).toEqual([3000, 3000 + 2 * 1047576, 1001]);
  });
});
