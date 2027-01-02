import { describe, expect, it } from 'vitest';
import type { Cell, Row, Styles, Worksheet } from '../../xlsx/src/types.js';
import { planPrint, printPage, type PrintPage, type PrintPlan } from '../../xlsx/src/internal/print/print-plan.js';
import { paintPrintPage } from '../../xlsx/src/internal/print/page-frame.js';
import { bindXlsxCanvasFonts } from '../../xlsx/src/renderer.js';
import { loadSkiaForTests } from './test-imports';

const skia = await loadSkiaForTests();

// One dot on paper is one pixel here. The sheets have columns of 430 and rows of
// 125 dots, and paper that takes `COLS` columns and `ROWS` rows.
const METRICS = { screenDigit: 7, printDigit: 47, screenDefaultRow: 15, printDefaultRow: 15 };
const [COL, ROW, COLS, ROWS] = [430, 125, 3, 6];
const A4 = [4961, 7016];

const line = (style: string) => ({ style, color: '000000' });
const NO_BORDER = { left: null, right: null, top: null, bottom: null };
const xf = (alignH: string | null = null, fillId = 0, borderId = 0) =>
  ({ fontId: 0, fillId, borderId, numFmtId: 0, alignH, alignV: null, wrapText: false });
const [PLAIN, RED, BOXED, ACROSS, RIGHT, TURNED, LINED, BOXED_RIGHT] = [0, 1, 2, 3, 4, 5, 6, 7];
const STYLES = {
  fonts: [false, true].map((underline) =>
    ({ bold: false, italic: false, underline, strike: false, size: 11, color: null, name: 'Arial' })),
  numFmts: [], dxfs: [],
  fills: [
    { patternType: 'none', fgColor: null, bgColor: null },
    { patternType: 'solid', fgColor: 'FF0000', bgColor: null },
  ],
  borders: [NO_BORDER, { left: line('thick'), right: line('thick'), top: line('thick'), bottom: line('thick') }],
  cellXfs: [
    xf(), xf(null, 1), xf(null, 0, 1), xf('centerContinuous'), xf('right'),
    { ...xf('center'), textRotation: 90 }, { ...xf('distributed'), fontId: 1 }, xf('right', 0, 1),
  ],
} as unknown as Styles;

type Value = string | number | null;
function rowsOf(cells: [row: number, col: number, value: Value, styleIndex?: number][]): Row[] {
  const rows = new Map<number, Cell[]>();
  for (const [row, col, value, styleIndex = PLAIN] of cells) {
    const typed = value === null ? { type: 'empty' }
      : typeof value === 'number' ? { type: 'number', number: value } : { type: 'text', text: value };
    rows.set(row, [...rows.get(row) ?? [], { row, col, styleIndex, value: typed } as Cell]);
  }
  return [...rows].map(([index, own]) => ({ index, height: null, cells: own }));
}

function sheet(cells: Parameters<typeof rowsOf>[0], more: Partial<Worksheet> = {}, options: object = {}): Worksheet {
  return {
    name: 'S', rows: rowsOf(cells), colWidths: {}, rowHeights: {}, defaultColWidth: 9.140625, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, conditionalFormats: [], images: [], charts: [],
    printSettings: {
      pageSetup: { paperSize: 9 },
      pageMargins: { left: 0, top: 0, right: (A4[0] - COLS * COL - 20) / 600, bottom: (A4[1] - ROWS * ROW - 20) / 600 },
      ...options,
    },
    ...more,
  } as Worksheet;
}

const print = (area: string, titles?: string) => ({
  definedNames: [
    { name: '_xlnm.Print_Area', formula: area }, ...(titles ? [{ name: '_xlnm.Print_Titles', formula: titles }] : []),
  ],
});

/** Paints on white, one pixel a dot, `pad` pixels away from the corner. */
function paint(worksheet: Worksheet, plan: PrintPlan, page: PrintPage, pad = 0, printDigit = METRICS.printDigit) {
  const [width, height] = [page.width + 2 * pad, page.height + 2 * pad];
  const canvas = new skia!.Canvas(Math.max(1, width), Math.max(1, height));
  (canvas as unknown as { gpu: boolean }).gpu = false;
  const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D;
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, width, height);
  ctx.scale(600 / 96, 600 / 96);
  bindXlsxCanvasFonts(ctx, worksheet);
  paintPrintPage(ctx, worksheet, STYLES, plan, { ...page, x: pad, y: pad }, printDigit);
  const { data } = ctx.getImageData(0, 0, Math.max(1, width), Math.max(1, height));
  const at = (x: number, y: number) => data[(y * width + x) * 4 + 1]; // green: 0 on black and on red
  /** Dark pixels in a box measured from the corner of the block. */
  const ink = (x: number, y: number, w: number, h: number): number => {
    let count = 0;
    for (let v = y + pad; v < y + pad + h; v++) for (let u = x + pad; u < x + pad + w; u++) if (at(u, v) < 128) count++;
    return count;
  };
  return { at, ink, width, height };
}

function pages(worksheet: Worksheet, pad = 0) {
  const plan = planPrint(worksheet, STYLES, METRICS);
  return { plan, painted: Array.from({ length: plan.pageCount }, (_, i) => paint(worksheet, plan, printPage(plan, i), pad)) };
}

/** Pixels at which the pages differ from one drawing of the whole range, away from the page edges,
 *  where that one has half a line of each neighbour. */
function differences(worksheet: Worksheet): number {
  const { plan, painted } = pages(worksheet);
  const [range] = plan.ranges;
  const extent = (axis: PrintPlan['rowAxis'], { first, last }: { first: number; last: number }) =>
    axis.offsetOf(last + 1) - axis.offsetOf(first);
  const [width, height] = [extent(plan.colAxis, range.cols), extent(plan.rowAxis, range.rows)];
  const whole = paint(worksheet, plan, { range, rows: range.rows, cols: range.cols, x: 0, y: 0, width, height } as PrintPage);
  let count = 0;
  painted.forEach((page, index) => {
    const { rows, cols } = printPage(plan, index);
    const before = plan.colAxis.offsetOf(cols.first) - plan.colAxis.offsetOf(range.cols.first);
    const left = plan.rightToLeft ? width - before - page.width : before;
    const top = plan.rowAxis.offsetOf(rows.first) - plan.rowAxis.offsetOf(range.rows.first);
    for (let y = 14; y < page.height - 14; y++) {
      for (let x = 14; x < page.width - 14; x++) if (Math.abs(page.at(x, y) - whole.at(left + x, top + y)) > 30) count++;
    }
  });
  return count;
}

describe.skipIf(!skia)('a printed page', () => {
  const LONG = 'A long text that runs on over the empty cells beside it, and over the edge of the page';
  const GRID = { printOptions: { gridLines: true } };
  const mixed: Parameters<typeof rowsOf>[0] = [
    [1, 2, LONG], [2, 5, LONG, RIGHT], [3, 1, 'Merged'], [5, 1, null, RED], [5, 4, 1234.5], [6, 2, 'Across two pages', ACROSS],
    [6, 3, null, ACROSS], [6, 4, null, ACROSS], [7, 3, 'x', BOXED], [8, 4, 'y', BOXED], [12, 6, 'end'],
  ];
  const merged = { mergeCells: [{ top: 3, left: 2, bottom: 4, right: 5 }, { top: 5, left: 5, bottom: 9, right: 6 }] };

  it('shows its part of the sheet as it is when drawn whole', () => {
    const sheets = {
      plain: sheet(mixed, merged),
      gridLines: sheet(mixed, merged, GRID),
      rightToLeft: sheet(mixed, { ...merged, rightToLeft: true }, GRID),
      // Without the first text: one letter of it is smoothed from another fraction of a pixel.
      scaled: sheet(mixed.slice(1), { ...merged, ...print('S!$A$1:$L$20') }, { ...GRID, pageSetup: { paperSize: 9, scale: 50 } }),
      hidden: sheet(mixed, { ...merged, colWidths: { 3: 0, 5: 20 }, rowHeights: { 3: 0, 6: 0, 8: 40 } }, GRID),
      inside: sheet(mixed, { ...merged, ...print('S!$B$2:$F$9') }, GRID),
    };
    for (const [name, worksheet] of Object.entries(sheets)) {
      expect(planPrint(worksheet, STYLES, METRICS).pageCount, name).toBeGreaterThan(1);
      expect(differences(worksheet), name).toBe(0);
    }
  });

  it('takes text in from the cells of another page and cuts it at the edge', () => {
    const { painted: [first, second] } = pages(sheet([[1, 2, LONG]], print('S!$A$1:$F$1')), 30);
    expect(second.ink(0, 0, COL, ROW)).toBeGreaterThan(500);
    expect(first.ink(COLS * COL, 0, 30, ROW)).toBe(0);
    expect(second.ink(-30, 0, 30, ROW)).toBe(0);
    // A cell outside the print area gives its text as well.
    const area = pages(sheet([[1, 2, LONG]], print('S!$D$1:$F$1'))).painted[0];
    expect(area.ink(0, 0, COL, ROW)).toBe(second.ink(0, 0, COL, ROW));
  });

  it('paints a merge that began on another page as on its first', () => {
    const merge = { mergeCells: [{ top: 3, left: 3, bottom: 9, right: 4 }], ...print('S!$A$1:$F$12') };
    for (const style of [TURNED, LINED]) {
      for (const hidden of [{}, { rowHeights: { 3: 0 } }]) {
        const worksheet = sheet([[3, 3, 'A merged label', style]], { ...merge, ...hidden }, GRID);
        expect(differences(worksheet), `${style}`).toBe(0);
        // The label goes over the edge between the pages of the two columns.
        const ink = pages(worksheet).painted.slice(2).map((page) => page.ink(5, 0, COL - 10, page.height));
        expect(Math.max(...ink), `${style}`).toBeGreaterThan(500);
      }
    }
  });

  it('paints only the merge of a hidden row or column in which it begins', () => {
    const sheets = {
      column: sheet([[1, 2, 'M', RED], [2, 2, LONG, BOXED], [3, 2, null, RED], [3, 5, null]], {
        mergeCells: [{ top: 1, left: 2, bottom: 1, right: 5 }, { top: 4, left: 2, bottom: 5, right: 2 }], colWidths: { 2: 0 },
      }),
      row: sheet([[2, 1, 'M', RED], [2, 2, LONG, BOXED], [2, 3, null, BOXED], [5, 3, null]], {
        mergeCells: [{ top: 2, left: 1, bottom: 5, right: 1 }, { top: 2, left: 3, bottom: 2, right: 4 }], rowHeights: { 2: 0 },
      }),
    };
    const area = print('S!$A$1:$E$5');
    for (const [name, worksheet] of Object.entries(sheets)) {
      const { painted: [page] } = pages({ ...worksheet, ...area }, 30);
      const all = page.ink(-30, -30, page.width, page.height);
      const merge = name === 'column' ? page.ink(COL, 0, 2 * COL, ROW) : page.ink(0, ROW, COL, 3 * ROW);
      expect(merge, name).toBe(name === 'column' ? 2 * COL * ROW : 3 * COL * ROW);
      expect(all, name).toBe(merge);
    }
    // The first cell still takes the edge of the one before it.
    const cells: typeof mixed = [[2, COLS, null, BOXED], [1, 5, 'M'], [2, 7, 'x']];
    const edge = { mergeCells: [{ top: 2, left: 5, bottom: 2, right: 6 }], colWidths: { 5: 0 } };
    const second = pages(sheet(cells, edge), 30).painted[1];
    expect(second.ink(-15, ROW + 15, 30, 1)).toBe(19);
  });

  it('centres text across its whole selection, and draws no line in it', () => {
    const across = (from: number, to: number, value: string): typeof mixed =>
      Array.from({ length: to - from + 1 }, (_, i) => [1, from + i, i === 0 ? value : null, ACROSS]);
    const area = print('S!$A$1:$F$2');
    // The selection ends with the page, and its text does not.
    const beyond = sheet(across(2, COLS, 'M'.repeat(16)), area, GRID);
    expect(pages(beyond).painted[1].ink(0, 20, COL, 90)).toBeGreaterThan(500);
    expect(differences(beyond)).toBe(0);
    for (const rightToLeft of [false, true]) {
      const over = sheet(across(2, 5, 'x'), { ...area, rightToLeft }, GRID);
      expect(differences(over)).toBe(0);
      const { painted: [first, second] } = pages(over, 30);
      const white = (page: ReturnType<typeof paint>, x: number) =>
        [-3, -2, -1, 0, 1, 2, 3].every((d) => page.at(30 + x + d, 30 + 20) === 255);
      const sides = [white(first, COLS * COL), white(first, 0), white(second, 0), white(second, COLS * COL)];
      // A page that repeats the columns in which the selection begins shows the same of it.
      const titled = pages(sheet(across(1, 5, 'M'.repeat(40)), { ...print('S!$A$1:$F$2', 'S!$A:$A'), rightToLeft }, GRID)).painted;
      const inTitle = (page: ReturnType<typeof paint>) => page.ink(rightToLeft ? page.width - COL : 0, 0, COL, ROW);
      expect(inTitle(titled[0])).toBeGreaterThan(500);
      expect(inTitle(titled[1])).toBe(inTitle(titled[0]));
      const joint = rightToLeft ? titled[1].width - COL : COL;
      expect([-3, -2, -1, 0, 1, 2, 3].map((d) => titled[1].at(joint + d, 20))).toEqual(Array(7).fill(255));
      expect(sides).toEqual(rightToLeft ? [false, true, false, true] : [true, false, true, false]);
    }
  });

  it('paints the part of a shape that stands outside its box', () => {
    const callout = {
      fromCol: 0, fromRow: 0, toCol: 2, toRow: 3, fromColOff: 0, fromRowOff: 0, toColOff: 0, toRowOff: 0,
      shapes: [{
        x: 0, y: 0, w: 1, h: 1, rot: 0, flipH: false, flipV: false, fillColor: 'FF0000', strokeColor: null, strokeWidth: 0,
        geom: { type: 'preset', name: 'wedgeRectCallout', adj: [200000, 0] },
      }],
    };
    const worksheet = sheet([[1, 6, null, RED]], { shapeGroups: [callout] } as unknown as Partial<Worksheet>);
    expect(pages(worksheet).painted[1].ink(0, ROW, COL, ROW)).toBeGreaterThan(1000);
    expect(differences(worksheet)).toBe(0);
  });

  it('draws lines on the edge of the block in full', () => {
    const thick = (x: number, painted: ReturnType<typeof paint>) => painted.ink(x - 15, 15, 30, 1);
    const inner = pages(sheet([[1, 1, null], [2, 2, null, BOXED]])).painted[0].ink(COL - 15, ROW + 15, 30, 1);
    expect(inner).toBeGreaterThanOrEqual(18);
    const { painted } = pages(sheet([[1, 1, null, BOXED], [1, COLS, null, BOXED], [1, COLS + 1, null, BOXED]]), 30);
    expect([thick(0, painted[0]), thick(COLS * COL, painted[0]), thick(0, painted[1])]).toEqual([inner, inner, inner]);
    // Also where the text of the cell across the edge runs on into the page, and a line
    // of a cell outside is not drawn by half.
    const spilling = pages(sheet([[1, COLS, LONG, BOXED], [1, 6, 'x']]), 30).painted[1];
    expect(thick(0, spilling)).toBe(inner);
    const ahead = pages(sheet([[1, COLS + 1, LONG, BOXED_RIGHT], [1, 6, 'x']]), 30).painted[0];
    expect(ahead.ink(COLS * COL - 200, 30, 200, 90)).toBeGreaterThan(500);
    expect(ahead.ink(COLS * COL - 15, 20, 30, 1)).toBe(0);
    // And nothing but lines: a fill ends at the edge.
    const filled = pages(sheet([[1, 1, null, RED]]), 30).painted[0];
    expect([filled.ink(0, 0, COL, ROW), filled.ink(-30, -30, COL + 60, ROW + 60)]).toEqual([COL * ROW, COL * ROW]);
    // Also that of a merge which goes on, after the grid line of row 1 on that edge.
    const over = { mergeCells: [{ top: 2, left: 1, bottom: 2, right: 5 }] };
    const merge = pages(sheet([[1, 6, 'x'], [2, 1, null, RED]], over, GRID), 30).painted[0];
    expect([merge.ink(COLS * COL - 1, ROW + 50, 1, 1), merge.ink(COLS * COL, ROW, 30, ROW)]).toEqual([1, 0]);
  });

  it('repeats titles and paints the cells beside them', () => {
    const cells: typeof mixed = [[2, 2, null, RED], [9, 5, null, RED], [3, 1, LONG]];
    const { plan, painted } = pages(sheet(cells, print('S!$A$1:$E$10', 'S!$B:$B,S!$2:$2')));
    const last = printPage(plan, plan.pageCount - 1);
    expect(last).toMatchObject({ titleRows: { first: 2, last: 2 }, titleCols: { first: 2, last: 2 } });
    const red = painted[plan.pageCount - 1];
    expect(red.ink(0, 0, COL, ROW)).toBe(COL * ROW);
    const [x, y] = [
      COL + plan.colAxis.offsetOf(5) - plan.colAxis.offsetOf(last.cols.first),
      ROW + plan.rowAxis.offsetOf(9) - plan.rowAxis.offsetOf(last.rows.first),
    ];
    expect(red.ink(x, y, COL, ROW)).toBe(COL * ROW);
    expect(red.ink(0, 0, red.width, red.height)).toBe(2 * COL * ROW);
  });

  it('leaves out what belongs to the screen', () => {
    const marks = { autoFilter: { ref: 'A1:C3', top: 1, left: 1, bottom: 3, right: 3 }, commentRefs: ['A1', 'B2'] } as Partial<Worksheet>;
    const screen = { ...marks, showGridlines: true, freezeRows: 1, freezeCols: 1 };
    const { painted: [page] } = pages(sheet([[3, 3, null]], { ...screen, ...print('S!$A$1:$C$3') }));
    for (let y = 0; y < page.height; y++) for (let x = 0; x < page.width; x++) if (page.at(x, y) !== 255) expect([x, y]).toBe('white');
  });

  it('draws the grid on all four sides, also where a merge goes over the edge', () => {
    const more = { mergeCells: [{ top: 2, left: 3, bottom: 8, right: 4 }], ...print('S!$A$1:$F$12') };
    for (const rightToLeft of [false, true]) {
      const { plan, painted } = pages(sheet([[1, 1, null]], { ...more, rightToLeft }, GRID), 30);
      expect(painted).toHaveLength(4);
      painted.forEach((page, index) => {
        const grey = (x: number, y: number) =>
          [-3, -2, -1, 0, 1, 2, 3].some((d) => page.at(30 + x + d, 30 + y) < 230 || page.at(30 + x, 30 + y + d) < 230);
        // Beside the merge: row 1 or 12, and column 2 or 5.
        const row = printPage(plan, index).rows.first === 1 ? 60 : ROWS * ROW - 60;
        const sides = [grey(0, row), grey(COLS * COL, row), grey(1.5 * COL, 0), grey(1.5 * COL, ROWS * ROW)];
        expect(sides, `${rightToLeft} ${index}`).toEqual([true, true, true, true]);
      });
      // No line where the merge goes on.
      const inMerge = rightToLeft ? 30 : 30 + COLS * COL;
      expect([-3, -2, -1, 0, 1, 2, 3].map((d) => painted[0].at(inMerge + d, 30 + 3 * ROW + 50))).toEqual(Array(7).fill(255));
    }
  });

  it('takes an edge from the cell before it on another page', () => {
    const cells: typeof mixed = [[1, COLS, null, BOXED], [2, 6, 'x']];
    for (const rightToLeft of [false, true]) {
      const { painted: [, second] } = pages(sheet(cells, { rightToLeft }), 30);
      const edges = [second.ink(-15, 50, 30, 1), second.ink(COLS * COL - 15, 50, 30, 1)];
      expect(rightToLeft ? edges.reverse() : edges).toEqual([19, 0]);
      expect(second.ink(COL - 15, 50, 30, 1) + second.ink(2 * COL - 15, 50, 30, 1)).toBe(0);
    }
  });

  it('tells by the printed digits whether a number fits', () => {
    // The cell has 430 dots and a digit of the normal font 47.
    const worksheet = sheet([[1, 1, 12345678]]);
    const plan = planPrint(worksheet, STYLES, METRICS);
    const ink = (printDigit: number) => paint(worksheet, plan, printPage(plan, 0), 0, printDigit).ink(0, 0, COL, ROW);
    expect(ink(47)).not.toBe(ink(94));
  });

  it('paints a blank page for hidden rows, and keeps the room of headings free', () => {
    const rowBreaks = [1, 2].map((id) => ({ id, min: 0, max: 16383, man: true }));
    const blank = pages(sheet([[1, 1, 'a', RED], [3, 1, 'b', RED]], { rowHeights: { 2: 0 } }, { ...GRID, rowBreaks }), 30);
    expect(blank.painted.map((page) => page.ink(0, 0, COL, page.height - 60) > 0)).toEqual([true, false, true]);
    const { plan, painted: [page] } = pages(sheet([[1, 1, null, RED]], {}, { printOptions: { headings: true } }));
    const [left, top] = [plan.ranges[0].headingWidth, plan.headingHeight];
    expect([page.ink(0, 0, page.width, page.height), page.ink(left, top, COL, ROW)]).toEqual([COL * ROW, COL * ROW]);
  });
});
