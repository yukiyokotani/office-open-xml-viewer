import { describe, expect, it } from 'vitest';
import type { Cell, Styles, Worksheet } from '../../xlsx/src/types.js';
import { bindXlsxCanvasFonts, renderViewport } from '../../xlsx/src/renderer.js';
import { loadSkiaForTests } from './test-imports';

const skia = await loadSkiaForTests();

// Rows of 20 pixels, headers of 50 and 22; the width of a column hangs on the font.
const [ROW, LEFT, TOP, WIDTH, HEIGHT] = [20, 50, 22, 700, 20 * 20 + 22];

const NONE = { left: null, right: null, top: null, bottom: null };
const edge = (style: string) => ({ style, color: '000000' });
const BORDERS = [
  NONE, { ...NONE, left: edge('thick') }, { ...NONE, right: edge('thick') }, { ...NONE, top: edge('thick') },
  { ...NONE, bottom: edge('thick') }, { ...NONE, left: edge('thin') }, { ...NONE, right: edge('thin') },
  { ...NONE, top: edge('thin') },
];
const [PLAIN, LEFT_EDGE, RIGHT_EDGE, , BOTTOM_EDGE, THIN_LEFT, THIN_RIGHT, THIN_TOP] = BORDERS.keys();
const [CENTRED, FILLED] = [BORDERS.length, BORDERS.length + 1];
const xf = (borderId: number, more: object = {}) =>
  ({ fontId: 0, fillId: 0, borderId, numFmtId: 0, alignH: null, alignV: null, wrapText: false, ...more });
const STYLES = {
  fonts: [{ bold: false, italic: false, underline: false, strike: false, size: 11, color: null, name: 'Arial' }],
  numFmts: [], dxfs: [], borders: BORDERS,
  fills: [
    { patternType: 'none', fgColor: null, bgColor: null },
    { patternType: 'solid', fgColor: 'FFCC00', bgColor: null },
  ],
  cellXfs: [...BORDERS.keys()].map((id) => xf(id)).concat(
    xf(0, { alignH: 'centerContinuous' }), xf(0, { fillId: 1 })),
} as unknown as Styles;

type Placed = [row: number, col: number, styleIndex: number, text?: string];
const merge = (top: number, left: number, bottom: number, right: number) => ({ top, left, bottom, right });

function sheet(cells: Placed[], more: Partial<Worksheet>): Worksheet {
  const rows = new Map<number, Cell[]>();
  for (const [row, col, styleIndex, text] of cells) {
    const value = text === undefined ? { type: 'empty' } : { type: 'text', text };
    rows.set(row, [...rows.get(row) ?? [], { row, col, styleIndex, value } as Cell]);
  }
  return {
    name: 'S', rows: [...rows].map(([index, own]) => ({ index, height: null, cells: own })),
    colWidths: {}, rowHeights: {}, defaultColWidth: 9.140625, defaultRowHeight: 15, mergeCells: [],
    freezeRows: 0, freezeCols: 0, conditionalFormats: [], images: [], charts: [], ...more,
  } as Worksheet;
}

/** The view that begins at `row` and `col`, and a reader of its pixels that takes
 *  places from the corner of cell A1, as it would lie if the sheet were not scrolled. */
function view(worksheet: Worksheet, row = 1, col = 1, options: object = {}) {
  const canvas = new skia!.Canvas(WIDTH, HEIGHT);
  (canvas as unknown as { gpu: boolean }).gpu = false;
  const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D;
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, WIDTH, HEIGHT);
  bindXlsxCanvasFonts(ctx, worksheet);
  renderViewport(ctx, worksheet, STYLES, { row, col, rows: 24, cols: 14 }, { width: WIDTH, height: HEIGHT, dpr: 1, ...options });
  return (x: number, y: number, w: number, h: number): string => {
    const left = worksheet.rightToLeft ? WIDTH - LEFT - (x - (col - 1) * COL) - w : LEFT + x - (col - 1) * COL;
    return Buffer.from(ctx.getImageData(left, TOP + y - (row - 1) * ROW, w, h).data).toString('base64');
  };
}

let COL = 0;
if (skia) {
  view(sheet([[1, 1, PLAIN, 'x']], {}), 1, 1, { onTextRun: (run: { width: number }) => { COL = run.width; } });
}

describe.skipIf(!skia)('a scrolled XLSX view', () => {
  for (const rightToLeft of [false, true]) {
    const named = rightToLeft ? 'right to left' : 'left to right';
    const same = (worksheet: Worksheet, row: number, col: number) => {
      const [x, y] = [(col - 1) * COL, (row - 1) * ROW];
      const [w, h] = [WIDTH - LEFT - x, HEIGHT - TOP - y];
      return view(worksheet, row, col)(x, y, w, h) === view(worksheet)(x, y, w, h);
    };

    it(`draws the lines of a merge that it cuts (${named})`, () => {
      const merged = sheet([[2, 2, PLAIN, 'M']], { rightToLeft, mergeCells: [merge(2, 2, 6, 5)] });
      for (const [row, col] of [[1, 3], [2, 3], [3, 1], [3, 2], [4, 4], [6, 5]]) {
        expect(same(merged, row, col), `${row},${col}`).toBe(true);
      }
      const edged = sheet(
        [[1, 2, BOTTOM_EDGE], [2, 2, PLAIN, 'M'], [6, 2, BOTTOM_EDGE], [2, 5, RIGHT_EDGE]],
        { rightToLeft, mergeCells: [merge(2, 2, 6, 5)] });
      for (const [row, col] of [[2, 3], [4, 4]]) expect(same(edged, row, col), `${row},${col}`).toBe(true);
      const under = sheet([2, 3, 4, 5].map((col): Placed => [1, col, BOTTOM_EDGE]), { rightToLeft, mergeCells: [merge(2, 2, 6, 5)] });
      expect(same(under, 2, 3)).toBe(true);
      // An edge of the merge's own is weighed as where its first cell is in the view.
      const topped = sheet([[2, 3, BOTTOM_EDGE], [3, 2, THIN_TOP]], { rightToLeft, mergeCells: [merge(3, 2, 6, 6)] });
      expect(same(topped, 1, 3)).toBe(true);
      const filled = sheet([[2, 2, FILLED]], { rightToLeft, mergeCells: [merge(2, 2, 6, 5)] });
      expect(same(filled, 4, 4)).toBe(true);
    });

    it(`has no filter arrow for a merge whose first column is hidden (${named})`, () => {
      const hidden = { rightToLeft, colWidths: { 3: 0 }, mergeCells: [merge(3, 3, 3, 5)] };
      const filtered = sheet([], { ...hidden, autoFilter: { ref: 'C3:C9', top: 3, left: 3, bottom: 9, right: 3 } } as Partial<Worksheet>);
      const all = [0, 0, WIDTH - LEFT, HEIGHT - TOP] as const;
      expect(view(filtered)(...all)).toBe(view(sheet([], hidden))(...all));
    });

    it(`draws the lines of a merge that frozen panes cut (${named})`, () => {
      const merged = sheet([[2, 2, PLAIN, 'M']], { rightToLeft, mergeCells: [merge(2, 2, 6, 5)], freezeRows: 3, freezeCols: 3 });
      const free = { ...merged, freezeRows: 0, freezeCols: 0 };
      // Away from the line that parts the panes.
      const [x, y, w, h] = [3 * COL + 4, 3 * ROW + 4, 4 * COL, 8 * ROW];
      // `view` takes the places from a view that begins with row 4 and column 4.
      const frozen = view(merged, 4, 4, { freezeRows: 3, freezeCols: 3 })(x + 3 * COL, y + 3 * ROW, w, h);
      expect(frozen).toBe(view(free)(x, y, w, h));
    });

    it(`draws the edge that only the column outside the view gives (${named})`, () => {
      const [towards, away] = rightToLeft ? [LEFT_EDGE, RIGHT_EDGE] : [RIGHT_EDGE, LEFT_EDGE];
      const edges = (style: number) => sheet([[3, 2, style]], { rightToLeft });
      expect(same(edges(towards), 1, 3)).toBe(true);
      const plain = sheet([], { rightToLeft });
      const at = [2 * COL, 0, 4 * COL, 6 * ROW] as const;
      expect(view(edges(towards), 1, 3)(...at)).not.toBe(view(plain, 1, 3)(...at));
      expect(view(edges(away), 1, 3)(...at)).toBe(view(plain, 1, 3)(...at));
    });

    it(`weighs an edge against the one that faces it (${named})`, () => {
      const painted = (col: number, ...cells: Placed[]) =>
        view(sheet(cells, { rightToLeft }))(col * COL - 2, 2 * ROW + 4, 4, ROW - 8);
      const [thick, thin] = rightToLeft ? [LEFT_EDGE, THIN_RIGHT] : [RIGHT_EDGE, THIN_LEFT];
      expect(painted(2, [3, 2, thick], [3, 3, thin])).toBe(painted(2, [3, 2, thick]));
      const [farThick, farThin] = rightToLeft ? [RIGHT_EDGE, THIN_LEFT] : [LEFT_EDGE, THIN_RIGHT];
      expect(painted(3, [3, 2, farThick], [3, 3, farThin])).toBe(painted(3, [3, 3, farThin]));
    });

    it(`has no grid line inside a run centred across a selection (${named})`, () => {
      const run = sheet([[3, 2, CENTRED, 'x'], [3, 3, CENTRED], [3, 4, CENTRED]], { rightToLeft });
      const read = view(run);
      const lineAt = (col: number) => {
        const strip = Buffer.from(read(col * COL - 2, 2 * ROW + 2, 4, 3), 'base64');
        return strip.some((value) => value !== 255);
      };
      expect([1, 2, 3, 4].map(lineAt)).toEqual([true, false, false, true]);
    });
  }
});
