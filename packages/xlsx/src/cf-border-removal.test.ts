import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { Border, Styles, Worksheet } from './types.js';

const edge = (style: string, color: string | null = null) => ({ style, color });

const red = edge('thin', '#FF0000');
const RED_BOX: Border = { left: red, right: red, top: red, bottom: red };

/** Red strokes painted in a sheet of `rows` by `cols` cells with the border
 *  `cell` under a conditional format whose dxf carries `border`, in a view that
 *  starts at `from`. */
function strokes(
  border: Border, cols = 1, rows = 1, cell = RED_BOX, from = { row: 1, col: 1 }, hidden = {},
): unknown[] {
  const seen: unknown[] = [];
  const noop = () => {};
  const target: Record<string | symbol, unknown> = {
    canvas: { width: 300, height: 100 },
    measureText: (text: string) => ({ width: text.length * 7 }),
    stroke: () => { seen.push(target.strokeStyle); },
  };
  const ctx = new Proxy(target, {
    get: (t, key) => key in t ? t[key] : noop,
    set: (t, key, value) => { t[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderViewport(ctx, {
    name: 'Sheet1',
    rows: Array.from({ length: rows }, (_, r) => ({
      index: r + 1, height: null,
      cells: Array.from({ length: cols }, (_, i) => ({ row: r + 1, col: i + 1, styleIndex: 1, value: { type: 'number', number: 5 } })),
    })),
    colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15, ...hidden,
    mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
    conditionalFormats: [{
      sqref: [{ top: 1, left: 1, bottom: rows, right: cols }],
      rules: [{ type: 'expression', formula: 'TRUE', dxfId: 0, priority: 1 }],
    }],
  } as unknown as Worksheet, {
    fonts: [{ name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null }],
    fills: [], borders: [{ left: null, right: null, top: null, bottom: null }, cell], numFmts: [],
    dxfs: [{ font: null, fill: null, border }],
    cellXfs: [0, 1].map(borderId => ({ fontId: 0, fillId: 0, borderId, numFmtId: 0, alignH: null })),
  } as unknown as Styles, { ...from, rows, cols });
  return seen.filter(color => color === 'rgba(255,0,0,1)');
}

describe('conditional-format borders over the cell border', () => {
  it('removes an edge the dxf names without a style, and keeps one it leaves out', () => {
    expect(strokes({ left: null, right: null, top: null, bottom: null })).toHaveLength(4);
    const none = edge('none');
    expect(strokes({ left: none, right: none, top: null, bottom: null })).toHaveLength(2);
    expect(strokes({ left: none, right: none, top: none, bottom: none })).toHaveLength(0);
  });

  it('does not bring back the edge of a neighbour that is cleared, too', () => {
    const none = edge('none');
    expect(strokes({ left: none, right: none, top: none, bottom: none }, 3)).toHaveLength(0);
  });

  it.each([['bottom', { row: 2, col: 1 }], ['right', { row: 1, col: 2 }]] as const)(
    'takes over the %s edge of a cell just outside the view as its format leaves it', (side, from) => {
      const noEdge = { left: null, right: null, top: null, bottom: null };
      const cell = { ...noEdge, [side]: red };
      const [cols, rows] = [from.col, from.row];
      // The view holds the second cell alone: its own edge and its neighbour's.
      expect(strokes(noEdge, cols, rows, cell, from)).toHaveLength(2);
      expect(strokes({ ...noEdge, [side]: edge('none') }, cols, rows, cell, from)).toHaveLength(0);
      // An edge that only the conditional format gives the two cells.
      expect(strokes(cell, cols, rows, noEdge, from)).toHaveLength(2);
      // A hidden first cell adds none, also where the second has a weaker edge.
      const hidden = side === 'bottom' ? { rowHeights: { 1: 0 } } : { colWidths: { 1: 0 } };
      expect(strokes(cell, cols, rows, noEdge, from, hidden)).toHaveLength(1);
      // Nor does its own edge show.
      const bare = { ...noEdge };
      expect(strokes(bare, cols, rows, cell, from, hidden)).toHaveLength(1);
      const blue = edge('hair', '#0000FF');
      const weaker = { ...noEdge, left: blue, top: blue };
      expect(strokes(cell, cols, rows, weaker, from)).toHaveLength(2);
      expect(strokes(cell, cols, rows, weaker, { row: 1, col: 1 }, hidden)).toHaveLength(1);
    });

  // Windows Excel PDF of a clearing cell on each side of its neighbour.
  it.each([
    ['top', 'bottom', 2, 1], ['bottom', 'top', 1, 1], ['left', 'right', 1, 2], ['right', 'left', 1, 1],
  ] as const)('hides the own %s border of the neighbour of a cleared edge', (side, facing, row, col) => {
    const across = side === 'left' || side === 'right';
    const [rows, cols] = across ? [1, 2] : [2, 1];
    const none = { left: null, right: null, top: null, bottom: null };
    const at = (
      cell: Border, rules: { row: number; col: number; border: Border }[], view = { rows, cols }, firstMatch = false,
    ): number => {
      const seen: unknown[] = [];
      const target: Record<string | symbol, unknown> = {
        canvas: { width: 300, height: 100 }, measureText: () => ({ width: 7 }),
        stroke: () => { seen.push(target.strokeStyle); },
      };
      const ctx = new Proxy(target, {
        get: (t, key) => key in t ? t[key] : () => {},
        set: (t, key, value) => { t[key] = value; return true; },
      }) as unknown as CanvasRenderingContext2D;
      const own = (r: number, c: number) => (r === row && c === col ? 0 : 1);
      renderViewport(ctx, {
        name: 'Sheet1',
        rows: Array.from({ length: rows }, (_, r) => ({
          index: r + 1, height: null,
          cells: Array.from({ length: cols }, (_, c) => ({
            row: r + 1, col: c + 1, styleIndex: own(r + 1, c + 1), value: { type: 'number', number: 5 },
          })),
        })),
        colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
        mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
        conditionalFormats: rules.map(({ row: r, col: c }, i) => ({
          firstMatch, sqref: [{ top: r, left: c, bottom: r, right: c }],
          rules: [{ type: 'expression', formula: 'TRUE', dxfId: i, priority: i + 1 }],
        })),
      } as unknown as Worksheet, {
        fonts: [{ name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null }],
        fills: [], borders: [none, cell], numFmts: [],
        dxfs: rules.map(({ border }) => ({ font: null, fill: null, border })),
        cellXfs: [0, 1].map(borderId => ({ fontId: 0, fillId: 0, borderId, numFmtId: 0, alignH: null })),
      } as unknown as Styles, { row: 1, col: 1, ...view });
      return seen.filter(color => color === 'rgba(255,0,0,1)').length;
    };
    const cell = { ...none, [facing]: red };
    const neighbour = { row: across ? 1 : 3 - row, col: across ? 3 - col : 1 };
    expect(at(cell, [])).toBe(1);
    expect(at(cell, [{ row, col, border: { ...none, [side]: edge('none') } }])).toBe(0);
    // Not where the format clears another edge or gives the neighbour its edge.
    expect(at(cell, [{ row, col, border: { ...none, [facing]: edge('none') } }])).toBe(1);
    const clearing = { row, col, border: { ...none, [side]: edge('none') } };
    const giving = { ...neighbour, border: cell };
    expect(at(none, [clearing, giving])).toBe(1);
    expect(at(none, [giving, clearing])).toBe(1);
    // A given edge replaces the neighbour's own, even a stronger one.
    const black = edge('hair', '#000000');
    expect(at({ ...none, [facing]: edge('medium', '#FF0000') }, [{ row, col, border: { ...none, [side]: black } }]))
      .toBe(0);
    // Where a block's first matching format alone applies, the stronger stays:
    // the lower or right one of the two cells, painted last, draws it.
    expect(at({ ...none, [facing]: edge('medium', '#FF0000') },
      [{ row, col, border: { ...none, [side]: black } }], undefined, true)).toBe(side === 'top' || side === 'left' ? 2 : 1);
    // It shows also where the cell that is given it is out of view, as below a
    // frozen row over scrolled ones.
    if (side === 'top' || side === 'left') {
      const own = { ...none, [facing]: black };
      expect(at(own, [{ row, col, border: { ...none, [side]: red } }], { rows: 1, cols: 1 })).toBe(1);
    }
  });

  it('evaluates the format of each cell once per paint', () => {
    let read = 0;
    const thin = edge('thin'), medium = edge('medium');
    const dxf = { font: null, fill: null, border: { left: null, right: null, top: null, bottom: null } };
    const worksheet = {
      name: 'Sheet1',
      rows: [1, 2, 3].map(index => ({
        index, height: null,
        cells: [1, 2, 3].map(col => ({ row: index, col, styleIndex: 1, value: { type: 'number', number: 5 } })),
      })),
      colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
      mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
      conditionalFormats: [{
        sqref: [{ top: 1, left: 1, bottom: 3, right: 3 }],
        rules: [{ type: 'expression', formula: 'TRUE', dxfId: 0, priority: 1 }],
      }],
    } as unknown as Worksheet;
    const styles = {
      fonts: [{ name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null }],
      // The edge of the cell above or to the left is the stronger one.
      fills: [], borders: [{}, { left: thin, top: thin, right: medium, bottom: medium }], numFmts: [],
      dxfs: Object.defineProperty([dxf], 0, { get: () => { read++; return dxf; } }),
      cellXfs: [0, 1].map(borderId => ({ fontId: 0, fillId: 0, borderId, numFmtId: 0, alignH: null })),
    } as unknown as Styles;
    const ctx = new Proxy({} as Record<string | symbol, unknown>, {
      get: (t, key) => (key === 'measureText' ? () => ({ width: 7 }) : key === 'canvas' ? { width: 300, height: 100 } : key in t ? t[key] : () => {}),
      set: (t, key, value) => { t[key] = value; return true; },
    }) as unknown as CanvasRenderingContext2D;
    const paint = () => renderViewport(ctx, worksheet, styles, { row: 1, col: 1, rows: 3, cols: 3 });
    paint();
    read = 0;
    paint();
    // And one look whether any dxf has a border.
    expect(read).toBe(9 + 1);
  });
});
