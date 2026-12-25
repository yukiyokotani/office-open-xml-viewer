import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { Border, Styles, Worksheet } from './types.js';

const edge = (style: string, color: string | null = null) => ({ style, color });

/** Colours of the strokes painted in a sheet of one row and `cols` cells with
 *  thin red borders under a conditional format whose dxf carries `border`. */
function strokes(border: Border, cols = 1): unknown[] {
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
  const red = edge('thin', '#FF0000');
  renderViewport(ctx, {
    name: 'Sheet1',
    rows: [{
      index: 1, height: null,
      cells: Array.from({ length: cols }, (_, i) => ({ row: 1, col: i + 1, styleIndex: 0, value: { type: 'number', number: 5 } })),
    }],
    colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
    conditionalFormats: [{
      sqref: [{ top: 1, left: 1, bottom: 1, right: cols }],
      rules: [{ type: 'expression', formula: 'TRUE', dxfId: 0, priority: 1 }],
    }],
  } as unknown as Worksheet, {
    fonts: [{ name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null }],
    fills: [], borders: [{ left: red, right: red, top: red, bottom: red }], numFmts: [],
    dxfs: [{ font: null, fill: null, border }],
    cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0, alignH: null }],
  } as unknown as Styles, { row: 1, col: 1, rows: 1, cols });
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
});
