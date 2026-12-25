import { describe, expect, it } from 'vitest';
import { drawTextDecoLine } from './render/cell-text.js';
import { renderViewport } from './renderer.js';
import type { Styles, Worksheet } from './types.js';

type Line = { width: number; at: number };

/** A context that records the horizontal lines it is given. */
function recorder() {
  const lines: Line[] = [];
  const noop = () => {};
  let from: [number, number] = [0, 0];
  const target: Record<string | symbol, unknown> = {
    canvas: { width: 300, height: 100 },
    measureText: (text: string) => ({ width: text.length * 7 }),
    moveTo: (x: number, y: number) => { from = [x, y]; },
    lineTo: (x: number, y: number) => {
      if (y === from[1] && x !== from[0]) lines.push({ width: target.lineWidth as number, at: y });
    },
  };
  const ctx = new Proxy(target, {
    get: (t, key) => key in t ? t[key] : noop,
    set: (t, key, value) => { t[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, lines };
}

/** Whether a line covers whole device pixels at dpr 1. */
const covers = ({ width, at }: Line) => width >= 1 && Number.isInteger(at - width / 2);

describe('thin lines at dpr 1', () => {
  it('covers whole pixels with an underline', () => {
    for (const double of [false, true]) {
      const { ctx, lines } = recorder();
      drawTextDecoLine(ctx, 0, 40, 10.3, '#000', double, 1);
      expect(lines).toHaveLength(double ? 2 : 1);
      expect(lines.every(covers)).toBe(true);
    }
  });

  it('keeps an underline of half a CSS pixel at dpr 2', () => {
    const { ctx, lines } = recorder();
    drawTextDecoLine(ctx, 0, 40, 10.3, '#000', false, 2);
    expect(lines[0].width).toBe(0.5);
  });

  it('covers whole pixels with both rails of a double border', () => {
    const { ctx, lines } = recorder();
    renderViewport(ctx, {
      name: 'Sheet1',
      rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex: 0, value: { type: 'empty' } }] }],
      colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
      mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
      conditionalFormats: [], showGridlines: false,
    } as unknown as Worksheet, {
      fonts: [{ name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null }],
      fills: [], borders: [{ bottom: { style: 'double', color: '#FF0000' } }], numFmts: [], dxfs: [],
      cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0, alignH: null }],
    } as unknown as Styles, { row: 1, col: 1, rows: 1, cols: 1 }, { dpr: 1 });
    // The two rails are the only pair of lines two pixels apart.
    const rails = lines.filter(a => lines.some(b => Math.abs(a.at - b.at) === 2));
    expect(rails.length).toBeGreaterThanOrEqual(2);
    expect(rails.every(covers)).toBe(true);
  });
});
