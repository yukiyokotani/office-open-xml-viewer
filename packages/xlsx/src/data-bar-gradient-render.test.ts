import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { CfRule, Styles, Worksheet } from './types.js';

/** Colour stops and flat fills painted for a data bar over a filled cell. */
function paintBar(gradient: boolean): { stops: [number, string][]; fills: unknown[] } {
  const stops: [number, string][] = [];
  const fills: unknown[] = [];
  const noop = () => {};
  const target: Record<string | symbol, unknown> = {
    canvas: { width: 600, height: 200 },
    measureText: (text: string) => ({ width: text.length * 7 }),
    createLinearGradient: () => ({
      addColorStop: (at: number, color: string) => { stops.push([at, color]); },
    }),
    fillRect: () => { fills.push(target.fillStyle); },
  };
  const ctx = new Proxy(target, {
    get: (t, key) => key in t ? t[key] : noop,
    set: (t, key, value) => { t[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const rule: CfRule = {
    type: 'dataBar', color: '#638EC6', gradient, priority: 1,
    min: { kind: 'num', value: '0' }, max: { kind: 'num', value: '10' },
  };
  const ws = {
    name: 'Sheet1',
    rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex: 0, value: { type: 'number', number: 5 } }] }],
    colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
    conditionalFormats: [{ sqref: [{ top: 1, left: 1, bottom: 1, right: 1 }], rules: [rule] }],
  } as unknown as Worksheet;
  const styles = {
    fonts: [{ name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null }],
    fills: [{ patternType: 'solid', fgColor: '#FFC7CE', bgColor: null }], borders: [], dxfs: [], numFmts: [],
    cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0, alignH: null }],
  } as unknown as Styles;
  renderViewport(ctx, ws, styles, { row: 1, col: 1, rows: 1, cols: 1 });
  return { stops, fills };
}

describe('data bar fill', () => {
  it('runs from the bar colour to that colour at 15 % over white, opaque at both ends', () => {
    // 0.15 * (99, 142, 198) + 0.85 * 255
    expect(paintBar(true).stops.map(([at, color]) => [at, color.toUpperCase()]))
      .toEqual([[0, 'RGBA(99,142,198,1)'], [1, '#E8EEF6']]);
  });

  it('is the flat bar colour without a gradient', () => {
    const { stops, fills } = paintBar(false);
    expect(stops).toEqual([]);
    expect(fills).toContain('rgba(99,142,198,1)');
  });
});
