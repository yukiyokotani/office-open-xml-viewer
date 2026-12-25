import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { CfRule, Styles, Worksheet } from './types.js';

/** Texts and fills painted for a one-cell sheet holding 5 under `rule`. */
function painted(rule: CfRule, alignH: string | null = null) {
  const texts: string[] = [];
  let fills = 0;
  let arcs = 0;
  const moves: number[] = [];
  const colors: string[] = [];
  const turns: number[] = [];
  const noop = () => {};
  const target: Record<string | symbol, unknown> = {
    canvas: { width: 300, height: 100 },
    measureText: (text: string) => ({ width: text.length * 7 }),
    createLinearGradient: () => ({ addColorStop: noop }),
    fillText: (text: string) => { texts.push(text); },
    moveTo: (x: number) => { moves.push(x); },
    fill: () => { fills += 1; colors.push(String(target.fillStyle)); },
    rotate: (angle: number) => { turns.push(Math.round(angle / Math.PI * 180)); },
    arc: () => { arcs += 1; },
  };
  const ctx = new Proxy(target, {
    get: (t, key) => key in t ? t[key] : noop,
    set: (t, key, value) => { t[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderViewport(ctx, {
    name: 'Sheet1',
    rows: [{ index: 1, height: null, cells: [{ row: 1, col: 1, styleIndex: 0, value: { type: 'number', number: 5 } }] }],
    colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, images: [], charts: [],
    conditionalFormats: [{ sqref: [{ top: 1, left: 1, bottom: 1, right: 1 }], rules: [rule] }],
  } as unknown as Worksheet, {
    fonts: [{ name: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false, color: null }],
    fills: [], borders: [{}], numFmts: [], dxfs: [],
    cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0, alignH }],
  } as unknown as Styles, { row: 1, col: 1, rows: 1, cols: 1 });
  return { value: texts.includes('5'), fills, moves, arcs, colors, turns };
}

const num = (value: number) => ({ kind: 'num', value: String(value) });
const icons = (hideValue: boolean) => ({
  type: 'iconSet', iconSet: '3Arrows', reverse: false, priority: 1, hideValue, cfvos: [num(0), num(1), num(2)],
}) as unknown as CfRule;
const bar = (hideValue: boolean) => ({
  type: 'dataBar', color: '#638EC6', min: num(0), max: num(10), priority: 1, gradient: true, hideValue,
}) as unknown as CfRule;

// ECMA-376 §18.3.1.28 and §18.3.1.49 showValue: only the bar or the icon.
describe('conditional formats that hide the value', () => {
  it('paints the icon alone', () => {
    expect(painted(icons(false)).value).toBe(true);
    const alone = painted(icons(true));
    expect(alone.value).toBe(false);
    expect(alone.fills).toBeGreaterThan(0);
  });

  it('paints the bar alone', () => {
    expect(painted(bar(false)).value).toBe(true);
    expect(painted(bar(true)).value).toBe(false);
  });
});

/** The icon of a value 5 at position `index` of `count` in `iconSet`. */
const iconAt = (iconSet: string, index: number, count: number) => painted({
  type: 'iconSet', iconSet, reverse: false, priority: 1, hideValue: true,
  cfvos: Array.from({ length: count }, (_, i) => num(i <= index ? 0 : 9)),
} as unknown as CfRule);

// ECMA-376 §18.18.42 ST_IconSetType names the shape and the order of each set.
describe('icon set shapes', () => {
  it('turns one arrow from down to up', () => {
    expect([0, 1, 2, 3, 4].map(i => iconAt('5Arrows', i, 5).turns[0])).toEqual([180, 135, 90, 45, 0]);
    expect([0, 1, 2, 3].map(i => iconAt('4ArrowsGray', i, 4).turns[0])).toEqual([180, 135, 45, 0]);
    expect([0, 1, 2].map(i => iconAt('3Arrows', i, 3).turns[0])).toEqual([180, 90, 0]);
  });

  it('paints the gray arrows in one colour', () => {
    expect(new Set([0, 1, 2].map(i => iconAt('3ArrowsGray', i, 3).colors[0])).size).toBe(1);
    expect(new Set([0, 1, 2].map(i => iconAt('3Arrows', i, 3).colors[0])).size).toBe(3);
  });

  it('shows signs and flags as polygons and lights as discs', () => {
    expect([0, 1, 2].map(i => iconAt('3Signs', i, 3).arcs)).toEqual([0, 0, 1]);
    expect([0, 1, 2].map(i => iconAt('3Flags', i, 3).arcs)).toEqual([0, 0, 0]);
    expect([0, 1, 2].map(i => iconAt('3TrafficLights1', i, 3).arcs)).toEqual([1, 1, 1]);
    // Neither the bare symbols nor the bars of a rating are discs.
    expect([0, 1, 2].map(i => iconAt('3Symbols2', i, 3).arcs)).toEqual([0, 0, 0]);
    expect([0, 1, 2, 3].map(i => iconAt('4Rating', i, 4).arcs)).toEqual([0, 0, 0, 0]);
  });
});
