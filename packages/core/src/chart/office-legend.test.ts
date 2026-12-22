// Expected values are positions read from Windows Office PDFs, in pt, of charts
// with 10 pt Arial legends unless noted.

import { describe, expect, it } from 'vitest';
import { layoutOfficeLegend, OFFICE_LEGEND_SLOT_EM } from './office-legend.js';
import type { OfficeLegendInput } from './office-legend.js';

const LINE = 11.17;
const ALPHA = 25.57;
const ITEM = 33.36;

/** Entries of `widths`; one wider than its room breaks into full lines. */
function layout(widths: number[], over: Partial<OfficeLegendInput>) {
  return layoutOfficeLegend({
    side: 'b', topRight: false, w: 360, h: 216, titleH: 0, ptToPx: 1,
    slotW: LINE * OFFICE_LEGEND_SLOT_EM, filledKeys: true,
    lineHeights: widths.map(() => LINE),
    breakLines: (index, maxTextW) => widths[index] <= maxTextW
      ? { lines: ['x'], width: widths[index] }
      : { lines: Array(Math.ceil(widths[index] / maxTextW)).fill('x'), width: maxTextW },
    ...over,
  });
}
const times = (count: number, width: number) => Array<number>(count).fill(width);
/** Top of the first line of each row. */
const tops = (legend: ReturnType<typeof layout>) =>
  [...new Set(legend.cells.map(cell => cell.y - cell.lineH / 2))];
const near = (actual: number, expected: number) =>
  expect(Math.abs(actual - expected), `${actual} for ${expected}`).toBeLessThan(0.5);

describe('one row of a top or bottom legend', () => {
  it('has 1.2 times the width of its entries, in equal gaps', () => {
    const { cells } = layout(times(4, ALPHA), {});
    near(cells[1].x - cells[0].x, 41.33);
    near((cells[0].x + cells[3].x + 35.62) / 2, 180);
    near(layout(times(12, ALPHA), { w: 720 }).cells[1].x - layout(times(12, ALPHA), { w: 720 }).cells[0].x, 42.21);
  });

  it('narrows its gaps down to nothing before it breaks into rows', () => {
    for (const [w, pitch] of [[190, 41.33], [180, 39.53], [170, 37.73], [160, 35.93]]) {
      const legend = layout(times(4, ALPHA), { w });
      expect(tops(legend)).toHaveLength(1);
      near(legend.cells[1].x - legend.cells[0].x, pitch);
    }
    expect(tops(layout(times(4, ALPHA), { w: 150 }))).toHaveLength(2);
  });

  it('stands 9 pt above the bottom edge and 8.7 pt below the top one', () => {
    const bottom = layout(times(3, ALPHA), {});
    near(216 - tops(bottom)[0] - LINE, 9);
    near(bottom.reserveH, 23.1);
    const top = layout(times(3, ALPHA), { side: 't', titleH: 25.1 });
    near(tops(top)[0], 33.9);
    expect(top.reserveH).toBe(bottom.reserveH);
  });
});

describe('several rows of a top or bottom legend', () => {
  it('has columns of one width, as few rows as possible, then as few columns', () => {
    for (const [w, columns] of [[300, 6], [480, 8], [600, 12], [720, 12]]) {
      const { cells } = layout(times(24, ITEM), { w });
      expect(cells.filter(cell => cell.y === cells[0].y)).toHaveLength(columns);
      expect(cells[columns].x).toBe(cells[0].x);
      near(cells[1].x - cells[0].x, 43.41);
    }
  });

  it('shows the rows that Office shows and keeps the space of one more', () => {
    for (const [h, rows, plotGap] of [
      [108, 3, 72.7], [144, 5, 106.9], [180, 6, 123.9], [252, 8, 158], [288, 9, 175.1],
      [324, 10, 192.2], [360, 11, 209.2],
    ]) {
      const legend = layout(times(80, ITEM), { h });
      expect(tops(legend)).toHaveLength(rows);
      near(h - tops(legend)[rows - 1] - LINE, 24.6);
      near(legend.reserveH, plotGap);
    }
    expect(tops(layout(times(160, ITEM), { h: 432 }))).toHaveLength(13);
    expect(tops(layout(times(80, ITEM), { titleH: 25.1 }))).toHaveLength(6);
  });

  it('gives all rows the height of the highest entry, the last one its own', () => {
    const legend = layout([ALPHA, 280, ALPHA], { w: 240 });
    const [first, second, third] = tops(legend);
    near(second - first, 28.2);
    near(third - second, 28.2);
    near(legend.reserveH, 3 * 28.24 + 4.5 - LINE);
  });

  it('cuts only an entry that is higher than half of the chart', () => {
    const { cells } = layout([5000, ALPHA], { w: 240 });
    expect(cells).toHaveLength(1);
    expect(cells[0]).toMatchObject({ cut: true });
    expect(cells[0].lines).toHaveLength(9);
    expect(layout([1500], { w: 240 }).cells[0].cut).toBe(false);
  });
});

describe('side legends', () => {
  it('ends 10.1 pt from the right edge and reserves its widest entry', () => {
    const legend = layout([ALPHA, 35.6], { side: 'r' });
    near(legend.cells[0].x + 10.05 + 0.35, 314.3);
    near(legend.reserveW + 11, 68.6);
    near(layout([ALPHA], { side: 'l' }).cells[0].x + 10.05, 17.6);
  });

  it('starts a top-right legend at the top, lower when it is high', () => {
    near(tops(layout(times(3, ALPHA), { side: 'r', topRight: true }))[0], 8.7);
    near(tops(layout(times(3, ALPHA), { side: 'r', topRight: true, titleH: 25.1 }))[0], 33.9);
    const high = tops(layout(times(40, ITEM), { side: 'r', topRight: true }));
    expect(high).toHaveLength(11);
    near(high[0], 14.7);
    // Three rows of 20 pt text, all shown.
    near(tops(layout(times(3, 51), {
      side: 'r', topRight: true, lineHeights: times(3, 22.34), slotW: 20.1,
    }))[0], 14.4);
  });

  it('starts the plot below a low top-right legend and beside a high one', () => {
    const low = layout(times(3, ALPHA), { side: 'r', topRight: true });
    near(low.topH! + 11, 62.2);
    expect(low.bottomH).toBe(6);
    const high = layout(times(40, ITEM), { side: 'r', topRight: true, titleH: 25.1 });
    near(high.topH! + 25.1 + 11, 42.1);
    expect(high.bottomH).toBe(0);
    // The last chart height of each legend whose plot starts below it, and the
    // first whose plot starts beside it.
    const below = (count: number, h: number, titleH = 0) =>
      layout(times(count, ALPHA), { side: 'r', topRight: true, h, titleH }).bottomH! > 0;
    expect([below(3, 160), below(3, 150), below(3, 185, 25.1), below(3, 170, 25.1), below(4, 210)])
      .toEqual([true, false, true, false, false]);
    expect(layout(times(3, ALPHA), { side: 'r' })).not.toHaveProperty('topH');
  });

  it('wraps entries at a third of the chart, less beside filled keys', () => {
    const room = (w: number, slotW: number, filledKeys: boolean) => {
      let text = 0;
      layout([1], { side: 'r', w, slotW, filledKeys, breakLines: (_, maxTextW) => {
        text = maxTextW;
        return { lines: ['x'], width: Math.max(0, maxTextW) };
      } });
      return text;
    };
    // The widest line Office keeps whole, and the narrowest it breaks.
    const slotW = LINE * OFFICE_LEGEND_SLOT_EM;
    expect(room(360, slotW, true)).toBeGreaterThan(106.08);
    expect(room(360, slotW, true)).toBeLessThan(108.88);
    expect(room(240, slotW, true)).toBeGreaterThan(66.7);
    expect(room(360, 24, false)).toBeGreaterThan(94.44);
    expect(room(360, 24, false)).toBeLessThan(96.67);
    // Very narrow charts: 40 % of the chart less the margins.
    expect(room(30, 10, true)).toBe(-10);
  });
});

describe('charts smaller than any measured', () => {
  it('leaves 35 pt or 70 % of the height to the title and the plot', () => {
    for (const side of ['t', 'b'] as const) {
      for (const h of [20, 40, 60, 80]) {
        const legend = layout(times(30, ITEM), { side, h, w: 120 });
        expect(legend.reserveH).toBeLessThanOrEqual(Math.max(0.3 * h, h - 35) + 1e-9);
        for (const cell of legend.cells) {
          expect(cell.y - cell.lineH / 2).toBeGreaterThanOrEqual(0);
          expect(cell.y + cell.lineH / 2).toBeLessThanOrEqual(h);
        }
      }
    }
  });

  it('has no cells without entries', () => {
    for (const side of ['t', 'b', 'l', 'r'] as const) {
      expect(layout([], { side }).cells).toEqual([]);
    }
  });
});
