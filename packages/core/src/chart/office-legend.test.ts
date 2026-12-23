// Expected values are positions read from Windows Office PDFs, in pt, of charts
// with 10 pt Arial legends unless noted.

import { describe, expect, it } from 'vitest';
import { layoutOfficeLegend, layoutSizedLegend, OFFICE_LEGEND_SLOT_EM } from './office-legend.js';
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
  });
});

describe('legends of low charts', () => {
  it('shows a row whose last line starts in the upper half', () => {
    // Chart height, title, lines of each entry in one column, rows shown.
    for (const [h, titleH, lines, rows] of [
      [90, 0, [1, 1, 1, 1], 3], [108, 0, [1, 1, 1, 1], 3], [120, 0, [1, 1, 1, 1], 4],
      [90, 0, [2, 2, 1, 1], 2], [108, 0, [2, 2, 1, 1], 2], [120, 0, [2, 2, 1, 1], 3],
      [144, 0, [2, 2, 1, 1], 3], [180, 0, [2, 2, 1, 1], 4],
      [100, 25.1, [2, 2], 1], [120, 25.1, [2, 2], 2],
    ] as Array<[number, number, number[], number]>) {
      const legend = layout(lines.map(() => 150), {
        w: 200, h, titleH,
        breakLines: index => ({ lines: Array(lines[index]).fill('x'), width: 150 }),
      });
      expect(tops(legend), `${h} pt, title ${titleH} pt`).toHaveLength(rows);
    }
  });

  it('keeps its height at the cost of the plot', () => {
    // Four entries in one column: 73 pt in charts of 90 to 180 pt.
    for (const h of [90, 108, 120, 180]) near(layout(times(4, 200), { w: 300, h }).reserveH, 72.8);
    // One of two entries of two lines leaves no space for the other.
    near(layout(times(2, 200), { w: 200, h: 100, titleH: 25.1 }).reserveH, 34.1);
  });

  it('shows large text in rows of one entry', () => {
    // Alpha, Beta and Gamma in 36 and 48 pt text.
    const large = (size: number) => layout([2.557, 2.056, 3.556].map(em => em * size), {
      lineHeights: times(3, 1.117 * size), slotW: 1.117 * size * OFFICE_LEGEND_SLOT_EM,
    });
    expect(tops(large(36))).toHaveLength(3);
    expect(Math.abs(large(36).reserveH - 142)).toBeLessThan(1);
    expect(tops(large(48))).toHaveLength(2);
  });

  it('stays below the title and shows a line wherever one fits', () => {
    for (const side of ['t', 'b'] as const) {
      for (const h of [10, 20, 40, 60, 80]) {
        const legend = layout(times(30, ITEM), { side, h, w: 120, titleH: 5 });
        expect(legend.reserveH).toBeLessThanOrEqual(h - 5);
        expect(legend.cells.length > 0).toBe(h > 20);
        for (const cell of legend.cells) expect(cell.y - cell.lineH / 2).toBeGreaterThanOrEqual(5);
      }
    }
  });

  it('has no cells without entries', () => {
    for (const side of ['t', 'b', 'l', 'r'] as const) {
      expect(layout([], { side }).cells).toEqual([]);
    }
  });
});

describe('a legend with an authored size', () => {
  // "Entry one", "two", "six", "ten" in Excel and PowerPoint, lines of 11.5 pt.
  const FOUR = [42.8, 41.7, 38.3, 39.9];
  const sized = (w: number, h: number, widths = FOUR, over: Partial<OfficeLegendInput> = {}) =>
    layoutSizedLegend({
      side: 'r', topRight: false, w: 320, h: 270, titleH: 0, ptToPx: 1,
      slotW: 11.5 * OFFICE_LEGEND_SLOT_EM, filledKeys: true, lineHeights: widths.map(() => 11.5),
      breakLines: (index, maxTextW) => widths[index] <= maxTextW
        ? { lines: ['x'], width: widths[index] }
        : { lines: Array(Math.ceil(widths[index] / maxTextW)).fill('x'), width: maxTextW },
      ...over,
    }, { w, h });
  /** Text positions: 10.7 pt behind the slot, the middle of the first line. */
  const places = (cells: ReturnType<typeof sized>) => cells.map(cell => [cell.x + 10.7, cell.y]);
  const same = (cells: ReturnType<typeof sized>, expected: number[][]) => {
    expect(cells).toHaveLength(expected.length);
    places(cells).forEach(([x, y], index) => {
      near(x, expected[index][0]);
      near(y, expected[index][1]);
    });
  };

  it('shares one row with equal gaps when the box is wide enough, however low', () => {
    same(sized(206, 59.9), [[11.1, 29.7], [64.6, 29.7], [117, 29.7], [166.1, 29.7]]);
    same(sized(224.4, 5.7), [[14.8, 5.3], [72, 5.3], [128.1, 5.3], [180.8, 5.3]]);
  });

  it('otherwise has as few equal columns as the fewest rows take', () => {
    same(sized(199.9, 59.9), [[32.6, 14.7], [132.7, 14.7], [32.6, 44.8], [132.7, 44.8]]);
    const names = [...FOUR, 40.5, 41.1, 42.2];
    for (const [count, w, perRow] of [[5, 223, 3], [5, 169.9, 3], [7, 223, 3]]) {
      const cells = sized(w, 49.9, names.slice(0, count));
      expect(cells).toHaveLength(count);
      expect(cells.filter(cell => cell.y === cells[0].y)).toHaveLength(perRow);
    }
  });

  it('squeezes the rows and leaves them out only when they get lower than the text', () => {
    for (const [h, rows, pitch] of [
      [68.9, 4, 17.25], [45.9, 4, 11.5], [41.4, 4, 10.35], [36.8, 3, 12.3],
      [27.6, 2, 13.8], [18.4, 1, 0],
    ]) {
      const cells = sized(58.4, h);
      expect(cells, `${h} pt`).toHaveLength(rows);
      near(cells[0].x + 10.7, rows > 1 ? 11.8 : 13.3);
      if (rows > 1) near(cells[1].y - cells[0].y, pitch);
    }
    same(sized(199.9, 14), [[42.4, 6.7], [127.1, 6.7]]);
  });

  it('wraps at the width of the box and starts all rows at one height', () => {
    const cells = sized(79.9, 89.9, [102, 102, 32.2], {
      breakLines: index => index < 2 ? { lines: ['North west', 'region sales'], width: 53.9 }
        : { lines: ['Central'], width: 32.2 },
    });
    same(cells, [[17, 8.8], [17, 38.8], [17, 68.9]]);
  });

  it('loses no entry in a box of the size that Office gives its own legend', () => {
    for (const count of [1, 2, 3, 4, 7]) {
      const widths = Array.from({ length: count }, (_, index) => FOUR[index % 4]);
      for (const side of ['b', 'r'] as const) {
        const auto = layout(widths, { side, w: 720, h: 400, lineHeights: widths.map(() => 11.5), slotW: 10.35 });
        expect(sized(auto.box.w, auto.box.h, widths, { side })).toHaveLength(count);
      }
    }
  });
});
