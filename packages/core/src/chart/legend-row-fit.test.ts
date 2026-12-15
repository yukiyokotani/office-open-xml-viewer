// The automatic legend band is reserved as `rows * rowHeight + padding` and
// painted by fitting rows back into that band. With fractional Canvas metrics
// the division can come out one ULP short (8 pt at 4/3 px/pt:
// (18.666… - 4) / 14.666… = 0.9999999999999999), which once floored to zero
// rows: the band stayed reserved and the legend disappeared.

import { describe, it, expect } from 'vitest';
import type { ChartModel, ChartRect, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';
import { chartLegendReserve, chartTextFontSizePx, legendRowsFitting } from './layout.js';
import { FILLED_LEGEND_KEY_PT, LEGEND_ROW_EXTRA_PX, LEGEND_VERTICAL_PADDING } from './shared/legend.js';

const PT_TO_PX = 4 / 3;

function barModel(over: Partial<ChartModel>, names: string[]): ChartModel {
  const categories = ['A', 'B', 'C'];
  const series: ChartSeries[] = names.map((name, index) => ({
    name,
    color: ['4f81bd', 'c0504d', '9bbb59', '8064a2', '4bacc6', 'f79646'][index % 6],
    values: [10 + index, 20, 15],
    categories,
  }));
  return {
    chartType: 'clusteredBar',
    title: null,
    categories,
    series,
    showDataLabels: false,
    valMin: null,
    valMax: null,
    catAxisTitle: null,
    valAxisTitle: null,
    catAxisHidden: false,
    valAxisHidden: false,
    catAxisLineHidden: false,
    valAxisLineHidden: false,
    plotAreaBg: null,
    chartBg: null,
    showLegend: true,
    legendPos: 'b',
    catAxisCrossBetween: 'between',
    valAxisMajorTickMark: 'out',
    catAxisMajorTickMark: 'out',
    titleFontSizeHpt: null,
    titleFontColor: null,
    titleFontFace: null,
    catAxisFontSizeHpt: null,
    valAxisFontSizeHpt: null,
    dataLabelFontSizeHpt: null,
    subtotalIndices: [],
    ...over,
  };
}

/** A no-op Canvas that records every `fillText` string. `measureText` is
 *  6 px per code unit unless `widths` names the string. */
function textRecorder(widths: Record<string, number> = {}): {
  ctx: CanvasRenderingContext2D;
  texts: string[];
  textYs: Map<string, number>;
  rects: Array<{ x: number; y: number; w: number; h: number }>;
} {
  const texts: string[] = [];
  const textYs = new Map<string, number>();
  const rects: Array<{ x: number; y: number; w: number; h: number }> = [];
  const state: Record<string, unknown> = {
    font: '10px sans-serif',
    fillStyle: '#000',
    strokeStyle: '#000',
    lineWidth: 1,
    textAlign: 'start',
    textBaseline: 'alphabetic',
    globalAlpha: 1,
  };
  const handler: ProxyHandler<Record<string, unknown>> = {
    get(_t, prop: string) {
      if (prop in state && typeof state[prop] !== 'function') return state[prop];
      switch (prop) {
        case 'measureText':
          return (t: string) => ({ width: widths[String(t)] ?? String(t).length * 6 });
        case 'fillText':
          return (t: string, _x: number, y: number) => {
            texts.push(String(t));
            textYs.set(String(t), y);
          };
        case 'fillRect':
          return (x: number, y: number, w: number, h: number) => { rects.push({ x, y, w, h }); };
        case 'createLinearGradient':
        case 'createRadialGradient':
          return () => ({ addColorStop() {} });
        default:
          return () => undefined;
      }
    },
    set(_t, prop: string, value) { state[prop] = value; return true; },
  };
  return { ctx: new Proxy(state, handler) as unknown as CanvasRenderingContext2D, texts, textYs, rects };
}

const RECT: ChartRect = { x: 0, y: 0, w: 640, h: 360 };
// Six 20-character names pack into two rows at every size below; one name
// is one row.
const ONE_ROW = ['Series name number 1'];
const TWO_ROWS = Array.from({ length: 6 }, (_, index) => `Series name number ${index + 1}`);

describe('legend row fit at fractional px/pt (top/bottom bands)', () => {
  for (const hpt of [800, 650, 1900]) {
    for (const legendPos of ['t', 'b'] as const) {
      for (const names of [ONE_ROW, TWO_ROWS]) {
        const rows = names.length === 1 ? 1 : 2;
        it(`${hpt / 100} pt, ${legendPos}, ${rows} row(s): reserve and paint agree`, () => {
          const fontPx = chartTextFontSizePx(hpt, PT_TO_PX)!;
          const rowHeight = fontPx + LEGEND_ROW_EXTRA_PX;
          // The automatic reserve counts its own rows rather than
          // re-flooring the band height.
          const leg = chartLegendReserve(barModel({ legendPos }, names), 640, 360, {
            itemWidths: names.map(() => 200), // three per 632 px row
            rowHeight,
            itemGap: 12,
            horizontalPadding: 8,
            verticalPadding: LEGEND_VERTICAL_PADDING,
          });
          expect(leg?.rowCount).toBe(rows);

          const rec = textRecorder();
          renderChart(
            rec.ctx,
            barModel({ legendPos, legendFontSizeHpt: hpt }, names),
            RECT,
            PT_TO_PX,
          );
          for (const name of names) expect(rec.texts, name).toContain(name);
        });
      }
    }
  }

  it('reproduces the failing ratios that re-flooring the reserved band loses', () => {
    // The pre-fix paint test: re-flooring the reserved height drops a row,
    // which is why an automatic band reuses its reserved row count.
    const naiveRows = (hpt: number, rows: number): number => {
      const rowHeight = chartTextFontSizePx(hpt, PT_TO_PX)! + LEGEND_ROW_EXTRA_PX;
      const reserveH = rows * rowHeight + LEGEND_VERTICAL_PADDING;
      return Math.floor((reserveH - LEGEND_VERTICAL_PADDING) / rowHeight);
    };
    expect(naiveRows(800, 1)).toBe(0);
    expect(naiveRows(800, 2)).toBe(1);
    expect(naiveRows(650, 1)).toBe(0);
    expect(naiveRows(1900, 1)).toBe(0);
  });

  it('counts only the rows the 30% cap leaves room for', () => {
    const fontPx = chartTextFontSizePx(800, PT_TO_PX)!;
    const rowHeight = fontPx + LEGEND_ROW_EXTRA_PX;
    const h = 100; // cap 30 px < two rows (33.33 px)
    const leg = chartLegendReserve(
      barModel({ legendPos: 'b' }, TWO_ROWS),
      640,
      h,
      {
        itemWidths: Array(6).fill(200),
        rowHeight,
        itemGap: 12,
        horizontalPadding: 8,
        verticalPadding: LEGEND_VERTICAL_PADDING,
      },
    );
    expect(leg).toMatchObject({ side: 'b', reserveH: h * 0.3, rowCount: 1 });

    const rec = textRecorder();
    renderChart(
      rec.ctx,
      barModel({ legendPos: 'b', legendFontSizeHpt: 800 }, TWO_ROWS),
      { x: 0, y: 0, w: 640, h },
      PT_TO_PX,
    );
    const drawn = TWO_ROWS.filter(name => rec.texts.includes(name));
    // First packed row only (four 141 px items fit the 632 px band).
    expect(drawn).toEqual(TWO_ROWS.slice(0, 4));
  });

  it('keeps out a row the capped band is genuinely short of', () => {
    // 1 pt at 2 px/pt with line keys (as tall as the text): rows are
    // 2 + 4 = 6 px, five rows plus padding need 34 px, and the 30% cap of
    // 113.3167 px leaves 33.995 px. That band is 0.005 px short, not one ULP
    // short: four rows, as before this change.
    const h = 113.3167;
    // 60 px labels: a 3.2 px key + 4 + 60 = 67.2 px item fits the 132 px
    // band alone, two do not, so each label is its own row.
    const names = Array.from({ length: 5 }, (_, index) => `Legend #${index + 1}0`);
    expect(names.every(name => name.length * 6 === 60)).toBe(true);
    const rec = textRecorder();
    renderChart(
      rec.ctx,
      barModel({ chartType: 'line', legendPos: 'b', legendFontSizeHpt: 100 }, names),
      { x: 0, y: 0, w: 140, h },
      2,
    );
    expect(names.filter(name => rec.texts.includes(name))).toEqual(names.slice(0, 4));
    for (const name of names.slice(0, 4)) expect(rec.textYs.get(name)!).toBeLessThan(h);
    expect(rec.rects.every(rect => rect.y + rect.h <= h + 1e-9)).toBe(true);
  });

  it('admits the roundoff row under tall filled keys', () => {
    // 1.03 pt at 2.5 px/pt: 2.575 px text, 6.575 px rows. The text layout
    // floored two reserved rows to one; the second row is the roundoff case
    // this change restores. The 17.5 px filled keys now pitch the rows
    // (#2632), which the 'filled legend keys' cases below check.
    const rec = textRecorder({ Alpha: 65, Bravo: 65 });
    renderChart(
      rec.ctx,
      barModel({ legendPos: 'b', legendFontSizeHpt: 103 }, ['Alpha', 'Bravo']),
      { x: 0, y: 0, w: 150, h: 200 },
      2.5,
    );
    expect(rec.texts).toContain('Alpha');
    expect(rec.texts).toContain('Bravo');
  });

  // Earlier review cases: the text pitch and padding stay as they were, so
  // each keeps the row count it had before this change.
  const SMALL_TEXT_NAMES = ['Alpha', 'Bravo', 'Charlie'];
  const SMALL_TEXT_WIDTHS = { Alpha: 65, Bravo: 65, Charlie: 65 };
  const drawnOf = (names: string[], texts: string[]): string[] =>
    names.filter(name => texts.includes(name));
  const manualBottom = (h: number, boxH: number) => ({
    xMode: 'edge' as const, yMode: 'edge' as const, wMode: 'factor' as const, hMode: 'factor' as const,
    x: 0.05, y: 0.5, w: 0.9, h: boxH / h,
  });

  it('6 pt: two rows in a 28.5 px capped band', () => {
    const rec = textRecorder(SMALL_TEXT_WIDTHS);
    renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 600 }, SMALL_TEXT_NAMES),
      { x: 0, y: 0, w: 150, h: 95 }, PT_TO_PX);
    expect(drawnOf(SMALL_TEXT_NAMES, rec.texts)).toEqual(['Alpha', 'Bravo']);
  });

  it('6 pt: one row in a 16.5 px manual box', () => {
    const rec = textRecorder(SMALL_TEXT_WIDTHS);
    renderChart(rec.ctx, barModel({
      legendPos: 'b', legendFontSizeHpt: 600, legendManualLayout: manualBottom(95, 16.5),
    }, SMALL_TEXT_NAMES), { x: 0, y: 0, w: 150, h: 95 }, PT_TO_PX);
    expect(drawnOf(SMALL_TEXT_NAMES, rec.texts)).toEqual(['Alpha']);
  });

  it('3 pt: one row in a 12.6 px capped band', () => {
    const rec = textRecorder();
    renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha']),
      { x: 0, y: 0, w: 150, h: 42 }, PT_TO_PX);
    expect(rec.texts).toContain('Alpha');
  });

  it('3 pt: one row in a 13 px manual box', () => {
    const rec = textRecorder();
    renderChart(rec.ctx, barModel({
      legendPos: 'b', legendFontSizeHpt: 300, legendManualLayout: manualBottom(95, 13),
    }, ['Alpha']), { x: 0, y: 0, w: 150, h: 95 }, PT_TO_PX);
    expect(rec.texts).toContain('Alpha');
  });

  it('3 pt: both rows of a 20 px band', () => {
    // 120 px and 45 px labels: 9.33 + 4 + 120 and 9.33 + 4 + 45 px items do
    // not share the 142 px band, so two 8 px rows need 20 px.
    const rec = textRecorder({ Alpha: 120, Bravo: 45 });
    renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha', 'Bravo']),
      { x: 0, y: 0, w: 150, h: 68 }, PT_TO_PX);
    expect(drawnOf(['Alpha', 'Bravo'], rec.texts)).toEqual(['Alpha', 'Bravo']);
  });

  it('counts reserved rows for automatic bands, the strict floor otherwise', () => {
    // Through the renderer's row metrics (text + LEGEND_ROW_EXTRA_PX rows,
    // LEGEND_VERTICAL_PADDING): an automatic band sized for n rows always
    // shows n, and a capped band or manual box counts exactly as before.
    const failures: string[] = [];
    for (const scale of [4 / 3, 1, 2, 2.5]) {
      for (let hpt = 100; hpt <= 2400; hpt += 25) {
        const rowHeight = chartTextFontSizePx(hpt, scale)! + LEGEND_ROW_EXTRA_PX;
        const strict = (band: number): number =>
          Math.max(0, Math.floor((band - LEGEND_VERTICAL_PADDING) / rowHeight));
        for (let n = 1; n <= 10; n++) {
          for (const h of [2000, (n * rowHeight + LEGEND_VERTICAL_PADDING) / 0.3 - 0.5, 60]) {
            const leg = chartLegendReserve(
              barModel({ legendPos: 'b' }, Array.from({ length: n }, (_, i) => `S${i}`)),
              640,
              h,
              {
                itemWidths: Array(n).fill(400),
                rowHeight,
                itemGap: 12,
                horizontalPadding: 8,
                verticalPadding: LEGEND_VERTICAL_PADDING,
              },
            )!;
            const capped = leg.reserveH < n * rowHeight + LEGEND_VERTICAL_PADDING;
            const expected = capped ? Math.min(n, strict(leg.reserveH)) : n;
            if (leg.rowCount !== expected) {
              failures.push(`${scale} ${hpt} n=${n} h=${h}: ${leg.rowCount} != ${expected}`);
            }
          }
        }
        for (let band = 0; band <= 120; band += 0.1) {
          if (legendRowsFitting(band, rowHeight, LEGEND_VERTICAL_PADDING) !== strict(band)) {
            failures.push(`${scale} ${hpt} manual band ${band}`);
          }
        }
      }
    }
    expect(failures.slice(0, 5)).toEqual([]);
  });

  it('keeps the strict fit in a manual box just short of two rows', () => {
    // 12 pt at 1 px/pt: 16 px rows, two need 36 px. A manual box of
    // 36 - 2^-27 px is short of the second row, so one row shows.
    const names = ['Series name number 1', 'Series name number 2', 'Series name number 3',
      'Series name number 4', 'Series name number 5', 'Series name number 6'];
    const boxH = 36 - 2 ** -27;
    const rec = textRecorder();
    renderChart(rec.ctx, barModel({
      legendPos: 'b',
      legendFontSizeHpt: 1200,
      legendManualLayout: {
        xMode: 'edge', yMode: 'edge', wMode: 'factor', hMode: 'factor',
        x: 0.05, y: 0.5, w: 0.9, h: boxH / RECT.h,
      },
    }, names), RECT, 1);
    // Row one holds four 136 px items in the 576 px box; row two does not show.
    expect(names.filter(name => rec.texts.includes(name))).toEqual(names.slice(0, 4));
  });

  it('reports the uncapped row count', () => {
    const leg = chartLegendReserve(
      barModel({ legendPos: 't' }, TWO_ROWS),
      640,
      360,
      {
        itemWidths: Array(6).fill(200),
        rowHeight: 16,
        itemGap: 12,
        horizontalPadding: 8,
        verticalPadding: 4,
      },
    );
    expect(leg).toEqual({ side: 't', reserveW: 0, reserveH: 2 * 16 + 4, rowCount: 2 });
  });
});

describe('side legend text fit at fractional px/pt', () => {
  it('keeps the strict text slot in a manual column', () => {
    // A manual column whose text slot is 59.9921875 px: "North West"
    // measures 60 px, so it wraps, as before.
    const slot = 59.9921875;
    const boxW = 7 + 4 + slot; // filled key at 1 px/pt + gap + slot
    const rec = textRecorder();
    renderChart(rec.ctx, barModel({
      legendPos: 'r',
      legendManualLayout: {
        xMode: 'edge', yMode: 'edge', wMode: 'factor', hMode: 'factor',
        x: 0.8, y: 0.1, w: boxW / RECT.w, h: 0.5,
      },
    }, ['North West', 'East']), RECT, 1);
    expect(rec.texts).toContain('North');
    expect(rec.texts).toContain('West');
    expect(rec.texts).not.toContain('North West');
  });

  it('keeps the keys of a manual side legend too narrow for any text', () => {
    // A 1/48-wide box (13.33 px) holds the 9.33 px filled key but no text
    // after the 4 px gap. The text slot is negative, and a manual column
    // uses main's exact width, so nothing may turn it positive: that would wrap each label into
    // more lines than the 20 px box holds and drop both keys.
    const box = { x: 0.8, y: 0.1, w: 1 / 48, h: 20 / RECT.h };
    const rec = textRecorder();
    renderChart(
      rec.ctx,
      barModel({
        legendPos: 'r',
        legendFontSizeHpt: 800,
        legendManualLayout: {
          xMode: 'edge', yMode: 'edge', wMode: 'factor', hMode: 'factor', ...box,
        },
      }, ['Revenue', 'Costs']),
      RECT,
      PT_TO_PX,
    );
    const left = RECT.w * box.x;
    const top = RECT.h * box.y;
    const keys = rec.rects.filter(rect =>
      rect.x >= left - 1e-9 && rect.x + rect.w <= left + RECT.w * box.w + 1e-9
      && rect.y >= top - 1e-9 && rect.y + rect.h <= top + 20 + 1e-9);
    expect(keys).toHaveLength(2);
  });

  it('keeps the widest label whole when key + gap + text loses one ULP', () => {
    // 7 pt filled key at 4/3 = 9.333… px. The column is reserved as
    // key + 4 + text + 8 and painted as (that - 8) - key - 4, which gives
    // 107.99627685546874 for this text width: one ULP short of the label.
    const label = 'Widest';
    const textWidth = 107.99627685546875;
    const key = 7 * PT_TO_PX;
    expect(((key + 4 + textWidth) + 8 - 8) - key - 4).toBeLessThan(textWidth);

    const rec = textRecorder({ [label]: textWidth });
    renderChart(
      rec.ctx,
      barModel({ legendPos: 'r' }, [label, 'B']),
      RECT,
      PT_TO_PX,
    );
    expect(rec.texts).toContain(label);
  });
});

describe('filled legend keys under small legend text (#2632)', () => {
  const drawnOf = (names: string[], texts: string[]): string[] =>
    names.filter(name => texts.includes(name));
  const KEY = FILLED_LEGEND_KEY_PT * PT_TO_PX;
  const keysOf = (rects: Array<{ x: number; y: number; w: number; h: number }>) =>
    rects.filter(rect => Math.abs(rect.w - KEY) < 1e-6);
  const overlaps = (keys: Array<{ x: number; y: number; w: number; h: number }>): boolean =>
    keys.some((a, i) => keys.some((b, j) => j > i
      && a.x < b.x + b.w - 1e-6 && b.x < a.x + a.w - 1e-6
      && a.y < b.y + b.h - 1e-6 && b.y < a.y + a.h - 1e-6));

  for (const hpt of [100, 200, 300]) {
    it(`${hpt / 100} pt bottom legend: stacked keys do not overlap and stay in the band`, () => {
      // Equal labels, one per row, so every key sits at the same x.
      const names = ['Alpha', 'Bravo', 'Charlie'];
      const rec = textRecorder({ Alpha: 100, Bravo: 100, Charlie: 100 });
      const rect = { x: 0, y: 0, w: 150, h: 300 };
      renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: hpt }, names), rect, PT_TO_PX);
      expect(drawnOf(names, rec.texts)).toEqual(names);
      const keys = keysOf(rec.rects);
      expect(keys).toHaveLength(3);
      expect(overlaps(keys)).toBe(false);
      for (const key of keys) expect(key.y + key.h).toBeLessThanOrEqual(rect.h + 1e-9);
      // The automatic band grows to hold the keys at full 7 pt size.
      for (const key of keys) expect(key.h).toBeCloseTo(KEY, 6);
    });

    it(`${hpt / 100} pt right legend: stacked keys do not overlap`, () => {
      const names = ['Alpha', 'Bravo', 'Charlie'];
      const rec = textRecorder();
      renderChart(rec.ctx, barModel({ legendPos: 'r', legendFontSizeHpt: hpt }, names),
        { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
      expect(drawnOf(names, rec.texts)).toEqual(names);
      const keys = keysOf(rec.rects);
      expect(keys).toHaveLength(3);
      expect(overlaps(keys)).toBe(false);
    });
  }

  it('3 pt: a band short of key-pitched rows keeps every row and shrinks the keys', () => {
    // Same two rows as '3 pt: both rows of a 20 px band', but with equal
    // labels so both keys share one x: they must not overlap either.
    const rec = textRecorder({ Alpha: 120, Bravo: 120 });
    renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha', 'Bravo']),
      { x: 0, y: 0, w: 150, h: 68 }, PT_TO_PX);
    expect(drawnOf(['Alpha', 'Bravo'], rec.texts)).toEqual(['Alpha', 'Bravo']);
    const keys = keysOf(rec.rects);
    expect(keys).toHaveLength(2);
    expect(overlaps(keys)).toBe(false);
    for (const key of keys) expect(key.y + key.h).toBeLessThanOrEqual(68 + 1e-9);
  });
});

describe('legend key geometry review cases (#2632 round 1)', () => {
  const PAD = LEGEND_VERTICAL_PADDING;
  const reserveOf = (n: number, h: number, rowHeight: number, keyHeight?: number) =>
    chartLegendReserve(
      barModel({ legendPos: 'b' }, Array.from({ length: n }, (_, i) => `S${i}`)),
      640, h,
      { itemWidths: Array(n).fill(400), rowHeight, keyHeight, itemGap: 12, horizontalPadding: 8, verticalPadding: PAD },
    )!;

  it('counts rows from the text reservation and keeps it when the keys fit', () => {
    // Main's reserve is the one without `keyHeight`. With the 7 pt filled key
    // the row count must be identical at every cap (no floor quotient such
    // as 2.9999999999999996 may drop a row), the band never smaller, and a
    // band whose keys already fit (every row count at 4 pt and larger, one
    // row whenever key <= text pitch + padding) exactly main's.
    const failures: string[] = [];
    for (const scale of [4 / 3, 1, 2, 2.5]) {
      const key = FILLED_LEGEND_KEY_PT * scale;
      for (let hpt = 50; hpt <= 1200; hpt += 5) {
        const rowHeight = chartTextFontSizePx(hpt, scale)! + LEGEND_ROW_EXTRA_PX;
        for (let n = 1; n <= 8; n++) {
          const textH = n * rowHeight + PAD;
          const hs = [2000, 60, textH / 0.3, textH / 0.3 + 1e-9, textH / 0.3 - 1e-9,
            (n * Math.max(rowHeight, key) + PAD) / 0.3 - 0.5];
          for (const h of hs) {
            const main = reserveOf(n, h, rowHeight);
            const next = reserveOf(n, h, rowHeight, key);
            const fits = n > 1 ? key <= rowHeight : key <= rowHeight + PAD;
            if (next.rowCount !== main.rowCount) failures.push(`${scale} ${hpt} n=${n} h=${h}: rows ${next.rowCount} != ${main.rowCount}`);
            if (next.reserveH < main.reserveH) failures.push(`${scale} ${hpt} n=${n} h=${h}: band shrank`);
            if (fits && next.reserveH !== main.reserveH) failures.push(`${scale} ${hpt} n=${n} h=${h}: band ${next.reserveH} != ${main.reserveH}`);
          }
        }
      }
    }
    expect(failures.slice(0, 5)).toEqual([]);
  });

  it('keeps marker-only keys of a side legend too narrow for text at full size', () => {
    // 8 pt at 4/3: the marker key is 10.67 * 1.6 = 17.07 px wide; a 19 px
    // column holds it but no text, so each entry has no text line and is
    // 4 px tall. Five entries fit a 30 px column that way, not pitched to
    // the 10.67 px key; marker keys keep main's size regardless.
    const radii = (boxW: number, boxH = 0.5 * RECT.h): number[] => {
      const arcs: number[] = [];
      const state: Record<string, unknown> = {
        font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
        textAlign: 'start', textBaseline: 'alphabetic', globalAlpha: 1,
      };
      const ctx = new Proxy(state, {
        get(_t, prop: string) {
          if (prop in state && typeof state[prop] !== 'function') return state[prop];
          if (prop === 'measureText') return (t: string) => ({ width: String(t).length * 6 });
          if (prop === 'arc') return (_x: number, _y: number, r: number) => { arcs.push(r); };
          if (prop === 'getLineDash') return () => [];
          if (prop === 'createLinearGradient' || prop === 'createRadialGradient') return () => ({ addColorStop() {} });
          return () => undefined;
        },
        set(_t, prop: string, value) { state[prop] = value; return true; },
      }) as unknown as CanvasRenderingContext2D;
      renderChart(ctx, barModel({
        chartType: 'scatter',
        scatterStyle: 'marker',
        legendPos: 'r',
        legendFontSizeHpt: 800,
        series: ['Revenue', 'Costs', 'Margin', 'Volume', 'Price'].map(name => ({
          name, color: '4f81bd', values: [], categories: [],
          markerSymbol: 'circle', showMarker: true,
        })),
        legendManualLayout: {
          xMode: 'edge', yMode: 'edge', wMode: 'factor', hMode: 'factor',
          x: 0.8, y: 0.1, w: boxW / RECT.w, h: boxH / RECT.h,
        },
      }, []), RECT, PT_TO_PX);
      return arcs;
    };
    const narrow = radii(19, 21.5);
    const wide = radii(120);
    expect(narrow.length).toBeGreaterThan(0);
    expect(narrow[narrow.length - 1]).toBeCloseTo(wide[wide.length - 1], 9);
  });
});
