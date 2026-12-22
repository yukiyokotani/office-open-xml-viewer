// The automatic legend band is reserved as `rows * rowHeight + padding` and
// painted by fitting rows back into that band. With fractional Canvas metrics
// the division can come out one ULP short (8 pt at 4/3 px/pt:
// (18.666… - 4) / 14.666… = 0.9999999999999999), which once floored to zero
// rows: the band stayed reserved and the legend disappeared.

import { describe, it, expect } from 'vitest';
import type { ChartModel, ChartRect, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';
import { renderSimpleThreeDChart } from './three-d-renderer.js';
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
  rects: Array<{ x: number; y: number; w: number; h: number; fill: string }>;
} {
  const texts: string[] = [];
  const textYs = new Map<string, number>();
  const rects: Array<{ x: number; y: number; w: number; h: number; fill: string }> = [];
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
          return (x: number, y: number, w: number, h: number) => {
            rects.push({ x, y, w, h, fill: String(state.fillStyle) });
          };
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
    // 1.03 pt at 2.5 px/pt: 2.575 px text, 6.575 px rows, two rows reserved
    // in 17.15 px. The text layout floored this to one row; the second row
    // is the roundoff case this change restores. Its 17.5 px filled keys are
    // painted smaller to fit the rows (#2632); the row count is unaffected.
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
  // Paint only: layout is main's; a filled key taller than its painted row is
  // drawn as a smaller square so stacked keys never overlap or leave the band.
  type Box = { x: number; y: number; w: number; h: number; fill: string };
  const KEY = FILLED_LEGEND_KEY_PT * PT_TO_PX;
  /** Legend keys: squares no larger than the 7 pt key. Bars are never square here. */
  const keysOf = (rects: Box[]): Box[] =>
    rects.filter(rect => Math.abs(rect.w - rect.h) < 1e-9 && rect.w <= KEY + 1e-9 && rect.w > 0);
  const overlaps = (keys: Box[]): boolean =>
    keys.some((a, i) => keys.some((b, j) => j > i
      && a.x < b.x + b.w - 1e-6 && b.x < a.x + a.w - 1e-6
      && a.y < b.y + b.h - 1e-6 && b.y < a.y + a.h - 1e-6));
  const names = ['Alpha', 'Bravo', 'Charlie'];
  const equalWidths = { Alpha: 100, Bravo: 100, Charlie: 100 };

  for (const hpt of [100, 200, 300]) {
    it(`${hpt / 100} pt bottom legend: stacked keys do not overlap and stay in the band`, () => {
      const rec = textRecorder(equalWidths);
      const rect = { x: 0, y: 0, w: 150, h: 300 };
      renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: hpt }, names), rect, PT_TO_PX);
      const keys = keysOf(rec.rects);
      expect(keys).toHaveLength(3);
      expect(overlaps(keys)).toBe(false);
      for (const key of keys) expect(key.y + key.h).toBeLessThanOrEqual(rect.h + 1e-9);
    });

    it(`${hpt / 100} pt right legend: stacked keys do not overlap`, () => {
      const rec = textRecorder();
      renderChart(rec.ctx, barModel({ legendPos: 'r', legendFontSizeHpt: hpt }, names),
        { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
      const keys = keysOf(rec.rects);
      expect(keys).toHaveLength(3);
      expect(overlaps(keys)).toBe(false);
    });
  }

  it('3 pt keys in a manual box and in capped bands do not overlap', () => {
    const manual = textRecorder();
    renderChart(manual.ctx, barModel({
      legendPos: 'r', legendFontSizeHpt: 300,
      legendManualLayout: { xMode: 'edge', yMode: 'edge', x: 0.7, y: 0.1, w: 0.25 },
    }, names), { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
    expect(keysOf(manual.rects)).toHaveLength(3);
    expect(overlaps(keysOf(manual.rects))).toBe(false);
    for (const h of [60, 68, 80, 93.33333333333333, 100, 120]) {
      const rec = textRecorder({ Alpha: 120, Bravo: 120, Charlie: 120 });
      renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, names),
        { x: 0, y: 0, w: 150, h }, PT_TO_PX);
      const keys = keysOf(rec.rects);
      expect(overlaps(keys)).toBe(false);
      for (const key of keys) expect(key.y + key.h).toBeLessThanOrEqual(h + 1e-9);
    }
  });

  it('a 1 pt single-row key that fits its band exactly keeps its full size (r3)', () => {
    // 1 pt at 4/3: rows of 5.33 px, a band of 9.333333333333332 px and a
    // 9.33 px key. The band room comes out a few ulps short in absolute
    // coordinates; the key must still be main's.
    for (const y of [0, 0.1, 17.3, 123.45]) {
      const rec = textRecorder();
      renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 100 }, ['Alpha']),
        { x: 0, y, w: 300, h: 200 }, PT_TO_PX);
      const keys = keysOf(rec.rects);
      expect(keys).toHaveLength(1);
      expect(keys[0].w).toBe(KEY);
    }
  });

  it('a shrunk outline-only key keeps a drawable outline (r3)', () => {
    // 3 pt right legend, no fill and a 6 pt (8 px) outline: the shrunk key
    // caps the outline so its inset stroke path keeps a positive size.
    const strokes: Array<{ w: number; h: number }> = [];
    const rec = textRecorder();
    const ctx = new Proxy(rec.ctx as unknown as Record<string, unknown>, {
      get(target, prop: string) {
        if (prop === 'strokeRect') {
          return (_x: number, _y: number, w: number, h: number) => { strokes.push({ w, h }); };
        }
        return target[prop];
      },
      set(target, prop: string, value) { target[prop] = value; return true; },
    }) as unknown as CanvasRenderingContext2D;
    const model = barModel({ legendPos: 'r', legendFontSizeHpt: 300 }, names);
    model.series = model.series.map(s => ({ ...s, color: '00000000', lineColor: '000000', lineWidthEmu: 76200 }));
    renderChart(ctx, model, { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
    const keyStrokes = strokes.filter(stroke => stroke.w <= KEY && stroke.h <= KEY);
    expect(keyStrokes).toHaveLength(3);
    for (const stroke of keyStrokes) {
      expect(stroke.w).toBeGreaterThan(0);
      expect(stroke.h).toBeGreaterThan(0);
    }
  });

  it('a shrunk outline-only key keeps its outline past the 0.5 pt minimum (r4)', () => {
    // 6 px/pt: a 44 x 80 px manual side box holds the 42 px key slot but no
    // text, so each entry is 4 px tall and its key is painted 3 px square.
    // The cap applies to the resolved stroke (after the 0.5 pt = 3 px
    // minimum), so the inset path stays 1.5 px rather than 0.
    const strokes: Array<{ w: number; h: number }> = [];
    const rec = textRecorder();
    const ctx = new Proxy(rec.ctx as unknown as Record<string, unknown>, {
      get(target, prop: string) {
        if (prop === 'strokeRect') {
          return (_x: number, _y: number, w: number, h: number) => { strokes.push({ w, h }); };
        }
        return target[prop];
      },
      set(target, prop: string, value) { target[prop] = value; return true; },
    }) as unknown as CanvasRenderingContext2D;
    const model = barModel({
      legendPos: 'r',
      legendFontSizeHpt: 100,
      legendManualLayout: {
        xMode: 'edge', yMode: 'edge', wMode: 'factor', hMode: 'factor',
        x: 0.8, y: 0.1, w: 44 / RECT.w, h: 80 / RECT.h,
      },
    }, ['Alpha', 'Bravo']);
    model.series = model.series.map(s => ({ ...s, color: '00000000', lineColor: '000000', lineWidthEmu: 76200 }));
    renderChart(ctx, model, RECT, 6);
    const keyStrokes = strokes.filter(stroke => stroke.w <= 42 && stroke.h <= 42);
    expect(keyStrokes).toHaveLength(2);
    for (const stroke of keyStrokes) {
      expect(stroke.w).toBeGreaterThan(0);
      expect(stroke.h).toBeGreaterThan(0);
    }
  });

  it('keeps main\'s full-size keys and text rows whenever the keys fit', () => {
    // 4 pt and larger: the 7 pt key fits the text pitch, so nothing changes.
    for (const hpt of [400, 800, 1200]) {
      const rec = textRecorder(equalWidths);
      renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: hpt }, names),
        { x: 0, y: 0, w: 150, h: 300 }, PT_TO_PX);
      const keys = keysOf(rec.rects);
      expect(keys).toHaveLength(3);
      for (const key of keys) expect(key.w).toBeCloseTo(KEY, 9);
    }
  });

  it('a single 3 pt row keeps its full-size key inside the band (review r1)', () => {
    const rec = textRecorder();
    renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha']),
      { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
    const keys = keysOf(rec.rects);
    expect(keys).toHaveLength(1);
    expect(keys[0].w).toBeCloseTo(KEY, 9);
    expect(keys[0].y + keys[0].h).toBeLessThanOrEqual(200 + 1e-9);
  });
});

describe('filled legend keys keep main\'s layout (#2632 review cases)', () => {
  // Paint only: the reservation, row count, band and row positions are main's.
  // The expected text baselines are main's output, less the bottom margin in
  // charts taller than 75 pt.
  type Box = { x: number; y: number; w: number; h: number; fill: string };
  const KEY = FILLED_LEGEND_KEY_PT * PT_TO_PX;
  const keysOf = (rects: Box[]): Box[] =>
    rects.filter(rect => Math.abs(rect.w - rect.h) < 1e-9 && rect.w <= KEY + 1e-9 && rect.w > 0);
  const ys = (rec: ReturnType<typeof textRecorder>, labels: string[]) =>
    labels.map(label => rec.textYs.get(label) ?? null);

  it('a 150 x 92 chart with a 14 pt title and 3 pt legend keeps its plot (r2)', () => {
    const rec = textRecorder({ 'Long series label': 120, Short: 45 });
    renderChart(rec.ctx, barModel({
      title: 'Title', titleFontSizeHpt: 1400, legendPos: 'b', legendFontSizeHpt: 300,
    }, ['Long series label', 'Short']), { x: 0, y: 0, w: 150, h: 92 }, PT_TO_PX);
    expect(rec.texts).toEqual(expect.arrayContaining(['A', 'B', 'C']));
    expect(ys(rec, ['Long series label', 'Short'])).toEqual([78, 86]);
  });

  it('a manual legend without h keeps main\'s box, rows and keys (r2)', () => {
    const rec = textRecorder();
    renderChart(rec.ctx, barModel({
      legendPos: 'r', legendFontSizeHpt: 300,
      legendManualLayout: { xMode: 'edge', yMode: 'edge', x: 0.7, y: 0.1, w: 0.25 },
    }, ['Alpha', 'Bravo', 'Charlie']), { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
    // The box takes the height of the plot, whose top margin is 11 pt.
    const rows = ys(rec, ['Alpha', 'Bravo', 'Charlie']);
    [90.291667, 98.291667, 106.291667].forEach((y, index) => expect(rows[index]).toBeCloseTo(y, 5));
    expect(keysOf(rec.rects)).toHaveLength(3);
  });

  it('a capped legend keeps main\'s line-key rows beside a filled key (r2)', () => {
    const rec = textRecorder({ Alpha: 120, Bravo: 120, Charlie: 120, Delta: 120 });
    const model = barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha', 'Bravo', 'Charlie', 'Delta']);
    model.series = model.series.map((s, i) => (i === 0 ? s : { ...s, seriesType: 'line' }));
    renderChart(rec.ctx, model, { x: 0, y: 0, w: 150, h: 80 }, PT_TO_PX);
    expect(ys(rec, ['Alpha', 'Bravo', 'Charlie', 'Delta'])).toEqual([62, 70, null, null]);
  });

  it('keeps main\'s rows at and around the 30% cap (r1)', () => {
    const expected: Array<[number, Array<number | null>]> = [
      [60, [48, null, null]],
      [68, [53.6, 61.6, null]],
      [80, [62, 70, null]],
      [93.33333333333333, [71.33333333333333, 79.33333333333333, null]],
      [100, [78, 86, 94]],
      [120, [90, 98, 106]], // the 8 px the rows leave of the cap
    ];
    for (const [h, rows] of expected) {
      const rec = textRecorder({ Alpha: 120, Bravo: 120, Charlie: 120 });
      renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha', 'Bravo', 'Charlie']),
        { x: 0, y: 0, w: 150, h }, PT_TO_PX);
      expect(ys(rec, ['Alpha', 'Bravo', 'Charlie'])).toEqual(rows);
    }
  });

  it('a single-row legend whose key fits takes nothing more from the plot (r1)', () => {
    const rec = textRecorder();
    renderChart(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha']),
      { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
    // Both move by the 10.8 px bottom margin (9.6 pt less half the padding).
    const [alpha, a] = ys(rec, ['Alpha', 'A']);
    expect(alpha).toBe(183.2);
    expect(a).toBeCloseTo(155.45, 6);
  });

  it('keeps marker-only keys of a narrow side legend at full size (r1)', () => {
    // 8 pt at 4/3: the marker key is 17.07 px wide; a 19 px column holds it
    // but no text, so each entry is 4 px tall. Marker keys keep their size.
    const radii = (boxW: number, boxH: number): number[] => {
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
    const narrow = radii(19, 30);
    const wide = radii(120, 0.5 * RECT.h);
    expect(narrow.length).toBeGreaterThan(0);
    expect(narrow[narrow.length - 1]).toBeCloseTo(wide[wide.length - 1], 9);
  });
});

describe('distance from a legend to the chart edge', () => {
  /** `alignedExtra` is added to widths measured with a set `textAlign`. */
  const recordText = (chart: ChartModel, rect: ChartRect, alignedExtra = 0) => {
    const drawn = new Map<string, { x: number; y: number }>();
    const state: Record<string, unknown> = { font: '10px sans-serif', globalAlpha: 1 };
    const ctx = new Proxy(state, {
      get(_t, prop: string) {
        if (prop === 'measureText') {
          return (t: string) => ({ width: String(t).length * 6 + (state.textAlign ? alignedExtra : 0) });
        }
        if (prop === 'fillText') return (t: string, x: number, y: number) => { drawn.set(String(t), { x, y }); };
        if (prop === 'getLineDash') return () => [];
        if (prop === 'createLinearGradient' || prop === 'createRadialGradient') {
          return () => ({ addColorStop() {} });
        }
        return prop in state ? state[prop] : () => undefined;
      },
      set(_t, prop: string, value) { state[prop] = value; return true; },
    }) as unknown as CanvasRenderingContext2D;
    renderChart(ctx, chart, rect, PT_TO_PX, 0, { render: renderSimpleThreeDChart });
    return drawn;
  };
  const EDGE = 9.6 * PT_TO_PX;

  it.each([300, 800, 1000])('keeps 9.6 pt below a bottom legend with %i/100 pt text', (hpt) => {
    const row = chartTextFontSizePx(hpt, PT_TO_PX)! + LEGEND_ROW_EXTRA_PX;
    const at = (over: Partial<ChartModel>) => recordText(
      barModel({ legendPos: 'b', legendFontSizeHpt: hpt, ...over }, ['Alpha']), RECT,
    );
    expect(at({}).get('Alpha')!.y).toBeCloseTo(RECT.h - EDGE - row / 2, 9);
    // The plot, and so its category labels, end above the margin too.
    const reserve = row + LEGEND_VERTICAL_PADDING + EDGE - LEGEND_VERTICAL_PADDING / 2;
    expect(at({ showLegend: false }).get('A')!.y - at({}).get('A')!.y).toBeCloseTo(reserve, 0);
  });

  it('keeps the same distance in a 3-D chart', () => {
    const row = Math.max(chartTextFontSizePx(1000, PT_TO_PX)! * 1.45, 12);
    const drawn = recordText(barModel({
      threeD: { rotationX: 15, rotationY: 20, perspective: 30 }, legendFontSizeHpt: 1000,
    }, ['Alpha']), RECT);
    expect(drawn.get('Alpha')!.y).toBeCloseTo(RECT.h - EDGE - row / 2, 9);
  });

  it('gives the rows of a capped legend precedence over the margin', () => {
    const metrics = { itemWidths: [400, 400, 400], rowHeight: 20, itemGap: 12, horizontalPadding: 8, verticalPadding: 4 };
    const reserve = (h: number, side: 'b' | 't' = 'b') => chartLegendReserve(
      barModel({ legendPos: side }, ONE_ROW), 640, h, { ...metrics, bottomMargin: 10 },
    )!;
    expect(reserve(400)).toMatchObject({ reserveH: 74, rowCount: 3, boxH: 64 });
    expect(reserve(220)).toMatchObject({ reserveH: 66, rowCount: 3, boxH: 64 });
    expect(reserve(200)).toMatchObject({ reserveH: 60, rowCount: 2 });
    expect(reserve(200).boxH).toBeUndefined();
    expect(reserve(400, 't').reserveH).toBe(64);
  });

  // Chart edge to entries 9.6 pt, entries to plot 16 pt (right); 10.8 pt and
  // the plot's own band after entries + 14.6 pt (left).
  const PT = PT_TO_PX;
  const contentW = (name: string) => FILLED_LEGEND_KEY_PT * PT + 4 + name.length * 6;
  // Two categories, a quarter of the plot from each side, bound a column plot.
  const plotOf = (chart: ChartModel, rect: ChartRect) => {
    const drawn = recordText({ ...chart, categories: ['A', 'B'] }, rect);
    const [a, b] = [drawn.get('A')!.x, drawn.get('B')!.x];
    return { drawn, left: a - (b - a) / 2, right: b + (b - a) / 2 };
  };

  it.each(['r', 'tr'] as const)('gives a %s legend the space Office does', (legendPos) => {
    for (const name of ['Al', 'A longer entry']) {
      const { drawn, right } = plotOf(barModel({ legendPos }, [name]), RECT);
      expect(drawn.get(name)!.x + name.length * 6).toBeCloseTo(RECT.w - EDGE, 9);
      expect(right).toBeCloseTo(RECT.w - contentW(name) - 25.6 * PT, 6);
    }
  });

  it('gives a left legend the same space', () => {
    const name = 'Alpha';
    const none = plotOf(barModel({ showLegend: false }, [name]), RECT);
    const { drawn, left } = plotOf(barModel({ legendPos: 'l' }, [name]), RECT);
    expect(drawn.get(name)!.x).toBeCloseTo(10.8 * PT + contentW(name) - name.length * 6, 9);
    expect(left - none.left).toBeCloseTo(contentW(name) + 14.6 * PT, 6);
  });

  // A third of 480 px less 3 pt leaves 142.7 px, 23 characters, for the text.
  it('wraps longer entries and makes the legend as wide as the longest line', () => {
    const rect = { x: 0, y: 0, w: 480, h: 360 };
    const { drawn, right } = plotOf(barModel({ legendPos: 'r' }, [
      'Revenue from services in northern Europe',
      'Internationalisation-and-localisation-costs',
      '漢'.repeat(24) + '、字',
    ]), rect);
    const lines = [...drawn.keys()].filter(text => text.length > 3);
    expect(lines).toEqual([
      'Revenue from services', 'in northern Europe',
      'Internationalisation-', 'and-localisation-costs',
      '漢'.repeat(23),
    ]);
    expect(drawn.has('漢、字')).toBe(true); // no line starts with a comma
    const widest = '漢'.repeat(23);
    expect(drawn.get(widest)!.x + widest.length * 6).toBeCloseTo(rect.w - EDGE, 9);
    expect(right).toBeCloseTo(rect.w - contentW(widest) - 25.6 * PT, 6);
  });

  it('keeps every row as high as the one with the most lines, centred on the chart', () => {
    const names = ['Alpha', 'Revenue from services in northern Europe', 'Omega'];
    const drawn = recordText(barModel({ legendPos: 'r', legendFontSizeHpt: 1000 }, names), { x: 0, y: 0, w: 480, h: 360 });
    const line = 10 * PT;
    const row = 2 * line + 5.9 * PT;
    const top = 180 - 1.5 * row + 5.9 * PT / 2 + line / 2;
    expect(drawn.get('Alpha')!.y).toBeCloseTo(top, 9);
    expect(drawn.get('Revenue from services')!.y).toBeCloseTo(top + row, 9);
    expect(drawn.get('in northern Europe')!.y).toBeCloseTo(top + row + line, 9);
    expect(drawn.get('Omega')!.y).toBeCloseTo(top + 2 * row, 9);
  });

  // Without font boxes a title line is one font size high, and 9.6 pt follow it.
  it.each([[null, 0], [1400, 23.6], [2400, 33.6]] as const)(
    'centres a right legend below a title of %s and starts a top-right one there', (size, titlePt) => {
      const at = (legendPos: 'r' | 'tr', n: number) => recordText(barModel({
        legendPos, legendFontSizeHpt: 1000, title: size ? 'Title' : null, titleFontSizeHpt: size,
      }, Array.from({ length: n }, (_, i) => `n${i}`)), { x: 0, y: 0, w: 480, h: 360 });
      const row = 15.9 * PT;
      const title = titlePt * PT;
      expect(at('r', 3).get('n0')!.y).toBeCloseTo(title + (360 - title) / 2 - row, 9);
      expect(at('tr', 3).get('n0')!.y).toBeCloseTo(title + 5.8 * PT + row / 2, 9);
      expect(at('tr', 40).get('n0')!.y).toBeCloseTo(at('r', 40).get('n0')!.y, 9);
    });

  it('leaves out whole entries from the end, and lines only of a single entry', () => {
    const words = (n: number, word: string) => Array.from({ length: n }, (_, i) => `${word}${i}`.padEnd(20, '-')).join(' ');
    const shown = (names: string[], h: number) => {
      const recorder = textRecorder();
      renderChart(recorder.ctx, barModel({ legendPos: 'r', legendFontSizeHpt: 1000 }, names), { x: 0, y: 0, w: 480, h }, PT);
      return recorder.texts.filter(text => text.endsWith('--')).map(text => text.replace(/-+$/, ''));
    };
    const names = [words(3, 'a'), words(3, 'b'), words(3, 'c')];
    const room = 3 * (3 * 10 * PT + 5.9 * PT) + 2 * 9 * PT;
    expect(shown(names, room + 0.1)).toHaveLength(9);
    expect(shown(names, room - 0.1)).toEqual(['a0', 'a1', 'a2', 'b0', 'b1', 'b2']);
  });

  it('ends the last visible line of an entry higher than the chart with an ellipsis', () => {
    // 200 px less twice 9 pt hold 13 lines of 10 pt; the entry has 30 lines.
    const recorder = textRecorder();
    const name = ['line0 is long', ...Array.from({ length: 29 }, (_, i) => `line${i + 1}`)].join('\n');
    renderChart(recorder.ctx, barModel({ legendPos: 'r', legendFontSizeHpt: 1000 }, [name, 'b']), { x: 0, y: 0, w: 480, h: 200 }, PT);
    const lines = recorder.texts.filter(text => text.startsWith('line'));
    expect(lines).toEqual([...name.split('\n').slice(0, 12), 'line12…']);
    const middle = (recorder.textYs.get('line0 is long')! + recorder.textYs.get('line12…')!) / 2;
    expect(middle).toBeCloseTo(100, 9);
    expect(recorder.texts).not.toContain('b');
  });

  // Office shows 5 of 8 entries with 3 lines in a 216 pt chart. Chromium rounds
  // font boxes to whole pixels: 11.25 pt at 4/3 and 11.33 pt at 1.5, not 11.17.
  it.each([1, 4 / 3, 1.5])('shows the same entries at %f px per pt', (scale) => {
    const recorder = textRecorder();
    const ctx = new Proxy(recorder.ctx, {
      get: (target, prop) => prop !== 'measureText' ? Reflect.get(target, prop) : (text: string) => {
        const size = Number.parseFloat(/([\d.]+)px/.exec(target.font)![1]);
        return {
          width: text.length, fontBoundingBoxAscent: Math.round(0.905 * size),
          fontBoundingBoxDescent: Math.round(0.212 * size),
        };
      },
      set: (target, prop, value) => Reflect.set(target, prop, value),
    });
    const names = Array.from({ length: 8 }, (_, i) => `n${i}\nx\ny`);
    renderChart(ctx, barModel({ legendPos: 'r', legendFontSizeHpt: 1000 }, names),
      { x: 0, y: 0, w: 360 * scale, h: 216 * scale }, scale);
    expect(recorder.texts.filter(text => /^n\d$/.test(text))).toEqual(['n0', 'n1', 'n2', 'n3', 'n4']);
  });

  it('puts the key at the height of the first line', () => {
    const recorder = textRecorder();
    renderChart(recorder.ctx, barModel({ legendPos: 'r', legendFontSizeHpt: 1000 }, ['one\ntwo\nthree']), RECT, PT);
    const side = FILLED_LEGEND_KEY_PT * PT;
    const key = recorder.rects.find(rect => rect.w === side && rect.h === side)!;
    expect(key.y + side / 2).toBeCloseTo(recorder.textYs.get('one')!, 9);
  });

  it('moves the wrapped legend by a manual layout without a size', () => {
    const names = ['Alpha', 'Revenue from services in northern Europe'];
    const rect = { x: 0, y: 0, w: 480, h: 360 };
    const at = (legendManualLayout: ChartModel['legendManualLayout']) =>
      recordText(barModel({ legendPos: 'r', legendManualLayout }, names), rect);
    const automatic = at(null);
    const moved = at({ xMode: 'factor', yMode: 'factor', x: -0.1, y: 0.05 });
    for (const line of ['Alpha', 'Revenue from services', 'in northern Europe']) {
      expect(moved.get(line)!.x).toBeCloseTo(automatic.get(line)!.x - 48, 9);
      expect(moved.get(line)!.y).toBeCloseTo(automatic.get(line)!.y + 18, 9);
    }
  });

  it.each(['r', 'tr', 'l'] as const)('gives the names beside mixed keys one %s column', (legendPos) => {
    const names = ['North', 'Trend'];
    const model = barModel({ legendPos, legendFontSizeHpt: 1000 }, names);
    model.series[1].seriesType = 'line';
    const { drawn, right } = plotOf(model, RECT);
    const [north, trend] = names.map(name => drawn.get(name)!);
    expect(north.x).toBe(trend.x);
    const content = 16 * PT + 4 + 5 * 6; // the line key is the widest
    if (legendPos === 'l') expect(north.x).toBeCloseTo(10.8 * PT + content - 30, 9);
    else {
      expect(north.x + 30).toBeCloseTo(RECT.w - EDGE, 9);
      expect(right).toBeCloseTo(RECT.w - content - 25.6 * PT, 6);
    }
  });

  it.each([
    ['a line without paint and a marker', { seriesType: 'line', lineHidden: true, showMarker: true, markerSymbol: 'circle' }],
    ['a line without paint or marker', { seriesType: 'line', lineHidden: true, showMarker: false }],
    ['stock without a line', { seriesType: 'stock', lineHidden: true }],
  ] as Array<[string, Partial<ChartSeries>]>)('keeps the small key beside %s', (_what, over) => {
    const model = barModel({ legendPos: 'r', legendFontSizeHpt: 1000 }, ['North', 'Trend']);
    Object.assign(model.series[1], over);
    const { drawn, right } = plotOf(model, RECT);
    expect(drawn.get('North')!.x).toBe(drawn.get('Trend')!.x);
    expect(right).toBeCloseTo(RECT.w - contentW('North') - 25.6 * PT, 6);
  });

  it('keeps the longest word whole when its width changes with textAlign', () => {
    const names = ['North', 'Mediterranean'];
    const drawn = recordText(barModel({ legendPos: 'r' }, names), RECT, 0.0002);
    for (const name of names) expect(drawn.has(name)).toBe(true);
  });

  it('gives a stock chart the plot margin beside its legend', () => {
    const { right } = plotOf(barModel({ chartType: 'stock', legendPos: 'r' }, ['High', 'Low', 'Close']), RECT);
    const { right: bare } = plotOf(barModel({ chartType: 'stock', showLegend: false }, ['High', 'Low', 'Close']), RECT);
    const leg = chartLegendReserve(barModel({ legendPos: 'r' }, []), RECT.w, RECT.h, {
      itemWidths: [16 * PT + 4 + 5 * 6], rowHeight: 0, itemGap: 0,
      horizontalPadding: 0, verticalPadding: 0, officeSidePtToPx: PT,
    })!;
    expect(bare).toBeCloseTo(RECT.w * 0.95, 6);
    expect(right).toBeCloseTo(RECT.w - leg.reserveW - 11 * PT, 6);
  });

  it('gives a side legend at most 40 % of a very narrow chart', () => {
    const reserve = (w: number) => chartLegendReserve(barModel({ legendPos: 'r' }, []), w, 100, {
      itemWidths: [100], rowHeight: 0, itemGap: 0,
      horizontalPadding: 0, verticalPadding: 0, officeSidePtToPx: 1,
    })!;
    expect(reserve(180).sideContentW).toBeCloseTo(180 / 3 - 3, 9);
    expect(reserve(100).sideContentW).toBeCloseTo(40 - 14.6, 9);
    expect(reserve(100).reserveW).toBeCloseTo(40, 9);
    expect(reserve(30)).toMatchObject({ sideContentW: 0, reserveW: 12 });
  });

  it('keeps the plot of a legend that overlays it', () => {
    const at = (over: Partial<ChartModel>) => plotOf(barModel({ legendPos: 'r', ...over }, ['Alpha']), RECT);
    expect(at({ legendOverlay: true }).right).toBeCloseTo(at({ showLegend: false }).right, 9);
  });
});
