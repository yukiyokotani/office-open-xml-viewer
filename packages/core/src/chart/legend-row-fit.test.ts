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
import { drawLegendForLayout, FILLED_LEGEND_KEY_PT, LEGEND_ROW_EXTRA_PX, measuredLegendReserve } from './shared/legend.js';

const PT_TO_PX = 4 / 3;
const LEGEND_VERTICAL_PADDING = 4;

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

/** Paint only the legend of a ChartEx chart, whose filled keys are 7 pt squares. */
function drawChartEx(ctx: CanvasRenderingContext2D, model: ChartModel, { x, y, w, h }: ChartRect, ptToPx: number): void {
  const chart = { ...model, chartType: 'boxWhisker' } as ChartModel;
  const legend = measuredLegendReserve(ctx, chart, w, h, ptToPx);
  drawLegendForLayout(ctx, chart, legend, x, y, w, h, x, y, w, h, 2, ptToPx);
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

  it('6 pt: one row of two columns in a 16.5 px manual box', () => {
    const rec = textRecorder(SMALL_TEXT_WIDTHS);
    renderChart(rec.ctx, barModel({
      legendPos: 'b', legendFontSizeHpt: 600, legendManualLayout: manualBottom(95, 16.5),
    }, SMALL_TEXT_NAMES), { x: 0, y: 0, w: 150, h: 95 }, PT_TO_PX);
    expect(drawnOf(SMALL_TEXT_NAMES, rec.texts)).toEqual(['Alpha', 'Bravo']);
  });

  it('3 pt: one row in a 13 px manual box', () => {
    const rec = textRecorder();
    renderChart(rec.ctx, barModel({
      legendPos: 'b', legendFontSizeHpt: 300, legendManualLayout: manualBottom(95, 13),
    }, ['Alpha']), { x: 0, y: 0, w: 150, h: 95 }, PT_TO_PX);
    expect(rec.texts).toContain('Alpha');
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

  it('keeps every entry in a manual box a little lower than two rows of text', () => {
    // Office leaves a row out only when it gets clearly lower than its text.
    const names = ['Series name number 1', 'Series name number 2', 'Series name number 3',
      'Series name number 4', 'Series name number 5', 'Series name number 6'];
    const boxH = 24;
    const rec = textRecorder();
    renderChart(rec.ctx, barModel({
      legendPos: 'b',
      legendFontSizeHpt: 1200,
      legendManualLayout: {
        xMode: 'edge', yMode: 'edge', wMode: 'factor', hMode: 'factor',
        x: 0.05, y: 0.5, w: 0.9, h: boxH / RECT.h,
      },
    }, names), RECT, 1);
    expect(names.filter(name => rec.texts.includes(name))).toEqual(names);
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
    const boxW = 6.35 + slot; // key (4.5) and gap of 10 pt text at 1 px/pt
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
    // A 6 px wide box has no room for text beside the 4.8 px filled key. The
    // text slot is negative, and the entries keep their rows and keys.
    const box = { x: 0.8, y: 0.1, w: 6 / RECT.w, h: 20 / RECT.h };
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
      rect.x >= left - 1e-9 && rect.x <= left + RECT.w * box.w && rect.w < 6
      && rect.y >= top - 1e-9 && rect.y + rect.h <= top + 20 + 1e-9);
    expect(keys).toHaveLength(2);
  });

  it('keeps the widest label whole when key + gap + text loses one ULP', () => {
    // 7 pt filled key at 4/3 = 9.333… px. A ChartEx column is reserved as
    // key + 4 + text + 8 and painted as (that - 8) - key - 4, which gives
    // 107.99627685546874 for this text width: one ULP short of the label.
    const label = 'Widest';
    const textWidth = 107.99627685546875;
    const key = 7 * PT_TO_PX;
    expect(((key + 4 + textWidth) + 8 - 8) - key - 4).toBeLessThan(textWidth);

    const rec = textRecorder({ [label]: textWidth });
    drawChartEx(rec.ctx, barModel({ legendPos: 'r' }, [label, 'B']), RECT, PT_TO_PX);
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
      drawChartEx(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: hpt }, names), rect, PT_TO_PX);
      const keys = keysOf(rec.rects);
      expect(keys).toHaveLength(3);
      expect(overlaps(keys)).toBe(false);
      for (const key of keys) expect(key.y + key.h).toBeLessThanOrEqual(rect.h + 1e-9);
    });

    it(`${hpt / 100} pt right legend: stacked keys do not overlap`, () => {
      const rec = textRecorder();
      drawChartEx(rec.ctx, barModel({ legendPos: 'r', legendFontSizeHpt: hpt }, names),
        { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
      const keys = keysOf(rec.rects);
      expect(keys).toHaveLength(3);
      expect(overlaps(keys)).toBe(false);
    });
  }

  it('3 pt keys in a manual box and in capped bands do not overlap', () => {
    const manual = textRecorder();
    drawChartEx(manual.ctx, barModel({
      legendPos: 'r', legendFontSizeHpt: 300,
      legendManualLayout: { xMode: 'edge', yMode: 'edge', x: 0.7, y: 0.1, w: 0.25 },
    }, names), { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
    expect(keysOf(manual.rects)).toHaveLength(3);
    expect(overlaps(keysOf(manual.rects))).toBe(false);
    for (const h of [60, 68, 80, 93.33333333333333, 100, 120]) {
      const rec = textRecorder({ Alpha: 120, Bravo: 120, Charlie: 120 });
      drawChartEx(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, names),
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
      drawChartEx(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 100 }, ['Alpha']),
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
    drawChartEx(ctx, model, { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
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
    drawChartEx(ctx, model, RECT, 6);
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
      drawChartEx(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: hpt }, names),
        { x: 0, y: 0, w: 150, h: 300 }, PT_TO_PX);
      const keys = keysOf(rec.rects);
      expect(keys).toHaveLength(3);
      for (const key of keys) expect(key.w).toBeCloseTo(KEY, 9);
    }
  });

  it('a single 3 pt row keeps its full-size key inside the band (review r1)', () => {
    const rec = textRecorder();
    drawChartEx(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha']),
      { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
    const keys = keysOf(rec.rects);
    expect(keys).toHaveLength(1);
    expect(keys[0].w).toBeCloseTo(KEY, 9);
    expect(keys[0].y + keys[0].h).toBeLessThanOrEqual(200 + 1e-9);
  });
});

describe('filled legend keys keep main\'s layout (#2632 review cases)', () => {
  // Paint only: the reservation, row count, band and row positions are main's.
  type Box = { x: number; y: number; w: number; h: number; fill: string };
  const KEY = FILLED_LEGEND_KEY_PT * PT_TO_PX;
  const keysOf = (rects: Box[]): Box[] =>
    rects.filter(rect => Math.abs(rect.w - rect.h) < 1e-9 && rect.w <= KEY + 1e-9 && rect.w > 0);
  const ys = (rec: ReturnType<typeof textRecorder>, labels: string[]) =>
    labels.map(label => rec.textYs.get(label) ?? null);

  it('a manual legend without h keeps main\'s box, rows and keys (r2)', () => {
    const rec = textRecorder();
    drawChartEx(rec.ctx, barModel({
      legendPos: 'r', legendFontSizeHpt: 300,
      legendManualLayout: { xMode: 'edge', yMode: 'edge', x: 0.7, y: 0.1, w: 0.25 },
    }, ['Alpha', 'Bravo', 'Charlie']), { x: 0, y: 0, w: 300, h: 200 }, PT_TO_PX);
    expect(ys(rec, ['Alpha', 'Bravo', 'Charlie'])).toEqual([110, 118, 126]);
    expect(keysOf(rec.rects)).toHaveLength(3);
  });

  it('a capped legend keeps main\'s line-key rows beside a filled key (r2)', () => {
    const rec = textRecorder({ Alpha: 120, Bravo: 120, Charlie: 120, Delta: 120 });
    const model = barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha', 'Bravo', 'Charlie', 'Delta']);
    model.series = model.series.map((s, i) => (i === 0 ? s : { ...s, seriesType: 'line' }));
    drawChartEx(rec.ctx, model, { x: 0, y: 0, w: 150, h: 80 }, PT_TO_PX);
    expect(ys(rec, ['Alpha', 'Bravo', 'Charlie', 'Delta'])).toEqual([62, 70, null, null]);
  });

  it('keeps main\'s rows at and around the 30% cap (r1)', () => {
    const expected: Array<[number, Array<number | null>]> = [
      [60, [48, null, null]],
      [68, [53.6, 61.6, null]],
      [80, [62, 70, null]],
      [93.33333333333333, [71.33333333333333, 79.33333333333333, null]],
      [100, [78, 86, 94]],
      [120, [98, 106, 114]],
    ];
    for (const [h, rows] of expected) {
      const rec = textRecorder({ Alpha: 120, Bravo: 120, Charlie: 120 });
      drawChartEx(rec.ctx, barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha', 'Bravo', 'Charlie']),
        { x: 0, y: 0, w: 150, h }, PT_TO_PX);
      expect(ys(rec, ['Alpha', 'Bravo', 'Charlie'])).toEqual(rows);
    }
  });

  // Excel's PDFs: 8 pt beside Arial and Noto Sans (xlsx-016, xlsx-020), 10 and 20 pt beside Arial.
  it.each([[800, 4], [1000, 6], [2000, 12]])('cuts a marker beside %i text at %i pt whatever the height of the line', (legendFontSizeHpt, size) => {
    for (const lineHeight of [1.15, 1.36]) {
      const arcs: number[] = [];
      const state: Record<string, unknown> = { font: '10px sans-serif' };
      const calls: Record<string, unknown> = {
        measureText: (text: string) => {
          const px = Number(/([\d.]+)px/.exec(String(state.font))?.[1] ?? 10);
          return { width: text.length * 6, fontBoundingBoxAscent: px * (lineHeight - 0.25), fontBoundingBoxDescent: px * 0.25 };
        },
        arc: (_x: number, _y: number, r: number) => { arcs.push(r); }, getLineDash: () => [],
      };
      const ctx = new Proxy(state, { get: (_, key: string) => calls[key] ?? state[key] ?? (() => {}) });
      renderChart(ctx as unknown as CanvasRenderingContext2D, barModel({
        chartType: 'line', legendPos: 'b', showLegend: true, legendFontSizeHpt,
        series: [{ name: 'Revenue', color: '4f81bd', values: [], categories: ['A'], markerSymbol: 'circle', markerSize: 30, showMarker: true }],
      }, []), RECT, PT_TO_PX);
      expect(arcs.map(r => r * 2 / PT_TO_PX)).toEqual([expect.closeTo(size, 5)]);
    }
  });

  it('keeps marker-only keys of a narrow side legend at full size (r1)', () => {
    // 8 pt at 4/3: a 26 px column holds the 25.6 px line key but no text, so
    // each entry is 4 px tall. Marker keys keep their size.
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
    const narrow = radii(26, 30);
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

  it.each([300, 800, 1000])('reserves the row of a bottom legend with %i/100 pt text and 6 pt', (hpt) => {
    // The rows have the ascent and descent of the font, without font boxes 1 em.
    const row = chartTextFontSizePx(hpt, PT_TO_PX)! + 5.9 * PT_TO_PX;
    const at = (over: Partial<ChartModel>) => recordText(
      barModel({ legendPos: 'b', legendFontSizeHpt: hpt, ...over }, ['Alpha']), RECT,
    );
    expect(at({}).get('Alpha')!.y).toBeCloseTo(RECT.h - 6 * PT_TO_PX - row / 2, 9);
    // The plot, and so its category labels, end above the legend too.
    const reserve = row + 6 * PT_TO_PX;
    expect(at({ showLegend: false }).get('A')!.y - at({}).get('A')!.y).toBeCloseTo(reserve, 0);
  });

  it('places the bottom legend of a 3-D chart as that of a 2-D one', () => {
    const at = (over: Partial<ChartModel>) => recordText(
      barModel({ legendPos: 'b', legendFontSizeHpt: 1000, ...over }, ['Alpha']), RECT,
    ).get('Alpha')!;
    const threeD = at({ threeD: { rotationX: 15, rotationY: 20, perspective: 30 } });
    expect(threeD.x).toBeCloseTo(at({}).x, 9);
    expect(threeD.y).toBeCloseTo(at({}).y, 9);
  });

  // See OFFICE_LEGEND_PT; a slot is 0.9 of a 10 pt line wide.
  const PT = PT_TO_PX;
  const contentW = (name: string) => 9 * PT + name.length * 6;
  const TEXT_EDGE = 10.15 * PT;
  // Two categories, a quarter of the plot from each side, bound a column plot.
  const plotOf = (chart: ChartModel, rect: ChartRect) => {
    const drawn = recordText({ ...chart, categories: ['A', 'B'] }, rect);
    const [a, b] = [drawn.get('A')!.x, drawn.get('B')!.x];
    return { drawn, left: a - (b - a) / 2, right: b + (b - a) / 2 };
  };

  it.each(['r', 'tr'] as const)('gives a %s legend the space Office does', (legendPos) => {
    for (const name of ['Al', 'A longer entry']) {
      const { drawn, right } = plotOf(barModel({ legendPos }, [name]), RECT);
      expect(drawn.get(name)!.x + name.length * 6).toBeCloseTo(RECT.w - TEXT_EDGE, 9);
      expect(right).toBeCloseTo(RECT.w - contentW(name) - 23 * PT, 6);
    }
  });

  it('gives a left legend the same space', () => {
    const name = 'Alpha';
    const none = plotOf(barModel({ showLegend: false }, [name]), RECT);
    const { drawn, left } = plotOf(barModel({ legendPos: 'l' }, [name]), RECT);
    expect(drawn.get(name)!.x).toBeCloseTo(16.85 * PT, 9);
    expect(left - none.left).toBeCloseTo(contentW(name) + 12 * PT, 6);
  });

  // A third of 492 px less the 12 px slot and 3.2 pt leaves 24 characters.
  it('wraps longer entries and makes the legend as wide as the longest line', () => {
    const rect = { x: 0, y: 0, w: 492, h: 360 };
    const { drawn, right } = plotOf(barModel({ legendPos: 'r' }, [
      'Revenue from services in northern Europe',
      'Internationalisation-and-localisation-costs',
      '漢'.repeat(24) + '、字',
    ]), rect);
    const lines = [...drawn.keys()].filter(text => text.length > 3);
    expect(lines).toEqual([
      'Revenue from services in', 'northern Europe',
      'Internationalisation-', 'and-localisation-costs',
      '漢'.repeat(23),
    ]);
    expect(drawn.has('漢、字')).toBe(true); // no line starts with a comma
    const widest = 'Revenue from services in';
    expect(drawn.get(widest)!.x + widest.length * 6).toBeCloseTo(rect.w - TEXT_EDGE, 9);
    expect(right).toBeCloseTo(rect.w - contentW(widest) - 23 * PT, 6);
  });

  it('keeps every row as high as the one with the most lines, centred on the chart', () => {
    const names = ['Alpha', 'Revenue from services in northern Europe', 'Omega'];
    const drawn = recordText(barModel({ legendPos: 'r', legendFontSizeHpt: 1000 }, names), { x: 0, y: 0, w: 492, h: 360 });
    const line = 10 * PT;
    const row = 2 * line + 5.9 * PT;
    const top = 180 - 1.5 * row + 5.9 * PT / 2 + line / 2;
    expect(drawn.get('Alpha')!.y).toBeCloseTo(top, 9);
    expect(drawn.get('Revenue from services in')!.y).toBeCloseTo(top + row, 9);
    expect(drawn.get('northern Europe')!.y).toBeCloseTo(top + row + line, 9);
    expect(drawn.get('Omega')!.y).toBeCloseTo(top + 2 * row, 9);
  });

  // Without font boxes a title line is one font size high, and the band has 9 pt more.
  it.each([[null, 0], [1400, 23], [2400, 33]] as const)(
    'centres a right legend below a title of %s and starts a top-right one there', (size, titlePt) => {
      const at = (legendPos: 'r' | 'tr', n: number) => recordText(barModel({
        legendPos, legendFontSizeHpt: 1000, title: size ? 'Title' : null, titleFontSizeHpt: size,
      }, Array.from({ length: n }, (_, i) => `n${i}`)), { x: 0, y: 0, w: 480, h: 360 });
      const row = 15.9 * PT;
      const title = titlePt * PT;
      expect(at('r', 3).get('n0')!.y).toBeCloseTo(title + (360 - title) / 2 - row, 9);
      expect(at('tr', 3).get('n0')!.y).toBeCloseTo(title + 5.8 * PT + row / 2, 9);
      expect(at('tr', 40).get('n0')!.y).toBeCloseTo(title + 11.8 * PT + row / 2, 9);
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
    const side = 4.5 * PT;
    const key = recorder.rects.find(rect => Math.abs(rect.w - side) < 1e-9 && Math.abs(rect.h - side) < 1e-9)!;
    expect(key.y + side / 2).toBeCloseTo(recorder.textYs.get('one')!, 9);
  });

  it('moves the wrapped legend by a manual layout without a size', () => {
    const names = ['Alpha', 'Revenue from services in northern Europe'];
    const rect = { x: 0, y: 0, w: 500, h: 360 };
    const at = (legendManualLayout: ChartModel['legendManualLayout']) =>
      recordText(barModel({ legendPos: 'r', legendManualLayout }, names), rect);
    const automatic = at(null);
    const moved = at({ xMode: 'factor', yMode: 'factor', x: -0.1, y: 0.05 });
    for (const line of ['Alpha', 'Revenue from services in', 'northern Europe']) {
      expect(moved.get(line)!.x).toBeCloseTo(automatic.get(line)!.x - 50, 9);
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
    const content = 24 * PT + 5 * 6; // the slot of the line key
    if (legendPos === 'l') expect(north.x).toBeCloseTo(31.85 * PT, 9);
    else {
      expect(north.x + 30).toBeCloseTo(RECT.w - TEXT_EDGE, 9);
      expect(right).toBeCloseTo(RECT.w - content - 23 * PT, 6);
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
    expect(right).toBeCloseTo(RECT.w - contentW('North') - 23 * PT, 6);
  });

  it('keeps the longest word whole when its width changes with textAlign', () => {
    const names = ['North', 'Mediterranean'];
    const drawn = recordText(barModel({ legendPos: 'r' }, names), RECT, 0.0002);
    for (const name of names) expect(drawn.has(name)).toBe(true);
  });

  it('gives a stock chart the plot margin beside its legend', () => {
    const { right } = plotOf(barModel({ chartType: 'stock', legendPos: 'r' }, ['High', 'Low', 'Close']), RECT);
    const { right: bare } = plotOf(barModel({ chartType: 'stock', showLegend: false }, ['High', 'Low', 'Close']), RECT);
    expect(bare).toBeCloseTo(RECT.w - 11 * PT, 6);
    expect(right).toBeCloseTo(RECT.w - (24 * PT + 30) - 23 * PT, 6);
  });

  it('keeps title and legend of a low chart, and the plot while it has some height', () => {
    const texts = (h: number) => [...recordText(barModel({
      title: 'Title', titleFontSizeHpt: 1400, legendPos: 'b', legendFontSizeHpt: 300,
    }, ['Long series label', 'Short']), { x: 0, y: 0, w: 150, h }).keys()];
    expect(texts(80)).toEqual(['Title', 'Long series label', 'Short']);
    expect(texts(100)).toEqual(expect.arrayContaining(['Title', 'A', 'B', 'C', 'Long series label', 'Short']));
  });

  it('shares the height left in a low chart between plot and axis labels', () => {
    // 108 pt high, four entries in one column: Office leaves 5.1 pt to the plot.
    const heights = [90, 108, 120, 144].map((h) => {
      const recorder = textRecorder({});
      const lines: number[] = [];
      const ctx = new Proxy(recorder.ctx, {
        get: (target, prop) => prop === 'moveTo'
          ? (_x: number, y: number) => { if (String(target.strokeStyle).toUpperCase() === '#FF00FF') lines.push(y); }
          : Reflect.get(target, prop),
        set: (target, prop, value) => Reflect.set(target, prop, value),
      });
      renderChart(ctx, barModel({
        legendPos: 'b', legendFontSizeHpt: 1000, catAxisFontSizeHpt: 1000, valAxisFontSizeHpt: 1000,
        valAxisMajorGridlines: true, valAxisGridlineColor: 'FF00FF', valMin: 0, valMax: 5,
      }, Array.from({ length: 4 }, (_, i) => `Entry number ${i} of the legend`)), { x: 0, y: 0, w: 300, h }, 1);
      return lines.length ? Math.max(...lines) - Math.min(...lines) : 0;
    });
    expect(heights[0]).toBe(0);
    expect(heights[1]).toBeGreaterThan(4);
    expect(heights[1]).toBeLessThan(9);
    expect(heights[2]).toBeGreaterThan(heights[1]);
    expect(heights[3]).toBeGreaterThan(30);
  });

  // Legends once took the whole height of low charts, which stayed blank.
  it.each([
    'clusteredBar', 'clusteredBarH', 'stackedBar', 'line', 'area', 'scatter', 'bubble', 'stock', 'pie', 'doughnut', 'radar',
  ])('never leaves a small %s chart blank', (chartType) => {
    let seed = 7;
    const random = (max: number) => (seed = seed * 48271 % 2147483647) % max;
    for (let round = 0; round < 150; round++) {
      const legendPos = (['b', 't', 'r', 'l', 'tr'] as const)[round % 5];
      const names = Array.from({ length: 2 + random(8) }, (_, i) => `N${i} ${'revenue '.repeat(random(7))}`.trim());
      const model = barModel({
        chartType, legendPos, title: round % 3 ? 'Title' : null, titleFontSizeHpt: 1400,
        legendFontSizeHpt: 700 + 100 * random(11), catAxisTitle: round % 4 ? null : 'Axis',
      }, names);
      if (chartType === 'pie' || chartType === 'doughnut') {
        Object.assign(model, { categories: names, series: [{ name: 'S', values: names.map((_, i) => i + 1), categories: names }] });
      }
      const rect = { x: 0, y: 0, w: 110 + random(300), h: 80 + random(180) };
      const drawn = [...recordText(model, rect).keys()];
      const what = `${rect.w} x ${rect.h} ${legendPos} ${names.length}`;
      if (model.title) expect(drawn, what).toContain('Title');
      expect(drawn.some(text => text.startsWith('N')), what).toBe(true);
    }
  });

  it('keeps an outline-only key with an outline wider than the key drawable', () => {
    const strokes: Array<{ w: number; h: number }> = [];
    const ctx = new Proxy(textRecorder().ctx, {
      get: (target, prop) => prop === 'strokeRect'
        ? (_x: number, _y: number, w: number, h: number) => { strokes.push({ w, h }); }
        : Reflect.get(target, prop),
      set: (target, prop, value) => Reflect.set(target, prop, value),
    });
    const model = barModel({ legendPos: 'r', legendFontSizeHpt: 300 }, ['Alpha']);
    Object.assign(model.series[0], { color: '00000000', lineColor: '000000', lineWidthEmu: 76200 });
    renderChart(ctx, model, RECT, PT);
    const key = strokes.find(stroke => stroke.w < 1.35 * PT)!;
    expect(Math.min(key.w, key.h)).toBeGreaterThan(0);
  });

  it('keeps the plot of a legend that overlays it', () => {
    const at = (over: Partial<ChartModel>) => plotOf(barModel({ legendPos: 'r', ...over }, ['Alpha']), RECT);
    expect(at({ legendOverlay: true }).right).toBeCloseTo(at({ showLegend: false }).right, 9);
  });
});

describe('3-D legend of an authored size', () => {
  const names = (w: number, h: number): string[] => {
    const { ctx, texts } = textRecorder();
    const chart = barModel({
      chartType: 'pie', threeD: { rotationX: 30 }, legendPos: 'b',
      categories: ['Point 1', 'Point 2', 'Point 3', 'Point 4'],
      series: [{ name: 'S', color: null, values: [8, 6, 2, 2] }],
      legendManualLayout: { xMode: 'edge', yMode: 'edge', x: 0.05, y: 0.85, w: w / 640, h: h / 360 },
    }, []);
    renderSimpleThreeDChart(ctx, chart, RECT, PT_TO_PX);
    return texts.filter(text => text.startsWith('Point'));
  };

  it('packs its entries like that of a 2-D chart', () => {
    const all = ['Point 1', 'Point 2', 'Point 3', 'Point 4'];
    // One row, also in a frame lower than a line of text.
    expect(names(300, 24)).toEqual(all);
    expect(names(300, 10)).toEqual(all);
    // Two rows of equal columns.
    expect(names(150, 40)).toEqual(all);
  });
});
