// The automatic legend band is reserved as `rows * rowHeight + padding` and
// painted by fitting rows back into that band. With fractional Canvas metrics
// the division can come out one ULP short (8 pt at 4/3 px/pt:
// (18.666… - 4) / 14.666… = 0.9999999999999999), which once floored to zero
// rows: the band stayed reserved and the legend disappeared.

import { describe, it, expect } from 'vitest';
import type { ChartModel, ChartRect, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';
import { chartLegendReserve, chartTextFontSizePx, legendRowsFitting } from './layout.js';
import { FILLED_LEGEND_KEY_PT, legendRowMetrics } from './shared/legend.js';

const PT_TO_PX = 4 / 3;
const LEGEND_VERTICAL_PADDING = 4;
const LEGEND_ROW_EXTRA_PX = 4;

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
          // The renderer's row metrics for a bar chart's filled key.
          const { pitch, padding } = legendRowMetrics(fontPx, FILLED_LEGEND_KEY_PT * PT_TO_PX);
          const reserveH = rows * pitch + padding;
          expect(legendRowsFitting(reserveH, pitch, padding)).toBe(rows);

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

  it('reproduces the failing ratios the fit tolerance absorbs', () => {
    // The pre-fix paint test; documents why the tolerance is needed.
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

  it('spaces rows by the filled key when the key is taller than the text', () => {
    // 1.03 pt at 2.5 px/pt: text is 2.575 px but the filled key is a fixed
    // 7 pt = 17.5 px. A text-only pitch (6.575 px) would stack the second
    // key 6.575 px under the first, overlapping it and leaving the chart.
    const h = 200;
    const names = ['Alpha', 'Bravo'];
    // 17.5 + 4 + 65 = 86.5 px items: one per row in the 142 px band.
    const rec = textRecorder({ Alpha: 65, Bravo: 65 });
    renderChart(
      rec.ctx,
      barModel({ legendPos: 'b', legendFontSizeHpt: 103 }, names),
      { x: 0, y: 0, w: 150, h },
      2.5,
    );
    const keys = rec.rects
      .filter(rect => Math.abs(rect.h - 17.5) < 1e-9 && Math.abs(rect.w - 17.5) < 1e-9)
      .sort((a, b) => a.y - b.y);
    expect(keys).toHaveLength(2);
    expect(keys[1].y).toBeGreaterThanOrEqual(keys[0].y + keys[0].h - 1e-9);
    expect(keys[1].y + keys[1].h).toBeLessThanOrEqual(h + 1e-9);
    for (const name of names) expect(rec.texts).toContain(name);
  });

  // 6 pt at 4/3: text 8 px, so the pitch stays 8 + 4 = 12 px; the 9.33 px
  // filled key already fits it. 65 px labels: 9.33 + 4 + 65 = 78.3 px items,
  // one per row in the 142 px band.
  const SMALL_TEXT_NAMES = ['Alpha', 'Bravo', 'Charlie'];
  const SMALL_TEXT_WIDTHS = { Alpha: 65, Bravo: 65, Charlie: 65 };

  it('keeps the text pitch when the key already fits (capped band)', () => {
    // 30% of 95 px = 28.5 px holds two 12 px rows plus padding.
    const h = 95;
    const rec = textRecorder(SMALL_TEXT_WIDTHS);
    renderChart(
      rec.ctx,
      barModel({ legendPos: 'b', legendFontSizeHpt: 600 }, SMALL_TEXT_NAMES),
      { x: 0, y: 0, w: 150, h },
      PT_TO_PX,
    );
    expect(SMALL_TEXT_NAMES.filter(name => rec.texts.includes(name))).toEqual(['Alpha', 'Bravo']);
  });

  it('keeps the text pitch when the key already fits (manual box)', () => {
    // A 16.5 px manual box holds one 12 px row plus padding.
    const h = 95;
    const rec = textRecorder(SMALL_TEXT_WIDTHS);
    renderChart(
      rec.ctx,
      barModel({
        legendPos: 'b',
        legendFontSizeHpt: 600,
        legendManualLayout: {
          xMode: 'edge', yMode: 'edge', wMode: 'factor', hMode: 'factor',
          x: 0.05, y: 0.5, w: 0.9, h: 16.5 / h,
        },
      }, SMALL_TEXT_NAMES),
      { x: 0, y: 0, w: 150, h },
      PT_TO_PX,
    );
    expect(SMALL_TEXT_NAMES.filter(name => rec.texts.includes(name))).toEqual(['Alpha']);
  });

  it('keeps a 3 pt row whose key fits the capped band', () => {
    // 3 pt at 4/3: 4 px text, 8 px text row, 9.33 px filled key. 30% of 42 px
    // = 12.6 px; the text layout put the key at 1.33-10.67 px, inside it.
    const h = 42;
    const rec = textRecorder();
    renderChart(
      rec.ctx,
      barModel({ legendPos: 'b', legendFontSizeHpt: 300 }, ['Alpha']),
      { x: 0, y: 0, w: 150, h },
      PT_TO_PX,
    );
    expect(rec.texts).toContain('Alpha');
    const key = FILLED_LEGEND_KEY_PT * PT_TO_PX;
    const keys = rec.rects.filter(rect => Math.abs(rect.h - key) < 1e-9);
    expect(keys).toHaveLength(1);
    expect(keys[0].y).toBeGreaterThanOrEqual(h - h * 0.3 - 1e-9);
    expect(keys[0].y + keys[0].h).toBeLessThanOrEqual(h + 1e-9);
  });

  it('keeps a 3 pt row whose key fits a 13 px manual box', () => {
    const h = 95;
    const rec = textRecorder();
    renderChart(
      rec.ctx,
      barModel({
        legendPos: 'b',
        legendFontSizeHpt: 300,
        legendManualLayout: {
          xMode: 'edge', yMode: 'edge', wMode: 'factor', hMode: 'factor',
          x: 0.05, y: 0.5, w: 0.9, h: 13 / h,
        },
      }, ['Alpha']),
      { x: 0, y: 0, w: 150, h },
      PT_TO_PX,
    );
    expect(rec.texts).toContain('Alpha');
  });

  it('shows at least the rows the text layout showed whole, without overlap', () => {
    // The text layout (main before this change): rows of text + 4 from
    // 2 px below the band top, floor((band - 4) / (text + 4)) of them. Count
    // the leading rows whose key and text it kept inside the band without
    // overlapping the row above (a key taller than a text row overlapped its
    // neighbour, which is what the key pitch fixes); the row metrics must
    // show at least that many, each inside the band, with keys that do not
    // overlap.
    const failures: string[] = [];
    for (const scale of [4 / 3, 1, 2, 2.5]) {
      for (let pt = 0.5; pt <= 24; pt += 0.25) {
        const text = pt * scale;
        for (const key of [FILLED_LEGEND_KEY_PT * scale, text]) {
          const content = Math.max(text, key);
          const { pitch, padding } = legendRowMetrics(text, key);
          if (pitch < key) failures.push(`${scale} ${pt} pt: pitch ${pitch} < key ${key}`);
          for (let band = 0; band <= 120; band += 0.1) {
            const mainPitch = text + LEGEND_ROW_EXTRA_PX;
            const mainRows = Math.max(0, Math.floor((band - LEGEND_VERTICAL_PADDING) / mainPitch));
            let whole = 0;
            while (whole < mainRows) {
              const centre = LEGEND_VERTICAL_PADDING / 2 + (whole + 0.5) * mainPitch;
              if (centre - content / 2 < 0 || centre + content / 2 > band) break;
              if (whole > 0 && content > mainPitch) break;
              whole++;
            }
            const rows = legendRowsFitting(band, pitch, padding);
            if (rows < whole) failures.push(`${scale} ${pt} pt key ${key} band ${band}: ${rows} < ${whole}`);
            if (rows > 0) {
              const first = padding / 2 + pitch / 2;
              const last = padding / 2 + (rows - 0.5) * pitch;
              if (first - content / 2 < -1e-9 || last + content / 2 > band + 1e-6) {
                failures.push(`${scale} ${pt} pt key ${key} band ${band}: ${rows} rows leave the band`);
              }
            }
          }
        }
      }
    }
    expect(failures.slice(0, 5)).toEqual([]);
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
  it('keeps the keys of a manual side legend too narrow for any text', () => {
    // A 1/48-wide box (13.33 px) holds the 9.33 px filled key but no text
    // after the 4 px gap. The text slot is negative, and the roundoff
    // tolerance must not turn it positive: that would wrap each label into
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
