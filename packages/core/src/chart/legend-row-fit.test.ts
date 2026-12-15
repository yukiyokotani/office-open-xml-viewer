// The automatic legend band is reserved as `rows * rowHeight + padding` and
// painted by fitting rows back into that band. With fractional Canvas metrics
// the division can come out one ULP short (8 pt at 4/3 px/pt:
// (18.666… - 4) / 14.666… = 0.9999999999999999), which once floored to zero
// rows: the band stayed reserved and the legend disappeared.

import { describe, it, expect } from 'vitest';
import type { ChartModel, ChartRect, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';
import { chartLegendReserve, chartTextFontSizePx, legendRowsFitting } from './layout.js';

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
} {
  const texts: string[] = [];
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
          return (t: string) => { texts.push(String(t)); };
        case 'createLinearGradient':
        case 'createRadialGradient':
          return () => ({ addColorStop() {} });
        default:
          return () => undefined;
      }
    },
    set(_t, prop: string, value) { state[prop] = value; return true; },
  };
  return { ctx: new Proxy(state, handler) as unknown as CanvasRenderingContext2D, texts };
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
          const reserveH = rows * rowHeight + LEGEND_VERTICAL_PADDING;
          expect(legendRowsFitting(reserveH, rowHeight, LEGEND_VERTICAL_PADDING)).toBe(rows);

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
