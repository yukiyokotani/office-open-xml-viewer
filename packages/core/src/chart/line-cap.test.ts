import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';

interface DashedStroke { color: string; cap: string; dash: number[]; width: number }

/** Records the dashed strokes of a canvas whose `restore` brings the state back. */
function dashedStrokes(chart: ChartModel): DashedStroke[] {
  const strokes: DashedStroke[] = [];
  const saved: Array<{ state: Record<string, unknown>; dash: number[] }> = [];
  let dash: number[] = [];
  let state: Record<string, unknown> = {
    font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000', lineWidth: 1, globalAlpha: 1,
    textAlign: 'start', textBaseline: 'alphabetic', lineCap: 'butt', lineJoin: 'miter',
  };
  const stroke = (): void => {
    if (dash.length > 0) {
      strokes.push({
        color: String(state.strokeStyle).replace('#', ''), cap: String(state.lineCap),
        dash, width: Number(state.lineWidth),
      });
    }
  };
  const calls: Record<string, (...args: never[]) => unknown> = {
    save: () => saved.push({ state: { ...state }, dash }),
    restore: () => { ({ state, dash } = saved.pop() ?? { state, dash }); },
    setLineDash: (value: number[]) => { dash = [...value]; },
    getLineDash: () => [...dash],
    measureText: (text: string) => ({ width: text.length * 6 }),
    createLinearGradient: () => ({ addColorStop() {} }),
    createRadialGradient: () => ({ addColorStop() {} }),
    stroke, strokeRect: stroke,
  };
  const ctx = new Proxy({}, {
    get: (_target, key: string) => key in state ? state[key] : calls[key] ?? (() => undefined),
    set: (_target, key: string, value) => { state[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderChart(ctx, chart, { x: 0, y: 0, w: 480, h: 320 }, 1);
  expect(saved).toHaveLength(0);
  return strokes;
}

const AXIS = 'A00001', GRID = 'A00002', TREND = 'A00003', ERROR = 'A00004', LEADER = 'A00005', TABLE = 'A00006';

/** Series with the round caps that Office writes, beside dashed other lines. */
function model(chartType: ChartModel['chartType'], over: Partial<ChartModel> = {}, series: Partial<ChartSeries> = {}): ChartModel {
  const one = (name: string, color: string, values: number[]): ChartSeries => ({
    name, color, values, lineColor: color, lineWidthEmu: 28575,
    chartexStyle: { lineCap: 'rnd', lineWidthEmu: 28575 },
    errBars: [{
      dir: 'y', barType: 'both', plus: [1, 1, 1], minus: [1, 1, 1], noEndCap: false,
      color: ERROR, lineWidthEmu: 12700, dash: 'dash',
    }],
    trendLines: [{
      trendlineType: 'linear', lineColor: TREND, lineWidthEmu: 19050, lineDash: 'sysDot',
      dispEq: true,
    }],
    ...series,
  });
  return {
    chartType, title: null, categories: ['1', '2', '3'],
    series: [one('S1', '4472C4', [10, 20, 15]), one('S2', 'ED7D31', [12, 14, 21])],
    showDataLabels: false, valMin: null, valMax: null, catAxisTitle: null, valAxisTitle: null,
    catAxisHidden: false, valAxisHidden: false, plotAreaBg: null, chartBg: null,
    showLegend: true, legendPos: 'b', catAxisCrossBetween: 'between',
    valAxisMajorTickMark: 'out', catAxisMajorTickMark: 'out',
    catAxisLineColor: AXIS, catAxisLineDash: 'sysDot', valAxisLineColor: AXIS, valAxisLineDash: 'sysDot',
    valAxisMajorGridlines: true, valAxisGridlineColor: GRID, valAxisGridlineDash: 'sysDot',
    catAxisMajorGridlines: true, catAxisGridlineColor: GRID, catAxisGridlineDash: 'sysDot',
    ...over,
  } as ChartModel;
}

const capsOf = (strokes: DashedStroke[], color: string): string[] =>
  [...new Set(strokes.filter(stroke => stroke.color === color).map(stroke => stroke.cap))];

describe('the caps of dashed chart lines beside series with round caps', () => {
  it.each(['line', 'area', 'scatter', 'clusteredBar', 'clusteredBarH', 'radar', 'stock'] as const)(
    'stay flat for the axes and gridlines of a %s chart', chartType => {
      const strokes = dashedStrokes(model(chartType, chartType === 'scatter' ? { scatterStyle: 'lineMarker' } : {}));
      expect(capsOf(strokes, AXIS)).toEqual(['butt']);
      expect(capsOf(strokes, GRID)).toEqual(['butt']);
    });

  it.each(['line', 'area', 'scatter', 'clusteredBar'] as const)(
    'are those of the trend lines and error bars of a %s chart', chartType => {
      const plain = dashedStrokes(model(chartType));
      expect(capsOf(plain, TREND)).toEqual(['butt']);
      expect(capsOf(plain, ERROR)).toEqual(['butt']);
      const trend = plain.find(stroke => stroke.color === TREND)!;
      expect(trend.dash).toEqual([trend.width, trend.width]);

      const base = model(chartType);
      const styled = dashedStrokes(model(chartType, {}, {
        trendLines: [{ ...base.series[0].trendLines![0], style: { lineCap: 'rnd' } }],
        errBars: [{ ...base.series[0].errBars![0], style: { lineCap: 'sq' } }],
      }));
      // In the plot and in the legend key.
      expect(capsOf(styled, TREND)).toEqual(['round']);
      expect(capsOf(styled, ERROR)).toEqual(['square']);
      const round = styled.find(stroke => stroke.color === TREND)!;
      expect(round.dash).toEqual([0, 2 * round.width]);
    });

  it('come from the linked style where the line states none', () => {
    const strokes = dashedStrokes(model('line', {
      chartStyleRoles: { trendline: { lineCap: 'rnd' }, errorBar: { lineCap: 'rnd' } },
    }));
    expect(capsOf(strokes, TREND)).toEqual(['round']);
    expect(capsOf(strokes, ERROR)).toEqual(['round']);
  });

  it('are those of the data table', () => {
    const strokes = dashedStrokes(model('line', {
      dataTable: {
        showHorizontalBorder: true, showVerticalBorder: true, showOutline: true, showKeys: true,
        lineColor: TABLE, lineDash: 'dash',
      },
    }));
    expect(capsOf(strokes, TABLE)).toEqual(['butt']);
  });

  it('are those of the leader lines of a pie chart', () => {
    const labels = (cap?: string): Partial<ChartSeries> => ({
      trendLines: null, errBars: undefined,
      values: [60, 1, 1, 1, 1, 1, 1, 1, 1, 1],
      seriesDataLabels: {
        showVal: true, showCatName: true, showSerName: false, showPercent: false, labelBox: { fill: 'FFFFFF' },
        showLeaderLines: true, leaderLineColor: LEADER, leaderLineDash: 'dash',
        leaderLineStyle: cap ? { lineCap: cap } : null,
      },
    });
    const categories = Array.from({ length: 10 }, (_, index) => `Category ${index}`);
    const strokes = (cap?: string) => {
      const chart = model('pie', { categories, showLegend: false }, labels(cap));
      return dashedStrokes({ ...chart, series: chart.series.slice(0, 1) });
    };
    expect(capsOf(strokes(), LEADER)).toEqual(['butt']);
    expect(capsOf(strokes('rnd'), LEADER)).toEqual(['round']);
  });
});
