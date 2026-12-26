import { describe, expect, it } from 'vitest';
import type { ChartModel } from '../types/chart.js';
import { renderChartExChart } from './chart-ex-renderer.js';
import { renderChart } from './renderer.js';

const COLORS = {
  chart: '#0055AA', plotArea: '#0055AB', legend: '#0055AC', series: '#0055AD',
  marker: '#0055AE', label: '#0055AF', title: '#0055B0',
} as const;

/** The joins each outlined part of a chart is stroked with. */
function joins(chartType: string, join?: string, extra: (lineJoin?: string) => object = () => ({})): Record<string, string[]> {
  const used: Record<string, Set<string>> = {};
  const state: Record<string, unknown> = {
    fillStyle: '#000000', strokeStyle: '#000000', lineWidth: 1, font: '10px sans-serif',
    lineJoin: 'miter',
  };
  const stack: Array<Record<string, unknown>> = [];
  const note = (): void => {
    const part = Object.entries(COLORS).find(([, color]) => color === state.strokeStyle)?.[0];
    if (part) (used[part] ??= new Set()).add(state.lineJoin as string);
  };
  const methods: Record<string, (...args: never[]) => unknown> = {
    save: () => stack.push({ ...state }),
    restore: () => Object.assign(state, stack.pop()),
    strokeRect: note,
    stroke: note,
    measureText: () => ({ width: 10 }),
    getLineDash: () => [],
    getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }),
  };
  const ctx = new Proxy(state, {
    get: (target, key: string) => key in target ? target[key] : methods[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  const hex = (part: keyof typeof COLORS): string => COLORS[part].slice(1);
  const line = (part: keyof typeof COLORS) => ({
    linePaint: { fillType: 'solid', color: hex(part) }, lineColor: hex(part),
    lineWidthEmu: 38_100, ...(join ? { lineJoin: join } : {}),
  });
  renderChart(ctx, {
    chartType,
    categories: ['A', 'B', 'C'],
    series: [{
      name: 'S', color: hex('series'), lineColor: hex('series'), values: [3, 1, 2], showMarker: true, markerSymbol: 'square',
      chartexStyle: line('series'), markerStyle: line('marker'),
      seriesDataLabels: { showVal: true, labelBox: {
        borderColor: hex('label'), borderWidthEmu: 38_100, ...(join ? { borderJoin: join } : {}),
      } },
    }],
    showDataLabels: true,
    title: 'T', titleStyle: { lineColors: [hex('title')], linePaintAuthored: true, ...(join ? { lineJoin: join } : {}) },
    showLegend: true,
    legendPos: 'r',
    legendLineColor: hex('legend'), legendLineWidthEmu: 38_100, legendLineJoin: join,
    plotAreaLineColor: hex('plotArea'), plotAreaLineWidthEmu: 38_100, plotAreaLineJoin: join,
    chartBorderColor: hex('chart'), chartBorderWidthEmu: 38_100, chartBorderJoin: join, ...extra(join),
  } as unknown as ChartModel, { x: 0, y: 0, w: 480, h: 300 }, 1,
  undefined, undefined, undefined, undefined, { render: renderChartExChart });
  return Object.fromEntries(Object.entries(used).map(([part, set]) => [part, [...set]]));
}

describe('chart line joins', () => {
  it.each(['line', 'clusteredBar', 'area', 'pie', 'radar'])(
    'are round in a %s chart unless the line states another', chartType => {
      const unstated = joins(chartType);
      expect(Object.keys(unstated)).toEqual(
        expect.arrayContaining(['chart', 'label', 'legend', 'series', 'title']),
      );
      for (const [stated, drawn] of [[undefined, 'round'], ['round', 'round'],
        ['bevel', 'bevel'], ['miter', 'miter']] as const) {
        const parts = joins(chartType, stated);
        expect(parts).toEqual(Object.fromEntries(Object.keys(unstated).map(part => [part, [drawn]])));
      }
    },
  );

  // Office's PDFs of the chartex specimens (xlsx-017, xlsx-018, docx-090)
  // mitre every line and the frames of chart, plot area and legend.
  const rows = [{ path: ['A'], size: 3 }, { path: ['B'], size: 2 }];
  it.each<[string, (lineJoin?: string) => object]>([
    ['waterfall', () => ({ subtotalIndices: [] })],
    ['funnel', () => ({})],
    ['histogram', () => ({})],
    ['pareto', () => ({})],
    ['paretoLine', () => ({})],
    ['boxWhisker', lineJoin => ({ chartexBox: {
      categories: ['A'], series: [{
        name: 'S', color: '0055AD', valuesByCategory: [[1, 2, 3, 4, 9]], meanMarker: false, meanLine: false,
        showOutliers: false, showNonoutliers: false, quartileMethod: 'inclusive',
        chartexStyle: { lineColors: ['0055AD'], linePaintAuthored: true, lineJoin },
      }],
    } })],
    ['treemap', () => ({ chartexTreemap: { rows } })],
    ['sunburst', () => ({ chartexSunburst: { rows } })],
  ])('are mitred in a %s chart unless the line states another', (chartType, extra) => {
    const unstated = joins(chartType, undefined, extra);
    const parts = Object.keys(unstated);
    expect(parts).toEqual(expect.arrayContaining(['chart', 'plotArea', 'series', 'title']));
    for (const [drawn, joinsOf] of [['miter', unstated], ['round', joins(chartType, 'round', extra)]] as const) {
      expect(joinsOf).toEqual(Object.fromEntries(parts.map(part => [part, [drawn]])));
    }
  });
});
