// The order of the legend entries in control exports of Word for Windows, with
// trendlines in those of Excel (final-charts-r2).
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartPlotGroup, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';
import { renderSimpleThreeDChart } from './three-d-renderer.js';

/** The entries row by row, joined by a space. */
function order(chart: ChartModel, painter: typeof renderChart | typeof renderSimpleThreeDChart = renderChart): string {
  const texts: Array<{ text: string; x: number; y: number }> = [];
  const state: Record<string, unknown> = { font: '10px sans-serif', globalAlpha: 1 };
  const ctx = new Proxy(state, {
    get(target, prop: string) {
      if (prop in target) return target[prop];
      if (prop === 'measureText') return (text: string) => ({ width: text.length * 6 });
      if (prop === 'fillText') return (text: string, x: number, y: number) => { texts.push({ text, x, y }); };
      if (prop === 'getLineDash') return () => [];
      if (prop.startsWith('create')) return () => ({ addColorStop() {} });
      return () => undefined;
    },
    set(target, prop: string, value) { target[prop] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  painter(ctx, chart, { x: 0, y: 0, w: 360, h: 216 }, 1);
  return texts.filter(({ text }) => /^[S-Z]$|^Linear/.test(text))
    .sort((a, b) => a.y - b.y || a.x - b.x).map(({ text }) => text).join(' ');
}

interface Group { kind: 'bar' | 'line' | 'area'; names: string; grouping?: string; dir?: 'bar'; secondary?: boolean; varyColors?: boolean }

function model(groups: Group[], over: Partial<ChartModel> = {}): ChartModel {
  const series: ChartSeries[] = [];
  const plotGroups = groups.map(({ kind, names, grouping, dir, secondary, varyColors }) => {
    const seriesStart = series.length;
    for (const name of names) {
      series.push({
        name, seriesType: kind, color: '4472C4', values: [2, 1], showMarker: false, useSecondaryAxis: secondary === true,
      } as unknown as ChartSeries);
    }
    const slot = secondary ? 'secondary' : 'primary';
    return {
      kind, seriesStart, seriesCount: names.length, categoryAxis: slot, valueAxis: slot, seriesAxis: 'none', varyColors,
      grouping: grouping ?? (kind === 'bar' ? 'clustered' : 'standard'), ...(kind === 'bar' ? { barDirection: dir ?? 'col' } : {}),
    } as ChartPlotGroup;
  });
  const { kind, grouping, dir } = groups[0];
  const base = kind === 'bar' ? `Bar${dir ? 'H' : ''}` : kind[0].toUpperCase() + kind.slice(1);
  const chartType = grouping === 'stacked' ? `stacked${base}` : grouping === 'percentStacked' ? `stacked${base}Pct`
    : kind === 'bar' ? `clustered${base}` : kind;
  const secondary = groups.some(group => group.secondary);
  return {
    chartType, title: null, categories: ['a', 'b'], series, plotGroups, showDataLabels: false,
    subtotalIndices: [], catAxisCrossBetween: 'between', showLegend: true, legendPos: 'r',
    secondaryCatAxis: secondary ? { hidden: true, crosses: 'autoZero' } : null,
    secondaryValAxis: secondary ? { hidden: false, min: 0, max: 3, crosses: 'max' } : null,
    ...over,
  } as unknown as ChartModel;
}

const FILE = 'S T U';
const REVERSED = 'U T S';
const COLUMN = ['r', 'l', 'tr'] as const;
const ROW = ['t', 'b'] as const;

describe('order of the legend entries', () => {
  it.each([
    ['clustered columns', { kind: 'bar' }, FILE, FILE],
    ['stacked columns', { kind: 'bar', grouping: 'stacked' }, REVERSED, FILE],
    ['100 % columns', { kind: 'bar', grouping: 'percentStacked' }, REVERSED, FILE],
    ['clustered horizontal bars', { kind: 'bar', dir: 'bar' }, REVERSED, REVERSED],
    ['stacked horizontal bars', { kind: 'bar', dir: 'bar', grouping: 'stacked' }, FILE, FILE],
    ['100 % horizontal bars', { kind: 'bar', dir: 'bar', grouping: 'percentStacked' }, FILE, FILE],
    ['lines', { kind: 'line' }, FILE, FILE],
    ['stacked lines', { kind: 'line', grouping: 'stacked' }, REVERSED, FILE],
    ['100 % lines', { kind: 'line', grouping: 'percentStacked' }, REVERSED, FILE],
    ['areas', { kind: 'area' }, FILE, FILE],
    ['stacked areas', { kind: 'area', grouping: 'stacked' }, REVERSED, FILE],
    ['100 % areas', { kind: 'area', grouping: 'percentStacked' }, REVERSED, FILE],
  ] as Array<[string, Omit<Group, 'names'>, string, string]>)('%s', (_, group, column, row) => {
    const chart = model([{ ...group, names: 'STU' }]);
    for (const plotGroups of [chart.plotGroups, undefined]) {
      for (const legendPos of COLUMN) expect(order({ ...chart, plotGroups, legendPos }), legendPos).toBe(column);
      for (const legendPos of ROW) expect(order({ ...chart, plotGroups, legendPos }), legendPos).toBe(row);
    }
  });

  it('follows reversed categories of horizontal bars only', () => {
    const chart = (group: Omit<Group, 'names'>, over: Partial<ChartModel>) => order(model([{ ...group, names: 'STU' }], over));
    expect(chart({ kind: 'bar', dir: 'bar' }, { catAxisOrientation: 'maxMin' })).toBe(FILE);
    expect(chart({ kind: 'bar', dir: 'bar' }, { valAxisOrientation: 'maxMin' })).toBe(REVERSED);
    expect(chart({ kind: 'bar', grouping: 'stacked' }, { catAxisOrientation: 'maxMin' })).toBe(REVERSED);
    expect(chart({ kind: 'bar', grouping: 'stacked' }, { valAxisOrientation: 'maxMin' })).toBe(REVERSED);
  });

  it('reverses each group in its place', () => {
    const bars = { kind: 'bar', grouping: 'stacked', names: 'ST' } as const;
    for (const [legendPos, expected] of [['r', 'T S U'], ['b', FILE]] as const) {
      expect(order(model([bars, { kind: 'line', names: 'U' }], { legendPos }))).toBe(expected);
      expect(order(model([
        { kind: 'bar', dir: 'bar', names: 'ST' }, { kind: 'line', names: 'U', secondary: true },
      ], { legendPos }))).toBe('T S U');
    }
  });

  it('deletes an entry by its index in the file', () => {
    const legendEntries = [{ idx: 1, deleted: true }] as ChartModel['legendEntries'];
    expect(order(model([{ kind: 'bar', dir: 'bar', names: 'STU' }], { legendEntries }))).toBe('U S');
  });

  it('keeps the points of a single series coloured by point', () => {
    const chart = model([{ kind: 'bar', dir: 'bar', names: 'S', varyColors: true }], {
      varyColors: true, categories: ['X', 'Y'], catAxisHidden: true,
    });
    expect(order(chart)).toBe('X Y');
  });

  const threeD = { rotX: 15, rotY: 20, rAngAx: true } as unknown as ChartModel['threeD'];

  it.each([...COLUMN, ...ROW])('lists clustered horizontal 3-D bars at %s as they stand', legendPos => {
    const bars = (over: Partial<ChartModel>, grouping?: string) => order(
      model([{ kind: 'bar', dir: 'bar', names: 'STU', grouping }], { threeD, legendPos, ...over }), renderSimpleThreeDChart,
    );
    expect(bars({})).toBe(REVERSED);
    expect(bars({ catAxisOrientation: 'maxMin' })).toBe(FILE);
    expect(bars({}, 'stacked')).toBe(FILE);
  });

  it('leaves other 3-D charts, which are not measured, in file order', () => {
    const chart = model([{ kind: 'bar', grouping: 'stacked', names: 'STU' }], { threeD });
    expect(order(chart, renderSimpleThreeDChart)).toBe(FILE);
  });

  /** Trendlines per series, and the entries that are deleted. */
  const trends = (groups: Group[], counts: number[], deleted: number[] = [], over: Partial<ChartModel> = {}): string => {
    const chart = model(groups, { ...over, legendEntries: deleted.map(idx => ({ idx, deleted: true })) as ChartModel['legendEntries'] });
    counts.forEach((count, index) => {
      const names = ['V', 'W', 'X', 'Y'].slice(counts.slice(0, index).reduce((a, b) => a + b, 0));
      chart.series[index].trendLines = names.slice(0, count).map(name => ({ trendlineType: 'linear', name })) as unknown as ChartSeries['trendLines'];
    });
    const drawn = order(chart);
    expect(order({ ...chart, plotGroups: groups.length > 1 ? chart.plotGroups : undefined })).toBe(drawn);
    return drawn;
  };
  const columns: Group = { kind: 'bar', names: 'STU' };
  const bars: Group = { ...columns, dir: 'bar' };

  it('lists the trendlines behind all series, in file order also where the series are reversed', () => {
    expect(trends([columns], [0, 1, 0])).toBe('S T U V');
    expect(trends([columns], [2, 0, 1])).toBe('S T U V W X');
    expect(trends([bars], [0, 1, 0])).toBe('U T S V');
    expect(trends([bars], [2, 0, 1])).toBe('U T S V W X');
    expect(trends([bars], [2, 0, 1], [], { legendPos: 'b' })).toBe('U T S V W X');
    expect(trends([bars], [2, 0, 1], [], { catAxisOrientation: 'maxMin' })).toBe('S T U V W X');
    expect(trends([{ kind: 'line', names: 'S' }, { kind: 'bar', names: 'TU' }], [1, 1, 1])).toBe('S T U V W X');
  });

  it('deletes a trendline entry by its index behind all series', () => {
    expect(trends([columns], [0, 1, 0], [1])).toBe('S U V');
    expect(trends([columns], [0, 1, 0], [2])).toBe('S T V');
    expect(trends([columns], [0, 1, 0], [3])).toBe('S T U');
    expect(trends([bars], [0, 1, 0], [1])).toBe('U S V');
    expect(trends([bars], [0, 1, 0], [3])).toBe('U T S');
    expect(trends([{ kind: 'line', names: 'S' }, { kind: 'bar', names: 'TU' }], [1, 1, 1], [3])).toBe('S T U W X');
  });
});
