// Columns on two visible category axes, as in the PowerPoint control exports
// two-axis-titles-r1 and chart-2332-columns2.
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartPlotGroup, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';

const FIRST = '#0000aa', SECOND = '#00aa00', THIRD = '#aa0000';
type Rect = { x: number; y: number; w: number; h: number; fill: string };
type Bars = { values: number[]; color?: string; categories?: string[]; extra?: object };

function draw(first: Bars[], second: Bars[], o: { groups?: [object, object]; axis?: object; value?: object; chart?: object; secondFirst?: boolean; line?: 'primary' | 'secondary' } = {}) {
  const bars: Rect[] = [];
  const events: string[] = [];
  const texts: { text: string; x: number }[] = [];
  const clips: number[] = [];
  const strokes: { x: number; y: number }[][] = [];
  let path: { x: number; y: number }[] = [], depth = 0;
  const state: Record<string, unknown> = { font: '10px sans-serif', fillStyle: '' };
  const rect = (x: number, y: number, w: number, h: number): void => {
    const fill = String(state.fillStyle).toLowerCase();
    if ([FIRST, SECOND, THIRD].includes(fill) && h > 0) { bars.push({ x, y, w, h, fill }); events.push(fill); clips.push(depth); }
  };
  let pending: [number, number, number, number] | null = null;
  const calls: Record<string, unknown> = {
    measureText: (text: string) => ({ width: text.length * 5 }), getLineDash: () => [],
    save: () => { depth++; }, restore: () => { depth--; },
    beginPath: () => { path = []; pending = null; },
    moveTo: (x: number, y: number) => { path.push({ x, y }); }, lineTo: (x: number, y: number) => { path.push({ x, y }); },
    rect: (...r: [number, number, number, number]) => { pending = r; }, fill: () => { if (pending) rect(...pending); },
    fillRect: rect, stroke: () => { strokes.push(path); if (state.strokeStyle === '#ABCDEF') events.push('line'); },
    fillText: (text: string, x: number) => { texts.push({ text, x }); events.push(text); },
  };
  const ctx = new Proxy(state, { get: (_, key: string) => calls[key] ?? state[key] ?? (() => {}) });
  const order = o.secondFirst ? [['secondary', second], ['primary', first]] as const : [['primary', first], ['secondary', second]] as const;
  const series: ChartSeries[] = [], plotGroups: ChartPlotGroup[] = [];
  order.forEach(([axis, members], barGroupIndex) => {
    const own = (o.groups?.[axis === 'primary' ? 0 : 1] ?? {}) as { grouping?: string; gap?: number; overlap?: number };
    plotGroups.push({
      kind: 'bar', barDirection: 'col', grouping: own.grouping ?? 'clustered', seriesStart: series.length, seriesCount: members.length,
      categoryAxis: axis, valueAxis: axis, seriesAxis: 'none',
    } as ChartPlotGroup);
    for (const { values, color, categories, extra } of members) series.push({
      name: `${axis}${series.length}`, values, categories, color: color ?? (axis === 'primary' ? '0000AA' : '00AA00'),
      useSecondaryAxis: axis === 'secondary', barGroupIndex, barGroupDirection: 'col',
      barGroupGrouping: own.grouping ?? 'clustered', barGroupGapWidth: own.gap, barGroupOverlap: own.overlap, ...extra,
    } as unknown as ChartSeries);
  });
  if (o.line) {
    plotGroups.push({ kind: 'line', grouping: 'standard', seriesStart: series.length, seriesCount: 1, categoryAxis: o.line, valueAxis: o.line, seriesAxis: 'none' } as ChartPlotGroup);
    series.push({ name: 'line', values: [1, 2, 3], seriesType: 'line', useSecondaryAxis: o.line === 'secondary', lineColor: 'ABCDEF', color: 'ABCDEF', showMarker: false } as unknown as ChartSeries);
  }
  const axis = { min: null, max: null, title: null, hidden: false, lineHidden: false, majorTickMark: 'out' };
  renderChart(ctx as unknown as CanvasRenderingContext2D, {
    chartType: 'clusteredBar', title: null, categories: ['A', 'B', 'C'], showDataLabels: false, showLegend: false, subtotalIndices: [],
    valMin: 0, valMax: 4, series, plotGroups,
    secondaryCatAxis: { ...axis, crosses: 'autoZero', pairedBesidePrimary: true, ...o.axis },
    secondaryValAxis: { ...axis, min: 0, max: 100, crosses: 'max', ...o.value }, ...o.chart,
  } as unknown as ChartModel, { x: 0, y: 0, w: 400, h: 300 }, 1);
  return { of: (fill: string) => bars.filter(bar => bar.fill === fill), events, texts, clips, strokes };
}
const middle = ({ x, w }: Rect): number => x + w / 2;
const THREE = [2, 3, 1], FAR = [40, 80, 20];

describe('columns on two visible category axes', () => {
  it('keep the gap and overlap of their group, and the defaults without', () => {
    const plain = draw([{ values: THREE }, { values: THREE, color: 'AA0000' }], [{ values: FAR }]);
    const [a, b] = plain.of(FIRST), slot = b.x - a.x;
    expect(a.w).toBeCloseTo(slot / 3.5, 6);
    expect(plain.of(THIRD)[0].x).toBeCloseTo(a.x + a.w, 6);
    expect(plain.of(SECOND)[0].w).toBeCloseTo(slot / 2.5, 6);
    expect(middle(plain.of(SECOND)[0])).toBeCloseTo(a.x + a.w, 6);
    // The chart carries the values of the first group that has them.
    const lent = draw([{ values: THREE }, { values: THREE, color: 'AA0000' }], [{ values: FAR }], {
      groups: [{}, { grouping: 'stacked', gap: 60, overlap: 100 }], chart: { barGapWidth: 60, barOverlap: 100 },
    });
    expect(lent.of(FIRST)[0].w).toBeCloseTo(slot / 3.5, 6);
    expect(lent.of(SECOND)[0].w).toBeCloseTo(slot / 1.6, 6);
  });

  it.each([[5, 3], [3, 5]])('spread %d and %d categories over the plot each', (n, m) => {
    const names = (count: number, from: number) => Array.from({ length: count }, (_, i) => String.fromCharCode(from + i));
    const { of, texts } = draw([{ values: Array(n).fill(2), categories: names(n, 65) }], [{ values: Array(m).fill(50), categories: names(m, 75) }],
      { chart: { categories: names(n, 65) } });
    for (const [fill, count, from] of [[FIRST, n, 65], [SECOND, m, 75]] as const) {
      expect(of(fill)).toHaveLength(count);
      names(count, from).forEach((name, i) => expect(texts.find(({ text }) => text === name)!.x).toBeCloseTo(middle(of(fill)[i]), 6));
    }
  });

  it.each([false, true])('paint the second pair over the first, then the labels (second in the file first: %s)', secondFirst => {
    const label = { seriesDataLabels: { showVal: true } };
    const { events } = draw([{ values: [2.2, 3.3, 1.1], extra: label }], [{ values: [41, 83, 23], extra: label }], { secondFirst, chart: { showLegend: true, legendPos: 'b' } });
    const last = events.indexOf('2.2');
    expect(events.slice(0, last).filter(event => event.startsWith('#'))).toEqual([FIRST, FIRST, FIRST, SECOND, SECOND, SECOND]);
    expect(events.slice(0, last)).not.toContain('41');
    expect(events).toContain('83');
    const names = events.filter(text => /^(primary|secondary)/.test(text));
    expect(names.map(name => name.replace(/\d/, ''))).toEqual(['primary', 'secondary']);
  });

  it.each(['primary', 'secondary'] as const)('stand below a line on the %s axes', line => {
    const { events } = draw([{ values: THREE }], [{ values: FAR }], { line });
    expect(events.indexOf('line')).toBeGreaterThan(events.lastIndexOf(SECOND));
  });

  it('stand on their own category axis', () => {
    const top = draw([{ values: THREE }], [{ values: FAR }], { axis: { crosses: 'max' } });
    const [a, b] = top.of(SECOND);
    expect(a.y).toBeCloseTo(b.y, 6);
    expect(a.h / b.h).toBeCloseTo(3, 6);
    const inside = draw([{ values: THREE }], [{ values: FAR }], { axis: { crosses: undefined, crossesAt: 60 } });
    const [low, high] = inside.of(SECOND);
    expect(low.y).toBeCloseTo(high.y + high.h, 6);
    expect(low.h).toBeCloseTo(high.h, 6);
  });

  it('stack within their group', () => {
    const { of } = draw([{ values: THREE }], [{ values: FAR }, { values: [60, 20, 20], color: 'AA0000' }], { groups: [{}, { grouping: 'percentStacked' }], value: { min: null, max: null } });
    const [bottom] = of(SECOND).slice(1), [top] = of(THIRD).slice(1);
    expect(top.y + top.h).toBeCloseTo(bottom.y, 6);
    expect(bottom.h / top.h).toBeCloseTo(4, 6);
    expect(of(THIRD)[2].h).toBeCloseTo(of(SECOND)[2].h, 6);
  });

  it('plan the axis for the categories that are drawn', () => {
    const labels = (second: Bars[], groups: [object, object] = [{}, {}]) => draw([{ values: THREE }], second, { groups, value: { min: null, max: null, formatCode: '0"s"' } })
      .texts.filter(({ text }) => text.endsWith('s')).map(({ text }) => parseFloat(text));
    const names = ['K', 'L', 'M', 'N', 'O'];
    expect(Math.max(...labels([{ values: [10, 20, 30, 900], categories: names.slice(0, 3) }]))).toBeLessThan(100);
    const errBars = [{ dir: 'y', barType: 'both', plus: [1, 1, 1, 1, 1], minus: [1, 1, 1, 1, 1], noEndCap: true, color: '000000' }];
    const percent = labels([
      { values: [10, 20, 30, 40, 50], categories: names, extra: { errBars } }, { values: [50, 40, 30, 20, 10], categories: names },
    ], [{}, { grouping: 'percentStacked' }]);
    expect(Math.max(...percent)).toBeLessThanOrEqual(100);
    expect(Math.min(...percent)).toBe(0);
  });

  it('count the categories of the second pair where it has more', () => {
    const categories = ['K', 'L', 'M', 'N', 'O'];
    const errBars = [{ dir: 'y', barType: 'both', plus: [5, 5, 5, 5, 5], minus: [5, 5, 5, 5, 5], noEndCap: true, color: '123456' }];
    const { of, strokes, texts } = draw([{ values: THREE }], [
      { values: [10, 20, 30, 40, 90], categories, extra: { errBars } }, { values: [10, 20, 30, 40, 900], categories, color: 'AA0000' },
    ], {
      groups: [{}, { grouping: 'stacked' }], value: { min: null, max: null, formatCode: '0"s"' },
      chart: { barGroupDecorations: [{ groupIndex: 1, seriesLines: [{ color: '654321' }] }] },
    });
    expect(Math.max(...texts.filter(({ text }) => text.endsWith('s')).map(({ text }) => parseFloat(text)))).toBeGreaterThanOrEqual(990);
    const bars = of(SECOND);
    expect(bars).toHaveLength(5);
    const last = middle(bars[4]);
    expect(strokes.some(path => path.length === 2 && path.every(({ x }) => Math.abs(x - last) < 0.6))).toBe(true);
    expect(strokes.some(path => Math.abs(path[0]?.x - bars[3].x - bars[3].w) < 0.6 && Math.abs(path[1]?.x - bars[4].x) < 0.6)).toBe(true);
  });

  it('are centered on the ticks under midCat and cut at the plot', () => {
    const { of, clips } = draw([{ values: THREE }], [{ values: FAR }], { value: { crossBetween: 'midCat' } });
    const [a, b, c] = of(SECOND).map(middle);
    expect(b).toBeCloseTo(middle(of(FIRST)[1]), 6);
    expect(c - a).toBeCloseTo(1.5 * (middle(of(FIRST)[2]) - middle(of(FIRST)[0])), 6);
    expect(clips[3]).toBeGreaterThan(clips[0]);
  });

  it('carry their error bars and trendline', () => {
    const { of, strokes } = draw([{ values: [2, 3, 1, 2, 2], categories: ['A', 'B', 'C', 'D', 'E'] }], [{
      values: FAR, categories: ['K', 'L', 'M'],
      extra: {
        errBars: [{ dir: 'y', barType: 'both', plus: [5, 5, 5], minus: [5, 5, 5], noEndCap: true, color: '000000' }],
        trendLines: [{ trendlineType: 'linear', lineColor: '000000' }],
      },
    }], { chart: { categories: ['A', 'B', 'C', 'D', 'E'] } });
    const centers = of(SECOND).map(middle);
    for (const center of centers) {
      expect(strokes.some(path => path.length === 2 && path.every(({ x }) => Math.abs(x - center) < 1e-6))).toBe(true);
    }
    const forward = draw([{ values: THREE }], [{ values: FAR, extra: { trendLines: [{ trendlineType: 'linear', forward: 1 }] } }]);
    const [a, b] = forward.of(SECOND);
    expect((b.x - a.x) / a.w).toBeCloseTo(2.5, 6);
    expect(b.x - a.x).toBeCloseTo(0.75 * (forward.of(FIRST)[1].x - forward.of(FIRST)[0].x), 6);
    expect(strokes.some(path => Math.abs(path[0]?.x - centers[0]) < 1e-6 && Math.abs(path.at(-1)!.x - centers[2]) < 1e-6)).toBe(true);
  });
});
