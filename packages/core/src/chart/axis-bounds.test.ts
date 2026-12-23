// Points beyond an authored range of the value axis (PowerPoint control exports).
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';

interface Box { x0: number; y0: number; x1: number; y1: number }
interface Mark { op: 'stroke' | 'marker'; color: string; box: Box; clip: Box }
interface Text { text: string; x: number; y: number }

/** Every stroke and marker as its box after clipping, and every text. */
function render(chart: ChartModel): { marks: Mark[]; texts: Text[] } {
  const marks: Mark[] = [];
  const texts: Text[] = [];
  const all: Box = { x0: -1e9, y0: -1e9, x1: 1e9, y1: 1e9 };
  const meet = (a: Box, b: Box): Box => ({
    x0: Math.max(a.x0, b.x0), y0: Math.max(a.y0, b.y0), x1: Math.min(a.x1, b.x1), y1: Math.min(a.y1, b.y1),
  });
  let points: [number, number][] = [];
  let arcs = false;
  let clip = all;
  const stack: Box[] = [];
  const state: Record<string, unknown> = {
    font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000', lineWidth: 1, globalAlpha: 1,
  };
  const paint = (style: string) => (): void => {
    if (points.length === 0) return;
    const xs = points.map(([x]) => x), ys = points.map(([, y]) => y);
    marks.push({
      op: arcs ? 'marker' : 'stroke',
      color: String(state[style]).toUpperCase().replace('#', ''),
      box: meet(clip, { x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) }),
      clip,
    });
  };
  const add = (x: number, y: number): void => { points.push([x, y]); };
  const calls: Record<string, (...args: never[]) => unknown> = {
    measureText: (text: string) => ({ width: text.length * 6 }),
    save: () => { stack.push(clip); },
    restore: () => { clip = stack.pop() ?? all; },
    beginPath: () => { points = []; arcs = false; },
    arc: (x: number, y: number) => { arcs = true; add(x, y); },
    moveTo: add,
    lineTo: add,
    bezierCurveTo: (_a: number, _b: number, _c: number, _d: number, x: number, y: number) => add(x, y),
    rect: (x: number, y: number, w: number, h: number) => { add(x, y); add(x + w, y + h); },
    clip: () => {
      const [[x0, y0], [x1, y1]] = points;
      clip = meet(clip, { x0, y0, x1, y1 });
    },
    fill: () => { if (arcs) paint('fillStyle')(); },
    stroke: paint('strokeStyle'),
    fillText: (text: string, x: number, y: number) => { texts.push({ text, x, y }); },
    getLineDash: () => [],
  };
  const ctx = new Proxy(state, {
    get: (target, key: string) => key in target ? target[key] : calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  });
  renderChart(ctx as unknown as CanvasRenderingContext2D, chart, { x: 0, y: 0, w: 400, h: 300 }, 1);
  return { marks, texts };
}

const COLOR = 'AA0001', ERROR = 'BB0001', TREND = 'CC0001';
const VALUES = [40, 95, 50, 17, 60];
const labels = { showVal: true, showCatName: false, showSerName: false, showPercent: false };
const errBars = [{
  dir: 'y', barType: 'both', plus: VALUES.map(() => 25), minus: VALUES.map(() => 25), color: ERROR,
}];
const trendLines = [{ trendlineType: 'linear', lineColor: TREND, forward: 2 }];
const series = (extra: Partial<ChartSeries> = {}): ChartSeries => ({
  name: 'S', values: VALUES, color: COLOR, showMarker: true, ...extra,
} as unknown as ChartSeries);
const chart = (chartType: string, members: ChartSeries[], extra: Partial<ChartModel> = {}): ChartModel => ({
  chartType, title: null, categories: ['1', '2', '3', '4', '5'], series: members, showDataLabels: false,
  valMin: 20, valMax: 80, subtotalIndices: [], showLegend: false, ...extra,
} as unknown as ChartModel);
const columns = { name: 'C', seriesType: 'bar', values: [40, 50, 60, 50, 40], color: '0000AA' } as unknown as ChartSeries;
const area = { ...columns, seriesType: 'area' } as ChartSeries;
const GROUPS = ['bar', 'line'].map((kind, seriesStart) => ({
  kind, seriesStart, seriesCount: 1, categoryAxis: 'primary', valueAxis: 'primary', seriesAxis: 'none',
  grouping: kind === 'bar' ? 'clustered' : 'standard', ...(kind === 'bar' ? { barDirection: 'col' } : {}),
})) as unknown as ChartModel['plotGroups'];
const FAMILIES: Record<string, (extra?: Partial<ChartSeries>, model?: Partial<ChartModel>) => ChartModel> = {
  line: (extra, model) => chart('line', [series(extra)], model),
  'line over columns': (extra, model) =>
    chart('clusteredBar', [columns, series({ seriesType: 'line', ...extra })], { plotGroups: GROUPS, ...model }),
  'line over an area': (extra, model) =>
    chart('area', [area, series({ seriesType: 'line', ...extra })], model),
  scatter: (extra, model) => chart('scatter', [series(extra)], { scatterStyle: 'lineMarker', ...model }),
};
/** Top and bottom of the plot, from the labels of the bounds. */
const plot = (texts: Text[]): [number, number] =>
  ['80', '20'].map(tick => texts.find(({ text }) => text === tick)!.y) as [number, number];

describe.each(Object.keys(FAMILIES))('points beyond the axis range: %s', name => {
  const scene = FAMILIES[name];

  it('cuts the line, its error bars and its trendline at the plot edge', () => {
    const { marks, texts } = render(scene({ errBars, trendLines } as unknown as Partial<ChartSeries>));
    const [top, bottom] = plot(texts);
    for (const color of [COLOR, ERROR, TREND]) {
      const strokes = marks.filter(mark => mark.op === 'stroke' && mark.color === color);
      expect(strokes.length, color).toBeGreaterThan(0);
      for (const { box } of strokes.filter(({ box: { y0, y1 } }) => y0 <= y1)) {
        expect(box.y0, color).toBeGreaterThanOrEqual(top - 0.01);
        expect(box.y1, color).toBeLessThanOrEqual(bottom + 0.01);
      }
    }
    // The trendline runs two periods past the last point, not out of the chart.
    expect(Math.max(...marks.filter(({ color }) => color === TREND).map(({ box }) => box.x1))).toBeLessThan(400);
  });

  it('draws the markers in the range whole and leaves the others out', () => {
    const { marks, texts } = render(scene());
    const [top, bottom] = plot(texts);
    const markers = marks.filter(({ op, color }) => op === 'marker' && color === COLOR);
    expect(markers).toHaveLength(3);
    const atBounds = render(scene({ values: [20, 80, 80, 20, 50] }))
      .marks.filter(({ op, color }) => op === 'marker' && color === COLOR);
    expect(atBounds.map(({ box }) => box.y0)).toEqual([bottom, top, top, bottom, (top + bottom) / 2]
      .map(y => expect.closeTo(y, 3)));
  });

  it('stands a label beside its point, beyond the plot inside the chart frame', () => {
    const { texts } = render(scene({ seriesDataLabels: labels } as unknown as Partial<ChartSeries>));
    const [top, bottom] = plot(texts);
    const at = (value: number): number => bottom + (20 - value) / 60 * (bottom - top);
    const label = texts.find(({ text }) => text === '17')!;
    expect(label.y).toBeGreaterThan(bottom);
    expect(label.y).toBeCloseTo(at(17), 3);
  });
});

it('cuts bubbles at the plot edge on both axes', () => {
  const { marks, texts } = render(chart('bubble', [series({
    values: [85, 78, 25, 50], categories: ['1', '2', '3', '4'], bubbleSizes: [4, 4, 4, 4],
  } as unknown as Partial<ChartSeries>)], { bubbleScale: 100, catAxisMin: 1, catAxisMax: 4 }));
  const [top, bottom] = plot(texts);
  const bubbles = marks.filter(({ op, color }) => op === 'marker' && color === COLOR);
  expect(bubbles).toHaveLength(4);
  for (const { clip } of bubbles) {
    expect([clip.y0, clip.y1]).toEqual([expect.closeTo(top, 3), expect.closeTo(bottom, 3)]);
    expect(clip.x1 - clip.x0).toBeLessThan(400);
  }
});

it.each([
  ['stacked', 115, 20],
  ['percentStacked', 35, 10],
])('places the error bars of %s lines over columns at the plotted value', (grouping, end, size) => {
  const percent = grouping === 'percentStacked';
  const lines = percent ? [50, 150] : [50, 45];
  const amount = [20, 20, 20, 20, 20];
  const members = [columns, ...lines.map((value, index) => series({
    seriesType: 'line', values: VALUES.map(() => value), lineGroupIndex: 0,
    ...(index === (percent ? 0 : 1)
      ? { errBars: [{ dir: 'y', barType: 'both', plus: amount, minus: amount, color: ERROR }] } : {}),
  } as unknown as Partial<ChartSeries>))];
  const groups = [
    { ...GROUPS![0], ...(percent ? { grouping } : {}) },
    { ...GROUPS![1], seriesCount: 2, grouping },
  ];
  const { marks, texts } = render(chart(percent ? 'stackedBarPct' : 'clusteredBar', members, {
    plotGroups: groups, valMin: undefined, valMax: undefined,
  } as unknown as Partial<ChartModel>));
  const y = (value: number): number => texts.find(({ text }) => text === (percent ? `${value}%` : String(value)))!.y;
  const unit = (y(0) - y(20)) / 20;
  const ends = marks.filter(({ color }) => color === ERROR).flatMap(({ box }) => [box.y0, box.y1]);
  expect((y(0) - Math.min(...ends)) / unit).toBeCloseTo(end, 3);
  expect((Math.max(...ends) - Math.min(...ends)) / unit).toBeCloseTo(2 * size, 3);
});

it('draws the error bars of an area behind columns and fits the axis to them', () => {
  const area = series({
    seriesType: 'area', values: [70, 80, 90, 80, 70], areaGroupIndex: 0,
    errBars: [{ dir: 'y', barType: 'both', plus: [30, 30, 30, 30, 30], minus: [30, 30, 30, 30, 30], color: ERROR }],
  } as unknown as Partial<ChartSeries>);
  const { marks, texts } = render(chart('clusteredBar', [columns, area], {
    plotGroups: [GROUPS![0], { ...GROUPS![1], kind: 'area' }], valMin: undefined, valMax: undefined,
  } as unknown as Partial<ChartModel>));
  const y = (value: number): number => texts.find(({ text }) => text === String(value))!.y;
  const ends = marks.filter(({ color }) => color === ERROR).map(({ box }) => box.y0);
  expect((y(0) - Math.min(...ends)) / ((y(0) - y(20)) / 20)).toBeCloseTo(120, 3);
});

describe('labels beyond the axis range (§21.2.2.180)', () => {
  const RAW = [40, 95, 50, 16, 60];
  const labelled = (type: string, values: number[][], position?: string, extra: Partial<ChartModel> = {}): Text[] =>
    render(chart(type, values.map(list => series({
      values: list, showMarker: false, seriesDataLabels: { ...labels, ...(position ? { position } : {}) },
    } as unknown as Partial<ChartSeries>)), { chartType: type, ...extra } as Partial<ChartModel>)).texts;
  // Ticks of the value axis stand left of x 40.
  const shown = (texts: Text[], values: number[]): number[] =>
    values.filter(value => texts.some(({ text, x }) => text === String(value) && x > 40));
  const hide = { showDataLabelsOverMax: false } as Partial<ChartModel>;

  it.each([
    ['clusteredBar', 'outEnd', [40, 50, 60]],
    ['clusteredBar', 'inEnd', [40, 50, 60]],
    ['clusteredBar', 'ctr', [40, 95, 50, 60]],
    ['clusteredBar', 'inBase', [40, 95, 50, 60]],
    ['line', 'r', [40, 50, 60]],
    ['area', undefined, [40, 50, 60]],
    ['scatter', 'r', [40, 50, 60]],
  ])('hides them in %s charts at %s when the element is false', (type, position, expected) => {
    expect(shown(labelled(type, [RAW], position, hide), RAW)).toEqual(expected);
    expect(shown(labelled(type, [RAW], position), RAW)).toEqual(RAW);
  });

  it.each([
    'clusteredBar', 'stackedBar', 'stackedBarPct', 'clusteredBarH', 'stackedBarH', 'stackedBarHPct',
  ])('labels a zero but not a blank cell: %s', type => {
    const cell = (value: number | null) => render(chart(type, [[40, 50], [value, 60]].map((values, index) => series({
      name: `S${index}`, values, seriesDataLabels: { ...labels, showVal: false, showSerName: true, position: 'ctr' },
    } as unknown as Partial<ChartSeries>)), { valMin: 0, valMax: undefined, categories: ['1', '2'] } as unknown as Partial<ChartModel>))
      .texts.filter(({ text }) => text === 'S1').length;
    expect([cell(0), cell(null)]).toEqual([2, 1]);
  });

  it.each([
    ['ctr', [25]],
    ['inEnd', []],
    ['inBase', [25, 41, 31, 61]],
  ])('places the %s label of a stacked segment by its uncut end', (position, expected) => {
    const over = [60, 70, 75, 79, 85], more = [25, 41, 31, 61, 21];
    const texts = labelled('stackedBar', [over, more], position, { ...hide, valMin: 0 });
    expect(shown(texts, more)).toEqual(expected);
  });

  it('centres the label between the edge the bar enters at and its uncut end', () => {
    const texts = labelled('clusteredBar', [RAW], 'ctr');
    const [top, bottom] = plot(texts);
    const at = (value: number): number => bottom + (top - bottom) * (value - 20) / 60;
    const label = texts.find(({ text }) => text === '95')!;
    expect(label.y).toBeCloseTo(at((20 + 95) / 2), 3);
  });

  it('centres the label of a stacked segment that starts below the minimum in its part above it', () => {
    const texts = labelled('stackedBar', [[10, 10, 10, 10, 10], [31, 31, 31, 31, 31]], 'ctr', hide);
    const [top, bottom] = plot(texts);
    const label = texts.find(({ text }) => text === '31')!;
    expect(label.y).toBeCloseTo(bottom + (top - bottom) * ((20 + 41) / 2 - 20) / 60, 3);
    expect(shown(texts, [10])).toEqual([]);
  });

  it.each(['ctr', 'inEnd'])('centres the %s labels of halved outer columns on the edge of the plot', position => {
    const { texts, marks } = render(chart('clusteredBar', [series({
      values: [41, 52, 63], errBars, seriesDataLabels: { ...labels, position },
    } as unknown as Partial<ChartSeries>)], {
      categories: ['1', '2', '3'], valMin: 0, catAxisCrossBetween: 'midCat',
    } as unknown as Partial<ChartModel>));
    const { clip } = marks.find(({ color }) => color === ERROR)!;
    const at = (text: string): number => texts.find(label => label.text === text)!.x;
    // As in PDFs of Word, for the labels at the end inside, outside and in the middle.
    expect([at('41'), at('63')]).toEqual([clip.x0, clip.x1]);
  });

  it('compares the labels of a stock chart with the axis of their series', () => {
    const values = [[62, 63, 64], [66, 67, 68], [51, 52, 53], [57, 58, 59]];
    const members = values.map((list, index) => series({
      values: list, ...(index === 3 ? { useSecondaryAxis: true, seriesDataLabels: labels } : {}),
    } as unknown as Partial<ChartSeries>));
    const texts = render(chart('stock', members, {
      ...hide, categories: ['1', '2', '3'], secondaryValAxis: { min: 0, max: 58 },
    } as unknown as Partial<ChartModel>)).texts;
    expect(shown(texts, values[3])).toEqual([57, 58]);
  });

  it('applies the rule along horizontal bars', () => {
    const range = { valMin: 0 };
    expect(shown(labelled('clusteredBarH', [RAW], 'outEnd', { ...hide, ...range }), RAW)).toEqual([40, 50, 16, 60]);
    expect(shown(labelled('clusteredBarH', [RAW], 'outEnd', range), RAW)).toEqual(RAW);
  });

  it.each(['line', 'scatter', 'stock'])('stands beside its marker at the plot edges of %s charts', type => {
    const values = [80, 20, 80, 20];
    const members = [series({
      values, markerSymbol: 'circle', markerSize: 5, seriesDataLabels: { ...labels, fontSizeHpt: 700 },
      dataLabelOverrides: ['t', 'b', 'r', 'l'].map((position, idx) => ({ idx, text: position, position })),
    } as unknown as Partial<ChartSeries>)];
    const { marks, texts } = render(chart(type, members, {
      categories: ['1', '2', '3', '4'], ...(type === 'stock' ? {} : { catAxisCrossBetween: 'midCat' }),
    } as unknown as Partial<ChartModel>));
    const dots = marks.filter(({ op }) => op === 'marker').map(({ box }) => ({ x: box.x0, y: box.y0 }));
    const label = (index: number): Text => texts.find(({ text }) => text === 'tbrl'[index])!;
    // A text is anchored at the edge that faces its marker, 2.5 px in radius.
    expect(dots[0].y - label(0).y).toBeGreaterThan(2.5);
    expect(label(1).y - dots[1].y).toBeGreaterThan(2.5);
    expect(label(2).x - dots[2].x).toBeGreaterThan(2.5);
    expect(dots[3].x - label(3).x).toBeGreaterThan(2.5);
  });

  it.each([false, true])('keeps the measured space above the plot (secondary axis: %s)', useSecondaryAxis => {
    const members = [series(), series({ values: [1, 2, 3, 4, 8], useSecondaryAxis } as unknown as Partial<ChartSeries>)];
    const top = (size: number): number => plot(render(chart('line', members, {
      valAxisFontSizeHpt: size, ...(useSecondaryAxis ? { secondaryValAxis: { min: 0, max: 8 } } : {}),
    } as unknown as Partial<ChartModel>)).texts)[0];
    // 11 pt, or half a label line and 5 pt.
    expect([top(700), top(1000), top(1400)]).toEqual([11, 11, 12]);
  });

  it('hides a label below the minimum of a negative axis', () => {
    const values = [-40, -95, -50, -5, -60];
    const range = { ...hide, valMin: -80, valMax: -20 };
    expect(shown(labelled('clusteredBar', [values], 'outEnd', range), values)).toEqual([-40, -50, -60]);
  });
});

describe('unit of a horizontal axis with labels', () => {
  const auto = { valMin: null, valMax: null } as Partial<ChartModel>;
  const secondary = (formatCode: string) => ({
    ...auto, secondaryCatAxis: { formatCode, hidden: false, position: 't' },
    secondaryValAxis: { hidden: false, position: 'r' },
  });
  it.each([
    ['horizontal bars', (formatCode: string) => chart('clusteredBarH', [series()], { ...auto, valAxisFormatCode: formatCode })],
    ['the X axis of a scatter chart', (formatCode: string) => chart('scatter', [series({
      categories: ['0', '20', '45', '70', '95'],
    })], { ...auto, catAxisFormatCode: formatCode })],
    ['the second X axis of a scatter chart', (formatCode: string) => chart('scatter', [
      series({ categories: ['1', '2', '3', '4', '5'] }),
      series({ categories: ['0', '20', '45', '70', '95'], useSecondaryAxis: true }),
    ], secondary(formatCode) as unknown as Partial<ChartModel>)],
  ])('depends on the width of the labels of %s', (_name, make) => {
    const ticks = (formatCode: string, pattern: RegExp): Text[] => render(make(formatCode)).texts
      .filter(({ text }) => pattern.test(text)).sort((a, b) => a.x - b.x);
    const narrow = ticks('0"x"', /^\d+x$/), wide = ticks('0.00000000"x"', /^\d+\.0{8}x$/);
    expect(narrow.map(({ text }) => parseFloat(text))).toEqual([0, 20, 40, 60, 80, 100]);
    expect(wide.map(({ text }) => parseFloat(text))).toEqual([0, 50, 100]);
    // The labels are centred on their ticks.
    expect(wide[2].x - wide[1].x).toBeGreaterThanOrEqual(wide[2].text.length * 6);
  });

  // Excel keeps the unit of the same chart with short names.
  it('does not depend on the length of the category names', () => {
    const ticks = (categories: string[]): Text[] => render(chart('clusteredBarH', [series()], {
      ...auto, categories, valAxisFormatCode: '0"x"',
    })).texts.filter(({ text }) => /^\d+x$/.test(text)).sort((a, b) => a.x - b.x);
    const short = ticks(['A', 'B', 'C', 'D', 'E']);
    const long = ticks(['A long name of a category', 'B', 'C', 'D', 'E']);
    expect(long[1].x - long[0].x).toBeLessThan((short[1].x - short[0].x) * 0.8);
    expect(long.map(({ text }) => text)).toEqual(short.map(({ text }) => text));
  });

  it('keeps the labels apart in a narrow plot whose place the file states', () => {
    const { texts } = render(chart('clusteredBarH', [series({ values: [3400000, 1200000, 900000, 2100000, 600000] })], {
      ...auto, valAxisFormatCode: '#,##0',
      plotAreaManualLayout: { layoutTarget: 'inner', xMode: 'edge', yMode: 'edge', x: 0.3, y: 0.1, w: 0.5, h: 0.7 },
    } as Partial<ChartModel>));
    const labels = texts.filter(({ text }) => /^(0|[\d,]+000)$/.test(text)).sort((a, b) => a.x - b.x);
    expect(labels.length).toBeGreaterThan(1);
    // The labels are centred on their ticks, 6 px per character.
    for (let i = 1; i < labels.length; i++) {
      expect(labels[i].x - labels[i - 1].x).toBeGreaterThanOrEqual((labels[i].text.length + labels[i - 1].text.length) * 3);
    }
  });
});
