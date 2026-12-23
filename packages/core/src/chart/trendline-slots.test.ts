// Slots that trendline periods add to category axes (PowerPoint control exports
// chart-2332-trend and chart-2332-trend2).
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { categorySlots, trendlineSlots } from './category-slots.js';
import { planDateCategoryAxis } from './date-axis.js';
import { renderChart } from './renderer.js';
import { valueAxisPlacement } from './shared/axis.js';
import { secondaryCategoryScale } from './shared/secondary-axis.js';

type Trend = Partial<NonNullable<ChartSeries['trendLines']>[number]>;
interface Point { x: number; y: number }
const TREND = 'CC0001', TICK = '00CC01';
const VALUES = [30, 45, 60, 25, 70];
const NAMES = ['A', 'B', 'C', 'D', 'E'];

const series = (trend: Trend | null, extra: Partial<ChartSeries> = {}): ChartSeries => ({
  name: 'S', values: VALUES, color: '0000AA', showMarker: false,
  ...(trend ? { trendLines: [{ trendlineType: 'linear', lineColor: TREND, ...trend }] } : {}), ...extra,
} as unknown as ChartSeries);
const chart = (chartType: string, members: ChartSeries[], extra: object = {}): ChartModel => ({
  chartType, title: null, categories: NAMES, series: members, showDataLabels: false, showLegend: false,
  valMin: 0, valMax: 80, subtotalIndices: [], catAxisMajorTickMark: 'out', catAxisLineColor: TICK, catAxisLineWidthEmu: 9525,
  ...extra,
} as unknown as ChartModel);

/** Trendlines, category ticks and texts of a chart. */
function render(model: ChartModel): { trends: Point[][]; ticks: number[]; at: (text: string) => Point; texts: string[]; ops: string[] } {
  const ops: string[] = [];
  const near = (...values: number[]): string => values.map(value => value.toFixed(3)).join(' ');
  const strokes: { color: string; points: Point[] }[] = [];
  const texts: (Point & { text: string })[] = [];
  let points: Point[] = [];
  const add = (x: number, y: number): void => { points.push({ x, y }); };
  const state: Record<string, unknown> = { font: '10px sans-serif', lineWidth: 1, strokeStyle: '#000' };
  const calls: Record<string, unknown> = {
    measureText: (text: string) => ({ width: text.length * 5 }), getLineDash: () => [],
    beginPath: () => { points = []; }, moveTo: add, lineTo: add,
    stroke: () => { strokes.push({ color: String(state.strokeStyle).toUpperCase(), points });
      if (String(state.strokeStyle).toUpperCase() !== `#${TREND}`) ops.push(`${state.strokeStyle} ${points.map(({ x, y }) => near(x, y)).join(' ')}`);
    },
    fillRect: (...box: number[]) => { ops.push(`box ${near(...box)}`); },
    strokeRect: (...box: number[]) => { ops.push(`frame ${near(...box)}`); },
    fillText: (text: string, x: number, y: number) => { texts.push({ text, x, y }); if (text) ops.push(`${text} ${near(x, y)}`); },
  };
  const ctx = new Proxy(state, {
    get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  });
  renderChart(ctx as unknown as CanvasRenderingContext2D, model, { x: 0, y: 0, w: 480, h: 320 }, 1);
  return {
    trends: strokes.filter(({ color }) => color === `#${TREND}`).map(stroke => stroke.points),
    ticks: strokes.filter(({ color, points: [a, b] }) => color === `#${TICK}` && a.x === b.x).map(stroke => stroke.points[0].x),
    at: text => texts.find(entry => entry.text === text)!,
    texts: texts.map(entry => entry.text),
    ops,
  };
}

const FAMILIES = ['line', 'area', 'clusteredBar', 'stock'];
const slotWidth = (picture: ReturnType<typeof render>): number => picture.at('B').x - picture.at('A').x;

describe('trendlineSlots', () => {
  const after = (forward: number, between = 'between'): number =>
    trendlineSlots(chart('line', [series({ forward })], { catAxisCrossBetween: between })).after;
  const before = (backward: number, between = 'between'): number =>
    trendlineSlots(chart('line', [series({ backward })], { catAxisCrossBetween: between })).before;

  it('adds the slots that hold the end of the line', () => {
    expect([0.4, 0.5, 0.6, 1, 1.4, 1.5, 1.6, 2].map(f => after(f))).toEqual([0, 0, 1, 1, 1, 1, 2, 2]);
    expect([0.5, 1, 1.5].map(f => after(f, 'midCat'))).toEqual([0, 1, 1]);
    expect([0.6, 1, 1.5, 2, 3].map(b => before(b))).toEqual([0, 1, 1, 2, 3]);
    expect([0.5, 1, 1.5].map(b => before(b, 'midCat'))).toEqual([0, 1, 1]);
  });

  it('takes the longest period of all series and none of a moving average', () => {
    const lines = [series({ forward: 1, backward: 2 }), series({ forward: 3 })];
    expect(trendlineSlots(chart('line', lines))).toEqual({ before: 2, after: 3 });
    expect(trendlineSlots(chart('line', [series({ trendlineType: 'movingAvg', forward: 2 })])))
      .toEqual({ before: 0, after: 0 });
  });

  it('extends only the visible secondary category axis for a series bound to it', () => {
    const axis = { hidden: false, min: null, max: null };
    const combo = chart('clusteredBar', [series(null), series({ forward: 2 })], {
      plotGroups: [
        { kind: 'bar', seriesStart: 0, seriesCount: 1, categoryAxis: 'primary', valueAxis: 'primary', seriesAxis: 'none' },
        { kind: 'line', seriesStart: 1, seriesCount: 1, categoryAxis: 'secondary', valueAxis: 'secondary', seriesAxis: 'none' },
      ],
      secondaryCatAxis: axis, secondaryValAxis: axis,
    });
    expect(trendlineSlots(combo)).toEqual({ before: 0, after: 0 });
    const scale = secondaryCategoryScale(5, combo.secondaryCatAxis!, combo.secondaryValAxis!, combo);
    expect([scale.slotCount, scale.tickCount]).toEqual([7, 8]);
    expect(scale.center(4)).toBeCloseTo(4.5 / 7, 9);
    expect([scale.tick(0), scale.tick(7)].map(tick => tick.toFixed(9))).toEqual(['0.000000000', '1.000000000']);
    // With its axis deleted, the line extends the axis of the columns.
    const shared = { ...combo, secondaryCatAxis: { ...axis, hidden: true } } as unknown as ChartModel;
    expect(trendlineSlots(shared)).toEqual({ before: 0, after: 2 });
  });

  it('takes no slots from trendlines of points with numeric x values', () => {
    const axis = { hidden: false, min: null, max: null };
    const combo = chart('clusteredBar', [series(null), series({ forward: 3, backward: 2 }, { seriesType: 'scatter' })], {
      plotGroups: ['bar', 'scatter'].map((kind, index) => ({
        kind, seriesStart: index, seriesCount: 1, seriesAxis: 'none',
        categoryAxis: index ? 'secondary' : 'primary', valueAxis: index ? 'secondary' : 'primary',
      })),
      secondaryCatAxis: axis, secondaryValAxis: axis,
    });
    expect(trendlineSlots(combo)).toEqual({ before: 0, after: 0 });
  });

  it('bounds a broken period', () => {
    const count = (forward: number): number => categorySlots(chart('line', [series({ forward })]), 5).count;
    expect(count(1e12)).toBe(517);
    expect(categorySlots(chart('line', [series({ backward: 1e12 })]), 5)).toEqual({ before: 512, count: 517 });
    expect(after(Number.NaN)).toBe(0);
    expect(after(-3)).toBe(0);
  });
});

describe('the category axis with trendline periods', () => {
  it.each(FAMILIES)('gives a %s chart empty slots around its categories', type => {
    const plain = render(chart(type, [series({})]));
    const longer = render(chart(type, [series({ forward: 2, backward: 1 })]));
    const slot = slotWidth(longer);
    expect(slot).toBeCloseTo(slotWidth(plain) * 5 / 8, 6);
    expect(longer.at('E').x - longer.at('A').x).toBeCloseTo(4 * slot, 6);
    // The whole line stands in the plot: from one slot before A to two after E.
    const [[start, end]] = longer.trends;
    expect(start.x).toBeCloseTo(longer.at('A').x - slot, 6);
    expect(end.x).toBeCloseTo(longer.at('E').x + 2 * slot, 6);
    expect(longer.ticks).toHaveLength(8);
    expect(longer.ticks[0]).toBeCloseTo(longer.at('A').x - slot / 2, 6);
    expect(longer.texts.filter(text => NAMES.includes(text))).toEqual(NAMES);
  });

  it.each(['line', 'area', 'clusteredBar'])('puts the slots of a %s chart on the ticks for midCat', type => {
    const picture = render(chart(type, [series({ forward: 2 })], { catAxisCrossBetween: 'midCat' }));
    expect(picture.ticks).toHaveLength(7);
    expect(picture.at('A').x).toBeCloseTo(picture.ticks[0], 6);
    expect(picture.trends[0].at(-1)!.x).toBeCloseTo(picture.ticks[6], 6);
  });

  it('runs the slots along horizontal bars', () => {
    const picture = render(chart('clusteredBarH', [series({ forward: 2, backward: 1 })]));
    const slot = picture.at('A').y - picture.at('B').y;
    const [[start, end]] = picture.trends;
    expect(start.y).toBeCloseTo(picture.at('A').y + slot, 6);
    expect(end.y).toBeCloseTo(picture.at('E').y - 2 * slot, 6);
  });

  it('marks ticks and gridlines from category 1 on', () => {
    const trend = { forward: 1, backward: 2 };
    const at = (extra: object, type = 'clusteredBar'): number[] =>
      render(chart(type, [series(trend)], { catAxisMajorTickMark: 'out', ...extra })).ticks;
    const plain = render(chart('clusteredBar', [series(trend)]));
    const start = plain.at('A').x - slotWidth(plain) / 2;
    expect(plain.ticks.map(x => (x - start) / slotWidth(plain)).map(Math.round)).toEqual([0, 1, 2, 3, 4, 5, 6]);
    expect(at({ catAxisTickMarkSkip: 2 }).map(x => Math.round((x - start) / slotWidth(plain)))).toEqual([0, 2, 4, 6]);
    expect(at({ catAxisTickMarkSkip: 2 }, 'line')).toHaveLength(4);
    const minor = { catAxisMajorTickMark: 'none', catAxisMinorTickMark: 'out' };
    expect(at(minor)[0]).toBeCloseTo(plain.at('A').x, 6);
    expect(at({ catAxisMajorTickMark: 'none', catAxisMajorGridlines: true, catAxisGridlineColor: TICK }).length).toBeLessThan(8);
  });

  it('mirrors them on a reversed axis', () => {
    const picture = render(chart('line', [series({ forward: 2 })], { catAxisOrientation: 'maxMin' }));
    const slot = picture.at('A').x - picture.at('B').x;
    expect(slot).toBeGreaterThan(0);
    expect(picture.trends[0][1].x).toBeCloseTo(picture.at('E').x - 2 * slot, 6);
    expect(picture.ticks).toHaveLength(8);
  });

  it('keeps the line of clustered bars on their own column', () => {
    const picture = render(chart('clusteredBar', [series({ forward: 1 }), series({ forward: 1 })]));
    const [first, second] = picture.trends;
    expect(second[0].x - first[0].x).toBeGreaterThan(5);
    expect(second[1].x - first[1].x).toBeCloseTo(second[0].x - first[0].x, 6);
    expect((first[0].x + second[0].x) / 2).toBeCloseTo(picture.at('A').x, 6);
  });

  // Periods lay a chart out like the same number of empty categories.
  const line = { color: '777777', widthEmu: 9525 };
  const upDownBars = { gapWidthPercent: 100, up: { fillColor: '00AA00' }, down: { fillColor: 'AA0000' } };
  const DECORATED = {
    catAxisMajorGridlines: true, catAxisMinorTickMark: 'out', valAxisCrosses: 'min', showDataLabels: true, stockUpDownBars: true,
    lineGroupDecorations: [{ groupIndex: 0, dropLines: line, hiLowLines: line, upDownBars }],
    areaGroupDecorations: [{ groupIndex: 0, dropLines: line }],
  };
  const LEVELS = [NAMES, ['X', '', '', 'Y', '']];
  const TABLE = { showHorizontalBorder: true, showVerticalBorder: true, showOutline: true, showKeys: false };
  it.each(FAMILIES.concat('clusteredBarH').flatMap(type => [
    [type, 'decorated', DECORATED], [type, 'midCat', { ...DECORATED, catAxisCrossBetween: 'midCat' }],
    [type, 'reversed', { ...DECORATED, catAxisOrientation: 'maxMin' }],
    [type, 'long midCat names', { valAxisCrosses: 'min', catAxisCrossBetween: 'midCat', categories: NAMES.map(name => `${name} longer category name`) }],
    [type, 'long names', { valAxisCrosses: 'min', categories: NAMES.map(name => `${name} longer category name`) }],
    ...(type === 'clusteredBar' ? [[type, 'levels', { valAxisCrosses: 'min', categoryLevels: LEVELS }]] : []),
    ...(type === 'clusteredBarH' ? [] : [[type, 'table', { valAxisCrosses: 'min', dataTable: TABLE }], [type, 'reversed table', { valAxisCrosses: 'min', dataTable: TABLE, catAxisOrientation: 'maxMin' }]]),
  ]) as [string, string, object][])('lays a %s chart out as with empty categories: %s', (type, _name, extra) => {
    // An empty name behind the categories would widen the last outer group.
    const levels = (extra as { categoryLevels?: string[][] }).categoryLevels;
    const values = [[40, 55, 70, 45, 75], [20, 30, 40, 15, 50], VALUES];
    const lines = (trend: Trend | null, pad: (list: number[]) => (number | null)[]): ChartSeries[] =>
      values.map((list, index) => series(index === 2 ? trend : null, { values: pad(list), color: `0000A${index}` }));
    const names = (extra as { categories?: string[] }).categories ?? NAMES;
    const around = <T,>(list: T[], blank: T): T[] =>
      [blank, blank, ...list, ...(levels ? [] : [blank])];
    const longer = render(chart(type, lines({ forward: levels ? 0 : 1, backward: 2 }, list => list), extra));
    const padded = render(chart(type, lines(null, list => around<number | null>(list, null)), {
      ...extra, categories: around(names, ''), ...(levels ? { categoryLevels: levels.map(level => around(level, '')) } : {}),
    }));
    const only = (some: string[], others: string[]): string[] => some.filter(op => !others.includes(op)
      // An area falls to zero at an empty category; the brackets of levels that
      // fill the axis also paint its ticks.
      && !(type === 'area' && op.startsWith('#0000A')) && !(levels && op.startsWith(`#${TICK}`)));
    expect(longer.ops.length).toBeGreaterThan(20);
    expect(only(longer.ops, padded.ops)).toEqual([]);
    // An empty category also has zeros and drop lines without height; besides
    // them, only what stands before category 1 is left out.
    const left = only(padded.ops, longer.ops).filter(op => !op.startsWith('0 ') && !/^#777777 (\S+ \S+) \1$/.test(op));
    const kind = (color: string): string[] => left.filter(op => op.startsWith(color));
    expect(left).toEqual([...kind('#e0e0e0'), ...kind(`#${TICK}`)]
      .sort((a, b) => left.indexOf(a) - left.indexOf(b)));
    expect(kind('#e0e0e0').length).toBeLessThanOrEqual(2);
    expect(kind(`#${TICK}`)).toHaveLength(levels ? 0 : 2 + (kind('#e0e0e0').length && type.startsWith('clusteredBar') ? 2 : 0));
  });

  it.each(['between', 'midCat'])('lays a visible secondary category axis out alike: %s', crossBetween => {
    const names = NAMES.map(name => `${name} second name`);
    const picture = (trend: Trend | null, categories: string[], values: (number | null)[]): string[] => render(chart('clusteredBar', [
      series(null), series(trend, { values, categories } as Partial<ChartSeries>),
    ], {
      plotGroups: ['bar', 'line'].map((kind, index) => ({
        kind, seriesStart: index, seriesCount: 1, seriesAxis: 'none',
        categoryAxis: index ? 'secondary' : 'primary', valueAxis: index ? 'secondary' : 'primary',
      })),
      secondaryCatAxis: { hidden: false, min: null, max: null, crosses: 'max', majorTickMark: 'out', lineColor: '00CC02', labelAlignment: 'l' },
      secondaryValAxis: { hidden: false, min: 0, max: 80, crosses: 'max', crossBetween },
    })).ops;
    const longer = picture({ forward: 1, backward: 2 }, names, VALUES);
    const padded = picture(null, ['', '', ...names, ''], [null, null, ...VALUES, null]);
    expect(longer.filter(op => !padded.includes(op))).toEqual([]);
    expect(padded.filter(op => !longer.includes(op)).map(op => op.slice(0, 7))).toEqual(['#00CC02', '#00CC02']);
  });

  it('spans all categories, also those without a value', () => {
    const end = render(chart('line', [series({ forward: 1 }, { values: [30, 45, 60, 25, null] })]));
    expect(end.trends[0][1].x).toBeCloseTo(end.at('E').x + slotWidth(end), 6);
    const start = render(chart('line', [series({ backward: 1 }, { values: [null, 45, 60, 25, 70] })]));
    expect(start.trends[0][0].x).toBeCloseTo(start.at('A').x - slotWidth(start), 6);
    for (const trendlineType of ['exp', 'log', 'power', 'poly']) {
      const curve = render(chart('line', [series({ trendlineType, forward: 1 }, { values: [null, 45, 60, 25, null] })]));
      expect(curve.trends[0][0].x).toBeCloseTo(curve.at('A').x, 6);
      expect(curve.trends[0].at(-1)!.x).toBeCloseTo(curve.at('E').x + slotWidth(curve), 6);
    }
  });

  it('counts a blank that is plotted as zero', () => {
    const equation = (dispBlanksAs: string): string | undefined => render(chart('line', [
      series({ dispEq: true }, { values: [30, 45, 60, 25, null] }),
    ], { dispBlanksAs })).texts.find(text => text.startsWith('y ='));
    expect(equation('gap')).toBe('y = 0x + 40');
    expect(equation('zero')).toBe('y = -8x + 56');
  });

  it('gives the data table a column per slot', () => {
    const dataTable = { showHorizontalBorder: true, showVerticalBorder: true, showOutline: true, showKeys: false, lineColor: 'AB0001' };
    const picture = render(chart('clusteredBar', [
      series({ forward: 1, backward: 1 }, { values: [31, 46, 60, 25, 70] }),
    ], { dataTable }));
    const slot = slotWidth(picture);
    expect(picture.at('46').x - picture.at('31').x).toBeCloseTo(slot, 6);
    expect(picture.trends[0][0].x).toBeCloseTo(picture.at('A').x - slot, 6);
  });
});

describe('the value axis beside a backward period', () => {
  const at = (backward: number, extra: object = {}): number =>
    valueAxisPlacement(chart('line', [series({ backward })], extra), NAMES).axis;

  it('stands at the start of category 0 for autoZero', () => {
    expect(at(1)).toBe(0);
    expect(at(2)).toBeCloseTo(1 / 7, 9);
    expect(at(3)).toBeCloseTo(2 / 8, 9);
    expect(at(2, { catAxisCrossBetween: 'midCat' })).toBeCloseTo(1 / 6, 9);
  });

  it('keeps the plot edges for min and max and counts an authored crossing from category 1', () => {
    expect(at(2, { valAxisCrosses: 'min' })).toBe(0);
    expect(at(2, { valAxisCrosses: 'max' })).toBe(1);
    expect(at(1, { valAxisCrossesAt: 1 })).toBeCloseTo(1 / 6, 9);
    expect(at(2, { valAxisCrossesAt: 3 })).toBeCloseTo(4 / 7, 9);
    expect(at(2, { catAxisIsDate: true })).toBe(0);
  });
});

describe('trendlines on a date axis', () => {
  const GAPS = ['45000', '45001', '45003', '45006', '45007'];
  const dated = (type: string, trend: Trend, extra: object = {}): ChartModel =>
    chart(type, [series(trend)], { categories: GAPS, catAxisIsDate: true, catAxisFormatCode: '0', ...extra });

  it.each(FAMILIES)('extends the axis of a %s chart by base units', type => {
    const picture = render(dated(type, { forward: 2, backward: 1 }));
    const day = (picture.at('45007').x - picture.at('45000').x) / 7;
    const [[start, end]] = picture.trends;
    expect(start.x).toBeCloseTo(picture.at('45000').x - day, 6);
    expect(end.x).toBeCloseTo(picture.at('45007').x + 2 * day, 6);
    // The labels of the added days need room, so only their ends are asked for.
    expect(picture.texts).toContain('44999');
  });

  it('fits against the dates, with serials in the equation', () => {
    const { texts } = render(dated('line', { dispEq: true, labelFormatCode: '0.000' }));
    expect(texts.find(text => text.startsWith('y ='))).toBe('y = 2.231x − 100364.812');
  });

  it('spans dates in any order, and draws no singular polynomial', () => {
    const unordered = render(dated('line', { forward: 1 }, { categories: ['45001', '45007', '45000', '45006', '45003'] }));
    expect(unordered.trends[0][1].x).toBeGreaterThan(unordered.at('45007').x);
    // Two distinct months carry a line at most, whatever the number of points.
    const categories = Array.from({ length: 60 }, (_, index) => String(45292 + index));
    const values = categories.map((_, index) => 30 + 10 * Math.sin(index / 9));
    const months = dated('line', { trendlineType: 'poly', order: 2 }, { categories, catAxisBaseTimeUnit: 'months' });
    months.series[0].values = values;
    expect(render(months).trends).toEqual([]);
  });

  it('samples curves over the periods', () => {
    const { trends: [curve], at } = render(chart('line', [series({ trendlineType: 'log', forward: 1, backward: 0.5 })]));
    const slot = at('B').x - at('A').x;
    expect(curve[0].x).toBeCloseTo(at('A').x - slot / 2, 6);
    expect(curve.at(-1)!.x).toBeCloseTo(at('E').x + slot, 6);
  });

  it('extends dates beyond the tick ceiling, but within the calendar', () => {
    const { positions } = planDateCategoryAxis({ categories: GAPS, unitsAfter: 730 })!;
    expect(positions[1] - positions[0]).toBeCloseTo(1 / 738, 9);
    for (const baseTimeUnit of ['days', 'months', 'years']) {
      const plan = planDateCategoryAxis({ categories: GAPS, unitsBefore: 1e15, unitsAfter: 1e15, baseTimeUnit })!;
      expect(plan.positions.every(Number.isFinite)).toBe(true);
    }
  });

  it('keeps authored bounds of the axis', () => {
    const plan = planDateCategoryAxis({ categories: GAPS, unitsBefore: 2, unitsAfter: 2, explicitMin: 45000, explicitMax: 45008 })!;
    expect(plan.positions[0]).toBeCloseTo(0.5 / 9, 9);
  });

  it('counts the equation of months from their first days', () => {
    const { texts } = render(dated('line', { dispEq: true, labelFormatCode: '0.000' }, {
      categories: ['44928', '44959', '44987', '45018', '45048'], catAxisBaseTimeUnit: 'months',
    }));
    expect(texts.find(text => text.startsWith('y ='))).toBe('y = 0.200x − 8934.295');
  });

  it('steps by months for a base unit of months', () => {
    const plan = planDateCategoryAxis({
      categories: ['44927', '44958', '44986'], baseTimeUnit: 'months', majorUnit: 1, unitsBefore: 1, unitsAfter: 2,
    })!;
    expect(plan.majorTicks.map(tick => tick.serial)).toEqual([44896, 44927, 44958, 44986, 45017, 45047]);
    expect(plan.unitFraction(0)).toBeCloseTo(0.5 / 6, 9);
  });
});
