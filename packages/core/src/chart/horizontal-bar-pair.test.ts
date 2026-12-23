// Horizontal bars on two axis pairs. Places, order and scales are those of
// Word, PowerPoint and Excel control exports.
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries, SecondaryValueAxis } from '../types/chart';
import { renderChart } from './renderer.js';

type Box = [number, number, number, number];
interface Text { text: string; x: number; y: number }

function render(chart: ChartModel) {
  const bars: { color: string; box: Box }[] = [];
  const lines: { color: string; box: Box }[] = [];
  const texts: Text[] = [];
  const order: string[] = [];
  let points: [number, number][] = [];
  let moved = [0, 0];
  const state: Record<string, unknown> = { font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000', lineWidth: 1, globalAlpha: 1 };
  const box = (): Box => {
    const xs = points.map(([x]) => x); const ys = points.map(([, y]) => y);
    return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
  };
  const color = (style: string) => String(state[style]).toUpperCase().replace('#', '');
  const bar = () => { if (/^AA/.test(color('fillStyle'))) { bars.push({ color: color('fillStyle'), box: box() }); order.push(color('fillStyle')); } };
  const calls: Record<string, (...args: never[]) => unknown> = {
    measureText: (text: string) => ({ width: text.length * 6 }),
    beginPath: () => { points = []; },
    moveTo: (x: number, y: number) => { points.push([x, y]); },
    lineTo: (x: number, y: number) => { points.push([x, y]); },
    rect: (x: number, y: number, w: number, h: number) => { points.push([x, y], [x + w, y + h]); },
    fillRect: (x: number, y: number, w: number, h: number) => { points = [[x, y], [x + w, y + h]]; bar(); },
    fill: bar,
    stroke: () => { if (points.length > 0) { lines.push({ color: color('strokeStyle'), box: box() }); order.push(color('strokeStyle')); } },
    fillText: (text: string, x: number, y: number) => { texts.push({ text, x: x + moved[0], y: y + moved[1] }); order.push(text); },
    translate: (x: number, y: number) => { moved = [x, y]; },
    restore: () => { moved = [0, 0]; },
    getLineDash: () => [],
  };
  const ctx = new Proxy(state, {
    get: (target, key: string) => key in target ? target[key] : calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  });
  renderChart(ctx as unknown as CanvasRenderingContext2D, chart, { x: 0, y: 0, w: 400, h: 300 }, 1);
  const longest = (name: string) => lines.filter(line => line.color === name).map(line => line.box)
    .sort((a, b) => Math.max(b[2] - b[0], b[3] - b[1]) - Math.max(a[2] - a[0], a[3] - a[1]))[0];
  return {
    texts, order, lines,
    bars: (index: number) => bars.filter(entry => entry.color === `AA000${index}`).map(entry => entry.box),
    colors: bars.map(entry => entry.color),
    rule: { cat: longest('C10000'), val: longest('C20000'), cat2: longest('D10000'), val2: longest('D20000') },
    at: (text: string) => texts.filter(entry => entry.text === text),
  };
}

const axis = (lineColor: string, extra: Partial<SecondaryValueAxis> = {}): SecondaryValueAxis => ({
  min: null, max: null, title: null, hidden: false, lineHidden: false, majorTickMark: 'out', lineColor,
  crosses: 'autoZero', fontSizeHpt: 1000, tickLabelPos: 'nextTo', ...extra,
});

interface Setup {
  cat2?: Partial<SecondaryValueAxis> | null;
  val2?: Partial<SecondaryValueAxis>;
  extra?: Partial<ChartModel>;
  second?: Partial<ChartSeries>[];
  grouping?: [string, string];
  /** The second pair comes first in the list of series. */
  secondFirst?: boolean;
}

/** Two bars of 1 to 4 on the first pair, one of 20 to 80 on the second. */
function model({ cat2 = { hidden: true }, val2 = {}, extra = {}, second = [{}], grouping = ['clustered', 'clustered'], secondFirst }: Setup = {}): ChartModel {
  const first = [[2, 3, 1], [1, 2, 2]].map((values, index) => ({ name: `S${index + 1}`, color: `AA000${index + 1}`, values }));
  const other = second.map((series, index) => ({
    name: `T${index + 1}`, color: `AA000${index + 3}`, values: [40, 80, 20], useSecondaryAxis: true, ...series,
  }));
  const groups = [
    { series: first, on: 'primary', grouping: grouping[0] }, { series: other, on: 'secondary', grouping: grouping[1] },
  ];
  if (secondFirst) groups.reverse();
  const series = groups.flatMap((group, index) => group.series.map(entry => ({
    seriesType: 'bar', categories: ['A', 'B', 'C'], barGroupIndex: index, barGroupDirection: 'bar', barGroupGrouping: group.grouping,
    barGroupGapWidth: 150, ...entry,
  })));
  let seriesStart = 0;
  return {
    chartType: 'clusteredBarH', title: null, categories: ['A', 'B', 'C'], series,
    plotGroups: groups.map(group => {
      seriesStart += group.series.length;
      return {
        kind: 'bar', barDirection: 'bar', grouping: group.grouping, seriesStart: seriesStart - group.series.length,
        seriesCount: group.series.length, categoryAxis: cat2 ? group.on : 'primary', valueAxis: group.on, seriesAxis: 'none',
      };
    }),
    catAxisHidden: false, valAxisHidden: false, catAxisLineHidden: false, valAxisLineHidden: false,
    catAxisLineColor: 'C10000', valAxisLineColor: 'C20000', valAxisGridlineColor: 'C30000', valAxisMajorGridlines: true,
    catAxisFontSizeHpt: 1000, valAxisFontSizeHpt: 1000, catAxisMajorTickMark: 'none', valAxisMajorTickMark: 'out',
    catAxisCrossBetween: 'between', catAxisTitle: null, valAxisTitle: null, showLegend: false, subtotalIndices: [], valMax: 4,
    secondaryCatAxis: cat2 && axis('D10000', { majorTickMark: 'none', ...cat2 }),
    secondaryValAxis: axis('D20000', { crosses: 'max', max: 100, ...val2 }),
    ...extra,
  } as unknown as ChartModel;
}

describe('horizontal bars on two axis pairs', () => {
  it('read the second group on its own axis at the top and paint it over the first', () => {
    const { rule, bars, colors, at, order } = render(model());
    const [left, top, right, bottom] = [rule.val[0], rule.val2[1], rule.val[2], rule.val[1]];
    const width = right - left;
    expect(rule.val2[3]).toBe(top);
    expect(rule.cat[1]).toBeCloseTo(top);
    expect(rule.cat[3]).toBeCloseTo(bottom);
    // 3 of 4 on the first axis and 80 of 100 on the second.
    expect(bars(1)[1][2]).toBeCloseTo(left + width * 0.75);
    expect(bars(3)[1][2]).toBeCloseTo(left + width * 0.8);
    // Each group is centred in the category with its own gap.
    const middle = (index: number) => (bars(index)[1][1] + bars(index)[1][3]) / 2;
    expect(middle(3)).toBeCloseTo((top + bottom) / 2);
    expect((middle(1) + middle(2)) / 2).toBeCloseTo((top + bottom) / 2);
    expect(colors.slice(-3)).toEqual(['AA0003', 'AA0003', 'AA0003']);
    expect(at('100')[0].y).toBeLessThan(top);
    expect(at('4')[0].y).toBeGreaterThan(bottom);
    // The gridlines of the first axis lie under all bars.
    expect(order.lastIndexOf('C30000')).toBeLessThan(order.indexOf('AA0001'));
  });

  it('keep the primary pair below when its group comes second in the file', () => {
    expect(render(model({ secondFirst: true })).colors.slice(-3)).toEqual(['AA0003', 'AA0003', 'AA0003']);
  });

  it('stack a second axis of the same side outside the labels of the first', () => {
    const below = render(model({ val2: { crosses: 'autoZero' } }));
    expect(below.rule.val2[1]).toBeGreaterThan(below.at('4')[0].y);
    expect(below.at('100')[0].y).toBeGreaterThan(below.rule.val2[1]);
    const beside = render(model({ cat2: { hidden: false } }));
    const labels = beside.at('A');
    expect(labels).toHaveLength(2);
    expect(beside.rule.cat2[0]).toBeLessThan(beside.rule.cat[0]);
    expect(Math.min(...labels.map(({ x }) => x))).toBeLessThan(beside.rule.cat2[0]);
    expect(Math.max(...labels.map(({ x }) => x))).toBeGreaterThan(beside.rule.cat2[0]);
    // The bars still start at the plot.
    expect(beside.bars(3)[0][0]).toBeCloseTo(beside.rule.cat[0]);
  });

  it('leave a second axis at the plot when only its labels move away', () => {
    const { rule, at } = render(model({ val2: { crosses: 'autoZero', tickLabelPos: 'high' } }));
    expect(rule.val2[1]).toBe(rule.val[1]);
    expect(at('100')[0].y).toBeLessThan(rule.cat[1]);
  });

  it('start the bars where the second categories cross', () => {
    const { rule, bars } = render(model({ cat2: { hidden: false, crosses: 'max' } }));
    expect(rule.cat2[0]).toBeCloseTo(rule.val[2]);
    expect(bars(3)[1][2]).toBeCloseTo(rule.val[2]);
    expect(bars(3)[1][0]).toBeCloseTo(rule.val[0] + (rule.val[2] - rule.val[0]) * 0.8);
  });

  it('give each group its own categories and direction', () => {
    const four = render(model({ second: [{ values: [40, 80, 20, 60], categories: ['A', 'B', 'C', 'D'] }] }));
    const height = four.rule.cat[3] - four.rule.cat[1];
    expect(four.bars(3).map(box => (box[1] + box[3]) / 2)).toEqual([7, 5, 3, 1].map(part =>
      expect.closeTo(four.rule.cat[1] + height * part / 8, 3)));
    // A reversed second category axis turns its bars and brings its values down.
    const reversed = render(model({ cat2: { hidden: true, orientation: 'maxMin' } }));
    expect(reversed.bars(3)[0][1]).toBeLessThan(reversed.bars(3)[2][1]);
    expect(reversed.bars(1)[0][1]).toBeGreaterThan(reversed.bars(1)[2][1]);
    expect(reversed.rule.val2[1]).toBeGreaterThan(reversed.rule.val[1]);
  });

  it('put both groups on the remaining scale when a value axis is deleted', () => {
    for (const chart of [
      model({ val2: { hidden: true }, extra: { valMax: 100 } }), model({ extra: { valAxisHidden: true } }),
    ]) {
      const { bars, rule } = render(chart);
      const scale = rule.val ?? rule.val2;
      const unit = (scale[2] - scale[0]) / 100;
      expect(bars(1)[1][2]).toBeCloseTo(scale[0] + 3 * unit);
      expect(bars(3)[1][2]).toBeCloseTo(scale[0] + 80 * unit);
    }
  });

  it.each([
    ['both value axes', true, true], ['the first value axis', true, false], ['the second value axis', false, true],
  ])('keep the direction of each value axis when %s is deleted', (_name, first, second) => {
    const draw = (one: string, two: string) => render(model({
      extra: { valAxisHidden: first, valMax: 100, valAxisOrientation: one } as Partial<ChartModel>,
      val2: { hidden: second, orientation: two } as Partial<SecondaryValueAxis>,
    }));
    const base = (boxes: Box[]) => [0, 2].filter(edge => boxes.every(box => Math.abs(box[edge] - boxes[0][edge]) < 0.01));
    for (const [one, two] of [['maxMin', 'minMax'], ['minMax', 'maxMin'], ['minMax', 'minMax']]) {
      const { bars } = draw(one, two);
      expect([base(bars(1)), base(bars(3))]).toEqual([one, two].map(direction => [direction === 'maxMin' ? 2 : 0]));
      const width = (box: Box) => box[2] - box[0];
      expect(width(bars(1)[1]) / width(bars(3)[1])).toBeCloseTo(3 / 80);
    }
  });

  it('share one category axis', () => {
    const { at, bars, rule } = render(model({ cat2: null }));
    expect(at('A')).toHaveLength(1);
    expect(bars(3)[1][2]).toBeCloseTo(rule.val[0] + (rule.val[2] - rule.val[0]) * 0.8);
  });

  it('stack each group by itself', () => {
    const { bars, rule } = render(model({ grouping: ['stacked', 'stacked'], val2: { max: 120 }, extra: { valMax: 6 }, second: [{}, { values: [30, 20, 10] }] }));
    const width = rule.val[2] - rule.val[0];
    expect(bars(2)[1][2]).toBeCloseTo(rule.val[0] + width * 5 / 6);
    expect(bars(4)[1][2]).toBeCloseTo(rule.val[0] + width * 100 / 120);
  });

  it('keep the overlap of stacked bars out of the clustered group', () => {
    const { bars } = render(model({ grouping: ['stacked', 'clustered'], second: [{}, {}], extra: { barOverlap: 100, valMax: 6 } }));
    // Side by side, the first series below the second.
    expect(bars(3)[0][1]).toBeCloseTo(bars(4)[0][3]);
  });

  it('stand the title of the second axis outside that of the first', () => {
    const { at, rule } = render(model({
      cat2: { hidden: false, title: 'Outer names' }, val2: { crosses: 'autoZero', title: 'Outer' },
      extra: { catAxisTitle: 'Names', valAxisTitle: 'Inner' },
    }));
    expect(at('Inner')[0].y).toBeGreaterThan(at('100')[0].y);
    expect(at('Outer')[0].y).toBeGreaterThan(at('Inner')[0].y);
    expect(at('Names')[0].x).toBeLessThan(rule.cat2[0]);
    expect(at('Outer names')[0].x).toBeLessThan(at('Names')[0].x);
  });

  it('leave the data table of a model without plot groups, as from ODF, in one order', () => {
    const dataTable = { showHorizontalBorder: true, showVerticalBorder: true, showOutline: true, showKeys: false };
    const rows = (extra: Partial<ChartModel>) => render(model({ secondFirst: true, extra: { dataTable, ...extra } as Partial<ChartModel> }))
      .texts.filter(({ text }) => /^[ST]\d$/.test(text)).sort((a, b) => a.y - b.y).map(({ text }) => text);
    expect(rows({})).toEqual(['S2', 'S1', 'T1']);
    expect(rows({ plotGroups: undefined })).toEqual(['S2', 'S1', 'T1']);
    expect(rows({ plotGroups: undefined, series: [...model().series].reverse() })).toEqual(['S1', 'S2', 'T1']);
  });

  it('end long names before the title on their side', () => {
    const long = 'A very long category name that fills its band';
    const { texts } = render(model({
      second: [{ categories: [long, long, long] }], cat2: { hidden: false, crosses: 'max', title: 'Second' },
      extra: { catAxisTitle: 'First' },
    }));
    const names = texts.filter(({ text }) => text.length > 1 && long.includes(text));
    expect(names.map(({ text }) => text).join(' ')).toBe([long, long, long].join(' '));
    const title = texts.find(({ text }) => text === 'Second')!;
    // Lines of a wrapped name are centred on their x.
    for (const { text, x } of names) expect(x + text.length * 3).toBeLessThan(title.x - 4);
  });

  it('write the labels over the bars of both groups, in the legend order of Office', () => {
    const { order, texts } = render(model({
      extra: { showDataLabels: true, showLegend: true, legendPos: 'r' } as Partial<ChartModel>, secondFirst: true,
    }));
    // The labels of the first group stand over the bars of the second.
    expect(order.lastIndexOf('3')).toBeGreaterThan(order.lastIndexOf('AA0003', order.indexOf('S2')));
    const names = texts.filter(({ text }) => /^[ST]\d$/.test(text)).sort((a, b) => a.y - b.y).map(({ text }) => text);
    expect(names).toEqual(['S2', 'S1', 'T1']);
  });

  it('list the bars of the first value axis first, also on one category axis', () => {
    // Word, PowerPoint and Excel control exports.
    const chart = model({ cat2: null, extra: { showLegend: true, legendPos: 'r' } as Partial<ChartModel>, secondFirst: true });
    chart.plotGroups = chart.plotGroups!.map(group => ({ ...group, axisIds: ['10', group.valueAxis === 'primary' ? '20' : '21'] }));
    const names = render(chart).texts.filter(({ text }) => /^[ST]\d$/.test(text)).sort((a, b) => a.y - b.y).map(({ text }) => text);
    expect(names).toEqual(['S2', 'S1', 'T1']);
  });
});
