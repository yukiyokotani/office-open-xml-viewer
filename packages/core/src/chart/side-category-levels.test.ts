// Outer category levels of horizontal bars, as in the Excel control export
// horizontal-levels-r1.
import { describe, expect, it } from 'vitest';
import type { ChartModel } from '../types/chart';
import { renderChart } from './renderer.js';

const RULE = '#ff0000';
interface Text { text: string; x: number; y: number; angle: number }

/** The texts at their place on the chart, and the horizontal lines in the axis color. */
function draw(over: object, w = 420, h = 200): { at: (text: string) => Text; texts: Text[]; rules: { y: number; from: number; to: number }[] } {
  const texts: Text[] = [], rules: { y: number; from: number; to: number }[] = [];
  let origin = [0, 0, 0], path: number[][] = [];
  const stack: number[][] = [], state: Record<string, unknown> = { font: '10px x' };
  const calls: Record<string, unknown> = {
    measureText: (text: string) => {
      const size = Number(/([\d.]+)px/.exec(String(state.font))![1]);
      return { width: text.length * size / 2, fontBoundingBoxAscent: 0.9 * size, fontBoundingBoxDescent: 0.3 * size };
    },
    getLineDash: () => [], save: () => { stack.push([...origin]); }, restore: () => { origin = stack.pop() ?? [0, 0, 0]; },
    translate: (x: number, y: number) => { origin[0] += x; origin[1] += y; }, rotate: (angle: number) => { origin[2] += angle; },
    beginPath: () => { path = []; }, moveTo: (x: number, y: number) => { path.push([x, y]); }, lineTo: (x: number, y: number) => { path.push([x, y]); },
    stroke: () => {
      if (String(state.strokeStyle).toLowerCase() !== RULE || path.length !== 2 || path[0][1] !== path[1][1]) return;
      rules.push({ y: path[0][1], from: path[0][0], to: path[1][0] });
    },
    fillText: (text: string, x: number, y: number) => { texts.push({ text, x: origin[0] + x, y: origin[1] + y, angle: origin[2] }); },
  };
  const inner = ['Red', 'Green', 'Blue', 'Red', 'Green', 'Blue'];
  renderChart(new Proxy(state, {
    get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D, {
    chartType: 'clusteredBarH', title: null, categories: inner, categoryLevels: [inner, ['North', '', '', 'South', '', '']],
    showDataLabels: false, showLegend: false, subtotalIndices: [], catAxisFontSizeHpt: 1000,
    catAxisLineColor: RULE.slice(1), catAxisMajorTickMark: 'out',
    series: [{ name: 'S', values: [10, 31, 17, 38, 24, 10] }], ...over,
  } as unknown as ChartModel, { x: 0, y: 0, w, h }, 1);
  const at = (text: string): Text => {
    const found = texts.find(drawn => drawn.text === text);
    if (!found) throw new Error(`no "${text}" in ${texts.map(drawn => drawn.text).join(', ')}`);
    return found;
  };
  return { at, texts, rules };
}

/** The lengths of the lines, the longest first, with their number. */
function lengths(rules: { from: number; to: number }[]): [number, number][] {
  const count = new Map<number, number>();
  for (const { from, to } of rules) {
    const length = Math.round(Math.abs(to - from));
    count.set(length, (count.get(length) ?? 0) + 1);
  }
  return [...count].sort((a, b) => b[0] - a[0]);
}

describe('the outer category levels of horizontal bars', () => {
  it('stand turned in a column left of the names, centred on their groups', () => {
    const { at, texts, rules } = draw({});
    const names = texts.filter(drawn => drawn.text === 'Green').sort((a, b) => b.y - a.y);
    for (const [group, name] of [['North', names[0]], ['South', names[1]]] as const) {
      expect(at(group).angle).toBeCloseTo(-Math.PI / 2);
      expect(at(group).y).toBeCloseTo(name.y, 6);
      expect(at(group).x).toBeLessThan(name.x - 25);
      expect(at(group).x).toBeGreaterThan(6);
    }
    // Three lines reach through both columns, the other four through the names.
    expect(lengths(rules).map(([, number]) => number)).toEqual([3, 4]);
  });

  it('keep room for a column of each level', () => {
    const inner = ['A', 'B', 'A', 'B', 'A', 'B', 'A', 'B'];
    const levels = [inner, ['North', '', 'South', '', 'North', '', 'South', ''], ['2024', '', '', '', '2025', '', '', '']];
    const values = { categories: inner, series: [{ name: 'S', values: [1, 2, 3, 4, 5, 6, 7, 8] }] };
    const { at, rules } = draw({ ...values, categoryLevels: levels });
    // A line of 12 and the distance of 9.5 that names have from the axis.
    const two = draw({ ...values, categoryLevels: levels.slice(0, 2) });
    expect(at('A').x - two.at('A').x).toBeCloseTo(21.5, 6);
    expect(at('South').x - at('2024').x).toBeCloseTo(21.5, 6);
    expect(lengths(rules).map(([, number]) => number)).toEqual([3, 2, 4]);
  });

  it('are broken to the height of the group, inside a word if need be', () => {
    const outer = (name: string) => draw({ categoryLevels: [['a', 'b'], ['', name]], categories: ['a', 'b'], series: [{ values: [1, 2] }] }, 420, 100);
    const lines = outer('Northern part').texts.filter(drawn => drawn.angle !== 0);
    expect(lines.map(line => line.text).join('').replace(' ', '')).toBe('Northernpart');
    expect(lines.length).toBeGreaterThan(1);
    lines.slice(1).forEach((line, index) => expect(line.x - lines[index].x).toBeCloseTo(12, 6));
    const { texts } = outer('one of very many words that would leave no room at all for the bars of the chart '.repeat(3));
    expect(texts.some(drawn => drawn.text.endsWith('…'))).toBe(true);
  });

  it('move the left edge of an authored plot that leaves them too little room', () => {
    const plot = (x: number, over: object = {}) => {
      const layout = { xMode: 'edge', yMode: 'edge', layoutTarget: 'inner', x, y: 0.1, w: 0.95 - x, h: 0.7 };
      const drawn = draw({ plotAreaManualLayout: layout, ...over });
      const longest = Math.max(...drawn.rules.map(rule => Math.max(rule.from, rule.to)));
      return { ...drawn, axisX: longest, starts: drawn.rules.map(rule => Math.min(rule.from, rule.to)) };
    };
    expect(plot(0.3).axisX).toBeCloseTo(126, 0);
    const narrow = plot(0.05);
    // The names stay whole and the levels begin at the edge of the chart.
    expect(narrow.at('Green').text).toBe('Green');
    expect(Math.min(...narrow.starts)).toBeCloseTo(0, 0);
    expect(narrow.axisX).toBeGreaterThan(50);
    // Values end at the authored right edge.
    expect(narrow.at('40').x).toBeCloseTo(399, 0);
    // Names without levels are not covered by the controls.
    expect(plot(0.05, { catAxisNoMultiLevelLabels: true }).texts.some(drawn => drawn.text.endsWith('…'))).toBe(true);
  });

  // PowerPoint control export horizontal-levels-review.
  describe('beside an authored plot', () => {
    const plot = (from: number, to: number, over: object = {}) => draw({
      plotAreaManualLayout: { xMode: 'edge', yMode: 'edge', layoutTarget: 'inner', x: from, y: 0.1, w: to - from, h: 0.7 }, ...over,
    });
    const long = ['Red with a very long category name', 'Green', 'Blue', 'Red', 'Green', 'Blue'];
    const longNames = { categories: long, categoryLevels: [long, ['North', '', '', 'South', '', '']] };
    const negative = { series: [{ name: 'S', values: [10, -31, 17, -38, 24, -10] }], valMin: -60, valMax: 40 };

    it.each([
      ['short names', {}, 0.12],
      ['long names', longNames, 0.4],
      ['a legend and a title', { showLegend: true, legendPos: 'l', catAxisTitle: 'Axis title' }, 0.12],
    ])('leave a plot of 8 percent of the chart: %s', (_, over, to) => {
      const { at } = plot(0.05, to, over);
      expect(at('40').x - at('0').x).toBeCloseTo(0.08 * 420, 0);
    });

    it('take the room under a legend on the left and an axis title', () => {
      const plain = plot(0.1, 0.95).at('0').x;
      expect(plain).toBeGreaterThan(0.1 * 420 + 5);
      for (const over of [{ showLegend: true, legendPos: 'l' }, { catAxisTitle: 'Axis title' },
        { showLegend: true, legendPos: 'l', catAxisTitle: 'Axis title' }]) {
        const { at, texts } = plot(0.1, 0.95, over);
        expect(at('0').x).toBeCloseTo(plain, 6);
        expect(at('Green').text).toBe('Green');
        // The title keeps its place at the edge, over the levels.
        expect(texts.find(drawn => drawn.text === 'Axis title')?.x ?? 0).toBeLessThan(42);
      }
    });

    it('stay beside an axis inside the plot that leaves them room', () => {
      expect(plot(0.1, 0.95, negative).at('-60').x).toBeCloseTo(42, 6);
      // At the low side, and with names too long for the room, the plot moves.
      expect(plot(0.05, 0.95, { ...negative, catAxisTickLabelPos: 'low' }).at('-60').x).toBeGreaterThan(50);
      expect(plot(0.1, 0.7, { ...negative, ...longNames }).at('-60').x).toBeGreaterThan(150);
    });
  });

  it('follow a reversed axis', () => {
    expect(draw({}).at('North').y).toBeGreaterThan(draw({}).at('South').y);
    const reversed = draw({ catAxisOrientation: 'maxMin' });
    expect(reversed.at('North').y).toBeLessThan(reversed.at('South').y);
  });

  it('stand right of the names on the right, where the ticks stay at the axis', () => {
    const { at, rules } = draw({ catAxisTickLabelPos: 'high' });
    expect(at('North').x).toBeGreaterThan(at('Green').x + 25);
    expect(at('North').x).toBeLessThan(420);
    expect(lengths(rules).map(([, number]) => number)).toEqual([3, 4, 7]);
  });

  it('have no lines without the axis line', () => {
    const { at, rules } = draw({ catAxisLineHidden: true });
    expect(at('North').angle).toBeCloseTo(-Math.PI / 2);
    expect(rules).toEqual([]);
  });

  it('separate a group without a name', () => {
    const { texts, rules } = draw({ categoryLevels: [['Red', 'Green', 'Blue', 'Red', 'Green', 'Blue'], ['', '', '', 'South', '', '']] });
    expect(texts.filter(drawn => drawn.angle !== 0).map(drawn => drawn.text)).toEqual(['South']);
    expect(lengths(rules).map(([, number]) => number)).toEqual([3, 4]);
  });

  it('leave out names that would overlap, but no group', () => {
    const inner = Array.from({ length: 16 }, (_, index) => 'ab'[index % 2]);
    const { texts } = draw({
      categories: inner, categoryLevels: [inner, inner.map((_, index) => index % 2 ? '' : `${index / 2 + 1}`)],
      series: [{ name: 'S', values: inner.map((_, index) => index + 1) }],
    });
    expect(texts.filter(drawn => drawn.text === 'a')).toHaveLength(8);
    expect(texts.filter(drawn => drawn.text === 'b')).toHaveLength(0);
    expect(texts.filter(drawn => drawn.angle !== 0)).toHaveLength(8);
  });

  it('are off with noMultiLvlLbl', () => {
    const { texts } = draw({ catAxisNoMultiLevelLabels: true });
    expect(texts.some(drawn => drawn.angle !== 0)).toBe(false);
  });
});
