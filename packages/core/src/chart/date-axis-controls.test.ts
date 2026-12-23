// Date axes as in the PowerPoint and Excel control exports chart-2332-trend3
// and chart-2332-dates2.
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { planDateCategoryAxis } from './date-axis.js';
import { renderChart } from './renderer.js';
import { valueAxisPlacement } from './shared/axis.js';
import { applyPlotVisibleOnly } from './source-visibility.js';

const chart = (categories: string[], extra: object = {}): ChartModel => ({
  chartType: 'line', title: null, categories, showDataLabels: false, showLegend: false, subtotalIndices: [],
  series: [{ name: 'S', values: categories.map((_, index) => index + 1), color: '0000AA' } as unknown as ChartSeries],
  catAxisIsDate: true, catAxisFormatCode: 'yyyy-mm-dd', valMin: 0, valMax: 80,
  ...extra,
} as unknown as ChartModel);
const days = (count: number): string[] => Array.from({ length: count }, (_, index) => String(45000 + index));

describe('the crossing of the value axis on a date axis', () => {
  const place = (at: number, extra: object = {}, dates = ['45000', '45001', '45003', '45006', '45007']) =>
    valueAxisPlacement(chart(dates, { valAxisCrossesAt: at, ...extra }), dates);

  it('is the start of the day', () => {
    expect(place(45002).axis).toBeCloseTo(2 / 8, 9);
    expect(place(45002)).toMatchObject({ labelsFar: false });
    expect(place(45002, { catAxisCrossBetween: 'midCat' }).axis).toBeCloseTo(2 / 7, 9);
    expect(place(45007).axis).toBeCloseTo(7 / 8, 9);
  });

  it('mirrors on reversed dates', () => {
    expect(place(45002, { catAxisOrientation: 'maxMin' })).toMatchObject({ axis: 6 / 8, labelsFar: true });
  });

  it('is the start of the month on a month axis', () => {
    const months = ['45292', '45323', '45352', '45383', '45413'];
    expect(place(45366, { catAxisBaseTimeUnit: 'months' }, months).axis).toBeCloseTo(2 / 5, 9);
  });

  it('stays within the dates, with the labels inside after the last one', () => {
    expect(place(44000)).toEqual({ axis: 0, labels: 0, labelsFar: false });
    expect(place(46000)).toEqual({ axis: 1, labels: 1, labelsFar: false });
    expect(valueAxisPlacement(chart(days(3), { valAxisCrosses: 'max' }), days(3)))
      .toEqual({ axis: 1, labels: 1, labelsFar: true });
  });

  it('keeps high labels and those of reversed dates outside', () => {
    expect(place(46000, { valAxisTickLabelPos: 'high' })).toEqual({ axis: 1, labels: 1, labelsFar: true });
    expect(place(45002, { valAxisTickLabelPos: 'high' })).toMatchObject({ labels: 1, labelsFar: true });
    expect(place(44000, { catAxisOrientation: 'maxMin' })).toEqual({ axis: 1, labels: 1, labelsFar: true });
  });

  it.each(['line', 'clusteredBar'])('leaves the title at the left beside labels inside: %s', chartType => {
    const title = (at: number, position = 'nextTo'): number => {
      let x = NaN, moved = 0;
      const stack: number[] = [];
      const state: Record<string, unknown> = { font: '10px sans-serif' };
      const calls: Record<string, unknown> = {
        measureText: (text: string) => ({ width: text.length * 5 }), getLineDash: () => [],
        save: () => { stack.push(moved); }, restore: () => { moved = stack.pop() ?? 0; },
        translate: (dx: number) => { moved += dx; },
        fillText: (text: string, dx: number) => { if (text === 'Title') x = moved + dx; },
      };
      renderChart(new Proxy(state, {
        get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
        set: (target, key: string, value) => { target[key] = value; return true; },
      }) as unknown as CanvasRenderingContext2D, chart(days(4), {
        chartType, valAxisCrossesAt: at, valAxisTitle: 'Title', valAxisTickLabelPos: position,
      }), { x: 0, y: 0, w: 480, h: 320 }, 1);
      return x;
    };
    expect(title(46000)).toBeLessThan(100);
    expect(title(46000, 'high')).toBeGreaterThan(380);
  });
});

describe('points without a date', () => {
  it('are dropped with everything that belongs to them', () => {
    const model = chart(['45000', '', '45002'], {
      series: [{
        name: 'S', values: [1, 2, 3], color: '0000AA', sourceHidden: [false, false, true],
        dataPointOverrides: [{ idx: 1, color: 'FF0000' }, { idx: 2, color: '00FF00' }],
      }],
    });
    const { categories, series: [series], catAxisIsDate } = applyPlotVisibleOnly(model);
    expect(catAxisIsDate).toBe(true);
    expect(categories).toEqual(['45000', '45002']);
    expect(series.values).toEqual([1, 3]);
    expect(series.dataPointOverrides).toEqual([{ idx: 1, color: '00FF00' }]);
  });

  it('go together with hidden points', () => {
    const model = chart(['', '45001', '45002', '45003'], {
      plotVisibleOnly: true, categorySourceHidden: [false, true, false, false],
    });
    expect(applyPlotVisibleOnly(model)).toMatchObject({ categories: ['45002', '45003'], series: [{ values: [3, 4] }] });
  });

  it('leave text categories when no point has one', () => {
    expect(applyPlotVisibleOnly(chart(['', '']))).toMatchObject({ catAxisIsDate: false, categories: ['', ''] });
  });

  it('stay on the text axis that text among the dates makes', () => {
    for (const categories of [['Jan', '', 'Mar'], ['45000', 'n/a', '', '45003']]) {
      const model = chart(categories);
      expect(applyPlotVisibleOnly(model)).toBe(model);
    }
  });

  it('take no hidden series with them where hidden cells are plotted', () => {
    const model = chart(['45000', ''], {
      series: [{ name: 'S', values: [1, 2], color: '0000AA', sourceHidden: [true, true] }],
    });
    expect(applyPlotVisibleOnly(model).series).toMatchObject([{ values: [1] }]);
  });

  it('do not matter on a text axis, and no copy is made without them', () => {
    const text = chart(['A', ''], { catAxisIsDate: false }), dates = chart(days(3));
    expect(applyPlotVisibleOnly(text)).toBe(text);
    expect(applyPlotVisibleOnly(dates)).toBe(dates);
  });
});

describe('ticks of an authored interval', () => {
  const serials = (options: Partial<Parameters<typeof planDateCategoryAxis>[0]>): number[] =>
    planDateCategoryAxis({ categories: ['45308', '45339', '45368', '45399'], baseTimeUnit: 'days', ...options })!
      .majorTicks.map(tick => tick.serial);

  it('count months from the first date', () => {
    expect(serials({ majorTimeUnit: 'months', majorUnit: 1 })).toEqual([45308, 45339, 45368, 45399]);
    expect(serials({ majorTimeUnit: 'months', majorUnit: 2 })).toEqual([45308, 45368]);
  });

  it('count from an authored minimum', () => {
    expect(serials({ majorTimeUnit: 'months', majorUnit: 1, explicitMin: 45293 })).toEqual([45293, 45324, 45353, 45384]);
  });

  it('count years from the first month of a month axis', () => {
    expect(serials({
      categories: ['45366', '45458', '45731'], baseTimeUnit: 'months', majorTimeUnit: 'years', majorUnit: 1,
    })).toEqual([45352, 45717]);
  });
});

describe('labels without room', () => {
  const steps = (minLabelFraction: number, extra: object = {}): (number | undefined)[] => {
    const plan = planDateCategoryAxis({ categories: days(11), baseTimeUnit: 'days', thinLabels: true, minLabelFraction, ...extra })!;
    return plan.labelTicks.slice(0, 2).map(tick => tick.serial - 45000);
  };
  const daily = { majorTimeUnit: 'days', majorUnit: 1 };

  it('are left out up to the next that has it', () => {
    expect(steps(0.09, daily)).toEqual([0, 1]);
    expect(steps(0.21, daily)).toEqual([0, 3]);
    expect(steps(0.24, { ...daily, thinLabels: false })).toEqual([0, 1]);
  });

  it('are all kept where an automatic interval has room, also beside a short month', () => {
    const plan = planDateCategoryAxis({
      categories: ['45292', '45474'], baseTimeUnit: 'days', thinLabels: true, minLabelFraction: 27.5 / 183,
    })!;
    expect(plan.labelTicks).toEqual(plan.majorTicks);
    expect(plan.majorTicks.length).toBeGreaterThan(4);
  });
});

describe('labels of an authored daily interval', () => {
  let angle = 0;
  const labels = (extra: object = {}, count = 15, w = 320): string[] => {
    const texts: string[] = [];
    angle = 0;
    const state: Record<string, unknown> = { font: '10px sans-serif' };
    const calls: Record<string, unknown> = {
      measureText: (text: string) => ({ width: text.length * 5 }), getLineDash: () => [],
      fillText: (text: string) => { texts.push(text); },
      rotate: (by: number) => { angle = Math.round(by * 180 / Math.PI); },
    };
    renderChart(new Proxy(state, {
      get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
      set: (target, key: string, value) => { target[key] = value; return true; },
    }) as unknown as CanvasRenderingContext2D, chart(days(count), {
      catAxisMajorTimeUnit: 'days', catAxisMajorUnit: 1, ...extra,
    }), { x: 0, y: 0, w, h: 240 }, 1);
    return texts.filter(text => text.startsWith('2023-'));
  };

  it.each(['line', 'area', 'stock', 'clusteredBar'])('turn, and leave out those without room even so: %s', chartType => {
    expect(labels({ chartType }, 4)).toHaveLength(4);
    expect(angle).toBe(0);
    expect(labels({ chartType })).toHaveLength(15);
    expect(angle).toBe(-45);
    expect(labels({ chartType }, 25)).toHaveLength(25);
    expect(angle).toBe(-90);
    const drawn = labels({ chartType }, 60);
    expect(drawn.length).toBeGreaterThan(15);
    expect(drawn.length).toBeLessThan(35);
    expect(drawn[0]).toBe('2023-03-15');
    // The file says "automatic angle" with a value outside the range.
    expect(labels({ chartType, catAxisLabelRotation: -60_000_000 }, 60)).toEqual(drawn);
  });

  it('are all drawn at an authored angle, 0 included, and beside horizontal bars', () => {
    expect(labels({ catAxisLabelRotation: 0 })).toHaveLength(15);
    expect(labels({ catAxisLabelRotation: -5_400_000 })).toHaveLength(15);
    expect(labels({ chartType: 'clusteredBarH' })).toHaveLength(15);
  });
});

describe('two category axes at the bottom', () => {
  /** Heights of the horizontal strokes in the colors of both axes. */
  const rules = (tickLabelPos: string, extra: object = {}, texts: Record<string, number> = {}, second: object = {}, h = 320): [number, number] => {
    let moved = 0;
    const stack: number[] = [];
    const at: Record<string, number> = {};
    let points: [number, number][] = [];
    const add = (x: number, y: number): void => { points.push([x, y]); };
    const state: Record<string, unknown> = { font: '10px sans-serif' };
    const calls: Record<string, unknown> = {
      measureText: (text: string) => ({ width: text.length * 5 }), getLineDash: () => [],
      save: () => { stack.push(moved); }, restore: () => { moved = stack.pop() ?? 0; }, translate: (_: number, dy: number) => { moved += dy; },
      fillText: (text: string, _: number, y: number) => { texts[text] = moved + y; },
      beginPath: () => { points = []; }, moveTo: add, lineTo: add,
      stroke: () => {
        if (points.length === 2 && points[0][1] === points[1][1]) at[String(state.strokeStyle).toUpperCase()] = points[0][1];
      },
    };
    const names = ['A', 'B', 'C'];
    renderChart(new Proxy(state, {
      get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
      set: (target, key: string, value) => { target[key] = value; return true; },
    }) as unknown as CanvasRenderingContext2D, chart(names, {
      chartType: 'clusteredBar', catAxisIsDate: false, catAxisLineColor: '00CC01',
      series: [1, 2].map(value => ({ name: 'S', values: [value, 2, 3], color: '0000AA', categories: names })),
      plotGroups: (['bar', 'line'] as const).map((kind, index) => ({
        kind, seriesStart: index, seriesCount: 1, seriesAxis: 'none', grouping: index ? 'standard' : 'clustered',
        categoryAxis: index ? 'secondary' : 'primary', valueAxis: index ? 'secondary' : 'primary',
      })),
      catAxisFontSizeHpt: 1000, ...extra,
      secondaryCatAxis: { hidden: false, min: null, max: null, lineColor: '00CC02', pairedBesidePrimary: true, tickLabelPos, title: 'Second', titleFontSizeHpt: 1000, ...second },
      secondaryValAxis: { hidden: false, min: 0, max: 10, crosses: 'max' },
    }), { x: 0, y: 0, w: 480, h }, 1);
    return [at['#00CC01'], at['#00CC02']];
  };

  it('stack, unless the labels of the second one are at the top', () => {
    for (const position of ['nextTo', 'low', 'none']) {
      const [first, second] = rules(position);
      expect(second).toBeGreaterThan(first + 5);
    }
    const [first, second] = rules('high');
    expect(second).toBe(first);
  });

  it('stand one above the other, with both titles below them', () => {
    const texts: Record<string, number> = {};
    const [first, second] = rules('nextTo', { catAxisTitle: 'First', catAxisTitleFontSizeHpt: 1000 }, texts);
    // The control has 16.0 pt between the rules at a line height of 9.5 pt.
    expect(second - first).toBeGreaterThan(10);
    expect(second - first).toBeLessThan(10 * 1.2 * 2);
    expect(texts.First).toBeGreaterThan(second + 10);
    expect(texts.Second - texts.First).toBeGreaterThan(10);
    expect(320 - texts.Second).toBeGreaterThan(12.3);
    // The title takes no room between the rules.
    const [alone, below] = rules('nextTo');
    expect(second - first).toBeCloseTo(below - alone, 6);
  });

  const titled = { catAxisTitle: 'First', catAxisTitleFontSizeHpt: 1000 };

  // Control chart-2332-reversed, the same in PowerPoint, Word and Excel.
  describe('with the first value axis reversed', () => {
    const at = (extra: object = {}, second: object = {}, labels = 'nextTo', h = 320) => {
      const texts: Record<string, number> = {};
      const [first, rule] = rules(labels, {
        valAxisOrientation: 'maxMin', ...titled,
        series: [['A', 'B', 'C'], ['K', 'L', 'M']].map((categories, i) => ({ name: 'S', values: [i + 1, 2, 3], color: '0000AA', categories })), ...extra,
      }, texts, second, h);
      return { first, rule, a: texts.A, k: texts.K, title: texts.First, secondTitle: texts.Second };
    };

    it.each(['nextTo', 'low'])('stand at both edges, each with its %s labels and title outside', catAxisTickLabelPos => {
      const { first, rule, a, k, title, secondTitle } = at({ catAxisTickLabelPos });
      expect([title, a, first, rule, k, secondTitle]).toEqual([title, a, first, rule, k, secondTitle].sort((p, q) => p - q));
      expect(first - a).toBeGreaterThan(2);
      expect(a - title).toBeGreaterThan(8);
      expect(title).toBeGreaterThan(8);
    });

    it('stack above the first labels where the second one is at the top too', () => {
      const { first, rule, a, k } = at({}, { crosses: 'max' });
      expect([k, rule, a, first]).toEqual([k, rule, a, first].sort((p, q) => p - q));
      expect(a - rule).toBeGreaterThan(5);
      expect(rule - k).toBeGreaterThan(2);
      expect(k).toBeGreaterThan(8);
      // The distance of two axes at the bottom.
      const [low, below] = rules('nextTo', titled);
      expect(first - rule).toBeCloseTo(below - low, 0);
    });

    it('leave room for first labels of two lines', () => {
      const { first, rule, a } = at({
        catAxisTitle: null, categories: ['A', 'B\nD', 'C'], catAxisFontSizeHpt: 1000,
      }, { crosses: 'max' });
      expect(a - rule).toBeGreaterThan(5);
      expect(first - rule).toBeGreaterThan(20);
    });

    it('keep the texts below the plot in place under first labels of more lines', () => {
      const wrapped = { categories: ['A', 'B\nD\nE', 'C'] };
      for (const labels of ['nextTo', 'low']) {
        const one = at({}, {}, labels), more = at(wrapped, {}, labels);
        expect(more.first).toBeGreaterThan(one.first + 10);
        expect(more.k).toBeCloseTo(one.k, 6);
        expect(more.secondTitle).toBeCloseTo(one.secondTitle, 6);
        expect(more.title).toBeCloseTo(one.title, 6);
      }
    });

    it('leave the title of a first one inside the plot at the bottom', () => {
      const { first, rule, title } = at({ series: [-3, 2].map((value, i) => ({
        name: 'S', values: [value, 2, 3], color: '0000AA', categories: i ? ['K', 'L', 'M'] : ['A', 'B', 'C'],
      })), valMin: -5, valMax: 5 });
      expect(first).toBeLessThan(rule - 20);
      expect(title).toBeGreaterThan(rule);
    });

    it('take no room for labels that are off', () => {
      const untitled = at({ catAxisTitle: null }, { title: null }, 'none');
      expect(320 - untitled.rule).toBeGreaterThan(10);
      const top = at({}, { crosses: 'max' }, 'none');
      expect(top.rule - top.title).toBeLessThan(12);
      expect(at({ catAxisTickLabelPos: 'none' }).rule).toBeLessThanOrEqual(at().rule);
    });

    it('leave the title where it is above value labels of two lines', () => {
      expect(at({ valAxisFormatCode: '0"\nunits"' }).title).toBeCloseTo(at().title, 6);
    });

    it('stack below first labels at the other edge', () => {
      const { first, rule, a, k } = at({ catAxisTickLabelPos: 'high' });
      expect([first, a, rule, k]).toEqual([first, a, rule, k].sort((p, q) => p - q));
      expect(rule - a).toBeGreaterThan(1);
    });

    it('leave the margin of labels below the second ones', () => {
      const { k } = at({ catAxisTitle: null }, { title: null });
      // As far from the edge as below first labels.
      expect(Math.abs(k - at({ catAxisTitle: null, valAxisOrientation: 'minMax' }, { title: null }).k)).toBeLessThan(2);
    });

    it('move the first title inside an authored outer plot to the top', () => {
      const plotAreaManualLayout = { layoutTarget: 'outer', x: 0.1, y: 0.2, w: 0.8, h: 0.6, xMode: 'edge', yMode: 'edge' };
      const titleless = at({ plotAreaManualLayout, catAxisTitle: null });
      const { first, rule, a, title } = at({ plotAreaManualLayout });
      expect(rule).toBeCloseTo(titleless.rule, 6);
      expect(first).toBeGreaterThan(titleless.first + 8);
      expect(title).toBeGreaterThan(64);
      expect(a - title).toBeGreaterThan(8);
    });

    it('put the first title inside the second one and below the chart title', () => {
      const { title, secondTitle, k } = at({}, { crosses: 'max' });
      expect(title - secondTitle).toBeGreaterThan(8);
      expect(k - title).toBeGreaterThan(8);
      const plain = at();
      const titled2 = at({ title: 'Chart', titleFontSizeHpt: 1400 });
      expect(titled2.title - plain.title).toBeGreaterThan(14);
      expect(titled2.first - titled2.title).toBeCloseTo(plain.first - plain.title, 6);
      const legend = at({ showLegend: true, legendPos: 't' });
      expect(legend.title - plain.title).toBeGreaterThan(8);
      expect(legend.first - legend.title).toBeCloseTo(plain.first - plain.title, 6);
    });

    it('stand above a rule on the first one with its labels at the bottom', () => {
      const { first, a, k, title, secondTitle } = at({}, { crosses: 'max' }, 'low');
      expect([secondTitle, title, a, first, k]).toEqual([secondTitle, title, a, first, k].sort((p, q) => p - q));
      expect(a - title).toBeGreaterThan(8);
      expect(secondTitle).toBeGreaterThan(4);
    });

    it('clear the longer of the ticks and labels of the first one', () => {
      const gap = (extra: object): number => { const { first, rule } = at(extra, { crosses: 'max' }); return first - rule; };
      const ticks = { catAxisMajorTickMark: 'cross' }, bare = { catAxisTickLabelPos: 'none' };
      expect(gap(ticks)).toBeCloseTo(gap({ catAxisMajorTickMark: 'none' }), 6);
      expect(gap({ ...bare, ...ticks })).toBeGreaterThan(gap({ ...bare, catAxisMajorTickMark: 'none' }) + 2);
    });

    it.each([
      ['high labels of an axis that is not reversed', { valAxisOrientation: 'minMax', catAxisTickLabelPos: 'high' }, { crosses: 'max' }],
      ['an axis at the maximum', { valAxisOrientation: 'minMax', catAxisCrosses: 'max' }, { crosses: 'max' }],
    ])('leave %s below the rule', (_, extra, second) => {
      const { rule, a, k, title } = at(extra, second);
      expect([k, rule, a, title]).toEqual([k, rule, a, title].sort((p, q) => p - q));
      expect(a - k).toBeGreaterThan(9);
    });

    it('leave the title at the bottom with a data table or a deleted first axis', () => {
      const dataTable = { showHorzBorder: true, showVertBorder: true, showOutline: true, showKeys: true };
      for (const extra of [{ dataTable }, { catAxisHidden: true }]) {
        const { first, rule, title, secondTitle } = at(extra);
        expect(title).toBeGreaterThan(Math.max(first ?? 0, rule));
        expect(secondTitle).toBeGreaterThan(title);
      }
    });

    it('leave a second one inside the plot where it is', () => {
      const inside = { crossesAt: 5 };
      expect(at({ catAxisTickLabelPos: 'high' }, inside).rule).toBeLessThan(at({ catAxisTickLabelPos: 'high' }).rule - 50);
    });

    it('keep rows of several levels below the first one', () => {
      const { first, a, title } = at({ categoryLevels: [['A', 'B', 'C'], ['G', '', 'H']] });
      expect(a).toBeGreaterThan(first);
      expect(title).toBeLessThan(first);
    });

    it('keep second labels at the top off the first ones', () => {
      const { a, k, title } = at({}, {}, 'high');
      expect(a - k).toBeGreaterThan(9);
      expect(k - title).toBeGreaterThan(8);
    });
  });

  it('keep the margin below the second labels without the first ones', () => {
    const gap = (position: string): number => {
      const texts: Record<string, number> = {};
      const [, second] = rules('nextTo', { ...titled, catAxisTickLabelPos: position }, texts);
      return texts.First - second;
    };
    // Equal in the controls. Here the margins differ by 1.1 px (6.1 and 5 pt).
    expect(Math.abs(gap('none') - gap('nextTo'))).toBeLessThan(1.2);
    const [first, second] = rules('nextTo', { ...titled, catAxisTickLabelPos: 'none', catAxisMajorTickMark: 'out' });
    const [bare, close] = rules('nextTo', { ...titled, catAxisTickLabelPos: 'none', catAxisMajorTickMark: 'none' });
    // Only the ticks of the axes stand between the rules, no margin. That the
    // gap follows the ticks is inferred; the controls have outward ones.
    expect(second - first).toBeLessThan(8);
    expect(close - bare).toBeLessThan(second - first - 1);
    // Unmeasured, and left as it was: no first title.
    const [untitled, apart] = rules('nextTo', { catAxisTickLabelPos: 'none', catAxisMajorTickMark: 'out' });
    expect(apart - untitled).toBeGreaterThan(12);
  });

  it('leave room for labels without a size, painted at up to 11 px', () => {
    const between = (catAxisFontSizeHpt: number | null): number => {
      const [first, second] = rules('nextTo', { ...titled, catAxisFontSizeHpt }, {}, {}, 150);
      return second - first;
    };
    expect(between(null)).toBeCloseTo(between(1100), 6);
    expect(between(null)).toBeGreaterThan(between(800) + 2);
  });

  it('keep a long turned second title in the chart', () => {
    const texts: Record<string, number> = {};
    const title = 'North South East West Spring Summer Autumn Winter';
    rules('nextTo', titled, texts, { title, titleRotation: 5400000 });
    // Its lines take at most 0.175 of the height, centred on the middle of its band.
    const lines = Object.entries(texts).filter(([text]) => text.split(' ').every(word => title.split(' ').includes(word)));
    expect(lines.map(([text]) => text).join(' ')).toBe(title);
    expect(Math.max(...lines.map(([text]) => text.length * 5))).toBeLessThanOrEqual(0.175 * 320);
    const middle = (lines[0][1] + lines.at(-1)![1]) / 2;
    expect(middle - texts.First).toBeGreaterThan(0.175 * 320 / 2);
    expect(middle + 0.175 * 320 / 2).toBeLessThan(320);
  });

  it('leave room for wrapped labels below an authored inner plot', () => {
    const between = (names: string[]): number => {
      const [first, second] = rules('nextTo', {
        ...titled, categories: names,
        plotAreaManualLayout: { layoutTarget: 'inner', x: 0.1, y: 0.05, w: 0.8, h: 0.5, xMode: 'edge', yMode: 'edge' },
      });
      return second - first;
    };
    expect(between(['A', 'A long name that takes several lines here', 'C'])).toBeGreaterThan(between(['A', 'B', 'C']) + 10);
  });

  it('stand above both titles also around a data table', () => {
    const texts: Record<string, number> = {};
    const [, second] = rules('nextTo', {
      ...titled, dataTable: { showHorizontalBorder: false, showVerticalBorder: false, showOutline: false, showKeys: false },
    }, texts);
    expect(texts.First).toBeGreaterThan(second + 10);
    expect(texts.Second).toBeGreaterThan(texts.First + 10);
  });

  it('use fewer value steps where the labels would touch', () => {
    const steps = (h: number): number => {
      const texts: Record<string, number> = {};
      rules('nextTo', { ...titled, valMax: 80, valAxisFontSizeHpt: 1000, valAxisFormatCode: '0"p"' }, texts, {}, h);
      const at = Object.entries(texts).filter(([text]) => text.endsWith('p')).map(([, y]) => y).sort((a, b) => a - b);
      for (let index = 1; index < at.length; index++) expect(at[index] - at[index - 1]).toBeGreaterThanOrEqual(8);
      return at.length;
    };
    for (let h = 150; h <= 320; h += 10) expect(steps(h)).toBeGreaterThan(1);
  });

  it.each([
    ['the second labels at the top', 'high', {}], ['the first axis deleted', 'nextTo', { catAxisHidden: true }],
    ['the first axis deleted and low labels', 'low', { catAxisHidden: true }],
  ] as const)('keep the order of the titles with %s', (_, position, extra) => {
    const texts: Record<string, number> = {};
    const { catAxisHidden } = extra as { catAxisHidden?: boolean };
    const [, second] = rules(position, { ...titled, ...extra }, texts);
    // One row of labels stands between the axis and the first title.
    if (catAxisHidden) expect(texts.A).toBeGreaterThan(second);
    expect(texts.First).toBeGreaterThan(second + 20);
    expect(texts.First).toBeLessThan(second + 36);
    expect(texts.Second - texts.First).toBeGreaterThan(15);
    expect(texts.Second - texts.First).toBeLessThan(26);
    expect(texts.Second).toBeLessThan(320);
  });
});
