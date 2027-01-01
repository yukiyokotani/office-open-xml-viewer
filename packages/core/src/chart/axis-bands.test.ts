import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { renderChart } from './renderer.js';

interface Drawn { text: string; left: number; right: number; y: number; turned: boolean }

/** Arial-like metrics: ascent 0.905 em, descent 0.212 em, digits 0.556 em, A and B 0.667 em. */
function draw(chart: ChartModel, w = 360, h = 216): { texts: Drawn[]; margins: number[] } {
  const texts: Drawn[] = [];
  let plot = [0, 0, 0, 0];
  const state: Record<string, unknown> = {
    font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textAlign: 'start', textBaseline: 'alphabetic',
  };
  const width = (text: string): number => {
    const px = Number.parseFloat(/([\d.]+)px/.exec(String(state.font))![1]);
    return [...text].reduce((sum, char) => sum + (char === '.' ? 0.278 : char === 'A' || char === 'B' ? 0.667 : 0.556), 0) * px;
  };
  let turn = 0;
  let origin = [0, 0];
  const saved: Array<[number, number[]]> = [];
  const ctx = new Proxy(state, {
    get(target, prop: string) {
      if (prop in target) return target[prop];
      if (prop === 'measureText') {
        const px = Number.parseFloat(/([\d.]+)px/.exec(String(state.font))![1]);
        return (text: string) => ({
          width: width(text), fontBoundingBoxAscent: 0.905 * px, fontBoundingBoxDescent: 0.212 * px,
        });
      }
      if (prop === 'save') return () => saved.push([turn, origin]);
      if (prop === 'restore') return () => { [turn, origin] = saved.pop() ?? [0, [0, 0]]; };
      if (prop === 'translate') return (x: number, y: number) => { origin = [origin[0] + x, origin[1] + y]; };
      if (prop === 'rotate') return (angle: number) => { turn += angle; };
      if (prop === 'fillText') {
        return (text: string, x: number, y: number) => {
          const size = width(text);
          const left = origin[0] + x - (state.textAlign === 'center' ? size / 2 : state.textAlign === 'right' ? size : 0);
          texts.push({ text, left, right: left + size, y: origin[1] + y, turned: Math.abs(turn) > 0.1 });
        };
      }
      if (prop === 'fillRect') {
        return (...rect: number[]) => { if (String(state.fillStyle).toUpperCase() === '#ABCDEF') plot = rect; };
      }
      if (prop === 'getLineDash') return () => [];
      return () => undefined;
    },
    set(target, prop: string, value) { target[prop] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderChart(ctx, chart, { x: 0, y: 0, w, h }, 1);
  const [px, py, pw, ph] = plot;
  return { texts, margins: [px, py, w - px - pw, h - py - ph] };
}

const series = (values: number[], over: Partial<ChartSeries> = {}): ChartSeries =>
  ({ name: 'S', color: '4472C4', values, showMarker: false, ...over });

function model(over: Partial<ChartModel> = {}): ChartModel {
  const chartType = over.chartType ?? 'clusteredBar';
  return {
    chartType, title: null, categories: ['A', 'B'],
    series: chartType === 'stock' ? [series([2.4, 2]), series([1, 1]), series([2, 1.5])] : [series([2, 1.5])],
    showDataLabels: false, valMin: 0, valMax: 2.5, valAxisMajorUnit: 0.5,
    catAxisTitle: null, valAxisTitle: null, catAxisHidden: false, valAxisHidden: false,
    catAxisLineHidden: false, valAxisLineHidden: false, plotAreaBg: 'ABCDEF', chartBg: null,
    showLegend: false, legendPos: null, catAxisCrossBetween: 'between',
    valAxisMajorTickMark: 'out', catAxisMajorTickMark: 'out',
    titleFontSizeHpt: null, titleFontColor: null, titleFontFace: null,
    catAxisFontSizeHpt: 1000, valAxisFontSizeHpt: 1000, dataLabelFontSizeHpt: null,
    subtotalIndices: [], valAxisMajorGridlines: false,
    ...(chartType === 'scatter' ? { categories: ['1', '2'], catAxisMin: 0, catAxisMax: 2.5, catAxisMajorUnit: 0.5 } : {}),
    ...over,
  };
}

const FAMILIES = ['clusteredBar', 'line', 'area', 'stock', 'scatter'];

/** Left, top, right and bottom margin of the plot in points, from PDFs of Word
 *  for Windows with Arial. Canvas reports no line gap, 0.03 em of Arial. */
function expectMargins(over: Partial<ChartModel>, [left, top, right, bottom]: number[], within = 0.7): void {
  const { margins } = draw(model(over));
  const what = JSON.stringify({ ...over, series: undefined, got: margins.map(value => Number(value.toFixed(1))) });
  [left, top, right, bottom].forEach((expected, side) => {
    expect(Math.abs(margins[side] - expected), what).toBeLessThan(within);
  });
}

describe('automatic space of axis labels and titles in classic 2-D charts', () => {
  it.each(FAMILIES)('%s: labels, deleted axes and titles', (chartType) => {
    const right = chartType === 'scatter' ? 17.9 : 11;
    expectMargins({ chartType }, [29, 11, right, 23.7]);
    expectMargins({ chartType, catAxisHidden: true }, [29, 11, 11, 11]);
    // The first label of a scatter chart is centred on the left end of the plot.
    expectMargins({ chartType, valAxisHidden: true }, [chartType === 'scatter' ? 13.8 : 11, 11, right, 23.7]);
    expectMargins({ chartType, catAxisTickLabelPos: 'none', valAxisTickLabelPos: 'none' }, [11, 11, 11, 11]);
    expectMargins({
      chartType, catAxisTitle: 'Quarter', valAxisTitle: 'Amount',
      catAxisTitleFontSizeHpt: 1000, valAxisTitleFontSizeHpt: 1000,
    }, [49.5, 11, right, 44.2], 1);
  });

  it.each(FAMILIES)('%s: long value labels stand inside the chart', (chartType) => {
    const { texts, margins } = draw(model({
      chartType, valMax: 3_000_000, valAxisMajorUnit: 500_000,
      series: Array.from({ length: chartType === 'stock' ? 3 : 1 }, () => series([2_000_000, 1_500_000])),
    }));
    expect(texts.find(entry => entry.text === '3000000')!.left).toBeCloseTo(6.1, 6);
    expect(Math.abs(margins[0] - 54)).toBeLessThan(0.7);
  });

  it('follows the font size and c:lblOffset, not the ticks', () => {
    expectMargins({ catAxisFontSizeHpt: 2000, valAxisFontSizeHpt: 2000 }, [51.5, 16.2, 11, 41], 1);
    expectMargins({ catAxisLabelOffsetPercent: 0 }, [29, 11, 11, 20.7]);
    expectMargins({ catAxisLabelOffsetPercent: 300 }, [29, 11, 11, 29.6], 1);
    expectMargins({ valAxisMajorTickMark: 'none', catAxisMajorTickMark: 'cross' }, [29, 11, 11, 23.7]);
    expectMargins({ chartType: 'clusteredBarH', catAxisLabelOffsetPercent: 300 }, [27.8, 11, 17.9, 23.7]);
  });

  it('places horizontal bars and their titles', () => {
    const chartType = 'clusteredBarH';
    expectMargins({ chartType }, [21.8, 11, 17.9, 23.7]);
    expectMargins({
      chartType, catAxisTitle: 'Quarter', valAxisTitle: 'Amount',
      catAxisTitleFontSizeHpt: 1000, valAxisTitleFontSizeHpt: 1000,
    }, [42.3, 11, 17.9, 44.2], 1);
    // Categories next to an axis inside the plot stand beside it.
    const { texts, margins } = draw(model({ chartType, valMin: -2.5, series: [series([2, -1.5])] }));
    const axisX = margins[0] + (360 - margins[0] - margins[2]) / 2;
    expect(texts.find(entry => entry.text === 'A')!.right).toBeCloseTo(axisX - 0.75 * 11.17 - 0.5, 6);
    // Only half of the first value label stands left of the plot.
    const first = texts.find(entry => entry.text === '-2.5')!;
    expect(margins[0]).toBeCloseTo(11 + (first.right - first.left) / 2, 6);
  });

  it('keeps the names of horizontal bars beside an authored plot whole up to the edge', () => {
    const chart = (name: string) => model({
      chartType: 'clusteredBarH', categories: [name, 'B'],
      plotAreaManualLayout: { layoutTarget: 'inner', xMode: 'edge', yMode: 'edge', x: 0.2, y: 0.1, w: 0.7, h: 0.7 },
    });
    // 72 pt, less the gap of 8.8 pt and 1.1 pt at the edge, hold 11 characters of 5.56 pt.
    const { texts, margins } = draw(chart('CCCCCCCCCCC'));
    expect(margins[0]).toBeCloseTo(72, 6);
    expect(texts.find(entry => entry.text === 'CCCCCCCCCCC')!.left).toBeGreaterThan(0);
    expect(draw(chart('CCCCCCCCCCCC')).texts.filter(entry => /^C+$/.test(entry.text)).map(entry => entry.text))
      .toEqual(['CCCCCCCCCCC', 'C']);
  });

  it.each(['clusteredBar', 'line', 'stock'])('%s: gives turned category labels their length', (chartType) => {
    const at = (degrees: number, name = 'CCCCCC') => draw(model({
      chartType, categories: [name, 'B'], catAxisLabelRotation: degrees * 60_000,
    })).margins[3];
    // Word, -90°: the longest name, its gap from the axis and 6.1 pt.
    expect(at(-90)).toBeCloseTo(6.1 + 6 * 5.56 + 11.17 / 2 + 0.5, 1);
    expect(at(-45)).toBeCloseTo(6.1 + (6 * 5.56 + 11.17) * Math.SQRT1_2 + 11.17 / 2 + 0.5, 1);
    // The plot keeps most of the height beside long names.
    expect(at(-90, 'C'.repeat(80))).toBeLessThan(216 / 2);
    // PowerPoint: the same for either sign (control chart-2332-turned).
    for (const angle of [20, 45, 90]) expect(at(angle)).toBeCloseTo(at(-angle), 6);
  });

  it('keeps room for labels centred on the ends of an axis', () => {
    const { texts, margins } = draw(model({
      chartType: 'line', catAxisCrossBetween: 'midCat', categories: ['A', 'LONG LAST LABEL'],
    }));
    const last = texts.find(entry => entry.text === 'LONG LAST LABEL')!;
    expect(margins[2]).toBeCloseTo(11 + (last.right - last.left) / 2, 6);
    expect(last.right).toBeCloseTo(360 - 11, 6);
  });

  it('writes the axis titles where Word does', () => {
    const { texts } = draw(model({
      catAxisTitle: 'Quarter', valAxisTitle: 'Amount', catAxisTitleFontSizeHpt: 1000, valAxisTitleFontSizeHpt: 1000,
    }));
    // The centre is half a line inside 12.3 pt.
    expect(texts.find(entry => entry.text === 'Quarter')!.y).toBeCloseTo(216 - 12.3 - 11.17 / 2, 1);
    const value = texts.find(entry => entry.text === 'Amount')!;
    expect(value.turned).toBe(true);
    expect((value.left + value.right) / 2).toBeCloseTo(12.3 + 11.17 / 2, 1);
  });

  describe('wraps an axis title by the size of the chart', () => {
    // Characters are 5.56 pt wide: 29 fit in 0.77 of 216 pt and 49 in 0.77 of 360 pt.
    const LONG = 'sales of goods in all our shops today';
    const inner = { layoutTarget: 'inner', xMode: 'edge', yMode: 'edge', x: 0.3, y: 0.3, w: 0.4, h: 0.3 } as const;
    const second = {
      min: 0, max: 8, majorUnit: 4, hidden: false, lineHidden: false, majorTickMark: 'out', fontSizeHpt: 1000,
    };
    const value = { valAxisTitle: LONG, valAxisTitleFontSizeHpt: 1000 };
    const titles = (chart: Partial<ChartModel>) => draw(model(chart)).texts.filter(({ text }) => /[a-z]/.test(text));

    it.each([
      ['a value axis', value],
      ['a value axis beside a small plot', { ...value, plotAreaManualLayout: inner }],
      ['a second value axis', {
        series: [series([2, 1.5]), series([4, 8], { seriesType: 'line', useSecondaryAxis: true })],
        secondaryValAxis: { ...second, title: LONG, titleFontSizeHpt: 1000 },
      }],
      ['the category axis of horizontal bars', {
        chartType: 'clusteredBarH', catAxisTitle: LONG, catAxisTitleFontSizeHpt: 1000,
      }],
    ] as [string, Partial<ChartModel>][])('%s', (_, chart) => {
      expect(titles(chart).map(({ text }) => text)).toEqual(['sales of goods in all our', 'shops today']);
    });

    it('keeps a line that is longer than the plot, from its start on', () => {
      const [title, ...rest] = titles({
        catAxisTitle: LONG, catAxisTitleFontSizeHpt: 1000, plotAreaManualLayout: inner,
      });
      expect(rest).toEqual([]);
      expect(title.text).toBe(LONG);
      expect(title.left).toBeCloseTo(0.3 * 360 + 3, 6);
    });

    it('ends the last of the lines that fit with an ellipsis', () => {
      const lines = titles({ catAxisTitle: `${LONG} `.repeat(5).trim(), catAxisTitleFontSizeHpt: 1000 });
      expect(lines).toHaveLength(3);
      expect(lines[2].text).toMatch(/[a-z]…$/);
      expect(lines[1].y - lines[0].y).toBeCloseTo(11.17, 6);
    });

    it('leaves the steps of the value axis', () => {
      const steps = (catAxisTitle: string) => draw(model({
        valMin: null, valMax: null, valAxisMajorUnit: null, series: [series([4.3, 2])],
        catAxisTitle, catAxisTitleFontSizeHpt: 1000,
      }), 360, 160).texts.filter(({ text }) => /^\d/.test(text)).map(({ text }) => text);
      expect(steps(`${LONG} ${LONG}`)).toEqual(steps('sales'));
    });
  });

  it('wraps names beside horizontal bars in the room of an authored plot', () => {
    const names = (h: number, name = 'Not in any list') => draw(model({
      chartType: 'clusteredBarH', categories: ['A', name],
      plotAreaManualLayout: { layoutTarget: 'inner', xMode: 'edge', yMode: 'edge', x: 0.2, y: 0.1, w: 0.7, h },
    })).texts.filter(({ text }) => /[a-z…]/.test(text));
    const lines = names(0.7);
    expect(lines.map(({ text }) => text)).toEqual(['Not in any', 'list']);
    expect((lines[0].left + lines[0].right) / 2).toBeCloseTo((lines[1].left + lines[1].right) / 2, 6);
    // As many whole lines as the category is high, at least one.
    expect(names(0.18).map(({ text }) => text)).toEqual(['Not in any…']);
    // Inside a word that is too wide alone.
    expect(names(0.7, 'Unclassifiable').map(({ text }) => text)).toEqual(['Unclassifia', 'ble']);
  });

  it('gives a second value axis its labels and title', () => {
    const second = {
      min: 0, max: 8, majorUnit: 4, hidden: false, lineHidden: false, majorTickMark: 'out', fontSizeHpt: 1000,
    };
    const chart = (title: string | null) => model({
      series: [series([2, 1.5]), series([4, 8], { seriesType: 'line', useSecondaryAxis: true })],
      secondaryValAxis: { ...second, title, titleFontSizeHpt: 1000 },
    });
    const plain = draw(chart(null)).margins[2];
    expect(Math.abs(plain - 20.7)).toBeLessThan(0.7);
    expect(draw(chart('Second')).margins[2] - plain).toBeCloseTo(9 + 11.17, 1);
  });

  it.each(['l', 'r', 't', 'b'] as const)('keeps a low surface chart and its legend at %s', (legendPos) => {
    const { texts } = draw(model({
      chartType: 'surface', categories: ['A', 'B', 'C'], showLegend: true, legendPos,
      series: ['P', 'Q', 'R'].map((name, i) => series([1, 2, 1.5].map(value => value + i / 4), { name })),
    }), 137, 80);
    expect(texts.length).toBeGreaterThan(0);
  });
});

describe('automatic value axes of low charts', () => {
  const auto = { valMin: null, valMax: null, valAxisMajorUnit: null };
  const numbers = (chart: ChartModel, h: number): number[] =>
    draw(chart, 240, h).texts.map(({ text }) => Number.parseFloat(text)).filter(value => !Number.isNaN(value));

  it('keeps the values across zero on the axis', () => {
    const chart = model({
      ...auto, categories: ['A', 'B', 'C', 'D'], series: [series([-5, 3, 10, 4])],
      title: 'Title', titleFontSizeHpt: 1400, showLegend: true, legendPos: 'b', legendFontSizeHpt: 1000,
    });
    expect(numbers(chart, 108)).toEqual([-20, 0, 20]);
    expect(numbers(chart, 216)).toEqual([-6, -4, -2, 0, 2, 4, 6, 8, 10, 12]);
  });

  it.each([
    ['clusteredBar', {}], ['stackedBarPct', {}], ['line', {}], ['area', {}], ['scatter', { categories: ['1', '2'] }],
    ['clusteredBar', {
      series: [series([-2, 3]), series([-30, 70], { useSecondaryAxis: true, seriesType: 'line' })],
      secondaryValAxis: { hidden: false, min: null, max: null, title: null, fontSizeHpt: 1000 },
    }],
  ] as Array<[string, object]>)('draws finite labels in charts of any height (%s %#)', (chartType, over) => {
    for (let h = 10; h <= 150; h += 5) {
      const labels = numbers(model({ ...auto, chartType, series: [series([-2, 3])], ...over } as Partial<ChartModel>), h);
      expect(labels.every(value => Math.abs(value) <= 200), `${h} pt: ${labels}`).toBe(true);
    }
  });
});

describe('automatic minimum of a value axis', () => {
  const auto = { valMin: null, valMax: null, valAxisMajorUnit: null, categories: ['A', 'B', 'C'] };
  const ends = (over: Partial<ChartModel>): number[] => {
    const numbers = draw(model({ ...auto, ...over })).texts
      .map(({ text }) => Number.parseFloat(text)).filter(value => !Number.isNaN(value));
    return [Math.min(...numbers), Math.max(...numbers), numbers.length - 1];
  };

  // Word's axis for the values, with the same number of intervals.
  const rows: Array<[number[], number[]]> = [
    [[95, 103, 99], [90, 104, 7]], [[100, 118, 110], [90, 120, 6]], [[100, 120, 110], [90, 125, 7]],
    [[100, 121, 110], [0, 140, 7]], [[0.95, 0.97, 0.96], [0.94, 0.975, 7]], [[1000, 1010, 1005], [994, 1012, 9]],
    [[-95, -103, -99], [-104, -90, 7]], [[52, 60, 57], [48, 62, 7]], [[2000, 2350, 2210], [1800, 2400, 6]],
    [[100, 100, 100], [0, 120, 6]],
  ];
  it.each(rows.flatMap(([values, expected]) => (
    ['clusteredBar', 'line', 'area'].map(chartType => ({ chartType, values, expected }))
  )))('follows the values in a $chartType chart of $values', ({ chartType, values, expected }) => {
    expect(ends({ chartType, series: [series(values)] })).toEqual(expected);
  });

  it('follows the values of horizontal bars and of a line drawn with columns', () => {
    expect(ends({ chartType: 'clusteredBarH', series: [series([95, 103, 99])] }).slice(0, 2)).toEqual([90, 104]);
    expect(ends({ series: [series([95, 103, 99]), series([103, 95, 99], { seriesType: 'line' })] })).toEqual([90, 104, 7]);
  });

  it('follows every sum of a stack', () => {
    expect(ends({ chartType: 'stackedBar', series: [series([95, 103, 99]), series([5, 5, 5])] })).toEqual([85, 110, 5]);
    expect(ends({ chartType: 'stackedBar', series: [series([50, 50, 50]), series([50, 50, 50])] })[0]).toBe(0);
  });

  it('follows the values of a stock chart', () => {
    const stock = [[119, 115, 118], [100, 104, 105], [110, 111, 109]];
    expect(ends({ chartType: 'stock', series: stock.map(values => series(values)) })).toEqual([90, 125, 7]);
  });

  it('does not count a missing value as zero', () => {
    expect(ends({ series: [series([95, null as unknown as number, 103])] })).toEqual([90, 104, 7]);
  });

  it('starts at zero in percent stacks and without values', () => {
    expect(ends({ chartType: 'stackedBarPct', series: [series([95, 103, 99])] }).slice(0, 2)).toEqual([0, 100]);
    expect(ends({ series: [series([])] })[0]).toBe(0);
  });
});
