// Labels of trendlines as in the Office control exports chart-2332-trend2,
// chart-2332-trend3 (PowerPoint) and chart-2332-trendlabels (Excel, Word and
// PowerPoint).
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries, ChartTrendline } from '../types/chart';
import { fitTrendline, fitTrendlineCurve, linearTrendlineStats } from './axis-scale.js';
import { renderChart } from './renderer.js';

const A = [30, 45, 60, 25, 70], DOWN = [70, 42, 30, 26, 20];
interface Text { text: string; x: number; y: number; size: number }

function draw(trendlineType: string, extra: Partial<ChartTrendline> = {}, values = A, chart: object = {}): { texts: Text[]; end?: [number, number] } {
  const texts: Text[] = [];
  let points: [number, number][] = [], end: [number, number] | undefined;
  const state: Record<string, unknown> = { font: '10px sans-serif' };
  const size = (): number => parseFloat(/([\d.]+)px/.exec(String(state.font))![1]);
  const calls: Record<string, unknown> = {
    measureText: (text: string) => ({ width: text.length * size() / 2 }), getLineDash: () => [],
    beginPath: () => { points = []; },
    moveTo: (x: number, y: number) => { points.push([x, y]); }, lineTo: (x: number, y: number) => { points.push([x, y]); },
    stroke: () => { if (state.strokeStyle === '#CC0001') end = points.at(-1); },
    fillText: (text: string, x: number, y: number) => { const width = text.length * size() / 2;
      texts.push({ text, x: x - (state.textAlign === 'center' ? width / 2 : state.textAlign === 'right' ? width : 0), y, size: size() }); },
  };
  renderChart(new Proxy(state, {
    get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D, {
    chartType: 'line', title: null, categories: ['A', 'B', 'C', 'D', 'E'], showDataLabels: false, showLegend: false,
    catAxisHidden: true, valAxisHidden: true, valMin: 0, valMax: 80, subtotalIndices: [],
    series: [{ name: 'S', values, color: '0000AA', trendLines: [{ trendlineType, lineColor: 'CC0001', dispEq: true, labelFontSizeHpt: 900, ...extra }] } as unknown as ChartSeries],
    ...chart, ...('first' in chart ? {
      chartType: 'scatter', series: [{ name: 'S', values, categories: values.map((_, index) => String(Number(chart.first) + index)), trendLines: [{ trendlineType, lineColor: 'CC0001', dispEq: true, labelFontSizeHpt: 900, ...extra }] }],
    } : {}),
  } as unknown as ChartModel, { x: 0, y: 0, w: 480, h: 320 }, 1);
  return { texts, end };
}
/** Raised text in braces, a second line after a bar. */
const label = (...args: Parameters<typeof draw>): string => {
  const { texts } = draw(...args);
  return texts.map(({ text, size, y }, index) =>
    `${index && size > 8 && y > texts[0].y ? '|' : ''}${size < 8 ? `{${text}}` : text}`).join('');
};
const r2 = { dispRSqr: true, labelFormatCode: '0.000' };

describe('the label of a trendline', () => {
  it.each([
    ['poly', { order: 2 }, A, 'y = 0.7143x{2} + 1.7143x + 33'],
    ['poly', { order: 3, ...r2 }, A, 'y = 6.667x{3} - 59.286x{2} + 159.048x - 79.000|R² = 0.685'],
    ['poly', { order: 2, intercept: 10, ...r2 }, A, 'y = -1.786x{2} + 18.214x + 10.000|R² = 0.209'],
    ['poly', { order: 4, labelFormatCode: '0.00' }, A, 'y = 7.50x{4} - 83.33x{3} + 312.50x{2} - 451.67x + 245.00'],
    ['exp', {}, A, 'y = 30.627e{0.1107x}'],
    ['exp', r2, DOWN, 'y = 83.410e{-0.299x}|R² = 0.949'],
    ['exp', { intercept: 20, ...r2 }, A, 'y = 20.000e{0.227x}|R² = 0.257'],
    ['log', {}, A, 'y = 14.981ln(x) + 31.656'],
    ['log', r2, DOWN, 'y = -30.769ln(x) + 67.061|R² = 0.973'],
    ['power', {}, A, 'y = 32.408x{0.2877}'],
    ['power', r2, DOWN, 'y = 70.446x{-0.759}|R² = 0.998'],
    ['power', { labelFormatCode: '0' }, A, 'y = 32x{0}'],
    ['linear', {}, [1, 2, 3, 4, 5], 'y = x'],
    ['linear', {}, [8, 7, 6, 5, 4], 'y = -x + 9'],
    ['linear', { dispRSqr: true }, [5, 5, 5, 5, 5], 'y = 5|R² = #N/A'],
    ['linear', { intercept: 0, dispRSqr: true }, A, 'y = 13.636x|R² = 0.8487'],
    ['linear', { labelFormatCode: '#,##0.0' }, A.map(value => value * 98765), 'y = 592,590.0x + 2,765,420.0'],
    ['linear', {}, A.map(value => value * 98765.4321), 'y = 592593x + 3E+06'],
    ['linear', {}, A.map(value => value / 9876543), 'y = 6E-07x + 3E-06'],
    // Inferred: Office's text for a rate of zero.
    ['power', {}, [5, 5, 5, 5, 5], 'y = 5x{0}'],
    ['exp', {}, Array(7).fill(7.3), 'y = 7.3e{0x}'],
    ['linear', {}, Array(5).fill(-1.5), 'y = -1.5'],
    ['linear', {}, [1, 2, 3, 4, 5].map(value => value * 0.00015), 'y = 0.0002x'],
    // Rounding of the fit does not reach the format: the slope is 0.0000999….
    ['linear', {}, [1, 2, 3, 4, 5].map(value => value * 0.0001 + 7), 'y = 0.0001x + 7'],
    ['linear', r2, DOWN, 'y = -11.600x + 72.400|R² = 0.856'],
    ['linear', { labelFormatCode: '0.000' }, [30, 45, 60, 25], 'y = 40.000'],
    // Inferred: the General format of lines.
    ['log', {}, A.map(value => value * 98765.4321), 'y = 1E+06ln(x) + 3E+06'],
    ['poly', { order: 2 }, A.map(value => value / 9876543), 'y = 7E-08x{2} + 2E-07x + 3E-06'],
    // Inferred from lines: factors of one and zero terms.
    ['poly', { order: 2 }, [1, 4, 9, 16, 25], 'y = x{2}'],
    ['poly', { order: 2 }, [8, 5, 0, -7, -16], 'y = -x{2} + 9'],
    ['log', r2, [5, 5, 5, 5, 5], 'y = 5.000|R² = #N/A'],
    ['log', {}, [0.0001, 0.0001, 0.0001, 0.0001, 0.0001], 'y = 0.0001'],
    ['log', {}, Array(5).fill(999_999), 'y = 999999'],
    ['log', {}, Array(5).fill(1_000_000), 'y = 1E+06'],
    ['log', {}, Array(5).fill(0.00009), 'y = 9E-05'],
    ['exp', { intercept: 0 }, A, 'y = 30.627e{0.1107x}'],
  ] as [string, Partial<ChartTrendline>, number[], string][])('%s %o', (type, extra, values, expected) => {
    expect(label(type, extra, values)).toBe(expected);
  });

  it('shows R² alone, authored text as it is, and nothing unasked', () => {
    expect(label('exp', { ...r2, dispEq: false }, DOWN)).toBe('R² = 0.949');
    expect(label('exp', { labelText: 'My fit' })).toBe('My fit');
    expect(label('exp', { dispEq: false })).toBe('');
    expect(label('movingAvg', r2)).toBe('');
  });

  it('uses the format of the values when linked to them', () => {
    expect(label('log', { labelFormatSourceLinked: true, labelFormatCode: '0.000' }, A, {
      series: [{ name: 'S', values: A, valFormatCode: '0.0', trendLines: [{ trendlineType: 'log', dispEq: true, labelFormatSourceLinked: true, labelFormatCode: '0.000' }] }],
    })).toBe('y = 15.0ln(x) + 31.7');
  });

  it('shows authored runs as they are and regional separators', () => {
    expect(label('exp', { labelRichRuns: [{ text: 'My ' }, { text: 'fit' }] })).toBe('My fit');
    expect(label('exp', {}, A, { regionalFormat: 'de-DE' })).toBe('y = 30,627e{0,1107x}');
    expect(label('log', { labelFormatCode: '0.000' }, A, { regionalFormat: 'de-DE' })).toBe('y = 14,981ln(x) + 31,656');
  });

  it('keeps every power beside large x values', () => {
    const at = (first: number, order: number): string => label('poly', { order }, [30, 45, 60, 25, 70, 55, 40, 65], {
      first,
    });
    for (const first of [2017, 45_000, 10_000]) {
      for (const order of [2, 3, 4, 5, 6]) expect(at(first, order)).toContain(`x{${order}}`);
    }
  });

  it('shows no rounding of the fit beside years or dates', () => {
    expect(label('linear', {}, [1.1, 2.3, 2.3, 1.1], { first: 2017 })).toBe('y = 1.7');
    expect(label('linear', {}, [2017, 2018, 2019, 2020, 2021].map(x => x * 1.1), { first: 2017 })).toBe('y = 1.1x');
    expect(label('linear', {}, Array(7).fill(1.1), {
      catAxisIsDate: true, categories: Array.from({ length: 7 }, (_, index) => String(45000 + index)),
    })).toBe('y = 1.1');
  });

  it('has a rate of zero for equal values, whatever their logarithm', () => {
    for (const value of [1.1, 2.3, 7.3, 14.1]) {
      for (const type of ['exp', 'power']) {
        for (const count of [5, 7]) expect(label(type, {}, Array(count).fill(value))).toMatch(/\{0x?\}$/);
      }
    }
  });

  it('starts an equation wider than the chart at its edge', () => {
    const { texts } = draw('poly', { order: 6, labelFontSizeHpt: 1500 }, [30, 45, 60, 25, 70, 55, 40, 65], { first: 1 });
    expect(texts[0].text).toBe('y = ');
    expect(texts[0].x).toBeGreaterThanOrEqual(0);
    expect(texts[0].x).toBeLessThan(20);
  });

  it('keeps 7.5 pt from the top of the plot', () => {
    const at = (value: number): number => draw('linear', {}, Array(5).fill(value)).texts[0].y;
    // The end at 70 of 80 has room for the label, and the scale gives the top.
    const top = at(40) - (at(40) - at(50)) * 4 + 9 * 1.2 / 2;
    expect(at(80)).toBeCloseTo(top + 7.5, 6);
  });

  it('starts the lines of authored text at one place', () => {
    const [first, second] = draw('linear', { labelText: 'A long line\nshort' }).texts;
    expect(second.x).toBe(first.x);
  });

  it('counts the x of a date axis in serials', () => {
    // PowerPoint shows 0.000 for the factor of case trend2-19.
    expect(label('exp', { labelFormatCode: '0.000' }, A, {
      catAxisIsDate: true, categories: ['45000', '45001', '45003', '45006', '45007'],
    })).toBe('y = 0.000e{0.036x}');
  });

  it('ends 9 pt before the end of the line and is centred on it', () => {
    const { texts, end } = draw('log', r2);
    const right = ({ text, x }: Text): number => x + text.length * 4.5;
    const equation = texts.slice(0, -1), [rSquared] = texts.slice(-1);
    expect(right(equation.at(-1)!)).toBeCloseTo(end![0] - 9, 6);
    expect((rSquared.x + right(rSquared)) / 2).toBeCloseTo((equation[0].x + right(equation.at(-1)!)) / 2, 6);
    // Two lines of one height, top aligned.
    expect(rSquared.y).toBeCloseTo(end![1], 6);
  });

  it('keeps its text there inside authored insets', () => {
    const insets = { labelTextBodyAuthored: true, labelTextRInsEmu: 63_500, labelTextTInsEmu: 63_500 };
    const rising = [1, 2, 3, 4, 5], top = { valMin: 0, valMax: 5 };
    const plain = draw('linear', {}, rising, top).texts[0], inset = draw('linear', insets, rising, top).texts[0];
    expect(inset.x).toBeCloseTo(plain.x, 6);
    expect(inset.y).toBeCloseTo(plain.y, 6);
  });

  it('has neither line nor label beside a zero for an exponential', () => {
    const { texts, end } = draw('exp', {}, [30, 45, 0, 25, 70]);
    expect([texts, end]).toEqual([[], undefined]);
  });
});

it('has no R² for values that are all alike, whatever their rounding', () => {
  for (const type of ['log', 'exp', 'poly']) {
    for (const value of [0.1, 0.7, 1.1, 2.3]) {
      expect(fitTrendlineCurve([1, 2, 3, 4, 5, 6, 7], Array(7).fill(value), type)!.rSquared).toBeNaN();
      expect(linearTrendlineStats([1, 2, 3, 4, 5, 6, 7], Array(7).fill(value), 5)!.rSquared).toBeNaN();
    }
  }
});

describe('a trendline over dates', () => {
  // PowerPoint control export chart-review. The constant beside ln(x) reads
  // 6.0402E+06 there, a rounding of its own: the fit gives 6040274.
  const DAYS = [45000, 45001, 45003, 45006, 45007], MONTHS = [44927, 44958, 44986, 45017, 45047];
  const V = [10, 25, 45, 70, 110];
  const on = (categories: number[], chart: object = {}) => ({
    catAxisIsDate: true, categories: categories.map(String), valMax: 120, ...chart,
  });
  const months = on(MONTHS, { catAxisBaseTimeUnit: 'months' });

  it.each([
    ['linear', { intercept: 0 }, on(DAYS), 'y = 1.1555E-03x|R² = 6.8461E-01'],
    ['linear', { intercept: 20 }, on(DAYS), 'y = 7.1110E-04x + 2.0000E+01|R² = 9.3700E-01'],
    ['linear', { intercept: 0 }, months, 'y = 1.1566E-03x|R² = 6.8541E-01'],
    ['exp', {}, on(DAYS), 'y = 0.0000E+00e{2.9277E-01x}|R² = 9.5704E-01'],
    ['exp', { intercept: 5 }, on(DAYS), 'y = 5.0000E+00e{4.5464E-05x}|R² = 9.3701E-01'],
    ['log', {}, on(DAYS), 'y = 5.6375E+05ln(x) - 6.0403E+06|R² = 9.3700E-01'],
    ['poly', { order: 2, intercept: 0 }, on(DAYS), 'y = 2.7833E-04x{2} - 1.2525E+01x|R² = 9.3701E-01'],
    ['exp', {}, months, 'y = 0.0000E+00e{1.9478E-02x}|R² = 9.8260E-01'],
  ] as [string, Partial<ChartTrendline>, object, string][])('of type %s %o has its equation and R²', (type, extra, chart, expected) => {
    expect(label(type, { dispRSqr: true, labelFormatCode: '0.0000E+00', ...extra }, V, chart)).toBe(expected);
  });

  it.each([
    ['linear', { intercept: 0 }, on(DAYS), 52], ['linear', { intercept: 0 }, months, 52.1],
    ['exp', { intercept: 5 }, on(DAYS), 38.7], ['log', {}, on(DAYS), 97], ['poly', { order: 2 }, on(DAYS), 101.2],
    // Drawn here although PowerPoint, whose constant underflows, draws no line.
    ['exp', {}, on(DAYS), 111],
  ] as [string, Partial<ChartTrendline>, object, number][])('of type %s %o ends where its equation says', (type, extra, chart, value) => {
    const at = (level: number): number => draw('linear', {}, Array(5).fill(level), chart).end![1];
    const { end } = draw(type, extra, V, chart);
    expect((at(0) - end![1]) / (at(0) - at(100)) * 100).toBeCloseTo(value, 0);
  });
});

it('measures R² against an intercept of 0, but by correlation for another one', () => {
  // Both are those of the control export above.
  const xs = [1, 2, 3], ys = [11, 12, 14];
  expect(linearTrendlineStats(xs, ys, 0)!.rSquared).toBeCloseTo(1 - (461 - 77 ** 2 / 14) / 461, 9);
  expect(linearTrendlineStats(xs, ys, 10)!.rSquared).toBe(linearTrendlineStats(xs, ys)!.rSquared);
});

it('fits a forced intercept exactly far from zero', () => {
  const xs = [2017, 2018, 2019, 2020, 2021, 2022, 2023, 2024];
  const curve = fitTrendlineCurve(xs, xs.map(x => 7 + 3 * x - 0.002 * x ** 2 + 1e-6 * x ** 3), 'poly', 3, 7)!;
  [7, 3, -0.002, 1e-6].forEach((value, power) => expect(curve.coefficients[power] / value).toBeCloseTo(1, 6));
  expect(curve.rSquared).toBeCloseTo(1, 9);
  // A point at the intercept itself does not count towards the order.
  expect(fitTrendlineCurve([0, 1, 2], [9, 3, 5], 'poly', 6, 7)!.coefficients).toHaveLength(3);
});

it('draws the curve through a forced intercept', () => {
  for (const type of ['exp', 'poly']) {
    const curve = fitTrendline([1, 2, 3, 4, 5], A, type, { intercept: 20, backward: 1 });
    expect(curve.xs[0]).toBe(0);
    expect(curve.ys[0]).toBeCloseTo(20, 9);
  }
});
