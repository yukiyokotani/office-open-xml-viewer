// Labels of nonlinear trendlines as in the PowerPoint control exports
// chart-2332-trend2 and chart-2332-trend3.
import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries, ChartTrendline } from '../types/chart';
import { fitTrendline } from './axis-scale.js';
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
    fillText: (text: string, x: number, y: number) => { texts.push({ text, x, y, size: size() }); },
  };
  renderChart(new Proxy(state, {
    get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D, {
    chartType: 'line', title: null, categories: ['A', 'B', 'C', 'D', 'E'], showDataLabels: false, showLegend: false,
    catAxisHidden: true, valAxisHidden: true, valMin: 0, valMax: 80, subtotalIndices: [],
    series: [{ name: 'S', values, color: '0000AA', trendLines: [{ trendlineType, lineColor: 'CC0001', dispEq: true, labelFontSizeHpt: 900, ...extra }] } as unknown as ChartSeries],
    ...chart,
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

describe('the label of a nonlinear trendline', () => {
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
    // The General format, on lines there.
    ['log', {}, A.map(value => value * 98765.4321), 'y = 1E+06ln(x) + 3E+06'],
    ['poly', { order: 2 }, A.map(value => value / 9876543), 'y = 7E-08x{2} + 2E-07x + 3E-06'],
    // Inferred from lines: factors of one and zero terms.
    ['poly', { order: 2 }, [1, 4, 9, 16, 25], 'y = x{2}'],
    ['poly', { order: 2 }, [8, 5, 0, -7, -16], 'y = -x{2} + 9'],
    ['log', r2, [5, 5, 5, 5, 5], 'y = 5.000|R² = #N/A'],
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

  it('ends 9 pt before the end of the line and is centred on it', () => {
    const { texts, end } = draw('log', r2);
    const right = ({ text, x }: Text): number => x + text.length * 4.5;
    const equation = texts.slice(0, -1), [rSquared] = texts.slice(-1);
    expect(right(equation.at(-1)!)).toBeCloseTo(end![0] - 9, 6);
    expect((rSquared.x + right(rSquared)) / 2).toBeCloseTo((equation[0].x + right(equation.at(-1)!)) / 2, 6);
    // Two lines of one height, top aligned.
    expect(rSquared.y).toBeCloseTo(end![1], 6);
  });

  it('has neither line nor label beside a zero for an exponential', () => {
    const { texts, end } = draw('exp', {}, [30, 45, 0, 25, 70]);
    expect([texts, end]).toEqual([[], undefined]);
  });
});

it('draws the curve through a forced intercept', () => {
  for (const type of ['exp', 'poly']) {
    const curve = fitTrendline([1, 2, 3, 4, 5], A, type, { intercept: 20, backward: 1 });
    expect(curve.xs[0]).toBe(0);
    expect(curve.ys[0]).toBeCloseTo(20, 9);
  }
});
