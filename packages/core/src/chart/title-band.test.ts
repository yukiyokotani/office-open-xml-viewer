import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartTextRun } from '../types/chart';
import { renderChart } from './renderer.js';
import { officeTitleBand } from './shared/title.js';

interface TitleCall { text: string; x: number; y: number }

/** Half an em per character; a font box of 0.9 em over and 0.2 em under the
 *  baseline, 1.1 and 0.4 em in the face `Tall`. */
function recorder() {
  const texts: TitleCall[] = [];
  const lines: number[] = [];
  const state: Record<string, unknown> = { font: '10px sans-serif', textAlign: 'start', globalAlpha: 1 };
  const stack: unknown[] = [];
  const width = (text: string) => String(text).length * Number(/([\d.]+)px/.exec(String(state.font))![1]) / 2;
  const ctx = new Proxy(state, {
    get(_t, prop: string) {
      if (prop in state) return state[prop];
      if (prop === 'save') return () => stack.push(state.font);
      if (prop === 'restore') return () => { state.font = stack.pop(); };
      if (prop === 'measureText') {
        return (text: string) => {
          const size = Number(/([\d.]+)px/.exec(String(state.font))![1]);
          const tall = String(state.font).includes('Tall');
          // As in a browser, the box is measured from the current baseline.
          const shift = state.textBaseline === 'middle' ? size * 0.35 : state.textBaseline === 'top' ? size * 0.8 : 0;
          return {
            width: width(text),
            fontBoundingBoxAscent: size * (tall ? 1.1 : 0.9) - shift,
            fontBoundingBoxDescent: size * (tall ? 0.4 : 0.2) + shift,
          };
        };
      }
      if (prop === 'fillText') {
        return (text: string, x: number, y: number) => {
          const left = state.textAlign === 'center' ? x - width(text) / 2 : state.textAlign === 'right' ? x - width(text) : x;
          texts.push({ text, x: left + width(text) / 2, y });
        };
      }
      if (prop === 'moveTo') return (_x: number, y: number) => { if (String(state.strokeStyle).toUpperCase() === '#FF00FF') lines.push(y); };
      if (prop.startsWith('create')) return () => ({ addColorStop() {} });
      return () => undefined;
    },
    set(_t, prop: string, value) { state[prop] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, texts, lines };
}

const model = (over: Partial<ChartModel>): ChartModel => ({
  chartType: 'clusteredBar', title: 'Title', titleFontSizeHpt: 1400,
  categories: ['A', 'B'], series: [{ name: 'S', values: [1, 2], color: '4472C4' }],
  catAxisFontSizeHpt: 1000, valAxisFontSizeHpt: 1000,
  valAxisMajorGridlines: true, valAxisGridlineColor: 'FF00FF', showLegend: false,
  ...over,
} as unknown as ChartModel);
const runs = (...parts: Partial<ChartTextRun>[]) => ({
  title: parts.map(part => part.text).join(''), titleRichRuns: parts as ChartTextRun[],
});
const draw = (over: Partial<ChartModel>, w = 480, h = 300) => {
  const rec = recorder();
  renderChart(rec.ctx, model(over), { x: 0, y: 0, w, h }, 1);
  return { ...rec, plotTop: Math.min(...rec.lines) };
};

describe('title of a classic 2-D chart', () => {
  it.each([800, 1400, 2400, 4400])('takes 9 pt and its line at %s hundredths of a point', (size) => {
    const line = size / 100 * 1.1;
    for (const h of [200, 400]) {
      const { texts, plotTop } = draw({ titleFontSizeHpt: size }, 480, h);
      const title = texts.find(call => call.text === 'Title')!;
      expect(title.y).toBeCloseTo(7.6 + size / 100 * 0.9, 9);
      expect(plotTop).toBeCloseTo(9 + line + draw({ title: null }, 480, h).plotTop, 9);
    }
  });

  it.each(['clusteredBar', 'line', 'area', 'scatter', 'pie', 'radar'])(
    'stands in the middle of a %s chart, also beside a legend', (chartType) => {
      for (const over of [{}, runs({ text: 'Title' })]) {
        for (const legend of [{ showLegend: false }, { showLegend: true, legendPos: 'r' }, { showLegend: true, legendPos: 'l' }]) {
          const { texts } = draw({ chartType, ...over, ...legend, categories: ['A', 'B', 'C'] } as Partial<ChartModel>);
          expect(texts.find(call => call.text === 'Title')).toMatchObject({ x: 240, y: 7.6 + 14 * 0.9 });
        }
      }
    });

  it.each(['clusteredBar', 'clusteredBarH', 'line', 'area', 'scatter', 'pie', 'doughnut', 'radar'])(
    'overlays a %s chart with <c:overlay val="1"/> at its place', (chartType) => {
      const over = {
        chartType, categories: ['A', 'B', 'C'], showLegend: true, legendPos: 't',
      } as Partial<ChartModel>;
      const others = (texts: TitleCall[]) => texts.filter(call => call.text !== 'Title');
      const none = draw({ ...over, title: null });
      const overlay = draw({ ...over, titleOverlay: true });
      expect(overlay.texts).toEqual([...none.texts, { text: 'Title', x: 240, y: 7.6 + 14 * 0.9 }]);
      expect(overlay.lines).toEqual(none.lines);
      const beside = draw({ ...over, titleOverlay: false });
      expect(beside).toMatchObject({ texts: draw(over).texts, lines: draw(over).lines });
      expect(others(beside.texts)).not.toEqual(none.texts);
    });

  it('breaks at 80 % of the chart width, one line box apart', () => {
    // 'aaaa bbbb' is 63 px wide: 80 % of 79 px holds it, of 78 px does not.
    const band = (w: number) => officeTitleBand(recorder().ctx, model(runs({ text: 'aaaa bbbb' })), w, 200, 1);
    expect(band(79).lines).toHaveLength(1);
    expect(band(78).lines).toHaveLength(2);
    expect(band(78).bandH - band(79).bandH).toBeCloseTo(14 * 1.1, 9);
  });

  it('also breaks a title without rich text', () => {
    const title = 'aaaa bbbb cccc';
    const lines = title.split(' ');
    const { texts, plotTop } = draw({ title }, 70);
    const drawn = lines.map(text => texts.find(call => call.text === text)!);
    expect(drawn.map(call => call.x)).toEqual([35, 35, 35]);
    expect(drawn[2].y - drawn[1].y).toBeCloseTo(14 * 1.1, 9);
    expect(plotTop - draw({ title: 'aaaa' }, 70).plotTop).toBeCloseTo(2 * 14 * 1.1, 9);
  });

  it('gives a line of several fonts the largest ascent and descent', () => {
    const { texts } = draw(runs({ text: 'big', fontSizeHpt: 2000 }, { text: 'Low', fontFace: 'Tall' }, { text: '\nnext' }));
    const [big, low, next] = ['big', 'Low', 'next'].map(text => texts.find(call => call.text === text)!);
    // 20 pt: 18 over and 4 under the baseline; 14 pt Tall: 15.4 and 5.6.
    expect(big.y).toBeCloseTo(7.6 + 18, 9);
    expect(low.y).toBe(big.y);
    expect(next.y).toBeCloseTo(7.6 + 18 + 5.6 + 14 * 0.9, 9);
  });

  it('has no band without a title', () => {
    expect(officeTitleBand(recorder().ctx, model({ title: null }), 300, 200, 1).bandH).toBe(0);
    expect(officeTitleBand(recorder().ctx, model({ title: '', titlePresent: true }), 300, 200, 1).bandH)
      .toBeCloseTo(9 + 14 * 1.1, 9);
  });
});
