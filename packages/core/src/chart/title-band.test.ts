import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartTextRun } from '../types/chart';
import { renderChartExChart } from './chart-ex-renderer.js';
import { renderChart } from './renderer.js';
import { renderSimpleThreeDChart } from './three-d-renderer.js';
import { measuredLegendReserve } from './shared/legend.js';
import { chartExTitleBand, officeTitleBand } from './shared/title.js';

interface TitleCall { text: string; x: number; y: number }

/** Half an em per character; a font box of 0.9 em over and 0.2 em under the
 *  baseline, 1.1 and 0.4 em in the face `Tall`. */
function recorder() {
  const texts: TitleCall[] = [];
  const lines: number[] = [];
  const plots: number[] = [];
  const state: Record<string, unknown> = { font: '10px sans-serif', textAlign: 'start', globalAlpha: 1, letterSpacing: '0px' };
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
      if (prop === 'fillRect') return (_x: number, y: number) => { if (String(state.fillStyle).toUpperCase() === '#00FF00') plots.push(y); };
      if (prop === 'moveTo') return (_x: number, y: number) => { if (String(state.strokeStyle).toUpperCase() === '#FF00FF') lines.push(y); };
      if (prop.startsWith('create')) return () => ({ addColorStop() {} });
      return () => undefined;
    },
    set(_t, prop: string, value) { state[prop] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, texts, lines, plots };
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
  renderChart(rec.ctx, model(over), { x: 0, y: 0, w, h }, 1, 0, { render: renderSimpleThreeDChart }, undefined, undefined, { render: renderChartExChart });
  return { ...rec, plotTop: Math.min(...rec.lines) };
};

describe('place of a chart title', () => {
  it('centres a line of a wrapped title without the space at its end', () => {
    // 14 pt text: 7 px per character, lines of at most 80 % of the chart.
    const { texts } = draw(runs({ text: 'First Second' }), 100);
    for (const word of ['First', 'Second']) expect(texts.find(call => call.text === word)!.x).toBeCloseTo(50, 9);
  });

  // PDFs of Excel, Word and PowerPoint.
  it.each([600, 1400])('starts a title placed by hand 3 pt and 1.5 pt inside its frame, %s hundredths of a point', (size) => {
    const px = size / 100;
    const place = (over: Partial<ChartModel>) => {
      const { texts } = draw({
        titleFontSizeHpt: size, titleManualLayout: { xMode: 'edge', yMode: 'edge', x: 0.1, y: 0.05 }, ...over,
      } as Partial<ChartModel>);
      const call = texts.find(({ text }) => text === 'Title')!;
      return [call.x - 'Title'.length * px / 4, call.y];
    };
    for (const over of [{}, runs({ text: 'Title', fontSizeHpt: size })]) {
      const [x, y] = place(over);
      expect(x).toBeCloseTo(48 + 3, 9);
      expect(y).toBeCloseTo(15 + 1.5 + 0.9 * px, 9);
    }
  });
});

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

describe('title of a surface or 3-D chart', () => {
  const group = (kind: string) => ({
    threeD: { rotationX: 15, rotationY: 20, perspective: 30 },
    plotGroups: [{ kind, seriesStart: 0, seriesCount: 1, categoryAxis: 'primary', valueAxis: 'primary', seriesAxis: 'none', varyColors: false, barDirection: 'col', grouping: 'clustered' }],
  });
  it.each([
    ['surface', { series: [1, 2].map(value => ({ name: `S${value}`, values: [value, 3] })) }], ['clusteredBar', group('bar3D')], ['line', group('line3D')], ['pie', group('pie3D')],
  ])('has the band of the 2-D charts in a %s chart', (chartType, three) => {
    const over = { chartType, plotAreaBg: '00FF00', showLegend: true, legendPos: 'r', ...three } as unknown as Partial<ChartModel>;
    for (const h of [200, 400]) {
      const none = draw({ ...over, title: null }, 480, h);
      for (const title of [{}, runs({ text: 'Title' })]) {
        const { texts, plots } = draw({ ...over, ...title }, 480, h);
        expect(texts.find(call => call.text === 'Title')).toMatchObject({ x: 240, y: 7.6 + 14 * 0.9 });
        expect(plots[0] - none.plots[0]).toBeCloseTo(9 + 14 * 1.1, 9);
      }
    }
  });
});

describe('title of a ChartEx chart', () => {
  const chartEx: Array<[string, Partial<ChartModel>]> = [
    ['waterfall', { subtotalIndices: [] }],
    ['clusteredColumn', {}],
    ['funnel', {}],
    ['boxWhisker', { chartexBox: {
      categories: ['A'],
      series: [{ name: 'S', valuesByCategory: [[1, 2, 3, 4, 5]], quartileMethod: 'inclusive', meanLine: false, meanMarker: false, showOutliers: false, showNonoutliers: false }],
    } }],
    ['treemap', { chartexTreemap: { rows: [{ path: ['A'], size: 1 }], parentLabelLayout: 'none' } as unknown as ChartModel['chartexTreemap'] }],
    ['sunburst', { chartexSunburst: { rows: [{ path: ['A'], size: 1 }] } as unknown as ChartModel['chartexSunburst'] }],
    ['paretoLine', {}],
  ];

  it.each(chartEx)('starts 5 pt below the edge of a %s chart of any height', (chartType, over) => {
    for (const h of [200, 400]) {
      for (const size of [900, 1800]) {
        const { texts } = draw({ chartType, titleFontSizeHpt: size, ...over } as Partial<ChartModel>, 480, h);
        expect(texts.find(call => call.text === 'Title')?.y).toBeCloseTo(5 + size / 100 * 0.9, 9);
      }
    }
  });

  it('takes 8 pt and its lines, and breaks at the chart width', () => {
    const band = (over: Partial<ChartModel>, h = 300) =>
      chartExTitleBand(recorder().ctx, model({ chartType: 'waterfall', ...over }), 60, h, 1);
    expect(band({}).bandH).toBeCloseTo(8 + 14 * 1.1, 9);
    expect(band({}, 100).bandH).toBe(band({}).bandH);
    expect(band({ title: 'aaaa bbbb cccc' }).bandH).toBeCloseTo(8 + 3 * 14 * 1.1, 9);
    expect(band({ title: 'aaaa\nbbbb' }).bandH).toBeCloseTo(8 + 2 * 14 * 1.1, 9);
    expect(band(runs({ text: 'aaaa bbbb' })).lines).toHaveLength(2);
    expect(band({ title: null }).bandH).toBe(0);
  });

  it('has its top legend line 6.5 pt below the title band in a band of 17 pt and the line', () => {
    const chart = model({ chartType: 'waterfall', showLegend: true, legendPos: 't', legendFontSizeHpt: 900 });
    const leg = measuredLegendReserve(recorder().ctx, chart, 480, 300, 1)!;
    expect(leg.reserveH).toBeCloseTo(17 + 9 * 1.1, 9);
    // The row is centred in the box; so is the line.
    expect(leg.boxTop! + leg.boxH! / 2).toBeCloseTo(6.5 + 9 * 1.1 / 2, 9);
    expect(leg.rowCount).toBe(1);
    // A low chart keeps the cap, and the row stays inside the band.
    const low = measuredLegendReserve(recorder().ctx, chart, 480, 70, 1)!;
    expect(low.reserveH).toBeCloseTo(21, 9);
    expect(low.boxTop! + low.boxH!).toBeLessThanOrEqual(low.reserveH);
  });
});

describe('letter spacing of a chart title', () => {
  // Half an em (7 px) per character of 14 pt text, without native letter spacing.
  const width = (count: number, spacing: number) => count * (7 + spacing);
  const spaced = (text: string, letterSpacing?: number, w = 480) => {
    const { ctx, texts } = draw(runs({ text, letterSpacing }), w);
    expect(ctx.letterSpacing).toBe('0px');
    return texts.filter(call => text.includes(call.text) && call.text.length > 1);
  };
  /** Left edge of a call; the recorder gives the centre of the unspaced text. */
  const left = (call: TitleCall) => call.x - call.text.length * 7 / 2;

  it.each([3, -1])('centres the title with %s pt after every character', (spacing) => {
    const [call] = spaced('Title', spacing);
    expect(left(call)).toBeCloseTo((480 - width(5, spacing)) / 2, 9);
  });

  it('breaks the title where the spaced words no longer fit', () => {
    const lines = (spacing?: number) => new Set(spaced('First Second', spacing, 120).map(call => call.y)).size;
    expect(lines()).toBe(1);
    expect(lines(3)).toBe(2);
  });

  it('spaces only the runs that have it', () => {
    const { ctx, texts } = draw(runs({ text: 'AB', letterSpacing: 3 }, { text: 'CD' }));
    const [first, second] = ['AB', 'CD'].map(text => texts.find(call => call.text === text)!);
    expect(left(second) - left(first)).toBeCloseTo(width(2, 3), 9);
    expect(ctx.letterSpacing).toBe('0px');
  });
});
