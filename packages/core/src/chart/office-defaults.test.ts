import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartSeries } from '../types/chart';
import { buildSunburstTree, layoutSunburstAngles } from './chart-ex-hierarchy.js';
import { renderChartExChart } from './chart-ex-renderer.js';
import { renderChart as renderChartCore } from './renderer.js';

interface Text { text: string; font: string; x: number; y: number }
interface Rect { x: number; y: number; w: number; h: number }

function record() {
  const texts: Text[] = [];
  const rects: Rect[] = [];
  const strokes: string[] = [];
  const widths: number[] = [];
  const paths: Array<{ closed: boolean; points: number }> = [];
  let points = 0;
  const state: Record<string, unknown> = { font: '10px sans-serif', fillStyle: '#000', strokeStyle: '#000' };
  const ctx = new Proxy(state, {
    get(_t, prop: string) {
      if (prop in state) return state[prop];
      switch (prop) {
        case 'measureText': return (t: string) => ({ width: String(t).length * 6 });
        case 'beginPath': return () => { points = 0; };
        case 'moveTo': case 'lineTo': return () => { points++; };
        case 'closePath': return () => { paths.push({ closed: true, points }); };
        case 'stroke': case 'strokeRect': return () => {
          strokes.push(String(state.strokeStyle)); widths.push(Number(state.lineWidth));
        };
        case 'fillText': return (text: string, x: number, y: number) => {
          texts.push({ text, font: String(state.font), x, y });
        };
        case 'fillRect': return (x: number, y: number, w: number, h: number) => { rects.push({ x, y, w, h }); };
        case 'createLinearGradient': return () => ({ addColorStop() {} });
        default: return () => undefined;
      }
    },
    set(_t, prop: string, value) { state[prop] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, texts, rects, paths, strokes, widths };
}

const series = (over: Partial<ChartSeries>): ChartSeries => ({ name: 'S', color: null, values: [], ...over });

function model(over: Partial<ChartModel>): ChartModel {
  return {
    chartType: 'scatter', title: null, categories: [], series: [], showDataLabels: false,
    valMin: null, valMax: null, catAxisTitle: null, valAxisTitle: null,
    catAxisHidden: false, valAxisHidden: false, catAxisLineHidden: false, valAxisLineHidden: false,
    plotAreaBg: null, chartBg: null, showLegend: false, legendPos: 'b', catAxisCrossBetween: 'between',
    valAxisMajorTickMark: 'out', catAxisMajorTickMark: 'out', titleFontSizeHpt: null, titleFontColor: null,
    titleFontFace: null, catAxisFontSizeHpt: null, valAxisFontSizeHpt: null, dataLabelFontSizeHpt: null,
    subtotalIndices: [], ...over,
  };
}

const renderChart = (ctx: CanvasRenderingContext2D, chart: ChartModel, rect: typeof RECT, ptToPx: number) =>
  renderChartCore(ctx, chart, rect, ptToPx, 0, undefined, undefined, undefined, { render: renderChartExChart });

const RECT = { x: 0, y: 0, w: 640, h: 360 };

describe('sunburst order', () => {
  it('starts with the largest sibling at every level and puts the last of equal ones first', () => {
    const root = buildSunburstTree([
      { path: ['A', 'a1'], size: 1 }, { path: ['A', 'a2'], size: 2 },
      { path: ['B', 'b1'], size: 4 }, { path: ['B', 'b2'], size: 4 },
    ]);
    root.a0 = 0;
    root.a1 = 11;
    layoutSunburstAngles(root);
    const [a, b] = root.children;
    expect([a.label, b.label]).toEqual(['A', 'B']);
    expect([b.a0, a.a0]).toEqual([0, 8]);
    expect(b.children.map(child => child.a0)).toEqual([4, 0]);
    expect(a.children.map(child => child.a0)).toEqual([10, 8]);
  });
});

describe('ChartEx points without categories', () => {
  it.each(['waterfall', 'funnel'] as const)('numbers the points of a %s', (chartType) => {
    const rec = record();
    renderChart(rec.ctx, model({ chartType, series: [series({ values: [30, 20, 10] })] }), RECT, 1);
    // The value axis of the waterfall starts at 0 and has steps of 10.
    expect(rec.texts.map(text => text.text)).toEqual(expect.arrayContaining(['1', '2', '3']));
  });

  it.each([1, 3, 5].flatMap(count => [false, true].map(showLegend => [count, showLegend] as const)))(
    'numbers the one group of %i boxes (legend: %s) and names no series below it', (count, showLegend) => {
      const rec = record();
      const names = Array.from({ length: count }, (_, i) => `Box ${i + 1}`);
      renderChart(rec.ctx, model({
        chartType: 'boxWhisker', showLegend, legendPos: 'r', valMin: 10, valMax: 50, valAxisMajorUnit: 10,
        barGapWidth: 100,
        chartexBox: {
          oneBoxPerSeries: true,
          categories: names,
          series: names.map((name, si) => ({
            name, color: '4472C4', valuesByCategory: names.map((_, ci) => (ci === si ? [20, 25, 30, 35, 40] : [])),
            meanMarker: false, meanLine: false, showOutliers: false, showNonoutliers: false, quartileMethod: 'inclusive',
          })),
        },
      }), RECT, 1);
      const boxes = rec.rects.filter(rect => rect.h > 20).sort((a, b) => a.x - b.x);
      expect(boxes).toHaveLength(count);
      const last = boxes[count - 1];
      const label = rec.texts.filter(text => text.text === '1');
      expect(label).toHaveLength(1);
      expect(label[0].x).toBeCloseTo((boxes[0].x + last.x + last.w) / 2, 6);
      expect(rec.texts.filter(text => names.includes(text.text))).toHaveLength(showLegend ? count : 0);
    });
});

describe('titles without a size', () => {
  const titled = (over: Partial<ChartModel>) => {
    const rec = record();
    renderChart(rec.ctx, model({
      title: 'Top', valAxisTitle: 'Side', categories: ['a'], series: [series({ values: [1] })], ...over,
    }), RECT, 1);
    return ['Top', 'Side'].map(name => /([\d.]+)px/.exec(rec.texts.find(text => text.text === name)!.font)![1]);
  };

  it('are 18 pt in a ChartEx chart and keep the classic sizes elsewhere', () => {
    expect(titled({ chartType: 'waterfall' })).toEqual(['18', '18']);
    expect(titled({ chartType: 'waterfall', titleFontSizeHpt: 1200 })).toEqual(['12', '18']);
    expect(titled({ chartType: 'clusteredBar' })).toEqual(['14', '10']);
  });

  it('leave the model that the ChartEx module gets the one of the caller', () => {
    const chart = model({ chartType: 'waterfall', title: 'Top', categories: ['a'], series: [series({ values: [1] })] });
    let got: ChartModel | undefined;
    renderChartCore(record().ctx, chart, RECT, 1, 0, undefined, undefined, undefined, {
      render: (_ctx, passed) => { got = passed; return true; },
    });
    expect(got).toBe(chart);
  });
});

describe('treemap banner', () => {
  it('has room for its text line, which it centres', () => {
    const rec = record();
    renderChart(rec.ctx, model({
      chartType: 'treemap',
      dataLabelFontSizeHpt: 800,
      series: [series({
        seriesDataLabels: {
          showVal: false, showCatName: true, showSerName: false, showPercent: false, fontSizeHpt: 800,
        },
      })],
      chartexTreemap: {
        parentLabelLayout: 'banner',
        rows: [{ path: ['Group', 'x'], size: 5 }, { path: ['Group', 'y'], size: 3 }],
      },
    }), { x: 0, y: 0, w: 300, h: 70 }, 1);
    const top = Math.min(...rec.rects.map(rect => rect.y));
    const banner = rec.rects.find(rect => rect.y === top && rect.w > 200 && rect.h < 40)!;
    expect(banner.h).toBeCloseTo(22.1, 5);
    const label = rec.texts.find(text => text.text === 'Group')!;
    expect(label.y).toBeCloseTo(banner.y + banner.h / 2, 5);
  });
});

describe('legend key of an automatic marker', () => {
  it.each(['scatter', 'line'])('shows the symbol of the %s plot', chartType => {
    const glyphs = (automaticMarkerSymbol: string) => {
      const rec = record();
      renderChart(rec.ctx, model({
        chartType, scatterStyle: 'lineMarker', showLegend: true,
        series: [series({ values: [1, 2], categories: ['1', '2'], showMarker: true, automaticMarkerSymbol })],
      }), RECT, 1);
      return rec.paths.filter(path => path.closed && path.points === 3).length;
    };
    // Two triangles in the plot and one in the legend.
    expect(glyphs('triangle') - glyphs('circle')).toBe(3);
  });
});

describe('gridlines of a deleted value axis', () => {
  it.each(['clusteredBar', 'clusteredBarH', 'line', 'area', 'scatter', 'stock'])('stay in a %s chart, without labels', chartType => {
    const draw = (chart: object) => {
      const rec = record();
      renderChart(rec.ctx, model({
        chartType, categories: ['1', '2'], catAxisHidden: true, valAxisHidden: true, valMin: 0, valMax: 70,
        series: [10, 30, 60].map(value => series({ values: [value, value], categories: ['1', '2'], showMarker: false })),
        ...chart,
      }), RECT, 1);
      return rec;
    };
    const plain = draw({ valAxisMajorGridlines: false });
    const grid = draw({ valAxisMajorGridlines: true });
    expect(grid.strokes.length).toBeGreaterThan(plain.strokes.length + 3);
    expect(grid.texts).toEqual(plain.texts);
  });
});

describe('star marker', () => {
  it('is an x with an upright, and the five points of ODF a kind of its own', () => {
    const closed = (markerSymbol: string) => {
      const rec = record();
      renderChart(rec.ctx, model({
        chartType: 'line', series: [series({ values: [1, 2], showMarker: true, markerSymbol })],
      }), RECT, 1);
      return rec.paths.filter(path => path.closed).length;
    };
    expect(closed('star')).toBe(closed('x'));
    expect(closed('star5')).toBe(closed('x') + 2);
  });
});

describe('strokes of an x, star or plus marker', () => {
  const widths = (chartType: string, markerSymbol: string, over: Partial<ChartSeries>, roles?: object) => {
    const rec = record();
    renderChart(rec.ctx, model({
      chartType, categories: ['a', 'b', 'c'],
      series: [series({
        values: [1, 2, 3], showMarker: true, markerSymbol, markerSize: 20, markerLine: 'FF0000', ...over,
      })],
      ...(roles ? { classicChartStyleRoles: roles } : {}),
    } as Partial<ChartModel>), RECT, 1);
    return rec.widths.filter((_, i) => rec.strokes[i].toUpperCase() === '#FF0000');
  };
  it.each(['line', 'radar'])('take the width of the marker line in a %s chart', chartType => {
    for (const symbol of ['x', 'star', 'plus']) {
      // Automatic: the width of the theme's line, 0.5 pt here.
      const automatic = { dataPointMarker: { lineWidthEmu: 6350 } };
      expect(new Set(widths(chartType, symbol, {}, automatic))).toEqual(new Set([0.5]));
      expect(new Set(widths(chartType, symbol, { markerLineWidthEmu: 25400 }, automatic))).toEqual(new Set([2]));
      // ODF states none.
      expect(new Set(widths(chartType, symbol, {}))).toEqual(new Set([20 * 0.18]));
    }
  });
});

describe('chart text boxes', () => {
  const draw = (w: number, text: string, run = {}) => {
    const rec = record();
    renderChart(rec.ctx, model({
      categories: ['1'], series: [series({ values: [1] })],
      chartTextBoxes: [{
        x: 0, y: 0, w, h: 1, lIns: 0, rIns: 0, paragraphs: [{ runs: [{ text, fontSizeHpt: 1000, ...run }] }],
      }],
    }), RECT, 1);
    return rec.texts;
  };

  it('breaks after a hyphen inside a word', () => {
    const texts = draw(72 / 640, 'cross-center-policy');
    expect(texts.map(text => text.text)).toEqual(expect.arrayContaining(['cross-', 'center-', 'policy']));
  });

  it('sets italic runs in italics', () => {
    expect(draw(1, 'slanted', { italic: true }).find(text => text.text === 'slanted')!.font).toMatch(/^italic /);
    expect(draw(1, 'upright').find(text => text.text === 'upright')!.font).not.toContain('italic');
  });
});

describe('title frame of a chart without a chart style', () => {
  it('is drawn in the line of the title', () => {
    const outlined = (lineColors?: string[]) => {
      const rec = record();
      renderChart(rec.ctx, model({
        chartType: 'clusteredBar', title: 'Top', categories: ['a'], series: [series({ values: [1] })],
        titleStyle: lineColors && { lineColors, linePaintAuthored: true, lineWidthEmu: 12700 },
      }), RECT, 1);
      return rec.strokes.filter(stroke => stroke.toLowerCase() === '#ff0000').length;
    };
    expect(outlined()).toBe(0);
    expect(outlined(['FF0000'])).toBeGreaterThan(0);
  });
});
