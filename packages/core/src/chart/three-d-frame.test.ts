import { describe, expect, it } from 'vitest';
import type { ChartModel } from '../types/chart.js';
import { renderChart } from './renderer.js';
import { screenAnnotationOutward, threeDAxisSteep, threeDAxisTitleCentre, threeDVerticalAxisDepth } from './shared/three-d-frame.js';
import { renderSimpleThreeDChart } from './three-d-renderer.js';
import { planChartThreeDProjection } from './three-d.js';

interface Segment { color: string; from: number[]; to: number[] }
interface Label { text: string; x: number; y: number; align: string; baseline: string; angle: number }

let measured = 0;

/** Two-point strokes and labels of a chart. */
function draw(chart: Partial<ChartModel>, w = 480, h = 288): { segments: Segment[]; labels: Map<string, Label> } {
  const segments: Segment[] = [];
  const labels = new Map<string, Label>();
  let path: number[][] = [];
  let angle = 0;
  let origin = [0, 0];
  const target: Record<string, unknown> = {
    font: '10px x', lineWidth: 1, textAlign: 'start', textBaseline: 'alphabetic', globalAlpha: 1,
    beginPath: () => { path = []; },
    moveTo: (x: number, y: number) => { path.push([x, y]); },
    lineTo: (x: number, y: number) => { path.push([x, y]); },
    translate: (x: number, y: number) => { origin = [x, y]; },
    rotate: (turn: number) => { angle = turn; },
    restore: () => { angle = 0; origin = [0, 0]; },
    stroke: () => {
      if (path.length === 2) segments.push({ color: String(target.strokeStyle), from: path[0], to: path[1] });
    },
    fillText: (text: string, x: number, y: number) => {
      labels.set(text, {
        text, x: x + origin[0], y: y + origin[1], align: String(target.textAlign), baseline: String(target.textBaseline), angle,
      });
    },
    measureText: (text: string) => {
      measured += 1;
      const size = Number(/([\d.]+)px/.exec(String(target.font))?.[1]);
      return {
        width: text.length * size / 2, fontBoundingBoxAscent: size * 0.9, fontBoundingBoxDescent: size * 0.2,
        actualBoundingBoxAscent: size * 0.7, actualBoundingBoxDescent: 0,
      };
    },
    getLineDash: () => [],
    createLinearGradient: () => ({ addColorStop: () => {} }),
  };
  const ctx = new Proxy(target, {
    get: (object, key: string) => (key in object ? object[key] : () => {}),
    set: (object, key: string, value) => { object[key] = value; return true; },
  });
  renderChart(ctx as unknown as CanvasRenderingContext2D, {
    chartType: 'clusteredBar', title: null, categories: ['A', 'B', 'C'], showLegend: false, showDataLabels: false,
    series: [[2, 5, 8], [8, 3, 6]].map((values, index) => ({ name: `S${index + 1}`, values, color: '4472C4' })),
    valMin: 0, valMax: 10, valAxisMajorUnit: 2, valAxisLineColor: 'FF0000', catAxisLineColor: '00AA00',
    catAxisCrossBetween: 'between', valAxisMajorTickMark: 'out', catAxisMajorTickMark: 'out',
    ...chart,
  } as ChartModel, { x: 0, y: 0, w, h }, 1, 0, { render: renderSimpleThreeDChart });
  return { segments, labels };
}

const longest = (segments: Segment[], color: string): Segment => segments
  .filter(segment => segment.color === color)
  .reduce((a, b) => (Math.hypot(a.to[0] - a.from[0], a.to[1] - a.from[1])
    >= Math.hypot(b.to[0] - b.from[0], b.to[1] - b.from[1]) ? a : b));

const VIEW = { rotationX: 15, rotationY: 20, perspective: 30 };

describe('axes of 3-D charts', () => {
  it('stands the value axis at the outside of the box', () => {
    // Excel PDFs: near edge from 0 to 135 degrees, far edge from 180 to 340 degrees.
    expect([0, 20, 90, 135, 180, 270, 340].map((rotationY) => {
      const projection = planChartThreeDProjection({ ...VIEW, rotationY }, { x: 0, y: 0, w: 400, h: 250 })!;
      return threeDVerticalAxisDepth(projection, projection.front.x) === projection.topology.nearDepth;
    })).toEqual([true, true, true, true, false, false, false]);
  });

  it('turns ticks and labels to the side of the axis that is away from the box', () => {
    // A category axis falling to the right below the box.
    const centre = { x: 190, y: 150 };
    expect(screenAnnotationOutward({ x: 125, y: 188 }, { x: 248, y: 271 }, centre, 'horizontal').x).toBe(-1);
    expect(screenAnnotationOutward({ x: 125, y: 188 }, { x: 248, y: 271 }, centre, 'vertical').y).toBe(1);
    expect(screenAnnotationOutward({ x: 265, y: 172 }, { x: 276, y: 273 }, { x: 235, y: 150 }, 'horizontal').x).toBe(1);
  });

  it('puts category labels beside a steep axis', () => {
    expect(threeDAxisSteep({ x: 104, y: 188 }, { x: 329, y: 259 })).toBe(false);
    expect(threeDAxisSteep({ x: 125, y: 188 }, { x: 248, y: 271 })).toBe(true);
    const flat = draw({ threeD: VIEW });
    expect(flat.labels.get('B')).toMatchObject({ align: 'center', baseline: 'alphabetic' });
    const steep = draw({ threeD: { ...VIEW, rotationY: 70 } });
    expect(steep.labels.get('B')).toMatchObject({ align: 'right', baseline: 'middle' });
    // The room of the labels below goes to the box.
    const bottom = ({ segments }: typeof flat) => Math.max(...segments
      .filter(({ color }) => color === '#00AA00').flatMap(({ from, to }) => [from[1], to[1]]));
    expect(bottom(steep)).toBeGreaterThan(bottom(flat) + 5);
  });

  it('puts the category axis below the floor slab and value labels outside the side wall', () => {
    const walls = (thicknessPercent: number) => draw({
      threeD: { ...VIEW, floor: { thicknessPercent }, sideWall: { thicknessPercent }, backWall: { thicknessPercent } },
    });
    const gaps = [0, 20].map((thickness) => {
      const { segments, labels } = walls(thickness);
      const value = longest(segments, '#FF0000');
      const category = longest(segments, '#00AA00');
      const [bottom] = [value.from, value.to].sort((a, b) => b[1] - a[1]);
      const [left] = [category.from, category.to].sort((a, b) => a[0] - b[0]);
      return { below: left[1] - bottom[1], beside: bottom[0] - labels.get('0')!.x };
    });
    expect(gaps[0].below).toBeCloseTo(0, 6);
    // Excel: 31 pt below and 30 pt further left with walls of 20 %.
    expect(gaps[1].below).toBeGreaterThan(25);
    expect(gaps[1].below).toBeLessThan(35);
    expect(gaps[1].beside - gaps[0].beside).toBeGreaterThan(20);
  });

  it.each(['line', 'area', 'surface'])('draws the series axis of a %s chart', (chartType) => {
    const { segments, labels } = draw({
      chartType, threeD: { ...VIEW, seriesAxis: { lineColor: '800080', majorTickMark: 'out' } },
    } as Partial<ChartModel>);
    expect(labels.has('S1')).toBe(true);
    expect(labels.get('S2')!.x).toBeGreaterThan(labels.get('S1')!.x);
    expect(longest(segments, '#800080')).toBeDefined();
  });

  describe('with a series axis', () => {
    const seriesAxis = { lineColor: '800080', majorTickMark: 'out' };
    const view = (rotationY: number, chart: Partial<ChartModel> = {}) => draw({
      chartType: 'line', threeD: { ...VIEW, rotationY, seriesAxis }, ...chart,
    } as Partial<ChartModel>);

    // Excel PDFs of lines, areas, columns and surfaces at 24 rotations.
    it.each([
      [20, 'left', 'left'], [160, 'right', 'right'], [200, 'left', 'right'], [340, 'right', 'left'],
    ])('puts names and value labels at rotation %d', (rotationY, names, values) => {
      for (const chartType of ['line', 'surface']) {
        const { labels } = view(rotationY, { chartType } as Partial<ChartModel>);
        expect(labels.get('S1')!.align).toBe(names);
        // `left` text stands at the right of its axis.
        expect(labels.get('0')!.align).toBe(values === 'left' ? 'right' : 'left');
      }
    });

    it('puts the names below a flat series axis', () => {
      const { segments, labels } = view(60);
      const axis = longest(segments, '#800080');
      expect(labels.get('S1')).toMatchObject({ align: 'center', baseline: 'alphabetic' });
      expect(labels.get('S1')!.y).toBeGreaterThan(Math.min(axis.from[1], axis.to[1]));
    });

    it('leaves out names that would run into each other', () => {
      const series = Array.from({ length: 4 }, (_, index) => ({ name: `S${index + 1}`, values: [2, 5, 8], color: '4472C4' }));
      const small = (threeD: object) => view(20, { series, threeD: { ...VIEW, depthPercent: 20, seriesAxis, ...threeD } } as Partial<ChartModel>).labels;
      expect(['S1', 'S2', 'S3', 'S4'].filter(name => small({}).has(name)).length).toBeLessThan(4);
      expect(small({ seriesAxis: { ...seriesAxis, tickLabelSkip: 1 } }).has('S2')).toBe(true);
    });

    it('moves the series axis to the opposite top edge for reversed categories', () => {
      const { segments, labels } = view(20, { catAxisOrientation: 'maxMin' });
      expect(labels.get('S1')!.x).toBeLessThan(200);
      expect(labels.get('S1')!.y).toBeLessThan(Math.min(...segments
        .filter(({ color }) => color === '#00AA00').flatMap(({ from, to }) => [from[1], to[1]])));
    });
  });

  describe('long names and small charts', () => {
    const chart = (length: number, rotationY: number, more: Partial<ChartModel> = {}) => ({
      chartType: 'line', categories: ['Q1', 'Q2', 'Q3', 'Q4'],
      series: ['North', 'South', 'East'].map(name => ({
        name: `${name} ${'region '.repeat(20)}`.slice(0, length), values: [2, 5, 8, 4], color: '4472C4',
      })),
      threeD: { ...VIEW, rotationY, seriesAxis: { lineColor: '800080' } }, ...more,
    } as Partial<ChartModel>);
    const width = (segments: Segment[]): number => {
      const { from, to } = longest(segments, '#00AA00');
      return Math.abs(to[0] - from[0]);
    };

    it.each(['line', 'surface'])('cuts the names of a %s chart that take more than half of the width', (chartType) => {
      const short = draw(chart(16, 20, { chartType } as Partial<ChartModel>), 360, 216);
      expect(short.labels.has('North region reg')).toBe(true);
      const long = draw(chart(40, 20, { chartType } as Partial<ChartModel>), 360, 216);
      const cut = [...long.labels.keys()].filter(text => text.endsWith('\u2026'));
      expect(cut[0]).toMatch(/^North region( region)*\u2026$/);
      expect(width(long.segments)).toBeGreaterThan(360 * 0.3);
      expect(width(draw(chart(80, 20, { chartType } as Partial<ChartModel>), 360, 216).segments)).toBeCloseTo(width(long.segments), 5);
    });

    it('keeps the names of a surface without a series axis, but not of a deleted one', () => {
      const names = (seriesAxis?: object) => draw(chart(40, 20, {
        chartType: 'surface', threeD: { ...VIEW, seriesAxis },
      } as Partial<ChartModel>), 360, 216).labels;
      expect([...names().keys()].some(text => /^North.*\u2026$/.test(text))).toBe(true);
      expect([...names({ hidden: true }).keys()].some(text => text.startsWith('North'))).toBe(false);
    });

    it('keeps the line and the ticks of a series axis without labels', () => {
      const axis = (more: object) => draw(chart(2, 20, {
        threeD: { ...VIEW, seriesAxis: { lineColor: '800080', majorTickMark: 'out', ...more } },
      } as Partial<ChartModel>), 360, 216);
      const bare = axis({ tickLabelPos: 'none' });
      expect(bare.labels.has('No')).toBe(false);
      const lines = ({ segments }: typeof bare) => segments.filter(({ color }) => color === '#800080').length;
      expect(lines(bare)).toBe(lines(axis({})));
    });

    it.each([20, 200])('keeps the title of a series axis without labels off the legend at rotation %d', (rotationY) => {
      const { labels } = draw(chart(2, rotationY, {
        showLegend: true, legendPos: 'r',
        threeD: { ...VIEW, rotationY, seriesAxis: { tickLabelPos: 'none', title: 'Region title' } },
      } as Partial<ChartModel>), 360, 216);
      const title = labels.get('Region title')!;
      expect(title.align).toBe('center');
      // Letters are half as wide as the title is high, 10 px.
      expect(title.x + 'Region title'.length * 10 / 4).toBeLessThan(labels.get('No')!.x);
    });

    it('measures only the letters of a name that can fit', () => {
      const longer = (length: number) => chart(2, 20, {
        series: [{ name: 'word '.repeat(length / 5), values: [2, 5, 8, 4], color: '4472C4' }],
      } as Partial<ChartModel>);
      const calls = (length: number) => { measured = 0; draw(longer(length), 360, 216); return measured; };
      expect(calls(20000)).toBe(calls(2000));
      expect([...draw(longer(20000), 360, 216).labels.keys()]).toEqual([...draw(longer(2000), 360, 216).labels.keys()]);
    });

    it('turns names below a flat series axis and keeps half of the height', () => {
      const { labels, segments } = draw(chart(80, 60), 360, 216);
      const [text, label] = [...labels].find(([name]) => name.startsWith('North'))!;
      expect(text).toMatch(/\u2026$/);
      expect(label.angle).toBeCloseTo(-Math.PI / 4, 6);
      const y = segments.filter(({ color }) => color === '#800080').flatMap(({ from, to }) => [from[1], to[1]]);
      expect(Math.max(...y)).toBeGreaterThan(216 * 0.45);
      expect(draw(chart(2, 60), 360, 216).labels.get('No')!.angle).toBe(0);
    });

    it.each(['line', 'surface'])('gives category labels of a %s chart the length of the projected axis', (chartType) => {
      // Flat across 70 % of the chart; the names at the series axis leave less.
      const categories = ['Accessory', 'Beverages', 'Chocolate', 'Dairyfood'];
      const angle = (length: number) => draw(chart(length, 20, { categories, chartType } as Partial<ChartModel>), 360, 216)
        .labels.get('Accessory')!.angle;
      expect(angle(2)).toBe(0);
      expect(angle(40)).toBeCloseTo(-Math.PI / 4, 6);
    });

    it.each(['line', 'surface'])('keeps a plot and one category label in a tiny %s chart', (chartType) => {
      // Excel PDF of 100 x 71 pt: 3.8 pt of plot, the first category only.
      const { segments, labels } = draw(chart(2, 20, { chartType, categories: ['Quarter 1', 'Quarter 2', 'Quarter 3', 'Quarter 4'] } as Partial<ChartModel>), 60, 20);
      expect(segments.flatMap(({ from, to }) => [...from, ...to]).every(Number.isFinite)).toBe(true);
      const depth = segments.filter(({ color }) => color === '#800080').flatMap(({ from, to }) => [from[1], to[1]]);
      expect(Math.max(...depth) - Math.min(...depth)).toBeGreaterThan(1.5);
      expect([...labels.keys()].filter(text => text.startsWith('Quarter'))).toEqual(['Quarter 1']);
    });
  });

  it('keeps the depth of a series at that of a category whatever the gap between columns', () => {
    // Excel PDF of standard columns with gapWidth 50.
    const wall = (barGapWidth: number) => longest(draw({
      chartType: 'clusteredBar', barGapWidth, threeD: { ...VIEW, barGrouping: 'standard', seriesAxis: { lineColor: '800080' } },
    } as Partial<ChartModel>).segments, '#800080');
    expect(wall(50).to[0] - wall(50).from[0]).toBeCloseTo(wall(150).to[0] - wall(150).from[0], 5);
  });

  it('puts the value axis of bars at the first category', () => {
    const y = (catAxisOrientation: string) => draw({
      chartType: 'clusteredBarH', threeD: VIEW, catAxisOrientation,
    } as Partial<ChartModel>).labels.get('4')!.y;
    expect(y('minMax')).toBeGreaterThan(200);
    expect(y('maxMin')).toBeLessThan(80);
  });

  it('makes the box of stacked areas as high as their steps between categories', () => {
    // Excel PDF of 4 categories: 0.45 of the width of the box, 0.59 for stacked lines.
    const height = (chartType: string, catAxisCrossBetween: string) => {
      const { segments } = draw({ chartType, catAxisCrossBetween, threeD: VIEW } as Partial<ChartModel>);
      const value = longest(segments, '#FF0000');
      const category = longest(segments, '#00AA00');
      return Math.abs(value.to[1] - value.from[1]) / Math.abs(category.to[0] - category.from[0]);
    };
    expect(height('stackedArea', 'midCat') / height('stackedLine', 'between')).toBeLessThan(0.75);
  });

  it('centres axis titles on the projected axis', () => {
    // Excel PDF: a category title below the middle of the axis.
    const start = { x: 70, y: 210 };
    const end = { x: 400, y: 250 };
    const below = threeDAxisTitleCentre(start, end, 'bottom', 23, 11, 1);
    expect(below.x).toBe(235);
    expect(below.y).toBeGreaterThan(250 + 23);
    const beside = threeDAxisTitleCentre({ x: 70, y: 210 }, { x: 60, y: 20 }, 'left', 26, 11, 1);
    expect(beside.y).toBe(115);
    expect(beside.x).toBeLessThan(60 - 26);
  });
});
