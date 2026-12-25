import { describe, expect, it } from 'vitest';
import type { ChartModel } from '../types/chart.js';
import { renderChart } from './renderer.js';
import { screenAnnotationOutward, threeDAxisSteep, threeDAxisTitleCentre, threeDVerticalAxisDepth } from './shared/three-d-frame.js';
import { renderSimpleThreeDChart } from './three-d-renderer.js';
import { planChartThreeDProjection } from './three-d.js';

interface Segment { color: string; from: number[]; to: number[] }
interface Label { text: string; x: number; y: number; align: string; baseline: string }

/** Two-point strokes and labels of a chart of 480 x 288 pt. */
function draw(chart: Partial<ChartModel>): { segments: Segment[]; labels: Map<string, Label> } {
  const segments: Segment[] = [];
  const labels = new Map<string, Label>();
  let path: number[][] = [];
  const target: Record<string, unknown> = {
    font: '10px x', lineWidth: 1, textAlign: 'start', textBaseline: 'alphabetic', globalAlpha: 1,
    beginPath: () => { path = []; },
    moveTo: (x: number, y: number) => { path.push([x, y]); },
    lineTo: (x: number, y: number) => { path.push([x, y]); },
    stroke: () => {
      if (path.length === 2) segments.push({ color: String(target.strokeStyle), from: path[0], to: path[1] });
    },
    fillText: (text: string, x: number, y: number) => {
      labels.set(text, { text, x, y, align: String(target.textAlign), baseline: String(target.textBaseline) });
    },
    measureText: (text: string) => {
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
  } as ChartModel, { x: 0, y: 0, w: 480, h: 288 }, 1, 0, { render: renderSimpleThreeDChart });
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
