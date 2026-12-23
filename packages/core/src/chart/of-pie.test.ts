import { describe, expect, it } from 'vitest';
import type { ChartModel, ChartOfPie } from '../types/chart.js';
import { planOfPieSecondaryIndices } from './of-pie.js';
import { collectChartMarkerImageFills } from './image-fill.js';
import { renderChart } from './renderer.js';
import { MAX_CANVAS_CHART_POINTS, sourceChartStructureCount } from './resource-limits.js';

const options = (over: Partial<ChartOfPie>): ChartOfPie => ({
  type: 'pie',
  splitType: 'pos',
  splitPos: 2,
  secondPieSizePercent: 75,
  gapWidthPercent: 100,
  seriesLines: true,
  ...over,
});

const planned = (value: Set<number> | null): number[] | null =>
  value == null ? null : [...value];

describe('pie-of-pie split planning', () => {
  it('uses the documented Office omission rule instead of a fixed tail size', () => {
    expect(planned(planOfPieSecondaryIndices(
      options({ splitType: 'auto', splitTypeAuthored: false, splitPos: null }),
      [9, 8, 7, 6, 5, 4],
    ))).toEqual([4, 5]);
    expect(planned(planOfPieSecondaryIndices(
      options({ splitType: 'auto', splitTypeAuthored: false, splitPos: null }),
      [9, 8, 7, 6, 5, 4, 3],
    ))).toEqual([4, 5, 6]);
  });

  it('counts source positions rather than filtering zeros, negatives, or ties first', () => {
    expect(planned(planOfPieSecondaryIndices(
      options({ splitType: 'auto', splitTypeAuthored: false, splitPos: null }),
      [10, 10, 0, -1, null, 10],
    ))).toEqual([4, 5]);
  });

  it('fails closed for the explicit auto value that Office rejects', () => {
    expect(planOfPieSecondaryIndices(
      options({ splitType: 'auto', splitTypeAuthored: true, splitPos: null }),
      [4, 3, 2, 1],
    )).toBeNull();
  });

  it('fails closed when splitPos is paired with omission or a custom split', () => {
    expect(planOfPieSecondaryIndices(
      options({ splitType: 'auto', splitTypeAuthored: false, splitPos: 2 }),
      [4, 3, 2, 1],
    )).toBeNull();
    expect(planOfPieSecondaryIndices(
      options({ splitType: 'cust', splitPos: 2, customSplitIndices: [3] }),
      [4, 3, 2, 1],
    )).toBeNull();
    expect(planOfPieSecondaryIndices(
      options({
        splitType: 'auto', splitTypeAuthored: false,
        splitPos: null, splitPosAuthored: true,
      }),
      [4, 3, 2, 1],
    )).toBeNull();
    expect(planOfPieSecondaryIndices(
      options({
        splitType: 'cust', splitPos: null, splitPosAuthored: true,
        customSplitIndices: [3],
      }),
      [4, 3, 2, 1],
    )).toBeNull();
  });

  it('uses strict less-than comparisons for value and percentage splits', () => {
    expect(planned(planOfPieSecondaryIndices(
      options({ splitType: 'val', splitPos: 10 }),
      [9, 10, 11, -2],
    ))).toEqual([0, 3]);
    expect(planned(planOfPieSecondaryIndices(
      options({ splitType: 'percent', splitPos: 20 }),
      [10, 20, 30, 40],
    ))).toEqual([0]);
  });

  it('preserves authored custom indexes and validates positional boundaries', () => {
    expect(planned(planOfPieSecondaryIndices(
      options({ splitType: 'cust', splitPos: null, customSplitIndices: [3, 1, 3, 99] }),
      [5, 4, 3, 2],
    ))).toEqual([3, 1]);
    expect(planOfPieSecondaryIndices(
      options({ splitType: 'cust', splitPos: null, customSplitIndices: null }),
      [5, 4, 3, 2],
    )).toBeNull();
    expect(planOfPieSecondaryIndices(
      options({ splitType: 'pos', splitPos: 1.5 }),
      [5, 4, 3, 2],
    )).toBeNull();
    expect(planOfPieSecondaryIndices(
      options({ splitType: 'pos', splitPos: 32_001 }),
      [5, 4, 3, 2],
    )).toBeNull();
  });

  it('charges custom split indexes to the shared source-structure ceiling', () => {
    const customSplitIndices = Array.from({ length: MAX_CANVAS_CHART_POINTS }, (_, index) => index);
    const chart = {
      chartType: 'ofPie',
      categories: [],
      series: [{ name: '', color: null, values: [1] }],
      ofPie: options({ splitType: 'cust', customSplitIndices }),
    } as unknown as ChartModel;
    const count = sourceChartStructureCount(chart);
    expect(count).toBe(MAX_CANVAS_CHART_POINTS + 1);
  });
});

interface Slice { cx: number; cy: number; r: number; start: number; end: number; fill: string }
interface Segment { x1: number; y1: number; x2: number; y2: number }
interface Box { x: number; y: number; w: number; h: number; fill: string }

function record(chart: ChartModel, rect = { x: 0, y: 0, w: 480, h: 300 }) {
  const slices: Slice[] = [];
  const segments: Segment[] = [];
  const boxes: Box[] = [];
  const order: string[] = [];
  let from = { x: 0, y: 0 };
  let pending: Omit<Slice, 'fill'> | null = null;
  const state: Record<string, unknown> = {
    fillStyle: '#000000', strokeStyle: '#000000', lineWidth: 1, font: '10px sans-serif',
  };
  const methods: Record<string, (...args: number[]) => unknown> = {
    beginPath: () => { pending = null; },
    moveTo: (x, y) => { from = { x, y }; },
    lineTo: (x, y) => {
      segments.push({ x1: from.x, y1: from.y, x2: x, y2: y });
      order.push('connector');
    },
    arc: (cx, cy, r, start, end) => { pending = { cx, cy, r, start, end }; },
    fill: () => {
      if (pending) slices.push({ ...pending, fill: String(state.fillStyle) });
      order.push('slice');
    },
    fillRect: (x, y, w, h) => { boxes.push({ x, y, w, h, fill: String(state.fillStyle) }); },
    measureText: () => ({ width: 10 }),
    getLineDash: () => [],
  };
  const ctx = new Proxy(state, {
    get: (target, key: string) => key in target ? target[key] : methods[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderChart(ctx, chart, rect, 1);
  return { slices, segments, boxes, order };
}

const ofPieChart = (over: Partial<ChartOfPie>, model: Partial<ChartModel> = {}): ChartModel => ({
  chartType: 'ofPie',
  categories: ['A', 'B', 'C', 'D', 'E'],
  // The two secondary points hold 20 % of the total.
  series: [{ name: 'S', color: null, values: [40, 25, 15, 12, 8] }],
  ofPie: options(over),
  showLegend: false,
  ...model,
} as unknown as ChartModel);

describe('pie-of-pie geometry (PowerPoint control exports)', () => {
  it('centres the aggregate slice at 3 o\'clock and starts both pies at its lower edge', () => {
    const { slices } = record(ofPieChart({}));
    expect(slices).toHaveLength(6);
    const aggregate = slices[3]!;
    expect(slices[0]!.start).toBeCloseTo(Math.PI * 0.2);
    expect((aggregate.start + aggregate.end) / 2).toBeCloseTo(Math.PI * 2);
    expect(slices[4]!.start).toBeCloseTo(slices[0]!.start);
  });

  // Type, gap, second size and radius of the first pie, chart of 213 x 134 pt.
  it.each([
    ['pie', 0, 75, 54.6], ['pie', 100, 75, 42.5], ['pie', 500, 75, 22.5], ['pie', 100, 5, 56],
    ['pie', 100, 200, 27.3], ['bar', 0, 75, 56], ['bar', 200, 75, 51], ['bar', 100, 200, 28],
  ] as const)('has the radius of PowerPoint: %s, gap %i, second size %i', (type, gap, size, radius) => {
    const { slices } = record(
      ofPieChart({ type, gapWidthPercent: gap, secondPieSizePercent: size }), { x: 0, y: 0, w: 213, h: 134 },
    );
    expect(Math.abs(slices[0]!.r - radius)).toBeLessThan(0.1);
  });

  it.each([0, 100, 500])('spaces and centres the two pies for a gap of %i-percent', gap => {
    const { slices } = record(ofPieChart({ gapWidthPercent: gap }));
    const main = slices[0]!;
    const detail = slices[4]!;
    expect(detail.r).toBeCloseTo(main.r * 0.75);
    expect(detail.cx - detail.r - (main.cx + main.r)).toBeCloseTo(main.r * gap / 100);
    expect(main.cx - main.r).toBeCloseTo(480 - (detail.cx + detail.r));
  });

  it.each([5, 75, 200])('joins the slice corners to a %i-percent second pie by its tangents', size => {
    const { slices, segments, order } = record(ofPieChart({ secondPieSizePercent: size }));
    const main = slices[0]!;
    const detail = slices[4]!;
    expect(segments).toHaveLength(2);
    for (const [segment, side] of [[segments[0]!, -1], [segments[1]!, 1]] as const) {
      expect(segment.x1).toBeCloseTo(main.cx + main.r * Math.cos(Math.PI * 0.2));
      expect(segment.y1).toBeCloseTo(main.cy + side * main.r * Math.sin(Math.PI * 0.2));
      const rx = segment.x2 - detail.cx;
      const ry = segment.y2 - detail.cy;
      expect(Math.hypot(rx, ry)).toBeCloseTo(detail.r);
      expect(Math.sign(ry)).toBe(side);
      expect(rx * (segment.x2 - segment.x1) + ry * (segment.y2 - segment.y1)).toBeCloseTo(0);
    }
    // Beneath the slices, so no connector can cross a pie.
    expect(order.lastIndexOf('connector')).toBeLessThan(order.indexOf('slice'));
  });

  it.each([5, 75, 200])('places a %i-percent bar after half the gap and joins its near corners', size => {
    const { slices, segments, boxes } = record(ofPieChart({
      type: 'bar', secondPieSizePercent: size,
    }));
    const main = slices[0]!;
    expect(boxes).toHaveLength(2);
    const { x, y, w } = boxes[0]!;
    const bottom = boxes[1]!.y + boxes[1]!.h;
    expect(x - (main.cx + main.r)).toBeCloseTo(main.r / 2);
    expect(w).toBeCloseTo(main.r * size / 100);
    expect(bottom - y).toBeCloseTo(2 * main.r * size / 100);
    expect(main.cx - main.r).toBeCloseTo(480 - (x + w));
    expect(segments.map(segment => [segment.x2, segment.y2])).toEqual([
      [x, y], [x, expect.closeTo(bottom)],
    ]);
  });

  it('keeps a second plot larger than the first inside a wide, low frame', () => {
    const { boxes } = record(
      ofPieChart({ type: 'bar', secondPieSizePercent: 200 }), { x: 0, y: 0, w: 900, h: 200 },
    );
    expect(boxes[0]!.y).toBeGreaterThan(0);
    expect(boxes[1]!.y + boxes[1]!.h).toBeLessThan(200);
  });

  it('paints the aggregate slice as the point after the last source point', () => {
    const automatic = record(ofPieChart({})).slices;
    expect(new Set(automatic.map(slice => slice.fill)).size).toBe(6);
    const picture = {
      fillType: 'image' as const, imagePath: 'other.png', mimeType: 'image/png', stretch: true,
    };
    const withPoint = (point: object): ChartModel => ofPieChart({}, {
      series: [{
        // The parser names the series family "pie"; the chart type stays ofPie.
        name: 'S', color: null, values: [40, 25, 15, 12, 8], seriesType: 'pie',
        dataPointOverrides: [{ idx: 5, ...point }],
      }],
    } as Partial<ChartModel>);
    const authored = record(withPoint({ color: '123456' })).slices;
    expect(authored.map(slice => slice.fill === '#123456'))
      .toEqual([false, false, false, true, false, false]);
    expect(collectChartMarkerImageFills(withPoint({ chartexStyle: { fillPaints: [picture] } })))
      .toEqual([picture]);
  });

  it('starts connectors on the near half when every point is moved', () => {
    const { slices, segments } = record(ofPieChart({ splitPos: 5 }));
    const main = slices[0]!;
    for (const segment of segments) expect(segment.x1).toBeGreaterThanOrEqual(main.cx);
  });
});
