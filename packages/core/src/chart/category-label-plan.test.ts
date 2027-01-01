// Interval, angle and lines of category labels, as in the Word, PowerPoint and
// Excel control exports dense-categories-r1 to -r3, label-height, label-share and hbar-skip.
import { describe, expect, it, vi } from 'vitest';
import type { ChartModel } from '../types/chart';
import { renderChart } from './renderer.js';
import { flatLabelsBreak, planCategoryLabels, wrapCategoryLabel } from './shared/category-label-plan.js';

const FONT = 10; // Every character is 5 px wide, a line 12 px high.
const measure = (font: unknown) => (text: string) => {
  const size = parseFloat(/([\d.]+)px/.exec(String(font))![1]);
  return { width: text.length * size / 2, fontBoundingBoxAscent: size * 0.9, fontBoundingBoxDescent: size * 0.3 };
};
const context = (over: Record<string, unknown> = {}): CanvasRenderingContext2D => new Proxy({ font: '10px x' } as Record<string, unknown>, {
  get: (target, key: string) => key === 'measureText' ? measure(target.font)
    : over[key] ?? target[key] ?? (key === 'getLineDash' ? () => [] : () => undefined),
  set: (target, key: string, value) => { target[key] = value; return true; },
}) as unknown as CanvasRenderingContext2D;
const model = (categories: string[], over: Partial<ChartModel> = {}): ChartModel => ({
  chartType: 'clusteredBar', title: null, categories, showDataLabels: false, showLegend: false, subtotalIndices: [],
  catAxisFontSizeHpt: FONT * 100, valAxisFontSizeHpt: FONT * 100, catAxisCrossBetween: 'between',
  series: [{ name: 'S', color: '0000AA', values: categories.map((_, index) => index % 7 + 1) }], ...over,
} as unknown as ChartModel);
const names = (count: number, text = 'Name'): string[] => Array.from({ length: count }, () => text);
/** Interval and degrees for `slot` px per category. */
function plan(categories: string[], slot: number, over: Partial<ChartModel> = {}): [number, number] {
  const chart = model(categories, over);
  const found = planCategoryLabels(context(), chart, categories, undefined, FONT, slot * categories.length);
  return [found?.catAxisTickLabelSkip ?? chart.catAxisTickLabelSkip ?? 1, (found?.catAxisLabelRotation ?? 0) / 60_000];
}

describe('dense category labels', () => {
  it.each<[string, number, [number, number]]>([
    ['stay flat while the widest word fits', 20, [1, 0]],
    ['turn by 45 degrees where the lines still fit', 17, [1, -45]],
    ['stand upright where only a line height fits', 12, [1, -90]],
    ['show every second flat before turning more of them', 11, [2, 0]],
    ['take the smallest interval that fits', 5, [3, -90]],
  ])('%s', (_name, slot, expected) => expect(plan(names(20), slot)).toEqual(expected));

  it('break at spaces only, in any script', () => {
    expect(plan(names(8, 'Two words'), 25)).toEqual([1, 0]);
    expect(plan(names(8, 'Two-words'), 25)).toEqual([1, -45]);
    expect(plan(names(8, '売上原価変化'), 25)).toEqual([1, -45]);
    expect(wrapCategoryLabel(context(), '売上原価 1', 22)).toEqual(['売上原価', '1']);
    expect(wrapCategoryLabel(context(), 'Unbreakable', 22)).toEqual(['Unbreakable']);
  });

  it('share the axis among the names that are not empty', () => {
    const everySecond = [...Array.from({ length: 24 }, (_, index) => (index % 2 ? 'Name' : '')), 'Name'];
    expect(plan(everySecond, 11)).toEqual([1, 0]); // The last two stand side by side and overlap.
    expect(plan(everySecond, 9)).toEqual([1, -45]);
    expect(plan(names(20, ''), 2)).toEqual([1, 0]);
    expect(plan([...names(5), ...names(20, '')], 4)).toEqual([1, 0]); // At one end, they overlap.
  });

  it('keep an authored interval, and an authored angle', () => {
    expect(plan(names(30), 5, { catAxisTickLabelSkip: 4 })).toEqual([4, 0]);
    expect(plan(names(30), 5, { catAxisTickLabelSkip: 1 })).toEqual([1, -90]);
    expect(plan(names(30, 'A'), 4, { catAxisTickLabelSkip: 1 })).toEqual([1, 0]);
    expect(plan(names(30), 9, { catAxisLabelRotation: -45 * 60_000 })).toEqual([2, -45]);
    expect(plan(names(30), 9, { catAxisLabelRotation: 0 })).toEqual([3, 0]);
    expect(plan(names(30), 17, { catAxisLabelRotation: -60_000_000 })).toEqual([1, -45]);
    expect(plan(names(30), 5, { catAxisTickLabelSkip: 1, catAxisLabelRotation: 0 })).toEqual([1, 0]);
  });

  it('are counted once for all the intervals', () => {
    const passes = (axisPx: number): number => {
      const categories = names(400);
      const filter = vi.spyOn(Array.prototype, 'filter');
      const skip = planCategoryLabels(context(), model(categories), categories, undefined, FONT, axisPx)?.catAxisTickLabelSkip;
      const count = filter.mock.contexts.filter(list => (list as unknown[]).length === categories.length).length;
      filter.mockRestore();
      expect(skip).toBeGreaterThan(1);
      return count;
    };
    expect(passes(24)).toBe(passes(2400));
  });

  it('leave date axes, levels and hidden labels alone', () => {
    for (const over of [{ catAxisIsDate: true }, { catAxisHidden: true }, { catAxisTickLabelPos: 'none' }, { categoryLevels: [names(30), names(30)] }]) {
      expect(plan(names(30), 5, over as unknown as Partial<ChartModel>)).toEqual([1, 0]);
    }
  });

  it.each(['clusteredBar', 'line', 'area'])('%s: leaves a long name on one line where its lines would take the plot', (chartType) => {
    const long = 'word '.repeat(28).trim();
    const drawn = (h: number, title: string | null = null): string[] => {
      const texts: string[] = [];
      renderChart(context({ fillText: (text: string) => { texts.push(text); } }), model([long, 'B', 'C'], { chartType, title }), { x: 0, y: 0, w: 400, h }, 1);
      return texts.filter(text => text.includes('word'));
    };
    expect(drawn(400).length).toBeGreaterThan(4);
    expect(drawn(100)).toEqual([long]);
    // The height that a title takes is missing for the lines.
    const lowest = (title: string | null): number => Array.from({ length: 300 }, (_, index) => 100 + index).find(h => drawn(h, title).length > 1)!;
    expect(lowest('Title')).toBeGreaterThan(lowest(null) + 10);
  });

  it('are broken while the plot above them is as high as they are', () => {
    const chart = model(['A', 'B']);
    expect(flatLabelsBreak(context(), chart, 3, FONT, 60)).toBe(true); // 60 less two more lines leaves three.
    expect(flatLabelsBreak(context(), chart, 3, FONT, 59)).toBe(false);
    expect(flatLabelsBreak(context(), { ...chart, plotAreaManualLayout: { layoutTarget: 'inner' } } as unknown as ChartModel, 3, FONT, 1)).toBe(true);
  });

  it.each<[string, number, Partial<ChartModel>, number]>([
    ['every label while the lines fit', 12, {}, 1],
    ['an authored interval', 12, { catAxisTickLabelSkip: 3 }, 3],
    ['an authored interval in reversed order', 12, { catAxisTickLabelSkip: 3, catAxisOrientation: 'maxMin' }, 3],
    ['the fewest at which the lines do not overlap', 40, {}, 3],
    ['the same with an angle, as they are drawn flat', 40, { catAxisLabelRotation: 90 * 60_000 }, 3],
    ['every label where the file says so', 40, { catAxisTickLabelSkip: 1 }, 1],
  ])('beside horizontal bars show %s', (_name, count, over, skip) => {
    const texts: string[] = [];
    const chart = model(Array.from({ length: count }, (_, index) => `N${100 + index}`), { chartType: 'clusteredBarH', ...over });
    renderChart(context({ fillText: (text: string) => { texts.push(text); } }), chart, { x: 0, y: 0, w: 360, h: 216 }, 1);
    expect(texts.filter(text => /^N\d/.test(text)))
      .toEqual(Array.from({ length: Math.ceil(count / skip) }, (_, index) => `N${100 + index * skip}`));
  });

  it.each(['clusteredBar', 'line', 'area'])('%s: paints the chart once, with the labels of the plan', (chartType) => {
    const texts: string[] = [];
    const turns: number[] = [];
    const chart = model(Array.from({ length: 60 }, (_, index) => `N${100 + index}`), { chartType, title: 'Once' });
    renderChart(context({
      fillText: (text: string) => { texts.push(text); }, rotate: (angle: number) => { turns.push(angle * 180 / Math.PI); },
    }), chart, { x: 0, y: 0, w: 480, h: 320 }, 1);
    expect(texts.filter(text => text === 'Once')).toHaveLength(1);
    expect(texts.filter(text => /^N\d/.test(text))).toEqual(Array.from({ length: 30 }, (_, index) => `N${100 + index * 2}`));
    expect(turns).toHaveLength(30);
    expect(turns.every(turn => Math.abs(turn + 90) < 1e-9)).toBe(true);
  });
});
