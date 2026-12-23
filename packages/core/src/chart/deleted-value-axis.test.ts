// Two axis pairs with a deleted value axis, as in the Word, PowerPoint and Excel
// control exports column-deleted-axis-r1.
import { describe, expect, it } from 'vitest';
import type { ChartModel, SecondaryValueAxis } from '../types/chart';
import { renderChart } from './renderer.js';

const W = 360, H = 216, FIRST = '#0000aa', SECOND = '#00aa00';
interface Drawn { heights: Record<string, number[]>; tops: Record<string, number[]>; widths: Record<string, number[]>; line: number[]; texts: string[]; plot: number[] }

function draw(over: Partial<ChartModel> = {}, second: Partial<SecondaryValueAxis> = {}, kinds = ['bar', 'bar'], groupings = ['clustered', 'clustered'], values = [[2, 3, 1], [1, 2, 2], [40, 80, 20], [30, 20, 10]], overlapGroup = 0): Drawn {
  const drawn: Drawn = { heights: {}, tops: {}, widths: {}, line: [], texts: [], plot: [] };
  const state: Record<string, unknown> = { font: '10px x' };
  let path: number[] = [];
  const calls: Record<string, unknown> = {
    measureText: (text: string) => ({ width: text.length * 5, fontBoundingBoxAscent: 9, fontBoundingBoxDescent: 3 }),
    getLineDash: () => [],
    beginPath: () => { path = []; }, moveTo: (_x: number, y: number) => { path.push(y); }, lineTo: (_x: number, y: number) => { path.push(y); },
    stroke: () => { if (String(state.strokeStyle).toLowerCase() === SECOND && path.length === 3) drawn.line = path; },
    fillText: (text: string) => { drawn.texts.push(text); },
    fillRect: (_x: number, y: number, w: number, h: number) => {
      const color = String(state.fillStyle).toLowerCase();
      if (color === '#abcdef') drawn.plot = [y, h];
      if (color !== FIRST && color !== SECOND) return;
      (drawn.heights[color] ??= []).push(Math.abs(h));
      (drawn.tops[color] ??= []).push(Math.min(y, y + h));
      (drawn.widths[color] ??= []).push(w);
    },
  };
  const group = (index: number) => ({
    kind: kinds[index], seriesStart: index * 2, seriesCount: 2, categoryAxis: index ? 'secondary' : 'primary', valueAxis: index ? 'secondary' : 'primary',
    grouping: groupings[index], barDirection: 'col',
  });
  renderChart(new Proxy(state, {
    get: (target, key: string) => target[key] ?? calls[key] ?? (() => undefined),
    set: (target, key: string, value) => { target[key] = value; return true; },
  }) as unknown as CanvasRenderingContext2D, {
    chartType: 'clusteredBar', title: null, categories: ['A', 'B', 'C'], showDataLabels: false, showLegend: false, subtotalIndices: [],
    plotAreaBg: 'ABCDEF', catAxisFontSizeHpt: 1000, valAxisFontSizeHpt: 1000, catAxisCrossBetween: 'between', plotGroups: [group(0), group(1)],
    secondaryValAxis: { min: null, max: null, title: null, hidden: false, fontSizeHpt: 1000, ...second },
    secondaryCatAxis: { hidden: true },
    series: values.map((list, index) => ({
      name: `S${index}`, color: index < 2 ? FIRST.slice(1) : SECOND.slice(1), values: list, showMarker: false,
      seriesType: kinds[index >> 1], ...(index > 1 && { useSecondaryAxis: true }),
      ...(kinds[index >> 1] === 'bar' && { barGroupIndex: index >> 1, barGroupGrouping: groupings[index >> 1], barGroupGapWidth: 150, ...(index >> 1 === overlapGroup && over.barOverlap != null && { barGroupOverlap: over.barOverlap }) }),
    })),
    ...over,
  } as unknown as ChartModel, { x: 0, y: 0, w: W, h: H }, 1);
  return drawn;
}
/** The values that the columns stand for on an axis of `range`. */
const read = ({ heights, plot }: Drawn, color: string, range: number): number[] => heights[color].map(height => height / plot[1] * range);
const near = (actual: number[], expected: number[]): void => {
  expect(actual).toHaveLength(expected.length);
  actual.forEach((value, index) => { expect(value).toBeCloseTo(expected[index], 6); });
};
const BOTH = [40, 30, 80, 20, 20, 10], SMALL = [2, 1, 3, 2, 1, 2];

describe('a deleted value axis', () => {
  it.each<[string, Partial<ChartModel>, Partial<SecondaryValueAxis>]>([
    ['second', {}, { hidden: true }], ['first', { valAxisHidden: true }, {}], ['both', { valAxisHidden: true }, { hidden: true }],
  ])('puts both groups on one scale: %s', (_name, over, second) => {
    const drawn = draw(over, second);
    near(read(drawn, SECOND, 90), BOTH);
    near(read(drawn, FIRST, 90), SMALL);
    expect(drawn.texts.includes('90')).toBe(!(over.valAxisHidden && second.hidden));
  });

  it('leaves two scales where an axis is shown or only hides its labels', () => {
    for (const second of [{}, { tickLabelPos: 'none' }]) {
      const drawn = draw({}, second);
      near(read(drawn, SECOND, 90), BOTH);
      near(read(drawn, FIRST, 3.5), SMALL);
    }
  });

  it('takes the bounds of the axis that is shown', () => {
    near(read(draw({ valMax: 200 }, { hidden: true, max: 1000 }), SECOND, 200), BOTH);
    near(read(draw({ valAxisHidden: true, valMax: 1000 }, { max: 200 }), FIRST, 200), SMALL);
  });

  it('keeps the direction of each axis', () => {
    const drawn = draw({}, { hidden: true, orientation: 'maxMin' });
    near(read(drawn, SECOND, 90), BOTH);
    drawn.tops[SECOND].forEach(top => { expect(top).toBeCloseTo(drawn.plot[0], 6); });
    drawn.tops[FIRST].forEach((top, index) => { expect(top + drawn.heights[FIRST][index]).toBeCloseTo(drawn.plot[0] + drawn.plot[1], 6); });
  });

  it('counts shares of 100% as 1 beside plain values', () => {
    const drawn = draw({ chartType: 'stackedBarPct' }, { hidden: true }, ['bar', 'bar'], ['percentStacked', 'clustered']);
    const range = 80 * drawn.plot[1] / drawn.heights[SECOND][2];
    near(read(drawn, SECOND, range), BOTH);
    near(read(drawn, FIRST, range), [2 / 3, 1 / 3, 3 / 5, 2 / 5, 1 / 3, 2 / 3]);
  });

  it('ends a percent axis on a whole unit above the other group', () => {
    const drawn = draw(
      { chartType: 'stackedBarPct' } as Partial<ChartModel>, { hidden: true }, ['bar', 'line'], ['percentStacked', 'standard'],
      [[2, 3, 1], [1, 2, 2], [0.4, 0.8, 0.2], [0.5, 1.3, 0.7]],
    );
    // Word draws 0% to 140% here.
    expect(drawn.texts).toContain('140%');
    near(read(drawn, FIRST, 1.4), [2 / 3, 1 / 3, 3 / 5, 2 / 5, 1 / 3, 2 / 3]);
    near(drawn.line.map(y => (drawn.plot[0] + drawn.plot[1] - y) / drawn.plot[1] * 1.4), [0.5, 1.3, 0.7]);
  });

  // Word, controls column-deleted-axis-r1 and deleted-axis-review.
  it.each([
    ['bar', 1.3, 140, 140, 20], ['bar', 80, 8000, 9000, 1000], ['line', 1.3, 140, 140, 20], ['line', 80, 8000, 9000, 1000], ['line', 83, 9000, 9000, 1000],
  ])('labels a percent axis beside a %s group up to %d', (kind, top, percentMax, plainMax, unit) => {
    // The labels of the percent axis, or as ratios those of the other one.
    for (const first of [true, false]) {
      const max = first ? percentMax : plainMax;
      const percent = [[2, 3, 1], [1, 2, 2]], other = [[top / 2, top, top / 4], [top / 4, top / 8, top / 8]];
      const { texts } = draw(
        { chartType: 'stackedBarPct', ...(!first && { valAxisHidden: true }) } as Partial<ChartModel>, { hidden: first },
        ['bar', kind], ['percentStacked', kind === 'bar' ? 'clustered' : 'standard'], [...percent, ...other],
      );
      const ticks = texts.filter(text => /^[\d.]+%?$/.test(text)).map(text => parseFloat(text) * (text.endsWith('%') ? 1 : 100));
      const expected = Array.from({ length: max / unit + 1 }, (_, index) => index * unit);
      near(ticks.sort((a, b) => a - b), expected);
    }
  });

  it('does not bring zero into the scale of lines far above it', () => {
    const values = [[1000, 1010, 1020], [1005, 1015, 1025], [1030, 1040, 1050], [1035, 1045, 1055]];
    const { texts } = draw({ chartType: 'line', valAxisHidden: true } as Partial<ChartModel>, {}, ['line', 'line'], ['standard', 'standard'], values);
    expect(texts).toContain('1060');
    expect(texts).not.toContain('0');
  });

  // Word control deleted-axis-review-3.
  it.each<[string, string, Partial<ChartModel>, Partial<SecondaryValueAxis>, number[], string[], string[]]>([
    ['second', 'bar', {}, { hidden: true }, [0.05, 0.2, 0.1], ['0.25'], ['1.2']],
    ['second', 'line', {}, { hidden: true }, [1010, 1020, 1015], [], ['0', '1200']],
    ['first', 'line', { valAxisHidden: true }, {}, [0.05, 0.2, 0.1], ['0', '1.2'], ['0.25']],
    ['first', 'line', { valAxisHidden: true }, {}, [1010, 1020, 1015], ['0', '1200'], []],
  ])('has an empty group on the deleted %s axis beside a %s group (case %#)', (deleted, kind, over, second, values, shown, absent) => {
    const empty = [null, null, null] as unknown as number[];
    const { texts } = draw(
      { ...over, ...(deleted === 'second' && kind === 'line' && { chartType: 'line' }) } as Partial<ChartModel>, second,
      deleted === 'second' ? [kind, 'line'] : ['bar', kind], ['standard', 'standard'],
      deleted === 'second' ? [values, values, empty, empty] : [empty, empty, values, values],
    );
    shown.forEach(text => { expect(texts).toContain(text); });
    absent.forEach(text => { expect(texts).not.toContain(text); });
  });

  it.each([['bar', 'line'], ['line', 'line'], ['area', 'line']])('covers a %s and a %s group', (first, second) => {
    const drawn = draw({ chartType: first === 'bar' ? 'clusteredBar' : first } as Partial<ChartModel>, { hidden: true }, [first, second], ['standard', 'standard']);
    const [top, height] = drawn.plot;
    near(drawn.line.map(y => (top + height - y) / height * 90), [30, 20, 10]);
    expect(drawn.texts).toContain('90');
  });
});

it('gives a second column group without an overlap none, not that of the first', () => {
  const { widths } = draw({ chartType: 'stackedBar', barOverlap: 100 } as Partial<ChartModel>, {}, ['bar', 'bar'], ['stacked', 'clustered']);
  expect(widths[SECOND][0] / widths[FIRST][0]).toBeCloseTo(2.5 / 3.5, 6);
});

it('gives a first column group without an overlap none, not that of the second', () => {
  const { widths } = draw({ barOverlap: 100 }, {}, undefined, undefined, undefined, 1);
  expect(widths[FIRST][0] / widths[SECOND][0]).toBeCloseTo(2.5 / 3.5, 6);
});
