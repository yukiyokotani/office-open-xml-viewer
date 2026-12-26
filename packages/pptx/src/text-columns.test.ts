import { describe, expect, it } from 'vitest';
import { distributeTextColumns, type ColumnLine } from './text-columns.js';

/** Descent of the control's 14 pt Arial in a line of 1.2 times the size. */
const DESCENT = (0.2119 / 1.1172) * 16.8;
/** `count` lines of `height` points with `gap` before and `after` after each,
 *  a quarter of a spaced line being its descent. */
const lines = (count: number, height = 20, gap = 0, after = 0): ColumnLine[] =>
  Array.from({ length: count }, () => ({
    topGapPx: gap,
    lineHeight: height,
    linePx: height + after,
    ...(height > 16.8 && height < 30 && { metricAscent: height * 0.75, metricNaturalDescent: DESCENT }),
  }));
/** Lines in each column. */
const fill = (text: ColumnLine[], capacity: number, columns = 2): number[] => {
  const { starts } = distributeTextColumns(text, columns, capacity, 0);
  return starts.map((start, i) => (starts[i + 1] ?? text.length) - start);
};

// Every expectation is a box of PowerPoint's PDF of the text-column control.
describe('distributeTextColumns', () => {
  it('fills a column to the foot of the box before the next one starts', () => {
    expect(fill(lines(4), 100)).toEqual([4]);
    expect(fill(lines(6), 100)).toEqual([5, 1]);
    expect(fill(lines(8), 100)).toEqual([5, 3]);
    expect(fill(lines(6), 100, 3)).toEqual([5, 1]);
    expect(fill(lines(14), 100, 3)).toEqual([5, 5, 4]);
  });

  it('needs room for the natural descent of the last line only', () => {
    expect(fill(lines(8), 118)).toEqual([5, 3]);
    expect(fill(lines(8), 119)).toEqual([6, 2]);
    expect(fill(lines(8, 16.8), 99)).toEqual([5, 3]);
    expect(fill(lines(8, 16.8), 100.8)).toEqual([6, 2]);
    // Corpus pptx-036: 10 pt on 12 pt lines, the first 13 pt, in 108 pt.
    expect(fill([...lines(1, 13), ...lines(11, 12)], 108)).toEqual([8, 4]);
    expect(fill(lines(12, 12), 108)).toEqual([9, 3]);
  });

  it('grows the columns to the least height that holds the text', () => {
    expect(fill(lines(12), 100)).toEqual([6, 6]);
    expect(fill(lines(17), 100, 3)).toEqual([6, 6, 5]);
    expect(fill(lines(8, 25.2), 84)).toEqual([4, 4]);
    expect(distributeTextColumns(lines(12), 2, 100, 0).height).toBeCloseTo(118.2, 1);
    expect(distributeTextColumns(lines(8), 2, 100, 0).height).toBe(100);
    // Four lines fit in the first column: the block has their whole height.
    expect(distributeTextColumns(lines(4), 2, 100, 0).height).toBeCloseTo(80);
    // An empty fifth line in a face with a deeper descent does not change the
    // split of equal lines (a real slide: 5 and 4).
    const deep = lines(9);
    deep[4] = { ...deep[4]!, metricNaturalDescent: DESCENT + 0.1 };
    expect(fill(deep, 80)).toEqual([5, 4]);
  });

  it('drops the space at the top and at the foot of a column', () => {
    expect(fill(lines(8, 20, 0, 5), 96)).toEqual([4, 4]);
    expect(fill(lines(8, 20, 0, 5), 119)).toEqual([5, 3]);
    // The first paragraph's own space before is no gap of the body (a:bodyPr
    // without spcFirstLastPara).
    const before = lines(8, 20, 5).map((line, i) => (i === 0 ? { ...line, topGapPx: 0 } : line));
    expect(fill(before, 100)).toEqual([4, 4]);
    expect(fill(before, 120)).toEqual([5, 3]);
  });

  it('counts each line with its own height', () => {
    const mixed = [...lines(3, 16.8), ...lines(1, 33.6), ...lines(5, 16.8)];
    expect(fill(mixed, 90)).toEqual([4, 5]);
    expect(fill(mixed, 110)).toEqual([5, 4]);
  });

  it('ends for heights that are not numbers', () => {
    expect(distributeTextColumns(lines(3, NaN), 2, 100, 0).starts).toEqual([0]);
    expect(distributeTextColumns(lines(3), 2, NaN, 0).starts).toEqual([0]);
  });

  it('keeps one line in a column that is lower than it', () => {
    expect(fill(lines(2), 0)).toEqual([1, 1]);
    expect(fill(lines(3), 0)).toEqual([2, 1]);
  });
});
