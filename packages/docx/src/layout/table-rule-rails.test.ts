import { describe, expect, it } from 'vitest';
import type { CanvasPaintContext, PaintCanvas2D } from '../paint/types.js';
import { paintJoinedTableRules } from '../paint/canvas-border.js';
import { joinedTableRules } from './table-rule-rails.js';
import type { ResolvedBorderSegment } from './types.js';

type Edge = ResolvedBorderSegment['edge'];
const WIDTH = { double: 9, triple: 15 } as const;

/** A 2 x 2 table as layout retains it: row boundaries at 0, 60 and 120, the
 * horizontal rules in the band below them, the last one above the end. */
function grid(style: keyof typeof WIDTH, { insideV = true, insideH = true } = {}) {
  const widthPt = WIDTH[style];
  const border = { color: '#000000', widthPt, authoredStyle: style,
    style: style === 'double' ? 'double' as const : 'compound' as const, dashPatternPt: [] };
  const segment = (edge: Edge, x0: number, y0: number, x1: number, y1: number): ResolvedBorderSegment =>
    ({ ...border, edge, from: { xPt: x0, yPt: y0 }, to: { xPt: x1, yPt: y1 } });
  const half = widthPt / 2;
  const bottom = 120 + half;
  return [
    segment('top', 20, half, 220, half),
    ...(insideH ? [segment('between', 20, 60 + half, 220, 60 + half)] : []),
    segment('bottom', 20, bottom, 220, bottom),
    ...([['left', 20], ...(insideV ? [['between', 120]] : []), ['right', 220]] as [Edge, number][]).flatMap(([edge, x]) => [
      segment(edge, x, half, x, 60), segment(edge, x, 60, x, bottom)]),
  ];
}

/** The painted pixels of the joined rules, one per point. */
function painted(borders: readonly ResolvedBorderSegment[]) {
  const pixels = new Set<string>();
  const ctx = { fillStyle: '', setLineDash() {}, fillRect(x: number, y: number, width: number, height: number) {
    for (let row = y; row < y + height; row += 1) for (let column = x; column < x + width; column += 1) pixels.add(`${column},${row}`);
  } } as unknown as PaintCanvas2D;
  const joined = joinedTableRules(borders);
  for (const rules of joined) {
    expect(paintJoinedTableRules(rules, { ctx, scale: 1, dpr: 1 } as CanvasPaintContext)).toBe(true);
  }
  const rows = (x0: number, x1: number, y0: number, y1: number) => Array.from({ length: Math.ceil((y1 - y0) / 3) }, (_, row) =>
    Array.from({ length: Math.ceil((x1 - x0) / 3) }, (_, column) =>
      pixels.has(`${x0 + 1 + column * 3},${y0 + 1 + row * 3}`) ? '#' : '.').join(''));
  return { joined, rows };
}

describe('joinedTableRules', () => {
  // The joints of docx-179 A in the Word PDFs. One character is one line width.
  it('closes double rules to a box round every cell', () => {
    const { rows } = painted(grid('double'));
    expect(rows(16, 31, 0, 15)).toEqual([
      '#####',
      '#....',
      '#.###',
      '#.#..',
      '#.#..',
    ]);
    expect(rows(110, 131, 0, 15)).toEqual([
      '#######',
      '.......',
      '###.###',
      '..#.#..',
      '..#.#..',
    ]);
    expect(rows(110, 131, 54, 75)).toEqual([
      '..#.#..',
      '..#.#..',
      '###.###',
      '.......',
      '###.###',
      '..#.#..',
      '..#.#..',
    ]);
  });

  it('joins the middle lines of triple rules', () => {
    const { rows } = painted(grid('triple'));
    expect(rows(107, 134, 0, 21)).toEqual([
      '#########',
      '.........',
      '#########',
      '....#....',
      '###.#.###',
      '..#.#.#..',
      '..#.#.#..',
    ]);
    expect(rows(107, 134, 54, 81)).toEqual([
      '..#.#.#..',
      '..#.#.#..',
      '###.#.###',
      '....#....',
      '#########',
      '....#....',
      '###.#.###',
      '..#.#.#..',
      '..#.#.#..',
    ]);
  });

  it('runs side rules on where no rule crosses them', () => {
    const { rows } = painted(grid('double', { insideH: false }));
    expect(rows(110, 131, 54, 66)).toEqual(['..#.#..', '..#.#..', '..#.#..', '..#.#..']);
  });

  it('leaves single rules and rules that meet no equal one alone', () => {
    const [top, , bottom] = grid('double');
    expect(joinedTableRules([top!, bottom!])).toEqual([]);
    expect(joinedTableRules(grid('double').map((border) => ({ ...border, style: 'solid' as const })))).toEqual([]);
  });
});
