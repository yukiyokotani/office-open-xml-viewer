import { describe, expect, it } from 'vitest';
import { gridStepsWithin } from './repeat-grid';

describe('gridStepsWithin', () => {
  it.each([
    ['from the grid origin', [10.5, 23, 5, 0], [15, 20, 25]],
    ['with both ends on the grid', [10, 10, 5, 0], [10, 15]],
    ['with a rounding error at either end', [10 + 1e-9, 10 - 2e-9, 5, 0], [10, 15]],
    ['from an origin left of the range', [1, 14, 4, -103], [1, 5, 9]],
    ['without room for a whole step', [11, 6, 5, 0], []],
  ] as const)('gives the whole steps %s', (_name, [start, extent, step, origin], expected) => {
    expect(gridStepsWithin(start, extent, step, origin)).toEqual(expected);
  });
});
