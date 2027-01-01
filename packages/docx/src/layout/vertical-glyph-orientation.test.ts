import { describe, expect, it } from 'vitest';
import { plannedCellOwners } from './vertical-glyph-orientation.js';

describe('plannedCellOwners', () => {
  it('matches clusters to their planned cells, a sideways cell owning several clusters', () => {
    const cells = [
      { range: { start: 0, end: 1 } },
      { range: { start: 1, end: 4 } },
      { range: { start: 4, end: 6 } },
    ];
    const clusters = [
      { start: 0, end: 1 }, { start: 1, end: 2 }, { start: 2, end: 4 }, { start: 4, end: 6 }, { start: 6, end: 7 },
    ];
    expect(plannedCellOwners(cells, clusters)).toEqual([0, 1, 1, 2, -1]);
  });

  it('walks a long snapped run in linear time', () => {
    const count = 4096;
    let reads = 0;
    const cells = Array.from({ length: count }, (_, index) => ({
      get range() { reads++; return { start: index, end: index + 1 }; },
    }));
    const clusters = Array.from({ length: count }, (_, index) => ({ start: index, end: index + 1 }));
    expect(plannedCellOwners(cells, clusters)).toEqual(clusters.map((_, index) => index));
    expect(reads).toBeLessThanOrEqual(4 * count);
  });
});
