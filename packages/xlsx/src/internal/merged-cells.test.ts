import { describe, expect, it } from 'vitest';
import { mergedCellAt, withMergedCells, type CellBounds } from './merged-cells.js';

const cells = (top: number, left: number, bottom = top, right = left): CellBounds => ({ top, left, bottom, right });

/** The rule itself: as long as a merged cell is cut, take it in. */
function expected(area: CellBounds, merges: readonly CellBounds[]): CellBounds {
  const out = { ...area };
  for (let grown = true; grown;) {
    grown = false;
    for (const merge of merges) {
      if (merge.top > out.bottom || merge.bottom < out.top || merge.left > out.right || merge.right < out.left) continue;
      const before = JSON.stringify(out);
      out.top = Math.min(out.top, merge.top);
      out.left = Math.min(out.left, merge.left);
      out.bottom = Math.max(out.bottom, merge.bottom);
      out.right = Math.max(out.right, merge.right);
      grown ||= JSON.stringify(out) !== before;
    }
  }
  return out;
}

describe('merged cells', () => {
  it('widen an area until it cuts none of them', () => {
    let seed = 7;
    const random = (from: number, to: number) => {
      seed = (seed * 1_103_515_245 + 12_345) & 0x7fff_ffff;
      return from + (seed >> 8) % (to - from + 1);
    };
    let widened = 0;
    for (let sheet = 0; sheet < 60; sheet++) {
      const merges = Array.from({ length: random(0, 60) }, () => {
        const top = random(1, 60);
        const left = random(1, 40);
        return cells(top, left, top + random(0, 4), left + random(0, 3));
      });
      for (let i = 0; i < 20; i++) {
        const top = random(1, 60);
        const left = random(1, 40);
        const area = cells(top, left, top + random(0, 6), left + random(0, 6));
        const grown = withMergedCells(area, merges);
        expect(grown).toEqual(expected(area, merges));
        if (JSON.stringify(grown) !== JSON.stringify(area)) widened++;
      }
    }
    expect(widened).toBeGreaterThan(200);
  });

  it('follow a chain in which each touches only the one before', () => {
    const stairs = Array.from({ length: 50 }, (_, i) => cells(60 - i, 10 + i, 61 - i, 11 + i));
    expect(withMergedCells(cells(60, 9, 60, 10), stairs)).toEqual(cells(11, 9, 61, 60));
  });

  it('leave whole rows and columns, and ignore ranges that are no range', () => {
    const merges = [cells(2, 2, 4, 4), cells(9, 9, 8, 8)];
    expect(withMergedCells(cells(3, 1, 3, 16_384), merges)).toEqual(cells(3, 1, 3, 16_384));
    expect(withMergedCells(cells(1, 3, 1_048_576, 3), merges)).toEqual(cells(1, 3, 1_048_576, 3));
    expect(mergedCellAt(4, 3, merges)).toEqual(cells(2, 2, 4, 4));
    expect(mergedCellAt(9, 9, merges)).toEqual(cells(9, 9));
    expect(mergedCellAt(1, 1, undefined)).toEqual(cells(1, 1));
  });

  it('are not all looked at for one area', () => {
    let reads = 0;
    const counted = (merge: CellBounds): CellBounds => ({
      get top() { reads++; return merge.top; }, left: merge.left, bottom: merge.bottom, right: merge.right,
    });
    const count = 40_000;
    // In every row one at the left and one at the right.
    const merges = Array.from({ length: count }, (_, i) =>
      i % 2 ? cells((i >> 1) + 1, 1, (i >> 1) + 1, 2) : cells((i >> 1) + 1, 20, (i >> 1) + 1, 22)).map(counted);
    mergedCellAt(1, 1, merges);
    for (const [area, grown] of [
      [cells(900, 21), cells(900, 20, 900, 22)],
      [cells(1, 5, 20_000, 8), cells(1, 5, 20_000, 8)],
      [cells(5, 2, 15_000, 4), cells(5, 1, 15_000, 4)],
      [cells(1, 1, 20_000, 22), cells(1, 1, 20_000, 22)],
    ]) {
      reads = 0;
      expect(withMergedCells(area, merges)).toEqual(grown);
      expect(reads).toBeLessThan(count / 50);
    }
  });
});
