import { describe, expect, it } from 'vitest';
import { RESET_SLICED_TEXT_MEASUREMENT } from './advance.js';
import { splitLineLanguageParts } from './language-parts.js';
import type { LayoutTextSeg, SnapGridClusterCells } from './model.js';

// §17.6.5 snapToChars: the fitter allocates whole cells per East Asian
// cluster (snapGridClusterCells). A segment split into applied-language
// stretches keeps those cells: each stretch is as wide as its cells, so
// alignment, paint and hit testing see the fitter's allocation.

const PITCH = 14;

function snapped(text: string, cells: readonly SnapGridClusterCells[], langs: readonly (string | null)[]): LayoutTextSeg {
  return {
    text,
    measuredWidth: cells.reduce((sum, cluster) => sum + cluster.cells, 0) * PITCH,
    snapGridClass: 'eastAsia',
    snapGridCellPitchPx: PITCH,
    snapGridLeadingPadPx: 0,
    snapGridTrailingPadPx: 0,
    snapGridClusterCells: cells,
    textShapeRequest: {
      canvasLanguagePin: { group: 'eastAsia', route: 'r', lang: langs[0], parts: langs.map((lang, index) => ({ end: index + 1, lang })) },
    },
  } as unknown as LayoutTextSeg;
}

const slice = (segment: LayoutTextSeg, start: number, end: number): LayoutTextSeg =>
  ({ ...segment, text: segment.text.slice(start, end) });
// The breaker's natural advance of a stretch: 10 per character, 21 for the
// ink-grown long-vowel mark.
const natural = (stretch: LayoutTextSeg): number =>
  [...stretch.text].reduce((sum, ch) => sum + (ch === 'ー' ? 21 : 10), 0);

describe('splitLineLanguageParts on a snapToChars segment', () => {
  it('gives each language stretch the fitter\'s cells', () => {
    const segment = snapped('文ー文',
      [{ start: 0, end: 1, cells: 1 }, { start: 1, end: 2, cells: 2 }, { start: 2, end: 3, cells: 1 }],
      ['ja-jp', null, 'ja-jp']);
    const pieces = splitLineLanguageParts([segment], natural, slice, () => false) as LayoutTextSeg[];
    expect(pieces.map((piece) => piece.measuredWidth)).toEqual([14, 28, 14]);
    expect(pieces.map((piece) => piece.snapGridClusterCells)).toEqual([
      [{ start: 0, end: 1, cells: 1 }], [{ start: 0, end: 1, cells: 2 }], [{ start: 0, end: 1, cells: 1 }],
    ]);
  });

  it('walks the allocation once however many stretches there are', () => {
    const count = 128;
    let reads = 0;
    const cells = Array.from({ length: count }, (_, index) => ({ start: index, end: index + 1, cells: 1 }));
    const counted = new Proxy(cells, {
      get(target, key, receiver) {
        if (typeof key === 'string' && /^\d+$/u.test(key)) reads++;
        return Reflect.get(target, key, receiver);
      },
    });
    const segment = snapped('文'.repeat(count), counted,
      Array.from({ length: count }, (_, index) => (index % 2 ? null : 'ja-jp')));
    const pieces = splitLineLanguageParts([segment], natural, slice, () => false);
    expect(pieces).toHaveLength(count);
    expect(reads).toBeLessThanOrEqual(6 * count);
  });
});

describe('splitLineLanguageParts on a segment whose last space is narrowed', () => {
  it('leaves the narrowing with the stretch that holds the space', () => {
    const segment = {
      text: 'ab ', measuredWidth: 27, latinSpaceCompressionPx: 3,
      textShapeRequest: {
        canvasLanguagePin: { group: 'latin', route: 'r', lang: 'en-us', parts: [{ end: 1, lang: 'en-us' }, { end: 3, lang: 'fr-fr' }] },
      },
    } as unknown as LayoutTextSeg;
    const pieces = splitLineLanguageParts([segment], natural,
      (whole, start, end) => ({ ...slice(whole, start, end), ...RESET_SLICED_TEXT_MEASUREMENT }), () => false) as LayoutTextSeg[];
    expect(pieces.map((piece) => [piece.text, piece.measuredWidth, piece.latinSpaceCompressionPx]))
      .toEqual([['a', 10, undefined], ['b ', 17, 3]]);
  });
});
