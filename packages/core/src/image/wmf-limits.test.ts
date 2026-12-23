import { describe, expect, it, vi } from 'vitest';
import { getOoxmlDecodedImageLimitDetails } from './pixel-budget.js';
import { playWmf } from './wmf.js';

// The real limit is about eight million commands. A small one keeps the same
// two paths to it short.
const LIMIT = vi.hoisted(() => 20_000);
vi.mock('./pixel-budget.js', async (original) => ({
  ...await original<typeof import('./pixel-budget.js')>(),
  MAX_METAFILE_CLIP_COMMANDS: LIMIT,
}));

/** A WMF of `[function, ...16-bit parameters]` records with a brush selected. */
function wmf(...records: number[][]): Uint8Array {
  const all = [[0x020c, 4000, 4000], [0x02fc, 0, 0xff, 0, 0], [0x012d, 0], ...records];
  const words = [1, 9, 0x300, 0, 0, 1, 0, 0, 0];
  for (const record of all) words.push(record.length + 2, 0, ...record);
  return new Uint8Array(new Uint16Array(words).buffer);
}

const exclude = (l: number, t: number, r: number, b: number) => [0x0415, b, r, t, l];
const drawing = [0x041b, 4000, 4000, 0, 0];
/** Every second row and column cut out: (count + 1)² pieces remain. */
const grid = (count: number) => [
  ...Array.from({ length: count }, (_, i) => exclude(0, 2 * i + 1, 4000, 2 * i + 2)),
  ...Array.from({ length: count }, (_, i) => exclude(2 * i + 1, 0, 2 * i + 2, 4000)),
];

function play(file: Uint8Array) {
  const calls = { rect: 0, clip: 0 };
  const ctx = new Proxy({}, {
    get: (_, key) => () => { if (key === 'rect' || key === 'clip') calls[key]++; },
    set: () => true,
  }) as CanvasRenderingContext2D;
  try {
    playWmf(file, ctx, 4000, 4000);
    return { ...calls, metric: undefined };
  } catch (error) {
    return { ...calls, metric: getOoxmlDecodedImageLimitDetails(error)?.metric };
  }
}

describe('playWmf clip work limit', () => {
  it('ends crossing strips before their pieces are made', () => {
    expect(play(wmf(...grid(5), drawing))).toEqual({ rect: 36, clip: 1, metric: undefined });
    expect(play(wmf(...grid(100), drawing))).toEqual({ rect: 0, clip: 0, metric: 'metafile-path-commands' });
  });

  it('counts every trace of a region, across a saved device context', () => {
    const again = [[0x001e], [0x0220, 0, 0], drawing, [0x0127, -1]];
    const repeat = (count: number) =>
      play(wmf(...grid(5), ...Array.from({ length: count }, () => again).flat()));
    expect(repeat(10)).toEqual({ rect: 360, clip: 10, metric: undefined });
    const ended = repeat(200);
    expect(ended.metric).toBe('metafile-path-commands');
    expect(ended.rect).toBeLessThan(LIMIT / 5);
  });
});
