import { describe, expect, it } from 'vitest';
import { compareClipLoss, type ClipLoss } from './table-clip-loss.js';

const loss = (units: Record<string, 'hidden' | 'cut'>): ReadonlyMap<string, ClipLoss> => new Map(
  Object.entries(units).map(([key, state]) => [key, { hidden: state === 'hidden', row: 0, cell: 0 }]),
);

describe('compareClipLoss', () => {
  it.each([
    ['a hidden unit shown whole', { a: 'hidden' }, {}, 'restores'],
    ['a hidden unit shown in part', { a: 'hidden' }, { a: 'cut' }, 'restores'],
    ['a cut unit shown whole', { a: 'cut' }, {}, 'restores'],
    ['a run restored beside one cut either way', { a: 'cut', b: 'hidden' }, { a: 'cut' }, 'restores'],
    ['a unit cut either way', { a: 'cut' }, { a: 'cut' }, 'same'],
    ['a unit hidden either way', { a: 'hidden' }, { a: 'hidden' }, 'same'],
    ['no loss', {}, {}, 'same'],
    ['a shown unit cut', {}, { a: 'cut' }, 'worse'],
    ['a cut unit hidden', { a: 'cut' }, { a: 'hidden' }, 'worse'],
    ['one unit restored for another lost', { a: 'hidden' }, { b: 'cut' }, 'worse'],
  ] as const)('%s', (_name, before, after, order) => {
    expect(compareClipLoss(loss(before), loss(after))).toBe(order);
  });
});
