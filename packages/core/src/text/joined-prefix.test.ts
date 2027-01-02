import { describe, expect, it } from 'vitest';
import { sliceHorizontalExtent } from '../search/highlight-rect.js';
import { joinedPrefixAdvance } from './joined-prefix.js';

const BEH = '\u0628';
const ALEF = '\u0627';
const FATHA = '\u064e';
const TATWEEL = '\u0640';

/** Beh is 20 wide at the end of a word and 5 before a letter that it joins to. */
const measure = (text: string): number => {
  let width = 0;
  for (const [at, letter] of [...text].entries()) {
    const next = [...text].slice(at + 1).find((other) => other !== FATHA);
    width += letter === FATHA ? 0 : letter !== BEH ? 4 : next !== undefined && /[\u0627\u0628\u0640]/u.test(next) ? 5 : 20;
  }
  return width;
};

describe('joinedPrefixAdvance', () => {
  it('measures the letter at the end of a prefix in its joined form', () => {
    expect(joinedPrefixAdvance(BEH + ALEF, 1, measure)).toBe(5);
    expect(joinedPrefixAdvance(BEH + FATHA + BEH + ALEF, 2, measure)).toBe(5);
    expect(joinedPrefixAdvance(BEH + FATHA + ALEF, 1, measure)).toBe(5);
    expect(joinedPrefixAdvance(BEH + TATWEEL, 1, measure)).toBe(5);
  });

  it.each([
    ['the start', BEH + ALEF, 0], ['the end', BEH + ALEF, 2], ['a space', `${BEH} ${BEH}`, 1], ['hamza', `${BEH}\u0621`, 1],
    ['a non-joiner', `${BEH}\u200c${BEH}`, 1], ['a digit', `${BEH}\u0661`, 1], ['Latin', 'ab', 1], ['Hebrew', '\u05d1\u05d0', 1],
  ])('leaves the plain prefix at %s', (_name, text, end) => {
    expect(joinedPrefixAdvance(text, end, () => { throw new Error('measured'); })).toBeUndefined();
  });

  it('gives a slice of a word the width that it has in the word', () => {
    expect(sliceHorizontalExtent(ALEF + BEH + ALEF, 0, 3, measure)).toEqual({ x: 0, width: 13 });
    expect(sliceHorizontalExtent(ALEF + BEH + ALEF, 1, 2, measure)).toEqual({ x: 4, width: 5 });
    expect(sliceHorizontalExtent(ALEF + BEH + ALEF, 2, 3, measure)).toEqual({ x: 9, width: 4 });
  });
});
