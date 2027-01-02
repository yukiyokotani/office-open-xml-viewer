import { describe, expect, it } from 'vitest';
import { textQuoteResolver, type TextQuote } from './text-quote';

/** Where a quote is in the joined text of `runs`, as `start-end`. */
function at(runs: string | string[], quote: TextQuote): string {
  const list = (typeof runs === 'string' ? [runs] : runs).map((text) => ({ text }));
  const found = textQuoteResolver(list)(quote);
  if (typeof found === 'string') return found;
  const offset = (run: number) => list.slice(0, run).reduce((sum, { text }) => sum + text.length, 0);
  const last = found[found.length - 1];
  return `${offset(found[0].runIndex) + found[0].start}-${offset(last.runIndex) + last.end}`;
}

describe('textQuoteResolver', () => {
  it('finds the one occurrence, case included', () => {
    expect(at('one two three', { text: 'two' })).toBe('4-7');
    expect(at('one two three', { text: 'Two' })).toBe('not-found');
    expect(at('one two two', { text: 'two' })).toBe('ambiguous');
    expect(at('', { text: 'two' })).toBe('not-found');
  });

  it('counts occurrences that overlap', () => {
    expect(at('aaa', { text: 'aa' })).toBe('ambiguous');
    expect(at('aaa', { text: 'aa', occurrence: 0 })).toBe('0-2');
    expect(at('aaa', { text: 'aa', occurrence: 1 })).toBe('1-3');
    expect(at('aaa', { text: 'aa', after: 'a' })).toBe('0-2');
  });

  it('takes null for an omitted field, as JSON may have it', () => {
    const fields = { occurrence: null, before: null, after: null } as unknown as Partial<TextQuote>;
    expect(at('one two', { text: 'two', ...fields })).toBe('4-7');
    expect(at('two two', { text: 'two', ...fields })).toBe('ambiguous');
  });

  it.each([2, -1, 0.5, Number.NaN])('has no occurrence %s of two', (occurrence) => {
    expect(at('two two', { text: 'two', occurrence })).toBe('not-found');
  });

  it('takes the occurrence whose surroundings fit', () => {
    const text = 'a two b, c two d, c two e';
    expect(at(text, { text: 'two', before: 'a ' })).toBe('2-5');
    expect(at(text, { text: 'two', after: ' e' })).toBe('20-23');
    expect(at(text, { text: 'two', before: 'c ', after: ' d' })).toBe('11-14');
    expect(at(text, { text: 'two', before: 'c ' })).toBe('ambiguous');
    expect(at(text, { text: 'two', before: 'a ', after: ' d' })).toBe('not-found');
    expect(at(text, { text: 'two', before: '', after: '' })).toBe('ambiguous');
    // Surroundings adjoin; they are not searched for.
    expect(at(text, { text: 'two', before: 'a' })).toBe('not-found');
  });

  it('counts an occurrence before the surroundings, and takes no other', () => {
    const text = 'a two b two';
    expect(at(text, { text: 'two', occurrence: 1, before: 'b ' })).toBe('8-11');
    expect(at(text, { text: 'two', occurrence: 0, before: 'b ' })).toBe('not-found');
  });

  it('compares 32 units of the surroundings, without control characters', () => {
    const near = 'n'.repeat(32);
    expect(at(`x${near}two${near}x`, { text: 'two', before: `y${near}`, after: `${near}y` })).toBe('33-36');
    expect(at(`${near}two`, { text: 'two', before: `y${near.slice(1)}` })).toBe('not-found');
    expect(at(`x${near}two`, { text: 'two', before: `y${near.slice(16)}\t\n${near.slice(16)}` })).toBe('33-36');
  });

  it('leaves out tabs and line breaks on both sides', () => {
    expect(at('one two', { text: 'on\te\n \v\rtwo' })).toBe('0-7');
    expect(at('one\ttwo', { text: 'onetwo' })).toBe('0-7');
    expect(at('\ta\tb\n', { text: 'b' })).toBe('3-4');
    expect(at('\ta\tb\n', { text: 'a', before: '\t', after: 'b' })).toBe('1-2');
    for (const text of ['', '\t\n\v\r']) expect(at('a\tb', { text })).toBe('not-found');
    // Any other character counts, also one that looks like a space.
    expect(at('a\u00a0b', { text: 'a b' })).toBe('not-found');
  });

  it('measures in UTF-16 units', () => {
    expect(at('😀😀a', { text: 'a' })).toBe('4-5');
    expect(at('😀a😀b', { text: '😀', after: 'b' })).toBe('3-5');
  });

  it('gives the slices of the runs, empty runs left out', () => {
    const runs = [{ text: 'on' }, { text: 'e\tt' }, { text: '' }, { text: 'wo' }];
    const resolve = textQuoteResolver(runs);
    expect(resolve({ text: 'netw' })).toEqual([
      { runIndex: 0, start: 1, end: 2 }, { runIndex: 1, start: 0, end: 3 }, { runIndex: 3, start: 0, end: 1 },
    ]);
    expect(resolve()).toEqual([
      { runIndex: 0, start: 0, end: 2 }, { runIndex: 1, start: 0, end: 3 }, { runIndex: 3, start: 0, end: 2 },
    ]);
  });

  it('gives nothing for the whole of a container without text', () => {
    expect(textQuoteResolver([])()).toEqual([]);
    for (const text of ['', '\t\n']) expect(textQuoteResolver([{ text }])()).toEqual([]);
  });
});
