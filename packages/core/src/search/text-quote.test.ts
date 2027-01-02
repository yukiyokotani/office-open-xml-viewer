import { describe, expect, it } from 'vitest';
import { containerText, textQuoteWriter, type TextQuote } from './text-quote';
import { textQuoteResolver } from './text-quote-resolver';

/** Where a quote is in the joined text of `runs`, as `start-end`. */
function at(runs: string | string[], quote: TextQuote): string {
  const list = (typeof runs === 'string' ? [runs] : runs).map((text) => ({ text }));
  const found = textQuoteResolver(list, containerText)(quote);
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
    const resolve = textQuoteResolver(runs, containerText);
    expect(resolve({ text: 'netw' })).toEqual([
      { runIndex: 0, start: 1, end: 2 }, { runIndex: 1, start: 0, end: 3 }, { runIndex: 3, start: 0, end: 1 },
    ]);
    expect(resolve()).toEqual([
      { runIndex: 0, start: 0, end: 2 }, { runIndex: 1, start: 0, end: 3 }, { runIndex: 3, start: 0, end: 2 },
    ]);
  });

  it('gives nothing for the whole of a container without text', () => {
    expect(textQuoteResolver([], containerText)()).toEqual([]);
    for (const text of ['', '\t\n']) expect(textQuoteResolver([{ text }], containerText)()).toEqual([]);
  });
});

describe('textQuoteWriter', () => {
  const quote = (texts: string[], ...slices: [number, number, number][]) => textQuoteWriter(texts.map((text) => ({ text })))(
    slices.map(([runIndex, start, end]) => ({ runIndex, start, end })))[0];

  it('quotes the text with its surroundings and its occurrence', () => {
    expect(quote(['one two ', 'three two'], [1, 6, 9])).toEqual({ text: 'two', occurrence: 1, before: 'one two three ', after: '' });
    expect(quote(['one two ', 'three two'], [0, 4, 8], [1, 0, 2])).toEqual({ text: 'two th', occurrence: 0, before: 'one ', after: 'ree two' });
    expect(quote(['aaa'], [0, 1, 3])).toMatchObject({ text: 'aa', occurrence: 1 });
    const long = `${'x'.repeat(40)}two${'y'.repeat(40)}`;
    expect(quote([long], [0, 40, 43])).toMatchObject({ before: 'x'.repeat(32), after: 'y'.repeat(32) });
  });

  it('leaves out control characters and halves of surrogate pairs', () => {
    expect(quote(['a\tb\n', '\tc d'], [0, 1, 4], [1, 0, 2])).toEqual({ text: 'bc', occurrence: 0, before: 'a', after: ' d' });
    expect(quote(['a\tb'], [0, 1, 2])).toBeUndefined();
    expect(quote(['abc'], [0, 1, 1])).toBeUndefined();
    const face = '\u{1f600}';
    expect(quote([`${face}${'x'.repeat(31)}two${'y'.repeat(31)}${face}`], [0, 33, 36]))
      .toMatchObject({ before: 'x'.repeat(31), after: 'y'.repeat(31) });
  });

  it('quotes parts with other text between them one by one', () => {
    const write = textQuoteWriter(['one ', 'two\t', '\t three'].map((text) => ({ text })));
    const texts = (...slices: [number, number, number][]) =>
      write(slices.map(([runIndex, start, end]) => ({ runIndex, start, end }))).map(({ text }) => text);
    expect(texts([2, 2, 7], [0, 0, 3])).toEqual(['one', 'three']);
    expect(texts([1, 0, 3], [2, 1, 7])).toEqual(['two three']);
    expect(texts([1, 3, 4])).toEqual([]);
  });

  it('does not count occurrences without the start of the text', () => {
    expect(textQuoteWriter([{ text: 'one two' }], false)([{ runIndex: 0, start: 4, end: 7 }])).toEqual([{ text: 'two', before: 'one ', after: '' }]);
  });

  it('writes what the resolver finds', () => {
    const runs = ['ab\ta', 'bab', '', 'a\nbab'].map((text) => ({ text }));
    const resolve = textQuoteResolver(runs, containerText);
    const write = textQuoteWriter(runs);
    const offsets = runs.flatMap(({ text }, runIndex) => [...text].flatMap((char, start) => /\s/.test(char) ? [] : [{ runIndex, start }]));
    for (const [from, first] of offsets.entries()) for (const last of offsets.slice(from)) {
      const slices = runs.map(({ text }, runIndex) => ({
        runIndex, start: runIndex === first.runIndex ? first.start : 0, end: runIndex === last.runIndex ? last.start + 1 : text.length,
      })).slice(first.runIndex, last.runIndex + 1);
      const found = resolve(write(slices)[0]);
      expect(found).toBeInstanceOf(Array);
      if (typeof found === 'string') continue;
      expect(found[0]).toMatchObject(first);
      expect(found.at(-1)).toMatchObject({ runIndex: last.runIndex, end: last.start + 1 });
    }
  });
});
