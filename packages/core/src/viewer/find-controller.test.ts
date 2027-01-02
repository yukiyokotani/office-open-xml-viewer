import { describe, expect, it } from 'vitest';
import { UnitFindController } from './find-controller';

const runs = (texts: string[]) => texts.map((text) => ({ text }));
const controller = (units: string[][]) => new UnitFindController(
  () => units.length,
  async (unit: number) => runs(units[unit] ?? []),
  (unit: number) => ({ unit }),
);

describe('UnitFindController', () => {
  it('finds across runs in unit order, retains case, and cycles highlights', async () => {
    const find = controller([['Hel', 'lo'], ['hello']]);
    expect(await find.find('hello')).toEqual([
      { matchIndex: 0, text: 'Hello', location: { unit: 0 }, term: 0 },
      { matchIndex: 1, text: 'hello', location: { unit: 1 }, term: 0 },
    ]);
    expect(find.next()?.location.unit).toBe(0);
    expect(find.unitHighlights(0)).toEqual([{
      slices: [{ runIndex: 0, start: 0, end: 3 }, { runIndex: 1, start: 0, end: 2 }],
      active: true,
    }]);
    expect(find.prev()?.location.unit).toBe(1);
    expect(find.activeUnit()).toBe(1);
  });

  it('searches several terms, naming the term of each match by its place in the query', async () => {
    const find = controller([['the cat and the dog'], ['dog']]);
    const red = { text: 'dog', color: 'red' };
    const matches = await find.find(['', red, 'cat', 'dog']);
    expect(matches.map((m) => [m.location.unit, m.text, m.term, m.color])).toEqual([
      [0, 'cat', 2, undefined], [0, 'dog', 1, 'red'], [1, 'dog', 1, 'red'],
    ]);
    expect('color' in matches[0]).toBe(false);
    expect(find.unitHighlights(0).map((h) => h.color)).toEqual([undefined, 'red']);
    find.next();
    expect(find.next()).toEqual(matches[1]);
    await expect(find.find(['', { text: '' }])).resolves.toEqual([]);
    expect(find.matches()).toEqual([]);
  });

  it('gives the place of an occurrence that is not accepted to one that overlaps it', async () => {
    // Only text in the second run is accepted, as if the first were hidden.
    const find = new UnitFindController(
      () => 1, async () => runs(['ab', 'cab']), (unit) => ({ unit }),
      (_runs, slices) => slices.every((slice) => slice.runIndex === 1),
    );
    // 'abcab' is the longest match but reaches into the hidden run.
    const matches = await find.find(['abcab', 'ca', 'ab']);
    expect(matches.map((m) => [m.text, m.term])).toEqual([['ca', 1]]);
    expect((await find.find(['abcab', 'ab'])).map((m) => m.text)).toEqual(['ab']);
  });

  it('ends a word where the texts of two runs are not continuous', async () => {
    const units = [runs(['Total', 'Cost']), runs(['Total', 's'])];
    const find = new UnitFindController(
      () => 2, async (unit) => units[unit], (unit) => ({ unit }), undefined, undefined,
      (unitRuns) => unitRuns === units[1],
    );
    expect(await find.find('total', { wholeWord: true })).toMatchObject([{ location: { unit: 0 } }]);
  });

  it('rejects stale collection errors but propagates current errors', async () => {
    let reject!: (reason: Error) => void;
    const find = new UnitFindController(
      () => 1,
      () => new Promise<{ text: string }[]>((_resolve, rejectRuns) => { reject = rejectRuns; }),
      (unit) => ({ unit }),
    );
    const pending = find.find('x');
    find.invalidate();
    reject(new Error('previous load closed'));
    await expect(pending).resolves.toEqual([]);

    const current = new UnitFindController(
      () => 1, async (): Promise<{ text: string }[]> => { throw new Error('current load failed'); },
      (unit) => ({ unit }),
    );
    await expect(current.find('x')).rejects.toThrow('current load failed');
  });

  it('does not publish a scan that resolves after invalidation', async () => {
    let resolve!: (runs: { text: string }[]) => void;
    const find = new UnitFindController(
      () => 1,
      () => new Promise<{ text: string }[]>((done) => { resolve = done; }),
      (unit) => ({ unit }),
    );
    const pending = find.find('a');
    find.invalidate();
    resolve([{ text: 'a' }]);
    await expect(pending).resolves.toEqual([]);
    expect(find.unitRuns(0)).toBeUndefined();
    expect(find.matches()).toEqual([]);
  });

  it('commits a scan atomically and keeps newer visible render geometry', async () => {
    let resolveSecond!: (runs: { text: string; x: number }[]) => void;
    const original = [{ text: 'a', x: 1 }];
    const fresh = [{ text: 'a', x: 20 }];
    const find = new UnitFindController(
      () => 2,
      (unit) => unit === 0 ? Promise.resolve(original) : new Promise<{ text: string; x: number }[]>((resolve) => { resolveSecond = resolve; }),
      (unit) => ({ unit }),
    );
    const pending = find.find('a');
    await Promise.resolve();
    await Promise.resolve();
    expect(find.unitRuns(0)).toBeUndefined();
    find.setUnitRuns(0, fresh);
    resolveSecond([{ text: 'a', x: 2 }]);
    await expect(pending).resolves.toHaveLength(2);
    expect(find.unitRuns(0)).toBe(fresh);
  });

  it('clears matches and cached runs on an empty query', async () => {
    const find = controller([['a']]);
    await find.find('a');
    await expect(find.find('')).resolves.toEqual([]);
    expect(find.matches()).toEqual([]);
    expect(find.unitRuns(0)).toBeUndefined();
    expect(find.next()).toBeNull();
  });

  it('finds the matches of a unit again when its text is divided otherwise', async () => {
    const units = [['fox one'], ['the fox and ', 'the fox'], ['fox']];
    const find = new UnitFindController(() => 3, async (unit: number) => runs(units[unit]), (unit: number) => ({ unit }),
      undefined, undefined, undefined, (unit, texts, [slice]) =>
        unit + texts.slice(0, slice.runIndex).map(({ text }) => text).join('').length + slice.start);
    const further = find.fork();
    const before = await find.find('fox');
    await further.find('the');
    for (let step = 0; step < 3; step++) find.next();
    const marked = (unit: number) => find.unitHighlights(unit).map(({ slices, active }) =>
      [slices.map(({ runIndex, start, end }) => find.unitRuns(unit)![runIndex].text.slice(start, end)).join(''), active]);
    const painted = marked(1);
    find.setUnitRuns(1, runs(['the ', 'fox ', 'and the f', 'ox']));
    expect(marked(1)).toEqual(painted);
    expect(painted).toContainEqual(['fox', true]);
    expect(find.matches()).toEqual(before);
    expect(find.next()).toMatchObject({ matchIndex: 3, location: { unit: 2 } });
    // Other text: the positions behind it move with the number of matches.
    find.setUnitRuns(1, runs(['none']));
    expect(find.matches().map(({ location }) => location.unit)).toEqual([0, 2]);
    expect(find.unitHighlights(2)).toMatchObject([{ active: true }]);
    find.clear();
    find.setUnitRuns(0, runs(['a ', 'fox']));
    expect(find.matches()).toEqual([]);
  });
});
