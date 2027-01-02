import { expect, it } from 'vitest';
import { PptxFindController } from './find.js';
import type { PptxTextRunInfo } from './renderer';

function run(text: string, overrides: Partial<PptxTextRunInfo> = {}): PptxTextRunInfo {
  return {
    text, inShapeX: 0, inShapeY: 0, w: text.length, h: 10,
    fontSize: 10, font: '10px monospace', shapeX: 0, shapeY: 0,
    shapeW: 100, shapeH: 20, rotation: 0, ...overrides,
  };
}

it('maps shared search results and highlights to PPTX slides', async () => {
  const slides = [[run('Hel'), run('lo')], [run('hello')]];
  const find = new PptxFindController(() => slides.length, async (slide) => slides[slide]);
  expect((await find.find('hello')).map((match) => match.location)).toEqual([{ slide: 0 }, { slide: 1 }]);
  find.next();
  expect(find.activeSlide()).toBe(0);
  expect(find.slideHighlights(0)[0].slices).toHaveLength(2);
  expect(find.slideRuns(1)).toEqual(slides[1]);
});

it('matches within a table cell but rejects text crossing cell boundaries', async () => {
  const sameCell = [
    run('Hel', { elementIndex: 0, tableCell: { row: 0, column: 0 } }),
    run('lo', { elementIndex: 0, tableCell: { row: 0, column: 0 } }),
  ];
  const adjacentCells = [
    run('foo', { elementIndex: 0, tableCell: { row: 0, column: 0 } }),
    run('bar', { elementIndex: 0, tableCell: { row: 0, column: 1 } }),
  ];
  const find = new PptxFindController(() => 1, async () => sameCell);
  await expect(find.find('Hello')).resolves.toHaveLength(1);
  find.setSlideRuns(0, adjacentCells);
  await expect(find.find('foobar')).resolves.toEqual([]);
});

it('keeps preview tables separate when they have no source-model locator', async () => {
  const previewRuns = [
    run('Hel', { renderElementIndex: 0, tableCell: { row: 0, column: 0 } }),
    run('lo', { renderElementIndex: 0, tableCell: { row: 0, column: 0 } }),
    run('world', { renderElementIndex: 1, tableCell: { row: 0, column: 0 } }),
  ];
  const find = new PptxFindController(() => 1, async () => previewRuns);
  await expect(find.find('Hello')).resolves.toHaveLength(1);
  await expect(find.find('Helloworld')).resolves.toEqual([]);
});

it('searches several terms at once, and treats an all-empty list as a clear', async () => {
  const slides = [[run('the cat sat')], [run('a concatenated dog')]];
  const find = new PptxFindController(() => slides.length, async (slide) => slides[slide]);
  const matches = await find.find(['dog', 'cat'], { wholeWord: true });
  expect(matches.map((m) => [m.location.slide, m.text])).toEqual([[0, 'cat'], [1, 'dog']]);
  expect(await find.find([''])).toEqual([]);
  expect(find.matches()).toEqual([]);
});

it("carries each term's colour into the matches and the highlights", async () => {
  const find = new PptxFindController(() => 1, async () => [run('the cat and the dog')]);
  const matches = await find.find([{ text: 'dog', color: 'red' }, 'cat']);
  expect(matches.map((m) => [m.text, m.color])).toEqual([['cat', undefined], ['dog', 'red']]);
  expect(find.slideHighlights(0).map((h) => h.color)).toEqual([undefined, 'red']);
  expect(find.next()?.color).toBeUndefined();
  expect(find.next()?.color).toBe('red');
});

it.each([
  ['the end of a shape', { renderElementIndex: 1 }, true],
  ['the end of a cell', { tableCell: { row: 0, column: 1 } }, true],
  ['a paragraph end, a manual break or a tab', { __afterGap: true }, true],
  ['an automatic wrap', { inShapeY: 12 }, false],
  ['a formatting change', { inShapeX: 40 }, false],
] as const)('ends a whole word at %s: %#', async (_seam, second, ends) => {
  const runs = [
    run('Total', { renderElementIndex: 0, tableCell: { row: 0, column: 0 } }),
    run('cost', { renderElementIndex: 0, tableCell: { row: 0, column: 0 }, ...second }),
  ];
  const find = new PptxFindController(() => 1, async () => runs);
  expect(await find.find(['total', 'cost'], { wholeWord: true })).toHaveLength(ends ? 2 : 0);
});

it('keeps the words of separate shapes and cells when a term joins them', async () => {
  const shapes = [run('Total', { renderElementIndex: 0 }), run('cost', { renderElementIndex: 1 })];
  const cells = [0, 1].map((column) =>
    run(['Total', 'cost'][column], { renderElementIndex: 0, tableCell: { row: 0, column } }));
  const paragraphs = [run('Total'), { ...run('cost'), __afterGap: true }];
  for (const [runs, across] of [[shapes, 0], [cells, 0], [paragraphs, 1]] as const) {
    const find = new PptxFindController(() => 1, async () => [...runs]);
    expect((await find.find(['total', 'cost', 'totalcost'], { wholeWord: true })).map((m) => m.text))
      .toEqual(['Total', 'cost']);
    // Within one shape a term may run from paragraph to paragraph.
    expect(await find.find('totalcost')).toHaveLength(across);
  }
});

it('reads a stacked line as one text down its column', async () => {
  const column = (text: string, inShapeX: number) => [...text].map((character, index) =>
    ({ ...run(character, { inShapeX, inShapeY: index * 10 }), ...(index === 0 ? { __afterGap: true } : {}) }));
  const find = new PptxFindController(() => 1, async () => [...column('CAT', 0), ...column('CATS', 20)]);
  expect(await find.find('a', { wholeWord: true })).toEqual([]);
  expect(await find.find('cat', { wholeWord: true })).toHaveLength(1);
});
