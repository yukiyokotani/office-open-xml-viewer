import { expect, it } from 'vitest';
import { DocxFindController } from './find.js';
import { runOverlayRects } from './overlay-geometry.js';
import type { DocxTextRunInfo } from './renderer';

const textRun = (text: string, overrides: Partial<DocxTextRunInfo> = {}): DocxTextRunInfo => ({
  text, x: 0, y: 0, w: text.length, h: 10, fontSize: 10, font: '10px monospace', ...overrides,
});

it('maps shared search results and highlight geometry to DOCX pages', async () => {
  const pages = [[textRun('Hel'), textRun('lo')], [textRun('hello')]];
  const find = new DocxFindController(() => pages.length, async (page) => pages[page]);
  expect((await find.find('hello')).map((match) => match.location)).toEqual([{ page: 0 }, { page: 1 }]);
  find.next();
  expect(find.activePage()).toBe(0);
  expect(find.pageHighlights(0)[0].slices).toHaveLength(2);
  expect(find.pageRuns(1)).toEqual(pages[1]);
});

it('searches several terms at once, and treats an all-empty list as a clear', async () => {
  const pages = [[textRun('the cat sat')], [textRun('a concatenated dog')]];
  const find = new DocxFindController(() => pages.length, async (page) => pages[page]);
  const matches = await find.find(['dog', 'cat'], { wholeWord: true });
  expect(matches.map((m) => [m.location.page, m.text])).toEqual([[0, 'cat'], [1, 'dog']]);
  expect(await find.find([''])).toEqual([]);
  expect(find.matches()).toEqual([]);
});

it("carries each term's colour into the matches and the highlights", async () => {
  const find = new DocxFindController(() => 1, async () => [textRun('the cat and the dog')]);
  const matches = await find.find([{ text: 'dog', color: 'red' }, 'cat']);
  expect(matches.map((m) => [m.text, m.color])).toEqual([['cat', undefined], ['dog', 'red']]);
  expect(find.pageHighlights(0).map((h) => h.color)).toEqual([undefined, 'red']);
  expect(find.next()?.color).toBeUndefined();
  expect(find.next()?.color).toBe('red');
});

// Runs as layout reports them: each line piece with its paragraph, source run
// and line, and no character for what ends a word between two of them.
it.each([
  ['a paragraph end', [{}, { source: 1, y: 20 }], true],
  ['a paragraph that abuts on the same line', [{}, { source: 1, x: 5 }], false],
  ['a manual line break', [{}, { sourceRunIndex: 2, y: 20 }], true],
  ['a tab', [{}, { sourceRunIndex: 1, inlineContent: 'tab' }, { sourceRunIndex: 2 }], true],
  ['a list label', [{ sourceRunIndex: undefined }, {}], true],
  ['a change of direction', [{ direction: 'ltr' }, { direction: 'rtl' }], true],
  ['a formatting change', [{}, { sourceRunIndex: 1 }], false],
  ['a wrap inside the word', [{}, { y: 20 }], false],
  ['a wrap at a formatting change', [{}, { sourceRunIndex: 1, y: 20 }], false],
  ['a formatting change on a turned page', [{ transform: 'rotate(90deg)' }, { sourceRunIndex: 1, y: 20, transform: 'rotate(90deg)' }], false],
  ['a formatting change in a turned text box', [{ transform: 'matrix(0.6, 0.8, -0.8, 0.6, 0, 0)' }, { sourceRunIndex: 1, x: 6, y: 8, transform: 'matrix(0.6, 0.8, -0.8, 0.6, 0, 0)' }], false],
  ['a line break in a turned text box', [{ transform: 'matrix(-1, 0, 0, -1, 0, 0)' }, { sourceRunIndex: 2, y: 20, transform: 'matrix(-1, 0, 0, -1, 0, 0)' }], true],
] as const)('ends a whole word at %s: %#', async (_seam, seams, ends) => {
  const runs = seams.map((seam, index) => {
    const { source = 0, ...rest } = seam as { source?: number } & Partial<DocxTextRunInfo>;
    return textRun(rest.inlineContent ? '' : index === 0 ? 'Total' : 'cost', {
      sourceRunIndex: 0, ...rest, source: { story: 'body', storyInstance: 'body', path: [source] },
    });
  });
  const find = new DocxFindController(() => 1, async () => runs);
  expect(await find.find(['total', 'cost'], { wholeWord: true })).toHaveLength(ends ? 2 : 0);
});

it.each([
  ['cells', { path: [0, 0, 0, 0] }, { path: [0, 0, 1, 0] }, 0],
  ['a cell and the paragraph after its table', { path: [0, 0, 0, 0] }, { path: [1] }, 0],
  ['text boxes', { story: 'textbox', storyInstance: 'a' }, { story: 'textbox', storyInstance: 'b' }, 0],
  ['paragraphs of one text', { path: [0] }, { path: [1] }, 1],
] as const)('keeps the words of separate %s when a term joins them', async (_what, first, second, across) => {
  const source = { story: 'body', storyInstance: 'body', path: [0] } as const;
  const runs = [
    textRun('Total', { sourceRunIndex: 0, source: { ...source, ...first } }),
    textRun('cost', { sourceRunIndex: 0, y: 20, source: { ...source, ...second } }),
  ];
  const find = new DocxFindController(() => 1, async () => runs);
  expect((await find.find(['total', 'cost', 'totalcost'], { wholeWord: true })).map((m) => m.text))
    .toEqual(['Total', 'cost']);
  expect(await find.find('totalcost')).toHaveLength(across);
});

/** One run at x 100, 10px per UTF-16 unit unless `widths` says otherwise,
 * whose cluster boxes stand in visual order; `clip` is the page interval a
 * cell shows of it. */
function clusteredRun(clusters: readonly string[], options: {
  rtl?: boolean; widths?: readonly number[]; clip?: readonly [number, number]; rowHeight?: number;
} = {}): DocxTextRunInfo {
  const widths = options.widths ?? clusters.map((cluster) => cluster.length * 10);
  const w = widths.reduce((sum, width) => sum + width, 0);
  let start = 0;
  let pen = options.rtl ? w : 0;
  const clusterBoxes = clusters.map((cluster, index) => {
    const width = widths[index]!;
    if (options.rtl) pen -= width;
    const box = { start, end: start + cluster.length, x: pen, width, rtl: options.rtl === true };
    if (!options.rtl) pen += width;
    start += cluster.length;
    return box;
  });
  return {
    text: clusters.join(''), x: 100, y: 0, w, h: 20, fontSize: 20, font: '20px serif', clusterBoxes,
    ...(options.clip ? { clips: [{
      x: options.clip[0], y: 0, width: options.clip[1] - options.clip[0], height: options.rowHeight ?? 20,
    }] } : {}),
  };
}
/** The matches of `query`, and the page intervals its first match marks. */
async function marked(run: DocxTextRunInfo, query: string): Promise<{ count: number; intervals: number[][] }> {
  const find = new DocxFindController(() => 1, async () => [run]);
  const count = (await find.find(query)).length;
  const [slice] = find.pageHighlights(0)[0]?.slices ?? [];
  return { count, intervals: slice
    ? runOverlayRects(run, slice.start, slice.end).map((rect) => [run.x + rect.x, run.x + rect.x + rect.width]) : [] };
}

const KSSA = '\u0915\u094D\u0937';
const FAMILY = '\u{1F469}\u200D\u{1F467}';

// A clip that cuts one glyph: what it leaves of the glyph shows every
// character the glyph draws. Each query's own share of the box is hidden.
it.each([
  ['the first letter of a conjunct', [KSSA, 'B'], false, [115, 200], '\u0915', [115, 130]],
  ['the last letter of a conjunct', ['B', KSSA], false, [0, 118], '\u0937', [110, 118]],
  ['the base of a mark', ['e\u0301', 'B'], false, [112, 200], 'e', [112, 120]],
  ['a mark', ['e\u0301'], false, [0, 108], '\u0301', [100, 108]],
  ['the first member of joined emoji', [FAMILY, 'B'], false, [125, 200], '\u{1F469}', [125, 150]],
  ['half of a surrogate pair', ['\u{1F469}', 'B'], false, [112, 200], '\uD83D', [112, 120]],
  ['a right-to-left base of a mark', ['\u05D0\u05B8', '\u05D1'], true, [0, 118], '\u05D0', [110, 118]],
] as const)('finds and marks the shown part of a cut cluster by %s', async (_name, clusters, rtl, clip, query, shown) => {
  expect(await marked(clusteredRun(clusters, { rtl, clip }), query)).toEqual({ count: 1, intervals: [shown] });
});

it('marks a cut cluster whole for a query that goes on into the next one', async () => {
  const run = clusteredRun([KSSA, 'B'], { clip: [115, 200] });
  expect(await marked(run, '\u0937B')).toEqual({ count: 1, intervals: [[115, 140]] });
});

it('marks the shown part of a cluster that a row cuts across its height', async () => {
  const run = clusteredRun([KSSA], { clip: [0, 200], rowHeight: 8 });
  expect((await marked(run, '\u0937')).intervals).toEqual([[100, 130]]);
  expect(runOverlayRects(run, 2, 3)[0]).toMatchObject({ y: 0, height: 8 });
});

// The layout gives lam and alef a cluster each; the alef's is what the
// ligature is wider than a lone lam (about a tenth in common fonts).
it.each(['\u0644', '\u0627', '\u0644\u0627', '\u0628\u0644\u0627'])(
  'finds %s in a lam-alef ligature whose alef end is cut', async (query) => {
    const run = clusteredRun(['\u0628', '\u0644', '\u0627'], { rtl: true, widths: [20, 45, 5], clip: [108, 200] });
    expect(await marked(run, query)).toEqual({ count: 1, intervals: [[108, query.length === 3 ? 170 : 150]] });
  });

it.each(['\u0644', '\u0627', '\u0644\u0627'])(
  'finds %s in a lam-alef ligature of which only the alef end is shown', async (query) => {
    const run = clusteredRun(['\u0628', '\u0644', '\u0627'], { rtl: true, widths: [20, 45, 5], clip: [100, 104] });
    expect(await marked(run, query)).toEqual({ count: 1, intervals: [[100, 104]] });
  });

it('does not extend a cut letter into one it only joins', async () => {
  const run = clusteredRun(['\u0628', '\u062A'], { rtl: true, clip: [100, 105] });
  expect(await marked(run, '\u062A')).toEqual({ count: 1, intervals: [[100, 105]] });
  expect((await marked(run, '\u0628')).count).toBe(0);
});

it('finds nothing in a glyph hidden whole', async () => {
  const conjunct = clusteredRun([KSSA, 'B'], { clip: [130, 200] });
  for (const query of ['\u0915', '\u0937', KSSA, `${KSSA}B`]) expect((await marked(conjunct, query)).count).toBe(0);
  expect((await marked(conjunct, 'B')).count).toBe(1);
  const ligature = clusteredRun(['\u0644', '\u0627', '\u0628'], { rtl: true, clip: [100, 110] });
  for (const query of ['\u0644', '\u0627']) expect((await marked(ligature, query)).count).toBe(0);
});

it.each([
  ['no clip', undefined],
  ['a clip that shows all of it', [100, 200]],
] as const)('keeps the share of each character under %s', async (_name, clip) => {
  const conjunct = clusteredRun([KSSA], { clip });
  expect(await marked(conjunct, '\u0915')).toEqual({ count: 1, intervals: [[100, 110]] });
  expect(await marked(conjunct, '\u0937')).toEqual({ count: 1, intervals: [[120, 130]] });
  const ligature = clusteredRun(['\u0644', '\u0627'], { rtl: true, widths: [45, 5], clip });
  expect(await marked(ligature, '\u0644')).toEqual({ count: 1, intervals: [[105, 150]] });
  expect(await marked(ligature, '\u0627')).toEqual({ count: 1, intervals: [[100, 105]] });
});
