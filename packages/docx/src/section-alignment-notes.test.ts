// §17.6.23 section alignment on pages that hold footnotes and endnotes.
import { beforeAll, describe, expect, it } from 'vitest';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

beforeAll(() => initParser());

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const paragraph = (runs: string) => `<w:p>${runs}</w:p>`;
const KINDS = ['footnote', 'endnote'] as const;
const notes = {
  parts: Object.fromEntries(KINDS.map((kind) => [`word/${kind}s.xml`,
    `<w:${kind}s ${NS}><w:${kind} w:id="2">${paragraph(text(kind.toUpperCase()))}</w:${kind}></w:${kind}s>`])),
  relationships: KINDS.map((kind) => `<Relationship Id="${kind}" Type="http://schemas.openxmlformats.org/officeDocument/`
    + `2006/relationships/${kind}s" Target="${kind}s.xml"/>`).join(''),
  contentTypes: KINDS.map((kind) => `<Override PartName="/word/${kind}s.xml" ContentType="application/vnd.openxmlformats-`
    + `officedocument.wordprocessingml.${kind}s+xml"/>`).join(''),
};

type Interval = Readonly<{ top: number; bottom: number }>;
/** Where the body text and each note stand on the first page, separators included. */
async function intervals(align: string, lines: number, kinds: readonly string[], beneath: boolean, columns = '') {
  const references = kinds.map((kind) => `<w:r><w:${kind}Reference w:id="2"/></w:r>`).join('');
  const body = paragraph(text('first') + references) + paragraph(text('line')).repeat(lines - 1);
  const { layout } = await paintedDocument(body, { ...notes,
    section: `${beneath ? '<w:footnotePr><w:pos w:val="beneathText"/></w:footnotePr>' : ''}${columns}<w:vAlign w:val="${align}"/>` });
  const page = layout.pages[0]!;
  const span = (nodes: readonly { flowBounds: { yPt: number; heightPt: number } }[]): Interval => ({
    top: Math.min(...nodes.map(({ flowBounds }) => flowBounds.yPt)),
    bottom: Math.max(...nodes.map(({ flowBounds }) => flowBounds.yPt + flowBounds.heightPt)),
  });
  const note = (story: string) => page.layers.notes.filter((node) => node.kind === 'note' && node.source.story === story);
  return { body: span(page.layers.body), footnote: span(note('footnote')), endnote: span(note('endnote')) };
}

const PAGE_END = 720;
describe('the alignment of a section with notes', () => {
  it.each([
    ['footnotes', ['footnote'], false, ''],
    ['endnotes', ['endnote'], false, ''],
    ['both', ['footnote', 'endnote'], false, ''],
    ['footnotes beneath the text', ['footnote'], true, ''],
    ['both, beneath the text', ['footnote', 'endnote'], true, ''],
    ['footnotes of two columns', ['footnote'], false, '<w:cols w:num="2"/>'],
  ] as const)('leaves room for %s', async (_, kinds, beneath, columns) => {
    for (const lines of [3, 50]) {
      const top = await intervals('top', lines, kinds, beneath, columns);
      // The notes that follow the text are part of what is aligned; the
      // others end the page.
      const following = kinds.filter((kind) => kind === 'endnote' || beneath);
      const fixed = kinds.filter((kind) => !following.includes(kind));
      const textEnd = Math.max(top.body.bottom, ...following.map((kind) => top[kind].bottom));
      const free = Math.min(PAGE_END, ...fixed.map((kind) => top[kind].top)) - textEnd;
      expect(free).toBeGreaterThan(0);
      for (const [align, shift] of [['both', 0], ['center', free / 2], ['bottom', free]] as const) {
        const aligned = await intervals(align, lines, kinds, beneath, columns);
        expect(aligned.body.top).toBeCloseTo(top.body.top + shift, 6);
        for (const kind of following) expect(aligned[kind].top).toBeCloseTo(top[kind].top + shift, 6);
        for (const kind of fixed) expect(aligned[kind]).toEqual(top[kind]);
      }
    }
  });
});
