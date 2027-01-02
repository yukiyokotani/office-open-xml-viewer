// Footnotes that their page cannot hold, or that go on in another section
// (§17.11.10, §17.11.21).
import { beforeAll, expect, it } from 'vitest';
import type { PaintNode } from './layout/types.js';
import { initParser, paintedDocument } from './test-support/painted-glyphs.test-support.js';

beforeAll(() => initParser());

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const paragraph = (runs: string, properties = '') => `<w:p><w:pPr>${properties}</w:pPr>${runs}</w:p>`;
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const reference = text('a') + '<w:r><w:footnoteReference w:id="2"/></w:r>';
const withNote = (content: string) => ({
  parts: { 'word/footnotes.xml': `<w:footnotes ${NS}><w:footnote w:id="2">${content}</w:footnote></w:footnotes>` },
  relationships: '<Relationship Id="n" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
  contentTypes: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
});
const textOf = (node: PaintNode): string => node.kind === 'paragraph'
  ? node.lines.flatMap((line) => line.placements.map((placement) => (placement.kind === 'text' ? placement.text : ''))).join('')
  : node.kind === 'note' ? node.story.blocks.map(textOf).join('') : '';
const notesOf = (layout: Awaited<ReturnType<typeof paintedDocument>>['layout']) =>
  layout.pages.map((page) => page.layers.notes.map(textOf).join('')).filter((value) => value !== '');

it.each([[1, 1], [4000, 20]])('places a note one unit per page where a page of %i×%i twips holds not even its separator', async (width, height) => {
  const size = `<w:pgSz w:w="${width}" w:h="${height}"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/>`;
  const { layout } = await paintedDocument(paragraph(reference, `<w:sectPr>${size}</w:sectPr>`) + paragraph(''), {
    ...withNote(paragraph(text('one')) + paragraph(text('two'))), allowFootnoteContinuation: true });
  const notes = notesOf(layout);
  expect(notes.length).toBeGreaterThan(1);
  expect(notes.join('')).toBe('onetwo');
});

it('carries a note into a section whose character grid breaks its lines elsewhere', async () => {
  const note = Array.from({ length: 3000 }, (_, index) => String.fromCodePoint(0x4e00 + index)).join('');
  const grid = (charSpace: number) => `<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="${charSpace}"/>`;
  const page = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
  const { layout } = await paintedDocument(
    paragraph(text('line')).repeat(20) + paragraph(reference, `<w:sectPr>${page}${grid(1000)}</w:sectPr>`) + paragraph(text('next')),
    { ...withNote(paragraph(text(note))), allowFootnoteContinuation: true, section: `<w:type w:val="continuous"/>${grid(-2000)}` },
  );
  const notes = notesOf(layout);
  expect(notes.length).toBeGreaterThan(1);
  expect(notes.join('')).toBe(note);
});
