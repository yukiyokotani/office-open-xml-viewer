import { describe, expect, it } from 'vitest';
import { normalizeDocxDocumentModel, normalizeOwnedInternalDocumentModel } from './parser-model.js';
import type { BodyElement, DocxDocumentModel } from './types.js';

// WORD_CONTEXTUAL_SPACING_CELL_EDGES: which paragraphs at a cell edge lose their
// space. Layout reads the resolved values, so the model is the contract.

type Block = Readonly<{ type: string }>;
const p = (styleId: string, over: object = {}): Block => Object.assign({ type: 'paragraph' }, {
  styleId, alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
  spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [], runs: [], ...over,
});
/** The paragraph under test: contextualSpacing with 10pt after. */
const end = (styleId: string, over: object = {}): Block => p(styleId, { contextualSpacing: true, spaceAfter: 10, ...over });
const table = (...rows: (readonly Block[])[][]): Block => ({
  type: 'table', colWidths: [], borders: {}, rows: rows.map((cells) => ({ cells: cells.map((content) => ({ content })) })),
} as Block);
const doc = (body: readonly Block[], settings?: object): DocxDocumentModel => ({
  section: { pageWidth: 600, pageHeight: 800, marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0 },
  headers: { default: null, first: null, even: null }, footers: { default: null, first: null, even: null },
  fontFamilyClasses: {}, body, __documentTypographySettings: { defaultParagraphStyleId: 'Default' }, ...(settings ? { settings } : {}),
} as unknown as DocxDocumentModel);

const tableOf = (blocks: readonly Block[]): Block => blocks.find((block) => block.type === 'table')!;
/** Space after of the last paragraph of a cell of the first table. */
const after = (blocks: readonly Block[], row = 0, cell = 0): number => {
  const content = (tableOf(blocks) as unknown as { rows: { cells: { content: { spaceAfter: number }[] }[] }[] })
    .rows[row]!.cells[cell]!.content;
  return content.at(-1)!.spaceAfter;
};
const normalized = (body: readonly Block[], settings?: object): readonly BodyElement[] => (
  normalizeDocxDocumentModel(doc(body, settings)).body);

/** Space before of the first paragraph of a cell of the first table. */
const before = (blocks: readonly Block[], row = 0, cell = 0): number => (tableOf(blocks) as unknown as {
  rows: { cells: { content: { spaceBefore: number }[] }[] }[] }).rows[row]!.cells[cell]!.content[0]!.spaceBefore;
/** A cell-starting paragraph with contextualSpacing and 6pt before. */
const start = (styleId: string, over: object = {}): Block => p(styleId, { contextualSpacing: true, spaceBefore: 6, ...over });

describe('contextualSpacing at the edges of table cells', () => {
  it('drops the space after when the next cell of the row starts with the same style', () => {
    expect(after(normalized([table([[end('A')], [p('A')]])]))).toBe(0);
    expect(after(normalized([table([[end('A')], [p('B')]])]))).toBe(10);
    // The property counts on the paragraph that owns the space, not on its neighbour.
    expect(after(normalized([table([[end('A', { contextualSpacing: false })], [start('A')]])]))).toBe(10);
  });

  it('drops the space before when the previous cell of the row ends in the same style', () => {
    expect(before(normalized([table([[p('A')], [start('A')]])]), 0, 1)).toBe(0);
    expect(before(normalized([table([[p('B')], [start('A')]])]), 0, 1)).toBe(6);
    expect(before(normalized([table([[end('A')], [start('A', { contextualSpacing: false })]])]), 0, 1)).toBe(6);
  });

  it('takes the end of a row as a paragraph in the default style', () => {
    const rows = normalized([table([[p('A')], [end('Default')]], [[start('Default')], [p('A')]])]);
    expect(after(rows, 0, 1)).toBe(0);
    expect(before(rows, 1, 0)).toBe(0);
    const plain = normalized([table([[p('A')], [end('Default', { contextualSpacing: false })]], [[p('A')], [p('A')]])]);
    expect(after(plain, 0, 1)).toBe(10);
    expect(normalized([table([[p('A')]]), start('Default')])[1]).toMatchObject({ spaceBefore: 0 });
  });

  it('keeps both spaces of another style across the end of a row and of a table', () => {
    const rows = normalized([table([[p('A')], [end('A')]], [[start('A')], [p('A')]])]);
    expect(after(rows, 0, 1)).toBe(10);
    expect(before(rows, 1, 0)).toBe(6);
    const body = normalized([table([[end('A')]]), start('A')]);
    expect(after(body)).toBe(10);
    expect(body[1]).toMatchObject({ spaceBefore: 6 });
  });

  it('takes a paragraph before a table and the first of its first cell as neighbours', () => {
    const body = normalized([end('A'), table([[start('A')]])]);
    expect(body[0]).toMatchObject({ spaceAfter: 0 });
    expect(before(body)).toBe(0);
    expect(normalized([end('A'), table([[p('B')]])])[0]).toMatchObject({ spaceAfter: 10 });
  });

  it('follows the paragraphs into nested tables', () => {
    expect(after(normalized([table([[end('A')], [table([[p('A')]]), p('B')]])]))).toBe(0);
    expect(after(normalized([table([[end('A')], [table([[p('B')]]), p('A')]])]))).toBe(10);
    // The nested row ends before the paragraph that closes the outer cell.
    const outer = (normalized([table([[table([[end('A')]]), p('A')]])])[0] as unknown as {
      rows: { cells: { content: Block[] }[] }[] }).rows[0]!.cells[0]!.content;
    expect(after(outer)).toBe(10);
  });

  it('leaves the gaps between the paragraphs of one cell to their own fold', () => {
    const body = normalized([table([[end('A', { spaceAfter: 7 }), start('A'), end('A')], [p('A')]])]);
    const content = (body[0] as unknown as { rows: { cells: { content: { spaceBefore: number; spaceAfter: number }[] }[] }[] })
      .rows[0]!.cells[0]!.content;
    expect(content.map((paragraph) => [paragraph.spaceBefore, paragraph.spaceAfter])).toEqual([[0, 7], [6, 0], [0, 0]]);
  });

  it('applies to the consumed model too, and not to LibreOffice line boxes', () => {
    const body = [table([[end('A')], [p('A')]])];
    expect(after(normalizeOwnedInternalDocumentModel(doc(structuredClone(body))).document.body)).toBe(0);
    expect(after(normalized(body, { __libreOfficeLineBoxes: true }))).toBe(10);
  });
});
