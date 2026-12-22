import { describe, expect, it } from 'vitest';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { canvas } from './test-support/one-paragraph-layout.test-support.js';
import type { ResolvedFontMetric } from '@silurus/ooxml-core';
import type { ParagraphLayout, TableLayout } from './layout/types.js';
import type { DocxDocumentModel, SectionProps } from './types';

// WORD_AUTHORED_ROW_HEIGHT_PAGE_BOUNDARY in whole documents. Every line is
// 10pt high and the body band holds 200pt.
const FACES: Record<string, ResolvedFontMetric> = { 'row face': {
  family: 'Row Face', requestedFamily: 'Row Face', sourceIdentity: 'test-resource:row', farEastCodePage: false,
  lineHeightRatio: 1, designAscentRatio: 0.8, designDescentRatio: 0.2,
} };
const SECTION = {
  pageWidth: 300, pageHeight: 240, marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
} as SectionProps;
const NO_BORDERS = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
const run = (value: string, extra: object = {}) => ({
  type: 'text', text: value, bold: false, italic: false, underline: false, strikethrough: false,
  fontSize: 10, color: null, fontFamily: 'Row Face', isLink: false, background: null,
  vertAlign: null, hyperlink: null, ...extra,
});
const para = (value: string, extra: readonly object[] = []) => ({
  type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
  spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
  runs: [run(value), ...extra], defaultFontSize: 10, defaultFontFamily: 'Row Face', widowControl: false,
});
const paras = (name: string, count: number) => Array.from({ length: count }, (_, index) => para(`${name}${index + 1}`));
const cell = (content: readonly object[]) => ({
  content, colSpan: 1, vMerge: null, borders: NO_BORDERS, background: null, vAlign: 'top', widthPt: 100,
});
const row = (contents: readonly (readonly object[])[], minimumPt?: number, isHeader = false) => ({
  cells: contents.map(cell), rowHeight: minimumPt ?? null, rowHeightRule: minimumPt ? 'atLeast' : 'auto', isHeader,
});
const table = (...rows: ReturnType<typeof row>[]) => ({
  type: 'table', colWidths: rows[0]!.cells.map(() => 100), rows, borders: NO_BORDERS,
  cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0, jc: 'left',
});
type Block = ParagraphLayout | TableLayout;
const textOf = (block: Block): string[] => (block.kind === 'table'
  ? block.rows.flatMap((item) => item.cells.flatMap((entry) => entry.blocks.flatMap((child) => textOf(child.layout as Block))))
  : block.lines.map((line) => line.placements.map((item) => (item.kind === 'text' ? item.text : '')).join('')));
const NO_STORY = { default: null, first: null, even: null };
const layout = (body: readonly object[], compatibilityMode: number, footnotes: readonly object[] = []) => {
  const model = {
    body, section: SECTION, headers: NO_STORY, footers: NO_STORY, footnotes, endnotes: [], fontFamilyClasses: {},
    settings: { compatibilityMode },
  } as unknown as DocxDocumentModel;
  return layoutDocument(model, createLayoutServices(model, { measureContext: canvas(), localMetrics: FACES }),
    { currentDateMs: 0 });
};
const pagesOf = (body: readonly object[], mode: number) => layout(body, mode).pages
  .map((page) => page.layers.body.flatMap((node) => textOf(node as Block)));

describe('a row whose minimum height does not fit the rest of the page', () => {
  const lead = paras('p', 15);
  const lines = paras('l', 7);
  const six = (from: number, to: number) => Array.from({ length: to - from + 1 }, (_, index) => `l${index + from}`);

  it('takes the first header rows along in compatibility mode 15 only', () => {
    const body = [...lead, table(row([[para('h')]], undefined, true), row([lines], 60)), para('z')];
    const above = lead.map((_, index) => `p${index + 1}`);
    expect(pagesOf(body, 15)).toEqual([above, ['h', ...six(1, 7), 'z']]);
    for (const mode of [12, 14]) expect(pagesOf(body, mode)).toEqual([[...above, 'h'], ['h', ...six(1, 7), 'z']]);
  });

  it('holds the row around its table in mode 15 and is cut before it', () => {
    const body = [...lead, table(row([[para('a')], [table(row([lines], 60)), para('e')]])), para('z')];
    const above = lead.map((_, index) => `p${index + 1}`);
    expect(pagesOf(body, 15)).toEqual([above, ['a', ...six(1, 7), 'e', 'z']]);
    for (const mode of [12, 14]) {
      expect(pagesOf(body, mode)).toEqual([[...above, 'a', ...six(1, 5)], [...six(6, 7), 'e', 'z']]);
    }
  });

  // The row fits the page and its minimum does too, but not beside the note.
  it.each([[0], [1]])('is cut above the note it refers to on a page of its own (%d rows before it)', (before) => {
    const noteRef = run('', { noteRef: { kind: 'footnote', id: 'n1' }, vertAlign: 'super' });
    const body = [table(
      ...Array.from({ length: before }, (_, index) => row([[para(`q${index + 1}`)]])),
      row([[para('l1', [noteRef]), ...paras('m', 18)]], 180),
    )];
    const { pages } = layout(body, 15, [{ id: 'n1', text: '', content: paras('n', 4) }]);
    const lines = pages.flatMap((page) => page.layers.body.flatMap((node) => textOf(node as Block)));
    expect(lines).toHaveLength(before + 19);
    const owner = pages[before]!;
    expect(owner.layers.notes.length).toBeGreaterThan(0);
    const bottom = Math.max(...owner.layers.body.map((node) => node.flowBounds.yPt + node.flowBounds.heightPt));
    const noteTop = Math.min(...owner.layers.notes.map((node) => node.flowBounds.yPt));
    expect(bottom).toBeLessThanOrEqual(noteTop + 1e-6);
    expect(Math.max(...owner.layers.notes.map((node) => node.flowBounds.yPt + node.flowBounds.heightPt)))
      .toBeLessThanOrEqual(220 + 1e-6);
  });
});
