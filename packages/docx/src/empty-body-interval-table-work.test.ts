import { describe, expect, it, vi } from 'vitest';
import type { BodyElement, DocParagraph, DocxDocumentModel, DocxTextRun, SectionProps } from './types';

// #2443 (LIBRARY_OVER_PAGE_TABLE_CELL_UNIT_CLIP): a table in an empty body
// interval is laid out one row per page. Each fragment must cost work for its
// own row, not for the whole table: the work of laying out N rows grows
// linearly with N. Counted, not timed: the rows the leading-header walk and
// the footnote reference scan visit.
const work = vi.hoisted(() => ({ headerRows: 0, footnoteRows: 0 }));

vi.mock(import('./layout/table.js'), async (importOriginal) => {
  const original = await importOriginal();
  return {
    ...original,
    leadingHeaderCount: (input: Parameters<typeof original.leadingHeaderCount>[0]) => {
      const count = original.leadingHeaderCount(input);
      work.headerRows += count + 1;
      return count;
    },
  };
});

vi.mock(import('./layout/note-reference-ownership.js'), async (importOriginal) => {
  const original = await importOriginal();
  return {
    ...original,
    footnoteIdsInRetainedSlice: (...args: Parameters<typeof original.footnoteIdsInRetainedSlice>) => {
      const [node] = args;
      if (node.kind === 'table') work.footnoteRows += node.rows.length;
      return original.footnoteIdsInRetainedSlice(...args);
    },
  };
});

const { createLayoutServices } = await import('./layout-runtime.js');
const { layoutDocument } = await import('./document-layout.js');

function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  return {
    get font() { return font; },
    set font(v: string) { font = v; },
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s].length * p,
        fontBoundingBoxAscent: p * 0.8,
        fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8,
        actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {}, fillText() {}, strokeText() {}, beginPath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fillRect() {}, drawImage() {},
  } as unknown as CanvasRenderingContext2D;
}

function paragraph(text: string): BodyElement {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 10, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  };
  const value: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [{ type: 'text', ...run } as DocParagraph['runs'][number]],
    defaultFontSize: 10, defaultFontFamily: 'NotInMetrics',
  };
  return { type: 'paragraph', ...value } as BodyElement;
}

const noBorders = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };

// Page 200×140, margins 20, distances 10, 10pt lines; an 8-line header and
// an 8-line footer leave an empty body interval.
function layOut(rowCount: number, options: { allHeaders?: boolean; columns?: number }) {
  const lines = (prefix: string) => Array.from({ length: 8 }, (_, index) => paragraph(`${prefix}${index + 1}`));
  const section: SectionProps = {
    pageWidth: 200, pageHeight: 140,
    marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
    headerDistance: 10, footerDistance: 10, titlePage: false, evenAndOddHeaders: false,
    ...(options.columns ? { columns: { count: options.columns, spacePt: 10, equalWidth: true, sep: false, cols: [] } } : {}),
  } as SectionProps;
  const table = {
    type: 'table', colWidths: [60],
    rows: Array.from({ length: rowCount }, (_, index) => ({
      cells: [{
        content: [paragraph(`r${index}`)], colSpan: 1, vMerge: null, borders: noBorders,
        background: null, vAlign: 'top', widthPt: 60,
      }],
      rowHeight: null, rowHeightRule: 'auto', isHeader: options.allHeaders === true,
    })),
    borders: noBorders, cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    jc: 'left', layout: 'fixed',
  } as unknown as BodyElement;
  const model: DocxDocumentModel = {
    body: [table, paragraph('p')],
    section,
    headers: { default: { body: lines('h') }, first: null, even: null },
    footers: { default: { body: lines('f') }, first: null, even: null },
    footnotes: [],
    endnotes: [],
    fontFamilyClasses: {},
  };
  work.headerRows = 0;
  work.footnoteRows = 0;
  const pages = layoutDocument(model, createLayoutServices(model, { measureContext: makeCtx() }), { currentDateMs: 0 }).pages;
  return { pages: pages.length, headerRows: work.headerRows, footnoteRows: work.footnoteRows };
}

describe('table work in an empty body interval', () => {
  it('does not walk the header rows for each row of a table whose rows are all headers', () => {
    const small = layOut(100, { allHeaders: true });
    const large = layOut(200, { allHeaders: true });
    expect([small.pages, large.pages]).toEqual([101, 201]);
    // Linear: twice the rows cost no more than about twice the reads.
    expect(large.headerRows).toBeLessThanOrEqual(2 * small.headerRows + 2 * 200);
    expect(large.headerRows).toBeLessThan(200 * 200 / 4);
  }, 60_000);

  it('does not offer the next column, or scan the whole table, after each row of a two-column page', () => {
    const small = layOut(100, { columns: 2 });
    const large = layOut(200, { columns: 2 });
    expect([small.pages, large.pages]).toEqual([101, 201]);
    expect(large.footnoteRows).toBeLessThanOrEqual(2 * small.footnoteRows + 2 * 200);
    expect(large.footnoteRows).toBeLessThan(200 * 200 / 4);
  }, 60_000);
});
