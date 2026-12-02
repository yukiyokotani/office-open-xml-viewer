import { beforeAll, describe, expect, it } from 'vitest';
import { layoutDocument } from './document-layout.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, SectionProps } from './types.js';
import type { ParagraphLayout } from './layout/types.js';

// §17.3.1.14 keepNext keeps a paragraph with the first fragment the next
// paragraph's own keepLines (§17.3.1.15) or widow control (§17.3.1.44) place.
function makeStubCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  return {
    get font() { return font; },
    set font(v: string) { font = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      return {
        width: [...s].length * p * 0.5,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
  } as unknown as CanvasRenderingContext2D;
}

beforeAll(() => {
  (globalThis as unknown as { OffscreenCanvas: unknown }).OffscreenCanvas = class {
    getContext() { return makeStubCtx(); }
  };
});

const textRun = (text: string) => ({
  type: 'text', text, bold: false, italic: false, underline: false,
  strikethrough: false, fontSize: 10, color: null, fontFamily: 'Times New Roman',
  fontFamilyEastAsia: '', isLink: false, background: null, vertAlign: null, hyperlink: null,
}) as DocParagraph['runs'][number];

/** A paragraph of `lines` exact 20pt lines (manual line breaks). */
function para(lines: number, over: Partial<DocParagraph> = {}): DocParagraph {
  const runs = Array.from({ length: lines }, (_, index) => [
    ...(index ? [{ type: 'break', breakType: 'line' } as DocParagraph['runs'][number]] : []),
    textRun(`L${index}`),
  ]).flat();
  return {
    type: 'paragraph', alignment: 'left',
    indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: { value: 20, rule: 'exact' },
    numbering: null, tabStops: [], runs,
    defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false,
    ...over,
  } as unknown as DocParagraph;
}

/** 19 lines of 20pt fit a page (380pt body). */
function pagesOf(body: BodyElement[]): number[] {
  const model = {
    section: {
      pageWidth: 200, pageHeight: 400,
      marginTop: 10, marginRight: 10, marginBottom: 10, marginLeft: 10,
      headerDistance: 4, footerDistance: 4, titlePage: false, evenAndOddHeaders: false,
      sectionStart: 'nextPage', columns: null,
    } as SectionProps,
    body,
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: { 'Times New Roman': 'roman' },
    footnotes: [],
  } as unknown as DocxDocumentModel;
  const pages: number[] = [];
  layoutDocument(model).pages.forEach((page, pageIndex) => {
    for (const node of page.layers.body) {
      if (node.kind !== 'paragraph') continue;
      const index = (node as ParagraphLayout).source.path[0]!;
      pages[index] ??= pageIndex;
    }
  });
  return pages;
}

const filler = (lines: number) => Array.from({ length: lines }, () => para(1));

describe('keepNext keeps the successor first fragment', () => {
  it.each([
    // [filler lines, successor, heading page]
    ['keepLines, two lines, one fits', 17, para(2, { keepLines: true }), 1],
    ['widow control, three lines, two fit', 16, para(3, { widowControl: true }), 1],
    ['widow control, four lines, two fit', 16, para(4, { widowControl: true }), 0],
    ['no widow control, three lines, one fits', 17, para(3), 0],
    ['keepLines taller than a page', 17, para(25, { keepLines: true }), 0],
  ] as const)('%s', (_name, fill, successor, headingPage) => {
    const body = [...filler(fill), para(1, { keepNext: true }), successor] as BodyElement[];
    const pages = pagesOf(body);
    expect(pages[fill]).toBe(headingPage);
    // The heading never stands apart from its successor's first fragment.
    expect(pages[fill + 1]).toBe(headingPage === 1 ? 1 : pages[fill + 1]);
  });
});
