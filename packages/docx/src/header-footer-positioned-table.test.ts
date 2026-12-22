import { describe, expect, it } from 'vitest';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import type { PaintNode } from './layout/types.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, DocxTextRun, SectionProps, TblpPr } from './types';

// WORD_HEADER_FOOTER_POSITIONED_TABLE: a table with an effective w:tblpPr
// (ECMA-376 §17.4.57) directly in a header or footer.
//
// Stub metrics: glyph advance = charCount × fontPx, font box = 0.8/0.2 em.

function makeCtx(): CanvasRenderingContext2D {
  let font = '10px serif';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  const ctx = {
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
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1, textAlign: 'left' as CanvasTextAlign,
    direction: 'ltr' as CanvasDirection,
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

// Page 400×300, margins 40 ⇒ text band x 40..360, body y 40..260. The header
// starts at y 10 and the footer ends at y 290. Lines are 10pt.
const section: SectionProps = {
  pageWidth: 400, pageHeight: 300,
  marginTop: 40, marginRight: 40, marginBottom: 40, marginLeft: 40,
  headerDistance: 10, footerDistance: 10, titlePage: false, evenAndOddHeaders: false,
};

function textRun(text: string, fontSize = 10): BodyElement extends never ? never : DocParagraph['runs'][number] {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  };
  return { type: 'text', ...run } as DocParagraph['runs'][number];
}

function paragraph(text: string): BodyElement {
  const value: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: text ? [textRun(text)] : [],
    defaultFontSize: 10, defaultFontFamily: 'NotInMetrics',
  };
  return { type: 'paragraph', ...value } as BodyElement;
}

/** A 100pt wide table of 10pt rows. */
function table(rows: number, position: Partial<TblpPr> | null, properties: object = {}): BodyElement {
  const none = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
  return {
    type: 'table', colWidths: [100],
    rows: Array.from({ length: rows }, () => ({
      cells: [{
        content: [paragraph('t')], colSpan: 1, vMerge: null, borders: none,
        background: null, vAlign: 'top', widthPt: 100,
      }],
      rowHeight: null, rowHeightRule: 'auto', isHeader: false,
    })),
    borders: none, cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    jc: 'left', layout: 'fixed',
    tblpPr: position && {
      leftFromText: 0, rightFromText: 0, topFromText: 0, bottomFromText: 0,
      horzAnchor: 'page', horzSpecified: true, vertAnchor: 'page', tblpX: 40, tblpY: 0, ...position,
    },
    ...properties,
  } as unknown as BodyElement;
}

function pages(
  stories: Readonly<{ header?: BodyElement[]; footer?: BodyElement[]; body?: BodyElement[] }>,
  compatibilityMode: number,
) {
  const story = (body?: BodyElement[]) => body ? { body } : null;
  const model: DocxDocumentModel = {
    body: stories.body ?? [paragraph('body')],
    section,
    settings: { compatibilityMode },
    headers: { default: story(stories.header), first: null, even: null },
    footers: { default: story(stories.footer), first: null, even: null },
    footnotes: [], endnotes: [], fontFamilyClasses: {},
  };
  const services = createLayoutServices(model, { measureContext: makeCtx() });
  return layoutDocument(model, services, { currentDateMs: 0 }).pages.map((page) => page.layers);
}

/** [text, x, y] of every line. */
const lines = (nodes: readonly PaintNode[]) => nodes.flatMap((node) => node.kind !== 'paragraph' ? []
  : node.lines.flatMap((line) => {
      const text = line.placements.filter((placement) => placement.kind === 'text');
      return text.length === 0 ? [] : [[
        text.map((placement) => placement.text).join('').trim(),
        Math.round(text[0]!.bounds.xPt), Math.round(line.bounds.yPt),
      ] as const];
    }));
const boxes = (nodes: readonly PaintNode[]) => nodes.flatMap((node) => node.kind === 'table'
  ? [[Math.round(node.flowBounds.xPt), Math.round(node.flowBounds.yPt)]] : []);

describe('positioned tables directly in a header or footer (§17.4.57)', () => {
  it.each([15, 14])('stand on the page and add nothing to the story in mode %d', (mode) => {
    const [page] = pages({
      header: [paragraph('h1'), table(3, { tblpX: 200, tblpY: 120 }), paragraph('h2')],
      footer: [paragraph('f1'), table(3, { vertAnchor: 'margin', tblpX: 200, tblpY: 10 }), paragraph('f2')],
    }, mode);
    expect(boxes(page!.header)).toEqual([[200, 120]]);
    expect(lines(page!.header)).toEqual([['h1', 40, 10], ['h2', 40, 20]]);
    expect(boxes(page!.footer)).toEqual([[200, 50]]);
    expect(lines(page!.footer)).toEqual([['f1', 40, 270], ['f2', 40, 280]]);
    expect(lines(page!.body)).toEqual([['body', 40, 40]]);
  });

  it('keep the story text clear, the text before them included, only from mode 15 on', () => {
    const header = () => [paragraph('h1'), table(3, { tblpY: 10 }), paragraph('h2')];
    expect(lines(pages({ header: header() }, 15)[0]!.header)).toEqual([['h1', 140, 10], ['h2', 140, 20]]);
    expect(lines(pages({ header: header() }, 14)[0]!.header)).toEqual([['h1', 40, 10], ['h2', 40, 20]]);
  });

  it('count from the end of the content before them for vertAnchor="text"', () => {
    const [page] = pages({
      header: [paragraph('h1'), table(1, { vertAnchor: 'text', tblpX: 200, tblpY: 5 }), paragraph('h2')],
    }, 15);
    expect(boxes(page!.header)).toEqual([[200, 25]]);
    expect(lines(page!.header)).toEqual([['h1', 40, 10], ['h2', 40, 20]]);
  });

  it('move up to the bottom edge of the page, and earlier text goes beside them in mode 15', () => {
    // f1 at 270 and the empty line at 280: ten rows from 281 would end at 381.
    const footer = () => [paragraph('f1'), table(10, { vertAnchor: 'text', tblpY: 1 }), paragraph('')];
    const [wrapped] = pages({ footer: footer() }, 15);
    expect(boxes(wrapped!.footer)).toEqual([[40, 200]]);
    expect(lines(wrapped!.footer)).toEqual([['f1', 140, 270]]);
    const [covered] = pages({ footer: footer() }, 14);
    expect(boxes(covered!.footer)).toEqual([[40, 200]]);
    expect(lines(covered!.footer)).toEqual([['f1', 40, 270]]);
  });

  it.each([15, 14])('keep the body text of every page clear in mode %d', (mode) => {
    const body = Array.from({ length: 24 }, (_, index) => paragraph(`b${index}`));
    const result = pages({ header: [table(4, { tblpY: 20, bottomFromText: 5 }), paragraph('')], body }, mode);
    expect(result).toHaveLength(2);
    // The table ends at 60 and its distance at 65: the lines at 40, 50 and 60.
    expect(lines(result[0]!.body).slice(0, 4).map(([, x]) => x)).toEqual([140, 140, 140, 40]);
    expect(lines(result[1]!.body).map(([, x]) => x)).toEqual([140, 140]);
  });

  it.each([{ tblInd: 20 }, { tblInd: 20, bidiVisual: true }, { jc: 'center' }])(
    'ignore the indent and alignment of a flow table (%o)', (properties) => {
      const header = [table(4, { tblpX: 200, tblpY: 40 }, properties), paragraph('')];
      const [page] = pages({ header, body: [table(1, { tblpX: 200, tblpY: 200 }, properties)] }, 15);
      expect(boxes(page!.header)).toEqual([[200, 40]]);
      expect(boxes(page!.body)).toEqual([[200, 200]]);
    });

  it('push a body table down, and lie over it where no page has room', () => {
    const body = () => [paragraph('b'), table(3, null)];
    const [beside] = pages({ header: [table(8, { tblpY: 20 }), paragraph('')], body: body() }, 15);
    expect(boxes(beside!.body)).toEqual([[40, 100]]);
    const covered = pages({ header: [table(28, { tblpY: 10 }), paragraph('')], body: body() }, 15);
    expect(covered.map((page) => boxes(page.body))).toEqual([[], [[40, 40]]]);
    // 60pt stay free below the table: too little for a row of exactly 80pt.
    const tall = table(1, null);
    (tall as unknown as { rows: { rowHeight: number; rowHeightRule: string }[] }).rows[0]!.rowHeight = 80;
    (tall as unknown as { rows: { rowHeight: number; rowHeightRule: string }[] }).rows[0]!.rowHeightRule = 'exact';
    const narrow = pages({ header: [table(15, { tblpY: 50 }), paragraph('')], body: [paragraph('b'), tall] }, 15);
    expect(narrow.map((page) => boxes(page.body))).toEqual([[], [[40, 40]]]);
  });

  it('keep a body table that must not overlap off them', () => {
    const own = table(2, { tblpX: 60, tblpY: 60 }, { overlap: 'never' });
    const [page] = pages({ header: [table(4, { tblpY: 50 }), paragraph('')], body: [own, paragraph('b')] }, 15);
    expect(boxes(page!.body)).toEqual([[140, 60]]);
  });
});
