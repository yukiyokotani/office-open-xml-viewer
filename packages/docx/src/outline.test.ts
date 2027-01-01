import { describe, it, expect } from 'vitest';
import type {
  BodyElement, DocParagraph, DocxTextRun, DocxDocumentModel, SectionProps,
} from './types';
import { createLayoutServices } from './layout-runtime.js';
import { layoutDocument } from './document-layout.js';
import { layoutSourceStoreOf } from './layout/runtime-state.js';
import { attachDocumentLayoutRuntime } from './layout/runtime-state.js';
import { documentOutline } from './outline.js';
import { DocxDocument } from './document.js';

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
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {}, fillText() {}, strokeText() {}, beginPath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fillRect() {}, drawImage() {},
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    letterSpacing: '0px',
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
  };
  return ctx as unknown as CanvasRenderingContext2D;
}

(globalThis as unknown as { OffscreenCanvas: unknown }).OffscreenCanvas = class {
  getContext() { return makeCtx(); }
};

type DocRun = DocParagraph['runs'][number];
function textRun(text: string, extra: Partial<DocxTextRun> & { revision?: DocRun['revision'] } = {}): DocRun {
  const run: DocxTextRun = {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 20, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  } as unknown as DocxTextRun;
  return { type: 'text', ...run, ...extra } as DocRun;
}
function para(runs: DocRun[], extra: Partial<DocParagraph> = {}): BodyElement {
  const p: DocParagraph = {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs,
    defaultFontSize: 20, defaultFontFamily: 'NotInMetrics', widowControl: false,
    ...extra,
  } as unknown as DocParagraph;
  return { type: 'paragraph', ...p } as BodyElement;
}
function table(content: BodyElement[]): BodyElement {
  const borders = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
  return {
    type: 'table', colWidths: [200], borders,
    cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 2, cellMarginRight: 2,
    jc: 'left', layout: 'fixed',
    rows: [{
      rowHeight: null, rowHeightRule: 'auto', isHeader: false,
      cells: [{ content, colSpan: 1, vMerge: null, borders, background: null, vAlign: 'top', widthPt: 200 }],
    }],
  } as unknown as BodyElement;
}

const section: SectionProps = {
  pageWidth: 600, pageHeight: 400,
  marginTop: 20, marginRight: 20, marginBottom: 20, marginLeft: 20,
  headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
} as SectionProps;

function layOut(body: BodyElement[]) {
  const model = {
    section,
    body,
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: {},
  } as unknown as DocxDocumentModel;
  const services = createLayoutServices(model, { measureContext: makeCtx() });
  const layout = layoutDocument(model, services, { currentDateMs: 0 });
  const source = layoutSourceStoreOf(services);
  if (!source) throw new Error('no source store');
  return { layout, source };
}

describe('documentOutline (#2355)', () => {
  it('lists body headings with level, text, paragraph id, source and first page', () => {
    const { layout, source } = layOut([
      para([textRun('Intro')], { outlineLevel: 0, paragraphId: '1A2B3C4D' }),
      para([textRun('Body text, not a heading')]),
      para([], { outlineLevel: 1 }),
      para([textRun('  Methods '), textRun('removed', { revision: { kind: 'deletion' } }), textRun(' and\tdata')], {
        outlineLevel: 1, pageBreakBefore: true,
      }),
      table([para([textRun('In a cell')], { outlineLevel: 2 })]),
      para([{ type: 'field', fieldType: 'other', instruction: 'SEQ', fallbackText: '7', bold: false, italic: false,
        underline: false, strikethrough: false, fontSize: 20, color: null, fontFamily: null, background: null,
        vertAlign: null } as DocRun, textRun(' Results')], { outlineLevel: 8 }),
    ]);
    const outline = documentOutline(source, layout);
    expect(outline).toEqual([
      { level: 1, text: 'Intro', paragraphId: '1A2B3C4D', source: { story: 'body', storyInstance: 'body', path: [0] }, pageIndex: 0 },
      { level: 2, text: 'Methods and data', source: { story: 'body', storyInstance: 'body', path: [3] }, pageIndex: 1 },
      { level: 3, text: 'In a cell', source: { story: 'body', storyInstance: 'body', path: [4, 0, 0, 0] }, pageIndex: 1 },
      { level: 9, text: '7 Results', source: { story: 'body', storyInstance: 'body', path: [5] }, pageIndex: 1 },
    ]);
    expect(Object.isFrozen(outline)).toBe(true);
    expect(Object.isFrozen(outline[0])).toBe(true);
    // Cached per layout publication.
    expect(documentOutline(source, layout)).toBe(outline);
  });

  it('joins the pieces of a heading the parser split at hard breaks', () => {
    const { layout, source } = layOut([
      para([textRun('Part I')], { outlineLevel: 0, endsAtHardBreak: true }),
      { type: 'pageBreak', sameParagraphAsPrevious: true } as BodyElement,
      para([textRun('Introduction')], { outlineLevel: 0, endsAtHardBreak: true, continuesParagraph: true }),
      { type: 'columnBreak' } as BodyElement,
      para([textRun('Overview')], { outlineLevel: 0, continuesParagraph: true }),
      // A heading that only reuses the id (pasted content) stays its own,
      // as does one after a trailing break of the previous paragraph.
      para([textRun('Copy')], { outlineLevel: 0, endsAtHardBreak: true }),
      { type: 'pageBreak', sameParagraphAsPrevious: true } as BodyElement,
      para([textRun('Next')], { outlineLevel: 0 }),
    ]);
    expect(documentOutline(source, layout).map(({ text, pageIndex }) => ({ text, pageIndex }))).toEqual([
      { text: 'Part I Introduction Overview', pageIndex: 0 },
      // The column break of a one-column section starts page 2.
      { text: 'Copy', pageIndex: 2 },
      { text: 'Next', pageIndex: 3 },
    ]);
  });

  it('keeps every heading of a line with style separators and leaves out its text', () => {
    const { layout, source } = layOut([
      para([textRun('One.'), textRun(' Two.'), textRun(' The text.')], {
        outlineLevel: 0,
        paragraphId: 'A',
        __headingParts: [{ end: 1, level: 0, paragraphId: 'A' }, { end: 2, level: 1, paragraphId: 'B' }, { end: 3 }],
      } as Partial<DocParagraph>),
      para([textRun('Three.')], { outlineLevel: 0 }),
    ]);
    expect(documentOutline(source, layout).map(({ text, level, paragraphId, pageIndex }) => [text, level, paragraphId, pageIndex]))
      .toEqual([['One.', 1, 'A', 0], ['Two.', 2, 'B', 0], ['Three.', 1, undefined, 0]]);
  });

  it('keeps a heading before a style separator whole where a page break splits its line', () => {
    const parts = (...ends: number[]) => ({
      __headingParts: [{ end: ends[0], level: 0, paragraphId: 'A' }, { end: ends[1], level: 1, paragraphId: 'B' }, { end: ends[2] }],
    }) as Partial<DocParagraph>;
    const { layout, source } = layOut([
      para([textRun('Part')], { outlineLevel: 0, paragraphId: 'A', endsAtHardBreak: true, ...parts(1, 1, 1) }),
      { type: 'pageBreak', sameParagraphAsPrevious: true } as BodyElement,
      para([textRun('One.'), textRun(' Two.'), textRun(' The text.')], {
        outlineLevel: 0, paragraphId: 'A', continuesParagraph: true, ...parts(1, 2, 3),
      }),
    ]);
    expect(documentOutline(source, layout).map(({ text, level, paragraphId, pageIndex }) => [text, level, paragraphId, pageIndex]))
      .toEqual([['Part One.', 1, 'A', 0], ['Two.', 2, 'B', 1]]);
  });

  it('leaves out a list label that is a run of the heading, as in OpenDocument text', () => {
    const label = (text: string) => textRun(text, { __listLabel: 'start' } as object);
    const { layout, source } = layOut([
      para([label('1.'), label('\t'), textRun('Results')], { outlineLevel: 0 }),
      para([label('2.'), label('\t')], { outlineLevel: 0 }),
      para([textRun('3. Typed')], { outlineLevel: 0 }),
    ]);
    expect(documentOutline(source, layout).map((entry) => entry.text)).toEqual(['Results', '3. Typed']);
  });

  it('returns an empty outline for a document without headings', () => {
    const { layout, source } = layOut([para([textRun('plain')])]);
    expect(documentOutline(source, layout)).toEqual([]);
  });

  it('reports the same entries as main mode through the worker request', async () => {
    const { layout, source } = layOut([para([textRun('Intro')], { outlineLevel: 0 })]);
    const expected = documentOutline(source, layout);
    const requests: unknown[] = [];
    const posted = structuredClone(expected);
    const instance = Object.create(DocxDocument.prototype) as Record<string, unknown>;
    attachDocumentLayoutRuntime(instance, 1234);
    instance._mode = 'worker';
    instance._meta = { pageCount: 1 };
    instance._bridge = {
      request: async (build: (id: number) => unknown) => {
        const request = build(7);
        requests.push(request);
        return { type: 'outlineCollected', id: 7, outline: posted };
      },
    };
    const doc = instance as unknown as DocxDocument;
    const received = await doc.getOutline();
    expect(received).toEqual(expected);
    for (const outline of [expected, received]) {
      expect([outline, outline[0], outline[0]!.source, outline[0]!.source.path].map(Object.isFrozen))
        .toEqual([true, true, true, true]);
    }
    expect(requests).toEqual([{ type: 'outline', id: 7, currentDateMs: 1234, showTrackedChanges: false }]);
  });
});
