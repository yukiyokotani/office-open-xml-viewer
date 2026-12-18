import { describe, it, expect } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type {
  BodyElement,
  DocParagraph,
  DocTable,
  DocTableCell,
  DocTableRow,
  DocxDocumentModel,
  ParaBorderEdge,
  ParagraphBorders,
  SectionProps,
} from './types';

// WORD_PARAGRAPH_NONE_BORDER_SPACE (#2545): Word keeps the w:space of a
// paragraph border edge of w:val="none" and reserves it like a zero-width
// border, without painting anything. `nil`, and `none` without w:space, take
// no space (the parser stores both as a `none` edge with space 0).

function recordingCanvas(): {
  canvas: HTMLCanvasElement;
  textCalls: { text: string; y: number }[];
  strokes: number;
} {
  let font = '10px serif';
  const textCalls: { text: string; y: number }[] = [];
  const record = { strokes: 0 };
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    fillStyle: '#000', strokeStyle: '#000', letterSpacing: '0px',
    measureText: (s: string) => {
      const p = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      return {
        width: [...s].length * p,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {}, beginPath() {}, closePath() {}, moveTo() {}, lineTo() {},
    stroke() { record.strokes += 1; },
    fill() {}, fillRect() {}, strokeRect() {}, clip() {}, rect() {}, scale() {}, translate() {},
    setLineDash() {}, clearRect() {}, arc() {}, quadraticCurveTo() {}, bezierCurveTo() {},
    createLinearGradient() { return { addColorStop() {} }; },
    drawImage() {},
    fillText(text: string, _x: number, y: number) { textCalls.push({ text, y }); },
    strokeText() {},
    lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
    globalAlpha: 1, lineCap: 'butt' as CanvasLineCap, lineJoin: 'miter' as CanvasLineJoin,
  };
  const canvas = { width: 0, height: 0, style: {} as Record<string, string>, getContext: () => ctx };
  (ctx as unknown as { canvas: unknown }).canvas = canvas;
  return {
    canvas: canvas as unknown as HTMLCanvasElement,
    textCalls,
    get strokes() { return record.strokes; },
  };
}

/** A `none` edge as the parser emits it: width 0, no colour. */
const none = (space: number): ParaBorderEdge =>
  ({ style: 'none', color: null, width: 0, space }) as ParaBorderEdge;

function topBottom(edge: ParaBorderEdge | null): ParagraphBorders | null {
  return edge ? { top: edge, bottom: edge, left: null, right: null, between: null } : null;
}

function para(text: string, borders: ParagraphBorders | null): DocParagraph {
  return {
    type: 'paragraph', alignment: 'left',
    indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null,
    numbering: null, tabStops: [],
    borders,
    runs: [{
      type: 'text', text, bold: false, italic: false, underline: false,
      strikethrough: false, fontSize: 10, color: null, fontFamily: 'Times New Roman',
      fontFamilyEastAsia: '', isLink: false, background: null, vertAlign: null,
      hyperlink: null,
    } as DocParagraph['runs'][number]],
    defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false,
  } as unknown as DocParagraph;
}

const PAGE_WIDTH = 400;
function docOf(body: BodyElement[]): DocxDocumentModel {
  return {
    section: {
      pageWidth: PAGE_WIDTH, pageHeight: 4000,
      marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    } as SectionProps,
    body,
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: { 'Times New Roman': 'roman' },
  } as unknown as DocxDocumentModel;
}

async function render(body: BodyElement[]): Promise<{ y: Record<string, number>; strokes: number }> {
  const recording = recordingCanvas();
  await renderDocumentToCanvas(docOf(body), recording.canvas, 0, { dpr: 1, width: PAGE_WIDTH });
  return {
    y: Object.fromEntries(recording.textCalls.map((call) => [call.text, call.y])),
    strokes: recording.strokes,
  };
}

/** Baseline shift of each of A, B and C against the same text unbordered. */
async function shifts(a: ParagraphBorders | null, b: ParagraphBorders | null): Promise<number[]> {
  const plain = await render([para('A', null), para('B', null), para('C', null)] as BodyElement[]);
  const bordered = await render([para('A', a), para('B', b), para('C', null)] as BodyElement[]);
  expect(bordered.strokes).toBe(0);
  return ['A', 'B', 'C'].map((text) => bordered.y[text]! - plain.y[text]!);
}

describe('a none paragraph border edge keeps its w:space (WORD_PARAGRAPH_NONE_BORDER_SPACE)', () => {
  it('reserves the space above and below, including at the top of the page, and paints nothing', async () => {
    const [a, b, c] = await shifts(topBottom(none(10)), null);
    expect(a).toBeCloseTo(10, 3);
    expect(b).toBeCloseTo(20, 3);
    expect(c).toBeCloseTo(20, 3);
  });

  it('reserves only the side that carries the space', async () => {
    const topOnly = await shifts({ top: none(10), bottom: null, left: null, right: null, between: null }, null);
    expect(topOnly.map((v) => Math.round(v * 1000) / 1000)).toEqual([10, 10, 10]);
    const bottomOnly = await shifts({ top: null, bottom: none(10), left: null, right: null, between: null }, null);
    expect(bottomOnly.map((v) => Math.round(v * 1000) / 1000)).toEqual([0, 10, 10]);
  });

  it('groups identical none edges as one border box', async () => {
    const [a, b, c] = await shifts(topBottom(none(10)), topBottom(none(10)));
    expect(a).toBeCloseTo(10, 3);
    expect(b).toBeCloseTo(10, 3);
    expect(c).toBeCloseTo(20, 3);
  });

  it('keeps none edges of different space in separate groups', async () => {
    const [a, b, c] = await shifts(topBottom(none(10)), topBottom(none(20)));
    expect(a).toBeCloseTo(10, 3);
    expect(b).toBeCloseTo(40, 3);
    expect(c).toBeCloseTo(60, 3);
  });

  it('takes no space for a cleared edge (nil, none without w:space, an inherited border cleared)', async () => {
    expect(await shifts(topBottom(none(0)), topBottom(none(0)))).toEqual([0, 0, 0]);
  });

  it('gives left and right none edges no vertical space', async () => {
    const sides = { top: null, bottom: null, left: none(10), right: none(10), between: null } as ParagraphBorders;
    expect(await shifts(sides, sides)).toEqual([0, 0, 0]);
  });

  it('reserves the same space in a table cell', async () => {
    const cellFollower = async (borders: ParagraphBorders | null): Promise<number> => {
      const cell = {
        content: [para('Leader', null), para('Bordered', borders), para('Follower', null)],
        colSpan: 1, vMerge: null,
        borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
        vAlign: 'top', widthPt: 300,
      } as unknown as DocTableCell;
      const table = {
        colWidths: [300],
        rows: [{ cells: [cell], rowHeight: null, rowHeightRule: 'auto', isHeader: false } as DocTableRow],
        borders: { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null },
        cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
        jc: 'left',
      } as unknown as DocTable;
      const rendered = await render([{ type: 'table', ...table } as BodyElement]);
      return rendered.y.Follower! - rendered.y.Leader!;
    };
    expect(await cellFollower(topBottom(none(10))) - await cellFollower(null)).toBeCloseTo(20, 3);
  });
});
