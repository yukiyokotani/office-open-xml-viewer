import { describe, it, expect } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type { DocParagraph, DocxDocumentModel, DocxTextRun, SectionProps } from './types';

// ECMA-376 §17.3.3.1 (br): a page or column break that stays inside a story
// (header, footer, note) cannot start a page or column there. Word still ends
// the line at each such break (docx-086 Word PDFs, issue #2274), so the break
// behaves as a text-wrapping break; see storyBreakLineAdvance in
// layout/text-compatibility.ts.

const FONT_PX = 20;

function makeRecordingCanvas(): {
  canvas: HTMLCanvasElement;
  fillTextCalls: { text: string; x: number; y: number; letterSpacing: number }[];
} {
  let font = `${FONT_PX}px serif`;
  let letterSpacing = '0px';
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? String(FONT_PX));
  const fillTextCalls: { text: string; x: number; y: number; letterSpacing: number }[] = [];
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    get letterSpacing() { return letterSpacing; },
    set letterSpacing(v: string) { letterSpacing = v; },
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
    save() {}, restore() {}, beginPath() {}, closePath() {},
    moveTo() {}, lineTo() {}, stroke() {}, fill() {}, fillRect() {},
    strokeRect() {}, clip() {}, rect() {}, scale() {}, translate() {},
    setLineDash() {}, drawImage() {}, clearRect() {}, arc() {}, quadraticCurveTo() {},
    bezierCurveTo() {}, createLinearGradient() { return { addColorStop() {} }; },
    fillText(text: string, x: number, y: number) {
      fillTextCalls.push({ text, x, y, letterSpacing: parseFloat(letterSpacing) });
    },
    strokeText() {},
    fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
    globalAlpha: 1, lineCap: 'butt' as CanvasLineCap, lineJoin: 'miter' as CanvasLineJoin,
  };
  const canvas = {
    width: 0, height: 0, style: {} as Record<string, string>, getContext: () => ctx,
  };
  return { canvas: canvas as unknown as HTMLCanvasElement, fillTextCalls };
}

function textRun(text: string): DocxTextRun {
  return {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: FONT_PX, color: null, fontFamily: 'NotInMetrics', isLink: false, background: null,
    vertAlign: null, hyperlink: null,
  };
}

type DocRun = DocParagraph['runs'][number];

function storyParagraph(runs: DocRun[]): DocParagraph {
  return {
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs, defaultFontSize: FONT_PX, defaultFontFamily: 'NotInMetrics', widowControl: false,
  } as unknown as DocParagraph;
}

async function headerBaselines(runs: DocRun[]): Promise<Map<string, number>> {
  const { canvas, fillTextCalls } = makeRecordingCanvas();
  const section = {
    pageWidth: 400, pageHeight: 600,
    marginTop: 300, marginRight: 0, marginBottom: 0, marginLeft: 0,
    headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
  } as SectionProps;
  const header = { body: [{ type: 'paragraph', ...storyParagraph(runs) }] };
  const model = {
    section, body: [{ type: 'paragraph', ...storyParagraph([]) }],
    headers: { default: header, first: null, even: null },
    footers: { default: null, first: null, even: null },
  } as unknown as DocxDocumentModel;
  await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 400 });
  return new Map(fillTextCalls.map((call) => [call.text, call.y]));
}

describe('page and column breaks inside a story', () => {
  it('end the line like a text-wrapping break, one line per break', async () => {
    const text = (value: string) => ({ type: 'text', ...textRun(value) }) as DocRun;
    const lineBreak = await headerBaselines([
      text('A'), { type: 'break', breakType: 'line' } as DocRun,
      { type: 'break', breakType: 'line' } as DocRun, text('B'),
    ]);
    const storyBreaks = await headerBaselines([
      text('A'), { type: 'break', breakType: 'page' } as DocRun,
      { type: 'break', breakType: 'column' } as DocRun, text('B'),
    ]);
    const pitch = lineBreak.get('B')! - lineBreak.get('A')!;
    expect(pitch).toBeGreaterThan(FONT_PX * 1.5);
    expect(storyBreaks.get('B')! - storyBreaks.get('A')!).toBeCloseTo(pitch, 3);
  });
});
