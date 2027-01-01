import { describe, expect, it, vi } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type { BodyElement, DocxDocumentModel, SectionProps } from './types';

// Work bound for the units of a justified CJK paragraph of many styled pieces.
// Under WORD_MODE15_JUSTIFIED_SHARES (both, distribute) a unit ends at the first
// seam where the line may end. The lowKashida refusal of
// WORD_JUSTIFIED_INTERWORD_COMPRESSION is recorded once, so its later pieces
// are not collected again on that line.
const collected = vi.hoisted(() => ({ followers: 0 }));
vi.mock('./line-breaker/line-gaps.js', async (importOriginal) => {
  const original = await importOriginal<typeof import('./line-breaker/line-gaps.js')>();
  return {
    ...original,
    candidateUnit: (...args: Parameters<typeof original.candidateUnit>) => {
      const unit = original.candidateUnit(...args);
      collected.followers += unit.length;
      return unit;
    },
  };
});

function canvas(): HTMLCanvasElement {
  let font = '12px Test';
  const width = (text: string) => [...text].length * Number(/([\d.]+)px/.exec(font)?.[1] ?? 12);
  const ctx = {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px', fontKerning: 'auto',
    measureText: (text: string) => ({
      width: width(text), fontBoundingBoxAscent: 10, fontBoundingBoxDescent: 3,
      actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
      actualBoundingBoxLeft: 0, actualBoundingBoxRight: width(text),
    }) as TextMetrics,
    save() {}, restore() {}, beginPath() {}, closePath() {}, moveTo() {}, lineTo() {},
    stroke() {}, fill() {}, fillRect() {}, strokeRect() {}, clip() {}, rect() {}, scale() {},
    translate() {}, setTransform() {}, setLineDash() {}, drawImage() {}, clearRect() {}, arc() {},
    quadraticCurveTo() {}, bezierCurveTo() {}, createLinearGradient() { return { addColorStop() {} }; },
    fillText() {}, strokeText() {}, fillStyle: '#000', strokeStyle: '#000', lineWidth: 1,
    textAlign: 'left', direction: 'ltr', globalAlpha: 1, lineCap: 'butt', lineJoin: 'miter',
  };
  return { width: 0, height: 0, style: {}, getContext: () => ctx } as unknown as HTMLCanvasElement;
}

async function followersFor(runCount: number, alignment: string): Promise<number> {
  const runs = Array.from({ length: runCount }, (_, index) => ({
    type: 'text', text: '丙', bold: index % 2 === 1, italic: false, underline: false,
    strikethrough: false, fontSize: 12, color: null, fontFamily: 'Test', isLink: false,
    background: null, vertAlign: null, hyperlink: null,
  }));
  const element = {
    type: 'paragraph', alignment,
    indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: [{ ...runs[0], text: 'Lead ' }, ...runs],
    defaultFontSize: 12, defaultFontFamily: 'Test', widowControl: false,
  } as unknown as BodyElement;
  const widthPt = 400;
  const doc = {
    section: {
      pageWidth: widthPt, pageHeight: 4000, marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    } as SectionProps,
    settings: { compatibilityMode: 15 },
    body: [element],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
  } as unknown as DocxDocumentModel;
  collected.followers = 0;
  await renderDocumentToCanvas(doc, canvas(), 0, { dpr: 1, width: widthPt });
  return collected.followers;
}

describe('justified CJK compression unit work', () => {
  it('collects each styled CJK piece a few times at most', async () => {
    // A refused unit reaches over four lines (overlong-window.ts WINDOW_LINES)
    // and is collected once on each line, so a piece is collected four times.
    // Collected again for every piece, it would be over a hundred times.
    const count = 512;
    for (const alignment of ['both', 'distribute', 'lowKashida']) {
      expect.soft(await followersFor(count, alignment), alignment).toBeLessThanOrEqual(4 * count);
    }
  });
});
