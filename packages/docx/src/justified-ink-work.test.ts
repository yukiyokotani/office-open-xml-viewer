import { describe, expect, it, vi } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type { BodyElement, DocxDocumentModel, SectionProps } from './types';

// Work bound for the ink lookahead of joined units (overlong-window.ts
// WINDOW_LINES): only a unit a follower joins needs its members' ink, so the
// words of an ordinary justified paragraph, each a unit of its own, are not
// measured a second time without their space. A unit ends at the first seam
// where East Asian text may end the line, and no ink past it is read.
const measured = vi.hoisted(() => ({ prefixes: 0, members: 0 }));
vi.mock('./line-breaker/overlong-window.js', async (importOriginal) => {
  const original = await importOriginal<typeof import('./line-breaker/overlong-window.js')>();
  return {
    ...original,
    inkAdvance: (text: string, advance: number, prefixAdvance: (end: number) => number) => {
      measured.members += 1;
      return original.inkAdvance(text, advance, (end) => {
        measured.prefixes += 1;
        return prefixAdvance(end);
      });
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

async function inkReads(
  texts: readonly string[], alignment: string, format: (index: number) => object = (index) => ({ bold: index % 2 === 1 }),
): Promise<{ readonly prefixes: number; readonly members: number }> {
  const runs = texts.map((text, index) => ({
    type: 'text', text, bold: false, italic: false, underline: false,
    strikethrough: false, fontSize: 12, color: null, fontFamily: 'Test', isLink: false,
    background: null, vertAlign: null, hyperlink: null, ...format(index),
  }));
  const element = {
    type: 'paragraph', alignment,
    indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs, defaultFontSize: 12, defaultFontFamily: 'Test', widowControl: false,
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
  measured.prefixes = 0;
  measured.members = 0;
  await renderDocumentToCanvas(doc, canvas(), 0, { dpr: 1, width: widthPt });
  return { ...measured };
}

describe('ink lookahead work of justified Latin text', () => {
  const words = (count: number) => Array.from({ length: count }, (_, index) => `word${index} `).join('');

  it('measures no word a second time for its ink, whatever the paragraph length', async () => {
    for (const alignment of ['both', 'distribute']) {
      for (const count of [40, 400]) {
        expect.soft((await inkReads([words(count)], alignment)).prefixes, `${alignment} ${count}`).toBe(0);
      }
    }
  });

  it('still reads the ink of a unit joined from several pieces', async () => {
    // U+00A0 glues the pieces; each piece also holds a space.
    const pieces = Array.from({ length: 24 }, () => '\u00a0ab \u00a0');
    expect((await inkReads(['Lead ', ...pieces, ' end'], 'both')).prefixes).toBeGreaterThan(0);
  });
});

describe('ink lookahead work of justified East Asian text', () => {
  // Runs of one to three characters whose w:spacing differs, as converters
  // from fixed layouts write them: each run is a piece of its own.
  const spacing = (index: number) => ({ charSpacing: (index % 7 - 3) / 10 });
  const pieces = (count: number, every: number) => Array.from({ length: count }, (_, index) =>
    index % every === every - 1 ? '\u3001' : '\u4e19\u4e01\u4e59'.slice(0, index % 3 + 1));

  it('reads no ink where every seam may end the line', async () => {
    for (const count of [128, 512]) {
      expect.soft((await inkReads(pieces(count, Infinity), 'both', spacing)).members, `${count}`).toBe(0);
    }
  });

  it('reads only pieces joined to a mark that may not start a line', async () => {
    // One read for each of the marks, and again where the line ends before
    // the pair. Four lines of ink for every piece are 40 reads and more.
    for (const count of [128, 512]) {
      const { members } = await inkReads(pieces(count, 4), 'both', spacing);
      expect.soft(members, `${count}`).toBeGreaterThan(0);
      expect.soft(members, `${count}`).toBeLessThan(count / 2);
    }
  });
});
