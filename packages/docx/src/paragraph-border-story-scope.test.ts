import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, ParagraphBorders, SectionProps } from './types.js';

// WORD_PARAGRAPH_BORDER_FLOW_RESERVATION: the changed-box split of a
// four-sided border group was measured in the main body (docx-025). Headers,
// footers, notes and text boxes keep the ECMA-376 §17.3.1.24 group.

const BORDER_COLOR = '123456';

function recordingCanvas(): { canvas: HTMLCanvasElement; horizontalRules: number[] } {
  let font = '10px serif';
  let strokeStyle = '#000';
  let path: { x: number; y: number }[] = [];
  const horizontalRules: number[] = [];
  const fontPx = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
  const ctx = {
    get font() { return font; },
    set font(value: string) { font = value; },
    get strokeStyle() { return strokeStyle; },
    set strokeStyle(value: string) { strokeStyle = value; },
    lineWidth: 1,
    letterSpacing: '0px',
    measureText(text: string) {
      const px = fontPx();
      return {
        width: [...text].length * px,
        fontBoundingBoxAscent: px * 0.8, fontBoundingBoxDescent: px * 0.2,
        actualBoundingBoxAscent: px * 0.8, actualBoundingBoxDescent: px * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {},
    beginPath() { path = []; }, closePath() {},
    moveTo(x: number, y: number) { path.push({ x, y }); },
    lineTo(x: number, y: number) { path.push({ x, y }); },
    stroke() {
      if (strokeStyle !== `#${BORDER_COLOR}`) return;
      for (let i = 1; i < path.length; i++) {
        if (path[i - 1].y === path[i].y && path[i - 1].x !== path[i].x) horizontalRules.push(path[i].y);
      }
    },
    fill() {}, fillRect() {}, strokeRect() {}, clip() {}, rect() {},
    scale() {}, translate() {}, rotate() {}, setLineDash() {}, clearRect() {}, arc() {},
    quadraticCurveTo() {}, bezierCurveTo() {},
    createLinearGradient() { return { addColorStop() {} }; },
    drawImage() {}, fillText() {}, strokeText() {},
    fillStyle: '#000',
    textAlign: 'left' as CanvasTextAlign,
    direction: 'ltr' as CanvasDirection,
    globalAlpha: 1,
    lineCap: 'butt' as CanvasLineCap,
    lineJoin: 'miter' as CanvasLineJoin,
  };
  const canvas = { width: 0, height: 0, style: {} as Record<string, string>, getContext: () => ctx };
  (ctx as unknown as { canvas: unknown }).canvas = canvas;
  return { canvas: canvas as unknown as HTMLCanvasElement, horizontalRules };
}

const edge = () => ({ style: 'single', color: BORDER_COLOR, width: 1, space: 0 });
const box = (): ParagraphBorders => ({ top: edge(), bottom: edge(), left: edge(), right: edge(), between: null });

function paragraph(indentLeft: number, bordered = true): DocParagraph {
  return {
    type: 'paragraph', alignment: 'left',
    indentLeft, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    ...(bordered ? { borders: box() } : {}),
    runs: [{
      type: 'text', text: 'Text', bold: false, italic: false, underline: false, strikethrough: false,
      fontSize: 10, color: null, fontFamily: 'Times New Roman', fontFamilyEastAsia: '',
      isLink: false, background: null, vertAlign: null, hyperlink: null,
    }],
    defaultFontSize: 10, defaultFontFamily: 'Times New Roman', widowControl: false,
  } as DocParagraph;
}

const pair = (): BodyElement[] => [paragraph(18), paragraph(72)] as unknown as BodyElement[];

function tableOf(content: BodyElement[]): BodyElement {
  const none = { top: null, bottom: null, left: null, right: null, insideH: null, insideV: null };
  return {
    type: 'table',
    colWidths: [300],
    rows: [{
      cells: [{ content, colSpan: 1, vMerge: null, borders: none, background: null, vAlign: 'top', widthPt: null }],
      rowHeight: null, rowHeightRule: null, isHeader: false,
    }],
    borders: none,
    cellMarginTop: 0, cellMarginBottom: 0, cellMarginLeft: 0, cellMarginRight: 0,
    jc: 'left',
  } as unknown as BodyElement;
}

function documentOf(body: BodyElement[], header: BodyElement[] | null, compatibilityMode: number): DocxDocumentModel {
  return {
    section: {
      pageWidth: 400, pageHeight: 400,
      marginTop: 100, marginRight: 0, marginBottom: 0, marginLeft: 0,
      headerDistance: 10, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    } as SectionProps,
    body,
    headers: { default: header ? { body: header } : null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: { 'Times New Roman': 'roman' },
    settings: { compatibilityMode },
  } as unknown as DocxDocumentModel;
}

async function ruleCount(document: DocxDocumentModel): Promise<number> {
  const { canvas, horizontalRules } = recordingCanvas();
  await renderDocumentToCanvas(document, canvas, 0, { dpr: 1, width: 400 });
  return new Set(horizontalRules.map((y) => Math.round(y * 100))).size;
}

describe('changed-box paragraph border split scope', () => {
  beforeEach(() => {
    vi.stubGlobal('createImageBitmap', vi.fn(async () => ({ width: 1, height: 1, close() {} }) as unknown as ImageBitmap));
  });
  afterEach(() => vi.unstubAllGlobals());

  it('splits main-body paragraphs in compatibility mode 15 only', async () => {
    expect(await ruleCount(documentOf(pair(), null, 15))).toBe(4);
    expect(await ruleCount(documentOf(pair(), null, 11))).toBe(2);
  });

  it('splits paragraphs in a main-body table cell', async () => {
    expect(await ruleCount(documentOf([tableOf(pair())], null, 15))).toBe(4);
  });

  it('keeps the group in a header', async () => {
    const body = [paragraph(0, false)] as unknown as BodyElement[];
    expect(await ruleCount(documentOf(body, pair(), 15))).toBe(2);
  });

  it('keeps the group in a table cell of a header', async () => {
    const body = [paragraph(0, false)] as unknown as BodyElement[];
    expect(await ruleCount(documentOf(body, [tableOf(pair())], 15))).toBe(2);
  });
});
