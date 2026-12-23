import { describe, it, expect } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import type {
  BodyElement,
  DocParagraph,
  DocxDocumentModel,
  ParagraphBorders,
  SectionProps,
} from './types';

// ECMA-376 §17.3.1.7 / §17.3.1.31 — paragraph shading fills the retained border
// box. This integration test exercises the canonical layout-and-paint path and
// records the resulting Canvas operations: a multi-line paragraph's shading
// edges must meet its retained top and bottom border segments.

interface FillRectCall { x: number; y: number; w: number; h: number; fillStyle: string; }
interface BorderStroke { coordinate: number; horizontal: boolean; width: number; strokeStyle: string; }

function makeRecordingCanvas(): {
  canvas: HTMLCanvasElement;
  fillRects: FillRectCall[];
  strokes: BorderStroke[];
  textBaselines: number[];
} {
  let font = '10px serif';
  let fillStyle = '#000';
  let strokeStyle = '#000';
  const fillRects: FillRectCall[] = [];
  const strokes: BorderStroke[] = [];
  const textBaselines: number[] = [];
  // Pending path points for the current beginPath..stroke cycle.
  let path: { x: number; y: number }[] = [];
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    get fillStyle() { return fillStyle; },
    set fillStyle(v: string) { fillStyle = v; },
    get strokeStyle() { return strokeStyle; },
    set strokeStyle(v: string) { strokeStyle = v; },
    letterSpacing: '0px',
    measureText: (s: string) => {
      const p = parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '10');
      return {
        width: [...s].length * p,
        fontBoundingBoxAscent: p * 0.8, fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.8, actualBoundingBoxDescent: p * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {},
    beginPath() { path = []; },
    closePath() {},
    moveTo(x: number, y: number) { path.push({ x, y }); },
    lineTo(x: number, y: number) { path.push({ x, y }); },
    stroke() {
      for (let i = 1; i < path.length; i++) {
        const { x, y } = path[i];
        const horizontal = y === path[i - 1].y;
        if (horizontal || x === path[i - 1].x) {
          strokes.push({ coordinate: horizontal ? y : x, horizontal, width: this.lineWidth, strokeStyle });
        }
      }
    },
    fill() {},
    fillRect(x: number, y: number, w: number, h: number) {
      fillRects.push({ x, y, w, h, fillStyle });
    },
    strokeRect() {}, clip() {}, rect() {}, scale() {}, translate() {},
    setLineDash() {}, clearRect() {}, arc() {}, quadraticCurveTo() {},
    bezierCurveTo() {}, createLinearGradient() { return { addColorStop() {} }; },
    drawImage() {},
    // fillText(text, x, y): y is the baseline of the drawn glyph run.
    fillText(_t: string, _x: number, y: number) { textBaselines.push(y); },
    strokeText() {},
    lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
    globalAlpha: 1, lineCap: 'butt' as CanvasLineCap, lineJoin: 'miter' as CanvasLineJoin,
  };
  const canvas = { width: 0, height: 0, style: {} as Record<string, string>, getContext: () => ctx };
  return { canvas: canvas as unknown as HTMLCanvasElement, fillRects, strokes, textBaselines };
}

// A single edge: `single` style, distinct color, and space 0 so the shading rect
// is NOT extended past the text box (paraShadingRect leaves each edge in place).
const BORDER_COLOR = '112233';
const edge = (): NonNullable<ParagraphBorders['bottom']> =>
  ({ style: 'single', color: BORDER_COLOR, width: 1, space: 0 } as NonNullable<ParagraphBorders['bottom']>);

const allBorders = (): ParagraphBorders => ({
  top: edge(), bottom: edge(), left: edge(), right: edge(), between: null,
});

const SHADING = 'ffcc00';

function borderedShadedPara(text: string): DocParagraph {
  return {
    type: 'paragraph', alignment: 'left',
    indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null,
    numbering: null, tabStops: [],
    shading: SHADING,
    borders: allBorders(),
    runs: [
      {
        type: 'text', text, bold: false, italic: false, underline: false,
        strikethrough: false, fontSize: 11, color: null, fontFamily: 'Times New Roman',
        fontFamilyEastAsia: '', isLink: false, background: null, vertAlign: null,
        hyperlink: null,
      } as DocParagraph['runs'][number],
    ],
    defaultFontSize: 11, defaultFontFamily: 'Times New Roman', widowControl: false,
  } as unknown as DocParagraph;
}

// Narrow page (margins 0) so the space-separated words wrap onto several lines.
const PAGE_WIDTH = 120;

function docOf(...paras: DocParagraph[]): DocxDocumentModel {
  return {
    section: {
      pageWidth: PAGE_WIDTH, pageHeight: 2000,
      marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    } as SectionProps,
    body: paras.map((p) => p as unknown as BodyElement),
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: { 'Times New Roman': 'roman' },
  } as unknown as DocxDocumentModel;
}

describe('paragraph shading meets the bottom border, end-to-end (§17.3.1.7)', () => {
  it('the drawn shading rect bottom coincides with the drawn bottom border (multi-line)', async () => {
    const { canvas, fillRects, strokes, textBaselines } = makeRecordingCanvas();
    // Many short words wrap to several retained lines at PAGE_WIDTH=120.
    const text = 'aa bb cc dd ee ff gg hh ii jj kk ll mm nn oo pp qq rr ss tt';
    await renderDocumentToCanvas(docOf(borderedShadedPara(text)), canvas, 0, {
      dpr: 1, width: PAGE_WIDTH, // scale = width / pageWidthPt(=120) = 1 px per pt
      fetchImage: async (_p: string, mime: string) => new Blob([new Uint8Array([1])], { type: mime }),
    });

    // The shading fill is the wide, tall rect painted in the shading color and
    // spanning the full paragraph width (paraW === PAGE_WIDTH at scale 1, margins 0)
    // plus 1.5pt on each side, `word-paragraph-box-side-reach`.
    const shadingRects = fillRects.filter(
      (r) => r.fillStyle === `#${SHADING}` && Math.abs(r.w - (PAGE_WIDTH + 3)) < 0.5,
    );
    expect(shadingRects.length).toBe(1);
    const shading = shadingRects[0];
    expect(shading.h).toBeGreaterThan(0);

    // The bottom border is the bottom-most horizontal stroke painted in the
    // border color (top border is at the same-color stroke with the SMALLEST y).
    const borderStrokes = strokes.filter((s) => s.horizontal && s.strokeStyle === `#${BORDER_COLOR}`);
    expect(borderStrokes.length).toBeGreaterThanOrEqual(2); // at least top + bottom
    const bottomBorderY = Math.max(...borderStrokes.map((s) => s.coordinate));
    const topBorderY = Math.min(...borderStrokes.map((s) => s.coordinate));

    // Axis-aligned strokes can receive a sub-pixel device snap, so allow less
    // than one pixel while requiring both shading edges to meet their borders.
    const NUDGE = 0.75;
    expect(Math.abs(shading.y + shading.h - bottomBorderY)).toBeLessThan(NUDGE);
    // The shading top also meets the top border (sanity: no vertical drift).
    expect(Math.abs(shading.y - topBorderY)).toBeLessThan(NUDGE);

    // Distinct baselines prove this is a multi-line retained paragraph.
    const distinctBaselines = new Set(textBaselines.map((y) => Math.round(y))).size;
    expect(distinctBaselines).toBeGreaterThanOrEqual(3);

    // And the shading height therefore spans multiple lines: it is well over one
    // line's height (each line ≈ 15.8 px for 11 pt here). Guards against a single
    // tall line coincidentally satisfying the coupling above.
    const boxH = bottomBorderY - topBorderY;
    const singleLineMaxH = 40; // generous upper bound for one 11 pt line box (px)
    expect(boxH).toBeGreaterThan(singleLineMaxH);
  });
});

async function paintParagraphBox(style: 'single' | 'double', width: number) {
  const recording = makeRecordingCanvas();
  const border = { ...edge(), style, width };
  const paragraph = {
    ...borderedShadedPara('Box'),
    borders: { top: border, bottom: border, left: border, right: border, between: null },
  };
  const doc = docOf(paragraph);
  doc.section = {
    ...doc.section, marginTop: 10, marginRight: 10, marginBottom: 10, marginLeft: 10,
  };
  // One point maps to one device pixel at this width and DPR.
  await renderDocumentToCanvas(doc, recording.canvas, 0, { dpr: 1, width: PAGE_WIDTH });
  return recording;
}

describe('paragraph box device-pixel painting', () => {
  it('strokes a 0.75 pt single-rule box on crisp device pixel centres', async () => {
    const { strokes } = await paintParagraphBox('single', 0.75);
    const borders = strokes.filter((s) => s.strokeStyle === `#${BORDER_COLOR}`);
    expect(borders).toHaveLength(4);
    expect(borders.filter((s) => s.horizontal)).toHaveLength(2);
    for (const { coordinate, width } of borders) {
      expect(width).toBe(1);
      expect(coordinate % 1).toBeCloseTo(0.5);
    }
  });

  it('paints every rail of a 0.5 pt double box at least one device pixel thick', async () => {
    const { fillRects } = await paintParagraphBox('double', 0.5);
    const rails = fillRects.filter((rect) => rect.fillStyle === `#${BORDER_COLOR}`);
    expect(rails).toHaveLength(8);
    expect(rails.filter(({ w, h }) => w > h)).toHaveLength(4);
    for (const { w, h } of rails) {
      expect(Math.min(w, h)).toBeGreaterThanOrEqual(1);
    }
  });
});

describe('the gap between two paragraphs of one box (WORD_PARAGRAPH_BOX_GAP)', () => {
  const paint = async (borders: ParagraphBorders | null) => {
    const recording = makeRecordingCanvas();
    const spaced = (over: Partial<DocParagraph>) =>
      ({ ...borderedShadedPara('Box'), borders, ...over }) as DocParagraph;
    await renderDocumentToCanvas(
      docOf(spaced({ spaceAfter: 6 }), spaced({ spaceBefore: 12, shading: '00ccff' })),
      recording.canvas, 0, { dpr: 1, width: PAGE_WIDTH },
    );
    const fill = (color: string) => recording.fillRects.filter((rect) => rect.fillStyle === color);
    return { recording, upper: fill(`#${SHADING}`), lower: fill('#00ccff') };
  };

  it('fills the whole gap, changing colour after the space after', async () => {
    const { upper, lower, recording } = await paint(null);
    expect(upper).toHaveLength(1);
    expect(lower).toHaveLength(1);
    expect(lower[0].y).toBeCloseTo(upper[0].y + upper[0].h, 5);
    // The colour changes 6pt above the lower text; the texts are one line and 12pt apart.
    const [first, second] = [...new Set(recording.textBaselines)];
    expect(lower[0].h - (upper[0].h - 6)).toBeCloseTo(6, 5);
    expect(second - first).toBeCloseTo(upper[0].h - 6 + 12, 5);
  });

  it('paints a between rule where the two fills meet', async () => {
    const { upper, lower, recording } = await paint({ ...allBorders(), between: { ...edge(), color: '0000ff' } });
    const rule = recording.strokes.filter((stroke) => stroke.horizontal && stroke.strokeStyle === '#0000ff');
    expect(rule).toHaveLength(1);
    expect(rule[0].coordinate).toBeGreaterThanOrEqual(upper[0].y + upper[0].h - 0.5);
    expect(rule[0].coordinate).toBeLessThanOrEqual(lower[0].y + 0.5);
  });
});
