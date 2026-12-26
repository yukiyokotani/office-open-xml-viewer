import { describe, expect, it } from 'vitest';
import { wordSnapToCharsCellPt } from './layout/line-compatibility.js';
import { renderDocumentToCanvas } from './renderer.js';
import type {
  BodyElement,
  DocParagraph,
  DocRun,
  DocxDocumentModel,
  SectionProps,
} from './types.js';

interface StrokeLine {
  readonly x1: number;
  readonly y1: number;
  readonly x2: number;
  readonly y2: number;
}

interface FilledText {
  readonly text: string;
  readonly x: number;
  readonly y: number;
}

function recordingCanvas(inkFactor = 1): Readonly<{
  canvas: HTMLCanvasElement;
  strokes: StrokeLine[];
  texts: FilledText[];
}> {
  let font = '10px serif';
  const fontPx = () => Number(/([\d.]+)px/u.exec(font)?.[1] ?? 10);
  const strokes: StrokeLine[] = [];
  const texts: FilledText[] = [];
  let path: Array<Readonly<{ x: number; y: number }>> = [];
  const context = {
    get font() { return font; },
    set font(value: string) { font = value; },
    letterSpacing: '0px',
    fontKerning: 'auto',
    measureText(text: string) {
      const glyphs = [...text];
      const width = glyphs.length * fontPx();
      let lastInkIndex = -1;
      for (let index = glyphs.length - 1; index >= 0; index -= 1) {
        if (!/\s/u.test(glyphs[index]!)) {
          lastInkIndex = index;
          break;
        }
      }
      // Canvas advances through authored spaces, but their glyphs do not add
      // ink. Keep the preceding advance when a later visible glyph exists.
      const inkRight = lastInkIndex < 0
        ? 0
        : lastInkIndex * fontPx() + fontPx() * inkFactor;
      return {
        width,
        actualBoundingBoxLeft: 0,
        actualBoundingBoxRight: inkRight,
        actualBoundingBoxAscent: fontPx() * 0.8,
        actualBoundingBoxDescent: fontPx() * 0.2,
        fontBoundingBoxAscent: fontPx() * 0.8,
        fontBoundingBoxDescent: fontPx() * 0.2,
      } as TextMetrics;
    },
    save() {}, restore() {}, beginPath() { path = []; }, closePath() {},
    moveTo(x: number, y: number) { path.push({ x, y }); },
    lineTo(x: number, y: number) { path.push({ x, y }); },
    stroke() {
      for (let index = 1; index < path.length; index += 1) {
        strokes.push({
          x1: path[index - 1]!.x,
          y1: path[index - 1]!.y,
          x2: path[index]!.x,
          y2: path[index]!.y,
        });
      }
    },
    fill() {}, fillRect() {}, strokeRect() {}, clip() {}, rect() {},
    scale() {}, translate() {}, rotate() {}, setLineDash() {}, drawImage() {},
    clearRect() {}, arc() {}, quadraticCurveTo() {}, bezierCurveTo() {},
    createLinearGradient() { return { addColorStop() {} }; },
    fillText(text: string, x: number, y: number) { texts.push({ text, x, y }); },
    strokeText() {},
    fillStyle: '#000000', strokeStyle: '#000000', lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign,
    textBaseline: 'alphabetic' as CanvasTextBaseline,
    direction: 'ltr' as CanvasDirection,
    globalAlpha: 1,
    lineCap: 'butt' as CanvasLineCap,
    lineJoin: 'miter' as CanvasLineJoin,
  };
  return {
    canvas: {
      width: 0,
      height: 0,
      style: {} as CSSStyleDeclaration,
      getContext: () => context,
    } as unknown as HTMLCanvasElement,
    strokes,
    texts,
  };
}

function textRun(text: string, underline = true): DocRun {
  return {
    type: 'text',
    text,
    bold: false,
    italic: false,
    underline,
    strikethrough: false,
    fontSize: 10,
    color: null,
    fontFamily: 'Test Mincho',
    fontFamilyEastAsia: 'Test Mincho',
    isLink: false,
    background: null,
    vertAlign: null,
    hyperlink: null,
  } as DocRun;
}

function document(
  text = 'あいう',
  options: Readonly<{
    runs?: DocRun[];
    bidi?: boolean;
    textDirection?: string;
    ulTrailSpace?: boolean;
    compatibilityMode?: number;
  }> = {},
): DocxDocumentModel {
  const paragraph: DocParagraph = {
    type: 'paragraph',
    alignment: 'left',
    indentLeft: 0,
    indentRight: 0,
    indentFirst: 0,
    spaceBefore: 0,
    spaceAfter: 0,
    lineSpacing: null,
    numbering: null,
    tabStops: [],
    widowControl: false,
    ...(options.bidi === undefined ? {} : { bidi: options.bidi }),
    defaultFontSize: 10,
    defaultFontFamily: 'Test Mincho',
    runs: options.runs ?? [textRun(text)],
  } as DocParagraph;
  return {
    section: {
      pageWidth: 40,
      pageHeight: 100,
      marginTop: 0,
      marginRight: 0,
      marginBottom: 0,
      marginLeft: 0,
      headerDistance: 0,
      footerDistance: 0,
      titlePage: false,
      evenAndOddHeaders: false,
      textDirection: options.textDirection ?? 'lrTb',
      docGridType: 'snapToChars',
      docGridLinePitch: 20,
      // The default 10pt font plus 10pt character spacing produces a 20pt cell.
      docGridCharSpace: 40960,
    } as SectionProps,
    body: [paragraph as BodyElement],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: { 'Test Mincho': 'roman' },
    ...(options.ulTrailSpace || options.compatibilityMode ? { settings: {
      ...(options.ulTrailSpace ? { ulTrailSpace: true } : {}),
      ...(options.compatibilityMode ? { compatibilityMode: options.compatibilityMode } : {}),
    } } : {}),
  } as unknown as DocxDocumentModel;
}

// Synthetic fixture matrix registered by WORD_SNAP_TO_CHARS_TERMINAL_UNDERLINE.
describe('snap-to-chars-terminal-underline-boundaries', () => {
  it('ends a soft-wrapped underline at the final glyph instead of the unused cell edge', async () => {
    const { canvas, strokes, texts } = recordingCanvas();
    await renderDocumentToCanvas(document(), canvas, 0, { dpr: 1, width: 40 });

    const horizontal = strokes.filter((line) => Math.abs(line.y1 - line.y2) < 1e-6);
    expect(texts.map(({ text, x }) => ({ text, x }))).toEqual([
      { text: 'あ', x: 5 },
      { text: 'い', x: 25 },
      { text: 'う', x: 5 },
    ]);
    expect(horizontal).toHaveLength(2);
    // Word retains the leading half-cell but ends the underline at the final
    // glyph instead of extending it through the trailing half-cell.
    expect(horizontal[0]!.x1).toBeCloseTo(0, 6);
    expect(horizontal[0]!.x2).toBeCloseTo(35, 6);
    expect(horizontal[1]!.x1).toBeCloseTo(0, 6);
    expect(horizontal[1]!.x2).toBeCloseTo(15, 6);
  });

  it('keeps one continuous rule across script segments before trimming the terminal cell', async () => {
    const { canvas, strokes, texts } = recordingCanvas();
    await renderDocumentToCanvas(document('Aあ'), canvas, 0, { dpr: 1, width: 40 });

    expect(texts.map(({ text, x }) => ({ text, x }))).toEqual([
      { text: 'A', x: 5 },
      { text: 'あ', x: 25 },
    ]);
    const horizontal = strokes.filter((line) => Math.abs(line.y1 - line.y2) < 1e-6);
    expect(horizontal).toHaveLength(1);
    expect(horizontal[0]!.x1).toBeCloseTo(0, 6);
    expect(horizontal[0]!.x2).toBeCloseTo(35, 6);
  });

  it('uses retained glyph ink instead of advance when the two metrics differ', async () => {
    const { canvas, strokes, texts } = recordingCanvas(0.6);
    await renderDocumentToCanvas(document('あ'), canvas, 0, { dpr: 1, width: 40 });

    expect(texts).toHaveLength(1);
    expect(texts[0]).toMatchObject({ text: 'あ', x: 5 });
    const horizontal = strokes.filter((line) => Math.abs(line.y1 - line.y2) < 1e-6);
    expect(horizontal).toHaveLength(1);
    expect(horizontal[0]!.x2).toBeGreaterThan(5);
    expect(horizontal[0]!.x2).toBeLessThan(15);
  });

  it('uses the final glyph ink for a multi-character East Asian line', async () => {
    const { canvas, strokes, texts } = recordingCanvas(0.6);
    await renderDocumentToCanvas(document('あい'), canvas, 0, { dpr: 1, width: 80 });

    expect(texts.map(({ text, x }) => ({ text, x }))).toEqual([
      { text: 'あ', x: 5 },
      { text: 'い', x: 25 },
    ]);
    const horizontal = strokes.filter((line) => Math.abs(line.y1 - line.y2) < 1e-6);
    expect(horizontal).toHaveLength(1);
    // The grid still owns two 20pt cells, but the underline ends at the
    // second glyph's tight 6pt ink edge rather than its 10pt advance edge.
    expect(horizontal[0]!.x2).toBeCloseTo(31, 6);
  });

  it('keeps the underline through trailing spaces under ulTrailSpace', async () => {
    // §17.15.3.8: ulTrailSpace underlines trailing spaces; the terminal ink
    // extent must not cut them.
    const spaced = recordingCanvas();
    const underlined = recordingCanvas();
    await renderDocumentToCanvas(document('あ '), spaced.canvas, 0, { dpr: 1, width: 80 });
    await renderDocumentToCanvas(document('あ ', { ulTrailSpace: true }), underlined.canvas, 0, { dpr: 1, width: 80 });
    const end = (lines: readonly StrokeLine[]) => lines
      .filter((line) => Math.abs(line.y1 - line.y2) < 1e-6)
      .reduce((max, line) => Math.max(max, line.x2), 0);
    expect(end(underlined.strokes)).toBeGreaterThan(end(spaced.strokes));
    expect(end(underlined.strokes)).toBeCloseTo(40, 6);
    // Every trailing space character, NBSP included.
    const nbsp = recordingCanvas();
    await renderDocumentToCanvas(document('あ\u00a0', { ulTrailSpace: true }), nbsp.canvas, 0, { dpr: 1, width: 80 });
    expect(end(nbsp.strokes)).toBeCloseTo(40, 6);
  });

  it.each([['あい', 3], ['あ', 1], ['あ', 140]])('underlines none of the line-end spaces after %s (%d)', async (text, spaces) => {
    // WORD_LINE_END_SPACE_HANGS.
    for (const underlined of [false, true]) {
      const { canvas, strokes } = recordingCanvas();
      const doc = document('', { runs: [textRun(text, underlined), textRun(' '.repeat(spaces))] });
      Object.assign(doc.section, { pageWidth: 80, marginRight: 40 });
      await renderDocumentToCanvas(doc, canvas, 0, { dpr: 1, width: 80 });
      const ends = strokes.filter((line) => Math.abs(line.y1 - line.y2) < 1e-6).map((line) => line.x2);
      expect(Math.max(0, ...ends)).toBeLessThanOrEqual(underlined ? text.length * 20 : 0);
    }
    // §17.15.3.8 ulTrailSpace: to their end or to the edge of the text.
    const { canvas, strokes } = recordingCanvas();
    const doc = document('', { runs: [textRun(text, false), textRun(' '.repeat(spaces))], ulTrailSpace: true });
    Object.assign(doc.section, { pageWidth: 80, marginRight: 40 });
    await renderDocumentToCanvas(doc, canvas, 0, { dpr: 1, width: 80 });
    const ends = strokes.filter((line) => Math.abs(line.y1 - line.y2) < 1e-6).map((line) => line.x2);
    expect(Math.max(0, ...ends)).toBeCloseTo(text.length === 2 ? 0 : 40, 6);
  });

  it('trims each authored hard-break line at its final glyph', async () => {
    const { canvas, strokes } = recordingCanvas();
    await renderDocumentToCanvas(document('', {
      runs: [
        textRun('あい'),
        { type: 'break', breakType: 'line' } as DocRun,
        textRun('う'),
      ],
    }), canvas, 0, { dpr: 1, width: 80 });

    const horizontal = strokes.filter((line) => Math.abs(line.y1 - line.y2) < 1e-6);
    expect(horizontal).toHaveLength(2);
    expect(horizontal.map(line => line.x2).sort((a, b) => a - b)).toEqual([15, 35]);
  });

  it('trims only the terminal run of a continuous underline', async () => {
    const continuous = recordingCanvas(0.8);
    const stopped = recordingCanvas(0.8);
    await renderDocumentToCanvas(document('', {
      runs: [textRun('あ'), textRun('い')],
    }), continuous.canvas, 0, { dpr: 1, width: 80 });
    await renderDocumentToCanvas(document('', {
      runs: [textRun('あ'), textRun('い', false)],
    }), stopped.canvas, 0, { dpr: 1, width: 80 });

    const horizontal = (lines: readonly StrokeLine[]) => lines
      .filter((line) => Math.abs(line.y1 - line.y2) < 1e-6);
    expect(horizontal(continuous.strokes)).toHaveLength(1);
    expect(horizontal(continuous.strokes)[0]!.x2).toBeCloseTo(33, 6);
    expect(horizontal(stopped.strokes)).toHaveLength(1);
    expect(horizontal(stopped.strokes)[0]!.x2).toBeCloseTo(13, 6);
  });

  it('does not apply the LTR terminal trim to a bidi paragraph', async () => {
    const ltr = recordingCanvas(0.8);
    const rtl = recordingCanvas(0.8);
    await renderDocumentToCanvas(document('あ'), ltr.canvas, 0, { dpr: 1, width: 40 });
    await renderDocumentToCanvas(
      document('あ', { bidi: true }), rtl.canvas, 0, { dpr: 1, width: 40 },
    );

    const underlineLength = (lines: readonly StrokeLine[]) => {
      const line = lines.find(candidate => Math.abs(candidate.y1 - candidate.y2) < 1e-6)!;
      return Math.abs(line.x2 - line.x1);
    };
    expect(underlineLength(rtl.strokes)).toBeGreaterThan(underlineLength(ltr.strokes));
  });

  it('keeps vertical snap-to-grid decoration outside the horizontal trim rule', async () => {
    const horizontal = recordingCanvas(0.8);
    const vertical = recordingCanvas(0.8);
    await renderDocumentToCanvas(
      document('あ'), horizontal.canvas, 0, { dpr: 1, width: 40 },
    );
    await renderDocumentToCanvas(
      document('あ', { textDirection: 'tbRl' }), vertical.canvas, 0, { dpr: 1, width: 40 },
    );

    const maxLength = (lines: readonly StrokeLine[]) => Math.max(...lines.map(line =>
      Math.hypot(line.x2 - line.x1, line.y2 - line.y1)));
    expect(maxLength(vertical.strokes)).toBeGreaterThan(maxLength(horizontal.strokes));
  });
});

describe('WORD_SNAP_TO_CHARS_CELLS_FILL_WIDTH', () => {
  const starts = async (compatibilityMode: number, columnPt: number, indentPt = 0, bidi = false) => {
    const { canvas, texts } = recordingCanvas();
    const model = document('あいうえ', { compatibilityMode, bidi });
    model.section.pageWidth = columnPt;
    (model.body[0] as unknown as DocParagraph).indentRight = indentPt;
    await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: columnPt });
    return texts.map(({ text, x }) => `${text}${Math.round(x * 100) / 100}`).join(' ');
  };

  it('widens the cells of a mode 15 line to fill the text width', async () => {
    // Two cells of 20 in 50: each is 25 wide, a 10pt character in its middle.
    expect(await starts(15, 50)).toBe('あ7.5 い32.5 う7.5 え32.5');
    expect(await starts(15, 40)).toBe('あ5 い25 う5 え25');
  });

  it('takes the width without the paragraph indents', async () => {
    expect(await starts(15, 70, 20)).toBe('あ6.67 い30 う6.67 え30');
  });

  it('fills a text box that wraps and keeps the nominal cells of one that does not', async () => {
    const box = async (textWrap: string, widthPt: number, textAutofit = 'none', compatibilityMode = 15) => {
      const { canvas, texts } = recordingCanvas();
      const model = document('', { compatibilityMode, runs: [{
        type: 'shape', widthPt, heightPt: 60, anchorXPt: 0, anchorYPt: 0, anchorXFromMargin: true, anchorYFromPara: true,
        wrapMode: 'none', zOrder: 0, subpaths: [], presetGeometry: 'rect', fill: null, stroke: null, textAnchor: 't',
        textInsetL: 0, textInsetT: 0, textInsetR: 0, textInsetB: 0, textVert: null, textWrap, textAutofit,
        textBlocks: [], textBoxContent: document('あい').body,
      } as unknown as DocRun] });
      model.section.pageWidth = 400;
      await renderDocumentToCanvas(model, canvas, 0, { dpr: 1, width: 400 });
      return texts.map(({ text, x }) => `${text}${Math.round(x * 100) / 100}`).join(' ');
    };
    for (const mode of [14, 15]) expect(await box('square', 50, 'none', mode), `${mode}`).toBe('あ7.5 い32.5');
    for (const widthPt of [30, 40, 50]) {
      for (const fit of ['none', 'sp']) expect(await box('none', widthPt, fit), `${widthPt} ${fit}`).toBe('あ5 い25');
    }
  });

  it('counts a cell that ends a rounding error past the width', () => {
    expect(wordSnapToCharsCellPt(0.3, 0.1)).toBeCloseTo(0.1, 12);
    expect(wordSnapToCharsCellPt(39.9, 20)).toBe(39.9);
  });

  it('keeps the nominal cells of a right-to-left paragraph', async () => {
    expect(await starts(15, 50, 0, true)).toBe('あ15 い35 う15 え35');
  });

  it('keeps the nominal cells before mode 15 and in a column narrower than one', async () => {
    expect(await starts(14, 50)).toBe('あ5 い25 う5 え25');
    expect(await starts(15, 15)).toBe('あ5 い5 う5 え5');
  });
});
