import { describe, expect, it } from 'vitest';
import { renderDocumentToCanvas } from './renderer.js';
import { wordRunTextEffects } from './layout/paint-compatibility.js';
import type { BodyElement, DocParagraph, DocxDocumentModel, DocxRunEffects, DocxTextRun, SectionProps } from './types';

// ECMA-376 §17.3.2.13 emboss, §17.3.2.18 imprint, §17.3.2.23 outline and
// §17.3.2.31 shadow, from the parsed run through layout to the canvas calls,
// against the word-run-text-effects geometry (docx-037 Word PDFs).

interface Draw {
  op: 'fill' | 'stroke';
  text: string;
  x: number;
  y: number;
  style: string;
  lineWidth: number;
  lineJoin: string;
}

function recordingCanvas(): { canvas: HTMLCanvasElement; draws: Draw[] } {
  const draws: Draw[] = [];
  let font = '16px Arial';
  // Tracks translate/scale so reference-em painting records page positions.
  let frame = { tx: 0, ty: 0, s: 1 };
  const stack: typeof frame[] = [];
  const px = () => parseFloat(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? '16');
  const ctx = {
    get font() { return font; },
    set font(v: string) { font = v; },
    measureText: (s: string) => {
      const p = px();
      return {
        width: [...s].length * p * 0.5,
        fontBoundingBoxAscent: p * 0.8,
        fontBoundingBoxDescent: p * 0.2,
        actualBoundingBoxAscent: p * 0.7,
        actualBoundingBoxDescent: p * 0.1,
        actualBoundingBoxLeft: 0,
        actualBoundingBoxRight: [...s].length * p * 0.5,
      } as TextMetrics;
    },
    save() { stack.push({ ...frame }); },
    restore() { frame = stack.pop() ?? frame; },
    translate(x: number, y: number) { frame = { ...frame, tx: frame.tx + x * frame.s, ty: frame.ty + y * frame.s }; },
    scale(a: number) { frame = { ...frame, s: frame.s * a }; },
    beginPath() {}, closePath() {}, moveTo() {}, lineTo() {}, stroke() {}, fill() {}, clip() {}, rect() {},
    setLineDash() {}, drawImage() {}, clearRect() {}, arc() {}, quadraticCurveTo() {}, bezierCurveTo() {},
    rotate() {}, transform() {}, setTransform() {}, resetTransform() {},
    createLinearGradient() { return { addColorStop() {} }; },
    fillRect() {}, strokeRect() {},
    fillText(text: string, x: number, y: number) {
      if (text.trim()) {
        draws.push({
          op: 'fill', text, x: frame.tx + x * frame.s, y: frame.ty + y * frame.s,
          style: String(this.fillStyle).toUpperCase(), lineWidth: this.lineWidth, lineJoin: this.lineJoin,
        });
      }
    },
    strokeText(text: string, x: number, y: number) {
      if (text.trim()) draws.push({
        op: 'stroke', text, x: frame.tx + x * frame.s, y: frame.ty + y * frame.s,
        style: String(this.strokeStyle).toUpperCase(), lineWidth: this.lineWidth * frame.s, lineJoin: this.lineJoin,
      });
    },
    fillStyle: '#000000', strokeStyle: '#000000', lineWidth: 1,
    textAlign: 'left' as CanvasTextAlign, direction: 'ltr' as CanvasDirection,
    globalAlpha: 1, lineCap: 'butt' as CanvasLineCap, lineJoin: 'miter' as CanvasLineJoin,
  };
  const canvas = {
    width: 0, height: 0, style: {} as Record<string, string>,
    getContext: () => ctx,
  };
  return { canvas: canvas as unknown as HTMLCanvasElement, draws };
}

function run(text: string, effects?: DocxRunEffects, color: string | null = null): DocxTextRun {
  return {
    text, bold: false, italic: false, underline: false, strikethrough: false,
    fontSize: 18, color, fontFamily: 'Arial', fontFamilyEastAsia: 'Arial',
    isLink: false, background: null, vertAlign: null, hyperlink: null,
    ...(effects ? { effects } : {}),
  };
}

async function draws(runs: DocxTextRun[]): Promise<Draw[]> {
  const paragraph = {
    type: 'paragraph',
    alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, numbering: null, tabStops: [],
    runs: runs.map((r) => ({ type: 'text', ...r })),
    defaultFontSize: 18, defaultFontFamily: 'Arial', widowControl: false,
  } as unknown as DocParagraph;
  const model = {
    section: {
      pageWidth: 400, pageHeight: 400,
      marginTop: 0, marginRight: 0, marginBottom: 0, marginLeft: 0,
      headerDistance: 0, footerDistance: 0, titlePage: false, evenAndOddHeaders: false,
    } as SectionProps,
    body: [paragraph as unknown as BodyElement],
    headers: { default: null, first: null, even: null },
    footers: { default: null, first: null, even: null },
    fontFamilyClasses: { Arial: 'swiss' },
  } as unknown as DocxDocumentModel;
  const recording = recordingCanvas();
  await renderDocumentToCanvas(model, recording.canvas, 0, { dpr: 1, width: 400 });
  return recording.draws;
}

// Word-separated pieces paint apart; spaces are dropped from the record.
const of = (all: Draw[], text: string) => all.filter((d) => d.text === text);

describe('run effects paint (§17.3.2.13/.18/.23/.31)', () => {
  it('paints each effect in Word order from the run colour and keeps plain runs single', async () => {
    const all = await draws([
      run('plain '),
      run('emb', { emboss: true }, '336699'),
      run(' imp', { imprint: true }),
      run(' out', { outline: true, shadow: true }),
      run(' mix', { emboss: true, imprint: true, outline: true }),
    ]);
    const step = 18 * 0.96 / 9;

    expect(of(all, 'plain ')).toEqual([expect.objectContaining({ op: 'fill', style: '#000000' })]);

    const emboss = of(all, 'emb');
    expect(emboss.map((d) => d.style)).toEqual(['#ADC2D6', '#336699', '#336699']);
    const [light, far, glyph] = emboss;
    expect(far!.x - light!.x).toBeCloseTo(-2 * step);
    expect(far!.y - light!.y).toBeCloseTo(-2 * step);
    expect(glyph!.x - light!.x).toBeCloseTo(-step);
    expect(glyph!.y - light!.y).toBeCloseTo(-step);

    const imprint = of(all, 'imp');
    expect(imprint.map((d) => d.style)).toEqual(['#000000', '#999999', '#000000']);
    expect(imprint[0]!.x - imprint[1]!.x).toBeCloseTo(2 * step);
    expect(imprint[2]!.y - imprint[1]!.y).toBeCloseTo(step);

    const outline = of(all, 'out');
    expect(outline.map((d) => [d.op, d.style])).toEqual([['fill', '#C0C0C0'], ['stroke', '#000000']]);
    expect(outline[0]!.x - outline[1]!.x).toBeCloseTo(18 * 0.36 / 9);
    expect(outline[0]!.y - outline[1]!.y).toBeCloseTo(18 * 0.36 / 9);
    // One device pixel at scale 1 and dpr 1 is wider than 18 pt / 64.
    expect(outline[1]).toMatchObject({ lineWidth: 1, lineJoin: 'round' });

    // Conflicting effects resolve to emboss alone.
    expect(of(all, 'mix').map((d) => d.op)).toEqual(['fill', 'fill', 'fill']);
    expect(all.at(-1)).toMatchObject({ lineJoin: 'miter' });
  });
});

describe('wordRunTextEffects', () => {
  it('casts the shadow to the right for right-to-left text too ([MS-OI29500] §2.1.93)', async () => {
    const all = await draws([{ ...run('rtl', { shadow: true }), rtl: true } as DocxTextRun]);
    const [shadow, glyph] = of(all, 'rtl');
    expect(shadow!.x - glyph!.x).toBeCloseTo(18 * 0.36 / 9);
    expect(wordRunTextEffects({ shadow: false }, 9)).toBeUndefined();
  });
});
