import { describe, expect, it, vi } from 'vitest';
import type { MathNode } from '@silurus/ooxml-core';

vi.mock('@silurus/ooxml-core', async (load) => ({
  ...await load<typeof import('@silurus/ooxml-core')>(),
  rasterizeMathSvg: async () => ({}),
  tintMathRaster: () => ({}),
}));

const { drawShapeText } = await import('./render/shape-text.js');
const { prepareWorksheetMath } = await import('./render/shape-math.js');
type Worksheet = Parameters<typeof prepareWorksheetMath>[0];
type ShapeText = Parameters<typeof drawShapeText>[1];

const EMU_PER_PX = 9525;
const equation = (): MathNode[] => [{ kind: 'run', text: 'x', style: {} } as MathNode];

function recordingContext(): { ctx: CanvasRenderingContext2D; images: number[]; imageTops: number[]; texts: [string, number][] } {
  let font = '11px sans-serif';
  const images: number[] = [];
  const imageTops: number[] = [];
  const texts: [string, number][] = [];
  const ctx = {
    get font() { return font; },
    set font(value: string) { font = value; },
    measureText: (text: string) => ({ width: [...text].length * 10, actualBoundingBoxAscent: 8 }) as TextMetrics,
    fillText(text: string, _x: number, y: number) { texts.push([text, y]); },
    drawImage(_image: unknown, x: number, y: number) { images.push(x); imageTops.push(y); },
    fillStyle: '#000',
    textBaseline: 'alphabetic',
  };
  return { ctx: ctx as unknown as CanvasRenderingContext2D, images, imageTops, texts };
}

async function prepare(text: ShapeText): Promise<void> {
  await prepareWorksheetMath({ shapeGroups: [{ shapes: [{ text }] }] } as unknown as Worksheet, {
    loadMathJax: async () => {},
    mathMLToSvg: async () => ({ svg: '<svg/>', widthEm: 1, ascentEm: 0.8, descentEm: 0.2 }),
  } as unknown as Parameters<typeof prepareWorksheetMath>[1]);
}
const PT = 96 / 72;

describe('xlsx shape text line properties (parity with the pre-shared renderer)', () => {
  it('keeps the first-line indent on an inline equation when a later equation is display math', async () => {
    const inline = equation();
    const display = equation();
    const text: ShapeText = {
      anchor: 't', wrap: 'square', lIns: 0, tIns: 0, rIns: 0, bIns: 0,
      paragraphs: [{
        align: 'l', indent: 20 * EMU_PER_PX,
        runs: [
          { type: 'text', text: 'ab', bold: false, italic: false, size: 11 },
          { type: 'math', nodes: inline, display: false },
          { type: 'break' },
          { type: 'math', nodes: display, display: true },
        ],
      }],
    } as ShapeText;
    const worksheet = { shapeGroups: [{ shapes: [{ text }] }] } as unknown as Worksheet;
    await prepareWorksheetMath(worksheet, {
      loadMathJax: async () => {},
      mathMLToSvg: async () => ({ svg: '<svg/>', widthEm: 1, ascentEm: 0.8, descentEm: 0.2 }),
    } as unknown as Parameters<typeof prepareWorksheetMath>[1]);

    const { ctx, images } = recordingContext();
    drawShapeText(ctx, text, 300, 300, 1);
    // The inline equation's line is the paragraph's first line (indent 20 px,
    // after 20 px of text);
    // the display equation is centred on its own line, whatever the paragraph's
    // alignment (Excel's PDF).
    expect(images[0]).toBe(40);
    expect(images[1]).toBeCloseTo((300 - 11 * PT) / 2, 5);
  });

  type Run = ShapeText['paragraphs'][number]['runs'][number];
  const words = (text: string, size: number): Run => ({ type: 'text', text, bold: false, italic: false, size }) as Run;
  const display = (more: object = {}): Run => ({ type: 'math', nodes: equation(), display: true, fontSize: 10, ...more }) as Run;
  /** Where `paragraphs` put their equations and text in a 300 px box. */
  const draw = async (...paragraphs: (Run[] | object)[]) => {
    const text = {
      anchor: 't', wrap: 'square', lIns: 0, tIns: 0, rIns: 0, bIns: 0,
      paragraphs: paragraphs.map((p) => Array.isArray(p) ? { align: 'l', runs: p } : { align: 'l', ...p }),
    } as ShapeText;
    await prepare(text);
    const { ctx, images, imageTops, texts } = recordingContext();
    drawShapeText(ctx, text, 300, 300, 1);
    return { lefts: images, tops: imageTops.map((top) => top / PT), texts };
  };
  // An equation 0.8 em over and 0.2 em under the baseline, with its leading of
  // 0.15 em, in a text line of 0.6 em over and under (this canvas measures no
  // difference between the middle and the alphabetic baseline).
  const LINE = 0.95 + 0.6;

  it('starts a display equation right after the line before it, below its leading', async () => {
    // Excel's PDF: no empty line at the start of a paragraph or after a:br.
    expect((await draw([words('ab', 20)], [display()])).tops[0]).toBeCloseTo(24 + 1.5, 5);
    expect((await draw([words('ab', 20), { type: 'break' }, display()])).tops[0]).toBeCloseTo(24 + 1.5, 5);
    expect((await draw([display()], [display()])).tops[1]).toBeCloseTo(LINE * 10 + 1.5, 5);
    expect((await draw([display(), { type: 'break' }, display()])).tops[1]).toBeCloseTo(LINE * 10 + 1.5, 5);
    // One a:br before it is one empty line, one behind it none.
    expect((await draw([{ type: 'break' }, display()])).tops[0]).toBeCloseTo(11 * 1.2 + 1.5, 5);
    expect((await draw([display(), { type: 'break' }], [display()])).tops[1]).toBeCloseTo(LINE * 10 + 1.5, 5);
  });

  it('puts the equations of a paragraph on lines and starts them together', async () => {
    const small = { fontSize: 5 };
    const center = (300 - 10 * PT) / 2;
    // The second m:oMath of an m:oMathPara starts a line, a second m:oMathPara does not.
    const one = await draw([display(), display({ __continues: true, ...small })]);
    expect(one.lefts).toEqual([center, center]);
    expect(one.tops[1]).toBeCloseTo(LINE * 10 + 0.75, 5);
    const two = await draw([display(), display()]);
    expect(two.lefts[1] - two.lefts[0]).toBeCloseTo(10 * PT, 5);
    expect(two.tops[1]).toBe(two.tops[0]);
  });

  it('leaves out the space before a paragraph that starts with a display equation', async () => {
    const spaceBefore = { type: 'pts', val: 10 };
    expect((await draw([words('ab', 20)], { spaceBefore, runs: [display()] })).tops[0]).toBeCloseTo(24 + 1.5, 5);
    expect((await draw([words('ab', 20)], { spaceBefore, runs: [words('ab', 20)] })).texts[1][1])
      .toBeCloseTo((24 + 10 + 12) * PT, 5);
  });

  it('draws an equation without a size at the default size', async () => {
    const { tops, texts } = await draw([words('ab', 30), display({ display: false, fontSize: undefined })]);
    // Both on the baseline of the 30 pt text.
    expect(texts[0][1]).toBeCloseTo(30 * 0.6 * PT, 5);
    expect(tops[0]).toBeCloseTo(30 * 0.6 - 11 * 0.8, 5);
  });

  it('sizes a line by a run that paints nothing, such as a trimmed terminal space', () => {
    const text: ShapeText = {
      anchor: 't', wrap: 'square', lIns: 0, tIns: 0, rIns: 0, bIns: 0,
      paragraphs: [
        { align: 'l', runs: [
          { type: 'text', text: 'ab', bold: false, italic: false, size: 10 },
          { type: 'text', text: ' ', bold: false, italic: false, size: 30 },
        ] },
        { align: 'l', runs: [{ type: 'text', text: 'cd', bold: false, italic: false, size: 10 }] },
      ],
    } as ShapeText;
    const { ctx, texts } = recordingContext();
    drawShapeText(ctx, text, 300, 300, 1);
    const first = texts.find(([value]) => value === 'ab')![1];
    const second = texts.find(([value]) => value === 'cd')![1];
    // The first line is 30pt tall (the space run), the second 10pt.
    expect(second - first).toBeCloseTo((30 * PT * 1.2) / 2 + (10 * PT * 1.2) / 2, 5);
  });

  it('gives a leading empty line the default size, not a later run size', () => {
    const text: ShapeText = {
      anchor: 't', wrap: 'square', lIns: 0, tIns: 0, rIns: 0, bIns: 0,
      paragraphs: [{ align: 'l', runs: [
        { type: 'break' },
        { type: 'text', text: 'ab', bold: false, italic: false, size: 30 },
      ] }],
    } as ShapeText;
    const { ctx, texts } = recordingContext();
    drawShapeText(ctx, text, 300, 300, 1);
    // Line 1 is empty at the 11pt default; 'ab' is centred in the 30pt line.
    expect(texts.find(([value]) => value === 'ab')![1]).toBeCloseTo(11 * PT * 1.2 + (30 * PT * 1.2) / 2, 5);
  });

  it('sizes the line after a line feed by the runs that still have text on it (L00, L02)', () => {
    // Excel controls L00 and L02 (issue #1562): the run containing the LF sizes
    // the next line only when it has text after the LF.
    const pitch = (runs: [string, number][]): number => {
      const text: ShapeText = {
        anchor: 't', wrap: 'square', lIns: 0, tIns: 0, rIns: 0, bIns: 0,
        paragraphs: [{ align: 'l', runs: runs.map(([value, size]) =>
          ({ type: 'text', text: value, bold: false, italic: false, size })) }],
      } as ShapeText;
      const { ctx, texts } = recordingContext();
      drawShapeText(ctx, text, 300, 300, 1);
      return texts[texts.length - 1][1] - texts[0][1];
    };
    // L02: a 40 pt run ending at the LF, then 14 pt text: the second line is 14 pt.
    expect(pitch([['Ab\n', 40], ['Cd', 14]])).toBeCloseTo((40 * PT * 1.2) / 2 + (14 * PT * 1.2) / 2, 5);
    // L00: text after the LF in the 40 pt run keeps the second line at 40 pt.
    expect(pitch([['Ab\nCd', 40], ['Ef', 14]])).toBeCloseTo(40 * PT * 1.2, 5);
  });
});
