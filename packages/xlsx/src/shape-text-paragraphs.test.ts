import { describe, expect, it, vi } from 'vitest';
import { drawShapeText, prepareWorksheetMath } from './renderer.js';
import type { ShapeParagraph, ShapeText, ShapeTextRun, Worksheet } from './types.js';

// Equations rasterize to a stub image: only their place and size are recorded.
vi.mock('@silurus/ooxml-core', async (load) => ({
  ...await load<typeof import('@silurus/ooxml-core')>(),
  rasterizeMathSvg: async () => ({}),
  tintMathRaster: () => ({}),
}));

// What Excel for Windows prints for hanging, right-to-left and justified
// paragraphs and for a:br sizes in shapes. Every glyph is 10 px wide and the
// body has no insets; runs are 7.5 pt (10 px).
const PX = 9525;
const run = (text: string, size = 7.5): ShapeTextRun => ({ type: 'text', text, size, bold: false, italic: false });

const images: number[][] = [];
function paint(paragraph: Partial<ShapeParagraph>, width = 100, body: Partial<ShapeText> = {}) {
  const calls: { text: string; x: number; y: number; dir: string }[] = [];
  const ctx = {
    font: '10px sans-serif', direction: 'inherit', textAlign: 'start', textBaseline: 'alphabetic', fillStyle: '',
    measureText: (t: string) => ({ width: [...t].length * 10 }),
    fillText(text: string, x: number, y: number) { calls.push({ text, x, y, dir: this.direction }); },
    drawImage(...args: number[]) { images.push(args.slice(-4)); },
    save() {}, restore() {},
  };
  drawShapeText(ctx as unknown as CanvasRenderingContext2D, {
    anchor: 't', wrap: 'square', lIns: 0, tIns: 0, rIns: 0, bIns: 0,
    paragraphs: [{ align: 'l', runs: [], ...paragraph }], ...body,
  }, width, 400, 1);
  return calls;
}
const at = (calls: ReturnType<typeof paint>) => calls.map(({ text, x }) => [text.trim(), x]);

describe('paragraphs of shape text', () => {
  it('starts a hanging first line before the margin, never before the text edge', () => {
    const runs = [run('aa bb cc')];
    expect(at(paint({ marL: 30 * PX, indent: -20 * PX, runs }, 80))).toEqual([['aa bb', 10], ['cc', 30]]);
    expect(at(paint({ marL: 10 * PX, indent: -20 * PX, runs }, 60))).toEqual([['aa bb', 0], ['cc', 10]]);
  });

  it('tabs a hanging first line to the margin', () => {
    expect(at(paint({ marL: 40 * PX, indent: -40 * PX, runs: [run('T:\taa')] }))).toEqual([['T:', 0], ['aa', 40]]);
  });

  it('paints a right-to-left paragraph from its right edge, runs in visual order', () => {
    const runs = [run('\u05d0\u05d1'), run('\u05d2\u05d3', 7.6)];
    const calls = paint({ align: 'r', rtl: true, marL: 10 * PX, marR: 5 * PX, runs });
    expect(at(calls)).toEqual([['\u05d2\u05d3', 50], ['\u05d0\u05d1', 70]]);
    expect(calls.every(({ dir }) => dir === 'rtl')).toBe(true);
    expect(at(paint({ align: 'l', rtl: true, runs }))[0][1]).toBe(0);
    // The last line of a justified paragraph stands at the right as well.
    expect(at(paint({ align: 'just', rtl: true, runs }))[0][1]).toBe(60);
    // A left-to-right line keeps the order and direction of the canvas.
    expect(paint({ runs: [run('ab')] })[0].dir).toBe('inherit');
  });

  it('gives mixed text of a right-to-left paragraph its direction', () => {
    const [mixed] = paint({ align: 'r', rtl: true, runs: [run('12 \u05d0\u05d1')] });
    expect(mixed).toMatchObject({ x: 50, dir: 'rtl' });
    // The space that ends the wrapped line hangs past the left end.
    const calls = paint({ align: 'r', rtl: true, runs: [run('abc def ghi')] }, 80);
    expect(calls.map(({ text, x, dir }) => [x + (text.endsWith(' ') ? 10 : 0) + text.trim().length * 10, dir]))
      .toEqual([[80, 'rtl'], [80, 'rtl']]);
  });

  it('keeps tab cells in the order of the paragraph', () => {
    const cells = [run('\u05d0\u05d1\t\u05d0\u05d1\u05d2')];
    expect(paint({ runs: cells }, 300).map(({ x }) => x)).toEqual([0, 96]);
    expect(at(paint({ align: 'r', rtl: true, runs: [run('ab\tcd')] }, 300))).toEqual([['cd', 184], ['ab', 280]]);
  });

  it('fills every justified line but the last, also before a break', () => {
    expect(at(paint({ align: 'just', runs: [run('aa bb cc dd ee')] }, 100)))
      .toEqual([['aa', 0], ['bb', 40], ['cc', 80], ['dd ee', 0]]);
    expect(at(paint({ align: 'just', runs: [run('aa bb'), { type: 'break' }, run('cc dd')] })))
      .toEqual([['aa', 0], ['bb', 80], ['cc dd', 0]]);
  });

  it('widens the gap beside an equation of a justified line, not the equation', async () => {
    const equation = { type: 'math', nodes: [{ kind: 'run', text: 'x', style: {} }], display: false, fontSize: 7.5 } as unknown as ShapeTextRun;
    const runs = [run('\u65e5'), equation, run('\u672c\u8a9e'), run('abcdefg')];
    await prepareWorksheetMath({ shapeGroups: [{ shapes: [{ text: { paragraphs: [{ runs }] } }] }] } as unknown as Worksheet, {
      loadMathJax: async () => {},
      mathMLToSvg: async () => ({ svg: '<svg/>', widthEm: 1, ascentEm: 0.8, descentEm: 0.2 }),
    } as unknown as Parameters<typeof prepareWorksheetMath>[1]);
    images.length = 0;
    const calls = paint({ align: 'just', runs }, 95);
    expect(images).toHaveLength(1);
    expect(images[0][2]).toBeCloseTo(10);
    expect(calls.filter(({ y }) => y === calls[0].y).at(-1)!.x).toBeCloseTo(85);
  });

  it('gives a line that holds only a break the size of the break', () => {
    const y = (fontSize?: number) => {
      const br: ShapeTextRun = { type: 'break', fontSize };
      const [a, b] = paint({ runs: [run('a'), { type: 'break' }, br, run('b')] });
      return b.y - a.y;
    };
    expect(y()).toBeCloseTo(24);
    expect(y(30)).toBeCloseTo(12 + 48);
    // It does not grow a line with text.
    const [a, b] = paint({ runs: [run('a'), { type: 'break', fontSize: 30 }, run('b')] });
    expect(b.y - a.y).toBeCloseTo(12);
  });
});
