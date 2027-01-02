import { describe, expect, it } from 'vitest';
import { drawShapeText } from './render/shape-text.js';
import type { ShapeText, ShapeTextRun } from './types.js';

// Excel's PDFs of shape text with spaces at the ends of centred and
// right-aligned lines, and of insets larger than the text rectangle. Every glyph is
// 10 px wide in these controls.

function paint(text: string, align: string, body: Partial<ShapeText> = {}): [string, number, number][] {
  const drawn: [string, number, number][] = [];
  const ctx = {
    font: '10px x', fillStyle: '#000', textBaseline: 'alphabetic',
    measureText: (s: string) => ({ width: [...s].length * 10 }) as TextMetrics,
    fillText(s: string, x: number, y: number) { drawn.push([s.trimEnd(), x, Math.round(y * 100) / 100]); },
    drawImage() {}, save() {}, restore() {}, beginPath() {}, rect() {}, clip() {},
  } as unknown as CanvasRenderingContext2D;
  const runs: ShapeTextRun[] = text.split('|').flatMap((part, i): ShapeTextRun[] => [
    ...(i > 0 ? [{ type: 'break' } as ShapeTextRun] : []),
    { type: 'text', text: part, bold: false, italic: false, size: 7.5, fontFace: 'Latin Face' },
  ]);
  drawShapeText(ctx, {
    anchor: 't', wrap: 'square', lIns: 0, tIns: 0, rIns: 0, bIns: 0, paragraphs: [{ align, runs }], ...body,
  }, 200, 100, 1);
  return drawn;
}
const xs = (drawn: [string, number, number][]) => drawn.map(([text, x]) => [text, x]);

describe('Excel shape text: spaces that end a line', () => {
  it('hang past the edge at a wrap, before a line break and at the paragraph end', () => {
    const text = 'aaaa bbbb   cccccccccccc  |dd   ';
    expect(xs(paint(text, 'ctr'))).toEqual([['aaaa bbbb', 55], ['cccccccccccc', 40], ['dd', 90]]);
    expect(xs(paint(text, 'r'))).toEqual([['aaaa bbbb', 110], ['cccccccccccc', 80], ['dd', 180]]);
  });

  it('count in a body that does not wrap', () => {
    expect(xs(paint('ab  ', 'r', { wrap: 'none' }))).toEqual([['ab', 160]]);
    expect(xs(paint('ab  ', 'ctr', { wrap: 'none' }))).toEqual([['ab', 80]]);
  });
});

describe('Excel shape text: insets larger than the text rectangle', () => {
  it.each(['t', 'ctr', 'b'])('keep %s-anchored text at the middle of the crossed edges', (anchor) => {
    const at = (t: number, b: number) => paint('ab', 'l', { anchor, tIns: t * 9525, bIns: b * 9525 })[0][2];
    expect(at(90, 70)).toBe(at(100, 80));
    expect(at(90, 70) - at(80, 80)).toBeCloseTo(10, 1);
  });

  it('put the block above that middle for anchor b', () => {
    const at = (anchor: string) => paint('ab', 'l', { anchor, tIns: 0, bIns: 110 * 9525 })[0][2];
    // One line of 10 px text is 12 px high.
    expect(at('t') - at('b')).toBeCloseTo(12, 5);
  });
});
