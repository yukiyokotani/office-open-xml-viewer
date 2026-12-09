import { describe, expect, it } from 'vitest';
import { drawShapeText } from './renderer.js';
import type { ShapeText } from './types.js';

/** A canvas that maps each fillText origin through the current transform. */
function record() {
  const calls: { text: string; x: number; y: number; angle: number }[] = [];
  let m = [1, 0, 0, 1, 0, 0];
  const frames: number[][] = [];
  const mul = (n: number[]) => {
    const [a, b, c, d, e, f] = m;
    m = [a * n[0] + c * n[1], b * n[0] + d * n[1], a * n[2] + c * n[3], b * n[2] + d * n[3],
      a * n[4] + c * n[5] + e, b * n[4] + d * n[5] + f];
  };
  const state = {
    font: '24px Arial',
    measureText: (text: string) => ({ width: text.length * 10, fontBoundingBoxAscent: 18, fontBoundingBoxDescent: 4 }),
    fillText: (text: string, x: number, y: number) => calls.push({
      text, x: m[0] * x + m[2] * y + m[4], y: m[1] * x + m[3] * y + m[5], angle: Math.atan2(m[1], m[0]),
    }),
    save() { frames.push([...m]); },
    restore() { m = frames.pop()!; },
    translate(x: number, y: number) { mul([1, 0, 0, 1, x, y]); },
    rotate(r: number) { mul([Math.cos(r), Math.sin(r), -Math.sin(r), Math.cos(r), 0, 0]); },
    scale(x: number, y: number) { mul([x, 0, 0, y, 0, 0]); },
    beginPath() {}, clip() {}, rect() {},
    canvas: { width: 800, height: 400 },
    textAlign: 'left', textBaseline: 'alphabetic', fillStyle: '#000',
  };
  const ctx = new Proxy(state, { get: (target, key) => target[key as keyof typeof target] ?? (() => {}) }) as unknown as CanvasRenderingContext2D;
  return { ctx, calls };
}

const body = (vert: string, text = 'AB'): ShapeText => ({
  vert, anchor: 't', wrap: 'none', lIns: 0, rIns: 0, tIns: 0, bIns: 0,
  paragraphs: [{ align: 'l', runs: [{ type: 'text', text, size: 18, bold: false, italic: false, fontFace: 'Arial' }] }],
});

describe('DrawingML vertical shape text (vert, vert270, eaVert)', () => {
  it('vert turns the body 90 degrees clockwise: the first line runs down the right edge', () => {
    const { ctx, calls } = record();
    drawShapeText(ctx, body('vert'), 100, 300, 1);
    expect(calls).toHaveLength(1);
    expect(calls[0].angle).toBeCloseTo(Math.PI / 2, 9);
    expect(calls[0].x).toBeGreaterThan(50);
    expect(calls[0].x).toBeLessThanOrEqual(100);
    expect(calls[0].y).toBeCloseTo(0, 9);
  });

  it('vert270 turns the body 90 degrees counter-clockwise: the first line runs up the left edge', () => {
    const { ctx, calls } = record();
    drawShapeText(ctx, body('vert270'), 100, 300, 1);
    expect(calls).toHaveLength(1);
    expect(calls[0].angle).toBeCloseTo(-Math.PI / 2, 9);
    expect(calls[0].x).toBeGreaterThanOrEqual(0);
    expect(calls[0].x).toBeLessThan(50);
    expect(calls[0].y).toBeCloseTo(300, 9);
  });

  it('eaVert turns the body clockwise and stands CJK upright, Latin sideways', () => {
    const { ctx, calls } = record();
    drawShapeText(ctx, body('eaVert', '縦A'), 100, 300, 1);
    expect(calls.map((c) => c.text)).toEqual(['縦', 'A']);
    expect(calls[0].angle).toBeCloseTo(0, 9);
    expect(calls[1].angle).toBeCloseTo(Math.PI / 2, 9);
    // The column runs down the right edge, the Latin letter below the ideograph.
    expect(calls[0].x).toBeGreaterThan(50);
    expect(calls[1].y).toBeGreaterThan(calls[0].y);
  });

  it('vert keeps every glyph of a CJK run turned with the body', () => {
    const { ctx, calls } = record();
    drawShapeText(ctx, body('vert', '縦A'), 100, 300, 1);
    expect(calls.map((c) => c.text)).toEqual(['縦A']);
    expect(calls[0].angle).toBeCloseTo(Math.PI / 2, 9);
  });

  it.each(['vert', 'vert270', 'eaVert'])('%s keeps each inset on its physical side (Excel)', (vert) => {
    const plain = record();
    drawShapeText(plain.ctx, body(vert, 'A'), 100, 300, 1);
    // EMU insets: 9525 EMU = 1 px at cs 1.
    const inset = record();
    drawShapeText(inset.ctx, { ...body(vert, 'A'), lIns: 0, tIns: 9525 * 20, rIns: 9525 * 30, bIns: 0 }, 100, 300, 1);
    const dx = inset.calls[0].x - plain.calls[0].x;
    const dy = inset.calls[0].y - plain.calls[0].y;
    if (vert === 'vert270') {
      // Anchored at the physical left and starting at the bottom; tIns and rIns
      // lie on the other sides.
      expect(dx).toBeCloseTo(0, 6);
      expect(dy).toBeCloseTo(0, 6);
      const other = record();
      drawShapeText(other.ctx, { ...body(vert, 'A'), lIns: 9525 * 20, tIns: 0, rIns: 0, bIns: 9525 * 30 }, 100, 300, 1);
      expect(other.calls[0].x - plain.calls[0].x).toBeCloseTo(20, 6);
      expect(other.calls[0].y - plain.calls[0].y).toBeCloseTo(-30, 6);
    } else {
      // Anchored at the physical right (rIns) and starting at the top (tIns).
      expect(dx).toBeCloseTo(-30, 6);
      expect(dy).toBeCloseTo(20, 6);
    }
  });

  it('horz is unchanged', () => {
    const { ctx, calls } = record();
    drawShapeText(ctx, body('horz'), 100, 300, 1);
    expect(calls[0].angle).toBe(0);
    expect(calls[0].x).toBeCloseTo(0, 9);
  });
});
