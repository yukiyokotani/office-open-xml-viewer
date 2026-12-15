import { shapeTextRotation } from '@silurus/ooxml-core/internal/drawingml-text';
import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { ShapeText, Styles, Worksheet } from './types.js';

/** A canvas stub that tracks the full 2D transform and records, for every
 * glyph, the transformed pen position and the transform's linear part. */
function record() {
  type M = [number, number, number, number, number, number];
  let m: M = [1, 0, 0, 1, 0, 0];
  const stack: M[] = [];
  const mul = (n: M) => {
    const [a, b, c, d, e, f] = m;
    m = [a * n[0] + c * n[1], b * n[0] + d * n[1], a * n[2] + c * n[3], b * n[2] + d * n[3],
      a * n[4] + c * n[5] + e, b * n[4] + d * n[5] + f];
  };
  const glyphs: { text: string; x: number; y: number; m: M }[] = [];
  let font = '10px Arial';
  const state = {
    get font() { return font; }, set font(value: string) { font = value; },
    measureText: (text: string) => ({ width: text.length * 6, fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
      actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 }),
    fillText(text: string, x: number, y: number) {
      glyphs.push({ text, x: m[0] * x + m[2] * y + m[4], y: m[1] * x + m[3] * y + m[5], m: [...m] as M });
    },
    save() { stack.push([...m] as M); },
    restore() { m = stack.pop()!; },
    translate(x: number, y: number) { mul([1, 0, 0, 1, x, y]); },
    rotate(r: number) { mul([Math.cos(r), Math.sin(r), -Math.sin(r), Math.cos(r), 0, 0]); },
    scale(x: number, y: number) { mul([x, 0, 0, y, 0, 0]); },
    setTransform() {}, getTransform: () => ({ a: m[0], b: m[1], c: m[2], d: m[3], e: m[4], f: m[5] }),
    canvas: { width: 800, height: 400 },
    textAlign: 'left', textBaseline: 'alphabetic', fillStyle: '#000',
  };
  const ctx = new Proxy(state, { get: (target, key) => target[key as keyof typeof target] ?? (() => {}) }) as unknown as CanvasRenderingContext2D;
  return { ctx, glyphs };
}

// Unequal insets (lIns 2 pt, rIns 20 pt, tIns 2 pt, bIns 20 pt) and anchor t,
// so a mirrored body would start next to the wide inset.
const body = (vert: string): ShapeText => ({
  vert, anchor: 't', wrap: 'none', lIns: 25400, rIns: 254000, tIns: 25400, bIns: 254000,
  paragraphs: [{ align: 'l', runs: [{ type: 'text', text: 'AB', size: 10,
    bold: false, italic: false, fontFace: 'Arial' }] }],
} as ShapeText);

function paint(vert: string, rot: number, flipH: boolean, flipV: boolean) {
  const { ctx, glyphs } = record();
  const worksheet = { name: 'Sheet1', rows: [], colWidths: {}, rowHeights: {},
    defaultColWidth: 8.43, defaultRowHeight: 15, mergeCells: [], freezeRows: 0, freezeCols: 0,
    conditionalFormats: [], images: [], charts: [], defaultFontFamily: 'Arial', defaultFontSize: 11,
    shapeGroups: [{ fromCol: 0, fromColOff: 0, fromRow: 0, fromRowOff: 0,
      toCol: 4, toColOff: 0, toRow: 8, toRowOff: 0, nativeExtCx: 0, nativeExtCy: 0,
      shapes: [{ x: 0, y: 0, w: 1, h: 1, rot, flipH, flipV, strokeWidth: 0,
        geom: { type: 'preset', name: 'rect' }, text: body(vert) }] }] } as unknown as Worksheet;
  const styles = { fonts: [{ size: 11, name: 'Arial', bold: false, italic: false }],
    fills: [], borders: [], cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 }],
    numFmts: [], dxfs: [] } as unknown as Styles;
  renderViewport(ctx, worksheet, styles, { row: 1, col: 1, rows: 20, cols: 10 });
  const glyph = glyphs.find((g) => g.text.startsWith('A'));
  expect(glyph).toBeDefined();
  return glyph!;
}

describe('XLSX shape text under a:xfrm flips (#2533)', () => {
  const flips = [[false, false], [true, false], [false, true], [true, true]] as const;
  for (const vert of ['horz', 'vert', 'vert270', 'eaVert']) {
    for (const rot of [0, 30]) {
      for (const [flipH, flipV] of flips) {
        it(`${vert} rot=${rot} flipH=${flipH} flipV=${flipV} paints the unflipped body, turned by the readable rotation`, () => {
          const flipped = paint(vert, rot, flipH, flipV);
          // The glyph transform is never a reflection.
          const [a, b, c, d] = flipped.m;
          expect(a * d - b * c).toBeGreaterThan(0);
          // The whole body is the unflipped shape's body turned about the
          // frame centre by the readable text rotation.
          const plain = paint(vert, 0, false, false);
          const textRot = shapeTextRotation(vert, rot, flipH, flipV) * Math.PI / 180;
          const angle = Math.atan2(b, a) - Math.atan2(plain.m[1], plain.m[0]);
          expect(Math.cos(angle)).toBeCloseTo(Math.cos(textRot));
          expect(Math.sin(angle)).toBeCloseTo(Math.sin(textRot));
        });
      }
    }
  }

  it('keeps a flipH horizontal body at its physical left inset', () => {
    const plain = paint('horz', 0, false, false);
    const flipped = paint('horz', 0, true, false);
    expect(flipped.x).toBeCloseTo(plain.x);
    expect(flipped.y).toBeCloseTo(plain.y);
  });

  it('keeps a flipV horizontal body at its physical top inset', () => {
    const plain = paint('horz', 0, false, false);
    const flipped = paint('horz', 0, false, true);
    expect(flipped.x).toBeCloseTo(plain.x);
    expect(flipped.y).toBeCloseTo(plain.y);
  });
});
