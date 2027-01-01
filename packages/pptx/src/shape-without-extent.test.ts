import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { renderShape } from './render/shape.js';
import type { ShapeElement } from './types';

// Shapes with a:ext cx="0", cy="0" or both, with and without text.

const PT = 12700;
const PRESETS = Object.keys(JSON.parse(readFileSync(
  new URL('../../core/src/shape/preset-geometry/presets.json', import.meta.url), 'utf8')) as object);

function paint(shape: Partial<ShapeElement>, text?: { anchor: string }) {
  const drawn: { text: string; x: number; y: number }[] = [];
  let strokes = 0;
  let matrix = [1, 0, 0, 1, 0, 0];
  const stack: number[][] = [];
  const multiply = (m: number[]) => {
    const [a, b, c, d, e, f] = matrix;
    matrix = [a * m[0] + c * m[1], b * m[0] + d * m[1], a * m[2] + c * m[3], b * m[2] + d * m[3],
      a * m[4] + c * m[5] + e, b * m[4] + d * m[5] + f];
  };
  const base: Record<string, unknown> = {
    canvas: { width: 400, height: 400 }, font: '10px serif', direction: 'ltr', textAlign: 'left', lineWidth: 1,
    measureText: (s: string) => ({
      width: [...s].length * 10, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2,
      fontBoundingBoxAscent: 8, fontBoundingBoxDescent: 2,
    }),
    getTransform: () => { const [a, b, c, d, e, f] = matrix; return { a, b, c, d, e, f }; },
    save: () => { stack.push(matrix); },
    restore: () => { matrix = stack.pop() ?? matrix; },
    translate: (x: number, y: number) => multiply([1, 0, 0, 1, x, y]),
    rotate: (r: number) => multiply([Math.cos(r), Math.sin(r), -Math.sin(r), Math.cos(r), 0, 0]),
    scale: (x: number, y: number) => multiply([x, 0, 0, y, 0, 0]),
    fillText: (s: string, x: number, y: number) => {
      const [a, b, c, d, e, f] = matrix;
      drawn.push({ text: s, x: Math.round(a * x + c * y + e), y: Math.round(b * x + d * y + f) });
    },
    stroke: () => { strokes++; },
  };
  const ctx = new Proxy(base, {
    get: (target, key) => (key in target ? target[key as string] : () => undefined),
    set: (target, key, value) => { target[key as string] = value; return true; },
  }) as unknown as CanvasRenderingContext2D;
  renderShape(ctx, {
    type: 'shape', x: 100 * PT, y: 100 * PT, width: 100 * PT, height: 0, rotation: 0, flipH: false, flipV: false,
    geometry: 'rect', fill: { fillType: 'solid', color: '12BFD8' }, stroke: { color: '000000', width: PT },
    adj: null, adj2: null, adj3: null, adj4: null, custGeom: null,
    textBody: text ? {
      verticalAnchor: text.anchor, defaultFontSize: 10, defaultBold: null, defaultItalic: null,
      lIns: 0, rIns: 0, tIns: 0, bIns: 0, wrap: 'square', vert: 'horz', autoFit: 'none',
      paragraphs: [{
        alignment: 'l', marL: 0, marR: 0, indent: 0, lvl: 0, spaceBefore: null, spaceAfter: null, spaceLine: null,
        bullet: { type: 'none' }, defFontSize: null, defColor: null, defBold: null, defItalic: null, defFontFamily: null,
        tabStops: [], runs: [{ type: 'text', text: 'ab', bold: null, italic: null, underline: false,
          strikethrough: false, fontSize: 10, color: '000000', fontFamily: 'Test' }],
      }],
    } : null,
    ...shape,
  } as unknown as ShapeElement, 1 / PT);
  return { drawn, strokes };
}

describe('shapes without width or height', () => {
  it('draws every preset, or leaves out the paths it cannot resolve, and keeps the text', () => {
    expect(PRESETS.length).toBeGreaterThan(180);
    for (const geometry of PRESETS) {
      for (const [width, height] of [[0, 100 * PT], [100 * PT, 0], [0, 0]]) {
        for (const anchor of [undefined, 'ctr']) {
          const label = `${geometry} ${width} x ${height}, anchor ${anchor}`;
          let result: ReturnType<typeof paint> | undefined;
          expect(() => { result = paint({ geometry, width, height }, anchor ? { anchor } : undefined); }, label).not.toThrow();
          if (anchor && width) expect(result!.drawn.map((d) => d.text).join(''), label).toBe('ab');
        }
      }
    }
  });

  it('turns the text of every anchor with the shape', () => {
    for (const anchor of ['t', 'ctr', 'b']) {
      const [level] = paint({}, { anchor }).drawn;
      const [turned] = paint({ rotation: 90 }, { anchor }).drawn;
      // A quarter turn about the middle of the rule, (150, 100).
      expect([turned.x, turned.y], anchor).toEqual([150 - (level.y - 100), 100 + (level.x - 150)]);
    }
    expect(paint({ rotation: 90 }, { anchor: 'b' }).strokes).toBe(1);
  });
});
