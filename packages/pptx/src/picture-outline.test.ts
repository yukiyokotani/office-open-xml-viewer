import { describe, expect, it } from 'vitest';
import { renderSlide } from './renderer.js';
import type { PictureElement, Slide } from './types.js';

// The outline of a flat picture lies outside it; one with a bevel or a camera
// straddles its edge. PowerPoint ignores a:ln@algn on both.

const PX = 9525;
interface Op { op: 'image' | 'stroke' | 'clip'; path: string; width: number; dash: number[] }

async function paint(extra: Partial<PictureElement>): Promise<Op[]> {
  const ops: Op[] = [];
  let path = '';
  let dash: number[] = [];
  const stack: [number, number[]][] = [];
  const n = (values: number[]) => values.map((v) => +v.toFixed(3)).join(' ');
  const base: Record<string, unknown> = {
    canvas: { width: 400, height: 400 }, lineWidth: 1,
    getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }),
    measureText: () => ({ width: 0 }),
    beginPath: () => { path = ''; },
    rect: (...args: number[]) => { path += `rect ${n(args)};`; },
    setLineDash: (value: number[]) => { dash = value; },
    save: () => { stack.push([base.lineWidth as number, dash]); },
    restore: () => { const top = stack.pop(); if (top) [base.lineWidth, dash] = top; },
    drawImage: () => { ops.push({ op: 'image', path: '', width: 0, dash: [] }); },
    clip: () => { ops.push({ op: 'clip', path, width: 0, dash: [] }); },
    stroke: () => { ops.push({ op: 'stroke', path, width: base.lineWidth as number, dash }); },
  };
  const context = new Proxy(base, {
    get: (target, key) => (key in target ? target[key as string] : () => undefined),
    set: (target, key, value) => { target[key as string] = value; return true; },
  });
  const picture = {
    type: 'picture', x: 50 * PX, y: 60 * PX, width: 200 * PX, height: 100 * PX,
    rotation: 0, flipH: false, flipV: false, imagePath: 'ppt/media/a.png', mimeType: 'image/png',
    stroke: { color: 'FF0000', width: 20 * PX }, ...extra,
  } as PictureElement;
  const slide = { index: 0, slideNumber: 1, background: null, elements: [picture] } as unknown as Slide;
  const canvas = { width: 400, height: 400, style: {}, offsetWidth: 400, getContext: () => context };
  const previous = globalThis.createImageBitmap;
  globalThis.createImageBitmap = (async () => ({ width: 8, height: 8, close() {} })) as never;
  try {
    await renderSlide(canvas as never, slide, 400 * PX, 400 * PX, {
      width: 400, dpr: 1, fetchImage: async () => new Blob([new Uint8Array([1])], { type: 'image/png' }),
    } as never);
  } finally {
    globalThis.createImageBitmap = previous;
  }
  return ops;
}

describe('picture outline', () => {
  it('lies outside a flat rectangular picture and reaches one pixel under it', async () => {
    const ops = await paint({});
    // Outer edge 20 px out (50 - 9.5 - 21 / 2 = 30), inner edge 1 px in.
    expect(ops.filter((op) => op.op !== 'clip')).toEqual([
      { op: 'stroke', path: 'rect 40.5 50.5 219 119;', width: 21, dash: [] },
      { op: 'image', path: '', width: 0, dash: [] },
    ]);
  });

  it('strokes another silhouette at twice the width, clipped to its outside', async () => {
    const ops = await paint({ prstGeom: 'ellipse' });
    const image = ops.findIndex((op) => op.op === 'image');
    const strokes = ops.filter((op) => op.op === 'stroke');
    expect(strokes.map((op) => op.width)).toEqual([40, 2]);
    expect(ops.slice(0, image).filter((op) => op.op === 'clip')[0]!.path).toContain('rect ');
    expect(ops.slice(image).some((op) => op.op === 'stroke')).toBe(false);
  });

  it.each([
    ['a picture with a bevel', { sp3d: { bevelT: { w: 25400, h: 25400, prst: 'circle' } } }],
    ['a shape filled with a picture', { stroke: { color: 'FF0000', width: 20 * PX, alignment: 'ctr' } }],
  ])('straddles the edge of %s', async (_name, extra) => {
    const ops = await paint(extra as never);
    expect(ops.map((op) => op.op)).toEqual(['image', 'stroke']);
    expect(ops[1]).toMatchObject({ path: 'rect 50 60 200 100;', width: 20 });
  });
});
