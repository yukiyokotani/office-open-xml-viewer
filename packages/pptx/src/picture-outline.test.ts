import { afterEach, describe, expect, it, vi } from 'vitest';
import { renderSlide } from './renderer.js';
import type { PictureElement, Slide } from './types.js';

// The outline of a picture lies outside it; one with a bevel straddles its edge. PowerPoint ignores a:ln@algn on both.

const PX = 9525;
interface Op { op: 'image' | 'stroke' | 'clip' | 'fill'; path: string; width: number; dash: number[]; join?: string; cap?: string; offset?: number }

// The context of the last paint; the soft edge's own canvas records there too.
let shared: unknown;
afterEach(() => vi.unstubAllGlobals());

async function paint(extra: Partial<PictureElement>): Promise<Op[]> {
  const ops: Op[] = [];
  let path = '';
  let dash: number[] = [];
  const stack: [number, number[], unknown, unknown][] = [];
  const n = (values: number[]) => values.map((v) => +v.toFixed(3)).join(' ');
  const base: Record<string, unknown> = {
    canvas: { width: 400, height: 400 }, lineWidth: 1,
    getTransform: () => ({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }),
    measureText: () => ({ width: 0 }),
    beginPath: () => { path = ''; },
    rect: (...args: number[]) => { path += `rect ${n(args)};`; },
    moveTo: (x: number, y: number) => { path += `${n([x, y])};`; },
    lineTo: (x: number, y: number) => { path += `${n([x, y])};`; },
    closePath: () => { path += 'z'; },
    lineCap: 'butt', lineDashOffset: 0,
    getLineDash: () => dash,
    setLineDash: (value: number[]) => { dash = value; },
    save: () => { stack.push([base.lineWidth as number, dash, base.lineCap, base.lineDashOffset]); },
    restore: () => { const top = stack.pop(); if (top) [base.lineWidth, dash, base.lineCap, base.lineDashOffset] = top; },
    getImageData: (_x: number, _y: number, width: number, height: number) =>
      ({ width, height, data: new Uint8ClampedArray(width * height * 4) }),
    drawImage: () => { ops.push({ op: 'image', path: '', width: 0, dash: [] }); },
    clip: () => { ops.push({ op: 'clip', path, width: 0, dash: [] }); },
    fill: () => { ops.push({ op: 'fill', path, width: 0, dash: [] }); },
    stroke: () => { ops.push({ op: 'stroke', path, width: base.lineWidth as number, dash, join: base.lineJoin as string,
      ...(base.lineDashOffset ? { cap: base.lineCap as string, offset: base.lineDashOffset as number } : {}) }); },
  };
  const context = new Proxy(base, {
    get: (target, key) => (key in target ? target[key as string] : () => undefined),
    set: (target, key, value) => { target[key as string] = value; return true; },
  });
  shared = context;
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

const pointsOf = (path: string) =>
  path.split(';').filter((part) => /^-?\d/.test(part)).map((part) => part.split(' ').map(Number));

describe('picture outline', () => {
  it('lies outside a flat rectangular picture and reaches one pixel under it', async () => {
    const ops = await paint({});
    // Outer edge 20 px out (50 - 9.5 - 21 / 2 = 30), inner edge 1 px in.
    expect(ops.filter((op) => op.op !== 'clip')).toEqual([
      { op: 'stroke', path: '40.5 50.5;259.5 50.5;259.5 169.5;40.5 169.5;z', width: 21, dash: [], join: 'round' },
      { op: 'image', path: '', width: 0, dash: [] },
    ]);
  });

  // a:fillRect beside a:srcRect (§20.1.8.30): PowerPoint leaves the inset bare.
  it('keeps the margin of a stretched fill free of the picture, not of the outline', async () => {
    const ops = await paint({ srcRect: { l: 1 / 3, t: 0, r: 0, b: 0 }, fillMargin: { l: 0.25, t: 0, r: 0, b: 0.1 } });
    expect(ops.map((op) => op.op)).toEqual(['stroke', 'clip', 'image']);
    expect(ops[1].path).toBe('rect 100 60 150 90;');
    expect((await paint({ srcRect: { l: 1 / 3, t: 0, r: 0, b: 0 } })).map((op) => op.op)).toEqual(['stroke', 'image']);
  });

  // Measured in PowerPoint: a parallel line at the authored width, whose
  // corners are mitred and whose rounded corners grow by half the width.
  it('strokes another silhouette once at its own width, along a parallel line', async () => {
    const ops = await paint({ prstGeom: 'ellipse', stroke: { color: 'FF0000', width: 20 * PX, dashStyle: 'sysDot' } });
    expect(ops.map((op) => op.op)).toEqual(['stroke', 'clip', 'image']);
    expect(ops[0].width).toBe(21);
    expect(ops[0].dash.length).toBeGreaterThan(0);
    const points = pointsOf(ops[0].path);
    const bounds = (axis: 0 | 1) => [Math.min, Math.max].map((edge) => edge(...points.map((p) => p[axis])));
    expect(bounds(0)[0]).toBeCloseTo(50 - 9.5, 0);
    expect(bounds(0)[1]).toBeCloseTo(250 + 9.5, 0);
    expect(bounds(1)[0]).toBeCloseTo(60 - 9.5, 0);
    expect(bounds(1)[1]).toBeCloseTo(160 + 9.5, 0);
  });

  // Lines of one device pixel and less run along the silhouette.
  it.each([1, 0.75])('keeps a dashed outline %s px wide around inner corners', async (width) => {
    const [stroke] = await paint({ prstGeom: 'chevron', stroke: { color: 'FF0000', width: width * PX, dashStyle: 'dash' } });
    expect(stroke).toMatchObject({ op: 'stroke', width: 2 * width });
    expect(pointsOf(stroke.path)).toHaveLength(6);
  });

  it('draws a solid outline thinner than the seam no wider than it is', async () => {
    const ops = await paint({ prstGeom: 'heart', stroke: { color: 'FF0000', width: 0.6 * PX } });
    expect(ops.filter((op) => op.op === 'stroke').map((op) => op.width)).toEqual([1.2, 1.2]);
  });

  it.each(['solid', 'dash'])('leaves the open side of a free form without outline, %s', async (dashStyle) => {
    const custGeom = [[
      { cmd: 'moveTo', x: 0, y: 0 }, { cmd: 'lineTo', x: 1, y: 0 }, { cmd: 'lineTo', x: 1, y: 1 }, { cmd: 'lineTo', x: 0, y: 1 },
    ]] as PictureElement['custGeom'];
    const strokes = (await paint({ custGeom, stroke: { color: 'FF0000', width: 20 * PX, dashStyle } }))
      .filter((op) => op.op === 'stroke');
    expect(strokes).toHaveLength(2);
    for (const { path } of strokes) expect(path).toBe('50 60;250 60;250 160;50 160;');
  });

  it('strokes a solid outline at twice its width, outside the silhouette', async () => {
    const ops = await paint({ prstGeom: 'heart' });
    // The seam runs over both sides of the silhouette.
    expect(ops.map((op) => op.op)).toEqual(['clip', 'stroke', 'stroke', 'clip', 'image']);
    expect(ops[0].path).toMatch(/^rect/);
    expect(ops[1].width).toBe(40);
    expect(ops[2].width).toBe(2);
  });

  it('keeps the seam of a translucent outline inside the silhouette', async () => {
    const ops = await paint({ prstGeom: 'heart', stroke: { color: 'FF000080', width: 20 * PX } });
    expect(ops.map((op) => op.op)).toEqual(['clip', 'stroke', 'clip', 'stroke', 'clip', 'image']);
    expect(ops[2].path).not.toMatch(/^rect/);
  });

  // Measured in PowerPoint for cube, can, bevel, curvedDownArrow and
  // flowChartMultidocument, solid and dashed.
  it.each(['solid', 'dash'])('centres an outline of its own paths, inner edges included, %s', async (dashStyle) => {
    const ops = await paint({ prstGeom: 'cube', stroke: { color: 'FF0000', width: 20 * PX, dashStyle } });
    expect(ops.map((op) => op.op)).toEqual(['clip', 'image', 'stroke']);
    expect(ops[2].width).toBe(20);
    const points = pointsOf(ops[2].path);
    expect([Math.min, Math.max].map((edge) => edge(...points.map(([x]) => x)))).toEqual([50, 250]);
    // The corner where the three visible faces meet.
    expect(points).toContainEqual([225, 85]);
  });

  it('keeps such an outline under a soft edge, which fades it with the picture', async () => {
    vi.stubGlobal('OffscreenCanvas', class { width = 400; height = 400; getContext = () => shared; });
    const strokes = (await paint({ prstGeom: 'cube', softEdge: { radius: 5 * PX } })).filter((op) => op.op === 'stroke');
    expect(strokes).toHaveLength(2);
    expect(strokes[0]).toMatchObject({ width: 20, path: strokes[1].path });
  });

  // Its guides divide by the height: the path has no finite coordinates.
  it('paints a curved arrow without a height like any other picture', async () => {
    const ops = await paint({ prstGeom: 'curvedDownArrow', height: 0 });
    expect(ops.map((op) => op.op)).toEqual(['clip', 'image', 'stroke']);
  });

  it('gives the join to the stroke of a rectangle, whose line has sharp corners', async () => {
    const [stroke] = await paint({ stroke: { color: 'FF0000', width: 20 * PX, lineJoin: 'round' } });
    expect(stroke).toMatchObject({ join: 'round', path: '40.5 50.5;259.5 50.5;259.5 169.5;40.5 169.5;z' });
  });

  it('draws round corners into the parallel line, whose own stroke is mitred', async () => {
    const [stroke] = await paint({ prstGeom: 'chevron',
      stroke: { color: 'FF0000', width: 20 * PX, dashStyle: 'dash', lineJoin: 'round' } });
    expect(stroke.join).toBe('miter');
    const points = pointsOf(stroke.path);
    expect(Math.min(...points.map(([x]) => x))).toBeCloseTo(50 - 9.5, 1);
    // The notch of the chevron keeps one mitred corner on its axis.
    expect(points.filter(([, y]) => Math.abs(y - 110) < 0.01 && y > 0).some(([x]) => x < 150)).toBe(true);
  });

  it('mitres the corners of the parallel line', async () => {
    const [stroke] = await paint({ prstGeom: 'triangle', stroke: { color: 'FF0000', width: 20 * PX, dashStyle: 'dash', lineJoin: 'miter' } });
    // Half the apex angle is atan(100 / 100); the base angles are the same.
    const reach = 9.5 / Math.sin(Math.PI / 4);
    const foot = 9.5 / Math.tan(Math.PI / 8);
    const points = pointsOf(stroke.path);
    for (const [x, y] of [[150, 60 - reach], [250 + foot, 169.5], [50 - foot, 169.5]]) {
      expect(points.some((p) => Math.hypot(p[0] - x, p[1] - y) < 0.01), `${x} ${y}`).toBe(true);
    }
    expect(points).toHaveLength(3);
  });

  it.each(['solid', 'dash'])('fades with the picture under one soft edge, %s', async (dashStyle) => {
    vi.stubGlobal('OffscreenCanvas', class { width = 400; height = 400; getContext = () => shared; });
    const ops = await paint({ softEdge: { radius: 20 * PX }, stroke: { color: 'FF0000', width: 20 * PX, dashStyle } });
    // The mask comes first. Its outline is not clipped to the outside, so no
    // seam to the picture can fade; the painted one is, with the same dashes.
    const [mask, clip, outline] = ops.filter((op) => op.op !== 'image');
    expect(mask).toMatchObject({ op: 'stroke', path: 'rect 50 60 200 100;', width: 40 });
    expect(clip.op).toBe('clip');
    expect(outline).toEqual(mask);
    expect(mask.dash.length > 0).toBe(dashStyle === 'dash');
  });

  // Doubled caps would close the gaps: the ink of a dash and its caps at the
  // authored width goes into the dash itself.
  it.each([undefined, { radius: 20 * PX }])('keeps the round dots of a clipped stroke apart, soft edge %o', async (softEdge) => {
    vi.stubGlobal('OffscreenCanvas', class { width = 400; height = 400; getContext = () => shared; });
    const strokes = (await paint({
      prstGeom: 'cloud', stroke: { color: 'FF0000', width: 20 * PX, lineCap: 'round', customDash: [{ dash: 1, space: 2 }, { dash: 3, space: 0.5 }] },
      ...(softEdge ? { softEdge } : {}),
    })).filter((op) => op.op === 'stroke');
    expect(strokes.map((op) => op.width)).toEqual(softEdge ? [40, 40, 2] : [40, 2]);
    const [on, off, longer, short] = strokes[0].dash;
    expect(longer - on).toBeCloseTo(40);
    expect([on, off, short].every((length) => length >= 0)).toBe(true);
    for (const { dash, cap, offset } of strokes) {
      expect({ dash, cap, offset }).toEqual({ dash: strokes[0].dash, cap: 'butt', offset: 10 });
    }
  });

  it('gives an outline of many points the clipped stroke, dashed or not', async () => {
    const ops = await paint({ prstGeom: 'cloud', stroke: { color: 'FF0000', width: 20 * PX, dashStyle: 'dash' } });
    expect(ops.filter((op) => op.op === 'stroke').map((op) => op.width)).toEqual([40, 2]);
  });

  it('lies outside a picture under a camera without a bevel', async () => {
    const ops = await paint({ scene3d: { camera: { prst: 'orthographicFront' } } } as never);
    expect(ops[0]).toMatchObject({ op: 'stroke', path: '40.5 50.5;259.5 50.5;259.5 169.5;40.5 169.5;z' });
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
