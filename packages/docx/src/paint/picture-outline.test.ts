import { describe, expect, it } from 'vitest';
import type { DocParagraph, DocxDocumentModel } from '../types.js';
import { layoutSourceStore } from '../layout-source-model-adapter.js';
import { imageResourceKey } from '../layout/source-key.js';
import { paintImageResource } from './image-resource.js';

interface Op { op: string; path: number[][]; width: number; dash: number[] }

/** A context at 2 device px per pt that records its painted strokes and images. */
function recorder() {
  const ops: Op[] = [];
  let path: number[][] = [];
  const turns: number[] = [];
  const state: Record<string, unknown> = {
    globalAlpha: 1,
    getTransform: () => ({ a: 2, b: 0, c: 0, d: 2, e: 0, f: 0 }),
    beginPath: () => { path = []; },
    moveTo: (x: number, y: number) => { path.push([x, y]); },
    lineTo: (x: number, y: number) => { path.push([x, y]); },
    rect: (x: number, y: number, w: number, h: number) => { path.push([x, y], [x + w, y + h]); },
    rotate: (angle: number) => { turns.push(angle); },
    setLineDash: (dash: number[]) => { state.dash = dash; },
    stroke: () => { ops.push({ op: 'stroke', path, width: state.lineWidth as number, dash: state.dash as number[] }); },
    bezierCurveTo: (_a: number, _b: number, _c: number, _d: number, x: number, y: number) => { path.push([x, y]); },
    clip: (rule?: string) => { ops.push({ op: rule === 'evenodd' ? 'clip outside' : 'clip', path, width: 0, dash: [] }); },
    drawImage: () => { ops.push({ op: 'image', path: [], width: 0, dash: [] }); },
  };
  const ctx = new Proxy(state, {
    get: (target, key) => (key in target ? target[key as string] : () => undefined),
  });
  return { ctx, ops, turns };
}

function paint(outline: object | undefined, extra: object = {}, widthPt = 200) {
  const run = {
    type: 'image', imagePath: 'word/media/a.png', mimeType: 'image/png', widthPt: 200, heightPt: 100,
    ...extra, ...(outline ? { __outline: outline } : {}),
  };
  const paragraph = {
    type: 'paragraph', alignment: 'left', indentLeft: 0, indentRight: 0, indentFirst: 0,
    spaceBefore: 0, spaceAfter: 0, lineSpacing: null, tabStops: [], numbering: null, runs: [run],
  } as unknown as DocParagraph;
  const doc = {
    section: {
      pageWidth: 612, pageHeight: 792, marginTop: 72, marginRight: 72, marginBottom: 72, marginLeft: 72,
      headerDistance: 36, footerDistance: 36,
    },
    headers: {}, footers: {}, body: [paragraph],
  } as unknown as DocxDocumentModel;
  const descriptor = layoutSourceStore(doc).paintResources.resolve(
    imageResourceKey({ story: 'body', storyInstance: 'body', path: [0, 0] }, 'word/media/a.png'), 'image');
  const { ctx, ops, turns } = recorder();
  paintImageResource({ descriptor, handle: { width: 8, height: 4 } } as never,
    { xPt: 50, yPt: 60, widthPt, heightPt: 100 }, ctx as never);
  return { ops, turns };
}

const frame = (path: number[][]) => [0, 1].flatMap((axis) => {
  const values = path.map((point) => point[axis]!);
  return [Math.min(...values), Math.max(...values)];
});

// Word's PDFs: the line runs half its width outside the picture on every side,
// at 0.5 pt to 6 pt, inline, anchored, in a group and cropped.
describe('picture outline', () => {
  it('lies outside the picture and reaches one device pixel under it', () => {
    const { ops } = paint({ stroke: 'FF0000', strokeWidth: 6 });
    expect(ops.map(({ op }) => op)).toEqual(['stroke', 'image']);
    // Outer edge 6 pt out, inner edge half a pt (one device pixel) in.
    expect(ops[0]!.width).toBe(6.5);
    expect(frame(ops[0]!.path)).toEqual([47.25, 252.75, 57.25, 162.75]);
  });

  it('keeps the authored width of a dashed line, which scales its dashes', () => {
    const { ops } = paint({ stroke: 'FF0000', strokeWidth: 1.5, strokeDash: 'dash' });
    expect(ops[0]!.width).toBe(1.5);
    expect(ops[0]!.dash.length).toBe(2);
    expect(frame(ops[0]!.path)).toEqual([49.25, 250.75, 59.25, 160.75]);
  });

  it('turns with the picture', () => {
    const { turns } = paint({ stroke: 'FF0000', strokeWidth: 6 }, { rotation: 90 });
    expect(turns).toEqual([Math.PI / 2, Math.PI / 2]);
  });

  // §20.1.9.18: the geometry of a picture is its silhouette.
  it('cuts the picture to its geometry and follows it', () => {
    const ellipse = { __geometry: { presetGeometry: 'ellipse' } };
    expect(paint(undefined, ellipse).ops.map(({ op }) => op)).toEqual(['clip', 'image']);
    const { ops } = paint({ stroke: 'FF0000', strokeWidth: 6 }, { ...ellipse, rotation: 90 });
    // The outer half of a doubled stroke, a device pixel inside, the picture.
    expect(ops.map(({ op, width }) => [op, width])).toEqual([
      ['clip outside', 0], ['stroke', 12], ['clip', 0], ['stroke', 1], ['clip', 0], ['image', 0],
    ]);
  });

  it('sets the dashes of a cut picture on the parallel line', () => {
    const triangle = { __geometry: { subpaths: [[
      { cmd: 'moveTo', x: 0.5, y: 0 }, { cmd: 'lineTo', x: 1, y: 1 }, { cmd: 'lineTo', x: 0, y: 1 }, { cmd: 'close' },
    ]] } };
    const { ops } = paint({ stroke: 'FF0000', strokeWidth: 6, strokeDash: 'dash', strokeJoin: 'miter' }, triangle);
    expect(ops.map(({ op }) => op)).toEqual(['stroke', 'clip', 'image']);
    expect(ops[0]!.width).toBe(6);
    expect(frame(ops[0]!.path)[3]).toBeCloseTo(163);
    expect(frame(ops[2 - 1]!.path)).toEqual([50, 250, 60, 160]);
  });

  it('is centred on the outline paths of a preset that has its own', () => {
    const { ops } = paint({ stroke: 'FF0000', strokeWidth: 6 }, { __geometry: { presetGeometry: 'cube' } });
    expect(ops.slice(0, 2).map(({ op }) => op)).toEqual(['clip', 'image']);
    expect(ops.slice(2).map(({ op, width }) => [op, width])).toContainEqual(['stroke', 6]);
    expect(ops.slice(2).every(({ op }) => op === 'stroke')).toBe(true);
  });

  it('keeps the box of a picture that its geometry cannot cut', () => {
    const line = { stroke: 'FF0000', strokeWidth: 6, strokeDash: 'dash' };
    // The scaled coordinates overflow, so no finite path exists.
    const endless = { __geometry: { subpaths: [[
      { cmd: 'moveTo', x: 0, y: 0 }, { cmd: 'lineTo', x: 1e308, y: 0 }, { cmd: 'lineTo', x: 0, y: 1 }, { cmd: 'close' },
    ]] } };
    expect(paint(line, endless).ops).toEqual(paint(line).ops);
    const ellipse = { __geometry: { presetGeometry: 'ellipse' } };
    expect(paint(line, ellipse, 0).ops).toEqual(paint(line, {}, 0).ops);
  });

  it('is absent without a line', () => {
    expect(paint(undefined).ops.map(({ op }) => op)).toEqual(['image']);
  });
});
