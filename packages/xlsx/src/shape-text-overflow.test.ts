import { describe, expect, it } from 'vitest';
import { renderViewport } from './renderer.js';
import type { ShapeText, Styles, Worksheet } from './types.js';

const PX = 9525;
const STYLES = { fonts: [{ size: 11, name: 'Arial', bold: false, italic: false }],
  fills: [], borders: [], cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 }],
  numFmts: [], dxfs: [] } as unknown as Styles;

/** Paint a 200 x 40 px shape; return the size of the clip in force at its text
 * (any other size: a clip of the sheet) and the lines painted. */
function paint(body: Partial<ShapeText>, flipV = false) {
  type Rect = [number, number, number, number];
  let clip: Rect | null = null;
  let path: Rect | null = null;
  const stack: (Rect | null)[] = [];
  const lines: { text: string; clip: Rect | null }[] = [];
  const state: Record<string, unknown> = {
    font: '10px Arial', canvas: { width: 800, height: 600 },
    measureText: (t: string) => ({ width: t.length * 6, actualBoundingBoxAscent: 8, actualBoundingBoxDescent: 2 }),
    save() { stack.push(clip); },
    restore() { clip = stack.pop()!; },
    beginPath() { path = null; },
    rect(...r: Rect) { path = r; },
    clip() { clip = path; },
    fillText(text: string) { if (text.startsWith('Zz')) lines.push({ text, clip }); },
  };
  const ctx = new Proxy(state, { get: (t, k) => t[k as string] ?? (() => {}) }) as unknown as CanvasRenderingContext2D;
  const text = {
    anchor: 't', wrap: 'square', autoFit: 'none', lIns: 0, tIns: 0, rIns: 0, bIns: 0,
    paragraphs: ['Zz1', 'Zz2', 'Zz3', 'Zz4'].map((t) => ({ align: 'l', runs: [{ type: 'text', text: t, size: 11, bold: false, italic: false }] })),
    ...body,
  } as ShapeText;
  const shape = { x: 0, y: 0, w: 1, h: 1, rot: 0, flipH: false, flipV, fillColor: null, strokeColor: null, strokeWidth: 0,
    geom: { type: 'custom', paths: [] }, text };
  const ws = { name: 'S', rows: [], colWidths: {}, rowHeights: {}, showGridlines: false, defaultColWidth: 8.43, defaultRowHeight: 15,
    mergeCells: [], freezeRows: 0, freezeCols: 0, conditionalFormats: [], images: [], charts: [], defaultFontFamily: 'Arial', defaultFontSize: 11,
    shapeGroups: [{ fromCol: 1, fromColOff: 0, fromRow: 1, fromRowOff: 0, toCol: 1, toColOff: 200 * PX, toRow: 1, toRowOff: 40 * PX,
      nativeExtCx: 200 * PX, nativeExtCy: 40 * PX, editAs: 'oneCell', shapes: [shape] }] } as unknown as Worksheet;
  renderViewport(ctx, ws, STYLES, { row: 1, col: 1, rows: 30, cols: 10 });
  return { count: lines.length, clip: lines[0]?.clip ?? null, texts: lines.map((line) => line.text) };
}

const cut = (clip: number[] | null) => ({ x: clip?.[0] === 0 && clip[2] === 200, y: clip?.[1] === 0 && clip[3] === 40 });

describe('text that crosses its shape (ECMA-376 §20.1.10.84, §20.1.10.69)', () => {
  // Four lines of 17.6 px in a box of 40 px.
  it('leaves out the lines past the box and cuts at the box on each clipped axis', () => {
    const both = paint({ vertOverflow: 'clip', horzOverflow: 'clip' });
    expect(both.texts).toEqual(['Zz1', 'Zz2']);
    expect(cut(both.clip)).toEqual({ x: true, y: true });
    expect(paint({ vertOverflow: 'clip', anchor: 'b' }).texts).toEqual(['Zz1', 'Zz2']);
    expect(cut(paint({ vertOverflow: 'clip', horzOverflow: 'overflow' }).clip)).toEqual({ x: false, y: true });
    const wide = paint({ vertOverflow: 'overflow', horzOverflow: 'clip' });
    expect(wide.count).toBe(4);
    expect(cut(wide.clip)).toEqual({ x: true, y: false });
    expect(cut(paint({ vertOverflow: 'clip', horzOverflow: 'clip' }, true).clip)).toEqual({ x: true, y: true });
  });

  it('keeps a line that half fits, for substitute fonts', () => {
    expect(paint({ vertOverflow: 'clip', bIns: 14 * PX }).texts).toEqual(['Zz1']);
    expect(paint({ vertOverflow: 'clip', bIns: 13 * PX }).texts).toEqual(['Zz1', 'Zz2']);
  });

  it('marks the cut of `ellipsis`', () => {
    expect(paint({ vertOverflow: 'ellipsis' }).texts).toEqual(['Zz1', 'Zz2\u2026']);
    expect(paint({ vertOverflow: 'ellipsis', lIns: 180 * PX }).texts.at(-1)).not.toContain('\u2026');
  });

  it('is not cut without clip, or in a box fitted to its text', () => {
    for (const body of [{}, { vertOverflow: 'overflow', horzOverflow: 'overflow' },
      { vertOverflow: 'clip', horzOverflow: 'clip', autoFit: 'sp' },
      { vertOverflow: 'clip', horzOverflow: 'clip', autoFit: 'norm', fontScale: 0.5 }] as Partial<ShapeText>[]) {
      const { count, clip } = paint(body);
      expect(count).toBe(4);
      expect(cut(clip)).toEqual({ x: false, y: false });
    }
  });

  it('starts between insets that leave no room, when the source states the overflow', () => {
    const crossed = { tIns: 30 * PX, bIns: 30 * PX };
    expect(paint({ ...crossed, vertOverflow: 'overflow' }).count).toBe(4);
    expect(paint({ ...crossed, vertOverflow: 'clip' }).texts).toEqual(['Zz1']);
    expect(paint(crossed).count).toBe(0);
  });

  it('turns the axes with a vertical body', () => {
    // 200 px across the lines of a vertical body, 40 px along them.
    expect(paint({ vert: 'vert', wrap: 'none', vertOverflow: 'clip', horzOverflow: 'overflow', lIns: 100 * PX, rIns: 80 * PX }).count).toBe(4);
    expect(paint({ vert: 'vert', wrap: 'none', vertOverflow: 'overflow', horzOverflow: 'clip', lIns: 100 * PX, rIns: 80 * PX }).count).toBe(1);
  });
});
