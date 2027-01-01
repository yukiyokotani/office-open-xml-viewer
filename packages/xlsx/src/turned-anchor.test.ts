import { describe, expect, it, vi } from 'vitest';
import { Canvas } from 'skia-canvas';
import { EMU_PER_PX } from '@silurus/ooxml-core';
import { hitTestXlsxElementContext, projectXlsxElementContext } from './element-context.js';
import { getGridGeometryForWorksheet, HEADER_H, HEADER_W, renderViewport } from './renderer.js';
import {
  bindInitialAnchorSizes, captureInitialAnchorSizes, resolveWorksheetAnchorRect,
} from './internal/initial-anchor-sizes.js';
import { prefetchImages } from './render-orchestrator.js';
import type { ImageAnchor, ShapeAnchor, Styles, Worksheet } from './types.js';

const WIDTH = 500;
const HEIGHT = 300;
const STYLES = {
  fonts: [{ bold: false, italic: false, underline: false, strike: false, size: 11, color: null, name: null }],
  fills: [], borders: [], cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 }], numFmts: [], dxfs: [],
} as unknown as Styles;

/** 200 x 20 px at (50, 100) on the sheet, whatever the column width. */
const ANCHOR = {
  anchorTag: 'twoCellAnchor', nativeExtCx: 20 * EMU_PER_PX, nativeExtCy: 200 * EMU_PER_PX,
  fromCol: 0, fromColOff: 50 * EMU_PER_PX, fromRow: 0, fromRowOff: 100 * EMU_PER_PX,
  toCol: 0, toColOff: 250 * EMU_PER_PX, toRow: 0, toRowOff: 120 * EMU_PER_PX,
} as const;
/** The parser's internal flag, as the WASM model carries it. */
const TURNED = { ...ANCHOR, __turnedBox: true };
const AREA = { x: HEADER_W + 50, y: HEADER_H + 100, width: 200, height: 20 };

const shape = (anchor: object): Partial<Worksheet> => ({
  shapeGroups: [{
    ...anchor,
    shapes: [{
      x: 0, y: 0, w: 1, h: 1, rot: 90, flipH: false, flipV: false, strokeWidth: 0, fillColor: '#ff0000',
      geom: { type: 'preset', name: 'rect' },
    }],
  } as unknown as ShapeAnchor],
});
const image = (anchor: object): Partial<Worksheet> => ({
  images: [{ ...anchor, rotation: 90, imagePath: 'i.png', mimeType: 'image/png' } as unknown as ImageAnchor],
});
const sheet = (objects: Partial<Worksheet>): Worksheet => ({
  name: 'Sheet1', rows: [], colWidths: {}, rowHeights: {}, defaultColWidth: 8.43, defaultRowHeight: 15,
  mergeCells: [], freezeRows: 0, freezeCols: 0, conditionalFormats: [], showGridlines: false,
  images: [], charts: [], shapeGroups: [], ...objects,
} as unknown as Worksheet);

interface View { row?: number; freezeRows?: number }

/** Bounds of the red pixels, or null without any. */
function painted(ws: Worksheet, { row = 1, freezeRows = 0 }: View = {}) {
  const canvas = new Canvas(WIDTH, HEIGHT);
  const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D;
  const red = new Canvas(10, 10);
  const pen = red.getContext('2d');
  pen.fillStyle = '#ff0000';
  pen.fillRect(0, 0, 10, 10);
  renderViewport(ctx, ws, STYLES, { row, col: 1, rows: 20, cols: 12 }, {
    width: WIDTH, height: HEIGHT, dpr: 1, freezeRows, freezeCols: 0,
    loadedImages: new Map([['i.png', red as unknown as CanvasImageSource]]),
  });
  const { data } = ctx.getImageData(0, 0, WIDTH, HEIGHT);
  let x0 = WIDTH, y0 = HEIGHT, x1 = -1, y1 = -1;
  for (let y = 0; y < HEIGHT; y++) {
    for (let x = 0; x < WIDTH; x++) {
      const at = (y * WIDTH + x) * 4;
      if (data[at] < 200 || data[at + 1] > 60) continue;
      x0 = Math.min(x0, x); y0 = Math.min(y0, y); x1 = Math.max(x1, x); y1 = Math.max(y1, y);
    }
  }
  return x1 < 0 ? null : { x: x0, y: y0, width: x1 - x0 + 1, height: y1 - y0 + 1 };
}

const viewport = {
  width: WIDTH, height: HEIGHT, cellScale: 1, viewport: { row: 1, col: 1, rows: 20, cols: 12 },
  scrollOffsetX: 0, scrollOffsetY: 0, freezeRows: 0, freezeCols: 0,
};

describe('an anchor that holds the box after a quarter turn', () => {
  it.each([['shape', shape], ['image', image]] as const)('%s fills its cells, and is hit and outlined there', (type, make) => {
    const ws = sheet(make(TURNED));
    expect(painted(ws)).toEqual(AREA);

    const end = { x: AREA.x + AREA.width - 5, y: AREA.y + 10 };
    const hit = hitTestXlsxElementContext(ws, 0, end, viewport);
    expect(hit?.elementType).toBe(type);
    // Where the box would stand if the anchor were the box before the turn.
    expect(hitTestXlsxElementContext(ws, 0, { x: AREA.x + 100, y: AREA.y + 60 }, viewport)).toBeNull();
    // The outline is the object's own box, turned with it.
    expect(projectXlsxElementContext(ws, hit!, viewport)).toMatchObject([
      { rect: { x: AREA.x + 90, y: AREA.y - 90, width: 20, height: 200 }, rotation: 90 },
    ]);
  });

  it('leaves an anchor without the flag (ODS, XLS shapes) the box before the turn', () => {
    expect(painted(sheet(shape(ANCHOR)))).toEqual({ x: AREA.x + 90, y: AREA.y - 90, width: 20, height: 200 });
  });

  it('turns a retained initial size back once', () => {
    const ws = sheet(image({ ...TURNED, editAs: 'oneCell' }));
    const geometry = getGridGeometryForWorksheet(ws);
    bindInitialAnchorSizes(ws, captureInitialAnchorSizes(ws, geometry)!);
    const { col, row } = geometry.axesAtScale(1);
    expect(resolveWorksheetAnchorRect(ws, ws.images[0], col, row, 1)).toEqual({ x: 140, y: 10, width: 20, height: 200 });
  });

  it('outlines a picture at the angle it is painted', () => {
    const ws = sheet(image(ANCHOR));
    ws.images[0].rotation = 30;
    const hit = hitTestXlsxElementContext(ws, 0, { x: AREA.x + 100, y: AREA.y + 10 }, viewport);
    expect(projectXlsxElementContext(ws, hit!, viewport)).toMatchObject([{ rect: AREA, rotation: 30 }]);
  });
});

/** 40 x 600 px at (100, 40): the object's own box is 600 x 40 px at (-180, 320). */
const TALL = {
  ...TURNED,
  fromColOff: 100 * EMU_PER_PX, fromRowOff: 40 * EMU_PER_PX,
  toColOff: 140 * EMU_PER_PX, toRowOff: 640 * EMU_PER_PX,
};
const leaf = (extra: object) => ({
  x: 0, y: 0, w: 1, h: 1, rot: 90, flipH: false, flipV: false, strokeWidth: 0, fillColor: '#ff0000',
  geom: { type: 'preset', name: 'rect' }, ...extra,
});
const PICTURE = { geom: { type: 'image', imagePath: 'i.png', mimeType: 'image/png' } };
// The two halves of a turned group, each turned with it about its own centre.
const HALVES = [leaf({ w: 0.5, x: 0.25, y: -3.75 }), leaf({ w: 0.5, x: 0.25, y: 3.75, ...PICTURE })];
const leaves = (...shapes: object[]): Partial<Worksheet> => ({
  shapeGroups: [{ ...TALL, shapes } as unknown as ShapeAnchor],
});
const ROW = 20;

describe('a turned object of which only the turned part is in view', () => {
  const kinds = {
    picture: { images: [{ ...TALL, rotation: 90, imagePath: 'i.png', mimeType: 'image/png' } as unknown as ImageAnchor] },
    shape: leaves(leaf({})),
    connector: leaves(leaf({
      y: 0.5, h: 0, isConnector: true, fillColor: null, strokeColor: '#ff0000', strokeWidth: 40 * EMU_PER_PX,
      geom: { type: 'preset', name: 'line' },
    })),
    'group with a picture': leaves(...HALVES),
  };

  it.each(Object.entries(kinds))('paints a %s at every scroll position', (_kind, objects) => {
    for (const row of [1, 20, 25, 30]) {
      const top = Math.max(0, 40 - (row - 1) * ROW);
      const bottom = Math.min(HEIGHT - HEADER_H, 640 - (row - 1) * ROW);
      expect(painted(sheet(objects), { row }), `first row ${row}`).toEqual({
        x: HEADER_W + 100, y: HEADER_H + top, width: 40, height: bottom - top,
      });
    }
    expect(painted(sheet(objects), { row: 40 })).toBeNull();
  });

  it('paints it on both sides of a freeze line', () => {
    // Rows 1-4 are frozen and hold the top 40 px; the rest starts at row 20.
    expect(painted(sheet(leaves(leaf({}))), { row: 20, freezeRows: 4 })).toEqual({
      x: HEADER_W + 100, y: HEADER_H + 40, width: 40, height: HEIGHT - HEADER_H - 40,
    });
  });

  it('paints and fetches by the turned bounds at other angles', async () => {
    // 600 x 40 px, centred on (120, 340) and turned by 30 degrees: 190 px of
    // it stand above and below its own box.
    const flat = {
      ...ANCHOR, fromColOff: 20 * EMU_PER_PX, toColOff: 620 * EMU_PER_PX,
      fromRowOff: 320 * EMU_PER_PX, toRowOff: 360 * EMU_PER_PX,
    };
    const ws = (shape: object) => sheet({ shapeGroups: [{ ...flat, shapes: [leaf({ rot: 30, ...shape })] } as unknown as ShapeAnchor] });
    expect(painted(ws({}))).not.toBeNull();
    expect(await fetched(ws(PICTURE), 1)).toBe(true);
    expect(await fetched(ws(PICTURE), 40)).toBe(false);
  });

  async function fetched(ws: Worksheet, row: number): Promise<boolean> {
    const fetch = vi.fn(async () => new Blob([]));
    await prefetchImages(ws, new Map(), fetch, {
      width: WIDTH, height: HEIGHT, viewport: { row, col: 1, rows: 14, cols: 7 }, freezeRows: 0, freezeCols: 0,
    });
    return fetch.mock.calls.length > 0;
  }

  it('fetches a picture in a turned group while it is in view', async () => {
    const ws = sheet(leaves(...HALVES));
    for (const row of [20, 25, 30]) expect(await fetched(ws, row), `first row ${row}`).toBe(true);
    expect(await fetched(ws, 40)).toBe(false);
  });
});
