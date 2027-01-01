import { describe, expect, it } from 'vitest';
import { Canvas } from 'skia-canvas';
import { EMU_PER_PX } from '@silurus/ooxml-core';
import { hitTestXlsxElementContext, projectXlsxElementContext } from './element-context.js';
import { getGridGeometryForWorksheet, HEADER_H, HEADER_W, renderViewport } from './renderer.js';
import {
  bindInitialAnchorSizes, captureInitialAnchorSizes, resolveWorksheetAnchorRect,
} from './internal/initial-anchor-sizes.js';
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

/** Bounds of the red pixels. */
function painted(ws: Worksheet) {
  const canvas = new Canvas(WIDTH, HEIGHT);
  const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D;
  const red = new Canvas(10, 10);
  const pen = red.getContext('2d');
  pen.fillStyle = '#ff0000';
  pen.fillRect(0, 0, 10, 10);
  renderViewport(ctx, ws, STYLES, { row: 1, col: 1, rows: 20, cols: 12 }, {
    width: WIDTH, height: HEIGHT, dpr: 1, freezeRows: 0, freezeCols: 0,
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
  return { x: x0, y: y0, width: x1 - x0 + 1, height: y1 - y0 + 1 };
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
    if (type === 'shape') {
      expect(projectXlsxElementContext(ws, hit!, viewport)).toMatchObject([
        { rect: { x: AREA.x + 90, y: AREA.y - 90, width: 20, height: 200 }, rotation: 90 },
      ]);
    }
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
});
