import { beforeAll, describe, expect, it } from 'vitest';
import { Canvas } from 'skia-canvas';
import { EMU_PER_PX, ensureClassicChartRenderer, type ChartModel } from '@silurus/ooxml-core';
import { hitTestXlsxElementContext, projectXlsxElementContext } from './element-context.js';
import { HEADER_H, HEADER_W, renderViewport } from './renderer.js';
import type { Styles, Worksheet } from './types.js';

// These tests call synchronous paint internals directly; production paint
// entries await the lazily loaded chart renderer first.
beforeAll(() => ensureClassicChartRenderer());

const WIDTH = 600;
const HEIGHT = 400;
const COL = 50;
const ROW = 20;
const FREEZE_COLS = 3;
const FREEZE_ROWS = 5;
/** Canvas position of the freeze lines at 100 % zoom. */
const LINE_X = HEADER_W + FREEZE_COLS * COL;
const LINE_Y = HEADER_H + FREEZE_ROWS * ROW;

const STYLES: Styles = {
  fonts: [{ bold: false, italic: false, underline: false, strike: false, size: 11, color: null, name: null }],
  fills: [],
  borders: [],
  cellXfs: [{ fontId: 0, fillId: 0, borderId: 0, numFmtId: 0 } as Styles['cellXfs'][number]],
  numFmts: [],
  dxfs: [],
};

/** A picture whose colour differs at every position, so a shifted, scaled or
 * repeated part cannot look like the correct one. */
const PICTURE = (() => {
  const canvas = new Canvas(250, 160);
  const ctx = canvas.getContext('2d');
  for (let x = 0; x < 250; x += 10) {
    for (let y = 0; y < 160; y += 10) {
      ctx.fillStyle = `rgb(${x}, ${y + 60}, ${(x * 7 + y * 3) % 200})`;
      ctx.fillRect(x, y, 10, 10);
    }
  }
  return canvas;
})();

/** Columns 50 px and rows 20 px at 100 % zoom. */
function sheet(overrides: Partial<Worksheet>): Worksheet {
  return {
    name: 'Sheet1',
    rows: [],
    colWidths: {},
    rowHeights: {},
    // The stored width in digits of 7 px, padding included.
    defaultColWidth: COL / 7,
    defaultRowHeight: 15,
    mergeCells: [],
    freezeRows: FREEZE_ROWS,
    freezeCols: FREEZE_COLS,
    conditionalFormats: [],
    showGridlines: false,
    images: [],
    charts: [],
    shapeGroups: [],
    ...overrides,
  } as unknown as Worksheet;
}

/** 250 × 160 px across both freeze lines, from B2 to F9. */
const ACROSS = {
  fromCol: 1, fromColOff: 0, fromRow: 1, fromRowOff: 0,
  toCol: 6, toColOff: 0, toRow: 9, toRowOff: 0,
};
const picture = (extra: object = {}) => ({
  ...ACROSS, nativeExtCx: 250 * EMU_PER_PX, nativeExtCy: 160 * EMU_PER_PX,
  imagePath: 'xl/media/image1.png', mimeType: 'image/png', ...extra,
}) as unknown as Worksheet['images'][number];

interface View { row?: number; col?: number; scale?: number; dpr?: number; panes?: boolean }

function render(worksheet: Worksheet, view: View = {}): (x: number, y: number) => number[] {
  const { scale = 1, dpr = 1, panes = true } = view;
  const canvas = new Canvas(WIDTH * dpr, HEIGHT * dpr);
  const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D;
  ctx.scale(dpr, dpr);
  renderViewport(
    ctx, worksheet, STYLES,
    { row: view.row ?? (panes ? FREEZE_ROWS + 1 : 1), col: view.col ?? (panes ? FREEZE_COLS + 1 : 1), rows: 60, cols: 40 },
    {
      dpr, cellScale: scale, authoritativeMdw: 7,
      freezeRows: panes ? FREEZE_ROWS : 0, freezeCols: panes ? FREEZE_COLS : 0,
      loadedImages: new Map([['xl/media/image1.png', PICTURE as unknown as CanvasImageSource]]),
    },
  );
  const { data } = ctx.getImageData(0, 0, WIDTH * dpr, HEIGHT * dpr);
  return (x, y) => {
    const at = (Math.floor(y * dpr) * WIDTH * dpr + Math.floor(x * dpr)) * 4;
    return [...data.slice(at, at + 3)];
  };
}

const WHITE = [255, 255, 255];

const CHART = {
  chartType: 'clusteredBar', title: null, categories: ['A', 'B'],
  series: [{ name: 'S', values: [1, 2], color: '336699' }],
  showDataLabels: false, chartBg: 'ABCDEF', subtotalIndices: [], showLegend: false,
} as unknown as ChartModel;

/** From A4 to C5, two pixels short of the freeze lines. */
const IN_CORNER = {
  fromCol: 0, fromColOff: 20 * EMU_PER_PX, fromRow: 3, fromRowOff: 0,
  toCol: 2, toColOff: 48 * EMU_PER_PX, toRow: 4, toRowOff: 18 * EMU_PER_PX,
};
const shape = (extra: object, anchor: object): Partial<Worksheet> => ({
  shapeGroups: [{
    ...anchor, nativeExtCx: 0, nativeExtCy: 0,
    shapes: [{
      x: 0, y: 0, w: 1, h: 1, rot: 0, fillColor: '#CC5500',
      strokeColor: '#003300', strokeWidth: 4 * EMU_PER_PX, ...extra,
    }],
  }] as unknown as Worksheet['shapeGroups'],
});

const DRAWINGS: Record<string, Partial<Worksheet>> = {
  picture: { images: [picture()] },
  // A part painted twice would be darker.
  'translucent picture': { images: [picture({ alpha: 0.5 })] },
  'rotated picture': { images: [picture({ rotation: 30 })] },
  // Level and upright edges: skia shades a curve or a slope differently under
  // another clip.
  shape: shape({ geom: { type: 'preset', name: 'rect' } }, ACROSS),
  // The box lies in the frozen rows and columns; the turned shape, the path
  // and the tail of the callout (adj1, adj2: 1/100000 of the box from its centre)
  // leave it.
  'turned shape': shape({ rot: 90, geom: { type: 'preset', name: 'rect' } }, IN_CORNER),
  'custom path': shape({
    geom: {
      type: 'custom',
      paths: [{ w: 100, h: 100, commands: [
        { op: 'moveTo', x: 0, y: 0 }, { op: 'lineTo', x: 180, y: 0 }, { op: 'lineTo', x: 180, y: 400 },
        { op: 'lineTo', x: 100, y: 400 }, { op: 'lineTo', x: 100, y: 100 }, { op: 'lineTo', x: 0, y: 100 }, { op: 'close' },
      ] }],
    },
  }, IN_CORNER),
  // An OpenDocument shape: without an outline its fill is all it paints.
  'callout filled with a picture': shape({
    strokeColor: undefined, strokeWidth: 0,
    fill: { fillType: 'image', imagePath: 'xl/media/image1.png', mimeType: 'image/png', layout: 'tile', align: [0, 0], offset: [0, 0] },
    geom: { type: 'preset', name: 'wedgeRectCallout', adj: [200000, 180000] },
  }, IN_CORNER),
  callout: shape({ geom: { type: 'preset', name: 'wedgeRectCallout', adj: [200000, 180000] } }, IN_CORNER),
  chart: { charts: [{ ...ACROSS, chart: CHART }] as unknown as Worksheet['charts'] },
  slicer: {
    slicers: [{
      ...ACROSS, caption: 'Size', items: [{ name: 'A4', selected: true }, { name: 'A5', selected: false }],
    }] as unknown as Worksheet['slicers'],
  },
};

/** Drawings with slanted edges. Skia shades the pixels of a slanted edge
 * differently under another clip, and by how much depends on the platform. */
const SLANTED = new Set(['rotated picture', 'callout', 'callout filled with a picture']);

/** Whether `value` is a shade between the colours that meet at a pixel. Inside
 * an area of one colour only that colour passes. */
function isEdgeShade(image: (x: number, y: number) => number[], x: number, y: number, value: number[]): boolean {
  const around = [-1, 0, 1].flatMap((dy) => [-1, 0, 1].map((dx) => image(x + dx, y + dy)));
  return value.every((channel, i) => {
    const shades = around.map((colour) => colour[i]);
    return channel >= Math.min(...shades) - 2 && channel <= Math.max(...shades) + 2;
  });
}

describe('drawings in frozen panes', () => {
  // At its origin a sheet with frozen panes shows what it shows without them.
  it.each(
    Object.keys(DRAWINGS).flatMap((kind) => [
      { kind, rightToLeft: false, scale: 1, dpr: 1 },
      { kind, rightToLeft: true, scale: 0.85, dpr: 2 },
    ]),
  )('joins a $kind at the freeze lines (rtl $rightToLeft, zoom $scale, dpr $dpr)', ({ kind, rightToLeft, scale, dpr }) => {
    const worksheet = sheet({ ...DRAWINGS[kind], rightToLeft });
    const frozen = render(worksheet, { scale, dpr });
    const plain = render(worksheet, { scale, dpr, panes: false });
    const headerW = Math.round(HEADER_W * scale);
    const headerH = Math.round(HEADER_H * scale);
    const line = headerW + FREEZE_COLS * Math.round(COL * scale);
    const lineX = rightToLeft ? WIDTH - line : line;
    const lineY = headerH + FREEZE_ROWS * Math.round(ROW * scale);
    let painted = 0;
    const different: string[] = [];
    for (let y = headerH + 1; y < HEIGHT; y++) {
      if (Math.abs(y - lineY) <= 1) continue;
      for (let x = rightToLeft ? 0 : headerW + 1; x < (rightToLeft ? WIDTH - headerW - 1 : WIDTH); x++) {
        if (Math.abs(x - lineX) <= 1) continue;
        const expected = plain(x, y);
        if (expected.some((value) => value !== 255)) painted++;
        const actual = frozen(x, y);
        if (actual.every((value, channel) => Math.abs(value - expected[channel]) <= 2)) continue;
        if (SLANTED.has(kind) && isEdgeShade(plain, x, y, actual)) continue;
        different.push(`${x},${y}`);
      }
    }
    expect(painted).toBeGreaterThan(2000);
    expect(different).toEqual([]);
  });

  it('keeps the frozen part in place and scrolls the rest', () => {
    const worksheet = sheet(DRAWINGS.picture);
    const origin = render(worksheet);
    // Three rows down and one column right of the origin.
    const scrolled = render(worksheet, { row: FREEZE_ROWS + 4, col: FREEZE_COLS + 2 });
    const corner = [LINE_X - 25, LINE_Y - 15] as const;
    expect(origin(...corner)).not.toEqual(WHITE);
    expect(scrolled(...corner)).toEqual(origin(...corner));
    // The frozen rows scroll across only, the frozen columns down only.
    expect(scrolled(LINE_X + 15, LINE_Y - 15)).toEqual(origin(LINE_X + 15 + COL, LINE_Y - 15));
    expect(scrolled(LINE_X - 25, LINE_Y + 5)).toEqual(origin(LINE_X - 25, LINE_Y + 5 + 3 * ROW));
    expect(scrolled(LINE_X + 15, LINE_Y + 5)).toEqual(origin(LINE_X + 15 + COL, LINE_Y + 5 + 3 * ROW));
    // The picture ends in column F and row 9.
    expect(scrolled(LINE_X + 2 * COL + 5, LINE_Y - 15)).toEqual(WHITE);
    expect(scrolled(LINE_X - 25, LINE_Y + ROW + 5)).toEqual(WHITE);
  });

  // A chart is the costliest drawing, and a chart right below a frozen header
  // is common: the panes it only touches must not paint it.
  it('paints a chart that begins at the freeze lines once', () => {
    const anchor = {
      fromCol: FREEZE_COLS, fromColOff: 0, fromRow: FREEZE_ROWS, fromRowOff: 0,
      toCol: FREEZE_COLS + 4, toColOff: 0, toRow: FREEZE_ROWS + 6, toRowOff: 0,
    };
    let backgrounds = 0;
    const canvas = new Canvas(WIDTH, HEIGHT);
    const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D;
    const fillRect = ctx.fillRect.bind(ctx);
    ctx.fillRect = (...rect) => {
      if (String(ctx.fillStyle).toLowerCase() === '#abcdef') backgrounds++;
      fillRect(...rect);
    };
    renderViewport(
      ctx, sheet({ charts: [{ ...anchor, chart: CHART }] as unknown as Worksheet['charts'] }), STYLES,
      { row: FREEZE_ROWS + 1, col: FREEZE_COLS + 1, rows: 60, cols: 40 },
      { authoritativeMdw: 7, freezeRows: FREEZE_ROWS, freezeCols: FREEZE_COLS },
    );
    expect(backgrounds).toBe(1);
  });

  it('shows a picture in frozen rows without frozen columns', () => {
    const worksheet = sheet({ ...DRAWINGS.picture, freezeCols: 0 });
    const canvas = new Canvas(WIDTH, HEIGHT);
    const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D;
    renderViewport(ctx, worksheet, STYLES, { row: 40, col: 1, rows: 60, cols: 40 }, {
      authoritativeMdw: 7, freezeRows: FREEZE_ROWS, freezeCols: 0,
      loadedImages: new Map([['xl/media/image1.png', PICTURE as unknown as CanvasImageSource]]),
    });
    const at = (x: number, y: number) => [...ctx.getImageData(x, y, 1, 1).data.slice(0, 3)];
    expect(at(HEADER_W + COL + 5, HEADER_H + ROW + 5)).toEqual([0, 60, 0]);
    expect(at(HEADER_W + COL + 5, LINE_Y + 5)).toEqual(WHITE);
  });

  it('hits a drawing where its pane paints it, and outlines it once per pane', () => {
    const worksheet = sheet(DRAWINGS.picture);
    const viewport = {
      width: WIDTH, height: HEIGHT, cellScale: 1,
      viewport: { row: FREEZE_ROWS + 4, col: FREEZE_COLS + 2, rows: 60, cols: 40 },
      scrollOffsetX: 0, scrollOffsetY: 0, freezeRows: FREEZE_ROWS, freezeCols: FREEZE_COLS,
    };
    // The renderer above fixes the digit width of this worksheet's grid.
    render(worksheet);
    const hit = (x: number, y: number) => hitTestXlsxElementContext(worksheet, 0, { x, y }, viewport);
    const context = hit(LINE_X - 25, LINE_Y - 15);
    expect(context).toMatchObject({ elementType: 'image', elementIndex: 0 });
    expect(hit(LINE_X + 15, LINE_Y - 15)?.elementType).toBe('image');
    expect(hit(LINE_X - 25, LINE_Y + 5)?.elementType).toBe('image');
    expect(hit(LINE_X + 15, LINE_Y + 5)?.elementType).toBe('image');
    // Column F has scrolled to the freeze line; row 9 too.
    expect(hit(LINE_X + 2 * COL + 5, LINE_Y - 15)).toBeNull();
    expect(hit(LINE_X - 25, LINE_Y + ROW + 5)).toBeNull();

    const outlines = projectXlsxElementContext(worksheet, context!, viewport);
    const [w, h] = [FREEZE_COLS * COL, FREEZE_ROWS * ROW];
    expect(outlines.map(({ rect, clip }) => [rect.x, rect.y, clip.x, clip.y, clip.width, clip.height])).toEqual([
      [HEADER_W + COL, HEADER_H + ROW, HEADER_W, HEADER_H, w, h],
      [HEADER_W, HEADER_H + ROW, LINE_X, HEADER_H, WIDTH - LINE_X, h],
      [HEADER_W + COL, HEADER_H - 2 * ROW, HEADER_W, LINE_Y, w, HEIGHT - LINE_Y],
      [HEADER_W, HEADER_H - 2 * ROW, LINE_X, LINE_Y, WIDTH - LINE_X, HEIGHT - LINE_Y],
    ]);
  });

  it('hits and outlines the part of a turned shape that leaves its box', () => {
    const worksheet = sheet(DRAWINGS['turned shape']);
    render(worksheet);
    const viewport = {
      width: WIDTH, height: HEIGHT, cellScale: 1,
      viewport: { row: FREEZE_ROWS + 1, col: FREEZE_COLS + 1, rows: 60, cols: 40 },
      scrollOffsetX: 0, scrollOffsetY: 0, freezeRows: FREEZE_ROWS, freezeCols: FREEZE_COLS,
    };
    // The box is 128 x 38 px about (134, 101); turned, it ends at y = 165.
    const context = hitTestXlsxElementContext(worksheet, 0, { x: 134, y: 150 }, viewport);
    expect(context).toMatchObject({ elementType: 'shape', shapeIndex: 0 });
    expect(projectXlsxElementContext(worksheet, context!, viewport).map(({ clip }) => clip.y))
      .toEqual([HEADER_H, LINE_Y]);
  });
});
