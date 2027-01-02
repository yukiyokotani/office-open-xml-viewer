import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { Canvas } from 'skia-canvas';
import { EMU_PER_PX, type ChartModel } from '@silurus/ooxml-core';
import type { ShapeAnchor, ShapeInfo, Worksheet } from './types.js';
import { hitTestXlsxElementContext, projectXlsxElementContext } from './element-context.js';

function worksheet(): Worksheet {
  const chart = {
    chartType: 'bar',
    title: 'Revenue',
    categories: ['Q1', 'Q2'],
    series: [{ name: 'Actual', values: [10, 20] }],
  } as ChartModel;
  return {
    name: 'Sheet1',
    rows: [],
    colWidths: {},
    rowHeights: {},
    defaultColWidth: 8.43,
    defaultRowHeight: 15,
    mergeCells: [],
    freezeRows: 0,
    freezeCols: 0,
    conditionalFormats: [],
    images: [{
      fromCol: 0, fromColOff: 0, fromRow: 0, fromRowOff: 0,
      toCol: 4, toColOff: 0, toRow: 8, toRowOff: 0,
      nativeExtCx: 0, nativeExtCy: 0,
      imagePath: 'xl/media/image1.png', mimeType: 'image/png',
    }],
    shapeGroups: [],
    charts: [{
      fromCol: 0, fromColOff: 0, fromRow: 0, fromRowOff: 0,
      toCol: 4, toColOff: 0, toRow: 8, toRowOff: 0,
      chart,
    }],
  } as Worksheet;
}

const viewport = {
  width: 800,
  height: 600,
  cellScale: 1,
  viewport: { row: 1, col: 1, rows: 30, cols: 12 },
  scrollOffsetX: 0,
  scrollOffsetY: 0,
  freezeRows: 0,
  freezeCols: 0,
};

function shapeWorksheet(shape: Partial<ShapeInfo>, width = 100, height = 100): Worksheet {
  const ws = worksheet();
  ws.charts = [];
  ws.images = [];
  const group: ShapeAnchor = {
    fromCol: 0, fromColOff: 20 * EMU_PER_PX, fromRow: 0, fromRowOff: 10 * EMU_PER_PX,
    toCol: 0, toColOff: 0, toRow: 0, toRowOff: 0,
    nativeExtCx: 0, nativeExtCy: 0,
    anchorTag: 'oneCellAnchor', anchorExtCx: width * EMU_PER_PX, anchorExtCy: height * EMU_PER_PX,
    shapes: [{
      x: 0, y: 0, w: 1, h: 1, rot: 0,
      strokeColor: '#000000', strokeWidth: 8 * EMU_PER_PX,
      geom: { type: 'preset', name: 'line' },
      ...shape,
    }],
  };
  ws.shapeGroups = [group];
  return ws;
}

describe('XLSX shape hit testing', () => {
  beforeAll(() => vi.stubGlobal('OffscreenCanvas', Canvas));
  afterAll(() => vi.unstubAllGlobals());

  const hit = (ws: Worksheet, x: number, y: number) =>
    hitTestXlsxElementContext(ws, 0, { x, y }, viewport)?.elementType;

  // The anchor starts at canvas (70, 32), including the row/column headers.
  it('hits a diagonal line on its stroke and misses the empty part of its box', () => {
    const ws = shapeWorksheet({});
    expect(hit(ws, 120, 78)).toBe('shape');
    expect(hit(ws, 120, 65)).toBeUndefined();
  });

  it.each([
    { width: 100, height: 0, x: 120, y: 37, missX: 120, missY: 42 },
    { width: 0, height: 100, x: 75, y: 82, missX: 80, missY: 82 },
  ])('hits near the stroke of a $width × $height line', ({ width, height, x, y, missX, missY }) => {
    const ws = shapeWorksheet({}, width, height);
    expect(hit(ws, x, y)).toBe('shape');
    expect(hit(ws, missX, missY)).toBeUndefined();
  });

  it('applies a flip before rotation around the shape centre', () => {
    const ws = shapeWorksheet({ flipH: true, rot: 90 }, 100, 60);
    expect(hit(ws, 138, 92)).toBe('shape');
    expect(hit(ws, 102, 92)).toBeUndefined();
  });

  it('follows an adjusted bent connector even where it extends outside its box', () => {
    const ws = shapeWorksheet({ geom: { type: 'preset', name: 'bentConnector3', adj: [125000] } });
    expect(hit(ws, 195, 82)).toBe('shape');
    expect(hit(ws, 145, 82)).toBeUndefined();
  });

  it('follows a curved connector between the endpoints', () => {
    const ws = shapeWorksheet({ geom: { type: 'preset', name: 'curvedConnector2' } });
    expect(hit(ws, 139, 63)).toBe('shape');
    expect(hit(ws, 120, 82)).toBeUndefined();
  });

  it('tests a custom connector along its stroked path', () => {
    const ws = shapeWorksheet({ isConnector: true, geom: { type: 'custom', paths: [{
      w: 100, h: 100, fill: 'none', commands: [
        { op: 'moveTo', x: 0, y: 0 }, { op: 'quadBezTo', x1: 0, y1: 100, x2: 100, y2: 100 },
      ],
    }] } });
    expect(hit(ws, 95, 107)).toBe('shape');
    expect(hit(ws, 145, 57)).toBeUndefined();
  });

  it('follows the trimmed leader of a line with an open arrowhead', () => {
    const ws = shapeWorksheet({ strokeTailEnd: { type: 'arrow', w: 'lg', len: 'lg' } }, 100, 0);
    expect(hit(ws, 120, 32)).toBe('shape');
    expect(hit(ws, 168, 32)).toBe('shape');
    expect(hit(ws, 168, 100)).toBeUndefined();
  });

  it('hits the entire centreline of a dashed line', () => {
    const ws = shapeWorksheet({ strokeDashStyle: 'lgDash' }, 100, 0);
    for (let x = 71; x < 170; x++) {
      expect(hit(ws, x, 32), `centreline at x=${x}`).toBe('shape');
    }
  });

  it('scales the stroke width with zoom and keeps the hit tolerance in canvas pixels', () => {
    const ws = shapeWorksheet({}, 100, 0);
    const zoomed = { ...viewport, cellScale: 2 };
    // At 2×, the centreline is at y=64 and the stroke is 16 pixels wide.
    expect(hitTestXlsxElementContext(ws, 0, { x: 240, y: 73 }, zoomed)?.elementType).toBe('shape');
    expect(hitTestXlsxElementContext(ws, 0, { x: 240, y: 75 }, zoomed)).toBeNull();
  });

  it('still hits the interior of a filled rectangle', () => {
    const ws = shapeWorksheet({ geom: { type: 'preset', name: 'rect' }, fillColor: '#ffffff' });
    expect(hit(ws, 120, 60)).toBe('shape');
    expect(hit(ws, 175, 60)).toBeUndefined();
  });

  it.each(['line', 'straightConnector1'])('hits a %s with a fill value as easily as one without', (name) => {
    for (const fillColor of [undefined, '#ffffff']) {
      const ws = shapeWorksheet({ geom: { type: 'preset', name }, fillColor, strokeWidth: EMU_PER_PX }, 100, 0);
      const hits = [-4, -2, 0, 2, 4].map((dy) => hit(ws, 120, 32 + dy));
      expect(hits).toEqual([undefined, 'shape', 'shape', 'shape', undefined]);
    }
  });

  it('keeps the tolerance where no path shows the fill', () => {
    const closed = (fill?: string) => shapeWorksheet({
      fillColor: '#ffffff', strokeWidth: EMU_PER_PX,
      geom: { type: 'custom', paths: [{ w: 1, h: 1, ...(fill ? { fill } : {}), commands: [
        { op: 'moveTo', x: 0, y: 0 }, { op: 'lineTo', x: 1, y: 0 }, { op: 'lineTo', x: 1, y: 1 },
        { op: 'lineTo', x: 0, y: 1 }, { op: 'close' },
      ] }] } as ShapeInfo['geom'],
    });
    expect(hit(closed('none'), 120, 30)).toBe('shape');
    expect(hit(closed(), 120, 30)).toBeUndefined();
  });

  it('hits the tail of a callout far from its box', () => {
    const ws = shapeWorksheet({
      geom: { type: 'preset', name: 'wedgeRectCallout', adj: [200000, 150000] }, fillColor: '#ffffff',
    }, 40, 40);
    // Box centre (90, 52), tail tip (170, 112).
    expect(hit(ws, 166, 109)).toBe('shape');
    expect(hit(ws, 166, 60)).toBeUndefined();
  });

  // The frame spans (70, 32) to (270, 232), over the chart and the picture.
  describe.each([[0], [6]])('a frame without fill and text, with %i frozen rows and columns', (freeze) => {
    const below = () => {
      const { charts, images } = worksheet();
      return { charts: [{ ...charts[0], zOrder: 1 }], images: [{ ...images[0], zOrder: 1 }] };
    };
    const frame = (shape: Partial<ShapeInfo> = {}, drawings: Partial<Worksheet> = {}) => Object.assign(
      shapeWorksheet({ geom: { type: 'preset', name: 'rect' }, zOrder: 9, ...shape }, 200, 200), drawings);
    const hitFrame = (ws: Worksheet, x: number, y: number) => hitTestXlsxElementContext(ws, 0, { x, y }, {
      ...viewport, viewport: { ...viewport.viewport, row: freeze + 1, col: freeze + 1 },
      freezeRows: freeze, freezeCols: freeze,
    })?.elementType;

    it('leaves a click inside it to what lies below', () => {
      const { charts, images } = below();
      expect(hitFrame(frame({}, { charts }), 100, 80)).toBe('chart');
      expect(hitFrame(frame({}, { images }), 100, 80)).toBe('image');
      expect(hitFrame(frame(), 100, 80)).toBeUndefined();
      expect(hitFrame(frame({ geom: { type: 'preset', name: 'ellipse' } }, { charts }), 100, 80)).toBe('chart');
      expect(hitFrame(frame({ strokeColor: undefined }, { charts }), 100, 80)).toBe('chart');
      expect(hitFrame(frame({}, { charts }), 72, 80)).toBe('shape');
    });

    it('leaves a click where a filled shape paints nothing to what lies below', () => {
      const { charts } = below();
      const filled = (geom: unknown, shape: Partial<ShapeInfo> = {}) =>
        frame({ geom: geom as ShapeInfo['geom'], fillColor: '#ffffff', strokeColor: undefined, ...shape }, { charts });
      const at = (ws: Worksheet, x: number, y: number) => hitFrame(ws, 70 + x, 32 + y);
      for (const name of ['frame', 'donut']) {
        expect(at(filled({ type: 'preset', name }), 100, 100)).toBe('chart');
        expect(at(filled({ type: 'preset', name }), 100, 8)).toBe('shape');
      }
      expect(at(filled({ type: 'preset', name: 'ellipse' }), 8, 8)).toBe('chart');
      expect(at(filled({ type: 'preset', name: 'ellipse' }), 100, 100)).toBe('shape');
      // A turned ellipse, wide and low: its ends move up and down.
      expect(at(filled({ type: 'preset', name: 'ellipse' }, { y: 0.4, h: 0.2, rot: 90 }), 100, 20)).toBe('shape');
      expect(at(filled({ type: 'preset', name: 'ellipse' }, { y: 0.4, h: 0.2, rot: 90 }), 20, 100)).toBe('chart');
      const square = (fill?: string) => ({
        type: 'custom', paths: [{
          w: 10, h: 10, ...(fill ? { fill } : {}), commands: [
            { op: 'moveTo', x: 0, y: 0 }, { op: 'lineTo', x: 10, y: 0 }, { op: 'lineTo', x: 10, y: 10 },
            { op: 'lineTo', x: 0, y: 10 }, { op: 'close' },
          ],
        }],
      });
      expect(at(filled(square('none')), 100, 100)).toBe('chart');
      expect(at(filled(square('none'), { strokeColor: '#000000' }), 1, 100)).toBe('shape');
      expect(at(filled(square()), 100, 100)).toBe('shape');
    });

    it('is hit inside once it has a fill, text or a picture', () => {
      const run = { type: 'text', text: 'Note' };
      const text = (value: string) => ({ paragraphs: [{ runs: [{ ...run, text: value }] }] }) as unknown as ShapeInfo['text'];
      const { charts } = below();
      expect(hitFrame(frame({ fillColor: '#ffffff' }, { charts }), 100, 80)).toBe('shape');
      expect(hitFrame(frame({ text: text('Note') }, { charts }), 100, 80)).toBe('shape');
      expect(hitFrame(frame({ text: text(' ') }, { charts }), 100, 80)).toBe('chart');
      expect(hitFrame(frame({
        geom: { type: 'image', imagePath: 'a.png', mimeType: 'image/png' } as ShapeInfo['geom'],
      }, { charts }), 100, 80)).toBe('shape');
    });
  });
});

it('uses the connector box when a scratch canvas is unavailable', async () => {
  vi.resetModules();
  vi.stubGlobal('OffscreenCanvas', undefined);
  vi.stubGlobal('document', undefined);
  try {
    const { hitTestXlsxElementContext: hitWithoutCanvas } = await import('./element-context.js');
    const ws = shapeWorksheet({});
    expect(hitWithoutCanvas(ws, 0, { x: 120, y: 65 }, viewport)?.elementType).toBe('shape');
    expect(hitWithoutCanvas(ws, 0, { x: 175, y: 65 }, viewport)).toBeNull();
  } finally {
    vi.unstubAllGlobals();
  }
});

describe('hitTestXlsxElementContext', () => {
  it('returns the topmost chart with bounded AI-readable data', () => {
    expect(hitTestXlsxElementContext(worksheet(), 0, { x: 100, y: 80 }, viewport)).toMatchObject({
      format: 'xlsx',
      kind: 'element',
      sheetIndex: 0,
      sheetName: 'Sheet1',
      elementType: 'chart',
      elementIndex: 0,
      seriesCount: 1,
      text: 'Chart type: bar\nTitle: Revenue\nCategories: Q1, Q2\nSeries Actual: 10, 20',
      anchor: {
        from: { row: 1, col: 1 },
        to: { row: 9, col: 5 },
      },
    });
  });

  it('falls through to an image and ignores the clipped/header area', () => {
    const ws = worksheet();
    ws.charts = [];
    expect(hitTestXlsxElementContext(ws, 0, { x: 100, y: 80 }, viewport)).toMatchObject({
      elementType: 'image',
      mimeType: 'image/png',
    });
    expect(hitTestXlsxElementContext(ws, 0, { x: 20, y: 10 }, viewport)).toBeNull();
  });

  // The picture, the chart and the shape cover the point (100, 80) in the
  // pane that freezes it as in the one that scrolls.
  it.each([
    [['image', 'shape', 'chart'], 'chart'],
    [['shape', 'chart', 'image'], 'image'],
    [['chart', 'image', 'shape'], 'shape'],
    [['shape', 'image'], 'image'],
    [['chart', 'shape'], 'shape'],
    [['chart', undefined, 'image'], 'shape'],
  ] as const)('returns the drawing painted last of %j', (order, top) => {
    const ws = shapeWorksheet({ geom: { type: 'preset', name: 'rect' }, fillColor: '#ffffff' }, 200, 200);
    const all = worksheet();
    const zOrder = (kind: 'image' | 'shape' | 'chart') => order.indexOf(kind as never) + 1 || undefined;
    if (order.includes('image' as never)) ws.images = [{ ...all.images[0], zOrder: zOrder('image') }];
    if (order.includes('chart' as never)) ws.charts = [{ ...all.charts[0], zOrder: zOrder('chart') }];
    ws.shapeGroups![0].shapes[0].zOrder = zOrder('shape');
    for (const freeze of [0, 6]) {
      expect(hitTestXlsxElementContext(ws, 0, { x: 100, y: 80 }, {
        ...viewport, viewport: { ...viewport.viewport, row: freeze + 1, col: freeze + 1 },
        freezeRows: freeze, freezeCols: freeze,
      })?.elementType).toBe(top);
    }
  });

  it('returns the shape painted last of two groups', () => {
    const ws = shapeWorksheet(
      { geom: { type: 'preset', name: 'rect' }, fillColor: '#ffffff', zOrder: 2 }, 200, 200);
    ws.shapeGroups!.push({ ...ws.shapeGroups![0], shapes: [{ ...ws.shapeGroups![0].shapes[0], zOrder: 1 }] });
    expect(hitTestXlsxElementContext(ws, 0, { x: 100, y: 80 }, viewport)).toMatchObject({ elementIndex: 0 });
  });

  it('hit-tests the rotated picture footprint rather than its unrotated box', () => {
    const ws = worksheet();
    ws.charts = [];
    ws.images[0].rotation = 90;
    expect(hitTestXlsxElementContext(ws, 0, { x: 180, y: 180 }, viewport))
      .toMatchObject({ elementType: 'image' });
    expect(hitTestXlsxElementContext(ws, 0, { x: 60, y: 80 }, viewport)).toBeNull();
  });

  it('does no worksheet-cell scan during an object hit', () => {
    const ws = worksheet();
    Object.defineProperty(ws, 'rows', {
      get(): never { throw new Error('cell rows must not be read'); },
    });
    expect(hitTestXlsxElementContext(ws, 0, { x: 100, y: 80 }, viewport)?.elementType)
      .toBe('chart');
  });

  it('projects retained chart focus into the clipped viewport without scanning cells', () => {
    const ws = worksheet();
    const context = hitTestXlsxElementContext(ws, 0, { x: 100, y: 80 }, viewport)!;
    const [projection] = projectXlsxElementContext(ws, context, viewport);

    expect(projection).toMatchObject({
      clip: { x: 50, y: 22, width: 750, height: 578 },
      rect: { x: 50, y: 22 },
      rotation: 0,
    });
    expect(projection.rect.width).toBeGreaterThan(0);
    expect(projection.rect.height).toBeGreaterThan(0);
  });
});
