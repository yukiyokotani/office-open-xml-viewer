import { describe, expect, it } from 'vitest';
import { wordCompoundBorderLinesPt } from '../layout/paragraph-border-adjacency.js';
import type { BorderSegment, TextDecorationLayout } from '../layout/types.js';
import type {
  CanvasPaintContext,
  PaintCanvas2D,
} from './types.js';
import { paintParagraphBorders, paintStrokeSegment } from './canvas-border.js';

function recordingContext(operations: unknown[]): PaintCanvas2D {
  return {
    globalAlpha: 1,
    fillStyle: '',
    strokeStyle: '',
    lineWidth: 1,
    font: '',
    textAlign: 'left',
    textBaseline: 'alphabetic',
    direction: 'ltr',
    letterSpacing: '0px',
    fontKerning: 'auto',
    fillRect(x, y, width, height) { operations.push(['fillRect', x, y, width, height]); },
    strokeRect() {},
    setLineDash(pattern) { operations.push(['dash', pattern]); },
    fillText() {},
    strokeText() {},
    lineJoin: 'miter',
    translate() {},
    rotate() {},
    scale() {},
    transform() {},
    drawImage() {},
    save() { operations.push(['save']); },
    restore() { operations.push(['restore']); },
    beginPath() {},
    rect() {},
    clip() {},
    moveTo() {},
    lineTo() {},
    stroke() { operations.push(['stroke', this.lineWidth]); },
    fill() {},
  };
}

const dashedSegment = (widthPt: number, dashPatternPt: readonly number[]): BorderSegment => ({
  edge: 'top',
  from: { xPt: 0, yPt: 4 },
  to: { xPt: 100, yPt: 4 },
  color: '#000000',
  widthPt,
  authoredStyle: 'dashed',
  style: 'dashed',
  dashPatternPt,
});

describe('retained Canvas border paint', () => {
  it('recomputes authored dash cadence when a minimum CSS width clamps a hairline', () => {
    const operations: unknown[] = [];
    const context: CanvasPaintContext = {
      ctx: recordingContext(operations),
      scale: 1,
      dpr: 1,
      resources: { paint() {} },
    };

    paintStrokeSegment(dashedSegment(0.25, [0.75, 0.5]), context, 0.5);

    expect(operations).toContainEqual(['dash', [1.5, 1]]);
    expect(operations).toContainEqual(['stroke', 0.5]);
  });

  it('keeps the retained dash cadence when the authored width exceeds the minimum', () => {
    const operations: unknown[] = [];
    const context: CanvasPaintContext = {
      ctx: recordingContext(operations),
      scale: 1,
      dpr: 1,
      resources: { paint() {} },
    };

    paintStrokeSegment(dashedSegment(1, [3, 2]), context, 0.5);

    expect(operations).toContainEqual(['dash', [3, 2]]);
    expect(operations).toContainEqual(['stroke', 1]);
  });

  it('bounds retained wavy paths with a bevel join instead of an unretained miter', () => {
    const operations: unknown[] = [];
    const ctx = recordingContext(operations);
    Object.defineProperty(ctx, 'lineJoin', {
      configurable: true,
      get: () => 'miter',
      set: (value) => operations.push(['lineJoin', value]),
    });
    const context: CanvasPaintContext = {
      ctx,
      scale: 1,
      dpr: 1,
      resources: { paint() {} },
    };
    const wavy: TextDecorationLayout = {
      kind: 'underline',
      from: { xPt: 0, yPt: 10 },
      to: { xPt: 8, yPt: 10 },
      color: '#000000',
      widthPt: 2,
      style: 'wavy',
      path: [
        { xPt: 0, yPt: 9 },
        { xPt: 2, yPt: 11 },
        { xPt: 4, yPt: 9 },
      ],
    };

    paintStrokeSegment(wavy, context);

    expect(operations).toContainEqual(['lineJoin', 'bevel']);
    expect(operations).toContainEqual(['save']);
    expect(operations).toContainEqual(['stroke', 2]);
    expect(operations).toContainEqual(['restore']);
    const operationIndex = (expected: unknown): number => operations.findIndex(
      (operation) => JSON.stringify(operation) === JSON.stringify(expected),
    );
    expect(operationIndex(['save']))
      .toBeLessThan(operationIndex(['lineJoin', 'bevel']));
    expect(operationIndex(['lineJoin', 'bevel']))
      .toBeLessThan(operationIndex(['stroke', 2]));
    expect(operationIndex(['stroke', 2]))
      .toBeLessThan(operationIndex(['restore']));
  });

  it('does not override the join for a two-point wavy segment', () => {
    const operations: unknown[] = [];
    const ctx = recordingContext(operations);
    Object.defineProperty(ctx, 'lineJoin', {
      configurable: true,
      get: () => 'miter',
      set: (value) => operations.push(['lineJoin', value]),
    });
    const context: CanvasPaintContext = {
      ctx,
      scale: 1,
      dpr: 1,
      resources: { paint() {} },
    };

    paintStrokeSegment({
      kind: 'underline',
      from: { xPt: 0, yPt: 10 },
      to: { xPt: 8, yPt: 10 },
      color: '#000000',
      widthPt: 2,
      style: 'wavy',
      path: [{ xPt: 0, yPt: 9 }, { xPt: 8, yPt: 11 }],
    }, context);

    expect(operations).not.toContainEqual(['lineJoin', 'bevel']);
    expect(operations).not.toContainEqual(['save']);
    expect(operations).not.toContainEqual(['restore']);
  });

  it('paints thin-thick compound borders as distinct unequal rails', () => {
    const operations: unknown[] = [];
    const context: CanvasPaintContext = {
      ctx: recordingContext(operations),
      scale: 1,
      dpr: 4,
      resources: { paint() {} },
    };

    paintStrokeSegment({
      edge: 'top', from: { xPt: 0, yPt: 10 }, to: { xPt: 100, yPt: 10 },
      color: '#000000', widthPt: 3, authoredStyle: 'thinThickSmallGap',
      style: 'compound', dashPatternPt: [],
    }, context);

    const fills = operations.filter((operation) =>
      Array.isArray(operation) && operation[0] === 'fillRect') as unknown[][];
    expect(fills).toHaveLength(2);
    expect(fills[0]?.[4]).toBeLessThan(fills[1]?.[4] as number);
    expect(operations).not.toContainEqual(['stroke', 3]);
  });
});

describe('compound paragraph borders (WORD_COMPOUND_BORDER_LINES)', () => {
  // docx-082: offsets and heights of the lines, from the top of the band.
  it.each([
    ['thinThickSmallGap', 3, 4.5, [[0, 3], [3.75, 0.75]]],
    ['thickThinMediumGap', 1.5, 3, [[0, 0.75], [1.5, 1.5]]],
    ['thinThickMediumGap', 3, 6, [[0, 3], [4.5, 1.5]]],
    ['thickThinLargeGap', 3, 5.25, [[0, 0.75], [3.75, 1.5]]],
    ['thinThickThinLargeGap', 0.5, 4, [[0, 0.75], [1.25, 1.5], [3.25, 0.75]]],
    ['thinThickThinSmallGap', 1.5, 4.5, [[0, 0.75], [1.5, 1.5], [3.75, 0.75]]],
  ] as const)('paints %s of %dpt as Word does', (authoredStyle, widthPt, paragraphBandPt, lines) => {
    for (const edge of ['top', 'between', 'bottom'] as const) {
      const operations: unknown[] = [];
      paintParagraphBorders([{
        edge, from: { xPt: 0, yPt: 10 }, to: { xPt: 100, yPt: 10 },
        color: '#000000', widthPt, paragraphBandPt, authoredStyle, style: 'compound', dashPatternPt: [],
        compoundLinesPt: wordCompoundBorderLinesPt(authoredStyle, widthPt),
      }], { ctx: recordingContext(operations), scale: 1, dpr: 4, resources: { paint() {} } });
      const fills = operations.filter((operation): operation is ['fillRect', ...number[]] =>
        Array.isArray(operation) && operation[0] === 'fillRect');
      const top = Math.min(...fills.map((fill) => fill[2]!));
      expect(fills.map((fill) => [fill[2]! - top, fill[4]])).toEqual(lines);
      expect(Math.abs(top - (10 - paragraphBandPt / 2))).toBeLessThanOrEqual(0.25);
    }
  });
});

describe('compound lines on a page scaled to whole CSS pixels', () => {
  it('rounds a 1.5 pt line to two pixels where the scale leaves it a little short', () => {
    // A4, 595.32 pt wide, on a page of 595 px: 1.4993 px.
    const scale = 595 / 595.32;
    const operations: unknown[] = [];
    paintParagraphBorders([{
      edge: 'top', from: { xPt: 0, yPt: 10 }, to: { xPt: 100, yPt: 10 }, color: '#000000', widthPt: 3,
      paragraphBandPt: 9, authoredStyle: 'thinThickThinLargeGap', style: 'compound', dashPatternPt: [],
      compoundLinesPt: wordCompoundBorderLinesPt('thinThickThinLargeGap', 3),
    }], { ctx: recordingContext(operations), scale, dpr: 1, resources: { paint() {} } });
    const heights = operations.flatMap((operation) =>
      Array.isArray(operation) && operation[0] === 'fillRect' ? [Math.round(operation[4] * scale * 1e6) / 1e6] : []);
    expect(heights).toEqual([1, 2, 1]);
  });
});

describe('paragraph wave borders (WORD_PARAGRAPH_BORDER_FLOW_RESERVATION)', () => {
  const tracePoints = (segment: BorderSegment, surface?: {
    width: number; height: number; transform: DOMMatrix2DInit;
  }) => {
    const points: Array<readonly [number, number]> = [];
    const widths: number[] = [];
    const ctx = recordingContext([]);
    ctx.moveTo = (x: number, y: number) => { points.push([x, y]); };
    ctx.lineTo = (x: number, y: number) => {
      if (points.length > 4096) throw new Error('Wave exceeded its path budget');
      points.push([x, y]);
    };
    if (surface) Object.assign(ctx, { canvas: surface, getTransform: () => surface.transform });
    ctx.stroke = function stroke() { widths.push(this.lineWidth); };
    paintStrokeSegment(segment, { ctx, scale: 1, dpr: 1, resources: { paint() {} } });
    return { points, widths };
  };
  const waveSegment = (from: { xPt: number; yPt: number }, to: { xPt: number; yPt: number },
    authoredStyle: 'wave' | 'doubleWave', widthPt: number, bandPt: number): BorderSegment => ({
    edge: from.yPt === to.yPt ? 'top' : 'left', from, to, color: '#000000', widthPt, authoredStyle, style: 'wavy',
    wave: { bandPt, rows: authoredStyle === 'wave' ? 1 : 2, hairlinePt: 0.375 },
  });

  it('fills the band with one hairline zigzag whatever the authored width', () => {
    for (const widthPt of [0.25, 6]) {
      const { points, widths } = tracePoints(waveSegment({ xPt: 0, yPt: 10 }, { xPt: 13, yPt: 10 }, 'wave', widthPt, 3));
      expect(widths).toEqual([0.375]);
      // A 3pt band about y = 10: vertices on its outer sides less half the
      // hairline, one band height apart, the last cut at the segment end.
      expect(points.map(([x]) => x)).toEqual([0, 3, 6, 9, 12, 13]);
      expect(points.map(([, y]) => y)).toEqual([8.6875, 11.3125, 8.6875, 11.3125, 8.6875, 8.6875 + 2.625 / 3]);
    }
  });

  it('stacks two zigzags in a double wave band and follows a vertical edge', () => {
    const { points } = tracePoints(waveSegment({ xPt: 20, yPt: 0 }, { xPt: 20, yPt: 5.25 }, 'doubleWave', 0.5, 5.25));
    const across = points.map(([x]) => x);
    expect(Math.min(...across) - 0.1875).toBeCloseTo(20 - 2.625, 10);
    expect(Math.max(...across) + 0.1875).toBeCloseTo(20 + 2.625, 10);
    // Each row is half the band: the outer row spans the left half only.
    expect(across.slice(0, 3)).toEqual([20 - 2.625 + 0.1875, 20 - 0.1875, 20 - 2.625 + 0.1875].map((x) => x));
    expect(points.map(([, y]) => y).slice(0, 3)).toEqual([0, 2.625, 5.25]);
  });

  it.each([-1e12, -1e17])('clips a wave starting at %spt on a rotated surface without restarting its phase', (startPt) => {
    const { points } = tracePoints(
      waveSegment({ xPt: startPt, yPt: 10 }, { xPt: 20, yPt: 10 }, 'wave', 1, 3),
      { width: 100, height: 32, transform: { a: 0, b: 2, c: -2, d: 0, e: 50, f: 0 } },
    );
    expect(points.length).toBeLessThan(12);
    // The device y range 0..32 maps to local x = 0..16. The original
    // origin puts valleys at x = 2, 8 and 14 and peaks at x = 5 and 11.
    expect(points).toEqual(expect.arrayContaining([[2, 8.6875], [5, 11.3125], [14, 8.6875]]));
  });

  it('falls back to one hairline when the visible double wave exceeds the vertex budget', () => {
    const { points, widths } = tracePoints(
      waveSegment({ xPt: 0, yPt: 10 }, { xPt: 1e12, yPt: 10 }, 'doubleWave', 1, 5.25),
      { width: 20000, height: 32, transform: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } },
    );
    expect(widths).toEqual([0.375]);
    expect(points).toHaveLength(2);
    expect(points[0]).toEqual([0, 10]);
    expect(points[1]![0]).toBeGreaterThanOrEqual(20000);
    expect(points[1]![0]).toBeLessThan(20010);
    expect(points[1]![1]).toBe(10);
  });
});

describe('paragraph double and compound rails fill the reserved band (#2406)', () => {
  const context = (operations: unknown[], dpr = 1, scale = 1): CanvasPaintContext => ({
    ctx: recordingContext(operations),
    scale,
    dpr,
    resources: { paint() {} },
  });
  const fills = (operations: unknown[]) => operations.filter((operation) =>
    Array.isArray(operation) && operation[0] === 'fillRect') as number[][];
  const edge = (
    side: NonNullable<BorderSegment['edge']>,
    from: [number, number],
    to: [number, number],
    widthPt: number,
    authoredStyle = 'double',
    bandPt?: number,
  ): BorderSegment => ({
    edge: side,
    from: { xPt: from[0], yPt: from[1] },
    to: { xPt: to[0], yPt: to[1] },
    color: '#000000',
    widthPt,
    authoredStyle,
    style: authoredStyle === 'double' ? 'double' : authoredStyle === 'single' ? 'solid' : 'compound',
    dashPatternPt: [],
    ...(bandPt !== undefined ? { paragraphBandPt: bandPt, compoundLinesPt: wordCompoundBorderLinesPt(authoredStyle, widthPt) } : {}),
  });
  // A double box of w:sz 24 (w = 3 pt) on the box 0..100: every side paints
  // a 3w = 9 pt band. Flow reserves the top and bottom bands (centred at y 10
  // and y 50); the side bands lie outside x 0 and x 100 and run from the
  // outer edge of the top band to the outer edge of the bottom band.
  const doubleBox = (): BorderSegment[] => [
    edge('top', [0, 10], [100, 10], 3, 'double', 9),
    edge('right', [104.5, 5.5], [104.5, 54.5], 3, 'double', 9),
    edge('bottom', [0, 50], [100, 50], 3, 'double', 9),
    edge('left', [-4.5, 5.5], [-4.5, 54.5], 3, 'double', 9),
  ];

  it('paints the horizontal pattern across the band and joins corresponding rails', () => {
    const operations: unknown[] = [];
    paintParagraphBorders(doubleBox(), context(operations));
    // Top rails [6,9] and [12,15]; left [-9,-6] and [-3,0]; right [100,103]
    // and [106,109]; bottom [46,49] and [52,55]. Every rail is w thick.
    expect(fills(operations).map((fill) => fill.slice(1))).toEqual([
      [-9, 6, 118, 3], [-3, 12, 106, 3],
      [100, 12, 3, 37], [106, 6, 3, 49],
      [-3, 46, 106, 3], [-9, 52, 118, 3],
      [-9, 6, 3, 49], [-3, 12, 3, 37],
    ]);
  });

  it('keeps every band at least one device pixel for a half-point double box', () => {
    for (const [dpr, scale] of [[1, 1], [1, 0.5], [2, 1.25], [3, 0.75]] as const) {
      const operations: unknown[] = [];
      paintParagraphBorders([
        edge('top', [0, 10], [100, 10], 0.5, 'double', 1.5),
        edge('right', [100.75, 9.25], [100.75, 40.75], 0.5, 'double', 1.5),
        edge('bottom', [0, 40], [100, 40], 0.5, 'double', 1.5),
        edge('left', [-0.75, 9.25], [-0.75, 40.75], 0.5, 'double', 1.5),
      ], context(operations, dpr, scale));
      const painted = fills(operations);
      expect(painted).toHaveLength(8);
      for (const [, , , width, height] of painted) {
        expect(Math.min(width!, height!) * scale * dpr).toBeGreaterThanOrEqual(1 - 1e-9);
        // Every rail edge stays on a device pixel boundary.
        expect(Math.abs(Math.round(Math.min(width!, height!) * scale * dpr)
          - Math.min(width!, height!) * scale * dpr)).toBeLessThan(1e-9);
      }
    }
  });

  it('ends a between rule at the inner edge of the side rails', () => {
    const operations: unknown[] = [];
    paintParagraphBorders([
      edge('between', [0, 10], [100, 10], 3, 'double', 9),
      edge('right', [104.5, 0], [104.5, 40], 3, 'double', 9),
      edge('left', [-4.5, 0], [-4.5, 40], 3, 'double', 9),
    ], context(operations));
    const painted = fills(operations).map((fill) => fill.slice(1));
    expect(painted.slice(0, 2)).toEqual([[0, 6, 100, 3], [0, 12, 100, 3]]);
    // Sides keep their own extent.
    expect(painted.slice(2)).toEqual([[100, 0, 3, 40], [106, 0, 3, 40], [-9, 0, 3, 40], [-3, 0, 3, 40]]);
  });

  it('meets the whole band of an edge with a different rail count', () => {
    const operations: unknown[] = [];
    paintParagraphBorders([
      edge('top', [0, 10], [100, 10], 3, 'double', 9),
      edge('left', [0, 5.5], [0, 40], 1, 'single'),
    ], context(operations));
    // The crisp single side covers [0,1]; both top rails reach its outer
    // edge and the side stays a stroke.
    expect(fills(operations).map((fill) => fill.slice(1))).toEqual([[0, 6, 100, 3], [0, 12, 100, 3]]);
    expect(operations).toContainEqual(['stroke', 1]);
  });

  it('fills the band of a compound edge with the widths of Word', () => {
    const joined: unknown[] = [];
    paintParagraphBorders([edge('top', [0, 10], [100, 10], 3, 'thinThickSmallGap', 4.5)], context(joined, 4));
    expect(fills(joined).map((fill) => fill.slice(1))).toEqual([[0, 7.75, 100, 3], [0, 11.5, 100, 0.75]]);
  });

  it('leaves single-rule boxes to the ordinary stroke painter', () => {
    const box = [
      edge('top', [0, 10], [100, 10], 1, 'single'),
      edge('left', [0, 9.5], [0, 40], 1, 'single'),
    ];
    const joined: unknown[] = [];
    paintParagraphBorders(box, context(joined, 2));
    const alone: unknown[] = [];
    for (const border of box) paintStrokeSegment(border, context(alone, 2), 0.5);
    expect(joined).toEqual(alone);
  });

  it('fills the band without joining under a rotated transform', () => {
    const operations: unknown[] = [];
    const rotated: CanvasPaintContext = {
      ...context(operations),
      pointToCss: { a: 0, b: 1, c: -1, d: 0, e: 0, f: 0 },
    };
    paintParagraphBorders([edge('top', [0, 10], [100, 10], 3, 'double', 9)], rotated);
    const alone: unknown[] = [];
    paintStrokeSegment(edge('top', [0, 10], [100, 10], 9), {
      ...context(alone),
      pointToCss: { a: 0, b: 1, c: -1, d: 0, e: 0, f: 0 },
    }, 1);
    expect(operations).toEqual(alone);
    // Rails of w = 3 pt each across the 9 pt band.
    expect(fills(operations).map((fill) => fill[4])).toEqual([3, 3]);
  });
});
