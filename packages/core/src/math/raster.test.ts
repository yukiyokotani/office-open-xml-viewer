import { afterEach, describe, expect, it, vi } from 'vitest';
import {
  drawMathJaxSvg,
  drawMathRaster,
  rasterizeMathSvg,
  sizeMathSvgForRaster,
  tintMathRaster,
} from './raster.js';
import { MAX_CANVAS_AREA } from '../canvas/clamp.js';
import { mathMLToSvg } from './engine.js';

afterEach(() => {
  vi.unstubAllGlobals();
});

describe('worker-safe math SVG rasterization', () => {
  it('pins MathJax SVGs to a deterministic high-resolution pixel size', () => {
    expect(sizeMathSvgForRaster(
      '<svg width="2ex" height="1ex" viewBox="0 -800 2000 1000"></svg>',
      2,
      1,
    )).toContain('<svg viewBox="0 -800 2000 1000" width="512" height="256">');
  });

  it('draws MathJax paths and rules through the same Canvas path in workers', async () => {
    const path = { rect: vi.fn(), moveTo: vi.fn(), lineTo: vi.fn() };
    const context = {
      save: vi.fn(), restore: vi.fn(), setTransform: vi.fn(), transform: vi.fn(),
      translate: vi.fn(), scale: vi.fn(), rotate: vi.fn(), fill: vi.fn(), stroke: vi.fn(),
      drawImage: vi.fn(),
      fillStyle: '', strokeStyle: '', lineWidth: 1, lineCap: 'butt', lineJoin: 'miter',
      globalAlpha: 1,
    } as unknown as OffscreenCanvasRenderingContext2D;
    class TestPath2D {
      constructor(readonly data?: string) {}
      rect = path.rect;
      moveTo = path.moveTo;
      lineTo = path.lineTo;
    }
    class TestOffscreenCanvas {
      readonly width: number;
      readonly height: number;
      constructor(width: number, height: number) { this.width = width; this.height = height; }
      getContext() { return context; }
    }
    vi.stubGlobal('Path2D', TestPath2D);
    vi.stubGlobal('OffscreenCanvas', TestOffscreenCanvas);

    const raster = await rasterizeMathSvg({
      svg: '<svg viewBox="0 -800 2000 1000"><g fill="currentColor" transform="scale(1,-1)"><path d="M0 0L2 2Z"/><rect x="1" y="2" width="3" height="4"/></g></svg>',
      widthEm: 2,
      ascentEm: 0.8,
      descentEm: 0.2,
    }, '#123456');

    expect(raster.widthPx).toBe(128);
    expect(raster.heightPx).toBe(64);
    expect(context.drawImage).toHaveBeenCalledTimes(2);
    expect(context.imageSmoothingEnabled).toBe(true);
    expect(context.imageSmoothingQuality).toBe('high');
    expect(context.setTransform).toHaveBeenCalledWith(0.256, 0, 0, 0.256, -0, 204.8);
    expect(context.scale).toHaveBeenCalledWith(1, -1);
    expect(context.fill).toHaveBeenCalledTimes(2);
    expect(path.rect).toHaveBeenCalledWith(1, 2, 3, 4);
    expect(context.fillStyle).toBe('#123456');
  });

  it('keeps the glyph aspect when the viewBox sits wholly above the baseline', () => {
    // A lone raised operator (∙, ⋅) yields a viewBox that does not reach the
    // baseline, while the raster band spans baseline → ascent. Scaling the
    // viewBox onto that band would stretch the dot vertically.
    const context = {
      save: vi.fn(), restore: vi.fn(), setTransform: vi.fn(), scale: vi.fn(),
      fill: vi.fn(), fillStyle: '', strokeStyle: '', lineWidth: 1, globalAlpha: 1,
    } as unknown as OffscreenCanvasRenderingContext2D;
    vi.stubGlobal('Path2D', class {});

    // viewBox 0 -384 457 252 → ascent 0.384em, descent 0 (svgExtents).
    drawMathJaxSvg(
      context,
      '<svg viewBox="0 -384 457 252"><g transform="scale(1,-1)"><path d="M0 0Z"/></g></svg>',
      457,
      384,
    );

    expect(context.setTransform).toHaveBeenCalledWith(1, 0, 0, 1, -0, 384);
  });

  it('keeps the glyph aspect when the viewBox sits wholly below the baseline', () => {
    const context = {
      save: vi.fn(), restore: vi.fn(), setTransform: vi.fn(), scale: vi.fn(),
      fill: vi.fn(), fillStyle: '', strokeStyle: '', lineWidth: 1, globalAlpha: 1,
    } as unknown as OffscreenCanvasRenderingContext2D;
    vi.stubGlobal('Path2D', class {});

    // viewBox 0 100 300 200 → ascent 0, descent 0.3em.
    drawMathJaxSvg(context, '<svg viewBox="0 100 300 200"></svg>', 300, 300);

    expect(context.setTransform).toHaveBeenCalledWith(1, 0, 0, 1, -0, -0);
  });

  it('paints MathJax fallback text for an excluded font range', async () => {
    const output = await mathMLToSvg(
      '<math xmlns="http://www.w3.org/1998/Math/MathML"><mi>Ж</mi></math>',
    );
    const context = {
      save: vi.fn(), restore: vi.fn(), setTransform: vi.fn(), scale: vi.fn(),
      fillText: vi.fn(), fillStyle: '', strokeStyle: '', lineWidth: 1,
      lineCap: 'butt', lineJoin: 'miter', globalAlpha: 1, font: '',
    } as unknown as OffscreenCanvasRenderingContext2D;

    drawMathJaxSvg(context, output.svg, 600, 950);

    expect(context.fillText).toHaveBeenCalledWith('Ж', 0, 0);
    expect(context.font).toMatch(/italic .*px serif/);
  });

  it('keeps the extender of an assembled brace inside its own viewport', async () => {
    const { svg } = await mathMLToSvg(
      '<math xmlns="http://www.w3.org/1998/Math/MathML"><mover><mrow><mi>a</mi><mo>+</mo><mi>b</mi><mo>+</mo><mi>c</mi></mrow><mo stretchy="true">\u23DE</mo></mover></math>',
    );
    const viewports = [...svg.matchAll(
      /<svg width="([^"]+)" height="([^"]+)" x="([^"]+)" y="([^"]+)" viewBox="(\S+) (\S+) /g,
    )].map((match) => match.slice(1).map(Number));
    expect(viewports.length).toBeGreaterThan(0);
    // Same position within the transform stack: one save per restore, and each
    // extender clipped to its rectangle and moved by the viewBox origin.
    let depth = 0;
    const calls: unknown[][] = [];
    const context = {
      save: () => { depth += 1; }, restore: () => { depth -= 1; }, setTransform: vi.fn(),
      scale: vi.fn(), fill: vi.fn(), beginPath: vi.fn(),
      rect: (...args: number[]) => { calls.push(['rect', ...args]); },
      clip: () => { calls.push(['clip']); },
      translate: (...args: number[]) => { calls.push(['translate', ...args]); },
      fillStyle: '', strokeStyle: '', lineWidth: 1, globalAlpha: 1,
    } as unknown as OffscreenCanvasRenderingContext2D;
    vi.stubGlobal('Path2D', class { rect = vi.fn(); });

    drawMathJaxSvg(context, svg, 1000, 300);

    expect(depth).toBe(0);
    for (const [width, height, x, y, boxX, boxY] of viewports) {
      const at = calls.findIndex((call) => call[0] === 'rect' && call[1] === x);
      expect(calls.slice(at, at + 3)).toEqual([
        ['rect', x, y, width, height], ['clip'], ['translate', x - boxX, y - boxY],
      ]);
    }
  });

  it('keeps the colour of a single run when an equation is tinted', async () => {
    const fills: string[] = [];
    const context = {
      save: vi.fn(), restore: vi.fn(), setTransform: vi.fn(), drawImage: vi.fn(), fillRect: vi.fn(),
      fill: () => { fills.push(String(context.fillStyle)); },
      fillStyle: '', strokeStyle: '', lineWidth: 1, globalAlpha: 1,
    } as unknown as OffscreenCanvasRenderingContext2D;
    vi.stubGlobal('Path2D', class {});
    vi.stubGlobal('OffscreenCanvas', class {
      constructor(readonly width: number, readonly height: number) {}
      getContext() { return context; }
    });
    const raster = await rasterizeMathSvg({
      svg: '<svg viewBox="0 0 1000 1000"><g fill="currentColor"><path d="M0 0Z"/></g><g fill="#ff0000"><path d="M0 0Z"/></g></svg>',
      widthEm: 1, ascentEm: 0, descentEm: 1,
    }, '#000000');
    fills.length = 0;

    tintMathRaster(raster, '#ffffff');

    expect(fills).toEqual(['#ffffff', '#ff0000']);
  });

  it('halves a picture for a small equation once and leaves larger ones alone', () => {
    let canvases = 0;
    vi.stubGlobal('OffscreenCanvas', class {
      constructor(readonly width: number, readonly height: number) { canvases += 1; }
      getContext() { return { drawImage: vi.fn() }; }
    });
    const source = { width: 128, height: 64 } as unknown as HTMLCanvasElement;
    const drawnWidth = (scale: number) => {
      const drawImage = vi.fn();
      drawMathRaster({ drawImage, getTransform: () => ({ a: 0, b: scale, c: -scale, d: 0 }) }, source, 3, 4, 20, 10);
      expect(drawImage.mock.calls[0].slice(1)).toEqual([3, 4, 20, 10]);
      return drawImage.mock.calls[0][0].width;
    };
    // 64 px/em drawn at 10 px/em, twice; then at 22 px/em as it is.
    expect([drawnWidth(1), drawnWidth(1), canvases]).toEqual([32, 32, 2]);
    expect([drawnWidth(2.2), canvases]).toEqual([128, 2]);
  });

  it('rejects malformed view boxes before painting', () => {
    const context = { save: vi.fn() } as unknown as CanvasRenderingContext2D;
    expect(() => drawMathJaxSvg(context, '<svg></svg>', 10, 10)).toThrow(
      'must contain a finite viewBox',
    );
  });

  it('bounds pathological equation rasters to the shared Canvas pixel budget', async () => {
    const context = {
      save: vi.fn(), restore: vi.fn(), setTransform: vi.fn(), transform: vi.fn(),
      translate: vi.fn(), scale: vi.fn(), rotate: vi.fn(), fill: vi.fn(), stroke: vi.fn(),
      drawImage: vi.fn(),
      fillStyle: '', strokeStyle: '', lineWidth: 1, lineCap: 'butt', lineJoin: 'miter',
      globalAlpha: 1,
    } as unknown as OffscreenCanvasRenderingContext2D;
    class TestPath2D {}
    class TestOffscreenCanvas {
      constructor(readonly width: number, readonly height: number) {}
      getContext() { return context; }
    }
    vi.stubGlobal('Path2D', TestPath2D);
    vi.stubGlobal('OffscreenCanvas', TestOffscreenCanvas);

    const raster = await rasterizeMathSvg({
      svg: '<svg viewBox="0 0 1000 1000"><path d="M0 0L1 1Z"/></svg>',
      widthEm: 100_000,
      ascentEm: 50_000,
      descentEm: 50_000,
    }, '#000000');

    expect(raster.widthPx * raster.heightPx).toBeLessThanOrEqual(MAX_CANVAS_AREA);
    expect(raster.widthPx).toBe(raster.heightPx);
  });
});
