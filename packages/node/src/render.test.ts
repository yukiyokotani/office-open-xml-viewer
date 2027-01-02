import { describe, it, expect, afterEach, vi } from 'vitest';
import { installOffscreenCanvasShim, installImageBitmapShim, withNodeCanvasRuntime } from './render';
import type { NodeCanvasFactory } from './render';
import { loadSkiaForTests } from './test-imports';

// skia-canvas ships a native binding via a devDependency, so `pnpm install`
// provides it in CI as well as locally — these canvas-backed checks run
// everywhere. Load it through the shared test helper: absent → skip cleanly
// (local), but under OOXML_REQUIRE_SKIA=1 (CI) a load failure becomes a hard
// error instead of a silent skip. `describe.skipIf(!skia)` gates every block.
const skia = await loadSkiaForTests();
type Skia = typeof import('skia-canvas');
const { Canvas, loadImage } = (skia ?? {}) as Skia;

const factory: NodeCanvasFactory = {
  createCanvas: (w, h) => new Canvas(w, h) as unknown as ReturnType<NodeCanvasFactory['createCanvas']>,
  loadImage: (buf) => loadImage(buf as Buffer) as unknown as ReturnType<NodeCanvasFactory['loadImage']>,
};

const g = globalThis as unknown as { OffscreenCanvas?: unknown };

describe('installImageBitmapShim display-sized decode', () => {
  it('forwards the target to the codec and resizes a native-sized fallback surface', async () => {
    const drawImage = vi.fn();
    const resizedSurface = {
      width: 1280,
      height: 960,
      getContext: () => ({ measureText: () => ({ width: 0 }), drawImage }),
    };
    const sourceImage = { width: 12_090, height: 9_063 };
    const loadImage = vi.fn(async () => sourceImage);
    const fallbackFactory: NodeCanvasFactory = {
      createCanvas: vi.fn(() => resizedSurface),
      loadImage,
    };
    const restore = installImageBitmapShim(fallbackFactory);
    try {
      const bitmap = await createImageBitmap(new Blob(['encoded']), {
        resizeWidth: 1280,
        resizeHeight: 960,
        resizeQuality: 'high',
      });
      expect(loadImage).toHaveBeenCalledWith(expect.any(ArrayBuffer), { width: 1280 });
      expect(drawImage).toHaveBeenCalledWith(sourceImage, 0, 0, 1280, 960);
      expect(bitmap).toBe(resizedSurface);
    } finally {
      restore();
    }
  });
});

describe.skipIf(!skia)('installOffscreenCanvasShim', () => {
  afterEach(() => {
    // Make sure each test cleans up; restore is the responsibility of the test
    // body, but guard against leakage if an assertion threw.
    delete g.OffscreenCanvas;
  });

  it('injects a global OffscreenCanvas backed by the factory', () => {
    expect(typeof g.OffscreenCanvas).toBe('undefined');
    const restore = installOffscreenCanvasShim(factory);
    expect(typeof g.OffscreenCanvas).toBe('function');

    const oc = new (g.OffscreenCanvas as new (w: number, h: number) => unknown)(64, 48) as {
      width: number;
      height: number;
      getContext(k: '2d'): CanvasRenderingContext2D;
    };
    expect(oc.width).toBe(64);
    expect(oc.height).toBe(48);
    const ctx = oc.getContext('2d');
    expect(typeof ctx.getImageData).toBe('function');
    expect(typeof ctx.putImageData).toBe('function');
    expect(typeof ctx.drawImage).toBe('function');

    restore();
    expect(typeof g.OffscreenCanvas).toBe('undefined');
  });

  it('does not overwrite an already-defined global OffscreenCanvas', () => {
    const sentinel = function PreExisting() {} as unknown;
    g.OffscreenCanvas = sentinel;
    const restore = installOffscreenCanvasShim(factory);
    expect(g.OffscreenCanvas).toBe(sentinel);
    restore();
    // restore returns the global to its pre-call value (the sentinel).
    expect(g.OffscreenCanvas).toBe(sentinel);
    delete g.OffscreenCanvas;
  });

  it('shimmed OffscreenCanvas supports a ctx.filter blur pass (feathered edge)', () => {
    const restore = installOffscreenCanvasShim(factory);
    const oc = new (g.OffscreenCanvas as new (w: number, h: number) => unknown)(100, 100) as {
      getContext(k: '2d'): CanvasRenderingContext2D;
    };
    const ctx = oc.getContext('2d');
    ctx.filter = 'blur(6px)';
    ctx.fillStyle = '#000';
    ctx.fillRect(40, 40, 20, 20);
    ctx.filter = 'none';
    // Just outside the original square edge, blur must leak partial alpha.
    const outside = ctx.getImageData(33, 50, 1, 1).data;
    expect(outside[3]).toBeGreaterThan(0);
    expect(outside[3]).toBeLessThan(255);
    restore();
    delete g.OffscreenCanvas;
  });

  it('blurs with the CSS deviation during a render, whatever the canvas does natively', async () => {
    const spread = () => {
      const ctx = factory.createCanvas(200, 200).getContext('2d') as unknown as CanvasRenderingContext2D;
      ctx.filter = 'blur(12px)';
      ctx.fillRect(100, 0, 100, 200);
      const row = ctx.getImageData(0, 100, 100, 1).data;
      let beyond = 0;
      for (let i = 3; i < row.length; i += 4) beyond += row[i] / 255;
      return beyond * Math.sqrt(2 * Math.PI);
    };
    const native = spread();
    expect(Math.abs(await withNodeCanvasRuntime(factory, async () => spread()) - 12)).toBeLessThan(1);
    expect(spread()).toBe(native);
  });

  it('scales the blur of a canvas that takes twice the deviation', async () => {
    class HalvingContext {
      native = '';
      get filter() { return this.native; }
      set filter(value: string) { this.native = value; }
      fillRect() {}
      // The columns before an edge blurred with half the length asked for.
      getImageData(_x: number, _y: number, w: number, h: number) {
        const deviation = Number(/[\d.]+/.exec(this.native)?.[0]) / 2;
        const data = new Uint8ClampedArray(w * h * 4);
        for (let x = 0; x < w; x++) {
          let share = 0;
          for (let d = w - x - 0.5; d < 6 * deviation; d += 0.1) {
            share += 0.1 * Math.exp(-((d / deviation) ** 2) / 2) / (deviation * Math.sqrt(2 * Math.PI));
          }
          data[x * 4 + 3] = 255 * share;
        }
        return { data };
      }
    }
    const halving = { createCanvas: () => ({ getContext: () => new HalvingContext() }) } as unknown as NodeCanvasFactory;
    const ctx = new HalvingContext();
    await withNodeCanvasRuntime(halving, async () => { ctx.filter = 'blur(6px)'; });
    expect(Number(/[\d.]+/.exec(ctx.native)?.[0])).toBeCloseTo(12, 0);
    ctx.filter = 'blur(6px)';
    expect(ctx.native).toBe('blur(6px)');
  });

  it.each([10, -1, 0])('measures one unit of %s px letter spacing per character, as a browser', async (spacing) => {
    const context = () => factory.createCanvas(200, 40).getContext('2d') as unknown as CanvasRenderingContext2D;
    const extra = (ctx: CanvasRenderingContext2D, text: string, unitsBeforeLastInk: number) => {
      ctx.font = '20px sans-serif';
      ctx.letterSpacing = '0px';
      const { width, actualBoundingBoxRight } = ctx.measureText(text);
      ctx.letterSpacing = `${spacing}px`;
      const spaced = ctx.measureText(text);
      // (The unit after the last inked character is width and no ink.)
      expect(spaced.actualBoundingBoxRight - actualBoundingBoxRight).toBeCloseTo(unitsBeforeLastInk * spacing, 3);
      expect(spaced.fontBoundingBoxAscent).toBeGreaterThan(0);
      return spaced.width - width;
    };
    await withNodeCanvasRuntime(factory, async () => {
      const ctx = context();
      for (const [text, units] of [['I', 0], ['IN', 1], ['I N', 2], ['IN ', 1], [' ', 0]] as const) {
        expect(extra(ctx, text, units)).toBeCloseTo(text.length * spacing, 3);
      }
      ctx.letterSpacing = `${spacing}px`;
      expect(ctx.measureText('').width).toBe(0);
    });
  });

  it.each([1, 0])('corrects letter spacing only where the canvas adds %s extra unit', async (units) => {
    class Context {
      letterSpacing = '0px';
      measureText(text: string) {
        const width = text.length * 7 + (text.length + units) * parseFloat(this.letterSpacing);
        return { width, actualBoundingBoxRight: width - 1 };
      }
    }
    const native = Context.prototype.measureText;
    const fake = { createCanvas: () => ({ getContext: () => new Context() }) } as unknown as NodeCanvasFactory;
    const ctx = new Context();
    ctx.letterSpacing = '3px';
    await withNodeCanvasRuntime(fake, async () => {
      expect(ctx.measureText('IN').width).toBe(20);
      expect(ctx.measureText('IN').actualBoundingBoxRight).toBe(19);
      expect(Context.prototype.measureText === native).toBe(units === 0);
    });
    expect(Context.prototype.measureText).toBe(native);
  });

  it('shimmed OffscreenCanvas works as a drawImage source onto another canvas', () => {
    const restore = installOffscreenCanvasShim(factory);
    const oc = new (g.OffscreenCanvas as new (w: number, h: number) => unknown)(50, 50) as {
      getContext(k: '2d'): CanvasRenderingContext2D;
    };
    const octx = oc.getContext('2d');
    octx.fillStyle = '#ff0000';
    octx.fillRect(0, 0, 50, 50);

    const dest = factory.createCanvas(50, 50);
    const dctx = dest.getContext('2d') as unknown as CanvasRenderingContext2D;
    dctx.drawImage(oc as unknown as CanvasImageSource, 0, 0);
    const px = dctx.getImageData(25, 25, 1, 1).data;
    expect(Array.from(px)).toEqual([255, 0, 0, 255]);
    restore();
    delete g.OffscreenCanvas;
  });
});

describe.skipIf(!skia)('installImageBitmapShim', () => {
  it('restores the previous global', () => {
    const gg = globalThis as unknown as { createImageBitmap?: unknown };
    const before = gg.createImageBitmap;
    const restore = installImageBitmapShim(factory);
    expect(typeof gg.createImageBitmap).toBe('function');
    restore();
    expect(gg.createImageBitmap).toBe(before);
  });
});
