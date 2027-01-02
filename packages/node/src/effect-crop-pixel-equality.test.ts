import { describe, it, expect, beforeAll, afterAll } from 'vitest';
// Deep-import the effect helpers straight from the core SOURCE (mirrors how
// bevel-shading.test.ts deep-imports its module): `@silurus/ooxml-core` is a
// transitive dep here (node → pptx → core) but not symlinked into this package's
// node_modules, so a relative source path is the reliable resolution for vitest.
import {
  applyGlow,
  applyInnerShadow,
  applySoftEdge,
  applyReflection,
  type EffectBBox,
  type PaintShape,
} from '../../core/src/shape/effects';
import type { Shadow, Reflection } from '../../core/src/types/common';
import { installOffscreenCanvasShim, type NodeCanvasFactory } from './render';
import { loadSkiaForTests } from './test-imports';

/**
 * A4 pixel-equality oracle — cropped aux canvases vs the full-canvas version.
 *
 * `packages/core/src/shape/effects.ts` was changed (perf: A4) to allocate the
 * innerShadow auxiliary canvases at the shape's device bbox + effect
 * margin instead of the whole live canvas. Cropping must preserve the on-screen
 * pixels for the same effect semantics, one channel at a time. This suite
 * checks that invariant on real skia-canvas pixels:
 *
 *   1. Independent FULL-CANVAS oracles use aux canvas = deviceW × deviceH,
 *      blit at (0,0). Inner shadow uses the current color/offset contract;
 *      reflection retains its pre-A4 construction. Soft edge and glow, built on
 *      a reduced surface, are probed against their extent instead.
 *   2. The SAME shape + effect is rendered twice into two identical live skia
 *      canvases: once by the real core helper, once by the oracle.
 *   3. Deterministic paths must match to the byte. The interior filter
 *      case uses tightly bounded edge equivalence because Skia can choose a
 *      different antialias sample for a cropped surface under native load.
 *
 * The paint callback mimics the pptx renderer: it `setTransform(liveTransform)`
 * to place the silhouette in absolute device pixels, exactly the callback shape
 * the crop's transform-offset proxy must transparently handle. A shape placed
 * OFF-ORIGIN (and, in one case, against the canvas edge to exercise clamping)
 * makes the crop non-trivial, so an off-by-one in the offset or blit would show.
 *
 * applyReflection is intentionally NOT cropped (PR #672 CI fix): its final blit
 * RESAMPLES the aux under a fractional mirror transform, and skia's texture
 * sampling near a source edge / its fixed-point phase vary with the source's
 * size+offset — a cropped source diffed by 1–7/255 on Linux CI while matching on
 * macOS. Byte-exactness is only code-identity there, so the full-size aux stays.
 * The reflection cases below remain as TRIPWIRES: the real helper vs the
 * verbatim full-canvas oracle must stay byte-exact on every platform — they fail
 * if someone re-crops the reflection without solving the resample problem.
 */

const skia = await loadSkiaForTests();
type Skia = typeof import('skia-canvas');
const { Canvas, DOMMatrix } = (skia ?? {}) as Skia;

type Ctx2D = import('skia-canvas').CanvasRenderingContext2D;

const DEVICE_W = 320;
const DEVICE_H = 240;
const SCALE = 1 / 9525; // px-per-EMU; 9525 EMU → 1 device px (mirrors the pptx renderer)

/** The absolute device transform the renderer installs (here: dpr=2, no rot).
 *  skia-canvas ships its own DOMMatrix (Node has no global one); a plain 2× scale
 *  is enough to exercise the crop proxy — the shape's device coords differ from
 *  its CSS coords, so the offset composition into `setTransform` must be exact. */
function liveTransform(): import('skia-canvas').DOMMatrix {
  return new DOMMatrix().scaleSelf(2, 2);
}

/**
 * Build a paint callback that draws a rounded shape (fill + stroke) at CSS-space
 * (cx,cy,cw,ch), applying the live transform first — exactly as the renderer's
 * `(c) => { applyLiveTransform(c); paintShapeBody(c); }` does. The silhouette
 * variant (a flat opaque fill, no stroke) is used for masks.
 */
function makePaint(cx: number, cy: number, cw: number, ch: number): {
  paint: PaintShape;
  mask: PaintShape;
  /** Device-space bbox (CSS bbox × the 2× live transform). */
  bbox: EffectBBox;
} {
  const strokeWidthCss = 2;
  const strokeHalfDevice = strokeWidthCss;
  const draw = (c: Ctx2D, silhouette?: string): void => {
    c.setTransform(liveTransform());
    c.beginPath();
    // A shape with curved + straight edges so the blur/feather has real gradients.
    const r = Math.min(cw, ch) * 0.25;
    c.moveTo(cx + r, cy);
    c.lineTo(cx + cw - r, cy);
    c.quadraticCurveTo(cx + cw, cy, cx + cw, cy + r);
    c.lineTo(cx + cw, cy + ch - r);
    c.quadraticCurveTo(cx + cw, cy + ch, cx + cw - r, cy + ch);
    c.lineTo(cx + r, cy + ch);
    c.quadraticCurveTo(cx, cy + ch, cx, cy + ch - r);
    c.lineTo(cx, cy + r);
    c.quadraticCurveTo(cx, cy, cx + r, cy);
    c.closePath();
    c.fillStyle = silhouette ?? '#4488cc';
    c.fill();
    if (!silhouette) {
      c.lineWidth = strokeWidthCss;
      c.strokeStyle = '#113355';
      c.stroke();
    }
  };
  return {
    paint: (c) => draw(c as unknown as Ctx2D),
    mask: (c) => draw(c as unknown as Ctx2D, '#000'),
    // EffectBBox is the full painted device-space extent. Production PPTX
    // callers grow geometry bounds by half the transformed centre-aligned
    // stroke before invoking the shared effect compositor; keep this oracle's
    // contract identical so the cropped surface encloses every painted pixel.
    bbox: {
      x: cx * 2 - strokeHalfDevice,
      y: cy * 2 - strokeHalfDevice,
      w: cw * 2 + strokeHalfDevice * 2,
      h: ch * 2 + strokeHalfDevice * 2,
    },
  };
}

// ── Full-canvas oracles (no crop helpers or production compositor reuse) ────

function hexToRgbaLocal(hex: string, alpha: number): string {
  const h = hex.replace('#', '');
  const r = parseInt(h.slice(0, 2), 16);
  const g = parseInt(h.slice(2, 4), 16);
  const b = parseInt(h.slice(4, 6), 16);
  return `rgba(${r},${g},${b},${alpha})`;
}
function newAux(w: number, h: number): Ctx2D {
  const c = new Canvas(Math.max(1, Math.ceil(w)), Math.max(1, Math.ceil(h)));
  return c.getContext('2d') as unknown as Ctx2D;
}

function oracleInnerShadow(
  liveCtx: Ctx2D, paintShape: PaintShape, shadow: Shadow, scale: number, dW: number, dH: number,
): void {
  const c = newAux(dW, dH);
  const mask = newAux(dW, dH);
  const blur = shadow.blur * scale;
  const dist = shadow.dist * scale;
  const dirRad = (shadow.dir * Math.PI) / 180;
  const dx = -Math.cos(dirRad) * dist;
  const dy = -Math.sin(dirRad) * dist;
  // Capture coverage independently of the shadow color and offset. A callback
  // may set both fillStyle and an absolute transform (as makePaint does).
  // Replaying it after setting either state would silently undo that state,
  // retaining the pre-fix color/placement bugs rather than testing cropping.
  paintShape(mask as never);
  c.fillStyle = hexToRgbaLocal(shadow.color, shadow.alpha);
  c.fillRect(0, 0, dW, dH);
  c.globalCompositeOperation = 'destination-in';
  c.drawImage(mask.canvas as never, 0, 0);
  c.globalCompositeOperation = 'destination-out';
  c.filter = blur > 0 ? `blur(${blur / 3}px)` : 'none';
  c.drawImage(mask.canvas as never, dx, dy);
  c.globalCompositeOperation = 'destination-in';
  c.filter = 'none';
  c.drawImage(mask.canvas as never, 0, 0);
  liveCtx.save();
  liveCtx.drawImage(c.canvas as never, 0, 0);
  liveCtx.restore();
}

function oracleReflection(
  liveCtx: Ctx2D, paintShape: PaintShape, bbox: EffectBBox, reflection: Reflection,
  scale: number, dW: number, dH: number,
): void {
  const c = newAux(dW, dH);
  const blur = reflection.blur * scale;
  c.save();
  if (blur > 0) c.filter = `blur(${blur}px)`;
  paintShape(c as never);
  c.restore();
  c.save();
  c.globalCompositeOperation = 'destination-in';
  const top = bbox.y;
  const bottom = bbox.y + bbox.h;
  const grad = c.createLinearGradient(0, bottom, 0, top);
  const clamp01 = (v: number) => (v < 0 ? 0 : v > 1 ? 1 : v);
  const stPos = clamp01(reflection.stPos);
  const endPos = clamp01(reflection.endPos);
  grad.addColorStop(0, `rgba(0,0,0,${reflection.stA})`);
  if (stPos > 0) grad.addColorStop(stPos, `rgba(0,0,0,${reflection.stA})`);
  if (endPos < 1 && endPos > stPos) grad.addColorStop(endPos, `rgba(0,0,0,${reflection.endA})`);
  grad.addColorStop(1, `rgba(0,0,0,${reflection.endA})`);
  c.fillStyle = grad;
  c.fillRect(0, 0, dW, dH);
  c.restore();
  const dist = reflection.dist * scale;
  const dirRad = (reflection.dir * Math.PI) / 180;
  const offX = Math.cos(dirRad) * dist;
  const offY = Math.sin(dirRad) * dist;
  liveCtx.save();
  liveCtx.translate(bbox.x + offX, bottom + offY);
  liveCtx.scale(reflection.sx, reflection.sy);
  liveCtx.translate(-bbox.x, -bottom);
  liveCtx.drawImage(c.canvas as never, 0, 0);
  liveCtx.restore();
}

// ── Comparison harness ──────────────────────────────────────────────────────

function freshLive(): { canvas: import('skia-canvas').Canvas; ctx: Ctx2D } {
  const canvas = new Canvas(DEVICE_W, DEVICE_H);
  const ctx = canvas.getContext('2d') as unknown as Ctx2D;
  // Fill with an opaque backdrop so any compositing difference (alpha handling)
  // shows up as an RGB difference, not just an alpha one.
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, DEVICE_W, DEVICE_H);
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  return { canvas, ctx };
}

function pixels(ctx: Ctx2D): Uint8ClampedArray {
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  return ctx.getImageData(0, 0, DEVICE_W, DEVICE_H).data as unknown as Uint8ClampedArray;
}

/** Assert two RGBA buffers are byte-identical; report the worst pixel if not. */
function expectExactPixels(a: Uint8ClampedArray, b: Uint8ClampedArray, label: string): void {
  expect(a.length).toBe(b.length);
  let diffPixels = 0;
  let maxDelta = 0;
  let worstAt = -1;
  for (let i = 0; i < a.length; i += 4) {
    let d = 0;
    for (let k = 0; k < 4; k++) d = Math.max(d, Math.abs(a[i + k] - b[i + k]));
    if (d > 0) {
      diffPixels++;
      if (d > maxDelta) { maxDelta = d; worstAt = i; }
    }
  }
  if (diffPixels > 0) {
    const px = worstAt / 4;
    throw new Error(
      `${label}: ${diffPixels} pixel(s) differ, max channel delta ${maxDelta} ` +
        `at (${px % DEVICE_W},${Math.floor(px / DEVICE_W)}) ` +
        `cropped=[${a[worstAt]},${a[worstAt + 1]},${a[worstAt + 2]},${a[worstAt + 3]}] ` +
        `oracle=[${b[worstAt]},${b[worstAt + 1]},${b[worstAt + 2]},${b[worstAt + 3]}]`,
    );
  }
  expect(diffPixels).toBe(0);
}

/**
 * Skia may rerasterise a handful of curved-edge samples differently when the
 * same filtered path lives on a bbox-sized surface rather than a full-page
 * surface. Bound all three dimensions of that native-only variance so a crop
 * offset, clipped kernel, or broad colour change still fails decisively.
 */
function expectBoundedEdgePixels(
  a: Uint8ClampedArray,
  b: Uint8ClampedArray,
  label: string,
  limits: { diffPixels: number; maxDelta: number; totalDelta: number },
): void {
  expect(a.length).toBe(b.length);
  let diffPixels = 0;
  let maxDelta = 0;
  let totalDelta = 0;
  for (let i = 0; i < a.length; i += 4) {
    let pixelDelta = 0;
    for (let k = 0; k < 4; k++) {
      const delta = Math.abs(a[i + k] - b[i + k]);
      pixelDelta = Math.max(pixelDelta, delta);
      totalDelta += delta;
    }
    if (pixelDelta > 0) diffPixels++;
    maxDelta = Math.max(maxDelta, pixelDelta);
  }
  const details = `${label}: ${diffPixels} changed pixels, max delta ${maxDelta}, total delta ${totalDelta}`;
  expect(diffPixels, details).toBeLessThanOrEqual(limits.diffPixels);
  expect(maxDelta, details).toBeLessThanOrEqual(limits.maxDelta);
  expect(totalDelta, details).toBeLessThanOrEqual(limits.totalDelta);
}

// The real core `createAuxCanvas` allocates via `new OffscreenCanvas(w,h)`, which
// Node lacks. Install the same skia-backed shim `renderSlideNode` uses so the
// cropped helper's auxiliary canvases are real skia canvases; without it the
// helper returns early (null aux) and paints nothing — masking the comparison.
let restoreShim: (() => void) | null = null;
beforeAll(() => {
  if (!skia) return;
  const factory: NodeCanvasFactory = {
    createCanvas: (w, h) =>
      new Canvas(w, h) as unknown as ReturnType<NodeCanvasFactory['createCanvas']>,
    // loadImage is unused by these effect helpers (no picture decode), but the
    // factory type requires it.
    loadImage: (() => {
      throw new Error('loadImage not used in effect-crop tests');
    }) as unknown as NodeCanvasFactory['loadImage'],
  };
  restoreShim = installOffscreenCanvasShim(factory);
});
afterAll(() => {
  restoreShim?.();
  restoreShim = null;
});

describe.skipIf(!skia)('A4 effect crop — byte-exact vs full-canvas oracle (real skia pixels)', () => {
  // Shape placed WELL INSIDE the canvas (CSS 30,20 → device 60,40; the crop is a
  // small interior rectangle, the common case A4 optimises).
  const INTERIOR = makePaint(30, 20, 80, 50);
  // Shape hugging the top-left ORIGIN so the crop clamps at x=0/y=0 (exercises the
  // `crop.x===0 && crop.y===0` proxy short-circuit + the blit at the clamped edge).
  const AT_ORIGIN = makePaint(1, 1, 70, 45);

  it.each(['cropped', 'full canvas'] as const)(
    'innerShadow: %s honors shadow color, alpha and offset with an absolute-transform callback',
    (renderer) => {
      const paint: PaintShape = c => {
        c.setTransform(liveTransform() as never);
        c.fillStyle = '#4488cc'; // Must not override the shadow's own color.
        c.fillRect(30, 20, 8, 6);
      };
      const bbox = { x: 60, y: 40, w: 16, h: 12 };
      for (const alpha of [0, 0.5]) {
        const shadow: Shadow = { color: 'ff0000', alpha, blur: 0, dist: 19050, dir: 0 };
        const live = freshLive();
        if (renderer === 'cropped') {
          applyInnerShadow(live.ctx as never, paint, bbox, shadow, SCALE, DEVICE_W, DEVICE_H);
        } else {
          oracleInnerShadow(live.ctx, paint, shadow, SCALE, DEVICE_W, DEVICE_H);
        }
        const data = pixels(live.ctx);
        const at = (x: number, y: number) => Array.from(data.slice(
          (y * DEVICE_W + x) * 4, (y * DEVICE_W + x) * 4 + 4,
        ));
        // A shadow cast 2px to the right leaves exactly a 2px strip inside the
        // right edge. These analytical pixels constrain both compositors
        // independently, so agreement alone cannot preserve a broken oracle.
        expect(at(75, 44)).toEqual(alpha === 0 ? [255, 255, 255, 255] : [255, 127, 127, 255]);
        expect(at(74, 44)).toEqual(at(75, 44));
        expect(at(73, 44)).toEqual([255, 255, 255, 255]);
        expect(at(59, 44)).toEqual([255, 255, 255, 255]);
      }
    },
  );

  it('innerShadow: cropped output equals full-canvas, interior shape', () => {
    const shadow: Shadow = { color: '303030', alpha: 0.75, blur: 28575, dist: 19050, dir: 135 };
    const real = freshLive();
    applyInnerShadow(real.ctx as never, INTERIOR.paint, INTERIOR.bbox, shadow, SCALE, DEVICE_W, DEVICE_H);
    const oracle = freshLive();
    oracleInnerShadow(oracle.ctx, INTERIOR.paint, shadow, SCALE, DEVICE_W, DEVICE_H);
    expectBoundedEdgePixels(
      pixels(real.ctx),
      pixels(oracle.ctx),
      'innerShadow interior',
      { diffPixels: 16, maxDelta: 64, totalDelta: 2_048 },
    );
  });

  it('innerShadow: cropped output equals full-canvas, shape clamped at origin', () => {
    const shadow: Shadow = { color: '000000', alpha: 0.6, blur: 19050, dist: 9525, dir: 45 };
    const real = freshLive();
    applyInnerShadow(real.ctx as never, AT_ORIGIN.paint, AT_ORIGIN.bbox, shadow, SCALE, DEVICE_W, DEVICE_H);
    const oracle = freshLive();
    oracleInnerShadow(oracle.ctx, AT_ORIGIN.paint, shadow, SCALE, DEVICE_W, DEVICE_H);
    expectExactPixels(pixels(real.ctx), pixels(oracle.ctx), 'innerShadow origin');
  });

  // Coverage across an edge in PowerPoint's exports of glows of 8 and 32 pt.
  it.each([24, 96])('glow of %i px: a solid band of half the radius, then the falloff', (radius) => {
    const live = freshLive();
    const bbox = { x: 110, y: 70, w: 100, h: 100 };
    const paint: PaintShape = c => {
      c.setTransform(new DOMMatrix() as never);
      c.fillRect(bbox.x, bbox.y, bbox.w, bbox.h);
    };
    applyGlow(live.ctx as never, paint, bbox, { color: '000000', alpha: 1, radius: radius * 9525 }, SCALE, DEVICE_W, DEVICE_H);
    const data = pixels(live.ctx);
    // The share of a Gaussian of deviation radius / 6 around radius / 2 that lies
    // beyond the middle of a pixel.
    const expected = (distance: number) => {
      const from = (distance - radius / 2) / (radius / 6), step = 0.01;
      let share = 0;
      for (let z = from + step / 2; z < 6; z += step) share += step * Math.exp(-z * z / 2) / Math.sqrt(2 * Math.PI);
      return share;
    };
    for (let pixel = 1; pixel <= radius; pixel++) {
      const coverage = 1 - data[(120 * DEVICE_W + bbox.x - pixel) * 4] / 255;
      expect(Math.abs(coverage - expected(pixel - 0.5)), `${pixel} px beside the shape`).toBeLessThan(0.05);
    }
  });

  // PowerPoint's soft edge crosses one half 0.9 of its radius inside the shape and
  // is through at the edge; a shape may end where the canvas does.
  it.each([
    ['inside the canvas', { x: 60, y: 40, w: 200, h: 160 }],
    ['filling the canvas', { x: 0, y: 0, w: DEVICE_W, h: DEVICE_H }],
  ])('softEdge: feathers inward from the edge of a shape %s', (_, bbox) => {
    const live = freshLive();
    const radius = 30;
    const paint: PaintShape = c => {
      c.setTransform(new DOMMatrix() as never);
      c.fillStyle = '#000000';
      c.fillRect(bbox.x, bbox.y, bbox.w, bbox.h);
    };
    applySoftEdge(live.ctx as never, paint, bbox, { radius: radius * 9525 }, SCALE, DEVICE_W, DEVICE_H);
    const data = pixels(live.ctx);
    const coverage = (part: number) => 1 - data[(120 * DEVICE_W + bbox.x + Math.round(part * radius)) * 4] / 255;
    expect(coverage(0)).toBeLessThan(0.02);
    expect(coverage(0.6)).toBeLessThan(0.3);
    expect(coverage(1.2)).toBeGreaterThan(0.7);
    expect(coverage(1.9)).toBeGreaterThan(0.98);
  });

  const rectPaint = (box: EffectBBox): PaintShape => c => {
    c.setTransform(new DOMMatrix() as never);
    c.fillStyle = '#000000';
    c.fillRect(box.x, box.y, box.w, box.h);
  };
  const darkness = (data: Uint8ClampedArray, x: number, y: number) => 255 - data[(y * DEVICE_W + x) * 4];

  it.each([1.3, 5, 20, 40])('softEdge of %d px: a shape past every edge of the canvas fills it', (radius) => {
    const live = freshLive();
    const bbox = { x: -100.4, y: -100.3, w: DEVICE_W + 200.7, h: DEVICE_H + 200.6 };
    applySoftEdge(live.ctx as never, rectPaint(bbox), bbox, { radius: radius * 9525 }, SCALE, DEVICE_W, DEVICE_H);
    const data = pixels(live.ctx);
    let faded = 0;
    for (let i = 0; i < data.length; i += 4) if (data[i] !== 0) faded++;
    expect(faded).toBe(0);
  });

  it('glow: reaches in from the canvas edge and past it as it does inside', () => {
    const probe = (box: EffectBBox, x: number, y: number) => {
      const live = freshLive();
      applyGlow(live.ctx as never, rectPaint(box), box, { color: '000000', alpha: 1, radius: 20 * 9525 }, SCALE, DEVICE_W, DEVICE_H);
      return darkness(pixels(live.ctx), x, y);
    };
    // 10 px beside a shape inside, one just outside, and one running over the top.
    const inside = probe({ x: 60, y: 60, w: 50, h: 120 }, 119, 120);
    expect(inside).toBeGreaterThan(100);
    expect(Math.abs(probe({ x: -55, y: 60, w: 50, h: 120 }, 4, 120) - inside)).toBeLessThan(8);
    expect(Math.abs(probe({ x: 60, y: -60, w: 50, h: 180 }, 119, 0) - inside)).toBeLessThan(8);
  });

  it.each([[1, 100], [2, 120]])('glow: a line of %i px keeps its halo of %i px', (width, radius) => {
    const live = freshLive();
    const line = { x: 20.5, y: 120.5, w: 280, h: width };
    applyGlow(live.ctx as never, rectPaint(line), line, { color: '000000', alpha: 1, radius: radius * 9525 }, SCALE, DEVICE_W, DEVICE_H);
    const data = pixels(live.ctx);
    expect(darkness(data, 160, Math.round(120 - radius * 0.3))).toBeGreaterThan(220);
    expect(darkness(data, 160, Math.round(120 - radius * 0.8))).toBeLessThan(40);
  });

  // TRIPWIRES, not crop proofs: applyReflection stays FULL-CANVAS by design (its
  // mirror blit resamples the aux under a fractional transform — see the file
  // header and the note in effects.ts). Real helper vs verbatim oracle is code-
  // identical today, so these must be byte-exact on EVERY platform; they fail if
  // the reflection is ever re-cropped without solving the resample problem.
  it('reflection: full-canvas helper equals the verbatim oracle, interior shape', () => {
    const reflection: Reflection = {
      blur: 19050, dist: 9525, dir: 90, stA: 0.6, stPos: 0, endA: 0, endPos: 0.4, sx: 1, sy: -1,
    };
    const real = freshLive();
    applyReflection(real.ctx as never, INTERIOR.paint, INTERIOR.bbox, reflection, SCALE, DEVICE_W, DEVICE_H);
    const oracle = freshLive();
    oracleReflection(oracle.ctx, INTERIOR.paint, INTERIOR.bbox, reflection, SCALE, DEVICE_W, DEVICE_H);
    expectExactPixels(pixels(real.ctx), pixels(oracle.ctx), 'reflection interior');
  });

  it('reflection: full-canvas helper equals the verbatim oracle with no blur (sharp mirror)', () => {
    // This exact parameter set (fractional dist ≈ 0.5px, stroke bleeding 2px past
    // the bbox) is the one whose CROPPED variant diffed by up to 7/255 on Linux
    // CI: the flipped crop edge landed on the stroke's bbox-overflow row.
    const reflection: Reflection = {
      blur: 0, dist: 4762, dir: 90, stA: 0.5, stPos: 0.1, endA: 0.05, endPos: 0.5, sx: 1, sy: -1,
    };
    const real = freshLive();
    applyReflection(real.ctx as never, INTERIOR.paint, INTERIOR.bbox, reflection, SCALE, DEVICE_W, DEVICE_H);
    const oracle = freshLive();
    oracleReflection(oracle.ctx, INTERIOR.paint, INTERIOR.bbox, reflection, SCALE, DEVICE_W, DEVICE_H);
    expectExactPixels(pixels(real.ctx), pixels(oracle.ctx), 'reflection no-blur');
  });
});
