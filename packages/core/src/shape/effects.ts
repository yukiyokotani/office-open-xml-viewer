import type { Glow, Shadow, SoftEdge, Reflection } from '../types/common';
import { hexToRgba } from './paint';
import { createAuxCanvas, type AuxCanvas, type AuxContext } from '../canvas/aux-canvas';
import { clampCanvasSize } from '../canvas/clamp';

// createAuxCanvas moved to canvas/aux-canvas.ts so the image/ metafile players
// can share it without an image → shape dependency. Re-exported here to preserve
// the historical import path (`shape/effects` / the core barrel).
export { createAuxCanvas };

/**
 * Canvas 2D rendering of the four DrawingML edge/blur effects that the
 * Canvas shadow primitive (a single offset+blur slot) cannot express:
 *
 *   - outerShdw — ECMA-376 §20.1.8.45 (CT_OuterShadowEffect)
 *   - glow       — ECMA-376 §20.1.8.32 (CT_GlowEffect)
 *   - innerShdw  — ECMA-376 §20.1.8.40 (CT_InnerShadowEffect)
 *   - softEdge   — ECMA-376 §20.1.8.53 (CT_SoftEdgesEffect)
 *   - reflection — ECMA-376 §20.1.8.50 (CT_ReflectionEffect)
 *
 * Each helper takes a `paintShape` callback that renders the shape's opaque
 * silhouette (fill + stroke) into a supplied 2D context, positioned in the
 * SAME device pixel coordinates as the live canvas. The helpers route that
 * silhouette through one or more auxiliary canvases and `globalCompositeOperation`
 * / `filter` passes, then blit the result back onto the live context — so the
 * caller never has to special-case preset vs. custom geometry.
 *
 * Coordinates: `bbox` is the shape bounding box in device pixels (already scaled).
 * Effect radii / distances arrive in EMU and are converted with `scale`.
 */

export type PaintShape = (ctx: AuxContext) => void;

let rasterCoverageWarned = false;
function rasterCoverageUnavailable(): null {
  // Match the scene3d fallback warning: report degradation once per process,
  // without flooding the console for every affected shape or chart mark.
  if (!rasterCoverageWarned && typeof console !== 'undefined' && typeof console.warn === 'function') {
    rasterCoverageWarned = true;
    console.warn('[ooxml] effects: geometric coverage canvas unavailable or exceeds canvas limits; ' +
      'soft edge and inner shadow omitted; the original body is still painted.');
  }
  return null;
}

/** Make a dedicated opaque geometric mask from a complete painted raster.
 * Raster policy: every nonzero-alpha sample belongs to the visible geometry;
 * zero-alpha samples remain holes. Source color and opacity are not coverage.
 * This preserves walls, wire rims, contours and transparent image holes without
 * inventing a second front-face geometry. Subpixel coverage cannot be recovered
 * separately from opacity in an RGBA source, so this is binary raster support,
 * not a claim of exact vector antialiasing or Office mesh fidelity.
 * `bbox` must cover the consumer's entire source raster, including strokes,
 * joins/caps and effect padding, rather than just vector geometry. Use
 * rasterEffectCoverageBounds when the consumer is a cropped edge effect.
 * The bounded mask belongs to this paint call; allocation failure warns once
 * and lets callers omit mask-dependent effects while painting the original body.
 * `fillOnly` leaves the outlines that `paint` strokes out of the mask.
 */
export function createRasterCoveragePaint(
  paint: PaintShape,
  bbox: EffectBBox,
  fillOnly = false,
): PaintShape | null {
  // bbox is the consumer's complete source domain, including its effect
  // padding and viewport clipping. Round out to cover its raster samples, but
  // do not add another guard outside that domain: those pixels cannot reach
  // the consumer, and would reject sources at the canvas area/axis limit.
  // The size guard is library resource policy, not a DrawingML effect rule.
  const x = Math.floor(bbox.x), y = Math.floor(bbox.y);
  const w = Math.max(1, Math.ceil(bbox.x + bbox.w) - x);
  const h = Math.max(1, Math.ceil(bbox.y + bbox.h) - y);
  if (clampCanvasSize(w, h).clamped) return rasterCoverageUnavailable();
  let canvas: AuxCanvas | null;
  try { canvas = createAuxCanvas(w, h); } catch { return rasterCoverageUnavailable(); }
  const ctx = canvas ? get2d(canvas) : null;
  if (!canvas || !ctx) return rasterCoverageUnavailable();
  const target = offsetPaintCtx(ctx, { x, y, w, h });
  if (fillOnly) withDraws(target, nothing, same, paint); else paint(target);
  const image = ctx.getImageData(0, 0, w, h);
  for (let i = 0; i < image.data.length; i += 4) {
    image.data[i] = image.data[i + 1] = image.data[i + 2] = 0;
    image.data[i + 3] = image.data[i + 3] > 0 ? 255 : 0;
  }
  ctx.putImageData(image, 0, 0);
  return target => {
    target.save();
    target.setTransform({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } as DOMMatrix);
    target.drawImage(canvas as CanvasImageSource, x, y);
    target.restore();
  };
}

/** Bounding box of the shape in device pixels (post-scale). */
export interface EffectBBox {
  x: number;
  y: number;
  w: number;
  h: number;
}

function shadowAlignmentPoint(bbox: EffectBBox, algn: Shadow['algn']): [number, number] {
  const x = algn === 'tl' || algn === 'l' || algn === 'bl'
    ? bbox.x
    : algn === 'tr' || algn === 'r' || algn === 'br'
      ? bbox.x + bbox.w
      : bbox.x + bbox.w / 2;
  const y = algn === 'tl' || algn === 't' || algn === 'tr'
    ? bbox.y
    : algn === 'l' || algn === 'ctr' || algn === 'r'
      ? bbox.y + bbox.h / 2
      : bbox.y + bbox.h;
  return [x, y];
}

/**
 * EMU → device px. Mirrors `emuToPx` in the pptx renderer, where `scale` is
 * px-per-EMU (it already folds in the EMU→px conversion), so this is a bare
 * multiply. Kept local so the effect helpers have no dependency on the renderer.
 */
function emuToPx(emu: number, scale: number): number {
  return emu * scale;
}

/**
 * Standard deviation, in the unit of `blurRad`, of a shadow's Gaussian.
 * CT_OuterShadowEffect and CT_InnerShadowEffect (ECMA-376 §20.1.8.45, §20.1.8.40)
 * call `blurRad` a radius and leave the kernel open. PowerPoint's falloff ends at
 * the radius: from 2 to 32 pt it is a Gaussian of a third of it, as for softEdge.
 * CSS `blur()` takes this value; Canvas `shadowBlur` is twice the deviation.
 */
export function shadowBlurDeviation(blurRad: number): number {
  return blurRad / 3;
}

function get2d(canvas: AuxCanvas): AuxContext | null {
  // The union return of getContext('2d') across HTMLCanvasElement /
  // OffscreenCanvas is awkward to type; narrow via unknown.
  return (canvas.getContext('2d') as AuxContext | null) ?? null;
}

const hasFilter = (ctx: object): boolean => 'filter' in ctx;

/** Far enough left of any canvas (at most 32767 px wide) that a source moved
 * here never paints itself, and small enough for single-precision transforms. */
const SHADOW_ONLY_OFFSET_PX = 100_000;

/**
 * Set `ctx` up so that the next draws paint blurred by a Gaussian of standard
 * deviation `sigma` device px. WebKit has no canvas `filter`: assigning it only
 * adds a property and the draw stays sharp. For a one-colour source the
 * standard canvas shadow is the same picture: its Gaussian has a deviation of
 * `shadowBlur / 2`, and it takes the source's alpha and `color`. The source
 * itself is drawn outside the canvas; the shadow offset, which the transform
 * does not affect, brings back the shadow alone.
 *
 * `ctx` may be translated but not scaled, inside a save/restore of the caller.
 * The offscreen source still takes part in the composite operation, so this is
 * only for operations that leave the canvas alone where the source is empty
 * (not `destination-in`).
 */
function blurSilhouetteDraws(ctx: AuxContext, sigma: number, color: string): void {
  if (sigma <= 0) return;
  if (hasFilter(ctx)) {
    ctx.filter = `blur(${sigma}px)`;
    return;
  }
  const target = ctx as AuxContext & CanvasShadowStyles & CanvasTransform;
  target.shadowColor = hexToRgba(color, 1);
  target.shadowBlur = sigma * 2;
  target.shadowOffsetX = SHADOW_ONLY_OFFSET_PX;
  target.shadowOffsetY = 0;
  target.translate(-SHADOW_ONLY_OFFSET_PX, 0);
}

// ── bbox-sized auxiliary canvases (perf: A4) ────────────────────────────────
//
// Historically each effect allocated an aux canvas the size of the WHOLE live
// canvas (deviceW × deviceH) and painted the shape into it through the live
// transform (so the silhouette lands at its absolute device-pixel position).
// For a small shape on a large slide that wastes almost the entire allocation and
// makes every fill/blur/composite touch full-canvas pixel counts.
//
// Instead we crop to the shape's device-space bbox grown by the effect's own
// spatial reach (blur radius / feather / offset) plus a 2 px safety pad, clamped
// to the canvas. The shape is painted OFFSET so device (crop.x, crop.y) maps to
// aux-local (0,0); the final blit puts it back at (crop.x, crop.y). Because CSS
// `blur()` treats everything outside the canvas as transparent (alpha 0) — the
// same as the region beyond the old full-canvas silhouette — a margin ≥ the blur
// kernel extent makes the cropped result IDENTICAL, pixel for pixel, to the
// full-canvas version everywhere the shape+effect actually paints.
//
// SCOPE: this applies to every effect here but one: their final blit is an
// INTEGER-offset, identity-transform drawImage, a pure pixel copy, byte-exact for
// any source canvas size unless growCoverage resampled the source. applyReflection is deliberately EXEMPT: its final
// blit resamples the aux under a fractional mirror transform, and skia's texture
// sampling (edge behaviour + fixed-point phase) depends on the source's
// size/offset — a cropped source produced platform-dependent 1–7/255 diffs on
// Linux CI (PR #672). See the note inside applyReflection.

/** A sub-rectangle of the device canvas that an effect is confined to. */
interface EffectCrop {
  /** Device-px origin of the crop (top-left) on the live canvas. */
  x: number;
  y: number;
  /** Crop dimensions in device px (already clamped to the canvas). */
  w: number;
  h: number;
}

/**
 * Crop rectangle = the shape's device bbox grown by `margin` px on every side,
 * clamped to `[0, deviceW] × [0, deviceH]`. `margin` must cover the effect's
 * spatial reach (blur kernel extent + any offset), so no painted/blurred pixel
 * the full-canvas version would have produced falls outside the crop. `beyond`
 * widens the canvas for effects whose source may lie outside it.
 */
function computeCrop(
  bbox: EffectBBox,
  margin: number,
  deviceW: number,
  deviceH: number,
  beyond = 0,
): EffectCrop {
  const x0 = Math.max(0 - beyond, Math.floor(bbox.x - margin));
  const y0 = Math.max(0 - beyond, Math.floor(bbox.y - margin));
  const x1 = Math.min(deviceW + beyond, Math.ceil(bbox.x + bbox.w + margin));
  const y1 = Math.min(deviceH + beyond, Math.ceil(bbox.y + bbox.h + margin));
  return { x: x0, y: y0, w: Math.max(1, x1 - x0), h: Math.max(1, y1 - y0) };
}

/** Where the outline counts for a soft edge: the shape with room around it, and as
 * far outside the canvas as an edge there still feathers what is inside. */
function softEdgeSource(
  bbox: EffectBBox, softEdge: SoftEdge, scale: number, deviceW: number, deviceH: number,
): EffectCrop {
  const radius = emuToPx(softEdge.radius, scale);
  return computeCrop(bbox, Math.ceil(radius) + 2, deviceW, deviceH, Math.ceil(radius * 2) + 2);
}

function innerShadowMargin(shadow: Shadow, scale: number): number {
  return Math.ceil(emuToPx(shadow.blur, scale) + Math.abs(emuToPx(shadow.dist, scale))) + 2;
}

/**
 * Union of the source domains read by the mask-dependent edge effects.
 * ECMA-376 §20.1.8.53 applies to the painted object, including its outline.
 * A geometry bbox (even expanded by half the line width) need not contain a
 * miter join, square cap, arrowhead or contour. Capture all raster support in
 * the consumers' source domains instead of imposing a second, tighter clip.
 * This also handles callbacks whose actual line style is resolved while painting.
 *
 * These are the existing compositor crops, not newly inferred vector bounds:
 * pixels outside them were already unavailable to the effects. Keep that crop
 * policy and effect alignment/stretch unchanged; the coverage conversion must
 * preserve every previously available source pixel. Projected callers retain
 * their prepared body/cache bounds, including walls, back rims and padding.
 */
export function rasterEffectCoverageBounds(
  bbox: EffectBBox,
  effects: { softEdge?: SoftEdge | null; innerShadow?: Shadow | null },
  scale: number,
  deviceW: number,
  deviceH: number,
): EffectBBox {
  const inner = computeCrop(
    bbox, effects.innerShadow ? innerShadowMargin(effects.innerShadow, scale) : 0, deviceW, deviceH,
  );
  if (!effects.softEdge) return inner;
  const soft = softEdgeSource(bbox, effects.softEdge, scale, deviceW, deviceH);
  const x = Math.min(inner.x, soft.x), y = Math.min(inner.y, soft.y);
  const source = {
    x, y,
    w: Math.max(inner.x + inner.w, soft.x + soft.w) - x,
    h: Math.max(inner.y + inner.h, soft.y + soft.h) - y,
  };
  // At the size limit keep the canvas itself and lose only what lies outside it.
  return clampCanvasSize(source.w, source.h).clamped
    ? computeCrop(source, 0, deviceW, deviceH) : source;
}

/** The subset of a 2D affine matrix `setTransform(m)` reads (DOMMatrix-shaped). */
interface Matrix2D {
  a: number; b: number; c: number; d: number; e: number; f: number;
}

/**
 * Wrap an aux context so that a `setTransform(m)` from the (opaque) paint callback
 * becomes `setTransform(translate(-crop.x, -crop.y) · m)`. The paint callback sets
 * the live (absolute-device) transform to position the silhouette; prepending the
 * crop offset shifts that absolute placement into the cropped canvas's local space
 * without the callback knowing. Every other property/method forwards unchanged.
 *
 * Composition: the CTM `setTransform(a,b,c,d,e,f)` maps (x,y) → (a·x+c·y+e,
 * b·x+d·y+f). Applying `T(-cx,-cy)` AFTER it just subtracts the crop origin from
 * the translation components, so the composed matrix is `(a,b,c,d,e-cx,f-cy)`.
 * Doing the arithmetic by hand avoids depending on a global `DOMMatrix`, which is
 * absent in some runtimes (plain Node) where core effect code can run.
 *
 * `shrink` divides the result for a coarser surface.
 *
 * The paint callbacks only ever set the transform via the single-matrix
 * `setTransform(m)` form (they never call `getTransform`, `transform`,
 * `resetTransform`, or the 6-number `setTransform` overload), so this one trap is
 * sufficient; a passthrough covers fills, paths, blurs and save/restore.
 */
function offsetPaintCtx(real: AuxContext, crop: EffectCrop, shrink = 1): AuxContext {
  if (crop.x === 0 && crop.y === 0 && shrink === 1) return real; // no shift needed
  const cx = crop.x;
  const cy = crop.y;
  return new Proxy(real as unknown as Record<string | symbol, unknown>, {
    get(target, prop) {
      if (prop === 'setTransform') {
        return (m: Matrix2D) => {
          (target as unknown as AuxContext).setTransform(
            m.a / shrink, m.b / shrink, m.c / shrink, m.d / shrink, (m.e - cx) / shrink, (m.f - cy) / shrink,
          );
        };
      }
      const v = Reflect.get(target, prop);
      return typeof v === 'function' ? v.bind(target) : v;
    },
    set(target, prop, value) {
      // Forward the write to the TARGET (not the Proxy receiver) so a setter
      // runs with `this` bound to the real context — required both for host
      // canvas objects and for class instances with private fields (a mock, or
      // a polyfilled context) that a receiver-bound setter cannot write.
      (target as Record<string | symbol, unknown>)[prop] = value;
      return true;
    },
  }) as unknown as AuxContext;
}

/**
 * outerShdw — ECMA-376 §20.1.8.45. Build the shadow from the alpha of the
 * COMPOSED shape (fill + stroke) rather than putting Canvas's shadow state on
 * each individual fill/stroke call. The latter is observably wrong for a
 * stroked shape: clearing after the fill lets the outline cover the shadow's
 * dense edge, while leaving it enabled makes every path cast another shadow.
 *
 * The cropped aux keeps the cost proportional to the affected shape. Its
 * pixels are recoloured through `source-in`, then the one resulting silhouette
 * is blurred and offset as a single draw operation behind the live shape.
 * Returns false when the host cannot allocate an auxiliary surface so callers
 * may retain a native Canvas-shadow fallback.
 */
export function applyOuterShadow(
  liveCtx: AuxContext,
  paintShape: PaintShape,
  bbox: EffectBBox,
  shadow: Shadow,
  scale: number,
  deviceW: number,
  deviceH: number,
  shapeRotationDegrees = 0,
  alignmentAnchor?: readonly [number, number],
): boolean {
  const blur = Math.max(0, emuToPx(shadow.blur, scale));
  const dist = emuToPx(shadow.dist, scale);
  // rotWithShape defaults true (§20.1.8.45). A false value keeps the effect in
  // page space while the source silhouette itself remains the rotated object.
  const followRotation = shadow.rotWithShape !== false;
  const effectRotation = followRotation ? shapeRotationDegrees : 0;
  const dirRad = ((shadow.dir + effectRotation) * Math.PI) / 180;
  const dx = Math.cos(dirRad) * dist;
  const dy = Math.sin(dirRad) * dist;
  // The Gaussian's visible tail (three deviations) ends at the blur radius; the
  // extra offset/safety band prevents crop-edge cuts.
  const margin = Math.ceil(blur + Math.max(Math.abs(dx), Math.abs(dy))) + 2;
  const crop = computeCrop(bbox, margin, deviceW, deviceH);
  const aux = createAuxCanvas(crop.w, crop.h);
  if (!aux) return false;
  const c = get2d(aux);
  if (!c) return false;

  paintShape(offsetPaintCtx(c, crop));
  c.save();
  // The paint callback installs the live absolute-device transform (shifted by
  // the crop origin). Recolouring is a crop-local full-surface operation, so it
  // must not inherit that transform. Otherwise the source-in rectangle moves
  // away from silhouettes positioned farther across/down the slide, producing
  // position-dependent partial or entirely missing shadows.
  c.setTransform(1, 0, 0, 1, 0, 0);
  c.globalCompositeOperation = 'source-in';
  c.fillStyle = hexToRgba(shadow.color, shadow.alpha);
  c.fillRect(0, 0, crop.w, crop.h);
  c.restore();

  liveCtx.save();
  // ECMA-376 defines the order as alignment origin, scale/skew, then offset.
  // The source aux is already in absolute device coordinates; compose the
  // page-space offset separately so it is not itself scaled or skewed.
  // Placement owns the authored shape frame.  In particular, the corner of a
  // rotated or perspective-projected shape is not the corresponding corner of
  // its post-transform AABB.  Callers that know that frame pass the exact
  // device-space anchor; bbox-based placement remains the compatibility
  // fallback for headless/custom callers that only have a silhouette box.
  const [anchorX, anchorY] = alignmentAnchor ??
    shadowAlignmentPoint(bbox, shadow.algn ?? 'b');
  const sx = shadow.sx ?? 1;
  const sy = shadow.sy ?? 1;
  const kx = Math.tan(((shadow.kx ?? 0) * Math.PI) / 180);
  const ky = Math.tan(((shadow.ky ?? 0) * Math.PI) / 180);
  liveCtx.translate(dx, dy);
  liveCtx.translate(anchorX, anchorY);
  if (effectRotation !== 0) liveCtx.rotate((effectRotation * Math.PI) / 180);
  liveCtx.transform(sx, ky, kx, sy, 0, 0);
  if (effectRotation !== 0) liveCtx.rotate((-effectRotation * Math.PI) / 180);
  liveCtx.translate(-anchorX, -anchorY);
  let source = aux, area = crop;
  // `filter` blurs what the transform has placed; WebKit's canvas shadow blurs
  // along the transformed axes. Place a scaled or skewed silhouette first.
  if (blur > 0 && !hasFilter(liveCtx) && (sx !== 1 || sy !== 1 || kx !== 0 || ky !== 0)) {
    const m = (liveCtx as CanvasRenderingContext2D).getTransform();
    const w = Math.abs(m.a) * crop.w + Math.abs(m.c) * crop.h;
    const h = Math.abs(m.b) * crop.w + Math.abs(m.d) * crop.h;
    const box = {
      x: m.a * (crop.x + crop.w / 2) + m.c * (crop.y + crop.h / 2) + m.e - w / 2,
      y: m.b * (crop.x + crop.w / 2) + m.d * (crop.y + crop.h / 2) + m.f - h / 2, w, h,
    };
    const placedArea = computeCrop(box, 0, deviceW, deviceH, margin);
    const placed = createAuxCanvas(placedArea.w, placedArea.h);
    const p = placed ? get2d(placed) : null;
    if (!placed || !p) {
      liveCtx.restore();
      return false;
    }
    offsetPaintCtx(p, placedArea).setTransform(m);
    p.drawImage(aux as CanvasImageSource, crop.x, crop.y);
    liveCtx.setTransform(1, 0, 0, 1, 0, 0);
    source = placed;
    area = placedArea;
  }
  blurSilhouetteDraws(liveCtx, shadowBlurDeviation(blur), shadow.color);
  liveCtx.drawImage(source as CanvasImageSource, area.x, area.y);
  liveCtx.restore();
  return true;
}

/**
 * Grow coverage by `reach` px, in place: the alpha of a pixel becomes 1 where its
 * distance to the covered area is less, with a 1 px ramp. `outside` measures from
 * the uncovered area instead. Partial alpha moves the edge within its pixel; it is
 * read against the strongest one, so a translucent body has the same outline.
 */
function growAlpha(data: Uint8ClampedArray, w: number, h: number, reach: number, outside: boolean): void {
  let peak = outside ? 255 : 1;
  if (!outside) for (let i = 3; i < data.length; i += 4) peak = Math.max(peak, data[i]);
  // Per pixel, the nearest covered one of its row: steps to it, and its coverage.
  const steps = new Float32Array(w * h), cover = new Float32Array(w * h);
  for (let y = 0; y < h; y++) {
    for (const [from, to, dir] of [[0, w, 1], [w - 1, -1, -1]]) {
      let run = Infinity, held = 0;
      for (let x = from; x !== to; x += dir) {
        const i = y * w + x;
        const own = outside ? 1 - data[i * 4 + 3] / peak : data[i * 4 + 3] / peak;
        run++;
        if (own > 0 && -own <= run - held) { run = 0; held = own; }
        if (dir > 0 || run - held < steps[i] - cover[i]) { steps[i] = run; cover[i] = held; }
      }
    }
  }
  const window = Math.ceil(reach) + 1;
  for (let y = 0; y < h; y++) {
    const top = Math.max(0, y - window), bottom = Math.min(h - 1, y + window);
    for (let x = 0; x < w; x++) {
      const i = y * w + x;
      let near = steps[i] - cover[i];
      if (near > -1) for (let row = top; row <= bottom; row++) {
        const at = row * w + x;
        if (steps[at] > window) continue;
        near = Math.min(near, Math.sqrt(steps[at] * steps[at] + (row - y) * (row - y)) - cover[at]);
      }
      // `near` is short of the distance to the covered edge by half a pixel, which
      // the ramp around `reach` adds again.
      data[i * 4 + 3] = 255 * Math.min(1, Math.max(0, reach - near));
    }
  }
}

/** Paint a surface of growAlpha() into device space; it covers `area`. */
type Halo = { ctx: AuxContext; draw: (target: AuxContext, originX: number, originY: number) => void };

/**
 * The coverage of what `paint` draws in `area`, grown by `reach` px and blurred.
 * It is painted straight onto a surface where `reach` is at most 4 px: the blur
 * hides the coarser grid, and the work follows the size of the shape against the
 * radius and not its pixels.
 */
function growCoverage(
  paint: PaintShape, bounds: EffectCrop, reach: number, deviation: number, outside: boolean,
): Halo | null {
  const shrink = Math.max(1, reach / 4);
  // What lies beyond the bounds is uncovered. Seen from outside it counts, so the
  // surface holds as much of it as the blur reads: an outline painted beyond the
  // geometry ends near the bounds, and its rim would stay visible there. Whole
  // steps of the grid leave every other sample where it was.
  const pad = outside ? Math.ceil(deviation * 3 / shrink) * shrink : 0;
  const area = { x: bounds.x - pad, y: bounds.y - pad, w: bounds.w + pad * 2, h: bounds.h + pad * 2 };
  const w = Math.ceil(area.w / shrink), h = Math.ceil(area.h / shrink);
  if (clampCanvasSize(w, h).clamped) return null;
  const source = createAuxCanvas(w, h), result = createAuxCanvas(w, h);
  const c = source?.getContext('2d', { willReadFrequently: true }) as AuxContext | null | undefined;
  const ctx = result ? get2d(result) : null;
  if (!source || !result || !c || !ctx) return null;
  c.imageSmoothingQuality = 'high';
  paint(offsetPaintCtx(c, area, shrink));
  const image = c.getImageData(0, 0, w, h);
  growAlpha(image.data, w, h, reach / shrink, outside);
  c.putImageData(image, 0, 0);
  ctx.save();
  // Only the alpha of the result is read.
  blurSilhouetteDraws(ctx, deviation / shrink, '000000');
  ctx.drawImage(source as CanvasImageSource, 0, 0);
  ctx.restore();
  return {
    ctx,
    draw: (target, originX, originY) => target.drawImage(
      result as CanvasImageSource, area.x - originX, area.y - originY, w * shrink, h * shrink,
    ),
  };
}

/**
 * glow — ECMA-376 §20.1.8.32, "a color blurred outline ... added outside the
 * edges of the object". PowerPoint fills a band of half the radius around the
 * object with the solid colour and lets it fall off over the same width on both
 * sides of the band's edge, so the halo ends at `rad`: from 2 to 32 pt its PDF and
 * picture exports cross half the colour at rad/2 with a deviation of rad/6.
 * Paints behind the shape, which the caller draws afterwards.
 */
export function applyGlow(
  liveCtx: AuxContext,
  paintShape: PaintShape,
  bbox: EffectBBox,
  glow: Glow,
  scale: number,
  deviceW: number,
  deviceH: number,
): void {
  const radius = emuToPx(glow.radius, scale);
  if (!(radius > 0)) return;
  // What lies up to `radius` outside the canvas still glows into it.
  const reach = Math.ceil(radius) + 2;
  const halo = growCoverage(
    paintShape, computeCrop(bbox, reach, deviceW, deviceH, reach), radius / 2, radius / 6, false,
  );
  if (!halo) return;
  halo.ctx.globalCompositeOperation = 'source-in';
  halo.ctx.fillStyle = hexToRgba(glow.color, glow.alpha);
  halo.ctx.fillRect(0, 0, halo.ctx.canvas.width, halo.ctx.canvas.height);
  halo.draw(liveCtx, 0, 0);
}

/**
 * innerShdw — ECMA-376 §20.1.8.40. "A shadow is applied within the edges of the
 * object." The shadow colour shows through where the shape's interior is NOT
 * covered by a copy of the shape moved away from the shadow's direction — i.e.
 * it hugs the inside of the edge that `dir` points to.
 *
 * Construction (on cropped device-space surfaces with effect padding):
 *   1. Capture the silhouette, then recolour it with the shadow colour.
 *   2. `destination-out` an offset + blurred copy of the silhouette. What
 *      remains is a blurred crescent inside the original edge — the inner shadow.
 *   3. `destination-in` the (un-offset, un-blurred) silhouette so the shadow is
 *      clipped to the shape interior.
 *   4. Blit over the live shape with `source-over` (drawn AFTER the fill).
 *
 * Offset uses dir (degrees clockwise from East) and dist (EMU). PowerPoint
 * gathers the shadow at the edge that `dir` points to (its PDF and picture
 * exports agree), so the copy we punch out moves the opposite way.
 */
export function applyInnerShadow(
  liveCtx: AuxContext,
  paintShape: PaintShape,
  bbox: EffectBBox,
  shadow: Shadow,
  scale: number,
  deviceW: number,
  deviceH: number,
): void {
  const layer = innerShadowLayer(paintShape, bbox, shadow, scale, deviceW, deviceH);
  if (!layer) return;
  // 4. Composite over the live shape at the crop origin.
  liveCtx.save();
  liveCtx.drawImage(layer.canvas as CanvasImageSource, layer.x, layer.y);
  liveCtx.restore();
}

function innerShadowLayer(
  paintShape: PaintShape, bbox: EffectBBox, shadow: Shadow, scale: number, deviceW: number, deviceH: number,
): { canvas: AuxCanvas; x: number; y: number } | null {
  const blur = emuToPx(shadow.blur, scale);
  const dist = emuToPx(shadow.dist, scale);
  const dirRad = (shadow.dir * Math.PI) / 180;
  const dx = -Math.cos(dirRad) * dist;
  const dy = -Math.sin(dirRad) * dist;

  // Margin: the destination-out pass blurs an offset copy of the silhouette. The
  // offset reaches |dist| beyond the bbox and the CSS blur kernel a further ~3σ =
  // blur px (see shadowBlurDeviation), so the blurred
  // offset silhouette near the bbox edge (which carves the shadow just INSIDE the
  // edge) is fully represented within bbox + (|dist| + blur). +2 px guards the
  // fractional-pixel silhouette edge. The step-3 destination-in additionally clips
  // the result to the interior (⊆ bbox), so nothing outside the crop survives.
  const margin = innerShadowMargin(shadow, scale);
  const crop = computeCrop(bbox, margin, deviceW, deviceH);
  const aux = createAuxCanvas(crop.w, crop.h);
  if (!aux) return null;
  const cReal = get2d(aux);
  if (!cReal) return null;
  const maskAux = createAuxCanvas(crop.w, crop.h);
  const mc = maskAux ? get2d(maskAux) : null;
  if (!maskAux || !mc) return null;
  // Paint geometry once. Callbacks own their fillStyle and absolute transform;
  // setting shadow color or translating before replaying them would be undone.
  // Apply color and offset/blur to the captured raster at identity instead.
  paintShape(offsetPaintCtx(mc, crop));

  // CT_InnerShadowEffect owns its color (ECMA-376 §20.1.8.40), regardless
  // of whether the mask callback fills a path or blits a geometric raster.
  cReal.drawImage(maskAux as CanvasImageSource, 0, 0);
  cReal.globalCompositeOperation = 'source-in';
  cReal.fillStyle = hexToRgba(shadow.color, shadow.alpha);
  cReal.fillRect(0, 0, crop.w, crop.h);

  // Carve with an offset/blurred mask, then clip to the unshifted interior.
  cReal.globalCompositeOperation = 'destination-out';
  cReal.save();
  blurSilhouetteDraws(cReal, shadowBlurDeviation(blur), shadow.color);
  cReal.drawImage(maskAux as CanvasImageSource, dx, dy);
  cReal.restore();
  cReal.globalCompositeOperation = 'destination-in';
  cReal.drawImage(maskAux as CanvasImageSource, 0, 0);
  return { canvas: aux, x: crop.x, y: crop.y };
}

const STROKE_CALLS = ['stroke', 'strokeRect', 'strokeText'] as const;
const FILL_CALLS = ['fill', 'fillRect', 'fillText', 'drawImage'] as const;
type Draw = (...args: unknown[]) => void;

/** Run `paint` with the target's strokes and fills replaced. */
function withDraws(
  target: AuxContext, stroke: (draw: Draw) => Draw, fill: (draw: Draw) => Draw, paint: PaintShape,
): void {
  const methods = target as unknown as Record<string, unknown>;
  const calls = [...STROKE_CALLS, ...FILL_CALLS];
  const own = calls.map((name) => Object.getOwnPropertyDescriptor(target, name));
  calls.forEach((name, index) => {
    const draw = methods[name] as Draw;
    methods[name] = (index < STROKE_CALLS.length ? stroke : fill)((...args) => draw?.apply(target, args));
  });
  try {
    paint(target);
  } finally {
    calls.forEach((name, index) => {
      const before = own[index];
      if (before) Object.defineProperty(target, name, before);
      else delete methods[name];
    });
  }
}
const same = (draw: Draw): Draw => draw;
const nothing = (): Draw => () => {};

/**
 * A painter of a body with its inner shadow. PowerPoint casts the shadow from the
 * fill alone and paints the outline over it, on slide shapes, pictures and
 * chart marks alike: the fill is equally dark at the same distance from the
 * geometry under outlines of 0, 1, 6 and 20 pt, and no outline is shaded.
 *
 * Each use runs `paintBody` once for its fills and again for its strokes, if it
 * has any above a fill. Strokes below every fill, as the outline of a picture, are
 * painted with the fills: cut at the edge of the fill, they would let the
 * background through beside it. A fill painted after another stroke covers it:
 * such strokes go through a layer in which the later fills erase them. `fillMask`
 * paints the coverage of the fill, its strokes being left out; its shadow is built
 * once.
 */
export function innerShadowPainter(
  paintBody: PaintShape,
  fillMask: PaintShape,
  bbox: EffectBBox,
  shadow: Shadow,
  scale: number,
  deviceW: number,
  deviceH: number,
): PaintShape {
  const fill: PaintShape = (target) => withDraws(target, nothing, same, fillMask);
  let shade: ReturnType<typeof innerShadowLayer> | undefined;
  return (target) => {
    if (shade === undefined) shade = innerShadowLayer(fill, bbox, shadow, scale, deviceW, deviceH);
    paintShaded(target, paintBody, shade, computeCrop(bbox, 0, deviceW, deviceH), deviceW, deviceH);
  };
}

function paintShaded(
  target: AuxContext,
  paintBody: PaintShape,
  shade: ReturnType<typeof innerShadowLayer>,
  crop: EffectCrop,
  deviceW: number,
  deviceH: number,
): void {
  let filled = false, under = 0, stroked = false, covered = false;
  withDraws(target, (draw) => (...args) => {
    if (filled) stroked = true;
    else { under++; draw(...args); }
  }, (draw) => (...args) => {
    filled = true;
    covered ||= stroked;
    draw(...args);
  }, paintBody);
  const atDevice = (paint: () => void) => {
    target.save();
    target.setTransform({ a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } as DOMMatrix);
    target.shadowColor = 'transparent';
    paint();
    target.restore();
  };
  if (shade) atDevice(() => target.drawImage(shade.canvas as CanvasImageSource, shade.x, shade.y));
  if (!stroked) return;
  const over = (): ((draw: Draw) => Draw) => {
    let skip = under;
    return (draw) => (...args) => { if (skip > 0) skip--; else draw(...args); };
  };
  const strokes = () => withDraws(target, over(), nothing, paintBody);
  const layer = covered ? createAuxCanvas(crop.w, crop.h) : null;
  const layerCtx = layer && get2d(layer);
  if (!layer || !layerCtx) {
    strokes();
    return;
  }
  withDraws(offsetPaintCtx(layerCtx, crop), over(), (draw) => (...args) => {
    const operation = layerCtx.globalCompositeOperation;
    layerCtx.globalCompositeOperation = 'destination-out';
    draw(...args);
    layerCtx.globalCompositeOperation = operation;
  }, paintBody);
  atDevice(() => target.drawImage(layer as CanvasImageSource, crop.x, crop.y));
  // No fill lies outside the box; a mitre or a cap may.
  atDevice(() => {
    target.beginPath();
    target.rect(0, 0, deviceW, deviceH);
    target.rect(crop.x, crop.y, crop.w, crop.h);
    target.clip('evenodd');
    strokes();
  });
}

/**
 * softEdge — ECMA-376 §20.1.8.53. "The edges of the shape are blurred, while the
 * fill is not affected." PowerPoint's feather lies inside the shape and ends at
 * its edge: from 2 to 32 pt, in its PDF and picture exports, the alpha is a
 * Gaussian ramp of deviation rad/3 that crosses one half 0.9 rad inside the edge,
 * so a shape smaller than twice the radius fades as a whole.
 *
 * The outside of the shape is grown inward by that distance, blurred, and taken
 * out of the painted shape. `paintMask` paints opaque geometric coverage,
 * including any painted edges and holes, independently of source opacity. When
 * omitted, `paintShape` is reused (correct only for an opaque body).
 */
export function applySoftEdge(
  liveCtx: AuxContext,
  paintShape: PaintShape,
  bbox: EffectBBox,
  softEdge: SoftEdge,
  scale: number,
  deviceW: number,
  deviceH: number,
  paintMask?: PaintShape,
): void {
  const radius = emuToPx(softEdge.radius, scale);
  if (radius <= 0) {
    // No feather: paint straight onto the live context.
    paintShape(liveCtx);
    return;
  }

  const crop = computeCrop(bbox, Math.ceil(radius) + 2, deviceW, deviceH);
  const aux = createAuxCanvas(crop.w, crop.h);
  const c = aux ? get2d(aux) : null;
  if (!aux || !c) {
    paintShape(liveCtx);
    return;
  }
  // The mask is read back, which waits for what is drawn before it: mask first.
  const outside = growCoverage(
    paintMask ?? paintShape, softEdgeSource(bbox, softEdge, scale, deviceW, deviceH), radius * 0.9, radius / 3, true,
  );
  paintShape(offsetPaintCtx(c, crop));
  if (outside) {
    c.save();
    c.setTransform(1, 0, 0, 1, 0, 0);
    c.globalCompositeOperation = 'destination-out';
    outside.draw(c, crop.x, crop.y);
    c.restore();
  }
  liveCtx.save();
  liveCtx.drawImage(aux as CanvasImageSource, crop.x, crop.y);
  liveCtx.restore();
}

/**
 * reflection — ECMA-376 §20.1.8.50. A mirrored copy of the shape rendered below
 * it, faded out by a linear alpha gradient.
 *
 * Steps:
 *   1. Paint the shape onto an aux canvas (its own silhouette + fill/stroke).
 *   2. Apply a vertical alpha gradient via `destination-in`: alpha runs from
 *      `stA` at `stPos` to `endA` at `endPos` along the (post-mirror top→bottom)
 *      ramp. With the default fadeDir=5400000 (90°, downward) the ramp is the
 *      reflection's own vertical axis.
 *   3. Blit the faded copy onto the live context under a transform that mirrors
 *      it (sx/sy), offsets it by `dist` along `dir`, and anchors it to the
 *      shape's bottom edge (algn="b" default).
 *
 * Skew (kx/ky), non-bottom alignment, fadeDir != 90°, and rotWithShape are not
 * carried by the parser model; their spec defaults are assumed (kx=ky=0,
 * algn="b", fadeDir=90°, rotWithShape=true → reflection shares the shape's
 * rotation, which the caller's transform already provides).
 */
export function applyReflection(
  liveCtx: AuxContext,
  paintShape: PaintShape,
  bbox: EffectBBox,
  reflection: Reflection,
  scale: number,
  deviceW: number,
  deviceH: number,
): void {
  // NOT cropped — the A4 bbox-sizing (see innerShadow/softEdge above) is
  // deliberately not applied here. Those two effects blit their aux back with an
  // INTEGER-offset, identity-transform drawImage — a pure pixel copy that is
  // byte-exact for any source canvas size/offset. The reflection's final blit is
  // different in kind: the mirror transform carries a FRACTIONAL translation
  // (`dist` in device px, and `bottom` itself is fractional in general), so
  // drawImage bilinear-RESAMPLES the aux as a texture. Skia's sampling near a
  // texture edge and its fixed-point sample phase depend on the source image's
  // size and offset — with a cropped aux, the crop's bottom edge sits right on
  // the stroke's bbox-overflow (the bbox excludes the stroke half-width), and
  // Linux CI produced 1–7/255 diffs on the flipped edge row that macOS did not
  // (PR #672). Feeding the mirror blit the SAME full-canvas source is the only
  // way byte-exactness holds across skia builds, so the full-size aux stays.
  const aux = createAuxCanvas(deviceW, deviceH);
  if (!aux) return;
  const c = get2d(aux);
  if (!c) return;

  const blur = emuToPx(reflection.blur, scale);

  // 1. Paint the shape onto the aux canvas, optionally blurred.
  c.save();
  if (blur > 0) c.filter = `blur(${blur}px)`;
  paintShape(c);
  c.restore();

  // 2. Fade with a vertical alpha gradient over the shape's bbox band.
  //    ECMA-376 §20.1.8.50: stA/stPos is the alpha at the START of the
  //    reflection (the edge touching the shape) and endA/endPos the END (the
  //    far edge). The reflection is mirrored about the bottom edge (step 3), so
  //    its START maps to the shape's BOTTOM row in this un-mirrored aux and its
  //    END maps upward toward the top. Build the ramp from the bottom up so the
  //    opaque stA band sits at `bottom` (→ reflection top after the flip) and
  //    fades to endA toward `top` — otherwise the visible band lands far below
  //    the shape (off-canvas for tall pictures) and the reflection disappears.
  c.save();
  c.globalCompositeOperation = 'destination-in';
  const top = bbox.y;
  const bottom = bbox.y + bbox.h;
  const grad = c.createLinearGradient(0, bottom, 0, top);
  const stPos = clamp01(reflection.stPos);
  const endPos = clamp01(reflection.endPos);
  // Offsets run 0→1 from `bottom` to `top` (the createLinearGradient axis).
  // stA holds from the bottom edge up to stPos; endA holds from endPos onward.
  grad.addColorStop(0, `rgba(0,0,0,${reflection.stA})`);
  if (stPos > 0) grad.addColorStop(stPos, `rgba(0,0,0,${reflection.stA})`);
  if (endPos < 1 && endPos > stPos) grad.addColorStop(endPos, `rgba(0,0,0,${reflection.endA})`);
  grad.addColorStop(1, `rgba(0,0,0,${reflection.endA})`);
  c.fillStyle = grad;
  c.fillRect(0, 0, deviceW, deviceH);
  c.restore();

  // 3. Blit the faded mirror under the shape. Mirror about the shape's bottom
  //    edge (algn="b"): reflect across y = bottom, then push down by `dist`.
  const dist = emuToPx(reflection.dist, scale);
  const dirRad = (reflection.dir * Math.PI) / 180;
  const offX = Math.cos(dirRad) * dist;
  const offY = Math.sin(dirRad) * dist;

  liveCtx.save();
  // Translate to the bottom edge, apply sx/sy scale (sy<0 = mirror), then
  // translate back. Anchoring at the bottom edge keeps the reflection's top
  // touching the shape's bottom before `dist` separation.
  liveCtx.translate(bbox.x + offX, bottom + offY);
  liveCtx.scale(reflection.sx, reflection.sy);
  liveCtx.translate(-(bbox.x), -bottom);
  liveCtx.drawImage(aux as CanvasImageSource, 0, 0);
  liveCtx.restore();
}

function clamp01(v: number): number {
  return v < 0 ? 0 : v > 1 ? 1 : v;
}
