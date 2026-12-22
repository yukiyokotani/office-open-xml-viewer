/**
 * Raster effects of shapes and pictures: shadow, glow, soft edge, reflection and their projected
 * geometry.
 */
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import type { ShapeElement, Shadow, Glow } from '../types';
import {
  withInheritedPatternScope, applyOuterShadow, applyInnerShadow, createRasterCoveragePaint,
  rasterEffectCoverageBounds, applySoftEdge, applyReflection, computeScene3dQuad,
  expandProjectedQuad, projectQuadPoint, createAuxCanvas, clampCanvasSize, type CameraInput,
} from '@silurus/ooxml-core';
import { emuToPx, hexToRgba } from './context.js';

function applyShadow(ctx: CanvasRenderingContext2D, shadow: Shadow | null, scale: number) {
  if (!shadow) return;
  const dirRad = (shadow.dir * Math.PI) / 180;
  const dist = emuToPx(shadow.dist, scale);
  ctx.shadowColor = hexToRgba(shadow.color, shadow.alpha);
  ctx.shadowBlur = 0;
  ctx.shadowOffsetX = Math.cos(dirRad) * dist;
  ctx.shadowOffsetY = Math.sin(dirRad) * dist;
}

/**
 * ECMA-376 §20.1.8.17 — apply glow as a coloured halo. The Canvas shadow
 * primitive is a fine fit: zero offset + the glow's blur radius produces a
 * symmetric coloured blur centred on every drawn pixel.
 */
export function applyGlow(ctx: CanvasRenderingContext2D, glow: Glow | null | undefined, scale: number) {
  if (!glow) return;
  ctx.shadowColor = hexToRgba(glow.color, glow.alpha);
  ctx.shadowBlur = emuToPx(glow.radius, scale);
  ctx.shadowOffsetX = 0;
  ctx.shadowOffsetY = 0;
}

export function clearShadow(ctx: CanvasRenderingContext2D) {
  ctx.shadowColor = 'transparent';
  ctx.shadowBlur = 0;
  ctx.shadowOffsetX = 0;
  ctx.shadowOffsetY = 0;
}

interface EffectTransform {
  a: number;
  b: number;
  c: number;
  d: number;
  e: number;
  f: number;
}

/**
 * Axis-aligned device-pixel bounds of a shape after the current Canvas
 * transform. DrawingML group transforms are already folded into that matrix;
 * effect surfaces must therefore be cropped from these transformed bounds,
 * not from the shape's group-local coordinates.
 */
export function transformedEffectBounds(
  transform: EffectTransform,
  x: number,
  y: number,
  w: number,
  h: number,
): { x: number; y: number; w: number; h: number } {
  const points = [
    { x, y },
    { x: x + w, y },
    { x, y: y + h },
    { x: x + w, y: y + h },
  ].map((point) => ({
    x: transform.a * point.x + transform.c * point.y + transform.e,
    y: transform.b * point.x + transform.d * point.y + transform.f,
  }));
  const minX = Math.min(...points.map((point) => point.x));
  const minY = Math.min(...points.map((point) => point.y));
  const maxX = Math.max(...points.map((point) => point.x));
  const maxY = Math.max(...points.map((point) => point.y));
  return { x: minX, y: minY, w: maxX - minX, h: maxY - minY };
}

export type EffectPaint = (target: CanvasRenderingContext2D) => void;

interface RasterEffects {
  shadow?: ShapeElement['shadow'];
  innerShadow?: ShapeElement['innerShadow'];
  glow?: ShapeElement['glow'];
  softEdge?: ShapeElement['softEdge'];
  reflection?: ShapeElement['reflection'];
}

const ALIGNMENT_UV: Record<NonNullable<Shadow['algn']>, readonly [number, number]> = {
  tl: [0, 0], t: [0.5, 0], tr: [1, 0],
  l: [0, 0.5], ctr: [0.5, 0.5], r: [1, 0.5],
  bl: [0, 1], b: [0.5, 1], br: [1, 1],
};

function transformPoint(transform: EffectTransform, x: number, y: number): [number, number] {
  return [
    transform.a * x + transform.c * y + transform.e,
    transform.b * x + transform.d * y + transform.f,
  ];
}

export function authoredAlignmentAnchor(
  transform: EffectTransform,
  x: number,
  y: number,
  w: number,
  h: number,
  algn: Shadow['algn'],
): [number, number] {
  const [u, v] = ownValue(ALIGNMENT_UV, algn ?? 'b') ?? ALIGNMENT_UV.b;
  return transformPoint(transform, x + u * w, y + v * h);
}

/** One surface plane for body projection, effect bounds/anchors and masks.
 * MS-OI29500 §2.1.1268 places bevelB at the extrusion base. Keep the
 * existing planar compositor's face selection, including its winding test;
 * effect dispatch must not silently move that surface back to z=0. Depth comes
 * from a prepared bottom bevel or wireframe input; this planar painter still
 * does not construct an unbeveled solid's back mesh. Quantize padding here too,
 * so cache/effect bounds include the same device-pixel margin as the raster.
 */
export function projectedSurface(
  camera: CameraInput, w: number, h: number, backDepthCss = 0,
  edgePadCss = 0, devScale = 1,
) {
  // The selected face and its effect footprint belong to one solid, including
  // when a caller supplies a rear plane without pre-binding sceneDepth.
  if (backDepthCss > (camera.sceneDepth ?? 0)) camera = { ...camera, sceneDepth: backDepthCss };
  const front = computeScene3dQuad(camera, w, h);
  const [p0, p1, , p3] = front.corners;
  const backFacing = (p1.x - p0.x) * (p3.y - p0.y) - (p1.y - p0.y) * (p3.x - p0.x) < 0;
  const quad = backFacing && backDepthCss > 0
    ? computeScene3dQuad(camera, w, h, backDepthCss) : front;
  let padDev = Math.max(0, Math.ceil(edgePadCss * devScale));
  const expanded = padDev > 0
    ? expandProjectedQuad(quad.corners, padDev / devScale / w, padDev / devScale / h) : null;
  if (!expanded) padDev = 0;
  return { face: quad.corners, corners: expanded ?? quad.corners,
    backFacing, padDev, padCss: padDev / devScale };
}

export function projectedEffectGeometry(
  camera: CameraInput,
  transform: EffectTransform,
  x: number,
  y: number,
  w: number,
  h: number,
  edgePadCss: number,
  algn: Shadow['algn'],
  backDepthCss = 0,
): { bbox: { x: number; y: number; w: number; h: number }; anchor: [number, number] } {
  const det = Math.abs(transform.a * transform.d - transform.b * transform.c);
  const devScale = det > 0 ? Math.sqrt(det) : 1;
  const { face, corners: painted } = projectedSurface(camera, w, h, backDepthCss, edgePadCss, devScale);
  const devicePoints = painted.map((point) => transformPoint(transform, x + point.x, y + point.y));
  const xs = devicePoints.map(([px]) => px);
  const ys = devicePoints.map(([, py]) => py);
  const minX = Math.min(...xs);
  const minY = Math.min(...ys);
  const maxX = Math.max(...xs);
  const maxY = Math.max(...ys);
  const [u, v] = ownValue(ALIGNMENT_UV, algn ?? 'b') ?? ALIGNMENT_UV.b;
  const projectedAnchor = projectQuadPoint(face, u, v);
  return {
    bbox: { x: minX, y: minY, w: maxX - minX, h: maxY - minY },
    anchor: projectedAnchor
      ? transformPoint(transform, x + projectedAnchor.x, y + projectedAnchor.y)
      : authoredAlignmentAnchor(transform, x, y, w, h, algn),
  };
}

/** Cache an expensive projected body for this one render call only. */
export function cacheDevicePaint(
  paint: EffectPaint,
  liveTransform: EffectTransform,
  bbox: { x: number; y: number; w: number; h: number },
  viewport?: { w: number; h: number },
  source?: CanvasRenderingContext2D,
): EffectPaint {
  const x = Math.floor(bbox.x) - 1;
  const y = Math.floor(bbox.y) - 1;
  const w = Math.max(1, Math.ceil(bbox.x + bbox.w) - x + 1);
  const h = Math.max(1, Math.ceil(bbox.y + bbox.h) - y + 1);
  // This cache is an optimization, not a rendering dependency. Do not allocate
  // a fully viewport-external or oversized projected surface: replaying the source
  // projection is slower but preserves both effect reach and the shared canvas
  // safety limits without risking an OOM/DOMException.
  if (viewport && (x + w <= 0 || y + h <= 0 || x >= viewport.w || y >= viewport.h)) return paint;
  if (clampCanvasSize(w, h).clamped) return paint;
  let canvas: ReturnType<typeof createAuxCanvas> = null;
  try {
    canvas = createAuxCanvas(w, h);
  } catch {
    return paint;
  }
  const cache = canvas?.getContext('2d') as CanvasRenderingContext2D | null;
  if (!canvas || !cache) return paint;
  cache.setTransform(
    liveTransform.a,
    liveTransform.b,
    liveTransform.c,
    liveTransform.d,
    liveTransform.e - x,
    liveTransform.f - y,
  );
  if (source) withInheritedPatternScope(source, cache, () => paint(cache), { x, y });
  else paint(cache);
  const identity = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } as DOMMatrix;
  return (target) => {
    target.save();
    target.setTransform(identity);
    target.drawImage(canvas as CanvasImageSource, x, y);
    target.restore();
  };
}

export function paintWithRasterEffects(
  ctx: CanvasRenderingContext2D,
  effects: RasterEffects,
  paintBody: EffectPaint,
  paintMask: EffectPaint,
  bbox: { x: number; y: number; w: number; h: number },
  alignmentAnchor: readonly [number, number],
  scale: number,
  effectScale: number,
  liveTransform: EffectTransform,
  hasInterior = true,
  rasterMask = false,
): void {
  const deviceW = (ctx.canvas as { width: number }).width || 0;
  const deviceH = (ctx.canvas as { height: number }).height || 0;
  const haveAux = deviceW > 0 && deviceH > 0;
  const identity = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } as DOMMatrix;
  const applyLiveTransform = (target: CanvasRenderingContext2D) => target.setTransform(liveTransform);
  const body = (target: CanvasRenderingContext2D) => {
    applyLiveTransform(target);
    withInheritedPatternScope(ctx, target, () => paintBody(target));
  };
  const mask = (target: CanvasRenderingContext2D) => {
    applyLiveTransform(target);
    withInheritedPatternScope(ctx, target, () => paintMask(target));
  };
  // Projected bodies supply the complete geometry, but their RGBA opacity
  // and color must never become an effect mask. Convert once and share the
  // dedicated coverage raster across softEdge and innerShdw.
  const coverage = rasterMask && haveAux && (effects.softEdge || effects.innerShadow)
    ? createRasterCoveragePaint(mask as never, rasterEffectCoverageBounds(
        bbox, effects, effectScale, deviceW, deviceH,
      ))
    : null;
  const haveMask = !rasterMask || Boolean(coverage);
  let nativeShadowFallback = false;
  if (effects.shadow && haveAux) {
    ctx.save();
    ctx.setTransform(identity);
    nativeShadowFallback = !applyOuterShadow(
      ctx,
      body as never,
      bbox,
      effects.shadow,
      effectScale,
      deviceW,
      deviceH,
      Math.atan2(liveTransform.b, liveTransform.a) * 180 / Math.PI,
      alignmentAnchor,
    );
    ctx.restore();
  } else if (effects.shadow) {
    nativeShadowFallback = true;
  }
  if (effects.reflection && haveAux) {
    ctx.save();
    ctx.setTransform(identity);
    applyReflection(ctx, body as never, bbox, effects.reflection, effectScale, deviceW, deviceH);
    ctx.restore();
  }
  if (nativeShadowFallback) applyShadow(ctx, effects.shadow ?? null, scale);
  else if (effects.glow) applyGlow(ctx, effects.glow, scale);

  if (effects.softEdge && haveAux && haveMask) {
    ctx.save();
    ctx.setTransform(identity);
    applySoftEdge(
      ctx,
      body as never,
      bbox,
      effects.softEdge,
      effectScale,
      deviceW,
      deviceH,
      (coverage ?? mask) as never,
    );
    ctx.restore();
  } else {
    paintBody(ctx);
  }
  if (nativeShadowFallback || effects.glow) clearShadow(ctx);

  if (effects.innerShadow && hasInterior && haveAux && haveMask) {
    ctx.save();
    ctx.setTransform(identity);
    applyInnerShadow(
      ctx,
      (coverage ?? mask) as never,
      bbox,
      effects.innerShadow,
      effectScale,
      deviceW,
      deviceH,
    );
    ctx.restore();
  }
}
