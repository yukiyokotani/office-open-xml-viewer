/**
 * Glyph paint and text decorations: gradient text, highlight, underline, strike and run
 * reflection.
 */
import {
  measurePaintBounds, crispOffset, resolveFill as resolveFillCore, withInheritedPatternScope,
  EMU_PER_PT as PT_TO_EMU, createAuxCanvas, MAX_CANVAS_DIMENSION, MAX_CANVAS_AREA, highlightBox,
  drawUnderline, DECORATION_LINE_WIDTH_EM, STRIKE_RISE_EM,
} from '@silurus/ooxml-core';
import { paintDistanceAwareReflectionBlur } from '../reflection-blur';
import type { PowerPointFaceMetrics } from '../powerpoint-line-metrics.js';
import { emuToPx } from './context.js';
import { transformedEffectBounds } from './effects.js';
import type { LayoutSegment } from './text-model.js';

/**
 * Paint a run's text-highlight (marker) box behind the glyphs.
 * ECMA-376 §21.1.2.3.4 — `<a:rPr><a:highlight>`. Called before the glyphs are
 * drawn so they (and any underline / strikethrough) sit on top, and before any
 * shadow is set on the context so the box itself isn't shadowed. `width` is the
 * glyph advance computed by the caller (it differs between the normal and
 * tab-stop paths only by the justification stretch added to it). Restore the
 * resolved glyph paint, which may be a CanvasPattern, before the subsequent
 * fillText.
 *
 * With the face's #1610 metrics, the band is the face's measured glyph box
 * (powerpoint-line-metrics.ts) ending at the bottom of the run's 1.2 x size
 * line box: Windows PowerPoint 16.0.20430 #1896 controls (Arial, Times New
 * Roman, Calibri at 48 pt, mixed sizes, lnSpc 150 %). Otherwise the shared
 * `highlightBox` library band applies.
 */
export function paintHighlight(
  ctx: CanvasRenderingContext2D,
  x: number,
  baseline: number,
  width: number,
  fontPx: number,
  highlight: string,
  glyphPaint: string | CanvasGradient | CanvasPattern,
  metric?: PowerPointFaceMetrics,
): void {
  const glyph = metric?.glyph;
  const { top, height } = metric && glyph
    ? (() => {
        const bottom = baseline + 1.2 * fontPx * (1 - metric.share);
        const extent = (glyph.ascent + glyph.descent) * fontPx;
        return { top: bottom - extent, height: extent };
      })()
    : highlightBox(baseline, fontPx);
  ctx.fillStyle = highlight;
  ctx.fillRect(x, top, width, height);
  ctx.fillStyle = glyphPaint;
}

// The run-underline painter `drawUnderline` (ECMA-376 §20.1.10.82
// ST_TextUnderlineType) was hoisted to core (`@silurus/ooxml-core`
// `drawUnderline`) so the docx renderer can share the exact same geometry /
// dash dispatch; it is imported at the top of this file and its behaviour is
// byte-identical to the former local copy.

/** DrawingML underline (§20.1.10.82, §21.1.2.3.9). Horizontal runs use
 * their drawing size; stacked text supplies its column's common size/frame. */
export function paintRunUnderline(ctx: CanvasRenderingContext2D, seg: LayoutSegment,
  x: number, baseline: number, width: number, glyphPaint: string | CanvasGradient | CanvasPattern,
  scale: number, dpr: number, drawSizePx = seg.drawSizePx ?? seg.sizePx): void {
  if (seg.underline && !seg.underlineLineNoFill
    && (!seg.noFill || seg.underlineFill || seg.underlineColor || seg.underlineLine?.fill)) {
    // §21.1.2.3.13 uFillTx follows the actual glyph fill (including
    // pattFill), while §21.1.2.3.12 uFill supplies its own fill choice.
    // Office PDF shows a separately chosen underline pattern on the
    // same slide-aligned grid.
    const underlinePaint = seg.underlineFill
      ? resolveFillCore(seg.underlineFill, ctx, x, baseline, width, drawSizePx * DECORATION_LINE_WIDTH_EM,
          0, scale * PT_TO_EMU) ?? 'rgba(0,0,0,0)'
      : seg.underlineLine?.fill
        ? resolveFillCore(seg.underlineLine.fill, ctx, x, baseline, width,
            drawSizePx * DECORATION_LINE_WIDTH_EM, 0, scale * PT_TO_EMU) ?? 'rgba(0,0,0,0)'
        : seg.underlineColor ?? glyphPaint;
    // Library geometry for every face (core text/underline.ts): the face's
    // own post/OS/2 decoration tables are not observable through Canvas.
    drawUnderline(ctx, x, baseline, width, drawSizePx,
      underlinePaint, seg.underlineStyle, dpr,
      seg.underlineLine?.width ? emuToPx(seg.underlineLine.width, scale) : undefined);
  }
}

export function paintRunStrike(ctx: CanvasRenderingContext2D, seg: LayoutSegment,
  x: number, baseline: number, width: number, glyphPaint: string | CanvasGradient | CanvasPattern,
  dpr: number): void {
  const drawSizePx = seg.drawSizePx ?? seg.sizePx;
  if (seg.strikethrough && !seg.noFill) {
    // Library geometry for every face: the face's own OS/2 strikeout is not
    // observable through Canvas.
    const lineW = Math.max(1, drawSizePx * DECORATION_LINE_WIDTH_EM);
    ctx.strokeStyle = glyphPaint;
    ctx.lineWidth = lineW;
    ctx.setLineDash([]);
    // Crispness nudge (see crispOffset): the strike is a horizontal stroke;
    // an odd device-pixel width is centered on one device row by snapping its
    // y onto the nearest crisp device position (otherwise it straddles two
    // rows → blurry). Snap each line from its own y.
    // Strike rise and width: core library policy (see text/underline.ts).
    const yMid = baseline - drawSizePx * STRIKE_RISE_EM;
    if (seg.strikeDouble) {
      // Two parallel lines straddling the strike position, 0.9 line widths
      // from it (library policy; ST_TextStrikeType §20.1.10.79 `dblStrike`
      // gives no spacing).
      const offset = lineW * 0.9;
      const yUp = yMid - offset;
      const yDn = yMid + offset;
      ctx.beginPath();
      ctx.moveTo(x, yUp + crispOffset(yUp, lineW, dpr));
      ctx.lineTo(x + width, yUp + crispOffset(yUp, lineW, dpr));
      ctx.moveTo(x, yDn + crispOffset(yDn, lineW, dpr));
      ctx.lineTo(x + width, yDn + crispOffset(yDn, lineW, dpr));
      ctx.stroke();
    } else {
      const sy = yMid + crispOffset(yMid, lineW, dpr);
      ctx.beginPath();
      ctx.moveTo(x, sy);
      ctx.lineTo(x + width, sy);
      ctx.stroke();
    }
  }
}

/** Horizontal text uses the same frame for both decorations. */
export function paintRunDecorations(ctx: CanvasRenderingContext2D, seg: LayoutSegment,
  x: number, baseline: number, width: number, glyphPaint: string | CanvasGradient | CanvasPattern,
  scale: number, dpr: number): void {
  paintRunUnderline(ctx, seg, x, baseline, width, glyphPaint, scale, dpr);
  paintRunStrike(ctx, seg, x, baseline, width, glyphPaint, dpr);
}

export type GlyphGradientFrame = { x: number; y: number; w: number; h: number };

export type TextPaint = string | CanvasGradient | CanvasPattern;

/** Resolve a run once per destination canvas. Effects and decorations consume
 * this same paint; a reflection's auxiliary canvas resolves the same source
 * again inside its inherited slide coordinate scope. */
export function resolveSegmentTextPaint(
  ctx: CanvasRenderingContext2D,
  seg: LayoutSegment,
  x: number,
  baseline: number,
  scale: number,
  frame?: GlyphGradientFrame,
  paintBounds?: GlyphGradientFrame,
): TextPaint {
  if (seg.gradientFill) {
    // ECMA-376 §20.1.8.33 gradFill and §21.1.2.3.9 rPr fills.
    // PowerPoint control export: the glyph ramp rotates with the text for
    // either rotWithShape value. Native Canvas ramps clamp outside the frame
    // where Office mirrors the ramp.
    if (!frame) return 'transparent';
    return resolveFillCore(seg.gradientFill, ctx, frame.x, frame.y,
      frame.w, frame.h, 0, scale * PT_TO_EMU, undefined, undefined, paintBounds) ?? 'transparent';
  }
  return seg.patternFill
    ? resolveFillCore(seg.patternFill, ctx, x, baseline, 0, 0, 0, scale * PT_TO_EMU) ?? seg.color
    : seg.color;
}

/** Colour a glyph mask in the line/warp frame. Canvas applies the draw-time
 * transform to gradient coordinates, so using the ramp inside each glyph's
 * rotation or strip shear would move it with that glyph. */
export function colorGlyphMask(
  ctx: CanvasRenderingContext2D,
  w: number, h: number,
  paint: TextPaint,
): void {
  const bounds = transformedEffectBounds(ctx.getTransform().inverse(), 0, 0, w, h);
  ctx.globalCompositeOperation = 'source-in';
  ctx.fillStyle = paint;
  ctx.fillRect(bounds.x, bounds.y, bounds.w, bounds.h);
}

export function paintTransformedGradientText(
  ctx: CanvasRenderingContext2D,
  paintMask: (target: CanvasRenderingContext2D) => void,
  paint: TextPaint,
  toFrame?: (target: CanvasRenderingContext2D) => void,
): void {
  const base = ctx.getTransform?.();
  const drawDirect = () => {
    // Hosts without scratch-canvas support still paint the ramp, with the
    // per-glyph transform applied to it along with the ink.
    ctx.save();
    ctx.fillStyle = ctx.strokeStyle = paint;
    paintMask(ctx);
    ctx.restore();
  };
  if (!base || typeof base.inverse !== 'function') {
    drawDirect();
    return;
  }
  const draw = (target: CanvasRenderingContext2D, transform: DOMMatrix) => {
    target.setTransform(transform);
    target.font = ctx.font;
    target.textAlign = ctx.textAlign;
    target.textBaseline = ctx.textBaseline;
    target.direction = ctx.direction;
    target.lineWidth = ctx.lineWidth;
    target.lineJoin = ctx.lineJoin;
    target.miterLimit = ctx.miterLimit;
    paintMask(target);
  };
  const ink = measurePaintBounds(ctx, target => draw(target, base));
  if (!ink) {
    drawDirect();
    return;
  }
  const x = Math.floor(ink.x) - 1;
  const y = Math.floor(ink.y) - 1;
  const w = Math.ceil(ink.x + ink.w) + 1 - x;
  const h = Math.ceil(ink.y + ink.h) + 1 - y;
  const canvas = w <= MAX_CANVAS_DIMENSION && h <= MAX_CANVAS_DIMENSION && w * h <= MAX_CANVAS_AREA
    ? createAuxCanvas(w, h) : null;
  const mask = canvas?.getContext('2d') as CanvasRenderingContext2D | null;
  if (!canvas || !mask) {
    drawDirect();
    return;
  }
  const shifted = base.translate(0, 0);
  shifted.e -= x;
  shifted.f -= y;
  draw(mask, shifted);
  mask.setTransform(shifted);
  toFrame?.(mask);
  colorGlyphMask(mask, w, h, paint);
  ctx.save();
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.drawImage(canvas, x, y);
  ctx.restore();
}

/**
 * Paint one text segment's DrawingML reflection in a bbox-sized device-pixel
 * surface. Shape/picture reflections deliberately use the full-canvas core
 * helper for long-standing VRT stability, but doing that once per text segment
 * would allocate a slide-sized canvas for every reflected run. Text reflection
 * is new, so keep its working set proportional to the glyph bounds.
 *
 * The callback paints in absolute device coordinates after the crop offset has
 * been folded into its transform. The final mirror is therefore composited at
 * identity, exactly like the shape effect pipeline.
 */
export function applyTextRunReflection(
  liveCtx: CanvasRenderingContext2D,
  paintText: (ctx: CanvasRenderingContext2D) => void,
  bbox: { x: number; y: number; w: number; h: number },
  reflection: import('@silurus/ooxml-core').Reflection,
  effectScale: number,
  liveTransform: DOMMatrix,
  deviceW: number,
  deviceH: number,
): void {
  const blur = Math.max(0, reflection.blur * effectScale);
  const margin = Math.ceil(blur * 3) + 2;
  const cropX = Math.max(0, Math.floor(bbox.x - margin));
  const cropY = Math.max(0, Math.floor(bbox.y - margin));
  const cropRight = Math.min(deviceW, Math.ceil(bbox.x + bbox.w + margin));
  const cropBottom = Math.min(deviceH, Math.ceil(bbox.y + bbox.h + margin));
  const cropW = Math.max(1, cropRight - cropX);
  const cropH = Math.max(1, cropBottom - cropY);
  const source = createAuxCanvas(cropW, cropH);
  const sourceCtx = source?.getContext('2d') as CanvasRenderingContext2D | null;
  if (!source || !sourceCtx) return;

  sourceCtx.save();
  sourceCtx.setTransform(
    liveTransform.a,
    liveTransform.b,
    liveTransform.c,
    liveTransform.d,
    liveTransform.e - cropX,
    liveTransform.f - cropY,
  );
  // The reflection source is cropped in device space. Carry the slide pattern
  // frame into that crop so a patterned glyph keeps its original tile phase.
  withInheritedPatternScope(liveCtx, sourceCtx, () => paintText(sourceCtx), { x: cropX, y: cropY });
  sourceCtx.restore();

  const localTop = bbox.y - cropY;
  const localBottom = localTop + bbox.h;
  let aux = source;
  let auxCtx = sourceCtx;
  if (blur > 0) {
    const progressive = createAuxCanvas(cropW, cropH);
    const progressiveCtx = progressive?.getContext('2d') as CanvasRenderingContext2D | null;
    if (progressive && progressiveCtx) {
      aux = progressive;
      auxCtx = progressiveCtx;
    }
  }
  if (aux !== source) {
    paintDistanceAwareReflectionBlur(
      auxCtx,
      source,
      { x: bbox.x - cropX, y: localTop, w: bbox.w, h: bbox.h },
      blur,
      cropW,
    );
  }
  const stPos = Math.max(0, Math.min(1, reflection.stPos));
  const endPos = Math.max(0, Math.min(1, reflection.endPos));
  // Chromium's OffscreenCanvas clears the destination for a gradient-filled
  // `destination-in` pass (the equivalent HTMLCanvas path works), making
  // worker-rendered reflections disappear. This surface contains only freshly
  // rasterized text, so it is origin-clean: apply the alpha ramp directly to
  // its pixel alpha. The work is bounded to the cropped glyph box, not the
  // entire slide.
  const span = Math.max(1, localBottom - localTop);
  try {
    const pixels = auxCtx.getImageData(0, 0, cropW, cropH);
    for (let row = 0; row < cropH; row++) {
      const position = Math.max(0, Math.min(1, (localBottom - (row + 0.5)) / span));
      let alpha: number;
      if (position <= stPos) alpha = reflection.stA;
      else if (position >= endPos || endPos <= stPos) alpha = reflection.endA;
      else {
        const t = (position - stPos) / (endPos - stPos);
        alpha = reflection.stA + (reflection.endA - reflection.stA) * t;
      }
      const factor = Math.max(0, Math.min(1, alpha));
      for (let offset = row * cropW * 4 + 3; offset < (row + 1) * cropW * 4; offset += 4) {
        pixels.data[offset] = Math.round(pixels.data[offset] * factor);
      }
    }
    auxCtx.putImageData(pixels, 0, 0);
  } catch {
    // Text surfaces should remain origin-clean. If a host canvas implementation
    // cannot expose pixels, keep a uniformly faded reflection instead of
    // dropping the authored effect entirely.
    auxCtx.save();
    auxCtx.globalCompositeOperation = 'destination-in';
    auxCtx.fillStyle = `rgba(0,0,0,${Math.max(0, Math.min(1, reflection.stA))})`;
    auxCtx.fillRect(0, 0, cropW, cropH);
    auxCtx.restore();
  }

  const dist = reflection.dist * effectScale;
  const dirRad = (reflection.dir * Math.PI) / 180;
  const bottom = bbox.y + bbox.h;
  liveCtx.save();
  liveCtx.setTransform(1, 0, 0, 1, 0, 0);
  liveCtx.translate(
    bbox.x + Math.cos(dirRad) * dist,
    bottom + Math.sin(dirRad) * dist,
  );
  liveCtx.scale(reflection.sx, reflection.sy);
  liveCtx.translate(-bbox.x, -bottom);
  liveCtx.drawImage(aux as CanvasImageSource, cropX, cropY);
  liveCtx.restore();
}
