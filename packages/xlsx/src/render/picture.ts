/** Worksheet pictures: cache keys and effect frames of their sources, and painting. */
import {
  blipPixelEffectsKey, imageEffectFrame, stretchedSourceFrame, type BlipEffect,
  type BlipPixelEffects, paintOptionalImagePlaceholder, withDrawingMLShapeTransform,
  drawImageCropped, EMU_PER_PT,
} from '@silurus/ooxml-core';
import type { Worksheet, ShapeInfo, ImageAnchor, Duotone } from '../types.js';
import type { GridAxisGeometry } from '../internal/grid-axis-geometry.js';
import { resolveWorksheetAnchorRect } from '../internal/initial-anchor-sizes.js';
import { isOptionalImageUnavailable } from '../internal/optional-image-fallback.js';
import { rotatedImageBounds } from '../internal/image-anchor-transform.js';
import { sheetAnchoredRectX, sheetXForCol, sheetYForRow } from './sheet-position.js';

/** Cache key for a decoded image in the shared `loadedImages` map. A plain
 *  picture is keyed by its zip `imagePath`; a picture carrying a `<a:duotone>`
 *  effect (ECMA-376 §20.1.8.23) is keyed by the path PLUS both resolved endpoint
 *  colours, so a recoloured bitmap is cached and looked up separately from the
 *  raw blip. The render-orchestrator's `prefetchImages` stores each decoded
 *  source under this exact key, and the renderer computes it per anchor for the
 *  synchronous lookup. Kept here (not in the orchestrator) so both the
 *  synchronous renderer and the async orchestrator share one definition without
 *  a circular import. */
/** Painted extent of an effect-grown source drawn into a frame rectangle,
 *  or null when the source has no effect outset. */
function effectOutsetRect(
  img: CanvasImageSource, x: number, y: number, w: number, h: number,
): { x: number; y: number; width: number; height: number } | null {
  const frame = imageEffectFrame(img);
  if (!frame || !(frame.width > 0) || !(frame.height > 0)) return null;
  const size = img as { width: number; height: number };
  const sx = w / frame.width, sy = h / frame.height;
  return { x: x - frame.x * sx, y: y - frame.y * sy, width: size.width * sx, height: size.height * sy };
}

/** Axis-aligned bounds of `rect` after the picture's flips and rotation
 *  about the authored frame centre (cx, cy) — the transform paint applies,
 *  so an asymmetric effect outset is culled where it is actually painted. */
function transformedBoundsAbout(
  rect: { x: number; y: number; width: number; height: number },
  cx: number, cy: number, rotationDeg: number, flipH: boolean, flipV: boolean,
): { x: number; y: number; width: number; height: number } {
  const r = rotationDeg * Math.PI / 180, cos = Math.cos(r), sin = Math.sin(r);
  let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
  for (const [px, py] of [[rect.x, rect.y], [rect.x + rect.width, rect.y],
    [rect.x, rect.y + rect.height], [rect.x + rect.width, rect.y + rect.height]] as const) {
    const dx = (px - cx) * (flipH ? -1 : 1), dy = (py - cy) * (flipV ? -1 : 1);
    const x = cx + dx * cos - dy * sin, y = cy + dx * sin + dy * cos;
    minX = Math.min(minX, x); minY = Math.min(minY, y);
    maxX = Math.max(maxX, x); maxY = Math.max(maxY, y);
  }
  return { x: minX, y: minY, width: maxX - minX, height: maxY - minY };
}

export function imageCacheKey(
  imagePath: string,
  transform?: Duotone | BlipPixelEffects | null,
  frame?: XlsxPictureEffectFrame,
): string {
  if (!transform) return imagePath;
  // An ordered CT_Blip chain (§20.1.8.13) is keyed by an unambiguous tuple of
  // the path, the shared structural effect key (which includes the host
  // orientation) and the physical frame, because spatial effects such as blur
  // (§20.1.8.15) are measured in EMUs. A lone duotone keeps its established
  // colour-suffixed key.
  if ('effects' in transform) {
    const { widthPt, heightPt } = blipEffectFramePt(frame);
    return JSON.stringify(['blip', imagePath, blipPixelEffectsKey(transform), widthPt, heightPt]);
  }
  return `${imagePath}|duo:${transform.clr1}:${transform.clr2}`;
}

/** Authored geometry of a worksheet picture that its CT_Blip effects are
 *  evaluated against: the picture's own extent in EMUs and its host
 *  rotation/flips (§20.1.8.45/.49 rotWithShape semantics in core). */
export interface XlsxPictureEffectFrame {
  readonly cx: number;
  readonly cy: number;
  readonly srcRect?: Readonly<{ l: number; t: number; r: number; b: number }> | null;
  readonly rotation?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
}

/** Physical effect frame in points. Library policy: the frame is the
 *  authored picture extent (`a:xfrm/a:ext`, else the anchor `xdr:ext`), not
 *  the zoom-dependent display rectangle, so a radius in EMUs covers the same
 *  share of the picture at every zoom and the cache identity stays stable.
 *  Without an authored extent the core falls back to 96 DPI source pixels. */
export function blipEffectFramePt(frame?: XlsxPictureEffectFrame): { widthPt: number; heightPt: number } {
  if (!(frame && Number.isFinite(frame.cx) && Number.isFinite(frame.cy) && frame.cx > 0 && frame.cy > 0)) {
    return { widthPt: 0, heightPt: 0 };
  }
  // The srcRect window is stretched over the picture, so the full source
  // frame is the picture extent divided by the visible source fraction.
  const full = stretchedSourceFrame(frame.cx / EMU_PER_PT, frame.cy / EMU_PER_PT, frame.srcRect, null);
  return { widthPt: full.width, heightPt: full.height };
}

/** Effect frame of a top-level picture anchor. */
export function imageAnchorEffectFrame(anchor: ImageAnchor): XlsxPictureEffectFrame {
  const native = anchor.nativeExtCx > 0 && anchor.nativeExtCy > 0;
  return {
    cx: native ? anchor.nativeExtCx : anchor.anchorExtCx ?? 0,
    cy: native ? anchor.nativeExtCy : anchor.anchorExtCy ?? 0,
    srcRect: anchor.srcRect ?? null,
    rotation: anchor.rotation ?? 0,
    flipH: anchor.flipH ?? false,
    flipV: anchor.flipV ?? false,
  };
}

/** Effect frame of a picture leaf inside a group: its normalized share of the
 *  group's authored extent, with the leaf's own rotation/flips. */
export function groupLeafEffectFrame(
  group: { readonly nativeExtCx: number; readonly nativeExtCy: number },
  shape: ShapeInfo,
): XlsxPictureEffectFrame {
  return {
    cx: group.nativeExtCx * shape.w,
    cy: group.nativeExtCy * shape.h,
    srcRect: shape.geom.type === 'image' ? shape.geom.srcRect ?? null : null,
    rotation: shape.rot,
    flipH: shape.flipH,
    flipV: shape.flipV,
  };
}

/** Decode-time pixel transform of a worksheet picture: its ordered CT_Blip
 *  effects (each duotone with its own palette, alpha effects in place) when it
 *  carries any, otherwise just the lone duotone. Shared by the synchronous
 *  lookup and the async decoder so both compute the same cache key. */
export function imagePixelTransform(image: {
  readonly duotone?: Duotone | null;
  readonly blipEffects?: readonly BlipEffect[] | null;
}, frame?: XlsxPictureEffectFrame): Duotone | BlipPixelEffects | null {
  return image.blipEffects?.length
    ? {
        effects: image.blipEffects,
        duotone: image.duotone ?? null,
        hostRotation: frame?.rotation ?? 0,
        hostFlipH: frame?.flipH ?? false,
        hostFlipV: frame?.flipV ?? false,
      }
    : image.duotone ?? null;
}


// ────────────────────────────────────────────────────────────────
// Image anchors  (ECMA-376 §20.5, <xdr:twoCellAnchor>)
// ────────────────────────────────────────────────────────────────

export function renderImages(
  ctx: CanvasRenderingContext2D,
  ws: Worksheet,
  colAxis: GridAxisGeometry,
  rowAxis: GridAxisGeometry,
  loadedImages: Map<string, CanvasImageSource | null>,
  cs: number,
  startRow: number,
  startCol: number,
  scrollOffsetX: number,
  scrollOffsetY: number,
  scrollAreaX: number,
  scrollAreaY: number,
  scrollAreaW: number,
  scrollAreaH: number,
  rtl: boolean,
  canvasW: number,
  anchors: readonly ImageAnchor[] = ws.images,
): void {
  if (scrollAreaW <= 0 || scrollAreaH <= 0) return;

  // Sheet-space origin of the current scroll viewport's first visible cell
  const scrollOriginSheetX = sheetXForCol(colAxis, startCol);
  const scrollOriginSheetY = sheetYForRow(rowAxis, startRow);

  ctx.save();
  ctx.beginPath();
  const clipX = sheetAnchoredRectX(scrollAreaX, scrollAreaW, canvasW, rtl);
  ctx.rect(clipX, scrollAreaY, scrollAreaW, scrollAreaH);
  ctx.clip();

  for (const anchor of anchors) {
    // A `<a:duotone>` picture was recoloured at decode time and cached under a
    // colour-suffixed key (§20.1.8.23); look it up with the same key.
    const effectFrame = imageAnchorEffectFrame(anchor);
    const lookupKey = imageCacheKey(anchor.imagePath, imagePixelTransform(anchor, effectFrame), effectFrame);
    const img = loadedImages.get(lookupKey);
    const tiffUnavailable = isOptionalImageUnavailable(loadedImages, lookupKey, 'tiff');
    if (!img && !tiffUnavailable) continue;

    // One resolver owns the display rectangle for paint, hit-testing and
    // culling/decode. The normative anchor facts and the library policies
    // (tagged initial rect, untagged compatibility) are documented in
    // internal/cell-anchor-geometry.ts.
    const {
      x: imgSheetX1, y: imgSheetY1, width: imgW, height: imgH,
    } = resolveWorksheetAnchorRect(ws, anchor, colAxis, rowAxis, cs);
    if (imgW <= 0 || imgH <= 0) continue;

    // Translate to canvas coordinates of the scrollable viewport
    const logicalCanvasX = scrollAreaX + (imgSheetX1 - scrollOriginSheetX) - scrollOffsetX;
    const canvasX = sheetAnchoredRectX(logicalCanvasX, imgW, canvasW, rtl);
    const canvasY = scrollAreaY + (imgSheetY1 - scrollOriginSheetY) - scrollOffsetY;

    // A rotated rectangle can intersect the viewport even when its unrotated
    // box does not. Flips preserve the same axis-aligned bounds.
    // A prepared CT_Blip effect can extend beyond the authored frame (blur
    // grow, glow, shadow); cull by the painted extent, not the frame alone.
    const outset = img && !anchor.srcRect ? effectOutsetRect(img, canvasX, canvasY, imgW, imgH) : null;
    const bounds = outset
      ? transformedBoundsAbout(outset, canvasX + imgW / 2, canvasY + imgH / 2,
        anchor.rotation ?? 0, anchor.flipH ?? false, anchor.flipV ?? false)
      : rotatedImageBounds({ x: canvasX, y: canvasY, width: imgW, height: imgH }, anchor.rotation);
    if (bounds.x + bounds.width <= clipX || bounds.x >= clipX + scrollAreaW) continue;
    if (bounds.y + bounds.height <= scrollAreaY || bounds.y >= scrollAreaY + scrollAreaH) continue;

    // ECMA-376 §20.1.8.6 `<a:alphaModFix>`: scale the picture's opacity so it
    // composites over the cells beneath it. Saved/restored so it never leaks
    // into a later anchor's draw.
    const paint = () => {
      if (img) {
        drawImageCropped(ctx, img, anchor.srcRect, canvasX, canvasY, imgW, imgH);
      } else {
        paintOptionalImagePlaceholder(ctx, 'tiff', {
          x: canvasX, y: canvasY, width: imgW, height: imgH,
        });
      }
    };
    const paintWithAlpha = () => {
      if (anchor.alpha != null && anchor.alpha < 1) {
        ctx.save();
        try {
          ctx.globalAlpha = anchor.alpha;
          paint();
        } finally {
          ctx.restore();
        }
      } else {
        paint();
      }
    };
    const rotation = anchor.rotation ?? 0;
    const flipH = anchor.flipH ?? false;
    const flipV = anchor.flipV ?? false;
    if (rotation === 0 && !flipH && !flipV) {
      paintWithAlpha();
    } else {
      withDrawingMLShapeTransform(ctx, {
        rect: { x: canvasX, y: canvasY, w: imgW, h: imgH },
        geometry: { kind: 'preset', name: 'rect', adjustments: [] },
        fill: null,
        stroke: null,
        transform: { rotationDeg: rotation, flipH, flipV },
      }, paintWithAlpha);
    }
  }

  ctx.restore();
}
