/** Blip fills: cache keys, decode options, tiling and the prepared fill of a shape. */
import type { PictureElement, TileInfo, ImageFill } from '../types';
import {
  EMU_PER_INCH, createAuxCanvas, MAX_CANVAS_DIMENSION, MAX_CANVAS_AREA,
  imageEffectError, imageEffectOutsetPeriods, imageEffectFrame, stretchedSourceFrame,
  duotoneCacheKey, type BlipPixelEffects, drawImageCropped, sourceRasterTargetSize,
  OoxmlDecodedImageLimitError, MAX_IMAGE_EFFECT_PASSES, MAX_IMAGE_EFFECT_PIXEL_WORK, OoxmlError,
  inspectCachedRasterSource, getCachedPaintSurface,
  type SvgImageSource, type DecodedImageTargetPlan, type RasterBlobInspection,
} from '@silurus/ooxml-core';
import { emuToPx, type PreparedShapeFill } from './context.js';

export function rasterTargetOptions(
  widthCssPx: number,
  heightCssPx: number,
  dpr: number,
  srcRect?: PictureElement['srcRect'],
): { targetWidthPx: number; targetHeightPx: number } | undefined {
  const target = sourceRasterTargetSize(
    Math.abs(widthCssPx * dpr),
    Math.abs(heightCssPx * dpr),
    srcRect,
  );
  return target
    ? { targetWidthPx: target.width, targetHeightPx: target.height }
    : undefined;
}

export type PlannedRasterOptions = {
  targetWidthPx: number;
  targetHeightPx: number;
  maxRetainedPixels: number;
};

/** Authored effect diagnostics are terminal even at image decode/fallback
 * boundaries. Containing them as a missing image would silently accept only
 * part of a CT_Blip chain. Resource and codec failures keep their own policy. */
export function isUnsupportedBlipEffectError(error: unknown): boolean {
  return error instanceof OoxmlError && error.code === 'unsupported-image-effect';
}

/** The decode-time pixel transform of a blip: its ordered CT_Blip effects
 *  (with the duotone at its position) when it carries any, otherwise just the
 *  duotone, so a duotone-only or plain picture keeps its existing cache key. */
export type BlipHostOrientation = { readonly rotation?: number; readonly flipH?: boolean; readonly flipV?: boolean };

export function pixelTransform(blip: BlipHostOrientation & {
  readonly rotWithShape?: boolean;
  readonly duotone?: import('@silurus/ooxml-core').Duotone | null;
  readonly blipEffects?: readonly import('@silurus/ooxml-core').BlipEffect[] | null;
  readonly tile?: unknown;
  readonly dpi?: number;
}, host: BlipHostOrientation = blip): import('@silurus/ooxml-core').Duotone | BlipPixelEffects | undefined {
  if (!blip.blipEffects?.length) return blip.duotone ?? undefined;
  // §20.1.8.58: a tile's physical size is set by its DPI, not by the containing
  // shape, so a tiled chain samples the source at that DPI (hosts then pass no
  // shape extent, see tiledEffectExtent).
  const tiledEmuPerPixel = blip.tile && blip.dpi ? EMU_PER_INCH / blip.dpi : undefined;
  return { effects: blip.blipEffects, duotone: blip.duotone ?? null,
    // §20.1.8.14: effects belong to the image-fill brush. If its
    // painter counter-rotates the brush, its net host rotation is zero;
    // using the containing shape's rotation here cancels it a second time.
    hostRotation: blip.rotWithShape === false ? 0 : host.rotation, hostFlipH: host.flipH, hostFlipV: host.flipV,
    ...(tiledEmuPerPixel === undefined ? {} : { emuPerPixelX: tiledEmuPerPixel, emuPerPixelY: tiledEmuPerPixel }) };
}

/** Physical extent passed to the shared effect loader: none for a tiled
 * effect chain (sampled at the tile's DPI, see pixelTransform), else the frame. */
export function tiledEffectExtent(
  fill: { readonly tile?: unknown; readonly blipEffects?: readonly unknown[] | null },
  widthPt: number, heightPt: number,
): { widthPt: number; heightPt: number } {
  return fill.tile && fill.blipEffects?.length ? { widthPt: 0, heightPt: 0 } : { widthPt, heightPt };
}

export function imagePlanKey(
  path: string,
  duotone?: import('@silurus/ooxml-core').Duotone | BlipPixelEffects | null,
): string {
  return duotoneCacheKey(path, duotone);
}

export function plannedRasterOptions(
  plan: DecodedImageTargetPlan,
  key: string,
  vector = false,
): PlannedRasterOptions | undefined {
  const target = plan.targets.get(key);
  return target ? {
    // A spare budget lets the plan ask a decoder for up to twice the display
    // size. A raster never decodes above its source; an SVG would.
    targetWidthPx: vector ? target.retainedWidth : target.width,
    targetHeightPx: vector ? target.retainedHeight : target.height,
    // A restricted variant key prevents a larger cached zoom level from being
    // substituted into a pass whose aggregate plan charged only this surface.
    maxRetainedPixels: target.maxRetainedPixels,
  } : undefined;
}

/**
 * Compute the anchor (origin) of the first tile inside the fill box for a
 * given §20.1.8.41 ST_RectAlignment value. The returned point is where the
 * tile grid is registered; tx/ty then shift it further. The pattern is then
 * phase-shifted so a tile edge passes through this anchor.
 *
 * - `tl` → box origin (0,0); the first tile's top-left sits at the box origin.
 * - `ctr` → box centre; a tile is centred in the box.
 * - `br` → box bottom-right corner; a tile's bottom-right sits there.
 * etc. The anchor is expressed as the position (px) of the tile's top-left
 * for the corresponding alignment, before tx/ty.
 */
export function tileAnchorOffset(
  algn: string,
  boxW: number,
  boxH: number,
  tileW: number,
  tileH: number,
): { ax: number; ay: number } {
  // Horizontal: tl/l/bl = left, t/ctr/b = centre, tr/r/br = right.
  let ax: number;
  if (algn === 't' || algn === 'ctr' || algn === 'b') {
    ax = (boxW - tileW) / 2;
  } else if (algn === 'tr' || algn === 'r' || algn === 'br') {
    ax = boxW - tileW;
  } else {
    ax = 0; // tl, l, bl (and any unknown) anchor left.
  }
  // Vertical: tl/t/tr = top, l/ctr/r = middle, bl/b/br = bottom.
  let ay: number;
  if (algn === 'l' || algn === 'ctr' || algn === 'r') {
    ay = (boxH - tileH) / 2;
  } else if (algn === 'bl' || algn === 'b' || algn === 'br') {
    ay = boxH - tileH;
  } else {
    ay = 0; // tl, t, tr (and any unknown) anchor top.
  }
  return { ax, ay };
}

/** Native pixel extent of the §20.1.8.55 source rectangle duplicated by tile
 * mode. The logical rectangle can be larger than the bitmap for negative
 * outsets; that extra extent remains transparent when painted. */
export function tileSourceExtent(
  width: number,
  height: number,
  srcRect?: PictureElement['srcRect'],
): { width: number; height: number } {
  return {
    width: width * (srcRect ? 1 - srcRect.l - srcRect.r : 1),
    height: height * (srcRect ? 1 - srcRect.t - srcRect.b : 1),
  };
}

/** The size §20.1.8.58 repeats: a raster's pixel grid and the DPI in the blip,
 * or the frame a metafile states, which is physical (`frame`). */
export type TileNaturalSize = Readonly<{
  width: number; height: number; resolution?: RasterBlobInspection['resolution']; frame?: true;
}>;

export async function tileNaturalSize(
  fill: Pick<ImageFill, 'imagePath' | 'mimeType'>, fetchImage: Parameters<typeof inspectCachedRasterSource>[2],
): Promise<TileNaturalSize | undefined> {
  const { dimensions, metafileSize, resolution } = await inspectCachedRasterSource(fill.imagePath, fill.mimeType, fetchImage);
  if (dimensions) return { ...dimensions, resolution };
  if (!metafileSize) return undefined;
  return { width: metafileSize.widthPt * 96 / 72, height: metafileSize.heightPt * 96 / 72, frame: true };
}

const TILE_SURFACE_NAMESPACE = 'pptx-tiles';
const surfacePatterns = new WeakMap<object, CanvasPattern>();
const sourceIdentities = new WeakMap<object, number>();
let nextSourceIdentity = 1;

/** One axis of the surface a tile pattern repeats, in raster pixels of which
 * every tile takes the same whole number: the whole cell, or only the part of
 * the tiling in view when that is smaller. */
interface TileGrid {
  /** Raster pixels of one tile. */
  readonly raster: number;
  /** First raster pixel of the surface within the cell, and its extent. */
  readonly start: number;
  readonly size: number;
  /** Slide position of the surface and slide px per raster pixel. */
  readonly origin: number;
  readonly scale: number;
}

function tileGrid(
  tile: number, tilesPerCell: number, phase: number, viewStart: number, viewSize: number, limit = MAX_CANVAS_DIMENSION / tilesPerCell,
): TileGrid {
  // Each tile is drawn over whole pixels and the pattern transform restores
  // its exact extent (§20.1.8.58). At its fractional extent it would cover its
  // last row and column of pixels in part, which shows as a line at every
  // repeat and fades a tile of less than a pixel. The margin absorbs the
  // rounding error of a whole size, which then stays unresampled.
  const raster = Math.max(1, Math.min(Math.floor(limit), Math.ceil(tile - 1e-3)));
  // A tile below a pixel is a constant along that axis: any scale paints it, and
  // the true one can be too small for the canvas to invert.
  const scale = tile < 1 ? 1 : tile / raster;
  const cell = raster * tilesPerCell;
  // One raster pixel more on each side is what interpolation reads.
  const first = Math.floor((viewStart - phase) / scale) - 1;
  const size = Math.ceil((viewStart + viewSize - phase) / scale) + 1 - first;
  if (!(size < cell)) return { raster, start: 0, size: cell, origin: phase, scale };
  const start = first - Math.floor(first / cell) * cell;
  return { raster, start, size, origin: phase + first * scale, scale };
}

/**
 * Paint a tiled blip background (ECMA-376 §20.1.8.58 CT_TileInfoProperties).
 *
 * The blip repeats at its native pixel size (interpreted at its own DPI)
 * scaled by sx/sy and the slide `scale`. The repeating cell is one tile; where
 * `flip` mirrors alternate tiles it is the 2×2 block, so a plain `repeat`
 * pattern reproduces the mirror cadence. `algn` registers the grid against a box corner/edge and
 * tx/ty add a further EMU offset. The whole pattern is phase-shifted via a
 * `DOMMatrix` translate on the pattern transform.
 *
 * The caller has already clipped to the fill box and set globalAlpha. `dpi`
 * replaces the DPI in the blip where the model states one; a
 * PresentationML fill has none (see `parse_blip_fill`: PowerPoint repeats a
 * 128 px picture of 75 DPI every 122.88 pt whatever `blipFill@dpi` says). A
 * picture that states no resolution is taken at 96. `coverage` can extend beyond this
 * alignment box when the caller counter-rotates the brush; expanding coverage
 * must not shift the tile registration or phase. With `owner`, the document's
 * picture cache keeps the prepared cell for the next paint.
 */
export function paintTiledBackground(
  ctx: CanvasRenderingContext2D,
  bitmap: SvgImageSource,
  tile: TileInfo,
  canvasW: number,
  canvasH: number,
  scale: number,
  srcRect?: PictureElement['srcRect'],
  intrinsicSize?: TileNaturalSize,
  dpi?: number,
  coverage = { x: 0, y: 0, w: canvasW, h: canvasH },
  owner?: object,
): boolean {
  // Native tile size in slide px: image px → EMU at its DPI → × sx/sy → × scale.
  // §20.1.8.55 applies before the fill mode: for tile mode the cropped source
  // rectangle is the content duplicated (Annex L.4.8.4.3), so its logical
  // width/height determine the native tile extent. Negative edges retain their
  // transparent outset through drawImageCropped below.
  // Established shape compatibility defaults remain local to the PPTX shape
  // renderer; the shared model preserves absence for spec-first chart paint.
  // Without a natural size (SVG, metafile that states none) the authored frame of an
  // effect-grown grid, not the grown grid, is the native tile extent.
  const effectFrame = imageEffectFrame(bitmap);
  const source = tileSourceExtent(
    intrinsicSize?.width ?? effectFrame?.width ?? bitmap.width,
    intrinsicSize?.height ?? effectFrame?.height ?? bitmap.height,
    srcRect,
  );
  // ST_Percentage admits a zero or negative sx/sy, which gives a tile no
  // extent: the picture then repeats at its natural size. A source rectangle
  // without extent has nothing to repeat.
  const tileScale = (value: number | undefined | null) => value != null && value > 0 ? value : 1;
  const stated = intrinsicSize?.frame ? 96 : dpi;
  const tileW = source.width * EMU_PER_INCH / (stated || intrinsicSize?.resolution?.dpiX || 96) * tileScale(tile.sx) * scale;
  const tileH = source.height * EMU_PER_INCH / (stated || intrinsicSize?.resolution?.dpiY || 96) * tileScale(tile.sy) * scale;
  if (![tileW, tileH].every(Number.isFinite)) {
    throw new OoxmlError('unsupported-image-effect', 'Unrepresentable picture tile size');
  }
  if (!(tileW > 0) || !(tileH > 0)) return false;

  const flipX = tile.flip === 'x' || tile.flip === 'xy';
  const flipY = tile.flip === 'y' || tile.flip === 'xy';

  const tilesX = flipX ? 2 : 1;
  const tilesY = flipY ? 2 : 1;
  if (!Number.isFinite(tileW * tilesX) || !Number.isFinite(tileH * tilesY)) {
    throw new OoxmlError('unsupported-image-effect', 'Unrepresentable picture tile cell');
  }

  // Phase: register the grid against the alignment anchor, then add tx/ty.
  // PowerPoint registers an omitted algn at the top-left. CT_TileInfoProperties
  // itself declares no schema default, so keep this host observation here rather
  // than normalizing it in the shared OOXML parser.
  const { ax, ay } = tileAnchorOffset(tile.algn ?? 'tl', canvasW, canvasH, tileW, tileH);
  const px = ax + emuToPx(tile.tx ?? 0, scale);
  const py = ay + emuToPx(tile.ty ?? 0, scale);
  if (![px, py].every(Number.isFinite)) throw new OoxmlError('unsupported-image-effect', 'Unrepresentable picture tile phase');

  let gridX = tileGrid(tileW, tilesX, px, coverage.x, coverage.w);
  let gridY = tileGrid(tileH, tilesY, py, coverage.y, coverage.h);
  // Raster size is resource policy, not a DrawingML geometry limit.
  while (gridX.size * gridY.size > MAX_CANVAS_AREA) {
    const reduction = Math.sqrt(MAX_CANVAS_AREA / (gridX.size * gridY.size));
    gridX = tileGrid(tileW, tilesX, px, coverage.x, coverage.w, gridX.raster * reduction);
    gridY = tileGrid(tileH, tilesY, py, coverage.y, coverage.h, gridY.raster * reduction);
  }

  const compose = () => {
    const aux = createAuxCanvas(gridX.size, gridY.size);
    const actx = aux?.getContext('2d') as CanvasRenderingContext2D | null | undefined;
    if (!aux || !actx) throw new OoxmlError('unsupported-image-effect', 'Picture tile surface unavailable');
    // A CT_Blip effect outset (blur grow, glow, shadow) overlaps neighbouring
    // tiles (§20.1.8.58 repeats the authored frame), so draw every neighbour
    // whose outset reaches the surface; the period itself is unchanged.
    const reach = imageEffectOutsetPeriods(bitmap, srcRect != null);
    const firstX = Math.floor(gridX.start / gridX.raster) - reach.x;
    const firstY = Math.floor(gridY.start / gridY.raster) - reach.y;
    const endX = Math.ceil((gridX.start + gridX.size) / gridX.raster) + reach.x;
    const endY = Math.ceil((gridY.start + gridY.size) / gridY.raster) + reach.y;
    if (reach.x || reach.y) {
      // Each of these draws can touch the whole surface; charge that pixel work
      // against the shared effect work ceiling before drawing (resource policy).
      const draws = (endX - firstX) * (endY - firstY);
      const work = draws * gridX.size * gridY.size;
      if (!Number.isSafeInteger(work) || work > MAX_IMAGE_EFFECT_PIXEL_WORK || draws > MAX_IMAGE_EFFECT_PASSES ** 2) {
        aux.width = 0;
        throw new OoxmlDecodedImageLimitError('image-effect-work', MAX_IMAGE_EFFECT_PIXEL_WORK,
          Number.isSafeInteger(work) ? work : Number.MAX_SAFE_INTEGER);
      }
    } else {
      // skia-canvas (Node) replays the surface's drawing at the pattern's scale,
      // where the line between two tiles can cross a pixel. Tiles that only touch
      // add up there; painted over each other they would leave it translucent.
      actx.globalCompositeOperation = 'lighter';
    }
    for (let j = firstY; j < endY; j++) {
      for (let i = firstX; i < endX; i++) {
        const mx = flipX && i % 2 !== 0;
        const my = flipY && j % 2 !== 0;
        actx.save();
        actx.translate((mx ? i + 1 : i) * gridX.raster - gridX.start, (my ? j + 1 : j) * gridY.raster - gridY.start);
        actx.scale(mx ? -1 : 1, my ? -1 : 1);
        drawImageCropped(actx, bitmap, srcRect, 0, 0, gridX.raster, gridY.raster);
        actx.restore();
      }
    }
    return aux;
  };
  let aux: ReturnType<typeof compose>;
  if (owner) {
    let identity = sourceIdentities.get(bitmap);
    if (identity === undefined) sourceIdentities.set(bitmap, identity = nextSourceIdentity++);
    aux = getCachedPaintSurface(TILE_SURFACE_NAMESPACE, JSON.stringify([identity, srcRect ?? null, flipX, flipY,
      gridX.raster, gridX.start, gridX.size, gridY.raster, gridY.start, gridY.size]), owner, compose);
  } else {
    aux = compose();
  }

  // A pattern belongs to no context, so that of a kept surface is kept too:
  // creating one costs more than the fill where the canvas is on the GPU.
  const pattern = surfacePatterns.get(aux) ?? ctx.createPattern(aux as unknown as CanvasImageSource, 'repeat');
  if (!pattern) throw new OoxmlError('unsupported-image-effect', 'Picture tile surface unavailable');
  surfacePatterns.set(aux, pattern);
  const { origin: ox, scale: scaleX } = gridX;
  const { origin: oy, scale: scaleY } = gridY;
  // `setTransform` exists where DOMMatrix is available (browser + skia-canvas).
  // The translate places the surface's origin; `repeat` covers the box.
  if (typeof pattern.setTransform === 'function' && typeof DOMMatrix !== 'undefined') {
    pattern.setTransform(new DOMMatrix().translateSelf(ox, oy).scaleSelf(scaleX, scaleY));
    ctx.fillStyle = pattern;
    ctx.fillRect(coverage.x, coverage.y, coverage.w, coverage.h);
  } else {
    // Fallback: bake the phase into the fill origin by translating the context.
    ctx.save();
    ctx.translate(ox, oy);
    ctx.scale(scaleX, scaleY);
    ctx.fillStyle = pattern;
    ctx.fillRect((coverage.x - ox) / scaleX, (coverage.y - oy) / scaleY,
      coverage.w / scaleX, coverage.h / scaleY);
    ctx.restore();
  }
  return true;
}

/** Key of one prepared (decoded + pixel-transformed) shape blip. The decode
 * applies the CT_Blip effects (§20.1.8.13) in document order, so the key must
 * carry the complete ordered transform, not only the source path: two shapes
 * that share a PNG but differ in grayscl/biLevel/clrChange/lum/duotone need
 * distinct prepared images. `imagePlanKey` is the same path + ordered-effect
 * key the decode cache uses. */
export function shapeFillKey(fill: ImageFill, widthEmu: number, heightEmu: number, host: BlipHostOrientation = {}): string {
  return JSON.stringify([
    fill.svgImagePath ?? null,
    imagePlanKey(fill.imagePath, pixelTransform(fill, host)),
    // §20.1.8.15 rad uses physical coordinates. Prepared identity and paint
    // lookup must retain the same authored frame as the effect decoder: the
    // full source frame of a stretched fill (fillRect/srcRect included).
    ...(fill.blipEffects?.length
      ? (frame => [frame.width, frame.height])(fill.tile
        ? { width: widthEmu, height: heightEmu }
        : stretchedSourceFrame(widthEmu, heightEmu, fill.srcRect, fill.fillRect))
      : []),
  ]);
}

/** EG_FillModeProperties (§20.1.8.14) is an optional choice of `tile` or
 * `stretch` with no schema default, and the two are mutually exclusive. An
 * ordinary shape paints a blip only when exactly one mode is authored: an
 * omitted mode has no specified placement and no Office evidence here, and a
 * tile+stretch pair is schema-invalid, so both fail closed (nothing is
 * painted, as before shape image fills were supported). This is the same rule
 * as the core chart picture-fill path. */
export function shapeImageFillModeIsPaintable(fill: ImageFill): boolean {
  return (fill.tile != null) !== (fill.stretch === true);
}

/** Paint a predecoded shape blip into the current geometry path. */
export function paintPreparedShapeImageFill(
  ctx: CanvasRenderingContext2D,
  fill: ImageFill,
  prepared: PreparedShapeFill | null | undefined,
  bounds: Readonly<{ x: number; y: number; w: number; h: number }>,
  scale: number,
  evenOdd = false,
  shapeTransform: Readonly<{ rotation: number; flipH: boolean; flipV: boolean }> = { rotation: 0, flipH: false, flipV: false },
): boolean {
  if (![bounds.x, bounds.y, bounds.w, bounds.h, scale].every(Number.isFinite) || bounds.w < 0 || bounds.h < 0) {
    throw new OoxmlError('unsupported-image-effect', 'Invalid image fill geometry');
  }
  if (!prepared || !(bounds.w > 0) || !(bounds.h > 0)) return false;
  if (!shapeImageFillModeIsPaintable(fill)) return false;
  const { x, y, w, h } = bounds;
  ctx.save();
  try {
    ctx.clip(evenOdd ? 'evenodd' : 'nonzero');
    if (fill.alpha != null) ctx.globalAlpha *= Math.max(0, Math.min(1, fill.alpha));
    // CT_BlipFillProperties (§20.1.8.14): keep the clipped shape geometry,
    // but cancel its rotation about the fill-box centre. A reflected local
    // frame reverses the rotation sign (R F R = F); the reflection itself is
    // retained because rotWithShape controls rotation, not flips.
    let fillRotation = 0;
    if (fill.rotWithShape === false && shapeTransform.rotation !== 0) {
      const sign = shapeTransform.flipH !== shapeTransform.flipV ? 1 : -1;
      ctx.translate(x + w / 2, y + h / 2);
      fillRotation = sign * shapeTransform.rotation * Math.PI / 180;
      ctx.rotate(fillRotation);
      ctx.translate(-(x + w / 2), -(y + h / 2));
    }
    if (fill.tile) {
      // §20.1.8.58 repeats across the entire clipped shape. Counter-rotation
      // changes the clip's extent in the brush frame, not the tile's phase or
      // its alignment box. Cover the inverse-rotated box about the same centre.
      const cos = Math.abs(Math.cos(fillRotation));
      const sin = Math.abs(Math.sin(fillRotation));
      const coverW = w * cos + h * sin;
      const coverH = w * sin + h * cos;
      ctx.translate(x, y);
      try {
        return paintTiledBackground(
          ctx, prepared.image, fill.tile, w, h, scale, fill.srcRect, prepared.intrinsicSize,
          fill.dpi,
          { x: (w - coverW) / 2, y: (h - coverH) / 2, w: coverW, h: coverH },
          prepared.owner,
        );
      } catch (error) {
        // A fill carrying a CT_Blip chain is strict end to end: a native tile
        // surface/pattern failure is its typed diagnostic.
        throw fill.blipEffects?.length ? imageEffectError(error) : error;
      }
    }
    const rect = fill.fillRect ?? {};
    const dx = x + (rect.l ?? 0) * w;
    const dy = y + (rect.t ?? 0) * h;
    const dw = (1 - (rect.l ?? 0) - (rect.r ?? 0)) * w;
    const dh = (1 - (rect.t ?? 0) - (rect.b ?? 0)) * h;
    if (![dx, dy, dw, dh].every(Number.isFinite)) throw new OoxmlError('unsupported-image-effect', 'Unrepresentable image fill rectangle');
    if (!(dw > 0) || !(dh > 0)) return false;
    drawImageCropped(ctx, prepared.image, fill.srcRect, dx, dy, dw, dh);
    return true;
  } finally {
    ctx.restore();
  }
}
