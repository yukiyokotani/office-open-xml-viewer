/** The slide background. */
import {
  EMU_PER_PT as PT_TO_EMU, getCachedDuotoneBitmapByPath, imageEffectError, stretchedSourceFrame,
  drawImageCropped, isTerminalImageAcquisitionError, isOptionalImageCodecUnavailableError,
  paintOptionalImagePlaceholder, type TiffRenderer, type SvgBlobDecoder,
  type DecodedImageTargetPlan,
} from '@silurus/ooxml-core';
import type { Fill } from '../types';
import {
  pixelTransform, tiledEffectExtent, imagePlanKey, plannedRasterOptions, paintTiledBackground,
  tileNaturalSize,
} from './image-fill.js';
import { resolveShapeFill } from './stroke.js';
import type { PreparedPaint } from './prepared-paint.js';

export async function prepareBackground(
  fill: Fill | null,
  canvasW: number,
  canvasH: number,
  scale: number,
  fetchImage?: (path: string, mime: string) => Promise<Blob>,
  tiff?: TiffRenderer,
  svgDecoder?: SvgBlobDecoder,
  imagePlan?: DecodedImageTargetPlan,
): Promise<PreparedPaint> {
  if (fill && fill.fillType === 'image') {
    // ECMA-376 §20.1.8.14 — image (blipFill) background. Paint an opaque white
    // base first so a partially transparent image (alphaModFix) composites over
    // white, and so a decode failure still leaves a defined background.
    const paintBase = (ctx: CanvasRenderingContext2D) => {
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvasW, canvasH);
    };
    // The lazy pipeline always emits imagePath + mimeType for blip fills; bail
    // to the white base if either the path or the byte source is missing.
    if (!fill.imagePath || !fill.mimeType || !fetchImage) return { paint: paintBase };
    const failed = (error: unknown): PreparedPaint => {
      if (isOptionalImageCodecUnavailableError(error, 'tiff')) {
        return {
          paint: (ctx) => {
            paintBase(ctx);
            paintOptionalImagePlaceholder(ctx, 'tiff', {
              x: 0, y: 0, width: canvasW, height: canvasH,
            });
          },
        };
      }
      if (isTerminalImageAcquisitionError(error)) {
        return { paint: paintBase, failure: { error } };
      }
      // Decode failed — the white base remains as the fallback.
      return { paint: paintBase };
    };
    let bitmap: Awaited<ReturnType<typeof getCachedDuotoneBitmapByPath>>;
    let naturalSize: Awaited<ReturnType<typeof tileNaturalSize>>;
    try {
      // Size the metafile raster from the fill box (canvasW/H are CSS px;
      // scale is px-per-EMU, so px/scale = EMU, /PT_TO_EMU = pt).
      // §20.1.8.23 duotone recolour on the raster blip (issue #889): route
      // through the shared duotone cache (keyed by path + colours). No duotone ⇒
      // this is exactly the former `getCachedBitmapByPath` decode, byte-identical.
      const planned = imagePlan && !pixelTransform(fill)
        ? plannedRasterOptions(
            imagePlan, imagePlanKey(fill.imagePath, pixelTransform(fill)), fill.mimeType === 'image/svg+xml')
        : undefined;
      naturalSize = fill.tile ? await tileNaturalSize(fill, fetchImage) : undefined;
      bitmap = await getCachedDuotoneBitmapByPath(
        fill.imagePath,
        fill.mimeType,
        pixelTransform(fill),
        fetchImage,
        {
          ...(fill.blipEffects?.length && !fill.tile
            ? (frame => ({ widthPt: frame.width, heightPt: frame.height }))(stretchedSourceFrame(
              canvasW / scale / PT_TO_EMU, canvasH / scale / PT_TO_EMU, fill.srcRect, fill.fillRect))
            : tiledEffectExtent(fill, canvasW / scale / PT_TO_EMU, canvasH / scale / PT_TO_EMU)),
          ...(planned ?? {}),
          tiff,
          svgDecoder,
        },
      );
    } catch (error) {
      return failed(error);
    }
    // A null bitmap (unsupported metafile, e.g. true EMF) → keep the white
    // base as the fallback, exactly like a decode failure.
    if (!bitmap) return { paint: paintBase };
    const source = bitmap;
    return {
      paint: (ctx) => {
        paintBase(ctx);
        try {
          const fr = fill.fillRect ?? {};
          const l = fr.l ?? 0;
          const t = fr.t ?? 0;
          const r = fr.r ?? 0;
          const b = fr.b ?? 0;
          const dx = l * canvasW;
          const dy = t * canvasH;
          const dw = canvasW * (1 - l - r);
          const dh = canvasH * (1 - t - b);
          ctx.save();
          try {
            // Clip to the slide rectangle so overscan (negative insets) or tile
            // bleed is cropped at the slide edge rather than spilling onto
            // neighbouring content.
            ctx.beginPath();
            ctx.rect(0, 0, canvasW, canvasH);
            ctx.clip();
            if (fill.alpha != null) ctx.globalAlpha = fill.alpha;
            if (fill.tile) {
              // §20.1.8.58 — tiled placement: repeat the blip at its native
              // size.
              paintTiledBackground(
                ctx,
                source,
                fill.tile,
                canvasW,
                canvasH,
                scale,
                fill.srcRect,
                naturalSize,
                fill.dpi,
                undefined,
                fetchImage,
              );
            } else {
              // §20.1.8.56 stretch into the destination rect from the §20.1.8.30
              // fillRect insets. l/t are left/top insets, r/b are right/bottom
              // insets, so the destination spans [l, 1-r] × [t, 1-b] of the box;
              // negative edges overscan past the box.
              drawImageCropped(ctx, source, fill.srcRect, dx, dy, dw, dh);
            }
          } finally {
            ctx.restore();
          }
        } catch (error) {
          if (isOptionalImageCodecUnavailableError(error, 'tiff')) {
            paintOptionalImagePlaceholder(ctx, 'tiff', {
              x: 0, y: 0, width: canvasW, height: canvasH,
            });
            return;
          }
          if (isTerminalImageAcquisitionError(error)) throw error;
          // An authored CT_Blip chain is strict end to end: a native paint
          // failure is its typed diagnostic, never the white fallback.
          if (fill.blipEffects?.length) throw imageEffectError(error);
          // Paint failed — the white base painted above remains as the fallback.
        }
      },
    };
  }
  return {
    paint: (ctx) => {
      const bg = resolveShapeFill(fill, ctx, 0, 0, canvasW, canvasH, 0, scale * PT_TO_EMU);
      ctx.fillStyle = bg ?? '#FFFFFF';
      ctx.fillRect(0, 0, canvasW, canvasH);
    },
  };
}
