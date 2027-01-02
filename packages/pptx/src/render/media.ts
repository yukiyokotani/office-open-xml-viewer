/** Media elements: poster frames and the play badge. */
import {
  getCachedBitmapByPath, isTerminalImageAcquisitionError, isOptionalImageCodecUnavailableError,
  paintOptionalImagePlaceholder, type TiffRenderer, type SvgBlobDecoder,
  type DecodedImageTargetPlan,
} from '@silurus/ooxml-core';
import type { MediaElement } from '../types';
import { drawPlayBadge } from '../media-chrome';
import { emuToPx, applyFrameTransform } from './context.js';
import {
  rasterTargetOptions, type PlannedRasterOptions, imagePlanKey, plannedRasterOptions,
} from './image-fill.js';
import { type PreparedPaint, NO_PAINT } from './prepared-paint.js';

type FetchMedia = (path: string) => Promise<Blob>;
export type PosterFetchImage = (path: string, mimeType: string) => Promise<Blob>;
const posterFetchImageByMedia = new WeakMap<FetchMedia, PosterFetchImage>();

export function posterFetchImage(fetchMedia: FetchMedia): PosterFetchImage {
  let fetchImage = posterFetchImageByMedia.get(fetchMedia);
  if (!fetchImage) {
    fetchImage = async (path, mimeType) => {
      const blob = await fetchMedia(path);
      return blob.type === mimeType ? blob : new Blob([blob], { type: mimeType });
    };
    posterFetchImageByMedia.set(fetchMedia, fetchImage);
  }
  return fetchImage;
}

// Exported for the RB1 poster decode-bomb neutralization test (asserts an
// over-budget poster is rejected before `createImageBitmap`). Not part of the
// public package surface.
export function getPosterBitmap(
  el: MediaElement,
  fetchMedia: FetchMedia,
  bitmapOwner: PosterFetchImage = posterFetchImage(fetchMedia),
  tiff?: TiffRenderer,
  target?: PlannedRasterOptions | { targetWidthPx: number; targetHeightPx: number },
  svgDecoder?: SvgBlobDecoder,
): Promise<ImageBitmap> {
  const fetchPoster = posterFetchImage(fetchMedia);
  return getCachedBitmapByPath(
    el.posterPath,
    el.posterMimeType || 'application/octet-stream',
    fetchPoster,
    { tiff, svgDecoder, ...(target ?? {}) },
    bitmapOwner,
  ).then((bitmap) => {
    if (!bitmap) throw new Error('Media poster could not be decoded');
    return bitmap;
  });
}

/** Resolve a media element's poster frame; the returned step paints the
 *  poster (or the plain media fill) without yielding (see {@link PreparedPaint}). */
export async function prepareMedia(
  el: MediaElement,
  scale: number,
  fetchMedia?: (path: string) => Promise<Blob>,
  skipControls?: boolean,
  bitmapOwner?: PosterFetchImage,
  tiff?: TiffRenderer,
  dpr = 1,
  svgDecoder?: SvgBlobDecoder,
  imagePlan?: DecodedImageTargetPlan,
): Promise<PreparedPaint> {
  const x = emuToPx(el.x, scale);
  const y = emuToPx(el.y, scale);
  const w = emuToPx(el.width, scale);
  const h = emuToPx(el.height, scale);

  let poster: ImageBitmap | undefined;
  let posterCodecUnavailable = false;
  if (el.posterPath && fetchMedia) {
    try {
      // Poster is cached; do not close it here — it is reused across renders
      // of the same slide.
      const target = el.posterMimeType === 'image/svg+xml'
        ? rasterTargetOptions(w, h, dpr)
        : imagePlan
          ? plannedRasterOptions(imagePlan, imagePlanKey(el.posterPath))
          : undefined;
      poster = await getPosterBitmap(el, fetchMedia, bitmapOwner, tiff, target, svgDecoder);
    } catch (error) {
      if (isOptionalImageCodecUnavailableError(error, 'tiff')) {
        posterCodecUnavailable = true;
      } else {
        if (isTerminalImageAcquisitionError(error)) {
          return { ...NO_PAINT, failure: { error } };
        }
        // fall through to plain fill
      }
    }
  }

  return {
    paint: (ctx) => {
      ctx.save();
      applyFrameTransform(ctx, el, scale);
      if (poster) {
        ctx.drawImage(poster, x, y, w, h);
      } else {
        ctx.fillStyle = el.mediaKind === 'video' ? '#111' : '#f0f0f0';
        ctx.fillRect(x, y, w, h);
        if (posterCodecUnavailable) {
          paintOptionalImagePlaceholder(ctx, 'tiff', { x, y, width: w, height: h });
        }
      }

      if (!skipControls) drawPlayBadge(ctx, x + w / 2, y + h / 2, w, h, 'paused');
      ctx.restore();
    },
  };
}
