// Shared SVG rasterization primitive; worker transport lives in svg-decode-bridge.
import {
  MAX_RASTER_DIMENSION,
  MAX_RASTER_PIXELS,
  OoxmlDecodedImageLimitError,
} from './pixel-budget.js';
import { closeImageBitmapIfSupported } from './image-bitmap-lifecycle.js';

export interface SvgDecodeTarget {
  /** Minimum retained source-grid width in device pixels. */
  readonly targetWidthPx?: number;
  /** Minimum retained source-grid height in device pixels. */
  readonly targetHeightPx?: number;
  /** Pixels the caller can retain. Beats the shape of the drawing, which is
   * then stretched to the target box, and below the pixels of that box also the
   * target axes: the surface is then less sharp instead of over the budget. */
  readonly maxPixels?: number;
}

export type SvgBlobDecoder = (
  blob: Blob,
  target?: SvgDecodeTarget,
) => Promise<ImageBitmap>;

function finitePositive(value: number | undefined): number | undefined {
  return typeof value === 'number' && Number.isFinite(value) && value > 0
    ? Math.ceil(value)
    : undefined;
}

/** Bound a requested SVG raster surface to the same per-image hard quota used
 * by ordinary decoded OOXML images. Both axes scale together, preserving the
 * authored vector aspect ratio when a host asks for an oversized target. */
export function boundedSvgRasterSize(
  width: number,
  height: number,
  maxPixels: number = MAX_RASTER_PIXELS,
): { width: number; height: number } {
  if (!Number.isFinite(width) || !Number.isFinite(height) || !(width > 0) || !(height > 0)) {
    throw new Error(`invalid SVG raster size: ${width}x${height}`);
  }
  // Divide the square roots separately: `width * height` can overflow to
  // Infinity for finite hostile inputs, which would collapse the scale to zero
  // and produce NaN dimensions after multiplication.
  // The roots are not exact either: a size at the limit would lose a pixel.
  const pixelScale = width * height <= maxPixels
    ? 1
    : Math.sqrt(maxPixels) / Math.sqrt(width) / Math.sqrt(height);
  const scale = Math.min(
    1,
    MAX_RASTER_DIMENSION / width,
    MAX_RASTER_DIMENSION / height,
    pixelScale,
  );
  return {
    width: Math.min(MAX_RASTER_DIMENSION, Math.max(1, Math.floor(width * scale))),
    height: Math.min(MAX_RASTER_DIMENSION, Math.max(1, Math.floor(height * scale))),
  };
}

/** Smallest bounded source grid that covers the requested axes without changing
 * the SVG's intrinsic aspect ratio. Target axes are coverage requirements, as
 * they are for ordinary raster decode; they are not a replacement aspect ratio.
 * Consequently the grid is not the target box: a square SVG requested at 96×87
 * yields 96×96. Retained-surface ceilings for an SVG raster must be derived from
 * this grid (see `assertSvgRasterCoverage`), never from `width × height` of the
 * request. A pixel limit that the grid breaks but the box keeps gives the box
 * instead (see `decodeSvgBlobOnMainThread`). */
function svgRasterCoverageSize(
  sourceWidth: number,
  sourceHeight: number,
  targetWidth: number | undefined,
  targetHeight: number | undefined,
  maxPixels: number = MAX_RASTER_PIXELS,
): { width: number; height: number } {
  const widthScale = targetWidth === undefined ? 0 : targetWidth / sourceWidth;
  const heightScale = targetHeight === undefined ? 0 : targetHeight / sourceHeight;
  const requiredScale = targetWidth === undefined && targetHeight === undefined
    ? 1
    : Math.max(widthScale, heightScale);
  const quotaScale = Math.min(
    MAX_RASTER_DIMENSION / sourceWidth,
    MAX_RASTER_DIMENSION / sourceHeight,
    // One root, exact where the limit is a multiple of the drawing.
    Math.sqrt(maxPixels / sourceWidth / sourceHeight),
  );
  if (!Number.isFinite(requiredScale) || !(requiredScale > 0)
    || !Number.isFinite(quotaScale) || !(quotaScale > 0)) {
    throw new Error(`invalid SVG raster scale: ${Math.min(requiredScale, quotaScale)}`);
  }
  if (quotaScale < requiredScale) {
    // The quota, rather than a caller axis, dominates. Round inward so the
    // retained surface cannot cross that quota.
    return boundedSvgRasterSize(
      Math.max(1, Math.floor(sourceWidth * quotaScale)),
      Math.max(1, Math.floor(sourceHeight * quotaScale)),
      maxPixels,
    );
  }
  // Assign the scale-dominating requested axis directly before deriving the
  // other. This avoids floating roundoff growing a 400px request to 401px.
  if (targetWidth !== undefined && widthScale >= heightScale) {
    return boundedSvgRasterSize(
      targetWidth,
      Math.max(1, Math.ceil(sourceHeight * targetWidth / sourceWidth)),
      maxPixels,
    );
  }
  if (targetHeight !== undefined) {
    return boundedSvgRasterSize(
      Math.max(1, Math.ceil(sourceWidth * targetHeight / sourceHeight)),
      targetHeight,
      maxPixels,
    );
  }
  return boundedSvgRasterSize(Math.ceil(sourceWidth), Math.ceil(sourceHeight), maxPixels);
}

/** Fail closed when a decoded SVG raster is larger than the coverage grid its
 * request admits. The admitted grid is `svgRasterCoverageSize` of the
 * surface's own aspect ratio, which a conforming decoder already returned:
 * one requested axis matches its target and the other follows the authored
 * aspect, or both shrink under the per-image quota. A surface that exceeds
 * every requested axis was over-rasterized (for example by an injected
 * decoder) and is rejected here instead of being retained. The hard per-image
 * dimension/pixel quota is enforced separately by the caller. */
export function assertSvgRasterCoverage(
  width: number,
  height: number,
  target: SvgDecodeTarget,
): void {
  const targetWidth = finitePositive(target.targetWidthPx);
  const targetHeight = finitePositive(target.targetHeightPx);
  if (targetWidth === undefined && targetHeight === undefined) return;
  if (!(width > 0) || !(height > 0)) return;
  const exceedsWidth = targetWidth === undefined || width > targetWidth;
  const exceedsHeight = targetHeight === undefined || height > targetHeight;
  if (!exceedsWidth || !exceedsHeight) return;
  const admitted = svgRasterCoverageSize(width, height, targetWidth, targetHeight);
  throw new OoxmlDecodedImageLimitError(
    'image-pixels',
    admitted.width * admitted.height,
    width * height,
  );
}

const scalingBlobs = new WeakMap<Blob, boolean>();

/** Whether the drawing scales with the surface it is rasterized to: its root
 * states a viewBox, or a width and a height. Without them the browser lays the
 * drawing out on the surface in CSS pixels, so a larger surface shows more
 * empty room around it rather than a sharper drawing. A root that does not
 * start within the first 64 KiB counts as not scaling. A slide asks at every
 * paint, so the answer is kept for each blob. */
export async function svgScalesWithTarget(blob: Blob): Promise<boolean> {
  const known = scalingBlobs.get(blob);
  if (known !== undefined) return known;
  // A comment without an end takes the rest of the slice.
  const source = (await blob.slice(0, 1 << 16).text()).replace(/<!--[\s\S]*?(?:-->|$)/g, '');
  // No attribute value holds a `<`, so a tag ends before the next one.
  const root = /<(?:[\w.-]+:)?svg(?=[\s/>])(?:"[^"<]*"|'[^'<]*'|[^<>"'])*>/.exec(source)?.[0] ?? '';
  const states = (name: string) => new RegExp(`\\s${name}\\s*=\\s*(["'])\\s*[\\d.+-][^%"']*\\1`).test(root);
  const scales = states('viewBox') || (states('width') && states('height'));
  scalingBlobs.set(blob, scales);
  return scales;
}

function svgCanvas(width: number, height: number) {
  const canvas = typeof OffscreenCanvas !== 'undefined'
    ? new OffscreenCanvas(width, height)
    : Object.assign(document.createElement('canvas'), { width, height });
  const context = canvas.getContext('2d') as
    CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null;
  if (!context) throw new Error('SVG host raster target has no 2-D context');
  return { canvas, context };
}

/** Decode SVG with the Window's standards-compliant image pipeline, then
 * transfer a bounded, display-sized ImageBitmap back to the render worker.
 * Dedicated workers cannot rely on `createImageBitmap(svgBlob)` in Chromium. */
export async function decodeSvgBlobOnMainThread(
  blob: Blob,
  target: SvgDecodeTarget = {},
): Promise<ImageBitmap> {
  if (typeof Image === 'undefined') throw new Error('SVG host decode requires HTMLImageElement');
  const url = URL.createObjectURL(blob);
  try {
    const image = new Image();
    const targetWidth = finitePositive(target.targetWidthPx);
    const targetHeight = finitePositive(target.targetHeightPx);
    await new Promise<void>((resolve, reject) => {
      image.onload = () => {
        if (typeof image.decode === 'function') image.decode().then(resolve).catch(resolve);
        else resolve();
      };
      image.onerror = () => reject(new Error('SVG host decode failed'));
      image.src = url;
    });
    // A viewBox-only SVG receives the HTML default object size (300×150), with
    // its viewBox ratio reflected in naturalWidth/naturalHeight. Truly
    // dimensionless sources can still report zero; use that same default box so
    // the explicit Canvas target below remains drawable and deterministic.
    const hasNaturalSize = Number.isFinite(image.naturalWidth) && image.naturalWidth > 0
      && Number.isFinite(image.naturalHeight) && image.naturalHeight > 0;
    const sourceWidth = hasNaturalSize ? image.naturalWidth : 300;
    const sourceHeight = hasNaturalSize ? image.naturalHeight : 150;
    const maxPixels = Math.min(MAX_RASTER_PIXELS, finitePositive(target.maxPixels) ?? MAX_RASTER_PIXELS);
    let size = svgRasterCoverageSize(sourceWidth, sourceHeight, targetWidth, targetHeight);
    let stretched: { width: number; height: number } | undefined;
    if (size.width * size.height > maxPixels) {
      size = svgRasterCoverageSize(sourceWidth, sourceHeight, targetWidth, targetHeight, maxPixels);
      // A drawing of another shape than its box covers the box with more pixels
      // than the box has. A limit that leaves room for the box still gives every
      // pixel on screen its own: the drawing is stretched over the grid here
      // instead of over the box when it is painted.
      if (targetWidth !== undefined && targetHeight !== undefined
        && targetWidth <= MAX_RASTER_DIMENSION && targetHeight <= MAX_RASTER_DIMENSION
        && targetWidth * targetHeight <= maxPixels) {
        const box = { width: targetWidth, height: targetHeight };
        // The two surfaces of a stretched drawing share the quota of one image.
        const room = MAX_RASTER_PIXELS - targetWidth * targetHeight;
        if (Math.abs(sourceWidth * targetHeight - sourceHeight * targetWidth)
          <= Math.max(targetWidth, targetHeight) / 2) {
          // The same shape: the browser rounds the natural size to whole pixels
          // (a 16:9 viewBox is 267 x 150).
          size = box;
        } else if (room > size.width * size.height) {
          size = svgRasterCoverageSize(sourceWidth, sourceHeight, targetWidth, targetHeight, room);
          stretched = box;
        }
      }
    }
    image.width = size.width;
    image.height = size.height;
    // Rasterize explicitly instead of createImageBitmap(image): Chromium can
    // return a transparent bitmap for a viewBox-only SVG even after the image
    // loaded successfully. Worker render mode already requires OffscreenCanvas;
    // transferToImageBitmap moves that backing store without retaining a second
    // full-size surface on Window.
    let { canvas, context } = svgCanvas(size.width, size.height);
    context.drawImage(image, 0, 0, size.width, size.height);
    if (stretched) {
      // Firefox fits an SVG into another shape by its preserveAspectRatio and
      // leaves bands; it stretches a canvas like the other browsers.
      const own = canvas;
      ({ canvas, context } = svgCanvas(stretched.width, stretched.height));
      context.imageSmoothingQuality = 'high';
      context.drawImage(own, 0, 0, stretched.width, stretched.height);
      own.width = own.height = 0;
    }
    const bitmap = 'transferToImageBitmap' in canvas
      ? canvas.transferToImageBitmap()
      : await createImageBitmap(canvas);
    const pixels = bitmap.width * bitmap.height;
    if (
      bitmap.width > MAX_RASTER_DIMENSION
      || bitmap.height > MAX_RASTER_DIMENSION
      || pixels > MAX_RASTER_PIXELS
    ) {
      closeImageBitmapIfSupported(bitmap);
      throw new OoxmlDecodedImageLimitError('image-pixels', MAX_RASTER_PIXELS, pixels);
    }
    return bitmap;
  } finally {
    URL.revokeObjectURL(url);
  }
}
