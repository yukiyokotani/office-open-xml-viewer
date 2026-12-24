// Stand-alone EMF / WMF rendering for callers that hold a metafile's bytes
// outside a document (the `@silurus/ooxml/metafile` entry). The document
// image path (`raster-or-metafile.ts`) keeps its own sizing; this module is
// reached only through the opt-in entry.

import { activeFontSet, releaseFaces } from '../fonts/font-registry.js';
import { loadNativeRouteSentinels } from '../fonts/route-sentinels.js';
import { MAX_RASTER_DIMENSION, MAX_RASTER_PIXELS } from './pixel-budget.js';
import { isEmf, isWmf, renderWmfToBitmap } from './wmf.js';

/** Target size for {@link MetafileRenderer.render}. A given value must be a
 *  positive finite number. */
export interface MetafileRenderOptions {
  /** Width of the bitmap in pixels. Alone, it keeps the picture's aspect ratio. */
  targetWidthPx?: number;
  /** Height of the bitmap in pixels. Alone, it keeps the picture's aspect ratio. */
  targetHeightPx?: number;
}

/** Renderer for stand-alone EMF/EMF+ and WMF pictures. */
export interface MetafileRenderer {
  /**
   * Draw one EMF or WMF file into a new bitmap with a transparent background.
   *
   * Without a target size the bitmap has the size the file states, at 96
   * pixels per inch. A size over the raster limits is reduced in proportion,
   * so read the result's `width` and `height`. In Node the result is a canvas
   * of the package behind the shims, and its `close()` frees nothing.
   *
   * Resolves to `null` when the bytes are not an EMF or WMF, whatever the
   * target size, or when the picture draws nothing. Rejects where the environment cannot draw: it needs
   * `createImageBitmap` and a canvas (`OffscreenCanvas` or a DOM), which Node
   * gets from the shims in `@silurus/ooxml/node`. Rejects with a `RangeError`
   * when a target size is not a positive finite number, and with an
   * `OoxmlDecodedImageLimitError` when the picture is over a replay limit.
   */
  render(bytes: Uint8Array, options?: Readonly<MetafileRenderOptions>): Promise<ImageBitmap | null>;
}

/** A metafile's intended picture size, in points (1/72 inch). */
interface MetafileSize {
  readonly widthPt: number;
  readonly heightPt: number;
}

const EMF_HEADER_BYTES = 88;
const PLACEABLE_MAGIC = 0x9ac6cdd7;
const PLACEABLE_HEADER_BYTES = 22;
const WMF_HEADER_BYTES = 18;
const META_EOF = 0x0000;
const META_SAVEDC = 0x001e;
const META_RESTOREDC = 0x0127;
const META_SETMAPMODE = 0x0103;
const META_SETWINDOWEXT = 0x020c;
const MM_ISOTROPIC = 7;
const MM_ANISOTROPIC = 8;
const PT_PER_INCH = 72;
const HUNDREDTHS_MM_PER_INCH = 2540;
/** The WMF player's device: square pixels, 96 per inch (CSS reference pixels). */
const WMF_DEVICE_PX_PER_INCH = 96;

function emfSize(dv: DataView): MetafileSize | null {
  // ENHMETAHEADER ([MS-EMF] 2.2.9): rclFrame, the picture frame in .01 mm,
  // at offset 24 (left, top, right, bottom). The player maps this frame onto
  // the target (emf.ts EMR_HEADER), so it is also the picture's natural size.
  // Like the player, read the frame only from a header record that declares
  // the full ENHMETAHEADER and lies inside the file.
  const size = dv.getUint32(4, true);
  if (size < EMF_HEADER_BYTES || (size & 3) !== 0 || size > dv.byteLength) return null;
  const width = dv.getInt32(32, true) - dv.getInt32(24, true);
  const height = dv.getInt32(36, true) - dv.getInt32(28, true);
  if (width <= 0 || height <= 0) return null;
  return {
    widthPt: (width * PT_PER_INCH) / HUNDREDTHS_MM_PER_INCH,
    heightPt: (height * PT_PER_INCH) / HUNDREDTHS_MM_PER_INCH,
  };
}

function placeableWmfSize(dv: DataView): MetafileSize | null {
  // META_PLACEABLE ([MS-WMF] 2.3.2.3): BoundingBox (i16 left, top, right,
  // bottom) at offset 6, in logical units; Inch, logical units per inch, at 14.
  const inch = dv.getUint16(14, true);
  const width = Math.abs(dv.getInt16(10, true) - dv.getInt16(6, true));
  const height = Math.abs(dv.getInt16(12, true) - dv.getInt16(8, true));
  if (inch === 0 || width === 0 || height === 0) return null;
  return { widthPt: (width / inch) * PT_PER_INCH, heightPt: (height / inch) * PT_PER_INCH };
}

function windowExtentWmfSize(dv: DataView, pos: number): MetafileSize | null {
  // A WMF without a placeable header states no physical size. Its first
  // META_SETWINDOWEXT ([MS-WMF] 2.3.5.30) applied under MM_ISOTROPIC or
  // MM_ANISOTROPIC gives the logical extent of the picture; fixed-unit map
  // modes ignore it ([MS-WMF] 2.1.1.16), as the player does. Logical units
  // are read as the player's device pixels (96 per inch), so the result is
  // the size the picture has when played one logical unit per pixel.
  // Playback starts in MM_ANISOTROPIC (wmf.ts playWmf); the mode is part of
  // the DC state that META_SAVEDC and META_RESTOREDC keep, as in the player.
  let mapMode = MM_ANISOTROPIC;
  const saved: number[] = [];
  while (pos + 6 <= dv.byteLength) {
    const sizeWords = dv.getUint32(pos, true);
    const fn = dv.getUint16(pos + 4, true);
    const end = pos + sizeWords * 2;
    if (sizeWords < 3 || end > dv.byteLength || fn === META_EOF) return null;
    if (fn === META_SETMAPMODE && sizeWords === 4) {
      const mode = dv.getUint16(pos + 6, true);
      if (mode >= 1 && mode <= 8) mapMode = mode;
    } else if (fn === META_SAVEDC && sizeWords === 3) {
      saved.push(mapMode);
    } else if (fn === META_RESTOREDC && sizeWords === 4) {
      // A negative level counts back from the latest save, a positive one
      // names it; the levels above it are dropped.
      const level = dv.getInt16(pos + 6, true);
      const index = level < 0 ? saved.length + level : level - 1;
      if (index >= 0 && index < saved.length) {
        mapMode = saved[index];
        saved.length = index;
      }
    } else if (fn === META_SETWINDOWEXT && sizeWords === 5
      && (mapMode === MM_ISOTROPIC || mapMode === MM_ANISOTROPIC)) {
      // Parameters are y then x.
      const height = Math.abs(dv.getInt16(pos + 6, true));
      const width = Math.abs(dv.getInt16(pos + 8, true));
      if (width === 0 || height === 0) return null;
      const ptPerUnit = PT_PER_INCH / WMF_DEVICE_PX_PER_INCH;
      return { widthPt: width * ptPerUnit, heightPt: height * ptPerUnit };
    }
    pos = end;
  }
  return null;
}

/**
 * The picture size an EMF or WMF states, in points, or `null` when it states
 * no usable size.
 *
 * - EMF: the header's picture frame (`rclFrame`, in .01 mm).
 * - Placeable WMF: the bounding box divided by its logical units per inch.
 * - Other WMF, and a placeable one whose header states no size: the first
 *   window extent (`META_SETWINDOWEXT`) set under `MM_ISOTROPIC` or
 *   `MM_ANISOTROPIC`, read at 96 logical units per inch. Such a file names
 *   no physical unit, so this is an estimate: it assumes the player's own
 *   device of 96 pixels per inch, and later mapping changes in the file can
 *   make the drawing's proportions differ.
 */
export function metafileSize(bytes: Uint8Array): MetafileSize | null {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (isEmf(bytes)) return emfSize(dv);
  if (!isWmf(bytes)) return null;
  if (dv.getUint32(0, true) === PLACEABLE_MAGIC) {
    if (bytes.length < PLACEABLE_HEADER_BYTES) return null;
    return placeableWmfSize(dv)
      ?? windowExtentWmfSize(dv, PLACEABLE_HEADER_BYTES + WMF_HEADER_BYTES);
  }
  return windowExtentWmfSize(dv, WMF_HEADER_BYTES);
}

const PX_PER_PT = 96 / PT_PER_INCH;
/** Side of a picture that states no size, as documents draw one whose frame
 *  is unknown (wmf.ts wmfRasterTarget). */
const FALLBACK_PT = 300;
/** Longest side when the size comes from the file alone: the documents'
 *  metafile raster cap (wmf.ts WMF_RASTER_MAX_PX), so that a header cannot
 *  ask for an arbitrarily large surface. */
const MAX_STATED_SIZE_PX = 2000;

function positiveTarget(value: number | undefined, name: string): number | undefined {
  if (value === undefined || (Number.isFinite(value) && value > 0)) return value;
  throw new RangeError(`Invalid metafile ${name}: expected a positive finite number`);
}

/** Bitmap size in pixels. A size over the limits keeps its proportions: the
 *  file's own size is held to the documents' metafile cap, a requested one to
 *  the limits of any decoded raster (pixel-budget.ts). */
export function metafileTarget(
  bytes: Uint8Array,
  options: Readonly<MetafileRenderOptions> = {},
): { width: number; height: number } {
  const { widthPt, heightPt } = metafileSize(bytes) ?? { widthPt: FALLBACK_PT, heightPt: FALLBACK_PT };
  const targetWidth = positiveTarget(options.targetWidthPx, 'targetWidthPx');
  const targetHeight = positiveTarget(options.targetHeightPx, 'targetHeightPx');
  const width = targetWidth ?? (targetHeight ? (targetHeight * widthPt) / heightPt : widthPt * PX_PER_PT);
  const height = targetHeight ?? (targetWidth ? (targetWidth * heightPt) / widthPt : heightPt * PX_PER_PT);
  const maxSide = targetWidth || targetHeight ? MAX_RASTER_DIMENSION : MAX_STATED_SIZE_PX;
  const scale = Math.min(1, maxSide / width, maxSide / height, Math.sqrt(MAX_RASTER_PIXELS / width / height));
  // Rounding up a size close to a limit would cross it.
  const down = scale < 1 || Math.round(width) * Math.round(height) > MAX_RASTER_PIXELS;
  const px = (n: number) => Math.max(1, down ? Math.floor(n * scale) : Math.round(n));
  return { width: px(width), height: px(height) };
}

/**
 * {@link MetafileRenderer.render}. The picture is drawn on a canvas of its
 * own, as in documents, so EMF+ records that clear or replace pixels and
 * drawing outside the picture frame cannot reach other content.
 *
 * What the players could not draw is not reported: the library has no API for
 * omissions (docs/design-docs/core-beliefs.md).
 */
export async function renderMetafileToBitmap(
  bytes: Uint8Array,
  options?: Readonly<MetafileRenderOptions>,
): Promise<ImageBitmap | null> {
  const emf = isEmf(bytes);
  if (!emf && !isWmf(bytes)) return null;
  const { width, height } = metafileTarget(bytes, options);
  // Without a canvas the players return null, like a picture that draws
  // nothing. A missing platform feature is the caller's setup, not a property
  // of the file, so it is an error here, as in the TIFF codec.
  if ((typeof OffscreenCanvas === 'undefined' && typeof document === 'undefined')
    || typeof createImageBitmap !== 'function') {
    throw new Error('Rendering EMF/WMF needs a canvas and createImageBitmap. In Node, call '
      + 'installOffscreenCanvasShim and installImageBitmapShim from @silurus/ooxml/node first.');
  }
  // The caller may reuse or transfer its buffer as soon as this call returns.
  // `bytes.slice()` is no copy of a Node Buffer: it shares the memory.
  const file = new Uint8Array(bytes);
  // The players ask through these faces whether an installed symbol font draws
  // a code (`symbolCodeCoverage`), as they do in documents. Without them the
  // question is decided on metrics that a face without the code can pass, and
  // an equation's `=` comes out as a missing-glyph box.
  const sentinels = await loadNativeRouteSentinels(activeFontSet()).catch(() => null);
  try {
    if (!emf) return await renderWmfToBitmap(file, width, height);
    // Loaded like the document path loads it: a WMF needs no EMF player, and a
    // static import here would add namespace code to every format entry.
    const { renderEmfToBitmap } = await import('./emf.js');
    return (await renderEmfToBitmap(file, width, height)).bitmap;
  } finally {
    if (sentinels) releaseFaces(sentinels);
  }
}
