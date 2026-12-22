// Stand-alone EMF / WMF playback for callers that hold a metafile's bytes
// outside a document (the `@silurus/ooxml/metafile` entry). The document
// image path (`raster-or-metafile.ts`) keeps its own lazy EMF load; this
// module is reached only through the opt-in entry.

import { playEmf } from './emf.js';
import { isEmf, isWmf, playWmf } from './wmf.js';

/**
 * The 2D context members playback uses. A browser's `CanvasRenderingContext2D`
 * and `OffscreenCanvasRenderingContext2D` and the contexts of Node canvas
 * packages (such as `skia-canvas` and `@napi-rs/canvas`), whose declarations
 * are not assignable to the DOM types, all satisfy it.
 */
export interface MetafileContext2D {
  fillStyle: unknown;
  strokeStyle: unknown;
  lineWidth: number;
  lineCap: string;
  lineJoin: string;
  font: string;
  textAlign: string;
  textBaseline: string;
  direction: string;
  save(): void;
  restore(): void;
  translate(x: number, y: number): void;
  rotate(angle: number): void;
  scale(x: number, y: number): void;
  beginPath(): void;
  closePath(): void;
  moveTo(x: number, y: number): void;
  lineTo(x: number, y: number): void;
  bezierCurveTo(x1: number, y1: number, x2: number, y2: number, x: number, y: number): void;
  ellipse(
    x: number, y: number, radiusX: number, radiusY: number,
    rotation: number, startAngle: number, endAngle: number, counterclockwise?: boolean,
  ): void;
  rect(x: number, y: number, width: number, height: number): void;
  clip(fillRule?: 'nonzero' | 'evenodd'): void;
  fill(fillRule?: 'nonzero' | 'evenodd'): void;
  stroke(): void;
  setLineDash(segments: number[]): void;
  fillRect(x: number, y: number, width: number, height: number): void;
  fillText(text: string, x: number, y: number): void;
  measureText(text: string): { readonly width: number };
  drawImage(image: unknown, x: number, y: number, width: number, height: number): void;
}

/** A metafile's intended picture size, in points (1/72 inch). */
export interface MetafileSize {
  readonly widthPt: number;
  readonly heightPt: number;
}

/** Options for {@link playMetafile}. */
export interface MetafilePlaybackOptions {
  /** Receives, once per playback, the content the picture was drawn without
   *  (each entry once), as the document image path reports it. */
  readonly onUnsupported?: (records: readonly string[]) => void;
  /** Font family names the metafile's text names, mapped to the family the
   *  context should paint them with. Unmapped names paint as authored. */
  readonly fontFamilies?: ReadonlyMap<string, string>;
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
 * The picture size an EMF or WMF states in its header, in points, or `null`
 * when the bytes are not a metafile or state no usable size.
 *
 * - EMF: the header's picture frame (`rclFrame`, in .01 mm).
 * - Placeable WMF: the bounding box divided by its logical units per inch.
 * - Other WMF, and a placeable one whose header states no size: the first
 *   window extent (`META_SETWINDOWEXT`) set under `MM_ISOTROPIC` or
 *   `MM_ANISOTROPIC`, read at 96 logical units per inch. Such a file names
 *   no physical unit, so this is an estimate: it assumes the player's own
 *   device of 96 pixels per inch, and later mapping changes in the file can
 *   make the drawing's proportions differ.
 *
 * Use it to choose the target size of {@link playMetafile}. The value comes
 * from the file as it is and can be very large or very uneven: cap the canvas
 * derived from it. Reads the header and, for a non-placeable WMF, the records
 * up to the first window extent; it never draws.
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

/**
 * Play an EMF (including EMF+ dual files) or WMF onto `ctx`, mapping the
 * picture onto the `width`×`height` rectangle at the context's origin.
 * Returns `true` when anything was painted, `false` for bytes that are not a
 * metafile, a non-positive or non-finite size, or a picture that painted
 * nothing; the canvas is then unchanged.
 *
 * The picture is painted over what the canvas shows, as a picture in a
 * document is painted over its page. It paints only inside the rectangle and
 * erases nothing: an EMF+ record that clears the picture to a colour paints
 * that colour, and one that clears it to transparent leaves the canvas as it
 * is.
 *
 * Any 2D context works, so Node needs no canvas shim: pass the context of the
 * canvas package in use. Bitmaps embedded in the metafile are the exception:
 * they are copied through a temporary canvas, which Node gets only after
 * `installOffscreenCanvasShim` from `@silurus/ooxml/node`; without one they
 * are left out.
 *
 * The context's state (transform, clip, styles) is restored on return, also
 * when playback throws. The current path is not part of that state: it is
 * replaced, so finish a path of your own before calling.
 *
 * Playback applies the same bounds as pictures inside documents; an EMF over
 * the path-command budget throws `OoxmlDecodedImageLimitError`, and what it had
 * painted until then stays.
 */
export function playMetafile(
  bytes: Uint8Array,
  ctx: MetafileContext2D,
  width: number,
  height: number,
  options: MetafilePlaybackOptions = {},
): boolean {
  if (!(width > 0 && height > 0 && Number.isFinite(width) && Number.isFinite(height))) {
    return false;
  }
  const { onUnsupported, fontFamilies } = options;
  const emf = isEmf(bytes);
  if (!emf && !isWmf(bytes)) return false;
  // The players are typed for the DOM contexts; MetafileContext2D lists what
  // they use of them. Two uses are optional: `fontKerning` is set only where
  // it exists, and `clearRect` is not reached in overlay playback.
  const target = ctx as unknown as CanvasRenderingContext2D;
  ctx.save();
  try {
    // A document picture is a raster of exactly this size; the clip gives a
    // caller's canvas the same boundary.
    ctx.beginPath();
    ctx.rect(0, 0, width, height);
    ctx.clip();
    // The document image path rasterizes metafiles with round joins and caps
    // (renderEmfToBitmap / renderWmfToBitmap); match it.
    ctx.lineJoin = 'round';
    ctx.lineCap = 'round';
    return emf
      ? playEmf(bytes, target, width, height, {
          overlay: true,
          ...(onUnsupported ? { onUnsupported } : {}),
          ...(fontFamilies ? { fontFamilies } : {}),
        })
      : playWmf(bytes, target, width, height, onUnsupported, fontFamilies);
  } finally {
    ctx.restore();
  }
}
