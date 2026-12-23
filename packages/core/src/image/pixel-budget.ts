// ── Shared raster pixel-dimension budget (DoS / decode-bomb guard) ───────────
//
// One source of truth for the caps that bound encoded raster inputs and retained
// decoded surfaces. Metafile-embedded DIBs cannot request decoder-side resizing,
// so they use the retained-surface limits directly; standalone browser rasters
// may use the larger source limits only when decoded to a bounded display target.

/**
 * Implementation hard ceiling for one raster axis. This rejects obviously huge
 * inputs early; it is not a portable browser capability claim. A runtime or
 * device may impose a lower canvas/decode limit, whose ordinary decode/draw
 * failure remains possible below this ceiling.
 */
export const MAX_RASTER_DIMENSION = 32767;

/**
 * Pixel budget for one decoded raster: 32 MP (2^25 px). A decoded surface is
 * `width × height × 4` bytes of RGBA, so this bounds one bitmap to 128 MiB.
 * A crafted 60000×60000 header (~3.6e9 px → ~14 GB RGBA)
 * is refused before any allocation. With both
 * axes ≤ MAX_RASTER_DIMENSION the product stays ≤ ~1.07e9 — exact in an
 * IEEE-754 double — so a plain numeric comparison suffices (no BigInt).
 */
export const MAX_RASTER_PIXELS = 1 << 25; // 33_554_432 px = 32 MP / 128 MiB RGBA

/**
 * Hard ceiling for the encoded raster's declared source grid. Display-sized
 * decoding may safely retain far fewer pixels than the source contains, but a
 * decoder is still allowed to do implementation-specific intermediate work.
 * Keep obviously hostile headers away from it even when a tiny output was
 * requested. The source ceiling is four times the retained-surface ceiling,
 * bounding a conventional 4-byte full-frame intermediate to 512 MiB while
 * leaving useful headroom for high-resolution authored assets.
 */
export const MAX_RASTER_SOURCE_PIXELS = 1 << 27;

/**
 * Derived source-axis ceiling. A positive grid within the source-pixel budget
 * cannot exceed this value on either axis, so this adds no format-specific
 * magic number (in particular, JPEG's 16-bit SOF bound is not imposed on PNG
 * or TIFF). It keeps error classification and unsafe-number checks explicit.
 */
export const MAX_RASTER_SOURCE_DIMENSION = MAX_RASTER_SOURCE_PIXELS;

/** Maximum decoded RGBA ownership retained or leased per document. */
export const MAX_DECODED_IMAGE_BYTES = MAX_RASTER_PIXELS * 4;

/**
 * Non-disableable aggregate ceiling for caller-configured decoded-image
 * budgets. The ordinary 128 MiB value above is the adaptive default; trusted
 * desktop integrations may raise it, but never beyond the same 512 MiB RGBA
 * envelope used to bound an encoded source grid before browser decoding.
 */
export const HARD_MAX_DECODED_IMAGE_BYTES = MAX_RASTER_SOURCE_PIXELS * 4;

/** Keep simultaneous browser decoders bounded even before exact pixels exist. */
export const MAX_CONCURRENT_IMAGE_DECODES = 2;

/**
 * Largest base grid a pixel-effect pipeline (duotone, CT_Blip effects)
 * decodes: one quarter of the per-surface budget, because the source bitmap,
 * the offscreen backing store, its ImageData and the result bitmap coexist at
 * the peak of one transform.
 */
export const MAX_IMAGE_EFFECT_BASE_PIXELS = Math.floor(MAX_RASTER_PIXELS / 4);

/**
 * Per-picture pixel-effect work ceiling, in pixel visits (one effect pass over
 * one pixel is one visit). CT_Blip's effect list (ECMA-376 §20.1.8.13) is an
 * unbounded `xsd:choice`. Flat point effects cost passes × pixels; spatial
 * kernels additionally charge separable taps, kernel construction/copies, and
 * recursive masks charge every evaluated branch. Named-recipe XML lookup
 * visits consume this same work envelope. Retained-surface budgets bound
 * memory, while this policy independently bounds total effect work. The ceiling reuses
 * the per-image work
 * envelope this policy already grants a decoder for one encoded source grid
 * (MAX_RASTER_SOURCE_PIXELS = 2^27): transforming one picture may not visit
 * more pixels than decoding the largest admissible source. Library policy, not
 * a format limit.
 */
export const MAX_IMAGE_EFFECT_PIXEL_WORK = MAX_RASTER_SOURCE_PIXELS;

/**
 * Maximum pixel-effect passes per picture: the number of full passes over the
 * largest effect base that fit the work ceiling (2^27 / 2^23 = 16). A flat
 * point-effect list can run this many passes at the largest base. Spatial
 * kernels, recursive/control steps and fill work can reach work or workspace
 * limits sooner. The count check also bounds what pixel work cannot see:
 * per-effect fixed costs (lookup tables, colour parsing, cache-key length) on
 * small rasters, where 2^27 visits would admit millions of passes.
 */
export const MAX_IMAGE_EFFECT_PASSES = MAX_IMAGE_EFFECT_PIXEL_WORK / MAX_IMAGE_EFFECT_BASE_PIXELS;

/**
 * Maximum Canvas path commands of one maximal metafile geometry record: up to
 * 0x200000 points in at most 0x10000 closed sub-paths.
 */
export const MAX_METAFILE_PATH_COMMANDS = 0x200000 + 0x10000;

/**
 * Maximum clip work for one metafile playback, in Canvas path commands: four
 * maximal paths' worth. A small file can cut or trace the same region many
 * times over, so this work does not follow from the file's size. What each
 * player charges is stated beside its clip code.
 */
export const MAX_METAFILE_CLIP_COMMANDS = 4 * MAX_METAFILE_PATH_COMMANDS;

export type OoxmlDecodedImageLimitMetric =
  | 'image-dimension'
  | 'image-pixels'
  | 'active-decoded-bytes'
  | 'image-effect-count'
  | 'image-effect-work'
  | 'tiff-lzw-work'
  | 'tiff-packbits-work'
  | 'metafile-path-commands'
  | 'metafile-record-points'
  | 'metafile-record-polygons'
  | 'metafile-record-rectangles'
  | 'metafile-record-text-units';

export interface OoxmlDecodedImageLimitDetails {
  readonly metric: OoxmlDecodedImageLimitMetric;
  readonly limit: number;
  readonly observed: number;
}

function isDecodedImageLimitMetric(value: unknown): value is OoxmlDecodedImageLimitMetric {
  return value === 'image-dimension'
    || value === 'image-pixels'
    || value === 'active-decoded-bytes'
    || value === 'image-effect-count'
    || value === 'image-effect-work'
    || value === 'tiff-lzw-work'
    || value === 'tiff-packbits-work'
    || value === 'metafile-path-commands'
    || value === 'metafile-record-points'
    || value === 'metafile-record-polygons'
    || value === 'metafile-record-rectangles'
    || value === 'metafile-record-text-units';
}

function isNonNegativeSafeInteger(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
}

/** Catchable hard-quota crossing for decoded image surfaces. */
export class OoxmlDecodedImageLimitError extends RangeError {
  readonly code = 'ooxml-decoded-image-limit' as const;

  constructor(
    readonly metric: OoxmlDecodedImageLimitMetric,
    readonly limit: number,
    readonly observed: number,
  ) {
    super(`OOXML decoded image limit exceeded: ${metric} ${observed} > ${limit}`);
    this.name = 'OoxmlDecodedImageLimitError';
    Object.setPrototypeOf(this, OoxmlDecodedImageLimitError.prototype);
  }
}

/**
 * Snapshot a decoded-image quota crossing from this or another bundled core
 * realm. Every caller-controlled property read stays inside the guard so a
 * hostile Proxy or accessor cannot escape, and only clone-safe scalar fields
 * leave this boundary.
 */
export function getOoxmlDecodedImageLimitDetails(
  error: unknown,
): OoxmlDecodedImageLimitDetails | undefined {
  if (!error || typeof error !== 'object') return undefined;
  try {
    const candidate = error as {
      readonly code?: unknown;
      readonly metric?: unknown;
      readonly limit?: unknown;
      readonly observed?: unknown;
    };
    const code = candidate.code;
    const metric = candidate.metric;
    const limit = candidate.limit;
    const observed = candidate.observed;
    if (
      code !== 'ooxml-decoded-image-limit'
      || !isDecodedImageLimitMetric(metric)
      || !isNonNegativeSafeInteger(limit)
      || !isNonNegativeSafeInteger(observed)
      || observed <= limit
    ) {
      return undefined;
    }
    return { metric, limit, observed };
  } catch {
    return undefined;
  }
}

export function isOoxmlDecodedImageLimitError(
  error: unknown,
): error is OoxmlDecodedImageLimitError {
  if (!getOoxmlDecodedImageLimitDetails(error)) return false;
  try {
    const candidate = error as { readonly name?: unknown; readonly message?: unknown };
    return typeof candidate.name === 'string' && typeof candidate.message === 'string';
  } catch {
    return false;
  }
}
