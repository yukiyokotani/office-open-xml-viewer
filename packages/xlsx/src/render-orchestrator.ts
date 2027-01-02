import { decodeSvgBlobOnMainThread } from '@silurus/ooxml-core/worker';
import type { CjkLang } from '@silurus/ooxml-core';
import { ERROR_PLACEHOLDER_TEXT_HOST, onDemandModule } from '@silurus/ooxml-core/internal/part-failures';
import { XlsxErrorPlaceholderRequired } from './part-failures.js';
import { chartFontSubstitutions, withChartFontSubstitutions } from '@silurus/ooxml-core/internal/chart-font-sources';
import {
  defaultDpr,
  isHTMLCanvas,
  clampCanvasSize,
  getCachedSvgImageByPath,
  getCachedDuotoneBitmapByPath,
  inspectCachedRasterSource,
  isBrowserResizableRasterMimeType,
  isDecodeTargetResizableRasterFormat,
  withBitmapCacheLease,
  normalizeImageResourceOptions,
  planDecodedImageTargets,
  preferVectorBlip,
  metafileRasterSize,
  sourceRasterTargetSize,
  isOoxmlDecodedImageLimitError,
  OoxmlResourceLimitError,
  blipEffectsCoverageReach,
  srcRectHasVisibleArea,
  isTerminalImageAcquisitionError,
  isTiffDecodeError,
  isOptionalImageCodecUnavailableError,
  EMU_PER_PT,
  EMU_PER_PX,
  PT_TO_PX,
  type MathRenderer,
  type ChartThreeDRenderer,
  type ChartRegionMapRenderer,
  type ChartExRenderer,
  type TiffRenderer,
  type SrcRect,
  type Duotone,
  type BlipPixelEffects,
  type OffscreenFactory,
  type SvgBlobDecoder,
  type ImageResourceOptions,
  chartImageFillKey,
  ensureClassicChartRenderer,
  chartImageFillNeedsRenderedSize,
  chartFillRenderedSizeKey,
  collectChartFillRenderedSizes,
  chartImageFillStoreLookup,
  assertChartFillRenderedSizeCount,
  chartImageFillPixelTransform,
  chartImageFillUsageSize,
  collectChartImageFillUsages,
  collectChartImageFillUsagesForCharts,
  type ChartImageFillUsage,
  type ChartImageFillUsageSize,
} from '@silurus/ooxml-core';
import type { ParsedWorkbook, ShapeInfo, Worksheet, ViewportRange, RenderViewportOptions } from './types.js';
import {
  renderViewport,
  bindXlsxCanvasFonts,
  pinXlsxGridGeometry,
  getGridGeometryForWorksheet,
  HEADER_W,
  HEADER_H,
} from './renderer.js';
import { prepareWorksheetMath, worksheetHasUncachedMath } from './render/shape-math.js';
import {
  imageCacheKey,
  imagePixelTransform,
  imageAnchorEffectFrame,
  groupLeafEffectFrame,
  blipEffectFramePt,
} from './render/picture.js';
import { applyAutoRowHeights, hasPreparedAutoRowHeights } from './render/auto-row-height.js';
import { inheritSheetRenderCache } from './render/sheet-render-cache.js';
export { clearPatternCache } from './render/cell-fill.js';
import { GridGeometry } from './internal/grid-geometry.js';
import type { SheetAxis } from './internal/grid-axis-geometry.js';
import { inheritWorksheetSizeContext } from './internal/worksheet-size-context.js';
import type { CellAnchorSizeFacts } from './internal/cell-anchor-geometry.js';
import { resolveWorksheetAnchorRect } from './internal/initial-anchor-sizes.js';
import { rotatedImageBounds } from './internal/image-anchor-transform.js';
import {
  clearOptionalImageUnavailable,
  markOptionalImageUnavailable,
} from './internal/optional-image-fallback.js';
import { getWorksheetPolicy } from './worksheet-policy-context.js';

/** Internal viewer-to-renderer commit latch. It is intentionally not re-exported
 * from the package API: standalone renderer callers do not own viewer lifecycle. */
const XLSX_RENDER_COMMIT_GUARD: unique symbol = Symbol('xlsx-render-commit-guard');

type GuardedRenderViewportOptions = RenderViewportOptions & {
  readonly [XLSX_RENDER_COMMIT_GUARD]?: () => boolean;
};

/** Attach the internal lifecycle latch without widening the public renderer
 * option type. Kept format-local because only the XLSX viewer has this frame
 * preparation/commit split. */
export function withXlsxRenderCommitGuard(
  options: RenderViewportOptions,
  guard: () => boolean,
): RenderViewportOptions {
  return { ...options, [XLSX_RENDER_COMMIT_GUARD]: guard } as RenderViewportOptions;
}

/** The internal lifecycle latch attached by {@link withXlsxRenderCommitGuard}. */
export function xlsxRenderCommitGuardOf(options: RenderViewportOptions): (() => boolean) | undefined {
  return (options as GuardedRenderViewportOptions)[XLSX_RENDER_COMMIT_GUARD];
}

/** What `prefetchImages` needs to decode one picture: the raster `imagePath`
 *  (also the cache key), its `mimeType`, the optional svgBlip vector path, and
 *  the picture's intended draw size in points (sizes a metafile raster; 0 ⇒
 *  decoder fallback). */
interface ImageRef {
  imagePath: string;
  mimeType: string;
  svgImagePath?: string;
  widthPt?: number;
  heightPt?: number;
  /** The picture's `<a:srcRect>` crop (§20.1.8.55), when present. Forces the
   *  raster decode (the crop math needs native bitmap pixels) and, for a
   *  metafile, scales the raster up to the full picture frame so the fractional
   *  crop lands correctly (see `metafileRasterSize`). */
  srcRect?: SrcRect | null;
  /** The picture's decode-time pixel transform: its ordered CT_Blip effects
   *  (§20.1.8.13) or a lone `<a:duotone>` recolour (§20.1.8.23). The base
   *  bitmap is decoded, then transformed once; the result is cached under
   *  {@link imageCacheKey}(imagePath, transform). */
  duotone?: Duotone | BlipPixelEffects | null;
  /** Chart marker effects are authored paint. If the pixel pipeline cannot
   * apply them, omit the marker instead of substituting the original image. */
  failClosedOnDuotoneFailure?: boolean;
  targetWidthPx?: number;
  targetHeightPx?: number;
  /** Set only for browser-resizable rasters admitted by the shared plan. */
  plannedPixelLimit?: number;
}

function maxDefined(left: number | undefined, right: number | undefined): number | undefined {
  if (left === undefined) return right;
  if (right === undefined) return left;
  return Math.max(left, right);
}

/** Merge crop constraints for one shared decoded source. The horizontal and
 * vertical inset pairs can come from different placements: choosing the
 * smallest visible fraction on each axis yields a full-source raster at least
 * as large as every individual placement requires. A zero-inset object remains
 * non-null when any placement is cropped, so vector preference stays disabled. */
function conservativeSrcRect(
  left: SrcRect | null | undefined,
  right: SrcRect | null | undefined,
): SrcRect | null {
  if (!left && !right) return null;
  const leftWidth = left ? 1 - left.l - left.r : 1;
  const rightWidth = right ? 1 - right.l - right.r : 1;
  const horizontal = rightWidth < leftWidth ? right : left;
  const leftHeight = left ? 1 - left.t - left.b : 1;
  const rightHeight = right ? 1 - right.t - right.b : 1;
  const vertical = rightHeight < leftHeight ? right : left;
  return {
    l: horizontal?.l ?? 0,
    r: horizontal?.r ?? 0,
    t: vertical?.t ?? 0,
    b: vertical?.b ?? 0,
  };
}

function mergedSvgImagePath(
  left: string | undefined,
  right: string | undefined,
): string | undefined {
  if (!left) return right;
  if (!right) return left;
  // Conflicting vector twins cannot safely share either path; use the common
  // raster source instead.
  return left === right ? left : undefined;
}

function mergeImageRef(left: ImageRef, right: ImageRef): ImageRef {
  return {
    ...left,
    svgImagePath: mergedSvgImagePath(left.svgImagePath, right.svgImagePath),
    widthPt: maxDefined(left.widthPt, right.widthPt),
    heightPt: maxDefined(left.heightPt, right.heightPt),
    srcRect: conservativeSrcRect(left.srcRect, right.srcRect),
    failClosedOnDuotoneFailure:
      left.failClosedOnDuotoneFailure || right.failClosedOnDuotoneFailure || undefined,
    targetWidthPx: maxDefined(left.targetWidthPx, right.targetWidthPx),
    targetHeightPx: maxDefined(left.targetHeightPx, right.targetHeightPx),
  };
}

function setImageRef(refs: Map<string, ImageRef>, key: string, ref: ImageRef): void {
  const prior = refs.get(key);
  refs.set(key, prior ? mergeImageRef(prior, ref) : ref);
}

interface CellAnchorRange extends CellAnchorSizeFacts {
  rotation?: number;
  /** The leaves of a group; each is turned about its own centre. */
  shapes?: readonly Pick<ShapeInfo, 'x' | 'y' | 'w' | 'h' | 'rot'>[];
}

/** What culling and decoding read of a {@link GridGeometry}. */
export interface SheetGeometry extends Pick<GridGeometry, 'effectiveFrozenBands'> {
  axesAtScale(scale: number): { readonly col: SheetAxis; readonly row: SheetAxis };
}

function anchorDisplaySize(
  anchor: CellAnchorRange,
  ws: Worksheet,
  geometry: SheetGeometry | undefined,
  scale: number,
): { width: number; height: number } | null {
  const axes = geometry ?? getGridGeometryForWorksheet(ws);
  const { col, row } = axes.axesAtScale(scale);
  // Decode sizing uses the same display rectangle as paint and hit-testing.
  const rect = resolveWorksheetAnchorRect(ws, anchor, col, row, scale);
  return rect.width > 0 && rect.height > 0 ? { width: rect.width, height: rect.height } : null;
}

/** Effect reach per side as a fraction of the anchor rectangle, or null
 * when it cannot be bounded statically (see blipEffectsCoverageReach). */
type EffectCullReach = { readonly x: number; readonly y: number } | null;
const NO_EFFECT_REACH: EffectCullReach = { x: 0, y: 0 };

function chainCullReach(
  effects: readonly import('@silurus/ooxml-core').BlipEffect[] | undefined,
  leafCx: number, leafCy: number, anchorCx: number, anchorCy: number,
): EffectCullReach {
  if (!effects?.length) return NO_EFFECT_REACH;
  const reach = blipEffectsCoverageReach(effects, leafCx, leafCy);
  if (reach === null) return null;
  if (reach.x === 0 && reach.y === 0) return NO_EFFECT_REACH;
  if (!(anchorCx > 0 && anchorCy > 0)) return null;
  return { x: reach.x / anchorCx, y: reach.y / anchorCy };
}

function maxCullReach(left: EffectCullReach, right: EffectCullReach): EffectCullReach {
  return left === null || right === null ? null : { x: Math.max(left.x, right.x), y: Math.max(left.y, right.y) };
}

function anchorMayIntersectViewport(
  anchor: CellAnchorRange,
  ws: Worksheet,
  viewport: ViewportRange | undefined,
  geometry?: SheetGeometry,
  frame?: {
    readonly width: number;
    readonly height: number;
    readonly scale: number;
    readonly freezeRows: number;
    readonly freezeCols: number;
  },
  effectReach: EffectCullReach = NO_EFFECT_REACH,
): boolean {
  // Tagged acquisition facts share paint's validity policy even for a whole
  // sheet preload. Preserve the historical eager preload for untagged models.
  // A CT_Blip chain that can paint outside its rectangle (blur grow, glow,
  // shadow, reflection, offset) is culled by its conservative reach; one whose
  // reach cannot be bounded statically is acquired without viewport culling.
  if (!viewport || effectReach === null) return anchor.anchorTag === undefined
    || anchorDisplaySize(anchor, ws, geometry, frame?.scale ?? 1) !== null;
  const axes = geometry ?? getGridGeometryForWorksheet(ws);
  const scale = frame?.scale ?? 1;
  const { col, row } = axes.axesAtScale(scale);
  // Culling uses the same display rectangle as paint (single resolver).
  const rect = resolveWorksheetAnchorRect(ws, anchor, col, row, scale);
  if (rect.width <= 0 || rect.height <= 0) return false;
  const reachX = rect.width * effectReach.x, reachY = rect.height * effectReach.y;
  const boundsOf = (x: number, y: number, width: number, height: number, rotation?: number) => rotatedImageBounds(
    { x: x - reachX, y: y - reachY, width: width + 2 * reachX, height: height + 2 * reachY },
    rotation,
  );
  const effectiveFreeze = frame
    ? axes.effectiveFrozenBands({
        scale,
        width: frame.width,
        height: frame.height,
        headerWidth: HEADER_W,
        headerHeight: HEADER_H,
        rows: frame.freezeRows,
        cols: frame.freezeCols,
      })
    : { rows: ws.freezeRows ?? 0, cols: ws.freezeCols ?? 0 };
  const intersects = (
    start: number,
    end: number,
    frozenEnd: number,
    scrollStart: number,
    scrollEnd: number,
  ) => {
    const low = Math.min(start, end);
    const high = Math.max(start, end);
    return (low < frozenEnd && high > 0)
      || (low < scrollEnd && high > scrollStart);
  };
  const visible = (bounds: ReturnType<typeof boundsOf>) => intersects(
    bounds.x,
    bounds.x + bounds.width,
    col.offsetOf(effectiveFreeze.cols + 1),
    col.offsetOf(viewport.col),
    col.offsetOf(viewport.col + viewport.cols),
  ) && intersects(
    bounds.y,
    bounds.y + bounds.height,
    row.offsetOf(effectiveFreeze.rows + 1),
    row.offsetOf(viewport.row),
    row.offsetOf(viewport.row + viewport.rows),
  );
  return visible(boundsOf(rect.x, rect.y, rect.width, rect.height, anchor.rotation))
    || (anchor.shapes?.some((leaf) => leaf.rot !== 0 && visible(boundsOf(
      rect.x + leaf.x * rect.width, rect.y + leaf.y * rect.height,
      leaf.w * rect.width, leaf.h * rect.height, leaf.rot,
    ))) ?? false);
}

/** Fetch one image's bytes by zip path and resolve them to a drawable
 *  `CanvasImageSource`, preferring the Microsoft svgBlip vector original
 *  (MS-ODRAWXML). Unified across the top-level twoCellAnchor picture
 *  (`ImageAnchor`) and the `<xdr:grpSp>` leaf (`ShapeGeom` image) — both carry a
 *  raster `imagePath` fallback plus an optional `svgImagePath`. The svgBlip
 *  vector branch applies only when the picture is NOT cropped (shared
 *  `preferVectorBlip` gate): with an `<a:srcRect>` crop we force the raster,
 *  because the renderer's crop math needs the decoded bitmap's native pixel grid
 *  (an SVG element has none).
 *
 *  All decode paths go through the SAME per-`fetchImage` core caches that
 *  docx and pptx use (issue #781), so xlsx no longer keeps its own owned bitmap
 *  map:
 *   - raster/metafile (+ any `<a:duotone>` recolour, §20.1.8.23) →
 *     {@link getCachedDuotoneBitmapByPath}, a thin two-layer wrapper over the
 *     path-keyed `getCachedBitmapByPath` (content-sniffs the bytes: a WMF, which
 *     `createImageBitmap` can't decode, is rasterized by the shared minimal
 *     player at a size derived from `widthPt`/`heightPt`; a true EMF — or a WMF
 *     with no geometry — resolves to `null`, so the picture is skipped rather
 *     than crashing). With no duotone this is exactly the base-bitmap decode.
 *   - SVG vector original → `getCachedSvgImageByPath` (decodes to an
 *     `HTMLImageElement`, because `createImageBitmap` cannot rasterize SVG in
 *     every browser).
 *   - SVG-only picture with duotone → bounded host/worker SVG rasterization,
 *     followed by the shared bitmap duotone cache and pixel transform.
 *  Bytes are fetched lazily by zip path through `fetchImage` (twin of
 *  pptx/docx's `fetchImage`) instead of being inlined as base64; the decoded
 *  bitmaps are owned by those shared caches (LRU-bounded, closed on eviction and
 *  on the per-document `drop*` at destroy / re-parse) rather than by the caller's
 *  lookup map.
 *
 *  Returns `null` for an unsupported metafile so the renderer skips a missing
 *  source. */
export async function decodeImageSource(
  imagePath: string,
  mimeType: string,
  svgImagePath: string | undefined,
  fetchImage: (path: string, mime: string) => Promise<Blob>,
  widthPt = 0,
  heightPt = 0,
  srcRect: SrcRect | null = null,
  duotone: Duotone | BlipPixelEffects | null = null,
  offscreenFactory?: OffscreenFactory,
  failClosedOnDuotoneFailure = false,
  tiff?: TiffRenderer,
  target?: Readonly<{ targetWidthPx: number; targetHeightPx: number }>,
  svgDecoder?: SvgBlobDecoder,
  plannedPixelLimit?: number,
): Promise<CanvasImageSource | null> {
  const dataIsSvg = mimeType === 'image/svg+xml';
  // A cropped metafile must rasterize at its FULL picture frame, not the visible
  // sub-rect, so the fractional crop lands correctly; raster blips and uncropped
  // metafiles pass the box through unchanged. The shared base cache retains
  // exact required-resolution variants and reuses a larger sufficient one.
  // An ordered chain's caller already supplies the full source frame
  // (blipEffectFramePt), which is also the cropped metafile's raster frame.
  const sized = duotone && 'effects' in duotone
    ? (srcRect && !srcRectHasVisibleArea(srcRect) ? null : { widthPt, heightPt })
    : metafileRasterSize(mimeType, srcRect, widthPt, heightPt);
  if (!sized) return null;
  const decodeRaster = (): Promise<ImageBitmap | null> =>
    getCachedDuotoneBitmapByPath(imagePath, mimeType, duotone, fetchImage, {
      widthPt: sized.widthPt,
      heightPt: sized.heightPt,
      offscreenFactory,
      failClosedOnDuotoneFailure,
      tiff,
      // ECMA-376 §20.1.8.23 applies to picture pixels regardless of source
      // encoding. SVG-only blips first acquire a readable raster via the same
      // host decoder used by workers, then share the raster effect cache,
      // pixel budgets and teardown. A raster twin still owns effects when present.
      // Also forwarded for raster pictures: a nested CT_Blip image fill
      // (fillOverlay/fill) may reference an SVG that needs the same bridge.
      svgDecoder: svgDecoder ?? (typeof Image !== 'undefined' ? decodeSvgBlobOnMainThread : undefined),
      ...(target ?? {}),
      ...(plannedPixelLimit ? { maxRetainedPixels: plannedPixelLimit } : {}),
    });
  // Shared vector-vs-raster gate (see core preferVectorBlip). When it returns
  // true, `blip.svgImagePath` is narrowed to string.
  const blip = { svgImagePath, srcRect };
  if (!duotone && preferVectorBlip(blip)) {
    // No crop: prefer the vector original; fall back to the raster on decode
    // failure (or, when `imagePath` is itself the SVG, the SVG decoder again).
    // A cropped picture skips this branch so the crop math (below, in the
    // renderer) runs on the raster bitmap's native pixel dimensions.
    try {
      return await getCachedSvgImageByPath(blip.svgImagePath, fetchImage, {
        ...target,
        maxRetainedPixels: plannedPixelLimit,
        workerDecoder: svgDecoder,
      });
    } catch (error) {
      // Archive governance failures terminate the render; only content/codec
      // failures may select the authored raster twin.
      if (isTerminalImageAcquisitionError(error)) throw error;
      return dataIsSvg
        ? getCachedSvgImageByPath(imagePath, fetchImage, {
            ...target,
            maxRetainedPixels: plannedPixelLimit,
            workerDecoder: svgDecoder,
          })
        : decodeRaster();
    }
  }
  if (dataIsSvg && duotone) return decodeRaster();
  if (dataIsSvg) {
    // svg-only picture with no separate `svgImagePath` field (defensive): the
    // raster decoder (createImageBitmap) can't rasterize SVG.
    return getCachedSvgImageByPath(imagePath, fetchImage, {
      ...target,
      maxRetainedPixels: plannedPixelLimit,
      workerDecoder: svgDecoder,
    });
  }
  return decodeRaster();
}

/** Collect every embedded image referenced by a worksheet, resolve each against
 *  the shared per-`fetchImage` core caches, and record the drawable in
 *  `imageCache` under {@link imageCacheKey}(path, duotone) — the renderer's
 *  synchronous lookup key. Images appear either as a top-level twoCellAnchor
 *  `<xdr:pic>` (in `ws.images`) or as a leaf inside an `<xdr:grpSp>` (a
 *  `ShapeGeom` with `type: 'image'`); BOTH are collected so the renderer never
 *  hits a missing source during the synchronous draw. De-duped by lookup key so a
 *  path shared across anchors is resolved once per pass.
 *
 *  `imageCache` is a pure synchronous-lookup layer, NOT the owner of the decoded
 *  bitmaps: every image is re-resolved through `decodeImageSource` on each pass
 *  (the way docx/pptx do), so a still-referenced blip whose bitmap was
 *  LRU-evicted (and closed) by the shared cache is transparently re-decoded
 *  rather than served stale/closed — a resolved bitmap always comes from a live
 *  shared-cache entry. A shared-cache hit re-fetches no bytes and re-runs no
 *  decode, so a steady-state pass only awaits already-settled promises. Storing
 *  `null` for an unsupported metafile (true EMF / geometry-less WMF) lets the
 *  renderer skip a falsy source without a re-fetch.
 *
 *  A no-op when `fetchImage` is absent (no byte source). Ordinary per-image
 *  failures are swallowed so one broken picture doesn't sink the grid. A TIFF
 *  unavailable because its optional codec is missing or cannot decode it is
 *  retained as a frame-local placeholder mark; decoded-image quota failures
 *  remain actionable. */
export async function prefetchImages(
  ws: Worksheet,
  imageCache: Map<string, CanvasImageSource | null>,
  fetchImage: ((path: string, mime: string) => Promise<Blob>) | undefined,
  // Optional offscreen-surface factory for the `<a:duotone>` pixel transform,
  // injected in environments without a global `OffscreenCanvas` (or by tests).
  // Defaults to the real `OffscreenCanvas` when the runtime provides one.
  opts?: {
    offscreenFactory?: OffscreenFactory;
    viewport?: ViewportRange;
    width?: number;
    height?: number;
    cellScale?: number;
    freezeRows?: number;
    freezeCols?: number;
    tiff?: TiffRenderer;
    effectiveDpr?: number;
    svgDecoder?: SvgBlobDecoder;
    imageResources?: ImageResourceOptions;
    /** Chart modules the paint uses; the per-rendered-size preparation pass
     * must lay charts out exactly as the paint will. */
    threeD?: ChartThreeDRenderer;
    regionMap?: ChartRegionMapRenderer;
    chartEx?: ChartExRenderer;
    regionalFormat?: string;
    /** The canvas realm's loaded font sources (chart text substitutions). */
    fontSources?: import('./types.js').XlsxLoadedFontSources;
    /** The sizes that the paint uses, if they are not those of the screen. */
    geometry?: SheetGeometry;
  },
): Promise<void> {
  // This map is only the synchronous lookup for the current frame. Never keep
  // entries from another worksheet/frame: their shared-cache owners may have
  // evicted and closed the underlying drawable in the meantime.
  imageCache.clear();
  clearOptionalImageUnavailable(imageCache);
  if (!fetchImage) return;
  const fetch = fetchImage;
  const refs = new Map<string, ImageRef>();
  const geometry = opts?.geometry ?? (opts?.viewport ? getGridGeometryForWorksheet(ws) : undefined);
  const frame = opts?.viewport && opts.width !== undefined && opts.height !== undefined
    ? {
        width: opts.width,
        height: opts.height,
        scale: opts.cellScale ?? 1,
        freezeRows: opts.freezeRows ?? ws.freezeRows ?? 0,
        freezeCols: opts.freezeCols ?? ws.freezeCols ?? 0,
      }
    : undefined;
  if (ws.images) {
    for (const img of ws.images) {
      if (!anchorMayIntersectViewport(
        img,
        ws,
        opts?.viewport,
        geometry,
        frame,
        (effectFrame => chainCullReach(img.blipEffects, effectFrame.cx, effectFrame.cy,
          effectFrame.cx, effectFrame.cy))(imageAnchorEffectFrame(img)),
      )) continue;
      const display = anchorDisplaySize(img, ws, geometry, opts?.cellScale ?? 1);
      // Key by (path + duotone colours) so a recoloured picture is looked up
      // separately from the raw blip (§20.1.8.23).
      const effectFrame = imageAnchorEffectFrame(img);
      const transform = imagePixelTransform(img, effectFrame);
      // CT_Blip spatial effects are evaluated on the authored physical frame
      // (see blipEffectFramePt); plain and duotone pictures keep display sizing.
      const physical = img.blipEffects?.length ? blipEffectFramePt(effectFrame) : null;
      const usesDisplaySize = img.anchorTag !== undefined || (img as CellAnchorSizeFacts).__turnedBox;
      setImageRef(refs, imageCacheKey(img.imagePath, transform, effectFrame), {
        imagePath: img.imagePath,
        mimeType: img.mimeType,
        svgImagePath: img.svgImagePath,
        // Tagged placement and WMF/EMF raster preparation share the resolved
        // display size, including a retained viewer reference. Untagged models
        // preserve native sizing, except that their native extent is the
        // anchor's, not the picture's, when the anchor holds the turned box.
        // decodeImageSource expands crop once.
        widthPt: physical ? physical.widthPt : usesDisplaySize
          ? (display?.width ?? 0) * (EMU_PER_PX / EMU_PER_PT)
          : img.nativeExtCx > 0 ? img.nativeExtCx / EMU_PER_PT : 0,
        heightPt: physical ? physical.heightPt : usesDisplaySize
          ? (display?.height ?? 0) * (EMU_PER_PX / EMU_PER_PT)
          : img.nativeExtCy > 0 ? img.nativeExtCy / EMU_PER_PT : 0,
        // An `<a:srcRect>` crop forces the raster decode (native pixel grid)
        // and, for a metafile, the full-frame raster size.
        srcRect: img.srcRect ?? null,
        duotone: transform,
        ...(() => {
          const target = display && opts?.effectiveDpr
            ? sourceRasterTargetSize(
                display.width * opts.effectiveDpr,
                display.height * opts.effectiveDpr,
                img.srcRect,
              )
            : null;
          return target ? { targetWidthPx: target.width, targetHeightPx: target.height } : {};
        })(),
      });
    }
  }
  if (ws.shapeGroups) {
    for (const grp of ws.shapeGroups) {
      if (!anchorMayIntersectViewport(
        grp,
        ws,
        opts?.viewport,
        geometry,
        frame,
        grp.shapes.reduce<EffectCullReach>((reach, shape) => shape.geom?.type === 'image'
          ? maxCullReach(reach, chainCullReach(shape.geom.blipEffects, grp.nativeExtCx * shape.w,
            grp.nativeExtCy * shape.h, grp.nativeExtCx, grp.nativeExtCy))
          : reach, NO_EFFECT_REACH),
      )) continue;
      for (const shape of grp.shapes) {
        if (shape.fill?.fillType === 'image') {
          // A picture fill (OpenDocument `draw:fill-image`): its natural
          // bitmap, keyed by path; the painter scales it as a pattern.
          setImageRef(refs, shape.fill.imagePath, {
            imagePath: shape.fill.imagePath,
            mimeType: shape.fill.mimeType,
          });
        }
        if (shape.geom.type === 'image') {
          const display = anchorDisplaySize(grp, ws, geometry, opts?.cellScale ?? 1);
          const effectFrame = groupLeafEffectFrame(grp, shape);
          const transform = imagePixelTransform(shape.geom, effectFrame);
          const physical = shape.geom.blipEffects?.length ? blipEffectFramePt(effectFrame) : null;
          setImageRef(refs, imageCacheKey(shape.geom.imagePath, transform, effectFrame), {
            imagePath: shape.geom.imagePath,
            mimeType: shape.geom.mimeType,
            svgImagePath: shape.geom.svgImagePath,
            // Resolve the group's display extent, then apply the existing
            // normalized leaf transform. Crop expansion remains in the decoder.
            widthPt: physical ? physical.widthPt : grp.anchorTag !== undefined
              ? (display?.width ?? 0) * shape.w * (EMU_PER_PX / EMU_PER_PT)
              : grp.nativeExtCx > 0 ? (grp.nativeExtCx * shape.w) / EMU_PER_PT : 0,
            heightPt: physical ? physical.heightPt : grp.anchorTag !== undefined
              ? (display?.height ?? 0) * shape.h * (EMU_PER_PX / EMU_PER_PT)
              : grp.nativeExtCy > 0 ? (grp.nativeExtCy * shape.h) / EMU_PER_PT : 0,
            // A crop forces the raster decode (native pixel grid for the crop)
            // and, for a metafile, the full-frame raster size.
            srcRect: shape.geom.srcRect ?? null,
            duotone: transform,
            ...(() => {
              const target = display && opts?.effectiveDpr
                ? sourceRasterTargetSize(
                    display.width * shape.w * opts.effectiveDpr,
                    display.height * shape.h * opts.effectiveDpr,
                    shape.geom.srcRect,
                  )
                : null;
              return target ? { targetWidthPx: target.width, targetHeightPx: target.height } : {};
            })(),
          });
        }
      }
    }
  }
  const charts = ws.charts ?? [];
  const chartGeometry = charts.length > 0
    ? geometry ?? getGridGeometryForWorksheet(ws)
    : geometry;
  const chartDescriptors: Array<{
    chart: Worksheet['charts'][number];
    frame: Parameters<typeof chartImageFillUsageSize>[1];
    usages: Array<{
      usage: ChartImageFillUsage;
      size: ChartImageFillUsageSize;
    }>;
    displayWidth: number;
    displayHeight: number;
  }> = [];
  for (const chart of charts) {
    if (!anchorMayIntersectViewport(
      chart,
      ws,
      opts?.viewport,
      chartGeometry,
      frame,
    )) continue;
    const display = anchorDisplaySize(chart, ws, chartGeometry, opts?.cellScale ?? 1);
    if (!display
      || !Number.isFinite(display.width)
      || !Number.isFinite(display.height)
      || display.width <= 0
      || display.height <= 0) continue;
    const usages = collectChartImageFillUsages(chart.chart);
    const frameWidthPt = display.width * (EMU_PER_PX / EMU_PER_PT);
    const frameHeightPt = display.height * (EMU_PER_PX / EMU_PER_PT);
    const targetWidthPx = opts?.effectiveDpr !== undefined
      ? display.width * opts.effectiveDpr
      : undefined;
    const targetHeightPx = opts?.effectiveDpr !== undefined
      ? display.height * opts.effectiveDpr
      : undefined;
    const chartFrame = {
      widthPt: frameWidthPt,
      heightPt: frameHeightPt,
      targetWidthPx,
      targetHeightPx,
    };
    const sizedUsages: Array<{
      usage: ChartImageFillUsage;
      size: ChartImageFillUsageSize;
    }> = [];
    let sizesAreValid = true;
    for (const usage of usages) {
      const size = chartImageFillUsageSize(usage, chartFrame);
      if (!size) {
        sizesAreValid = false;
        break;
      }
      sizedUsages.push({ usage, size });
    }
    if (!sizesAreValid) continue;
    chartDescriptors.push({ chart, frame: chartFrame, usages: sizedUsages,
      displayWidth: display.width, displayHeight: display.height });
  }
  const allowedChartUsages = collectChartImageFillUsagesForCharts(
    chartDescriptors.map(({ chart }) => chart.chart),
    (usage, chartIndex) => chartImageFillUsageSize(
      usage,
      chartDescriptors[chartIndex]!.frame,
    ) != null,
  );
  type ChartEntry = {
    fill: ReturnType<typeof collectChartImageFillUsages>[number]['fill'];
    widthPt: number;
    heightPt: number;
    targetWidthPx?: number;
    targetHeightPx?: number;
    preserveNaturalSize: boolean;
    hasSourceCrop: boolean;
    renderedSize?: import('@silurus/ooxml-core').ChartFillRenderedSize;
  };
  const chartEntries = new Map<string, ChartEntry>();
  for (const usage of allowedChartUsages) {
    const { fill } = usage;
    // Size-dependent chains are prepared per rendered size below.
    if (chartImageFillNeedsRenderedSize(fill)) continue;
    const key = chartFillRenderedSizeKey(fill);
    chartEntries.set(key, {
      fill,
      widthPt: 0,
      heightPt: 0,
      preserveNaturalSize: usage.preserveNaturalSize,
      hasSourceCrop: usage.hasSourceCrop,
    });
  }
  const admittedChartFills = new Set(allowedChartUsages.map(({ fill }) => chartImageFillKey(fill)));
  // A stretched fill whose chain is measured in physical units is evaluated
  // per rendered size: a preparation pass of the same chart paint (natural
  // 96-DPI space, see renderAnchoredCharts) records each distinct size.
  // Returns the keys this round added.
  const prepareRenderedSizes = (resolved?: import('@silurus/ooxml-core').ChartImageLookup): string[] => {
    const added: string[] = [];
    const scale = opts?.cellScale ?? 1;
    for (const descriptor of chartDescriptors) {
      for (const { fill, occurrence } of collectChartFillRenderedSizes(
        // The same substituted model the paint pass draws (renderCharts).
        withChartFontSubstitutions(descriptor.chart.chart, chartFontSubstitutions(opts?.fontSources)),
        { x: 0, y: 0, w: descriptor.displayWidth / scale, h: descriptor.displayHeight / scale },
        PT_TO_PX, 0, opts?.threeD, opts?.regionMap, opts?.chartEx, resolved, opts?.regionalFormat,
      )) {
        if (!admittedChartFills.has(chartImageFillKey(fill))) continue;
        const key = chartFillRenderedSizeKey(fill, undefined, occurrence);
        if (chartEntries.has(key)) continue;
        chartEntries.set(key, {
          fill, widthPt: occurrence.widthPt, heightPt: occurrence.heightPt,
          preserveNaturalSize: true, hasSourceCrop: fill.srcRect != null, renderedSize: occurrence,
        });
        added.push(key);
      }
    }
    // The per-render ceiling covers every prepared chart source.
    assertChartFillRenderedSizeCount(chartEntries.size);
    return added;
  };
  prepareRenderedSizes();
  for (const descriptor of chartDescriptors) {
    for (const { usage, size } of descriptor.usages) {
      const { fill } = usage;
      if (chartImageFillNeedsRenderedSize(fill)) continue;
      const key = chartFillRenderedSizeKey(fill);
      const prior = chartEntries.get(key);
      if (!prior) continue;
      const preserveNaturalSize = prior.preserveNaturalSize || usage.preserveNaturalSize;
      // A chart picture can paint a marker, plot area, wall, or floor. The
      // chart anchor is the smallest format-derived upper bound common to all
      // consumers. Core usage factors retain every same-chart crop and
      // stretch fillRect before identical sources are deduplicated.
      chartEntries.set(key, {
        ...prior,
        widthPt: Math.max(prior.widthPt, size.widthPt),
        heightPt: Math.max(prior.heightPt, size.heightPt),
        targetWidthPx: preserveNaturalSize
          ? undefined
          : Math.max(prior.targetWidthPx ?? 0, size.targetWidthPx ?? 0) || undefined,
        targetHeightPx: preserveNaturalSize
          ? undefined
          : Math.max(prior.targetHeightPx ?? 0, size.targetHeightPx ?? 0) || undefined,
        preserveNaturalSize,
        hasSourceCrop: prior.hasSourceCrop || usage.hasSourceCrop,
      });
    }
  }
  const setChartImageRef = (key: string, entry: ChartEntry) => {
    const { fill, widthPt, heightPt, targetWidthPx, targetHeightPx, hasSourceCrop, renderedSize } = entry;
    setImageRef(refs, key, {
      imagePath: fill.imagePath,
      mimeType: fill.mimeType,
      svgImagePath: fill.svgImagePath,
      // A per-size chain is evaluated on its rendered frame; any other chain
      // samples the source grid at the fill DPI, both at native size.
      widthPt: renderedSize ? renderedSize.widthPt : fill.blipEffects?.length ? 0 : widthPt,
      heightPt: renderedSize ? renderedSize.heightPt : fill.blipEffects?.length ? 0 : heightPt,
      // A zero-inset sentinel forces the raster SVG twin without applying crop
      // twice: widthPt/heightPt already contain the post-crop metafile maxima.
      srcRect: hasSourceCrop ? { l: 0, t: 0, r: 0, b: 0 } : null,
      duotone: chartImageFillPixelTransform(fill, undefined, renderedSize),
      failClosedOnDuotoneFailure: true,
      ...(targetWidthPx && targetHeightPx && !fill.blipEffects?.length
        ? { targetWidthPx, targetHeightPx }
        : {}),
    });
  };
  for (const [key, entry] of chartEntries) setChartImageRef(key, entry);
  if (refs.size === 0) return;
  const policy = normalizeImageResourceOptions(opts?.imageResources);
  const demands = (await Promise.all([...refs].map(async ([key, ref]) => {
    if (!ref.targetWidthPx || !ref.targetHeightPx
      || ref.mimeType === 'image/svg+xml' || ref.duotone) return null;
    const usesVector = !ref.duotone && preferVectorBlip({
      svgImagePath: ref.svgImagePath,
      srcRect: ref.srcRect,
    });
    if (usesVector) return null;
    if (isBrowserResizableRasterMimeType(ref.mimeType)
      && (policy.resolution === 'display' || policy.strategy === 'adaptive')) {
      return {
        key,
        targetWidthPx: ref.targetWidthPx,
        targetHeightPx: ref.targetHeightPx,
        retainedSurfaceCount: 1,
      };
    }
    const inspection = await inspectCachedRasterSource(
      ref.imagePath,
      ref.mimeType,
      fetch,
    ).catch((error: unknown) => {
      if (error instanceof OoxmlResourceLimitError || isOoxmlDecodedImageLimitError(error)) throw error;
      return null;
    });
    if (!inspection?.dimensions
      || !isDecodeTargetResizableRasterFormat(inspection.format, opts?.tiff !== undefined)) return null;
    return {
      key,
      targetWidthPx: ref.targetWidthPx,
      targetHeightPx: ref.targetHeightPx,
      sourceWidthPx: inspection.dimensions.width,
      sourceHeightPx: inspection.dimensions.height,
      retainedSurfaceCount: 1,
    };
  }))).filter((demand): demand is NonNullable<typeof demand> => demand !== null);
  const plan = planDecodedImageTargets(demands, policy);
  for (const [key, ref] of refs) {
    const usesVector = ref.mimeType === 'image/svg+xml' || (!ref.duotone
      && preferVectorBlip({
        svgImagePath: ref.svgImagePath,
        srcRect: ref.srcRect,
      }));
    // SVG rasterization remains display-targeted. Raster/metafile effects,
    // natural-size fills, and formats not admitted by the shared planner keep
    // their authored source grid; forwarding the raw geometry target would
    // silently turn a semantic exclusion into an unplanned downsample.
    if (usesVector) continue;
    const target = plan.targets.get(key);
    ref.targetWidthPx = target?.width;
    ref.targetHeightPx = target?.height;
    ref.plannedPixelLimit = target?.maxRetainedPixels;
  }
  const decodeRef = async ([key, ref]: [string, ImageRef]) => {
      try {
        // The §20.1.8.23 duotone recolour is applied inside the shared decode
        // (getCachedDuotoneBitmapByPath) and cached under a colour-suffixed key,
        // so the per-frame draw stays synchronous. SVG-only sources are
        // rasterized before entering that same pixel transform.
        const src = await decodeImageSource(
          ref.imagePath,
          ref.mimeType,
          ref.svgImagePath,
          fetch,
          ref.widthPt,
          ref.heightPt,
          ref.srcRect,
          ref.duotone,
          opts?.offscreenFactory,
          ref.failClosedOnDuotoneFailure ?? false,
          opts?.tiff,
          ref.targetWidthPx && ref.targetHeightPx
            ? { targetWidthPx: ref.targetWidthPx, targetHeightPx: ref.targetHeightPx }
            : undefined,
          opts?.svgDecoder,
          ref.plannedPixelLimit,
        );
        // Record the resolved drawable (INCLUDING a null for an unsupported
        // metafile, so the renderer skips a falsy source without a re-fetch).
        imageCache.set(key, src);
      } catch (error) {
        if (isOptionalImageCodecUnavailableError(error, 'tiff') || isTiffDecodeError(error)) {
          imageCache.set(key, null);
          markOptionalImageUnavailable(imageCache, key, 'tiff');
          return;
        }
        // Lazy extraction has the same terminal policy as image decode budgets.
        // An authored CT_Blip chain that cannot be evaluated is a typed,
        // terminal diagnostic too: never a silently missing picture.
        // So is an archive that can no longer be read: its pictures may be good.
        if (isTerminalImageAcquisitionError(error)) throw error;
        // Transient failure: DELETE any prior lookup entry rather than leaving
        // it. A prior entry is re-resolved precisely because its shared-cache
        // backing may be gone (LRU-evicted and GPU-closed); when the re-resolve
        // fails we cannot vouch for that bitmap's liveness, and the renderer
        // skips only a missing/falsy source — it would draw a closed one.
        imageCache.delete(key);
      }
  };
  await Promise.all([...refs.entries()].map(decodeRef));
  // Occurrences derived from a decoded source's own frame (3-D plain-stack
  // repetitions) are recorded once that source is known; each round repeats
  // the paint with every source decoded so far. Rendered-size sources keep
  // their native grid, so no display target is planned for them.
  for (;;) {
    const added = prepareRenderedSizes(chartImageFillStoreLookup(imageCache, undefined, false));
    if (added.length === 0) break;
    for (const key of added) setChartImageRef(key, chartEntries.get(key)!);
    await Promise.all(added.map(key => decodeRef([key, refs.get(key)!])));
  }
}

export interface RenderDeps {
  regionalFormat?: string;
  cjkFallback?: CjkLang;
  ws: Worksheet;
  styles: ParsedWorkbook['styles'];
  math?: MathRenderer;
  threeD?: ChartThreeDRenderer;
  regionMap?: ChartRegionMapRenderer;
  chartEx?: ChartExRenderer;
  tiff?: TiffRenderer;
}

const autoHeightProjectionCache = new WeakMap<Worksheet, {
  projection: Worksheet;
  sourceGeometry: GridGeometry;
}>();

export function worksheetWithAutoRowHeights(
  ctx: CanvasRenderingContext2D,
  source: Worksheet,
  styles: ParsedWorkbook['styles'],
  cjkFallback?: CjkLang,
  regionalFormat?: string,
): Worksheet {
  if (hasPreparedAutoRowHeights(source)) return source;
  const sourceGeometry = getGridGeometryForWorksheet(source);
  const cached = autoHeightProjectionCache.get(source);
  // Only reuse the projection if the source is still bound to the same policy
  // it was built under. After an internal rebind, rebuild via
  // inheritSheetRenderCache so the new limits are validated.
  // Size edits (including CSS-only intent changes) and Normal-font rebinds
  // invalidate source geometry. A cached row-height clone must follow that
  // revision too, or it would wrap/paint with the previous column widths.
  if (cached && cached.sourceGeometry === sourceGeometry
    && getWorksheetPolicy(cached.projection) === getWorksheetPolicy(source)) return cached.projection;
  const projection: Worksheet = {
    ...source,
    rowHeights: { ...source.rowHeights },
  };
  // This is a fresh row-height projection: preserve view-only column pixel
  // intent before geometry/wrapping. Render-cache inheritance also runs after
  // worker size overrides, so it must never overwrite their CSS channel.
  inheritWorksheetSizeContext(source, projection);
  inheritSheetRenderCache(source, projection, styles);
  // The viewer/main realm supplies the authoritative Normal-font MDW used by
  // hit-testing and spacer geometry. Preserve it across the render-local clone
  // so worker/direct auto-fit wraps at the exact same column pixels.
  const mdw = sourceGeometry.maximumDigitWidth;
  GridGeometry.forWorksheet(projection, mdw);
  applyAutoRowHeights(ctx, projection, styles, cjkFallback, regionalFormat);
  // applyAutoRowHeights invalidates geometry after deriving row sizes; seed the
  // rebuilt row axis with the same authoritative MDW rather than remeasuring in
  // another Canvas realm.
  GridGeometry.forWorksheet(projection, mdw);
  autoHeightProjectionCache.set(source, { projection, sourceGeometry });
  return projection;
}

/** The full per-frame orchestration: preload uncached images, pre-rasterize
 *  equations, size the target, draw. Shared verbatim by the main-thread
 *  XlsxWorkbook and the render worker.
 *
 *  The whole pass (prefetch → synchronous draw) runs under the core document
 *  admission queue and render-pass lease ({@link withBitmapCacheLease}). This
 *  keeps concurrent image-bearing paints for one workbook from each consuming
 *  the full budget. The shared cache remains LRU-bounded; evictions remove cache
 *  entries immediately but defer GPU close until the active paint releases its
 *  lease, so drawImage never receives a closed bitmap. */
export async function renderWorksheetViewport(
  deps: RenderDeps,
  target: HTMLCanvasElement | OffscreenCanvas,
  viewport: ViewportRange,
  opts: RenderViewportOptions = {},
  svgDecoder?: SvgBlobDecoder,
): Promise<void> {
  // A sheet with a chart waits for the lazily loaded chart renderer before
  // anything below plans or paints the chart (core classic-chart-runtime);
  // the commit guard drops a frame a newer one superseded meanwhile.
  if ((deps.ws.charts?.length ?? 0) > 0) {
    const chartRenderer = ensureClassicChartRenderer();
    if (chartRenderer) await chartRenderer;
  }
  const paint = () => renderWorksheetViewportLeased(deps, target, viewport, opts, svgDecoder);
  const hasDecodedImages = !deps.ws.isDialogSheet && (
    (deps.ws.images?.length ?? 0) > 0
    || (deps.ws.shapeGroups?.some(group => (
      group.shapes.some(shape => shape.geom.type === 'image' || shape.fill?.fillType === 'image')
    )) ?? false)
    || collectChartImageFillUsagesForCharts(
      (deps.ws.charts ?? []).map(chart => chart.chart),
    ).length > 0
  );
  return opts.fetchImage && hasDecodedImages
    ? withBitmapCacheLease(opts.fetchImage, opts.imageResources, paint)
    : paint();
}

/** The broken-sheet overlay, loaded with the first sheet that needs it
 *  (#2248). A self-contained worker bundle inlines it. */
const sheetErrorOverlay = /* @__PURE__ */ onDemandModule(async () =>
  (await import('./sheet-error-overlay.js')).sheetErrorOverlay(ERROR_PLACEHOLDER_TEXT_HOST));

/** {@link renderWorksheetViewport}'s body, verbatim; runs under the caller's
 *  render-pass lease. */
async function renderWorksheetViewportLeased(
  deps: RenderDeps,
  target: HTMLCanvasElement | OffscreenCanvas,
  viewport: ViewportRange,
  opts: RenderViewportOptions = {},
  svgDecoder?: SvgBlobDecoder,
): Promise<void> {
  if ((opts as GuardedRenderViewportOptions)[XLSX_RENDER_COMMIT_GUARD]?.() === false) return;
  if (deps.ws.parseError && opts.errorPlaceholderText?.state === 'resolve-on-main') {
    // Only the main thread may run a caller function; paint nothing here.
    throw new XlsxErrorPlaceholderRequired(-1);
  }
  const styles = deps.styles;
  const measurementCtx = target.getContext('2d') as CanvasRenderingContext2D | null;
  if (!measurementCtx) throw new Error('XLSX render target does not provide a 2-D canvas context');
  bindXlsxCanvasFonts(measurementCtx, deps.ws, opts.installedFontFamilies, opts.fontSources, opts.symbolFaces);
  pinXlsxGridGeometry(deps.ws, opts.authoritativeMdw);
  const ws = deps.ws.isDialogSheet
    ? deps.ws
    : worksheetWithAutoRowHeights(measurementCtx, deps.ws, styles, deps.cjkFallback, deps.regionalFormat);
  const rawW = isHTMLCanvas(target) ? (target.clientWidth || 800) : target.width;
  const rawH = isHTMLCanvas(target) ? (target.clientHeight || 600) : target.height;
  const width = opts.width ?? rawW;
  const height = opts.height ?? rawH;
  const dpr = opts.dpr ?? defaultDpr();
  const clamped = clampCanvasSize(width * dpr, height * dpr);
  const effectiveDpr = clamped.clamped ? dpr * clamped.scale : dpr;
  // Frame-local synchronous lookup only. Core owns decoded reuse/eviction;
  // retaining this map across frames would accumulate stale closed references.
  const imageCache = new Map<string, CanvasImageSource | null>();

  // ── Step 1: Preload any uncached image sources BEFORE touching the canvas.
  //
  // Images can appear either as top-level twoCellAnchor `<xdr:pic>` (captured
  // in `ws.images`) or as a leaf inside an `<xdr:grpSp>` (captured as a
  // ShapeGeom with `type: 'image'`); `prefetchImages` collects both, keyed by
  // zip `imagePath`, fetching bytes lazily via `opts.fetchImage`.
  //
  // Doing this *before* the canvas resize is critical for scroll smoothness:
  // setting `canvas.width` wipes the canvas, and an `await` after that wipe
  // yields to the browser's paint cycle, causing a visible white flash on
  // every scroll frame. By awaiting first (and only when there's something
  // uncached), the whole resize+draw runs synchronously in a single tick and
  // the old frame stays visible until the new one is ready.
  if (!ws.isDialogSheet) {
    await prefetchImages(ws, imageCache, opts.fetchImage, {
      viewport,
      width,
      height,
      cellScale: opts.cellScale,
      freezeRows: opts.freezeRows,
      freezeCols: opts.freezeCols,
      tiff: deps.tiff,
      effectiveDpr,
      svgDecoder,
      imageResources: opts.imageResources,
      threeD: deps.threeD,
      regionMap: deps.regionMap,
      chartEx: deps.chartEx,
      regionalFormat: deps.regionalFormat,
      fontSources: opts.fontSources,
    });
  }

  // ── Step 1b: Pre-rasterize equations in shapes BEFORE the canvas resize,
  // for the same no-white-flash reason as the image preload. Gated on
  // `worksheetHasUncachedMath` so steady-state scroll/zoom frames take NO
  // await and stay fully synchronous — only the first frame that reveals new
  // equations pays the (idempotently cached) MathJax cost. Opt-in: skipped
  // entirely unless the caller supplies a `math` engine.
  if (!ws.isDialogSheet && deps.math && worksheetHasUncachedMath(ws)) {
    await prepareWorksheetMath(ws, deps.math);
  }

  // The broken-sheet overlay's code is one more asynchronous input, loaded
  // with the first sheet that needs it (#2248); later frames find it loaded.
  const drawSheetParseErrorOverlay = ws.parseError
    ? sheetErrorOverlay.loaded ?? await sheetErrorOverlay.load()
    : undefined;

  // Resource preparation above may yield. A viewer can be destroyed or a newer
  // frame can supersede this one while it waits; never mutate the caller-owned
  // canvas after that lifecycle generation is stale.
  if ((opts as GuardedRenderViewportOptions)[XLSX_RENDER_COMMIT_GUARD]?.() === false) return;

  // ── Step 2: Resize + draw, all synchronous from here.
  // Resize only when the backing store dimensions actually change. Assigning
  // canvas.width/height re-allocates (and clears) the GPU backing store, so on a
  // steady-state scroll/zoom stream — where width/height/dpr are unchanged frame
  // to frame — re-assigning the same value wastes an allocation every frame
  // (improvement plan C4). The inner renderViewport starts with an explicit
  // clearRect + white fill, so nothing depends on the width-assignment's implicit
  // clear; skipping the same-size resize is safe.
  // Clamp the backing store to browser canvas limits (RB5). A very large viewport
  // (or high dpr × large viewport, e.g. an extreme zoom) can exceed the per-axis
  // or total-area cap, at which point the browser silently allocates a smaller-
  // or-empty buffer and the sheet renders blank. `clampCanvasSize` scales BOTH
  // axes by one factor (≤ 1) so the aspect ratio is kept; we fold that factor
  // into the effective dpr, keep the CSS box at the requested size, and the
  // browser stretches the (slightly lower-res) backing store to fill it.
  const bw = clamped.width;
  const bh = clamped.height;
  if (target.width !== bw) target.width = bw;
  if (target.height !== bh) target.height = bh;
  // Set CSS display size so the browser renders at 1:1 device pixels (no browser-level scaling).
  // Without this, canvas.width=2400 on a DPR=2 display causes the canvas to be laid out at
  // 2400 CSS px, making all content appear blurry when viewed in a 1200 CSS px container.
  if (isHTMLCanvas(target)) {
    const cssW = `${width}px`;
    const cssH = `${height}px`;
    if (target.style.width !== cssW) target.style.width = cssW;
    if (target.style.height !== cssH) target.style.height = cssH;
  }

  const ctx = (target as HTMLCanvasElement).getContext('2d') as CanvasRenderingContext2D;
  // Set the DPR transform absolutely rather than ctx.scale(dpr, dpr): when the
  // resize above is skipped the backing store is NOT re-created, so its transform
  // is not reset to identity, and a relative scale() would compound the dpr every
  // frame (progressive zoom). setTransform is idempotent whether or not the store
  // was reallocated. Use the effective dpr (folded with any clamp factor) so
  // drawing fills the clamped backing store; renderViewport gets the same value
  // so its own dpr-dependent math stays aligned.
  ctx.setTransform(effectiveDpr, 0, 0, effectiveDpr, 0, 0);

  // RB7 partial degradation: a sheet whose part failed to parse (see the Rust
  // `Worksheet::placeholder`) carries `parseError` and no rows. Paint a visible
  // error overlay in place of the grid so the workbook's OTHER sheets stay usable
  // and this tab clearly reads as "broken". Healthy sheets never take this path.
  if (ws.parseError) {
    drawSheetParseErrorOverlay!(
      ctx,
      width,
      height,
      ws.name,
      ws.parseError,
      opts.errorPlaceholderText,
    );
    return;
  }
  if (ws.isDialogSheet) {
    drawDialogSheetNotice(ctx, width, height);
    return;
  }

  renderViewport(ctx, ws, styles, viewport, {
    ...opts,
    dpr: effectiveDpr,
    loadedImages: imageCache,
    threeD: deps.threeD,
    regionMap: deps.regionMap,
    chartEx: deps.chartEx,
    regionalFormat: deps.regionalFormat,
  }, deps.cjkFallback);
}

/**
 * Paint a neutral, non-error surface for a valid legacy Dialogsheet part.
 * Dialog sheets describe custom forms rather than a worksheet cell grid, so
 * no parser diagnostic or package-internal path belongs in the viewer UI.
 */
function drawDialogSheetNotice(
  ctx: CanvasRenderingContext2D,
  widthPx: number,
  heightPx: number,
): void {
  ctx.save();
  ctx.fillStyle = '#f7f7f8';
  ctx.fillRect(0, 0, widthPx, heightPx);
  const base = Math.min(widthPx, heightPx);
  ctx.fillStyle = '#555555';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.font = `${Math.max(13, base * 0.035)}px sans-serif`;
  ctx.fillText('Legacy dialog sheets are not displayed', widthPx / 2, heightPx / 2);
  ctx.restore();
}
