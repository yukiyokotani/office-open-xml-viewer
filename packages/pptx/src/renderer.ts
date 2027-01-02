import { pptxSlideCjkFallback } from './font-requests.js';
import { chartFontSubstitutions, withChartFontSubstitutions } from '@silurus/ooxml-core/internal/chart-font-sources';
import type { CjkLang } from '@silurus/ooxml-core';
import {
  clampPartFailureMessage,
  ERROR_PLACEHOLDER_TEXT_HOST,
  onDemandModule,
  prepareErrorPlaceholder,
  resolveErrorPlaceholderFor,
  wireErrorPlaceholder,
  type ErrorPlaceholderOption,
  type WireErrorPlaceholder,
} from '@silurus/ooxml-core/internal/part-failures';
import type { PptxPartFailure } from './part-failures.js';
import type {
  Slide,
  SlideElement,
  PictureElement,
  MediaElement,
  TableRowHeightRule,
  ChartElement,
  Fill,
  TextBody,
  Paragraph,
  RenderOptions,
  DimOptions,
  ImageFill,
} from './types';
import { asBullet } from './types';
import {
  usesPathShade,
  trackPaintPath,
  renderChart,
  withPatternCoordinateSpace,
  EMU_PER_INCH,
  EMU_PER_PT as PT_TO_EMU,
  hasPreset,
  buildPresetGeometryFillPath,
  getPresetGeometryBounds,
  getCustomGeometryBounds,
  isScene3dNonIdentity,
  isHTMLCanvas,
  defaultDpr,
  clampCanvasSize,
  getCachedSvgImageByPath,
  boundedSvgRasterSize,
  decodeSvgBlobOnMainThread,
  svgScalesWithTarget,
  getCachedBitmapByPath,
  getCachedDuotoneBitmapByPath,
  imageEffectError,
  stretchedSourceFrame,
  chartImageFillKey,
  chartImageFillPixelTransform,
  chartImageFillHostKey,
  chartImageFillNeedsRenderedSize,
  chartFillRenderedSizeKey,
  chartImageFillStoreLookup,
  collectChartFillRenderedSizes,
  assertChartFillRenderedSizeCount,
  chartImageFillUsageSize,
  collectChartImageFillUsages,
  collectChartImageFillUsagesForCharts,
  ensureClassicChartRenderer,
  withBitmapCacheLease,
  normalizeImageResourceOptions,
  planDecodedImageTargets,
  inspectCachedRasterSource,
  isBrowserResizableRasterMimeType,
  isDecodeTargetResizableRasterFormat,
  preferVectorBlip,
  drawImageCropped,
  hasImageEffectOutset,
  metafileRasterSize,
  isOoxmlDecodedImageLimitError,
  OoxmlResourceLimitError,
  OoxmlError,
  isTerminalImageAcquisitionError,
  createSymbolFaceOracle,
  isOptionalImageCodecUnavailableError,
  paintOptionalImagePlaceholder,
} from '@silurus/ooxml-core';
import type {
  DecodedBitmapCacheOwner,
  DecodedImageTargetDemand,
} from '@silurus/ooxml-core';
import type {
  MathRenderer,
  ChartThreeDRenderer,
  ChartRegionMapRenderer,
  ChartExRenderer,
  TiffRenderer,
  SvgBlobDecoder,
  SvgImageSource,
  ImageResourceOptions,
  DecodedImageTargetPlan,
} from '@silurus/ooxml-core';
import { drawPlayBadge } from './media-chrome';
import { smartArtFallbackTextColor } from './smartart-fallback-contrast';
import {
  type TableCellTextColumns, type RenderContext, type TextRunCallback, emuToPx, hexToRgba,
  type PptxLoadedFontSources, type PreparedShapeFill, applyFrameTransform,
} from './render/context.js';
import {
  rasterTargetOptions, type PlannedRasterOptions,
  isUnsupportedBlipEffectError, type BlipHostOrientation, pixelTransform, tiledEffectExtent,
  imagePlanKey, plannedRasterOptions, paintTiledBackground, tileNaturalSize, shapeFillKey,
  shapeImageFillModeIsPaintable,
} from './render/image-fill.js';
import { resolveShapeFill, buildCustomPath, applyStroke } from './render/stroke.js';
import { buildPresetOwnOutline, hasPresetOwnOutline, outsetOutline } from '@silurus/ooxml-core/internal/outset-outline';
import {
  transformedEffectBounds, type EffectPaint, authoredAlignmentAnchor, projectedEffectGeometry,
  cacheDevicePaint, paintWithRasterEffects,
} from './render/effects.js';
import {
  type Sp3dLike, type LightRigLike, buildBevelInputs, buildExtrusion, projectScene3dPaint,
  paintBeveledFlat,
} from './render/scene3d.js';
import { createLineFaces } from './render/font-stack.js';
import { elementTextBodies, preparedMath, prepareSlideMath } from './render/math.js';
import { pictureBulletSizePt } from './render/text-body.js';
import { renderShape } from './render/shape.js';
import { renderTable, type TablePaintedExtent } from './render/table.js';

export {
  type TableCellTextColumns, type RenderContext, type PptxTextRunInfo, type TextRunCallback,
  type LoadedFontSubstitutions, type PptxLoadedFontSources, applyFrameTransform,
} from './render/context.js';
export {
  tileAnchorOffset, tileSourceExtent, paintPreparedShapeImageFill,
} from './render/image-fill.js';
export { resolveShapeFill, applyStroke } from './render/stroke.js';
export {
  transformedEffectBounds, projectedEffectGeometry, cacheDevicePaint,
} from './render/effects.js';
export { splitScene3dShapeTransform, buildBevelInputs } from './render/scene3d.js';
export { cssFontStack, buildFont } from './render/font-stack.js';
export { prepareSlideMath } from './render/math.js';
export {
  naturalWidthExceedsBbox, paragraphInputRuns, layoutParagraph,
} from './render/text-layout.js';
export { paintHighlight } from './render/text-paint.js';
export { type TableLayoutMemo, probeCallLayoutsForTest } from './render/table-layout-memo.js';
export {
  paragraphHasRenderableContent, resolveBulletLabel, renderTextBody,
} from './render/text-body.js';
export { reflectedShapeTextRotation, shapeTextRotation } from './render/shape.js';
export {
  orderTableMerges, renderTable, type TablePaintedExtent, renderTableWithLayoutMemo,
} from './render/table.js';

function pictureResourcePath(picture: PictureElement): string {
  return !pixelTransform(picture) && preferVectorBlip(picture)
    ? picture.svgImagePath as string
    : picture.imagePath;
}

function bulletTargetPx(
  body: TextBody,
  paragraph: Paragraph,
  scale: number,
  dpr: number,
): number | undefined {
  const bullet = asBullet(paragraph.bullet);
  if (bullet.type !== 'blip') return undefined;
  let firstRunSizePt: number | undefined;
  for (const run of paragraph.runs) {
    if (run.type === 'text' && run.fontSize != null) {
      firstRunSizePt = run.fontSize;
      break;
    }
  }
  const basePt = firstRunSizePt
    ?? paragraph.defFontSize
    ?? body.defaultFontSize
    ?? 18;
  const sizePt = bullet.sizePts != null
    ? bullet.sizePts
    : basePt * ((bullet.sizePct ?? 100) / 100);
  return Math.max(1, sizePt * PT_TO_EMU * scale * dpr);
}

/** Build the complete visible-slide browser-raster demand before decoding.
 * Every display target comes from authored geometry, crop, and effective DPR.
 * Source inspection preserves native output while it fits, then lets the
 * shared planner make the aggregate native/display/quality decision. */
async function planSlideImages(
  slide: Slide,
  canvasW: number,
  canvasH: number,
  scale: number,
  dpr: number,
  imageResources?: ImageResourceOptions,
  fetchImage?: (path: string, mime: string) => Promise<Blob>,
  fetchMedia?: (path: string) => Promise<Blob>,
  bitmapOwner?: DecodedBitmapCacheOwner,
  tiff?: TiffRenderer,
): Promise<DecodedImageTargetPlan> {
  const policy = normalizeImageResourceOptions(imageResources);
  const demands: DecodedImageTargetDemand[] = [];
  const pending: Array<Promise<DecodedImageTargetDemand | null>> = [];
  const push = (
    key: string,
    target: ReturnType<typeof rasterTargetOptions>,
    imagePath: string,
    mimeType: string,
    loader: ((path: string, mime: string) => Promise<Blob>) | undefined,
    retainedSurfaceCount = 1,
    owner: DecodedBitmapCacheOwner | undefined = loader,
  ) => {
    if (!target || !loader) return;
    // Common browser rasters have a bounded, axis-wise display target already.
    // Admit that target immediately so each source inspection can pipeline into
    // its decode instead of placing an all-slide inspection barrier before the
    // first bitmap. The decode boundary still sniffs the bytes and enforces all
    // non-configurable source, dimension, and per-surface ceilings.
    if (isBrowserResizableRasterMimeType(mimeType)
      && (policy.resolution === 'display' || policy.strategy === 'adaptive')) {
      demands.push({ key, ...target, retainedSurfaceCount });
      return;
    }
    pending.push(inspectCachedRasterSource(imagePath, mimeType, loader, owner)
      .then((inspection) => inspection.dimensions
        && isDecodeTargetResizableRasterFormat(inspection.format, tiff !== undefined)
        ? {
            key,
            ...target,
            sourceWidthPx: inspection.dimensions.width,
            sourceHeightPx: inspection.dimensions.height,
            retainedSurfaceCount,
          }
        : null)
      .catch((error: unknown) => {
        if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error)) throw error;
        return null;
      }));
  };

  const background = slide.background;
  if (background?.fillType === 'image' && background.imagePath
    && !background.tile && !pixelTransform(background)) {
    const fr = background.fillRect ?? {};
    const width = canvasW * (1 - (fr.l ?? 0) - (fr.r ?? 0));
    const height = canvasH * (1 - (fr.t ?? 0) - (fr.b ?? 0));
    const key = imagePlanKey(background.imagePath, pixelTransform(background));
    const target = rasterTargetOptions(width, height, dpr, background.srcRect);
    if (background.mimeType === 'image/svg+xml') {
      // The size an SVG states says nothing about its size on screen. Its
      // bitmap counts in the plan at the target size; an SVG that does not
      // scale stays out and decodes at its own size.
      if (target && fetchImage) {
        const size = boundedSvgRasterSize(target.targetWidthPx, target.targetHeightPx);
        pending.push(fetchImage(background.imagePath, background.mimeType)
          .then(svgScalesWithTarget)
          .then((scales) => scales
            ? {
                key,
                targetWidthPx: size.width,
                targetHeightPx: size.height,
                sourceWidthPx: size.width,
                sourceHeightPx: size.height,
              }
            : null)
          // The decode reports a part that cannot be read.
          .catch(() => null));
      }
    } else {
      push(key, target, background.imagePath, background.mimeType, fetchImage, 1);
    }
  }

  for (const element of slide.elements) {
    for (const { fill, width, height } of elementImageFillUsages(element)) {
      if (!fill.tile && !pixelTransform(fill)) {
        const fr = fill.fillRect ?? {};
        const targetWidth = emuToPx(width, scale) * (1 - (fr.l ?? 0) - (fr.r ?? 0));
        const targetHeight = emuToPx(height, scale) * (1 - (fr.t ?? 0) - (fr.b ?? 0));
        const vector = fill.mimeType === 'image/svg+xml' || preferVectorBlip(fill);
        if (!vector) push(
          imagePlanKey(fill.imagePath, pixelTransform(fill)),
          rasterTargetOptions(targetWidth, targetHeight, dpr, fill.srcRect),
          fill.imagePath,
          fill.mimeType,
          fetchImage,
          1,
        );
      }
    }
    if (element.type === 'picture') {
      const vector = preferVectorBlip(element) || element.mimeType === 'image/svg+xml';
      if (!vector && !pixelTransform(element)) {
        push(
          imagePlanKey(element.imagePath, pixelTransform(element)),
          rasterTargetOptions(
            emuToPx(element.width, scale),
            emuToPx(element.height, scale),
            dpr,
            element.srcRect,
          ),
          element.imagePath,
          element.mimeType,
          fetchImage,
          1,
        );
      }
    } else if (element.type === 'media' && element.posterPath) {
      const loader = fetchMedia ? posterFetchImage(fetchMedia) : undefined;
      push(
        imagePlanKey(element.posterPath),
        rasterTargetOptions(
          emuToPx(element.width, scale),
          emuToPx(element.height, scale),
          dpr,
        ),
        element.posterPath,
        element.posterMimeType || 'application/octet-stream',
        loader,
        1,
        bitmapOwner ?? loader,
      );
    } else if (element.type === 'chart') {
      if (!Number.isFinite(element.width) || !Number.isFinite(element.height) || element.width < 0 || element.height < 0) {
        throw new OoxmlError('unsupported-image-effect', 'Invalid chart image frame');
      }
      if (!(element.width > 0 && element.height > 0)) continue;
      const frame = {
        widthPt: element.width / PT_TO_EMU,
        heightPt: element.height / PT_TO_EMU,
        targetWidthPx: emuToPx(element.width, scale) * dpr,
        targetHeightPx: emuToPx(element.height, scale) * dpr,
      };
      for (const usage of collectChartImageFillUsages(element.chart)) {
        const fill = usage.fill;
        const size = chartImageFillUsageSize(usage, frame);
        const vector = fill.mimeType === 'image/svg+xml' || preferVectorBlip({
          svgImagePath: fill.svgImagePath,
          srcRect: usage.hasSourceCrop ? true : null,
        });
        if (!vector && !pixelTransform(fill) && !usage.preserveNaturalSize
          && size?.targetWidthPx && size.targetHeightPx) {
          push(
            imagePlanKey(fill.imagePath, pixelTransform(fill)),
            {
              targetWidthPx: size.targetWidthPx,
              targetHeightPx: size.targetHeightPx,
            },
            fill.imagePath,
            fill.mimeType,
            fetchImage,
            1,
          );
        }
      }
    } else if (element.type === 'shape') {
      if (!element.textBody) continue;
      for (const paragraph of element.textBody.paragraphs) {
        const bullet = asBullet(paragraph.bullet);
        if (bullet.type !== 'blip') continue;
        const size = bulletTargetPx(element.textBody, paragraph, scale, dpr);
        if (!size || !fetchImage) continue;
        pending.push(inspectCachedRasterSource(
          bullet.imagePath,
          bullet.mimeType,
          fetchImage,
        ).then((inspection) => inspection.dimensions
          && inspection.dimensions.width > 0
          && inspection.dimensions.height > 0
          && isDecodeTargetResizableRasterFormat(inspection.format, tiff !== undefined)
          ? {
              key: imagePlanKey(bullet.imagePath),
              targetWidthPx: size * inspection.dimensions.width / inspection.dimensions.height,
              targetHeightPx: size,
              sourceWidthPx: inspection.dimensions.width,
              sourceHeightPx: inspection.dimensions.height,
            }
          : null).catch((error: unknown) => {
            if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error)) throw error;
            return null;
          }));
      }
    }
  }
  demands.push(...(await Promise.all(pending))
    .filter((demand): demand is DecodedImageTargetDemand => demand !== null));
  return planDecodedImageTargets(demands, policy);
}

/** ECMA-376 §§20.1.4.2.25/27 and 21.1.3.17 use the same
 * EG_FillProperties as shapes. Styles and bands have already cascaded into
 * cell.fill; only merge anchors own a painted fill. Use authored grid extents
 * for decode demand (the unchanged text measurement owns the final paint box).
 * A zero-minimum row uses the authored frame as its decode target, without
 * changing or predicting text-driven growth. If both are zero, preparation
 * uses a budget-checked native decode: text can still grow the painted row. */
function* elementImageFillUsages(element: SlideElement): Generator<{
  fill: ImageFill; width: number; height: number; host: BlipHostOrientation;
}> {
  const usage = (fill: Fill | null | undefined, width: number, height: number) =>
    fill?.fillType === 'image' && shapeImageFillModeIsPaintable(fill)
      ? { fill, width, height, host: element }
      : null;
  if (element.type === 'shape') {
    if (element.fill?.fillType === 'image' && (![element.width, element.height].every(Number.isFinite) || element.width < 0 || element.height < 0)) throw new OoxmlError('unsupported-image-effect', 'Invalid image fill frame');
    const own = usage(element.fill, element.width, element.height);
    if (own && element.height > 0) yield own;
  } else if (element.type === 'table') {
    // Prefix sums keep merged-cell resource planning linear in the grid,
    // independent of the authored span lengths; no per-cell slice allocation.
    const colExtents = [0];
    for (const col of element.cols) colExtents.push(colExtents[colExtents.length - 1] + col);
    const rowExtents = [0];
    for (const row of element.rows) rowExtents.push(rowExtents[rowExtents.length - 1] + row.height);
    const width = colExtents[colExtents.length - 1];
    const height = rowExtents[rowExtents.length - 1] || element.height;
    const background = usage(element.background, width, height);
    if (background) yield background;
    for (let ri = 0; ri < element.rows.length; ri++) {
      const row = element.rows[ri];
      for (let ci = 0; ci < row.cells.length; ci++) {
        const cell = row.cells[ci];
        if (cell.hMerge || cell.vMerge || cell.fill?.fillType !== 'image'
          || !shapeImageFillModeIsPaintable(cell.fill)) continue;
        const cellWidth = (colExtents[Math.min(ci + (cell.gridSpan || 1), element.cols.length)] ?? 0)
          - (colExtents[ci] ?? 0);
        const cellHeight = (rowExtents[Math.min(ri + (cell.rowSpan || 1), element.rows.length)]
          - rowExtents[ri]) || element.height;
        const own = usage(cell.fill, cellWidth, cellHeight);
        if (own) yield own;
      }
    }
  }
}

function* slideImageFillUsages(slide: Slide) {
  for (const element of slide.elements) yield* elementImageFillUsages(element);
}

function elementsHaveClassicCharts(elements: readonly SlideElement[]): boolean {
  return elements.some((element) => element.type === 'chart'
    || ((element.type === 'shape' || element.type === 'table')
      && !!element.mathFallback && elementsHaveClassicCharts(element.mathFallback.elements)));
}

/** Whether painting this slide runs the lazily loaded chart renderer (core
 * classic-chart-runtime): a chart frame, or one in an equation's retained
 * fallback branch that replaces it when the equation cannot render.
 * @internal */
export function slideHasClassicCharts(slide: Slide): boolean {
  return elementsHaveClassicCharts(slide.elements);
}

function slideMayDecodeImages(slide: Slide): boolean {
  if (slide.background?.fillType === 'image') return true;
  return slide.elements.some((element) => {
    if (element.type === 'picture') return true;
    if (element.type === 'media') return !!element.posterPath;
    if (element.type === 'chart') return collectChartImageFillUsages(element.chart).length > 0;
    if (!elementImageFillUsages(element).next().done) return true;
    if ((element.type === 'shape' || element.type === 'table') && element.mathFallback?.elements.length) return true;
    return element.type === 'shape' && (
      element.fill?.fillType === 'image'
      || !!element.textBody?.paragraphs.some(paragraph => asBullet(paragraph.bullet).type === 'blip')
    );
  });
}

export { runTextFontData, type PptxTextFontData } from './run-font-data.js';

// ===== Element renderers =====

/**
 * One slide-paint step whose asynchronous inputs (decoded images, posters) are
 * already resolved, so `paint` issues its canvas calls synchronously.
 *
 * Why the slide is painted in one task: Chrome records Canvas2D calls and
 * rasterizes the pending recording when it flushes the canvas, which happens
 * at the end of any task that drew to a displayed canvas (for example when a
 * frame is produced while the renderer awaits a decode). Rasterization of an
 * antialiased path is not independent of that chunking: in Chrome 153's
 * software canvas, an antialiased concave path covers a few edge pixels
 * differently once the same unflushed recording already holds six such
 * "slow" paths or clips (cc's `kMinNumberOfSlowPathsForMSAA` heuristic). A
 * paint that awaits between draw calls therefore rasterizes differently
 * depending on when decodes settle, so an unchanged renderer and document could
 * produce different pixels on a first paint than on a repaint (issue #1580).
 * Resolving every input first and then painting without yielding keeps the
 * whole slide in one task, which also stops a half-painted slide from being
 * presented while decodes are still pending.
 *
 * `failure` carries an error that must propagate (decoded-image budget, TIFF
 * decode). It is rethrown right after `paint`, at this step's position in the
 * slide's paint order, so the canvas holds exactly what the former
 * interleaved paint left before throwing.
 */
interface PreparedPaint {
  readonly paint: (ctx: CanvasRenderingContext2D) => void;
  readonly failure?: { readonly error: unknown };
}

const NO_PAINT: PreparedPaint = { paint: () => {} };

async function prepareBackground(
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

// The decoded raster/metafile bitmap cache now lives in core
// (`getCachedBitmapByPath` / `peekCachedBitmapByPath` / `dropDecodedBitmapCache`),
// shared verbatim with docx and xlsx. Re-exported under the historical pptx
// names so the presentation teardown and the bullet-draw tests keep their import
// surface; the synchronous picture-bullet draw reads a warmed bitmap through
// `peekCachedBitmap`. See core/src/image/bitmap-image-by-path.ts.
export {
  getCachedBitmapByPath as getCachedBitmap,
  peekCachedBitmapByPath as peekCachedBitmap,
  dropDecodedBitmapCache as dropImageBitmapCache,
  // Second-layer duotone (§20.1.8.23) recolour cache; dropped alongside the base
  // bitmap cache on deck teardown.
  dropDuotoneBitmapCache,
} from '@silurus/ooxml-core';

type FetchMedia = (path: string) => Promise<Blob>;
type PosterFetchImage = (path: string, mimeType: string) => Promise<Blob>;
const posterFetchImageByMedia = new WeakMap<FetchMedia, PosterFetchImage>();

function posterFetchImage(fetchMedia: FetchMedia): PosterFetchImage {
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

function paintUnavailablePicture(
  ctx: CanvasRenderingContext2D,
  el: PictureElement,
  scale: number,
  format: 'tiff' | 'pict' = 'tiff',
): void {
  const x = emuToPx(el.x, scale);
  const y = emuToPx(el.y, scale);
  const w = emuToPx(el.width, scale);
  const h = emuToPx(el.height, scale);
  ctx.save();
  try {
    if (el.alpha != null) ctx.globalAlpha *= el.alpha;
    if (el.rotation !== 0 || el.flipH || el.flipV) {
      ctx.translate(x + w / 2, y + h / 2);
      ctx.rotate((el.rotation * Math.PI) / 180);
      ctx.scale(el.flipH ? -1 : 1, el.flipV ? -1 : 1);
      ctx.translate(-(x + w / 2), -(y + h / 2));
    }
    paintOptionalImagePlaceholder(ctx, format, { x, y, width: w, height: h });
  } finally {
    ctx.restore();
  }
}

/** Resolve a picture's drawable source; the returned step paints it without
 *  yielding (see {@link PreparedPaint}). */
async function preparePicture(
  el: PictureElement,
  scale: number,
  fetchImage?: (path: string, mime: string) => Promise<Blob>,
  tiff?: TiffRenderer,
  dpr = 1,
  svgDecoder?: SvgBlobDecoder,
  imagePlan?: DecodedImageTargetPlan,
): Promise<PreparedPaint> {
  // A PICT picture is an opaque unavailable-image resource, including OOXML
  // parts labeled with this MIME. QuickDraw is unsupported: keep the authored
  // bounds with a visible diagnostic instead of invoking a platform decoder.
  // Each source validates its own container format; this renderer gate
  // validates no PICT bytes and catches no errors from supported image codecs.
  if (el.mimeType === 'image/x-pict') {
    return { paint: (ctx) => paintUnavailablePicture(ctx, el, scale, 'pict') };
  }
  // No byte source → nothing to draw (the lazy pipeline always supplies one in
  // both render modes; this guards the rare misconfiguration).
  if (!fetchImage) return NO_PAINT;
  try {
    // Prefer the vector original (Microsoft svgBlip extension); fall back to the
    // raster on any SVG decode failure. `bitmap` widens to the union of the two
    // drawable sources — both expose numeric .width/.height (used for the
    // srcRect crop below) and both are valid `ctx.drawImage` sources, so every
    // downstream path stays unchanged.
    // `imagePath` is normally a raster (PNG/JPEG), but for a pure-SVG picture
    // with no raster blip it is the SVG part itself — and `createImageBitmap`
    // (getCachedBitmapByPath) cannot rasterize SVG in every browser, so such a
    // picture must also go through the <img>-based SVG decoder (keyed by path).
    const dataIsSvg = el.mimeType === 'image/svg+xml';
    // The picture's intended draw size in points sizes any metafile raster
    // (el.width/height are EMU; /PT_TO_EMU = pt). Unused by the raster/SVG paths.
    // A cropped metafile rasterizes at its FULL picture frame (scaled up by
    // 1/(1−crop)) so the fractional crop below lands correctly; raster blips and
    // uncropped metafiles pass through unchanged. NB: getCachedBitmapByPath is keyed by
    // imagePath plus the required retained resolution. A previously decoded
    // larger variant can satisfy a smaller request; a larger/crop-magnified
    // request receives its own variant, so traversal order cannot reduce quality.
    const rasterSize = metafileRasterSize(
      el.mimeType,
      el.srcRect,
      el.width / PT_TO_EMU,
      el.height / PT_TO_EMU,
    );
    if (!rasterSize) return NO_PAINT;
    const { widthPt, heightPt } = rasterSize;
    const rawTarget = rasterTargetOptions(
      emuToPx(el.width, scale),
      emuToPx(el.height, scale),
      dpr,
      el.srcRect,
    );
    const vector = preferVectorBlip(el) || dataIsSvg;
    const target = vector
      ? rawTarget
      : imagePlan && !pixelTransform(el)
        ? plannedRasterOptions(
          imagePlan,
          imagePlanKey(pictureResourcePath(el), vector ? undefined : pixelTransform(el)),
        )
        : undefined;
    const svgPixelLimit = target && 'maxRetainedPixels' in target
      ? target.maxRetainedPixels as number
      : undefined;
    const svgOptions = {
      ...(target ? {
        targetWidthPx: target.targetWidthPx,
        targetHeightPx: target.targetHeightPx,
        ...(svgPixelLimit === undefined ? {} : { maxRetainedPixels: svgPixelLimit }),
      } : {}),
      workerDecoder: svgDecoder,
    };
    // `null` is reachable when the raster path resolves to an unsupported
    // metafile (a true EMF, or a WMF with no geometry); guarded below.
    let bitmap: ImageBitmap | HTMLImageElement | null;
    // Any pixel transform (ordered chain or a lone duotone) needs a readable
    // raster: the vector original is preferred only for untransformed pictures.
    if (!pixelTransform(el) && preferVectorBlip(el)) {
      // No crop: prefer the vector original (shared gate; see preferVectorBlip).
      // With an a:srcRect crop we skip this branch — the crop math below
      // multiplies fractional srcRect edges by the source's pixel dims, and an
      // SVG HTMLImageElement that declares only a viewBox (no intrinsic
      // width/height) reports the 300×150 default rather than its logical size,
      // so a 9-arg drawImage with a source rect samples the wrong basis. When a
      // real raster exists it has exact pixel dims that make the ECMA-376
      // §20.1.8.55 fractional crop well-defined (handled in the final branch);
      // when only the SVG exists the `dataIsSvg` branch below still draws it
      // (uncropped is the overwhelmingly common case for icons).
      try {
        bitmap = await getCachedSvgImageByPath(el.svgImagePath, fetchImage, svgOptions);
      } catch (error) {
        if (isTerminalImageAcquisitionError(error)) throw error;
        // §20.1.8.23 duotone recolour applies only to the raster fallback — an
        // SVG vector original has no readable pixel grid (matches xlsx).
        bitmap = dataIsSvg
          ? await getCachedSvgImageByPath(el.imagePath, fetchImage, svgOptions)
          : await getCachedDuotoneBitmapByPath(el.imagePath, el.mimeType, pixelTransform(el), fetchImage, {
              widthPt,
              heightPt,
              ...(target ?? {}),
              tiff,
            });
      }
    } else if (dataIsSvg && !pixelTransform(el)) {
      // SVG-only picture (here either because it has a crop, or — defensively —
      // because no svgImagePath was surfaced): decode through the SVG path since
      // createImageBitmap can't. A transformed SVG takes the raster path below.
      bitmap = await getCachedSvgImageByPath(el.imagePath, fetchImage, svgOptions);
    } else {
      // Ordered effects need pixels even for SVG-only sources. The shared
      // decoder rasterizes SVG via the host bridge before applying the chain.
      // §20.1.8.23 duotone recolour on the raster blip (once, at decode time,
      // cached under a colour-suffixed key). No duotone ⇒ this is exactly the
      // former `getCachedBitmapByPath` decode.
      // A chain measured in EMUs (§20.1.8.15) is evaluated on the picture's
      // full source frame: the srcRect window is stretched over the picture.
      const effectFrame = el.blipEffects?.length
        ? stretchedSourceFrame(el.width / PT_TO_EMU, el.height / PT_TO_EMU, el.srcRect, null)
        : null;
      bitmap = await getCachedDuotoneBitmapByPath(
        el.imagePath,
        el.mimeType,
        pixelTransform(el),
        fetchImage,
        { widthPt: effectFrame?.width ?? widthPt, heightPt: effectFrame?.height ?? heightPt,
          ...(target ?? {}), tiff, svgDecoder },
      );
    }
    // Skip a picture whose blip is an unsupported metafile (null bitmap), the
    // same way an SVG-decode failure that also fails its raster fallback would
    // throw out of this try — here we simply return without painting.
    if (!bitmap) return NO_PAINT;
    const source = bitmap;
    return { paint: (ctx) => paintResolvedPicture(ctx, el, source, scale) };
  } catch (error) {
    return pictureFailure(el, scale, error);
  }
}

/** A picture whose source or paint failed: a missing optional TIFF codec
 *  paints the unavailable-picture placeholder, a decoded-image budget or TIFF
 *  decode error propagates, and any other broken image is skipped. */
function pictureFailure(el: PictureElement, scale: number, error: unknown): PreparedPaint {
  // Resource failures (including lazy package extraction) are fatal even when
  // ordinary unsupported/corrupt image content may produce a fallback.
  if (isOptionalImageCodecUnavailableError(error, 'tiff')) {
    return { paint: (ctx) => paintUnavailablePicture(ctx, el, scale) };
  }
  if (isTerminalImageAcquisitionError(error)) {
    return { ...NO_PAINT, failure: { error } };
  }
  return NO_PAINT;
}

function paintResolvedPicture(
  ctx: CanvasRenderingContext2D,
  el: PictureElement,
  bitmap: ImageBitmap | HTMLImageElement,
  scale: number,
): void {
  try {
    ctx.save();
    if (el.alpha != null) ctx.globalAlpha *= el.alpha;
    const x = emuToPx(el.x, scale);
    const y = emuToPx(el.y, scale);
    const w = emuToPx(el.width, scale);
    const h = emuToPx(el.height, scale);
    if (el.rotation !== 0 || el.flipH || el.flipV) {
      ctx.translate(x + w / 2, y + h / 2);
      ctx.rotate((el.rotation * Math.PI) / 180);
      if (el.flipH) ctx.scale(-1, 1);
      if (el.flipV) ctx.scale(1, -1);
      ctx.translate(-(x + w / 2), -(y + h / 2));
    }

    // ── srcRect sub-rectangle (ECMA-376 §20.1.8.55 a:srcRect). Resolve once via
    // the shared core helper so both the live paint and the effect aux paints
    // share identical crop coordinates. Applies to raster blips AND metafiles
    // alike: a cropped metafile was rasterized at its full picture frame above
    // (`metafileRasterSize`), so its bitmap maps to the same fractional source.
    // Trace the picture's clip silhouette (roundRect / custGeom / plain rect).
    // Shared by the clip and the border / contour strokes so the outline always
    // hugs the exact silhouette the bitmap is trimmed to. ECMA-376 §20.1.9.8:
    // a `<p:pic>` may carry `<a:custGeom>` (e.g. a laptop frame) or a roundRect
    // preset clip.
    //
    // `...Subpath` appends the silhouette as a fresh subpath of the CURRENT path
    // (no `beginPath`). Used when combining the silhouette with an enclosing
    // rect for an even-odd "outside" clip region.
    const tracePictureSilhouetteSubpath = (
      target: CanvasRenderingContext2D,
      cx: number,
      cy: number,
      cw: number,
      ch: number,
    ): void => {
      if (el.custGeom && el.custGeom.length > 0) {
        // custGeom takes priority over prstGeom (ECMA-376 §20.1.9.8).
        buildCustomPath(target, el.custGeom, cx, cy, cw, ch);
      } else if (el.prstGeom) {
        // §20.1.9.18 — the picture's preset geometry is its clip silhouette.
        // Driven by the shared preset-geometry engine (roundRect, ellipse, and
        // the other 184 presets), with the avLst adjust handles; the engine
        // substitutes each preset's declared default for any omitted guide.
        const ok = buildPresetGeometryFillPath(
          target,
          el.prstGeom,
          cx,
          cy,
          cw,
          ch,
          el.prstAdjust ?? [],
        );
        // Unknown preset name → fall back to a plain rectangle so the bitmap
        // still draws (matches the pre-generalisation rect fallback).
        if (!ok) target.rect(cx, cy, cw, ch);
      } else {
        target.rect(cx, cy, cw, ch);
      }
    };

    const tracePictureSilhouette = (
      target: CanvasRenderingContext2D,
      cx: number,
      cy: number,
      cw: number,
      ch: number,
    ): void => {
      target.beginPath();
      tracePictureSilhouetteSubpath(target, cx, cy, cw, ch);
    };

    // Apply the picture clip (roundRect / custGeom) at an arbitrary local rect.
    // The rect is parameterised so the same clip applies to the live draw
    // (x,y,w,h) and to the scene3d offscreen (0,0,w,h). A plain rectangle needs
    // no clip (the bitmap already fills the rect), so we only clip when there
    // is an actual non-rectangular / rounded silhouette.
    const applyClipAt = (
      target: CanvasRenderingContext2D,
      cx: number,
      cy: number,
      cw: number,
      ch: number,
    ): void => {
      // §20.1.8.15 grow=true extends the image's coverage; an explicit
      // rectangular preset must not re-clip that authored blur outset.
      const grownRectangle = el.prstGeom === 'rect' && !el.custGeom?.length && hasImageEffectOutset(bitmap);
      if (!grownRectangle && (el.prstGeom || (el.custGeom && el.custGeom.length > 0))) {
        tracePictureSilhouette(target, cx, cy, cw, ch);
        target.clip();
      }
    };

    // Stroke the picture's silhouette with the `<a:ln>` border and/or the
    // `<a:sp3d>` contour edge. Drawn *after* the bitmap inside `paintImageAt`,
    // so when scene3d is active the strokes are warped through the same camera
    // homography and effectLst (reflection / soft edge) re-paints them too —
    // matching PowerPoint, which applies the 3D transform and effects to the
    // framed picture as a whole.
    //
    // The two edges are split because they sit on OPPOSITE sides of the bevel
    // shading: the a:ln border is part of the FRONT FACE (PowerPoint's bevel
    // lip lights the framed picture as one surface — sample-11.pdf p6 shows
    // the lit shelf and dark rim crease ON the beige border), so it is painted
    // before applyBevelShading; the contour approximates the extruded side
    // edge OUTSIDE the front face and must stay out of the lip's distance
    // transform, so it is painted after.
    const ownOutline = el.stroke && !el.custGeom?.length && el.prstGeom && hasPresetOwnOutline(el.prstGeom)
      ? el.prstGeom : null;
    const traceCentredOutline = (
      target: CanvasRenderingContext2D, ox: number, oy: number, ow: number, oh: number,
    ): void => {
      if (!ownOutline) return tracePictureSilhouette(target, ox, oy, ow, oh);
      target.beginPath();
      buildPresetOwnOutline(target, ownOutline, ox, oy, ow, oh, el.prstAdjust ?? []);
    };
    const strokeLnBorder = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      // The border (ECMA-376 §20.1.2.2.24) of a picture with a:sp3d, or of a
      // p:sp filled with a picture, is centred on its edge.
      if (el.stroke) {
        if (usesPathShade(el.stroke?.fill)) target = trackPaintPath(target);
        target.save();
        traceCentredOutline(target, ox, oy, ow, oh);
        applyStroke(target, el.stroke, scale, { x: ox, y: oy, w: ow, h: oh }, el.rotation);
        target.stroke();
        target.restore();
      }
    };
    // The border of a picture without a:sp3d lies wholly outside the
    // silhouette, rotated, under a camera or not. The one exception are presets
    // whose filled paths have no stroke (cube, can, bevel): their outline is
    // paths of its own, inner edges included, and centred on them.
    // That of a p:sp filled with a picture is centred; the parser marks it with
    // `ctr`. The outside border is painted before the bitmap and reaches one
    // device pixel under it, so that no background shows between the two
    // antialiased edges.
    const outsideBorder = !el.sp3d && el.stroke?.alignment !== 'ctr' && !ownOutline;
    //
    // A solid border is the outer half of a stroke of twice its width. Dashes
    // and a rectangle follow the parallel line half the width outside, but not
    // under a soft edge: its mask has the doubled stroke, dashes included.
    const isRect = !el.custGeom?.length && (!el.prstGeom || el.prstGeom === 'rect');
    // A stroke of twice the width doubles its caps as well, which would close
    // the gaps of a dotted line. Its dashes take the caps of the authored width
    // into their length and end square.
    const squareDashes = (target: CanvasRenderingContext2D): void => {
      const dash = target.getLineDash();
      if (target.lineCap === 'butt' || !dash.length) return;
      const cap = target.lineWidth;
      target.lineCap = 'butt';
      target.setLineDash(dash.map((length, i) => (i % 2 ? Math.max(0, length - cap) : length + cap)));
      target.lineDashOffset = cap / 2;
    };
    const strokeOutsideBorder = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      if (!el.stroke) return;
      if (usesPathShade(el.stroke.fill)) target = trackPaintPath(target);
      const half = (el.stroke.width * scale) / 2;
      const seam = 1 / ctxDevScale;
      const box = { x: ox, y: oy, w: ow, h: oh };
      // The parallel line is closed; an open side has no outline.
      const open = el.custGeom?.some((path) => path.some(({ cmd }, i) =>
        cmd !== 'close' && cmd !== 'moveTo' && (path[i + 1]?.cmd ?? 'moveTo') === 'moveTo'));
      const outset = !el.softEdge && !open
        && (isRect || (el.stroke.dashStyle ?? 'solid') !== 'solid' || el.stroke.customDash?.length)
        ? outsetOutline(target, tracePictureSilhouetteSubpath, box, half) : null;
      const trace = (distance: number): void => {
        if (!outset) return tracePictureSilhouette(target, ox, oy, ow, oh);
        target.beginPath();
        // The line of a rectangle has sharp corners and its stroke the join.
        outset(target, distance, isRect ? 'miter' : el.stroke?.lineJoin ?? target.lineJoin);
      };
      target.save();
      if (el.stroke.fill) trace(half);
      applyStroke(target, el.stroke, scale,
        { x: ox - half, y: oy - half, w: ow + 2 * half, h: oh + 2 * half }, el.rotation);
      const width = target.lineWidth;
      if (outset) {
        // A line thinner than the seam runs along the silhouette itself.
        const at = Math.max(0, (width - seam) / 2);
        trace(at);
        if (!isRect) {
          target.lineJoin = 'miter';
          target.miterLimit = 10;
        }
        target.lineWidth = 2 * (width - at);
        target.stroke();
      } else {
        squareDashes(target);
        // The outer half, then the seam. Two clips that meet on the silhouette
        // leave its pixels partly bare, so the seam of an opaque line runs over
        // both sides; that of a translucent one would show there.
        const { fill, color } = el.stroke;
        const colors = fill?.fillType === 'gradient' ? fill.stops.map((stop) => stop.color)
          : !fill ? [color] : fill.fillType === 'solid' ? [fill.color] : [];
        const opaque = colors.length > 0 && colors.every((value) => /^#?[\da-f]{6}(ff)?$/i.test(value));
        for (const inside of [false, true]) {
          target.save();
          if (!inside || !opaque) {
            target.beginPath();
            // Twice the width reaches as far as its mitres, up to the limit of 10.
            const pad = width * 11;
            if (!inside) target.rect(ox - ow - pad, oy - oh - pad, 3 * ow + 2 * pad, 3 * oh + 2 * pad);
            tracePictureSilhouetteSubpath(target, ox, oy, ow, oh);
            target.clip('evenodd');
          }
          tracePictureSilhouette(target, ox, oy, ow, oh);
          target.lineWidth = 2 * (inside ? Math.min(seam, width) : width);
          target.stroke();
          target.restore();
        }
      }
      target.restore();
    };
    const strokeContourEdge = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      // sp3d contour edge (ECMA-376 §20.1.5.12 `contourW` / `<a:contourClr>`).
      //    The spec's contour is the extruded 3D edge surface lit by the scene's
      //    light rig. We draw a FLAT approximation: a uniform-width outline in
      //    the contour colour, with no per-edge light-rig response. (The bevel
      //    lip itself IS shaded — applyBevelShading runs on the body before this;
      //    the contour is the thin rim OUTSIDE that bevel.) Position assumption:
      //    the contour grows OUTWARD from the front face in 3D, so we draw it as
      //    an OUTSIDE-aligned stroke (the framed edge sits just beyond the
      //    picture, not over the image). Canvas has no outside-stroke mode, so we
      //    (a) clip to the region OUTSIDE the silhouette — traced silhouette + an
      //    enclosing rect with the even-odd rule — then (b) stroke the silhouette
      //    at 2× width centred on the edge; only the outer half survives the clip.
      const sp3d = el.sp3d;
      if (sp3d && (sp3d.contourW ?? 0) > 0 && sp3d.contourClr) {
        const wPx = Math.max(0.5, (sp3d.contourW as number) * scale);
        target.save();
        // Clip to everything OUTSIDE the silhouette: trace the silhouette plus a
        // generously enlarged enclosing rect, filled even-odd, so the silhouette
        // interior is excluded from the clip region.
        target.beginPath();
        const pad = wPx * 2 + Math.max(ow, oh);
        target.rect(ox - pad, oy - pad, ow + 2 * pad, oh + 2 * pad);
        tracePictureSilhouetteSubpath(target, ox, oy, ow, oh);
        target.clip('evenodd');
        target.beginPath();
        tracePictureSilhouette(target, ox, oy, ow, oh);
        target.strokeStyle = hexToRgba(sp3d.contourClr);
        target.lineWidth = wPx * 2;
        target.setLineDash([]);
        target.stroke();
        target.restore();
      }
    };

    // scene3d (ECMA-376 §20.1.5.5 camera projection). Active only when the
    // camera actually transforms the shape; identity/front cameras fall through
    // to the normal flat draw (but sp3d bevel/extrusion still apply via the flat
    // path below). sp3d bevel/extrusion shading is wired in just after this; the
    // contour edge is the flat approximation in strokeContourEdge.
    const pictureCamera = el.scene3d && { ...el.scene3d.camera, unitsPerInch: EMU_PER_INCH * scale,
      sceneDepth: (el.sp3d?.extrusionH ?? 0) * scale };
    const scene3d = pictureCamera && isScene3dNonIdentity(
      pictureCamera, w, h, (el.sp3d?.extrusionH ?? 0) * scale,
    ) ? { ...el.scene3d, camera: pictureCamera } : null;

    // Paint JUST the (clipped, optionally cropped) bitmap body at a local rect —
    // no border/contour. Separated from the edges so the bevel shading reads the
    // body silhouette's alpha without the outside-aligned contour stroke.
    const paintBitmapBodyAt = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      // spPr fill (§19.3.1.37): painted inside the silhouette BEHIND the blip,
      // visible through transparent pixels. Image fills need their own decode
      // and are not painted here.
      const backing = el.fill && el.fill.fillType !== 'none' && el.fill.fillType !== 'image'
        ? resolveShapeFill(el.fill, target, ox, oy, ow, oh, el.rotation, scale * PT_TO_EMU, tracePictureSilhouetteSubpath)
        : null;
      if (backing) {
        target.save();
        tracePictureSilhouette(target, ox, oy, ow, oh);
        target.fillStyle = backing;
        target.fill();
        target.restore();
      }
      target.save();
      applyClipAt(target, ox, oy, ow, oh);
      drawImageCropped(target, bitmap, el.srcRect, ox, oy, ow, oh);
      target.restore();
    };

    // Paint the full picture body (bitmap + edges) at a local rect. Used by the
    // effect aux re-paints (reflection / soft edge) and the headless flat path,
    // which don't apply bevel.
    const paintImageAt = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      paintFaceAt(target, ox, oy, ow, oh);
      strokeContourEdge(target, ox, oy, ow, oh);
    };

    // Front face for the bevel paths: the clipped bitmap PLUS its a:ln border.
    // The bevel's distance transform then starts at the border's outer edge and
    // its lit/shadowed lip shades the border itself, matching PowerPoint (and
    // the p:sp path, whose recursive body render also includes the stroke).
    const paintFaceAt = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      if (outsideBorder) strokeOutsideBorder(target, ox, oy, ow, oh);
      paintBitmapBodyAt(target, ox, oy, ow, oh);
      if (!outsideBorder) strokeLnBorder(target, ox, oy, ow, oh);
    };

    // ── sp3d bevel (ECMA-376 §20.1.5.12 bevelT/bevelB, Phase B). Device-px lip
    //    shading baked into the body bitmap before any camera projection so the
    //    rim rides the warp. The light comes from the scene's lightRig; with no
    //    rig PowerPoint's default 3-D scene light (threePt / "t") applies.
    const tf0 = ctx.getTransform();
    const det0 = Math.abs(tf0.a * tf0.d - tf0.b * tf0.c);
    const ctxDevScale = det0 > 0 ? Math.sqrt(det0) : 1;
    const bevels = buildBevelInputs(
      el.sp3d as Sp3dLike | undefined,
      el.scene3d?.lightRig as LightRigLike | undefined,
      (el.sp3d as Sp3dLike | undefined) ? (el.sp3d as { prstMaterial?: string }).prstMaterial : undefined,
      scale,
      ctxDevScale,
      el.scene3d?.camera,
    );
    const backDepthCss = (bevels.find(bevel => bevel.bottom)?.depthPx ?? 0) / ctxDevScale;
    // Extrusion side wall only resolves under a camera that turns it visible
    // (§20.1.5.12). Computed against the active camera so a face-on view yields
    // null (no wall) and a tilted view reveals it.
    const extrusion = scene3d
      ? buildExtrusion(el.sp3d as Sp3dLike | undefined, scene3d.camera, w, h, scale, ctxDevScale)
      : null;

    // Offscreen edge margin (CSS px) for the bevel/scene3d paths: everything a
    // picture legitimately paints OUTSIDE its w×h box. The part of the border
    // outside it, the outside-aligned contour, the extrusion's screen sweep, plus
    // 2 px so the silhouette's antialiasing never touches the offscreen border
    // (the bevel EDT treats that border as background). See edgePadCss docs.
    const borderCss = el.stroke ? (el.stroke.width * scale) / (outsideBorder ? 1 : 2) : 0;
    const contourCss = el.sp3d?.contourW ? el.sp3d.contourW * scale : 0;
    const extrusionCss = extrusion
      ? Math.hypot(extrusion.offsetX, extrusion.offsetY) / ctxDevScale
      : 0;
    const edgePadCss = borderCss + contourCss + extrusionCss + 2;

    // Draw the (clipped, optionally cropped) bitmap into a target context. This
    // is the picture "body" that the effect helpers re-paint onto aux canvases,
    // so reflections/soft edges mirror the real image rather than a flat shape.
    // When scene3d is active the body is warped through the camera homography
    // first; effects then composite over the projected result (PowerPoint
    // applies effects after the 3D transform). When sp3d carries a bevel the lip
    // shading is baked into the body before the warp (or blit, for an identity
    // camera) so it tracks the silhouette and the projection.
    const paintImage = (target: CanvasRenderingContext2D): void => {
      if (scene3d) {
        const ok = projectScene3dPaint(target, scene3d.camera, x, y, w, h, paintFaceAt, {
          bevels,
          backDepthCss,
          extrusion: extrusion ?? undefined,
          paintEdges: strokeContourEdge,
          edgePadCss,
        });
        if (ok) return;
        // Headless fallback: draw flat (no bevel).
      } else if (bevels.length > 0) {
        const ok = paintBeveledFlat(
          target,
          x,
          y,
          w,
          h,
          bevels,
          paintFaceAt,
          strokeContourEdge,
          edgePadCss,
        );
        if (ok) return;
      }
      paintImageAt(target, x, y, w, h);
    };

    // Flat unbeveled pictures retain their opaque clip mask. Rasterized 3-D
    // bodies supply full mesh geometry to the dedicated coverage pass below.
    // A soft edge fades the picture and the border beyond its silhouette as one.
    const paintMaskAt = (
      target: CanvasRenderingContext2D,
      color: string,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      target.save();
      target.fillStyle = color;
      if (el.softEdge && el.stroke && (outsideBorder || ownOutline)) {
        // Not clipped to the outside: a seam to the fill, however thin, would
        // be an edge of its own and fade.
        applyStroke(target, { ...el.stroke, fill: undefined }, scale);
        if (outsideBorder) {
          squareDashes(target);
          target.lineWidth *= 2;
        }
        target.strokeStyle = color;
        traceCentredOutline(target, ox, oy, ow, oh);
        target.stroke();
      }
      applyClipAt(target, ox, oy, ow, oh);
      target.fillRect(ox, oy, ow, oh);
      target.restore();
    };

    // ── effectLst (§19.3.1.37 routes p:pic's spPr through CT_ShapeProperties,
    // so §20.1.8.16 effects apply to images). Same sequence as the p:sp path.
    const liveTransform = ctx.getTransform();
    const det = Math.abs(
      liveTransform.a * liveTransform.d - liveTransform.b * liveTransform.c,
    );
    const devScale = det > 0 ? Math.sqrt(det) : 1;
    const paintedPad = borderCss + contourCss;
    const clipGeometryBounds = el.custGeom && el.custGeom.length > 0
      ? getCustomGeometryBounds(el.custGeom, x, y, w, h)
      : el.prstGeom && hasPreset(el.prstGeom.toLowerCase())
        ? getPresetGeometryBounds(
            el.prstGeom.toLowerCase(),
            x,
            y,
            w,
            h,
            el.prstAdjust ?? [],
          )
        : null;
    const flatGeometryBounds = clipGeometryBounds ?? { x, y, w, h };
    const projectedGeometry = scene3d
      ? projectedEffectGeometry(
          scene3d.camera,
          liveTransform,
          x,
          y,
          w,
          h,
          edgePadCss,
          el.shadow?.algn,
          backDepthCss,
        )
      : {
          bbox: transformedEffectBounds(
            liveTransform,
            flatGeometryBounds.x - paintedPad,
            flatGeometryBounds.y - paintedPad,
            flatGeometryBounds.w + paintedPad * 2,
            flatGeometryBounds.h + paintedPad * 2,
          ),
          anchor: authoredAlignmentAnchor(
            liveTransform,
            x,
            y,
            w,
            h,
            el.shadow?.algn,
          ),
        };
    const effScale = scale * devScale; // EMU → device px
    const hasRasterEffects = Boolean(
      el.shadow || el.innerShadow || el.glow || el.softEdge || el.reflection,
    );
    const rawMask: EffectPaint = (target) => paintMaskAt(target, '#000', x, y, w, h);
    const effectBody = scene3d && hasRasterEffects
      ? cacheDevicePaint(paintImage, liveTransform, projectedGeometry.bbox, {
          w: (ctx.canvas as { width: number }).width || 0,
          h: (ctx.canvas as { height: number }).height || 0,
        })
      : paintImage;
    // ECMA-376 §20.1.5.12 includes bevels, extrusion and contour in the 3-D
    // shape. The shared effects dispatcher derives a dedicated opaque coverage
    // mask from the complete projected raster, preserving walls and mesh holes.
    // Its source color/opacity remain exclusively in the body; innerShdw owns
    // its own color, and softEdge must preserve interior fill opacity (§20.1.8).
    // Bounds/padding already come from the body's shared projectedSurface.
    const rasterMask = Boolean(scene3d) || bevels.length > 0;
    const effectMask = rasterMask ? effectBody : rawMask;
    // The caller paints this prepared picture in the slide pattern scope,
    // including transparent blip areas and any authored rotation or flip.
    paintWithRasterEffects(
      ctx,
      el,
      effectBody,
      effectMask,
      projectedGeometry.bbox,
      projectedGeometry.anchor,
      scale,
      effScale,
      liveTransform,
      true,
      rasterMask,
    );

    ctx.restore();
    // bitmap is owned by getCachedBitmapByPath's cache — do not close it here.
  } catch (error) {
    const failure = pictureFailure(el, scale, error);
    failure.paint(ctx);
    if (failure.failure) throw failure.failure.error;
  }
}

/** Resolve a media element's poster frame; the returned step paints the
 *  poster (or the plain media fill) without yielding (see {@link PreparedPaint}). */
async function prepareMedia(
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

// ===== Public API =====

export type { RenderOptions } from './types';

/**
 * Overlay a translucent rectangle over the whole slide so a hidden slide reads
 * faintly (PowerPoint's hidden-slide thumbnail look). A pure mechanism — it
 * never inspects whether the slide is hidden; the caller ({@link PptxViewer}'s
 * `'dim'` mode) decides when to apply it. `widthPx`/`heightPx` are CSS px; the
 * ctx is already `scale(dpr, dpr)`d, so a fillRect in CSS px covers the canvas.
 */
export function applyDimOverlay(
  ctx: CanvasRenderingContext2D,
  dim: DimOptions,
  widthPx: number,
  heightPx: number,
): void {
  ctx.save();
  ctx.globalAlpha = dim.opacity;
  ctx.fillStyle = dim.color;
  ctx.fillRect(0, 0, widthPx, heightPx);
  ctx.restore();
}

/**
 * Raw {@link renderSlide} options: shared paint controls plus the optional math
 * engine and hidden-slide dim overlay. Viewer constructors normally inject the
 * math engine once through their load options; direct render callers can pass
 * the same public engine here.
 */
export type SlideRenderOptions = RenderOptions & {
  math?: MathRenderer;
  threeD?: ChartThreeDRenderer;
  regionMap?: ChartRegionMapRenderer;
  chartEx?: ChartExRenderer;
  tiff?: TiffRenderer;
  dim?: DimOptions;
  /**
   * Replacement text for the "Slide N could not be displayed" placeholder of a
   * slide whose part failed to parse (`slide.parseError`, #1974). Static text,
   * or a function of the failure, evaluated in this realm. Ignored for a
   * healthy slide.
   */
  errorPlaceholder?: ErrorPlaceholderOption<PptxPartFailure>;
};

/** Presentation-owned font aliases are intentionally kept out of the public
 * render options. They are an implementation detail of embedded-font lifetime
 * isolation, not a caller-configurable rendering policy. */
type InternalSlideRenderOptions = SlideRenderOptions & {
  /** The factory that made the render canvas, when the caller owns one (a
   * Node session): symbol colour probes allocate their scratch canvas
   * through it, on the backend that paints (core symbol-face.ts). */
  createCanvas?: import('@silurus/ooxml-core').SymbolProbeCanvasFactory;
  /** The presentation's symbol oracle across its renders (presentation and
   * render worker); absent, each render judges symbol codes afresh. */
  symbolFaces?: import('@silurus/ooxml-core').SymbolFaceOracleCache;
  cjkFallback?: CjkLang;
  /** Presentation’s concrete regional format for chart paint. */
  regionalFormat?: string;
  /** Normalized authored families an installed face paints under their own
   *  name (presence probes; office-family-presence.ts). */
  officeInstalledFamilies?: readonly string[];
  /** See {@link RenderContext.fontSources}. */
  fontSources?: PptxLoadedFontSources;
  embeddedFontAliases?: ReadonlyMap<string, string>;
  embeddedFontAuthoredFamilies?: ReadonlyMap<string, string>;
  svgDecoder?: SvgBlobDecoder;
  /** Placeholder text already resolved on the main thread. Takes precedence
   * over {@link SlideRenderOptions.errorPlaceholder}. */
  errorPlaceholderText?: WireErrorPlaceholder;
  /** The slide comes from this package's parser (presentation and worker
   *  paths), whose colour chain is resolved even when it carries no slide
   *  theme (an unreadable theme part). */
  parsedTextChain?: boolean;
  /** Row sizing for every table of the slide (RenderContext), whether or
   *  not the tables carry it: source admission sets it from the option that
   *  claimed the input. */
  tableRowHeightRule?: TableRowHeightRule;
  /** Text columns of table cells (RenderContext): this package's PPTX
   *  parser paths set 'single'; every other source keeps the columns. */
  tableCellTextColumns?: TableCellTextColumns;
  /** PowerPoint lone-tab wrapping, enabled for input admitted by the PPTX parser. */
  loneTabAtLeftStop?: boolean;
  /** Receives the painted grid (EMU) of each source table element whose
   *  painted grid extends below its authored frame (grown rows, or row
   *  heights summing to more than the frame), by its index in the slide
   *  model, for hit testing (table-hit-extents.ts). */
  onTableExtent?: (elementIndex: number, extent: TablePaintedExtent) => void;
  /** Called once the slide's paint has finished: not when a newer render
   *  superseded it or it failed. */
  onPaintComplete?: () => void;
  /** The target is a page of a vector file, whose unit is a point and not a
   *  pixel (Node PDF export): paint the slide at its exact size, not rounded to
   *  whole CSS pixels, and align lines to this many steps per CSS px. */
  vectorGrid?: number;
};

/**
 * Per-canvas monotonic render token for the {@link renderSlide} cancellation
 * guard. A WeakMap keyed on the canvas replaces the previous property monkey-
 * patch (`canvas.__pptxRenderToken`), so no non-standard field is written onto
 * the caller's canvas and the `as unknown as` cast is gone. WeakMap keys are
 * held weakly, so a discarded canvas is collected normally.
 */
const renderTokens = new WeakMap<HTMLCanvasElement | OffscreenCanvas, number>();

/** Invalidate an in-flight main-thread render before restoring or reusing its
 * caller-owned target. The renderer observes the same token after every await. */
export function invalidatePptxRenderTarget(
  target: HTMLCanvasElement | OffscreenCanvas,
): void {
  renderTokens.set(target, (renderTokens.get(target) ?? 0) + 1);
}

/** Reserve this canvas before asynchronous preparation can reorder requests. */
export function claimPptxRenderTarget(canvas: HTMLCanvasElement | OffscreenCanvas): () => boolean {
  invalidatePptxRenderTarget(canvas);
  const token = renderTokens.get(canvas);
  return () => renderTokens.get(canvas) === token;
}

/** The broken-slide placeholder card, loaded with the first slide that needs
 * it (#2248). A self-contained worker bundle inlines it. */
const parseErrorPlaceholder = /* @__PURE__ */ onDemandModule(async () =>
  (await import('./parse-error-placeholder.js')).parseErrorPlaceholder(ERROR_PLACEHOLDER_TEXT_HOST));

/**
 * Render a single slide onto a <canvas> element.
 * Returns the canvas for convenience.
 */
export async function renderSlide(
  canvas: HTMLCanvasElement | OffscreenCanvas,
  slide: Slide,
  slideWidth: number,
  slideHeight: number,
  opts: SlideRenderOptions = {},
  onTextRun?: TextRunCallback,
): Promise<HTMLCanvasElement | OffscreenCanvas> {
  return renderSlideWithEmbeddedFonts(
    canvas,
    slide,
    slideWidth,
    slideHeight,
    opts,
    onTextRun,
  );
}

/** @internal Presentation/worker entry that carries presentation-scoped font
 * aliases without widening {@link renderSlide}'s public options. */
export async function renderSlideWithEmbeddedFonts(
  canvas: HTMLCanvasElement | OffscreenCanvas,
  slide: Slide,
  slideWidth: number,
  slideHeight: number,
  opts: InternalSlideRenderOptions = {},
  onTextRun?: TextRunCallback,
  isCurrent = claimPptxRenderTarget(canvas),
): Promise<HTMLCanvasElement | OffscreenCanvas> {
  if (opts.errorPlaceholder !== undefined) {
    // In-realm resolution for direct callers: the renderer has the slide, so
    // the failure needs no presentation-level record.
    const { errorPlaceholder, ...rest } = opts;
    const prepared = prepareErrorPlaceholder<PptxPartFailure>(errorPlaceholder);
    opts = rest;
    if (slide.parseError && opts.errorPlaceholderText === undefined) {
      opts = {
        ...rest,
        errorPlaceholderText: wireErrorPlaceholder(resolveErrorPlaceholderFor(prepared, Object.freeze({
          kind: 'slide' as const,
          slideIndex: slide.index,
          slideNumber: slide.slideNumber,
          message: clampPartFailureMessage(slide.parseError),
        }))),
      };
    }
  }
  // A slide with a chart waits for the lazily loaded chart renderer before
  // anything below plans or paints the chart; a newer render of this canvas
  // supersedes this one, as after any other wait.
  if (slideHasClassicCharts(slide)) {
    const chartRenderer = ensureClassicChartRenderer();
    if (chartRenderer) await chartRenderer;
  }
  // The core document admission queue serializes image-bearing paints for this
  // deck, so concurrent slide renders cannot each consume the full budget. Its
  // render-pass lease also pins decoded bitmaps: LRU eviction removes the cache
  // entry immediately but defers GPU close until this pass ends, so drawImage
  // never receives a closed bitmap between an await and the actual draw.
  const bitmapOwner = opts.fetchImage
    ?? (opts.fetchMedia ? posterFetchImage(opts.fetchMedia) : undefined);
  const superseded = () => !isCurrent();
  const paint = () => superseded()
    ? Promise.resolve(canvas)
    : renderSlideLeased(
      canvas,
      slide,
      slideWidth,
      slideHeight,
      opts,
      onTextRun,
      bitmapOwner,
      superseded,
    );
  return bitmapOwner && slideMayDecodeImages(slide)
    ? withBitmapCacheLease(bitmapOwner, opts.imageResources, paint)
    : paint();
}

/** {@link renderSlide}'s body, verbatim; runs under the caller's render-pass
 *  lease. */
async function renderSlideLeased(
  canvas: HTMLCanvasElement | OffscreenCanvas,
  slide: Slide,
  slideWidth: number,
  slideHeight: number,
  opts: InternalSlideRenderOptions = {},
  onTextRun?: TextRunCallback,
  bitmapOwner?: PosterFetchImage,
  superseded: () => boolean = () => false,
): Promise<HTMLCanvasElement | OffscreenCanvas> {
  // Explicit image capability: use the host bridge in workers and the same
  // bounded HTML image/Canvas rasterizer on Window. The shared bitmap owner
  // remains decoder-agnostic (including Node's injected bitmap factory).
  const svgDecoder = opts.svgDecoder
    ?? (typeof Image !== 'undefined' ? decodeSvgBlobOnMainThread : undefined);
  // Cancellation guard. renderSlide is async (it awaits image / equation decode),
  // so rapid navigation can start a newer render of the SAME canvas before this
  // one finishes. The caller stamps a per-canvas token; once a newer render
  // supersedes us, we stop before clearing the canvas so only the latest
  // render's output survives. The paint itself never yields, so two renders'
  // draws cannot interleave.
  const targetWidth = opts.width ?? ((isHTMLCanvas(canvas) ? canvas.offsetWidth : 0) || 960);
  const scale = targetWidth / slideWidth;
  const wholePixels = opts.vectorGrid ? (size: number) => size : Math.round;
  const canvasW = wholePixels(targetWidth);
  const canvasH = wholePixels(slideHeight * scale);

  const dpr = opts.dpr ?? defaultDpr();
  // Clamp the backing store to browser canvas limits (RB5). A huge target width
  // (or large dpr × slide size) can exceed the per-axis / total-area cap, at
  // which point the browser silently allocates a smaller-or-empty buffer and the
  // slide renders blank. `clampCanvasSize` scales BOTH axes by one factor (≤ 1)
  // so the aspect ratio is kept; we fold that into the effective dpr, keep the
  // CSS box at its intended size, and the browser stretches the (slightly
  // lower-res) backing store to fill it — a visible slide beats a blank one.
  const clamped = clampCanvasSize(canvasW * dpr, canvasH * dpr);
  const effectiveDpr = clamped.clamped ? dpr * clamped.scale : dpr;
  // Resolve equation previews before image target planning, so a selected
  // fallback uses the same bounded decode plan as ordinary slide pictures.
  if (opts.math) {
    await prepareSlideMath(slide, opts.math);
    if (superseded()) return canvas;
  }
  // Keep model locators separate from paint-order indices. Preview elements
  // exist only in this projection; source hit testing still uses the input slide.
  let sourceIndices: (number | undefined)[] | undefined;
  const sourceSlide = slide;
  if (opts.math) {
    const { failed: failedMath } = preparedMath(opts.math);
    // Resolve whole MCE branches atomically, including branches that emit more
    // than one shape. A prefix count keeps failure checks linear in the slide's
    // emitted elements rather than rescanning overlapping branch ranges.
    const failures = [0];
    const previews = new Map<number, { end: number; elements: SlideElement[] }>();
    for (const element of slide.elements) {
      let failed = false;
      for (const body of elementTextBodies(element)) {
        if (body.paragraphs.some(para => para.runs.some(run => run.type === 'math' && failedMath.has(run.nodes)))) {
          failed = true;
          break;
        }
      }
      failures.push(failures[failures.length - 1] + (failed ? 1 : 0));
    }
    slide.elements.forEach((element, index) => {
      if ((element.type !== 'shape' && element.type !== 'table') || !element.mathFallback) return;
      const fallback = element.mathFallback;
      const start = index - fallback.before;
      const end = index + fallback.after + 1;
      if (start >= 0 && end <= slide.elements.length && failures[end] > failures[start]
        && end > (previews.get(start)?.end ?? start)) {
        previews.set(start, { end, elements: fallback.elements });
      }
    });
    const elements: SlideElement[] = [];
    sourceIndices = [];
    for (let i = 0; i < slide.elements.length;) {
      const preview = previews.get(i);
      if (preview) {
        for (const element of preview.elements) {
          elements.push(element);
          sourceIndices.push(undefined);
        }
        i = preview.end;
      } else {
        sourceIndices.push(i);
        elements.push(slide.elements[i++]);
      }
    }
    slide = { ...slide, elements };
  }

  const plannedImages = planSlideImages(
    slide,
    canvasW,
    canvasH,
    scale,
    effectiveDpr,
    opts.imageResources,
    opts.fetchImage,
    opts.fetchMedia,
    bitmapOwner,
    opts.tiff,
  );
  const imagePlan = await plannedImages;
  if (superseded()) return canvas;
  // Resizing the backing store clears it, so it starts the slide's paint. Every
  // asynchronous input is resolved before this is called, and from here to the
  // end of the paint nothing yields (see PreparedPaint).
  const beginPaint = (): CanvasRenderingContext2D => {
    canvas.width = clamped.width;
    canvas.height = clamped.height;
    // CSS size only applies to the visible HTMLCanvasElement (not OffscreenCanvas)
    if (isHTMLCanvas(canvas)) {
      canvas.style.width = `${canvasW}px`;
      // Mirror the docx renderer: when callers use `renderSlide(canvas, ...)`
      // directly without the {@link PptxViewer} wrapper, set `display:block`
      // as a safety net so the inline-element baseline does not leave a
      // descender gap below the canvas. Respect any user-specified value.
      if (!canvas.style.display) canvas.style.display = 'block';
    }

    const ctx = canvas.getContext('2d') as CanvasRenderingContext2D | null;
    if (!ctx) throw new Error('Could not get 2D context');
    // Use the effective dpr (folded with any clamp factor) so drawing fills the
    // clamped backing store and crisp-offset math stays aligned with it.
    ctx.scale(effectiveDpr, effectiveDpr);
    return ctx;
  };

  // RB7 partial degradation: a slide whose part failed to parse (see the Rust
  // `broken_slide`) carries `parseError` and no elements. Paint a visible error
  // placeholder — correctly sized so navigation geometry is unchanged — instead
  // of a blank frame, and stop. Healthy slides (no parseError) are unaffected.
  if (slide.parseError) {
    // The card's code is another asynchronous input: load it before the paint
    // begins, and give way to a render that superseded this one meanwhile.
    let drawParseErrorPlaceholder = parseErrorPlaceholder.loaded;
    if (!drawParseErrorPlaceholder) {
      drawParseErrorPlaceholder = await parseErrorPlaceholder.load();
      if (superseded()) return canvas;
    }
    drawParseErrorPlaceholder(
      beginPaint(),
      canvasW,
      canvasH,
      slide.slideNumber,
      slide.parseError,
      opts.errorPlaceholderText,
    );
    opts.onPaintComplete?.();
    return canvas;
  }

  const defaultTextColor = slide.theme ? slide.theme.defaultTextColor : opts.defaultTextColor;
  const themeDefaultColor = defaultTextColor
    ? `#${defaultTextColor}`
    : '#000000';
  // A parsed run whose whole chain authors no fill paints PowerPoint's hard
  // default, literal black, not the theme dk1 (issue #1989;
  // `HARD_DEFAULT_TEXT_COLOR` in the parser records the controls); the parser
  // resolves every inherited colour, including the default-template tx1 of a
  // master without txStyles. Only this package's own paths (presentation,
  // render worker, Node parsed slides) pass `parsedTextChain`. A model passed
  // to the public `renderSlide` has no proven parsed chain, with or without a
  // slide theme, so it keeps the theme or caller `defaultTextColor`, as in
  // 0.89.7. The theme colour above also colours the synthetic SmartArt
  // fallback shape, which has no PowerPoint counterpart.
  const hardDefaultTextColor = opts.parsedTextChain ? '#000000' : themeDefaultColor;

  const pictureBulletImages = new Map<string, SvgImageSource | null>();
  const shapeFillImages = new Map<string, PreparedShapeFill | null>();
  const targetContext = canvas.getContext('2d') as CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null;
  const realmFaces = opts.symbolFaces?.oracleFor(targetContext);
  const rc: RenderContext = {
    cjkFallback: opts.cjkFallback ? pptxSlideCjkFallback(slide, slide.theme ? slide.theme.majorFont : opts.majorFont ?? null, slide.theme ? slide.theme.minorFont : opts.minorFont ?? null, opts.cjkFallback) : undefined,
    themeMajorFont: slide.theme ? slide.theme.majorFont : opts.majorFont ?? null,
    themeMinorFont: slide.theme ? slide.theme.minorFont : opts.minorFont ?? null,
    themeHlinkColor: slide.theme ? slide.theme.hlinkColor : opts.hlinkColor ?? null,
    lineFaces: createLineFaces(),
    ...(opts.math ? { math: opts.math } : {}),
    ...(opts.tableRowHeightRule ? { tableRowHeightRule: opts.tableRowHeightRule } : {}),
    ...(opts.tableCellTextColumns ? { tableCellTextColumns: opts.tableCellTextColumns } : {}),
    ...(opts.loneTabAtLeftStop ? { loneTabAtLeftStop: true } : {}),
    embeddedFontAliases: opts.embeddedFontAliases,
    embeddedFontAuthoredFamilies: opts.embeddedFontAuthoredFamilies,
    officeInstalledFamilies: opts.officeInstalledFamilies,
    fontSources: opts.fontSources,
    // Symbol-font codes are judged in the realm of this render's painting
    // context: by the presentation's oracle, kept while the realm's faces are
    // unchanged, or by one of this render alone (core symbol-face.ts).
    symbolFaces: realmFaces
      ?? createSymbolFaceOracle(targetContext, opts.createCanvas ? { createCanvas: opts.createCanvas } : {}),
    ...(realmFaces ? { realmFaces: realmFaces.faces } : {}),
    // The backing store may have been clamped below `canvasSize × dpr`; downstream
    // crisp-offset math must use the SAME effective dpr the ctx was scaled by.
    dpr: effectiveDpr,
    lineDpr: opts.vectorGrid,
    // Issue #805 — legible default for the synthetic SmartArt fallback shape's
    // null-colour runs, derived once per slide from the background luminance.
    smartArtFallbackTextColor: smartArtFallbackTextColor(slide.background, themeDefaultColor)
      ?? themeDefaultColor,
    pictureBulletImages,
    shapeFillImages,
  };

  // Steps painted before the slide's elements, in paint order. A step with a
  // failure stops further preparation, exactly as the former interleaved paint
  // stopped at the throwing await.
  const leadingSteps: PreparedPaint[] = [];
  const failed = () => leadingSteps.some((step) => step.failure);
  leadingSteps.push(await prepareBackground(
    slide.background,
    canvasW,
    canvasH,
    scale,
    opts.fetchImage,
    opts.tiff,
    svgDecoder,
    imagePlan,
  ));
  if (superseded()) return canvas;

  const slideNumber = slide.slideNumber;

  // Resolve every picture and media poster concurrently, so the paint cost is
  // max(decode) instead of sum; the paint below consumes them in z-order. Each
  // preparation settles to a step (never rejects), so one that is abandoned
  // after an earlier fatal failure cannot surface an unhandled rejection.
  const elementPreparations: Promise<PreparedPaint | null>[] = failed()
    ? []
    : slide.elements.map((el): Promise<PreparedPaint | null> => {
      if (el.type === 'picture') {
        return preparePicture(
          el,
          scale,
          opts.fetchImage,
          opts.tiff,
          effectiveDpr,
          svgDecoder,
          imagePlan,
        );
      }
      if (el.type === 'media') {
        return prepareMedia(
          el,
          scale,
          opts.fetchMedia,
          opts.skipMediaControls,
          bitmapOwner,
          opts.tiff,
          effectiveDpr,
          svgDecoder,
          imagePlan,
        );
      }
      return Promise.resolve(null);
    }).map((preparation) => preparation.catch(
      (error: unknown): PreparedPaint => ({ ...NO_PAINT, failure: { error } }),
    ));

  const chartMarkerImages = new Map<string, CanvasImageSource | null>();
  // Picture bullets (`<a:buBlip>`, §21.1.2.4.2) and chart picture markers are
  // drawn inside synchronous layout/paint paths, so decode both before drawing.
  // Resolve every bullet image up front (deduped by path) and preserve each
  // exact prefetch result: a display-sized decode lives under a resolution-
  // specific cache key that the synchronous native-key peek cannot see.
  // Missing/failed decodes resolve to null and the marker is simply skipped.
  if (!failed() && opts.fetchImage) {
    const fetchImage = opts.fetchImage;
    const shapeFills = new Map<string, {
      fill: ImageFill;
      host: BlipHostOrientation;
      widthPt: number;
      heightPt: number;
      targetWidthPx?: number;
      targetHeightPx?: number;
      preserveNaturalSize: boolean;
      hasSourceCrop: boolean;
    }>();
    for (const { fill, width, height, host } of slideImageFillUsages(slide)) {
      if (!(width > 0) || !(height >= 0)) continue;
      // A stretched chain is evaluated on the full source frame (fillRect and
      // srcRect included); that frame is also part of the prepared identity.
      const effectFrame = fill.blipEffects?.length && !fill.tile
        ? stretchedSourceFrame(width, height, fill.srcRect, fill.fillRect)
        : { width, height };
      const key = shapeFillKey(fill, width, height, host);
      const prior = shapeFills.get(key);
      const widthPt = effectFrame.width / PT_TO_EMU;
      const heightPt = effectFrame.height / PT_TO_EMU;
      const fr = fill.fillRect ?? {};
      const target = rasterTargetOptions(
        emuToPx(width, scale) * (1 - (fr.l ?? 0) - (fr.r ?? 0)),
        emuToPx(height, scale) * (1 - (fr.t ?? 0) - (fr.b ?? 0)),
        effectiveDpr,
        fill.srcRect,
      );
      shapeFills.set(key, prior
        ? {
            fill: prior.fill, host: prior.host,
            widthPt: Math.max(prior.widthPt, widthPt),
            heightPt: Math.max(prior.heightPt, heightPt),
            targetWidthPx: Math.max(prior.targetWidthPx ?? 0, target?.targetWidthPx ?? 0) || undefined,
            targetHeightPx: Math.max(prior.targetHeightPx ?? 0, target?.targetHeightPx ?? 0) || undefined,
            preserveNaturalSize: prior.preserveNaturalSize || fill.tile != null,
            hasSourceCrop: prior.hasSourceCrop || fill.srcRect != null,
          }
        : {
            fill, host, widthPt, heightPt,
            targetWidthPx: target?.targetWidthPx,
            targetHeightPx: target?.targetHeightPx,
            preserveNaturalSize: fill.tile != null,
            hasSourceCrop: fill.srcRect != null,
          });
    }
    const bulletPaths = new Map<string, { mimeType: string; targetHeightPx?: number }>();
    // A chart whose frame or derived decode size is non-positive or non-finite
    // cannot paint an image safely. Exclude it before aggregate source gating
    // so it cannot suppress visible preloads or force a native-size decode.
    const chartDescriptors: Array<{
      element: ChartElement;
      frame: Parameters<typeof chartImageFillUsageSize>[1];
      usages: Array<{
        usage: ReturnType<typeof collectChartImageFillUsages>[number];
        size: NonNullable<ReturnType<typeof chartImageFillUsageSize>>;
      }>;
    }> = [];
    for (const element of slide.elements) {
      if (element.type !== 'chart'
        || !Number.isFinite(element.width) || element.width <= 0
        || !Number.isFinite(element.height) || element.height <= 0) continue;
      const frame = {
        widthPt: element.width / PT_TO_EMU,
        heightPt: element.height / PT_TO_EMU,
        targetWidthPx: emuToPx(element.width, scale) * effectiveDpr,
        targetHeightPx: emuToPx(element.height, scale) * effectiveDpr,
      };
      const usages = [] as typeof chartDescriptors[number]['usages'];
      let valid = true;
      for (const usage of collectChartImageFillUsages(element.chart)) {
        const size = chartImageFillUsageSize(usage, frame);
        if (!size) {
          valid = false;
          break;
        }
        usages.push({ usage, size });
      }
      if (valid) chartDescriptors.push({ element, frame, usages });
    }
    const chartFillMap = new Map<string, {
      fill: ReturnType<typeof collectChartImageFillUsages>[number]['fill'];
      widthPt: number;
      heightPt: number;
      targetWidthPx?: number;
      targetHeightPx?: number;
      maxRetainedPixels?: number;
      preserveNaturalSize: boolean;
      hasSourceCrop: boolean;
      host?: { rotation: number; flipH?: boolean; flipV?: boolean };
      renderedSize?: import('@silurus/ooxml-core').ChartFillRenderedSize;
    }>();
    const admittedChartFills = new Set<string>();
    for (const usage of collectChartImageFillUsagesForCharts(
      chartDescriptors.map(({ element }) => element.chart),
      (usage, chartIndex) => chartImageFillUsageSize(
        usage,
        chartDescriptors[chartIndex]!.frame,
      ) != null,
    )) {
      admittedChartFills.add(chartImageFillKey(usage.fill));
    }
    for (const { element, usages } of chartDescriptors) {
      // A chart frame's rotation/flips host page-fixed effects of its fills.
      const host = { rotation: element.rotation, flipH: element.flipH, flipV: element.flipV };
      for (const { usage, size } of usages) {
        const { fill } = usage;
        if (!admittedChartFills.has(chartImageFillKey(fill))) continue;
        // Size-dependent chains are prepared per rendered size below.
        if (chartImageFillNeedsRenderedSize(fill)) continue;
        const key = chartImageFillHostKey(fill, host);
        const prior = chartFillMap.get(key) ?? {
          fill,
          widthPt: 0,
          heightPt: 0,
          preserveNaturalSize: usage.preserveNaturalSize,
          hasSourceCrop: usage.hasSourceCrop,
          ...(fill.blipEffects?.length ? { host } : {}),
        };
        // ECMA-376 §20.1.8.58: tile geometry is based on the source's natural
        // pixel dimensions and authored DPI. A display-sized decode would alter
        // the tile size/alignment/repetition count. Because one decoded source
        // is shared by key, any tiled consumer makes the whole shared entry
        // native-sized, even when another chart stretches the same blip.
        const preserveNaturalSize = prior.preserveNaturalSize || usage.preserveNaturalSize;
        const hasSourceCrop = prior.hasSourceCrop || usage.hasSourceCrop;
        const vector = !pixelTransform(fill)
          && (fill.mimeType === 'image/svg+xml' || preferVectorBlip({
            svgImagePath: fill.svgImagePath,
            srcRect: hasSourceCrop ? true : null,
          }));
        // The raster plan is keyed by the raster twin's part. Another
        // non-vector consumer of that part can create a plan entry, but its
        // grid and retained ceiling describe the raster, not this SVG: SVG
        // targets are aspect-preserving coverage minimums whose admitted grid
        // core derives from the SVG itself. Vector fills stay display-targeted.
        const planned = preserveNaturalSize || pixelTransform(fill) || vector
          ? undefined
          : plannedRasterOptions(imagePlan, imagePlanKey(fill.imagePath, pixelTransform(fill)));
        // A picture fill may cover a marker, chart/plot area, wall, or floor.
        // The owning chart frame is the smallest format-derived upper bound
        // common to all consumers. Core has already aggregated each same-chart
        // occurrence's source crop and stretch fillRect into these factors.
        chartFillMap.set(key, {
          ...prior,
          widthPt: Math.max(prior.widthPt, size.widthPt),
          heightPt: Math.max(prior.heightPt, size.heightPt),
          targetWidthPx: preserveNaturalSize
            ? undefined
            : planned?.targetWidthPx
              ?? (vector
                ? Math.max(prior.targetWidthPx ?? 0, size.targetWidthPx ?? 0) || undefined
                : undefined),
          targetHeightPx: preserveNaturalSize
            ? undefined
            : planned?.targetHeightPx
              ?? (vector
                ? Math.max(prior.targetHeightPx ?? 0, size.targetHeightPx ?? 0) || undefined
                : undefined),
          maxRetainedPixels: planned?.maxRetainedPixels,
          preserveNaturalSize,
          hasSourceCrop,
        });
      }
    }
    // A stretched fill whose chain is measured in physical units is evaluated
    // per rendered size (Office applies blur/shadow lengths at the rendered
    // size). A preparation pass of the same chart paint records each distinct
    // size; each is decoded once under its own key. A later round resolves
    // through the sources decoded so far (`resolved`); returns the added keys.
    const prepareChartRenderedSizes = (resolved: boolean): string[] => {
      const added: string[] = [];
      for (const { element } of chartDescriptors) {
        const host = { rotation: element.rotation, flipH: element.flipH, flipV: element.flipV };
        // Prepared exactly as it paints: with the document's served families.
        for (const { fill, occurrence } of collectChartFillRenderedSizes(
          withChartFontSubstitutions(element.chart, chartFontSubstitutions(rc.fontSources)),
          {
            x: emuToPx(element.x, scale), y: emuToPx(element.y, scale),
            w: emuToPx(element.width, scale), h: emuToPx(element.height, scale),
          },
          PT_TO_EMU * scale, element.rotation, opts.threeD, opts.regionMap, opts.chartEx,
          resolved ? chartImageFillStoreLookup(chartMarkerImages, host, false) : undefined,
          opts.regionalFormat,
        )) {
          if (!admittedChartFills.has(chartImageFillKey(fill))) continue;
          const key = chartFillRenderedSizeKey(fill, host, occurrence);
          if (chartFillMap.has(key)) continue;
          chartFillMap.set(key, {
            fill, widthPt: occurrence.widthPt, heightPt: occurrence.heightPt,
            preserveNaturalSize: true, hasSourceCrop: fill.srcRect != null,
            host, renderedSize: occurrence,
          });
          added.push(key);
        }
      }
      // The per-render ceiling covers every prepared chart source.
      assertChartFillRenderedSizeCount(chartFillMap.size);
      return added;
    };
    prepareChartRenderedSizes(false);
    for (const el of slide.elements) {
      if (el.type !== 'shape' || !el.textBody) continue;
      for (const para of el.textBody.paragraphs) {
        const b = asBullet(para.bullet);
        if (b.type === 'blip') {
          // normAutofit never enlarges text, so the unshrunk authored marker
          // height is a sufficient preload target even when layout later picks
          // a smaller fontScale. Aggregate the largest use of a shared part.
          const targetHeightPx = pictureBulletSizePt(el.textBody, para, b)
            * PT_TO_EMU * scale * effectiveDpr;
          const existing = bulletPaths.get(b.imagePath);
          if (!existing) {
            bulletPaths.set(b.imagePath, {
              mimeType: b.mimeType,
              ...(Number.isFinite(targetHeightPx) && targetHeightPx > 0
                ? { targetHeightPx }
                : {}),
            });
          } else if (Number.isFinite(targetHeightPx) && targetHeightPx > 0) {
            existing.targetHeightPx = Math.max(existing.targetHeightPx ?? 0, targetHeightPx);
          }
        }
      }
    }
    if (bulletPaths.size > 0 || chartFillMap.size > 0 || shapeFills.size > 0) {
      const bulletPromises: Promise<void>[] = [...bulletPaths].map(async (
        [path, { mimeType, targetHeightPx }],
      ) => {
        try {
          const target = mimeType === 'image/svg+xml'
            ? targetHeightPx === undefined
              ? {}
              : { targetWidthPx: 1, targetHeightPx }
            : plannedRasterOptions(imagePlan, imagePlanKey(path)) ?? {};
          const image = mimeType === 'image/svg+xml'
            ? await getCachedSvgImageByPath(path, fetchImage, {
                ...target,
                workerDecoder: svgDecoder,
              })
            : await getCachedBitmapByPath(path, mimeType, fetchImage, {
                tiff: opts.tiff,
                ...target,
              });
          pictureBulletImages.set(path, image);
        } catch (error) {
          if (isOptionalImageCodecUnavailableError(error, 'tiff')) {
            pictureBulletImages.set(path, null);
            return;
          }
          if (isTerminalImageAcquisitionError(error)) throw error;
          pictureBulletImages.set(path, null);
        }
      });
      type ChartFillEntry = typeof chartFillMap extends Map<string, infer Entry> ? Entry : never;
      const decodeChartFill = async ([key, entry]: [string, ChartFillEntry]) => {
        const {
          fill, widthPt, heightPt, targetWidthPx, targetHeightPx,
          maxRetainedPixels, hasSourceCrop, host, renderedSize,
        } = entry;
        const target = targetWidthPx && targetHeightPx
          ? {
              targetWidthPx,
              targetHeightPx,
              ...(maxRetainedPixels === undefined ? {} : { maxRetainedPixels }),
            }
          : undefined;
        try {
          // An SVG-only fill with a pixel transform is rasterized by the host
          // SVG decoder before the shared effect chain, like pictures and shape
          // fills; it is never omitted.
          const decodeFallback = () => fill.mimeType === 'image/svg+xml' && !pixelTransform(fill)
            ? getCachedSvgImageByPath(fill.imagePath, fetchImage, {
                ...(target ?? {}),
                workerDecoder: svgDecoder,
              })
            : getCachedDuotoneBitmapByPath(
                fill.imagePath, fill.mimeType, chartImageFillPixelTransform(fill, host, renderedSize) ?? undefined, fetchImage,
                {
                  // A per-size chain is evaluated on its rendered frame; any
                  // other chain samples the source grid at the fill DPI.
                  widthPt: renderedSize ? renderedSize.widthPt : fill.blipEffects?.length ? 0 : widthPt,
                  heightPt: renderedSize ? renderedSize.heightPt : fill.blipEffects?.length ? 0 : heightPt,
                  ...(target ?? {}),
                  failClosedOnDuotoneFailure: true,
                  tiff: opts.tiff,
                  svgDecoder,
                },
              );
          let bitmap: CanvasImageSource | null;
          const blip = {
            svgImagePath: fill.svgImagePath,
            srcRect: hasSourceCrop ? true : null,
          };
          if (!pixelTransform(fill) && preferVectorBlip(blip)) {
            try {
              bitmap = await getCachedSvgImageByPath(blip.svgImagePath, fetchImage, {
                ...(target ?? {}),
                workerDecoder: svgDecoder,
              });
            } catch (error) {
              if (isTerminalImageAcquisitionError(error)) throw error;
              bitmap = await decodeFallback();
            }
          } else {
            bitmap = await decodeFallback();
          }
          chartMarkerImages.set(key, bitmap);
        } catch (error) {
          if (isOptionalImageCodecUnavailableError(error, 'tiff')) {
            chartMarkerImages.set(key, null);
            return;
          }
          if (isTerminalImageAcquisitionError(error)) throw error;
          chartMarkerImages.set(key, null);
        }
      };
      const chartPromises: Promise<unknown>[] = [(async () => {
        await Promise.all([...chartFillMap].map(decodeChartFill));
        // Occurrences derived from a decoded source's own frame (3-D
        // plain-stack repetitions) are recorded once that source is known;
        // each round repeats the paint with every source decoded so far.
        for (;;) {
          const added = prepareChartRenderedSizes(true);
          if (added.length === 0) break;
          await Promise.all(added.map(key => decodeChartFill([key, chartFillMap.get(key)!])));
        }
      })()];
      const shapePromises: Promise<void>[] = [...shapeFills].map(async (
        [key, {
          fill, host, widthPt, heightPt, targetWidthPx, targetHeightPx,
          preserveNaturalSize, hasSourceCrop,
        }],
      ) => {
        const vector = fill.mimeType === 'image/svg+xml' || (!pixelTransform(fill, host)
          && preferVectorBlip({
            svgImagePath: fill.svgImagePath,
            srcRect: hasSourceCrop ? true : null,
          }));
        const planned = !preserveNaturalSize && !pixelTransform(fill, host)
          ? plannedRasterOptions(imagePlan, imagePlanKey(fill.imagePath, pixelTransform(fill, host)))
          : undefined;
        const rawTarget = !preserveNaturalSize && targetWidthPx && targetHeightPx
          ? { targetWidthPx, targetHeightPx }
          : undefined;
        const target = vector ? rawTarget : planned;
        try {
          const intrinsicSize = preserveNaturalSize
            ? await tileNaturalSize(fill, fetchImage)
            : undefined;
          // A pixel transform (ordered chain or lone duotone) on an SVG-only
          // fill rasterizes through the host decoder first; never omitted.
          const fallback = () => fill.mimeType === 'image/svg+xml' && !pixelTransform(fill, host)
            ? getCachedSvgImageByPath(fill.imagePath, fetchImage, {
                ...(target ?? {}), workerDecoder: svgDecoder,
              })
            : getCachedDuotoneBitmapByPath(
                fill.imagePath, fill.mimeType, pixelTransform(fill, host), fetchImage,
                {
                  ...tiledEffectExtent(fill, widthPt, heightPt),
                  ...(target ?? {}),
                  failClosedOnDuotoneFailure: true,
                  tiff: opts.tiff,
                  svgDecoder: svgDecoder,
                },
              );
          let image: SvgImageSource | null;
          if (!pixelTransform(fill, host) && preferVectorBlip({
            svgImagePath: fill.svgImagePath,
            srcRect: hasSourceCrop ? true : null,
          })) {
            try {
              image = await getCachedSvgImageByPath(fill.svgImagePath as string, fetchImage, {
                ...(target ?? {}), workerDecoder: svgDecoder,
              });
            } catch (error) {
              if (isTerminalImageAcquisitionError(error)) throw error;
              image = await fallback();
            }
          } else {
            image = await fallback();
          }
          shapeFillImages.set(key, image ? { image, intrinsicSize, owner: fetchImage } : null);
        } catch (error) {
          if (isOptionalImageCodecUnavailableError(error, 'tiff')) {
            shapeFillImages.set(key, null);
            return;
          }
          if (isTerminalImageAcquisitionError(error)) throw error;
          shapeFillImages.set(key, null);
        }
      });
      try {
        await Promise.all([...bulletPromises, ...chartPromises, ...shapePromises]);
      } catch (error) {
        leadingSteps.push({ ...NO_PAINT, failure: { error } });
      }
      if (superseded()) return canvas;
    }
  }

  // Consume the preparations in paint order, as the former sequential paint
  // awaited them. At the first fatal failure, stop: steps after it are
  // abandoned (never awaited or painted), so a later hanging fetch cannot delay
  // the rejection, and an earlier fatal failure always takes precedence.
  const elementSteps: (PreparedPaint | null)[] = [];
  if (!failed()) {
    for (const preparation of elementPreparations) {
      const step = await preparation;
      // A newer render of this canvas started while we awaited an image —
      // stop before clearing the canvas so we don't paint this stale slide.
      if (superseded()) return canvas;
      elementSteps.push(step);
      if (step?.failure) break;
    }
  }
  if (superseded()) return canvas;

  // ---- Paint: synchronous from here on, so the whole slide is one task. ----
  const ctx = beginPaint();
  for (const step of leadingSteps) {
    step.paint(ctx);
    if (step.failure) throw step.failure.error;
  }
  // renderSlide installed only this device scale on the root context. Keep it
  // as the slide frame while each element adds local rotations or reflections.
  const slidePatternFrame = { a: effectiveDpr, d: effectiveDpr };
  for (const [elementIndex, el] of slide.elements.entries()) {
    // A text-run callback may start a newer render of this canvas; stop so we
    // don't paint this (now stale) slide over the newer one.
    if (superseded()) return canvas;
    const sourceIndex = sourceIndices ? sourceIndices[elementIndex] : elementIndex;
    const elementTextRun: TextRunCallback | undefined = onTextRun
      ? (run) => {
          if (sourceIndex === undefined) {
            // Preview ids belong to the unselected MCE branch, so neither its
            // shape id nor a projected array index can address the source model.
            onTextRun({
              ...run,
              renderElementIndex: elementIndex,
              elementIndex: undefined,
              origin: undefined,
              shapeId: undefined,
            });
          } else {
            onTextRun({
              ...run,
              renderElementIndex: elementIndex,
              elementIndex: sourceIndex,
              origin: sourceSlide.elementSources?.[sourceIndex]?.origin ?? 'slide',
            });
          }
        }
      : undefined;
    if (el.type === 'shape') {
      withPatternCoordinateSpace(ctx, slidePatternFrame, () =>
        renderShape(ctx, el, scale, hardDefaultTextColor, slideNumber, rc, elementTextRun, opts.fetchImage));
    } else if (el.type === 'picture' || el.type === 'media') {
      const step = elementSteps[elementIndex];
      if (step) {
        withPatternCoordinateSpace(ctx, slidePatternFrame, () => step.paint(ctx));
        if (step.failure) throw step.failure.error;
      }
      // A picture-filled p:sp: the picture painted the image, its outline and
      // effects; the text goes on top in the p:sp's own text frame. The parser
      // admits only text with no equation, picture bullet or 3-D camera
      // (picture_filled_shape_text), so this is plain 2-D shape text.
      const textShape = el.type === 'picture' ? el.textShape : undefined;
      if (textShape) {
        withPatternCoordinateSpace(ctx, slidePatternFrame, () =>
          renderShape(ctx, textShape, scale, hardDefaultTextColor, slideNumber, rc, elementTextRun, opts.fetchImage));
      }
    } else if (el.type === 'table') {
      withPatternCoordinateSpace(ctx, slidePatternFrame, () => {
        const extent = renderTable(ctx, el, scale, slideNumber, rc, elementTextRun);
        const sourceIndex = sourceIndices ? sourceIndices[elementIndex] : elementIndex;
        if (sourceIndex !== undefined && extent.height > el.height) opts.onTableExtent?.(sourceIndex, extent);
      });
    } else if (el.type === 'chart') {
      // OOXML: 1pt = 12700 EMU. The slide renderer's `scale` is px-per-EMU,
      // so PT_TO_EMU * scale gives pixels-per-point at the current display size.
      const chartPtToPx = PT_TO_EMU * scale;
      // `el.chart` is already the canonical ChartModel emitted by the Rust
      // parser (`ooxml_common::chart::ChartModel`) — no per-field adapter.
      withPatternCoordinateSpace(ctx, slidePatternFrame, () => {
        ctx.save();
        applyFrameTransform(ctx, el, scale);
        renderChart(
          ctx,
          withChartFontSubstitutions(el.chart, chartFontSubstitutions(rc.fontSources)),
          {
            x: emuToPx(el.x, scale),
            y: emuToPx(el.y, scale),
            w: emuToPx(el.width, scale),
            h: emuToPx(el.height, scale),
          },
          chartPtToPx,
          el.rotation,
          opts.threeD,
          opts.regionMap,
          chartImageFillStoreLookup(chartMarkerImages, { rotation: el.rotation, flipH: el.flipH, flipV: el.flipV }),
          opts.chartEx,
          opts.regionalFormat,
        );
        ctx.restore();
      });
    }
  }

  // Hidden-slide dimming (a render mechanism; the caller decides WHEN — see
  // PptxViewer's 'dim' mode). Overlay AFTER all content so it reads faintly.
  if (superseded()) return canvas;
  if (opts.dim) applyDimOverlay(ctx, opts.dim, canvasW, canvasH);

  opts.onPaintComplete?.();
  return canvas;
}
