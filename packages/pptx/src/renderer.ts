import { clipCanvasHorizontally } from '@silurus/ooxml-core/internal/canvas-clip';
import { ownValue } from '@silurus/ooxml-core/internal/own-key';
import { quoteCssFontFamily, scopeServedFontFamilies } from '@silurus/ooxml-core/internal/css-font-family';
import { arabicFallbackGroup, containsArabicFallbackText } from '@silurus/ooxml-core/internal/font-stack';
import { FONT_TRACKING_SENTINEL, FONT_BASELINE_SENTINEL, FONT_SPACE_SENTINEL } from '@silurus/ooxml-core/internal/font-measurement-sentinels';
import { preparedPowerPointText } from './font-display-text.js';
import { pptxSlideCjkFallback } from './font-requests.js';
import { formatAutoNum } from './autonum-label.js';
import { bulletMarkerFamily } from './bullet-marker-family.js';
import { fontFamilyKey } from '@silurus/ooxml-core/internal/font-sources';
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
import {
  normalizeLocalFontMetricFamily, farEastFaceClass, fontFamilyOwningText,
  type CanvasFontBoxProbeContext, type OwningFamily,
} from '@silurus/ooxml-core';
import { containsCjkScript, fallbackFamilyList, fallbackScriptsOf, nonCjkFallbackGroups, type ScriptFallbackGroup } from '@silurus/ooxml-core/internal/script-preload-accumulator';
import type {
  Slide,
  SlideElement,
  ShapeElement,
  PictureElement,
  MediaElement,
  TableElement,
  TableRowHeightRule,
  ChartElement,
  TableCell,
  Fill,
  TileInfo,
  Stroke,
  TextBody,
  Paragraph,
  Shadow,
  Glow,
  RenderOptions,
  DimOptions,
  BlipBullet,
  ImageFill,
} from './types';
import { asBullet } from './types';
import {
  usesPathShade,
  trackPaintPath,
  measurePaintBounds,
  currentStrokeBounds,
  resolveArrowPaint,
  renderChart,
  crispOffset,
  buildCustomPath as buildCustomPathCore,
  hexToRgba as hexToRgbaCore,
  resolveFill as resolveFillCore,
  withPatternCoordinateSpace,
  withInheritedPatternScope,
  applyStroke as applyStrokeCore,
  buildShapePath,
  EMU_PER_INCH,
  EMU_PER_PX,
  EMU_PER_PT as PT_TO_EMU,
  mathToMathML,
  rasterizeMathSvg,
  cachedTintedMathRaster,
  applyOuterShadow,
  applyInnerShadow,
  createRasterCoveragePaint,
  rasterEffectCoverageBounds,
  applySoftEdge,
  applyReflection,
  renderPresetShape,
  pathFillModeOverlay,
  hasPreset,
  buildPresetGeometryFillPath,
  getPresetGeometryBounds,
  getCustomGeometryBounds,
  getConnectorAnchors,
  getCustGeomEndpoints,
  drawArrowHead,
  lineEndPaintExtent,
  lineEndRetract,
  traceTrimmedPath,
  trimGeometryPathEnds,
  hasPresetLineEnds,
  planPresetLeader,
  tracePlannedPresetLeader,
  drawPresetLineEndArrows,
  computeScene3dQuad,
  isScene3dNonIdentity,
  drawProjected,
  expandProjectedQuad,
  projectQuadPoint,
  createAuxCanvas,
  applyBevelShading,
  applyExtrusion,
  computeDepthOffset,
  lightDirFromRig,
  materialClass,
  isHTMLCanvas,
  defaultDpr,
  clampCanvasSize,
  MAX_CANVAS_DIMENSION,
  MAX_CANVAS_AREA,
  cjkFallbackChain,
  cjkLangFromCharset,
  cssGenericFamily,
  genericClassFromFontData,
  isArabicCharset,
  isCjkBreakChar,
  isComplexScriptCodePoint,
  graphemeClusterOffsets,
  getCachedSvgImageByPath,
  decodeSvgBlobOnMainThread,
  getCachedBitmapByPath,
  getCachedDuotoneBitmapByPath,
  imageEffectError,
  imageEffectOutsetPeriods,
  imageEffectFrame,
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
  duotoneCacheKey,
  type BlipPixelEffects,
  inspectCachedRasterSource,
  isBrowserResizableRasterMimeType,
  isDecodeTargetResizableRasterFormat,
  peekCachedBitmapByPath,
  preferVectorBlip,
  drawImageCropped,
  hasImageEffectOutset,
  metafileRasterSize,
  isMetafileMime,
  sourceRasterTargetSize,
  isOoxmlDecodedImageLimitError,
  OoxmlDecodedImageLimitError,
  MAX_IMAGE_EFFECT_PASSES,
  MAX_IMAGE_EFFECT_PIXEL_WORK,
  OoxmlResourceLimitError,
  OoxmlError,
  isTiffDecodeError,
  highlightBox,
  symbolTextToUnicodeSegments,
  isSymbolFontFamily,
  createSymbolFaceOracle,
  type SymbolFaceOracle,
  type SymbolTextSegment,
  drawUnderline,
  DECORATION_LINE_WIDTH_EM,
  STRIKE_RISE_EM,
  hasTextWarp,
  buildWarpEnvelope,
  warpGlyphTransform,
  followPathUScale,
  fillDoubleBorder,
  isOptionalImageCodecUnavailableError,
  paintOptionalImagePlaceholder,
  substituteEntryCoversText,
  type FontSubstituteScript,
} from '@silurus/ooxml-core';
import type {
  DecodedBitmapCacheOwner,
  DecodedImageTargetDemand,
  WarpEnvelope,
  WarpGlyphTransform,
} from '@silurus/ooxml-core';
import type { CameraInput, Vec2, BevelInput, ExtrusionInput, BevelRegion } from '@silurus/ooxml-core';
import type {
  MathNode,
  MathRenderer,
  RasterizedMathSvg,
  ChartThreeDRenderer,
  ChartRegionMapRenderer,
  ChartExRenderer,
  TiffRenderer,
  SvgBlobDecoder,
  SvgImageSource,
  ImageResourceOptions,
  DecodedImageTargetPlan,
} from '@silurus/ooxml-core';
import type { HyperlinkTarget } from '@silurus/ooxml-core';
import { paintDistanceAwareReflectionBlur } from './reflection-blur';
import { classifyPptxHyperlink } from './hyperlink';
import { drawPlayBadge } from './media-chrome';
import {
  segmentsHaveRtl,
  computeLineVisualOrder,
  type LineVisualOrder,
} from './bidi-line';
import { justifyLine, type Justified } from './text-justify';
import { justifiedPiecePositions } from '@silurus/ooxml-core';
import { resolveTableBorderConflict } from './table-border-conflict.js';
import { isSmartArtFallbackShape, smartArtFallbackTextColor } from './smartart-fallback-contrast';
import { resolveTabWidths } from './tab-layout.js';
import {
  powerPointCompatOffNaturalLine, powerPointExactLinePoints, powerPointFaceMetrics, FACE_METRICS_PROBE_PX,
  powerPointNaturalLine, type PowerPointFaceMetrics, type PowerPointFaceMetricsCache,
  POWERPOINT_FONT_ALGN_UNIT_PT, powerPointFontAlgnOffset, powerPointFontAlgnReference,
} from './powerpoint-line-metrics.js';
import { drawEaVertRun } from '@silurus/ooxml-core';
import { renderStackedText, type StackedPaintFrame, type StackedParagraphInput } from './stacked-text.js';
import {
  emptyEastAsianSlotCjkLang,
  isEastAsianSlotSymbol,
} from './east-asian-default.js';
import {
  parseFontDataByte, runTextFontData, type PptxFontSlot, type PptxTextFontData,
} from './run-font-data.js';
import {
  breakDrawingMlText,
  measureDrawingMlAdvance,
  drawingMlLineHeight,
  drawingMlSpacedLineBox,
  drawingMlLineX,
  drawingMlLineShouldJustify,
  drawingMlBlockTop,
  drawingMlTextRect,
  type DrawingMlInputRun,
  type DrawingMlLineSpacing,
} from '@silurus/ooxml-core/internal/drawingml-text';

/** Table cell text-column policy (RenderContext.tableCellTextColumns). */
export type TableCellTextColumns = 'single';

/** Theme font context threaded through the render call chain. */
export interface RenderContext {
  cjkFallback?: CjkLang;
  /** Row sizing for every table of the slide, whatever the table carries
   *  (renderTable). Set by source admission from the option that claimed
   *  the input, not by the model. */
  tableRowHeightRule?: TableRowHeightRule;
  /** Text columns of table cells (renderTable). 'single' lays every cell
   *  out as one column at its full width whatever its bodyPr@numCol, as
   *  PowerPoint does; set by source admission for this package's own PPTX
   *  parser input only. Absent, a cell keeps its authored columns. */
  tableCellTextColumns?: TableCellTextColumns;
  /** PowerPoint lone-tab wrapping, enabled for input admitted by the PPTX parser. */
  loneTabAtLeftStop?: boolean;
  /** Normalized authored families an installed face paints under their own
   *  name (presence probes; office-family-presence.ts). */
  officeInstalledFamilies?: readonly string[];
  /** What this presentation's font sources (`LoadOptions.fonts`) loaded:
   *  the substitutions whose served face loaded, and the private families
   *  its faces are registered under. Absent without sources. */
  fontSources?: PptxLoadedFontSources;
  themeMajorFont: string | null;
  themeMinorFont: string | null;
  /** Lower-cased authored family → this presentation's isolated FontFace alias. */
  embeddedFontAliases?: ReadonlyMap<string, string>;
  /** Isolated FontFace alias → lower-cased authored family for fallback policy. */
  embeddedFontAuthoredFamilies?: ReadonlyMap<string, string>;
  /** Symbol-font faces of this render (core symbol-face.ts), judged in the
   *  painting context. Absent: the 0.89 conversion subset. */
  symbolFaces?: SymbolFaceOracle;
  /** Line-metric answers of this render (lineMetricFor): which family of a
   *  stack paints a text, and the measured box of that face. Both depend on
   *  the faces of the painting canvas's document at render time, so they are
   *  kept for one render only. Created by renderSlide, or on first use. */
  lineFaces?: RenderLineFaces;
  /** Canvas fonts built for this render (buildFont), for the font sources and
   *  embedded-font aliases they were built with. Created on first use. */
  fontStrings?: {
    readonly sources: RenderContext['fontSources'];
    readonly aliases: RenderContext['embeddedFontAliases'];
    readonly authored: RenderContext['embeddedFontAuthoredFamilies'];
    readonly fonts: Map<string, string>;
  };
  /** Theme hyperlink colour as a 6-char hex (no leading #), or null. */
  themeHlinkColor?: string | null;
  /**
   * Device-pixel ratio the slide is being drawn at (the `dpr` passed to
   * `ctx.scale(dpr, dpr)` in the top render fn). Threaded so axis-aligned
   * thin line strokes (table grid borders, text underline / strike-through)
   * can apply {@link crispOffset} and render crisp on a DPR=1 display.
   * Always set — `renderSlide` populates it from the real dpr; the in-module
   * default literals use 1. Required so the crisp-line call sites need no
   * `?? 1` fallback (aligns with docx's required `RenderState.dpr`).
   */
  dpr: number;
  /**
   * Contrast-aware default text colour for THIS slide's synthetic SmartArt
   * fallback shape (issue #805), pre-derived by `renderSlide` from the
   * slide-background luminance via {@link smartArtFallbackTextColor}, else the
   * theme default text colour. Null / absent = the hard default. Consumed only by
   * {@link shapeDefaultTextColor} for shapes matching
   * {@link isSmartArtFallbackShape}; every other shape ignores it.
   */
  smartArtFallbackTextColor?: string | null;
  /**
   * Picture-bullet image sources prepared for this render pass. Display-sized
   * bitmap decodes use a resolution-specific core cache key, so synchronous
   * text paint consumes the exact prefetch result rather than peeking only the
   * native-resolution key. The render-pass lease owns bitmap lifetime; Window
   * SVG bullets remain count-bounded HTMLImageElements in the SVG cache.
   */
  pictureBulletImages?: ReadonlyMap<string, SvgImageSource | null>;
  /** Shape blip-fill sources settled before synchronous shape/text painting. */
  shapeFillImages?: ReadonlyMap<string, PreparedShapeFill | null>;
  /**
   * The flat copies a scene3d projection renders (rotation 0, see
   * renderShape) with the picture fill prepared for the authored shape and
   * that shape's orientation. Preparation keys an effect chain by the
   * authored rotation, so the flat copy paints this bitmap instead of looking
   * up its own unrotated key.
   */
  projectedShapeFill?: {
    readonly elements: readonly ShapeElement[];
    readonly prepared: PreparedShapeFill | null | undefined;
    readonly orientation: Readonly<{ rotation: number; flipH: boolean; flipV: boolean }>;
  };
}

/** Information about a rendered text segment for building a transparent selection overlay. */
export interface PptxTextRunInfo {
  /** Paint-order index for distinguishing displayed text containers, including
   * recovery previews. This is not a source-model locator for hit testing. */
  renderElementIndex?: number;
  /** Original slide-model element index. Absent for recovery-preview text,
   * which has no element in the source tree used by hit testing. */
  elementIndex?: number;
  /** Provenance of that rendered element. */
  origin?: import('./types.js').SlideElementOrigin;
  /**
   * Source shape's DrawingML `cNvPr@id`. The identifier is stable and unique
   * within its slide. Absent for parser-synthesized shapes that have no cNvPr.
   */
  shapeId?: string;
  text: string;
  /** X position in CSS px, relative to the shape's top-left corner. */
  inShapeX: number;
  /** Y position (top of line box) in CSS px, relative to the shape's top-left corner. */
  inShapeY: number;
  /** Measured text width in CSS px. */
  w: number;
  /** Line height in CSS px. */
  h: number;
  /** Font size in CSS px. */
  fontSize: number;
  /** CSS `font` shorthand used for canvas drawing (e.g. `"bold 16px Arial"`). */
  font: string;
  /** Shape's left edge in canvas CSS px. */
  shapeX: number;
  /** Shape's top edge in canvas CSS px. */
  shapeY: number;
  /** Shape's width in canvas CSS px. */
  shapeW: number;
  /** Shape's height in canvas CSS px. */
  shapeH: number;
  /** Shape rotation in degrees (clockwise). */
  rotation: number;
  /** Mirror the selection frame horizontally before any text-body rotation. */
  shapeFlipH?: boolean;
  /** Mirror the selection frame vertically before any text-body rotation. */
  shapeFlipV?: boolean;
  /**
   * Zero-based logical grid address when this run belongs to a DrawingML table cell.
   * This is semantic identity only; consumers decide how cell boundaries affect
   * selection, search, or serialization.
   */
  tableCell?: Readonly<{ row: number; column: number }>;
  /** Cell-owned physical x-axis overflow, normalized so an omitted
   * `horzOverflow` is `clip`. Present only for table-cell runs of an effective
   * horizontal body (so never with textBodyRotation); its absence never implies
   * clipping, even with tableCell. shapeX/Y/W/H describe the same cell paint
   * frame. Logical text remains complete, so worker/search consumers clip
   * visible geometry without losing it.
   */
  cellHorzOverflow?: 'clip' | 'overflow';
  /**
   * Additional rotation from a vertical text body (`vert="vert"` → 90,
   * `vert="vert270"` → -90). The CSS overlay must add this to `rotation`.
   */
  textBodyRotation?: number;
  /**
   * Resolved hyperlink target for this run (IX1), classified into the shared
   * {@link HyperlinkTarget} shape. Present only for runs whose `<a:rPr>` carried
   * an `<a:hlinkClick>`; the overlay makes such spans clickable. The glyph
   * drawing (colour + underline) is unaffected — this is metadata for the
   * transparent overlay only.
   */
  hyperlink?: HyperlinkTarget;
}

export type TextRunCallback = (run: PptxTextRunInfo) => void;

/**
 * Convert EMU to canvas pixels.
 * scale = canvasWidthPx / slideWidthEMU  (so that slideWidth EMU == canvasWidth px)
 */
function emuToPx(emu: number, scale: number): number {
  return emu * scale;
}

function rasterTargetOptions(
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

type PlannedRasterOptions = {
  targetWidthPx: number;
  targetHeightPx: number;
  maxRetainedPixels: number;
};

/** Authored effect diagnostics are terminal even at image decode/fallback
 * boundaries. Containing them as a missing image would silently accept only
 * part of a CT_Blip chain. Resource and codec failures keep their own policy. */
/** A fill that carries a CT_Blip chain is strict across its whole
 * preparation: a native failure before the shared effect loader (for example
 * tile-source inspection) is normalized to the same typed effect diagnostic
 * instead of being contained as a missing fill. */
function strictEffectPreparation<T>(
  blip: { readonly blipEffects?: readonly unknown[] | null },
  pending: Promise<T>,
): Promise<T> {
  return blip.blipEffects?.length
    ? pending.catch((error: unknown) => { throw imageEffectError(error); })
    : pending;
}

function isUnsupportedBlipEffectError(error: unknown): boolean {
  return error instanceof OoxmlError && error.code === 'unsupported-image-effect';
}

/** The decode-time pixel transform of a blip: its ordered CT_Blip effects
 *  (with the duotone at its position) when it carries any, otherwise just the
 *  duotone, so a duotone-only or plain picture keeps its existing cache key. */
type BlipHostOrientation = { readonly rotation?: number; readonly flipH?: boolean; readonly flipV?: boolean };

function pixelTransform(blip: BlipHostOrientation & {
  readonly rotWithShape?: boolean;
  readonly duotone?: import('@silurus/ooxml-core').Duotone | null;
  readonly blipEffects?: readonly import('@silurus/ooxml-core').BlipEffect[] | null;
  readonly tile?: unknown;
  readonly dpi?: number;
}, host: BlipHostOrientation = blip): import('@silurus/ooxml-core').Duotone | BlipPixelEffects | undefined {
  if (!blip.blipEffects?.length) return blip.duotone ?? undefined;
  // §20.1.8.58: a tile's physical size is set by the fill DPI, not by the
  // containing shape, so a tiled chain samples the source at that DPI (hosts
  // then pass no shape extent, see tiledEffectExtent).
  const tiledEmuPerPixel = blip.tile
    ? 914400 / (blip.dpi != null && blip.dpi > 0 ? blip.dpi : 96)
    : undefined;
  return { effects: blip.blipEffects, duotone: blip.duotone ?? null,
    // §20.1.8.14: effects belong to the image-fill brush. If its
    // painter counter-rotates the brush, its net host rotation is zero;
    // using the containing shape's rotation here cancels it a second time.
    hostRotation: blip.rotWithShape === false ? 0 : host.rotation, hostFlipH: host.flipH, hostFlipV: host.flipV,
    ...(tiledEmuPerPixel === undefined ? {} : { emuPerPixelX: tiledEmuPerPixel, emuPerPixelY: tiledEmuPerPixel }) };
}

/** Physical extent passed to the shared effect loader: none for a tiled
 * effect chain (sampled at the fill DPI, see pixelTransform), else the frame. */
function tiledEffectExtent(
  fill: { readonly tile?: unknown; readonly blipEffects?: readonly unknown[] | null },
  widthPt: number, heightPt: number,
): { widthPt: number; heightPt: number } {
  return fill.tile && fill.blipEffects?.length ? { widthPt: 0, heightPt: 0 } : { widthPt, heightPt };
}

function imagePlanKey(
  path: string,
  duotone?: import('@silurus/ooxml-core').Duotone | BlipPixelEffects | null,
): string {
  return duotoneCacheKey(path, duotone);
}

function plannedRasterOptions(
  plan: DecodedImageTargetPlan,
  key: string,
): PlannedRasterOptions | undefined {
  const target = plan.targets.get(key);
  return target ? {
    targetWidthPx: target.width,
    targetHeightPx: target.height,
    // A restricted variant key prevents a larger cached zoom level from being
    // substituted into a pass whose aggregate plan charged only this surface.
    maxRetainedPixels: target.maxRetainedPixels,
  } : undefined;
}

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
    push(
      imagePlanKey(background.imagePath, pixelTransform(background)),
      rasterTargetOptions(width, height, dpr, background.srcRect),
      background.imagePath,
      background.mimeType,
      fetchImage,
      1,
    );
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

const hexToRgba = hexToRgbaCore;

/**
 * Paint a run's text-highlight (marker) box behind the glyphs.
 * ECMA-376 §21.1.2.3.4 — `<a:rPr><a:highlight>`. Called before the glyphs are
 * drawn so they (and any underline / strikethrough) sit on top, and before any
 * shadow is set on the context so the box itself isn't shadowed. `width` is the
 * glyph advance computed by the caller (it differs between the normal and
 * tab-stop paths only by the justification stretch added to it). Restore the
 * resolved glyph paint, which may be a CanvasPattern, before the subsequent
 * fillText.
 *
 * With the face's #1610 metrics, the band is the face's measured glyph box
 * (powerpoint-line-metrics.ts) ending at the bottom of the run's 1.2 x size
 * line box: Windows PowerPoint 16.0.20430 #1896 controls (Arial, Times New
 * Roman, Calibri at 48 pt, mixed sizes, lnSpc 150 %). Otherwise the shared
 * `highlightBox` library band applies.
 */
export function paintHighlight(
  ctx: CanvasRenderingContext2D,
  x: number,
  baseline: number,
  width: number,
  fontPx: number,
  highlight: string,
  glyphPaint: string | CanvasGradient | CanvasPattern,
  metric?: PowerPointFaceMetrics,
): void {
  const glyph = metric?.glyph;
  const { top, height } = metric && glyph
    ? (() => {
        const bottom = baseline + 1.2 * fontPx * (1 - metric.share);
        const extent = (glyph.ascent + glyph.descent) * fontPx;
        return { top: bottom - extent, height: extent };
      })()
    : highlightBox(baseline, fontPx);
  ctx.fillStyle = highlight;
  ctx.fillRect(x, top, width, height);
  ctx.fillStyle = glyphPaint;
}

/** Context-aware fill resolver that creates a CanvasGradient for gradient
 * fills and a CanvasPattern for preset pattern fills. */
export function resolveShapeFill(
  fill: Fill | null,
  ctx: CanvasRenderingContext2D,
  x: number, y: number, w: number, h: number,
  shapeRotationDeg = 0,
  patternPtToUserUnits = 4 / 3,
  outline?: import('@silurus/ooxml-core').FillOutline,
  paintBounds?: { x: number; y: number; w: number; h: number },
): string | CanvasGradient | CanvasPattern | null {
  return resolveFillCore(fill, ctx, x, y, w, h, shapeRotationDeg, patternPtToUserUnits, undefined, outline, paintBounds);
}

/** DrawingML underline (§20.1.10.82, §21.1.2.3.9). Horizontal runs use
 * their drawing size; stacked text supplies its column's common size/frame. */
function paintRunUnderline(ctx: CanvasRenderingContext2D, seg: LayoutSegment,
  x: number, baseline: number, width: number, glyphPaint: string | CanvasGradient | CanvasPattern,
  scale: number, dpr: number, drawSizePx = seg.drawSizePx ?? seg.sizePx): void {
  if (seg.underline && !seg.underlineLineNoFill
    && (!seg.noFill || seg.underlineFill || seg.underlineColor || seg.underlineLine?.fill)) {
    // §21.1.2.3.13 uFillTx follows the actual glyph fill (including
    // pattFill), while §21.1.2.3.12 uFill supplies its own fill choice.
    // Office PDF shows a separately chosen underline pattern on the
    // same slide-aligned grid.
    const underlinePaint = seg.underlineFill
      ? resolveFillCore(seg.underlineFill, ctx, x, baseline, width, drawSizePx * DECORATION_LINE_WIDTH_EM,
          0, scale * PT_TO_EMU) ?? 'rgba(0,0,0,0)'
      : seg.underlineLine?.fill
        ? resolveFillCore(seg.underlineLine.fill, ctx, x, baseline, width,
            drawSizePx * DECORATION_LINE_WIDTH_EM, 0, scale * PT_TO_EMU) ?? 'rgba(0,0,0,0)'
        : seg.underlineColor ?? glyphPaint;
    // Library geometry for every face (core text/underline.ts): the face's
    // own post/OS/2 decoration tables are not observable through Canvas.
    drawUnderline(ctx, x, baseline, width, drawSizePx,
      underlinePaint, seg.underlineStyle, dpr,
      seg.underlineLine?.width ? emuToPx(seg.underlineLine.width, scale) : undefined);
  }
}

function paintRunStrike(ctx: CanvasRenderingContext2D, seg: LayoutSegment,
  x: number, baseline: number, width: number, glyphPaint: string | CanvasGradient | CanvasPattern,
  dpr: number): void {
  const drawSizePx = seg.drawSizePx ?? seg.sizePx;
  if (seg.strikethrough && !seg.noFill) {
    // Library geometry for every face: the face's own OS/2 strikeout is not
    // observable through Canvas.
    const lineW = Math.max(1, drawSizePx * DECORATION_LINE_WIDTH_EM);
    ctx.strokeStyle = glyphPaint;
    ctx.lineWidth = lineW;
    ctx.setLineDash([]);
    // Crispness nudge (see crispOffset): the strike is a horizontal stroke;
    // an odd device-pixel width is centered on one device row by snapping its
    // y onto the nearest crisp device position (otherwise it straddles two
    // rows → blurry). Snap each line from its own y.
    // Strike rise and width: core library policy (see text/underline.ts).
    const yMid = baseline - drawSizePx * STRIKE_RISE_EM;
    if (seg.strikeDouble) {
      // Two parallel lines straddling the strike position, 0.9 line widths
      // from it (library policy; ST_TextStrikeType §20.1.10.79 `dblStrike`
      // gives no spacing).
      const offset = lineW * 0.9;
      const yUp = yMid - offset;
      const yDn = yMid + offset;
      ctx.beginPath();
      ctx.moveTo(x, yUp + crispOffset(yUp, lineW, dpr));
      ctx.lineTo(x + width, yUp + crispOffset(yUp, lineW, dpr));
      ctx.moveTo(x, yDn + crispOffset(yDn, lineW, dpr));
      ctx.lineTo(x + width, yDn + crispOffset(yDn, lineW, dpr));
      ctx.stroke();
    } else {
      const sy = yMid + crispOffset(yMid, lineW, dpr);
      ctx.beginPath();
      ctx.moveTo(x, sy);
      ctx.lineTo(x + width, sy);
      ctx.stroke();
    }
  }
}

/** Horizontal text uses the same frame for both decorations. */
function paintRunDecorations(ctx: CanvasRenderingContext2D, seg: LayoutSegment,
  x: number, baseline: number, width: number, glyphPaint: string | CanvasGradient | CanvasPattern,
  scale: number, dpr: number): void {
  paintRunUnderline(ctx, seg, x, baseline, width, glyphPaint, scale, dpr);
  paintRunStrike(ctx, seg, x, baseline, width, glyphPaint, dpr);
}

// ===== Text layout helpers =====

// The run-underline painter `drawUnderline` (ECMA-376 §20.1.10.82
// ST_TextUnderlineType) was hoisted to core (`@silurus/ooxml-core`
// `drawUnderline`) so the docx renderer can share the exact same geometry /
// dash dispatch; it is imported at the top of this file and its behaviour is
// byte-identical to the former local copy.

// ── Math (OMML) rendering ──────────────────────────────────────────────────
// Equations are converted to SVG by MathJax once, cached by their MathNode[]
// reference (stable from parse through render), then drawn as images inline.
// Mirrors the docx renderer's pipeline so the typesetting is identical.
interface MathRender {
  /** The equation rasterized as opaque black glyphs on transparent. */
  raster: RasterizedMathSvg;
  /** baseline-relative extents in em (1em = the equation's font size in px). */
  widthEm: number;
  ascentEm: number;
  descentEm: number;
  /** Per-colour tinted copies (the black `img` recoloured via source-in). */
  tinted: Map<string, CanvasImageSource>;
}
const mathRenders = new WeakMap<MathNode[], MathRender>();
const failedMath = new WeakSet<MathNode[]>();

/** All currently supported text-bearing slide elements, including table cells. */
function* elementTextBodies(element: SlideElement): Generator<TextBody> {
  if (element.type === 'shape' && element.textBody) yield element.textBody;
  else if (element.type === 'table') {
    for (const row of element.rows) for (const cell of row.cells) {
      if (cell.textBody) yield cell.textBody;
    }
  }
}

/** Gather every math run reachable from a slide's shapes and table cells. */
function collectSlideMathRuns(slide: Slide): { nodes: MathNode[]; display: boolean }[] {
  const found: { nodes: MathNode[]; display: boolean }[] = [];
  for (const element of slide.elements) for (const body of elementTextBodies(element)) {
    for (const para of body.paragraphs) for (const run of para.runs) {
      if (run.type === 'math') found.push({ nodes: run.nodes, display: run.display });
    }
  }
  return found;
}

/**
 * Pre-render every equation on the slide to an image (async), so the
 * synchronous layout/draw passes can place them by reading cached extents.
 * Conversion failures retain their authored fallback or a visible diagnostic.
 * An absent optional engine remains an explicit caller opt-out.
 */
export async function prepareSlideMath(slide: Slide, math: MathRenderer): Promise<void> {
  const runs = collectSlideMathRuns(slide);
  if (runs.length === 0) return;
  try { await math.loadMathJax(); }
  catch (error) {
    if (error instanceof OoxmlResourceLimitError || isOoxmlDecodedImageLimitError(error)) throw error;
    for (const r of runs) if (!mathRenders.has(r.nodes)) failedMath.add(r.nodes);
    return;
  }
  for (const r of runs) {
    if (mathRenders.has(r.nodes)) continue;
    try {
      const out = await math.mathMLToSvg(mathToMathML(r.nodes, r.display));
      const raster = await rasterizeMathSvg(out, '#000000');
      failedMath.delete(r.nodes);
      mathRenders.set(r.nodes, {
        raster,
        widthEm: out.widthEm,
        ascentEm: out.ascentEm,
        descentEm: out.descentEm,
        tinted: new Map(),
      });
    } catch (error) {
      // Resource governance is fail-closed; only conversion failures select
      // an authored preview or the unavailable-equation diagnostic.
      if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error)) throw error;
      failedMath.add(r.nodes);
    }
  }
}

/** Reuse the unavailable-content painter for a failed equation with no MCE
 * preview. This is library failure policy, not a substitute Office equation. */
function paintEquation(ctx: CanvasRenderingContext2D, style: LayoutSegment, x: number, y: number) {
  const equation = style.math!;
  const render = equation.unavailable ? undefined : mathRenders.get(equation.nodes);
  const height = equation.ascent + equation.descent;
  if (!(equation.width > 0 && height > 0)) return;
  if (render) ctx.drawImage(cachedTintedMathRaster(render, style.color), x, y, equation.width, height);
  else if (equation.fallbackText) {
    ctx.font = style.font;
    ctx.fillStyle = style.color;
    const baseline = ctx.textBaseline;
    const align = ctx.textAlign;
    ctx.textBaseline = 'top'; ctx.textAlign = 'left';
    ctx.fillText(equation.fallbackText, x, y);
    ctx.textBaseline = baseline; ctx.textAlign = align;
  } else if (equation.unavailable) {
    paintOptionalImagePlaceholder(ctx, 'equation', { x, y, width: equation.width, height });
  }
}

type LayoutSegment = {
  text: string;
  font: string;
  /** Inline DrawingML TAB, classified UAX#9 S during visual ordering (#916). */
  isTab?: true;
  /** PowerPoint's line metrics for this segment's face (see
   * powerPointFaceMetrics); undefined when the face is not resolvable. */
  lineMetric?: PowerPointFaceMetrics;
  /** Metrics of the run's latin face. PowerPoint sizes a line by the run's
   * latin face even when an East Asian segment draws none of its glyphs
   * (#1610 powerpoint-line-supplement-3); null when unresolved. */
  lineMetricLatin?: PowerPointFaceMetrics | null;
  /** The authored face that draws this segment's glyphs (latin, ea, cs or
   * symbol slot after theme resolution). */
  faceFamily?: string;
  /** The run's latin face: it sizes a stacked column even where an East Asian
   * segment draws none of its glyphs, as it sizes a horizontal line (#1610). */
  faceFamilyLatin?: string;
  /** The Canvas font of the run's latin face, whose measured box sizes that
   * stacked column (stacked-text.ts). */
  fontLatin?: string;
  /** The face of an a:br or endParaRPr mark (text ''), kept so the mark can be
   * re-sized to the run it follows (see `layoutParagraph`). */
  markFace?: { family: string; bold: boolean; italic: boolean };
  /** Baseline displacement of this segment under pPr@fontAlgn t / ctr / b,
   * relative to the line's `metricAscent` (powerPointFontAlgnOffset). */
  fontAlgnOffsetPx?: number;
  /** Reading-frame gap resolved against a:tabLst immediately before paint. */
  tabWidthPx?: number;
  sizePx: number;
  /**
   * Actual glyph size used for paint and width measurement. PowerPoint renders
   * any non-zero DrawingML baseline run at about 65% of its authored size while
   * retaining `sizePx` for line height and baseline displacement.
   */
  drawSizePx?: number;
  color: string;
  patternFill?: Extract<Fill, { fillType: 'pattern' }>;
  gradientFill?: Extract<Fill, { fillType: 'gradient' }>;
  noFill?: boolean;
  underline: boolean;
  /** OOXML rPr @u value when not the default "sng": "dbl"/"dotted"/"wavy"/etc. */
  underlineStyle?: string;
  /** rgba() colour for the underline when uFill overrides the text colour. */
  underlineColor?: string;
  /** Explicit rPr > uFill; otherwise the underline follows the glyph paint. */
  underlineFill?: Fill;
  underlineLine?: import('@silurus/ooxml-core').TextOutline;
  underlineLineNoFill?: boolean;
  strikethrough: boolean;
  /** Two parallel strike lines (rPr strike="dblStrike"). */
  strikeDouble?: boolean;
  /** Extra inter-character spacing in px (already scaled). */
  letterSpacingPx?: number;
  /** Internal identity of the authored run; keeps rPr@spc within that run. */
  sourceRunId?: number;
  /** Cascaded `rPr@lang` of the authored run; selects kinsoku across seams. */
  lang?: string;
  /** Spacing boundary before this segment when one authored run changed font. */
  leadingLetterSpacingPx?: number;
  baseline?: number;
  /** Run-level glyph drop shadow (rPr > effectLst > outerShdw). */
  shadow?: import('@silurus/ooxml-core').Shadow;
  /** Run-level mirrored glyph reflection (rPr > effectLst > reflection). */
  reflection?: import('@silurus/ooxml-core').Reflection;
  /** Run-level glyph outline (rPr > a:ln). Width in EMU; renderer scales. */
  outline?: import('@silurus/ooxml-core').TextOutline;
  /**
   * Run-level text highlight (rPr > a:highlight, ECMA-376 §21.1.2.3.4) as an
   * rgba() string. Renderer fills a background box behind the glyphs.
   */
  highlight?: string;
  /**
   * Resolved hyperlink target for this segment's run (IX1). Carried so the
   * onTextRun callback can attach it to the overlay span. Does not affect glyph
   * drawing (colour + underline already handled via `color`/`underline`).
   */
  hyperlink?: HyperlinkTarget;
  /**
   * Present when this segment is an OMML equation drawn as an image instead of
   * text (`text` is then ""). Box metrics are in px at the current scale.
   */
  math?: {
    nodes: MathNode[];
    display: boolean;
    width: number;
    ascent: number;
    descent: number;
    fallbackText?: string;
    unavailable?: boolean;
  };
};

type GlyphGradientFrame = { x: number; y: number; w: number; h: number };

type TextPaint = string | CanvasGradient | CanvasPattern;

/** Resolve a run once per destination canvas. Effects and decorations consume
 * this same paint; a reflection's auxiliary canvas resolves the same source
 * again inside its inherited slide coordinate scope. */
function resolveSegmentTextPaint(
  ctx: CanvasRenderingContext2D,
  seg: LayoutSegment,
  x: number,
  baseline: number,
  scale: number,
  frame?: GlyphGradientFrame,
  paintBounds?: GlyphGradientFrame,
): TextPaint {
  if (seg.gradientFill) {
    // ECMA-376 §20.1.8.33 gradFill and §21.1.2.3.9 rPr fills.
    // PowerPoint control export: the glyph ramp rotates with the text for
    // either rotWithShape value. Native Canvas ramps clamp outside the frame
    // where Office mirrors the ramp.
    if (!frame) return 'transparent';
    return resolveFillCore(seg.gradientFill, ctx, frame.x, frame.y,
      frame.w, frame.h, 0, scale * PT_TO_EMU, undefined, undefined, paintBounds) ?? 'transparent';
  }
  return seg.patternFill
    ? resolveFillCore(seg.patternFill, ctx, x, baseline, 0, 0, 0, scale * PT_TO_EMU) ?? seg.color
    : seg.color;
}

/** Colour a glyph mask in the line/warp frame. Canvas applies the draw-time
 * transform to gradient coordinates, so using the ramp inside each glyph's
 * rotation or strip shear would move it with that glyph. */
function colorGlyphMask(
  ctx: CanvasRenderingContext2D,
  w: number, h: number,
  paint: TextPaint,
): void {
  const bounds = transformedEffectBounds(ctx.getTransform().inverse(), 0, 0, w, h);
  ctx.globalCompositeOperation = 'source-in';
  ctx.fillStyle = paint;
  ctx.fillRect(bounds.x, bounds.y, bounds.w, bounds.h);
}

function paintTransformedGradientText(
  ctx: CanvasRenderingContext2D,
  paintMask: (target: CanvasRenderingContext2D) => void,
  paint: TextPaint,
  toFrame?: (target: CanvasRenderingContext2D) => void,
): void {
  const base = ctx.getTransform?.();
  const drawDirect = () => {
    // Hosts without scratch-canvas support still paint the ramp, with the
    // per-glyph transform applied to it along with the ink.
    ctx.save();
    ctx.fillStyle = ctx.strokeStyle = paint;
    paintMask(ctx);
    ctx.restore();
  };
  if (!base || typeof base.inverse !== 'function') {
    drawDirect();
    return;
  }
  const draw = (target: CanvasRenderingContext2D, transform: DOMMatrix) => {
    target.setTransform(transform);
    target.font = ctx.font;
    target.textAlign = ctx.textAlign;
    target.textBaseline = ctx.textBaseline;
    target.direction = ctx.direction;
    target.lineWidth = ctx.lineWidth;
    target.lineJoin = ctx.lineJoin;
    target.miterLimit = ctx.miterLimit;
    paintMask(target);
  };
  const ink = measurePaintBounds(ctx, target => draw(target, base));
  if (!ink) {
    drawDirect();
    return;
  }
  const x = Math.floor(ink.x) - 1;
  const y = Math.floor(ink.y) - 1;
  const w = Math.ceil(ink.x + ink.w) + 1 - x;
  const h = Math.ceil(ink.y + ink.h) + 1 - y;
  const canvas = w <= MAX_CANVAS_DIMENSION && h <= MAX_CANVAS_DIMENSION && w * h <= MAX_CANVAS_AREA
    ? createAuxCanvas(w, h) : null;
  const mask = canvas?.getContext('2d') as CanvasRenderingContext2D | null;
  if (!canvas || !mask) {
    drawDirect();
    return;
  }
  const shifted = base.translate(0, 0);
  shifted.e -= x;
  shifted.f -= y;
  draw(mask, shifted);
  mask.setTransform(shifted);
  toFrame?.(mask);
  colorGlyphMask(mask, w, h, paint);
  ctx.save();
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.drawImage(canvas, x, y);
  ctx.restore();
}

interface LayoutLine {
  segments: LayoutSegment[];
  /** ECMA-376 §21.1.2.2.1 — this line is terminated by a MANUAL line break
   *  (`<a:br>`). In a `just` paragraph it is the end of a logical line and is
   *  left-aligned, not stretched — like the paragraph's last line (§20.1.10.59).
   *  `dist`/`thaiDist` still fill every line, including these. */
  endsWithBreak?: boolean;
  /** The a:br / endParaRPr marks that size this line with text (see
   * `followingMark`). They take part in the line metrics only: they draw
   * nothing and are not layout pieces. */
  metricMarks?: LayoutSegment[];
}

/**
 * Resolve OOXML theme font references (e.g. "+mn-ea", "+mj-lt") to CSS-safe font names.
 * Canvas will silently ignore an invalid CSS font string, keeping whatever font was set before —
 * leading to wrong text size. Map theme references to generic families as a safe fallback.
 */
function normalizeFontFamily(family: string | null, rc: RenderContext): string {
  const isolated = (name: string): string =>
    rc.embeddedFontAliases?.get(name.trim().toLowerCase()) ?? name;
  if (!family) return isolated(rc.themeMinorFont ?? 'sans-serif');
  if (family.startsWith('+')) {
    // +mn-lt = minor Latin, +mj-lt = major Latin, +mn-ea = minor East Asian, +mj-ea = major East Asian
    if (family === '+mj-lt' || family === '+mj-ea' || family === '+mj-cs') {
      return isolated(rc.themeMajorFont ?? 'sans-serif');
    }
    // +mn-lt, +mn-ea, +mn-cs, or any other + prefix → minor font
    return isolated(rc.themeMinorFont ?? 'sans-serif');
  }
  // OOXML typeface sometimes appends ",<generic>" hint (e.g. "Wingdings,Sans-Serif").
  // Strip it so the CSS font name resolves to the actual named font.
  const primary = family.split(',')[0].trim();
  if (!primary) return rc.themeMinorFont ?? 'sans-serif';
  return isolated(primary);
}

/** CSS generic font families — must NOT be quoted in a canvas font string. */
const CSS_GENERIC_FAMILIES = new Set([
  'serif', 'sans-serif', 'monospace', 'cursive', 'fantasy', 'system-ui',
]);

export { runTextFontData, type PptxTextFontData } from './run-font-data.js';

/** CSS generic for a face from its recorded data (core font-class.ts). */
function genericFallback(data: PptxTextFontData | undefined): string {
  return cssGenericFamily(genericClassFromFontData(data
    ? { pitchFamily: parseFontDataByte(data.pitchFamily), panose: data.panose }
    : undefined));
}

/** Lower-cased authored family → the family a font source served for it
 *  (`LoadedFontSources.substitutions`: only substitutions with a loaded face). */
export type LoadedFontSubstitutions = ReadonlyMap<string, { readonly family: string; readonly script?: FontSubstituteScript }>;

/** The parts of a font-source snapshot (core `LoadedFontSources`) PPTX
 *  stacks read: substitutions, and served family → its private family
 *  (core `scopeServedFontFamilies`). */
export interface PptxLoadedFontSources {
  readonly substitutions: LoadedFontSubstitutions;
  readonly families: ReadonlyMap<string, string>;
}

/**
 * Build the CSS font-family LIST for a (already-normalized, non-generic) face:
 * named face + loaded substitute + script Noto fallbacks +
 * inferred generic. The script fallbacks are:
 *
 * - Arabic runs: matching-class Arabic Notos enter only that run's stack.
 * - CJK faces (Noto KR/SC/TC/JP, ordered by the document's CJK language so
 *   shared Han glyphs take the right shapes — see core/fonts/scripts.ts).
 * - Non-CJK scripts (Cyrillic via Noto Sans/Serif, Thai, Devanagari, Hebrew)
 *   appended unconditionally — no Han collision, browser picks per glyph.
 *
 * Exported for unit testing the fallback ordering.
 */
/** The family a font source served for `authoredFamily` that joins the stack
 * of `text` (cssFontStack), when its face loaded and its script scope covers
 * the text. */
function loadedSubstitute(
  authoredFamily: string,
  text: string,
  substitutions: LoadedFontSubstitutions | undefined,
): string | undefined {
  const loaded = substitutions?.get(fontFamilyKey(authoredFamily));
  return loaded && substituteEntryCoversText(loaded, text, 'any') ? loaded.family : undefined;
}

export function cssFontStack(
  normalized: string,
  authoredFamily = normalized,
  fallback?: CjkLang,
  text = '',
  substitutions?: LoadedFontSubstitutions,
  fontData?: PptxTextFontData,
): string {
  const generic = genericFallback(fontData);
  const arabicText = containsArabicFallbackText(text);
  // A family a font source served for the authored family (Calibri → Carlito,
  // a native Noto CJK name → its distribution name, …) enters the stack only
  // when its face actually loaded (design §3.6: data from loaded faces, no
  // vendor table); the authored family stays first, so an installed authored
  // face still wins. Script-scoped visual substitutes (core
  // substitute-script.ts) join only a run that contains their script: a CSS
  // stack cannot split a run.
  const sub = loadedSubstitute(authoredFamily, text, substitutions);
  // Arabic fallbacks join only runs that contain Arabic text. A face whose
  // recorded charset is Arabic (0xB2), and only such a face, leads with them,
  // so the run's Latin/digits stay with the Arabic fallback.
  const variant: 'sans' | 'serif' = generic === 'serif' ? 'serif' : 'sans';
  const authoredCjk = cjkLangFromCharset(parseFontDataByte(fontData?.charset));
  const [latin, ...otherScripts] = nonCjkFallbackGroups(variant);
  const arabic: ScriptFallbackGroup[] = arabicText ? [arabicFallbackGroup(generic === 'serif')] : [];
  // Only the families that may draw the face's own text precede the generic:
  // its substitute, then the Arabic Notos of an Arabic face, the CJK chain of
  // a CJK face, or the Latin Noto. Every other script's fallback follows the
  // generic, and fallbackFamilyList moves those of the scripts this run
  // holds ahead of it again, so a host's script face never draws or sizes a
  // Latin run while a script run still reaches the library face first.
  let lead: readonly string[];
  let after: ScriptFallbackGroup[];
  if (arabicText && isArabicCharset(parseFontDataByte(fontData?.charset))) {
    lead = arabic[0]!.families;
    after = fallback ? [{ script: 'cjk', families: cjkFallbackChain(fallback, 'sans') }] : [];
  } else {
    const cjk = authoredCjk ?? fallback;
    const cjkFamilies = cjk ? cjkFallbackChain(cjk, variant).filter((name) => name !== sub) : [];
    const cjkGroup: ScriptFallbackGroup = { script: 'cjk', families: cjkFamilies };
    lead = authoredCjk ? cjkFamilies : latin!.families;
    after = authoredCjk ? [latin!, ...otherScripts, ...arabic] : [...otherScripts, cjkGroup, ...arabic];
  }
  return fallbackFamilyList(
    { lead: [normalized, ...(sub ? [sub] : []), ...lead], generic, after },
    fallbackScriptsOf(text),
  );
}


/**
 * Stable string key for a {@link HyperlinkTarget} so adjacent same-format runs
 * that carry the SAME link still merge into one segment (classification mints a
 * fresh object per run, so identity comparison would over-split). `undefined`
 * (no link) and any two links with the same kind + destination compare equal.
 */
function hyperlinkKey(t: HyperlinkTarget | undefined): string {
  if (!t) return '';
  return t.kind === 'external' ? `e:${t.url}` : `i:${t.ref}`;
}

/**
 * Map weight words in a face name to the OpenType OS/2.usWeightClass name
 * classes: https://learn.microsoft.com/en-us/typography/opentype/spec/os2#usweightclass
 * This name-based substitution policy reads no font data: a named
 * weight can be a separate RIBBI family whose regular face is recorded as 400
 * (e.g. Franklin Gothic Medium), which loses the design weight on substitution.
 * Names without a weight word keep the run's regular/bold selection; explicit
 * run bold takes precedence in buildFont. Never tune for a substitute's stroke.
 */
function namedFaceWeight(family: string): number | null {
  const name = family.toLowerCase();
  if (/\bthin\b/.test(name)) return 100;
  if (/\b(extra[- ]?light|ultra[- ]?light)\b/.test(name)) return 200;
  if (/\blight\b/.test(name)) return 300;
  if (/\b(black|heavy)\b/.test(name)) return 900;
  if (/\b(extra[- ]?bold|ultra[- ]?bold)\b/.test(name)) return 800;
  if (/\b(semi[- ]?bold|demi[- ]?bold)\b/.test(name)) return 600;
  if (/\bbold\b/.test(name)) return 700;
  if (/\bmedium\b/.test(name)) return 500;
  if (/\b(normal|regular)\b/.test(name)) return 400;
  return null;
}

/**
 * Paint one text segment's DrawingML reflection in a bbox-sized device-pixel
 * surface. Shape/picture reflections deliberately use the full-canvas core
 * helper for long-standing VRT stability, but doing that once per text segment
 * would allocate a slide-sized canvas for every reflected run. Text reflection
 * is new, so keep its working set proportional to the glyph bounds.
 *
 * The callback paints in absolute device coordinates after the crop offset has
 * been folded into its transform. The final mirror is therefore composited at
 * identity, exactly like the shape effect pipeline.
 */
function applyTextRunReflection(
  liveCtx: CanvasRenderingContext2D,
  paintText: (ctx: CanvasRenderingContext2D) => void,
  bbox: { x: number; y: number; w: number; h: number },
  reflection: import('@silurus/ooxml-core').Reflection,
  effectScale: number,
  liveTransform: DOMMatrix,
  deviceW: number,
  deviceH: number,
): void {
  const blur = Math.max(0, reflection.blur * effectScale);
  const margin = Math.ceil(blur * 3) + 2;
  const cropX = Math.max(0, Math.floor(bbox.x - margin));
  const cropY = Math.max(0, Math.floor(bbox.y - margin));
  const cropRight = Math.min(deviceW, Math.ceil(bbox.x + bbox.w + margin));
  const cropBottom = Math.min(deviceH, Math.ceil(bbox.y + bbox.h + margin));
  const cropW = Math.max(1, cropRight - cropX);
  const cropH = Math.max(1, cropBottom - cropY);
  const source = createAuxCanvas(cropW, cropH);
  const sourceCtx = source?.getContext('2d') as CanvasRenderingContext2D | null;
  if (!source || !sourceCtx) return;

  sourceCtx.save();
  sourceCtx.setTransform(
    liveTransform.a,
    liveTransform.b,
    liveTransform.c,
    liveTransform.d,
    liveTransform.e - cropX,
    liveTransform.f - cropY,
  );
  // The reflection source is cropped in device space. Carry the slide pattern
  // frame into that crop so a patterned glyph keeps its original tile phase.
  withInheritedPatternScope(liveCtx, sourceCtx, () => paintText(sourceCtx), { x: cropX, y: cropY });
  sourceCtx.restore();

  const localTop = bbox.y - cropY;
  const localBottom = localTop + bbox.h;
  let aux = source;
  let auxCtx = sourceCtx;
  if (blur > 0) {
    const progressive = createAuxCanvas(cropW, cropH);
    const progressiveCtx = progressive?.getContext('2d') as CanvasRenderingContext2D | null;
    if (progressive && progressiveCtx) {
      aux = progressive;
      auxCtx = progressiveCtx;
    }
  }
  if (aux !== source) {
    paintDistanceAwareReflectionBlur(
      auxCtx,
      source,
      { x: bbox.x - cropX, y: localTop, w: bbox.w, h: bbox.h },
      blur,
      cropW,
    );
  }
  const stPos = Math.max(0, Math.min(1, reflection.stPos));
  const endPos = Math.max(0, Math.min(1, reflection.endPos));
  // Chromium's OffscreenCanvas clears the destination for a gradient-filled
  // `destination-in` pass (the equivalent HTMLCanvas path works), making
  // worker-rendered reflections disappear. This surface contains only freshly
  // rasterized text, so it is origin-clean: apply the alpha ramp directly to
  // its pixel alpha. The work is bounded to the cropped glyph box, not the
  // entire slide.
  const span = Math.max(1, localBottom - localTop);
  try {
    const pixels = auxCtx.getImageData(0, 0, cropW, cropH);
    for (let row = 0; row < cropH; row++) {
      const position = Math.max(0, Math.min(1, (localBottom - (row + 0.5)) / span));
      let alpha: number;
      if (position <= stPos) alpha = reflection.stA;
      else if (position >= endPos || endPos <= stPos) alpha = reflection.endA;
      else {
        const t = (position - stPos) / (endPos - stPos);
        alpha = reflection.stA + (reflection.endA - reflection.stA) * t;
      }
      const factor = Math.max(0, Math.min(1, alpha));
      for (let offset = row * cropW * 4 + 3; offset < (row + 1) * cropW * 4; offset += 4) {
        pixels.data[offset] = Math.round(pixels.data[offset] * factor);
      }
    }
    auxCtx.putImageData(pixels, 0, 0);
  } catch {
    // Text surfaces should remain origin-clean. If a host canvas implementation
    // cannot expose pixels, keep a uniformly faded reflection instead of
    // dropping the authored effect entirely.
    auxCtx.save();
    auxCtx.globalCompositeOperation = 'destination-in';
    auxCtx.fillStyle = `rgba(0,0,0,${Math.max(0, Math.min(1, reflection.stA))})`;
    auxCtx.fillRect(0, 0, cropW, cropH);
    auxCtx.restore();
  }

  const dist = reflection.dist * effectScale;
  const dirRad = (reflection.dir * Math.PI) / 180;
  const bottom = bbox.y + bbox.h;
  liveCtx.save();
  liveCtx.setTransform(1, 0, 0, 1, 0, 0);
  liveCtx.translate(
    bbox.x + Math.cos(dirRad) * dist,
    bottom + Math.sin(dirRad) * dist,
  );
  liveCtx.scale(reflection.sx, reflection.sy);
  liveCtx.translate(-bbox.x, -bottom);
  liveCtx.drawImage(aux as CanvasImageSource, cropX, cropY);
  liveCtx.restore();
}

const FONT_STRING_LIMIT = 4096;

/**
 * The Canvas font of a run (composeFont), kept for one render. A run's text
 * enters the font only through the scripts it holds and whether a
 * script-scoped served substitute covers it, so runs that agree on those share
 * one entry: a paragraph of many short runs builds each distinct stack once,
 * not once per run (stacked-text.test.ts, 80,000 one-mark runs).
 */
export function buildFont(
  bold: boolean,
  italic: boolean,
  sizePx: number,
  family: string,
  rc: RenderContext,
  text = '',
  fontData?: PptxTextFontData,
): string {
  // The entries hold for one set of font sources and embedded-font aliases:
  // a context that carries other ones (replaced, or a spread copy) starts
  // over. A derived context (`{ ...rc, cjkFallback }`) shares the entries, so
  // the scalar context fields composeFont reads join the key.
  let store = rc.fontStrings;
  if (!store || store.sources !== rc.fontSources || store.aliases !== rc.embeddedFontAliases
    || store.authored !== rc.embeddedFontAuthoredFamilies) {
    store = {
      sources: rc.fontSources,
      aliases: rc.embeddedFontAliases,
      authored: rc.embeddedFontAuthoredFamilies,
      fonts: new Map(),
    };
    rc.fontStrings = store;
  }
  const normalized = normalizeFontFamily(family, rc);
  // A generic family's font is cheaper to compose than to look up.
  if (CSS_GENERIC_FAMILIES.has(normalized)) return composeFont(bold, italic, sizePx, family, rc, text, fontData);
  const substitute = rc.fontSources?.substitutions.get(fontFamilyKey(authoredFamilyOf(normalized, rc)));
  // JSON keeps null apart from '' and every string whole; the size is keyed
  // as the font prints it (JSON would turn every non-finite size into null).
  const key = JSON.stringify([
    rc.cjkFallback ?? null, rc.themeMajorFont ?? null, rc.themeMinorFont ?? null,
    bold, italic, String(sizePx), family,
    fontData?.charset ?? null, fontData?.pitchFamily ?? null, fontData?.panose ?? null,
    containsCjkScript(text), containsArabicFallbackText(text), fallbackScriptsOf(text),
    substitute && substituteEntryCoversText(substitute, text, 'any') ? substitute.family : null,
  ]);
  const cached = store.fonts.get(key);
  if (cached !== undefined) return cached;
  const font = composeFont(bold, italic, sizePx, family, rc, text, fontData);
  if (store.fonts.size >= FONT_STRING_LIMIT) store.fonts.clear();
  store.fonts.set(key, font);
  return font;
}

function composeFont(
  bold: boolean,
  italic: boolean,
  sizePx: number,
  family: string,
  rc: RenderContext,
  text: string,
  fontData?: PptxTextFontData,
): string {
  const style  = italic ? 'italic ' : '';
  const normalized = normalizeFontFamily(family, rc);
  const authoredFamily = authoredFamilyOf(normalized, rc);
  const inferredWeight = namedFaceWeight(authoredFamily);
  const weight = bold ? 'bold ' : inferredWeight ? `${inferredWeight} ` : '';
  // Shared Han takes the presentation's CJK fallback (resolved from its text
  // scripts and the viewer language), never a language read from a face name.
  const fallback = containsCjkScript(text) ? rc.cjkFallback ?? undefined : undefined;
  if (CSS_GENERIC_FAMILIES.has(normalized)) {
    // A generic family (an authored one, or the DrawingML hard default when
    // every font slot is empty, text.rs HARD_DEFAULT_LATIN_FACE) paints its
    // Latin text with the host's generic face, and takes the library fallback
    // groups of its class after it: each script's group (and the CJK chain)
    // moves ahead of the generic only for text of its script, so none of them
    // becomes the first available face that draws the Latin text and sizes
    // the line box. Text with a CJK chain keeps the class's Latin face ahead
    // of the generic instead, so a host's CJK generic never draws its Latin.
    // Library fallback families only; no named platform face. A monospace
    // generic has no non-CJK library groups.
    const variant = normalized === 'serif' ? 'serif' : 'sans';
    const [latin, ...otherScripts] = normalized === 'monospace' ? [] : nonCjkFallbackGroups(variant);
    const cjk = fallback ? cjkFallbackChain(fallback, variant) : [];
    const latinLeads = latin !== undefined && cjk.length > 0;
    const after: ScriptFallbackGroup[] = [
      ...(latin && !latinLeads ? [latin] : []),
      ...otherScripts,
      ...(cjk.length ? [{ script: 'cjk' as const, families: cjk }] : []),
      ...(latin && containsArabicFallbackText(text) ? [arabicFallbackGroup(variant === 'serif')] : []),
    ];
    const list = after.length || latinLeads
      ? fallbackFamilyList({ lead: latinLeads ? latin.families : [], generic: normalized, after }, fallbackScriptsOf(text))
      : normalized;
    return `${style}${weight}${sizePx}px ${scopeServedFontFamilies(list, rc.fontSources?.families)}`;
  }
  const stack = cssFontStack(
    normalized, authoredFamily, fallback, text,
    rc.fontSources?.substitutions, fontData,
  );
  // Served faces are registered under this presentation's private families
  // (core source-session.ts): every family of the stack a source served is
  // preceded by its private family, so measurement and painting select this
  // presentation's faces and never another document's.
  return `${style}${weight}${sizePx}px ${scopeServedFontFamilies(stack, rc.fontSources?.families)}`;
}

/** Per-render line-metric caches (RenderContext.lineFaces). */
interface RenderLineFaces {
  readonly owners: Map<string, OwningFamily | null>;
  readonly metrics: PowerPointFaceMetricsCache;
}

const OWNING_FACE_LIMIT = 4096;

function renderLineFaces(rc: RenderContext): RenderLineFaces {
  rc.lineFaces ??= { owners: new Map(), metrics: new Map() };
  return rc.lineFaces;
}

function owningFace(
  ctx: CanvasFontBoxProbeContext,
  font: string,
  text: string,
  rc: RenderContext,
): OwningFamily | null | undefined {
  const entries = renderLineFaces(rc).owners;
  const key = `${font}\0${text}`;
  const cached = entries.get(key);
  if (cached !== undefined) return cached;
  const owner = fontFamilyOwningText(ctx, font, text);
  // An unjudged realm (sentinels not loaded yet) is asked again next time.
  if (owner !== undefined) {
    if (entries.size >= OWNING_FACE_LIMIT) entries.clear();
    entries.set(key, owner);
  }
  return owner;
}

/** A one-family Canvas font re-sized to the face-metrics probe size. */
function atProbeSize(font: string): string {
  return font.replace(/\d*\.?\d+px(?=\s)/u, `${FACE_METRICS_PROBE_PX}px`);
}

/**
 * The PowerPoint line metrics of a run's text (powerPointFaceMetrics): the
 * Canvas font box of the face that paints `text` in the stack buildFont
 * selects for it (script fallbacks, served substitutes, deck-embedded
 * aliases), proven with the route sentinels (core fontFamilyOwningText). An
 * empty text (a break or end mark) asks which face paints a space: the first
 * face of the stack the realm has. A generic entry can own the text too:
 * the hard default uses one, and discarding its measured ascent share
 * changes the baseline even with unchanged a:spcPct (§21.1.2.2.11).
 * Unattributed browser fallback keeps the ordinary line model. A realm that cannot judge ownership measures
 * only a face proven to paint the authored family itself (a deck-embedded
 * face, or an authored family installed on this host).
 *
 * `fontData` is the slot's DrawingML record of the AUTHORED face
 * (run-font-data.ts); its charset gives the #1604 Far East class (core
 * far-east-class.ts), only when that face paints.
 */
function lineMetricFor(
  family: string,
  bold: boolean,
  italic: boolean,
  rc: RenderContext,
  ctx: CanvasFontBoxProbeContext | undefined,
  fontData?: PptxTextFontData,
  text = '',
  paintFont?: string,
): PowerPointFaceMetrics | undefined {
  if (!ctx) return undefined;
  const farEast = farEastFaceClass({ charset: parseFontDataByte(fontData?.charset) });
  // Ownership does not depend on the size; the box is read at the probe size.
  const font = paintFont ?? buildFont(bold, italic, FACE_METRICS_PROBE_PX, family, rc, text, fontData);
  const owner = owningFace(ctx, font, text || ' ', rc);
  const cache = renderLineFaces(rc).metrics;
  if (owner !== undefined) {
    if (!owner) return undefined;
    // A served or embedded alias identifies the same face. A generic or
    // substitute owns its measured box but has no claim to this charset.
    const key = fontFamilyKey(normalizeFontFamily(family, rc));
    const ownerFarEast = farEast && !owner.generic
      && (fontFamilyKey(owner.family) === key || owner.family === rc.fontSources?.families.get(key));
    return powerPointFaceMetrics(ctx, atProbeSize(owner.font), ownerFarEast, cache);
  }
  if (CSS_GENERIC_FAMILIES.has(family)) return undefined;
  const normalized = normalizeFontFamily(family, rc);
  const embedded = rc.embeddedFontAuthoredFamilies?.has(normalized) === true;
  if (!embedded && !familyInstalled(authoredFamilyOf(normalized, rc), rc)) return undefined;
  return powerPointFaceMetrics(ctx, buildFont(bold, italic, FACE_METRICS_PROBE_PX, family, rc, ''), farEast, cache);
}

/**
 * Symbol-encoded text (core symbol-font.ts; ECMA-376 §21.1.2.3.10 `a:sym`,
 * §21.1.2.3.7 `a:latin`, §21.1.2.4.3 `a:buFont`) as this render paints it
 * when kept: `keptFont` is the Canvas font the kept text is drawn with, and
 * the core oracle asks this render's painting context which codes that very
 * font draws itself (core symbol-face.ts). `bare`: `text` is one bare code
 * 0x20..0xFF of a Latin symbol face; it is left alone when the font could
 * not be judged, as in 0.89.
 */
function symbolFaceSegments(
  text: string,
  family: string,
  bold: boolean,
  italic: boolean,
  rc: RenderContext,
  keptFont: string,
  bare = false,
): SymbolTextSegment[] {
  const authoredFamily = authoredFamilyOf(family, rc);
  if (!rc.symbolFaces) return bare ? [{ text, mapped: false }] : symbolTextToUnicodeSegments(text, authoredFamily);
  if (bare && rc.symbolFaces.draws(text, keptFont) === undefined) return [{ text, mapped: false }];
  // Converted text paints in the generic sans-serif stack (paragraphInputRuns,
  // paragraphBullet); its colour proof is made in that stack.
  return rc.symbolFaces.segments(text, authoredFamily, keptFont,
    (converted) => buildFont(bold, italic, 32, 'sans-serif', rc, converted));
}

/** The authored family behind a normalized one (an embedded alias). */
function authoredFamilyOf(family: string, rc: RenderContext): string {
  return rc.embeddedFontAuthoredFamilies?.get(family) ?? family;
}

/** Whether an installed face of the family paints the authored name
 * (office-family-presence.ts): CSS font matching then paints that installed
 * family, synthesizing weight/style. */
function familyInstalled(family: string, rc: RenderContext): boolean {
  return rc.officeInstalledFamilies?.includes(normalizeLocalFontMetricFamily(family)) === true;
}

/**
 * Lay out a paragraph into display lines.
 * Handles:
 *  - Explicit line breaks (TextRun type='break')
 *  - Space-based word wrap (Latin text)
 *  - Character-level wrap fallback for CJK / words wider than container
 *  - Tab stops (right-aligned and left-aligned)
 *
 * @param marLPx  Paragraph left margin in canvas px (used for tab stop position calculation)
 */
/** True when the paragraph carries a leading marker (char / autoNum / picture
 *  bullet) that occupies the hanging gutter. A picture (`blip`) bullet lives on
 *  the PPTX-widened {@link Bullet}, so narrow via {@link asBullet} rather than
 *  comparing the raw union member. */
function paragraphHasBullet(para: Paragraph): boolean {
  return (
    para.bullet.type === 'char' ||
    para.bullet.type === 'autoNum' ||
    asBullet(para.bullet).type === 'blip'
  );
}

/** Authored picture-bullet height before Canvas scale and normAutofit shrink.
 * Shared by preload and text layout so their cache target cannot drift from the
 * marker geometry. ECMA-376 §21.1.2.4.10 absolute size wins over §21.1.2.4.9
 * percentage; with neither, §21.1.2.4.13 inherits the first run/default size. */
function pictureBulletSizePt(
  body: TextBody,
  para: Paragraph,
  bullet: BlipBullet,
): number {
  let firstRunSizePt: number | null = null;
  for (const run of para.runs) {
    if (run.type === 'text' && run.fontSize != null) {
      firstRunSizePt = run.fontSize;
      break;
    }
  }
  const baseSizePt = firstRunSizePt ?? para.defFontSize ?? body.defaultFontSize ?? 18;
  return bullet.sizePts != null
    ? bullet.sizePts
    : baseSizePt * ((bullet.sizePct ?? 100) / 100);
}

/** First-line indent (ECMA-376 §21.1.2.2.7 `a:pPr@indent`) resolved to the px
 *  amount the FIRST line's TEXT is shifted right / narrowed by. A positive indent
 *  on a non-bullet paragraph narrows the first line and shifts its start right;
 *  a negative indent extends that line left of marL. Only a BULLETED paragraph
 *  resolves to 0: `indent` is the marker's hanging gutter, positioned separately
 *  (`bulletX = textX + raw indentPx`), not a change to the text's wrap width.
 *  Shared by the spAutoFit measurement ({@link naturalWidthExceedsBbox}), the
 *  wrap budget ({@link layoutParagraph}) and the draw-side `textXOffset`, so the
 *  three paths can never disagree. */
function firstLineIndentPxFor(hasBullet: boolean, indentPx: number): number {
  return hasBullet ? 0 : indentPx;
}

// The core predicate covers the RTL cs axis. DrawingML also routes Indic and
// Southeast Asian shaping scripts through a:cs when that font slot is present.
const INDIC_CS_GLYPH_RE = /[\p{Script=Devanagari}\p{Script=Thai}\p{Script=Bengali}\p{Script=Tamil}\p{Script=Telugu}\p{Script=Kannada}\p{Script=Malayalam}\p{Script=Gujarati}\p{Script=Gurmukhi}\p{Script=Oriya}\p{Script=Sinhala}\p{Script=Khmer}\p{Script=Lao}\p{Script=Myanmar}\p{Script=Tibetan}]/u;
/** LibreOffice editeng `constScaleLevels` (font scale, Y spacing scale). */
const LIBREOFFICE_SHRINK_LEVELS: readonly (readonly [number, number])[] = [
  [1.0, 0.9], [0.925, 0.9], [0.85, 0.9], [0.85, 0.8], [0.775, 0.8], [0.7, 0.8],
  [0.625, 0.8], [0.55, 0.8], [0.475, 0.8], [0.4, 0.8], [0.325, 0.8], [0.25, 0.8],
];

/** Whether a laid-out line's advance exceeds its text width (a non-wrapping
 * body's line; the first-line indent shift included). */
function lineOverflowsWidth(
  ctx: CanvasRenderingContext2D,
  entry: { line: LayoutLine; textMaxW: number; textXOffset: number },
): boolean {
  let width = entry.textXOffset;
  for (const seg of entry.line.segments) {
    if (seg.isTab) {
      width += seg.tabWidthPx ?? 0;
    } else if (seg.math) {
      width += seg.math.width;
    } else if (seg.text) {
      ctx.font = seg.font;
      width += (seg.leadingLetterSpacingPx ?? 0)
        + measureTextAdvance(ctx, seg.text, seg.letterSpacingPx ?? 0);
    }
  }
  return width > entry.textMaxW + 0.5;
}

/** PowerPoint paints non-zero DrawingML baseline runs at about 65% of their
 * authored size. The authored size still owns line height and baseline offset;
 * this helper is only for the glyph font used by measure and paint. */
function baselineDrawSizePx(authoredSizePx: number, baseline: number | undefined): number {
  return baseline != null && baseline !== 0 ? authoredSizePx * 0.65 : authoredSizePx;
}

/**
 * Decide whether `<a:spAutoFit/>` should let text wrap based on the paragraphs'
 * natural single-line width. Returns true when at least one paragraph would
 * exceed the available text width if rendered without wrapping — that's the
 * cue PowerPoint uses to switch from "grow shape horizontally" to "wrap and
 * grow shape vertically" mode (ECMA-376 §20.1.10.5).
 *
 * The measurement is intentionally conservative: it sums all run widths in a
 * paragraph at the run's own font size, ignoring tab stops and explicit
 * `\t` runs. That matches what PowerPoint compares — "one continuous line
 * of glyphs" — and avoids over-eager wrap when a paragraph is barely wider
 * than the bbox due to font-measurement drift.
 *
 * Known limitation (issue #1006): because tab jumps are ignored here, a tab-led
 * paragraph inside a `spAutoFit` shape whose raw glyph sum fits the box will
 * take the grow-not-wrap path even if its tab-jumped extent would overflow. The
 * adjudicated fixtures use `noAutofit`; spAutoFit + tab is unadjudicated and left
 * as documented behaviour rather than guessed.
 */
export function naturalWidthExceedsBbox(
  ctx: CanvasRenderingContext2D,
  body: TextBody,
  bw: number,
  lPad: number,
  rPad: number,
  scale: number,
  rc: RenderContext,
  slideNumber?: number,
): boolean {
  const bodyDefaultFontPx = (body.defaultFontSize ?? 18) * PT_TO_EMU * scale;
  for (const para of body.paragraphs) {
    const marLPx = emuToPx(para.marL, scale);
    const marRPx = emuToPx(para.marR, scale);
    const indentPx = emuToPx(para.indent, scale);
    // The signed first-line indent is consumed only by a NON-bullet paragraph
    // (firstLineIndentPxFor) — the SAME amount the wrap and draw
    // passes use, so the measurement can't disagree with what actually renders.
    const firstLineIndent = firstLineIndentPxFor(paragraphHasBullet(para), indentPx);
    const textMaxW = bw - lPad - rPad - marLPx - marRPx - firstLineIndent;
    // Measure the input runs that layoutParagraph breaks and paint draws, so
    // each character is measured in its own font slot (ea/cs/sym faces and
    // their application defaults), not in the run's Latin face.
    const { input } = paragraphInputRuns(
      para,
      para.defFontSize != null ? para.defFontSize * PT_TO_EMU * scale : bodyDefaultFontPx,
      '', scale, body.defaultBold ?? false, body.defaultItalic ?? false, 1, slideNumber, rc, false, ctx,
    );
    let lineW = 0;
    let previous: LayoutSegment | undefined;
    for (const item of input) {
      if (item.type !== 'text') {
        previous = undefined;
        continue;
      }
      ctx.font = item.style.font;
      const letterSpacingPx = item.style.letterSpacingPx ?? 0;
      lineW += measureTextAdvance(ctx, item.text, letterSpacingPx);
      // A run split at a font-slot seam keeps the spacing between its parts.
      if (previous?.sourceRunId === item.style.sourceRunId) lineW += letterSpacingPx;
      previous = item.style;
      if (lineW > textMaxW) return true;
    }
  }
  return false;
}

/** Number of Unicode code points in `s` (NOT UTF-16 code units). Used only by
 *  text paths that deliberately paint per code point (WordArt / vertical text)
 *  and by the fallback for Canvas implementations without native
 *  `letterSpacing`. Native horizontal text uses {@link measureTextAdvance} so
 *  the browser's shaping-cluster boundaries remain authoritative. */
function codePointCount(s: string): number {
  let n = 0;
  for (const _ of s) n++;
  return n;
}

const nativeLetterSpacingSupport = new WeakMap<CanvasRenderingContext2D, boolean>();

/** Detect real Canvas letter-spacing support, rather than accepting an expando
 * or an inert test-double property. The result is stable for a context and is
 * shared by measurement and paint so their fallback choice cannot diverge. */
function hasNativeLetterSpacing(ctx: CanvasRenderingContext2D): boolean {
  const cached = nativeLetterSpacingSupport.get(ctx);
  if (cached != null) return cached;

  const spacingCtx = ctx as CanvasRenderingContext2D & { letterSpacing?: string };
  const previous = spacingCtx.letterSpacing;
  if (typeof previous !== 'string') {
    nativeLetterSpacingSupport.set(ctx, false);
    return false;
  }

  let supported = false;
  try {
    spacingCtx.letterSpacing = '0px';
    const natural = ctx.measureText(FONT_TRACKING_SENTINEL).width;
    spacingCtx.letterSpacing = '1px';
    const tracked = ctx.measureText(FONT_TRACKING_SENTINEL).width;
    supported = Number.isFinite(natural) && Number.isFinite(tracked) && tracked !== natural;
  } catch {
    supported = false;
  } finally {
    try { spacingCtx.letterSpacing = previous; } catch { /* inert implementation */ }
  }
  nativeLetterSpacingSupport.set(ctx, supported);
  return supported;
}

/** Measure the Canvas advance with the tracking derived from DrawingML
 * `rPr@spc`. Native `measureText()` uses the same shaping clusters as paint,
 * which matters for combining sequences, emoji ZWJ runs, flags, and Indic
 * conjuncts. Canvas includes one trailing spacing unit in its reported width;
 * DrawingML spacing is only between characters in the run, so remove that
 * terminal unit. Older/inert implementations use the same n-1 code-point
 * approximation as the manual paint fallback. */
function measureTextAdvance(
  ctx: CanvasRenderingContext2D,
  text: string,
  letterSpacingPx: number,
): number {
  const spacingCtx = ctx as CanvasRenderingContext2D & { letterSpacing?: string };
  const previous = spacingCtx.letterSpacing;
  if (letterSpacingPx !== 0 && hasNativeLetterSpacing(ctx)) {
    try {
      spacingCtx.letterSpacing = `${letterSpacingPx}px`;
      const tracked = ctx.measureText(text).width;
      if (Number.isFinite(tracked)) {
        return text.length > 0 ? tracked - letterSpacingPx : tracked;
      }
    } finally {
      try { spacingCtx.letterSpacing = previous; } catch { /* inert implementation */ }
    }
  }
  const internalBoundaries = Math.max(0, codePointCount(text) - 1);
  return ctx.measureText(text).width + letterSpacingPx * internalBoundaries;
}

/**
 * PowerPoint's input phase for the shared DrawingML text phases: resolves the
 * presentation theme, run formatting, fields, symbols and equation rasters
 * into core input runs. Horizontal layout (`layoutParagraph`) and stacked
 * vertical layout (`stacked-text.ts`) break the same runs.
 */
export function paragraphInputRuns(
  para: Paragraph,
  defaultFontSizePx: number,
  defaultColor: string,
  scale: number,
  defaultBold: boolean,
  defaultItalic: boolean,
  fontScale: number,
  slideNumber: number | undefined,
  rc: RenderContext,
  /** Horizontal layout only: see {@link powerPointKinsokuAcrossRuns}. */
  quoteSeams = false,
  measureCtx?: CanvasRenderingContext2D,
): {
  input: DrawingMlInputRun<LayoutSegment>[];
  sameStyle: (a: LayoutSegment, b: LayoutSegment) => boolean;
  /** Line-metric mark of each a:br, keyed by its input index. */
  breakMarks: Map<number, LayoutSegment>;
} {
  const input: DrawingMlInputRun<LayoutSegment>[] = [];
  // Grapheme clusters are segmented once over the paragraph's text, not per
  // run, so an extender (combining mark, variation selector, ZWJ, trailing
  // jamo) that opens a run joins its base in the previous run's last segment.
  // A cluster is one glyph and can carry only one format, so the carried
  // extenders take the base run's formatting (font slot, colour, link,
  // spacing). A line break or equation (an LF in the joined text) ends a
  // cluster. The boundary list is walked with one forward pointer, so the
  // phase stays linear in the paragraph length however the runs are cut.
  const runTexts = para.runs.map((run) => {
    if (run.type !== 'text') return null;
    return preparedPowerPointText(run, slideNumber);
  });
  const runStarts: number[] = [];
  let joinedText = '';
  for (const text of runTexts) {
    runStarts.push(joinedText.length);
    joinedText += text ?? '\n';
  }
  const clusterBounds = graphemeClusterOffsets(joinedText);
  clusterBounds.push(joinedText.length);
  let boundIndex = 0;
  /** The first cluster boundary at or after `pos`; the pointer only moves forward. */
  const boundaryFrom = (pos: number): number => {
    while (boundIndex < clusterBounds.length && clusterBounds[boundIndex] < pos) boundIndex++;
    return boundIndex < clusterBounds.length ? clusterBounds[boundIndex] : joinedText.length;
  };
  // The previous text run's last emitted segment, the base of a carried cluster.
  let seam: { text: string } | null = null;
  // The line-metric mark of every a:br, keyed by its input index (see
  // `followingMark` in layoutParagraph).
  const breakMarks = new Map<number, LayoutSegment>();
  // Runtime recovery is library policy; Part 3 §§9.3–9.4 defines a complete
  // MCE alternative, never a per-equation preview. Prefix counts make nested
  // branch failure checks linear. The outermost failed range wins (the parser
  // emits inner alternatives first, including equal ranges), suppressing
  // even successfully converted Choice equations, without rewriting the model
  // or shifting the source run IDs of surrounding text. Both horizontal and
  // stacked layout consume this same projection.
  let previews: Map<number, { end: number; text: string }> | undefined;
  if (para.mathFallbacks?.length) {
    previews = new Map();
    const failures = [0];
    for (const run of para.runs) {
      failures.push(failures[failures.length - 1]
        + (run.type === 'math' && failedMath.has(run.nodes) ? 1 : 0));
    }
    for (const fallback of para.mathFallbacks) {
      const { start, end } = fallback;
      if (Number.isInteger(start) && Number.isInteger(end) && start >= 0
        && end <= para.runs.length && end > start && para.runs[start].type === 'math'
        && failures[end] > failures[start] && end >= (previews.get(start)?.end ?? start)) {
        previews.set(start, fallback);
      }
    }
  }
  let previewEnd = 0;
  for (const [sourceRunId, run] of para.runs.entries()) {
    if (sourceRunId < previewEnd) continue;
    const preview = previews?.get(sourceRunId);
    if (preview) previewEnd = preview.end;
    if (run.type !== 'text') seam = null;
    if (run.type === 'break') {
      const sizePx = run.fontSize != null
        ? run.fontSize * PT_TO_EMU * scale * fontScale : defaultFontSizePx;
      const family = normalizeFontFamily(run.fontFamily ?? para.defFontFamily ?? null, rc);
      const bold = run.bold ?? para.defBold ?? defaultBold;
      const italic = run.italic ?? para.defItalic ?? defaultItalic;
      const breakFontData = runTextFontData(run.characterChildAttributes, 'latin', run.fontFamily ?? para.defFontFamily);
      const style: LayoutSegment | undefined = run.fontSize != null || run.fontFamily != null
        || run.bold != null || run.italic != null
        ? {
            text: '', sizePx, color: defaultColor,
            font: buildFont(bold, italic, sizePx, family, rc, ''),
            underline: false, strikethrough: false,
            lineMetric: lineMetricFor(family, bold, italic, rc, measureCtx, breakFontData),
          }
        : undefined;
      breakMarks.set(input.length, {
        text: '', sizePx, color: defaultColor,
        font: buildFont(bold, italic, sizePx, family, rc, ''),
        underline: false, strikethrough: false,
        lineMetric: lineMetricFor(family, bold, italic, rc, measureCtx, breakFontData),
        markFace: { family, bold, italic },
      });
      input.push({ type: 'break', style });
      continue;
    }
    if (run.type === 'math') {
      const render = preview ? undefined : mathRenders.get(run.nodes);
      const emPx = run.fontSize != null
        ? run.fontSize * PT_TO_EMU * scale * fontScale : defaultFontSizePx;
      const unavailable = !!preview || (!render && failedMath.has(run.nodes));
      const fallbackText = preview?.text ?? (unavailable ? run.fallbackText : undefined);
      if (measureCtx) measureCtx.font = `${emPx}px sans-serif`;
      const width = render ? render.widthEm * emPx : unavailable
        ? measureCtx?.measureText(fallbackText ?? 'Equation unavailable').width ?? 0 : 0;
      const style: LayoutSegment = {
        text: '', font: `${emPx}px sans-serif`, sizePx: emPx,
        color: run.color ? hexToRgba(run.color) : defaultColor,
        underline: false, strikethrough: false,
        math: {
          nodes: run.nodes, display: run.display, width,
          ascent: render ? render.ascentEm * emPx : unavailable ? emPx : 0,
          descent: render ? render.descentEm * emPx : 0,
          fallbackText, unavailable,
        },
      };
      input.push({ type: 'object', width, style, display: run.display });
      continue;
    }

    const sizePx = run.fontSize != null
      ? run.fontSize * PT_TO_EMU * scale * fontScale : defaultFontSizePx;
    const drawSizePx = baselineDrawSizePx(sizePx, run.baseline ?? undefined);
    const family = normalizeFontFamily(run.fontFamily ?? para.defFontFamily ?? null, rc);
    const familySym = run.fontFamilySym ? normalizeFontFamily(run.fontFamilySym, rc) : null;
    const bold = run.bold ?? para.defBold ?? defaultBold;
    const italic = run.italic ?? para.defItalic ?? defaultItalic;
    let rawText = runTexts[sourceRunId] ?? '';
    // The parser resolves the ea/cs faces, theme script fonts included. An
    // empty slot takes PowerPoint's application default, never the Latin
    // face (issue #1627). The default tier is chosen from the run's whole
    // East Asian text, before any leading cluster joins the previous seam.
    // An empty East Asian slot names no face: its text paints with the Latin
    // stack, whose CJK chain follows the run's lang, its Kana, or the
    // presentation fallback (east-asian-default.ts; the preload resolves the
    // same language).
    const familyEa = run.fontFamilyEa ? normalizeFontFamily(run.fontFamilyEa, rc) : family;
    const emptyEaLang = run.fontFamilyEa ? null : emptyEastAsianSlotCjkLang(
      [...rawText].filter((ch) => isCjkBreakChar(ch.codePointAt(0) ?? 0)).join(''),
      run.lang, rc.cjkFallback,
    );
    const familyCs = run.fontFamilyCs ? normalizeFontFamily(run.fontFamilyCs, rc) : null;
    // Offset of rawText's first code unit in the joined paragraph text.
    let runOffset = runStarts[sourceRunId];
    const runEnd = runOffset + rawText.length;
    if (seam && rawText) {
      const firstEnd = Math.min(boundaryFrom(runOffset), runEnd);
      if (firstEnd > runOffset) {
        seam.text += rawText.slice(0, firstEnd - runOffset);
        rawText = rawText.slice(firstEnd - runOffset);
        runOffset = firstEnd;
      }
    }
    // Each slot reads only its own element's data (a:latin / a:ea / a:cs):
    // one face named by two slots still takes each slot's own charset. The
    // data is the authored face's: a deck-embedded face's private alias
    // (normalizeFontFamily) only measures and paints, so the record is read
    // under the authored typeface.
    const childAttributes = run.characterChildAttributes;
    const fontDataFor = (slot: PptxFontSlot, face: string | null | undefined): PptxTextFontData | undefined =>
      runTextFontData(childAttributes, slot, face ? authoredFamilyOf(face, rc) : face);
    const eaSlot: PptxFontSlot = run.fontFamilyEa ? 'ea' : 'latin';
    const eaRc = emptyEaLang ? { ...rc, cjkFallback: emptyEaLang } : rc;
    const eaFont = buildFont(bold, italic, drawSizePx, familyEa, eaRc, rawText, fontDataFor(eaSlot, familyEa));
    // Font stacks whose visual substitute is script-scoped must be resolved
    // from the grapheme cluster they paint, not the whole source run. A mixed
    // Arabic/Latin DrawingML run is still one authored run, but Noto Arabic is
    // only a substitute for its Arabic glyphs; letting the Arabic half enable
    // that face for the whole run also paints and measures the Latin half in
    // Noto Arabic. The cluster loop below is already the font-slot boundary, so
    // caching by the resulting stack preserves clusters without inventing a
    // second text segmentation policy.
    const stackFonts = new Map<string, string>();
    const stackFontFor = (slot: PptxFontSlot, face: string, text: string) => {
      // `buildFont` depends on text only through these script predicates. Keep
      // cache cardinality bounded by face/script class, not grapheme count.
      const key = `${slot}\0${face}\0${fallbackScriptsOf(text).join(',')}`
        + `\0${containsArabicFallbackText(text) ? 1 : 0}`;
      const cached = stackFonts.get(key);
      if (cached !== undefined) return cached;
      const built = buildFont(bold, italic, drawSizePx, face, rc, text, fontDataFor(slot, face));
      stackFonts.set(key, built);
      return built;
    };
    // An empty cs slot names no face: its text paints with the run's Latin
    // face and that face's own data (east-asian-default.ts), whose script
    // fallbacks reach the library face of the text's script.
    const csSlot: PptxFontSlot = run.fontFamilyCs ? 'cs' : 'latin';
    const csFontFor = (face: string, text: string) =>
      stackFontFor(csSlot, face, text);
    const letterSpacingPx = (run.letterSpacing ?? 0) * PT_TO_EMU * scale;
    // [MS-ODRAWXML] a14:hlinkClr val="tx": the hyperlink keeps the text colour
    // its run inherits instead of the theme hlink colour.
    const hyperlinkMasksFill = run.hyperlink && !run.hyperlinkUsesTextFill;
    const gradientFill = !hyperlinkMasksFill && !run.noFill && run.glyphFill?.fillType === 'gradient'
      ? run.glyphFill : undefined;
    const fallbackStop = gradientFill?.stops[0];
    const color = run.color ? hexToRgba(run.color)
      : fallbackStop ? hexToRgba(fallbackStop.color)
      : hyperlinkMasksFill && rc.themeHlinkColor
        ? hexToRgba(rc.themeHlinkColor) : defaultColor;
    const baseStyle: LayoutSegment = {
      // `emitGroup` installs the cluster-scoped resolved font.
      text: '', font: '', sizePx, drawSizePx, color,
      // PowerPoint's default hyperlink theme colour masks the authored fill.
      // Reapplying the text fill writes hlinkClr="tx".
      patternFill: hyperlinkMasksFill ? undefined : run.patternFill,
      gradientFill,
      noFill: run.noFill,
      underline: run.underline || run.hyperlink !== undefined,
      underlineStyle: run.underlineStyle,
      underlineColor: run.underlineColor ? hexToRgba(run.underlineColor) : undefined,
      underlineFill: run.underlineFill,
      underlineLine: run.underlineLine,
      underlineLineNoFill: run.underlineLineNoFill,
      strikethrough: run.strikethrough,
      strikeDouble: run.strikeDouble === true,
      letterSpacingPx: letterSpacingPx || undefined,
      sourceRunId,
      lang: run.lang,
      baseline: run.baseline ?? undefined,
      shadow: run.shadow,
      reflection: run.reflection,
      outline: run.outline,
      highlight: run.highlight ? hexToRgba(run.highlight) : undefined,
      hyperlink: classifyPptxHyperlink(run.hyperlink),
    };
    // rPr/ea and rPr/sym are presentation-only font slots. Split solely where
    // the selected font changes, leaving run seams and break policy to core.
    let group = '';
    let groupFont = '';
    let groupShare: PowerPointFaceMetrics | undefined;
    let groupFamily = family;
    const latinShare = lineMetricFor(family, bold, italic, rc, measureCtx, fontDataFor('latin', family)) ?? null;
    const emitGroup = () => {
      if (group) {
        input.push({ type: 'text', text: group,
          style: { ...baseStyle, font: groupFont, lineMetric: groupShare,
            lineMetricLatin: latinShare, faceFamily: groupFamily, faceFamilyLatin: family,
            fontLatin: stackFontFor('latin', family, '') } });
      }
      group = '';
    };
    // Slots are chosen per grapheme cluster from its base character, so a
    // combining mark, variation selector, ZWJ or other extender stays in its
    // base's font segment and a cluster never straddles two segments (one
    // stacked cell, one shaped horizontal glyph). An empty ea/cs slot draws
    // in PowerPoint's application default (issue #1627).
    // Whether the run's Latin face is symbol-encoded: one answer per run.
    const runLatinSymbol = isSymbolFontFamily(authoredFamilyOf(family, rc));
    let clusterStart = 0;
    let emitted = false;
    let lastCluster = '';
    const runQuoteSeams = quoteSeams && QUOTE_SEAM_LANG_RE.test(run.lang ?? '');
    while (clusterStart < rawText.length) {
      const clusterEnd = Math.min(boundaryFrom(runOffset + clusterStart + 1), runEnd) - runOffset;
      const cluster = rawText.slice(clusterStart, clusterEnd);
      clusterStart = clusterEnd;
      emitted = true;
      const ch = String.fromCodePoint(cluster.codePointAt(0) ?? 0);
      let glyph = cluster;
      const cp = ch.codePointAt(0) ?? 0;
      // An East Asian-slot symbol resolves its stack from its own cluster, so
      // the run's other scripts never pick its fallback face.
      const eaSymbol = !isCjkBreakChar(cp) && !!run.fontFamilyEa && isEastAsianSlotSymbol(cp, run.lang);
      const eaGlyph = eaSymbol || isCjkBreakChar(cp);
      const csGlyph = isComplexScriptCodePoint(cp) || INDIC_CS_GLYPH_RE.test(ch);
      const csFace = csGlyph ? familyCs ?? family : family;
      let font = eaSymbol ? stackFontFor('ea', familyEa, cluster)
        : eaGlyph ? eaFont : csGlyph ? csFontFor(csFace, cluster) : stackFontFor('latin', family, cluster);
      let face = eaGlyph ? familyEa : csFace;
      // Measured in the stack that paints the cluster (`font` above).
      let share = lineMetricFor(face, bold, italic, eaGlyph ? eaRc : rc, measureCtx,
        fontDataFor(eaGlyph ? eaSlot : csGlyph ? csSlot : 'latin', face), cluster, font);
      // ECMA-376 §21.1.2.3.10: a:sym draws the F0-shifted symbol codes; a
      // symbol Latin face (§21.1.2.3.7) draws them and its bare codes. Each
      // is judged against the face this render selects (symbolFaceSegments).
      const puaCode = cp >= 0xf020 && cp <= 0xf0ff;
      const latinSymbol = !eaGlyph && !csGlyph && runLatinSymbol;
      const symbolFamily = puaCode ? familySym ?? (latinSymbol ? family : null)
        : latinSymbol && cp > 0x20 && cp <= 0xff ? family : null;
      if (symbolFamily) {
        // Kept, a PUA code paints in the symbol family's own stack and a bare
        // code in the run's.
        const keptFont = puaCode ? buildFont(bold, italic, drawSizePx, symbolFamily, rc, ch) : font;
        const segments = symbolFaceSegments(ch, symbolFamily, bold, italic, rc, keptFont, !puaCode);
        const converted = segments.some((part) => part.mapped);
        if (converted || puaCode) {
          glyph = segments.map((part) => part.text).join('') + cluster.slice(ch.length);
          font = buildFont(bold, italic, drawSizePx,
            converted ? 'sans-serif' : symbolFamily, rc, glyph);
          share = undefined;
          face = converted ? 'sans-serif' : symbolFamily;
        } else if (segments[0]!.text !== ch) {
          // A kept bare code written F0-shifted (core symbol-font.ts): the
          // same glyph in this very font, which no direction mirrors.
          glyph = segments[0]!.text + cluster.slice(ch.length);
        }
      }
      // A Latin-slot curly quote next to an ideograph is a slot seam even when
      // both slots resolve to this font, in the measured en-US/ja-JP runs only
      // (see QUOTE_SEAM_LANG_RE). The pieces keep one style, so measure and
      // paint coalesce them; only the break phase sees the seam.
      const quoteSeam = runQuoteSeams && (
        (isKinsokuQuote(cluster) && isKinsokuIdeograph(lastCluster))
        || (isKinsokuQuote(lastCluster) && isKinsokuIdeograph(cluster)));
      if (group && (font !== groupFont || share !== groupShare || quoteSeam)) emitGroup();
      group += glyph;
      groupFont = font;
      groupShare = share;
      groupFamily = face;
      lastCluster = cluster;
    }
    emitGroup();
    if (emitted) {
      const last = input[input.length - 1];
      seam = last?.type === 'text' ? last : null;
    }
  }

  const sameStyle = (a: LayoutSegment, b: LayoutSegment): boolean =>
    a.font === b.font && a.color === b.color && a.patternFill === b.patternFill && a.gradientFill === b.gradientFill
    && a.noFill === b.noFill && a.sizePx === b.sizePx
    && a.drawSizePx === b.drawSizePx && a.underline === b.underline
    && a.underlineStyle === b.underlineStyle
    && a.underlineColor === b.underlineColor
    && a.underlineFill === b.underlineFill
    && a.underlineLine === b.underlineLine
    && a.underlineLineNoFill === b.underlineLineNoFill
    && a.strikethrough === b.strikethrough && a.strikeDouble === b.strikeDouble
    && a.letterSpacingPx === b.letterSpacingPx && a.baseline === b.baseline
    && a.shadow === b.shadow && a.reflection === b.reflection
    && a.outline === b.outline && a.highlight === b.highlight
    && hyperlinkKey(a.hyperlink) === hyperlinkKey(b.hyperlink)
    && (!a.letterSpacingPx || a.sourceRunId === b.sourceRunId)
    // Every face that sizes the PowerPoint line box is part of the key: two
    // runs drawn in the same face but carrying different latin slots must
    // stay apart, or the merged segment would drop one slot's share and a
    // purely visual difference (colour) would decide the line height.
    && a.lineMetric === b.lineMetric
    && a.lineMetricLatin === b.lineMetricLatin;
  return { input, sameStyle, breakMarks };
}

/**
 * Whether kinsoku continues across an input-run seam (authored runs, or the
 * font-slot segments of one run). DrawingML specifies no kinsoku rule beyond
 * a:pPr@eaLnBrk (§21.1.2.2.7), and rPr@lang (§21.1.2.3.9) only names the run
 * language. Observed PowerPoint behavior (issue #1653, controls K00–K23):
 * Arial in every slot, eaLnBrk="1", 20 pt, boxes 24/30/40 pt wide, with a
 * curly quote next to ideographs in one run and split over two runs. Each
 * two-run case breaks like its one-run twin. Under ja-JP, an opening quote
 * never ends a line and a closing quote never starts one, even at the seam.
 * Under en-US, neither rule applies to the quotes. Under en-US our curly
 * quotes paint in the Latin slot; under ja/ko/zh with a resolved East Asian
 * face they paint in the East Asian slot (isEastAsianSlotSymbol). The
 * horizontal input adapter keeps a seam in both measured languages even when
 * the quote and the ideograph share one font, so the language alone decides
 * it. Limits: only
 * the observed curly-quote/ideograph seams where both runs are Japanese join;
 * other punctuation keeps its old boundary. Retraction never crosses another
 * seam unless that seam meets this same rule. Mixed-language seams and runs
 * without lang keep the seam boundary, as C08 observed; a ko/zh quote that
 * shares the ideographs' East Asian face has no seam and keeps in-run kinsoku. Vertical (stacked) text and XLSX shapes have no such controls and
 * are not wired.
 */
const JAPANESE_LANG_RE = /^ja(?:[-_]|$)/i;
/** The one-face quote seam is added only for the two run languages the
 * controls measured, compared case-insensitively. Any other or absent lang
 * keeps one segment, so its quotes keep the in-run kinsoku they had before. */
const QUOTE_SEAM_LANG_RE = /^(?:en-US|ja-JP)$/i;
function isKinsokuQuote(text: string): boolean {
  return text === '“' || text === '”';
}
function isKinsokuIdeograph(text: string): boolean {
  return /^\p{Script=Han}/u.test(text);
}
function powerPointKinsokuAcrossRuns(
  left: LayoutSegment, right: LayoutSegment, leftText: string, rightText: string,
): boolean {
  return JAPANESE_LANG_RE.test(left.lang ?? '') && JAPANESE_LANG_RE.test(right.lang ?? '')
    && ((isKinsokuQuote(leftText) && isKinsokuIdeograph(rightText))
      || (isKinsokuIdeograph(leftText) && isKinsokuQuote(rightText)));
}

/**
 * PowerPoint adapter for the shared DrawingML text phases. It resolves the
 * presentation theme, run formatting, fields, symbols, and equation rasters;
 * the core owns all soft break decisions. The resulting LayoutLine retains
 * PowerPoint's paint metadata for renderTextBody.
 */
export function layoutParagraph(
  ctx: CanvasRenderingContext2D,
  para: Paragraph,
  maxWidthPx: number,
  defaultFontSizePx: number,
  defaultColor: string,
  scale: number,
  marLPx: number,
  defaultBold: boolean = false,
  defaultItalic: boolean = false,
  fontScale: number = 1.0,
  slideNumber?: number,
  rc: RenderContext = { themeMajorFont: null, themeMinorFont: null, dpr: 1 },
  firstLineIndentPx: number = 0,
): LayoutLine[] {
  const { input, sameStyle, breakMarks } = paragraphInputRuns(
    para, defaultFontSizePx, defaultColor, scale, defaultBold, defaultItalic, fontScale, slideNumber, rc, true, ctx,
  );
  const marRPx = emuToPx(para.marR, scale);
  const broken = breakDrawingMlText(input, {
    maxWidth: maxWidthPx,
    firstLineIndent: firstLineIndentPx,
    measureText(text, style) {
      ctx.font = style.font;
      return measureDrawingMlAdvance(ctx, text, style.letterSpacingPx ?? 0);
    },
    sameStyle,
    boundaryAdvance: (left, right) => left.sourceRunId === right.sourceRunId
      ? right.letterSpacingPx ?? 0 : 0,
    tabStops: (para.tabStops ?? []).map((stop) => ({
      pos: emuToPx(stop.pos, scale), algn: stop.algn,
    })),
    defaultTabSize: emuToPx(para.defTabSz ?? 914400, scale),
    zeroAdvanceForUnstoppedTab: para.defTabSz === 0,
    loneTabAtLeftStop: rc.loneTabAtLeftStop,
    tabStartPen: (lineIndex) => para.rtl
      ? marRPx : marLPx + (lineIndex === 0 ? firstLineIndentPx : 0),
    nonMonotoneMeasure: input.some((item) => item.type === 'text' && (item.style.letterSpacingPx ?? 0) < 0),
    eastAsianLineBreak: para.eaLnBrk !== false,
    kinsokuAcrossRuns: powerPointKinsokuAcrossRuns,
  });
  const end = para.endRunProperties;
  const endSizePx = end?.fontSize != null
    ? end.fontSize * PT_TO_EMU * scale * fontScale : defaultFontSizePx;
  const endFamily = normalizeFontFamily(end?.fontFamily ?? para.defFontFamily ?? null, rc);
  const endBold = end?.bold ?? para.defBold ?? defaultBold;
  const endItalic = end?.italic ?? para.defItalic ?? defaultItalic;
  const endFontData = runTextFontData(end?.characterChildAttributes, 'latin', end?.fontFamily ?? para.defFontFamily);
  const endStyle: LayoutSegment | undefined = end && (
    end.fontSize != null || end.fontFamily != null || end.bold != null || end.italic != null)
    ? {
        text: '', sizePx: endSizePx, color: defaultColor,
        font: buildFont(endBold, endItalic, endSizePx, endFamily, rc, ''),
        underline: false, strikethrough: false,
        lineMetric: lineMetricFor(endFamily, endBold, endItalic, rc, ctx, endFontData),
      }
    : undefined;
  const endMark: LayoutSegment | undefined = end
    ? {
        text: '', sizePx: endSizePx, color: defaultColor,
        font: buildFont(endBold, endItalic, endSizePx, endFamily, rc, ''),
        underline: false, strikethrough: false,
        lineMetric: lineMetricFor(endFamily, endBold, endItalic, rc, ctx, endFontData),
        markFace: { family: endFamily, bold: endBold, italic: endItalic },
      }
    : undefined;
  // A line-break or end-of-paragraph mark after text sizes its line with its
  // face at the size of the run it follows, never at its own size (PowerPoint
  // reference-export controls, both line models and fontAlgn base / t / b):
  // - #1636: a:br and endParaRPr authoring a face, at 16 / 40 / 80 pt after
  //   24 pt and 60 pt runs, in the run's face or another;
  // - #1663: the same marks without a face of their own (a:br without rPr,
  //   lang-only or size-only rPr / endParaRPr) contribute the face they
  //   inherit from the list style. An omitted endParaRPr contributes nothing.
  // A mark alone on its line keeps its own size (the empty-line rules above).
  const followingMark = (mark: LayoutSegment, lineSegments: readonly LayoutSegment[]): LayoutSegment => {
    const previous = lineSegments[lineSegments.length - 1];
    if (!previous || !mark.markFace || previous.sizePx === mark.sizePx) return { ...mark, text: '' };
    const { family, bold, italic } = mark.markFace;
    return {
      ...mark, text: '', sizePx: previous.sizePx,
      font: buildFont(bold, italic, previous.sizePx, family, rc, ''),
    };
  };
  return broken.map((line, lineIndex): LayoutLine => {
    const isLastLine = lineIndex === broken.length - 1;
    const content: LayoutSegment[] = [
      // endParaRPr formats only the empty insertion line after the final
      // character/break (§21.1.2.2.2); it never replaces existing run paint.
      ...(isLastLine && line.segments.length === 0 && endStyle
        ? [endStyle] : []),
      // Office L07/L08: an empty line opened by a line feed inside a run keeps
      // that run's size; a zero-width segment carries it to the line metrics.
      ...(line.segments.length === 0 && line.lineFeedRun !== undefined
      && !(isLastLine && endStyle)
      && input[line.lineFeedRun]?.type === 'text'
      ? [{ ...(input[line.lineFeedRun] as { style: LayoutSegment }).style, text: '' }]
      : line.segments.map((part, index): LayoutSegment => {
      if (part.type === 'text') {
        const previous = line.segments[index - 1];
        const leadingLetterSpacingPx = previous?.type === 'text'
          && previous.style.sourceRunId === part.style.sourceRunId
          ? part.style.letterSpacingPx : undefined;
        return { ...part.style, text: part.text, leadingLetterSpacingPx };
      }
      if (part.type === 'tab') return { ...part.style, text: '', isTab: true, tabWidthPx: part.width };
      return { ...part.style, text: '' };
    })),
    ];
    const endsInBreak = line.endBreakRun !== undefined && input[line.endBreakRun]?.type === 'break';
    const breakStyle = endsInBreak ? (input[line.endBreakRun!] as { style?: LayoutSegment }).style : undefined;
    const breakMark = endsInBreak ? breakMarks.get(line.endBreakRun!) : undefined;
    const hasText = line.segments.length > 0;
    const metricMarks = hasText
      ? [
          ...(breakMark ? [followingMark(breakMark, content)] : []),
          ...(isLastLine && endMark ? [followingMark(endMark, content)] : []),
        ]
      : [];
    return {
      segments: [...content, ...(!hasText && breakStyle ? [{ ...breakStyle, text: '' }] : [])],
      ...(metricMarks.length > 0 ? { metricMarks } : {}),
      ...(line.endsWithBreak ? { endsWithBreak: true } : {}),
    };
  });
}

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
      if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error) || isTiffDecodeError(error)) {
        return { paint: paintBase, failure: { error } };
      }
      // Decode failed — the white base remains as the fallback.
      return { paint: paintBase };
    };
    let bitmap: Awaited<ReturnType<typeof getCachedDuotoneBitmapByPath>>;
    let sourceInspection: Awaited<ReturnType<typeof inspectCachedRasterSource>> | undefined;
    try {
      // Size the metafile raster from the fill box (canvasW/H are CSS px;
      // scale is px-per-EMU, so px/scale = EMU, /PT_TO_EMU = pt).
      // §20.1.8.23 duotone recolour on the raster blip (issue #889): route
      // through the shared duotone cache (keyed by path + colours). No duotone ⇒
      // this is exactly the former `getCachedBitmapByPath` decode, byte-identical.
      const planned = imagePlan && !pixelTransform(fill)
        ? plannedRasterOptions(imagePlan, imagePlanKey(fill.imagePath, pixelTransform(fill)))
        : undefined;
      sourceInspection = fill.tile
        ? await strictEffectPreparation(fill, inspectCachedRasterSource(fill.imagePath, fill.mimeType, fetchImage))
        : undefined;
      bitmap = await getCachedDuotoneBitmapByPath(
        fill.imagePath,
        fill.mimeType,
        // A tiled background paints at 96 DPI (paintTiledBackground), so its
        // chain samples at that same DPI.
        pixelTransform(fill.tile ? { ...fill, dpi: undefined } : fill),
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
              // size. Backgrounds keep their established 96-DPI tile size; the
              // effect chain samples at that same DPI (backgroundPixelTransform).
              paintTiledBackground(
                ctx,
                source,
                fill.tile,
                canvasW,
                canvasH,
                scale,
                fill.srcRect,
                sourceInspection?.dimensions ?? undefined,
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
          if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error) || isTiffDecodeError(error)) throw error;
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

/**
 * Paint a tiled blip background (ECMA-376 §20.1.8.58 CT_TileInfoProperties).
 *
 * The blip repeats at its native pixel size (interpreted at its authored DPI)
 * scaled by sx/sy and the slide `scale`. `flip` mirrors alternate tiles, which
 * we pre-compose into a 2×2 "super-tile" so a plain `repeat` pattern reproduces
 * the mirror cadence. `algn` registers the grid against a box corner/edge and
 * tx/ty add a further EMU offset. The whole pattern is phase-shifted via a
 * `DOMMatrix` translate on the pattern transform.
 *
 * The caller has already clipped to the fill box and set globalAlpha. Background
 * callers omit `dpi` and preserve their prior 96-DPI behavior. `coverage` can
 * extend beyond this alignment box when the caller counter-rotates the brush;
 * expanding coverage must not shift the tile registration or phase.
 */
function paintTiledBackground(
  ctx: CanvasRenderingContext2D,
  bitmap: SvgImageSource,
  tile: TileInfo,
  canvasW: number,
  canvasH: number,
  scale: number,
  srcRect?: PictureElement['srcRect'],
  intrinsicSize?: Readonly<{ width: number; height: number }>,
  dpi = 96,
  coverage = { x: 0, y: 0, w: canvasW, h: canvasH },
): boolean {
  // Native tile size in slide px: image px → EMU @96dpi → × sx/sy → × scale.
  // §20.1.8.55 applies before the fill mode: for tile mode the cropped source
  // rectangle is the content duplicated (Annex L.4.8.4.3), so its logical
  // width/height determine the native tile extent. Negative edges retain their
  // transparent outset through drawImageCropped below.
  // Established shape compatibility defaults remain local to the PPTX shape
  // renderer; the shared model preserves absence for spec-first chart paint.
  // Without raster header dimensions (SVG, metafile) the authored frame of an
  // effect-grown grid, not the grown grid, is the native tile extent.
  const effectFrame = imageEffectFrame(bitmap);
  const source = tileSourceExtent(
    intrinsicSize?.width ?? effectFrame?.width ?? bitmap.width,
    intrinsicSize?.height ?? effectFrame?.height ?? bitmap.height,
    srcRect,
  );
  // A blip without an authored DPI uses the 96-DPI EMU-per-px basis.
  const pixelToEmu = EMU_PER_PX * 96 / dpi;
  const tileW = source.width * pixelToEmu * (tile.sx ?? 1) * scale;
  const tileH = source.height * pixelToEmu * (tile.sy ?? 1) * scale;
  if (![tileW, tileH].every(v => Number.isFinite(v) && v > 0)) {
    throw new OoxmlError('unsupported-image-effect', 'Unrepresentable picture tile size');
  }

  const flipX = tile.flip === 'x' || tile.flip === 'xy';
  const flipY = tile.flip === 'y' || tile.flip === 'xy';

  // Build the repeating cell. Without flip it is one tile; with flip it is a
  // 2×2 block whose neighbours are mirrored, so the seam between repeats is a
  // mirror line (PowerPoint's tile-flip behaviour).
  const cellW = tileW * (flipX ? 2 : 1);
  const cellH = tileH * (flipY ? 2 : 1);
  // createAuxCanvas rounds each requested axis up. Charge the actual allocation,
  // not the fractional geometry, so two individually-safe fractions cannot
  // cross the retained scratch-area limit after independent ceil operations.
  if (!Number.isFinite(cellW) || !Number.isFinite(cellH)) {
    throw new OoxmlError('unsupported-image-effect', 'Unrepresentable picture tile cell');
  }
  // Preserve the previous rasterization for cells that fit: draw at the
  // authored size into the ceil-sized canvas and repeat those integer pixels.
  // Normalizing even fractional cells to their exact extent changes sampling
  // and seam placement. Only cells previously omitted use the bounded path.
  let scratchW = Math.max(1, Math.ceil(cellW));
  let scratchH = Math.max(1, Math.ceil(cellH));
  const oversized = scratchW > MAX_CANVAS_DIMENSION || scratchH > MAX_CANVAS_DIMENSION
    || scratchW > Math.floor(MAX_CANVAS_AREA / scratchH);
  if (oversized) {
    // Raster size is resource policy, not a DrawingML geometry limit. Avoid
    // upsampling small sources; the pattern transform restores the authored
    // extent (§20.1.8.58), including mirrored-neighbour cadence.
    scratchW = Math.min(MAX_CANVAS_DIMENSION,
      Math.max(1, Math.ceil(Math.min(cellW, source.width * (flipX ? 2 : 1)))));
    scratchH = Math.min(MAX_CANVAS_DIMENSION,
      Math.max(1, Math.ceil(Math.min(cellH, source.height * (flipY ? 2 : 1)))));
    if (scratchW * scratchH > MAX_CANVAS_AREA) {
      const reduction = Math.sqrt(MAX_CANVAS_AREA / (scratchW * scratchH));
      scratchW = Math.max(1, Math.floor(scratchW * reduction));
      scratchH = Math.max(1, Math.floor(scratchH * reduction));
    }
  }
  const rasterScaleX = oversized ? scratchW / cellW : 1;
  const rasterScaleY = oversized ? scratchH / cellH : 1;
  const aux = createAuxCanvas(scratchW, scratchH);
  if (!aux) throw new OoxmlError('unsupported-image-effect', 'Picture tile surface unavailable');
  const actx = aux.getContext('2d') as CanvasRenderingContext2D | null;
  if (!actx) throw new OoxmlError('unsupported-image-effect', 'Picture tile surface unavailable');

  actx.scale(rasterScaleX, rasterScaleY);
  const drawCell = (cx: number, cy: number, mx: boolean, my: boolean) => {
    actx.save();
    actx.translate(cx + (mx ? tileW : 0), cy + (my ? tileH : 0));
    actx.scale(mx ? -1 : 1, my ? -1 : 1);
    drawImageCropped(actx, bitmap, srcRect, 0, 0, tileW, tileH);
    actx.restore();
  };
  // A CT_Blip effect outset (blur grow, glow, shadow) overlaps neighbouring
  // tiles (§20.1.8.58 repeats the authored frame). The pattern cell is one
  // period, so draw every neighbour whose outset reaches it, wrapped by whole
  // cells; the period itself is unchanged.
  const reach = imageEffectOutsetPeriods(bitmap, srcRect != null);
  const padCellsX = Math.ceil(reach.x / (flipX ? 2 : 1));
  const padCellsY = Math.ceil(reach.y / (flipY ? 2 : 1));
  const wrapDraws = (2 * padCellsX + 1) * (2 * padCellsY + 1) * (flipX ? 2 : 1) * (flipY ? 2 : 1);
  if (!Number.isSafeInteger(wrapDraws) || wrapDraws > MAX_IMAGE_EFFECT_PASSES * MAX_IMAGE_EFFECT_PASSES) {
    aux.width = 0;
    throw new OoxmlDecodedImageLimitError('image-effect-work', MAX_IMAGE_EFFECT_PASSES * MAX_IMAGE_EFFECT_PASSES,
      Number.isSafeInteger(wrapDraws) ? wrapDraws : Number.MAX_SAFE_INTEGER);
  }
  // Each wrapped draw can touch the whole scratch cell; charge that pixel work
  // against the shared effect work ceiling before drawing (resource policy).
  const wrapWork = wrapDraws > (flipX ? 2 : 1) * (flipY ? 2 : 1) ? wrapDraws * scratchW * scratchH : 0;
  if (!Number.isSafeInteger(wrapWork) || wrapWork > MAX_IMAGE_EFFECT_PIXEL_WORK) {
    aux.width = 0;
    throw new OoxmlDecodedImageLimitError('image-effect-work', MAX_IMAGE_EFFECT_PIXEL_WORK,
      Number.isSafeInteger(wrapWork) ? wrapWork : Number.MAX_SAFE_INTEGER);
  }
  for (let j = -padCellsY; j <= padCellsY; j++) {
    for (let i = -padCellsX; i <= padCellsX; i++) {
      const ox = i * cellW, oy = j * cellH;
      // Top-left tile is always un-mirrored; mirror the X/Y neighbours.
      drawCell(ox, oy, false, false);
      if (flipX) drawCell(ox + tileW, oy, true, false);
      if (flipY) drawCell(ox, oy + tileH, false, true);
      if (flipX && flipY) drawCell(ox + tileW, oy + tileH, true, true);
    }
  }

  const pattern = ctx.createPattern(aux as unknown as CanvasImageSource, 'repeat');
  if (!pattern) throw new OoxmlError('unsupported-image-effect', 'Picture tile surface unavailable');

  // Phase: register the grid against the alignment anchor, then add tx/ty.
  // PowerPoint registers an omitted algn at the top-left. CT_TileInfoProperties
  // itself declares no schema default, so keep this host observation here rather
  // than normalizing it in the shared OOXML parser.
  const { ax, ay } = tileAnchorOffset(tile.algn ?? 'tl', canvasW, canvasH, tileW, tileH);
  const px = ax + emuToPx(tile.tx ?? 0, scale);
  const py = ay + emuToPx(tile.ty ?? 0, scale);
  if (![px, py].every(Number.isFinite)) throw new OoxmlError('unsupported-image-effect', 'Unrepresentable picture tile phase');
  // `setTransform` exists where DOMMatrix is available (browser + skia-canvas).
  // The translate aligns a cell origin with (px, py); `repeat` covers the box.
  if (typeof pattern.setTransform === 'function' && typeof DOMMatrix !== 'undefined') {
    pattern.setTransform(new DOMMatrix().translateSelf(px, py).scaleSelf(1 / rasterScaleX, 1 / rasterScaleY));
    ctx.fillStyle = pattern;
    ctx.fillRect(coverage.x, coverage.y, coverage.w, coverage.h);
  } else {
    // Fallback: bake the phase into the fill origin by translating the context.
    ctx.save();
    ctx.translate(px, py);
    ctx.scale(1 / rasterScaleX, 1 / rasterScaleY);
    ctx.fillStyle = pattern;
    ctx.fillRect((coverage.x - px) * rasterScaleX, (coverage.y - py) * rasterScaleY,
      coverage.w * rasterScaleX, coverage.h * rasterScaleY);
    ctx.restore();
  }
  return true;
}

type PreparedShapeFill =
  | { image: SvgImageSource; intrinsicSize?: Readonly<{ width: number; height: number }> }
  // The optional TIFF codec is absent, or the blip is a QuickDraw PICT this
  // library does not decode: paint the unavailable-image marker inside the
  // geometry, as the picture path does (paintUnavailablePicture).
  | { unavailable: 'tiff' | 'pict' };

/** Key of one prepared (decoded + pixel-transformed) shape blip. The decode
 * applies the CT_Blip effects (§20.1.8.13) in document order, so the key must
 * carry the complete ordered transform, not only the source path: two shapes
 * that share a PNG but differ in grayscl/biLevel/clrChange/lum/duotone need
 * distinct prepared images. `imagePlanKey` is the same path + ordered-effect
 * key the decode cache uses. */
function shapeFillKey(fill: ImageFill, widthEmu: number, heightEmu: number, host: BlipHostOrientation = {}): string {
  return JSON.stringify([
    fill.svgImagePath ?? null,
    // A source crop sends an SVG/PNG pair to the raster copy at preparation;
    // keep cropped and uncropped uses of one pair apart so an uncropped use
    // still gets the vector original.
    fill.svgImagePath ? fill.srcRect != null : null,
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
 * `stretch`, and the two are mutually exclusive. The parser completes an
 * omitted mode through the MS-OI29500 §20.1.8(a) inheritance chain (base
 * default `tile`), so a parsed shape fill always carries one. A schema-invalid
 * tile+stretch pair still fails closed here, the same rule as the core chart
 * picture-fill path. */
function shapeImageFillModeIsPaintable(fill: ImageFill): boolean {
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
  if ('unavailable' in prepared) {
    ctx.save();
    try {
      ctx.clip(evenOdd ? 'evenodd' : 'nonzero');
      paintOptionalImagePlaceholder(ctx, prepared.unavailable, { x, y, width: w, height: h });
    } finally {
      ctx.restore();
    }
    return true;
  }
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
          fill.dpi && fill.dpi > 0 ? fill.dpi : 96,
          { x: (w - coverW) / 2, y: (h - coverH) / 2, w: coverW, h: coverH },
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

function applyShadow(ctx: CanvasRenderingContext2D, shadow: Shadow | null, scale: number) {
  if (!shadow) return;
  const dirRad = (shadow.dir * Math.PI) / 180;
  const dist = emuToPx(shadow.dist, scale);
  ctx.shadowColor = hexToRgba(shadow.color, shadow.alpha);
  ctx.shadowBlur = 0;
  ctx.shadowOffsetX = Math.cos(dirRad) * dist;
  ctx.shadowOffsetY = Math.sin(dirRad) * dist;
}

/**
 * ECMA-376 §20.1.8.17 — apply glow as a coloured halo. The Canvas shadow
 * primitive is a fine fit: zero offset + the glow's blur radius produces a
 * symmetric coloured blur centred on every drawn pixel.
 */
function applyGlow(ctx: CanvasRenderingContext2D, glow: Glow | null | undefined, scale: number) {
  if (!glow) return;
  ctx.shadowColor = hexToRgba(glow.color, glow.alpha);
  ctx.shadowBlur = emuToPx(glow.radius, scale);
  ctx.shadowOffsetX = 0;
  ctx.shadowOffsetY = 0;
}

function clearShadow(ctx: CanvasRenderingContext2D) {
  ctx.shadowColor = 'transparent';
  ctx.shadowBlur = 0;
  ctx.shadowOffsetX = 0;
  ctx.shadowOffsetY = 0;
}

// ── WordArt paired-edge warp: piecewise-affine strip subdivision ─────────────
//
// Each glyph is drawn as a stack of vertical STRIPS, every strip re-issuing
// `fillText` under its own affine with a clip rect bounding the strip's share
// of the glyph advance. Drawing VECTOR text per strip (instead of slicing a
// pre-rasterised glyph bitmap, as an earlier revision did) rasterises the
// glyph at the strip's final device transform, which kills three
// bitmap-transfer artifact classes a real browser exposed: blur from
// re-magnifying a raster (vScale stretches up to ~4×), glyph parts cut by the
// offscreen slab rectangle, and detached hairlines from stretched source-edge
// antialiasing. It also needs no auxiliary canvas at all, so the draw works
// identically on the main thread, in a worker, and under headless node.

// BASE strip width in DEVICE px — the coarse first guess only; the adaptive
// deviation loop below is what actually guarantees accuracy. Width alone bounds
// just the chord-vs-curve error of the BASELINE curve (∝ width², sub-pixel at
// 8 px for every preset), but NOT the error away from the baseline: a slab
// corner at distance d from the baseline anchor is additionally misplaced by
// the angle/vScale mismatch across the strip (≈ d·Δangle + |y|·ΔvScale), which
// at 8 px width is measured at ~0.7 px (Inflate) to ~0.2 px (Wave1/Chevron) at
// the baseline but grows to several px at the em-box extremes (Wave1 ≈2.4,
// Button ≈5.9) and tens of px on high-curvature ring/pour families
// (CirclePour ≈11, CanUp ≈44 at em-box edges) — the strips fan apart into
// radial slivers. Hence the width criterion is only the starting k; the
// deviation-driven refinement below subdivides until every painted corner is
// within WARP_STRIP_DEVIATION_BUDGET_DEVICE_PX of the exact envelope map.
const WARP_STRIP_DEVICE_PX = 8;
// Extend each strip's CLIP rect by 1 device px into its neighbour on each
// side. Two abutting clip edges antialiased in separate fill passes leave the
// classic shared-edge coverage dip (each pass covers the boundary pixel
// partially; src-over of two ~50 % coverages of colour C over white composes
// to ~0.75·C, a faint light seam through every glyph) — and the two edges can
// additionally diverge by up to 2·budget at the ink extremes. Overlapping the
// clips makes strip i paint the boundary band at FULL coverage before strip
// i+1's partial-coverage edge lands on top; painting the same opaque colour
// over itself is idempotent, so the seam vanishes. That idempotence only holds
// for an OPAQUE composite: a translucent fill (alpha < 1, from an 8-digit
// RRGGBBAA run colour or an inherited shape opacity) composes the 2-px band
// TWICE and darkens it (issue #879 — a visible pinstripe/moiré). The translucent
// branch of drawWarpedGlyphStrips fixes that by painting the strips OPAQUE into a
// per-glyph device-resolution layer (where the overlap is idempotent again) and
// compositing the layer ONCE with the effective alpha. The overlap is symmetric,
// so it does not bias the mapping.
const WARP_STRIP_OVERLAP_DEVICE_PX = 1;
// Max deviation (device px) of any painted slab corner from the EXACT envelope
// map, enforced by the adaptive loop. Derivation: the true map places the
// glyph's vertical ruling at flat-x b onto Q(b, y) = A(u_b)·(0, y), where A(u)
// is the envelope's local frame at u (anchor T(u)+bandFrac·gap, advance-axis
// angle, gap shear/scale — exactly what warpGlyphTransform returns). A strip
// centred at c paints that same ruling at S(b, y) = A(u_c)·(b−c, y). The
// deviation |S−Q| at the slab's four corners (both strip edges × slab
// top/bottom) is the exact per-strip error of the piecewise-affine map — it
// contains ALL mismatch components at once: rotational fan-out d·Δangle
// (dominant on rings/pours, whose tangent sweeps up to ~345°), vertical-scale
// slide |y|·ΔvScale (dominant on textButton, whose mean-tangent angle is
// constant 0 so a pure angle criterion would miss it), and the baseline chord
// error. Two adjacent strips each deviate ≤ budget from the SAME true ruling at
// their shared boundary, so their mutual divergence is ≤ 2·budget = the
// 2 device px their overlapping clips share — i.e. budget 1 is the largest
// value the clip overlap provably covers. Every quantity is geometric; no
// preset branch.
const WARP_STRIP_DEVIATION_BUDGET_DEVICE_PX = 1;
// Hard cap on strips per glyph, bounding draw cost for extreme geometry (one
// glyph sweeping a large arc of a ring at high em-height). At the cap the
// residual deviation is reported by the loop's last measurement and the seam
// stays proportional (a full-ring glyph at ~250 device px em-height measures a
// few px — degraded but bounded, and localized to that pathological glyph).
const WARP_STRIP_MAX_PER_GLYPH = 256;

/**
 * Draw one glyph across a PAIRED-EDGE warp envelope as a stack of vertical
 * strips (piecewise-affine approximation of the envelope map, ECMA-376
 * §20.1.9.19).
 *
 * The #866 per-glyph transform samples the envelope's local Jacobian at a SINGLE
 * u (the glyph centre) and applies one affine (rotate + shear + non-uniform
 * scale) to the whole glyph. That is exact only where the map is locally affine;
 * on Inflate/Deflate the vertical stretch `vScale` varies WITHIN a glyph (the
 * top/bottom edges are mirror-symmetric so the gap stays vertical — shear 0,
 * angle 0 — but the gap MAGNITUDE peaks at the centre and shrinks toward the
 * ends), which a single affine cannot represent: it leaves the glyph uniformly
 * scaled instead of stretched more where the envelope is taller. PowerPoint maps
 * the glyph OUTLINE continuously through `P(u,v) = (1−v)·T(u) + v·B(u)`, so a
 * wide glyph leans/stretches asymmetrically across its own width.
 *
 * Subdividing the glyph into narrow strips and mapping each strip by the Jacobian
 * at ITS centre-u converges to that continuous map as the strip count grows (the
 * general solution — no preset special-casing). The count is chosen ADAPTIVELY:
 * from a base width criterion, strips double until every painted corner deviates
 * from the exact envelope map by at most 1 device px (see
 * WARP_STRIP_DEVIATION_BUDGET_DEVICE_PX), so high-curvature envelopes (rings,
 * pours — tangent sweep up to ~345°) subdivide as finely as they need while flat
 * ones stay coarse.
 *
 * Each strip re-issues `fillText` under its own affine, clipped to the strip's
 * share of the glyph advance. The clip rect is expressed in GLYPH-LOCAL
 * (flat-advance) coordinates, so adjacent strips cut the glyph at the same
 * flat-x boundary; the text itself is rasterised by the canvas at the strip's
 * final device-space transform — full device resolution, no intermediate
 * bitmap. The clip is effectively unbounded vertically (the subdivision is
 * horizontal only) and the OUTER edges of a glyph's first/last strips are
 * unbounded outward, so side-bearing overhang ink (italic tails, swashes)
 * rides the end strips instead of being cut at the advance box.
 *
 * `chW` is the glyph's flat advance (css px, incl. letter-spacing `ls`);
 * `flatX0` is the glyph's flat left edge along the whole line (css px). The
 * remaining args mirror the per-glyph draw: `hScale` stretches flat ink to the
 * box width, `warpBoxH`/`bandFrac` drive `warpGlyphTransform`, `boxX`/`boxY`
 * are the shape origin, `totalW`/`followScale` map flat-x to the envelope
 * fraction u. `ctx.font` / `ctx.fillStyle` must already be set for this glyph
 * (save/restore around each strip preserves them).
 */
function drawWarpedGlyphStrips(
  ctx: CanvasRenderingContext2D,
  ch: string,
  ls: number,
  chW: number,
  devScale: number,
  env: WarpEnvelope,
  flatX0: number,
  totalW: number,
  followScale: number,
  hScale: number,
  warpBoxH: number,
  bandFrac: number,
  boxX: number,
  boxY: number,
  paint: TextPaint,
  resolveAuxPaint?: (target: CanvasRenderingContext2D) => TextPaint,
  strokeWidth = 0,
  useWarpFrame = false,
): void {
  if (chW <= 0) return;
  // Ink extremes about the baseline (css px), from real metrics — this is where
  // the deviation budget must hold, since that is where ink actually lands.
  // Fallbacks keep degenerate metrics safe (mirrors the flat renderer).
  const m = ctx.measureText(ch);
  const asc = m.actualBoundingBoxAscent > 0 ? m.actualBoundingBoxAscent : chW;
  const desc = m.actualBoundingBoxDescent > 0 ? m.actualBoundingBoxDescent : chW * 0.25;
  // Horizontal ink extremes about the pen origin (css px). Used only to bound the
  // translucent compositing layer (issue #879) tightly around real ink, so
  // side-bearing overhang on the outward-unbounded end strips still fits.
  const inkL = m.actualBoundingBoxLeft > 0 ? m.actualBoundingBoxLeft : 0;
  const inkR = m.actualBoundingBoxRight > 0 ? m.actualBoundingBoxRight : chW;

  // ── Adaptive strip count ──────────────────────────────────────────────────
  // Start from the width criterion (one strip per WARP_STRIP_DEVICE_PX of the
  // glyph's WARPED advance, chW·hScale·devScale), then DOUBLE the count until
  // every painted ink corner is within the deviation budget of the exact
  // envelope map (see WARP_STRIP_DEVIATION_BUDGET_DEVICE_PX for the formula and
  // why the budget ties to the clip overlap). Deviation from the smooth part of
  // the envelope halves with each doubling (it is ∝ the strip's u-span to first
  // order), so the loop converges in a few steps for arcs of any curvature —
  // this is what keeps high-curvature ring/pour envelopes (tangent sweep up to
  // ~345°) contiguous instead of fanning into radial slivers. If a doubling
  // fails to reduce the deviation by ≥ 25 %, the residual sits at a C0 corner of
  // the envelope itself (e.g. the chevron apex): the true map genuinely creases
  // there, refinement can only narrow the affected band — keep the finer
  // partition and stop rather than spinning to the cap.
  const warpedAdvDev = chW * hScale * devScale;
  let k = Math.min(
    WARP_STRIP_MAX_PER_GLYPH,
    Math.max(1, Math.round(warpedAdvDev / WARP_STRIP_DEVICE_PX)),
  );
  const build = (count: number): WarpStrip[] =>
    buildWarpStrips(count, env, chW, flatX0, totalW, followScale, warpBoxH, bandFrac);
  let strips = build(k);
  let dev = maxWarpStripDeviationDev(
    strips, env, flatX0, totalW, followScale, warpBoxH, bandFrac, hScale, devScale, -asc, desc,
  );
  while (dev > WARP_STRIP_DEVIATION_BUDGET_DEVICE_PX && k < WARP_STRIP_MAX_PER_GLYPH) {
    const k2 = Math.min(WARP_STRIP_MAX_PER_GLYPH, k * 2);
    const strips2 = build(k2);
    const dev2 = maxWarpStripDeviationDev(
      strips2, env, flatX0, totalW, followScale, warpBoxH, bandFrac, hScale, devScale, -asc, desc,
    );
    if (dev2 >= dev * 0.75) {
      // Not converging: C0 crease in the envelope (see above). The finer
      // partition still localizes the crease to a narrower strip — keep it.
      strips = strips2;
      break;
    }
    k = k2;
    strips = strips2;
    dev = dev2;
  }

  // Vertical clip extent: the subdivision is horizontal only, so the clip's
  // sole job is to bound x. ±10⁴ css px is four orders of magnitude beyond any
  // glyph's extent (so no ink is ever cut in y), kept finite only so the
  // rasterizer's float precision on the boundary line stays sub-thousandth-px.
  const CLIP_Y = 1e4;
  // Clip overlap in glyph-local flat units: the local x axis is scaled by
  // hScale (then the canvas dpr) on the way to device px, so this makes the
  // painted overlap WARP_STRIP_OVERLAP_DEVICE_PX device px wide.
  const ov = WARP_STRIP_OVERLAP_DEVICE_PX / (hScale * devScale);

  const last = strips.length - 1;
  // Glyph-local clip interval [x0, x1] of strip `i` (flat css px, origin at the
  // strip centre): interior boundaries sit at the shared s0/s1 (± the overlap);
  // the outer edges of the first/last strips are unbounded so side-bearing
  // overhang ink is not cut.
  const stripClipX0 = (i: number, s0: number, centre: number): number =>
    i === 0 ? -CLIP_Y : s0 - centre - ov;
  const stripClipX1 = (i: number, s1: number, centre: number): number =>
    i === last ? CLIP_Y : s1 - centre + ov;

  // Paint the whole strip stack onto `target` in `fillStyle`. The transform
  // chain per strip is the single-affine per-glyph draw anchored at the STRIP
  // centre so vScale/shear/angle track this slice's u.
  const paintStrips = (target: CanvasRenderingContext2D, fillStyle: TextPaint): void => {
    if (strokeWidth > 0) {
      target.strokeStyle = fillStyle;
      target.lineWidth = strokeWidth;
      target.lineJoin = 'round';
    } else {
      target.fillStyle = fillStyle;
    }
    for (let i = 0; i <= last; i++) {
      const { s0, s1, g } = strips[i];
      const centre = (s0 + s1) / 2;
      target.save();
      target.translate(boxX + g.x, boxY + g.y);
      target.rotate(g.angle);
      if (g.shear !== 0) target.transform(1, 0, g.shear, 1, 0, 0);
      if (hScale !== 1 || g.vScale !== 1) target.scale(hScale, g.vScale);
      target.beginPath();
      const x0 = stripClipX0(i, s0, centre);
      const x1 = stripClipX1(i, s1, centre);
      target.rect(x0, -CLIP_Y, x1 - x0, 2 * CLIP_Y);
      target.clip();
      // Pen origin sits at local −centre; the ls/2 shift centres the ink inside
      // its letter-spaced advance, matching the flat draw's origin convention.
      if (strokeWidth > 0) target.strokeText(ch, -centre + ls / 2, 0);
      else target.fillText(ch, -centre + ls / 2, 0);
      target.restore();
    }
  };

  // ── Composite path selection (issue #879) ──────────────────────────────────
  // The overlapping strip clips are idempotent only for a FULLY OPAQUE composite.
  // Effective opacity = the fill's own alpha × the inherited ctx.globalAlpha
  // (shape opacity). When both are 1 the direct draw is exact and byte-identical
  // to the pre-#879 path — the overwhelmingly common WordArt case, zero
  // allocation. Otherwise the 1-device-px overlap band would double-compose and
  // darken, so route through the layer below.
  const fillAlpha = typeof paint === 'string' ? rgbaAlpha(paint) : 1;
  const destAlpha = typeof ctx.globalAlpha === 'number' ? ctx.globalAlpha : 1;
  if (typeof paint === 'string' && fillAlpha >= 1 && destAlpha >= 1) {
    paintStrips(ctx, paint);
    return;
  }
  if (fillAlpha <= 0 || destAlpha <= 0) return; // fully transparent — nothing to draw

  // Translucent: paint the strips OPAQUE into a per-glyph device-resolution layer
  // (so the overlap band is idempotent again) and composite the layer ONCE with
  // the effective alpha. The layer is rasterised under the SAME device transform
  // as the live canvas, so there is no re-magnification of any raster — the fix
  // the issue calls for. Falls back to the direct draw (today's slightly darker
  // band) when no auxiliary canvas or live transform is available (a headless
  // mock ctx), which is never pixel-verified anyway.
  const base = typeof ctx.getTransform === 'function' ? ctx.getTransform() : null;
  if (!base) {
    paintStrips(ctx, paint);
    return;
  }

  // Device-space AABB of the actual ink: per strip, the visible ink is the
  // measured ink rectangle intersected with the strip's clip interval, mapped
  // through the strip affine and the live (css→device) transform. Bounding by
  // measured ink — not the ±CLIP_Y clip — keeps the layer glyph-tight.
  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (let i = 0; i <= last; i++) {
    const { s0, s1, g } = strips[i];
    const centre = (s0 + s1) / 2;
    const textX = -centre + ls / 2;
    const x0 = Math.max(stripClipX0(i, s0, centre), textX - inkL);
    const x1 = Math.min(stripClipX1(i, s1, centre), textX + inkR);
    if (x1 <= x0) continue; // no ink in this strip's clip
    for (const [lx, ly] of [
      [x0, -asc],
      [x1, -asc],
      [x0, desc],
      [x1, desc],
    ] as const) {
      const p = mapWarpLocalPoint(g, hScale, lx, ly);
      const cx = boxX + p.x;
      const cy = boxY + p.y;
      const dx = base.a * cx + base.c * cy + base.e;
      const dy = base.b * cx + base.d * cy + base.f;
      if (dx < minX) minX = dx;
      if (dx > maxX) maxX = dx;
      if (dy < minY) minY = dy;
      if (dy > maxY) maxY = dy;
    }
  }
  if (!(maxX > minX && maxY > minY)) return; // no ink mapped — nothing to composite

  const pad = 2 + strokeWidth * devScale; // AA and outline around the ink AABB
  const originX = Math.floor(minX - pad);
  const originY = Math.floor(minY - pad);
  const layerW = Math.ceil(maxX + pad) - originX;
  const layerH = Math.ceil(maxY + pad) - originY;
  // Only the gradient warp-frame mask is size-guarded; other layers keep
  // their previous unconditional allocation (and its #879 overlap handling).
  const aux = !useWarpFrame
    || (layerW <= MAX_CANVAS_DIMENSION && layerH <= MAX_CANVAS_DIMENSION && layerW * layerH <= MAX_CANVAS_AREA)
    ? createAuxCanvas(layerW, layerH) : null;
  const auxCtx = aux ? (aux.getContext('2d') as CanvasRenderingContext2D | null) : null;
  if (!aux || !auxCtx) {
    paintStrips(ctx, paint);
    return;
  }
  // The layer's own transform is the live transform translated by −origin (a
  // pure device-space shift, so it just subtracts origin from the base
  // translation — no DOMMatrix multiply needed), placing device pixels on the
  // same grid as the main canvas but offset into the layer.
  auxCtx.font = ctx.font;
  auxCtx.textAlign = 'left';
  auxCtx.textBaseline = 'alphabetic';
  auxCtx.setTransform(base.a, base.b, base.c, base.d, base.e - originX, base.f - originY);
  if (typeof paint === 'string') {
    paintStrips(auxCtx, opaqueRgba(paint));
  } else if (useWarpFrame) {
    paintStrips(auxCtx, '#fff');
    colorGlyphMask(auxCtx, layerW, layerH, paint);
  } else {
    // A patterned warp can have translucent cells. Build the overlapping strip
    // stack as one opaque glyph mask, then colour that mask once on the slide
    // grid. This avoids double-compositing where adjacent strip clips overlap.
    paintStrips(auxCtx, '#fff');
    auxCtx.save();
    auxCtx.setTransform(1, 0, 0, 1, 0, 0);
    auxCtx.globalCompositeOperation = 'source-in';
    withInheritedPatternScope(ctx, auxCtx, () => {
      auxCtx.fillStyle = resolveAuxPaint?.(auxCtx) ?? paint;
      auxCtx.fillRect(0, 0, layerW, layerH);
    }, { x: originX, y: originY });
    auxCtx.restore();
  }

  // Composite the opaque layer once at the effective alpha, at identity so the
  // (already device-oriented) layer blits 1:1. save/restore preserves the live
  // transform, clip, and globalAlpha for the next glyph.
  ctx.save();
  ctx.setTransform(1, 0, 0, 1, 0, 0);
  ctx.globalAlpha = destAlpha * fillAlpha;
  ctx.drawImage(aux, originX, originY);
  ctx.restore();
}

/** Alpha (0..1) of an `rgb()/rgba()` colour string. The pptx text pipeline emits
 *  colours via {@link hexToRgba} (`rgba(r,g,b,a)`); a 3-component `rgb()` or any
 *  unparseable value is treated as opaque so it never routes into the #879 layer. */
function rgbaAlpha(color: string): number {
  const m = /^rgba?\(\s*[\d.]+\s*,\s*[\d.]+\s*,\s*[\d.]+\s*,\s*([\d.]+)\s*\)$/i.exec(color);
  if (!m) return 1;
  const a = parseFloat(m[1]);
  return Number.isFinite(a) ? Math.min(1, Math.max(0, a)) : 1;
}

/** Drop the alpha channel of an `rgb()/rgba()` colour, yielding an opaque
 *  `rgb(r,g,b)`. Used to paint the #879 compositing layer at full opacity. */
function opaqueRgba(color: string): string {
  const m = /^rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)/i.exec(color);
  return m ? `rgb(${m[1]}, ${m[2]}, ${m[3]})` : color;
}

/** One strip of a glyph: flat sub-range `[s0, s1]` (css px from the glyph's flat
 *  left edge / pen origin) and the envelope frame sampled at its centre-u. */
interface WarpStrip {
  s0: number;
  s1: number;
  g: WarpGlyphTransform;
}

/** Uniform-in-u partition of a glyph's advance into `k` strips, each carrying
 *  the envelope frame at its own centre-u. */
function buildWarpStrips(
  k: number,
  env: WarpEnvelope,
  chW: number,
  flatX0: number,
  totalW: number,
  followScale: number,
  warpBoxH: number,
  bandFrac: number,
): WarpStrip[] {
  const strips: WarpStrip[] = new Array(k);
  for (let j = 0; j < k; j++) {
    const s0 = (j / k) * chW;
    const s1 = ((j + 1) / k) * chW;
    const u = ((flatX0 + (s0 + s1) / 2) / totalW) * followScale;
    strips[j] = { s0, s1, g: warpGlyphTransform(env, u, warpBoxH, bandFrac) };
  }
  return strips;
}

/** Apply a strip's affine (scale → shear → rotate → translate, the same chain
 *  the draw path pushes onto the canvas) to a strip-local css point. */
function mapWarpLocalPoint(
  g: WarpGlyphTransform,
  hScale: number,
  x: number,
  y: number,
): { x: number; y: number } {
  const sx = x * hScale;
  const sy = y * g.vScale;
  const hx = sx + g.shear * sy;
  const c = Math.cos(g.angle);
  const s = Math.sin(g.angle);
  return { x: g.x + c * hx - s * sy, y: g.y + s * hx + c * sy };
}

/**
 * Worst-case deviation (device px) of the strips' painted slab corners from the
 * EXACT envelope map — the quantity the adaptive loop drives under the budget.
 *
 * For each strip edge b (a boundary of the flat sub-range), the exact map
 * places the glyph ruling at `Q(b, y) = A(u_b)·(0, y)` — the envelope frame
 * sampled AT the boundary — while the strip paints it at
 * `S(b, y) = A(u_centre)·(b − centre, y)`. `|S − Q|` is evaluated at the slab's
 * top and bottom (`yTop`/`yBot`, css, baseline-relative) for both edges of
 * every strip; the max over all of them bounds every painted pixel's error
 * (corners are the extreme points of an affine image of a rectangle).
 */
function maxWarpStripDeviationDev(
  strips: WarpStrip[],
  env: WarpEnvelope,
  flatX0: number,
  totalW: number,
  followScale: number,
  warpBoxH: number,
  bandFrac: number,
  hScale: number,
  devScale: number,
  yTop: number,
  yBot: number,
): number {
  let max = 0;
  for (const strip of strips) {
    const centre = (strip.s0 + strip.s1) / 2;
    for (const b of [strip.s0, strip.s1]) {
      const uB = ((flatX0 + b) / totalW) * followScale;
      const gB = warpGlyphTransform(env, uB, warpBoxH, bandFrac);
      for (const y of [yTop, yBot]) {
        const q = mapWarpLocalPoint(gB, hScale, 0, y);
        const p = mapWarpLocalPoint(strip.g, hScale, b - centre, y);
        const d = Math.hypot(p.x - q.x, p.y - q.y) * devScale;
        if (d > max) max = d;
      }
    }
  }
  return max;
}

/**
 * Render a WordArt text body through its `<a:prstTxWarp>` envelope (ECMA-376
 * §20.1.9.19). Canvas 2D cannot deform glyph outlines, so this is the standard
 * PER-GLYPH approximation: the text is laid out flat (reusing
 * {@link layoutParagraph} so run font/size/colour resolution is identical to the
 * normal path), then each glyph is placed against the preset's flattened
 * envelope via {@link warpGlyphTransform} and drawn with a local
 * translate/rotate/scale.
 *
 * The envelope spans the shape's box (minus insets). Text is fitted to that
 * width: a glyph whose centre sits at horizontal fraction `u` of the total text
 * width is mapped to the envelope point at `u`. Multiple lines stack vertically
 * inside the box, each occupying its own horizontal band of the envelope's
 * height — enough for the common single-line WordArt title.
 *
 * onTextRun is intentionally NOT invoked here: the transparent text-selection
 * overlay assumes axis-aligned run boxes, which per-glyph warped text violates.
 * Warped WordArt is decorative; skipping the overlay leaves it unselectable
 * rather than mis-boxed. This is called only when a warp preset is present, so
 * all non-WordArt text keeps its overlay.
 */
function renderWarpedText(
  ctx: CanvasRenderingContext2D,
  body: TextBody,
  preset: string,
  adj: number[],
  bx: number,
  by: number,
  bw: number,
  bh: number,
  scale: number,
  defaultColor: string,
  rc: RenderContext,
): void {
  // The warp envelope spans the FULL shape bounding box, NOT the text rect
  // inset by lIns/tIns/rIns/bIns. The preset guide formulas (ECMA-376
  // §20.1.9.19 / presetTextWarpDefinitions.xml) are written against the
  // shape's `w`/`h` built-ins, and PowerPoint's own PDF output of the warp
  // fixture confirms it: paired-edge warp ink spans 6.04–6.18in of a 6.2in
  // shape (insets would cap it at 6.0) and up to 1.48in of a 1.5in-tall one.
  const boxX = bx;
  const boxY = by;
  const boxW = Math.max(1, bw);
  const boxH = Math.max(1, bh);

  const env = buildWarpEnvelope(preset, adj, boxW, boxH);
  if (!env) return; // unknown preset — nothing to draw (caller already gated)

  const bodyDefaultBold = body.defaultBold ?? false;
  const bodyDefaultItalic = body.defaultItalic ?? false;
  const bodyDefaultFontSizePx = (body.defaultFontSize ?? 18) * PT_TO_EMU * scale;

  // Lay each paragraph out flat at the natural size (no wrap — WordArt fits the
  // shape width itself). Collect every line's segments in order.
  const lines: Array<{ line: LayoutLine; alignment: Paragraph['alignment']; baseline: number }> = [];
  let flatTop = 0;
  for (const para of body.paragraphs) {
    const paraDefaultFontSizePx =
      para.defFontSize != null ? para.defFontSize * PT_TO_EMU * scale : bodyDefaultFontSizePx;
    const paraDefaultColor = para.defColor ? hexToRgba(para.defColor) : defaultColor;
    const laid = layoutParagraph(
      ctx,
      para,
      Infinity, // no wrap: the envelope maps the whole run onto the width
      paraDefaultFontSizePx,
      paraDefaultColor,
      scale,
      0,
      bodyDefaultBold,
      bodyDefaultItalic,
      1.0,
      undefined,
      rc,
      0,
    );
    if (lines.length > 0) flatTop += (para.spaceBefore ?? 0) / 100 * PT_TO_EMU * scale;
    for (const line of laid) {
      const size = line.segments.reduce((max, seg) => Math.max(max, seg.sizePx), 0) || paraDefaultFontSizePx;
      // Same natural line box as ordinary PowerPoint text. The independent
      // flat/Follow Path Office controls cover 50–200%, fixed point spacing,
      // mixed sizes and paragraph gaps; no warp-specific pitch multiplier.
      const height = para.spaceLine?.type === 'pts'
        ? para.spaceLine.val * PT_TO_EMU * scale
        : size * 1.2 * (para.spaceLine ? para.spaceLine.val / 100000 : 1);
      lines.push({ line, alignment: para.alignment, baseline: flatTop + height * 0.8 });
      flatTop += height;
    }
    flatTop += (para.spaceAfter ?? 0) / 100 * PT_TO_EMU * scale;
  }
  if (lines.length === 0) return;

  ctx.save();
  ctx.textAlign = 'left';
  ctx.textBaseline = 'alphabetic';

  // Device scale folded into the live transform (dpr · slide scale), so glyph
  // bitmaps for the paired-edge strip path are rasterised at the same pixel
  // density as the canvas — no HiDPI blur. sqrt(|det|) of the transform's linear
  // part is dpr regardless of rotation/flip (same idiom as the scene3d/effect
  // offscreens). Computed LAZILY on the first paired-edge glyph only: single-edge
  // (Follow Path) warps never allocate an offscreen, and some unit tests drive a
  // mock ctx without getTransform, so the single-edge path must never touch it.
  let devScaleCache = -1;
  const getDevScale = (): number => {
    if (devScaleCache >= 0) return devScaleCache;
    const tf = typeof ctx.getTransform === 'function' ? ctx.getTransform() : null;
    const det = tf ? Math.abs(tf.a * tf.d - tf.b * tf.c) : 1;
    devScaleCache = det > 0 ? Math.sqrt(det) : 1;
    return devScaleCache;
  };

  const lineCount = lines.length;
  // Follow Path is not the paired-edge vertical-band operation in §20.1.9.19.
  // Office-produced controls show concentric ellipses: clockwise paths anchor
  // the last line, counterclockwise paths the first. Derive winding from the
  // authored path, not screen up/down (adjusted arches can cross either half).
  const p0 = env.top[0];
  const p1 = env.top[1];
  const clockwise = p0 && p1
    ? (p0.x - boxW / 2) * (p1.y - boxH / 2) - (p0.y - boxH / 2) * (p1.x - boxW / 2) > 0
    : true;
  const anchoredBaseline = lines[clockwise ? lineCount - 1 : 0]!.baseline;
  const hasWarpGradient = lines.some(({ line }) => line.segments.some(seg => seg.gradientFill));
  // PowerPoint control export: a paired-edge ramp spans the entire warp box;
  // Follow Path uses the axis-aligned ink bounds across all placed glyphs.
  let warpFrame = { x: boxX, y: boxY, w: boxW, h: boxH };
  const measureWarp = env.singleEdge && hasWarpGradient;
  let inkLeft = Infinity, inkTop = Infinity, inkRight = -Infinity, inkBottom = -Infinity;
  const paintLines: (() => void)[] = [];
  for (let li = 0; li < lineCount; li++) {
    const { line, alignment } = lines[li];
    // Per-line vertical band [v0, v1] of the envelope's height. One line fills
    // the whole band; multiple lines split it evenly top→bottom.
    const v0 = li / lineCount;
    const v1 = (li + 1) / lineCount;

    // Measure the line: total advance width, max font size, and the line's INK
    // extents (max actualBoundingBox ascent/descent over the segments). The ink
    // box — not the em box — is what PowerPoint normalises onto the envelope.
    let totalW = 0;
    let maxSize = 0;
    let maxA = 0; // ink ascent above the baseline
    let maxD = 0; // ink descent below the baseline
    for (const seg of line.segments) {
      if (seg.math) {
        totalW += seg.math.width;
        maxSize = Math.max(maxSize, seg.sizePx);
        maxA = Math.max(maxA, seg.math.ascent);
        maxD = Math.max(maxD, seg.math.descent);
        continue;
      }
      ctx.font = seg.font;
      const ls = seg.letterSpacingPx ?? 0;
      const m = ctx.measureText(seg.text);
      totalW += m.width + ls * codePointCount(seg.text);
      maxSize = Math.max(maxSize, seg.sizePx);
      if (m.actualBoundingBoxAscent > 0) maxA = Math.max(maxA, m.actualBoundingBoxAscent);
      if (m.actualBoundingBoxDescent > 0) maxD = Math.max(maxD, m.actualBoundingBoxDescent);
    }
    if (totalW <= 0) continue;
    // Empty manual lines affect authored baseline spacing, but have no glyphs
    // to map. Avoid rebuilding a sampled curve for them.
    const outset = env.singleEdge
      ? Math.max(0, clockwise ? anchoredBaseline - lines[li]!.baseline : lines[li]!.baseline - anchoredBaseline)
      : 0;
    const lineEnv = outset > 0
      ? buildWarpEnvelope(preset, adj, boxW + 2 * outset, boxH + 2 * outset) ?? env
      : env;

    // PowerPoint's WordArt semantics for the envelope (paired-edge) presets:
    // the FLAT text's INK RECTANGLE (totalW × ink height) is first STRETCHED to
    // fill the shape box, and the warp then bends that stretched rectangle
    // between the two edges. Measured against PowerPoint's own PDF of the warp
    // fixture (calibrated print scale), paired-edge ink spans 6.04–6.18in of
    // the 6.2in shape and up to 1.48in of the 1.5in one — i.e. the ink touches
    // the envelope edges. Passing the body height here instead would collapse
    // vScale = gap/boxH ≈ 1 and leave glyphs at their tiny natural size.
    //
    // - Vertical: the line's flat ink box (maxA+maxD px, measured — no 0.8em
    //   heuristic) maps to this line's SHARE of the local gap.
    //   warpGlyphTransform returns vScale = gap/boxHeight, so passing
    //   `inkH / (v1 - v0)` yields gap·(v1−v0)/inkH, and a baseline fraction of
    //   maxA/inkH pins the ink top to T(u) and the ink bottom to B(u).
    // - Horizontal: the glyph itself is widened by boxW/totalW (not just the
    //   spacing). Glyph centres sit Δu·boxW ≈ chW·hScale apart, so scaled
    //   glyphs tile the envelope without gaps or overlaps.
    //
    // Single-edge (arch/circle) presets keep natural glyph size: PowerPoint's
    // "Follow Path" semantics place the text at its NATURAL width along the
    // arc without stretching the glyphs (vScale stays 1 inside
    // warpGlyphTransform); they keep the flat renderer's 0.8 ascent fallback
    // for the baseline drop below the arc. A glyph's `u` fraction is scaled by
    // naturalWidth/arcLength via `followPathUScale`, and paragraph alignment
    // chooses where that compact segment sits on the path. Paired-edge presets
    // return scale 1 (they stretch the flat ink box to fill the envelope width).
    // Known limit: with hScale fixed at 1 and followPathUScale clamped to the
    // full path, single-edge text longer than its path keeps natural glyph size
    // while its glyph positions are compressed onto the path; glyphs are not
    // shrunk one by one. How PowerPoint fits overlength Follow Path text is not
    // reproduced and remains an unresolved difference.
    const inkH = maxA + maxD > 0 ? maxA + maxD : maxSize;
    const baselineFrac = env.singleEdge ? 0.8 : inkH > 0 ? maxA / inkH : 0.8;
    const hScale = env.singleEdge ? 1 : boxW / totalW;
    // `warpGlyphTransform` expects the FLAT line box height. For Follow Path
    // presets this determines only the small baseline-to-curve descent. Passing
    // the entire shape height displaced short text by tens of pixels normal to
    // the arc (and, after shape rotation, outside the intended ring segment).
    const warpBoxH = env.singleEdge ? inkH : inkH / (v1 - v0);
    // Follow Path: fraction of the arc the natural-width text actually spans.
    // 1 for paired-edge (no clamp); ≤1 for arch/circle.
    const followScale = followPathUScale(lineEnv, totalW);
    // A Follow Path warp keeps the text's natural arc length, but its paragraph
    // alignment still selects where that shorter segment sits on the path.
    // PowerPoint-generated circular diagrams commonly use centred paragraphs;
    // pinning every short label to stAng piles the labels onto a wedge edge.
    const followOffset = env.singleEdge
      ? (1 - followScale) * (alignment === 'r' ? 1 : alignment === 'ctr' ? 0.5 : 0)
      : 0;

    const bandFrac = env.singleEdge ? baselineFrac : v0 + baselineFrac * (v1 - v0);
    const placeGlyph = (pen: number, width: number) => {
      const u = followOffset + ((pen + width / 2) / totalW) * followScale;
      const g = warpGlyphTransform(lineEnv, u, warpBoxH, bandFrac);
      g.x -= outset;
      g.y -= outset;
      return g;
    };
    if (measureWarp) {
      let pen = 0;
      for (const seg of line.segments) {
        if (seg.math) { pen += seg.math.width; continue; }
        ctx.font = seg.font;
        const ls = seg.letterSpacingPx ?? 0;
        for (const ch of seg.text) {
          const m = ctx.measureText(ch);
          const width = m.width + ls;
          if ((!seg.noFill || (seg.outline?.width ?? 0) > 0)
            && m.actualBoundingBoxAscent + m.actualBoundingBoxDescent > 0
            && m.actualBoundingBoxLeft + m.actualBoundingBoxRight > 0) {
            const g = placeGlyph(pen, width);
            const origin = -width / 2 + ls / 2;
            for (const x of [origin - m.actualBoundingBoxLeft, origin + m.actualBoundingBoxRight]) {
              for (const y of [-m.actualBoundingBoxAscent, m.actualBoundingBoxDescent]) {
                const point = mapWarpLocalPoint(g, hScale, x, y);
                inkLeft = Math.min(inkLeft, boxX + point.x);
                inkRight = Math.max(inkRight, boxX + point.x);
                inkTop = Math.min(inkTop, boxY + point.y);
                inkBottom = Math.max(inkBottom, boxY + point.y);
              }
            }
          }
          pen += width;
        }
      }
    }
    const paintLine = () => {
      // Walk glyphs left→right. `penW` accumulates the flat advance so each glyph's
      // CENTRE maps to its u fraction; the glyph is drawn at a per-glyph transform.
      let penW = 0;
      for (const seg of line.segments) {
        const segmentStartW = penW;
        if (seg.math) {
          // Equations inside WordArt are exotic; advance without warping them.
          penW += seg.math.width;
          continue;
        }
        ctx.font = seg.font;
        const glyphPaint = resolveSegmentTextPaint(ctx, seg, boxX, boxY, scale, warpFrame);
        ctx.fillStyle = glyphPaint;
        const outline = seg.outline && seg.outline.width > 0 ? seg.outline : undefined;
        const outlineFill = outline?.fill;
        const outlinePaint = outline
          ? outlineFill
            ? resolveFillCore(outlineFill, ctx, boxX, boxY, boxW, boxH, 0, scale * PT_TO_EMU)
            : outline.color ? `#${outline.color}` : seg.noFill ? undefined : glyphPaint
          : undefined;
        const outlineWidth = outline ? Math.max(0.5, emuToPx(outline.width, scale)) : 0;
        const ls = seg.letterSpacingPx ?? 0;
        const chars = [...seg.text];
        for (const ch of chars) {
          const chW = ctx.measureText(ch).width + ls;
          if (seg.noFill && !outlinePaint) { penW += chW; continue; }

          // Paired-edge (envelope) presets: the envelope map is NON-affine within a
          // glyph (on Inflate/Deflate the vertical stretch varies across the glyph's
          // own width; on waves the slope does), so a single per-glyph affine loses
          // that intra-glyph deformation. Draw the glyph via piecewise-affine STRIPS
          // (each strip a clipped vector fillText under its own affine, sampled at
          // its own centre-u) so the mapping converges to PowerPoint's continuous
          // outline warp (§20.1.9.19). Needs no auxiliary canvas, so it runs
          // unconditionally (main thread, worker, headless node alike). The
          // single-edge (Follow Path) branch below keeps rigid per-glyph rotation;
          // its separate placement rules preserve natural size and alignment.
          if (!env.singleEdge && chW > 0) {
            if (!seg.noFill) {
              drawWarpedGlyphStrips(
                ctx, ch, ls, chW, getDevScale(), env, penW, totalW, followScale,
                hScale, warpBoxH, bandFrac, boxX, boxY, glyphPaint,
                seg.patternFill
                  ? target => resolveSegmentTextPaint(target, seg, boxX, boxY, scale, warpFrame)
                  : undefined,
                0, seg.gradientFill !== undefined,
              );
            }
            if (outlinePaint && outline) {
              drawWarpedGlyphStrips(
                ctx, ch, ls, chW, getDevScale(), env, penW, totalW, followScale,
                hScale, warpBoxH, bandFrac, boxX, boxY, outlinePaint,
                outlineFill
                  ? target => resolveFillCore(outlineFill, target, boxX, boxY, boxW, boxH,
                    0, scale * PT_TO_EMU) ?? 'rgba(0,0,0,0)'
                  : undefined,
                outlineWidth, Boolean(seg.gradientFill && !outlineFill && !outline.color),
              );
            }
            penW += chW;
            continue;
          }

          const g = placeGlyph(penW, chW);
          const drawGlyph = (target: CanvasRenderingContext2D, paint: 'fill' | 'stroke') => {
            target.save();
            target.translate(boxX + g.x, boxY + g.y);
            target.rotate(g.angle);
            if (g.shear !== 0) target.transform(1, 0, g.shear, 1, 0, 0);
            if (hScale !== 1 || g.vScale !== 1) target.scale(hScale, g.vScale);
            if (paint === 'fill') target.fillText(ch, -chW / 2 + ls / 2, 0);
            else {
              target.lineWidth = outlineWidth;
              target.lineJoin = 'round';
              target.strokeText(ch, -chW / 2 + ls / 2, 0);
            }
            target.restore();
          };
          if (!seg.noFill) {
            if (seg.gradientFill) paintTransformedGradientText(ctx, target => drawGlyph(target, 'fill'), glyphPaint);
            else drawGlyph(ctx, 'fill');
          }
          if (outlinePaint) {
            if (seg.gradientFill && !outlineFill && !outline?.color) {
              paintTransformedGradientText(ctx, target => drawGlyph(target, 'stroke'), glyphPaint);
            } else {
              ctx.save();
              ctx.strokeStyle = outlinePaint;
              drawGlyph(ctx, 'stroke');
              ctx.restore();
            }
          }
          penW += chW;
        }
        // A separately authored underline remains visible for noFill WordArt.
        // Trace it on the same warped baseline as the glyphs; uFill and uLn are
        // independent CT_TextCharacterProperties children (§21.1.2.3.9).
        if (seg.underline && !seg.underlineLineNoFill && penW > segmentStartW
          && (!seg.noFill || seg.underlineFill || seg.underlineColor || seg.underlineLine?.fill)) {
          const underlinePaint = seg.underlineFill
            ? resolveFillCore(seg.underlineFill, ctx, boxX, boxY, boxW, boxH,
                0, scale * PT_TO_EMU)
            : seg.underlineLine?.fill
              ? resolveFillCore(seg.underlineLine.fill, ctx, boxX, boxY, boxW, boxH,
                  0, scale * PT_TO_EMU)
              : seg.underlineColor ?? glyphPaint;
          if (underlinePaint) {
            ctx.save();
            ctx.strokeStyle = underlinePaint;
            ctx.lineWidth = seg.underlineLine?.width
              ? emuToPx(seg.underlineLine.width, scale)
              : Math.max(1, seg.sizePx * DECORATION_LINE_WIDTH_EM);
            ctx.beginPath();
            const samples = Math.max(2, Math.ceil((penW - segmentStartW) / 8));
            for (let sample = 0; sample <= samples; sample++) {
              const flat = segmentStartW + (penW - segmentStartW) * sample / samples;
              const u = followOffset + flat / totalW * followScale;
              const g = warpGlyphTransform(lineEnv, u, warpBoxH, bandFrac);
              const offset = Math.max(2, ctx.lineWidth) * g.vScale;
              const x = boxX + g.x - outset - Math.sin(g.angle) * offset;
              const y = boxY + g.y + Math.cos(g.angle) * offset;
              if (sample === 0) ctx.moveTo(x, y);
              else ctx.lineTo(x, y);
            }
            ctx.stroke();
            ctx.restore();
          }
        }
      }
    };
    if (measureWarp) paintLines.push(paintLine);
    else paintLine();
  }
  if (inkRight > inkLeft && inkBottom > inkTop) {
    warpFrame = { x: inkLeft, y: inkTop, w: inkRight - inkLeft, h: inkBottom - inkTop };
  }
  for (const paintLine of paintLines) paintLine();
  ctx.restore();
}

/**
 * Preset-geometry text rectangle (ECMA-376 §20.1.9.21 `<a:rect>` /
 * presetTextRectangle), as an absolute sub-rect of the shape bbox. PowerPoint
 * lays text out inside this rect (then applies the `lIns/tIns/rIns/bIns`
 * insets), NOT in the full bounding box. For arrows the text rect is the shaft
 * (left of the arrowhead), so centered text sits in the body — without this a
 * `rightArrow`'s label drifts right into the arrowhead. Returns null when the
 * geometry's text rect is the whole bbox (the common case).
 *
 * Arrowhead length uses `ss = min(w, h)` per the spec's `dx1 = ss * adj2`.
 */
function presetTextRect(
  geom: string,
  x: number, y: number, w: number, h: number,
  adj1?: number | null, adj2?: number | null,
): { tx: number; ty: number; tw: number; th: number } | null {
  const ss = Math.min(w, h);
  switch (geom) {
    case 'rightarrow':
    case 'leftarrow': {
      const a1 = Math.min(Math.max(adj1 ?? 50000, 0), 100000); // shaft height fraction
      const a2 = Math.min(Math.max(adj2 ?? 50000, 0), 100000); // arrowhead length fraction
      const dx = (ss * a2) / 100000;        // arrowhead length (ss-based, ECMA dx1)
      const dy = (h * a1) / 200000;          // shaft half-height about the center
      const ty = y + h / 2 - dy;
      const th = 2 * dy;
      const tw = Math.max(0, w - dx);
      return geom === 'rightarrow'
        ? { tx: x, ty, tw, th }              // shaft on the left, arrowhead on the right
        : { tx: x + dx, ty, tw, th };        // leftarrow: arrowhead on the left
    }
    case 'roundrect': {
      // Text rect inset from the rounded corners: il = radius * (1 - 1/√2),
      // radius = ss * adj / 100000 (ECMA roundRect adj default 16667).
      const a = Math.min(Math.max(adj1 ?? 16667, 0), 100000) as number;
      const il = (ss * a) / 100000 * (1 - 1 / Math.SQRT2);
      return { tx: x + il, ty: y + il, tw: Math.max(0, w - 2 * il), th: Math.max(0, h - 2 * il) };
    }
    default:
      return null;
  }
}

/**
 * The shape-level default text colour passed to {@link renderTextBody} (used
 * by runs whose colour resolves to null). A style-derived `defaultTextColor`
 * (p:style > fontRef) always wins; the synthetic SmartArt fallback shape —
 * which never carries one — takes the slide's contrast-aware default from
 * {@link RenderContext.smartArtFallbackTextColor} so its data-model text is
 * legible on a dark background (issue #805). All other shapes: null (theme
 * default applies downstream).
 */
function shapeDefaultTextColor(el: ShapeElement, rc: RenderContext): string | null {
  if (el.defaultTextColor) return hexToRgba(el.defaultTextColor);
  if (rc.smartArtFallbackTextColor != null && isSmartArtFallbackShape(el)) {
    return rc.smartArtFallbackTextColor;
  }
  return null;
}

/**
 * DrawingML camera projection consumes the shape-local face after xfrm flips;
 * the ordinary 2-D rotation remains outside the projected face. Keeping this
 * split explicit prevents a post-projection flip from mirroring the camera
 * footprint itself.
 */
export function splitScene3dShapeTransform(
  rotation: number,
  flipH: boolean,
  flipV: boolean,
): { outerRotation: number; localFlipH: boolean; localFlipV: boolean } {
  return {
    outerRotation: rotation,
    localFlipH: flipH,
    localFlipV: flipV,
  };
}

interface EffectTransform {
  a: number;
  b: number;
  c: number;
  d: number;
  e: number;
  f: number;
}

/**
 * Axis-aligned device-pixel bounds of a shape after the current Canvas
 * transform. DrawingML group transforms are already folded into that matrix;
 * effect surfaces must therefore be cropped from these transformed bounds,
 * not from the shape's group-local coordinates.
 */
export function transformedEffectBounds(
  transform: EffectTransform,
  x: number,
  y: number,
  w: number,
  h: number,
): { x: number; y: number; w: number; h: number } {
  const points = [
    { x, y },
    { x: x + w, y },
    { x, y: y + h },
    { x: x + w, y: y + h },
  ].map((point) => ({
    x: transform.a * point.x + transform.c * point.y + transform.e,
    y: transform.b * point.x + transform.d * point.y + transform.f,
  }));
  const minX = Math.min(...points.map((point) => point.x));
  const minY = Math.min(...points.map((point) => point.y));
  const maxX = Math.max(...points.map((point) => point.x));
  const maxY = Math.max(...points.map((point) => point.y));
  return { x: minX, y: minY, w: maxX - minX, h: maxY - minY };
}

type EffectPaint = (target: CanvasRenderingContext2D) => void;

interface RasterEffects {
  shadow?: ShapeElement['shadow'];
  innerShadow?: ShapeElement['innerShadow'];
  glow?: ShapeElement['glow'];
  softEdge?: ShapeElement['softEdge'];
  reflection?: ShapeElement['reflection'];
}

const ALIGNMENT_UV: Record<NonNullable<Shadow['algn']>, readonly [number, number]> = {
  tl: [0, 0], t: [0.5, 0], tr: [1, 0],
  l: [0, 0.5], ctr: [0.5, 0.5], r: [1, 0.5],
  bl: [0, 1], b: [0.5, 1], br: [1, 1],
};

function transformPoint(transform: EffectTransform, x: number, y: number): [number, number] {
  return [
    transform.a * x + transform.c * y + transform.e,
    transform.b * x + transform.d * y + transform.f,
  ];
}

function authoredAlignmentAnchor(
  transform: EffectTransform,
  x: number,
  y: number,
  w: number,
  h: number,
  algn: Shadow['algn'],
): [number, number] {
  const [u, v] = ownValue(ALIGNMENT_UV, algn ?? 'b') ?? ALIGNMENT_UV.b;
  return transformPoint(transform, x + u * w, y + v * h);
}

/** One surface plane for body projection, effect bounds/anchors and masks.
 * MS-OI29500 §2.1.1268 places bevelB at the extrusion base. Keep the
 * existing planar compositor's face selection, including its winding test;
 * effect dispatch must not silently move that surface back to z=0. Depth comes
 * from a prepared bottom bevel or wireframe input; this planar painter still
 * does not construct an unbeveled solid's back mesh. Quantize padding here too,
 * so cache/effect bounds include the same device-pixel margin as the raster.
 */
function projectedSurface(
  camera: CameraInput, w: number, h: number, backDepthCss = 0,
  edgePadCss = 0, devScale = 1,
) {
  // The selected face and its effect footprint belong to one solid, including
  // when a caller supplies a rear plane without pre-binding sceneDepth.
  if (backDepthCss > (camera.sceneDepth ?? 0)) camera = { ...camera, sceneDepth: backDepthCss };
  const front = computeScene3dQuad(camera, w, h);
  const [p0, p1, , p3] = front.corners;
  const backFacing = (p1.x - p0.x) * (p3.y - p0.y) - (p1.y - p0.y) * (p3.x - p0.x) < 0;
  const quad = backFacing && backDepthCss > 0
    ? computeScene3dQuad(camera, w, h, backDepthCss) : front;
  let padDev = Math.max(0, Math.ceil(edgePadCss * devScale));
  const expanded = padDev > 0
    ? expandProjectedQuad(quad.corners, padDev / devScale / w, padDev / devScale / h) : null;
  if (!expanded) padDev = 0;
  return { face: quad.corners, corners: expanded ?? quad.corners,
    backFacing, padDev, padCss: padDev / devScale };
}

export function projectedEffectGeometry(
  camera: CameraInput,
  transform: EffectTransform,
  x: number,
  y: number,
  w: number,
  h: number,
  edgePadCss: number,
  algn: Shadow['algn'],
  backDepthCss = 0,
): { bbox: { x: number; y: number; w: number; h: number }; anchor: [number, number] } {
  const det = Math.abs(transform.a * transform.d - transform.b * transform.c);
  const devScale = det > 0 ? Math.sqrt(det) : 1;
  const { face, corners: painted } = projectedSurface(camera, w, h, backDepthCss, edgePadCss, devScale);
  const devicePoints = painted.map((point) => transformPoint(transform, x + point.x, y + point.y));
  const xs = devicePoints.map(([px]) => px);
  const ys = devicePoints.map(([, py]) => py);
  const minX = Math.min(...xs);
  const minY = Math.min(...ys);
  const maxX = Math.max(...xs);
  const maxY = Math.max(...ys);
  const [u, v] = ownValue(ALIGNMENT_UV, algn ?? 'b') ?? ALIGNMENT_UV.b;
  const projectedAnchor = projectQuadPoint(face, u, v);
  return {
    bbox: { x: minX, y: minY, w: maxX - minX, h: maxY - minY },
    anchor: projectedAnchor
      ? transformPoint(transform, x + projectedAnchor.x, y + projectedAnchor.y)
      : authoredAlignmentAnchor(transform, x, y, w, h, algn),
  };
}

/** Cache an expensive projected body for this one render call only. */
export function cacheDevicePaint(
  paint: EffectPaint,
  liveTransform: EffectTransform,
  bbox: { x: number; y: number; w: number; h: number },
  viewport?: { w: number; h: number },
  source?: CanvasRenderingContext2D,
): EffectPaint {
  const x = Math.floor(bbox.x) - 1;
  const y = Math.floor(bbox.y) - 1;
  const w = Math.max(1, Math.ceil(bbox.x + bbox.w) - x + 1);
  const h = Math.max(1, Math.ceil(bbox.y + bbox.h) - y + 1);
  // This cache is an optimization, not a rendering dependency. Do not allocate
  // a fully viewport-external or oversized projected surface: replaying the source
  // projection is slower but preserves both effect reach and the shared canvas
  // safety limits without risking an OOM/DOMException.
  if (viewport && (x + w <= 0 || y + h <= 0 || x >= viewport.w || y >= viewport.h)) return paint;
  if (clampCanvasSize(w, h).clamped) return paint;
  let canvas: ReturnType<typeof createAuxCanvas> = null;
  try {
    canvas = createAuxCanvas(w, h);
  } catch {
    return paint;
  }
  const cache = canvas?.getContext('2d') as CanvasRenderingContext2D | null;
  if (!canvas || !cache) return paint;
  cache.setTransform(
    liveTransform.a,
    liveTransform.b,
    liveTransform.c,
    liveTransform.d,
    liveTransform.e - x,
    liveTransform.f - y,
  );
  if (source) withInheritedPatternScope(source, cache, () => paint(cache), { x, y });
  else paint(cache);
  const identity = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } as DOMMatrix;
  return (target) => {
    target.save();
    target.setTransform(identity);
    target.drawImage(canvas as CanvasImageSource, x, y);
    target.restore();
  };
}

function paintWithRasterEffects(
  ctx: CanvasRenderingContext2D,
  effects: RasterEffects,
  paintBody: EffectPaint,
  paintMask: EffectPaint,
  bbox: { x: number; y: number; w: number; h: number },
  alignmentAnchor: readonly [number, number],
  scale: number,
  effectScale: number,
  liveTransform: EffectTransform,
  hasInterior = true,
  rasterMask = false,
): void {
  const deviceW = (ctx.canvas as { width: number }).width || 0;
  const deviceH = (ctx.canvas as { height: number }).height || 0;
  const haveAux = deviceW > 0 && deviceH > 0;
  const identity = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } as DOMMatrix;
  const applyLiveTransform = (target: CanvasRenderingContext2D) => target.setTransform(liveTransform);
  const body = (target: CanvasRenderingContext2D) => {
    applyLiveTransform(target);
    withInheritedPatternScope(ctx, target, () => paintBody(target));
  };
  const mask = (target: CanvasRenderingContext2D) => {
    applyLiveTransform(target);
    withInheritedPatternScope(ctx, target, () => paintMask(target));
  };
  // Projected bodies supply the complete geometry, but their RGBA opacity
  // and color must never become an effect mask. Convert once and share the
  // dedicated coverage raster across softEdge and innerShdw.
  const coverage = rasterMask && haveAux && (effects.softEdge || effects.innerShadow)
    ? createRasterCoveragePaint(mask as never, rasterEffectCoverageBounds(
        bbox, effects, effectScale, deviceW, deviceH,
      ))
    : null;
  const haveMask = !rasterMask || Boolean(coverage);
  let nativeShadowFallback = false;
  if (effects.shadow && haveAux) {
    ctx.save();
    ctx.setTransform(identity);
    nativeShadowFallback = !applyOuterShadow(
      ctx,
      body as never,
      bbox,
      effects.shadow,
      effectScale,
      deviceW,
      deviceH,
      Math.atan2(liveTransform.b, liveTransform.a) * 180 / Math.PI,
      alignmentAnchor,
    );
    ctx.restore();
  } else if (effects.shadow) {
    nativeShadowFallback = true;
  }
  if (effects.reflection && haveAux) {
    ctx.save();
    ctx.setTransform(identity);
    applyReflection(ctx, body as never, bbox, effects.reflection, effectScale, deviceW, deviceH);
    ctx.restore();
  }
  if (nativeShadowFallback) applyShadow(ctx, effects.shadow ?? null, scale);
  else if (effects.glow) applyGlow(ctx, effects.glow, scale);

  if (effects.softEdge && haveAux && haveMask) {
    ctx.save();
    ctx.setTransform(identity);
    applySoftEdge(
      ctx,
      body as never,
      bbox,
      effects.softEdge,
      effectScale,
      deviceW,
      deviceH,
      (coverage ?? mask) as never,
    );
    ctx.restore();
  } else {
    paintBody(ctx);
  }
  if (nativeShadowFallback || effects.glow) clearShadow(ctx);

  if (effects.innerShadow && hasInterior && haveAux && haveMask) {
    ctx.save();
    ctx.setTransform(identity);
    applyInnerShadow(
      ctx,
      (coverage ?? mask) as never,
      bbox,
      effects.innerShadow,
      effectScale,
      deviceW,
      deviceH,
    );
    ctx.restore();
  }
}

/**
 * Resolve the rotation PowerPoint uses for text in a singly-reflected shape.
 *
 * ECMA-376 §20.1.7.6 permits rotation and axis flips in the same transform.
 * For a one-axis reflection, two decompositions describe the same geometry:
 * rotating by another 180 degrees while exchanging flipH and flipV leaves the
 * shape matrix unchanged. PowerPoint chooses the decomposition whose text
 * rotation is in the readable -90..90 degree half-plane. Geometry continues
 * to use the authored transform verbatim; only its unmirrored text frame uses
 * this equivalent rotation.
 */
export function reflectedShapeTextRotation(
  rotation: number,
  flipH: boolean,
  flipV: boolean,
): number {
  if (flipH === flipV || !Number.isFinite(rotation)) return rotation;

  let readable = ((rotation + 180) % 360 + 360) % 360 - 180;
  if (readable > 90) readable -= 180;
  else if (readable < -90) readable += 180;
  return Object.is(readable, -0) ? 0 : readable;
}

/**
 * Text rotation of a shape's unmirrored text frame. Stacked vertical text
 * (`wordArtVert` / `wordArtVertRtl`) does not take the readable decomposition
 * of {@link reflectedShapeTextRotation}: in a flipV shape PowerPoint turns it
 * 180° and flipH leaves it unchanged (#1626 wordartvert slide 13: rotation 0
 * with flipH and with flipV, both directions).
 */
export function shapeTextRotation(vert: string, rotation: number, flipH: boolean, flipV: boolean): number {
  if (vert === 'wordArtVert' || vert === 'wordArtVertRtl') return rotation + (flipV ? 180 : 0);
  return reflectedShapeTextRotation(rotation, flipH, flipV);
}

/** The fill silhouette of a shape: its fill-bearing custom paths, or its
 *  preset fill path. Appends subpaths to the current path (no beginPath). */
function shapeFillOutline(el: ShapeElement): import('@silurus/ooxml-core').FillOutline {
  const geom = el.geometry.toLowerCase();
  return (target, bx, by, bw, bh) => {
    if (el.custGeom) {
      const paths = el.custGeomPaint?.length === el.custGeom.length
        ? el.custGeom.filter((_, index) => el.custGeomPaint?.[index].fill !== 'none')
        : el.custGeom;
      buildCustomPath(target, paths, bx, by, bw, bh);
    } else if (!buildPresetGeometryFillPath(target, geom, bx, by, bw, bh,
      [el.adj, el.adj2, el.adj3, el.adj4, el.adj5, el.adj6, el.adj7, el.adj8])) {
      buildShapePath(target, geom, bx, by, bw, bh, el.adj, el.adj2, el.adj3, el.adj4);
    }
  };
}

/**
 * sp3d contour (ECMA-376 §20.1.5.12 `contourW` / `<a:contourClr>`) of a
 * shape, the same flat approximation a picture paints (`strokeContourEdge` in
 * `paintResolvedPicture`): a uniform rim in the contour colour just OUTSIDE
 * the silhouette, drawn as a 2x-wide stroke clipped to the region outside the
 * silhouette. Painted after the body and outline, before any camera warp.
 */
function strokeShapeContour(
  target: CanvasRenderingContext2D,
  el: ShapeElement,
  scale: number,
  outline: import('@silurus/ooxml-core').FillOutline,
  ox: number,
  oy: number,
  ow: number,
  oh: number,
): void {
  const sp3d = el.sp3d;
  if (!sp3d || !((sp3d.contourW ?? 0) > 0) || !sp3d.contourClr) return;
  const wPx = Math.max(0.5, (sp3d.contourW as number) * scale);
  target.save();
  try {
    clearShadow(target);
    target.beginPath();
    const pad = wPx * 2 + Math.max(ow, oh);
    target.rect(ox - pad, oy - pad, ow + 2 * pad, oh + 2 * pad);
    outline(target, ox, oy, ow, oh);
    target.clip('evenodd');
    target.beginPath();
    outline(target, ox, oy, ow, oh);
    target.strokeStyle = hexToRgba(sp3d.contourClr);
    target.lineWidth = wPx * 2;
    target.setLineDash([]);
    target.stroke();
  } finally {
    target.restore();
  }
}

/** True when the context would cast a canvas shadow from the next draw. */
function canvasShadowIsActive(ctx: CanvasRenderingContext2D): boolean {
  const color = String(ctx.shadowColor ?? '').replace(/\s+/g, '').toLowerCase();
  if (!color || color === 'transparent' || /^rgba\(.*,0(\.0*)?\)$/.test(color)) return false;
  return (ctx.shadowBlur ?? 0) > 0 || (ctx.shadowOffsetX ?? 0) !== 0 || (ctx.shadowOffsetY ?? 0) !== 0;
}

/**
 * Cast the active canvas shadow (a glow, or the native outer-shadow fallback)
 * from a picture fill's whole silhouette, exactly as a solid fill of the same
 * path casts it, then clear the shadow. A picture fill paints clipped to the
 * geometry, and a canvas clip also clips the shadow its own draw casts, so the
 * clipped draw cannot cast it. The silhouette is filled far outside the
 * canvas with the shadow offset back onto the shape, so only the shadow lands.
 */
function castShapeFillShadow(
  target: CanvasRenderingContext2D,
  outline: import('@silurus/ooxml-core').FillOutline,
  bx: number,
  by: number,
  bw: number,
  bh: number,
  evenOdd: boolean,
  alpha: number | null | undefined,
): void {
  if (!canvasShadowIsActive(target)) return;
  const m = target.getTransform();
  const corners = [[bx, by], [bx + bw, by], [bx, by + bh], [bx + bw, by + bh]]
    .map(([px, py]) => m.a * px + m.c * py + m.e);
  const canvasWidth = (target.canvas as { width?: number } | undefined)?.width ?? 0;
  const offset = Math.ceil(Math.max(0, ...corners) + Math.abs(Math.min(0, ...corners)) + canvasWidth)
    + Math.ceil((target.shadowBlur ?? 0) * 2) + 64;
  target.save();
  try {
    target.setTransform(m.a, m.b, m.c, m.d, m.e - offset, m.f);
    target.shadowOffsetX = (target.shadowOffsetX ?? 0) + offset;
    target.beginPath();
    outline(target, bx, by, bw, bh);
    target.fillStyle = `rgba(0,0,0,${alpha == null ? 1 : Math.max(0, Math.min(1, alpha))})`;
    target.fill(evenOdd ? 'evenodd' : 'nonzero');
  } finally {
    target.restore();
  }
  clearShadow(target);
}

function renderShape(ctx: CanvasRenderingContext2D, el: ShapeElement, scale: number, themeDefaultColor = '#000000', slideNumber?: number, rc: RenderContext = { themeMajorFont: null, themeMinorFont: null, dpr: 1 }, onTextRun?: TextRunCallback, fetchImage?: FetchImage) {
  if (usesPathShade(el.stroke?.fill)) ctx = trackPaintPath(ctx);
  const x = emuToPx(el.x, scale);
  const y = emuToPx(el.y, scale);
  const w = emuToPx(el.width, scale);
  const h = emuToPx(el.height, scale);
  const shapeTextRunCallback: TextRunCallback | undefined = onTextRun && el.id !== undefined
    ? (run) => onTextRun({ ...run, shapeId: el.id })
    : onTextRun;

  // anchor="b" + h=0: shape grows upward from y; render stroke as bottom border,
  // then let renderTextBody handle positioning.
  if (h === 0 && el.textBody?.verticalAnchor === 'b') {
    if (el.stroke) {
      ctx.save();
      ctx.beginPath();
      ctx.moveTo(x, y);
      ctx.lineTo(x + w, y);
      applyStroke(ctx, el.stroke, scale, { x, y, w, h: 1 }, el.rotation);
      ctx.stroke();
      ctx.restore();
    }
    if (el.textBody) {
      const defaultTextColor = shapeDefaultTextColor(el, rc);
      renderTextBody(ctx, el.textBody, x, y, w, h, scale, defaultTextColor, el.rotation, el.flipH, el.flipV, themeDefaultColor, slideNumber, rc, shapeTextRunCallback, false, fetchImage);
    }
    return;
  }

  // ── scene3d camera projection for p:sp (ECMA-376 §20.1.5.5, Phase B) ──────
  // A text-bearing shape with a non-identity 3-D camera uses local offscreens:
  // the body is bevel-shaded and text is painted unshaded onto
  // the live ctx through the camera homography — the same pipeline the picture
  // path uses. Authored flips are part of the local face before projection;
  // the element's 2-D rotation stays on the live ctx outside the warp.
  //
  // LIMITATION (documented, not silent): the HTML text-selection overlay tracks
  // glyphs by their un-projected layout rect and CSS transforms; it cannot
  // follow the per-pixel perspective warp applied here. So a projected shape's
  // text is drawn into the bitmap but EXCLUDED from the selection overlay
  // (onTextRun is suppressed below). See README "Bevel / 3D" note.
  // Camera framing uses document inches, even when the slide renders at an
  // arbitrary target width. Group sizing is already folded into w/h by Annex L.
  const spCamera = el.scene3d && { ...el.scene3d.camera, unitsPerInch: EMU_PER_INCH * scale,
    sceneDepth: (el.sp3d?.extrusionH ?? 0) * scale };
  const spScene3d = spCamera && isScene3dNonIdentity(
    spCamera, w, h, (el.sp3d?.extrusionH ?? 0) * scale,
  ) ? { ...el.scene3d, camera: spCamera } : null;
  if (spScene3d && w > 0 && h > 0) {
    const tf = ctx.getTransform();
    const det = Math.abs(tf.a * tf.d - tf.b * tf.c);
    const ctxDevScale = det > 0 ? Math.sqrt(det) : 1;
    const bevels = buildBevelInputs(
      el.sp3d as Sp3dLike | undefined,
      el.scene3d?.lightRig as LightRigLike | undefined,
      (el.sp3d as { prstMaterial?: string } | undefined)?.prstMaterial,
      scale,
      ctxDevScale,
      spScene3d.camera,
    );
    const backDepthCss = (bevels.find(bevel => bevel.bottom)?.depthPx ?? 0) / ctxDevScale;
    const extrusion = buildExtrusion(
      el.sp3d as Sp3dLike | undefined,
      spScene3d.camera,
      w,
      h,
      scale,
      ctxDevScale,
    );
    const sceneTransform =
      splitScene3dShapeTransform(el.rotation, el.flipH, el.flipV);
    // Apply the element's 2-D rotation on the live ctx; the warp composes
    // inside it. Flips stay with the local face below.
    ctx.save();
    if (sceneTransform.outerRotation !== 0) {
      ctx.translate(x + w / 2, y + h / 2);
      ctx.rotate((sceneTransform.outerRotation * Math.PI) / 180);
      ctx.translate(-(x + w / 2), -(y + h / 2));
    }
    // Local copy with the camera and 2-D placement neutralised: rendered at the
    // origin with no scene3d so the recursive call paints a flat body+text, then
    // we warp it. Text selection is dropped (onTextRun omitted) per the note.
    const localEl: ShapeElement = {
      ...el,
      x: 0,
      y: 0,
      rotation: 0,
      flipH: sceneTransform.localFlipH,
      flipV: sceneTransform.localFlipV,
      scene3d: undefined,
      // The outer projection owns bevel and extrusion. Retaining sp3d here
      // would shade the recursive flat body and then shade it again outside.
      sp3d: undefined,
      // Raster effects apply to the projected silhouette, not to the flat
      // source face. Keeping them here clips their reach at the source
      // offscreen and then warps the already-clipped result.
      shadow: null,
      innerShadow: undefined,
      glow: undefined,
      softEdge: undefined,
      reflection: undefined,
    };
    const localBodyEl: ShapeElement = { ...localEl, textBody: null };
    const localTextEl: ShapeElement = {
      ...localEl,
      fill: null,
      stroke: null,
    };
    const projectedRc: RenderContext = el.fill?.fillType === 'image'
      ? {
          ...rc,
          projectedShapeFill: {
            elements: [localEl, localBodyEl],
            prepared: rc.shapeFillImages?.get(shapeFillKey(el.fill, el.width, el.height, el)),
            orientation: { rotation: el.rotation, flipH: el.flipH, flipV: el.flipV },
          },
        }
      : rc;
    // The contour rim is painted on the flat face before the warp, like a
    // picture's (`paintEdges`), in the local face frame with its flips.
    const projectedContour = el.sp3d?.contourW && el.sp3d.contourClr
      ? (octx: CanvasRenderingContext2D, ox: number, oy: number, ow: number, oh: number) => {
          octx.save();
          if (localEl.flipH || localEl.flipV) {
            octx.translate(ox + ow / 2, oy + oh / 2);
            if (localEl.flipH) octx.scale(-1, 1);
            if (localEl.flipV) octx.scale(1, -1);
            octx.translate(-(ox + ow / 2), -(oy + oh / 2));
          }
          strokeShapeContour(octx, el, scale, shapeFillOutline(el), ox, oy, ow, oh);
          octx.restore();
        }
      : undefined;
    const edgePadCss =
      (el.stroke ? (el.stroke.width * scale) / 2 : 0) +
      (el.sp3d?.contourW ? el.sp3d.contourW * scale : 0) +
      (extrusion ? Math.hypot(extrusion.offsetX, extrusion.offsetY) / ctxDevScale : 0) +
      2;
    // Gradients stay in the local text frame and project with the front face.
    // Only patterns need the slide-to-raster coordinate mapping below.
    const projectedTextHasPattern = el.textBody?.paragraphs.some(p =>
      p.runs.some(run => run.type === 'text' && (
        run.patternFill?.fillType === 'pattern' ||
        run.outline?.fill?.fillType === 'pattern' ||
        run.underlineFill?.fillType === 'pattern'
      )),
    ) ?? false;
    const paintProjectedElement = (
      target: CanvasRenderingContext2D,
      projectedElement: ShapeElement,
      padded: boolean,
      preservePatternFrame = false,
    ): boolean =>
      projectScene3dPaint(
        target,
        spScene3d.camera,
        x,
        y,
        w,
        h,
        (octx) => {
        // localEl is at the origin (x=y=0) with the element's own EMU size, so
        // the recursive render fills the (0,0,w,h) offscreen at the same scale.
        // No onTextRun → the projected text is not selectable (see the note).
          renderShape(octx, projectedElement, scale, themeDefaultColor, slideNumber, projectedRc, undefined);
        },
        padded
          ? { bevels, backDepthCss, extrusion: extrusion ?? undefined, edgePadCss, preservePatternFrame,
              ...(projectedContour && projectedElement !== localTextEl ? { paintEdges: projectedContour } : {}) }
          : { preservePatternFrame, measureOverflow: true },
      );
    const paintProjectedBody = (target: CanvasRenderingContext2D): boolean =>
      paintProjectedElement(target, localBodyEl, true);
    const paintProjectedText = (target: CanvasRenderingContext2D): void => {
      if (!el.textBody || paintProjectedElement(target, localTextEl, false, projectedTextHasPattern)) return;
      // Match the body allocation/horizon fallback: retain readable flat text.
      target.save();
      target.translate(x, y);
      renderShape(target, localTextEl, scale, themeDefaultColor, slideNumber, rc);
      target.restore();
    };
    const hasRasterEffects = Boolean(
      el.shadow || el.innerShadow || el.glow || el.softEdge || el.reflection,
    );
    if (hasRasterEffects) {
      const liveTransform = ctx.getTransform();
      const det = Math.abs(liveTransform.a * liveTransform.d - liveTransform.b * liveTransform.c);
      const devScale = det > 0 ? Math.sqrt(det) : 1;
      const projectedGeometry = projectedEffectGeometry(
        spScene3d.camera,
        liveTransform,
        x,
        y,
        w,
        h,
        edgePadCss,
        el.shadow?.algn,
        backDepthCss,
      );
      let projectionSucceeded = false;
      const rawPaint: EffectPaint = (target) => {
        projectionSucceeded = paintProjectedBody(target) || projectionSucceeded;
      };
      const cachedPaint = cacheDevicePaint(
        rawPaint,
        liveTransform,
        projectedGeometry.bbox,
        {
          w: (ctx.canvas as { width: number }).width || 0,
          h: (ctx.canvas as { height: number }).height || 0,
        },
        ctx,
      );
      // A declined cache is still a valid projection path: the compositor will
      // replay rawPaint. Check success only AFTER that first paint so an
      // off-viewport or oversized cache request cannot demote a 3-D shape to
      // the flat fallback merely because the optimization was skipped.
      paintWithRasterEffects(
        ctx,
        el,
        cachedPaint,
        cachedPaint,
        projectedGeometry.bbox,
        projectedGeometry.anchor,
        scale,
        scale * devScale,
        liveTransform,
        Boolean(el.fill),
        true,
      );
      if (projectionSucceeded) {
        paintProjectedText(ctx);
        ctx.restore();
        return;
      }
    } else {
      // sp3d belongs to the shape body (§20.1.5.12); text has its own run
      // properties. Use the same unshaded text pass as the raster-effect path.
      // Without a material pass, retain the combined face's rasterization and
      // single warp, including the established pattern coordinate frame.
      const projected = bevels.length > 0
        ? paintProjectedBody(ctx)
        : paintProjectedElement(ctx, localEl, true,
            projectedTextHasPattern && el.fill?.fillType !== 'pattern');
      if (projected) {
        if (bevels.length > 0) paintProjectedText(ctx);
        ctx.restore();
        return;
      }
    }
    // Headless fallback (no offscreen): draw flat below, but still without the
    // projection. Restore and fall through to the normal path.
    ctx.restore();
  }

  ctx.save();
  if (el.rotation !== 0 || el.flipH || el.flipV) {
    ctx.translate(x + w / 2, y + h / 2);
    ctx.rotate((el.rotation * Math.PI) / 180);
    if (el.flipH) ctx.scale(-1, 1);
    if (el.flipV) ctx.scale(1, -1);
    ctx.translate(-(x + w / 2), -(y + h / 2));
  }

  const geom = el.geometry.toLowerCase();
  const fillOutline = shapeFillOutline(el);
  // The slide may render at any requested width. Convert the PDF-measured
  // one-point pattern cell through this render's EMU-to-canvas scale.
  const fillStyle = resolveShapeFill(el.fill, ctx, x, y, w, h, el.rotation, scale * PT_TO_EMU, fillOutline);
  const imageFill = el.fill?.fillType === 'image' && shapeImageFillModeIsPaintable(el.fill)
    ? el.fill
    : null;
  const projectedFill = rc.projectedShapeFill?.elements.includes(el) ? rc.projectedShapeFill : undefined;
  const preparedImageFill = imageFill
    ? projectedFill
      ? projectedFill.prepared
      : rc.shapeFillImages?.get(shapeFillKey(imageFill, el.width, el.height, el))
    : undefined;
  const imageFillOrientation = projectedFill?.orientation ?? el;
  const hasPreparedImageFill = Boolean(imageFill && preparedImageFill);

  // The Canvas API exposes a single shadow slot, so when both an outer shadow
  // and a glow are configured we let the outer shadow win (visually dominant)
  // and fall back to the glow only when no outer shadow is present. The outer
  // shadow itself is composited from the complete fill+stroke silhouette below;
  // applying native shadow state here makes each path cast a separate shadow.
  if (!el.shadow) applyGlow(ctx, el.glow ?? null, scale);

  // Connector / callout leaders and their head/tail decorations follow the
  // shared core policy (preset-line-ends.ts): a retractable (straight / bent /
  // callout) leader is always re-stroked from its vertices, trimmed at its
  // decorated ends; a curved connector's leader is trimmed along the curve
  // when an end retracts. Paths that cannot be re-stroked from straight
  // vertices — curved connectors, custom geometry, compound lines — are
  // trimmed along the path instead, so every line kind stops at the same place.
  const leaderPlan = planPresetLeader(geom, el.stroke, scale, PT_TO_EMU, true);
  const headTrim = el.stroke?.headEnd ? lineEndRetract(el.stroke.headEnd, el.stroke, scale, PT_TO_EMU) : 0;
  const tailTrim = el.stroke?.tailEnd ? lineEndRetract(el.stroke.tailEnd, el.stroke, scale, PT_TO_EMU) : 0;
  const custEnds = el.custGeom && el.custGeom.length > 0 && (headTrim > 0 || tailTrim > 0)
    ? getCustGeomEndpoints(el.custGeom) : null;
  const custHeadTrim = custEnds?.start ? headTrim : 0;
  const custTailTrim = custEnds?.end ? tailTrim : 0;

  // ── Dispatch to preset engine when possible ────────────────────────────
  // Preference order: custGeom → generic preset engine → buildShapePath
  // (only `rect` or a schema-invalid name, which the engine does not define).
  // `arc` (ECMA-376 §20.1.10.56 ST_ShapeType "arc") goes through the engine
  // too: its presetShapeDefinitions geometry is a two-<path> shape — path 0
  // (stroke="false") fills the pie wedge (arc + lnTo centre + close) and path 1
  // (fill="none") strokes only the open arc edge.
  const usePresetEngine =
    !el.custGeom && hasPreset(geom);

  /**
   * Paint the shape's body (fill + stroke) into an arbitrary target context,
   * dispatching through the same preset / custGeom / legacy paths as the live
   * render. Extracted into a closure so the edge/blur effect helpers
   * (innerShdw §20.1.8.40, softEdge §20.1.8.53, reflection §20.1.8.50) can
   * re-paint the shape onto auxiliary canvases.
   *
   * `silhouette`: when set, paint a flat opaque silhouette in that colour
   * (filled path only, no stroke, no gradients) — used by innerShdw to build
   * its mask. The silhouette honours the same even-odd / preset path topology.
   */
  const paintShapeBody = (
    target: CanvasRenderingContext2D,
    silhouette?: string,
    bounds: { x: number; y: number; w: number; h: number } = { x, y, w, h },
  ): void => {
    if (usesPathShade(el.stroke?.fill)) target = trackPaintPath(target);
    const { x: bx, y: by, w: bw, h: bh } = bounds;
    const tFill = silhouette ??
      (target === ctx && bx === x && by === y && bw === w && bh === h
        ? fillStyle
        : resolveShapeFill(el.fill, target, bx, by, bw, bh, el.rotation, scale * PT_TO_EMU, fillOutline));
    const tStroke = silhouette
      ? null
      : el.stroke
        ? () => {
            applyStroke(target, el.stroke!, scale, { x: bx, y: by, w: bw, h: bh }, el.rotation);
            target.stroke();
          }
        : null;
    const tClearShadow = () => clearShadow(target);
    const evenOddFill = geom === 'donut' || geom === 'smileyface' || geom === 'frame';
    // `evenOdd`: a custom path's own fill rule (model sources), which the
    // picture clip follows like a solid fill does.
    const paintImageFill = imageFill && !silhouette
      ? (paintCtx: CanvasRenderingContext2D, evenOdd = evenOddFill) => paintPreparedShapeImageFill(
          paintCtx,
          imageFill,
          preparedImageFill,
          { x: bx, y: by, w: bw, h: bh },
          scale,
          evenOdd,
          imageFillOrientation,
        )
      : undefined;
    // A glow (or the native outer-shadow fallback) set on the target is cast
    // by the fill, as a solid fill casts it; the clipped picture cannot.
    if (paintImageFill && preparedImageFill) {
      castShapeFillShadow(target, fillOutline, bx, by, bw, bh, evenOddFill, imageFill?.alpha);
    }

    if (usePresetEngine && !silhouette) {
      const skipTrailingStroke = leaderPlan?.restroke != null;
      renderPresetShape(
        target, geom, bx, by, bw, bh,
        [el.adj, el.adj2, el.adj3, el.adj4, el.adj5, el.adj6, el.adj7, el.adj8],
        tFill, tStroke, tClearShadow,
        // A retractable leader (callout / straight / bent connector) is
        // re-stroked retracted from its decorated ends in the line-end block
        // below, so suppress the preset engine's full-length leader stroke to
        // avoid a double line / a cap poking through the arrow tip.
        skipTrailingStroke || paintImageFill
          ? { ...(skipTrailingStroke ? { skipTrailingStroke: true } : {}), paintFill: paintImageFill }
          : undefined,
      );
      return;
    }

    // ECMA-376 §20.1.9.15: custom geometry paths carry their own fill mode and
    // stroke flag. Paint each path on its own, like the preset engine does, so
    // an unfilled or unstroked path stays unfilled / unstroked. A silhouette
    // uses the fill-bearing paths only.
    const pathPaint = el.custGeom && el.custGeomPaint?.length === el.custGeom.length
      ? el.custGeomPaint
      : null;
    if (el.custGeom && pathPaint) {
      let shadowCleared = false;
      el.custGeom.forEach((cmds, index) => {
        const paint = pathPaint[index];
        const filled = paint.fill !== 'none';
        // Model sources may fill a path's subpaths even-odd (OpenDocument).
        const fillRule: CanvasFillRule = paint.fillRule === 'evenodd' ? 'evenodd' : 'nonzero';
        if (silhouette && !filled) return;
        target.beginPath();
        buildCustomPath(target, [cmds], bx, by, bw, bh);
        if (filled) {
          let painted = false;
          if (paintImageFill) {
            target.save();
            try {
              painted = paintImageFill(target, evenOddFill || fillRule === 'evenodd');
            } finally { target.restore(); }
          } else if (tFill) {
            target.fillStyle = tFill;
            target.fill(fillRule);
            painted = true;
          }
          const overlay = painted && !silhouette ? pathFillModeOverlay(paint.fill) : null;
          if (overlay) {
            target.save();
            target.fillStyle = overlay;
            target.fill(fillRule);
            target.restore();
          }
          if (painted && !silhouette && !shadowCleared) {
            tClearShadow();
            shadowCleared = true;
          }
        }
        if (paint.stroke && tStroke) {
          const head = index === 0 ? custHeadTrim : 0;
          const tail = index === el.custGeom!.length - 1 ? custTailTrim : 0;
          if (head > 0 || tail > 0) {
            target.beginPath();
            traceTrimmedPath(target, (sink) => buildCustomPath(sink, [cmds], bx, by, bw, bh), head, tail);
          }
          tStroke();
        }
      });
      return;
    }
    target.beginPath();
    if (el.custGeom && el.custGeom.length > 0) {
      buildCustomPath(target, el.custGeom, bx, by, bw, bh);
    } else if (usePresetEngine) {
      // Silhouette of a preset shape. buildShapePath resolves spec-defined
      // names through the ECMA-376 preset engine (all of its paths).
      buildShapePath(target, geom, bx, by, bw, bh, el.adj, el.adj2, el.adj3, el.adj4);
    } else {
      buildShapePath(target, geom, bx, by, bw, bh, el.adj, el.adj2, el.adj3, el.adj4);
    }
    // Arc bodies render through the preset engine above, which owns arc's
    // pie-wedge fill (path 0) and open-arc stroke (path 1); never fill an arc
    // outline here, where both paths would be filled together.
    if (paintImageFill && geom !== 'arc') {
      if (paintImageFill(target)) tClearShadow();
    } else if (tFill && geom !== 'arc') {
      target.fillStyle = tFill;
      if (evenOddFill) {
        target.fill('evenodd');
      } else {
        target.fill();
      }
      if (!silhouette) tClearShadow();
    }
    if (tStroke) {
      if (el.custGeom && el.custGeom.length > 0 && (custHeadTrim > 0 || custTailTrim > 0)) {
        target.beginPath();
        traceTrimmedPath(target, (sink) => buildCustomPath(sink, el.custGeom!, bx, by, bw, bh), custHeadTrim, custTailTrim);
      }
      tStroke();
    }
  };

  // ── effectLst edge/blur effects (independent siblings, ECMA-376 §20.1.8.25)
  // The effect helpers operate in DEVICE pixels: the aux silhouette is painted
  // through the live transform (which already folds in devicePixelRatio +
  // rotation + flip), and the blit happens at identity. So bbox / radii passed
  // to the helpers must be in device px too. The uniform device scale equals
  // sqrt(|det|) of the transform's linear part — for scale(dpr)·rot·flip this
  // is exactly dpr, independent of rotation or mirroring.
  const liveTransform = ctx.getTransform();
  const det = Math.abs(liveTransform.a * liveTransform.d - liveTransform.b * liveTransform.c);
  const devScale = det > 0 ? Math.sqrt(det) : 1;
  // Preset adjustments may place painted vertices outside the nominal xfrm
  // rectangle (for example, a wedge callout's tail). Crop effects to the
  // geometry bounds so those protrusions participate in the shadow/reflection
  // instead of being clipped before compositing.
  const needsRasterEffectBounds = Boolean(
    el.shadow || el.reflection || el.softEdge || el.innerShadow,
  );
  const adjustedGeometryBounds = needsRasterEffectBounds
    ? usePresetEngine
      ? getPresetGeometryBounds(
          geom,
          x,
          y,
          w,
          h,
          [el.adj, el.adj2, el.adj3, el.adj4, el.adj5, el.adj6, el.adj7, el.adj8],
        )
      : el.custGeom && el.custGeom.length > 0
        ? getCustomGeometryBounds(el.custGeom, x, y, w, h)
        : null
    : null;
  const geometryBounds = adjustedGeometryBounds ?? { x, y, w, h };
  const strokeHalf = el.stroke ? el.stroke.width * scale / 2 : 0;
  const lineEndExtent = el.stroke
    ? Math.max(
        el.stroke.headEnd ? lineEndPaintExtent(el.stroke.headEnd, el.stroke, scale, PT_TO_EMU) : 0,
        el.stroke.tailEnd ? lineEndPaintExtent(el.stroke.tailEnd, el.stroke, scale, PT_TO_EMU) : 0,
      )
    : 0;
  const contourExtent = el.sp3d?.contourW ? el.sp3d.contourW * scale : 0;
  const paintedPad = Math.max(strokeHalf, lineEndExtent, contourExtent);
  const effectBounds = paintedPad > 0
    ? {
        x: geometryBounds.x - paintedPad,
        y: geometryBounds.y - paintedPad,
        w: geometryBounds.w + paintedPad * 2,
        h: geometryBounds.h + paintedPad * 2,
      }
    : geometryBounds;
  const effBBox = transformedEffectBounds(
    liveTransform,
    effectBounds.x,
    effectBounds.y,
    effectBounds.w,
    effectBounds.h,
  );
  const effScale = scale * devScale; // EMU → device px
  // A face-on camera does not need a homography, but sp3d bevels still alter
  // the front surface. Pictures already take this flat offscreen path; shapes
  // must do the same instead of treating an identity camera as "no 3-D".
  const flatBevels = !spScene3d
    ? buildBevelInputs(
        el.sp3d as Sp3dLike | undefined,
        el.scene3d?.lightRig as LightRigLike | undefined,
        el.sp3d?.prstMaterial,
        scale,
        devScale,
        el.scene3d?.camera,
      )
    : [];
  const contourPadCss = el.sp3d?.contourW && el.sp3d.contourClr ? el.sp3d.contourW * scale : 0;
  const flatBevelEdgePadCss = (el.stroke ? (el.stroke.width * scale) / 2 : 0) + contourPadCss + 2;
  const paintContour = contourPadCss > 0
    ? (target: CanvasRenderingContext2D, ox: number, oy: number, ow: number, oh: number) =>
        strokeShapeContour(target, el, scale, fillOutline, ox, oy, ow, oh)
    : undefined;
  const paintLineDecorations = (target: CanvasRenderingContext2D): void => {
    if (usesPathShade(el.stroke?.fill)) target = trackPaintPath(target);
    if (el.stroke && hasPresetLineEnds(geom)) {
      // The preset body deliberately suppresses retractable leader strokes. Paint
      // the shortened leader and its line ends into the same target as the body
      // so outer shadows, reflections and soft edges see one composed object.
      const adj = [el.adj, el.adj2, el.adj3, el.adj4, el.adj5, el.adj6, el.adj7, el.adj8];
      const anchors = getConnectorAnchors(geom, x, y, w, h, adj);
      if (!anchors) return;
      const cmpd = el.stroke.cmpd;
      const isStraight = geom === 'line' || geom === 'straightconnector1';
      if (leaderPlan?.restroke && !(cmpd && isStraight)) {
        target.beginPath();
        if (tracePlannedPresetLeader(target, leaderPlan, geom, anchors, x, y, w, h, adj)) {
          applyStroke(target, el.stroke, scale, { x, y, w, h }, el.rotation);
          target.stroke();
        }
      }
      if (cmpd && isStraight) {
        // Both ends trim the same straight run; when they consume it, no
        // parallel line remains (independent retraction would cross over).
        const run = trimGeometryPathEnds([
          { op: 'moveTo', args: [anchors.start.x, anchors.start.y] },
          { op: 'lineTo', args: [anchors.end.x, anchors.end.y] },
        ], headTrim, tailTrim);
        if (run.length === 2) {
          drawCompoundLine(
            target,
            { x: run[0].args[0], y: run[0].args[1] },
            { x: run[1].args[0], y: run[1].args[1] },
            el.stroke,
            cmpd,
            scale,
            el.rotation,
          );
        }
      }
      drawPresetLineEndArrows(target, anchors, el.stroke, scale, PT_TO_EMU, { x, y, w, h }, el.rotation, scale * PT_TO_EMU);
      return;
    }

    if (
      !el.stroke ||
      !el.custGeom ||
      el.custGeom.length === 0 ||
      ((!el.stroke.headEnd || el.stroke.headEnd.type === 'none') &&
        (!el.stroke.tailEnd || el.stroke.tailEnd.type === 'none'))
    ) return;

    const { start, end } = getCustGeomEndpoints(el.custGeom);
    if (start && el.stroke.headEnd && el.stroke.headEnd.type !== 'none') {
      drawArrowHead(
        target,
        x + start.x * w,
        y + start.y * h,
        Math.atan2(start.dy * h, start.dx * w),
        el.stroke.headEnd,
        el.stroke,
        scale,
        PT_TO_EMU,
        resolveArrowPaint(target, el.stroke, scale, PT_TO_EMU, x + start.x * w, y + start.y * h,
          Math.atan2(start.dy * h, start.dx * w), el.stroke.headEnd, { x, y, w, h }, el.rotation, scale * PT_TO_EMU),
      );
    }
    if (end && el.stroke.tailEnd && el.stroke.tailEnd.type !== 'none') {
      drawArrowHead(
        target,
        x + end.x * w,
        y + end.y * h,
        Math.atan2(end.dy * h, end.dx * w),
        el.stroke.tailEnd,
        el.stroke,
        scale,
        PT_TO_EMU,
        resolveArrowPaint(target, el.stroke, scale, PT_TO_EMU, x + end.x * w, y + end.y * h,
          Math.atan2(end.dy * h, end.dx * w), el.stroke.tailEnd, { x, y, w, h }, el.rotation, scale * PT_TO_EMU),
      );
    }
  };
  const paintVisibleShapeBody = (target: CanvasRenderingContext2D): void => {
    if (flatBevels.length > 0) {
      const ok = paintBeveledFlat(
        target,
        x,
        y,
        w,
        h,
        flatBevels,
        (octx, ox, oy, ow, oh) =>
          paintShapeBody(octx, undefined, { x: ox, y: oy, w: ow, h: oh }),
        paintContour,
        flatBevelEdgePadCss,
      );
      if (ok) {
        paintLineDecorations(target);
        clearShadow(target);
        return;
      }
    }
    paintShapeBody(target);
    paintLineDecorations(target);
    paintContour?.(target, x, y, w, h);
  };
  paintWithRasterEffects(
    ctx,
    el,
    paintVisibleShapeBody,
    paintVisibleShapeBody,
    effBBox,
    authoredAlignmentAnchor(
      liveTransform,
      x,
      y,
      w,
      h,
      el.shadow?.algn,
    ),
    scale,
    effScale,
    liveTransform,
    Boolean(fillStyle) || hasPreparedImageFill,
    true,
  );

  // Render text inside the rotation context so text follows shape rotation
  if (el.textBody) {
    const defaultTextColor = shapeDefaultTextColor(el, rc);
    const textRotation = shapeTextRotation(el.textBody.vert, el.rotation, el.flipH, el.flipV);
    ctx.save();
    if (el.flipH || el.flipV) {
      const cx = x + w / 2;
      const cy = y + h / 2;
      // The shape itself stays mirrored, but text should remain readable.
      // Apply the same flip again around the shape centre to cancel only the text mirror.
      ctx.translate(cx, cy);
      if (el.flipH) ctx.scale(-1, 1);
      if (el.flipV) ctx.scale(1, -1);
      ctx.translate(-cx, -cy);
    }
    const rotationDelta = (textRotation - el.rotation) % 360;
    if (rotationDelta !== 0) {
      const cx = x + w / 2;
      const cy = y + h / 2;
      ctx.translate(cx, cy);
      ctx.rotate((rotationDelta * Math.PI) / 180);
      ctx.translate(-cx, -cy);
    }
    // For ellipses, PowerPoint positions text relative to the inscribed rectangle
    // (the maximum-area rectangle that fits inside the ellipse: sides = a/√2, b/√2).
    // This only affects non-ctr anchors; ctr anchor is invariant to this inset.
    let tx = x, ty = y, tw = w, th = h;
    if (el.textRect) {
      // SmartArt drawings carry an explicit text frame (<dsp:txXfrm>) that
      // PowerPoint pre-computed against the actual layout — e.g. an arrow's
      // label sits past an overlapping circle node, a roundRect's label avoids
      // an overlapping bottom badge. Honour it verbatim (insets apply within).
      tx = emuToPx(el.textRect.x, scale);
      ty = emuToPx(el.textRect.y, scale);
      tw = emuToPx(el.textRect.width, scale);
      th = emuToPx(el.textRect.height, scale);
    } else if (geom === 'ellipse') {
      const insetX = w * (1 - 1 / Math.SQRT2) / 2;
      const insetY = h * (1 - 1 / Math.SQRT2) / 2;
      tx = x + insetX; ty = y + insetY;
      tw = w / Math.SQRT2; th = h / Math.SQRT2;
    } else {
      // Preset text rectangle (ECMA-376 §20.1.9.21): e.g. an arrow's label sits
      // in the shaft, not the full bbox. Insets (lIns/…) apply within this rect.
      const tr = presetTextRect(geom, x, y, w, h, el.adj, el.adj2);
      if (tr) { tx = tr.tx; ty = tr.ty; tw = tr.tw; th = tr.th; }
    }
    // Carry the same readable rotation into the selectable text overlay.
    renderTextBody(ctx, el.textBody, tx, ty, tw, th, scale, defaultTextColor, textRotation, false, false, themeDefaultColor, slideNumber, rc, shapeTextRunCallback, false, fetchImage);
    ctx.restore();
  }

  ctx.restore();
}

/**
 * Build a canvas path from custGeom path commands.
 * Coordinates are in [0,1] relative to the shape bounding box;
 * the renderer maps them to canvas pixels.
 * Tracks pen position so arcTo can compute the ellipse centre correctly.
 */
const buildCustomPath = buildCustomPathCore;

/**
 * True when a paragraph has renderable content — at least one non-empty text
 * run, or any equation run. Line breaks alone (a paragraph the user created by
 * pressing Enter on an empty line) do NOT count as content.
 *
 * PowerPoint does not draw a bullet/number marker on an empty paragraph and
 * does not advance an autoNum counter for it (a blank line between "1." and
 * "2." stays unnumbered and the sequence continues). ECMA-376 §21.1.2.4.x
 * (CT_Bullet / CT_TextCharBullet / CT_TextAutoNumberBullet) gives no numeric
 * rule for this, so PowerPoint's behaviour is the reference: suppress the
 * marker whenever the paragraph carries no real content. This is the plain
 * "is there content?" test, not a sample-specific heuristic.
 */
export function paragraphHasRenderableContent(para: Paragraph): boolean {
  for (const r of para.runs) {
    if (r.type === 'text' && r.text !== '') return true;
    if (r.type === 'math') return true;
  }
  return false;
}

/**
 * Resolve the bullet/number marker *label string* for a paragraph, mutating
 * the per-level autoNum counter map as a side effect. Returns '' (= no marker)
 * for `none`/`inherit` bullets and for empty paragraphs.
 *
 * Empty-paragraph handling (PowerPoint reference behaviour, see
 * `paragraphHasRenderableContent`): when the paragraph has no renderable
 * content we draw no marker AND do not advance the autoNum counter, so a blank
 * line between numbered items keeps the sequence going (… "1." / "" / "2." …).
 *
 * The counter-reset semantics (clear on char bullets / non-list paragraphs)
 * are intentionally kept here so the same map walk the renderer relied on is
 * exercised by the unit tests. Font and colour resolution stay in the renderer
 * because they depend on canvas/theme context.
 */
export function resolveBulletLabel(
  para: Paragraph,
  autoNumCounters: Map<number, number>,
): string {
  const hasContent = paragraphHasRenderableContent(para);
  if (para.bullet.type === 'char') {
    // Reset counters when switching to char bullets.
    autoNumCounters.clear();
    // The authored code; paragraphBullet converts it against the selected
    // face (symbolFaceSegments), which needs the render context.
    return hasContent ? para.bullet.char : '';
  }
  if (para.bullet.type === 'autoNum') {
    if (!hasContent) return '';
    const lvl = para.lvl;
    if (!autoNumCounters.has(lvl)) {
      autoNumCounters.set(lvl, para.bullet.startAt ?? 1);
    } else {
      autoNumCounters.set(lvl, autoNumCounters.get(lvl)! + 1);
    }
    return formatAutoNum(autoNumCounters.get(lvl)!, para.bullet.numType);
  }
  // none / inherit — not a list paragraph; reset autoNum counters.
  autoNumCounters.clear();
  return '';
}

/** Shared marker content, font, color and size resolution (§21.1.2.4).
 * Layout owns placement; the marker's authored properties do not depend on
 * whether its paragraph advances horizontally or down a stacked column. */
function paragraphBullet(body: TextBody, para: Paragraph, paraDefaultColor: string,
  scale: number, fontScale: number, rc: RenderContext, autoNumCounters: Map<number, number>) {
  // Per ECMA-376 §21.1.2.4.13: when no buSz* is declared, the bullet takes
  // the first run's font size. Using paraDefaultFontSizePx here (the layout
  // lvl1pPr defRPr fallback, typically 18pt) oversizes the bullet so a
  // hanging indent calibrated against the run (12pt) can't contain it —
  // that's why the em-dash was overlapping the text.
  const bulletBaseSizePt = (() => {
    for (const r of para.runs) {
      if (r.type === 'text' && r.fontSize != null) return r.fontSize;
    }
    return para.defFontSize ?? body.defaultFontSize ?? 18;
  })();
  const bulletBaseSizePx = bulletBaseSizePt * PT_TO_EMU * scale * fontScale;

  // ECMA-376 §21.1.2.4.4 (CT_TextCharBullet) / §21.1.2.4.10 (buClrTx): when
  // no explicit `<a:buClr>` is present, the bullet inherits the *first run*'s
  // color, NOT the shape-level default text color. The two diverge on
  // templates where `<p:style><a:fontRef>` resolves to white (lt1) — runs
  // override that with their own `<a:rPr><a:solidFill>`, but bullets without
  // a buClr would otherwise pick up the white default and become invisible
  // (the slide-13 sample-2 regression).
  const firstRunColorHex = (() => {
    for (const r of para.runs) {
      if (r.type === 'text' && r.color) return r.color;
    }
    return null;
  })();
  const bulletInheritedColor = firstRunColorHex
    ? hexToRgba(firstRunColorHex)
    : paraDefaultColor;
  // The marker's authored family: its a:buFont, else the text's
  // (bullet-marker-family.ts, shared with font demand and requests).
  const markerSource = bulletMarkerFamily(para);

  let bulletLabel  = '';
  let bulletSizePx = bulletBaseSizePx;
  let bulletFamily = 'sans-serif';
  let bulletFont   = buildFont(false, false, bulletSizePx, bulletFamily, rc);
  let bulletColor  = bulletInheritedColor;
  let bulletFollowsText = false;
  // Picture bullet (`<a:buBlip>`, §21.1.2.4.2). Resolved to its image + drawn
  // size below; stays null for char/number/none bullets.
  let bulletImage: { imagePath: string; mimeType: string; sizePx: number } | null = null;

  // Resolve the marker label and advance the autoNum counter. Empty
  // paragraphs (Enter on a blank line) draw no marker and do not advance the
  // counter — PowerPoint keeps a blank line between numbered items unnumbered
  // while continuing the sequence. ECMA-376 §21.1.2.4.x gives no numeric
  // rule, so PowerPoint's behaviour is the reference (see resolveBulletLabel).
  bulletLabel = resolveBulletLabel(para, autoNumCounters);

  // The parser may emit the picture-bullet variant (`type: "blip"`), which the
  // shared core `Bullet` type doesn't list — narrow once via asBullet.
  const bullet = asBullet(para.bullet);
  if (bullet.type === 'char') {
    const b = bullet;
    // ECMA-376 §21.1.2.4.10 (buSzPts): an ABSOLUTE point size sizes the marker
    // independent of the run — convert pt → px like any run size
    // (PT_TO_EMU·scale·fontScale). It wins over §21.1.2.4.9 (buSzPct, percent of
    // the run size); with neither, the marker takes the run size (§21.1.2.4.13).
    const bSizePx = b.sizePts != null
      ? b.sizePts * PT_TO_EMU * scale * fontScale
      : b.sizePct != null
        ? bulletBaseSizePx * (b.sizePct / 100)
        : bulletBaseSizePx;
    // §21.1.2.4.3 a:buFont names the face of the marker code; without one
    // (buFontTx, §21.1.2.4.7, or no typeface element) the marker follows the
    // text, the first run's font, as an autoNum marker does. A symbol face
    // keeps every code it draws (Wingdings or Symbol where installed); a code
    // it lacks converts to Unicode, drawn in sans-serif: the symbol face's
    // cmap would re-read the converted character as its own code.
    const markerFamily = normalizeFontFamily(markerSource, rc);
    // The marker is one run in one font: where the face draws one of its
    // codes and lacks another (a face with part of its encoding), it stays
    // as authored.
    const keptFont = buildFont(false, false, bSizePx, markerFamily, rc, bulletLabel);
    const segments = bulletLabel && isSymbolFontFamily(authoredFamilyOf(markerFamily, rc))
      ? symbolFaceSegments(bulletLabel, markerFamily, false, false, rc, keptFont) : null;
    const converted = segments?.some((part) => part.mapped) === true
      && ![...bulletLabel].some((code) => rc.symbolFaces?.draws(code, keptFont) === true);
    // (A wholly kept marker takes the judged text too: a kept bare code may
    // be written F0-shifted there.)
    if (segments && (converted || !segments.some((part) => part.mapped))) {
      bulletLabel = segments.map((part) => part.text).join('');
    } else if (segments) {
      // Partly native: as authored, each kept code in its judged form.
      bulletLabel = [...bulletLabel].map((code) => {
        const parts = symbolFaceSegments(code, markerFamily, false, false, rc, keptFont);
        return parts.length === 1 && !parts[0]!.mapped ? parts[0]!.text : code;
      }).join('');
    }
    const convertedFamily = converted ? 'sans-serif' : markerFamily;
    bulletSizePx = bSizePx;
    bulletFamily = convertedFamily;
    bulletFont  = buildFont(false, false, bSizePx, convertedFamily, rc, bulletLabel);
    bulletColor = b.color ? hexToRgba(b.color) : bulletInheritedColor;
    bulletFollowsText = !b.color;
  } else if (bullet.type === 'autoNum') {
    const b = bullet;
    const bSizePx = b.sizePts != null
      ? b.sizePts * PT_TO_EMU * scale * fontScale
      : b.sizePct != null
        ? bulletBaseSizePx * (b.sizePct / 100)
        : bulletBaseSizePx;
    bulletSizePx = bSizePx;
    bulletFamily = normalizeFontFamily(markerSource, rc);
    bulletFont = buildFont(
      false,
      false,
      bSizePx,
      normalizeFontFamily(markerSource, rc),
      rc,
      bulletLabel,
    );
    // ECMA-376 §21.1.2.4.4 (buClr): an explicit `<a:buClr>` colours the
    // auto-number marker, mirroring the char-bullet branch above. Only when it
    // is absent does the marker fall back to the buClrTx default
    // (§21.1.2.4.5 — the inherited first-run colour).
    bulletColor = bullet.color ? hexToRgba(bullet.color) : bulletInheritedColor;
    bulletFollowsText = !bullet.color;
  } else if (bullet.type === 'blip') {
    // ECMA-376 §21.1.2.4.2 picture bullet. Its height follows the text's em
    // box, scaled by `<a:buSzPct>`, while paint preserves the source aspect
    // (§21.1.2.4.9; default 100%). It's not a glyph, so there is no label —
    // an empty paragraph still draws no marker (bulletLabel stays '' and the
    // draw site gates the image on the first line having content).
    // §21.1.2.4.10 (buSzPts): an absolute point size overrides the §21.1.2.4.9
    // percentage, matching the char-bullet branch above.
    const b = bullet;
    const sizePx = pictureBulletSizePt(body, para, b) * PT_TO_EMU * scale * fontScale;
    bulletImage = { imagePath: b.imagePath, mimeType: b.mimeType, sizePx };
  }

  return { bulletLabel, bulletFont, bulletSizePx, bulletFamily, bulletColor, bulletFollowsText, bulletImage };
}

/**
 * PowerPoint input for stacked vertical text. Paragraph defaults, the stored
 * normAutofit fontScale / lnSpcReduction and paragraph spacing follow the
 * horizontal path; spAutoFit keeps the stored geometry (PowerPoint does not
 * refit an unedited shape). Marker properties share the horizontal resolver;
 * margins and indents are measured in the column reading direction.
 */
function renderStackedTextBody(
  ctx: CanvasRenderingContext2D,
  body: TextBody,
  vert: 'wordArtVert' | 'wordArtVertRtl',
  bx: number,
  by: number,
  bw: number,
  bh: number,
  scale: number,
  bodyDefaultColor: string,
  shapeRotation: number,
  slideNumber: number | undefined,
  rc: RenderContext,
  onTextRun?: TextRunCallback,
  fetchImage?: FetchImage,
): void {
  const fontScale = body.autoFit === 'norm' && body.fontScale != null && body.fontScale > 0 && body.fontScale < 1
    ? body.fontScale : 1;
  const pxPerPt = PT_TO_EMU * scale;
  const inner = drawingMlTextRect(bw, bh, { lIns: body.lIns, rIns: body.rIns, tIns: body.tIns, bIns: body.bIns }, scale);
  const bodyDefaultFontSizePx = (body.defaultFontSize ?? 18) * pxPerPt * fontScale;
  const bodyDefaultBold = body.defaultBold ?? false;
  const bodyDefaultItalic = body.defaultItalic ?? false;
  let sameStyle: ((a: LayoutSegment, b: LayoutSegment) => boolean) | undefined;
  const autoNumCounters = new Map<number, number>();
  const markers: ReturnType<typeof paragraphBullet>[] = [];
  const paragraphs: StackedParagraphInput<LayoutSegment>[] = body.paragraphs.map((para) => {
    const sizePx = para.defFontSize != null ? para.defFontSize * pxPerPt * fontScale : bodyDefaultFontSizePx;
    const color = para.defColor ? hexToRgba(para.defColor) : bodyDefaultColor;
    const marker = paragraphBullet(body, para, color, scale, fontScale, rc, autoNumCounters);
    markers.push(marker);
    const built = paragraphInputRuns(para, sizePx, color, scale, bodyDefaultBold, bodyDefaultItalic, fontScale,
      slideNumber, rc, false, ctx);
    sameStyle ??= built.sameStyle;
    const firstText = built.input.find((item) => item.type === 'text');
    const family = normalizeFontFamily(para.defFontFamily ?? null, rc);
    const bold = para.defBold ?? bodyDefaultBold;
    const italic = para.defItalic ?? bodyDefaultItalic;
    const markStyle: LayoutSegment = firstText?.type === 'text' ? firstText.style : {
      text: '', font: buildFont(bold, italic, sizePx, family, rc, ''), sizePx, color,
      underline: false, strikethrough: false, lineMetric: lineMetricFor(family, bold, italic, rc, ctx), faceFamily: family,
    };
    // §21.1.2.2.2: the insertion position has its own run properties. In
    // particular an explicit noStrike must stop inherited final-mark strokes.
    const endRun = para.endRunProperties;
    const endInput = endRun ? paragraphInputRuns({ ...para, runs: [{ ...endRun, type: 'text', text: ' ' }] },
      sizePx, color, scale, bodyDefaultBold, bodyDefaultItalic, fontScale, slideNumber, rc, false, ctx)
      .input.find(item => item.type === 'text') : undefined;
    const spacing = (pts: number | null, pct: number | undefined): DrawingMlLineSpacing =>
      pct != null ? { type: 'pct', val: pct }
        : pts != null ? { type: 'pts', val: (pts / 100) * fontScale } : undefined;
    return {
      runs: built.input,
      marginStart: emuToPx(para.marL, scale),
      marginEnd: emuToPx(para.marR, scale),
      firstLineIndent: emuToPx(para.indent, scale),
      marker: !paragraphHasRenderableContent(para) ? undefined : marker.bulletLabel ? {
        text: marker.bulletLabel,
        style: { text: marker.bulletLabel, font: marker.bulletFont, sizePx: marker.bulletSizePx,
          color: marker.bulletColor, underline: false, strikethrough: false,
          gradientFill: marker.bulletFollowsText && firstText?.type === 'text'
            ? firstText.style.gradientFill : undefined,
          faceFamily: marker.bulletFamily, lineMetric: lineMetricFor(marker.bulletFamily, false, false, rc, ctx) },
      } : marker.bulletImage ? {
        advance: marker.bulletImage.sizePx, thickness: marker.bulletImage.sizePx,
      } : undefined,
      alignment: para.alignment,
      lineSpacing: para.spaceLine?.type === 'pts'
        ? { type: 'pts', val: powerPointExactLinePoints(para.spaceLine.val) } : para.spaceLine,
      spaceBefore: spacing(para.spaceBefore, para.spaceBeforePct),
      spaceAfter: spacing(para.spaceAfter, para.spaceAfterPct),
      markStyle,
      endMarkStyle: endInput?.type === 'text' ? endInput.style : undefined,
      eastAsianLineBreak: para.eaLnBrk !== false,
    };
  });
  const hasGradient = paragraphs.some(para => para.runs.some(run => run.style?.gradientFill));
  const columnPaints = new WeakMap<StackedPaintFrame, Map<NonNullable<LayoutSegment['gradientFill']>, TextPaint>>();
  const runs = renderStackedText(ctx, {
    vert,
    rect: { left: bx + inner.left, top: by + inner.top, width: inner.width, height: inner.height },
    anchor: body.verticalAnchor,
    anchorCtr: body.anchorCtr === true,
    wrap: body.wrap !== 'none',
    spcFirstLastPara: body.spcFirstLastPara === true,
    lnSpcReduction: body.autoFit === 'norm' ? body.lnSpcReduction ?? 0 : 0,
    pxPerPt,
    paragraphs,
    sameStyle,
    drawMarker: (index, axisX, top) => {
      const para = body.paragraphs[index];
      if (!paragraphHasRenderableContent(para)) return;
      const marker = markers[index];
      const y = top;
      // §21.1.2.4.2: keep a picture marker per paragraph, sized by the shared
      // buSzPct/buSzPts resolver. Electronic PDF export has shown a single
      // image at the box upper-left for stacked text, but that observation is
      // not isolated across image classes/export paths: no compatibility rule.
      ctx.save();
      const image = marker.bulletImage;
      const bitmap = image ? rc.pictureBulletImages?.has(image.imagePath)
        ? rc.pictureBulletImages.get(image.imagePath) : fetchImage
          ? peekCachedBitmapByPath(image.imagePath, fetchImage) : null : null;
      if (image && bitmap) {
        const h = image.sizePx;
        const w = bitmap.height > 0 ? h * bitmap.width / bitmap.height : h;
        ctx.drawImage(bitmap, axisX - w / 2, y, w, h);
      }
      ctx.restore();
    },
    markerPaint: (index, axisX, baseline) => {
      const marker = markers[index];
      const first = paragraphs[index].runs.find(run => run.type === 'text');
      return marker.bulletFollowsText && first?.type === 'text' && first.style.patternFill && !first.style.gradientFill
        ? resolveSegmentTextPaint(ctx, first.style, axisX, baseline, scale) : marker.bulletColor;
    },
    // Upright and turned glyphs share the same top-to-bottom column frame.
    hasColumnPaint: hasGradient ? style => style.gradientFill !== undefined : undefined,
    paintInColumn: (style, frame, draw) => {
      const fill = style.gradientFill!;
      let paints = columnPaints.get(frame);
      if (!paints) columnPaints.set(frame, paints = new Map());
      let paint = paints.get(fill);
      const toColumn = (target: CanvasRenderingContext2D) => {
        target.translate(frame.right, frame.top);
        target.rotate(Math.PI / 2);
      };
      if (paint === undefined) {
        ctx.save();
        toColumn(ctx);
        paint = resolveSegmentTextPaint(ctx, style, 0, 0, scale, {
          x: 0, y: 0, w: frame.length, h: frame.thickness,
        });
        ctx.restore();
        paints.set(fill, paint);
      }
      paintTransformedGradientText(ctx, draw, paint, toColumn);
    },
    drawUnderline: (style, width, columnSizePx, frame, baselineX, top) => {
      if (!style.underline) return;
      const glyphPaint = frame && style.gradientFill
        ? resolveSegmentTextPaint(ctx, style, 0, 0, scale, {
          x: frame.top - top, y: baselineX - frame.right, w: frame.length, h: frame.thickness,
        })
        : style.color;
      paintRunUnderline(ctx, style, 0, 0, width, glyphPaint, scale, rc.dpr, columnSizePx);
    },
    sameUnderline: (a, b) => a.underline === b.underline && a.underlineStyle === b.underlineStyle
      && a.underlineColor === b.underlineColor && a.underlineFill === b.underlineFill
      && a.underlineLine === b.underlineLine && a.underlineLineNoFill === b.underlineLineNoFill
      && a.color === b.color && a.noFill === b.noFill && a.gradientFill === b.gradientFill,
    drawStrike: (style, x, baseline, width, target) => {
      paintRunStrike(target ?? ctx, style, x, baseline, width, target ? target.fillStyle : style.color, rc.dpr);
    },
    drawObject: (style, x, y) => {
      paintEquation(ctx, style, x, y);
    },
  });
  if (!onTextRun) return;
  for (const run of runs) {
    onTextRun({
      text: run.text, inShapeX: run.x - bx, inShapeY: run.y - by, w: run.w, h: run.h,
      fontSize: run.fontSize, font: run.font, shapeX: bx, shapeY: by, shapeW: bw, shapeH: bh,
      rotation: shapeRotation,
      ...(run.hyperlink ? { hyperlink: run.hyperlink } : {}),
    });
  }
}

/** The ink of one segment in the font Canvas resolved: an equation's box,
 * or the glyphs' actual bounding box (0 where the canvas reports none). */
function segmentInk(seg: LayoutSegment, metrics: TextMetrics | null): { ascent: number; descent: number } {
  if (seg.math) return { ascent: seg.math.ascent, descent: seg.math.descent };
  return {
    ascent: metrics && metrics.actualBoundingBoxAscent > 0 ? metrics.actualBoundingBoxAscent : 0,
    descent: metrics && metrics.actualBoundingBoxDescent > 0 ? metrics.actualBoundingBoxDescent : 0,
  };
}

/** The ordinary line model's baseline in a line box: 0.8 of the box, moved
 * down far enough that the tallest ink clears the box top. Paint seats
 * every ordinary-model line by it. */
function ordinaryBaselineOffset(lineHeight: number, inkAscent: number): number {
  return Math.max(lineHeight * 0.8, inkAscent);
}

/** The block height a vertical anchor places: PowerPoint anchors the metric
 * block by its last line's natural descent, not its spaced one (#1610). */
function metricBlockAnchorHeight(
  lines: readonly { lineHeight: number; metricAscent?: number; metricNaturalDescent?: number }[],
  requiredHeight: number,
): number {
  const last = lines[lines.length - 1];
  return last?.metricAscent !== undefined && last.metricNaturalDescent !== undefined
    ? requiredHeight - (last.lineHeight - last.metricAscent) + last.metricNaturalDescent
    : requiredHeight;
}

/** A segment's baseline displacement in paint: the run's a:rPr@baseline
 * (thousandths of a percent of its size; positive raises a superscript). */
function segmentBaselineShift(seg: LayoutSegment): number {
  return seg.baseline ? -(seg.baseline / 100000) * seg.sizePx : 0;
}

// Exported (like `layoutParagraph` / `paintHighlight`) so the picture-bullet
// draw path can be unit-tested against a mock 2D context without standing up a
// full canvas. Not re-exported from index.ts — module-internal otherwise.
export function renderTextBody(
  ctx: CanvasRenderingContext2D,
  body: TextBody,
  bx: number,
  by: number,
  bw: number,
  bh: number,
  scale: number,
  shapeDefaultTextColor: string | null = null,
  shapeRotation = 0,
  shapeFlipH = false,
  shapeFlipV = false,
  themeDefaultColor = '#000000',
  slideNumber?: number,
  rc: RenderContext = { themeMajorFont: null, themeMinorFont: null, dpr: 1 },
  onTextRun?: TextRunCallback,
  measureOnly = false,
  fetchImage?: FetchImage,
  // ECMA-376 §20.1.10.83 `eaVert` ("East Asian Vertical"): CJK glyphs stand
  // UPRIGHT while Latin rotates. Set true ONLY when re-entering horizontally
  // inside the +90°-rotated `eaVert` frame (below), so the run-draw loop applies
  // per-glyph UAX#50 orientation via `drawEaVertRun`. False for `horz` and for
  // `vert`/`vert270` (whose spec meaning IS to rotate every glyph), keeping those
  // paths byte-identical.
  eaVertUpright = false,
  // Table rows measure with the painted line box (when lnSpc is omitted,
  // 1.2 × size per line, or the natural box of an explicit
  // compatLnSpc="0"). Only cells that keep renderTable's earlier rule pass
  // false for a positive row and, without spAutoFit, measure an
  // omitted-lnSpc line by its glyph size.
  measureNaturalLineSpacing = measureOnly,
  // renderTable's per-cell inputs (TableCellText). Only the cell's own flat
  // layout uses them: rotated, stacked and warped re-entries, and any other
  // renderTextBody call, lay out afresh.
  tableCell?: TableCellText,
  // ECMA-376 §20.1.10.83 `mongolianVert`: set only by the rotated re-entry
  // below. Each line box is placed at its reflection across the inset
  // rectangle, so the lines of the +90° frame advance left to right.
  linesReflected = false,
): number | void {
  const tableLayouts = tableCell?.layouts;
  // Layouts of this call at its current font scale: a body laid out again
  // at that scale (the ordinary model after the metric one) breaks each
  // paragraph once. Lines are never modified after layout (see
  // tableParagraphLayout), so reuse paints what a fresh layout would.
  const callLayouts: CallLayouts = { fontScale: undefined, byParagraph: new Map() };
  // A growth-rule table cell is sized and painted by the painted line box.
  // spAutoFit's allowance for the resolved font's design box (#1473) is
  // shape autofit: it resizes a shape, and the host font's bounding box is
  // not the line advance (PowerPoint for Mac control7: table cells with and
  // without spAutoFit, Arial and Cambria Math, keep identical rows and
  // baselines), so it stays out of table cells on the growth rule,
  // in measurement and in paint alike (baseline and vertical anchor), so the
  // row sizing and the glyph placement use one geometry. A cell whose body
  // holds an equation object keeps the earlier rule (renderTable) and never
  // takes this flag.
  const paintedLineBox = tableCell?.paintedLineBox === true;
  // Stacked vertical text (wordArtVert / wordArtVertRtl): upright glyphs one
  // above another in columns; see stacked-text.ts and core layoutStackedText.
  if (body.vert === 'wordArtVert' || body.vert === 'wordArtVertRtl') {
    // Like the rotated modes, a table row measures a vertical body by its box.
    if (measureOnly) return bw;
    renderStackedTextBody(ctx, body, body.vert, bx, by, bw, bh, scale, shapeDefaultTextColor ?? themeDefaultColor,
      shapeRotation, slideNumber, rc, onTextRun, fetchImage);
    return;
  }

  // Vertical text: rotate rendering context so text flows top-to-bottom.
  // "vert", "eaVert" and "mongolianVert" turn 90° clockwise; "vert270"
  // turns 270° (= 90° counterclockwise). `mongolianVert` (§20.1.10.83) is
  // eaVert's glyph orientation with the lines advancing left to right:
  // PowerPoint places `v1` at the left and `v2` to its right with anchor t
  // against the left inset, where eaVert starts at the right (tests/corpus
  // pptx-021 slide 7, cells V3 and V6, Windows and Mac PDFs). In the turned
  // frame that is each line box reflected across the inset rectangle.
  const isVert    = body.vert === 'vert' || body.vert === 'eaVert' || body.vert === 'mongolianVert';
  const isVert270 = body.vert === 'vert270';

  if (isVert || isVert270) {
    // Set up a rotated coordinate space:
    // Centre of the bounding box remains fixed; swap w and h for the text layout.
    const cx = bx + bw / 2;
    const cy = by + bh / 2;
    const vertRot = isVert ? 90 : -90;

    // Wrap onTextRun to convert from the rotated sub-frame back to the original
    // shape frame so that _buildTextLayer can apply a single CSS rotation.
    //
    // In the recursive call the origin is (-bh/2, -bw/2) with axes (bh, bw).
    // For a run at canvas (penX, cursorY) in that sub-frame:
    //   inShapeX_rec = penX + bh/2,  inShapeY_rec = cursorY + bw/2
    //
    // We need the position in the *original* shape frame so that after
    // CSS rotate(shapeRotation + vertRot) the span lands on the same pixel:
    //   inShapeX_span = penX + bw/2 = inShapeX_rec - bh/2 + bw/2
    //   inShapeY_span = cursorY + bh/2 = inShapeY_rec - bw/2 + bh/2
    const wrappedOnTextRun: TextRunCallback | undefined = onTextRun
      ? (run) => onTextRun({
          ...run,
          inShapeX: run.inShapeX - bh / 2 + bw / 2,
          inShapeY: run.inShapeY - bw / 2 + bh / 2,
          shapeX: bx,
          shapeY: by,
          shapeW: bw,
          shapeH: bh,
          rotation: shapeRotation,
          textBodyRotation: vertRot,
        })
      : undefined;

    if (measureOnly) {
      // The rotated sub-frame's content height runs along the original width
      // axis; for a table row the vertical extent is the original box width.
      return bw;
    }
    ctx.save();
    ctx.translate(cx, cy);
    ctx.rotate(isVert270 ? -Math.PI / 2 : Math.PI / 2);
    // After rotation the "width" direction of the new frame is the original height.
    // `eaVert` and `mongolianVert` re-enter with per-glyph uprighting (UAX#50):
    // CJK stands up, Latin stays sideways. `vert`/`vert270` re-enter WITHOUT
    // it — their spec meaning is to rotate every glyph — so those stay
    // byte-identical to before.
    const mongolian = body.vert === 'mongolianVert';
    renderTextBody(ctx, { ...body, vert: 'horz' }, -bh / 2, -bw / 2, bh, bw, scale, shapeDefaultTextColor, 0, false, false, themeDefaultColor, slideNumber, rc, wrappedOnTextRun, false, fetchImage,
      body.vert === 'eaVert' || mongolian, false, undefined, mongolian);
    ctx.restore();
    return;
  }

  // ── WordArt text warp (ECMA-376 §20.1.9.19, prstTxWarp) ──────────────────
  // When the body carries a known warp preset, each glyph is mapped through the
  // preset's envelope rather than laid out flat. This is a *separate* draw path
  // gated on the warp's presence, so every unwarped body renders exactly as
  // before (byte-identical). measureOnly bodies fall through to the flat pass —
  // a warped shape is fixed-size, not a table cell auto-sizing to its text.
  const warp = body.textWarp;
  if (!measureOnly && warp && hasTextWarp(warp.preset)) {
    renderWarpedText(
      ctx,
      body,
      warp.preset,
      warp.adj ?? [],
      bx,
      by,
      bw,
      bh,
      scale,
      shapeDefaultTextColor ?? themeDefaultColor,
      rc,
    );
    return;
  }

  const textRect = drawingMlTextRect(bw, bh, {
    lIns: body.lIns, rIns: body.rIns, tIns: body.tIns, bIns: body.bIns,
  }, scale);
  const lPad = textRect.left;
  const rPad = emuToPx(body.rIns, scale);
  const tPad = emuToPx(body.tIns, scale);
  const bPad = emuToPx(body.bIns, scale);
  // ECMA-376 §20.1.10.5 spAutoFit: "the shape's height and width should resize
  // to accommodate the text". The bbox is no longer a wrap boundary in that
  // mode — the shape grows to fit. Treating spAutoFit as wrap=none on the
  // horizontal axis keeps mixed-size sequences (e.g. "20代", "YoY+11.9%")
  // on one line, matching PowerPoint. Vertical growth is handled below by
  // the spAutoFit branch in the height calculation.
  // ECMA-376 §20.1.10.5 spAutoFit + §20.1.10.7 wrap interaction:
  // - `wrap="none"`: text never wraps (regardless of autoFit).
  // - `wrap="square"` + `<a:spAutoFit/>`: PowerPoint auto-fits the SHAPE to
  //   the text. If the text's natural single-line width fits the bbox, the
  //   shape stays at its current width and the text doesn't wrap (sample-2
  //   slide-13's "20代" textbox: ~50px text in ~70px bbox → no wrap). If
  //   the natural width exceeds the bbox, text wraps and the shape grows
  //   vertically (sample-2 slide-16's "1Q業績 要因" callouts: a single
  //   long Japanese paragraph that has to wrap within a fixed-width bbox).
  // - `wrap="square"` (default) without spAutoFit: always wrap.
  //
  // The pre-pass below measures the paragraphs' total natural width; if
  // every paragraph fits the bbox without wrapping, we keep the spAutoFit
  // "no-wrap" semantics. Otherwise we wrap normally so the long text
  // doesn't run off the side of the shape.
  const baseDoWrap = body.wrap !== 'none';
  const isSpAutoFit = body.autoFit === 'sp';
  // A growth-rule table cell keeps its authored wrap policy: spAutoFit cells
  // lay out like plain cells in PowerPoint table cells (PowerPoint for Mac
  // control7, see useResolvedFontMetrics below), so the shape autofit
  // no-wrap shortcut is not applied there, in sizing or paint.
  const doWrap = isSpAutoFit && !paintedLineBox
    ? (baseDoWrap && naturalWidthExceedsBbox(ctx, body, bw, lPad, rPad, scale, rc, slideNumber))
    : baseDoWrap;
  // ECMA-376 §20.1.10.34 numCol — distribute paragraphs across N text columns.
  const numCol = Math.max(1, body.numCol ?? 1);
  const spcColPx = emuToPx(body.spcCol ?? 0, scale);

  const bodyDefaultBold   = body.defaultBold   ?? false;
  const bodyDefaultItalic = body.defaultItalic ?? false;
  const bodyDefaultColor = shapeDefaultTextColor ?? themeDefaultColor;

  // ── Pass 1: lay out all paragraphs ──────────────────────────────────────

  interface LineEntry {
    line: LayoutLine;
    linePx: number;       // spacing advancement (lineHeight + spaceAfter for last line)
    lineHeight: number;   // pure line height used for baseline positioning (without spaceAfter)
    naturalLineHeight: number;
    metricNaturalAscent?: number;
    baselineLineHeight: number; // authored box used only to seat this line's glyph baseline
    topGapPx: number;     // spaceBefore for first line of paragraph
    textXOffset: number;  // additional X offset for first-line indent (non-bullet)
    bulletLabel: string;  // text to render as bullet ('' = none)
    bulletFont: string;
    bulletColor: string;
    bulletFollowsText: boolean;
    bulletX: number;      // canvas X for bullet
    // Picture bullet (`<a:buBlip>`, §21.1.2.4.2): the resolved image + its
    // authored height in px (scaled by buSzPct); painting preserves the source
    // aspect ratio. null when this paragraph has no picture bullet. Only set on
    // the paragraph's first line.
    bulletImage: { imagePath: string; mimeType: string; sizePx: number } | null;
    textX: number;        // canvas X for text
    textMaxW: number;     // max wrap width
    alignment: string;
    isLastLine: boolean;
    para: Paragraph;
    /** This spAutoFit line replaces an authored-font design floor with metrics
     * from the font Canvas actually resolved. */
    useResolvedFontMetrics: boolean;
    /** PowerPoint's metric ascent of the spaced line (px), when every run of
     * the body has a known face; undefined for the ordinary 0.8 × line model. */
    metricAscent?: number;
    /** The line's natural (unspaced) descent in the metric model. */
    metricNaturalDescent?: number;
  }

  // buildLayout runs Pass 1 at a given font scale (1.0 = normal; <1 = normAutoFit shrink)
  // `spacingScale` (model sources with shrinkOnOverflow): LibreOffice's
  // spacing factor, which scales proportional/single line heights and
  // paragraph spacing instead of PowerPoint's lnSpcReduction/fontScale.
  const buildLayout = (fontScale: number, metric: boolean, spacingScale?: number): {
    allLines: LineEntry[];
    totalHeight: number;
    requiredHeight: number;
    metricOk: boolean;
  } => {
  const bodyDefaultFontSizePx = (body.defaultFontSize ?? 18) * PT_TO_EMU * scale * fontScale;
  const lineSpacingReduction = spacingScale != null
    ? 1 - spacingScale
    : body.autoFit === 'norm' && body.lnSpcReduction != null ? body.lnSpcReduction : null;
  const allLines: LineEntry[] = [];
  let totalHeight = 0;
  // Visual bounds may be taller than the baseline advance. This is especially
  // important for spAutoFit: the live Canvas font box must enlarge the SHAPE
  // enough to contain the last line, but must not silently become the pitch of
  // every preceding line when a:lnSpc is omitted (#1473).
  let requiredHeight = 0;
  // Every line must resolve PowerPoint's metric split (see
  // powerpoint-line-metrics.ts) for the body to use it; one body never mixes
  // the two line models.
  let metricOk = metric;

  // AutoNum counters per list level
  const autoNumCounters = new Map<number, number>();

  for (let paraIdx = 0; paraIdx < body.paragraphs.length; paraIdx++) {
    const para = body.paragraphs[paraIdx];
    const marLPx   = emuToPx(para.marL,   scale);
    const marRPx   = emuToPx(para.marR,   scale);
    const indentPx = emuToPx(para.indent, scale);

    // Para-level defaults (cascade: para defRPr → body default)
    const paraDefaultFontSizePx = para.defFontSize != null
      ? para.defFontSize * PT_TO_EMU * scale * fontScale : bodyDefaultFontSizePx;
    const paraDefaultColor = para.defColor
      ? hexToRgba(para.defColor) : bodyDefaultColor;

    // Bullet resolution. A picture bullet (`blip`) occupies the gutter exactly
    // like a char/autoNum marker, so it must suppress the first-line hanging
    // indent too — otherwise the first line of a hanging-indent list starts at
    // the bullet's x and renders ON TOP of the picture (cf. the char-bullet em-
    // dash overlap noted below, and docx PR #476).
    const hasBullet = paragraphHasBullet(para);

    const { bulletLabel, bulletFont, bulletColor, bulletFollowsText, bulletImage } =
      paragraphBullet(body, para, paraDefaultColor, scale, fontScale, rc, autoNumCounters);

    // Text start X and wrap width.
    //
    // ECMA-376 §20.1.10.34 numCol — the bbox is split into N equal columns
    // separated by `spcCol` gutters, and paragraphs flow column-by-column.
    // For Pass 1 we lay out at the column width so wrapping & line counts are
    // correct; Pass 2 reuses the same lines and just shifts the X origin per
    // column. textX/bulletX below are relative to column 0; the column shift
    // is added later when we walk `allLines`.
    const colWidth = numCol > 1
      ? (bw - lPad - rPad - (numCol - 1) * spcColPx) / numCol
      : bw - lPad - rPad;
    const textX    = bx + lPad + marLPx;
    // The marker seats at the RAW (signed) indent — a hanging gutter is negative,
    // so this is deliberately NOT routed through firstLineIndentPxFor (which is
    // the non-bullet first-line TEXT shift). Keep them distinct.
    const bulletX  = bx + lPad + marLPx + indentPx;
    const textMaxW = colWidth - marLPx - marRPx;

    const maxW = doWrap ? textMaxW : Infinity;
    // A signed first-line indent changes ONLY the first line's wrap budget
    // (continuation lines keep the full width). firstLineIndentPxFor keeps this
    // in lockstep with the draw-side `textXOffset` (§below) and the
    // naturalWidthExceedsBbox measurement; a bullet's gutter contributes 0.
    const firstLineIndentPx = firstLineIndentPxFor(hasBullet, indentPx);
    const lines = tableParagraphLayout(tableLayouts, callLayouts, ctx, para, maxW, paraDefaultFontSizePx, paraDefaultColor, scale, marLPx, bodyDefaultBold, bodyDefaultItalic, fontScale, slideNumber, rc, firstLineIndentPx);

    // spaceBefore/After are in hundredths of a point → convert to canvas px.
    // Percentage forms (ECMA-376 §21.1.2.3.11 spcPct) are resolved per line
    // below, against the text size of the line the spacing is attached to.
    const paraSpacingScale = spacingScale ?? fontScale;
    const spaceBeforePx = para.spaceBefore != null ? (para.spaceBefore / 100) * PT_TO_EMU * scale * paraSpacingScale : 0;
    const spaceAfterPx  = para.spaceAfter  != null ? (para.spaceAfter  / 100) * PT_TO_EMU * scale * paraSpacingScale : 0;

    for (let i = 0; i < lines.length; i++) {
      // Not const: fontAlgn below gives this pass its own copy of the line.
      let line = lines[i];
      const isFirst = i === 0;
      const isLast  = i === lines.length - 1;

      // Line height: use the max font size among rendered segments. The layout
      // default (paraDefaultFontSizePx) is used only as a fallback for empty
      // paragraphs — otherwise PowerPoint slide-layouts with placeholder
      // defaults like `defRPr sz="30000"` (300pt prompt-text marker) would
      // inflate lineHeight and push real 24pt runs far below the anchor.
      let maxSizePx = 0;
      const metricRuns: { sizePx: number; face: PowerPointFaceMetrics }[] = [];
      // Measure the fonts Canvas actually resolved (including browser
      // substitutions). A tall live font box is retained for containment under
      // spAutoFit, but PowerPoint does not repeat that box as the implicit
      // baseline pitch when `<a:lnSpc>` is omitted.
      let resolvedFontLine = 0;
      for (const seg of line.segments) {
        // For an equation, the line must be at least as tall as its own font
        // size (so a short label like "y"/"p"/"z" gets the normal font-ascent
        // baseline and sits where PowerPoint puts it — not floated up by its
        // tight ink box), AND tall enough for its visual box (fractions, norms,
        // big operators) to fit inside the 1.2× leading.
        const effSize = seg.math
          ? Math.max(seg.sizePx, (seg.math.ascent + seg.math.descent) / 1.2)
          : seg.sizePx;
        if (effSize > maxSizePx) maxSizePx = effSize;
        if (seg.math) metricOk = false;
        else if (!seg.isTab) {
          if (seg.lineMetric === undefined) metricOk = false;
          else metricRuns.push({ sizePx: seg.sizePx, face: seg.lineMetric });
          // A run's latin face sizes its line even where an East Asian or
          // symbol segment draws no latin glyph; an unused ea or cs face does
          // not (#1610 supplements 2 and 3).
          if (seg.lineMetricLatin === null) metricOk = false;
          else if (seg.lineMetricLatin !== undefined
            && seg.lineMetricLatin !== seg.lineMetric) {
            metricRuns.push({ sizePx: seg.sizePx, face: seg.lineMetricLatin });
          }
        }
        if (!seg.math) {
          if (isSpAutoFit) {
            ctx.font = seg.font;
            const metrics = ctx.measureText(seg.text || FONT_BASELINE_SENTINEL);
            const fontAscent = metrics.fontBoundingBoxAscent ?? 0;
            const fontDescent = metrics.fontBoundingBoxDescent ?? 0;
            const resolved = fontAscent + fontDescent;
            if (resolved > resolvedFontLine) resolvedFontLine = resolved;
          }
        }
      }
      // Break / end-of-paragraph marks after text: their face at the size of
      // the run they follow (layoutParagraph `followingMark`). A mark whose
      // face has no reference metrics (a generic or embedded family) draws
      // nothing, so it is left out rather than taking the whole body off the
      // metric model.
      for (const mark of line.metricMarks ?? []) {
        if (mark.lineMetric !== undefined) metricRuns.push({ sizePx: mark.sizePx, face: mark.lineMetric });
      }
      if (maxSizePx === 0) maxSizePx = paraDefaultFontSizePx;
      const textMaxSizePx = maxSizePx;
      // Bullet font size also counts, except in a growth-rule table cell: a
      // PowerPoint for Mac control (1 x 3, 24pt rows, zero margins, 20pt
      // Arial "Hg", hanging indent) keeps rows 24/24/24 and the text
      // baseline at 18.96pt with no bullet, "•" at 100/200/300%, "1." at
      // 200% and a Cambria Math "•" at 200%, the marker ink overflowing
      // above the row (-9.49pt at 300%). The line is sized and seated by its
      // text runs only there (control8, 2026-11-29).
      if (isFirst && bulletLabel && !paintedLineBox) {
        ctx.font = bulletFont;
        const bm = ctx.measureText(FONT_BASELINE_SENTINEL);
        const bSizeApprox = bm.actualBoundingBoxAscent + bm.actualBoundingBoxDescent;
        if (bSizeApprox > maxSizePx) maxSizePx = bSizeApprox;
      }
      // A picture bullet's box also counts toward the line height so a tall
      // bitmap marker isn't clipped by a short first line.
      if (isFirst && bulletImage && bulletImage.sizePx > maxSizePx) {
        maxSizePx = bulletImage.sizePx;
      }
      // A marker taller than the text is outside the #1610 controls.
      if (maxSizePx > textMaxSizePx) metricOk = false;

      // PowerPoint's natural single-line pitch is 120% of the authored text size.
      // An Office-produced boundary deck confirms that this is independent of
      // the chosen font and of spAutoFit: Meiryo and Arial, fixed and spAutoFit
      // shapes all keep the same omitted-lnSpc pitch at a given point size.
      // Percentage spacing scales this renderer's PowerPoint-compatible natural
      // line box (ECMA-376 §21.1.2.2.5/.11 defines the authored percentage;
      // Office output supplies the line-box compatibility behaviour).
      // PowerPoint grows a positive a:tr@h to its content (observed). A
      // PowerPoint table control with 16pt text,
      // 120% lnSpc and 8.5pt vertical cell margins grows a 36.85pt row;
      // changing only lnSpc to 100% or the margins to zero does not. Explicit
      // percentage spacing therefore consumes the painted natural line box
      // even for one final line. Omitted lnSpc does too: PowerPoint PDF
      // controls (Windows and Mac) with zero cell margins grow 12, 20 and
      // 22pt minima holding one 20pt line to 24pt, 44 and 30pt minima holding
      // two to 48pt, a 6pt minimum holding one 10pt line to 12pt, and add
      // 3.6pt marT/marB on top (31.2pt). Neither path uses a substituted
      // font's design box.
      const naturalSingle = maxSizePx * 1.2;
      // A growth-rule cell drops spAutoFit's design-box allowance for lines of
      // glyph runs. PowerPoint for Mac control7 pairs table cells with and
      // without <a:spAutoFit/>: two Arial 20pt lines at exact 16pt (rows
      // 24/32.55/24, baselines 12.00 and 28.08), 20pt Cambria Math "Hg" with
      // its tall design box and 20pt Arial "Hg" (both 24/24/24, baseline
      // 18.96) are identical, so in a table cell spAutoFit changes neither
      // the row height nor the baseline, and a tall design box does not move
      // the baseline. (A cell holding an equation is not paintedLineBox.)
      const useResolvedFontMetrics = isSpAutoFit && !paintedLineBox
        && resolvedFontLine > naturalSingle;
      // A live resolved font box describes containment, not baseline advance.
      // Keeping the two values separate prevents a tall Meiryo design box from
      // being repeated between every pair of lines under spAutoFit (#1473).
      const implicitSingle = naturalSingle;
      // Paint and table measurement agree on the line box. The glyph-box
      // measure below is kept only for rows that keep renderTable's earlier
      // rule (measureNaturalLineSpacing false).
      const paintedLineHeight = drawingMlLineHeight(
        implicitSingle, para.spaceLine, PT_TO_EMU * scale,
      );
      let lineHeight = paintedLineHeight;
      if (measureOnly && !isSpAutoFit && !measureNaturalLineSpacing) {
        if (!para.spaceLine) {
          lineHeight = maxSizePx;
        }
      }
      // PowerPoint retains its established percentage-line advance, but seats
      // glyphs from a tall resolved fallback inside the authored percentage
      // box. Keeping that box separate from `lineHeight` fixes the first-line
      // origin without tightening every continuation line in the paragraph.
      const baselineLineHeight = para.spaceLine?.type === 'pct'
        ? maxSizePx * (para.spaceLine.val / 100000)
        : lineHeight;
      // normAutofit lnSpcReduction (ECMA-376 §21.1.2.1.3): PowerPoint reduces
      // each paragraph's line spacing by this fraction alongside the font
      // shrink. Apply it only when normAutofit stored a value AND the paragraph
      // has PERCENTAGE line spacing — the spec's normative note reads "This
      // attribute applies only to paragraphs with percentage line spacing." pct
      // and the implicit single (= 100 % percentage) qualify; an absolute
      // spcPts height does not.
      // LibreOffice's spacing factor (editeng CreateLines) scales single and
      // proportional lines alike: its ODF import reads a 100% line height as
      // single spacing (the Off rule), which the factor scales too.
      if (lineSpacingReduction != null && para.spaceLine?.type !== 'pts') {
        lineHeight *= 1 - lineSpacingReduction;
      }
      // PowerPoint's metric line (#1610, powerpoint-line-metrics.ts): the
      // same 1.2 × size box, split at the baseline by the runs' faces and
      // re-divided for lnSpc by the shared DrawingML rule. An empty line (no
      // glyphs) takes a 0.8 split; its split moves no visible glyph and the
      // next line's top depends only on the line height. spcPts is rounded to
      // whole points first.
      let metricAscent: number | undefined;
      let metricNaturalDescent: number | undefined;
      let metricNaturalAscent: number | undefined;
      // A percentage spcBef/spcAft is a fraction of one natural line: 1.2 ×
      // size in the #1610 model, the natural box under compatLnSpc="0".
      let pctSpacingUnit = naturalSingle;
      // An explicit compatLnSpc="0" selects the #1604 natural box
      // (powerPointCompatOffNaturalLine). Its face participation is the
      // #1610 one (the run's own face and its latin face). A line with no
      // glyph run has no measured box in that model, and neither has a face
      // without Excel tables; either keeps the ordinary model for the body.
      const compatOff = body.compatLnSpc === false;
      if (metric && metricOk && compatOff
        && (metricRuns.length === 0 || metricRuns.some((r) => r.face.excel === undefined))) {
        metricOk = false;
      }
      // pPr@fontAlgn t / ctr / b (powerPointFontAlgnReference): the line box
      // is split at its alignment reference and each glyph run is offset from
      // it. A line without runs has nothing to align and keeps the baseline
      // rule.
      const fontAlgn = para.fontAlgn;
      let alignedLine: { ascent: number; descent: number } | undefined;
      if (metric && metricOk && fontAlgn && metricRuns.length > 0) {
        const unitPx = POWERPOINT_FONT_ALGN_UNIT_PT * PT_TO_EMU * scale;
        alignedLine = powerPointFontAlgnReference(fontAlgn, metricRuns, compatOff, unitPx);
        if (!alignedLine) metricOk = false;
        // The offsets belong to this metric pass only. They go on a copy of
        // the line, never on the laid-out segments: a pass the body discards
        // (metricOk false later) must not leave them on lines that the
        // ordinary-model pass, or a table's measured-layout reuse
        // (tableParagraphLayout), paints again.
        const offsets: number[] = [];
        for (const seg of line.segments) {
          if (!alignedLine) break;
          if (seg.isTab || !seg.text) {
            offsets.push(NaN);
            continue;
          }
          const offset = seg.lineMetric
            && powerPointFontAlgnOffset(fontAlgn, { sizePx: seg.sizePx, face: seg.lineMetric }, compatOff, unitPx);
          if (offset === undefined) {
            metricOk = false;
            break;
          }
          offsets.push(offset);
        }
        if (metricOk) {
          line = {
            ...line,
            segments: line.segments.map((seg, k) =>
              Number.isNaN(offsets[k]) ? seg : { ...seg, fontAlgnOffsetPx: offsets[k] }),
          };
        }
      }
      if (metric && metricOk && !(measureOnly && !isSpAutoFit && !measureNaturalLineSpacing && !para.spaceLine)) {
        const natural = alignedLine ?? (compatOff
          ? powerPointCompatOffNaturalLine(metricRuns.map((r) => ({ sizePx: r.sizePx, box: r.face.excel! })))
          : metricRuns.length > 0
            ? powerPointNaturalLine(metricRuns.map((r) => ({ sizePx: r.sizePx, share: r.face.share })))
            : { ascent: naturalSingle * 0.8, descent: naturalSingle * 0.2 });
        if (compatOff) pctSpacingUnit = natural.ascent + natural.descent;
        const spacing = para.spaceLine?.type === 'pts'
          ? { type: 'pts' as const, val: powerPointExactLinePoints(para.spaceLine.val) }
          : para.spaceLine;
        const box = drawingMlSpacedLineBox(natural, spacing, PT_TO_EMU * scale,
          lineSpacingReduction ?? 0);
        lineHeight = box.ascent + box.descent;
        metricAscent = box.ascent;
        metricNaturalDescent = natural.descent;
        metricNaturalAscent = natural.ascent;
      }
      // ECMA-376 §21.1.2.2.9-.10 with §21.1.2.3.11: a percentage spcBef /
      // spcAft is a fraction of the text size, 100000 being one line. It is
      // taken from the first line for space before and from the last line for
      // space after. PowerPoint's unit is one single line of that text: its
      // largest size × 1.2. It does not depend on the paragraph's lnSpc,
      // lnSpcReduction, or a substituted font's design line. This comes from
      // PowerPoint's PDF of a spacing control deck: 100% before and after
      // 40 pt Arial or Meiryo adds 48 pt with lnSpc 100% and with lnSpc 80%.
      // A 20 pt line adds 24 pt, a 20 + 40 pt line adds 48 pt, and a two-line
      // paragraph uses its first line for before and its last line for after.
      // Paint and table measurement use the same base.
      const lineSpaceAfterPx = isLast && para.spaceAfterPct != null
        ? pctSpacingUnit * (para.spaceAfterPct / 100000)
        : spaceAfterPx;
      const lineSpaceBeforePx = isFirst && para.spaceBeforePct != null
        ? pctSpacingUnit * (para.spaceBeforePct / 100000)
        : spaceBeforePx;
      // ECMA-376 §21.1.2.1.1 bodyPr@spcFirstLastPara (default false): the
      // first paragraph's space before and the last paragraph's space after
      // are not respected at the edges of the text body. PowerPoint PDF
      // controls agree for t/ctr/b anchors in both pts and pct: with the
      // attribute absent or 0 the edge spacing moves no glyph, and only 1
      // applies it. A trailing empty paragraph turns the previous spcAft into
      // inter-paragraph spacing, which is respected.
      const respectEdges = body.spcFirstLastPara === true;
      const lastParagraph = paraIdx === body.paragraphs.length - 1;
      const linePx  = lineHeight
        + (isLast && (respectEdges || !lastParagraph) ? lineSpaceAfterPx : 0);
      const topGap  = isFirst && (respectEdges || paraIdx > 0) ? lineSpaceBeforePx : 0;
      // Preserve the signed non-bullet first-line indent in draw, wrapping and
      // spAutoFit measurement alike. Continuation lines remain at marL.
      const textXOffset = isFirst ? firstLineIndentPxFor(hasBullet, indentPx) : 0;

      // Picture bullets, like char/number markers, are drawn only on the
      // paragraph's first line and only when that line carries content (an
      // empty paragraph gets no marker — PowerPoint behaviour, mirroring
      // resolveBulletLabel's empty-paragraph handling).
      const lineHasContent = line.segments.some(
        (s) => (s.text && s.text.length > 0) || s.math != null,
      );
      const entryBulletImage = isFirst && lineHasContent ? bulletImage : null;

      allLines.push({
        line, linePx, lineHeight, baselineLineHeight, topGapPx: topGap,
        naturalLineHeight: metricNaturalAscent === undefined
          ? naturalSingle : metricNaturalAscent + metricNaturalDescent!,
        metricNaturalAscent,
        textXOffset,
        bulletLabel: isFirst ? bulletLabel : '',
        bulletFont, bulletColor, bulletFollowsText, bulletX,
        bulletImage: entryBulletImage,
        textX, textMaxW,
        alignment: para.alignment,
        isLastLine: isLast,
        para,
        useResolvedFontMetrics: metricAscent === undefined && useResolvedFontMetrics,
        metricAscent,
        metricNaturalDescent,
      });
      const lineTop = totalHeight + topGap;
      totalHeight += linePx + topGap;
      const requiredLineHeight = useResolvedFontMetrics && metricAscent === undefined
        ? Math.max(lineHeight, resolvedFontLine)
        : lineHeight;
      requiredHeight = Math.max(
        requiredHeight,
        totalHeight,
        // The space after actually applied to this line: percentage and
        // spcFirstLastPara edge rules included (linePx above).
        lineTop + requiredLineHeight + (linePx - lineHeight),
      );
    }
  }

  return { allLines, totalHeight, requiredHeight, metricOk };
  }; // end buildLayout

  // Try PowerPoint's metric line model first; a body with any face outside
  // it is laid out again with the ordinary model.
  let useMetricLines = true;
  const layoutAt = (fontScale: number, spacingScale?: number) => {
    let layout = buildLayout(fontScale, useMetricLines, spacingScale);
    if (useMetricLines && !layout.metricOk) {
      useMetricLines = false;
      layout = buildLayout(fontScale, false, spacingScale);
    }
    return layout;
  };
  let { allLines, requiredHeight } = layoutAt(1.0);

  // ── normAutoFit ──────────────────────────────────────────────────────────
  // ECMA-376 §21.1.2.1.3 gives an omitted fontScale the value 100% and an
  // omitted lnSpcReduction the value 0%. PowerPoint did not synthesize a
  // fontScale while opening, exporting, or saving an unchanged file.
  // Mac PowerPoint PDF controls kept 24 pt text at 100% with no stored scale
  // across fitting and overflowing boxes (44–140 pt), 90–120% line spacing,
  // point/percentage paragraph spacing, a trailing paragraph, installed and
  // substituted fonts, and slide-local/layout-inherited placeholders. Stored
  // 50% and 80% scales were honored even when they did not fit the content.
  // Therefore our own text metrics must not manufacture a new scale here.
  if (body.autoFit === 'norm') {
    if (body.fontScale != null && body.fontScale > 0) {
      if (body.fontScale < 1.0) ({ allLines, requiredHeight } = layoutAt(body.fontScale));
    } else if (body.shrinkOnOverflow && !measureOnly) {
      // ODF style:shrink-to-fit (model sources): LibreOffice stores no scale
      // and derives it while formatting (editeng ImpEditEngine::
      // ScaleContentToFitWindow). When the text overflows the frame's
      // content height it tries these (font, spacing) levels in order and
      // keeps the first that fits, else the last. The spacing factor scales
      // single/proportional line heights and paragraph spacing.
      // The content must fit the frame both ways (ODF §20.360): a line may
      // overflow the width (no-wrap text, or an unbreakable piece wider
      // than the column), and with several text columns the height that
      // must fit is each column's share as the lines are distributed below.
      const available = Math.max(0, bh - tPad - bPad);
      const heightOverflows = (lines: LineEntry[], height: number): boolean => {
        if (numCol <= 1 || height <= available) return height > available;
        const perColumn = Math.ceil(lines.length / numCol);
        for (let start = 0; start < lines.length; start += perColumn) {
          let columnHeight = 0;
          for (const entry of lines.slice(start, start + perColumn)) {
            columnHeight += entry.topGapPx + entry.linePx;
          }
          if (columnHeight > available + 0.5) return true;
        }
        return false;
      };
      const overflows = (lines: LineEntry[], height: number) =>
        heightOverflows(lines, height) || lines.some((entry) => lineOverflowsWidth(ctx, entry));
      if (overflows(allLines, requiredHeight)) {
        for (const [font, spacing] of LIBREOFFICE_SHRINK_LEVELS) {
          ({ allLines, requiredHeight } = layoutAt(font, spacing));
          if (!overflows(allLines, requiredHeight)) break;
        }
      }
    }
  }

  // ── measure-only: return the content height the text body needs ─────────
  // Used by renderTable to grow rows to fit their tallest cell (observed
  // PowerPoint behaviour; ECMA-376 §21.1.3.18 only defines the row height).
  // Returns padding + laid-out text height.
  if (measureOnly) {
    // A growth-rule table cell holds its line boxes. On the reference-metric
    // line model it also holds, below the last box, the last line's natural
    // descent where that reaches further (on the ordinary model
    // metricBlockAnchorHeight is requiredHeight, so only the boxes count): PowerPoint
    // for Mac control6 (Arial 20pt, a:tr@h 24pt, zero margins) grows two
    // lines at exact 16pt to 32.55pt, the two 16pt boxes less the last
    // line's spaced descent (4pt) plus its natural one (4.555pt), the same
    // block the vertical anchor places (metricBlockAnchorHeight). Glyph ink
    // takes no part: ink above the first box (-2.31pt; "ÂÊ" at exact 14pt,
    // -6.88pt) and a subscript's ink below the row (26.74pt in a 24pt row)
    // overflow the row there.
    return tPad + (paintedLineBox
      ? Math.max(requiredHeight, metricBlockAnchorHeight(allLines, requiredHeight))
      : requiredHeight) + bPad;
  }

  // ── anchor="b" with bh=0: auto-height growing upward from by ────────────
  // When cy=0 and anchor="b", off_y is the bottom anchor; shape grows upward.
  const anchor = body.verticalAnchor ?? 't';
  let effectiveBy = by;
  let effectiveBh: number;
  if (bh === 0 && anchor === 'b') {
    effectiveBh = tPad + requiredHeight + bPad;
    effectiveBy = by - effectiveBh;
  } else {
    // spAutoFit (§21.1.2.1.4) asks the editor to resize the shape to its text,
    // and PowerPoint writes the resized extents when it saves. Rendering and
    // PDF export keep the authored extents (#1610 controls: 60 pt and 300 pt
    // boxes holding 100 pt text, anchor t and ctr, are laid out exactly as
    // with noAutofit; a centred block overflows both edges). Only a zero
    // height, which has no box to anchor in, still takes the content height.
    effectiveBh = body.autoFit === 'sp' && bh === 0
      ? tPad + requiredHeight + bPad
      : bh;
  }

  // ── Vertical anchor ─────────────────────────────────────────────────────
  // PowerPoint anchors the metric block by its last line's natural descent,
  // not by the spaced one: an lnSpc/spcPts change below the last baseline
  // does not move a bottom-anchored block (#1610 controls: two 100 pt lines
  // at 80/90/150 % and 100/140 pt, ctr and b, Arial and Meiryo; normAutofit
  // lnSpcReduction likewise).
  const lastMetric = allLines[allLines.length - 1];
  // Model sources with shrink-to-fit fitted the text per column: when the
  // lines are distributed over columns (below), the block anchored is the
  // tallest column, not all lines stacked.
  const columnedHeight = (() => {
    if (!body.shrinkOnOverflow || numCol <= 1 || bh === 0 || allLines.length === 0) return null;
    const trailing = Math.max(0, lastMetric.linePx - lastMetric.lineHeight);
    if (requiredHeight - trailing <= Math.max(0, bh - tPad - bPad) + 0.5) return null;
    const perColumn = Math.ceil(allLines.length / numCol);
    let tallest = 0;
    for (let start = 0; start < allLines.length; start += perColumn) {
      let height = 0;
      for (const entry of allLines.slice(start, start + perColumn)) height += entry.topGapPx + entry.linePx;
      tallest = Math.max(tallest, height);
    }
    return tallest;
  })();
  const anchorHeight = columnedHeight ?? metricBlockAnchorHeight(allLines, requiredHeight);
  let cursorY: number;
  const contentH = Math.max(0, effectiveBh - tPad - bPad);
  if (anchor === 'ctr') {
    cursorY = effectiveBy + drawingMlBlockTop('ctr', {
      left: lPad, top: tPad, width: bw - lPad - rPad, height: contentH,
    }, anchorHeight);
  } else if (anchor === 'b') {
    cursorY = effectiveBy + effectiveBh - bPad - anchorHeight;
  } else {
    cursorY = effectiveBy + tPad;
  }

  // ── Pass 2: render ───────────────────────────────────────────────────────
  ctx.save();
  // penX / baseline are computed manually below, so the canvas text origin
  // must be normalized before fillText() or alignment/anchor math will drift.
  ctx.textAlign = 'left';
  ctx.textBaseline = 'alphabetic';
  // ECMA-376 §20.1.2.3.6 (a:bodyPr): PowerPoint does NOT clip text that
  // overflows its shape — the text simply renders past the shape bounds and
  // can overlap with adjacent elements. Our previous behavior clipped, which
  // cropped long text in fixed-height boxes. Only clip when the caller has
  // opted into wrap=none AND a finite x-axis rectangle (rare), which we
  // approximate here by skipping clipping entirely for the default bodyPr.
  // `body.wrap === "none"` means horizontal non-wrap; it doesn't affect
  // clipping per spec either, so we just don't clip.

  // Multi-column flow state. PowerPoint's actual behaviour with `numCol`:
  //
  // - If the total content height fits within a single column, ALL paragraphs
  //   stay in column 0 even when `numCol > 1`. (Sample-2 slide-13's "従来"
  //   box has 4 paragraphs in a `numCol="2"` body; PowerPoint stacks them
  //   vertically because they fit, not 2+2.)
  // - Otherwise, paragraphs are distributed *balanced* (each column gets
  //   roughly ⌈N/numCol⌉ entries) so parallel rows across columns line up.
  //   (Sample-2 slide-13's "新機能" box has 9 paragraphs that overflow a
  //   single column; the right column starts with a blank paragraph so the
  //   blue 利用履歴/価値観/属性詳細 sit at the same y as 年齢/性別/居住地.)
  //
  // A pure overflow-driven advance would either pack column 0 maximally and
  // shift the right column up (breaking row alignment) or never collapse
  // multi-col to single when content fits.
  //
  // We pre-compute, for each entry, which column it belongs to. Column 0
  // starts at the initial cursorY; each subsequent column resets the cursor
  // and shifts X by colWidth + spcCol.
  const colTopY = cursorY;
  const colWidthShift = numCol > 1
    ? (bw - lPad - rPad - (numCol - 1) * spcColPx) / numCol + spcColPx
    : 0;
  const colHeightCapacity = Math.max(0, effectiveBh - tPad - bPad);
  // When `bh === 0` (caller relies on auto-height) the capacity is unbounded
  // and content always fits, so a multi-col directive collapses to single col.
  // `spcAft` is spacing AFTER a paragraph. On the final line there is no
  // following content, so that trailing gap cannot by itself fill the column
  // and force otherwise-fitting text into the next overflow container
  // (ECMA-376 §21.1.2.1.1 bodyPr@numCol). Keep it for drawing/anchoring, but
  // exclude it from the one-column overflow decision. A common boundary case
  // is a heading plus three short bullets whose final 3pt spcAft alone crosses
  // a rounded-rectangle text-rect capacity.
  const lastEntry = allLines[allLines.length - 1];
  const trailingSpaceAfter = lastEntry
    ? Math.max(0, lastEntry.linePx - lastEntry.lineHeight)
    : 0;
  const occupiedHeight = requiredHeight - trailingSpaceAfter;
  const fitsInOneCol = bh === 0 || occupiedHeight <= colHeightCapacity + 0.5;
  const useMultiCol = numCol > 1 && !fitsInOneCol;
  const linesPerCol = useMultiCol ? Math.ceil(allLines.length / numCol) : allLines.length;
  let colIdx = 0;
  let entriesInCol = 0;

  for (const entry of allLines) {
    const { linePx, lineHeight, topGapPx, textXOffset, bulletLabel, bulletFont, bulletColor, bulletFollowsText, bulletImage, alignment, isLastLine, useResolvedFontMetrics, metricAscent } = entry;
    // Not const: resolved tab widths go on a copy (the laid-out line may be a
    // table's measured layout, tableParagraphLayout, and stays unmodified).
    let line = entry.line;
    // Balanced column advance: when the current column has reached its share
    // of paragraphs, jump to the next one. PowerPoint never breaks a single
    // line across columns and never spills past the last column — anything
    // beyond the last column simply runs past the bbox, matching PPT.
    if (numCol > 1 && colIdx < numCol - 1 && entriesInCol >= linesPerCol) {
      colIdx++;
      entriesInCol = 0;
      cursorY = colTopY;
    }
    cursorY += topGapPx;
    entriesInCol++;
    // The painted line box: in flow, or (mongolianVert) reflected across the
    // inset rectangle, which also reflects the anchored block and keeps the
    // insets where eaVert has them. The axis is the midpoint of the two inset
    // edges as authored, even when insets wider than the box cross.
    const lineTop = linesReflected
      ? (effectiveBy + tPad) + (effectiveBy + effectiveBh - bPad) - cursorY - lineHeight
      : cursorY;
    // §21.1.2.1.1 bodyPr@rtlCol: columns fill right-to-left — mirror the
    // visual column index. LTR bodies (rtlCol false/absent) are unchanged.
    const visCol = body.rtlCol ? numCol - 1 - colIdx : colIdx;
    const xShift = visCol * colWidthShift;
    const textX = entry.textX + xShift;
    const bulletX = entry.bulletX + xShift;
    const textMaxW = entry.textMaxW;

    // Bidi: base direction from a:pPr@rtl (the parser already flips the default
    // alignment l→r for rtl paragraphs). Engage only when the base is RTL or a
    // line carries strong-RTL characters, so LTR slides keep their exact path.
    const baseRtl = entry.para.rtl === true;
    const paraNeedsBidi = baseRtl || segmentsHaveRtl(line.segments);
    const hasTab = line.segments.some((seg) => seg.isTab);

    if (hasTab) {
      // §21.1.2.1.x: resolve every inline tab in the logical READING frame.
      // UAX#9 L2 later mirrors the resulting cells physically for an RTL base.
      const marLPxE = emuToPx(entry.para.marL, scale);
      const marRPxE = emuToPx(entry.para.marR, scale);
      // The reading pen starts at the leading indent PLUS the draw-side
      // first-line indent (textXOffset): a stop is an ABSOLUTE distance from the
      // leading text-inset edge (§21.1.2.1), so the indent moves where content
      // STARTS, not where a stop sits — omitting it would widen every gap by the
      // indent and slide the cells past their stops. textXOffset only shifts the
      // LTR pen (the RTL draw right-anchors and never applies it), so it joins
      // the LTR frame only.
      const leadingIndentPx = baseRtl ? marRPxE : marLPxE + textXOffset;
      const limitPx = textMaxW + marLPxE + marRPxE;
      const tabFontSeg = line.segments.find((seg) => seg.isTab) as LayoutSegment;
      ctx.font = tabFontSeg.font;
      const noStopGap = entry.para.defTabSz === 0 ? 0 : ctx.measureText(FONT_SPACE_SENTINEL).width;
      const items = line.segments.map((seg) => {
        if (seg.isTab) return { isTab: true, width: 0 };
        if (seg.math) return { isTab: false, width: seg.math.width };
        ctx.font = seg.font;
        const ls = seg.letterSpacingPx ?? 0;
        return {
          isTab: false,
          width: seg.text
            ? (seg.leadingLetterSpacingPx ?? 0) + measureTextAdvance(ctx, seg.text, ls)
            : 0,
        };
      });
      const stops = (entry.para.tabStops ?? []).map((stop) => ({
        pos: emuToPx(stop.pos, scale),
        algn: stop.algn,
      }));
      // Match the wrap pass: use the resolved grid or PowerPoint's 1-inch
      // default. An authored zero leaves tabs without a reachable stop in place
      // (PowerPoint PDF controls, #2376).
      const defTabSzPx = emuToPx(entry.para.defTabSz ?? 914400, scale);
      const widths = resolveTabWidths(items, stops, leadingIndentPx, limitPx, noStopGap, defTabSzPx);
      line = {
        ...line,
        segments: line.segments.map((seg, i) => seg.isTab ? { ...seg, tabWidthPx: widths[i] } : seg),
      };
    }

    // Measure line width and the metrics of the fonts Canvas actually resolved.
    // spAutoFit is a live recalculation, so its baseline must use the same
    // resolved metrics as the line-height pass above. Ordinary text retains the
    // established PowerPoint-compatible baseline.
    const hasGradient = line.segments.some(seg => seg.gradientFill);
    let lineWidth = 0;
    let maxAscent = 0;
    let resolvedFontAscent = 0;
    let resolvedFontHeight = 0;
    for (const seg of line.segments) {
      if (seg.isTab) {
        lineWidth += seg.tabWidthPx ?? 0;
        continue;
      }
      if (seg.math) {
        lineWidth += seg.math.width;
        maxAscent = Math.max(maxAscent, segmentInk(seg, null).ascent);
        continue;
      }
      ctx.font = seg.font;
      const m = ctx.measureText(seg.text || FONT_BASELINE_SENTINEL);
      const ls = seg.letterSpacingPx ?? 0;
      lineWidth += seg.leadingLetterSpacingPx ?? 0;
      lineWidth += seg.text ? measureTextAdvance(ctx, seg.text, ls) : 0;
      maxAscent = Math.max(maxAscent, segmentInk(seg, m).ascent);
      if (useResolvedFontMetrics) {
        const fontAscent = m.fontBoundingBoxAscent ?? 0;
        const fontHeight = fontAscent + (m.fontBoundingBoxDescent ?? 0);
        if (fontHeight > resolvedFontHeight) {
          resolvedFontHeight = fontHeight;
          resolvedFontAscent = fontAscent;
        }
      }
    }
    const baselineOffset = useResolvedFontMetrics && resolvedFontHeight > 0
      ? anchor === 't' && maxAscent > 0
        // PowerPoint's spAutoFit recalculation normally seats the visible ink
        // at the top inset. A top-anchored percentage a:lnSpc is the one
        // exception confirmed by the Office boundary matrix: it retains the
        // authored percentage box and centers a taller resolved fallback in
        // that box. Absolute-point spacing and non-top anchors retain the
        // established behavior; applying this correction there moves them
        // away from the PowerPoint output.
        ? entry.para.spaceLine?.type === 'pct'
          ? Math.max(
              maxAscent,
              resolvedFontAscent + (entry.baselineLineHeight - resolvedFontHeight) / 2,
            )
          : maxAscent
        : Math.max(
            maxAscent,
            resolvedFontAscent + Math.max(0, lineHeight - resolvedFontHeight) / 2,
          )
      // A growth-rule table cell seats a line of glyph runs by its line box,
      // as it was sized: glyph ink may cross the row edges (PowerPoint for
      // Mac control6, see the measureOnly return), so tall ink does not push
      // the baseline. control6 covers glyph ink only: a cell holding an
      // equation object is not paintedLineBox and keeps the ordinary
      // placement, which seats the object's box below the line top.
      : paintedLineBox
        ? lineHeight * 0.8
        : ordinaryBaselineOffset(lineHeight, maxAscent);
    // Under pPr@fontAlgn t / ctr / b, metricAscent is the line's alignment
    // reference and each run sits at its own offset from it. A list marker
    // follows the line's first run.
    const referenceY = metricAscent !== undefined
      ? lineTop + metricAscent
      : lineTop + baselineOffset;
    const baseline = referenceY
      + (line.segments.find((seg) => !seg.isTab && !seg.math && !!seg.text)?.fontAlgnOffsetPx ?? 0);

    // Reading-frame marker placement under an RTL base (issue #930, same class as
    // the docx #830 / pptx #913 leading-edge mirroring). PowerPoint seats a list
    // marker's LEADING edge — the RIGHT edge in RTL — at the line's leading
    // (right) edge and lays the text CONTIGUOUSLY to its left, so `text right =
    // leadingEdge − markerAdvance` (verified on the sample PDF: the "1." and "•"
    // markers share one right edge, each text right edge = that edge minus the
    // marker's own width). The prior code mirrored the LTR hanging gutter about
    // the text's right edge — `+ (textX − bulletX)` = `+|indent|` — which pushed
    // the marker |indent| PAST the leading edge into the right margin (the
    // far-frame over-indent this fixes), most visibly for a NARROW bullet whose
    // gap to the text then equalled the whole hanging indent.
    //
    // `leadingEdgeX` is the RTL reading start (= the `algn:'r'` right edge). The
    // marker advance is reserved so the pen below right-aligns the text to
    // `leadingEdgeX − reserve`; 0 for LTR / marker-less lines keeps them
    // byte-identical.
    const leadingEdgeX = textX + textMaxW;
    const bulletBmp = bulletImage && fetchImage
      ? rc.pictureBulletImages?.has(bulletImage.imagePath)
        ? rc.pictureBulletImages.get(bulletImage.imagePath)
        : peekCachedBitmapByPath(bulletImage.imagePath, fetchImage)
      : undefined;
    let rtlMarkerReservePx = 0;
    if (paraNeedsBidi && baseRtl) {
      if (bulletLabel) {
        ctx.font = bulletFont;
        rtlMarkerReservePx = ctx.measureText(bulletLabel).width;
      } else if (bulletImage && bulletBmp) {
        const h = bulletImage.sizePx;
        rtlMarkerReservePx = bulletBmp.height > 0
          ? h * (bulletBmp.width / bulletBmp.height)
          : h;
      }
    }

    const effectiveTextX = textX + textXOffset;
    let penX: number;
    if (hasTab) {
      // Tab stops are absolute from the leading text-inset edge; paragraph
      // alignment must not add a second offset (#913/#916).
      penX = baseRtl
        ? textX + textMaxW - rtlMarkerReservePx - lineWidth
        : effectiveTextX;
    } else {
      if (alignment === 'ctr') {
        penX = drawingMlLineX('ctr', effectiveTextX,
          textMaxW - textXOffset, lineWidth, false, true);
      } else if (alignment === 'r') {
        // Reading-frame (#930): an RTL marker leads at the right edge, so the text
        // right-aligns to `leadingEdge − markerAdvance` (contiguous with the
        // marker). `rtlMarkerReservePx` is 0 for non-list / marker-less lines, so
        // plain RTL paragraphs keep `leadingEdge − lineWidth` (byte-identical).
        penX = drawingMlLineX('r', textX - rtlMarkerReservePx,
          textMaxW, lineWidth, false, true);
      } else {
        penX = effectiveTextX;
      }
    }

    // Justified alignment (ECMA-376 §20.1.10.59 ST_TextAlignType): just/justLow
    // fill the column by widening inter-word + inter-CJK gaps with the
    // paragraph's last line left natural; dist/thaiDist do the same on every
    // line. Segments are merged by style in layout, so justifyLine splits each
    // line inside its text at the gaps and returns draw pieces carrying `jext`
    // (px to advance after each piece). penX already starts at the left edge
    // (the `else` above). Disabled under bidi (visual≠logical order).
    const justifyMode =
      alignment === 'just' || alignment === 'justLow' ? 'just' as const
      : alignment === 'thaiDist' ? 'thaiDist' as const
      : alignment === 'dist' ? 'dist' as const
      : null;
    // Tab-delimited cells keep their natural widths; the inline gaps provide
    // their stop alignment and must not participate in justification.
    // A `just` line ended by a manual <a:br> is left-aligned like the last line
    // (§20.1.10.59 + §21.1.2.2.1); `dist` ignores this and fills every line
    // (justifyLine only suppresses the last line for `just`).
    const endsLogicalLine = isLastLine || (line.endsWithBreak ?? false);
    const drawSegs = justifyMode && !paraNeedsBidi && !hasTab
      && drawingMlLineShouldJustify(alignment, isLastLine, line.endsWithBreak ?? false)
      ? justifyLine(line.segments, textMaxW - textXOffset, lineWidth, justifyMode, endsLogicalLine)
      : null;
    const segs: (LayoutSegment & Partial<Justified>)[] = drawSegs ?? line.segments;

    // Visual draw order: under bidi, reorder segments per UAX#9 (rule L2) and
    // draw each with ctx.direction matching its resolved direction. textAlign
    // is already 'left', so penX stays the segment's left edge.
    const visual: LineVisualOrder | null = paraNeedsBidi
      ? computeLineVisualOrder(line.segments, baseRtl)
      : null;
    const visualBoundarySpacing = (previousLi: number, currentLi: number): number => {
      if (Math.abs(previousLi - currentLi) !== 1) return 0;
      const before = line.segments[Math.min(previousLi, currentLi)];
      const after = line.segments[Math.max(previousLi, currentLi)];
      if (
        before.isTab || before.math || after.isTab || after.math
        || before.sourceRunId == null
        || before.sourceRunId !== after.sourceRunId
      ) return 0;
      // `after` owns the logical boundary metadata. Place that advance between
      // the two segments in VISUAL order, even when bidi reverses them.
      return after.leadingLetterSpacingPx ?? 0;
    };
    let gradientFrame: GlyphGradientFrame | undefined;
    if (hasGradient) {
      // PowerPoint control export: all fills share the aligned line extent,
      // including solid runs and the marker, with trailing whitespace removed.
      // Seat the natural 100% box at the painted baseline even when lnSpc
      // changes the pitch. Vertical bodies already use their rotated line axes.
      const h = entry.naturalLineHeight;
      const naturalOffset = entry.metricNaturalAscent ?? (
        useResolvedFontMetrics && resolvedFontHeight > 0
          ? anchor === 't' && maxAscent > 0
            ? entry.para.spaceLine?.type === 'pct'
              ? Math.max(maxAscent, resolvedFontAscent + (h / 1.2 - resolvedFontHeight) / 2)
              : maxAscent
            : Math.max(maxAscent, resolvedFontAscent + Math.max(0, h - resolvedFontHeight) / 2)
          : paintedLineBox ? h * 0.8 : ordinaryBaselineOffset(h, maxAscent)
      );
      let advance = 0;
      let left = Infinity;
      let right = -Infinity;
      for (let vi = 0; vi < segs.length; vi++) {
        const li = visual ? visual.order[vi] : vi;
        const seg = segs[li];
        if (vi > 0) advance += visualBoundarySpacing(visual ? visual.order[vi - 1] : vi - 1, li);
        if (seg.isTab) {
          advance += seg.tabWidthPx ?? 0;
          continue;
        }
        ctx.font = seg.font;
        const ls = seg.letterSpacingPx ?? 0;
        const width = seg.math?.width ?? measureTextAdvance(ctx, seg.text, ls);
        const trimmed = seg.text.trimEnd();
        const stretch = (seg.splitBefore?.length ?? 0) * (seg.perGap ?? 0);
        if (seg.math || trimmed) {
          const contentWidth = trimmed === seg.text || seg.math
            ? width : measureTextAdvance(ctx, trimmed, ls);
          const trailing = width - contentWidth;
          const start = penX + advance + (visual?.rtl[li] ? trailing : 0);
          left = Math.min(left, start);
          right = Math.max(right, start + contentWidth + stretch);
        }
        advance += width + stretch + (seg.jext ?? 0);
      }
      if (Number.isFinite(left)) {
        // Preserve the aligned pen and any leading whitespace.
        if (!baseRtl) left = Math.min(left, penX);
        if (bulletLabel || bulletBmp) {
          if (baseRtl) right = Math.max(right, leadingEdgeX);
          else {
            left = Math.min(left, bulletX);
            if (bulletLabel) ctx.font = bulletFont;
            const markerWidth = bulletLabel ? ctx.measureText(bulletLabel).width
              : bulletImage!.sizePx * (bulletBmp!.height > 0 ? bulletBmp!.width / bulletBmp!.height : 1);
            right = Math.max(right, bulletX + markerWidth);
          }
        }
        gradientFrame = { x: left, y: referenceY - naturalOffset, w: right - left, h };
      }
    }

    // Draw bullet.
    if (bulletLabel) {
      ctx.font = bulletFont;
      // §21.1.2.4.5 buClrTx and the default follow the first run's pattern
      // or gradient in the PowerPoint controls. A solid marker colour can
      // come from buClr or a level style.
      const firstTextSegment = line.segments.find(seg => !seg.isTab && !seg.math && !!seg.text);
      ctx.fillStyle = bulletFollowsText && (firstTextSegment?.patternFill || firstTextSegment?.gradientFill)
        ? resolveSegmentTextPaint(ctx, firstTextSegment, bulletX, baseline, scale, gradientFrame)
        : bulletColor;
      if (paraNeedsBidi && baseRtl) {
        const prevDir = ctx.direction;
        ctx.direction = 'rtl';
        // Marker RIGHT edge at the leading edge; its left edge tucks the text
        // that the pen shifts left by `rtlMarkerReservePx` (= this width).
        ctx.fillText(bulletLabel, leadingEdgeX - rtlMarkerReservePx, baseline);
        ctx.direction = prevDir;
      } else {
        ctx.fillText(bulletLabel, bulletX, baseline);
      }
    }

    // Picture bullet (`<a:buBlip>`, ECMA-376 §21.1.2.4.2). The bitmap sits on
    // the text baseline at the same gutter x a char bullet uses. The image was
    // warmed by renderSlide's prefetch pass; if its decode hasn't resolved yet
    // (or fetchImage is absent), draw nothing — the marker simply appears once
    // the image source is ready, never blocking the frame.
    if (bulletImage && fetchImage) {
      if (bulletBmp) {
        // The bullet HEIGHT is the text-derived size (× buSzPct); the WIDTH is
        // derived from the decoded bitmap's intrinsic aspect ratio so a
        // non-square marker isn't squished. §21.1.2.4.2 is silent on the exact
        // dimensions; this mirrors the PowerPoint runtime, which scales the
        // picture to the line text height while preserving its aspect ratio.
        const h = bulletImage.sizePx;
        const w = bulletBmp.height > 0 ? h * (bulletBmp.width / bulletBmp.height) : h;
        const imgY = baseline - h; // bottom-aligned to the baseline
        if (paraNeedsBidi && baseRtl) {
          // Marker RIGHT edge at the leading edge (matching the char-bullet
          // reading-frame placement above); the text pen reserves this width.
          ctx.drawImage(bulletBmp, leadingEdgeX - w, imgY, w, h);
        } else {
          ctx.drawImage(bulletBmp, bulletX, imgY, w, h);
        }
      }
    }

    const segCount = segs.length;
    for (let vi = 0; vi < segCount; vi++) {
      const li = visual ? visual.order[vi] : vi;
      const seg = segs[li];
      const segRtl = visual ? visual.rtl[li] : false;
      if (paraNeedsBidi) ctx.direction = segRtl ? 'rtl' : 'ltr';
      if (vi > 0) {
        const previousLi = visual ? visual.order[vi - 1] : vi - 1;
        penX += visualBoundarySpacing(previousLi, li);
      }
      if (seg.isTab) {
        penX += seg.tabWidthPx ?? 0;
        continue;
      }
      // Justification advance after this piece (0 when not justifying). Added to
      // the pen, and folded into the trailing edge of underline / strikethrough
      // and the reported onTextRun width, so decorations and the text layer span
      // the widened gap instead of leaving a hole. The last content piece always
      // has jext 0 (justifyLine never stretches after the final glyph).
      const jext = seg.jext ?? 0;
      const splitBefore = seg.splitBefore;
      const segPerGap = seg.perGap ?? 0;
      const internalStretch =
        splitBefore && splitBefore.length > 0 ? splitBefore.length * segPerGap : 0;

      // ── Equation segment: draw the cached image instead of text ──────────
      if (seg.math) {
        const w = seg.math.width;
        paintEquation(ctx, seg, penX, baseline - seg.math.ascent);
        penX += w;
        penX += jext;
        continue;
      }
      ctx.font = seg.font;
      const drawSizePx = seg.drawSizePx ?? seg.sizePx;
      // baseline shift: OOXML baseline in thousandths of a point; positive = superscript (up)
      const baselineShift = segmentBaselineShift(seg);
      const segBaseline = referenceY + (seg.fontAlgnOffsetPx ?? 0) + baselineShift;
      const ls = seg.letterSpacingPx ?? 0;

      const segShadow = seg.shadow;

      // Draw `text` at `atX` honouring this segment's letter-spacing / RTL
      // semantics. Lifted into a closure so the fill and stroke (outline) paths
      // share it, and so the split-CJK branch below can call it per piece.
      const drawWithFont = (
        target: CanvasRenderingContext2D,
        text: string,
        atX: number,
        op: 'fill' | 'stroke',
      ): void => {
        const paint = op === 'fill' ? target.fillText.bind(target) : target.strokeText.bind(target);
        if (ls !== 0 && codePointCount(text) > 1) {
          // rPr @spc (§21.1.2.3.9; ST_TextPoint §20.1.10.74): apply the
          // normalized spacing via Canvas letterSpacing and draw the whole
          // CONTEXTUALLY-shaped string in ONE paint. The layout measures this
          // same state via measureTextAdvance, so contextual CJK packing and
          // multi-code-point shaping clusters use the browser's exact advance.
          // This keeps 約物半角 contextual half-width collapse honoured, so a
          // piece's glyphs stay aligned with its contextual `dx` origin and the
          // next piece/run never overlaps — the pptx analog of docx PR #626), AND
          // preserves Arabic cursive joining for RTL. (The old LTR branch summed
          // ISOLATED measure(ch)+ls, which overran the contextual box at 約物
          // punctuation.)
          const lctx = target as CanvasRenderingContext2D & { letterSpacing?: string };
          const prev = lctx.letterSpacing;
          if (hasNativeLetterSpacing(target)) {
            lctx.letterSpacing = `${ls}px`;
            paint(text, atX, segBaseline);
            try { lctx.letterSpacing = prev; } catch { /* inert implementation */ }
          } else {
            // Pre-letterSpacing Canvas fallback. It cannot preserve contextual
            // shaping across the split, but its manual advance matches the
            // code-point approximation in measureTextAdvance.
            let x = atX;
            const cps = [...text];
            for (let index = 0; index < cps.length; index++) {
              const ch = cps[index];
              paint(ch, x, segBaseline);
              if (index < cps.length - 1) x += target.measureText(ch).width + ls;
            }
          }
        } else {
          paint(text, atX, segBaseline);
        }
      };

      // `splitBefore` is set when justifyLine annotated this segment with
      // internal CJK gaps. Anchor each piece to the whole-string prefix advance
      // (via core's `justifiedPiecePositions`) to absorb 約物半角 drift — see
      // packages/core/src/text/justify-positions.ts for the invariant proof.
      const measureCb = (s: string): number => measureTextAdvance(ctx, s, ls);
      const pieces =
        splitBefore && splitBefore.length > 0
          ? justifiedPiecePositions([...seg.text], splitBefore, segPerGap, measureCb)
          : null;

      // A run is FULLY distributed when justifyLine opened a gap at EVERY internal
      // inter-glyph boundary (splitBefore.length === cps.length - 1) — e.g. a
      // pure-CJK `algn="just"/"dist"` line. Drawing one single-glyph piece per code
      // point (the `pieces` loop) routes through drawWithFont's `else → paint(ch)`:
      // each piece has one code point, so the `ls !== 0 && codePointCount(text) > 1`
      // letterSpacing branch never fires, and every glyph is painted ISOLATED even
      // when ls is non-zero. That loses the browser's JIS X 4051 約物連続 packing — a
      // closing-class punct immediately followed by an opening bracket ("：［",
      // "、［", "）（") packs ~half-em in measureText (a bracket next to a plain
      // kanji/kana does NOT pack). The isolated full-width bracket then overruns its
      // successor (the justify analog of docx PR #630). The fix: a gap at EVERY
      // boundary ⇒ uniform per-glyph pitch (ls + segPerGap), so draw the whole
      // CONTEXTUALLY-shaped run in ONE paint with ctx.letterSpacing = ls+segPerGap:
      // glyph i lands at measure(prefix_i)+i·(ls+segPerGap) — the exact justified
      // position — so the packing is honoured and nothing overlaps; the final glyph
      // reaches the segment box edge (segW). measureCb already ran (pieces built
      // above) at the natural advance, so no measureText sees this letterSpacing.
      const cps = [...seg.text];
      const fullyDistributed =
        !!splitBefore && splitBefore.length === cps.length - 1 && cps.length > 1;
      const drawRun = (target: CanvasRenderingContext2D, op: 'fill' | 'stroke', paint?: TextPaint): void => {
        if (eaVertUpright) {
          // ECMA-376 §20.1.10.83 eaVert: paint each glyph with its UAX#50 vertical
          // orientation (CJK/kana upright, Latin sideways, brackets/comma
          // substituted, ー rotated). The segment's cell positions are already set
          // by the horizontal layout (penX / segW), so only the glyph orientation
          // changes. A FULLY-DISTRIBUTED line (algn just/dist opening a gap at every
          // inter-glyph boundary — e.g. 均等割り付け of a pure-CJK column) carries its
          // uniform justification pitch in `segPerGap`; fold it into the per-glyph
          // advance so the column SPREADS to fill the length instead of bunching at
          // the top (mirrors the horizontal fully-distributed fast-path below).
          // Partial `just` distribution (mixed Latin/CJK pieces) is a rare eaVert
          // edge and is not redistributed here.
          const eaPitch = fullyDistributed ? ls + segPerGap : ls;
          const drawVertical = (destination: CanvasRenderingContext2D) =>
            drawEaVertRun(destination, seg.text, penX, segBaseline, drawSizePx, eaPitch, op);
          if (paint !== undefined && seg.gradientFill
            && (op === 'fill' || (!seg.outline?.color && !seg.outline?.fill))) {
            paintTransformedGradientText(target, drawVertical, paint);
          } else drawVertical(target);
          return;
        }
        if (fullyDistributed) {
          const paint = op === 'fill'
            ? target.fillText.bind(target)
            : target.strokeText.bind(target);
          const pitch = ls + segPerGap;
          if (hasNativeLetterSpacing(target)) {
            const lctx = target as CanvasRenderingContext2D & { letterSpacing: string };
            const prev = lctx.letterSpacing;
            lctx.letterSpacing = `${pitch}px`;
            paint(seg.text, penX, segBaseline);
            try { lctx.letterSpacing = prev; } catch { /* inert implementation */ }
          } else {
            // Old/inert Canvas: use the same code-point pitch approximation as
            // measureTextAdvance so distributed layout and paint stay aligned.
            let x = penX;
            for (let index = 0; index < cps.length; index++) {
              const ch = cps[index];
              paint(ch, x, segBaseline);
              if (index < cps.length - 1) x += target.measureText(ch).width + pitch;
            }
          }
        } else if (pieces) {
          for (const { text: pieceText, dx } of pieces) {
            drawWithFont(target, pieceText, penX + dx, op);
          }
        } else {
          drawWithFont(target, seg.text, penX, op);
        }
      };

      const setRunTextState = (target: CanvasRenderingContext2D) => {
        target.font = seg.font;
        target.textAlign = ctx.textAlign;
        target.textBaseline = ctx.textBaseline;
        target.direction = ctx.direction;
      };
      const measureGlyphInk = (target: CanvasRenderingContext2D) => measurePaintBounds(target, scratch => {
        scratch.setTransform(target.getTransform());
        setRunTextState(scratch);
        drawRun(scratch, 'fill');
      });
      const shadeGlyph = usesPathShade(seg.gradientFill);
      const pathBounds = shadeGlyph ? measureGlyphInk(ctx) : undefined;
      const glyphPaint = resolveSegmentTextPaint(ctx, seg, penX, segBaseline, scale, gradientFrame, pathBounds);
      ctx.fillStyle = glyphPaint;

      // Run-level text highlight (rPr > a:highlight, ECMA-376 §21.1.2.3.4).
      // Box advance = glyph measure + letter spacing + justification stretch
      // (internal CJK pitch + trailing `jext`).
      if (seg.highlight && seg.text) {
        const hlW = measureTextAdvance(ctx, seg.text, ls)
          + internalStretch
          + jext;
        paintHighlight(ctx, penX, segBaseline, hlW, drawSizePx, seg.highlight, glyphPaint, seg.lineMetric);
      }

      // noFill is the GLYPH fill choice (§21.1.2.3.9).  It does not erase an
      // independently authored a:ln outline, uFill underline, highlight, or
      // the text-selection geometry.  Keep those consumers in the common path.

      // A run-level reflection is painted before the glyphs themselves, using
      // the same device-space effect pipeline as shape reflections. Keeping the
      // draw closure target-agnostic preserves letter spacing, justification,
      // vertical glyph orientation, and outlines without rasterizing the whole
      // text body as one effect image.
      const segReflection = seg.reflection;
      if (segReflection && seg.text && !seg.noFill) {
        const deviceW = (ctx.canvas as { width: number }).width || 0;
        const deviceH = (ctx.canvas as { height: number }).height || 0;
        if (deviceW > 0 && deviceH > 0) {
          ctx.font = seg.font;
          const metrics = ctx.measureText(seg.text);
          const ascent = Number.isFinite(metrics.actualBoundingBoxAscent)
            ? metrics.actualBoundingBoxAscent
            : drawSizePx * 0.8;
          // Zero is a valid descent for all-uppercase runs. Treating it as
          // "missing" inserts a synthetic 0.2em blank band below the glyph;
          // the reflection's strongest stA region then lands on transparency
          // and the visible strokes are almost fully faded.
          const descent = Number.isFinite(metrics.actualBoundingBoxDescent)
            ? metrics.actualBoundingBoxDescent
            : drawSizePx * 0.2;
          const left = Number.isFinite(metrics.actualBoundingBoxLeft)
            ? metrics.actualBoundingBoxLeft
            : 0;
          const right = Number.isFinite(metrics.actualBoundingBoxRight)
            ? metrics.actualBoundingBoxRight
            : metrics.width;
          const liveTransform = ctx.getTransform();
          const det = Math.abs(
            liveTransform.a * liveTransform.d - liveTransform.b * liveTransform.c,
          );
          const devScale = det > 0 ? Math.sqrt(det) : 1;
          const bbox = seg.gradientFill
            ? pathBounds ?? (shadeGlyph ? undefined : measureGlyphInk(ctx)) ?? transformedEffectBounds(liveTransform, penX - left, segBaseline - ascent,
              Math.max(1, left + right), Math.max(1, ascent + descent))
            : {
              x: (penX - left) * devScale,
              y: (segBaseline - ascent) * devScale,
              w: Math.max(1, left + right) * devScale,
              h: Math.max(1, ascent + descent) * devScale,
            };
          applyTextRunReflection(
            ctx,
            (target) => {
              if (seg.gradientFill) setRunTextState(target);
              else target.font = seg.font;
              const reflectionPaint = resolveSegmentTextPaint(target, seg, penX, segBaseline, scale,
                gradientFrame, shadeGlyph ? measureGlyphInk(target) : undefined);
              target.fillStyle = reflectionPaint;
              drawRun(target, 'fill', reflectionPaint);
            },
            bbox,
            segReflection,
            scale * devScale,
            liveTransform,
            deviceW,
            deviceH,
          );
          ctx.font = seg.font;
          ctx.fillStyle = glyphPaint;
        }
      }

      // Run-level text shadow (rPr > effectLst > outerShdw). Apply it only to
      // the primary glyph paint; the reflection above must not cast a second
      // shadow of its already-mirrored pixels.
      if (segShadow && !seg.noFill) {
        const dirRad = (segShadow.dir * Math.PI) / 180;
        const dist = emuToPx(segShadow.dist, scale);
        ctx.save();
        ctx.shadowColor = hexToRgba(segShadow.color, segShadow.alpha);
        ctx.shadowBlur = emuToPx(segShadow.blur, scale);
        ctx.shadowOffsetX = Math.cos(dirRad) * dist;
        ctx.shadowOffsetY = Math.sin(dirRad) * dist;
      }

      if (!seg.noFill) drawRun(ctx, 'fill', glyphPaint);

      if (segShadow && !seg.noFill) ctx.restore();

      ctx.font = seg.font;
      const segW = measureTextAdvance(ctx, seg.text, ls) + internalStretch;

      // Run-level text outline (rPr > a:ln). Strokes each glyph in addition
      // to the fill so the text reads as a thin lined character. ECMA-376
      // §20.1.2.2.24: `w` is EMU; convert to px via the same scale used for
      // fonts. Min 0.5 px so a 1-pt outline at small zoom levels stays
      // visible. Skip when width <= 0 (parser may emit width=0 for
      // explicitly empty <a:ln/>).
      const segOutline = seg.outline;
      if (segOutline && segOutline.width > 0) {
        ctx.save();
        ctx.lineWidth = Math.max(0.5, emuToPx(segOutline.width, scale));
        ctx.strokeStyle = segOutline.fill
          ? resolveFillCore(
              segOutline.fill, ctx, penX, segBaseline - drawSizePx,
              Math.max(1, segW), drawSizePx, 0, scale * PT_TO_EMU,
            ) ?? 'rgba(0,0,0,0)'
          : segOutline.color ? `#${segOutline.color}` : seg.noFill ? 'rgba(0,0,0,0)' : glyphPaint;
        if (!seg.noFill || segOutline.fill || segOutline.color) {
          ctx.lineJoin = 'round';
          drawRun(ctx, 'stroke', glyphPaint);
        }
        ctx.restore();
      }

      if (onTextRun && seg.text) {
        onTextRun({
          text: seg.text,
          inShapeX: penX - bx,
          inShapeY: lineTop - by,
          w: segW + jext,
          h: lineHeight,
          fontSize: drawSizePx,
          font: seg.font,
          shapeX: bx,
          shapeY: by,
          shapeW: bw,
          shapeH: bh,
          rotation: shapeRotation,
          hyperlink: seg.hyperlink,
        });
      }

      paintRunDecorations(ctx, seg, penX, segBaseline, segW + jext, glyphPaint, scale, rc.dpr);
      penX += segW;
      penX += jext;
    }
    if (paraNeedsBidi) ctx.direction = 'ltr';

    cursorY += linePx;
  }

  ctx.restore();
}

// The lazy image-byte source closure (one stable identity per Presentation, so
// it namespaces the shared decoded-bitmap cache per deck).
type FetchImage = (path: string, mime: string) => Promise<Blob>;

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


/** Local view of the parsed `<a:sp3d>` (1:1 with the Sp3d TS type). */
interface Sp3dLike {
  extrusionH?: number;
  extrusionClr?: string;
  bevelT?: { w: number; h: number; prst: string };
  bevelB?: { w: number; h: number; prst: string };
}
/** Local view of `<a:lightRig>` (1:1 with the LightRig TS type). */
interface LightRigLike {
  rig: string;
  dir: string;
  /** Optional `<a:rot lat lon rev>` (§20.1.5.11) — rev rotates the key azimuth. */
  rot?: { lat: number; lon: number; rev: number };
}

/**
 * Build the bevel-shading inputs for an sp3d, in DEVICE px. ECMA-376 §20.1.5.12
 * `bevelT`/`bevelB`. Returns an empty list when there is no bevel to shade.
 *
 * The bevel band/height are EMU (§20.1.5.3); convert to device px via the EMU→
 * CSS-px `scale` and the canvas `devScale`, because the shading reads/writes the
 * device-resolution offscreen. The light vector comes from the scene's lightRig
 * (§20.1.5.9); when absent we default to the OOXML default rig "threePt"/"t"
 * (PowerPoint's default 3-D scene light) so a bevel with no explicit rig still
 * picks up a top key light rather than rendering flat.
 */
export function buildBevelInputs(
  sp3d: Sp3dLike | undefined,
  lightRig: LightRigLike | undefined,
  prstMaterial: string | undefined,
  scale: number,
  devScale: number,
  camera?: CameraInput,
): BevelInput[] {
  if (!sp3d) return [];
  const rig = lightRig?.rig ?? 'threePt';
  const dir = lightRig?.dir ?? 't';
  // ECMA §§20.1.5.9/.11 and MS-OI29500 §2.1.1274(b): preserve explicit
  // zero rot as an override of dir. Core rotates the entire rig (including
  // flat-face illumination), with revolution about the tilted rig axis.
  const light = lightDirFromRig(rig, dir, lightRig?.rot);
  const material = materialClass(prstMaterial);
  const emuToDev = scale * devScale;
  const out: BevelInput[] = [];
  if (sp3d.bevelT && sp3d.bevelT.w > 0 && sp3d.bevelT.h > 0) {
    out.push({
      widthPx: sp3d.bevelT.w * emuToDev,
      heightPx: sp3d.bevelT.h * emuToDev,
      prst: sp3d.bevelT.prst || 'circle',
      material,
      light,
      camera,
      wireframeLinePx: devScale,
    });
  }
  if (sp3d.bevelB && sp3d.bevelB.w > 0 && sp3d.bevelB.h > 0) {
    out.push({
      widthPx: sp3d.bevelB.w * emuToDev,
      heightPx: sp3d.bevelB.h * emuToDev,
      prst: sp3d.bevelB.prst || 'circle',
      material,
      light,
      bottom: true,
      camera,
      depthPx: (sp3d.extrusionH ?? 0) * emuToDev,
      wireframeLinePx: devScale,
    });
  }
  // Wireframe has geometry even without a bevel; it must not retain a solid
  // face just because there is no bevel band to send to the compositor.
  if (material === 'legacyWireframe') {
    for (const bottom of [false, true]) {
      if (!out.some(bevel => Boolean(bevel.bottom) === bottom))
        out.push({ widthPx: 0, heightPx: 0, prst: 'circle', material, light, camera,
          bottom, depthPx: bottom ? (sp3d.extrusionH ?? 0) * emuToDev : 0,
          wireframeLinePx: devScale });
    }
  }
  return out;
}

/**
 * Build the extrusion side-wall input (device px) for an sp3d, or null when
 * there is no extrusion or the camera is face-on (the wall would be invisible).
 * ECMA-376 §20.1.5.12 `extrusionH` / `extrusionClr`. The side-wall colour is the
 * explicit `extrusionClr` when present, else a darkened mid-grey stand-in (the
 * spec leaves the default to the renderer; PowerPoint uses a shaded copy of the
 * face — a neutral dark wall is the conservative Phase B choice).
 */
function buildExtrusion(
  sp3d: Sp3dLike | undefined,
  camera: CameraInput,
  w: number,
  h: number,
  scale: number,
  devScale: number,
): ExtrusionInput | null {
  if (!sp3d || !sp3d.extrusionH || sp3d.extrusionH <= 0) return null;
  const depthDev = sp3d.extrusionH * scale * devScale;
  // Depth offset is computed in the device-px box (w·devScale × h·devScale) so
  // it matches the device-resolution offscreen the side wall is baked into.
  const off = computeDepthOffset(
    { ...camera, unitsPerInch: (camera.unitsPerInch ?? 96) * devScale,
      sceneDepth: (camera.sceneDepth ?? 0) * devScale },
    w * devScale, h * devScale, depthDev,
  );
  if (Math.hypot(off.x, off.y) < 0.75) return null;
  let rgb: [number, number, number] = [64, 64, 64];
  if (sp3d.extrusionClr) {
    const hex = sp3d.extrusionClr.replace('#', '');
    if (hex.length >= 6) {
      rgb = [
        parseInt(hex.slice(0, 2), 16),
        parseInt(hex.slice(2, 4), 16),
        parseInt(hex.slice(4, 6), 16),
      ];
    }
  }
  return { offsetX: off.x, offsetY: off.y, rgb };
}

/**
 * Project a shape/picture body through a DrawingML 3D camera (scene3d, Phase A),
 * with optional sp3d bevel shading baked in BEFORE the projection (Phase B).
 *
 * ECMA-376 §20.1.5.5: the camera acts in the shape's *local* space, ahead of
 * the shape's 2D placement. We therefore render the body — normally drawn at
 * (x,y,w,h) in `target`'s coordinate space — into a separate device-resolution
 * offscreen canvas sized to the w×h box, then warp that bitmap onto `target`
 * with `drawProjected` (a piecewise-affine homography). Because `target` already
 * carries the element's 2D rotation/flip transform when this runs, the
 * projection composes *inside* that transform, exactly matching "scene3d first,
 * then the 2D xfrm" ordering.
 *
 * Phase B: when `bevels` is non-empty, the bevel lip shading is baked into the
 * offscreen bitmap (`applyBevelShading`) right after `paintBody` and before the
 * warp, so the lit/shadowed rim rides the same camera homography as the body
 * (matching PowerPoint, which shades the 3-D solid then projects it).
 *
 * `paintBody(octx, ox, oy, ow, oh)` paints the body (clip + fill/stroke/image)
 * into the offscreen context at the given local rect. Returns true if it
 * projected, false when no offscreen canvas is available (headless) — callers
 * then fall back to painting directly.
 */
interface Project3dOpts {
  /** Preserve overflow of the separate, unshaded text pass. Body material
   * and effect rasters keep their established domains. */
  measureOverflow?: boolean;
  /** Extrusion-base depth of the prepared bottom surface, in CSS px. */
  backDepthCss?: number;
  /** Text front faces retain the slide pattern frame before camera projection. */
  preservePatternFrame?: boolean;
  /** Bevel lips to bake into the body before the warp (§20.1.5.12 bevelT/B). */
  bevels?: BevelInput[];
  /** Extrusion side-wall to bake in before the bevel (§20.1.5.12 extrusionH). */
  extrusion?: ExtrusionInput;
  /**
   * Paint edges that sit OUTSIDE the beveled front face (the sp3d contour, an
   * outside-aligned rim of the extruded side edge) into the offscreen AFTER the
   * bevel shading, in the same local rect. The a:ln border belongs to the front
   * face itself — PowerPoint's bevel lights the framed picture as one surface —
   * so the border is painted inside `paintBody`, BEFORE the bevel, and only the
   * contour goes here (it must not contaminate the lip's distance transform).
   */
  paintEdges?: (octx: CanvasRenderingContext2D, ox: number, oy: number, ow: number, oh: number) => void;
  /**
   * Margin (CSS px) added on every side of the offscreen around the shape's
   * w×h box. The box alone CLIPS everything a shape legitimately paints past
   * it: the outer half of the centre-aligned a:ln border, the outside-aligned
   * contour, and the extrusion sweep. For a silhouette that touches its box
   * (an inscribed ellipse touches it at all four apices) that clip cuts the
   * rim along the straight box edge — the "sliced ellipse" slide-6 bug. The
   * margin also keeps the silhouette away from the offscreen border so the
   * bevel's distance transform (which treats out-of-bounds as background)
   * measures the true silhouette distance instead of the canvas edge.
   */
  edgePadCss?: number;
}

/** Map the source slide/device frame into a padded, shape-local effect raster.
 * Bevels blit that raster; scene3d warps it through the camera after painting. */
function patternFrameToLocalRaster(
  tf: DOMMatrix,
  devScale: number,
  padDev: number,
  x: number,
  y: number,
  padYDev = padDev,
) {
  const det = tf.a * tf.d - tf.b * tf.c;
  if (Math.abs(det) <= 1e-12) return undefined;
  const ia = tf.d / det;
  const ib = -tf.b / det;
  const ic = -tf.c / det;
  const id = tf.a / det;
  const ie = -(ia * tf.e + ic * tf.f);
  const iff = -(ib * tf.e + id * tf.f);
  return {
    a: devScale * ia, b: devScale * ib,
    c: devScale * ic, d: devScale * id,
    e: padDev + devScale * (ie - x),
    f: padYDev + devScale * (iff - y),
  };
}

function projectScene3dPaint(
  target: CanvasRenderingContext2D,
  camera: CameraInput,
  x: number,
  y: number,
  w: number,
  h: number,
  paintBody: (octx: CanvasRenderingContext2D, ox: number, oy: number, ow: number, oh: number) => void,
  opts: Project3dOpts = {},
): boolean {
  if (w <= 0 || h <= 0) return false;
  // Device scale folded into target's current transform, so the offscreen is
  // rasterised at the same pixel density as the live canvas (no blur on HiDPI).
  const tf = target.getTransform();
  const det = Math.abs(tf.a * tf.d - tf.b * tf.c);
  const devScale = det > 0 ? Math.sqrt(det) : 1;

  // Edge margin (see Project3dOpts.edgePadCss). Quantised to whole device px so
  // the body lands on the same pixel grid as the unpadded layout, then mapped
  // onto the destination by extrapolating the camera quad through its own
  // homography. The camera is defined for the authored w×h face, so it must not
  // be recomputed from the padded raster size. Degenerate extrapolation → pad 0.
  const backDepth = opts.backDepthCss ?? 0;
  const { face, corners: paddedCorners, backFacing, padDev } =
    projectedSurface(camera, w, h, backDepth, opts.edgePadCss, devScale);
  let quadCorners = paddedCorners;
  let originX = padDev, originY = padDev;
  let ow = Math.max(1, Math.ceil(w * devScale) + 2 * padDev);
  let oh = Math.max(1, Math.ceil(h * devScale) + 2 * padDev);
  if (opts.measureOverflow) {
    // ECMA-376 §21.1.2.1.1 bodyPr defaults horzOverflow/vertOverflow to
    // overflow; §21.1.2.1.2 noAutofit does not scale text into its box.
    // Measure actual paint in the local authored frame, including insets,
    // vertical/stacked text and glyph overhangs. The camera still belongs to
    // w×h: growing that face would change its centre, lens and text placement.
    const ink = measurePaintBounds(target, octx => paintBody(octx, 0, 0, w, h));
    if (ink) {
      // Independent axis bounds keep a long, thin text run O(ink area), rather
      // than allocating a square with its longest overflow as four-side padding.
      // One device pixel encloses raster AA; integer origins preserve the grid.
      const x0 = Math.min(-padDev, Math.floor(ink.x * devScale) - 1);
      const y0 = Math.min(-padDev, Math.floor(ink.y * devScale) - 1);
      const x1 = Math.max(ow - padDev, Math.ceil((ink.x + ink.w) * devScale) + 1);
      const y1 = Math.max(oh - padDev, Math.ceil((ink.y + ink.h) * devScale) + 1);
      const expanded = [[x0, y0], [x1, y0], [x1, y1], [x0, y1]]
        .map(([px, py]) => projectQuadPoint(face, px / devScale / w, py / devScale / h));
      // An authored degenerate face has no drawable homography, as in
      // drawProjected itself. Otherwise a null extrapolation crosses the
      // projection horizon: retain the flat fallback, not an unbounded warp.
      if (expanded.some(point => !point)) return projectQuadPoint(face, .5, .5) === null;
      quadCorners = expanded as [Vec2, Vec2, Vec2, Vec2];
      originX = -x0; originY = -y0;
      ow = x1 - x0; oh = y1 - y0;
    }
  }
  if (opts.measureOverflow && (!Number.isFinite(ow * oh)
    || ow > MAX_CANVAS_DIMENSION || oh > MAX_CANVAS_DIMENSION
    || ow * oh > MAX_CANVAS_AREA)) return false;
  const aux = createAuxCanvas(ow, oh);
  if (!aux) return false;
  const octx = aux.getContext('2d') as CanvasRenderingContext2D | null;
  if (!octx) return false;

  // Paint in authored local coordinates; only the raster origin is displaced.
  octx.save();
  octx.scale(devScale, devScale);
  octx.translate(originX / devScale, originY / devScale);
  // PowerPoint PDF rasterises projected pattern text as a front-face image
  // before the camera warp. Its 8 pt tile stays in the slide frame: moving an
  // otherwise identical dnDiag text shape by 4 pt changes the embedded image's
  // colour phase, while camera rotation and extrusion retain that phase. Map
  // the live slide root into this padded local raster before painting.
  if (opts.preservePatternFrame) {
    const sourceToAux = patternFrameToLocalRaster(tf, devScale, originX, x, y, originY);
    withInheritedPatternScope(target, octx, () => paintBody(octx, 0, 0, w, h), undefined, sourceToAux);
  } else {
    paintBody(octx, 0, 0, w, h);
  }
  octx.restore();

  // The body silhouette occupies the offscreen's inner box (device px):
  // originX/Y + [0, w/h·devScale] (the a:ln border, painted inside
  // paintBody, extends ±half-line-width past it; the pad reserves that room).
  // Restricting the bevel/extrusion distance-transform + sweep to this box grown
  // by the effect's reach (perf: A3) skips the transparent pad border. Equivalent
  // to the whole offscreen because a band pixel is within `bandPx` of the
  // silhouette (lip inside it) and a wall pixel within `|offset|` of it. When the
  // offscreen is already shape-tight (the usual case) the region ≈ the whole
  // canvas and this is a harmless no-op. See BevelRegion.
  const bodyDevW = Math.ceil(w * devScale);
  const bodyDevH = Math.ceil(h * devScale);
  const regionFor = (reachPx: number): BevelRegion => ({
    x: originX - reachPx,
    y: originY - reachPx,
    w: bodyDevW + 2 * reachPx,
    h: bodyDevH + 2 * reachPx,
  });

  // Extrusion side wall first (it sits behind/around the front face), then the
  // bevel lip on the front-face silhouette (§20.1.5.12). Both are baked into the
  // offscreen so they ride the camera warp.
  const extrusion = opts.extrusion && backFacing && backDepth > 0
    ? { ...opts.extrusion, offsetX: -opts.extrusion.offsetX, offsetY: -opts.extrusion.offsetY }
    : opts.extrusion;
  const wireframe = opts.bevels?.some(bevel => bevel.material === 'legacyWireframe');
  const shadeBackBeforeWall = backFacing && opts.bevels?.some(bevel => bevel.bottom);
  const paintWall = () => {
    if (!extrusion || wireframe) return;
    const reach = Math.ceil(Math.hypot(extrusion.offsetX, extrusion.offsetY)) + 2;
    applyExtrusion(octx, extrusion, regionFor(reach));
  };
  if (!shadeBackBeforeWall) paintWall();
  // Bake bevel lip shading into the body bitmap (device-px band) before the
  // warp so the lit/shadowed rim rides the camera homography (§20.1.5.12).
  if (opts.bevels && opts.bevels.length > 0) {
    for (const bevel of opts.bevels) {
      const wireframeDepth = wireframe && extrusion
        ? { x: extrusion.offsetX, y: extrusion.offsetY } : undefined;
      const reach = bevel.widthPx + (wireframeDepth ? Math.hypot(wireframeDepth.x, wireframeDepth.y) : 0);
      applyBevelShading(octx, wireframeDepth ? { ...bevel, wireframeDepth } : bevel,
        regionFor(Math.ceil(reach) + 2));
    }
  }

  // The exposed back lip is measured from the back-face silhouette, not from
  // the outside of a wall swept toward the front. Shade it before that sweep;
  // keep the established front-face compositing order above.
  if (shadeBackBeforeWall) paintWall();

  // Post-bevel edges (the contour rim) on top of the beveled body, still
  // pre-projection. The a:ln border is painted inside paintBody (see
  // Project3dOpts.paintEdges).
  if (opts.paintEdges) {
    octx.save();
    octx.scale(devScale, devScale);
    octx.translate(originX / devScale, originY / devScale);
    opts.paintEdges(octx, 0, 0, w, h);
    octx.restore();
  }

  // Offset the (possibly pad-expanded) quad to the element's (x,y).
  const corners = quadCorners.map((c) => ({ x: x + c.x, y: y + c.y })) as [
    Vec2,
    Vec2,
    Vec2,
    Vec2,
  ];
  // drawProjected runs in target's CSS-px space (the device scale lives in the
  // target transform), warping the ow×oh offscreen onto the CSS-space quad.
  drawProjected(aux as unknown as CanvasImageSource, target, ow, oh, corners);
  return true;
}

/**
 * Bake bevel shading + edges into a body that is NOT camera-projected (identity
 * camera, e.g. orthographicFront). Renders the body to a device-px offscreen,
 * shades the bevel, paints the post-bevel edges (contour), then blits the
 * offscreen back at (x,y). Falls back to false (caller paints flat) when no
 * offscreen is available.
 *
 * `edgePadCss` grows the offscreen by a margin on every side (same rationale
 * as Project3dOpts.edgePadCss): without it the box-sized offscreen clips the
 * outer half of the centre-aligned border wherever the silhouette touches its
 * bounding box, and the bevel's distance transform reads the offscreen border
 * as the silhouette edge there — both showed up as the straight-cut rim on the
 * slide-6 ellipse apices.
 */
function paintBeveledFlat(
  target: CanvasRenderingContext2D,
  x: number,
  y: number,
  w: number,
  h: number,
  bevels: BevelInput[],
  paintBody: (octx: CanvasRenderingContext2D, ox: number, oy: number, ow: number, oh: number) => void,
  paintEdges?: (octx: CanvasRenderingContext2D, ox: number, oy: number, ow: number, oh: number) => void,
  edgePadCss = 0,
): boolean {
  if (w <= 0 || h <= 0 || bevels.length === 0) return false;
  const tf = target.getTransform();
  const det = Math.abs(tf.a * tf.d - tf.b * tf.c);
  const devScale = det > 0 ? Math.sqrt(det) : 1;
  // Whole-device-px margin so the body stays on the unpadded pixel grid.
  const padDev = Math.max(0, Math.ceil(edgePadCss * devScale));
  const padCss = padDev / devScale;
  const ow = Math.max(1, Math.ceil(w * devScale) + 2 * padDev);
  const oh = Math.max(1, Math.ceil(h * devScale) + 2 * padDev);
  const aux = createAuxCanvas(ow, oh);
  if (!aux) return false;
  const octx = aux.getContext('2d') as CanvasRenderingContext2D | null;
  if (!octx) return false;

  octx.save();
  octx.scale(devScale, devScale);
  octx.translate(padCss, padCss);
  // PowerPoint keeps the pattern's slide axes inside an orthographic bevel.
  // The body is repainted in this shape-local device canvas, then blitted
  // through the shape CTM. Transfer the complete slide frame, including the
  // shape's rotation/flip, before resolving its pattern fill.
  const sourceToAux = patternFrameToLocalRaster(tf, devScale, padDev, x, y);
  withInheritedPatternScope(target, octx, () => paintBody(octx, 0, 0, w, h), undefined, sourceToAux);
  octx.restore();
  // Restrict the bevel distance-transform to the body's inner box grown by the
  // band width (perf: A3 — skips the transparent pad border). Equivalent because
  // the lip sits within `bandPx` of the silhouette, which fills this box. No-op
  // when the offscreen is already shape-tight. See BevelRegion / projectScene3dPaint.
  const bodyDevW = Math.ceil(w * devScale);
  const bodyDevH = Math.ceil(h * devScale);
  for (const bevel of bevels) {
    const reach = Math.ceil(bevel.widthPx) + 2;
    applyBevelShading(octx, bevel, {
      x: padDev - reach,
      y: padDev - reach,
      w: bodyDevW + 2 * reach,
      h: bodyDevH + 2 * reach,
    });
  }
  if (paintEdges) {
    octx.save();
    octx.scale(devScale, devScale);
    octx.translate(padCss, padCss);
    paintEdges(octx, 0, 0, w, h);
    octx.restore();
  }
  // Blit the device-px offscreen back into target's CSS-px space, 1:1 in
  // device pixels, with the margin hanging past (x,y) on every side.
  target.drawImage(
    aux as unknown as CanvasImageSource,
    x - padCss,
    y - padCss,
    ow / devScale,
    oh / devScale,
  );
  return true;
}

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
        if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error)) throw error;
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
  if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error) || isTiffDecodeError(error)) {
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
    const strokeLnBorder = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      // a:ln picture border (ECMA-376 §20.1.2.2.24). Centre-aligned stroke,
      // the Canvas default — PowerPoint draws the picture frame straddling
      // the silhouette edge.
      if (el.stroke) {
        if (usesPathShade(el.stroke?.fill)) target = trackPaintPath(target);
        target.save();
        tracePictureSilhouette(target, ox, oy, ow, oh);
        applyStroke(target, el.stroke, scale, { x: ox, y: oy, w: ow, h: oh }, el.rotation);
        target.stroke();
        target.restore();
      }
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
    // which don't apply bevel. Border (a:ln) and the flat sp3d contour edge are
    // stroked AFTER the bitmap so they sit on top of / around the image.
    const paintImageAt = (
      target: CanvasRenderingContext2D,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      paintBitmapBodyAt(target, ox, oy, ow, oh);
      strokeLnBorder(target, ox, oy, ow, oh);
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
      paintBitmapBodyAt(target, ox, oy, ow, oh);
      strokeLnBorder(target, ox, oy, ow, oh);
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
    // picture legitimately paints OUTSIDE its w×h box. Half the centre-aligned
    // border, the outside-aligned contour, the extrusion's screen sweep, plus
    // 2 px so the silhouette's antialiasing never touches the offscreen border
    // (the bevel EDT treats that border as background). See edgePadCss docs.
    const strokeHalfCss = el.stroke ? (el.stroke.width * scale) / 2 : 0;
    const contourCss = el.sp3d?.contourW ? el.sp3d.contourW * scale : 0;
    const extrusionCss = extrusion
      ? Math.hypot(extrusion.offsetX, extrusion.offsetY) / ctxDevScale
      : 0;
    const edgePadCss = strokeHalfCss + contourCss + extrusionCss + 2;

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
    const paintMaskAt = (
      target: CanvasRenderingContext2D,
      color: string,
      ox: number,
      oy: number,
      ow: number,
      oh: number,
    ): void => {
      target.save();
      applyClipAt(target, ox, oy, ow, oh);
      target.fillStyle = color;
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
    const paintedPad = strokeHalfCss + contourCss;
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
        if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error) || isTiffDecodeError(error)) {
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

// ===== Table renderer =====

/**
 * Re-stroke a straight connector under one of the ECMA-376 §20.1.8.42
 * compound-line styles. Each sub-line gets its own offset along the
 * perpendicular and its own thickness; widths are taken from Office's
 * usual interpretation:
 *
 *   dbl       → two equal-thickness lines, each w/3, gap w/3
 *   thinThick → thin (w/4) + gap (w/4) + thick (w/2)
 *   thickThin → thick (w/2) + gap (w/4) + thin (w/4)
 *   tri       → three lines: thin(w/5), thick(w/5*3 ≈ 3w/5), thin(w/5)
 *
 * The starting position of each sub-line is computed so the *outer envelope*
 * stays w wide — i.e. centred on the original geometry. The base stroke
 * already drew at the centre line; we erase it (destination-out) and then
 * paint the compound sub-lines on top so dash/headEnd remain consistent.
 */
function drawCompoundLine(
  ctx: CanvasRenderingContext2D,
  start: { x: number; y: number },
  end: { x: number; y: number },
  stroke: Stroke,
  cmpd: string,
  scale: number,
  shapeRotationDeg: number,
): void {
  const totalW = Math.max(0.5, emuToPx(stroke.width, scale));
  const dx = end.x - start.x;
  const dy = end.y - start.y;
  const len = Math.hypot(dx, dy);
  if (len === 0) return;
  const px = -dy / len;
  const py = dx / len;

  // sub: relative position along the perpendicular axis (-1..1, with 0 being
  // the centre line) and width as a fraction of totalW.
  type Sub = { offset: number; widthFrac: number };
  let subs: Sub[];
  switch (cmpd) {
    case 'dbl':
      subs = [
        { offset: -1 / 3, widthFrac: 1 / 3 },
        { offset:  1 / 3, widthFrac: 1 / 3 },
      ];
      break;
    case 'thinThick':
      subs = [
        { offset: -3 / 8, widthFrac: 1 / 4 },
        { offset:  1 / 4, widthFrac: 1 / 2 },
      ];
      break;
    case 'thickThin':
      subs = [
        { offset: -1 / 4, widthFrac: 1 / 2 },
        { offset:  3 / 8, widthFrac: 1 / 4 },
      ];
      break;
    case 'tri':
      subs = [
        { offset: -2 / 5, widthFrac: 1 / 5 },
        { offset:  0,     widthFrac: 3 / 5 },
        { offset:  2 / 5, widthFrac: 1 / 5 },
      ];
      break;
    default:
      return;
  }

  ctx.save();
  // 1. Erase the centre line that was already drawn at full width.
  ctx.globalCompositeOperation = 'destination-out';
  ctx.strokeStyle = '#000';
  ctx.lineWidth = totalW + 0.5; // small overshoot to fully erase antialiasing fringe
  ctx.setLineDash([]);
  ctx.beginPath();
  ctx.moveTo(start.x, start.y); ctx.lineTo(end.x, end.y);
  ctx.stroke();

  // 2. Paint each sub-line.
  ctx.globalCompositeOperation = 'source-over';
  const strokePaint = stroke.fill
    ? resolveShapeFill(
        stroke.fill,
        ctx,
        Math.min(start.x, end.x),
        Math.min(start.y, end.y),
        Math.max(1, Math.abs(end.x - start.x)),
        Math.max(1, Math.abs(end.y - start.y)),
        shapeRotationDeg,
        scale * PT_TO_EMU,
      )
    : null;
  ctx.strokeStyle = strokePaint ?? hexToRgba(stroke.color);
  for (const sub of subs) {
    const ox = px * (totalW * sub.offset);
    const oy = py * (totalW * sub.offset);
    ctx.lineWidth = Math.max(0.5, totalW * sub.widthFrac);
    ctx.beginPath();
    ctx.moveTo(start.x + ox, start.y + oy);
    ctx.lineTo(end.x + ox, end.y + oy);
    if (stroke.fill && usesPathShade(stroke.fill)) {
      // Parallel compound segments have different offsets and widths. Resolve
      // after building each real segment, with the common authored shade frame.
      const paint = resolveShapeFill(stroke.fill, ctx,
        Math.min(start.x, end.x), Math.min(start.y, end.y),
        Math.max(1, Math.abs(end.x - start.x)), Math.max(1, Math.abs(end.y - start.y)),
        shapeRotationDeg, scale * PT_TO_EMU, undefined, currentStrokeBounds(ctx));
      if (paint) ctx.strokeStyle = paint;
    }
    ctx.stroke();
  }
  ctx.restore();
}

export function applyStroke(
  ctx: CanvasRenderingContext2D,
  stroke: Stroke | null,
  scale: number,
  bounds?: { x: number; y: number; w: number; h: number },
  shapeRotationDeg = 0,
) {
  // `scale` is EMU → px factor (canvasWidthPx / slideWidthEMU).
  applyStrokeCore(ctx, stroke, scale);
  if (stroke?.fill && bounds) {
    const paint = resolveShapeFill(
      stroke.fill,
      ctx,
      bounds.x,
      bounds.y,
      bounds.w,
      bounds.h,
      shapeRotationDeg,
      scale * PT_TO_EMU,
      undefined, currentStrokeBounds(ctx),
    );
    if (paint) ctx.strokeStyle = paint;
  }
}

// ─── Chart rendering ────────────────────────────────────────────────────────
// Chart rendering is delegated to @silurus/ooxml-core's unified renderer.
// See renderChart(ctx, el, scale) below.


// ─── Table rendering ─────────────────────────────────────────────────────────

export function applyFrameTransform(
  ctx: CanvasRenderingContext2D,
  el: Pick<TableElement | ChartElement | MediaElement, 'x' | 'y' | 'width' | 'height' | 'rotation' | 'flipH' | 'flipV'>,
  scale: number,
): void {
  if (el.rotation === 0 && !el.flipH && !el.flipV) return;
  const x = emuToPx(el.x, scale);
  const y = emuToPx(el.y, scale);
  const w = emuToPx(el.width, scale);
  const h = emuToPx(el.height, scale);
  ctx.translate(x + w / 2, y + h / 2);
  ctx.rotate((el.rotation * Math.PI) / 180);
  if (el.flipH) ctx.scale(-1, 1);
  if (el.flipV) ctx.scale(1, -1);
  ctx.translate(-(x + w / 2), -(y + h / 2));
}

/**
 * True for a table cell body that is effectively horizontal: `vert` omitted or
 * the ST_TextVerticalType token `horz`. DrawingML restricts the token as
 * xsd:token in both strict and transitional schemas, so whitespace collapse
 * admits only U+0020/TAB/LF/CR at its ends; NBSP or internal whitespace
 * cannot mean `horz`. Every other value (the vertical tokens vert, vert270,
 * eaVert, wordArtVert, wordArtVertRtl and mongolianVert, padded or not, and
 * unknown values) is not admitted.
 */
function isHorizontalCellVert(vert: unknown): boolean {
  return vert === undefined || typeof vert === 'string'
    && /^[ \t\r\n]*horz[ \t\r\n]*$/.test(vert);
}

/**
 * Paragraph layouts that renderTable's row sizing measured, kept for the paint
 * of the same cells. Row sizing measures a cell at the width and colour it is
 * painted with, so paint reuses those lines instead of breaking every
 * paragraph twice.
 *
 * - It is passed explicitly to the cell's own renderTextBody calls
 *   (TableLayoutAccess), never held in module state, so no other text body
 *   (a nested render on another canvas or with another render context, an
 *   onTextRun consumer) can see it.
 * - Only row sizing records, and only for cells on the growth rule, whose
 *   paint lays the same paragraphs out the same way. Paint, cells that row
 *   sizing skips (shrink-to-fit) and cells on the earlier rule (rotated,
 *   stacked, warped, multi-column, ODF) store nothing, so trial layouts (a
 *   shrink search at many scales) are never kept.
 * - Retention is bounded by payload, not by line count: recording stops
 *   once TABLE_LAYOUT_RETAINED_PAYLOAD units (segments, metric marks, the
 *   characters of their text, layoutPayload, and each distinct CSS font
 *   string once, interned in `fonts`) are held, and a painted cell drops its
 *   paragraphs. A large table reuses the layouts of its first cells and lays
 *   the rest out again, as it would without the memo: past the bound it
 *   costs a measure and a paint per cell. Matching paint-only cost there
 *   would mean holding every layout until the table background, which needs
 *   every row height, is painted. Nothing outlives renderTable, so a font that
 *   loads later is picked up by the next render.
 * - Recorded lines are frozen. Everything a layout pass or paint derives from
 *   them (fontAlgn offsets, resolved tab widths) goes on that pass's own copy,
 *   so a discarded pass cannot change what a later pass paints.
 */
export interface TableLayoutMemo {
  layouts: Map<Paragraph, Map<string, readonly LayoutLine[]>>;
  /** Payload currently held: layoutPayload of every retained layout plus
   * the length of every string in `fonts`. */
  payload: number;
  /** The CSS font strings of retained segments and marks, each held once and
   * shared (interned) by every retained segment that uses it, with the
   * number of retained segments and marks using it. */
  fonts?: Map<string, { font: string; refs: number }>;
}

/** What renderTable hands one cell's renderTextBody call. */
interface TableCellText {
  /** Measured layouts for reuse (TableLayoutAccess). */
  layouts?: TableLayoutAccess;
  /** A growth-rule cell: size and paint by the painted line box. */
  paintedLineBox?: boolean;

}

/** A cell's view of the memo: `record` is true for row sizing of a cell
 * whose paint reuses the result. */
interface TableLayoutAccess {
  memo: TableLayoutMemo;
  record: boolean;
}

/** Retention bound of TableLayoutMemo, in layoutPayload units (about one
 * small object or one UTF-16 unit each). Memory policy only: past it,
 * layouts are computed again and paint is unchanged. */
const TABLE_LAYOUT_RETAINED_PAYLOAD = 65_536;

/** What a layout retains apart from its font strings: one unit per line,
 * segment and metric mark, and one per text character. */
function layoutPayload(lines: readonly LayoutLine[]): number {
  let payload = 0;
  for (const line of lines) {
    payload += 1;
    for (const seg of line.segments) payload += 1 + seg.text.length;
    for (const mark of line.metricMarks ?? []) payload += 1 + mark.text.length;
  }
  return payload;
}

/** Every segment and metric mark of a layout. */
function* layoutPieces(lines: readonly LayoutLine[]): Generator<LayoutSegment> {
  for (const line of lines) {
    yield* line.segments;
    if (line.metricMarks) yield* line.metricMarks;
  }
}

function freezeLayout(lines: LayoutLine[]): LayoutLine[] {
  for (const line of lines) {
    for (const seg of line.segments) Object.freeze(seg);
    Object.freeze(line.segments);
    if (line.metricMarks) {
      for (const mark of line.metricMarks) Object.freeze(mark);
      Object.freeze(line.metricMarks);
    }
    Object.freeze(line);
  }
  return Object.freeze(lines) as LayoutLine[];
}

/** One renderTextBody call's layouts, for its current font scale only: a
 * new scale (a normAutofit or shrink-to-fit trial) releases the previous
 * scale's layouts, so discarded trials are not kept. */
interface CallLayouts {
  fontScale: number | undefined;
  byParagraph: Map<Paragraph, Map<string, LayoutLine[]>>;
}

let callLayoutsProbe: ((retained: number) => void) | undefined;

/** Tests only: observe how many layouts a call holds after each store. */
export function probeCallLayoutsForTest(probe: ((retained: number) => void) | undefined): void {
  callLayoutsProbe = probe;
}

function tableParagraphLayout(
  access: TableLayoutAccess | undefined,
  callLayouts: CallLayouts,
  ...args: Parameters<typeof layoutParagraph>
): LayoutLine[] {
  const [ctx, para, ...rest] = args;
  const fontScale = args[9];
  if (callLayouts.fontScale !== fontScale) {
    callLayouts.fontScale = fontScale;
    callLayouts.byParagraph.clear();
  }
  // Object inputs (render context) are the same throughout one call and one
  // table, so the key holds the scalar inputs.
  const key = rest.map((value) => typeof value === 'object' ? '' : String(value)).join('|');
  let inCall = callLayouts.byParagraph.get(para);
  if (!inCall) callLayouts.byParagraph.set(para, inCall = new Map());
  const fromCall = inCall.get(key);
  if (fromCall) return fromCall;
  const cached = access?.memo.layouts.get(para)?.get(key) as LayoutLine[] | undefined;
  if (cached) {
    inCall.set(key, cached);
    return cached;
  }
  const lines = layoutParagraph(ctx, para, ...rest);
  inCall.set(key, lines);
  if (callLayoutsProbe) {
    let retained = 0;
    for (const byKey of callLayouts.byParagraph.values()) retained += byKey.size;
    callLayoutsProbe(retained);
  }
  if (!access) return lines;
  const { memo, record } = access;
  if (!record) return lines;
  // A CSS font string carries the authored family names, so it is not
  // bounded by the text: each distinct one is charged once, when the memo
  // first holds it, and shared by the segments that use it.
  const fonts = memo.fonts ??= new Map();
  let payload = layoutPayload(lines);
  const added = new Set<string>();
  for (const piece of layoutPieces(lines)) {
    if (!fonts.has(piece.font) && !added.has(piece.font)) {
      added.add(piece.font);
      payload += piece.font.length;
    }
  }
  if (memo.payload + payload > TABLE_LAYOUT_RETAINED_PAYLOAD) return lines;
  for (const piece of layoutPieces(lines)) {
    let entry = fonts.get(piece.font);
    if (!entry) fonts.set(piece.font, entry = { font: piece.font, refs: 0 });
    entry.refs++;
    piece.font = entry.font;
  }
  let byKey = memo.layouts.get(para);
  if (!byKey) memo.layouts.set(para, byKey = new Map());
  byKey.set(key, freezeLayout(lines));
  memo.payload += payload;
  return lines;
}

function dropTableLayouts(memo: TableLayoutMemo, paragraphs: readonly Paragraph[]): void {
  for (const para of paragraphs) {
    const byKey = memo.layouts.get(para);
    if (!byKey) continue;
    for (const lines of byKey.values()) {
      memo.payload -= layoutPayload(lines);
      for (const piece of layoutPieces(lines)) {
        const entry = memo.fonts?.get(piece.font);
        if (entry && --entry.refs === 0) {
          memo.fonts!.delete(piece.font);
          memo.payload -= piece.font.length;
        }
      }
    }
    memo.layouts.delete(para);
  }
}

/** A merged (rowSpan > 1) cell that row sizing resolves. */
interface TableMerge {
  ri: number;
  ci: number;
  /** Last row it spans. */
  last: number;
  earlierRule: boolean;
  /** Measured content height (px). */
  needed: number;
}

/**
 * The order in which row sizing resolves merged cells (given in reading
 * order). Every growth-rule merge comes first, by the row it ends on; the
 * earlier-rule merges follow in reading order, the order that rule always
 * used, each resolved against the rows as they then stand. The two rules
 * therefore cannot reorder each other: an earlier-rule merge (rotated,
 * stacked, warped, multi-column) changes neither the order nor the input of
 * any growth-rule merge, wherever it sits.
 *
 * Growth-rule merges resolve by the row they end on, not in reading order or
 * by span length. Synthetic PowerPoint controls (four rows, 24pt minima and
 * leading, zero margins) exported from PowerPoint for Mac, 2026-11-28/29:
 * - an eight-line merge over rows 1-3 beside a five-line merge over rows
 *   1-2, in either column order: 24/96/72/24 (reading order: 24/96/144/24);
 * - eight lines over rows 1-3 beside five over rows 3-4, in either column
 *   order: 24/24/144/24 (shortest span first: 24/24/144/96);
 * - five lines over rows 1-2 beside eight over rows 2-4: 24/96/24/72
 *   (longest first: 24/96/24/144).
 * Array.prototype.sort is stable: cells ending on the same row keep their
 * reading order. Exported for tests; built by appending one merge at a
 * time, so no argument list grows with the table.
 */
export function orderTableMerges<T extends Pick<TableMerge, 'last' | 'earlierRule'>>(
  merges: readonly T[],
): T[] {
  const order = merges.filter((merge) => !merge.earlierRule).sort((a, b) => a.last - b.last);
  for (const merge of merges) if (merge.earlierRule) order.push(merge);
  return order;
}

export function renderTable(
  ctx: CanvasRenderingContext2D,
  el: TableElement,
  scale: number,
  slideNumber?: number,
  rc: RenderContext = { themeMajorFont: null, themeMinorFont: null, dpr: 1 },
  onTextRun?: TextRunCallback,
): TablePaintedExtent {
  return renderTableWithLayoutMemo({ layouts: new Map(), payload: 0 }, ctx, el, scale, slideNumber, rc, onTextRun);
}

/** The grid a table paints (EMU): its grown row sum and its column sum,
 * from the frame's top-left corner, before the frame transform. */
export interface TablePaintedExtent {
  readonly height: number;
  readonly width: number;
}

/** renderTable with a caller-owned layout memo; exported for tests, which
 * observe its retention. Not re-exported from index.ts. Returns the painted
 * grid. */
export function renderTableWithLayoutMemo(
  memo: TableLayoutMemo,
  ctx: CanvasRenderingContext2D,
  el: TableElement,
  scale: number,
  slideNumber: number | undefined,
  rc: RenderContext = { themeMajorFont: null, themeMinorFont: null, dpr: 1 },
  onTextRun?: TextRunCallback,
): TablePaintedExtent {
  ctx.save();
  applyFrameTransform(ctx, el, scale);
  const x0 = emuToPx(el.x, scale);
  const y0 = emuToPx(el.y, scale);

  // ECMA-376 §21.1.2.1.1 describes spcFirstLastPara for a text body, but
  // PowerPoint does not apply its edge exception inside a:tc. PDF controls
  // with centred and top-anchored table cells retain identical glyph and row
  // positions for absent/0/1, with 12pt spcPts and 50% spcPct before or
  // after. A second paragraph does receive spcAft as an interior gap. Keep the
  // Office table-cell rule in both measurement and paint.
  //
  // PowerPoint also ignores bodyPr@numCol (ECMA-376 §21.1.2.1.1) inside
  // a:tc: a PowerPoint for Mac control (20pt Arial, zero insets, numCol="2"
  // spcCol="0") lays four short lines out in one column at the cell's left
  // edge, rows 24/96/24, both under a 24pt and under a 54pt a:tr@h that two
  // columns would fill, and wraps "mango lemon grape melon" in a 3in cell
  // at the full cell width (mango lemon grape / melon, rows 24/48/24),
  // identical to the same cell without numCol. pptx-021 slide 8 (W2,
  // numCol="2", "c1" a:br "c2", Windows and Mac) agrees: rows 24/48/24, both
  // lines in the first column. A cell of this package's PPTX parser input
  // (rc.tableCellTextColumns 'single', set at source admission) is
  // therefore measured and painted as one column at its full width. Every
  // other source (model sources such as legacyPpt or odp, a model passed to
  // the public renderSlide) keeps its columns: no control covers them.
  const producerFixedRows = el.rowHeightRule === 'fixedUnlessSlack'
    || rc.tableRowHeightRule === 'fixedUnlessSlack';
  const tableTextBody = (body: TextBody): TextBody => {
    const oneColumn = rc.tableCellTextColumns === 'single' && (body.numCol ?? 1) > 1;
    return body.spcFirstLastPara || oneColumn
      ? {
          ...body,
          ...(body.spcFirstLastPara ? { spcFirstLastPara: false } : {}),
          ...(oneColumn ? { numCol: 1 } : {}),
        }
      : body;
  };

  // Convert col widths to pixels.
  const colWidths = el.cols.map(c => emuToPx(c, scale));
  const numCols = colWidths.length;

  // Spanned width starting at column `ci` for `span` columns.
  const spannedWidth = (ci: number, span: number): number => {
    let w = 0;
    for (let s = 0; s < span; s++) w += colWidths[ci + s] ?? 0;
    return w;
  };

  // ── Row heights: content-driven growth ────────────────────────────────────
  // ECMA-376 §21.1.3.18 defines a:tr@h as the row height, and [MS-OE376]
  // §2.1.1347 constrains the authored value to zero or at least a minimum
  // derived from the cell margins. Neither makes the value a minimum: that
  // rows grow to fit their tallest cell's laid-out text, positive and zero
  // heights alike, is observed PowerPoint behaviour. Each cell's text body
  // is measured at its spanned width with the renderTextBody machinery
  // (measureOnly).
  const authoredRowHeights = el.rows.map(r => emuToPx(r.height, scale));
  const rowHeights = [...authoredRowHeights];
  // PowerPoint PDF controls (Windows and Mac) grow positive and zero rows in
  // tables whose graphic-frame extent equals the row sum, the case decks
  // from generators such as python-pptx write and rely on (#2345). The
  // frame extent takes no part: a PowerPoint for Mac control (2 columns x 3
  // rows, a:tr@h 24pt, zero margins, exact 24pt leading, 20pt text) exports
  // rows 24/72/24 for a middle row needing 72pt with frames of 72, 120 and
  // 48pt, and 24/24/24 without growth with frames of 120 and 48pt: each row
  // is max(a:tr@h, its content), slack is not spread over the rows and a
  // short frame shrinks none (2026-11-29). Each line of text, the last included,
  // takes its painted line box (measureNaturalLineSpacing). Browser fonts
  // that wrap differently from Office can change the grown height;
  // overflowing into the next row is the worse failure, because it breaks
  // the layout.
  //
  // A multi-column body (bodyPr@numCol > 1) of PPTX parser input grows its
  // row like any other: tableTextBody lays it out as one column at its full
  // width (see there), for sizing and paint alike.
  //
  // These cells keep the earlier rule, which grew a positive row only
  // when the frame extent exceeded the row sum, measured an omitted-lnSpc
  // line of a positive row by its glyph size, and spread a merged cell's
  // deficit evenly over its rows:
  // - a cell that is not effectively horizontal (isHorizontalCellVert, the
  //   same admission as the horizontal clip below). The supported rotated
  //   and stacked tokens (vert, eaVert, vert270, wordArtVert,
  //   wordArtVertRtl, mongolianVert) measure by their box width, which is
  //   not their laid-out extent; padded tokens and unknown values are
  //   laid out and measured as flat text, but the PowerPoint controls cover
  //   horizontal text only, so they keep the earlier rule too;
  // - every cell of a table whose row heights are fixed or minimum heights
  //   of its producer's model (`rowHeightRule: 'fixedUnlessSlack'` on the
  //   table, or `rc.tableRowHeightRule` for every table of a slide, set from
  //   the source option that claimed the input, so a provider need not mark
  //   its tables; the source rule wins over a table's own `contentGrows`). For OpenDocument presentations, row heights are
  //   style:row-height (fixed, OpenDocument 1.3 Part 3 §20.348) or
  //   style:min-row-height, and LibreOffice's growth of either is not
  //   measured here;
  // - a multi-column body that keeps its columns (any source but this
  //   package's PPTX parser, see tableTextBody): measureOnly stacks every
  //   line, while paint flows the lines into the columns, so the stacked
  //   sum is not the height the cell needs;
  // - a warped body (a:prstTxWarp other than textNoShape, ECMA-376
  //   §20.1.9.19, `hasTextWarp`): measureOnly lays it out as wrapped flat
  //   text, while paint (renderWarpedText) fits the unwrapped lines into the
  //   warp envelope, so the flat measure is not its extent either. How
  //   PowerPoint sizes a row for warped cell text is not measured;
  // - a body holding an equation object (any a14:m run): no PowerPoint
  //   control covers equations, so such a cell keeps the earlier rule's
  //   sizing inputs and paint entirely.
  const authoredRowsTotalEmu = el.rows.reduce((sum, row) => sum + row.height, 0);
  const frameHasSlack = el.height > authoredRowsTotalEmu;
  const keepsEarlierRule = (body: TextBody): boolean =>
    producerFixedRows
    || !isHorizontalCellVert(body.vert)
    || ((body.numCol ?? 1) > 1 && rc.tableCellTextColumns !== 'single')
    || (body.textWarp != null && hasTextWarp(body.textWarp.preset))
    || body.paragraphs.some((para) => para.runs.some((run) => run.type === 'math'));

  // Row sizing records the layouts of growth-rule cells for the paint below
  // (tableParagraphLayout).
  const sizingInput = (earlierRule: boolean): TableCellText | undefined =>
    earlierRule ? undefined : { layouts: { memo, record: true }, paintedLineBox: true };
  // Shrink-to-fit cells are not sized by rows (they shrink instead), so they
  // keep their own paint geometry too.
  const paintInput = (body: TextBody): TableCellText => ({
    layouts: { memo, record: false },
    ...(keepsEarlierRule(body) || body.shrinkOnOverflow ? {} : { paintedLineBox: true }),
  });
  const sizingTextColor = (cell: TableCell, earlierRule: boolean): string | null =>
    !earlierRule && cell.textColor ? hexToRgba(cell.textColor) : null;
  // First pass: single-row (rowSpan ≤ 1) cells set their own row's minimum.
  for (let ri = 0; ri < el.rows.length; ri++) {
    const row = el.rows[ri];
    for (let ci = 0; ci < row.cells.length; ci++) {
      const cell = row.cells[ci];
      if (cell.hMerge || cell.vMerge) continue;
      if ((cell.rowSpan || 1) > 1) continue;
      if (!cell.textBody) continue;
      // Shrink-to-fit text (model sources, ODF §20.360) fits the cell as
      // authored: it shrinks instead of growing the row.
      if (cell.textBody.shrinkOnOverflow) continue;
      const earlierRule = keepsEarlierRule(cell.textBody);
      if (earlierRule && row.height > 0 && !frameHasSlack) continue;
      const cellW = spannedWidth(ci, cell.gridSpan || 1);
      // A growth-rule cell is measured with its own text colour, as painted,
      // so paint reuses these lines (tableParagraphLayout). An earlier-rule
      // cell keeps the earlier input, the black default: the colour takes
      // part in run coalescing and so in kerning and wrapping.
      const input = sizingInput(earlierRule);
      const needed = (renderTextBody(
        ctx, tableTextBody(cell.textBody), 0, 0, cellW, 0, scale,
        sizingTextColor(cell, earlierRule), 0, false, false,
        '#000000', slideNumber, rc, undefined, true, undefined, false,
        !earlierRule || row.height === 0, input,
      ) as number) || 0;
      if (needed > rowHeights[ri]) rowHeights[ri] = needed;
    }
  }

  // Second pass: rowSpan cells. When the merged content needs more than the
  // rows it spans, PowerPoint adds the whole deficit to the last spanned row:
  // PDF controls (Windows and Mac) with a 144 pt merged cell over minima of
  // 24+48, 24+24 and 48+24 pt (frame equal to the row sum) keep every earlier
  // row at its own height and grow only the last. Growth-rule merges are
  // resolved in the order of the row they end on, so a cell ending lower
  // sees the growth of every merge nested inside it whatever the column
  // order; earlier-rule merges follow (orderTableMerges).
  const spanCells: TableMerge[] = [];
  for (let ri = 0; ri < el.rows.length; ri++) {
    const row = el.rows[ri];
    for (let ci = 0; ci < row.cells.length; ci++) {
      const cell = row.cells[ci];
      if (cell.hMerge || cell.vMerge) continue;
      const span = cell.rowSpan || 1;
      if (span <= 1 || !cell.textBody) continue;
      if (cell.textBody.shrinkOnOverflow) continue;
      const last = Math.min(el.rows.length, ri + span) - 1;
      const earlierRule = keepsEarlierRule(cell.textBody);
      let hasAutoHeightRow = false;
      for (let r = ri; r <= last; r++) if (el.rows[r].height === 0) hasAutoHeightRow = true;
      // The earlier rule sizes a merge only over a zero-height row or under
      // frame slack.
      if (earlierRule && !hasAutoHeightRow && !frameHasSlack) continue;
      // The measured height does not depend on the row heights, so it is
      // taken once, here. A merge whose content already fits the rows after
      // the first pass never adds height (rows only grow) and is left out.
      const cellW = spannedWidth(ci, cell.gridSpan || 1);
      const input = sizingInput(earlierRule);
      const needed = (renderTextBody(
        ctx, tableTextBody(cell.textBody), 0, 0, cellW, 0, scale,
        sizingTextColor(cell, earlierRule), 0, false, false,
        '#000000', slideNumber, rc, undefined, true, undefined, false,
        !earlierRule || hasAutoHeightRow, input,
      ) as number) || 0;
      let firstPass = 0;
      for (let r = ri; r <= last; r++) firstPass += rowHeights[r];
      if (needed <= firstPass) continue;
      spanCells.push({ ri, ci, last, earlierRule, needed });
    }
  }
  for (const { ri, ci, last, earlierRule, needed } of orderTableMerges(spanCells)) {
    const cell = el.rows[ri].cells[ci];
    let have = 0;
    for (let r = ri; r <= last; r++) have += rowHeights[r];
    if (needed <= have) continue;
    if (earlierRule) {
      const extra = (needed - have) / (cell.rowSpan || 1);
      for (let r = ri; r <= last; r++) rowHeights[r] += extra;
    } else {
      rowHeights[last] += needed - have;
    }
  }

  // The extent paint covers, in EMU: hit testing extends the authored frame
  // to it (TableHitExtents).
  const painted: TablePaintedExtent = {
    height: rowHeights.reduce((sum, h) => sum + h, 0) / scale,
    width: colWidths.reduce((sum, w) => sum + w, 0) / scale,
  };

  // ── Column x-positions ────────────────────────────────────────────────────
  // ECMA-376 §21.1.3.13 (a:tblPr@rtl): a right-to-left table places column 0
  // at the right edge, columns advancing leftward. We precompute the left
  // pixel edge of each column so RTL is a coordinate flip (no ctx.scale(-1,1)
  // which would mirror text and borders).
  const tableW = colWidths.reduce((a, b) => a + b, 0);
  const colLeft: number[] = new Array(numCols);
  if (el.rtl) {
    let right = x0 + tableW;
    for (let ci = 0; ci < numCols; ci++) {
      right -= colWidths[ci];
      colLeft[ci] = right;
    }
  } else {
    let left = x0;
    for (let ci = 0; ci < numCols; ci++) {
      colLeft[ci] = left;
      left += colWidths[ci];
    }
  }

  // Left pixel edge of a cell spanning columns [ci, ci+span). Under RTL the
  // span grows leftward, so the merged cell's left edge is the leftmost column.
  const spannedLeft = (ci: number, span: number): number =>
    el.rtl ? colLeft[ci + span - 1] : colLeft[ci];

  const rowTop: number[] = new Array(el.rows.length);
  {
    let y = y0;
    for (let ri = 0; ri < el.rows.length; ri++) { rowTop[ri] = y; y += rowHeights[ri]; }
  }

  // Text-run geometry is needed only by selection/find consumers. Ordinary
  // paint-only renders avoid frame trigonometry. A single callback reads the
  // current synchronous cell state, avoiding one closure allocation per cell.
  let tableTextRun: TextRunCallback | undefined;
  let cellHorzOverflow: 'clip' | 'overflow' | undefined;
  let textRunCell: Readonly<{ row: number; column: number }> = { row: 0, column: 0 };
  if (onTextRun) {
    // The canvas rotates/flips the complete graphic frame around the authored
    // table centre. The overlays group runs by their cell-sized text frame, so
    // move each cell centre through that same outer transform and carry the
    // rotation/flips to the DOM group. Applying the transform around the moved
    // cell centre is geometrically equivalent to applying it around the table
    // centre while preserving the local frame for vertical-text rotation.
    const frameW = emuToPx(el.width, scale);
    const frameH = emuToPx(el.height, scale);
    const frameCx = x0 + frameW / 2;
    const frameCy = y0 + frameH / 2;
    const rotationRad = (el.rotation * Math.PI) / 180;
    const rotationCos = Math.cos(rotationRad);
    const rotationSin = Math.sin(rotationRad);
    tableTextRun = (run) => {
      let dx = run.shapeX + run.shapeW / 2 - frameCx;
      let dy = run.shapeY + run.shapeH / 2 - frameCy;
      if (el.flipH) dx = -dx;
      if (el.flipV) dy = -dy;
      const cellCx = frameCx + rotationCos * dx - rotationSin * dy;
      const cellCy = frameCy + rotationSin * dx + rotationCos * dy;
      onTextRun({
        ...run,
        ...(el.id === undefined ? {} : { shapeId: el.id }),
        shapeX: cellCx - run.shapeW / 2,
        shapeY: cellCy - run.shapeH / 2,
        rotation: el.rotation,
        ...(el.flipH ? { shapeFlipH: true } : {}),
        ...(el.flipV ? { shapeFlipV: true } : {}),
        tableCell: textRunCell,
        ...(cellHorzOverflow === undefined ? {} : { cellHorzOverflow }),
      });
    };
  }

  // ECMA-376 border-collapse: paint every cell's fill + text body FIRST, then
  // every cell's borders, so a neighbouring cell's background fill can never
  // overpaint the half of a shared gridline an adjacent cell already drew.
  // (Mirrors the docx table renderer's two-pass order.) Collect each
  // non-continuation cell's paint box once; rowSpan/gridSpan and the RTL
  // coordinate flip are already baked into colX/rowY/cellW/cellH, so both passes
  // replay identical geometry.
  // Each job also records its GRID footprint (top-left slot ci/ri, its column
  // span and last row) so the border pass can find, for every interior gridline,
  // the neighbouring cell that shares it — DrawingML tables populate every grid
  // slot (a spanning `<a:tc>` is followed by `hMerge`/`vMerge` continuation
  // `<a:tc>`s), so `ci` is the true grid column index.
  const jobs: Array<{
    cell: TableCell; colX: number; rowY: number; cellW: number; cellH: number;
    ci: number; ri: number; span: number; lastRi: number;
  }> = [];
  // Grid-slot → job index occupancy, so an interior edge can look up the adjacent
  // cell. A spanning anchor fills every slot it covers; the neighbour query on any
  // covered slot resolves back to that anchor job.
  const occupancy: number[][] = el.rows.map(() => new Array<number>(numCols).fill(-1));
  for (let ri = 0; ri < el.rows.length; ri++) {
    const row = el.rows[ri];
    const rowY = rowTop[ri];
    for (let ci = 0; ci < row.cells.length; ci++) {
      const cell = row.cells[ci];
      // Merged-cell continuations are drawn by their anchor cell.
      if (cell.hMerge || cell.vMerge) continue;
      const span = cell.gridSpan || 1;
      const rspan = cell.rowSpan || 1;
      const cellW = spannedWidth(ci, span);
      let cellH = 0;
      for (let s = 0; s < rspan; s++) cellH += rowHeights[ri + s] ?? 0;
      const colX = spannedLeft(ci, span);
      const lastRi = Math.min(ri + rspan - 1, el.rows.length - 1);
      const jobIndex = jobs.length;
      jobs.push({ cell, colX, rowY, cellW, cellH, ci, ri, span, lastRi });
      // Record this cell's grid footprint so interior-edge neighbour lookups
      // resolve to it (a spanning cell owns every slot it covers).
      for (let rj = ri; rj <= lastRi; rj++) {
        for (let cj = ci; cj < ci + span && cj < numCols; cj++) {
          occupancy[rj][cj] = jobIndex;
        }
      }
    }
  }

  // tblBg uses the full grown table rectangle, once, before alpha cell
  // fills. A per-cell background would restart theme gradients at every row.
  const tableHeight = rowHeights.reduce((sum, height) => sum + height, 0);
  // Keep the theme paint and band alpha intact. Solid/gradient matrix
  // controls agree with Office PDF vectors and Poppler rasterization; MuPDF
  // can differ by 1–2 RGB levels on non-white alpha composites. That PDF
  // rasterizer difference is not a colour compensation rule for Canvas.
  // Image fills share shape decoding, effects, crop/tile placement and cache
  // ownership; ordinary fills keep the canvas-aware gradient/pattern resolver.
  const paintTableFill = (fill: Fill | null, x: number, y: number, w: number, h: number, authoredWidth: number, authoredHeight: number) => {
    if (fill?.fillType === 'image') {
      ctx.beginPath();
      ctx.rect(x, y, w, h);
      paintPreparedShapeImageFill(ctx, fill, rc.shapeFillImages?.get(shapeFillKey(fill, authoredWidth, authoredHeight, el)),
        { x, y, w, h }, scale, false, el);
    } else {
      const paint = resolveShapeFill(fill, ctx, x, y, w, h, el.rotation, scale * PT_TO_EMU);
      if (paint) {
        ctx.fillStyle = paint;
        ctx.fillRect(x, y, w, h);
      }
    }
  };
  // Use the authored frame for both preparation and lookup, including rows
  // whose painted box grows with text. Prefix sums match merged-cell preload
  // arithmetic and keep this pass linear in the table grid.
  const authoredCols = [0], authoredRows = [0];
  for (const width of el.cols) authoredCols.push(authoredCols[authoredCols.length - 1] + width);
  for (const row of el.rows) authoredRows.push(authoredRows[authoredRows.length - 1] + row.height);
  const authoredTableWidth = authoredCols[authoredCols.length - 1];
  const authoredTableHeight = authoredRows[authoredRows.length - 1] || el.height;
  paintTableFill(el.background ?? null, x0, y0, tableW, tableHeight, authoredTableWidth, authoredTableHeight);

  // Pass 1: fills + text bodies.
  for (const { cell, colX, rowY, cellW, cellH, ci, ri } of jobs) {
    const authoredWidth = (authoredCols[Math.min(ci + (cell.gridSpan || 1), el.cols.length)] ?? 0) - (authoredCols[ci] ?? 0);
    const authoredHeight = (authoredRows[Math.min(ri + (cell.rowSpan || 1), el.rows.length)] - authoredRows[ri]) || el.height;
    paintTableFill(cell.fill, colX, rowY, cellW, cellH, authoredWidth, authoredHeight);
    // Text body — default run colour comes from the table style's tcTxStyle
    // (e.g. white header text on an accent fill); a run's explicit colour wins.
    // ECMA-376 Part 1 DrawingML CT_TableCell permits txBody to be absent. Empty
    // cells therefore emit no fabricated text run; the logical address on real
    // runs is enough for consumers to stop search matches at cell boundaries.
    if (cell.textBody) {
      if (tableTextRun) {
        textRunCell = { row: ri, column: ci };
      }
      const cellDefaultColor = cell.textColor ? hexToRgba(cell.textColor) : null;
      // ECMA-376 §21.1.3.17/§20.1.10.69 and the schema default: cells clip
      // horizontal overflow unless explicitly enabled. The interval belongs to
      // the physical merged-cell frame, inside the graphic-frame transform. Keep
      // the existing vertical overflow, row measurements and shape text policy.
      // Library policy: admit only an effective horizontal body (tcPr@vert,
      // already folded into body.vert, omitted or `horz`). How the physical x
      // interval maps onto rotated, stacked or unknown directions is not settled
      // here, so those bodies keep their previous unclipped paint and overlays.
      // isHorizontalCellVert gives the xsd:token admission. Apply it only to
      // admission, leaving the body/paint policy intact. Keep this tolerant for caller-supplied and previously parsed models too;
      // normalizing the shared direction would also change orientation dispatch.
      const isHorizontal = isHorizontalCellVert(cell.textBody.vert);
      cellHorzOverflow = !isHorizontal ? undefined
        : cell.horzOverflow === 'overflow' ? 'overflow' : 'clip';
      ctx.save();
      try {
        if (cellHorzOverflow === 'clip') clipCanvasHorizontally(ctx, colX, cellW);
        renderTextBody(
          ctx,
          tableTextBody(cell.textBody),
          colX,
          rowY,
          cellW,
          cellH,
          scale,
          cellDefaultColor,
          0,
          false,
          false,
          '#000000',
          slideNumber,
          rc,
          tableTextRun,
          false,
          undefined,
          false,
          false,
          paintInput(cell.textBody),
        );
      } finally {
        // The cell is painted: its measured layouts are not needed again.
        dropTableLayouts(memo, cell.textBody.paragraphs);
        ctx.restore();
      }
    }
  }

  // Pass 2: borders, painted on top of every fill.
  //
  // SPEC IS SILENT on adjacent-cell border conflict for DrawingML/PresentationML
  // tables (unlike WordprocessingML §17.4.66). When cell spacing is zero, two
  // neighbouring cells each contribute a line for the SHARED interior gridline;
  // the OLD code drew both, so the later-painted cell won by paint order (and a
  // translucent line doubled its ink). We now draw each gridline EXACTLY ONCE via
  // a single-ownership convention (the pptx leg / structural mirror of docx
  // PR #811, §17.4.66):
  //   • outer table edges → the single bordering cell draws its own line;
  //   • interior VERTICAL line → the physically-LEFT cell owns it (drawn as its
  //     physical-right edge), resolved against the physically-right neighbour;
  //   • interior HORIZONTAL line → the physically-ABOVE cell owns it (drawn as its
  //     bottom edge), resolved against the below neighbour.
  // The winner between two conflicting facing lines is chosen by our DEFINED,
  // deterministic rule (spec silent): null loses → wider wins → darker wins →
  // owner (reading-order-first) wins. See `resolveTableBorderConflict`.
  //
  // Crispness nudge (see crispOffset): an axis-aligned thin grid line whose
  // device-pixel width is odd straddles two device rows/cols on a DPR=1 display
  // (each ~50% ink → blurry). Snapping the cell edge perpendicular to the line
  // onto the nearest crisp device position centers an odd-width stroke on one
  // device row/col → crisp. `applyStroke` sets ctx.lineWidth to the logical
  // width, so we read it back to pick the right offset, and the snap delta is
  // derived from the edge's own coordinate (fractional-safe). Horizontal edges
  // (T/B) shift Y from their y; vertical edges (L/R) shift X from their x.
  // Diagonals can't be pixel-aligned, so untouched.
  const dpr = rc.dpr;

  // Resolve the job whose grid footprint covers slot (ri, ci), or null when the
  // slot is empty / out of range (an occupancy value of -1 or an index off-grid).
  const jobAt = (ri: number, ci: number): typeof jobs[number] | null => {
    if (ri < 0 || ri >= occupancy.length) return null;
    if (ci < 0 || ci >= numCols) return null;
    const idx = occupancy[ri][ci];
    return idx < 0 ? null : jobs[idx];
  };

  const strokeSeg = (
    stroke: Stroke,
    x1: number, y1: number, x2: number, y2: number,
  ) => {
    applyStroke(ctx, stroke, scale, {
      x: Math.min(x1, x2),
      y: Math.min(y1, y2),
      w: Math.max(1, Math.abs(x2 - x1)),
      h: Math.max(1, Math.abs(y2 - y1)),
    }, el.rotation);
    // ECMA-376 §20.1.8.42 `cmpd="dbl"`: table borders use the same
    // device-pixel-safe rail/gap/rail painter as the other OOXML renderers.
    // A fill-based painter is important for thin rules because two independently
    // snapped canvas strokes can collapse onto one device row. Preserve dashed
    // compound lines on the existing stroke path until their rail-wise dash
    // phase can be represented without changing authored semantics.
    if (
      stroke.cmpd === 'dbl'
      && !stroke.dashStyle
      && !(stroke.customDash?.length)
      && (x1 === x2 || y1 === y2)
    ) {
      ctx.fillStyle = ctx.strokeStyle;
      fillDoubleBorder(
        ctx,
        x1,
        y1,
        x2,
        y2,
        Math.max(0.5, emuToPx(stroke.width, scale)),
        dpr,
      );
      return;
    }
    // Vertical edge (x1===x2) nudges X; horizontal edge (y1===y2) nudges Y.
    const dx = x1 === x2 ? crispOffset(x1, ctx.lineWidth, dpr) : 0;
    const dy = y1 === y2 ? crispOffset(y1, ctx.lineWidth, dpr) : 0;
    ctx.beginPath();
    ctx.moveTo(x1 + dx, y1 + dy);
    ctx.lineTo(x2 + dx, y2 + dy);
    ctx.stroke();
  };

  for (const j of jobs) {
    const { cell, colX, rowY, cellW, cellH } = j;
    ctx.save();

    // Map this cell's LOGICAL border specs onto PHYSICAL sides. Under a
    // right-to-left table (§21.1.3.13) logical column 0 is at the physical RIGHT,
    // so a cell's logical-left border (`borderL`) paints on its physical-right
    // edge and its logical-right border (`borderR`) on its physical-left edge;
    // the physically-right NEIGHBOUR sits at a LOWER logical column. LTR keeps the
    // natural mapping.
    const physLeftSpec = el.rtl ? cell.borderR : cell.borderL;
    const physRightSpec = el.rtl ? cell.borderL : cell.borderR;
    const physLeftOuter = el.rtl ? j.ci + j.span === numCols : j.ci === 0;
    const physRightOuter = el.rtl ? j.ci === 0 : j.ci + j.span === numCols;
    // Grid slot of the physically-right neighbour (whose facing edge conflicts
    // with THIS cell's physical-right line). LTR: the column just past this span.
    // RTL: the column just before this cell's leading logical column.
    const physRightNbrCi = el.rtl ? j.ci - 1 : j.ci + j.span;
    // The neighbour's facing edge is the one on ITS physical-left side, i.e. its
    // logical-right spec under RTL, logical-left spec otherwise.
    const nbrPhysLeftSpec = (nb: TableCell): Stroke | null => (el.rtl ? nb.borderR : nb.borderL);

    // TOP: only the outer top row draws its own top; interior tops are owned by
    // the cell above (its bottom). Vertical direction is unaffected by RTL.
    if (j.ri === 0 && cell.borderT) {
      strokeSeg(cell.borderT, colX, rowY, colX + cellW, rowY);
    }
    // PHYSICAL LEFT: only the outer-left column draws its own left; interior
    // lefts are owned by the physically-left neighbour (its right edge).
    if (physLeftOuter && physLeftSpec) {
      strokeSeg(physLeftSpec, colX, rowY, colX, rowY + cellH);
    }
    // BOTTOM: outer bottom → own spec; interior → resolve THIS cell's bottom
    // against the below neighbour's top and draw the single winner.
    {
      if (j.lastRi === el.rows.length - 1) {
        const spec = cell.borderB;
        if (spec) strokeSeg(spec, colX, rowY + cellH, colX + cellW, rowY + cellH);
      } else {
        // #824 — the shared horizontal edge below this cell may face SEVERAL finer
        // below-cells with differing borderT (this cell is wider via gridSpan).
        // Subdivide the edge at those cells' column boundaries and resolve EACH
        // sub-segment against its OWN below neighbour, drawing a per-segment winner
        // rather than resolving the whole span against the origin slot alone.
        const belowRi = j.lastRi + 1;
        const y = rowY + cellH;
        const cEndMax = Math.min(j.ci + j.span, numCols);
        let cj = j.ci;
        while (cj < cEndMax) {
          const idx = occupancy[belowRi][cj];
          let cEnd = cj + 1;
          while (cEnd < cEndMax && occupancy[belowRi][cEnd] === idx) cEnd++;
          const below = jobAt(belowRi, cj);
          const spec = resolveTableBorderConflict(cell.borderB, below ? below.cell.borderT : null);
          if (spec) {
            const segLeft = spannedLeft(cj, cEnd - cj);
            const segW = spannedWidth(cj, cEnd - cj);
            strokeSeg(spec, segLeft, y, segLeft + segW, y);
          }
          cj = cEnd;
        }
      }
    }
    // PHYSICAL RIGHT: outer-right → own spec; interior → resolve THIS cell's
    // physical-right line against the physically-right neighbour's facing edge
    // (so each shared vertical line is drawn once).
    {
      if (physRightOuter) {
        const spec = physRightSpec;
        if (spec) strokeSeg(spec, colX + cellW, rowY, colX + cellW, rowY + cellH);
      } else {
        // #824 — a rowSpan cell's physical-right edge may face SEVERAL finer
        // right-neighbours down the rows it spans, with differing facing specs.
        // Subdivide the edge at those neighbours' row boundaries and resolve EACH
        // sub-segment against its OWN neighbour's facing (physical-left) edge.
        const x = colX + cellW;
        let rj = j.ri;
        while (rj <= j.lastRi) {
          const idx = occupancy[rj][physRightNbrCi];
          let rEnd = rj;
          while (rEnd + 1 <= j.lastRi && occupancy[rEnd + 1][physRightNbrCi] === idx) rEnd++;
          const right = jobAt(rj, physRightNbrCi);
          const spec = resolveTableBorderConflict(physRightSpec, right ? nbrPhysLeftSpec(right.cell) : null);
          if (spec) strokeSeg(spec, x, rowTop[rj], x, rowTop[rEnd] + rowHeights[rEnd]);
          rj = rEnd + 1;
        }
      }
    }

    // Diagonal borders: top-left→bottom-right and bottom-left→top-right. These
    // are never shared between cells, so they are always drawn per-cell (and are
    // not pixel-aligned).
    if (cell.diagonalTl) {
      applyStroke(ctx, cell.diagonalTl, scale, {
        x: colX, y: rowY, w: cellW, h: cellH,
      }, el.rotation);
      ctx.beginPath();
      ctx.moveTo(colX, rowY);
      ctx.lineTo(colX + cellW, rowY + cellH);
      ctx.stroke();
    }
    if (cell.diagonalTr) {
      applyStroke(ctx, cell.diagonalTr, scale, {
        x: colX, y: rowY, w: cellW, h: cellH,
      }, el.rotation);
      ctx.beginPath();
      ctx.moveTo(colX + cellW, rowY);
      ctx.lineTo(colX, rowY + cellH);
      ctx.stroke();
    }
    ctx.restore();
  }
  ctx.restore();
  return painted;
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
  const canvasW = Math.round(targetWidth);
  const canvasH = Math.round(slideHeight * scale);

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
  const rc: RenderContext = {
    cjkFallback: opts.cjkFallback ? pptxSlideCjkFallback(slide, slide.theme ? slide.theme.majorFont : opts.majorFont ?? null, slide.theme ? slide.theme.minorFont : opts.minorFont ?? null, opts.cjkFallback) : undefined,
    themeMajorFont: slide.theme ? slide.theme.majorFont : opts.majorFont ?? null,
    themeMinorFont: slide.theme ? slide.theme.minorFont : opts.minorFont ?? null,
    themeHlinkColor: slide.theme ? slide.theme.hlinkColor : opts.hlinkColor ?? null,
    lineFaces: { owners: new Map(), metrics: new Map() },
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
    symbolFaces: opts.symbolFaces
      ? opts.symbolFaces.oracleFor(canvas.getContext('2d') as CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null)
      : createSymbolFaceOracle(
        canvas.getContext('2d') as CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null,
        opts.createCanvas ? { createCanvas: opts.createCanvas } : {},
      ),
    // The backing store may have been clamped below `canvasSize × dpr`; downstream
    // crisp-offset math must use the SAME effective dpr the ctx was scaled by.
    dpr: effectiveDpr,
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
      // A cropped stretched metafile rasterizes at that full source frame too,
      // as a cropped metafile picture does (`metafileRasterSize`), so the
      // fractional crop keeps the destination's resolution.
      const effectFrame = !fill.tile
        && (fill.blipEffects?.length || (fill.srcRect && isMetafileMime(fill.mimeType)))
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
          if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error) || isTiffDecodeError(error)) throw error;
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
              if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error)) throw error;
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
          if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error) || isTiffDecodeError(error)) throw error;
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
        // PICT is an opaque unavailable-image resource (see preparePicture):
        // no decoder runs, the marker keeps the authored geometry visible.
        if (fill.mimeType === 'image/x-pict') {
          shapeFillImages.set(key, { unavailable: 'pict' });
          return;
        }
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
            ? (await strictEffectPreparation(fill, inspectCachedRasterSource(fill.imagePath, fill.mimeType, fetchImage)))
                .dimensions ?? undefined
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
              if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error)) throw error;
              image = await fallback();
            }
          } else {
            image = await fallback();
          }
          shapeFillImages.set(key, image ? { image, intrinsicSize } : null);
        } catch (error) {
          if (isOptionalImageCodecUnavailableError(error, 'tiff')) {
            shapeFillImages.set(key, { unavailable: 'tiff' });
            return;
          }
          if (error instanceof OoxmlResourceLimitError || isUnsupportedBlipEffectError(error) || isOoxmlDecodedImageLimitError(error) || isTiffDecodeError(error)) throw error;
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
