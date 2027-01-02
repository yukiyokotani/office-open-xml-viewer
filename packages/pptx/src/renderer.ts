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
  Slide, SlideElement, TableRowHeightRule, ChartElement, RenderOptions, DimOptions, ImageFill,
} from './types';
import { asBullet } from './types';
import {
  renderChart, withPatternCoordinateSpace, EMU_PER_PT as PT_TO_EMU, isHTMLCanvas, defaultDpr,
  clampCanvasSize, getCachedSvgImageByPath, decodeSvgBlobOnMainThread, getCachedBitmapByPath,
  getCachedDuotoneBitmapByPath, stretchedSourceFrame, chartImageFillKey,
  chartImageFillPixelTransform, chartImageFillHostKey, chartImageFillNeedsRenderedSize,
  chartFillRenderedSizeKey, chartImageFillStoreLookup, collectChartFillRenderedSizes,
  assertChartFillRenderedSizeCount, chartImageFillUsageSize, collectChartImageFillUsages,
  collectChartImageFillUsagesForCharts, ensureClassicChartRenderer, withBitmapCacheLease,
  preferVectorBlip, isTerminalImageAcquisitionError, createSymbolFaceOracle,
  isOptionalImageCodecUnavailableError,
} from '@silurus/ooxml-core';
import type {
  MathRenderer, ChartThreeDRenderer, ChartRegionMapRenderer, ChartExRenderer, TiffRenderer,
  SvgBlobDecoder, SvgImageSource,
} from '@silurus/ooxml-core';
import { smartArtFallbackTextColor } from './smartart-fallback-contrast';
import {
  type TableCellTextColumns, type RenderContext, type TextRunCallback, emuToPx,
  type PptxLoadedFontSources, type PreparedShapeFill, applyFrameTransform,
} from './render/context.js';
import {
  rasterTargetOptions, type BlipHostOrientation, pixelTransform, tiledEffectExtent, imagePlanKey,
  plannedRasterOptions, tileNaturalSize, shapeFillKey,
} from './render/image-fill.js';
import { createLineFaces } from './render/font-stack.js';
import { elementTextBodies, preparedMath, prepareSlideMath } from './render/math.js';
import { pictureBulletSizePt } from './render/text-body.js';
import { renderShape } from './render/shape.js';
import { renderTable, type TablePaintedExtent } from './render/table.js';
import { type PreparedPaint, NO_PAINT } from './render/prepared-paint.js';
import { type PosterFetchImage, posterFetchImage, prepareMedia } from './render/media.js';
import {
  planSlideImages, slideImageFillUsages, slideMayDecodeImages,
} from './render/slide-images.js';
import { prepareBackground } from './render/background.js';
import { preparePicture } from './render/picture.js';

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

export { runTextFontData, type PptxTextFontData } from './run-font-data.js';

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
