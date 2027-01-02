import { loadFontDemandCollector } from './font-demand-collector.js';
import { fontDemandCollectorUrl } from './font-demand-collector-url.js';
import { resolveRegionalFormat, resolveCjkFallback, preloadClassicChartRenderer, type CjkLang } from '@silurus/ooxml-core';
import type { DimOptions, PptxComment, Slide, TableRowHeightRule } from './types';
import {
  renderSlideWithEmbeddedFonts,
  claimPptxRenderTarget,
  slideHasClassicCharts,
  dropImageBitmapCache,
  type TextRunCallback,
  type PptxTextRunInfo,
} from './renderer';
import { createPresentationHandle, inactivePresentationHandle, type PresentationHandle } from './presentation-handle';
import {
  buildSlidePartIndex,
  resolveInternalSlideTarget,
  type SlidePartNames,
} from './slide-nav';
import { installedOfficeFamilies, type FamilyPresenceCache } from './office-family-presence.js';
import {
  bindMetafileFontDemand,
  bindMetafileFontFamilies,
  type MetafileFontDemand,
  type FontPreloadDemand,
  loadNativeRouteSentinels,
  probeFontFamilyPresence,
  releaseFontFaces,
  releaseOwnedBitmap,
  unregisterEmbeddedFonts,
  WorkerBridge,
  defaultDpr,
  isHTMLCanvas,
  dropSvgImageCache,
  resolveOoxmlContainer,
  toArrayBuffer,
  OoxmlResourceLimitError,
  type LoadOptions as CoreLoadOptions,
  type LoadSignalOptions,
  type ModelSource,
  type ProgressiveLayoutPartial,
  type ProgressiveLayoutProgress,
  type MathRenderer,
  type ChartThreeDRenderer,
  type ChartRegionMapRenderer,
  type ChartExRenderer,
  type TiffRenderer,
  type ImageResourceOptions,
  type OoxmlResourceMetrics,
  workerRendererDescriptors,
  createSymbolFaceOracleCache,
} from '@silurus/ooxml-core';
import {
  deserializeWorkerError,
  disposeRejectedLoad,
  HARD_MAX_PPTX_CACHED_SLIDES,
  scaleInternalLimit,
  HARD_MAX_PPTX_CACHED_SLIDE_PROJECTION_BYTES,
  normalizeLoadResourceOptions,
  OoxmlResourceMetricsSession,
  readLatestOoxmlResourceMetrics,
  parseResourceLimitError,
  PULL_SESSION_PROTOCOL,
  respondToWorkerSvgDecodeRequest,
  type NormalizedOoxmlResourcePolicy,
  type PullSessionResponse,
  type WorkerRendererDescriptors,
} from '@silurus/ooxml-core/worker';
import { BoundedRawPartCache } from '@silurus/ooxml-core/internal/bounded-raw-part-cache';
import { ProgressiveLayoutLifecycle } from '@silurus/ooxml-core/internal/progressive-layout-lifecycle';
import { engineLoad, throwIfAborted, type LoadCancellation } from '@silurus/ooxml-core/internal/abort';
import { ProgressiveLayoutObserverNotifier } from '@silurus/ooxml-core/internal/progressive-layout-observers';
import { pptxSlideFaceFamilies, type PptxFontDemandFacts } from './font-requests';
import {
  FontResolverBridge,
  normalizeFontOptions,
  optionFontSources,
  type FontSourceDescriptor,
  type FontSourceSession,
} from '@silurus/ooxml-core/internal/font-sources';
import {
  findPreflightMimeType,
  normalizePresentationBootstrap,
  normalizePresentationPreflight,
  normalizePresentationPreflightPrefix,
  PresentationPreflightBuilder,
  type PresentationPreflight,
} from './presentation-preflight';
import { PptxSlideRepository } from './slide-repository';
import { loadEmbeddedFonts } from './embedded-fonts';
import {
  isPptxSlidePullResponse,
  PptxSlidePullClient,
} from './slide-pull-client';
import type {
  PptxWorkerRequest,
  PptxWorkerResponse,
  PresentationBootstrap,
  RenderWorkerRequest,
  RenderWorkerResponse,
} from './worker-protocol';
import InlineWorker from './worker.ts?worker&inline';
import wasmAssetUrl from './wasm/pptx_parser_bg.wasm?url';
import { realmBaseUrl } from '@silurus/ooxml-core/internal/bundled-asset-url';
import { renderWorkerPoolKey, workerRecyclingPool, type WorkerLease } from '@silurus/ooxml-core/internal/worker-recycling';
import {
  collectPptxSlideElementContexts,
  findPptxElementBoundsByIds,
  hitTestPptxSlideContext,
  type PptxElementContextOptions,
  type PptxElementContext,
  type PptxElementBounds,
  type PptxSlidePoint,
} from './element-selection';
import { attachRenderExtents, RecentTableExtents, type TableExtents } from './table-hit-extents';
import type { TableCellTextColumns, TablePaintedExtent } from './renderer';
import { publishPptxLayout } from './presentation-layout-events';
import { yieldToHostTaskQueue } from './worker-task-scheduler';
import { deferred, type Deferred } from '@silurus/ooxml-core/internal/deferred';
import {
  prepareErrorPlaceholder,
  resolveErrorPlaceholderFor,
  wireErrorPlaceholder,
  type ErrorPlaceholderOption,
  type PartFailureLog,
  type WireErrorPlaceholder,
} from '@silurus/ooxml-core/internal/part-failures';
import {
  normalizeWirePptxPartFailure,
  pptxPartFailureLog,
  type PptxPartFailure,
} from './part-failures';
import type { findPptxPlacedElements, PptxPlacedElement } from './place-lookup';

/** Options for {@link PptxPresentation.load}. */
export type LoadOptions = CoreLoadOptions & {
  /**
   * Opt-in model source for presentation input that is not an OOXML package (a
   * `ModelSource<'pptx'>`). When its `claim()` accepts the raw bytes, it
   * opens them in the parser realm through its own module; otherwise the
   * ordinary OOXML path runs unchanged. A source for another format is a
   * `TypeError`. Omitting this option imports and runs nothing extra.
   */
  legacyPpt?: ModelSource<'pptx'>;
  /**
   * Opt-in model source for OpenDocument presentation input (a `ModelSource<'pptx'>`, such as the
   * one an OpenDocument companion package exports). It is asked after
   * `legacyPpt`; when its `claim()` accepts the raw bytes it opens them through its
   * own module, otherwise the ordinary OOXML path runs unchanged. A source for
   * another format is a `TypeError`. Omitting this option imports and runs
   * nothing extra.
   */
  odp?: ModelSource<'pptx'>;
  /**
   * 'main' (default): parse in a worker, render on the main thread (current
   * behaviour). 'worker': parse AND render inside the worker; use
   * {@link PptxPresentation.renderSlideToBitmap} and paint the returned
   * ImageBitmap via an `ImageBitmapRenderingContext`. Requires OffscreenCanvas.
   */
  mode?: 'main' | 'worker';
  /**
   * Resolve `load()` when the opening slide is paintable, then prepare the
   * remaining slides in the background. Mirrors DOCX progressive layout:
   * {@link PptxPresentation.layoutComplete} becomes false until the same
   * sequential preflight reaches the end, and
   * {@link PptxPresentation.waitUntilLayoutComplete} observes the final result.
   *
   * Unlike DOCX pagination, the PPTX bootstrap already knows the final slide
   * count and uniform dimensions. {@link PptxPresentation.slideCount} is
   * therefore final from first paint; only
   * {@link PptxPresentation.availableSlideCount} grows. This keeps a
   * ScrollViewer's extent and scrollbar stable while later slides prepare.
   */
  progressiveLayout?: boolean;
  /** Called as the sequential preflight commits slides. Observer failures are isolated. */
  onLayoutProgress?: (progress: Readonly<ProgressiveLayoutProgress>) => void;
  /** Called for each additional paintable prefix after `load()` resolves. Observer failures are isolated. */
  onLayoutPartial?: (progress: Readonly<ProgressiveLayoutPartial>) => void;
  /** Called exactly once when a successful {@link progressiveLayout} load has
   * completed its authoritative preflight, whether that happens before or
   * after `load()` resolves. A failure after an early publication is delivered
   * as the argument; a failure before the first publication rejects `load()`
   * directly and does not call this observer. Observer failures are isolated. */
  onLayoutComplete?: (error?: unknown) => void;
};

/** The message of the AbortError a caller's `signal` rejects `load()` with. */
const PPTX_LOAD_ABORTED = 'PPTX presentation load was aborted';

interface ProgressiveLoad {
  readonly onProgress?: LoadOptions['onLayoutProgress'];
  readonly onPartial?: LoadOptions['onLayoutPartial'];
  readonly onComplete?: LoadOptions['onLayoutComplete'];
  readonly firstPublication: Deferred<void>;
  published: boolean;
  deferred: boolean;
  settled: boolean;
}

/** Options for {@link PptxPresentation.renderSlideToBitmap}. */
export interface RenderSlideToBitmapOptions {
  /** Slide width in CSS pixels. Defaults to 960. */
  width?: number;
  /** Device pixel ratio. Defaults to window.devicePixelRatio (workers have none). */
  dpr?: number;
  /** Adaptive decoded-raster memory policy for this render pass. */
  imageResources?: ImageResourceOptions;
  /**
   * Skip the static media play-badge so a live overlay can draw its own
   * controls. Used internally by {@link PptxPresentation.presentSlide}.
   * @internal
   */
  skipMediaControls?: boolean;
  /** Translucent overlay drawn over the finished slide (hidden-slide dimming). */
  dim?: DimOptions;
  /**
   * IX6 — receives the slide's text-run geometry (the same stream `renderSlide`
   * emits in main mode). Stays main-thread (never crosses the wire); in worker
   * mode the proxy invokes it with the runs the worker shipped back beside the
   * bitmap, so a caller builds the selection / find overlay on the SAME code
   * path in both modes.
   */
  onTextRun?: TextRunCallback;
  /**
   * Replacement text for the "Slide N could not be displayed" placeholder of a
   * slide whose part failed to parse (see {@link PptxPresentation.partFailures}).
   * Static text, or a function of the failure evaluated on the main thread
   * (also in worker mode); only the resulting text crosses to the worker.
   * Ignored for a healthy slide.
   */
  errorPlaceholder?: ErrorPlaceholderOption<PptxPartFailure>;
}

/** Options for rendering a single slide onto a canvas. */
export interface RenderSlideOptions {
  /** Display width in CSS pixels. Defaults to canvas.offsetWidth or 960. */
  width?: number;
  /** Device pixel ratio. Defaults to window.devicePixelRatio or 1. */
  dpr?: number;
  /** Adaptive decoded-raster memory policy for this render pass. */
  imageResources?: ImageResourceOptions;
  /** Called for each rendered text segment. Used to build a transparent text selection overlay. */
  onTextRun?: TextRunCallback;
  /**
   * Skip drawing the play badge overlay on media elements. Used internally by
   * {@link PptxPresentation.presentSlide} so its interactive handle can draw
   * its own play/pause chrome without duplication.
   */
  skipMediaControls?: boolean;
  /** Translucent overlay drawn over the finished slide (hidden-slide dimming). */
  dim?: DimOptions;
  /** See {@link RenderSlideToBitmapOptions.errorPlaceholder}. */
  errorPlaceholder?: ErrorPlaceholderOption<PptxPartFailure>;
}

/** Options for {@link PptxPresentation.presentSlide}. */
export interface PresentSlideOptions extends Omit<RenderSlideOptions, 'skipMediaControls'> {
  /**
   * Called for embedded-media decode and playback failures that occur after
   * the presentation handle has been returned. Initial rendering and media
   * acquisition failures reject `presentSlide()` instead.
   */
  onError?: (error: Error) => void;
}

/**
 * Headless PPTX rendering engine.
 *
 * Parses `.pptx` archives in a background worker (WASM) but renders slides
 * synchronously on the main thread, so the canvas shares the document's
 * `FontFaceSet` — avoiding subtle wrap differences between system fallback
 * fonts and theme-declared webfonts (e.g. Nunito Sans).
 *
 * Construct via the static `load` factory. A single instance can drive any
 * number of canvases (scroll view, thumbnail grid, master-detail, etc.).
 *
 * @example
 * const pres = await PptxPresentation.load(buffer);
 * await pres.renderSlide(canvas, 0, { width: 960 });
 */

/** The parser WASM URL a PPTX worker is initialized with. Default: the asset
 *  emitted next to this bundle; `wasmUrl` overrides it (CDN / self-hosted
 *  copy). A relative URL resolves against the page's base URL, `<base href>`
 *  included, because the worker's own location is not that base. */
/** Module-scope parse-worker factory. A recycling pool keeps its factory for
 *  as long as the pool lives; a closure created inside load() would keep that
 *  first load's scope (and the document it built) reachable. */
function createParseWorker(): Worker {
  return new InlineWorker();
}

function pptxWasmUrl(override: string | URL | undefined): string {
  return new URL(override ?? wasmAssetUrl, realmBaseUrl()).href;
}
/** The class's non-publishing render and hit-test paths, registered by the
 * class itself (its static block) for the viewer functions below. */
interface PresentationViewerBridge {
  renderSlide(
    presentation: PptxPresentation, canvas: HTMLCanvasElement | OffscreenCanvas,
    slideIndex: number, opts: RenderSlideOptions,
  ): Promise<void>;
  renderSlideToBitmap(
    presentation: PptxPresentation, slideIndex: number, opts: RenderSlideToBitmapOptions,
  ): Promise<ImageBitmap>;
  presentSlide(
    presentation: PptxPresentation, canvas: HTMLCanvasElement, slideIndex: number, opts: ViewerPresentSlideOptions,
    isCurrent?: () => boolean,
  ): Promise<PresentationHandle>;
  slidesOf(presentation: PptxPresentation): readonly { readonly slideId?: number }[];
  findPlacedElements(
    presentation: PptxPresentation, slideIndex: number, shapeIds: readonly string[], find: typeof findPptxPlacedElements,
  ): Promise<PptxPlacedElement[]>;
  elementContextAt(
    presentation: PptxPresentation, slideIndex: number, point: PptxSlidePoint,
    options: PptxElementContextOptions, tableExtents: TableExtents | undefined,
  ): Promise<PptxElementContext | null>;
}

interface ViewerPresentSlideOptions extends PresentSlideOptions {
  onBaseCommitted?: (extents: TableExtents | undefined) => void;
}

let registeredViewerBridge: PresentationViewerBridge | undefined;

function viewerBridge(): PresentationViewerBridge {
  if (!registeredViewerBridge) throw new Error('PptxPresentation viewer bridge is not registered');
  return registeredViewerBridge;
}

export class PptxPresentation {
  static {
    registeredViewerBridge = {
      // A viewer render attaches its extents to the result it returns.
      renderSlide: (presentation, canvas, slideIndex, opts) =>
        presentation._renderSlide(canvas, slideIndex, opts, (extents) => attachRenderExtents(canvas, extents)),
      renderSlideToBitmap: (presentation, slideIndex, opts) =>
        presentation._renderSlideToBitmap(slideIndex, opts, (bitmap, extents) => attachRenderExtents(bitmap, extents)),
      presentSlide: (presentation, canvas, slideIndex, { onBaseCommitted, ...opts }, isCurrent) =>
        presentation._presentSlide(canvas, slideIndex, opts, false, isCurrent, onBaseCommitted),
      slidesOf: ({ _bootstrap, _preflight }) => _bootstrap?.slides ?? _preflight?.slides ?? [],
      findPlacedElements: (presentation, slideIndex, shapeIds, find) =>
        presentation._findPlacedElements(slideIndex, shapeIds, find),
      elementContextAt: (presentation, slideIndex, point, options, tableExtents) =>
        presentation._elementContextAt(slideIndex, point, options, tableExtents),
    };
  }

  private _regionalFormat = 'en-US';
  private _cjkFallback: CjkLang = 'jp';
  /** Validated `LoadOptions.fonts`; undefined without sources. */
  private _fonts: readonly FontSourceDescriptor[] | undefined;
  /** Slides come from this package's own parser, so their text colour chains
   * are fully resolved (issue #1989). A caller-supplied model source sets this
   * false and keeps the 0.89.7 theme or `defaultTextColor` fallback. */
  private _parsedTextChain = true;
  /** PowerPoint lone-tab wrapping applies to this package's parser input. */
  private _loneTabAtLeftStop = true;
  /** Row sizing for every table, set by the model-source loader from the
   *  option that claimed the input (RenderContext.tableRowHeightRule). */
  private _tableRowHeightRule: TableRowHeightRule | undefined;
  /** Text columns of table cells (RenderContext.tableCellTextColumns): the
   *  PPTX parser path lays cells out as one column; a model source keeps the
   *  authored columns. */
  private _tableCellTextColumns: TableCellTextColumns | undefined = 'single';
  /** Painted table extensions of recently displayed slides (hit testing). */
  private _tableHitExtentsStore?: RecentTableExtents;

  private get _tableHitExtents(): RecentTableExtents {
    return this._tableHitExtentsStore ??= new RecentTableExtents(HARD_MAX_PPTX_CACHED_SLIDES);
  }
  private _metrics: OoxmlResourceMetricsSession | null = null;
  private readonly _worker: Worker;
  /** Set when the worker came from a recycling pool; destroy() returns it. */
  private _workerLease: WorkerLease<Worker> | undefined;
  /** Set by destroy(): the worker may already serve another document. */
  private _workerReleased = false;
  private readonly _bridge: WorkerBridge<
    PptxWorkerResponse | RenderWorkerResponse | PullSessionResponse<ArrayBuffer, number>
  >;
  private _mode: 'main' | 'worker' = 'main';
  private _bootstrap: PresentationBootstrap | null = null;
  private _preflight: PresentationPreflight | null = null;
  /** Paintable prefix under progressiveLayout; final slideCount is bootstrap-owned. */
  private _availableSlideCount = 0;
  private readonly _layoutLifecycle = new ProgressiveLayoutLifecycle();
  private readonly _layoutObservers = new ProgressiveLayoutObserverNotifier();
  private _layoutCompletion: Promise<void> | null = null;
  private _parseRequestId: number | null = null;
  private _progressive: ProgressiveLoad | null = null;
  private _progressiveWatchdog: ReturnType<typeof setTimeout> | undefined;
  private _progressiveWatchdogMs: number | undefined;
  private readonly _layoutWaiters = new Set<() => void>();
  private _slides: PptxSlideRepository | null = null;
  private _slidePullClient: PptxSlidePullClient | null = null;
  /** First fatal package/model violation for this presentation generation. */
  private _resourceFailure: OoxmlResourceLimitError | null = null;
  /** Lazily-built `partName → slide index` map for internal hyperlink slide
   *  jumps (IX-nav). Cleared on {@link destroy}; built on first
   *  {@link getSlideIndexByPartName}/{@link resolveInternalTarget} from the
   *  common compact preflight in either render mode. */
  private _slidePartIndex: Map<string, number> | null = null;
  /** One bounded retained-byte owner shared by images and media. */
  private readonly _rawParts: BoundedRawPartCache;
  /** This deck's font-source session (`LoadOptions.fonts`) in
   *  `document.fonts` (main mode only — in worker mode the worker owns its own
   *  session and terminates with its FontFaceSet). Released in {@link destroy}
   *  so its faces do not leak into the shared FontFaceSet for the lifetime of
   *  the SPA (refcounted in core, so a face shared with another open deck
   *  survives until both go). */
  private _fontSources: FontSourceSession | null = null;
  /** The metafile text demand of {@link _fontSources} (core
   * `bindMetafileFontDemand`), bound with its served faces at each render. */
  private _metafileFontDemand: MetafileFontDemand | undefined;
  /** Symbol-code verdicts across this deck's main-mode renders, kept while
   * the realm's faces are unchanged (core createSymbolFaceOracleCache). */
  private _symbolFaces = createSymbolFaceOracleCache();
  /** Worker mode: runs this deck's `fontResolver` functions for the worker's
   *  font-source session (core `resolver-bridge-host.ts`); disposed in
   *  {@link destroy}, which aborts every in-flight resolver call. */
  private _fontResolverBridge: FontResolverBridge | null = null;
  /** Presence of the authored families demanded so far (main mode). */
  private _installedFamilies: import('./font-source-load.js').PptxInstalledFamilies | null = null;
  /** Authored-family presence per FontFaceSet (office-family-presence.ts). */
  private readonly _familyPresence = new Map<FontFaceSet, FamilyPresenceCache>();
  /** Route sentinels per FontFaceSet (core route-sentinels.ts):
   *  the symbol-font oracle of each render asks its painting context through
   *  them (core symbol-face.ts). Released in {@link destroy}. */
  private readonly _symbolSentinels = new Map<FontFaceSet, Promise<FontFace[] | null>>();
  /** Embedded Font parts registered into the main-thread FontFaceSet. */
  private _embeddedFontFaces: FontFace[] = [];
  private _embeddedFontAliases: ReadonlyMap<string, string> = new Map();
  private _embeddedFontAuthoredFamilies: ReadonlyMap<string, string> = new Map();
  private _destroyed = false;
  /** One stable closure per instance: the decoded-bitmap and SVG caches key on
   *  this identity to scope decodes per deck (so two open decks never swap
   *  images for a shared zip path like ppt/media/image1.png). Reusing the same
   *  reference across every render also lets those caches hit across slides. */
  private readonly _fetchImage = (path: string, mime: string): Promise<Blob> =>
    this.getImage(path, mime);
  private readonly _fetchMedia = (path: string): Promise<Blob> => this.getMedia(path);
  /** Opt-in OMML equation engine, injected once at {@link load}. Every
   *  `renderSlide` / `presentSlide` reuses it — equations render when present,
   *  and are skipped when omitted. */
  private _math: MathRenderer | undefined;
  private _threeD: ChartThreeDRenderer | undefined;
  private _regionMap: ChartRegionMapRenderer | undefined;
  private _chartEx: ChartExRenderer | undefined;
  private _tiff: TiffRenderer | undefined;

  private constructor(worker: Worker | WorkerLease<Worker>, mode: 'main' | 'worker', wasmUrlOverride?: string | URL, internalLimitScale = 1) {
    this._rawParts = BoundedRawPartCache.forPackage(internalLimitScale);
    const lease = 'release' in worker ? worker : undefined;
    this._workerLease = lease;
    this._worker = lease ? lease.worker : worker as Worker;
    this._mode = mode;
    this._bridge = new WorkerBridge<
      PptxWorkerResponse | RenderWorkerResponse | PullSessionResponse<ArrayBuffer, number>
    >(this._worker, {
      ...(lease ? { firstRequestId: lease.firstRequestId } : {}),
      // Every response carries an id (no `ready` handshake — the worker `await`s
      // its own init promise before each request, docx/xlsx pattern).
      correlate: (msg) =>
        'protocol' in msg && msg.protocol === PULL_SESSION_PROTOCOL
          ? msg.requestId
          : 'id' in msg
            ? msg.id
            : undefined,
      // Pull errors are correlated protocol values consumed by
      // BoundedPullSession; only ordinary worker errors reject here.
      toError: (msg) =>
        !('protocol' in msg) && msg.kind === 'error'
          ? deserializeWorkerError(msg)
          : undefined,
      onUnsolicited: (msg) => this._onWorkerLayoutPush(msg),
    });
    // A recycled worker was initialized with this same URL (it is part of the
    // pool key) and keeps its instantiated module.
    if (lease && !lease.fresh) return;
    this._bridge.post({ kind: 'init', wasmUrl: pptxWasmUrl(wasmUrlOverride) } satisfies PptxWorkerRequest);
  }

  private _assertResourceHealthy(): void {
    if (this._resourceFailure) throw this._resourceFailure;
  }

  private _rethrowWithResourceFailure(error: unknown): never {
    const typed = error instanceof OoxmlResourceLimitError
      ? error
      : parseResourceLimitError(error);
    if (typed) {
      this._resourceFailure ??= typed;
      throw this._resourceFailure;
    }
    throw error;
  }

  /** Parse a PPTX from URL or ArrayBuffer. */
  static load(
    source: string | ArrayBuffer,
    options: LoadOptions & LoadSignalOptions = {},
  ): Promise<PptxPresentation> {
    // Core engineLoad: without a signal this is the acquisition itself.
    return engineLoad(
      options,
      PPTX_LOAD_ABORTED,
      (opts, signal, cancellation) => PptxPresentation._acquire(source, opts, signal, cancellation),
      (pres) => pres._layoutObservers.releaseTerminal(),
    );
  }

  private static async _acquire(
    source: string | ArrayBuffer,
    rest: LoadOptions,
    signal: AbortSignal | undefined,
    cancellation?: LoadCancellation,
  ): Promise<PptxPresentation> {
    // Before anything else reads the options: the removed `useGoogleFonts` is
    // dropped (warned once per realm) and `fonts` is validated. Nothing below
    // reads `useGoogleFonts`.
    const opts: LoadOptions = { ...normalizeFontOptions(rest), regionalFormat: resolveRegionalFormat(rest.regionalFormat) };
    if (__OOXML_MODEL_SOURCES__ && (opts.legacyPpt !== undefined || opts.odp !== undefined)) {
      const { loadPptxModelSource } = await import('./internal/presentation-model-source.js');
      return loadPptxModelSource(
        source, opts, signal, cancellation,
        (buffer, unclaimed) => PptxPresentation._acquire(buffer, unclaimed, signal, cancellation),
      );
    }
    const cjkFallback = resolveCjkFallback(opts.cjkFallback);
    const resourceOptions = normalizeLoadResourceOptions(opts);
    const mode = opts.mode ?? 'main';
    // Main mode loads the font-source module after the preflight: import it
    // now, while the container resolves and the worker parses.
    if (mode === 'main' && opts.fonts) void import('./font-source-load.js').catch(() => undefined);
    const metrics = new OoxmlResourceMetricsSession({
      enabled: true,
      format: 'pptx',
      mode,
      policy: resourceOptions.policy,
      onMetrics: resourceOptions.onResourceMetrics,
      emitToConsole: resourceOptions.debug,
    });
    cancellation?.bind(metrics);
    try {
    if (mode === 'worker' && (typeof Worker === 'undefined' || typeof OffscreenCanvas === 'undefined')) {
      throw new Error("mode: 'worker' requires Worker and OffscreenCanvas support");
    }
    let buffer: ArrayBuffer;
    if (typeof source === 'string') {
      const res = await (signal ? fetch(source, { signal }) : fetch(source));
      if (!res.ok) throw new Error(`Failed to fetch: ${res.status} ${res.statusText}`);
      buffer = await res.arrayBuffer();
    } else {
      buffer = source;
    }
    throwIfAborted(signal, PPTX_LOAD_ABORTED);
    // Resolve the container on the main thread — before spinning up the worker.
    // A normal ZIP passes through unchanged; an Agile-encrypted CFB is decrypted
    // when `opts.password` is supplied ([MS-OFFCRYPTO]); a password-protected
    // file without a password, or a legacy-binary / unknown CFB, becomes a typed
    // OoxmlError (whose `instanceof` would not survive the worker boundary).
    buffer = toArrayBuffer(await resolveOoxmlContainer(buffer, opts.password));
    throwIfAborted(signal, PPTX_LOAD_ABORTED);
    metrics.setSourceBytes(buffer.byteLength);
    metrics.checkpoint('container ready');
    // The render worker is reachable only through this dynamic import, so
    // main-mode bundles never pull in its (renderer-bearing) chunk.
    // A destroyed presentation's worker of the same kind is reused when one
    // waits idle (core recycling-pool.ts); otherwise a worker is started. The
    // pool key carries the WASM URL the worker is initialized with.
    // Resolved once: the pool key and the URL a fresh worker is initialized
    // with must be the same string, even if the document base URL changes
    // while the worker module loads.
    const wasmUrl = pptxWasmUrl(opts.wasmUrl);
    const rendererDescriptors = mode === 'worker' ? workerRendererDescriptors(opts) : undefined;
    const workerPool = mode === 'worker'
      ? workerRecyclingPool(
        renderWorkerPoolKey('pptx', wasmUrl, rendererDescriptors),
        (await import('./render-worker-host')).createRenderWorker,
      )
      : workerRecyclingPool(`pptx:parse:${wasmUrl}`, createParseWorker);
    const worker = await workerPool.acquire(() => throwIfAborted(signal, PPTX_LOAD_ABORTED));
    let pres: PptxPresentation | undefined;
    try {
      const loading = new PptxPresentation(worker, mode, wasmUrl, resourceOptions.policy.internalLimitScale);
      pres = loading;
      // With a signal, onLayoutComplete waits for settleLoad's commit (#2674).
      if (signal) loading._layoutObservers.holdTerminal();
      // An abort tears the half-built presentation down at once: its pending
      // worker requests reject, and destroy() settles a progressive load's
      // first publication, so the awaits below end.
      cancellation?.add(() => loading.destroy());
      throwIfAborted(signal, PPTX_LOAD_ABORTED);
      pres._metrics = metrics;
      if (opts.math && mode === 'worker' && !rendererDescriptors?.math) {
        console.warn(
          "[ooxml] a custom math renderer cannot cross the worker boundary; equations will be skipped in mode: 'worker'. Use the math renderer from @silurus/ooxml/math.",
        );
      }
      if (opts.threeD && mode === 'worker' && !rendererDescriptors?.threeD) {
        console.warn(
          "[ooxml] a custom 3-D chart renderer cannot cross the worker boundary; charts use their 2-D family fallback in mode: 'worker'. Use the renderer from @silurus/ooxml/three-d.",
        );
      }
      pres._cjkFallback = cjkFallback;
      pres._regionalFormat = resolveRegionalFormat(opts.regionalFormat);
      pres._math = mode === 'worker' ? undefined : opts.math;
      pres._threeD = mode === 'worker' ? undefined : opts.threeD;
      if (opts.regionMap && mode === 'worker' && !rendererDescriptors?.regionMap) {
        console.warn(
          "[ooxml] a custom Region Map renderer cannot cross the worker boundary; geospatial charts use the unsupported-chart placeholder in mode: 'worker'. Use the renderer from @silurus/ooxml/region-map.",
        );
      }
      pres._regionMap = mode === 'worker' ? undefined : opts.regionMap;
      if (opts.chartEx && mode === 'worker' && !rendererDescriptors?.chartEx) {
        console.warn(
          "[ooxml] a custom ChartEx renderer cannot cross the worker boundary; ChartEx charts use the unsupported-chart placeholder in mode: 'worker'. Use the renderer from @silurus/ooxml/chart-ex.",
        );
      }
      pres._chartEx = mode === 'worker' ? undefined : opts.chartEx;
      if (opts.tiff && mode === 'worker' && !rendererDescriptors?.tiff) {
        console.warn(
          "[ooxml] a custom TIFF codec cannot cross the worker boundary; recognized TIFF images will use an unavailable-image placeholder in mode: 'worker'. Use the codec from @silurus/ooxml/tiff to display them.",
        );
      }
      pres._tiff = mode === 'worker' ? undefined : opts.tiff;
      const progressive = opts.progressiveLayout
        ? {
            onProgress: opts.onLayoutProgress,
            onPartial: opts.onLayoutPartial,
            onComplete: opts.onLayoutComplete,
            firstPublication: deferred<void>(),
            published: false,
            deferred: false,
            settled: false,
          } satisfies ProgressiveLoad
        : undefined;
      pres._fonts = optionFontSources(opts.fonts);
      await pres._parse(
        buffer,
        resourceOptions.policy,
        pres._fonts,
        opts.workerTimeoutMs,
        (usage) => metrics.observeUsage(usage),
        rendererDescriptors,
        progressive,
      );
      metrics.checkpoint('presentation preflight ready');
      if (mode === 'main' && opts.fonts && pres._preflight && !progressive) {
        await pres._ensureFontSources(
          pres._preflight.fontPreloadNames,
          pres._preflight.fontPreloadFacts,
          pres._preflight.fontPreloadDemand,
        );
      }
      // Only a completed load's worker may serve the next document.
      worker.markLoaded();
      metrics.succeed({ slides: pres.slideCount });
      return pres;
    } catch (error) {
      const rejectedPresentation = pres;
      // A load that failed does not offer its worker for reuse: whatever state
      // the failure left in it ends with it.
      worker.release(undefined);
      disposeRejectedLoad(worker.worker, rejectedPresentation ? () => rejectedPresentation.destroy() : undefined);
      throw error;
    }
    } catch (error) {
      metrics.fail(error);
      throw error;
    }
  }

  /**
   * Main mode: resolve, register and load the font-source faces one demand
   * (or progressive delta) needs into `document.fonts` before the slides it
   * covers are published. One owner covers ordinary, progressive and
   * selected-source Window load; the worker runs the same demand and session
   * in its own realm. The session and its CSS adapters load only when sources
   * are configured. A failed family or face (including a run-time limit
   * breach) only warns and keeps its host fallback.
   */
  private async _ensureFontSources(
    names: readonly (string | null)[],
    facts: PptxFontDemandFacts | undefined,
    scalars: FontPreloadDemand | undefined,
  ): Promise<void> {
    if (this._destroyed || !this._fonts?.length) return;
    const { FontSourceSession, PptxInstalledFamilies, metafileFontDemand, pptxFontDemand } = await import('./font-source-load.js');
    if (this._destroyed || !this._fonts) return;
    // Installed authored faces are probed before any source face of this
    // delta registers, and never demanded (PptxInstalledFamilies).
    this._installedFamilies ??= new PptxInstalledFamilies();
    const demand = await this._installedFamilies.exclude(
      pptxFontDemand(names, facts, scalars, this._embeddedFontAliases));
    if (this._destroyed || !this._fonts) return;
    this._fontSources ??= new FontSourceSession({ sources: this._fonts });
    this._metafileFontDemand = metafileFontDemand(this._fontSources);
    await this._fontSources.ensure(demand);
  }

  /** Worker mode: answer the render worker's `fontResolver` calls for the
   *  document about to be parsed (core `resolver-bridge-gate.ts`, which loads
   *  the host only for a document with a resolver): resolved through this
   *  realm's resolution cache and held until destroy. */
  private _attachFontResolverBridge(fonts: readonly FontSourceDescriptor[] | undefined): void {
    this._fontResolverBridge?.dispose();
    this._fontResolverBridge = new FontResolverBridge({
      post: (message, transfer) => (this._worker.postMessage as (value: unknown, transfer?: Transferable[]) => void)(message, transfer),
      sources: fonts,
    });
  }

  private async _parse(
    buffer: ArrayBuffer,
    resourcePolicy: NormalizedOoxmlResourcePolicy,
    fonts: readonly FontSourceDescriptor[] | undefined = undefined,
    timeoutMs?: number,
    onUsage?: (usage: import('@silurus/ooxml-core').OoxmlResourceUsageSnapshot) => void,
    renderers?: WorkerRendererDescriptors,
    progressive?: ProgressiveLoad,
  ): Promise<void> {
    // Every load path (ordinary and model-source loaders alike) parses here,
    // so the worker's `fontResolver` calls always find their main-side bridge.
    if (this._mode === 'worker') this._attachFontResolverBridge(fonts);
    if (progressive) {
      this._progressive = progressive;
      if (this._mode === 'worker') {
        await this._parseWorkerProgressively(
          buffer, resourcePolicy, fonts, timeoutMs, onUsage, renderers, progressive,
        );
      } else {
        await this._parseMainProgressively(
          buffer, resourcePolicy, fonts, timeoutMs, onUsage, progressive, !!fonts && !renderers,
        );
      }
      return;
    }
    const response = await this._bridge.request(
      (id) =>
        this._mode === 'worker'
          ? ({ kind: 'parse', id, buffer, resourcePolicy, ...(fonts ? { fonts } : {}), cjkFallback: this._cjkFallback, regionalFormat: this._regionalFormat, renderers } satisfies RenderWorkerRequest)
          : ({ kind: 'parse', id, buffer, resourcePolicy, cjkFallback: this._cjkFallback, regionalFormat: this._regionalFormat, ...(fonts && !renderers ? { collectFontDemand: fontDemandCollectorUrl() } : {}) } satisfies PptxWorkerRequest),
      [buffer],
      { timeoutMs },
    );
    if (this._mode === 'worker') {
      const ready = response as Extract<RenderWorkerResponse, { kind: 'presentationReady' }>;
      if (ready.usage) onUsage?.(ready.usage);
      this._preflight = normalizePresentationPreflight(
        (response as Extract<RenderWorkerResponse, { kind: 'presentationReady' }>).preflight,
      );
      this._bootstrap = this._preflight;
      this._admitPartFailures(ready.partFailures, this._preflight.slideCount);
      this._availableSlideCount = this._preflight.slideCount;
      return;
    }

    const bootstrap = normalizePresentationBootstrap(
      (response as Extract<PptxWorkerResponse, { kind: 'presentationOpened' }>).bootstrap,
    );
    this._bootstrap = bootstrap;
    // Font extraction is independent of the retained slide cursor, so start it
    // from bootstrap metadata while the worker preflights the slide sequence.
    // Rendering still awaits `_parse`, which does not return until both finish.
    const embeddedFontLoad = loadEmbeddedFonts(
      bootstrap.embeddedFonts,
      (path) => this.getFontBytes(path),
      resourcePolicy.internalLimitScale,
    ).then((loaded) => {
      if (this._destroyed) unregisterEmbeddedFonts(loaded.faces);
      else {
        this._embeddedFontFaces = loaded.faces;
        this._embeddedFontAliases = loaded.aliases;
        this._embeddedFontAuthoredFamilies = loaded.authoredFamilies;
      }
    });
    // Preflight can outlast a font failure. Observe it immediately while keeping
    // the original rejection for the authoritative await below.
    void embeddedFontLoad.catch(() => undefined);
    this._slidePullClient = new PptxSlidePullClient({
      slideCount: bootstrap.slideCount,
      transport: this._bridge.transport(isPptxSlidePullResponse),
      open: async (slideIndex, identity, operationTimeoutMs) => {
        await this._bridge.request(
          (id) => ({
            kind: 'openSlideSession',
            id,
            slideIndex,
            ...identity,
          }) satisfies PptxWorkerRequest,
          undefined,
          { timeoutMs: operationTimeoutMs },
        );
      },
      onUsage,
    });

    // Preflight deliberately drains one transferred unit at a time without
    // decoding it in Window. The worker prepares compact facts from the same
    // unit and publishes them only when this consumer ACKs it.
    // The opening slide is the exception: its unit is already here, so the
    // window decodes it and the repository below starts with it. Its first
    // render then needs no second pull (a parse and a transfer in the worker)
    // after the fonts are ready.
    let openingSlide: Slide | undefined;
    let finished: Extract<PptxWorkerResponse, { kind: 'presentationPreflightReady' }>;
    try {
      for (let slideIndex = 0; slideIndex < bootstrap.slideCount; slideIndex += 1) {
        const slide = await this._slidePullClient.load(slideIndex, slideIndex === 0, timeoutMs);
        if (slideIndex === 0) openingSlide = slide;
      }
      finished = await this._bridge.request(
        (id) => ({ kind: 'finishPresentationPreflight', id }) satisfies PptxWorkerRequest,
        undefined,
        { timeoutMs },
      ) as Extract<PptxWorkerResponse, { kind: 'presentationPreflightReady' }>;
      await embeddedFontLoad;
    } catch (error) {
      void embeddedFontLoad.catch(() => undefined);
      throw error;
    }
    this._preflight = normalizePresentationPreflight(
      (finished as Extract<PptxWorkerResponse, { kind: 'presentationPreflightReady' }>).preflight,
    );
    this._admitPartFailures(finished.partFailures, this._preflight.slideCount);
    this._availableSlideCount = this._preflight.slideCount;
    this._slides = new PptxSlideRepository({
      slideCount: this._preflight.slideCount,
      maxCachedSlides: scaleInternalLimit(HARD_MAX_PPTX_CACHED_SLIDES, resourcePolicy.internalLimitScale),
      maxCachedStructuralBytes: scaleInternalLimit(HARD_MAX_PPTX_CACHED_SLIDE_PROJECTION_BYTES, resourcePolicy.internalLimitScale),
      loadSlide: async (slideIndex) => {
        if (slideIndex === 0 && openingSlide) {
          const slide = openingSlide;
          openingSlide = undefined;
          return this._preloadChartRenderer(slide);
        }
        const slide = await this._slidePullClient?.load(slideIndex, true, timeoutMs);
        if (!slide) throw new Error('PPTX slide pull client is unavailable');
        return this._preloadChartRenderer(slide);
      },
    });
    // Admitted now, under the repository's own ceilings like any loaded slide
    // (a slide over them is not retained and is pulled again when rendered),
    // so the decoded slide is never held outside that bounded cache.
    if (openingSlide) void this._slides.withSlide(0, () => undefined).catch(() => undefined);
  }

  private async _parseMainProgressively(
    buffer: ArrayBuffer,
    resourcePolicy: NormalizedOoxmlResourcePolicy,
    fonts: readonly FontSourceDescriptor[] | undefined,
    timeoutMs: number | undefined,
    onUsage: ((usage: import('@silurus/ooxml-core').OoxmlResourceUsageSnapshot) => void) | undefined,
    progressive: ProgressiveLoad,
    collectFontDemand = !!fonts,
  ): Promise<void> {
    const response = await this._bridge.request(
      // The region is inert on this path — a progressive main-mode load builds
      // its preflight in Window (below) rather than in the worker — but the
      // request carries it so no parse can reach the worker without it.
      (id) => ({
        kind: 'parse', id, buffer, resourcePolicy, cjkFallback: this._cjkFallback, regionalFormat: this._regionalFormat,
        progressiveLayout: true,
      }) satisfies PptxWorkerRequest,
      [buffer],
      { timeoutMs },
    );
    const bootstrap = normalizePresentationBootstrap(
      (response as Extract<PptxWorkerResponse, { kind: 'presentationOpened' }>).bootstrap,
    );
    this._bootstrap = bootstrap;
    const embeddedFontLoad = loadEmbeddedFonts(
      bootstrap.embeddedFonts,
      (path) => this.getFontBytes(path),
      resourcePolicy.internalLimitScale,
    ).then((loaded) => {
      if (this._destroyed) unregisterEmbeddedFonts(loaded.faces);
      else {
        this._embeddedFontFaces = loaded.faces;
        this._embeddedFontAliases = loaded.aliases;
        this._embeddedFontAuthoredFamilies = loaded.authoredFamilies;
      }
    });
    // Preflight can outlast a font failure. Observe it immediately while keeping
    // the original rejection for the authoritative await below.
    void embeddedFontLoad.catch(() => undefined);
    this._slidePullClient = this._createSlidePullClient(bootstrap.slideCount, timeoutMs, onUsage, resourcePolicy.internalLimitScale);
    this._slides = new PptxSlideRepository({
      slideCount: bootstrap.slideCount,
      maxCachedSlides: scaleInternalLimit(HARD_MAX_PPTX_CACHED_SLIDES, resourcePolicy.internalLimitScale),
      maxCachedStructuralBytes: scaleInternalLimit(HARD_MAX_PPTX_CACHED_SLIDE_PROJECTION_BYTES, resourcePolicy.internalLimitScale),
      loadSlide: async (slideIndex) => {
        const slide = await this._slidePullClient?.load(slideIndex, true, timeoutMs);
        if (!slide) throw new Error('PPTX slide pull client is unavailable');
        return this._preloadChartRenderer(slide);
      },
    });
    const builder = new PresentationPreflightBuilder(bootstrap, { internalLimitScale: resourcePolicy.internalLimitScale, cjkFallback: this._cjkFallback, collectFontDemand: collectFontDemand ? await loadFontDemandCollector(true, this._regionalFormat) : undefined });
    const ensureFonts = async (): Promise<void> => {
      await embeddedFontLoad;
      if (!fonts) return;
      await this._ensureFontSources(
        builder.currentFontPreloadNames,
        builder.currentFontPreloadFacts,
        builder.currentFontPreloadDemandDelta,
      );
    };
    const full = (async () => {
      for (let slideIndex = 0; slideIndex < bootstrap.slideCount; slideIndex += 1) {
        await this._slides!.withSlide(slideIndex, (slide) => {
          builder.addSlide(slide);
        });
        await ensureFonts();
        const failure = builder.latestPartFailure;
        if (failure && !progressive.settled) this._partFailureLog.add(failure);
        this._applyProgressivePrefix(builder.snapshot(), progressive);
        if (slideIndex === 0 && progressive.deferred) {
          // Match the worker-mode acknowledgement gate: once the opening slide
          // is publishable, let load() continuations enqueue its paint/resource
          // work before preflight starts pulling the next slide.
          await yieldToHostTaskQueue();
        }
      }
      await embeddedFontLoad;
      this._finishProgressiveLayout(builder.finish(), progressive);
    })();
    this._layoutCompletion = full.then(
      () => undefined,
      (error) => this._failProgressiveLayout(error, progressive),
    );
    await progressive.firstPublication.promise;
  }

  private async _parseWorkerProgressively(
    buffer: ArrayBuffer,
    resourcePolicy: NormalizedOoxmlResourcePolicy,
    fonts: readonly FontSourceDescriptor[] | undefined,
    timeoutMs: number | undefined,
    onUsage: ((usage: import('@silurus/ooxml-core').OoxmlResourceUsageSnapshot) => void) | undefined,
    renderers: WorkerRendererDescriptors | undefined,
    progressive: ProgressiveLoad,
  ): Promise<void> {
    this._progressiveWatchdogMs = timeoutMs;
    const parsed = this._bridge.request(
      (id) => {
        this._parseRequestId = id;
        return {
          kind: 'parse', id, buffer, resourcePolicy, ...(fonts ? { fonts } : {}), cjkFallback: this._cjkFallback, regionalFormat: this._regionalFormat, renderers,
          progressiveLayout: true,
        } satisfies RenderWorkerRequest;
      },
      [buffer],
      // Healthy progressive work may exceed this interval while continuing to
      // publish slides. Measure silence between publications instead of using
      // an absolute deadline for the authoritative final response.
      { timeoutMs: false },
    );
    this._rearmProgressiveWatchdog();
    this._layoutCompletion = parsed.then(
      (response) => {
        this._parseRequestId = null;
        const ready = response as Extract<RenderWorkerResponse, { kind: 'presentationReady' }>;
        if (ready.usage) onUsage?.(ready.usage);
        const preflight = normalizePresentationPreflight(ready.preflight);
        if (!progressive.settled && !this._destroyed) this._admitPartFailures(ready.partFailures, preflight.slideCount);
        this._finishProgressiveLayout(preflight, progressive);
      },
      (error) => {
        this._parseRequestId = null;
        this._failProgressiveLayout(error, progressive);
      },
    );
    await progressive.firstPublication.promise;
  }

  private _createSlidePullClient(
    slideCount: number,
    timeoutMs: number | undefined,
    onUsage: ((usage: import('@silurus/ooxml-core').OoxmlResourceUsageSnapshot) => void) | undefined,
    internalLimitScale: number,
  ): PptxSlidePullClient {
    return new PptxSlidePullClient({
      slideCount,
      internalLimitScale,
      transport: this._bridge.transport(isPptxSlidePullResponse),
      open: async (slideIndex, identity, operationTimeoutMs) => {
        await this._bridge.request(
          (id) => ({
            kind: 'openSlideSession', id, slideIndex, ...identity,
          }) satisfies PptxWorkerRequest,
          undefined,
          { timeoutMs: operationTimeoutMs ?? timeoutMs },
        );
      },
      onUsage,
    });
  }

  private _onWorkerLayoutPush(
    response: PptxWorkerResponse | RenderWorkerResponse | PullSessionResponse<ArrayBuffer, number>,
  ): void {
    if (this._fontResolverBridge?.accept(response)) return;
    if (respondToWorkerSvgDecodeRequest(
      (message, transfer) => {
        // A decode that finishes after destroy() must not reach the worker's
        // next owner; throwing makes the responder close the bitmap locally.
        if (this._workerReleased) throw new Error('Worker released');
        (this._worker.postMessage as (value: unknown, transfer?: Transferable[]) => void)(message, transfer);
      },
      response,
    )) return;
    if (
      !('kind' in response) ||
      response.kind !== 'presentationLayoutPartial' ||
      response.forId !== this._parseRequestId ||
      !this._progressive
    ) return;
    // Part-failure observers run synchronously and may destroy or reload.
    const progressive = this._progressive;
    try {
      this._rearmProgressiveWatchdog();
      if (response.usage) this._metrics?.observeUsage(response.usage);
      if (response.bootstrap) this._bootstrap = normalizePresentationBootstrap(response.bootstrap);
      const bootstrap = this._bootstrap;
      if (!bootstrap) throw new Error('PPTX progressive worker published before bootstrap');
      const prior = this._preflight?.slides ?? [];
      if (response.availableSlides !== prior.length + 1 || response.slide.index !== prior.length) {
        throw new Error('PPTX progressive worker published a non-sequential slide');
      }
      if (response.partFailure !== undefined) {
        const failure = normalizeWirePptxPartFailure(response.partFailure, bootstrap.slideCount);
        if (failure.slideIndex !== response.slide.index) {
          throw new Error('PPTX progressive worker published a failure for another slide');
        }
        this._partFailureLog.add(failure);
        if (this._destroyed || this._progressive !== progressive) return;
      }
      this._applyProgressivePrefix(
        normalizePresentationPreflightPrefix({
          ...bootstrap,
          slides: [...prior, response.slide],
          fontPreloadNames: response.fontPreloadNames,
        }),
        progressive,
      );
      // Acknowledge only after Window crosses a task boundary. load() promise
      // continuations can enqueue the opening-slide render first; Worker message
      // ordering then handles that request before this ACK releases preflight of
      // the next slide.
      void yieldToHostTaskQueue().then(() => {
        if (this._destroyed || this._parseRequestId !== response.forId) return;
        this._bridge.post({
          kind: 'continuePresentationPreflight',
          forId: response.forId,
          availableSlides: response.availableSlides,
        } satisfies RenderWorkerRequest);
      }).catch((error) => {
        if (this._destroyed || this._parseRequestId !== response.forId || !this._progressive) return;
        this._failProgressiveLayout(error, this._progressive);
        this._bridge.terminate();
      });
    } catch (error) {
      if (this._destroyed || this._progressive !== progressive) return;
      this._failProgressiveLayout(error, progressive);
      // The worker is blocked on this publication's acknowledgement. A
      // malformed prefix cannot be acknowledged safely, so terminate the
      // bridge to reject the pending parse request and settle `_layoutCompletion`.
      this._bridge.terminate();
    }
  }

  private _applyProgressivePrefix(
    prefix: PresentationPreflight,
    progressive: ProgressiveLoad,
  ): void {
    if (progressive.settled || this._destroyed) return;
    this._preflight = prefix;
    this._availableSlideCount = prefix.slides.length;
    if (!progressive.published && prefix.slides.length === prefix.slideCount) {
      // Nothing remains deferred. Keep the prefix internal until the
      // authoritative finish path publishes one complete snapshot; callers of
      // load() must not observe a provisional lifecycle for a one-slide deck.
      progressive.published = true;
      progressive.deferred = false;
      return;
    }
    this._layoutLifecycle.begin();
    this._wakeLayoutWaiters();
    this._layoutObservers.notify(
      'onLayoutProgress', progressive.onProgress, { committedUnits: this._availableSlideCount },
    );
    publishPptxLayout(this, {
      availableSlides: this._availableSlideCount,
      slideCount: this.slideCount,
      exact: false,
      complete: false,
    });
    if (!progressive.published) {
      progressive.published = true;
      progressive.deferred = prefix.slides.length < prefix.slideCount;
      progressive.firstPublication.resolve();
      return;
    }
    this._layoutObservers.notify('onLayoutPartial', progressive.onPartial, {
      availableUnits: this._availableSlideCount,
      totalUnits: this.slideCount,
      exact: false,
    });
  }

  private _finishProgressiveLayout(
    preflight: PresentationPreflight,
    progressive: ProgressiveLoad,
  ): void {
    if (progressive.settled || this._destroyed) return;
    progressive.settled = true;
    this._clearProgressiveWatchdog();
    this._preflight = preflight;
    this._bootstrap ??= preflight;
    this._availableSlideCount = preflight.slideCount;
    this._layoutLifecycle.succeed();
    this._wakeLayoutWaiters();
    progressive.firstPublication.resolve();
    publishPptxLayout(this, {
      availableSlides: this._availableSlideCount,
      slideCount: this.slideCount,
      exact: true,
      complete: true,
    });
    this._layoutObservers.notifyTerminal('onLayoutComplete', progressive.onComplete);
  }

  private _failProgressiveLayout(error: unknown, progressive: ProgressiveLoad): void {
    if (progressive.settled) return;
    progressive.settled = true;
    this._clearProgressiveWatchdog();
    if (this._destroyed) return;
    // `published` also becomes true for a complete one-slide prefix retained
    // internally until the authoritative response. Only `deferred` means
    // `load()` was actually released and the error must use the callback path.
    if (!progressive.deferred) {
      progressive.firstPublication.reject(error);
      return;
    }
    const layoutError = this._layoutLifecycle.fail(error);
    this._wakeLayoutWaiters();
    publishPptxLayout(this, {
      availableSlides: this._availableSlideCount,
      slideCount: this.slideCount,
      exact: false,
      complete: false,
      error: layoutError,
    });
    this._layoutObservers.notifyTerminal('onLayoutComplete', progressive.onComplete, layoutError);
  }

  private _wakeLayoutWaiters(): void {
    for (const resolve of this._layoutWaiters) resolve();
    this._layoutWaiters.clear();
  }

  private _rearmProgressiveWatchdog(): void {
    if (this._progressiveWatchdogMs === undefined) return;
    clearTimeout(this._progressiveWatchdog);
    this._progressiveWatchdog = setTimeout(() => {
      const progressive = this._progressive;
      const silenceMs = this._progressiveWatchdogMs;
      if (!progressive || progressive.settled || silenceMs === undefined || this._destroyed) return;
      const error = new Error(`worker layout produced no progress for ${silenceMs}ms`);
      this._failProgressiveLayout(error, progressive);
      this._bridge.terminate();
    }, this._progressiveWatchdogMs);
  }

  private _clearProgressiveWatchdog(): void {
    clearTimeout(this._progressiveWatchdog);
    this._progressiveWatchdog = undefined;
    this._progressiveWatchdogMs = undefined;
  }

  private async _waitForSlide(slideIndex: number): Promise<void> {
    while (
      !this._destroyed &&
      slideIndex >= this._availableSlideCount &&
      !this._layoutLifecycle.settled
    ) {
      await new Promise<void>((resolve) => this._layoutWaiters.add(resolve));
    }
    if (slideIndex >= this._availableSlideCount) await this.waitUntilLayoutComplete();
  }

  private _assertSlideIndex(slideIndex: number): void {
    if (!Number.isInteger(slideIndex) || slideIndex < 0 || slideIndex >= this.slideCount) {
      throw new Error(`Slide index ${slideIndex} out of range (count: ${this.slideCount})`);
    }
  }

  /** Total number of slides in the loaded presentation. */
  get slideCount(): number { return this._bootstrap?.slideCount ?? this._preflight?.slideCount ?? 0; }

  /** Slides whose compact facts and full model can currently be painted. */
  get availableSlideCount(): number { return this._availableSlideCount; }

  /**
   * Slides whose part failed to parse (#1974), ascending by index. Each such
   * slide renders a "could not be displayed" placeholder; the rest of the deck
   * is unaffected. Complete once `load()` resolves, or — with
   * `progressiveLayout` — for every slide below {@link availableSlideCount},
   * and for the whole deck after `waitUntilLayoutComplete()`. Never routed to
   * `onError`.
   */
  get partFailures(): readonly PptxPartFailure[] {
    return this._partFailureLog.list;
  }

  private get _partFailureLog(): PartFailureLog<PptxPartFailure> {
    return pptxPartFailureLog(this);
  }

  /** A main-thread paint will need the lazily loaded chart renderer for a
   * slide with a chart: start loading it as the slide arrives (core
   * classic-chart-runtime). A render worker carries the renderer inlined. */
  private _preloadChartRenderer(slide: Slide): Slide {
    if (this._mode === 'main' && slideHasClassicCharts(slide)) preloadClassicChartRenderer();
    return slide;
  }

  /** Admit worker-reported failures. Always before the slides they describe
   * become available. */
  private _admitPartFailures(entries: unknown, slideCount: number): void {
    if (entries === undefined) return;
    if (!Array.isArray(entries)) throw new Error('PPTX worker returned invalid part failures');
    for (const entry of entries) this._partFailureLog.add(normalizeWirePptxPartFailure(entry, slideCount));
  }

  /** Resolve `errorPlaceholder` for one slide on the main thread. `undefined`
   * = built-in text (absent option, healthy slide, or nothing returned). */
  private _errorPlaceholderText(
    slideIndex: number,
    option: ErrorPlaceholderOption<PptxPartFailure> | undefined,
  ): WireErrorPlaceholder | undefined {
    const prepared = prepareErrorPlaceholder<PptxPartFailure>(option);
    if (prepared.kind === 'none') return undefined;
    const failure = this._partFailureLog.get(slideIndex);
    if (!failure) return undefined;
    const resolved = resolveErrorPlaceholderFor(prepared, failure);
    return resolved === null ? undefined : wireErrorPlaceholder(resolved);
  }

  /** True only when every slide is paintable; remains false after background failure. */
  get layoutComplete(): boolean { return this._layoutLifecycle.complete; }

  /** Wait until all slides are paintable; rethrows a post-load background failure. */
  async waitUntilLayoutComplete(): Promise<void> {
    if (this._layoutCompletion) await this._layoutCompletion;
    this._layoutLifecycle.throwIfFailed();
  }

  /** Slide width in EMU. */
  get slideWidth(): number { return this._bootstrap?.slideWidth ?? this._preflight?.slideWidth ?? 0; }

  /** Slide height in EMU. */
  get slideHeight(): number { return this._bootstrap?.slideHeight ?? this._preflight?.slideHeight ?? 0; }

  /** The render mode this engine was loaded with ('main' | 'worker'). A fact for
   *  integrators and the scroll viewer: an injected engine's mode decides whether
   *  slides render via renderSlide (main) or renderSlideToBitmap (worker) — no
   *  probing (design §11: no silent mis-pathing). */
  get mode(): 'main' | 'worker' {
    return this._mode;
  }

  /**
   * Speaker-notes text for a slide (`ppt/notesSlides/notesSlideN.xml`,
   * ECMA-376 §13.3.5 — Notes Slide). Returns the notes-body text as a single
   * string (paragraphs joined with `\n`), or `null` when the slide has no
   * notes part. This is a synchronous lookup. During progressive loading its
   * answer is authoritative only for `slideIndex < availableSlideCount`; await
   * {@link waitUntilLayoutComplete} before scanning the whole deck.
   *
   * `slideIndex` is 0-based. Unlike navigation methods it is *not* clamped:
   * an out-of-range or non-integer index returns `null` rather than the notes
   * of the nearest slide (so a tool iterating by index gets an honest "no
   * notes" instead of a duplicated neighbour).
   *
   * @example
   * const pres = await PptxPresentation.load(buffer);
   * for (let i = 0; i < pres.slideCount; i++) {
   *   const notes = pres.getNotes(i);
   *   if (notes) console.log(`Slide ${i + 1} notes:`, notes);
   * }
   */
  getNotes(slideIndex: number): string | null {
    return Number.isInteger(slideIndex)
      ? (this._preflight?.slides[slideIndex]?.notes ?? null)
      : null;
  }

  /** Read-only slide comments in authored order. Classic and modern comments
   * share this compact mode-independent projection; modern replies remain
   * nested under their root. Use it for fully custom UI, or opt into the
   * ScrollViewer's marker-and-card view. Returns `[]` for an invalid or
   * comment-free slide. During progressive loading, `[]` for an unavailable
   * slide means "not known yet"; inspect only `slideIndex < availableSlideCount`
   * or await {@link waitUntilLayoutComplete} before a whole-deck scan. */
  getComments(slideIndex: number): readonly Readonly<PptxComment>[] {
    return Number.isInteger(slideIndex)
      ? (this._preflight?.slides[slideIndex]?.comments ?? [])
      : [];
  }

  /**
   * Whether the slide at `slideIndex` (0-based, absolute) is marked hidden
   * (`<p:sld show="0">`, ECMA-376 §19.3.1.38). Like {@link getNotes} the index
   * is NOT clamped — out-of-range / non-integer ⇒ `false`. This is a *fact*
   * about the model; deciding what to do with a hidden slide (skip / dim) is the
   * caller's policy (see {@link PptxViewer}'s `hiddenSlideMode` modes). During
   * progressive loading this fact is authoritative only below
   * {@link availableSlideCount}; await completion before scanning every slide.
   */
  isHidden(slideIndex: number): boolean {
    return Number.isInteger(slideIndex)
      ? (this._preflight?.slides[slideIndex]?.hidden ?? false)
      : false;
  }

  /** The compact preflight's per-slide `partName` array (`sldIdLst` order). */
  private _partNames(): SlidePartNames {
    return (this._bootstrap?.slides ?? this._preflight?.slides ?? [])
      .map((slide) => slide.partName);
  }

  /** Lazily build (and cache) the `partName → index` map. Nulled by
   *  {@link destroy} so a reused reference never serves a stale deck's indices. */
  private _partIndex(): Map<string, number> {
    if (!this._slidePartIndex) this._slidePartIndex = buildSlidePartIndex(this._partNames());
    return this._slidePartIndex;
  }

  /**
   * Resolve a slide's OPC part name (e.g. `ppt/slides/slide3.xml`) to its
   * 0-based index in `sldIdLst` order, or `undefined` when no slide has that
   * part name. This is the map an internal hyperlink slide jump
   * (`<a:hlinkClick action="ppaction://hlinksldjump" r:id>`, ECMA-376
   * §21.1.2.3.5) resolves against: the click's rel Target names a slide part, and
   * this turns it into the index a viewer can navigate to. Works in both `main`
   * and `worker` mode through the same compact preflight contract.
   */
  getSlideIndexByPartName(partName: string): number | undefined {
    return this._partIndex().get(partName);
  }

  /**
   * Resolve an internal hyperlink target string to a 0-based slide index, or
   * `undefined` when it names no reachable slide. Handles both
   * `<a:hlinkClick @action>` classes (§21.1.2.3.5):
   *
   *   - a **relative** show jump — `ppaction://hlinkshowjump?jump=firstslide |
   *     lastslide | nextslide | previousslide` — resolved arithmetically from
   *     `currentIndex` (clamped at the deck ends);
   *   - a **specific** slide-part jump — `ppaction://hlinksldjump`, whose
   *     resolved target is a slide-rel part name like `../slides/slide3.xml` —
   *     resolved through {@link getSlideIndexByPartName}.
   *
   * `ref` is the internal reference a `HyperlinkTarget` of kind `'internal'`
   * carries: the raw `ppaction://…` action string for a relative jump, or the
   * resolved slide-part target string for a specific jump. A viewer's
   * `onHyperlinkClick` default calls this with `ref` and the current slide, then
   * navigates to the returned index.
   *
   * @param ref          the internal action/target string.
   * @param currentIndex the 0-based slide the jump is relative to (default 0).
   */
  resolveInternalTarget(ref: string, currentIndex = 0): number | undefined {
    return resolveInternalSlideTarget(ref, this._partIndex(), currentIndex);
  }

  private async _installedFamiliesFor(
    families: readonly string[],
    fontSet: FontFaceSet | null,
    /** The document that owns `fontSet` when the canvas belongs to one; the
     * presence probe draws on a canvas of that document. */
    ownerDocument: Document | null,
  ): Promise<string[]> {
    if (this._destroyed) throw new Error('Presentation destroyed');
    if (!fontSet) return [];
    let sentinels = this._symbolSentinels.get(fontSet);
    if (!sentinels) {
      sentinels = loadNativeRouteSentinels(fontSet).catch(() => null);
      this._symbolSentinels.set(fontSet, sentinels);
    }
    await sentinels;
    if (this._destroyed) throw new Error('Presentation destroyed');
    let cache = this._familyPresence.get(fontSet);
    if (!cache) {
      cache = new Map();
      this._familyPresence.set(fontSet, cache);
    }
    const installed = await installedOfficeFamilies(cache, families,
      (fresh) => probeFontFamilyPresence(fresh, fontSet, ownerDocument), fontSet);
    if (this._destroyed) throw new Error('Presentation destroyed');
    return installed;
  }

  /** Render a slide onto the given canvas. */
  async renderSlide(
    canvas: HTMLCanvasElement | OffscreenCanvas,
    slideIndex: number,
    opts: RenderSlideOptions = {},
  ): Promise<void> {
    const generation = this._tableHitExtents.generation;
    // A direct render's table extents go to the bounded direct hit-test
    // cache only (table-hit-extents.ts).
    await this._renderSlide(canvas, slideIndex, opts,
      (extents) => this._tableHitExtents.commit(slideIndex, extents, generation));
  }

  /** renderSlide without publishing: `onExtents` receives the table extents
   * of a completed paint (not one a newer render of the canvas superseded)
   * before the call resolves. The public call publishes them; viewer renders
   * (viewerRenders) attach them to the canvas they commit instead. */
  private async _renderSlide(
    canvas: HTMLCanvasElement | OffscreenCanvas,
    slideIndex: number,
    opts: RenderSlideOptions,
    onExtents?: (extents: TableExtents) => void,
    isCurrent?: () => boolean,
  ): Promise<void> {
    this._assertResourceHealthy();
    try {
      if (this._mode === 'worker') {
        throw new Error(
          "renderSlide(canvas) is unavailable in mode: 'worker'; use renderSlideToBitmap() and paint it via an ImageBitmapRenderingContext",
        );
      }
      this._assertSlideIndex(slideIndex);
      const ownsCanvas = isCurrent ?? claimPptxRenderTarget(canvas);
      await this._waitForSlide(slideIndex);
      const extents = await this._paintSlide(canvas, slideIndex, opts, ownsCanvas);
      if (extents && ownsCanvas()) onExtents?.(extents);
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  /** Main-mode paint. Returns the painted table extents when the paint
   * completed, null when a newer render of the canvas superseded it. */
  private async _paintSlide(
    canvas: HTMLCanvasElement | OffscreenCanvas,
    slideIndex: number,
    opts: RenderSlideOptions,
    isCurrent = claimPptxRenderTarget(canvas),
  ): Promise<TableExtents | null> {
    {
      if (this._destroyed) throw new Error('Presentation destroyed');
      if (!isCurrent()) return null;
      const extents = new Map<number, TablePaintedExtent>();
      let completed = false;
      const compact = this._preflight;
      const repository = this._slides;
      if (!compact || !repository) throw new Error('Presentation not loaded');
      const errorPlaceholderText = this._errorPlaceholderText(slideIndex, opts.errorPlaceholder);
      const dpr = opts.dpr ?? defaultDpr();
      const width = opts.width ?? ((isHTMLCanvas(canvas) ? canvas.offsetWidth : 0) || 960);
      const families = await repository.withSlide(slideIndex, (slide) =>
        pptxSlideFaceFamilies(slide, compact.majorFont, compact.minorFont));
      if (this._destroyed) throw new Error('Presentation destroyed');
      if (!isCurrent()) return null;
      const ownerDocument = isHTMLCanvas(canvas)
        ? canvas.ownerDocument
        : (typeof document !== 'undefined' ? document : null);
      const fontSet = ownerDocument?.fonts ?? null;
      const officeInstalledFamilies = await this._installedFamiliesFor(families, fontSet, ownerDocument);
      if (!isCurrent()) return null;
      await repository.withSlide(slideIndex, (slide) => {
        // A render may have waited behind another consumer after its public
        // entrance check. Re-check the presentation poison at the ownership
        // boundary before a cached Slide becomes observable.
        if (this._destroyed) throw new Error('Presentation destroyed');
        this._assertResourceHealthy();
        if (!isCurrent()) return;
        // Metafile pictures paint their text with the served faces too.
        bindMetafileFontFamilies(this._fetchImage, this._fontSources?.loaded);
        bindMetafileFontDemand(this._fetchImage, this._fontSources ? this._metafileFontDemand : undefined);
        return renderSlideWithEmbeddedFonts(
          canvas,
          slide,
          compact.slideWidth,
          compact.slideHeight,
          {
            width,
            dpr,
            onTableExtent: (elementIndex, extent) => { extents.set(elementIndex, extent); },
            onPaintComplete: () => { completed = true; },
            defaultTextColor: compact.defaultTextColor,
            parsedTextChain: this._parsedTextChain,
            loneTabAtLeftStop: this._loneTabAtLeftStop,
            tableRowHeightRule: this._tableRowHeightRule,
            tableCellTextColumns: this._tableCellTextColumns,
            cjkFallback: this._cjkFallback,
            majorFont: compact.majorFont,
            minorFont: compact.minorFont,
            hlinkColor: compact.hlinkColor,
            embeddedFontAliases: this._embeddedFontAliases,
            embeddedFontAuthoredFamilies: this._embeddedFontAuthoredFamilies,
            officeInstalledFamilies,
            fontSources: this._fontSources?.loaded,
            symbolFaces: this._symbolFaces,
            fetchMedia: this._fetchMedia,
            fetchImage: this._fetchImage,
            skipMediaControls: opts.skipMediaControls,
            dim: opts.dim,
            math: this._math,
            threeD: this._threeD,
            regionMap: this._regionMap,
            chartEx: this._chartEx,
            regionalFormat: this._regionalFormat,
            tiff: this._tiff,
            imageResources: opts.imageResources,
            ...(errorPlaceholderText === undefined ? {} : { errorPlaceholderText }),
          },
          opts.onTextRun,
          () => !this._destroyed && isCurrent(),
        );
      });
      return completed ? extents : null;
    }
  }

  /**
   * Render a slide and return it as an ImageBitmap. Works in both modes; in
   * worker mode the entire render runs off the main thread. Paint with:
   * `canvas.getContext('bitmaprenderer').transferFromImageBitmap(bitmap)`.
   *
   * The returned ImageBitmap is owned by the caller: pass it to
   * `transferFromImageBitmap` (which consumes it) or call `bitmap.close()`
   * when done, or its backing memory is held until GC.
   */
  async renderSlideToBitmap(
    slideIndex: number,
    opts: RenderSlideToBitmapOptions = {},
  ): Promise<ImageBitmap> {
    const generation = this._tableHitExtents.generation;
    // Handed off: the direct render's extents go to the direct cache only.
    return this._renderSlideToBitmap(slideIndex, opts,
      (_bitmap, extents) => this._tableHitExtents.commit(slideIndex, extents, generation));
  }

  /** renderSlideToBitmap without publishing: `onExtents` receives the bitmap
   * and the table extents of its completed paint once the bitmap is handed
   * off (and, in worker mode, its runs delivered), before the call resolves. */
  private async _renderSlideToBitmap(
    slideIndex: number,
    opts: RenderSlideToBitmapOptions,
    onExtents?: (bitmap: ImageBitmap, extents: TableExtents) => void,
  ): Promise<ImageBitmap> {
    this._assertResourceHealthy();
    try {
      this._assertSlideIndex(slideIndex);
      await this._waitForSlide(slideIndex);
      const width = opts.width ?? 960;
      const dpr = opts.dpr ?? defaultDpr();
      if (this._mode === 'worker') {
        // WHATWG HTML: an OffscreenCanvas constructed here snapshots this
        // document's language and direction, while one constructed in the
        // Worker has unknown language. Transferring it before any getContext()
        // carries those inherited values, matching the main-mode surface below.
        const errorPlaceholderText = this._errorPlaceholderText(slideIndex, opts.errorPlaceholder);
        const canvas = new OffscreenCanvas(1, 1);
        const res = await this._bridge.request(
          (id) => ({
            kind: 'renderSlide',
            id,
            slideIndex,
            width,
            dpr,
            imageResources: opts.imageResources,
            skipMediaControls: opts.skipMediaControls,
            dim: opts.dim,
            ...(errorPlaceholderText === undefined ? {} : { errorPlaceholderText }),
            canvas,
          }) satisfies RenderWorkerRequest,
          [canvas],
        );
        const rendered = res as Extract<RenderWorkerResponse, { kind: 'slideRendered' }>;
        // IX6 — replay the worker's run geometry to the caller's collector so the
        // selection / find overlay is built on the same path as main mode.
        try {
          if (opts.onTextRun) for (const r of rendered.runs) opts.onTextRun(r);
        } catch (error) {
          releaseOwnedBitmap(rendered.bitmap);
          throw error;
        }
        if (rendered.tableExtents) onExtents?.(rendered.bitmap, new Map(rendered.tableExtents));
        return rendered.bitmap;
      }
      const off = new OffscreenCanvas(1, 1);
      const extents = await this._paintSlide(off, slideIndex, {
        width,
        dpr,
        imageResources: opts.imageResources,
        skipMediaControls: opts.skipMediaControls,
        dim: opts.dim,
        onTextRun: opts.onTextRun,
        ...(opts.errorPlaceholder === undefined ? {} : { errorPlaceholder: opts.errorPlaceholder }),
      });
      const bitmap = off.transferToImageBitmap();
      if (extents) onExtents?.(bitmap, extents);
      return bitmap;
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  /**
   * IX6 — collect a slide's text-run geometry (`PptxTextRunInfo[]`) without
   * painting a visible canvas. Works in BOTH modes: worker mode renders the
   * slide off-thread and ships only the runs (no bitmap transfer); main mode
   * renders to a throwaway offscreen canvas. Used by the find controller to scan
   * every slide for matches. Run geometry is in CSS px (independent of dpr) and
   * dimming does not move glyphs, so only `width` is threaded — matching the
   * historical main-mode `_collectSlideRuns`.
   */
  async collectSlideRuns(slideIndex: number, width = 960): Promise<PptxTextRunInfo[]> {
    this._assertResourceHealthy();
    try {
      this._assertSlideIndex(slideIndex);
      await this._waitForSlide(slideIndex);
      if (this._mode === 'worker') {
        // Collection paints, so it transfers a caller-realm surface for the
        // same inherited canvas language as renderSlideToBitmap.
        const canvas = new OffscreenCanvas(1, 1);
        const res = await this._bridge.request(
          (id) => ({ kind: 'collectRuns', id, slideIndex, width, canvas }) satisfies RenderWorkerRequest,
          [canvas],
        );
        return (res as Extract<RenderWorkerResponse, { kind: 'runsCollected' }>).runs;
      }
      const runs: PptxTextRunInfo[] = [];
      const off = new OffscreenCanvas(1, 1);
      // Text collection is not a display render: its table extents are not
      // kept for hit testing.
      await this._paintSlide(off, slideIndex, { width, onTextRun: (r) => runs.push(r) });
      return runs;
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  /**
   * Return a compact, detached snapshot of the topmost element whose transformed
   * frame contains a point in slide EMU coordinates. Straight lines use the
   * explicit tolerance. Works in both render modes and exposes no archive paths,
   * mutable element model, or editor tree position.
   *
   * A table's painted grid (its row heights after content growth, and its
   * column widths) can extend below its authored frame, for example when rows
   * grew to fit their text or the authored row heights sum to more than the
   * frame. A point below the frame and within the painted grid hits the
   * table; the returned `bounds` stay the authored frame. The painted grid
   * comes from this presentation instance's latest successful `renderSlide`,
   * `renderSlideToBitmap` or `presentSlide` of that slide. The instance keeps
   * it for a bounded number of recently rendered slides; other slides are hit
   * tested by their authored frames. This applies to tables with a source
   * element index. While an equation recovery preview is shown, hit testing
   * keeps using the original slide's authored elements, so the preview's own
   * shapes (for example a table drawn in place of a failed equation branch)
   * are not hit targets.
   */
  async getElementContextAt(
    slideIndex: number,
    point: PptxSlidePoint,
    options: PptxElementContextOptions = {},
  ): Promise<PptxElementContext | null> {
    return this._elementContextAt(slideIndex, point, options, this._tableHitExtents.get(slideIndex));
  }

  /** getElementContextAt against the table extents of a given render: the
   * viewers pass those of the render they show (elementContextAtRender). */
  private async _elementContextAt(
    slideIndex: number,
    point: PptxSlidePoint,
    options: PptxElementContextOptions,
    tableExtents: TableExtents | undefined,
  ): Promise<PptxElementContext | null> {
    this._assertResourceHealthy();
    this._assertSlideIndex(slideIndex);
    try {
      await this._waitForSlide(slideIndex);
      if (this._mode === 'worker') {
        const response = await this._bridge.request(
          (id) => ({
            kind: 'hitTestElement', id, slideIndex, point, options,
            ...(tableExtents ? { tableExtents: [...tableExtents] } : {}),
          }) satisfies RenderWorkerRequest,
        );
        return (response as Extract<RenderWorkerResponse, { kind: 'elementHit' }>).context;
      }
      if (!this._slides) throw new Error('Presentation not loaded');
      // Grown tables are hit by the render the caller shows; a slide not
      // rendered (not on screen) is hit by its authored frames.
      return await this._slides.withSlide(slideIndex, (slide) =>
        hitTestPptxSlideContext(slideIndex, slide, point, options, tableExtents));
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  /**
   * Enumerate every element of a slide in paint order (back to front), with
   * one detached, structured-cloneable context per element: overlapping and
   * fully covered elements are all listed, and master and layout elements
   * composed into the slide are included with their `origin`. Group children
   * are separate elements, as the parser flattens groups and as
   * {@link PptxPresentation.getElementContextAt} reports them. Each context is
   * the one getElementContextAt returns for that element (same `elementIndex`,
   * `origin`, `bounds` and text bounding), except that `point` is the centre of
   * the authored frame in slide EMU, which rotation and flips leave in place.
   *
   * `bounds` is the authored frame with its rotation and flips, as in
   * getElementContextAt, not an axis-aligned extent: apply the rotation about
   * the frame centre to draw it. A table reports its authored frame, never
   * the grid painted below it when rows grow; getElementContextAt reaches
   * that grid only for slides this instance has rendered, so collected table
   * extents do not depend on what was rendered. Collection does not paint.
   *
   * Equation recovery is the one place where this differs from paint. When
   * an equation fails to convert at render time, the render paints the
   * branch's preview shapes in place of the authored shapes of that branch.
   * Whether that happens depends on the render's math conversion, which
   * collection does not run. Collection lists the authored shapes, which are
   * the elements getElementContextAt hits while the preview is shown, not
   * the preview's own shapes.
   *
   * `maxTextCharacters` bounds the text of each context as in
   * getElementContextAt; pass a small value when only geometry is needed, as
   * the text of every shape, table and chart is returned. Main-thread and
   * worker modes return identical results.
   *
   * Naming contract across formats: `collect<Unit>Elements(unitIndex,
   * options)` returns that format's own element context type, in paint order
   * (here `PptxElementContext`; `DocxDocument.collectPageElements` returns
   * `DocxElementContext`). `XlsxWorkbook.collectSheetElements` is a
   * follow-up: it needs drawing bounds in sheet space.
   */
  async collectSlideElements(
    slideIndex: number,
    options: Pick<PptxElementContextOptions, 'maxTextCharacters'> = {},
  ): Promise<PptxElementContext[]> {
    this._assertResourceHealthy();
    this._assertSlideIndex(slideIndex);
    // Explicit fields only: a reused options object must not post a function
    // or other uncloneable value (#1974).
    const collectOptions = options.maxTextCharacters === undefined
      ? {}
      : { maxTextCharacters: options.maxTextCharacters };
    try {
      await this._waitForSlide(slideIndex);
      if (this._mode === 'worker') {
        const response = await this._bridge.request(
          (id) => ({
            kind: 'collectElements', id, slideIndex, options: collectOptions,
          }) satisfies RenderWorkerRequest,
        );
        return (response as Extract<RenderWorkerResponse, { kind: 'elementsCollected' }>).contexts;
      }
      if (!this._slides) throw new Error('Presentation not loaded');
      return await this._slides.withSlide(slideIndex, (slide) =>
        collectPptxSlideElementContexts(slideIndex, slide, collectOptions));
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  /** The elements of a slide that places name. `find` comes from the caller,
   * as place-lookup.ts is loaded with the first marks. */
  private async _findPlacedElements(
    slideIndex: number, shapeIds: readonly string[], find: typeof findPptxPlacedElements,
  ): Promise<PptxPlacedElement[]> {
    this._assertResourceHealthy();
    try {
      await this._waitForSlide(slideIndex);
      if (this._mode === 'worker') {
        const response = await this._bridge.request(
          (id) => ({ kind: 'findPlaces', id, slideIndex, shapeIds }) satisfies RenderWorkerRequest,
        );
        return (response as Extract<RenderWorkerResponse, { kind: 'placesFound' }>).elements;
      }
      if (!this._slides) throw new Error('Presentation not loaded');
      return await this._slides.withSlide(slideIndex, (slide) => find(slide, shapeIds));
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  /** Resolve DrawingML element ids to immutable slide geometry in one lazy
   * slide read. Modern-comment UIs use this to honor authored anchors; custom
   * UIs can use the same primitive without receiving the full slide model. */
  async getElementBoundsByIds(
    slideIndex: number,
    elementIds: readonly string[],
  ): Promise<readonly PptxElementBounds[]> {
    this._assertResourceHealthy();
    this._assertSlideIndex(slideIndex);
    const ids = Object.freeze(elementIds.filter((id) => typeof id === 'string' && id.length > 0));
    if (ids.length === 0) return Object.freeze([]);
    try {
      await this._waitForSlide(slideIndex);
      if (this._mode === 'worker') {
        const response = await this._bridge.request(
          (id) => ({
            kind: 'resolveElementBounds', id, slideIndex, elementIds: ids,
          }) satisfies RenderWorkerRequest,
        );
        return (response as Extract<RenderWorkerResponse, {
          kind: 'elementBoundsResolved';
        }>).bounds;
      }
      if (!this._slides) throw new Error('Presentation not loaded');
      return await this._slides.withSlide(slideIndex, (slide) =>
        findPptxElementBoundsByIds(slide, ids));
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  /**
   * Extract raw media bytes for a zip path referenced by {@link MediaElement}.
   * Results share a count- and byte-bounded cache with embedded images.
   */
  async getMedia(mediaPath: string): Promise<Blob> {
    this._assertResourceHealthy();
    try {
      const mimeType = this._findMimeTypeForPath(mediaPath);
      return await this._rawParts.get(mediaPath, mimeType, async () => {
        const res = await this._bridge.request(
          (id) => ({ kind: 'extractMedia', id, path: mediaPath }) satisfies PptxWorkerRequest,
        );
        const bytes = (res as Extract<PptxWorkerResponse, { kind: 'mediaExtracted' }>).bytes;
        return new Blob([bytes], { type: mimeType });
      });
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  private _findMimeTypeForPath(mediaPath: string): string {
    return this._preflight ? findPreflightMimeType(this._preflight, mediaPath) : '';
  }

  /**
   * Extract raw bytes for an embedded image by zip path (e.g.
   * "ppt/media/image1.png"), wrapped in a Blob of the given MIME type. Mirrors
   * {@link getMedia}; results are cached by path for the lifetime of this
   * instance within a common count and byte budget. The renderer routes its `fetchImage` option here so images are
   * decoded lazily rather than inlined as base64 at parse time.
   */
  async getImage(imagePath: string, mimeType: string): Promise<Blob> {
    this._assertResourceHealthy();
    try {
      return await this._rawParts.get(imagePath, mimeType, async () => {
        const res = await this._bridge.request(
          (id) => ({ kind: 'extractImage', id, path: imagePath }) satisfies PptxWorkerRequest,
        );
        const bytes = (res as Extract<PptxWorkerResponse, { kind: 'imageExtracted' }>).bytes;
        return new Blob([bytes], { type: mimeType });
      });
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  private async getFontBytes(fontPath: string): Promise<Uint8Array> {
    this._assertResourceHealthy();
    try {
      const response = await this._bridge.request(
        (id) => ({ kind: 'extractFont', id, path: fontPath }) satisfies PptxWorkerRequest,
      );
      return new Uint8Array(
        (response as Extract<PptxWorkerResponse, { kind: 'fontExtracted' }>).bytes,
      );
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  /** Return a fresh content-free metrics snapshot, including lazy slide and
   * media work completed since load. */
  async getResourceMetrics(): Promise<OoxmlResourceMetrics> {
    const metrics = this._metrics;
    if (!metrics) throw new Error('Presentation not loaded');
    return readLatestOoxmlResourceMetrics(metrics, async (timeoutMs) => {
      const response = await this._bridge.request(
        (id) => ({ kind: 'resourceUsage', id }) satisfies PptxWorkerRequest,
        undefined,
        { timeoutMs },
      );
      return (response as Extract<PptxWorkerResponse, { kind: 'resourceUsage' }>).usage;
    });
  }

  /**
   * Produce a best-effort, text-focused GitHub-flavoured markdown projection:
   * title slides become
   * `#` headings, body shapes become nested bullets at each paragraph's `lvl`,
   * tables become pipe tables, charts become summarised bullets, and speaker
   * notes are kept with their slide, and review comments are kept in a final
   * quoted appendix. Positioning, animations, images, inferred shape
   * relationships, and drawing detail are discarded — the projection is meant
   * for AI ingestion and full-text search, not an authoritative semantic or
   * reading-order representation.
   *
   * Runs entirely in the worker off the archive opened at {@link load} (no
   * re-copy of the file, no re-parse of the model on the main thread), so it
   * works in BOTH `mode: 'main'` and `mode: 'worker'`.
   *
   * @example
   * const pres = await PptxPresentation.load(buffer);
   * const md = await pres.toMarkdown();
   */
  async toMarkdown(): Promise<string> {
    this._assertResourceHealthy();
    try {
      const res = await this._bridge.request(
        (id) => ({ kind: 'toMarkdown', id }) satisfies PptxWorkerRequest,
      );
      return (res as Extract<PptxWorkerResponse, { kind: 'markdownRendered' }>).markdown;
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  /**
   * Render a slide and attach canvas-native playback controls for any
   * embedded audio/video. Returns a {@link PresentationHandle} that owns the
   * RAF loop, media elements, and object URLs. Unlike {@link renderSlide}, this
   * method is stateful — always call `handle.destroy()` when leaving the slide.
   */
  async presentSlide(
    canvas: HTMLCanvasElement,
    slideIndex: number,
    opts: PresentSlideOptions = {},
  ): Promise<PresentationHandle> {
    return this._presentSlide(canvas, slideIndex, opts, true);
  }

  /** presentSlide. A direct call (`publish`) puts the base render's table
   * extents in the direct cache once the handle exists; a viewer's
   * (viewerRenders) attaches them to the canvas instead. */
  private async _presentSlide(
    canvas: HTMLCanvasElement,
    slideIndex: number,
    opts: PresentSlideOptions,
    publish: boolean,
    isCurrent?: () => boolean,
    onBaseCommitted?: ViewerPresentSlideOptions['onBaseCommitted'],
  ): Promise<PresentationHandle> {
    this._assertResourceHealthy();
    try {
      this._assertSlideIndex(slideIndex);
      const ownsCanvas = claimPptxRenderTarget(canvas);
      const canPaint = () => !this._destroyed && ownsCanvas() && (isCurrent?.() ?? true);
      await this._waitForSlide(slideIndex);
      if (!canPaint()) return inactivePresentationHandle;
      if (!this._preflight) {
        throw new Error('Presentation not loaded');
      }
      const dpr = opts.dpr ?? defaultDpr();
      const width = opts.width ?? (canvas.offsetWidth || 960);
      // `width` is the logical CSS-pixel contract. The renderer may clamp the
      // physical backing store when `width × dpr` exceeds the canvas-area budget;
      // that reduced bitmap resolution must never shrink the on-screen slide.
      // Keep logical layout and physical raster size as separate quantities.
      const logicalHeight = this.slideWidth > 0
        ? (width * this.slideHeight) / this.slideWidth
        : 0;
      canvas.style.width = `${Math.round(width)}px`;
      canvas.style.height = `${Math.round(logicalHeight)}px`;
      if (!canvas.style.display) canvas.style.display = 'block';

      // The base render's table extents are published only once the whole
      // handle is created (media fetched): a presentSlide that rejects
      // leaves the direct hit-test cache as it was.
      const generation = this._tableHitExtents.generation;
      let baseExtents: TableExtents | undefined;
      const drawBase =
        this._mode === 'worker'
          ? async () => {
              // Whole slide rendered off-thread; the handle snapshots this paint
              // into its own base copy, so the bitmap can be closed right after.
              // IX6 — the run geometry rides back beside the bitmap, so a media
              // slide is as selectable/searchable in worker mode as in main mode.
              const bmp = await this._renderSlideToBitmap(slideIndex, {
                width,
                dpr,
                imageResources: opts.imageResources,
                skipMediaControls: true,
                dim: opts.dim,
                onTextRun: opts.onTextRun,
                ...(opts.errorPlaceholder === undefined ? {} : { errorPlaceholder: opts.errorPlaceholder }),
              }, (_bitmap, extents) => { baseExtents = extents; });
              try {
                if (!canPaint()) return;
                canvas.width = bmp.width;
                canvas.height = bmp.height;
                const ctx = canvas.getContext('2d');
                if (!ctx) throw new Error('2D context not available');
                ctx.drawImage(bmp, 0, 0);
              } finally {
                releaseOwnedBitmap(bmp);
              }
            }
          : async () => {
              await this._renderSlide(canvas, slideIndex, {
                width,
                dpr,
                imageResources: opts.imageResources,
                skipMediaControls: true,
                dim: opts.dim,
                onTextRun: opts.onTextRun,
                ...(opts.errorPlaceholder === undefined ? {} : { errorPlaceholder: opts.errorPlaceholder }),
              }, (extents) => { baseExtents = extents; }, canPaint);
            };

      const mediaElements = this._preflight.slides[slideIndex]?.mediaElements ?? [];

      const handle = await createPresentationHandle(canvas, mediaElements, {
        width,
        height: logicalHeight,
        slideWidthEmu: this.slideWidth,
        fetchMedia: this._fetchMedia,
        fetchImage: this._fetchImage,
        drawBase,
        onBaseCommitted: onBaseCommitted && (() => onBaseCommitted(baseExtents)),
        isCurrent: canPaint,
        onError: opts.onError,
      });
      if (baseExtents && canPaint()) {
        if (publish) this._tableHitExtents.commit(slideIndex, baseExtents, generation);
        else attachRenderExtents(canvas, baseExtents);
      }
      return handle;
    } catch (error) {
      this._rethrowWithResourceFailure(error);
    }
  }

  /** Release all resources; the worker is reset for reuse by a later load
   *  or terminated (core recycling-pool.ts). */
  destroy(): void {
    this._destroyed = true;
    this._partFailureLog.close();
    this._clearProgressiveWatchdog();
    this._slidePullClient?.cancelAll();
    // Rejects every pending request as terminate() does; the worker itself is
    // handed back (or terminated) at the end of the teardown.
    // Released through a local: a destroyed handle the caller keeps must not
    // keep the lease, and through it the worker, reachable.
    const workerLease = this._workerLease;
    this._workerLease = undefined;
    // A second destroy() finds no lease and must not terminate the worker,
    // which the pool may have handed to another document meanwhile.
    const workerAlreadyReleased = this._workerReleased;
    this._workerReleased = true;
    const nextRequestId = workerLease
      ? this._bridge.release()
      : (workerAlreadyReleased || this._bridge.terminate(), undefined);
    this._slides?.clear();
    this._slides = null;
    this._tableHitExtentsStore?.clear();
    this._slidePullClient = null;
    this._bootstrap = null;
    this._preflight = null;
    this._availableSlideCount = 0;
    this._layoutLifecycle.succeed();
    this._layoutCompletion = null;
    // A progressive load destroyed before load() resolved (its signal aborted,
    // or the load failed) would otherwise await its first publication forever:
    // every later publication or failure path returns early once destroyed.
    // Rejecting a publication that already resolved is a no-op. The catch
    // only marks the rejection observed for a load that stopped before
    // awaiting it; an awaiting load() still receives it.
    const progressive = this._progressive;
    if (progressive && !progressive.settled) {
      progressive.settled = true;
      void progressive.firstPublication.promise.catch(() => undefined);
      progressive.firstPublication.reject(new Error('PPTX presentation was destroyed before load() settled'));
    }
    this._progressive = null;
    this._parseRequestId = null;
    this._wakeLayoutWaiters();
    this._resourceFailure = null;
    this._slidePartIndex = null;
    this._rawParts.clear();
    // Release the font-source faces this deck registered into the shared
    // FontFaceSet (main mode). Refcounted in core: a face also used by another
    // open deck stays until that one is destroyed too, and nothing leaks into
    // `document.fonts` for the lifetime of the SPA. Releasing also settles an
    // in-flight ensure (it resolves with an empty snapshot).
    const fontSources = this._fontSources;
    this._fontSources = null;
    this._metafileFontDemand = undefined;
    bindMetafileFontDemand(this._fetchImage, undefined);
    fontSources?.release();
    this._fontResolverBridge?.dispose();
    this._fontResolverBridge = null;
    // The descriptors may hold application font bytes (fontFiles data,
    // inline data: URLs): a destroyed presentation must not keep them
    // reachable. In worker mode the worker's copy ends with the worker.
    this._fonts = undefined;
    this._installedFamilies = null;
    // A caller canvas may outlive the presentation: its bound oracle must not
    // keep the released faces reachable (core symbol-face-cache.ts).
    this._symbolFaces?.dispose();
    this._symbolFaces = createSymbolFaceOracleCache();
    this._familyPresence.clear();
    for (const sentinels of this._symbolSentinels.values()) {
      void sentinels.then((faces) => { if (faces) releaseFontFaces(faces); });
    }
    this._symbolSentinels.clear();
    if (this._embeddedFontFaces.length > 0) {
      unregisterEmbeddedFonts(this._embeddedFontFaces);
      this._embeddedFontFaces = [];
    }
    this._embeddedFontAliases = new Map();
    this._embeddedFontAuthoredFamilies = new Map();
    // Release this deck's decoded raster bitmaps (GPU-backed), duotone-recoloured
    // rasters, and SVG object URLs promptly; all three caches are keyed by
    // `_fetchImage`.
    dropImageBitmapCache(this._fetchImage);
    dropSvgImageCache(this._fetchImage);
    workerLease?.release(nextRequestId);
  }
}
declare const __OOXML_MODEL_SOURCES__: boolean;

/**
 * Hit test against the table extents of the render a viewer shows (the
 * extents attached to the bitmap or canvas it committed, renderExtentsOf).
 * Viewers call this instead of getElementContextAt, whose cache holds this
 * presentation's latest direct renders, not necessarily the ones on screen.
 */
export function elementContextAtRender(
  presentation: PptxPresentation,
  slideIndex: number,
  point: PptxSlidePoint,
  options: PptxElementContextOptions,
  tableExtents: TableExtents | undefined,
): Promise<PptxElementContext | null> {
  return viewerBridge().elementContextAt(presentation, slideIndex, point, options, tableExtents);
}

/** Every slide with its `p:sldId@id`, where the source has one. */
export function slidesOf(presentation: PptxPresentation): readonly { readonly slideId?: number }[] {
  return viewerBridge().slidesOf(presentation);
}

/** What `find` finds on the slide, in worker mode there. */
export function findPlacedElements(
  presentation: PptxPresentation, slideIndex: number, shapeIds: readonly string[], find: typeof findPptxPlacedElements,
): Promise<PptxPlacedElement[]> {
  return viewerBridge().findPlacedElements(presentation, slideIndex, shapeIds, find);
}

/**
 * The renders PptxViewer and PptxScrollViewer issue. They do not publish to
 * the direct hit-test cache, which belongs to direct callers: each attaches
 * its table extents to the result it returns (renderExtentsOf), which the
 * viewer keeps with the render it commits, so a viewer render that is later
 * superseded cannot replace a direct caller's geometry on a shared
 * presentation. Direct public renders attach nothing.
 */
export const viewerRenders = {
  renderSlide(
    presentation: PptxPresentation,
    canvas: HTMLCanvasElement | OffscreenCanvas,
    slideIndex: number,
    opts: RenderSlideOptions,
  ): Promise<void> {
    return viewerBridge().renderSlide(presentation, canvas, slideIndex, opts);
  },
  renderSlideToBitmap(
    presentation: PptxPresentation,
    slideIndex: number,
    opts: RenderSlideToBitmapOptions,
  ): Promise<ImageBitmap> {
    return viewerBridge().renderSlideToBitmap(presentation, slideIndex, opts);
  },
  presentSlide(
    presentation: PptxPresentation,
    canvas: HTMLCanvasElement,
    slideIndex: number,
    opts: ViewerPresentSlideOptions,
    isCurrent?: () => boolean,
  ): Promise<PresentationHandle> {
    return viewerBridge().presentSlide(presentation, canvas, slideIndex, opts, isCurrent);
  },
};
