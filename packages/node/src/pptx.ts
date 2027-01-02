import { resolveRegionalFormat, resolveCjkFallback, type CjkFallback, type CjkLang, type MathRenderer, type ModelSource } from '@silurus/ooxml-core';
import {
  dropDecodedBitmapCache,
  dropSvgImageCache,
  OoxmlResourceLimitError,
  type OoxmlResourceUsageSnapshot,
} from '@silurus/ooxml-core';
import type { Presentation, Slide, TableRowHeightRule } from '@silurus/ooxml-pptx';
import {
  decodeOoxmlResourceUsage,
  parseResourceLimitError,
  type PullSessionCommand,
  type PullSessionResponse,
  type OoxmlResourceMetricsSession,
} from '@silurus/ooxml-core/worker';
import { BoundedRawPartCache } from '@silurus/ooxml-core/internal/bounded-raw-part-cache';
import { usingOwnedSession } from '@silurus/ooxml-core/internal/owned-session';
// eslint-disable-next-line @typescript-eslint/ban-ts-comment
import {
  acquirePptxNodeSession,
  PptxSlidePullClient,
  readPptxSlideCursorUsage,
  SlidePullWorker,
  type PresentationBootstrap,
  type PptxNodeArchive,
} from '@silurus/ooxml-pptx/internal/session';
import { InProcessPullTransport } from '@silurus/ooxml-core/internal/in-process-pull-transport';
import type { OoxmlNodeSessionOptions } from './session-options.ts';
import { toUint8 } from './input-normalization.ts';
import type { NodeCanvasFactory, NodeCanvasLike } from './render.ts';
import { createLazyWasmModule, resolveWasm } from './wasm-loader.ts';
import { applyTableRowHeightRule, markParsedPptxSlide } from './pptx-parsed-slides.ts';
import { throwIfAborted } from '@silurus/ooxml-core/internal/abort';

const ABORT_MESSAGE = 'PPTX presentation session was aborted';
const CONSUMED_MESSAGE = 'PPTX presentation session is one-pass and was already consumed';
const EMU_PER_PT = 12700;

const getPptxWasmModule = createLazyWasmModule(() => resolveWasm(
    import.meta.url,
    'pptx_parser_bg.wasm',
    '@silurus/ooxml-pptx/wasm-binary',
  ));

/** Options for the bounded Node presentation session. */
export type OpenPptxPresentationOptions = OoxmlNodeSessionOptions & {
  cjkFallback?: CjkFallback;
  /**
   * Opt-in OMML equation engine for `renderSlide`, as in the browser: pass
   * `math` of the separate `@silurus/ooxml/math` entry. It needs a global
   * `Path2D` of the canvas package behind `factory`. Without the option,
   * equations are left out; an equation that cannot be converted, for example
   * without `Path2D`, shows its authored preview or a placeholder.
   */
  math?: MathRenderer;
  /**
   * Opt-in model source for presentation input that is not an OOXML package (a
   * `ModelSource<'pptx'>`). When its `claim()` accepts the bytes, it opens them
   * in this realm; otherwise the ordinary OOXML path runs unchanged.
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
};

export interface PptxSessionRenderOptions {
  readonly width?: number;
  readonly dpr?: number;
  /** Required to decode images and allocate effect surfaces under Node. */
  readonly factory: NodeCanvasFactory;
}

/**
 * One-pass Node session over canonical complete PPTX slide units. The library
 * retains at most the package bootstrap and one yielded slide at a time. Slides
 * deliberately remain ordinary objects: copies retained by the caller are
 * caller-owned and are outside this session's memory bound.
 */
export interface PptxPresentationSession extends AsyncIterable<Slide> {
  readonly slideCount: number;
  readonly slideWidth: number;
  readonly slideHeight: number;
  readonly resourceUsage: OoxmlResourceUsageSnapshot | undefined;
  getImage(path: string, mimeType: string): Promise<Blob>;
  getMedia(path: string, mimeType?: string): Promise<Blob>;
  renderSlide(
    canvas: NodeCanvasLike,
    slide: Slide,
    options: PptxSessionRenderOptions,
  ): Promise<void>;
  slides(): AsyncGenerator<Slide, void, void>;
  /**
   * Write the slides as one PDF file with selectable text and the exact slide
   * size. `slides` lists the slides to write as zero-based indices in ascending
   * order, each once; the default is every slide that is not hidden, and a listed
   * index selects a hidden one too. `factory` is as in {@link renderSlide}.
   *
   * This is the session's one pass: it reads the slides as {@link slides} does,
   * rejects when they were already taken, and closes the session, also when it
   * fails. A PDF and a PNG of one deck need two sessions.
   *
   * The `factory` must make a canvas with `newPage()` and `toBuffer('pdf')`,
   * which `skia-canvas` 4 has. It records every slide before it writes the file,
   * so memory grows with the number of slides: 0.7 to 1.2 GB was measured at
   * about 150 pages. Equations are shapes without text; shadows and blurs are
   * bitmaps of 72 pixels per inch. An ordinary JPEG goes into the file as it is;
   * other pictures, and a JPEG with an EXIF rotation, CMYK colours or added
   * transparency, stay lossless, which makes photos large.
   *
   * The result is the whole file or a rejection: `RangeError` for a wrong
   * `slides` list, `TypeError` for a canvas that cannot write PDF, and an
   * `AbortError` once `signal` or the session's signal aborted. A call that fails
   * one of these checks at its start leaves the session usable. A slide that could
   * not be parsed or drawn rejects too, and so do slides over the canvas limits
   * and a deck of hidden slides only, with a `RangeError`. These are found while
   * the slides are read, so the session is then closed.
   */
  toPdf(options: {
    readonly factory: NodeCanvasFactory;
    readonly slides?: readonly number[];
    readonly signal?: AbortSignal;
  }): Promise<Uint8Array>;
  close(): Promise<void>;
}

/**
 * Open a one-pass, pull-based PPTX session for Node batch rendering. Existing
 * materializing helpers remain unchanged; this additive path avoids retaining a
 * complete `Presentation` while callers render or otherwise consume each slide.
 * Exhausting or breaking the iterator closes the retained WASM archive.
 */
export async function openPptxPresentation(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenPptxPresentationOptions = {},
): Promise<PptxPresentationSession> {
  return openPptxPresentationImpl(buffer, options);
}

async function openPptxPresentationImpl(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenPptxPresentationOptions = {},
): Promise<PptxPresentationSessionImpl> {
  const regionalFormat = resolveRegionalFormat(options.regionalFormat);
  if (__OOXML_MODEL_SOURCES__ && (options.legacyPpt !== undefined || options.odp !== undefined)) {
    const { openPptxSource } = await import('./pptx-model-source.ts');
    return openPptxSource(buffer, options, getPptxWasmModule, regionalFormat);
  }
  const cjkFallback = resolveCjkFallback(options.cjkFallback);
  const acquired = await acquirePptxNodeSession(toUint8(buffer), getPptxWasmModule(), options);
  return new PptxPresentationSessionImpl(
    acquired.closeArchive,
    acquired.archive,
    acquired.bootstrap,
    acquired.metrics,
    options.signal,
    cjkFallback,
    regionalFormat,
    true,
    undefined,
    acquired.internalLimitScale,
    options.math,
  );
}

export class PptxPresentationSessionImpl implements PptxPresentationSession {
  readonly slideCount: number;
  readonly slideWidth: number;
  readonly slideHeight: number;

  private readonly slidePull: SlidePullWorker;
  private readonly slideClient: PptxSlidePullClient;
  private readonly transport: InProcessPullTransport<PullSessionResponse<ArrayBuffer, number>>;
  private started = false;
  private closed = false;
  private closePromise: Promise<void> | undefined;
  private usage: OoxmlResourceUsageSnapshot | undefined;
  private consumedSlides = 0;
  private resourceFailure: OoxmlResourceLimitError | undefined;
  private renderTail: Promise<void> = Promise.resolve();
  private readonly fetchImage = (path: string, mimeType: string): Promise<Blob> =>
    this.getPartInternal(path, mimeType, (archive) => archive.extract_image(path));
  private readonly fetchMedia = (path: string): Promise<Blob> =>
    this.getPartInternal(path, 'application/octet-stream', (archive) => archive.extract_media(path));
  private readonly rawParts: BoundedRawPartCache;

  constructor(
    private readonly closeArchive: () => void,
    private readonly archive: PptxNodeArchive,
    private readonly bootstrap: PresentationBootstrap,
    private readonly metrics: OoxmlResourceMetricsSession,
    private readonly signal?: AbortSignal,
    private readonly cjkFallback?: CjkLang,
    private readonly regionalFormat = resolveRegionalFormat(),
    /** Slides come from this package's own parser, so their text colour
     * chains are fully resolved (issue #1989). A model source passes false
     * and keeps the 0.89.7 theme or `defaultTextColor` fallback. */
    private readonly parsedTextChain = true,
    /** Row sizing of the source option that claimed the input, applied to
     * every table of the slides (applyTableRowHeightRule). */
    private readonly tableRowHeightRule: TableRowHeightRule | undefined = undefined,
    internalLimitScale = 1,
    private readonly math?: MathRenderer,
  ) {
    this.rawParts = BoundedRawPartCache.forPackage(internalLimitScale);
    this.slideCount = bootstrap.slideCount;
    this.slideWidth = bootstrap.slideWidth;
    this.slideHeight = bootstrap.slideHeight;
    this.slidePull = new SlidePullWorker(() => this.archive);
    this.transport = new InProcessPullTransport(
      (command, respond) => this.slidePull.dispatchSafely(
        command as PullSessionCommand<number>,
        respond,
      ),
      () => undefined,
    );
    this.slideClient = new PptxSlidePullClient({
      internalLimitScale,
      slideCount: this.slideCount,
      transport: this.transport,
      open: async (slideIndex, identity) => {
        this.slidePull.reserveOpen(identity);
        await this.slidePull.open(slideIndex, identity, internalLimitScale);
      },
      onUsage: (usage) => {
        this.usage = usage;
        this.metrics.observeUsage(usage);
      },
    });
  }

  materialize(slides: Slide[]): Presentation {
    return {
      slideWidth: this.slideWidth,
      slideHeight: this.slideHeight,
      slides,
      defaultTextColor: this.bootstrap.defaultTextColor,
      majorFont: this.bootstrap.majorFont,
      minorFont: this.bootstrap.minorFont,
      ...(this.bootstrap.hlinkColor ? { hlinkColor: this.bootstrap.hlinkColor } : {}),
      ...(this.bootstrap.folHlinkColor ? { folHlinkColor: this.bootstrap.folHlinkColor } : {}),
    };
  }

  get resourceUsage(): OoxmlResourceUsageSnapshot | undefined {
    if (this.closed) return this.usage;
    return this.refreshResourceUsage();
  }

  async getImage(path: string, mimeType: string): Promise<Blob> {
    this.assertOpen();
    return this.getPartInternal(path, mimeType, (archive) => archive.extract_image(path))
      .catch((error: unknown) => this.failPartRead(error));
  }

  async getMedia(path: string, mimeType = 'application/octet-stream'): Promise<Blob> {
    this.assertOpen();
    return this.getPartInternal(path, mimeType, (archive) => archive.extract_media(path))
      .catch((error: unknown) => this.failPartRead(error));
  }

  async renderSlide(
    canvas: NodeCanvasLike,
    slide: Slide,
    options: PptxSessionRenderOptions,
  ): Promise<void> {
    this.assertOpen();
    return this.paintSlide(canvas, slide, options);
  }

  async toPdf(options: {
    readonly factory: NodeCanvasFactory;
    readonly slides?: readonly number[];
    readonly signal?: AbortSignal;
  }): Promise<Uint8Array> {
    // A call from plain JavaScript may pass nothing; the export names the missing factory.
    const { factory, slides, signal } = options ?? ({} as typeof options);
    const checkSignals = (): void => {
      throwIfAborted(this.signal, ABORT_MESSAGE);
      throwIfAborted(signal, 'PPTX PDF export was aborted');
    };
    const assertUnread = (): void => {
      this.assertOpen();
      if (this.started) throw new Error(CONSUMED_MESSAGE);
    };
    assertUnread();
    checkSignals();
    const listed = Array.isArray(slides) ? Array.from<number>(slides) : slides;
    const { exportPptxPdf, PDF_PAGE } = await import('./pdf.ts');
    const size = { widthPt: this.slideWidth / EMU_PER_PT, heightPt: this.slideHeight / EMU_PER_PT };
    return exportPptxPdf<Slide>({
      slideCount: this.slideCount,
      factory,
      size,
      checkSignals,
      assertUnread,
      read: (indices) => this.readSlides(indices),
      // At this width one unit of the surface is one point. Only the single
      // paint is queued: close() waits for the queue, and the pass closes.
      paint: async (surface, slide) => {
        this.assertOpen();
        await this.paintSlide(surface, slide, { width: size.widthPt, dpr: PDF_PAGE.dpr, factory }, PDF_PAGE.vectorGrid);
      },
      fail: (error) => { this.metrics.fail(parseResourceLimitError(error) ?? error); },
    }, listed);
  }

  private paintSlide(
    canvas: NodeCanvasLike,
    slide: Slide,
    options: PptxSessionRenderOptions,
    vectorGrid?: number,
  ): Promise<void> {
    return this.enqueueRender(async () => {
      throwIfAborted(this.signal, ABORT_MESSAGE);
      const { paintSlideNode, renderSlideNode } = await import('./render.ts');
      const presentation: Presentation = {
        slideWidth: this.slideWidth,
        slideHeight: this.slideHeight,
        slides: [slide],
        defaultTextColor: this.bootstrap.defaultTextColor,
        majorFont: this.bootstrap.majorFont,
        minorFont: this.bootstrap.minorFont,
        ...(this.bootstrap.hlinkColor ? { hlinkColor: this.bootstrap.hlinkColor } : {}),
        ...(this.bootstrap.folHlinkColor ? { folHlinkColor: this.bootstrap.folHlinkColor } : {}),
      };
      const renderOptions = {
        ...options,
        cjkFallback: this.cjkFallback,
        math: this.math,
        regionalFormat: this.regionalFormat,
        fetchImage: this.fetchImage,
        fetchMedia: this.fetchMedia,
      };
      await (vectorGrid
        ? paintSlideNode(canvas, presentation, 0, renderOptions, vectorGrid)
        : renderSlideNode(canvas, presentation, 0, renderOptions));
      throwIfAborted(this.signal, ABORT_MESSAGE);
    }).catch((error: unknown) => this.failOperation(error));
  }

  [Symbol.asyncIterator](): AsyncGenerator<Slide, void, void> {
    return this.slides();
  }

  slides(): AsyncGenerator<Slide, void, void> {
    return this.readSlides(Array.from({ length: this.slideCount }, (_, index) => index));
  }

  /** The one pass over the slides, limited to `indices` in their order. */
  private async *readSlides(indices: readonly number[]): AsyncGenerator<Slide, void, void> {
    if (this.closed) throw new Error('PPTX presentation session is closed');
    if (this.started) throw new Error(CONSUMED_MESSAGE);
    this.started = true;
    let operationError: unknown;
    try {
      for (const index of indices) {
        throwIfAborted(this.signal, ABORT_MESSAGE);
        const slide = await this.slideClient.load(index);
        if (!slide) throw new Error(`PPTX slide ${index} was not decoded`);
        this.usage ??= await this.slidePull.run(() => readPptxSlideCursorUsage(
          (operation) => operation(this.archive),
        ));
        this.metrics.observeUsage(this.usage);
        this.consumedSlides += 1;
        if (this.parsedTextChain) markParsedPptxSlide(slide);
        if (this.tableRowHeightRule) applyTableRowHeightRule(slide, this.tableRowHeightRule);
        yield slide;
      }
    } catch (error) {
      // close() during the pass ends the slide transport, whose own error says
      // nothing of the session.
      operationError = this.closed && !this.signal?.aborted
        ? new Error('PPTX presentation session was closed while its slides were read')
        : parseResourceLimitError(error) ?? error;
      this.metrics.fail(operationError);
      throw operationError;
    } finally {
      try {
        await this.close();
      } catch (cleanupError) {
        if (operationError === undefined) throw cleanupError;
      }
    }
  }

  close(): Promise<void> {
    if (this.closePromise) return this.closePromise;
    this.closed = true;
    this.slideClient.cancelAll();
    this.closePromise = this.release();
    return this.closePromise;
  }

  private async release(): Promise<void> {
    let operationError: unknown;
    await this.renderTail;
    dropDecodedBitmapCache(this.fetchImage);
    dropSvgImageCache(this.fetchImage);
    try {
      await this.slidePull.reset();
    } catch (error) {
      operationError = parseResourceLimitError(error) ?? error;
    }
    this.transport.terminate();
    this.rawParts.clear();
    try {
      this.closeArchive();
    } catch (cleanupError) {
      operationError ??= parseResourceLimitError(cleanupError) ?? cleanupError;
    }
    if (operationError !== undefined) {
      this.metrics.fail(operationError);
      throw operationError;
    }
    this.metrics.checkpoint('presentation session closed');
    this.metrics.succeed({ slides: this.consumedSlides });
  }

  private enqueueRender<T>(operation: () => Promise<T>): Promise<T> {
    const result = this.renderTail.then(operation, operation);
    this.renderTail = result.then(() => undefined, () => undefined);
    return result;
  }

  private getPartInternal(
    path: string,
    mimeType: string,
    extract: (archive: PptxNodeArchive) => Uint8Array,
  ): Promise<Blob> {
    return this.rawParts.get(path, mimeType, () => {
      throwIfAborted(this.signal, ABORT_MESSAGE);
      const bytes = extract(this.archive);
      this.refreshResourceUsage();
      return new Blob([bytes as BlobPart], { type: mimeType });
    });
  }

  private refreshResourceUsage(): OoxmlResourceUsageSnapshot | undefined {
    try {
      this.usage = decodeOoxmlResourceUsage(this.archive.resource_usage());
      this.metrics.observeUsage(this.usage);
    } catch {
      // Preserve the last complete diagnostic if the archive is closing/trapped.
    }
    return this.usage;
  }

  private assertOpen(): void {
    if (this.closed) throw new Error('PPTX presentation session is closed');
    if (this.resourceFailure) throw this.resourceFailure;
  }

  /** A missing part rejects that read alone; only a resource-limit overrun
   * fails the session. */
  private failPartRead(error: unknown): never {
    const normalized = parseResourceLimitError(error) ?? error;
    if (normalized instanceof OoxmlResourceLimitError) this.failOperation(normalized);
    // The parser throws a missing entry as a plain string.
    throw normalized instanceof Error ? normalized : new Error(String(normalized));
  }

  private failOperation(error: unknown): never {
    const normalized = parseResourceLimitError(error) ?? error;
    if (normalized instanceof OoxmlResourceLimitError) {
      this.resourceFailure ??= normalized;
    }
    this.metrics.fail(normalized);
    throw normalized;
  }
}

/** Materialize a complete caller-owned presentation through the same retained
 * archive and acknowledged slide producer as {@link openPptxPresentation}. */
export async function materializePptxPresentation(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenPptxPresentationOptions = {},
): Promise<Presentation> {
  return usingOwnedSession(
    () => openPptxPresentationImpl(buffer, options),
    async (session) => {
      const slides: Slide[] = [];
      for await (const slide of session.slides()) slides.push(slide);
      return session.materialize(slides);
    },
  );
}

declare const __OOXML_MODEL_SOURCES__: boolean;
