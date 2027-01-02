import { resolveRegionalFormat, resolveCjkFallback, type CjkFallback, type MathRenderer, type ModelSource } from '@silurus/ooxml-core';
import type { DocxDocumentModel, DocxOutlineEntry, DocxTextRunInfo } from '@silurus/ooxml-docx';
export type { DocxOutlineEntry } from '@silurus/ooxml-docx';
import type {
  OoxmlResourceUsageSnapshot,
} from '@silurus/ooxml-core';
import {
  dropDecodedBitmapCache,
  dropSvgImageCache,
  OoxmlResourceLimitError,
} from '@silurus/ooxml-core';
import {
  decodeOoxmlResourceUsage,
  parseResourceLimitError,
  type OoxmlResourceMetricsSession,
} from '@silurus/ooxml-core/worker';
import { BoundedRawPartCache } from '@silurus/ooxml-core/internal/bounded-raw-part-cache';
import {
  acquireDocxNodeDocument,
  discardDocumentPullSession,
  documentOutlineForView,
  normalizeDocxDocumentModel,
  materializeDocumentPullLayoutSession,
  materializeDocumentPullSession,
  type DocxNodeArchive,
  createLayoutServices,
  prepareMathResources,
  retainRenderWorkerDocumentLayout,
  renderLayoutSourceToCanvas,
} from '@silurus/ooxml-docx/internal/session';
import type { OoxmlNodeSessionOptions } from './session-options.ts';
import { normalizeCurrentDate, toUint8 } from './input-normalization.ts';
import {
  type NodeCanvasFactory,
  type NodeCanvasLike,
  withNodeCanvasRuntime,
} from './render.ts';
import { createLazyWasmModule, resolveWasm } from './wasm-loader.ts';
import { usingOwnedSession } from '@silurus/ooxml-core/internal/owned-session';
import { throwIfAborted } from '@silurus/ooxml-core/internal/abort';

const ABORT_MESSAGE = 'DOCX document session was aborted';

const getDocxWasmModule = createLazyWasmModule(() => resolveWasm(
    import.meta.url,
    'docx_parser_bg.wasm',
    '@silurus/ooxml-docx/wasm-binary',
  ));

/**
 * Options for the bounded Node DOCX page session. It takes no `threeD`,
 * `regionMap`, `chartEx` or `tiff` module and no `fonts`: 3-D charts are drawn
 * as their 2-D family, the other three show their placeholder, and text uses
 * the fonts of the canvas package.
 */
export interface OpenDocxDocumentOptions extends OoxmlNodeSessionOptions {
  /**
   * Opt-in model source for document input that is not an OOXML package (a
   * `ModelSource<'docx'>`). When its `claim()` accepts the bytes, it opens them
   * in this realm; otherwise the ordinary OOXML path runs unchanged.
   */
  legacyDoc?: ModelSource<'docx'>;
  /**
   * Opt-in model source for OpenDocument text input (a `ModelSource<'docx'>`, such as the
   * one an OpenDocument companion package exports). It is asked after
   * `legacyDoc`; when its `claim()` accepts the raw bytes it opens them through its
   * own module, otherwise the ordinary OOXML path runs unchanged. A source for
   * another format is a `TypeError`. Omitting this option imports and runs
   * nothing extra.
   */
  odt?: ModelSource<'docx'>;
  cjkFallback?: CjkFallback;
  /**
   * Opt-in OMML equation engine, as in the browser: pass `math` of the separate
   * `@silurus/ooxml/math` entry. Equations are converted before pagination,
   * which reads their size, and need a global `Path2D` of the canvas package
   * behind `factory`, set before the document is opened. Without the option or without `Path2D`, the place of an
   * equation stays blank.
   */
  math?: MathRenderer;
  /** Canvas implementation used for text measurement and page allocation. */
  factory: NodeCanvasFactory;
  /** Stable DATE/TIME field instant captured before pagination. */
  currentDate?: Date | number;
  /** Continue paragraph footnotes across physical pages. Omitted means true,
   * the same library display default as the browser `LoadOptions`: a policy
   * chosen to follow Word's page allocation in finite controls, not a
   * normative ECMA-376 rule. Pass `false` to keep the previous whole-note
   * pagination. With continuation, table splitting, width changes and changed
   * source cuts can reject layout, and full-note acquisition is subject to the
   * library source/page budgets. */
  allowFootnoteContinuation?: boolean;
}

export interface DocxPageRenderOptions {
  width?: number;
  dpr?: number;
  defaultTextColor?: string;
  onTextRun?: (run: DocxTextRunInfo) => void;
}

export interface DocxRenderedPage {
  readonly pageIndex: number;
  readonly widthPt: number;
  readonly heightPt: number;
  /** Caller-owned after yield; retaining it is outside the session memory bound. */
  readonly canvas: NodeCanvasLike;
}

/**
 * Node DOCX session opened without a canvas `factory`: it reads the pictures a
 * document model names and renders nothing, so a process that only extracts
 * content need not load a canvas backend. This is the same shape the XLSX and
 * PPTX sessions already have without a factory (`getImage`, `resourceUsage`,
 * `close`); only DOCX needs a factory to paginate, so only its factory-less
 * session drops the page members. It has no `getOutline()` either: without
 * layout there is no page for a heading.
 */
export interface DocxPictureSession {
  readonly resourceUsage: OoxmlResourceUsageSnapshot | undefined;
  /**
   * Raw bytes of one picture the document model names (an image run's
   * `imagePath`), as a Blob of `mimeType` (default
   * `application/octet-stream`). For a `.docx` any picture part is served (a
   * part whose content type is `image/*`, such as `word/media/image1.png`);
   * for an application model source, the picture keys its model assigns.
   * Another path rejects with a `TypeError` (or the archive's not-found
   * error) and leaves the session usable. Reads charge the session's archive
   * budgets, results are kept in a bounded raw-part cache (shared with page
   * rendering in a {@link DocxDocumentSession}), a resource-limit failure
   * fails the session, and the call rejects after `close()`.
   */
  getImage(path: string, mimeType?: string): Promise<Blob>;
  close(): Promise<void>;
}

/**
 * Ready, paginated Node document. DOCX pagination is necessarily sequential and
 * retained because preceding flow determines later pages and total page count.
 * Parsing and transfer are nevertheless bounded: no whole document XML/JSON
 * value crosses the cursor, and only one page canvas is created per pull.
 */
export interface DocxDocumentSession
  extends DocxPictureSession, AsyncIterable<DocxRenderedPage> {
  readonly pageCount: number;
  pageSize(pageIndex: number): Readonly<{ widthPt: number; heightPt: number }>;
  renderPage(pageIndex: number, options?: DocxPageRenderOptions): Promise<NodeCanvasLike>;
  pages(options?: DocxPageRenderOptions): AsyncGenerator<DocxRenderedPage, void, void>;
  /**
   * The document's heading outline, with the same entries as
   * `DocxDocument.getOutline()` in the browser: every body paragraph with an
   * outline level (its own or from its style, as Heading 1–9 have), tables
   * included and headings without text left out, in document order. `level` is
   * 1–9 and `pageIndex` is the page of this session the heading begins on, as
   * {@link renderPage} takes it. Tracked changes split and join
   * paragraphs as the pages show them; deleted text is left out also while
   * `showTrackedChanges` paints it. Rejects after `close()` and once the session's signal aborted.
   */
  getOutline(): Promise<readonly DocxOutlineEntry[]>;
  /**
   * Write the pages as one PDF file with selectable text and the exact page
   * sizes. `pages` lists the pages to write as zero-based indices in ascending
   * order, each once; the default is every page. The pages show what
   * {@link renderPage} shows, tracked changes and comments included. The session
   * stays open.
   *
   * The `factory` must make a canvas with `newPage()` and `toBuffer('pdf')`,
   * which `skia-canvas` 4 has. It records every page before it writes the file,
   * so memory grows with the number of pages: 0.7 to 1.2 GB was measured at
   * about 150 pages. Equations are shapes without text; shadows and blurs are
   * bitmaps of 72 pixels per inch. An ordinary JPEG goes into the file as it is;
   * other pictures, and a JPEG with an EXIF rotation, CMYK colours or added
   * transparency, stay lossless, which makes photos large.
   *
   * The result is the whole file or a rejection: `RangeError` for a wrong
   * `pages` list or a page too large to draw, `TypeError` for a canvas that
   * cannot write PDF, an `AbortError` once `signal` or the session's signal
   * aborted, and an error for a closed session, for a document that could not be
   * parsed and for a page that failed.
   */
  toPdf(options?: { readonly pages?: readonly number[]; readonly signal?: AbortSignal }): Promise<Uint8Array>;
}

/**
 * Open a Node DOCX session that parses through the same acknowledged body cursor
 * as the browser Viewer, seals the canonical layout source, completes pagination,
 * and then renders one caller-owned canvas at a time.
 *
 * Without `factory` nothing can measure text, so there are no pages: the
 * document is parsed through the same cursor and archive budgets (which
 * validates it and lets a `legacyDoc` / `odt` source build its picture store),
 * no layout state is created, and the result is a {@link DocxPictureSession}
 * for `getImage`. Options that only layout and rendering read (`math`,
 * `currentDate`, `cjkFallback`, `allowFootnoteContinuation`) do not belong to
 * this form. Pair it with {@link materializeDocxDocument} for the
 * `imagePath`s to read.
 */
export function openDocxDocument(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenDocxDocumentOptions,
): Promise<DocxDocumentSession>;
export function openDocxDocument(
  buffer: ArrayBuffer | Uint8Array,
  options?: OoxmlNodeSessionOptions & Pick<OpenDocxDocumentOptions, 'legacyDoc' | 'odt'> & { factory?: undefined },
): Promise<DocxPictureSession>;
// The rendering signature stands first, so a `factory` or options typed `any`
// choose it, and again last, where `Parameters` and `ReturnType` read it.
export function openDocxDocument(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenDocxDocumentOptions,
): Promise<DocxDocumentSession>;
export async function openDocxDocument(
  buffer: ArrayBuffer | Uint8Array,
  options: Omit<OpenDocxDocumentOptions, 'factory'> & { factory?: NodeCanvasFactory } = {},
): Promise<DocxDocumentSession | DocxPictureSession> {
  const regionalFormat = resolveRegionalFormat(options.regionalFormat);
  if (__OOXML_MODEL_SOURCES__ && (options.legacyDoc !== undefined || options.odt !== undefined)) {
    const { openDocxSource, openDocxPicturesSource } = await import('./docx-model-source.ts');
    // The caller's options object itself goes on, as before: a spread copy
    // would drop inherited or non-enumerable limits and signals.
    return options.factory
      ? openDocxSource(buffer, options as OpenDocxDocumentOptions, getDocxWasmModule, regionalFormat)
      : openDocxPicturesSource(buffer, options, getDocxWasmModule);
  }
  if (!options.factory) return openDocxPictureSession(buffer, options);
  const factory = options.factory;
  const cjkFallback = resolveCjkFallback(options.cjkFallback);
  const acquired = await acquireDocxNodeDocument(
    toUint8(buffer),
    getDocxWasmModule(),
    options,
    (transport, identity, pullOptions) =>
      materializeDocumentPullLayoutSession(transport, identity, pullOptions),
  );
  try {
    throwIfAborted(options.signal, ABORT_MESSAGE);
    const equations = options.math
      && await prepareNodeMath(acquired.result.mathOccurrences, options.math, factory, options.signal);
    const measurementCanvas = factory.createCanvas(1, 1);
    const services = createLayoutServices(acquired.result, {
      ...equations,
      internalLimitScale: acquired.internalLimitScale,
      cjkFallback,
      measureContext: measurementCanvas.getContext('2d') as CanvasRenderingContext2D,
      // Symbol colour probes draw on this session's own canvas backend.
      createCanvas: (width: number, height: number) => factory.createCanvas(width, height) as never,
      // Library default: continuation unless the caller passes exactly false.
      allowFootnoteContinuation: options.allowFootnoteContinuation !== false,
    });
    const defaultCurrentDateMs = normalizeCurrentDate(options.currentDate);
    const retained = retainRenderWorkerDocumentLayout(
      acquired.result,
      services,
      defaultCurrentDateMs,
    );
    const layout = retained.layoutVariants.defaultLayout;
    const session = new DocxDocumentSessionImpl(
      acquired.closeArchive,
      acquired.archive as unknown as DocxNodeArchive,
      acquired.result,
      services,
      layout,
      factory,
      defaultCurrentDateMs,
      acquired.usage,
      acquired.metrics,
      options.signal,
      regionalFormat,
      acquired.internalLimitScale,
    );
    acquired.metrics.observeUsage(session.resourceUsage);
    acquired.metrics.checkpoint('pagination ready');
    return session;
  } catch (error) {
    try {
      acquired.closeArchive();
    } catch {
      // Preserve the layout failure.
    }
    const normalized = parseResourceLimitError(error) ?? error;
    acquired.metrics.fail(normalized);
    throw normalized;
  }
}

/** Equation sizes and drawables for layout and paint. The engine is not
 * loaded for a document without equations. */
export async function prepareNodeMath(
  occurrences: Parameters<typeof prepareMathResources>[0],
  math: MathRenderer,
  factory: NodeCanvasFactory,
  signal: AbortSignal | undefined,
): Promise<Pick<NonNullable<Parameters<typeof createLayoutServices>[1]>, 'mathResources' | 'mathDrawables'> | undefined> {
  if (occurrences.length === 0) return undefined;
  const { records, drawables } = await withNodeCanvasRuntime(factory, () =>
    prepareMathResources(occurrences, math, () => throwIfAborted(signal, ABORT_MESSAGE)));
  // The conversions check the signal before each one, so an abort during the
  // last is seen here. After this only the error page of a model source awaits
  // before the session is open, and that wait takes the signal itself.
  throwIfAborted(signal, ABORT_MESSAGE);
  return { mathResources: records, mathDrawables: drawables };
}

/** Materialize the public DOCX compatibility model through the acknowledged
 * body-unit coordinator without creating measurement or page-layout state. */
export async function materializeDocxDocument(
  buffer: ArrayBuffer | Uint8Array,
  options: OoxmlNodeSessionOptions & Pick<OpenDocxDocumentOptions, 'legacyDoc' | 'odt'> = {},
): Promise<DocxDocumentModel> {
  resolveRegionalFormat(options.regionalFormat);
  if (__OOXML_MODEL_SOURCES__ && (options.legacyDoc !== undefined || options.odt !== undefined)) {
    const { materializeDocxSource } = await import('./docx-model-source.ts');
    return materializeDocxSource(buffer, options, getDocxWasmModule);
  }
  return usingOwnedSession(
    async () => {
      const acquired = await acquireDocxNodeDocument(
        toUint8(buffer),
        getDocxWasmModule(),
        options,
        (transport, identity, pullOptions) =>
          materializeDocumentPullSession(transport, identity, pullOptions),
      );
      let succeeded = false;
      return {
        acquired,
        markSucceeded: () => { succeeded = true; },
        close: async () => {
          try {
            acquired.closeArchive();
            if (succeeded) acquired.metrics.succeed({ documents: 1 });
          } catch (error) {
            acquired.metrics.fail(error);
            throw error;
          }
        },
      };
    },
    async ({ acquired, markSucceeded }) => {
      try {
        const document = normalizeDocxDocumentModel(acquired.result);
        acquired.metrics.checkpoint('document materialized', acquired.usage);
        markSucceeded();
        return document;
      } catch (error) {
        acquired.metrics.fail(error);
        throw error;
      }
    },
  );
}

/** Factory-less OOXML branch of {@link openDocxDocument}: parse through the
 * same body cursor and archive budgets, keep no model and create no layout
 * state. */
async function openDocxPictureSession(
  buffer: ArrayBuffer | Uint8Array,
  options: Omit<OpenDocxDocumentOptions, 'factory'>,
): Promise<DocxPictureSession> {
  const acquired = await acquireDocxNodeDocument(
    toUint8(buffer),
    getDocxWasmModule(),
    options,
    (transport, identity, pullOptions) =>
      discardDocumentPullSession(transport, identity, pullOptions),
  );
  return admitDocxPictureSession(acquired, options.signal);
}

/** Wrap an acquired (already parsed) document in a picture session that owns
 * its archive from here on, including on failure. */
export function admitDocxPictureSession(
  acquired: Readonly<{
    archive: unknown;
    usage: OoxmlResourceUsageSnapshot | undefined;
    metrics: OoxmlResourceMetricsSession;
    internalLimitScale?: number;
    closeArchive(): void;
  }>,
  signal: AbortSignal | undefined,
): DocxPictureSession {
  try {
    throwIfAborted(signal, ABORT_MESSAGE);
    const session = new DocxPictureSessionImpl(
      acquired.closeArchive,
      acquired.archive as DocxNodeArchive,
      acquired.usage,
      acquired.metrics,
      signal,
      acquired.internalLimitScale,
    );
    acquired.metrics.observeUsage(session.resourceUsage);
    acquired.metrics.checkpoint('pictures ready');
    return session;
  } catch (error) {
    try {
      acquired.closeArchive();
    } catch {
      // Preserve the admission failure.
    }
    const normalized = parseResourceLimitError(error) ?? error;
    acquired.metrics.fail(normalized);
    throw normalized;
  }
}

type SessionState = Readonly<{
  source: Awaited<ReturnType<typeof materializeDocumentPullLayoutSession>>;
  services: ReturnType<typeof createLayoutServices>;
}>;

type DefaultDocumentLayout =
  ReturnType<typeof retainRenderWorkerDocumentLayout>['layoutVariants']['defaultLayout'];

/**
 * Picture reads, resource accounting and archive ownership. Used alone for a
 * factory-less {@link DocxPictureSession} and as the base of the rendering
 * {@link DocxDocumentSessionImpl}, so both serve `getImage()` identically.
 */
export class DocxPictureSessionImpl implements DocxPictureSession {
  protected lastResourceUsage: OoxmlResourceUsageSnapshot | undefined;
  protected closed = false;
  private closePromise: Promise<void> | undefined;
  /** Set just before the archive is freed: an accepted render may still read,
   * but nothing reaches a freed archive. */
  private released = false;
  private resourceFailure: OoxmlResourceLimitError | null = null;
  /** Page rendering and getImage() share one retained byte owner per part,
   * bounded like the PPTX session's raw-part cache. */
  private readonly rawParts: BoundedRawPartCache;
  protected readonly fetchImage = (path: string, mimeType: string): Promise<Blob> =>
    this.rawParts.get(path, mimeType, () => {
      if (this.released) throw new Error('DOCX document session is closed');
      throwIfAborted(this.signal, ABORT_MESSAGE);
      const bytes = this.archive.extract_image(path);
      this.refreshResourceUsage();
      return new Blob([bytes as BlobPart], { type: mimeType });
    });

  constructor(
    private readonly closeArchive: () => void,
    private readonly archive: DocxNodeArchive,
    usage: OoxmlResourceUsageSnapshot | undefined,
    protected readonly metrics: OoxmlResourceMetricsSession,
    protected readonly signal?: AbortSignal,
    internalLimitScale = 1,
  ) {
    this.rawParts = BoundedRawPartCache.forPackage(internalLimitScale);
    this.lastResourceUsage = usage;
  }

  get resourceUsage(): OoxmlResourceUsageSnapshot | undefined {
    if (this.closed) return this.lastResourceUsage;
    return this.refreshResourceUsage();
  }

  private refreshResourceUsage(): OoxmlResourceUsageSnapshot | undefined {
    try {
      this.lastResourceUsage = decodeOoxmlResourceUsage(this.archive.resource_usage());
      this.metrics.observeUsage(this.lastResourceUsage);
    } catch {
      // A closed/trapped archive cannot improve the last valid diagnostic
      // checkpoint. Rendering failures remain surfaced by their operation.
    }
    return this.lastResourceUsage;
  }

  async getImage(path: string, mimeType = 'application/octet-stream'): Promise<Blob> {
    this.assertOpen();
    try {
      const picture = this.archive.is_picture_part?.(path);
      // The first check reads [Content_Types].xml: account for it even when
      // the path is then refused.
      if (picture !== undefined) this.refreshResourceUsage();
      if (picture === false) throw new TypeError(NOT_A_PICTURE);
      return await this.fetchImage(path, mimeType);
    } catch (error) {
      // Only a resource-limit overrun fails the session; a non-picture or
      // missing path rejects this call alone.
      const normalized = parseResourceLimitError(error) ?? error;
      if (normalized instanceof OoxmlResourceLimitError) this.failOperation(normalized);
      throw normalized;
    }
  }

  close(): Promise<void> {
    if (this.closePromise) return this.closePromise;
    this.refreshResourceUsage();
    this.closed = true;
    this.closePromise = this.release();
    return this.closePromise;
  }

  /** Terminal outcome reported to the resource metrics on a clean close. */
  protected outcome(): Readonly<Record<string, number>> {
    return { documents: 1 };
  }

  protected async release(): Promise<void> {
    dropDecodedBitmapCache(this.fetchImage);
    dropSvgImageCache(this.fetchImage);
    this.rawParts.clear();
    this.released = true;
    try {
      this.closeArchive();
    } catch (error) {
      const normalized = parseResourceLimitError(error) ?? error;
      this.metrics.fail(normalized);
      throw normalized;
    }
    this.metrics.checkpoint('document session closed', this.lastResourceUsage);
    this.metrics.succeed(this.outcome());
  }

  protected assertOpen(): void {
    if (this.closed) throw new Error('DOCX document session is closed');
    if (this.resourceFailure) throw this.resourceFailure;
  }

  protected failOperation(error: unknown): never {
    const normalized = parseResourceLimitError(error) ?? error;
    if (normalized instanceof OoxmlResourceLimitError) {
      this.resourceFailure ??= normalized;
    }
    this.metrics.fail(normalized);
    throw normalized;
  }
}

export class DocxDocumentSessionImpl extends DocxPictureSessionImpl implements DocxDocumentSession {
  readonly pageCount: number;
  private readonly sizes: ReadonlyArray<Readonly<{ widthPt: number; heightPt: number }>>;
  private state: SessionState | null;
  private renderTail: Promise<void> = Promise.resolve();
  /** Whether the pages show the markup view (a model source's view default). */
  protected readonly showsTrackedChanges: boolean = false;
  private pagesStarted = false;

  constructor(
    closeArchive: () => void,
    archive: DocxNodeArchive,
    source: SessionState['source'],
    services: SessionState['services'],
    layout: DefaultDocumentLayout,
    private readonly factory: NodeCanvasFactory,
    private readonly defaultCurrentDateMs: number,
    usage: OoxmlResourceUsageSnapshot | undefined,
    metrics: OoxmlResourceMetricsSession,
    signal?: AbortSignal,
    private readonly regionalFormat = resolveRegionalFormat(),
    internalLimitScale = 1,
  ) {
    super(closeArchive, archive, usage, metrics, signal, internalLimitScale);
    this.state = { source, services };
    this.pageCount = layout.pages.length;
    this.sizes = Object.freeze(layout.pages.map((page) => Object.freeze({
      widthPt: page.geometry.widthPt,
      heightPt: page.geometry.heightPt,
    })));
  }

  pageSize(pageIndex: number): Readonly<{ widthPt: number; heightPt: number }> {
    const size = this.sizes[pageIndex];
    if (!size) throw new RangeError(`DOCX page index ${pageIndex} out of range`);
    return size;
  }

  async getOutline(): Promise<readonly DocxOutlineEntry[]> {
    this.assertOpen();
    try {
      throwIfAborted(this.signal, ABORT_MESSAGE);
      return documentOutlineForView(this.requireState().services, {
        currentDate: this.defaultCurrentDateMs,
        defaultCurrentDateMs: this.defaultCurrentDateMs,
        showTrackedChanges: this.showsTrackedChanges,
      });
    } catch (error) {
      return this.failOperation(error);
    }
  }

  [Symbol.asyncIterator](): AsyncGenerator<DocxRenderedPage, void, void> {
    return this.pages();
  }

  renderPage(pageIndex: number, options: DocxPageRenderOptions = {}): Promise<NodeCanvasLike> {
    try {
      this.assertOpen();
    } catch (error) {
      return Promise.reject(error);
    }
    this.pageSize(pageIndex);
    return this.paintPage(() => this.factory.createCanvas(1, 1), pageIndex, options);
  }

  async toPdf(options?: { readonly pages?: readonly number[]; readonly signal?: AbortSignal }): Promise<Uint8Array> {
    // `null` from plain JavaScript means no options, too.
    const { pages: listed, signal } = options ?? {};
    const check = (): void => {
      this.assertOpen();
      throwIfAborted(this.signal, ABORT_MESSAGE);
      throwIfAborted(signal, 'DOCX PDF export was aborted');
    };
    check();
    const pages = Array.isArray(listed) ? Array.from<number>(listed) : listed;
    const { exportDocxPdf, PDF_PAGE } = await import('./pdf.ts');
    return exportDocxPdf({
      pageCount: this.pageCount,
      factory: this.factory,
      pageSize: (pageIndex) => this.pageSize(pageIndex),
      check,
      paint: async (surface, pageIndex) => {
        const failure = this.requireState().source.fatalParse;
        if (failure !== null) throw new Error(`PDF export: the document could not be parsed: ${failure.message}`);
        // At this width one unit of the surface is one point.
        await this.paintPage(() => surface, pageIndex, { width: this.pageSize(pageIndex).widthPt, ...PDF_PAGE });
      },
    }, pages);
  }

  /** Paint one page in its turn, into a canvas made when the turn comes. */
  protected paintPage(
    target: () => NodeCanvasLike,
    pageIndex: number,
    options: DocxPageRenderOptions,
  ): Promise<NodeCanvasLike> {
    return this.enqueueRender(async () => {
      throwIfAborted(this.signal, ABORT_MESSAGE);
      const state = this.requireState();
      const canvas = target();
      await withNodeCanvasRuntime(this.factory, () => renderLayoutSourceToCanvas(
        state.source,
        canvas as unknown as HTMLCanvasElement,
        pageIndex,
        {
          ...options,
          currentDate: this.defaultCurrentDateMs,
          defaultCurrentDateMs: this.defaultCurrentDateMs,
          layoutServices: state.services,
          regionalFormat: this.regionalFormat,
          fetchImage: this.fetchImage,
        },
      ));
      throwIfAborted(this.signal, ABORT_MESSAGE);
      return canvas;
    }).catch((error: unknown) => this.failOperation(error));
  }

  async *pages(options: DocxPageRenderOptions = {}): AsyncGenerator<DocxRenderedPage, void, void> {
    if (this.closed) throw new Error('DOCX document session is closed');
    if (this.pagesStarted) throw new Error('DOCX page stream is one-pass and was already consumed');
    this.pagesStarted = true;
    let operationError: unknown;
    try {
      for (let pageIndex = 0; pageIndex < this.pageCount; pageIndex += 1) {
        const canvas = await this.renderPage(pageIndex, options);
        const size = this.pageSize(pageIndex);
        yield { pageIndex, ...size, canvas };
      }
    } catch (error) {
      operationError = parseResourceLimitError(error) ?? error;
      throw operationError;
    } finally {
      try {
        await this.close();
      } catch (cleanupError) {
        if (operationError === undefined) throw cleanupError;
      }
    }
  }

  protected override outcome(): Readonly<Record<string, number>> {
    return { pages: this.pageCount };
  }

  protected override async release(): Promise<void> {
    await this.renderTail;
    this.state = null;
    return super.release();
  }

  private enqueueRender<T>(operation: () => Promise<T>): Promise<T> {
    const result = this.renderTail.then(operation, operation);
    this.renderTail = result.then(() => undefined, () => undefined);
    return result;
  }

  private requireState(): SessionState {
    if (!this.state) throw new Error('DOCX document session is closed');
    return this.state;
  }
}

const NOT_A_PICTURE = 'DOCX getImage(): the path does not name a picture part (a part whose content type is image/*)';

declare const __OOXML_MODEL_SOURCES__: boolean;
