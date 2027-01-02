import { setImmediate as nextTurn } from 'node:timers/promises';
import { resolveRegionalFormat } from '@silurus/ooxml-core';
import type { ParsedWorkbook, Row, Worksheet } from '@silurus/ooxml-xlsx';
import {
  OoxmlResourceLimitError,
  type ModelSource,
  type OoxmlResourceUsageSnapshot,
} from '@silurus/ooxml-core';
import {
  decodeOoxmlResourceUsage,
  parseResourceLimitError,
  type OoxmlResourceMetricsSession,
  type PullSessionCommand,
  type PullSessionResponse,
} from '@silurus/ooxml-core/worker';
// The Node facade consumes the format-owned coordinator through its explicit
// internal entry point rather than reconstructing XLSX orchestration here.
import {
  DEFAULT_XLSX_WORKSHEET_POLICY,
  normalizeXlsxWorksheetPolicy,
  type NormalizedXlsxWorksheetPolicy,
  acquireXlsxNodeSession,
  addWorksheetCacheUsage,
  addWorksheetUsage,
  assertWorksheetCacheUsage,
  assertWorksheetJsonBytes,
  assertWorksheetModelUsage,
  bindWorksheetPolicy,
  completeWorksheetUsage,
  FormulaCells,
  measureRows,
  shareWorksheetCells,
  XlsxWorksheetPullClient,
  WorksheetPullWorker,
  type WorksheetCacheUsage,
  type WorksheetModelUsage,
  type XlsxNodeArchive,
} from '@silurus/ooxml-xlsx/internal/session';
import { InProcessPullTransport } from '@silurus/ooxml-core/internal/in-process-pull-transport';
import { BoundedRawPartCache } from '@silurus/ooxml-core/internal/bounded-raw-part-cache';
import { throwIfAborted } from '@silurus/ooxml-core/internal/abort';
import type { OoxmlNodeSessionOptions } from './session-options.ts';
import { toUint8 } from './input-normalization.ts';
import { createLazyWasmModule, resolveWasm } from './wasm-loader.ts';
import { usingOwnedSession } from '@silurus/ooxml-core/internal/owned-session';

const getXlsxWasmModule = createLazyWasmModule(() => resolveWasm(
    import.meta.url,
    'xlsx_parser_bg.wasm',
    '@silurus/ooxml-xlsx/wasm-binary',
  ));

export type DeepReadonly<T> =
  T extends (...args: never[]) => unknown ? T
    : T extends readonly (infer TValue)[] ? readonly DeepReadonly<TValue>[]
      : T extends object ? { readonly [TKey in keyof T]: DeepReadonly<T[TKey]> }
        : T;

export type ReadonlyParsedWorkbook = DeepReadonly<ParsedWorkbook>;

export interface MaterializedXlsxWorkbook {
  readonly workbookIndex: ParsedWorkbook;
  /** Caller-owned worksheets in workbook sheet-index order. */
  readonly worksheets: readonly Worksheet[];
}

/** Options for the bounded Node workbook session. */
export type OpenXlsxWorkbookOptions = OoxmlNodeSessionOptions & {
  /**
   * Opt-in model source for workbook input that is not an OOXML package (a
   * `ModelSource<'xlsx'>`). When its `claim()` accepts the bytes, it opens them
   * in this realm; otherwise the ordinary OOXML path runs unchanged.
   */
  readonly legacyXls?: ModelSource<'xlsx'>;
  /**
   * Opt-in model source for OpenDocument spreadsheet input (a `ModelSource<'xlsx'>`, such as the
   * one an OpenDocument companion package exports). It is asked after
   * `legacyXls`; when its `claim()` accepts the raw bytes it opens them through its
   * own module, otherwise the ordinary OOXML path runs unchanged. A source for
   * another format is a `TypeError`. Omitting this option imports and runs
   * nothing extra.
   */
  readonly ods?: ModelSource<'xlsx'>;
  /**
   * Canvas for `toPdf()` and for a selected model source's Normal-font measurement. Without it,
   * cell-anchored drawings of such a source are placed with the grid's
   * fallback maximum digit width (8 px) instead of a measured one. `toPdf()`
   * needs it for every workbook.
   */
  readonly factory?: import('./render.ts').NodeCanvasFactory;
};

export type XlsxWorksheetRowChunk =
  | {
      readonly kind: 'rows';
      readonly rows: Row[];
      readonly sequence: number;
      readonly wireBytes: number;
      readonly usage?: OoxmlResourceUsageSnapshot;
    }
  | {
      /** The terminal worksheet contains layout/tail data and always has zero rows. */
      readonly kind: 'finished';
      readonly worksheet: Worksheet;
      readonly sequence: number;
      readonly wireBytes: number;
      readonly usage?: OoxmlResourceUsageSnapshot;
    };

/**
 * An explicitly-owned Node workbook session. The workbook index and shared
 * strings are parsed once; worksheet bodies are pulled as bounded row batches
 * from the retained archive. Only one worksheet stream may be active at a time
 * because the native archive owns one worksheet cursor.
 */
export interface XlsxWorkbookSession {
  readonly workbookIndex: ReadonlyParsedWorkbook;
  readonly sheetCount: number;
  readonly sheetNames: ReadonlyArray<string>;
  readonly resourceUsage: OoxmlResourceUsageSnapshot | undefined;
  worksheetRows(sheetIndex: number): AsyncGenerator<XlsxWorksheetRowChunk, void, void>;
  /**
   * Raw bytes of one picture a worksheet model names (an image's
   * `imagePath`), as a Blob of `mimeType` (default
   * `application/octet-stream`). For a `.xlsx` any picture part is served (a
   * part whose content type is `image/*`); for a `legacyXls` / `ods` source,
   * the paths its model gives its pictures. Another path rejects with a
   * `TypeError` (or the archive's not-found error) and leaves the session
   * usable. Reads charge the session's archive budgets, results are kept in a
   * bounded raw-part cache, a resource-limit failure fails the session, and
   * the call rejects after `close()`.
   */
  getImage(path: string, mimeType?: string): Promise<Blob>;
  /**
   * Write the sheets as one PDF file, divided into pages as they print: paper,
   * margins, scale, breaks, print areas, titles, headers and footers come from
   * the workbook. Text can be selected and searched. The session stays open.
   *
   * `sheets` lists the sheets to write by zero-based, ascending index. Without
   * it every visible sheet is written; a hidden one is written only if listed.
   * Calls that overlap run one after the other. Until the last one has ended,
   * `worksheetRows()` cannot read the same session.
   * `pages` lists zero-based, ascending pages of all those that the sheets print;
   * page numbers in headers and footers stay those of the whole print. More than
   * `maxPages` pages to write (1,000 if absent) are a `RangeError` before any
   * page is drawn, never a shortened file.
   *
   * It needs the `factory` given to `openXlsxWorkbook`, whose canvas has
   * `newPage()` and `toBuffer('pdf')` (`skia-canvas` 4). Every page is recorded
   * before the file is written, so memory grows with the number of pages, by about
   * 1.9 MB for a page full of cells. A server that takes files from others should
   * set a lower `maxPages`. The worksheet limits of the session hold for each
   * sheet: one with more cells than they admit is an error.
   *
   * Date and time in headers and footers are the UTC moment at which the export
   * starts, as `2027-01-31` and `14:05`. File name and path print as nothing. Chart
   * sheets, row and column headings, cell comments, equations in shapes, and the
   * settings for black and white and for drafts are left out. Workbooks of a `legacyXls` or `ods` source
   * are an error.
   *
   * The result is the whole file or a rejection: `RangeError` for a wrong
   * `sheets`, `pages` or `maxPages` and for sheets with nothing to print,
   * `TypeError` for a missing factory and for a canvas that cannot write PDF, an
   * `AbortError` once `signal` or the session's signal aborted, and an error for a
   * closed session, for an active `worksheetRows()` stream, for a sheet that
   * could not be parsed and for a page that failed.
   */
  toPdf(options?: {
    readonly sheets?: readonly number[];
    readonly pages?: readonly number[];
    readonly maxPages?: number;
    readonly signal?: AbortSignal;
  }): Promise<Uint8Array>;
  close(): Promise<void>;
}

/**
 * Open a bounded XLSX workbook session. Unlike the materializing compatibility
 * helpers, this retains one archive, parses the workbook index once, and lets
 * callers consume worksheet rows sequentially without reopening the package.
 */
export async function openXlsxWorkbook(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenXlsxWorkbookOptions = {},
): Promise<XlsxWorkbookSession> {
  resolveRegionalFormat(options.regionalFormat);
  const policy = normalizeXlsxWorksheetPolicy(options);
  // Rebind the local parameter to an immutable policy capture so later caller
  // mutation cannot affect this session, while keeping the canonical
  // `options.legacyXls !== undefined` branch shape recognized by the
  // source-boundary gate.
  options = { ...options, xlsxWorksheetLimits: policy.worksheet };
  if (__OOXML_MODEL_SOURCES__ && (options.legacyXls !== undefined || options.ods !== undefined)) {
    const { openXlsxSource } = await import('./xlsx-model-source.ts');
    return openXlsxSource(buffer, options, getXlsxWasmModule);
  }
  const bytes = toUint8(buffer);
  const acquired = await acquireXlsxNodeSession(bytes, getXlsxWasmModule(), options);
  return new XlsxWorkbookSessionImpl(
    acquired.closeArchive,
    acquired.archive as XlsxNodeArchive,
    acquired.workbookIndex,
    acquired.metrics,
    acquired.usage,
    options.signal,
    acquired.worksheetPolicy,
    acquired.internalLimitScale,
    options,
  );
}

type ActiveWorksheetOperation = {
  cleanupPromise?: Promise<void>;
};

/** Realm-local, non-public per-session normalized worksheet policy binding. */
const sessionWorksheetPolicies = new WeakMap<object, NormalizedXlsxWorksheetPolicy>();

/** By session, what gives a worksheet the cells of other sheets that its formulas need. */
const formulaCellReaders = new WeakMap<object, (worksheet: Worksheet) => void>();
/** The sessions whose worksheets get them from each other, once all are there. */
const readsWholeWorkbook = new WeakSet<object>();

function sessionWorksheetPolicy(session: object): NormalizedXlsxWorksheetPolicy {
  return sessionWorksheetPolicies.get(session) ?? DEFAULT_XLSX_WORKSHEET_POLICY;
}

export class XlsxWorkbookSessionImpl implements XlsxWorkbookSession {
  readonly workbookIndex: ReadonlyParsedWorkbook;
  readonly sheetCount: number;
  readonly sheetNames: ReadonlyArray<string>;

  protected pull: Pick<WorksheetPullWorker, 'dispatchSafely' | 'open' | 'reserveOpen' | 'reset'>;
  private readonly transport: InProcessPullTransport<PullSessionResponse<ArrayBuffer, number>>;
  private readonly worksheetPullClient: XlsxWorksheetPullClient;
  private active: ActiveWorksheetOperation | undefined;
  private closed = false;
  private closePromise: Promise<void> | undefined;
  private lastUsage: OoxmlResourceUsageSnapshot | undefined;
  private completedWorksheets = 0;
  private rowBatches = 0;
  private emittedRows = 0;
  private released = false;
  private resourceFailure: OoxmlResourceLimitError | undefined;
  private readonly rawParts: BoundedRawPartCache;

  constructor(
    private readonly closeArchive: () => void,
    private readonly archive: XlsxNodeArchive,
    workbook: ParsedWorkbook,
    private readonly metrics: OoxmlResourceMetricsSession,
    usage: OoxmlResourceUsageSnapshot | undefined,
    private readonly signal?: AbortSignal,
    policy: NormalizedXlsxWorksheetPolicy = DEFAULT_XLSX_WORKSHEET_POLICY,
    internalLimitScale = 1,
    private readonly drawing: Pick<OpenXlsxWorkbookOptions, 'factory' | 'regionalFormat'> = {},
  ) {
    this.rawParts = BoundedRawPartCache.forPackage(internalLimitScale);
    sessionWorksheetPolicies.set(this, policy);
    const cells = new FormulaCells(policy.worksheet, true);
    formulaCellReaders.set(this, (worksheet) => {
      for (let request; (request = cells.request(worksheet));) {
        cells.add(worksheet, this.archive.formula_cells!(...request));
      }
    });
    this.workbookIndex = freezeRecursively(workbook);
    this.sheetNames = Object.freeze(this.workbookIndex.workbook.sheets.map((sheet) => sheet.name));
    this.sheetCount = this.sheetNames.length;
    this.lastUsage = usage;
    this.pull = new WorksheetPullWorker(() => this.archive);
    this.transport = new InProcessPullTransport(
      (command, respond) => this.pull.dispatchSafely(
        command as PullSessionCommand<number>,
        respond,
      ),
      () => undefined,
    );
    this.worksheetPullClient = new XlsxWorksheetPullClient({
      internalLimitScale,
      transport: this.transport,
      sharedStrings: workbook.sharedStrings,
      open: async (sheetIndex, sheetName, identity) => {
        this.pull.reserveOpen(identity);
        await this.pull.open(sheetIndex, sheetName, identity, internalLimitScale);
      },
      onUsage: (nextUsage) => {
        this.lastUsage = nextUsage;
        this.metrics.observeUsage(nextUsage);
      },
    });
  }

  get resourceUsage(): OoxmlResourceUsageSnapshot | undefined {
    if (this.closed) return this.lastUsage;
    return this.refreshResourceUsage();
  }

  private refreshResourceUsage(): OoxmlResourceUsageSnapshot | undefined {
    try {
      this.lastUsage = decodeUsage(this.archive.resource_usage());
      this.metrics.observeUsage(this.lastUsage);
    } catch {
      // Keep the last valid diagnostic after a trapped or closing archive.
    }
    return this.lastUsage;
  }

  /**
   * Stream one worksheet as bounded complete-row batches. The final yielded
   * value is a row-free worksheet containing layout and ancillary model data.
   * Row batches remain provisional until the consumer advances past that
   * terminal value, which acknowledges the native operation.
   */
  async *worksheetRows(
    sheetIndex: number,
  ): AsyncGenerator<XlsxWorksheetRowChunk, void, void> {
    this.assertOpen();
    if (this.active) throw new Error('another XLSX worksheet row stream is already active');
    if (!Number.isSafeInteger(sheetIndex) || sheetIndex < 0) {
      throw new RangeError('sheetIndex must be a non-negative safe integer');
    }
    const sheetName = this.requireSheetName(sheetIndex);
    const operation: ActiveWorksheetOperation = {};
    this.active = operation;
    let operationError: unknown;
    try {
      for await (const unit of this.worksheetPullClient.stream(
        sheetIndex,
        sheetName,
        this.signal,
      )) {
        if (this.closed) throw new Error('XLSX workbook session is closed');
        // Browser viewers may paint from this provisional shell. The Node row
        // stream keeps its established rows-then-terminal contract.
        if (unit.kind === 'preview') continue;
        if (unit.kind === 'rows') {
          this.rowBatches += 1;
          this.emittedRows += unit.rows.length;
          yield {
            kind: 'rows',
            rows: unit.rows,
            sequence: unit.sequence,
            wireBytes: unit.wireBytes,
            usage: unit.usage,
          };
          continue;
        }
        bindWorksheetPolicy(unit.worksheet, sessionWorksheetPolicy(this));
        // The caller may paint the worksheet after the session is closed.
        if (!readsWholeWorkbook.has(this)) formulaCellReaders.get(this)!(unit.worksheet);
        yield {
          kind: 'finished',
          worksheet: unit.worksheet,
          sequence: unit.sequence,
          wireBytes: unit.wireBytes,
          usage: unit.usage,
        };
      }
      this.completedWorksheets += 1;
      this.metrics.checkpoint('worksheet stream complete', this.lastUsage);
    } catch (error) {
      operationError = parseResourceLimitError(error) ?? error;
      this.metrics.fail(operationError);
      await this.close().catch(() => undefined);
      throw operationError;
    } finally {
      try {
        await this.cleanupOperation(operation, operationError === undefined ? 'closed' : 'request-error');
      } catch (cleanupError) {
        if (operationError === undefined) {
          const normalized = parseResourceLimitError(cleanupError) ?? cleanupError;
          this.metrics.fail(normalized);
          await this.close().catch(() => undefined);
          throw normalized;
        }
      }
    }
  }

  async getImage(path: string, mimeType = 'application/octet-stream'): Promise<Blob> {
    this.assertOpen();
    let picture: boolean | undefined;
    try {
      picture = this.archive.is_picture_part?.(path);
      // The first check reads [Content_Types].xml: account for it even when
      // the path is then refused.
      if (picture !== undefined) this.refreshResourceUsage();
    } catch (error) {
      throw this.imageFailure(error);
    }
    if (picture === false) {
      throw new TypeError('XLSX getImage(): the path does not name a picture part (a part whose content type is image/*)');
    }
    return this.rawParts.get(path, mimeType, () => {
      // A load scheduled before close() never reaches the freed archive.
      if (this.released) throw new Error('XLSX workbook session is closed');
      throwIfAborted(this.signal, 'XLSX workbook session was aborted');
      const bytes = this.archive.extract_image(path);
      this.refreshResourceUsage();
      return new Blob([bytes as BlobPart], { type: mimeType });
    }).catch((error: unknown) => {
      throw this.imageFailure(error);
    });
  }

  private lastPdf: Promise<void> = Promise.resolve();

  async toPdf(options?: Parameters<XlsxWorkbookSession['toPdf']>[0]): Promise<Uint8Array> {
    // `null` from plain JavaScript means no options, too.
    const { sheets, pages, maxPages, signal } = options ?? {};
    const check = (): void => {
      this.assertOpen();
      throwIfAborted(this.signal, 'XLSX workbook session was aborted');
      throwIfAborted(signal, 'XLSX PDF export was aborted');
    };
    check();
    /** Timers and the sockets of a server get their turn, and with them an abort. */
    const checkInTurn = async (): Promise<void> => {
      await nextTurn();
      check();
    };
    const copy = (list: readonly number[] | undefined) => (Array.isArray(list) ? Array.from<number>(list) : list);
    const own = { sheets: copy(sheets), pages: copy(pages), maxPages };
    const { exportXlsxPdf } = await import('./xlsx-pdf.ts');
    // The archive reads one sheet at a time, so one export waits for the other.
    const turn = signal ? untilAborted(this.lastPdf, signal, check) : this.lastPdf;
    const pdf = turn.then(() => exportXlsxPdf({
      workbook: this.workbookIndex as ParsedWorkbook,
      ...this.drawing,
      check,
      read: async (sheetIndex) => (await materializeWorksheetFromSession(this, sheetIndex, checkInTurn)).worksheet,
      getImage: (path, mimeType) => this.getImage(path, mimeType),
      headerFooterPictures: (part) => {
        check();
        const pictures = this.archive.header_footer_pictures!(part);
        this.refreshResourceUsage();
        return pictures;
      },
    }, own));
    this.lastPdf = Promise.allSettled([this.lastPdf, pdf]).then(() => {});
    return pdf;
  }

  /** Only a resource-limit overrun fails the session; a non-picture or
   * missing path rejects that getImage() call alone. */
  private imageFailure(error: unknown): unknown {
    const normalized = parseResourceLimitError(error) ?? error;
    if (normalized instanceof OoxmlResourceLimitError) {
      this.resourceFailure ??= normalized;
      this.metrics.fail(normalized);
    }
    return normalized;
  }

  close(): Promise<void> {
    if (this.closePromise) return this.closePromise;
    this.closed = true;
    this.closePromise = this.release();
    return this.closePromise;
  }

  private assertOpen(): void {
    if (this.closed) throw new Error('XLSX workbook session is closed');
    if (this.resourceFailure) throw this.resourceFailure;
  }

  private cleanupOperation(
    operation: ActiveWorksheetOperation,
    reason: 'closed' | 'request-error',
  ): Promise<void> {
    if (operation.cleanupPromise) return operation.cleanupPromise;
    operation.cleanupPromise = (async () => {
      let cleanupError: unknown;
      try {
        await this.worksheetPullClient.cancelAll(reason);
      } catch (error) {
        cleanupError = parseResourceLimitError(error) ?? error;
      }
      try {
        await this.pull.reset();
      } catch (error) {
        cleanupError ??= parseResourceLimitError(error) ?? error;
      }
      if (this.active === operation) this.active = undefined;
      if (cleanupError !== undefined) throw cleanupError;
    })();
    return operation.cleanupPromise;
  }

  private async release(): Promise<void> {
    let cleanupError: unknown;
    if (this.active) {
      try {
        await this.cleanupOperation(this.active, 'closed');
      } catch (error) {
        cleanupError = parseResourceLimitError(error) ?? error;
      }
    }
    this.transport.terminate();
    this.rawParts.clear();
    this.released = true;
    try {
      this.closeArchive();
    } catch (error) {
      cleanupError ??= parseResourceLimitError(error) ?? error;
    }
    if (cleanupError !== undefined) {
      this.metrics.fail(cleanupError);
      throw cleanupError;
    }
    this.metrics.checkpoint('workbook session closed', this.lastUsage);
    this.metrics.succeed({
      worksheets: this.completedWorksheets,
      'row-batches': this.rowBatches,
      rows: this.emittedRows,
    });
  }

  private requireSheetName(sheetIndex: number): string {
    const sheet = this.workbookIndex.workbook.sheets[sheetIndex];
    if (!sheet) throw new RangeError(`Sheet index ${sheetIndex} out of range`);
    return sheet.name;
  }
}

/** Materialize only the workbook metadata/index through the canonical owned
 * archive. No worksheet cursor is opened. */
export async function materializeXlsxWorkbookIndex(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenXlsxWorkbookOptions = {},
): Promise<ParsedWorkbook> {
  return usingOwnedSession(
    () => openXlsxWorkbook(buffer, options),
    async (session) => structuredClone(session.workbookIndex) as ParsedWorkbook,
  );
}

/** Materialize one caller-owned worksheet by sheet index. */
export async function materializeXlsxWorksheet(
  buffer: ArrayBuffer | Uint8Array,
  sheetIndex: number,
  options: OpenXlsxWorkbookOptions = {},
): Promise<Worksheet> {
  return usingOwnedSession(
    () => openXlsxWorkbook(buffer, options),
    async (session) => (await materializeWorksheetFromSession(session, sheetIndex)).worksheet,
  );
}

/** Materialize the complete workbook without reopening the package per sheet. */
export async function materializeXlsxWorkbook(
  buffer: ArrayBuffer | Uint8Array,
  options: OpenXlsxWorkbookOptions = {},
): Promise<MaterializedXlsxWorkbook> {
  return usingOwnedSession(
    () => openXlsxWorkbook(buffer, options),
    async (session) => {
      const policy = sessionWorksheetPolicy(session);
      const worksheets: Worksheet[] = [];
      let retainedUsage: WorksheetCacheUsage = {
        rows: 0, cells: 0, ownedUtf8Bytes: 0, jsonBytes: 0,
      };
      readsWholeWorkbook.add(session);
      for (let sheetIndex = 0; sheetIndex < session.sheetCount; sheetIndex += 1) {
        const materialized = await materializeWorksheetFromSession(session, sheetIndex);
        const nextUsage = addWorksheetCacheUsage(retainedUsage, materialized.usage, {}, policy);
        assertWorksheetCacheUsage(
          nextUsage,
          'materialize-workbook',
          undefined,
          materialized.resourceUsage,
          policy,
        );
        retainedUsage = nextUsage;
        worksheets.push(materialized.worksheet);
      }
      shareWorksheetCells(worksheets, formulaCellReaders.get(session)!);
      return {
        workbookIndex: structuredClone(session.workbookIndex) as ParsedWorkbook,
        worksheets: Object.freeze(worksheets),
      };
    },
  );
}

/** `pending`, or what `check` throws as soon as `signal` aborts: a call that waits for
 *  its turn need not wait for the one before it. Once it reads, it ends by itself when
 *  it has given the archive back. */
async function untilAborted(pending: Promise<void>, signal: AbortSignal, check: () => void): Promise<void> {
  let onAbort!: () => void;
  const aborted = new Promise<never>((_, reject) => {
    onAbort = () => { try { check(); } catch (error) { reject(error); } };
  });
  signal.addEventListener('abort', onAbort, { once: true });
  try {
    if (signal.aborted) onAbort();
    return await Promise.race([pending, aborted]);
  } finally {
    signal.removeEventListener('abort', onAbort);
  }
}

async function materializeWorksheetFromSession(
  session: XlsxWorkbookSession,
  sheetIndex: number,
  /** Called for every part of the sheet. What it throws ends the reading. */
  check?: () => void | Promise<void>,
): Promise<{
  worksheet: Worksheet;
  usage: WorksheetModelUsage & { jsonBytes: number };
  resourceUsage?: OoxmlResourceUsageSnapshot;
}> {
  const policy = sessionWorksheetPolicy(session);
  const rows: Row[] = [];
  let modelUsage: WorksheetModelUsage = { rows: 0, cells: 0, ownedUtf8Bytes: 0 };
  let retainedUsage: (WorksheetModelUsage & { jsonBytes: number }) | undefined;
  let terminal: Worksheet | undefined;
  let resourceUsage: OoxmlResourceUsageSnapshot | undefined;
  for await (const chunk of session.worksheetRows(sheetIndex)) {
    await check?.();
    resourceUsage = chunk.usage ?? resourceUsage;
    if (chunk.kind === 'rows') {
      const nextUsage = addWorksheetUsage(modelUsage, measureRows(chunk.rows, policy), policy);
      assertWorksheetModelUsage(
        nextUsage,
        'materialize-worksheet',
        undefined,
        resourceUsage,
        policy,
      );
      rows.push(...chunk.rows);
      modelUsage = nextUsage;
    } else {
      terminal = chunk.worksheet;
      bindWorksheetPolicy(terminal, policy);
      terminal.rows = terminal.parseError ? [] : rows;
      const measured = completeWorksheetUsage(
        terminal,
        terminal.parseError
          ? { rows: 0, cells: 0, ownedUtf8Bytes: 0 }
          : modelUsage,
        policy,
      );
      assertWorksheetModelUsage(
        measured,
        'materialize-worksheet',
        undefined,
        resourceUsage,
        policy,
      );
      assertWorksheetJsonBytes(
        measured.jsonBytes,
        'materialize-worksheet',
        undefined,
        resourceUsage,
        policy,
      );
      modelUsage = measured;
      retainedUsage = measured;
    }
  }
  if (!terminal || !retainedUsage) {
    throw new Error(`XLSX worksheet ${sheetIndex} did not produce a terminal model`);
  }
  return {
    // The coordinator decoded this terminal graph and the retained row units
    // exclusively for this materializer. Transfer ownership directly instead
    // of doubling the complete worksheet graph at the session boundary.
    worksheet: terminal,
    usage: retainedUsage,
    resourceUsage,
  };
}

function freezeRecursively<T>(value: T, seen = new WeakSet<object>()): DeepReadonly<T> {
  if (value === null || typeof value !== 'object') return value as DeepReadonly<T>;
  const object = value as object;
  if (seen.has(object)) return value as DeepReadonly<T>;
  seen.add(object);
  for (const child of Object.values(object)) freezeRecursively(child, seen);
  return Object.freeze(value) as DeepReadonly<T>;
}

function decodeUsage(bytes: Uint8Array): OoxmlResourceUsageSnapshot | undefined {
  try {
    return decodeOoxmlResourceUsage(bytes);
  } catch (error) {
    if (String(error).includes('worksheet cursor usage is unavailable')) return undefined;
    throw error;
  }
}

declare const __OOXML_MODEL_SOURCES__: boolean;
