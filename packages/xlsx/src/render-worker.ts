import {
  answerWorkerRecycle,
  isWorkerRecycleRequest,
  WorkerActivity, markRealmNotRecyclable } from '@silurus/ooxml-core/internal/worker-recycling';
import {
  DEFAULT_XLSX_WORKSHEET_POLICY,
  normalizeXlsxWorksheetPolicy,
  xlsxWorksheetPolicyForWasm,
  type NormalizedXlsxWorksheetPolicy,
} from './internal/worksheet-policy.js';
import { bindCellFontLanguage } from './internal/cell-font-language.js';
import { type CjkLang } from '@silurus/ooxml-core';
import { xlsxCjkFallback } from './font-requests.js';
/**
 * Render-capable worker entry: parse → font load → (lazy) per-sheet parse →
 * render, all worker-side; renders a sheet viewport into an OffscreenCanvas and
 * replies with a transferable ImageBitmap. Used by
 * XlsxWorkbook.load(src, { mode: 'worker' }); the slim parse-only worker.ts
 * stays untouched so main-mode users pay no bundle growth.
 *
 * Single-document contract: the proxy issues one `parse` and then renders. A
 * re-`parse` resets all per-document caches so a reused worker never serves
 * stale sheets / images.
 */
import init, { XlsxArchive, reinit } from './wasm/xlsx_parser.js';
import {
  bindMetafileFontDemand,
  bindMetafileFontFamilies,
  activeFontSet,
  createSymbolFaceOracleCache,
  decodeDataUrl,
  loadNativeRouteSentinels,
  normalizeLocalFontMetricFamily,
  probeFontFamilyPresence,
  releaseFontFaces,
  WasmParserHost,
  dropDecodedBitmapCache,
  dropSvgImageCache,
} from '@silurus/ooxml-core';
import { BoundedRawPartCache } from '@silurus/ooxml-core/internal/bounded-raw-part-cache';
import {
  archiveUnavailableError,
  decodeOoxmlResourceUsage,
  resourcePolicyForWasm,
  serializeWorkerError,
  loadWorkerRenderers,
  isWorkerSvgDecodeResponse,
  postOwnedImageBitmap,
  WorkerSvgDecodeClient,
  type LoadedWorkerRenderers,
  type PullSessionCommand,
  type PullSessionResponse,
  type WorkerSvgDecodeResponse,
} from '@silurus/ooxml-core/worker';
import { workerRenderDeps } from './worker-render-deps.js';
import { xlsxWorksheetShapeLineFamilies } from './font-requests.js';
import {
  FontSourceSession,
  InstalledFamilyExclusion,
  XlsxFontDemand,
  declaredFontSubstitutions,
  metafileFontDemand,
} from './font-source-load.js';
import { assertFontSourceDescriptors, WorkerFontResolverClient, type FontSourceDescriptor } from '@silurus/ooxml-core/internal/font-sources';
import { resolveSharedStringRows } from './shared-strings.js';
import {
  addWorksheetCacheUsage,
  assertWorksheetCacheUsage,
  measureWorksheet,
  type WorksheetCacheUsage,
} from './worksheet-resource-limits.js';
import type { ParsedWorkbook, Worksheet } from './types.js';
import { bindWorksheetPolicy } from './worksheet-policy-context.js';
import { WorksheetViewProjectionCache } from './worker-protocol.js';
import { FormulaCells } from './formula-cells.js';
import { evictWorkerWorksheets } from './internal/worksheet-cache.js';
import { readXlsxArchiveBootstrap, type XlsxArchiveBootstrap } from './internal/archive-bootstrap-source.js';
import type { RenderWorkerRequest, RenderWorkerResponse } from './worker-protocol.js';
import { isWorksheetPullCommand, WorksheetPullWorker } from './worksheet-pull-source-worker.js';
import type { WorkerWorksheetSourceOwner, WorkerWorksheetArchive } from './internal/worker-worksheet-source.js';

// RB6: self-poison + auto-respawn. A trap during parse / per-sheet parse / image
// read recycles the instance so the next workbook renders on clean linear
// memory. The host owns the `XlsxArchive` handle (`host.archive`): copies the
// file into WASM ONCE; the workbook / sharedStrings / theme parts are parsed
// ONCE and reused by every worksheet cursor. Freed + replaced on a new workbook,
// freed + nulled by the host on a trap.
const host = new WasmParserHost<XlsxArchive>(init, {
  freeArchive: (a) => a.free(),
  // RB6 recovery must re-instantiate, not re-`init` (a no-op against the
  // wasm-bindgen singleton). `reinit` forces fresh linear memory after a trap.
  reinit,
});
let source: WorkerWorksheetSourceOwner<XlsxArchive> | undefined;
function executeArchive<T>(operation: (archive: WorkerWorksheetArchive) => T): T {
  if (source) return source.execute(operation);
  const archive = host.archive;
  if (!archive) throw archiveUnavailableError('Workbook not loaded');
  return host.run(() => operation(archive));
}
function sourceUsage(): Uint8Array | undefined {
  return source ? source.resourceUsage() : host.run(() => host.archive?.resource_usage());
}
// This render worker holds one workbook at a time. Both load requests replace
// its regional format, which is passed explicitly to rendering and font demand.
let regionalFormat = 'en-US';
let cjkFallback: CjkLang = 'jp';
let japaneseCellFonts = false;
let workbook: ParsedWorkbook | null = null;
let archiveBacked = false;
/** Normalized worksheet policy of the current document. Replaced only when a
 *  new document begins, after the previous pull session was reset. */
let worksheetPolicy: NormalizedXlsxWorksheetPolicy = DEFAULT_XLSX_WORKSHEET_POLICY;
let renderers: LoadedWorkerRenderers = {};
/** Every font operation started during parse settles before its load response.
 *  Retained faces are released on replacement or unpublished parse failure. */
let fontsLoaded: Promise<unknown> = Promise.resolve();
/** The route sentinels this workbook's symbol oracle measures with. */
let sentinelFaces: FontFace[] = [];
/** This workbook's font-source session (LoadOptions.fonts) in self.fonts, its
 * incremental demand and installed-family probe; reset with every parse and
 * on a failed parse, and gone with the worker. */
let fontSources: FontSourceSession | null = null;
let fontDemand: XlsxFontDemand | null = null;
let installedFamilies: InstalledFamilyExclusion | null = null;
/** Serialises worksheet demand deltas so every render waits for the faces
 * any concurrent render demanded before it. */
let fontSourceTail: Promise<void> = Promise.resolve();
/** Shape-line faces (shape-office-line.ts) proven present in this realm, and
 * every face whose probe completed, by normalized family name. */
let installedShapeFamilies = new Set<string>();
let checkedShapeFamilies = new Set<string>();
let shapeFontLoads = new WeakMap<Worksheet, Promise<void>>();
/** Symbol-code verdicts across this workbook's renders, kept while the worker
 * realm's faces are unchanged (core createSymbolFaceOracleCache); replaced
 * with every parse. */
let symbolFaces = createSymbolFaceOracleCache();
let shapeFontLoadQueue: Promise<void> = Promise.resolve();

function startFontLoad(parsed: ParsedWorkbook, sources: readonly FontSourceDescriptor[]): void {
  // Each load-time resource is owned and awaited by parse. Sequential adoption
  // also lets parse cleanup release earlier faces if the next loader rejects.
  fontsLoaded = (async () => {
    if (sources.length > 0) {
      // Same demand, probe and session as main mode, registered into self.fonts.
      fontDemand = new XlsxFontDemand(parsed, cjkFallback, declaredFontSubstitutions(sources), regionalFormat);
      installedFamilies = new InstalledFamilyExclusion();
      fontSources = new FontSourceSession({ sources, ...fontResolverClient.sessionOptions });
      const delta = fontDemand.take();
      if (delta) await fontSources.ensure(await installedFamilies.exclude(delta));
    }
    // The symbol-font oracle of each render asks the worker realm's painting
    // context through the route sentinels (core symbol-face.ts); released
    // with the parse.
    const sentinels = await loadNativeRouteSentinels(activeFontSet()).catch(() => null);
    sentinelFaces = sentinels ?? [];
  })();
}
const sheetCache = new Map<number, Worksheet>();
const provisionalSheets = new Map<number, Worksheet>();
const viewProjectionCache = new WorksheetViewProjectionCache();
const sheetCacheUsage = new Map<number, WorksheetCacheUsage>();
let formulaCells = new FormulaCells(worksheetPolicy.worksheet);
let retainedSheetUsage: WorksheetCacheUsage = {
  rows: 0, cells: 0, ownedUtf8Bytes: 0, jsonBytes: 0,
};
// Fetched image *bytes* (as Blobs) keyed by zip path. Twin of the docx render
// worker's raw cache. Cleared on re-parse so a reused worker never serves a
// stale file's image.
let rawParts = BoundedRawPartCache.forPackage();
// Keep the renderer and its orchestrator behind explicit module boundaries. The
// production worker is flattened into one self-contained asset, and a static
// function import can otherwise be hoisted past the initializers of shared draw
// dependencies that are also reached by optional renderers. Awaiting the modules
// preserves ESM initialization order, so the shared border dash tables and
// pattern-fill caches exist before the first bordered or filled cell is stroked.
const rendererModule = import('./renderer.js');
const orchestratorModule = import('./render-orchestrator.js');
const delimitedTextModule = import('./delimited-text.js');
// These imports start once per worker realm and their settled promises are
// reused by every later document, so a failed import would outlive its
// document in a recycled worker: such a realm is not reused.
for (const pending of [rendererModule, orchestratorModule, delimitedTextModule]) pending.catch(() => markRealmNotRecyclable());
let worksheetLimitScale = 1;

const worksheetPull = new WorksheetPullWorker(
  () => source?.cursor() ?? host.archive,
  (sheetIndex, worksheet, measured, resourceUsage) => {
    const previous = sheetCache.get(sheetIndex);
    const previousUsage = sheetCacheUsage.get(sheetIndex);
    const nextUsage = addWorksheetCacheUsage(
      retainedSheetUsage, measured, previousUsage, worksheetPolicy,
    );
    assertWorksheetCacheUsage(
      nextUsage,
      'get-worksheet-worker',
      undefined,
      resourceUsage,
      worksheetPolicy,
    );
    bindWorksheetPolicy(worksheet, worksheetPolicy);
    bindCellFontLanguage(worksheet, japaneseCellFonts);
    sheetCache.set(sheetIndex, worksheet);
    return {
      commit: () => {
        retainedSheetUsage = nextUsage;
        sheetCacheUsage.set(sheetIndex, measured);
      },
      rollback: () => {
        if (sheetCache.get(sheetIndex) !== worksheet) return;
        if (previous) sheetCache.set(sheetIndex, previous);
        else sheetCache.delete(sheetIndex);
      },
    };
  },
  (operation) => {
    return executeArchive(operation);
  },
  (rows) => {
    if (workbook) resolveSharedStringRows(rows, workbook.sharedStrings);
  },
  {
    preview: (sheetIndex, worksheet) => {
      bindWorksheetPolicy(worksheet, worksheetPolicy);
      bindCellFontLanguage(worksheet, japaneseCellFonts);
      provisionalSheets.set(sheetIndex, worksheet);
      sheetCache.set(sheetIndex, worksheet);
    },
    stop: (sheetIndex) => {
      const preview = provisionalSheets.get(sheetIndex);
      provisionalSheets.delete(sheetIndex);
      if (preview && sheetCache.get(sheetIndex) === preview) sheetCache.delete(sheetIndex);
    },
  },
  () => worksheetPolicy,
);

const rawPost = (msg: unknown, transfer?: Transferable[]) =>
  (self.postMessage as (m: unknown, t?: Transferable[]) => void)(msg, transfer);
const post = (msg: RenderWorkerResponse | PullSessionResponse<ArrayBuffer, number>, transfer?: Transferable[]) =>
  rawPost(msg, transfer);
const svgDecodeClient = new WorkerSvgDecodeClient(rawPost);
/** Runs `fontResolver` sources on main (core `resolver-bridge.ts`); reset
 * whenever the workbook's session is reset, so a reply for a released session
 * is dropped. */
const fontResolverClient = new WorkerFontResolverClient(rawPost);

/** In-worker image-byte loader (twin of the docx render-worker `getImage`). The
 *  orchestrator's `fetchImage` routes here in worker mode, so image bytes are
 *  read straight from the retained archive with no main-thread round-trip.
 *  Mime travels on the element, so the caller supplies it. */
function getImage(path: string, mimeType: string): Promise<Blob> {
  return rawParts.get(path, mimeType, async () => {
    const bytes = executeArchive((archive) => archive.extract_image(path));
    return new Blob([bytes as BlobPart], { type: mimeType });
  });
}

/**
 * Drop the current workbook's state: what a failed parse leaves behind it, and
 * what a recycle (core recycling-pool.ts) drops before the worker waits for
 * its next owner. Font loads must have settled: they write the state dropped
 * here.
 */
function dropWorkbook(): void {
  try { source?.closeModelSource(); } catch {}
  source = undefined;
  try { host.run(() => host.disposeArchive()); } catch {}
  try { releaseFontFaces(sentinelFaces); } catch {}
  symbolFaces.dispose();
  symbolFaces = createSymbolFaceOracleCache();
  try { fontSources?.release(); } catch {}
  fontSources = null;
  fontResolverClient.reset();
  fontDemand = null;
  installedFamilies = null;
  fontSourceTail = Promise.resolve();
  sentinelFaces = [];
  installedShapeFamilies = new Set();
  checkedShapeFamilies = new Set();
  shapeFontLoads = new WeakMap();
  shapeFontLoadQueue = Promise.resolve();
  fontsLoaded = Promise.resolve();
  workbook = null;
  archiveBacked = false;
  sheetCache.clear();
  provisionalSheets.clear();
  viewProjectionCache.clear();
  sheetCacheUsage.clear();
  formulaCells = new FormulaCells(worksheetPolicy.worksheet);
  retainedSheetUsage = { rows: 0, cells: 0, ownedUtf8Bytes: 0, jsonBytes: 0 };
  dropDecodedBitmapCache(getImage);
  dropSvgImageCache(getImage);
  rawParts.clear();
}

// A destroyed owner's worker is reset and offered to the next workbook (core
// recycling-pool.ts). Font loads run outside any handler, so the reset
// releases their session, waits for them, and only then drops the state they
// write.
const activity = new WorkerActivity();
const answerRecycle = (message: Parameters<typeof answerWorkerRecycle>[0]): Promise<void> => answerWorkerRecycle(message, {
  hosts: [host],
  activity,
  reset: async () => {
    // The renderer imports started with the realm; a pending one could
    // still fail after the next owner took the worker. Settle them first
    // (the pool's deadline bounds a stalled import), so a failure has
    // vetoed reuse before this answer.
    await Promise.allSettled([rendererModule, orchestratorModule, delimitedTextModule]);
    // Rejects SVG decodes the old document still awaits; a late reply
    // finds no waiter and its bitmap is closed (decode ids never repeat).
    svgDecodeClient.dispose();
    // Rendering binds this document's font session to the module-level
    // image getter; the next owner must not inherit it.
    bindMetafileFontFamilies(getImage, undefined);
    bindMetafileFontDemand(getImage, undefined);
    await worksheetPull.reset();
    try { fontSources?.release(); } catch {}
    await fontsLoaded.catch(() => undefined);
    await shapeFontLoadQueue.catch(() => undefined);
    dropWorkbook();
    (await orchestratorModule.catch(() => undefined))?.clearPatternCache();
    worksheetPolicy = DEFAULT_XLSX_WORKSHEET_POLICY;
    worksheetLimitScale = 1;
  },
  post: rawPost,
});

// Returns the handler's promise for in-process callers (tests); a Worker
// ignores it. A recycle request is answered here; every other message runs
// as tracked activity, which a recycle waits for.
self.onmessage = (e: MessageEvent<
  RenderWorkerRequest | PullSessionCommand<number> | WorkerSvgDecodeResponse
>): Promise<unknown> => {
  if (isWorkerRecycleRequest(e.data)) return answerRecycle(e.data);
  return activity.run(async () => {
    const req = e.data;

    if (isWorkerSvgDecodeResponse(req)) {
      svgDecodeClient.accept(req);
      return;
    }
    if (fontResolverClient.accept(req)) return;
    if (isWorksheetPullCommand(req)) {
      await worksheetPull.dispatchSafely(req, post);
      return;
    }
    if (req.type === 'init') {
      host.setWasmInput(decodeDataUrl(req.wasmUrl) ?? req.wasmUrl);
      return;
    }
    if (req.type === 'releaseViewProjection') {
      viewProjectionCache.release(req.projectionId);
      return;
    }
    if (req.type === 'evictWorksheets') {
      try {
        retainedSheetUsage = evictWorkerWorksheets(
          req.sheetIndices, sheetCache, sheetCacheUsage, retainedSheetUsage, viewProjectionCache,
          worksheetPolicy,
        );
        post({ type: 'worksheetsEvicted', id: req.id });
      } catch (error) {
        post({ type: 'error', id: req.id, ...serializeWorkerError(error) });
      }
      return;
    }
    const id = req.id;
    if (req.type === 'openSheetSession') worksheetPull.reserveOpen(req);
    let ownsParseResources = false;
    try {
      if (req.type === 'openSheetSession') {
        if (!archiveBacked) throw new Error('Worksheet is already materialized');
        if (!source) await host.ensureReady();
        if (source?.cursor() ?? host.archive) executeArchive((archive) => archive.assert_healthy());
        await worksheetPull.open(req.sheetIndex, req.sheetName, req, worksheetLimitScale);
        await worksheetPull.postOpenedSafely(
          req,
          () => post({
            type: 'sheetSessionOpened',
            id,
            sessionId: req.sessionId,
            operationId: req.operationId,
            generation: req.generation,
          }),
          (error) => post({ type: 'error', id, ...serializeWorkerError(error) }),
        );
        return;
      }
      // Normalize before any host/source/reset effect so invalid options leave
      // the current document (and any source claim) untouched.
      const requestPolicy = req.type === 'parse' || req.type === 'parseDelimitedText'
        ? normalizeXlsxWorksheetPolicy({ xlsxWorksheetLimits: req.worksheetPolicy?.worksheet })
        : undefined;
      if (req.type === 'parse' || req.type === 'parseDelimitedText') {
        await worksheetPull.reset();
      }
      const runRequest = async (): Promise<void> => {
      if ((req.type === 'parse' && !req.source)
        || (req.type !== 'parseDelimitedText' && archiveBacked && !source)) await host.ensureReady();
      if (req.type !== 'parse' && req.type !== 'parseDelimitedText' && (source?.cursor() ?? host.archive)) {
        executeArchive((archive) => archive.assert_healthy());
      }
      if (req.type === 'parse' || req.type === 'parseDelimitedText') {
        worksheetLimitScale = req.type === 'parse' ? req.resourcePolicy.internalLimitScale : (req.internalLimitScale ?? 1);
        // A re-parse starts a fresh document: drop any cached sheets / images so
        // we never serve stale data from a previous load. `imageCache` is now a
        // pure lookup map into the shared, per-`getImage` core caches (base raster,
        // duotone recolour, SVG); clearing it drops lookup references, and dropping
        // the three shared caches keyed by the module-level `getImage` closure
        // releases the GPU-backed ImageBitmaps and SVG object URLs AND prevents the
        // next document from being served a stale bitmap for an identically-named
        // zip path. Symmetric with XlsxWorkbook.destroy() and the docx/pptx render
        // workers (issue #781).
        cjkFallback = req.cjkFallback ?? 'jp';
        regionalFormat = req.regionalFormat;
        japaneseCellFonts = req.japaneseCellFonts === true;
        // Descriptors crossed the realm boundary: validate them as strictly as
        // the factories did (TypeError / font-source-limit reject the parse).
        const sources: readonly FontSourceDescriptor[] = req.fonts === undefined ? [] : assertFontSourceDescriptors(req.fonts);
        await fontsLoaded;
        await shapeFontLoadQueue;
        ownsParseResources = true;
        fontSources?.release();
        fontSources = null;
        fontResolverClient.reset();
        fontDemand = null;
        installedFamilies = null;
        fontSourceTail = Promise.resolve();
        releaseFontFaces(sentinelFaces);
        sentinelFaces = [];
        installedShapeFamilies = new Set();
        checkedShapeFamilies = new Set();
        shapeFontLoads = new WeakMap();
        shapeFontLoadQueue = Promise.resolve();
        symbolFaces.dispose();
        symbolFaces = createSymbolFaceOracleCache();
        sheetCache.clear();
        viewProjectionCache.clear();
        sheetCacheUsage.clear();
        retainedSheetUsage = { rows: 0, cells: 0, ownedUtf8Bytes: 0, jsonBytes: 0 };
        dropDecodedBitmapCache(getImage);
        dropSvgImageCache(getImage);
        rawParts.clear();
        rawParts = BoundedRawPartCache.forPackage(worksheetLimitScale);
        if (requestPolicy) worksheetPolicy = requestPolicy;
        formulaCells = new FormulaCells(worksheetPolicy.worksheet);
        renderers = await loadWorkerRenderers(req.renderers);
        if (req.type === 'parseDelimitedText') {
          source?.closeModelSource();
          source = undefined;
          host.disposeArchive();
          archiveBacked = false;
          const { parseDelimitedWorksheet } = await delimitedTextModule;
          const parsed = parseDelimitedWorksheet(req.data, req.options, worksheetPolicy, worksheetLimitScale);
          bindWorksheetPolicy(parsed.worksheet, worksheetPolicy);
          bindCellFontLanguage(parsed.worksheet, japaneseCellFonts);
          const measured = measureWorksheet(parsed.worksheet, worksheetPolicy);
          assertWorksheetCacheUsage(
            measured, 'parse-delimited-text-worker', undefined, undefined, worksheetPolicy,
          );
          workbook = parsed.workbook;
          cjkFallback = xlsxCjkFallback(workbook, cjkFallback);
          retainedSheetUsage = measured;
          sheetCache.set(0, parsed.worksheet);
          sheetCacheUsage.set(0, measured);
          startFontLoad(parsed.workbook, sources);
          await fontsLoaded;
          const worksheetJson = new TextEncoder()
            .encode(JSON.stringify(parsed.worksheet)).buffer as ArrayBuffer;
          post({
            type: 'delimitedTextParsed',
            id,
            workbook,
            worksheetJson,
          }, [worksheetJson]);
          return;
        }
        archiveBacked = true;
        source?.closeModelSource();
        source = undefined;
        let bootstrap: XlsxArchiveBootstrap<ParsedWorkbook>;
        if (req.source) {
          host.disposeArchive();
          if (!req.sourceOwnerUrl) throw new TypeError('XLSX source owner URL is missing');
          const { WorkerWorksheetSourceOwner } = await import(/* @vite-ignore */ req.sourceOwnerUrl) as typeof import('./internal/worker-worksheet-source.js');
          const owner = new WorkerWorksheetSourceOwner(host);
          source = owner;
          // This worker owns the renderer, so it measures the model source's
          // Normal font with the same computeMdw that sizes the painted grid.
          const { computeMdw } = await rendererModule;
          await owner.openModelSource(
            new Uint8Array(req.data),
            req.source,
            (font) => computeMdw(
              font.family,
              font.sizePt,
              // Measured while the model source opens, before this workbook's
              // font sources are known: no source substitution yet.
              undefined,
              font.bold ? 700 : 400,
              font.italic ? 'italic' : 'normal',
              undefined,
              undefined,
              undefined,
              { family: font.fontFamily, charset: font.charset },
            ),
            req.sourceTransfer,
            { resourcePolicy: req.resourcePolicy, worksheetPolicy },
          );
          bootstrap = readXlsxArchiveBootstrap(
            () => JSON.parse(new TextDecoder().decode(
              owner.execute((archive) => archive.parse()),
            )) as ParsedWorkbook,
            () => owner.resourceUsage(),
          );
        } else {
          const [maxEntry, maxTotal, maxEntries, internalLimitScale] = resourcePolicyForWasm(req.resourcePolicy);
          // Keep construction and parse in the same host.run as the ordinary
          // OOXML worker on main. Both operations share one trap boundary.
          bootstrap = readXlsxArchiveBootstrap(
            () => host.run(() => {
              const archive = new XlsxArchive(
                new Uint8Array(req.data), maxEntry, maxTotal, maxEntries, internalLimitScale,
              );
              host.setArchive(archive);
              archive.set_worksheet_limits(...xlsxWorksheetPolicyForWasm(worksheetPolicy));
              return JSON.parse(new TextDecoder().decode(archive.parse())) as ParsedWorkbook;
            }),
            () => host.run(() => host.archive!.resource_usage()),
          );
        }
        workbook = bootstrap.workbook;
        const maximumDigitWidth = source?.maximumDigitWidth;
        if (maximumDigitWidth !== undefined) workbook.layoutMetrics = { maximumDigitWidth };
        cjkFallback = xlsxCjkFallback(workbook, cjkFallback);
        startFontLoad(workbook, sources);
        await fontsLoaded;
        post({ type: 'parsed', id, workbook, usage: bootstrap.usage });
        return;
      }
      if (req.type === 'renderViewport') {
        if (!workbook) throw new Error('Workbook not loaded');
        await fontsLoaded;
        const { inheritSheetRenderCache, markAutoRowHeightsPrepared } = await rendererModule;
        const { renderWorksheetViewport } = await orchestratorModule;
        const ws = sheetCache.get(req.sheetIndex);
        if (!ws) throw new Error('Worksheet is not loaded through its pull session');
        let sheetFonts = shapeFontLoads.get(ws);
        if (!sheetFonts) {
          // Different sheets may be rendered concurrently. Serialize their
          // shape-face probes so a face whose probe completed is probed once,
          // while one the realm could not judge can be retried later.
          sheetFonts = shapeFontLoadQueue.then(async () => {
            const families = xlsxWorksheetShapeLineFamilies(ws)
              .filter((family) => !checkedShapeFamilies.has(normalizeLocalFontMetricFamily(family)));
            if (families.length === 0) return;
            const presence = await probeFontFamilyPresence(families);
            for (const key of presence.installed) installedShapeFamilies.add(key);
            for (const key of presence.checked) checkedShapeFamilies.add(key);
          });
          shapeFontLoadQueue = sheetFonts.catch(() => {});
          shapeFontLoads.set(ws, sheetFonts);
        }
        await sheetFonts;
        if (fontDemand && fontSources && installedFamilies) {
          // This worksheet's font-source delta: its drawings once, and rows not
          // demanded yet (a provisional sheet's rows keep growing).
          fontDemand.worksheetParts(ws);
          fontDemand.newRowsOf(ws);
          const delta = fontDemand.take();
          const session = fontSources, installed = installedFamilies;
          const ready = fontSourceTail.then(async () => {
            if (delta) await session.ensure(await installed.exclude(delta));
          });
          fontSourceTail = ready.catch(() => undefined);
          await ready;
        }
        // Apply view-only size mutations to a render-local projection. Multiple
        // viewers may share this worker cache while retaining different outline
        // and resize state, so the cached worksheet itself must stay unchanged.
        const { sizeOverrides, ...renderOpts } = req.opts;
        for (let request; (request = formulaCells.request(ws));) {
          const wanted = request;
          formulaCells.add(ws, executeArchive((current) => current.formula_cells!(...wanted)));
        }
        const projected = viewProjectionCache.resolve(
          ws,
          req.sheetIndex,
          req.viewProjection,
          sizeOverrides,
        );
        const renderWorksheet = projected.worksheet;
        if (projected.created) inheritSheetRenderCache(ws, renderWorksheet, workbook.styles);
        if (req.viewProjection?.autoRowHeightsPrepared) {
          markAutoRowHeightsPrepared(renderWorksheet);
        }
        // The orchestrator resizes it. A caller-transferred surface keeps the
        // caller's inherited canvas language; a request without one keeps a
        // local surface.
        const canvas = req.canvas ?? new OffscreenCanvas(1, 1);
        if (renderWorksheet.parseError && req.opts.errorPlaceholderText?.state === 'resolve-on-main') {
          // #1974: the caller's function runs on the main thread only. Reply
          // once without painting; main resolves after admitting this terminal.
          post({ type: 'errorPlaceholderRequired', id, sheetIndex: req.sheetIndex });
          return;
        }
        // Metafile pictures paint their text with the served faces too, and
        // load the scalars it paints before they play.
        bindMetafileFontFamilies(getImage, fontSources?.loaded);
        bindMetafileFontDemand(getImage, fontSources ? metafileFontDemand(fontSources) : undefined);
        await renderWorksheetViewport(
          { ...workerRenderDeps(renderWorksheet, workbook.styles, renderers), cjkFallback, regionalFormat },
          canvas,
          req.viewport,
          // Supply the in-worker byte loader so embedded images decode straight
          // from the retained archive (no main-thread round-trip). Pass the
          // viewer's MDW through the render bind: seeding GridGeometry before
          // that bind is ineffective because the worker's FontFaceSet can
          // invalidate it on first use.
          { ...renderOpts, authoritativeMdw: req.layoutMetrics?.maximumDigitWidth
            ?? workbook?.layoutMetrics?.maximumDigitWidth,
            installedFontFamilies: installedShapeFamilies, fontSources: fontSources?.loaded, symbolFaces, fetchImage: getImage },
          svgDecodeClient.decode,
        );
        const bitmap = canvas.transferToImageBitmap();
        postOwnedImageBitmap(post, { type: 'viewportRendered', id, bitmap });
        return;
      }
      if (req.type === 'extractImage') {
        // Worker render mode decodes images in-worker via the getImage closure;
        // this arm exists only for protocol parity with worker.ts. Raw bytes are
        // read straight from the retained archive (no mime needed for a byte
        // transfer).
        // wasm-bindgen returns an owned full-span Uint8Array; transfer its
        // standalone buffer directly, matching the parse worker contract.
        const bytes = executeArchive((current) => source
          ? source.copyBytes(current.extract_image(req.path))
          : current.extract_image(req.path).buffer as ArrayBuffer);
        post({ type: 'imageExtracted', id, bytes }, [bytes]);
        return;
      }
      if (req.type === 'readFormulaCells') {
        const bytes = executeArchive((current) => current.formula_cells!(...req.request).buffer as ArrayBuffer);
        post({ type: 'imageExtracted', id, bytes }, [bytes]);
        return;
      }
      if (req.type === 'resourceUsage') {
        const archive = source?.cursor() ?? host.archive;
        if (!archive) throw new Error('Workbook not loaded');
        const bytes = sourceUsage();
        post({
          type: 'resourceUsage',
          id,
          usage: bytes === undefined ? undefined : decodeOoxmlResourceUsage(bytes),
        });
        return;
      }
      if (req.type === 'toMarkdown') {
        // Project the retained archive to markdown, straight from the handle the
        // worker already holds (same source as worker.ts's parse-mode arm).
        const archive = source?.cursor() ?? host.archive;
        if (!archive) throw new Error('Workbook not loaded');
        const markdown = source ? source.toMarkdown() : host.run(() => host.archive!.to_markdown());
        post({ type: 'markdownRendered', id, markdown });
        return;
      }
      };
      if (req.type === 'renderViewport' && provisionalSheets.has(req.sheetIndex)) {
        await runRequest();
      } else {
        await worksheetPull.run(runRequest);
      }
    } catch (err) {
      if (req.type === 'openSheetSession') worksheetPull.abandonOpen(req.sessionId);
      if (ownsParseResources) dropWorkbook();
      try {
        post({ type: 'error', id, ...serializeWorkerError(err) });
      } catch {
        // Preserve cleanup and avoid an unhandled async worker rejection when
        // even the plain fallback response cannot be delivered.
      }
    }
  });
};
