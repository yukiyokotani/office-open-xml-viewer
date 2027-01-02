import {
  answerWorkerRecycle,
  isWorkerRecycleRequest,
  WorkerActivity,
} from '@silurus/ooxml-core/internal/worker-recycling';
import {
  bindMetafileFontDemand,
  bindMetafileFontFamilies,
  activeFontSet,
  createNamedFamilyOracle,
  type NamedFamilyOracle,
  loadNativeRouteSentinels,
  probeFontFamilyPresence,
} from '@silurus/ooxml-core';
import { admitDocxNativeRouteLines, type DocxNativeRouteLine } from './native-route-line-metrics.js';
import { normalizeDocxParserError } from './internal/parser-errors.js';
import type { LayoutDiagnostic } from './layout/types.js';
/**
 * Render-capable worker entry: parse → font preload → paginate, all
 * worker-side; renders pages into an OffscreenCanvas and replies with
 * transferable ImageBitmaps. Used by DocxDocument.load(src, { mode: 'worker' });
 * the slim parse-only worker.ts stays untouched so main-mode users pay no
 * bundle growth.
 *
 * Single-document contract: the proxy issues one `parse` and then renders.
 */
import init, { DocxArchive, reinit } from './wasm/docx_parser.js';
import {
  decodeDataUrl,
  releaseFontFaces,
  unregisterEmbeddedFonts,
  WasmParserHost,
  dropDecodedBitmapCache,
  dropSvgImageCache,
} from '@silurus/ooxml-core';
import { BoundedRawPartCache } from '@silurus/ooxml-core/internal/bounded-raw-part-cache';
import type { OoxmlResourceUsageSnapshot } from '@silurus/ooxml-core';
import {
  archiveUnavailableError,
  decodeOoxmlResourceUsage,
  PULL_SESSION_PROTOCOL,
  resourcePolicyForWasm,
  serializeWorkerError,
  loadWorkerRenderers,
  isWorkerSvgDecodeResponse,
  postOwnedImageBitmap,
  WorkerSvgDecodeClient,
  type LoadedWorkerRenderers,
  type PullSessionResponse,
  type WorkerSvgDecodeResponse,
} from '@silurus/ooxml-core/worker';
import { prepareMathRuns, renderLayoutSourceToCanvas } from './renderer';
import { createLayoutServices, nativeRouteLineRequests } from './layout-runtime.js';
import { declaredFontSubstitutions, docxFontPresenceFamilies } from './font-plan.js';
import { completeDocxFontPresence, docxFontDemandCandidates, docxFontFamilyPlan, docxFontPresence } from './font-demand-plan.js';
import { loadDocxFontSources, metafileFontDemand, type DocxLoadedFontSources } from './font-source-load.js';
import {
  prepareServedFaceLines,
  servedFaceLineRequests,
  type ServedFaceLineMeasurement,
} from './served-face-lines.js';
import { assertFontSourceDescriptors, chartFontSubstitutions, WorkerFontResolverClient, type FontSourceDescriptor } from '@silurus/ooxml-core/internal/font-sources';
import { loadEmbeddedFonts } from './embedded-fonts';
import type {
  RenderWorkerResponse,
  RenderWorkerWireRequest,
  DocumentLayoutPartial,
  DocumentMeta,
} from './worker-protocol';
import { layoutSourceModelAdapterFromOwnedModel } from './layout-source-model-adapter.js';
import { blocksBackOf } from './layout/paragraph-parts.js';
import { layoutSourceStoreOf, textAdvanceLookupOf } from './layout/runtime-state.js';
import { reloadParagraphSessionOf } from './layout/reload-paragraph-cache.js';
import { errorPageLayoutReady } from './layout/document-layout-variants.js';
import {
  retainRenderWorkerDocumentLayout,
  type RetainedRenderWorkerDocumentLayout,
} from './render-worker-layout.js';
import { paginateRenderWorkerDocumentProgressively } from './render-worker-progressive.js';
import { PaginationAbortError } from './layout/pagination-scheduler.js';
import { normalizeLayoutOptions } from './layout/options.js';
import { documentOutlineForView } from './outline.js';
import { locateDocxPlaces } from './places.js';
import { placeLayoutAccess } from './place-layout-access.js';
import { containerText } from '@silurus/ooxml-core';
import { textRunsForSelectedPage } from './text-run-projection.js';
import { collectSelectedDocxElementContexts, hitTestSelectedDocxElementContext } from './element-context.js';
import { documentRenderCapabilities } from './vertical-render-capability.js';
import {
  renderWorkerLayoutMeta,
  renderWorkerCommentAnchors,
  projectRenderWorkerLayoutMeta,
  type RenderWorkerReviewIndexInput,
} from './render-worker-metadata.js';
import { materializeDocumentPullOwnedModelsSession } from './document-pull-client.js';
import { clampPartFailureMessage } from '@silurus/ooxml-core/internal/part-failures';
import {
  createLocalDocumentPullTransport,
  DocumentPullWorker,
  isDocumentPullCommand,
  MaterializedDocumentCursorArchive,
} from './document-pull-worker.js';
import {
  type WorkerDocumentSourceOwner,
  type WorkerDocumentArchive,
  type DocxModelSourceViewDefaults,
} from './internal/worker-document-source.js';

// RB6: self-poison + auto-respawn. A trap during parse (or an in-worker image /
// embedded-font read) recycles the instance so the next document renders on
// clean linear memory. The host owns the `DocxArchive` handle (`host.archive`).
const host = new WasmParserHost<DocxArchive>(init, {
  freeArchive: (a) => a.free(),
  // RB6 recovery must re-instantiate, not re-`init` (a no-op against the
  // wasm-bindgen singleton). `reinit` forces fresh linear memory after a trap.
  reinit,
});
let sourceOwner: WorkerDocumentSourceOwner<DocxArchive> | undefined;
function executeArchive<T>(operation: (archive: WorkerDocumentArchive) => T): T {
  if (sourceOwner) return sourceOwner.execute(operation);
  const archive = host.archive;
  if (!archive) throw archiveUnavailableError('No docx loaded');
  return host.run(() => operation(archive));
}
function sourceUsage(): Uint8Array | undefined {
  if (sourceOwner) return sourceOwner.resourceUsage();
  const archive = host.archive;
  if (!archive) throw new Error('No docx loaded');
  return host.run(() => archive.resource_usage());
}
const documentPull = new DocumentPullWorker(
  () => sourceOwner?.cursor() ?? host.archive,
  (operation) => executeArchive(operation),
);
let documentGeneration = 0;
let parseGeneration = 0;
let fallbackPull: DocumentPullWorker | null = null;
let doc: RetainedRenderWorkerDocumentLayout | null = null;
/** Compact model-derived inputs needed to re-project variant-specific review
 * anchor geometry. The complete parser/public model is not retained. */
let reviewIndexInput: RenderWorkerReviewIndexInput | null = null;
/** Cancels a still-running progressive drain when a new `parse` supersedes it.
 *  The host's `destroy()` terminates the worker outright, so this covers only
 *  the re-parse path — where the worker survives and would otherwise keep
 *  paginating a document nobody is holding any more. */
let layoutAbort: AbortController | null = null;
/** Floor between `layoutProgress` posts. `onProgress` fires at EVERY pagination
 *  suspension point; forwarding each one would flood the wire with messages the
 *  host can only render one of per frame. */
const LAYOUT_PROGRESS_POST_INTERVAL_MS = 100;
let renderers: LoadedWorkerRenderers = {};
/** This document's font-source session (LoadOptions.fonts) in self.fonts. */
let fontSourceSession: DocxLoadedFontSources['session'] | null = null;
/** The unscoped substitutions it loaded, painted by chart text. */
// The worker owns one document session. An accepted parse replaces its tag.
let regionalFormat = 'en-US';
let chartFontSubstitutionsOfDoc: Readonly<Record<string, string>> | undefined;
let embeddedFontFaces: FontFace[] = [];
let fontDiagnostics: readonly LayoutDiagnostic[] = [];
// Each registration owns a retain, even when both groups contain the same sentinel.
let measurementFontFaces: FontFace[] = [];
let nativeSentinelFaces: FontFace[] = [];
function releaseRetainedFonts(): void {
  const sentinels = nativeSentinelFaces;
  nativeSentinelFaces = [];
  const measurement = measurementFontFaces;
  const sources = fontSourceSession;
  const embedded = embeddedFontFaces;
  measurementFontFaces = [];
  fontSourceSession = null;
  chartFontSubstitutionsOfDoc = undefined;
  bindMetafileFontFamilies(getImage, undefined);
  bindMetafileFontDemand(getImage, undefined);
  embeddedFontFaces = [];
  try { releaseFontFaces(sentinels); } catch {}
  try { releaseFontFaces(measurement); } catch {}
  try { sources?.release(); } catch {}
  try { unregisterEmbeddedFonts(embedded); } catch {}
}
let rawParts = BoundedRawPartCache.forPackage();

const rawPost = (
  msg: unknown,
  transfer?: Transferable[],
) => (self.postMessage as (m: unknown, t?: Transferable[]) => void)(msg, transfer);
const post = (
  msg: RenderWorkerResponse | PullSessionResponse<ArrayBuffer, number>,
  transfer?: Transferable[],
) => rawPost(msg, transfer);
const svgDecodeClient = new WorkerSvgDecodeClient(rawPost);
/** Runs `fontResolver` sources on main (core `resolver-bridge.ts`); reset with
 * every parse, so a reply for a superseded document is dropped. */
const fontResolverClient = new WorkerFontResolverClient(rawPost);

/** In-worker image-byte loader (twin of pptx's render-worker `getImage`). The
 *  renderer's `fetchImage` routes here in worker mode, so image bytes are
 *  decoded straight from the retained archive with no main-thread round-trip.
 *  Mime travels on the element, so the caller supplies it. */
function getImage(path: string, mimeType: string): Promise<Blob> {
  return rawParts.get(path, mimeType, async () => {
    const bytes = executeArchive((loaded) => loaded.extract_image(path));
    return new Blob([bytes as BlobPart], { type: mimeType });
  });
}

const servedFaceMeasurements = new Map<number, (measurements: ServedFaceLineMeasurement[]) => void>();
/** Aborted when a parse is superseded (served-face-lines.ts probe waits). */
let servedFaceProbe = new AbortController();
const nativeRouteMeasurements = new Map<number, (lines: (DocxNativeRouteLine | null)[]) => void>();

/**
 * Drop the current document: what a re-parse does before it opens the next
 * file, and all a recycle does (core recycling-pool.ts) before the worker
 * waits for its next owner. Throws when a later parse or recycle superseded
 * `generation` meanwhile.
 */
async function dropDocument(generation: number): Promise<void> {
  fontResolverClient.reset();
  for (const resolve of servedFaceMeasurements.values()) resolve([]);
  servedFaceMeasurements.clear();
  // A superseded parse's probe waits end and release their registrations.
  servedFaceProbe.abort();
  servedFaceProbe = new AbortController();
  // A superseded parse's measurement reply is discarded by the host.
  for (const resolve of nativeRouteMeasurements.values()) resolve([]);
  nativeRouteMeasurements.clear();
  layoutAbort?.abort();
  layoutAbort = null;
  await documentPull.reset();
  if (generation !== parseGeneration) throw new Error('render-worker parse was superseded');
  const previousFallback = fallbackPull;
  await previousFallback?.reset();
  if (generation !== parseGeneration) throw new Error('render-worker parse was superseded');
  if (fallbackPull === previousFallback) fallbackPull = null;
  sourceOwner?.closeModelSource();
  sourceOwner = undefined;
  host.run(() => host.disposeArchive());
  reloadParagraphSessionOf(doc?.layoutServices.text)?.release();
  doc = null;
  reviewIndexInput = null;
  releaseRetainedFonts();
  // Cached blobs belong to the previous document; serving them after a
  // re-parse would silently return the wrong file's image.
  rawParts.clear();
  // A new document also drops the shared decoded owner (base raster + derived
  // colour surfaces) and SVG lookup owner, symmetric with
  // DocxDocument.destroy(). The worker's `getImage` closure is a stable
  // module-level identity, so without this a new document sharing a zip path
  // (e.g. word/media/image1.png) would be served the previous file's decoded
  // surface. Symmetric across docx/pptx/xlsx render workers (issue #781).
  dropDecodedBitmapCache(getImage);
  dropSvgImageCache(getImage);
}

// A destroyed owner's worker is reset and offered to the next document of the
// same kind (core recycling-pool.ts). The reset is the one a re-parse
// performs, and it supersedes any parse still running for the old document.
const activity = new WorkerActivity();
const answerRecycle = (message: Parameters<typeof answerWorkerRecycle>[0]): Promise<void> => answerWorkerRecycle(message, {
  hosts: [host],
  activity,
  reset: async () => {
    // Rejects SVG decodes the old document still awaits; a late reply
    // finds no waiter and its bitmap is closed (decode ids never repeat).
    svgDecodeClient.dispose();
    await dropDocument(++parseGeneration);
  },
  post: rawPost,
});

// Returns the handler's promise for in-process callers (tests); a Worker
// ignores it. A recycle request is answered here; every other message runs
// as tracked activity, which a recycle waits for.
self.onmessage = (e: MessageEvent<RenderWorkerWireRequest | WorkerSvgDecodeResponse>): Promise<unknown> => {
  if (isWorkerRecycleRequest(e.data)) return answerRecycle(e.data);
  return activity.run(async () => {
    const req = e.data;
    if (isWorkerSvgDecodeResponse(req)) {
      svgDecodeClient.accept(req);
      return;
    }
    if (fontResolverClient.accept(req)) return;
    if (isDocumentPullCommand(req)) {
      try {
        if (!fallbackPull) throw new Error('DOCX vertical fallback session is not open');
        await fallbackPull.dispatch(req, post);
      } catch (error) {
        post({
          protocol: PULL_SESSION_PROTOCOL,
          kind: 'error',
          sessionId: req.sessionId,
          operationId: req.operationId,
          generation: req.generation,
          requestId: req.requestId,
          error: serializeWorkerError(normalizeDocxParserError(error)),
        });
      }
      return;
    }
    if (req.type === 'servedFaceLinesMeasured') {
      servedFaceMeasurements.get(req.forId)?.(req.measurements);
      servedFaceMeasurements.delete(req.forId);
      return;
    }
    if (req.type === 'nativeRouteLinesMeasured') {
      nativeRouteMeasurements.get(req.forId)?.(req.lines);
      nativeRouteMeasurements.delete(req.forId);
      return;
    }
    if (req.type === 'init') {
      host.setWasmInput(decodeDataUrl(req.wasmUrl) ?? req.wasmUrl);
      return;
    }
    const id = req.id;
    let requestedGeneration: number | undefined;
    let publishedPages = false;
    try {
      if (req.type === 'parse' ? !req.source : !sourceOwner) await host.ensureReady();
      if (req.type !== 'parse' && (sourceOwner?.cursor() ?? host.archive)) {
        executeArchive((retained) => retained.assert_healthy());
      }
      if (req.type === 'parse') {
        requestedGeneration = ++parseGeneration;
        await dropDocument(requestedGeneration);
        rawParts = BoundedRawPartCache.forPackage(req.resourcePolicy.internalLimitScale);
        const requestedRenderers = await loadWorkerRenderers(req.renderers);
        if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
        renderers = requestedRenderers;
        const bytes = new Uint8Array(req.data);
        // Both sources drain the same pull/ACK state machine locally. OOXML
        // construction/calls use host.run; a model source applies its own trap
        // boundary. Neither route creates a monolithic model JSON value.
        let viewDefaults: DocxModelSourceViewDefaults | undefined;
        if (req.source) {
          if (!req.sourceOwnerUrl) throw new TypeError('DOCX source owner URL is missing');
          const { WorkerDocumentSourceOwner } = await import(/* @vite-ignore */ req.sourceOwnerUrl) as typeof import('./internal/worker-document-source.js');
          sourceOwner = new WorkerDocumentSourceOwner(host);
          viewDefaults = await sourceOwner.openModelSource(bytes, req.source, req.sourceTransfer, { resourcePolicy: req.resourcePolicy });
          if (requestedGeneration !== parseGeneration) {
            throw new Error('render-worker parse was superseded');
          }
        } else {
          if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
          const [maxEntry, maxTotal, maxEntries, internalLimitScale] = resourcePolicyForWasm(req.resourcePolicy);
          host.run(() => {
            const archive = new DocxArchive(bytes, maxEntry, maxTotal, maxEntries, internalLimitScale);
            host.setArchive(archive);
          });
        }
        documentGeneration += 1;
        const identity = {
          sessionId: documentGeneration,
          operationId: documentGeneration,
          generation: documentGeneration,
        };
        documentPull.open(identity, req.resourcePolicy.internalLimitScale);
        let pulledModels: Awaited<ReturnType<typeof materializeDocumentPullOwnedModelsSession>>;
        let resourceUsage: OoxmlResourceUsageSnapshot | undefined;
        try {
          pulledModels = await materializeDocumentPullOwnedModelsSession(
            createLocalDocumentPullTransport(documentPull),
            identity,
            { internalLimitScale: req.resourcePolicy.internalLimitScale, onUsage: (usage) => { resourceUsage = usage; } },
          );
        } finally {
          if (requestedGeneration === parseGeneration) {
            await documentPull.reset().catch(() => undefined);
          }
        }
        if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
        // Absent authored faces (native-route-line-metrics.ts) are sized from
        // measurements this realm must re-verify and complete with its own
        // sentinel registrations. A realm that cannot register them would lay out
        // differently from main mode, which can; such a document continues on
        // the main thread instead, exactly like DOM-dependent vertical text.
        // A realm without any FontFaceSet (a headless host) registers no font
        // at all, embedded or local, and declines every measured line as main
        // mode in that host does; it keeps laying out here.
        const workerFontSet = activeFontSet();
        let nativeSentinels = workerFontSet ? await loadNativeRouteSentinels(workerFontSet) : [];
        if (requestedGeneration !== parseGeneration) {
          if (nativeSentinels) releaseFontFaces(nativeSentinels);
          throw new Error('render-worker parse was superseded');
        }
        // One model walk yields both capability facts; the layout source
        // adapter below reuses them rather than walking the model again. The
        // walk stops at the first DOM-only vertical section, which rules worker
        // layout out whatever the languages are. A realm without sentinels
        // falls back whatever the model says, so it walks nothing, as before
        // languages.
        const capabilities = nativeSentinels
          ? documentRenderCapabilities(pulledModels.document, { stopOnVerticalLayout: true })
          : undefined;
        // A document naming a run language (run-language-capability.ts) is
        // laid out here only where this realm judges its languages as the main
        // realm would. The measuring context and oracle made here are the ones
        // the text service uses below (one capability; its fingerprint records
        // it). Canvas `lang` is an engine feature: where it is missing, no realm
        // applies a tag and the document stays here. Where it exists, the
        // sentinels must apply and graphemes segment (`available`), else the
        // main realm may apply tags this one would withhold.
        // Untagged documents keep the admission they had before languages.
        let languageMeasuring: { context: OffscreenCanvasRenderingContext2D; oracle: NamedFamilyOracle } | undefined;
        if (nativeSentinels && capabilities?.carriesRunLanguage) {
          const context = typeof OffscreenCanvas !== 'undefined'
            ? new OffscreenCanvas(1, 1).getContext('2d') : null;
          const oracle = context ? createNamedFamilyOracle(context) : undefined;
          if (!context || !oracle || ('lang' in context && !oracle.available)) {
            releaseFontFaces(nativeSentinels);
            nativeSentinels = null;
          } else {
            languageMeasuring = { context, oracle };
          }
        }
        if (!nativeSentinels || !capabilities || capabilities.requiresDomVerticalGlyphLayout) {
          if (nativeSentinels) releaseFontFaces(nativeSentinels);
          // The normalized public model deliberately omits parser-only sidecars
          // such as unavailable-drawing geometry. Stream the untouched parser
          // model to the main-thread normalization boundary one body block at a
          // time, without exposing those facts through `DocxDocument.document`.
          const fallbackArchive = new MaterializedDocumentCursorArchive(
            pulledModels.document, pulledModels.finalView,
          );
          fallbackPull = new DocumentPullWorker(() => fallbackArchive);
          documentGeneration += 1;
          const fallbackIdentity = {
            sessionId: documentGeneration,
            operationId: documentGeneration,
            generation: documentGeneration,
          };
          fallbackPull.open(fallbackIdentity, req.resourcePolicy.internalLimitScale);
          post({
            type: 'mainThreadVerticalFallback',
            id,
            ...(nativeSentinels ? {} : { reason: 'nativeRouteSentinels' as const }),
            ...fallbackIdentity,
            usage: resourceUsage,
            ...(req.source ? { viewDefaults } : {}),
          });
          return;
        }
        let adapted: ReturnType<typeof layoutSourceModelAdapterFromOwnedModel>;
        let nativeRouteRequests: ReturnType<typeof nativeRouteLineRequests>;
        let fontSources: readonly FontSourceDescriptor[];
        try {
          // Descriptors crossed the realm boundary: validate them as strictly as
          // the factories did (TypeError / font-source-limit reject the load).
          fontSources = req.fonts === undefined ? [] : assertFontSourceDescriptors(req.fonts);
          adapted = layoutSourceModelAdapterFromOwnedModel(
            pulledModels.document,
            pulledModels.ownedLayoutDocument,
            capabilities,
            pulledModels.finalView,
          );
          nativeRouteRequests = nativeRouteLineRequests(adapted.source, adapted.document, {
            fontSubstitutes: declaredFontSubstitutions(fontSources), cjkFallback: req.cjkFallback,
          });
        } catch (error) {
          releaseFontFaces(nativeSentinels);
          throw error;
        }
        const source = adapted.source;
        const model = adapted.document;
        const requestedReviewIndexInput = {
          comments: model.comments ?? [],
          revisions: model.revisions ?? [],
        };
        let loadedSources: DocxLoadedFontSources | undefined;
        let embeddedFonts: Awaited<ReturnType<typeof loadEmbeddedFonts>> = { faces: [], metrics: {}, routes: [] };
        let measurementFaces: FontFace[] = [];
        let fontsTransferred = false;
        // Absent authored faces (native-route-line-metrics.ts): this realm has no
        // DOM, so the owning document measures the native routes. Their lists do
        // not depend on loaded resources, so the request leaves now and the
        // document measures while this realm loads fonts; this realm loads its
        // own sentinels to re-verify each measurement and to judge glyph
        // ownership during layout.
        const pendingNativeRouteLines = nativeRouteRequests.length > 0
          ? new Promise<(DocxNativeRouteLine | null)[]>(resolve => {
              nativeRouteMeasurements.set(id, resolve);
              post({ type: 'measureNativeRouteLines', forId: id, requests: nativeRouteRequests });
            })
          : Promise.resolve([]);
        try {
          // ECMA-376 §17.8.1 / §17.8.3 — register embedded fonts into the worker's
          // FontFaceSet (self.fonts) before pagination measures text. Bytes are read
          // straight from the retained archive (extract_image reads any zip entry).
          if (model.embeddedFonts?.length) {
            embeddedFonts = await loadEmbeddedFonts(model, async (p) => {
              if (requestedGeneration !== parseGeneration) {
                throw new Error('render-worker parse was superseded');
              }
              return executeArchive((loaded) => loaded.extract_image(p));
            }, req.resourcePolicy.internalLimitScale);
            if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
          }
          // Which authored families the host has installed (they paint as
          // themselves and are never demanded from a font source).
          const hostPresence = docxFontPresence(await probeFontFamilyPresence(
            docxFontPresenceFamilies(model, { fontDemand: fontSources.length > 0 })));
          if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
          let installedSubstituteFamilies: readonly string[] = [];
          if (fontSources.length > 0) {
            // Pagination measures text, so each admitted face must be available
            // before canonical layout in both worker and main mode. Same plan,
            // demand and session as main mode, registered into self.fonts.
            const candidates = docxFontDemandCandidates(model, declaredFontSubstitutions(fontSources), req.cjkFallback);
            const presence = await completeDocxFontPresence(
              model, fontSources, req.cjkFallback, hostPresence, undefined, candidates);
            if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
            const plan = docxFontFamilyPlan(model, fontSources, req.cjkFallback, presence, candidates);
            installedSubstituteFamilies = plan.installedSubstituteFamilies;
            loadedSources = await loadDocxFontSources(model, plan, fontSources, fontResolverClient.sessionOptions);
            if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
          }
          const preparedMath = requestedRenderers.math && source.mathOccurrences.length > 0
            ? await prepareMathRuns(model, requestedRenderers.math)
            : undefined;
          if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
          const serviceOptions = {
            internalLimitScale: req.resourcePolicy.internalLimitScale,
            ...(languageMeasuring
              // The context measures for the one service set made below.
              ? { measureContext: languageMeasuring.context, exclusiveMeasureContext: true,
                namedFamilyOracle: languageMeasuring.oracle } : {}),
            allowFootnoteContinuation: req.allowFootnoteContinuation === true,
            fontMetrics: embeddedFonts.metrics,
            fontSubstitutes: declaredFontSubstitutions(fontSources),
            cjkFallback: req.cjkFallback,
            embeddedRoutes: embeddedFonts.routes,
            sourceFonts: loadedSources,
            installedSubstituteFamilies,
            installedFamilies: hostPresence.installed,
            mathResources: preparedMath?.records,
            mathDrawables: preparedMath?.drawables,
          };
          // Served faces without readable tables (served-face-lines.ts): the
          // page measures them while this realm registers their private
          // families.
          const servedRequests = loadedSources ? servedFaceLineRequests(loadedSources.loaded) : [];
          const servedMeasurements = servedRequests.length > 0
            ? new Promise<ServedFaceLineMeasurement[]>(resolve => {
                servedFaceMeasurements.set(id, resolve);
                post({ type: 'measureServedFaceLines', forId: id, requests: servedRequests });
              })
            : [];
          const servedFaceLines = await prepareServedFaceLines(
            loadedSources?.loaded, activeFontSet(), [], servedMeasurements, servedFaceProbe.signal,
          );
          measurementFaces = servedFaceLines.faces;
          if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
          let nativeRouteMetrics: ReturnType<typeof admitDocxNativeRouteLines> | undefined;
          const nativeRouteLines = await pendingNativeRouteLines;
          if (nativeRouteLines.some(Boolean)) {
            nativeRouteMetrics = admitDocxNativeRouteLines(nativeRouteLines, activeFontSet());
          }
          // A fatally unparseable document loads its error page here (#2248).
          const errorPage = errorPageLayoutReady(source);
          if (errorPage) await errorPage;
          if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
          const layoutServices = createLayoutServices(source, {
            ...serviceOptions, servedFaceLines, nativeRouteMetrics, reuseParagraphsAcrossLoads: true,
          });
          const requestedDoc = retainRenderWorkerDocumentLayout(
            source,
            layoutServices,
            req.defaultCurrentDateMs,
          );
          if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
          nativeSentinelFaces = nativeSentinels;
          measurementFontFaces = measurementFaces;
          fontSourceSession = loadedSources?.session ?? null;
          regionalFormat = req.regionalFormat;
          chartFontSubstitutionsOfDoc = chartFontSubstitutions(loadedSources?.loaded);
          // Metafile pictures paint their text with the served faces too, and
          // load the scalars it paints before they play.
          bindMetafileFontFamilies(getImage, loadedSources?.loaded);
          bindMetafileFontDemand(getImage, loadedSources ? metafileFontDemand(loadedSources.session) : undefined);
          embeddedFontFaces = embeddedFonts.faces;
          fontDiagnostics = embeddedFonts.diagnostics ?? [];
          fontsTransferred = true;
          reviewIndexInput = requestedReviewIndexInput;
          doc = requestedDoc;
        } finally {
          if (!fontsTransferred) {
            try { releaseFontFaces(nativeSentinels); } catch {}
            try { releaseFontFaces(measurementFaces); } catch {}
            try { loadedSources?.session.release(); } catch {}
            try { unregisterEmbeddedFonts(embeddedFonts.faces); } catch {}
          }
        }
        // The variant this load will actually be viewed as. Everything below —
        // the progressive prefix, the authoritative layout, and the metadata the
        // host's geometry accessors read — is built for THIS view, so a
        // tracked-changes or explicit-date load no longer reports a page count
        // belonging to a pagination nobody is going to paint.
        // One precedence for every source: the caller's explicit choice, else the
        // model source's own view default, else the renderer default (final
        // view). The parse request is this worker's own structured clone, so the
        // resolved view is recorded on it for every later use in this load.
        if (viewDefaults) req.showTrackedChanges ??= viewDefaults.showTrackedChanges;
        const layoutOptions = normalizeLayoutOptions(
          req.currentDateMs,
          req.defaultCurrentDateMs,
          req.showTrackedChanges,
        );
        const showTrackedChanges = layoutOptions.showTrackedChanges === true;
        // Progressive layout: publish the opening pages long before the whole
        // document is paginated, so the host can resolve load() and paint while
        // the rest is still being laid out. Every publication primes the variant
        // store first, so a `renderPage` for a just-announced page is served from
        // the same store the authoritative layout will later replace.
        //
        // The guard mirrors main mode's `deferrable`: a fatally-unparseable
        // document is served a synthetic error page by the variant store's
        // builder, and neither previewing nor slicing may route around that.
        let unchangedPages: number | undefined;
        if (req.progressiveLayout && source.fatalParse === null) {
          // The parsed model is the source of review data, so the first
          // publication carries it: the host has nothing else to answer
          // `comments` / `revisions` from until `parsedMeta` arrives, and load()
          // is about to resolve on that first publication.
          let review: DocumentLayoutPartial['review'] | undefined = {
            resourceDiagnostics: fontDiagnostics,
            revisions: model.revisions ?? [],
            comments: model.comments ?? [],
            footnotes: model.footnotes ?? [],
            endnotes: model.endnotes ?? [],
            docId: model.docId,
          };
          let lastProgressMs = 0;
          const abort = new AbortController();
          layoutAbort = abort;
          unchangedPages = await paginateRenderWorkerDocumentProgressively(doc, source, {
            publish: (publication) => {
              if (requestedGeneration !== parseGeneration) return;
              post({
                type: 'layoutPartial',
                forId: id,
                ...(req.source ? { showTrackedChanges } : {}),
                partial: review ? { ...publication, review } : publication,
              });
              publishedPages ||= publication.pageCount > 0;
              review = undefined;
            },
            progress: (committedPages) => {
              if (requestedGeneration !== parseGeneration) return;
              const now = Date.now();
              if (now - lastProgressMs < LAYOUT_PROGRESS_POST_INTERVAL_MS) return;
              lastProgressMs = now;
              post({ type: 'layoutProgress', forId: id, committedPages });
            },
          }, layoutOptions, abort.signal, reviewIndexInput);
          if (layoutAbort === abort) layoutAbort = null;
        }
        if (requestedGeneration !== parseGeneration) throw new Error('render-worker parse was superseded');
        // Usually a cache hit: the progressive drive above primed this exact
        // variant, so this reads the authoritative layout back rather than
        // paginating a second time. Without progressive layout it is the
        // blocking build, as it always was.
        const layout = doc.layoutVariants.layoutFor(layoutOptions);
        const meta: DocumentMeta = {
          resourceDiagnostics: fontDiagnostics,
          revisions: model.revisions ?? [],
          comments: model.comments ?? [],
          footnotes: model.footnotes ?? [],
          endnotes: model.endnotes ?? [],
          docId: model.docId,
          ...projectRenderWorkerLayoutMeta(layout, source, reviewIndexInput),
          ...(source.fatalParse === null
            ? {}
            : { partFailure: { message: clampPartFailureMessage(source.fatalParse.message) } }),
        };
        const usageBytes = sourceUsage();
        if (usageBytes) resourceUsage = decodeOoxmlResourceUsage(usageBytes);
        post({
          type: 'parsedMeta', id, meta, usage: resourceUsage,
          ...(req.source ? { showTrackedChanges }
            : unchangedPages === undefined ? {} : { unchangedPages }),
        });
        return;
      }
      if (req.type === 'selectLayoutView') {
        if (!doc || !reviewIndexInput) throw new Error('Document not loaded');
        post({
          type: 'layoutViewSelected',
          id,
          meta: renderWorkerLayoutMeta(
            doc,
            reviewIndexInput,
            req.currentDateMs,
            req.showTrackedChanges,
          ),
        });
        return;
      }
      if (req.type === 'renderPage') {
        if (!doc) throw new Error('Document not loaded');
        // The renderer resizes it. A caller-transferred surface keeps the caller's
        // inherited canvas language; a request without one keeps a local surface.
        const canvas = req.canvas ?? new OffscreenCanvas(1, 1);
        const source = layoutSourceStoreOf(doc.layoutServices);
        if (!source) throw new Error('Document layout source is not initialized');
        const diagnostics: LayoutDiagnostic[] = [];
        await renderLayoutSourceToCanvas(source, canvas, req.pageIndex, {
          ...req.opts,
          // Transferred bitmap surfaces and worker fallbacks are document-owned.
          callerOwnedCanvasTarget: false,
          onDiagnostic: diagnostic => diagnostics.push(diagnostic),
          fetchImage: getImage,
          svgDecoder: svgDecodeClient.decode,
          layoutServices: doc.layoutServices,
          defaultCurrentDateMs: doc.defaultCurrentDateMs,
          threeD: renderers.threeD,
          regionMap: renderers.regionMap,
          chartEx: renderers.chartEx,
          regionalFormat,
          tiff: renderers.tiff,
          chartFontSubstitutions: chartFontSubstitutionsOfDoc,
        });
        const runs = textRunsForSelectedPage(doc.layoutServices, req.pageIndex, {
          ...req.opts,
          defaultCurrentDateMs: doc.defaultCurrentDateMs,
          textAdvances: textAdvanceLookupOf(doc.layoutServices),
          blocksBack: blocksBackOf(doc.layoutServices),
        });
        const bitmap = canvas.transferToImageBitmap();
        postOwnedImageBitmap(post, { type: 'pageRendered', id, bitmap, runs, diagnostics });
        return;
      }
      if (req.type === 'collectRuns') {
        if (!doc) throw new Error('Document not loaded');
        const runs = textRunsForSelectedPage(doc.layoutServices, req.pageIndex, {
          ...req.opts,
          defaultCurrentDateMs: doc.defaultCurrentDateMs,
          textAdvances: textAdvanceLookupOf(doc.layoutServices),
          blocksBack: blocksBackOf(doc.layoutServices),
        });
        // Read in the same turn as the runs, from the same retained layout.
        const anchors = req.commentAnchors && reviewIndexInput
          ? renderWorkerCommentAnchors(doc, reviewIndexInput, req.opts.currentDate, req.opts.showTrackedChanges === true)
          : undefined;
        post({
          type: 'runsCollected',
          id,
          runs,
          ...(anchors ? {
            commentAnchorRanges: anchors.commentAnchorRanges ?? [],
            commentAnchorPlacements: anchors.commentAnchorPlacements,
          } : {}),
        });
        return;
      }
      if (req.type === 'outline') {
        if (!doc) throw new Error('Document not loaded');
        const outline = documentOutlineForView(doc.layoutServices, {
          currentDate: req.currentDateMs,
          defaultCurrentDateMs: doc.defaultCurrentDateMs,
          showTrackedChanges: req.showTrackedChanges,
        });
        post({ type: 'outlineCollected', id, outline });
        return;
      }
      if (req.type === 'locatePlaces') {
        if (!doc) throw new Error('Document not loaded');
        const located = locateDocxPlaces(doc.layoutServices, {
          currentDate: req.currentDateMs,
          defaultCurrentDateMs: doc.defaultCurrentDateMs,
          showTrackedChanges: req.showTrackedChanges,
        }, req, { ...placeLayoutAccess, containerText });
        post({ type: 'placesLocated', id, located });
        return;
      }
      if (req.type === 'hitTestElement') {
        if (!doc) throw new Error('Document not loaded');
        const context = hitTestSelectedDocxElementContext(
          doc.layoutServices,
          req.pageIndex,
          req.point,
          { ...req.opts, defaultCurrentDateMs: doc.defaultCurrentDateMs },
        );
        post({ type: 'elementHit', id, context });
        return;
      }
      if (req.type === 'collectElements') {
        if (!doc) throw new Error('Document not loaded');
        const contexts = collectSelectedDocxElementContexts(
          doc.layoutServices,
          req.pageIndex,
          { ...req.opts, defaultCurrentDateMs: doc.defaultCurrentDateMs },
        );
        post({ type: 'elementsCollected', id, contexts });
        return;
      }
      if (req.type === 'extractImage') {
        // Worker render mode decodes images in-worker via the getImage closure;
        // this arm exists only for protocol parity with worker.ts. Raw bytes are
        // read straight from the retained archive (no mime needed for a byte
        // transfer).
        // wasm-bindgen returns an owned full-span Uint8Array; transfer its
        // standalone buffer directly, matching the parse worker contract.
        const bytes = executeArchive((archive) => sourceOwner
          ? sourceOwner.copyBytes(archive.extract_image(req.path))
          : archive.extract_image(req.path).buffer as ArrayBuffer);
        post({ type: 'imageExtracted', id, bytes }, [bytes]);
        return;
      }
      if (req.type === 'resourceUsage') {
        const bytes = sourceUsage();
        post({ type: 'resourceUsage', id, usage: bytes ? decodeOoxmlResourceUsage(bytes) : undefined });
        return;
      }
      if (req.type === 'toMarkdown') {
        // Project the retained archive to markdown, straight from the handle the
        // worker already holds (same source as worker.ts's parse-mode arm).
        const markdown = sourceOwner ? sourceOwner.toMarkdown() : executeArchive((archive) => (archive as DocxArchive).to_markdown());
        post({ type: 'markdownRendered', id, markdown });
        return;
      }
    } catch (err) {
      // Ordinary progressive loads have always suppressed cancellation. Model
      // sources still receive their terminal response to release source claims;
      // generation checks prevent stale loads from closing the newer owner.
      if (err instanceof PaginationAbortError && (req.type !== 'parse' || !req.source)) return;
      if (requestedGeneration !== undefined && requestedGeneration === parseGeneration && !publishedPages) {
        // A published prefix remains paintable after a late pagination failure:
        // retain its layout, archive and registered fonts until replacement or
        // worker disposal. Only an unpublished failure can release these here.
        // Cleanup must not replace the parse failure or its terminal response.
        try { sourceOwner?.closeModelSource(); } catch {}
        releaseRetainedFonts();
        try { host.run(() => host.disposeArchive()); } catch {}
        rawParts.clear();
        doc = null;
        reviewIndexInput = null;
      }
      const error = err instanceof Error ? err : new Error(String(err));
      const details = error as Error & {
        code?: string;
        reason?: string;
        outgoingColumnIndex?: number;
        outgoingColumnCount?: number;
        incomingColumnCount?: number;
      };
      post({
        type: 'error',
        id,
        ...serializeWorkerError(normalizeDocxParserError(error)),
        ...(details.code !== undefined ? { code: details.code } : {}),
        ...(details.reason !== undefined ? { reason: details.reason } : {}),
        ...(details.outgoingColumnIndex !== undefined
          ? { outgoingColumnIndex: details.outgoingColumnIndex }
          : {}),
        ...(details.outgoingColumnCount !== undefined
          ? { outgoingColumnCount: details.outgoingColumnCount }
          : {}),
        ...(details.incomingColumnCount !== undefined
          ? { incomingColumnCount: details.incomingColumnCount }
          : {}),
      });
    }
  });
};
